import {
  isSharePointDocumentHost,
  parseSharePointDocumentUrl,
  resolveSharePointDocumentHosts,
} from 'librechat-data-provider';
import type { SharePointDocumentLink } from 'librechat-data-provider';
import { getOrConvertOfficePdf, officePdfCacheKey } from './officePdfCache';
import { convertOfficeDocumentToPdf } from './gotenberg';

export const ONEDRIVE_PREVIEW_MAX_BYTES: number = 25 * 1024 * 1024;

const GRAPH_ORIGIN = 'https://graph.microsoft.com';
const OFFICE_EXTENSIONS = new Set(['pptx', 'docx', 'xlsx']);

export type OneDrivePreviewCode =
  | 'host_rejected'
  | 'not_a_file'
  | 'reauthenticate'
  | 'access_denied'
  | 'not_found'
  | 'too_large'
  | 'obo_failed'
  | 'graph_failed';

export class OneDrivePreviewError extends Error {
  override readonly name = 'OneDrivePreviewError';

  readonly code: OneDrivePreviewCode;

  readonly status: number;

  readonly error_description?: string;

  constructor(
    code: OneDrivePreviewCode,
    message: string,
    status: number,
    error_description?: string,
  ) {
    super(message);
    this.code = code;
    this.status = status;
    this.error_description = error_description;
  }
}

export type GraphResponseLike = {
  status: number;
  headers: { get(name: string): string | null };
  json(): Promise<unknown>;
  arrayBuffer(): Promise<ArrayBuffer>;
  body?: {
    getReader(): {
      read(): Promise<{ done: boolean; value?: Uint8Array }>;
      cancel(): Promise<void>;
    };
  } | null;
};

export type GraphFetch = (
  url: string,
  init: { method?: string; headers: Record<string, string>; redirect?: 'follow' | 'manual' },
) => Promise<GraphResponseLike>;

type DriveItem = {
  id: string;
  name?: string;
  eTag?: string;
  cTag?: string;
  size?: number;
  sharepointIds?: { listItemUniqueId?: string };
  parentReference?: { driveId?: string };
};

export type ResolvedOneDriveFile = {
  item: DriveItem;
  bytes: Buffer;
  filename: string;
  extension: SharePointDocumentLink['extension'];
};

type ResolveArgs = {
  url: string;
  accessToken: string;
  hosts?: readonly string[] | null;
  maxBytes?: number;
  fetchGraph?: GraphFetch;
};

const defaultFetch: GraphFetch = async (url, init) => {
  const response = await fetch(url, {
    method: init.method ?? 'GET',
    headers: init.headers,
    redirect: init.redirect ?? 'follow',
    signal: AbortSignal.timeout(30_000),
  });
  return response;
};

function statusError(status: number): OneDrivePreviewError {
  if (status === 401) {
    return new OneDrivePreviewError(
      'reauthenticate',
      'Your Microsoft session expired. Sign in again.',
      401,
    );
  }
  if (status === 403) {
    return new OneDrivePreviewError('access_denied', 'You do not have access to this file.', 403);
  }
  if (status === 404) {
    return new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  }
  if (status === 413) {
    return new OneDrivePreviewError('too_large', 'This file is too large to preview.', 413);
  }
  const http = status >= 400 && status < 600 ? status : 502;
  return new OneDrivePreviewError('graph_failed', 'Could not open this file.', http);
}

function normalizeGuid(value: string | undefined): string {
  return (value ?? '').replace(/[{}]/g, '').trim().toLowerCase();
}

function shareIdForUrl(url: string): string {
  return `u!${Buffer.from(url, 'utf8').toString('base64url')}`;
}

function isGraphUrl(value: string): boolean {
  try {
    const url = new URL(value);
    return url.protocol === 'https:' && url.hostname === 'graph.microsoft.com';
  } catch {
    return false;
  }
}

function sitePath(link: SharePointDocumentLink): string | null {
  const url = new URL(link.url);
  const pathname = url.pathname;
  const layouts = pathname.toLowerCase().indexOf('/_layouts');
  if (layouts <= 0) {
    return null;
  }
  return pathname.slice(0, layouts);
}

async function readJson(response: GraphResponseLike): Promise<Record<string, unknown>> {
  try {
    const body = await response.json();
    if (body && typeof body === 'object') {
      return body as Record<string, unknown>;
    }
  } catch {
    /* Graph error bodies are not required to be JSON. */
  }
  return {};
}

async function graphJson(
  fetchGraph: GraphFetch,
  token: string,
  url: string,
): Promise<Record<string, unknown>> {
  const response = await fetchGraph(url, {
    headers: { Authorization: `Bearer ${token}`, Accept: 'application/json' },
    redirect: 'manual',
  });
  if (response.status < 200 || response.status >= 300) {
    throw statusError(response.status);
  }
  return readJson(response);
}

function tooLarge(): OneDrivePreviewError {
  return new OneDrivePreviewError('too_large', 'This file is too large to preview.', 413);
}

async function readBounded(response: GraphResponseLike, maxBytes: number): Promise<Buffer> {
  const declared = Number.parseInt(response.headers.get('content-length') ?? '', 10);
  if (Number.isFinite(declared) && declared > maxBytes) {
    throw tooLarge();
  }
  const reader = response.body?.getReader?.();
  if (reader) {
    const chunks: Uint8Array[] = [];
    let total = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) {
        break;
      }
      if (!value) {
        continue;
      }
      total += value.byteLength;
      if (total > maxBytes) {
        await reader.cancel();
        throw tooLarge();
      }
      chunks.push(value);
    }
    return Buffer.concat(chunks.map((chunk) => Buffer.from(chunk)));
  }
  const bytes = Buffer.from(await response.arrayBuffer());
  if (bytes.length > maxBytes) {
    throw tooLarge();
  }
  return bytes;
}

function requireLink(url: string, hosts?: readonly string[] | null): SharePointDocumentLink {
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    throw new OneDrivePreviewError('not_a_file', 'This link is not a SharePoint file.', 400);
  }
  if (parsed.protocol !== 'https:' || !parsed.hostname.toLowerCase().endsWith('.sharepoint.com')) {
    throw new OneDrivePreviewError('not_a_file', 'This link is not a SharePoint file.', 400);
  }
  const allowed = resolveSharePointDocumentHosts(hosts);
  if (!isSharePointDocumentHost(parsed.hostname, allowed)) {
    throw new OneDrivePreviewError('host_rejected', 'This SharePoint site is not allowed.', 403);
  }
  const link = parseSharePointDocumentUrl(url, allowed);
  if (!link) {
    throw new OneDrivePreviewError('not_a_file', 'This link is not a SharePoint file.', 400);
  }
  return link;
}

function asItem(value: unknown): DriveItem | null {
  if (!value || typeof value !== 'object') {
    return null;
  }
  const record = value as DriveItem;
  if (typeof record.id !== 'string' || record.id.length === 0) {
    return null;
  }
  return record;
}

function matchesSourcedoc(item: DriveItem, sourcedoc: string): boolean {
  return normalizeGuid(item.sharepointIds?.listItemUniqueId) === normalizeGuid(sourcedoc);
}

async function searchDrive(
  fetchGraph: GraphFetch,
  token: string,
  driveId: string,
  filename: string,
  sourcedoc: string,
): Promise<DriveItem | null> {
  const encodedName = encodeURIComponent(filename).replace(
    /[!'()*]/g,
    (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`,
  );
  let url: string | null =
    `${GRAPH_ORIGIN}/v1.0/drives/${encodeURIComponent(driveId)}/root/search(q='${encodedName}')` +
    '?$select=id,name,eTag,cTag,size,sharepointIds,parentReference';
  for (let page = 0; url && page < 3; page += 1) {
    const body = await graphJson(fetchGraph, token, url);
    const values = Array.isArray(body.value) ? body.value : [];
    for (const value of values) {
      const item = asItem(value);
      if (item && matchesSourcedoc(item, sourcedoc)) {
        return item;
      }
    }
    const next = typeof body['@odata.nextLink'] === 'string' ? body['@odata.nextLink'] : '';
    url = next && isGraphUrl(next) ? next : null;
  }
  return null;
}

async function resolveDocAspx(
  fetchGraph: GraphFetch,
  token: string,
  link: SharePointDocumentLink,
): Promise<DriveItem> {
  if (!link.sourcedoc) {
    throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  }
  const path = sitePath(link);
  if (!path) {
    throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  }
  const host = new URL(link.url).hostname;
  const site = await graphJson(fetchGraph, token, `${GRAPH_ORIGIN}/v1.0/sites/${host}:${path}`);
  const siteId = typeof site.id === 'string' ? site.id : '';
  if (!siteId) {
    throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  }

  const drivesBody = await graphJson(
    fetchGraph,
    token,
    `${GRAPH_ORIGIN}/v1.0/sites/${encodeURIComponent(siteId)}/drives?$select=id,name`,
  );
  const drives = (Array.isArray(drivesBody.value) ? drivesBody.value : [])
    .map((value) => asItem(value))
    .filter((item): item is DriveItem => item != null)
    .slice(0, 20);

  for (const drive of drives) {
    const found = await searchDrive(fetchGraph, token, drive.id, link.filename, link.sourcedoc);
    if (found) {
      return found;
    }
  }
  throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
}

async function resolveItem(
  fetchGraph: GraphFetch,
  token: string,
  link: SharePointDocumentLink,
): Promise<DriveItem> {
  const shareUrl = `${GRAPH_ORIGIN}/v1.0/shares/${shareIdForUrl(link.url)}/driveItem?$select=id,name,eTag,cTag,size,sharepointIds,parentReference`;
  try {
    const body = await graphJson(fetchGraph, token, shareUrl);
    const item = asItem(body);
    if (item) {
      return item;
    }
    throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  } catch (error) {
    if (!(error instanceof OneDrivePreviewError)) {
      throw error;
    }
    if (error.code === 'reauthenticate' || error.code === 'too_large' || !link.docAspx) {
      throw error;
    }
    try {
      return await resolveDocAspx(fetchGraph, token, link);
    } catch (fallback) {
      if (
        fallback instanceof OneDrivePreviewError &&
        fallback.code === 'not_found' &&
        error.code === 'access_denied'
      ) {
        throw error;
      }
      throw fallback;
    }
  }
}

async function downloadItem(
  fetchGraph: GraphFetch,
  token: string,
  item: DriveItem,
  maxBytes: number,
): Promise<Buffer> {
  if (typeof item.size === 'number' && item.size > maxBytes) {
    throw new OneDrivePreviewError('too_large', 'This file is too large to preview.', 413);
  }
  const driveId = item.parentReference?.driveId;
  if (!driveId) {
    throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  }
  const response = await fetchGraph(
    `${GRAPH_ORIGIN}/v1.0/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(item.id)}/content`,
    {
      headers: { Authorization: `Bearer ${token}`, Accept: '*/*' },
      redirect: 'follow',
    },
  );
  if (response.status < 200 || response.status >= 300) {
    throw statusError(response.status);
  }
  return readBounded(response, maxBytes);
}

/**
 * Resolve a SharePoint file URL to bytes.
 * `/shares/u!{base64url}` first; a Doc.aspx miss falls back to the site drive
 * search matched on `sharepointIds.listItemUniqueId`.
 */
export async function resolveOneDriveFile(args: ResolveArgs): Promise<ResolvedOneDriveFile> {
  const link = requireLink(args.url, args.hosts);
  const fetchGraph = args.fetchGraph ?? defaultFetch;
  const maxBytes = args.maxBytes ?? ONEDRIVE_PREVIEW_MAX_BYTES;
  const item = await resolveItem(fetchGraph, args.accessToken, link);
  const bytes = await downloadItem(fetchGraph, args.accessToken, item, maxBytes);
  return {
    item,
    bytes,
    filename: item.name?.trim() || link.filename,
    extension: link.extension,
  };
}

export type OneDrivePreview = {
  buffer: Buffer;
  contentType: string;
  filename: string;
  itemId: string;
  eTag: string;
};

/**
 * Preview bytes for the Documents panel.
 * pptx/docx/xlsx go through the existing office→PDF chain; pdf and csv are
 * returned as themselves. Cached by drive item id and eTag.
 */
export async function createOneDrivePreview(
  args: ResolveArgs & {
    convertOffice?: (buffer: Buffer, filename: string, extension: string) => Promise<Buffer>;
  },
): Promise<OneDrivePreview> {
  const link = requireLink(args.url, args.hosts);
  const fetchGraph = args.fetchGraph ?? defaultFetch;
  const maxBytes = args.maxBytes ?? ONEDRIVE_PREVIEW_MAX_BYTES;
  const item = await resolveItem(fetchGraph, args.accessToken, link);
  const fingerprint = item.eTag || item.cTag || String(item.size ?? '');
  const filename = item.name?.trim() || link.filename;
  const key = officePdfCacheKey(`onedrive:${item.id}`, fingerprint);
  const convert = args.convertOffice ?? convertOfficeDocumentToPdf;

  const buffer = await getOrConvertOfficePdf(key, async () => {
    const bytes = await downloadItem(fetchGraph, args.accessToken, item, maxBytes);
    if (OFFICE_EXTENSIONS.has(link.extension)) {
      return convert(bytes, filename, link.extension);
    }
    return bytes;
  });

  const contentType = link.extension === 'csv' ? 'text/csv; charset=utf-8' : 'application/pdf';
  return { buffer, contentType, filename, itemId: item.id, eTag: fingerprint };
}
