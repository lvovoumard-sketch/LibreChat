import {
  directOfficeFileUrl,
  isSharePointDocumentHost,
  officeDesktopProtocolUri,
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
  init: {
    method?: string;
    headers: Record<string, string>;
    redirect?: 'follow' | 'manual';
    body?: string;
  },
) => Promise<GraphResponseLike>;

type DriveItem = {
  id: string;
  name?: string;
  eTag?: string;
  cTag?: string;
  size?: number;
  webUrl?: string;
  webDavUrl?: string;
  lastModifiedDateTime?: string;
  lastModifiedBy?: { user?: { displayName?: string; email?: string } };
  sharepointIds?: { listItemUniqueId?: string; siteUrl?: string };
  parentReference?: { driveId?: string; path?: string };
};

/** Item fields needed to open and embed the file. */
const ITEM_SELECT =
  'id,name,eTag,cTag,size,webUrl,webDavUrl,lastModifiedDateTime,lastModifiedBy,sharepointIds,parentReference';

/** Lightweight check: did the open file change? */
const META_SELECT = 'eTag,lastModifiedDateTime,lastModifiedBy';

/** Default CSP frame-src hosts for Microsoft Office Online / SharePoint embed. */
export const DEFAULT_OFFICE_PREVIEW_FRAME_SRC: readonly string[] = [
  'https://*.sharepoint.com',
  'https://*.officeapps.live.com',
  'https://*.office.com',
  'https://*.cdn.office.net',
  'https://onedrive.live.com',
];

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
    body: init.body,
    signal: AbortSignal.timeout(30_000),
  });
  return response;
};

/**
 * Configurable Office/SharePoint iframe hosts for CSP `frame-src`.
 * Override with `OFFICE_PREVIEW_FRAME_SRC` (comma/space separated).
 */
export function resolveOfficePreviewFrameSrc(
  raw: string | undefined | null = process.env.OFFICE_PREVIEW_FRAME_SRC,
): string[] {
  if (typeof raw === 'string' && raw.trim()) {
    return raw
      .split(/[,\s]+/)
      .map((source) => source.trim())
      .filter(Boolean);
  }
  return [...DEFAULT_OFFICE_PREVIEW_FRAME_SRC];
}

export { officeDesktopProtocolUri, directOfficeFileUrl };

/** True when the Graph eTag (or cTag fallback) changed between two snapshots. */
export function didOneDriveEtagChange(
  previous: string | null | undefined,
  next: string | null | undefined,
): boolean {
  if (!previous || !next) {
    return false;
  }
  return previous !== next;
}

/** Whether this SharePoint extension should try the official Office embed first. */
export function shouldUseOfficeEmbedPreview(extension: string | undefined): boolean {
  const ext = (extension ?? '').toLowerCase().replace(/^\./, '');
  return (
    ext === 'pdf' ||
    ext === 'docx' ||
    ext === 'doc' ||
    ext === 'xlsx' ||
    ext === 'xls' ||
    ext === 'xlsm' ||
    ext === 'pptx' ||
    ext === 'ppt'
  );
}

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
    `?$select=${ITEM_SELECT}`;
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
  const shareUrl = `${GRAPH_ORIGIN}/v1.0/shares/${shareIdForUrl(link.url)}/driveItem?$select=${ITEM_SELECT}`;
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

export type OneDriveEmbedPreview = {
  getUrl: string;
  /** Never log or cache — short-lived Office Online embed URL. */
  webUrl: string;
  driveId: string;
  itemId: string;
  eTag: string;
  filename: string;
  extension: SharePointDocumentLink['extension'];
  lastModifiedDateTime?: string;
  lastModifiedByName?: string;
  officeProtocolUri: string | null;
};

export type OneDriveItemMeta = {
  driveId: string;
  itemId: string;
  eTag: string;
  filename: string;
  webUrl: string;
  lastModifiedDateTime?: string;
  lastModifiedByName?: string;
  extension: SharePointDocumentLink['extension'];
  officeProtocolUri: string | null;
};

function itemFingerprint(item: DriveItem): string {
  return item.eTag || item.cTag || String(item.size ?? '');
}

function lastModifiedByName(item: DriveItem): string | undefined {
  const name = item.lastModifiedBy?.user?.displayName?.trim();
  return name || undefined;
}

function toMeta(item: DriveItem, link: SharePointDocumentLink): OneDriveItemMeta {
  const driveId = item.parentReference?.driveId;
  if (!driveId) {
    throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
  }
  const filename = item.name?.trim() || link.filename;
  const webUrl = (typeof item.webUrl === 'string' && item.webUrl.trim()) || link.url;
  let siteUrl = item.sharepointIds?.siteUrl?.trim();
  if (!siteUrl) {
    try {
      const parsed = new URL(link.url);
      const layouts = parsed.pathname.toLowerCase().indexOf('/_layouts');
      const basePath = layouts > 0 ? parsed.pathname.slice(0, layouts) : '';
      siteUrl = `${parsed.origin}${basePath}`;
    } catch {
      siteUrl = undefined;
    }
  }
  const direct = directOfficeFileUrl({
    webDavUrl: item.webDavUrl,
    name: filename,
    parentPath: item.parentReference?.path,
    siteUrl,
  });
  return {
    driveId,
    itemId: item.id,
    eTag: itemFingerprint(item),
    filename,
    webUrl,
    lastModifiedDateTime: item.lastModifiedDateTime,
    lastModifiedByName: lastModifiedByName(item),
    extension: link.extension,
    officeProtocolUri: officeDesktopProtocolUri(link.extension, direct),
  };
}

/**
 * Official Microsoft Office Online embed via Graph `POST .../preview`.
 * The returned `getUrl` is short-lived — never cache or log it.
 */
export async function createOneDriveEmbedPreview(args: ResolveArgs): Promise<OneDriveEmbedPreview> {
  const link = requireLink(args.url, args.hosts);
  if (!shouldUseOfficeEmbedPreview(link.extension)) {
    throw new OneDrivePreviewError(
      'not_a_file',
      'Official Office preview is not available for this file type.',
      400,
    );
  }
  const fetchGraph = args.fetchGraph ?? defaultFetch;
  const item = await resolveItem(fetchGraph, args.accessToken, link);
  const meta = toMeta(item, link);

  const response = await fetchGraph(
    `${GRAPH_ORIGIN}/v1.0/drives/${encodeURIComponent(meta.driveId)}/items/${encodeURIComponent(meta.itemId)}/preview`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${args.accessToken}`,
        Accept: 'application/json',
        'Content-Type': 'application/json',
      },
      body: '{}',
      redirect: 'manual',
    },
  );
  if (response.status < 200 || response.status >= 300) {
    throw statusError(response.status);
  }
  const body = await readJson(response);
  const getUrl = typeof body.getUrl === 'string' ? body.getUrl.trim() : '';
  if (!getUrl) {
    throw new OneDrivePreviewError('graph_failed', 'Could not open this file.', 502);
  }

  return {
    getUrl,
    webUrl: meta.webUrl,
    driveId: meta.driveId,
    itemId: meta.itemId,
    eTag: meta.eTag,
    filename: meta.filename,
    extension: meta.extension,
    lastModifiedDateTime: meta.lastModifiedDateTime,
    lastModifiedByName: meta.lastModifiedByName,
    officeProtocolUri: meta.officeProtocolUri,
  };
}

/**
 * Lightweight eTag / last-modified check for an open OneDrive document.
 * Prefer driveId+itemId when known; otherwise resolve from the SharePoint URL.
 */
export async function getOneDriveItemMeta(
  args: ResolveArgs & { driveId?: string; itemId?: string },
): Promise<OneDriveItemMeta> {
  const link = requireLink(args.url, args.hosts);
  const fetchGraph = args.fetchGraph ?? defaultFetch;

  if (args.driveId && args.itemId) {
    const body = await graphJson(
      fetchGraph,
      args.accessToken,
      `${GRAPH_ORIGIN}/v1.0/drives/${encodeURIComponent(args.driveId)}/items/${encodeURIComponent(args.itemId)}?$select=${META_SELECT}`,
    );
    const eTag = typeof body.eTag === 'string' ? body.eTag : '';
    if (!eTag) {
      throw new OneDrivePreviewError('not_found', 'This file could not be found.', 404);
    }
    const modified = body.lastModifiedBy as DriveItem['lastModifiedBy'] | undefined;
    return {
      driveId: args.driveId,
      itemId: args.itemId,
      eTag,
      filename: link.filename,
      webUrl: link.url,
      lastModifiedDateTime:
        typeof body.lastModifiedDateTime === 'string' ? body.lastModifiedDateTime : undefined,
      lastModifiedByName: lastModifiedByName({ id: args.itemId, lastModifiedBy: modified }),
      extension: link.extension,
      officeProtocolUri: null,
    };
  }

  const item = await resolveItem(fetchGraph, args.accessToken, link);
  return toMeta(item, link);
}

/** Original SharePoint/OneDrive file bytes (not a Gotenberg PDF). */
export async function downloadOneDriveOriginal(
  args: ResolveArgs,
): Promise<{ buffer: Buffer; filename: string; extension: SharePointDocumentLink['extension'] }> {
  const resolved = await resolveOneDriveFile(args);
  return {
    buffer: resolved.bytes,
    filename: resolved.filename,
    extension: resolved.extension,
  };
}

/**
 * Preview bytes for the Documents panel (Gotenberg fallback path).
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
  const fingerprint = itemFingerprint(item);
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
