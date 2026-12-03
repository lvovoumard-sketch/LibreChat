/**
 * Resolve a OneDrive / SharePoint file URL via Microsoft Graph (OBO token),
 * download content, and optionally convert office formats to PDF.
 */

import { convertOfficeDocumentToPdf, isGotenbergConvertibleExtension } from './gotenberg';
import { getOrConvertOfficePdf, officePdfCacheKey } from './officePdfCache';

export const DEFAULT_ONEDRIVE_PREVIEW_MAX_BYTES: number = 25 * 1024 * 1024;

export const DEFAULT_SHAREPOINT_DOCUMENT_HOSTS: readonly string[] = [
  'coverseal-my.sharepoint.com',
  'coverseal.sharepoint.com',
];

const FILE_EXT_IN_PATH: RegExp = /\.(pdf|pptx|docx|xlsx|csv)(?:$|[?#/])/i;

export type OneDrivePreviewCode =
  | 'invalid_url'
  | 'invalid_host'
  | 'reauthenticate'
  | 'forbidden'
  | 'not_found'
  | 'too_large'
  | 'obo_failed'
  | 'graph_error'
  | 'conversion_failed';

export class OneDrivePreviewError extends Error {
  override readonly name = 'OneDrivePreviewError';
  constructor(
    message: string,
    readonly code: OneDrivePreviewCode,
    readonly status: number,
    readonly error_description?: string,
  ) {
    super(message);
  }
}

export type GraphDriveItem = {
  id: string;
  name?: string;
  size?: number;
  eTag?: string;
  cTag?: string;
  file?: { mimeType?: string };
  parentReference?: { driveId?: string; siteId?: string };
  sharepointIds?: {
    listItemUniqueId?: string;
    listId?: string;
    siteId?: string;
    siteUrl?: string;
  };
  '@microsoft.graph.downloadUrl'?: string;
};

export type GraphFetch = (
  input: string,
  init?: {
    method?: string;
    headers?: Record<string, string>;
    body?: string;
  },
) => Promise<{
  ok: boolean;
  status: number;
  headers: { get(name: string): string | null };
  json(): Promise<unknown>;
  arrayBuffer(): Promise<ArrayBuffer>;
  text(): Promise<string>;
}>;

export type OneDrivePreviewResult = {
  buffer: Buffer;
  contentType: string;
  filename: string;
  driveItemId: string;
  eTag?: string;
  converted: boolean;
};

export function parseSharePointDocumentHosts(raw?: string | string[] | null): string[] {
  if (raw == null || (typeof raw === 'string' && raw.trim() === '')) {
    return [...DEFAULT_SHAREPOINT_DOCUMENT_HOSTS];
  }
  const parts = Array.isArray(raw)
    ? raw
    : String(raw)
        .split(',')
        .map((part) => part.trim())
        .filter(Boolean);
  const hosts = parts
    .map((host) =>
      host
        .replace(/^https?:\/\//i, '')
        .split('/')[0]
        .split(':')[0]
        .toLowerCase(),
    )
    .filter(Boolean);
  return hosts.length > 0 ? hosts : [...DEFAULT_SHAREPOINT_DOCUMENT_HOSTS];
}

export function getSharePointDocumentHosts(): string[] {
  return parseSharePointDocumentHosts(process.env.SHAREPOINT_DOCUMENT_HOSTS);
}

export function assertSharePointPreviewUrl(
  input: string,
  allowedHosts: string[] = getSharePointDocumentHosts(),
): URL {
  let url: URL;
  try {
    url = new URL(input);
  } catch {
    throw new OneDrivePreviewError('Invalid URL', 'invalid_url', 400);
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') {
    throw new OneDrivePreviewError('Invalid URL protocol', 'invalid_url', 400);
  }
  const host = url.hostname.toLowerCase();
  if (!host.endsWith('.sharepoint.com')) {
    throw new OneDrivePreviewError('Host is not a SharePoint host', 'invalid_host', 403);
  }
  const allowed = allowedHosts.map((h) => h.toLowerCase());
  if (!allowed.includes(host)) {
    throw new OneDrivePreviewError('Host is not allowed', 'invalid_host', 403);
  }
  const fileParam = url.searchParams.get('file');
  if (!fileParam?.trim() && !FILE_EXT_IN_PATH.test(url.pathname)) {
    throw new OneDrivePreviewError('URL does not designate a file', 'invalid_url', 400);
  }
  return url;
}

/** Base64url encoding for Graph sharing tokens (`u!…`). */
export function toGraphShareId(sharingUrl: string): string {
  const base64 = Buffer.from(sharingUrl, 'utf8').toString('base64');
  return `u!${base64.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '')}`;
}

export function filenameFromSharePointUrl(url: URL): string {
  const fileParam = url.searchParams.get('file');
  if (fileParam?.trim()) {
    try {
      return decodeURIComponent(fileParam.replace(/\+/g, ' '));
    } catch {
      return fileParam;
    }
  }
  const last = url.pathname.split('/').filter(Boolean).pop() || 'document';
  try {
    return decodeURIComponent(last);
  } catch {
    return last;
  }
}

/** Normalize `{GUID}` / `%7BGUID%7D` / bare GUID → uppercase GUID. */
export function normalizeListItemUniqueId(sourcedoc: string | null): string | null {
  if (!sourcedoc) {
    return null;
  }
  let value = sourcedoc.trim();
  try {
    value = decodeURIComponent(value);
  } catch {
    /* keep raw */
  }
  const match = value.match(
    /([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})/,
  );
  return match ? match[1].toUpperCase() : null;
}

export function sitePathBeforeLayouts(url: URL): string {
  const marker = '/_layouts';
  const path = url.pathname;
  const idx = path.toLowerCase().indexOf(marker);
  if (idx <= 0) {
    return '/';
  }
  const before = path.slice(0, idx);
  return before.endsWith('/') ? before.slice(0, -1) || '/' : before || '/';
}

function extensionOf(filename: string): string {
  const dot = filename.lastIndexOf('.');
  return dot > 0 ? filename.slice(dot + 1).toLowerCase() : '';
}

function mimeForExtension(ext: string): string {
  switch (ext) {
    case 'pdf':
      return 'application/pdf';
    case 'csv':
      return 'text/csv';
    case 'pptx':
      return 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    case 'docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    default:
      return 'application/octet-stream';
  }
}

async function graphJson<T>(
  fetchImpl: GraphFetch,
  token: string,
  url: string,
  init?: { method?: string; body?: string },
): Promise<{ status: number; data: T | null; ok: boolean }> {
  const response = await fetchImpl(url, {
    method: init?.method || 'GET',
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/json',
      ...(init?.body ? { 'Content-Type': 'application/json' } : {}),
    },
    body: init?.body,
  });
  if (!response.ok) {
    return { status: response.status, data: null, ok: false };
  }
  try {
    const data = (await response.json()) as T;
    return { status: response.status, data, ok: true };
  } catch {
    return { status: response.status, data: null, ok: false };
  }
}

function mapGraphStatus(status: number, fallback: string): OneDrivePreviewError {
  if (status === 401) {
    return new OneDrivePreviewError('Reauthentication required', 'reauthenticate', 401, fallback);
  }
  if (status === 403) {
    return new OneDrivePreviewError('Access denied', 'forbidden', 403, fallback);
  }
  if (status === 404) {
    return new OneDrivePreviewError('File not found', 'not_found', 404, fallback);
  }
  return new OneDrivePreviewError(fallback || 'Graph request failed', 'graph_error', status || 502);
}

/**
 * Resolve a sharing / Doc.aspx URL to a driveItem.
 * 1) GET /shares/u!{base64url}/driveItem
 * 2) Doc.aspx fallback: site by host:path, search by file name, match listItemUniqueId
 */
export async function resolveDriveItemFromShareUrl(
  shareUrl: string,
  accessToken: string,
  fetchImpl: GraphFetch = fetch as GraphFetch,
): Promise<GraphDriveItem> {
  const url = assertSharePointPreviewUrl(shareUrl);
  const shareId = toGraphShareId(url.href);
  /* shareId is already base64url (`u!…`); do not encode — Graph expects the literal form. */
  const shareEndpoint = `https://graph.microsoft.com/v1.0/shares/${shareId}/driveItem`;

  const shared = await graphJson<GraphDriveItem>(fetchImpl, accessToken, shareEndpoint);
  if (shared.ok && shared.data?.id) {
    return shared.data;
  }

  const isDocAspx =
    url.pathname.toLowerCase().includes('/_layouts/') && url.searchParams.has('sourcedoc');
  if (!isDocAspx) {
    throw mapGraphStatus(shared.status, 'Could not resolve sharing link');
  }

  return resolveDocAspxDriveItem(url, accessToken, fetchImpl);
}

type GraphSite = { id: string; displayName?: string };
type GraphSearchHit = {
  hitsContainers?: Array<{
    hits?: Array<{
      resource?: GraphDriveItem & { '@odata.type'?: string };
    }>;
  }>;
};
type GraphChildren = { value?: GraphDriveItem[] };

export async function resolveDocAspxDriveItem(
  url: URL,
  accessToken: string,
  fetchImpl: GraphFetch = fetch as GraphFetch,
): Promise<GraphDriveItem> {
  const host = url.hostname.toLowerCase();
  const sitePath = sitePathBeforeLayouts(url);
  const sitePathEncoded = sitePath === '/' ? ':' : `:${sitePath}:`;
  const siteEndpoint = `https://graph.microsoft.com/v1.0/sites/${host}${sitePathEncoded}`;

  const siteRes = await graphJson<GraphSite>(fetchImpl, accessToken, siteEndpoint);
  if (!siteRes.ok || !siteRes.data?.id) {
    throw mapGraphStatus(siteRes.status, 'Could not resolve SharePoint site');
  }

  const filename = filenameFromSharePointUrl(url);
  const uniqueId = normalizeListItemUniqueId(url.searchParams.get('sourcedoc'));

  /* Prefer drive search scoped to the site. */
  const searchEndpoint = `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(siteRes.data.id)}/drive/root/search(q='${filename.replace(/'/g, "''")}')`;
  const searchRes = await graphJson<{ value?: GraphDriveItem[] }>(
    fetchImpl,
    accessToken,
    searchEndpoint,
  );

  const candidates: GraphDriveItem[] = [];
  if (searchRes.ok && Array.isArray(searchRes.data?.value)) {
    candidates.push(...searchRes.data.value);
  }

  if (candidates.length === 0) {
    /* Fallback: Microsoft Search API across the site. */
    const body = JSON.stringify({
      requests: [
        {
          entityTypes: ['driveItem'],
          query: { queryString: filename },
          from: 0,
          size: 25,
        },
      ],
    });
    const msSearch = await graphJson<GraphSearchHit>(
      fetchImpl,
      accessToken,
      'https://graph.microsoft.com/v1.0/search/query',
      { method: 'POST', body },
    );
    if (msSearch.ok && msSearch.data?.hitsContainers) {
      for (const container of msSearch.data.hitsContainers) {
        for (const hit of container.hits || []) {
          if (hit.resource?.id) {
            candidates.push(hit.resource);
          }
        }
      }
    }
  }

  if (candidates.length === 0) {
    /* Last resort: list children named like the file under default drive root. */
    const childrenRes = await graphJson<GraphChildren>(
      fetchImpl,
      accessToken,
      `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(siteRes.data.id)}/drive/root/children`,
    );
    if (childrenRes.ok && childrenRes.data?.value) {
      candidates.push(...childrenRes.data.value);
    }
  }

  const matched = pickDriveItem(candidates, filename, uniqueId);
  if (!matched) {
    throw new OneDrivePreviewError('File not found on site', 'not_found', 404);
  }
  return matched;
}

export function pickDriveItem(
  items: GraphDriveItem[],
  filename: string,
  listItemUniqueId: string | null,
): GraphDriveItem | null {
  const lowerName = filename.toLowerCase();
  const byName = items.filter((item) => (item.name || '').toLowerCase() === lowerName);
  const pool = byName.length > 0 ? byName : items;

  if (listItemUniqueId) {
    const byId = pool.find((item) => {
      const id = item.sharepointIds?.listItemUniqueId;
      return id && id.replace(/[{}]/g, '').toUpperCase() === listItemUniqueId;
    });
    if (byId) {
      return byId;
    }
  }

  return pool[0] || null;
}

async function downloadDriveItemContent(
  item: GraphDriveItem,
  accessToken: string,
  maxBytes: number,
  fetchImpl: GraphFetch,
): Promise<Buffer> {
  if (typeof item.size === 'number' && item.size > maxBytes) {
    throw new OneDrivePreviewError('File too large', 'too_large', 413);
  }

  const driveId = item.parentReference?.driveId;
  const itemId = item.id;
  let downloadUrl = item['@microsoft.graph.downloadUrl'];

  if (!downloadUrl && driveId && itemId) {
    downloadUrl = `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/content`;
  } else if (!downloadUrl && itemId) {
    downloadUrl = `https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(itemId)}/content`;
  }

  if (!downloadUrl) {
    throw new OneDrivePreviewError('No download URL for drive item', 'graph_error', 502);
  }

  const response = await fetchImpl(downloadUrl, {
    method: 'GET',
    headers: downloadUrl.includes('graph.microsoft.com')
      ? { Authorization: `Bearer ${accessToken}`, Accept: '*/*' }
      : { Accept: '*/*' },
  });

  if (!response.ok) {
    throw mapGraphStatus(response.status, `Download failed (${response.status})`);
  }

  const lengthHeader = response.headers.get('content-length');
  if (lengthHeader) {
    const declared = Number.parseInt(lengthHeader, 10);
    if (Number.isFinite(declared) && declared > maxBytes) {
      throw new OneDrivePreviewError('File too large', 'too_large', 413);
    }
  }

  const arrayBuffer = await response.arrayBuffer();
  if (arrayBuffer.byteLength > maxBytes) {
    throw new OneDrivePreviewError('File too large', 'too_large', 413);
  }
  return Buffer.from(arrayBuffer);
}

export type PreviewOneDriveFileParams = {
  url: string;
  accessToken: string;
  convert?: boolean;
  maxBytes?: number;
  fetchImpl?: GraphFetch;
  allowedHosts?: string[];
};

/**
 * Resolve, download, and optionally convert a OneDrive/SharePoint file for the
 * Documents panel. Cache key = driveItem id + eTag.
 */
export async function previewOneDriveFile(
  params: PreviewOneDriveFileParams,
): Promise<OneDrivePreviewResult> {
  const {
    accessToken,
    convert = true,
    maxBytes = DEFAULT_ONEDRIVE_PREVIEW_MAX_BYTES,
    fetchImpl = fetch as GraphFetch,
  } = params;

  assertSharePointPreviewUrl(params.url, params.allowedHosts ?? getSharePointDocumentHosts());

  const item = await resolveDriveItemFromShareUrl(params.url, accessToken, fetchImpl);
  const filename = item.name || filenameFromSharePointUrl(new URL(params.url));
  const ext = extensionOf(filename);
  const buffer = await downloadDriveItemContent(item, accessToken, maxBytes, fetchImpl);

  const fingerprint = item.eTag || item.cTag || String(item.size ?? buffer.length);
  const shouldConvert =
    convert && ext !== 'pdf' && ext !== 'csv' && isGotenbergConvertibleExtension(ext);

  if (shouldConvert) {
    const cacheKey = officePdfCacheKey(`onedrive:${item.id}`, fingerprint);
    try {
      const pdf = await getOrConvertOfficePdf(cacheKey, () =>
        convertOfficeDocumentToPdf(buffer, filename, ext),
      );
      return {
        buffer: pdf,
        contentType: 'application/pdf',
        filename: filename.replace(/\.[^.]+$/i, '') + '.pdf',
        driveItemId: item.id,
        eTag: item.eTag,
        converted: true,
      };
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Conversion failed';
      throw new OneDrivePreviewError(message, 'conversion_failed', 422, message);
    }
  }

  /* PDF and other non-converted types also use id+eTag cache for raw bytes when converted=false path skipped. */
  if (convert && ext === 'pdf') {
    const cacheKey = officePdfCacheKey(`onedrive:${item.id}:pdf`, fingerprint);
    const cached = await getOrConvertOfficePdf(cacheKey, async () => buffer);
    return {
      buffer: cached,
      contentType: 'application/pdf',
      filename,
      driveItemId: item.id,
      eTag: item.eTag,
      converted: false,
    };
  }

  return {
    buffer,
    contentType: item.file?.mimeType || mimeForExtension(ext),
    filename,
    driveItemId: item.id,
    eTag: item.eTag,
    converted: false,
  };
}
