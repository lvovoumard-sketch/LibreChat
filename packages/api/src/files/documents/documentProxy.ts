import { Readable } from 'stream';
import { pipeline } from 'stream/promises';
import {
  assertRemoteFileURL,
  assertRemoteFileContentLength,
  createRemoteFileByteLimitTransform,
  getRemoteFileFetchMaxBytes,
  getRemoteFileFetchTimeoutMs,
} from '../../storage/url';

export class DocumentProxyForbiddenError extends Error {
  override readonly name = 'DocumentProxyForbiddenError';
}

export class DocumentProxyFetchError extends Error {
  override readonly name = 'DocumentProxyFetchError';
  constructor(
    message: string,
    readonly status?: number,
  ) {
    super(message);
  }
}

/** Hostnames (no port) allowed for Documents remote fetch, plus DOMAIN_* hosts. */
export function parseDocumentProxyAllowedHosts(raw?: string | null): string[] {
  if (raw == null || raw.trim() === '') {
    return [];
  }
  return raw
    .split(',')
    .map((part) => part.trim().toLowerCase())
    .filter(Boolean)
    .map(
      (host) =>
        host
          .replace(/^https?:\/\//, '')
          .split('/')[0]
          .split(':')[0],
    )
    .filter(Boolean);
}

export function getDocumentProxyAllowedHosts(): string[] {
  const fromEnv = parseDocumentProxyAllowedHosts(process.env.DOCUMENT_PROXY_ALLOWED_HOSTS);
  const domainHosts = [process.env.DOMAIN_CLIENT, process.env.DOMAIN_SERVER]
    .filter(Boolean)
    .flatMap((value) => {
      try {
        return [new URL(value as string).hostname.toLowerCase()];
      } catch {
        return [];
      }
    });
  return [...new Set([...fromEnv, ...domainHosts])];
}

export function isDocumentProxyHostAllowed(hostname: string, allowedHosts: string[]): boolean {
  return allowedHosts.includes(hostname.toLowerCase());
}

/**
 * Only http(s) URLs whose hostname is on DOCUMENT_PROXY_ALLOWED_HOSTS
 * (plus DOMAIN_CLIENT / DOMAIN_SERVER). No arbitrary outbound fetches.
 */
export function assertDocumentProxyUrl(input: string): URL {
  const href = assertRemoteFileURL(input);
  const parsed = new URL(href);
  const allowed = getDocumentProxyAllowedHosts();
  if (!isDocumentProxyHostAllowed(parsed.hostname, allowed)) {
    throw new DocumentProxyForbiddenError('Host is not on the document proxy allowlist');
  }
  return parsed;
}

export type ProxiedDocument = {
  buffer: Buffer;
  contentType: string | null;
  filename: string;
};

function filenameFromUrl(url: URL): string {
  const last = url.pathname.split('/').filter(Boolean).pop() || 'document';
  try {
    return decodeURIComponent(last);
  } catch {
    return last;
  }
}

export async function fetchAllowlistedDocument(
  input: string,
  maxBytes: number = Math.min(getRemoteFileFetchMaxBytes(), 25 * 1024 * 1024),
): Promise<ProxiedDocument> {
  const url = assertDocumentProxyUrl(input);
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), getRemoteFileFetchTimeoutMs());

  try {
    const response = await fetch(url.href, {
      method: 'GET',
      redirect: 'manual',
      signal: controller.signal,
      headers: { Accept: '*/*' },
    });

    if (response.status >= 300 && response.status < 400) {
      throw new DocumentProxyFetchError(
        'Redirects are not followed for document proxy',
        response.status,
      );
    }
    if (!response.ok || !response.body) {
      throw new DocumentProxyFetchError(`Upstream returned ${response.status}`, response.status);
    }

    assertRemoteFileContentLength(response.headers, maxBytes);

    const nodeStream = Readable.fromWeb(response.body as import('stream/web').ReadableStream);
    const chunks: Buffer[] = [];
    const limiter = createRemoteFileByteLimitTransform(maxBytes);
    limiter.on('data', (chunk: Buffer) => {
      chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
    });
    await pipeline(nodeStream, limiter);

    return {
      buffer: Buffer.concat(chunks),
      contentType: response.headers.get('content-type'),
      filename: filenameFromUrl(url),
    };
  } catch (error) {
    if (error instanceof DocumentProxyForbiddenError || error instanceof DocumentProxyFetchError) {
      throw error;
    }
    if (error instanceof Error && error.name === 'AbortError') {
      throw new DocumentProxyFetchError('Document proxy fetch timed out', 504);
    }
    throw new DocumentProxyFetchError(
      error instanceof Error ? error.message : 'Document proxy fetch failed',
    );
  } finally {
    clearTimeout(timeout);
  }
}
