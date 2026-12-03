import { apiBaseUrl } from 'librechat-data-provider';
import { getDocumentViewerKind } from './kinds';

const DOCUMENT_EXT =
  /\.(pdf|pptx?|docx?|xlsx?|csv|tsv|odp|odt|ods|png|jpe?g|gif|webp|bmp|svg|txt|md|markdown)(?:[?#]|$)/i;

function hostnameOf(url: string): string | null {
  try {
    return new URL(
      url,
      typeof window !== 'undefined' ? window.location.origin : undefined,
    ).hostname.toLowerCase();
  } catch {
    return null;
  }
}

function apiHostname(): string | null {
  try {
    return new URL(
      apiBaseUrl(),
      typeof window !== 'undefined' ? window.location.origin : undefined,
    ).hostname.toLowerCase();
  } catch {
    return null;
  }
}

/**
 * Extract owned-file coordinates from LibreChat download URLs so the panel
 * uses ACL'd `/api/files/...` routes instead of the remote proxy.
 */
export function parseOwnedFileFromHref(
  href: string,
  userId?: string,
): { fileId: string; filename: string; userId?: string } | null {
  try {
    const url = new URL(href, typeof window !== 'undefined' ? window.location.href : undefined);
    const path = `${url.pathname}${url.search}`;
    const patterns = [
      /\/api\/files\/download\/([^/]+)\/([^/]+)(?:\/([^/?#]+))?/i,
      /\/files\/download\/([^/]+)\/([^/]+)(?:\/([^/?#]+))?/i,
      userId
        ? new RegExp(`(?:files|outputs)/${userId}/([^/]+)/([^/?#]+)`, 'i')
        : /(?:files|outputs)\/([^/]+)\/([^/]+)\/([^/?#]+)/i,
    ];
    for (const pattern of patterns) {
      const match = path.match(pattern) ?? href.match(pattern);
      if (!match) {
        continue;
      }
      if (pattern.source.includes('download')) {
        const ownerId = match[1];
        const fileId = match[2];
        const filename = decodeURIComponent(match[3] || fileId);
        return { fileId, filename, userId: ownerId };
      }
      if (userId) {
        return {
          fileId: match[1],
          filename: decodeURIComponent(match[2]),
          userId,
        };
      }
      return {
        userId: match[1],
        fileId: match[2],
        filename: decodeURIComponent(match[3]),
      };
    }
  } catch {
    return null;
  }
  return null;
}

export function filenameFromDocumentHref(href: string): string {
  try {
    const url = new URL(href, typeof window !== 'undefined' ? window.location.href : undefined);
    const last = url.pathname.split('/').filter(Boolean).pop() || 'document';
    return decodeURIComponent(last);
  } catch {
    const bare = href.split('?')[0].split('/').filter(Boolean).pop() || 'document';
    try {
      return decodeURIComponent(bare);
    } catch {
      return bare;
    }
  }
}

/** Absolute http(s) href for proxying; relative paths resolve against the page. */
export function absoluteDocumentHref(href: string): string | null {
  try {
    const url = new URL(href, typeof window !== 'undefined' ? window.location.href : undefined);
    if (url.protocol !== 'http:' && url.protocol !== 'https:') {
      return null;
    }
    return url.href;
  } catch {
    return null;
  }
}

export function isAllowedDocumentHost(href: string, extraHosts: string[] | undefined): boolean {
  const host = hostnameOf(href);
  if (!host) {
    return false;
  }
  if (typeof window !== 'undefined' && host === window.location.hostname.toLowerCase()) {
    return true;
  }
  const apiHost = apiHostname();
  if (apiHost && host === apiHost) {
    return true;
  }
  const allowed = (extraHosts ?? []).map((h) => h.toLowerCase());
  return allowed.includes(host);
}

export function isPreviewableDocumentHref(href: string, extraHosts: string[] | undefined): boolean {
  if (
    !href ||
    href.startsWith('#') ||
    href.startsWith('mailto:') ||
    href.startsWith('javascript:')
  ) {
    return false;
  }
  const absolute = absoluteDocumentHref(href);
  if (!absolute || !isAllowedDocumentHost(absolute, extraHosts)) {
    return false;
  }
  const filename = filenameFromDocumentHref(absolute);
  if (!DOCUMENT_EXT.test(filename) && !DOCUMENT_EXT.test(absolute)) {
    return false;
  }
  return getDocumentViewerKind(filename) !== false;
}
