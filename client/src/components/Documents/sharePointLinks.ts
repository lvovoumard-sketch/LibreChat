/**
 * SharePoint / OneDrive file links in agent markdown → Documents panel chips.
 */

export const DEFAULT_SHAREPOINT_DOCUMENT_HOSTS: readonly string[] = [
  'coverseal-my.sharepoint.com',
  'coverseal.sharepoint.com',
];

const FILE_EXT_IN_PATH = /\.(pdf|pptx|docx|xlsx|csv)(?:$|[?#/])/i;

const OFFICE_FILE_EXTS = new Set(['pdf', 'pptx', 'docx', 'xlsx', 'csv']);

export function parseSharePointDocumentHosts(raw?: string | string[] | null): string[] {
  if (raw == null) {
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

function hostnameOf(href: string): string | null {
  try {
    return new URL(href).hostname.toLowerCase();
  } catch {
    return null;
  }
}

/** Host ends with `.sharepoint.com` and is on the configured allowlist. */
export function isSharePointDocumentHost(
  href: string,
  allowedHosts: string[] = [...DEFAULT_SHAREPOINT_DOCUMENT_HOSTS],
): boolean {
  const host = hostnameOf(href);
  if (!host || !host.endsWith('.sharepoint.com')) {
    return false;
  }
  const allowed = allowedHosts.map((h) => h.toLowerCase());
  return allowed.includes(host);
}

/**
 * True when the URL designates a file: `file` query param, or a known
 * extension in the path (pdf/pptx/docx/xlsx/csv).
 */
export function isSharePointFileUrl(href: string): boolean {
  try {
    const url = new URL(href);
    const fileParam = url.searchParams.get('file');
    if (fileParam && fileParam.trim()) {
      return true;
    }
    return FILE_EXT_IN_PATH.test(url.pathname);
  } catch {
    return false;
  }
}

export function isSharePointFileLink(href: string, allowedHosts?: string[] | null): boolean {
  if (!href || href.startsWith('#') || href.startsWith('mailto:')) {
    return false;
  }
  const hosts = parseSharePointDocumentHosts(allowedHosts);
  if (!isSharePointDocumentHost(href, hosts)) {
    return false;
  }
  return isSharePointFileUrl(href);
}

/** Display name from `file` query (URL-decoded) or last path segment. */
export function filenameFromSharePointHref(href: string): string {
  try {
    const url = new URL(href);
    const fileParam = url.searchParams.get('file');
    if (fileParam && fileParam.trim()) {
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
  } catch {
    return 'document';
  }
}

export function extensionFromSharePointFilename(filename: string): string {
  const dot = filename.lastIndexOf('.');
  return dot > 0 ? filename.slice(dot + 1).toLowerCase() : '';
}

export function isSharePointPreviewableExtension(filename: string): boolean {
  return OFFICE_FILE_EXTS.has(extensionFromSharePointFilename(filename));
}

/**
 * CommonMark keeps balanced parentheses in destinations, but some pipelines
 * still truncate at the first `)`. Append trailing text (up to whitespace)
 * until `file=` ends with a known office extension.
 */
export function repairSharePointMarkdownHref(href: string, trailingText?: string): string {
  if (!href || !trailingText) {
    return href;
  }
  if (!href.includes('sharepoint.com') || !href.includes('file=')) {
    return href;
  }
  try {
    const currentFile = new URL(href).searchParams.get('file') || '';
    if (/\.(pdf|pptx|docx|xlsx|csv)$/i.test(currentFile)) {
      return href;
    }
    const addition = trailingText.match(/^[^\s<]+/)?.[0] ?? '';
    if (!addition) {
      return href;
    }
    const repaired = `${href}${addition}`;
    const repairedFile = new URL(repaired).searchParams.get('file') || '';
    return /\.(pdf|pptx|docx|xlsx|csv)$/i.test(repairedFile) ? repaired : href;
  } catch {
    return href;
  }
}

/**
 * Extract the first markdown `[label](sharepoint-url)` whose destination is a
 * SharePoint file link. Tolerates parentheses and `%7B` / `%7D` in the URL by
 * tracking balanced parentheses in the destination (CommonMark-style).
 */
export function extractSharePointMarkdownLink(
  markdown: string,
  allowedHosts?: string[] | null,
): { label: string; href: string } | null {
  if (!markdown) {
    return null;
  }
  const startRe = /\[([^\]]*)\]\((https?:\/\/)/gi;
  let start: RegExpExecArray | null;
  while ((start = startRe.exec(markdown)) != null) {
    const label = start[1];
    const hrefStart = start.index + start[0].length - start[2].length;
    let i = hrefStart;
    let depth = 0;
    while (i < markdown.length) {
      const ch = markdown[i];
      if (ch === '(') {
        depth += 1;
      } else if (ch === ')') {
        if (depth === 0) {
          break;
        }
        depth -= 1;
      } else if (/\s/.test(ch) && depth === 0) {
        break;
      }
      i += 1;
    }
    if (i >= markdown.length || markdown[i] !== ')') {
      continue;
    }
    const href = markdown.slice(hrefStart, i);
    if (isSharePointFileLink(href, allowedHosts)) {
      return { label, href };
    }
  }
  return null;
}
