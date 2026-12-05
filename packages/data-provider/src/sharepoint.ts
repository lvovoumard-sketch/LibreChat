/** SharePoint hosts whose file links open in the Documents panel. */
export const DEFAULT_SHAREPOINT_DOCUMENT_HOSTS = [
  'coverseal-my.sharepoint.com',
  'coverseal.sharepoint.com',
] as const;

const PREVIEW_EXTENSIONS = new Set(['pdf', 'pptx', 'docx', 'xlsx', 'csv']);

export type SharePointPreviewExtension = 'pdf' | 'pptx' | 'docx' | 'xlsx' | 'csv';

export type SharePointDocumentLink = {
  /** Original URL, including `%7B` and parentheses. Sent to Graph as-is. */
  url: string;
  filename: string;
  extension: SharePointPreviewExtension;
  /** `sourcedoc` GUID without braces, when the link is a Doc.aspx URL. */
  sourcedoc?: string;
  docAspx: boolean;
};

function extensionOf(name: string): string {
  const base = name.split(/[?#]/)[0] ?? '';
  const slash = Math.max(base.lastIndexOf('/'), base.lastIndexOf('\\'));
  const leaf = slash >= 0 ? base.slice(slash + 1) : base;
  const dot = leaf.lastIndexOf('.');
  if (dot <= 0 || dot === leaf.length - 1) {
    return '';
  }
  return leaf.slice(dot + 1).toLowerCase();
}

function leafName(pathname: string): string {
  const leaf = pathname.split('/').filter(Boolean).pop() || '';
  try {
    return decodeURIComponent(leaf);
  } catch {
    return leaf;
  }
}

/** Hostname only, and only when it is a SharePoint host (`*.sharepoint.com`). */
export function normalizeSharePointHost(value: string): string | null {
  const trimmed = value.trim().toLowerCase();
  if (!trimmed) {
    return null;
  }
  const host =
    trimmed
      .replace(/^https?:\/\//, '')
      .split('/')[0]
      ?.split(':')[0] ?? '';
  if (!host.endsWith('.sharepoint.com')) {
    return null;
  }
  return host;
}

/**
 * Configured hosts, or the built-in defaults when nothing is set.
 * Entries that are not `*.sharepoint.com` are dropped.
 */
export function resolveSharePointDocumentHosts(configured?: readonly string[] | null): string[] {
  if (configured == null || configured.length === 0) {
    return [...DEFAULT_SHAREPOINT_DOCUMENT_HOSTS];
  }
  const hosts = [
    ...new Set(configured.map((entry) => normalizeSharePointHost(entry)).filter(Boolean)),
  ] as string[];
  return hosts;
}

export function isSharePointDocumentHost(
  hostname: string,
  configured?: readonly string[] | null,
): boolean {
  const host = hostname.toLowerCase();
  if (!host.endsWith('.sharepoint.com')) {
    return false;
  }
  return resolveSharePointDocumentHosts(configured).includes(host);
}

function normalizeGuid(value: string): string | undefined {
  const stripped = value.replace(/[{}]/g, '').trim();
  if (
    !/^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/.test(stripped)
  ) {
    return undefined;
  }
  return stripped.toUpperCase();
}

/**
 * A SharePoint file link: allowlisted `*.sharepoint.com` host, and either a
 * `file` query parameter or a pdf/pptx/docx/xlsx/csv path segment.
 * Returns null for anything else. Does not rewrite percent-encoding.
 */
export function parseSharePointDocumentUrl(
  input: string,
  configured?: readonly string[] | null,
): SharePointDocumentLink | null {
  if (!input || input.length > 8000) {
    return null;
  }
  const trimmed = input.trim();
  let url: URL;
  try {
    url = new URL(trimmed);
  } catch {
    return null;
  }
  if (url.protocol !== 'https:' || !isSharePointDocumentHost(url.hostname, configured)) {
    return null;
  }

  const fileParam = url.searchParams.get('file')?.trim() ?? '';
  const paramExt = extensionOf(fileParam);
  const pathExt = extensionOf(leafName(url.pathname));
  let extension = '';
  if (PREVIEW_EXTENSIONS.has(paramExt)) {
    extension = paramExt;
  } else if (PREVIEW_EXTENSIONS.has(pathExt)) {
    extension = pathExt;
  }
  if (!extension) {
    return null;
  }

  const filename = PREVIEW_EXTENSIONS.has(paramExt) ? fileParam : leafName(url.pathname);
  const docAspx = url.pathname.toLowerCase().endsWith('/doc.aspx');
  const sourcedoc = normalizeGuid(url.searchParams.get('sourcedoc') ?? '');

  return {
    url: trimmed,
    filename,
    extension: extension as SharePointPreviewExtension,
    ...(sourcedoc ? { sourcedoc } : {}),
    docAspx,
  };
}

type MarkdownDestination = { url: string; end: number; angled: boolean };

/**
 * Read a markdown link destination starting at the `(` of `](`.
 * Parentheses inside the URL count when they are balanced, so a filename
 * such as `(version%202)` does not end the link.
 */
function readMarkdownDestination(text: string, openParen: number): MarkdownDestination | null {
  let i = openParen + 1;
  if (text[i] === '<') {
    const close = text.indexOf('>', i + 1);
    if (close < 0 || text[close + 1] !== ')') {
      return null;
    }
    return { url: text.slice(i + 1, close), end: close + 2, angled: true };
  }

  const start = i;
  let depth = 1;
  while (i < text.length && depth > 0) {
    const char = text[i];
    if (char === '\\') {
      i += 2;
      continue;
    }
    if (char === ' ' || char === '\n' || char === '\t') {
      return null;
    }
    if (char === '(') {
      depth += 1;
    } else if (char === ')') {
      depth -= 1;
      if (depth === 0) {
        return { url: text.slice(start, i), end: i + 1, angled: false };
      }
    }
    i += 1;
  }
  return null;
}

/** SharePoint file links in markdown, including balanced parentheses in the URL. */
export function sharePointLinksInMarkdown(
  markdown: string,
  configured?: readonly string[] | null,
): SharePointDocumentLink[] {
  const links: SharePointDocumentLink[] = [];
  let index = 0;
  while (index < markdown.length) {
    const found = markdown.indexOf('](', index);
    if (found < 0) {
      break;
    }
    const destination = readMarkdownDestination(markdown, found + 1);
    if (!destination) {
      index = found + 2;
      continue;
    }
    const parsed = parseSharePointDocumentUrl(destination.url, configured);
    if (parsed) {
      links.push(parsed);
    }
    index = destination.end;
  }
  return links;
}

/** Any `*.sharepoint.com` file URL, before the allowlist decides whether it becomes a chip. */
function isSharePointFileUrl(url: string): boolean {
  let hostname = '';
  try {
    hostname = new URL(url.trim()).hostname.toLowerCase();
  } catch {
    return false;
  }
  if (!hostname.endsWith('.sharepoint.com')) {
    return false;
  }
  return parseSharePointDocumentUrl(url, [hostname]) != null;
}

function rewritePlainLinks(markdown: string): string {
  let out = '';
  let index = 0;
  while (index < markdown.length) {
    const found = markdown.indexOf('](', index);
    if (found < 0) {
      out += markdown.slice(index);
      break;
    }
    const destination = readMarkdownDestination(markdown, found + 1);
    if (!destination) {
      out += markdown.slice(index, found + 2);
      index = found + 2;
      continue;
    }
    const needsWrap =
      !destination.angled &&
      (destination.url.includes('(') || destination.url.includes(')')) &&
      isSharePointFileUrl(destination.url);
    out += markdown.slice(index, found + 2);
    out += needsWrap ? `<${destination.url}>` : destination.url;
    out += ')';
    index = destination.end;
  }
  return out;
}

/**
 * Wrap SharePoint file URLs that contain raw parentheses in `<...>` so the
 * markdown parser keeps `(version 2)` inside the destination. `%7B` is left
 * untouched. The allowlist is applied later, when deciding to render a chip.
 * Fenced and inline code are not rewritten.
 */
export function protectSharePointMarkdownLinks(markdown: string): string {
  if (!markdown.includes('sharepoint.com') || !markdown.includes('](')) {
    return markdown;
  }
  const parts = markdown.split(/(```[\s\S]*?```|`[^`\n]*`)/g);
  return parts.map((part, index) => (index % 2 === 1 ? part : rewritePlainLinks(part))).join('');
}

/** Office formats that should try Graph `POST …/preview` before Gotenberg. */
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

/** True when the Graph eTag changed between two snapshots. */
export function didOneDriveEtagChange(
  previous: string | null | undefined,
  next: string | null | undefined,
): boolean {
  if (!previous || !next) {
    return false;
  }
  return previous !== next;
}

function officeScheme(extension: string | undefined): string | null {
  const ext = (extension ?? '').toLowerCase().replace(/^\./, '');
  if (ext === 'docx' || ext === 'doc' || ext === 'odt') {
    return 'ms-word';
  }
  if (ext === 'xlsx' || ext === 'xls' || ext === 'xlsm' || ext === 'ods') {
    return 'ms-excel';
  }
  if (ext === 'pptx' || ext === 'ppt' || ext === 'odp') {
    return 'ms-powerpoint';
  }
  return null;
}

/**
 * Direct file address for the desktop Office protocol.
 * Prefer Graph `webDavUrl`. Otherwise join the site and `parentReference.path` + name.
 * A Doc.aspx webUrl is not a file address and is not used.
 */
export function directOfficeFileUrl(input: {
  webDavUrl?: string | null;
  name?: string | null;
  parentPath?: string | null;
  siteUrl?: string | null;
}): string | null {
  const dav = input.webDavUrl?.trim();
  if (dav && /^https:\/\//i.test(dav)) {
    return dav;
  }
  const name = input.name?.trim();
  const parent = input.parentPath?.trim() ?? '';
  const site = input.siteUrl?.trim().replace(/\/+$/, '') ?? '';
  if (!name || !parent || !site) {
    return null;
  }
  const rootAt = parent.toLowerCase().indexOf('root:');
  if (rootAt >= 0) {
    let relative = parent.slice(rootAt + 'root:'.length);
    if (!relative.startsWith('/')) {
      relative = `/${relative}`;
    }
    return `${site}${relative.replace(/\/+$/, '')}/${name}`;
  }
  if (parent.startsWith('/personal/') || parent.startsWith('/sites/')) {
    try {
      const origin = new URL(site).origin;
      const folder = parent.replace(/\/+$/, '');
      return `${origin}${folder}/${name}`;
    } catch {
      return null;
    }
  }
  return null;
}

/**
 * Desktop Office protocol URI (`ms-excel:ofe|u|…`) for "Open in app".
 * `encodeURI` is applied to the file URL only, so spaces and accents are
 * escaped and the `ms-*:ofe|u|` prefix stays literal.
 */
export function officeDesktopProtocolUri(
  extension: string | undefined,
  fileUrl: string | null | undefined,
): string | null {
  const scheme = officeScheme(extension);
  const url = fileUrl?.trim();
  if (!scheme || !url) {
    return null;
  }
  return `${scheme}:ofe|u|${encodeURI(url)}`;
}
