import { sharePointLinksInMarkdown } from 'librechat-data-provider';

const MCP_SUFFIX = '_mcp_';
const EDIT_TOOL = /^(modifier_|annuler_|ajouter_|ecrire_)/;
const URL_FIELD = /["']?(?:webUrl|lien_ouvrir)["']?\s*[:=]\s*["']?(https:\/\/[^\s"'<>]+)/gi;
const DRIVE_REF = /drive:([^:\s]+):([^\s,;"']+)/g;
const FILE_REF = /fichier=([^\s&"'<>]+)/gi;

export type EditFileRef = {
  url?: string;
  driveId?: string;
  itemId?: string;
  filename?: string;
};

export type DisplayedOneDriveFile = {
  url: string;
  filename: string;
  driveId?: string | null;
  itemId?: string | null;
};

export type FinishedTool = {
  id: string;
  name: string;
  output: string;
};

export type DocumentEditAction =
  | { kind: 'ignore' }
  | { kind: 'reload' }
  | { kind: 'other'; url?: string; filename: string };

type ToolCallShape = {
  id?: string;
  stepId?: string;
  name?: string;
  output?: string | null;
  subagent_content?: unknown;
};

type PartShape = {
  type?: string;
  text?: string;
  name?: string;
  output?: string | null;
  status?: string;
  toolCallId?: string;
  tool_call?: ToolCallShape;
};

export function toolNameWithoutMcpSuffix(name: string): string {
  const index = name.lastIndexOf(MCP_SUFFIX);
  if (index === -1) {
    return name;
  }
  return name.slice(0, index);
}

export function isDocumentEditTool(name: string): boolean {
  return EDIT_TOOL.test(toolNameWithoutMcpSuffix(name));
}

function guid(value: string | null): string {
  return (value ?? '').replace(/[{}]/g, '').trim().toLowerCase();
}

function decodeName(value: string): string {
  try {
    return decodeURIComponent(value).trim().toLowerCase();
  } catch {
    return value.trim().toLowerCase();
  }
}

/** Same SharePoint item, including Doc.aspx links that differ only by action=. */
export function oneDriveUrlsMatch(left: string, right: string): boolean {
  try {
    const a = new URL(left);
    const b = new URL(right);
    if (a.hostname.toLowerCase() !== b.hostname.toLowerCase()) {
      return false;
    }
    const aDoc = guid(a.searchParams.get('sourcedoc'));
    const bDoc = guid(b.searchParams.get('sourcedoc'));
    if (aDoc && bDoc) {
      return aDoc === bDoc;
    }
    const aFile = decodeName(a.searchParams.get('file') ?? '');
    const bFile = decodeName(b.searchParams.get('file') ?? '');
    if (aFile && bFile && a.pathname.toLowerCase() === b.pathname.toLowerCase()) {
      return aFile === bFile;
    }
    const path = decodeName(a.pathname);
    if (path !== decodeName(b.pathname) || path.endsWith('/doc.aspx')) {
      return false;
    }
    return true;
  } catch {
    return left === right;
  }
}

function pushRef(refs: EditFileRef[], next: EditFileRef) {
  const key = `${next.url ?? ''}|${next.driveId ?? ''}|${next.itemId ?? ''}|${next.filename ?? ''}`;
  if (
    refs.some(
      (ref) =>
        `${ref.url ?? ''}|${ref.driveId ?? ''}|${ref.itemId ?? ''}|${ref.filename ?? ''}` === key,
    )
  ) {
    return;
  }
  refs.push(next);
}

function refsFromString(value: string, refs: EditFileRef[]) {
  for (const link of sharePointLinksInMarkdown(value)) {
    pushRef(refs, { url: link.url, filename: link.filename });
  }
  for (const match of value.matchAll(URL_FIELD)) {
    pushRef(refs, { url: match[1] });
  }
  for (const match of value.matchAll(DRIVE_REF)) {
    pushRef(refs, { driveId: match[1], itemId: match[2] });
  }
  for (const match of value.matchAll(FILE_REF)) {
    let raw = match[1];
    try {
      raw = decodeURIComponent(raw);
    } catch {
      /* keep the raw token */
    }
    if (raw.startsWith('https://') || raw.startsWith('http://')) {
      pushRef(refs, { url: raw });
    } else {
      pushRef(refs, { filename: raw });
    }
  }
}

function walkValue(value: unknown, refs: EditFileRef[]) {
  if (typeof value === 'string') {
    refsFromString(value, refs);
    return;
  }
  if (Array.isArray(value)) {
    for (const entry of value) {
      walkValue(entry, refs);
    }
    return;
  }
  if (value == null || typeof value !== 'object') {
    return;
  }
  const record = value as Record<string, unknown>;
  for (const [key, child] of Object.entries(record)) {
    if ((key === 'webUrl' || key === 'lien_ouvrir') && typeof child === 'string') {
      pushRef(refs, { url: child });
    }
    walkValue(child, refs);
  }
}

export function fileRefsFromToolOutput(output: string): EditFileRef[] {
  const refs: EditFileRef[] = [];
  refsFromString(output, refs);
  const trimmed = output.trim();
  if (trimmed.startsWith('{') || trimmed.startsWith('[')) {
    try {
      walkValue(JSON.parse(trimmed) as unknown, refs);
    } catch {
      /* plain text already scanned */
    }
  }
  return refs;
}

function namesMatch(left: string | undefined, right: string | undefined): boolean {
  if (!left || !right) {
    return false;
  }
  return decodeName(left) === decodeName(right);
}

function refMatches(ref: EditFileRef, displayed: DisplayedOneDriveFile): boolean {
  if (ref.url && oneDriveUrlsMatch(ref.url, displayed.url)) {
    return true;
  }
  if (
    ref.driveId &&
    ref.itemId &&
    displayed.driveId &&
    displayed.itemId &&
    ref.driveId === displayed.driveId &&
    ref.itemId === displayed.itemId
  ) {
    return true;
  }
  if (!ref.url && !ref.driveId && namesMatch(ref.filename, displayed.filename)) {
    return true;
  }
  return false;
}

/**
 * A finished edit tool reloads the open OneDrive file unless its result points
 * at a different file.
 */
export function classifyDocumentEdit(
  toolName: string,
  output: string | null | undefined,
  displayed: DisplayedOneDriveFile | null,
): DocumentEditAction {
  if (displayed == null || !isDocumentEditTool(toolName) || typeof output !== 'string') {
    return { kind: 'ignore' };
  }
  const refs = fileRefsFromToolOutput(output);
  if (refs.length === 0 || refs.some((ref) => refMatches(ref, displayed))) {
    return { kind: 'reload' };
  }
  const other = refs.find((ref) => ref.url) ?? refs[0];
  return {
    kind: 'other',
    url: other.url,
    filename: other.filename || other.url || 'fichier',
  };
}

function walkParts(parts: unknown, tools: FinishedTool[], prefix: string) {
  if (!Array.isArray(parts)) {
    return;
  }
  parts.forEach((entry, index) => {
    if (entry == null || typeof entry !== 'object') {
      return;
    }
    const part = entry as PartShape;
    const call = part.tool_call;
    if (call && typeof call.name === 'string' && typeof call.output === 'string') {
      const id = call.stepId || call.id || `${prefix}:${index}:${call.name}`;
      tools.push({ id, name: call.name, output: call.output });
    }
    if (call?.subagent_content != null) {
      walkParts(call.subagent_content, tools, `${prefix}/${call.id ?? index}`);
    }
    if (
      part.type === 'tool' &&
      part.status === 'completed' &&
      typeof part.name === 'string' &&
      typeof part.output === 'string'
    ) {
      tools.push({
        id: part.toolCallId || `${prefix}:tool:${index}`,
        name: part.name,
        output: part.output,
      });
    }
  });
}

/** Finished tool calls in a conversation, including those nested in a subagent transcript. */
export function collectFinishedTools(
  messages: ReadonlyArray<{ content?: unknown }>,
): FinishedTool[] {
  const tools: FinishedTool[] = [];
  messages.forEach((message, index) => {
    walkParts(message.content, tools, `m${index}`);
  });
  return tools;
}

export function messagePlainText(message: { text?: string | null; content?: unknown }): string {
  const chunks: string[] = [];
  if (typeof message.text === 'string') {
    chunks.push(message.text);
  }
  if (Array.isArray(message.content)) {
    for (const entry of message.content) {
      if (entry == null || typeof entry !== 'object') {
        continue;
      }
      const part = entry as PartShape;
      if (part.type !== 'tool_call' && part.type !== 'tool' && typeof part.text === 'string') {
        chunks.push(part.text);
      }
    }
  }
  return chunks.join('\n');
}

export function textLinksDisplayedFile(text: string, displayedUrl: string): boolean {
  return sharePointLinksInMarkdown(text).some((link) => oneDriveUrlsMatch(link.url, displayedUrl));
}
