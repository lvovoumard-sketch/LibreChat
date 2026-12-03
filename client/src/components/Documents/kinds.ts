import { FileSources } from 'librechat-data-provider';

function getFileExtension(filename: string): string {
  const dot = filename.lastIndexOf('.');
  return dot > 0 ? filename.slice(dot + 1).toLowerCase() : '';
}

export type DocumentViewerKind =
  | 'pdf'
  | 'image'
  | 'text'
  | 'markdown'
  | 'csv'
  | 'xlsx'
  | 'docx'
  | 'pptx'
  | false;

const IMAGE_EXTENSIONS = new Set([
  'png',
  'jpg',
  'jpeg',
  'gif',
  'webp',
  'bmp',
  'svg',
  'ico',
  'avif',
]);

const MARKDOWN_EXTENSIONS = new Set(['md', 'markdown', 'mdx']);

const CSV_EXTENSIONS = new Set(['csv', 'tsv']);

const XLSX_EXTENSIONS = new Set(['xlsx', 'xls', 'xlsm']);

const DOCX_EXTENSIONS = new Set(['docx']);

const PPTX_EXTENSIONS = new Set(['pptx', 'ppt', 'odp']);

const TEXT_EXTENSIONS = new Set([
  'txt',
  'json',
  'xml',
  'yaml',
  'yml',
  'html',
  'htm',
  'css',
  'js',
  'ts',
  'jsx',
  'tsx',
  'py',
  'rb',
  'java',
  'c',
  'cpp',
  'h',
  'go',
  'rs',
  'sh',
  'sql',
  'log',
]);

function kindByMime(mime?: string): DocumentViewerKind {
  if (!mime) {
    return false;
  }
  const lower = mime.toLowerCase();
  if (lower.includes('pdf')) {
    return 'pdf';
  }
  if (lower.startsWith('image/')) {
    return 'image';
  }
  if (
    lower.includes('spreadsheet') ||
    lower.includes('excel') ||
    lower === 'application/vnd.ms-excel' ||
    lower.includes('sheet')
  ) {
    return 'xlsx';
  }
  /* OOXML only — legacy application/msword (.doc) has no client viewer here. */
  if (
    lower.includes('wordprocessingml.document') ||
    lower === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  ) {
    return 'docx';
  }
  if (
    lower.includes('presentationml') ||
    lower === 'application/vnd.ms-powerpoint' ||
    lower === 'application/vnd.oasis.opendocument.presentation'
  ) {
    return 'pptx';
  }
  if (lower.includes('csv') || lower === 'text/tab-separated-values') {
    return 'csv';
  }
  if (lower.includes('markdown')) {
    return 'markdown';
  }
  if (
    lower.startsWith('text/') ||
    lower.includes('json') ||
    lower.includes('xml') ||
    lower.includes('javascript') ||
    lower.includes('typescript') ||
    lower.includes('yaml')
  ) {
    return 'text';
  }
  return false;
}

function kindByExtension(filename: string): DocumentViewerKind {
  const extension = getFileExtension(filename);
  if (extension === 'pdf') {
    return 'pdf';
  }
  if (IMAGE_EXTENSIONS.has(extension)) {
    return 'image';
  }
  if (MARKDOWN_EXTENSIONS.has(extension)) {
    return 'markdown';
  }
  if (CSV_EXTENSIONS.has(extension)) {
    return 'csv';
  }
  if (XLSX_EXTENSIONS.has(extension)) {
    return 'xlsx';
  }
  if (DOCX_EXTENSIONS.has(extension)) {
    return 'docx';
  }
  if (PPTX_EXTENSIONS.has(extension)) {
    return 'pptx';
  }
  if (TEXT_EXTENSIONS.has(extension)) {
    return 'text';
  }
  return false;
}

/** Whether the Documents panel can attempt an in-app preview for this file. */
export function getDocumentViewerKind(
  fileName: string,
  fileType?: string,
  fileSource?: string,
): DocumentViewerKind {
  if (fileSource === FileSources.text) {
    return 'text';
  }
  return kindByMime(fileType) || kindByExtension(fileName);
}

export function canPreviewDocument(
  fileName: string,
  fileType?: string,
  fileSource?: string,
): boolean {
  return getDocumentViewerKind(fileName, fileType, fileSource) !== false;
}

export function mimeForKind(kind: DocumentViewerKind, fallback?: string): string {
  switch (kind) {
    case 'pdf':
      return 'application/pdf';
    case 'image':
      return fallback?.startsWith('image/') ? fallback : 'image/*';
    case 'markdown':
      return 'text/markdown';
    case 'csv':
      return 'text/csv';
    case 'xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case 'docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'pptx':
      /* Server returns LibreOffice PDF bytes for the Documents viewer. */
      return 'application/pdf';
    case 'text':
      return fallback?.startsWith('text/') ? fallback : 'text/plain';
    default:
      return fallback || 'application/octet-stream';
  }
}
