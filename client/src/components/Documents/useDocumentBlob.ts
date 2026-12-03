import { useCallback, useEffect, useState } from 'react';
import { dataService } from 'librechat-data-provider';
import type { SelectedDocument } from './state';
import { getDocumentViewerKind, mimeForKind, needsServerPdfConversion } from './kinds';
import { extensionFromSharePointFilename } from './sharePointLinks';
import { DOCUMENT_PREVIEW_MAX_BYTES } from './state';
import { logger } from '~/utils';

export type DocumentPreviewErrorCode =
  | 'reauthenticate'
  | 'forbidden'
  | 'not_found'
  | 'too_large'
  | 'obo_failed'
  | 'error';

export type DocumentBlobState = {
  blob: Blob | null;
  objectUrl: string | null;
  text: string | null;
  loading: boolean;
  converting: boolean;
  error: boolean;
  tooLarge: boolean;
  errorCode?: DocumentPreviewErrorCode;
  errorDetail?: string | null;
  kind: ReturnType<typeof getDocumentViewerKind>;
};

const emptyState = (kind: DocumentBlobState['kind']): DocumentBlobState => ({
  blob: null,
  objectUrl: null,
  text: null,
  loading: false,
  converting: false,
  error: false,
  tooLarge: false,
  errorCode: undefined,
  errorDetail: null,
  kind,
});

async function readAxiosBlobError(error: unknown): Promise<{
  code?: string;
  message?: string;
  error_description?: string;
}> {
  const response = (error as { response?: { data?: unknown; status?: number } })?.response;
  const data = response?.data;
  if (data == null) {
    return {};
  }
  if (typeof data === 'object' && !(data instanceof Blob) && !ArrayBuffer.isView(data)) {
    return data as { code?: string; message?: string; error_description?: string };
  }
  if (typeof Blob !== 'undefined' && data instanceof Blob) {
    try {
      const text = await data.text();
      return JSON.parse(text) as { code?: string; message?: string; error_description?: string };
    } catch {
      return {};
    }
  }
  if (typeof data === 'string') {
    try {
      return JSON.parse(data) as { code?: string; message?: string; error_description?: string };
    } catch {
      return { message: data };
    }
  }
  return {};
}

function mapPreviewError(
  payload: { code?: string; message?: string; error_description?: string },
  status?: number,
): Pick<DocumentBlobState, 'errorCode' | 'errorDetail' | 'tooLarge'> {
  const code = payload.code || '';
  const detail = payload.error_description || payload.message || null;
  if (code === 'too_large' || status === 413) {
    return { errorCode: 'too_large', errorDetail: detail, tooLarge: true };
  }
  if (code === 'reauthenticate' || status === 401) {
    return { errorCode: 'reauthenticate', errorDetail: detail, tooLarge: false };
  }
  if (code === 'forbidden' || status === 403) {
    return { errorCode: 'forbidden', errorDetail: detail, tooLarge: false };
  }
  if (code === 'not_found' || status === 404) {
    return { errorCode: 'not_found', errorDetail: detail, tooLarge: false };
  }
  if (code === 'obo_failed' || code === 'obo_rejected') {
    return { errorCode: 'obo_failed', errorDetail: detail, tooLarge: false };
  }
  return { errorCode: 'error', errorDetail: detail, tooLarge: false };
}

function onedriveViewerKind(filename: string): ReturnType<typeof getDocumentViewerKind> {
  const ext = extensionFromSharePointFilename(filename);
  if (ext === 'pdf') {
    return 'pdf';
  }
  if (ext === 'csv') {
    return 'csv';
  }
  if (['pptx', 'ppt', 'docx', 'doc', 'xlsx', 'xls', 'odp', 'odt', 'ods'].includes(ext)) {
    /* Server converts office → PDF for OneDrive previews. */
    return 'convertedPdf';
  }
  return getDocumentViewerKind(filename);
}

async function fetchOriginalBlob(doc: SelectedDocument): Promise<Blob> {
  if (doc.onedriveUrl) {
    const response = await dataService.getOneDrivePreview(doc.onedriveUrl, { convert: false });
    return response.data;
  }
  if (doc.remoteUrl) {
    const response = await dataService.getRemoteFile(doc.remoteUrl);
    return response.data;
  }
  if (doc.shareId) {
    const response = await dataService.getSharedFileDownload(doc.shareId, doc.fileId);
    return response.data;
  }
  if (doc.userId) {
    const response = await dataService.getFileDownload(doc.userId, doc.fileId);
    return response.data;
  }
  if (doc.href) {
    const response = await dataService.getCodeOutputDownload(doc.href);
    return response.data;
  }
  throw new Error('No download route for document');
}

async function fetchDocumentBlob(
  doc: SelectedDocument,
  kind: ReturnType<typeof getDocumentViewerKind>,
): Promise<Blob> {
  if (doc.onedriveUrl) {
    const response = await dataService.getOneDrivePreview(doc.onedriveUrl, { convert: true });
    return response.data;
  }
  if (needsServerPdfConversion(kind)) {
    if (doc.remoteUrl) {
      const response = await dataService.getRemoteFileConvertedPdf(doc.remoteUrl);
      return response.data;
    }
    const response = await dataService.getFileConvertedPdf(doc.fileId);
    return response.data;
  }
  return fetchOriginalBlob(doc);
}

/**
 * Loads preview bytes for the selected document. Recreates the Blob with a
 * usable MIME (API always returns octet-stream) and revokes object URLs on change.
 */
function viewerKindForDoc(doc: SelectedDocument | null): DocumentBlobState['kind'] {
  if (doc == null) {
    return false;
  }
  if (doc.onedriveUrl) {
    return onedriveViewerKind(doc.filename);
  }
  return getDocumentViewerKind(doc.filename, doc.type, doc.source);
}

export default function useDocumentBlob(doc: SelectedDocument | null): DocumentBlobState {
  const kind = viewerKindForDoc(doc);
  const [state, setState] = useState<DocumentBlobState>(() => emptyState(kind));

  useEffect(() => {
    let cancelled = false;
    let objectUrl: string | undefined;

    if (doc == null || kind === false) {
      setState(emptyState(kind));
      return;
    }

    if (doc.bytes != null && doc.bytes > DOCUMENT_PREVIEW_MAX_BYTES) {
      setState({ ...emptyState(kind), tooLarge: true, errorCode: 'too_large' });
      return;
    }

    const converting = needsServerPdfConversion(kind);
    setState({ ...emptyState(kind), loading: true, converting });

    const load = async () => {
      try {
        const raw = await fetchDocumentBlob(doc, kind);
        if (cancelled) {
          return;
        }
        if (raw.size > DOCUMENT_PREVIEW_MAX_BYTES) {
          setState({ ...emptyState(kind), tooLarge: true, errorCode: 'too_large' });
          return;
        }
        const typed = new Blob([raw], { type: mimeForKind(kind, doc.type) });
        const needsUrl = kind === 'pdf' || kind === 'image' || kind === 'convertedPdf';
        const needsText = kind === 'text' || kind === 'markdown' || kind === 'csv';
        objectUrl = needsUrl ? URL.createObjectURL(typed) : undefined;
        const text = needsText ? await typed.text() : null;
        if (cancelled) {
          if (objectUrl) {
            URL.revokeObjectURL(objectUrl);
          }
          return;
        }
        setState({
          blob: typed,
          objectUrl: objectUrl ?? null,
          text,
          loading: false,
          converting: false,
          error: false,
          tooLarge: false,
          kind,
        });
      } catch (error) {
        logger.error('[Documents] Failed to load preview blob', error);
        if (!cancelled) {
          const payload = await readAxiosBlobError(error);
          const status = (error as { response?: { status?: number } })?.response?.status;
          const mapped = mapPreviewError(payload, status);
          setState({
            ...emptyState(kind),
            error: true,
            ...mapped,
          });
        }
      }
    };

    void load();

    return () => {
      cancelled = true;
      if (objectUrl) {
        URL.revokeObjectURL(objectUrl);
      }
    };
  }, [doc, kind]);

  return state;
}

export function useDocumentDownload(doc: SelectedDocument | null) {
  return useCallback(async () => {
    if (doc == null) {
      return null as string | null;
    }
    /* Download always prefers the original file, not a converted PDF. */
    const blob = await fetchOriginalBlob(doc);
    return URL.createObjectURL(blob);
  }, [doc]);
}
