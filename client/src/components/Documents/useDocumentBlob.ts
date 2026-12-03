import { useCallback, useEffect, useState } from 'react';
import { isAxiosError } from 'axios';
import { dataService } from 'librechat-data-provider';
import type { SelectedDocument } from './state';
import { getDocumentViewerKind, mimeForKind, needsServerPdfConversion } from './kinds';
import { DOCUMENT_PREVIEW_MAX_BYTES } from './state';
import { logger } from '~/utils';

export type DocumentBlobState = {
  blob: Blob | null;
  objectUrl: string | null;
  text: string | null;
  loading: boolean;
  converting: boolean;
  error: boolean;
  tooLarge: boolean;
  errorCode: string | null;
  errorDetail: string | null;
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
  errorCode: null,
  errorDetail: null,
  kind,
});

type PreviewErrorBody = {
  code?: string;
  message?: string;
  error_description?: string;
};

/** Office files from Graph are already PDF; csv and pdf stay in their own viewers. */
function oneDriveKind(filename: string): DocumentBlobState['kind'] {
  const extension = filename.includes('.')
    ? filename.slice(filename.lastIndexOf('.') + 1).toLowerCase()
    : '';
  if (extension === 'pdf') {
    return 'pdf';
  }
  if (extension === 'csv') {
    return 'csv';
  }
  if (extension === 'pptx' || extension === 'docx' || extension === 'xlsx') {
    return 'convertedPdf';
  }
  return false;
}

function viewerKind(doc: SelectedDocument | null): DocumentBlobState['kind'] {
  if (doc == null) {
    return false;
  }
  if (doc.oneDriveUrl) {
    return oneDriveKind(doc.filename);
  }
  return getDocumentViewerKind(doc.filename, doc.type, doc.source);
}

async function readPreviewError(error: unknown): Promise<PreviewErrorBody | null> {
  if (!isAxiosError(error)) {
    return null;
  }
  const data: unknown = error.response?.data;
  try {
    if (typeof Blob !== 'undefined' && data instanceof Blob) {
      return JSON.parse(await data.text()) as PreviewErrorBody;
    }
    if (typeof data === 'string') {
      return JSON.parse(data) as PreviewErrorBody;
    }
    if (data && typeof data === 'object') {
      return data as PreviewErrorBody;
    }
  } catch {
    return null;
  }
  return null;
}

async function fetchOriginalBlob(doc: SelectedDocument): Promise<Blob> {
  if (doc.oneDriveUrl) {
    const response = await dataService.getOneDrivePreview(doc.oneDriveUrl);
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
  if (doc.oneDriveUrl) {
    const response = await dataService.getOneDrivePreview(doc.oneDriveUrl);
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
export default function useDocumentBlob(doc: SelectedDocument | null): DocumentBlobState {
  const kind = viewerKind(doc);
  const [state, setState] = useState<DocumentBlobState>(() => emptyState(kind));

  useEffect(() => {
    let cancelled = false;
    let objectUrl: string | undefined;

    if (doc == null || kind === false) {
      setState(emptyState(kind));
      return;
    }

    if (doc.bytes != null && doc.bytes > DOCUMENT_PREVIEW_MAX_BYTES) {
      setState({ ...emptyState(kind), tooLarge: true });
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
          setState({ ...emptyState(kind), tooLarge: true });
          return;
        }
        const typed = new Blob([raw], { type: mimeForKind(kind, doc.type) });
        const needsUrl = kind === 'pdf' || kind === 'image';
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
          errorCode: null,
          errorDetail: null,
          kind,
        });
      } catch (error) {
        logger.error('[Documents] Failed to load preview blob', error);
        const previewError = await readPreviewError(error);
        if (!cancelled) {
          if (previewError?.code === 'too_large') {
            setState({ ...emptyState(kind), tooLarge: true, errorCode: 'too_large' });
            return;
          }
          setState({
            ...emptyState(kind),
            error: true,
            errorCode: previewError?.code ?? null,
            errorDetail: previewError?.error_description || previewError?.message || null,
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
