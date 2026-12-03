import { useCallback, useEffect, useState } from 'react';
import { dataService } from 'librechat-data-provider';
import type { SelectedDocument } from './state';
import { DOCUMENT_PREVIEW_MAX_BYTES } from './state';
import { getDocumentViewerKind, mimeForKind } from './kinds';
import { logger } from '~/utils';

export type DocumentBlobState = {
  blob: Blob | null;
  objectUrl: string | null;
  text: string | null;
  loading: boolean;
  error: boolean;
  tooLarge: boolean;
  kind: ReturnType<typeof getDocumentViewerKind>;
};

const emptyState = (kind: DocumentBlobState['kind']): DocumentBlobState => ({
  blob: null,
  objectUrl: null,
  text: null,
  loading: false,
  error: false,
  tooLarge: false,
  kind,
});

async function fetchDocumentBlob(
  doc: SelectedDocument,
  kind: ReturnType<typeof getDocumentViewerKind>,
): Promise<Blob> {
  /* PPTX: server LibreOffice → PDF bytes (same ACL as /preview). */
  if (kind === 'pptx') {
    const response = await dataService.getFileConvertedPdf(doc.fileId);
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

/**
 * Loads preview bytes for the selected document. Recreates the Blob with a
 * usable MIME (API always returns octet-stream) and revokes object URLs on change.
 */
export default function useDocumentBlob(doc: SelectedDocument | null): DocumentBlobState {
  const kind = doc
    ? getDocumentViewerKind(doc.filename, doc.type, doc.source)
    : (false as const);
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

    setState({ ...emptyState(kind), loading: true });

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
        const needsText =
          kind === 'text' || kind === 'markdown' || kind === 'csv';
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
          error: false,
          tooLarge: false,
          kind,
        });
      } catch (error) {
        logger.error('[Documents] Failed to load preview blob', error);
        if (!cancelled) {
          setState({ ...emptyState(kind), error: true });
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
    const kind = getDocumentViewerKind(doc.filename, doc.type, doc.source);
    const blob =
      kind === 'pptx'
        ? await (async () => {
            if (doc.shareId) {
              return (await dataService.getSharedFileDownload(doc.shareId, doc.fileId)).data;
            }
            if (doc.userId) {
              return (await dataService.getFileDownload(doc.userId, doc.fileId)).data;
            }
            if (doc.href) {
              return (await dataService.getCodeOutputDownload(doc.href)).data;
            }
            throw new Error('No download route for document');
          })()
        : await fetchDocumentBlob(doc, kind);
    return URL.createObjectURL(blob);
  }, [doc]);
}
