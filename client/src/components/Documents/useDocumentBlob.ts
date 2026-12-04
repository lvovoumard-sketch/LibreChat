import { useCallback, useEffect, useRef, useState } from 'react';
import { isAxiosError } from 'axios';
import { useAtomValue, useSetAtom } from 'jotai';
import {
  dataService,
  didOneDriveEtagChange,
  shouldUseOfficeEmbedPreview,
} from 'librechat-data-provider';

type OneDriveEmbedResponse = Awaited<ReturnType<typeof dataService.getOneDriveEmbed>>;
type OneDriveMetaResponse = Awaited<ReturnType<typeof dataService.getOneDriveMeta>>;
import type { SelectedDocument } from './state';
import { getDocumentViewerKind, mimeForKind, needsServerPdfConversion } from './kinds';
import {
  DOCUMENT_PREVIEW_MAX_BYTES,
  oneDriveRefreshNonceAtom,
  openOneDriveIdentityAtom,
} from './state';
import { logger } from '~/utils';

export type DocumentBlobState = {
  blob: Blob | null;
  objectUrl: string | null;
  text: string | null;
  /** Short-lived Office Online embed URL — never cached beyond this state. */
  embedUrl: string | null;
  webUrl: string | null;
  officeProtocolUri: string | null;
  driveId: string | null;
  itemId: string | null;
  eTag: string | null;
  updatedBanner: string | null;
  loading: boolean;
  converting: boolean;
  error: boolean;
  tooLarge: boolean;
  errorCode: string | null;
  errorDetail: string | null;
  kind: ReturnType<typeof getDocumentViewerKind> | 'officeEmbed';
  refresh: () => void;
};

const emptyState = (
  kind: DocumentBlobState['kind'],
  refresh: () => void = () => undefined,
): DocumentBlobState => ({
  blob: null,
  objectUrl: null,
  text: null,
  embedUrl: null,
  webUrl: null,
  officeProtocolUri: null,
  driveId: null,
  itemId: null,
  eTag: null,
  updatedBanner: null,
  loading: false,
  converting: false,
  error: false,
  tooLarge: false,
  errorCode: null,
  errorDetail: null,
  kind,
  refresh,
});

type PreviewErrorBody = {
  code?: string;
  message?: string;
  error_description?: string;
};

const META_POLL_MS = 15_000;
const UPDATED_BANNER_MS = 4_000;

const FATAL_EMBED_CODES = new Set([
  'reauthenticate',
  'access_denied',
  'not_found',
  'host_rejected',
  'obo_failed',
]);

/** Office files from Graph are already PDF; csv and pdf stay in their own viewers. */
function oneDriveFallbackKind(filename: string): DocumentBlobState['kind'] {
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

function extensionOf(filename: string): string {
  return filename.includes('.') ? filename.slice(filename.lastIndexOf('.') + 1).toLowerCase() : '';
}

function viewerKind(doc: SelectedDocument | null): DocumentBlobState['kind'] {
  if (doc == null) {
    return false;
  }
  if (doc.oneDriveUrl) {
    const extension = extensionOf(doc.filename);
    if (shouldUseOfficeEmbedPreview(extension)) {
      return 'officeEmbed';
    }
    return oneDriveFallbackKind(doc.filename);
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

function formatUpdatedBanner(meta: OneDriveMetaResponse): string {
  const when = meta.lastModifiedDateTime ? new Date(meta.lastModifiedDateTime) : new Date();
  const hh = String(when.getHours()).padStart(2, '0');
  const mm = String(when.getMinutes()).padStart(2, '0');
  const who = meta.lastModifiedByName?.trim();
  return who ? `Mis à jour à ${hh}:${mm} par ${who}` : `Mis à jour à ${hh}:${mm}`;
}

async function fetchOriginalBlob(doc: SelectedDocument): Promise<Blob> {
  if (doc.oneDriveUrl) {
    const response = await dataService.getOneDriveDownload(doc.oneDriveUrl);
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

async function fetchFallbackBlob(
  doc: SelectedDocument,
  kind: DocumentBlobState['kind'],
): Promise<Blob> {
  if (doc.oneDriveUrl) {
    const response = await dataService.getOneDrivePreview(doc.oneDriveUrl);
    return response.data;
  }
  const conversionKind = kind === 'officeEmbed' ? 'convertedPdf' : kind;
  if (conversionKind !== false && needsServerPdfConversion(conversionKind)) {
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
 * Loads preview bytes / Office embed for the selected document.
 * OneDrive: Graph embed first, Gotenberg PDF fallback on failure.
 */
export default function useDocumentBlob(doc: SelectedDocument | null): DocumentBlobState {
  const kind = viewerKind(doc);
  const refreshNonce = useAtomValue(oneDriveRefreshNonceAtom);
  const setIdentity = useSetAtom(openOneDriveIdentityAtom);
  const [manualRefresh, setManualRefresh] = useState(0);
  const refresh = useCallback(() => setManualRefresh((n) => n + 1), []);
  const [state, setState] = useState<DocumentBlobState>(() => emptyState(kind, refresh));
  const eTagRef = useRef<string | null>(null);
  const driveIdRef = useRef<string | null>(null);
  const itemIdRef = useRef<string | null>(null);
  const bannerTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  useEffect(() => {
    let cancelled = false;
    let objectUrl: string | undefined;

    if (doc == null || kind === false) {
      setState(emptyState(kind, refresh));
      return;
    }

    if (doc.bytes != null && doc.bytes > DOCUMENT_PREVIEW_MAX_BYTES && kind !== 'officeEmbed') {
      setState({ ...emptyState(kind, refresh), tooLarge: true });
      return;
    }

    const converting = kind !== 'officeEmbed' && needsServerPdfConversion(kind);
    setState({ ...emptyState(kind, refresh), loading: true, converting });

    const applyFatal = (previewError: PreviewErrorBody | null) => {
      if (previewError?.code === 'too_large') {
        setState({ ...emptyState(kind, refresh), tooLarge: true, errorCode: 'too_large' });
        return;
      }
      setState({
        ...emptyState(kind, refresh),
        error: true,
        errorCode: previewError?.code ?? null,
        errorDetail: previewError?.error_description || previewError?.message || null,
      });
    };

    const loadBlobFallback = async (fallbackKind: DocumentBlobState['kind']) => {
      const raw = await fetchFallbackBlob(doc, fallbackKind);
      if (cancelled) {
        return;
      }
      if (raw.size > DOCUMENT_PREVIEW_MAX_BYTES) {
        setState({ ...emptyState(fallbackKind, refresh), tooLarge: true });
        return;
      }
      const mimeKind = fallbackKind === 'officeEmbed' ? 'convertedPdf' : fallbackKind;
      const typed = new Blob([raw], {
        type:
          mimeKind === false
            ? (doc.type ?? 'application/octet-stream')
            : mimeForKind(mimeKind, doc.type),
      });
      const needsUrl = fallbackKind === 'pdf' || fallbackKind === 'image';
      const needsText =
        fallbackKind === 'text' || fallbackKind === 'markdown' || fallbackKind === 'csv';
      objectUrl = needsUrl ? URL.createObjectURL(typed) : undefined;
      const text = needsText ? await typed.text() : null;
      if (cancelled) {
        if (objectUrl) {
          URL.revokeObjectURL(objectUrl);
        }
        return;
      }
      setState({
        ...emptyState(fallbackKind, refresh),
        blob: typed,
        objectUrl: objectUrl ?? null,
        text,
        loading: false,
        converting: false,
        webUrl: doc.oneDriveUrl ?? null,
      });
    };

    const load = async () => {
      try {
        if (doc.oneDriveUrl && kind === 'officeEmbed') {
          let embed: OneDriveEmbedResponse;
          try {
            embed = await dataService.getOneDriveEmbed(doc.oneDriveUrl);
          } catch (embedError) {
            const previewError = await readPreviewError(embedError);
            if (previewError?.code && FATAL_EMBED_CODES.has(previewError.code)) {
              if (!cancelled) {
                applyFatal(previewError);
              }
              return;
            }
            logger.warn('[Documents] Office embed failed; falling back to Gotenberg', embedError);
            const fallbackKind = oneDriveFallbackKind(doc.filename);
            if (fallbackKind === false) {
              if (!cancelled) {
                applyFatal(previewError);
              }
              return;
            }
            await loadBlobFallback(fallbackKind);
            return;
          }

          if (cancelled) {
            return;
          }
          eTagRef.current = embed.eTag;
          driveIdRef.current = embed.driveId;
          itemIdRef.current = embed.itemId;
          setIdentity({
            url: doc.oneDriveUrl,
            filename: doc.filename,
            driveId: embed.driveId,
            itemId: embed.itemId,
          });
          setState({
            ...emptyState('officeEmbed', refresh),
            embedUrl: embed.getUrl,
            webUrl: embed.webUrl,
            officeProtocolUri: embed.officeProtocolUri ?? null,
            driveId: embed.driveId,
            itemId: embed.itemId,
            eTag: embed.eTag,
            loading: false,
          });
          return;
        }

        await loadBlobFallback(kind);
      } catch (error) {
        logger.error('[Documents] Failed to load preview', error);
        const previewError = await readPreviewError(error);
        if (!cancelled) {
          applyFatal(previewError);
        }
      }
    };

    void load();

    return () => {
      cancelled = true;
      if (objectUrl) {
        URL.revokeObjectURL(objectUrl);
      }
      if (bannerTimerRef.current != null) {
        clearTimeout(bannerTimerRef.current);
      }
    };
  }, [doc, kind, refresh, refreshNonce, manualRefresh, setIdentity]);

  /* eTag poll while an Office embed is open; pause when the tab is hidden. */
  useEffect(() => {
    if (!doc?.oneDriveUrl || state.kind !== 'officeEmbed' || !state.embedUrl) {
      return;
    }

    let cancelled = false;
    let timer: ReturnType<typeof setInterval> | null = null;

    const poll = async () => {
      if (document.visibilityState === 'hidden' || cancelled) {
        return;
      }
      try {
        const meta: OneDriveMetaResponse = await dataService.getOneDriveMeta({
          url: doc.oneDriveUrl!,
          driveId: driveIdRef.current ?? undefined,
          itemId: itemIdRef.current ?? undefined,
        });
        if (cancelled) {
          return;
        }
        if (!didOneDriveEtagChange(eTagRef.current, meta.eTag)) {
          return;
        }
        eTagRef.current = meta.eTag;
        driveIdRef.current = meta.driveId;
        itemIdRef.current = meta.itemId;
        const embed = await dataService.getOneDriveEmbed(doc.oneDriveUrl!);
        if (cancelled) {
          return;
        }
        eTagRef.current = embed.eTag;
        const banner = formatUpdatedBanner(meta);
        setState((prev) => ({
          ...prev,
          embedUrl: embed.getUrl,
          webUrl: embed.webUrl,
          officeProtocolUri: embed.officeProtocolUri ?? prev.officeProtocolUri,
          driveId: embed.driveId,
          itemId: embed.itemId,
          eTag: embed.eTag,
          updatedBanner: banner,
          loading: false,
          error: false,
        }));
        if (bannerTimerRef.current != null) {
          clearTimeout(bannerTimerRef.current);
        }
        bannerTimerRef.current = setTimeout(() => {
          setState((prev) => ({ ...prev, updatedBanner: null }));
        }, UPDATED_BANNER_MS);
      } catch (error) {
        logger.warn('[Documents] OneDrive eTag poll failed', error);
      }
    };

    timer = setInterval(() => {
      void poll();
    }, META_POLL_MS);

    return () => {
      cancelled = true;
      if (timer) {
        clearInterval(timer);
      }
    };
  }, [doc?.oneDriveUrl, state.kind, state.embedUrl]);

  return { ...state, refresh };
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
