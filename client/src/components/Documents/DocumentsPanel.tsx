import { useCallback, useEffect, useRef, useState } from 'react';
import { useAtomValue } from 'jotai';
import { Button, Spinner, useMediaQuery } from '@librechat/client';
import { AppWindow, Download, ExternalLink, RefreshCw, X } from 'lucide-react';
import { modifiedFileOfferAtom, oneDriveAssistantBannerAtom, selectedDocumentAtom } from './state';
import { formatBytes } from '~/components/Chat/Messages/Content/FilePreviewDialog';
import useDocumentBlob, { useDocumentDownload } from './useDocumentBlob';
import useOpenDocument, { useCloseDocument } from './useOpenDocument';
import { getDownloadFilename, triggerDownload } from '~/utils';
import useEditRefresh from './useEditRefresh';
import ViewerRouter from './ViewerRouter';
import { useLocalize } from '~/hooks';
import { cn } from '~/utils';

const CLOSE_MS = 260;

export default function DocumentsPanel() {
  const localize = useLocalize();
  const doc = useAtomValue(selectedDocumentAtom);
  const assistantBanner = useAtomValue(oneDriveAssistantBannerAtom);
  const offer = useAtomValue(modifiedFileOfferAtom);
  const openDocument = useOpenDocument();
  useEditRefresh();
  const close = useCloseDocument();
  const blobState = useDocumentBlob(doc);
  const downloadBlob = useDocumentDownload(doc);
  const prefersReducedMotion = useMediaQuery('(prefers-reduced-motion: reduce)');
  const [isVisible, setIsVisible] = useState(false);
  const [isClosing, setIsClosing] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const closeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  useEffect(() => {
    if (prefersReducedMotion) {
      setIsVisible(true);
      return;
    }
    /* Two frames so the closed styles paint before the open transition runs. */
    let inner = 0;
    const outer = requestAnimationFrame(() => {
      inner = requestAnimationFrame(() => setIsVisible(true));
    });
    return () => {
      cancelAnimationFrame(outer);
      cancelAnimationFrame(inner);
    };
  }, [prefersReducedMotion]);

  useEffect(
    () => () => {
      if (closeTimerRef.current != null) {
        clearTimeout(closeTimerRef.current);
      }
    },
    [],
  );

  const requestClose = useCallback(() => {
    if (isClosing) {
      return;
    }
    if (prefersReducedMotion) {
      close();
      return;
    }
    setIsClosing(true);
    setIsVisible(false);
    closeTimerRef.current = setTimeout(() => {
      close();
    }, CLOSE_MS);
  }, [close, isClosing, prefersReducedMotion]);

  const handleDownload = useCallback(async () => {
    if (doc == null) {
      return;
    }
    setDownloading(true);
    try {
      const url = await downloadBlob();
      if (url) {
        triggerDownload(url, getDownloadFilename(doc.filename, doc.fileId, doc.source));
        URL.revokeObjectURL(url);
      }
    } finally {
      setDownloading(false);
    }
  }, [doc, downloadBlob]);

  if (doc == null) {
    return null;
  }

  const isOneDrive = Boolean(doc.oneDriveUrl);
  const editUrl = blobState.webUrl || doc.oneDriveUrl || null;
  const subtitle = [
    doc.type?.split('/').pop()?.toUpperCase() ||
      doc.filename.split('.').pop()?.toUpperCase() ||
      localize('com_ui_file'),
    doc.bytes != null ? formatBytes(doc.bytes) : null,
  ]
    .filter(Boolean)
    .join(' · ');

  const open = isVisible && !isClosing;
  let motion: 'open' | 'close' | 'off' = 'close';
  if (prefersReducedMotion) {
    motion = 'off';
  } else if (open) {
    motion = 'open';
  }

  return (
    <div
      className={cn(
        'cs-documents-panel bg-surface-primary flex h-full w-full flex-col will-change-transform motion-reduce:transition-none',
        open
          ? 'translate-x-0 opacity-100 transition-all ease-out'
          : 'translate-x-8 opacity-0 transition-all ease-in rtl:-translate-x-8',
      )}
      data-motion={motion}
    >
      <div
        id="documents-viewer"
        role="region"
        aria-label={doc.filename}
        className="bg-surface-primary text-text-primary flex h-full w-full flex-col overflow-hidden shadow-2xl"
      >
        <div className="border-border-light bg-surface-primary-alt flex h-[3.25rem] shrink-0 items-center justify-between gap-2 border-b p-2">
          <div className="min-w-0 flex-1 px-1">
            <p className="truncate text-sm font-medium" title={doc.filename}>
              {doc.filename}
            </p>
            <p className="text-text-tertiary truncate text-xs">{subtitle}</p>
          </div>
          <div className="flex shrink-0 items-center gap-1">
            {isOneDrive && editUrl ? (
              <Button
                type="button"
                size="icon"
                variant="ghost"
                className="size-9"
                asChild
                title={localize('com_ui_doc_edit_in_office')}
                aria-label={localize('com_ui_doc_edit_in_office')}
              >
                <a href={editUrl} target="_blank" rel="noopener noreferrer">
                  <ExternalLink className="size-4" />
                </a>
              </Button>
            ) : null}
            {isOneDrive && blobState.officeProtocolUri ? (
              <Button
                type="button"
                size="icon"
                variant="ghost"
                className="size-9"
                asChild
                title={localize('com_ui_doc_open_in_app')}
                aria-label={localize('com_ui_doc_open_in_app')}
              >
                <a href={blobState.officeProtocolUri}>
                  <AppWindow className="size-4" />
                </a>
              </Button>
            ) : null}
            {isOneDrive ? (
              <Button
                type="button"
                size="icon"
                variant="ghost"
                className="size-9"
                onClick={() => blobState.refresh()}
                title={localize('com_ui_doc_refresh')}
                aria-label={localize('com_ui_doc_refresh')}
              >
                <RefreshCw className="size-4" />
              </Button>
            ) : null}
            <Button
              type="button"
              size="icon"
              variant="ghost"
              className="size-9"
              onClick={handleDownload}
              disabled={downloading}
              aria-label={localize('com_ui_download')}
            >
              {downloading ? <Spinner className="size-4" /> : <Download className="size-4" />}
            </Button>
            <Button
              type="button"
              size="icon"
              variant="ghost"
              className="size-9"
              onClick={requestClose}
              aria-label={localize('com_ui_close')}
            >
              <X className="size-4" />
            </Button>
          </div>
        </div>
        {assistantBanner || blobState.updatedBanner ? (
          <div className="bg-surface-secondary text-text-secondary border-border-light border-b px-3 py-1.5 text-xs">
            {assistantBanner || blobState.updatedBanner}
          </div>
        ) : null}
        {offer && offer.url !== doc.oneDriveUrl ? (
          <div className="border-border-light bg-surface-secondary flex items-center border-b px-3 py-1.5">
            <button
              type="button"
              className="text-text-primary text-xs font-medium underline"
              onClick={() =>
                openDocument({
                  fileId: `onedrive:${offer.url}`,
                  filename: offer.filename,
                  oneDriveUrl: offer.url,
                })
              }
            >
              {localize('com_ui_doc_open_modified')}
            </button>
          </div>
        ) : null}
        <div className="bg-surface-primary relative flex min-h-0 flex-1 flex-col overflow-hidden">
          <ViewerRouter state={blobState} filename={doc.filename} />
        </div>
      </div>
    </div>
  );
}
