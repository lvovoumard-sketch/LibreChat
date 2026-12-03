import { useCallback, useEffect, useState } from 'react';
import { useAtomValue } from 'jotai';
import { Button, Spinner } from '@librechat/client';
import { Download, X } from 'lucide-react';
import { formatBytes } from '~/components/Chat/Messages/Content/FilePreviewDialog';
import { getDownloadFilename, triggerDownload } from '~/utils';
import { useLocalize } from '~/hooks';
import { cn } from '~/utils';
import ViewerRouter from './ViewerRouter';
import useDocumentBlob, { useDocumentDownload } from './useDocumentBlob';
import { useCloseDocument } from './useOpenDocument';
import { selectedDocumentAtom } from './state';

export default function DocumentsPanel() {
  const localize = useLocalize();
  const doc = useAtomValue(selectedDocumentAtom);
  const close = useCloseDocument();
  const blobState = useDocumentBlob(doc);
  const downloadBlob = useDocumentDownload(doc);
  const [isVisible, setIsVisible] = useState(false);
  const [downloading, setDownloading] = useState(false);

  useEffect(() => {
    const timer = setTimeout(() => setIsVisible(true), 30);
    return () => clearTimeout(timer);
  }, []);

  const handleDownload = useCallback(async () => {
    if (doc == null) {
      return;
    }
    setDownloading(true);
    try {
      const url = await downloadBlob();
      if (url) {
        triggerDownload(
          url,
          getDownloadFilename(doc.filename, doc.fileId, doc.source),
        );
        URL.revokeObjectURL(url);
      }
    } finally {
      setDownloading(false);
    }
  }, [doc, downloadBlob]);

  if (doc == null) {
    return null;
  }

  const subtitle = [
    doc.type?.split('/').pop()?.toUpperCase() ||
      doc.filename.split('.').pop()?.toUpperCase() ||
      localize('com_ui_file'),
    doc.bytes != null ? formatBytes(doc.bytes) : null,
  ]
    .filter(Boolean)
    .join(' · ');

  return (
    <div className="cs-documents-panel bg-surface-primary flex h-full w-full flex-col">
      <div
        id="documents-viewer"
        role="region"
        aria-label={doc.filename}
        className={cn(
          'bg-surface-primary text-text-primary flex h-full w-full flex-col overflow-hidden shadow-2xl transition-all duration-300 motion-reduce:transition-none',
          isVisible ? 'translate-x-0 opacity-100' : 'translate-x-5 opacity-0 rtl:-translate-x-5',
        )}
      >
        <div className="border-border-light bg-surface-primary-alt flex h-[3.25rem] shrink-0 items-center justify-between gap-2 border-b p-2">
          <div className="min-w-0 flex-1 px-1">
            <p className="truncate text-sm font-medium" title={doc.filename}>
              {doc.filename}
            </p>
            <p className="text-text-tertiary truncate text-xs">{subtitle}</p>
          </div>
          <div className="flex shrink-0 items-center gap-1">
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
              onClick={close}
              aria-label={localize('com_ui_close')}
            >
              <X className="size-4" />
            </Button>
          </div>
        </div>
        <div className="bg-surface-primary relative flex min-h-0 flex-1 flex-col overflow-hidden">
          <ViewerRouter state={blobState} filename={doc.filename} />
        </div>
      </div>
    </div>
  );
}
