import { useEffect, useRef, useState, useCallback } from 'react';
import { Button, Spinner } from '@librechat/client';
import { ChevronLeft, ChevronRight, ZoomIn, ZoomOut } from 'lucide-react';
import { useLocalize } from '~/hooks';
import { logger } from '~/utils';

type PdfJsModule = typeof import('pdfjs-dist');

export default function PdfViewer({ blob }: { blob: Blob }) {
  const localize = useLocalize();
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [pdf, setPdf] = useState<import('pdfjs-dist').PDFDocumentProxy | null>(null);
  const [page, setPage] = useState(1);
  const [pageCount, setPageCount] = useState(0);
  const [scale, setScale] = useState(1.1);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    let cancelled = false;
    let doc: import('pdfjs-dist').PDFDocumentProxy | null = null;

    const load = async () => {
      setLoading(true);
      setError(false);
      try {
        const pdfjs: PdfJsModule = await import('pdfjs-dist');
        const worker = await import('pdfjs-dist/build/pdf.worker.min.mjs?url');
        pdfjs.GlobalWorkerOptions.workerSrc = worker.default;
        const data = new Uint8Array(await blob.arrayBuffer());
        doc = await pdfjs.getDocument({ data }).promise;
        if (cancelled) {
          await doc.destroy();
          return;
        }
        setPdf(doc);
        setPageCount(doc.numPages);
        setPage(1);
      } catch (err) {
        logger.error('[Documents] PDF load failed', err);
        if (!cancelled) {
          setError(true);
        }
      } finally {
        if (!cancelled) {
          setLoading(false);
        }
      }
    };

    void load();
    return () => {
      cancelled = true;
      void doc?.destroy();
    };
  }, [blob]);

  useEffect(() => {
    if (!pdf || !canvasRef.current) {
      return;
    }
    let cancelled = false;
    const render = async () => {
      try {
        const pdfPage = await pdf.getPage(page);
        if (cancelled || !canvasRef.current) {
          return;
        }
        const viewport = pdfPage.getViewport({ scale });
        const canvas = canvasRef.current;
        const context = canvas.getContext('2d');
        if (!context) {
          return;
        }
        canvas.height = viewport.height;
        canvas.width = viewport.width;
        await pdfPage
          .render({ canvasContext: context, viewport } as Parameters<typeof pdfPage.render>[0])
          .promise;
      } catch (err) {
        logger.error('[Documents] PDF page render failed', err);
      }
    };
    void render();
    return () => {
      cancelled = true;
    };
  }, [pdf, page, scale]);

  const zoomIn = useCallback(() => setScale((s) => Math.min(2.5, s + 0.15)), []);
  const zoomOut = useCallback(() => setScale((s) => Math.max(0.5, s - 0.15)), []);

  if (error) {
    return (
      <p className="text-text-secondary flex h-full items-center justify-center p-4 text-sm">
        {localize('com_ui_doc_preview_error')}
      </p>
    );
  }

  return (
    <div className="flex h-full min-h-0 flex-col">
      <div className="border-border-light bg-surface-primary-alt flex shrink-0 items-center justify-center gap-2 border-b px-2 py-1.5">
        <Button
          type="button"
          size="icon"
          variant="ghost"
          className="size-8"
          disabled={page <= 1}
          onClick={() => setPage((p) => Math.max(1, p - 1))}
          aria-label={localize('com_ui_prev')}
        >
          <ChevronLeft className="size-4" />
        </Button>
        <span className="text-text-secondary min-w-[5rem] text-center text-xs tabular-nums">
          {pageCount > 0 ? `${page} / ${pageCount}` : '—'}
        </span>
        <Button
          type="button"
          size="icon"
          variant="ghost"
          className="size-8"
          disabled={page >= pageCount}
          onClick={() => setPage((p) => Math.min(pageCount, p + 1))}
          aria-label={localize('com_ui_next')}
        >
          <ChevronRight className="size-4" />
        </Button>
        <div className="bg-border-light mx-1 h-4 w-px" />
        <Button
          type="button"
          size="icon"
          variant="ghost"
          className="size-8"
          onClick={zoomOut}
          aria-label={localize('com_ui_zoom_out')}
        >
          <ZoomOut className="size-4" />
        </Button>
        <Button
          type="button"
          size="icon"
          variant="ghost"
          className="size-8"
          onClick={zoomIn}
          aria-label={localize('com_ui_zoom_in')}
        >
          <ZoomIn className="size-4" />
        </Button>
      </div>
      <div className="relative flex min-h-0 flex-1 items-start justify-center overflow-auto bg-black/5 p-3 dark:bg-black/30">
        {loading && (
          <div className="absolute inset-0 flex items-center justify-center">
            <Spinner className="size-8" />
          </div>
        )}
        <canvas ref={canvasRef} className="max-w-full shadow-md" />
      </div>
    </div>
  );
}
