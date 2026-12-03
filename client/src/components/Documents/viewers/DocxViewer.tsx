import { useEffect, useRef, useState } from 'react';
import { Spinner } from '@librechat/client';
import { useLocalize } from '~/hooks';
import { logger } from '~/utils';

export default function DocxViewer({ blob }: { blob: Blob }) {
  const localize = useLocalize();
  const containerRef = useRef<HTMLDivElement>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    let cancelled = false;
    const container = containerRef.current;
    if (!container) {
      return;
    }
    container.innerHTML = '';

    const load = async () => {
      setLoading(true);
      setError(false);
      try {
        try {
          const docxPreview = await import('docx-preview');
          await docxPreview.renderAsync(blob, container, undefined, {
            className: 'cs-docx-preview',
            inWrapper: true,
            breakPages: true,
          });
        } catch (primary) {
          logger.warn('[Documents] docx-preview failed, trying mammoth', primary);
          const mammoth = await import('mammoth');
          const buffer = await blob.arrayBuffer();
          const result = await mammoth.convertToHtml({ arrayBuffer: buffer });
          if (!cancelled) {
            container.innerHTML = result.value;
          }
        }
        if (!cancelled) {
          setLoading(false);
        }
      } catch (err) {
        logger.error('[Documents] DOCX load failed', err);
        if (!cancelled) {
          setError(true);
          setLoading(false);
        }
      }
    };

    void load();
    return () => {
      cancelled = true;
      container.innerHTML = '';
    };
  }, [blob]);

  if (error) {
    return (
      <p className="text-text-secondary flex h-full items-center justify-center p-4 text-sm">
        {localize('com_ui_doc_preview_error')}
      </p>
    );
  }

  return (
    <div className="relative h-full overflow-auto">
      {loading && (
        <div className="bg-surface-primary/60 absolute inset-0 z-[1] flex items-center justify-center">
          <Spinner className="size-8" />
        </div>
      )}
      <div
        ref={containerRef}
        className="text-text-primary cs-docx-host prose prose-sm dark:prose-invert max-w-none p-4"
      />
    </div>
  );
}
