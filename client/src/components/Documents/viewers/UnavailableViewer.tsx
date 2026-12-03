import { FileWarning } from 'lucide-react';
import { useLocalize } from '~/hooks';

export default function UnavailableViewer({
  reason = 'unsupported',
}: {
  reason?: 'unsupported' | 'tooLarge' | 'error';
}) {
  const localize = useLocalize();
  const message =
    reason === 'tooLarge'
      ? localize('com_ui_doc_preview_too_large')
      : reason === 'error'
        ? localize('com_ui_doc_preview_error')
        : localize('com_ui_doc_preview_unavailable');

  return (
    <div className="text-text-secondary flex h-full flex-col items-center justify-center gap-3 px-6 text-center text-sm">
      <FileWarning className="text-text-tertiary size-10" aria-hidden />
      <p>{message}</p>
      <p className="text-text-tertiary text-xs">{localize('com_ui_doc_preview_download_hint')}</p>
    </div>
  );
}
