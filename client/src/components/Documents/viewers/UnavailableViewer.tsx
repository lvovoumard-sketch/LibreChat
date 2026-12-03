import { FileWarning } from 'lucide-react';
import { useLocalize } from '~/hooks';

export default function UnavailableViewer({
  reason = 'unsupported',
  errorCode,
  errorDetail,
}: {
  reason?: 'unsupported' | 'tooLarge' | 'error';
  errorCode?: string | null;
  errorDetail?: string | null;
}) {
  const localize = useLocalize();
  let message = localize('com_ui_doc_preview_unavailable');
  if (reason === 'tooLarge' || errorCode === 'too_large') {
    message = localize('com_ui_doc_preview_too_large');
  } else if (errorCode === 'reauthenticate') {
    message = localize('com_ui_doc_preview_reauth');
  } else if (errorCode === 'access_denied') {
    message = localize('com_ui_doc_preview_access_denied');
  } else if (errorCode === 'not_found') {
    message = localize('com_ui_doc_preview_not_found');
  } else if (errorCode === 'host_rejected') {
    message = localize('com_ui_doc_preview_host_rejected');
  } else if (errorCode === 'obo_failed') {
    message = errorDetail?.trim() || localize('com_ui_doc_preview_obo_failed');
  } else if (reason === 'error') {
    message = localize('com_ui_doc_preview_error');
  }

  return (
    <div className="text-text-secondary flex h-full flex-col items-center justify-center gap-3 px-6 text-center text-sm">
      <FileWarning className="text-text-tertiary size-10" aria-hidden />
      <p className="max-w-md break-words">{message}</p>
      <p className="text-text-tertiary text-xs">{localize('com_ui_doc_preview_download_hint')}</p>
    </div>
  );
}
