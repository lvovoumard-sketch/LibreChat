import { FileWarning } from 'lucide-react';
import type { DocumentPreviewErrorCode } from '../useDocumentBlob';
import { useLocalize } from '~/hooks';

export default function UnavailableViewer({
  reason = 'unsupported',
  errorCode,
  errorDetail,
}: {
  reason?: 'unsupported' | 'tooLarge' | 'error';
  errorCode?: DocumentPreviewErrorCode;
  errorDetail?: string | null;
}) {
  const localize = useLocalize();

  let message = localize('com_ui_doc_preview_unavailable');
  if (reason === 'tooLarge' || errorCode === 'too_large') {
    message = localize('com_ui_doc_preview_too_large');
  } else if (errorCode === 'reauthenticate') {
    message = localize('com_ui_doc_preview_reauth');
  } else if (errorCode === 'forbidden') {
    message = localize('com_ui_doc_preview_forbidden');
  } else if (errorCode === 'not_found') {
    message = localize('com_ui_doc_preview_not_found');
  } else if (errorCode === 'obo_failed') {
    message = errorDetail?.trim()
      ? localize('com_ui_doc_preview_obo_failed_detail', { 0: errorDetail.trim() })
      : localize('com_ui_doc_preview_obo_failed');
  } else if (reason === 'error') {
    message = errorDetail?.trim() || localize('com_ui_doc_preview_error');
  }

  return (
    <div className="text-text-secondary flex h-full flex-col items-center justify-center gap-3 px-6 text-center text-sm">
      <FileWarning className="text-text-tertiary size-10" aria-hidden />
      <p>{message}</p>
      {errorCode === 'obo_failed' && errorDetail?.trim() ? (
        <p className="text-text-tertiary max-w-prose text-xs break-words">{errorDetail}</p>
      ) : null}
      <p className="text-text-tertiary text-xs">{localize('com_ui_doc_preview_download_hint')}</p>
    </div>
  );
}
