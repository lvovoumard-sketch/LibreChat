import { memo, useCallback } from 'react';
import { FilePreview, getFileType } from '@librechat/chat/components';
import { useLocalize } from '~/hooks';
import { cn } from '~/utils';
import useOpenDocument from './useOpenDocument';
import { getDocumentViewerKind } from './kinds';

type DocumentLinkChipProps = {
  filename: string;
  fileId?: string;
  userId?: string;
  remoteUrl?: string;
  type?: string;
  className?: string;
};

/**
 * Attachment-style chip for markdown document links that open the Documents panel.
 */
function DocumentLinkChip({
  filename,
  fileId,
  userId,
  remoteUrl,
  type,
  className,
}: DocumentLinkChipProps) {
  const localize = useLocalize();
  const openDocument = useOpenDocument();
  const kind = getDocumentViewerKind(filename, type);
  const fileType = getFileType(type || mimeGuess(filename));

  const onOpen = useCallback(() => {
    openDocument({
      fileId: fileId || (remoteUrl ? `remote:${remoteUrl}` : filename),
      filename,
      userId,
      type: type || mimeGuess(filename),
      remoteUrl,
    });
  }, [fileId, filename, openDocument, remoteUrl, type, userId]);

  if (kind === false) {
    return null;
  }

  return (
    <span className={cn('my-1 inline-flex max-w-full', className)}>
      <button
        type="button"
        onClick={onOpen}
        aria-label={localize('com_ui_doc_preview_open', { 0: filename })}
        className={cn(
          'border-border-light bg-surface-hover-alt hover:bg-surface-active relative flex max-w-full items-center gap-2 overflow-hidden rounded-2xl border px-2 py-1.5 text-left transition-colors',
          'focus-visible:ring-text-primary focus-visible:ring-offset-surface-primary focus-visible:ring-2 focus-visible:ring-offset-1 focus-visible:outline-hidden',
        )}
      >
        <FilePreview file={{ filename, type: type || mimeGuess(filename) }} fileType={fileType} />
        <span className="min-w-0">
          <span className="text-text-primary block truncate text-sm font-medium">{filename}</span>
          <span className="text-text-tertiary block truncate text-xs">{fileType.title}</span>
        </span>
      </button>
    </span>
  );
}

function mimeGuess(filename: string): string {
  const ext = filename.includes('.')
    ? filename.slice(filename.lastIndexOf('.') + 1).toLowerCase()
    : '';
  switch (ext) {
    case 'pdf':
      return 'application/pdf';
    case 'pptx':
      return 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    case 'ppt':
      return 'application/vnd.ms-powerpoint';
    case 'docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case 'csv':
      return 'text/csv';
    case 'png':
      return 'image/png';
    case 'jpg':
    case 'jpeg':
      return 'image/jpeg';
    case 'gif':
      return 'image/gif';
    case 'webp':
      return 'image/webp';
    case 'odp':
      return 'application/vnd.oasis.opendocument.presentation';
    case 'odt':
      return 'application/vnd.oasis.opendocument.text';
    case 'ods':
      return 'application/vnd.oasis.opendocument.spreadsheet';
    default:
      return 'application/octet-stream';
  }
}

export default memo(DocumentLinkChip);
