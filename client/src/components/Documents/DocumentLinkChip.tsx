import { memo, useCallback } from 'react';
import { ExternalLink } from 'lucide-react';
import { FilePreview, getFileType } from '@librechat/chat/components';
import useOpenDocument from './useOpenDocument';
import { getDocumentViewerKind } from './kinds';
import { useLocalize } from '~/hooks';
import { cn } from '~/utils';

type DocumentLinkChipProps = {
  filename: string;
  fileId?: string;
  userId?: string;
  remoteUrl?: string;
  /** Graph preview URL. Opens in the Documents panel. */
  oneDriveUrl?: string;
  /** Original Office Online URL for the secondary link. */
  officeUrl?: string;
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
  oneDriveUrl,
  officeUrl,
  type,
  className,
}: DocumentLinkChipProps) {
  const localize = useLocalize();
  const openDocument = useOpenDocument();
  const kind = getDocumentViewerKind(filename, type);
  const fileType = getFileType(type || mimeGuess(filename));

  let resolvedId = filename;
  if (fileId) {
    resolvedId = fileId;
  } else if (oneDriveUrl) {
    resolvedId = `onedrive:${oneDriveUrl}`;
  } else if (remoteUrl) {
    resolvedId = `remote:${remoteUrl}`;
  }

  const onOpen = useCallback(() => {
    openDocument({
      fileId: resolvedId,
      filename,
      userId,
      type: type || mimeGuess(filename),
      remoteUrl: oneDriveUrl ? undefined : remoteUrl,
      oneDriveUrl,
    });
  }, [filename, oneDriveUrl, openDocument, remoteUrl, resolvedId, type, userId]);

  if (kind === false) {
    return null;
  }

  return (
    <span className={cn('my-1 inline-flex max-w-full items-center gap-1', className)}>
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
      {officeUrl ? (
        <a
          href={officeUrl}
          target="_blank"
          rel="noopener noreferrer"
          aria-label={localize('com_ui_doc_open_office_online')}
          title={localize('com_ui_doc_open_office_online')}
          className="border-border-light text-text-secondary hover:bg-surface-active hover:text-text-primary focus-visible:ring-text-primary focus-visible:ring-offset-surface-primary inline-flex shrink-0 items-center gap-1 rounded-xl border px-2 py-1 text-xs whitespace-nowrap focus-visible:ring-2 focus-visible:ring-offset-1 focus-visible:outline-hidden"
        >
          <ExternalLink className="size-3.5" aria-hidden />
          {localize('com_ui_doc_open_office_online')}
        </a>
      ) : null}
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
