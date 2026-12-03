import { useEffect, useRef } from 'react';
import type { MessagePartsFilePreviewProps } from '~/hooks/Chat/contract';
import { useShareContext } from '~/Providers';
import { useMessagePartsHost } from '~/Providers/MessagePartsHostContext';
import useOpenDocument from './useOpenDocument';
import { canPreviewDocument } from './kinds';

/**
 * Host slot for `renderFilePreview`: when MessageFiles / citations ask to open
 * a file, route it into the Documents side panel instead of a modal.
 */
export default function FilePreviewBridge(props: MessagePartsFilePreviewProps) {
  const openDocument = useOpenDocument();
  const { shareId } = useShareContext();
  const { useUser } = useMessagePartsHost();
  const user = useUser();
  const openedFor = useRef<string | null>(null);

  useEffect(() => {
    if (!props.open || !props.fileId) {
      if (!props.open) {
        openedFor.current = null;
      }
      return;
    }
    if (openedFor.current === props.fileId) {
      return;
    }
    openedFor.current = props.fileId;
    openDocument({
      fileId: props.fileId,
      filename: props.fileName,
      userId: user?.id,
      type: props.fileType,
      source: props.fileSource,
      bytes: props.fileSize,
      href: props.filePath,
      shareId: shareId || undefined,
      deliveryPath: props.deliveryPath,
    });
    props.onOpenChange(false);
  }, [openDocument, props, shareId, user?.id]);

  return null;
}

export { canPreviewDocument };
