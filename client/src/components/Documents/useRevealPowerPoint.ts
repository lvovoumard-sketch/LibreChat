import { useEffect, useRef } from 'react';
import { useAtomValue } from 'jotai';
import { useIsPartsPreview } from '@librechat/chat/react';
import { sharePointLinksInMarkdown } from 'librechat-data-provider';
import useOpenDocument from './useOpenDocument';
import { selectedDocumentAtom } from './state';

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

function withoutCode(markdown: string): string {
  return markdown.replace(/```[\s\S]*?```|`[^`\n]*`/g, '');
}

/**
 * Opens the Documents panel when the reply being generated first contains a
 * complete SharePoint PowerPoint link. Calling openDocument again for the same
 * OneDrive URL reloads the Office embed (see useOpenDocument).
 */
export default function useRevealPowerPoint(
  content: string,
  isLatestMessage: boolean,
  isSubmitting: boolean,
) {
  const preview = useIsPartsPreview();
  const openDocument = useOpenDocument();
  const selected = useAtomValue(selectedDocumentAtom);
  const generating = useRef(false);
  const openedForGeneration = useRef<string | null>(null);
  const wasSubmitting = useRef(false);

  if (preview || !isLatestMessage) {
    generating.current = false;
  } else if (isSubmitting) {
    if (!wasSubmitting.current) {
      openedForGeneration.current = null;
    }
    generating.current = true;
  }
  wasSubmitting.current = isSubmitting && isLatestMessage && !preview;

  useEffect(() => {
    if (preview || !isLatestMessage || !generating.current) {
      return;
    }
    const link = sharePointLinksInMarkdown(withoutCode(content)).find(
      (item) => item.extension === 'pptx',
    );
    if (link == null) {
      return;
    }

    const alreadyOpenedThisReply = openedForGeneration.current === link.url;
    if (alreadyOpenedThisReply && selected?.oneDriveUrl === link.url) {
      return;
    }

    openedForGeneration.current = link.url;
    openDocument({
      fileId: `onedrive:${link.url}`,
      filename: link.filename,
      type: PPTX_MIME,
      oneDriveUrl: link.url,
    });
  }, [content, isLatestMessage, isSubmitting, openDocument, preview, selected?.oneDriveUrl]);
}
