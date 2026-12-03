import { useEffect, useRef } from 'react';
import { useIsPartsPreview } from '@librechat/chat/react';
import { sharePointLinksInMarkdown } from 'librechat-data-provider';
import useOpenDocument from './useOpenDocument';

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

function withoutCode(markdown: string): string {
  return markdown.replace(/```[\s\S]*?```|`[^`\n]*`/g, '');
}

/**
 * Opens the Documents panel when the reply being generated first contains a
 * complete SharePoint PowerPoint link. A stored message does not, and neither
 * does the inert picture of a subagent row.
 */
export default function useRevealPowerPoint(
  content: string,
  isLatestMessage: boolean,
  isSubmitting: boolean,
) {
  const preview = useIsPartsPreview();
  const openDocument = useOpenDocument();
  const generating = useRef(false);
  const opened = useRef<string | null>(null);

  if (preview || !isLatestMessage) {
    generating.current = false;
  } else if (isSubmitting) {
    generating.current = true;
  }

  useEffect(() => {
    if (preview || !isLatestMessage || !generating.current) {
      return;
    }
    const link = sharePointLinksInMarkdown(withoutCode(content)).find(
      (item) => item.extension === 'pptx',
    );
    if (link == null || opened.current === link.url) {
      return;
    }
    opened.current = link.url;
    openDocument({
      fileId: `onedrive:${link.url}`,
      filename: link.filename,
      type: PPTX_MIME,
      oneDriveUrl: link.url,
    });
  }, [content, isLatestMessage, isSubmitting, openDocument, preview]);
}
