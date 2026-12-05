import { atom } from 'jotai';

/** A conversation file opened in the Documents side panel. */
export type SelectedDocument = {
  fileId: string;
  filename: string;
  userId?: string;
  type?: string;
  source?: string;
  bytes?: number;
  /** Code-execution / remote download path when there is no owned file_id route. */
  href?: string;
  /**
   * Absolute allowlisted URL (agent/MCP markdown link). Fetched via
   * `/api/files/remote` — never from the browser directly.
   */
  remoteUrl?: string;
  /**
   * SharePoint/OneDrive file URL. Preview bytes come from
   * POST /api/files/onedrive/preview (the user's Graph token), not the remote proxy.
   */
  oneDriveUrl?: string;
  shareId?: string;
  deliveryPath?: string;
};

export const documentsPanelOpenAtom = atom(false);

export const selectedDocumentAtom = atom<SelectedDocument | null>(null);

/**
 * Bumped to force a new Office embed URL (manual refresh, or the same file opened again).
 */
export const oneDriveRefreshNonceAtom = atom(0);

/**
 * Asks the open preview to compare eTags. `finish` may schedule one follow-up
 * check; `send` does not.
 */
export const oneDriveCheckAtom = atom<{ id: number; reason: 'send' | 'finish' }>({
  id: 0,
  reason: 'send',
});

/** Max bytes loaded into a viewer (Pi 5 / Docker memory). Larger files get download-only. */
export const DOCUMENT_PREVIEW_MAX_BYTES = 25 * 1024 * 1024;
