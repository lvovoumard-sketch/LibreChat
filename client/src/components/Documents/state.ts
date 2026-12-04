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
 * Bumped when an agent reply (re)links the currently open OneDrive file so the
 * Documents panel reloads the official Office embed immediately.
 */
export const oneDriveRefreshNonceAtom = atom(0);

/** Shown briefly after an assistant edit reloads the open OneDrive preview. */
export const oneDriveAssistantBannerAtom = atom<string | null>(null);

/** Graph identity of the embed currently shown, used to tell edits of this file from another. */
export const openOneDriveIdentityAtom = atom<{
  url: string;
  filename: string;
  driveId: string | null;
  itemId: string | null;
} | null>(null);

/** A tool result named a different file than the one on screen. */
export const modifiedFileOfferAtom = atom<{ url: string; filename: string } | null>(null);

/** Max bytes loaded into a viewer (Pi 5 / Docker memory). Larger files get download-only. */
export const DOCUMENT_PREVIEW_MAX_BYTES = 25 * 1024 * 1024;
