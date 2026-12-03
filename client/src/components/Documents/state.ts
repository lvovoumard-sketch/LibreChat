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
   * SharePoint / OneDrive file URL. Fetched via authenticated
   * `POST /api/files/onedrive/preview` (Graph OBO), never from the browser.
   */
  onedriveUrl?: string;
  /** Original Office Online link shown as a secondary action. */
  officeOnlineUrl?: string;
  shareId?: string;
  deliveryPath?: string;
};

export const documentsPanelOpenAtom = atom(false);

export const selectedDocumentAtom = atom<SelectedDocument | null>(null);

/** Max bytes loaded into a viewer (Pi 5 / Docker memory). Larger files get download-only. */
export const DOCUMENT_PREVIEW_MAX_BYTES = 25 * 1024 * 1024;
