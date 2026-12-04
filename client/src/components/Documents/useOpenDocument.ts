import { useCallback } from 'react';
import { useAtomValue, useSetAtom } from 'jotai';
import { useResetRecoilState, useSetRecoilState } from 'recoil';
import { sideChatAtom, sideChatRequestAtom, activeSubagentPanel } from '@librechat/chat/react';
import type { SelectedDocument } from './state';
import {
  documentsPanelOpenAtom,
  oneDriveRefreshNonceAtom,
  selectedDocumentAtom,
} from './state';
import store from '~/store';

/**
 * Opens the Documents side panel for a file and clears the other right-slot
 * claimants (artifacts, side chat, subagent) so last-asked wins.
 * Re-opening the same OneDrive file reloads the official Office embed.
 */
export default function useOpenDocument() {
  const setOpen = useSetAtom(documentsPanelOpenAtom);
  const setSelected = useSetAtom(selectedDocumentAtom);
  const selected = useAtomValue(selectedDocumentAtom);
  const bumpRefresh = useSetAtom(oneDriveRefreshNonceAtom);
  const setArtifactsVisible = useSetRecoilState(store.artifactsVisibility);
  const resetCurrentArtifactId = useResetRecoilState(store.currentArtifactId);
  const setSideChat = useSetAtom(sideChatAtom);
  const withdrawSideChatRequest = useSetAtom(sideChatRequestAtom);
  const setSelectedSubagent = useSetAtom(activeSubagentPanel);

  return useCallback(
    (doc: SelectedDocument) => {
      resetCurrentArtifactId();
      setArtifactsVisible(false);
      setSideChat(null);
      withdrawSideChatRequest(null);
      setSelectedSubagent(null);
      if (doc.oneDriveUrl && selected?.oneDriveUrl === doc.oneDriveUrl) {
        bumpRefresh((n) => n + 1);
      }
      setSelected(doc);
      setOpen(true);
    },
    [
      bumpRefresh,
      resetCurrentArtifactId,
      selected?.oneDriveUrl,
      setArtifactsVisible,
      setOpen,
      setSelected,
      setSelectedSubagent,
      setSideChat,
      withdrawSideChatRequest,
    ],
  );
}

export function useCloseDocument() {
  const setOpen = useSetAtom(documentsPanelOpenAtom);
  const setSelected = useSetAtom(selectedDocumentAtom);

  return useCallback(() => {
    setOpen(false);
    setSelected(null);
  }, [setOpen, setSelected]);
}
