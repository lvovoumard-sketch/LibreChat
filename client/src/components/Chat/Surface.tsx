import { useMemo } from 'react';
import { useSetAtom } from 'jotai';
import { ChatSurfaceProvider } from '@librechat/chat/react';
import { useRecoilCallback, useRecoilValue, useResetRecoilState, useSetRecoilState } from 'recoil';
import type { ChatSurface } from '@librechat/chat/react';
import type { ReactNode } from 'react';
import {
  documentsPanelOpenAtom,
  selectedDocumentAtom,
} from '~/components/Documents/state';
import useComposerBindings from '~/hooks/Input/useComposerBindings';
import store from '~/store';

/**
 * The application's adapter for {@link ChatSurface}. Every preference and
 * shell command the chat surface consumes is resolved here, in host territory,
 * so the feature below never reaches into the app store for them.
 */
export default function AppChatSurface({ children }: { children: ReactNode }) {
  const enterToSend = useRecoilValue(store.enterToSend);
  const maximizeChatSpace = useRecoilValue(store.maximizeChatSpace);
  const showScrollButton = useRecoilValue(store.showScrollButton);
  const composerBindings = useComposerBindings();
  const setArtifactsVisible = useSetRecoilState(store.artifactsVisibility);
  const resetCurrentArtifactId = useResetRecoilState(store.currentArtifactId);
  const setDocumentsOpen = useSetAtom(documentsPanelOpenAtom);
  const setSelectedDocument = useSetAtom(selectedDocumentAtom);
  const handOffComposerText = useRecoilCallback(
    ({ set }) =>
      (conversationId: string, text: string) =>
        set(store.pendingComposerTextByConvoId(conversationId), text),
    [],
  );

  const value = useMemo<ChatSurface>(
    () => ({
      enterToSend,
      maximizeChatSpace,
      showScrollButton,
      composerBindings,
      /** The right slot is shared: artifacts, documents, subagent, side chat. */
      claimForeground: () => {
        resetCurrentArtifactId();
        setArtifactsVisible(false);
        setDocumentsOpen(false);
        setSelectedDocument(null);
      },
      handOffComposerText,
    }),
    [
      composerBindings,
      enterToSend,
      handOffComposerText,
      maximizeChatSpace,
      resetCurrentArtifactId,
      setArtifactsVisible,
      setDocumentsOpen,
      setSelectedDocument,
      showScrollButton,
    ],
  );

  return <ChatSurfaceProvider value={value}>{children}</ChatSurfaceProvider>;
}
