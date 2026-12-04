import { useEffect, useRef } from 'react';
import { useRecoilValue } from 'recoil';
import { useAtomValue, useSetAtom } from 'jotai';
import type { TMessage } from 'librechat-data-provider';
import {
  documentsPanelOpenAtom,
  modifiedFileOfferAtom,
  oneDriveAssistantBannerAtom,
  oneDriveRefreshNonceAtom,
  openOneDriveIdentityAtom,
  selectedDocumentAtom,
} from './state';
import {
  classifyDocumentEdit,
  collectFinishedTools,
  messagePlainText,
  textLinksDisplayedFile,
} from './editRefresh';
import { useCachedMessages } from '~/data-provider/Messages/queries';
import { useLocalize } from '~/hooks';
import store from '~/store';

const FOLLOW_UP_MS = [5_000, 15_000];
const BANNER_MS = 4_000;

function assistantBanner(now: Date): string {
  const hh = String(now.getHours()).padStart(2, '0');
  const mm = String(now.getMinutes()).padStart(2, '0');
  return `${hh}:${mm}`;
}

/**
 * Reloads the open OneDrive preview when an edit tool finishes, and again
 * while Microsoft's preview catches up. A result that names another file
 * offers to open it instead.
 */
export default function useEditRefresh() {
  const localize = useLocalize();
  const conversationId = useRecoilValue(store.conversationIdByIndex(0));
  const { data: messages } = useCachedMessages<TMessage[]>(conversationId ?? '');
  const panelOpen = useAtomValue(documentsPanelOpenAtom);
  const selected = useAtomValue(selectedDocumentAtom);
  const identity = useAtomValue(openOneDriveIdentityAtom);
  const bumpRefresh = useSetAtom(oneDriveRefreshNonceAtom);
  const setBanner = useSetAtom(oneDriveAssistantBannerAtom);
  const setOffer = useSetAtom(modifiedFileOfferAtom);
  const seenTools = useRef<Set<string> | null>(null);
  const seenLink = useRef<{ messageId: string; linked: boolean } | null>(null);
  const timers = useRef<Array<ReturnType<typeof setTimeout>>>([]);
  const urlRef = useRef(selected?.oneDriveUrl);
  const conversationRef = useRef(conversationId);
  urlRef.current = selected?.oneDriveUrl;

  if (conversationRef.current !== conversationId) {
    conversationRef.current = conversationId;
    seenTools.current = null;
    seenLink.current = null;
  }

  useEffect(() => {
    return () => {
      for (const timer of timers.current) {
        clearTimeout(timer);
      }
    };
  }, []);

  useEffect(() => {
    if (!panelOpen || !selected?.oneDriveUrl || messages == null) {
      return;
    }
    const displayed = {
      url: selected.oneDriveUrl,
      filename: selected.filename,
      driveId: identity?.url === selected.oneDriveUrl ? identity.driveId : null,
      itemId: identity?.url === selected.oneDriveUrl ? identity.itemId : null,
    };
    const tools = collectFinishedTools(messages);
    const latest = [...messages].reverse().find((message) => message.isCreatedByUser !== true);
    const linked = latest
      ? textLinksDisplayedFile(messagePlainText(latest), selected.oneDriveUrl)
      : false;

    if (seenTools.current == null) {
      seenTools.current = new Set(tools.map((tool) => tool.id));
      seenLink.current = latest ? { messageId: latest.messageId, linked } : null;
      return;
    }

    const schedule = () => {
      for (const timer of timers.current) {
        clearTimeout(timer);
      }
      const label = localize('com_ui_doc_updated_by_assistant', {
        0: assistantBanner(new Date()),
      });
      setBanner(label);
      const url = selected.oneDriveUrl;
      const run = () => {
        if (urlRef.current === url) {
          bumpRefresh((nonce) => nonce + 1);
        }
      };
      run();
      timers.current = [
        ...FOLLOW_UP_MS.map((delay) => setTimeout(run, delay)),
        setTimeout(() => setBanner(null), BANNER_MS),
      ];
    };

    let reload = false;
    for (const tool of tools) {
      if (seenTools.current.has(tool.id)) {
        continue;
      }
      seenTools.current.add(tool.id);
      const action = classifyDocumentEdit(tool.name, tool.output, displayed);
      if (action.kind === 'reload') {
        reload = true;
        setOffer(null);
      } else if (action.kind === 'other' && action.url) {
        setOffer({ url: action.url, filename: action.filename });
      }
    }
    if (latest) {
      const previous = seenLink.current;
      const becameLinked =
        linked &&
        (previous == null || previous.messageId !== latest.messageId || previous.linked === false);
      seenLink.current = { messageId: latest.messageId, linked };
      if (becameLinked && previous != null) {
        reload = true;
      }
    }
    if (reload) {
      schedule();
    }
  }, [
    bumpRefresh,
    identity,
    localize,
    messages,
    panelOpen,
    selected?.filename,
    selected?.oneDriveUrl,
    setBanner,
    setOffer,
  ]);
}
