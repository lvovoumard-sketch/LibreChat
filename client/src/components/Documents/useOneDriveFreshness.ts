import { useEffect, useRef } from 'react';
import { useAtomValue, useSetAtom } from 'jotai';
import { useIsSubmitting } from '@librechat/chat/react';
import { documentsPanelOpenAtom, oneDriveCheckAtom, selectedDocumentAtom } from './state';

/**
 * While a OneDrive file is open, compare its eTag when the user sends a message
 * and when that reply finishes. Subagents run inside the parent generation, so
 * the falling edge of submission is the end of the whole turn.
 */
export default function useOneDriveFreshness() {
  const submitting = useIsSubmitting(0);
  const panelOpen = useAtomValue(documentsPanelOpenAtom);
  const selected = useAtomValue(selectedDocumentAtom);
  const setCheck = useSetAtom(oneDriveCheckAtom);
  const wasSubmitting = useRef<boolean | null>(null);

  useEffect(() => {
    if (!panelOpen || !selected?.oneDriveUrl) {
      wasSubmitting.current = null;
      return;
    }
    if (wasSubmitting.current === null) {
      wasSubmitting.current = submitting;
      return;
    }
    if (wasSubmitting.current === submitting) {
      return;
    }
    const started = submitting;
    wasSubmitting.current = submitting;
    setCheck((current) => ({ id: current.id + 1, reason: started ? 'send' : 'finish' }));
  }, [panelOpen, selected?.oneDriveUrl, setCheck, submitting]);
}
