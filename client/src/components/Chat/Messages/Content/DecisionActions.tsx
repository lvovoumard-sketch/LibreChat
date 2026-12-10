import { useCallback, useMemo } from 'react';
import { useMessagesHost } from '@librechat/chat/react';
import {
  ContentTypes,
  DECISION_MODIFY_PREFIX,
  DECISION_REJECT_TEXT,
  DECISION_VALIDATE_TEXT,
  matchDecisionOutcome,
  parseDecisionMarker,
} from 'librechat-data-provider';
import type { DecisionOutcome, TMessage, TMessageContentParts } from 'librechat-data-provider';
import { useChatContext, useChatFormContext } from '~/Providers';
import { composerTextareaId } from '~/common';
import { useSubmitMessage } from '~/hooks';
import { useLocalize } from '~/hooks';
import { cn } from '~/utils';

function textFromParts(content: Array<TMessageContentParts | undefined> | undefined): string {
  if (!Array.isArray(content) || content.length === 0) {
    return '';
  }
  const chunks: string[] = [];
  for (const part of content) {
    if (part?.type !== ContentTypes.TEXT) {
      continue;
    }
    const value = typeof part.text === 'string' ? part.text : part.text?.value;
    if (typeof value === 'string' && value.length > 0) {
      chunks.push(value);
    }
  }
  return chunks.join('\n');
}

function messagePlainText(message: TMessage | undefined): string {
  if (!message) {
    return '';
  }
  if (typeof message.text === 'string' && message.text.length > 0) {
    return message.text;
  }
  return textFromParts(message.content);
}

function outcomeFromMessages(
  messages: TMessage[] | undefined,
  parentMessageId: string,
  treeChildren?: TMessage[] | null,
): DecisionOutcome | null {
  const children = treeChildren?.length
    ? treeChildren
    : messages?.filter(
        (entry) => entry.parentMessageId === parentMessageId && entry.isCreatedByUser,
      );

  if (!children?.length) {
    return null;
  }

  for (let i = children.length - 1; i >= 0; i -= 1) {
    const child = children[i];
    if (!child?.isCreatedByUser) {
      continue;
    }
    const outcome = matchDecisionOutcome(messagePlainText(child));
    if (outcome) {
      return outcome;
    }
  }
  return null;
}

const OUTCOME_LABEL: Record<
  DecisionOutcome,
  'com_ui_decision_validated' | 'com_ui_decision_rejected' | 'com_ui_decision_modified'
> = {
  validated: 'com_ui_decision_validated',
  rejected: 'com_ui_decision_rejected',
  modified: 'com_ui_decision_modified',
};

type DecisionActionsProps = {
  messageId: string;
  content?: Array<TMessageContentParts | undefined> | null;
  text?: string | null;
  isLatestMessage?: boolean;
  isSubmitting?: boolean;
  isCreatedByUser?: boolean;
};

/**
 * Valider / Refuser / Modifier under an assistant bubble that ends with [[decision]].
 * Active only on the latest finished assistant message; otherwise shows a greyed outcome.
 */
export default function DecisionActions({
  messageId,
  content,
  text,
  isLatestMessage = false,
  isSubmitting = false,
  isCreatedByUser = false,
}: DecisionActionsProps) {
  const localize = useLocalize();
  const { submitMessage } = useSubmitMessage();
  const { index, conversation } = useChatContext();
  const methods = useChatFormContext();
  const messages = useMessagesHost().useConversationMessages(
    conversation?.conversationId,
    isSubmitting,
  );

  const sourceText = useMemo(() => {
    if (typeof text === 'string' && text.length > 0) {
      return text;
    }
    return textFromParts(content ?? undefined);
  }, [content, text]);

  const parsed = useMemo(
    () => parseDecisionMarker(sourceText, { streaming: isSubmitting && isLatestMessage }),
    [sourceText, isSubmitting, isLatestMessage],
  );

  const message = useMemo(
    () => messages?.find((entry) => entry.messageId === messageId),
    [messages, messageId],
  );

  const outcome = useMemo(
    () => outcomeFromMessages(messages, messageId, message?.children),
    [messages, messageId, message?.children],
  );

  const hasUserReply = useMemo(() => {
    if (message?.children?.some((child) => child?.isCreatedByUser)) {
      return true;
    }
    return Boolean(
      messages?.some((entry) => entry.parentMessageId === messageId && entry.isCreatedByUser),
    );
  }, [message?.children, messages, messageId]);

  const handleValidate = useCallback(() => {
    submitMessage({ text: DECISION_VALIDATE_TEXT });
  }, [submitMessage]);

  const handleReject = useCallback(() => {
    submitMessage({ text: DECISION_REJECT_TEXT });
  }, [submitMessage]);

  const handleModify = useCallback(() => {
    methods.setValue('text', DECISION_MODIFY_PREFIX, { shouldValidate: true, shouldDirty: true });
    requestAnimationFrame(() => {
      const el = document.getElementById(composerTextareaId(index)) as HTMLTextAreaElement | null;
      if (!el) {
        return;
      }
      el.focus();
      const end = DECISION_MODIFY_PREFIX.length;
      el.setSelectionRange(end, end);
    });
  }, [index, methods]);

  if (isCreatedByUser || !parsed.hasDecision) {
    return null;
  }

  const showActive = isLatestMessage && !isSubmitting && !hasUserReply && outcome == null;
  if (!showActive && outcome == null) {
    return null;
  }

  return (
    <div
      className="cs-decision-actions mt-3 flex flex-col gap-2"
      role="group"
      aria-label={localize('com_ui_decision_actions')}
    >
      {parsed.label ? (
        <p className="text-text-secondary text-sm">
          {localize('com_ui_decision_proposed_action', { 0: parsed.label })}
        </p>
      ) : null}

      {showActive ? (
        <div className="flex flex-wrap gap-2">
          <button
            type="button"
            className={cn(
              'rounded-xl px-3.5 py-2 text-sm font-medium',
              'bg-surface-submit text-white',
              'hover:bg-surface-submit-hover',
              'focus-visible:ring-surface-submit focus-visible:ring-2 focus-visible:ring-offset-2 focus-visible:outline-hidden',
              'transition-colors',
            )}
            onClick={handleValidate}
          >
            {localize('com_ui_decision_validate')}
          </button>
          <button
            type="button"
            className={cn(
              'rounded-xl px-3.5 py-2 text-sm font-medium',
              'bg-surface-secondary text-text-primary',
              'hover:bg-surface-tertiary',
              'focus-visible:ring-border-medium focus-visible:ring-2 focus-visible:ring-offset-2 focus-visible:outline-hidden',
              'transition-colors',
            )}
            onClick={handleReject}
          >
            {localize('com_ui_decision_reject')}
          </button>
          <button
            type="button"
            className={cn(
              'rounded-xl px-3.5 py-2 text-sm font-medium',
              'border-border-medium text-text-primary border bg-transparent',
              'hover:bg-surface-hover',
              'focus-visible:ring-border-medium focus-visible:ring-2 focus-visible:ring-offset-2 focus-visible:outline-hidden',
              'transition-colors',
            )}
            onClick={handleModify}
          >
            {localize('com_ui_decision_modify')}
          </button>
        </div>
      ) : (
        <p
          className={cn(
            'text-text-tertiary inline-flex w-fit items-center rounded-xl px-3 py-1.5 text-sm',
            'border-border-light bg-surface-secondary border backdrop-blur-sm',
          )}
          aria-live="polite"
        >
          {localize(OUTCOME_LABEL[outcome!])}
        </p>
      )}
    </div>
  );
}
