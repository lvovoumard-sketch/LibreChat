import { useMemo } from 'react';
import { useTranslation } from 'react-i18next';
import { formatTurnCost, isTurnCost } from 'librechat-data-provider';
import { useSubmission, useIsSubmitting } from '@librechat/chat/react';
import type { TurnCost, TMessage } from 'librechat-data-provider';
import type { TranslationKeys } from '~/hooks';
import { useGetStartupConfig } from '~/data-provider';
import { useLocalize } from '~/hooks';

const CONTEXT_KEYS: Record<string, TranslationKeys> = {
  message: 'com_ui_cost_context_message',
  abort: 'com_ui_cost_context_abort',
  subagent: 'com_ui_cost_context_subagent',
  detached: 'com_ui_cost_context_subagent',
  sequential: 'com_ui_cost_context_sequential',
  summarization: 'com_ui_cost_context_summarization',
  title: 'com_ui_cost_context_title',
  'activity-label': 'com_ui_cost_context_activity',
};

export function conversationCostLabel(
  costs: TurnCost[],
  options: { currency: 'USD' | 'EUR'; rate: number; locale: string },
): string | null {
  let usd = 0;
  let approximate = false;
  let counted = false;
  for (const cost of costs) {
    if (cost.parts.length === 0) {
      continue;
    }
    counted = true;
    usd += cost.usd;
    if (cost.approximate) {
      approximate = true;
    }
  }
  if (!counted) {
    return null;
  }
  return formatTurnCost(usd, { ...options, approximate });
}

export default function MessageCost({ message }: { message: TMessage }) {
  const localize = useLocalize();
  const { i18n } = useTranslation();
  const isSubmitting = useIsSubmitting(0);
  const submission = useSubmission(0);
  const { data: startupConfig } = useGetStartupConfig();
  const config = startupConfig?.messageCost;
  const turnCost = isTurnCost(message.metadata?.turnCost) ? message.metadata.turnCost : undefined;
  const pending =
    isSubmitting &&
    turnCost == null &&
    submission?.userMessage?.messageId != null &&
    submission.userMessage.messageId === message.messageId;

  const lines = useMemo(() => {
    if (!config?.enabled || !turnCost || turnCost.parts.length === 0) {
      return [];
    }
    return turnCost.parts.map((part) => {
      const key = CONTEXT_KEYS[part.context];
      return localize('com_ui_message_cost_part', {
        context: key ? localize(key) : part.context,
        model: part.model || '—',
        input: part.inputTokens,
        output: part.outputTokens,
        cost: formatTurnCost(part.usd, {
          currency: config.currency,
          rate: config.usdEurRate,
          locale: i18n.language,
        }),
      });
    });
  }, [config, i18n.language, localize, turnCost]);

  if (!config?.enabled) {
    return null;
  }
  if (pending) {
    return (
      <p className="text-text-secondary mt-1 text-right text-xs" aria-live="polite">
        {localize('com_ui_message_cost_pending')}
      </p>
    );
  }
  if (!turnCost || turnCost.parts.length === 0) {
    return null;
  }

  const label = formatTurnCost(turnCost.usd, {
    currency: config.currency,
    rate: config.usdEurRate,
    approximate: turnCost.approximate,
    locale: i18n.language,
  });

  return (
    <p className="text-text-secondary mt-1 text-right text-xs">
      <span className="group relative inline-flex" tabIndex={0}>
        <span>{label}</span>
        <span
          role="tooltip"
          className="bg-surface-chat border-border-light text-text-primary pointer-events-none absolute top-full right-0 z-10 mt-1 hidden w-max max-w-xs rounded-lg border px-2 py-1 text-left shadow-sm group-focus-within:block group-hover:block"
        >
          {lines.map((line) => (
            <span key={line} className="block">
              {line}
            </span>
          ))}
        </span>
      </span>
    </p>
  );
}
