import type {
  CostCurrency,
  MessageCostConfig,
  TurnCost,
  TurnCostPart,
} from 'librechat-data-provider';
import type { UsageMetadata } from '~/stream/interfaces/IJobStore';
import type { EndpointTokenConfig } from '~/types/tokens';
import type { PricingFns } from './transactions';
import { computeUsageCostUSD } from './usage';
import { isEnabled } from '~/utils/common';

export interface TurnCostGroup {
  context: string;
  usages: UsageMetadata[];
}

export interface TurnCostTransaction {
  messageId?: string;
  model?: string;
  context?: string;
  tokenType?: string;
  tokenValue?: number;
  rawAmount?: number;
}

export interface TurnCostMessage {
  messageId?: string;
  parentMessageId?: string | null;
  isCreatedByUser?: boolean;
  metadata?: { turnCost?: unknown } | null;
}

const EMPTY: TurnCost = { usd: 0, approximate: false, parts: [] };

/** `SHOW_MESSAGE_COST`, `COST_CURRENCY`, `COST_USD_EUR_RATE`. Off unless the flag is set. */
export function readMessageCostConfig(env: NodeJS.ProcessEnv = process.env): MessageCostConfig {
  const currency: CostCurrency = env.COST_CURRENCY === 'EUR' ? 'EUR' : 'USD';
  const parsed = Number(env.COST_USD_EUR_RATE);
  return {
    enabled: isEnabled(env.SHOW_MESSAGE_COST),
    currency,
    usdEurRate: Number.isFinite(parsed) && parsed > 0 ? parsed : 0.92,
  };
}

function partFromUsage(
  usage: UsageMetadata,
  context: string,
  pricing: PricingFns,
  resolveConfig?: (usage: UsageMetadata) => EndpointTokenConfig | undefined,
): TurnCostPart {
  const provider = usage.providerCostUSD;
  const exact = typeof provider === 'number' && Number.isFinite(provider) && provider >= 0;
  let usd = 0;
  if (exact) {
    usd = provider;
  } else {
    try {
      usd = computeUsageCostUSD(usage, pricing, resolveConfig?.(usage));
    } catch {
      usd = 0;
    }
  }
  if (!Number.isFinite(usd) || usd < 0) {
    usd = 0;
  }
  return {
    context: usage.usage_type ?? context,
    ...(usage.model ? { model: usage.model } : {}),
    inputTokens: Number(usage.input_tokens) || 0,
    outputTokens: Number(usage.output_tokens) || 0,
    usd,
    exact,
  };
}

/**
 * Sums a turn. A call with `providerCostUSD` is exact; every other call uses the
 * LibreChat rate table and marks the total approximate.
 */
export function buildTurnCost(
  groups: readonly TurnCostGroup[],
  pricing: PricingFns,
  resolveConfig?: (usage: UsageMetadata) => EndpointTokenConfig | undefined,
): TurnCost {
  const parts: TurnCostPart[] = [];
  let usd = 0;
  let approximate = false;
  for (const group of groups) {
    for (const usage of group.usages ?? []) {
      const part = partFromUsage(usage, group.context, pricing, resolveConfig);
      if (!part.exact) {
        approximate = true;
      }
      usd += part.usd;
      parts.push(part);
    }
  }
  return { usd, approximate, parts };
}

function preferredRows(rows: TurnCostTransaction[]): TurnCostTransaction[] {
  const tokenRows = rows.filter(
    (row) => row.tokenType === 'prompt' || row.tokenType === 'completion',
  );
  return tokenRows.length > 0 ? tokenRows : rows.filter((row) => row.tokenType === 'credits');
}

/** History backfill. OpenRouter cost was never stored, so the result is always approximate. */
export function turnCostFromTransactions(rows: readonly TurnCostTransaction[]): TurnCost {
  const groups = new Map<string, TurnCostTransaction[]>();
  for (const row of preferredRows([...rows])) {
    const key = `${row.context ?? 'message'}\0${row.model ?? ''}`;
    const list = groups.get(key);
    if (list) {
      list.push(row);
    } else {
      groups.set(key, [row]);
    }
  }
  const parts: TurnCostPart[] = [];
  let usd = 0;
  for (const list of groups.values()) {
    let inputTokens = 0;
    let outputTokens = 0;
    let partUsd = 0;
    for (const row of list) {
      const tokens = Math.abs(Number(row.rawAmount) || 0);
      if (row.tokenType === 'prompt') {
        inputTokens += tokens;
      } else if (row.tokenType === 'completion') {
        outputTokens += tokens;
      }
      partUsd += Math.abs(Number(row.tokenValue) || 0) / 1e6;
    }
    const sample = list[0];
    parts.push({
      context: sample?.context || 'message',
      ...(sample?.model ? { model: sample.model } : {}),
      inputTokens,
      outputTokens,
      usd: partUsd,
      exact: false,
    });
    usd += partUsd;
  }
  if (parts.length === 0) {
    return EMPTY;
  }
  return { usd, approximate: true, parts };
}

/**
 * Fills user messages that have no stored cost yet, using the newest assistant
 * child present in the same page. A user message whose reply is on another page
 * is left alone. Writes an empty cost when the reply has no transactions.
 */
export async function backfillTurnCosts<T extends TurnCostMessage>(
  messages: T[],
  deps: {
    userId: string;
    getTransactions: (filter: {
      user: string;
      messageId: { $in: string[] };
    }) => Promise<TurnCostTransaction[]>;
    setTurnCost: (userId: string, messageId: string, turnCost: TurnCost) => Promise<unknown>;
  },
): Promise<T[]> {
  if (!readMessageCostConfig().enabled || messages.length === 0) {
    return messages;
  }
  const missing = new Set<string>();
  for (const message of messages) {
    if (message.isCreatedByUser && message.messageId && message.metadata?.turnCost == null) {
      missing.add(message.messageId);
    }
  }
  if (missing.size === 0) {
    return messages;
  }
  const latestChild = new Map<string, string>();
  for (const message of messages) {
    if (
      message.isCreatedByUser ||
      !message.messageId ||
      !message.parentMessageId ||
      !missing.has(message.parentMessageId)
    ) {
      continue;
    }
    latestChild.set(message.parentMessageId, message.messageId);
  }
  if (latestChild.size === 0) {
    return messages;
  }
  const transactions = await deps.getTransactions({
    user: deps.userId,
    messageId: { $in: [...latestChild.values()] },
  });
  const byMessage = new Map<string, TurnCostTransaction[]>();
  for (const row of transactions) {
    if (!row.messageId) {
      continue;
    }
    const list = byMessage.get(row.messageId);
    if (list) {
      list.push(row);
    } else {
      byMessage.set(row.messageId, [row]);
    }
  }
  const updates = new Map<string, TurnCost>();
  for (const [userMessageId, childId] of latestChild) {
    updates.set(userMessageId, turnCostFromTransactions(byMessage.get(childId) ?? []));
  }
  await Promise.all(
    [...updates.entries()].map(([messageId, turnCost]) =>
      deps.setTurnCost(deps.userId, messageId, turnCost),
    ),
  );
  return messages.map((message) => {
    const turnCost = message.messageId ? updates.get(message.messageId) : undefined;
    if (!turnCost) {
      return message;
    }
    return {
      ...message,
      metadata: { ...(message.metadata ?? {}), turnCost },
    };
  });
}
