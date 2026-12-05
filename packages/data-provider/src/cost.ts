export type CostCurrency = 'USD' | 'EUR';

/** One billed model call inside a user turn. `usd` is always USD. */
export interface TurnCostPart {
  context: string;
  model?: string;
  inputTokens: number;
  outputTokens: number;
  usd: number;
  exact: boolean;
}

/**
 * Cost of one user request, stored on that user message.
 * `approximate` is true when any call lacked an OpenRouter `usage.cost`.
 */
export interface TurnCost {
  usd: number;
  approximate: boolean;
  parts: TurnCostPart[];
}

export interface MessageCostConfig {
  enabled: boolean;
  currency: CostCurrency;
  /** USD to EUR. Applied only when `currency` is EUR. */
  usdEurRate: number;
}

export function isTurnCost(value: unknown): value is TurnCost {
  if (value == null || typeof value !== 'object') {
    return false;
  }
  const cost = value as TurnCost;
  return (
    typeof cost.usd === 'number' &&
    typeof cost.approximate === 'boolean' &&
    Array.isArray(cost.parts)
  );
}

/**
 * Display amount. Two fraction digits, three under 0.01, and `< 0.001` below that.
 * Separators follow `locale`. The symbol is trailing (`0,02 $`, `0,02 €`).
 */
export function formatTurnCost(
  usd: number,
  options: {
    currency?: CostCurrency;
    rate?: number;
    approximate?: boolean;
    locale?: string;
  } = {},
): string {
  const currency = options.currency === 'EUR' ? 'EUR' : 'USD';
  const rate = currency === 'EUR' && options.rate != null && options.rate > 0 ? options.rate : 1;
  const amount = Math.abs(Number(usd) || 0) * rate;
  const locale = options.locale || 'en';
  const symbol = currency === 'EUR' ? '€' : '$';
  let body: string;
  if (amount > 0 && amount < 0.001) {
    const threshold = new Intl.NumberFormat(locale, {
      minimumFractionDigits: 3,
      maximumFractionDigits: 3,
    }).format(0.001);
    body = `< ${threshold} ${symbol}`;
  } else {
    const digits = amount > 0 && amount < 0.01 ? 3 : 2;
    const formatted = new Intl.NumberFormat(locale, {
      minimumFractionDigits: digits,
      maximumFractionDigits: digits,
    }).format(amount);
    body = `${formatted} ${symbol}`;
  }
  return options.approximate ? `≈ ${body}` : body;
}
