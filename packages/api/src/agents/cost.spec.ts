import type { PricingFns } from './transactions';
import { buildTurnCost, turnCostFromTransactions } from './cost';

const pricing: PricingFns = {
  getMultiplier: () => 1,
  getCacheMultiplier: () => 1,
};

describe('buildTurnCost', () => {
  it('marks a turn approximate when a subagent has no provider cost', () => {
    const cost = buildTurnCost(
      [
        {
          context: 'message',
          usages: [
            {
              model: 'parent',
              input_tokens: 100,
              output_tokens: 20,
              providerCostUSD: 0.02,
            },
            {
              usage_type: 'subagent',
              model: 'child',
              input_tokens: 5000,
              output_tokens: 1000,
            },
          ],
        },
      ],
      pricing,
    );

    expect(cost.approximate).toBe(true);
    expect(cost.usd).toBeCloseTo(0.02 + (5000 + 1000) / 1e6);
    expect(cost.parts.map((part) => [part.context, part.exact])).toEqual([
      ['message', true],
      ['subagent', false],
    ]);
  });

  it('keeps the total exact when every call has a provider cost', () => {
    const cost = buildTurnCost(
      [
        {
          context: 'message',
          usages: [
            { model: 'parent', input_tokens: 10, output_tokens: 2, providerCostUSD: 0.01 },
            {
              usage_type: 'subagent',
              model: 'child',
              input_tokens: 8,
              output_tokens: 4,
              providerCostUSD: 0.005,
            },
          ],
        },
        {
          context: 'title',
          usages: [{ model: 'title', input_tokens: 3, output_tokens: 1, providerCostUSD: 0.001 }],
        },
      ],
      pricing,
    );

    expect(cost.approximate).toBe(false);
    expect(cost.usd).toBeCloseTo(0.016);
    expect(cost.parts).toHaveLength(3);
  });
});

describe('turnCostFromTransactions', () => {
  it('sums prompt and completion rows and stays approximate', () => {
    const cost = turnCostFromTransactions([
      {
        messageId: 'reply',
        context: 'message',
        model: 'parent',
        tokenType: 'prompt',
        rawAmount: -1000,
        tokenValue: -2000,
      },
      {
        messageId: 'reply',
        context: 'message',
        model: 'parent',
        tokenType: 'completion',
        rawAmount: -50,
        tokenValue: -500,
      },
      {
        messageId: 'reply',
        context: 'subagent',
        model: 'child',
        tokenType: 'prompt',
        rawAmount: -400,
        tokenValue: -800,
      },
    ]);

    expect(cost.approximate).toBe(true);
    expect(cost.usd).toBeCloseTo(3300 / 1e6);
    expect(cost.parts).toEqual([
      {
        context: 'message',
        model: 'parent',
        inputTokens: 1000,
        outputTokens: 50,
        usd: 2500 / 1e6,
        exact: false,
      },
      {
        context: 'subagent',
        model: 'child',
        inputTokens: 400,
        outputTokens: 0,
        usd: 800 / 1e6,
        exact: false,
      },
    ]);
  });
});
