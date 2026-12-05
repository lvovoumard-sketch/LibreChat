import { formatTurnCost } from './cost';

describe('formatTurnCost', () => {
  it('uses two decimals and a trailing dollar sign', () => {
    expect(formatTurnCost(0.02, { locale: 'en' })).toBe('0.02 $');
    expect(formatTurnCost(0.02, { approximate: true, locale: 'fr' })).toBe('≈ 0,02 $');
  });

  it('uses three decimals under 0.01', () => {
    expect(formatTurnCost(0.0042, { locale: 'en' })).toBe('0.004 $');
    expect(formatTurnCost(0.0042, { approximate: true, locale: 'fr' })).toBe('≈ 0,004 $');
  });

  it('collapses amounts under 0.001', () => {
    expect(formatTurnCost(0.0004, { locale: 'en' })).toBe('< 0.001 $');
    expect(formatTurnCost(0.0004, { approximate: true, locale: 'fr' })).toBe('≈ < 0,001 $');
  });

  it('converts USD to EUR with the configured rate', () => {
    expect(formatTurnCost(1, { currency: 'EUR', rate: 0.92, locale: 'en' })).toBe('0.92 €');
    expect(formatTurnCost(0.02, { currency: 'EUR', rate: 0.92, locale: 'fr' })).toBe('0,02 €');
  });
});
