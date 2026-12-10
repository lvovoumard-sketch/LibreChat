import {
  DECISION_MODIFY_PREFIX,
  DECISION_REJECT_TEXT,
  DECISION_VALIDATE_TEXT,
  matchDecisionOutcome,
  parseDecisionMarker,
  stripDecisionMarkers,
} from './decision';

describe('parseDecisionMarker', () => {
  it('detects a plain [[decision]] line and strips it', () => {
    const result = parseDecisionMarker('Proposition A\n\n[[decision]]\n');
    expect(result.hasDecision).toBe(true);
    expect(result.label).toBeUndefined();
    expect(result.cleanText).toBe('Proposition A');
  });

  it('captures an optional label', () => {
    const result = parseDecisionMarker('Texte\n[[decision:Déployer en prod]]');
    expect(result.hasDecision).toBe(true);
    expect(result.label).toBe('Déployer en prod');
    expect(result.cleanText).toBe('Texte');
  });

  it('leaves text without a marker unchanged', () => {
    const result = parseDecisionMarker('Aucun marqueur ici');
    expect(result.hasDecision).toBe(false);
    expect(result.cleanText).toBe('Aucun marqueur ici');
  });

  it('does not treat inline [[decision]] as a marker', () => {
    const result = parseDecisionMarker('Voir [[decision]] dans le texte.');
    expect(result.hasDecision).toBe(false);
    expect(result.cleanText).toBe('Voir [[decision]] dans le texte.');
  });

  it('hides a partial streaming marker at the end', () => {
    const result = parseDecisionMarker('Suite\n[[deci', { streaming: true });
    expect(result.cleanText).toBe('Suite');
  });

  it('hides a partial labeled streaming marker', () => {
    const result = parseDecisionMarker('Suite\n[[decision:Val', { streaming: true });
    expect(result.cleanText).toBe('Suite');
  });

  it('does not strip partial markers when not streaming', () => {
    const result = parseDecisionMarker('Suite\n[[deci');
    expect(result.cleanText).toContain('[[deci');
  });
});

describe('stripDecisionMarkers', () => {
  it('removes markers for copy/export/title', () => {
    expect(stripDecisionMarkers('Hello\n[[decision:X]]')).toBe('Hello');
    expect(stripDecisionMarkers('A\n[[decision]]\nB')).toBe('A\n\nB');
  });
});

describe('matchDecisionOutcome', () => {
  it('recognizes validate / reject / modify replies', () => {
    expect(matchDecisionOutcome(DECISION_VALIDATE_TEXT)).toBe('validated');
    expect(matchDecisionOutcome(DECISION_REJECT_TEXT)).toBe('rejected');
    expect(matchDecisionOutcome(`${DECISION_MODIFY_PREFIX} change the date`)).toBe('modified');
    expect(matchDecisionOutcome('autre chose')).toBeNull();
  });
});
