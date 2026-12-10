/**
 * Agent decision markers: a lone line `[[decision]]` or `[[decision:Label]]`
 * in the final assistant text drives Valider / Refuser / Modifier buttons.
 */

export const DECISION_VALIDATE_TEXT = '✅ Je valide.';
export const DECISION_REJECT_TEXT = "❌ Je refuse, n'exécute rien.";
export const DECISION_MODIFY_PREFIX = '✏️ Modifie la proposition :';

/** Complete marker on its own line (optional label after a colon). */
const DECISION_LINE_RE = /^[ \t]*\[\[decision(?::([^\]]*?))?\]\][ \t]*$/gim;

/**
 * Trailing incomplete marker while streaming (`[[deci`, `[[decision:Va`, …).
 * Only matches at the end of the string so real content is never eaten.
 */
const DECISION_PARTIAL_TAIL_RE = /(?:\r?\n|^)[ \t]*\[\[deci(?:sion(?::[^\]]*)?)?\]?[^\n]*$/i;

export type DecisionParseResult = {
  /** Text with complete (and optionally partial) markers removed. */
  cleanText: string;
  hasDecision: boolean;
  /** Optional label from `[[decision:Label]]`. */
  label?: string;
};

export type DecisionOutcome = 'validated' | 'rejected' | 'modified';

function normalizeNewlines(text: string): string {
  return text.replace(/\r\n/g, '\n');
}

/**
 * Detects and strips `[[decision]]` / `[[decision:Label]]` lines.
 * When `streaming` is true, also strips an unfinished trailing `[[deci…` fragment.
 */
export function parseDecisionMarker(
  text: string | null | undefined,
  options?: { streaming?: boolean },
): DecisionParseResult {
  if (text == null || text.length === 0) {
    return { cleanText: text ?? '', hasDecision: false };
  }

  let working = normalizeNewlines(text);
  let hasDecision = false;
  let label: string | undefined;

  working = working.replace(DECISION_LINE_RE, (_match, captured: string | undefined) => {
    hasDecision = true;
    const trimmed = typeof captured === 'string' ? captured.trim() : '';
    if (trimmed && !label) {
      label = trimmed;
    }
    return '';
  });

  if (options?.streaming) {
    const stripped = working.replace(DECISION_PARTIAL_TAIL_RE, (match) => {
      /* Keep a leading newline's preceding content; drop only the partial line. */
      return match.startsWith('\n') || match.startsWith('\r') ? '' : '';
    });
    if (stripped !== working) {
      working = stripped;
    }
  }

  /* Collapse leftover blank lines from removed marker lines. */
  working = working.replace(/\n{3,}/g, '\n\n').replace(/^\n+|\n+$/g, '');

  return {
    cleanText: working,
    hasDecision,
    ...(label ? { label } : {}),
  };
}

/** Removes decision markers for copy, export, and titles. */
export function stripDecisionMarkers(text: string | null | undefined): string {
  return parseDecisionMarker(text).cleanText;
}

/** Maps a user reply to a decision outcome when it matches a canned action. */
export function matchDecisionOutcome(userText: string | null | undefined): DecisionOutcome | null {
  if (userText == null) {
    return null;
  }
  const trimmed = userText.trim();
  if (!trimmed) {
    return null;
  }
  if (trimmed === DECISION_VALIDATE_TEXT) {
    return 'validated';
  }
  if (trimmed === DECISION_REJECT_TEXT) {
    return 'rejected';
  }
  if (trimmed.startsWith(DECISION_MODIFY_PREFIX)) {
    return 'modified';
  }
  return null;
}
