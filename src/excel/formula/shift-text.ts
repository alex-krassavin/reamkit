// §18.3.1.40 — a formula many cells share is written once, for the first of them,
// and in the others each reference without a `$` moves by the way from there. This
// spells the formula one of the others has.

import type { Token } from '@/excel/formula/lexer';

import { isCellReference, shiftedReference } from '@/excel/formula/parser';
import { tokenize } from '@/excel/formula/lexer';

/**
 * A shared formula as it reads in another of its cells.
 *
 * @param formula The formula of the cell it is written for, without the `=`.
 * @param rows    How many rows below that cell the other one is.
 * @param columns How many columns to its right.
 * @returns The formula of the other cell, or undefined where the text cannot be read.
 */
export function shiftedFormula(formula: string, rows: number, columns: number): string | undefined {
  let tokens: ReadonlyArray<Token>;
  try {
    tokens = tokenize(formula);
  } catch {
    return undefined;
  }
  let out = '';
  let from = 0;
  tokens.forEach((token, i) => {
    if (!isReference(tokens, i)) return;
    const moved = shiftedReference(token.text, rows, columns);
    if (moved === undefined) return;
    out += formula.slice(from, token.start) + moved;
    from = token.start + token.text.length;
  });
  return out + formula.slice(from);
}

// A cell, or one end of a run of whole columns or rows (`A:C`, `1:3`). `LOG10(…)`
// is a function though it looks like a cell, and `Q1!A1` names a sheet.
function isReference(tokens: ReadonlyArray<Token>, i: number): boolean {
  const { kind, text } = tokens[i]!;
  if (kind !== 'word' && kind !== 'num') return false;
  const next = tokens[i + 1];
  const after = next?.kind === 'op' ? next.text : undefined;
  if (after === '(' || after === '!') return false;
  if (isCellReference(text)) return true;
  if (after === ':') return true;
  const before = tokens[i - 1];
  return before?.kind === 'op' && before.text === ':';
}
