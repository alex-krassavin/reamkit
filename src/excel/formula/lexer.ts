// Formula lexer (E-SHEET W9) — turns a formula string into a flat token stream
// for the Pratt parser. Recognises numbers, quoted strings, error literals
// (#REF! …), "words" (cell references, function names, defined names, TRUE/
// FALSE — classified later by the parser), and the operator/punctuation set.
// Whitespace separates tokens but is otherwise dropped (the space intersection
// operator is not supported — irrelevant for conditional-format expressions).

/** The lexical categories the {@link tokenize} pass emits. */
export type TokenKind =
  | 'num'
  | 'str'
  | 'err'
  | 'word' // a cell ref, function name, defined name, or TRUE/FALSE — parser decides
  | 'sheetq' // a 'quoted sheet name' (only valid immediately before a `!` qualifier)
  | 'sref' // a structured reference, `Table[...]` or a bare `[...]`, brackets and all
  | 'op' // + - * / ^ & = <> < > <= >= % : ! ( ) ,
  | 'eof';

/** One token: its {@link TokenKind} and the matched source text. */
export interface Token {
  readonly kind: TokenKind;
  readonly text: string;
  /** Where in the source it begins. */
  readonly start: number;
}

// Conditional-format formulas are short; cap the source so a crafted workbook
// cannot make us tokenize an enormous string. Anything longer simply fails to
// parse and the rule becomes a no-op (never a hang, never a misrender).
const MAX_SOURCE = 8192;

const KNOWN_ERRORS: ReadonlySet<string> = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
]);

/** Thrown when the source cannot be tokenized (bad character, over-long input). */
export class LexError extends Error {}

function isDigit(ch: string): boolean {
  return ch >= '0' && ch <= '9';
}

// A name or a sheet may be in any language (`Лист1!A1`, `税率`); a letter outside
// the first plane comes as two halves, each a part of the word.
const LETTER = /[\p{L}\p{Cs}]/u;
const LETTER_PART = /[\p{M}\p{N}]/u;

function isWordStart(ch: string): boolean {
  if (ch < '\x80') {
    return (
      (ch >= 'A' && ch <= 'Z') ||
      (ch >= 'a' && ch <= 'z') ||
      ch === '_' ||
      ch === '$' ||
      ch === '\\'
    );
  }
  return LETTER.test(ch);
}

function isWordPart(ch: string): boolean {
  if (isWordStart(ch) || isDigit(ch) || ch === '.' || ch === '?') return true;
  return ch >= '\x80' && LETTER_PART.test(ch);
}

/**
 * Where the bracket group that opens at `start` closes: past its matching `]`,
 * nested groups included. A `'` escapes the character after it — a column
 * named `Q[1]` is written `[Q'[1']]`.
 *
 * @param src   The formula source.
 * @param start The index of the opening `[`.
 * @returns The index just past the closing `]`.
 * @throws LexError when the group never closes.
 */
function bracketsEnd(src: string, start: number): number {
  let depth = 0;
  for (let j = start; j < src.length; j++) {
    const c = src[j];
    if (c === "'") {
      j++;
      continue;
    }
    if (c === '[') depth++;
    else if (c === ']' && --depth === 0) return j + 1;
  }
  throw new LexError('unclosed [');
}

/**
 * Tokenize a formula string into a flat token stream terminated by an `eof`
 * token. Whitespace separates tokens but is otherwise dropped.
 *
 * @param src The formula source.
 * @returns The token list, ending with an `eof` token.
 * @throws LexError when `src` exceeds the source cap or holds an unexpected
 *   character / bad error literal.
 */
export function tokenize(src: string): Array<Token> {
  if (src.length > MAX_SOURCE) throw new LexError('formula too long');
  const out: Array<Token> = [];
  let i = 0;
  const n = src.length;
  while (i < n) {
    const ch = src[i]!;
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
      i++;
      continue;
    }
    // A 'single-quoted sheet name' — '' is an escaped quote. Only meaningful right
    // before a `!` (Sheet2!A1 / 'My Sheet'!A1); the parser enforces that.
    if (ch === "'") {
      let s = '';
      const start = i;
      i++;
      while (i < n) {
        if (src[i] === "'") {
          if (src[i + 1] === "'") {
            s += "'";
            i += 2;
            continue;
          }
          i++;
          break;
        }
        s += src[i];
        i++;
      }
      out.push({ kind: 'sheetq', text: s, start });
      continue;
    }
    // Quoted string — "" is an escaped quote inside the literal.
    if (ch === '"') {
      let s = '';
      const start = i;
      i++;
      while (i < n) {
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            s += '"';
            i += 2;
            continue;
          }
          i++;
          break;
        }
        s += src[i];
        i++;
      }
      out.push({ kind: 'str', text: s, start });
      continue;
    }
    // Error literal — read the maximal run of error characters after '#'.
    if (ch === '#') {
      let j = i + 1;
      while (j < n && /[A-Za-z0-9/!?]/.test(src[j]!)) j++;
      const lit = src.slice(i, j).toUpperCase();
      if (!KNOWN_ERRORS.has(lit)) throw new LexError(`bad error literal ${lit}`);
      out.push({ kind: 'err', text: lit, start: i });
      i = j;
      continue;
    }
    // Number — digits with an optional fraction and exponent (or a leading dot).
    if (isDigit(ch) || (ch === '.' && i + 1 < n && isDigit(src[i + 1]!))) {
      let j = i;
      while (j < n && isDigit(src[j]!)) j++;
      if (src[j] === '.') {
        j++;
        while (j < n && isDigit(src[j]!)) j++;
      }
      if (src[j] === 'e' || src[j] === 'E') {
        let k = j + 1;
        if (src[k] === '+' || src[k] === '-') k++;
        if (k < n && isDigit(src[k]!)) {
          k++;
          while (k < n && isDigit(src[k]!)) k++;
          j = k;
        }
      }
      out.push({ kind: 'num', text: src.slice(i, j), start: i });
      i = j;
      continue;
    }
    // Word — cell ref / function name / defined name / TRUE / FALSE. A word
    // that runs straight into `[` is a table's name, and the brackets after it
    // its structured reference (§18.17.6.4 `tblIncome[Amount]`).
    if (isWordStart(ch)) {
      let j = i + 1;
      while (j < n && isWordPart(src[j]!)) j++;
      if (src[j] === '[') {
        const end = bracketsEnd(src, j);
        out.push({ kind: 'sref', text: src.slice(i, end), start: i });
        i = end;
        continue;
      }
      out.push({ kind: 'word', text: src.slice(i, j), start: i });
      i = j;
      continue;
    }
    // …and brackets with no table before them name the table the cell is in
    // (`[@Amount]`).
    if (ch === '[') {
      const end = bracketsEnd(src, i);
      // …but `[1]Sheet1!A1` is a cell of another workbook, and `[1]!Rate` a name
      // of its own.
      let j = end;
      while (j < n && isWordPart(src[j]!)) j++;
      if (src[j] === '!') {
        out.push({ kind: 'sheetq', text: src.slice(i, j), start: i });
        i = j;
        continue;
      }
      out.push({ kind: 'sref', text: src.slice(i, end), start: i });
      i = end;
      continue;
    }
    // Two-character comparison operators.
    if (ch === '<' && src[i + 1] === '=') {
      out.push({ kind: 'op', text: '<=', start: i });
      i += 2;
      continue;
    }
    if (ch === '>' && src[i + 1] === '=') {
      out.push({ kind: 'op', text: '>=', start: i });
      i += 2;
      continue;
    }
    if (ch === '<' && src[i + 1] === '>') {
      out.push({ kind: 'op', text: '<>', start: i });
      i += 2;
      continue;
    }
    // Single-character operators / punctuation (`!` separates a sheet qualifier;
    // `{ } ;` delimit an inline array constant).
    if ('+-*/^&=<>%:(),!{};'.includes(ch)) {
      out.push({ kind: 'op', text: ch, start: i });
      i++;
      continue;
    }
    throw new LexError(`unexpected character ${JSON.stringify(ch)}`);
  }
  out.push({ kind: 'eof', text: '', start: n });
  return out;
}
