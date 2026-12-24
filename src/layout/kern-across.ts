// The pairs of a kerned text that stand across its tokens: a letter and the blank beside it,
// or the last letter of a run and the first of the next.

import type { TextToken, Token } from '@/layout/page-doc';
import { namedFamily } from '@/layout/letter-rules';

/** Whose rule tells which tokens go on in one another. */
export type PairsBy = 'word' | 'libreoffice';

/** Whether a token is letters or blanks as its run writes them, and stands where they end. */
const isWritten = (tok: Token): tok is TextToken =>
  tok.kind === 'text' &&
  tok.text !== '' &&
  tok.bidiLevel % 2 === 0 &&
  tok.tab !== true &&
  tok.pageBreak !== true &&
  tok.gap !== true &&
  tok.listMarkerSpace !== true &&
  tok.fill === undefined &&
  tok.formCheckBox === undefined;

/**
 * Whether the pair of two letters on either side of a border is kerned. In Word (our probe
 * kern1) the border of a run is none where face, size and kerning go on: in AV with a red or
 * an underlined V the two are as near as in one run, and they stand as if unkerned where the V
 * is bold, smaller or not kerned itself. LibreOffice looks at the first of the two alone, and
 * sets it by its own face and size.
 */
function goesOn(a: TextToken, b: TextToken, by: PairsBy): boolean {
  if (a.font.kernsAcross !== true || a.listMarker !== b.listMarker) return false;
  if (namedFamily(a) !== namedFamily(b)) return false;
  if (by === 'libreoffice') return true;
  return (
    a.font === b.font &&
    a.fontSizePt === b.fontSizePt &&
    (a.resolvedRun.widthScale ?? 1) === (b.resolvedRun.widthScale ?? 1)
  );
}

/**
 * Give each token the pair its last letter makes with the first of the next (`gapAfterPt`), in
 * a kerned run of a Word document. At the end of a line there is none.
 *
 * @param tokens The paragraph's tokens, in the order they are read.
 * @param by     Whose rule it is.
 * @param widen  Gives a token this much space after it.
 * @returns The tokens; the same ones where no pair stands across two of them.
 */
export function withPairsAcross(
  tokens: ReadonlyArray<Token>,
  by: PairsBy,
  widen: (tok: TextToken, gapPt: number) => TextToken,
): ReadonlyArray<Token> {
  if (!tokens.some((t) => t.kind === 'text' && t.font.kernsAcross === true)) return tokens;
  return tokens.map((a, i) => {
    const b = tokens[i + 1];
    if (!b || !isWritten(a) || !isWritten(b) || !goesOn(a, b, by)) return a;
    const width = (text: string): number => a.font.measure.textWidthPt(text, a.fontSizePt);
    const [first, second] = [[...a.text].at(-1)!, [...b.text][0]!];
    const pairPt = width(first + second) - width(first) - width(second);
    const scale = (a.synthetic?.widthScale ?? 1) * (a.resolvedRun.widthScale ?? 1);
    return Math.abs(pairPt) < 1e-6 ? a : widen(a, pairPt * scale);
  });
}
