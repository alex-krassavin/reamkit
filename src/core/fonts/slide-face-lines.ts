import { WORD_LINE_METRICS, wordFaceCutLine, wordFaceLine } from './word-face-lines';

/**
 * The cell Windows gives a face, `OS/2`'s `usWinAscent` and `usWinDescent` in
 * 2048ths of the size, where it is not the line `word-face-lines.ts` has for it:
 * there a face stands on its `hhea` line, or on its typo one.
 */
const CELLS: ReadonlyMap<string, readonly [number, number]> = (() => {
  const clear = [1950, 550] as const;
  const aptos = [2068, 563] as const;
  const lucida = [1900, 432] as const;
  const mingliu = [1640, 408] as const;
  const gothic = [1760, 288] as const;
  return new Map<string, readonly [number, number]>([
    ['candara', clear],
    ['constantia', clear],
    ['corbel', clear],
    ['consolas', [1884, 514]],
    ['aptos', aptos],
    ['aptos narrow', aptos],
    ['aptos light', aptos],
    ['aptos semibold', aptos],
    ['aptos extrabold', aptos],
    ['aptos black', aptos],
    ['book antiqua', [1967, 578]],
    ['century gothic', [1989, 451]],
    ['bookman old style', [1831, 473]],
    ['lucida sans', lucida],
    ['lucida bright', lucida],
    ['britannic bold', [1835, 434]],
    ['baskerville old face', [1805, 531]],
    ['footlight mt light', [1702, 460]],
    ['stencil', [1860, 567]],
    ['gabriola', [2440, 1330]],
    ['cordia new', [1839, 1000]],
    ['mistral', [1848, 647]],
    ['onyx', [1908, 442]],
    ['braggadocio', [2021, 455]],
    ['yu gothic', [2017, 619]],
    ['microsoft yahei', [2167, 536]],
    ['malgun gothic', [2229, 495]],
    ['mingliu-extb', mingliu],
    ['pmingliu-extb', mingliu],
    ['ms gothic', gothic],
    ['ms pgothic', gothic],
    ['ms mincho', gothic],
    ['ms pmincho', gothic],
    ['simsun', gothic],
    ['nsimsun', gothic],
  ]);
})();

/** How high PowerPoint makes a line, in sizes of its words, whatever their face. */
export const SLIDE_LINE = 1.2;

/** The face of a piece of a slide's text, or of a chart's on one. */
export interface SlideFace {
  /** The family the text names, in any case. */
  readonly family?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** What the face that draws it has over and under the baseline, for a family not known here. */
  readonly drawn?: { readonly ascent: number; readonly descent: number };
}

/**
 * How far under the top of its line PowerPoint has the baseline of a slide's words. A line
 * is {@link SLIDE_LINE} times their size high in every face, and is parted over and under
 * the baseline as the face's Windows cell is: Calibri's baseline is 0.936 of the size under
 * the top, Arial's 0.972, Times New Roman's 0.966. One whose paragraph spaces it is as high
 * as that says, and parted as {@link spacedDescent} has it.
 *
 * @param face     The face of the words. One that says nothing has five sixths over the
 *                 baseline.
 * @param sizePt   Their size.
 * @param heightPt The height of the line, where its paragraph states a spacing.
 * @param inPoints Whether that is stated in points (`a:spcPts`), not in percent.
 * @returns Points from the line's top to its baseline.
 */
export function slideBaseline(
  face: SlideFace,
  sizePt: number,
  heightPt?: number,
  inPoints = false,
): number {
  const single = sizePt * SLIDE_LINE;
  const over = single * slideLineShare(face);
  if (heightPt === undefined) return over;
  return heightPt - spacedDescent(single - over, single, heightPt, inPoints);
}

/**
 * How much of a spaced line of a slide is under its baseline: a quarter, whatever the face,
 * where the spacing is in points or over 100%, in the first line of a text too. Under 100%
 * what is cut is cut over the words, until a quarter is left under the baseline.
 *
 * @param descentPt What the line has under its baseline when not spaced.
 * @param singlePt  How high it is then.
 * @param heightPt  How high it is.
 * @param inPoints  Whether its paragraph states that in points.
 */
export function spacedDescent(
  descentPt: number,
  singlePt: number,
  heightPt: number,
  inPoints = false,
): number {
  const quarter = heightPt / 4;
  if (inPoints) return quarter;
  if (Math.abs(heightPt - singlePt) < 1e-6) return descentPt;
  return heightPt < singlePt ? Math.min(descentPt, quarter) : Math.max(descentPt, quarter);
}

/** How much of a slide's line is over its baseline (see {@link slideBaseline}). */
function slideLineShare({ family, bold = false, italic = false, drawn }: SlideFace): number {
  const name = family?.trim().toLowerCase() ?? '';
  const line =
    wordFaceCutLine(name, bold, italic) ?? WORD_LINE_METRICS.get(name) ?? wordFaceLine(name);
  const [over, under] = CELLS.get(name) ??
    (line ? [line[0], line[2]] : undefined) ?? [drawn?.ascent ?? 0, drawn?.descent ?? 0];
  return over > 0 ? over / (over + under) : 5 / 6;
}
