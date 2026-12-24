// The lines under and through letters: which stretch of a line of text each runs
// along, where it stands and how deep it is. One owner for the page writers that
// draw them, the PDF emitter and the SVG writer.

import type { Line, TextToken, Token } from '@/layout/page-doc';
import type { UnderlineStyle } from '@/core/document-model';
import {
  isHeavyUnderline,
  isWavyUnderline,
  ruleAlphas,
  wordPlainUnderline,
} from '@/core/underline-pattern';
import { faceRules } from '@/core/fonts/face-rules';
import { fontSlotOf } from '@/core/fonts/scripts';

/** One line: its top edge, down from the baseline of the line of text, and its depth. */
export interface LetterRule {
  readonly topPt: number;
  readonly depthPt: number;
  /** Of a broken line: how long its pieces are and the gaps between them, in turn. */
  readonly dash?: ReadonlyArray<number>;
  /** Of a wavy one: how far it goes down, and how far along in that. */
  readonly wave?: { readonly downPt: number; readonly alongPt: number };
}

/** A stretch of a line whose letters have the same lines. */
export interface RuledStretch {
  /** Its letters, or the first word of them. */
  readonly tok: TextToken;
  readonly x: number;
  readonly widthPt: number;
  /** Where the underlining it goes on with began: Word starts each run's pattern anew. */
  readonly from: number;
}

/** A text token with a line under it or through it. */
export const isRuled = (tok: Token): tok is TextToken =>
  tok.kind === 'text' && (tok.resolvedRun.underline !== 'none' || tok.resolvedRun.strike);

/**
 * The stretches of a line with lines under them or through them. Words that look alike
 * are one stretch in a drawing: a line round their underline goes round the whole of it.
 *
 * @param line     The line of text.
 * @param tokens   Its tokens as they stand on the page, from the left.
 * @param advance  How far each goes.
 * @param originX  Where the first stands.
 */
export function ruledStretches(
  line: Line,
  tokens: Iterable<Token>,
  advance: (tok: Token) => number,
  originX: number,
): Array<RuledStretch> {
  const out: Array<RuledStretch> = [];
  let x = originX;
  let from = originX;
  let style = 'none';
  let look: string | undefined;
  for (const tok of tokens) {
    const widthPt = advance(tok);
    const ruled = isRuled(tok);
    const underline = ruled ? tok.resolvedRun.underline : 'none';
    if (underline !== style) [from, style] = [x, underline];
    const own = ruled && line.ruledAsDrawing === true ? lookOf(tok) : undefined;
    const last = out.at(-1);
    if (last && own !== undefined && own === look) {
      out[out.length - 1] = { ...last, widthPt: last.widthPt + widthPt };
    } else if (ruled) {
      out.push({ tok, x, widthPt, from });
    }
    look = own;
    x += widthPt;
  }
  return out;
}

/** All of a token that its lines go by, but for its face, whose measures they take. */
function lookOf({ resolvedRun: run, fontSizePt, risePt, font }: TextToken): string {
  const { underline, underlineColorHex, strike, doubleStrike, colorHex } = run;
  const { textAlpha, textOutline, textGradient } = run;
  const lines = [underline, underlineColorHex, strike, doubleStrike, fontSizePt, risePt];
  return JSON.stringify([font.resourceName, lines, colorHex, textAlpha, textOutline, textGradient]);
}

/**
 * The family a text names for the letters of a token, which may be drawn in another: the
 * one of the slot they are in.
 */
export function namedFamily(tok: TextToken): string | undefined {
  const { fontFamily, rtl, complexScript } = tok.resolvedRun;
  const first = tok.text.trimStart().codePointAt(0) ?? 0;
  const slot = fontSlotOf(first, rtl || complexScript === true, tok.listMarker === true);
  return fontFamily[slot] ?? fontFamily.ascii;
}

/**
 * The lines under and through letters: none where the letters have none, nor where they
 * are not there themselves, unless they have a line round them in a drawing.
 *
 * Excel for Mac's prints of our probes have them in a shape where the face says, within
 * the whole points it rounds to (dml1: Arial at 16 to 32 pt, plain, raised and lowered;
 * x8y: Calibri at 20 pt and bold at 28): the line under the words begins `post`
 * underlinePosition below the baseline and is underlineThickness deep, the one through
 * them begins OS/2 yStrikeoutPosition above it and is yStrikeoutSize deep. Both go up and
 * down with raised and lowered letters, by the size those have. Two lines under them are
 * half as deep each, one over the place of a single one and one at it; two through them
 * have the whole depth.
 *
 * @param line Whose lines they are: a Word document's, a drawing's or a cell's.
 * @param tok  The letters.
 */
export function letterRules(
  line: Pick<Line, 'wordUnderlines' | 'ruledAsDrawing'>,
  tok: TextToken,
): { readonly under: ReadonlyArray<LetterRule>; readonly through: ReadonlyArray<LetterRule> } {
  const { resolvedRun: run, fontSizePt: size, risePt = 0, font } = tok;
  const { underline: style } = run;
  const seen = ruleAlphas(run);
  const outlined = line.ruledAsDrawing === true && run.textOutline !== undefined;
  // §17.18.99 `words` rules the words and leaves the spaces bare (u1).
  const under =
    style !== 'none' && (seen.under > 0 || outlined) && !(style === 'words' && tok.isSpace);
  const through = run.strike && (seen.through > 0 || outlined);
  const flat = flatRuleDepth(size);
  const strike = { topPt: -size * 0.26 - flat, depthPt: flat };
  const struck = ({ topPt, depthPt }: LetterRule): Array<LetterRule> =>
    (run.doubleStrike === true ? [-depthPt, depthPt] : [0]).map((by) => ({
      topPt: topPt - risePt + by,
      depthPt,
    }));
  if (line.ruledAsDrawing === true) {
    const { underline, strikeout, unitsPerEm } = font.parsed;
    const family = namedFamily(tok);
    const named = family === undefined ? undefined : faceRules(family, run.bold, run.italic);
    const drawn = (own: typeof underline): LetterRule | undefined =>
      own && {
        topPt: (-own.position * size) / unitsPerEm,
        depthPt: (own.thickness * size) / unitsPerEm,
      };
    const placed = (own: NonNullable<typeof named>['through']): LetterRule | undefined =>
      own && { topPt: -own.over * size, depthPt: own.depth * size };
    const plain = placed(named?.under) ?? drawn(underline) ?? { topPt: size * 0.12, depthPt: flat };
    return {
      under: under ? drawnUnder(style, plain.topPt - risePt, plain.depthPt) : [],
      through: through ? struck(placed(named?.through) ?? drawn(strikeout) ?? strike) : [],
    };
  }
  if (line.wordUnderlines !== true && isWavyUnderline(style)) {
    return {
      under: under ? drawnUnder(style, size * 0.12, flat) : [],
      through: through ? struck(strike) : [],
    };
  }
  const { accountsUnderlinePt: deep } = run;
  if (deep !== undefined && under) {
    const topPt = accountsUnderlineTop(font.parsed, size);
    return {
      under: (style === 'double' ? [0, 2] : [0]).map((by) => ({
        topPt: topPt + by * deep,
        depthPt: deep,
      })),
      through: through ? struck(strike) : [],
    };
  }
  // Word sets a plain rule where the face's post table says.
  const plain =
    line.wordUnderlines === true ? wordPlainUnderline(style, font.parsed, size) : undefined;
  const depthPt = plain?.depthPt ?? (isHeavyUnderline(style) ? flat * 2 : flat);
  const first = { topPt: plain?.dropPt ?? size * 0.12, depthPt };
  return {
    // The second rule of a `double`, a rule's width below the first.
    under: !under
      ? []
      : style === 'double'
        ? [first, { topPt: first.topPt + depthPt * 2, depthPt }]
        : [first],
    through: through ? struck(strike) : [],
  };
}

/**
 * How far under the baseline the lines of a worksheet's accounts begin: where the letters
 * that go down end. Excel for Mac has them at 2 pt under Arial and Times at 10 and 11 pt,
 * 3 under Courier New at 11 and 4 under Arial at 20 (our probe s15): the descent, in the
 * whole points it prints in.
 */
const accountsUnderlineTop = (
  { descender, unitsPerEm }: TextToken['font']['parsed'],
  sizePt: number,
): number => (-descender * sizePt) / unitsPerEm;

/** The pieces and the gaps of a broken line in a drawing, in depths of a plain one. */
const DASHES: Partial<Record<UnderlineStyle, ReadonlyArray<number>>> = {
  dotted: [1, 1],
  dash: [3, 2],
  dashLong: [7, 4],
  dotDash: [3, 2, 1, 2],
  dotDotDash: [3, 2, 1, 2, 1, 2],
  dottedHeavy: [1, 1],
  dashHeavy: [3, 2],
  dashLongHeavy: [7, 4],
  dashDotHeavy: [3, 2, 1, 2],
  dashDotDotHeavy: [3, 2, 1, 2, 1, 2],
};

/**
 * The lines of a style in a drawing where a plain one is at `top` and `deep`. In Excel's
 * print of our probe x8y a heavy one is half as deep again and begins a plain line's depth
 * higher; a broken one has its pieces and gaps in the depths of a plain one, whether it is
 * heavy or not; a wavy one is a zigzag, half as deep as a plain one, the heavy as deep.
 */
function drawnUnder(style: UnderlineStyle, top: number, deep: number): Array<LetterRule> {
  const half = deep / 2;
  const wave = (topPt: number, depthPt: number, by: number): LetterRule => ({
    topPt,
    depthPt,
    wave: { downPt: by, alongPt: by },
  });
  switch (style) {
    case 'double':
      return [
        { topPt: top - deep, depthPt: half },
        { topPt: top + half / 2, depthPt: half },
      ];
    case 'wave':
      return [wave(top - half, half, deep * 1.5)];
    case 'wavyHeavy':
      return [wave(top - half, deep, deep)];
    case 'wavyDouble':
      return [wave(top - deep, half, half), wave(top, half, half)];
    default: {
      const dash = DASHES[style]?.map((n) => n * deep);
      const placed = isHeavyUnderline(style)
        ? { topPt: top - deep, depthPt: deep * 1.5 }
        : { topPt: top, depthPt: deep };
      return [{ ...placed, ...(dash && { dash }) }];
    }
  }
}

/**
 * The outlines of a line of a drawing along a stretch of letters: one box, one for each
 * piece of a broken line, or a zigzag.
 *
 * @param rule    The line.
 * @param x       Where the stretch begins.
 * @param widthPt How far it goes.
 * @returns Each outline's corners in turn, across and down from the baseline.
 */
export function ruleOutlines(
  { topPt, depthPt, dash, wave }: LetterRule,
  x: number,
  widthPt: number,
): Array<Array<readonly [number, number]>> {
  const box = (from: number, to: number): Array<readonly [number, number]> => [
    [x + from, topPt],
    [x + to, topPt],
    [x + to, topPt + depthPt],
    [x + from, topPt + depthPt],
  ];
  if (wave) {
    const edge: Array<readonly [number, number]> = [];
    const turns = Math.ceil(widthPt / wave.alongPt);
    for (let k = 0; k <= turns; k++) {
      const along = Math.min(k * wave.alongPt, widthPt);
      const last = (along - (k - 1) * wave.alongPt) / wave.alongPt;
      const down = k === 0 ? 0 : k % 2 === 1 ? last : 1 - last;
      edge.push([x + along, topPt + down * wave.downPt]);
    }
    const under = edge.map(([at, y]): readonly [number, number] => [at, y + depthPt]);
    return [[...edge, ...under.reverse()]];
  }
  const period = dash?.reduce((sum, n) => sum + n, 0) ?? 0;
  if (!dash || period <= 0) return [box(0, widthPt)];
  const out: Array<Array<readonly [number, number]>> = [];
  for (let at = 0, k = 0; at < widthPt; at += dash[k % dash.length]!, k++) {
    if (k % 2 === 0) out.push(box(at, Math.min(at + dash[k % dash.length]!, widthPt)));
  }
  return out;
}

/** How deep a line is by the size of the letters alone. */
export const flatRuleDepth = (sizePt: number): number => Math.max(0.4, sizePt * 0.06);
