import { wordLineParts } from './word-face-lines';

/** Letters above the line's own, or below. */
export type LetterScript = 'superscript' | 'subscript';

/**
 * How large raised and lowered letters are and how far they stand off the line: the
 * size and the offset of the raised ones, then those of the lowered, in 2048ths of the
 * run's size.
 */
export type ScriptMetrics = readonly [number, number, number, number];

/** The size small letters are drawn at, and how far their baseline moves up (negative: down). */
export interface ScriptPlace {
  readonly sizePt: number;
  readonly risePt: number;
}

/**
 * A super/subscript at about two thirds of the base size, raised a third of it
 * or dropped a sixth, as Excel draws one, and Ream outside Word's line model.
 * A slide's or a shape's text states its own distance (`Run.scriptRise`); that
 * PowerPoint draws it at the same two thirds is assumed.
 * The base line height does not change: a superscript inside a line of body
 * text must not open the leading. Word's own sizes and offsets are its faces'
 * (see {@link wordScriptPlace}).
 */
const SCRIPT_SCALE = 0.66;
const SCRIPT_OFFSET: Readonly<Record<LetterScript, number>> = {
  superscript: 1 / 3,
  subscript: -1 / 6,
};

/**
 * A super- or subscript outside Word's line model (see {@link SCRIPT_SCALE}).
 *
 * @param align  Which of the two.
 * @param sizePt The run's own size.
 * @param rise   How far off the line it stands, as a share of the size, where the run
 *   states it (`Run.scriptRise`).
 */
export function flatScriptPlace(
  align: LetterScript,
  sizePt: number,
  rise: number = SCRIPT_OFFSET[align],
): ScriptPlace {
  return { sizePt: sizePt * SCRIPT_SCALE, risePt: sizePt * rise };
}

const ARIAL: ScriptMetrics = [1331, 977, 1331, 283];

/**
 * §17.3.2.42 — the super- and subscript a family asks for, in 2048ths of the
 * run's size: the `OS/2` ySuperscriptYSize, ySuperscriptYOffset,
 * ySubscriptYSize and ySubscriptYOffset of the faces Office ships, which Word
 * reads (see {@link wordScriptPlace}). A twin standing in for a family answers for
 * it, as in `WORD_LINE_METRICS`; a family not listed asks the face in
 * hand.
 */
const WORD_SCRIPT_METRICS: ReadonlyMap<string, ScriptMetrics> = (() => {
  const times = [1331, 928, 1331, 293] as const;
  const courier = [1331, 865, 1331, 285] as const;
  const calibri = [1331, 976, 1331, 286] as const;
  const cambria = [1331, 503, 1331, 156] as const;
  const verdana = [1331, 928, 1331, 293] as const;
  const aptos = [1229, 717, 1229, 154] as const;
  const century = [1331, 527, 1331, 135] as const;
  const franklin = [1331, 502, 1331, 136] as const;
  const lucida = [1065, 790, 1065, 790] as const;
  const dingbats = [1230, 790, 1230, 790] as const;
  return new Map<string, ScriptMetrics>([
    ['calibri', calibri],
    ['calibri light', calibri],
    ['carlito', calibri],
    ['cambria', cambria],
    ['cambria math', cambria],
    ['caladea', cambria],
    ['arial', ARIAL],
    ['helvetica', ARIAL],
    ['liberation sans', ARIAL],
    ['arimo', ARIAL],
    ['arial narrow', [1331, 523, 1331, 147]],
    ['arial black', [1331, 439, 1331, 130]],
    ['times new roman', times],
    ['times', times],
    ['liberation serif', times],
    ['tinos', times],
    ['courier new', courier],
    ['courier', courier],
    ['liberation mono', courier],
    ['cousine', courier],
    ['aptos', aptos],
    ['aptos narrow', aptos],
    ['aptos light', aptos],
    ['aptos semibold', aptos],
    ['aptos extrabold', aptos],
    ['aptos black', aptos],
    ['georgia', [1331, 542, 1331, 155]],
    ['verdana', verdana],
    ['tahoma', verdana],
    ['trebuchet ms', verdana],
    ['candara', verdana],
    ['comic sans ms', verdana],
    ['symbol', verdana],
    ['consolas', [1331, 977, 1331, 287]],
    ['constantia', calibri],
    ['corbel', calibri],
    ['century gothic', [1331, 530, 1331, 138]],
    ['century', century],
    ['century schoolbook', century],
    ['garamond', [1331, 469, 1331, 189]],
    ['book antiqua', [1331, 496, 1331, 184]],
    ['palatino linotype', [1230, 560, 1230, 0]],
    ['bookman old style', [1331, 488, 1331, 163]],
    ['rockwell', [1360, 840, 1360, 300]],
    ['franklin gothic book', franklin],
    ['franklin gothic medium', franklin],
    ['franklin gothic demi', franklin],
    ['gill sans mt', [1331, 424, 1331, 141]],
    ['tw cen mt', [1331, 495, 1331, 136]],
    ['lucida sans unicode', [1331, 496, 1331, 163]],
    ['lucida sans', lucida],
    ['lucida bright', lucida],
    ['lucida console', [1331, 469, 1331, 163]],
    ['impact', [1081, 800, 1081, 0]],
    ['goudy old style', [1230, 840, 1230, 300]],
    ['calisto mt', [1228, 870, 1228, 290]],
    ['perpetua', [1331, 385, 1331, 186]],
    ['wingdings', dingbats],
    ['wingdings 2', dingbats],
    ['wingdings 3', dingbats],
    ['webdings', dingbats],
  ]);
})();

/**
 * What a family asks for, where it is known.
 *
 * @param family The family a run names, in any case.
 */
export function wordScriptMetrics(family: string | undefined): ScriptMetrics | undefined {
  return family === undefined ? undefined : WORD_SCRIPT_METRICS.get(family.trim().toLowerCase());
}

/**
 * §17.3.2.42 `vertAlign` — where Word draws a super- or subscript, and at what
 * size: the face's own `OS/2` script size and offset (see
 * {@link WORD_SCRIPT_METRICS}), each a whole half-point, the offset held so the
 * small text stays inside the line its run's own size makes. A superscript's
 * ascent rises no higher than the line's top, its ascent and the gap above it;
 * a subscript's descent drops no lower than its bottom.
 *
 * Measured in Word for Mac by the glyph origins in its PDF, every half point
 * from 5 to 30pt and on to 72 in 19 faces: an 11pt Arial superscript is 7pt
 * (22 × 1331/2048 half-points, rounded), Baskerville Old Face's 4.5 (its
 * 0.416), Bauhaus 93's 9.5 at 24pt (its 0.400); Cambria's and Georgia's rise
 * by their own offsets (0.246, 0.265 of the size), Arial's 0.477 is held to
 * 0.350 by the line's top, Candara's 0.453 is not (its gap leaves room), and
 * a face that asks for no subscript offset gets none. A line of super- or
 * subscripts alone stands its run's own line (12.65 for 11pt Arial), not the
 * small text's. Within half a point of Word throughout, and exact where the
 * offset holds; where the line caps it, Word's rounding is a half point off
 * either way at some sizes (11pt Arial rises 4.5, the cap 4.0). Garamond, and
 * Cambria from 60pt, Word draws smaller than they ask, by a rule not found.
 *
 * @param align  Which of the two.
 * @param sizePt The run's own size.
 * @param asked  What its face asks for; Arial's where that is not known.
 * @param line   The run's single line at that size, in points.
 */
export function wordScriptPlace(
  align: LetterScript,
  sizePt: number,
  asked: ScriptMetrics = ARIAL,
  line: { readonly ascentPt: number; readonly descentPt: number; readonly lineGapPt: number },
): ScriptPlace {
  const halfPoints = (points: number): number => Math.round(points * 2) / 2;
  const [size, offset] = align === 'superscript' ? [asked[0], asked[1]] : [asked[2], asked[3]];
  const small = halfPoints((sizePt * size) / 2048);
  if (small <= 0) return { sizePt: sizePt * SCRIPT_SCALE, risePt: 0 };
  const shrink = 1 - small / sizePt;
  const room =
    align === 'superscript' ? line.lineGapPt + line.ascentPt * shrink : line.descentPt * shrink;
  const shift = Math.max(0, Math.min(halfPoints((sizePt * offset) / 2048), halfPoints(room)));
  return { sizePt: small, risePt: align === 'superscript' ? shift : -shift };
}

/**
 * {@link wordScriptPlace} of a family by its name alone, for a target that has no face
 * in hand; a family not known is taken for Arial.
 *
 * @param align  Which of the two.
 * @param sizePt The run's own size.
 * @param family The family the run names.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 */
export function wordScriptOf(
  align: LetterScript,
  sizePt: number,
  family = 'arial',
  bold = false,
  italic = false,
): ScriptPlace {
  const parts = wordLineParts(family, bold, italic) ?? wordLineParts('arial')!;
  const [ascentPt, lineGapPt, descentPt] = parts.map((n) => (n * sizePt) / 2048) as [
    number,
    number,
    number,
  ];
  return wordScriptPlace(align, sizePt, wordScriptMetrics(family), {
    ascentPt,
    descentPt,
    lineGapPt,
  });
}
