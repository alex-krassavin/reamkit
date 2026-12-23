// ECMA-376 Part 1 §17.9 — Numbering.xml parser.
//
// Numbering is a two-level indirection:
//   abstractNum (defines levels: numFmt, lvlText, start, indent, …)
//   num         (instance binding a numId → abstractNumId, with optional
//                per-level overrides).
// …and a third one where the list is a list STYLE: the abstractNum then holds no
// levels, only the style's name (see `linkedLevels`).
// A paragraph references a list via <w:numPr> { numId, ilvl } in its pPr.

import { XMLParser } from 'fast-xml-parser';

import type {
  AbstractNumbering,
  Numbering,
  NumberingFormat,
  NumberingInstance,
  NumberingLevel,
  PictureBullet,
} from '@/core/document-model';
import type { ResourceId } from '@/core/ir';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import { pt } from '@/core/ir';

import { parseParagraphProperties } from '@/word/paragraph-properties';
import { parseRunProperties } from '@/word/run-properties';
import { asArray, asElement, getAttr } from '@/word/xml-helpers';

const decoder = new TextDecoder('utf-8');

const parser = new XMLParser({
  // §4.1 of XML 1.0: a numeric character reference is not an entity — `&#10;`
  // IS a line feed and every parser must decode it. fast-xml-parser gates that
  // on `htmlEntities`, which defaults to false, so `&#10;` reached the page as
  // five literal characters (formats.xlsx writes "Hello,&#10;Calc!"). Named
  // HTML entities come along with the switch; in XML they are undefined anyway,
  // and reading `&nbsp;` as a space beats drawing it. Nested DOCTYPE entities
  // stay unexpanded either way — the parser never registers them (54764-2.xlsx).
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  textNodeName: '#text',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

/**
 * §17.18.59 ST_NumberFormat — every format a `w:numFmt` names (but `custom`,
 * see {@link CUSTOM_FORMATS}).
 */
export const FORMATS: ReadonlySet<NumberingFormat> = new Set<NumberingFormat>([
  'decimal',
  'upperRoman',
  'lowerRoman',
  'upperLetter',
  'lowerLetter',
  'ordinal',
  'cardinalText',
  'ordinalText',
  'hex',
  'chicago',
  'ideographDigital',
  'japaneseCounting',
  'aiueo',
  'iroha',
  'decimalFullWidth',
  'decimalHalfWidth',
  'japaneseLegal',
  'japaneseDigitalTenThousand',
  'decimalEnclosedCircle',
  'decimalFullWidth2',
  'aiueoFullWidth',
  'irohaFullWidth',
  'decimalZero',
  'bullet',
  'ganada',
  'chosung',
  'decimalEnclosedFullstop',
  'decimalEnclosedParen',
  'decimalEnclosedCircleChinese',
  'ideographEnclosedCircle',
  'ideographTraditional',
  'ideographZodiac',
  'ideographZodiacTraditional',
  'taiwaneseCounting',
  'ideographLegalTraditional',
  'taiwaneseCountingThousand',
  'taiwaneseDigital',
  'chineseCounting',
  'chineseLegalSimplified',
  'chineseCountingThousand',
  'koreanDigital',
  'koreanCounting',
  'koreanLegal',
  'koreanDigital2',
  'vietnameseCounting',
  'russianLower',
  'russianUpper',
  'none',
  'numberInDash',
  'hebrew1',
  'hebrew2',
  'arabicAlpha',
  'arabicAbjad',
  'hindiVowels',
  'hindiConsonants',
  'hindiNumbers',
  'hindiCounting',
  'thaiLetters',
  'thaiNumbers',
  'thaiCounting',
  'bahtText',
  'dollarText',
]);

/**
 * Word's own formats beyond §17.18.59, by the `w:format` sample a
 * `w:numFmt w:val="custom"` names them with (Word 2010, `w14`). Word writes the
 * custom one as the `mc:Choice` of an `mc:AlternateContent` with a plain
 * decimal as its Fallback, and these are the samples it writes.
 */
export const CUSTOM_FORMATS: ReadonlyMap<string, NumberingFormat> = new Map<
  string,
  NumberingFormat
>([
  ['001, 002, 003, ...', 'decimalZero3'],
  ['0001, 0002, 0003, ...', 'decimalZero4'],
  ['00001, 00002, 00003, ...', 'decimalZero5'],
  ['α, β, γ, ...', 'greekLower'],
  ['Α, Β, Γ, ...', 'greekUpper'],
  ['a, ç, ĝ, ...', 'turkishLower'],
  ['A, Ç, Ĝ, ...', 'turkishUpper'],
  ['а, й, к, ...', 'bulgarianLower'],
  ['А, Й, К, ...', 'bulgarianUpper'],
]);

/**
 * A level's number format: its `w:numFmt`, or the `custom` one an
 * `mc:AlternateContent` offers as its Choice (Markup Compatibility, ECMA-376
 * Part 3) when this reader knows the sample. Anything else is the decimal the
 * Fallback names, as for every reader without the format.
 */
function levelFormat(lvlEl: Record<string, unknown>): NumberingFormat {
  const choices = asArray(lvlEl['mc:AlternateContent']).flatMap((ac) =>
    asArray(asElement(ac)?.['mc:Choice']),
  );
  for (const node of [...choices.map((c) => asElement(c)?.['w:numFmt']), lvlEl['w:numFmt']]) {
    const numFmt = asElement(node);
    const val = getValVal(numFmt);
    if (val === 'custom') {
      const custom = CUSTOM_FORMATS.get(getAttr(numFmt, 'format') ?? '');
      if (custom) return custom;
    } else if (val !== undefined && FORMATS.has(val as NumberingFormat)) {
      return val as NumberingFormat;
    }
  }
  return 'decimal';
}

/** The empty {@link Numbering} returned when a document has no `numbering.xml`. */
export const EMPTY_NUMBERING: Numbering = {
  abstractNums: new Map(),
  numInstances: new Map(),
};

/**
 * Parse `word/numbering.xml` (ECMA-376 Part 1 §17.9) into a {@link Numbering}:
 * the abstract numbering definitions (each level's format, start, text template
 * and indent/run properties) plus the num instances that bind a `numId` to an
 * `abstractNumId`. A definition that only links to a numbering style is given that
 * style's levels; an unparseable format defaults to `decimal`.
 *
 * @param data         The raw `numbering.xml` bytes.
 * @param resolveImage The picture a relationship of the part names.
 * @param themeFonts   The theme's faces.
 * @returns The parsed numbering, or {@link EMPTY_NUMBERING} when the root is absent.
 */
export function parseNumbering(
  data: Uint8Array,
  resolveImage?: (relId: string) => ResourceId | undefined,
  themeFonts?: ThemeFonts,
): Numbering {
  const xml = decoder.decode(data);
  const tree = parser.parse(xml) as Record<string, unknown>;
  const root = asElement(tree['w:numbering']);
  if (!root) return EMPTY_NUMBERING;

  // §17.9.21 — the picture bullets, by id, before the levels that name them.
  const picBullets = parsePicBullets(root, resolveImage);

  const stated = new Map<string, StatedDefinition>();
  for (const a of asArray(root['w:abstractNum'])) {
    const el = asElement(a);
    if (!el) continue;
    const id = getAttr(el, 'abstractNumId');
    if (!id) continue;
    const levels = new Map<number, NumberingLevel>();
    for (const lvlNode of asArray(el['w:lvl'])) {
      const lvl = parseLevel(lvlNode, picBullets, themeFonts);
      if (lvl) levels.set(lvl.ilvl, lvl);
    }
    const link = getValVal(el['w:numStyleLink']);
    const base = getValVal(el['w:styleLink']);
    stated.set(id, {
      levels,
      ...(link !== undefined ? { numStyleLink: link } : {}),
      ...(base !== undefined ? { styleLink: base } : {}),
    });
  }

  const numInstances = new Map<string, NumberingInstance>();
  for (const n of asArray(root['w:num'])) {
    const el = asElement(n);
    if (!el) continue;
    const numId = getAttr(el, 'numId');
    if (!numId) continue;
    const abstractNumId = getValVal(el['w:abstractNumId']);
    if (!abstractNumId) continue;
    // §17.9.27/§17.9.28 — the instance may start a level somewhere other than
    // the abstract definition does. num-override-start.docx starts its second
    // level at three, and the abstract start alone numbered its one heading
    // "1.1" where its own text reads "This should be 1.3".
    const startOverrides = new Map<number, number>();
    // …and §17.9.27 lets it redefine the level WHOLE. NumberingWOverrides.docx
    // rewrites all nine levels of one instance, and reading the abstract's
    // instead numbered its "B" and "C" items 1 and 2 at the wrong level.
    const levelOverrides = new Map<number, NumberingLevel>();
    for (const o of asArray(el['w:lvlOverride'])) {
      const ovr = asElement(o);
      if (!ovr) continue;
      const ilvl = Number(getAttr(ovr, 'ilvl'));
      if (!Number.isFinite(ilvl)) continue;
      const start = Number(getValVal(ovr['w:startOverride']));
      if (Number.isFinite(start)) startOverrides.set(ilvl, start);
      const lvl = parseLevel(ovr['w:lvl'], picBullets, themeFonts);
      if (lvl) levelOverrides.set(ilvl, lvl);
    }
    numInstances.set(numId, {
      numId,
      abstractNumId,
      ...(startOverrides.size > 0 ? { startOverrides } : {}),
      ...(levelOverrides.size > 0 ? { levelOverrides } : {}),
    });
  }

  const abstractNums = new Map<string, AbstractNumbering>();
  for (const [id, own] of stated) {
    abstractNums.set(id, { id, levels: linkedLevels(own, stated) });
  }
  return { abstractNums, numInstances };
}

/** A `w:abstractNum` as it is written: its levels, or the style they are with. */
interface StatedDefinition {
  readonly levels: ReadonlyMap<number, NumberingLevel>;
  /** §17.9.22 `w:numStyleLink` — the numbering style whose list this one is. */
  readonly numStyleLink?: string;
  /** §17.9.28 `w:styleLink` — the numbering style this is the definition of. */
  readonly styleLink?: string;
}

/**
 * The levels a definition numbers by. A list of a list style is written as a definition with
 * no levels, only the style's name (§17.9.22), and they are with the definition that says it
 * is the style's (§17.9.28). Both lists of tdf128245.docx are such, and every one came out
 * without its numbers and its indents.
 *
 * Word for Mac, our probe num1 (22.12): that is all it goes by. It takes no part of the
 * `w:num` the style itself names, neither another definition nor a level it redefines; a
 * linked definition's own levels give way; it counts on its own, apart from the style's
 * definition and from another linked to the same style; and one that finds no definition
 * prints no number. There a definition that has levels all the same keeps them (not measured).
 */
function linkedLevels(
  own: StatedDefinition,
  stated: ReadonlyMap<string, StatedDefinition>,
): ReadonlyMap<number, NumberingLevel> {
  if (own.numStyleLink === undefined) return own.levels;
  const base = [...stated.values()].find((of) => of.styleLink === own.numStyleLink);
  return base && base.levels.size > 0 ? base.levels : own.levels;
}

// §17.9.6 `w:lvl` — one level of a list: where it starts, how it counts, the
// template it prints and the indent/run properties it lends the paragraph.
// Spelled the same inside an abstract definition and inside a `w:lvlOverride`.
function parseLevel(
  node: unknown,
  picBullets: ReadonlyMap<string, PictureBullet>,
  themeFonts?: ThemeFonts,
): NumberingLevel | undefined {
  const lvlEl = asElement(node);
  if (!lvlEl) return undefined;
  const ilvlStr = getAttr(lvlEl, 'ilvl');
  if (!ilvlStr) return undefined;
  const ilvl = Number(ilvlStr);
  if (!Number.isFinite(ilvl)) return undefined;

  // §17.9.25 — a level that states no `w:start` starts at ZERO, not one.
  // FDO74105.docx omits it and LibreOffice numbers its list from 0.
  const startAttr = getValVal(lvlEl['w:start']);
  const start = startAttr !== undefined ? Number(startAttr) : 0;
  const format = levelFormat(lvlEl);
  const lvlText = getValVal(lvlEl['w:lvlText']) ?? '';
  const picId = getValVal(lvlEl['w:lvlPicBulletId']);
  const picBullet = picId !== undefined ? picBullets.get(picId) : undefined;
  // §17.9.4 `w:isLgl` — legal numbering: every level of this level's marker
  // prints in decimal. listWithLgl.docx numbers its chapters in Roman and its
  // sections "Sect 1.01"; we wrote "Sect I.01".
  const isLegal = 'w:isLgl' in lvlEl && getValVal(lvlEl['w:isLgl']) !== '0';
  // §17.9.11 `w:lvlRestart` — the levels after whose items this one starts again.
  const restart = Number(getValVal(lvlEl['w:lvlRestart']) ?? NaN);
  const restartAfter = Number.isInteger(restart) && restart >= 0 ? restart : undefined;
  // §17.9.29 `w:suff` — a tab follows the marker unless the level says a
  // space or nothing; the tab, and anything else, is left unstated.
  const suff = getValVal(lvlEl['w:suff']);
  const suffix = suff === 'space' || suff === 'nothing' ? suff : undefined;

  return {
    ilvl,
    start: Number.isFinite(start) ? start : 1,
    format,
    lvlText,
    ...(isLegal ? { isLegal: true } : {}),
    ...(restartAfter !== undefined ? { restartAfter } : {}),
    ...(suffix ? { suffix } : {}),
    ...(picBullet ? { picBullet } : {}),
    paragraphProperties: parseParagraphProperties(lvlEl['w:pPr'], themeFonts),
    runProperties: parseRunProperties(lvlEl['w:rPr'], themeFonts),
  };
}

// §17.9.21 `w:numPicBullet` — each holds a `w:pict/v:shape` sized in CSS units
// by its `style`, wrapping the `v:imagedata` that names the image. Keyed by
// `@w:numPicBulletId`, which a level's `w:lvlPicBulletId` points at.
function parsePicBullets(
  root: Record<string, unknown>,
  resolveImage?: (relId: string) => ResourceId | undefined,
): Map<string, PictureBullet> {
  const out = new Map<string, PictureBullet>();
  for (const node of asArray(root['w:numPicBullet'])) {
    const el = asElement(node);
    if (!el) continue;
    const id = getAttr(el, 'numPicBulletId');
    if (id === undefined) continue;
    const pict = asElement(el['w:pict']);
    const shape = pict ? asElement(pict['v:shape']) : undefined;
    if (!shape) continue;
    const data = asElement(shape['v:imagedata']);
    const relId = data ? (getAttr(data, 'id') ?? getAttr(data, 'r:id')) : undefined;
    const style = getAttr(shape, 'style') ?? '';
    const widthPt = cssLengthPt(/(?:^|;)\s*width\s*:\s*([^;]+)/u.exec(style)?.[1]);
    const heightPt = cssLengthPt(/(?:^|;)\s*height\s*:\s*([^;]+)/u.exec(style)?.[1]);
    if (widthPt === undefined || heightPt === undefined) continue;
    // §17.9.21 — a picture bullet with no picture is not a bullet: Word falls
    // back to the level's own `w:lvlText` glyph. lvlPicBulletId.docx declares a
    // three-INCH `v:shape` with no `v:imagedata` at all, and reserving that box
    // for every item of its contents list stretched one page into six.
    const resource = relId !== undefined ? resolveImage?.(relId) : undefined;
    if (resource === undefined) continue;
    out.set(id, { resource, widthPt: pt(widthPt), heightPt: pt(heightPt) });
  }
  return out;
}

// A VML `style` length — `11.25pt`, `3in`, `24px`, a bare number of points.
const CSS_UNITS: ReadonlyMap<string, number> = new Map([
  ['pt', 1],
  ['in', 72],
  ['cm', 72 / 2.54],
  ['mm', 72 / 25.4],
  ['pc', 12],
  ['px', 0.75],
]);

function cssLengthPt(raw: string | undefined): number | undefined {
  // Trimmed first: blanks on both sides of an empty unit were split every
  // way between the two `\s*` that surrounded it — quadratic in a long run.
  const m = raw !== undefined ? /^(-?[\d.]+)\s*([a-z%]*)$/u.exec(raw.trim()) : null;
  if (!m) return undefined;
  const n = Number(m[1]);
  if (!Number.isFinite(n)) return undefined;
  const unit = m[2] === '' ? 'pt' : m[2]!;
  const scale = CSS_UNITS.get(unit);
  return scale === undefined ? undefined : n * scale;
}

function getValVal(node: unknown): string | undefined {
  if (!node || typeof node !== 'object') return undefined;
  const v =
    (node as Record<string, unknown>)['@_w:val'] ?? (node as Record<string, unknown>)['@_val'];
  return typeof v === 'string' ? v : undefined;
}
