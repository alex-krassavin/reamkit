// E-PPTX — shared shape (p:sp) parsing helpers, used by both the slide parser
// and the placeholder cascade (a leaf module, so neither imports the other).
//
// Slides, layouts and masters all describe shapes the same way: a p:nvSpPr (with
// an optional p:ph placeholder reference), a p:spPr (with the a:xfrm transform)
// and a p:txBody. These helpers read the pieces every layer shares.

import type { PlainColor, RunProperties, UnderlineStyle } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { PoNode } from '@/core/po-helpers';
import type { ShapeGradient } from '@/core/vector';

import { effectsOfWords } from '@/core/drawingml/shape-effects';
import { resolveColorNode } from '@/core/drawingml/colors';
import { resolveThemeFont } from '@/core/drawingml/theme-parser';
import { hanFaceOfLang } from '@/core/fonts/scripts';
import { meanPaint, parseLine } from '@/word/drawing-parser';
import { parseFill } from '@/core/drawingml/fill-parser';
import { overWhite } from '@/core/drawingml/shape-render';
import { pt } from '@/core/ir';
import { poAttr, poChildren, poIntAttr, poIs } from '@/core/po-helpers';

/**
 * §19.3.1.36 `p:ph` — a shape's placeholder reference. `type`/`idx` tie a slide
 * shape to the matching prototype in its layout and master.
 */
export interface PlaceholderRef {
  /** The placeholder type, e.g. `'title'`, `'ctrTitle'`, `'subTitle'`, `'body'`, `'obj'`. */
  readonly type?: string;
  readonly idx?: string;
}

/** An `a:xfrm` box in EMU (`off` + `ext`). */
export interface ShapeBoxEmu {
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
}

const isTrue = (v: string | undefined): boolean => v === '1' || v === 'true' || v === 'on';

// §19.3.1.33/§19.3.1.34/§19.3.1.21 — the non-visual properties go by a name of
// their own for each kind of shape, and every one of them may hold a `p:nvPr`.
const NON_VISUAL = ['p:nvSpPr', 'p:nvPicPr', 'p:nvGraphicFramePr', 'p:nvCxnSpPr'];

/**
 * `p:nvPr/p:ph` → the placeholder reference, or `undefined` for an ordinary
 * (non-placeholder) shape. A bare `<p:ph/>` returns an empty ref (still a
 * placeholder: `type` defaults to `'obj'`).
 *
 * A PICTURE is a placeholder as readily as a shape is — a content placeholder
 * filled with a photograph writes `p:nvPicPr/p:nvPr/p:ph` and an EMPTY `p:spPr`,
 * leaving its whole geometry to the layout (customshape-bitmapfill-srcrect).
 */
export function parsePh(sp: PoNode): PlaceholderRef | undefined {
  const nonVisual = poChildren(sp).find((c) => NON_VISUAL.some((n) => poIs(c, n)));
  const nvPr = nonVisual ? poChildren(nonVisual).find((c) => poIs(c, 'p:nvPr')) : undefined;
  const ph = nvPr ? poChildren(nvPr).find((c) => poIs(c, 'p:ph')) : undefined;
  if (!ph) return undefined;
  const type = poAttr(ph, 'type');
  const idx = poAttr(ph, 'idx');
  return {
    ...(type !== undefined ? { type } : {}),
    ...(idx !== undefined ? { idx } : {}),
  };
}

/**
 * An xfrm node (`a:off` + `a:ext` children) → the EMU box. Works for both
 * `a:xfrm` (in `p:spPr`) and `p:xfrm` (on a `p:graphicFrame`), whose children are
 * identical. Returns `undefined` for a missing or negative extent, or one that is
 * empty both ways. A single zero is a real box: a horizontal line has `cy="0"` and
 * a vertical one `cx="0"`.
 */
export function boxFromXfrm(xfrm: PoNode | undefined): ShapeBoxEmu | undefined {
  if (!xfrm) return undefined;
  const off = poChildren(xfrm).find((c) => poIs(c, 'a:off'));
  const ext = poChildren(xfrm).find((c) => poIs(c, 'a:ext'));
  const cx = ext ? poIntAttr(ext, 'cx') : undefined;
  const cy = ext ? poIntAttr(ext, 'cy') : undefined;
  if (cx === undefined || cy === undefined || cx < 0 || cy < 0) return undefined;
  if (cx === 0 && cy === 0) return undefined;
  const x = (off ? poIntAttr(off, 'x') : undefined) ?? 0;
  const y = (off ? poIntAttr(off, 'y') : undefined) ?? 0;
  return { x, y, cx, cy };
}

/**
 * `p:spPr/a:xfrm` → the EMU box, or `undefined` when the shape carries no
 * explicit transform (a placeholder that inherits it from the layout/master).
 */
export function parseXfrmBox(spPr: PoNode | undefined): ShapeBoxEmu | undefined {
  return boxFromXfrm(spPr ? poChildren(spPr).find((c) => poIs(c, 'a:xfrm')) : undefined);
}

/**
 * `a:rPr` / `a:defRPr` → {@link RunProperties}. Both the direct run formatting on
 * a slide (`a:rPr`) and the per-level defaults in a master's `p:txStyles`
 * (`a:defRPr`) share this element, so the cascade reuses the same reader: size
 * (`sz`, hundredths of a point), bold/italic/underline, solid colour and the
 * latin typeface. Scheme colours and the theme font cascade come in PX5.
 */
export function rPrToRunProps(
  rPr: PoNode | undefined,
  colors: ColorResolver,
  themeFonts?: ThemeFonts,
): RunProperties {
  if (!rPr) return {};
  const sz = poIntAttr(rPr, 'sz');
  // §21.1.2.3.9 — `spc` tracks the run, in the same hundredths of a point `sz`
  // is stated in. The IR's `letterSpacingPt` feeds measurement and every
  // writer already; only this reader stood between a deck's tracking and the
  // page.
  const spc = poIntAttr(rPr, 'spc');
  // …and `kern` the size it is kerned from, in hundredths too; 0 is not at all.
  const kern = poIntAttr(rPr, 'kern');
  const u = poAttr(rPr, 'u');
  const latin = poChildren(rPr).find((c) => poIs(c, 'a:latin'));
  // §20.1.4.1.14 — a slide names its typeface by TOKEN far more often than by
  // name (`+mn-lt` is "whatever the theme calls its body font"). Left
  // unresolved the token travels on as if it WERE a typeface, and no
  // substitution table knows it: 45541_Header's Times deck came out in a
  // grotesque.
  const typeface = resolveThemeFont(
    latin ? poAttr(latin, 'typeface')?.trim() : undefined,
    themeFonts,
  );
  // §21.1.2.3.3 `a:ea` — the face of the run's East Asian text, a property of
  // its own: PowerPoint reads SimSun off a run that names it beside Arial,
  // keeps the level's MS Mincho under a run that names only its Latin face,
  // resolves `+mn-ea` and `+mj-ea` through the theme, and reads an EMPTY one
  // as no face at all, over the level's (our probe pea). Empty is kept as ''
  // until the run is settled, so it clears what the layers under it name.
  const eaNode = poChildren(rPr).find((c) => poIs(c, 'a:ea'));
  const eaTypeface = eaNode ? poAttr(eaNode, 'typeface')?.trim() : undefined;
  const eastAsia =
    eaTypeface === undefined ? undefined : (resolveThemeFont(eaTypeface, themeFonts) ?? '');
  // §21.1.2.3.1 `a:cs` — the face of its Hebrew, Arabic, Thai, kept as the file
  // writes it: which face of the theme a token stands for depends on the letters
  // (see `withComplexScriptFaces`).
  const csNode = poChildren(rPr).find((c) => poIs(c, 'a:cs'));
  const cs = csNode ? poAttr(csNode, 'typeface')?.trim() : undefined;
  const fontFamily = {
    ...(typeface ? { ascii: typeface, hAnsi: typeface } : {}),
    ...(eastAsia !== undefined ? { eastAsia } : {}),
    ...(cs !== undefined ? { cs } : {}),
  };
  // A run states these to turn them OFF as much as on: the body style of
  // 45541_Header's master is bold and every slide's own runs say `b="0"`, so
  // read as "bold when true, silent otherwise" the whole deck came out bold.
  const flag = (name: string): boolean | undefined => {
    const v = poAttr(rPr, name);
    return v === undefined ? undefined : isTrue(v);
  };
  const [b, i] = [flag('b'), flag('i')];
  const eastAsianLang = drawingEastAsianLang(poAttr(rPr, 'lang'), poAttr(rPr, 'altLang'));
  // `a:highlight` — the marker pen's colour behind the run, as Word's
  // `w:highlight` is. Unread, highlight-test-case.pptx's yellow, green and
  // navy words stood on nothing.
  const highlight = poChildren(rPr).find((c) => poIs(c, 'a:highlight'));
  const highlightColorHex = highlight
    ? poChildren(highlight)
        .map((c) => resolveColorNode(c, colors))
        .find((hex) => hex !== undefined)
    : undefined;
  // §21.1.2.3.12 `a:uFill` — the underline's own fill, where `a:uFillTx`
  // (§21.1.2.3.13) or nothing has it take the text's. Unread,
  // underlineColor.xlsx's red double rules under blue words were blue.
  const uFill = poChildren(rPr).find((c) => poIs(c, 'a:uFill'));
  const ruledIn = uFill && fillIn(uFill);
  const underlineColorHex = ruledIn && meanPaint(ruledIn, colors)?.colorHex;
  const underline = u === undefined ? undefined : drawingUnderline(u);
  const script = drawingScript(poAttr(rPr, 'baseline'));
  const effects = effectsOfWords(rPr, colors);
  const strike = poAttr(rPr, 'strike');
  return {
    ...(b !== undefined ? { bold: b } : {}),
    ...(i !== undefined ? { italic: i } : {}),
    ...(underline !== undefined ? { underline } : {}),
    ...(underline !== undefined && underline !== 'none' && underlineColorHex
      ? { underlineColorHex }
      : {}),
    ...(sz !== undefined ? { fontSizePt: pt(sz / 100) } : {}),
    ...(spc !== undefined ? { letterSpacingPt: pt(spc / 100) } : {}),
    ...(kern !== undefined && kern >= 0 ? { kerningMinPt: pt(kern / 100) } : {}),
    ...(script !== undefined ? textScript(script) : {}),
    ...paintOf(rPr, colors),
    ...(highlightColorHex ? { highlightColorHex } : {}),
    // §21.1.2.3.7 — `a:latin` is the font of everything neither East Asian nor
    // complex script: both of WordprocessingML's slots for it. Named as the
    // ascii slot alone, the text of a .docx's own shapes took its Cyrillic
    // from the document's defaults: tdf143476_lockedCanvas_position.docx set
    // the "ЮНЫЕ" of its Monotype Corsiva WordArt in Calibri.
    ...(Object.keys(fontFamily).length > 0 ? { fontFamily } : {}),
    ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    ...(strike !== undefined
      ? { strike: strike !== 'noStrike', doubleStrike: strike === 'dblStrike' }
      : {}),
    ...capsOf(poAttr(rPr, 'cap')),
    ...(effects?.shadow ? { letterShadow: effects.shadow } : {}),
    ...(effects ? { undrawnEffects: effects.undrawn } : {}),
  };
}

// §21.1.2.3.9 `a:rPr@baseline` as a share of the run's size: thousandths of a
// percent, or a percentage with its sign as the strict schema writes it.
function drawingScript(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const stated = value.trim();
  const share = stated.endsWith('%') ? Number(stated.slice(0, -1)) / 100 : Number(stated) / 100000;
  return stated !== '' && Number.isFinite(share) ? share : undefined;
}

/**
 * Text set off its line: `a:rPr@baseline` of a slide or a shape, or a .ppt
 * run's `position`. Above the line it is a superscript and below it a
 * subscript, and on it neither, over what the layers under the run say. Unread,
 * a deck's H₂O said H2O.
 *
 * @param share How far above the line, as a share of the run's size.
 * @returns The run properties that say so.
 */
export function textScript(share: number): Pick<RunProperties, 'verticalAlign' | 'scriptRise'> {
  if (share === 0) return { verticalAlign: 'baseline' };
  return { verticalAlign: share > 0 ? 'superscript' : 'subscript', scriptRise: share };
}

/**
 * One layer of DrawingML run properties over another, as PowerPoint inherits
 * them: each property the higher layer states wins, and each of the run's
 * faces on its own. A run that names only its `a:latin` keeps the East Asian
 * face its level names (our probe pea), where the faces replaced as a whole
 * would drop it.
 *
 * @param base The lower layer.
 * @param next The higher layer.
 * @returns The two as one layer, faces still unsettled ({@link settleRunProps}).
 */
export function layerRunProps(base: RunProperties, next: RunProperties): RunProperties {
  // The letters' fill is one property: what is under a stated one is gone whole.
  const { textAlpha: _alpha, textGradient: _sweep, ...unpainted } = base;
  const painted = next.colorHex !== undefined || next.textAlpha !== undefined;
  const kept = painted ? unpainted : base;
  // So are their effects: a list with no shadow in it takes away the one under it.
  const { letterShadow: _shadow, ...unshaded } = kept;
  const merged: RunProperties = { ...(next.undrawnEffects ? unshaded : kept), ...next };
  if (!base.fontFamily || !next.fontFamily) return merged;
  return { ...merged, fontFamily: { ...base.fontFamily, ...next.fontFamily } };
}

/**
 * A run's properties with the faces taken out that only stand between the
 * layers: the East Asian one an empty `a:ea` cleared, and the complex-script
 * one, which the letters it is for get as their own (`withComplexScriptFaces`).
 *
 * @param props The run's properties, every layer laid.
 * @returns The same properties, those faces gone.
 */
export function settleRunProps(run: RunProperties): RunProperties {
  const plainColor = libreOfficeColor(run);
  const props: RunProperties = plainColor ? { ...run, plainColor } : run;
  if (!props.fontFamily) return props;
  const { eastAsia, cs, ...latin } = props.fontFamily;
  if (eastAsia !== '' && cs === undefined) return props;
  const faces = { ...latin, ...(eastAsia ? { eastAsia } : {}) };
  const { fontFamily: _faces, ...rest } = props;
  return Object.keys(faces).length > 0 ? { ...rest, fontFamily: faces } : rest;
}

/**
 * §20.1.10.82 ST_TextUnderlineType — a DrawingML run's `u` as the underline
 * style it draws. Excel for Mac draws each kind as its own rule (our probe
 * x8y): `dbl` two rules, `heavy` and the heavy patterns a heavier one, the
 * long dash and the dot-dash patterns as such, where we drew every kind as a
 * single rule; `words` it rules under the spaces too, as a single one.
 *
 * @param u The run's `u`.
 * @returns The underline style, or undefined for a value the type lacks.
 */
function drawingUnderline(u: string): UnderlineStyle | undefined {
  switch (u) {
    case 'none':
      return 'none';
    case 'sng':
    case 'words':
      return 'single';
    case 'dbl':
      return 'double';
    case 'heavy':
      return 'thick';
    case 'dotted':
    case 'dottedHeavy':
    case 'dash':
    case 'dashHeavy':
    case 'dashLong':
    case 'dashLongHeavy':
    case 'dotDash':
    case 'dotDotDash':
      return u;
    case 'dotDashHeavy':
      return 'dashDotHeavy';
    case 'dotDotDashHeavy':
      return 'dashDotDotHeavy';
    case 'wavy':
      return 'wave';
    case 'wavyHeavy':
      return u;
    case 'wavyDbl':
      return 'wavyDouble';
    default:
      return undefined;
  }
}

// §21.1.2.3.9 `@lang` is the language of the run, and `@altLang` the other one
// PowerPoint keeps beside it. In a Chinese deck the two trade places: the
// Chinese runs of bug64693.pptx say `lang="zh-CN" altLang="en-US"`, the Latin
// "demo" of copy-slide-demo.pptx `lang="en-US" altLang="zh-CN"`. So the run's
// East Asian language is whichever of the two is East Asian, `@lang` first,
// and `@lang` itself when neither is: a run that states a Latin language
// still overrides an East Asian one it inherits. That is not always the
// truth — with_japanese.pptx writes its one Japanese sentence as `en-US` and
// nothing else — and such a run is left to the document (see `scriptsInFlow`).
function drawingEastAsianLang(
  lang: string | undefined,
  altLang: string | undefined,
): string | undefined {
  if (lang !== undefined && hanFaceOfLang(lang) !== undefined) return lang;
  if (altLang !== undefined && hanFaceOfLang(altLang) !== undefined) return altLang;
  return lang;
}

// §21.1.2.2.7 `@cap` — the text is DISPLAYED in capitals, whatever it stores.
// Stated once in a master's title style it reaches every slide (themes.pptx's
// last title is "Trade show" in the file and TRADE SHOW on the screen), so a
// run that says `none` has to be able to take it back off.
function capsOf(cap: string | undefined): Pick<RunProperties, 'caps' | 'smallCaps'> {
  if (cap === 'all') return { caps: true };
  if (cap === 'small') return { smallCaps: true };
  if (cap === 'none') return { caps: false, smallCaps: false };
  return {};
}

type Paint = Pick<RunProperties, 'colorHex' | 'textAlpha' | 'textGradient' | 'textOutline'>;

const FILLS = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:pattFill'] as const;

const fillIn = (node: PoNode): PoNode | undefined =>
  poChildren(node).find((c) => FILLS.some((tag) => poIs(c, tag)));

/**
 * §21.1.2.3.9 — what the letters of a run are painted with: their fill, and the
 * line round them (`a:ln`), which PowerPoint draws half outside them. Letters
 * with no fill are their line alone, or not to be seen (the thumbnail of
 * tdf118776.pptx is empty). A line with no fill of its own says nothing, and is
 * not drawn (tdf114848's title).
 *
 * §20.1.8.33 — the fill may be a sweep of colours, and WordArt's always is.
 * What draws letters in one colour takes the stop nearest its middle, the one
 * most of a glyph is painted in.
 *
 * @param rPr    The run's properties.
 * @param colors The deck's colour resolver.
 */
function paintOf(rPr: PoNode, colors: ColorResolver): Paint {
  const fill = fillIn(rPr);
  const inOne = fill && meanPaint(fill, colors);
  const alpha = fill && poIs(fill, 'a:noFill') ? 0 : inOne?.alpha;
  const { gradient } = fill && poIs(fill, 'a:gradFill') ? parseFill(rPr, colors) : {};
  const sweep = gradient && isSweep(gradient) ? sweepOf(gradient) : undefined;
  const colorHex = sweep ? middleOf(sweep) : inOne?.colorHex;
  const line = parseLine(rPr, colors);
  const outline =
    line?.fill === 'none'
      ? { colorHex: '000000', widthPt: pt(0) }
      : line?.colorHex !== undefined
        ? {
            colorHex: overWhite(line.colorHex, line.alpha ?? 1),
            widthPt: line.width ?? DEFAULT_LINE,
          }
        : undefined;
  return {
    ...(colorHex !== undefined ? { colorHex } : {}),
    ...(alpha !== undefined && alpha < 1 ? { textAlpha: alpha } : {}),
    ...(sweep ? { textGradient: sweep } : {}),
    ...(outline ? { textOutline: outline } : {}),
  };
}

// §20.1.2.2.24 `a:ln @w` left out: the 0.75 pt of a shape's line, inferred for letters.
const DEFAULT_LINE = pt(0.75);

// One whose stops are all alike is a colour (KEY02.pptx, tdf89927.pptx).
const isSweep = ({ stops }: ShapeGradient): boolean =>
  new Set(stops.map((s) => s.colorHex)).size > 1;

const middleOf = ({ stops }: ShapeGradient): string =>
  stops.reduce((best, stop) =>
    Math.abs(stop.offset - 0.5) < Math.abs(best.offset - 0.5) ? stop : best,
  ).colorHex;

// How far the letters let the page through is said of them all, by `textAlpha`.
const sweepOf = (gradient: ShapeGradient): ShapeGradient => ({
  ...gradient,
  stops: gradient.stops.map(({ offset, colorHex }) => ({ offset, colorHex })),
});

/**
 * The one colour LibreOffice draws a run's letters in on a slide, where it is
 * not the fill they have. It draws no line round them, but lets them have its
 * colour where the line is less see-through than they are (keyframes.pptx,
 * HowWeRefactor); of a gradient it takes the first stop, or the second where
 * there are more than two; and letters with neither are not there
 * (tdf118776.pptx).
 */
function libreOfficeColor(run: RunProperties): PlainColor | undefined {
  const { textOutline: line, textAlpha: seen = 1, textGradient: sweep } = run;
  if (line && line.widthPt > 0 && seen < 1) return { colorHex: line.colorHex, textAlpha: 1 };
  if (seen === 0) return { textAlpha: 0 };
  const stop = sweep?.stops[sweep.stops.length > 2 ? 1 : 0];
  if (stop) return { colorHex: stop.colorHex };
  return line && { textAlpha: seen };
}
