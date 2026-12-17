// ECMA-376 Part 1 §17.3.1 — Paragraph Properties (pPr).

import type {
  Alignment,
  Border,
  CellBorders,
  CellShading,
  FrameProperties,
  ParagraphProperties,
  TabStop,
} from '@/core/document-model';
import type { Pt } from '@/core/ir';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import { eighthPtToPt, pt, twipsToPt } from '@/core/ir';

import { parseRunProperties } from '@/word/run-properties';
import { shadingFillHex } from '@/word/shading';
import {
  stBorderPartColors,
  stBorderParts,
  stBorderStrokes,
  stBorderStrokesDepth,
  stBorderStyle,
  stBorderWidth,
} from '@/word/st-border';
import {
  asArray,
  asElement,
  foldRepeatedProperties,
  getAttr,
  getVal,
  parseIntAttr,
  parseToggle,
} from '@/word/xml-helpers';

const ALIGNMENTS = new Set<Alignment>(['left', 'right', 'center', 'both', 'distribute']);
const LINE_RULES = new Set<'auto' | 'exact' | 'atLeast'>(['auto', 'exact', 'atLeast']);

/**
 * §17.3.1.1/§17.3.1.3 — the gap `w:*Autospacing` asks the consumer for:
 * HTML's 14pt, in every compatibility mode. Word for Mac stands two such
 * paragraphs 14.02pt apart in modes 14, 15 and none alike; LibreOffice leaves
 * nothing for a document that states a mode, which is where the earlier
 * reading of "nothing from Word 2007 on" came from.
 */
export const HTML_AUTO_SPACING_PT = 14;

// The autospacing flags are ST_OnOff ATTRIBUTES of `w:spacing`, not toggle
// elements: absent means "not asked for", never "on".
function isAutospacing(node: unknown, name: string): boolean {
  const v = getAttr(node, name);
  return v !== undefined && v !== 'false' && v !== '0' && v !== 'off';
}

const X_ALIGNS = new Set(['left', 'center', 'right', 'inside', 'outside']);
const Y_ALIGNS = new Set(['top', 'center', 'bottom', 'inside', 'outside']);
const ANCHORS = new Set(['text', 'margin', 'page']);
const WRAPS = new Set(['auto', 'around', 'none', 'notBeside', 'tight', 'through']);

/**
 * §17.3.1.11 `w:framePr` — the box a floating text frame takes and where it
 * hangs. Lengths are twips; the alignments and anchors are read only when they
 * name a value the spec defines.
 *
 * @param node The `w:framePr` element in flat shape.
 * @returns The frame, or `undefined` when the element says nothing usable.
 */
function parseFramePr(node: unknown): FrameProperties | undefined {
  const el = asElement(node);
  if (!el) return undefined;
  const twips = (name: string): Pt | undefined => {
    const v = parseIntAttr(node, name);
    return v === undefined ? undefined : twipsToPt(v);
  };
  const pick = <T extends string>(name: string, allowed: ReadonlySet<string>): T | undefined => {
    const v = getAttr(node, name);
    return v !== undefined && allowed.has(v) ? (v as T) : undefined;
  };
  const rule = getAttr(node, 'hRule');
  const out: Mutable<FrameProperties> = {};
  const w = twips('w');
  const h = twips('h');
  const x = twips('x');
  const y = twips('y');
  const hSpace = twips('hSpace');
  const vSpace = twips('vSpace');
  if (w !== undefined) out.widthPt = w;
  if (h !== undefined) out.heightPt = h;
  if (rule === 'auto' || rule === 'exact' || rule === 'atLeast') out.heightRule = rule;
  if (x !== undefined) out.xPt = x;
  if (y !== undefined) out.yPt = y;
  if (hSpace !== undefined) out.hSpacePt = hSpace;
  if (vSpace !== undefined) out.vSpacePt = vSpace;
  const xAlign = pick<NonNullable<FrameProperties['xAlign']>>('xAlign', X_ALIGNS);
  const yAlign = pick<NonNullable<FrameProperties['yAlign']>>('yAlign', Y_ALIGNS);
  const hAnchor = pick<NonNullable<FrameProperties['hAnchor']>>('hAnchor', ANCHORS);
  const vAnchor = pick<NonNullable<FrameProperties['vAnchor']>>('vAnchor', ANCHORS);
  const wrap = pick<NonNullable<FrameProperties['wrap']>>('wrap', WRAPS);
  if (xAlign) out.xAlign = xAlign;
  if (yAlign) out.yAlign = yAlign;
  if (hAnchor) out.hAnchor = hAnchor;
  if (vAnchor) out.vAnchor = vAnchor;
  if (wrap) out.wrap = wrap;
  const dropCap = getAttr(node, 'dropCap');
  const lines = parseIntAttr(node, 'lines');
  if (dropCap === 'drop' || dropCap === 'margin') out.dropCap = dropCap;
  if (lines !== undefined && lines > 0) out.lines = lines;
  // A drop cap is a frame that states neither size nor place: its letter
  // gives both.
  if (out.dropCap) return out;
  // §17.3.1.11 — a frame is a BOX, and one of zero width and zero height is
  // not a frame at all. fdo70812.docx writes exactly that in its document
  // defaults (`w:w="0" w:h="0" w:hRule="exact"`), which every paragraph then
  // inherited: each was laid out as a frame with no room in it, and "Sample
  // pages document." came out one word per line.
  const sized = (w !== undefined && w > 0) || (h !== undefined && h > 0);
  const placed = x !== undefined || y !== undefined || xAlign !== undefined || yAlign !== undefined;
  if (!sized && !(placed && (x ?? 0) + (y ?? 0) !== 0)) return undefined;
  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * Parse a `w:pPr` element (ECMA-376 Part 1 §17.3.1) into {@link ParagraphProperties}.
 * Reads the style reference, alignment, spacing, indentation, page-break-before,
 * bidi, outline level, numbering reference (`w:numPr`) and paragraph-mark run
 * properties (`w:rPr`); unrecognized or out-of-range values are skipped.
 *
 * @param pPr The `w:pPr` element in flat (fast-xml-parser) shape, or anything
 *   non-element (yielding an empty result).
 * @param autoSpacingPt What `w:beforeAutospacing`/`w:afterAutospacing` resolve
 *   to — {@link HTML_AUTO_SPACING_PT} for a Word document, 0 (the default)
 *   where the caller has no automatic spacing to give.
 * @returns The extracted properties; an empty object when `pPr` is absent.
 */
export function parseParagraphProperties(
  pPr: unknown,
  autoSpacingPt = 0,
  themeFonts?: ThemeFonts,
): ParagraphProperties {
  const el = foldRepeatedProperties(pPr);
  if (!el) return {};

  const out: Mutable<ParagraphProperties> = {};

  if ('w:pStyle' in el) {
    const v = getVal(el['w:pStyle']);
    if (v) out.styleId = v;
  }

  if ('w:jc' in el) {
    const v = getVal(el['w:jc']);
    if (v && ALIGNMENTS.has(v as Alignment)) {
      out.alignment = v as Alignment;
    }
  }

  if ('w:spacing' in el) {
    const node = el['w:spacing'];
    const before = parseIntAttr(node, 'before');
    const after = parseIntAttr(node, 'after');
    const line = parseIntAttr(node, 'line');
    const lineRule = getAttr(node, 'lineRule');
    // §17.3.1.3/§17.3.1.1 `w:beforeAutospacing`/`w:afterAutospacing` — the gap
    // is the consumer's own, and the stated `w:before`/`w:after` is IGNORED.
    // Read as nothing at all whatever the document's vintage, the paragraphs
    // of negative-cell-margin-twips.docx ran together where the reference
    // leaves 14pt between them.
    // …and it is a property of its OWN: a style based on one that asks for
    // autospacing inherits the flag even when it states a `w:before` beside it,
    // so the two travel separately and the cascade decides which wins.
    if (isAutospacing(node, 'beforeAutospacing')) out.spacingBeforeAuto = pt(autoSpacingPt);
    if (isAutospacing(node, 'afterAutospacing')) out.spacingAfterAuto = pt(autoSpacingPt);
    if (before !== undefined) out.spacingBefore = twipsToPt(before);
    if (after !== undefined) out.spacingAfter = twipsToPt(after);
    if (line !== undefined) out.spacingLine = twipsToPt(line);
    if (lineRule && LINE_RULES.has(lineRule as 'auto' | 'exact' | 'atLeast')) {
      out.spacingLineRule = lineRule as 'auto' | 'exact' | 'atLeast';
    }
  }

  if ('w:ind' in el) {
    const node = el['w:ind'];
    // §17.3.1.12 — ISO 29500 Strict names the sides `start`/`end`, and that is
    // what a Strict producer writes: tdf116410.docx indents its whole test
    // paragraph with `w:start` and we read no indent at all.
    const left = parseIntAttr(node, 'left') ?? parseIntAttr(node, 'start');
    const right = parseIntAttr(node, 'right') ?? parseIntAttr(node, 'end');
    const firstLine = parseIntAttr(node, 'firstLine');
    const hanging = parseIntAttr(node, 'hanging');
    if (left !== undefined) out.indentLeft = twipsToPt(left);
    if (right !== undefined) out.indentRight = twipsToPt(right);
    if (firstLine !== undefined) out.indentFirstLine = twipsToPt(firstLine);
    else if (hanging !== undefined) out.indentFirstLine = twipsToPt(-hanging);
  }

  // §17.3.1.11 — the paragraph is a floating text frame, not part of the flow.
  if ('w:framePr' in el) {
    const frame = parseFramePr(el['w:framePr']);
    if (frame) out.frame = frame;
  }

  if ('w:tabs' in el) {
    const { stops, cleared } = parseTabs(el['w:tabs']);
    if (stops.length > 0) out.tabs = stops;
    if (cleared.length > 0) out.tabsCleared = cleared;
  }

  // §17.3.1.24 `w:pBdr` — rules around the paragraph, spelled exactly as a
  // cell's are. Read nowhere, Test_ThemeBorderColor.docx lost the two coloured
  // rules that are the whole of its page.
  if ('w:pBdr' in el) {
    const borders = parseParagraphBorders(el['w:pBdr']);
    if (borders) out.borders = borders;
  }

  // §17.3.1.31 — the paragraph's own background: like a run's (§17.3.2.32), a
  // PATTERN in `w:color` over `w:fill`, painted as the two blended, and nothing
  // at all for `nil` or an automatic fill — which still takes away the style's
  // (Word for Mac, probe sH: `clear` over `auto` under a shaded style).
  if ('w:shd' in el) {
    const shd = el['w:shd'];
    const hex = shadingFillHex(getVal(shd), getAttr(shd, 'color'), getAttr(shd, 'fill'));
    out.shading = { colorHex: hex ?? 'auto' };
  }

  // §17.3.1.41 `w:textDirection` — the paragraph reads bottom-to-top (`btLr`)
  // or top-to-bottom (`tbRl`). fdo76979.docx runs its side tab that way, in a
  // frame in the header, and we set it flat across the page.
  if ('w:textDirection' in el) {
    const v = getVal(el['w:textDirection']);
    if (v === 'btLr' || v === 'tbRl') out.textDirection = v;
  }

  // §17.3.1.32 `w:snapToGrid` — whether this paragraph stands on the section's
  // document grid (§17.6.5). Word's own header and footer styles turn it off,
  // so a gridded document's running text would otherwise be spaced like its
  // body: cjklist30.docx says so in both.
  if ('w:snapToGrid' in el) {
    const v = parseToggle(el['w:snapToGrid']);
    if (v !== undefined) out.snapToGrid = v;
  }

  if ('w:contextualSpacing' in el) {
    const v = parseToggle(el['w:contextualSpacing']);
    if (v !== undefined) out.contextualSpacing = v;
  }

  if ('w:pageBreakBefore' in el) {
    const v = parseToggle(el['w:pageBreakBefore']);
    if (v !== undefined) out.pageBreakBefore = v;
  }

  // §17.3.1.14/15 — `w:keepNext`, `w:keepLines`: Word's own headings set both.
  if ('w:keepNext' in el) {
    const v = parseToggle(el['w:keepNext']);
    if (v !== undefined) out.keepNext = v;
  }
  if ('w:keepLines' in el) {
    const v = parseToggle(el['w:keepLines']);
    if (v !== undefined) out.keepLines = v;
  }

  // §17.3.1.44 — `w:widowControl`, and `w:val="0"` is how a style turns off
  // what Word applies to every paragraph that does not say.
  if ('w:widowControl' in el) {
    const v = parseToggle(el['w:widowControl']);
    if (v !== undefined) out.widowControl = v;
  }

  // ECMA-376 §17.3.1.6 — w:bidi is a toggle setting the paragraph base
  // direction to RTL.
  if ('w:bidi' in el) {
    const v = parseToggle(el['w:bidi']);
    if (v !== undefined) out.bidi = v;
  }

  // ECMA-376 §17.3.1.20 — w:outlineLvl (0–8 = Heading 1–9; 9 = body text).
  if ('w:outlineLvl' in el) {
    const v = parseIntAttr(el['w:outlineLvl'], 'val');
    if (v !== undefined) out.outlineLevel = v;
  }

  if ('w:numPr' in el) {
    const numPr = asElement(el['w:numPr']);
    if (numPr) {
      const numIdVal = numPr['w:numId'];
      const ilvlVal = numPr['w:ilvl'];
      const numIdAttr =
        typeof numIdVal === 'object' && numIdVal !== null ? getAttr(numIdVal, 'val') : undefined;
      const ilvlAttr =
        typeof ilvlVal === 'object' && ilvlVal !== null ? getAttr(ilvlVal, 'val') : undefined;
      const ilvlNum = ilvlAttr !== undefined ? Number(ilvlAttr) : 0;
      const ilvl = Number.isFinite(ilvlNum) ? ilvlNum : 0;
      if (numIdAttr !== undefined) {
        out.numbering = { numId: numIdAttr, ilvl };
        // §17.9.4 — a level and NO instance: the instance is the one the style
        // this is based on names, and only the level is being changed here.
      } else if (ilvlAttr !== undefined) {
        out.numberingLevel = ilvl;
      }
    }
  }

  if ('w:rPr' in el) {
    const rPr = parseRunProperties(el['w:rPr'], themeFonts);
    if (Object.keys(rPr).length > 0) out.runProperties = rPr;
  }

  return out;
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

// §17.18.90 ST_TabJc. `bar` draws a rule and advances nothing, and `clear`
// removes an inherited stop; neither places text, so neither becomes a stop.
// `num`, the stop a list's number tab stood at, Word sets text against as it
// does a left stop — measured on our own probe: `a<TAB>b` over a num stop at
// 2880 twips puts b at 144 pt, and two num stops at 72 and 144 pt stop the
// text at both.
const TAB_ALIGNMENTS: ReadonlyMap<string, TabStop['alignment']> = new Map([
  ['left', 'left'],
  ['start', 'left'],
  ['num', 'left'],
  ['center', 'center'],
  ['right', 'right'],
  ['end', 'right'],
  ['decimal', 'decimal'],
]);

const TAB_LEADERS: ReadonlySet<string> = new Set(['dot', 'hyphen', 'underscore', 'middleDot']);

/**
 * §17.3.1.24 `w:pBdr` — the rules around a paragraph. Spelled exactly as a
 * cell's `w:tcBorders` is, but reached through the flat parse shape this module
 * works in, and with the `w:space` a cell border does not have.
 *
 * @param node The `w:pBdr` element.
 * @returns The edges that name a rule, or `undefined` when none do.
 */
function parseParagraphBorders(node: unknown): CellBorders | undefined {
  const el = asElement(node);
  if (!el) return undefined;
  const edge = (...names: Array<string>): Border | undefined => {
    const found = names.map((n) => el[n]).find((v) => v !== undefined);
    const b = asElement(found);
    if (!b) return undefined;
    // §17.18.2 ST_Border, drawn as a table's border is (st-border.ts). `nil`
    // and `none` are a rule that is explicitly ABSENT: recorded as such, so it
    // overrides the one a style would otherwise lend the edge. A pattern we
    // cannot draw exactly is a solid rule of its width: rejected outright,
    // SdtContent.docx lost the `thickThinSmallGap` rule under its header.
    // A compound pattern of thin and thick lines is drawn line by line as
    // Word draws it, as deep as its lines and gaps together (stBorderParts),
    // a 3-D one in its three greys (stBorderPartColors); a wave or a hatched
    // rule in strokes, as deep as Word keeps it whatever its w:sz
    // (stBorderStrokesDepth).
    const val = getVal(b);
    if (!val) return undefined;
    const strokes = stBorderStrokes(val);
    const drawn = strokes ? 'single' : stBorderStyle(val);
    const sz = parseIntAttr(b, 'sz');
    const parts = sz !== undefined ? stBorderParts(val, sz) : undefined;
    const compound = drawn === 'double' && val !== 'double' && !parts;
    const style = compound ? 'single' : drawn;
    const space = parseIntAttr(b, 'space');
    const color = getAttr(b, 'color');
    const colorHex =
      color && color !== 'auto' && /^[0-9A-Fa-f]{6}$/u.test(color)
        ? color.toUpperCase()
        : undefined;
    const partColors = parts ? stBorderPartColors(val, colorHex) : undefined;
    // §17.3.4 `w:shadow` — an ST_OnOff attribute: on only when it says so.
    const shadow = getAttr(b, 'shadow');
    const width = (): Pt =>
      parts
        ? pt(parts.reduce((sum, w) => sum + w, 0))
        : compound
          ? eighthPtToPt(sz!)
          : stBorderWidth(val, sz!);
    return {
      style,
      ...(strokes
        ? { width: stBorderStrokesDepth(strokes, sz), strokes }
        : sz !== undefined
          ? { width: width() }
          : {}),
      ...(parts ? { parts } : {}),
      ...(partColors ? { partColorsHex: partColors } : {}),
      ...(parts || strokes || compound
        ? { spelled: { val, ...(sz !== undefined ? { sz } : {}) } }
        : {}),
      ...(shadow === '1' || shadow === 'true' || shadow === 'on' ? { shadow: true } : {}),
      // §17.3.1.24 — `w:space` is in POINTS, not twips or eighths.
      ...(space !== undefined ? { spacePt: pt(space) } : {}),
      ...(colorHex ? { colorHex } : {}),
    };
  };
  const out: Mutable<CellBorders> = {};
  const top = edge('w:top');
  const bottom = edge('w:bottom');
  const left = edge('w:left', 'w:start');
  const right = edge('w:right', 'w:end');
  // §17.3.1.5 — the rule between two paragraphs of a set with the same
  // borders, which is the set's INSIDE horizontal edge.
  const between = edge('w:between');
  if (top) out.top = top;
  if (bottom) out.bottom = bottom;
  if (left) out.left = left;
  if (right) out.right = right;
  if (between) out.insideH = between;
  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * §17.3.1.37 `w:tabs` — the paragraph's own stops, in ascending position, and
 * the inherited ones it clears (§17.18.90 `clear`).
 *
 * @param node The `w:tabs` element.
 * @returns The stops that place text, sorted, and the positions cleared.
 */
function parseTabs(node: unknown): { stops: Array<TabStop>; cleared: Array<Pt> } {
  const out: Array<TabStop> = [];
  const cleared: Array<Pt> = [];
  for (const raw of asArray(asElement(node)?.['w:tab'])) {
    const el = asElement(raw);
    if (!el) continue;
    const pos = parseIntAttr(el, 'pos');
    if (pos === undefined) continue;
    const val = getAttr(el, 'val') ?? 'left';
    if (val === 'clear') {
      cleared.push(twipsToPt(pos));
      continue;
    }
    const alignment = TAB_ALIGNMENTS.get(val);
    if (!alignment) continue;
    const leader = getAttr(el, 'leader');
    out.push({
      positionPt: twipsToPt(pos),
      alignment,
      ...(leader !== undefined && TAB_LEADERS.has(leader)
        ? { leader: leader as NonNullable<TabStop['leader']> }
        : {}),
    });
  }
  return { stops: out.sort((a, b) => a.positionPt - b.positionPt), cleared };
}
