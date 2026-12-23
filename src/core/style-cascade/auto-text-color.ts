// ECMA-376 Part 1 §17.3.2.6 — a run's colour may be the AUTOMATIC one, which
// the standard leaves "to the consumer to automatically choose an appropriate
// color based on the background color behind the run's content". Word chooses
// black, or white over a dark background, and a document relies on it: issue
// #137's header cell is filled 25397D and its words name no colour, and drawn
// black they could not be read.
//
// Word's rule, measured on our own probes in Word for Mac 16.115 (its PDF
// export, text colour per word read back with `mutool trace`):
//   - the background is judged by its Rec. 601 luma, 0.299 R + 0.587 G +
//     0.114 B: of 182 cell fills — grey, red, green and blue ramps, then each
//     step around the switch — not one falls on the wrong side of it, where
//     the best threshold still misjudges 5 under the weights 0.30/0.59/0.11
//     (and LibreOffice's 76/151/29), 40 under Rec. 709, 41 under linear
//     luminance and 60 under HSL lightness;
//   - the text turns white below 59.77 on the 0–255 scale (the last white at
//     59.765, 661980; the first black at 59.776, 681880) — 0x3C00 on a 16-bit
//     scale, 15360/257, which no 8-bit colour lands on exactly;
//   - the background is the run's own shading, else its paragraph's, else
//     its table cell's, else its text box's fill, each as painted (a pattern
//     blended in: `solid` 25397D over white turns it white, `pct50` of black
//     does not);
//   - a highlight does not count: auto text stays black on every one of the
//     sixteen, the black one included, and on a yellow highlight in a dark
//     cell it turns white for the cell;
//   - a stated 000000 stays black on any background; a stated `auto` is the
//     automatic colour.
// The page's own colour (§17.2.1 `w:background`) is left out: Word's PDF does
// not print it, and keeps the text black.
//
// LibreOffice's rule, measured on its own pages (26.2, 23.12.2026):
//   - the ground is judged by its linear luminance, sRGB undone and weighted by
//     0.2126, 0.7152 and 0.0722: of 570 paragraph fills none falls on the wrong
//     side of 88 on the 0–255 scale (last white 87.992, first black 88.0003);
//   - it takes the same grounds in the same order, a highlight not among them,
//     and under them all the page's own colour, where the page shows one;
//   - a fill in part clear counts as it looks on white, in a dark cell too; a
//     gradient by the mean of its two ends, and one that is its own mirror
//     image by the mean of its end and its middle;
//   - a shape whose style has an `a:fontRef` without a colour does not count
//     its fill, only its paragraphs' shading.
//
// A FlowDoc transform for the targets that paint a page (PDF, SVG, HTML):
// it states the colour Word would choose, on a copy, and leaves the document
// a writer re-serializes saying `auto`.

import type {
  BodyElement,
  Paragraph,
  ShapeBlock,
  ShapeFill,
  StyleSheet,
  Table,
} from '@/core/document-model';
import type { ShapeGradient } from '@/core/vector';

import { blendHex, meanHex } from '@/core/drawingml/flat-fill';
import { resolveParagraphProperties, resolveRunProperties } from '@/core/style-cascade/resolver';

/** Whose choice of an automatic text colour to follow. */
export type AutoTextColorRule = 'word' | 'libreoffice';

/** What the grounds of a body are judged by. */
interface Judge {
  readonly sheet: StyleSheet;
  readonly rule: AutoTextColorRule;
}

/** The linear luminance, on the 0–255 scale, below which LibreOffice sets automatic text white. */
const LIBREOFFICE_DARK_BELOW = 88;

/** Rec. 601 luma × 1000 × 257 below which Word sets automatic text white: 0x3C00 × 1000. */
const DARK_BELOW = 15_360_000;

/**
 * Whether Word sets automatic text white over this background (§17.3.2.6):
 * its Rec. 601 luma is below 0x3C00 on a 16-bit scale (59.77 of 255). Under
 * `'libreoffice'`, whether LibreOffice does: its linear luminance is below 88.
 *
 * @param hex  The background, as 6 hex digits.
 * @param rule Whose choice to follow; Word's unless stated.
 * @returns `true` for a background dark enough to turn automatic text white.
 */
export function isDarkBehindAutoText(hex: string, rule: AutoTextColorRule = 'word'): boolean {
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  if (!Number.isFinite(r + g + b)) return false;
  if (rule === 'libreoffice') {
    const luminance = 0.2126 * linear(r) + 0.7152 * linear(g) + 0.0722 * linear(b);
    return luminance * 255 < LIBREOFFICE_DARK_BELOW;
  }
  return (299 * r + 587 * g + 114 * b) * 257 < DARK_BELOW;
}

/** A channel of 0–255 with sRGB's transfer undone (IEC 61966-2-1), as 0–1. */
function linear(channel: number): number {
  const v = channel / 255;
  return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
}

/**
 * Word's automatic text colour made explicit: every run whose colour is the
 * automatic one (§17.3.2.6) and that stands on a dark background — its own
 * shading, its paragraph's, its cell's or its text box's fill — is given white.
 * Recurses into tables and shape text. Returns a new tree where anything
 * changed and the same objects where nothing did; the input is not touched.
 *
 * @param body     The body, its properties already resolved.
 * @param sheet    The style sheet runs resolve against (the empty one for a
 *                 resolved FlowDoc).
 * @param behindHex The background the body stands on, if it is not the page.
 * @param rule      Whose choice to follow; Word's unless stated.
 * @returns The body with those runs' colour stated.
 */
export function resolveAutoTextColors(
  body: ReadonlyArray<BodyElement>,
  sheet: StyleSheet,
  behindHex?: string,
  rule: AutoTextColorRule = 'word',
): ReadonlyArray<BodyElement> {
  return visitBody(body, { sheet, rule }, behindHex);
}

/**
 * {@link resolveAutoTextColors} over each body of a set — a document's notes,
 * or its header and footer bands — each on the page.
 *
 * @param bodies    The bodies, by id.
 * @param sheet     The style sheet runs resolve against.
 * @param behindHex The page's own colour, where it counts as a background.
 * @param rule      Whose choice to follow; Word's unless stated.
 * @returns The same ids, each body with its runs' automatic colour stated.
 */
export function resolveAutoTextColorsOfEach<TKey extends string>(
  bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>,
  sheet: StyleSheet,
  behindHex?: string,
  rule: AutoTextColorRule = 'word',
): ReadonlyMap<TKey, ReadonlyArray<BodyElement>> {
  const judge = { sheet, rule };
  return new Map([...bodies].map(([id, body]) => [id, visitBody(body, judge, behindHex)] as const));
}

function visitBody(
  body: ReadonlyArray<BodyElement>,
  judge: Judge,
  behind: string | undefined,
): ReadonlyArray<BodyElement> {
  return mapShared(body, (el) => visitElement(el, judge, behind));
}

/** `items` mapped by `f` — or `items` itself, when `f` gave every item back unchanged. */
function mapShared<T>(items: ReadonlyArray<T>, f: (item: T) => T): ReadonlyArray<T> {
  let out: Array<T> | undefined;
  for (const [i, item] of items.entries()) {
    const next = f(item);
    if (next !== item) out ??= items.slice(0, i);
    out?.push(next);
  }
  return out ?? items;
}

function visitElement(el: BodyElement, judge: Judge, behind: string | undefined): BodyElement {
  if (el.kind === 'paragraph') {
    const paragraph = visitParagraph(el.paragraph, judge, behind);
    return paragraph === el.paragraph ? el : { ...el, paragraph };
  }
  if (el.kind === 'table') {
    const table = visitTable(el.table, judge, behind);
    return table === el.table ? el : { ...el, table };
  }
  if (el.kind === 'shape') {
    const shape = visitShape(el.shape, judge, behind);
    return shape === el.shape ? el : { ...el, shape };
  }
  return el;
}

function visitParagraph(p: Paragraph, judge: Judge, behind: string | undefined): Paragraph {
  const { sheet, rule } = judge;
  const paragraphBehind =
    resolveParagraphProperties(p.properties, sheet).shading?.colorHex ?? behind;
  const runs = mapShared(p.runs, (run) => {
    const resolved = resolveRunProperties(run.properties, p.properties, sheet);
    if (resolved.colorAuto !== true) return run;
    // The run's own shading, never its highlight, even where that shows.
    const under = resolved.shadingColorHex ?? paragraphBehind;
    if (under === undefined || !isDarkBehindAutoText(under, rule)) return run;
    const { colorAuto: _auto, ...stated } = run.properties;
    return { ...run, properties: { ...stated, colorHex: 'FFFFFF' } };
  });
  return runs === p.runs ? p : { ...p, runs };
}

function visitTable(table: Table, judge: Judge, behind: string | undefined): Table {
  const rows = mapShared(table.rows, (row) => {
    const cells = mapShared(row.cells, (cell) => {
      const under = cell.properties.shading?.colorHex ?? behind;
      const content = visitBody(cell.content, judge, under);
      return content === cell.content ? cell : { ...cell, content };
    });
    return cells === row.cells ? row : { ...row, cells };
  });
  return rows === table.rows ? table : { ...table, rows };
}

function visitShape(shape: ShapeBlock, judge: Judge, behind: string | undefined): ShapeBlock {
  // A box with no fill of its own shows what is behind it.
  const under =
    fillGround(shape.fill, judge.rule) ?? (shape.fill.kind === 'none' ? behind : undefined);
  const text = shape.text;
  const isApart = judge.rule === 'libreoffice' && text?.fontRefColorless === true;
  const content = text ? visitBody(text.content, judge, isApart ? undefined : under) : undefined;
  const children = shape.children
    ? mapShared(shape.children, (child) => {
        const next = visitShape(child.shape, judge, under);
        return next === child.shape ? child : { ...child, shape: next };
      })
    : undefined;
  const newText = text && content && content !== text.content ? { ...text, content } : undefined;
  const newChildren = children !== shape.children ? children : undefined;
  if (!newText && !newChildren) return shape;
  return {
    ...shape,
    ...(newText ? { text: newText } : {}),
    ...(newChildren ? { children: newChildren } : {}),
  };
}

/** The one colour a shape's fill is judged by, if it has one. */
function fillGround(fill: ShapeFill, rule: AutoTextColorRule): string | undefined {
  if (rule === 'word') {
    if (fill.kind === 'gradient') return fill.gradient && meanAlong(fill.gradient);
    return fill.kind === 'solid' ? fill.colorHex : undefined;
  }
  if (fill.kind === 'gradient') return fill.gradient && meanOfEnds(fill.gradient);
  if (fill.kind !== 'solid' || fill.colorHex === undefined) return undefined;
  return fill.alpha === undefined ? fill.colorHex : blendHex(fill.colorHex, 'FFFFFF', fill.alpha);
}

/**
 * A gradient's mean colour over its length, the colour of its first stop going
 * on to the start and that of its last to the end; how clear it is counts for
 * nothing (Word for Mac, our probes atw and atx, 25 gradients).
 */
function meanAlong({ stops }: ShapeGradient): string | undefined {
  if (stops.length === 0) return undefined;
  return meanHex(
    stops.map(({ colorHex, offset }, i) => {
      const before = stops[i - 1]?.offset;
      const after = stops[i + 1]?.offset;
      const from = before === undefined ? 0 : (before + offset) / 2;
      const to = after === undefined ? 1 : (offset + after) / 2;
      return [colorHex, to - from] as const;
    }),
  );
}

/**
 * The mean of a gradient's first and last colours, of its first and middle ones
 * where it mirrors itself, as it looks on white at the mean opacity of its ends.
 */
function meanOfEnds({ stops }: ShapeGradient): string | undefined {
  const [first, last] = [stops[0], stops[stops.length - 1]];
  if (!first || !last) return undefined;
  const isMirrored =
    stops.length > 2 &&
    stops.every(({ colorHex, offset }, i) => {
      const other = stops[stops.length - 1 - i]!;
      const middle = (offset + other.offset - first.offset - last.offset) / 2;
      return colorHex === other.colorHex && Math.abs(middle) < 0.005;
    });
  const end = isMirrored ? stops[Math.floor(stops.length / 2)]! : last;
  const mean = blendHex(first.colorHex, end.colorHex, 0.5);
  const opacity = ((first.alpha ?? 1) + (last.alpha ?? 1)) / 2;
  return opacity < 1 ? blendHex(mean, 'FFFFFF', opacity) : mean;
}
