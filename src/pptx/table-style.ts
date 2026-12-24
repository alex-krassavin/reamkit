// §20.1.4.2.24 — the table style a slide table wears.
//
// A slide table states almost nothing about how it looks: its `a:tblPr` names a
// style by GUID and switches on the PARTS of it that apply — a header row,
// banded rows, a first column — and the style itself lives in
// `ppt/tableStyles.xml` as a set of conditional formats. Read without it a
// table is bare text: table_test2's blue header, its banding and every one of
// its rules are the style's (and so are two conference decks in the corpus).
//
// Each part carries `a:tcStyle` (a fill and the four borders) and `a:tcTxStyle`
// (bold, italic, a colour and a face). They compose in the order the spec lists
// them, the nearest last, and the cell's own `a:tcPr` beats all of them.

import type {
  Border,
  BorderStyle,
  CellBorders,
  CellShading,
  CellSweep,
  RunProperties,
  TableCell,
} from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { PoNode } from '@/core/po-helpers';
import type { ShapeGradient } from '@/core/vector';
import type { ThemeLine } from '@/core/drawingml/theme-line';
import { lineOfTheme } from '@/core/drawingml/theme-line';

import { pt } from '@/core/ir';
import { placeholderColors, readColorMods, resolveColorNode } from '@/core/drawingml/colors';
import { fillFromNode } from '@/core/drawingml/fill-parser';
import { drawnGradient, meanOfGradient } from '@/core/drawingml/office-shade';
import { resolveThemeFont } from '@/core/drawingml/theme-parser';
import { poAttr, poChildren, poIntAttr, poIs, poTag, poText } from '@/core/po-helpers';

/** Which conditional parts of a style a table asks for (`a:tblPr` flags). */
export interface TableStyleFlags {
  readonly firstRow: boolean;
  readonly lastRow: boolean;
  readonly firstCol: boolean;
  readonly lastCol: boolean;
  readonly bandRow: boolean;
  readonly bandCol: boolean;
}

/** What one part of a table style says about a cell. */
export interface TableStylePart {
  readonly shadingHex?: string;
  /** The sweep of colours the part is filled with, `shadingHex` its mean. */
  readonly shadingSweep?: CellSweep;
  /**
   * §20.1.2.3.1 — how opaque that shading is, when the part asks for less than
   * all of it. A cell's fill is a layer over the table's background, not over
   * the page, so the two have to be composed rather than each flattened to
   * white on its own.
   */
  readonly shadingAlpha?: number;
  /**
   * The part says `<a:fill><a:noFill/></a:fill>`: the cell keeps no fill of
   * any part under it, where a part that states no fill at all leaves theirs.
   */
  readonly clearsFill?: true;
  readonly borders?: CellBorders;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly colorHex?: string;
  /** The face the part sets its text in: its `a:fontRef`'s theme font, or its `a:font`. */
  readonly typeface?: string;
}

/** Where a cell sits, which decides the parts that reach it. */
export interface CellPosition {
  readonly row: number;
  readonly rowCount: number;
  /** The grid column the cell starts in. */
  readonly col: number;
  readonly colCount: number;
  /** The grid columns and rows it covers, one each unless it spans more. */
  readonly colSpan?: number;
  readonly rowSpan?: number;
}

/** The `a:tblPr` flags, all off unless the table says otherwise. */
export function tableStyleFlags(tblPr: PoNode | undefined): TableStyleFlags {
  const on = (name: string): boolean =>
    tblPr !== undefined && (poAttr(tblPr, name) === '1' || poAttr(tblPr, name) === 'true');
  return {
    firstRow: on('firstRow'),
    lastRow: on('lastRow'),
    firstCol: on('firstCol'),
    lastCol: on('lastCol'),
    bandRow: on('bandRow'),
    bandCol: on('bandCol'),
  };
}

/** The GUID a table names, if it names one (`a:tblPr/a:tableStyleId`). */
export function tableStyleId(tblPr: PoNode | undefined): string | undefined {
  const id = tblPr ? poChildren(tblPr).find((c) => poIs(c, 'a:tableStyleId')) : undefined;
  return id ? poText(id).trim() || undefined : undefined;
}

/** What the deck's theme lends a style that points at it instead of spelling it out. */
export interface TableStyleTheme {
  /** §20.1.4.1.14 `a:fillStyleLst` — the fills an `a:fillRef` indexes. */
  readonly fills?: ReadonlyArray<PoNode>;
  /** §20.1.4.1.21 `a:lnStyleLst` — the lines an `a:lnRef` indexes. */
  readonly lines?: ReadonlyArray<ThemeLine>;
  /** The theme's two faces, which a part's `a:fontRef` names by `major`/`minor`. */
  readonly fonts?: ThemeFonts;
  /** The effects an `a:effectRef` indexes. */
  readonly effects?: ReadonlyArray<PoNode>;
}

/**
 * The style a cell wears, composed from every part that reaches it.
 *
 * @param style  The `a:tblStyle` node.
 * @param flags  Which conditional parts the table asks for.
 * @param at     Where the cell sits.
 * @param colors The deck's colour resolver.
 * @param theme  The theme's style lists, for the parts that point at them.
 * @returns The composed part, empty when the style says nothing.
 */
export function cellStyle(
  style: PoNode,
  flags: TableStyleFlags,
  at: CellPosition,
  colors: ColorResolver,
  theme?: TableStyleTheme,
): TableStylePart {
  // The later ones win: the whole table, then the banding, then the edge
  // columns, then the edge rows. Bands run between the edge rows and columns
  // the table asks for, a column's over a row's, and an edge row keeps the
  // column bands under it: in PowerPoint's own reading of probe i9w, a header
  // whose part states no fill shows the column band, a cell in both bands the
  // column's, and the first and last columns and rows no band of their own.
  const names: Array<string> = ['a:wholeTbl'];
  const endRow = at.row + (at.rowSpan ?? 1) - 1;
  const endCol = at.col + (at.colSpan ?? 1) - 1;
  const inFirstRow = flags.firstRow && at.row === 0;
  const inLastRow = flags.lastRow && endRow === at.rowCount - 1;
  const inFirstCol = flags.firstCol && at.col === 0;
  const inLastCol = flags.lastCol && endCol === at.colCount - 1;
  if (flags.bandRow && !inFirstRow && !inLastRow) {
    names.push(bandName(at.row, flags.firstRow, 'H'));
  }
  if (flags.bandCol && !inFirstCol && !inLastCol) {
    names.push(bandName(at.col, flags.firstCol, 'V'));
  }
  if (inFirstCol) names.push('a:firstCol');
  if (inLastCol) names.push('a:lastCol');
  if (inFirstRow) names.push('a:firstRow');
  if (inLastRow) names.push('a:lastRow');

  // §20.1.4.2.25 `a:tblBg` — the fill the whole TABLE stands on, under every
  // conditional part. The cells tile the table, so it composes as the bottom
  // layer of each one rather than as a shape of its own: bnc480256's style
  // paints its band at 40 % over this, and without it every second row came out
  // white where LibreOffice draws blue.
  const background = tableBackground(style, colors, theme);
  let out: TableStylePart = background;
  for (const name of names) {
    const part = poChildren(style).find((c) => poIs(c, name));
    if (!part) continue;
    const stated = partStyle(part, colors, theme);
    const next = stated.borders
      ? { ...stated, borders: sidesOfCell(stated.borders, name, at) }
      : stated;
    // Borders compose side by side, as a cell's own do over the style: the
    // header row of Medium Style 2 states only its thick bottom, and keeps the
    // whole table's sides and the rules between its columns. PowerPoint reads
    // them back on every header cell (probe i6b: 1 pt white left, right and
    // top, 3 pt white bottom); replaced whole, the header lost its column rules.
    const borders =
      out.borders && next.borders ? { borders: { ...out.borders, ...next.borders } } : {};
    // A cell has one fill, the last part's that states one, over the table's
    // background alone: i9w's band at half strength reads back as itself, not
    // laid over the band or the whole table's fill beneath it.
    const {
      shadingHex: _under,
      shadingSweep: _sweep,
      shadingAlpha: _alpha,
      clearsFill: _clear,
      ...kept
    } = out;
    const under = next.clearsFill ? background : next.shadingHex !== undefined ? {} : out;
    out = {
      ...kept,
      ...(under.shadingHex !== undefined ? { shadingHex: under.shadingHex } : {}),
      ...(under.shadingSweep ? { shadingSweep: under.shadingSweep } : {}),
      ...next,
      ...borders,
      ...overFill(background, next),
    };
  }
  const { shadingAlpha: _drop, clearsFill: _cleared, ...flat } = out;
  return flat;
}

/**
 * §20.1.4.2.x — a part's rules are those of the AREA it covers, each side the
 * cell stands on: `a:left`, `a:right`, `a:top` and `a:bottom` at that area's
 * edges, `a:insideV` and `a:insideH` between the cells within it. The whole
 * table is one area, an edge row or a banded row spans the table's width, and
 * an edge column or a banded column its height.
 *
 * Handed every cell its part's four outer sides, Medium Style 1 drew a rule
 * between every two columns and Light Style 1 - Accent 1 one under every row,
 * where PowerPoint draws neither (probes i9t, i9u).
 *
 * @param borders The part's rules.
 * @param name    The part, as `cellStyle` names it.
 * @param at      Where the cell sits.
 * @returns The rules on the cell's own four sides.
 */
function sidesOfCell(borders: CellBorders, name: string, at: CellPosition): CellBorders {
  const across = name === 'a:firstRow' || name === 'a:lastRow' || name.endsWith('H');
  const down = name === 'a:firstCol' || name === 'a:lastCol' || name.endsWith('V');
  const top = across || at.row === 0;
  const bottom = across || at.row + (at.rowSpan ?? 1) === at.rowCount;
  const left = down || at.col === 0;
  const right = down || at.col + (at.colSpan ?? 1) === at.colCount;
  const out: { -readonly [K in keyof CellBorders]?: Border } = {};
  const put = (side: 'top' | 'bottom' | 'left' | 'right', rule: Border | undefined): void => {
    if (rule) out[side] = rule;
  };
  put('top', top ? borders.top : borders.insideH);
  put('bottom', bottom ? borders.bottom : borders.insideH);
  put('left', left ? borders.left : borders.insideV);
  put('right', right ? borders.right : borders.insideV);
  return out;
}

/**
 * A part's fill laid OVER what is already under it.
 *
 * A colour resolves flattened against the page, because that is what a shape's
 * fill sits on; a table cell's sits on the table's background. Undoing the one
 * and redoing the other needs only the alpha: bnc480256's banding is `accent1`
 * at 40% over a background the theme's gradient makes pale, and taken against
 * white instead it came out as the flat accent with every second row white.
 */
function overFill(ground: TableStylePart, part: TableStylePart): TableStylePart {
  const a = part.shadingAlpha;
  const flat = rgb(part.shadingHex ?? '');
  if (a === undefined || a >= 1 || !flat || part.shadingSweep) return {};
  const over = (under: string): string => {
    const back = rgb(under);
    // `flat = c·a + 1·(1 − a)`, so over `back` it is `flat − (1 − a)·(1 − back)`.
    return back ? toHex(flat.map((v, i) => v - (1 - a) * (1 - back[i]!))) : under;
  };
  const { shadingHex, shadingSweep: sweep } = ground;
  if (!sweep) return shadingHex === undefined ? {} : { shadingHex: over(shadingHex) };
  // Over a sweep of colours it is one itself: each of them seen through the part.
  const gradient = drawnGradient(sweep.gradient);
  const stops = gradient.stops.map((stop) => ({ ...stop, colorHex: over(stop.colorHex) }));
  return {
    shadingHex: over(shadingHex ?? 'FFFFFF'),
    shadingSweep: {
      ...sweep,
      gradient: { ...gradient, stops },
      ...(sweep.libreOffice !== undefined ? { libreOffice: over(sweep.libreOffice) } : {}),
    },
  };
}

// §20.1.2.3.1 — the opacity a fill's colour asks for, 1 when it asks for none.
function alphaOf(fill: PoNode): number {
  const walk = (node: PoNode): number | undefined => {
    for (const child of poChildren(node)) {
      if (poIs(child, 'a:alpha')) {
        const v = poIntAttr(child, 'val');
        if (v !== undefined) return Math.max(0, Math.min(1, v / 100000));
      }
      const deeper = walk(child);
      if (deeper !== undefined) return deeper;
    }
    return undefined;
  };
  return walk(fill) ?? 1;
}

function rgb(h: string): Array<number> | undefined {
  const m = /^([0-9A-Fa-f]{2})([0-9A-Fa-f]{2})([0-9A-Fa-f]{2})$/u.exec(h);
  return m ? [1, 2, 3].map((i) => parseInt(m[i] ?? '0', 16) / 255) : undefined;
}

function toHex(v: ReadonlyArray<number>): string {
  return v
    .map((c) =>
      Math.round(Math.max(0, Math.min(1, c)) * 255)
        .toString(16)
        .padStart(2, '0')
        .toUpperCase(),
    )
    .join('');
}

/**
 * §20.1.4.2.25 `a:tblBg` — the fill of the ground a table stands on, `a:fill` or
 * the theme's one that `a:fillRef` names. The ground is as large as the table,
 * and so is a sweep of colours on it: the thumbnail PowerPoint left in
 * bnc480256.pptx. LibreOffice paints one of the colours.
 */
function tableBackground(
  style: PoNode,
  colors: ColorResolver,
  theme?: TableStyleTheme,
): TableStylePart {
  const bg = poChildren(style).find((c) => poIs(c, 'a:tblBg'));
  const child = (tag: string): PoNode | undefined => poChildren(bg).find((c) => poIs(c, tag));
  const ground =
    bg && (cellFill(child('a:fill'), colors) ?? refFill(child('a:fillRef'), colors, theme));
  if (!ground) return {};
  const { shadingHex, shadingSweep: sweep } = ground;
  return {
    ...(shadingHex !== undefined ? { shadingHex } : {}),
    ...(sweep
      ? { shadingSweep: { ...sweep, overTable: true, libreOffice: soleColor(sweep.gradient) } }
      : {}),
  };
}

/**
 * The colour LibreOffice takes of a gradient it does not draw: the second of
 * three stops or more, the first of two (our decks of 2, 3 and 5 stops, and
 * bnc480256.pptx).
 */
const soleColor = ({ stops }: ShapeGradient): string =>
  (stops.length > 2 ? stops[1]! : stops[0]!).colorHex;

/** What a cell is filled with, before the parts of its style are laid together. */
type CellFill = Pick<TableStylePart, 'shadingHex' | 'shadingAlpha' | 'shadingSweep'>;

/**
 * The fill a cell, a part of a style or a table states in place.
 *
 * @param node   What holds the fill: `a:tcPr`, `a:tblPr` or a style's `a:fill`.
 * @param colors The deck's colour resolver.
 * @returns The fill, `undefined` where none is stated that can be drawn.
 */
export function cellFill(node: PoNode | undefined, colors: ColorResolver): CellFill | undefined {
  for (const child of node ? poChildren(node) : []) {
    const fill = fillOf(child, colors);
    if (fill) return fill;
  }
  return undefined;
}

/** One colour, a sweep of them, or a pattern, which comes to the one colour its ink makes. */
function fillOf(stated: PoNode, colors: ColorResolver): CellFill | undefined {
  if (poIs(stated, 'a:solidFill')) {
    const shadingHex = colorOf(stated, colors);
    const alpha = alphaOf(stated);
    return shadingHex === undefined
      ? undefined
      : { shadingHex, ...(alpha < 1 ? { shadingAlpha: alpha } : {}) };
  }
  const { gradient, colorHex } = fillFromNode(stated, colors) ?? {};
  if (!gradient) return colorHex === undefined ? undefined : { shadingHex: colorHex };
  return {
    shadingHex: meanOfGradient(gradient) ?? gradient.stops[0]!.colorHex,
    shadingSweep: { gradient },
  };
}

/**
 * `a:fillRef` — a fill named by its place in the theme's list, with the colour
 * to put wherever that fill says `phClr`. A picture there is not drawn: the
 * reference's own colour stands for it.
 */
function refFill(
  ref: PoNode | undefined,
  colors: ColorResolver,
  theme?: TableStyleTheme,
): CellFill | undefined {
  if (!ref) return undefined;
  const own = colorOf(ref, colors);
  const bare = own === undefined ? undefined : { shadingHex: own };
  const idx = poIntAttr(ref, 'idx');
  const slot = idx !== undefined && idx > 0 ? theme?.fills?.[idx - 1] : undefined;
  if (!slot) return bare;
  // A slot writes its colours as `phClr`, the placeholder the reference fills
  // in, and it carries its OWN transforms over that: the Office theme's second
  // and third slots are gradients of `tint`/`shade` and `satMod`, and read as
  // the bare reference colour a table background came out the flat
  // accent where both references draw a wash of it.
  const named = own === undefined ? colors : placeholderColors(colors, own);
  // The slot IS the fill, not a wrapper round one.
  return fillOf(slot, named) ?? bare;
}

// Bands count from the first row/column that is NOT an edge one, so a table
// with a header starts its first band on the row below it.
function bandName(index: number, edge: boolean, axis: 'H' | 'V'): string {
  const i = edge ? index - 1 : index;
  return i % 2 === 0 ? `a:band1${axis}` : `a:band2${axis}`;
}

function partStyle(part: PoNode, colors: ColorResolver, theme?: TableStyleTheme): TableStylePart {
  const tcStyle = poChildren(part).find((c) => poIs(c, 'a:tcStyle'));
  const txStyle = poChildren(part).find((c) => poIs(c, 'a:tcTxStyle'));
  const fill = tcStyle ? poChildren(tcStyle).find((c) => poIs(c, 'a:fill')) : undefined;
  // A part names its fill in place or by its slot in the theme, as the table's
  // background does: the header of Light Style 2 says `<a:fillRef idx="1">`
  // with its accent, and read only in place it came out white under the
  // style's white text.
  const ref = tcStyle && !fill ? poChildren(tcStyle).find((c) => poIs(c, 'a:fillRef')) : undefined;
  // LibreOffice leaves bare what a part fills with the theme's sweep of colours.
  const named = refFill(ref, colors, theme);
  const shading =
    named?.shadingSweep === undefined
      ? (cellFill(fill, colors) ?? named)
      : { ...named, shadingSweep: { ...named.shadingSweep, libreOffice: 'none' } };
  const clearsFill = fill !== undefined && poChildren(fill).some((c) => poIs(c, 'a:noFill'));
  const bdr = tcStyle ? poChildren(tcStyle).find((c) => poIs(c, 'a:tcBdr')) : undefined;
  const borders = bdr ? partBorders(bdr, colors, theme) : undefined;
  const on = (name: string): boolean => poAttr(txStyle, name) === 'on';
  const colorHex = txStyle ? textColor(txStyle, colors) : undefined;
  const typeface = txStyle ? textFace(txStyle, theme?.fonts) : undefined;
  return {
    ...shading,
    ...(clearsFill ? { clearsFill: true as const } : {}),
    ...(borders ? { borders } : {}),
    ...(txStyle && on('b') ? { bold: true } : {}),
    ...(txStyle && on('i') ? { italic: true } : {}),
    ...(colorHex ? { colorHex } : {}),
    ...(typeface ? { typeface } : {}),
  };
}

/**
 * §20.1.4.2.30 `a:tcTxStyle` — the colour a part writes its text in.
 *
 * The style's own colour, a child of `a:tcTxStyle`, before the one its
 * `a:fontRef` (§20.1.4.2.14) carries: every part of Medium Style 2 says
 * `<a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef>` and then its
 * own colour, `lt1` in the header. PowerPoint writes that header white (probe
 * i6b); taken first in the document, the reference's black won it.
 */
function textColor(txStyle: PoNode, colors: ColorResolver): string | undefined {
  for (const child of poChildren(txStyle)) {
    const hex = resolveColorNode(child, colors);
    if (hex !== undefined) return hex;
  }
  const ref = poChildren(txStyle).find((c) => poIs(c, 'a:fontRef'));
  return ref ? colorOf(ref, colors) : undefined;
}

/**
 * The face a part, or a shape's style, sets its text in: `a:fontRef@idx` names one of the theme's two
 * (`none` neither), `a:font` spells one out by its Latin typeface. PowerPoint
 * sets a cell in it over a face the master's text style names (probe i6c:
 * Calibri, the minor font, where otherStyle says Georgia).
 */
export function textFace(txStyle: PoNode, fonts: ThemeFonts | undefined): string | undefined {
  const ref = poChildren(txStyle).find((c) => poIs(c, 'a:fontRef'));
  const idx = ref ? poAttr(ref, 'idx') : undefined;
  if (idx === 'major' || idx === 'minor') return fonts?.[idx].latin || undefined;
  const font = poChildren(txStyle).find((c) => poIs(c, 'a:font'));
  const latin = font ? poChildren(font).find((c) => poIs(c, 'a:latin')) : undefined;
  return (
    resolveThemeFont(latin ? poAttr(latin, 'typeface')?.trim() : undefined, fonts) || undefined
  );
}

/**
 * The run properties a part gives the text of a cell: what the cell's own runs
 * state is laid over them, and they over the master's text style.
 *
 * @param part The cell's composed part.
 * @returns Its bold, italic, colour and face, as run properties.
 */
export function cellTextProps(part: TableStylePart): RunProperties {
  return {
    ...(part.bold === true ? { bold: true } : {}),
    ...(part.italic === true ? { italic: true } : {}),
    ...(part.colorHex !== undefined ? { colorHex: part.colorHex } : {}),
    ...(part.typeface !== undefined
      ? { fontFamily: { ascii: part.typeface, hAnsi: part.typeface } }
      : {}),
  };
}

const SIDES: ReadonlyArray<readonly [string, keyof CellBorders]> = [
  ['a:left', 'left'],
  ['a:right', 'right'],
  ['a:top', 'top'],
  ['a:bottom', 'bottom'],
  ['a:insideH', 'insideH'],
  ['a:insideV', 'insideV'],
];

function partBorders(
  bdr: PoNode,
  colors: ColorResolver,
  theme?: TableStyleTheme,
): CellBorders | undefined {
  const out: { -readonly [K in keyof CellBorders]?: Border } = {};
  for (const [tag, side] of SIDES) {
    const holder = poChildren(bdr).find((c) => poIs(c, tag));
    const ln = holder ? poChildren(holder).find((c) => poIs(c, 'a:ln')) : undefined;
    if (ln) {
      out[side] = lineBorder(ln, colors);
      continue;
    }
    // §20.1.4.2.19 — a side may point at the theme's line style list instead of
    // spelling the rule out: the reference carries the colour, the slot the
    // width. Every rule of bnc480256's table is written this way, and read as
    // "no line" the table came out with none at all.
    const border = refBorder(
      holder ? poChildren(holder).find((c) => poIs(c, 'a:lnRef')) : undefined,
      colors,
      theme,
    );
    if (border) out[side] = border;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

function refBorder(
  ref: PoNode | undefined,
  colors: ColorResolver,
  theme?: TableStyleTheme,
): Border | undefined {
  if (!ref || poAttr(ref, 'idx') === '0') return undefined;
  const colorHex = colorOf(ref, colors);
  if (colorHex === undefined) return undefined;
  const { width } = lineOfTheme(ref, colorHex, theme?.lines);
  return { style: 'single', colorHex, width };
}

/**
 * `a:prstDash` → the pattern a writer can spell, and the dashes Office draws:
 * on and off, alternately from a dash, in widths of the rule. Excel's PDF of
 * our probe x8d (every preset at 1 pt and at 4 pt, `cap="flat"`) strokes each
 * of them so, the same multiples at both widths, from the line's own start.
 * Unread, tableBorderLineStyle.pptx's nine patterned cells were all solid.
 */
const PRESET_DASHES: ReadonlyMap<string, readonly [BorderStyle, ReadonlyArray<number>]> = new Map([
  ['dot', ['dotted', [1, 3]]],
  ['dash', ['dashed', [4, 3]]],
  ['lgDash', ['dashed', [8, 3]]],
  ['dashDot', ['dashDot', [4, 3, 1, 3]]],
  ['lgDashDot', ['dashDot', [8, 3, 1, 3]]],
  ['lgDashDotDot', ['dashDotDot', [8, 3, 1, 3, 1, 3]]],
  ['sysDash', ['dashed', [3, 1]]],
  ['sysDot', ['dotted', [1, 1]]],
  ['sysDashDot', ['dashDot', [3, 1, 1, 1]]],
  ['sysDashDotDot', ['dashDotDot', [3, 1, 1, 1, 1, 1]]],
]);

/**
 * §20.1.2.1 `a:ln` → the rule it draws on one side of a cell.
 *
 * Shared with the cell's OWN `a:lnL`/`a:lnR`/`a:lnT`/`a:lnB`, which are the
 * same element under a different name.
 *
 * @param ln     The line node.
 * @param colors The deck's colour resolver.
 * @returns The border, `none` when the line is one that draws nothing.
 */
export function lineBorder(ln: PoNode, colors: ColorResolver): Border {
  // An `a:noFill` outline is a border that is REMOVED, not one that is drawn —
  // and so is a colour at zero alpha: tdf164936's left rule is `2670C9` with
  // `<a:alpha val="0"/>`, and the cell has three sides, not four.
  if (poChildren(ln).some((c) => poIs(c, 'a:noFill')) || isTransparent(ln)) {
    return { style: 'none' };
  }
  const colorHex = colorOf(ln, colors);
  const w = poIntAttr(ln, 'w');
  const prst = poChildren(ln).find((c) => poIs(c, 'a:prstDash'));
  const dash = prst ? PRESET_DASHES.get(poAttr(prst, 'val') ?? '') : undefined;
  // §20.1.10.15 ST_CompoundLine `dbl` — two lines of the rule's width between
  // them: PowerPoint reads Medium Style 1's 4 pt rule over the last row back as
  // a "thin thin" line (probes i9u, i9v), which we drew as one solid bar.
  const double = !dash && poAttr(ln, 'cmpd') === 'dbl';
  return {
    style: dash?.[0] ?? (double ? 'double' : 'single'),
    ...(dash ? { dashWidths: dash[1] } : {}),
    ...(colorHex ? { colorHex } : {}),
    // §20.1.2.1 — `@w` is EMU, and a border's width is points.
    ...(w !== undefined ? { width: pt(Math.max(0.25, w / 12700)) } : {}),
  };
}

function isTransparent(ln: PoNode): boolean {
  const fill = poChildren(ln).find((c) => poIs(c, 'a:solidFill'));
  const color = fill ? poChildren(fill).find((c) => poTag(c) !== undefined) : undefined;
  const alpha = color ? readColorMods(color).find((m) => m.kind === 'alpha') : undefined;
  return alpha !== undefined && alpha.val <= 0.001;
}

/** The same part with the style's fill dropped, for a cell that says `a:noFill`. */
export function withoutFill(part: TableStylePart): TableStylePart {
  const { shadingHex: _fill, shadingSweep: _sweep, ...rest } = part;
  return rest;
}

// The first colour anywhere under a node — a fill, an outline and a text style
// all wrap theirs the same way.
function colorOf(node: PoNode, colors: ColorResolver): string | undefined {
  for (const child of poChildren(node)) {
    const hex = resolveColorNode(child, colors);
    if (hex !== undefined) return hex;
    const deeper = poTag(child) !== undefined ? colorOf(child, colors) : undefined;
    if (deeper !== undefined) return deeper;
  }
  return undefined;
}

/** What a cell is filled with, as the document has it. */
export const cellShading = (
  fill: Pick<TableStylePart, 'shadingHex' | 'shadingSweep'>,
): CellShading => ({
  colorHex: fill.shadingHex ?? 'FFFFFF',
  ...(fill.shadingSweep ? { sweep: fill.shadingSweep } : {}),
});

/**
 * A cell with the style's fill and borders filled in under its own. Its text
 * takes the style's run properties as it is read (see {@link cellTextProps}).
 */
export function withCellStyle(cell: TableCell, part: TableStylePart): TableCell {
  // Borders compose SIDE BY SIDE: a cell that states only its bottom rule keeps
  // the style's other three, which a whole-object override would throw away.
  const borders =
    part.borders || cell.properties.borders
      ? { ...part.borders, ...cell.properties.borders }
      : undefined;
  return {
    ...cell,
    properties: {
      ...(part.shadingHex !== undefined ? { shading: cellShading(part) } : {}),
      ...cell.properties,
      ...(borders ? { borders } : {}),
    },
  };
}
