// ECMA-376 Part 1 §18.8 — `xl/styles.xml` of a written workbook: the tables its
// cells, its rules and its table styles point into.

import type {
  Dxf,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxCellStyle,
  XlsxCellXf,
  XlsxFill,
  XlsxFont,
  XlsxStyles,
  XlsxTableStyle,
} from '@/core/spreadsheet-model';
import type { WorkbookColors } from '@/excel/styles-parser';

import { openElement } from '@/core/opc';
import { workbookColorHex } from '@/excel/styles-parser';
import {
  StoredElements,
  extensionsXml,
  knownElement,
  vocabulary,
} from '@/excel/writer/stored-elements';
import { spelledName } from '@/excel/writer/table-names';
import { MAIN_NS, XML_DECL, escapeAttr } from '@/excel/writer/xml';
import { underlineXml } from '@/excel/underline';

/** §18.8.30 — the first number a format of the workbook's own may have. */
const FIRST_OWN_FORMAT = 164;

const PLAIN: XlsxCellXf = { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 };

// §18.8 has at least one of each, and a cell that names none means the first.
const orPlain = <T>(all: ReadonlyArray<T>, plain: T): ReadonlyArray<T> =>
  all.length > 0 ? all : [plain];

/**
 * The numbers a rule's number formats go by. §18.8.14 states such a format
 * whole, and the table of the cells' own has no need of it: the number is only
 * not to be another format's.
 *
 * @param styles The workbook's styles.
 * @returns The number of a format, the same for the same one.
 */
export function formatNumbers(styles: XlsxStyles): (code: string) => number {
  const numFmts = new Map(styles.numFmts);
  return (code) => {
    for (const [id, own] of numFmts) if (own === code) return id;
    const id = Math.max(FIRST_OWN_FORMAT - 1, ...numFmts.keys()) + 1;
    numFmts.set(id, code);
    return id;
  };
}

/**
 * Write the style table.
 *
 * @param styles   The workbook's styles.
 * @param inline   The formats its rules carry themselves (Office 2010's do),
 *                 which follow the workbook's own in the table.
 * @param formatId See {@link formatNumbers}.
 * @param colors   What a colour of the written workbook can point at.
 * @returns The part's XML; undefined for a workbook that has no styles at all,
 *          which Excel gives its own.
 */
export function stylesXml(
  styles: XlsxStyles,
  inline: ReadonlyArray<Dxf>,
  formatId: (code: string) => number,
  colors: WorkbookColors,
): string | undefined {
  const { numFmts } = styles;
  const said =
    numFmts.size +
    styles.fonts.length +
    styles.fills.length +
    styles.borders.length +
    styles.cellXfs.length +
    (styles.dxfs?.length ?? 0) +
    (styles.tableStyles?.size ?? 0) +
    inline.length;
  if (said === 0 && !styles.palette) return undefined;
  const dxfs = [...(styles.dxfs ?? []), ...inline].map((d) => dxfXml(d, formatId, colors));
  const list = (tag: string, items: ReadonlyArray<string>): string =>
    `<${tag} count="${items.length}">${items.join('')}</${tag}>`;
  const { named, xfIdOf } = namedOf(styles);
  const formats = named
    .map(({ xf }, i) => ({ xf, xfId: xfIdOf(i) }))
    .sort((a, b) => a.xfId - b.xfId);
  return (
    XML_DECL +
    `<styleSheet xmlns="${MAIN_NS}">` +
    (numFmts.size > 0
      ? list(
          'numFmts',
          [...numFmts].map(([id, code]) => numFmtXml(id, code)),
        )
      : '') +
    list(
      'fonts',
      orPlain(styles.fonts, { sizePt: 11, name: 'Calibri' }).map(
        (f) => `<font>${fontXml(f, colors)}</font>`,
      ),
    ) +
    list(
      'fills',
      orPlain(styles.fills, { patternType: 'none' }).map(
        (f) => `<fill>${patternFillXml(f)}</fill>`,
      ),
    ) +
    list(
      'borders',
      orPlain(styles.borders, {}).map((b) => borderXml(b)),
    ) +
    list(
      'cellStyleXfs',
      formats.map(({ xf }) => xfXml(xf)),
    ) +
    list(
      'cellXfs',
      orPlain(styles.cellXfs, PLAIN).map((xf) => {
        const xfId = xfIdOf(xf.cellStyle);
        return xfXml(xf, xfId, named.length > 1 ? formats[xfId]!.xf : undefined);
      }),
    ) +
    list(
      'cellStyles',
      named.map((style, i) => cellStyleXml(style, xfIdOf(i))),
    ) +
    (dxfs.length > 0 ? list('dxfs', dxfs) : '') +
    tableStylesXml(styles.tableStyles) +
    paletteXml(styles.palette) +
    '</styleSheet>'
  );
}

/** §18.8.39 — what a style table is made of, in this order; its extensions follow. */
const TABLES = [
  'numFmts',
  'fonts',
  'fills',
  'borders',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'tableStyles',
  'colors',
];

const COLOR = 'auto indexed rgb theme tint';
/** §18.8 — the elements of the tables and their attributes. */
const STYLE_WORDS = vocabulary({
  numFmts: 'count',
  numFmt: 'numFmtId formatCode',
  fonts: 'count',
  font: '',
  ...Object.fromEntries(
    'b i strike condense extend outline shadow u vertAlign scheme sz name charset family'
      .split(' ')
      .map((name) => [name, 'val']),
  ),
  color: COLOR,
  fills: 'count',
  fill: '',
  patternFill: 'patternType',
  fgColor: COLOR,
  bgColor: COLOR,
  gradientFill: 'type degree left right top bottom',
  stop: 'position',
  borders: 'count',
  border: 'diagonalUp diagonalDown outline',
  ...Object.fromEntries(
    'left right top bottom start end diagonal vertical horizontal'
      .split(' ')
      .map((name) => [name, 'style']),
  ),
  cellStyleXfs: 'count',
  cellXfs: 'count',
  xf:
    'numFmtId fontId fillId borderId xfId quotePrefix pivotButton applyNumberFormat applyFont ' +
    'applyFill applyBorder applyAlignment applyProtection',
  alignment:
    'horizontal vertical textRotation wrapText indent relativeIndent justifyLastLine shrinkToFit ' +
    'readingOrder',
  protection: 'locked hidden',
  cellStyles: 'count',
  cellStyle: 'name xfId builtinId iLevel hidden customBuiltin',
  dxfs: 'count',
  dxf: '',
  tableStyles: 'count defaultTableStyle defaultPivotStyle',
  tableStyle: 'name pivot table count',
  tableStyleElement: 'type size dxfId',
  colors: '',
  indexedColors: '',
  mruColors: '',
  rgbColor: 'rgb',
});

/** The extensions of a style table that go back: the styles of slicers and of timelines. */
const STYLE_EXTENSIONS = new Set([
  '{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}',
  '{9260A510-F301-46a8-8635-F512D64BE5F5}',
]);

/**
 * The style table as the file had it, which says more of it than the tree does: the
 * names of the cell styles, a colour by its place in the theme, a gradient.
 *
 * @param part     The part.
 * @param styles   What was read of it.
 * @param inline   See {@link stylesXml}.
 * @param formatId See {@link formatNumbers}.
 * @param colors   See {@link stylesXml}.
 * @returns The part's XML; undefined where the numbers the cells and the rules go by
 *          are not those of the part, or where it holds what no style table can.
 */
export function storedStylesXml(
  part: Uint8Array,
  styles: XlsxStyles,
  inline: ReadonlyArray<Dxf>,
  formatId: (code: string) => number,
  colors: WorkbookColors,
): string | undefined {
  const stored = new StoredElements(part);
  const tables = new Map<string, string>();
  for (const name of stored.names) {
    if (name === 'extLst') continue;
    const xml = TABLES.includes(name) ? knownElement(stored.element(name), STYLE_WORDS) : undefined;
    if (xml === undefined) return undefined;
    // Some programs leave the alpha of a colour out, which §18.18.86 has no form for.
    tables.set(name, xml.replace(/(\srgb=["'])(?=[0-9A-Fa-f]{6}["'])/g, '$1FF'));
  }
  const inTable = (name: string): ReadonlyArray<string> =>
    openElement(tables.get(name) ?? '')?.children.map(({ xml }) => xml) ?? [];
  const formats = inTable('dxfs');
  if (
    styles.cellXfs.length === 0 ||
    inTable('cellXfs').length !== styles.cellXfs.length ||
    formats.length !== (styles.dxfs?.length ?? 0)
  ) {
    return undefined;
  }
  if (inline.length > 0) {
    // The part may call its elements by a prefix, so each of these says whose it is.
    const own = inline.map((dxf) =>
      dxfXml(dxf, formatId, colors).replace('<dxf', `<dxf xmlns="${MAIN_NS}"`),
    );
    const all = [...formats, ...own];
    tables.set('dxfs', `<dxfs count="${all.length}">${all.join('')}</dxfs>`);
  }
  return (
    XML_DECL +
    `<styleSheet xmlns="${MAIN_NS}"${stored.namespaces}>` +
    TABLES.map((name) => tables.get(name) ?? '').join('') +
    extensionsXml(stored.element('extLst'), STYLE_EXTENSIONS) +
    '</styleSheet>'
  );
}

/**
 * What a style table says that the tree does not, for a workbook that is written with
 * the tree's.
 *
 * @param part The part as the file had it.
 * @returns What goes with it, in words.
 */
export function leftOfStyles(part: Uint8Array): ReadonlyArray<string> {
  const stored = new StoredElements(part);
  const has = (table: string, what: RegExp): boolean => what.test(stored.element(table));
  return [
    ...(has('fills', /<(?:[\w.-]+:)?gradientFill[\s/>]/) ? ['fills of more than one colour'] : []),
  ];
}

/** §18.8.27 — how many colours a palette has, before those of the system. */
const PALETTE_SIZE = 64;

function paletteXml(palette: ReadonlyArray<string> | undefined): string {
  if (!palette) return '';
  const colors = palette.slice(0, PALETTE_SIZE).map((hex) => `<rgbColor rgb="00${hex}"/>`);
  return `<colors><indexedColors>${colors.join('')}</indexedColors></colors>`;
}

function numFmtXml(id: number, code: string): string {
  return `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`;
}

/**
 * §18.8.22 — a font's own properties. A rule's font (§18.8.14) says what it
 * changes, so "not bold" is stated there; a cell's says it by saying nothing.
 */
function fontXml(f: XlsxFont, colors: WorkbookColors, rule = false): string {
  const toggle = (tag: string, on: boolean | undefined): string =>
    on ? `<${tag}/>` : on === false && rule ? `<${tag} val="0"/>` : '';
  return (
    toggle('b', f.bold) +
    toggle('i', f.italic) +
    toggle('strike', f.strike) +
    (f.underline === false && rule ? '<u val="none"/>' : underlineXml(f)) +
    (f.vertAlign ? `<vertAlign val="${f.vertAlign}"/>` : '') +
    (f.sizePt !== undefined ? `<sz val="${f.sizePt}"/>` : '') +
    fontColorXml(f, colors) +
    (f.name ? `<name val="${escapeAttr(f.name)}"/>` : '') +
    (f.family !== undefined ? `<family val="${f.family}"/>` : '') +
    (f.charset !== undefined ? `<charset val="${f.charset}"/>` : '') +
    (f.scheme ? `<scheme val="${f.scheme}"/>` : '')
  );
}

// §18.8.3 — a font's colour as the workbook named it, wherever that name still
// comes to the colour the font has: Excel lets a table style colour the text of
// a cell that names its colour as the Normal style does (XlsxFont.colorRef),
// and another theme colours only what was named by the theme.
export function fontColorXml(
  f: Pick<XlsxFont, 'colorHex' | 'colorRef'>,
  colors: WorkbookColors,
): string {
  const [kind, value = '', tint = '0'] = f.colorRef?.split(':') ?? [];
  if (kind === 'auto' && f.colorHex === undefined) return '<color auto="1"/>';
  if (kind === 'theme' || kind === 'indexed' || kind === 'rgb') {
    const named = { [`@_${kind}`]: value, '@_tint': tint };
    // …to none at all, too: index 81 is whatever the system writes its hints in.
    if (workbookColorHex(named, colors) === f.colorHex) {
      const shade = Number(tint) === 0 ? '' : ` tint="${escapeAttr(tint)}"`;
      const stated = kind === 'rgb' ? value.padStart(8, 'F') : value;
      return `<color ${kind}="${escapeAttr(stated)}"${shade}/>`;
    }
  }
  return f.colorHex ? `<color rgb="FF${f.colorHex}"/>` : '';
}

function patternFillXml(f: XlsxFill): string {
  const inner =
    (f.fgColorHex ? `<fgColor rgb="FF${f.fgColorHex}"/>` : '') +
    (f.bgColorHex ? `<bgColor rgb="FF${f.bgColorHex}"/>` : '');
  return `<patternFill${f.patternType ? ` patternType="${f.patternType}"` : ''}>${inner}</patternFill>`;
}

// A rule's border has only the sides it rules: one it names and leaves empty is
// one it takes away.
function borderXml(b: XlsxBorder, rule = false): string {
  const diag = b.diagonal
    ? `${b.diagonalUp ? ' diagonalUp="1"' : ''}${b.diagonalDown ? ' diagonalDown="1"' : ''}`
    : '';
  const edge = (name: 'left' | 'right' | 'top' | 'bottom' | 'diagonal'): string =>
    rule && !b[name]?.style ? '' : edgeXml(name, b[name]);
  return (
    `<border${diag}>${edge('left')}${edge('right')}${edge('top')}${edge('bottom')}${edge('diagonal')}` +
    // The lines between the cells, which only a rule's or a table style's has.
    (b.vertical ? edgeXml('vertical', b.vertical) : '') +
    (b.horizontal ? edgeXml('horizontal', b.horizontal) : '') +
    '</border>'
  );
}

function edgeXml(name: string, edge: XlsxBorderEdge | undefined): string {
  if (!edge?.style) return `<${name}/>`;
  const color = edge.colorHex ? `<color rgb="FF${edge.colorHex}"/>` : '';
  return `<${name} style="${edge.style}">${color}</${name}>`;
}

/** §18.8.7 — the style of a cell that has no other. */
const NORMAL: XlsxCellStyle = { name: 'Normal', xf: PLAIN, builtinId: 0 };

/**
 * The styles of a workbook that have a name, and the place the format of each has among
 * theirs. Normal is one of them always, and its format is the first, as in every file of
 * Excel's. (Its files repeat a name at times, dozens of `Followed Hyperlink`.)
 */
function namedOf({ cellStyles = [] }: XlsxStyles): {
  readonly named: ReadonlyArray<XlsxCellStyle>;
  /** §18.8.9 `xfId` of the style at an index; Normal's for none and for one there is not. */
  readonly xfIdOf: (style: number | undefined) => number;
} {
  const isNormal = ({ builtinId, name }: XlsxCellStyle): boolean =>
    (builtinId ?? (name.toLowerCase() === 'normal' ? 0 : undefined)) === 0;
  const at = cellStyles.findIndex(isNormal);
  const normal = at < 0 ? cellStyles.length : at;
  const named = at < 0 ? [...cellStyles, NORMAL] : cellStyles;
  const xfIdOf = (style = normal): number =>
    style === normal || !named[style] ? 0 : style < normal ? style + 1 : style;
  return { named, xfIdOf };
}

function cellStyleXml(style: XlsxCellStyle, xfId: number): string {
  const { name, builtinId, outlineLevel, hidden, customBuiltin } = style;
  return (
    `<cellStyle name="${escapeAttr(spelledName(name))}" xfId="${xfId}"` +
    (builtinId === undefined ? '' : ` builtinId="${builtinId}"`) +
    (outlineLevel === undefined ? '' : ` iLevel="${outlineLevel}"`) +
    (hidden ? ' hidden="1"' : '') +
    (customBuiltin ? ' customBuiltin="1"' : '') +
    '/>'
  );
}

/**
 * A format of a cell or, without the last two, of a style.
 *
 * @param xf   The format.
 * @param xfId The place of the format of the style a cell is in.
 * @param of   That format. What is not as there is marked as the cell's own, for Excel
 *             changes the rest with the style.
 * @returns The element.
 */
function xfXml(xf: XlsxCellXf, xfId?: number, of?: XlsxCellXf): string {
  const apply = (name: string, value: boolean | undefined): string =>
    value !== undefined ? ` ${name}="${value ? '1' : '0'}"` : '';
  const differs = (stated: boolean | undefined, is: unknown, was: unknown): boolean | undefined =>
    stated ?? (of && JSON.stringify(is) !== JSON.stringify(was) ? true : undefined);
  const a = xf.alignment;
  const stated = (name: string, value: string | number | undefined): string =>
    value !== undefined ? ` ${name}="${value}"` : '';
  const alignment = a
    ? '<alignment' +
      stated('horizontal', a.horizontal) +
      stated('vertical', a.vertical) +
      (a.wrapText ? ' wrapText="1"' : '') +
      stated('textRotation', a.textRotation) +
      stated('indent', a.indent) +
      (a.shrinkToFit ? ' shrinkToFit="1"' : '') +
      (a.readingOrder ? ` readingOrder="${a.readingOrder === 'rtl' ? 2 : 1}"` : '') +
      '/>'
    : '';
  const { locked, hidden } = xf.protection ?? {};
  const protection =
    locked === false || hidden
      ? `<protection${locked === false ? ' locked="0"' : ''}${hidden ? ' hidden="1"' : ''}/>`
      : '';
  return (
    `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}"` +
    (xfId === undefined ? '' : ` xfId="${xfId}"`) +
    apply('applyNumberFormat', differs(xf.applyNumberFormat, xf.numFmtId, of?.numFmtId)) +
    apply('applyFont', differs(xf.applyFont, xf.fontId, of?.fontId)) +
    apply('applyFill', differs(xf.applyFill, xf.fillId, of?.fillId)) +
    apply('applyBorder', differs(xf.applyBorder, xf.borderId, of?.borderId)) +
    apply('applyAlignment', differs(xf.applyAlignment, xf.alignment, of?.alignment)) +
    apply('applyProtection', differs(xf.applyProtection, xf.protection, of?.protection)) +
    `>${alignment}${protection}</xf>`
  );
}

/**
 * §18.8.14 — a format over a cell's own, for a rule or a region of a table
 * style: what it changes and nothing more, in the order the schema has it.
 *
 * @param d        The format.
 * @param formatId The number its number format goes by.
 * @param colors   What its font's colour can point at.
 * @param tag      `x14:dxf` in a rule of Office 2010's.
 * @returns The element.
 */
export function dxfXml(
  d: Dxf,
  formatId: (code: string) => number,
  colors: WorkbookColors,
  tag = 'dxf',
): string {
  return (
    `<${tag}>` +
    (d.font ? `<font>${fontXml(d.font, colors, true)}</font>` : '') +
    (d.numberFormat !== undefined ? numFmtXml(formatId(d.numberFormat), d.numberFormat) : '') +
    (d.fill ? `<fill>${patternFillXml(d.fill)}</fill>` : '') +
    (d.border ? borderXml(d.border, true) : '') +
    `</${tag}>`
  );
}

// §18.8.42 — the table styles the workbook defines itself. A table that names
// one the workbook does not have is drawn in no style at all.
function tableStylesXml(own: ReadonlyMap<string, XlsxTableStyle> | undefined): string {
  if (!own || own.size === 0) return '';
  const styles = [...own].map(([name, { elements }]) => {
    const regions = elements.map(
      (e) =>
        `<tableStyleElement type="${e.type}"${
          e.size !== undefined ? ` size="${e.size}"` : ''
        } dxfId="${e.dxfId}"/>`,
    );
    return (
      `<tableStyle name="${escapeAttr(name)}" pivot="0" count="${elements.length}">` +
      `${regions.join('')}</tableStyle>`
    );
  });
  return `<tableStyles count="${styles.length}">${styles.join('')}</tableStyles>`;
}
