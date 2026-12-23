// ECMA-376 Part 1 §18.8 — `xl/styles.xml` of a written workbook: the tables its
// cells, its rules and its table styles point into.

import type {
  Dxf,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxCellXf,
  XlsxFill,
  XlsxFont,
  XlsxStyles,
  XlsxTableStyle,
} from '@/core/spreadsheet-model';
import type { WorkbookColors } from '@/excel/styles-parser';

import { workbookColorHex } from '@/excel/styles-parser';
import { MAIN_NS, XML_DECL, escapeAttr } from '@/excel/writer/xml';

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
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    list('cellXfs', orPlain(styles.cellXfs, PLAIN).map(cellXfXml)) +
    (dxfs.length > 0 ? list('dxfs', dxfs) : '') +
    tableStylesXml(styles.tableStyles) +
    paletteXml(styles.palette) +
    '</styleSheet>'
  );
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
  const toggle = (tag: string, on: boolean | undefined, off = ' val="0"'): string =>
    on ? `<${tag}/>` : on === false && rule ? `<${tag}${off}/>` : '';
  return (
    toggle('b', f.bold) +
    toggle('i', f.italic) +
    toggle('strike', f.strike) +
    toggle('u', f.underline, ' val="none"') +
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
      // Some programs leave the alpha out, which §18.18.86 has no form for.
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

function cellXfXml(xf: XlsxCellXf): string {
  const apply = (name: string, value: boolean | undefined): string =>
    value !== undefined ? ` ${name}="${value ? '1' : '0'}"` : '';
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
  return (
    `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}"` +
    apply('applyNumberFormat', xf.applyNumberFormat) +
    apply('applyFont', xf.applyFont) +
    apply('applyFill', xf.applyFill) +
    apply('applyBorder', xf.applyBorder) +
    apply('applyAlignment', xf.applyAlignment) +
    `>${alignment}</xf>`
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
