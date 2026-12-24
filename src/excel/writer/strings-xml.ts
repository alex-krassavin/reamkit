// ECMA-376 Part 1 §18.4 — the texts of a written workbook: `xl/sharedStrings.xml`,
// and the runs a text is of where its parts have fonts of their own.

import type { Sheet } from '@/core/ir/sheet';
import type { SheetRichRun } from '@/core/spreadsheet-model';
import type { WorkbookColors } from '@/excel/styles-parser';

import { piecesOf } from '@/excel/shared-strings-parser';
import { fontColorXml } from '@/excel/writer/styles-xml';
import { MAIN_NS, XML_DECL, escapeAttr, escapeCellText } from '@/excel/writer/xml';
import { underlineXml } from '@/excel/underline';

const textXml = (text: string): string => `<t xml:space="preserve">${escapeCellText(text)}</t>`;

/**
 * §18.4.4 `<r>` — a text's runs, each with its font whole: what a run's font
 * does not say, the cell's has no part in.
 *
 * @param runs   The runs.
 * @param colors What a colour of the written workbook can point at.
 * @returns The elements, for a shared text or for a note's.
 */
export function richRunsXml(runs: ReadonlyArray<SheetRichRun>, colors: WorkbookColors): string {
  return runs
    .map(({ text, ...font }) => {
      // A font that says nothing is still one: not the cell's, bold where that is.
      const own = Object.keys(font).length > 0 ? runFontXml(font, colors) || '<b val="0"/>' : '';
      return `<r>${own && `<rPr>${own}</rPr>`}${textXml(text)}</r>`;
    })
    .join('');
}

/**
 * §18.4.8 CT_Rst — what a text is, inside its `<si>` or its cell's `<is>`.
 *
 * @param text   The text.
 * @param runs   Its pieces, where it has any.
 * @param colors What a colour of the written workbook can point at.
 * @returns The elements: the text's pieces, or the text.
 */
export function richTextXml(
  text: string,
  runs: ReadonlyArray<SheetRichRun> | undefined,
  colors: WorkbookColors,
): string {
  const pieces = piecesOf(text, runs);
  return pieces ? richRunsXml(pieces, colors) : textXml(text);
}

// §18.4.7 — CT_Font by another name, and `rFont` for the face's.
function runFontXml(font: Omit<SheetRichRun, 'text'>, colors: WorkbookColors): string {
  const { bold, italic, strike, vertAlign, sizePt, fontName } = font;
  const { family, charset, scheme } = font;
  return (
    (bold ? '<b/>' : '') +
    (italic ? '<i/>' : '') +
    (strike ? '<strike/>' : '') +
    underlineXml(font) +
    (vertAlign ? `<vertAlign val="${vertAlign}"/>` : '') +
    (sizePt !== undefined ? `<sz val="${sizePt}"/>` : '') +
    fontColorXml(font, colors) +
    (fontName ? `<rFont val="${escapeAttr(fontName)}"/>` : '') +
    (family !== undefined ? `<family val="${family}"/>` : '') +
    (charset !== undefined ? `<charset val="${charset}"/>` : '') +
    (scheme ? `<scheme val="${scheme}"/>` : '')
  );
}

/**
 * Write the workbook's texts. One no cell shows keeps its place, empty: whoever took it
 * out of the cells is not to pass it on here.
 *
 * @param strings The texts, by the numbers the cells name them by.
 * @param runs    The runs of those that have any, by the same numbers.
 * @param sheets  The sheets, whose cells show them.
 * @param colors  What a colour of the written workbook can point at.
 * @returns The part's XML.
 */
export function sharedStringsXml(
  strings: ReadonlyArray<string>,
  runs: ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined> | undefined,
  sheets: ReadonlyArray<Sheet>,
  colors: WorkbookColors,
): string {
  const shown = new Set<number>();
  for (const { grid } of sheets) {
    for (const cell of grid.cells) if (cell.type === 's') shown.add(Number(cell.rawValue));
  }
  const items = strings.map((text, i) => {
    if (!shown.has(i)) return '<si><t/></si>';
    return `<si>${richTextXml(text, runs?.[i], colors)}</si>`;
  });
  return (
    XML_DECL +
    `<sst xmlns="${MAIN_NS}" count="${strings.length}" uniqueCount="${strings.length}">` +
    items.join('') +
    '</sst>'
  );
}
