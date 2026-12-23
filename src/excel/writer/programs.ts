// What a written workbook never has: anything that starts a program or asks one for
// data. A link of §18.14 is to another workbook, or by DDE (`ddeLink`) or OLE
// (`oleLink`) to any program at all, which Excel then asks, or starts, to refresh a
// cell. Macros are not written either. Each is told of once.

import type { Loss } from '@/core/ir';
import type { Sheet, SheetDoc, SheetExternalBook } from '@/core/ir/sheet';
import type { WorksheetCell } from '@/core/spreadsheet-model';

import { FEATURES } from '@/core/ir';

/** A workbook ready to be written. */
export interface Harmless {
  readonly doc: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
}

/**
 * Take out of a workbook what would start a program. A formula that asks one for its
 * value leaves the value; a name for such a formula leads nowhere.
 *
 * @param doc The workbook as it was read or made.
 * @returns It without those, the same one where it has none, and what was taken out.
 */
export function withoutPrograms(doc: SheetDoc): Harmless {
  const books = doc.externalBooks ?? [];
  const links = new Set<number>();
  books.forEach((book, i) => {
    if (book.xml.length > 0 && !isWorkbookLink(book)) links.add(i + 1);
  });
  const asks = (formula: string | undefined): boolean =>
    formula !== undefined && (asksProgram(formula) || readsLink(formula, links));

  let formulas = 0;
  const sheets = doc.sheets.map((sheet): Sheet => {
    const shared = new Set<number | undefined>();
    for (const { formula } of sheet.grid.cells) {
      if (formula?.shared !== undefined && asks(formula.text)) shared.add(formula.shared);
    }
    const cells = sheet.grid.cells.map((cell): WorksheetCell => {
      const { formula, ...rest } = cell;
      if (!formula) return cell;
      const { text, shared: number } = formula;
      if (!asks(text) && !(number !== undefined && shared.has(number))) return cell;
      formulas++;
      return rest;
    });
    const isSame = cells.every((cell, i) => cell === sheet.grid.cells[i]);
    return isSame ? sheet : { ...sheet, grid: { ...sheet.grid, cells } };
  });
  let names = 0;
  const definedNames = doc.definedNames.map((name) => {
    if (!asks(name.value)) return name;
    names++;
    return { ...name, value: '#REF!' };
  });

  const losses: Array<Loss> = [];
  if (doc.macros) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.macros,
      detail: 'the workbook has macros, which are never written',
    });
  }
  if (links.size + formulas + names === 0) return { doc, losses };
  const left = [
    ...(formulas > 0 ? [`${formulas} formula(s) that ask for data leave their results`] : []),
    ...(names > 0 ? [`${names} name(s) for them lead nowhere`] : []),
  ];
  losses.push({
    severity: 'dropped',
    feature: FEATURES.formulas,
    detail: `links to other programs (DDE, OLE) are never written: ${[
      `${links.size} link(s)`,
      ...left,
    ].join(', ')}`,
  });
  const externalBooks = books.map((book, i) =>
    links.has(i + 1) ? { xml: new Uint8Array(), targets: [] } : book,
  );
  return {
    doc: { ...doc, sheets, definedNames, ...(books.length > 0 ? { externalBooks } : {}) },
    losses,
  };
}

/** Whether the part of a link is one to a workbook, and nothing else. */
function isWorkbookLink({ xml }: SheetExternalBook): boolean {
  const text = new TextDecoder().decode(xml);
  return (
    /<(?:[\w.-]+:)?externalBook[\s/>]/.test(text) &&
    !/<(?:[\w.-]+:)?(?:ddeLink|oleLink)[\s/>]/.test(text) &&
    // What a part's own entities come to is seen only by who resolves them.
    !text.includes('<!DOCTYPE')
  );
}

/** Whether a formula names one of the links: `[2]!'item'`, by its place in the workbook. */
function readsLink(formula: string, links: ReadonlySet<number>): boolean {
  if (links.size === 0) return false;
  const numbers = formula.replace(/"[^"]*"/g, ' ').matchAll(/\[(\d{1,9})\]/g);
  return [...numbers].some(([, number]) => links.has(Number(number)));
}

/**
 * Whether a formula asks a program itself: `excel|'book.xls'!A1`, with a bar that
 * stands in no text, name or column, or LibreOffice's `DDE("program";"topic";"item")`.
 */
function asksProgram(formula: string): boolean {
  if (!formula.includes('|') && !/DDE\s{0,99}\(/i.test(formula)) return false;
  const bare = formula.replace(/"[^"]*"|'[^']*'|\[[^[\]]*\]/g, ' ');
  return bare.includes('|') || /(?:^|[^\w.])DDE\s{0,99}\(/i.test(bare);
}
