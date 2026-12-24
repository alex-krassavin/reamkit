// ECMA-376 Part 1 §18.14 — the other workbooks the formulas of a written one read.

import type { Chart } from '@/core/document-model';
import type { CfRule } from '@/core/spreadsheet-model';
import type { SheetDoc, SheetExternalBook } from '@/core/ir/sheet';

import { openElement, transitionalPart } from '@/core/opc';
import { MAIN_NS, XML_DECL } from '@/excel/writer/xml';

/** Every formula of a rule, those of the points of a scale among them. */
export function formulasOfRule(rule: CfRule): ReadonlyArray<string | undefined> {
  return [
    ...('formulas' in rule ? rule.formulas : []),
    ...('formula' in rule ? [rule.formula] : []),
    ...('cfvos' in rule ? rule.cfvos.map(({ val }) => val) : []),
  ];
}

const formulasOfChart = (chart: Chart): ReadonlyArray<string | undefined> => [
  chart.categoriesRef,
  ...chart.series.flatMap((s) => [
    ...[s.nameRef, s.valuesRef, s.xValuesRef, s.bubbleSizesRef],
    ...(s.errorBars ?? []).flatMap((bars) => [bars.plusRef, bars.minusRef]),
  ]),
];

/**
 * Tell which of the other workbooks something in this one reads.
 *
 * @param doc The workbook.
 * @returns Their numbers, as its formulas have them (`[1]`).
 */
export function booksRead(doc: SheetDoc): ReadonlySet<number> {
  const read = new Set<number>();
  if (!doc.externalBooks?.length) return read;
  const see = (formula: string | undefined): void => {
    if (!formula?.includes('[')) return;
    for (const [, number] of formula.matchAll(/\[(\d{1,9})\]/g)) read.add(Number(number));
  };
  for (const { value } of doc.definedNames) see(value);
  for (const chart of doc.chartData?.values() ?? []) formulasOfChart(chart).forEach(see);
  for (const { grid } of doc.sheets) {
    for (const { formula } of grid.cells) see(formula?.text);
    for (const { rules } of grid.conditionalFormats ?? []) {
      for (const rule of rules) formulasOfRule(rule).forEach(see);
    }
    for (const list of [grid.dataValidations, grid.extendedValidations]) {
      for (const { formula1, formula2 } of list ?? []) [formula1, formula2].forEach(see);
    }
    for (const { dataRange } of grid.sparklines ?? []) see(dataRange);
  }
  return read;
}

/**
 * The part of another workbook. One that was missing from the file is written
 * without sheets: the formulas that name the books after it go by their places.
 *
 * @param book   The other workbook.
 * @param isRead Whether a formula reads it. What its cells held is written only then:
 *               whoever took the formulas out may not want their numbers passed on.
 * @returns The part's bytes, and whether what its cells held is left out.
 */
export function externalBookPart(
  book: SheetExternalBook,
  isRead: boolean,
): { readonly data: Uint8Array; readonly leaves: boolean } {
  const empty = new TextEncoder().encode(`${XML_DECL}<externalLink xmlns="${MAIN_NS}"/>`);
  if (book.xml.length === 0) return { data: empty, leaves: false };
  const data = transitionalPart(book.xml);
  if (isRead) return { data, leaves: false };
  const xml = new TextDecoder().decode(data);
  if (!/<(?:[\w.-]+:)?sheetDataSet[\s/>]/.test(xml)) return { data, leaves: false };
  const link = openElement(xml);
  if (!link) return { data: empty, leaves: true };
  const children = link.children.map((child) => {
    const own = child.name === 'externalBook' ? openElement(child.xml) : undefined;
    if (!own) return child.xml;
    const rest = own.children.filter(({ name }) => name !== 'sheetDataSet');
    return own.start + rest.map((element) => element.xml).join('') + own.end;
  });
  const written = `${XML_DECL}${link.start}${children.join('')}${link.end}`;
  return {
    data: new TextEncoder().encode(written),
    leaves: /<(?:[\w.-]+:)?cell[\s/>]/.test(xml),
  };
}
