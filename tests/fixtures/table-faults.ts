// What Excel offers to repair a workbook for: a table whose part says another thing of its
// columns than its cells do. In Excel's own files the header cells are the names of the
// columns, a text in the row of totals is the column's label, a formula there its function
// ("custom" with the formula itself, where it is no subtotal of the column), an empty cell
// is said nothing of, and a number does not stand alone (24 December 2026: 94 tables of the
// corpus, and our books w7, w8 and w10 in Excel for Mac).

import { posix } from 'node:path';

import { strFromU8, unzipSync } from 'fflate';

import { attributeOf, plainText } from '@/excel/writer/xml';

/** ECMA-376 §18.18.86 — the SUBTOTAL each function of a row of totals is. */
const SUBTOTALS: Readonly<Record<string, number>> = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

interface Cell {
  readonly text: string;
  readonly formula?: string;
  readonly isText: boolean;
}

/**
 * Where a workbook's tables and their cells do not say the same.
 *
 * @param xlsx A written workbook.
 * @returns A line for each column that is at odds with a cell of it; none for a sound workbook.
 */
export function tableFaults(xlsx: Uint8Array): ReadonlyArray<string> {
  const parts = unzipSync(xlsx);
  const read = (name: string): string => (parts[name] ? strFromU8(parts[name]) : '');
  const texts = elements(read('xl/sharedStrings.xml'), 'si').map(({ inner }) => textOf(inner));
  return Object.keys(parts).flatMap((name) => {
    if (!/^xl\/worksheets\/[^/]*\.xml$/.test(name)) return [];
    const rels = read(name.replace('worksheets/', 'worksheets/_rels/') + '.rels');
    const tables = elements(rels, 'Relationship')
      .filter(({ tag }) => attributeOf(tag, 'Type')?.endsWith('/table'))
      .map(({ tag }) => attributeOf(tag, 'Target') ?? '');
    if (tables.length === 0) return [];
    const cells = new Map(
      elements(read(name), 'c').map(({ tag, inner }) => [
        attributeOf(tag, 'r') ?? '',
        cellOf(attributeOf(tag, 't') ?? 'n', inner, texts),
      ]),
    );
    return tables.flatMap((target) => faultsOf(read(partAt(name, target)), cells));
  });
}

function faultsOf(xml: string, cells: ReadonlyMap<string, Cell>): ReadonlyArray<string> {
  const [table] = elements(xml, 'table');
  if (!table) return ['a table without a part'];
  const says = (name: string): string | undefined => attributeOf(table.tag, name);
  const [, from = '', top = '', bottom = top] =
    /^([A-Z]+)(\d+)(?::[A-Z]+(\d+))?$/.exec(says('ref') ?? '') ?? [];
  return elements(table.inner, 'tableColumn').flatMap(({ tag, inner }, i) => {
    const at = lettersOf(numberOf(from) + i);
    const own = (name: string): string | undefined => {
      const value = attributeOf(tag, name);
      return value === undefined ? undefined : spelledOut(value);
    };
    const faults: Array<string> = [];
    const header = cells.get(at + top)?.text;
    if (says('headerRowCount') !== '0' && header !== own('name')) {
      faults.push(`${at}${top} is "${header}", its column "${own('name')}"`);
    }
    if (!Number(says('totalsRowCount') ?? 0)) return faults;
    const cell = cells.get(at + bottom);
    const formula = elements(inner, 'totalsRowFormula')[0]?.inner;
    const expected = cell ? totalOf(cell, formula) : 'nothing';
    const said = own('totalsRowFunction') ?? 'none';
    const label = own('totalsRowLabel');
    const is = said !== 'none' ? said : label === undefined ? 'nothing' : `"${label}"`;
    if (is !== expected)
      faults.push(`the total ${at}${bottom} is ${expected}, its column says ${is}`);
    return faults;
  });
}

/** What the column of a cell in a row of totals is to say of it. */
function totalOf({ text, formula, isText }: Cell, own: string | undefined): string {
  if (formula === undefined)
    return text === '' ? 'nothing' : isText ? `"${text}"` : `a bare ${text}`;
  const [name] =
    Object.entries(SUBTOTALS).find(([, n]) => formula.toUpperCase().startsWith(`SUBTOTAL(${n},`)) ??
    [];
  if (own === undefined) return name ?? `=${formula} without a formula of its column`;
  return own === formula || formula === '' ? 'custom' : `=${formula}, not =${own}`;
}

function cellOf(type: string, inner: string, texts: ReadonlyArray<string>): Cell {
  const value = plainText(elements(inner, 'v')[0]?.inner ?? '');
  const formula = elements(inner, 'f')[0]?.inner;
  return {
    text:
      type === 's'
        ? (texts[Number(value)] ?? '')
        : type === 'inlineStr'
          ? textOf(inner)
          : spelledOut(value),
    isText: ['s', 'inlineStr', 'str'].includes(type),
    ...(formula === undefined ? {} : { formula }),
  };
}

const textOf = (xml: string): string =>
  spelledOut(
    elements(xml.replace(/<rPh\b.*?<\/rPh>/gs, ''), 't')
      .map(({ inner }) => plainText(inner))
      .join(''),
  );

/** §22.9.2.19 ST_Xstring — a character by its number, `_x000a_`. */
const spelledOut = (text: string): string =>
  text.replace(/_x([0-9a-f]{4})_/gi, (_, code: string) => String.fromCharCode(parseInt(code, 16)));

const partAt = (from: string, target: string): string =>
  target.startsWith('/') ? target.slice(1) : posix.join(posix.dirname(from), target);

/** The elements of one name, none of which holds another of it. */
const elements = (xml: string, name: string): Array<{ tag: string; inner: string }> =>
  [...xml.matchAll(new RegExp(`(<${name}(?=[\\s/>])[^>]*?)(?:/>|>(.*?)</${name}>)`, 'gs'))].map(
    ([, tag = '', inner = '']) => ({ tag: `${tag}>`, inner }),
  );

const numberOf = (letters: string): number =>
  [...letters].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);

const lettersOf = (n: number): string =>
  n === 0 ? '' : lettersOf(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26));
