// §18.3.1.46 — where the lines of a sheet's header and footer stand: each of its three
// parts is a block of its own. The places are those of Excel for Mac's print of our probe
// s15, less the 20 pt its printer keeps free above an upright page, and of LibreOffice's.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';

const REGULAR = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const [ARIAL, TIMES, COURIER] = ['Arial', 'Times New Roman', 'Courier New'].map(
  (name) => `&"${name},Regular"`,
);

/** The words of a header and a footer 21.6 pt from the edges of a page of 841.9, and where they stand. */
function placesOf(text: string, byLibreOffice = false): Record<'header' | 'footer', unknown> {
  const doc = readXlsxToSheetDoc(
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: [['x']],
          headerFooter: { oddHeader: text, oddFooter: text },
          pageMargins: { left: 0.7, right: 0.7, top: 1.5, bottom: 1.5, header: 0.3, footer: 0.3 },
          pageSetup: { paperSize: 9 },
        },
      ],
    }),
  );
  const flow = projectSheetDoc(doc, { textRooms: true, byLibreOffice });
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes({ regular: REGULAR }),
  });
  const words = pages[0]!.commands.flatMap((item): Array<[string, number]> => {
    if (item.type !== 'line') return [];
    return item.line.tokens.flatMap(
      (tok): Array<[string, number]> =>
        tok.kind === 'text' && tok.text.trim() !== '' ? [[tok.text, item.baselineY]] : [],
    );
  });
  const within = (from: number, to: number): Record<string, number> =>
    Object.fromEntries(
      words.filter(([, y]) => y > from && y < to).map(([w, y]) => [w, Math.round(y * 10) / 10]),
    );
  return { header: within(0, 100), footer: within(700, 842) };
}

describe('the parts of a header or footer', () => {
  it('begin at the top of a header each, and end at the foot of a footer', () => {
    const { header, footer } = placesOf(
      `&L${ARIAL}&10a1\na2&C${TIMES}&14b1\nb2\nb3&R${COURIER}&10c1`,
    );
    // Excel: 31 and 44; 34, 51 and 68; 31.
    expect(header).toEqual({ a1: 31.6, a2: 43.6, b1: 35.6, b2: 52.4, b3: 69.2, c1: 31.6 });
    // Excel: 805 and 818; 783, 800 and 817; 816.
    expect(footer).toEqual({ a1: 806.2, a2: 818.2, b1: 783.7, b2: 800.5, b3: 817.3, c1: 816.3 });
  });

  it('stand on the lines of their own letters', () => {
    const { header, footer } = placesOf(`&L${ARIAL}&10ten&C&20twenty&R${COURIER}&8eight`);
    // Excel: 32, 41 and 30; 817, 815 and 817.
    expect(header).toEqual({ ten: 31.6, twenty: 41.6, eight: 29.6 });
    expect(footer).toEqual({ ten: 817.2, twenty: 815.1, eight: 816.9 });
  });

  it('keep the empty lines before their words and between them', () => {
    const { header, footer } = placesOf(`&C${ARIAL}&10\na\n\nb`);
    expect(header).toEqual({ a: 43.6, b: 67.6 });
    expect(footer).toEqual({ a: 794.2, b: 818.2 });
  });

  it('are in the middle of the band in LibreOffice', () => {
    const { header, footer } = placesOf(`&L${ARIAL}&10ten&C&20twenty&R${COURIER}&8eight`, true);
    // LibreOffice, each line 1.15 of its letters: 36.3, 39.7 and 34.9; 812.6, 816 and 811.2.
    expect(header).toEqual({ ten: 37.6, twenty: 41.6, eight: 36.8 });
    expect(footer).toEqual({ ten: 812.3, twenty: 816.3, eight: 811.5 });
  });

  it('share their lines in a Word document, which has no other way', () => {
    const doc = readXlsxToSheetDoc(
      buildXlsx({ rows: [['x']], headerFooter: { oddHeader: '&La\nb&C&20c' } }),
    );
    const [band] = [...projectSheetDoc(doc).headersFooters!.values()];
    expect(
      band!.map((el) =>
        el.kind === 'paragraph'
          ? [el.paragraph.runs.map((r) => r.text).join(''), el.paragraph.properties.spacingLineRule]
          : [],
      ),
    ).toEqual([
      ['a\tc', 'auto'],
      ['b', 'auto'],
    ]);
  });
});
