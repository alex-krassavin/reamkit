import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

/** A cell of a word, with what its `w:tcPr` holds. */
const cell = (props: string, text = 'x'): string =>
  `<w:tc><w:tcPr>${props}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

const tcW = (w: number, type = 'dxa'): string => `<w:tcW w:w="${w}" w:type="${type}"/>`;

const table = (
  props: string,
  grid: ReadonlyArray<number>,
  ...rows: ReadonlyArray<string>
): string =>
  `<w:tbl><w:tblPr>${props}</w:tblPr><w:tblGrid>${grid
    .map((w) => `<w:gridCol w:w="${w}"/>`)
    .join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl><w:p/>`;

const htmlOf = async (body: string): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(buildDocxFromBody(body)).convert('html'));

/** The table's own tag and its columns' widths. */
async function drawn(body: string): Promise<{ tag: string; columns: Array<string> }> {
  const html = await htmlOf(body);
  const columns = [...html.matchAll(/<col(?: style="width:([^"]*)")?\/>/gu)].map((m) => m[1] ?? '');
  return { tag: /<table[^>]*>/u.exec(html)![0], columns };
}

describe("a Word table's width in HTML (§17.4.63)", () => {
  const widthOf = async (w: string, type: string): Promise<string> =>
    (
      await drawn(
        table(
          `<w:tblW w:w="${w}" w:type="${type}"/>`,
          [2000, 4000],
          cell(tcW(2000)) + cell(tcW(4000)),
        ),
      )
    ).tag;

  it('is none where it is automatic or nothing, and the table is no narrower than its columns', async () => {
    for (const [w, type] of [
      ['0', 'auto'],
      ['0', 'dxa'],
      ['0', 'pct'],
      ['0', 'nil'],
      ['5000', 'auto'],
    ] as const) {
      expect(await widthOf(w, type), `${w} ${type}`).toBe('<table>');
    }
  });

  it('is the stated one, in points or as a share', async () => {
    expect(await widthOf('7200', 'dxa')).toBe('<table style="width:360pt">');
    expect(await widthOf('2500', 'pct')).toBe('<table style="width:50%">');
  });

  it("is its columns' for a fixed table of none", async () => {
    const fixed = '<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>';
    const { tag } = await drawn(table(fixed, [2000, 4000], cell(tcW(2000)) + cell(tcW(4000))));
    expect(tag).toBe('<table style="width:300pt;table-layout:fixed">');
  });
});

describe("a Word table's columns in HTML (§17.4.72)", () => {
  const auto = '<w:tblW w:w="0" w:type="auto"/>';
  const fixed = `${auto}<w:tblLayout w:type="fixed"/>`;

  it('are as wide as the cells ask, whatever the grid says', async () => {
    const row = cell(tcW(1440)) + cell(tcW(4320));
    expect((await drawn(table(auto, [100, 100], row))).columns).toEqual(['72pt', '216pt']);
    const { tag, columns } = await drawn(table(fixed, [100, 100], row));
    expect(columns).toEqual(['72pt', '216pt']);
    expect(tag).toBe('<table style="width:288pt;table-layout:fixed">');
  });

  it('are as wide as their text where no cell asks, and the grid of a fixed table', async () => {
    const row = cell(tcW(1440)) + cell(tcW(0, 'auto')) + cell('');
    expect((await drawn(table(auto, [2000, 3000, 4000], row))).columns).toEqual(['72pt', '', '']);
    expect((await drawn(table(fixed, [2000, 3000, 4000], row))).columns).toEqual([
      '72pt',
      '150pt',
      '200pt',
    ]);
  });

  it('take a share as a share, and the rest of a cell across them', async () => {
    const shares = cell(tcW(1250, 'pct')) + cell(tcW(3750, 'pct'));
    expect((await drawn(table(auto, [100, 100], shares))).columns).toEqual(['25%', '75%']);
    const across = cell(`${tcW(5760)}<w:gridSpan w:val="2"/>`);
    const under = cell(tcW(1440)) + cell('');
    expect((await drawn(table(auto, [100, 100], across, under))).columns).toEqual([
      '72pt',
      '216pt',
    ]);
  });

  it('are the grid where the cells ask for the same', async () => {
    const across = cell(`${tcW(6000)}<w:gridSpan w:val="2"/>`);
    const under = cell(tcW(2010)) + cell(tcW(3990));
    expect((await drawn(table(auto, [2000, 4000], across, under))).columns).toEqual([
      '100pt',
      '200pt',
    ]);
  });
});
