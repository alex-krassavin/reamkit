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
