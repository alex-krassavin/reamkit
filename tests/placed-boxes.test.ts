import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { PAGE, PNG, lines, p, pagesOf, picture, row, t, words } from './fixtures/wrapped-text';
import type { Picture } from './fixtures/wrapped-text';
import type { PlacedBox } from '@/layout/placed-boxes';
import { Ream } from '@/core/converter/ream';
import { clearOfPlaced } from '@/layout/placed-boxes';
import { readDoc } from '@/word/doc/doc-reader';

// §20.4.2.3 `allowOverlap`, §17.4.56 `w:tblOverlap`, VML's `o:allowoverlap` and
// [MS-ODRAW] fAllowOverlap — where Word for Mac and LibreOffice set drawings and
// floating tables that may not overlap (probes ovl, ovm, ovn, ovo and ovq in
// .git/wip-wsym/ovl, in compatibility modes 14 and 15).

type Box = readonly [x: number, y: number, w: number, h: number];
type Said = Partial<Omit<PlacedBox, 'x0' | 'x1' | 'topYUp' | 'bottomYUp'>>;
/** The probes' paper: 450 by 300. */
const PAPER = { leftPt: 0, rightPt: 450, topYUp: 300, bottomYUp: 0 };
const OWNER = {};
const boxOf = ([x, y, w, h]: Box, said: Said = {}): PlacedBox => ({
  x0: x,
  x1: x + w,
  topYUp: 300 - y,
  bottomYUp: 300 - y - h,
  wrapped: true,
  noOverlap: true,
  table: false,
  owner: OWNER,
  ...said,
});
type By = 14 | 15 | 'libreoffice';
/** Where the last of these stands for those before it, from the paper's top left corner. */
const lastOf = (by: By, ...boxes: ReadonlyArray<PlacedBox>): [number, number] => {
  const rules = { upTo2010: by !== 15, byLibreOffice: by === 'libreoffice' };
  const placed: Array<PlacedBox> = [];
  let at: [number, number] = [0, 0];
  for (const box of boxes) {
    const { rightPt, upPt } = clearOfPlaced(box, placed, PAPER, rules);
    placed.push({
      ...box,
      x0: box.x0 + rightPt,
      x1: box.x1 + rightPt,
      topYUp: box.topYUp + upPt,
      bottomYUp: box.bottomYUp + upPt,
    });
    at = [box.x0 + rightPt, 300 - box.topYUp - upPt];
  }
  return at;
};
const A: Box = [100, 100, 80, 40];
const B: Box = [140, 120, 80, 40];
const WIDE: Box = [36, 100, 378, 56];

describe('a box that may not overlap one before it, by Word', () => {
  it('goes to its right, where either of the two may not', () => {
    for (const mode of [14, 15] as const) {
      expect(lastOf(mode, boxOf(A), boxOf(B))).toEqual([180, 120]);
      expect(lastOf(mode, boxOf(A, { noOverlap: false }), boxOf(B))).toEqual([180, 120]);
      expect(lastOf(mode, boxOf(A), boxOf(B, { noOverlap: false }))).toEqual([180, 120]);
      const both = { noOverlap: false };
      expect(lastOf(mode, boxOf(A, both), boxOf(B, both))).toEqual([140, 120]);
    }
  });

  it('stays where it only touches one, or one is wrapped and the other not', () => {
    expect(lastOf(15, boxOf(A), boxOf([180, 100, 80, 40]))).toEqual([180, 100]);
    expect(lastOf(15, boxOf(A), boxOf([140, 140, 80, 40]))).toEqual([140, 140]);
    expect(lastOf(15, boxOf(A), boxOf(B, { wrapped: false }))).toEqual([140, 120]);
    expect(lastOf(15, boxOf(A, { wrapped: false }), boxOf(B))).toEqual([140, 120]);
    expect(lastOf(15, boxOf(A, { wrapped: false }), boxOf(B, { wrapped: false }))).toEqual([
      180, 120,
    ]);
  });

  it('goes on past the next one there, and as far as the paper reaches', () => {
    const next = boxOf([180, 100, 80, 40]);
    expect(lastOf(15, boxOf(A), next, boxOf([120, 110, 80, 40]))).toEqual([260, 110]);
    const first = boxOf([290, 100, 80, 40]);
    expect(lastOf(14, first, boxOf([310, 120, 80, 40]))).toEqual([370, 120]);
    expect(lastOf(14, first, boxOf([310, 120, 82, 40]))).toEqual([310, 140]);
  });

  it('goes to its left from mode 15 on where there is no room at its right', () => {
    const first = boxOf([82, 100, 350, 40]);
    expect(lastOf(15, first, boxOf([130, 120, 80, 40]))).toEqual([2, 120]);
    expect(lastOf(14, first, boxOf([130, 120, 80, 40]))).toEqual([130, 140]);
    expect(lastOf(15, boxOf([76, 100, 350, 40]), boxOf([130, 120, 80, 40]))).toEqual([130, 140]);
  });

  it('goes down else, and beside what is there: by its own height up to mode 14', () => {
    const at = (h: number, y = 120): Array<[number, number]> =>
      ([14, 15] as const).map((mode) =>
        lastOf(mode, boxOf(WIDE), boxOf(A), boxOf([140, y, 80, h])),
      );
    expect(at(40)).toEqual([
      [180, 160],
      [180, 156],
    ]);
    expect(at(30)[0]).toEqual([180, 180]);
    expect(at(50)[0]).toEqual([180, 170]);
    expect(at(40, 110)[0]).toEqual([180, 190]);
    // With nothing beside it there it is up again at the foot it has gone past.
    for (const mode of [14, 15] as const) {
      expect(lastOf(mode, boxOf(WIDE), boxOf([140, 120, 80, 30]))).toEqual([140, 156]);
      const wide = [boxOf(WIDE), boxOf([100, 100, 200, 40]), boxOf([140, 120, 200, 40])];
      expect(lastOf(mode, ...wide)).toEqual([140, 196]);
    }
    // One of no height to speak of goes down none the slower.
    expect(lastOf(14, boxOf(WIDE), boxOf([140, 120, 80, 0.05]))).toEqual([140, 156]);
  });

  it('goes up from mode 15 on where the paper ends, and over its foot before', () => {
    const first = boxOf([36, 220, 378, 60]);
    const second = boxOf([36, 230, 378, 60]);
    expect(lastOf(14, first, second)).toEqual([36, 280]);
    expect(lastOf(15, first, second)).toEqual([36, 160]);
    // And stays where there is no room above either.
    const tall = boxOf([0, 40, 450, 250]);
    expect(lastOf(15, tall, boxOf([0, 60, 450, 60]))).toEqual([0, 60]);
  });

  it('minds the header up to mode 14 where it may not itself, or one before it in the body', () => {
    const header = boxOf(A, { ofBand: true });
    const may = boxOf(B, { noOverlap: false });
    expect(lastOf(14, header, boxOf(B))).toEqual([180, 120]);
    expect(lastOf(14, header, may)).toEqual([140, 120]);
    expect(lastOf(14, header, boxOf([300, 200, 80, 40]), may)).toEqual([180, 120]);
    const mayToo = boxOf([300, 200, 80, 40], { noOverlap: false });
    expect(lastOf(14, header, mayToo, may)).toEqual([140, 120]);
    expect(lastOf(15, header, may)).toEqual([180, 120]);
  });
});

describe('a box that may not overlap one before it, by LibreOffice', () => {
  const by = 'libreoffice';
  it('goes down under it, never aside, and is held on the paper', () => {
    expect(lastOf(by, boxOf(A), boxOf(B))).toEqual([140, 140]);
    expect(lastOf(by, boxOf(A), boxOf(A), boxOf(A))).toEqual([100, 180]);
    expect(lastOf(by, boxOf([100, 220, 80, 40]), boxOf([140, 230, 80, 50]))).toEqual([140, 250]);
    // At its side it is enough that they touch.
    expect(lastOf(by, boxOf(A), boxOf([180, 100, 80, 40]))).toEqual([180, 140]);
    // One that hangs over the paper's foot already is not drawn up.
    expect(lastOf(by, boxOf([100, 240, 80, 40]), boxOf([140, 270, 80, 50]))).toEqual([140, 270]);
  });

  it('minds only its own flag, and its like: of its paragraph, or a table', () => {
    const table = { table: true };
    expect(lastOf(by, boxOf(A), boxOf(B, { noOverlap: false }))).toEqual([140, 120]);
    expect(lastOf(by, boxOf(A, { noOverlap: false }), boxOf(B))).toEqual([140, 140]);
    expect(lastOf(by, boxOf(A, { owner: {} }), boxOf(B))).toEqual([140, 120]);
    expect(lastOf(by, boxOf(A), boxOf(B, table))).toEqual([140, 120]);
    expect(lastOf(by, boxOf(A, table), boxOf(B, { ...table, owner: {} }))).toEqual([140, 140]);
    expect(lastOf(by, boxOf(A, { ...table, ofBand: true }), boxOf(B, table))).toEqual([140, 120]);
    const free = { wrapped: false };
    expect(lastOf(by, boxOf(A, free), boxOf(B, free))).toEqual([140, 120]);
  });
});

/** A picture of 60 by 50 on the page. */
const at = (x: number, y: number, more: Picture = {}): string =>
  picture({ from: 'page', x, y, ...more });
const alone = { overlap: 0 } as const;
const pics = (body: string, ...how: ReadonlyArray<Parameters<typeof pagesOf>[1]>) =>
  pagesOf(body, ...how)[0]!.filter((s) => s.startsWith('[pic]'));

describe('drawings of a .docx that may not overlap', () => {
  it('stand clear of each other, and the text goes round where they stand', () => {
    const two = p(at(72, 72, alone) + at(92, 82, alone) + t(words(30)));
    expect(pics(two)).toEqual(['[pic] 72 72', '[pic] 132 82']);
    const page = pagesOf(two)[0]!;
    expect(page.filter((s) => s.startsWith('n*'))[1]).toBe('n*9 192 92');
    expect(pics(p(at(72, 72) + at(92, 82) + t('a')))).toEqual(['[pic] 72 72', '[pic] 92 82']);
    // The third is past the second where that stands now.
    const three = p(at(72, 72, alone) + at(92, 72, alone) + at(82, 72, alone) + t('a'));
    expect(pics(three)).toEqual(['[pic] 72 72', '[pic] 132 72', '[pic] 192 72']);
    const front = p(at(72, 72, alone) + at(92, 82, { ...alone, wrap: 'None' }) + t('a'));
    expect(pics(front)).toEqual(['[pic] 72 72', '[pic] 92 82']);
  });

  it('are those of the page in a section that goes on there, too', () => {
    const header = p(t('h'));
    const ends = `<w:sectPr><w:type w:val="continuous"/>${PAGE}</w:sectPr>`;
    const first = p(at(100, 200, alone) + t('a')).replace('</w:pPr>', `${ends}</w:pPr>`);
    const page = pagesOf(first + p(at(120, 210, alone) + t('b')), 15, 'word', {
      header,
      section: '<w:type w:val="continuous"/>',
    })[0]!;
    expect(page).toContain('[pic] 160 210');
  });

  it('are those of the page they stand on only', () => {
    const next = p(t('b')).replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>');
    const on = (x: number): string => p(at(x, 100, alone) + t('a'));
    const second = on(100).replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>');
    const pages = pagesOf(on(100) + second + next);
    expect(pages[1]).toContain('[pic] 100 100');
  });

  it('are the paragraph’s they hang off, under libreoffice', () => {
    const apart = p(at(100, 100, alone) + t('a')) + p(at(120, 110, alone) + t('b'));
    expect(pagesOf(apart, 15, 'libreoffice')[0]).toContain('[pic] 120 110');
    const together = p(at(100, 100, alone) + at(120, 110, alone) + t('a'));
    expect(pagesOf(together, 15, 'libreoffice')[0]).toContain('[pic] 120 150');
  });

  it('stand clear in a header, and those of the body of them', () => {
    const header = p(at(100, 40, alone) + at(120, 50, alone) + t('h'));
    expect(pagesOf(p(t('a')), 15, 'word', { header })[0]).toContain('[pic] 160 50');
    const one = p(at(100, 100, alone) + t('h'));
    const body = (more?: Picture): string => p(at(120, 110, more) + t('a')) + lines('b', 60);
    const shown = (mode: 14 | 15, more?: Picture): Array<Array<string>> =>
      pagesOf(body(more), mode, 'word', { header: one }).map((page) =>
        page.filter((s) => s.startsWith('[pic]')),
      );
    // Each page has the header's own, and the first the body's beside it.
    const beside = [['[pic] 100 100', '[pic] 160 110'], ['[pic] 100 100']];
    expect(shown(15)).toEqual(beside);
    expect(shown(14, alone)).toEqual(beside);
    expect(shown(14)[0]).toEqual(['[pic] 100 100', '[pic] 120 110']);
  });

  it('leave a text frame out of it', () => {
    const frame = p(t('F')).replace(
      '<w:pPr>',
      '<w:pPr><w:framePr w:w="1000" w:h="600" w:hRule="exact" w:hAnchor="page" w:vAnchor="page" w:x="2000" w:y="2000" w:wrap="around"/>',
    );
    expect(pagesOf(frame + p(at(110, 110, alone) + t('a')))[0]).toContain('[pic] 110 110');
  });
});

describe('floating tables that may not overlap', () => {
  const table = (key: string, y: number, never = true, x = 100): string =>
    row(p(t(key)), p(t(`${key}2`))).replace(
      '<w:tblPr>',
      `<w:tblPr><w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${String(x * 20)}" w:tblpY="${String(y * 20)}"/>` +
        `<w:tblOverlap w:val="${never ? 'never' : 'overlap'}"/>`,
    );
  const found = (body: string, key: string, ...how: Array<14 | 15>): string | undefined =>
    pagesOf(body, ...how)[0]!.find((s) => s.startsWith(`${key} `));

  it('stand clear by half a point at each side, whole', () => {
    // 300 pt wide, there is no room beside it: down, and to where it began.
    const down = table('A', 100) + table('B', 110) + p(t('x'));
    expect([found(down, 'A'), found(down, 'B')]).toEqual(['A 100 100', 'B 100 120']);
    const may = table('A', 100, false) + table('B', 110, false) + p(t('x'));
    expect(found(may, 'B')).toBe('B 100 110');
    // Beside a picture there is.
    const beside = p(at(100, 100) + t('x')) + table('B', 110) + p(t('y'));
    expect(found(beside, 'B')).toBe('B 161 110');
    expect(found(beside, 'B2')).toBe('B2 361 110');
    // And the text beside it keeps off where it stands.
    const text = p(at(100, 100) + t('x')) + table('B', 110) + p(t(words(40)));
    expect(pagesOf(text)[0]!.find((s) => s.startsWith('n*'))).toBe('n*2 461 92');
    // Its rules count: half a point past their outer sides, and the text inside them.
    const ruled = beside.replace(
      '<w:tblLayout',
      '<w:tblBorders><w:left w:val="single" w:sz="48"/></w:tblBorders><w:tblLayout',
    );
    expect(found(ruled, 'B')).toBe('B 167 110');
  });

  it('take no part where the page breaks them', () => {
    const tall = row(lines('A', 40)).replace(
      '<w:tblPr>',
      '<w:tblPr><w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="2000" w:tblpY="2000"/><w:tblOverlap w:val="never"/>',
    );
    // There is no room beside the picture, and it would go under it.
    const page = pagesOf(p(at(36, 110, { w: 540 }) + t('x')) + tall)[0]!;
    expect(page).toContain('A1 100 100');
    expect(page).not.toContain('A40 100 880');
  });
});

describe('what says so', () => {
  const floatOf = (body: string): unknown => {
    const el = Ream.parse(buildDocxFromBody(body, { images: { rIdP: PNG } })).flow.body.find(
      (e) => e.kind !== 'paragraph',
    );
    if (el?.kind === 'table') return el.table.properties.float;
    return el?.kind === 'image'
      ? el.image.float
      : el?.kind === 'shape'
        ? el.shape.float
        : undefined;
  };
  const VML =
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
  const rect = (said: string): string =>
    `<w:p><w:r><w:pict><v:rect ${VML} fillcolor="red" style="position:absolute;width:50pt;height:50pt" ${said}/></w:pict></w:r></w:p>`;
  const tblOf = (said: string): string =>
    row(p(t('A'))).replace('<w:tblPr>', `<w:tblPr><w:tblpPr w:tblpX="20"/>${said}`);

  it('is read from DrawingML, VML and a table', () => {
    expect(floatOf(p(at(1, 1, alone)))).toMatchObject({ noOverlap: true });
    expect(floatOf(p(at(1, 1)))).not.toHaveProperty('noOverlap');
    const off = p(at(1, 1)).replace('allowOverlap="1"', 'allowOverlap="false"');
    expect(floatOf(off)).toMatchObject({ noOverlap: true });
    expect(floatOf(rect('o:allowoverlap="f"'))).toMatchObject({ noOverlap: true });
    expect(floatOf(rect(''))).not.toHaveProperty('noOverlap');
    expect(floatOf(tblOf('<w:tblOverlap w:val="never"/>'))).toMatchObject({ noOverlap: true });
    expect(floatOf(tblOf('<w:tblOverlap w:val="overlap"/>'))).not.toHaveProperty('noOverlap');
  });

  it('is written back', async () => {
    const back = async (body: string): Promise<string> => {
      const read = Ream.parse(buildDocxFromBody(body, { images: { rIdP: PNG } }));
      const part = unzipSync(await read.convert('docx'))['word/document.xml'];
      return new TextDecoder().decode(part);
    };
    expect(await back(p(at(1, 1, alone)))).toContain('allowOverlap="0"');
    expect(await back(p(at(1, 1)))).toContain('allowOverlap="1"');
    const never = '<w:tblOverlap w:val="never"/>';
    expect(await back(tblOf(never))).toMatch(/<w:tblpPr [^>]*\/><w:tblOverlap w:val="never"\/>/u);
    expect(await back(tblOf(''))).not.toContain('tblOverlap');
  });

  it('is read from a .doc where it is stated', () => {
    const said = (bools?: number): unknown => {
      const { doc } = readDoc(
        buildDoc([{ text: '\u0008Text\r', compressed: false }], {
          shapes: [
            {
              cp: 0,
              rectTwips: [0, 0, 1440, 1440],
              type: 1,
              props: [
                [0x0181, 0x0000ff],
                ...(bools === undefined ? [] : [[0x03bf, bools] as const]),
              ],
            },
          ],
        }),
      );
      const el = doc.body.find((e) => e.kind === 'shape');
      return el?.kind === 'shape' ? el.shape.float : undefined;
    };
    expect(said(0x02000000)).toMatchObject({ noOverlap: true });
    for (const bools of [undefined, 0x02000200, 0, 0x00000200]) {
      expect(said(bools)).toBeDefined();
      expect(said(bools)).not.toHaveProperty('noOverlap');
    }
  });
});
