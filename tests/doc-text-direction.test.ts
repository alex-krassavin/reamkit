import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

// Which way the lines of a .doc's cells, frames and sections run ([MS-DOC] TextFlow), by the
// numbers Word has for the directions of a .docx: 1 tbRl, 3 btLr, 4 lrTbV, 5 tbRlV.

const CM = '\u0007';
const UPRIGHT = 'East Asian letters upright in vertical lines lie on their side';
const LEVEL = 'the lines of a section that run down are drawn level';
const CODES = [0, 1, 2, 3, 4, 5, 6, 7];

const details = (ream: Ream): ReadonlyArray<string> =>
  ream.losses.map(({ detail }) => detail).filter((d) => d === UPRIGHT || d === LEVEL);
const written = async (ream: Ream): Promise<ReadonlyArray<string | undefined>> => {
  const xml = strFromU8(unzipSync(await ream.convert('docx'))['word/document.xml']!);
  return [...xml.matchAll(/<w:textDirection w:val="([^"]*)"/gu)].map(([, val]) => val);
};

describe('the direction of a .doc’s cells', () => {
  const row = (
    flows: ReadonlyArray<number>,
    stated: ReadonlyArray<readonly [number, number, number]> = [],
    text = '縦',
  ): Ream =>
    Ream.parse(
      buildDoc([{ text: flows.map(() => `${text}${CM}`).join(''), compressed: false }], {
        paraRuns: flows.map((_, i) => ({
          length: text.length + 1,
          inTable: true,
          ...(i < flows.length - 1
            ? {}
            : {
                rowEnd: true,
                cellEdgesTwips: [0, ...flows].map((_edge, k) => k * 720),
                cellTc: flows.map((textFlow) => ({ textFlow })),
                cellTextFlows: stated,
              }),
        })),
      }),
    );
  const directions = (ream: Ream): ReadonlyArray<string | undefined> => {
    const [table] = ream.flow.body.flatMap((el) => (el.kind === 'table' ? [el.table] : []));
    return table!.rows[0]!.cells.map(({ properties: { textDirection, uprightEastAsian } }) =>
      uprightEastAsian ? `${textDirection ?? ''} upright` : textDirection,
    );
  };

  it('is the one their descriptors state', async () => {
    const all = row(CODES);
    const level = undefined;
    expect(directions(all)).toEqual([
      level,
      'vert',
      level,
      'vert270',
      level,
      'vert upright',
      level,
      level,
    ]);
    expect(await written(all)).toEqual(['tbRl', 'btLr', 'tbRlV']);
  });

  it('is the one a range of cells is given apart, over the descriptors’', () => {
    expect(directions(row([0, 0, 0, 0], [[1, 3, 5]]))).toEqual([
      undefined,
      'vert upright',
      'vert upright',
      undefined,
    ]);
    // The last that names a cell counts, and level is a direction too.
    expect(
      directions(
        row(
          [1, 1, 1],
          [
            [0, 2, 3],
            [1, 2, 0],
          ],
        ),
      ),
    ).toEqual(['vert270', undefined, 'vert']);
  });

  it('is told of where East Asian letters stand upright', () => {
    expect(CODES.filter((code) => details(row([code])).length > 0)).toEqual([5]);
    expect(details(row([5], [], 'ab'))).toEqual([]);
  });
});

describe('the direction of a .doc’s frames', () => {
  const framed = (textFlow: number, more = { widthTwips: 600 }): Ream =>
    Ream.parse(
      buildDoc([{ text: '縦\rb\r', compressed: false }], {
        paraRuns: [{ length: 2, frame: { ...more, textFlow } }, { length: 2 }],
      }),
    );
  const direction = (ream: Ream): string | undefined => {
    const [first] = ream.flow.body;
    return first?.kind === 'paragraph' ? first.paragraph.properties.textDirection : 'none';
  };

  it('is the one the paragraph states', async () => {
    expect(CODES.map((code) => direction(framed(code)))).toEqual([
      undefined,
      'tbRl',
      undefined,
      'btLr',
      undefined,
      'tbRlV',
      undefined,
      undefined,
    ]);
    expect(await written(framed(5))).toEqual(['tbRlV']);
    expect(CODES.filter((code) => details(framed(code)).length > 0)).toEqual([5]);
  });

  it('is none of a paragraph in no frame', () => {
    expect(direction(framed(1, { widthTwips: 0 }))).toBeUndefined();
  });
});

describe('the direction of a section', () => {
  const sections = (...flows: ReadonlyArray<number>): Ream =>
    Ream.parse(
      buildDoc([{ text: `${flows.map(() => '縦').join('\f')}\r`, compressed: false }], {
        sections: flows.map((flow) => ({
          length: 2,
          sprms: Uint8Array.from([0x33, 0x50, flow, 0]), // sprmSTextFlow
        })),
      }),
    );
  it('is the one a .doc’s section states', async () => {
    const seen = await Promise.all(
      CODES.map(async (code) => [...details(sections(code)), ...(await written(sections(code)))]),
    );
    expect(seen).toEqual([[], [UPRIGHT, 'tbRl'], [], ['btLr'], [], [LEVEL, 'tbRlV'], [], []]);
    // Each of several has its own.
    expect(sections(1, 0, 3).flow.sections.map((s) => s.properties.textDirection)).toEqual([
      'tbRl',
      undefined,
      'btLr',
    ]);
  });

  it('is told of in a .docx where its lines run from the left, and goes back as it came', async () => {
    const docx = (val: string): Ream =>
      Ream.parse(
        buildDocxFromBody(
          `<w:p><w:r><w:t>a</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:textDirection w:val="${val}"/></w:sectPr>`,
        ),
      );
    for (const val of ['tbRlV', 'tbLrV']) {
      expect([...details(docx(val)), ...(await written(docx(val)))]).toEqual([LEVEL, val]);
    }
    for (const val of ['tbRl', 'btLr']) {
      expect([...details(docx(val)), ...(await written(docx(val)))]).toEqual([val]);
    }
  });
});
