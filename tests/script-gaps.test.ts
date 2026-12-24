import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry, parseTtf } from '@/core/font';
import { tokenPlaces } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';

// The space between East Asian letters and the Latin ones and digits beside them, by Word's
// prints of our probes asp31 to asp34 and by LibreOffice's pages of the same files.

// A face with 漢, as wide as it is high. The Latin letters are drawn in it too, as its
// missing glyph: what they are named in is what the space goes by.
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/NotoSansJP-subset.ttf')),
};
const SIZE = 24;
const PAGE =
  '<w:sectPr><w:pgSz w:w="12000" w:h="12000"/><w:pgMar w:top="720" w:right="720" ' +
  'w:bottom="720" w:left="720" w:header="200" w:footer="200"/></w:sectPr>';
const near = (n: number | undefined): number => Math.round((n ?? NaN) * 100) / 100;

const run = (text: string, more = '', latin = 'Arial'): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="${latin}" w:hAnsi="${latin}" w:eastAsia="MS Mincho"/>${more}` +
  `<w:sz w:val="${String(2 * SIZE)}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (runs: string, pPr = ''): string => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
const parse = (body: string): Ream => Ream.parse(buildDocxFromBody(body + PAGE));

const lines = (flow: FlowDoc, layoutProfile: LayoutProfile): ReadonlyArray<TextLineItem> =>
  layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');

/** A line's tokens, and in brackets the space after one. */
const written = ({ line }: TextLineItem): string =>
  line.tokens
    .map((t) => {
      if (t.kind !== 'text') return '';
      return t.gapAfterPt === undefined ? t.text : `${t.text}[${String(near(t.gapAfterPt))}]`;
    })
    .join('');
/** The first line of these runs. */
const set = (runs: string, pPr = '', profile: LayoutProfile = 'word'): string =>
  written(lines(parse(paragraph(runs, pPr)).flow, profile)[0]!);
/** 漢A in a list whose label is 第A章, with nothing between the two. */
const labelled = (profile: LayoutProfile): string => {
  const numberingXml =
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
    '<w:numFmt w:val="upperLetter"/><w:suff w:val="nothing"/><w:lvlText w:val="第%1章"/>' +
    '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
  const body = paragraph(run('漢A'), numbered) + PAGE;
  return written(lines(Ream.parse(buildDocxFromBody(body, { numberingXml })).flow, profile)[0]!);
};
/** The line of a letter, a note's number and 漢, and the line of the note, which is 漢. */
const noted = (letter: string, profile: LayoutProfile): ReadonlyArray<string> => {
  const footnotesXml = `<w:footnote w:id="1">${paragraph('<w:r><w:footnoteRef/></w:r>' + run('漢'))}</w:footnote>`;
  const mark = '<w:r><w:footnoteReference w:id="1"/></w:r>';
  const body = paragraph(run(letter) + mark + run('漢')) + PAGE;
  return lines(Ream.parse(buildDocxFromBody(body, { footnotesXml })).flow, profile).map(written);
};
const EA = near(SIZE / 4);
/** Half the average width of a face's letters, in 2048ths of the size. */
const half = (width: number): number => near((SIZE * width) / 4096);
const ARIAL = half(904);

describe('the space beside East Asian letters in Word', () => {
  it('is a quarter of their size after them, and half an average letter after the others', () => {
    expect(set(run('漢ABC漢12漢'))).toBe(
      `漢[${String(EA)}]ABC[${String(ARIAL)}]漢[${String(EA)}]12[${String(ARIAL)}]漢`,
    );
    expect(set(run('漢A漢', '', 'Times New Roman'))).toContain(`A[${String(half(821))}]`);
    expect(set(run('漢') + run('A', '<w:b/>') + run('漢'))).toContain(`A[${String(half(980))}]`);
  });

  it('goes by the face in hand where the table has none for the one named', () => {
    const { averageWidth, unitsPerEm } = parseTtf(FONTS.regular);
    expect(averageWidth).toBeGreaterThan(0);
    expect(set(run('漢A漢', '', 'Menlo'))).toContain(
      `A[${String(half((averageWidth! * 2048) / unitsPerEm))}]`,
    );
  });

  it('is stretched with the letters, and has a quarter of what stands between them', () => {
    expect(set(run('漢A漢', '<w:w w:val="200"/>'))).toBe(
      `漢[${String(2 * EA)}]A[${String(half(2 * 904))}]漢`,
    );
    expect(set(run('漢A漢', '<w:spacing w:val="20"/>'))).toBe(
      `漢[${String(EA + 0.25)}]A[${String(near(ARIAL + 0.25))}]漢`,
    );
  });

  it('is there at letters and digits, and at no other sign', () => {
    const parts = (text: string): boolean => set(run(text)).includes('[');
    // Word's print of our probe asp34.
    for (const ch of 'aéĀắªⁿαΩµЯաกⲀ1१๓០')
      expect([ch, parts(`漢${ch}`), parts(`${ch}漢`)]).toEqual([ch, true, true]);
    for (const ch of '.,()%&-½$“’ אا٣अაʰⅣℵ™ꜰꙀᎠሀ௧߀①')
      expect([ch, parts(`漢${ch}漢`)]).toEqual([ch, false]);
    for (const ch of 'あアｱ가ゟヿㄅㆍᄀ㌀㍐㍻㎡㏿豈﨑〱ﾞｰ𠮷')
      expect([ch, parts(`A${ch}`)]).toEqual([ch, true]);
    for (const ch of '。「・ーＡ１々（ヽ゛ㇰㆠ㊀㋿㆐㇀㐀⼀〆〇〸･ﾡꥠ㈠〒￥')
      expect([ch, parts(`A${ch}A`)]).toEqual([ch, false]);
  });

  it('is not there at a letter that w:hint sets in the East Asian face', () => {
    const hinted = run('Яé', '').replace('<w:rFonts ', '<w:rFonts w:hint="eastAsia" ');
    expect(hinted).toContain('w:hint');
    expect(set(run('漢') + hinted + run('漢'))).toBe(`漢Яé[${String(ARIAL)}]漢`);
  });

  it('is there over what does not show, and from one run to the next', () => {
    const both = `漢[${String(EA)}]A[${String(ARIAL)}]漢`;
    expect(set(run('漢') + run('A') + run('漢'))).toBe(both);
    expect(set(run('漢') + run('x', '<w:vanish/>') + run('A漢'))).toBe(both);
    expect(set(run('漢\u200bA')).replace('\u200b', '')).toBe(`漢[${String(EA)}]A`);
  });

  it('is not there in the label of a list, nor between it and the text', () => {
    expect(labelled('word')).toBe(`第A章漢[${String(EA)}]A`);
    expect(labelled('libreoffice')).toBe(`第A章漢[${String(SIZE / 5)}]A`);
  });

  it('is not there beside the number of a note, in the text or in the note', () => {
    expect(noted('漢', 'word')).toEqual(['漢1漢', '1漢']);
    expect(noted('A', 'word')).toEqual(['A1漢', '1漢']);
  });

  it('is not there where the paragraph switches it off, for letters and digits apart', () => {
    const off = (name: string): string => `<w:${name} w:val="0"/>`;
    expect(set(run('漢A漢1'), off('autoSpaceDE'))).toBe(`漢A漢[${String(EA)}]1`);
    expect(set(run('漢A漢1'), off('autoSpaceDN'))).toBe(`漢[${String(EA)}]A[${String(ARIAL)}]漢1`);
    expect(set(run('漢A漢1'), off('autoSpaceDE') + off('autoSpaceDN'))).toBe('漢A漢1');
  });

  it('is not there at the end of a line, nor counted in what one holds', () => {
    // Five letters are 120pt wide; the space after them would be 6 more.
    const wide = (widthPt: number): ReadonlyArray<string> =>
      lines(
        parse(paragraph(run('漢漢漢漢漢AB'), `<w:ind w:right="${String((528 - widthPt) * 20)}"/>`))
          .flow,
        'word',
      ).map(({ line }) => {
        const text = line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
        return `${text} ${String(near(line.contentWidthPt))}`;
      });
    expect(wide(120.5)[0]).toBe('漢漢漢漢漢 120');
    expect(wide(119.5)[0]).toBe('漢漢漢漢 96');
  });

  it('moves the letters after it along, on the page and under a rule', () => {
    const [item] = lines(parse(paragraph(run('漢A漢', '<w:u w:val="single"/>'))).flow, 'word');
    const [, a, last] = tokenPlaces(item!.line);
    expect(near(a)).toBe(SIZE + EA);
    expect(near(last! - a!)).toBeGreaterThan(ARIAL + SIZE / 2);
  });
});

describe('the space beside East Asian letters in LibreOffice', () => {
  it('is a fifth of the size of the letter before it, whatever the paragraph says', () => {
    const both = `漢[${String(SIZE / 5)}]A[${String(SIZE / 5)}]漢`;
    const off = '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>';
    expect(set(run('漢A漢'), '', 'libreoffice')).toBe(both);
    expect(set(run('漢A漢'), off, 'libreoffice')).toBe(both);
    expect(set(run('漢A漢', '<w:w w:val="200"/>'), '', 'libreoffice')).toBe(both);
  });

  it('goes by the letter before the number of a note, and stands after that number', () => {
    expect(noted('漢', 'libreoffice')).toEqual(['漢1漢', '1漢']);
    expect(noted('A', 'libreoffice')).toEqual([`A1[${String(SIZE / 5)}]漢`, '1漢']);
  });
});

describe('the switches of that space', () => {
  const switches = (xml: string): ReadonlyArray<string> =>
    [...xml.matchAll(/<w:(autoSpaceD[EN]) w:val="0"\/>/gu)].map(([, name]) => name!);
  const partOf = async (ream: Ream, name: string): Promise<string> =>
    strFromU8(unzipSync(await ream.convert('docx'))[name]!);

  it('are read from a .doc', () => {
    const { flow } = Ream.parse(
      buildDoc([{ text: 'one\rtwo\r', compressed: false }], {
        paraRuns: [
          { length: 4, spaceBesideLatin: false },
          { length: 4, spaceBesideDigits: false, spaceBesideLatin: true },
        ],
      }),
    );
    expect(
      flow.body.map((el) => {
        if (el.kind !== 'paragraph') return [];
        const { spaceBesideLatin, spaceBesideDigits } = el.paragraph.properties;
        return [spaceBesideLatin, spaceBesideDigits];
      }),
    ).toEqual([
      [false, undefined],
      [true, false],
    ]);
  });

  it('are kept in a written .docx', async () => {
    const off = '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>';
    const ream = parse(paragraph(run('漢A'), off) + paragraph(run('漢B')));
    expect(switches(await partOf(ream, 'word/document.xml'))).toEqual([
      'autoSpaceDE',
      'autoSpaceDN',
    ]);
    expect(switches(await partOf(ream, 'word/styles.xml'))).toEqual([]);
  });

  it('are off in one made of slides, which have no such space', async () => {
    const slide = (text: string): string =>
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3810000" cy="2540000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      `<p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
    const styles = async (text: string): Promise<ReadonlyArray<string>> =>
      switches(await partOf(Ream.parse(buildPptx([slide(text)])), 'word/styles.xml'));
    expect(await styles('漢A')).toEqual(['autoSpaceDE', 'autoSpaceDN']);
    expect(await styles('A')).toEqual([]);
  });
});
