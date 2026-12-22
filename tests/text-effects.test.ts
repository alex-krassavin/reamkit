import { readFileSync } from 'node:fs';

import { XMLParser } from 'fast-xml-parser';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Paragraph, RunProperties } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { flowAsTypeset } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { resolveRunProperties } from '@/core/style-cascade';
import { parseRunProperties } from '@/word';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// [MS-DOCX] §2.6.1 — `w14:textFill` and `w14:textOutline`. The rules are Word
// for Mac's print of our probes tof15, tof14 and tof12, which are alike.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '@_' });
const solid = (hex: string, inner = ''): string =>
  `<w14:solidFill><w14:srgbClr w14:val="${hex}">${inner}</w14:srgbClr></w14:solidFill>`;
const fill = (inner: string): string => `<w14:textFill>${inner}</w14:textFill>`;
const line = (inner: string, width = 'w14:w="12700"'): string =>
  `<w14:textOutline ${width}>${inner}</w14:textOutline>`;
const RED = '<w:color w:val="FF0000"/>';
const GREEN = fill(solid('00AA00'));
const BLUE = line(solid('0000FF'));
const NONE = '<w14:noFill/>';

const read = (inner: string): RunProperties =>
  parseRunProperties((parser.parse(`<w:rPr>${inner}</w:rPr>`) as Record<string, unknown>)['w:rPr']);

describe('a run whose letters have a fill and a line of their own', () => {
  it('is drawn in the fill, over the colour it states', () => {
    expect(read(RED + GREEN)).toEqual({ colorHex: '00AA00', plainColor: { colorHex: 'FF0000' } });
    // The automatic colour is not automatic once the letters are filled.
    expect(read(`<w:color w:val="auto"/>${GREEN}`)).toEqual({
      colorHex: '00AA00',
      plainColor: { colorHex: '000000', colorAuto: true },
    });
    const themed = `<w14:solidFill><w14:schemeClr w14:val="accent1"><w14:lumMod w14:val="50000"/></w14:schemeClr></w14:solidFill>`;
    const plain = read(fill(themed.replace(/<w14:lumMod[^>]*>/u, ''))).colorHex;
    expect(plain).toMatch(/^[0-9A-F]{6}$/u);
    expect(read(fill(themed)).colorHex).not.toBe(plain);
  });

  it('lets the page through by as much as `w14:alpha` says, or whole', () => {
    expect(read(fill(solid('00AA00', '<w14:alpha w14:val="30000"/>')))).toMatchObject({
      colorHex: '00AA00',
      textAlpha: 0.7,
    });
    expect(read(RED + fill(NONE))).toEqual({ colorHex: 'FF0000', textAlpha: 0 });
  });

  it('takes the mean of a gradient', () => {
    const stop = (pos: number, hex: string) =>
      `<w14:gs w14:pos="${String(pos)}"><w14:srgbClr w14:val="${hex}"/></w14:gs>`;
    const gradient = `<w14:gradFill><w14:gsLst>${stop(0, 'FF0000')}${stop(100000, '0000FF')}</w14:gsLst></w14:gradFill>`;
    expect(read(fill(gradient)).colorHex).toBe('800080');
    expect(read(line(gradient)).textOutline?.colorHex).toBe('800080');
  });

  it('has a line as wide as it says; none at no width; black where no fill is named', () => {
    expect(read(BLUE).textOutline).toEqual({ colorHex: '0000FF', widthPt: 1 });
    for (const none of [
      line(solid('0000FF'), ''),
      line(solid('0000FF'), 'w14:w="0"'),
      line(NONE, 'w14:w="9525"'),
    ]) {
      expect(read(none).textOutline?.widthPt).toBe(0);
    }
    expect(read(line('')).textOutline).toEqual({ colorHex: '000000', widthPt: 1 });
    // A line the page shows through, in the one colour it is given on white.
    expect(read(line(solid('0000FF', '<w14:alpha w14:val="50000"/>'))).textOutline?.colorHex).toBe(
      '8080FF',
    );
  });

  it('keeps white letters that show by their shadow or glow to be seen', () => {
    const white = fill(solid('FFFFFF'));
    const shadow = `<w14:shadow w14:blurRad="63500"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>`;
    const glow = `<w14:glow w14:rad="63500"><w14:srgbClr w14:val="0000FF"/></w14:glow>`;
    const edgeOf = (rPr: string) => read(rPr).textOutline;
    expect(edgeOf(shadow + line(solid('FFFFFF')) + white)).toEqual({
      colorHex: '999999',
      widthPt: 0.4,
    });
    expect(edgeOf(glow + white)?.colorHex).toBe('0000FF');
    // White on white in Word as well; and letters seen without their shadow.
    expect(edgeOf(white)).toBeUndefined();
    expect(edgeOf(shadow + GREEN)).toBeUndefined();
    expect(edgeOf(shadow + fill(NONE))).toBeUndefined();
    expect(edgeOf(shadow + BLUE + white)?.colorHex).toBe('0000FF');
  });

  it('leaves alone what it cannot read', () => {
    expect(read(`${RED}<w14:textFill/>${fill(solid('nonsense'))}`)).toEqual({ colorHex: 'FF0000' });
  });
});

const STYLES =
  `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
  `<w:style w:type="paragraph" w:styleId="PFilled"><w:name w:val="PFilled"/><w:rPr>${GREEN}</w:rPr></w:style>` +
  `<w:style w:type="character" w:styleId="Filled"><w:name w:val="Filled"/><w:rPr>${GREEN}</w:rPr></w:style>` +
  `<w:style w:type="character" w:styleId="Pale"><w:name w:val="Pale"/><w:rPr>${fill(solid('00AA00', '<w14:alpha w14:val="50000"/>'))}</w:rPr></w:style>` +
  `<w:style w:type="character" w:styleId="Lined"><w:name w:val="Lined"/><w:rPr>${BLUE}</w:rPr></w:style>`;
const run = (rPr: string, text = 'HEB'): string =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r>`;
const docOf = (body: string): Uint8Array => buildDocxFromBody(body, { stylesXml: STYLES });
const paragraphs = (flow: FlowDoc): Array<Paragraph> =>
  flow.body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
const lookOf = (flow: FlowDoc) => {
  const [paragraph] = paragraphs(flow);
  const { colorHex, textAlpha, textOutline } = resolveRunProperties(
    paragraph!.runs[0]!.properties,
    paragraph!.properties,
    flow.styles,
  );
  return {
    colorHex,
    ...(textAlpha !== undefined ? { textAlpha } : {}),
    ...(textOutline ? { textOutline } : {}),
  };
};
const styled = (rPr: string, style = ''): FlowDoc =>
  readDocx(
    docOf(`<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}${run(rPr)}</w:p>`),
  ).doc;
const rStyle = (id: string): string => `<w:rStyle w:val="${id}"/>`;

describe('the fill and the line over the levels of the cascade', () => {
  it('goes by the colour or the fill nearest the run', () => {
    expect(lookOf(styled('', 'PFilled'))).toEqual({ colorHex: '00AA00' });
    expect(lookOf(styled(RED, 'PFilled'))).toEqual({ colorHex: 'FF0000' });
    expect(lookOf(styled(rStyle('Filled') + RED))).toEqual({ colorHex: 'FF0000' });
    expect(lookOf(styled(rStyle('Pale')))).toEqual({ colorHex: '00AA00', textAlpha: 0.5 });
    // A colour over a fill the page shows through is solid.
    expect(lookOf(styled(rStyle('Pale') + RED))).toEqual({ colorHex: 'FF0000' });
  });

  it("keeps a style's line under a colour, and drops it where the run says none", () => {
    const blue = { colorHex: '0000FF', widthPt: 1 };
    expect(lookOf(styled(rStyle('Lined') + RED))).toEqual({
      colorHex: 'FF0000',
      textOutline: blue,
    });
    expect(lookOf(styled(rStyle('Lined') + RED + line(NONE)))).toEqual({ colorHex: 'FF0000' });
  });
});

describe('the fill and the line on the page and in a copy', () => {
  const content = async (
    docx: Uint8Array,
    layoutProfile: 'word' | 'libreoffice' | 'ream',
  ): Promise<string> => {
    const { bytes } = await Ream.parse(docx).convertWithReport('pdf', {
      fonts: FONTS,
      layoutProfile,
    });
    const streams = Buffer.from(bytes)
      .toString('latin1')
      .split(/stream\r?\n/u);
    return streams.find((s) => / T[Jj]/u.test(s)) ?? '';
  };

  it('draws letters by their outline alone, but not as LibreOffice', async () => {
    const docx = docOf(`<w:p>${run(RED + BLUE + fill(NONE))}</w:p>`);
    for (const profile of ['word', 'ream'] as const) {
      expect(await content(docx, profile)).toMatch(/1 Tr 1 w/u);
      expect(await content(docx, profile)).toMatch(/0 0 1 RG/u);
    }
    const plain = await content(docx, 'libreoffice');
    expect(plain).not.toMatch(/[123] Tr/u);
    expect(plain).toMatch(/1 0 0 rg/u);
  });

  it('brings a watermark of outlines alone back from a copy, in each profile', async () => {
    // tdf114308.docx's DRAFT: its copy, read again, was blank.
    const mark =
      '<w:p><w:r><w:pict><v:shape id="s" type="#_x0000_t136" style="position:absolute;width:300pt;height:100pt" ' +
      'filled="f" strokecolor="#0000ff" strokeweight="1pt"><v:textpath style="font-family:Roboto" trim="t" string="HEB"/></v:shape></w:pict></w:r></w:p>';
    const docx = docOf(mark);
    const copy = writeDocx(readDocx(docx).doc).bytes;
    for (const profile of ['word', 'ream', 'libreoffice'] as const) {
      for (const page of [await content(docx, profile), await content(copy, profile)]) {
        expect(page).toMatch(/1 Tr 1 w/u);
        expect(page).toMatch(/0 0 1 RG/u);
      }
    }
  });

  it("reads as LibreOffice does under 'libreoffice': the page through the plain colour", () => {
    const look = (rPr: string, style = '') =>
      lookOf(flowAsTypeset(styled(rPr, style), 'libreoffice'));
    expect(look(RED + GREEN + BLUE)).toEqual({ colorHex: 'FF0000' });
    expect(look('', 'PFilled')).toEqual({ colorHex: '000000' });
    expect(look(RED + fill(solid('00AA00', '<w14:alpha w14:val="50000"/>')))).toEqual({
      colorHex: 'FF0000',
      textAlpha: 0.5,
    });
  });

  it('comes back from a written copy', () => {
    const half = fill(solid('00AA00', '<w14:alpha w14:val="50000"/>'));
    for (const rPr of [RED + BLUE + fill(NONE), RED + half, RED + GREEN, rStyle('Lined') + RED]) {
      const flow = styled(rPr);
      const copy = readDocx(writeDocx(flow).bytes).doc;
      expect(lookOf(copy)).toEqual(lookOf(flow));
    }
  });
});
