import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { RunProperties } from '@/core/document-model';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { PdfDict } from '@/pdf/objects';
import { Ream } from '@/core/converter/ream';
import { withPlainLetters } from '@/core/style-cascade/libreoffice-letters';
import { parseTtf } from '@/core/font';
import { PdfFile } from '@/pdf-reader/document';

// §21.1.2.3.9 — what the letters of a slide are painted with: a fill of one
// colour, of a sweep of them or none, how far the page shows through it, a line
// round them and one through them. The rules are PowerPoint's, by the thumbnails
// tdf114848.pptx, tdf118776.pptx and tdf125573_FontWorkScaleX.pptx carry, and
// under 'libreoffice' LibreOffice's.

interface Point {
  readonly x: number;
  readonly y: number;
}
type Matrix = readonly [number, number, number, number, number, number];

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const solid = (hex: string, alpha?: number): string =>
  `<a:solidFill><a:srgbClr val="${hex}">` +
  `${alpha === undefined ? '' : `<a:alpha val="${alpha}"/>`}</a:srgbClr></a:solidFill>`;
const stops = (...hexes: ReadonlyArray<string>): string =>
  hexes
    .map((hex, i) => {
      const at = Math.round((i * 100000) / Math.max(1, hexes.length - 1));
      return `<a:gs pos="${at}"><a:srgbClr val="${hex}"/></a:gs>`;
    })
    .join('');
const sweep = (...hexes: ReadonlyArray<string>): string =>
  `<a:gradFill><a:gsLst>${stops(...hexes)}</a:gsLst><a:lin ang="5400000"/></a:gradFill>`;
const RED_TO_BLUE = sweep('FF0000', 'FF0000', '0000FF');
const NONE = '<a:noFill/>';
const ln = (inner: string, attrs = 'w="25400"'): string => `<a:ln ${attrs}>${inner}</a:ln>`;

const run = (rPr: string, attrs = '', text = 'words'): string =>
  `<a:r><a:rPr lang="en-US" sz="4000" ${attrs}>${rPr}</a:rPr><a:t>${text}</a:t></a:r>`;
const box = (paragraphs: string, bodyPr = '<a:bodyPr/>', xfrm = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="5" name="B"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>' +
  `<a:xfrm ${xfrm}><a:off x="914400" y="914400"/><a:ext cx="3000000" cy="1500000"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>${bodyPr}<a:lstStyle/>` +
  `${paragraphs}</p:txBody></p:sp>`;
const p = (runs: string, pPr = ''): string => `<a:p>${pPr}${runs}</a:p>`;
const ARCH = '<a:bodyPr><a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp></a:bodyPr>';

/** The words of a deck of one box, whose own list style is under them, as its reader has them. */
const read = (rPr: string, attrs = '', under = ''): RunProperties => {
  const list = `<a:lstStyle><a:lvl1pPr><a:defRPr>${under}</a:defRPr></a:lvl1pPr></a:lstStyle>`;
  const slide = box(p(run(rPr, attrs))).replace('<a:lstStyle/>', list);
  return wordsOf(buildPptx([slide], { layoutMaster: {} }))[0]!;
};

const wordsOf = (deck: Uint8Array): Array<RunProperties> =>
  Ream.parse(deck).flow.body.flatMap((el) =>
    (el.kind === 'shape' ? (el.shape.text?.content ?? []) : []).flatMap((inner) =>
      inner.kind === 'paragraph' ? inner.paragraph.runs.map((r) => r.properties) : [],
    ),
  );

const convert = (slide: string, format: 'pdf' | 'svg' | 'html', layoutProfile?: LayoutProfile) =>
  Ream.parse(buildPptx([slide])).convert(format, {
    fonts: FONTS,
    ...(layoutProfile ? { layoutProfile } : {}),
  });
const text = async (slide: string, format: 'svg' | 'html', profile?: LayoutProfile) =>
  new TextDecoder().decode(await convert(slide, format, profile));

describe('the letters of a slide', () => {
  it('are struck through, once or twice, and not where a run says so', () => {
    expect(read('', 'strike="sngStrike"').strike).toBe(true);
    expect(read('', 'strike="sngStrike"').doubleStrike ?? false).toBe(false);
    expect(read('', 'strike="dblStrike"')).toMatchObject({ strike: true, doubleStrike: true });
    expect(read('', 'strike="noStrike"').strike).toBe(false);
    // …nor twice where only what is under it does.
    const twice = '<a:lstStyle><a:lvl1pPr><a:defRPr strike="dblStrike"/></a:lvl1pPr></a:lstStyle>';
    const slide = (attrs: string): string => box(p(run('', attrs))).replace('<a:lstStyle/>', twice);
    const once = (attrs: string): RunProperties =>
      wordsOf(buildPptx([slide(attrs)], { layoutMaster: {} }))[0]!;
    expect(once('')).toMatchObject({ strike: true, doubleStrike: true });
    expect(once('strike="sngStrike"').doubleStrike ?? false).toBe(false);
    expect(once('strike="noStrike"').strike).toBe(false);
  });

  it('have a line round them, three quarters of a point wide where it states no width', () => {
    expect(read(ln(solid('00B050'))).textOutline).toEqual({ colorHex: '00B050', widthPt: 2 });
    expect(read(ln(solid('00B050'), '')).textOutline).toEqual({
      colorHex: '00B050',
      widthPt: 0.75,
    });
    // One in a sweep is drawn in the colour it comes to; one of no fill is
    // stated so; and one that names none says nothing.
    expect(read(ln(sweep('FF0000', '0000FF'))).textOutline?.colorHex).toBe('800080');
    const under = ln(solid('00B050'));
    expect(read(ln(NONE), '', under).textOutline).toBeUndefined();
    expect(read(ln(''), '', under).textOutline?.colorHex).toBe('00B050');
    expect(read(ln('')).textOutline).toBeUndefined();
  });

  it('let the page through as far as their fill does, and wholly where they have none', () => {
    expect(read(solid('FFFFFF', 50000))).toMatchObject({ colorHex: 'FFFFFF', textAlpha: 0.5 });
    expect(read(NONE).textAlpha).toBe(0);
    expect(read(solid('FF0000')).textAlpha).toBeUndefined();
  });

  it('are filled with a sweep of colours, and with one where all its stops are alike', () => {
    const swept = read(sweep('FF0000', '0000FF'));
    expect(swept.textGradient).toMatchObject({
      kind: 'linear',
      angle: 90,
      stops: [
        { offset: 0, colorHex: 'FF0000' },
        { offset: 1, colorHex: '0000FF' },
      ],
    });
    const plain = read(sweep('1F497D', '1F497D'));
    expect(plain.colorHex).toBe('1F497D');
    expect(plain.textGradient).toBeUndefined();
  });

  it('have one fill: what a list style paints them with goes whole when a run paints them', () => {
    const red = read(solid('FF0000'), '', sweep('00FF00', '0000FF'));
    expect(red).toMatchObject({ colorHex: 'FF0000' });
    expect(red.textGradient).toBeUndefined();
    expect(read('', '', sweep('00FF00', '0000FF')).textGradient).toBeDefined();
    expect(read(solid('FF0000'), '', NONE).textAlpha).toBeUndefined();
    expect(read('', '', NONE).textAlpha).toBe(0);
  });

  it('leave a bullet with a colour of its own filled with it', () => {
    const pPr =
      '<a:pPr marL="342900" indent="-342900"><a:buClr><a:srgbClr val="C00000"/></a:buClr>' +
      '<a:buChar char="•"/></a:pPr>';
    const [bullet, words] = wordsOf(buildPptx([box(p(run(ln(solid('00B050')) + NONE), pPr))]));
    expect(bullet).toMatchObject({ colorHex: 'C00000' });
    expect(bullet!.textAlpha).toBeUndefined();
    expect(words!.textAlpha).toBe(0);
  });

  it('are drawn in the PDF by their line alone, or not at all', async () => {
    const shown = async (rPr: string): Promise<string> => (await pageOf(box(p(run(rPr))))).content;
    expect(await shown(ln(solid('00B050')) + NONE)).toMatch(/1 Tr 2 w[\s\S]* RG/u);
    expect(await shown(NONE)).toContain('3 Tr');
    expect(await shown(ln(solid('00B050')) + solid('FF0000'))).toContain('2 Tr 2 w');
  });
});

/** The first page of a slide's PDF: its content, and the patterns it names. */
async function pageOf(slide: string) {
  const file = PdfFile.parse(await convert(slide, 'pdf'));
  const page = file.pages()[0]!;
  const patterns = file.get(page.resources!, 'Pattern') as PdfDict | undefined;
  return { file, patterns, content: new TextDecoder('latin1').decode(file.pageContent(page)) };
}

describe('a sweep of colours in letters', () => {
  /** The line each pattern the page's letters are filled with runs along, on the page. */
  async function sweeps(slide: string): Promise<Array<{ from: Point; to: Point }>> {
    const { file, patterns, content } = await pageOf(slide);
    return [...content.matchAll(/\/Pattern cs \/(Sh\d+) scn/gu)].map(([, name]) => {
      const pattern = file.resolve(patterns!.get(name!)!) as PdfDict;
      const [a, b, c, d, e, f] = pattern.get('Matrix') as ReadonlyArray<number> as Matrix;
      const shading = file.resolve(pattern.get('Shading')!) as PdfDict;
      const at = shading.get('Coords') as ReadonlyArray<number>;
      const place = (x: number, y: number): Point => ({
        x: a * x + c * y + e,
        y: b * x + d * y + f,
      });
      return { from: place(at[0]!, at[1]!), to: place(at[2]!, at[3]!) };
    });
  }
  // The face's whole line, its gap over the letters, at 40 pt.
  const { ascender, descender, lineGap, unitsPerEm } = parseTtf(FONTS.regular);
  const TALL = ((ascender + lineGap - descender) / unitsPerEm) * 40;

  it('runs whole over every line of them', async () => {
    const lines = await sweeps(box(p(run(RED_TO_BLUE)) + p(run(RED_TO_BLUE))));
    expect(lines).toHaveLength(2);
    for (const { from, to } of lines) expect(from.y - to.y).toBeCloseTo(TALL, 1);
    expect(lines[0]!.from.y - lines[1]!.from.y).toBeGreaterThan(40);
  });

  it('is one for the letters side by side that have the same, and another beside them', async () => {
    const across = (rPr: string): string => rPr.replace('ang="5400000"', 'ang="0"');
    const [first, ...others] = await sweeps(
      box(p(run(across(RED_TO_BLUE), '', 'ab') + run(across(RED_TO_BLUE), 'b="0"', 'cd'))),
    );
    expect(others).toHaveLength(0);
    const [alone] = await sweeps(box(p(run(across(RED_TO_BLUE), '', 'ab'))));
    expect(first!.to.x - first!.from.x).toBeGreaterThan(1.5 * (alone!.to.x - alone!.from.x));
    const apart = p(run(across(RED_TO_BLUE), '', 'ab') + run(across(sweep('00FF00', '0000FF'))));
    expect(await sweeps(box(apart))).toHaveLength(2);
  });

  it('runs over the whole line, its plain words too, but not the blanks at its end', async () => {
    const across = RED_TO_BLUE.replace('ang="5400000"', 'ang="0"');
    const widthOf = async (runs: string): Promise<number> => {
      const [first, ...others] = await sweeps(box(p(runs)));
      expect(others).toHaveLength(0);
      return first!.to.x - first!.from.x;
    };
    const swept = run(across, '', 'ab');
    const alone = await widthOf(swept);
    expect(await widthOf(`${run('', '', 'ab')}${swept}${run('', '', 'ab')}`)).toBeCloseTo(
      3 * alone,
      0,
    );
    expect(await widthOf(run(across, '', 'ab   '))).toBeCloseTo(alone, 1);
  });

  it('is as high as the line of the largest letters on it, plain ones too', async () => {
    const small = `<a:r><a:rPr lang="en-US" sz="1200">${RED_TO_BLUE}</a:rPr><a:t>ab</a:t></a:r>`;
    const [among] = await sweeps(box(p(small + run('', '', 'ab'))));
    expect(among!.from.y - among!.to.y).toBeCloseTo(TALL, 1);
  });

  it('turns with its box', async () => {
    const [turned] = await sweeps(box(p(run(RED_TO_BLUE)), '<a:bodyPr/>', 'rot="5400000"'));
    expect(Math.abs(turned!.from.y - turned!.to.y)).toBeLessThan(0.01);
    // Turned a quarter to the right, the top of the letters is on their right.
    expect(turned!.from.x - turned!.to.x).toBeCloseTo(TALL, 1);
  });

  it('runs over the box a warped line is bent into, and over the letters along an arc', async () => {
    const warped = (preset: string): string =>
      `<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:prstTxWarp prst="${preset}"><a:avLst/></a:prstTxWarp></a:bodyPr>`;
    // The box is 1500000 EMU tall.
    const [bent] = await sweeps(box(p(run(RED_TO_BLUE)), warped('textPlain')));
    expect(bent!.from.y - bent!.to.y).toBeCloseTo(1500000 / 12700, 0);
    const [arched] = await sweeps(box(p(run(RED_TO_BLUE)), warped('textArchDown')));
    expect(arched!.from.y - arched!.to.y).toBeLessThan(bent!.from.y - bent!.to.y - 20);
  });

  it('is laid under the letters of an SVG and an HTML page', async () => {
    const slide = box(p(run(RED_TO_BLUE)));
    const svg = await text(slide, 'svg');
    expect(svg).toMatch(/<mask id="(sweep\d+)">[\s\S]*fill="#FFFFFF"[\s\S]*<g mask="url\(#\1\)">/u);
    expect(svg).toMatch(/<rect transform="matrix\([^"]*" [^>]*fill="url\(#sweep\d+g\)"/u);
    const html = await text(slide, 'html');
    expect(html).toContain(
      'background-image:linear-gradient(180deg,#FF0000 0%,#FF0000 50%,#0000FF 100%)',
    );
    expect(html).toContain('background-clip:text');
  });

  it('is under the line round the letters, as wide as it is however far they are stretched', async () => {
    const outlined = p(run(ln(solid('00B050')) + RED_TO_BLUE, '', 'a'));
    const svg = await text(box(outlined, ARCH), 'svg');
    // The letter's own path as it stands on the page, not a stretched pen.
    expect(svg).toMatch(/<path d="M [^"]*" fill="none" stroke="#00B050" stroke-width="2"\/>/u);
    expect(svg).not.toContain('vector-effect');
  });
});

describe('the lines under and through the letters of a slide', () => {
  const RULED = 'u="sng" strike="sngStrike"';
  /** The lines of a box's one run, in the SVG: where each is, its colour and its opacity. */
  const rules = async (rPr: string, attrs = RULED): Promise<Array<ReadonlyArray<unknown>>> => {
    const svg = await text(box(p(run(rPr, attrs))), 'svg');
    return [
      ...svg.matchAll(/<rect [^>]*y="([\d.]+)"[^>]*fill="#(\w+)"(?: opacity="([\d.]+)")?\/>/gu),
    ]
      .filter(([, , hex]) => hex !== 'FFFFFF')
      .map(([, y, hex, opacity]) => [Number(y), hex, opacity]);
  };
  const looks = async (rPr: string, attrs?: string): Promise<Array<ReadonlyArray<unknown>>> =>
    (await rules(rPr, attrs)).map(([, ...look]) => look);

  const CLEAR = solid('C00000', 30000);

  it('are as see-through as they are, and not there where they are not', async () => {
    expect(await looks(solid('C00000'))).toEqual([
      ['C00000', undefined],
      ['C00000', undefined],
    ]);
    expect(await looks(CLEAR)).toEqual([
      ['C00000', '0.3'],
      ['C00000', '0.3'],
    ]);
    expect(await looks(NONE)).toEqual([]);
  });

  it('are solid under them in a colour of its own', async () => {
    const blue = `<a:uFill>${solid('0000FF')}</a:uFill>`;
    expect(await looks(CLEAR + blue)).toEqual([
      ['0000FF', undefined],
      ['C00000', '0.3'],
    ]);
  });

  /** The boxes of a run's lines in the SVG, beside plain words, from the baseline down. */
  const boxes = async (attrs: string, rPr = solid('C00000'), profile?: LayoutProfile) => {
    const slide = box(p(run('', '', 'on ') + run(rPr, attrs)));
    const svg = await text(slide, 'svg', profile);
    const [, baseline] = /<text x="[^"]*" y="([\d.]+)"[^>]*>on /u.exec(svg)!;
    const found = [
      ...svg.matchAll(/<rect [^>]*?y="([\d.]+)" width="([\d.]+)" height="([\d.]+)"/gu),
    ];
    return found
      .map(([, y, width, height]) => ({
        top: Number(y) - Number(baseline),
        width: Number(width),
        height: Number(height),
      }))
      .filter(({ height }) => height < 10);
  };
  const { underline, strikeout, unitsPerEm } = parseTtf(FONTS.regular);
  const at = (units: number, sizePt = 40): number => (units * sizePt) / unitsPerEm;

  it('stand where the face says, and are as deep', async () => {
    const [under, through] = await boxes(RULED);
    expect(under!.top).toBeCloseTo(at(-underline!.position), 1);
    expect(under!.height).toBeCloseTo(at(underline!.thickness), 1);
    expect(through!.top).toBeCloseTo(at(-strikeout!.position), 1);
    expect(through!.height).toBeCloseTo(at(strikeout!.thickness), 1);
  });

  it('go up and down with raised and lowered letters, both of them', async () => {
    const small = 40 * (2 / 3);
    for (const share of [30, -25]) {
      const [under, through] = await boxes(`${RULED} baseline="${share * 1000}"`);
      const rise = (share / 100) * 40;
      expect(under!.top).toBeCloseTo(at(-underline!.position, small) - rise, 0);
      expect(through!.top).toBeCloseTo(at(-strikeout!.position, small) - rise, 0);
    }
  });

  it('are two where the run asks for two, at either side of the place of one', async () => {
    const [one, , ...none] = await boxes(RULED);
    expect(none).toHaveLength(0);
    const [first, second, over, below] = await boxes('u="dbl" strike="dblStrike"');
    expect(first!.top).toBeLessThan(one!.top);
    expect(second!.top).toBeGreaterThan(one!.top);
    expect(first!.height).toBeCloseTo(one!.height / 2, 1);
    const deep = at(strikeout!.thickness);
    expect(below!.top - over!.top).toBeCloseTo(2 * deep, 1);
    expect((below!.top + over!.top) / 2).toBeCloseTo(at(-strikeout!.position), 1);
  });

  it('have the line round the letters round them, once round all the words', async () => {
    const outlined = ln(solid('00B050')) + NONE;
    const svg = await text(box(p(run(outlined, RULED, 'two words'))), 'svg');
    const drawn = [...svg.matchAll(/<rect [^>]*fill="none" stroke="#00B050" stroke-width="2"/gu)];
    expect(drawn).toHaveLength(2);
    const { content } = await pageOf(box(p(run(outlined, RULED, 'two words'))));
    expect(content).toMatch(/2 w 1 j\n[\d. ]+ re S\n[\d. ]+ re S\nQ/u);
    expect(content).not.toContain(' re f');
  });

  it('are parts of the sweep of colours in the letters', async () => {
    const { content } = await pageOf(box(p(run(RED_TO_BLUE, RULED))));
    expect(content).toMatch(/\/Pattern cs \/(Sh\d+) scn\n[\d. ]+ re f\n[\d. ]+ re f\nQ/u);
    const svg = await text(box(p(run(RED_TO_BLUE, RULED))), 'svg');
    expect(svg).toMatch(/<mask id="sweep\d+"><rect [^>]*fill="#FFFFFF"\/><rect /u);
    // But for one under them in a colour of its own.
    const blue = `<a:uFill>${solid('0000FF')}</a:uFill>`;
    expect(await looks(RED_TO_BLUE + blue)).toContainEqual(['0000FF', undefined]);
  });

  it('are as they were under LibreOffice', async () => {
    const [under, through] = await boxes(RULED, solid('C00000'), 'libreoffice');
    expect(under!.height).toBeCloseTo(40 * 0.06, 1);
    expect(through!.height).toBeCloseTo(40 * 0.06, 1);
  });

  it('are so in the PDF, whole or in pieces', async () => {
    const drawn = async (attrs: string): Promise<string> =>
      (await pageOf(box(p(run(CLEAR, attrs))))).content;
    expect(await drawn(RULED)).toMatch(
      /q\n\/GSa0 gs\n[\d. ]+ re f\nQ\nq\n\/GSa0 gs\n[\d. ]+ re f\nQ/u,
    );
    expect(await drawn('u="dash"')).toMatch(/q\n\/GSa0 gs\n(?:[\d. ]+ m [\d. l]+ h ?)+f\nQ/u);
    expect(await drawn('')).not.toContain('/GSa0 gs');
  });
});

describe('the letters of a slide under LibreOffice', () => {
  const plain = (rPr: string): RunProperties => withPlainLetters(read(rPr));

  it('have the colour of the line round them where it is less see-through than they are', () => {
    const line = ln(solid('99FF66'));
    expect(plain(line + solid('FFFFFF', 50000))).toMatchObject({ colorHex: '99FF66' });
    expect(plain(line + NONE)).toMatchObject({ colorHex: '99FF66' });
    expect(plain(line + NONE).textAlpha).toBeUndefined();
    expect(plain(line + solid('FF0000'))).toMatchObject({ colorHex: 'FF0000' });
    expect(plain(line + solid('FF0000')).textOutline).toBeUndefined();
  });

  it('have one stop of a gradient, and are not there without a fill or a line', () => {
    expect(plain(sweep('FF0000', '0000FF')).colorHex).toBe('FF0000');
    expect(plain(sweep('FF0000', '00FF00', '0000FF')).colorHex).toBe('00FF00');
    expect(plain(sweep('FF0000', '0000FF')).textGradient).toBeUndefined();
    expect(plain(NONE).textAlpha).toBe(0);
  });

  it('keep their fill and their line in WordArt', async () => {
    const outlined = p(run(ln(solid('00B050')) + solid('FF0000')));
    expect(await text(box(outlined), 'svg', 'libreoffice')).not.toContain('stroke="#00B050"');
    expect(await text(box(outlined), 'svg')).toContain('stroke="#00B050"');
    expect(await text(box(outlined, ARCH), 'svg', 'libreoffice')).toContain('stroke="#00B050"');
  });
});
