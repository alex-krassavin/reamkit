// EMF and WMF pictures in HTML: drawn as <svg> from the same lines, areas, words and
// bitmaps a page draws. They were left out, slide 2 of 23884_defense_FINAL_OOimport_edit
// .ppt with its whole table.

import { describe, expect, it } from 'vitest';

import { buildWmf, meta, u16, u32 } from './fixtures/build-wmf';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { MetaPicture, PicturePrim, PictureText } from '@/core/metafile/picture';
import { metafileSvg } from '@/html/metafile-svg';
import { Ream } from '@/core/converter/ream';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';

/** The left half red, with no line. */
const HALF = buildWmf(
  meta(0x02fa, [...u16(5, 0, 0), ...u32(0)]),
  meta(0x012d, u16(0)),
  meta(0x02fc, [...u16(0), ...u32(0x0000ff), ...u16(0)]),
  meta(0x012d, u16(1)),
  meta(0x041b, u16(100, 50, 0, 0)),
);
const RED = '<g fill="#FF0000"><path d="';

interface Drawing {
  readonly w?: number;
  readonly h?: number;
  readonly crop?: string;
  readonly blip?: string;
  readonly alt?: string;
}
/** A picture of the metafile, `w` by `h` pt, alone in its paragraph. */
const pic = ({ w = 100, h = 100, crop = '', blip = '', alt = '' }: Drawing = {}): string =>
  `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${String(w * 12700)}" cy="${String(h * 12700)}"/>` +
  `<wp:docPr id="1" name="P" descr="${alt}"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}">` +
  `<pic:pic xmlns:pic="${PIC}"><pic:blipFill><a:blip r:embed="rId20">${blip}</a:blip>${crop}</pic:blipFill>` +
  '<pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
/** The metafiles drawn in the HTML of a document, each with what is in it. */
const drawn = async (body: string, bytes = HALF): Promise<Array<string>> => {
  const images = { rId20: { contentType: 'image/x-wmf', bytes, extension: 'wmf' } };
  const html = await Ream.parse(buildDocxFromBody(body, { images })).convert('html');
  return new TextDecoder().decode(html).match(/<svg .*?<\/svg>/gsu) ?? [];
};

describe('a metafile in HTML', () => {
  it('is drawn in its frame, with its alternative text', async () => {
    const [svg] = await drawn(pic({ w: 200, h: 50, alt: 'half &quot;red&quot;' }));
    expect(svg).toContain('viewBox="0 0 200 50"');
    expect(svg).toContain('style="width:200pt;height:50pt" overflow="visible"');
    expect(svg).toContain('role="img" aria-label="half &quot;red&quot;"');
    expect(svg).toContain(`${RED}M 0 0 L 100 0 L 100 50 L 0 50 Z" fill-rule="evenodd"/></g>`);
  });

  it('shows the part its crop leaves, or the room it leaves', async () => {
    const [cut] = await drawn(pic({ crop: '<a:srcRect l="25000" b="50000"/>' }));
    expect(cut).toContain('viewBox="33.33 0 100 100"');
    expect(cut).toContain('overflow="hidden"');
    const [wide] = await drawn(pic({ crop: '<a:srcRect l="-100000"/>' }));
    expect(wide).toContain('viewBox="-50 0 100 100"');
  });

  it('is written once however often it is shown, but for another shape or other colours', async () => {
    const paler = '<a:lum bright="50000"/>';
    const svgs = await drawn(
      pic() +
        pic({ w: 40, h: 40 }) +
        pic({ crop: '<a:srcRect l="50000" t="50000"/>' }) +
        pic({ w: 40 }) +
        pic({ blip: paler }),
    );
    const ids = svgs.map((svg) => /<g id="([^"]*)">/u.exec(svg)?.[1]);
    const used = svgs.map((svg) => /<use href="#([^"]*)"\/>/u.exec(svg)?.[1]);
    expect(used).toEqual([undefined, ids[0], ids[0], undefined, undefined]);
    expect(new Set([ids[0], ids[3], ids[4]]).size).toBe(3);
    expect(svgs[1]).toContain('viewBox="0 0 100 100" preserveAspectRatio="none" style="width:40pt');
    expect(svgs[2]).toContain('viewBox="50 50 50 50"');
    expect(svgs[0]).toContain('fill="#FF0000"');
    expect(svgs[4]).toMatch(/fill="#(?!FF0000)[0-9A-F]{6}"/u);
  });

  it('holds its room where nothing is drawn in it', async () => {
    const [empty] = await drawn(pic(), buildWmf());
    expect(empty).toMatch(/style="width:100pt;height:100pt".*><g id="[^"]*"><\/g><\/svg>$/u);
  });
});

describe('what a metafile is drawn of', () => {
  const kit = {
    fmt: (n: number) => String(Math.round(n * 100) / 100),
    escape: (text: string) => text.replaceAll('<', '&lt;'),
    family: (name: string | undefined) => name ?? 'none',
    strokeAttrs: (stroke: { colorHex: string; widthPt: number } | undefined) =>
      stroke ? ` stroke="#${stroke.colorHex}" width="${String(stroke.widthPt)}"` : '',
    base64: (bytes: Uint8Array) => bytes.join('-'),
  };
  /** The primitives in a box of 100 by 100 units, drawn `w` by `h` pt. */
  const svgOf = (prims: ReadonlyArray<PicturePrim>, w = 100, h = 100): string => {
    const picture: MetaPicture = { left: 0, top: 0, width: 100, height: 100, prims, skipped: [] };
    return metafileSvg(picture, w, h, {}, kit);
  };
  const words = (text: string, more: Partial<PictureText> = {}): PictureText => ({
    kind: 'text',
    text,
    x: 10,
    y: 20,
    alignH: 'left',
    alignBaseline: true,
    sizeLu: 10,
    colorHex: '000000',
    ...more,
  });

  it('leaves out what is of the colour the document declares away', () => {
    const colorChange = { fromHex: '000000', toHex: '000000', transparent: true };
    const picture: MetaPicture = {
      ...{ left: 0, top: 0, width: 100, height: 100, skipped: [] },
      prims: [words('gone'), words('seen', { colorHex: '010101' })],
    };
    const svg = metafileSvg(picture, 100, 100, { colorChange }, kit);
    expect(svg).toMatch(/^<text [^>]*>seen<\/text>$/u);
  });

  it('sets its words as text, turned and stretched as the picture is', () => {
    expect(svgOf([words('a<b')])).toBe(
      '<text transform="translate(10 20)" font-size="10" font-family="none" fill="#000000">a&lt;b</text>',
    );
    // A point that names the top of the text; the picture twice as wide as it is tall.
    const wide = svgOf([words('ab', { alignBaseline: false, bold: true, italic: true })], 200, 100);
    expect(wide).toContain('translate(20 20) scale(2 1)" y="8" font-size="10"');
    expect(wide).toContain('font-weight="bold" font-style="italic"');
    expect(svgOf([words('up', { escapement: 900, alignH: 'center' })])).toMatch(
      /rotate\(-90\).*text-anchor="middle"/u,
    );
  });

  it('makes a word as long as its record says, whatever the last character is said to take', () => {
    const lengthOf = (text: string, lastAt: number, advance: number): string | undefined =>
      / textLength="([^"]*)"/u.exec(svgOf([words(text, { runLu: { lastAt, advance } })]))?.[1];
    expect(lengthOf('abc', 11, 16.5)).toBe('16.5');
    // MathType's filler, and the room to the next word.
    expect(lengthOf('abc', 11, 11.1)).toBe('16');
    expect(lengthOf('abc', 11, 40)).toBe('16');
    expect(lengthOf('a', 0, 5)).toBeUndefined();
  });

  it('stretches the letters of another face, not those that are spaced out', () => {
    const glyphs = 'lengthAdjust="spacingAndGlyphs"';
    expect(svgOf([words('abc', { runLu: { lastAt: 9, advance: 14 } })])).toContain(glyphs);
    expect(svgOf([words('abc', { runLu: { lastAt: 30, advance: 35 } })])).not.toContain(glyphs);
  });

  it('keeps the spaces a record ends in', () => {
    expect(svgOf([words('a b  ')])).toContain('>a b\u00A0\u00A0</text>');
    expect(svgOf([words('  ')])).toBe('');
  });

  it('draws bitmaps, and paths of one paint under one name for it, in the order they come', () => {
    const line = (x: number, colorHex = '112233'): PicturePrim => ({
      kind: 'path',
      paths: [
        {
          segments: [
            { op: 'move', x, y: 0 },
            { op: 'line', x, y: 100 },
          ],
        },
      ],
      stroke: { colorHex, widthPt: 0.01 },
    });
    const image: PicturePrim = {
      kind: 'image',
      x: 10,
      y: 20,
      width: 30,
      height: 40,
      png: Uint8Array.of(1, 2),
    };
    // No line is thinner than half a point: a browser draws those fainter.
    expect(svgOf([line(1), line(2), image, line(3, '445566')])).toBe(
      '<g fill="none" stroke="#112233" width="0.5"><path d="M 1 0 L 1 100"/><path d="M 2 0 L 2 100"/></g>' +
        '<image x="10" y="20" width="30" height="40" preserveAspectRatio="none" href="data:image/png;base64,1-2"/>' +
        '<g fill="none" stroke="#445566" width="0.5"><path d="M 3 0 L 3 100"/></g>',
    );
  });
});
