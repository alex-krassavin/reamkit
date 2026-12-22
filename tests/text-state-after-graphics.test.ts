import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { DocumentReader } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { docxReader } from '@/word/docx-reader';

// ISO 32000-1 §9.3.1 — the text state (`Tr`, `Tz`, `Tc`) is part of the
// graphics state: `q` carries it in and `Q` brings back what stood before it,
// and `ET` leaves it as it is. The emitter took it for the default after a
// picture, a turned line, an equation's rule and a metafile's words, so the
// regular run after a faked bold or a condensed one left out its `0 Tr` or
// `100 Tz` and was stroked as bold or drawn narrow; and a metafile's words, and
// an equation's glyphs, set neither and were drawn in the strokes or the scale
// of the run before them.

// No bold face: every bold run is faked, in `2 Tr` strokes.
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
// Bold, so drawn in `2 Tr` strokes; and set at 80 % of its width, `80 Tz`,
// by the reader below.
const heavy = (text: string): string =>
  `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** Every bold run of a FlowDoc's body set at 80 % of its width (§17.3.2.43). */
function narrowBold(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(narrowBold);
  if (v === null || typeof v !== 'object' || v instanceof Map || ArrayBuffer.isView(v)) return v;
  const o: Record<string, unknown> = Object.fromEntries(
    Object.entries(v).map(([k, x]) => [k, narrowBold(x)]),
  );
  const props = o.properties as { bold?: boolean } | undefined;
  if (typeof o.text === 'string' && props?.bold === true) {
    o.properties = { ...props, widthScale: 0.8 };
  }
  return o;
}
const narrowing: DocumentReader<FlowDoc> = {
  ...docxReader,
  read: (bytes, options) => {
    const read = docxReader.read(bytes, options);
    return { ...read, doc: { ...read.doc, body: narrowBold(read.doc.body) as FlowDoc['body'] } };
  },
};
/** The PDF of a .docx whose bold runs are narrowed, its bytes as Latin-1. */
async function pdfOf(docx: Uint8Array): Promise<string> {
  const pdf = await Ream.parse(docx, { readers: [narrowing] }).convert('pdf', { fonts: FONTS });
  return latin1.decode(pdf);
}
const plain = (text: string, rPr = ''): string =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const inline = (rId: string): string =>
  '<w:r><w:drawing><wp:inline><wp:extent cx="190500" cy="190500"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill></pic:pic>` +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const latin1 = new TextDecoder('latin1');
const SHOW = /\]\s*TJ|\)\s*Tj|>\s*Tj/u;

/** The operators from `at` to the next glyphs shown. */
function upToShow(pdf: string, at: number): string {
  const show = pdf.slice(at).search(SHOW);
  expect(show).toBeGreaterThan(0);
  return pdf.slice(at, at + show);
}
const states = (ops: string): { tr: boolean; tz: boolean } => ({
  tr: /(^|\s)0 Tr(\s|$)/u.test(ops),
  tz: /(^|\s)100 Tz(\s|$)/u.test(ops),
});

/** A placeable WMF of `width` x 24 units writing `text` at (4, 20), in the default 12. */
function wmfWithText(text: string, width = 24): Uint8Array {
  const bytes: Array<number> = [];
  const u16 = (n: number): void => {
    bytes.push(n & 0xff, (n >> 8) & 0xff);
  };
  const u32 = (n: number): void => {
    u16(n & 0xffff);
    u16((n >>> 16) & 0xffff);
  };
  // The placeable header over the box, then the memory metafile's.
  u32(0x9ac6cdd7);
  for (const n of [0, 0, 0, width, 24, 1440]) u16(n);
  u32(0);
  u16(0);
  for (const n of [1, 9, 0x0300]) u16(n);
  u32(0);
  u16(0);
  u32(0);
  u16(0);
  // TEXTOUT: its size in words, the function, the string's length, the
  // string padded to a word, y and x.
  const padded = text.length + (text.length % 2);
  u32(3 + 1 + padded / 2 + 2);
  u16(0x0521);
  u16(text.length);
  for (let i = 0; i < padded; i++) bytes.push(i < text.length ? text.charCodeAt(i) : 0);
  u16(20);
  u16(4);
  // EOF.
  u32(3);
  u16(0);
  return new Uint8Array(bytes);
}

describe('the text state after drawing that is not text', () => {
  it('states the plain run’s own mode and scale after a picture', async () => {
    const body = `<w:p>${heavy('Heavy before')}${inline('rId20')}${plain('plain after')}</w:p>`;
    const pdf = await pdfOf(
      buildDocxFromBody(body + SECT, {
        images: {
          rId20: {
            contentType: 'image/png',
            bytes: buildTinyPng(4, 4, [0, 200, 0, 255]),
            extension: 'png',
          },
        },
      }),
    );
    const picture = pdf.indexOf(' Do');
    expect(picture).toBeGreaterThan(0);
    expect(states(upToShow(pdf, picture))).toEqual({ tr: true, tz: true });
  });

  it('states a turned line’s own mode and scale inside its turn', async () => {
    // An underlined line is turned token by token, inside a `cm`.
    const body =
      `<w:p>${heavy('Heavy before')}</w:p>` +
      '<w:tbl><w:tblGrid><w:gridCol w:w="2880"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2000"/></w:trPr><w:tc>' +
      '<w:tcPr><w:tcW w:w="2880" w:type="dxa"/><w:textDirection w:val="btLr"/></w:tcPr>' +
      `<w:p>${plain('turned', '<w:u w:val="single"/>')}</w:p></w:tc></w:tr></w:tbl><w:p/>`;
    const pdf = await pdfOf(buildDocxFromBody(body + SECT));
    const turn = pdf.search(/ cm\s/u);
    expect(turn).toBeGreaterThan(0);
    expect(states(upToShow(pdf, turn))).toEqual({ tr: true, tz: true });
  });

  it('draws a metafile’s words plain, and the run after it too', async () => {
    const body = `<w:p>${heavy('Heavy before')}${inline('rId20')}${plain('plain after')}</w:p>`;
    const pdf = await pdfOf(
      buildDocxFromBody(body + SECT, {
        images: {
          rId20: { contentType: 'image/x-wmf', bytes: wmfWithText('hi'), extension: 'wmf' },
        },
      }),
    );
    // The heavy run's last glyphs, then the picture's words: plain.
    const heavyShow = pdf.search(SHOW);
    const after = heavyShow + pdf.slice(heavyShow).search(/\sBT\s/u);
    expect(after).toBeGreaterThan(heavyShow);
    expect(states(upToShow(pdf, after))).toEqual({ tr: true, tz: true });
  });

  it('draws the run after a squeezed metafile’s words at its own width', async () => {
    // Twice as wide as tall, in a square box: its letters are half as wide.
    const body = `<w:p>${inline('rId20')}${plain('plain after')}</w:p>`;
    const pdf = await pdfOf(
      buildDocxFromBody(body + SECT, {
        images: {
          rId20: { contentType: 'image/x-wmf', bytes: wmfWithText('hi', 48), extension: 'wmf' },
        },
      }),
    );
    const squeezed = pdf.search(/\s50 Tz\s/u);
    expect(squeezed).toBeGreaterThan(0);
    const words = squeezed + pdf.slice(squeezed).search(SHOW);
    expect(states(upToShow(pdf, words + 4)).tz).toBe(true);
  });
});
