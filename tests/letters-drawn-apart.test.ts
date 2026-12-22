// A letter the document only writes inside a ligature — the "f" and the "i" of
// "fifi" — may still be drawn alone: where a word is cut to fit its line, and in
// WordArt, whose letters are set one by one. The embedded font has to hold it.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';
import { unzlibSync } from 'fflate';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';
import { parseTtf } from '@/core/font';

const ROBOTO = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
const FULL = parseTtf(ROBOTO);
const glyph = (ch: string): number => FULL.glyphForCodepoint(ch.codePointAt(0)!);

/** Whether the font has an outline for a glyph, by its `loca` table. */
function outlines(font: Uint8Array): (gid: number) => boolean {
  const view = new DataView(font.buffer, font.byteOffset, font.byteLength);
  const table = (tag: string): number => {
    for (let at = 12; ; at += 16) {
      if (String.fromCharCode(...font.subarray(at, at + 4)) === tag) return view.getUint32(at + 8);
    }
  };
  const loca = table('loca');
  const long = view.getInt16(table('head') + 50) === 1;
  const start = (gid: number): number =>
    long ? view.getUint32(loca + gid * 4) : view.getUint16(loca + gid * 2);
  return (gid) => start(gid + 1) > start(gid);
}

/** What the one font a PDF embeds can draw, and the glyph codes its pages show. */
function fontAndCodes(pdf: Uint8Array): {
  isDrawn: (gid: number) => boolean;
  codes: Set<number>;
} {
  const text = new TextDecoder('latin1').decode(pdf);
  const streamOf = (id: string): Uint8Array => {
    const object = text.indexOf(`\n${id} 0 obj`);
    const at = text.indexOf('stream\n', object) + 'stream\n'.length;
    const data = pdf.subarray(at, text.indexOf('\nendstream', at));
    return text.slice(object, at).includes('/FlateDecode') ? unzlibSync(data) : data;
  };
  const isDrawn = outlines(streamOf(/\/FontFile2 (\d+) 0 R/.exec(text)![1]!));
  const codes = new Set<number>();
  for (const [, id] of text.matchAll(/\/Contents (\d+) 0 R/g)) {
    const page = new TextDecoder('latin1').decode(streamOf(id!));
    for (const [, hex] of page.matchAll(/<([0-9A-F]+)>/g)) {
      for (const code of hex!.match(/.{4}/g) ?? []) codes.add(Number.parseInt(code, 16));
    }
  }
  return { isDrawn, codes };
}

describe('a letter drawn apart from its ligature', () => {
  it('is in the font where a word is cut to fit its line', async () => {
    // The test font joins f and i, so the word holds no "i" of its own.
    const cell = (width: number): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>` +
      '<w:p><w:r><w:t>fifififififififififi</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>';
    const docx = buildDocxFromBody([500, 520, 540, 560, 580, 600, 620, 640].map(cell).join(''));
    const pdf = await Ream.parse(docx).convert('pdf', { fonts: { regular: ROBOTO } });
    const { isDrawn, codes } = fontAndCodes(pdf);
    // Some of the cells cut a pair in two…
    expect(codes.has(glyph('i'))).toBe(true);
    // …and what is shown is there to be drawn.
    expect([...codes].filter((gid) => !isDrawn(gid))).toEqual([]);
  });

  it('is in the font of WordArt, whose letters stand one by one', async () => {
    const shape =
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="W"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="1000000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="none">' +
      '<a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp></a:bodyPr>' +
      '<a:p><a:r><a:t>fi</a:t></a:r></a:p></p:txBody></p:sp>';
    const pdf = await Ream.parse(buildPptx([shape])).convert('pdf', { fonts: { regular: ROBOTO } });
    const { isDrawn, codes } = fontAndCodes(pdf);
    for (const ch of 'fi') {
      expect(codes.has(glyph(ch))).toBe(true);
      expect(isDrawn(glyph(ch))).toBe(true);
    }
  });
});
