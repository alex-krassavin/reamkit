// What a file that says it is PDF/A or PDF/UA must hold besides: a Unicode
// value for every glyph it shows and none of them `.notdef`, languages that are
// language tags, and, in PDF/A-1, no array of more than 8191 entries.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';
import { unzlibSync } from 'fflate';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { ReamConvertOptions } from '@/core/converter/ream';
import { PdfFile } from '@/pdf-reader/document';
import { Ream } from '@/core/converter/ream';
import { formatControlGlyphs, glyphClosure, parseTtf, spareGlyph, subsetTtf } from '@/core/font';
import { languageTag } from '@/core/language-tag';
import { reconstructTaggedPdf } from '@/pdf-reader/tagged';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const write = async (body: string, options: ReamConvertOptions = {}): Promise<Uint8Array> =>
  Ream.parse(buildDocxFromBody(body)).convert('pdf', { fonts: FONTS, ...options });
const textOf = (pdf: Uint8Array): string => new TextDecoder('latin1').decode(pdf);

/** Every stream of a PDF as text, unpacked where it is packed. */
const streams = (pdf: Uint8Array): Array<string> => {
  const text = textOf(pdf);
  return [...text.matchAll(/<<([^]*?)>>\s*stream\n/g)].map((m) => {
    const at = m.index + m[0].length;
    const data = pdf.subarray(at, text.indexOf('\nendstream', at));
    return textOf(m[1]!.includes('/FlateDecode') ? unzlibSync(data) : data);
  });
};
/** The codes the pages show, four digits each. */
const codesOf = (pdf: Uint8Array): Array<string> =>
  streams(pdf)
    .filter((s) => s.includes('BT\n'))
    .map((s) => s.replace(/\/ActualText <[^>]*>/g, ''))
    .flatMap((s) => [...s.matchAll(/<([0-9A-F]+)>/g)].flatMap((m) => m[1]!.match(/.{4}/g) ?? []));

describe('a character no font has', () => {
  // The test fonts have no Han.
  const BODY = '<w:p><w:r><w:t>a中b</w:t></w:r></w:p>';

  it('is shown under a code of its own that reads U+FFFD', async () => {
    for (const options of [{ pdfA: 'PDF/A-1b' }, { pdfA: 'PDF/A-2a' }, { pdfUA: true }] as const) {
      const pdf = await write(BODY, options);
      const codes = codesOf(pdf);
      expect(codes).toHaveLength(3);
      expect(codes).not.toContain('0000');
      expect(streams(pdf).some((s) => s.includes(`<${codes[1]!}> <FFFD>`))).toBe(true);
    }
  });

  it('keeps the glyph’s own code in any other PDF', async () => {
    expect(codesOf(await write(BODY))[1]).toBe('0000');
  });

  it('has its box and its width in the place of a glyph the page does not use', () => {
    const font = parseTtf(FONTS.regular);
    const used = [0, font.glyphForCodepoint(0x61)];
    const spare = spareGlyph(font, used)!;
    expect(glyphClosure(font, used).has(spare)).toBe(false);
    expect(formatControlGlyphs(font).has(spare)).toBe(false);
    const subset = subsetTtf(font, used, { missingAt: spare });
    const view = new DataView(subset.buffer, subset.byteOffset, subset.byteLength);
    const table = (tag: string): number => {
      for (let at = 12; ; at += 16) {
        if (textOf(subset.subarray(at, at + 4)) === tag) return view.getUint32(at + 8);
      }
    };
    const outline = (gid: number): string => {
      const [from, to] = [0, 1].map((i) => view.getUint32(table('loca') + (gid + i) * 4));
      return subset.subarray(table('glyf') + from!, table('glyf') + to!).join();
    };
    expect(outline(0)).not.toBe('');
    expect(outline(spare)).toBe(outline(0));
    const longs = view.getUint16(table('hhea') + 34);
    expect(longs).toBeGreaterThan(spare);
    expect(view.getUint32(table('hmtx') + spare * 4)).toBe(view.getUint32(table('hmtx')));
  });
});

describe('a language a document states', () => {
  it('is a tag without the sorting order Windows names with it', () => {
    expect(languageTag('es-ES_tradnl')).toBe('es-ES');
    expect(languageTag('en_US')).toBe('en-US');
    expect(languageTag('zh_Hant_TW')).toBe('zh-Hant-TW');
    expect(languageTag('de-DE')).toBe('de-DE');
    for (const none of [undefined, '', '-', 'x y', '_tradnl']) {
      expect(languageTag(none)).toBeUndefined();
    }
  });

  it('is written so in PDF and HTML', async () => {
    const body = '<w:p><w:r><w:t>hola</w:t></w:r></w:p>';
    const stylesXml =
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults>' +
      '<w:rPrDefault><w:rPr><w:lang w:val="es-ES_tradnl"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>';
    const doc = Ream.parse(buildDocxFromBody(body, { stylesXml }));
    const pdf = textOf(await doc.convert('pdf', { fonts: FONTS, pdfA: 'PDF/A-1a' }));
    expect(pdf.includes('tradnl')).toBe(false);
    expect(pdf.includes('/Lang (es-ES)')).toBe(true);
    expect(textOf(await doc.convert('html'))).toContain('<html lang="es-ES">');
  });
});

describe('a table of more rows than an array may have', () => {
  const ROWS = 8300;
  const row = '<w:tr><w:tc><w:p><w:r><w:t>r</w:t></w:r></w:p></w:tc></w:tr>';
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${row.repeat(ROWS)}</w:tbl><w:p/>`;

  it('has them in groups in PDF/A-1, and is read back whole', async () => {
    const pdf = await write(table, { pdfA: 'PDF/A-1a' });
    const longest = Math.max(
      ...[...textOf(pdf).matchAll(/\/(?:K|Nums|Kids) \[([^\]]*)\]/g)].map(
        (m) => (m[1]!.match(/\d+ 0 R/g) ?? []).length,
      ),
    );
    expect(longest).toBe(8191);
    const back = reconstructTaggedPdf(PdfFile.parse(pdf))!.doc.body.find((b) => b.kind === 'table');
    expect(back?.kind === 'table' && back.table.rows.length).toBe(ROWS);
  }, 60_000);
});
