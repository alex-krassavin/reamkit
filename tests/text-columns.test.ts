// ECMA-376 §21.1.2.1.1 `a:bodyPr @numCol`, `@spcCol`, `@rtlCol` — the text of a
// shape in columns, each filled to the foot of the box before the next is begun.

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { strFromU8, unzipSync } from 'fflate';
import { sheetDrawings } from './fixtures/sheet-drawings';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { BuildPptxLayoutMaster } from './fixtures/build-pptx';

import { Ream } from '@/core/converter/ream';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';
import { writeDocx } from '@/word/docx-writer';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };

// A box 324 points wide between its insets and 100 tall, 72 points in and down.
const [LEFT, TOP, WIDE, TALL] = [72, 72, 324, 100];
interface Box {
  readonly body?: string;
  /** What the box's `a:bodyPr` holds. */
  readonly inside?: string;
  readonly placeholder?: string;
  readonly tall?: number;
  readonly spPr?: string;
}
const box = (lines: number, { body = '', inside = '', placeholder = '', ...at }: Box): string => {
  const words = Array.from({ length: lines }, (_, i) => `L${String(i + 1).padStart(2, '0')}`);
  const text = words
    .map(
      (w) =>
        `<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1000"/><a:t>${w}</a:t></a:r></a:p>`,
    )
    .join('');
  const emu = (v: number): string => String(Math.round(v * 12700));
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Box"/><p:cNvSpPr/><p:nvPr>${placeholder}</p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${emu(LEFT)}" y="${emu(TOP)}"/><a:ext cx="${emu(WIDE)}" cy="${emu(at.tall ?? TALL)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${at.spPr ?? ''}</p:spPr>` +
    `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" ${body}>${inside}</a:bodyPr><a:lstStyle/>${text}</p:txBody></p:sp>`
  );
};
const deck = (lines: number, look: Box, layoutMaster?: BuildPptxLayoutMaster): Uint8Array =>
  buildPptx([box(lines, look)], layoutMaster ? { layoutMaster } : {});

/** The columns of the page, by where they stand: x, how far down each begins, and its lines. */
const columns = async (
  ...args: Parameters<typeof deck>
): Promise<Array<{ x: number; y: number; lines: string }>> => {
  const pdf = await Ream.parse(deck(...args)).convert('pdf', { fonts: FONTS });
  const file = PdfFile.parse(pdf);
  const page = file.pages()[0]!;
  const words = extractPageText(file, page).filter((w) => /^L\d+$/u.test(w.text));
  const out = new Map<number, { x: number; y: number; lines: string }>();
  for (const { x, y, text } of words) {
    const at = Math.round(x);
    const had = out.get(at);
    out.set(at, {
      x: at,
      y: had?.y ?? Math.round(540 - y),
      lines: `${had ? `${had.lines} ` : ''}${text}`,
    });
  }
  return [...out.values()];
};
const lines = (from: number, to: number): string =>
  Array.from({ length: to - from + 1 }, (_, i) => `L${String(from + i).padStart(2, '0')}`).join(
    ' ',
  );

// `a:normAutofit @lnSpcReduction` is subtracted from the spacing of
// the lines: PowerPoint sets 3columns.pptx's, 90 % less 20 %, 70 % of a line apart.
it('takes the autofit’s reduction off the spacing of the lines, as LibreOffice scales it', async () => {
  const pitch = async (layoutProfile: 'ream' | 'libreoffice', inside: string): Promise<number> => {
    const spaced = box(2, { inside }).replaceAll(
      '<a:buNone/>',
      '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buNone/>',
    );
    const pdf = await Ream.parse(buildPptx([spaced])).convert('pdf', {
      fonts: FONTS,
      layoutProfile,
    });
    const file = PdfFile.parse(pdf);
    const words = extractPageText(file, file.pages()[0]!).filter((w) => /^L\d+$/u.test(w.text));
    return words[0]!.y - words[1]!.y;
  };
  const cut = '<a:normAutofit lnSpcReduction="20000"/>';
  for (const [profile, share] of [
    ['ream', 0.7],
    ['libreoffice', 0.9 * 0.8],
  ] as const) {
    expect((await pitch(profile, cut)) / (await pitch(profile, ''))).toBeCloseTo(share / 0.9, 2);
  }
});

describe('the text of a shape in columns', () => {
  it('fills one after another to the foot of the box, and runs on out of the last', async () => {
    // Eight lines of 12 points in a box of 100.
    const two = await columns(12, { body: 'numCol="2" spcCol="304800"' });
    expect(two.map((c) => [c.x, c.lines])).toEqual([
      [LEFT, lines(1, 8)],
      [LEFT + 150 + 24, lines(9, 12)],
    ]);
    expect(two[1]!.y).toBe(two[0]!.y);
    const three = await columns(30, { body: 'numCol="3"' });
    expect(three.map((c) => [c.x, c.lines])).toEqual([
      [LEFT, lines(1, 8)],
      [LEFT + 108, lines(9, 16)],
      [LEFT + 216, lines(17, 30)],
    ]);
  });

  it('breaks its lines at the width of a column', async () => {
    const words = box(1, { body: 'numCol="2" spcCol="304800"' }).replace(
      'L01',
      'the quick brown fox jumps over the lazy dog and runs away',
    );
    const pdf = await Ream.parse(buildPptx([words])).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const runs = extractPageText(file, file.pages()[0]!).filter((r) => /\w/u.test(r.text));
    expect(new Set(runs.map((r) => Math.round(r.y))).size).toBeGreaterThan(1);
    expect(Math.max(...runs.map((r) => r.x))).toBeLessThan(LEFT + 150);
  });

  it('is anchored by the deepest of them', async () => {
    const at = async (lineCount: number, anchor: string): Promise<number> =>
      (await columns(lineCount, { body: `numCol="2" anchor="${anchor}"` }))[0]!.y;
    const top = await at(2, 't');
    expect((await at(2, 'b')) - top).toBe(TALL - 24);
    expect((await at(2, 'ctr')) - top).toBe((TALL - 24) / 2);
    expect(await at(12, 'b')).toBe(top + 4);
  });

  it('is in the columns its layout states, unless it states its own', async () => {
    const placeholder = '<p:ph type="body" idx="1"/>';
    const layoutMaster = {
      layoutSpTree: box(1, { placeholder, body: 'numCol="2" spcCol="304800"' }),
      masterSpTree: box(1, { placeholder: '<p:ph type="body"/>', body: 'numCol="3" rtlCol="1"' }),
    };
    const starts = async (body: string): Promise<Array<number>> =>
      (await columns(20, { placeholder, body }, layoutMaster)).map((c) => c.x);
    expect(await starts('rtlCol="0"')).toEqual([LEFT, LEFT + 174]);
    expect(await starts('')).toEqual([LEFT + 174, LEFT]);
    expect(await starts('numCol="1"')).toEqual([LEFT]);
    expect(await starts('spcCol="0" rtlCol="0"')).toEqual([LEFT, LEFT + 162]);
  });

  it('runs along the box where it is set on its side', async () => {
    const pdf = await Ream.parse(deck(12, { body: 'vert="vert" numCol="2"', tall: 200 })).convert(
      'pdf',
      { fonts: FONTS },
    );
    const file = PdfFile.parse(pdf);
    const words = extractPageText(file, file.pages()[0]!).filter((w) => /^L\d+$/u.test(w.text));
    expect(new Set(words.map((w) => Math.round(540 - w.y)))).toEqual(new Set([TOP]));
    const tall = await Ream.parse(deck(40, { body: 'vert="vert" numCol="2"', tall: 200 })).convert(
      'pdf',
      { fonts: FONTS },
    );
    const again = PdfFile.parse(tall);
    const many = extractPageText(again, again.pages()[0]!).filter((w) => /^L\d+$/u.test(w.text));
    expect(new Set(many.map((w) => Math.round(540 - w.y)))).toEqual(new Set([TOP, TOP + 100]));
  });

  it('leaves a box that fits its text as tall as it is stated', () => {
    const { flow } = Ream.parse(deck(12, { body: 'numCol="2"', inside: '<a:spAutoFit/>' }));
    const shape = flow.body.find((el) => el.kind === 'shape');
    expect(shape?.kind === 'shape' && shape.shape.text?.columns).toEqual({ count: 2 });
  });

  it('is read of a text box in a sheet', () => {
    const cell = (col: number, row: number): string =>
      `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
    const shape =
      `<xdr:twoCellAnchor><xdr:from>${cell(3, 0)}</xdr:from><xdr:to>${cell(8, 12)}</xdr:to>` +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr numCol="2" spcCol="127000"/>' +
      '<a:p><a:r><a:t>Words</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>';
    const { flow } = Ream.parse(
      buildXlsx({
        sheets: [{ name: 'S', rows: [['a']] }],
        sheetImage: { pngBytes: new Uint8Array(), anchorsAfter: shape },
      }),
    );
    const box = sheetDrawings(flow.body).find((el) => el.kind === 'shape');
    expect(box?.kind === 'shape' && box.shape.text?.columns).toEqual({ count: 2, gap: 10 });
  });

  it('is written to HTML, and to Word with a loss', async () => {
    const parsed = Ream.parse(deck(12, { body: 'numCol="2" spcCol="304800"' }));
    expect(strFromU8(await parsed.convert('html'))).toContain(
      'column-count:2;column-gap:24pt;column-fill:auto;overflow:hidden',
    );
    const { bytes, losses } = writeDocx(parsed.flow);
    expect(strFromU8(unzipSync(bytes)['word/document.xml']!)).toContain(
      'numCol="2" spcCol="304800"',
    );
    expect(losses).toEqual([
      {
        severity: 'degraded',
        feature: 'text',
        detail: 'the columns the text of a shape is set in: Word sets a text box in one',
      },
    ]);
  });
});
