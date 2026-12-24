// ECMA-376 §21.1.2.1.1 `a:bodyPr @spcFirstLastPara` — the space before a box's first paragraph
// and the one after its last, which the drawing engine leaves out unless the box asks for them.

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { strFromU8, unzipSync } from 'fflate';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { joinedPageText } from './fixtures/page-text';
import type { BuildPptxLayoutMaster } from './fixtures/build-pptx';

import type { ReamConvertOptions } from '@/core/converter/ream';
import { Ream } from '@/core/converter/ream';
import { PdfFile } from '@/pdf-reader/document';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const KEPT = 'spcFirstLastPara="1"';

/** Two paragraphs with 20 pt before each and 30 pt after. */
const paragraphs = ['First', 'Last']
  .map(
    (word) =>
      '<a:p><a:pPr marL="0" indent="0"><a:spcBef><a:spcPts val="2000"/></a:spcBef>' +
      '<a:spcAft><a:spcPts val="3000"/></a:spcAft><a:buNone/></a:pPr>' +
      `<a:r><a:rPr lang="en-US" sz="1000"/><a:t>${word}</a:t></a:r></a:p>`,
  )
  .join('');
/** A box 300 pt wide and 200 pt high, 72 pt from the slide's corner. */
const box = (bodyPr: string, placeholder = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Box"/><p:cNvSpPr/><p:nvPr>${placeholder}</p:nvPr></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3810000" cy="2540000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" ${bodyPr}/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
const deck = (bodyPr: string, placeholder = '', layoutMaster?: BuildPptxLayoutMaster): Uint8Array =>
  buildPptx([box(bodyPr, placeholder)], layoutMaster ? { layoutMaster } : {});

/** How far up the page the two lines stand. */
const linesOf = async (
  deckBytes: Uint8Array,
  look: Partial<ReamConvertOptions> = {},
): Promise<Array<number>> => {
  const pdf = await Ream.parse(deckBytes).convert('pdf', { fonts: FONTS, ...look });
  const file = PdfFile.parse(pdf);
  const words = joinedPageText(file, file.pages()[0]!);
  return ['First', 'Last'].map((word) => words.find(({ text }) => text === word)!.y);
};
/** …and how much higher they stand where the box asks for its outer spaces. */
const raisedBy = async (
  anchor: string,
  look: Partial<ReamConvertOptions> = {},
): Promise<Array<number>> => {
  const plain = await linesOf(deck(anchor), look);
  const kept = await linesOf(deck(`${anchor} ${KEPT}`), look);
  return kept.map((y, i) => Math.round((y - plain[i]!) * 100) / 100);
};

describe('the space before a box’s first paragraph and after its last', () => {
  it('counts where the box asks for it, on a slide', async () => {
    expect(await raisedBy('anchor="t"')).toEqual([-20, -20]);
    expect(await raisedBy('anchor="b"')).toEqual([30, 30]);
    expect(await raisedBy('anchor="ctr"')).toEqual([5, 5]);
  });

  it('is left out as LibreOffice draws it, whatever the box asks for', async () => {
    expect(await raisedBy('anchor="b"', { layoutProfile: 'libreoffice' })).toEqual([0, 0]);
  });

  it('is asked for by the layout or the master of a placeholder', async () => {
    const [slides, body] = ['<p:ph type="body" idx="1"/>', '<p:ph type="body"/>'];
    const at = (own: string, layout: string, master: string): Promise<Array<number>> =>
      linesOf(
        deck(own, slides, { layoutSpTree: box(layout, slides), masterSpTree: box(master, body) }),
      );
    const plain = await at('', '', '');
    const kept = plain.map((y) => y - 20);
    expect(await at('', KEPT, '')).toEqual(kept);
    expect(await at('', '', KEPT)).toEqual(kept);
    expect(await at('spcFirstLastPara="0"', KEPT, '')).toEqual(plain);
  });

  it('is in HTML where it is on the page', async () => {
    const styles = async (bodyPr: string): Promise<Array<string>> => {
      const html = strFromU8(await Ream.parse(deck(bodyPr)).convert('html'));
      return [...html.matchAll(/<p style="([^"]*)"[^>]*><span[^>]*>(?:First|Last)/gu)].map(
        ([, css]) => css!.replace(/font.*$/u, ''),
      );
    };
    expect(await styles('')).toEqual(['margin-bottom:30pt;', 'margin-top:20pt;']);
    const both = 'margin-top:20pt;margin-bottom:30pt;';
    expect(await styles(KEPT)).toEqual([both, both]);
  });

  it('is written to Word as a space of its own', async () => {
    const spaces = async (bodyPr: string): Promise<Array<number>> => {
      const docx = unzipSync(await Ream.parse(deck(bodyPr)).convert('docx'));
      const words = strFromU8(docx['word/document.xml']!).split('<w:txbxContent>')[1]!;
      const all = words.split(/<w:p[ >]/u).slice(1);
      const stated = (tag: string, side: string): number =>
        Number(new RegExp(`w:${side}="(\\d+)"`, 'u').exec(tag)?.[1] ?? 0);
      return [stated(all[0]!, 'before'), stated(all[1]!, 'after')];
    };
    const [plain, kept] = [await spaces(''), await spaces(KEPT)];
    expect(kept.map((v, i) => v - plain[i]!)).toEqual([400, 600]);
  });

  it('is asked for by a text box of a sheet too, and in the workbook written of it', async () => {
    const cell = (col: number, row: number): string =>
      `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
    const shape = (bodyPr: string): string =>
      `<xdr:twoCellAnchor><xdr:from>${cell(1, 0)}</xdr:from><xdr:to>${cell(8, 12)}</xdr:to>` +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr>' +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr ${bodyPr}/>` +
      `${paragraphs}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
    const book = (bodyPr: string): Uint8Array =>
      buildXlsx({
        sheets: [{ name: 'S', rows: [['a']] }],
        sheetImage: { pngBytes: new Uint8Array(), anchorsAfter: shape(bodyPr) },
      });
    const lowerBy = async (anchor: string): Promise<Array<number>> => {
      const plain = await linesOf(book(anchor));
      const kept = await linesOf(book(`${anchor} ${KEPT}`));
      return plain.map((y, i) => Math.round(y - kept[i]!));
    };
    expect(await lowerBy('')).toEqual([20, 20]);
    // Excel's print of our probe dml2: without it neither counts, at the foot of a box or in its middle.
    expect(await lowerBy('anchor="b"')).toEqual([-30, -30]);
    expect(await lowerBy('anchor="ctr"')).toEqual([-5, -5]);
    const written = unzipSync(await Ream.parse(book(KEPT)).convert('xlsx'));
    expect(strFromU8(written['xl/drawings/drawing1.xml']!)).toContain(` ${KEPT}`);
  });
});
