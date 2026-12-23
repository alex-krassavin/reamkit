import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';

import { buildPptx } from './fixtures/build-pptx';

import { Ream } from '@/index';

// §21.1.2.1.1 — the drawing engine sets a slide's words by rules of its own. A
// deck written as a Word document states them so that Word sets them in place.

const EMU = 12700;
const paragraph = (text: string, before = 0, after = 0): string =>
  `<a:p><a:pPr><a:spcBef><a:spcPts val="${String(before * 100)}"/></a:spcBef>` +
  `<a:spcAft><a:spcPts val="${String(after * 100)}"/></a:spcAft></a:pPr>` +
  `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`;
const box = (paragraphs: string, line = '', body = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${72 * EMU}" y="${72 * EMU}"/><a:ext cx="${300 * EMU}" cy="${200 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${line}</p:spPr>` +
  `<p:txBody><a:bodyPr${body}/>${paragraphs}</p:txBody></p:sp>`;
const table = (cells: ReadonlyArray<string>, margins = ''): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${36 * EMU}" y="${126 * EMU}"/><a:ext cx="${400 * EMU}" cy="${60 * EMU}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
  `<a:tblGrid>${cells.map(() => `<a:gridCol w="${200 * EMU}"/>`).join('')}</a:tblGrid><a:tr h="${30 * EMU}">` +
  cells
    .map((text) => `<a:tc><a:txBody><a:bodyPr/>${text}</a:txBody><a:tcPr${margins}/></a:tc>`)
    .join('') +
  `</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

const documentOf = async (...slides: ReadonlyArray<string>): Promise<string> =>
  strFromU8(unzipSync(await Ream.parse(buildPptx(slides)).convert('docx'))['word/document.xml']!);
/** The spaces before and after the paragraphs that hold words, in points. */
const spacesOf = (xml: string): string =>
  [...xml.matchAll(/<w:p>(?:(?!<\/?w:p>).)*?<w:t xml:space="preserve">[a-z]+<\/w:t>/gu)]
    .map(([p]) => {
      const at = (name: string): number =>
        Number(new RegExp(` w:${name}="(\\d+)"`, 'u').exec(p)?.[1] ?? 0) / 20;
      return `${String(at('before'))}/${String(at('after'))}`;
    })
    .join(' ');

describe('a deck written as a Word document', () => {
  it('states the spaces of a box as Word adds them, without the outer ones', async () => {
    const three = paragraph('one', 10, 6) + paragraph('two', 8, 0) + paragraph('three', 5, 12);
    // 6 after and 8 before are 14 on a slide and would be 8 in Word.
    expect(spacesOf(await documentOf(box(three)))).toBe('0/14 0/0 5/0');
  });

  it('keeps the outer spaces of a table’s cell, and adds up the inner ones', async () => {
    const cell = paragraph('one', 10, 6) + paragraph('two', 8, 12);
    expect(spacesOf(await documentOf(table([cell])))).toBe('10/14 0/12');
  });

  it('counts a box’s insets from inside its outline, as Word does', async () => {
    const insets = async (line: string, body = ''): Promise<ReadonlyArray<number>> => {
      const xml = await documentOf(box(paragraph('one'), line, body));
      const pr = /<wps:bodyPr[^>]*>/u.exec(xml)![0];
      return ['l', 't', 'r', 'b'].map((side) => {
        const emu = new RegExp(` ${side}Ins="(\\d+)"`, 'u').exec(pr)?.[1] ?? NaN;
        return Math.round((Number(emu) / EMU) * 1000) / 1000;
      });
    };
    const ruled = (width: string): string =>
      `<a:ln${width}><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>`;
    expect(await insets(ruled(` w="${4 * EMU}"`))).toEqual([5.2, 1.6, 5.2, 0]);
    expect(await insets(ruled(''), ` lIns="${EMU}" tIns="0" rIns="${EMU}" bIns="0"`)).toEqual([
      0.625, 0, 0.625, 0,
    ]);
    // No outline, nothing to count.
    const none = '<a:ln w="50800"><a:noFill/></a:ln>';
    expect(await insets(none)).toEqual([NaN, 3.6, NaN, 0]);
    // Word cuts a box's text at its insets and a slide does not: of those down the
    // box the copy keeps what gives the text its place.
    const tall = ` tIns="${10 * EMU}" bIns="${4 * EMU}"`;
    expect(await insets(none, tall)).toEqual([NaN, 10, NaN, 0]);
    expect(await insets(none, `${tall} anchor="b"`)).toEqual([NaN, 0, NaN, 4]);
    expect(await insets(none, `${tall} anchor="ctr"`)).toEqual([NaN, 6, NaN, 0]);
    expect(await insets(none, `${tall} vert="vert"`)).toEqual([NaN, 10, NaN, 4]);
  });

  it('keeps a table that ends its slide on that slide’s page', async () => {
    const xml = await documentOf(table([paragraph('one')]), box(paragraph('next')));
    // Word hangs it off the paragraph after it: not the one that opens the next page.
    const after = xml.slice(xml.indexOf('</w:tbl>') + '</w:tbl>'.length);
    expect(after).toMatch(
      /^<w:p><w:pPr><w:spacing [^>]*w:line="20" w:lineRule="exact"\/><\/w:pPr><\/w:p><w:p><w:pPr><w:pageBreakBefore\/>/u,
    );
  });

  it('keeps the widths of a table’s columns, whatever their words', async () => {
    const xml = await documentOf(table([paragraph('one'), paragraph('two')]));
    expect(xml).toContain('<w:tblLayout w:type="fixed"/>');
    expect(xml).toContain('<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>');
  });

  it('stands a table at its place by its first cell’s text, as Word does', async () => {
    const xml = await documentOf(table([paragraph('one')], ` marL="${10 * EMU}"`));
    // 36 and 10 points across, 126 down, and the twip Word takes off.
    expect(xml).toContain('w:tblpX="921" w:tblpY="2521"');
  });

  it('hangs a table that something follows on its slide off that', async () => {
    const xml = await documentOf(table([paragraph('one')]) + box(paragraph('two')), box(''));
    expect(xml.slice(xml.indexOf('</w:tbl>'))).toMatch(/^<\/w:tbl><w:p><w:r><w:drawing>/u);
  });
});
