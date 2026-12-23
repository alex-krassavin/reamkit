import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';

import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';

import { Ream } from '@/index';
import { writeDocx } from '@/word/docx-writer';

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

const writtenFrom = async (deck: Uint8Array): Promise<string> =>
  strFromU8(unzipSync(await Ream.parse(deck).convert('docx'))['word/document.xml']!);
const documentOf = (...slides: ReadonlyArray<string>): Promise<string> =>
  writtenFrom(buildPptx(slides));
/** A slide with a square picture among its parts, as `rId9`. */
const withDot = (slide: string): Uint8Array =>
  buildPptx([slide], {
    media: { 'ppt/media/dot.png': buildTinyPng(10, 10, [0, 0, 0, 255]) },
    slideRels: [
      '<Relationship Id="rId9" Target="../media/dot.png" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>',
    ],
  });
/** The first line height a document states, and its rule. */
const lineOf = (xml: string): string => {
  const [, height, rule] = /w:line="(\d+)" w:lineRule="(\w+)"/u.exec(xml) ?? [];
  return `${height ?? '-'} ${rule ?? '-'}`;
};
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

  it('states a line as the multiple of its face’s own that comes to PowerPoint’s', async () => {
    const run = (face: string, size: number, more = ''): string =>
      `<a:r><a:rPr lang="en-US" sz="${size * 100}"${more}><a:latin typeface="${face}"/></a:rPr><a:t>word</a:t></a:r>`;
    const line = async (runs: string, pPr = ''): Promise<string> =>
      lineOf(await documentOf(box(`<a:p><a:pPr>${pPr}</a:pPr>${runs}</a:p>`)));
    // 1.2 of the size: of Arial's 2355 of 2048, and of Lucida Sans Unicode's 3147.
    expect(await line(run('Arial', 18))).toBe('250 auto');
    expect(await line(run('Lucida Sans Unicode', 18))).toBe('187 auto');
    const pct = (value: number): string => `<a:lnSpc><a:spcPct val="${value * 1000}"/></a:lnSpc>`;
    expect(await line(run('Arial', 18), pct(90))).toBe('225 auto');
    // The larger text sets the line, whose face's it is then a multiple of.
    expect(await line(run('Lucida Sans Unicode', 10) + run('Arial', 40))).toBe('250 auto');
    expect(await line(run('Arial', 40) + run('LUCIDA SANS UNICODE', 10))).toBe('250 auto');
    // A face with a gap above its ascent: Candara's 1484, 452 and 564.
    expect(await line(run('Candara', 18))).toBe('236 auto');
    // A line of no words, by the size and the face of its mark.
    const blank =
      '<a:endParaRPr sz="1800"><a:latin typeface="Lucida Sans Unicode"/></a:endParaRPr>';
    expect(await line(blank)).toBe('187 auto');
    // A cut Word sets at another line than its family's.
    expect(await line(run('Helvetica Neue', 18))).not.toBe(
      await line(run('Helvetica Neue', 18, ' b="1"')),
    );
    // Points stay points; a face Word has none of keeps the slide's share.
    const points = '<a:lnSpc><a:spcPts val="2000"/></a:lnSpc>';
    expect(await line(run('Arial', 18), points)).toBe('400 exact');
    expect(await line(run('No Such Face', 18), pct(90))).toBe('216 auto');
  });

  it('states the line of a cell and of an old deck so too', async () => {
    const words = `<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>word</a:t></a:r></a:p>`;
    expect(lineOf(await documentOf(table([words])))).toBe('250 auto');
    const anchor = { x: 0, y: 0, w: 2000, h: 1000 };
    const charRuns = [{ length: 5, sizePt: 18, fontRef: 0 }];
    const old = buildPpt([{ boxes: [{ anchor, text: 'word', charRuns }] }], { fonts: ['Arial'] });
    expect(lineOf(await writtenFrom(old))).toBe('250 auto');
  });

  it('leaves the lines of a sheet’s text as they are stated', async () => {
    const words = `<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>word</a:t></a:r></a:p>`;
    const { flow } = Ream.parse(buildPptx([box(words)]));
    const line = (from: Partial<typeof flow>): string =>
      lineOf(strFromU8(unzipSync(writeDocx({ ...flow, ...from }).bytes)['word/document.xml']!));
    expect(line({})).toBe('250 auto');
    expect(line({ typesetBy: 'excel' })).toBe('- -');
  });

  it('takes what a bullet adds to its line in Word out of the space above it', async () => {
    const item = (bullet: string, before = 12): string =>
      `<a:p><a:pPr marL="342900" indent="-342900"><a:spcBef><a:spcPts val="${before * 100}"/></a:spcBef>` +
      `${bullet}</a:pPr><a:r><a:rPr sz="2000"><a:latin typeface="Arial"/></a:rPr><a:t>word</a:t></a:r></a:p>`;
    // The space before the second paragraph, in twips: a box's first has none.
    const space = async (bullet: string, before?: number): Promise<number> => {
      const xml = await writtenFrom(withDot(box(item(bullet) + item(bullet, before))));
      expect(lineOf(xml)).toBe('250 auto');
      return Number([...xml.matchAll(/w:before="([^"]*)"/gu)].at(-1)?.[1] ?? 0);
    };
    const arial = '<a:buFont typeface="Arial"/>';
    expect(await space(`${arial}<a:buChar char="•"/>`)).toBe(240);
    // Word draws a ➤, which Arial lacks, in Segoe UI Symbol, whose line is 2724 of 2048 and
    // not 2355: 1.044 times 0.18 of 20 points more.
    expect(await space(`${arial}<a:buChar char="➤"/>`)).toBe(165);
    // A ▪ Arial has, and it stands on Arial's line.
    expect(await space(`${arial}<a:buChar char="▪"/>`)).toBe(240);
    // One half as large again: half of the 1.2 of 20 points.
    expect(await space(`<a:buSzPct val="150000"/>${arial}<a:buChar char="•"/>`)).toBe(0);
    expect(await space(`<a:buSzPct val="150000"/>${arial}<a:buChar char="•"/>`, 20)).toBe(160);
    // A picture is 0.7 of the size high, and only what of it stands above the words counts:
    // 28 points less the 18.76 of Arial's.
    const picture = '<a:buBlip><a:blip r:embed="rId9"/></a:buBlip>';
    expect(await space(picture)).toBe(240);
    expect(await space(`<a:buSzPct val="200000"/>${picture}`)).toBe(55);
  });

  it('sets a picture that fills its indent right before its words', async () => {
    // 20 points at 0.7 is 14 wide, in an indent of 27 and of 13.
    const between = async (indent: number): Promise<string> => {
      const words =
        `<a:p><a:pPr marL="${indent * EMU}" indent="${-indent * EMU}"><a:buBlip><a:blip r:embed="rId9"/></a:buBlip>` +
        `</a:pPr><a:r><a:rPr sz="2000"/><a:t>word</a:t></a:r></a:p>`;
      const xml = await writtenFrom(withDot(box(words)));
      return xml.slice(xml.indexOf('</w:drawing>'), xml.indexOf('word<'));
    };
    expect(await between(27)).toContain('<w:tab/>');
    expect(await between(13)).not.toContain('<w:tab/>');
  });

  it('sets a bullet with no indent right before its words', async () => {
    const bullet = async (indent: string): Promise<string> => {
      const words = `<a:p><a:pPr${indent}><a:buChar char="•"/></a:pPr><a:r><a:t>word</a:t></a:r></a:p>`;
      const xml = await documentOf(box(words));
      return xml.slice(xml.indexOf('•'), xml.indexOf('word<')).replace(/<(?!w:tab)[^>]*>/gu, '');
    };
    expect(await bullet(' marL="0" indent="0"')).toBe('•');
    expect(await bullet(' marL="342900" indent="-342900"')).toBe('•<w:tab/>');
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
