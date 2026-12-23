import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';

import { buildPptx } from './fixtures/build-pptx';

import { Ream } from '@/index';
import { writeDocx } from '@/word/docx-writer';

// A slide's drawings stand at their places, and Word's by rules of its own: a
// deck written as a Word document states them so that Word sets them in place.

const EMU = 12700;
const paragraph = (text: string): string =>
  `<a:p>` + `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`;
const box = (paragraphs: string, line = '', body = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${72 * EMU}" y="${72 * EMU}"/><a:ext cx="${300 * EMU}" cy="${200 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${line}</p:spPr>` +
  `<p:txBody><a:bodyPr${body}/>${paragraphs}</p:txBody></p:sp>`;
const table = (cells: ReadonlyArray<string>): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${36 * EMU}" y="${126 * EMU}"/><a:ext cx="${400 * EMU}" cy="${60 * EMU}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
  `<a:tblGrid>${cells.map(() => `<a:gridCol w="${200 * EMU}"/>`).join('')}</a:tblGrid><a:tr h="${30 * EMU}">` +
  cells.map((text) => `<a:tc><a:txBody><a:bodyPr/>${text}</a:txBody><a:tcPr/></a:tc>`).join('') +
  `</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

const writtenFrom = async (deck: Uint8Array): Promise<string> =>
  strFromU8(unzipSync(await Ream.parse(deck).convert('docx'))['word/document.xml']!);
const documentOf = (...slides: ReadonlyArray<string>): Promise<string> =>
  writtenFrom(buildPptx(slides));
describe('a deck written as a Word document', () => {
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

  it('hangs a table that something follows on its slide off that', async () => {
    const xml = await documentOf(table([paragraph('one')]) + box(paragraph('two')), box(''));
    expect(xml.slice(xml.indexOf('</w:tbl>'))).toMatch(/^<\/w:tbl><w:p><w:r><w:drawing>/u);
  });

  it('lets words that surely fit their box wrap in it, for Word narrows a box that does not', async () => {
    interface Case {
      readonly body?: string;
      readonly size?: number;
      readonly para?: string;
      readonly bullet?: string;
      readonly run?: string;
      readonly latin?: string;
      readonly geometry?: string;
      readonly line?: string;
    }
    const slide = (words: string, given: Case = {}): Uint8Array => {
      const {
        body = '',
        size = 40,
        para = '',
        bullet = '',
        run = '',
        latin = '',
        geometry = 'rect',
        line = '',
      } = given;
      const properties = `<a:rPr sz="${size * 100}"${run}>${latin}</a:rPr>`;
      const runs = words
        .split('|')
        .map((part) => `<a:r>${properties}<a:t>${part}</a:t></a:r>`)
        .join(`<a:br>${properties}</a:br>`);
      return buildPptx([
        box(
          `<a:p><a:pPr algn="ctr"${para}>${bullet}</a:pPr>${runs}</a:p>`,
          line,
          ` wrap="none"${body.includes('lIns') ? '' : ' lIns="0"'} rIns="0"${body}`,
        ).replace('prst="rect"', `prst="${geometry}"`),
      ]);
    };
    const wraps = async (words: string, given?: Case): Promise<boolean> =>
      !(await writtenFrom(slide(words, given))).includes('wrap="none"');
    /** The largest size at which the words wrap. */
    const upTo = async (words: string, given: Case = {}): Promise<number> => {
      let size = 100;
      while (size > 0 && !(await wraps(words, { ...given, size }))) size--;
      return size;
    };
    const face = (name: string, more = ''): Case => ({
      run: more,
      latin: `<a:latin typeface="${name}"/>`,
    });
    const arial = face('Arial');
    // The box is 300 points wide, and Arial's "a title of" 3.502 of its size: with a
    // fiftieth more, 83 points fit.
    expect(await upTo('a title of', arial)).toBe(83);
    expect(await upTo('a title of', face('Arial', ' b="1"'))).toBe(76);
    expect(await upTo('a title of', face('Arial', ' cap="all"'))).toBe(55);
    expect(await upTo('a title of', face('Arial', ' cap="small"'))).toBe(55);
    expect(await upTo('a title of', face('Arial', ' spc="1000"'))).toBe(55);
    expect(await upTo('a title of', face('Times New Roman'))).toBe(88);
    expect(await upTo('a title of', face('Courier New'))).toBe(49);
    // Of no other face the widths are known: a quarter more than Arial's, or 0.62 a letter.
    expect(await upTo('a title of', face('Verdana'))).toBe(68);
    expect(await upTo('a title of', face('Verdana', ' b="1"'))).toBe(62);
    expect(await upTo('a title of', face('Consolas'))).toBe(48);
    expect(await upTo('漢字', arial)).toBe(100);
    expect(await upTo('漢字漢字', arial)).toBe(62);
    expect(await upTo('a title of|a', arial)).toBe(83);
    expect(await upTo('a|a title of', arial)).toBe(83);
    // Sides that take 30 points from the words, and an ellipse, 0.7071 of whose width they have.
    expect(await upTo('a title of', { ...arial, body: ' lIns="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, para: ' marL="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, para: ' marR="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, para: ' indent="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, geometry: 'ellipse' })).toBe(59);
    // A line round the box takes its width from them, 30 points of it.
    const line = '<a:ln w="381000"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
    expect(await upTo('a title of', { ...arial, line })).toBe(75);
    const small = { ...arial, size: 20 };
    // Which part of a ring Word sets its words in is not known.
    expect(await wraps('a title', { ...small, geometry: 'donut' })).toBe(false);
    expect(await wraps('a title', { ...small, bullet: '<a:buChar char="•"/>' })).toBe(true);
    expect(await wraps('a\tb', small)).toBe(false);
    expect(await wraps('a title', { ...small, body: ' vert="vert"' })).toBe(false);
    // Word's own box keeps it: there it says how wide the box is.
    const { markersStand: _unset, ...flow } = Ream.parse(slide('a title')).flow;
    const { bytes } = writeDocx({ ...flow, typesetBy: 'word' });
    expect(strFromU8(unzipSync(bytes)['word/document.xml']!)).toContain('wrap="none"');
  });
});
