// ECMA-376 Part 1 §17.3.1.1/§17.3.1.3 — `w:beforeAutospacing` and
// `w:afterAutospacing` ask for HTML's automatic 14pt, in every compatibility
// mode. Measured in Word for Mac by the positions of 11pt Calibri paragraphs.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const LINE = (11 * 2500) / 2048;
const ASCENT = (11 * 1950) / 2048;
const RPR = '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>';
const AUTO = 'w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"';

const para = (text: string, spacing: string): string =>
  `<w:p><w:pPr><w:spacing ${spacing} w:line="240" w:lineRule="auto"/>${RPR}</w:pPr>` +
  `<w:r>${RPR}<w:t>${text}</w:t></w:r></w:p>`;

const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';

const mode = (n: number): string =>
  '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
  `w:uri="http://schemas.microsoft.com/office/word" w:val="${String(n)}"/></w:compat>`;

function parsed(body: string, settingsXml?: string): FlowDoc {
  const docx = buildDocxFromBody(body + SECTION, settingsXml === undefined ? {} : { settingsXml });
  return Ream.parse(docx).flow;
}

function laidOut(flow: FlowDoc, profile?: 'libreoffice'): ReadonlyArray<PageItem> {
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  }).pages[0]!.commands;
}

function firstPage(body: string, settingsXml?: string): ReadonlyArray<PageItem> {
  return laidOut(parsed(body, settingsXml));
}

function baseline(items: ReadonlyArray<PageItem>, text: string): number {
  const hit = items.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === text),
  );
  if (!hit) throw new Error(`no line "${text}"`);
  return hit.baselineY;
}

describe('automatic paragraph spacing (§17.3.1.1/§17.3.1.3)', () => {
  it('is 14pt whatever the mode, and two such paragraphs share it', () => {
    // Word: 14.02 apart in modes 14, 15 and none — the stated 5pt ignored.
    for (const settings of [mode(14), mode(15), undefined]) {
      const page = firstPage(
        para('A', 'w:before="0" w:after="0"') + para('B', AUTO) + para('C', AUTO),
        settings,
      );
      expect(baseline(page, 'C') - baseline(page, 'B') - LINE).toBeCloseTo(14, 3);
    }
  });

  it('is not given to the document’s first paragraph, as a stated space is', () => {
    // Word: 72.00 for an automatic space before, 95.45 for a stated 24pt.
    expect(baseline(firstPage(para('A', AUTO), mode(15)), 'A') - ASCENT).toBeCloseTo(72, 3);
    expect(
      baseline(firstPage(para('A', 'w:before="480" w:after="0"'), mode(15)), 'A') - ASCENT,
    ).toBeCloseTo(72 + 24, 3);
  });

  // Word for Mac and LibreOffice, our probes as and at (22 cases in modes 14
  // and 15). The gaps between the paragraphs A, B, C and D of a page, over a
  // line's own height.
  const LIST =
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>';
  const STYLES =
    '<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>' +
    `<w:style w:type="paragraph" w:styleId="Web"><w:name w:val="Normal (Web)"/><w:pPr><w:spacing ${AUTO}/></w:pPr></w:style>` +
    '<w:style w:type="paragraph" w:styleId="Kid"><w:name w:val="Kid"/><w:basedOn w:val="Web"/><w:pPr><w:spacing w:before="600" w:after="600"/></w:pPr></w:style>';
  const styled = (text: string, id?: string, rest = ''): string =>
    `<w:p><w:pPr>${id ? `<w:pStyle w:val="${id}"/>` : ''}${rest}${RPR}</w:pPr><w:r>${RPR}<w:t>${text}</w:t></w:r></w:p>`;
  const item = (n: number): string =>
    `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${String(n)}"/></w:numPr>`;
  const gaps = (
    body: string,
    profile?: 'libreoffice',
    settingsXml = mode(15),
  ): ReadonlyArray<number> => {
    const docx = buildDocxFromBody(body + SECTION, {
      settingsXml,
      stylesXml: STYLES,
      numberingXml: LIST,
    });
    const page = laidOut(Ream.parse(docx).flow, profile);
    const at = ['A', 'B', 'C', 'D'].map((t) => baseline(page, t));
    return at.slice(1).map((y, i) => Math.round((y - at[i]! - LINE) * 10) / 10);
  };

  it('counts where a style asks for it, and the style’s styles inherit it', () => {
    const between = (b: string, c: string): ReadonlyArray<number> =>
      gaps(styled('A') + b + c + styled('D'));
    expect(between(styled('B', 'Web'), styled('C', 'Web'))).toEqual([14, 14, 14]);
    // §17.3.1.33 — lengths a style states beside a flag it inherits are ignored…
    expect(between(styled('B', 'Kid'), styled('C', 'Kid'))).toEqual([14, 14, 14]);
    // …and a paragraph's own are what is left where it turns the flag off, or
    // the style's: 5 pt.
    const off = '<w:spacing w:before="0" w:beforeAutospacing="0" w:afterAutospacing="0"/>';
    expect(between(styled('B', 'Web', off), styled('C'))).toEqual([0, 5, 0]);
  });

  it('does not stand between two items of one list', () => {
    const items = (b: number, c: number): ReadonlyArray<number> =>
      gaps(styled('A') + styled('B', 'Web', item(b)) + styled('C', 'Web', item(c)) + styled('D'));
    expect(items(1, 1)).toEqual([14, 0, 14]);
    expect(items(1, 2)).toEqual([14, 14, 14]);
  });

  it('nor over an item under a plain one of its list, but in LibreOffice', () => {
    // Word, our probe at, case 4: A, B a plain item, C an automatic one.
    const body =
      styled('A') + styled('B', undefined, item(1)) + styled('C', 'Web', item(1)) + styled('D');
    expect(gaps(body)).toEqual([0, 0, 14]);
    // Its own lines are another height.
    const [plain, ...rest] = gaps(body, 'libreoffice');
    expect(rest.map((g) => Math.round((g - plain!) * 10) / 10)).toEqual([14, 14]);
  });

  it('stands neither over a cell’s first paragraph nor under its last', () => {
    const cell = (inner: string): string =>
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
    const body = styled('A') + cell(styled('B', 'Web') + styled('C', 'Web')) + styled('D');
    expect(gaps(body)).toEqual([0, 14, 0]);
  });

  describe('under w:doNotUseHTMLParagraphAutoSpacing (§17.15.3)', () => {
    // Word for Mac and LibreOffice, our probes asn, atn, asr and asu, in modes
    // 14 and 15 alike: both spaces for the larger. An automatic one is none in
    // Word, which takes the length stated, 5pt where Word wrote the flag; in
    // LibreOffice it is 5pt.
    const FIXED = '<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>';
    // A text box 100 pt from the paper's side and 200 from its top.
    const boxRun = (inner: string): string =>
      '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>2540000</wp:posOffset></wp:positionV>' +
      '<wp:extent cx="2540000" cy="1905000"/><wp:wrapNone/><wp:docPr id="5" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1905000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
      `<wps:txbx><w:txbxContent>${inner || '<w:p/>'}</w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const cell = (inner: string): string =>
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
    const spaced = (text: string, before: number, after: number): string =>
      styled(
        text,
        undefined,
        `<w:spacing w:before="${String(before * 20)}" w:after="${String(after * 20)}"/>`,
      );

    // LibreOffice's lines are another height, which the first gap shows.
    const inLibreOffice = (body: string): ReadonlyArray<number> => {
      const [none] = gaps(styled('A') + styled('B') + styled('C') + styled('D'), 'libreoffice');
      return gaps(body, 'libreoffice', FIXED).map((g) => Math.round((g - none!) * 10) / 10);
    };
    const between = (b: string, c: string): string => styled('A') + b + c + styled('D');

    it('the length stated stands for an automatic space, the paragraph’s or a style’s', () => {
      const own = `<w:spacing ${AUTO}/>`;
      const byItself = between(styled('B', undefined, own), styled('C', undefined, own));
      expect(gaps(byItself, undefined, FIXED)).toEqual([5, 10, 5]);
      expect(inLibreOffice(byItself)).toEqual([5, 10, 5]);
      const byStyle = between(styled('B', 'Web'), styled('C', 'Kid'));
      expect(gaps(byStyle, undefined, FIXED)).toEqual([5, 35, 30]);
      expect(inLibreOffice(byStyle)).toEqual([5, 10, 5]);
    });

    it('and none where none is stated, or 0', () => {
      const flags = 'w:beforeAutospacing="1" w:afterAutospacing="1"';
      for (const spacing of [flags, `w:before="0" w:after="0" ${flags}`]) {
        const own = `<w:spacing ${spacing}/>`;
        const body = between(styled('B', undefined, own), styled('C', undefined, own));
        expect(gaps(body, undefined, FIXED)).toEqual([0, 0, 0]);
        expect(inLibreOffice(body)).toEqual([5, 10, 5]);
      }
    });

    it('stands between two items of one list, but in LibreOffice', () => {
      const body = between(styled('B', 'Web', item(1)), styled('C', 'Web', item(1)));
      expect(gaps(body, undefined, FIXED)).toEqual([5, 10, 5]);
      expect(inLibreOffice(body)).toEqual([5, 0, 5]);
      // Under an item whose own space after is not automatic both keep it.
      const mixed = between(styled('B', undefined, item(1)), styled('C', 'Web', item(1)));
      expect(gaps(mixed, undefined, FIXED)).toEqual([0, 5, 5]);
      expect(inLibreOffice(mixed)).toEqual([0, 5, 5]);
    });

    it('the space after one paragraph and the space before the next add up', () => {
      const body = spaced('A', 0, 6) + spaced('B', 12, 10) + spaced('C', 10, 0) + styled('D');
      expect(gaps(body)).toEqual([12, 10, 0]);
      expect(gaps(body, undefined, FIXED)).toEqual([18, 20, 0]);
    });

    it('is so where a table style asks for it, and on a paragraph of nothing but a drawing', () => {
      const docx = (body: string): ReadonlyArray<PageItem> =>
        laidOut(
          Ream.parse(
            buildDocxFromBody(body + SECTION, {
              settingsXml: FIXED,
              stylesXml:
                STYLES +
                `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:pPr><w:spacing ${AUTO}/></w:pPr></w:style>`,
            }),
          ).flow,
        );
      const between = (page: ReadonlyArray<PageItem>, a: string, b: string): number =>
        Math.round((baseline(page, b) - baseline(page, a) - LINE) * 10) / 10;
      const styledTable = cell(styled('B') + styled('C')).replace(
        '<w:tblPr>',
        '<w:tblPr><w:tblStyle w:val="T"/>',
      );
      expect(between(docx(styled('A') + styledTable + styled('D')), 'B', 'C')).toBe(10);
      const over = (p: string): number => between(docx(styled('A') + p + styled('D')), 'A', 'D');
      // An inline shape, its line and the spaces of its paragraph.
      const inline = boxRun('')
        .replace(
          /<wp:anchor[^>]*>/u,
          '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">',
        )
        .replace(/<wp:simplePos.*<\/wp:positionV>/u, '')
        .replace('<wp:wrapNone/>', '')
        .replace('</wp:anchor>', '</wp:inline>');
      for (const drawing of [boxRun(''), inline]) {
        const alone = `<w:p><w:pPr><w:spacing ${AUTO}/>${RPR}</w:pPr>${drawing}</w:p>`;
        const stated = alone.replace(AUTO, 'w:before="100" w:after="100"');
        expect(over(alone)).toBeCloseTo(over(stated), 3);
      }
    });

    it('stands at a cell’s edges, and over the document’s first paragraph', () => {
      const body = styled('A') + cell(styled('B', 'Web') + styled('C', 'Web')) + styled('D');
      expect(gaps(body, undefined, FIXED)).toEqual([5, 10, 5]);
      expect(baseline(firstPage(para('A', AUTO), FIXED), 'A') - ASCENT).toBeCloseTo(72 + 5, 3);
    });

    it('adds up in a cell', () => {
      const inner = spaced('B', 0, 6) + spaced('C', 12, 0);
      expect(gaps(styled('A') + cell(inner) + styled('D'), undefined, FIXED)[1]).toBe(18);
    });

    it('leaves a page’s top as it is', () => {
      // Word and LibreOffice, asr 15: no space before opens a page after a break.
      const top = (settings: string): number => {
        const flow = parsed(
          para('A', 'w:before="0" w:after="0"') +
            '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
            para('B', 'w:before="200" w:after="0"') +
            para('C', 'w:before="200" w:after="0"'),
          settings,
        );
        const pages = layoutStyledDocument(flow.body, {
          registry: FontRegistry.fromBytes(FONTS),
          ...flowRenderOptions(flow),
        }).pages;
        return baseline(pages[1]!.commands, 'B') - ASCENT;
      };
      expect(top(FIXED)).toBeCloseTo(top(mode(14)), 3);
    });

    it('opens a text box too', () => {
      // The length stated, as any; without the setting none (LibreOffice, bx).
      const box = (inner: string): string => `<w:p>${boxRun(inner)}</w:p>`;
      const first = (settings: string): number => {
        const page = firstPage(
          para('A', 'w:before="0" w:after="0"') + box(para('B', AUTO) + para('C', AUTO)),
          settings,
        );
        return baseline(page, 'B');
      };
      expect(first(FIXED) - first(mode(15))).toBeCloseTo(5, 3);
    });

    it('counts in what a title keeps with it', () => {
      // A title, a second one and the text under them, with room on the page
      // for all but one of the spaces between.
      const keeps = (text: string, spacing: string): string =>
        para(text, spacing).replace('<w:pPr>', '<w:pPr><w:keepNext/>');
      const onFirst = (lead: number, settings: string): boolean => {
        const flow = parsed(
          para('A', `w:before="0" w:after="${String(lead * 20)}"`) +
            keeps('B', 'w:before="0" w:after="400"') +
            para('C', 'w:before="400" w:after="0"'),
          settings,
        );
        const page = laidOut(flow);
        return page.some(
          (c) =>
            c.type === 'line' && c.line.tokens.some((x) => x.kind === 'text' && x.text === 'B'),
        );
      };
      // Three lines and the one space, or both, under the text's 697.9 pt.
      const text = 841.9 - 144 - 3 * LINE;
      expect(onFirst(Math.floor(text - 20) - 1, mode(15))).toBe(true);
      expect(onFirst(Math.floor(text - 20) - 1, FIXED)).toBe(false);
      expect(onFirst(Math.floor(text - 40) - 1, FIXED)).toBe(true);
    });

    it('is written back', () => {
      const back = writeDocx(parsed(para('A', AUTO) + para('B', AUTO), FIXED)).bytes;
      const { doc } = readDocx(back);
      const page = laidOut(doc);
      expect(baseline(page, 'B') - baseline(page, 'A') - LINE).toBeCloseTo(10, 3);
      // The flag too, beside the length it leaves: LibreOffice reads it.
      const first = doc.body[0]!;
      expect(first.kind === 'paragraph' && first.paragraph.properties).toMatchObject({
        spacingBefore: 5,
        spacingBeforeAutoIdle: true,
        spacingAfterAutoIdle: true,
      });
    });
  });

  it('stays automatic through a .docx of Ream’s own', () => {
    // Written back as the 14pt alone, the space read as a stated one, and the
    // document's first paragraph came down by it (bug59058's every page).
    const back = readDocx(writeDocx(parsed(para('A', AUTO) + para('B', AUTO), mode(15))).bytes);
    const page = laidOut(back.doc);
    expect(baseline(page, 'A') - ASCENT).toBeCloseTo(72, 3);
    expect(baseline(page, 'B') - baseline(page, 'A') - LINE).toBeCloseTo(14, 3);
  });
});
