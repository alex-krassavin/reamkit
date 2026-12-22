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
  const gaps = (body: string, profile?: 'libreoffice'): ReadonlyArray<number> => {
    const docx = buildDocxFromBody(body + SECTION, {
      settingsXml: mode(15),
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

  it('stays automatic through a .docx of Ream’s own', () => {
    // Written back as the 14pt alone, the space read as a stated one, and the
    // document's first paragraph came down by it (bug59058's every page).
    const back = readDocx(writeDocx(parsed(para('A', AUTO) + para('B', AUTO), mode(15))).bytes);
    const page = laidOut(back.doc);
    expect(baseline(page, 'A') - ASCENT).toBeCloseTo(72, 3);
    expect(baseline(page, 'B') - baseline(page, 'A') - LINE).toBeCloseTo(14, 3);
  });
});
