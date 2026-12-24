import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { FlowDoc } from '@/core/ir/flow';
import type { Run } from '@/core/document-model';
import type { TextLineItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { ResourceStore, pt } from '@/core/ir';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// What the lines of a list and of a text box stand at in LibreOffice, by the pages it made
// of the corpus files named here. Words of Calibri: 1536 above and 964 below in 2048ths of
// the size there; Symbol 1436 and 612.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const [TOP, SIZE] = [72, 16];
const CALIBRI = { above: (1536 * SIZE) / 2048, below: (964 * SIZE) / 2048 };
const PAGE =
  `<w:sectPr><w:pgSz w:w="9000" w:h="12000"/><w:pgMar w:top="${String(TOP * 20)}" w:right="720" ` +
  'w:bottom="720" w:left="720" w:header="200" w:footer="200"/></w:sectPr>';
const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>' +
  `<w:sz w:val="${String(2 * SIZE)}"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>`;
const near = (n: number | undefined): number => Math.round((n ?? NaN) * 100) / 100;

/** The commands of the first page of a flow. */
const drawn = (flow: FlowDoc, profile: LayoutProfile) =>
  layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  }).pages[0]!.commands;
/** How far under the head of the text the baseline of a line with these words is. */
const baseline = (commands: ReturnType<typeof drawn>, words: string): number => {
  const line = commands.find(
    (c): c is TextLineItem =>
      c.type === 'line' &&
      c.line.tokens.some((token) => token.kind === 'text' && token.text.includes(words)),
  );
  return near((line?.baselineY ?? NaN) - TOP);
};

describe('a list item in LibreOffice', () => {
  const item = (words: string): string =>
    '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
    `${words && `<w:r><w:t>${words}</w:t></w:r>`}</w:p>`;
  /** A list of these items with a bullet of Symbol so large, and a plain line after them. */
  const list = (size: number, ...items: ReadonlyArray<string>): FlowDoc =>
    Ream.parse(
      buildDocxFromBody(
        `${items.map(item).join('')}<w:p><w:r><w:t>after</w:t></w:r></w:p>${PAGE}`,
        {
          stylesXml: STYLES,
          numberingXml:
            '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
            '<w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:rPr>' +
            `<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/><w:sz w:val="${String(2 * size)}"/>` +
            '</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
        },
      ),
    ).flow;

  it('is no taller for a bullet of Symbol as large as its words (Numbering.docx)', () => {
    const page = drawn(list(SIZE, 'one', 'two'), 'libreoffice');
    const pitch = CALIBRI.above + CALIBRI.below;
    expect(baseline(page, 'one')).toBe(near(CALIBRI.above));
    expect(baseline(page, 'two')).toBe(near(CALIBRI.above + pitch));
    expect(baseline(page, 'after')).toBe(near(CALIBRI.above + 2 * pitch));
  });

  it('counts a larger bullet above the baseline and below it (lvlPicBulletId.docx)', () => {
    const page = drawn(list(32, 'one'), 'libreoffice');
    expect(baseline(page, 'one')).toBe(near((1436 * 32) / 2048));
    expect(baseline(page, 'after')).toBe(near(32 + CALIBRI.above));
  });

  it('without words is as tall as its paragraph’s mark (chartex.docx)', () => {
    const page = drawn(list(6, ''), 'libreoffice');
    expect(baseline(page, 'after')).toBe(near(2 * CALIBRI.above + CALIBRI.below));
    // …and a taller bullet counts beside it.
    expect(baseline(drawn(list(32, ''), 'libreoffice'), 'after')).toBe(near(32 + CALIBRI.above));
  });

  it('has a picture for its bullet 7.9pt tall on the baseline (tdf106606.docx)', () => {
    const read = list(SIZE, 'one', 'two');
    const resource = new ResourceStore().put(buildTinyPng(2, 2, [9, 9, 9, 255]));
    const inlineImage = { resource, width: pt(20), height: pt(40) };
    const pictured = (run: Run): Run =>
      run.listMarker === true && run.text !== '\t' ? { ...run, text: '', inlineImage } : run;
    const body = read.body.map((el) =>
      el.kind === 'paragraph'
        ? { ...el, paragraph: { ...el.paragraph, runs: el.paragraph.runs.map(pictured) } }
        : el,
    );
    const flow = { ...read, body };
    const page = drawn(flow, 'libreoffice');
    const bullets = page.flatMap((c) =>
      c.type === 'line' ? c.line.tokens.filter((token) => token.kind === 'image') : [],
    );
    expect(bullets).toHaveLength(2);
    expect(bullets[0]).toMatchObject({
      widthPt: 3.97,
      drawBox: { dxPt: 0, dyPt: 0, widthPt: 3.97, heightPt: 7.94 },
    });
    expect(baseline(page, 'two')).toBe(near(2 * CALIBRI.above + CALIBRI.below));
  });
});

describe('the end of a text box in LibreOffice', () => {
  const e = (n: number): string => String(n * 12700);
  /** Where a line stands in a box 100 pt tall with this anchor, and this after it. */
  const inBox = (anchor: 't' | 'ctr' | 'b', spacing: string, profile: LayoutProfile): number => {
    const { flow } = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
          `<wp:positionH relativeFrom="page"><wp:posOffset>${e(100)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${e(TOP)}</wp:posOffset></wp:positionV>` +
          `<wp:extent cx="${e(200)}" cy="${e(100)}"/><wp:wrapNone/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/>` +
          `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(200)}" cy="${e(100)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>` +
          `<wps:txbx><w:txbxContent><w:p><w:pPr>${spacing}</w:pPr><w:r><w:t>boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
          `<wps:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="${anchor}"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>${PAGE}`,
        { stylesXml: STYLES },
      ),
    );
    return baseline(drawn(flow, profile), 'boxed');
  };
  const NONE = '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>';
  const SPACED = '<w:spacing w:after="200" w:line="480" w:lineRule="auto"/>';

  it('has neither the space after its last paragraph nor its last line’s spacing', () => {
    // fdo65295.docx, dml-textframe-vertadjust.docx.
    const spare = 100 - CALIBRI.above - CALIBRI.below;
    for (const [anchor, share] of [
      ['t', 0],
      ['ctr', 0.5],
      ['b', 1],
    ] as const) {
      const at = near(share * spare + CALIBRI.above);
      expect([anchor, inBox(anchor, NONE, 'libreoffice')]).toEqual([anchor, at]);
      expect([anchor, inBox(anchor, SPACED, 'libreoffice')]).toEqual([anchor, at]);
    }
  });

  it('has the space after it in Word', () => {
    expect(inBox('b', SPACED, 'word')).toBeLessThan(inBox('b', NONE, 'word') - 9.9);
  });
});
