import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { pageItemBounds } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// What sizes a Word drawing beside the extent it states: a share of the page or
// its margins ([MS-ODRAWXML] `wp14:sizeRelH/V`), and a locked canvas's own scale
// (§20.3). The numbers are Word for Mac's prints of our probes tct, tcu, tcv
// (modes 14 and 15 alike) and lcv, and LibreOffice's of the same files. The page
// is a letter one with margins of an inch: its text is 468 × 648 pt.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const EMU = 12700;
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const WP =
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"';
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const size = (w: number, h: number): string => `cx="${String(w * EMU)}" cy="${String(h * EMU)}"`;

const anchored = (w: number, h: number, graphic: string, shares = ''): string =>
  `<w:p><w:r><w:drawing><wp:anchor ${WP} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
  `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
  `<wp:extent ${size(w, h)}/><wp:wrapNone/><wp:docPr id="1" name="d"/><a:graphic ${A}>${graphic}</a:graphic>${shares}</wp:anchor></w:drawing></w:r></w:p>`;
const across = (pct: number, of = 'margin'): string =>
  `<wp14:sizeRelH relativeFrom="${of}"><wp14:pctWidth>${String(pct * 1000)}</wp14:pctWidth></wp14:sizeRelH>`;
const down = (pct: number, of = 'margin'): string =>
  `<wp14:sizeRelV relativeFrom="${of}"><wp14:pctHeight>${String(pct * 1000)}</wp14:pctHeight></wp14:sizeRelV>`;
const box = (w: number, h: number, vert: string, shares: string): string =>
  anchored(
    w,
    h,
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/>' +
      `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size(w, h)}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="CFE4F1"/></a:solidFill></wps:spPr>` +
      `<wps:txbx><w:txbxContent><w:p><w:r><w:t>one</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr vert="${vert}"/></wps:wsp></a:graphicData>`,
    shares,
  );

const image = { bytes: buildTinyPng(4, 2, [200, 30, 30, 255]), extension: 'png' };
function commandsOf(body: string, layoutProfile: 'word' | 'libreoffice') {
  const flow = Ream.parse(
    buildDocxFromBody(body + SECT, {
      images: { rId100: { ...image, contentType: 'image/png' } },
    }),
  ).flow;
  return layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile,
  }).pages[0]!.commands;
}
const tenth = (n: number): number => Math.round(n * 10) / 10;
/** The sizes a box is drawn at, in Word and in LibreOffice. */
const sizes = (body: string) =>
  (['word', 'libreoffice'] as const).map((profile) => {
    const shape = commandsOf(body, profile).find((c) => c.type === 'shape')!;
    const { x0, y0, x1, y1 } = pageItemBounds(shape);
    // A shape's bounds leave a point about it for its outline.
    return [tenth(x1 - x0 - 2), tenth(y1 - y0 - 2)];
  });

describe('a drawing sized by a share of the page', () => {
  it('takes each side on its own, the other as it is stated (tct 5, 6; tcv 5, 6)', () => {
    expect(sizes(box(60, 200, 'horz', across(20)))).toEqual([
      [93.6, 200],
      [93.6, 200],
    ]);
    expect(sizes(box(60, 200, 'horz', down(20, 'page')))).toEqual([
      [60, 158.4],
      [60, 158.4],
    ]);
  });

  it('takes no share of the width where its text stands, in Word (tct 1, 4, 7; tcu 1-5, 8)', () => {
    for (const vert of ['vert', 'vert270']) {
      expect(sizes(box(60, 200, vert, across(20) + down(40)))).toEqual([
        [60, 259.2],
        [93.6, 259.2],
      ]);
      // A narrower one neither.
      expect(sizes(box(120, 200, vert, across(10)))[0]).toEqual([120, 200]);
    }
  });

  it('is no picture: one keeps the size it states (tcv 1-4)', () => {
    const pic =
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId100"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size(100, 50)}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>`;
    for (const profile of ['word', 'libreoffice'] as const) {
      const drawn = commandsOf(anchored(100, 50, pic, across(40) + down(20)), profile);
      expect(drawn.find((c) => c.type === 'image')).toMatchObject({ width: 100, height: 50 });
    }
  });
});

describe('a locked canvas (§20.3)', () => {
  const member =
    '<a:sp><a:nvSpPr><a:cNvPr id="2" name="s"/><a:cNvSpPr/></a:nvSpPr>' +
    `<a:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size(400, 200)}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="${String(4 * EMU)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></a:spPr>` +
    `<a:txSp><a:txBody><a:bodyPr wrap="square" tIns="${String(10 * EMU)}"/><a:lstStyle/><a:p><a:pPr marL="${String(20 * EMU)}"/><a:r><a:rPr lang="en-US" sz="2000"/><a:t>words</a:t></a:r></a:p></a:txBody><a:useSpRect/></a:txSp></a:sp>`;
  const canvas = (w: number, h: number, of = member): string =>
    anchored(
      w,
      h,
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"><lc:lockedCanvas xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"><a:nvGrpSpPr><a:cNvPr id="0" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr>' +
        `<a:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size(400, 200)}/><a:chOff x="0" y="0"/><a:chExt ${size(400, 200)}/></a:xfrm></a:grpSpPr>${of}</lc:lockedCanvas></a:graphicData>`,
    );
  const drawn = (w: number, h: number) => {
    const items = commandsOf(canvas(w, h), 'word');
    const line = items.find((c) => c.type === 'line' && c.line.tokens.length > 0)!;
    const shape = items.find((c) => c.type === 'shape')!;
    if (line.type !== 'line') throw new Error('not drawn');
    return {
      size: line.line.maxFontSizePt,
      x: tenth(line.originX - 72),
      y: tenth(line.baselineY - 72),
      rule: shape.shape.stroke?.widthPt,
    };
  };

  it('is drawn as one picture: its words, their insets and its rules shrink with it (lcv 1-5)', () => {
    const whole = drawn(400, 200);
    expect(whole).toMatchObject({ size: 20, x: 27.2, rule: 4 });
    const half = drawn(200, 100);
    expect(half).toMatchObject({ size: 10, x: 13.6, rule: 2 });
    expect(half.y).toBeCloseTo(whole.y / 2, 0);
  });

  // A box as low as a label of a diagram, 20 pt high, with text that does not wrap.
  const label =
    '<a:sp><a:nvSpPr><a:cNvPr id="2" name="s"/><a:cNvSpPr/></a:nvSpPr>' +
    `<a:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size(300, 20)}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></a:spPr>` +
    '<a:txSp><a:txBody><a:bodyPr wrap="none" anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1400"/><a:t>label</a:t></a:r></a:p></a:txBody><a:useSpRect/></a:txSp></a:sp>';
  const plain = '<w:docDefaults><w:pPrDefault/></w:docDefaults>';
  const loud =
    '<w:docDefaults><w:rPrDefault><w:rPr><w:b/><w:i/><w:color w:val="CC0000"/><w:spacing w:val="40"/><w:sz w:val="60"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:before="200" w:after="300" w:line="480" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:ind w:left="400"/><w:jc w:val="right"/></w:pPr></w:style>';
  const file = (stylesXml: string): Uint8Array =>
    buildDocxFromBody(canvas(400, 200, label) + SECT, { stylesXml });
  const pageOf = (docx: Uint8Array) => {
    const flow = Ream.parse(docx).flow;
    return layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes(FONTS),
    }).pages[0]!.commands;
  };
  const linesOf = (docx: Uint8Array) =>
    pageOf(docx).flatMap((c) => {
      if (c.type !== 'line' || c.line.tokens.length === 0) return [];
      const token = c.line.tokens[0]!;
      if (token.kind !== 'text') return [];
      const { text, widthPt, fontSizePt } = token;
      const { bold, italic, colorHex } = token.resolvedRun;
      const [x, y] = [tenth(c.originX - 72), tenth(c.baselineY - 72)];
      return [{ text, bold, italic, colorHex, widthPt, fontSizePt, x, y }];
    });

  it("takes nothing of the document's styles into its words (lcv14s)", () => {
    const [line] = linesOf(file(loud));
    expect(line).toMatchObject({ text: 'label', bold: false, italic: false, colorHex: '000000' });
    expect(line!.x).toBeCloseTo(7.2, 1);
    expect(linesOf(file(loud))).toEqual(linesOf(file(plain)));
  });

  it('comes through a .docx copy with its boxes as wide and its words whole', () => {
    const { bytes } = writeDocx(readDocx(file(loud)).doc);
    const before = linesOf(file(loud))[0]!;
    const after = linesOf(bytes)[0]!;
    expect(after.text).toBe('label');
    expect(after.x).toBeCloseTo(before.x, 0);
    expect(after.y).toBeCloseTo(before.y, 0);
    const box = pageOf(bytes).find((c) => c.type === 'shape')!;
    const { x0, x1 } = pageItemBounds(box);
    expect(x1 - x0 - 2).toBeCloseTo(300, 0);
  });
});
