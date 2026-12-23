import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { pageItemBounds } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { writeDocx } from '@/word/docx-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §20.1.10.84 `wrap="none"`, VML's `mso-wrap-style:none` — a box whose text does
// not wrap. Word for Mac gives it the width of its text (probes wrn, wrl and
// wrc, modes 14 and 15); LibreOffice keeps the box and lets the words run on.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const EMU = 12700;
const e = (n: number): string => String(n * EMU);
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

interface Box {
  readonly inner: string;
  readonly at?: string;
  readonly fit?: string;
  readonly inset?: number;
  readonly preset?: string;
  readonly share?: boolean;
  readonly vert?: string;
}
/** A box stated 200 by 60 pt. */
const box = ({
  inner,
  at = `<wp:posOffset>${e(50)}</wp:posOffset>`,
  fit = 'noAutofit',
  inset = 0,
  preset = 'rect',
  share = false,
  vert = 'horz',
}: Box): string =>
  '<w:p><w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="margin">${at}</wp:positionH><wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${e(200)}" cy="${e(60)}"/><wp:wrapNone/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/>` +
  `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(200)}" cy="${e(60)}"/></a:xfrm><a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFF99"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>` +
  `<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr wrap="none" vert="${vert}" lIns="${e(inset)}" tIns="${e(inset)}" rIns="${e(inset)}" bIns="${e(inset)}"><a:${fit}/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>` +
  (share
    ? '<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH>'
    : '') +
  '</wp:anchor></w:drawing></w:r></w:p>';
const vml = (inner: string, style = ''): string =>
  '<w:p><w:r><w:pict><v:rect style="position:absolute;margin-left:50pt;margin-top:0;width:200pt;height:60pt;' +
  `mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin;${style}" stroked="f"><v:textbox inset="0,0,0,0"><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>`;

type Profile = 'word' | 'libreoffice';
function drawn(docx: Uint8Array, layoutProfile: Profile = 'word') {
  const flow = Ream.parse(docx).flow;
  const items = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile,
  }).pages[0]!.commands;
  // Its bounds, less the point an item of a page is given on every side.
  const at = pageItemBounds(items.find((c) => c.type === 'shape')!);
  const [x0, x1, y0, y1] = [at.x0 + 1, at.x1 - 1, at.y0 + 1, at.y1 - 1];
  const lines = items.flatMap((c) =>
    c.type === 'line' && c.line.contentWidthPt > 0
      ? [{ x: c.originX - 72, width: c.line.contentWidthPt }]
      : [],
  );
  const left = Math.min(...lines.map((l) => l.x));
  const right = Math.max(...lines.map((l) => l.x + l.width));
  return { x: x0 - 72, width: x1 - x0, height: y1 - y0, lines, left, right };
}
const of = (o: Box, profile?: Profile) => drawn(buildDocxFromBody(box(o)), profile);
const SHORT = p('HEADED');
const LONG = p('HEADED WORDS '.repeat(4).trim());
const LONGER = p('HEADED WORDS '.repeat(12).trim());

describe('a text box that does not wrap its text', () => {
  it('is as wide as its longest line, smaller or larger than it says', () => {
    for (const inner of [SHORT, LONG, SHORT + LONG]) {
      const b = of({ inner });
      expect(b.lines).toHaveLength(inner === SHORT + LONG ? 2 : 1);
      expect(b.x).toBeCloseTo(50, 3);
      expect(b.width).toBeCloseTo(Math.max(...b.lines.map((l) => l.width)), 3);
      expect(b.height).toBeCloseTo(60, 3);
    }
    expect(of({ inner: SHORT }).width).toBeLessThan(60);
    expect(of({ inner: LONG }).width).toBeGreaterThan(300);
  });

  it('counts the insets, the indents and the rectangle of its preset', () => {
    const text = of({ inner: SHORT }).width;
    expect(of({ inner: SHORT, inset: 10 }).width).toBeCloseTo(text + 20, 3);
    const indented = p('HEADED', '<w:ind w:left="400" w:right="600" w:firstLine="200"/>');
    expect(of({ inner: indented }).width).toBeCloseTo(text + 60, 3);
    // An ellipse 200 pt wide keeps 14.6 % of it clear at either side.
    expect(of({ inner: SHORT, preset: 'ellipse' }).width).toBeCloseTo(text + 58.58, 1);
  });

  it('takes no share of the page, and is placed by the width it has', () => {
    const { width } = of({ inner: SHORT });
    expect(of({ inner: SHORT, share: true }).width).toBeCloseTo(width, 3);
    expect(of({ inner: SHORT, at: '<wp:align>right</wp:align>' }).x).toBeCloseTo(468 - width, 3);
    expect(of({ inner: SHORT, at: '<wp:align>center</wp:align>' }).x).toBeCloseTo(
      234 - width / 2,
      3,
    );
  });

  it('breaks a line longer than the column it is anchored in at the column', () => {
    const b = of({ inner: LONGER });
    expect(b.width).toBeCloseTo(468, 3);
    expect(b.lines.length).toBeGreaterThan(1);
    const fitted = of({ inner: LONGER, fit: 'spAutoFit' });
    expect(fitted.height).toBeCloseTo(15 * fitted.lines.length, 3);
  });

  it('is as tall as its text where that stands', () => {
    const b = of({ inner: LONG, vert: 'vert' });
    expect(b.width).toBeCloseTo(200, 3);
    expect(b.height).toBeCloseTo(of({ inner: LONG }).width, 3);
  });

  it('is so in VML, which LibreOffice wraps', () => {
    const none = buildDocxFromBody(vml(LONG, 'mso-wrap-style:none'));
    const b = drawn(none);
    expect(b.lines).toHaveLength(1);
    expect(b.width).toBeCloseTo(b.lines[0]!.width, 3);
    const lo = drawn(none, 'libreoffice');
    expect([lo.width, lo.lines.length]).toEqual([200, 2]);
    expect(drawn(buildDocxFromBody(vml(LONG))).width).toBe(200);
  });

  it('keeps its width in LibreOffice, and its words run on past it', () => {
    const b = of({ inner: LONG }, 'libreoffice');
    expect([b.x, b.width, b.lines.length]).toEqual([50, 200, 1]);
    expect(b.left).toBeCloseTo(50, 3);
    expect(b.right).toBeGreaterThan(300);
    expect(of({ inner: SHORT }, 'libreoffice').width).toBe(200);
    // One that fits its text too is widened to it, and never made narrower.
    expect(of({ inner: LONG, fit: 'spAutoFit' }, 'libreoffice').width).toBeGreaterThan(300);
    expect(of({ inner: SHORT, fit: 'spAutoFit' }, 'libreoffice').width).toBe(200);
  });

  it('goes back to .docx with the width it stated', () => {
    const { bytes } = writeDocx(Ream.parse(buildDocxFromBody(box({ inner: SHORT }))).flow);
    expect(drawn(bytes).width).toBeCloseTo(of({ inner: SHORT }).width, 3);
    expect(drawn(bytes, 'libreoffice').width).toBe(200);
  });
});
