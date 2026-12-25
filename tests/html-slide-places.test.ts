// What stands on a slide with a ground of its own stands as far from its left in HTML as on the
// slide. Everything stood at the left edge, over the band that a ground has there.

import { describe, expect, it } from 'vitest';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import type { BodyElement, ShapeBlock } from '@/core/document-model/types';
import { Ream } from '@/core/converter/ream';
import { leftShare } from '@/html/slide-ground';

const EMU = 12_700;
const SLIDE_PT = 960;

/** A box of 240 by 60 pt so far from the left, turned by so much. */
const box = (words: string, leftPt: number, turn = 0): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
  `<a:xfrm rot="${String(turn * 60_000)}"><a:off x="${String(leftPt * EMU)}" y="0"/>` +
  `<a:ext cx="${String(240 * EMU)}" cy="${String(60 * EMU)}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></p:txBody></p:sp>`;

/** A slide with these boxes, on a ground of this colour. */
const bytesOn = (ground: string, ...boxes: ReadonlyArray<string>): Uint8Array =>
  buildPptx([boxes.join('')], {
    slideBg: [
      `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${ground}"/></a:solidFill></p:bgPr></p:bg>`,
    ],
  });
const bytesOf = (...boxes: ReadonlyArray<string>): Uint8Array => bytesOn('102030', ...boxes);
const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));
const shapesOf = (bytes: Uint8Array): ReadonlyArray<BodyElement> =>
  Ream.parse(bytes).flow.body.filter((el) => el.kind === 'shape' && !el.shape.isSlideGround);
const share = (leftPt: number, turn = 0): number =>
  leftShare(shapesOf(bytesOf(box('a', leftPt, turn)))[0]!, SLIDE_PT) * SLIDE_PT;

describe('how far from the left a block of a slide stands in HTML', () => {
  it('is its share of the width of the slide', async () => {
    const html = await htmlOf(bytesOf(box('left', 0), box('middle', 240)));
    expect(html.match(/<div style="margin-left:[^"]*%">/gu)).toEqual([
      '<div style="margin-left:25%">',
    ]);
    expect(html.indexOf('margin-left:25%')).toBeGreaterThan(html.indexOf('left</span>'));
    expect(html.indexOf('margin-left:25%')).toBeLessThan(html.indexOf('middle</span>'));
  });

  it('is none on a white slide, whether it says so or not', async () => {
    for (const bytes of [bytesOn('FFFFFF', box('a', 240)), buildPptx([box('a', 240)])]) {
      const html = await htmlOf(bytes);
      expect(html).toContain('<section class="slide"');
      expect(html).not.toContain('<div style="margin-left');
    }
  });

  it('leaves a block room on the right, and none begins left of the slide', () => {
    expect(share(240)).toBeCloseTo(240);
    expect(share(900)).toBeCloseTo(SLIDE_PT - 240);
    expect(share(-100)).toBe(0);
  });

  it('is counted from where a turned one is seen to begin', () => {
    // 240 by 60 stood on its end is 60 wide, about the same middle.
    expect(share(300, 90)).toBeCloseTo(300 + 120 - 30);
  });

  it('is that of a table and of a chart too', () => {
    const [shape] = shapesOf(bytesOf(box('a', 480)));
    const { float } = (shape as { readonly shape: ShapeBlock }).shape;
    const grid = [100, 140] as unknown as never;
    const table = { properties: { float }, grid, rows: [] } as unknown as never;
    expect(leftShare({ kind: 'table', table }, SLIDE_PT)).toBeCloseTo(0.5);
    const chart = { float, width: 480, height: 100 } as unknown as never;
    expect(leftShare({ kind: 'chart', chart }, SLIDE_PT)).toBeCloseTo(0.5);
  });

  it('is told of a .ppt slide as well', async () => {
    const html = await htmlOf(
      buildPpt([
        {
          boxes: [
            { shapeType: 1, background: true, fillColorHex: '102030' },
            { anchor: { x: 180, y: 80, w: 200, h: 60 }, text: 'Fin' },
          ],
        },
      ]),
    );
    expect(html).toMatch(/<div style="margin-left:25%">[^]*Fin/u);
  });

  it('is not that of a drawing in a document', async () => {
    const word = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const drawing = 'http://schemas.openxmlformats.org/drawingml/2006';
    const anchor =
      `<w:p><w:r><w:drawing><wp:anchor xmlns:wp="${drawing}/wordprocessingDrawing" behindDoc="0">` +
      `<wp:positionH relativeFrom="page"><wp:posOffset>${String(240 * EMU)}</wp:posOffset></wp:positionH>` +
      '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      '<wp:extent cx="914400" cy="914400"/><wp:wrapNone/><wp:docPr id="1" name="a"/>' +
      `<a:graphic xmlns:a="${drawing}/main"><a:graphicData uri="${word}">` +
      `<wps:wsp xmlns:wps="${word}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/>` +
      '<a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="112233"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';
    const html = await htmlOf(buildDocxFromBody(anchor));
    expect(html).toContain('<svg');
    expect(html).not.toContain('<div style="margin-left');
  });
});
