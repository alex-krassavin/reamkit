// §20.1.7.5 — a group is turned and mirrored as one piece, with everything in
// it; and the words of a box that is turned or mirrored.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { BodyElement, ImageBlock, ShapeBlock } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const EMU = 12700;
type Box = readonly [x: number, y: number, w: number, h: number];
const at = ([x, y, w, h]: Box, ns = ''): string =>
  ns === 'ch'
    ? `<a:chOff x="${x * EMU}" y="${y * EMU}"/><a:chExt cx="${w * EMU}" cy="${h * EMU}"/>`
    : `<a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/>`;
const turn = (deg: number): string => ` rot="${deg * 60000}"`;
const [FLIP_H, FLIP_V] = [' flipH="1"', ' flipV="1"'];

type Drawn = ShapeBlock | ImageBlock;
const drawn = (body: ReadonlyArray<BodyElement>): ReadonlyArray<Drawn> =>
  body
    .flatMap((el) => (el.kind === 'table' ? (el.table.overlay?.drawings ?? []) : [el]))
    .flatMap((el): Array<Drawn> => {
      if (el.kind === 'shape') return [el.shape];
      return el.kind === 'image' ? [el.image] : [];
    });
/** Where a shape or a picture stands, to a hundredth of a point. */
const place = (s: Drawn | undefined): Array<number> =>
  [s?.float?.posH?.offsetPt, s?.float?.posV?.offsetPt, s?.width, s?.height].map(
    (v) => Math.round((v ?? Number.NaN) * 100) / 100,
  );

const sp = (box: Box, attrs = '', more = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr><a:xfrm${attrs}>${at(box)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  `<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></p:spPr>${more}</p:sp>`;
const words = (bodyPr = '<a:bodyPr/>'): string =>
  `<p:txBody>${bodyPr}<a:p><a:r><a:rPr sz="1200"/><a:t>Nature</a:t></a:r></a:p></p:txBody>`;
const grp = (box: Box, attrs: string, inner: string, space: Box = box): string =>
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  `<p:grpSpPr><a:xfrm${attrs}>${at(box)}${at(space, 'ch')}</a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;
const onSlide = (xml: string): ReadonlyArray<Drawn> =>
  drawn(Ream.parse(buildPptx([xml])).flow.body);

/** The turn a slide's word is drawn at, clockwise, and where its line starts. */
function wordOn(source: Uint8Array): { readonly deg: number; readonly x: number } {
  const { flow } = Ream.parse(source);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    }),
    ...flowRenderOptions(flow),
  });
  for (const c of laid.pages[0]!.commands) {
    if (c.type !== 'line' || !c.line.tokens.some((t) => 'text' in t && t.text === 'Nature'))
      continue;
    return { deg: c.rotationDeg ? -c.rotationDeg : 0, x: c.originX };
  }
  throw new Error('no words were drawn');
}

describe('a turned or mirrored group on a slide', () => {
  it('takes its member round its centre and turns it', () => {
    // The member's centre, 50 left of the group's, comes to stand 50 above it.
    const [shape] = onSlide(grp([100, 100, 200, 100], turn(90), sp([130, 140, 40, 20])));
    expect(place(shape)).toEqual([180, 90, 40, 20]);
    expect((shape as ShapeBlock).transform).toEqual({ rotation60k: 90 * 60000 });
  });

  it('mirrors its member, and turns the member’s own turn round', () => {
    const [shape] = onSlide(grp([100, 100, 200, 100], FLIP_H, sp([130, 110, 40, 20], turn(30))));
    expect(place(shape)).toEqual([230, 110, 40, 20]);
    expect((shape as ShapeBlock).transform).toEqual({ rotation60k: 330 * 60000, flipH: true });
    // Mirrored both ways, the turn runs as it did.
    const [both] = onSlide(
      grp([100, 100, 200, 100], FLIP_H + FLIP_V, sp([130, 110, 40, 20], turn(30))),
    );
    expect(place(both)).toEqual([230, 170, 40, 20]);
    expect((both as ShapeBlock).transform).toEqual({
      rotation60k: 30 * 60000,
      flipH: true,
      flipV: true,
    });
  });

  it('goes with the group round it', () => {
    const inner = grp([120, 120, 80, 40], turn(90), sp([120, 130, 20, 20]));
    const [shape] = onSlide(grp([100, 100, 200, 100], FLIP_V, inner));
    // In the inner group 30 above its centre (160, 140); mirrored, 30 below 160.
    expect(place(shape)).toEqual([150, 180, 20, 20]);
    expect((shape as ShapeBlock).transform).toEqual({ rotation60k: 270 * 60000, flipV: true });
  });

  it('scales a member that lies on its side by the side it lies on', () => {
    // Excel for Mac, probe grp3 case 12: the group's space is pressed to half
    // its height, and an arrow turned a quarter is half as long.
    const [shape] = onSlide(
      grp([0, 0, 200, 100], '', sp([40, 90, 80, 20], turn(90)), [0, 0, 200, 200]),
    );
    expect(place(shape)).toEqual([60, 40, 40, 20]);
  });

  it('turns a picture as it does a shape', () => {
    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="rId50"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      `<p:spPr><a:xfrm>${at([130, 140, 40, 20])}</a:xfrm></p:spPr></p:pic>`;
    const media = { 'ppt/media/a.png': buildTinyPng(2, 2, [255, 0, 0, 255]) };
    const slideRels = [
      '<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/a.png"/>',
    ];
    const source = buildPptx([grp([100, 100, 200, 100], turn(90), pic)], { media, slideRels });
    const [image] = drawn(Ream.parse(source).flow.body);
    expect(place(image)).toEqual([180, 90, 40, 20]);
    expect((image as ImageBlock).rotation60k).toBe(90 * 60000);
  });

  it('keeps what a group of no height holds where it states it', () => {
    // tdf136830.pptx's ellipse "ABC" stands in a group that is 0 high.
    const [shape] = onSlide(grp([100, 100, 200, 0], '', sp([20, 5, 40, 20]), [0, 0, 400, 0]));
    expect(place(shape)).toEqual([110, 105, 20, 20]);
  });
});

describe('the words of a box on a slide', () => {
  const deg = (attrs: string, bodyPr?: string): number =>
    wordOn(buildPptx([sp([100, 100, 200, 100], attrs, words(bodyPr))])).deg;

  it('turn half a turn more where the box is flipped top to bottom', () => {
    expect(deg('')).toBe(0);
    expect(deg(FLIP_V)).toBeCloseTo(180, 5);
    expect(deg(FLIP_V + turn(30))).toBeCloseTo(210, 5);
    expect(deg(FLIP_V + turn(180))).toBe(0);
    expect(deg(FLIP_V + turn(270))).toBeCloseTo(90, 5);
    expect(deg(FLIP_H + turn(30))).toBeCloseTo(30, 5);
    const inGroup = (group: string, own: string): number =>
      wordOn(buildPptx([grp([50, 50, 300, 200], group, sp([100, 100, 200, 100], own, words()))]))
        .deg;
    expect(inGroup(FLIP_V, '')).toBeCloseTo(180, 5);
    expect(inGroup(FLIP_V, FLIP_V)).toBe(0);
    expect(inGroup(FLIP_V, turn(30))).toBeCloseTo(150, 5);
  });

  it('turn by the turn of their own that the box gives them', () => {
    // §21.1.2.1.1 `rot`: tdf165261.pptx turns its words back in a turned box.
    expect(deg('', '<a:bodyPr rot="5400000"/>')).toBeCloseTo(90, 5);
    expect(deg(turn(180), '<a:bodyPr rot="10800000"/>')).toBe(0);
    expect(deg(turn(30), '<a:bodyPr rot="-1800000"/>')).toBe(0);
    expect(deg(FLIP_V + turn(300), '<a:bodyPr rot="18000000"/>')).toBeCloseTo(60, 5);
  });

  it('stand in the middle as one block where the box says so', () => {
    const x = (bodyPr: string): number =>
      wordOn(buildPptx([sp([100, 100, 200, 100], '', words(bodyPr))])).x;
    expect(x('<a:bodyPr anchorCtr="1"/>') - x('<a:bodyPr/>')).toBeGreaterThan(50);
  });
});

describe('a turned group in a .ppt', () => {
  const ROTATION = 0x0004;
  const box = [0, 0, 200, 100] as const;
  const anchor = { x: 100, y: 100, w: 200, h: 100 };
  const member = { shapeType: 1, fillColorHex: '6699FF', childAnchor: [30, 40, 70, 60] as const };
  const onSlide97 = (groups: Parameters<typeof buildPpt>[0][number]): ReturnType<typeof drawn> =>
    drawn(Ream.parse(buildPpt([groups])).flow.body);

  it('takes its member round its centre and turns it', () => {
    const [shape] = onSlide97({
      groups: [{ anchor, box, boxes: [member], props: [[ROTATION, 30 * 65536]] }],
    });
    const [x, y, w, h] = place(shape) as [number, number, number, number];
    const cos = Math.cos(Math.PI / 6);
    expect([x + w / 2, y + h / 2, w, h].map((v) => Math.round(v * 10) / 10)).toEqual([
      Math.round((200 - 50 * cos) * 10) / 10,
      125,
      40,
      20,
    ]);
    expect((shape as ShapeBlock).transform).toEqual({ rotation60k: 30 * 60000 });
  });

  it('turns a picture', () => {
    const [image] = drawn(
      Ream.parse(
        buildPpt(
          [
            {
              boxes: [
                {
                  anchor: { x: 100, y: 100, w: 100, h: 20 },
                  shapeType: 75,
                  imageRef: 1,
                  props: [[ROTATION, 90 * 65536]],
                },
              ],
            },
          ],
          { images: [buildTinyPng(2, 2, [255, 0, 0, 255])] },
        ),
      ).flow.body,
    );
    expect(place(image)).toEqual([140, 60, 20, 100]);
    expect((image as ImageBlock).rotation60k).toBe(90 * 60000);
  });

  it('leaves the words of a flipped box level', () => {
    // 41246-2.ppt slide 8: a pyramid of trapezoids flipped top to bottom.
    const source = buildPpt([
      { boxes: [{ anchor, shapeType: 8, fspFlags: 0x80, fillColorHex: '6699FF', text: 'Nature' }] },
    ]);
    expect(wordOn(source).deg).toBe(0);
  });
});

describe('a turned group on a sheet', () => {
  const rect = (b: Box, attrs = '', more = ''): string =>
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
    `<xdr:spPr><a:xfrm${attrs}>${at(b)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></xdr:spPr>${more}</xdr:sp>`;
  const group = (b: Box, attrs: string, inner: string, space: Box): string =>
    '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>' +
    `<xdr:grpSpPr><a:xfrm${attrs}>${at(b)}${at(space, 'ch')}</a:xfrm></xdr:grpSpPr>${inner}</xdr:grpSp>`;
  const book = ([x, y, w, h]: Box, what: string): Uint8Array =>
    buildXlsx({
      rows: [['x']],
      sheetShape: {
        rawAnchorXml:
          `<xdr:absoluteAnchor><xdr:pos x="${x * EMU}" y="${y * EMU}"/><xdr:ext cx="${w * EMU}" cy="${h * EMU}"/>` +
          `${what}<xdr:clientData/></xdr:absoluteAnchor>`,
      },
    });
  const onSheet = (anchor: Box, what: string): ReadonlyArray<Drawn> =>
    drawn(Ream.parse(book(anchor, what)).flow.body);
  const relative = (s: ReadonlyArray<Drawn>): Array<number> => {
    // The second shape lies on the anchor's own corner.
    const [x = 0, y = 0, w = 0, h = 0] = place(s[0]);
    const [x0 = 0, y0 = 0] = place(s[1]);
    return [x - x0, y - y0, w, h].map((v) => Math.round(v * 10) / 10);
  };
  const corner = (b: Box): string => rect(b);

  it('is anchored on its side when turned a quarter, and takes its member round', () => {
    // Excel for Mac, probe grp3 cases 1 and 2.
    const what = group(
      [0, 0, 200, 100],
      turn(90),
      rect([30, 40, 40, 20]) + corner([0, 90, 10, 10]),
      [0, 0, 200, 100],
    );
    const shapes = onSheet([100, 50, 100, 200], what);
    // The group's foot on the left is the anchor's top on the left.
    expect(relative(shapes)).toEqual([30, 40, 40, 20]);
    expect((shapes[0] as ShapeBlock).transform).toEqual({ rotation60k: 90 * 60000 });
  });

  it('leaves the frame of a member turned a quarter as the member states it', () => {
    const what = group(
      [0, 0, 200, 100],
      '',
      rect([30, 40, 40, 20], turn(90)) + corner([0, 0, 10, 10]),
      [0, 0, 200, 100],
    );
    expect(relative(onSheet([100, 50, 200, 100], what))).toEqual([30, 40, 40, 20]);
  });

  it('turns the words of a box flipped top to bottom', () => {
    const text =
      '<xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1200"/><a:t>Nature</a:t></a:r></a:p></xdr:txBody>';
    const deg = (attrs: string): number =>
      wordOn(book([100, 50, 200, 100], rect([0, 0, 200, 100], attrs, text))).deg;
    expect(deg(FLIP_V)).toBeCloseTo(180, 5);
    expect(deg(FLIP_V + turn(30))).toBeCloseTo(210, 5);
    expect(deg(FLIP_V + turn(180))).toBe(0);
    expect(deg(FLIP_H)).toBe(0);
  });
});
