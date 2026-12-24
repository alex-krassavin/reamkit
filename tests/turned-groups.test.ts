// §20.1.7.5 — a group is turned and mirrored as one piece, with everything in
// it; and the words of a box that is turned or mirrored.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { BodyElement, ImageBlock, ShapeBlock } from '@/core/document-model';
import type { ImageItem, ShapeItem } from '@/layout/page-doc';
import type { StyledRenderOptions } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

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

  // MS-ODRAW 2.3.21.10 cdirFont and 2.3.21.8 txflTextFlow.
  const [TEXT_FLOW, FONT_TURN, HALF] = [0x88, 0x89, 2];
  type Ask = {
    readonly props?: ReadonlyArray<readonly [number, number]>;
    readonly flips?: number;
    readonly shapeType?: number;
  };
  const oneBox = ({ props, flips = 0, shapeType = 1 }: Ask, text = 'Nature'): Uint8Array =>
    buildPpt([
      {
        boxes: [
          {
            anchor,
            shapeType,
            fspFlags: flips,
            fillColorHex: '6699FF',
            text,
            ...(props && { props }),
          },
        ],
      },
    ]);
  const FLIPPED = { across: 0x40, down: 0x80 };

  it('turns the words of a box flipped top to bottom by half, and those of 41246-2 back again', () => {
    const deg = (ask: Ask): number => wordOn(oneBox(ask)).deg;
    expect(deg({ flips: FLIPPED.across })).toBe(0);
    expect(deg({ flips: FLIPPED.down })).toBeCloseTo(180, 5);
    // Slide 8: a pyramid of trapezoids flipped top to bottom, their words upright.
    expect(deg({ flips: FLIPPED.down, shapeType: 8, props: [[FONT_TURN, HALF]] })).toBe(0);
  });

  it('turns the words of a box by the quarters its cdirFont counts', () => {
    const deg = (quarters: number, more: Ask['props'] = []): number =>
      wordOn(oneBox({ props: [...more, [FONT_TURN, quarters]] })).deg;
    expect([0, 1, 2, 3].map((q) => Math.round(deg(q)))).toEqual([0, 90, 180, -90]);
    expect(deg(1, [[ROTATION, 30 * 65536]])).toBeCloseTo(120, 5);
  });

  it('runs lines down for the two flows PowerPoint reads as such', () => {
    const deg = (flow: number): number =>
      Math.round(wordOn(oneBox({ props: [[TEXT_FLOW, flow]] })).deg);
    // Microsoft's list of what each version reads (MS-ODRAW, Appendix A).
    expect([0, 1, 2, 3, 4, 5].map(deg)).toEqual([0, 90, 0, 0, 90, 0]);
    expect(
      Math.round(wordOn(oneBox({ props: [[TEXT_FLOW, 1], [FONT_TURN, 1]] })).deg), // prettier-ignore
    ).toBe(180);
  });

  it('tells of East Asian letters that stand upright in lines that run down', () => {
    const told = (ask: Ask, text: string): boolean =>
      Ream.parse(oneBox(ask, text)).losses.some((l) =>
        l.detail.includes('East Asian letters upright'),
      );
    expect(told({ props: [[TEXT_FLOW, 1]] }, '自然')).toBe(true);
    expect(told({ props: [[TEXT_FLOW, 1]] }, 'Nature')).toBe(false);
    expect(told({ props: [[FONT_TURN, 1]] }, '自然')).toBe(false);
  });

  it('sets words on their head in the part of a flipped shape that is wide enough', () => {
    // A triangle flipped top to bottom has it above, a triangle on its foot
    // below, and turned about the middle of the box the first is the second.
    const belowTop = (flips: number): number => {
      const { flow } = Ream.parse(oneBox({ shapeType: 5, flips }));
      const text = drawn(flow.body).flatMap((s) => ('text' in s ? [s.text] : []))[0];
      return (text?.insetTop ?? 0) - (text?.insetBottom ?? 0);
    };
    expect(belowTop(0)).toBeGreaterThan(20);
    expect(belowTop(FLIPPED.down)).toBeCloseTo(belowTop(0), 5);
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

describe('a turned or mirrored group in Word', () => {
  const OFFICE = 'http://schemas.microsoft.com/office/word/2010';
  const member = (box: Box, color: string, attrs = '', fill = ''): string =>
    `<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm${attrs}>${at(box)}</a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    `${fill || `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`}</wps:spPr><wps:bodyPr/></wps:wsp>`;
  const xfrm = (box: Box, attrs: string): string =>
    `<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm${attrs}>${at(box)}${at([0, 0, box[2], box[3]], 'ch')}</a:xfrm></wpg:grpSpPr>`;
  /** A drawing 200 × 100 pt, 100 pt in and down on the page. */
  const placed = (graphic: string): string =>
    '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
    'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    ['H', 'V']
      .map(
        (axis) =>
          `<wp:position${axis} relativeFrom="page"><wp:posOffset>${100 * EMU}</wp:posOffset></wp:position${axis}>`,
      )
      .join('') +
    `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:wrapNone/><wp:docPr id="1" name="D"/>` +
    `<a:graphic xmlns:wpg="${OFFICE}/wordprocessingGroup" xmlns:wps="${OFFICE}/wordprocessingShape">${graphic}` +
    '</a:graphic></wp:anchor></w:drawing></w:r></w:p>';
  const group = (attrs: string, inner: string): string =>
    placed(
      `<a:graphicData uri="${OFFICE}/wordprocessingGroup"><wpg:wgp>${xfrm([0, 0, 200, 100], attrs)}` +
        `${inner}</wpg:wgp></a:graphicData>`,
    );
  const png = {
    images: {
      rId20: {
        contentType: 'image/png',
        bytes: buildTinyPng(4, 2, [255, 0, 0, 255]),
        extension: 'png',
      },
    },
  };
  const itemsOf = (docx: Uint8Array, more: Partial<StyledRenderOptions> = {}) => {
    const { flow } = Ream.parse(docx);
    return layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({
        regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
      }),
      ...flowRenderOptions(flow),
      ...more,
    }).pages[0]!.commands;
  };
  /** Where the corners of a coloured shape are drawn, down from the page's top left. */
  const corners = (docx: Uint8Array, color: string): Array<string> =>
    itemsOf(docx)
      .filter((i): i is ShapeItem => i.type === 'shape' && i.shape.fillColorHex === color)
      .flatMap(({ shape: { paths, transform } }) => {
        const [a, b, c, d, e, f] = transform;
        return paths.flatMap((path) =>
          path.segments.flatMap((s) =>
            'x' in s
              ? [
                  `${String(Math.round(a * s.x + c * s.y + e))},${String(Math.round(b * s.x + d * s.y + f))}`,
                ]
              : [],
          ),
        );
      });
  const box = (x0: number, y0: number, x1: number, y1: number): Array<string> =>
    [`${x0},${y0}`, `${x1},${y0}`, `${x1},${y1}`, `${x0},${y1}`].sort();

  it('takes its members round its centre and turns them', () => {
    // The group's centre is at 200, 150; its member lies 80 left of it and 40 above.
    const docx = buildDocxFromBody(group(turn(90), member([0, 0, 40, 20], 'AA0000')));
    expect(new Set(corners(docx, 'AA0000'))).toEqual(new Set(box(230, 50, 250, 90)));
    const over = buildDocxFromBody(group(FLIP_H, member([0, 0, 40, 20], 'AA0000')));
    expect(new Set(corners(over, 'AA0000'))).toEqual(new Set(box(260, 100, 300, 120)));
  });

  it('goes with the group round it, and is written back as it stood', () => {
    const inner =
      `<wpg:grpSp><wpg:cNvPr id="4" name="G"/>${xfrm([100, 0, 100, 100], turn(90))}` +
      `${member([0, 0, 40, 20], '00AA00')}</wpg:grpSp>`;
    const docx = buildDocxFromBody(group(FLIP_V, inner));
    // Turned: at 80…100 across and 0…40 down of its group; then that is mirrored over.
    const stands = new Set(box(280, 160, 300, 200));
    expect(new Set(corners(docx, '00AA00'))).toEqual(stands);
    const back = writeDocx(readDocx(docx).doc).bytes;
    expect(new Set(corners(back, '00AA00'))).toEqual(stands);
  });

  it('turns a VML group', () => {
    const vml = (style: string): Uint8Array =>
      buildDocxFromBody(
        '<w:p><w:r><w:pict><v:group xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;' +
          'margin-left:100pt;margin-top:100pt;width:200pt;height:100pt;mso-position-horizontal-relative:page;' +
          `mso-position-vertical-relative:page;${style}" coordorigin="0,0" coordsize="2000,1000">` +
          '<v:rect style="position:absolute;left:0;top:0;width:400;height:200" fillcolor="#aa0000" stroked="f"/>' +
          '</v:group></w:pict></w:r></w:p>',
      );
    expect(new Set(corners(vml('rotation:90'), 'AA0000'))).toEqual(new Set(box(230, 50, 250, 90)));
    expect(new Set(corners(vml('flip:x'), 'AA0000'))).toEqual(new Set(box(260, 100, 300, 120)));
    // Mirrored about one axis it is turned the other way (our probe grt15).
    expect(new Set(corners(vml('flip:x;rotation:90'), 'AA0000'))).toEqual(
      new Set(box(150, 50, 170, 90)),
    );
  });

  it('turns a locked canvas', () => {
    const LC = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
    const canvas = placed(
      `<a:graphicData uri="${LC}"><lc:lockedCanvas xmlns:lc="${LC}"><a:nvGrpSpPr><a:cNvPr id="0" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr>` +
        `<a:grpSpPr><a:xfrm${turn(90)}>${at([0, 0, 200, 100])}${at([0, 0, 200, 100], 'ch')}</a:xfrm></a:grpSpPr>` +
        '<a:sp><a:nvSpPr><a:cNvPr id="2" name="s"/><a:cNvSpPr/></a:nvSpPr>' +
        `<a:spPr><a:xfrm>${at([0, 0, 40, 20])}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
        '<a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></a:spPr></a:sp></lc:lockedCanvas></a:graphicData>',
    );
    expect(new Set(corners(buildDocxFromBody(canvas), 'AA0000'))).toEqual(
      new Set(box(230, 50, 250, 90)),
    );
  });

  it('turns the pictures in it, and one that fills a turned shape', () => {
    const picture = (attrs: string): string =>
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="5" name="P"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="rId20"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      `<pic:spPr><a:xfrm${attrs}>${at([0, 0, 40, 20])}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
      '</pic:spPr></pic:pic>';
    const image = (body: string): ImageItem =>
      itemsOf(buildDocxFromBody(body, png)).find((i): i is ImageItem => i.type === 'image')!;
    const lies = { width: 40, height: 20 };
    // Its middle at 120, 110 goes to 240, 70.
    expect(image(group(turn(90), picture('')))).toMatchObject({
      x: 220,
      y: 60,
      ...lies,
      rotationDeg: 90,
    });
    expect(image(group(turn(90), picture(FLIP_H)))).toMatchObject({ rotationDeg: 90, flipH: true });
    // A shape filled with a picture, its fill in the right half of it.
    const fill = (rotWithShape: string): string =>
      `<a:blipFill${rotWithShape}><a:blip r:embed="rId20"/><a:stretch><a:fillRect l="50000"/></a:stretch></a:blipFill>`;
    const filled = (rotWithShape: string): ImageItem =>
      image(group('', member([0, 0, 40, 20], '', turn(180), fill(rotWithShape))));
    const half = { width: 20, height: 20, y: 100 };
    expect(filled(' rotWithShape="1"')).toMatchObject({ ...half, x: 100, rotationDeg: 180 });
    expect(filled('')).toMatchObject({ ...half, x: 100, rotationDeg: 180 });
    const level = filled(' rotWithShape="0"');
    expect([level.x, level.y, level.width, level.height].map(Math.round)).toEqual([
      120, 100, 20, 20,
    ]);
    expect(level.rotationDeg).toBeUndefined();
    // Held to the page it lies over the upright box round the shape (our probe
    // grf15): 20 × 40 round the shape's centre, 120, 110, and its right half.
    const onSide = image(
      group('', member([0, 0, 40, 20], '', turn(90), fill(' rotWithShape="0"'))),
    );
    expect([onSide.x, onSide.y, onSide.width, onSide.height].map(Math.round)).toEqual([
      120, 90, 10, 40,
    ]);
    expect(onSide.rotationDeg).toBeUndefined();
    expect(filled(' rotWithShape="false"').rotationDeg).toBeUndefined();
    // LibreOffice lays the picture level whatever the fill says.
    const [turned] = itemsOf(
      buildDocxFromBody(group('', member([0, 0, 40, 20], '', turn(180), fill(''))), png),
      { layoutProfile: 'libreoffice' },
    ).filter((i): i is ImageItem => i.type === 'image');
    expect([turned!.x, turned!.rotationDeg]).toEqual([120, undefined]);
  });

  it('sets a tiled picture’s first copy where the fill says, and turns the copies with the shape', () => {
    // 40 × 20 pixels at 96 to the inch: 30 × 15 pt, in a shape of 100 × 50.
    const tile = {
      images: {
        rId20: {
          contentType: 'image/png',
          bytes: buildTinyPng(40, 20, [255, 0, 0, 255], 96),
          extension: 'png',
        },
      },
    };
    const tiled = (attrs: string, turned = ''): Uint8Array =>
      buildDocxFromBody(
        group(
          '',
          member(
            [0, 0, 100, 50],
            '',
            turned,
            `<a:blipFill><a:blip r:embed="rId20"/><a:tile${attrs}/></a:blipFill>`,
          ),
        ),
        tile,
      );
    const copies = (docx: Uint8Array): Array<ImageItem> =>
      itemsOf(docx).filter((i): i is ImageItem => i.type === 'image');
    /** Where the first copy that stands whole in the shape is, from its corner. */
    const whole = (docx: Uint8Array): Array<number> => {
      const least = (v: ReadonlyArray<number>): number =>
        Math.min(...v.map((n) => Math.round((n - 100) * 10) / 10).filter((n) => n >= 0));
      const all = copies(docx);
      return [least(all.map((i) => i.x)), least(all.map((i) => i.y))];
    };
    for (const [attrs, at0] of [
      ['', [0, 0]],
      [' algn="tl"', [0, 0]],
      // Word for Mac (our probes grh15 and grk15), and LibreOffice.
      [' algn="ctr"', [5, 2.5]],
      [' algn="br"', [10, 5]],
      [' algn="t"', [5, 0]],
      [' algn="l"', [0, 2.5]],
      [` tx="${10 * EMU}" ty="${-5 * EMU}"`, [10, 10]],
    ] as const) {
      const docx = tiled(attrs);
      expect(whole(docx), attrs).toEqual(at0);
      const { doc } = readDocx(docx);
      expect(whole(writeDocx(doc).bytes), `${attrs}, written`).toEqual(at0);
    }
    // Every second copy counted from the anchored one is mirrored in Word (our probe grk15).
    const mirrored = (docx: Uint8Array): Array<string> =>
      copies(docx).map(
        (i) =>
          `${Math.round(i.x - 100)},${Math.round(i.y - 100)}` +
          (i.flipH ? ' across' : '') +
          (i.flipV ? ' down' : ''),
      );
    const across = tiled(' flip="x"');
    expect(mirrored(across).slice(0, 4)).toEqual(['0,0', '30,0 across', '60,0', '90,0 across']);
    expect(mirrored(writeDocx(readDocx(across).doc).bytes)).toEqual(mirrored(across));
    const both = mirrored(tiled(' flip="xy" algn="ctr"'));
    expect(both).toContain('35,18');
    expect(both).toContain('5,18 across');
    expect(both).toContain('35,3 down');
    expect(both).toContain('5,3 across down');
    expect(mirrored(tiled(' flip="none"')).join()).not.toMatch(/across|down/u);
    // In a mirrored shape the copies change over, and lie from its other side.
    expect(mirrored(tiled(' flip="x"', ' flipH="1"')).slice(0, 2)).toEqual(['70,0 across', '40,0']);
    const upsideDown = copies(tiled('', turn(180)));
    expect(upsideDown.every((i) => i.rotationDeg === 180)).toBe(true);
    expect(upsideDown.map((i) => `${Math.round(i.x)},${Math.round(i.y)}`)).toContain('170,135');
  });

  it('presses a member on its side along the way it lies', () => {
    // Drawn half as high as its space: 40 × 20 on its side stands 20 wide and 40
    // high there, and 20 × 20 on the page (our probe grt15, case 16).
    const pressed = group(
      '',
      member([0, 0, 40, 20], 'AA0000', turn(90)) + member([100, 0, 40, 20], '00AA00', turn(30)),
    ).replace(at([0, 0, 200, 100], 'ch'), at([0, 0, 200, 200], 'ch'));
    const docx = buildDocxFromBody(pressed);
    expect(new Set(corners(docx, 'AA0000'))).toEqual(new Set(box(110, 95, 130, 115)));
    // One turned nearer to none keeps its width: 40 × 10, about 220, 105.
    const [cos, sin] = [Math.cos(Math.PI / 6), 0.5];
    const far = (x: number, y: number): string =>
      `${String(Math.round(220 + x * cos - y * sin))},${String(Math.round(105 + x * sin + y * cos))}`;
    expect(new Set(corners(docx, '00AA00'))).toEqual(
      new Set([far(-20, -5), far(20, -5), far(20, 5), far(-20, 5)]),
    );
  });
});
