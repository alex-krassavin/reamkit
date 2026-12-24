// §20.1.9.22 — a shape's words are set in its preset's own text rectangle, on a
// slide and a sheet as in a Word document. The places are PowerPoint for Mac's
// own, read line by line from our probe i10b, 10 pt text in boxes 150 pt wide.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { presetTextRect } from '@/core/drawingml/preset-geometry';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const EMU = 12700;
type Box = readonly [x: number, y: number, w: number, h: number];
const xfrm = ([x, y, w, h]: Box, attrs = ''): string =>
  `<a:xfrm${attrs}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;
const geom = (preset: string): string => `<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>`;
const TEXT = 'The quick brown fox jumps over the lazy dog and runs back again';
const paragraph = `<a:p><a:r><a:rPr sz="1000"/><a:t>${TEXT}</a:t></a:r></a:p>`;
const slideShape = (preset: string, box: Box, attrs = '', bodyPr = '<a:bodyPr/>'): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr>${xfrm(box, attrs)}${geom(preset)}</p:spPr>` +
  `<p:txBody>${bodyPr}${paragraph}</p:txBody></p:sp>`;
const slide = (...shape: Parameters<typeof slideShape>): Uint8Array =>
  buildPptx([slideShape(...shape)]);

interface Placed {
  readonly x: number;
  readonly y: number;
  readonly deg: number;
  readonly width: number;
}
/** Where each line of the first page's words starts, and how far it is turned. */
const linesOf = (source: Uint8Array): Array<Placed> => linesIn(Ream.parse(source).flow);
function linesIn(flow: FlowDoc): Array<Placed> {
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    }),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands.flatMap((c) =>
    c.type === 'line' &&
    c.line.tokens.some((t) => 'text' in t && t.text !== '' && TEXT.includes(t.text))
      ? [
          {
            x: c.originX,
            y: c.baselineY,
            deg: Math.abs(c.rotationDeg ?? 0),
            width: c.line.contentWidthPt,
          },
        ]
      : [],
  );
}

describe('the text area of a shape on a slide', () => {
  it.each([
    ['rect', 367.2],
    ['roundRect', 370.72],
    ['rtTriangle', 379.7],
    ['rightArrow', 367.2],
    ['hexagon', 386.37],
    ['chevron', 407.2],
    ['homePlate', 367.2],
  ])('starts the lines of a %s where PowerPoint does', (preset, left) => {
    // PowerPoint stood the rounded box in one 72 pt tall, and the rest in 80.
    const height = preset === 'roundRect' ? 72 : 80;
    const lines = linesOf(slide(preset, [360, 98, 150, height]));
    expect(lines.length).toBeGreaterThan(1);
    for (const line of lines) expect(line.x).toBeCloseTo(left, 1);
  });

  it('is mirrored with a shape flipped side to side', () => {
    const lines = linesOf(slide('rtTriangle', [530, 10, 150, 80], ' flipH="1"'));
    for (const line of lines) expect(line.x).toBeCloseTo(599.7, 1);
  });

  it('is where the outline of one flipped top to bottom has it, its words upside down', () => {
    // Turned half round, a line starts at its right: 58.30 + 42.00, 55.55 + 44.75…
    const lines = linesOf(slide('rtTriangle', [20, 98, 150, 80], ' flipV="1"'));
    expect(lines.map((l) => l.deg)).toEqual(lines.map(() => 180));
    for (const line of lines) expect(line.x).toBeCloseTo(100.3, 1);
    // The first line is the lowest, at 115.73 to 127.73 in PowerPoint.
    expect(lines[0]!.y).toBeGreaterThan(115.7);
    expect(lines[0]!.y).toBeLessThan(121.7);
  });

  it('turns the words of their own turn about its middle', () => {
    // The triangle's area is 12.5 to 87.5 across and 46.67 to 73.33 down from the
    // box's corner; the middle of the first line comes to stand the other side of it.
    const box: Box = [100, 100, 150, 80];
    const level = linesOf(slide('rtTriangle', box))[0]!;
    const turned = linesOf(slide('rtTriangle', box, '', '<a:bodyPr rot="10800000"/>'))[0]!;
    const { left, top, right, bottom } = presetTextRect('rtTriangle', 150, 80, new Map())!;
    expect(turned.deg).toBe(180);
    expect(turned.x + level.x).toBeCloseTo(2 * 100 + left + 150 - right, 3);
    expect(turned.y + level.y).toBeCloseTo(2 * 100 + top + 80 - bottom, 3);
  });
});

describe('a line wider than the text area of its shape', () => {
  // PowerPoint's thumbnail of tdf113198.pptx has its label run out of an ellipse
  // as far on the left as on the right; Excel for Mac's print of our probe grp4
  // sets a sheet's so, and one aligned right with its end at the area's.
  const wide = (
    algn: string,
    preset: string,
    wrap: string,
    sidePt = 40,
  ): { x: number; width: number } => {
    const { flow } = Ream.parse(
      buildPptx([
        slideShape(preset, [100, 100, sidePt, sidePt], '', `<a:bodyPr wrap="${wrap}"/>`).replace(
          '<a:p>',
          `<a:p><a:pPr algn="${algn}"/>`,
        ),
      ]),
    );
    const [line] = linesIn(flow);
    return { x: line!.x, width: line!.width };
  };

  it('runs out on both sides when centred', () => {
    for (const preset of ['rect', 'ellipse']) {
      const { x, width } = wide('ctr', preset, 'none');
      expect(width).toBeGreaterThan(200);
      expect(x + width / 2).toBeCloseTo(120, 3);
    }
  });

  it('ends at the area’s right when aligned right, and starts at its left otherwise', () => {
    const right = wide('r', 'ellipse', 'none');
    const inside = 20 - 20 * Math.SQRT1_2 + 7.2;
    expect(right.x + right.width).toBeCloseTo(140 - inside, 3);
    expect(wide('l', 'ellipse', 'none').x).toBeCloseTo(100 + inside, 3);
  });

  it('does so in a box that wraps, where a letter has no room', () => {
    // 40 pt less the insets and the corners of an ellipse leaves 13.9 pt, and the
    // word is cut to it; 24 pt leaves 2.6, narrower than any letter.
    const cut = wide('ctr', 'ellipse', 'square');
    expect(cut.width).toBeLessThanOrEqual(13.9);
    expect(cut.x + cut.width / 2).toBeCloseTo(120, 3);
    const letter = wide('ctr', 'ellipse', 'square', 24);
    expect(letter.width).toBeGreaterThan(2.6);
    expect(letter.x + letter.width / 2).toBeCloseTo(112, 3);
  });
});

describe('the text area of a home plate and a chevron', () => {
  const sides = (preset: string, w: number, h: number, adj?: number): Array<number> => {
    const r = presetTextRect(preset, w, h, new Map(adj === undefined ? [] : [['adj', adj]]))!;
    return [r.left, r.top, r.right, r.bottom];
  };

  it('ends half way along the plate’s point', () => {
    expect(sides('homePlate', 150, 80)).toEqual([0, 0, 20, 0]);
    expect(sides('homePlate', 150, 80, 25000)).toEqual([0, 0, 10, 0]);
  });

  it('lies between the chevron’s notch and its point', () => {
    expect(sides('chevron', 150, 80)).toEqual([40, 0, 40, 0]);
    expect(sides('chevron', 150, 80, 25000)).toEqual([20, 0, 20, 0]);
  });

  it('is the whole width of a chevron that is all point', () => {
    expect(sides('chevron', 80, 80, 100000)).toEqual([0, 0, 0, 0]);
  });
});

describe('the text area of a shape on a sheet', () => {
  const sheet = (preset: string, attrs = ''): Uint8Array =>
    buildXlsx({
      rows: [['sheet']],
      sheetShape: {
        rawAnchorXml:
          `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="${150 * EMU}" cy="${80 * EMU}"/>` +
          '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
          `<xdr:spPr>${xfrm([0, 0, 150, 80], attrs)}${geom(preset)}</xdr:spPr>` +
          `<xdr:txBody><a:bodyPr/>${paragraph}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`,
      },
    });
  const start = (preset: string, attrs?: string): number => linesOf(sheet(preset, attrs))[0]!.x;

  it('is the preset’s, as Excel for Mac has it', () => {
    // Probe grp3: an arrow's words end half way along its head, a plate's likewise.
    expect(start('chevron') - start('rect')).toBeCloseTo(40, 3);
    expect(start('rtTriangle', ' flipH="1"') - start('rect')).toBeCloseTo(62.5, 3);
  });
});

describe('the text area of a shape in a .ppt', () => {
  it('is that of the preset that draws its type, the insets counted from it', () => {
    const textOf = (shapeType: number, fspFlags = 0) => {
      const { flow } = Ream.parse(
        buildPpt([
          {
            boxes: [
              {
                anchor: { x: 100, y: 100, w: 150, h: 80 },
                shapeType,
                fspFlags,
                fillColorHex: 'FFFF00',
                text: 'Words',
              },
            ],
          },
        ]),
      );
      const shapes = flow.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));
      return shapes.find((s) => s.text)!.text!;
    };
    const across = 75 - 75 * Math.SQRT1_2;
    const down = 40 - 40 * Math.SQRT1_2;
    const ellipse = textOf(3);
    expect(ellipse.insetLeft).toBeCloseTo(7.2 + across, 3);
    expect(ellipse.insetTop).toBeCloseTo(3.6 + down, 3);
    expect(ellipse.insetRight).toBeCloseTo(7.2 + across, 3);
    expect(ellipse.insetBottom).toBeCloseTo(3.6 + down, 3);
    // A right triangle's, mirrored with it (fFlipH, fFlipV). Its words are turned over with
    // it about the middle of its box, and so is what is on either side of them.
    const flipped = textOf(6, 0xc0);
    expect(flipped.rotation60k).toBe(180 * 60000);
    expect(flipped.insetRight).toBeCloseTo(7.2 + 62.5, 3);
    expect(flipped.insetBottom).toBeCloseTo(3.6 + 80 / 12, 3);
    const mirrored = textOf(6, 0x40);
    expect(mirrored.rotation60k).toBeUndefined();
    expect(mirrored.insetLeft).toBeCloseTo(7.2 + 62.5, 3);
    // A plain box keeps the insets it has.
    expect(textOf(1).insetLeft).toBeUndefined();
  });
});
