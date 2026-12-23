// The lines, arrows and outlines of a binary deck: what a shape states of them, what
// the format says where it states nothing, and the order a slide paints its drawing in.

import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import type { PptBoxInput, PptGroupInput } from './fixtures/build-ppt';
import type { ShapeBlock } from '@/core/document-model';

import { encodePng } from '@/core/png-encode';
import { readPpt } from '@/pptx/ppt/ppt-reader';

const LINE = 20;
const RECTANGLE = 1;
const LEFT_BRACE = 87;
const LINE_COLOR = 0x01c0;
const LINE_WIDTH = 0x01cb;
const LINE_DASHING = 0x01ce;
const LINE_CAP = 0x01d7;
const FILL_OPACITY = 0x0182;
const MASTER_SHAPE = 0x0301;

const at = { x: 40, y: 60, w: 100, h: 50 };

function body(box: Partial<PptBoxInput>) {
  return readPpt(buildPpt([{ boxes: [{ anchor: at, ...box }] }])).doc.body;
}

function shapeOf(box: Partial<PptBoxInput>): ShapeBlock | undefined {
  return body(box).find((el) => el.kind === 'shape')?.shape;
}

describe('the lines of a .ppt', () => {
  it('draws a line that states nothing black and three quarters of a point wide', () => {
    const line = shapeOf({ shapeType: LINE })?.line;
    expect(line?.colorHex).toBe('000000');
    expect(line?.width).toBeCloseTo(0.75, 6);
  });

  it('reads the width, the dashes and the cap a shape states', () => {
    const line = shapeOf({
      shapeType: LINE,
      props: [
        [LINE_COLOR, 0x0000ff],
        [LINE_WIDTH, 38100],
        [LINE_DASHING, 6],
        [LINE_CAP, 0],
      ],
    })?.line;
    expect(line).toMatchObject({ colorHex: 'FF0000', width: 3, dash: 'dash', cap: 'round' });
  });

  it('puts an arrowhead at the end that has one, in the size it states', () => {
    const line = shapeOf({
      shapeType: LINE,
      props: [
        [0x01d1, 2],
        [0x01d4, 2],
        [0x01d5, 0],
      ],
    })?.line;
    expect(line?.headEnd).toBeUndefined();
    expect(line?.tailEnd).toEqual({ type: 'stealth', width: 'lg', length: 'sm' });
  });

  it('keeps an upright and a level line, which have no area', () => {
    const upright = shapeOf({ shapeType: LINE, anchor: { x: 40, y: 60, w: 0, h: 50 } });
    expect([upright?.width, upright?.height]).toEqual([0, 50]);
    const level = shapeOf({ shapeType: LINE, anchor: { x: 40, y: 60, w: 100, h: 0 } });
    expect([level?.width, level?.height]).toEqual([100, 0]);
  });

  it('keeps the lines of a group that has no width', () => {
    const group: PptGroupInput = {
      anchor: { x: 100, y: 50, w: 0, h: 80 },
      box: [10, 0, 10, 160],
      boxes: [
        { anchor: at, childAnchor: [10, 0, 10, 40], shapeType: LINE },
        { anchor: at, childAnchor: [10, 80, 10, 160], shapeType: LINE },
      ],
    };
    const lines = readPpt(buildPpt([{ groups: [group] }])).doc.body.flatMap((el) =>
      el.kind === 'shape' ? [el.shape] : [],
    );
    expect(lines.map((s) => [s.width, s.height])).toEqual([
      [0, 20],
      [0, 40],
    ]);
  });
});

describe('what a shape of a .ppt leaves out', () => {
  it('is a white fill and a black outline', () => {
    const shape = shapeOf({ shapeType: RECTANGLE });
    expect(shape?.fill).toEqual({ kind: 'solid', colorHex: 'FFFFFF' });
    expect(shape?.line?.colorHex).toBe('000000');
  });

  it('is nothing where the shape turns both off', () => {
    expect(shapeOf({ shapeType: RECTANGLE, noFill: true, noLine: true })).toBeUndefined();
  });

  it('is no fill for a brace', () => {
    expect(shapeOf({ shapeType: LEFT_BRACE })?.fill).toEqual({ kind: 'none' });
  });

  it("is the master shape's to say for a placeholder, and stays undrawn", () => {
    expect(shapeOf({ shapeType: RECTANGLE, props: [[MASTER_SHAPE, 2050]] })).toBeUndefined();
  });

  it('is an opaque fill, and an opacity it states is read', () => {
    const props = [[FILL_OPACITY, 0x8000]] as const;
    expect(shapeOf({ shapeType: RECTANGLE, props })?.fill).toEqual({
      kind: 'solid',
      colorHex: 'FFFFFF',
      alpha: 0.5,
    });
  });
});

describe('the order a .ppt slide is painted in', () => {
  it('is the order of its drawing, whatever kind each part is', () => {
    const png = encodePng(1, 1, 'rgb', new Uint8Array([9, 9, 9]));
    const { doc } = readPpt(
      buildPpt(
        [
          {
            boxes: [
              { anchor: at, shapeType: RECTANGLE },
              { anchor: at, imageRef: 1 },
              { anchor: at, shapeType: LINE },
            ],
          },
        ],
        { images: [png] },
      ),
    );
    const order = doc.body.flatMap((el): Array<[string, number | undefined]> => {
      if (el.kind === 'shape') return [['shape', el.shape.float?.zOrder]];
      return el.kind === 'image' ? [['image', el.image.float?.zOrder]] : [];
    });
    expect(order).toEqual([
      ['shape', 0],
      ['image', 1],
      ['shape', 2],
    ]);
  });
});
