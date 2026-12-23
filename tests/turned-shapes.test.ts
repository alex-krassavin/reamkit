// Shapes of the older formats that are turned, mirrored or bent: a .ppt's and a .doc's
// ([MS-ODRAW]) and a .docx's VML, which count these things alike and not as DrawingML does.

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import type { FlowDoc } from '@/core/ir/flow';
import type { ShapeBlock } from '@/core/document-model';

import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { readPpt } from '@/pptx/ppt/ppt-reader';

const RECTANGLE = 1;
const ELBOW = 34;
const FLIP = { none: 0, x: 0x40, y: 0x80, xy: 0xc0 } as const;
const ROTATION = 0x0004;
const ADJUST = 0x0147;
const DRAWN = String.fromCharCode(0x08); // a drawn object's anchor character

type Flip = keyof typeof FLIP;
type Shape = Omit<ShapeBlock, 'paragraphProperties'>;

const shapesOf = (doc: FlowDoc): Array<Shape> =>
  doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));

function pptShape(shapeType: number, flip: Flip, props: ReadonlyArray<readonly [number, number]>) {
  const box = { anchor: { x: 0, y: 0, w: 80, h: 80 }, shapeType, fspFlags: FLIP[flip], props };
  return shapesOf(readPpt(buildPpt([{ boxes: [box] }])).doc)[0];
}

function docShape(shapeType: number, flip: Flip, props: ReadonlyArray<readonly [number, number]>) {
  const shape = {
    cp: 0,
    rectTwips: [0, 0, 1440, 1440] as const,
    type: shapeType,
    fspFlags: FLIP[flip],
    props,
  };
  const text = [{ text: `${DRAWN}\r`, compressed: false }];
  return shapesOf(readDoc(buildDoc(text, { shapes: [shape] })).doc)[0];
}

function vmlShapes(inner: string): Array<Shape> {
  const body = `<w:p><w:r><w:pict>${inner}</w:pict></w:r></w:p>`;
  return shapesOf(readDocx(buildDocxFromBody(body)).doc);
}

const ELBOW_TYPE = '<v:shapetype id="t34" o:spt="34" filled="f"/>';

function vmlShape(flip: Flip, degrees: number) {
  const mirrored = flip === 'none' ? '' : `;flip:${flip === 'xy' ? 'x y' : flip}`;
  return vmlShapes(
    `<v:rect style="position:absolute;width:80pt;height:80pt;rotation:${degrees}${mirrored}"/>`,
  )[0];
}

const degreesOf = (shape: Shape | undefined): number =>
  (shape?.transform?.rotation60k ?? 0) / 60000;

// What the file states, and the clockwise turn after the mirroring that it means. Word
// writes both numbers of the second and third into one file, VML beside DrawingML.
const TURNS: ReadonlyArray<readonly [Flip, number, number]> = [
  ['none', 30, 30],
  ['x', -90, 90],
  ['y', 90, -90],
  ['xy', 90, 90],
  ['y', 180, 180],
];

describe('a shape that is turned and mirrored', () => {
  const same = (got: number, want: number): void => {
    expect((((got - want) % 360) + 360) % 360).toBeCloseTo(0, 6);
  };

  it.each(TURNS)('in a .ppt: flip %s, %d degrees', (flip, stated, meant) => {
    same(degreesOf(pptShape(RECTANGLE, flip, [[ROTATION, stated * 65536]])), meant);
  });

  it.each(TURNS)('in a .doc: flip %s, %d degrees', (flip, stated, meant) => {
    same(degreesOf(docShape(RECTANGLE, flip, [[ROTATION, stated * 65536]])), meant);
  });

  it.each(TURNS)('in VML: flip %s, %d degrees', (flip, stated, meant) => {
    same(degreesOf(vmlShape(flip, stated)), meant);
  });
});

describe('an elbow connector', () => {
  const guides = (shape: Shape | undefined) => [...(shape?.geometry.adjust ?? [])];

  it('bends where a .ppt and a .doc say, in 21600ths of its box', () => {
    const props = [[ADJUST, 5400]] as const;
    expect(guides(pptShape(ELBOW, 'none', props))).toEqual([['adj1', 25000]]);
    expect(guides(docShape(ELBOW, 'none', props))).toEqual([['adj1', 25000]]);
  });

  it('bends in the middle where nothing is said', () => {
    expect(guides(pptShape(ELBOW, 'none', []))).toEqual([['adj1', 50000]]);
  });

  it('has no use for the adjust value of another shape', () => {
    expect(guides(pptShape(RECTANGLE, 'none', [[ADJUST, 5400]]))).toEqual([]);
  });

  it('bends where VML says, however thin its box is', () => {
    const [group] = vmlShapes(
      '<v:group style="width:200pt;height:100pt" coordsize="4000,1000">' +
        `${ELBOW_TYPE}<v:shape type="#t34" adj="-7776000,1,2" strokecolor="red"` +
        ' style="position:absolute;left:1000;top:0;width:1;height:500"/>' +
        '<v:shape type="#t34" adj=",1,2" strokecolor="red"' +
        ' style="position:absolute;left:1000;top:0;width:900;height:500"/>' +
        '</v:group>',
    );
    const [thin, plain] = (group?.children ?? []).map((c) => c.shape);
    expect(thin?.width).toBeCloseTo(0.05, 6);
    expect(guides(thin)).toEqual([['adj1', -36000000]]);
    expect(guides(plain)).toEqual([['adj1', 50000]]);
  });
});

describe('a VML line that is level or upright', () => {
  it('has no height or no width', () => {
    const line = (to: string): Shape | undefined =>
      vmlShapes(`<v:line from="10pt,20pt" to="${to}" style="position:absolute"/>`)[0];
    const level = line('110pt,20pt');
    expect([level?.width, level?.height]).toEqual([100, 0]);
    const upright = line('10pt,70pt');
    expect([upright?.width, upright?.height]).toEqual([0, 50]);
  });

  it('is one when a v:shape states a height of nothing', () => {
    const [arrow] = vmlShapes(
      '<v:shapetype id="t32" o:spt="32" filled="f"/>' +
        '<v:shape type="#t32" style="position:absolute;width:100pt;height:0" strokecolor="red"/>',
    );
    expect([arrow?.width, arrow?.height]).toEqual([100, 0]);
    expect(arrow?.geometry.preset).toBe('line');
  });

  it('is told from a flat box, which keeps a point', () => {
    const [box] = vmlShapes('<v:rect style="position:absolute;width:100pt;height:0.5pt"/>');
    expect([box?.width, box?.height]).toEqual([100, 1]);
  });
});
