// What a shape of an .xls is painted with ([MS-ODRAW] §2.3.7, §2.3.8): its own
// words, the drawing's where it says nothing, and the format's where neither
// does. Held to the .xlsx Excel for Mac makes of the same .xls (our probes cg1,
// prs1, prs2 and shd2).

import { describe, expect, it } from 'vitest';

import {
  buildXls,
  msoDrawingGroupRec,
  msoDrawingShapesRec,
  numberRec,
  rec,
  txoRecs,
} from './fixtures/build-xls';
import { buildTinyPng } from './fixtures/build-png';
import type { ArtProp } from './fixtures/build-xls';
import type { ShapeBlock } from '@/core/document-model';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';

const FILL_TYPE = 0x0180;
const FILL_COLOR = 0x0181;
const FILL_OPACITY = 0x0182;
const FILL_BACK = 0x0183;
const FILL_PICTURE = 0x4186;
const FILL_BOOLS = 0x01bf;
const LINE_COLOR = 0x01c0;
const LINE_OPACITY = 0x01c1;
const LINE_WIDTH = 0x01cb;
const LINE_DASHING = 0x01ce;
const LINE_HEAD = 0x01d0;
const LINE_TAIL = 0x01d1;
const LINE_BOOLS = 0x01ff;
const FILLED = 0x0010;
const LINED = 0x0008;
const stated = (flag: number, on: boolean): number => ((flag << 16) | (on ? flag : 0)) >>> 0;
const palette = (icv: number): number => 0x08000000 | icv;

function read(
  shapes: Parameters<typeof msoDrawingShapesRec>[0],
  defaults?: ReadonlyArray<ArtProp>,
  images: ReadonlyArray<Uint8Array> = [],
  after: ReadonlyArray<Uint8Array> = [],
): { shapes: ReadonlyArray<ShapeBlock>; losses: Array<string> } {
  const losses: Array<string> = [];
  const doc = readXlsToSheetDoc(
    buildXls({
      styleRecords: [msoDrawingGroupRec(images, defaults)],
      sheets: [{ name: 'S', records: [numberRec(0, 0, 1), msoDrawingShapesRec(shapes), ...after] }],
    }),
    (loss) => losses.push(`${loss.severity}: ${loss.detail}`),
  );
  return { shapes: doc.sheets[0]!.shapes ?? [], losses };
}

const box = (
  ...props: ReadonlyArray<ArtProp>
): { shapeType: number; props: ReadonlyArray<ArtProp> } => ({
  shapeType: 1,
  props,
});

describe('the paint of an .xls shape', () => {
  it('is white with a black line of 0.75 pt where nothing says otherwise', () => {
    const [plain] = read([{ shapeType: 1 }]).shapes;
    expect(plain!.fill).toEqual({ kind: 'solid', colorHex: 'FFFFFF' });
    expect(plain!.line).toMatchObject({ width: 0.75, colorHex: '000000' });
  });

  it('is the drawing’s where the shape is silent, flag by flag', () => {
    const defaults: ReadonlyArray<ArtProp> = [
      [FILL_COLOR, 0x00332211],
      [FILL_BOOLS, stated(FILLED, false)],
      [LINE_COLOR, 0x000000ff],
      [LINE_WIDTH, 38100],
      [LINE_BOOLS, stated(LINED, true)],
    ];
    const [silent, filled, unlined] = read(
      [
        box(),
        // The lower flags of the same property say nothing of the fill.
        box([FILL_BOOLS, stated(FILLED, true)], [LINE_BOOLS, stated(0x0001, true)]),
        box([LINE_BOOLS, stated(LINED, false)]),
      ],
      defaults,
    ).shapes;
    expect(silent!.fill.kind).toBe('none');
    expect(silent!.line).toMatchObject({ width: 3, colorHex: 'FF0000' });
    expect(filled!.fill).toEqual({ kind: 'solid', colorHex: '112233' });
    expect(filled!.line).toMatchObject({ width: 3, colorHex: 'FF0000' });
    expect(unlined!.line).toBeUndefined();
  });

  it('takes its colours from the workbook’s palette and from the screen’s', () => {
    const { shapes } = read([
      box([FILL_COLOR, palette(0x2b)], [LINE_COLOR, palette(10)]),
      box([FILL_COLOR, palette(65)], [LINE_COLOR, palette(64)]),
      box([FILL_COLOR, palette(80)]),
    ]);
    expect(shapes.map((s) => [s.fill.colorHex, s.line?.colorHex])).toEqual([
      ['FFFF99', 'FF0000'],
      ['FFFFFF', '000000'],
      ['FFFFE1', '000000'],
    ]);
  });

  it('has its line as wide, dashed, ended and see-through as it says', () => {
    const [line] = read([
      {
        shapeType: 20,
        props: [
          [FILL_COLOR, 0x0000ff00],
          [FILL_BOOLS, stated(FILLED, true)],
          [LINE_WIDTH, 3175],
          [LINE_DASHING, 6],
          [LINE_HEAD, 1],
          [LINE_TAIL, 3],
          [LINE_OPACITY, 0x8000],
        ],
      },
    ]).shapes;
    expect(line!.line).toMatchObject({
      width: 0.25,
      dash: 'dash',
      headEnd: { type: 'triangle' },
      tailEnd: { type: 'diamond' },
      alpha: 0.5,
    });
  });

  it('gives a connector no ground, whatever it states', () => {
    const [connector] = read([
      {
        shapeType: 32,
        props: [
          [FILL_COLOR, 0xff],
          [FILL_BOOLS, stated(FILLED, true)],
        ],
      },
    ]).shapes;
    expect(connector!.fill.kind).toBe('none');
  });

  it('is see-through, a shade or a picture where it says so', () => {
    const { shapes, losses } = read(
      [
        box([FILL_COLOR, 0xff], [FILL_OPACITY, 0x4000]),
        box([FILL_TYPE, 7], [FILL_COLOR, 0xff], [FILL_BACK, 0xff0000]),
        box([FILL_TYPE, 3], [FILL_PICTURE, 1]),
        box([FILL_TYPE, 1], [FILL_COLOR, 0xff], [FILL_PICTURE, 1]),
      ],
      [],
      [buildTinyPng(2, 2, [255, 0, 0, 255])],
    );
    expect(shapes[0]!.fill).toEqual({ kind: 'solid', colorHex: 'FF0000', alpha: 0.25 });
    expect(shapes[1]!.fill.kind).toBe('gradient');
    expect(shapes[2]!.fill).toMatchObject({ kind: 'picture', imageResource: expect.anything() });
    // A pattern is drawn in its first colour, and that is said.
    expect(shapes[3]!.fill).toEqual({ kind: 'solid', colorHex: 'FF0000' });
    expect(losses).toEqual(['degraded: a ground with a pattern is drawn in one colour']);
  });

  it('leaves the room of a form’s control unpainted', () => {
    const cmo = new Uint8Array(22);
    new DataView(cmo.buffer).setUint16(0, 0x15, true);
    new DataView(cmo.buffer).setUint16(2, 0x12, true);
    new DataView(cmo.buffer).setUint16(4, 0x0b, true); // a check box
    const { shapes } = read(
      [{ shapeType: 201, hasText: true, props: [[FILL_COLOR, palette(65)]] }],
      [],
      [],
      [rec(0x005d, cmo), ...txoRecs('Check')],
    );
    expect(shapes[0]!.fill.kind).toBe('none');
    expect(shapes[0]!.line).toBeUndefined();
  });

  it('sets WordArt as its words, in the shape’s paint', () => {
    const [art] = read([
      {
        shapeType: 136,
        props: [
          [0x00c0, 'DRAFT'],
          [0x00c5, 'Arial Black'],
          [0x00ff, 0x40204020],
          [FILL_COLOR, 0xff],
        ],
      },
    ]).shapes;
    const [block] = art!.text!.content;
    const run = block!.kind === 'paragraph' ? block!.paragraph.runs[0]! : undefined;
    expect(run).toMatchObject({ text: 'DRAFT', properties: { bold: true, colorHex: 'FF0000' } });
    expect(art!.text!.warp).toBeDefined();
    expect(art!.fill.kind).toBe('none');
    expect(art!.line).toBeUndefined();
  });
});
