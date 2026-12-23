// [MS-ODRAW] §2.4.24 — the shape types of the binary drawing and of VML, held to
// what Excel for Mac makes of them, and every reader that meets them.

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { buildXls, msoDrawingShapesRec, numberRec } from './fixtures/build-xls';
import { EXCEL_SHAPE_TYPES } from './fixtures/excel-shape-types';
import type { ShapeBlock } from '@/core/document-model';
import type { PathSegment } from '@/core/vector';
import { buildShapePaths, shapeTextRect } from '@/core/drawingml/shape-render';
import { legacyGeometry } from '@/core/ole/legacy-shapes';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readPpt } from '@/pptx/ppt/ppt-reader';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

type Place = readonly [number, number];

/** Places along an outline, from the top left, close enough to measure against. */
function along(segments: ReadonlyArray<PathSegment>, height: number): Array<Place> {
  const out: Array<Place> = [];
  let start: Place = [0, 0];
  let at: Place = [0, 0];
  const to = (x: number, y: number, curve?: readonly [number, number, number, number]): void => {
    const [x1, y1, x2, y2] = curve ?? [at[0], at[1], x, y];
    for (let i = 1; i <= 64; i++) {
      const t = i / 64;
      const mix = (a: number, b: number, c: number, d: number): number =>
        (1 - t) ** 3 * a + 3 * t * (1 - t) ** 2 * b + 3 * t * t * (1 - t) * c + t ** 3 * d;
      out.push([mix(at[0], x1, x2, x), height - mix(at[1], y1, y2, y)]);
    }
    at = [x, y];
  };
  for (const s of segments) {
    if (s.op === 'move') {
      start = [s.x, s.y];
      at = start;
      out.push([s.x, height - s.y]);
    } else if (s.op === 'cubic') to(s.x, s.y, [s.x1, s.y1, s.x2, s.y2]);
    else if (s.op === 'line') to(s.x, s.y);
    else to(...start);
  }
  return out;
}

const numbers = (list: string): Array<number> => (list === '' ? [] : list.split(',').map(Number));

const READ = EXCEL_SHAPE_TYPES.map((line) => {
  const [type = '', box = '', adjust = '', preset = '', drawn = '', text = ''] = line.split('|');
  const [w, h] = box.split('x').map(Number) as [number, number];
  return { type: Number(type), w, h, adjust: numbers(adjust), preset, drawn, text: numbers(text) };
});

// What Excel states and the preset has anyway: a hexagon's, a callout's corners.
const BY_DEFAULT: Readonly<Record<string, number>> = { vf: 115470, adj3: 16667 };

describe('the shape types of the binary drawing, as Excel reads them', () => {
  it('names the same preset with the same guides', () => {
    const off = READ.filter(({ preset }) => preset !== 'own').flatMap((c) => {
      const ours = legacyGeometry(c.type, c.w, c.h, c.adjust);
      const guides = new Map(
        c.drawn.split(' ').flatMap((g) => {
          const [name = '', value] = g.split('=');
          return value === undefined ? [] : [[name, Number(value)] as const];
        }),
      );
      const same =
        ours?.preset === c.preset &&
        [...(ours.adjust?.keys() ?? [])].every((name) => guides.has(name)) &&
        [...guides].every(([name, v]) => {
          const value = ours.adjust?.get(name) ?? BY_DEFAULT[name] ?? NaN;
          return Math.abs(value - v) <= 20;
        });
      return same
        ? []
        : [`${c.type} ${c.adjust.join()}: ${ours?.preset} ${[...(ours?.adjust ?? [])].join(' ')}`];
    });
    expect(off).toEqual([]);
    expect(new Set(READ.map(({ type }) => type)).size).toBe(156);
  });

  it('draws the types no preset is, and sets their text where Excel does', () => {
    const own = READ.filter(({ preset }) => preset === 'own');
    const off = own.flatMap((c) => {
      const ours = legacyGeometry(c.type, c.w, c.h, c.adjust);
      if (!ours) return [`${c.type}: none`];
      const line = buildShapePaths(ours, c.w, c.h).flatMap((p) => along(p.segments, c.h));
      const far = Math.max(
        ...c.drawn.split(' ').map((place) => {
          const [x = 0, y = 0] = numbers(place);
          return Math.min(...line.map(([a, b]) => Math.hypot(a - x, b - y)));
        }),
      );
      const r = shapeTextRect(ours, c.w, c.h) ?? { left: 0, top: 0, right: 0, bottom: 0 };
      const rect = [r.left, r.top, c.w - r.right, c.h - r.bottom];
      const text = Math.max(0, ...c.text.map((v, i) => Math.abs(v - rect[i]!)));
      return far < 1 && text < 0.2 ? [] : [`${c.type} ${c.adjust.join()}: ${far} ${text}`];
    });
    expect(off).toEqual([]);
    expect(new Set(own.map(({ type }) => type))).toEqual(
      new Set([8, 23, 57, 74, 76, 83, 89, 90, 91, 93, 95, 99, 100, 101, 182]),
    );
  });

  it('keeps the words of an arch over its feet, whatever the angle', () => {
    // Half a ring, a third and a quarter of one, on a box of 100 by 100.
    const foot = (deg: number): number => {
      const arch = legacyGeometry(95, 100, 100, [deg * 65536, 8000])!;
      return 100 - shapeTextRect(arch, 100, 100)!.bottom;
    };
    expect(foot(180)).toBeCloseTo(50, 1);
    expect(foot(150)).toBeCloseTo(75, 1);
    expect(foot(-135)).toBeCloseTo(50 - 100 * (8000 / 21600) * Math.SQRT1_2, 1);
  });

  it('has nothing for a type that is no shape', () => {
    expect(legacyGeometry(0, 100, 100)).toBeUndefined();
    expect(legacyGeometry(136, 100, 100)).toBeUndefined();
  });
});

const ADJUST = 0x0147;
const guidesOf = (shape: ShapeBlock | undefined): Record<string, number> =>
  Object.fromEntries(shape?.geometry.adjust ?? []);

describe('the readers that meet them', () => {
  const inPpt = (shapeType: number, props: ReadonlyArray<[number, number]> = [], text?: string) =>
    readPpt(
      buildPpt([
        {
          boxes: [
            {
              anchor: { x: 0, y: 0, w: 40, h: 200 },
              shapeType,
              lineColorHex: '000000',
              props,
              ...(text === undefined ? {} : { text }),
            },
          ],
        },
      ]),
    ).doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));

  it('rounds a brace of a .ppt by its height', () => {
    // 41246-2.ppt's page 11: 1800 of 21600 of a brace five times as high as wide.
    const [plain] = inPpt(87);
    expect(plain?.geometry.preset).toBe('leftBrace');
    expect(guidesOf(plain)).toEqual({ adj1: 41667, adj2: 50000 });
    const [moved] = inPpt(87, [
      [ADJUST, 3600],
      [ADJUST + 1, 5400],
    ]);
    expect(guidesOf(moved)).toEqual({ adj1: 83333, adj2: 25000 });
  });

  it('sets the words of a .ppt shape in the rectangle its values leave', () => {
    const inset = (adjust: number): number | undefined => {
      const shapes = inPpt(2, [[ADJUST, adjust]], 'Words');
      return shapes.find((s) => s.text !== undefined)?.text?.insetLeft;
    };
    // The corner's radius is that share of 40 points, and .29289 of it is kept clear.
    expect(inset(10800)! - (inset(0) ?? 7.2)).toBeCloseTo(20 * 0.29289, 1);
  });

  it('points the arrow of a .doc by its width', () => {
    const { doc } = readDoc(
      buildDoc([{ text: `${String.fromCharCode(8)}\r`, compressed: false }], {
        shapes: [
          {
            cp: 0,
            rectTwips: [0, 0, 2880, 1440],
            type: 13,
            props: [
              [ADJUST, 10800],
              [ADJUST + 1, 2700],
            ],
          },
        ],
      }),
    );
    const shape = doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []))[0];
    expect(shape?.geometry.preset).toBe('rightArrow');
    expect(guidesOf(shape)).toEqual({ adj1: 75000, adj2: 100000 });
  });

  it('writes an outline no preset has into a .docx, and reads it back the same', () => {
    const { doc } = readDoc(
      buildDoc([{ text: `${String.fromCharCode(8)}\r`, compressed: false }], {
        shapes: [{ cp: 0, rectTwips: [0, 0, 2880, 1440], type: 95, props: [[ADJUST + 1, 8000]] }],
      }),
    );
    const outline = (body: typeof doc.body) =>
      body.flatMap((el) =>
        el.kind === 'shape'
          ? along(buildShapePaths(el.shape.geometry, 144, 72)[0]!.segments, 72)
          : [],
      );
    const before = outline(doc.body);
    const after = outline(readDocx(writeDocx(doc).bytes).doc.body);
    expect(before.length).toBeGreaterThan(100);
    expect(after).toHaveLength(before.length);
    const apart = after.map(([x, y], i) => Math.hypot(x - before[i]![0], y - before[i]![1]));
    expect(Math.max(...apart)).toBeLessThan(0.02);
  });

  it('draws the shapes of an .xls, as filled as they say', () => {
    const shapes = readXlsToSheetDoc(
      buildXls({
        sheets: [
          {
            name: 'S',
            records: [
              numberRec(0, 0, 1),
              msoDrawingShapesRec([
                { shapeType: 12, fillRgb: [255, 0, 0] },
                { shapeType: 34, fillRgb: [255, 0, 0], props: [[ADJUST, 5400]] },
                { shapeType: 3, fillRgb: [255, 0, 0], props: [[0x01bf, 0x00100000]] },
                { shapeType: 61, props: [[ADJUST, 21600]] },
                { shapeType: 201 },
              ]),
            ],
          },
        ],
      }),
    ).sheets[0]!.shapes!;
    expect(shapes.map((s) => s.geometry.preset)).toEqual([
      'star5',
      'bentConnector3',
      'ellipse',
      'wedgeRectCallout',
      'rect',
    ]);
    // The callout states no ground: it has the format's, white.
    expect(shapes.map((s) => s.fill.kind)).toEqual(['solid', 'none', 'none', 'solid', 'none']);
    expect(shapes[3]?.fill.colorHex).toBe('FFFFFF');
    expect(guidesOf(shapes[1] as ShapeBlock)).toEqual({ adj1: 25000 });
    expect(guidesOf(shapes[3] as ShapeBlock)).toEqual({ adj1: 50000, adj2: 70000 });
  });

  const NS =
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
  const inVml = (attrs: string, before = '', tag = 'v:shape'): ShapeBlock | undefined => {
    const style = 'position:absolute;margin-left:0;margin-top:0;width:100pt;height:60pt';
    const { doc } = readDocx(
      buildDocxFromBody(
        `<w:p><w:r><w:pict ${NS}>${before}<${tag} style="${style}" fillcolor="#FF0000" ${attrs}/></w:pict></w:r></w:p>`,
      ),
    );
    return doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []))[0];
  };

  it('knows a VML shape by the number of its type where the document defines none', () => {
    // Word draws each of them (our probe spt1), where we drew a box.
    const kind = (attrs: string) => {
      const shape = inVml(attrs);
      return [shape?.geometry.preset, shape?.fill.kind];
    };
    expect(kind('type="#_x0000_t32"')).toEqual(['line', 'none']);
    expect(kind('type="#_x0000_t12"')).toEqual(['star5', 'solid']);
    expect(kind('o:spt="87"')).toEqual(['leftBrace', 'none']);
    expect(kind('type="#_x0000_t202"')).toEqual(['rect', 'solid']);
    expect(kind('type="#mine"')).toEqual(['rect', 'solid']);
  });

  it("takes a VML shape's values from the shape, then its type, then the type's own", () => {
    const type = (adj: string) => `<v:shapetype id="t13" o:spt="13"${adj}/>`;
    expect(guidesOf(inVml('type="#t13" adj="10800"', type(' adj="5400,2700"')))).toEqual({
      adj1: 75000,
      adj2: 83333,
    });
    expect(guidesOf(inVml('type="#t13"', type('')))).toEqual({ adj1: 50000, adj2: 41667 });
  });

  it("hangs a callout's line where its type hangs it", () => {
    // mso-spt180.docx: upright beside the box, as in Word (our probe spt1).
    const callout = inVml('type="#_x0000_t180"');
    expect(callout?.geometry.preset).toBe('borderCallout1');
    expect(guidesOf(callout)).toEqual({ adj1: 18750, adj2: -8333, adj3: 112500, adj4: -8333 });
  });

  it('draws a VML arc without a path as a quarter of the space it states, as Word does', () => {
    const [path] = buildShapePaths(inVml('type="#_x0000_t19"')!.geometry, 100, 60).slice(-1);
    const line = along(path!.segments, 60);
    expect(line[0]![0]).toBeCloseTo(0, 5);
    expect(line[0]![1]).toBeCloseTo(0, 5);
    expect(line.at(-1)![0]).toBeCloseTo(100, 5);
    expect(line.at(-1)![1]).toBeCloseTo(60, 5);
    // Its adjust value would make it a half turn, and Word pays no heed (probe spt2, 1.20).
    const half = inVml(
      'type="#_x0000_t19" adj="-11796480" coordorigin="-21600,0" coordsize="43200,21600"',
    );
    const arch = along(buildShapePaths(half!.geometry, 100, 60).at(-1)!.segments, 60);
    expect(arch[0]![0]).toBeCloseTo(50, 5);
    expect(arch[0]![1]).toBeCloseTo(0, 5);
    expect(arch.at(-1)![0]).toBeCloseTo(100, 5);
    expect(arch.at(-1)![1]).toBeCloseTo(60, 5);
  });

  it('rounds a v:roundrect as far as it says', () => {
    const corner = (attrs: string): number | undefined =>
      inVml(attrs, '', 'v:roundrect')?.geometry.adjust?.get('adj');
    expect(corner('arcsize="10923f"')).toBe(16667);
    expect(corner('arcsize="25%"')).toBe(25000);
    expect(corner('arcsize=".5"')).toBe(50000);
    expect(corner('')).toBe(20000);
  });
});
