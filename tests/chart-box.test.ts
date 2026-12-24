// A 3-D chart's box as Excel for Mac 16.118 prints it: our probes ch3 and ch18.

import { describe, expect, it } from 'vitest';

import type { ChartView3D } from '@/core/document-model';
import { boxInRoom, boxShape, lightOn, outlineOf } from '@/core/drawingml/chart-box';

type Corner = readonly [number, number, number];
type Place = readonly [number, number];
/** A chart's name, its view, its room (left, right, foot, top), what stands in it, and where Excel has its corners. */
type Printed = readonly [
  string,
  ChartView3D,
  readonly [number, number, number, number],
  { readonly columns: number; readonly rows?: number; readonly thick?: number },
  ReadonlyArray<readonly [Corner, Place]>,
];

const PRINTED: ReadonlyArray<Printed> = [
  [
    'area3x5',
    { rotX: 15, rotY: 20, depthPercent: 100, rightAngles: true, perspective: 0 },
    [25.9, 227.7, 25.1, 208.97],
    { columns: 5, rows: 3 },
    [
      [
        [1, 0, 0],
        [191.3, 44.1],
      ],
      [
        [1, 0, 1],
        [225.0, 69.6],
      ],
      [
        [0, 0, 0],
        [27.6, 44.1],
      ],
      [
        [0, 1, 0],
        [27.6, 163.5],
      ],
    ],
  ],
  [
    'area6x5',
    { rotX: 15, rotY: 20, depthPercent: 100, rightAngles: true, perspective: 0 },
    [25.9, 227.7, 25.1, 208.97],
    { columns: 5, rows: 6 },
    [
      [
        [1, 0, 0],
        [167.7, 30.8],
      ],
      [
        [1, 0, 1],
        [225.0, 74.4],
      ],
      [
        [0, 0, 0],
        [27.3, 30.8],
      ],
      [
        [0, 1, 0],
        [27.3, 158.7],
      ],
    ],
  ],
  [
    'area3x10',
    { rotX: 15, rotY: 20, depthPercent: 100, rightAngles: true, perspective: 0 },
    [25.9, 227.7, 25.1, 208.97],
    { columns: 10, rows: 3 },
    [
      [
        [1, 0, 0],
        [206.3, 60.7],
      ],
      [
        [1, 0, 1],
        [225.0, 74.6],
      ],
      [
        [0, 0, 0],
        [27.7, 60.7],
      ],
      [
        [0, 1, 0],
        [27.7, 158.4],
      ],
    ],
  ],
  [
    'areaWide',
    { rotX: 15, rotY: 20, depthPercent: 100, rightAngles: true, perspective: 0 },
    [25.9, 227.7, 25.1, 108.97],
    { columns: 5, rows: 3 },
    [
      [
        [1, 0, 0],
        [191.1, 26.7],
      ],
      [
        [1, 0, 1],
        [225.0, 52.0],
      ],
      [
        [0, 0, 0],
        [27.8, 26.7],
      ],
      [
        [0, 1, 0],
        [27.8, 81.0],
      ],
    ],
  ],
  [
    'areaHigh200',
    {
      rotX: 15,
      rotY: 20,
      heightPercent: 200,
      depthPercent: 100,
      rightAngles: true,
      perspective: 0,
    },
    [25.9, 227.7, 25.1, 208.97],
    { columns: 5, rows: 3 },
    [
      [
        [1, 0, 0],
        [167.5, 26.1],
      ],
      [
        [1, 0, 1],
        [189.0, 42.1],
      ],
      [
        [0, 0, 0],
        [64.2, 26.1],
      ],
      [
        [0, 1, 0],
        [64.2, 191.3],
      ],
    ],
  ],
  [
    'areaDeep50',
    { rotX: 15, rotY: 20, depthPercent: 50, rightAngles: true, perspective: 0 },
    [25.9, 227.7, 25.1, 208.97],
    { columns: 5, rows: 3 },
    [
      [
        [1, 0, 0],
        [206.3, 44.4],
      ],
      [
        [1, 0, 1],
        [225.0, 58.3],
      ],
      [
        [0, 0, 0],
        [27.7, 44.4],
      ],
      [
        [0, 1, 0],
        [27.7, 174.6],
      ],
    ],
  ],
  [
    'barsBehindPersp',
    { rotX: 15, rotY: 20, depthPercent: 100, perspective: 30 },
    [25.9, 227.7, 25.1, 208.97],
    { columns: 5, rows: 3 },
    [
      [
        [1, 0, 0],
        [196.7, 40.0],
      ],
      [
        [1, 0, 1],
        [221.0, 72.5],
      ],
      [
        [0, 0, 0],
        [33.3, 60.6],
      ],
      [
        [0, 1, 0],
        [29.0, 181.8],
      ],
    ],
  ],
  [
    'boxTall',
    { rotX: 15, rotY: 20, depthPercent: 100, perspective: 30 },
    [25.9, 138.97, 25.1, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 0],
        [31.8, 40.8],
      ],
      [
        [0, 1, 0],
        [29.0, 204.5],
      ],
      [
        [1, 0, 0],
        [128.8, 28.0],
      ],
    ],
  ],
  [
    'box10',
    { rotX: 15, rotY: 20, depthPercent: 100, perspective: 10 },
    [25.9, 238.97, 25.1, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 0],
        [40.9, 46.4],
      ],
      [
        [0, 1, 0],
        [39.0, 200.9],
      ],
      [
        [1, 0, 0],
        [215.6, 28.0],
      ],
    ],
  ],
  [
    'box80',
    { rotX: 15, rotY: 20, depthPercent: 100, perspective: 80 },
    [25.9, 238.97, 25.1, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 0],
        [48.6, 59.7],
      ],
      [
        [0, 1, 0],
        [35.0, 200.7],
      ],
      [
        [1, 0, 0],
        [210.5, 28.0],
      ],
    ],
  ],
  [
    'boxHigh50',
    { rotX: 15, rotY: 20, heightPercent: 50, depthPercent: 100, perspective: 30 },
    [25.9, 238.97, 25.1, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 0],
        [32.6, 79.2],
      ],
      [
        [0, 1, 0],
        [29.0, 176.0],
      ],
      [
        [1, 0, 0],
        [225.4, 56.0],
      ],
    ],
  ],
  [
    'turn200',
    { rotX: 15, rotY: 200, depthPercent: 100, perspective: 30 },
    [11.03, 238.97, 25.1, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 0],
        [219.6, 37.8],
      ],
      [
        [0, 1, 0],
        [226.0, 196.8],
      ],
      [
        [0, 0, 1],
        [213.2, 28.0],
      ],
      [
        [1, 0, 1],
        [29.4, 52.1],
      ],
    ],
  ],
  [
    'turn300',
    { rotX: 15, rotY: 300, depthPercent: 100, perspective: 30 },
    [25.9, 238.97, 25.1, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 1],
        [87.4, 32.7],
      ],
      [
        [0, 1, 1],
        [85.0, 184.6],
      ],
      [
        [0, 0, 0],
        [109.0, 28.0],
      ],
      [
        [1, 0, 0],
        [187.5, 77.0],
      ],
    ],
  ],
  [
    'steep',
    { rotX: 60, rotY: 40, depthPercent: 100, perspective: 30 },
    [25.9, 238.97, 11.03, 208.97],
    { columns: 5, thick: 0.714 },
    [
      [
        [0, 0, 0],
        [64.0, 105.5],
      ],
      [
        [0, 1, 0],
        [50.0, 189.9],
      ],
      [
        [1, 0, 0],
        [184.8, 13.7],
      ],
    ],
  ],
  [
    'surface',
    { rotX: 15, rotY: 20, depthPercent: 100, perspective: 30 },
    [25.9, 182.7, 25.1, 208.97],
    { columns: 5, rows: 4 },
    [
      [
        [1, 0, 0],
        [150.3, 45.0],
      ],
      [
        [1, 0, 1],
        [176.0, 76.5],
      ],
      [
        [0, 0, 0],
        [31.4, 60.6],
      ],
      [
        [0, 1, 0],
        [28.0, 176.0],
      ],
    ],
  ],
  [
    'surface0',
    { rotX: 15, rotY: 20, depthPercent: 100, perspective: 0 },
    [25.9, 182.7, 25.1, 208.97],
    { columns: 5, rows: 4 },
    [
      [
        [0, 0, 0],
        [28.1, 53.5],
      ],
      [
        [0, 1, 0],
        [28.0, 167.4],
      ],
      [
        [1, 0, 0],
        [145.2, 42.0],
      ],
      [
        [1, 0, 1],
        [179.0, 66.7],
      ],
    ],
  ],
];
/** How far from Excel's any of its corners may stand, in points; the surfaces are the ones it is off most. */
const NEAR = 1.6;

const view = (more: Partial<ChartView3D> = {}): ChartView3D => ({
  rotX: 0,
  rotY: 0,
  depthPercent: 100,
  perspective: 0,
  ...more,
});
const ROOM = { left: 0, right: 100, foot: 0, top: 100 } as const;
const CUBE = { height: 1, depth: 1 } as const;

describe("a 3-D chart's box", () => {
  it.each(PRINTED)('stands where Excel prints that of %s', (_, seen, sides, holds, corners) => {
    const [left, right, foot, top] = sides;
    const room = { left, right, foot, top };
    const { at } = boxInRoom(seen, room, boxShape(seen, room, holds));
    for (const [corner, [x, y]] of corners) {
      const [ourX, ourY] = at(...corner);
      expect(Math.abs(ourX - x), `${corner} across`).toBeLessThan(NEAR);
      expect(Math.abs(ourY - y), `${corner} up`).toBeLessThan(NEAR);
    }
  });

  it('has its first series in front, and leans back to the right as it is turned', () => {
    const { at, eye } = boxInRoom(view({ rotX: 30, rotY: 20 }), ROOM, CUBE);
    expect(at(0, 0, 1)[0]).toBeGreaterThan(at(0, 0, 0)[0]);
    expect(at(0, 0, 1)[1]).toBeGreaterThan(at(0, 0, 0)[1]);
    expect(eye[0]).toBeGreaterThan(1);
    expect(eye[1]).toBeGreaterThan(1);
    expect(eye[2]).toBeLessThan(0);
  });

  it('narrows into the distance by its perspective, and square to its axes not at all', () => {
    const narrowed = (more: Partial<ChartView3D>): number => {
      const { at } = boxInRoom(view({ rotX: 10, ...more }), ROOM, CUBE);
      const width = (z: number): number => at(1, 0, z)[0] - at(0, 0, z)[0];
      return width(1) / width(0);
    };
    expect(narrowed({ perspective: 60 })).toBeLessThan(0.85);
    expect(narrowed({ perspective: 120 })).toBeLessThan(narrowed({ perspective: 60 }));
    expect(narrowed({})).toBeCloseTo(1, 4);
    expect(narrowed({ perspective: 60, rightAngles: true })).toBeCloseTo(1, 9);
  });

  it('is looked at from outside, however wide its angle, and stays in its room', () => {
    for (const perspective of [0, 30, 120, 240]) {
      for (const rotY of [0, 75, 160, 290]) {
        const { at } = boxInRoom(view({ rotX: 15, rotY, perspective }), ROOM, CUBE);
        const { left, right, foot, top } = outlineOf(at);
        for (const side of [left, foot]) expect(side).toBeGreaterThanOrEqual(-0.01);
        for (const side of [right, top]) expect(side).toBeLessThanOrEqual(100.01);
        expect(Math.max(right - left, top - foot)).toBeGreaterThan(90);
      }
    }
  });

  it('fills a rectangle its author gave the plot', () => {
    for (const seen of [
      view({ rotX: 15, rotY: 20, rightAngles: true }),
      view({ perspective: 30 }),
    ]) {
      const { at } = boxInRoom(seen, ROOM, { height: 0.5, depth: 0.5 }, true);
      const { left, right } = outlineOf(at);
      expect(left).toBeCloseTo(0, 1);
      expect(right).toBeCloseTo(100, 1);
    }
  });
});

describe('the light on a surface', () => {
  /** A square that rises by so much from left to right and from front to back. */
  const slope = (right: number, back: number): Array<Corner> => [
    [0, 0, 0],
    [1, right, 0],
    [1, right + back, 1],
    [0, back, 1],
  ];
  const above = view({ rotX: 90 });

  it('comes from the right and from over it, and leaves 0.4 of its colour where none falls', () => {
    // Seen from above, up on the page is into the box: what falls away there faces the light.
    expect(lightOn(above, slope(1, 1))).toBeCloseTo(0.4, 2);
    expect(lightOn(above, slope(0, 0))).toBeCloseTo(0.835, 2);
    // Excel prints 1.16, 0.70 and 0.93 of three facets of ch3's contours.
    expect(
      lightOn(above, [
        [0, 0, 0],
        [1, -0.754, 0],
        [1, -1.646, 1],
      ]),
    ).toBeCloseTo(1.16, 1);
    expect(
      lightOn(above, [
        [0, 0, 0],
        [1, -0.381, 0],
        [1, 0.155, 1],
      ]),
    ).toBeCloseTo(0.7, 1);
    expect(
      lightOn(above, [
        [0, 0, 0],
        [1, -0.759, 0],
        [1, -0.582, 1],
      ]),
    ).toBeCloseTo(0.93, 1);
  });

  it('stands still while the box is turned under it, but for one whose axes stay square', () => {
    const lit = (more: Partial<ChartView3D>): number => lightOn(view(more), slope(-0.5, 0.5));
    expect(lit({ rotX: 15, rotY: 20 })).not.toBeCloseTo(lit({ rotX: 15, rotY: 80 }), 2);
    const square = { rotX: 15, rightAngles: true } as const;
    expect(lit({ ...square, rotY: 20 })).toBe(lit({ ...square, rotY: 80 }));
    expect(lit({ ...square, rotY: 20 })).toBe(lit({}));
  });
});
