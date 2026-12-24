// §21.2.2.204 `c:surfaceChart`, §21.2.2.203 `c:surface3DChart` and [MS-XLS] Surf —
// a sheet over a grid of values, in the colours of the bands they lie in.

import { describe, expect, it } from 'vitest';

import { rec } from './fixtures/build-xls';
import { chartFaults } from './fixtures/chart-schema';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Chart } from '@/core/document-model';
import type { ChartPolygon, ChartScene } from '@/core/drawingml/chart-geometry';
import type { SheetCell, SheetPiece } from '@/core/drawingml/chart-surface';
import { boxInRoom } from '@/core/drawingml/chart-box';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import {
  backToFront,
  bandOf,
  cutByBand,
  meshLines,
  sheetCells,
} from '@/core/drawingml/chart-surface';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { Ream } from '@/index';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
/** A hill: three series, the first in front, over four categories. */
const HILL = [
  [1, 3, 5, 2],
  [4, 12, 19, 6],
  [2, 7, 9, 3],
];
/** A colour a band, told apart in any light by the channels that have something in them. */
const COLORS = ['800000', '008000', '000080', '808000'];
const channelsOf = (hex: string): string =>
  (hex.match(/../g) ?? []).map((channel) => (channel === '00' ? '0' : '1')).join('');
const bandOfColor = (hex: string | undefined): number =>
  COLORS.findIndex((own) => hex !== undefined && channelsOf(own) === channelsOf(hex));
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const BANDS = `<c:bandFmts>${COLORS.map(
  (hex, i) => `<c:bandFmt><c:idx val="${i}"/><c:spPr>${solid(hex)}</c:spPr></c:bandFmt>`,
).join('')}</c:bandFmts>`;
const FROM_ABOVE = '<c:rotX val="90"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/>';
const TILTED = '<c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/><c:perspective val="30"/>';

interface Parts {
  readonly tag?: string;
  readonly view?: string;
  readonly rows?: ReadonlyArray<ReadonlyArray<number>>;
  readonly head?: string;
  readonly bands?: string;
  readonly legend?: string;
  readonly valAx?: string;
  readonly valText?: string;
  readonly serAx?: string;
  readonly chartMore?: string;
}
const xmlOf = ({
  tag = 'surfaceChart',
  view = tag === 'surfaceChart' ? FROM_ABOVE : TILTED,
  rows = HILL,
  head = '',
  bands = BANDS,
  legend = '',
  valAx = '<c:majorUnit val="5"/>',
  valText = '',
  serAx = '',
  chartMore = '',
}: Parts = {}): string =>
  `<c:chartSpace ${NS}><c:chart><c:view3D>${view}</c:view3D>${chartMore}<c:plotArea><c:${tag}>${head}${rows
    .map(
      (row, i) =>
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>North ${i}</c:v></c:tx>` +
        `<c:cat><c:strLit>${points(row.map((_, c) => 'ABCDEFGH'[c]!))}</c:strLit></c:cat>` +
        `<c:val><c:numLit>${points(row)}</c:numLit></c:val></c:ser>`,
    )
    .join('')}${bands}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:${tag}>` +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:crossAx val="2"/></c:catAx>' +
  `<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${valText}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:crossAx val="1"/>${valAx}</c:valAx>` +
  `<c:serAx><c:axId val="3"/>${serAx || '<c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="none"/>'}<c:crossAx val="1"/></c:serAx>` +
  `</c:plotArea>${legend}</c:chart></c:chartSpace>`;
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
const measure = (text: string, sizePt: number): number => text.length * sizePt * 0.5;
const drawn = (chart: Chart, w = 400, h = 300): ChartScene =>
  buildChartScene(chart, w, h, measure)!;
const sceneOf = (...args: Parameters<typeof xmlOf>): ChartScene => drawn(read(xmlOf(...args)));
const labelOf = (scene: ChartScene, text: string) => scene.labels.find((l) => l.text === text)!;

type Ring = ChartPolygon['points'];
const areaOf = (ring: Ring): number =>
  ring.reduce((sum, [x, y], i) => {
    const [nx, ny] = ring[(i + 1) % ring.length]!;
    return sum + (x * ny - nx * y) / 2;
  }, 0);
const isInside = ({ points: ring }: ChartPolygon, x: number, y: number): boolean =>
  ring.filter(([ax, ay], i) => {
    const [bx, by] = ring[(i + 1) % ring.length]!;
    return ay <= y !== by <= y && ax + ((y - ay) / (by - ay)) * (bx - ax) > x;
  }).length %
    2 ===
  1;
/** What band is seen at a point: that of the last of the polygons it is in. */
const bandAt = (scene: ChartScene, x: number, y: number): number =>
  bandOfColor(scene.polygons?.filter((p) => p.fillHex && isInside(p, x, y)).at(-1)?.fillHex);
const boundsOf = (rings: ReadonlyArray<Ring>) => {
  const all = rings.flat();
  const xs = all.map(([x]) => x);
  const ys = all.map(([, y]) => y);
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    foot: Math.min(...ys),
    top: Math.max(...ys),
  };
};

const piecesIn = (cells: ReadonlyArray<SheetCell>): ReadonlyArray<SheetPiece> =>
  cells.flatMap((cell) => cell.faces.flatMap((face) => face.pieces));

describe('a sheet over a grid of values', () => {
  const LEVELS = [0, 5, 10, 15, 20];
  const own = (rows: ReadonlyArray<ReadonlyArray<number>>, most = 1e6) =>
    sheetCells(rows, rows[0]!.length, LEVELS, most);

  it('has each value in the band whose foot it stands on or over, the last at the top', () => {
    expect([0, 4.9, 5, 14.9, 15, 20].map((v) => bandOf(v, LEVELS))).toEqual([0, 0, 1, 2, 3, 3]);
  });

  it('covers its whole floor, cut along the major units', () => {
    const area = new Map<number, number>();
    for (const { band, points: ring } of piecesIn(own(HILL))) {
      for (const [, v] of ring) {
        expect(v).toBeGreaterThanOrEqual(LEVELS[band]! - 1e-9);
        expect(v).toBeLessThanOrEqual(LEVELS[band + 1]! + 1e-9);
      }
      const flat = ring.map(([x, , z]): readonly [number, number] => [x, z]);
      area.set(band, (area.get(band) ?? 0) + areaOf(flat));
    }
    expect([...area.keys()].sort()).toEqual([0, 1, 2, 3]);
    expect([...area.values()].reduce((a, b) => a + b)).toBeCloseTo(1, 9);
  });

  it('is folded between the two corners that are higher together', () => {
    // As Excel for Mac 16.118 prints our probe ch3: a ridge there, never a valley.
    const foldOf = (rows: ReadonlyArray<ReadonlyArray<number>>): Array<string> => {
      const [first, second] = own(rows)[0]!.faces;
      return first!.corners
        .filter((corner) => second!.corners.includes(corner))
        .map(([x, , z]) => `${x}${z}`)
        .sort();
    };
    const across = [
      [0, 10],
      [10, 0],
    ];
    expect(foldOf(across)).toEqual(['01', '10']);
    expect(foldOf([...across].reverse())).toEqual(['00', '11']);
  });

  it('has the line round each band in the band under it', () => {
    const contours = own(HILL).flatMap((cell) => cell.faces.flatMap((face) => face.contours));
    expect(contours.length).toBeGreaterThan(0);
    for (const { band, from, to } of contours) {
      expect(from[1]).toBeCloseTo(LEVELS[band + 1]!, 9);
      expect(to[1]).toBeCloseTo(LEVELS[band + 1]!, 9);
    }
  });

  it('is drawn coarser past so many pieces, its last row and column still at its edges', () => {
    const large = Array.from({ length: 90 }, (_, r) =>
      Array.from({ length: 90 }, (_c, c) => 10 + 9 * Math.sin(r / 5) * Math.cos(c / 5)),
    );
    const whole = own(large);
    const coarse = own(large, 5000);
    expect(coarse.length).toBeLessThan(whole.length / 2);
    expect(piecesIn(coarse).length).toBeLessThan(10_000);
    expect(coarse.at(-1)!.corners[2][0]).toBe(1);
    expect(coarse.at(-1)!.corners[2][2]).toBe(1);
  });

  it('has its lines cut where the bands change, each of the grid once', () => {
    const cut = cutByBand([0, 12, 0], [1, 2, 0], LEVELS);
    expect(cut.map((l) => l.band)).toEqual([0, 1, 2]);
    expect(cut[0]!.from).toEqual([1, 2, 0]);
    expect(cut[2]!.to).toEqual([0, 12, 0]);
    // Three rows of three sides, and four columns of two.
    const level = HILL.map((row) => row.map(() => 1));
    expect(meshLines(own(level), LEVELS)).toHaveLength(3 * 3 + 4 * 2);
  });
});

describe('a surface as it is seen', () => {
  const eyeOf = (rotY: number, perspective = 0) =>
    boxInRoom(
      { rotX: 20, rotY, depthPercent: 100, perspective },
      { left: 0, right: 100, foot: 0, top: 100 },
      { height: 1, depth: 1 },
    ).eye;

  it('has the nearer half of each fold painted last', () => {
    const cells = sheetCells(
      [
        [0, 10],
        [10, 0],
      ],
      2,
      [0, 5, 10],
      1e6,
    );
    for (const rotY of [20, 110, 200, 290]) {
      const [{ faces }] = backToFront(cells, eyeOf(rotY), 2, 2) as [
        ReturnType<typeof backToFront>[number],
      ];
      const [far, near] = faces.map(({ corners }) => {
        const [x, z] = [0, 2].map((k) => corners.reduce((sum, p) => sum + p[k]!, 0) / 3);
        const angle = (rotY * Math.PI) / 180;
        return z! * Math.cos(angle) - x! * Math.sin(angle);
      });
      expect(near, `${rotY}`).toBeLessThan(far!);
    }
  });

  it('is painted from the far cells to the near, whichever way it is turned', () => {
    const cells = sheetCells(
      HILL.map((row) => row.map(() => 1)),
      4,
      [0, 5],
      1e6,
    );
    const order = (rotY: number, perspective = 0): Array<string> => {
      return backToFront(cells, eyeOf(rotY, perspective), 4, 3).map(
        ({ cell }) => `${Math.round(cell.corners[0][0] * 3)}${Math.round(cell.corners[0][2] * 2)}`,
      );
    };
    // By column and row: the last row behind and the first column behind.
    expect(order(20)[0]).toBe('01');
    expect(order(20).at(-1)).toBe('20');
    expect(order(200)[0]).toBe('20');
    expect(order(200).at(-1)).toBe('01');
    // Looked at from straight before it and near by, the middle column is the nearest.
    expect(order(0, 60).at(-1)).toBe('10');
  });
});

describe('a surface seen from above', () => {
  it('fills its plot, its categories along the foot and its series up the right', () => {
    const scene = sceneOf();
    const box = boundsOf(scene.polygons!.map((p) => p.points));
    const area = scene.polygons!.reduce((sum, p) => sum + Math.abs(areaOf(p.points)), 0);
    expect(area).toBeCloseTo((box.right - box.left) * (box.top - box.foot), 3);
    expect(labelOf(scene, 'A').x).toBeCloseTo(box.left, 6);
    expect(labelOf(scene, 'D').x).toBeCloseTo(box.right, 6);
    expect(labelOf(scene, 'A').y).toBeLessThan(box.foot);
    const [front, , back] = [0, 1, 2].map((i) => labelOf(scene, `North ${i}`));
    expect(front!.x).toBeGreaterThan(box.right);
    expect(Math.abs(front!.y - box.foot)).toBeLessThan(6);
    expect(Math.abs(back!.y - box.top)).toBeLessThan(6);
    expect((box.top - box.foot) / (box.right - box.left)).toBeCloseTo(3 / 4, 6);
    expect(box.right - box.left).toBeGreaterThan(280);
    // Its values have no axis to stand at.
    expect(scene.labels.map((l) => l.text)).not.toContain('5');
  });

  it('shows each place in the colour of the band its value lies in', () => {
    const scene = sceneOf();
    const box = boundsOf(scene.polygons!.map((p) => p.points));
    const at = (column: number, row: number): number =>
      bandAt(
        scene,
        box.left + ((box.right - box.left) * (column + 0.001)) / 3,
        box.foot + ((box.top - box.foot) * (row + 0.001)) / 2,
      );
    expect(at(0, 0)).toBe(0);
    expect(at(1, 1)).toBe(2);
    expect(at(2, 1)).toBe(3);
    expect(at(2, 1.95)).toBe(1);
  });

  it('names its bands in the legend, the highest on top, and in a row from the lowest', () => {
    const legend = (pos: string): string =>
      `<c:legend><c:legendPos val="${pos}"/><c:overlay val="0"/></c:legend>`;
    const names = (pos: string): Array<string> =>
      sceneOf({ legend: legend(pos) })
        .labels.filter((l) => /^\d+-\d+$/.test(l.text))
        .sort((a, b) => a.x - b.x || b.y - a.y)
        .map((l) => l.text);
    expect(names('r')).toEqual(['15-20', '10-15', '5-10', '0-5']);
    expect(names('b')).toEqual(['0-5', '5-10', '10-15', '15-20']);
    const keys = sceneOf({ legend: legend('r') }).rects.map((r) => r.fillHex);
    expect(keys).toEqual([...COLORS].reverse());
  });

  it('writes the bands in the format of its axis, down to an end its author fixed', () => {
    const scene = sceneOf({
      valText: '<c:numFmt formatCode="0.0&quot; m&quot;" sourceLinked="0"/>',
      valAx: '<c:majorUnit val="8"/>',
      legend: '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>',
    });
    expect(scene.labels.map((l) => l.text)).toContain('0.0 m-8.0 m');
    const fixed = read(
      xmlOf({ legend: '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' }),
    );
    const names = drawn({ ...fixed, valAxisMin: 0, valAxisMax: 12 }).labels.map((l) => l.text);
    expect(names).toEqual(expect.arrayContaining(['0-5', '5-10', '10-12']));
    expect(names).not.toContain('10-15');
  });

  it('takes the turn of the series colours where a band states none', () => {
    const chart = { ...read(xmlOf({ bands: '' })), seriesColorCycle: COLORS.slice(0, 2) };
    const bands = new Set(drawn(chart).polygons!.map((p) => bandOfColor(p.fillHex)));
    expect([...bands].sort()).toEqual([0, 1]);
  });

  it('is its grid and its contours as a wireframe, each line in the colour of the band under it', () => {
    const scene = sceneOf({ head: '<c:wireframe val="1"/>' });
    expect(scene.polygons).toEqual([]);
    const colors = new Set(scene.polylines.map((l) => l.strokeHex));
    expect(COLORS.every((c) => colors.has(c))).toBe(true);
    // The round of a level surface is its outline: no contour is on a floor.
    const flat = sceneOf({
      head: '<c:wireframe val="1"/>',
      rows: [
        [1, 1],
        [1, 1],
      ],
    });
    expect(new Set(flat.polylines.map((l) => l.strokeHex)).has(COLORS[0]!)).toBe(true);
  });

  it('runs its series the other way where their axis does, and names none of a deleted one', () => {
    const turned = sceneOf({
      serAx:
        '<c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>',
    });
    expect(labelOf(turned, 'North 0').y).toBeGreaterThan(labelOf(turned, 'North 2').y);
    const box = boundsOf(turned.polygons!.map((p) => p.points));
    expect(bandAt(turned, box.left + 1, box.top - 1)).toBe(0);
    const bare = sceneOf({ serAx: '<c:delete val="1"/><c:axPos val="b"/>' });
    expect(bare.labels.map((l) => l.text)).toEqual(['A', 'B', 'C', 'D']);
  });

  it('has nothing to lay over one series, and keeps its axes', () => {
    const scene = sceneOf({ rows: [[1, 2, 3]] });
    expect(scene.polygons).toEqual([]);
    expect(scene.labels.map((l) => l.text)).toEqual(expect.arrayContaining(['A', 'North 0']));
    for (const { x, y } of scene.labels) expect(Number.isFinite(x + y)).toBe(true);
  });
});

describe('a surface seen from the side', () => {
  const tilted = { tag: 'surface3DChart' };

  it('has its values up the left, its categories along the front and its series beside them', () => {
    const scene = sceneOf(tilted);
    const [zero, twenty] = [labelOf(scene, '0'), labelOf(scene, '20')];
    expect(twenty.y).toBeGreaterThan(zero.y + 100);
    expect(zero.align).toBe('right');
    const [a, d] = [labelOf(scene, 'A'), labelOf(scene, 'D')];
    expect(a.x).toBeGreaterThan(zero.x);
    expect(d.x).toBeGreaterThan(a.x);
    expect(a.y).toBeLessThan(zero.y);
    const [front, back] = [labelOf(scene, 'North 0'), labelOf(scene, 'North 2')];
    expect(back.x).toBeGreaterThan(front.x);
    expect(back.y).toBeGreaterThan(front.y);
    expect(front.x).toBeGreaterThan(a.x);
  });

  it('stands inside its chart with all it is labelled with', () => {
    for (const rotY of [0, 20, 90, 130, 170, 250, 340]) {
      for (const square of [0, 1]) {
        const view = `<c:rotX val="25"/><c:rotY val="${rotY}"/><c:rAngAx val="${square}"/>`;
        const scene = sceneOf({ ...tilted, view });
        const box = boundsOf([
          ...scene.polygons!.map((p) => p.points),
          ...scene.gridlines!.map((g) => g.points),
          ...scene.labels.map((l): Ring => {
            const width = measure(l.text, l.sizePt);
            const from =
              l.align === 'left' ? l.x : l.align === 'right' ? l.x - width : l.x - width / 2;
            return [
              [from, l.y],
              [from + width, l.y + l.sizePt],
            ];
          }),
        ]);
        expect(box.left, `${rotY}`).toBeGreaterThanOrEqual(0);
        // The last name under an axis reaches half its width past it, as Excel has it.
        expect(box.right, `${rotY}`).toBeLessThanOrEqual(400.5);
        expect(box.foot, `${rotY}`).toBeGreaterThanOrEqual(0);
        expect(box.top, `${rotY}`).toBeLessThanOrEqual(300);
        expect(Math.max(box.right - box.left, box.top - box.foot)).toBeGreaterThan(200);
      }
    }
  });

  it('hides what stands behind it', () => {
    // A wall in front of a pit: from the front only the wall is seen.
    const rows = [
      [18, 18, 18],
      [1, 1, 1],
      [1, 1, 1],
    ];
    const view = '<c:rotX val="5"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/>';
    const scene = sceneOf({ ...tilted, rows, view });
    const fronts = scene.polygons!.filter((p) => bandOfColor(p.fillHex) === 1);
    const { left, right, foot, top } = boundsOf(fronts.map((p) => p.points));
    expect(bandAt(scene, (left + right) / 2, (foot + top) / 2)).toBe(1);
  });

  it('is named nowhere along its foot from below, nor up an axis seen end on', () => {
    const view = (x: number): string => `<c:rotX val="${x}"/><c:rotY val="20"/><c:rAngAx val="0"/>`;
    const below = sceneOf({ ...tilted, view: view(-20) }).labels.map((l) => l.text);
    expect(below).toContain('20');
    expect(below).not.toContain('A');
    const above = sceneOf({ ...tilted, view: view(90) }).labels.map((l) => l.text);
    expect(above).toContain('A');
    expect(above).not.toContain('20');
  });

  it('is as high as its author said, and as deep', () => {
    const shape = (more: string): number => {
      const view = `<c:rotX val="0"/>${more}<c:rotY val="0"/><c:rAngAx val="1"/>`;
      const { left, right, foot, top } = boundsOf(
        sceneOf({ ...tilted, view }).gridlines!.map((g) => g.points),
      );
      return (top - foot) / (right - left);
    };
    // Lower by three quarters: half the sum of three series and four categories, over four.
    expect(shape('<c:hPercent val="100"/>')).toBeCloseTo(0.75, 6);
    expect(shape('<c:hPercent val="40"/>')).toBeCloseTo(0.3, 6);
    const deep = (percent: number): number => {
      const view = `<c:rotX val="90"/><c:rotY val="0"/><c:depthPercent val="${percent}"/><c:rAngAx val="0"/><c:perspective val="0"/>`;
      const { left, right, foot, top } = boundsOf(
        sceneOf({ ...tilted, view }).polygons!.map((p) => p.points),
      );
      return (top - foot) / (right - left);
    };
    // As deep as three series would be wide among the four categories.
    expect(deep(100)).toBeCloseTo(3 / 4, 6);
    expect(deep(50)).toBeCloseTo(3 / 8, 6);
  });

  it('has its grid and its contours as a wireframe', () => {
    const scene = sceneOf({ ...tilted, head: '<c:wireframe/>' });
    expect(scene.polygons).toEqual([]);
    const colors = new Set(scene.polylines.map((l) => l.strokeHex));
    expect(COLORS.every((c) => colors.has(c))).toBe(true);
  });

  it('is lit from the right, one colour for each of its flat pieces', () => {
    // A ridge along the series: its left side is in the shade, its right side in the light.
    const rows = [
      [1, 4, 1],
      [1, 4, 1],
      [1, 4, 1],
    ];
    const scene = sceneOf({ ...tilted, rows });
    const sides = scene.polygons!.filter((p) => p.fillHex);
    expect(new Set(sides.map((p) => p.fillHex)).size).toBe(2);
    const [left, right] = [sides[0]!, sides.at(-1)!].sort(
      (a, b) => a.points[0]![0] - b.points[0]![0],
    );
    const redOf = (hex: string | undefined): number => parseInt(hex!.slice(0, 2), 16);
    expect(redOf(left!.fillHex)).toBeLessThan(0x80 * 0.7);
    expect(redOf(right!.fillHex)).toBeGreaterThan(0x80);
    expect(read(xmlOf(tilted)).undrawn).toBeUndefined();
  });
});

describe('a surface chart that is written again', () => {
  const FULL =
    '<c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorGridlines><c:spPr><a:ln w="6350">' +
    `${solid('00FF00')}</a:ln></c:spPr></c:majorGridlines><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Depth</a:t></a:r></a:p></c:rich></c:tx></c:title>` +
    '<c:majorTickMark val="out"/><c:tickLblPos val="low"/><c:tickLblSkip val="2"/>';

  it('is one by the schema, and the same chart', () => {
    for (const tag of ['surfaceChart', 'surface3DChart']) {
      for (const head of ['', '<c:wireframe val="1"/>']) {
        const view =
          tag === 'surfaceChart'
            ? FROM_ABOVE
            : '<c:rotX val="35"/><c:hPercent val="60"/><c:rotY val="200"/><c:depthPercent val="150"/><c:rAngAx val="0"/><c:perspective val="40"/>';
        const chart = read(
          xmlOf({
            tag,
            head,
            view,
            serAx: FULL,
            chartMore: `<c:floor><c:thickness val="0"/><c:spPr>${solid('EEEEEE')}</c:spPr></c:floor>`,
          }),
        );
        const xml = chartSpaceXml(chart);
        expect(chartFaults(xml)).toEqual([]);
        const again = read(xml);
        expect(again.type).toBe('surface');
        expect(again.series.map((s) => s.values)).toEqual(HILL);
        expect(again.surface!.view).toEqual(chart.surface!.view);
        expect(again.surface!.wireframe).toBe(chart.surface!.wireframe);
        expect(again.surface!.seriesAxis).toMatchObject(chart.surface!.seriesAxis!);
        expect(again.floor?.fillHex).toBe('EEEEEE');
        expect(drawn(again).polygons).toEqual(drawn(chart).polygons);
      }
    }
  });

  it('states the colours of bands that had none, past one turn of them too', () => {
    const cycle = COLORS.slice(0, 3);
    const chart = {
      ...read(xmlOf({ bands: '', valAx: '<c:majorUnit val="2"/>' })),
      seriesColorCycle: cycle,
    };
    const again = read(chartSpaceXml(chart));
    expect(again.seriesColorCycle).toBeUndefined();
    expect(again.surface!.bands!.map((b) => b.fillHex)).toEqual(expect.arrayContaining(cycle));
    expect(drawn(again).polygons).toEqual(drawn(chart).polygons);
    // Ten bands of two, the fourth in the first one's colour again.
    const bands = new Set(drawn(again).polygons!.map((p) => bandOfColor(p.fillHex)));
    expect([...bands].sort()).toEqual([0, 1, 2]);
  });

  it('is written with the bands it has, however high one is numbered', () => {
    const far = `<c:bandFmts><c:bandFmt><c:idx val="4000000000"/><c:spPr>${solid('123456')}</c:spPr></c:bandFmt></c:bandFmts>`;
    const xml = chartSpaceXml(read(xmlOf({ bands: far })));
    expect(xml.match(/<c:bandFmt>/g)).toHaveLength(16);
    expect(xml).toContain('<c:idx val="4000000000"/>');
  });

  it('is read whole: its view, its bands and the axis of its series', () => {
    const { surface } = read(xmlOf({ tag: 'surface3DChart', serAx: FULL }));
    expect(surface!.view).toEqual({ rotX: 15, rotY: 20, depthPercent: 100, perspective: 30 });
    expect(surface!.bands).toEqual(COLORS.map((fillHex, idx) => ({ idx, fillHex })));
    expect(surface!.seriesAxis).toEqual({
      reversed: true,
      title: 'Depth',
      tickLabelPos: 'low',
      labelStep: 2,
      majorMark: 'out',
      gridLine: { colorHex: '00FF00', widthPt: 0.5 },
    });
  });

  it('is read within bounds, whatever its numbers say', () => {
    const view =
      '<c:rotX val="700"/><c:hPercent val="0"/><c:rotY val="-90"/><c:depthPercent val="9"/><c:rAngAx/><c:perspective val="999"/>';
    expect(read(xmlOf({ tag: 'surface3DChart', view })).surface!.view).toEqual({
      rotX: 90,
      rotY: 270,
      heightPercent: 5,
      depthPercent: 20,
      rightAngles: true,
      perspective: 240,
    });
  });
});

describe('what a surface chart prints', () => {
  it('is all named for its fonts: its series, their title and the words of its bands', () => {
    const chart = read(
      xmlOf({
        valText: '<c:numFmt formatCode="0&quot; Ω&quot;" sourceLinked="0"/>',
        legend: '<c:legend><c:overlay val="0"/></c:legend>',
        serAx:
          '<c:delete val="0"/><c:axPos val="b"/><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Qxj</a:t></a:r></a:p></c:rich></c:tx></c:title>',
      }),
    );
    const named: Array<string> = [];
    forEachChartText(chart, (text) => named.push(text));
    const known = new Set(named.join(''));
    for (const { text } of drawn(chart).labels)
      for (const ch of text) expect(known.has(ch), `${ch} of ${text}`).toBe(true);
    expect(drawn(chart).labels.map((l) => l.text)).toEqual(
      expect.arrayContaining(['Qxj', '0 Ω-5 Ω']),
    );
  });

  it('is drawn on an HTML page, each piece in its own light', async () => {
    const book = buildXlsx({ rows: [['x']], sheetChart: { chartXml: xmlOf() } });
    const html = new TextDecoder().decode(await Ream.parse(book).convert('html'));
    const fills = [...html.matchAll(/<polygon [^>]*fill="#(\w{6})"/g)].map(([, hex]) => hex!);
    expect(new Set(fills.map(bandOfColor))).toEqual(new Set([0, 1, 2, 3]));
    expect(new Set(fills).size).toBeGreaterThan(8);
  });
});

describe('the surface of an .xls chart', () => {
  const none = new Uint8Array(0);
  const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
    rec(type, data),
    rec(0x1033, none),
    ...body,
    rec(0x1034, none),
  ];
  const bytes = (...values: ReadonlyArray<number>): Uint8Array =>
    Uint8Array.from(values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]));
  const chartOf = (
    surf: number,
    more: ReadonlyArray<Uint8Array> = [],
    axes: ReadonlyArray<Uint8Array> = [],
  ): Chart => {
    const seriesAt = (row: number) =>
      block(0x1003, new Uint8Array(12), [
        rec(0x1051, Uint8Array.of(1, 2, 0, 0, 0, 0, 11, 0, 0x3b, 0, 0, row, 0, row, 0, 0, 0, 3, 0)),
      ]);
    const records = block(0x1002, new Uint8Array(16), [
      ...HILL.flatMap((_, row) => seriesAt(row)),
      ...block(0x1041, new Uint8Array(18), [
        ...axes,
        ...block(0x1014, new Uint8Array(20), [rec(0x103f, bytes(surf)), ...more]),
      ]),
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = HILL.flatMap((values, row) =>
      values.map((v, column) => ({ row, column, type: 'n' as const, rawValue: String(v) })),
    );
    return parseBiffChart(records, { cells }, [])!;
  };
  const view3D = (rotY: number, rotX: number, flags: number): Uint8Array =>
    rec(0x103a, bytes(rotY, rotX, 30, 60, 100, 150, flags));

  it('is a map without a view, or seen from right above', () => {
    for (const more of [[], [view3D(0, 90, 1)]]) {
      const chart = chartOf(1, more);
      expect(chart.type).toBe('surface');
      expect(chart.surface!.view).toBeUndefined();
      expect(chart.surface!.wireframe).toBeUndefined();
      expect(chart.undrawn).toBeUndefined();
    }
  });

  it('is seen as its Chart3d says', () => {
    const chart = chartOf(1, [view3D(20, 15, 1)]);
    expect(chart.surface!.view).toEqual({
      rotX: 15,
      rotY: 20,
      heightPercent: 60,
      depthPercent: 100,
      perspective: 30,
    });
    expect(chart.undrawn).toBeUndefined();
    // Square to its axes, as high as its room, and from below.
    expect(chartOf(1, [view3D(20, -15, 4)]).surface!.view).toEqual({
      rotX: -15,
      rotY: 20,
      depthPercent: 100,
      rightAngles: true,
      perspective: 0,
    });
  });

  it('is ruled in black over the colours of the palette, or drawn as its lines', () => {
    const filled = drawn(chartOf(1));
    // The palette's first three, each in some light: what share of its red its blue is.
    const tints = new Set(
      filled
        .polygons!.filter((p) => p.fillHex)
        .map(({ fillHex }) => {
          const [red, , blue] = fillHex!.match(/../g)!.map((channel) => parseInt(channel, 16));
          return (blue! / red!).toFixed(1);
        }),
    );
    for (const [red, blue] of [
      [0x99, 0xff],
      [0x99, 0x66],
      [0xff, 0xcc],
    ])
      expect([...tints]).toContain((blue! / red!).toFixed(1));
    expect(filled.polygons!.filter((l) => l.strokeHex === '000000').length).toBeGreaterThan(17);
    const wire = drawn(chartOf(0));
    expect(wire.polygons).toEqual([]);
    expect(wire.polylines.some((l) => l.strokeHex === '993366')).toBe(true);
  });

  it('has the axis its series stand along', () => {
    const range = rec(0x1020, bytes(1, 2, 1, 4));
    const axis = block(0x101d, bytes(2, 0, 0, 0, 0, 0, 0, 0, 0), [range]);
    const chart = chartOf(1, [], axis);
    expect(chart.surface!.seriesAxis).toMatchObject({ reversed: true });
  });
});
