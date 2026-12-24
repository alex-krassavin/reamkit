// The box a 3-D chart stands in: how large it is in the room its labels leave it, how
// far off the eye that sees it stands, and where each of its points is on the page. As
// Excel for Mac 16.118 prints 99 charts of our probes ch3, ch7b, ch13, ch18 and ch19: the
// ends of their axes stand within 1.8 pt of these rules, most within 0.4.

import type { Chart, ChartView3D } from '@/core/document-model';

/** A rectangle in a chart, y up. */
export interface PlotRoom {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly foot: number;
}

/** A box's height and its depth, for a width of 1. */
export interface BoxShape {
  readonly height: number;
  readonly depth: number;
}

/** Where a point of a box is on the page, each way from 0 to 1. */
export type BoxPlace = (x: number, y: number, z: number) => readonly [number, number];

/** How a box is seen. */
export interface SeenBox {
  readonly at: BoxPlace;
  /** Where the eye is, in the same measure; far off, a million of it away. */
  readonly eye: readonly [x: number, y: number, z: number];
}

/** How much of the room the outline of a box fills that is seen in perspective. */
const FILLED = 0.972;
/** What one whose axes stay square leaves of the room's width and of its height, and how far off its middle it stands, against the way its depth runs, in points. */
const SQUARE = { across: 4.8, up: 2.7, dx: -0.7, dy: -0.4 } as const;
/** How much of the room's height the eye takes in, at a quarter of `c:perspective` over the middle and under it. */
const SIGHT = 0.985;
/** How far off an eye without a perspective stands. */
const FAR_OFF = 1e6;
/** The least there is between the eye and the nearest corner, as a share of the way to the middle. */
const LEAST_WAY = 0.2;
/** How often a box in perspective is fitted, at the most: it changes its shape as it grows. */
const FITTINGS = 60;

/**
 * A box as large as its room allows, seen as a view says. Its first series stands in front,
 * and a turn to the right shows its left side.
 *
 * @param view  §21.2.2.228 — its angles, and whether its axes stay square.
 * @param room  What the chart leaves it.
 * @param shape Its height and depth.
 */
export function boxInRoom(view: ChartView3D, room: PlotRoom, shape: BoxShape): SeenBox {
  const { sinX, cosX, sinY, cosY } = sinesOf(view);
  const [roomW, roomH] = [Math.max(1, room.right - room.left), Math.max(1, room.top - room.foot)];
  const middle = [(room.left + room.right) / 2, (room.foot + room.top) / 2] as const;
  const { height: h, depth: d } = shape;
  const eyeAt = (x: number, y: number, z: number): SeenBox['eye'] => [
    0.5 + x,
    0.5 + y / h,
    0.5 + z / d,
  ];
  if (view.rightAngles) {
    const flat: BoxPlace = (x, y, z) => [
      x - 0.5 + (z - 0.5) * d * sinY,
      (y - 0.5) * h + (z - 0.5) * d * sinX,
    ];
    const seen = outlineOf(flat);
    const { across, up, ...off } = SQUARE;
    const [dx, dy] = [off.dx * Math.sign(sinY), off.dy * Math.sign(sinX)];
    const scale = Math.min(
      Math.max(1, roomW - across) / (seen.right - seen.left),
      Math.max(1, roomH - up) / (seen.top - seen.foot),
    );
    return {
      at: (x, y, z) => {
        const [px, py] = flat(x, y, z);
        return [middle[0] + dx + px * scale, middle[1] + dy + py * scale];
      },
      eye: eyeAt(FAR_OFF * sinY, FAR_OFF * sinX, -FAR_OFF),
    };
  }
  const quarter = Math.tan((view.perspective * Math.PI) / 720);
  const lawful = quarter > 0 ? (roomH * SIGHT) / 2 / quarter : Infinity;
  // Turned and tilted, and how far behind its middle each point then is.
  const turned = (x: number, y: number, z: number): readonly [number, number, number] => {
    const [bx, by, bz] = [x - 0.5, (y - 0.5) * h, (z - 0.5) * d];
    const deep = bz * cosY - bx * sinY;
    return [bx * cosY + bz * sinY, by * cosX + deep * sinX, deep * cosX - by * sinX];
  };
  const nearest = -Math.min(...CORNERS.map((corner) => turned(...corner)[2]));
  let [scale, dx, dy] = [roomW, 0, 0];
  let away = lawful;
  const placed = (): BoxPlace => {
    const [s, tx, ty, eye] = [scale, dx, dy, away];
    return (x, y, z) => {
      const [px, py, behind] = turned(x, y, z);
      const near = eye === Infinity ? 1 : eye / (eye + behind * s);
      return [middle[0] + (px * s + tx) * near, middle[1] + (py * s + ty) * near];
    };
  };
  for (let i = 0; i < FITTINGS; i++) {
    // Never inside the box, however wide the angle.
    away = Math.max(lawful, (nearest * scale) / (1 - LEAST_WAY));
    const seen = outlineOf(placed());
    const by = Math.min(
      (roomW * FILLED) / (seen.right - seen.left),
      (roomH * FILLED) / (seen.top - seen.foot),
    );
    const [offX, offY] = [
      middle[0] - (seen.left + seen.right) / 2,
      middle[1] - (seen.foot + seen.top) / 2,
    ];
    if (Math.abs(by - 1) < 1e-7 && Math.hypot(offX, offY) < 1e-5) break;
    // What is near is moved by more than it is told to, so a wide angle goes in smaller steps.
    const step = away === Infinity ? 1 : 1 - (nearest * scale) / away;
    scale *= by ** (0.8 * step);
    dx += offX * step;
    dy += offY * step;
  }
  // Its own middle stands where it would if the outline filled the room both ways.
  const fitted = placed();
  const seen = outlineOf(fitted);
  const own = fitted(0.5, 0.5, 0.5);
  const moreX = roomW / (seen.right - seen.left) - 1 / FILLED;
  const moreY = roomH / (seen.top - seen.foot) - 1 / FILLED;
  const [offX, offY] = [(own[0] - middle[0]) * moreX, (own[1] - middle[1]) * moreY];
  // The eye, which sees straight ahead the point of the page it was moved over, turned back.
  const [px, py, ahead] = [-dx / scale, -dy / scale, -Math.min(FAR_OFF, away / scale)];
  const deep = py * sinX + ahead * cosX;
  return {
    at: (x, y, z) => {
      const [atX, atY] = fitted(x, y, z);
      return [atX + offX, atY + offY];
    },
    eye: eyeAt(px * cosY - deep * sinY, py * cosX - ahead * sinX, px * sinY + deep * cosY),
  };
}

/** How far each point of a box's depth moves across the page and up it, and what is left of the rest. */
export function sinesOf({ rotX, rotY }: Pick<ChartView3D, 'rotX' | 'rotY'>): {
  readonly sinX: number;
  readonly cosX: number;
  readonly sinY: number;
  readonly cosY: number;
} {
  const rad = Math.PI / 180;
  return {
    sinX: Math.sin(rotX * rad),
    cosX: Math.cos(rotX * rad),
    sinY: Math.sin(rotY * rad),
    cosY: Math.cos(rotY * rad),
  };
}

const ENDS = [0, 1] as const;
const CORNERS: ReadonlyArray<readonly [number, number, number]> = ENDS.flatMap((x) =>
  ENDS.flatMap((y) => ENDS.map((z) => [x, y, z] as const)),
);

/** The rectangle round a box as it is seen. */
export const outlineOf = (at: BoxPlace): PlotRoom =>
  boundsOf(CORNERS.map((corner) => at(...corner)));

/** The rectangle round so many points. */
export function boundsOf(points: ReadonlyArray<readonly [number, number]>): PlotRoom {
  const xs = points.map(([x]) => x);
  const ys = points.map(([, y]) => y);
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    top: Math.max(...ys),
    foot: Math.min(...ys),
  };
}

/**
 * The height and the depth of a 3-D chart's box.
 *
 * The box is as high to its width as its room is, or as `c:hPercent` says; one whose series
 * stand one behind another is lower, about halfway to the share its series are of its
 * categories. Such a box is as
 * deep as its series would be wide as categories; another as its bars are thick, with the room
 * before and behind them. `c:depthPercent` is a share of that depth.
 *
 * @param view    §21.2.2.228 — its height and its depth, in percent.
 * @param room    What the chart leaves it.
 * @param columns How many categories it has.
 * @param slots   How many of their widths it is wide: one less where the first and the last stand on its ends.
 * @param rows    How many series stand one behind another; absent, they share one row.
 * @param thick   How deep that one row is, as a share of a category's width.
 * @param lying   Whether the categories run up the box, their bars lying in it.
 */
export function boxShape(
  view: Pick<ChartView3D, 'heightPercent' | 'depthPercent'>,
  room: PlotRoom,
  {
    columns,
    slots = columns,
    rows,
    thick = 1,
    lying = false,
  }: {
    columns: number;
    slots?: number;
    rows?: number | undefined;
    thick?: number;
    lying?: boolean;
  },
): BoxShape {
  const cats = Math.max(1, columns);
  const ratio = Math.max(1, room.top - room.foot) / Math.max(1, room.right - room.left);
  const stated = view.heightPercent === undefined ? ratio : view.heightPercent / 100;
  const lower = (rows === undefined ? slots : Math.max(1, Math.floor((rows + slots) / 2))) / cats;
  const height = stated * lower;
  const deep = ((rows ?? thick) / cats) * (view.depthPercent / 100) * (lying ? height : 1);
  return { height, depth: Math.min(50, Math.max(0.001, deep)) };
}

/** The light on a surface, from the right, from above and from before it, and the highlight halfway to the eye. */
const LIGHT = unit([1, 1, -1]);
const HALFWAY = unit([LIGHT[0], LIGHT[1], LIGHT[2] - 1]);
/** How much of its colour a surface shows unlit, how much more facing the light, and how bright its highlight is. */
const SHINE = { unlit: 0.4, lit: 0.74, highlight: 0.36, sharpness: 32 } as const;

type Vector = readonly [number, number, number];

function unit([x, y, z]: Vector): Vector {
  const length = Math.hypot(x, y, z) || 1;
  return [x / length, y / length, z / length];
}

/**
 * How bright a surface is where it lies as a polygon in its box does, as a share of its
 * colour: from 0.4 to 1.5. The light stands still while the box is turned under it, but one
 * whose axes stay square is lit as though it were not turned. Of 142 facets that Excel for
 * Mac 16.118 prints of our probe ch3 half are within 0.004 of it, nine in ten within 0.018.
 *
 * @param view   How the box is seen.
 * @param points The polygon, in the box' own measure: its width 1, the rest in proportion.
 */
export function lightOn(view: ChartView3D, points: ReadonlyArray<Vector>): number {
  // The polygon's normal, on its upper side.
  let normal: [number, number, number] = [0, 0, 0];
  points.forEach(([x0, y0, z0], i) => {
    const [x1, y1, z1] = points[(i + 1) % points.length]!;
    normal[0] += (y0 - y1) * (z0 + z1);
    normal[1] += (z0 - z1) * (x0 + x1);
    normal[2] += (x0 - x1) * (y0 + y1);
  });
  if (normal[1] < 0) normal = [-normal[0], -normal[1], -normal[2]];
  const { sinX, cosX, sinY, cosY } = view.rightAngles
    ? { sinX: 0, cosX: 1, sinY: 0, cosY: 1 }
    : sinesOf(view);
  const [nx, ny, nz] = unit(normal);
  const deep = nz * cosY - nx * sinY;
  const seen: Vector = [nx * cosY + nz * sinY, ny * cosX + deep * sinX, deep * cosX - ny * sinX];
  const along = (to: Vector): number =>
    Math.max(0, seen[0] * to[0] + seen[1] * to[1] + seen[2] * to[2]);
  const { unlit, lit, highlight, sharpness } = SHINE;
  return unlit + lit * along(LIGHT) + highlight * along(HALFWAY) ** sharpness;
}

type Stacking = Pick<Chart, 'type' | 'bar3D' | 'layers3D' | 'grouping'>;

/** Whether the series of a chart of bars, lines or areas in space stand one behind another. */
export function standsBehind({ type, bar3D, layers3D, grouping }: Stacking): boolean {
  if (layers3D) return type === 'line' || (grouping !== 'stacked' && grouping !== 'percentStacked');
  return bar3D !== undefined && grouping === 'standard';
}

/**
 * How a chart of bars, lines or areas in space is drawn: `deep`, as its view shows it, or, with
 * a table under it, categories in groups or series of other kinds or on other axes, `plain`,
 * its bars at right angles and side by side, its lines and areas flat; absent, it is one of
 * bars that stand so anyway, or no such chart.
 */
export function depthDrawn(
  chart: Stacking & Pick<Chart, 'dataTable' | 'categoryGroups' | 'series'>,
): 'deep' | 'plain' | undefined {
  if (!chart.layers3D && chart.bar3D?.perspective === undefined && !standsBehind(chart))
    return undefined;
  const alone =
    !chart.dataTable &&
    !chart.categoryGroups?.length &&
    chart.series.every((s) => (s.type ?? chart.type) === chart.type && !s.secondaryAxis);
  return alone ? 'deep' : 'plain';
}
