// Draws the outline of a binary drawing's freeform or of a VML path, whose
// pieces are the same: lines and curves, arcs of an ellipse given by its box and
// two rays, quarters of one, and quadratic curves. A path may end and another
// begin, painted over it, and a stretch of one may be left unfilled or without a
// line.

import type { OfficeArtGeometry, OfficeArtPathCmd } from '@/core/ole/office-art';

import { arcPoint, arcToBeziers } from '@/core/arc-to-bezier';

interface Place {
  readonly x: number;
  readonly y: number;
}

/** The space an outline's places are counted in, which the shape's box shows. */
export interface OutlineSpace {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

// What is drawn from one move to the next.
interface Stretch {
  readonly path: number;
  readonly commands: Array<OfficeArtPathCmd>;
  unfilled?: true;
  unstroked?: true;
}

// How far a cubic's control points stand from the ends of a quarter ellipse, of
// its half-axes.
const QUARTER = (4 / 3) * (Math.SQRT2 - 1);

/** Follows the pieces of an outline and gives the geometry they draw. */
export class OutlinePen {
  private readonly stretches: Array<Stretch> = [];
  private path = 0;
  private start: Place = { x: 0, y: 0 };
  private at: Place = { x: 0, y: 0 };
  private controls: Array<Place> = [];
  private drew = false;

  constructor(private readonly space: OutlineSpace) {}

  /** Where the pen is. */
  get place(): { readonly x: number; readonly y: number } {
    return this.at;
  }

  /** Begins another stretch at `to`. */
  move(to: Place): void {
    const { left, top } = this.space;
    const command: OfficeArtPathCmd = { kind: 'move', x: to.x - left, y: to.y - top };
    this.stretches.push({ path: this.path, commands: [command] });
    this.start = to;
    this.at = to;
  }

  /** A line to `to`, or the last quadratic curve there, where control points wait for their end. */
  line(to: Place): void {
    const { left, top } = this.space;
    const waiting = this.controls;
    this.controls = [];
    waiting.forEach((c, i) => {
      const next = waiting[i + 1];
      this.quadratic(c, next ? { x: (c.x + next.x) / 2, y: (c.y + next.y) / 2 } : to);
    });
    if (waiting.length === 0) this.draw({ kind: 'line', x: to.x - left, y: to.y - top }, to);
  }

  /** A cubic Bézier curve. */
  cubic(c1: Place, c2: Place, to: Place): void {
    const { left, top } = this.space;
    this.draw(
      {
        kind: 'cubic',
        x1: c1.x - left,
        y1: c1.y - top,
        x2: c2.x - left,
        y2: c2.y - top,
        x: to.x - left,
        y: to.y - top,
      },
      to,
    );
  }

  /**
   * A control point of quadratic curves: the next line's end is where the last
   * of them ends, and between two control points a curve ends half way.
   */
  control(point: Place): void {
    this.controls.push(point);
  }

  /**
   * A piece of the ellipse a box holds, from where the ray from its middle
   * through `from` cuts it to where the one through `to` does; both on one ray
   * go round it once.
   *
   * @param box       Two corners of the box.
   * @param from      A place on the first ray.
   * @param to        A place on the second.
   * @param clockwise Which way it goes round.
   * @param joins     Whether a line leads to it from where the pen is; else it begins a stretch.
   */
  arc(
    box: readonly [Place, Place],
    from: Place,
    to: Place,
    clockwise: boolean,
    joins: boolean,
  ): void {
    const [cx, cy] = [(box[0].x + box[1].x) / 2, (box[0].y + box[1].y) / 2];
    const [rx, ry] = [Math.abs(box[1].x - box[0].x) / 2, Math.abs(box[1].y - box[0].y) / 2];
    const angle = (p: Place): number => Math.atan2((p.y - cy) * rx, (p.x - cx) * ry);
    const turn = 2 * Math.PI;
    const begin = angle(from);
    const ahead = (((angle(to) - begin) % turn) + turn) % turn;
    // Places in whole units may miss their own ray by a hair.
    const sweep = ahead < 1e-9 || turn - ahead < 1e-9 ? turn : clockwise ? ahead : turn - ahead;
    const [x, y] = arcPoint(cx, cy, rx, ry, begin);
    if (!joins || this.stretches.length === 0) this.move({ x, y });
    else if (Math.hypot(x - this.at.x, y - this.at.y) > 1) this.line({ x, y });
    for (const s of arcToBeziers(cx, cy, rx, ry, begin, clockwise ? sweep : -sweep))
      if (s.op === 'cubic') this.cubic({ x: s.x1, y: s.y1 }, { x: s.x2, y: s.y2 }, s);
  }

  /**
   * A quarter of an ellipse from where the pen is.
   *
   * @param to    Its end.
   * @param along Whether it sets out along the x axis; else along the y axis.
   */
  quarter(to: Place, along: boolean): void {
    const { x, y } = this.at;
    const [dx, dy] = [(to.x - x) * QUARTER, (to.y - y) * QUARTER];
    if (along) this.cubic({ x: x + dx, y }, { x: to.x, y: to.y - dy }, to);
    else this.cubic({ x, y: y + dy }, { x: to.x - dx, y: to.y }, to);
  }

  /** Closes the stretch. */
  close(): void {
    this.draw({ kind: 'close' }, this.start);
  }

  /** Ends the path: what follows is another one, painted over it. */
  end(): void {
    this.path++;
  }

  /** Leaves the stretch the pen is in unfilled. */
  leaveUnfilled(): void {
    const stretch = this.stretches.at(-1);
    if (stretch) stretch.unfilled = true;
  }

  /** Leaves the stretch the pen is in without its line. */
  leaveUnstroked(): void {
    const stretch = this.stretches.at(-1);
    if (stretch) stretch.unstroked = true;
  }

  /**
   * What has been drawn.
   *
   * @returns The geometry: in parts, where it has several paths or a stretch is
   *   left unfilled or without a line; `undefined` where nothing is drawn, or a
   *   quadratic curve has no end.
   */
  geometry(): OfficeArtGeometry | undefined {
    if (!this.drew || this.controls.length > 0) return undefined;
    // The stretches of a path that are painted alike are one shape: the inner
    // ones are its holes.
    const parts: Array<Stretch> = [];
    for (const s of this.stretches) {
      const alike = parts.find(
        (p) => p.path === s.path && p.unfilled === s.unfilled && p.unstroked === s.unstroked,
      );
      if (alike) alike.commands.push(...s.commands);
      else parts.push({ ...s, commands: [...s.commands] });
    }
    const [first] = parts;
    const size = { pathWidth: this.space.width, pathHeight: this.space.height };
    if (parts.length === 1 && first && !first.unfilled && !first.unstroked)
      return { ...size, commands: first.commands };
    return {
      ...size,
      commands: parts.flatMap((p) => p.commands),
      parts: parts.map(({ commands, unfilled, unstroked }) => ({
        commands,
        ...(unfilled ? { unfilled } : {}),
        ...(unstroked ? { unstroked } : {}),
      })),
    };
  }

  private quadratic(c: Place, to: Place): void {
    const { x, y } = this.at;
    const towards = (p: Place): Place => ({
      x: p.x + ((c.x - p.x) * 2) / 3,
      y: p.y + ((c.y - p.y) * 2) / 3,
    });
    this.cubic(towards({ x, y }), towards(to), to);
  }

  private draw(command: OfficeArtPathCmd, to: Place): void {
    const stretch = this.stretches.at(-1);
    // What goes on after a path has ended belongs to the next one, moved or not.
    if (stretch?.path === this.path) stretch.commands.push(command);
    else this.stretches.push({ path: this.path, commands: [command] });
    if (command.kind !== 'close') this.drew = true;
    this.at = to;
  }
}
