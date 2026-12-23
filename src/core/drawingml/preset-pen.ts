import type { CustomPathCmd } from '@/core/document-model';
import type { PathFillMode, PathSegment, VectorPath } from '@/core/vector';
import { customPaths } from '@/core/drawingml/custom-paths';

/** A place in a preset's box, from its top left corner, down. */
export type Place = readonly [x: number, y: number];

/** How a path is painted, where not as the shape itself is. */
export interface PathStyle {
  readonly fill?: PathFillMode;
  readonly line?: false;
}

/** A line that is drawn and never filled. */
export const LINE_ONLY: PathStyle = { fill: 'none' };
/** A face that is filled and has no line of its own. */
export const FACE_ONLY: PathStyle = { line: false };

/** Where a preset sets its text: the sides of the rectangle, from the top left corner, down. */
export interface TextSides {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/** What a preset draws in its box, and where it sets its text if not in all of it. */
export interface DrawnPreset {
  readonly paths: ReadonlyArray<VectorPath>;
  readonly text?: TextSides;
}

/** A preset's outline for a box of a size and its adjust values. */
export type PresetDrawing = (box: PresetBox) => DrawnPreset;

export const clamp = (v: number, lo: number, hi: number): number => Math.max(lo, Math.min(hi, v));

/**
 * Draws a path in a grid laid over a box, from its top left corner and down, as
 * the measures of a preset are taken. Angles are in degrees, clockwise from due
 * east, and are those the eye sees from the middle of an arc's ellipse.
 */
export class PresetPen {
  private readonly commands: Array<CustomPathCmd> = [];

  constructor(
    private readonly box: PresetBox,
    private readonly gridW: number,
    private readonly gridH: number,
    /** Where in the box the grid counts from, in its own units. */
    private readonly origin: Place = [0, 0],
  ) {}

  /** Begin at a place, or go on from one without drawing. */
  move(x: number, y: number): this {
    this.commands.push({ cmd: 'move', ...this.at([x, y]) });
    return this;
  }

  /** Straight on through each of the places. */
  line(...places: ReadonlyArray<Place>): this {
    for (const place of places) this.commands.push({ cmd: 'line', ...this.at(place) });
    return this;
  }

  /** A cubic curve: its two handles and its end. */
  curve(first: Place, second: Place, end: Place): this {
    const [p, q] = [this.at(first), this.at(second)];
    this.commands.push({ cmd: 'cubic', x1: p.x, y1: p.y, x2: q.x, y2: q.y, ...this.at(end) });
    return this;
  }

  /** A curve with one handle, and its end. */
  bow(handle: Place, end: Place): this {
    const { x: x1, y: y1 } = this.at(handle);
    this.commands.push({ cmd: 'quad', x1, y1, ...this.at(end) });
    return this;
  }

  /** The outline of the whole box. */
  whole(): this {
    const [x, y] = this.origin;
    const [right, foot] = [this.gridW - x, this.gridH - y];
    return this.move(-x, -y).line([right, -y], [right, foot], [-x, foot]).close();
  }

  private at([x, y]: Place): { x: number; y: number } {
    return { x: x + this.origin[0], y: y + this.origin[1] };
  }

  /** Along an ellipse that passes through here at the angle `from`. */
  arc(rx: number, ry: number, from: number, sweep: number): this {
    const [stAng, swAng] = [from * 60000, sweep * 60000];
    this.commands.push({ cmd: 'arc', wR: rx, hR: ry, stAng, swAng });
    return this;
  }

  close(): this {
    this.commands.push({ cmd: 'close' });
    return this;
  }

  /** What has been drawn, in the box's own frame. */
  path({ fill, line }: PathStyle = {}): VectorPath {
    const { gridW, gridH, commands } = this;
    const { w, h } = this.box;
    const [drawn] = customPaths(
      { pathWidth: gridW, pathHeight: gridH, commands, evenOdd: true },
      w,
      h,
    );
    return {
      segments: drawn?.segments ?? [],
      fillRule: 'evenodd',
      ...(fill ? { fillMode: fill } : {}),
      ...(line === false ? { unstroked: true } : {}),
    };
  }
}

/** A preset's box and what its file adjusts, with the outlines many presets are made of. */
export class PresetBox {
  /** The shorter side, which most adjust values are a share of. */
  readonly ss: number;
  /** The middle, across and down. */
  readonly hc: number;
  readonly vc: number;

  constructor(
    readonly w: number,
    readonly h: number,
    private readonly adjust: ReadonlyMap<string, number>,
  ) {
    this.ss = Math.min(w, h);
    this.hc = w / 2;
    this.vc = h / 2;
  }

  /** An adjust value as a share, a hundred thousandth to one; `otherwise` where the file has none. */
  share(name: string, otherwise: number): number {
    return (this.adjust.get(name) ?? otherwise) / 100000;
  }

  /** An adjust value that is an angle, in degrees; `otherwise` where the file has none. */
  angle(name: string, otherwise: number): number {
    return (this.adjust.get(name) ?? otherwise * 60000) / 60000;
  }

  /** A box as wide as this one is high, and as high as it is wide. */
  crosswise(): PresetBox {
    return new PresetBox(this.h, this.w, this.adjust);
  }

  /** A pen for this box, in points or in a grid of its own. */
  pen(gridW: number = this.w, gridH: number = this.h): PresetPen {
    return new PresetPen(this, gridW, gridH);
  }

  /**
   * A pen for a square of `side` points in the middle of the box, which counts
   * `units` across it and down it.
   */
  middlePen(side: number, units: number): PresetPen {
    const one = side / units;
    const [gridW, gridH] = [this.w / one, this.h / one];
    return new PresetPen(this, gridW, gridH, [(gridW - units) / 2, (gridH - units) / 2]);
  }

  /** The straight-sided outline through these places. */
  polygon(places: ReadonlyArray<Place>, style?: PathStyle): VectorPath {
    const [[x, y] = [0, 0], ...rest] = places;
    return this.pen()
      .move(x, y)
      .line(...rest)
      .close()
      .path(style);
  }

  /** The same with its places in a grid of `gridW` by `gridH` over the box. */
  gridPolygon(
    gridW: number,
    gridH: number,
    places: ReadonlyArray<Place>,
    style?: PathStyle,
  ): VectorPath {
    const { w, h } = this;
    return this.polygon(
      places.map(([x, y]) => [(x / gridW) * w, (y / gridH) * h]),
      style,
    );
  }

  /** The whole box. */
  rect(style?: PathStyle): VectorPath {
    const { w, h } = this;
    return this.polygon(
      [
        [0, 0],
        [w, 0],
        [w, h],
        [0, h],
      ],
      style,
    );
  }

  /** The ellipse that fills the box. */
  ellipse(style?: PathStyle): VectorPath {
    const { w, h } = this;
    return this.pen()
      .move(0, h / 2)
      .arc(w / 2, h / 2, 180, 360)
      .close()
      .path(style);
  }

  /** The box with its corners rounded by `r`. */
  rounded(r: number, style?: PathStyle): VectorPath {
    const { w, h } = this;
    return this.pen()
      .move(0, r)
      .arc(r, r, 180, 90)
      .line([w - r, 0])
      .arc(r, r, 270, 90)
      .line([w, h - r])
      .arc(r, r, 0, 90)
      .line([r, h])
      .arc(r, r, 90, 90)
      .close()
      .path(style);
  }

  /** Lines from one place to the next, each pair by itself, drawn and not filled. */
  lines(...pairs: ReadonlyArray<readonly [Place, Place]>): VectorPath {
    const pen = this.pen();
    for (const [[x, y], to] of pairs) pen.move(x, y).line(to);
    return pen.path(LINE_ONLY);
  }

  /** The rectangle inside an ellipse of `rx` by `ry` about the middle, its corners on it at 45°. */
  insideEllipse(rx: number = this.hc, ry: number = this.vc): TextSides {
    const [dx, dy] = [rx * Math.SQRT1_2, ry * Math.SQRT1_2];
    return {
      left: this.hc - dx,
      top: this.vc - dy,
      right: this.hc + dx,
      bottom: this.vc + dy,
    };
  }

  /** The rectangle inside rounded corners of `r`, its own corners on them at 45°. */
  insideCorners(r: number): TextSides {
    const { w, h } = this;
    const by = r * (1 - Math.SQRT1_2);
    return { left: by, top: by, right: w - by, bottom: h - by };
  }

  /** The box less a share of it on each side. */
  inset(left: number, top: number, right: number, bottom: number): TextSides {
    const { w, h } = this;
    return { left: w * left, top: h * top, right: w * (1 - right), bottom: h * (1 - bottom) };
  }
}

/** A place in the frame a drawing's paths are in, counted from the bottom left corner up. */
type Moved = (x: number, y: number) => Place;

const movedPath = (path: VectorPath, to: Moved): VectorPath => ({
  ...path,
  segments: path.segments.map((s): PathSegment => {
    if (s.op === 'close') return s;
    const [x, y] = to(s.x, s.y);
    if (s.op !== 'cubic') return { ...s, x, y };
    const [[x1, y1], [x2, y2]] = [to(s.x1, s.y1), to(s.x2, s.y2)];
    return { op: 'cubic', x1, y1, x2, y2, x, y };
  }),
});

/** The same drawing with its left and right sides changed round. */
export const mirrored =
  (drawing: PresetDrawing): PresetDrawing =>
  (box) => {
    const { paths, text } = drawing(box);
    return {
      paths: paths.map((path) => movedPath(path, (x, y) => [box.w - x, y])),
      ...(text ? { text: { ...text, left: box.w - text.right, right: box.w - text.left } } : {}),
    };
  };

/** The same drawing standing on its head. */
export const upsideDown =
  (drawing: PresetDrawing): PresetDrawing =>
  (box) => {
    const { paths, text } = drawing(box);
    return {
      paths: paths.map((path) => movedPath(path, (x, y) => [x, box.h - y])),
      ...(text ? { text: { ...text, top: box.h - text.bottom, bottom: box.h - text.top } } : {}),
    };
  };

/** The same drawing with across for down and down for across. */
export const crosswise =
  (drawing: PresetDrawing): PresetDrawing =>
  (box) => {
    const { w, h } = box;
    const { paths, text } = drawing(box.crosswise());
    return {
      paths: paths.map((path) => movedPath(path, (x, y) => [w - y, h - x])),
      ...(text
        ? { text: { left: text.top, top: text.left, right: text.bottom, bottom: text.right } }
        : {}),
    };
  };
