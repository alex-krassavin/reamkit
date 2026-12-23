import type {
  CustomPathCmd,
  FormulaGeometry,
  FormulaPath,
  FormulaPathCmd,
  GuidePlace,
} from '@/core/document-model';
import type { VectorPath } from '@/core/vector';
import type { TextRectInsets } from '@/core/drawingml/preset-geometry';
import { customPaths } from '@/core/drawingml/custom-paths';

const EMU_PER_PT = 12700;
// Angles are counted in 60000ths of a degree (§20.1.10.3).
const TURN = 360 * 60000;
const radians = (angle: number): number => (angle / TURN) * 2 * Math.PI;

/** Works out a place of a geometry: a number, a guide's name or a built-in one. */
type Values = (place: GuidePlace) => number;

/**
 * §20.1.9.11 — the names every shape has without stating them: its sides and
 * middles, its shorter and longer side, a side's nth part (`wd2`, `hd4`,
 * `ssd16`) and parts of a turn (`cd4`, `3cd8`).
 */
function builtIn(name: string, w: number, h: number): number | undefined {
  switch (name) {
    case 'l':
    case 't':
      return 0;
    case 'w':
    case 'r':
      return w;
    case 'h':
    case 'b':
      return h;
    case 'hc':
      return w / 2;
    case 'vc':
      return h / 2;
    case 'ss':
      return Math.min(w, h);
    case 'ls':
      return Math.max(w, h);
  }
  const part = /^(w|h|ss)d(\d+)$/.exec(name);
  if (part) {
    const whole = part[1] === 'w' ? w : part[1] === 'h' ? h : Math.min(w, h);
    return whole / Number(part[2]);
  }
  const turn = /^(\d*)cd(\d+)$/.exec(name);
  return turn ? (Number(turn[1] ?? '') || 1) * (TURN / Number(turn[2])) : undefined;
}

/**
 * §20.1.10.27 `ST_GeomGuideFormula` — one formula worked out. Word and Excel for
 * Mac keep the fractions (our probe cg1, 42 formulas).
 */
function workedOut(formula: string, value: Values): number {
  const [op = '', ...args] = formula.trim().split(/\s+/);
  const [x = 0, y = 0, z = 0] = args.map(value);
  switch (op) {
    case 'val':
      return x;
    case '*/':
      return (x * y) / z;
    case '+-':
      return x + y - z;
    case '+/':
      return (x + y) / z;
    case '?:':
      return x > 0 ? y : z;
    case 'abs':
      return Math.abs(x);
    case 'sqrt':
      return Math.sqrt(x);
    case 'min':
      return Math.min(x, y);
    case 'max':
      return Math.max(x, y);
    case 'mod':
      return Math.hypot(x, y, z);
    case 'pin':
      return y < x ? x : y > z ? z : y;
    case 'sin':
      return x * Math.sin(radians(y));
    case 'cos':
      return x * Math.cos(radians(y));
    case 'tan':
      return x * Math.tan(radians(y));
    case 'at2':
      return (Math.atan2(y, x) / (2 * Math.PI)) * TURN;
    case 'cat2':
      return x * Math.cos(Math.atan2(z, y));
    case 'sat2':
      return x * Math.sin(Math.atan2(z, y));
    default:
      return 0;
  }
}

/** A geometry's values for a shape of a size, in EMU. What is not known is nought. */
function valuesOf(geometry: FormulaGeometry, w: number, h: number): Values {
  const known = new Map<string, number>();
  const value: Values = (place) => {
    const stated = known.get(place);
    if (stated !== undefined) return stated;
    const n = Number(place);
    return Number.isFinite(n) ? n : (builtIn(place, w, h) ?? 0);
  };
  for (const { name, formula } of [...geometry.adjust, ...geometry.guides]) {
    const v = workedOut(formula, value);
    known.set(name, Number.isFinite(v) ? v : 0);
  }
  return value;
}

function inNumbers(command: FormulaPathCmd, value: Values): CustomPathCmd | undefined {
  if (command.cmd === 'close') return command;
  if (command.cmd === 'arc') {
    const { wR, hR, stAng, swAng } = command;
    return {
      cmd: 'arc',
      wR: value(wR),
      hR: value(hR),
      stAng: value(stAng),
      swAng: value(swAng),
    };
  }
  const at = command.points.map((p) => ({ x: value(p.x), y: value(p.y) }));
  const end = at[at.length - 1];
  if (!end) return undefined;
  const [first = end, second = end] = at;
  switch (command.cmd) {
    case 'cubic':
      return { cmd: 'cubic', x1: first.x, y1: first.y, x2: second.x, y2: second.y, ...end };
    case 'quad':
      return { cmd: 'quad', x1: first.x, y1: first.y, ...end };
    default:
      return { cmd: command.cmd, ...end };
  }
}

/**
 * The paths of a custom geometry for a shape of a size. Each is painted over the
 * one before it. A path that states no width or no height counts that way in the
 * shape's own EMU; the guides are worked out in EMU whatever a path states. Both
 * measured in Word and Excel for Mac (cg1).
 *
 * @param geometry The geometry as its file states it.
 * @param widthPt  Box width in points.
 * @param heightPt Box height in points.
 * @returns The paths in the local y-up frame.
 */
export function formulaPaths(
  geometry: FormulaGeometry,
  widthPt: number,
  heightPt: number,
): Array<VectorPath> {
  const [w, h] = [widthPt * EMU_PER_PT, heightPt * EMU_PER_PT];
  const value = valuesOf(geometry, w, h);
  const drawn = (path: FormulaPath): Array<VectorPath> => {
    const commands = path.commands.flatMap((command) => inNumbers(command, value) ?? []);
    const size = { pathWidth: path.width ?? w, pathHeight: path.height ?? h };
    return customPaths({ ...size, commands, evenOdd: true }, widthPt, heightPt).map((outline) => ({
      ...outline,
      ...(path.fillMode ? { fillMode: path.fillMode } : {}),
      ...(path.unstroked ? { unstroked: true as const } : {}),
      ...(geometry.paths.length > 1 ? { apart: true as const } : {}),
    }));
  };
  return geometry.paths.flatMap(drawn);
}

/** A text rectangle with less room than this either way holds no words. */
export const LEAST_ROOM_PT = 1;

/**
 * §20.1.9.22 `a:rect` — where a custom geometry sets its text. One with no room
 * is not followed: Word then prints no words at all and Excel piles them up at
 * the shape's corner (cg1), where a reader is better served by the whole box.
 *
 * @param geometry The geometry as its file states it.
 * @param widthPt  Box width in points.
 * @param heightPt Box height in points.
 * @returns The rectangle's insets from the box's edges, or `null` where it is the box.
 */
export function formulaTextRect(
  geometry: FormulaGeometry,
  widthPt: number,
  heightPt: number,
): TextRectInsets | null {
  const { textRect } = geometry;
  if (!textRect) return null;
  const value = valuesOf(geometry, widthPt * EMU_PER_PT, heightPt * EMU_PER_PT);
  const at = (place: GuidePlace): number => value(place) / EMU_PER_PT;
  const [left, top] = [at(textRect.left), at(textRect.top)];
  const [right, bottom] = [at(textRect.right), at(textRect.bottom)];
  if (right - left < LEAST_ROOM_PT || bottom - top < LEAST_ROOM_PT) return null;
  return { left, top, right: widthPt - right, bottom: heightPt - bottom };
}
