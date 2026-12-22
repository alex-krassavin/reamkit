// Where a .xls chart's author put its titles and its legend, [MS-XLS] §2.4.201
// Pos and §2.4.66 CrtLayout12, as an .xlsx chart's `c:manualLayout` says it.

import type { ChartPlacement, ChartTitlePlacement } from '@/core/document-model';
import { titleTurn } from '@/core/drawingml/chart-placement';

interface PlacedNode {
  readonly type: number;
  readonly data: Uint8Array;
  readonly kids: ReadonlyArray<PlacedNode>;
}

const REC_FRAME = 0x1032;
const REC_POS = 0x104f;
const REC_CRTLAYOUT12 = 0x089d;

/** A chart's width or height in SPRC (§2.2.3.16). */
const SPRC = 4000;
/** …and an axis' length, in the units a title's Pos counts in. */
const PER_LENGTH = 1000;
/** §2.5.205 PositionMode MDCHART, and MDABS for a size in points. */
const FROM_CHART = 5;
const STATED_SIZE = 1;
/** §2.5.62 CrtLayout12Mode: as the application has it, or counted from the chart's corner. */
const MODE_AUTO = 0;
const MODE_EDGE = 2;
/** §2.4.152 Legend's fAutoPosition, fAutoPosX and fAutoPosY. */
const AUTO_PLACE = 0x0001;
const AUTO_X = 0x0004;
const AUTO_Y = 0x0008;
/** §2.4.324 Text's dlp, the low four bits: 10, a label an author moved. */
const MOVED = 10;
/** §2.4.128 Frame's fAutoSize. */
const AUTO_SIZE = 0x0001;

const view = (d: Uint8Array): DataView => new DataView(d.buffer, d.byteOffset, d.byteLength);

/** A Pos's place and size as whole numbers. */
function posOf(node: PlacedNode): {
  readonly topLeft: number;
  readonly bottomRight: number;
  readonly at: readonly [number, number, number, number];
} {
  const data = node.kids.find((k) => k.type === REC_POS && k.data.length >= 20)?.data;
  if (!data) return { topLeft: 0, bottomRight: 0, at: [0, 0, 0, 0] };
  const v = view(data);
  const int = (at: number): number => v.getInt16(at, true);
  return { topLeft: int(0), bottomRight: int(2), at: [int(4), int(8), int(12), int(16)] };
}

/**
 * What the record Excel 2007 added states, or `undefined` where there is none or
 * the older ones were changed after it, which its checksum tells: the place, its
 * size and three flags, or whether a label was moved, exclusive-or'd together.
 * The size is the Pos's, not the pixels §2.4.66 speaks of: so the sums of the
 * legends and titles Excel for Mac saves in our probes come out.
 *
 * @returns The place, `null` for one the application chooses.
 */
function layout12Of(
  node: PlacedNode,
  summed: ReadonlyArray<number>,
): ChartPlacement | null | undefined {
  const data = node.kids.find((k) => k.type === REC_CRTLAYOUT12 && k.data.length >= 58)?.data;
  if (!data) return undefined;
  const v = view(data);
  if (v.getInt32(12, true) !== summed.reduce((sum, value) => sum ^ value, 0)) return undefined;
  const [xMode, yMode, wMode, hMode] = [18, 20, 22, 24].map((at) => v.getUint16(at, true));
  if (xMode === MODE_AUTO && yMode === MODE_AUTO) return null;
  const real = (at: number, mode: number | undefined): number | undefined => {
    const value = v.getFloat64(at, true);
    return mode === MODE_AUTO || !Number.isFinite(value) ? undefined : value;
  };
  const [x, y] = [real(26, xMode), real(34, yMode)];
  const size = (at: number, mode: number | undefined, from = 0): number | undefined => {
    const value = real(at, mode);
    const long = value !== undefined && mode === MODE_EDGE ? value - from : value;
    return long !== undefined && long > 0 ? long : undefined;
  };
  const [w, h] = [size(42, wMode, x), size(50, hMode, y)];
  return {
    ...(x !== undefined ? { x } : {}),
    ...(y !== undefined ? { y } : {}),
    ...(w !== undefined ? { w } : {}),
    ...(h !== undefined ? { h } : {}),
    ...(xMode === MODE_EDGE && yMode === MODE_EDGE ? { edge: true } : {}),
  };
}

/** Where a legend's author put it. */
export function legendPlace(legend: PlacedNode | undefined): ChartPlacement | undefined {
  if (!legend || legend.data.length < 20) return undefined;
  const { topLeft, bottomRight, at } = posOf(legend);
  const v = view(legend.data);
  const flags = v.getUint16(18, true);
  const frame = legend.kids.find((k) => k.type === REC_FRAME)?.data;
  const autoSize = frame && frame.length >= 4 ? view(frame).getUint16(2, true) & AUTO_SIZE : 0;
  const bit = (mask: number): number => ((flags & mask) === 0 ? 0 : 1);
  const newer = layout12Of(legend, [...at, bit(AUTO_X), bit(AUTO_Y), autoSize]);
  if (newer !== undefined) return newer ?? undefined;
  if (topLeft !== FROM_CHART || bit(AUTO_PLACE) || (bit(AUTO_X) && bit(AUTO_Y))) return undefined;
  const [w, h] = [v.getInt32(8, true) / SPRC, v.getInt32(12, true) / SPRC];
  return {
    ...(bit(AUTO_X) ? {} : { x: at[0] / SPRC }),
    ...(bit(AUTO_Y) ? {} : { y: at[1] / SPRC }),
    ...(bottomRight === STATED_SIZE && w > 0 && h > 0 ? { w, h } : {}),
    edge: true,
  };
}

/**
 * Where a title's author put it, and how it is turned.
 *
 * Its Pos says how far it was moved, an axis' in thousandths of the axes'
 * lengths, from where the Excel that wrote it would have set it: known along its
 * own axis, whose middle that is, and not across it. Its Text says where it then
 * stood, which §2.4.324 has a reader pass over; but the two agree: 12843-1.xls
 * moves the title of a value axis 573 thousandths of it up from its middle, at
 * 1656 in a chart 4000 high, the axis 2191 long, and its Text's middle is at 401.
 *
 * @param text The title's Text record, where there is one.
 * @param axis Whose title it is, and whether that axis stands upright.
 */
export function titlePlace(
  text: PlacedNode | undefined,
  axis?: { readonly values: boolean; readonly upright: boolean },
): ChartTitlePlacement | undefined {
  const upright = axis?.upright ?? false;
  if (!text || text.data.length < 32) return undefined;
  const { at } = posOf(text);
  const v = view(text.data);
  const moved = at[0] !== 0 || at[1] !== 0;
  const isMoved = (v.getUint16(28, true) & 0x0f) === MOVED ? 1 : 0;
  const newer = layout12Of(text, [at[0], at[1], isMoved]);
  const older = moved
    ? {
        x: v.getInt32(8, true) / SPRC,
        y: v.getInt32(12, true) / SPRC,
        edge: true,
        ...(axis ? { alongAxis: at[axis.values ? 1 : 0] / PER_LENGTH } : {}),
      }
    : undefined;
  const place: ChartTitlePlacement | undefined = newer === undefined ? older : (newer ?? undefined);
  // trot: up to 90, counter-clockwise; to 180, clockwise by what is over 90;
  // 255, letters one under the other, which a title is not drawn in.
  const trot = v.getUint16(30, true);
  const turned = trot <= 90 ? trot : trot <= 180 ? 90 - trot : titleTurn(upright);
  return turned === titleTurn(upright) ? place : { ...place, rotationDeg: turned };
}
