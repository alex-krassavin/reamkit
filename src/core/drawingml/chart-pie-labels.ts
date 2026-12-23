// Where a pie's labels stand, as Excel for Mac prints the twelve pies with labels of
// our probe ch6-legend: 250 by 220 pt, in 10 and 18 pt. Angles run from three o'clock
// against the clock, as those of the slices do, and a disc seen from above is a circle:
// `tilt` is how much of its height is left where it is seen from the side.

/** The room Office keeps between a data label's text and its box, across and up. */
export const LABEL_INSET_PT = [3, 1.5] as const;

/** What a label inside keeps between the farthest corner of its box and the pie's edge. */
const INSIDE_EDGE_PT = 1.2;
/** How far a label may stick out of its slice, on either side, and still be in it. */
const SLICE_TOLERANCE = (0.5 * Math.PI) / 180;
/** The farthest a label is moved round the pie to be in its slice, and the steps it is moved in. */
const MOST_TURN = (8 * Math.PI) / 180;
const TURN_STEP = (0.5 * Math.PI) / 180;

/** Between the end of a slice and a label the file wants outside it, along the slice's middle… */
const OUTSIDE_GAP_PT = 4;
/** …and what is kept beside that between the text and the end, across and up. */
const OUTSIDE_ROOM_PT = [3.6, 0.3] as const;
/** How soon a label beside the upright stands wholly to its side: a third of the way to 45°. */
const SIDEWAYS = 3;

/** What the widest line of a label is short of a fifth of the chart: from 6 to 7 pt. */
const LINE_MARGIN_PT = 6.5;

/** The part of a chart that a pie with labels of its slices' ends takes, its margins included. */
const LABELLED_SHARE = 7 / 8;

/** The size of a label's text. */
export interface LabelSize {
  readonly width: number;
  readonly height: number;
}

/** A label inside its slice: how far from the slice's corner its middle stands, and how far round. */
export interface InsideSpot {
  readonly along: number;
  readonly turn: number;
}

/**
 * The widest line of a pie's label: a fifth of the chart, as LibreOffice has it too,
 * less a margin.
 *
 * @param wPt The chart's width.
 * @returns The width, in points.
 */
export const widestLabelLine = (wPt: number): number => wPt / 5 - LINE_MARGIN_PT;

/**
 * What a side of a pie's room is where labels may stand past the slices' ends. It is so
 * for every size of the labels: they are not measured.
 *
 * @param side   The side without them, its margins left out.
 * @param margin The margin at either end of it.
 * @returns The side, in points.
 */
export const labelledSide = (side: number, margin: number): number =>
  Math.max(1, (side + 2 * margin) * LABELLED_SHARE - 2 * margin);

/** How far along `mid` a box stands whose farthest corner is `reach` from the pie's middle. */
function alongTo(reach: number, mid: number, halfW: number, halfH: number): number {
  const k = Math.abs(Math.cos(mid)) * halfW + Math.abs(Math.sin(mid)) * halfH;
  return Math.max(0, -k + Math.sqrt(Math.max(0, k * k + reach ** 2 - halfW ** 2 - halfH ** 2)));
}

/**
 * A label at the inside of its slice's end: on the slice's middle, the farthest corner
 * of its box at the pie's edge.
 *
 * @param size The label's text.
 * @param mid  The slice's middle.
 * @param r    The pie's radius.
 * @param tilt What is seen of the disc's height, of its width.
 * @returns The spot.
 */
export function insideEnd(size: LabelSize, mid: number, r: number, tilt: number): InsideSpot {
  const halfW = size.width / 2 + LABEL_INSET_PT[0];
  const halfH = (size.height / 2 + LABEL_INSET_PT[1]) / tilt;
  return { along: alongTo(r - INSIDE_EDGE_PT, mid, halfW, halfH), turn: 0 };
}

/**
 * …the same where the slice holds the whole of the text there, or would a few degrees
 * to either side of its middle.
 *
 * @param size  The label's text.
 * @param slice The slice's middle and how wide it is.
 * @param r     The pie's radius.
 * @param tilt  What is seen of the disc's height, of its width.
 * @returns The spot, or nothing where the slice is too narrow.
 */
export function insideSlice(
  size: LabelSize,
  { mid, sweep }: { readonly mid: number; readonly sweep: number },
  r: number,
  tilt: number,
): InsideSpot | undefined {
  const halfW = size.width / 2;
  const halfH = size.height / 2 / tilt;
  if (Math.hypot(halfW, halfH) >= r - INSIDE_EDGE_PT) return undefined;
  const holds = (turn: number): InsideSpot | undefined => {
    const { along } = insideEnd(size, mid + turn, r, tilt);
    const x = Math.cos(mid + turn) * along;
    const y = Math.sin(mid + turn) * along;
    for (const across of [halfW, -halfW]) {
      for (const up of [halfH, -halfH]) {
        const [dx, dy] = [x + across, y + up];
        const off = Math.atan2(
          dy * Math.cos(mid) - dx * Math.sin(mid),
          dx * Math.cos(mid) + dy * Math.sin(mid),
        );
        if (Math.abs(off) > sweep / 2 + SLICE_TOLERANCE) return undefined;
      }
    }
    return { along, turn };
  };
  const steps = Math.floor(Math.min(MOST_TURN, sweep / 2) / TURN_STEP);
  for (let k = 0; k <= steps; k++) {
    const spot = holds(k * TURN_STEP) ?? holds(-k * TURN_STEP);
    if (spot) return spot;
  }
  return undefined;
}

/**
 * How far from the end of its slice the middle of a label outside stands: beside it, or
 * over or under it, and between the two where the slice points between them. The label
 * is wholly over its slice only within a few degrees of the upright.
 *
 * @param size    The label's text.
 * @param mid     The slice's middle.
 * @param touches Whether it is outside for want of room inside (`bestFit`): it touches the pie then.
 * @returns The distance across and up.
 */
export function outsideOffset(
  size: LabelSize,
  mid: number,
  touches: boolean,
): readonly [number, number] {
  const [cos, sin] = [Math.cos(mid), Math.sin(mid)];
  const [ax, ay] = [Math.abs(cos), Math.abs(sin)];
  const sideways = Math.min(1, (SIDEWAYS * ax) / Math.max(ay, 1e-6));
  const upward = Math.min(1, ay / Math.max(ax, 1e-6));
  const gap = touches ? 0 : OUTSIDE_GAP_PT;
  const [roomX, roomY] = touches ? LABEL_INSET_PT : OUTSIDE_ROOM_PT;
  return [
    gap * cos + Math.sign(cos) * sideways * (size.width / 2 + roomX),
    gap * sin + Math.sign(sin) * upward * (size.height / 2 + roomY),
  ];
}

/** The disc labels stand round: its face's middle, and how far its edge hangs under it. */
export interface RoundDisc {
  readonly cx: number;
  readonly cy: number;
  readonly r: number;
  readonly tilt: number;
  readonly drop: number;
  /** How far from the middle the slice at an angle stands (§21.2.2.61). */
  readonly outAt: (mid: number) => number;
}

/** A box of a label, by its middle. */
export interface LabelBox extends LabelSize {
  readonly bx: number;
  readonly by: number;
}

/** A label its slice does not hold: its text and its slice's middle. */
export interface CrowdedLabel extends LabelSize {
  readonly mid: number;
}

/** The room round a pie, y up. */
export interface PieRoom {
  readonly left: number;
  readonly right: number;
  readonly bottom: number;
  readonly top: number;
}

/**
 * How far a label may lie over the pie's edge, as "Delta" in 18 pt does in Excel; and,
 * where the chart has no such place for all of them, how far instead.
 */
const OVER_EDGE_PT = [3, 10, 20, 40] as const;
/** The farthest round the pie from its slice a label goes: the line to it would cross the pie. */
const FARTHEST_TURN = Math.PI / 3;
/** How far round the pie the next place for a label is tried. */
const ROUND_STEP = Math.PI / 180;
/** The most labels that change sides at the top of a pie. */
const MOST_CROSSING = 6;

/** What two labels keep between them across: names run together with less. */
const BETWEEN_PT = 2;

const overlap = (a: LabelBox, b: LabelBox): boolean =>
  Math.abs(a.bx - b.bx) < (a.width + b.width) / 2 + BETWEEN_PT &&
  Math.abs(a.by - b.by) < (a.height + b.height) / 2;

/**
 * Where the labels stand that no slice holds. Each touches the pie at the end of its slice
 * if it can; one that would lie over the pie, over another or out of the chart moves on
 * round the pie, away from its top, in the order of the slices, so that the lines to them
 * don't cross. Those nearest the top go to its other side where that leaves all of them
 * nearer to their slices.
 *
 * Excel for Mac prints such labels in the same order and with the same lines, but further
 * from the pie, by a rule that three pies of our probe ch6 do not show.
 *
 * @param labels The labels, each once.
 * @param disc   The pie.
 * @param room   What they may not leave.
 * @param taken  The labels that stand already.
 * @returns For each, the middle of its text; nothing where the pie has no room for them all.
 */
export function placeRound(
  labels: ReadonlyArray<CrowdedLabel>,
  disc: RoundDisc,
  room: PieRoom,
  taken: ReadonlyArray<LabelBox>,
): ReadonlyArray<LabelBox> | undefined {
  /** Clockwise from the top. */
  const turnOf = ({ mid }: CrowdedLabel): number => {
    const turn = (Math.PI / 2 - mid) % (2 * Math.PI);
    return turn < 0 ? turn + 2 * Math.PI : turn;
  };
  const inTurn = labels.map((label, k) => ({ label, k, turn: turnOf(label) }));
  inTurn.sort((a, b) => a.turn - b.turn);
  const ofRight = inTurn.filter(({ turn }) => turn < Math.PI).length;

  const standsAt = (label: CrowdedLabel, turn: number, over: number): LabelBox | undefined => {
    const mid = Math.PI / 2 - turn;
    const [cos, sin] = [Math.cos(mid), Math.sin(mid)];
    const [dx, dy] = outsideOffset(label, mid, true);
    const drop = sin < 0 ? disc.drop : 0;
    const { width, height } = label;
    const reach = disc.r + disc.outAt(mid);
    const [insetX, insetY] = LABEL_INSET_PT;
    const bx = Math.min(
      Math.max(disc.cx + cos * reach + dx, room.left + insetX + width / 2),
      room.right - insetX - width / 2,
    );
    const by = Math.min(
      Math.max(disc.cy + sin * reach * disc.tilt + dy - drop, room.bottom + insetY + height / 2),
      room.top - insetY - height / 2,
    );
    const nearX = Math.max(0, Math.abs(bx - disc.cx) - width / 2);
    const off = by - disc.cy;
    const nearY = Math.max(0, off > 0 ? off - height / 2 : -off - height / 2 - disc.drop);
    return Math.hypot(nearX, nearY / disc.tilt) < reach - over
      ? undefined
      : { bx, by, width, height };
  };

  const placedWith = (
    crossing: number,
    over: number,
  ): { readonly boxes: ReadonlyArray<LabelBox>; readonly away: number } | undefined => {
    const boxes: Array<LabelBox> = Array.from({ length: labels.length });
    const stand: Array<LabelBox> = [...taken];
    let away = 0;
    const right = ofRight + crossing;
    // Down the right side from the top, and down the left one.
    const runs = [
      {
        way: 1,
        run: [
          ...inTurn
            .slice(inTurn.length - Math.max(0, crossing))
            .map((l) => ({ ...l, turn: l.turn - 2 * Math.PI })),
          ...inTurn.slice(0, Math.min(ofRight, right)),
        ],
      },
      {
        way: -1,
        run: [
          ...inTurn.slice(right, ofRight).map((l) => ({ ...l, turn: l.turn + 2 * Math.PI })),
          ...inTurn.slice(ofRight, inTurn.length - Math.max(0, crossing)),
        ].sort((a, b) => b.turn - a.turn),
      },
    ];
    for (const { way, run } of runs) {
      let from = way > 0 ? -Math.PI : 3 * Math.PI;
      for (const { label, k, turn } of run) {
        let at = way > 0 ? Math.max(turn, from) : Math.min(turn, from);
        let box: LabelBox | undefined;
        const last =
          way > 0
            ? Math.min(Math.PI, turn + FARTHEST_TURN)
            : Math.max(Math.PI, turn - FARTHEST_TURN);
        for (; way * (last - at) >= 0; at += way * ROUND_STEP) {
          const tried = standsAt(label, at, over);
          if (tried && !stand.some((other) => overlap(other, tried))) {
            box = tried;
            break;
          }
        }
        if (!box) return undefined;
        boxes[k] = box;
        stand.push(box);
        const reach = disc.r + disc.outAt(label.mid);
        const [dx, dy] = [Math.sin(turn) * reach, Math.cos(turn) * reach * disc.tilt];
        away += (box.bx - disc.cx - dx) ** 2 + (box.by - disc.cy - dy) ** 2;
        from = at;
      }
    }
    return { boxes, away };
  };

  for (const over of OVER_EDGE_PT) {
    let best: ReturnType<typeof placedWith>;
    for (let k = 0; k <= MOST_CROSSING; k++) {
      for (const crossing of k === 0 ? [0] : [k, -k]) {
        if (crossing > inTurn.length - ofRight || -crossing > ofRight) continue;
        const tried = placedWith(crossing, over);
        if (tried && (!best || tried.away < best.away - 1e-9)) best = tried;
      }
    }
    if (best) return best.boxes;
  }
  return undefined;
}
