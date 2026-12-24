// Where a chart's axis labels stand, and how the names along a column chart's
// foot are fitted to their columns: on one line, broken at their spaces, or
// turned. Every distance is as Excel and Word for Mac print our probes x9s to
// x9x and wc2b, within a third of a point of each other, as multiples of the
// labels' own size: a label is a box of its text's width by one line, turned as
// a whole about the middle of the end that is nearest the axis.

/** The height of a label's line. */
const LINE = 1.2207;
/** …and how much of it is above the baseline. */
const ASCENT = 0.9707;
/** …by the `OS/2` table of Calibri, whose whole points a title and the labels of an axis go by. */
const WHOLE_ASCENT = 0.952;
/** From an axis that lies to the nearest corner of the labels along it. */
const GAP = 0.63;
/** …and to the foot of a line of them that stands over it in a flat plot, at 10 pt (our probes ch15a and ch21). */
const GAP_OVER = 0.79;
/** From an axis that stands to the labels beside it. */
const SIDE_GAP = 0.93;
/** How much higher than the middle of its place a label beside a flat plot stands, in points. */
const SIDE_LIFT_PT = 0.82;
/** From one label turned to 45° to the next, along the axis. */
const PITCH_AT_45 = 1.6;

/** The least between two labels that lie side by side, or they read as one: a space. */
const BETWEEN = 0.25;

/** What a chart keeps clear between its labels and its own edge, in points. */
export const LABEL_MARGIN_PT = 6.5;
/** …and between its plot and its edge, on a side without labels. */
export const PLOT_MARGIN_PT = 11;
/** …and between the box of an axis' title and its edge. */
export const AXIS_TITLE_MARGIN_PT = 11;
/** What that box keeps free over its line and under it, and before the labels… */
export const TITLE_PAD_PT = 1.5;
/** …and at either end of the line. */
export const TITLE_END_PT = 3;

/**
 * The height of one line of labels.
 *
 * @param sizePt The labels' size.
 * @returns The height, in points.
 */
export const lineHeight = (sizePt: number): number => LINE * sizePt;

/** …and how far its top stands over its baseline. */
export const lineAscent = (sizePt: number): number => ASCENT * sizePt;

/**
 * The lines of faces other than Calibri, over the baseline and under it, in shares
 * of the size: what their `hhea` tables have but for the gap, which Excel leaves
 * out of a legend's rows in Arial and in Times New Roman (our probe ch6).
 */
const FACE_LINES: ReadonlyMap<string, readonly [number, number]> = new Map([
  ['arial', [0.9053, 0.2119]],
  ['helvetica', [0.9053, 0.2119]],
  ['arial narrow', [0.9355, 0.2119]],
  ['times new roman', [0.8911, 0.2163]],
  ['verdana', [1.0054, 0.21]],
  ['tahoma', [1.0005, 0.2065]],
  ['trebuchet ms', [0.939, 0.2222]],
  ['georgia', [0.917, 0.2192]],
  ['courier new', [0.8325, 0.3003]],
]);

/**
 * The line of a face: how far it reaches over the baseline and how far under it.
 *
 * @param face The face's name and size.
 * @returns Both, in points; those of Calibri for a face not listed.
 */
export function faceLine({ family, sizePt }: { family?: string; sizePt: number }): {
  readonly over: number;
  readonly under: number;
} {
  const [over, under] = FACE_LINES.get(family?.toLowerCase() ?? '') ?? [ASCENT, LINE - ASCENT];
  return { over: over * sizePt, under: under * sizePt };
}

/**
 * How far the top of a line stands over its baseline where that is a whole number of points.
 *
 * @param face The face's name and size.
 * @returns The distance, in points.
 */
export function wholeAscent(face: { family?: string; sizePt: number }): number {
  const [over] = FACE_LINES.get(face.family?.toLowerCase() ?? '') ?? [WHOLE_ASCENT];
  return Math.round(over * face.sizePt);
}

/** The gap over a line in the faces that have one, which a title keeps, in shares of the size. */
const FACE_GAPS: ReadonlyMap<string, number> = new Map([
  ['arial', 0.0327],
  ['helvetica', 0.0327],
  ['times new roman', 0.0425],
]);
/**
 * The line of a title: that of its face with the gap over it, its baseline a whole number of
 * points under its top, as Excel and Word for Mac have it in Arial at 14 and 18 pt and in
 * Calibri at 9.6, 10, 14, 18 and 21.6 (our probes ch6, ch10a, ch11, ch13, ch17 and chw).
 *
 * @param face The face's name and size.
 * @returns How far it reaches over the baseline and under it, in points.
 */
export function titleLine(face: { family?: string; sizePt: number }): {
  readonly over: number;
  readonly under: number;
} {
  const name = face.family?.toLowerCase() ?? '';
  const { over, under } = faceLine(face);
  const gap = (FACE_GAPS.get(name) ?? 0) * face.sizePt;
  const ascent = Math.round(FACE_LINES.has(name) ? over + gap : WHOLE_ASCENT * face.sizePt);
  return { over: ascent, under: over + gap + under - ascent };
}

/**
 * How far a lying axis' labels of one line reach from it.
 *
 * @param sizePt The labels' size.
 * @returns The distance, in points.
 */
export const lineDepth = (sizePt: number): number => (GAP + LINE) * sizePt;

/**
 * How far the top of an axis label stands over its baseline: a whole number of points, as
 * Excel for Mac prints labels of 7, 8, 10, 14 and 18 pt (our probes ch11, ch17 and ch19).
 *
 * @param sizePt The label's size.
 * @param plain  Whether LibreOffice is followed.
 * @returns The distance, in points.
 */
const labelAscent = (sizePt: number, plain: boolean): number =>
  plain ? ASCENT * sizePt : Math.round(WHOLE_ASCENT * sizePt);

/** What an axis is that the distances of its labels go by. */
export interface LabelledAxis {
  /** One of a 3-D box. */
  readonly inBox?: boolean;
  /** One drawn as LibreOffice draws it. */
  readonly plain?: boolean;
}

/**
 * Where the baseline of a lying label stands against its axis.
 *
 * @param sizePt The label's size.
 * @param above  Whether it stands over the axis rather than under it.
 * @param by     Whether the axis is that of a 3-D box, and whether LibreOffice is followed.
 * @returns The distance up from the axis; negative, below it.
 */
export function baselineOffset(
  sizePt: number,
  above: boolean,
  { inBox = false, plain = false }: LabelledAxis = {},
): number {
  const ascent = labelAscent(sizePt, plain);
  if (!above) return -GAP * sizePt - ascent;
  return ((plain || inBox ? GAP : GAP_OVER) + LINE) * sizePt - ascent;
}

/**
 * How far under its place the baseline of a label beside an upright axis lies.
 *
 * @param sizePt The label's size.
 * @param by     Whether the axis is that of a 3-D box, and whether LibreOffice is followed.
 * @returns The distance, in points.
 */
export function sideDrop(
  sizePt: number,
  { inBox = false, plain = false }: LabelledAxis = {},
): number {
  if (plain) return sizePt / 3;
  return labelAscent(sizePt, plain) - (LINE / 2) * sizePt - (inBox ? 0 : SIDE_LIFT_PT);
}

/**
 * How far an upright axis' labels stand from it.
 *
 * @param sizePt The labels' size.
 * @returns The distance, in points.
 */
export const sideGap = (sizePt: number): number => SIDE_GAP * sizePt;

/** The places along an axis that are named when it names every so manieth of them. */
export interface NameStep {
  /** The places, counted from the axis' start. */
  readonly at: ReadonlyArray<number>;
  /** The least there is between two of them, in places. */
  readonly apart: number;
}

/** The names along an axis, and what they are to be fitted to. */
export interface AxisNames {
  /** The name of a place on the axis, `''` for one without. */
  readonly text: (place: number) => string;
  /** How many places it has: its categories, or the days of its dates. */
  readonly count: number;
  /**
   * The steps its names may stand apart, the closest first, where not any number
   * will do: a date axis' months and years. Absent, every place, every second…
   */
  readonly steps?: ReadonlyArray<NameStep> | undefined;
  readonly sizePt: number;
  readonly width: (text: string) => number;
  /** The width of one place. */
  readonly slot: number;
  /** §21.2.2.216 `c:txPr/a:bodyPr@rot` — the angle their author gave them, counter-clockwise. */
  readonly angleDeg?: number | undefined;
  /** §21.2.2.208 `c:tickLblSkip` — the step their author gave them. */
  readonly step?: number | undefined;
  /** Whether the names count from the far end. */
  readonly fromEnd: boolean;
  /** The most room they may take across the axis. */
  readonly roomPt: number;
}

/** The names of an axis as they are drawn. */
export interface FittedNames {
  /** Counter-clockwise, −90…90. */
  readonly angleDeg: number;
  /** The names that are drawn, by place, each on one line or on several. */
  readonly shown: ReadonlyArray<{ readonly index: number; readonly lines: ReadonlyArray<string> }>;
  /** How far from the axis they reach. */
  readonly depthPt: number;
}

/**
 * Fit an axis' names to its categories.
 *
 * What the author stated is kept. What is left to the application goes as in our
 * probes: one line while the widest name fits its category (at 0.79 of it, not at
 * 1.05); then turned, to 45° or to 90°, whichever leaves out fewer names, and 45°
 * where they leave out as many — a hundred numbers stand upright, every fifth of
 * them, and thirty names at 45°, every second. Between the two, names of several
 * words are broken at their spaces where each word fits; that, the space kept
 * between neighbours, and cutting a turned name that would leave the plot too
 * little, are not measured. Nor is how Office steps an axis of dates: its steps
 * are gone through by the same rule, and one that leaves its names room to lie
 * has them lie.
 *
 * @param names The names and their categories.
 * @returns What to draw.
 */
export function fitAxisNames(names: AxisNames): FittedNames {
  const { sizePt, slot, width, roomPt } = names;
  const line = LINE * sizePt;
  const linesOf = (place: number): Array<string> => names.text(place).split(/\r?\n/u);

  const every = (step: number): NameStep => {
    const at: Array<number> = [];
    for (let i = 0; i < names.count; i += step) at.push(names.fromEnd ? names.count - 1 - i : i);
    return { at, apart: step };
  };
  const steps = names.steps && names.steps.length > 0 ? names.steps : undefined;
  const closest = steps?.[0] ?? every(names.step ?? 1);
  const stepFor = (pitch: number): NameStep =>
    steps
      ? (steps.find((s) => s.apart * slot >= pitch) ?? steps.at(-1)!)
      : every(names.step ?? Math.max(1, Math.ceil(pitch / Math.max(slot, 0.01))));
  const named = (step: NameStep): Array<number> =>
    step.at.filter((place) => names.text(place).trim() !== '');
  let widest = 0;
  for (const place of (steps?.[0] ?? every(1)).at) {
    for (const l of linesOf(place)) widest = Math.max(widest, width(l));
  }

  const lying = (step: NameStep, room: number): FittedNames | undefined => {
    const shown = named(step).map((index) => ({
      index,
      lines: linesOf(index).flatMap((l) => (width(l) <= room ? [l] : wrapAtSpaces(l, room, width))),
    }));
    const broken = shown.some((s) => s.lines.length > linesOf(s.index).length);
    const most = shown.reduce((m, s) => Math.max(m, s.lines.length), 1);
    const depthPt = GAP * sizePt + most * line;
    if (broken && depthPt > roomPt) return undefined;
    return shown.every((s) => s.lines.every((l) => width(l) <= room))
      ? { angleDeg: 0, shown, depthPt }
      : undefined;
  };
  const turned = (angleDeg: number, step: NameStep): FittedNames => {
    const { cos, sin } = turn(angleDeg);
    // What is left of the room when a name of no width stands in it.
    const longest = (roomPt - GAP * sizePt - line * cos) / Math.max(Math.abs(sin), 0.01);
    let reach = 0;
    const shown = named(step).map((index) => {
      const text = cutTo(linesOf(index).join(' '), Math.max(longest, 3 * sizePt), width);
      reach = Math.max(reach, width(text));
      return { index, lines: [text] };
    });
    return {
      angleDeg,
      shown,
      depthPt: GAP * sizePt + line * cos + reach * Math.abs(sin),
    };
  };

  const stated = names.angleDeg;
  if (stated !== undefined && Math.abs(stated) >= 1) {
    const sin = Math.abs(turn(stated).sin);
    // Side by side a step apart, or, turned but a little, end to end.
    const pitch = Math.min(
      Math.max(line, (PITCH_AT_45 * Math.SQRT1_2 * sizePt) / sin),
      widest * turn(stated).cos + line * sin,
    );
    return turned(stated, stepFor(pitch));
  }
  // One name alone has no neighbour to keep clear of.
  const roomAt = (step: NameStep): number =>
    step.apart * slot - (step.at.length <= 1 ? 0 : BETWEEN * sizePt);
  const straight = lying(closest, roomAt(closest));
  if (straight) return straight;
  if (stated !== undefined) {
    // Told to lie, they do, and as many as there is room for.
    const step = stepFor(widest + BETWEEN * sizePt);
    return (
      lying(step, Math.max(widest, step.apart * slot)) ?? { angleDeg: 0, shown: [], depthPt: 0 }
    );
  }
  const at45 = stepFor(PITCH_AT_45 * sizePt);
  const at90 = stepFor(line);
  const crowded = PITCH_AT_45 * sizePt > at45.apart * slot + 1e-6;
  const [angle, step] = at45.apart > at90.apart || crowded ? [90, at90] : [45, at45];
  return (steps && lying(step, roomAt(step))) ?? turned(angle, step);
}

/** One line of a name where it is to be drawn: its anchor, on the baseline. */
export interface PlacedName {
  readonly x: number;
  readonly y: number;
  readonly align: 'left' | 'center' | 'right';
}

/**
 * Place one line of a name against its axis.
 *
 * @param fitted The names' angle.
 * @param sizePt Their size.
 * @param above  Whether they stand over the axis rather than under it.
 * @param line   Which line of the name it is, and of how many.
 * @param by     Whether the axis is that of a 3-D box, and whether LibreOffice is followed.
 * @returns Its anchor, from the axis under the middle of its category.
 */
export function placeName(
  { angleDeg }: Pick<FittedNames, 'angleDeg'>,
  sizePt: number,
  above: boolean,
  line: { readonly at: number; readonly of: number } = { at: 0, of: 1 },
  by: LabelledAxis = {},
): PlacedName {
  if (angleDeg === 0) {
    const down = above ? line.at - (line.of - 1) : line.at;
    return {
      x: 0,
      y: baselineOffset(sizePt, above, by) - down * LINE * sizePt,
      align: 'center',
    };
  }
  const { cos, sin } = turn(angleDeg);
  // The middle of the end nearest the axis, then across to the baseline.
  const middle = (above ? 1 : -1) * (GAP + (LINE / 2) * cos) * sizePt;
  const toBaseline = (ASCENT - LINE / 2) * sizePt;
  return {
    x: toBaseline * sin,
    y: middle - toBaseline * cos,
    align: angleDeg > 0 === above ? 'left' : 'right',
  };
}

/**
 * How far a name reaches to each side of the middle of its category.
 *
 * @param angleDeg Its angle.
 * @param sizePt   Its size.
 * @param widthPt  The width of its widest line.
 * @param above    Whether it stands over the axis rather than under it.
 * @returns The reach to the left and to the right.
 */
export function nameReach(
  angleDeg: number,
  sizePt: number,
  widthPt: number,
  above: boolean,
): { left: number; right: number } {
  if (angleDeg === 0) return { left: widthPt / 2, right: widthPt / 2 };
  const { cos, sin } = turn(angleDeg);
  const near = (LINE / 2) * sizePt * Math.abs(sin);
  const far = widthPt * cos + near;
  return angleDeg > 0 === above ? { left: near, right: far } : { left: far, right: near };
}

/**
 * Where a plot is to begin and end for its names to stay inside the chart: a
 * name turned to 45° ends under its category and begins far to the left of it,
 * and Excel moves the plot in until the first of them is clear of the edge.
 *
 * @param names  The names as fitted.
 * @param width  The measurer.
 * @param sizePt Their size.
 * @param above  Whether they stand over the axis rather than under it.
 * @param share  How far along the plot a place stands, 0 to 1.
 * @param plot   Where the plot begins and ends.
 * @param edges  How far to each side the names may reach.
 * @returns Where the plot begins and ends, never leaving it less than a third
 *          of the width between the edges.
 */
export function roomForNames(
  names: FittedNames,
  width: (text: string) => number,
  sizePt: number,
  above: boolean,
  share: (place: number) => number,
  plot: readonly [number, number],
  edges: readonly [number, number],
): readonly [number, number] {
  let [from, to] = plot;
  const across = edges[1] - edges[0];
  for (const { index, lines } of names.shown) {
    const at = share(index);
    const widest = lines.reduce((m, l) => Math.max(m, width(l)), 0);
    const reach = nameReach(names.angleDeg, sizePt, widest, above);
    // One at an end of the plot does not move with the other.
    if (at < 1) from = Math.max(from, (edges[0] + reach.left - plot[1] * at) / (1 - at));
    if (at > 0) to = Math.min(to, (edges[1] - reach.right - plot[0] * (1 - at)) / at);
  }
  return [Math.min(from, edges[0] + across / 3), Math.max(to, edges[1] - across / 3)];
}

/**
 * How far a plot stands from the chart's edge on one side: past the legend and
 * the chart's title as far as it would from the edge itself (our probe ch6).
 *
 * @param bandPt   What the legend and the chart's title take there.
 * @param labelsPt What the labels of an axis take there.
 * @param leastPt  What a side without labels keeps.
 * @param titlePt  What an axis' own title takes there.
 * @returns The distance, in points.
 */
export const sideMargin = (
  bandPt: number,
  labelsPt: number,
  leastPt: number = PLOT_MARGIN_PT,
  titlePt = 0,
): number =>
  bandPt +
  (titlePt > 0
    ? AXIS_TITLE_MARGIN_PT + titlePt + labelsPt
    : labelsPt > 0
      ? LABEL_MARGIN_PT + labelsPt
      : leastPt);

function turn(angleDeg: number): { cos: number; sin: number } {
  const rad = (angleDeg * Math.PI) / 180;
  return { cos: Math.abs(angleDeg) === 90 ? 0 : Math.cos(rad), sin: Math.sin(rad) };
}

/**
 * Break a line at its spaces into lines no wider than `room`, where a break allows.
 *
 * @param line  The line.
 * @param room  The width its lines may take.
 * @param width The measurer.
 * @returns The lines, in order.
 */
export function wrapAtSpaces(
  line: string,
  room: number,
  width: (t: string) => number,
): Array<string> {
  const words = line.split(' ');
  const out: Array<string> = [];
  let cur = '';
  for (const word of words) {
    const longer = cur ? `${cur} ${word}` : word;
    if (cur && width(longer) > room) {
      out.push(cur);
      cur = word;
    } else {
      cur = longer;
    }
  }
  out.push(cur);
  return out;
}

/** {@link wrapAtSpaces}, a word wider than the room broken in it too. */
export function wrapWithin(
  text: string,
  room: number,
  width: (t: string) => number,
): Array<string> {
  return wrapAtSpaces(text, room, width).flatMap((line) => {
    if (width(line) <= room) return [line];
    const out: Array<string> = [];
    let cur = '';
    for (const char of line) {
      if (cur && width(cur + char) > room) {
        out.push(cur);
        cur = '';
      }
      cur += char;
    }
    return [...out, cur];
  });
}

/**
 * The first of a text's lines, the last of them ending in "…" where some are cut:
 * at a word, as Excel for Mac cuts the names of our probe rad2.
 *
 * @param lines The lines, each within the room.
 * @param most  How many to keep.
 * @param room  The width the last may take with its "…".
 * @param width The measurer.
 * @returns The lines kept.
 */
export function cutToLines(
  lines: ReadonlyArray<string>,
  most: number,
  room: number,
  width: (t: string) => number,
): Array<string> {
  if (lines.length <= most) return [...lines];
  const kept = lines.slice(0, most);
  let last = kept.pop()!;
  while (width(`${last}…`) > room && last.length > 1) {
    const word = last.lastIndexOf(' ');
    last = word > 0 ? last.slice(0, word) : [...last].slice(0, -1).join('');
  }
  return [...kept, `${last}…`];
}

/** `text`, or as much of it as fits `room` with an ellipsis after it. */
function cutTo(text: string, room: number, width: (t: string) => number): string {
  if (width(text) <= room) return text;
  const chars = [...text];
  let lo = 0;
  let hi = chars.length;
  const cut = (n: number): string => `${chars.slice(0, n).join('').trimEnd()}…`;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (width(cut(mid)) <= room) lo = mid;
    else hi = mid - 1;
  }
  return cut(lo);
}
