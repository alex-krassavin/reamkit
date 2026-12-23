import type {
  Place,
  PresetBox,
  PresetDrawing,
  PresetPen,
  TextSides,
} from '@/core/drawingml/preset-pen';
import { clamp } from '@/core/drawingml/preset-pen';

/** Which way an arrow points, among those that are one drawing turned. */
export type Way = 'right' | 'left' | 'up' | 'down';

/**
 * A drawing that is made pointing to the right, laid the way it is to point:
 * `u` counts along it from its tail to its tip, `v` across it.
 */
export interface Laid {
  readonly length: number;
  readonly breadth: number;
  readonly at: (u: number, v: number) => Place;
  /** The rectangle between two places of the drawing. */
  readonly sides: (from: Place, to: Place) => TextSides;
  /** An arc of an ellipse of `ru` along the drawing by `rv` across it. */
  readonly arc: (pen: PresetPen, ru: number, rv: number, from: number, sweep: number) => PresetPen;
}

export const laid = ({ w, h }: PresetBox, way: Way): Laid => {
  const level = way === 'right' || way === 'left';
  const back = way === 'left' || way === 'up';
  const [length, breadth] = level ? [w, h] : [h, w];
  const at = (u: number, v: number): Place => {
    const along = back ? length - u : u;
    return level ? [along, v] : [v, along];
  };
  const sides = (from: Place, to: Place): TextSides => {
    const [[x1, y1], [x2, y2]] = [at(...from), at(...to)];
    return {
      left: Math.min(x1, x2),
      top: Math.min(y1, y2),
      right: Math.max(x1, x2),
      bottom: Math.max(y1, y2),
    };
  };
  const arc: Laid['arc'] = (pen, ru, rv, from, sweep) => {
    if (level) return back ? pen.arc(ru, rv, 180 - from, -sweep) : pen.arc(ru, rv, from, sweep);
    return back ? pen.arc(rv, ru, from - 90, sweep) : pen.arc(rv, ru, 90 - from, -sweep);
  };
  return { length, breadth, at, sides, arc };
};

/** The guides most arrows have: how thick a shaft is, how far a head stands out, how long it is. */
interface Heads {
  /** Half the shaft's thickness. */
  readonly shaft: number;
  /** Half the head's breadth. */
  readonly wing: number;
  readonly head: number;
}

/**
 * The three of them as shares of the shorter side: a head no broader than twice
 * `widest`, a shaft no thicker than its head, a head no longer than what
 * `longest` leaves it.
 */
const headsOf = (
  box: PresetBox,
  otherwise: number,
  widest: number,
  longest: (wing: number) => number,
): Heads => {
  const wing = clamp(box.share('adj2', otherwise), 0, widest);
  const shaft = clamp(box.share('adj1', otherwise), 0, 2 * wing) / 2;
  const head = clamp(box.share('adj3', otherwise), 0, longest(wing));
  return { shaft: shaft * box.ss, wing: wing * box.ss, head: head * box.ss };
};

/** How far down a head's slant its shaft's edge meets it. */
const underHead = ({ shaft, wing, head }: Heads): number => (wing > 0 ? (shaft * head) / wing : 0);

/** An arrow with a head at both ends, of a shaft and heads that are shares of the box. */
const doubleArrow =
  (way: 'right' | 'down'): PresetDrawing =>
  (box) => {
    const { length, breadth, at, sides } = laid(box, way);
    const head = box.ss * clamp(box.share('adj2', 50000), 0, length / 2 / box.ss);
    const [mid, shaft] = [breadth / 2, (breadth * clamp(box.share('adj1', 50000), 0, 1)) / 2];
    const under = (shaft * head) / mid;
    return {
      paths: [
        box.polygon([
          at(0, mid),
          at(head, 0),
          at(head, mid - shaft),
          at(length - head, mid - shaft),
          at(length - head, 0),
          at(length, mid),
          at(length - head, breadth),
          at(length - head, mid + shaft),
          at(head, mid + shaft),
          at(head, breadth),
        ]),
      ],
      text: sides([under, mid - shaft], [length - under, mid + shaft]),
    };
  };

/** A right arrow, its tail cut into a notch as deep as its shaft runs under its head. */
const notched: PresetDrawing = (box) => {
  const { w, h, ss, vc } = box;
  const shaft = (h * clamp(box.share('adj1', 50000), 0, 1)) / 2;
  const head = ss * clamp(box.share('adj2', 50000), 0, w / ss);
  const under = (shaft * head) / vc;
  return {
    paths: [
      box.polygon([
        [0, vc - shaft],
        [w - head, vc - shaft],
        [w - head, 0],
        [w, vc],
        [w - head, h],
        [w - head, vc + shaft],
        [0, vc + shaft],
        [under, vc],
      ]),
    ],
    text: { left: under, top: vc - shaft, right: w - under, bottom: vc + shaft },
  };
};

/** A right arrow behind two stripes, a thin one at its very tail. */
const striped: PresetDrawing = (box) => {
  const { w, h, ss, vc } = box;
  const [thin, tail] = [ss / 32, (ss * 5) / 32];
  const shaft = (h * clamp(box.share('adj1', 50000), 0, 1)) / 2;
  const head = ss * clamp(box.share('adj2', 50000), 0, ((27 / 32) * w) / ss);
  const [top, foot] = [vc - shaft, vc + shaft];
  const stripe = (pen: PresetPen, left: number, right: number): PresetPen =>
    pen.move(left, top).line([right, top], [right, foot], [left, foot]).close();
  const pen = stripe(stripe(box.pen(), 0, thin), 2 * thin, 4 * thin)
    .move(tail, top)
    .line([w - head, top], [w - head, 0], [w, vc], [w - head, h], [w - head, foot], [tail, foot])
    .close();
  const text = { left: tail, top, right: w - (shaft * head) / vc, bottom: foot };
  return { paths: [pen.path()], text };
};

/** Two arrows out of one corner, to the left and up. */
const leftUp: PresetDrawing = (box) => {
  const { w, h } = box;
  const heads = headsOf(box, 25000, 0.5, (wing) => 1 - 2 * wing);
  const { shaft, wing, head } = heads;
  const [x, y] = [w - wing, h - wing];
  return {
    paths: [
      box.polygon([
        [0, y],
        [head, y - wing],
        [head, y - shaft],
        [x - shaft, y - shaft],
        [x - shaft, head],
        [x - wing, head],
        [x, 0],
        [w, head],
        [x + shaft, head],
        [x + shaft, y + shaft],
        [head, y + shaft],
        [head, h],
      ]),
    ],
    text: { left: underHead(heads), top: y - shaft, right: x, bottom: y + shaft },
  };
};

/** An arrow with a head at both ends and a third going up from its middle. */
const leftRightUp: PresetDrawing = (box) => {
  const { w, h, hc } = box;
  const heads = headsOf(box, 25000, 0.5, (wing) => 0.5 - wing);
  const { shaft, wing, head } = heads;
  const y = h - wing;
  const under = underHead(heads);
  return {
    paths: [
      box.polygon([
        [0, y],
        [head, y - wing],
        [head, y - shaft],
        [hc - shaft, y - shaft],
        [hc - shaft, head],
        [hc - wing, head],
        [hc, 0],
        [hc + wing, head],
        [hc + shaft, head],
        [hc + shaft, y - shaft],
        [w - head, y - shaft],
        [w - head, y - wing],
        [w, y],
        [w - head, h],
        [w - head, y + shaft],
        [head, y + shaft],
        [head, h],
      ]),
    ],
    text: { left: under, top: y - shaft, right: w - under, bottom: y + shaft },
  };
};

/** The outline of arrows out of a middle block on some of its sides, the way the clock goes. */
const armsRound = (
  { w, h, hc, vc }: PresetBox,
  { shaft, wing, head }: Heads,
  halfW: number,
  halfH: number,
): ReadonlyArray<Place> => [
  [0, vc],
  [head, vc - wing],
  [head, vc - shaft],
  [hc - halfW, vc - shaft],
  [hc - halfW, vc - halfH],
  [hc - shaft, vc - halfH],
  [hc - shaft, head],
  [hc - wing, head],
  [hc, 0],
  [hc + wing, head],
  [hc + shaft, head],
  [hc + shaft, vc - halfH],
  [hc + halfW, vc - halfH],
  [hc + halfW, vc - shaft],
  [w - head, vc - shaft],
  [w - head, vc - wing],
  [w, vc],
  [w - head, vc + wing],
  [w - head, vc + shaft],
  [hc + halfW, vc + shaft],
  [hc + halfW, vc + halfH],
  [hc + shaft, vc + halfH],
  [hc + shaft, h - head],
  [hc + wing, h - head],
  [hc, h],
  [hc - wing, h - head],
  [hc - shaft, h - head],
  [hc - shaft, vc + halfH],
  [hc - halfW, vc + halfH],
  [hc - halfW, vc + shaft],
  [head, vc + shaft],
  [head, vc + wing],
];

const quad: PresetDrawing = (box) => {
  const { w, vc } = box;
  const heads = headsOf(box, 22500, 0.5, (wing) => 0.5 - wing);
  const { shaft } = heads;
  const under = underHead(heads);
  return {
    paths: [box.polygon(armsRound(box, heads, shaft, shaft))],
    text: { left: under, top: vc - shaft, right: w - under, bottom: vc + shaft },
  };
};

const quadCallout: PresetDrawing = (box) => {
  const { w, h, ss, hc, vc } = box;
  const heads = headsOf(box, 18515, 0.5, (wing) => 0.5 - wing);
  const least = (2 * heads.shaft) / ss;
  const block = clamp(box.share('adj4', 48123), least, 1 - (2 * heads.head) / ss) / 2;
  const [dx, dy] = [w * block, h * block];
  return {
    paths: [box.polygon(armsRound(box, heads, dx, dy))],
    text: { left: hc - dx, top: vc - dy, right: hc + dx, bottom: vc + dy },
  };
};

/** A block with an arrow out of one side, its text in the block. */
const callout =
  (way: Way): PresetDrawing =>
  (box) => {
    const { length, breadth, at, sides } = laid(box, way);
    const { ss } = box;
    const heads = headsOf(box, 25000, breadth / 2 / ss, () => length / ss);
    const { shaft, wing, head } = heads;
    const block = length * clamp(box.share('adj4', 64977), 0, 1 - head / length);
    const mid = breadth / 2;
    return {
      paths: [
        box.polygon([
          at(0, 0),
          at(block, 0),
          at(block, mid - shaft),
          at(length - head, mid - shaft),
          at(length - head, mid - wing),
          at(length, mid),
          at(length - head, mid + wing),
          at(length - head, mid + shaft),
          at(block, mid + shaft),
          at(block, breadth),
          at(0, breadth),
        ]),
      ],
      text: sides([0, 0], [block, breadth]),
    };
  };

/** A block between two arrows. */
const doubleCallout =
  (way: 'right' | 'down'): PresetDrawing =>
  (box) => {
    const { length, breadth, at, sides } = laid(box, way);
    const { ss } = box;
    const heads = headsOf(box, 25000, breadth / 2 / ss, () => length / 2 / ss);
    const { shaft, wing, head } = heads;
    const block = (length * clamp(box.share('adj4', 48123), 0, 1 - (2 * head) / length)) / 2;
    const [mid, from, to] = [breadth / 2, length / 2 - block, length / 2 + block];
    return {
      paths: [
        box.polygon([
          at(0, mid),
          at(head, mid - wing),
          at(head, mid - shaft),
          at(from, mid - shaft),
          at(from, 0),
          at(to, 0),
          at(to, mid - shaft),
          at(length - head, mid - shaft),
          at(length - head, mid - wing),
          at(length, mid),
          at(length - head, mid + wing),
          at(length - head, mid + shaft),
          at(to, mid + shaft),
          at(to, breadth),
          at(from, breadth),
          at(from, mid + shaft),
          at(head, mid + shaft),
          at(head, mid + wing),
        ]),
      ],
      text: sides([from, 0], [to, breadth]),
    };
  };

/** Up from the foot and round to the right. */
const bent: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const { shaft, wing, head } = headsOf(box, 25000, 0.5, () => 0.5);
  const [thick, top] = [2 * shaft, wing - shaft];
  const longest = Math.min(w - head, h - top);
  const bend = clamp(box.share('adj4', 43750), 0, longest / ss) * ss;
  const inner = Math.max(bend - thick, 0);
  return {
    paths: [
      box
        .pen()
        .move(0, h)
        .line([0, top + bend])
        .arc(bend, bend, 180, 90)
        .line([w - head, top], [w - head, 0], [w, wing], [w - head, 2 * wing])
        .line([w - head, top + thick], [thick + inner, top + thick])
        .arc(inner, inner, 270, -90)
        .line([thick, h])
        .close()
        .path(),
    ],
  };
};

/** Up from the foot, round and down again. */
const uTurn: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const { shaft, wing, head } = headsOf(box, 25000, 0.25, () => Infinity);
  const thick = 2 * shaft;
  const long = Math.min(head, h - thick);
  const tip = h * clamp(box.share('adj5', 75000), (thick + long) / h, 1);
  const right = w - wing + shaft;
  const neck = tip - long;
  const bend = clamp(box.share('adj4', 43750), 0, Math.min(right / 2, neck) / ss) * ss;
  const inner = Math.max(bend - thick, 0);
  return {
    paths: [
      box
        .pen()
        .move(0, h)
        .line([0, bend])
        .arc(bend, bend, 180, 90)
        .line([right - bend, 0])
        .arc(bend, bend, 270, 90)
        .line([right, neck], [w, neck], [w - wing, tip], [w - 2 * wing, neck])
        .line([right - thick, neck], [right - thick, thick + inner])
        .arc(inner, inner, 0, -90)
        .line([thick + inner, thick])
        .arc(inner, inner, 270, -90)
        .line([thick, h])
        .close()
        .path(),
    ],
  };
};

/** Along the foot to the right, and up. */
const bentUp: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const thick = ss * clamp(box.share('adj1', 25000), 0, 0.5);
  const wing = ss * clamp(box.share('adj2', 25000), 0, 0.5);
  const head = ss * clamp(box.share('adj3', 25000), 0, 0.5);
  const x = w - wing;
  return {
    paths: [
      box.polygon([
        [0, h - thick],
        [x - thick / 2, h - thick],
        [x - thick / 2, head],
        [x - wing, head],
        [x, 0],
        [w, head],
        [x + thick / 2, head],
        [x + thick / 2, h],
        [0, h],
      ]),
    ],
    text: { left: 0, top: h - thick, right: x + thick / 2, bottom: h },
  };
};

/** A swash that broadens from the foot of the box to a head at its right. */
const swoosh: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const thick = h * clamp(box.share('adj1', 25000), 0.00001, 0.75);
  const x = w - ss * clamp(box.share('adj2', 16667), 0, (0.7 * w) / ss);
  const lean = Math.tan(Math.PI / 28);
  const [y, wing] = [ss / 8, ss / 8];
  const [endX, endY] = [x + thick * lean, y + thick];
  const foot = endY + wing;
  return {
    paths: [
      box
        .pen()
        .move(0, h)
        .bow([w / 6, h / 3], [x, y])
        .line([x - wing * lean, 0], [w, foot / 2 - h / 20], [endX + wing * lean, foot])
        .line([endX, endY])
        .bow([w / 4, endY + h / 12], [0, h])
        .close()
        .path(),
    ],
  };
};

/** §20.1.10.55 — the arrows made of straight shafts and quarter turns. */
export const ARROWS: Readonly<Record<string, PresetDrawing>> = {
  leftRightArrow: doubleArrow('right'),
  upDownArrow: doubleArrow('down'),
  notchedRightArrow: notched,
  stripedRightArrow: striped,
  leftUpArrow: leftUp,
  leftRightUpArrow: leftRightUp,
  quadArrow: quad,
  rightArrowCallout: callout('right'),
  leftArrowCallout: callout('left'),
  upArrowCallout: callout('up'),
  downArrowCallout: callout('down'),
  leftRightArrowCallout: doubleCallout('right'),
  upDownArrowCallout: doubleCallout('down'),
  quadArrowCallout: quadCallout,
  bentArrow: bent,
  uturnArrow: uTurn,
  bentUpArrow: bentUp,
  swooshArrow: swoosh,
};
