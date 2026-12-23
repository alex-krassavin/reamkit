import type { Place, PresetBox, PresetDrawing, PresetPen } from '@/core/drawingml/preset-pen';
import { clamp } from '@/core/drawingml/preset-pen';

/** How much of its box a sign takes, across and down. */
const REACH = 0.7349;

const block = (pen: PresetPen, left: number, top: number, right: number, foot: number): PresetPen =>
  pen.move(left, top).line([right, top], [right, foot], [left, foot]).close();

const bars = ({ w, hc }: PresetBox): readonly [left: number, right: number] => [
  hc - (w * REACH) / 2,
  hc + (w * REACH) / 2,
];

const mathPlus: PresetDrawing = (box) => {
  const { h, ss, hc, vc } = box;
  const [left, right] = bars(box);
  const [top, foot] = [vc - (h * REACH) / 2, vc + (h * REACH) / 2];
  const half = (ss * clamp(box.share('adj1', 23520), 0, REACH)) / 2;
  return {
    paths: [
      box.polygon([
        [left, vc - half],
        [hc - half, vc - half],
        [hc - half, top],
        [hc + half, top],
        [hc + half, vc - half],
        [right, vc - half],
        [right, vc + half],
        [hc + half, vc + half],
        [hc + half, foot],
        [hc - half, foot],
        [hc - half, vc + half],
        [left, vc + half],
      ]),
    ],
    text: { left, top: vc - half, right, bottom: vc + half },
  };
};

const mathMinus: PresetDrawing = (box) => {
  const { h, vc } = box;
  const [left, right] = bars(box);
  const half = (h * clamp(box.share('adj1', 23520), 0, 1)) / 2;
  const text = { left, top: vc - half, right, bottom: vc + half };
  return {
    paths: [
      block(box.pen(), left, vc - half, right, vc + half)
        .close()
        .path(),
    ],
    text,
  };
};

/** Two bars along the diagonals, a little over half as long as these. */
const mathMultiply: PresetDrawing = (box) => {
  const { w, h, ss, hc, vc } = box;
  const share = 0.51965;
  const half = (ss * clamp(box.share('adj1', 23520), 0, share)) / 2;
  const diagonal = Math.hypot(w, h);
  const [cos, sin] = [w / diagonal, h / diagonal];
  // The middle of the bar's end at the top left, and that end's two corners.
  const [x, y] = [(w * (1 - share)) / 2, (h * (1 - share)) / 2];
  const [low, high]: [Place, Place] = [
    [x - sin * half, y + cos * half],
    [x + sin * half, y - cos * half],
  ];
  const inTop = high[1] + ((hc - high[0]) * h) / w;
  const inLeft = low[0] + ((vc - low[1]) * w) / h;
  return {
    paths: [
      box.polygon([
        low,
        high,
        [hc, inTop],
        [w - high[0], high[1]],
        [w - low[0], low[1]],
        [w - inLeft, vc],
        [w - low[0], h - low[1]],
        [w - high[0], h - high[1]],
        [hc, h - inTop],
        [high[0], h - high[1]],
        [low[0], h - low[1]],
        [inLeft, vc],
      ]),
    ],
    text: { left: low[0], top: high[1], right: w - low[0], bottom: h - high[1] },
  };
};

/** A bar between two dots. */
const mathDivide: PresetDrawing = (box) => {
  const { w, h, hc, vc } = box;
  const [left, right] = bars(box);
  const thick = clamp(box.share('adj1', 23520), 0.01, REACH / 2);
  const most = Math.min((REACH - thick) / 4, ((REACH / 2) * w) / h);
  const dot = clamp(box.share('adj3', 11760), 0.01, most);
  const gap = clamp(box.share('adj2', 5880), 0, REACH - 4 * dot - thick);
  const [half, r] = [(h * thick) / 2, h * dot];
  const away = half + h * gap + r;
  const pen = block(box.pen(), left, vc - half, right, vc + half);
  for (const y of [vc - away, vc + away])
    pen
      .move(hc, y - r)
      .arc(r, r, 270, 360)
      .close();
  return { paths: [pen.path()], text: { left, top: vc - half, right, bottom: vc + half } };
};

/** The heights of the two bars of an equals sign. */
const twoBars = (
  box: PresetBox,
  gapName: string,
  thickest: number,
): readonly [number, number, number, number] => {
  const { h, vc } = box;
  const thick = clamp(box.share('adj1', 23520), 0, thickest);
  const half = (h * clamp(box.share(gapName, 11760), 0, 1 - 2 * thick)) / 2;
  return [vc - half - h * thick, vc - half, vc + half, vc + half + h * thick];
};

const mathEqual: PresetDrawing = (box) => {
  const [left, right] = bars(box);
  const [a, b, c, d] = twoBars(box, 'adj2', REACH / 2);
  return {
    paths: [block(block(box.pen(), left, a, right, b), left, c, right, d).path()],
    text: { left, top: a, right, bottom: d },
  };
};

/** An equals sign struck through by a bar as thick as its own, square at its ends. */
const mathNotEqual: PresetDrawing = (box) => {
  const { w, h, hc, vc } = box;
  const [left, right] = bars(box);
  const [a, b, c, d] = twoBars(box, 'adj3', 0.5);
  const lean = ((clamp(box.angle('adj2', 110), 70, 110) - 90) * Math.PI) / 180;
  const thick = b - a;
  const wide = thick / Math.cos(lean);
  // The bar's left edge at a height.
  const at = (y: number): number => hc + Math.tan(lean) * (vc - y) - wide / 2;
  // Its end at the top: the corner that touches the box, and the other below it.
  const over: Place = [thick * Math.cos(lean), thick * Math.abs(Math.sin(lean))];
  const [first, second]: [Place, Place] =
    lean > 0
      ? [
          [at(0), 0],
          [at(0) + over[0], over[1]],
        ]
      : [
          [at(0) + wide - over[0], over[1]],
          [at(0) + wide, 0],
        ];
  const opposite = ([x, y]: Place): Place => [w - x, h - y];
  return {
    paths: [
      box.polygon([
        [left, a],
        [at(a), a],
        first,
        second,
        [at(a) + wide, a],
        [right, a],
        [right, b],
        [at(b) + wide, b],
        [at(c) + wide, c],
        [right, c],
        [right, d],
        [at(d) + wide, d],
        opposite(first),
        opposite(second),
        [at(d), d],
        [left, d],
        [left, c],
        [at(c), c],
        [at(b), b],
        [left, b],
      ]),
    ],
    text: { left, top: a, right, bottom: d },
  };
};

/** §20.1.10.55 — the signs of arithmetic. */
export const MATH_SIGNS: Readonly<Record<string, PresetDrawing>> = {
  mathPlus,
  mathMinus,
  mathMultiply,
  mathDivide,
  mathEqual,
  mathNotEqual,
};
