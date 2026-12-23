import type {
  Place,
  PresetBox,
  PresetDrawing,
  PresetPen,
  TextSides,
} from '@/core/drawingml/preset-pen';
import { FACE_ONLY, LINE_ONLY, clamp } from '@/core/drawingml/preset-pen';

const inDegrees = (radians: number): number => (radians * 180) / Math.PI;
const inRadians = (angle: number): number => (angle * Math.PI) / 180;
/** An angle or a sweep taken round to between nought and a whole turn. */
const roundTo360 = (angle: number): number => ((angle % 360) + 360) % 360;

/** The places of a line, back and forth: `[x, y, x, y, …]` in pairs. */
const inPairs = (numbers: ReadonlyArray<number>): ReadonlyArray<Place> =>
  Array.from({ length: numbers.length / 2 }, (_, i) => [numbers[2 * i]!, numbers[2 * i + 1]!]);

// The outlines below that no adjust value changes stand in a grid of 21600 by
// 21600 over their box, and so were read off Excel's print of them.
const LIGHTNING = [
  8472, 0, 12860, 6080, 11050, 6797, 16577, 12007, 14767, 12877, 21600, 21600, 10012, 14915, 12222,
  13987, 5022, 9705, 7602, 8382, 0, 3890,
];
const BURST_1 = [
  10800, 5800, 14522, 0, 14155, 5325, 18380, 4457, 16702, 7315, 21097, 8137, 17607, 10475, 21600,
  13290, 16837, 12942, 18145, 18095, 14020, 14457, 13247, 19737, 10532, 14935, 8485, 21600, 7715,
  15627, 4762, 17617, 5667, 13937, 135, 14587, 3722, 11775, 0, 8615, 4627, 7617, 370, 2295, 7312,
  6320, 8352, 2295,
];
const BURST_2 = [
  11462, 4342, 14790, 0, 14525, 5777, 18007, 3172, 16380, 6532, 21600, 6645, 16985, 9402, 18270,
  11290, 16380, 12310, 18877, 15632, 14640, 14350, 14942, 17370, 12180, 15935, 11612, 18842, 9872,
  17370, 8700, 19712, 7527, 18125, 4917, 21600, 4805, 18240, 1285, 17825, 3330, 15370, 0, 12877,
  3935, 11592, 1172, 8270, 5372, 7817, 4502, 3625, 8550, 6382, 9722, 1887,
];

const fixed =
  (
    numbers: ReadonlyArray<number>,
    text: readonly [number, number, number, number],
  ): PresetDrawing =>
  (box) => {
    const [left, top, right, bottom] = text.map((v) => v / 21600) as [
      number,
      number,
      number,
      number,
    ];
    return {
      paths: [box.gridPolygon(21600, 21600, inPairs(numbers))],
      text: box.inset(left, top, 1 - right, 1 - bottom),
    };
  };

/** Eight rays round an ellipse, a quarter of the way in from its rim to theirs. */
const sun: PresetDrawing = (box) => {
  const { w, h } = box;
  const rim = clamp(box.share('adj', 25000), 0.125, 0.46875);
  const deep = 0.5 - rim;
  const at = (far: number, angle: number): Place => [
    0.5 + far * Math.cos(inRadians(angle)),
    0.5 + far * Math.sin(inRadians(angle)),
  ];
  const pen = box.pen(1, 1);
  for (let ray = 0; ray < 8; ray++) {
    const angle = ray * 45;
    const tip = at(0.5, angle);
    const foot = (side: number): Place => {
      const [x, y] = at(deep, angle + side * 22.5);
      return [(tip[0] + 3 * x) / 4, (tip[1] + 3 * y) / 4];
    };
    pen
      .move(...tip)
      .line(foot(1), foot(-1))
      .close();
  }
  pen.move(rim, 0.5).arc(deep, deep, 180, 360).close();
  return { paths: [pen.path()], text: box.insideEllipse(deep * w, deep * h) };
};

/** Two arcs through the box's right corners, the inner one as far in as its guide says. */
const moon: PresetDrawing = (box) => {
  const { w, h, vc } = box;
  const a = clamp(box.share('adj', 50000), 0, 0.875);
  // In a frame of the width across and half the height down, both arcs are of circles.
  const middle = (2 - a * a) / (2 * (1 - a));
  const [rx, ry] = [(middle - a) * w, (middle - a) * vc];
  const from = inDegrees(Math.atan2(vc, (1 - middle) * w));
  const left = a * (1 - Math.SQRT1_2);
  const dy = vc * Math.sqrt(1 - (1 - left) ** 2);
  return {
    paths: [
      box
        .pen()
        .move(w, h)
        .arc(w, vc, 90, 180)
        .arc(rx, ry, -from, -2 * (180 - from))
        .close()
        .path(),
    ],
    text: { left: left * w, top: vc - dy, right: a * w, bottom: vc + dy },
  };
};

const heart: PresetDrawing = (box) => ({
  paths: [
    box
      .pen(48, 12)
      .move(24, 3)
      .curve([34, -4], [73, 3], [24, 12])
      .curve([-25, 3], [14, -4], [24, 3])
      .close()
      .path(),
  ],
  text: box.inset(1 / 6, 1 / 4, 1 / 6, 1 / 3),
});

/** A rim with a hole in it, seen from above, over a spout a quarter of its size. */
const funnel: PresetDrawing = (box) => {
  const { w, h, ss, hc } = box;
  const [rx, ry, lip] = [w / 2, h / 4, ss / 20];
  // The rim is left eight degrees past its widest, by its own measure.
  const slant = inDegrees(Math.atan2(ry * Math.sin(inRadians(8)), rx * Math.cos(inRadians(8))));
  const seen = Math.hypot(Math.cos(inRadians(slant)) / rx, Math.sin(inRadians(slant)) / ry);
  const [dx, dy] = [Math.cos(inRadians(slant)) / seen, Math.sin(inRadians(slant)) / seen];
  return {
    paths: [
      box
        .pen()
        .move(hc - dx, ry + dy)
        .arc(rx, ry, 180 - slant, 180 + 2 * slant)
        .line([hc + dx / 4, h - ry / 4 + dy / 4])
        .arc(rx / 4, ry / 4, slant, 180 - 2 * slant)
        .close()
        .move(lip, ry)
        .arc(rx - lip, ry - lip, 180, -360)
        .close()
        .path(),
    ],
  };
};

/** A ring with a bar across it from the top left to the bottom right. */
const noSmoking: PresetDrawing = (box) => {
  const { w, h, ss, hc, vc } = box;
  const thick = ss * clamp(box.share('adj', 18750), 0, 0.5);
  const [rx, ry] = [hc - thick, vc - thick];
  const slant = Math.atan2(h, w);
  // How far out along the bar the hole's edge is, and the angle half a bar takes there.
  const far = (rx * ry) / Math.hypot(ry * Math.cos(slant), rx * Math.sin(slant));
  const half = inDegrees(Math.atan2(thick / 2, far));
  const pen = box.pen().move(0, vc).arc(hc, vc, 180, 360).close();
  for (const from of [inDegrees(slant) - half, inDegrees(slant) - half - 180]) {
    const [cos, sin] = [Math.cos(inRadians(from)), Math.sin(inRadians(from))];
    const out = (rx * ry) / Math.hypot(ry * cos, rx * sin);
    pen
      .move(hc + out * cos, vc + out * sin)
      .arc(rx, ry, from, 2 * half - 180)
      .close();
  }
  return { paths: [pen.path()], text: box.insideEllipse() };
};

/** The place on the ellipse of the box that is seen from its middle at an angle. */
const onRim = ({ hc, vc }: PresetBox, angle: number, rx = hc, ry = vc): Place => {
  const [cos, sin] = [Math.cos(inRadians(angle)), Math.sin(inRadians(angle))];
  const far = rx === 0 || ry === 0 ? 0 : 1 / Math.hypot(cos / rx, sin / ry);
  return [hc + far * cos, vc + far * sin];
};

/** Part of the ellipse of the box: the angles it runs between, and the pen at its start. */
const partOfEllipse = (
  box: PresetBox,
  otherwise: readonly [number, number],
): { from: number; sweep: number; arc: PresetPen } => {
  const least = 1 / 60000;
  const from = clamp(box.angle('adj1', otherwise[0]), 0, 360 - least);
  const to = clamp(box.angle('adj2', otherwise[1]), 0, 360 - least);
  const by = roundTo360(to - from);
  const sweep = by === 0 ? 360 : by;
  const arc = box
    .pen()
    .move(...onRim(box, from))
    .arc(box.hc, box.vc, from, sweep);
  return { from, sweep, arc };
};

/** The rectangle round arcs that run between the same angles, each of its own ellipse. */
const roundArcs = (
  box: PresetBox,
  from: number,
  sweep: number,
  ...ellipses: ReadonlyArray<readonly [rx: number, ry: number]>
): TextSides => {
  // An arc reaches furthest at its ends, or where it passes level or upright.
  const passed = [0, 90, 180, 270].filter((angle) => roundTo360(angle - from) < sweep);
  const places = ellipses.flatMap(([rx, ry]) =>
    [from, from + sweep, ...passed].map((angle) => onRim(box, angle, rx, ry)),
  );
  const [across, down] = [places.map(([x]) => x), places.map(([, y]) => y)];
  return {
    left: Math.min(...across),
    top: Math.min(...down),
    right: Math.max(...across),
    bottom: Math.max(...down),
  };
};

const chord: PresetDrawing = (box) => ({
  paths: [partOfEllipse(box, [45, 270]).arc.close().path()],
  text: box.insideEllipse(),
});

const pie: PresetDrawing = (box) => ({
  paths: [partOfEllipse(box, [0, 270]).arc.line([box.hc, box.vc]).close().path()],
  text: box.insideEllipse(),
});

/** A line along the ellipse, and the slice inside it, which has no line. */
const arc: PresetDrawing = (box) => {
  const { hc, vc } = box;
  const { from, sweep, arc: slice } = partOfEllipse(box, [270, 0]);
  return {
    paths: [
      slice.line([hc, vc]).close().path(FACE_ONLY),
      partOfEllipse(box, [270, 0]).arc.path(LINE_ONLY),
    ],
    text: roundArcs(box, from, sweep, [hc, vc]),
  };
};

const blockArc: PresetDrawing = (box) => {
  const { ss, hc, vc } = box;
  const { from, sweep, arc: outer } = partOfEllipse(box, [180, 0]);
  const thick = ss * clamp(box.share('adj3', 25000), 0, 0.5);
  const [rx, ry] = [hc - thick, vc - thick];
  const to = from + sweep;
  return {
    paths: [
      outer
        .line(onRim(box, to, rx, ry))
        .arc(rx, ry, to, -sweep)
        .close()
        .path(),
    ],
    text: roundArcs(box, from, sweep, [hc, vc], [rx, ry]),
  };
};

const donut: PresetDrawing = (box) => {
  const { ss, hc, vc } = box;
  const thick = ss * clamp(box.share('adj', 25000), 0, 0.5);
  return {
    paths: [
      box
        .pen()
        .move(0, vc)
        .arc(hc, vc, 180, 360)
        .close()
        .move(thick, vc)
        .arc(hc - thick, vc - thick, 180, -360)
        .close()
        .path(),
    ],
    text: box.insideEllipse(),
  };
};

const teardrop: PresetDrawing = (box) => {
  const { w, hc, vc } = box;
  const long = clamp(box.share('adj', 100000), 0, 2);
  const tip: Place = [hc + hc * long, vc - vc * long];
  return {
    paths: [
      box
        .pen()
        .move(0, vc)
        .arc(hc, vc, 180, 90)
        .bow([(hc + tip[0]) / 2, 0], tip)
        .bow([w, (vc + tip[1]) / 2], [w, vc])
        .arc(hc, vc, 0, 180)
        .close()
        .path(),
    ],
    text: { ...box.insideEllipse() },
  };
};

/** A quarter of an ellipse whose middle is the box's bottom right corner. */
const pieWedge: PresetDrawing = (box) => {
  const { w, h } = box;
  const by = 1 - Math.SQRT1_2;
  return {
    paths: [box.pen().move(0, h).arc(w, h, 180, 90).line([w, h]).close().path()],
    text: { left: w * by, top: h * by, right: w, bottom: h },
  };
};

const frame: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const t = ss * clamp(box.share('adj1', 12500), 0, 0.5);
  return {
    paths: [
      box
        .pen()
        .move(0, 0)
        .line([w, 0], [w, h], [0, h])
        .close()
        .move(t, t)
        .line([t, h - t], [w - t, h - t], [w - t, t])
        .close()
        .path(),
    ],
    text: { left: t, top: t, right: w - t, bottom: h - t },
  };
};

/** The top left half of a frame, its bars cut off along the box's own slant. */
const halfFrame: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const across = ss * clamp(box.share('adj2', 33333), 0, w / ss);
  const foot = h - (across * h) / w;
  const down = ss * clamp(box.share('adj1', 33333), 0, foot / ss);
  const end = w - (down * w) / h;
  return {
    paths: [
      box.polygon([
        [0, 0],
        [w, 0],
        [end, down],
        [across, down],
        [across, foot],
        [0, h],
      ]),
    ],
  };
};

/** An L, its text along the bar that lies the longer way. */
const corner: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const foot = h - ss * clamp(box.share('adj1', 50000), 0, h / ss);
  const up = ss * clamp(box.share('adj2', 50000), 0, w / ss);
  return {
    paths: [
      box.polygon([
        [0, 0],
        [up, 0],
        [up, foot],
        [w, foot],
        [w, h],
        [0, h],
      ]),
    ],
    text:
      w > h
        ? { left: 0, top: foot, right: w, bottom: h }
        : { left: 0, top: 0, right: up, bottom: h },
  };
};

const diagStripe: PresetDrawing = (box) => {
  const { w, h } = box;
  const by = clamp(box.share('adj', 50000), 0, 1);
  return {
    paths: [
      box.polygon([
        [0, h * by],
        [w * by, 0],
        [w, 0],
        [0, h],
      ]),
    ],
    text: { left: 0, top: 0, right: (w * (1 + by)) / 2, bottom: (h * (1 + by)) / 2 },
  };
};

const plus: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const a = ss * clamp(box.share('adj', 25000), 0, 0.5);
  return {
    paths: [
      box.polygon([
        [0, a],
        [a, a],
        [a, 0],
        [w - a, 0],
        [w - a, a],
        [w, a],
        [w, h - a],
        [w - a, h - a],
        [w - a, h],
        [a, h],
        [a, h - a],
        [0, h - a],
      ]),
    ],
    text:
      w > h
        ? { left: 0, top: a, right: w, bottom: h - a }
        : { left: a, top: 0, right: w - a, bottom: h },
  };
};

const lopsidedTrapezoid: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const most = w / 2 / ss;
  const [a, b] = [box.share('adj1', 25000), box.share('adj2', 25000)].map((v) => clamp(v, 0, most));
  const third = (v: number): number => v / most / 3;
  return {
    paths: [
      box.polygon([
        [0, h],
        [ss * a!, 0],
        [w - ss * b!, 0],
        [w, h],
      ]),
    ],
    text: box.inset(third(a!), third(Math.max(a!, b!)), third(b!), 0),
  };
};

/** A raised block: four slanted faces round a level one, each in the shade it catches. */
const bevel: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const t = ss * clamp(box.share('adj', 12500), 0, 0.5);
  const outer: ReadonlyArray<Place> = [
    [0, 0],
    [w, 0],
    [w, h],
    [0, h],
  ];
  const inner: ReadonlyArray<Place> = [
    [t, t],
    [w - t, t],
    [w - t, h - t],
    [t, h - t],
  ];
  const shades = ['lightenLess', 'darken', 'darkenLess', 'lighten'] as const;
  return {
    paths: [
      box.polygon(inner, FACE_ONLY),
      ...shades.map((fill, i) => {
        const next = (i + 1) % 4;
        return box.polygon([outer[i]!, outer[next]!, inner[next]!, inner[i]!], {
          ...FACE_ONLY,
          fill,
        });
      }),
      box.rect(LINE_ONLY),
      box.polygon(inner, LINE_ONLY),
      box.lines(...outer.map((place, i) => [place, inner[i]!] as const)),
    ],
    text: { left: t, top: t, right: w - t, bottom: h - t },
  };
};

/** A cylinder on end, its lid lighter than its side. */
const can: PresetDrawing = (box) => {
  const { w, h, ss, hc } = box;
  const deep = (ss * clamp(box.share('adj', 25000), 0, h / 2 / ss)) / 2;
  const side = (pen: PresetPen): PresetPen =>
    pen
      .move(0, deep)
      .arc(hc, deep, 180, -180)
      .line([w, h - deep])
      .arc(hc, deep, 0, 180)
      .close();
  return {
    paths: [
      side(box.pen()).path(FACE_ONLY),
      box
        .pen()
        .move(0, deep)
        .arc(hc, deep, 180, 360)
        .close()
        .path({ ...FACE_ONLY, fill: 'lighten' }),
      box
        .pen()
        .move(w, deep)
        .arc(hc, deep, 0, 180)
        .arc(hc, deep, 180, 180)
        .line([w, h - deep])
        .arc(hc, deep, 0, 180)
        .line([0, deep])
        .path(LINE_ONLY),
    ],
    text: { left: 0, top: 2 * deep, right: w, bottom: h - deep },
  };
};

/** A gear's teeth, and what its guides are where the file states none. */
interface Teeth {
  readonly count: number;
  /** The angle of the first tooth at the right of the top. */
  readonly first: number;
  readonly tall: number;
  /** How much less wide a tooth is at its end, on either side, and the most this may be. */
  readonly taper: number;
  readonly mostTaper: number;
  /** Which foot of the first tooth the text reaches to: after the tooth or before it. */
  readonly beside: 1 | -1;
}

/** A gear: an ellipse with teeth, each square to the chord it stands on. */
const gear =
  ({ count, first, tall, taper, mostTaper, beside }: Teeth): PresetDrawing =>
  (box) => {
    const { ss, hc, vc } = box;
    const height = ss * clamp(box.share('adj1', tall), 0, 0.2);
    const slope = ss * clamp(box.share('adj2', taper), 0, mostTaper);
    const [rx, ry] = [hc - height, vc - height];
    const half = inDegrees(Math.atan2(height / 2 + slope / 2, Math.min(rx, ry)));
    // A place on the ellipse by its angle on the circle it is pressed from.
    const rim = (angle: number): Place => [
      hc + rx * Math.cos(inRadians(angle)),
      vc + ry * Math.sin(inRadians(angle)),
    ];
    const seen = ([x, y]: Place): number => inDegrees(Math.atan2(y - vc, x - hc));
    const pen = box.pen();
    for (let tooth = 0; tooth < count; tooth++) {
      const at = first + (tooth * 360) / count;
      const [a, d] = [rim(at - half), rim(at + half)];
      const long = Math.hypot(d[0] - a[0], d[1] - a[1]) || 1;
      const [ux, uy] = [(d[0] - a[0]) / long, (d[1] - a[1]) / long];
      const top = ([x, y]: Place, by: number): Place => [
        x + by * ux + height * uy,
        y + by * uy - height * ux,
      ];
      if (tooth === 0) pen.move(...a);
      pen.line(top(a, slope), top(d, -slope), d);
      const next = seen(rim(at + 360 / count - half));
      pen.arc(rx, ry, seen(d), roundTo360(next - seen(d)));
    }
    const [right, top] = rim(first + beside * half);
    const [, bottom] = rim(30 + half);
    return { paths: [pen.close().path()], text: { left: 2 * hc - right, top, right, bottom } };
  };

/** Small shapes in the four corners of the box, a twentieth of its diagonal wide. */
const tabs =
  (draw: (pen: PresetPen, at: Place, side: Place) => PresetPen): PresetDrawing =>
  (box) => {
    const { w, h } = box;
    const d = Math.hypot(w, h) / 20;
    return {
      paths: [
        draw(box.pen(), [0, 0], [d, d]).path(),
        draw(box.pen(), [0, h], [d, -d]).path(),
        draw(box.pen(), [w, 0], [-d, d]).path(),
        draw(box.pen(), [w, h], [-d, -d]).path(),
      ],
      text: { left: d, top: d, right: w - d, bottom: h - d },
    };
  };

/** Lines across the box, over a ground without a line. */
const marks =
  (...pairs: ReadonlyArray<readonly [Place, Place]>): PresetDrawing =>
  (box) => {
    const { w, h } = box;
    const at = ([x, y]: Place): Place => [x * w, y * h];
    return {
      paths: [
        box.lines(...pairs.map(([from, to]) => [at(from), at(to)] as const)),
        box.rect(FACE_ONLY),
      ],
    };
  };
const ACROSS: ReadonlyArray<readonly [Place, Place]> = [
  [
    [0, 0],
    [1, 1],
  ],
  [
    [0, 1],
    [1, 0],
  ],
];
const UPRIGHT: readonly [Place, Place] = [
  [0.5, 0],
  [0.5, 1],
];
const LEVEL: readonly [Place, Place] = [
  [0, 0.5],
  [1, 0.5],
];

/** §20.1.10.55 — the figures of the gallery. */
export const FIGURES: Readonly<Record<string, PresetDrawing>> = {
  lineInv: (box) => ({
    paths: [
      box.lines([
        [0, box.h],
        [box.w, 0],
      ]),
    ],
  }),
  lightningBolt: fixed(LIGHTNING, [8757, 7437, 13917, 14277]),
  irregularSeal1: fixed(BURST_1, [4627, 6320, 16702, 13937]),
  irregularSeal2: fixed(BURST_2, [5372, 6382, 14640, 15935]),
  sun,
  moon,
  heart,
  funnel,
  noSmoking,
  chord,
  pie,
  arc,
  blockArc,
  donut,
  teardrop,
  pieWedge,
  frame,
  halfFrame,
  corner,
  diagStripe,
  plus,
  nonIsoscelesTrapezoid: lopsidedTrapezoid,
  bevel,
  can,
  gear6: gear({ count: 6, first: 330, tall: 15000, taper: 3526, mostTaper: 0.05358, beside: -1 }),
  gear9: gear({ count: 9, first: 310, tall: 10000, taper: 1763, mostTaper: 0.02679, beside: 1 }),
  cornerTabs: tabs((pen, [x, y], [dx, dy]) =>
    pen
      .move(x, y)
      .line([x + dx, y], [x, y + dy])
      .close(),
  ),
  squareTabs: tabs((pen, [x, y], [dx, dy]) =>
    pen
      .move(x, y)
      .line([x + dx, y], [x + dx, y + dy], [x, y + dy])
      .close(),
  ),
  plaqueTabs: tabs((pen, [x, y], [dx, dy]) =>
    pen
      .move(x, y)
      .line([x + dx, y])
      .arc(Math.abs(dx), Math.abs(dy), dx > 0 ? 0 : 180, dx * dy > 0 ? 90 : -90)
      .close(),
  ),
  chartX: marks(...ACROSS),
  chartStar: marks(...ACROSS, UPRIGHT),
  chartPlus: marks(UPRIGHT, LEVEL),
};
