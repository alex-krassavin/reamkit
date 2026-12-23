import type {
  DrawnPreset,
  PathStyle,
  Place,
  PresetBox,
  PresetDrawing,
  PresetPen,
} from '@/core/drawingml/preset-pen';
import { FACE_ONLY, LINE_ONLY, clamp } from '@/core/drawingml/preset-pen';

type Curve = readonly [Place, Place, Place];

// The cloud, read off Excel's print of it, in a grid of 43200 by 43200 over its
// box: the curves of its rim from CLOUD_START on, and the marks inside it.
const CLOUD_START: Place = [3900, 14370];
const CLOUD_RIM: ReadonlyArray<Curve> = [
  [
    [3397, 9341],
    [5986, 4709],
    [9681, 4025],
  ],
  [
    [11179, 3748],
    [12701, 4162],
    [14005, 5202],
  ],
  [
    [15387, 1658],
    [18616, 311],
    [21217, 2193],
  ],
  [
    [21672, 2522],
    [22089, 2940],
    [22456, 3432],
  ],
  [
    [23532, 494],
    [26153, -700],
    [28310, 766],
  ],
  [
    [28908, 1172],
    [29428, 1758],
    [29833, 2481],
  ],
  [
    [31568, -298],
    [34632, -641],
    [36679, 1714],
  ],
  [
    [37539, 2704],
    [38118, 4069],
    [38318, 5576],
  ],
  [
    [41160, 6631],
    [42836, 10628],
    [42063, 14504],
  ],
  [
    [41998, 14830],
    [41916, 15149],
    [41818, 15460],
  ],
  [
    [44098, 19498],
    [43540, 25286],
    [40572, 28388],
  ],
  [
    [39649, 29354],
    [38557, 29979],
    [37404, 30203],
  ],
  [
    [37379, 34548],
    [34768, 38041],
    [31573, 38006],
  ],
  [
    [30506, 37995],
    [29462, 37582],
    [28556, 36813],
  ],
  [
    [27475, 41684],
    [23706, 44437],
    [20137, 42962],
  ],
  [
    [18641, 42345],
    [17349, 41037],
    [16480, 39264],
  ],
  [
    [12826, 42264],
    [8083, 40650],
    [5886, 35660],
  ],
  [
    [5859, 35597],
    [5832, 35534],
    [5805, 35470],
  ],
  [
    [3413, 35851],
    [1247, 33528],
    [966, 30282],
  ],
  [
    [817, 28552],
    [1236, 26820],
    [2113, 25548],
  ],
  [
    [43, 23889],
    [-653, 20247],
    [560, 17414],
  ],
  [
    [1259, 15779],
    [2487, 14699],
    [3864, 14504],
  ],
];
const CLOUD_MARKS: ReadonlyArray<readonly [Place, ...Curve]> = [
  [
    [4693, 26177],
    [3809, 26271],
    [2925, 25993],
    [2160, 25380],
  ],
  [
    [6928, 34899],
    [6572, 35092],
    [6200, 35220],
    [5820, 35281],
  ],
  [
    [16478, 39090],
    [16211, 38544],
    [15987, 37961],
    [15810, 37350],
  ],
  [
    [28827, 34751],
    [28788, 35399],
    [28698, 36038],
    [28560, 36660],
  ],
  [
    [34129, 22954],
    [36133, 24282],
    [37398, 27058],
    [37381, 30090],
  ],
  [
    [41798, 15354],
    [41473, 16386],
    [40978, 17302],
    [40350, 18030],
  ],
  [
    [38324, 5426],
    [38379, 5843],
    [38405, 6266],
    [38400, 6690],
  ],
  [
    [29078, 3952],
    [29267, 3369],
    [29516, 2826],
    [29820, 2341],
  ],
  [
    [22141, 4720],
    [22218, 4238],
    [22339, 3771],
    [22500, 3330],
  ],
  [
    [14000, 5192],
    [14472, 5568],
    [14908, 6021],
    [15300, 6540],
  ],
  [
    [4127, 15789],
    [4024, 15325],
    [3948, 14850],
    [3900, 14370],
  ],
];

const cloud = (box: PresetBox, more?: (pen: PresetPen) => PresetPen): DrawnPreset => {
  const pen = box.pen(43200, 43200).move(...CLOUD_START);
  for (const curve of CLOUD_RIM) pen.curve(...curve);
  const marks = box.pen(43200, 43200);
  for (const [from, ...curve] of CLOUD_MARKS) marks.move(...from).curve(...curve);
  return {
    paths: [pen.close().path(), ...(more ? [more(box.pen()).path()] : []), marks.path(LINE_ONLY)],
    text: box.inset(2977 / 21600, 3262 / 21600, 1 - 17087 / 21600, 1 - 17337 / 21600),
  };
};

/** Where a callout points, from the middle of its box. */
const tipOf = (box: PresetBox): Place => [
  box.w * box.share('adj1', -20833),
  box.h * box.share('adj2', 62500),
];

/** A cloud with three bubbles on the way to its tip, at equal gaps and ever smaller. */
const cloudCallout: PresetDrawing = (box) =>
  cloud(box, (pen) => {
    const { ss, hc, vc } = box;
    const [dx, dy] = tipOf(box);
    const far = Math.hypot(dx, dy);
    if (far === 0) return pen;
    const rim = 1 / Math.hypot(dx / far / hc, dy / far / vc);
    const unit = ss / 36;
    // From the tip to the rim, whichever of the two is further out.
    const way = far > rim ? -1 : 1;
    const gap = (Math.abs(far - rim) - 11 * unit) / 3;
    const bubbles = [
      [1, 0],
      [2, 3 * unit + gap],
      [3, 8 * unit + 2 * gap],
    ] as const;
    for (const [size, back] of bubbles) {
      const at = (far + way * back) / far;
      const [x, y, r] = [hc + dx * at, vc + dy * at, size * unit];
      pen
        .move(x + r, y)
        .arc(r, r, 0, 360)
        .close();
    }
    return pen;
  });

/**
 * A rectangle with a tail out of the side its tip is off, out of that side's
 * nearer half. A tip inside the box is put out to that side: so Excel for Mac
 * prints it (our probe prs1).
 */
const speech =
  (rounded: boolean): PresetDrawing =>
  (box) => {
    const { w, h, ss, hc, vc } = box;
    const r = rounded ? ss * clamp(box.share('adj3', 16667), 0, 0.5) : 0;
    const [dx, dy] = tipOf(box);
    const upright = Math.abs(dy) > Math.abs((dx * h) / w);
    const x = hc + (upright ? dx : Math.sign(dx) * Math.max(Math.abs(dx), hc));
    const y = vc + (upright ? Math.sign(dy) * Math.max(Math.abs(dy), vc) : dy);
    // Where on a side its tail is, in twelfths of it from its beginning.
    const root = (length: number, by: number): readonly [number, number] => {
      const twelfth = length / 12;
      return by > 0 ? [7 * twelfth, 10 * twelfth] : [2 * twelfth, 5 * twelfth];
    };
    const [x1, x2] = root(w, dx);
    const [y1, y2] = root(h, dy);
    const tail = (pen: PresetPen, here: boolean, from: Place, to: Place): PresetPen =>
      here ? pen.line(from, [x, y], to) : pen;
    const corner = (pen: PresetPen, angle: number): PresetPen =>
      r > 0 ? pen.arc(r, r, angle, 90) : pen;

    let pen = corner(box.pen().move(0, r), 180);
    pen = tail(pen, upright && dy <= 0, [x1, 0], [x2, 0]).line([w - r, 0]);
    pen = tail(corner(pen, 270), !upright && dx > 0, [w, y1], [w, y2]).line([w, h - r]);
    pen = tail(corner(pen, 0), upright && dy > 0, [x2, h], [x1, h]).line([r, h]);
    pen = tail(corner(pen, 90), !upright && dx <= 0, [0, y2], [0, y1]);
    return {
      paths: [pen.close().path()],
      ...(rounded ? { text: box.insideCorners(r) } : {}),
    };
  };

/** An ellipse with a tail eleven degrees to either side of where its tip is. */
const speechEllipse: PresetDrawing = (box) => {
  const { hc, vc } = box;
  const [dx, dy] = tipOf(box);
  // Angles on the circle the ellipse is pressed from.
  const [across, down] = [dx / hc, dy / vc];
  const towards = Math.atan2(down, across);
  const far = Math.max(Math.hypot(across, down), 1);
  const at = (angle: number, by = 1): Place => [
    hc + hc * by * Math.cos(angle),
    vc + vc * by * Math.sin(angle),
  ];
  const seen = ([x, y]: Place): number => (Math.atan2(y - vc, x - hc) * 180) / Math.PI;
  const side = (11 * Math.PI) / 180;
  const [from, to] = [at(towards + side), at(towards - side)];
  const sweep = (((seen(to) - seen(from)) % 360) + 360) % 360;
  return {
    paths: [
      box
        .pen()
        .move(...at(towards, far))
        .line(from)
        .arc(hc, vc, seen(from), sweep)
        .close()
        .path(),
    ],
    text: box.insideEllipse(),
  };
};

/** The places a leader goes through where the file names none: down and across, in pairs. */
const LEADERS = [
  [18750, -8333, 112500, -38333],
  [18750, -8333, 18750, -16667, 112500, -46667],
  [18750, -8333, 18750, -16667, 100000, -16667, 112963, -8333],
] as const;

/** A box with a leader of one, two or three lines, with or without a frame and a bar beside it. */
const leader =
  (lines: 1 | 2 | 3, frame: boolean, bar: boolean): PresetDrawing =>
  (box) => {
    const { w, h } = box;
    const otherwise = LEADERS[lines - 1]!;
    const places = Array.from({ length: lines + 1 }, (_, i): Place => {
      const [down, across] = [2 * i, 2 * i + 1];
      return [
        w * box.share(`adj${across + 1}`, otherwise[across]!),
        h * box.share(`adj${down + 1}`, otherwise[down]!),
      ];
    });
    const [[x, y], ...rest] = places as [Place, ...Array<Place>];
    const style: PathStyle = frame ? {} : FACE_ONLY;
    const pen = box.pen();
    if (bar) pen.move(x, 0).line([x, h]);
    return {
      paths: [
        box.rect(style),
        pen
          .move(x, y)
          .line(...rest)
          .path(LINE_ONLY),
      ],
    };
  };

/** §20.1.10.55 — the callouts, and the cloud one of them is made of. */
export const CALLOUTS: Readonly<Record<string, PresetDrawing>> = {
  cloud: (box) => cloud(box),
  cloudCallout,
  wedgeRectCallout: speech(false),
  wedgeRoundRectCallout: speech(true),
  wedgeEllipseCallout: speechEllipse,
  callout1: leader(1, false, false),
  callout2: leader(2, false, false),
  callout3: leader(3, false, false),
  borderCallout1: leader(1, true, false),
  borderCallout2: leader(2, true, false),
  borderCallout3: leader(3, true, false),
  accentCallout1: leader(1, false, true),
  accentCallout2: leader(2, false, true),
  accentCallout3: leader(3, false, true),
  accentBorderCallout1: leader(1, true, true),
  accentBorderCallout2: leader(2, true, true),
  accentBorderCallout3: leader(3, true, true),
};
