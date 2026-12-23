import type { PathStyle, PresetBox, PresetDrawing, PresetPen } from '@/core/drawingml/preset-pen';
import { FACE_ONLY, LINE_ONLY } from '@/core/drawingml/preset-pen';

/** An ellipse with two lines through it. */
const crossed = (box: PresetBox, turned: boolean): ReturnType<PresetDrawing> => {
  const { w, h, hc, vc } = box;
  const { left, top, right, bottom } = box.insideEllipse();
  const cross = turned
    ? box.lines(
        [
          [left, top],
          [right, bottom],
        ],
        [
          [right, top],
          [left, bottom],
        ],
      )
    : box.lines(
        [
          [hc, 0],
          [hc, h],
        ],
        [
          [0, vc],
          [w, vc],
        ],
      );
  return { paths: [box.ellipse(), cross], text: { left, top, right, bottom } };
};

/** §20.1.10.55 — the flowchart's symbols. None of them can be adjusted. */
export const FLOWCHART: Readonly<Record<string, PresetDrawing>> = {
  flowChartProcess: (box) => ({ paths: [box.rect()] }),
  flowChartAlternateProcess: (box) => ({
    paths: [box.rounded(box.ss / 6)],
    text: box.insideCorners(box.ss / 6),
  }),
  flowChartInputOutput: (box) => ({
    paths: [
      box.gridPolygon(5, 5, [
        [0, 5],
        [1, 0],
        [5, 0],
        [4, 5],
      ]),
    ],
    text: box.inset(1 / 5, 0, 1 / 5, 0),
  }),
  flowChartPredefinedProcess: (box) => {
    const { w, h } = box;
    return {
      paths: [
        box.rect(),
        box.lines(
          [
            [w / 8, 0],
            [w / 8, h],
          ],
          [
            [(w * 7) / 8, 0],
            [(w * 7) / 8, h],
          ],
        ),
      ],
      text: box.inset(1 / 8, 0, 1 / 8, 0),
    };
  },
  flowChartInternalStorage: (box) => {
    const { w, h } = box;
    return {
      paths: [
        box.rect(),
        box.lines(
          [
            [w / 8, 0],
            [w / 8, h],
          ],
          [
            [0, h / 8],
            [w, h / 8],
          ],
        ),
      ],
      text: box.inset(1 / 8, 1 / 8, 0, 0),
    };
  },
  flowChartDocument: (box) => ({
    paths: [
      box
        .pen(21600, 21600)
        .move(0, 0)
        .line([21600, 0], [21600, 17322])
        .curve([10800, 17322], [10800, 23922], [0, 20172])
        .close()
        .path(),
    ],
    text: box.inset(0, 0, 0, 1 - 17322 / 21600),
  }),
  flowChartMultidocument: (box) => {
    // The sheet in front, and what is to be seen of the two behind it.
    const sheets = (hidden: boolean): PresetPen => {
      const pen = box
        .pen(21600, 21600)
        .move(0, 20782)
        .curve([9298, 23542], [9298, 18022], [18595, 18022])
        .line([18595, 3675], [0, 3675])
        .close()
        .move(1532, 3675)
        .line([1532, 1815], [20000, 1815], [20000, 16252])
        .curve([19298, 16252], [18595, 16352], [18595, 16352]);
      if (hidden) pen.line([18595, 3675]).close();
      pen
        .move(2972, 1815)
        .line([2972, 0], [21600, 0], [21600, 14392])
        .curve([20800, 14392], [20000, 14467], [20000, 14467]);
      return hidden ? pen.line([20000, 1815]).close() : pen;
    };
    return {
      paths: [sheets(true).path(FACE_ONLY), sheets(false).path(LINE_ONLY)],
      text: box.inset(0, 3675 / 21600, 1 - 18595 / 21600, 1 - 20782 / 21600),
    };
  },
  flowChartPreparation: (box) => ({
    paths: [
      box.gridPolygon(10, 10, [
        [0, 5],
        [2, 0],
        [8, 0],
        [10, 5],
        [8, 10],
        [2, 10],
      ]),
    ],
    text: box.inset(1 / 5, 0, 1 / 5, 0),
  }),
  flowChartManualInput: (box) => ({
    paths: [
      box.gridPolygon(5, 5, [
        [0, 1],
        [5, 0],
        [5, 5],
        [0, 5],
      ]),
    ],
    text: box.inset(0, 1 / 5, 0, 0),
  }),
  flowChartManualOperation: (box) => ({
    paths: [
      box.gridPolygon(5, 5, [
        [0, 0],
        [5, 0],
        [4, 5],
        [1, 5],
      ]),
    ],
    text: box.inset(1 / 5, 0, 1 / 5, 0),
  }),
  flowChartConnector: (box) => ({ paths: [box.ellipse()], text: box.insideEllipse() }),
  flowChartPunchedCard: (box) => ({
    paths: [
      box.gridPolygon(5, 5, [
        [0, 1],
        [1, 0],
        [5, 0],
        [5, 5],
        [0, 5],
      ]),
    ],
    text: box.inset(0, 1 / 5, 0, 0),
  }),
  flowChartPunchedTape: (box) => {
    const { w, h } = box;
    const wave = [w / 4, h / 10] as const;
    return {
      paths: [
        box
          .pen()
          .move(0, h / 10)
          .arc(...wave, 180, -180)
          .arc(...wave, 180, 180)
          .line([w, (h * 9) / 10])
          .arc(...wave, 0, -180)
          .arc(...wave, 0, 180)
          .close()
          .path(),
      ],
      text: box.inset(0, 1 / 5, 0, 1 / 5),
    };
  },
  flowChartSummingJunction: (box) => crossed(box, true),
  flowChartOr: (box) => crossed(box, false),
  flowChartCollate: (box) => ({
    paths: [
      box.gridPolygon(2, 2, [
        [0, 0],
        [2, 0],
        [1, 1],
        [2, 2],
        [0, 2],
        [1, 1],
      ]),
    ],
    text: box.inset(1 / 4, 1 / 4, 1 / 4, 1 / 4),
  }),
  flowChartSort: (box) => {
    const { w, vc } = box;
    return {
      paths: [
        box.gridPolygon(2, 2, [
          [0, 1],
          [1, 0],
          [2, 1],
          [1, 2],
        ]),
        box.lines([
          [0, vc],
          [w, vc],
        ]),
      ],
      text: box.inset(1 / 4, 1 / 4, 1 / 4, 1 / 4),
    };
  },
  flowChartExtract: (box) => ({
    paths: [
      box.gridPolygon(2, 2, [
        [0, 2],
        [1, 0],
        [2, 2],
      ]),
    ],
    text: box.inset(1 / 4, 1 / 2, 1 / 4, 0),
  }),
  flowChartMerge: (box) => ({
    paths: [
      box.gridPolygon(2, 2, [
        [0, 0],
        [2, 0],
        [1, 2],
      ]),
    ],
    text: box.inset(1 / 4, 0, 1 / 4, 1 / 2),
  }),
  flowChartOfflineStorage: (box) => {
    const { w, h } = box;
    return {
      paths: [
        box.gridPolygon(2, 2, [
          [0, 0],
          [2, 0],
          [1, 2],
        ]),
        box.lines([
          [(w * 2) / 5, (h * 4) / 5],
          [(w * 3) / 5, (h * 4) / 5],
        ]),
      ],
      text: box.inset(1 / 4, 0, 1 / 4, 1 / 2),
    };
  },
  flowChartOnlineStorage: (box) => {
    const { w, h, vc } = box;
    return {
      paths: [
        box
          .pen()
          .move(w / 6, 0)
          .line([w, 0])
          .arc(w / 6, vc, 270, -180)
          .line([w / 6, h])
          .arc(w / 6, vc, 90, 180)
          .close()
          .path(),
      ],
      text: box.inset(1 / 6, 0, 1 / 6, 0),
    };
  },
  // The drum lies on its side, its cap to the right.
  flowChartMagneticDrum: (box) => {
    const { w, h, vc } = box;
    const across = w / 6;
    const cap = box
      .pen()
      .move(w - across, h)
      .arc(across, vc, 90, 180);
    return {
      paths: [
        box
          .pen()
          .move(across, 0)
          .line([w - across, 0])
          .arc(across, vc, 270, 180)
          .line([across, h])
          .arc(across, vc, 90, 180)
          .close()
          .path(),
        cap.path(LINE_ONLY),
      ],
      text: box.inset(1 / 6, 0, 1 / 3, 0),
    };
  },
  flowChartMagneticDisk: (box) => {
    const { w, h, hc } = box;
    const deep = h / 6;
    const lid = box.pen().move(w, deep).arc(hc, deep, 0, 180);
    return {
      paths: [
        box
          .pen()
          .move(0, deep)
          .arc(hc, deep, 180, 180)
          .line([w, h - deep])
          .arc(hc, deep, 0, 180)
          .close()
          .path(),
        lid.path(LINE_ONLY),
      ],
      text: box.inset(0, 1 / 3, 0, 1 / 6),
    };
  },
  // A reel, with the tape's end running off level at its foot.
  flowChartMagneticTape: (box) => {
    const { w, h, hc, vc } = box;
    const text = box.insideEllipse();
    const runsOff = (Math.atan2(h, w) * 180) / Math.PI;
    return {
      paths: [
        box
          .pen()
          .move(hc, h)
          .arc(hc, vc, 90, 270 + runsOff)
          .line([w, text.bottom], [w, h])
          .close()
          .path(),
      ],
      text,
    };
  },
  flowChartDisplay: (box) => {
    const { w, h, vc } = box;
    return {
      paths: [
        box
          .pen()
          .move(0, vc)
          .line([w / 6, 0], [(w * 5) / 6, 0])
          .arc(w / 6, vc, 270, 180)
          .line([w / 6, h])
          .close()
          .path(),
      ],
      text: box.inset(1 / 6, 0, 1 / 6, 0),
    };
  },
  flowChartDelay: (box) => {
    const { h, hc, vc } = box;
    const pen = box.pen().move(0, 0).line([hc, 0]).arc(hc, vc, 270, 180).line([0, h]).close();
    return { paths: [pen.path()], text: { ...box.insideEllipse(), left: 0 } };
  },
  flowChartOffpageConnector: (box) => ({
    paths: [
      box.gridPolygon(10, 10, [
        [0, 0],
        [10, 0],
        [10, 8],
        [5, 10],
        [0, 8],
      ]),
    ],
    text: box.inset(0, 0, 0, 1 / 5),
  }),
};

/** The sign on an action button: its faces, each in a shade of the button's fill, and its lines. */
interface ButtonSign {
  /** How many units its square counts, three quarters of the button's shorter side. */
  readonly units: number;
  readonly outline: (pen: PresetPen) => PresetPen;
  /** The faces, where the sign is not all of one shade. */
  readonly faces?: ReadonlyArray<readonly [PathStyle['fill'], (pen: PresetPen) => PresetPen]>;
  /** Lines on the sign beside its outline. */
  readonly creases?: (pen: PresetPen) => PresetPen;
}

const arrowHead = (pen: PresetPen, point: number, back: number): PresetPen =>
  pen.move(point, 16).line([back, 0], [back, 32]).close();
const bar = (pen: PresetPen, left: number, right: number): PresetPen =>
  pen.move(left, 0).line([right, 0], [right, 32], [left, 32]).close();
const letterI = (pen: PresetPen): PresetPen =>
  pen
    .move(16, 1)
    .arc(3, 3, 270, 360)
    .close()
    .move(10, 10)
    .line([19, 10], [19, 26], [22, 26], [22, 28], [10, 28], [10, 26], [13, 26], [13, 12], [10, 12])
    .close();
const roof = (pen: PresetPen): PresetPen => pen.move(16, 0).line([0, 16], [32, 16]).close();
const door = (pen: PresetPen): PresetPen =>
  pen.move(14, 32).line([14, 24], [18, 24], [18, 32]).close();

const SIGNS: Readonly<Record<string, ButtonSign>> = {
  actionButtonHome: {
    units: 32,
    outline: (pen) =>
      pen
        .move(16, 0)
        .line([22, 6], [22, 2], [26, 2], [26, 10], [32, 16], [28, 16], [28, 32], [4, 32], [4, 16])
        .line([0, 16])
        .close(),
    faces: [
      [
        'darkenLess',
        (pen) =>
          pen
            .move(22, 6)
            .line([22, 2], [26, 2], [26, 10])
            .close()
            .move(4, 16)
            .line([4, 32], [14, 32], [14, 24], [18, 24], [18, 32], [28, 32], [28, 16])
            .close(),
      ],
      ['darken', (pen) => door(roof(pen))],
    ],
    creases: (pen) =>
      pen
        .move(22, 6)
        .line([26, 10])
        .move(28, 16)
        .line([4, 16])
        .move(14, 32)
        .line([14, 24], [18, 24], [18, 32]),
  },
  actionButtonHelp: {
    units: 28,
    outline: (pen) =>
      pen
        .move(6, 8)
        .arc(8, 8, 180, 180)
        .arc(4, 6, 0, 90)
        .arc(2, 3, 270, -90)
        .line([16, 21], [12, 21], [12, 17])
        .arc(4, 6, 180, 90)
        .arc(2, 3, 90, -90)
        .arc(4, 4, 0, -180)
        .close()
        .move(14, 22)
        .arc(3, 3, 270, 360)
        .close(),
  },
  actionButtonInformation: {
    units: 32,
    outline: (pen) => pen.move(16, 0).arc(16, 16, 270, 360).close(),
    faces: [
      ['darken', (pen) => letterI(pen.move(16, 0).arc(16, 16, 270, 360).close())],
      ['lighten', letterI],
    ],
    creases: letterI,
  },
  actionButtonBackPrevious: { units: 32, outline: (pen) => arrowHead(pen, 0, 32) },
  actionButtonForwardNext: { units: 32, outline: (pen) => arrowHead(pen, 32, 0) },
  actionButtonBeginning: { units: 32, outline: (pen) => bar(arrowHead(pen, 8, 32), 0, 4) },
  actionButtonEnd: { units: 32, outline: (pen) => bar(arrowHead(pen, 24, 0), 28, 32) },
  actionButtonReturn: {
    units: 32,
    outline: (pen) =>
      pen
        .move(32, 8)
        .line([24, 0], [16, 8], [20, 8], [20, 20])
        .arc(4, 4, 0, 90)
        .line([12, 24])
        .arc(4, 4, 90, 90)
        .line([8, 8], [0, 8], [0, 20])
        .arc(12, 12, 180, -90)
        .line([16, 32])
        .arc(12, 12, 90, -90)
        .line([28, 8])
        .close(),
  },
  actionButtonDocument: {
    units: 32,
    outline: (pen) => pen.move(4, 0).line([20, 0], [28, 8], [28, 32], [4, 32]).close(),
    faces: [
      [
        'darkenLess',
        (pen) => pen.move(4, 0).line([20, 0], [20, 8], [28, 8], [28, 32], [4, 32]).close(),
      ],
      ['darken', (pen) => pen.move(20, 0).line([20, 8], [28, 8]).close()],
    ],
    creases: (pen) => pen.move(28, 8).line([20, 8], [20, 0]),
  },
  actionButtonSound: {
    units: 32,
    outline: (pen) => pen.move(0, 10).line([10, 10], [20, 0], [20, 32], [10, 22], [0, 22]).close(),
    creases: (pen) =>
      pen.move(24, 10).line([32, 4]).move(24, 16).line([32, 16]).move(24, 22).line([32, 28]),
  },
  actionButtonMovie: {
    units: 21600,
    outline: (pen) =>
      pen
        .move(0, 5280)
        .line([1455, 5280], [1905, 5730], [16155, 5730], [17010, 6630], [17010, 7492])
        .line([19725, 7492], [20595, 6630], [21600, 6630], [21600, 14580], [20595, 14580])
        .line([19335, 13342], [17010, 13342], [17010, 15592], [2325, 15592], [2325, 9067])
        .line([1905, 9067], [1455, 9555], [0, 9555])
        .close(),
  },
};

// The button round its sign, which is cut out of it, the sign's faces, and the
// lines of both.
const button =
  ({ units, outline, faces, creases }: ButtonSign): PresetDrawing =>
  (box) => {
    const pen = (): PresetPen => box.middlePen((box.ss * 3) / 4, units);
    const lines = outline(pen());
    return {
      paths: [
        outline(pen().whole()).path(FACE_ONLY),
        ...(faces ?? [['darken', outline] as const]).map(([fill, face]) =>
          face(pen()).path({ ...FACE_ONLY, ...(fill ? { fill } : {}) }),
        ),
        (creases ? creases(lines) : lines).path(LINE_ONLY),
        box.rect(LINE_ONLY),
      ],
    };
  };

/** §20.1.10.55 — the action buttons, a sign in the middle of a box. */
export const ACTION_BUTTONS: Readonly<Record<string, PresetDrawing>> = {
  actionButtonBlank: (box) => ({ paths: [box.rect()] }),
  ...Object.fromEntries(Object.entries(SIGNS).map(([name, sign]) => [name, button(sign)])),
};
