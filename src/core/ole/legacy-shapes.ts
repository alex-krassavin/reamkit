// The shapes of the binary drawing and of VML, whose adjust values are not those
// of the DrawingML preset of the same name: they count in 21600ths of the box
// where DrawingML counts most of them against its shorter side, they stand in
// another order, and some measure from the other edge. Every rule and default
// here is how Excel for Mac reads the type out of an .xls (our probe prs2: 157
// types as they stand and 90 with moved values, each at two sizes).

import type { FormulaPathCmd, ShapeGeometry, ShapeGuide } from '@/core/document-model';
import type { OfficeArtGeometry, OfficeArtPathCmd } from '@/core/ole/office-art';
import type { PathSegment } from '@/core/vector';

import { arcPoint, arcToBeziers } from '@/core/arc-to-bezier';
import {
  PROP_ADJUST_VALUE,
  PROP_GEO_BOTTOM,
  PROP_GEO_LEFT,
  PROP_GEO_RIGHT,
  PROP_GEO_TOP,
  optProperty,
} from '@/core/ole/office-art';

/** Reads a shape's adjust value by its place, from 0; `undefined` for one it does not state. */
export type LegacyAdjust = (index: number) => number | undefined;

const UNIT = 21600;
const MIDDLE = UNIT / 2;
/** How many adjust values a shape has at most. */
const ADJUST_VALUES = 8;

/**
 * A shape's adjust values, those it states, to be read later.
 *
 * @param adjust Reads one by its place.
 * @returns The values, a gap where one is not stated.
 */
export function statedAdjust(adjust: LegacyAdjust): ReadonlyArray<number | undefined> {
  const values = Array.from({ length: ADJUST_VALUES }, (_, i) => {
    const value = adjust(i);
    return value === undefined ? undefined : value | 0;
  });
  while (values.length > 0 && values[values.length - 1] === undefined) values.pop();
  return values;
}

/** The adjust values as shares of the box, and the box's sides against the shorter one. */
interface Shares {
  readonly at: (index: number) => number;
  readonly wide: number;
  readonly tall: number;
}
type Guides = (shares: Shares) => Readonly<Record<string, number>>;
type PresetRule = readonly [defaults: ReadonlyArray<number>, guides: Guides];

const same: Guides = ({ at }) => ({ adj: at(0) });
const ofHeight: Guides = ({ at, tall }) => ({ adj: at(0) * tall });
const ofWidth: Guides = ({ at, wide }) => ({ adj: at(0) * wide });
const fromRight: Guides = ({ at, wide }) => ({ adj: (1 - at(0)) * wide });
const points: Guides = ({ at }) => ({ adj: 0.5 - at(0) });
const bends =
  (count: number): Guides =>
  ({ at }) =>
    Object.fromEntries(Array.from({ length: count }, (_, i) => [`adj${i + 1}`, at(i)]));
const brace: Guides = ({ at, tall }) => ({ adj1: at(0) * tall, adj2: at(1) });
const wave: Guides = ({ at }) => ({ adj1: at(0), adj2: at(1) - 0.5 });
const tip: Guides = ({ at }) => ({ adj1: at(0) - 0.5, adj2: at(1) - 0.5 });
const arrow =
  (head: (shares: Shares) => number): Guides =>
  (shares) => ({ adj1: 1 - 2 * shares.at(1), adj2: head(shares) });
// A callout's line, from its far end in; DrawingML counts it from the box out.
const lineTo =
  (count: number): Guides =>
  ({ at }) =>
    Object.fromEntries(
      Array.from({ length: count }, (_, i) => i).flatMap((i) => [
        [`adj${2 * i + 1}`, at(2 * (count - 1 - i) + 1)],
        [`adj${2 * i + 2}`, at(2 * (count - 1 - i))],
      ]),
    );
// An arrow callout: how long its box is, how long the head; the rest is one rule.
const arrowBox =
  (
    sideways: boolean,
    box: (at: Shares['at']) => number,
    head: (at: Shares['at']) => number,
  ): Guides =>
  ({ at, wide, tall }) => {
    const [length, breadth] = sideways ? [wide, tall] : [tall, wide];
    return {
      adj1: (1 - 2 * at(3)) * breadth,
      adj2: (0.5 - at(1)) * breadth,
      adj3: head(at) * length,
      adj4: box(at),
    };
  };
const curvedArrow =
  (sideways: boolean, head: (at: Shares['at']) => number): Guides =>
  ({ at, wide, tall }) => {
    const [length, breadth] = sideways ? [wide, tall] : [tall, wide];
    const adj2 = (1 - at(0)) * breadth;
    return { adj1: adj2 - 2 * (1 - at(1)) * breadth, adj2, adj3: head(at) * length };
  };

const ONE_LINE = [-8280, 24300, -1800, 4050];
const UPRIGHT_LINE = [-1800, 24300, -1800, 4050];
const TWO_LINES = [-10080, 24300, -3600, 4050, -1800, 4050];
const THREE_LINES = [23400, 24400, 25200, 21600, 25200, 4050, 23400, 4050];
const TIP = [1350, 25920];

// [MS-ODRAW] §2.4.24 MSOSPT → the DrawingML preset (ST_ShapeType) that draws the
// same shape, as Excel names it when it writes such a type into an .xlsx. A text
// box (202) and a picture frame (75) are rectangles, and so are the plain text
// shapes (24 to 31); a type no preset draws (OUTLINE_RULES, the arc, the WordArt
// text paths, a shape left `msosptNotPrimitive`) is not listed.
const SHAPE_TYPE_PRESETS: ReadonlyMap<number, string> = new Map([
  [1, 'rect'],
  [2, 'roundRect'],
  [3, 'ellipse'],
  [4, 'diamond'],
  [5, 'triangle'],
  [6, 'rtTriangle'],
  [7, 'parallelogram'],
  [9, 'hexagon'],
  [10, 'octagon'],
  [11, 'plus'],
  [12, 'star5'],
  [13, 'rightArrow'],
  [14, 'rightArrow'],
  [15, 'homePlate'],
  [16, 'cube'],
  [17, 'wedgeRoundRectCallout'],
  [18, 'star16'],
  [20, 'line'],
  [21, 'plaque'],
  [22, 'can'],
  [24, 'rect'],
  [25, 'rect'],
  [26, 'rect'],
  [27, 'rect'],
  [28, 'rect'],
  [29, 'rect'],
  [30, 'rect'],
  [31, 'rect'],
  [32, 'straightConnector1'],
  [33, 'bentConnector2'],
  [34, 'bentConnector3'],
  [35, 'bentConnector4'],
  [36, 'bentConnector5'],
  [37, 'curvedConnector2'],
  [38, 'curvedConnector3'],
  [39, 'curvedConnector4'],
  [40, 'curvedConnector5'],
  [41, 'callout1'],
  [42, 'callout2'],
  [43, 'callout3'],
  [44, 'accentCallout1'],
  [45, 'accentCallout2'],
  [46, 'accentCallout3'],
  [47, 'borderCallout1'],
  [48, 'borderCallout2'],
  [49, 'borderCallout3'],
  [50, 'accentBorderCallout1'],
  [51, 'accentBorderCallout2'],
  [52, 'accentBorderCallout3'],
  [53, 'ribbon'],
  [54, 'ribbon2'],
  [55, 'chevron'],
  [56, 'pentagon'],
  [58, 'star8'],
  [59, 'star16'],
  [60, 'star32'],
  [61, 'wedgeRectCallout'],
  [62, 'wedgeRoundRectCallout'],
  [63, 'wedgeEllipseCallout'],
  [64, 'wave'],
  [65, 'foldedCorner'],
  [66, 'leftArrow'],
  [67, 'downArrow'],
  [68, 'upArrow'],
  [69, 'leftRightArrow'],
  [70, 'upDownArrow'],
  [71, 'irregularSeal1'],
  [72, 'irregularSeal2'],
  [73, 'lightningBolt'],
  [75, 'rect'],
  [77, 'leftArrowCallout'],
  [78, 'rightArrowCallout'],
  [79, 'upArrowCallout'],
  [80, 'downArrowCallout'],
  [81, 'leftRightArrowCallout'],
  [82, 'upDownArrowCallout'],
  [84, 'bevel'],
  [85, 'leftBracket'],
  [86, 'rightBracket'],
  [87, 'leftBrace'],
  [88, 'rightBrace'],
  [92, 'star24'],
  [94, 'notchedRightArrow'],
  [96, 'smileyFace'],
  [97, 'verticalScroll'],
  [98, 'horizontalScroll'],
  [102, 'curvedRightArrow'],
  [103, 'curvedLeftArrow'],
  [104, 'curvedUpArrow'],
  [105, 'curvedDownArrow'],
  [106, 'cloudCallout'],
  [107, 'ellipseRibbon'],
  [108, 'ellipseRibbon2'],
  [109, 'flowChartProcess'],
  [110, 'flowChartDecision'],
  [111, 'flowChartInputOutput'],
  [112, 'flowChartPredefinedProcess'],
  [113, 'flowChartInternalStorage'],
  [114, 'flowChartDocument'],
  [115, 'flowChartMultidocument'],
  [116, 'flowChartTerminator'],
  [117, 'flowChartPreparation'],
  [118, 'flowChartManualInput'],
  [119, 'flowChartManualOperation'],
  [120, 'flowChartConnector'],
  [121, 'flowChartPunchedCard'],
  [122, 'flowChartPunchedTape'],
  [123, 'flowChartSummingJunction'],
  [124, 'flowChartOr'],
  [125, 'flowChartCollate'],
  [126, 'flowChartSort'],
  [127, 'flowChartExtract'],
  [128, 'flowChartMerge'],
  [129, 'flowChartOfflineStorage'],
  [130, 'flowChartOnlineStorage'],
  [131, 'flowChartMagneticTape'],
  [132, 'flowChartMagneticDisk'],
  [133, 'flowChartMagneticDrum'],
  [134, 'flowChartDisplay'],
  [135, 'flowChartDelay'],
  [176, 'flowChartAlternateProcess'],
  [177, 'flowChartOffpageConnector'],
  [178, 'callout1'],
  [179, 'callout1'],
  [180, 'borderCallout1'],
  [181, 'borderCallout1'],
  [183, 'sun'],
  [184, 'moon'],
  [185, 'bracketPair'],
  [186, 'bracePair'],
  [187, 'star4'],
  [188, 'doubleWave'],
  [189, 'actionButtonBlank'],
  [190, 'actionButtonHome'],
  [191, 'actionButtonHelp'],
  [192, 'actionButtonInformation'],
  [193, 'actionButtonForwardNext'],
  [194, 'actionButtonBackPrevious'],
  [195, 'actionButtonEnd'],
  [196, 'actionButtonBeginning'],
  [197, 'actionButtonReturn'],
  [198, 'actionButtonDocument'],
  [199, 'actionButtonSound'],
  [200, 'actionButtonMovie'],
  [202, 'rect'],
]);

const PRESET_RULES: ReadonlyMap<number, PresetRule> = new Map([
  [2, [[3600], same]],
  [5, [[10800], same]],
  [7, [[5400], ofWidth]],
  [9, [[5400], ofWidth]],
  [10, [[6326], same]],
  [11, [[5400], same]],
  [13, [[16200, 5400], arrow(({ at, wide }) => (1 - at(0)) * wide)]],
  [14, [[16200, 5400], arrow(({ at, wide }) => (1 - at(0)) * wide)]],
  [15, [[16200], fromRight]],
  [16, [[5400], same]],
  [17, [[], () => ({ adj1: -0.41667, adj2: 0.66667, adj3: 0.16667 })]],
  [18, [[2700], points]],
  [21, [[3600], same]],
  [22, [[5400], ofHeight]],
  [34, [[10800], bends(1)]],
  [35, [[10800, 10800], bends(2)]],
  [36, [[10800, 10800, 10800], bends(3)]],
  [38, [[0], bends(1)]],
  [39, [[0, 0], bends(2)]],
  [40, [[0, 0, 0], bends(3)]],
  [41, [ONE_LINE, lineTo(2)]],
  [42, [TWO_LINES, lineTo(3)]],
  [43, [THREE_LINES, lineTo(4)]],
  [44, [ONE_LINE, lineTo(2)]],
  [45, [TWO_LINES, lineTo(3)]],
  [46, [THREE_LINES, lineTo(4)]],
  [47, [ONE_LINE, lineTo(2)]],
  [48, [TWO_LINES, lineTo(3)]],
  [49, [THREE_LINES, lineTo(4)]],
  [50, [ONE_LINE, lineTo(2)]],
  [51, [TWO_LINES, lineTo(3)]],
  [52, [THREE_LINES, lineTo(4)]],
  [53, [[5400, 2700], ({ at }) => ({ adj1: at(1), adj2: 1 - 2 * at(0) })]],
  [54, [[5400, 18900], ({ at }) => ({ adj1: 1 - at(1), adj2: 1 - 2 * at(0) })]],
  [55, [[16200], fromRight]],
  [58, [[2538], points]],
  [59, [[2700], points]],
  [60, [[2700], points]],
  [61, [TIP, tip]],
  [62, [TIP, tip]],
  [63, [TIP, tip]],
  [64, [[2809, 10800], wave]],
  [65, [[18900], ({ at }) => ({ adj: 1 - at(0) })]],
  [66, [[5400, 5400], arrow(({ at, wide }) => at(0) * wide)]],
  [67, [[16200, 5400], arrow(({ at, tall }) => (1 - at(0)) * tall)]],
  [68, [[5400, 5400], arrow(({ at, tall }) => at(0) * tall)]],
  [69, [[4320, 5400], arrow(({ at, wide }) => at(0) * wide)]],
  [70, [[5400, 4320], ({ at, tall }) => ({ adj1: 1 - 2 * at(0), adj2: at(1) * tall })]],
  [
    77,
    [
      [7200, 5400, 3600, 8100],
      arrowBox(
        true,
        (at) => 1 - at(0),
        (at) => at(2),
      ),
    ],
  ],
  [
    78,
    [
      [14400, 5400, 18000, 8100],
      arrowBox(
        true,
        (at) => at(0),
        (at) => 1 - at(2),
      ),
    ],
  ],
  [
    79,
    [
      [7200, 5400, 3600, 8100],
      arrowBox(
        false,
        (at) => 1 - at(0),
        (at) => at(2),
      ),
    ],
  ],
  [
    80,
    [
      [14400, 5400, 18000, 8100],
      arrowBox(
        false,
        (at) => at(0),
        (at) => 1 - at(2),
      ),
    ],
  ],
  [
    81,
    [
      [5400, 5400, 2700, 8100],
      arrowBox(
        true,
        (at) => 1 - 2 * at(0),
        (at) => at(2),
      ),
    ],
  ],
  [
    82,
    [
      [5400, 5400, 2700, 8100],
      arrowBox(
        false,
        (at) => 1 - 2 * at(0),
        (at) => at(2),
      ),
    ],
  ],
  [84, [[2700], same]],
  [85, [[1800], ofHeight]],
  [86, [[1800], ofHeight]],
  [87, [[1800, 10800], brace]],
  [88, [[1800, 10800], brace]],
  [92, [[2700], points]],
  [94, [[16200, 5400], arrow(({ at, wide }) => (1 - at(0)) * wide)]],
  // How far the mouth curves, counted from a straight one.
  [96, [[17520], ({ at }) => ({ adj: at(0) - 16515 / UNIT })]],
  [97, [[2700], same]],
  [98, [[2700], same]],
  [102, [[12960, 19440, 14400], curvedArrow(true, (at) => 1 - at(2))]],
  [103, [[12960, 19440, 7200], curvedArrow(true, (at) => at(2))]],
  [104, [[12960, 19440, 7200], curvedArrow(false, (at) => at(2))]],
  [105, [[12960, 19440, 14400], curvedArrow(false, (at) => 1 - at(2))]],
  [106, [TIP, tip]],
  [107, [[5400, 5400, 18900], ({ at }) => ({ adj1: at(1), adj2: 1 - 2 * at(0), adj3: 1 - at(2) })]],
  [108, [[5400, 16200, 2700], ({ at }) => ({ adj1: 1 - at(1), adj2: 1 - 2 * at(0), adj3: at(2) })]],
  [178, [UPRIGHT_LINE, lineTo(2)]],
  [179, [UPRIGHT_LINE, lineTo(2)]],
  [180, [UPRIGHT_LINE, lineTo(2)]],
  [181, [UPRIGHT_LINE, lineTo(2)]],
  [183, [[5400], same]],
  [184, [[10800], same]],
  [185, [[3600], same]],
  [186, [[1800], same]],
  [187, [[8100], points]],
  [188, [[1404, 10800], wave]],
]);

type Point = readonly [x: number, y: number];
type Rect = readonly [left: number, top: number, right: number, bottom: number];
interface Outline {
  readonly commands: ReadonlyArray<FormulaPathCmd>;
  readonly text: Rect;
}
type OutlineRule = readonly [
  defaults: ReadonlyArray<number>,
  draw: (values: (index: number) => number) => Outline,
];

const CLOSE: FormulaPathCmd = { cmd: 'close' };
const step = (cmd: 'move' | 'line' | 'cubic', ...to: ReadonlyArray<Point>): FormulaPathCmd => ({
  cmd,
  points: to.map(([x, y]) => ({ x: String(Math.round(x)), y: String(Math.round(y)) })),
});
const line = (...to: ReadonlyArray<Point>): Array<FormulaPathCmd> => to.map((p) => step('line', p));
const polygon = (corners: ReadonlyArray<Point>): Array<FormulaPathCmd> => [
  ...corners.map((p, i) => step(i === 0 ? 'move' : 'line', p)),
  CLOSE,
];

const onCircle = (deg: number, rx: number, ry = rx, cx = MIDDLE, cy = MIDDLE): Point => {
  const at = (deg * Math.PI) / 180;
  return [cx + rx * Math.cos(at), cy + ry * Math.sin(at)];
};
/** Along an ellipse from one angle by a sweep, in degrees the way the clock goes. */
function along(
  from: number,
  sweep: number,
  rx: number,
  ry = rx,
  cx = MIDDLE,
  cy = MIDDLE,
): Array<FormulaPathCmd> {
  const inRadians = Math.PI / 180;
  return arcToBeziers(cx, cy, rx, ry, from * inRadians, sweep * inRadians).flatMap((s) =>
    s.op === 'cubic' ? [step('cubic', [s.x1, s.y1], [s.x2, s.y2], [s.x, s.y])] : [],
  );
}
const circle = (r: number, sweep: 360 | -360): Array<FormulaPathCmd> => [
  step('move', onCircle(180, r)),
  ...along(180, sweep, r),
  CLOSE,
];
const IN_CIRCLE: Rect = [3163, 3163, 18437, 18437];
const within = (value: number, most: number): number => Math.min(most, Math.max(0, value));
/** A corner's points, then those of the three corners across, once round the shape. */
const fourTimes = (corner: ReadonlyArray<Point>): ReadonlyArray<Point> => [
  ...corner,
  ...corner.map(([x, y]): Point => [UNIT - y, x]),
  ...corner.map(([x, y]): Point => [UNIT - x, UNIT - y]),
  ...corner.map(([x, y]): Point => [y, UNIT - x]),
];

const DEGREE = 65536;

// The types no DrawingML preset draws as they are: msosptTrapezoid stands on its
// short side, and a ring, an arrow round a corner or a crossing of arrows is as
// thick across as the box is wide and as thick down as it is high, where the
// preset is as thick both ways.
const OUTLINE_RULES: ReadonlyMap<number, OutlineRule> = new Map([
  [
    8,
    [
      [5400],
      (v) => {
        const inset = within(v(0), MIDDLE);
        const text = 1800 + inset / 2;
        return {
          commands: polygon([
            [0, 0],
            [UNIT, 0],
            [UNIT - inset, UNIT],
            [inset, UNIT],
          ]),
          text: [text, text, UNIT - text, UNIT - text],
        };
      },
    ],
  ],
  [
    23,
    [
      [5400],
      (v) => ({
        commands: [...circle(MIDDLE, 360), ...circle(MIDDLE - within(v(0), MIDDLE), -360)],
        text: IN_CIRCLE,
      }),
    ],
  ],
  [
    57,
    [
      [2700],
      (v) => {
        // A ring and a bar through it as thick as the ring, from the top left.
        const thick = within(v(0), MIDDLE / 1.5);
        const inner = MIDDLE - thick;
        const off = (Math.asin(thick / 2 / inner) * 180) / Math.PI;
        const piece = (from: number): Array<FormulaPathCmd> => [
          step('move', onCircle(from - off, inner)),
          ...along(from - off, 2 * off - 180, inner),
          CLOSE,
        ];
        return { commands: [...circle(MIDDLE, 360), ...piece(45), ...piece(225)], text: IN_CIRCLE };
      },
    ],
  ],
  [
    74,
    [
      [],
      () => {
        const half: ReadonlyArray<ReadonlyArray<Point>> = [
          [
            [9068, 521],
            [7818, 0],
            [5415, 0],
          ],
          [
            [3386, 0],
            [144, 1945],
            [144, 5191],
          ],
          [
            [144, 6173],
            [462, 7246],
            [575, 7597],
          ],
        ];
        const right = half.map((to) => to.map(([x, y]): Point => [UNIT - x, y]));
        const back: ReadonlyArray<ReadonlyArray<Point>> = [
          [right[2]![1]!, right[2]![0]!, right[1]![2]!],
          [right[1]![1]!, right[1]![0]!, right[0]![2]!],
          [right[0]![1]!, right[0]![0]!, [MIDDLE, 2187]],
        ];
        return {
          commands: [
            step('move', [MIDDLE, 2187]),
            ...half.map((to) => step('cubic', ...to)),
            ...line([MIDDLE, UNIT], [UNIT - 575, 7597]),
            ...back.map((to) => step('cubic', ...to)),
            CLOSE,
          ],
          text: [5037, 2277, 16557, 13677],
        };
      },
    ],
  ],
  [
    76,
    [
      [6480, 8640, 4320],
      (v) => {
        const [head, shaft, long] = [v(0), v(1), v(2)];
        const side = (long * (MIDDLE - shaft)) / (MIDDLE - head || 1);
        return {
          commands: polygon(
            fourTimes([
              [MIDDLE, 0],
              [UNIT - head, long],
              [UNIT - shaft, long],
              [UNIT - shaft, shaft],
              [UNIT - long, shaft],
              [UNIT - long, head],
            ]),
          ),
          text: [side, shaft, UNIT - side, UNIT - shaft],
        };
      },
    ],
  ],
  [
    83,
    [
      [5400, 8100, 2700, 9450],
      (v) => {
        const [box, head, long, shaft] = [v(0), v(1), v(2), v(3)];
        return {
          commands: polygon(
            fourTimes([
              [box, box],
              [shaft, box],
              [shaft, long],
              [head, long],
              [MIDDLE, 0],
              [UNIT - head, long],
              [UNIT - shaft, long],
              [UNIT - shaft, box],
            ]),
          ),
          text: [box, box, UNIT - box, UNIT - box],
        };
      },
    ],
  ],
  [
    89,
    [
      [9257, 18514, 6171],
      (v) => {
        const [head, shaft, long] = [v(0), v(1), v(2)];
        const point = (head + UNIT) / 2;
        const inner = head + UNIT - shaft;
        return {
          commands: polygon([
            [point, 0],
            [head, long],
            [inner, long],
            [inner, inner],
            [long, inner],
            [long, head],
            [0, point],
            [long, UNIT],
            [long, shaft],
            [shaft, shaft],
            [shaft, long],
            [UNIT, long],
          ]),
          text: [(long * (shaft - point)) / (UNIT - point || 1), inner, shaft, shaft],
        };
      },
    ],
  ],
  [
    90,
    [
      [9257, 18514, 7200],
      (v) => {
        const [head, shaft, long] = [v(0), v(1), v(2)];
        const inner = head + UNIT - shaft;
        const top = UNIT - ((shaft - inner) * UNIT) / (shaft || 1);
        return {
          commands: polygon([
            [(head + UNIT) / 2, 0],
            [head, long],
            [inner, long],
            [inner, top],
            [0, top],
            [0, UNIT],
            [shaft, UNIT],
            [shaft, long],
            [UNIT, long],
          ]),
          text: [0, top, shaft, UNIT],
        };
      },
    ],
  ],
  [
    91,
    [
      [15126, 2912],
      (v) => {
        // The head is 12158 high whatever is moved, and the bend ends at 12427.
        const [head, shaft] = [v(0), v(1)];
        const [foot, bend] = [12158, 12427];
        const inner = ((foot - 2 * shaft) * bend) / foot;
        return {
          commands: [
            step('move', [UNIT, foot / 2]),
            ...line([head, 0], [head, shaft], [bend, shaft]),
            ...along(-90, -90, bend, foot - shaft, bend, foot),
            ...line([0, UNIT], [inner, UNIT], [inner, foot]),
            ...along(180, 90, bend - inner, shaft, bend, foot),
            ...line([head, foot - shaft], [head, foot]),
            CLOSE,
          ],
          text: [bend, shaft, head + ((UNIT - head) * shaft) / (foot / 2), foot - shaft],
        };
      },
    ],
  ],
  [
    93,
    [
      [16200, 5400],
      (v) => {
        const [head, shaft] = [v(0), v(1)];
        const band = (from: number, to: number): Array<FormulaPathCmd> =>
          polygon([
            [from, shaft],
            [from, UNIT - shaft],
            [to, UNIT - shaft],
            [to, shaft],
          ]);
        return {
          commands: [
            ...polygon([
              [head, 0],
              [head, shaft],
              [3375, shaft],
              [3375, UNIT - shaft],
              [head, UNIT - shaft],
              [head, UNIT],
              [UNIT, MIDDLE],
            ]),
            ...band(1350, 2700),
            ...band(0, 675),
          ],
          text: [3375, shaft, head + ((UNIT - head) * shaft) / MIDDLE, UNIT - shaft],
        };
      },
    ],
  ],
  [
    95,
    [
      [180 * DEGREE, 5400],
      (v) => {
        const from = v(0) / DEGREE;
        const inner = within(v(1), MIDDLE);
        const sweep = turnedBy(180 - 2 * from);
        return {
          commands: [
            step('move', onCircle(from, inner)),
            ...along(from, sweep, inner),
            ...line(onCircle(180 - from, MIDDLE)),
            ...along(180 - from, -sweep, MIDDLE),
            CLOSE,
          ],
          text: arcText(from, inner),
        };
      },
    ],
  ],
  [99, [[-180 * DEGREE, 0, 5400], circularArrow]],
  // msosptNotchedCircularArrow, which Office draws as the plain one.
  [100, [[-180 * DEGREE, 0, 5400], circularArrow]],
  [
    101,
    [
      [],
      () => ({
        // Whatever values it states, it is drawn as it stands.
        commands: [
          step('move', [15662, 14285]),
          ...line([UNIT, 8310], [18630, 8310]),
          ...along(0, -90, 9380, 8310, 9250, 8310),
          ...along(-90, -90, 9250, 8485, 9250, 8485),
          ...line([0, UNIT], [6110, UNIT], [6110, 8310]),
          ...along(180, 90, 2797, 2468, 8907, 8310),
          ...line([9725, 5842]),
          ...along(-90, 90, 2795, 2468, 9725, 8310),
          ...line([9725, 8310]),
          CLOSE,
        ],
        text: [0, 8310, 6110, UNIT],
      }),
    ],
  ],
  [
    182,
    [
      [6480, 8640, 6171],
      (v) => {
        const [head, shaft, long] = [v(0), v(1), v(2)];
        // The arrows to the sides are as thick as the one up, on the page.
        const tall = UNIT / (UNIT - head || 1);
        const point = UNIT - (MIDDLE - head) * tall;
        const [above, below] = [-1, 1].map((k) => point + k * (MIDDLE - shaft) * tall) as [
          number,
          number,
        ];
        const base = long / tall;
        const text = (base * (MIDDLE - shaft)) / (MIDDLE - head || 1);
        const left: ReadonlyArray<Point> = [
          [head, long],
          [shaft, long],
          [shaft, above],
          [base, above],
          [base, 2 * point - UNIT],
          [0, point],
          [base, UNIT],
          [base, below],
        ];
        const right = left.map(([x, y]): Point => [UNIT - x, y]).reverse();
        return {
          commands: polygon([[MIDDLE, 0], ...left, ...right]),
          text: [text, above, UNIT - text, below],
        };
      },
    ],
  ],
]);

// What a block arc holds of its circle's box: Excel's own formula, with the angle in
// degrees all through. Excel for Mac takes the 65536ths for 60000ths in it, so that the
// text of an arch standing on its two feet comes 14 % of the box too low.
function arcText(from: number, inner: number): Rect {
  const [x, y] = onCircle(from, MIDDLE);
  const [, under] = onCircle(from, inner);
  const signed = ((((from + 180) % 360) + 360) % 360) - 180;
  if (signed > 90 || signed === -180) return [0, 0, UNIT, y];
  if (signed > 0) return [UNIT - x, under, x, UNIT];
  if (signed > -90) return [0, y, UNIT, UNIT];
  return [x, 0, UNIT - x, under];
}

/** A sweep in degrees, more than none and at most once round. */
function turnedBy(deg: number): number {
  return ((deg % 360) + 360) % 360 || 360;
}

// Half a ring that ends in a head: from the first angle to the second, the way the
// clock goes. Its head reaches 2700 past the ring on either side and as far on.
function circularArrow(v: (index: number) => number): Outline {
  const [from, to] = [v(0) / DEGREE, v(1) / DEGREE];
  const inner = within(v(2), MIDDLE);
  const [far, near] = [MIDDLE + 2700, inner - 2700];
  const [x, y] = onCircle(to, (MIDDLE + inner) / 2);
  const long = (far - near) / 2;
  const on = (to * Math.PI) / 180;
  const sweep = turnedBy(to - from);
  return {
    commands: [
      step('move', onCircle(to, inner)),
      ...along(to, -sweep, inner),
      ...line(onCircle(from, MIDDLE)),
      ...along(from, sweep, MIDDLE),
      ...line(
        onCircle(to, far),
        [x - long * Math.sin(on), y + long * Math.cos(on)],
        onCircle(to, near),
      ),
      CLOSE,
    ],
    text: IN_CIRCLE,
  };
}

// …and those of them Word draws as thick across as down, by a preset after all: a
// ring's thickness is that share of its box's harmonic mean, and the arrow's
// stripes go by its shorter side (Word's print of our probe spt2, 100 by 60 pt
// and 60 by 100, two values each).
const evenRing: Guides = ({ at, wide, tall }) => ({
  adj: (at(0) * 2 * wide * tall) / (wide + tall),
});
const WORD_RULES: ReadonlyMap<number, readonly [preset: string, rule: PresetRule]> = new Map([
  [23, ['donut', [[5400], evenRing]]],
  [57, ['noSmoking', [[2700], evenRing]]],
  [
    93,
    [
      'stripedRightArrow',
      [[16200, 5400], ({ at, wide }) => ({ adj1: 1 - 2 * at(1), adj2: (1 - at(0)) * wide })],
    ],
  ],
]);

/** §20.1.9.12 — `value` 21600ths of the shape's width or height, as a guide. */
const guide = (name: string, of: 'w' | 'h', value: number): ShapeGuide => ({
  name,
  formula: `*/ ${of} ${String(Math.round(value))} ${String(UNIT)}`,
});

/**
 * The geometry of a binary or VML shape by its type and adjust values; an arc's is
 * {@link arcGeometry}.
 *
 * @param shapeType The MSOSPT.
 * @param widthPt   The width of the shape's own box.
 * @param heightPt  Its height.
 * @param adjust    The adjust values it states (see {@link statedAdjust}); one left out has the
 *                  type's default.
 * @param reader    Whose drawing it is: Word's differs in three types.
 * @returns A DrawingML preset with its values, an outline with its text rectangle where no
 *          preset draws the type, or `undefined` for a type with neither.
 */
export function legacyGeometry(
  shapeType: number,
  widthPt: number,
  heightPt: number,
  adjust: ReadonlyArray<number | undefined> = [],
  reader: 'excel' | 'word' = 'excel',
): ShapeGeometry | undefined {
  const byWord = reader === 'word' ? WORD_RULES.get(shapeType) : undefined;
  const outline = byWord ? undefined : OUTLINE_RULES.get(shapeType);
  if (outline) {
    const [defaults, draw] = outline;
    const { commands, text } = draw((i) => adjust[i] ?? defaults[i] ?? 0);
    const [left, top, right, bottom] = text;
    return {
      kind: 'custom',
      formulas: {
        adjust: [],
        guides: [
          guide('left', 'w', left),
          guide('top', 'h', top),
          guide('right', 'w', right),
          guide('bottom', 'h', bottom),
        ],
        textRect: { left: 'left', top: 'top', right: 'right', bottom: 'bottom' },
        paths: [{ width: UNIT, height: UNIT, commands }],
      },
    };
  }
  const [preset, rule] = byWord ?? [SHAPE_TYPE_PRESETS.get(shapeType), PRESET_RULES.get(shapeType)];
  if (preset === undefined) return undefined;
  if (!rule) return { kind: 'preset', preset, adjust: new Map() };
  const [defaults, guides] = rule;
  const short = Math.min(widthPt, heightPt);
  const against = (side: number): number => (short > 0 ? side / short : 1);
  const values = guides({
    at: (i) => (adjust[i] ?? defaults[i] ?? 0) / UNIT,
    wide: against(widthPt),
    tall: against(heightPt),
  });
  return {
    kind: 'preset',
    preset,
    adjust: new Map(
      Object.entries(values).map(([name, value]) => [name, Math.round(value * 100000)]),
    ),
  };
}

/**
 * Whether a shape type is one that has a geometry of its own.
 *
 * @param shapeType The MSOSPT.
 * @returns `true` for the arc and every type {@link legacyGeometry} draws.
 */
export function isKnownShapeType(shapeType: number): boolean {
  return shapeType === ARC || SHAPE_TYPE_PRESETS.has(shapeType) || OUTLINE_RULES.has(shapeType);
}

/** msosptArc, which no preset draws and whose box is that of the piece drawn. */
const ARC = 19;

/** The space a shape states its path in: §2.3.6.1 to .4 `geoLeft` … `geoBottom`. */
export interface LegacyBounds {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/**
 * msosptArc: a piece of a circle of 21600, drawn in the space the shape's
 * geometry bounds give it, which its box is stretched over; the DrawingML `arc`
 * is a piece of the ellipse its box holds. The adjust values are the angles it
 * runs between, in 65536ths of a degree the way the clock goes, and its circle's
 * middle. Unstated, it is the quarter from the top to the right. The bounds fit
 * what is drawn, so an arc of three quarters has a box twice as wide as its
 * radius: 37625's rings and 23884's rounded frames.
 *
 * @param stated Reads an adjust value.
 * @param bounds The space it is drawn in; a side left out has the type's own.
 * @returns The arc, and the sector it fills.
 */
export function arcGeometry(
  stated: LegacyAdjust,
  bounds: Partial<LegacyBounds>,
): OfficeArtGeometry {
  const adjust = (i: number, otherwise: number): number => stated(i) ?? otherwise;
  const { left = 0, top = 0, right = UNIT, bottom = UNIT } = bounds;
  const [from, to] = [adjust(0, -90 * 65536) / 65536, adjust(1, 0) / 65536];
  const [cx, cy] = [adjust(2, 0) - left, adjust(3, 21600) - top];
  const sweep = (((to - from) % 360) + 360) % 360 || 360;
  const inRadians = (angle: number): number => (angle * Math.PI) / 180;
  const start = arcPoint(cx, cy, 21600, 21600, inRadians(from));
  const curves = arcToBeziers(cx, cy, 21600, 21600, inRadians(from), inRadians(sweep)).flatMap(
    (s): Array<OfficeArtPathCmd> => (s.op === 'cubic' ? [cubicCommand(s)] : []),
  );
  const commands: ReadonlyArray<OfficeArtPathCmd> = [
    { kind: 'move', x: start[0], y: start[1] },
    ...curves,
  ];
  return {
    pathWidth: right - left,
    pathHeight: bottom - top,
    commands,
    parts: [
      {
        commands: [...commands, { kind: 'line', x: cx, y: cy }, { kind: 'close' }],
        unstroked: true,
      },
      { commands, unfilled: true },
    ],
  };
}

/**
 * The arc of a binary shape, by its properties.
 *
 * @param shapeType The MSOSPT.
 * @param opt       The shape's FOPT body and property count, where it has one.
 * @returns The path, or `undefined` for any other type.
 */
export function binaryArc(
  shapeType: number,
  opt?: { readonly data: Uint8Array; readonly count: number },
): OfficeArtGeometry | undefined {
  if (shapeType !== ARC) return undefined;
  const stated = (id: number): number | undefined => {
    const raw = opt ? optProperty(opt.data, opt.count, id) : undefined;
    return raw === undefined ? undefined : raw | 0;
  };
  const side = (name: keyof LegacyBounds, id: number): Partial<LegacyBounds> => {
    const value = stated(id);
    return value === undefined ? {} : { [name]: value };
  };
  return arcGeometry((i) => stated(PROP_ADJUST_VALUE + i), {
    ...side('left', PROP_GEO_LEFT),
    ...side('top', PROP_GEO_TOP),
    ...side('right', PROP_GEO_RIGHT),
    ...side('bottom', PROP_GEO_BOTTOM),
  });
}

const cubicCommand = ({
  x1,
  y1,
  x2,
  y2,
  x,
  y,
}: Extract<PathSegment, { op: 'cubic' }>): OfficeArtPathCmd => ({
  kind: 'cubic',
  x1,
  y1,
  x2,
  y2,
  x,
  y,
});
