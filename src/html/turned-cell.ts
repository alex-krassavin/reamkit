// §18.8.1 `textRotation` — a worksheet cell's turned text and its lean, in CSS.
// The rules are Excel's as the page layout has them (src/layout/turned-cell.ts),
// but how long the text is only the browser knows. Everything that depends on
// it is a share of that length, which a percentage of the text's own box is.

import type { Border, TableCell, TurnedCellText } from '@/core/document-model';
import type { CellLean } from '@/core/document-model/leaned-row';

/** What the cell round turned text looks like. */
export interface TurnedFrame {
  /** Its width less its padding, in points. */
  readonly widthPt: number;
  /** Its height less its padding: its rows' own. */
  readonly heightPt: number;
  /** Whether its rows keep that height whatever they hold. */
  readonly isFixed: boolean;
  readonly padBottomPt: number;
  /** The size of its largest letters. */
  readonly sizePt: number;
}

/** A length in CSS: so much of the text's own, and so many points. */
interface Share {
  readonly ofLength: number;
  readonly pt: number;
}

/** Where a slanted text stands, in terms of its first line's length. */
export interface SlantPlaces {
  /** How far right of the room's left edge the text's box is moved. */
  readonly shift: Share;
  /** What of the height the text does not need its alignment gives the shift, in a leaned cell. */
  readonly lifted?: { readonly times: number; readonly over: Share };
  /** The height the text takes. */
  readonly height: Share;
  /** How far along its own direction each line begins after the one before it. */
  readonly stagger: number;
}

const SHARE = { left: 0, top: 0, center: 0.5, right: 1, bottom: 1 } as const;

/** The height of a line of turned text, in its letters' size. */
const LINE = 1.2;

/** How far apart a stack's letters stand past their own height: Excel sets Arial 10 each 13 pt. */
const STACK_GAP = '.17em';

/** What a cell's rules take of its row, so that the text does not deepen it. */
const RULE_PT = 0.75;

/**
 * Where slanted text stands in its cell: placeTurned's sums with the length
 * left open. The text's box is set against the room's side the alignment names
 * (the left one in a leaned cell), as wide as the text is long.
 *
 * @param text  How it is turned.
 * @param down  The cell's vertical alignment.
 * @param lines How many lines it has.
 * @param frame The cell.
 * @returns The places.
 */
export function placeSlant(
  text: TurnedCellText & { readonly turn: number },
  down: 'top' | 'center' | 'bottom',
  lines: number,
  frame: Pick<TurnedFrame, 'widthPt' | 'heightPt' | 'padBottomPt' | 'sizePt'>,
): SlantPlaces {
  const rad = (Math.abs(text.turn) * Math.PI) / 180;
  const [sin, cos] = [Math.sin(rad), Math.cos(rad)];
  const cot = cos / sin;
  const up = text.turn > 0;
  const line = frame.sizePt * LINE;
  const step = ((lines - 1) * line) / sin;
  const at = SHARE[text.across];
  const height = { ofLength: sin, pt: line * cos };
  const stagger = (up ? 1 : -1) * line * cot;
  if (!text.leans) {
    return {
      shift: {
        ofLength: at * (1 - cos),
        pt: up ? (1 - at) * line * sin - at * step : (1 - at) * step - at * line * sin,
      },
      height,
      stagger,
    };
  }
  const own = at * frame.widthPt;
  const lift = 1 - SHARE[down];
  const lifted = {
    times: (up ? 1 : -1) * lift,
    over: { ofLength: -cos, pt: (frame.heightPt - line * cos) * cot },
  };
  return {
    shift: up
      ? { ofLength: 0, pt: own + ((1 - at) * line) / sin - at * step + frame.padBottomPt * cot }
      : {
          ofLength: -cos,
          pt: own + (1 - at) * step - (at * line) / sin - frame.padBottomPt * cot,
        },
    ...(lift > 0 ? { lifted } : {}),
    height,
    stagger,
  };
}

/**
 * A cell's turned text in HTML.
 *
 * A quarter turn is a vertical writing mode, a stack an upright one; both are
 * cut at the cell. A slant is a level line turned about where it begins, and
 * runs on over the cells beside it.
 *
 * @param cell       The cell, its text turned.
 * @param frame      Its size.
 * @param paragraphs The HTML of its paragraphs.
 * @returns The HTML.
 */
export function turnedCellHtml(
  cell: TableCell,
  frame: TurnedFrame,
  paragraphs: ReadonlyArray<string>,
): string {
  const text = cell.properties.turnedText!;
  const { turn, across, indent = 0, wraps } = text;
  const down = cell.properties.verticalAlign ?? 'bottom';
  const heightPt = Math.max(1, frame.heightPt - RULE_PT);
  const keepsHeight = frame.isFixed || wraps === 'row';
  const room = [
    'display:flex',
    `${keepsHeight ? 'height' : 'min-height'}:${fmt(heightPt)}pt`,
    ...(indent > 0 ? [`padding-${across}:${fmt(indent)}pt`] : []),
  ];
  if (turn === 'stacked' || Math.abs(turn) === 90) {
    room.push(`justify-content:${FLEX[across]}`);
    if (keepsHeight) room.push('overflow:hidden');
    // A stack that does not wrap may run out over its top, where its foot is kept.
    if (turn === 'stacked' && wraps === undefined) room.push(`align-items:${FLEX[down]}`);
    const inner = [
      ...(turn === 'stacked'
        ? ['writing-mode:vertical-lr', 'text-orientation:upright', `letter-spacing:${STACK_GAP}`]
        : ['writing-mode:vertical-rl', 'text-orientation:sideways']),
      ...(turn === 90 ? ['transform:rotate(180deg)'] : []),
      'flex:none',
      ...(wraps === 'row' ? [] : ['white-space:nowrap']),
    ];
    return `<div style="${room.join(';')}"><div style="${inner.join(';')}">${paragraphs.join('')}</div></div>`;
  }
  const inner = { ...frame, widthPt: frame.widthPt - indent, heightPt };
  const places = placeSlant({ ...text, turn }, down, paragraphs.length, inner);
  room.push(
    `justify-content:${FLEX[text.leans ? 'left' : across]}`,
    `align-items:${FLEX[down]}`,
    ...(keepsHeight ? ['overflow:visible clip'] : []),
  );
  const line = frame.sizePt * LINE;
  const { shift, lifted } = places;
  const x =
    `${fmt(shift.ofLength * 100)}% + ${fmt(shift.pt)}pt` +
    (lifted
      ? ` + ${fmt(lifted.times)}*max(0pt,${fmt(lifted.over.pt)}pt + ${fmt(lifted.over.ofLength * 100)}%)`
      : '');
  // The room the turned text takes, a share of its length by way of a padding,
  // and the text itself, which takes none: it begins at that room's foot where
  // it reads upwards and at its top where it reads down.
  const spacer = `<div style="padding-top:calc(${fmt(places.height.ofLength * 100)}% + ${fmt(places.height.pt)}pt)"></div>`;
  const others = (paragraphs.length - 1) * line;
  const css = [
    `line-height:${fmt(line)}pt`,
    'white-space:nowrap',
    `transform-origin:0 ${fmt(line)}pt`,
    `transform:translateX(calc(${x})) rotate(${fmt(-turn)}deg)`,
    ...(turn > 0
      ? [`margin:${fmt(-line)}pt 0 ${fmt(-others)}pt`]
      : [`margin:${fmt(places.height.pt - line)}pt 0 ${fmt(-others - places.height.pt)}pt`]),
  ];
  const body = `<div style="${css.join(';')}">${paragraphs
    .map((p, i) =>
      i === 0 ? p : `<div style="position:relative;left:${fmt(i * places.stagger)}pt">${p}</div>`,
    )
    .join('')}</div>`;
  return `<div style="${room.join(';')}"><div style="flex:none">${turn > 0 ? spacer + body : body + spacer}</div></div>`;
}

const FLEX = {
  left: 'flex-start',
  top: 'flex-start',
  center: 'center',
  right: 'flex-end',
  bottom: 'flex-end',
} as const;

/**
 * What a leaned cell draws along its slope: a box as large as the cell, skewed
 * about its foot, behind the table's text.
 *
 * @param lean    What it draws.
 * @param turnDeg How far its text is turned.
 * @param borderCss The CSS of a border on a side.
 * @returns The HTML; the cell has to be positioned.
 */
export function leanHtml(
  lean: CellLean,
  turnDeg: number,
  borderCss: (side: string, border: Border) => ReadonlyArray<string>,
): string {
  // A side's width is measured level, the rule across its own direction.
  const sin = Math.sin((Math.abs(turnDeg) * Math.PI) / 180);
  const slanted = (rule: Border): Border => ({
    ...rule,
    width: ((rule.width ?? 0.5) / sin) as NonNullable<Border['width']>,
  });
  const css = [
    'position:absolute',
    'inset:0',
    'z-index:-1',
    'box-sizing:border-box',
    `transform:skewX(${fmt(-Math.sign(turnDeg) * (90 - Math.abs(turnDeg)))}deg)`,
    'transform-origin:0 100%',
    ...(lean.shading ? [`background-color:#${lean.shading.colorHex}`] : []),
    ...(lean.left ? borderCss('left', slanted(lean.left)) : []),
    ...(lean.right ? borderCss('right', slanted(lean.right)) : []),
    ...(lean.top ? borderCss('top', lean.top) : []),
  ];
  return `<div style="${css.join(';')}"></div>`;
}

function fmt(n: number): string {
  return String(Math.round(n * 1000) / 1000 || 0);
}
