// §20.1.7.6 `a:xfrm` — a turned shape in HTML: the room it takes on the page, and how its words
// stand in it. The sums are the page layout's own (`emitShapeText` in layout/styled-layout).

import type { ShapeBlock, ShapeShadow, ShapeTextBody, ShapeTransform } from '@/core/document-model';
import { fmt } from '@/html/css-number';
import {
  DEFAULT_INSET_LR_PT,
  DEFAULT_INSET_TB_PT,
  quarterTurns,
} from '@/core/drawingml/shape-render';
import { castShadow } from '@/core/drawingml/shape-shadow';

/** A box's size, in points. */
interface Size {
  readonly width: number;
  readonly height: number;
}

/** `@rot` in degrees, clockwise, within a turn. */
export const turnDegrees = (turned: { readonly rotation60k?: number } | undefined): number =>
  ((turned?.rotation60k ?? 0) % 21600000) / 60000;

/**
 * How far a box turned about its middle reaches across and down.
 *
 * @param degrees How far it is turned.
 * @param size    The box, upright.
 */
export function reachOf(degrees: number, { width, height }: Size): Size {
  if (degrees % 180 === 0) return { width, height };
  const angle = (degrees * Math.PI) / 180;
  const [cos, sin] = [Math.abs(Math.cos(angle)), Math.abs(Math.sin(angle))];
  return { width: width * cos + height * sin, height: width * sin + height * cos };
}

/**
 * Gives a turned shape the room it reaches over, so that it covers nothing beside it and is
 * not cut at the page's edge: its upright box stands in the middle of that room.
 *
 * @param html  The shape, as large as its upright box.
 * @param shape The shape.
 * @param look  More of what the room looks like.
 */
export function inItsRoom(html: string, shape: ShapeBlock, look = ''): string {
  const { width: w, height: h, transform } = shape;
  const { width, height } = reachOf(turnDegrees(transform), shape);
  if (width === w && height === h) return html;
  return (
    `<div style="${look}position:relative;width:${fmt(width)}pt;height:${fmt(height)}pt">` +
    `<div style="position:absolute;left:${fmt((width - w) / 2)}pt;top:${fmt((height - h) / 2)}pt;` +
    `width:${fmt(w)}pt;height:${fmt(h)}pt">${html}</div></div>`
  );
}

/** What stands on each side of a box, from the top clockwise. */
type Sides = readonly [top: number, right: number, bottom: number, left: number];

/** The same, each moved on to the next side round so many times. */
const movedOn = (sides: Sides, quarters: number): Sides =>
  [0, 1, 2, 3].map((side) => sides[(side + 4 - (quarters % 4)) % 4]!) as unknown as Sides;

/** How the box of a shape's words stands. */
interface WordsTurn {
  /** How far it is turned about the shape's middle, in degrees from 0 to 360. */
  readonly degrees: number;
  /** The quarters the shape is turned by where the box takes its room and stays level. */
  readonly quarters: number;
  /** Its insets, by its own sides. */
  readonly insets: Sides;
}

/** §21.1.2.1.1 — words turned with their shape and by themselves; lines that run up are ones that run down, on their head. */
function turnOfWords({ transform, vml }: ShapeBlock, text: ShapeTextBody): WordsTurn {
  const { vertical, upright, warp } = text;
  const insets: Sides = [
    text.insetTop ?? DEFAULT_INSET_TB_PT,
    text.insetRight ?? DEFAULT_INSET_LR_PT,
    text.insetBottom ?? DEFAULT_INSET_TB_PT,
    text.insetLeft ?? DEFAULT_INSET_LR_PT,
  ];
  // §20.1.10.55 — words that stay upright stand in the box as it is once turned, to the
  // nearest quarter, but for DrawingML's lines on their side and WordArt.
  const quarters =
    upright === true && (!vertical || vml === true) && !warp
      ? quarterTurns(transform?.rotation60k ?? 0)
      : 0;
  const withShape =
    upright === true ? 0 : turnDegrees(transform) + (transform?.flipV === true ? 180 : 0);
  const onHead = vertical === 'vert270' ? 2 : 0;
  const degrees = (withShape + turnDegrees(text) + onHead * 90) % 360;
  return {
    degrees: (degrees + 360) % 360,
    quarters,
    insets: movedOn(insets, quarters + onHead),
  };
}

/**
 * Where a shape's words stand in its upright box, and how they are turned there. The box is
 * as large as the shape has it: words that do not fit run past it, as on the page.
 *
 * @param shape The shape.
 * @param text  Its words.
 * @returns The look of the box they stand in.
 */
export function wordsBoxCss(shape: ShapeBlock, text: ShapeTextBody): string {
  const { width, height } = shape;
  const { degrees, quarters, insets } = turnOfWords(shape, text);
  const swap = quarters % 2 === 1 ? (width - height) / 2 : 0;
  const [top, right, bottom, left] = insets.map((side, i) => side + (i % 2 === 1 ? swap : -swap));
  return [
    `left:${fmt(left!)}pt;right:${fmt(right!)}pt;top:${fmt(top!)}pt;bottom:${fmt(bottom!)}pt`,
    ...(degrees === 0
      ? []
      : [
          `transform:rotate(${fmt(degrees)}deg)`,
          `transform-origin:${fmt(width / 2 - left!)}pt ${fmt(height / 2 - top!)}pt`,
        ]),
    ...(text.vertical ? [runningDown(text)] : []),
  ].join(';');
}

/** §20.1.10.83 — lines that run down, their letters on their side but for East Asian ones that stand. */
const runningDown = ({ uprightEastAsian }: ShapeTextBody): string =>
  `writing-mode:vertical-rl;text-orientation:${uprightEastAsian === true ? 'mixed' : 'sideways'}`;

/** The looks of a box that grows with its words, of what holds its drawing and of what holds them. */
interface GrowingBox {
  readonly box: string;
  readonly drawing: string;
  readonly words: string;
}

/** How a box follows its words. */
interface BoxFit {
  /** The drawing is as large as the box, however large that is: as in Word. */
  readonly isStretched: boolean;
  /** The box is as high as its words, and says no height of its own. */
  readonly isFitted: boolean;
  /** The inset at the foot is held free. */
  readonly hasFootRoom: boolean;
  /** The words do not wrap, and the box is as long as they are. */
  readonly isUnwrapped: boolean;
}

/** The quarters a shape's words are turned by in its room, or `undefined` where they stand askew in it. */
function quartersInRoom(shape: ShapeBlock, text: ShapeTextBody): number | undefined {
  const { degrees, quarters } = turnOfWords(shape, text);
  const turns = degrees / 90;
  const shapeTurns = turnDegrees(shape.transform) / 90;
  if (!Number.isInteger(turns) || !Number.isInteger(shapeTurns)) return undefined;
  if ((turns + quarters - shapeTurns) % 2 !== 0) return undefined;
  // East Asian letters that stand in lines on their side have no writing mode.
  return text.uprightEastAsian === true && turns % 2 !== 0 ? undefined : turns;
}

/**
 * Whether the box of a shape's words is the room its turned shape takes, and their lines run
 * level in it, down, up or on their head: such a box can make room for more of them.
 *
 * @param shape The shape.
 * @param text  Its words.
 */
export const isInItsRoom = (shape: ShapeBlock, text: ShapeTextBody): boolean =>
  quartersInRoom(shape, text) !== undefined;

/**
 * A box that stands in the flow and makes room for the words that do not fit it: the way
 * its lines follow one another, and as far on every side of the drawing as on the page.
 *
 * @param shape The shape, whose words are in its room ({@link isInItsRoom}).
 * @param text  Its words.
 * @param fit   How the drawing and the box follow them.
 * @returns Its looks.
 */
export function growingBox(shape: ShapeBlock, text: ShapeTextBody, fit: BoxFit): GrowingBox {
  const turns = quartersInRoom(shape, text) ?? 0;
  const [head, right, foot, left] = turnOfWords(shape, text).insets;
  const insets: Sides = [head, right, fit.hasFootRoom ? foot : 0, left];
  /** Where the next line goes, from down the page clockwise: level lines, running down, … */
  const way = (turns + (text.vertical ? 1 : 0)) % 4;
  const isLevel = way % 2 === 0;
  const { width, height } = reachOf(turnDegrees(shape.transform), shape);
  const [w, h] = [`${fmt(width)}pt`, `${fmt(height)}pt`];
  const padding = movedOn(insets, turns + (way >= 2 ? 2 : 0))
    .map((side) => `${fmt(side)}pt`)
    .join(' ');
  return {
    box: `position:relative;display:grid;${roomCss(w, h, isLevel, fit)}`,
    drawing: `position:absolute;${fit.isStretched ? 'inset:0' : placeOfDrawing(text, way, fit)}`,
    words: [
      `position:relative;${isLevel ? 'min-width:0' : 'box-sizing:border-box'}`,
      ...(isLevel || (fit.isUnwrapped && fit.isStretched)
        ? []
        : [`${fit.isUnwrapped ? 'min-height' : 'height'}:${h}`]),
      `padding:${padding}`,
      ...(isLevel ? [] : [runningDown(text)]),
      ...(way >= 2 ? ['transform:rotate(180deg)'] : []),
      ...(fit.isUnwrapped && !fit.isStretched && !isLevel ? ['white-space:nowrap'] : []),
    ].join(';'),
  };
}

/**
 * How large a growing box is. Its lines are as long as the shape is wide, or high where they
 * run down or up; it grows where they follow one another. One whose words do not wrap grows
 * along them too, or, in Word, is as long as the longest line. No level one is wider than the
 * page, where a line does break: the reader would have to scroll sideways for its end.
 */
function roomCss(w: string, h: string, isLevel: boolean, fit: BoxFit): string {
  const { isUnwrapped, isStretched, isFitted } = fit;
  const least = isFitted ? '' : `min-height:${h};`;
  if (isLevel) {
    if (!isUnwrapped) return `width:${w};${least}max-width:100%`;
    const own = isStretched ? '' : `min-width:min(${w},100%);`;
    return `width:max-content;${own}${least}max-width:100%`;
  }
  const across = `width:max-content;min-width:${w}`;
  if (!isUnwrapped) return `${across};height:${h}`;
  return isStretched ? across : `${across};min-height:${h}`;
}

/** Where the drawing of a growing box stands in it: as far from the words' ends as on the page. */
function placeOfDrawing(text: ShapeTextBody, way: number, { isUnwrapped }: BoxFit): string {
  const anchor = text.anchor ?? 't';
  /** The side the first line is held against, clockwise from the top. */
  const side = (way + (anchor === 'b' ? 2 : 0)) % 4;
  if (isUnwrapped) {
    const against = sideOfWords(text);
    const begins = against === 'center' ? undefined : (way + (against === 'left' ? 3 : 1)) % 4;
    const held = new Set([begins, anchor === 'ctr' ? undefined : side]);
    const at = (from: number, to: number): string =>
      held.has(from) ? 'flex-start' : held.has(to) ? 'flex-end' : 'center';
    return `inset:0;display:flex;justify-content:${at(3, 1)};align-items:${at(0, 2)}`;
  }
  if (anchor === 'ctr') {
    return way % 2 === 0
      ? 'left:0;top:0;bottom:0;display:flex;align-items:center'
      : 'left:0;right:0;top:0;display:flex;justify-content:center';
  }
  // At the foot a flex box, for a drawing in a line of text has the room of its descenders under it.
  return ['left:0;top:0', 'top:0;right:0', 'left:0;bottom:0;display:flex', 'left:0;top:0'][side]!;
}

/** The side words that do not wrap are set against: that of their first paragraph. */
function sideOfWords(text: ShapeTextBody): 'left' | 'center' | 'right' {
  const first = text.content.find((el) => el.kind === 'paragraph');
  const { alignment, bidi } = first?.kind === 'paragraph' ? first.paragraph.properties : {};
  if (alignment === 'center') return 'center';
  // §17.3.1.13 — "right" is the end of a line, and that of a `w:bidi` paragraph is on the left.
  return (alignment === 'right') === (bidi === true) ? 'left' : 'right';
}

/**
 * §21.1.2.1.1 `@wrap="none"` — words as long as they are in a box that does not grow: they
 * run out of it on the side, or the sides, away from the one they are set against.
 *
 * @param text The words.
 * @returns The look of a box round them.
 */
export function unwrappedCss(text: ShapeTextBody): string {
  const side = { left: 'flex-start', center: 'center', right: 'flex-end' }[sideOfWords(text)];
  return `align-self:${side};inline-size:max-content;min-inline-size:100%;white-space:nowrap`;
}

/** How far a style sheet turns the words of a shape, clockwise in degrees. */
export function styleTurnOf(shape: ShapeBlock, text: ShapeTextBody, grows: boolean): number {
  const turns = quartersInRoom(shape, text) ?? 0;
  const byBox = grows
    ? (turns + (text.vertical ? 1 : 0)) % 4 >= 2
      ? 180
      : 0
    : turnOfWords(shape, text).degrees;
  return byBox + turnDegrees({ rotation60k: text.cameraTurn60k ?? 0 });
}

/**
 * §20.1.8.45 — the shadow of a shape's words as a style sheet has to state it. What turns the
 * words there turns their shadow with them, which falls on the page as the file has it.
 *
 * @param shadow    The shadow as the file states it.
 * @param turn      How what casts it is turned and mirrored.
 * @param styleTurn How far the style sheet turns the words (see {@link styleTurnOf}).
 * @returns The shadow in the frame of the words. One scaled or skewed is left as it is.
 */
export function shadowOfTurnedWords(
  shadow: ShapeShadow,
  turn: ShapeTransform,
  styleTurn: number,
): ShapeShadow {
  if (shadow.warp) return shadow;
  const { dxPt: x, dyPt: y } = castShadow(
    shadow,
    { paths: [], transform: [1, 0, 0, 1, 0, 0] },
    turn,
  );
  const rad = (-styleTurn * Math.PI) / 180;
  const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
  return { ...shadow, dxPt: x * cos - y * sin, dyPt: x * sin + y * cos };
}
