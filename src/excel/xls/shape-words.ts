import type { Alignment, BodyElement, RunProperties, ShapeTextBody } from '@/core/document-model';
import type { XlsxFont } from '@/core/spreadsheet-model';
import type { EscherTextBox } from '@/excel/xls/escher';
import { pt } from '@/core/ir';
import { firstStrongDirection } from '@/core/bidi';
import { withLineSymbolsRead } from '@/core/drawingml/symbol-text';
import { runPropsOfFont } from '@/excel/print-model';
import { automaticMargins } from '@/excel/text-margins';

/** [MS-XLS] §2.4.329 TxO: the words of a text object, and how they are set. */
export interface TextObject {
  readonly text: string;
  /** Where each stretch of one font begins, and that font's index (§2.5.132 FormatRun). */
  readonly runs: ReadonlyArray<{ readonly at: number; readonly font: number }>;
  /** Across the box: 1 left, 2 centre, 3 right, 4 justified, 7 distributed. */
  readonly across: number;
  /** Down the box: 1 top, 2 middle, 3 foot, 4 justified, 7 distributed. */
  readonly down: number;
  /** 0 level, 1 letter under letter, 2 a quarter turn left, 3 a quarter turn right. */
  readonly turn: number;
}

const LEFT = 1;
const CENTRE = 2;
const RIGHT = 3;
const TOP = 1;
/** A font that names no size is counted at Excel's old usual one. */
const USUAL_PT = 10;
const FOOT = 3;
const ACROSS: ReadonlyMap<number, Alignment> = new Map([
  [LEFT, 'left'],
  [CENTRE, 'center'],
  [RIGHT, 'right'],
  [4, 'both'],
  [7, 'distribute'],
]);
const TURNED: ReadonlyMap<number, NonNullable<ShapeTextBody['vertical']>> = new Map([
  [2, 'vert270'],
  [3, 'vert'],
]);

/**
 * A text object → the body of its shape: a paragraph for each line its author
 * ended, a run for each stretch of one font.
 *
 * @param words The text object.
 * @param box   How the shape sets words in it.
 * @param fonts The workbook's Font records, by index.
 * @returns The body.
 */
export function shapeWords(
  words: TextObject,
  box: EscherTextBox,
  fonts: ReadonlyArray<XlsxFont | undefined>,
): ShapeTextBody {
  const content: Array<BodyElement> = [];
  let from = 0;
  for (const line of words.text.split('\n')) {
    content.push(paragraphOf(line, from, words, box, fonts));
    from += line.length + 1;
  }
  const vertical = TURNED.get(words.turn);
  return {
    content,
    ...(box.insets === 'automatic' ? automaticInsets(words, fonts) : statedInsets(box.insets)),
    anchor: words.down === FOOT ? 'b' : words.down <= TOP ? 't' : 'ctr',
    ...(vertical ? { vertical } : {}),
    ...(box.noWrap ? { noWrap: true } : {}),
    // Such a box is as large as its words in their own face. In a stand-in for it
    // they may be a hair wider: a note of 15228.xls broke for a third of a point.
    ...(box.isFitted ? { shrinkToFit: 'in stand-in' as const, isFitted: true as const } : {}),
    // Any other shows the lines it has room for, and the first always.
    ...(box.isFitted || box.hasDrawingMLCopy
      ? {}
      : { overflowClip: { vertical: true, isExcelsOwn: true as const } }),
  };
}

// One line, which begins `from` characters into the text.
function paragraphOf(
  line: string,
  from: number,
  { text, runs, across }: TextObject,
  { direction }: EscherTextBox,
  fonts: ReadonlyArray<XlsxFont | undefined>,
): BodyElement {
  const propsAt = (at: number): RunProperties => {
    const font = fonts[runs.filter((r) => r.at <= at).at(-1)?.font ?? -1];
    return font ? runPropsOfFont(font) : {};
  };
  const to = from + line.length;
  const starts = [from, ...runs.map((r) => r.at).filter((at) => at > from && at < to)];
  const rtl =
    direction === 'by its letters'
      ? firstStrongDirection(text) === 'rtl'
      : direction === 'right to left';
  // A `bidi` paragraph's "left" is its start; the record names a side.
  const side = ACROSS.get(across);
  const alignment = rtl && side === 'left' ? 'right' : rtl && side === 'right' ? 'left' : side;
  return {
    kind: 'paragraph',
    paragraph: {
      properties: { ...(alignment ? { alignment } : {}), bidi: rtl },
      runs: withLineSymbolsRead(
        starts.map((at, i) => ({
          text: text.slice(at, starts[i + 1] ?? to),
          properties: propsAt(at),
        })),
      ),
    },
  };
}

function statedInsets(
  insets: Exclude<EscherTextBox['insets'], 'automatic'>,
): Partial<ShapeTextBody> {
  const { left, top, right, bottom } = insets;
  return {
    ...(left !== undefined ? { insetLeft: pt(left) } : {}),
    ...(top !== undefined ? { insetTop: pt(top) } : {}),
    ...(right !== undefined ? { insetRight: pt(right) } : {}),
    ...(bottom !== undefined ? { insetBottom: pt(bottom) } : {}),
  };
}

// The margins Excel gives a box that leaves them to it.
function automaticInsets(
  { runs, across, down }: TextObject,
  fonts: ReadonlyArray<XlsxFont | undefined>,
): Partial<ShapeTextBody> {
  const font = fonts[runs[0]?.font ?? 0];
  return automaticMargins({
    face: font?.name,
    sizePt: font?.sizePt ?? USUAL_PT,
    left: across !== RIGHT,
    right: across > LEFT,
    top: down !== FOOT,
    bottom: down > TOP,
  });
}
