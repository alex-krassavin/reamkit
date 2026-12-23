// The room Excel leaves round the words of a note, and of a box of the older
// kind, where the file leaves it to Excel.
import type { ShapeTextBody } from '@/core/document-model';
import { pt } from '@/core/ir';
import { digitEm } from '@/excel/print-model';

/** What the margins go by. */
export interface MarginsFor {
  /** The face and size the words begin in. */
  readonly face: string | undefined;
  readonly sizePt: number;
  /** The sides the words stand against: both of a pair where they stand between the two. */
  readonly left: boolean;
  readonly right: boolean;
  readonly top: boolean;
  readonly bottom: boolean;
}

const LARGE_PT = 12;

/**
 * The margins Excel sets such words in, on the sides they stand against alone:
 * a line set to the left runs on to the box's right side.
 *
 * At the sides it is the room of a cell's words and a pixel, a quarter of the
 * font's digit rounded up and two (§18.3.1.13), in whole hundredths of an inch.
 * So Excel for Mac prints notes in five faces of 8, 10, 12 and 14 pt (probe
 * old1, where a pixel is a point): 1.44 pt in Arial 8, 2.16 in Arial 10 to 14
 * and in Verdana 8 to 12, 2.88 in Verdana 14. At the 96 pixels to an inch of Windows,
 * the ones we count a column in, it is what Excel states where it writes such a
 * box into an .xlsx: 27432 EMU in Arial 10, Tahoma 8, Segoe UI 8, Times New
 * Roman 9 and Calibri 11, 36576 in Arial 12 (284 boxes in 9 workbooks of our
 * corpus).
 *
 * Above and below no rule fits all it states: 18288 EMU in the first three,
 * 22860 in Times New Roman 9 and Arial 12, 27432 in Calibri 11. On a Mac it is
 * 1.44 pt at every size. 15228.xls has 24 one-line boxes fitted to Tahoma 8,
 * 12.8 to 13.5 pt tall, which the 3.6 pt of any other box would not hold.
 *
 * @param words What the margins go by.
 * @returns The four insets.
 */
export function automaticMargins(
  words: MarginsFor,
): Required<Pick<ShapeTextBody, 'insetLeft' | 'insetTop' | 'insetRight' | 'insetBottom'>> {
  const { face, sizePt } = words;
  const digitPx = Math.round(digitEm(face) * Math.round((sizePt * 96) / 72));
  const marginPx = Math.ceil(digitPx / 4) + 1;
  const x = (Math.round((marginPx / 96) * 100) / 100) * 72;
  const y = sizePt >= LARGE_PT ? 1.8 : 1.44;
  return {
    insetLeft: pt(words.left ? x : 0),
    insetTop: pt(words.top ? y : 0),
    insetRight: pt(words.right ? x : 0),
    insetBottom: pt(words.bottom ? y : 0),
  };
}
