import { WORD_LINE_METRICS } from './word-face-lines';

/**
 * The line Excel for Mac sets a text box's paragraphs on, where it is not
 * Word's ({@link WORD_LINE_METRICS}): the ascent, the gap above it and the
 * descent of each face's `hhea` line, in 2048ths of the size. Excel draws with
 * the faces it ships, whose Times New Roman states no line gap, so its line
 * stands 1.107 of the size where Word's stands 1.15. Measured on our probes
 * x8o — six paragraphs a box in Calibri, Arial, Times New Roman, Cambria,
 * Candara, Verdana, Georgia and Courier New at 11 and 20 pt, each face on its
 * hhea line within Excel's 0.96 pt rounding — and x8p, thirty paragraphs at
 * 11 pt: Calibri 1.2226 of the size apart, Arial 1.1503, Times 1.1067.
 */
const EXCEL_LINE_METRICS: ReadonlyMap<string, readonly [number, number, number]> = (() => {
  const times = [1825, 0, 443] as const;
  return new Map<string, readonly [number, number, number]>([
    ['times new roman', times],
    ['times', times],
    ['liberation serif', times],
    ['tinos', times],
  ]);
})();

/**
 * How high Excel sets a single line of a family in a text box.
 *
 * @param family The family's name, in any case.
 * @returns The ascent, the gap above it and the descent, in 2048ths of the size, or
 *   `undefined` for a family that stands on the line of the face that draws it.
 */
export function excelLineParts(family: string): readonly [number, number, number] | undefined {
  const name = family.trim().toLowerCase();
  return EXCEL_LINE_METRICS.get(name) ?? WORD_LINE_METRICS.get(name);
}
