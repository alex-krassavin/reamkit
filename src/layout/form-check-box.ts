// §17.16.5.20 FORMCHECKBOX — the box Word for Mac draws for a form checkbox:
// not a glyph of any face, but a square it strokes itself in the run's colour.
// Its cell is as wide as the line of the run's face at the box's size is tall,
// and the square stands 1.08pt inside it on every side, ruled 0.72pt; a ticked
// box is crossed corner to corner, 0.48pt. Times New Roman's box at 12pt is a
// cell 13.80pt wide with an 11.52pt square, Calibri's 14.65pt with 12.48pt,
// Courier New's 13.59pt; at 20pt Times New Roman's is 23pt and 20.88pt, at 5pt
// 5.75pt and 3.60pt (our probes cb1 to cb3, 20.12).

import type { TextToken } from '@/layout/page-doc';
import type { VectorShape } from '@/core/vector';

/** How far inside its cell Word strokes a form checkbox's square, in points. */
const FORM_CHECK_BOX_INSET_PT = 1.08;
/** The width of the square's rule. */
const FORM_CHECK_BOX_RULE_PT = 0.72;
/** The width of a ticked box's diagonals. */
const FORM_CHECK_BOX_TICK_PT = 0.48;

/**
 * The strokes of a form checkbox, in a frame whose origin is the left end of
 * its cell on the baseline, y up.
 *
 * @param box       The token's box: its tick and its cell's reach about the baseline.
 * @param widthPt   The cell's width.
 * @param colorHex  The run's colour, which Word rules it in.
 * @param transform The frame's matrix onto the page.
 * @returns The square, and the diagonals of a ticked box; nothing for a cell too small to hold one.
 */
export function formCheckBoxShapes(
  box: NonNullable<TextToken['formCheckBox']>,
  widthPt: number,
  colorHex: string,
  transform: VectorShape['transform'],
): Array<VectorShape> {
  const left = FORM_CHECK_BOX_INSET_PT;
  const right = widthPt - FORM_CHECK_BOX_INSET_PT;
  const bottom = FORM_CHECK_BOX_INSET_PT - box.descentPt;
  const top = box.ascentPt - FORM_CHECK_BOX_INSET_PT;
  if (right <= left || top <= bottom) return [];
  const square: VectorShape = {
    paths: [
      {
        segments: [
          { op: 'move', x: left, y: bottom },
          { op: 'line', x: right, y: bottom },
          { op: 'line', x: right, y: top },
          { op: 'line', x: left, y: top },
          { op: 'close' },
        ],
      },
    ],
    stroke: { colorHex, widthPt: FORM_CHECK_BOX_RULE_PT },
    transform,
  };
  if (!box.checked) return [square];
  const diagonals: VectorShape = {
    paths: [
      {
        segments: [
          { op: 'move', x: left, y: top },
          { op: 'line', x: right, y: bottom },
        ],
      },
      {
        segments: [
          { op: 'move', x: right, y: top },
          { op: 'line', x: left, y: bottom },
        ],
      },
    ],
    stroke: { colorHex, widthPt: FORM_CHECK_BOX_TICK_PT },
    transform,
  };
  return [square, diagonals];
}
