// §21.1.2.1.1 `a:bodyPr @spcFirstLastPara` — the space at the two ends of a box's words.

import type { FlowDoc } from '@/core/ir/flow';
import type { ShapeTextBody } from '@/core/document-model/types';

/** Whether the space before a box's first paragraph counts, and the one after its last. */
export interface OuterSpaces {
  readonly before: boolean;
  readonly after: boolean;
}

/**
 * Which of a box's outer spaces count.
 *
 * Word counts both in a text box of its own, in vertical text and in the height a box is fitted
 * to (our probes tcj 1–14); LibreOffice the first alone (fdo65295.docx). The drawing engine, which sets the text of
 * a deck, of a sheet's shapes, of a diagram and of a locked canvas, leaves out the first and, but
 * on a sheet, the last (dgn; i8i, i9e), unless the box asks for them.
 *
 * @param text          The words.
 * @param typesetBy     The program whose rules set them.
 * @param byLibreOffice Whether LibreOffice draws them, which does not read what a box asks for
 *                      (its PDF of our probe spc1).
 * @returns What counts.
 */
export function outerSpaces(
  text: ShapeTextBody,
  typesetBy: FlowDoc['typesetBy'],
  byLibreOffice = false,
): OuterSpaces {
  if (text.keepsOuterSpace === true && !byLibreOffice)
    return { before: text.warp === undefined, after: true };
  const isDrawn = text.insetFromEdge === true;
  return {
    before: typesetBy === 'word' && !isDrawn && text.warp === undefined,
    after: typesetBy !== 'powerpoint' && !isDrawn && !byLibreOffice,
  };
}
