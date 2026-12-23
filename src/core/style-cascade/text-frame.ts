// §17.3.1.11 — what makes a text frame of a paragraph's w:framePr.

import type { FrameProperties } from '@/core/document-model/types';

/**
 * Whether a `w:framePr` makes a frame of its paragraph, or leaves it in the
 * text. Word (for Mac, our probes tfr, tfs and tfu, in every compatibility
 * mode) asks for any one thing that is not a paragraph's own: a size, an offset
 * or an alignment other than left, a wrap other than `auto`, a horizontal
 * anchor other than the text, or the text as the vertical one. `w:hSpace`, a
 * `w:vAnchor` of the page or the margin, `w:xAlign="left"`, `w:yAlign="inline"`
 * and zeros (which fdo70812.docx gives in its defaults, to every paragraph) make
 * none. LibreOffice makes none of an `inline` one whatever else it says, and does
 * make one of `w:wrap="auto"` or of any `w:vAnchor` alone. It frames no
 * paragraph for what its style alone says (our probe tez).
 *
 * @param frame         What the paragraph's `w:framePr` says.
 * @param byLibreOffice Whether by LibreOffice's rule, not Word's.
 * @returns Whether the paragraph stands in a frame.
 */
export function isTextFrame(frame: FrameProperties, byLibreOffice = false): boolean {
  const { xAlign, yAlign, wrap, hAnchor, vAnchor } = frame;
  if (frame.dropCap !== undefined) return true;
  if (byLibreOffice) {
    if (yAlign === 'inline' || frame.fromStyle === true) return false;
    if (wrap === 'auto' || vAnchor !== undefined) return true;
  }
  return (
    (frame.widthPt ?? 0) > 0 ||
    (frame.heightPt ?? 0) > 0 ||
    (frame.xPt ?? 0) !== 0 ||
    (frame.yPt ?? 0) !== 0 ||
    (xAlign !== undefined && xAlign !== 'left') ||
    (yAlign !== undefined && yAlign !== 'inline') ||
    (wrap !== undefined && wrap !== 'auto') ||
    (hAnchor !== undefined && hAnchor !== 'text') ||
    vAnchor === 'text'
  );
}
