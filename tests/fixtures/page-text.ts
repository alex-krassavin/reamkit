import type { PdfFile, PdfPage } from '@/pdf-reader/document';
import type { TextRun } from '@/pdf-reader/content';
import { extractPageText } from '@/pdf-reader/text';

/**
 * A page's text as a reader takes it: what stands one after another on a line, in one font and
 * size, is one run. The words of a slide are shown glyph by glyph, each moved on to where the
 * layout has the next (a glyph is a whole number of eighths of a point wide there), and
 * `extractPageText` gives every such piece as a run of its own.
 *
 * @param file The parsed PDF.
 * @param page Its page.
 * @returns The runs, joined where less than a twentieth of the size is between them.
 */
export function joinedPageText(file: PdfFile, page: PdfPage): Array<TextRun> {
  const joined: Array<TextRun> = [];
  for (const run of extractPageText(file, page)) {
    const before = joined.at(-1);
    const near = run.fontSizePt / 20;
    if (
      before?.fontKey === run.fontKey &&
      before.fontSizePt === run.fontSizePt &&
      before.colorHex === run.colorHex &&
      before.angleDeg === run.angleDeg &&
      Math.hypot(run.x - before.endX, run.y - before.endY) < near
    ) {
      joined[joined.length - 1] = {
        ...before,
        text: before.text + run.text,
        endX: run.endX,
        endY: run.endY,
      };
    } else joined.push(run);
  }
  return joined;
}
