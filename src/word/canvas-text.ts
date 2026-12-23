// §20.1.2.2.41 `a:txSp` — the words of a shape in a locked canvas (§20.3), which
// are DrawingML's and know no paragraph, style or list of the document's.

import type { ShapeTextBody } from '@/core/document-model';
import type { DrawnTextLoss } from '@/core/drawingml/text-xml';

import { drawnParagraphsXml } from '@/core/drawingml/text-xml';

/**
 * The `a:txSp` of a shape in a locked canvas.
 *
 * @param text   The shape's text, its properties resolved.
 * @param bodyPr The `a:bodyPr` that places it.
 * @param lose   Told of what it cannot hold.
 */
export const canvasTextXml = (
  text: ShapeTextBody,
  bodyPr: string,
  lose: (what: DrawnTextLoss) => void,
): string =>
  `<a:txSp><a:txBody>${bodyPr}<a:lstStyle/>${drawnParagraphsXml(text.content, lose)}</a:txBody>` +
  '<a:useSpRect/></a:txSp>';
