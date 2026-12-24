// The words of a Word document in lines that run down: Word stands their East
// Asian letters upright and turns the others.

import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import { tellOfUpright } from '@/core/drawingml/undrawn';
import { forEachElementInFlow } from '@/core/ir/walk-flow';

// The words of these lines, their tables' among them; a drawing's stand its own way.
const wordsOf = (elements: ReadonlyArray<BodyElement>): string =>
  elements
    .flatMap((element) => {
      if (element.kind === 'paragraph') return element.paragraph.runs.map((run) => run.text);
      if (element.kind !== 'table') return [];
      return element.table.rows.flatMap((row) => row.cells.map((cell) => wordsOf(cell.content)));
    })
    .join('');

/**
 * Tells of East Asian letters that Word stands upright in lines that run down and that
 * are drawn on their side like the others: in a box (§20.1.10.83 `eaVert`), a cell
 * (§17.4.71 `tbRl`), a frame (§17.3.1.41) or a whole section (§17.6.20).
 *
 * @param flow The parsed document.
 * @param tell Told once.
 */
export function tellOfVerticalWords(flow: FlowDoc, tell: TellUndrawn): void {
  let start = 0;
  for (const { properties, endIndex } of flow.sections) {
    if (properties.textDirection) tellOfUpright(wordsOf(flow.body.slice(start, endIndex)), tell);
    start = endIndex;
  }
  forEachElementInFlow(flow, (element) => {
    if (element.kind === 'table') {
      for (const { properties, content } of element.table.rows.flatMap((row) => row.cells)) {
        if (properties.textDirection === 'vert') tellOfUpright(wordsOf(content), tell);
      }
    } else if (element.kind === 'paragraph') {
      const { frame, textDirection } = element.paragraph.properties;
      if (frame && textDirection === 'tbRl') tellOfUpright(wordsOf([element]), tell);
    } else if (element.kind === 'shape' && element.shape.text?.uprightEastAsian) {
      tellOfUpright(wordsOf(element.shape.text.content), tell);
    }
  });
}
