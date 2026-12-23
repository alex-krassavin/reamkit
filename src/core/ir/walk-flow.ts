// One owner for the way through a document: every element its body, bands,
// notes and comments hold, and those these hold in turn.

import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';

/**
 * Hand every element of a document to `see`, in reading order: those of the
 * body, the bands, the notes and the comments, of a table's cells, of the words
 * in a shape and of the drawings over a spreadsheet grid. A group's members are
 * each a shape of their own, after the group, and so are the shapes drawn over a
 * chart, after the chart.
 *
 * @param flow The parsed document.
 * @param see  Called with each element, before those it holds.
 */
export function forEachElementInFlow(flow: FlowDoc, see: (element: BodyElement) => void): void {
  const visit = (elements: ReadonlyArray<BodyElement>): void => {
    forEachElement(elements, see, flow.charts);
  };
  visit(flow.body);
  for (const band of flow.headersFooters?.values() ?? []) visit(band);
  for (const note of flow.footnotes?.values() ?? []) visit(note);
  for (const separator of flow.footnoteSeparators?.values() ?? []) visit(separator);
  for (const separator of flow.endnoteSeparators?.values() ?? []) visit(separator);
  for (const note of flow.endnotes?.values() ?? []) visit(note);
  for (const comment of flow.comments?.values() ?? []) visit(comment.content);
}

/**
 * Hand every one of these elements to `see`, and those they hold in turn (see
 * {@link forEachElementInFlow}).
 *
 * @param elements The elements.
 * @param see      Called with each, before those it holds.
 * @param charts   The document's charts, for the shapes drawn over them.
 */
export function forEachElement(
  elements: ReadonlyArray<BodyElement>,
  see: (element: BodyElement) => void,
  charts?: FlowDoc['charts'],
): void {
  const visit = (held: ReadonlyArray<BodyElement>): void => {
    for (const element of held) {
      see(element);
      if (element.kind === 'table') {
        for (const row of element.table.rows) for (const cell of row.cells) visit(cell.content);
        visit(element.table.overlay?.drawings ?? []);
      } else if (element.kind === 'shape') {
        const { text, children } = element.shape;
        if (text) visit(text.content);
        for (const { shape } of children ?? []) visit([{ kind: 'shape', shape }]);
      } else if (element.kind === 'chart') {
        const over = charts?.get(element.chart.chartRelId)?.shapesOver;
        for (const { shape } of over ?? []) visit([{ kind: 'shape', shape }]);
      }
    }
  };
  visit(elements);
}
