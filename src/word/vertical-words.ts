// The words of a Word document in lines that run down: Word stands their East
// Asian letters upright and turns the others.

import type { BodyElement, SectionProperties } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import { tellOfUpright } from '@/core/drawingml/undrawn';
import { FEATURES } from '@/core/ir';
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
 * §17.6.20 — which way a section's lines run, where they are not level.
 *
 * @param val The direction, as `w:textDirection` names it.
 */
export function sectionDirection(
  val: string | undefined,
): Pick<SectionProperties, 'textDirection' | 'undrawnTextDirection'> {
  if (val === 'tbRl' || val === 'btLr') return { textDirection: val };
  if (val === 'tbRlV' || val === 'tbLrV') return { undrawnTextDirection: val };
  return {};
}

/**
 * Tells of a section whose lines run down and are drawn level, and of East Asian letters that Word stands upright in lines that run down and that
 * are drawn on their side like the others: in a box (§20.1.10.83 `eaVert`), a cell
 * (§17.4.71 `tbRlV`, `tbLrV`), a frame (§17.3.1.41 `tbRlV`) or a whole section
 * (§17.6.20 `tbRl`). In a cell and a frame `tbRl` lays them down in Word too, and in
 * a section `btLr` does (our probes ea1 to ea3).
 *
 * @param flow The parsed document.
 * @param tell Told once.
 */
export function tellOfVerticalWords(flow: FlowDoc, tell: TellUndrawn): void {
  let start = 0;
  // A .doc of one section lists none.
  const only = flow.section ? [{ properties: flow.section, endIndex: flow.body.length }] : [];
  for (const { properties, endIndex } of flow.sections.length > 0 ? flow.sections : only) {
    if (properties.undrawnTextDirection) {
      tell('degraded', FEATURES.text, 'the lines of a section that run down are drawn level');
    }
    if (properties.textDirection === 'tbRl')
      tellOfUpright(wordsOf(flow.body.slice(start, endIndex)), tell);
    start = endIndex;
  }
  forEachElementInFlow(flow, (element) => {
    if (element.kind === 'table') {
      for (const { properties, content } of element.table.rows.flatMap((row) => row.cells)) {
        if (properties.uprightEastAsian) tellOfUpright(wordsOf(content), tell);
      }
    } else if (element.kind === 'paragraph') {
      const { frame, textDirection } = element.paragraph.properties;
      if (frame && textDirection === 'tbRlV') tellOfUpright(wordsOf([element]), tell);
    } else if (element.kind === 'shape' && element.shape.text?.uprightEastAsian) {
      tellOfUpright(wordsOf(element.shape.text.content), tell);
    }
  });
}
