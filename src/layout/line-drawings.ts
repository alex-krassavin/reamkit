// The drawings that stand in a line of text.
//
// A Word document sets a shape, a group, a chart or a diagram in its line as it
// does a picture: as one character of it. The document model has no such run. It
// holds the drawing as a block just ahead of its paragraph, and the run it stood
// in says so (`Run.liftedDrawing`), which is all a medium without lines of its
// own needs. The page has lines, so before a document is laid out each drawing
// goes back to its run, and the line sets it where it stood. Left a block, it
// stood above its words, and two that shared a line stood one under the other:
// tdf123435.docx sets two groups side by side with a tab between them.

import type {
  BodyElement,
  ChartBlock,
  ImageBlock,
  Paragraph,
  Run,
  RunProperties,
  ShapeBlock,
  ShapeGroupChild,
  Table,
} from '@/core/document-model';

/** A drawing that stands in a line, as the document holds it. */
export type LineDrawing = Extract<BodyElement, { kind: 'image' | 'shape' | 'chart' }>;

/**
 * A run that a drawing stands in. To all that asks no more than how much room it
 * takes it is a picture's, of the drawing's size and with nothing to show.
 */
interface DrawingRun extends Run {
  readonly lineDrawing?: LineDrawing;
}

/** A document's body with its drawings in their lines (see {@link drawingsInLines}). */
export interface BodyInLines {
  readonly body: ReadonlyArray<BodyElement>;
  /** Where each of the sections asked about ends in it. */
  readonly ends: ReadonlyArray<number>;
}

/**
 * The drawing that stands in a run.
 *
 * @param run The run.
 * @returns Its drawing; `undefined` where it holds none, or a picture among words.
 */
export function lineDrawingOf(run: Run): LineDrawing | undefined {
  return (run as DrawingRun).lineDrawing;
}

/**
 * Some content with each drawing that stood in a line back in it, in tables and
 * text boxes too, however deep.
 *
 * @param content The content.
 * @param alone   Whether a drawing alone in its paragraph stands in a line as well,
 *                as it does in a Word document: a line of a font, that keeps the room
 *                its effects ask for. Else it stays a block.
 * @returns The content; `content` itself where no line of it holds a drawing.
 */
export function drawingsInLines(
  content: ReadonlyArray<BodyElement>,
  alone: boolean,
): ReadonlyArray<BodyElement> {
  return bodyInLines(content, [], alone).body;
}

/**
 * {@link drawingsInLines} over a document's body, whose sections end at blocks of
 * it: each drawing taken into a line leaves one block fewer.
 *
 * @param content The body.
 * @param ends    One past the last block of each section.
 * @param alone   As for {@link drawingsInLines}.
 * @returns The body, and the ends in it; both as given where nothing changes.
 */
export function bodyInLines(
  content: ReadonlyArray<BodyElement>,
  ends: ReadonlyArray<number>,
  alone: boolean,
): BodyInLines {
  const inside = mapShared(content, (el) => elementInLines(el, alone));
  const chained = chainsOf(inside);
  const taken = new Set<number>();
  const filled = new Map<number, BodyElement>();
  inside.forEach((el, i) => {
    if (el.kind !== 'paragraph') return;
    const own = drawingsOf(inside, i, el.paragraph, chained);
    if (!own) return;
    for (const at of own) taken.add(at);
    filled.set(i, {
      ...el,
      paragraph: withDrawings(
        el.paragraph,
        own.map((at) => inside[at] as LineDrawing),
      ),
    });
  });
  if (alone) {
    inside.forEach((el, i) => {
      const inFlow = el.kind === 'image' ? !el.image.float : standsInLine(el, chained);
      if (!inFlow || taken.has(i)) return;
      const drawing = el as LineDrawing;
      const { paragraphProperties: properties, runProperties = {} } = blockOf(drawing);
      const paragraph = { properties, runs: [drawingRun(drawing, runProperties)] };
      filled.set(i, { kind: 'paragraph', paragraph });
    });
  }
  if (filled.size === 0) return { body: inside, ends };
  const body: Array<BodyElement> = [];
  const placeOf: Array<number> = [];
  inside.forEach((el, i) => {
    placeOf.push(body.length);
    if (!taken.has(i)) body.push(filled.get(i) ?? el);
  });
  placeOf.push(body.length);
  return { body, ends: ends.map((end) => placeOf[end] ?? body.length) };
}

/**
 * The blocks that stood in a paragraph's lines: the last of those ahead of it,
 * as many as it has runs for, with the drawings anchored in it among them.
 *
 * @param content   The blocks.
 * @param at        The paragraph's index in them.
 * @param paragraph The paragraph.
 * @param chained   The chains of boxes among them (see {@link chainsOf}).
 * @returns Their indexes, in order; `undefined` where it has none, or there are
 *   fewer than it has runs for.
 */
function drawingsOf(
  content: ReadonlyArray<BodyElement>,
  at: number,
  paragraph: Paragraph,
  chained: ReadonlySet<string>,
): ReadonlyArray<number> | undefined {
  const marks = paragraph.runs.filter((run) => run.liftedDrawing === true).length;
  if (marks === 0) return undefined;
  const own: Array<number> = [];
  for (let i = at - 1; i >= 0 && own.length < marks; i--) {
    const el = content[i]!;
    if (standsInLine(el, chained)) own.unshift(i);
    else if (!isAnchored(el)) return undefined;
  }
  return own.length === marks ? own : undefined;
}

/**
 * The chains of two text boxes or more (`wps:linkedTxbx`) among some blocks. Their
 * boxes hand the text on from block to block, so they stay blocks.
 */
function chainsOf(content: ReadonlyArray<BodyElement>): ReadonlySet<string> {
  const seen = new Set<string>();
  const chained = new Set<string>();
  for (const el of content) {
    const id = el.kind === 'shape' ? el.shape.text?.chain?.id : undefined;
    if (id === undefined) continue;
    if (seen.has(id)) chained.add(id);
    seen.add(id);
  }
  return chained;
}

/** Whether a block is a drawing that may have stood in a line. A picture's run keeps it. */
function standsInLine(el: BodyElement, chained: ReadonlySet<string>): boolean {
  if (el.kind === 'shape') return !el.shape.float && !chained.has(el.shape.text?.chain?.id ?? '');
  return el.kind === 'chart' && !el.chart.float;
}

function isAnchored(el: BodyElement): boolean {
  if (el.kind === 'image') return el.image.float !== undefined;
  if (el.kind === 'shape') return el.shape.float !== undefined;
  return el.kind === 'chart' && el.chart.float !== undefined;
}

/** A paragraph with a drawing in each run that has the place of one. */
function withDrawings(paragraph: Paragraph, drawings: ReadonlyArray<LineDrawing>): Paragraph {
  let next = 0;
  const runs = paragraph.runs.flatMap((run): ReadonlyArray<Run> => {
    if (run.liftedDrawing !== true) return [run];
    const drawing = drawings[next++]!;
    const { liftedDrawing: _place, ...words } = run;
    const own = drawingRun(drawing, run.properties);
    // A run that carries a picture draws nothing else, so what a field's run
    // holds beside its drawing goes on in one of its own.
    const more = Object.keys(words).length > 2 || run.text !== '';
    return more ? [own, words] : [own];
  });
  // The page the paragraph opens was opened by the first of them.
  const opens = drawings.some((d) => blockOf(d).paragraphProperties.pageBreakBefore === true);
  return {
    ...paragraph,
    runs,
    ...(opens ? { properties: { ...paragraph.properties, pageBreakBefore: true } } : {}),
  };
}

function drawingRun(drawing: LineDrawing, properties: RunProperties): DrawingRun {
  const { width, height } = blockOf(drawing);
  return { text: '', properties, inlineImage: { width, height }, lineDrawing: drawing };
}

/**
 * What a drawing's element holds.
 *
 * @param drawing The element.
 * @returns The picture, the shape or the chart.
 */
export function blockOf(drawing: LineDrawing): ImageBlock | ShapeBlock | ChartBlock {
  if (drawing.kind === 'image') return drawing.image;
  return drawing.kind === 'shape' ? drawing.shape : drawing.chart;
}

function elementInLines(el: BodyElement, alone: boolean): BodyElement {
  if (el.kind === 'table') {
    const table = tableInLines(el.table, alone);
    return table === el.table ? el : { ...el, table };
  }
  if (el.kind === 'shape') {
    const shape = shapeInLines(el.shape, alone);
    return shape === el.shape ? el : { ...el, shape };
  }
  return el;
}

function tableInLines(table: Table, alone: boolean): Table {
  const rows = mapShared(table.rows, (row) => {
    const cells = mapShared(row.cells, (cell) => {
      const content = drawingsInLines(cell.content, alone);
      return content === cell.content ? cell : { ...cell, content };
    });
    return cells === row.cells ? row : { ...row, cells };
  });
  return rows === table.rows ? table : { ...table, rows };
}

function shapeInLines(shape: ShapeBlock, alone: boolean): ShapeBlock {
  let out = shape;
  if (shape.text) {
    const content = drawingsInLines(shape.text.content, alone);
    if (content !== shape.text.content) out = { ...out, text: { ...shape.text, content } };
  }
  if (shape.children) {
    const children = mapShared(shape.children, (member): ShapeGroupChild => {
      const own = shapeInLines(member.shape, alone);
      return own === member.shape ? member : { ...member, shape: own };
    });
    if (children !== shape.children) out = { ...out, children };
  }
  return out;
}

/** `items` mapped by `f`: the same array where `f` changed none of them. */
function mapShared<T>(items: ReadonlyArray<T>, f: (item: T) => T): ReadonlyArray<T> {
  let out: Array<T> | undefined;
  items.forEach((item, i) => {
    const next = f(item);
    if (next !== item) out ??= items.slice(0, i);
    out?.push(next);
  });
  return out ?? items;
}
