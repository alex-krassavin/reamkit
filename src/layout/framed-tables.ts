// §17.3.1.11 — tables whose paragraphs carry a w:framePr.

import type {
  BodyElement,
  CellMerge,
  FrameProperties,
  Paragraph,
  Table,
  TableRow,
} from '@/core/document-model/types';
import { isTextFrame } from '@/core/style-cascade/text-frame';

/** The frame each table made here stands in. */
const frames = new WeakMap<Table, FrameProperties>();

/** The frame an element stands in, a paragraph's own or its rows'; undefined where it stands in the text. */
export function frameOf(el: BodyElement, byLibreOffice: boolean): FrameProperties | undefined {
  if (el.kind === 'table') return frames.get(el.table);
  if (el.kind !== 'paragraph') return undefined;
  const { frame } = el.paragraph.properties;
  return frame && isTextFrame(frame, byLibreOffice) ? frame : undefined;
}

/** Whether two frames are one: Word asks that they say the same throughout. */
export const sameFrame = (
  a: FrameProperties | undefined,
  b: FrameProperties | undefined,
): boolean => JSON.stringify(a, FRAME_KEYS) === JSON.stringify(b, FRAME_KEYS);

/** What a frame says, whoever says it, in one order. */
const FRAME_KEYS: Array<Exclude<keyof FrameProperties, 'fromStyle'>> = [
  'widthPt',
  'heightPt',
  'heightRule',
  'xPt',
  'yPt',
  'xAlign',
  'yAlign',
  'hAnchor',
  'vAnchor',
  'wrap',
  'hSpacePt',
  'vSpacePt',
  'dropCap',
  'lines',
];

/**
 * The tables of a body that stand in text frames, by whose rules it is set.
 *
 * Word floats a table row by row (for Mac, our probes tfr, tfs, tfu and tgb):
 * a row goes by the `w:framePr` of its first paragraph, its own or its style's,
 * and by no other. Where its first cell begins with another table, the first
 * paragraph is that one's. Rows of one frame that follow
 * each other stand in it together; one of another frame, or of none, parts the
 * table. `w:tblpPr` beats them all, and so does the cell a table is nested in.
 *
 * LibreOffice floats no table so, and leaves a paragraph of the same frame above
 * or below it in the text too.
 *
 * @param body          The body.
 * @param ends          Where its sections end.
 * @param byLibreOffice Whether by LibreOffice's rules, not Word's.
 * @returns The body, each frame's rows a table of their own ({@link frameOf}),
 *          and where its sections end in it.
 */
export function withFramedTables(
  body: ReadonlyArray<BodyElement>,
  ends: ReadonlyArray<number>,
  byLibreOffice: boolean,
): { readonly body: ReadonlyArray<BodyElement>; readonly ends: ReadonlyArray<number> } {
  if (
    !body.some((el) => el.kind === 'table' && framesOfRows(el.table, byLibreOffice).some(Boolean))
  )
    return { body, ends };
  if (byLibreOffice) return { body: withNeighboursInText(body), ends };
  const out: Array<BodyElement> = [];
  const placeOf: Array<number> = [];
  for (const el of body) {
    placeOf.push(out.length);
    if (el.kind === 'table') out.push(...parted(el));
    else out.push(el);
  }
  placeOf.push(out.length);
  return { body: out, ends: ends.map((end) => placeOf[end] ?? out.length) };
}

/** The frame of each of a table's rows. */
function framesOfRows(
  table: Table,
  byLibreOffice: boolean,
): ReadonlyArray<FrameProperties | undefined> {
  if (table.properties.float) return table.rows.map(() => undefined);
  return table.rows.map((row) => {
    const frame = firstParagraph(table, row)?.properties.frame;
    return frame && isTextFrame(frame, byLibreOffice) ? frame : undefined;
  });
}

/** The paragraph a row begins with, be it of a table its first cell begins with. */
function firstParagraph({ properties }: Table, row: TableRow | undefined): Paragraph | undefined {
  // A right-to-left table's cells are held as they are drawn: its first is the last.
  const cell = row?.cells.at(properties.rightToLeft === true ? -1 : 0);
  const first = cell?.content.find((el) => el.kind === 'paragraph' || el.kind === 'table');
  if (first?.kind === 'table') return firstParagraph(first.table, first.table.rows[0]);
  return first?.kind === 'paragraph' ? first.paragraph : undefined;
}

/**
 * A table parted where one frame ends and another, or the text, begins. A cell
 * merged down across the parting is one of each part, and shows what it holds
 * there (our probe tfu, 10 and 11).
 */
function parted(
  el: Extract<BodyElement, { kind: 'table' }>,
): ReadonlyArray<Extract<BodyElement, { kind: 'table' }>> {
  const { table } = el;
  const ofRows = framesOfRows(table, false);
  const parts: Array<{ frame: FrameProperties | undefined; rows: Array<TableRow> }> = [];
  table.rows.forEach((row, i) => {
    const part = parts.at(-1);
    if (part && sameFrame(part.frame, ofRows[i])) part.rows.push(row);
    else parts.push({ frame: ofRows[i], rows: [row] });
  });
  return parts.map(({ frame, rows }) => {
    const own = { ...table, rows: parts.length > 1 ? mergedWithin(rows) : rows };
    if (frame) frames.set(own, frame);
    return { ...el, table: own };
  });
}

/** Rows whose cells are merged with none above the first or below the last. */
function mergedWithin(rows: ReadonlyArray<TableRow>): ReadonlyArray<TableRow> {
  const cut = (merge: CellMerge | undefined, first: boolean, last: boolean): typeof merge => {
    const above = !first && (merge === 'middle' || merge === 'end');
    const below = !last && (merge === 'middle' || merge === 'start');
    return above ? (below ? 'middle' : 'end') : below ? 'start' : undefined;
  };
  return rows.map((row, i) => ({
    ...row,
    cells: row.cells.map((cell) => {
      const { merge, ...properties } = cell.properties;
      const own = cut(merge, i === 0, i === rows.length - 1);
      return own === merge
        ? cell
        : { ...cell, properties: { ...properties, ...(own ? { merge: own } : {}) } };
    }),
  }));
}

/** A body whose paragraphs beside a table of their own frame stand in the text, as it does. */
function withNeighboursInText(body: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> {
  const out = [...body];
  body.forEach((el, at) => {
    if (el.kind !== 'table') return;
    const rows = framesOfRows(el.table, true);
    for (const [step, frame] of [
      [-1, rows[0]],
      [1, rows.at(-1)],
    ] as const) {
      if (!frame) continue;
      for (let i = at + step; ; i += step) {
        const next = body[i];
        if (next?.kind !== 'paragraph' || !sameFrame(next.paragraph.properties.frame, frame)) break;
        const { frame: _none, ...properties } = next.paragraph.properties;
        out[i] = { ...next, paragraph: { ...next.paragraph, properties } };
      }
    }
  });
  return out;
}
