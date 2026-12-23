// The notes of a written sheet: the part with their texts and the one with their boxes.

import type { Loss } from '@/core/ir';
import type { Sheet, SheetDoc } from '@/core/ir/sheet';
import type { PartCollection, Relationship } from '@/core/opc';
import type { WorkbookColors } from '@/excel/styles-parser';

import { FEATURES } from '@/core/ir';
import { leadTo } from '@/core/opc';
import { drawingGrid } from '@/excel/writer/drawing-xml';
import { commentsXml, noteBoxesXml, notesOf } from '@/excel/writer/notes-xml';

const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';

/** The kind of part the older drawings are, which a package says by their extension. */
export const CT_VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

/** What the notes of all sheets share. */
export interface NotesContext {
  readonly parts: PartCollection;
  readonly losses: Array<Loss>;
  /** What a colour of the written workbook can point at. */
  readonly colors: WorkbookColors;
}

/** What a sheet with notes leads to; its `<legacyDrawing>` names the boxes. */
export interface WrittenNotes {
  readonly boxesRelId: string;
  readonly relationships: ReadonlyArray<Relationship>;
}

/**
 * Put a sheet's notes in.
 *
 * @param sheet  The sheet.
 * @param number Which of the workbook's sheets it is, from 1.
 * @param from   The sheet's place in the package.
 * @param doc    Its workbook.
 * @param ctx    What the notes of all sheets share.
 * @returns What the sheet leads to; undefined for one without notes.
 */
export function writeSheetNotes(
  { name, grid, comments = [] }: Sheet,
  number: number,
  from: string,
  doc: SheetDoc,
  { parts, losses, colors }: NotesContext,
): WrittenNotes | undefined {
  const notes = notesOf(comments);
  const talks = notes.filter(({ isTalk }) => isTalk).length;
  if (talks > 0) {
    losses.push({
      severity: 'degraded',
      feature: FEATURES.comments,
      detail: `${talks} conversation(s) are written as notes, without their dates`,
      where: `sheet "${name}"`,
    });
  }
  if (notes.length === 0) return undefined;
  const boxes = noteBoxesXml(notes, number, drawingGrid(grid, doc.styles));
  const [texts, drawing] = [
    parts.add('xl/comments1.xml', CT_COMMENTS, commentsXml(notes, colors)),
    parts.add('xl/drawings/vmlDrawing1.vml', CT_VML, boxes),
  ];
  return {
    boxesRelId: 'rIdBoxes',
    relationships: [
      leadTo(from, 'rIdNotes', `${OFFICE_REL}/comments`, texts),
      leadTo(from, 'rIdBoxes', `${OFFICE_REL}/vmlDrawing`, drawing),
    ],
  };
}
