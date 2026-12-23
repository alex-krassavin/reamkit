// ECMA-376 Part 1 §18.7 and Part 4 §19 — the notes of a written sheet: their
// texts are one part and their boxes another, a drawing of the older kind.

import type { SheetComment, SheetNoteBox } from '@/core/ir/sheet';
import type { SheetRichRun } from '@/core/spreadsheet-model';
import type { WorkbookColors } from '@/excel/styles-parser';
import type { DrawingGrid } from '@/excel/writer/drawing-xml';

import { parseAreaRef } from '@/excel/defined-name-ref';
import { cellsUnder } from '@/excel/sheet-drawing';
import { richRunsXml } from '@/excel/writer/strings-xml';
import { MAIN_NS, XML_DECL, cellRef, escapeText } from '@/excel/writer/xml';

/** A note as a cell has one: a conversation is one with all that was said. */
export interface Note {
  readonly row: number;
  readonly column: number;
  readonly author: string;
  readonly runs: ReadonlyArray<SheetRichRun>;
  /** Whether the sheet shows it, not only marks its cell. */
  readonly isShown: boolean;
  readonly box?: SheetNoteBox;
  /** Whether it was a conversation. */
  readonly isTalk: boolean;
}

/**
 * The notes of a sheet, one to a cell.
 *
 * @param comments The sheet's comments. Of a conversation every one becomes a
 *                 paragraph under its author's name, and what Excel leaves in the
 *                 note for versions that know none is left out.
 * @returns The notes, by row and column; one that names no cell is not among them.
 */
export function notesOf(comments: ReadonlyArray<SheetComment>): ReadonlyArray<Note> {
  const byCell = new Map<string, Array<SheetComment>>();
  for (const comment of comments) {
    const said = byCell.get(comment.ref);
    if (said) said.push(comment);
    else byCell.set(comment.ref, [comment]);
  }
  return [...byCell]
    .flatMap(([ref, said]): ReadonlyArray<Note> => {
      const area = parseAreaRef(ref);
      return area ? [noteOf(area.startRow, area.startColumn, said)] : [];
    })
    .sort((a, b) => a.row - b.row || a.column - b.column);
}

function noteOf(row: number, column: number, said: ReadonlyArray<SheetComment>): Note {
  const talk = said.filter(({ threaded }) => threaded);
  const isTalk = talk.length > 0;
  const own = isTalk ? talk : said.slice(-1);
  const shown = said.find((c) => c.shown)?.shown;
  const box = shown ?? said.find((c) => c.hiddenBox)?.hiddenBox;
  return {
    row,
    column,
    author: own[0]?.author ?? '',
    runs: isTalk ? talk.flatMap(remark) : own.flatMap((c) => c.runs ?? [{ text: c.text }]),
    isShown: shown !== undefined,
    ...(box ? { box } : {}),
    isTalk,
  };
}

function remark({ author, text }: SheetComment, i: number): Array<SheetRichRun> {
  const line = i > 0 ? '\n' : '';
  return author
    ? [{ text: `${line}${author}:`, bold: true }, { text: ` ${text}` }]
    : [{ text: `${line}${text}` }];
}

/**
 * §18.7.6 `<comments>` — the texts.
 *
 * @param notes  The notes.
 * @param colors What a colour of the written workbook can point at.
 * @returns The part's XML.
 */
export function commentsXml(notes: ReadonlyArray<Note>, colors: WorkbookColors): string {
  const authors = [...new Set(notes.map(({ author }) => author))];
  return (
    `${XML_DECL}<comments xmlns="${MAIN_NS}"><authors>` +
    authors.map((author) => `<author>${escapeText(author)}</author>`).join('') +
    '</authors><commentList>' +
    notes
      .map(
        ({ row, column, author, runs }) =>
          `<comment ref="${cellRef(row, column)}" authorId="${authors.indexOf(author)}">` +
          `<text>${richRunsXml(runs, colors)}</text></comment>`,
      )
      .join('') +
    '</commentList></comments>'
  );
}

// Shapes are numbered in blocks of 1024, and a sheet's drawing has its own.
const SHAPE_BLOCK = 1024;
const BOX_TYPE = '_x0000_t202';

/**
 * Part 4 §19 — the notes' boxes.
 *
 * @param notes The notes.
 * @param block Which of the blocks of shape numbers is the sheet's, from 1.
 * @param grid  The sheet's columns and rows.
 * @returns The part's XML.
 */
export function noteBoxesXml(notes: ReadonlyArray<Note>, block: number, grid: DrawingGrid): string {
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml"' +
    ' xmlns:o="urn:schemas-microsoft-com:office:office"' +
    ' xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>` +
    `<v:shapetype id="${BOX_TYPE}" coordsize="21600,21600" o:spt="202"` +
    ' path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>' +
    '<v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    notes.map((note, i) => noteBoxXml(note, block * SHAPE_BLOCK + 1 + i, i + 1, grid)).join('') +
    '</xml>'
  );
}

const ACROSS = { left: 'Left', center: 'Center', right: 'Right' } as const;
const DOWN = { ctr: 'Center', b: 'Bottom' } as const;

function noteBoxXml(note: Note, id: number, order: number, grid: DrawingGrid): string {
  const { row, column, box, isShown } = note;
  const { widthPt, heightPt } = box ?? USUAL_BOX;
  const { textAlign, textAnchor } = box ?? {};
  const fill = `#${(box?.fillHex ?? 'FFFFE1').toLowerCase()}`;
  const line = `#${(box?.lineHex ?? '000000').toLowerCase()}`;
  const style = [
    'position:absolute',
    ...(box ? [`margin-left:${box.xPt}pt`, `margin-top:${box.yPt}pt`] : []),
    `width:${widthPt}pt`,
    `height:${heightPt}pt`,
    `z-index:${order}`,
    ...(isShown ? [] : ['visibility:hidden']),
  ].join(';');
  return (
    `<v:shape id="_x0000_s${id}" type="#${BOX_TYPE}" style="${style}"` +
    ` fillcolor="${fill}" strokecolor="${line}" o:insetmode="auto"><v:fill color2="${fill}"/>` +
    (box?.shadow === false ? '' : '<v:shadow on="t" color="black" obscured="t"/>') +
    '<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto">' +
    `${textAlign ? `<div style="text-align:${textAlign}"></div>` : ''}</v:textbox>` +
    '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>' +
    `<x:Anchor>${anchorOf(note, grid).join(', ')}</x:Anchor><x:AutoFill>False</x:AutoFill>` +
    (textAlign ? `<x:TextHAlign>${ACROSS[textAlign]}</x:TextHAlign>` : '') +
    (textAnchor ? `<x:TextVAlign>${DOWN[textAnchor]}</x:TextVAlign>` : '') +
    `<x:Row>${row}</x:Row><x:Column>${column}</x:Column>` +
    `${isShown ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`
  );
}

// XFD1048576, counted from 0.
const LAST_COLUMN = 16383;
const LAST_ROW = 1048575;
const PX_PER_PT = 4 / 3;
const USUAL_BOX = { widthPt: 108, heightPt: 59.25 };

/**
 * `x:Anchor` — the column, the pixels into it, the row and the pixels into that,
 * of a box's upper left corner and of its lower right one. A note no box is known
 * of has the one Excel gives a new note: beside its cell, two columns wide and
 * four rows high.
 */
function anchorOf({ row, column, box }: Note, grid: DrawingGrid): ReadonlyArray<number> {
  const cells = box && cellsUnder(box, grid.colWidthPt, grid.rowHeightPt);
  if (cells?.to) {
    const px = (pt: number): number => Math.round(pt * PX_PER_PT);
    return [cells.from, cells.to].flatMap((p) => [p.col, px(p.colOffPt), p.row, px(p.rowOffPt)]);
  }
  const left = Math.min(column + 1, LAST_COLUMN - 2);
  const top = Math.min(Math.max(row - 1, 0), LAST_ROW - 4);
  return [left, 15, top, 10, left + 2, 15, top + 4, 4];
}
