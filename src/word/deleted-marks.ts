// §17.13.5.15 `w:del` and §17.13.5.21 `w:moveFrom` in the properties of a
// paragraph's mark (`w:pPr/w:rPr`): a tracked change deleted the mark, and the
// paragraph runs on into the next one. The reader takes a document as its
// changes leave it, so the two are joined before anything reads them: a list
// counts one item, a section broken by a deleted mark is no section.
//
// What becomes of them is measured (Word for Mac, probes delm14, delm15, delq15
// and dels15, 23.12: the copies with every change accepted, and the untouched
// files printed as "final"). The joined paragraph's properties are the LAST
// one's, whose mark is left: its style, its list, its frame, though it be empty.
// Neither a content control nor a table deleted whole keeps the two apart.

import type { PoNode } from '@/core/po-helpers';
import { poChildren, poChildrenWith, poFirstChild, poIs, poTag } from '@/core/po-helpers';

/** Whether a tracked change deleted, or moved away, the paragraph's mark. */
export function hasDeletedMark(p: PoNode): boolean {
  const rPr = poFirstChild(poFirstChild(p, 'w:pPr'), 'w:rPr');
  return (
    rPr !== undefined && poChildren(rPr).some((c) => poIs(c, 'w:del') || poIs(c, 'w:moveFrom'))
  );
}

/** The children with one tag, those that a content control wraps among them (§17.5.2). */
export function childrenThroughSdt(node: PoNode | undefined, tag: string): Array<PoNode> {
  return poChildren(node).flatMap((c) => {
    if (poIs(c, tag)) return [c];
    return poIs(c, 'w:sdt') ? poChildrenWith(poFirstChild(c, 'w:sdtContent'), tag) : [];
  });
}

/**
 * §17.13.5.12 — whether a row was deleted, under the reader's accept-all
 * reading of tracked changes (the same one that drops `w:del` runs).
 *
 * Two spellings. `w:trPr/w:del` says it outright. The other is how a producer
 * writes a row whose CONTENT was taken away: every paragraph mark in it carries
 * `w:del` or `w:moveFrom`, which deletes the mark, and a row whose every mark
 * is gone is a row that is gone. TC-table-DnD-move.docx moves a table that way,
 * and accepting only the runs left a ghost of empty bordered rows behind where
 * Word and LibreOffice leave nothing.
 *
 * @param tr The `w:tr` element.
 * @returns Whether to drop the row.
 */
export function isDeletedRow(tr: PoNode): boolean {
  const trPr = poFirstChild(tr, 'w:trPr');
  if (trPr && (poFirstChild(trPr, 'w:del') ?? poFirstChild(trPr, 'w:moveFrom'))) return true;
  const cells = childrenThroughSdt(tr, 'w:tc');
  if (cells.length === 0) return false;
  let marks = 0;
  for (const tc of cells) {
    for (const p of poChildrenWith(tc, 'w:p')) {
      if (!hasDeletedMark(p)) return false;
      marks++;
    }
    // A cell holding a nested table (or nothing at all) has no mark to delete,
    // so the row cannot be read as gone from its marks.
    if (poChildrenWith(tc, 'w:tbl').length > 0) return false;
  }
  return marks > 0;
}

// Whether a table is gone with its every row.
function isDeletedTable(node: PoNode): boolean {
  if (!poIs(node, 'w:tbl')) return false;
  const rows = childrenThroughSdt(node, 'w:tr');
  return rows.length > 0 && rows.every(isDeletedRow);
}

// What stands between two paragraphs and keeps a deleted mark from joining
// them. Anything else there (the ends of bookmarks, comments and moves) has no
// place of its own and goes along.
const BLOCKS = new Set(['w:tbl', 'w:br', 'w:sectPr', 'w:customXml', 'w:altChunk', 'w:subDoc']);

// What of a paragraph is not in the final text, or only marks a place in it.
const NOTHING = new Set([
  'w:pPr',
  'w:rPr',
  'w:del',
  'w:moveFrom',
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:moveFromRangeStart',
  'w:moveFromRangeEnd',
  'w:moveToRangeStart',
  'w:moveToRangeEnd',
  'w:permStart',
  'w:permEnd',
  'w:proofErr',
  'w:lastRenderedPageBreak',
  'w:sdtPr',
  'w:sdtEndPr',
]);

// What holds runs, and is something only by what it holds.
const HOLDERS = new Set([
  'w:r',
  'w:ins',
  'w:moveTo',
  'w:hyperlink',
  'w:smartTag',
  'w:sdt',
  'w:sdtContent',
  'w:dir',
  'w:bdo',
]);

/** Whether anything a node holds is left in the final text. */
function holdsText(node: PoNode): boolean {
  return poChildren(node).some((c) => {
    const tag = poTag(c);
    if (tag === undefined || NOTHING.has(tag)) return false;
    return HOLDERS.has(tag) ? holdsText(c) : true;
  });
}

// The blocks of a story with those its content controls hold in their places: a
// block-level control is chrome (§17.5.2), and its text the story's own.
function throughControls(children: ReadonlyArray<PoNode>): ReadonlyArray<PoNode> {
  if (!children.some((c) => poIs(c, 'w:sdt'))) return children;
  return children.flatMap((c) =>
    poIs(c, 'w:sdt') ? throughControls(poChildren(poFirstChild(c, 'w:sdtContent'))) : [c],
  );
}

const isReference = (node: PoNode): boolean =>
  poIs(node, 'w:headerReference') || poIs(node, 'w:footerReference');

/** A node's children put in place of its own, its name and attributes kept. */
function withChildren(node: PoNode, children: ReadonlyArray<PoNode>): PoNode {
  return { ...node, [poTag(node) ?? '']: children };
}

/**
 * The blocks of a body, a cell, a note or any other story as its tracked
 * changes leave them: a paragraph whose mark was deleted is run into the next,
 * and a table whose every row was deleted is left out.
 *
 * A mark with no paragraph after it, before a table or at the story's end, has
 * nothing to join. What text is left before it stays a paragraph, and one with
 * none is gone, as Word prints both; but a story, and a table's end, keep the
 * one paragraph they need, and a document always its last.
 *
 * A section's break on a deleted mark is gone with it, and the text is of the
 * next section, on its page. That one's headers and footers hold, where it names
 * any; where it names none, it has the ones of the section that is gone.
 *
 * @param children The story's child nodes, in order.
 * @returns The same nodes where nothing of this is to be done.
 */
export function joinedAtDeletedMarks(children: ReadonlyArray<PoNode>): ReadonlyArray<PoNode> {
  const nodes = throughControls(children);
  const changes = (c: PoNode): boolean => (poIs(c, 'w:p') ? hasDeletedMark(c) : isDeletedTable(c));
  if (!nodes.some(changes)) return children;
  const out: Array<PoNode> = [];
  // The paragraphs being joined: what they hold so far, and the last of them.
  let held: Array<PoNode> = [];
  let last: PoNode | undefined;
  let before: string | undefined;
  // The headers and footers of the sections whose breaks are gone.
  let references: ReadonlyArray<PoNode> = [];
  const section = (sectPr: PoNode): PoNode => {
    const own = poChildren(sectPr);
    const given = own.some(isReference) ? [] : references;
    references = [];
    return given.length > 0 ? withChildren(sectPr, [...given, ...own]) : sectPr;
  };
  // A paragraph with its own properties and other content.
  const paragraph = (p: PoNode, content: ReadonlyArray<PoNode>): PoNode => {
    const pPr = poFirstChild(p, 'w:pPr');
    if (!pPr) return withChildren(p, content);
    const properties = poChildren(pPr).flatMap((c) => {
      if (!poIs(c, 'w:sectPr')) return [c];
      return hasDeletedMark(p) ? [] : [section(c)];
    });
    return withChildren(p, [withChildren(pPr, properties), ...content]);
  };
  const settle = (next: string | undefined): void => {
    if (!last) return;
    const joined = paragraph(last, held);
    const needed = next === 'w:sectPr' || (next === undefined && before !== 'w:p');
    if (needed || holdsText(joined)) {
      out.push(joined);
      before = 'w:p';
    } else {
      // A bookmark of a paragraph that is gone is the next one's.
      out.push(...held.filter((c) => poIs(c, 'w:bookmarkStart')));
    }
    held = [];
    last = undefined;
  };
  for (const node of nodes) {
    const tag = poTag(node);
    if (tag === 'w:p') {
      held.push(...poChildren(node).filter((c) => !poIs(c, 'w:pPr')));
      if (hasDeletedMark(node)) {
        const sectPr = poFirstChild(poFirstChild(node, 'w:pPr'), 'w:sectPr');
        const named = poChildren(sectPr).filter(isReference);
        if (named.length > 0) references = named;
        last = node;
      } else {
        out.push(paragraph(node, held));
        before = 'w:p';
        held = [];
        last = undefined;
      }
    } else if (isDeletedTable(node)) continue;
    else if (tag !== undefined && BLOCKS.has(tag)) {
      settle(tag);
      out.push(tag === 'w:sectPr' ? section(node) : node);
      before = tag;
    } else if (last) held.push(node);
    else out.push(node);
  }
  settle(undefined);
  return out;
}
