// The readers every conversion starts from, and the step from a reader's own
// tree to the one that is laid out. Shared by Ream and the converter facade.

import type { DocumentReader } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { SheetDoc } from '@/core/ir/sheet';
import type { ProjectSheetOptions } from '@/excel/sheet-to-flow';
import { xlsReader } from '@/excel/xls/xls-reader';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { xlsxReader } from '@/excel/xlsx-reader';
import { pdfReader } from '@/pdf-reader/reader';
import { pptReader } from '@/pptx/ppt/ppt-reader';
import { pptxReader } from '@/pptx/pptx-reader';
import { docReader } from '@/word/doc/doc-reader';
import { docxReader } from '@/word/docx-reader';

/**
 * One of the source IR trees a reader yields. The render path is {@link FlowDoc},
 * so a {@link SheetDoc} is projected to a FlowDoc at the boundary (E-SHEET SB1);
 * the discriminant `kind` selects the projection and a FlowDoc passes through.
 */
export type SourceDoc = FlowDoc | SheetDoc;

/**
 * Normalize a {@link SourceDoc} to a {@link FlowDoc}: a {@link SheetDoc} is run
 * through the print-model projection; a FlowDoc passes through unchanged.
 *
 * @param doc     The reader's native tree.
 * @param options Projection options (e.g. the `now` reference date).
 * @returns The flow tree the render path consumes.
 */
export function toFlowDoc(doc: SourceDoc, options: ProjectSheetOptions = {}): FlowDoc {
  return doc.kind === 'sheet' ? projectSheetDoc(doc, options) : doc;
}

/** The built-in readers, in sniffing order: docx, doc, xlsx, xls, pptx, ppt, pdf. */
export const DEFAULT_READERS: ReadonlyArray<DocumentReader<SourceDoc>> = [
  docxReader,
  docReader,
  xlsxReader,
  xlsReader,
  pptxReader,
  pptReader,
  pdfReader,
];
