export type {
  HyperlinkResolver,
  ImageResolver,
  ParseContext,
  ResolvedDiagram,
} from '@/word/document-parser';
export type { BlockCounter, CommentExtension } from '@/word/document-parser';
export { extractParagraphs } from '@/word/text-extractor';
export {
  parseDocument,
  parseBackgroundColor,
  parseBackgroundFill,
  parseBodyElements,
  parseSection,
  parseSections,
  parseHeaderFooter,
  parseNotes,
  parseNoteSeparators,
  parseComments,
  parseCommentThreads,
  parseCommentsExtended,
  parsePeople,
  applyAuthorIds,
  bodyIndexForBlock,
  newBlockCounter,
  EMPTY_SECTION,
} from '@/word/document-parser';
export { parseRunProperties } from '@/word/run-properties';
export { HTML_AUTO_SPACING_PT, parseParagraphProperties } from '@/word/paragraph-properties';
export { parseStyles, stylesWithoutPart } from '@/word/styles-parser';
export { parseTable } from '@/word/table-parser';
export { loadEmbeddedFonts, deobfuscateEmbeddedFont, parseFontTable } from '@/word/font-table';
export { parseNumbering, EMPTY_NUMBERING } from '@/word/numbering-parser';
export { parseSettings, EMPTY_SETTINGS } from '@/word/settings-parser';
export type { DocumentSettings, ThemeFontLanguages } from '@/word/settings-parser';
