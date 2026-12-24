export {
  EMPTY_STYLE_SHEET,
  asksForKerning,
  asksForLigatures,
  mergeRunPartial,
  resolveBodyStyles,
  resolveHeadersFootersStyles,
  resolveLineNumberRun,
  resolveMarkProperties,
  defaultParagraphStyleId,
  lengthOfLines,
  resolveParagraphProperties,
  resolveRunProperties,
  runBackgroundHex,
} from '@/core/style-cascade/resolver';
export type {
  ResolvedRunProperties,
  ResolvedParagraphProperties,
} from '@/core/style-cascade/types';
export { DEFAULT_RESOLVED_RUN, DEFAULT_RESOLVED_PARAGRAPH } from '@/core/style-cascade/types';
export { resolveTableStyles } from '@/core/style-cascade/table';
export {
  isDarkBehindAutoText,
  resolveAutoTextColors,
  resolveAutoTextColorsOfEach,
} from '@/core/style-cascade/auto-text-color';
export {
  documentWithoutHiddenText,
  hiddenTextRules,
  withoutHiddenText,
  withoutHiddenTextInComments,
  withoutHiddenTextOfEach,
} from '@/core/style-cascade/hidden-text';
export type { HiddenTextParts, HiddenTextRules, ShownBody } from '@/core/style-cascade/hidden-text';
export {
  WORD_DEFAULT_FONT,
  WORD_DEFAULT_FONT_SIZE_PT,
  withWordDefaultFont,
  withWordDefaultFontInComments,
  withWordDefaultFontOfEach,
  withWordDefaultFontOfRun,
  withSymbolCodesRead,
  withSymbolCodesReadInComments,
  withSymbolCodesReadOfEach,
} from '@/core/style-cascade/word-default-font';
export type {
  WordFontSubstitute,
  WordTemplateDefaults,
} from '@/core/style-cascade/word-default-font';
export { isWordNoteMark } from '@/core/style-cascade/word-rtl-numbers';
