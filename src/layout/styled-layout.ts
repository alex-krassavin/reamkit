// The layout engine (ir-design §7, moved to src/layout/ at stage 6.4):
// FlowDoc body → PageDoc (positioned PageItems per page) + the PDF companion.
//
// Pipeline:
//   1. Pre-scan body recursively → collect every (variant, gid) actually used,
//      and probe/decode every referenced image (the resource collections).
//   2. For each body block, lay out:
//        paragraph → list of styled lines (Knuth-Plass + hyphenation + BiDi)
//        table     → column widths + per-cell laid-out content + row heights
//   3. Paginate: stack laid-out blocks; advance cursorY; break to new page
//      when a block (or table row) does not fit. Emit PageItems in the
//      frozen top-left page frame (see layout/page-doc).
//
// Dependency direction: layout → core only — with three deliberate,
// type-shaped exceptions into pdf/ that the options/companion carry:
// StructTreeBuilder (the tagged logical structure the PDF emitter consumes),
// and the AttachedFile/SignaturePlaceholder option types. Moving those value
// objects out of pdf/ is mechanical follow-up work, not part of the freeze.

import type {
  BodyElement,
  Border,
  BorderStyle,
  CellBorders,
  CellDataBar,
  CellIcon,
  CellNoteFlag,
  CellSparkline,
  Chart,
  ChartBlock,
  Comment,
  DocumentInfo,
  FloatAnchor,
  FrameProperties,
  HeaderFooterReference,
  HeaderFooterType,
  ImageBlock,
  ImageCrop,
  MathNode,
  NoteSeparatorKind,
  Numbering,
  NumberingFormat,
  Paragraph,
  ParagraphProperties,
  PictureOutline,
  RelativeSize,
  Run,
  RunProperties,
  ScriptType,
  Section,
  SectionColumns,
  SectionProperties,
  ShapeBlock,
  ShapeDash,
  ShapeFill,
  ShapeShadow,
  ShapeTextBody,
  StyleSheet,
  TabStop,
  Table,
  TableCell,
  TableOverlay,
  TableProperties,
  TableRow,
} from '@/core/document-model';
import type { BidiMarkGlyphs, FontRegistry, FontVariant, ParsedTtf } from '@/core/font';
import type { FamilyKey, SubstituteKey } from '@/core/fonts';
import type { FontSlot, SlotHint } from '@/core/fonts/scripts';
import type { WordFontEntry } from '@/core/fonts/word-substitute';
import type { Hyphenator } from '@/core/hyphenation';
import type { PreparedImage } from '@/core/images';
import type { Item, LineMeasure } from '@/core/line-breaker';
import type { Loss, Pt, ResourceId } from '@/core/ir';
import type {
  ResolvedParagraphProperties,
  ResolvedRunProperties,
  WordFontSubstitute,
  WordTemplateDefaults,
} from '@/core/style-cascade';
import type { ShapeGradient, StrokeStyle, VectorPath } from '@/core/vector';
import type {
  ChartFont,
  ChartLabel,
  ChartPolygon,
  ChartPolyline,
  ChartRect,
  ChartWedge,
} from '@/core/drawingml/chart-geometry';
import type { MathDrawItem, MathVariant, MeasureMath } from '@/layout/math-layout';
import type {
  BidiStretch,
  BorderItem,
  FontResource,
  ImageResource,
  ImageToken,
  LaidOutDocument,
  LaidOutPage,
  Line,
  MetafileDrawing,
  OutlineSeed,
  PageItem,
  PageWindow,
  ResolvedMathItem,
  SyntheticFace,
  TextToken,
  Token,
} from '@/layout/page-doc';
// Deliberate layout→pdf residue (see the header note).
import type { AttachedFile } from '@/pdf/embedded-file';
import type { SignaturePlaceholder } from '@/pdf/signature';
import type { PdfEncryptOptions } from '@/pdf/encryption';
import type { StructNode, StructType } from '@/pdf/struct-tree';

import type { MetaPicture } from '@/core/metafile/picture';
import type { Sheet } from '@/layout/turned-section';
import type { FloatFrame } from '@/layout/float-position';
import type { CellContentWidths } from '@/layout/word-table-columns';
import type { NoteFormats, NoteLabels, NoteNumberings } from '@/core/numbering';
import type { PageFieldPlace } from '@/core/numbering/page-fields';
import type { CellSet } from '@/core/fonts/word-cell-widths';
import type { RuleBand, RuleStrokes } from '@/layout/stroked-rules';
import type { BidiSegment } from '@/core/bidi';
import { nearestDot, strokedRuleItem, wholeDots } from '@/layout/stroked-rules';
import { pageItemBounds } from '@/layout/page-doc';
import { GLUE_SHRINK_RATIO, computeJustifyExtra, paragraphRuleDash } from '@/layout/line-paint';
import { ResourceStore, halfPtToPt, pt } from '@/core/ir';
import { headingLevelOf, outlineLevelOf, outlineTitleOf } from '@/core/outline';
import { hasCombiningMark, isCombiningMark } from '@/core/font/mark-shaper';
import {
  drawnParts,
  drawsAsOne,
  emojiUnits,
  hasEmojiSequence,
  isTextPresentation,
  shapeEmoji,
} from '@/core/font/emoji-sequences';
import {
  createFontMeasure,
  hasSubstitutable,
  shapeGlyphs,
  sharedGlyphCodes,
  substituteLetters,
} from '@/core/font';
import { hasIndic, syllableStarts } from '@/core/font/indic-shaper';
import {
  arabicJoiningType,
  assignArabicForms,
  hasJoiningLetter,
  presentationForm,
} from '@/core/font/arabic-joining';
import {
  companionOf,
  companionScale,
  resolveFamilyStyle,
  scriptFaceWidthScale,
  scriptWidthScale,
} from '@/core/fonts';
import { inWindowsCodePage } from '@/core/fonts/windows-code-pages';
import {
  SYMBOL_BOX_EM,
  isIsolateMark,
  wordBoxFaces,
  wordDrawsIsolate,
  wordDrawsPictures,
  wordEastAsianName,
  wordFontSubstitute,
  wordHasFont,
  wordMissingGlyphEm,
  wordPicturesWithoutFace,
  wordSymbolBox,
  wordTextMissingGlyphEm,
} from '@/core/fonts/word-substitute';
import {
  WORD_BOLD_UNWIDENED,
  WORD_EMOJI_FACE,
  WORD_LINE_BLANKS,
  isWordEmojiArrow,
  isWordSupplementaryEmoji,
  wordBlankLineFace,
  wordBlankWidth,
  wordBoldUnwidened,
  wordBoldWidening,
  wordEastAsianDrawingFace,
  wordEastAsianFace,
  wordEmojiStretches,
  wordFaceHasArrow,
  wordHangulWidth,
  wordHasNoBold,
  wordHintFace,
  wordLatinFrom,
  wordNoLatinScript,
  wordOwnArrowEm,
  wordOwnBoldWidening,
  wordSymbolFallback,
} from '@/core/fonts/word-bold';
import { wordFaceCutLine, wordFaceLine } from '@/core/fonts/word-face-lines';
import { wordFaceLacksSymbol, wordZapfDingbatsFace } from '@/core/fonts/word-symbol-fallback';
import {
  wordCellChars,
  wordCellEm,
  wordCellPage,
  wordCellStart,
} from '@/core/fonts/word-cell-widths';
import {
  chartRunProperties,
  fontSlotOf,
  hanFaceOfLang,
  hanFaceOfName,
  scriptForCodepoint,
} from '@/core/fonts/scripts';
import { prepareImage } from '@/core/images';
import { isEmf, readEmf } from '@/core/metafile/emf';
import { isWmf, readWmf } from '@/core/metafile/wmf';
import { isSymbolFace } from '@/core/metafile/symbol-fonts';
import {
  analyzeString,
  hasBidiCharacters,
  segmentLevels,
  wordMarkTail,
  wordSegmentStretches,
} from '@/core/bidi';
import {
  FORCED_BREAK,
  breakLines,
  cjkBreakBetween,
  greedyBreakLines,
  splitCjkSegment,
} from '@/core/line-breaker';
import {
  hasPageField,
  mapRuns,
  pageFieldNumerals,
  pageFieldText,
} from '@/core/numbering/page-fields';
import {
  NoteCount,
  WORD_NOTE_FORMATS,
  applyNumbering,
  applyNumberingToHeadersFooters,
  formatCounter,
  noteFormatsOf,
  noteNumberingsOf,
  substituteNoteNumber,
  wordBandOrder,
} from '@/core/numbering';
import {
  DEFAULT_RESOLVED_PARAGRAPH,
  DEFAULT_RESOLVED_RUN,
  documentWithoutHiddenText,
  hiddenTextRules,
  isWordNoteMark,
  resolveAutoTextColors,
  resolveAutoTextColorsOfEach,
  resolveMarkProperties,
  resolveParagraphProperties,
  resolveRunProperties,
  withSymbolCodesRead,
  withSymbolCodesReadInComments,
  withSymbolCodesReadOfEach,
  withWordDefaultFont,
  withWordDefaultFontInComments,
  withWordDefaultFontOfEach,
  withWordDefaultFontOfRun,
} from '@/core/style-cascade';
import { PathBuilder, flipTransform } from '@/core/vector';
import { buildSparkline } from '@/core/drawingml/sparkline-geometry';
import { arcPoint, arcToBeziers } from '@/core/arc-to-bezier';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import { layoutMath, mathGlyphSegments, variantStyle } from '@/layout/math-layout';
import { presetTextRect, rectPath } from '@/core/drawingml/preset-geometry';
import {
  DEFAULT_INSET_LR_PT,
  DEFAULT_INSET_TB_PT,
  buildShapePaths,
  buildShapeTransform,
  buildStroke,
  gradientToSolid,
  lineEndPaths,
  quarterTurns,
} from '@/core/drawingml/shape-render';
import { StructTreeBuilder } from '@/pdf/struct-tree';
import { floatIntoFrame, turnOntoSheet } from '@/layout/turned-section';
import { BAND_PAGE_INSET_PT, floatTopYUpIn, floatXIn } from '@/layout/float-position';
import { undrawnLoss } from '@/layout/undrawn';
import { wordColumnWidths } from '@/layout/word-table-columns';

/**
 * PDF/A conformance string: part 1 (ISO 19005-1, PDF 1.4) / 2 (ISO 19005-2) / 3
 * (ISO 19005-3, both PDF 1.7); conformance level a (tagged) / b (visual) /
 * u (Unicode — only 2/3).
 */
export type PdfALevel =
  | 'PDF/A-1b'
  | 'PDF/A-1a'
  | 'PDF/A-2b'
  | 'PDF/A-2u'
  | 'PDF/A-2a'
  | 'PDF/A-3b'
  | 'PDF/A-3u'
  | 'PDF/A-3a';

/** A {@link PdfALevel} decomposed into the part, level, and the apparatus they imply. */
export interface PdfAProfile {
  readonly part: 1 | 2 | 3;
  readonly level: 'a' | 'b' | 'u';
  /** Whether the level mandates a tagged PDF (level `a`). */
  readonly tagged: boolean; // level a
  /** PDF version the part pins: part 1 → 1.4, else 1.7. */
  readonly version: '1.4' | '1.7'; // part 1 → 1.4, else 1.7
}

// Decompose a "PDF/A-<part><level>" string. The 7th/8th chars are the part and
// level (e.g. "PDF/A-2u" → part 2, level u).
function parsePdfAProfile(pdfA: PdfALevel): PdfAProfile {
  const part = Number(pdfA.charAt(6)) as 1 | 2 | 3;
  const level = pdfA.charAt(7) as 'a' | 'b' | 'u';
  return { part, level, tagged: level === 'a', version: part === 1 ? '1.4' : '1.7' };
}

/**
 * E-PARITY: renderer-compatibility profile — how lines are measured, broken
 * and stacked.
 *   `'ream'` (default) — kerned measuring, Knuth-Plass breaking, and the line
 *     height the document asks for (see {@link TypesetBy}).
 *   `'word'` — kern-free measuring, first-fit breaking, and lines as Word sets
 *     them whatever the document.
 *   `'libreoffice'` — first-fit breaking, lines from the face in hand: hhea, or
 *     the OS/2 typo line when USE_TYPO_METRICS is set.
 *
 * Opt-in: a profile emulates that renderer for closer visual parity.
 */
export type LayoutProfile = 'ream' | 'word' | 'libreoffice';

/**
 * The application whose rules a document is set by: `'word'` stands its
 * lines as tall as the faces on them make them (§17.3.1.33, see
 * `fontLeadingPt`) rather than Ream's flat 1.2× of the size, and gives every
 * horizontal table border the room it is wide (§17.4.38, see
 * `withBorderBands`) rather than none. A Word document's reader asks for it
 * (see `FlowDoc.typesetBy`). `'powerpoint'` cuts a table cell's word wider
 * than its line, as a deck's reader asks (see `POWERPOINT_BREAKING`).
 * `'excel'` sets the text of a sheet's shapes on each face's own line, as
 * Excel does, and leaves its cells on the flat line (see
 * `EXCEL_LINE_METRICS`).
 */
export type TypesetBy = 'word' | 'powerpoint' | 'excel';

/**
 * The line model a layout runs with: the profile's own, else the document's.
 * `'excel'` is a sheet's shape text: each face's line as Excel for Mac sets a
 * text box's (see {@link EXCEL_LINE_METRICS}); the sheet's cells keep the
 * flat line.
 */
type Leading = 'flat' | 'word' | 'libreoffice' | 'excel';

function leadingOf(options: StyledRenderOptions): Leading {
  const profile = options.layoutProfile ?? 'ream';
  if (profile !== 'ream') return profile;
  if (options.excelShapeText === true) return 'excel';
  return options.typesetBy === 'word' ? 'word' : 'flat';
}

/**
 * The line Excel for Mac sets a text box's paragraphs on, where it is not
 * Word's ({@link WORD_LINE_METRICS}): the ascent, the gap above it and the
 * descent of each face's `hhea` line, in 2048ths of the size. Excel draws with
 * the faces it ships, whose Times New Roman states no line gap, so its line
 * stands 1.107 of the size where Word's stands 1.15. Measured on our probes
 * x8o — six paragraphs a box in Calibri, Arial, Times New Roman, Cambria,
 * Candara, Verdana, Georgia and Courier New at 11 and 20 pt, each face on its
 * hhea line within Excel's 0.96 pt rounding — and x8p, thirty paragraphs at
 * 11 pt: Calibri 1.2226 of the size apart, Arial 1.1503, Times 1.1067. A face
 * in neither table stands on the line of the face that draws it.
 */
const EXCEL_LINE_METRICS: ReadonlyMap<string, readonly [number, number, number]> = (() => {
  const times = [1825, 0, 443] as const;
  return new Map<string, readonly [number, number, number]>([
    ['times new roman', times],
    ['times', times],
    ['liberation serif', times],
    ['tinos', times],
  ]);
})();

/** What a paragraph's lines are reckoned from. */
interface LineLeading {
  readonly model: Leading;
  /**
   * §17.3.1.33 — the single line of the paragraph mark's font: what a spacing
   * of more lines adds, per line, to a line that holds no text. 0 under the
   * flat model, which never asks.
   */
  readonly markLinePt: number;
  /**
   * Whether a face is a family's OWN — the document's embedded font, or the
   * installed one a provider answered for it — rather than a stand-in: what
   * Word draws with too, and so what its line is read from where the family's
   * line is not known.
   */
  readonly ownFace?: (family: string, parsed: ParsedTtf) => boolean;
  /**
   * Whether a face is the one the layout draws a family's cut with, its own or
   * its stand-in, rather than one it fell back to for characters that face
   * lacks. Word's line of a face (`wordFaceLine`) is that face's: a character
   * drawn elsewhere (a Palatino run's U+1F799 bullet) keeps the line of the
   * face that draws it.
   */
  readonly drawsFamily?: (
    family: string,
    parsed: ParsedTtf,
    bold: boolean,
    italic: boolean,
  ) => boolean;
  /**
   * Whether a face is the one that stands in for Cambria Math, in which Word
   * draws the mathematical characters a run's own face lacks (see
   * {@link WORD_MATH_FACE}).
   */
  readonly mathFace?: (parsed: ParsedTtf) => boolean;
  /**
   * Whether the blanks of {@link WORD_LINE_BLANKS} stand on the line, as Word
   * stands them: in a document Word typesets. PowerPoint's are not measured.
   */
  readonly blanksStand?: boolean;
  /**
   * `false` where a list marker does not stand on its line, as PowerPoint
   * stands none: a bullet at 300 % of 18 pt text leaves every line of probe
   * i8m 23.76 pt tall, as tall as with no bullet, where Ream stood them 66.
   * A line of nothing but its marker is still measured by it.
   */
  readonly markerStands?: false;
}

const FLAT_LEADING: LineLeading = { model: 'flat', markLinePt: 0 };

/** A deck's flat line: its text sets the height, its bullets do not. */
const POWERPOINT_LEADING: LineLeading = { model: 'flat', markLinePt: 0, markerStands: false };

/**
 * The rules Word breaks a paragraph's lines by where Ream's own differ — kept
 * to a Word document (docx or .doc) set under the 'word' profile: a sheet's or
 * a slide's text there keeps the profile's first-fit and nothing more.
 */
interface WordBreaking {
  /**
   * A word with no break in it that is wider than the line is cut after as
   * many characters as fit, one at the least — not only once it overruns by a
   * tenth and six characters fit (see `splitToWidth`).
   */
  readonly cutAnyWord: boolean;
  /**
   * [MS-DOCX] `compatibilityMode` 15 — a justified line takes one more word
   * when squeezing its spaces by up to {@link WORD_SPACE_SHRINK} makes it fit.
   */
  readonly shrinkJustified: boolean;
  /**
   * §17.3.3.29 — a soft hyphen in a word that runs against its paragraph (a
   * `w:rtl` run in a left-to-right one, a run without it in a `w:bidi` one,
   * Latin letters in a `w:rtl` run) gives the line no room for its hyphen: the
   * line breaks at the last one whose part fits, and the hyphen is drawn where
   * the line still has room for it, at a Latin run without `w:rtl` in a
   * `w:bidi` paragraph never (see `wordSoftHyphenBreak`).
   */
  readonly softHyphenByDirection: boolean;
}

const NO_WORD_BREAKING: WordBreaking = {
  cutAnyWord: false,
  shrinkJustified: false,
  softHyphenByDirection: false,
};

/**
 * A deck's table cells, as PowerPoint breaks their text: a word wider than its
 * line is cut after the last character that fits, flat or turned, however
 * little it overruns — a 130.4 pt word on a 130 pt line leaves its "s" alone
 * on the next — and a word that follows another moves to a line of its own
 * first (probes i8r, i8s). Ream's own rule let a word stand up to a tenth past
 * the line before cutting it.
 *
 * PowerPoint cuts a shape's words the same way (i8s), but a shape keeps Ream's
 * rule for now, as a Word text box does (see `wordBreakingOf`): a diagram's
 * text is not shrunk as PowerPoint shrinks it, and cut instead it came apart a
 * letter a line — customGeo.pptx's "Topi / c" and "Languag / e".
 */
const POWERPOINT_BREAKING: WordBreaking = { ...NO_WORD_BREAKING, cutAnyWord: true };

/**
 * How far Word 2013 and later squeeze a justified line's spaces to keep one
 * more word on it: a quarter of each space's width. Measured by AppleScript in
 * Word for Mac (.git/wip-pt1751/word): a `jc="both"` line ten Times New Roman
 * spaces of 3pt too long keeps its last word up to 7.50pt over and drops it at
 * 7.55; five spaces 3.75 and 3.80; at 24pt 7.50 and 7.55; ten Arial spaces of
 * 3.33pt 8.30 and 8.35. `distribute` the same, and the paragraph's last line
 * too; a left-aligned line, and every line under `compatibilityMode` 14, give
 * up nothing. Within the quarter a narrow word stays only where squeezing for
 * it beats breaking before it (see `squeezeBeatsStretch`).
 */
export const WORD_SPACE_SHRINK = 0.25;

/**
 * The Word breaking rules a paragraph is laid out by (see {@link WordBreaking}).
 *
 * A shape's text keeps Ream's floor under a cut word. Word cuts there as well
 * (a 30pt text box sets "Communityyy" as «Comm / unityy / y»), but the box we
 * set it in is not always the line Word sets it on: a VML frame's
 * `layout-flow` is not read, so "Vertical Text" stands across a 57pt frame
 * Word sets it along; a locked canvas is drawn smaller without its text; a
 * diagram's boxes laid out from its layout part are not shrunk to fit as
 * Word's are. Cut to those boxes, the words of tbrl-frame-vml.docx,
 * fdo76249.docx and fdo79822.docx came apart a letter or two a line.
 *
 * @param options The layout options.
 * @param inShape Whether the paragraph is a shape's text.
 * @returns The rules.
 */
function wordBreakingOf(options: StyledRenderOptions, inShape: boolean): WordBreaking {
  if (options.typesetBy === 'powerpoint' && (options.layoutProfile ?? 'ream') === 'ream') {
    return inShape ? NO_WORD_BREAKING : POWERPOINT_BREAKING;
  }
  if (options.layoutProfile !== 'word' || options.typesetBy !== 'word') return NO_WORD_BREAKING;
  return {
    cutAnyWord: !inShape,
    shrinkJustified: (options.compatibilityMode ?? 0) >= 15,
    softHyphenByDirection: true,
  };
}

/**
 * The single line Word sets a family at, in 2048ths of the size: the ascent,
 * the gap it adds above it, and the descent. It is the face's `hhea` line (the
 * `OS/2` typo line where the face sets USE_TYPO_METRICS), not the `usWin` cell
 * — Book Antiqua stands 1.206 of its size in Word, its cell is 1.243. Measured
 * in Word for Mac on the families marked `*`; the rest read by the same rule
 * from the faces Office ships. The layout draws most of them with a twin or a
 * fallback whose own line differs (Caladea stands 1.15 of its size, Cambria
 * 1.172), so a run's height comes from here, by the family it names, and the
 * face in hand answers only for a family not listed.
 */
const WORD_LINE_METRICS: ReadonlyMap<string, readonly [number, number, number]> = (() => {
  const arial = [1854, 67, 434] as const;
  const times = [1825, 87, 443] as const;
  const courier = [1705, 0, 615] as const;
  const aptos = [1923, 0, 577] as const;
  const franklin = [1877, 0, 445] as const;
  const century = [2019, 0, 443] as const;
  const lucida = [1980, 0, 432] as const;
  return new Map<string, readonly [number, number, number]>([
    ['calibri', [1950, 0, 550]], // *
    ['calibri light', [1950, 0, 550]], // *
    ['carlito', [1950, 0, 550]],
    ['cambria', [1946, 0, 455]], // *
    ['cambria math', [1946, 0, 455]], // *
    ['apple color emoji', [2048, 0, 640]], // *
    ['menlo', [1901, 0, 483]], // * the system's
    ['apple symbols', [1365, 171, 512]], // * the system's
    ['stix two math', [1561, 512, 487]], // * the system's, its typo line
    ['segoe ui symbol', [2210, 0, 514]], // *
    ['segoe ui historic', [2210, 0, 514]], // *
    ['segoe ui', [2210, 0, 514]], // * Word's own (probe fallline1, 17.12)
    ['arial', arial], // *
    ['helvetica', arial],
    ['liberation sans', arial],
    ['arimo', arial],
    ['arial narrow', [1916, 0, 434]], // *
    ['arial black', [2254, 0, 634]],
    ['times new roman', times], // *
    ['times', times],
    ['liberation serif', times],
    ['tinos', times],
    ['courier new', courier], // *
    ['courier', courier],
    ['liberation mono', courier],
    ['cousine', courier],
    ['aptos', aptos], // *
    ['aptos narrow', aptos],
    ['aptos light', aptos],
    ['aptos semibold', aptos],
    ['aptos extrabold', aptos],
    ['aptos black', aptos],
    ['georgia', [1878, 0, 449]], // *
    ['verdana', [2059, 0, 430]], // *
    ['tahoma', [2049, 0, 423]], // *
    ['trebuchet ms', [1923, 0, 455]], // *
    ['candara', [1484, 452, 564]], // *
    ['consolas', [1521, 350, 527]], // *
    ['constantia', [1538, 452, 510]],
    ['corbel', [1523, 425, 525]],
    ['century gothic', [2060, 0, 451]], // *
    ['century', century],
    ['century schoolbook', century],
    ['garamond', [1765, 0, 539]], // *
    ['book antiqua', [1891, 0, 578]], // *
    ['palatino linotype', [2150, 0, 613]],
    ['bookman old style', [1929, 0, 475]], // *
    ['rockwell', [1937, 0, 468]], // *
    ['franklin gothic book', franklin],
    ['franklin gothic medium', franklin],
    ['franklin gothic demi', franklin],
    ['gill sans mt', [1903, 0, 472]],
    ['tw cen mt', [1753, 0, 477]],
    ['lucida sans unicode', [2246, 0, 901]], // *
    ['lucida sans', lucida],
    ['lucida bright', lucida],
    ['lucida console', [1616, 0, 432]],
    ['comic sans ms', [2257, 0, 597]],
    ['impact', [2066, 0, 432]],
    ['goudy old style', [1832, 140, 486]],
    ['calisto mt', [1894, 0, 470]],
    ['perpetua', [1679, 0, 668]],
    ['symbol', [2059, 0, 450]], // *
    ['wingdings', [1841, 0, 432]],
    ['wingdings 2', [1727, 0, 432]],
    ['wingdings 3', [1900, 0, 432]],
    ['webdings', [1638, 0, 410]],
    // Measured at 9 to 72 pt beside Arial (our probe symline2, 16.12):
    // MT Extra at 0.8 of an em above and 0.5 below, no line of its tables
    // (hhea 1839, 168 and 641; typo 1835, 168 and 410); Marlett at its hhea
    // line, nothing below.
    ['mt extra', [1638, 0, 1024]], // *
    ['marlett', [1920, 0, 0]], // *
  ]);
})();

/**
 * §17.3.2.42 — the super- and subscript a family asks for, in 2048ths of the
 * run's size: the `OS/2` ySuperscriptYSize, ySuperscriptYOffset,
 * ySubscriptYSize and ySubscriptYOffset of the faces Office ships, which Word
 * reads (see {@link wordScript}). A twin standing in for a family answers for
 * it, as in {@link WORD_LINE_METRICS}; a family not listed asks the face in
 * hand.
 */
const WORD_SCRIPT_METRICS: ReadonlyMap<string, readonly [number, number, number, number]> = (() => {
  const arial = [1331, 977, 1331, 283] as const;
  const times = [1331, 928, 1331, 293] as const;
  const courier = [1331, 865, 1331, 285] as const;
  const calibri = [1331, 976, 1331, 286] as const;
  const cambria = [1331, 503, 1331, 156] as const;
  const verdana = [1331, 928, 1331, 293] as const;
  const aptos = [1229, 717, 1229, 154] as const;
  const century = [1331, 527, 1331, 135] as const;
  const franklin = [1331, 502, 1331, 136] as const;
  const lucida = [1065, 790, 1065, 790] as const;
  const dingbats = [1230, 790, 1230, 790] as const;
  return new Map<string, readonly [number, number, number, number]>([
    ['calibri', calibri],
    ['calibri light', calibri],
    ['carlito', calibri],
    ['cambria', cambria],
    ['cambria math', cambria],
    ['caladea', cambria],
    ['arial', arial],
    ['helvetica', arial],
    ['liberation sans', arial],
    ['arimo', arial],
    ['arial narrow', [1331, 523, 1331, 147]],
    ['arial black', [1331, 439, 1331, 130]],
    ['times new roman', times],
    ['times', times],
    ['liberation serif', times],
    ['tinos', times],
    ['courier new', courier],
    ['courier', courier],
    ['liberation mono', courier],
    ['cousine', courier],
    ['aptos', aptos],
    ['aptos narrow', aptos],
    ['aptos light', aptos],
    ['aptos semibold', aptos],
    ['aptos extrabold', aptos],
    ['aptos black', aptos],
    ['georgia', [1331, 542, 1331, 155]],
    ['verdana', verdana],
    ['tahoma', verdana],
    ['trebuchet ms', verdana],
    ['candara', verdana],
    ['comic sans ms', verdana],
    ['symbol', verdana],
    ['consolas', [1331, 977, 1331, 287]],
    ['constantia', calibri],
    ['corbel', calibri],
    ['century gothic', [1331, 530, 1331, 138]],
    ['century', century],
    ['century schoolbook', century],
    ['garamond', [1331, 469, 1331, 189]],
    ['book antiqua', [1331, 496, 1331, 184]],
    ['palatino linotype', [1230, 560, 1230, 0]],
    ['bookman old style', [1331, 488, 1331, 163]],
    ['rockwell', [1360, 840, 1360, 300]],
    ['franklin gothic book', franklin],
    ['franklin gothic medium', franklin],
    ['franklin gothic demi', franklin],
    ['gill sans mt', [1331, 424, 1331, 141]],
    ['tw cen mt', [1331, 495, 1331, 136]],
    ['lucida sans unicode', [1331, 496, 1331, 163]],
    ['lucida sans', lucida],
    ['lucida bright', lucida],
    ['lucida console', [1331, 469, 1331, 163]],
    ['impact', [1081, 800, 1081, 0]],
    ['goudy old style', [1230, 840, 1230, 300]],
    ['calisto mt', [1228, 870, 1228, 290]],
    ['perpetua', [1331, 385, 1331, 186]],
    ['wingdings', dingbats],
    ['wingdings 2', dingbats],
    ['wingdings 3', dingbats],
    ['webdings', dingbats],
  ]);
})();

/**
 * §17.3.1.33 — the single line Word sets an East Asian face at (one whose
 * `OS/2` code pages name a Japanese, Chinese or Korean one), in 2048ths of the
 * size: 1.3 times its `hhea` ascent and descent, the line gap left out, the
 * extra 0.3 set half above the text and half below, each half a whole number
 * of the face's own units. MS Gothic's lines are all 220 + 36 of 256, a line of
 * 1.0 em, and Word stands it 1.296875 em apart (51.875 at 40pt, 14.26 at 11pt):
 * 38 units above, 38 below. Meiryo, 1.5 em by its own lines, stands 1.95; Yu
 * Gothic stands 1.433, not its 1.602 with the gap; and a 40pt picture over
 * 20pt text stands on MS Gothic's descent and 38 units more (measured in Word
 * for Mac at 10.5, 11, 20 and 40pt, in Han and in Latin text, every
 * compatibility mode alike).
 *
 * @param ascender   The face's `hhea` ascender, in its units.
 * @param descender  Its `hhea` descender, as a magnitude.
 * @param unitsPerEm Its units per em.
 * @returns The ascent, gap (none) and descent, in 2048ths of the size.
 */
function eastAsianLine(
  ascender: number,
  descender: number,
  unitsPerEm: number,
): readonly [number, number, number] {
  const half = Math.round((3 * (ascender + descender)) / 20);
  const k = 2048 / unitsPerEm;
  return [(ascender + half) * k, 0, (descender + half) * k];
}

/**
 * {@link eastAsianLine} of the East Asian faces Office ships, by every name
 * their files give (Word finds メイリオ, 游ゴシック Light and ＭＳ 明朝 by those
 * names as surely as by the English ones), and of the system's AppleGothic and
 * Songti (Songti SC and TC 1.82 em, 21.84 pt at 12 pt: Word's steps between
 * their rows of our probe named1 and their neighbours', 16.12). Songti's
 * Chinese names are not Songti to Word: it sets 宋体-简 and 宋体-繁 in SimSun,
 * on SimSun's line (15.6 pt at 12 pt), and 宋體-簡 and 宋體-繁 as a name it
 * does not have, Han in Yu Gothic and Hangul in Malgun Gothic (named1).
 * Measured in Word for Mac on the families marked `*`; the rest read by the
 * same rule from the faces Office ships. The layout draws them with a Noto
 * face whose own line is 1.448 em, so a run's height comes from here, by the
 * family it names.
 */
const WORD_EAST_ASIAN_LINES: ReadonlyMap<string, readonly [number, number, number]> = (() => {
  const ms = eastAsianLine(220, 36, 256);
  const yu = eastAsianLine(1802, 455, 2048);
  const yuUi = eastAsianLine(2210, 514, 2048);
  const meiryo = eastAsianLine(2171, 901, 2048);
  const meiryoUi = eastAsianLine(2171, 430, 2048);
  const yahei = eastAsianLine(2167, 536, 2048);
  const yaheiUi = eastAsianLine(2080, 521, 2048);
  const dengxian = eastAsianLine(1659, 475, 2048);
  const jhenghei = eastAsianLine(2203, 521, 2048);
  const mingliu = eastAsianLine(820, 204, 1024);
  const batang = eastAsianLine(879, 145, 1024);
  const malgun = eastAsianLine(2229, 495, 2048);
  const appleGothic = eastAsianLine(891, 325, 1000);
  const songti = eastAsianLine(1060, 340, 1000);
  const names: ReadonlyArray<readonly [ReadonlyArray<string>, readonly [number, number, number]]> =
    [
      [
        ['MS Gothic', 'ＭＳ ゴシック', 'MS Mincho', 'ＭＳ 明朝', 'MS PGothic', 'ＭＳ Ｐゴシック'],
        ms,
      ], // *
      [['MS PMincho', 'ＭＳ Ｐ明朝', 'MS UI Gothic'], ms],
      [['SimSun', '宋体', '宋体-简', '宋体-繁', 'SimHei'], ms], // *
      [['NSimSun', '新宋体', '黑体', 'KaiTi', '楷体', 'FangSong', '仿宋', 'SimSun-ExtB'], ms],
      [['HGGothicE', 'HGｺﾞｼｯｸE', 'HGPGothicE', 'HGPｺﾞｼｯｸE', 'HGSGothicE', 'HGSｺﾞｼｯｸE'], ms],
      [['HGMinchoE', 'HG明朝E', 'HGPMinchoE', 'HGP明朝E', 'HGSMinchoE', 'HGS明朝E'], ms],
      [['HGSoeiKakugothicUB', 'HG創英角ｺﾞｼｯｸUB', 'HGPSoeiKakugothicUB', 'HGP創英角ｺﾞｼｯｸUB'], ms],
      [['HGSSoeiKakugothicUB', 'HGS創英角ｺﾞｼｯｸUB', 'HGMaruGothicMPRO', 'HG丸ｺﾞｼｯｸM-PRO'], ms],
      [
        ['Yu Gothic', '游ゴシック', 'Yu Gothic Light', '游ゴシック Light', 'Yu Mincho', '游明朝'],
        yu,
      ], // *
      [['Yu Gothic Medium', '游ゴシック Medium', 'Yu Mincho Light', '游明朝 Light'], yu],
      [['Yu Mincho Demibold', '游明朝 Demibold'], yu],
      [
        ['Yu Gothic UI', 'Yu Gothic UI Light', 'Yu Gothic UI Semilight', 'Yu Gothic UI Semibold'],
        yuUi,
      ],
      [['Meiryo', 'メイリオ'], meiryo], // *
      [['Meiryo UI'], meiryoUi], // *
      [['Microsoft YaHei', '微软雅黑'], yahei], // *
      [['Microsoft YaHei UI', 'Microsoft YaHei UI Light'], yaheiUi], // *
      [['Microsoft YaHei Light', '微软雅黑 Light'], yuUi],
      [['DengXian', '等线', 'DengXian Light', '等线 Light'], dengxian], // *
      [['Microsoft JhengHei', '微軟正黑體'], jhenghei], // *
      [['PMingLiU', '新細明體'], mingliu], // *
      [['MingLiU', '細明體', 'MingLiU_HKSCS', '細明體_HKSCS'], mingliu],
      [['Batang', '바탕', 'Gulim'], batang], // *
      [
        ['BatangChe', '바탕체', 'Gungsuh', '궁서', 'GungsuhChe', '궁서체', '굴림', 'GulimChe'],
        batang,
      ],
      [['굴림체', 'Dotum', '돋움', 'DotumChe', '돋움체'], batang],
      [['Malgun Gothic', '맑은 고딕'], malgun], // *
      [['Malgun Gothic Semilight', '맑은 고딕 Semilight'], malgun],
      [['AppleGothic'], appleGothic], // * the system's
      [['Songti SC', 'Songti TC'], songti], // * the system's
      [['Arial Unicode MS'], eastAsianLine(2189, 555, 2048)], // *
      [['STZhongsong', '华文中宋'], eastAsianLine(1007, 318, 1000)],
      [['STXinwei', '华文新魏'], eastAsianLine(800, 236, 1000)],
      [['STLiti', '华文隶书'], eastAsianLine(800, 259, 1000)],
      [['STHupo', '华文琥珀'], eastAsianLine(800, 233, 1000)],
      [['STXingkai', '华文行楷'], eastAsianLine(802, 289, 1000)],
    ];
  const map = new Map<string, readonly [number, number, number]>();
  for (const [list, metrics] of names) for (const n of list) map.set(n.toLowerCase(), metrics);
  return map;
})();

/**
 * The East Asian family Word falls back to for a character of the eastAsia
 * slot the run's own face cannot draw and that is not Han, Kana or Hangul
 * (whose face `wordEastAsianFace` gives): a face of 256 units like MS Mincho
 * (14.26 at 11pt, whatever the run's `w:lang`; no other face gives that line).
 * Measured in Word for Mac.
 */
const WORD_EAST_ASIAN_FALLBACK = 'MS Mincho';

/**
 * OS/2 `ulCodePageRange1` bits 17–21: JIS, Simplified Chinese, Korean
 * Wansung, Traditional Chinese, Korean Johab.
 */
const CJK_CODE_PAGES = 0x1f << 17;

const eastAsianFaces = new WeakMap<ParsedTtf, boolean>();

/**
 * Whether a face is East Asian by Word's line rule (see
 * {@link eastAsianLine}): its `OS/2` table names a Japanese, Chinese or Korean
 * code page. Every such face Office ships does, Arial Unicode MS too (Word
 * stands it 1.742 em, its own lines 1.340), and none of its Latin ones.
 *
 * @param parsed The face.
 */
function isEastAsianFace(parsed: ParsedTtf): boolean {
  const known = eastAsianFaces.get(parsed);
  if (known !== undefined) return known;
  const os2 = parsed.tables.get('OS/2');
  let east = false;
  if (os2 !== undefined && os2.length >= 86) {
    const raw = parsed.raw;
    const at = os2.offset;
    const version = (raw[at]! << 8) | raw[at + 1]!;
    const pages =
      ((raw[at + 78]! << 24) | (raw[at + 79]! << 16) | (raw[at + 80]! << 8) | raw[at + 81]!) >>> 0;
    east = version >= 1 && (pages & CJK_CODE_PAGES) !== 0;
  }
  eastAsianFaces.set(parsed, east);
  return east;
}

/**
 * The full option set the layout engine and PDF emitter consume: the resolved
 * font registry, the style/numbering tables, the section model and page
 * geometry, the after-body apparatus (footnotes, endnotes, comments), and every
 * PDF-output toggle (PDF/A, tagged, PDF/UA, encryption, attachments,
 * signatures). Only `registry` and `styles` are required; everything else falls
 * back to a sensible default.
 */
export interface StyledRenderOptions {
  /** The resolved font set every run draws with (the guaranteed fallback registry). */
  readonly registry: FontRegistry;
  /** Renderer-compatibility profile for the line-height model (default `'ream'`). */
  readonly layoutProfile?: LayoutProfile;
  /** The application whose rules the document is set by (see {@link TypesetBy}). */
  readonly typesetBy?: TypesetBy;
  /**
   * `false` where a list marker stands on no line, as PowerPoint stands a
   * .ppt deck's bullets (see `FlowDoc.markersStand`); a deck `typesetBy`
   * PowerPoint stands none either way.
   */
  readonly markersStand?: false;
  /**
   * Set on the options a sheet's shape lays its own paragraphs out with: their
   * lines stand on Excel's line of each face (the `'excel'` line model).
   */
  readonly excelShapeText?: true;
  /**
   * Every paragraph states its direction: one without `bidi` runs left to
   * right (see `FlowDoc.directionStated`). Absent, it takes its first strong
   * character's.
   */
  readonly directionStated?: boolean;
  /**
   * The document's front floats COVER the text under them. A spreadsheet's
   * drawings float over its cells — a note's box hides the value beside its
   * cell, a chart the data it sits on — where the passes a page is painted in
   * put every line of text over every shape. See `FlowDoc.floatsOverText`.
   */
  readonly floatsOverText?: boolean;
  /**
   * Per-run font resolution: when supplied, each text run picks the registry of
   * its declared family (sans→arimo / serif→tinos / mono→cousine via the run's
   * `w:ascii`) instead of always using `registry`. Absent ⇒ single-family (every
   * run uses `registry`), byte-identical to before. `registry` remains the
   * guaranteed fallback for math/chart/default glyphs and any missing family.
   */
  readonly registriesByFamily?: ReadonlyMap<SubstituteKey, FontRegistry>;
  /**
   * The document's OWN embedded fonts (`word/fonts/*.odttf`, de-obfuscated),
   * keyed by normalized font name. A run whose `w:ascii` matches one renders with
   * the real font — glyph-exact, no substitution. Highest priority.
   */
  readonly embeddedFonts?: ReadonlyMap<string, FontRegistry>;
  /**
   * §17.8.3 — the document's font table, by lower-cased font name: under
   * `layoutProfile` `'word'`, a font neither the document, a font provider nor
   * Word has a face for is set in the face Word substitutes for it (see
   * `FlowDoc.fontTable`).
   */
  readonly fontTable?: ReadonlyMap<string, WordFontEntry>;
  /**
   * §17.7.5 — Word's own template's defaults for the halves of `w:docDefaults`
   * the document leaves out (see `StyleSheet.wordTemplate`): under
   * `layoutProfile` `'word'`, the faces, size and paragraph spacing no layer of
   * its cascade states are these.
   */
  readonly wordTemplate?: WordTemplateDefaults;
  /** §18.8 / ECMA-376 style table the cascade resolves against. */
  readonly styles: StyleSheet;
  /** §17.9 numbering definitions; applied to list paragraphs before layout. */
  readonly numbering?: Numbering;
  /**
   * Single-section legacy entry-point. If `sections` is set it takes precedence
   * and `section` is ignored.
   */
  readonly section?: SectionProperties;
  /**
   * ECMA-376 §17.6 — ordered list of sections. Each section's `endIndex` is the
   * exclusive bound into the body array (section N covers
   * `body[sections[N-1].endIndex..sections[N].endIndex)`).
   */
  readonly sections?: ReadonlyArray<Section>;
  /**
   * §17.6.5 — the pitch of the document grid the text is laid on. Set by the
   * layout itself, per section (see {@link SectionRenderCtx.options}); callers
   * state it on the section, not here.
   */
  readonly gridLinePitchPt?: Pt;
  /**
   * §17.8.3 — under `'word'`, the face whose missing-glyph box Word draws every
   * character of a font name in, for a symbol font it has no face of (see
   * `wordBoxFace`). Set by the layout itself, from the font table; callers
   * leave it.
   */
  readonly wordBoxFace?: (name: string) => string | undefined;
  /** Header/footer body content keyed by relationship id. */
  readonly headersFooters?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  /**
   * §17.11 notes content by id. Footnotes render in a reserved band at the
   * bottom of the referencing page; endnotes flow after the body.
   */
  readonly footnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly endnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  /**
   * §17.11.11 — the paragraphs the footnote band opens with, by kind: over the
   * notes a page starts, and over a note continued from the page before. Absent,
   * the layout's own: one single-spaced line of the default font.
   */
  readonly footnoteSeparators?: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>>;
  /**
   * §17.11.11 — the paragraphs the endnotes open with after the body, and over
   * each page they go on to. Absent, the layout's own, as for the footnotes.
   */
  readonly endnoteSeparators?: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>>;
  /**
   * §17.11.17 the numerals the footnotes and the endnotes print in. Absent,
   * Word's own: footnotes 1, 2, 3 and endnotes i, ii, iii.
   */
  readonly footnoteFormat?: NumberingFormat;
  readonly endnoteFormat?: NumberingFormat;
  /**
   * §17.13.4 review comments by id; rendered as superscript markers in text and
   * a list after the body (after endnotes), each with its author/date.
   */
  readonly comments?: ReadonlyMap<string, Comment>;
  /**
   * CM2b — also emit each comment as a native PDF `/Text` (sticky-note)
   * annotation at its marker. Opt-in and interactive-only: suppressed under
   * PDF/A and tagged output (where it would need annotation/appearance
   * conformance), since the clickable marker + Comments section already carry
   * the content there.
   */
  readonly commentAnnotations?: boolean;
  /** Content-addressed binary store; image nodes reference it by {@link ResourceId}. */
  readonly resources?: ResourceStore;
  /**
   * Parsed charts keyed by relationship id (`ChartBlock.chartRelId`). Supplied by
   * the converter, which resolves the chart parts from the package.
   */
  readonly charts?: ReadonlyMap<string, Chart>;
  readonly pageWidth?: number;
  readonly pageHeight?: number;
  readonly marginLeft?: number;
  readonly marginRight?: number;
  readonly marginTop?: number;
  readonly marginBottom?: number;
  /**
   * Optional Liang hyphenator. When set, each word token is split at allowed
   * hyphenation positions and offered to Knuth-Plass as potential break points
   * (with a small disincentive). Improves justified paragraph rags.
   */
  readonly hyphenator?: Hyphenator;
  /**
   * Optional `/Info` dictionary metadata (ISO 32000-1 §14.3.3). Unset fields are
   * omitted; if any field is set a PDF `/Info` entry is emitted.
   */
  readonly info?: DocumentInfo;
  /**
   * When set, emit a PDF/A-conformant file: an OutputIntent with an embedded
   * sRGB ICC profile, document XMP `/Metadata` (the pdfaid identifier), `/ID`,
   * and subset-tagged fonts with a `/CIDSet`. The profile picks the rest:
   *   part 1 → PDF 1.4 + flattened image alpha (no transparency);
   *   part 2/3 → PDF 1.7 + preserved transparency (image `/SMask` + page group);
   *   part 3 → may carry embedded associated files (see `attachments`);
   *   level a → tagged (logical structure); b → visual; u → b + Unicode mapping.
   */
  readonly pdfA?: PdfALevel;
  /**
   * Emit a tagged PDF (ISO 32000-1 §14.8): a `/StructTreeRoot` describing reading
   * order, marked content (BDC/EMC + MCID) on body text, and `/Artifact` marking
   * of page decoration. Implied by `pdfA: 'PDF/A-1a'`. Independent of PDF/A
   * otherwise (a plain tagged PDF is useful on its own).
   */
  readonly tagged?: boolean;
  /**
   * PDF/UA-1 (ISO 14289-1): implies tagged; the XMP carries `pdfuaid:part=1` and
   * the document always gets a title (AT announces it). Combines freely with
   * `pdfA` level-a profiles.
   */
  readonly pdfUA?: boolean;
  /**
   * The PDF's document outline — the bookmarks panel a viewer shows beside the
   * pages (ISO 32000-1 §12.3.3) — built from the document's headings, the way
   * Word and LibreOffice export one. On by default: a document with headings
   * gets an outline, one without gets none. `false` writes none; an object
   * tunes it (see {@link PdfOutlineOptions}).
   */
  readonly outline?: boolean | PdfOutlineOptions;
  /**
   * Document natural language (BCP 47, e.g. `"en-US"`, `"ru-RU"`) for the
   * tagged-PDF catalog `/Lang` (§14.9.2). Defaults to `"en-US"`. The docx
   * converter fills this from the document's default `w:lang`.
   */
  readonly language?: string;
  /**
   * ECMA-376 §17.15.1.35 `w:doNotExpandShiftReturn` — when set, a justified
   * line that ends at a soft line break (`w:br`) is drawn at its natural width
   * instead of being stretched out to the measure.
   */
  readonly doNotExpandShiftReturn?: boolean;
  /**
   * ECMA-376 §17.15.3 `w:footnoteLayoutLikeWW8` — when set, a page's footnotes
   * keep a continuous section on it (see {@link SectionRules}).
   */
  readonly footnoteLayoutLikeWW8?: boolean;
  /**
   * ECMA-376 §17.15.3 `w:splitPgBreakAndParaMark` — when set, the mark of a
   * paragraph that ends in a page break opens the next page (see
   * {@link splitBreakMarks}).
   */
  readonly splitPgBreakAndParaMark?: boolean;
  /**
   * ECMA-376 §17.2.1 `w:background` — the colour every page is painted before
   * anything else is drawn on it. Absent ⇒ the paper's own white.
   */
  readonly pageBackgroundColorHex?: string;
  /** §17.2.1 — the background's gradient or picture, when it has one. */
  readonly pageBackgroundFill?: ShapeFill;
  /**
   * ECMA-376 §17.15.1.38 `w:gutterAtTop` — the binding space belongs to the
   * TOP margin, not the left.
   */
  readonly gutterAtTop?: boolean;
  /**
   * [MS-DOCX] `compatibilityMode` — the version of Word whose layout the
   * document asks for; a Word document that states none is an older Word's
   * (see {@link legacyTableOutdent}).
   */
  readonly compatibilityMode?: number;
  /**
   * ECMA-376 §17.15.1.25 `w:defaultTabStop` — the interval of the automatic
   * tab stops, in points. Absent ⇒ 36 (half an inch, the standard's default).
   */
  readonly defaultTabStopPt?: Pt;
  /**
   * §7.6 PDF encryption (AES-256, R6). Only honoured on the ASYNC conversion
   * path (WebCrypto); mutually exclusive with `pdfA` (ISO 19005 forbids
   * `/Encrypt`) and with signatures (v1).
   */
  readonly encrypt?: PdfEncryptOptions;
  /**
   * Files to embed as associated files (catalog `/AF` + `/Names`
   * `/EmbeddedFiles`). Only emitted for plain PDF and PDF/A-3 (PDF/A-1/2 forbid
   * arbitrary embedded files); ignored for PDF/A-1/2. The docx/xlsx converters
   * can embed the source document automatically via `embedSource`.
   */
  readonly attachments?: ReadonlyArray<AttachedFile>;
  /**
   * Emit an (invisible) signature field + signature dictionary with placeholder
   * `/ByteRange` and `/Contents` (ISO 32000 §12.8). The result is an UNSIGNED
   * PDF; pass it to `signPdf()` to fill the placeholder with a real PKCS#7
   * signature.
   */
  readonly signaturePlaceholder?: SignaturePlaceholder;
  /**
   * Sink the layout writes its {@link Loss} entries into: the characters no
   * face on hand has a glyph for, which the page draws as empty boxes (see
   * `undrawnLoss`). The converter always supplies one and returns it with the
   * output; omitted ⇒ the boxes are drawn all the same, and nothing says so.
   */
  readonly losses?: Array<Loss>;
}

// Re-exported from the document model (moved there so FlowDoc can carry it).
export type { DocumentInfo } from '@/core/document-model';

/**
 * §17.6.4 — how heavy the rule between columns is, which the format does not
 * say: four of Word for Mac's 0.24 pt dots, and LibreOffice's hairline.
 */
const COLUMN_SEPARATOR_PT = { word: 0.96, libreOffice: 0.1 };

/** A4 page width in points (the page-geometry fallback). */
export const A4_WIDTH = 595;
/** A4 page height in points (the page-geometry fallback). */
export const A4_HEIGHT = 842;
const TWIP_TO_PT = 1 / 20;

/** §17.6.11 — Word's own distance of a header or footer from its page edge: half an inch. */
const WORD_BAND_OFFSET_PT = 720 * TWIP_TO_PT;
const EIGHTH_PT = 1 / 8;
const DEFAULT_CELL_PADDING_TWIPS = 108;
const DEFAULT_BORDER_SIZE_EIGHTH = 4;
void DEFAULT_BORDER_SIZE_EIGHTH;

type LaidOutBlock =
  | ParagraphBlock
  | TableBlock
  | ImageBlockLaidOut
  | ShapeBlockLaidOut
  | ChartBlockLaidOut;

/**
 * §17.3.1 — what the paragraph an inline drawing stands for asks of
 * pagination. A paragraph that holds nothing but one inline drawing is laid out
 * as the drawing's block, and Word still honours the paragraph's own break and
 * keep on it: a picture whose paragraph states `w:pageBreakBefore` opens the
 * next page, and one that keeps with the next goes there with its caption.
 */
interface StandsForParagraph {
  /** §17.3.1.23 — the paragraph starts a new page. */
  readonly pageBreakBefore?: boolean;
  /** §17.3.1.15 — the paragraph stays in one column with the start of the next block. */
  readonly keepNext?: boolean;
}

/** A drawing laid out as a block of its own: a picture, a shape or a chart. */
type DrawingBlock = ImageBlockLaidOut | ShapeBlockLaidOut | ChartBlockLaidOut;

// A chart laid out into draw primitives in a LOCAL frame (origin = chart box
// bottom-left, y-up). Pagination translates these to the page position. Vector
// primitives reuse the shape pass; text primitives reuse the text (line) pass.
interface ChartShapePrim {
  /** Where this shape stands in the drawing's own order (see {@link ChartLayout}). */
  readonly seq?: number;
  readonly paths: ReadonlyArray<VectorPath>;
  readonly fillColorHex?: string;
  readonly stroke?: StrokeStyle;
}
interface ChartTextPrim {
  readonly line: Line;
  readonly x: number; // local baseline origin
  readonly y: number;
  /** Counter-clockwise degrees about the origin (rotated axis titles). */
  readonly rotationDeg?: number;
  /** Where this text stands in the drawing's own order (see {@link ChartLayout}). */
  readonly seq?: number;
}
// MS-EMF §2.3.1 — a bitmap the drawing blits into itself, already a resource of
// the page's own. `x`/`y` name the box's BOTTOM-left corner, as the local frame
// runs y-up.
interface ChartImagePrim {
  readonly resourceName: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly rotationDeg?: number;
  /** Where this bitmap stands in the drawing's own order (see {@link ChartLayout}). */
  readonly seq?: number;
}
/**
 * A drawing's primitives. A CHART builds its shapes and its labels separately
 * and the labels belong on top, so they carry no order. A METAFILE is a list of
 * drawing orders where the two interleave — a panel may bury a label written
 * before it — so those carry `seq`, and a layout that has them paints as one
 * picture in that order.
 */
interface ChartLayout {
  readonly shapes: ReadonlyArray<ChartShapePrim>;
  readonly texts: ReadonlyArray<ChartTextPrim>;
  /** Only a metafile has these: a chart draws no bitmaps of its own. */
  readonly images?: ReadonlyArray<ChartImagePrim>;
}
interface ChartBlockLaidOut extends StandsForParagraph {
  readonly kind: 'chart';
  /**
   * §20.1.8.14 — the picture the chart's frame is filled with, already resolved
   * to a page resource. `tile` is the picture's own size, when it repeats at it
   * rather than stretching over the box.
   */
  readonly background?: {
    readonly resourceName: string;
    readonly tile?: { readonly widthPt: number; readonly heightPt: number };
  };
  /**
   * What a tagged PDF should call this Figure when the drawing carries no
   * description of its own. A metafile picture rides this block, and it is a
   * picture, not a chart.
   */
  readonly figureRole?: string;
  readonly float?: FloatAnchor;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly layout: ChartLayout;
  readonly resolvedAlignment: 'left' | 'center' | 'right' | 'both' | 'distribute';
  readonly spacingBeforePt: number;
  readonly spacingAfterPt: number;
  /** The part of {@link spacingAfterPt} that is the line a spacing of more lines adds (see pictureLineExtra), not space. */
  readonly lineExtraPt?: number;
  readonly altText?: string;
}

interface ImageBlockLaidOut extends StandsForParagraph {
  readonly kind: 'image';
  readonly float?: FloatAnchor;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly resolvedAlignment: 'left' | 'center' | 'right' | 'both' | 'distribute';
  readonly resourceName: string;
  /** §20.1.2.2.24 — the frame the picture is drawn with, when it has one. */
  readonly outline?: PictureOutline;
  /** §14.1.2.10 — the contrast/brightness wash the picture is drawn through. */
  readonly wash?: { readonly gain: number; readonly black: number };
  /** §20.1.8.4 `a:alphaModFix` — how opaque the picture is drawn, `0..1`. */
  readonly alpha?: number;
  /** §20.1.8.55 `a:srcRect` — the part of the source the frame shows. */
  readonly crop?: ImageCrop;
  /** §20.1.7.6 — degrees clockwise about the box's centre. */
  readonly rotationDeg?: number;
  /** §20.1.7.6 — the picture drawn mirrored in its box. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * §20.4.2.6 — where the picture is drawn inside the reserved box when the
   * drawing states an effect extent: offsets from the box's left and TOP edges
   * plus the drawn size. Absent ⇒ the picture fills the box.
   */
  readonly drawInset?: {
    readonly dxPt: number;
    readonly dyTopPt: number;
    readonly widthPt: number;
    readonly heightPt: number;
  };
  readonly spacingBeforePt: number;
  readonly spacingAfterPt: number;
  /** The part of {@link spacingAfterPt} that is the line a spacing of more lines adds (see pictureLineExtra), not space. */
  readonly lineExtraPt?: number;
  readonly altText?: string;
}

// A DrawingML shape laid out for placement. Geometry is built in the local
// y-up frame at (widthPt × heightPt); the page-placement transform (rotation
// about the centre + flips + translate) is finalised at pagination, once the
// shape's page position is known.
interface ShapeBlockLaidOut extends StandsForParagraph {
  readonly kind: 'shape';
  readonly float?: FloatAnchor;
  readonly widthPt: number;
  readonly heightPt: number;
  /** A text frame's rules and shading, painted at the box it settled on. */
  readonly frameChrome?: FrameChrome;
  /**
   * §20.5.2.17 — the members of a drawing group, laid out in the group's own
   * box: each with its own paths and the corner it is drawn at, measured from
   * the group's top-left.
   */
  readonly children?: ReadonlyArray<{
    readonly laid: ShapeBlockLaidOut;
    readonly xPt: number;
    readonly yPt: number;
  }>;
  readonly paths: ReadonlyArray<VectorPath>;
  /**
   * §20.1.8.24 / §20.1.8.42 — the arrowheads at the line's ends, drawn FILLED
   * in the stroke's own colour (they are shapes, not part of the stroke).
   */
  readonly markerPaths?: ReadonlyArray<VectorPath>;
  readonly fillColorHex?: string;
  readonly fillGradient?: ShapeGradient;
  /** §20.1.2.3.1 — the fill's opacity, when it is not opaque. */
  readonly fillAlpha?: number;
  /** §20.1.8.14 `a:blipFill` — the picture painted across the shape's box. */
  readonly fillImageResourceName?: string;
  /** §20.1.8.30 — the part of the box the fill picture is stretched into. */
  readonly fillImageRect?: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
  /** §20.1.8.23 — the two colours the fill picture is painted between. */
  readonly fillImageDuotone?: { readonly shadowHex: string; readonly highlightHex: string };
  /**
   * §14.1.2.5 `@type="tile"` — the size one tile of that picture is drawn at,
   * when it repeats over the box rather than stretching across it.
   */
  readonly fillImageTile?: { readonly widthPt: number; readonly heightPt: number };
  /** Whether that grid of copies is centred on the box rather than cornered. */
  readonly fillImageTileFromCentre?: boolean;
  /** §20.1.8.30 — the part of that picture the box shows. */
  readonly fillImageCrop?: ImageCrop;
  readonly stroke?: StrokeStyle;
  readonly shadow?: ShapeShadow;
  readonly rotation60k: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
  readonly resolvedAlignment: 'left' | 'center' | 'right' | 'both' | 'distribute';
  readonly spacingBeforePt: number;
  readonly spacingAfterPt: number;
  // Text box (wps:txbx) laid out within the inset rect, anchored vertically.
  readonly textLines: ReadonlyArray<Line>;
  /**
   * §20.1.9.10 — the WordArt warp this box's text is bent through, and how far
   * the un-warped block's ink reaches above its first baseline and below its
   * last. The emitter needs the ink and not the line box: the warp stretches
   * what is DRAWN to fill the shape.
   */
  readonly textWarp?: {
    readonly preset: string;
    readonly adjust?: number;
    readonly inkAbovePt: number;
    readonly inkBelowPt: number;
  };
  /**
   * A chart inside the text box, by the index of the (token-less) line that
   * stands in for it. The line reserves the height; the emitter draws the
   * chart's own primitives from that line's corner.
   */
  readonly textCharts?: ReadonlyMap<number, ChartBlockLaidOut>;
  /**
   * §20.3 — a text box may hold a DRAWING of its own, which the reader
   * collapses to a shape block the way it does a lone picture. Keyed by the
   * line it stands on, like the charts.
   */
  readonly textShapes?: ReadonlyMap<number, ShapeBlockLaidOut>;
  /**
   * §17.3.1 — a text box holds body content, and a TABLE is body content:
   * a title page is very often one table inside one box. Keyed by the line it
   * stands on, like the charts and the drawings.
   */
  readonly textTables?: ReadonlyMap<number, TableBlock>;
  /**
   * §17.3.1.33 — the paragraph spacing to leave after the line at each index.
   * The box's height counts it; the emitter has to leave it on the page too.
   */
  readonly textLineGaps?: ReadonlyMap<number, number>;
  /**
   * §17.3.1.24 — the box its paragraph's rules make (see BorderBox), by the
   * index of each line of a bordered paragraph. Its room is in the gaps after
   * the lines, and above the first line in {@link textLeadPt}.
   */
  readonly textLineBoxes?: ReadonlyMap<number, BorderBox>;
  /** The room over the first line: the top rule of a box the text opens with. */
  readonly textLeadPt?: number;
  readonly textHeightPt: number;
  /**
   * The space after the last paragraph that the anchor leaves out of
   * {@link textHeightPt}, as PowerPoint leaves it (probes i8i, i9e).
   */
  readonly textTrailPt?: number;
  /**
   * `wps:txbx @id` / `wps:linkedTxbx @seq` — the chain of boxes this one is
   * part of, and its place in it. What will not fit here is drawn in the next.
   */
  readonly textChain?: { readonly id: string; readonly seq: number };
  /** What the box cuts its lines at (ShapeTextBody.overflowClip). */
  readonly textClip?: { readonly vertical: boolean; readonly horizontal: boolean };
  readonly insetLeftPt: number;
  readonly insetRightPt: number;
  readonly insetTopPt: number;
  readonly insetBottomPt: number;
  /**
   * How far in from the box's edges its outline's inner edge stands, where
   * Word measures the insets from it: what is inside the box stops there.
   */
  readonly outlineInPt?: number;
  readonly anchor: 't' | 'ctr' | 'b';
  /** §21.1.2.1.1 — the text's bounds stand in the middle of the box across. */
  readonly anchorCtr?: true;
  /** §20.1.10.83 — text set along the box's long axis. */
  readonly vertical?: 'vert' | 'vert270';
  /** §20.1.10.55 — the words stay level however far the box is turned. */
  readonly upright?: boolean;
  /**
   * §20.1.7.6 — the words turn as Word turns them in a flipped box: half a
   * turn more where it is flipped top to bottom, none for a flip side to
   * side; where unset, a flipped box keeps them level.
   */
  readonly flipVTurnsText?: boolean;
  readonly altText?: string;
}

interface ParagraphBlock {
  readonly kind: 'paragraph';
  readonly resolved: ResolvedParagraphProperties;
  readonly lines: ReadonlyArray<Line>;
  readonly heightPt: number;
  /** §17.3.1.24 — the box its rules make in the body (see {@link boxBorderedParagraphs}). */
  readonly borderBox?: BorderBox;
  readonly spacingBeforePt: number;
  readonly spacingAfterPt: number;
  // ECMA-376 §17.3.3.1 — the paragraph carries a forced page break (w:br
  // w:type="page"); subsequent blocks start on a new page.
  readonly pageBreakAfter?: boolean;
  /**
   * §17.3.3.1 — …and the break may stand BEFORE the paragraph's first word, in
   * which case the paragraph itself starts the new page. style-inheritance.docx
   * opens "Heading 4" with such a run and we printed it under Heading 3, on a
   * page its own table of contents says it is not on.
   */
  readonly pageBreakBefore?: boolean;
  /**
   * §17.3.3.1 — the indices of the lines that a `w:br w:type="column"` sends to
   * the next column. Pagination advances the column before drawing one.
   */
  readonly columnBreakLines?: ReadonlySet<number>;
  /**
   * §17.3.3.1 — the indices of the lines that a `w:br w:type="page"` between
   * the paragraph's words sends to the next page. Pagination starts one before
   * drawing each.
   */
  readonly pageBreakLines?: ReadonlySet<number>;
  // Tagged PDF: when this paragraph is a list item (w:numPr), its list id and
  // nesting level (w:ilvl) so pagination can build the L/LI/LBody structure.
  readonly list?: { readonly numId: string; readonly level: number };
  // §17.13.6.2 — bookmark names anchored to this paragraph; pagination
  // records the first line's page + y as their GoTo destination.
  readonly bookmarks?: ReadonlyArray<string>;
  // The source paragraph — kept so pagination can re-wrap the block with
  // per-line widths when it overlaps a float's exclusion area.
  readonly source?: Paragraph;
  /** §17.11.23 — the rules its first line draws: a separator's in the text flow. */
  readonly rules?: ReadonlyArray<ParagraphRule>;
  /** §17.6.17 — a section's break, whose line no page's end moves on (see {@link sectionMark}). */
  readonly staysPut?: true;
}

type MergeRole = 'standalone' | 'start' | 'middle' | 'end';

/** One drawing anchored inside a cell, with the line it hangs off. */
interface CellFloat {
  readonly block: ImageBlockLaidOut | ShapeBlockLaidOut;
  readonly afterLine: number;
}

/** A piece of a spanning cell's top (CellLayout.topSegments). */
interface TopSegment {
  /** Where the piece starts, from the cell's left edge. */
  readonly offsetPt: number;
  readonly widthPt: number;
  /** The grid edges it runs between. */
  readonly fromEdge: number;
  readonly toEdge: number;
  /** The rule, or none where nothing meets the cell there. */
  readonly border?: Border;
}

interface CellLayout {
  readonly widthPt: number;
  readonly padTopPt: number;
  readonly padRightPt: number;
  readonly padBottomPt: number;
  readonly padLeftPt: number;
  readonly borders: CellBorders;
  /**
   * §17.4.66 — the top the cell draws where a page break cuts the table above
   * it: the one it states, or else the table's own top edge, never its
   * insideH (see rowOnCarriedPage); absent where it has none.
   */
  readonly pageTop?: Border;
  /**
   * §17.4.66 — the bottom the cell draws where a page break cuts the table
   * under it: the one it states, or else the table's own bottom edge, never
   * its insideH (see emitPageBottomEdge); absent where it has none.
   */
  readonly pageBottom?: Border;
  /**
   * The top of a cell that spans columns under more than one cell, where the
   * rule they meet it with differs from column to column: one piece for each
   * run of columns that come to the same rule (see topSegmentsOf). Absent
   * where one rule runs the cell's whole width; `borders.top` is the heaviest
   * piece, which is what sizes the row's band.
   */
  readonly topSegments?: ReadonlyArray<TopSegment>;
  readonly shadingColorHex?: string;
  readonly dataBar?: CellDataBar;
  readonly icon?: CellIcon;
  readonly sparkline?: CellSparkline;
  // A data-validation `list` cell paints a dropdown button at the right edge.
  readonly dropdown?: boolean;
  /** A note's flag in the cell's top corner (CellProperties.noteFlag). */
  readonly noteFlag?: CellNoteFlag;
  /**
   * §17.4.71/§21.1.3.17 — the cell's text is turned a quarter, so its lines run
   * along the HEIGHT and stack across the width. The height it asks for is then
   * the longest LINE, not the stack of them.
   */
  readonly textDirection?: 'vert' | 'vert270';
  readonly lines: ReadonlyArray<Line>;
  /**
   * §17.3.1.33 — extra space to leave BEFORE the line at this index: the gap
   * the paragraph it opens keeps from the one above (its `w:before` plus that
   * paragraph's `w:after`). Absent for a cell whose paragraphs are all flush.
   */
  readonly lineGaps?: ReadonlyMap<number, number>;
  /**
   * §17.3.1.24 — the box its paragraph's rules make (see BorderBox), by the
   * index of each line of a bordered paragraph. Its room is in the gaps: the
   * room above a paragraph's first line in that line's, the room under its
   * last in the next line's, or in {@link afterPt}.
   */
  readonly lineBoxes?: ReadonlyMap<number, BorderBox>;
  /**
   * §17.3.1.44 — for each line, the paragraph it belongs to when that one is
   * under widow control (its ordinal in the cell), -1 otherwise: a row broken
   * at the page's foot leaves no such paragraph a lone line on either side
   * (see splitRowIntoChunks). Absent when no paragraph of the cell is.
   */
  readonly widowParas?: ReadonlyArray<number>;
  /**
   * §17.3.1.33 — the space after the cell's LAST paragraph, which no line
   * claims as its gap: counted in {@link contentHeightPt}, and carried by
   * whichever piece of a broken row that paragraph ends in.
   */
  readonly afterPt?: number;
  // Nested tables (a w:tbl inside this cell) rendered below the lines.
  /**
   * Tables nested inside this cell (§17.4.38), each with the number of the
   * cell's own lines that come BEFORE it — a cell writes paragraphs and tables
   * in whatever order it likes.
   */
  readonly nestedTables?: ReadonlyArray<{ readonly block: TableBlock; readonly afterLine: number }>;
  /**
   * Shapes written in this cell (§20.4.2.4), each with the number of the cell's
   * own lines that come BEFORE it — a drawing that is a group or a text box has
   * no inline form, so it rides beside the lines rather than on one.
   */
  readonly shapes?: ReadonlyArray<{
    readonly block: ShapeBlockLaidOut;
    readonly afterLine: number;
  }>;
  /**
   * §20.4.2.4 — drawings ANCHORED in this cell (`layoutInCell`): out of its
   * flow, so they take no room in it, each with the number of the cell's lines
   * that come before the paragraph it hangs off.
   */
  readonly floats?: ReadonlyArray<CellFloat>;
  readonly contentHeightPt: number;
  readonly totalHeightPt: number;
  readonly verticalAlign?: 'top' | 'center' | 'bottom';
  /**
   * A turned cell whose {@link verticalAlign} places its stack of lines across
   * it, as PowerPoint does (CellProperties.turnedMeasure). Absent, the stack
   * starts at the side its lines' tops face whatever the cell says.
   */
  readonly stackAligned?: true;
  /**
   * A stacked cell's columns (CellProperties.stacked), left to right: each
   * of {@link lines} holds one character, upright in its slot.
   */
  readonly stack?: ReadonlyArray<StackColumn>;
  readonly colStart: number;
  readonly colSpan: number;
  readonly mergeRole: MergeRole;
  readonly clipped?: boolean;
  /**
   * The width the cell's own fill and rules cover, when a text-overflow span
   * made {@link widthPt} wider than the cell itself.
   */
  readonly paintWidthPt?: number;
  /** Where that paint starts, from the cell's left edge, when it is not there. */
  readonly paintOffsetPt?: number;
}

interface RowLayout {
  readonly heightPt: number;
  readonly cells: ReadonlyArray<CellLayout>;
  readonly columnXOffsets: ReadonlyArray<number>;
  readonly rowIdx: number;
  readonly rowCount: number;
  // ECMA-376 §17.4.49 (w:tblHeader) / xlsx _xlnm.Print_Titles — a header row that
  // repeats at the top of each page the table spills onto.
  readonly isHeader?: boolean;
  // xlsx manual <rowBreaks> — force a page break before this row.
  readonly breakBefore?: boolean;
  /**
   * §17.4.6 `w:cantSplit` — the row is drawn whole or not at all: what will not
   * fit on the page moves to the next rather than breaking across the two.
   */
  readonly cantSplit?: boolean;
  /**
   * §17.4.81 `w:trHeight w:hRule="exact"` — the row is pinned to its height,
   * and a pinned row never breaks across pages (see {@link rowMovesWhole}).
   */
  readonly exactHeight?: boolean;
  /**
   * §17.4.81 `w:hRule="atLeast"` — the least the row may be, which also holds
   * for the part of it a page break carries over (see {@link rowMovesWhole}).
   */
  readonly minHeightPt?: number;
  /**
   * §17.4.38 — the room the row gives its top border, and (the table's last
   * row) its bottom one, where the document is set as Word sets it (see
   * {@link withBorderBands}). The borders hang from its top, the heaviest
   * filling it.
   */
  readonly borderBands?: { readonly topPt: number; readonly bottomPt: number };
  /**
   * The vertical rule at each grid edge of the row above, undefined where
   * none stands, for a row with {@link borderBands}: its top rule reaches
   * over the heavier of the verticals above and below a corner, and where
   * one stands both above and below, the two meet as Word meets them (see
   * topJunction). Absent where nothing stands above the row: the table's
   * first row, and a row at the top of a page it is carried onto, unless a
   * header row is repeated over it there (withVerticalsOnPage).
   */
  readonly verticalsAbove?: ReadonlyArray<Border | undefined>;
  /**
   * Where the row's top stands on its sheet (RowProperties.sheetTopPt), which
   * is what places the drawings over a spreadsheet grid (TableBlock.overlay).
   */
  readonly sheetTopPt?: number;
}

/** A drawing that floats out of the flow, laid out. */
type DrawingLaidOut = ImageBlockLaidOut | ShapeBlockLaidOut | ChartBlockLaidOut;

/** The drawings over a spreadsheet grid (TableOverlay), laid out. */
interface OverlayLaidOut {
  readonly sheetLeftPt: number;
  readonly widthPt: number;
  readonly leftPt: number;
  readonly mirrored: boolean;
  /** Each drawing, its top-left corner in the sheet's own frame. */
  readonly drawings: ReadonlyArray<{
    readonly block: DrawingLaidOut;
    readonly xPt: number;
    readonly yPt: number;
    /** How far its turn swings it out past its frame on each side, if at all. */
    readonly swingXPt: number;
    readonly swingYPt: number;
    /**
     * How far down from its top a text box's words reach on paper: the foot
     * of its lowest line and half that line more (see {@link shapeTextReach}).
     */
    readonly textReachPt?: number;
  }>;
}

interface TableBlock {
  readonly kind: 'table';
  /** §17.4.58 `w:tblpPr` — present when the table floats at an anchor. */
  readonly float?: FloatAnchor;
  readonly rows: ReadonlyArray<RowLayout>;
  readonly heightPt: number;
  readonly totalWidthPt: number;
  // Grid column count — needed when a nested table is re-emitted inside a cell.
  readonly colCount: number;
  // Horizontal offset from the left margin for a center/right-aligned table
  // narrower than the content width (0 for the default left alignment).
  readonly xOffsetPt: number;
  /**
   * §17.4.49 — the heading rows (`w:tblHeader`) stand on the page the row after
   * them begins on, and go on to the next with it where it begins there, or
   * together where no row comes after them: Word in mode 15 (our probes tra to
   * trd, 22.12), `'always'`, and LibreOffice where they are no taller than a
   * page, `'withinPage'`. In mode 14 and with no mode stated Word leaves them
   * alone at a page's foot, and repeats them on the next.
   */
  readonly headingKept?: 'always' | 'withinPage';
  /**
   * A row that would not fit under the heading rows stands on its page without
   * them, and what follows the table there still goes on to the next page, as
   * if they were on it: Word in mode 15 (ibid.: 14 lines and a last row of
   * one, under a heading of 45 lines left out, and the text after the table on
   * a page of its own).
   */
  readonly headingHoldsRoom?: true;
  /** §20.5 — the drawings over a spreadsheet grid, printed with it. */
  readonly overlay?: OverlayLaidOut;
}

/**
 * How the PDF's document outline is built (ISO 32000-1 §12.3.3); see
 * {@link StyledRenderOptions.outline}.
 */
export interface PdfOutlineOptions {
  /**
   * The deepest heading level the outline takes, 1–9. Default 9: every outline
   * level a paragraph can carry (§17.3.1.20 `w:outlineLvl` 0–8), as
   * LibreOffice's export takes. `3` keeps Heading 1–3, as a table of contents
   * usually does.
   */
  readonly maxLevel?: number;
  /**
   * Open the viewer's bookmarks panel with the document (ISO 32000-1 §7.7.2,
   * catalog `/PageMode /UseOutlines`). Default `false`: the viewer decides,
   * and the panel is a click away.
   */
  readonly openPanel?: boolean;
}

/**
 * One item of the PDF's document outline: what it says, how deep it sits, and
 * where it jumps — the page (0-based) and the y-up point at the top of its
 * paragraph's first line, at the left edge of the column it stands in.
 */
export interface OutlineMark extends OutlineSeed {
  /** The page it jumps to, 0-based. */
  readonly pageIdx: number;
  /** The x the destination puts at the window's left edge, in points. */
  readonly xLeftPt: number;
  /** The y-up point the destination puts at the window's top edge, in points. */
  readonly yTopPt: number;
  /**
   * The tagged-PDF structure node that holds the heading's words — the element
   * the item's `/SE` names (ISO 32000-1 §12.3.3 Table 153). Absent in untagged
   * output, and for an item the document states (a sheet, a slide, a source
   * PDF's bookmark): the paragraph that carries one is an anchor, not the
   * element the item is about.
   */
  readonly structId?: number;
}

/**
 * §17.13.6.2 — a bookmark's GoTo destination: the page (0-based) and the y-up
 * top of the anchoring paragraph's first line.
 */
export interface BookmarkPosition {
  readonly pageIdx: number;
  readonly yTopPt: number;
}

/** A comment's `/Text` annotation payload: the author and the flattened body (CM2b). */
export interface CommentNote {
  readonly author?: string;
  readonly contents: string;
}

/**
 * PDF-only companion the same layout pass produces (oop-design A13): the
 * logical-structure tree, per-section geometry (the emit fallback page), and the
 * parsed PDF/A profile. Consumed only by `emitStyledPdf`; the SVG writer never
 * sees it.
 */
export interface PdfLayoutAux {
  readonly structBuilder: StructTreeBuilder | undefined;
  readonly sectionCtxs: ReadonlyArray<SectionRenderCtx>;
  readonly pdfaProfile: PdfAProfile | undefined;
  readonly tagged: boolean;
  readonly bookmarks: ReadonlyMap<string, BookmarkPosition>;
  /**
   * The document outline's items in document order (ISO 32000-1 §12.3.3), one
   * per heading the body opens. Absent when `outline: false` asked for none.
   */
  readonly outline?: ReadonlyArray<OutlineMark>;
  /**
   * CM2b — comment marker anchor (`comment-${n}`) → the note the emitter attaches
   * as a `/Text` annotation. Present only when `commentAnnotations` was requested.
   */
  readonly commentNotes?: ReadonlyMap<string, CommentNote>;
}

/**
 * What {@link layoutStyledDocument} actually returns: the PageDoc with the PDF
 * companion riding on `pdf`. Assignable to the narrow `LaidOutDocument`, so
 * PageDoc-only consumers (`writeSvg`) take it as-is.
 */
export interface LaidOutPdfDocument extends LaidOutDocument {
  readonly pdf: PdfLayoutAux;
}

// §17.6.8 — how far a line number stands off the text when the section states
// no `w:distance`: Word's own quarter inch.
const LINE_NUMBER_GAP_PT = 18;

// Float text wrapping: the floor below which line narrowing stops. The gap
// between a float and the text beside it is the float's own stand-off
// (`FloatAnchor.wrapDist`) and nothing more: beside a picture 0, 9 and 18pt
// off, Word ends a justified line 0.15, 9.35 and 17.7pt short of it.
const MIN_WRAP_WIDTH = 36;

// §17.3.1.11 — beside a text frame Word fills a side wider than a quarter inch
// and leaves one of a quarter inch or less blank: probes fZ/fZ1 (Word for Mac,
// one-letter words beside a frame 0 or 288 tw off the text) filled a side of
// 361 tw and left one of 360 empty.
const FRAME_MIN_SIDE_PT = 18;

/**
 * A paragraph's line widths beside a float, one per line, the last reused.
 * `sides` names the lines that are the two sides of a text frame on one
 * baseline — the near one, then the far one — either of which Word may leave
 * blank (see `greedyBreakLines`).
 */
type LineWidths = ReadonlyArray<number> & {
  readonly sides?: ReadonlyMap<number, 'near' | 'far'>;
};

// Out-of-flow floats: wrap none renders at its anchor with no text effect;
// the side-wrapping modes additionally claim an exclusion rectangle the
// paragraphs flow around. topAndBottom stays a plain in-flow block.
function isOutOfFlowFloat(f: FloatAnchor | undefined): f is FloatAnchor {
  return f !== undefined && f.wrap !== 'topAndBottom';
}

const FOOTNOTE_RULE_WIDTH = 144; // Word's ~2" short separator

// Assign sequential numbers to note references in reading order (§17.11:
// footnotes and endnotes each keep their own counter) and rewrite each
// reference run to render its number superscript. Returns copies — direct
// renderStyledPdf callers own their trees.
function assignNoteNumbers(
  body: ReadonlyArray<BodyElement>,
  // Comment ids whose content is actually rendered (the after-body entries):
  // their markers become clickable jumps; a dangling ref gets a marker only.
  commentIds?: ReadonlySet<string>,
  formats: NoteFormats = WORD_NOTE_FORMATS,
  // Each section's start and restart, and where each section's body ends: a
  // note is numbered by the section its reference is in.
  sections?: { readonly numberings: NoteNumberings; readonly ends: ReadonlyArray<number> },
): {
  body: ReadonlyArray<BodyElement>;
  // Each note's place in its count, by id: the order the notes come in.
  footnotes: ReadonlyMap<string, number>;
  endnotes: ReadonlyMap<string, number>;
  // What each note's reference and its own mark print: its number in the
  // numerals its kind is set in.
  labels: NoteLabels;
  comments: ReadonlyMap<string, number>;
  // Footnote ids whose references the pages cannot find (shape text, which
  // is drawn whole, and a custom mark with no text): these notes flow after
  // the body instead. A reference in a paragraph or a table cell brings its
  // note to the foot of the page its line lands on.
  deferredFootnotes: ReadonlyArray<string>;
} {
  const count = new NoteCount(formats, sections?.numberings);
  // The section the body element being numbered is in.
  let section = 0;
  const { footnote: footnotes, endnote: endnotes } = count.places;
  const { labels } = count;
  const comments = new Map<string, number>();
  const paragraphFootnotes = new Set<string>();

  const numberRun = (run: Run, label: string): Run => ({
    ...run,
    text: label,
    properties: { ...run.properties, verticalAlign: 'superscript' },
  });
  // A reference prints its note's number; one with a mark of its own
  // (§17.11.14) takes no number and prints the mark, its text, as it is: Word
  // numbers fn2.docx's footnotes 1, *, 2, 3 (see NoteCount).
  const referenceRun = (run: Run, kind: 'footnote' | 'endnote', id: string): Run => {
    const label = count.take(kind, id, run.customMark === true, section);
    // A hidden reference is counted, and prints nothing (see `withoutHiddenText`).
    return run.customMark || run.properties.hidden === true ? run : numberRun(run, label);
  };
  // A comment marker reads `[n]` (bracketed) to read distinctly from a footnote
  // number, and — when the comment's entry is rendered — becomes a clickable
  // jump to it (an internal GoTo to the `comment-${n}` bookmark, reusing the
  // link path; PDF/A- and tagged-safe). A dangling ref gets a plain marker.
  const commentMarkerRun = (run: Run, n: number): Run => ({
    ...run,
    text: `[${n}]`,
    ...(run.commentRef !== undefined && commentIds?.has(run.commentRef)
      ? { anchor: `comment-${n}` }
      : {}),
    properties: { ...run.properties, verticalAlign: 'superscript' },
  });

  const mapParagraph = (paragraph: Paragraph): Paragraph => {
    if (
      !paragraph.runs.some(
        (r) =>
          r.footnoteRef !== undefined || r.endnoteRef !== undefined || r.commentRef !== undefined,
      )
    ) {
      return paragraph;
    }
    return {
      ...paragraph,
      runs: paragraph.runs.map((run) => {
        if (run.footnoteRef !== undefined) {
          return referenceRun(run, 'footnote', run.footnoteRef);
        }
        if (run.endnoteRef !== undefined) {
          return referenceRun(run, 'endnote', run.endnoteRef);
        }
        if (run.commentRef !== undefined) {
          let n = comments.get(run.commentRef);
          if (n === undefined) {
            n = comments.size + 1;
            comments.set(run.commentRef, n);
          }
          return commentMarkerRun(run, n);
        }
        return run;
      }),
    };
  };

  // `tracked`: the element's lines are placed one by one on the pages (a
  // paragraph of the body, or of a table cell, however deep), so a line
  // brings its notes with it.
  const mapElement = (el: BodyElement, tracked: boolean): BodyElement => {
    if (el.kind === 'paragraph') {
      if (tracked) {
        // A custom mark with no text of its own leaves the page nothing to
        // find its note by: the note follows the body instead.
        for (const r of el.paragraph.runs) {
          if (r.footnoteRef !== undefined && !(r.customMark && r.text === '')) {
            paragraphFootnotes.add(r.footnoteRef);
          }
        }
      }
      return { kind: 'paragraph', paragraph: mapParagraph(el.paragraph) };
    }
    if (el.kind === 'table') {
      return {
        kind: 'table',
        table: {
          ...el.table,
          rows: el.table.rows.map((row) => ({
            ...row,
            cells: row.cells.map((cell) => ({
              ...cell,
              content: cell.content.map((c) => mapElement(c, tracked)),
            })),
          })),
        },
      };
    }
    if (el.kind === 'shape' && el.shape.text) {
      return {
        kind: 'shape',
        shape: {
          ...el.shape,
          text: {
            ...el.shape.text,
            content: el.shape.text.content.map((c) => mapElement(c, false)),
          },
        },
      };
    }
    return el;
  };

  // Cheap pre-check: most documents carry no notes at all.
  const hasRefs = (els: ReadonlyArray<BodyElement>): boolean =>
    els.some((el) => {
      if (el.kind === 'paragraph') {
        return el.paragraph.runs.some(
          (r) =>
            r.footnoteRef !== undefined || r.endnoteRef !== undefined || r.commentRef !== undefined,
        );
      }
      if (el.kind === 'table') {
        return el.table.rows.some((row) => row.cells.some((c) => hasRefs(c.content)));
      }
      if (el.kind === 'shape' && el.shape.text) return hasRefs(el.shape.text.content);
      return false;
    });
  if (!hasRefs(body)) {
    return { body, footnotes, endnotes, labels, comments, deferredFootnotes: [] };
  }

  const ends = sections?.ends ?? [];
  const mapped = body.map((el, idx) => {
    while (section < ends.length - 1 && idx >= ends[section]!) section++;
    return mapElement(el, true);
  });
  const deferredFootnotes = [...footnotes.keys()].filter((id) => !paragraphFootnotes.has(id));
  return { body: mapped, footnotes, endnotes, labels, comments, deferredFootnotes };
}

// Flatten a comment's block content to one plain string (paragraphs joined by
// newlines) — the /Text annotation's pop-up body (CM2b).
function flattenCommentText(content: ReadonlyArray<BodyElement>): string {
  const lines: Array<string> = [];
  const visit = (els: ReadonlyArray<BodyElement>): void => {
    for (const el of els) {
      if (el.kind === 'paragraph') {
        lines.push(el.paragraph.runs.map((r) => r.text).join(''));
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) visit(cell.content);
      }
    }
  };
  visit(content);
  return lines.join('\n').trim();
}

// Map each numbered comment's marker anchor (`comment-${n}`) to its note payload
// for the emitter's /Text annotations (CM2b).
function buildCommentNotes(
  numbers: ReadonlyMap<string, number>,
  comments: ReadonlyMap<string, Comment>,
): Map<string, CommentNote> {
  const out = new Map<string, CommentNote>();
  for (const [id, n] of numbers) {
    const c = comments.get(id);
    if (!c) continue;
    out.set(`comment-${n}`, {
      ...(c.author !== undefined ? { author: c.author } : {}),
      contents: flattenCommentText(c.content),
    });
  }
  return out;
}

// A review comment's after-body entry (E-COMMENTS CM1): its content led by an
// `[n]` marker and the author/date, mirroring how endnotes prepend their number.
// A reply (CM4) is indented by its thread depth and notes the parent it answers;
// a resolved thread is tagged `(resolved)`. The cues stay ASCII so they render
// in any embedded font.
function commentTailBlocks(
  comment: Comment,
  n: number,
  opts?: { parentN?: number; depth?: number; done?: boolean },
): ReadonlyArray<BodyElement> {
  const who = [comment.author, comment.date]
    .filter((s): s is string => s !== undefined && s.length > 0)
    .join(', ');
  const inReplyTo = opts?.parentN !== undefined ? ` (in reply to [${opts.parentN}])` : '';
  const resolved = opts?.done ? ' (resolved)' : '';
  const labelRun: Run = {
    text: who ? `[${n}] ${who}${inReplyTo}${resolved}: ` : `[${n}]${inReplyTo}${resolved} `,
    properties: {},
  };
  // The entry is the destination the in-text marker jumps to (E-COMMENTS CM2).
  const bm = `comment-${n}`;
  const indent = opts?.depth && opts.depth > 0 ? { indentLeft: pt(18 * opts.depth) } : {};
  const first = comment.content[0];
  if (first && first.kind === 'paragraph') {
    return [
      {
        kind: 'paragraph',
        paragraph: {
          ...first.paragraph,
          properties: { ...first.paragraph.properties, ...indent },
          runs: [labelRun, ...first.paragraph.runs],
          bookmarks: [bm, ...(first.paragraph.bookmarks ?? [])],
        },
      },
      ...comment.content.slice(1),
    ];
  }
  return [
    {
      kind: 'paragraph',
      paragraph: { properties: { ...indent }, runs: [labelRun], bookmarks: [bm] },
    },
    ...comment.content,
  ];
}

/** Which of the spaces between two paragraphs `w:contextualSpacing` drops. */
interface ContextualDrop {
  /** The upper paragraph's space after. */
  readonly after: boolean;
  /** The lower paragraph's space before. */
  readonly before: boolean;
}

const KEEP_BOTH: ContextualDrop = { after: false, before: false };

/**
 * §17.3.1.9 `w:contextualSpacing` — which of the spaces between two paragraphs
 * set one under the other go. A paragraph that asks loses its space after when
 * the one below is in the same style, and its space before when the one above
 * is; the other paragraph keeps its own. It is how a list sits together while
 * keeping its distance from the text around it.
 *
 * Measured in Word for Mac on a probe of dash-bulleted items between headings,
 * all of one style, each gap read ±0.8pt: no space between the items, in the
 * body and in a table cell alike (12.65pt line to line, 19.8 after a heading);
 * an asking paragraph's 12pt after gone above a plain one (11.9), a plain
 * one's 12pt before kept under an asking one (23.75); both kept between two
 * styles (19.8). Word also takes a paragraph that names no style to be in the
 * one that is the default (12.7 between such a paragraph and one naming
 * Normal); the readers fold the styles into the body before layout, so that
 * pair still reads as two styles here.
 *
 * @param above The upper paragraph, laid out.
 * @param below The lower one.
 * @returns Which of the two spaces go.
 */
function contextualDrop(above: ParagraphBlock, below: ParagraphBlock): ContextualDrop {
  if (!above.resolved.contextualSpacing && !below.resolved.contextualSpacing) return KEEP_BOTH;
  if (above.source?.properties.styleId !== below.source?.properties.styleId) return KEEP_BOTH;
  return { after: above.resolved.contextualSpacing, before: below.resolved.contextualSpacing };
}

/**
 * §17.3.1.9 — drop the spaces `w:contextualSpacing` takes out between each
 * two paragraphs that stand next to each other in a run of blocks.
 *
 * @param blocks The blocks in order, replaced in place.
 */
function dropContextualSpacing(blocks: Array<LaidOutBlock>): void {
  for (let i = 0; i + 1 < blocks.length; i++) {
    const here = blocks[i]!;
    const next = blocks[i + 1]!;
    if (here.kind !== 'paragraph' || next.kind !== 'paragraph') continue;
    const drop = contextualDrop(here, next);
    if (drop.after) blocks[i] = { ...here, spacingAfterPt: 0 };
    if (drop.before) blocks[i + 1] = { ...next, spacingBeforePt: 0 };
  }
}

/**
 * §17.3.1.24 `w:pBdr` — the box a bordered paragraph's rules make, as Word for
 * Mac sets it (probes fn-bdr pA–pL, Arial 11): the top rule stands where the
 * paragraph begins, under its space before, and the text starts the rule's
 * depth and its `w:space` below it; the bottom rule stands its `w:space` under
 * the text, and the paragraph after starts under it, past the space after.
 * Paragraphs with the same rules and the same indents make one box: the top
 * rule over the first, the bottom one under the last, and between them only
 * the space the paragraphs keep, under the band and between the side rules
 * (pI, pM). A `w:between` rule stands in that space its own `w:space` under
 * the one paragraph and as far over the next (pQ).
 */
interface BorderBox {
  /** The room the top rule and its space take above the text; 0 where the box goes on from above. */
  readonly topPt: number;
  /** The room the bottom rule and its space take below the text; 0 where the box goes on below. */
  readonly bottomPt: number;
  readonly joinsAbove: boolean;
  readonly joinsBelow: boolean;
}

/**
 * A paragraph's sides that are ruled: those with a border whose style draws.
 *
 * @param borders The paragraph's borders.
 * @returns The ruled sides.
 */
function ruledSides(
  borders: CellBorders | undefined,
): Partial<Record<'top' | 'bottom' | 'left' | 'right', Border>> {
  const out: Partial<Record<'top' | 'bottom' | 'left' | 'right', Border>> = {};
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    const edge = borders?.[side];
    if (edge && edge.style !== 'none') out[side] = edge;
  }
  return out;
}

/**
 * Whether two paragraphs make one box of rules (see {@link BorderBox}).
 *
 * @param a The paragraph above.
 * @param b The paragraph below.
 * @returns Whether they share their rules and their indents.
 */
function sameBorderBox(a: ParagraphBlock, b: ParagraphBlock): boolean {
  const ra = ruledSides(a.resolved.borders);
  const rb = ruledSides(b.resolved.borders);
  const between = (p: ParagraphBlock): Border | undefined => {
    const edge = p.resolved.borders?.insideH;
    return edge && edge.style !== 'none' ? edge : undefined;
  };
  // A `w:between` rule alone makes a box too (btw bA: Word draws it between
  // each two paragraphs of the run).
  if (Object.keys(ra).length === 0 && !between(a)) return false;
  const same = (x: Border | undefined, y: Border | undefined): boolean =>
    x === y ||
    (x !== undefined &&
      y !== undefined &&
      x.style === y.style &&
      x.width === y.width &&
      x.spacePt === y.spacePt &&
      (x.colorHex ?? '000000') === (y.colorHex ?? '000000'));
  return (
    (['top', 'bottom', 'left', 'right'] as const).every((side) => same(ra[side], rb[side])) &&
    same(between(a), between(b)) &&
    a.resolved.indentLeft === b.resolved.indentLeft &&
    a.resolved.indentRight === b.resolved.indentRight
  );
}

/**
 * Give each bordered paragraph of a run of blocks the box its rules make (see
 * {@link BorderBox}), its height grown by the room they take.
 *
 * @param blocks The blocks in order, replaced in place.
 */
function boxBorderedParagraphs(blocks: Array<LaidOutBlock>): void {
  for (const [i, box] of borderBoxes(blocks).entries()) {
    const here = blocks[i]!;
    if (!box || here.kind !== 'paragraph') continue;
    blocks[i] = { ...here, heightPt: here.heightPt + box.topPt + box.bottomPt, borderBox: box };
  }
}

/**
 * The box each bordered paragraph of a run of blocks makes (see
 * {@link BorderBox}): in the body, a header or footer, a note, a table cell or
 * a text box alike, as Word for Mac sets them all (probes fn-bdr2 kA–kG,
 * xA–xF, hG–hK).
 *
 * @param blocks The blocks in order; `undefined` for what is not laid out as a block but still parts two paragraphs.
 * @returns Each block's box, `undefined` for one that makes none.
 */
function borderBoxes(
  blocks: ReadonlyArray<LaidOutBlock | undefined>,
): Array<BorderBox | undefined> {
  const room = (edge: Border | undefined): number =>
    edge ? frameRuleDepth(edge) + (edge.spacePt ?? 0) : 0;
  return blocks.map((here, i): BorderBox | undefined => {
    if (here?.kind !== 'paragraph') return undefined;
    const rules = ruledSides(here.resolved.borders);
    const between = here.resolved.borders?.insideH;
    const ruledBetween = between && between.style !== 'none' ? between : undefined;
    // A paragraph ruled only `w:between` is one too: the rule stands between
    // it and the next of the run, its space over and under it, reaching 1.5 pt
    // past the text at each end (btw bA–bD), as in a box with sides (pQ).
    if (Object.keys(rules).length === 0 && !ruledBetween) return undefined;
    const above = blocks[i - 1];
    const below = blocks[i + 1];
    const joinsAbove = above?.kind === 'paragraph' && sameBorderBox(above, here);
    const joinsBelow = below?.kind === 'paragraph' && sameBorderBox(here, below);
    return {
      topPt: joinsAbove ? (ruledBetween?.spacePt ?? 0) : room(rules.top) + ruleShadow(rules.top),
      bottomPt: joinsBelow ? room(ruledBetween) : room(rules.bottom) + ruleShadow(rules.bottom),
      joinsAbove,
      joinsBelow,
    };
  });
}

/**
 * Where a bordered paragraph's box stands in from the room it is set in: its
 * indents, a hanging first line inside it (fn-bdr pN), one indented further
 * not (pO).
 *
 * @param resolved The paragraph's properties.
 * @returns How far the box's sides stand in from the room's left and right.
 */
function boxSides(resolved: ResolvedParagraphProperties): { left: number; right: number } {
  const hang = Math.min(0, resolved.indentFirstLine);
  return {
    left: resolved.indentLeft + (resolved.bidi === true ? 0 : hang),
    right: resolved.indentRight + (resolved.bidi === true ? hang : 0),
  };
}

/**
 * A `w:between` rule under a paragraph whose box goes on below, between the
 * side rules and over the band (fn-bdr pQ), its top at `topYUp`.
 *
 * @param resolved The paragraph's properties.
 * @param rule The between rule.
 * @param left The left of the room the paragraph is set in.
 * @param right Its right.
 * @param topYUp Where the rule's top stands, y-up.
 * @param pageHeight The page's height.
 * @returns The rule: one item, or one a line of a compound pattern's.
 */
function betweenRuleItems(
  resolved: ResolvedParagraphProperties,
  rule: Border,
  left: number,
  right: number,
  topYUp: number,
  pageHeight: number,
): Array<PageItem> {
  const sides = boxSides(resolved);
  const rules = ruledSides(resolved.borders);
  const depth = frameRuleDepth(rule);
  const x0 = left + sides.left - boxRuleOut(rules.left);
  const x1 = right - sides.right + boxRuleOut(rules.right);
  const item = (y: number, size: number, color: string, style?: BorderStyle): PageItem => ({
    type: 'border',
    side: 'top',
    x: pt(x0),
    y: pt(y),
    width: pt(Math.max(0, x1 - x0)),
    height: pt(0),
    borderSizePt: size,
    borderColorHex: color,
    ...(style !== undefined && style !== 'single'
      ? { borderStyle: style, ...paragraphRuleDash(style, size) }
      : {}),
    exactEnds: true,
  });
  const top = pageHeight - topYUp;
  if (rule.strokes) {
    const band = { x0, y0: top, x1: Math.max(x0, x1), y1: top + depth };
    return [strokedRuleItem(rule.strokes, 'top', band, rule.colorHex ?? '000000')];
  }
  if (!rule.parts) return [item(top + depth / 2, depth, rule.colorHex ?? '000000', rule.style)];
  return ruleLines(rule, 'top').map((line) =>
    item(top + line.from + line.width / 2, line.width, line.colorHex),
  );
}

/**
 * A paragraph box's rules cut at the sides of the cell that holds them, as Word
 * for Mac cuts them (fn-bdr2 kA: its PDF clips the box to the cell, and side
 * rules standing 13 pt out from text 5.4 pt in from the cell's edge do not
 * show): a top or bottom rule shortened to the cell, a side rule outside it
 * dropped, and one that stands partly in it narrowed to that part. A dashed or
 * dotted one too (fn-pat mB–mF): its dashes keep their lengths at any width
 * and stop square, so the narrowed rule is the part Word's clip shows. Only a
 * `double` drawn as one item, two strokes a third of its width apart, would
 * change, and none comes here as one (ruleLines parts it).
 *
 * @param items The box's items (see {@link boxPartItems}).
 * @param left The cell's left edge.
 * @param right Its right edge.
 * @returns The items as the cell shows them.
 */
function cutRulesToCell(
  items: ReadonlyArray<PageItem>,
  left: number,
  right: number,
): Array<PageItem> {
  const out: Array<PageItem> = [];
  for (const item of items) {
    if (item.type !== 'border') {
      out.push(item);
      continue;
    }
    if (item.side === 'top' || item.side === 'bottom') {
      const x0 = Math.max(item.x, left);
      const x1 = Math.min(item.x + item.width, right);
      if (x1 > x0) out.push({ ...item, x: pt(x0), width: pt(x1 - x0) });
      continue;
    }
    const half = item.borderSizePt / 2;
    const x0 = Math.max(item.x - half, left);
    const x1 = Math.min(item.x + half, right);
    if (x1 <= x0) continue;
    if (x1 - x0 >= item.borderSizePt - 1e-9 || item.borderStyle === 'double') out.push(item);
    else out.push({ ...item, x: pt((x0 + x1) / 2), borderSizePt: x1 - x0 });
  }
  return out;
}

/**
 * The band and the rules of one part of a bordered paragraph's box (see
 * {@link BorderBox}) outside the body's pages: in a header or footer, a note,
 * a table cell or a text box, which Word for Mac sets as the body (fn-bdr2).
 * The band reaches the rules and the rules stand outside the text, past the
 * text box that holds it (xF); a cell cuts both at its sides (kA, kG; see
 * {@link cutRulesToCell}).
 *
 * @param resolved The paragraph's properties.
 * @param box Its box.
 * @param part Where the part stands: the room it is set in, from `left` to `right`; its top (y-up), above the top rule's room or where the box went on from; the foot of its last line; and whether it holds the paragraph's first and last lines.
 * @param part.left The left of the room the paragraph is set in.
 * @param part.right Its right.
 * @param part.topY Where the part begins, y-up.
 * @param part.textFootY The foot of its last line, y-up.
 * @param part.first Whether it holds the paragraph's first line.
 * @param part.last Whether it holds its last.
 * @param pageHeight The page's height.
 * @param within The band's left and right bounds, where something cuts it.
 * @returns The items, in paint order, and where the part ends (y-up): under its bottom or between rule, where the next paragraph's spacing starts.
 */
function boxPartItems(
  resolved: ResolvedParagraphProperties,
  box: BorderBox,
  part: {
    readonly left: number;
    readonly right: number;
    readonly topY: number;
    readonly textFootY: number;
    readonly first: boolean;
    readonly last: boolean;
  },
  pageHeight: number,
  within?: readonly [number, number],
): { readonly items: Array<PageItem>; readonly endY: number } {
  const rules = ruledSides(resolved.borders);
  const topRule = part.first && !box.joinsAbove ? rules.top : undefined;
  const bottomRule = part.last && !box.joinsBelow ? rules.bottom : undefined;
  const insideH = resolved.borders?.insideH;
  const betweenRule =
    part.last && box.joinsBelow && insideH && insideH.style !== 'none' ? insideH : undefined;
  const sides = boxSides(resolved);
  const items: Array<PageItem> = [];
  let y = part.textFootY - (bottomRule?.spacePt ?? 0) - (betweenRule?.spacePt ?? 0);
  const band = paragraphShadingItem(
    resolved,
    part.left + sides.left,
    part.right - sides.right,
    part.topY - (topRule ? frameRuleDepth(topRule) + ruleShadow(topRule) : 0),
    y,
    pageHeight,
    within,
    boxShadeReach(resolved.borders),
  );
  if (band) items.push(band);
  if (bottomRule) y -= frameRuleDepth(bottomRule);
  if (betweenRule) {
    items.push(...betweenRuleItems(resolved, betweenRule, part.left, part.right, y, pageHeight));
    y -= frameRuleDepth(betweenRule);
  }
  items.push(
    ...frameChromeItems(
      {
        rules: {
          ...(topRule ? { top: topRule } : {}),
          ...(bottomRule ? { bottom: bottomRule } : {}),
          ...(rules.left ? { left: rules.left } : {}),
          ...(rules.right ? { right: rules.right } : {}),
        },
      },
      part.left + sides.left,
      y,
      Math.max(0, part.right - part.left - sides.left - sides.right),
      part.topY - ruleShadow(topRule) - y,
      pageHeight,
      true,
    ),
  );
  return { items, endY: y - ruleShadow(bottomRule) };
}

/**
 * How far past the text a bordered paragraph's shading reaches on each side,
 * as Word for Mac paints it: 1.5 pt and the RIGHT rule's `w:space`, each cut to
 * whole dots (boxRuleOut), on a ruled side, whichever side that is (fn-bdr
 * pK: ruled 6 pt off on the left and 12 on the right, the band runs 13.44 pt
 * past the text on both, under and past its left rule), and 1.44 pt on a side
 * with no rule (pE, pF) — as a ruled frame's (see {@link frameChrome}).
 *
 * @param borders The paragraph's borders.
 * @returns The reach on the left and on the right.
 */
function boxShadeReach(borders: CellBorders | undefined): { left: number; right: number } {
  const { left, right } = ruledSides(borders);
  const ruledOut = boxRuleOut(right);
  return {
    left: left ? ruledOut : wholeDots(PARAGRAPH_SHADE_OUT_PT),
    right: right ? ruledOut : wholeDots(PARAGRAPH_SHADE_OUT_PT),
  };
}

// A footnote on its way to the foot of a page: its id, its place in the
// count, and its layout at the section's width.
interface PageNote {
  readonly id: string;
  readonly n: number;
  readonly blocks: ReadonlyArray<LaidOutBlock>;
  readonly heightPt: number;
}

// What pagination needs to place footnotes: per-id content, numbers, and a
// per-section lazily-cached layout of each note at that section's width.
interface NotePlan {
  readonly numbers: ReadonlyMap<string, number>;
  /** A note laid out at a column's width: the band stands under each column. */
  readonly layout: (
    ctx: SectionRenderCtx,
    id: string,
    width: number,
  ) => { blocks: ReadonlyArray<LaidOutBlock>; heightPt: number } | undefined;
  /** The band's separator of a kind, laid out at a column's width. */
  readonly separator: (
    ctx: SectionRenderCtx,
    kind: NoteSeparatorKind,
    width: number,
  ) => SeparatorLayout;
}

/**
 * §17.11.11 — a separator as the band sets it: its paragraphs, the height they
 * take above the notes, and the rule each separator mark draws.
 */
interface SeparatorLayout {
  readonly blocks: ReadonlyArray<LaidOutBlock>;
  readonly heightPt: number;
  /** Whether the paragraphs hold anything to draw besides the rules. */
  readonly drawn: boolean;
  /**
   * Each rule: x from the column's left, its top from the band's top (y down),
   * in points; the block whose first line draws it, and its top from that line's.
   */
  readonly rules: ReadonlyArray<
    ParagraphRule & {
      readonly top: number;
      readonly block: number;
    }
  >;
}

/**
 * §17.11.11 — the notes after the body: the blocks their separator takes from
 * `start`, the notes' from `first` up to `end`, and the continuation separator
 * each page they go on to opens with.
 */
interface NoteTail {
  /** The separator's first block. */
  readonly start: number;
  /** The first note's first block. */
  readonly first: number;
  readonly end: number;
  readonly lead: SeparatorLayout;
}

/**
 * §17.11.23 — a rule a paragraph's first line draws: a separator mark's. Where
 * the separator flows with the text (the endnotes' after the body), its
 * paragraph carries the rule.
 */
interface ParagraphRule {
  /** From the column's left, in points. */
  readonly x: number;
  /** The rule's top below the top of the line, in points. */
  readonly dy: number;
  readonly width: number;
  readonly thickness: number;
  readonly colorHex: string;
}

// §17.11.23 — the separator's rule as Word draws it, in ems of the separator
// character's size: as thick as the face's strikeout and standing where it
// does. Measured in Word for Mac, Arial at 8, 11, 20 and 24 pt and Times New
// Roman at 12: 0.05 em thick (0.48, 0.96 and 1.2 pt on its 1/300 in grid), its
// middle 0.235 em above the baseline.
const SEPARATOR_RULE_EM = 0.05;
const SEPARATOR_RULE_RISE_EM = 0.235;
/** Word's grid for the rule's weight: 1/300 in, in points. */
const SEPARATOR_RULE_GRID_PT = 0.24;

/**
 * §17.11.11 — Word's own separators, for a document that brings none: a
 * paragraph of the default font, single-spaced and with no space around it,
 * holding the rule.
 *
 * @returns Both kinds, as body content.
 */
function builtInNoteSeparators(): ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>> {
  const one = (kind: NoteSeparatorKind): ReadonlyArray<BodyElement> => [
    {
      kind: 'paragraph',
      paragraph: {
        properties: {
          spacingBefore: pt(0),
          spacingAfter: pt(0),
          spacingLine: pt(12),
          spacingLineRule: 'auto',
        },
        runs: [{ text: '', properties: {}, noteSeparator: kind }],
      },
    },
  ];
  return new Map([
    ['separator', one('separator')],
    ['continuationSeparator', one('continuationSeparator')],
  ]);
}

/**
 * §17.11.11 — lay a separator out as Word sets it: as paragraphs of their own,
 * the separator mark a character of its run's font, so the band opens one line
 * of that font (and whatever space the paragraphs ask for) above the notes.
 * Measured in Word for Mac, a separator of Arial 11 stands 12.65 pt, one of
 * 24 pt 27.6 whether the mark's run or the paragraph mark is 24 pt, one with
 * 12 pt before and 6 after 30.65, one with no mark at all a line with no rule;
 * the short rule is 144 pt long, the continuation's as wide as the column.
 *
 * @param content  The separator's paragraphs.
 * @param kind     Which separator it is.
 * @param width    The width of the band.
 * @param layout   Lays one element out at that width.
 * @param resolve  Resolves a run's properties in its paragraph.
 * @param collapse Whether paragraph spacing stacks as Word stacks it.
 * @returns The blocks, their height and the rules.
 */
function layoutSeparator(
  content: ReadonlyArray<BodyElement>,
  kind: NoteSeparatorKind,
  width: number,
  layout: (el: BodyElement) => LaidOutBlock,
  resolve: (run: RunProperties, paragraph: ParagraphProperties) => ResolvedRunProperties,
  collapse: boolean,
): SeparatorLayout {
  let drawn = false;
  // Each paragraph's separator mark, resolved: its size and colour are the rule's.
  const marks: Array<ResolvedRunProperties | undefined> = [];
  // Whether the mark ends a line of text: the rule then starts where the text
  // does not (Word for Mac: "SEP" before the mark, the rule 144 pt from its
  // end; "CONT" before the continuation's, the rule from there to the margin).
  const afterText: Array<boolean> = [];
  const prepared = content.map((el): BodyElement => {
    if (el.kind !== 'paragraph') {
      drawn = true;
      marks.push(undefined);
      afterText.push(false);
      return el;
    }
    const { properties, runs } = el.paragraph;
    const sep = runs.find((r) => r.noteSeparator !== undefined);
    marks.push(sep ? resolve(sep.properties, properties) : undefined);
    const at = sep ? runs.indexOf(sep) : -1;
    afterText.push(
      at > 0 &&
        runs.slice(0, at).some((r) => r.text !== '') &&
        runs.slice(at + 1).every((r) => r.text === '' && !r.inlineImage),
    );
    const rest = runs.filter((r) => r.noteSeparator === undefined);
    if (rest.some((r) => r.text.trim() !== '' || r.inlineImage)) drawn = true;
    if (!sep || rest.some((r) => r.text !== '' || r.inlineImage)) {
      return { ...el, paragraph: { ...el.paragraph, runs: rest } };
    }
    // A paragraph of the mark alone stands one line of whichever is larger,
    // the mark's run or the paragraph mark: an empty paragraph of that mark.
    const markOwn = resolve(properties.runProperties ?? {}, properties);
    const larger =
      resolve(sep.properties, properties).fontSizePt > markOwn.fontSizePt
        ? sep.properties
        : (properties.runProperties ?? {});
    return {
      ...el,
      paragraph: {
        ...el.paragraph,
        properties: { ...properties, runProperties: larger },
        runs: [],
      },
    };
  });
  const blocks = prepared.map(layout);
  const spacing = new SpacingStack(collapse);
  const rules: Array<SeparatorLayout['rules'][number]> = [];
  let top = 0;
  for (const [i, b] of blocks.entries()) {
    if (b.kind !== 'paragraph') continue;
    top += spacing.open(b.spacingBeforePt);
    const line = b.lines[0];
    const mark = marks[i];
    if (mark && line) {
      const p = b.resolved;
      const size = mark.fontSizePt;
      const baseline = top + computeLineHeight(line, p) - lineBaselineOffset(line, p);
      const thickness = Math.max(
        SEPARATOR_RULE_GRID_PT,
        Math.round((size * SEPARATOR_RULE_EM) / SEPARATOR_RULE_GRID_PT) * SEPARATOR_RULE_GRID_PT,
      );
      const long = kind === 'continuationSeparator';
      const shift = afterText[i] && !p.bidi ? line.contentWidthPt : 0;
      const length = long
        ? Math.max(0, width - p.indentLeft - p.indentRight - shift)
        : Math.min(FOOTNOTE_RULE_WIDTH, width);
      const ruleTop = baseline - size * SEPARATOR_RULE_RISE_EM - thickness / 2;
      rules.push({
        x:
          (long ? p.indentLeft : p.bidi ? width - p.indentRight - length : lineLeftPt(p, true)) +
          shift,
        top: ruleTop,
        dy: ruleTop - top,
        block: i,
        width: length,
        thickness,
        colorHex: mark.colorHex,
      });
    }
    top += b.heightPt + b.spacingAfterPt;
    spacing.close(b.spacingAfterPt);
  }
  return { blocks, heightPt: top, drawn, rules };
}

/**
 * Where a note may be cut between pages: the height of the part above the cut,
 * the blocks it holds whole, and the lines it takes of the next. Word carries
 * what does not fit of a note to the next page, line by line, and keeps a
 * widow-controlled paragraph's first and last two lines together: measured in
 * Word for Mac, a note of three lines under widow control stays whole, one of
 * five breaks three and two, one without breaks after its first line.
 */
/**
 * §17.11 — what one pass of the pagination tells the next where the footnote
 * band runs across a page of columns (compatibility mode 15). Word lays such a
 * page out again when a note referred to in a later column needs room the
 * earlier columns hold; a greedy pass cannot, so it records the band height
 * it wanted, and the next pass reserves it from the page's top. A note whose
 * reference then no longer lands on the page is the case Word settles by
 * starting a page at the line that refers to it, the page before left
 * without the band (Word for Mac: a note of eight lines referred to on the
 * 46th line of the second column).
 */
interface NoteFit {
  /** The room to reserve for the band from each page's top, by page index. */
  readonly floors: Map<number, number>;
  /** The notes whose referring line begins a page. */
  readonly breakBefore: Set<string>;
  /** The notes each page's floor was reserved for. */
  readonly asked: Map<number, ReadonlyArray<string>>;
  /** Out: by page index, the band height wanted and the notes that wanted it. */
  readonly wants: Map<number, { readonly heightPt: number; readonly ids: ReadonlyArray<string> }>;
  /** Out: the page each note was placed on. */
  readonly placedOn: Map<string, number>;
  /** Out: each page's band height. */
  readonly bands: Map<number, number>;
}

/**
 * A continuous section of `body`'s page for the notes after it (see
 * `notesApart` in {@link layoutStyledDocument}): its page, its bands and its
 * numbering go on as they are.
 *
 * @param body     The body's last section.
 * @param endIndex One past its last block.
 * @param columns  Whether it keeps the body's columns.
 * @returns The section.
 */
function notesSection(
  body: SectionRenderCtx,
  endIndex: number,
  columns: boolean,
): SectionRenderCtx {
  const {
    pageNumberStart: _start,
    lineNumbering: _lines,
    columns: _columns,
    ...properties
  } = body.properties;
  const { columns: own, ...rest } = body;
  return {
    ...rest,
    endIndex,
    properties: {
      ...properties,
      ...(columns && _columns ? { columns: _columns } : {}),
      sectionStart: 'continuous',
    },
    ...(columns && own ? { columns: own, endsBalanced: true } : {}),
    continuous: true,
  };
}

/** How many times the pagination may run again for the band's room (see {@link NoteFit}). */
const NOTE_FIT_PASSES = 6;

/**
 * §17.3.1.11 — text frames anchored to the text, pinned where an earlier pass
 * of the pagination set them. Such a frame stands where the flow has reached
 * when its paragraph comes, plus its `w:y`, and takes no room in the flow; and
 * every line within its `w:vSpace` of it is set around it — beside it, or below
 * it where nothing may stand beside — the lines set before it included. Word
 * for Mac, probes fn-fr fL, fn-fr6 gA–gF and fn-fr8 nA–nG (Arial 11): after a
 * paragraph, a frame 288 tw off the text stands where the paragraph ended, and
 * that paragraph's lines within 14.4 pt above it run beside it (fL) or go on
 * below it (gB, notBeside), the frame staying put. Two notBeside frames in a
 * row stand at the same place (gC, gD, nB), unless the lines they push down
 * come between them: after an empty paragraph, the second frame stands below
 * the line the first pushed down, and that line goes on below the second
 * (nA, tdf105035_framePrB's title and authors). A pass learns which frames
 * stood where lines already set reach into them (`wants`); the next pins the
 * first of them there, its room claimed from its page's top, and sets the
 * rest again.
 */
interface FramePins {
  /** Each pinned frame's page, top (y-up) and the room it claims there. */
  readonly pinned: Map<LaidOutBlock, FramePin>;
  /** The frames this pass set where lines set before them reach, in order. */
  readonly wants: Array<FramePin & { readonly block: LaidOutBlock }>;
}

/** Where a text frame was pinned (see {@link FramePins}). */
interface FramePin {
  readonly page: number;
  readonly topYUp: number;
  readonly room: PageAssembler['exclusions'][number];
}

/**
 * Whether the float is a text frame anchored to the text (§17.3.1.11
 * `w:vAnchor="text"`), not a drop cap: one that stands where the flow has
 * reached (see {@link FramePins}).
 *
 * @param f The float.
 * @returns Whether it is.
 */
function textAnchored(f: FloatAnchor): boolean {
  return f.textFrame === true && !f.dropCap && f.posV?.relativeFrom === 'paragraph';
}

/** How many frames the pagination may run again to pin (see {@link FramePins}). */
const FRAME_PIN_PASSES = 8;

/**
 * Pin the first frame a pass set where lines already set reach (see
 * {@link FramePins}), and clear what the pass reported.
 *
 * @param pins The pins, after a pass.
 * @returns Whether a frame was pinned: whether another pass is needed.
 */
function settleFramePins(pins: FramePins): boolean {
  const next = pins.wants.find((w) => !pins.pinned.has(w.block));
  pins.wants.length = 0;
  if (!next) return false;
  pins.pinned.set(next.block, { page: next.page, topYUp: next.topYUp, room: next.room });
  return true;
}

/**
 * Learn from a pass what the next must reserve (see {@link NoteFit}), and
 * clear what the pass reported.
 *
 * @param fit The fit, after a pass.
 * @returns Whether anything changed: whether another pass is needed.
 */
function settleNoteFit(fit: NoteFit): boolean {
  let changed = false;
  // A page whose band wanted more than its earlier columns left: the next
  // pass reserves it from the page's top.
  for (const [page, want] of fit.wants) {
    if (want.heightPt <= (fit.floors.get(page) ?? 0) + 0.01) continue;
    fit.floors.set(page, want.heightPt);
    fit.asked.set(page, want.ids);
    changed = true;
  }
  // A page reserved for a band it no longer holds: the notes it was reserved
  // for went on to a later page. Word gives the page its room back and starts
  // the next at the line that refers to the first of them.
  for (const [page, floor] of fit.floors) {
    const band = fit.bands.get(page) ?? 0;
    if (fit.wants.has(page) || floor <= band + 0.01) continue;
    const gone = (fit.asked.get(page) ?? []).find((id) => fit.placedOn.get(id) !== page);
    if (gone !== undefined) fit.breakBefore.add(gone);
    fit.floors.set(page, band);
    fit.asked.delete(page);
    changed = true;
  }
  fit.wants.clear();
  fit.placedOn.clear();
  fit.bands.clear();
  return changed;
}

interface NoteCut {
  readonly heightPt: number;
  readonly whole: number;
  readonly lines: number;
}

/**
 * Every place `blocks` may be cut, top to bottom, the last the whole note.
 *
 * @param blocks   The note's blocks.
 * @param collapse Whether paragraph spacing stacks as Word stacks it.
 * @returns The cuts.
 */
function noteCutsOf(
  blocks: ReadonlyArray<LaidOutBlock>,
  collapse: boolean,
): ReadonlyArray<NoteCut> {
  const cuts: Array<NoteCut> = [];
  const spacing = new SpacingStack(collapse);
  let top = 0;
  for (const [i, b] of blocks.entries()) {
    // As the note's height counts them: a block other than a paragraph takes
    // no room in the band.
    if (b.kind !== 'paragraph') {
      cuts.push({ heightPt: top, whole: i + 1, lines: 0 });
      continue;
    }
    top += spacing.open(b.spacingBeforePt);
    const p = b.resolved;
    const n = b.lines.length;
    const heights = b.lines.map((line) => computeLineHeight(line, p));
    // Whatever the block's height holds beyond its lines sits with the last.
    const extra = b.heightPt - heights.reduce((sum, h) => sum + h, 0);
    for (let k = 1; k < n; k++) {
      top += heights[k - 1]!;
      const allowed = !p.keepLines && (!p.widowControl || (k >= 2 && n - k >= 2));
      if (allowed) cuts.push({ heightPt: top, whole: i, lines: k });
    }
    top += (heights[n - 1] ?? 0) + extra + b.spacingAfterPt;
    spacing.close(b.spacingAfterPt);
    cuts.push({ heightPt: top, whole: i + 1, lines: 0 });
  }
  return cuts;
}

/**
 * The lines `[from, to)` of a paragraph block, as a block of its own: the space
 * before stays with the first line and the space after with the last.
 *
 * @param b    The paragraph block.
 * @param from The first line taken.
 * @param to   One past the last.
 * @returns The block.
 */
function paragraphLines(b: ParagraphBlock, from: number, to: number): ParagraphBlock {
  const lines = b.lines.slice(from, to);
  const whole = from === 0 && to === b.lines.length;
  return whole
    ? b
    : {
        ...b,
        lines,
        heightPt: lines.reduce((sum, line) => sum + computeLineHeight(line, b.resolved), 0),
        spacingBeforePt: from === 0 ? b.spacingBeforePt : 0,
        spacingAfterPt: to === b.lines.length ? b.spacingAfterPt : 0,
      };
}

/**
 * `note` cut at `cut`: the part above, and what is left of it for the next
 * page, if anything.
 *
 * @param note The note.
 * @param cut  One of its cuts.
 * @returns The two parts.
 */
function splitNote(note: PageNote, cut: NoteCut): readonly [PageNote, PageNote | undefined] {
  const blocks = note.blocks;
  const next = blocks[cut.whole];
  if (cut.lines === 0 && cut.whole >= blocks.length) return [note, undefined];
  const head = blocks.slice(0, cut.whole);
  const tail = blocks.slice(cut.whole + (cut.lines > 0 ? 1 : 0));
  if (cut.lines > 0 && next?.kind === 'paragraph') {
    head.push(paragraphLines(next, 0, cut.lines));
    tail.unshift(paragraphLines(next, cut.lines, next.lines.length));
  }
  return [
    { ...note, blocks: head, heightPt: cut.heightPt },
    { ...note, blocks: tail, heightPt: Math.max(0, note.heightPt - cut.heightPt) },
  ];
}

/**
 * §17.3.2.6 — a Word document's automatic text colour, chosen as Word chooses
 * it (white over a dark background; see `resolveAutoTextColors`) in the body,
 * the header and footer bands and the notes. Drawn black whatever was behind
 * it, issue #137's header cell — words naming no colour on 25397D — could not
 * be read. Other sources state their colours, and are left as they are.
 *
 * @param body    The document body.
 * @param options The render options, carrying the bands and the notes.
 * @returns The body and options to lay out.
 */
function withAutoTextColors(
  body: ReadonlyArray<BodyElement>,
  options: StyledRenderOptions,
): { body: ReadonlyArray<BodyElement>; options: StyledRenderOptions } {
  if (options.typesetBy !== 'word') return { body, options };
  const each = <TKey extends string>(bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>) =>
    resolveAutoTextColorsOfEach(bodies, options.styles);
  return {
    body: resolveAutoTextColors(body, options.styles),
    options: {
      ...options,
      ...(options.headersFooters ? { headersFooters: each(options.headersFooters) } : {}),
      ...(options.footnotes ? { footnotes: each(options.footnotes) } : {}),
      ...(options.footnoteSeparators
        ? { footnoteSeparators: each(options.footnoteSeparators) }
        : {}),
      ...(options.endnotes ? { endnotes: each(options.endnotes) } : {}),
      ...(options.endnoteSeparators ? { endnoteSeparators: each(options.endnoteSeparators) } : {}),
    },
  };
}

/**
 * §17.3.2.26 — under layoutProfile 'word', a Word document's text in a slot no
 * layer of its cascade names a font for is set in Times New Roman, and text no
 * layer states a size for in 10 pt (§17.3.2.38), as Word sets it (see
 * `withWordDefaultFont`), in the body, the header and footer bands, the notes
 * and the comments. PT-1755's contract states its size and no font, and drawn
 * in the sans default it ran a line longer than Word's. The sans default stays
 * the face for a character the run's own face lacks. A font neither the
 * document, a font provider nor Word has a face for is set in the face Word
 * substitutes for it, by the document's font table (§17.8.3, see
 * `wordSubstituteFont`): a Latin roman one in Cambria, any other in Calibri,
 * an East Asian one in a face of its script; and a symbol font is drawn as
 * boxes (`wordBoxFace`). The run a section prints its line numbers as is
 * filled the same way. A package that leaves a half of `w:docDefaults` out is
 * set in Word's template's defaults for it instead (§17.7.5, see
 * `StyleSheet.wordTemplate`): 12 pt in the theme's minor font, 8 pt after its
 * paragraphs and lines of 278/240.
 *
 * @param body    The document body.
 * @param options The render options, carrying the bands, the notes and the comments.
 * @returns The body and options to lay out.
 */
function withWordDefaultFonts(
  body: ReadonlyArray<BodyElement>,
  options: StyledRenderOptions,
): { body: ReadonlyArray<BodyElement>; options: StyledRenderOptions } {
  if (options.typesetBy !== 'word') return { body, options };
  if (options.layoutProfile !== 'word') return withSymbolCodes(body, options);
  const substitute = wordFontSubstitute(
    options.fontTable,
    (name) => options.embeddedFonts?.has(name) === true,
  );
  const boxFace = wordBoxFaces(
    options.fontTable,
    (name) => options.embeddedFonts?.has(name) === true,
  );
  const template = options.wordTemplate;
  const each = <TKey extends string>(bodies: ReadonlyMap<TKey, ReadonlyArray<BodyElement>>) =>
    withWordDefaultFontOfEach(bodies, substitute, boxFace, template);
  // Word's own separator, where the document brings none, is Word text too,
  // in its own spacing whatever the package's defaults.
  const separators = <TKey extends NoteSeparatorKind>(
    own: ReadonlyMap<TKey, ReadonlyArray<BodyElement>> | undefined,
  ) =>
    own
      ? withWordDefaultFontOfEach(own, substitute, undefined, template)
      : withWordDefaultFontOfEach(builtInNoteSeparators(), substitute);
  return {
    body: withWordDefaultFont(body, substitute, boxFace, template),
    options: {
      ...options,
      ...(boxFace ? { wordBoxFace: boxFace } : {}),
      // §17.6.8 — and the run a section prints its line numbers as.
      ...(options.section
        ? { section: withLineNumberFont(options.section, substitute, template) }
        : {}),
      ...(options.sections
        ? {
            sections: options.sections.map((sec) => {
              const properties = withLineNumberFont(sec.properties, substitute, template);
              return properties === sec.properties ? sec : { ...sec, properties };
            }),
          }
        : {}),
      ...(options.headersFooters ? { headersFooters: each(options.headersFooters) } : {}),
      ...(options.footnotes ? { footnotes: each(options.footnotes) } : {}),
      ...(options.endnotes ? { endnotes: each(options.endnotes) } : {}),
      ...(options.comments
        ? {
            comments: withWordDefaultFontInComments(
              options.comments,
              substitute,
              boxFace,
              template,
            ),
          }
        : {}),
      ...(options.footnotes ? { footnoteSeparators: separators(options.footnoteSeparators) } : {}),
      ...(options.endnotes ? { endnoteSeparators: separators(options.endnoteSeparators) } : {}),
    },
  };
}

/**
 * Under a profile other than `'word'`, a Word document with a symbol font's
 * own codes read through its table, where they stand in a symbol font Word
 * has (see `withSymbolCodesRead`), in the body, the bands, the notes and the
 * comments: tdf129912's footnote U+F0A7 in Symbol is ♣, as under `'word'` and
 * as a `w:sym` of it is read.
 *
 * @param body    The document body.
 * @param options The render options, carrying the bands, the notes and the comments.
 * @returns The body and options to lay out.
 */
function withSymbolCodes(
  body: ReadonlyArray<BodyElement>,
  options: StyledRenderOptions,
): { body: ReadonlyArray<BodyElement>; options: StyledRenderOptions } {
  return {
    body: withSymbolCodesRead(body),
    options: {
      ...options,
      ...(options.headersFooters
        ? { headersFooters: withSymbolCodesReadOfEach(options.headersFooters) }
        : {}),
      ...(options.footnotes ? { footnotes: withSymbolCodesReadOfEach(options.footnotes) } : {}),
      ...(options.endnotes ? { endnotes: withSymbolCodesReadOfEach(options.endnotes) } : {}),
      ...(options.comments ? { comments: withSymbolCodesReadInComments(options.comments) } : {}),
      ...(options.footnoteSeparators
        ? { footnoteSeparators: withSymbolCodesReadOfEach(options.footnoteSeparators) }
        : {}),
      ...(options.endnoteSeparators
        ? { endnoteSeparators: withSymbolCodesReadOfEach(options.endnoteSeparators) }
        : {}),
    },
  };
}

/**
 * The section with the run its line numbers print as given Word's default
 * font and size where it names none (see `withWordDefaultFontOfRun`).
 *
 * @param properties The section's properties.
 * @param substitute The face for a name no face is had for.
 * @param template   Word's template defaults for the package, if it needs any.
 * @returns The properties; the same object when nothing changed.
 */
function withLineNumberFont(
  properties: SectionProperties,
  substitute: WordFontSubstitute | undefined,
  template?: WordTemplateDefaults,
): SectionProperties {
  const numbering = properties.lineNumbering;
  const run = numbering?.runProperties;
  if (!numbering || !run) return properties;
  const filled = withWordDefaultFontOfRun(run, substitute, template);
  return filled === run
    ? properties
    : { ...properties, lineNumbering: { ...numbering, runProperties: filled } };
}

/** The characters a line number is written in. */
const LINE_NUMBER_DIGITS = '0123456789';

/**
 * §17.6.8 — the face and run a section's line numbers are printed in under
 * `'word'`: the run its "line number" style gives (see `resolveLineNumberRun`),
 * whatever the line it numbers is set in. `undefined` under any other profile,
 * or for a section whose reader left no such run, where the number takes the
 * face and size of the line's first word.
 *
 * @param options    The render options.
 * @param properties The section's properties.
 * @returns The run and the face drawing its digits.
 */
function lineNumberFace(
  options: StyledRenderOptions,
  properties: SectionProperties | undefined,
): { readonly run: ResolvedRunProperties; readonly face: KeyedFace } | undefined {
  const own = properties?.lineNumbering?.runProperties;
  if (options.layoutProfile !== 'word' || own === undefined) return undefined;
  const run = resolveRunProperties(own, {}, options.styles);
  const primary = runFontKeyAndParsed(options, run.fontFamily.ascii, run.bold, run.italic);
  const face = runFaces(options, run, primary, LINE_NUMBER_DIGITS)(0x30);
  return { run, face };
}

/**
 * How many times a document whose text holds page fields is laid out at most.
 * One is enough where each field's stored result is right, and two where the
 * numbers worked out leave the pages as they were; a number a digit longer can
 * move a line, and with it another field, on to the next page.
 */
const PAGE_FIELD_PASSES = 4;

/** A page field of the text, or of a note: its run and what says where it stands. */
interface PlacedField {
  readonly run: Run;
  readonly paragraph: Paragraph;
  /** The section it stands in, or a note's reference does, by index. */
  readonly section: number;
  /** Whose place is its own: its run's, or its note's reference's. */
  readonly placeId: number;
}

/**
 * Layout phase (the FlowDoc→PageDoc transform of ir-design §7): body →
 * positioned pages (PageItems), font/image resources, logical structure (see
 * {@link layoutOnce}), the page fields of the text printing the numbers of the
 * pages they come to stand on.
 *
 * Those are known only when the pages are made: the document is laid out with
 * the results its fields store, and again with the numbers they turned out to
 * print where any is another, until none is, {@link PAGE_FIELD_PASSES} times at
 * most. A document with no such field is laid out once.
 *
 * @param documentBody    The document body the section model partitions.
 * @param documentOptions The resolved fonts, styles, section model, and PDF-output toggles.
 * @returns The positioned pages plus the PDF-only {@link PdfLayoutAux} companion.
 */
export function layoutStyledDocument(
  documentBody: ReadonlyArray<BodyElement>,
  documentOptions: StyledRenderOptions,
): LaidOutPdfDocument {
  // §17.3.2.41 — hidden text goes before anything is measured or numbered.
  const { body, parts } = documentWithoutHiddenText(
    documentBody,
    documentOptions,
    hiddenTextRules(documentOptions),
  );
  return layoutShownDocument(body, parts);
}

/** {@link layoutStyledDocument} of a document with nothing hidden left in it. */
function layoutShownDocument(
  documentBody: ReadonlyArray<BodyElement>,
  documentOptions: StyledRenderOptions,
): LaidOutPdfDocument {
  const sections = resolveSectionList(documentBody, documentOptions);
  const { fields, body, footnotes, endnotes } = placedPageFields(
    documentBody,
    sections,
    documentOptions,
  );
  if (fields.length === 0) return layoutOnce(documentBody, documentOptions);
  // A field that stores no result still has a place, which text of its own finds.
  let texts = fields.map(({ run }) => (run.text === '' ? '1' : run.text));
  for (let pass = 1; ; pass++) {
    const printed = texts;
    let at = 0;
    const withTexts = (content: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> =>
      mapRuns(content, (run) =>
        printsPageField(run, documentOptions) && run.fieldLocked !== true
          ? { ...run, text: printed[at++]! }
          : run,
      );
    const notesWithTexts = (
      notes: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
    ): ReadonlyMap<string, ReadonlyArray<BodyElement>> =>
      new Map([...notes].map(([id, content]) => [id, withTexts(content)]));
    const losses: Array<Loss> = [];
    // In the order the fields were read in: the body, footnotes, endnotes.
    const laid = layoutOnce(withTexts(body), {
      ...documentOptions,
      ...(footnotes ? { footnotes: notesWithTexts(footnotes) } : {}),
      ...(endnotes ? { endnotes: notesWithTexts(endnotes) } : {}),
      ...(documentOptions.losses ? { losses } : {}),
    });
    const pageOf = pagesOfPlaces(laid.pages);
    texts = fields.map(({ run, paragraph, section, placeId }, i) => {
      const page = pageOf.get(placeId);
      return page === undefined
        ? printed[i]!
        : printedPageField(
            run,
            paragraph,
            placeOnPage(laid.pages, page, section, sections),
            documentOptions,
          );
    });
    if (pass === PAGE_FIELD_PASSES || texts.every((text, i) => text === printed[i])) {
      documentOptions.losses?.push(...losses);
      return laid;
    }
  }
}

/**
 * The page fields of a document's text and notes, in reading order, each with
 * what says where it stands: a field of the text its own run, a note's the
 * reference to the note, for the fields of an endnote print the page of its
 * reference and not the one the note is printed on (our probe pg1, 22.12).
 * Locked ones print what they store, and are left out.
 *
 * @param documentBody The document's body.
 * @param sections     Its sections.
 * @param options      The layout's options, with the notes.
 * @returns The fields, and the body and notes whose runs ask for their places.
 */
function placedPageFields(
  documentBody: ReadonlyArray<BodyElement>,
  sections: ReadonlyArray<Section>,
  options: StyledRenderOptions,
): {
  readonly fields: ReadonlyArray<PlacedField>;
  readonly body: ReadonlyArray<BodyElement>;
  readonly footnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly endnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
} {
  const fields: Array<PlacedField> = [];
  const { footnotes, endnotes } = options;
  const holding = (
    notes: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  ): ReadonlySet<string> =>
    new Set([...(notes ?? [])].flatMap(([id, content]) => (hasPageField(content) ? [id] : [])));
  const held = { footnote: holding(footnotes), endnote: holding(endnotes) };
  if (held.footnote.size === 0 && held.endnote.size === 0 && !hasPageField(documentBody)) {
    return { fields, body: documentBody };
  }
  const references = new Map<string, { readonly placeId: number; readonly section: number }>();
  let places = 0;
  let section = 0;
  const body = documentBody.map((el, idx) => {
    while (section < sections.length - 1 && idx >= sections[section]!.endIndex) section++;
    return mapRuns([el], (run, paragraph) => {
      if (printsPageField(run, options) && run.fieldLocked !== true) {
        const placeId = places++;
        fields.push({ run, paragraph, section, placeId });
        return { ...run, placeId };
      }
      const note =
        run.footnoteRef !== undefined && held.footnote.has(run.footnoteRef)
          ? `footnote ${run.footnoteRef}`
          : run.endnoteRef !== undefined && held.endnote.has(run.endnoteRef)
            ? `endnote ${run.endnoteRef}`
            : undefined;
      if (note === undefined || references.has(note)) return run;
      const placeId = places++;
      references.set(note, { placeId, section });
      return { ...run, placeId };
    })[0]!;
  });
  for (const [kind, notes] of [
    ['footnote', footnotes],
    ['endnote', endnotes],
  ] as const) {
    for (const [id, content] of notes ?? []) {
      // A note no text refers to is printed nowhere: its fields have no place.
      const reference = references.get(`${kind} ${id}`) ?? { placeId: -1, section: 0 };
      mapRuns(content, (run, paragraph) => {
        if (printsPageField(run, options) && run.fieldLocked !== true) {
          fields.push({ run, paragraph, ...reference });
        }
        return run;
      });
    }
  }
  return { fields, body, ...(footnotes ? { footnotes } : {}), ...(endnotes ? { endnotes } : {}) };
}

/**
 * The page each wanted place (see `Run.placeId`) was laid on, by its index: the
 * first of them for a table's heading row, whose every repeat prints the number
 * its first one does, as in Word (our probe pg4, 22.12).
 */
function pagesOfPlaces(pages: ReadonlyArray<LaidOutPage>): ReadonlyMap<number, number> {
  const out = new Map<number, number>();
  pages.forEach((page, idx) => {
    for (const item of page.commands) {
      if (item.type !== 'line') continue;
      for (const token of item.line.tokens) {
        if (token.kind !== 'text' || token.placeId === undefined) continue;
        if (!out.has(token.placeId)) out.set(token.placeId, idx);
      }
    }
  });
  return out;
}

/**
 * One layout of a document as it stands, its page fields' texts included.
 * Drives the whole pass — numbering and note numbering, per-section geometry,
 * per-block layout, the footnote/endnote/comment tails, then pagination — and
 * returns the {@link LaidOutPdfDocument} (the PageDoc plus its PDF companion).
 *
 * @param documentBody    The document body the section model partitions.
 * @param documentOptions The resolved fonts, styles, section model, and PDF-output toggles.
 * @returns The positioned pages plus the PDF-only {@link PdfLayoutAux} companion.
 */
function layoutOnce(
  documentBody: ReadonlyArray<BodyElement>,
  documentOptions: StyledRenderOptions,
): LaidOutPdfDocument {
  const typeset = withWordDefaultFonts(documentBody, documentOptions);
  const { body, options } = withAutoTextColors(typeset.body, typeset.options);
  const sectionList = resolveSectionList(body, options);

  const noteAssigned = assignNoteNumbers(
    applyNumbering(body, options.numbering, options.styles),
    options.comments ? new Set(options.comments.keys()) : undefined,
    noteFormatsOf(options),
    {
      numberings: noteNumberingsOf(sectionList.map((s) => s.properties)),
      ends: sectionList.map((s) => s.endIndex),
    },
  );
  const numberedBody = splitBreakMarks(noteAssigned.body, options);
  const numberedHeadersFooters = applyNumberingToHeadersFooters(
    options.headersFooters,
    options.numbering,
    options.styles,
    wordBandOrder(sectionList.map((s) => s.properties)),
  );

  // Tagged PDF (ISO 32000-1 §14.8) — implied by PDF/A-1a. When on, paginate
  // builds a logical structure tree and emit marks body text / artifacts.
  const pdfaProfile = options.pdfA ? parsePdfAProfile(options.pdfA) : undefined;
  const tagged =
    options.tagged === true || options.pdfUA === true || (pdfaProfile?.tagged ?? false);
  // The images come first: a METAFILE carries words of its own, and the font
  // walk has to ask for their glyphs like any other text's.
  const imageResources = collectImageResources(numberedBody, numberedHeadersFooters, options);
  const fontResources = collectFontResources(
    numberedBody,
    numberedHeadersFooters,
    options,
    imageResources,
  );

  // Pre-compute per-section render context (geometry + header/footer bands).
  const sectionCtxs: Array<SectionRenderCtx> = sectionsLaidOut(sectionList, options).map(
    (s, i) => ({
      ...buildSectionContext(
        s.section,
        i,
        options,
        numberedHeadersFooters,
        fontResources,
        imageResources,
      ),
      ...(s.nextColumn ? { nextColumn: true } : {}),
      ...(s.endsBalanced ? { endsBalanced: true } : {}),
    }),
  );

  // Layout each body block within its owning section's content width.
  let sectionIdx = 0;
  const bodyFrames = frameGroups(numberedBody);
  const blocks: Array<LaidOutBlock> = numberedBody.map((el, idx) => {
    while (sectionIdx < sectionCtxs.length - 1 && idx >= sectionCtxs[sectionIdx]!.endIndex) {
      sectionIdx++;
    }
    const ctx = sectionCtxs[sectionIdx]!;
    const from = sectionIdx === 0 ? 0 : sectionCtxs[sectionIdx - 1]!.endIndex;
    const mark =
      idx === ctx.endIndex - 1 ? sectionMark(numberedBody, from, idx, options) : undefined;
    const set = mark?.element ?? el;
    // §17.6.20 — a drawing anchored in a section whose lines run down the
    // sheet stands on the SHEET, upright, while the body it belongs to is laid
    // out in the text's frame and turned: its anchor is restated in the frame.
    const own = ctx.sheet ? floatIntoFrame(set, ctx.sheet) : set;
    const width = ctx.columns ? ctx.columns[0]!.widthPt : ctx.contentWidth;
    const box: RelativeBox = {
      pageWidthPt: ctx.pageWidth,
      pageHeightPt: ctx.pageHeight,
      marginLeftPt: ctx.marginLeft,
      marginRightPt: ctx.pageWidth - ctx.marginLeft - ctx.contentWidth,
      marginTopPt: ctx.marginTop,
      marginBottomPt: ctx.marginBottom,
    };
    const group = bodyFrames.starts.get(idx);
    if (group)
      return layoutFrameBlock(group, ctx.options ?? options, fontResources, imageResources, width);
    if (bodyFrames.continued.has(idx)) return emptyBlock(options);
    const block = layoutBodyElement(
      own,
      ctx.options ?? options,
      fontResources,
      imageResources,
      width,
      ctx.pageContentHeight,
      box,
      true,
    );
    return mark?.staysPut && block.kind === 'paragraph' ? { ...block, staysPut: true } : block;
  });

  // §17.3.1.9 — read nowhere, every item of ComplexNumberedLists.docx stood
  // ten points from the next.
  dropContextualSpacing(blocks);
  boxBorderedParagraphs(blocks);

  flowLinkedTextBoxes(blocks);

  // Footnote plan: per-section lazily-cached layout of each note's content at
  // that section's width (notes referenced only from shape text flow after the
  // body instead — see assignNoteNumbers).
  const noteBlockCache = new Map<SectionRenderCtx, Map<string, ReturnType<NotePlan['layout']>>>();
  const separatorCache = new Map<SectionRenderCtx, Map<string, SeparatorLayout>>();
  const notePlan: NotePlan | undefined =
    options.footnotes && noteAssigned.footnotes.size > 0
      ? {
          numbers: noteAssigned.footnotes,
          layout: (sectionCtx, id, width) => {
            let byId = noteBlockCache.get(sectionCtx);
            if (!byId) {
              byId = new Map();
              noteBlockCache.set(sectionCtx, byId);
            }
            const key = `${id}@${String(width)}`;
            if (byId.has(key)) return byId.get(key);
            const content = options.footnotes?.get(id);
            const label = noteAssigned.labels.footnote.get(id);
            let laid: ReturnType<NotePlan['layout']> = undefined;
            if (content && label !== undefined && !noteAssigned.deferredFootnotes.includes(id)) {
              const noteBlocks = substituteNoteNumber(content, label).map((el) =>
                layoutBodyElement(
                  el,
                  sectionCtx.options ?? options,
                  fontResources,
                  imageResources,
                  width,
                  sectionCtx.pageContentHeight,
                ),
              );
              dropContextualSpacing(noteBlocks);
              boxBorderedParagraphs(noteBlocks);
              const spacing = new SpacingStack(collapsesSpacing(sectionCtx.options ?? options));
              const heightPt = noteBlocks.reduce((sum, b) => {
                if (b.kind !== 'paragraph') return sum;
                const before = spacing.open(b.spacingBeforePt);
                spacing.close(b.spacingAfterPt);
                return sum + before + b.heightPt + b.spacingAfterPt;
              }, 0);
              laid = { blocks: noteBlocks, heightPt };
            }
            byId.set(key, laid);
            return laid;
          },
          separator: (sectionCtx, kind, width) => {
            let byKind = separatorCache.get(sectionCtx);
            if (!byKind) {
              byKind = new Map();
              separatorCache.set(sectionCtx, byKind);
            }
            const key = `${kind}@${String(width)}`;
            const cached = byKind.get(key);
            if (cached) return cached;
            const content =
              options.footnoteSeparators?.get(kind) ?? builtInNoteSeparators().get(kind) ?? [];
            const laid = layoutSeparator(
              content,
              kind,
              width,
              (el) =>
                layoutBodyElement(
                  el,
                  sectionCtx.options ?? options,
                  fontResources,
                  imageResources,
                  width,
                  sectionCtx.pageContentHeight,
                ),
              (run, paragraph) =>
                resolveRunProperties(run, paragraph, (sectionCtx.options ?? options).styles),
              collapsesSpacing(sectionCtx.options ?? options),
            );
            byKind.set(key, laid);
            return laid;
          },
        }
      : undefined;

  // Endnotes (and footnotes whose references the greedy pass cannot track)
  // flow after the body at the LAST section's width — its first column's,
  // where it has columns, as the body's blocks are laid out: Word runs them
  // through the columns like the text.
  const lastCtx = sectionCtxs[sectionCtxs.length - 1];
  let tail: NoteTail | undefined;
  // §17.11 — Word 2013 on (mode 15) ends the body's columns where the notes
  // begin, as a continuous section break would — they are balanced — and sets
  // the notes under them in columns of their own, balanced too, under one
  // separator across the page (Word for Mac: 45 lines in two columns stand 23
  // and 22, twelve one-line notes under them six and six).
  const notesApart = (options.compatibilityMode ?? 0) >= 15 && lastCtx?.columns !== undefined;
  if (lastCtx) {
    const tailWidth = lastCtx.columns ? lastCtx.columns[0]!.widthPt : lastCtx.contentWidth;
    const separatorWidth = notesApart ? lastCtx.contentWidth : tailWidth;
    const tailNotes: Array<{ content: ReadonlyArray<BodyElement>; n: number; label: string }> = [];
    for (const id of noteAssigned.deferredFootnotes) {
      const content = options.footnotes?.get(id);
      const n = noteAssigned.footnotes.get(id);
      const label = noteAssigned.labels.footnote.get(id);
      if (content && n !== undefined && label !== undefined) tailNotes.push({ content, n, label });
    }
    for (const [id, n] of noteAssigned.endnotes) {
      const content = options.endnotes?.get(id);
      const label = noteAssigned.labels.endnote.get(id);
      if (content && label !== undefined) tailNotes.push({ content, n, label });
    }
    // §17.11.11 — the notes after the body open with the endnotes' separator,
    // a paragraph flowing on from the last of the body's and kept with the
    // first note, and each page they go on to opens with the continuation
    // separator. Measured in Word for Mac: one line of the separator's font
    // under the body's last paragraph (its space after kept), a separator
    // with no room for a note's line under it moved on with the note, the
    // notes split line by line under a rule the column's width. Footnotes
    // the tail takes on their own are led by the footnotes' separator.
    if (tailNotes.length > 0) {
      const own =
        noteAssigned.endnotes.size > 0 ? options.endnoteSeparators : options.footnoteSeparators;
      const ctxOptions = lastCtx.options ?? options;
      const separatorOf = (kind: NoteSeparatorKind, width = separatorWidth): SeparatorLayout =>
        layoutSeparator(
          own?.get(kind) ?? builtInNoteSeparators().get(kind) ?? [],
          kind,
          width,
          (el) =>
            layoutBodyElement(
              el,
              ctxOptions,
              fontResources,
              imageResources,
              width,
              lastCtx.pageContentHeight,
            ),
          (run, paragraph) => resolveRunProperties(run, paragraph, ctxOptions.styles),
          collapsesSpacing(ctxOptions),
        );
      const separator = separatorOf('separator');
      const start = blocks.length;
      for (const [i, b] of separator.blocks.entries()) {
        const rules = separator.rules
          .filter((r) => r.block === i)
          .map(({ x, dy, width, thickness, colorHex }) => ({ x, dy, width, thickness, colorHex }));
        blocks.push(
          b.kind === 'paragraph'
            ? {
                ...b,
                resolved: { ...b.resolved, keepNext: true },
                ...(rules.length > 0 ? { rules } : {}),
              }
            : b,
        );
      }
      tail = {
        start,
        first: blocks.length,
        end: blocks.length,
        // The page they go on to opens its first column with it, at the
        // column's width, across the page or not (Word for Mac, mode 15: a
        // rule 216 pt long over two columns of 216).
        lead: separatorOf('continuationSeparator', tailWidth),
      };
    }
    for (const note of tailNotes.sort((a, b) => a.n - b.n)) {
      for (const el of substituteNoteNumber(note.content, note.label)) {
        blocks.push(
          layoutBodyElement(
            el,
            lastCtx.options ?? options,
            fontResources,
            imageResources,
            tailWidth,
            lastCtx.pageContentHeight,
          ),
        );
      }
    }
    if (tail) tail = { ...tail, end: blocks.length };
    // Review comments follow the notes (E-COMMENTS CM1): each entry led by its
    // [n] marker and author/date, anchoring the in-text marker. Replies indent
    // by thread depth and note their parent's number (CM4).
    const commentNums = noteAssigned.comments;
    const threadDepth = (id: string): number => {
      let depth = 0;
      const seen = new Set<string>([id]);
      let cur = options.comments?.get(id)?.parentId;
      while (cur !== undefined && commentNums.has(cur) && !seen.has(cur)) {
        depth++;
        seen.add(cur);
        cur = options.comments?.get(cur)?.parentId;
      }
      return depth;
    };
    const commentTail = [...commentNums]
      .map(([id, n]) => ({ id, comment: options.comments?.get(id), n }))
      .filter((e): e is { id: string; comment: Comment; n: number } => e.comment !== undefined)
      .sort((a, b) => a.n - b.n);
    for (const { id, comment, n } of commentTail) {
      const parentId = comment.parentId;
      const parentN =
        parentId !== undefined && commentNums.has(parentId) ? commentNums.get(parentId) : undefined;
      for (const el of commentTailBlocks(comment, n, {
        ...(parentN !== undefined ? { parentN } : {}),
        depth: threadDepth(id),
        ...(comment.done ? { done: true } : {}),
      })) {
        blocks.push(
          layoutBodyElement(
            el,
            options,
            fontResources,
            imageResources,
            lastCtx.contentWidth,
            lastCtx.pageContentHeight,
          ),
        );
      }
    }
  }

  // CM2b — native /Text annotations for comments (opt-in). The emitter attaches
  // them at the marker, gated to interactive (non-PDF/A, non-tagged) output.
  const commentNotes =
    options.commentAnnotations && options.comments
      ? buildCommentNotes(noteAssigned.comments, options.comments)
      : undefined;
  // Float text wrapping: pagination re-wraps an overlapped paragraph with
  // per-line widths; the closure re-runs the paragraph layout at the given
  // column width with those widths.
  const reflowParagraph = (paragraph: Paragraph, width: number, widths?: LineWidths) =>
    layoutParagraphBlock(paragraph, options, fontResources, imageResources, width, widths, true);
  // The notes set apart from the body's columns (notesApart) are laid out as
  // two continuous sections of their own after it: the separator across the
  // page, then the notes in the body's columns.
  const pageCtxs: ReadonlyArray<SectionRenderCtx> =
    notesApart && tail
      ? [
          ...sectionCtxs,
          notesSection(lastCtx, tail.first, false),
          notesSection(lastCtx, blocks.length, true),
        ]
      : sectionCtxs;
  const framePins: FramePins = { pinned: new Map(), wants: [] };
  const paginate = (noteFit?: NoteFit) => {
    const structBuilder = tagged ? new StructTreeBuilder() : undefined;
    const bookmarks = new Map<string, BookmarkPosition>();
    // The outline's items, by what opens each — a body block's index, a cell
    // line's seed — so that one laid again (a column balanced, a paragraph
    // moved on) keeps one item, at the place it was laid last.
    const outlineMarks = options.outline !== false ? new Map<unknown, OutlineMark>() : undefined;
    const pages = paginateSections(
      blocks,
      pageCtxs,
      structBuilder,
      options.language ?? 'en-US',
      notePlan,
      bookmarks,
      reflowParagraph,
      backgroundImageOf(options, imageResources),
      collapsesSpacing(options),
      options.compatibilityMode,
      outlineMarks,
      tail,
      noteFit,
      framePins,
      sectionRules(options),
    );
    return { pages, structBuilder, bookmarks, outlineMarks };
  };
  // §17.11 — in mode 15 the footnotes of a page of columns stand in one band
  // under all of them, and a note referred to in a later column wants room the
  // columns before it hold: the pagination runs again, that room reserved
  // from the page's top, until no page wants more (NoteFit).
  const noteFit: NoteFit | undefined =
    (options.compatibilityMode ?? 0) >= 15 &&
    notePlan !== undefined &&
    sectionCtxs.some((ctx) => ctx.columns !== undefined)
      ? {
          floors: new Map(),
          breakBefore: new Set(),
          asked: new Map(),
          wants: new Map(),
          placedOn: new Map(),
          bands: new Map(),
        }
      : undefined;
  let laid = paginate(noteFit);
  for (let pass = 0; pass < NOTE_FIT_PASSES + FRAME_PIN_PASSES; pass++) {
    const notes = noteFit !== undefined && pass < NOTE_FIT_PASSES && settleNoteFit(noteFit);
    const frames = pass < FRAME_PIN_PASSES && settleFramePins(framePins);
    if (!notes && !frames) break;
    laid = paginate(noteFit);
  }
  const { pages, structBuilder, bookmarks, outlineMarks } = laid;
  // A document that states its outline (Paragraph.outlineEntries) takes those
  // entries alone: a PDF's own bookmarks and the headings read off its pages
  // would otherwise list every chapter twice.
  // Stated in an order of its own, an outline keeps it (OutlineEntry.order).
  const marks = outlineMarks ? [...outlineMarks.values()] : undefined;
  const stated = marks?.filter((m) => m.stated === true) ?? [];
  const outline =
    stated.length === 0
      ? marks
      : stated.every((m) => m.order !== undefined)
        ? [...stated].sort((a, b) => a.order! - b.order!)
        : stated;
  if (options.losses) {
    const undrawn = undrawnLoss(pages);
    if (undrawn) options.losses.push(undrawn);
  }

  return {
    pages,
    resources: options.resources ?? new ResourceStore(),
    fontResources,
    imageResources,
    pdf: {
      structBuilder,
      sectionCtxs,
      pdfaProfile,
      tagged,
      bookmarks,
      ...(outline ? { outline } : {}),
      ...(commentNotes ? { commentNotes } : {}),
    },
  };
}

// Emit phase: PageDoc draft → PDF objects (content streams, page dicts,
// catalog, PDF/A apparatus, structure tree, signature placeholder) → bytes.

/**
 * The resolved page box + header/footer offsets, in points. Priority for page
 * geometry:
 *   1. explicit value in {@link StyledRenderOptions} (test/library caller override)
 *   2. value from section properties (`sectPr/pgSz/pgMar` from the docx)
 *   3. A4 + 1-inch margins fallback
 */
export interface PageDimensions {
  readonly pageWidth: number;
  readonly pageHeight: number;
  readonly marginLeft: number;
  readonly marginRight: number;
  readonly marginTop: number;
  readonly marginBottom: number;
  readonly headerOffsetPt: number;
  readonly footerOffsetPt: number;
}

function resolvePageDimensions(
  options: StyledRenderOptions,
  section: SectionProperties | undefined,
): PageDimensions {
  const sectionPageWidth = section?.pageSize !== undefined ? section.pageSize.width : undefined;
  const sectionPageHeight = section?.pageSize !== undefined ? section.pageSize.height : undefined;
  const sectionLeft = section?.margins?.left !== undefined ? section.margins.left : undefined;
  const sectionRight = section?.margins?.right !== undefined ? section.margins.right : undefined;
  const sectionTop = section?.margins?.top !== undefined ? section.margins.top : undefined;
  const sectionBottom = section?.margins?.bottom !== undefined ? section.margins.bottom : undefined;
  const gutter = section?.margins?.gutter ?? 0;
  const atTop = options.gutterAtTop === true;
  const headerOffsetPt = section?.margins?.header ?? WORD_BAND_OFFSET_PT;
  const footerOffsetPt = section?.margins?.footer ?? WORD_BAND_OFFSET_PT;

  return {
    pageWidth: options.pageWidth ?? sectionPageWidth ?? A4_WIDTH,
    pageHeight: options.pageHeight ?? sectionPageHeight ?? A4_HEIGHT,
    // §17.6.11 — the binding space widens the left margin, or the top one when
    // §17.15.1.38 `w:gutterAtTop` says the pages are bound along their heads.
    marginLeft: (options.marginLeft ?? sectionLeft ?? 72) + (atTop ? 0 : gutter),
    marginRight: options.marginRight ?? sectionRight ?? 72,
    marginTop: (options.marginTop ?? sectionTop ?? 72) + (atTop ? gutter : 0),
    marginBottom: options.marginBottom ?? sectionBottom ?? 72,
    headerOffsetPt,
    footerOffsetPt,
  };
}

/**
 * Per-section render context: the section's exclusive body `endIndex`, its
 * resolved {@link PageDimensions} (flattened), the derived content box, the
 * column geometry, the pre-laid header/footer bands, and the title-page /
 * even-and-odd header toggles. Built once per section and threaded through both
 * layout and pagination.
 */
export interface SectionRenderCtx {
  /** Which of the document's sections it is, the first being 0. */
  readonly index: number;
  readonly endIndex: number;
  readonly properties: SectionProperties;
  readonly pageWidth: number;
  readonly pageHeight: number;
  readonly marginLeft: number;
  readonly marginTop: number;
  readonly marginBottom: number;
  readonly contentWidth: number;
  readonly pageContentHeight: number;
  /**
   * §17.6.4 multi-column sections: per-column x-offset (from `marginLeft`) and
   * width. Absent for single-column sections. Body blocks are laid out at the
   * FIRST column's width (explicit unequal widths degrade to flowing without
   * re-wrap); headers/footers and footnotes keep the full content width.
   */
  readonly columns?: ReadonlyArray<{ readonly xOffsetPt: number; readonly widthPt: number }>;
  readonly headerSet: HeaderFooterSet;
  readonly footerSet: HeaderFooterSet;
  /**
   * §17.10 — where the body starts and ends on a page that shows each band:
   * below the header band and above the footer band that page carries, each
   * as tall as it is. Absent ⇒ every page takes `marginTop`/`marginBottom`.
   */
  readonly bandMargins?: Readonly<Record<HfBand, BodyMargins>>;
  /**
   * §17.6.11 `w:pgMar @w:header`/`@w:footer` — how far the header and the
   * footer stand from the page's edges. A body drawing aligned `inside` or
   * `outside` the page stops halfway across that gap (./float-position).
   * Absent ⇒ Word's own half inch.
   */
  readonly headerOffsetPt?: number;
  readonly footerOffsetPt?: number;
  readonly titlePg: boolean;
  readonly evenAndOddHeaders: boolean;
  /**
   * §17.6.22 — the section begins on the page already in hand, at the point the
   * one before it stopped, rather than on a fresh one.
   */
  readonly continuous: boolean;
  /**
   * §17.6.4 — the section's columns are balanced on its last page though no
   * continuous break ends it: the notes after the body set apart in columns
   * (mode 15), which Word evens out as it does a band a continuous break ends,
   * and what LibreOffice has a column section follow (see sectionsLaidOut).
   */
  readonly endsBalanced?: boolean;
  /**
   * §17.6.22 — the section begins in the next column of the page in hand, and
   * on a fresh page after the last one. Its columns are as many as those of the
   * section before.
   */
  readonly nextColumn?: boolean;
  /**
   * The render options this section's content is laid out with: `options` plus
   * whatever the section itself decides for its text — today only §17.6.5's
   * document grid, which is a property of the SECTION and is needed by every
   * paragraph in it. Absent on a bare context built outside a layout run.
   */
  readonly options?: StyledRenderOptions;
  /**
   * §17.6.8 — the run and face the section's line numbers are printed in,
   * where the layout sets them apart from the line they number (see
   * `lineNumberFace`). Absent ⇒ each number takes its line's first face.
   */
  readonly lineNumbers?: {
    readonly run: ResolvedRunProperties;
    readonly font: FontResource;
    readonly synthetic?: SyntheticFace;
  };
  /**
   * §17.6.20 — the sheet a section whose lines run DOWN it prints on. Such a
   * section's body is laid out in the frame its text reads in, which the
   * geometry above describes — the sheet turned back a quarter — and turned
   * onto this sheet page by page, while its header and footer are laid out
   * on the sheet itself (see ./turned-section). Absent ⇒ the frame is the sheet.
   */
  readonly sheet?: Sheet;
}

// Pick the final list of sections to render. Precedence:
//   1. options.sections (the typical docx path).
//   2. options.section (single-section legacy / xlsx path).
//   3. A single fallback section covering the whole body.
function resolveSectionList(
  body: ReadonlyArray<BodyElement>,
  options: StyledRenderOptions,
): ReadonlyArray<Section> {
  if (options.sections && options.sections.length > 0) {
    return options.sections;
  }
  if (options.section) {
    return [{ properties: options.section, endIndex: body.length }];
  }
  return [{ properties: { headers: [], footers: [] }, endIndex: body.length }];
}

/** A section as the pagination takes it (see {@link sectionsLaidOut}). */
interface SectionLaidOut {
  readonly section: Section;
  readonly nextColumn?: boolean;
  readonly endsBalanced?: boolean;
}

/**
 * §17.6.22 — the sections, with what one of the type `nextColumn` comes to. It
 * is a column break where the section before has as many columns, two or more,
 * in a document of Word 2010 or before; Word 2013 on makes it a page break
 * always, and so does any Word where the columns differ. (So the standard's
 * words and the notes in LibreOffice's own reader have Word: no probe of ours
 * has been through it yet.) LibreOffice means to break the column too, but
 * what it prints is a page of its own in one column, of the page style of the
 * section before — its margins, header and numbers — and that section's
 * columns evened (our probe csx14, 22.12; n652364.docx).
 *
 * @param list    The document's sections.
 * @param options The layout's options.
 * @returns A section for each, the ones that break a column told apart.
 */
function sectionsLaidOut(
  list: ReadonlyArray<Section>,
  options: StyledRenderOptions,
): ReadonlyArray<SectionLaidOut> {
  const { nextColumn } = sectionRules(options);
  const columnsOf = (i: number): number => list[i]?.properties.columns?.count ?? 1;
  const breaksColumn = (i: number): boolean =>
    i > 0 &&
    list[i]?.properties.sectionStart === 'nextColumn' &&
    columnsOf(i) > 1 &&
    columnsOf(i) === columnsOf(i - 1);
  if (nextColumn === undefined || !list.some((_, i) => breaksColumn(i))) {
    return list.map((section) => ({ section }));
  }
  if (nextColumn === 'column') {
    return list.map((section, i) => ({ section, nextColumn: breaksColumn(i) }));
  }
  const out: Array<SectionLaidOut> = [];
  for (const [i, section] of list.entries()) {
    const before = out[i - 1]?.section.properties;
    out.push({
      section:
        before && breaksColumn(i)
          ? { ...section, properties: onPageStyleOf(before, section.properties) }
          : section,
      endsBalanced: breaksColumn(i + 1),
    });
  }
  return out;
}

// A section on a page of the style of the one before it, in one column.
function onPageStyleOf(style: SectionProperties, own: SectionProperties): SectionProperties {
  const { columns: _columns, pageNumberStart: _start, titlePg: _title, ...page } = style;
  return {
    ...page,
    sectionStart: 'nextPage',
    ...(own.lineNumbering ? { lineNumbering: own.lineNumbering } : {}),
  };
}

function buildSectionContext(
  section: Section,
  index: number,
  options: StyledRenderOptions,
  headersFooters: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<ResourceId, ImageResource>,
): SectionRenderCtx {
  const dims = resolvePageDimensions(options, section.properties);
  const contentWidth = dims.pageWidth - dims.marginLeft - dims.marginRight;
  const ownNumbers = lineNumberFace(options, section.properties);
  const numberFont = ownNumbers && fontResources.get(ownNumbers.face.fontKey);
  const lineNumbers =
    ownNumbers && numberFont
      ? {
          lineNumbers: {
            run: ownNumbers.run,
            font: numberFont,
            ...(ownNumbers.face.synthetic ? { synthetic: ownNumbers.face.synthetic } : {}),
          },
        }
      : {};
  // §17.6.5 — the grid belongs to the section, and every paragraph laid out
  // inside it stands on it (bar the ones that say `w:snapToGrid w:val="0"`).
  const secOptions: StyledRenderOptions =
    section.properties.gridLinePitchPt !== undefined
      ? { ...options, gridLinePitchPt: section.properties.gridLinePitchPt }
      : options;
  const relativeBox: RelativeBox = {
    pageWidthPt: dims.pageWidth,
    pageHeightPt: dims.pageHeight,
    marginLeftPt: dims.marginLeft,
    marginRightPt: dims.marginRight,
    marginTopPt: dims.marginTop,
    marginBottomPt: dims.marginBottom,
  };
  const bandGeometry = (offsetPt: number): BandGeometry => ({
    pageWidth: dims.pageWidth,
    pageHeight: dims.pageHeight,
    marginLeft: dims.marginLeft,
    contentWidth,
    offsetPt,
    margins: { top: dims.marginTop, bottom: dims.marginBottom },
  });
  const headerSet = layoutBandSet(
    'header',
    section.properties,
    headersFooters,
    secOptions,
    fontResources,
    imageResources,
    bandGeometry(dims.headerOffsetPt),
    relativeBox,
  );
  const footerSet = layoutBandSet(
    'footer',
    section.properties,
    headersFooters,
    secOptions,
    fontResources,
    imageResources,
    bandGeometry(dims.footerOffsetPt),
    relativeBox,
  );
  const columns = buildColumnGeometry(section.properties.columns, contentWidth);
  // A header band taller than the gap between its own offset and the top margin
  // would otherwise be drawn straight over the first rows of the body. Excel and
  // Word both push the body down instead; a multi-line header is ordinary (a
  // spreadsheet header region may carry a literal line break).
  // …but only over the bands the section can actually SHOW: §17.10.1's `first`
  // is drawn when `w:titlePg` says so and §17.15.1.36's `even` when
  // `w:evenAndOddHeaders` does. issue_51265_3.docx keeps a four-picture EVEN
  // header it never shows, and counting it put the top margin 1390pt down a
  // 842pt page — every page of the body was drawn off the paper.
  // …and a section with NO header to show is not pushed down by the offset the
  // header WOULD have had. tdf105490_negativeMargins.docx sets its top margin
  // at −1pt and declares no header at all, and the bare `w:header` of 35pt
  // moved its body 36pt down a 297pt page — two pages for the reference's one.
  // §17.6.11 — and a footer band taller than the gap between its own offset and
  // the bottom margin lifts the body's foot above itself on the same terms:
  // Bug51170.docx's two-paragraph footer stands 83pt up a page whose margin is
  // 50pt, and a body run down to the margin was written through it.
  // Each page by the band IT shows: that document's title page carries no
  // header and starts at the margin, its other pages below their logo.
  const bodyMarginsFor = (band: HfBand): BodyMargins => {
    const header = pickBand(headerSet, band).heightPt ?? 0;
    const footer = pickBand(footerSet, band).heightPt ?? 0;
    return {
      top: Math.max(dims.marginTop, header > 0 ? dims.headerOffsetPt + header : 0),
      bottom: Math.max(dims.marginBottom, footer > 0 ? dims.footerOffsetPt + footer : 0),
    };
  };
  const bandMargins: Record<HfBand, BodyMargins> = {
    default: bodyMarginsFor('default'),
    first: bodyMarginsFor('first'),
    even: bodyMarginsFor('even'),
  };
  // The section's own margins are its ordinary pages', for what is not laid
  // out page by page.
  const marginTop = bandMargins.default.top;
  const marginBottom = bandMargins.default.bottom;
  // §17.6.20 — lines that run DOWN the sheet are laid out in the frame the
  // text reads in: the sheet turned back a quarter, as wide as the sheet is
  // tall. The sheet's top margin is where each line starts and its right one
  // where the first line stands; the bands above stay on the sheet.
  if (section.properties.textDirection !== undefined) {
    const sheet: Sheet = {
      width: dims.pageWidth,
      height: dims.pageHeight,
      marginLeft: dims.marginLeft,
      marginRight: dims.marginRight,
      marginTop,
      marginBottom,
    };
    const across = sheet.height - sheet.marginTop - sheet.marginBottom;
    const turnedColumns = buildColumnGeometry(section.properties.columns, across);
    return {
      index,
      endIndex: section.endIndex,
      properties: section.properties,
      pageWidth: sheet.height,
      pageHeight: sheet.width,
      marginLeft: sheet.marginTop,
      marginTop: sheet.marginRight,
      marginBottom: sheet.marginLeft,
      contentWidth: across,
      pageContentHeight: sheet.width - sheet.marginRight - sheet.marginLeft,
      ...(turnedColumns ? { columns: turnedColumns } : {}),
      headerSet,
      footerSet,
      titlePg: section.properties.titlePg === true,
      evenAndOddHeaders: section.properties.evenAndOddHeaders === true,
      continuous: section.properties.sectionStart === 'continuous',
      options: secOptions,
      ...lineNumbers,
      sheet,
    };
  }
  return {
    index,
    endIndex: section.endIndex,
    properties: section.properties,
    pageWidth: dims.pageWidth,
    pageHeight: dims.pageHeight,
    marginLeft: dims.marginLeft,
    marginTop,
    marginBottom,
    contentWidth,
    pageContentHeight: dims.pageHeight - marginTop - marginBottom,
    ...(columns ? { columns } : {}),
    headerSet,
    footerSet,
    bandMargins,
    headerOffsetPt: dims.headerOffsetPt,
    footerOffsetPt: dims.footerOffsetPt,
    titlePg: section.properties.titlePg === true,
    evenAndOddHeaders: section.properties.evenAndOddHeaders === true,
    continuous: section.properties.sectionStart === 'continuous',
    options: secOptions,
    ...lineNumbers,
  };
}

// §17.6.4: explicit w:col list as given; otherwise equal widths separated by
// the shared gutter.
function buildColumnGeometry(
  cols: SectionColumns | undefined,
  contentWidth: number,
): Array<{ xOffsetPt: number; widthPt: number }> | undefined {
  if (!cols || cols.count <= 1) return undefined;
  const out: Array<{ xOffsetPt: number; widthPt: number }> = [];
  if (cols.explicit && cols.explicit.length > 1) {
    let x = 0;
    for (const c of cols.explicit) {
      out.push({ xOffsetPt: x, widthPt: c.widthPt });
      x += c.widthPt + c.spacePt;
    }
    return out;
  }
  const width = (contentWidth - cols.spacePt * (cols.count - 1)) / cols.count;
  if (width <= 0) return undefined;
  for (let i = 0; i < cols.count; i++) {
    out.push({ xOffsetPt: i * (width + cols.spacePt), widthPt: width });
  }
  return out;
}

function refByType(
  refs: ReadonlyArray<HeaderFooterReference> | undefined,
  type: HeaderFooterType,
): HeaderFooterReference | undefined {
  if (!refs || refs.length === 0) return undefined;
  return refs.find((r) => r.type === type);
}

type HfBand = 'default' | 'first' | 'even';

/** The distances from the paper's top and bottom edges to the body's. */
interface BodyMargins {
  readonly top: number;
  readonly bottom: number;
}

// One header/footer band. Static bands carry their pre-rendered commands
// (the byte-identical fast path). A band containing PAGE/NUMPAGES fields is
// DYNAMIC: it re-lays out per page once pagination knows both numbers
// (§17.16.5.33/.35) — substitution changes text widths, so this is an honest
// re-layout, not a glyph swap. The page's number arrives as the section prints
// it (§17.6.12: its own start, and its own numerals).
//
// A band's anchored drawings are placed against the page it is drawn on — its
// parity and its text area (see ./float-position) — so a band that carries one
// is drawn for each such page (`drawFor`), and `commands` is merely the band as
// an odd page with the section's own margins shows it.
interface HfBandEntry {
  readonly commands: Array<PageItem>;
  /** The band as `page` shows it. Absent ⇒ `commands`, the same on every page. */
  readonly drawFor?: (page: BandPage) => Array<PageItem>;
  readonly renderDynamic?: (place: PageFieldPlace, page?: BandPage) => Array<PageItem>;
  /** Laid-out height of the band, so the body can be kept clear of it. */
  readonly heightPt?: number;
}

/** What a band's anchored drawings are placed against: the page it is drawn on. */
interface BandPage {
  /** The sheet is an even one (§20.4.3.1 `inside`/`outside`). */
  readonly evenPage: boolean;
  /** The body's margins on that page, the bands' own growth included. */
  readonly margins: BodyMargins;
}

/** Where a section's header or footer band is laid out on its page. */
interface BandGeometry {
  readonly pageWidth: number;
  readonly pageHeight: number;
  readonly marginLeft: number;
  readonly contentWidth: number;
  /** §17.6.11 `w:pgMar @w:header`/`@w:footer` — the band's distance from its edge. */
  readonly offsetPt: number;
  /** The section's own margins, before any band grows them. */
  readonly margins: BodyMargins;
}

/** The boxes a band's drawing is placed in, short of the band's own cursor. */
type BandFloatFrame = Omit<FloatFrame, 'anchorY' | 'columnLeft' | 'columnWidth'>;

/**
 * §20.4.2.10/§20.4.2.11 — the boxes a header's or footer's anchored drawing
 * can name: the page itself and the body's text area on it, exactly as a
 * drawing in the body would see them. A band has one column, its own text area.
 *
 * @param geometry Where the band is laid out.
 * @param page     The page it is drawn on.
 * @returns The frame, short of the anchoring paragraph's position.
 */
function bandFloatFrame(geometry: BandGeometry, page: BandPage): BandFloatFrame {
  return {
    pageLeft: 0,
    pageWidth: geometry.pageWidth,
    pageTopYUp: geometry.pageHeight,
    pageBottomYUp: 0,
    marginLeft: geometry.marginLeft,
    contentWidth: geometry.contentWidth,
    marginTopYUp: geometry.pageHeight - page.margins.top,
    marginBottomYUp: page.margins.bottom,
    evenPage: page.evenPage,
    pageInsetTopPt: BAND_PAGE_INSET_PT,
    pageInsetBottomPt: BAND_PAGE_INSET_PT,
  };
}

interface HeaderFooterSet {
  readonly default: HfBandEntry;
  readonly first: HfBandEntry;
  readonly even: HfBandEntry;
}

// Tag every command in a header/footer band as a pagination artifact so the
// tagged-PDF emit keeps it out of the structure tree (§14.8.2.2.2). A no-op for
// non-tagged output — the field is simply ignored at emit.
function markPagination(cmds: Array<PageItem>): Array<PageItem> {
  return cmds.map((c) => ({ ...c, artifact: 'pagination' as const }));
}

// Pre-layout the three possible header (or footer) bands. Each band is an
// array of draw commands ready to be merged onto a body page. Missing bands
// fall back to the default during page assembly, so producing an empty array
// here is fine (we always check before falling back).
function layoutBandSet(
  edge: 'header' | 'footer',
  section: SectionProperties,
  headersFooters: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<ResourceId, ImageResource> | undefined,
  geometry: BandGeometry,
  // §20.4.3.6 — the page a band's drawing may be sized as a share of.
  relativeBox?: RelativeBox,
): HeaderFooterSet {
  const refs = edge === 'header' ? section.headers : section.footers;
  const collapse = collapsesSpacing(options);
  const firstPage: BandPage = { evenPage: false, margins: geometry.margins };
  const band = (type: HeaderFooterType): HfBandEntry => {
    const ref = refByType(refs, type);
    if (!ref) return { commands: [] };
    const content = headersFooters.get(ref.relationshipId);
    if (!content) return { commands: [] };
    const layout = (c: ReadonlyArray<BodyElement>): ReadonlyArray<LaidOutBlock> =>
      laidOutBlocksFor(
        c,
        options,
        fontResources,
        geometry.contentWidth,
        imageResources,
        relativeBox,
      );
    const draw = (blocks: ReadonlyArray<LaidOutBlock>, page: BandPage): Array<PageItem> => {
      // §17.6.11 — a header hangs its distance down from the page's top edge.
      // A footer's `w:pgMar @w:footer` is the distance up from the page edge
      // to the BOTTOM of the band, so the band's own height is what puts its
      // top. An anchored drawing adds nothing to that height (blocksHeight):
      // counted, fdo80895.docx's footer ellipse lifted the whole band 26pt off
      // the floor.
      const startY =
        edge === 'header'
          ? geometry.pageHeight - geometry.offsetPt
          : geometry.offsetPt + blocksHeight(blocks, collapse);
      return markPagination(
        drawBlocksSequentially(
          blocks,
          geometry.marginLeft,
          startY,
          geometry.pageHeight,
          geometry.contentWidth,
          undefined,
          bandFloatFrame(geometry, page),
          collapse,
          (paragraph, widths) =>
            layoutParagraphBlock(
              paragraph,
              options,
              fontResources,
              imageResources,
              geometry.contentWidth,
              widths,
            ),
        ),
      );
    };
    if (hasPageField(content)) {
      // Measure once with placeholder values so the height is known before the
      // first page is composed; the per-page render replaces the commands.
      return {
        commands: [],
        heightPt: blocksHeight(layout(bandAt(content, FIRST_PLACE, options)), collapse),
        renderDynamic: (place, page = firstPage) =>
          draw(layout(bandAt(content, place, options)), page),
      };
    }
    const blocks = layout(content);
    const commands = draw(blocks, firstPage);
    const heightPt = blocksHeight(blocks, collapse);
    // Only an anchored drawing moves with the page it is drawn on; a band of
    // text alone is the same on every page and keeps its one set of commands.
    const anchored = (b: LaidOutBlock): boolean =>
      (b as { readonly float?: FloatAnchor }).float !== undefined;
    if (!blocks.some(anchored)) return { commands, heightPt };
    const drawn = new Map<string, Array<PageItem>>();
    const drawFor = (page: BandPage): Array<PageItem> => {
      const key = `${String(page.evenPage)}|${String(page.margins.top)}|${String(page.margins.bottom)}`;
      let cmds = drawn.get(key);
      if (!cmds) {
        cmds = draw(blocks, page);
        drawn.set(key, cmds);
      }
      return cmds;
    };
    return { commands, drawFor, heightPt };
  };
  return { default: band('default'), first: band('first'), even: band('even') };
}

/**
 * §17.6.4 — the height each column of a BALANCED band is given: the least at
 * which its blocks, filling the columns in turn, all fit — each cut only where
 * a column may end (see {@link bandCutsOf}). Measured in Word for Mac: 45 lines
 * in two columns stand 23 and 22; in three columns ten stand 4, 4 and 2, seven
 * 3, 3 and 1; three paragraphs of three lines under widow control 6 and 3, five
 * of them 9 and 6. An even share left the first column the shorter, the odd
 * line in the last, and a paragraph that widow control keeps whole pushed
 * whole into the second: 3 and 6.
 *
 * @param blocks   The band's blocks.
 * @param colCount How many columns it has to share.
 * @param roomPt   What the page has left below the band's top.
 * @param collapse Whether paragraph spacing collapses (Word documents).
 * @param usedPt   What the first column holds already, on a page the band
 *                 began on before (it goes on from the page before).
 * @param beforePt The space over the first block, where it is not the block's own.
 * @returns The per-column height, or 0 when the band should just fill: a
 *          column break says where its columns end (see
 *          {@link balancedBandHeight}), or it does not fit the page.
 */
function balancedColumnHeight(
  blocks: ReadonlyArray<LaidOutBlock>,
  colCount: number,
  roomPt: number,
  collapse: boolean,
  usedPt = 0,
  beforePt?: number,
): number {
  if (colCount < 2 || roomPt <= 0) return 0;
  if (balancedBandHeight(blocks, collapse) <= 0) return 0;
  // A band taller than its columns can hold spills whatever we do; filling
  // column after column is what it did before and is no worse.
  const height = leastFillHeight(bandCutsOf(blocks, collapse, beforePt), colCount, roomPt, usedPt);
  return height === undefined ? 0 : height + 0.005;
}

/**
 * §17.6.4 — the least column height at which content that may pass to the
 * next column only at `cuts` fills `colCount` columns in turn, each column
 * taking all it holds up to that height.
 *
 * @param cuts     Where the content may pass on, as heights from its top,
 *                 ascending: the first 0, the last its whole height.
 * @param colCount How many columns it fills.
 * @param roomPt   The most a column holds.
 * @param usedPt   What the first column holds already of its own.
 * @returns The height, or undefined when even `roomPt` does not hold it.
 */
function leastFillHeight(
  cuts: ReadonlyArray<number>,
  colCount: number,
  roomPt: number,
  usedPt = 0,
): number | undefined {
  const total = cuts[cuts.length - 1] ?? 0;
  if (usedPt + total > roomPt * colCount + 1e-6) return undefined;
  /** The furthest cut at most `limit` down. */
  const reach = (limit: number): number => {
    let lo = 0;
    let hi = cuts.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (cuts[mid]! <= limit + 1e-6) lo = mid;
      else hi = mid - 1;
    }
    return cuts[lo]!;
  };
  const fits = (height: number): boolean => {
    let at = 0;
    for (let c = 0; c < colCount; c++) {
      const end = reach(at + (c === 0 ? height - usedPt : height));
      if (end >= total - 1e-6) return true;
      // An empty column cannot hold the next piece at this height — unless it
      // is the first, which already holds something of its own.
      if (end <= at && !(c === 0 && usedPt > 0)) return false;
      at = end;
    }
    return false;
  };
  if (!fits(roomPt)) return undefined;
  let lo = (usedPt + total) / colCount;
  let hi = roomPt;
  if (fits(lo)) return lo;
  for (let i = 0; i < 50 && hi - lo > 0.005; i++) {
    const mid = (lo + hi) / 2;
    if (fits(mid)) hi = mid;
    else lo = mid;
  }
  return hi;
}

/**
 * Where a band of blocks may pass to the next column, as heights from its top,
 * the first 0 and the last its whole height: between blocks, and between the
 * lines of a paragraph that neither keeps its lines together nor, under widow
 * control, would leave one line alone (§17.3.1.14, §17.3.1.44). A paragraph
 * that keeps with the next is not parted from it (§17.3.1.15); a table or a
 * picture goes whole, and an anchored drawing takes no room.
 *
 * @param blocks   The band's blocks.
 * @param collapse Whether paragraph spacing collapses.
 * @param beforePt The space over the first block, where it is not the block's own.
 * @returns The heights, ascending.
 */
function bandCutsOf(
  blocks: ReadonlyArray<LaidOutBlock>,
  collapse: boolean,
  beforePt?: number,
): Array<number> {
  const cuts = [0];
  const spacing = new SpacingStack(collapse);
  let top = 0;
  for (const [i, b] of blocks.entries()) {
    if (b.kind !== 'paragraph') {
      if (isOutOfFlowFloat(b.float)) continue;
      spacing.close(0);
      top += b.heightPt;
      cuts.push(top);
      continue;
    }
    const before = spacing.open(b.spacingBeforePt);
    top += i === 0 && beforePt !== undefined ? beforePt : before;
    const p = b.resolved;
    const n = b.lines.length;
    const heights = b.lines.map((line) => computeLineHeight(line, p));
    const extra = b.heightPt - heights.reduce((sum, h) => sum + h, 0);
    for (let k = 1; k < n; k++) {
      top += heights[k - 1]!;
      if (!p.keepLines && (!p.widowControl || (k >= 2 && n - k >= 2))) cuts.push(top);
    }
    top += (heights[n - 1] ?? 0) + extra + b.spacingAfterPt;
    spacing.close(sharedAfter(b));
    if (!p.keepNext || i === blocks.length - 1) cuts.push(top);
  }
  if (cuts[cuts.length - 1] !== top) cuts.push(top);
  return cuts;
}

/**
 * §17.3.1.33 — the space between paragraphs down one story (a page, a cell, a
 * band, a box). Where the document is set as Word sets it, two paragraphs
 * stand the LARGER of the first's space after and the second's space before
 * apart, not the two together. Measured in Word for Mac, in modes 14 and 15
 * alike: 10pt after and 10pt before stand 10pt apart; 10 and 24 stand 24,
 * whichever comes first; 6 and 12 stand 12 either way. An empty paragraph
 * between takes its share of both sides. Elsewhere the two add up.
 */
class SpacingStack {
  /** The space after the last block, which a paragraph right below may share. */
  private shared = 0;

  constructor(private readonly collapse: boolean) {}

  /**
   * @param beforePt A block's own space before.
   * @returns The room to open above it.
   */
  open(beforePt: number): number {
    const room = this.collapse ? Math.max(0, beforePt - this.shared) : beforePt;
    this.shared = 0;
    return room;
  }

  /** @param spacingPt The space a block just left below itself, as far as a paragraph may share it. */
  close(spacingPt: number): void {
    this.shared = spacingPt;
  }
}

/** Whether a layout stacks paragraph spacing as Word does (see {@link SpacingStack}). */
function collapsesSpacing(options: StyledRenderOptions): boolean {
  return options.typesetBy === 'word';
}

/** A block's space after, less the line a picture's spacing adds under it: the part a paragraph below shares. */
function sharedAfter(block: {
  readonly spacingAfterPt: number;
  readonly lineExtraPt?: number;
}): number {
  return block.spacingAfterPt - (block.lineExtraPt ?? 0);
}

/**
 * §17.6.4 — the height a band of columns is balanced to: all its blocks
 * stacked, or 0 — fill column after column — when a column break in it says
 * where its columns end (§17.3.3.1). Word leaves such a band unbalanced: one
 * line, a column break and eight more in three columns stand one, eight and
 * none, where it sets eight lines with no break four and four; LibreOffice
 * balances what follows the break. Balanced, the break that ends a section's
 * last paragraph found its line already pushed into the last column, and
 * opened a page of its own (tdf103975_notPageBreakB.docx). A page break in it
 * leaves its columns uneven too, in Word and LibreOffice (our probe csjs, 22.12).
 *
 * @param blocks   The band's laid-out blocks.
 * @param collapse Whether paragraph spacing collapses (Word documents).
 * @returns The height to share among the columns, in points.
 */
function balancedBandHeight(blocks: ReadonlyArray<LaidOutBlock>, collapse: boolean): number {
  const broken = blocks.some(
    (b) =>
      b.kind === 'paragraph' && (b.columnBreakLines?.size ?? 0) + (b.pageBreakLines?.size ?? 0) > 0,
  );
  return broken ? 0 : blocksHeight(blocks, collapse);
}

/**
 * Total laid-out height of a run of blocks, paragraph spacing included.
 *
 * @param blocks   The blocks, in order.
 * @param collapse Whether their spacing stacks as Word stacks it (see {@link SpacingStack}).
 * @returns The height in points.
 */
function blocksHeight(blocks: ReadonlyArray<LaidOutBlock>, collapse = false): number {
  const spacing = new SpacingStack(collapse);
  return blocks.reduce((sum, b) => {
    // §20.4.2.3 — an ANCHORED drawing is out of the flow: it sits at its own
    // offset and grows nothing. Counted, it made fdo78420's header band 400pt
    // tall — two text boxes anchored over the page — and the body began a third
    // of the way down every page, in 41 pages against the reference's 23.
    // A floating TABLE is in that class too, now that the band draws one at its
    // anchor rather than down the cursor: counted, the band kept the room its
    // banner does not take and tdf105688.docx's body began 75pt below where
    // both references start it.
    if (b.kind !== 'paragraph' && isOutOfFlowFloat(b.float)) return sum;
    // …and a picture, chart or shape in the flow stands on a paragraph of its
    // own, spaced as that paragraph is — the pagination spends that space, and
    // a band that did not count it began the body under Bug51170.docx's
    // header logo 10pt higher up than Word.
    if (!('spacingBeforePt' in b)) {
      spacing.close(0);
      return sum + b.heightPt;
    }
    const before = spacing.open(b.spacingBeforePt);
    spacing.close(sharedAfter(b));
    return sum + before + b.heightPt + b.spacingAfterPt;
  }, 0);
}

/** A document's first page and only one: where a band is measured before the pages are made. */
const FIRST_PLACE: PageFieldPlace = {
  pageNumber: 1,
  totalPages: 1,
  section: 1,
  sectionPages: 1,
};

/**
 * Whether the layout works a page field out: LibreOffice knows the page's
 * number and the count of pages, and prints a SECTION's and a SECTIONPAGES'
 * stored result (our probe pg1).
 */
function printsPageField(run: Run, options: StyledRenderOptions): boolean {
  return (
    run.field !== undefined &&
    (options.layoutProfile !== 'libreoffice' || run.field === 'PAGE' || run.field === 'NUMPAGES')
  );
}

/** The text a page field prints at a place, in its run's language. */
function printedPageField(
  run: Run,
  paragraph: Paragraph,
  place: PageFieldPlace,
  options: StyledRenderOptions,
): string {
  // Only an ordinal and a spelled number are written in a language.
  const lang =
    run.fieldSwitches === undefined
      ? undefined
      : (resolveRunProperties(run.properties, paragraph.properties, options.styles).lang ??
        options.language);
  return pageFieldText(run, place, lang);
}

/**
 * A header's or footer's content as a page shows it: its page fields, in its
 * tables and text boxes too, printing what they do there. A locked one
 * (`w:fldLock`) prints it as well: Word keeps a field's stored result in the
 * body alone.
 */
function bandAt(
  content: ReadonlyArray<BodyElement>,
  place: PageFieldPlace,
  options: StyledRenderOptions,
): ReadonlyArray<BodyElement> {
  return mapRuns(content, (run, paragraph) =>
    printsPageField(run, options)
      ? { ...run, text: printedPageField(run, paragraph, place, options) }
      : run,
  );
}

function pickBand(set: HeaderFooterSet, band: HfBand): HfBandEntry {
  const has = (e: HfBandEntry) => e.commands.length > 0 || e.renderDynamic !== undefined;
  // §17.10.6 — `w:titlePg` says the first page's header is DIFFERENT. A section
  // that turns it on and declares no `first` part means different by being
  // empty: falling back to the default put a header on the title page that
  // neither Word nor LibreOffice draws (ImageCrop.docx, whose only page is one).
  // `w:evenAndOddHeaders` is not the same bargain — LibreOffice prints the
  // default on even pages when the document declares no even part.
  if (band === 'first') return set.first;
  if (band === 'even') return has(set.even) ? set.even : set.default;
  return set.default;
}

function bandForPage(
  pageInSection: number,
  globalPageIdx: number,
  titlePg: boolean,
  evenAndOddHeaders: boolean,
): HfBand {
  // titlePg is per-section: the first page of each section uses 'first' when
  // the section's titlePg toggle is on.
  if (pageInSection === 0 && titlePg) return 'first';
  // evenAndOddHeaders is document-wide and keyed off the human-visible page
  // number (page 2, 4, ... → even).
  if (evenAndOddHeaders && (globalPageIdx + 1) % 2 === 0) return 'even';
  return 'default';
}

/**
 * §17.3.1.11 — the runs of consecutive paragraphs that carry the SAME frame.
 * Word treats them as one floating text frame, so they lay out together in one
 * box; the entries after the first become empty blocks, which keeps every
 * caller's element indexing (and its section bounds) intact.
 *
 * @param elements The body elements, in order.
 * @returns `starts`: the index each frame begins at → its paragraphs;
 *          `continued`: the indices swallowed by a frame that began earlier.
 */
function frameGroups(elements: ReadonlyArray<BodyElement>): {
  starts: Map<number, ReadonlyArray<Paragraph>>;
  continued: Set<number>;
} {
  const starts = new Map<number, ReadonlyArray<Paragraph>>();
  const continued = new Set<number>();
  const key = (p: Paragraph): string | undefined =>
    p.properties.frame ? JSON.stringify(p.properties.frame) : undefined;
  let i = 0;
  while (i < elements.length) {
    const el = elements[i]!;
    const k = el.kind === 'paragraph' ? key(el.paragraph) : undefined;
    if (k === undefined) {
      i++;
      continue;
    }
    const members: Array<Paragraph> = [(el as { paragraph: Paragraph }).paragraph];
    let j = i + 1;
    while (j < elements.length) {
      const next = elements[j]!;
      if (next.kind !== 'paragraph' || key(next.paragraph) !== k) break;
      members.push(next.paragraph);
      continued.add(j);
      j++;
    }
    starts.set(i, members);
    i = j;
  }
  return { starts, continued };
}

/**
 * §17.6.17 — a section's last paragraph where it holds nothing but the break:
 * how Word and LibreOffice set it (our probes csh, csi, csq, csr and cst,
 * 22.12). Under another paragraph or a table it is the break alone, a run with
 * no text in it no more than none: no line, no spacing, no rule, nor (in Word)
 * a page of its own for its `w:pageBreakBefore`. It is a line as the whole of
 * its section, in Word 2013 on under a table too, and in Word 2013 on and
 * LibreOffice where a drawing is anchored in it: one Word never moves to the
 * next page for want of room, nor rules, nor, in Word 2013 on, spaces before.
 *
 * @param body    The document's body.
 * @param from    Where its section begins.
 * @param at      The section's last element.
 * @param options The layout's options.
 * @returns The element to lay out, and whether it stays on its page whatever
 *          the room; undefined for any other element.
 */
function sectionMark(
  body: ReadonlyArray<BodyElement>,
  from: number,
  at: number,
  options: StyledRenderOptions,
): { readonly element: BodyElement; readonly staysPut?: true } | undefined {
  const el = body[at]!;
  if (options.typesetBy !== 'word' || el.kind !== 'paragraph') return undefined;
  const { paragraph } = el;
  const { sectionBreak, ...properties } = paragraph.properties;
  if (sectionBreak !== true || !paragraph.runs.every(holdsNothing)) return undefined;
  const byLibreOffice = options.layoutProfile === 'libreoffice';
  const inMode15 = !byLibreOffice && (options.compatibilityMode ?? 0) >= 15;
  let above = at - 1;
  while (above >= from && isAnchoredElement(body[above]!)) above--;
  const drawn = above < at - 1 && (byLibreOffice || inMode15);
  const underTable = above >= from && body[above]!.kind === 'table' && inMode15;
  // Stated empty, or its style's would stand.
  const unruled = { borders: {} };
  if (above >= from && !underTable && !drawn) {
    const bare = {
      ...paragraph.properties,
      ...unruled,
      ...(byLibreOffice ? {} : { pageBreakBefore: false }),
    };
    return { element: { ...el, paragraph: { ...paragraph, properties: bare, runs: [] } } };
  }
  if (byLibreOffice) return { element: { ...el, paragraph: { ...paragraph, properties } } };
  const { spacingBeforeAuto: _auto, ...spaced } = properties;
  const line = inMode15 ? { ...spaced, spacingBefore: pt(0) } : properties;
  return {
    element: { ...el, paragraph: { ...paragraph, properties: { ...line, ...unruled } } },
    staysPut: true,
  };
}

/**
 * §17.15.3 `w:splitPgBreakAndParaMark` — the mark of a paragraph that ends in
 * a page break as a line of its own at the head of the next page, which a .doc
 * always has: Word for Mac in mode 14 and with none stated, the setting
 * unread in mode 15 (our probes csjs14 and csjs15, 22.12, the first as Word
 * sets it saved as .doc). LibreOffice reads it in every mode, but not for the
 * last paragraph of a section.
 *
 * @param body    The document's body.
 * @param options The layout's options.
 * @returns The body, those paragraphs with the line they end in.
 */
function splitBreakMarks(
  body: ReadonlyArray<BodyElement>,
  options: StyledRenderOptions,
): ReadonlyArray<BodyElement> {
  if (options.splitPgBreakAndParaMark !== true) return body;
  const byLibreOffice = options.layoutProfile === 'libreoffice';
  if (!byLibreOffice && (options.compatibilityMode ?? 0) >= 15) return body;
  return body.map((el) => {
    if (el.kind !== 'paragraph') return el;
    const { properties, runs } = el.paragraph;
    if (byLibreOffice && properties.sectionBreak === true) return el;
    if (runs.filter((run) => !holdsNothing(run)).at(-1)?.pageBreak !== true) return el;
    const mark: Run = { text: '\u200b', properties: properties.runProperties ?? {} };
    return { ...el, paragraph: { ...el.paragraph, runs: [...runs, mark] } };
  });
}

/** What a run may state and still hold nothing: its text's looks, its links, the comments over it. */
const EMPTY_RUN_KEYS: ReadonlySet<string> = new Set<keyof Run>([
  'native',
  'text',
  'properties',
  'href',
  'anchor',
  'commentRangeRefs',
]);

/** Whether a run draws nothing and refers to nothing: Word drops it as it opens a document. */
function holdsNothing(run: Run): boolean {
  if (run.text !== '') return false;
  return Object.entries(run).every(
    ([key, value]) => value === undefined || EMPTY_RUN_KEYS.has(key),
  );
}

/** Whether a body element is a drawing anchored out of the text's flow. */
function isAnchoredElement(el: BodyElement): boolean {
  switch (el.kind) {
    case 'image':
      return isOutOfFlowFloat(el.image.float);
    case 'chart':
      return isOutOfFlowFloat(el.chart.float);
    case 'shape':
      return isOutOfFlowFloat(el.shape.float);
    default:
      return false;
  }
}

/** A block that occupies no space at all — the tail of a frame group. */
function emptyBlock(options: StyledRenderOptions): ParagraphBlock {
  return {
    kind: 'paragraph',
    resolved: resolveParagraphProperties({}, options.styles),
    lines: [],
    heightPt: 0,
    spacingBeforePt: 0,
    spacingAfterPt: 0,
  };
}

/**
 * A text frame as the floating box it is: the paragraphs inside it lay out at
 * the frame's width, the box takes the height the frame states or the text
 * needs, and the body flows past it as its `w:wrap` says.
 *
 * @param paragraphs   The frame's paragraphs, in order.
 * @param options      Render options.
 * @param fontResources Fonts by variant.
 * @param imageResources Images by resource id.
 * @param contentWidth The width available where the frame is anchored.
 * @returns The laid-out frame.
 */
function layoutFrameBlock(
  paragraphs: ReadonlyArray<Paragraph>,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<ResourceId, ImageResource> | undefined,
  contentWidth: number,
): LaidOutBlock {
  const frame = paragraphs[0]!.properties.frame!;
  const exact = frame.heightRule === 'exact' && frame.heightPt !== undefined;
  const chrome = frameChrome(frame, paragraphs[0]!.properties);
  const raw = (widthPt: number, pin: boolean): LaidOutBlock => {
    const laid = layoutShapeBlock(
      frameShape(frame, paragraphs, widthPt, pin),
      options,
      fontResources,
      imageResources,
      contentWidth,
    );
    return chrome ? { ...laid, frameChrome: chrome } : laid;
  };
  // §17.3.1.11 — a `w:h` that names no `w:hRule` is the height the frame was
  // DRAWN at, and the text only fills it: the box is at least that tall.
  // Dropped for want of a rule, tdf103544.docx's framed note came out at the
  // height of its one line, half the box every reader draws.
  const atLeast =
    !exact && frame.heightPt !== undefined && frame.heightRule !== 'auto' ? frame.heightPt : 0;
  const build = (widthPt: number): LaidOutBlock => {
    const laid = raw(widthPt, exact);
    return laid.kind === 'shape' && atLeast > laid.heightPt ? raw(widthPt, true) : laid;
  };
  if (frame.widthPt !== undefined) return build(frame.widthPt);
  // A frame that states no width is as wide as its text needs (§17.3.1.11):
  // laid out at the full width, CT-with-frame.docx's four-digit marginal note
  // excluded the whole column and pushed the paragraph beside it off the page.
  const measured = build(contentWidth);
  const natural =
    measured.kind === 'shape'
      ? Math.max(1, ...measured.textLines.map((l) => l.contentWidthPt))
      : contentWidth;
  return build(Math.min(contentWidth, natural));
}

// Word's 1/300 inch, the grid it sets a drop cap's clip on (see clipDropCapItems).
const WORD_PDF_GRID_PT = 0.24;

/**
 * §17.3.1.11 — a drop cap's letter as Word draws it: cut to its frame,
 * `w:hSpace` wider each side, from its top down to `footYUp`, over whole
 * points: each edge taken to the 1/300 inch nearest it, a tenth of a point
 * added, and the point it then falls in kept, to its end for the foot and the
 * right edge, so a foot on a whole point takes the point below it (see
 * `PageAssembler.clipDropCap`). Word for Mac cuts a W three lines deep in a
 * header or a footer, its lines ending at 96, at 97 (probes fn-hf hC–hF); its
 * right edge at 115.89 at 117 and its third line's foot at 109.95 at 111
 * (fn-dc dA, dJ); a top at 109.95 at 110 and one at 110.95 at 110; a left
 * edge at 71.90 at 72 and one at 70.90 at 70 (fn-cq, fn-cr, fn-cs: 105 of
 * 110 clips as Word's, against 70 on whole points alone).
 *
 * @param cap        The items the letter was drawn as (`from`…`to` of
 *                   `items`) and the box it is cut to, y-up.
 * @param pageHeight The page's height, for the flip to the page frame.
 */
function clipDropCapItems(
  cap: {
    readonly items: Array<PageItem>;
    readonly from: number;
    readonly to: number;
    readonly x0: number;
    readonly x1: number;
    readonly topYUp: number;
    readonly footYUp: number;
  },
  pageHeight: number,
): void {
  const edge = (v: number): number =>
    Math.floor(Math.round(v / WORD_PDF_GRID_PT) * WORD_PDF_GRID_PT + 0.1);
  const x = edge(cap.x0);
  const y = edge(pageHeight - cap.topYUp);
  const clip = {
    x: pt(x),
    y: pt(y),
    width: pt(edge(cap.x1) + 1 - x),
    height: pt(edge(pageHeight - cap.footYUp) + 1 - y),
  };
  for (let i = cap.from; i < cap.to; i++) {
    const item = cap.items[i];
    if (item?.type === 'line') cap.items[i] = { ...item, clip };
  }
}

/**
 * §17.3.1.11 — a text frame's words as Word draws them: cut to the frame,
 * as far out each side as text keeps off it (`w:hSpace` and any side rule),
 * from its top to its foot, over whole points as a drop cap's letter is (see
 * clipDropCapItems). Word for Mac clips every frame so, in the body and in a
 * header or footer: a frame exactly 18 pt tall over three lines shows its
 * first, the top of its second and nothing of its third, which we drew over
 * the text below it (probe fc cA, cut at 396–541 × 84–103), and a footer's
 * 10 pt frame shows the top of an 18 pt page number (cC, 743–754); a frame
 * 144 pt wide at 72 with an hSpace of 14.4 is cut at 57–231 (fn-fr fB), the
 * hSpace kept beside it and not above or below (fF). One its words fit is cut
 * where nothing shows (fn-bdr2 bM, fn-hf hA).
 *
 * @param items      What the frame was drawn into; its items `from`…`to` are its own.
 * @param from       The first of the frame's items.
 * @param x          The frame's left edge.
 * @param topYUp     The frame's top, y-up.
 * @param block      The frame: its size and the float that keeps text off it.
 * @param pageHeight The page's height, for the flip to the page frame.
 */
function clipTextFrameItems(
  items: Array<PageItem>,
  from: number,
  x: number,
  topYUp: number,
  block: { readonly widthPt: number; readonly heightPt: number; readonly float?: FloatAnchor },
  pageHeight: number,
): void {
  const off = block.float?.wrapDist;
  clipDropCapItems(
    {
      items,
      from,
      to: items.length,
      x0: x - (off?.leftPt ?? 0),
      x1: x + block.widthPt + (off?.rightPt ?? 0),
      topYUp,
      footYUp: topYUp - block.heightPt,
    },
    pageHeight,
  );
}

// §17.3.1.11 — how far past a text frame's sides Word sets its side rules.
const FRAME_RULE_OUT_PT = 1.5;

/**
 * §17.3.1.11/24 — how far past its text a box's side rule stands, as Word for
 * Mac draws it: 1.5 pt and the rule's `w:space`, each cut to whole dots of its
 * 300 dpi grid (wholeDots), so 1.44 pt and 3.84 for a space of 4 pt (fn-bdr
 * pA–pK: a paragraph's; fn-fr5 bA–bC: a frame's), and 1.44 pt on a side with
 * no rule (pE, pF). The text itself stays where the whole points set it.
 *
 * @param edge The side's rule, if any.
 * @returns The distance from the text to the rule's inner edge.
 */
function boxRuleOut(edge: Border | undefined): number {
  return wholeDots(FRAME_RULE_OUT_PT) + (edge ? wholeDots(edge.spacePt ?? 0) : 0);
}

/**
 * §17.3.1.24/31 — the rules and the shading a text frame's first paragraph
 * paints around the box (see {@link frameChrome}).
 */
interface FrameChrome {
  /** The sides that are ruled, each its own rule. */
  readonly rules: Readonly<Partial<Record<'top' | 'bottom' | 'left' | 'right', Border>>>;
  /** The shading, and how far past the frame's sides it reaches. */
  readonly shade?: {
    readonly colorHex: string;
    readonly outLeftPt: number;
    readonly outRightPt: number;
  };
}

/** How deep a frame's rule is drawn: its width, a double's three lines in all. */
const frameRuleDepth = (edge: Border): number => edge.width ?? 0.75;

/**
 * §17.3.4 `w:shadow` — how much room a paragraph's top or bottom rule keeps
 * for its shadow: as much as the rule is deep, as Word for Mac sets it (our
 * probes sA–sG at w:sz 4, 12 and 24, single and double): under a bottom rule
 * the shadow is drawn there (see shadowRuleItems), over a top rule the room
 * stays empty. Nothing for a rule without one.
 *
 * @param edge The rule, if any.
 * @returns The room, in points.
 */
const ruleShadow = (edge: Border | undefined): number =>
  edge?.shadow === true ? frameRuleDepth(edge) : 0;

/**
 * §17.3.1.24/31 — what a text frame's first paragraph paints around the box,
 * as Word for Mac paints it (probes fn-fr5 bA–bF and fn-fr7 rA–rP, a frame
 * 2880 tw wide over Arial 11). Each side that is ruled is ruled on its own,
 * at its own width, colour and pattern. The top and bottom rules lie INSIDE
 * the box, at its top and foot, and the text keeps their depth and `w:space`
 * off them (rA–rI: an auto box grows by them; `exact` and `atLeast` heights
 * hold them). The side rules stand 1.5 pt and their `w:space` out from the
 * frame's sides, each cut to whole dots (boxRuleOut), between the top and
 * bottom rules, which run the whole width out to the side rules' outer edges,
 * or 1.44 pt past the text on a side with none, whatever its hSpace (rJ).
 * The shading fills the box between the top and bottom rules, and its sides
 * reach 1.44 pt past the text where there is a side rule — and the RIGHT
 * rule's `w:space` more, on both sides: Word for Mac's shading of a frame
 * ruled 2 pt off on the left and 6 on the right runs past its left rule (rN),
 * and one ruled 6 and 2 stops short of it (rO). A side without a rule is
 * shaded as far as an unruled frame's, 1.44 pt where hSpace leaves it room
 * (fM–fO, fH: 0.48 pt at hSpace 10 tw, none at 0).
 *
 * @param frame The frame.
 * @param lead  Its first paragraph's properties.
 * @returns What it paints, or undefined where it paints nothing.
 */
function frameChrome(
  frame: FrameProperties,
  lead: ParagraphProperties | undefined,
): FrameChrome | undefined {
  const ruled = (edge: Border | undefined): Border | undefined =>
    edge && edge.style !== 'none' ? edge : undefined;
  const top = ruled(lead?.borders?.top);
  const bottom = ruled(lead?.borders?.bottom);
  const left = ruled(lead?.borders?.left);
  const right = ruled(lead?.borders?.right);
  const rules = {
    ...(top ? { top } : {}),
    ...(bottom ? { bottom } : {}),
    ...(left ? { left } : {}),
    ...(right ? { right } : {}),
  };
  const colorHex = lead?.shading?.colorHex;
  const shaded = colorHex !== undefined && colorHex !== 'auto';
  if (!shaded && Object.keys(rules).length === 0) return undefined;
  const unruled = wholeDots(Math.min(frame.hSpacePt ?? 0, FRAME_RULE_OUT_PT));
  const ruledOut = boxRuleOut(right);
  return {
    rules,
    ...(shaded
      ? {
          shade: {
            colorHex,
            outLeftPt: left ? ruledOut : unruled,
            outRightPt: right ? ruledOut : unruled,
          },
        }
      : {}),
  };
}

/**
 * A frame's {@link FrameChrome} as page items, for the box of `widthPt` ×
 * `heightPt` whose text starts at `x` and whose foot is at `bottomYUp`.
 *
 * @param shadows Whether to draw the shadows its right and bottom rules cast (a paragraph's box; see shadowRuleItems).
 * @returns The shading, then the rules, in paint order.
 */
function frameChromeItems(
  chrome: FrameChrome,
  x: number,
  bottomYUp: number,
  widthPt: number,
  heightPt: number,
  pageHeight: number,
  shadows = false,
): Array<PageItem> {
  const { top, bottom, left, right } = chrome.rules;
  const depth = (edge: Border | undefined): number => (edge ? frameRuleDepth(edge) : 0);
  // A side drawn in strokes is a band of whole dots out from its inner edge
  // (sp d0–d2: wholeDots); a side in lines keeps its depth.
  const sideDepth = (edge: Border | undefined): number =>
    edge?.strokes ? wholeDots(depth(edge)) : depth(edge);
  const out = (edge: Border | undefined): number => boxRuleOut(edge) + sideDepth(edge);
  const topY = pageHeight - (bottomYUp + heightPt); // the box's top, y down
  const innerTop = topY + depth(top);
  const innerHeight = Math.max(0, heightPt - depth(top) - depth(bottom));
  const items: Array<PageItem> = [];
  if (chrome.shade) {
    items.push({
      type: 'fill',
      x: pt(x - chrome.shade.outLeftPt),
      y: pt(innerTop),
      width: pt(widthPt + chrome.shade.outLeftPt + chrome.shade.outRightPt),
      height: pt(innerHeight),
      fillColorHex: chrome.shade.colorHex,
    });
  }
  const rule = (
    side: 'top' | 'bottom' | 'left' | 'right',
    edge: Border,
    at: { x: number; y: number; width: number; height: number },
  ): PageItem => ({
    type: 'border',
    side,
    x: pt(at.x),
    y: pt(at.y),
    width: pt(at.width),
    height: pt(at.height),
    borderSizePt: frameRuleDepth(edge),
    borderColorHex: edge.colorHex ?? '000000',
    ...(edge.style !== 'single'
      ? { borderStyle: edge.style, ...paragraphRuleDash(edge.style, frameRuleDepth(edge)) }
      : {}),
    exactEnds: true,
  });
  // The top and bottom rules run the whole width and take the corners, a
  // patterned top rule aside (below).
  const x0 = x - out(left);
  const x1 = x + widthPt + out(right);
  const footY = topY + heightPt;
  if (shadows) items.push(...shadowRuleItems(chrome.rules, x0, x1, topY, footY));
  // A rule drawn in strokes is a shape in its band (stroked-rules.ts), in the
  // pieces Word for Mac draws it in (sp d0–d2): a side meeting a top in the
  // pattern takes the corner and runs up through the top's band, and the top
  // stops at the side's inner edge; the bottom takes its corners from the
  // sides. Word paints each corner twice, which darkens it; so do we.
  const strokes: Array<PageItem> = [];
  const lined = (side: 'top' | 'bottom' | 'left' | 'right', band: RuleBand): boolean => {
    const edge = chrome.rules[side];
    if (!edge?.strokes) return edge !== undefined;
    strokes.push(strokedRuleItem(edge.strokes, side, band, edge.colorHex ?? '000000'));
    return false;
  };
  const meets = (a: 'top' | 'bottom', b: 'left' | 'right'): boolean => {
    const pattern = chrome.rules[a]?.strokes;
    return pattern !== undefined && pattern === chrome.rules[b]?.strokes;
  };
  const sideTop = innerTop;
  const sideFoot = innerTop + innerHeight;
  const topBand = { y0: topY, y1: innerTop };
  const footBand = { y0: footY - depth(bottom), y1: footY };
  const leftBand = { x0, x1: x0 + sideDepth(left) };
  const rightBand = { x0: x1 - sideDepth(right), x1 };
  // Each corner once more, in the rule that takes it.
  if (meets('top', 'left')) lined('left', { ...leftBand, ...topBand });
  if (meets('top', 'right')) lined('right', { ...rightBand, ...topBand });
  if (meets('bottom', 'left')) lined('bottom', { ...leftBand, ...footBand });
  if (meets('bottom', 'right')) lined('bottom', { ...rightBand, ...footBand });
  const drawn = {
    ...(lined('top', {
      x0: meets('top', 'left') ? leftBand.x1 : x0,
      x1: meets('top', 'right') ? rightBand.x0 : x1,
      ...topBand,
    })
      ? { top }
      : {}),
    ...(lined('bottom', { x0, x1, ...footBand }) ? { bottom } : {}),
    ...(lined('left', { ...leftBand, y0: meets('top', 'left') ? topY : sideTop, y1: sideFoot })
      ? { left }
      : {}),
    ...(lined('right', { ...rightBand, y0: meets('top', 'right') ? topY : sideTop, y1: sideFoot })
      ? { right }
      : {}),
  };
  // A box with a rule of more than one line on any side is drawn in rings,
  // a double's as a compound pattern's (c00: its lines meet at the corners).
  if (Object.values(drawn).some((edge) => edge.parts || edge.style === 'double')) {
    items.push(...ringRuleItems(drawn, x0, x1, topY, footY), ...strokes);
    return items;
  }
  // A patterned top rule leaves its corners to the side rules, which run on
  // through them: in dash f0–f4 Word's tile at each top corner of a box holds
  // the side's dashes and gaps, and the top's stop at the sides' inner edges.
  // The bottom rule keeps its corners, as it does in every pattern (the bottom
  // corners' tiles hold its dashes).
  const topOpen =
    drawn.top !== undefined &&
    paragraphRuleDash(drawn.top.style, frameRuleDepth(drawn.top)).dashPt !== undefined;
  const sideFrom = topOpen ? topY : innerTop;
  const sideTo = innerTop + innerHeight;
  if (drawn.top) {
    const from = topOpen && drawn.left ? x0 + sideDepth(left) : x0;
    const to = topOpen && drawn.right ? x1 - sideDepth(right) : x1;
    const at = topY + depth(top) / 2;
    items.push(rule('top', drawn.top, { x: from, y: at, width: to - from, height: 0 }));
  }
  if (drawn.bottom) {
    const at = footY - depth(bottom) / 2;
    items.push(rule('bottom', drawn.bottom, { x: x0, y: at, width: x1 - x0, height: 0 }));
  }
  if (drawn.left) {
    const at = x - out(left) + depth(left) / 2;
    items.push(
      rule('left', drawn.left, { x: at, y: sideFrom, width: 0, height: sideTo - sideFrom }),
    );
  }
  if (drawn.right) {
    const at = x + widthPt + out(right) - depth(right) / 2;
    items.push(
      rule('right', drawn.right, { x: at, y: sideFrom, width: 0, height: sideTo - sideFrom }),
    );
  }
  items.push(...strokes);
  return items;
}

/**
 * §17.3.4 `w:shadow` — the shadows a paragraph's box casts, as Word for Mac
 * draws them (our probes sA–sG): a solid line as deep as the rule casting it,
 * in its colour, right of the right rule from the top rule's inner edge down
 * past the bottom rule by its depth, and under the bottom rule from the left
 * rule's inner edge right past the right rule by its depth, a double's as one
 * line as deep as all three of its parts. Neither a top nor a left rule casts
 * one.
 *
 * @param rules The box's rules.
 * @param x0 The box's left: the left rule's outer edge.
 * @param x1 Its right: the right rule's outer edge.
 * @param y0 Its top, y down: the top rule's outer edge.
 * @param y1 Its foot, y down: the bottom rule's outer edge.
 * @returns The shadows, under the rules in paint order.
 */
function shadowRuleItems(
  rules: FrameChrome['rules'],
  x0: number,
  x1: number,
  y0: number,
  y1: number,
): Array<PageItem> {
  const { top, bottom, left, right } = rules;
  const items: Array<PageItem> = [];
  if (right?.shadow === true) {
    const d = frameRuleDepth(right);
    const from = y0 + (top ? frameRuleDepth(top) : 0);
    // A part of the box with no bottom rule (one that goes on below) leaves
    // the shadow to the part that has it.
    const to = y1 + (bottom ? d : 0);
    items.push({
      type: 'border',
      side: 'right',
      x: pt(x1 + d / 2),
      y: pt(from),
      width: pt(0),
      height: pt(Math.max(0, to - from)),
      borderSizePt: d,
      borderColorHex: right.colorHex ?? '000000',
      exactEnds: true,
    });
  }
  if (bottom?.shadow === true) {
    const d = frameRuleDepth(bottom);
    const from = x0 + (left ? frameRuleDepth(left) : 0);
    items.push({
      type: 'border',
      side: 'bottom',
      x: pt(from),
      y: pt(y1 + d / 2),
      width: pt(Math.max(0, x1 + d - from)),
      height: pt(0),
      borderSizePt: d,
      borderColorHex: bottom.colorHex ?? '000000',
      exactEnds: true,
    });
  }
  return items;
}

/**
 * Whether two rules are the same rule: one pattern, weight and colour.
 *
 * @param a A rule.
 * @param b Another.
 * @returns Whether they are drawn alike.
 */
function sameRule(a: Border, b: Border): boolean {
  const colour = (x: Border): string => (x.colorHex ?? '000000').toLowerCase();
  return (
    a.style === b.style &&
    borderWeight(a) === borderWeight(b) &&
    colour(a) === colour(b) &&
    (a.parts ?? []).join() === (b.parts ?? []).join() &&
    (a.partColorsHex ?? []).join() === (b.partColorsHex ?? []).join() &&
    a.strokes === b.strokes
  );
}

/**
 * Whether a rule is another drawn the other way round: of one weight and
 * colour, its lines and gaps (and their colours) the other's from the far
 * edge, as `thinThickLargeGap` is `thickThinLargeGap`'s.
 *
 * @param a A rule.
 * @param b Another.
 * @returns Whether `a` is `b` turned about.
 */
function mirroredRule(a: Border, b: Border): boolean {
  const colour = (x: Border): string => (x.colorHex ?? '000000').toLowerCase();
  return (
    a.parts !== undefined &&
    b.parts !== undefined &&
    borderWeight(a) === borderWeight(b) &&
    colour(a) === colour(b) &&
    a.parts.join() === [...b.parts].reverse().join() &&
    (a.partColorsHex ?? []).join() === [...(b.partColorsHex ?? [])].reverse().join() &&
    a.strokes === b.strokes
  );
}

/**
 * How many lines a rule draws (ruleLines): none for an absent rule.
 *
 * @param b The rule, if any.
 * @returns Its count of lines.
 */
function ruleLineCount(b: Border | undefined): number {
  return borderWeight(b) > 0 ? ruleLines(b!, 'top').length : 0;
}

/**
 * A rule's lines from its outer edge in, each where it starts, how wide it is
 * and its colour: a compound or 3-D pattern's (Border.parts, partColorsHex),
 * a double's three thirds, or the one line of any other.
 *
 * @param edge The rule.
 * @param side The side it rules, which says which edge is its outer one.
 * @returns Its lines, outermost first.
 */
function ruleLines(
  edge: Border,
  side: 'top' | 'bottom' | 'left' | 'right',
): Array<{
  readonly from: number;
  readonly width: number;
  readonly solid: boolean;
  readonly colorHex: string;
}> {
  const depth = frameRuleDepth(edge);
  const parts =
    edge.parts ?? (edge.style === 'double' ? [depth / 3, depth / 3, depth / 3] : [depth]);
  const color = edge.colorHex ?? '000000';
  const tinted = parts.map((w, i) => ({ w, color: edge.partColorsHex?.[i / 2] ?? color }));
  // The parts run from the top or left edge: outside in on the top and left,
  // inside out on the bottom and right.
  const inward = side === 'top' || side === 'left' ? tinted : [...tinted].reverse();
  const lines: Array<{ from: number; width: number; solid: boolean; colorHex: string }> = [];
  let at = 0;
  inward.forEach(({ w, color: colorHex }, i) => {
    if (i % 2 === 0) lines.push({ from: at, width: w, solid: parts.length > 1, colorHex });
    at += w;
  });
  return lines;
}

/**
 * §17.18.2 — the rules of a box with a double or a compound pattern on any
 * side, as Word for Mac draws them (our probes of each at `w:sz` 4, 12 and 24): in
 * rings, the k-th line from the outside of each side running to the outer
 * edges of the k-th lines of the two sides beside it, so that a double's or a
 * thin-thick's lines meet theirs at the corners. A side without a k-th line
 * gives its innermost; a side without a rule, the box's edge. A 3-D pattern's
 * three lines are rings too, each in its own colour, the top's and bottom's
 * over the sides' where they cross (sp d3/d4).
 *
 * @param rules The box's rules.
 * @param x0 The box's left: the left rule's outer edge.
 * @param x1 Its right: the right rule's outer edge.
 * @param y0 Its top, y down: the top rule's outer edge.
 * @param y1 Its foot, y down: the bottom rule's outer edge.
 * @returns The rules, one item a line.
 */
function ringRuleItems(
  rules: FrameChrome['rules'],
  x0: number,
  x1: number,
  y0: number,
  y1: number,
): Array<PageItem> {
  const lines = {
    top: rules.top ? ruleLines(rules.top, 'top') : [],
    bottom: rules.bottom ? ruleLines(rules.bottom, 'bottom') : [],
    left: rules.left ? ruleLines(rules.left, 'left') : [],
    right: rules.right ? ruleLines(rules.right, 'right') : [],
  };
  // How far in from the box's edge on a side the k-th ring's outer edge is.
  const ringIn = (side: keyof typeof lines, k: number): number => {
    const of = lines[side];
    return of.length === 0 ? 0 : of[Math.min(k, of.length - 1)]!.from;
  };
  const items: Array<PageItem> = [];
  // The sides' lines before the top's and bottom's, which so take the corners
  // where their colours differ (sp d3: an emboss's light top line over its
  // black right one at the top right corner).
  for (const side of ['left', 'right', 'top', 'bottom'] as const) {
    const edge = rules[side];
    if (!edge) continue;
    lines[side].forEach((line, k) => {
      const mid = line.from + line.width / 2;
      const across = side === 'top' || side === 'bottom';
      const from = across ? x0 + ringIn('left', k) : y0 + ringIn('top', k);
      const to = across ? x1 - ringIn('right', k) : y1 - ringIn('bottom', k);
      const at =
        side === 'top'
          ? y0 + mid
          : side === 'bottom'
            ? y1 - mid
            : side === 'left'
              ? x0 + mid
              : x1 - mid;
      items.push({
        type: 'border',
        side,
        x: pt(across ? from : at),
        y: pt(across ? at : from),
        width: pt(across ? Math.max(0, to - from) : 0),
        height: pt(across ? 0 : Math.max(0, to - from)),
        borderSizePt: line.width,
        borderColorHex: line.colorHex,
        ...(!line.solid && edge.style !== 'single'
          ? { borderStyle: edge.style, ...paragraphRuleDash(edge.style, line.width) }
          : {}),
        exactEnds: true,
      });
    });
  }
  return items;
}

/** The text's edges on a page and the page's size, in points, y down. */
interface PageFrame {
  readonly width: number;
  readonly height: number;
  readonly textLeft: number;
  readonly textRight: number;
  readonly textTop: number;
  readonly textBottom: number;
}

/**
 * A page's rule as Word for Mac draws it: its depth and each of its lines and
 * gaps in whole dots of its 300 dpi grid (wholeDots), a line a dot at least
 * (our probes pgb g0–g5, pgb3 h0–h2: a 3 pt single 2.88 deep, a double's
 * 0.75 pt lines and gap 0.72 each, a 3-D rule's 1.5 and 3 pt lines 1.44 and
 * 2.88, a wave's 3.75 pt band 3.6).
 *
 * @param edge The rule.
 * @returns It on the grid.
 */
function pageRuleOnDots(edge: Border): Border {
  const line = (w: number): number => (w > 0 ? Math.max(WORD_PDF_GRID_PT, wholeDots(w)) : 0);
  if (edge.parts) {
    const parts = edge.parts.map((w, i) => pt(i % 2 === 0 ? line(w) : wholeDots(w)));
    return { ...edge, parts, width: pt(parts.reduce((sum, w) => sum + w, 0)) };
  }
  return { ...edge, width: pt(line(edge.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT)) };
}

/**
 * A page rule's dashes (from a dash, each mark followed by its gap) as Word
 * for Mac lays them from the paper's edge: not always from the dash. Word
 * finds the mark of the pattern laid from the edge that the inner edge of the
 * rule's corner square falls on or past (the last mark starting at or before
 * it, its gap included), and lays the pattern from the edge starting with
 * that mark instead. So a dotDash whose square ends 9 widths or more past a
 * whole period starts each period with its dot, and a dotDotDash with its
 * first dot from 7 widths and its second from 11. Fits all 42 pages of our
 * probes pgb8 k2–k9 and pgb9 q0–q1 (B − S from 0.67 to 14.72 widths); a
 * pattern of one mark (dashed, dotted, dashSmallGap) never moves.
 *
 * @param dashPt The pattern, from its dash.
 * @param at     The inner edge of the rule's corner square, from the edge.
 * @returns The pattern from the mark Word starts each period with.
 */
function wordPageDashes(dashPt: ReadonlyArray<number>, at: number): ReadonlyArray<number> {
  const period = dashPt.reduce((sum, len) => sum + len, 0);
  if (!(period > 0) || dashPt.length < 4) return dashPt;
  const into = ((at % period) + period) % period;
  let mark = 0;
  for (let i = 0, start = 0; i < dashPt.length; start += dashPt[i]!, i++) {
    if (i % 2 === 0 && start <= into + 1e-6) mark = i;
  }
  return mark === 0 ? dashPt : [...dashPt.slice(mark), ...dashPt.slice(0, mark)];
}

/**
 * §17.6.10 — a page's rules, as Word for Mac draws them (our probes pgb
 * g0–g5, pgb3 h0–h2 and pgb4 h3–h5: each pattern round a Letter page, offset
 * from the page at w:space 24 and from the text at 4, each side its own
 * colour). Each rule hangs from the line its space puts it on, that line on
 * the dot nearest it (nearestDot): in from the paper's edge, out from the
 * text's, its depth in whole dots (pageRuleOnDots) — a 3 pt single from 24
 * to 26.88 pt in, or from 65.04 to 67.92 round a 1-inch margin 4 pt off. A
 * side without a rule is the paper's edge or the text's, where the rules
 * beside it end. The top and the bottom run the whole width and take the
 * corners over the sides, as Word paints each corner in the side's colour and
 * then in the top's or the bottom's. Where a rule drawn in strokes or in
 * dashes meets a corner, the corner is a square as deep as the two rules, and
 * the pattern runs between the squares, its dashes as long as the rule is deep
 * (pgb8 k0–k6: each dashed pattern at w:sz 4 to 24), save under the
 * 'libreoffice' profile, where a dashed rule is LibreOffice's, 8 on and 2.5
 * off at any width and across the corners; a double or a compound rule is
 * drawn in rings (ringRuleItems), and a 3-D one's corners in each side's own
 * colour rather than in its shades, its shades where its colour is auto
 * (h0–h2). We hung every rule astride its line, ran each across the corners in
 * turn, and gave a 3-D one's corners its shades.
 *
 * @param borders      The page's rules.
 * @param fromText     Whether their space is measured from the text.
 * @param page         The page.
 * @param libreOffice  Whether to dash a rule as LibreOffice does.
 * @returns The rules, in paint order.
 */
function pageBorderItems(
  borders: CellBorders,
  fromText: boolean,
  page: PageFrame,
  libreOffice = false,
): Array<PageItem> {
  type Side = 'top' | 'bottom' | 'left' | 'right';
  const sides: ReadonlyArray<Side> = ['left', 'right', 'top', 'bottom'];
  const ruled: Partial<Record<Side, Border>> = {};
  for (const side of sides) {
    const edge = borders[side];
    if (edge && edge.style !== 'none') ruled[side] = pageRuleOnDots(edge);
  }
  const depth = (side: Side): number => {
    const edge = ruled[side];
    return edge ? frameRuleDepth(edge) : 0;
  };
  const space = (side: Side): number => ruled[side]?.spacePt ?? 0;
  const shadowed = (side: Side): boolean => ruled[side]?.shadow === true;
  // A side that casts a shadow keeps room for it as deep as its rule, outside
  // it: its band is twice as deep, its rule in the inner half (pgb5 h7–h13).
  const reach = (side: Side): number => depth(side) * (shadowed(side) ? 2 : 1);
  // The box's outer edges: each band's line from the paper's edge, or its
  // depth out past its line from the text.
  const bx0 = fromText
    ? nearestDot(page.textLeft - space('left')) - reach('left')
    : nearestDot(space('left'));
  const bx1 = fromText
    ? nearestDot(page.textRight + space('right')) + reach('right')
    : nearestDot(page.width - space('right'));
  const by0 = fromText
    ? nearestDot(page.textTop - space('top')) - reach('top')
    : nearestDot(space('top'));
  const by1 = fromText
    ? nearestDot(page.textBottom + space('bottom')) + reach('bottom')
    : nearestDot(page.height - space('bottom'));
  // The rules' box, in from the room each shadow keeps.
  const x0 = bx0 + (shadowed('left') ? depth('left') : 0);
  const x1 = bx1 - (shadowed('right') ? depth('right') : 0);
  const y0 = by0 + (shadowed('top') ? depth('top') : 0);
  const y1 = by1 - (shadowed('bottom') ? depth('bottom') : 0);
  const band = (side: Side): RuleBand =>
    side === 'top'
      ? { x0, x1, y0, y1: y0 + depth('top') }
      : side === 'bottom'
        ? { x0, x1, y0: y1 - depth('bottom'), y1 }
        : side === 'left'
          ? { x0, x1: x0 + depth('left'), y0, y1 }
          : { x0: x1 - depth('right'), x1, y0, y1 };
  const out: Array<PageItem> = [];
  const rings: Partial<Record<Side, Border>> = {};
  const patterns: Array<PageItem> = [];
  const stroked = (side: Side): boolean => ruled[side]?.strokes !== undefined;
  // A rule in strokes or in dashes, which meets a corner in a square.
  const patterned = (side: Side): boolean =>
    stroked(side) ||
    (!libreOffice && paragraphRuleDash(ruled[side]?.style, 1).dashPt !== undefined);
  // A double or a compound rule on any side rings the page, and every rule in
  // lines with it, so that the top and the bottom take the corners over them.
  const ringed = sides.some((side) => ruled[side]?.parts || ruled[side]?.style === 'double');
  for (const side of sides) {
    const edge = ruled[side];
    if (!edge) continue;
    if (ringed && !edge.strokes) {
      rings[side] = edge;
      continue;
    }
    const b = band(side);
    const across = side === 'top' || side === 'bottom';
    const d = depth(side);
    const dashes = edge.strokes || libreOffice ? {} : paragraphRuleDash(edge.style, d);
    if (edge.strokes || dashes.dashPt) {
      // Between the squares of the corners it meets (below). Word clips each
      // pattern to whole points, a point short of each square's inner edge
      // rounded and no further out than the box, and paints the top's corners
      // and rule, then the sides, then the bottom's corners and rule: so a
      // pattern shows past the square it starts from, a side's in its own
      // colour over the top's, from 26 where the square ends at 26.88 and from
      // 28 where it ends at 29.04 (pgb g0–g2; h4 over a single top), a dashed
      // rule's white gaps over any (pgb8 k0–k6). Each end runs into the square
      // painted over it.
      const start = across ? b.x0 : b.y0;
      const corner = depth(across ? 'left' : 'top');
      const from = corner > 0 ? Math.max(start, Math.round(start + corner - 1)) : start;
      const to = across ? b.x1 - depth('right') : b.y1 - depth('bottom');
      if (edge.strokes) {
        patterns.push(
          strokedRuleItem(
            edge.strokes,
            side,
            across ? { ...b, x0: from, x1: to } : { ...b, y0: from, y1: to },
            edge.colorHex ?? '000000',
            true,
          ),
        );
      } else {
        // A dashed rule's dashes grow with its depth, and its gaps are white,
        // as a paragraph's are: half a point dashed is 1.92 on and 1.92 off,
        // three points 11.52 and 11.52, from the paper's edge (k0, k5); a
        // dot-dash from the mark its corner square ends on (wordPageDashes).
        patterns.push({
          type: 'border',
          side,
          x: pt(across ? from : b.x0 + d / 2),
          y: pt(across ? b.y0 + d / 2 : from),
          width: pt(across ? to - from : 0),
          height: pt(across ? 0 : to - from),
          borderSizePt: d,
          borderColorHex: edge.colorHex ?? '000000',
          borderStyle: edge.style,
          exactEnds: true,
          ...dashes,
          ...(dashes.dashPt ? { dashPt: wordPageDashes(dashes.dashPt, start + corner) } : {}),
        });
      }
      continue;
    }
    const item: BorderItem = {
      type: 'border',
      side,
      x: pt(across ? b.x0 : b.x0 + d / 2),
      y: pt(across ? b.y0 + d / 2 : b.y0),
      width: pt(across ? b.x1 - b.x0 : 0),
      height: pt(across ? 0 : b.y1 - b.y0),
      borderSizePt: d,
      borderColorHex: edge.colorHex ?? '000000',
      ...(edge.style !== 'single' ? { borderStyle: edge.style } : {}),
      exactEnds: true,
    };
    out.push(...(patternedRuleItems(item, edge) ?? [item]));
  }
  out.push(...ringRuleItems(rings, x0, x1, y0, y1));
  // The corners: a square where a rule in strokes or in dashes meets one, in
  // the side's colour and then in the top's or the bottom's (g0–g2, k0–k6); a
  // 3-D rule's rings
  // in each side's colour, the side's first (g3, h2).
  for (const across of ['top', 'bottom'] as const) {
    for (const down of ['left', 'right'] as const) {
      const a = ruled[across];
      const s = ruled[down];
      if (!a || !s) continue;
      const cx0 = down === 'left' ? x0 : x1 - depth(down);
      const cx1 = down === 'left' ? x0 + depth(down) : x1;
      const cy0 = across === 'top' ? y0 : y1 - depth(across);
      const cy1 = across === 'top' ? y0 + depth(across) : y1;
      if (patterned(across) || patterned(down)) {
        out.push(rulePiece(cx0, cy0, cx1, cy1, s.colorHex ?? '000000'));
        out.push(rulePiece(cx0, cy0, cx1, cy1, a.colorHex ?? '000000'));
      } else if (rings[across]?.partColorsHex || rings[down]?.partColorsHex) {
        out.push(
          ...pageRingCorner(rings[across], rings[down], across, down, { cx0, cx1, cy0, cy1 }),
        );
      }
    }
  }
  out.push(...patterns);
  out.push(...pageShadowItems(ruled, depth, { bx0, bx1, by0, by1, x0, x1, y0, y1 }));
  return out;
}

/**
 * The shadow a page's rules cast, as Word for Mac draws it (our probes pgb5
 * h7–h13: single, dashed and double rules at 3 and 6 pt, each side its own
 * colour, round a Letter page from its edge and from its text): black, as
 * deep as each rule, in the room the rule keeps outside it — down the right
 * from the top's band to the bottom's, along the foot from the left's band to
 * the right's; at the bottom right the two shadows' ends are the right rule's
 * colour and then the bottom's. A corner where one of its rules casts a
 * shadow and the other does not is the top's or the bottom's across the
 * side's whole band: its rule's colour, black in its shadow's room (h8, h9).
 *
 * @param ruled The page's rules, on the grid.
 * @param depth Each side's rule's depth.
 * @param box   The bands' outer edges and the rules' box inside them.
 * @returns The shadows, to paint over the rules.
 */
function pageShadowItems(
  ruled: Partial<Record<'top' | 'bottom' | 'left' | 'right', Border>>,
  depth: (side: 'top' | 'bottom' | 'left' | 'right') => number,
  box: {
    readonly bx0: number;
    readonly bx1: number;
    readonly by0: number;
    readonly by1: number;
    readonly x0: number;
    readonly x1: number;
    readonly y0: number;
    readonly y1: number;
  },
): Array<PageItem> {
  const { bx0, bx1, by0, by1, x1, y0, y1 } = box;
  const shadowed = (side: 'top' | 'bottom' | 'left' | 'right'): boolean =>
    ruled[side]?.shadow === true;
  if (!(['top', 'bottom', 'left', 'right'] as const).some(shadowed)) return [];
  const reach = (side: 'top' | 'bottom' | 'left' | 'right'): number =>
    depth(side) * (shadowed(side) ? 2 : 1);
  const colorOf = (side: 'top' | 'bottom' | 'left' | 'right'): string =>
    ruled[side]?.colorHex ?? '000000';
  const out: Array<PageItem> = [];
  if (shadowed('right'))
    out.push(rulePiece(x1, by0 + reach('top'), bx1, by1 - reach('bottom'), '000000'));
  if (shadowed('bottom')) {
    const from = shadowed('left') ? bx0 + reach('left') : bx0;
    out.push(rulePiece(from, y1, bx1 - reach('right'), by1, '000000'));
  }
  if (shadowed('right') && shadowed('bottom')) {
    out.push(rulePiece(x1, by1 - reach('bottom'), bx1, by1, colorOf('right')));
    out.push(rulePiece(bx1 - reach('right'), y1, bx1, by1, colorOf('bottom')));
  }
  for (const across of ['top', 'bottom'] as const) {
    for (const down of ['left', 'right'] as const) {
      const a = ruled[across];
      if (!a || !ruled[down] || shadowed(across) === shadowed(down)) continue;
      // Drawn so for a plain rule only; a double's or a pattern's is unmeasured.
      if (a.parts || a.strokes) continue;
      const sx0 = down === 'left' ? bx0 : bx1 - reach(down);
      const sx1 = down === 'left' ? bx0 + reach(down) : bx1;
      const rule = across === 'top' ? [y0, y0 + depth('top')] : [y1 - depth('bottom'), y1];
      out.push(rulePiece(sx0, rule[0]!, sx1, rule[1]!, colorOf(across)));
      if (shadowed(across)) {
        const room = across === 'top' ? [by0, y0] : [y1, by1];
        out.push(rulePiece(sx0, room[0]!, sx1, room[1]!, '000000'));
      }
    }
  }
  // A side without a rule leaves its pieces empty.
  return out.filter((item) => item.type !== 'border' || (item.borderSizePt > 0 && item.width > 0));
}

/**
 * A solid piece of a page's rule, as a rule across it as deep as the piece is
 * tall: so it paints with the rules and in their order, over what it was laid
 * after, where a fill paints under every rule.
 *
 * @param x0       One side of the piece.
 * @param y0       One end of it, y down.
 * @param x1       Its other side.
 * @param y1       Its other end.
 * @param colorHex Its colour.
 * @returns The piece.
 */
function rulePiece(x0: number, y0: number, x1: number, y1: number, colorHex: string): BorderItem {
  const depth = Math.abs(y1 - y0);
  return {
    type: 'border',
    side: 'top',
    x: pt(Math.min(x0, x1)),
    y: pt(Math.min(y0, y1) + depth / 2),
    width: pt(Math.abs(x1 - x0)),
    height: pt(0),
    borderSizePt: depth,
    borderColorHex: colorHex,
    exactEnds: true,
  };
}

/**
 * A corner of a page ruled in rings where a 3-D rule meets it, as Word for
 * Mac paints it (our probes pgb g3, pgb3 h0–h2): the k-th line of the side,
 * then the k-th line of the top or the bottom, each from the outer edge of the
 * other's k-th line to the corner's inner edges — the rings of ringRuleItems —
 * each in its rule's own colour, or its shade where the rule's colour is auto.
 *
 * @param a      The top's or the bottom's rule, if it is ringed.
 * @param s      The side's, if it is ringed.
 * @param across Which of top and bottom.
 * @param down   Which of left and right.
 * @param corner The corner: both rules' depths at the box's corner.
 * @returns The corner's pieces, in paint order.
 */
function pageRingCorner(
  a: Border | undefined,
  s: Border | undefined,
  across: 'top' | 'bottom',
  down: 'left' | 'right',
  corner: { cx0: number; cx1: number; cy0: number; cy1: number },
): Array<PageItem> {
  const aLines = a ? ruleLines(a, across) : [];
  const sLines = s ? ruleLines(s, down) : [];
  // Distances in from the box's outer edges, to the page.
  const xAt = (d: number): number => (down === 'left' ? corner.cx0 + d : corner.cx1 - d);
  const yAt = (d: number): number => (across === 'top' ? corner.cy0 + d : corner.cy1 - d);
  const xIn = down === 'left' ? corner.cx1 : corner.cx0;
  const yIn = across === 'top' ? corner.cy1 : corner.cy0;
  const ringIn = (lines: ReturnType<typeof ruleLines>, k: number): number =>
    lines.length === 0 ? 0 : lines[Math.min(k, lines.length - 1)]!.from;
  const colorOf = (edge: Border, line: { colorHex: string }): string =>
    edge.colorHex ?? line.colorHex;
  const items: Array<PageItem> = [];
  const fill = (fx0: number, fy0: number, fx1: number, fy1: number, colorHex: string): void => {
    items.push(rulePiece(fx0, fy0, fx1, fy1, colorHex));
  };
  const k = Math.max(aLines.length, sLines.length);
  for (let i = 0; i < k; i++) {
    const sl = sLines[i];
    if (s && sl)
      fill(xAt(sl.from), yAt(ringIn(aLines, i)), xAt(sl.from + sl.width), yIn, colorOf(s, sl));
    const al = aLines[i];
    if (a && al)
      fill(xAt(ringIn(sLines, i)), yAt(al.from), xIn, yAt(al.from + al.width), colorOf(a, al));
  }
  return items;
}

/**
 * §17.18.2 — a table's, a cell's or a page's rule in a pattern Word for Mac
 * draws as more than one line or in strokes (Border.parts, Border.strokes),
 * from the item that would draw it as one line astride its edge: each of its
 * lines along the band the item spans, from the band's top or left edge, in
 * its own grey where a 3-D pattern greys them (Border.partColorsHex), or its
 * strokes across the band (strokedRuleItem). Word draws a table's rules in
 * these patterns so, every band from its top or left edge alike, inside the
 * table or round it (our probes tp: 2x2 tables in each pattern at w:sz 4, 12
 * and 24, 3-D at 24 light, mid grey and black down every band and across).
 * Where the lines of two bands meet Word boxes each cell in the line nearest
 * it and rings the table in the outermost one; here they cross, as a
 * double's do.
 *
 * A DrawingML rule's dashes (Border.dashWidths) grow with its width and run
 * from its own start: the one item, with its dashes laid out.
 *
 * @param item   The rule as one line.
 * @param border The rule's pattern.
 * @returns The items that draw it, or `undefined` for a rule of one solid line.
 */
function patternedRuleItems(item: BorderItem, border: Border): Array<PageItem> | undefined {
  if (border.dashWidths) {
    const dashPt = border.dashWidths.map((u) => u * item.borderSizePt);
    return [{ ...item, dashPt, dashFromStart: true }];
  }
  if (!border.parts && !border.strokes) return undefined;
  const depth = item.borderSizePt;
  const across = item.side === 'top' || item.side === 'bottom';
  // The line the item draws stands on the edge of its box on its side.
  const centre =
    item.side === 'top'
      ? item.y
      : item.side === 'bottom'
        ? item.y + item.height
        : item.side === 'left'
          ? item.x
          : item.x + item.width;
  const start = centre - depth / 2;
  if (border.strokes) {
    // Down a side Word cuts the band to whole dots from its left edge (tp
    // t5–t7: a 3 pt wave's band 2.88 wide, its zigzag from the grid line).
    const band: RuleBand = across
      ? { x0: item.x, x1: item.x + item.width, y0: start, y1: start + depth }
      : { x0: start, x1: start + wholeDots(depth), y0: item.y, y1: item.y + item.height };
    return [strokedRuleItem(border.strokes, item.side, band, item.borderColorHex)];
  }
  const { borderStyle: _style, ...solid } = item;
  const out: Array<PageItem> = [];
  let at = start;
  border.parts!.forEach((w, k) => {
    if (k % 2 === 0 && w > 0) {
      const mid = at + w / 2;
      out.push({
        ...solid,
        ...(item.side === 'top'
          ? { y: pt(mid) }
          : item.side === 'bottom'
            ? { y: pt(mid - item.height) }
            : item.side === 'left'
              ? { x: pt(mid) }
              : { x: pt(mid - item.width) }),
        borderSizePt: w,
        borderColorHex: border.partColorsHex?.[k / 2] ?? item.borderColorHex,
      });
    }
    at += w;
  });
  return out;
}

/** A rule across another's end: where its band starts, x or y down, and the rule. */
interface CrossBand {
  readonly at: number;
  readonly border: Border;
}

/**
 * What a table's rule meets at its ends (nestedRuleItems): at each end the
 * rule across it beside the region before the rule (over it or left of it)
 * and beside the one after, and whether that end is the table's side, top or
 * foot; and whether each region is outside the table.
 */
interface RuleNest {
  readonly startBefore: CrossBand | undefined;
  readonly startAfter: CrossBand | undefined;
  readonly endBefore: CrossBand | undefined;
  readonly endAfter: CrossBand | undefined;
  readonly startEdge: boolean;
  readonly endEdge: boolean;
  readonly outsideBefore: boolean;
  readonly outsideAfter: boolean;
  /** A horizontal's: the rule it runs on from, the cell before's along the same line. */
  readonly startJoined?: Border | undefined;
}

/**
 * §17.18.2 — a Word table's rule drawn in strokes (Border.strokes), in the
 * pieces Word for Mac draws it in (our probes tp t5–t7: 2x2 tables in wave,
 * doubleWave and dashDotStroked at w:sz 4, 12 and 24, every piece read in
 * the order Word paints it). Where two rules of the pattern meet, the square
 * their bands share is one rule's: at the table's top corners the side's,
 * which runs up through the top's band; where the top meets a vertical
 * inside the table, the top's; where the foot meets any, the foot's; inside
 * the table and at its sides, the vertical's. The rule that does not take a
 * square stops at its band. Word paints each of the table's four corners
 * twice, which darkens them; so do we. A rule of another kind across an end
 * runs on as before, and the stroked rule over it.
 *
 * @param item    The rule as one line.
 * @param strokes The rule's pattern.
 * @param nest    What it meets at its ends.
 * @returns The shapes that draw it.
 */
function strokedTableRuleItems(
  item: BorderItem,
  strokes: RuleStrokes,
  nest: RuleNest,
): Array<PageItem> {
  const across = item.side === 'top' || item.side === 'bottom';
  const depth = item.borderSizePt;
  const centre =
    item.side === 'top'
      ? item.y
      : item.side === 'bottom'
        ? item.y + item.height
        : item.side === 'left'
          ? item.x
          : item.x + item.width;
  const start = centre - depth / 2;
  const alike = (c: CrossBand | undefined): c is CrossBand => c?.border.strokes === strokes;
  const deep = (c: CrossBand): number => c.border.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT;
  let a: number = across ? item.x : item.y;
  let b: number = across ? item.x + item.width : item.y + item.height;
  // The table's corners this rule takes, to be painted again, along it.
  const corners: Array<readonly [number, number]> = [];
  if (across) {
    // A horizontal meets the vertical of the row below it, or the foot that
    // of its own row.
    const takes = (edge: boolean): boolean => nest.outsideAfter || (nest.outsideBefore && !edge);
    const s = nest.startAfter;
    if (alike(s)) {
      // A T's square is the rule's that ends at it, where one does.
      const joined = !nest.startEdge && nest.startJoined?.strokes === strokes;
      a = takes(nest.startEdge) && !joined ? s.at : s.at + deep(s);
      if (nest.outsideAfter && nest.startEdge) corners.push([s.at, s.at + deep(s)]);
    }
    const e = nest.endAfter;
    if (alike(e)) {
      b = takes(nest.endEdge) ? e.at + deep(e) : e.at;
      if (nest.outsideAfter && nest.endEdge) corners.push([e.at, e.at + deep(e)]);
    }
  } else {
    // A vertical takes the square over its row, but for the top's inside the
    // table.
    const s = nest.startAfter ?? nest.startBefore;
    const side = nest.outsideBefore || nest.outsideAfter;
    if (alike(s) && (!nest.startEdge || side)) {
      a = s.at;
      if (nest.startEdge) corners.push([s.at, s.at + deep(s)]);
    }
  }
  const band = (lo: number, hi: number): RuleBand =>
    across
      ? { x0: lo, x1: hi, y0: start, y1: start + depth }
      : { x0: start, x1: start + wholeDots(depth), y0: lo, y1: hi };
  return [[a, Math.max(a, b)] as const, ...corners].map(([lo, hi]) =>
    strokedRuleItem(strokes, item.side, band(lo, hi), item.borderColorHex),
  );
}

/**
 * §17.18.2 — a Word table's rule of more than one line, a double or a rule in
 * a compound or 3-D pattern (Border.parts), as Word for Mac draws it, in boxes
 * (our probes tp: 2x2 tables in each pattern and in double at w:sz 4, 12 and
 * 24, every piece of the fills measured; td: 3x3 tables with doubles of two
 * weights, compound rules and singles mixed). LibreOffice draws a double so
 * too (its tdf102466.docx: four cell boxes and an empty cross). Its band
 * stands where a rule of one line would, its lines from its top or left edge;
 * the first belongs to the region before the band and the last to the one
 * after. A line that belongs to a cell is a side of that cell's box, closed
 * over the line nearest the cell of the rule across each end (a triple's
 * innermost lines box each cell); one that belongs to the outside rings the
 * table, out to the outer edge of the rule across it at the table's side and
 * through the rules inside it; a line between them, a triple's middle one or
 * a 3-D pattern's grey, is a grid, through every rule across it inside the
 * table and to the middle line of the one at its side. Where a crossing has a
 * rule of one line it is that line's whole depth. A horizontal box side
 * closes the corner over the vertical's line; a vertical one stops at the
 * horizontal's (the squares take the colour of a red insideH crossing a black
 * insideV, td dM). In a 3-D pattern a cell's right side closes its top right
 * corner over its top and its foot its bottom left corner over its left side
 * (tp t8, t9, u0: an emboss's light over its dark at each, an engrave's dark
 * over its light, at w:sz 4, 12 and 24), but at the table's corners the top's
 * and the foot's lines close each corner over the side's, the outer over the
 * outer and the inner over the inner.
 *
 * So meet two rules that are the same, or of one weight inside the table.
 * Where they differ, one runs through the other's band with all its lines
 * and the other stops at the band's edge, all of its lines too: inside the
 * table the heavier (a double of w:sz 12 through one of 4, either way round:
 * td dK, dL); at a T the table's edge, heavier or lighter, of another colour
 * or of another pattern as deep (dC, dD, dM, dN; a thin-thick edge through a
 * thick-thin insideH, dR); at a corner the table's top or foot (as a double
 * top runs over a single side and a single top over a double side, dH, dI,
 * and a double over thin-thick sides of its w:sz, dQ), but that a rule meets
 * at a corner one whose lines are its own the other way round as itself: a
 * box thin-thick on its top and left and thick-thin on its foot and right is
 * ringed at every corner (dO).
 *
 * @param item   The rule as one line.
 * @param border The rule's pattern.
 * @param nest   What it meets at its ends.
 * @returns The items that draw it, or `undefined` for a rule of one solid line.
 */
function nestedRuleItems(
  item: BorderItem,
  border: Border,
  nest: RuleNest,
): Array<PageItem> | undefined {
  if (border.strokes) return strokedTableRuleItems(item, border.strokes, nest);
  if (!border.parts && border.style !== 'double') return patternedRuleItems(item, border);
  const across = item.side === 'top' || item.side === 'bottom';
  const depth = item.borderSizePt;
  const centre =
    item.side === 'top'
      ? item.y
      : item.side === 'bottom'
        ? item.y + item.height
        : item.side === 'left'
          ? item.x
          : item.x + item.width;
  const start = centre - depth / 2;
  const lines = ruleLines(border, 'top');
  const crossLines = (c: CrossBand) => ruleLines(c.border, 'top');
  const crossDepth = (c: CrossBand): number =>
    c.border.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT;
  type Role = 'box' | 'ring' | 'grid';
  // Whether the rule is the table's side, top or foot.
  const edge = nest.outsideBefore || nest.outsideAfter;
  // Whether the rule is a 3-D side meeting the table's top or foot at its
  // corner, whose lines close it over the side's.
  const cornered = (c: CrossBand, crossEdge: boolean): boolean =>
    !across &&
    edge &&
    crossEdge &&
    crossLines(c).length > 1 &&
    (border.partColorsHex !== undefined || c.border.partColorsHex !== undefined);
  // Whether a vertical box side stops at the horizontal line it meets.
  const short = (c: CrossBand, crossEdge: boolean): boolean =>
    !across && ((!border.partColorsHex && !c.border.partColorsHex) || cornered(c, crossEdge));
  // Where a line of the role starts against the rule across its start, and
  // ends against the one across its end.
  const from = (role: Role, c: CrossBand): number => {
    const ls = crossLines(c);
    const last = ls[ls.length - 1]!;
    if (role === 'box') return c.at + last.from + (short(c, nest.startEdge) ? last.width : 0);
    if (role === 'ring' && nest.startEdge) {
      return cornered(c, true) ? c.at + ls[0]!.from + ls[0]!.width : c.at;
    }
    if (role === 'grid' && nest.startEdge && ls.length >= 3) return c.at + ls[1]!.from;
    // Through a rule inside the table, over the whole of its band: the piece
    // before it may end at the band's head or at its middle.
    return c.at;
  };
  const to = (role: Role, c: CrossBand): number => {
    const ls = crossLines(c);
    if (role === 'box') return c.at + ls[0]!.from + (short(c, nest.endEdge) ? 0 : ls[0]!.width);
    if (role === 'ring' && nest.endEdge) {
      return cornered(c, true) ? c.at + ls[ls.length - 1]!.from : c.at + crossDepth(c);
    }
    if (role === 'grid' && nest.endEdge && ls.length >= 3) return c.at + ls[1]!.from + ls[1]!.width;
    return c.at + crossDepth(c);
  };
  // How the rule meets the one across an end: in boxes, running through it,
  // or stopping at its band.
  const meet = (c: CrossBand, crossEdge: boolean): 'box' | 'through' | 'stop' => {
    if (crossLines(c).length === 1 || sameRule(border, c.border)) return 'box';
    if (edge && crossEdge && mirroredRule(border, c.border)) return 'box';
    if (edge || crossEdge) return (edge && crossEdge ? across : edge) ? 'through' : 'stop';
    const own = borderWeight(border);
    const other = borderWeight(c.border);
    return own === other ? 'box' : own > other ? 'through' : 'stop';
  };
  const { borderStyle: _style, ...solid } = item;
  return lines.map((line, k): PageItem => {
    const first = k === 0;
    const role: Role =
      first || k === lines.length - 1
        ? (first ? nest.outsideBefore : nest.outsideAfter)
          ? 'ring'
          : 'box'
        : 'grid';
    // A box's side meets the rules beside its own region.
    const s = first ? (nest.startBefore ?? nest.startAfter) : (nest.startAfter ?? nest.startBefore);
    const e = first ? (nest.endBefore ?? nest.endAfter) : (nest.endAfter ?? nest.endBefore);
    const ms = s && meet(s, nest.startEdge);
    const me = e && meet(e, nest.endEdge);
    const a = !s
      ? across
        ? item.x
        : item.y
      : ms === 'box'
        ? from(role, s)
        : ms === 'through'
          ? s.at
          : s.at + crossDepth(s);
    const b = !e
      ? across
        ? item.x + item.width
        : item.y + item.height
      : me === 'box'
        ? to(role, e)
        : me === 'through'
          ? e.at + crossDepth(e)
          : e.at;
    const mid = start + line.from + line.width / 2;
    return {
      ...solid,
      x: pt(across ? a : mid),
      y: pt(across ? mid : a),
      width: pt(across ? Math.max(0, b - a) : 0),
      height: pt(across ? 0 : Math.max(0, b - a)),
      borderSizePt: line.width,
      borderColorHex: line.colorHex,
      exactEnds: true,
    };
  });
}

// How near a drop cap's foot a line's top stands when it stands at it: the
// noise of the arithmetic (see startsAboveDropCapFoot).
const DROP_CAP_FOOT_PT = 1e-6;

/**
 * §17.3.1.11 — whether a line from `yTop` down `h` starts above a drop cap's
 * foot, and so may run beside it, as Word for Mac decides it: a line that
 * starts below the foot does not, nor one that starts at it (our probe fn-cg
 * gA–gF: a fourth line of 20 pt under a frame of three stands at the
 * margin), unless Word's own sum says otherwise. Word adds the lines' heights
 * from the frame's top in points, one by one, and keeps beside it a line
 * whose sum falls short of the frame's height by no more than that sum's
 * rounding: under a frame of 3 × 414 twips its fourth line of 414 runs beside
 * it, 20.7 + 20.7 + 20.7 coming to less than 62.1, and so for every line
 * height of 3 or 4 twips over a quarter point (probes fn-cq cq00–cq19, all
 * twenty as Word).
 *
 * @param yTop The line's top, y-up.
 * @param h    Its height, the lines above it beside the frame taken as tall.
 * @param cap  The frame's top, y-up, and its height in points as its line gives it.
 * @returns Whether the line starts above the frame's foot.
 */
function startsAboveDropCapFoot(
  yTop: number,
  h: number,
  cap: { readonly topYUp: number; readonly heightPt: number },
): boolean {
  const depth = cap.topYUp - yTop;
  if (Math.abs(depth - cap.heightPt) > DROP_CAP_FOOT_PT) return depth < cap.heightPt;
  // Word's sum is of heights as their twips give them, 414 / 20, where ours
  // may have come to 20.700000000000003 another way.
  const line = asTwips(h);
  const n = line > 0 ? Math.round(depth / line) : 0;
  let sum = 0;
  for (let i = 0; i < n; i++) sum += line;
  return n > 0 && Math.abs(sum - depth) <= DROP_CAP_FOOT_PT && sum < asTwips(cap.heightPt);
}

/** A length that is a whole number of twips, as that number over 20; any other as it is. */
function asTwips(v: number): number {
  const tw = Math.round(v * 20);
  return Math.abs(tw - v * 20) < 1e-6 ? tw / 20 : v;
}

// A preset with no adjust guides of its own: every guide at its default.
const NO_ADJUST: ReadonlyMap<string, number> = new Map();

// How many times the WordArt fit may re-measure before it is taken as settled.
const MAX_FIT_PASSES = 4;

// A text body with every run's size multiplied by `k`. The fit flag stays: the
// next pass measures the scaled text, which may no longer wrap.
function scaleTextBody(text: ShapeTextBody, k: number): ShapeTextBody {
  // The paragraph's mark shrinks with its runs: an empty paragraph is as tall
  // as its mark, and left at full size the blank lines between a slide's
  // bullets took the room the shrink was making, so the words went on
  // shrinking under them.
  const scaleMark = (properties: Paragraph['properties']): Paragraph['properties'] => {
    const mark = properties.runProperties;
    return mark?.fontSizePt === undefined
      ? properties
      : { ...properties, runProperties: { ...mark, fontSizePt: pt(mark.fontSizePt * k) } };
  };
  return {
    ...text,
    content: text.content.map((el: BodyElement) =>
      el.kind === 'paragraph'
        ? {
            ...el,
            paragraph: {
              ...el.paragraph,
              properties: scaleMark(el.paragraph.properties),
              runs: el.paragraph.runs.map((run: Run) => ({
                ...run,
                properties: {
                  ...run.properties,
                  fontSizePt: pt((run.properties.fontSizePt ?? 11) * k),
                },
              })),
            },
          }
        : el,
    ),
  };
}

/**
 * The text of the frames {@link frameShape} made: its paragraphs' rules are the
 * frame's, drawn around it (`frameChrome`), and make no box of their own.
 */
const frameTexts = new WeakSet<ShapeTextBody>();

function frameShape(
  frame: FrameProperties,
  paragraphs: ReadonlyArray<Paragraph>,
  widthPt: number,
  exact: boolean,
): ShapeBlock {
  // §17.3.1.31/24/41 — a frame is a box, and what its FIRST paragraph says
  // about the box is the box's: the shading behind it, the rule around it, and
  // the direction its lines run. fdo76979.docx's side tab is one paragraph of
  // white-on-black reading bottom-to-top, and we drew it flat and unshaded.
  const lead = paragraphs[0]?.properties;
  const vertical =
    lead?.textDirection === 'btLr'
      ? 'vert270'
      : lead?.textDirection === 'tbRl'
        ? 'vert'
        : undefined;
  const chrome = frameChrome(frame, lead);
  const shade = chrome?.shade;
  const { top, bottom, left, right } = chrome?.rules ?? {};
  // The text starts under the top rule and its `w:space` and ends above the
  // bottom one's: the box Word sizes holds them (probes rA–rI).
  const inset = (edge: Border | undefined): number =>
    edge ? frameRuleDepth(edge) + (edge.spacePt ?? 0) : 0;
  // How far a side rule's outer edge stands past the frame's side, which the
  // text beside keeps its hSpace off (rM: each side its own rule's).
  const reach = (edge: Border | undefined): number =>
    edge ? FRAME_RULE_OUT_PT + (edge.spacePt ?? 0) + frameRuleDepth(edge) : 0;
  const text: ShapeTextBody = {
    // The box paints the shading its paragraphs share with the first, once
    // (Word for Mac, probe sF: one fill, the box's).
    content: paragraphs.map((paragraph) => ({
      kind: 'paragraph' as const,
      paragraph:
        shade && paragraph.properties.shading?.colorHex === shade.colorHex
          ? {
              ...paragraph,
              properties: { ...paragraph.properties, shading: { colorHex: 'auto' } },
            }
          : paragraph,
    })),
    // A frame has no inset at its sides: its text starts at its own edge.
    insetLeft: pt(0),
    insetRight: pt(0),
    insetTop: pt(inset(top)),
    insetBottom: pt(inset(bottom)),
    ...(vertical ? { vertical } : {}),
    ...(exact ? {} : { autoFit: true as const }),
  };
  frameTexts.add(text);
  return {
    width: pt(widthPt),
    height: pt(exact ? (frame.heightPt ?? 0) : 0),
    // The box draws nothing itself: its shading and rules are painted at the
    // size it settles on (`frameChrome`).
    geometry: { kind: 'custom', custom: { pathWidth: 0, pathHeight: 0, commands: [] } },
    fill: { kind: 'none' },
    float: frameFloat(frame, widthPt, { left: reach(left), right: reach(right) }),
    paragraphProperties: {},
    text,
  };
}

/** §17.3.1.11 → §20.4.2.3: the frame's anchor, in the terms floats are placed in. */
/**
 * `wps:linkedTxbx` — carry each chain's overflow from one box to the next.
 * The words all live in the chain's FIRST box; a box shows as many of its lines
 * as its height holds and hands the rest on, so LinkedTextBoxes.docx reads down
 * one column and continues at the top of the other. A box that ends a chain
 * keeps whatever is left, overflowing as it would have anyway.
 *
 * The lines are broken at the first box's width, so a chain of boxes of
 * different widths sets its later columns to the wrong measure; re-breaking
 * needs the source paragraphs split at the carry point, which the laid-out
 * lines no longer know.
 */
function flowLinkedTextBoxes(blocks: Array<LaidOutBlock>): void {
  const chains = new Map<string, Array<number>>();
  blocks.forEach((b, i) => {
    if (b.kind !== 'shape' || !b.textChain) return;
    const at = chains.get(b.textChain.id) ?? [];
    at.push(i);
    chains.set(b.textChain.id, at);
  });
  for (const indices of chains.values()) {
    if (indices.length < 2) continue;
    // Document order is not chain order: a continuation may be written first.
    indices.sort((a, b) => {
      const sa = (blocks[a] as ShapeBlockLaidOut).textChain?.seq ?? 0;
      const sb = (blocks[b] as ShapeBlockLaidOut).textChain?.seq ?? 0;
      return sa - sb;
    });
    let carried: Array<LineWithExtras> = [];
    indices.forEach((idx, n) => {
      const box = blocks[idx] as ShapeBlockLaidOut;
      const all = n === 0 ? boxLines(box) : carried;
      const last = n === indices.length - 1;
      const room = box.heightPt - box.insetTopPt - box.insetBottomPt;
      const kept: Array<LineWithExtras> = [];
      let used = n === 0 ? (box.textLeadPt ?? 0) : 0;
      for (const l of all) {
        const h = computeLineHeight(l.line, l.line.resolved) + l.gapPt;
        if (!last && kept.length > 0 && used + h > room) break;
        kept.push(l);
        used += h;
      }
      carried = all.slice(kept.length);
      blocks[idx] = rebuildBoxLines(box, kept);
    });
  }
}

/** One of a text box's laid-out lines with everything keyed to its index. */
interface LineWithExtras {
  readonly line: Line;
  readonly gapPt: number;
  readonly chart?: ChartBlockLaidOut;
  readonly shape?: ShapeBlockLaidOut;
  readonly table?: TableBlock;
  readonly box?: BorderBox;
}

function boxLines(box: ShapeBlockLaidOut): Array<LineWithExtras> {
  return box.textLines.map((line, i) => ({
    line,
    gapPt: box.textLineGaps?.get(i) ?? 0,
    ...(box.textLineBoxes?.get(i) ? { box: box.textLineBoxes.get(i)! } : {}),
    ...(box.textCharts?.get(i) ? { chart: box.textCharts.get(i)! } : {}),
    ...(box.textShapes?.get(i) ? { shape: box.textShapes.get(i)! } : {}),
    ...(box.textTables?.get(i) ? { table: box.textTables.get(i)! } : {}),
  }));
}

function rebuildBoxLines(
  box: ShapeBlockLaidOut,
  lines: ReadonlyArray<LineWithExtras>,
): ShapeBlockLaidOut {
  const charts = new Map<number, ChartBlockLaidOut>();
  const shapes = new Map<number, ShapeBlockLaidOut>();
  const tables = new Map<number, TableBlock>();
  const gaps = new Map<number, number>();
  const boxes = new Map<number, BorderBox>();
  // The room over the first line stays with the box whose own text opens with it.
  let height = box.textLeadPt ?? 0;
  lines.forEach((l, i) => {
    if (l.box) boxes.set(i, l.box);
    if (l.chart) charts.set(i, l.chart);
    if (l.shape) shapes.set(i, l.shape);
    if (l.table) tables.set(i, l.table);
    if (l.gapPt > 0) gaps.set(i, l.gapPt);
    height += computeLineHeight(l.line, l.line.resolved) + l.gapPt;
  });
  // The maps are keyed BY LINE INDEX, so a box that keeps a different set of
  // lines needs them rebuilt rather than carried over.
  const {
    textCharts: _c,
    textShapes: _s,
    textTables: _t,
    textLineGaps: _g,
    textLineBoxes: _b,
    ...rest
  } = box;
  return {
    ...rest,
    ...(boxes.size > 0 ? { textLineBoxes: boxes } : {}),
    textLines: lines.map((l) => l.line),
    ...(charts.size > 0 ? { textCharts: charts } : {}),
    ...(shapes.size > 0 ? { textShapes: shapes } : {}),
    ...(tables.size > 0 ? { textTables: tables } : {}),
    ...(gaps.size > 0 ? { textLineGaps: gaps } : {}),
    textHeightPt: height,
  };
}

function frameFloat(
  frame: FrameProperties,
  widthPt: number,
  rulePt: { readonly left: number; readonly right: number } = { left: 0, right: 0 },
): FloatAnchor {
  if (frame.dropCap) return dropCapFloat(frame, widthPt);
  // §17.18.104 — `notBeside` is a mode of its own: the frame stands where its
  // `w:x`/`w:y` put it, and no text may stand BESIDE it. Read as a top-and-
  // bottom wrap it went back into the flow and lost its x, so two frames
  // written side by side stacked (tdf100075.docx draws them across the page);
  // read as a square wrap it landed right and the text ran up beside it, which
  // is the one thing the mode forbids (tdf104394_lostTextbox.docx then fits on
  // one page where every reader takes two).
  // One anchored to the text stands where the flow has reached, its `w:y`
  // below, and takes no room in it: Word for Mac sets two such frames in a row
  // at the same place (probes gC, gD), and the lines they push down are what
  // can come between them (FramePins).
  const wrap: FloatAnchor['wrap'] =
    frame.wrap === 'none' ? 'none' : frame.wrap === 'notBeside' ? 'notBeside' : 'square';
  const hRel = frame.hAnchor === 'page' ? 'page' : frame.hAnchor === 'margin' ? 'margin' : 'column';
  // §17.3.1.11 `w:vAnchor` — a frame that names none hangs off the MARGIN, as
  // Word places it: one with `w:y="1440"` and no anchor stands 72pt below the
  // top margin, wherever its paragraph is, and one with neither sits on the
  // margin's top edge. Read as text-anchored, such a frame stood 72pt below
  // its paragraph instead — ten lines down the page, 120pt lower than Word.
  const vRel =
    frame.vAnchor === 'page' ? 'page' : frame.vAnchor === 'text' ? 'paragraph' : 'margin';
  // §17.3.1.11 `w:xAlign`/`w:yAlign` — a KEYWORD instead of an offset, and the
  // vertical one is what tells a frame to sit at the top of the page rather
  // than where its paragraph happens to stand. Ignored, tdf104394_lostTextbox
  // .docx's floating table and the paragraph beside it followed the tall frame
  // above them onto page 2, where every reader draws them on page 1. `inside`
  // and `outside` turn with the page as a drawing's do: Word puts a frame
  // aligned `inside` the margin on its left on an odd page and on its right on
  // an even one, and `inside` down it at its top, then at its foot. Read as no
  // alignment, CT-with-frame.docx's line number, `outside` the page, stood on
  // the page's left edge; Word sets that frame on the right of an odd page.
  const align = frame.xAlign;
  const vAlign = frame.yAlign;
  // §17.3.1.11 `w:hSpace`/`w:vSpace` — how far the text keeps off the frame:
  // the one beside it, the other above and below it. Word for Mac (probes
  // fn-fr, a frame 2880 × 1440 tw over Arial 11) starts the lines beside a
  // frame at its edge plus hSpace, and runs beside it every line that comes
  // within vSpace of its top or foot. Text stands on both of its sides where
  // there is room: a frame in the middle of the column has words left of it
  // and right of it on the same line. A ruled frame's side rules stand outside
  // it (`rulePt`, each side its own; see frameChrome), and the text keeps
  // hSpace off them.
  const hSpace = frame.hSpacePt ?? 0;
  const hLeft = hSpace + rulePt.left;
  const hRight = hSpace + rulePt.right;
  const v = frame.vSpacePt ?? 0;
  return {
    wrap,
    posH: { relativeFrom: hRel, ...(align ? { align } : { offsetPt: frame.xPt ?? pt(0) }) },
    posV: {
      relativeFrom: vRel,
      ...(vAlign ? { align: vAlign } : { offsetPt: frame.yPt ?? pt(0) }),
    },
    ...(wrap === 'square' ? { wrapSide: 'bothSides' as const } : {}),
    ...(hLeft > 0 || hRight > 0 || v > 0
      ? { wrapDist: { topPt: pt(v), bottomPt: pt(v), leftPt: pt(hLeft), rightPt: pt(hRight) } }
      : {}),
    textFrame: true,
  };
}

/**
 * §17.3.1.11 `w:dropCap` — a drop cap's frame: as wide as its letter and as
 * tall as its line, standing where its paragraph does, at the start of the
 * next paragraph's lines, which run beside it `w:hSpace` off. Measured in
 * Word for Mac (Arial 11 under a W of 46.5 pt): the frame stands at the
 * column's edge whatever the next paragraph's indent, and above that
 * paragraph's space before. `w:lines` places nothing: a frame of 3 lines
 * whose letter's line is 2 lines tall has 3 lines beside it, the line that
 * starts at its foot included. A `margin` drop cap measured from the page
 * stands in the margin, its letter `w:hSpace` short of the text, and nothing
 * runs beside it; measured from the text, Word draws it as `drop`.
 *
 * @param frame   The frame, with its `w:dropCap`.
 * @param widthPt The frame's width: its letter's.
 */
function dropCapFloat(frame: FrameProperties, widthPt: number): FloatAnchor {
  const gap = frame.hSpacePt ?? pt(0);
  const out = frame.dropCap === 'margin' && frame.hAnchor === 'page';
  return {
    wrap: 'square',
    posH: { relativeFrom: 'column', offsetPt: pt(out ? -(widthPt + gap) : 0) },
    posV: { relativeFrom: 'paragraph', offsetPt: pt(0) },
    wrapDist: { topPt: pt(0), bottomPt: pt(0), leftPt: pt(0), rightPt: gap },
    dropCap: true,
  };
}

/** The page and margin box a `wp14` relative size is a share of. */
interface RelativeBox {
  readonly pageWidthPt: number;
  readonly pageHeightPt: number;
  /** §20.4.3.6/§20.4.3.7 — the margin BANDS a relative size may be a share of. */
  readonly marginLeftPt: number;
  readonly marginRightPt: number;
  readonly marginTopPt: number;
  readonly marginBottomPt: number;
}

/**
 * A drawing's width when it states one as a share of the page or the margins.
 *
 * @param rel     The relative size, if any.
 * @param content The margin box's width.
 * @param box     The page box, when the caller knows it.
 * @returns The width in points, or `undefined` when none is stated.
 */
function relativeWidth(
  rel: RelativeSize | undefined,
  content: number,
  box: RelativeBox | undefined,
): number | undefined {
  if (!rel?.widthPct) return undefined;
  const from = rel.widthFrom;
  const base =
    box === undefined || from === undefined || from === 'margin'
      ? content
      : from === 'page'
        ? box.pageWidthPt
        : from === 'leftMargin'
          ? box.marginLeftPt
          : box.marginRightPt;
  return base * rel.widthPct;
}

/** The height twin of {@link relativeWidth}; the margin box's height is the page's content height. */
function relativeHeight(
  rel: RelativeSize | undefined,
  contentHeight: number | undefined,
  box: RelativeBox | undefined,
): number | undefined {
  if (!rel?.heightPct) return undefined;
  const from = rel.heightFrom;
  const base =
    box === undefined || from === undefined || from === 'margin'
      ? contentHeight
      : from === 'page'
        ? box.pageHeightPt
        : from === 'topMargin'
          ? box.marginTopPt
          : box.marginBottomPt;
  return base === undefined ? undefined : base * rel.heightPct;
}

function laidOutBlocksFor(
  elements: ReadonlyArray<BodyElement>,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  contentWidth: number,
  imageResources?: ReadonlyMap<ResourceId, ImageResource>,
  // §20.4.3.6 — the page and its margin bands, for a drawing sized as a share
  // of one. A band's drawings ask for that as often as the body's do:
  // fdo78957.docx sizes its header backdrop against the whole page.
  box?: RelativeBox,
): Array<LaidOutBlock> {
  const frames = frameGroups(elements);
  const blocks = elements.map((el, idx) => {
    const group = frames.starts.get(idx);
    if (group) return layoutFrameBlock(group, options, fontResources, imageResources, contentWidth);
    if (frames.continued.has(idx)) return emptyBlock(options);
    return layoutBodyElement(
      el,
      options,
      fontResources,
      imageResources,
      contentWidth,
      undefined,
      box,
    );
  });
  dropContextualSpacing(blocks);
  // §17.3.1.24 — a header's or footer's bordered paragraphs make their boxes as
  // the body's do (fn-bdr2 hG–hJ).
  boxBorderedParagraphs(blocks);
  return blocks;
}

function layoutBodyElement(
  el: BodyElement,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
  maxHeight?: number,
  box?: RelativeBox,
  // Whether a paragraph here stands in the body's flow of pages (see
  // layoutParagraphBlock).
  pageFlow = false,
): LaidOutBlock {
  if (el.kind === 'paragraph') {
    return layoutParagraphBlock(
      el.paragraph,
      options,
      fontResources,
      imageResources,
      contentWidth,
      undefined,
      pageFlow,
    );
  }
  if (el.kind === 'table') {
    return layoutTableBlock(el.table, options, fontResources, imageResources, contentWidth);
  }
  if (el.kind === 'image') {
    const res = el.image.resource ? imageResources?.get(el.image.resource) : undefined;
    const meta = res?.metafile;
    return standingForParagraph(
      meta
        ? layoutMetafileBlock(
            el.image,
            meta,
            res.metafileImages,
            options,
            fontResources,
            contentWidth,
            maxHeight,
            box,
          )
        : layoutImageBlock(el.image, imageResources, contentWidth, maxHeight, box, options),
      el.image,
      options,
    );
  }
  if (el.kind === 'chart') {
    return standingForParagraph(
      layoutChartBlock(el.chart, options, fontResources, contentWidth, maxHeight, imageResources),
      el.chart,
      options,
    );
  }
  return standingForParagraph(
    layoutShapeBlock(
      el.shape,
      options,
      fontResources,
      imageResources,
      contentWidth,
      maxHeight,
      box,
    ),
    el.shape,
    options,
  );
}

/**
 * §17.3.1.15/23 — an inline drawing laid out as a block, carrying what its
 * paragraph asks of pagination (see {@link StandsForParagraph}): the
 * paragraph's own properties cascaded through its style, as a paragraph block
 * resolves them. In Word for Mac a picture alone in a paragraph that states
 * `w:pageBreakBefore` opens the next page, by direct formatting or by style,
 * and an inline shape the same; one that keeps with the next moves to the next
 * page with the caption below it, alone or as a link of a longer chain. An
 * anchored drawing is placed by its anchor and stands for no paragraph.
 *
 * @param block   The drawing as laid out.
 * @param drawing The drawing it was laid out from: its paragraph and anchor.
 * @param options The render options, whose styles the paragraph resolves against.
 * @returns The block, with the paragraph's break and keep where it states them.
 */
function standingForParagraph<T extends DrawingBlock>(
  block: T,
  drawing: { readonly paragraphProperties: ParagraphProperties; readonly float?: FloatAnchor },
  options: StyledRenderOptions,
): T {
  if (drawing.float) return block;
  const pp = resolveParagraphProperties(drawing.paragraphProperties, options.styles);
  if (!pp.pageBreakBefore && !pp.keepNext) return block;
  return {
    ...block,
    ...(pp.pageBreakBefore ? { pageBreakBefore: true } : {}),
    ...(pp.keepNext ? { keepNext: true } : {}),
  };
}

/**
 * §17.3.1.33 — what a paragraph's line spacing adds under a picture that
 * stands on a line of its own. Word sets that line as tall as the picture,
 * and a spacing of more than one line adds what the extra lines of the
 * paragraph mark's font would, not a share of the picture: in Word for Mac a
 * 100pt picture's next paragraph stands 100, 102.5 and 113 points down at
 * single, 1.15 and double spacing of an 11pt mark.
 *
 * @param pp      The paragraph the picture stands on, resolved.
 * @param options The render options its mark's font resolves against; absent
 *                for a picture out of the flow.
 * @returns The extra points, 0 where the spacing is not a multiple above one.
 */
function pictureLineExtra(
  pp: ParagraphProperties,
  options: StyledRenderOptions | undefined,
): number {
  if (!options) return 0;
  if (pp.spacingLine === undefined || (pp.spacingLineRule ?? 'auto') !== 'auto') return 0;
  const multiple = Math.round(pp.spacingLine * 20) / 240;
  if (multiple <= 1) return 0;
  const model = leadingOf(options);
  if (model !== 'flat') return (multiple - 1) * paragraphLeading(pp, options).markLinePt;
  return (multiple - 1) * resolveRunProperties({}, pp, options.styles).fontSizePt * 1.2;
}

function layoutImageBlock(
  image: ImageBlock,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
  maxHeight?: number,
  box?: RelativeBox,
  // The options the paragraph under the picture resolves against, for what its
  // line spacing adds (see pictureLineExtra); absent for a picture out of the flow.
  options?: StyledRenderOptions,
): ImageBlockLaidOut {
  let widthPt: number = relativeWidth(image.relativeSize, contentWidth, box) ?? image.width;
  let heightPt: number =
    relativeHeight(image.relativeSize, maxHeight, box) ??
    (image.relativeSize?.widthPct && image.width > 0
      ? image.height * (widthPt / image.width)
      : image.height);
  // A picture is set at the size it states, in the flow or out of it, even
  // where that is wider than the column: Word for Mac and LibreOffice set a
  // 600×200pt inline picture in a 468pt column 200pt tall, its right side in
  // the margin (.git/wip-widepic). Shrunk to the column, 53379.doc's flow
  // diagram, 486pt wide in a 432pt column, came out 11% smaller than
  // LibreOffice draws it. An anchored one never was shrunk:
  // tdf120760_ZOrderInHeader.docx papers its header with a page-wide picture,
  // and at the text width it covered three quarters of the page.
  // §20.4.2.6 — the block reserves the picture PLUS the extent its rotation or
  // effects need outside the frame, and the picture is drawn inset by it.
  // effect-extent-inline.docx turns its cover 40° and states 46pt a side.
  let drawInset: ImageBlockLaidOut['drawInset'];
  const eff = image.effectExtent;
  if (eff) {
    const s = image.width > 0 ? widthPt / image.width : 1;
    drawInset = { dxPt: eff.leftPt * s, dyTopPt: eff.topPt * s, widthPt, heightPt };
    widthPt += (eff.leftPt + eff.rightPt) * s;
    heightPt += (eff.topPt + eff.bottomPt) * s;
  }
  const lineExtraPt = image.float ? 0 : pictureLineExtra(image.paragraphProperties, options);
  const res = image.resource ? imageResources?.get(image.resource) : undefined;
  const resolvedAlignment = image.paragraphProperties.alignment ?? 'left';
  return {
    kind: 'image',
    widthPt,
    heightPt,
    resolvedAlignment,
    resourceName: res?.resourceName ?? '',
    ...(image.outline ? { outline: image.outline } : {}),
    ...(image.wash ? { wash: image.wash } : {}),
    ...(image.alpha !== undefined && image.alpha < 1 ? { alpha: image.alpha } : {}),
    ...(image.crop ? { crop: image.crop } : {}),
    ...(image.rotation60k ? { rotationDeg: image.rotation60k / 60000 } : {}),
    ...(image.flipH ? { flipH: true } : {}),
    ...(image.flipV ? { flipV: true } : {}),
    ...(drawInset ? { drawInset } : {}),
    spacingBeforePt: image.paragraphProperties.spacingBefore ?? 0,
    spacingAfterPt: (image.paragraphProperties.spacingAfter ?? 0) + lineExtraPt,
    ...(lineExtraPt > 0 ? { lineExtraPt } : {}),
    ...(image.altText ? { altText: image.altText } : {}),
    ...(image.float ? { float: image.float } : {}),
  };
}

/**
 * The last line a sheet's text box keeps under `vertOverflow="ellipsis"`,
 * ended in "…" as Excel for Mac ends it: broken again at its width less the
 * "…"'s, after a word where one ends within that, else after the characters
 * that fit, and the "…" set in the face of its last character right after
 * its last character that is not a space. In a box one line tall, "One two
 * three four" at 20 pt keeps "One two…" where "One two three" fits but leaves
 * the "…" 6.6 pt short, "One two three…" with 14.6 pt to spare, and
 * "Supercalifragilistic" keeps "Supercalifr…" (probe x8q). A line with no
 * text, or one set right to left, is kept as it is.
 *
 * @param line The last line the box keeps.
 * @returns The line ended in "…".
 */
function endInEllipsis(line: Line): Line {
  const tokens = [...line.tokens];
  if (tokens.some((t) => t.kind === 'text' && t.bidiLevel % 2 === 1)) return line;
  const isBlank = (t: Token | undefined): boolean => t?.kind === 'text' && t.isSpace;
  const lastText = (): TextToken | undefined => {
    for (let k = tokens.length - 1; k >= 0; k--) {
      const t = tokens[k]!;
      if (t.kind === 'text' && !t.isSpace) return t;
    }
    return undefined;
  };
  const ending = lastText();
  if (ending === undefined) return line;
  const room = line.availableWidthPt - tokenTextWidth(ending, '\u2026');
  const trim = (): void => {
    while (isBlank(tokens.at(-1))) tokens.pop();
  };
  const width = (): number => tokens.reduce((w, t) => w + t.widthPt, 0);
  trim();
  // Back a word at a time while a word ends before the last…
  while (width() > room + 1e-6) {
    let space = tokens.length - 1;
    while (space >= 0 && !isBlank(tokens[space])) space--;
    if (space <= 0) break;
    tokens.length = space;
    trim();
  }
  // …and in the one word left, a character at a time.
  while (tokens.length > 0 && width() > room + 1e-6) {
    const last = tokens.at(-1)!;
    const before = width() - last.widthPt;
    if (last.kind !== 'text' || before >= room) {
      tokens.pop();
      continue;
    }
    const chars = [...last.text];
    let keep = chars.length - 1;
    while (keep > 0 && before + tokenTextWidth(last, chars.slice(0, keep).join('')) > room + 1e-6) {
      keep--;
    }
    if (keep === 0) {
      tokens.pop();
      continue;
    }
    const kept = chars.slice(0, keep).join('');
    const { charColorsHex, ...rest } = last;
    tokens[tokens.length - 1] = {
      ...rest,
      text: kept,
      widthPt: tokenTextWidth(last, kept),
      ...(charColorsHex ? { charColorsHex: charColorsHex.slice(0, keep) } : {}),
    };
  }
  const face = lastText() ?? ending;
  const {
    charColorsHex,
    footnoteRef: _note,
    placeId: _place,
    noteMark: _mark,
    anchor: _anchor,
    listMarker: _marker,
    listMarkerSpace: _markerSpace,
    columnBreak: _column,
    pageBreak: _page,
    tab: _tab,
    gap: _gap,
    formCheckBox: _box,
    ...style
  } = face;
  const colour = charColorsHex?.at(-1);
  tokens.push({
    ...style,
    text: '\u2026',
    isSpace: false,
    widthPt: tokenTextWidth(face, '\u2026'),
    ...(colour !== undefined ? { charColorsHex: [colour] } : {}),
  });
  return { ...line, tokens, contentWidthPt: width() };
}

function layoutShapeBlock(
  shape: ShapeBlock,
  documentOptions: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
  maxHeight?: number,
  // The page box a `wp14:sizeRelH/V` percentage is measured against.
  box?: RelativeBox,
  // §14.1.2.22 — how many fit passes this call is already the result of.
  fitPass = 0,
): ShapeBlockLaidOut {
  // A sheet's shape sets its own paragraphs on Excel's lines (probes x8o,
  // x8p), where the sheet's cells keep the flat line.
  const options: StyledRenderOptions =
    documentOptions.typesetBy === 'excel' && documentOptions.excelShapeText !== true
      ? { ...documentOptions, excelShapeText: true }
      : documentOptions;
  let widthPt: number = relativeWidth(shape.relativeSize, contentWidth, box) ?? shape.width;
  let heightPt: number =
    relativeHeight(shape.relativeSize, maxHeight, box) ??
    (shape.relativeSize?.widthPct && shape.width > 0
      ? // Only the width is stated: the shape keeps its proportions.
        shape.height * (widthPt / shape.width)
      : shape.height);
  // Clamp width to the content area like images, scaling height to keep aspect.
  // §20.4.2.3 — a FLOATING drawing is not in the text column and may hang past
  // it into the margins, which is what both references draw:
  // dml-groupshape-capitalization.docx anchors a 547pt group on a 454pt column
  // and shrinking it to fit set every word inside at 83%.
  if (!shape.float && widthPt > contentWidth && widthPt > 0) {
    const scale = contentWidth / widthPt;
    widthPt = contentWidth;
    heightPt *= scale;
  }
  // Clamp height to the page content area so an oversized shape stays on one
  // page (shapes are atomic). Scale width with it to preserve aspect.
  // A FLOAT is exempt for the same reason it is exempt from the width clamp
  // above: it is not in the text column and may cover the whole sheet.
  // relorientation.docx anchors a full-page side band to the page and shrinking
  // it to the text height also took a fifth off its width, so the band stood
  // 45pt clear of the edge it is flush with.
  if (!shape.float && maxHeight !== undefined && heightPt > maxHeight && heightPt > 0) {
    const scale = maxHeight / heightPt;
    widthPt *= scale;
    heightPt = maxHeight;
  }

  const fillGradient = shape.fill.kind === 'gradient' ? shape.fill.gradient : undefined;
  // §20.1.8.14 — a picture fill needs the resource NAME the page will bind it
  // under, which only the resource table knows.
  const fillImage =
    shape.fill.kind === 'picture' && shape.fill.imageResource !== undefined
      ? imageResources?.get(shape.fill.imageResource)
      : undefined;
  const fillImageResourceName = fillImage?.resourceName;
  // §14.1.2.5 — a TILED fill repeats the picture at its OWN size instead of
  // stretching it over the box, and its own size is its pixels at the
  // resolution IT states: 800 pixels at the 300 dpi its JFIF header carries is
  // 192 points, not the 600 the 96-dpi default gives. Measured at 96 whatever
  // the picture said, one tile of 119877's mountains covered a whole table
  // column where every reader repeats it three times down.
  const fillImageTile =
    shape.fill.kind === 'picture' && shape.fill.tiled === true && fillImage?.prepared
      ? // The shape may state the tile's size outright (MS-ODRAW `fillWidth` /
        // `fillHeight`); otherwise a copy is the picture at its own resolution.
        (shape.fill.tileSizePt ?? {
          widthPt:
            ((fillImage.prepared.widthPx * 72) / (fillImage.prepared.dpiX ?? 96)) *
            (shape.fill.tileScale?.sx ?? 1),
          heightPt:
            ((fillImage.prepared.heightPx * 72) / (fillImage.prepared.dpiY ?? 96)) *
            (shape.fill.tileScale?.sy ?? 1),
        })
      : undefined;
  const fillColorHex =
    shape.fill.kind === 'solid'
      ? shape.fill.colorHex
      : fillGradient
        ? gradientToSolid(fillGradient)
        : undefined;
  const stroke = buildStroke(shape.line);
  const t = shape.transform;
  const pp = shape.paragraphProperties;

  const text = shape.text;
  // Word measures a box's insets from the inner edge of its outline, half the
  // line's width in from the box's: a 1 pt line sets the text 0.5 pt further in
  // on every side and a 6 pt one 3 pt, at every anchor and in an ellipse too,
  // and a line drawn fully transparent counts as much. Text the drawing engine
  // sets itself (a diagram's labels) keeps its insets from the box's edge.
  const outlineIn =
    options.typesetBy === 'word' && stroke && text?.insetFromEdge !== true ? stroke.widthPt / 2 : 0;
  // §20.1.9.22 — and from the preset's text rectangle, not its box: Word sets
  // an ellipse's text in the rectangle inscribed in it (see presetTextRect).
  // A box that grows to its text takes its rectangle at the height it states
  // to find how far to grow (see the autofit below).
  const presetRect =
    options.typesetBy === 'word' &&
    text &&
    text.insetFromEdge !== true &&
    shape.geometry.kind === 'preset'
      ? presetTextRect(
          shape.geometry.preset ?? '',
          widthPt,
          heightPt,
          shape.geometry.adjust ?? NO_ADJUST,
        )
      : null;
  // §20.1.7.6 — a flipped box mirrors the rectangle with its outline: Word for
  // Mac sets a right triangle's text at its right where it is flipped side to
  // side, and at its top where it is flipped top to bottom, before it turns
  // the words (fn-pt sA–sI; see emitShapeText).
  const textRect =
    presetRect && (t?.flipH === true || t?.flipV === true)
      ? {
          left: t.flipH === true ? presetRect.right : presetRect.left,
          right: t.flipH === true ? presetRect.left : presetRect.right,
          top: t.flipV === true ? presetRect.bottom : presetRect.top,
          bottom: t.flipV === true ? presetRect.top : presetRect.bottom,
        }
      : presetRect;
  const insetLeftPt = (text?.insetLeft ?? DEFAULT_INSET_LR_PT) + outlineIn + (textRect?.left ?? 0);
  const insetRightPt =
    (text?.insetRight ?? DEFAULT_INSET_LR_PT) + outlineIn + (textRect?.right ?? 0);
  const insetTopPt = (text?.insetTop ?? DEFAULT_INSET_TB_PT) + outlineIn + (textRect?.top ?? 0);
  const insetBottomPt =
    (text?.insetBottom ?? DEFAULT_INSET_TB_PT) + outlineIn + (textRect?.bottom ?? 0);
  const textLines: Array<Line> = [];
  const textCharts = new Map<number, ChartBlockLaidOut>();
  const textShapes = new Map<number, ShapeBlockLaidOut>();
  const textTables = new Map<number, TableBlock>();
  // Extra space to leave AFTER the line at each index (paragraph spacing).
  const textLineGaps = new Map<number, number>();
  // §17.3.1.24 — the box each line's paragraph makes, by line, and the room
  // over the first line (see BorderBox).
  const textLineBoxes = new Map<number, BorderBox>();
  let textLeadPt = 0;
  let textHeightPt = 0;
  // The space after the box's last paragraph, which PowerPoint leaves out of
  // the height it anchors: a 20 pt line centred or set at the foot of a box
  // stands where it stands with 11.5 pt after it or none, alone or under a
  // paragraph whose own 11.5 pt it keeps (probes i8i, i9e).
  let trailingAfterPt = 0;
  // §20.1.10.83 — text set along the box's long axis wraps to its HEIGHT, and
  // its lines stack across the width. btlr-textbox.docx reads bottom-to-top and
  // we set it flat, so it ran out of the box the wrong way.
  const vertical = text?.vertical;
  const upright = text?.upright;
  // §20.1.10.55 — upright words in a box turned toward an odd quarter stand in
  // the text rectangle turned that quarter, so they wrap to the box's height
  // (see emitShapeText).
  const crosswise =
    upright === true &&
    !vertical &&
    text.warp === undefined &&
    quarterTurns(t?.rotation60k ?? 0) % 2 === 1;
  // §20.1.9.10 — WordArt is one bent line per paragraph, stretched to the box:
  // it never wraps, whatever the box's width, and it is not shrunk to fit
  // either. Broken at the box's width first, tdf114848's "Text Wave 1" came out
  // as three stacked lines that the warp then bent as a block.
  const warp = text?.warp;
  if (text && text.content.length > 0) {
    // …and neither does a box told not to (§20.1.2.1.1 `@wrap="none"`).
    const innerWidth =
      warp || text.noWrap === true
        ? Number.MAX_SAFE_INTEGER
        : vertical || crosswise
          ? Math.max(1, heightPt - insetTopPt - insetBottomPt)
          : Math.max(1, widthPt - insetLeftPt - insetRightPt);
    const spacing = new SpacingStack(collapsesSpacing(options));
    // The box's paragraphs laid out first, for the box a bordered one makes to
    // see the paragraph after it: Word sets a text box's as the body's (fn-bdr2
    // xA–xF). Not in text set on its side or bent, which draws no rules, nor
    // in a frame, whose rules are its own (frameShape).
    const paraBlocks = text.content.map((el) =>
      el.kind === 'paragraph'
        ? layoutParagraphBlock(
            el.paragraph,
            options,
            fontResources,
            imageResources,
            innerWidth,
            undefined,
            false,
            true,
          )
        : undefined,
    );
    const boxes = vertical || warp || frameTexts.has(text) ? [] : borderBoxes(paraBlocks);
    for (const [elIdx, el] of text.content.entries()) {
      // Only a paragraph's space after can be the last thing in the box.
      trailingAfterPt = 0;
      // What is not a paragraph keeps no space of its own for the next to share.
      if (el.kind !== 'paragraph') spacing.close(0);
      // A picture standing alone in a text box is a paragraph the reader
      // collapsed to an image BLOCK. Skipped with the tables, it vanished:
      // WPGbodyPr.docx sets one inside its outer circle and we drew the
      // circle and the words and nothing between them. It becomes a line of
      // its own holding one image token — which is what an inline picture in
      // a text box already is, and the emitter draws it the same way.
      if (el.kind === 'image') {
        const res = el.image.resource ? imageResources?.get(el.image.resource) : undefined;
        const scaled = Math.min(1, innerWidth / Math.max(1, el.image.width));
        const line: Line = {
          tokens: [
            {
              kind: 'image',
              imageResourceName: res?.resourceName ?? '',
              widthPt: el.image.width * scaled,
              heightPt: el.image.height * scaled,
              isSpace: false,
              bidiLevel: 0,
            },
          ],
          contentWidthPt: el.image.width * scaled,
          maxFontSizePt: el.image.height * scaled,
          availableWidthPt: innerWidth,
          firstLine: true,
          resolved: resolveParagraphProperties(el.image.paragraphProperties, options.styles),
          isLastInParagraph: true,
        };
        textLines.push(line);
        textHeightPt += computeLineHeight(line, line.resolved);
        continue;
      }
      // …and a chart in a text box is the same story: a line of its own, as
      // tall as the chart, drawn from the line's corner. chart-size.docx sets
      // one between its "Before." and its "After." and we drew an empty frame.
      if (el.kind === 'chart') {
        const laid = layoutChartBlock(
          el.chart,
          options,
          fontResources,
          innerWidth,
          undefined,
          imageResources,
        );
        const line: Line = {
          tokens: [],
          contentWidthPt: laid.widthPt,
          maxFontSizePt: laid.heightPt,
          availableWidthPt: innerWidth,
          firstLine: true,
          resolved: resolveParagraphProperties(el.chart.paragraphProperties, options.styles),
          isLastInParagraph: true,
        };
        textCharts.set(textLines.length, laid);
        textLines.push(line);
        textHeightPt += computeLineHeight(line, line.resolved);
        continue;
      }
      // §20.3 — and a DRAWING in a text box: fdo76249.docx puts a locked
      // canvas of its logo inside one, the paragraph collapses to a shape
      // block, and skipping it left the whole page blank.
      if (el.kind === 'shape') {
        const laid = layoutShapeBlock(el.shape, options, fontResources, imageResources, innerWidth);
        const line: Line = {
          tokens: [],
          contentWidthPt: laid.widthPt,
          maxFontSizePt: laid.heightPt,
          availableWidthPt: innerWidth,
          firstLine: true,
          resolved: resolveParagraphProperties(el.shape.paragraphProperties, options.styles),
          isLastInParagraph: true,
        };
        textShapes.set(textLines.length, laid);
        textLines.push(line);
        textHeightPt += computeLineHeight(line, line.resolved);
        continue;
      }
      // §17.3.1 — and a TABLE, which is what a title page usually is: one box
      // holding one table. Skipped, tdf102466.docx's whole first page — its
      // title, its subtitle and its logo — came out blank.
      if (el.kind === 'table') {
        const laid = layoutTableBlock(el.table, options, fontResources, imageResources, innerWidth);
        const line: Line = {
          tokens: [],
          contentWidthPt: laid.totalWidthPt,
          maxFontSizePt: laid.heightPt,
          // The table's own height, exactly: a line stands 1.2× its font size
          // and a table stands as tall as its rows.
          metricHeightPt: laid.heightPt,
          availableWidthPt: innerWidth,
          firstLine: true,
          resolved: resolveParagraphProperties({}, options.styles),
          isLastInParagraph: true,
        };
        textTables.set(textLines.length, laid);
        textLines.push(line);
        textHeightPt += computeLineHeight(line, line.resolved);
        continue;
      }
      // Everything a text box may hold is now placed; what is left is a
      // paragraph.
      const blk = paraBlocks[elIdx]!;
      const box = boxes[elIdx];
      // §21.1.2.2.3 — a paragraph with no runs is still a LINE (the blank line
      // the author typed); layoutParagraphBlock makes it, so a shape's text no
      // longer closes up over one (shape-macro-ext-ref.xlsx opens its button's
      // caption with a blank line and every paragraph after it drew 14pt high).
      // §17.3.1.33 — the space before a paragraph is the gap after the line
      // above it. Counted in the box's height but never left on the page, the
      // paragraphs of dml-groupshape-capitalization.docx's caption ran together
      // where both references space them out.
      // §17.3.1.24 — a bordered paragraph's box takes its rules' room above
      // its first line and under its last, past its spacing; over the box's
      // first line too, where its spacing before goes (xE).
      const opened = spacing.open(blk.spacingBeforePt);
      const before = (textLines.length > 0 ? opened : 0) + (box?.topPt ?? 0);
      if (before > 0) {
        const last = textLines.length - 1;
        if (last < 0) textLeadPt += before;
        else textLineGaps.set(last, (textLineGaps.get(last) ?? 0) + before);
        textHeightPt += before;
      }
      for (const line of blk.lines) {
        if (box) textLineBoxes.set(textLines.length, box);
        textLines.push(line);
        textHeightPt += computeLineHeight(line, blk.resolved);
      }
      if (box && box.bottomPt > 0 && textLines.length > 0) {
        const last = textLines.length - 1;
        textLineGaps.set(last, (textLineGaps.get(last) ?? 0) + box.bottomPt);
        textHeightPt += box.bottomPt;
      }
      if (blk.spacingAfterPt > 0) {
        const last = textLines.length - 1;
        textLineGaps.set(last, (textLineGaps.get(last) ?? 0) + blk.spacingAfterPt);
      }
      textHeightPt += blk.spacingAfterPt;
      trailingAfterPt = blk.spacingAfterPt;
      spacing.close(blk.spacingAfterPt);
    }
  }

  // §20.1.10.28 `a:spAutoFit` — the shape follows its text: the box it states
  // is a starting size, and the height is whatever the text needs. Ignored,
  // autofit.docx drew its one-line box as tall as the box beside it. The
  // geometry is built after, so the outline follows the height it settles on.
  if (text?.autoFit && !vertical && !crosswise && textLines.length > 0) {
    heightPt = textHeightPt + insetTopPt + insetBottomPt;
    // §20.1.9.22 — in a preset with a text rectangle Word for Mac grows the box
    // by the rectangle's insets at the height it states, and then sets the
    // text in the rectangle of the box it grew: a diamond stated 216 pt tall
    // grows to its three lines and 108 pt more, 154.15 pt, and sets them a
    // quarter of that down; stated 154.15 pt, it grows to 123.22; stated
    // 92.3, it keeps that (fn-pt qA–qG).
    if (presetRect && fitPass < MAX_FIT_PASSES) {
      const { relativeSize: _stated, ...fixed } = shape;
      return layoutShapeBlock(
        { ...fixed, width: pt(widthPt), height: pt(heightPt), text: { ...text, autoFit: false } },
        options,
        fontResources,
        imageResources,
        contentWidth,
        maxHeight,
        box,
        fitPass + 1,
      );
    }
  }
  // §20.1.10.42 `a:normAutofit` — the text shrinks until it fits, and only
  // shrinks. Unlike `@fitshape` this text WRAPS, so the width to beat is the
  // widest line the breaker actually made, not the paragraph unbroken — and a
  // word too long to break is what leaves a line over the edge. The height is
  // the one just measured. Both are re-measured on the next pass, and since
  // the factor is never above 1 the passes settle downwards.
  if (
    text?.shrinkToFit === true &&
    text.fitToBox !== true &&
    warp === undefined &&
    textLines.length > 0 &&
    fitPass < MAX_FIT_PASSES
  ) {
    const acrossW = Math.max(1, widthPt - insetLeftPt - insetRightPt);
    const acrossH = Math.max(1, heightPt - insetTopPt - insetBottomPt);
    const [innerW, innerH] = crosswise ? [acrossH, acrossW] : [acrossW, acrossH];
    const widest = textLines.reduce((a, l) => Math.max(a, l.contentWidthPt), 0);
    const k = Math.min(1, innerW / Math.max(1, widest), innerH / Math.max(1, textHeightPt));
    if (Number.isFinite(k) && k > 0.05 && k < 0.98) {
      return layoutShapeBlock(
        { ...shape, text: scaleTextBody(text, k) },
        options,
        fontResources,
        imageResources,
        contentWidth,
        maxHeight,
        box,
        fitPass + 1,
      );
    }
  }
  // §14.1.2.22 `@fitshape` — the other way round: the TEXT follows the shape.
  // Legacy WordArt states a size the parser guessed without metrics; now that
  // the lines are measured, the size that FILLS the box is known, so the body
  // is laid out once more at it.
  if (text?.fitToBox === true && textLines.length > 0 && fitPass < MAX_FIT_PASSES) {
    const innerW = Math.max(1, widthPt - insetLeftPt - insetRightPt);
    const innerH = Math.max(1, heightPt - insetTopPt - insetBottomPt);
    // WordArt does not wrap: each source line is one line, however wide. So
    // the size is measured against what a paragraph would be UNBROKEN — the
    // sum of the widths the breaker gave it — and against as many lines as
    // there are paragraphs. Measured against the broken lines instead, the
    // scale oscillates: WordArt.docx settles at "WORD- / ART" where both
    // references keep it whole.
    let widest = 0;
    let running = 0;
    let paragraphs = 0;
    for (const l of textLines) {
      running += l.contentWidthPt;
      if (l.isLastInParagraph) {
        widest = Math.max(widest, running);
        running = 0;
        paragraphs++;
      }
    }
    widest = Math.max(1, widest, running);
    const perLine = textHeightPt / Math.max(1, textLines.length);
    const naturalHeight = Math.max(1, perLine * Math.max(1, paragraphs || textLines.length));
    const k = Math.min(innerW / widest, innerH / naturalHeight);
    if (Number.isFinite(k) && k > 0.05 && k < 20 && Math.abs(k - 1) > 0.02) {
      return layoutShapeBlock(
        { ...shape, text: scaleTextBody(text, k) },
        options,
        fontResources,
        imageResources,
        contentWidth,
        maxHeight,
        box,
        fitPass + 1,
      );
    }
  }
  // A box that cuts its text keeps the lines whose foot stands within it, and
  // always the first; the anchor then places those as though they were all
  // the text (ShapeTextBody.overflowClip). Cut to a box with no height, that
  // first line shows nothing, as Excel prints nothing of the labels
  // 45540_form_Footer.xlsx sets in boxes none tall (probe x8m).
  const textClip =
    text?.overflowClip && !vertical && !crosswise && warp === undefined && text.autoFit !== true
      ? {
          vertical: text.overflowClip.vertical === true,
          horizontal: text.overflowClip.horizontal === true,
        }
      : undefined;
  if (textClip?.vertical === true) {
    const room = heightPt - insetTopPt - insetBottomPt;
    let reach = textLeadPt;
    for (const [i, line] of textLines.entries()) {
      const foot = reach + computeLineHeight(line, line.resolved);
      if (i > 0 && foot > room + 1e-6) {
        textLines.length = i;
        textHeightPt = reach;
        // …and under `ellipsis` ends the last it keeps in "…" (probe x8q).
        if (text?.overflowClip?.ellipsis === true) {
          textLines[i - 1] = endInEllipsis(textLines[i - 1]!);
        }
        break;
      }
      reach = foot + (textLineGaps.get(i) ?? 0);
    }
  }
  // §20.1.9.10 — how far the block's ink reaches past its outer baselines. The
  // warp stretches what is DRAWN onto the box, so the line box is the wrong
  // measure: "Can Up" is capitals only and would come out a third too small if
  // its ascender and descender space were stretched along with its letters.
  const warpInk =
    warp && textLines.length > 0
      ? {
          above: lineInk(textLines[0]!).above,
          below: lineInk(textLines[textLines.length - 1]!).below,
        }
      : undefined;
  const paths = buildShapePaths(shape.geometry, widthPt, heightPt);
  const markerPaths = lineEndPaths(paths, shape.line, stroke?.widthPt ?? 0);

  // §20.5.2.17 — a group's members ride the same clamp its box did, so the
  // group keeps its shape when the page is narrower than the drawing.
  const scale = shape.width > 0 ? widthPt / shape.width : 1;
  const children = (shape.children ?? []).map((child) => ({
    laid: layoutShapeBlock(
      {
        ...child.shape,
        width: pt(child.shape.width * scale),
        height: pt(child.shape.height * scale),
      },
      options,
      fontResources,
      imageResources,
      Number.POSITIVE_INFINITY,
    ),
    xPt: child.xPt * scale,
    yPt: child.yPt * scale,
  }));

  return {
    kind: 'shape',
    widthPt,
    heightPt,
    ...(children.length > 0 ? { children } : {}),
    paths,
    ...(markerPaths.length > 0 ? { markerPaths } : {}),
    ...(fillImageResourceName ? { fillImageResourceName } : {}),
    ...(fillImageTile ? { fillImageTile } : {}),
    ...(fillImageTile && shape.fill.kind === 'picture' && shape.fill.tileFromCentre === true
      ? { fillImageTileFromCentre: true }
      : {}),
    ...(fillImageResourceName && shape.fill.imageCrop
      ? { fillImageCrop: shape.fill.imageCrop }
      : {}),
    ...(fillImageResourceName && shape.fill.imageFillRect
      ? { fillImageRect: shape.fill.imageFillRect }
      : {}),
    ...(fillImageResourceName && shape.fill.duotone
      ? { fillImageDuotone: shape.fill.duotone }
      : {}),
    ...(fillColorHex ? { fillColorHex } : {}),
    ...(fillGradient ? { fillGradient } : {}),
    ...(shape.fill.alpha !== undefined && shape.fill.alpha < 1
      ? { fillAlpha: shape.fill.alpha }
      : {}),
    ...(stroke ? { stroke } : {}),
    ...(shape.shadow ? { shadow: shape.shadow } : {}),
    rotation60k: t?.rotation60k ?? 0,
    flipH: t?.flipH ?? false,
    flipV: t?.flipV ?? false,
    resolvedAlignment: pp.alignment ?? 'left',
    spacingBeforePt: pp.spacingBefore ?? 0,
    spacingAfterPt: pp.spacingAfter ?? 0,
    textLines,
    ...(warp && warpInk
      ? {
          textWarp: {
            preset: warp.preset,
            ...(warp.adjust !== undefined ? { adjust: warp.adjust } : {}),
            inkAbovePt: warpInk.above,
            inkBelowPt: warpInk.below,
          },
        }
      : {}),
    ...(textCharts.size > 0 ? { textCharts } : {}),
    ...(textShapes.size > 0 ? { textShapes } : {}),
    ...(textTables.size > 0 ? { textTables } : {}),
    ...(textLineGaps.size > 0 ? { textLineGaps } : {}),
    ...(textLineBoxes.size > 0 ? { textLineBoxes } : {}),
    ...(textLeadPt > 0 ? { textLeadPt } : {}),
    textHeightPt,
    ...(options.typesetBy === 'powerpoint' && trailingAfterPt > 0
      ? { textTrailPt: trailingAfterPt }
      : {}),
    ...(text?.chain ? { textChain: text.chain } : {}),
    ...(textClip ? { textClip } : {}),
    insetLeftPt,
    insetRightPt,
    insetTopPt,
    insetBottomPt,
    ...(outlineIn > 0 ? { outlineInPt: outlineIn } : {}),
    anchor: text?.anchor ?? 't',
    ...(text?.anchorCtr === true ? { anchorCtr: true as const } : {}),
    ...(upright ? { upright } : {}),
    ...(options.typesetBy === 'word' ? { flipVTurnsText: true } : {}),
    ...(vertical ? { vertical } : {}),
    ...(shape.altText ? { altText: shape.altText } : {}),
    ...(shape.float ? { float: shape.float } : {}),
  };
}

// Build the `cm` matrix that places a shape's local y-up frame on the page at
// bottom-left (pageX, pageY), rotated about its centre and optionally flipped.

/**
 * MS-EMF / MS-WMF — a metafile picture as the primitives a chart is made of,
 * scaled from its own logical box into the box the drawing reserves.
 *
 * A metafile IS a little drawing program, and what it draws is paths and words:
 * the same two things a chart's layout carries, placed in the same local y-up
 * frame. So one is turned into the other rather than growing a block kind, a
 * pagination arm and an emitter of its own.
 */
function layoutMetafileBlock(
  image: ImageBlock,
  pic: MetaPicture,
  blitted: ReadonlyArray<string> | undefined,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  contentWidth: number,
  maxHeight?: number,
  box?: RelativeBox,
): ChartBlockLaidOut {
  const placed = layoutImageBlock(image, undefined, contentWidth, maxHeight, box);
  const widthPt = placed.widthPt;
  const heightPt = placed.heightPt;
  const layout = rotateDrawing(
    metafileDrawing(pic, widthPt, heightPt, options, fontResources, image.colorChange, blitted),
    // §20.1.7.6 `a:xfrm @rot` — the drawing's own turn, clockwise. A chart
    // block has no rotation of its own, so the primitives take it: tdf103001
    // .docx leans two of its three cliparts and we stood all three upright.
    (image.rotation60k ?? 0) / 60000,
    widthPt / 2,
    heightPt / 2,
  );
  const pp = image.paragraphProperties;
  const lineExtraPt = image.float ? 0 : pictureLineExtra(pp, options);
  return {
    kind: 'chart',
    widthPt,
    heightPt,
    layout,
    resolvedAlignment: pp.alignment ?? 'left',
    spacingBeforePt: pp.spacingBefore ?? 0,
    spacingAfterPt: (pp.spacingAfter ?? 0) + lineExtraPt,
    ...(lineExtraPt > 0 ? { lineExtraPt } : {}),
    figureRole: 'Image',
    ...(image.altText ? { altText: image.altText } : {}),
    ...(image.float ? { float: image.float } : {}),
  };
}

/** The same primitives, turned `deg` CLOCKWISE about a point of the local frame. */
function rotateDrawing(layout: ChartLayout, deg: number, cx: number, cy: number): ChartLayout {
  if (!deg) return layout;
  // The frame is y-up, so a clockwise turn on the page is a negative angle here.
  const a = (-deg * Math.PI) / 180;
  const cos = Math.cos(a);
  const sin = Math.sin(a);
  const at = (x: number, y: number): { x: number; y: number } => ({
    x: cx + (x - cx) * cos - (y - cy) * sin,
    y: cy + (x - cx) * sin + (y - cy) * cos,
  });
  return {
    shapes: layout.shapes.map((sh) => ({
      ...(sh.seq !== undefined ? { seq: sh.seq } : {}),
      ...sh,
      paths: sh.paths.map((path) => ({
        ...path,
        segments: path.segments.map((seg) => {
          if (seg.op === 'close') return seg;
          if (seg.op === 'cubic') {
            const c1 = at(seg.x1, seg.y1);
            const c2 = at(seg.x2, seg.y2);
            const e = at(seg.x, seg.y);
            return { op: 'cubic' as const, x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: e.x, y: e.y };
          }
          const p = at(seg.x, seg.y);
          return { op: seg.op, x: p.x, y: p.y };
        }),
      })),
    })),
    texts: layout.texts.map((t) => {
      const p = at(t.x, t.y);
      return { ...t, x: p.x, y: p.y, rotationDeg: (t.rotationDeg ?? 0) - deg };
    }),
    // A bitmap turns about its own CENTRE, so that is the point moved: the
    // corner it is placed by would walk the picture around the frame.
    ...(layout.images
      ? {
          images: layout.images.map((img) => {
            const c = at(img.x + img.width / 2, img.y + img.height / 2);
            return {
              ...img,
              x: c.x - img.width / 2,
              y: c.y - img.height / 2,
              rotationDeg: (img.rotationDeg ?? 0) + deg,
            };
          }),
        }
      : {}),
  };
}

/**
 * A metafile's primitives, scaled from its own logical box into a `widthPt` ×
 * `heightPt` one and turned y-up about its bottom-left corner — the frame both
 * a chart block and an inline picture token are drawn in.
 */
function metafileDrawing(
  pic: MetaPicture,
  widthPt: number,
  heightPt: number,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  colorChange?: ImageBlock['colorChange'],
  blitted?: ReadonlyArray<string>,
): ChartLayout {
  // §20.1.8.16 — the colour the picture declares away. In a metafile that is
  // not a pixel operation: a primitive painted in it is either repainted or
  // not drawn at all, which is how tdf113163's white ground disappears and
  // lets the black slide through.
  const recolour = (hex: string | undefined): string | undefined | null => {
    if (hex === undefined || colorChange === undefined) return hex;
    if (hex.toUpperCase() !== colorChange.fromHex.toUpperCase()) return hex;
    return colorChange.transparent ? null : colorChange.toHex;
  };
  const sx = widthPt / pic.width;
  const sy = heightPt / pic.height;
  // The metafile's y runs DOWN from its own top; the primitives' frame runs UP
  // from the box's bottom-left corner.
  const mapX = (x: number): number => (x - pic.left) * sx;
  const mapY = (y: number): number => heightPt - (y - pic.top) * sy;

  const shapes: Array<ChartShapePrim> = [];
  const texts: Array<ChartTextPrim> = [];
  const images: Array<ChartImagePrim> = [];
  // The picture's own order, kept so the page can paint it back (a label the
  // drawing buries under a later panel must stay buried).
  let seq = 0;
  let blit = 0;
  for (const prim of pic.prims) {
    if (prim.kind === 'image') {
      // The blitted bitmaps were prepared in this same order, so the counter
      // that walks them is the one that names them.
      const resourceName = blitted?.[blit++] ?? '';
      if (resourceName === '') {
        seq++;
        continue;
      }
      images.push({
        seq: seq++,
        resourceName,
        x: mapX(prim.x),
        // The metafile's box hangs DOWN from its corner; the local frame's
        // origin is the bottom-left, so the picture stands on its lower edge.
        y: mapY(prim.y + prim.height),
        width: prim.width * sx,
        height: prim.height * sy,
      });
      continue;
    }
    if (prim.kind === 'path') {
      const fill = recolour(prim.fillColorHex);
      const strokeHex = recolour(prim.stroke?.colorHex);
      // Nothing left to paint: the primitive was the colour that goes away.
      if (fill === null && (prim.stroke === undefined || strokeHex === null)) {
        seq++;
        continue;
      }
      shapes.push({
        seq: seq++,
        paths: prim.paths.map((path) => ({
          ...path,
          segments: path.segments.map((seg) =>
            seg.op === 'close'
              ? seg
              : seg.op === 'cubic'
                ? {
                    op: 'cubic' as const,
                    x1: mapX(seg.x1),
                    y1: mapY(seg.y1),
                    x2: mapX(seg.x2),
                    y2: mapY(seg.y2),
                    x: mapX(seg.x),
                    y: mapY(seg.y),
                  }
                : { op: seg.op, x: mapX(seg.x), y: mapY(seg.y) },
          ),
        })),
        ...(fill !== undefined && fill !== null ? { fillColorHex: fill } : {}),
        ...(prim.stroke && strokeHex !== null
          ? {
              stroke: {
                ...prim.stroke,
                ...(strokeHex !== undefined ? { colorHex: strokeHex } : {}),
                widthPt: Math.max(0.25, prim.stroke.widthPt * sx),
              },
            }
          : {}),
      });
      continue;
    }
    const { variant } = options.registry.resolveByStyle(prim.bold === true, prim.italic === true);
    const font = fontResources.get(variant);
    if (!font) continue;
    const sizePt = Math.max(1, prim.sizeLu * sy);
    const textHex = recolour(prim.colorHex);
    if (textHex === null) {
      seq++;
      continue;
    }
    const line = makeChartLabelLine([{ text: prim.text, font }], sizePt, textHex ?? prim.colorHex);
    const shift =
      prim.alignH === 'center'
        ? -line.contentWidthPt / 2
        : prim.alignH === 'right'
          ? -line.contentWidthPt
          : 0;
    // §2.1.2.4 — the point is the text's TOP unless TA_BASELINE says otherwise,
    // and a baseline sits about four fifths of the em below the top.
    const baselineY = mapY(prim.y) - (prim.alignBaseline ? 0 : sizePt * 0.8);
    texts.push({
      seq: seq++,
      line,
      x: mapX(prim.x) + shift,
      y: baselineY,
      // The escapement turns the text about its own origin, in tenths of a
      // degree counter-clockwise — the same direction a chart's labels turn.
      ...(prim.escapement ? { rotationDeg: prim.escapement / 10 } : {}),
    });
  }

  return { shapes, texts, ...(images.length > 0 ? { images } : {}) };
}

function layoutChartBlock(
  block: ChartBlock,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  contentWidth: number,
  maxHeight?: number,
  imageResources?: ReadonlyMap<string, ImageResource>,
): ChartBlockLaidOut {
  let widthPt: number = block.width;
  let heightPt: number = block.height;
  // A chart in the flow cannot be wider than the column, but an anchored one
  // is not in the column at all — as for a picture (layoutImageBlock). A
  // sheet's chart 813pt wide runs across three column bands, and shrunk to
  // the column it reached into only the first two.
  if (widthPt > contentWidth && widthPt > 0 && !isOutOfFlowFloat(block.float)) {
    const scale = contentWidth / widthPt;
    widthPt = contentWidth;
    heightPt *= scale;
  }
  if (maxHeight !== undefined && heightPt > maxHeight && heightPt > 0) {
    const scale = maxHeight / heightPt;
    widthPt *= scale;
    heightPt = maxHeight;
  }
  const chart = options.charts?.get(block.chartRelId);
  const { variant } = options.registry.resolveByStyle(false, false);
  const pieces = chart
    ? chartPieces(options, fontResources, fontResources.get(variant))
    : undefined;
  const layout =
    chart && pieces
      ? buildChartLayout(chart, widthPt, heightPt, pieces)
      : { shapes: [], texts: [] };
  const pp = block.paragraphProperties;
  // Figure alt text: the drawing's docPr description, else the chart's own title.
  const altText = block.altText ?? chart?.title;
  // §20.1.8.14 — a chart papered with a picture rather than filled with a
  // colour: chart-texture-bg.pptx tiles a woven cloth over the whole frame.
  const bgRes = chart?.frameFillImage
    ? imageResources?.get(chart.frameFillImage.resource)
    : undefined;
  const bgTile =
    chart?.frameFillImage?.tiled === true && bgRes?.prepared
      ? {
          widthPt: (bgRes.prepared.widthPx * 72) / 96,
          heightPt: (bgRes.prepared.heightPx * 72) / 96,
        }
      : undefined;
  return {
    kind: 'chart',
    widthPt,
    heightPt,
    layout,
    ...(bgRes
      ? { background: { resourceName: bgRes.resourceName, ...(bgTile ? { tile: bgTile } : {}) } }
      : {}),
    resolvedAlignment: pp.alignment ?? 'left',
    spacingBeforePt: pp.spacingBefore ?? 0,
    spacingAfterPt: pp.spacingAfter ?? 0,
    ...(altText ? { altText } : {}),
    ...(block.float ? { float: block.float } : {}),
  };
}

/** The face one piece of a chart's text is drawn in. */
interface ChartFace {
  readonly font: FontResource;
  readonly synthetic?: SyntheticFace;
}

/** A stretch of a chart's text and the one face that draws it. */
interface ChartPiece extends ChartFace {
  readonly text: string;
}

/** A chart's text cut into the stretches one face each draws. */
type ChartPieces = (text: string, font: ChartFont | undefined) => ReadonlyArray<ChartPiece>;

/**
 * Where a chart's text finds its faces: the family and weight the chart sets it
 * in, resolved as a run's are (runFontKeyAndParsed), the document's base face
 * for text that names none — which is all of a chart's text unless its reader
 * resolved the chart's own (Chart.text) — and for a character that face has no
 * glyph for, whichever face a run's falls to (see {@link runFaces}). Set in its
 * own face alone, every Chinese category and legend entry of 12843-1.xls was a
 * box beside a sheet that drew the same words.
 */
function chartPieces(
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  base: FontResource | undefined,
): ChartPieces | undefined {
  // A chart whose every text names its face asks the subset for no base face
  // (chartFonts), and where several families are loaded the base face then has
  // no resource of its own: any face on hand stands in, for text that never
  // comes.
  const fallback = base ?? fontResources.values().next().value;
  if (!fallback) return undefined;
  const cut = new Map<string, ReadonlyArray<ChartPiece>>();
  return (text, font) => {
    const key = `${chartFontKey(font)}|${text}`;
    let pieces = cut.get(key);
    if (!pieces) {
      pieces = chartSpans(options, font, text).map((span) => {
        const resource = fontResources.get(span.fontKey);
        return resource
          ? {
              text: span.text,
              font: resource,
              ...(span.synthetic ? { synthetic: span.synthetic } : {}),
            }
          : { text: span.text, font: fallback };
      });
      cut.set(key, pieces);
    }
    return pieces;
  };
}

/**
 * A string of a chart as it is drawn, cut into the stretches one face draws:
 * the same decision for the subset, the measure and the page.
 *
 * @param options The render options (the loaded faces).
 * @param font    The face the chart sets the string in, `undefined` for the
 *                document's base face.
 * @param text    The string.
 */
function chartSpans(
  options: StyledRenderOptions,
  font: ChartFont | undefined,
  text: string,
): ReadonlyArray<KeyedFace & { readonly text: string }> {
  const resolved = { ...DEFAULT_RESOLVED_RUN, ...chartRunProperties(font) };
  const own = resolved.fontFamily.ascii !== undefined || resolved.bold || resolved.italic;
  const base = options.registry.resolveByStyle(false, false);
  const primary: KeyedFace = own
    ? runFontKeyAndParsed(options, resolved.fontFamily.ascii, resolved.bold, resolved.italic)
    : { fontKey: base.variant, parsed: base.parsed };
  const faces = runFaces(options, resolved, primary, text);
  return faceSpans(faces, drawableText(faces, text));
}

/** What tells one face of a chart's text from another. */
function chartFontKey(font: ChartFont | undefined): string {
  if (!font) return '';
  const { family = '', eastAsia = '', eastAsianLang = '', bold, italic } = font;
  return [family, eastAsia, eastAsianLang, bold === true, italic === true].join('|');
}

/**
 * The faces a chart's text is set in, one per distinct family, weight and East
 * Asian face; `undefined` stands for the document's base face, which text
 * naming none is drawn in.
 */
function chartFonts(chart: Chart): ReadonlyArray<ChartFont | undefined> {
  const styles = Object.values(chart.text ?? {}).filter((s) => s !== undefined);
  if (styles.length === 0) return [undefined];
  return [...new Map(styles.map((style) => [chartFontKey(style), style])).values()];
}

// Build a chart's draw primitives (local y-up frame, origin bottom-left) from
// the pure geometry scene. Each label is measured and drawn in its own face.
// Unsupported chart types (no scene) fall back to a light bounding box
// reserving the space.
function buildChartLayout(
  chart: Chart,
  widthPt: number,
  heightPt: number,
  pieces: ChartPieces,
): ChartLayout {
  const measure = (text: string, sizePt: number, font?: ChartFont): number =>
    pieces(text, font).reduce((sum, piece) => sum + pieceWidth(piece, sizePt), 0);
  const scene = buildChartScene(chart, widthPt, heightPt, measure);
  if (!scene) {
    return {
      shapes: [
        { paths: [rectPath(widthPt, heightPt)], stroke: { colorHex: 'D9D9D9', widthPt: 1 } },
      ],
      texts: [],
    };
  }
  const shapes: Array<ChartShapePrim> = [];
  // Area-fill polygons sit at the bottom of the z-order (below gridlines/labels).
  // Z-order: the chart-space frame under everything, then a 3-D chart's walls,
  // then the gridlines, then the plotted data over them. Gridlines drawn after
  // the bars ruled white lines straight across every one of them
  // (123233_charts.xlsx).
  if (scene.background) shapes.push(rectPrim(scene.background));
  if (scene.plotBackground) shapes.push(rectPrim(scene.plotBackground));
  for (const w of scene.walls ?? []) shapes.push(polygonPrim(w));
  for (const g of scene.gridlines ?? []) shapes.push(polylinePrim(g));
  for (const pg of scene.polygons ?? []) shapes.push(polygonPrim(pg));
  for (const r of scene.rects) shapes.push(rectPrim(r));
  for (const p of scene.polylines) shapes.push(polylinePrim(p));
  for (const m of scene.marks ?? []) shapes.push(polygonPrim(m));
  for (const w of scene.wedges) shapes.push(wedgePrim(w));
  const texts: Array<ChartTextPrim> = scene.labels.map((l) => labelPrim(l, pieces(l.text, l)));
  return { shapes, texts };
}

function rectAtPath(x: number, y: number, w: number, h: number): VectorPath {
  return new PathBuilder()
    .moveTo(x, y)
    .lineTo(x + w, y)
    .lineTo(x + w, y + h)
    .lineTo(x, y + h)
    .close()
    .build();
}

// --- Conditional-format icons (E-SHEET SC1c) -------------------------------
// A glyph drawn in the cell's left gutter (CF_ICON_GUTTER_PT wide), sized to
// CF_ICON_SIZE_PT and vertically centred in the row. Built in a local y-up
// [0,size]² frame; emitRowChunk composes the page-flip transform. Single-glyph
// families (lights, arrows, signs, flags, symbols) draw one prim; the meter
// families — ratings (a bar histogram) and quarters (a clock pie) — draw several.
const CF_ICON_SIZE_PT = 9;
/** How far inside its cell Excel keeps a data bar, on every side — 2px. */
const DATA_BAR_INSET_PT = 1.5;
const CF_ICON_GUTTER_PT = 12;
// The unfilled portion of a meter glyph (ratings bars / quarter pie).
const CF_ICON_EMPTY_HEX = 'BFBFBF';

// The flag a window puts in the corner of a cell carrying a note: Excel's six
// pixels, red for a note and purple for a threaded comment.
const NOTE_FLAG_PT = 4.5;
const NOTE_FLAG_HEX = 'FF0000';
const NOTE_THREAD_HEX = '7030A0';

// A data-validation `list` cell paints a dropdown button at its right edge
// (E-SHEET SV1): a light-grey square (thin border) with a dark ▾. Sized to the
// row, capped at DROPDOWN_BUTTON_PT; the cell reserves DROPDOWN_GUTTER_PT of
// right padding so the value never runs under the button.
const DROPDOWN_BUTTON_PT = 11;
const DROPDOWN_GUTTER_PT = 13;
const DROPDOWN_FILL_HEX = 'F0F0F0';
const DROPDOWN_BORDER_HEX = 'B0B0B0';
const DROPDOWN_ARROW_HEX = '595959';

// The button (filled, thin-bordered square) + a centred ▾, in a local y-up
// [0,s]² frame; emitRowChunk composes the page-flip transform (mirrors the CF
// icon path). The triangle's apex points toward the bottom (smaller y).
function buildDropdownPrims(s: number): ReadonlyArray<ChartShapePrim> {
  return [
    {
      paths: [rectAtPath(0, 0, s, s)],
      fillColorHex: DROPDOWN_FILL_HEX,
      stroke: { colorHex: DROPDOWN_BORDER_HEX, widthPt: 0.5 },
    },
    {
      paths: [trianglePath([s / 2, s * 0.34], [s * 0.26, s * 0.64], [s * 0.74, s * 0.64])],
      fillColorHex: DROPDOWN_ARROW_HEX,
    },
  ];
}

type FilledIconShape =
  | 'circle'
  | 'square'
  | 'diamond'
  | 'triangleUp'
  | 'triangleDown'
  | 'triangleRight';

function buildCellIconShape(icon: CellIcon, s: number): ReadonlyArray<ChartShapePrim> {
  const color = icon.colorHex;
  switch (icon.shape) {
    case 'bars':
      return barsIconPrims(s, color, icon.fill);
    case 'pie':
      return pieIconPrims(s, color, icon.fill);
    case 'check':
      return [{ paths: [checkPath(s)], stroke: { colorHex: color, widthPt: s * 0.16 } }];
    case 'cross':
      return [{ paths: crossPaths(s), stroke: { colorHex: color, widthPt: s * 0.16 } }];
    case 'exclamation':
      return [
        {
          paths: [
            rectAtPath(s * 0.41, s * 0.34, s * 0.18, s * 0.56),
            rectAtPath(s * 0.41, s * 0.1, s * 0.18, s * 0.16),
          ],
          fillColorHex: color,
        },
      ];
    default:
      return [{ paths: [cellIconPath(icon.shape, s)], fillColorHex: color }];
  }
}

function cellIconPath(shape: FilledIconShape, s: number): VectorPath {
  switch (shape) {
    case 'square':
      return rectAtPath(s * 0.12, s * 0.12, s * 0.76, s * 0.76);
    case 'diamond':
      return new PathBuilder()
        .moveTo(s / 2, s * 0.92)
        .lineTo(s * 0.92, s / 2)
        .lineTo(s / 2, s * 0.08)
        .lineTo(s * 0.08, s / 2)
        .close()
        .build();
    case 'triangleUp':
      return trianglePath([s / 2, s * 0.9], [s * 0.1, s * 0.12], [s * 0.9, s * 0.12]);
    case 'triangleDown':
      return trianglePath([s / 2, s * 0.1], [s * 0.1, s * 0.88], [s * 0.9, s * 0.88]);
    case 'triangleRight':
      return trianglePath([s * 0.9, s / 2], [s * 0.12, s * 0.1], [s * 0.12, s * 0.9]);
    case 'circle':
      return circlePath(s / 2, s / 2, s * 0.42);
  }
}

// Ratings (4/5): `levels` ascending bars left→right, the first `filled` coloured.
function barsIconPrims(
  s: number,
  color: string,
  fill: CellIcon['fill'],
): ReadonlyArray<ChartShapePrim> {
  const n = Math.max(1, fill?.levels ?? 4);
  const filled = fill?.filled ?? 0;
  const gap = s * 0.12;
  const bw = (s - gap * (n - 1)) / n;
  const prims: Array<ChartShapePrim> = [];
  for (let i = 0; i < n; i++) {
    const h = s * (0.32 + (0.68 * (i + 1)) / n);
    prims.push({
      paths: [rectAtPath(i * (bw + gap), 0, bw, h)],
      fillColorHex: i < filled ? color : CF_ICON_EMPTY_HEX,
    });
  }
  return prims;
}

// Quarters (5): a clock pie — `filled` of `levels` slices coloured clockwise from
// the top over a grey base circle (bucket 0 = empty, full = a solid disc).
function pieIconPrims(
  s: number,
  color: string,
  fill: CellIcon['fill'],
): ReadonlyArray<ChartShapePrim> {
  const cx = s / 2;
  const cy = s / 2;
  const r = s * 0.46;
  const levels = Math.max(1, fill?.levels ?? 4);
  const filled = Math.max(0, Math.min(levels, fill?.filled ?? 0));
  const prims: Array<ChartShapePrim> = [
    { paths: [circlePath(cx, cy, r)], fillColorHex: CF_ICON_EMPTY_HEX },
  ];
  if (filled >= levels) {
    prims.push({ paths: [circlePath(cx, cy, r)], fillColorHex: color });
  } else if (filled > 0) {
    const start = Math.PI / 2; // 12 o'clock in the y-up frame
    const sweep = -(filled / levels) * 2 * Math.PI; // clockwise
    const [sx, sy] = arcPoint(cx, cy, r, r, start);
    prims.push({
      paths: [
        new PathBuilder()
          .moveTo(cx, cy)
          .lineTo(sx, sy)
          .append(arcToBeziers(cx, cy, r, r, start, sweep))
          .close()
          .build(),
      ],
      fillColorHex: color,
    });
  }
  return prims;
}

// Symbols: a check mark (✓) and a cross (✗) as stroked polylines.
function checkPath(s: number): VectorPath {
  return new PathBuilder()
    .moveTo(s * 0.16, s * 0.5)
    .lineTo(s * 0.4, s * 0.26)
    .lineTo(s * 0.84, s * 0.78)
    .build();
}

function crossPaths(s: number): ReadonlyArray<VectorPath> {
  return [
    new PathBuilder()
      .moveTo(s * 0.24, s * 0.24)
      .lineTo(s * 0.76, s * 0.76)
      .build(),
    new PathBuilder()
      .moveTo(s * 0.24, s * 0.76)
      .lineTo(s * 0.76, s * 0.24)
      .build(),
  ];
}

function trianglePath(a: [number, number], b: [number, number], c: [number, number]): VectorPath {
  return new PathBuilder().moveTo(a[0], a[1]).lineTo(b[0], b[1]).lineTo(c[0], c[1]).close().build();
}

// Four cubic Béziers approximating a circle (kappa = 4/3·(√2 − 1)).
function circlePath(cx: number, cy: number, r: number): VectorPath {
  const k = 0.5522847498307936 * r;
  return new PathBuilder()
    .moveTo(cx + r, cy)
    .cubicTo(cx + r, cy + k, cx + k, cy + r, cx, cy + r)
    .cubicTo(cx - k, cy + r, cx - r, cy + k, cx - r, cy)
    .cubicTo(cx - r, cy - k, cx - k, cy - r, cx, cy - r)
    .cubicTo(cx + k, cy - r, cx + r, cy - k, cx + r, cy)
    .close()
    .build();
}

// A rect's outline or a line, as the stroke a prim carries: the chart model
// states a colour, a width and a preset dash, and buildStroke turns the dash
// into the pattern the emitter draws.
function chartStroke(
  colorHex: string | undefined,
  widthPt: number | undefined,
  dash: ShapeDash | undefined,
): { stroke?: StrokeStyle } {
  if (!colorHex) return {};
  const stroke = buildStroke({ colorHex, width: pt(widthPt ?? 1), ...(dash ? { dash } : {}) });
  return stroke ? { stroke } : {};
}

function rectPrim(r: ChartRect): ChartShapePrim {
  return {
    paths: [rectAtPath(r.x, r.y, r.w, r.h)],
    ...(r.fillHex ? { fillColorHex: r.fillHex } : {}),
    ...chartStroke(r.strokeHex, r.strokeWidthPt, r.strokeDash),
  };
}

function polylinePrim(p: ChartPolyline): ChartShapePrim {
  const b = new PathBuilder();
  p.points.forEach(([x, y], i) => (i === 0 ? b.moveTo(x, y) : b.lineTo(x, y)));
  return { paths: [b.build()], ...chartStroke(p.strokeHex, p.widthPt, p.strokeDash) };
}

function polygonPrim(p: ChartPolygon): ChartShapePrim {
  const b = new PathBuilder();
  p.points.forEach(([x, y], i) => (i === 0 ? b.moveTo(x, y) : b.lineTo(x, y)));
  b.close();
  return {
    paths: [b.build()],
    ...(p.fillHex ? { fillColorHex: p.fillHex } : {}),
    ...(p.strokeHex ? { stroke: { colorHex: p.strokeHex, widthPt: p.widthPt ?? 1 } } : {}),
  };
}

function wedgePrim(w: ChartWedge): ChartShapePrim {
  const start = arcPoint(w.cx, w.cy, w.r, w.r, w.startRad);
  const b = new PathBuilder();
  // A whole disc is its rim alone: a rule out from its centre would show.
  if (Math.abs(w.sweepRad) >= 2 * Math.PI) b.moveTo(start[0], start[1]);
  else b.moveTo(w.cx, w.cy).lineTo(start[0], start[1]);
  b.append(arcToBeziers(w.cx, w.cy, w.r, w.r, w.startRad, w.sweepRad)).close();
  return {
    paths: [b.build()],
    fillColorHex: w.fillHex,
    ...(w.strokeHex ? { stroke: { colorHex: w.strokeHex, widthPt: w.strokeWidthPt ?? 1 } } : {}),
  };
}

function labelPrim(l: ChartLabel, pieces: ReadonlyArray<ChartPiece>): ChartTextPrim {
  const line = makeChartLabelLine(pieces, l.sizePt, l.colorHex);
  const w = line.contentWidthPt;
  const shift = l.align === 'center' ? -w / 2 : l.align === 'right' ? -w : 0;
  // A rotated label reads along the rotated axis, so its own alignment shifts
  // it there and not across the page.
  if (l.rotationDeg) {
    const rad = (l.rotationDeg * Math.PI) / 180;
    const across = Math.abs(l.rotationDeg) === 90 ? 0 : Math.cos(rad);
    return {
      line,
      x: l.x + shift * across,
      y: l.y + shift * Math.sin(rad),
      rotationDeg: l.rotationDeg,
    };
  }
  return { line, x: l.x + shift, y: l.y };
}

/** The width of a stretch of a chart's text at a size. */
const pieceWidth = ({ text, font, synthetic }: ChartPiece, sizePt: number): number =>
  font.measure.textWidthPt(text, sizePt) * (synthetic?.widthScale ?? 1);

// A minimal Line for a positioned chart label, one token to each face in it.
function makeChartLabelLine(
  pieces: ReadonlyArray<ChartPiece>,
  sizePt: number,
  colorHex: string,
): Line {
  const tokens = pieces.map(
    (piece): TextToken => ({
      kind: 'text',
      text: piece.text,
      isSpace: false,
      resolvedRun: {
        ...DEFAULT_RESOLVED_RUN,
        colorHex,
        fontSizePt: halfPtToPt(Math.round(sizePt * 2)),
      },
      font: piece.font,
      fontSizePt: sizePt,
      widthPt: pieceWidth(piece, sizePt),
      bidiLevel: 0,
      ...(piece.synthetic ? { synthetic: piece.synthetic } : {}),
    }),
  );
  const widthPt = tokens.reduce((sum, token) => sum + token.widthPt, 0);
  return {
    tokens,
    contentWidthPt: widthPt,
    maxFontSizePt: sizePt,
    availableWidthPt: widthPt,
    firstLine: true,
    resolved: DEFAULT_RESOLVED_PARAGRAPH,
    isLastInParagraph: true,
  };
}

/**
 * §17.2.1 — the page background's picture, with the size a TILE of it is drawn
 * at: the picture's own pixels read at 96 dpi, which is the resolution Office
 * measures a picture in.
 */
function backgroundImageOf(
  options: StyledRenderOptions,
  imageResources: ReadonlyMap<string, ImageResource>,
): { name: string; widthPt: number; heightPt: number } | undefined {
  const id = options.pageBackgroundFill?.imageResource;
  const res = id === undefined ? undefined : imageResources.get(id);
  if (!res?.resourceName || !res.prepared) return undefined;
  return {
    name: res.resourceName,
    widthPt: (res.prepared.widthPx * 72) / 96,
    heightPt: (res.prepared.heightPx * 72) / 96,
  };
}

function collectImageResources(
  body: ReadonlyArray<BodyElement>,
  headersFooters: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
  options: StyledRenderOptions,
): Map<ResourceId, ImageResource> {
  const out = new Map<ResourceId, ImageResource>();
  if (!options.resources || options.resources.size === 0) return out;

  const seen = new Set<ResourceId>();
  const visit = (elements: ReadonlyArray<BodyElement>) => {
    for (const el of elements) {
      if (el.kind === 'image') {
        if (el.image.resource) seen.add(el.image.resource);
      } else if (el.kind === 'paragraph') {
        for (const run of el.paragraph.runs) {
          if (run.inlineImage?.resource) seen.add(run.inlineImage.resource);
        }
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) {
          for (const cell of row.cells) visit(cell.content);
        }
        // …and the drawings over a spreadsheet grid (TableOverlay).
        visit(el.table.overlay?.drawings ?? []);
      } else if (el.kind === 'shape') {
        // §20.5.2.17 — including every member of a group, however deep, and the
        // picture a shape may be FILLED with (§20.1.8.14). Missed, the picture
        // inside WPGbodyPr.docx's outer circle had no resource to draw from.
        const shapeImages = (sh: ShapeBlock): void => {
          if (sh.fill.imageResource) seen.add(sh.fill.imageResource);
          if (sh.text) visit(sh.text.content);
          for (const child of sh.children ?? []) shapeImages(child.shape);
        };
        shapeImages(el.shape);
      }
    }
  };
  visit(body);
  // §20.1.8.14 — and the picture a CHART is papered with, which hangs off the
  // chart rather than off any element in the body (chart-texture-bg.pptx).
  for (const chart of options.charts?.values() ?? []) {
    if (chart.frameFillImage) seen.add(chart.frameFillImage.resource);
  }
  // §17.2.1 — and the picture the PAGE is papered with, which is in no body at
  // all: unseen here it has no resource name, and nothing would be drawn for it
  // (tdf126533_pageBitmap.docx).
  if (options.pageBackgroundFill?.imageResource !== undefined) {
    seen.add(options.pageBackgroundFill.imageResource);
  }
  for (const hf of headersFooters.values()) visit(hf);
  for (const note of options.footnotes?.values() ?? []) visit(note);
  for (const note of options.endnotes?.values() ?? []) visit(note);
  // §17.11.11 — and the separators, which print like a note.
  for (const separator of options.footnoteSeparators?.values() ?? []) visit(separator);
  for (const separator of options.endnoteSeparators?.values() ?? []) visit(separator);
  for (const comment of options.comments?.values() ?? []) visit(comment.content);

  // Only PDF/A-1 forbids transparency; PDF/A-2/3 keep the image soft mask.
  const flattenAlpha = options.pdfA ? parsePdfAProfile(options.pdfA).part === 1 : false;
  let counter = 0;
  for (const resourceId of seen) {
    const bytes = options.resources.get(resourceId);
    if (!bytes) continue;
    // An unsupported or corrupt image must not abort the whole document — skip
    // it. It then has no resource name, so nothing is drawn for it (its layout
    // box still reserves space). prepareImage is the pure decode/validate
    // expert; the emit phase replays its result, so skip semantics match by
    // construction.
    // MS-EMF / MS-WMF — a drawing program, not a raster. It is read here into
    // the primitives the layout draws; nothing embeds it, so it takes no
    // resource name.
    if (isEmf(bytes) || isWmf(bytes)) {
      try {
        const metafile = isEmf(bytes) ? readEmf(bytes) : readWmf(bytes);
        // §2.3.1 — except for the bitmaps it BLITS, which are rasters like any
        // other: each is entered as a resource of its own, so everything
        // downstream embeds and names it without a nested channel of its own.
        const metafileImages: Array<string> = [];
        for (const prim of metafile.prims) {
          if (prim.kind !== 'image') continue;
          let blitted: PreparedImage;
          try {
            blitted = prepareImage(prim.png, { flattenAlpha });
          } catch {
            metafileImages.push('');
            continue;
          }
          counter++;
          const name = `Im${counter}`;
          metafileImages.push(name);
          out.set(`${resourceId}#${String(metafileImages.length)}` as ResourceId, {
            resourceName: name,
            prepared: blitted,
          });
        }
        out.set(resourceId, {
          resourceName: '',
          metafile,
          ...(metafileImages.length > 0 ? { metafileImages } : {}),
        });
      } catch {
        // A malformed metafile is one that draws nothing, as before.
      }
      continue;
    }
    let prepared: PreparedImage;
    try {
      prepared = prepareImage(bytes, { flattenAlpha });
    } catch {
      continue;
    }
    counter++;
    out.set(resourceId, { resourceName: `Im${counter}`, prepared });
  }
  return out;
}

// A laid-out chart's primitives as page items, drawn from the box's
// bottom-left corner. The primitives live in a local y-up frame; the page flip
// composes with the corner, so every caller — body pagination, a header band,
// a text box holding one — places a chart the same way.
function chartPageItems(
  laid: ChartBlockLaidOut,
  x: number,
  bottomYUp: number,
  pageHeight: number,
  structId?: number,
): Array<PageItem> {
  const fig = structId !== undefined ? { structId } : {};
  // A drawing whose primitives carry an order is a PICTURE: it paints as one
  // thing, in that order, rather than every shape and then every label.
  const ordered =
    laid.layout.shapes.some((sh) => sh.seq !== undefined) || (laid.layout.images?.length ?? 0) > 0;
  const picture = ordered ? { pictureId: nextPictureId++ } : {};
  // §20.1.8.14 — the picture the frame is papered with, under every primitive.
  const backdrop: Array<PageItem> = [];
  if (laid.background) {
    const box = {
      x,
      y: pageHeight - (bottomYUp + laid.heightPt),
      width: laid.widthPt,
      height: laid.heightPt,
    };
    const tile = laid.background.tile;
    // A tiled fill lays whole copies from the corner, so the last row and
    // column hang past the frame: the box clips them back, exactly as a shape's
    // own outline clips the picture it is filled with.
    const clip = {
      paths: [rectPath(laid.widthPt, laid.heightPt)],
      transform: flipTransform([1, 0, 0, 1, x, bottomYUp], pageHeight),
    };
    const items = tile
      ? PageAssembler.tileItems(laid.background.resourceName, tile, box)
      : [
          {
            type: 'image' as const,
            x: pt(box.x),
            y: pt(box.y),
            width: pt(box.width),
            height: pt(box.height),
            imageResourceName: laid.background.resourceName,
          },
        ];
    for (const item of items) {
      if (item.type !== 'image') continue;
      backdrop.push({ ...item, clip, ...fig, ...picture });
    }
  }
  const shapes: Array<PageItem & { readonly seq: number }> = laid.layout.shapes.map((sh) => ({
    type: 'shape',
    shape: {
      paths: sh.paths,
      ...(sh.fillColorHex ? { fillColorHex: sh.fillColorHex } : {}),
      ...(sh.stroke ? { stroke: sh.stroke } : {}),
      transform: flipTransform([1, 0, 0, 1, x, bottomYUp], pageHeight),
    },
    ...fig,
    ...picture,
    seq: sh.seq ?? 0,
  }));
  const texts: Array<PageItem & { readonly seq: number }> = laid.layout.texts.map((t) => ({
    type: 'line',
    line: t.line,
    originX: pt(x + t.x),
    baselineY: pt(pageHeight - (bottomYUp + t.y)),
    ...(t.rotationDeg ? { rotationDeg: t.rotationDeg } : {}),
    ...fig,
    ...picture,
    seq: t.seq ?? Number.MAX_SAFE_INTEGER,
  }));
  // MS-EMF §2.3.1 — a bitmap the drawing blits, placed like any other picture:
  // the page's frame runs DOWN from its top, and the drawing's runs up.
  const blits: Array<PageItem & { readonly seq: number }> = (laid.layout.images ?? []).map(
    (img) => ({
      type: 'image',
      x: pt(x + img.x),
      y: pt(pageHeight - (bottomYUp + img.y + img.height)),
      width: pt(img.width),
      height: pt(img.height),
      imageResourceName: img.resourceName,
      ...(img.rotationDeg ? { rotationDeg: img.rotationDeg } : {}),
      ...fig,
      ...picture,
      seq: img.seq ?? 0,
    }),
  );
  const all = [...shapes, ...texts, ...blits];
  if (ordered) all.sort((a, b) => a.seq - b.seq);
  return [...backdrop, ...all.map(({ seq: _seq, ...item }) => item)];
}

// Pictures need only be told apart within one page; a running count does that.
let nextPictureId = 1;

// Sequential, non-paginated draw used for header/footer bands. Tables in
// headers/footers are uncommon in practice and skipped here for simplicity.
// Shape text: laid out axis-aligned, anchored vertically within the inset
// rect, emitted as ordinary line commands so it rides the text pass on
// top of the fill. A shape that TURNS turns its words with it (§20.1.7.6): the
// lines are placed in the box's own upright frame and then spun about the
// box's centre, exactly as the outline is.
function emitShapeText(
  sh: ShapeBlockLaidOut,
  x: number,
  bottomYUp: number,
  sink: Array<PageItem>,
  pageHeight: number,
  figId: number | undefined,
): void {
  if (sh.textLines.length === 0) return;
  // §20.1.10.55 — upright words in a box turned toward a quarter stand level
  // in the text rectangle turned that quarter about the box's centre: each
  // side's inset moves on to the next side round, and an odd quarter swaps the
  // box's width and height. Word for Mac sets a 288 × 216 pt box's upright
  // words six to a line at 45°, 60°, 90° and 270°, 3.6 pt in from the left and
  // 7.2 pt down, and eight to a line at 0°, 30° and 44° (po xA–xH); Excel sets
  // them across the anchor at every turn (xr2).
  const quarter =
    sh.upright === true && !sh.vertical && !sh.textWarp ? quarterTurns(sh.rotation60k) : 0;
  if (quarter !== 0) {
    const [l, t, r, b] = [sh.insetLeftPt, sh.insetTopPt, sh.insetRightPt, sh.insetBottomPt];
    const [left, top, right, bottom] =
      quarter === 1 ? [b, l, t, r] : quarter === 2 ? [r, b, l, t] : [t, r, b, l];
    const odd = quarter !== 2;
    const w = odd ? sh.heightPt : sh.widthPt;
    const h = odd ? sh.widthPt : sh.heightPt;
    emitShapeText(
      {
        ...sh,
        widthPt: w,
        heightPt: h,
        insetLeftPt: left,
        insetTopPt: top,
        insetRightPt: right,
        insetBottomPt: bottom,
        rotation60k: 0,
      },
      x + (sh.widthPt - w) / 2,
      bottomYUp + (sh.heightPt - h) / 2,
      sink,
      pageHeight,
      figId,
    );
    return;
  }
  // §20.1.7.6 — `a:xfrm rot` turns CLOCKWISE, and the page frame here runs
  // y-up, where a positive angle turns the other way. The outline has always
  // taken this turn (see `buildShapeTransform`); the words did not, so a label
  // set on its side came back lying flat across whatever it crossed.
  // §20.1.10.55 — `upright` asks for level words in a turned box, so the turn
  // stops at the outline: bnc762542.xlsx sets three legend labels on their side
  // and every reader draws the words flat.
  //
  // A MIRRORED box does not mirror its words: §20.1.7.6's flips mirror the
  // outline, and mirrored words are not what any reader draws. Word for Mac
  // turns them half a turn more where the box is flipped top to bottom, and
  // not at all for a flip side to side (fn-pt sA–sI: a right triangle flipped
  // top to bottom reads upside down; turned a half and flipped so, level, as
  // rot180-flipv.docx sets "Flip Vertical"; turned three quarters and flipped
  // so, on its side). Elsewhere a flipped box keeps its words level.
  const wordFlips = sh.flipVTurnsText === true;
  const level = sh.upright === true || (!wordFlips && (sh.flipH || sh.flipV));
  const turn = (sh.rotation60k || 0) / 60000 + (wordFlips && sh.flipV ? 180 : 0);
  const turnDeg = level ? 0 : -(turn >= 360 ? turn - 360 : turn);
  const centreX = x + sh.widthPt / 2;
  const centreY = bottomYUp + sh.heightPt / 2;
  // §20.1.10.83 — vertical text runs along the box's height and its lines
  // stack across its width. A quarter turn puts each line's local +x on
  // the page's +y (`vert270`, bottom-to-top) or -y (`vert`). A box that TURNS
  // as well adds its own turn on top: shape-text-rotate.pptx sets `vert` in a
  // pentagon turned a half, and both together are what reads up the page.
  if (sh.vertical) {
    const up = sh.vertical === 'vert270';
    const innerHeight = Math.max(1, sh.heightPt - sh.insetTopPt - sh.insetBottomPt);
    // Where the stack of lines begins across the width, by the same
    // anchor rule the horizontal case uses along the height.
    let across =
      sh.anchor === 'b'
        ? sh.widthPt - sh.insetRightPt - sh.textHeightPt
        : sh.anchor === 'ctr'
          ? (sh.widthPt - sh.textHeightPt) / 2
          : sh.insetLeftPt;
    for (const line of sh.textLines) {
      const h = computeLineHeight(line, line.resolved);
      const lineOffset = turnedLineStart(line, innerHeight);
      // The baseline sits `descent` in from the line's far edge, which a
      // quarter turn puts across the box rather than down it. Either turn
      // faces the glyphs' heads toward the side the stack begins on, the left
      // for `vert270` and the right for `vert`, so that edge is the line's top
      // (probe al aC: Word stands a `vert` box's first line its ascent in from
      // the right, where we stood it its descent in, its heads out of the box).
      const off = lineBaselineOffset(line, line.resolved);
      const baselineAcross = across + h - off;
      const origin = spinAboutCentre(
        up ? x + baselineAcross : x + sh.widthPt - baselineAcross,
        up
          ? bottomYUp + sh.insetBottomPt + lineOffset
          : bottomYUp + sh.heightPt - sh.insetTopPt - lineOffset,
        centreX,
        centreY,
        turnDeg,
      );
      sink.push({
        type: 'line',
        line,
        originX: pt(origin.x),
        baselineY: pt(pageHeight - origin.y),
        rotationDeg: (up ? 90 : -90) + turnDeg,
        ...(figId !== undefined ? { structId: figId } : {}),
      });
      across += h;
    }
    return;
  }
  // §20.1.9.10 — WordArt: the block is set as it stands and then bent and
  // stretched onto the shape's box, so where its lines sit is the warp's to
  // decide, not the anchor's. The lines are placed in the block's own frame
  // and the emitter maps that frame through the curve.
  if (sh.textWarp) {
    emitWarpedText(sh, sh.textWarp, x, bottomYUp, sink, pageHeight, figId);
    return;
  }
  const shapeTop = bottomYUp + sh.heightPt;
  const innerWidth = Math.max(1, sh.widthPt - sh.insetLeftPt - sh.insetRightPt);
  // §21.1.2.1.1 `anchorCtr` — the lines are aligned within the text's own
  // bounds, as wide as the widest line with its indents, and those bounds
  // stand in the middle of the box (LibreOffice 26.8 on 41246-2's pyramid).
  const boundsWidth = sh.anchorCtr
    ? Math.min(
        innerWidth,
        sh.textLines.reduce(
          (widest, l) =>
            Math.max(
              widest,
              lineLeftPt(l.resolved, l.firstLine) + l.contentWidthPt + l.resolved.indentRight,
            ),
          0,
        ),
      )
    : innerWidth;
  const alignWidth = boundsWidth > 0 ? boundsWidth : innerWidth;
  const boundsLeft = sh.insetLeftPt + (innerWidth - alignWidth) / 2;
  let textY: number;
  const anchoredHeight = sh.textHeightPt - (sh.textTrailPt ?? 0);
  if (sh.anchor === 'b') {
    textY = bottomYUp + sh.insetBottomPt + anchoredHeight;
  } else if (sh.anchor === 'ctr') {
    // §20.1.10.59 — centred between the insets, not in the whole box: Word
    // for Mac centres three lines in a box inset 0 at the top and 72 pt at
    // the foot 36 pt above its middle, and a triangle's lines in the half
    // below its apex (fn-pt uA–uD).
    textY =
      bottomYUp +
      sh.insetBottomPt +
      (sh.heightPt - sh.insetTopPt - sh.insetBottomPt + anchoredHeight) / 2;
  } else {
    textY = shapeTop - sh.insetTopPt;
  }
  textY -= sh.textLeadPt ?? 0;
  // Where the paragraph the current line belongs to began (y-up), for the band
  // its `w:shd` paints behind it: for a bordered one, where its box does.
  let paragraphTop: number | undefined;
  // §17.3.1.24 — whether the box's part here holds its paragraph's first line,
  // and where the box above ended when it goes on into this one (BorderBox).
  let partFirst = false;
  let boxEnd: number | undefined;
  sh.textLines.forEach((line, i) => {
    const lineTop = textY;
    textY -= computeLineHeight(line, line.resolved);
    // A line takes its slack between its paragraph's indents, as in the body
    // and a cell (probe al aA: Word ends a right-aligned line indented 36 and
    // 18 pt at its right indent, where we ended it 54 pt past it). What the
    // line holds instead of words — a chart, a drawing, a table — is set as
    // the body sets such a block, across the whole box.
    const lineOffset = alignmentOffset(
      lineAlignment(line),
      line.contentWidthPt,
      paragraphMaxWidth(line.resolved, alignWidth, line.firstLine),
    );
    const blockOffset =
      boundsLeft -
      sh.insetLeftPt +
      alignmentOffset(lineAlignment(line), line.contentWidthPt, alignWidth);
    if (line.firstLine || paragraphTop === undefined) {
      const box = sh.textLineBoxes?.get(i);
      partFirst = line.firstLine;
      paragraphTop =
        box && line.firstLine
          ? box.joinsAbove && boxEnd !== undefined
            ? boxEnd
            : lineTop + box.topPt
          : lineTop;
      boxEnd = undefined;
    }
    // §17.3.1.31 — the band behind the paragraph, as the page draws it, from
    // its first line's top to its last line's foot between its indents. A text
    // box drew none: issue #136's probe shades a paragraph white inside a dark
    // box, and Word paints the white band where we left the box's blue. A box
    // that turns would need the band turned with it, which a fill cannot be.
    if (line.isLastInParagraph || i === sh.textLines.length - 1) {
      // A table, chart or drawing stands on a line of its own with no
      // paragraph's properties behind it.
      const block =
        sh.textTables?.has(i) === true ||
        sh.textCharts?.has(i) === true ||
        sh.textShapes?.has(i) === true;
      // §17.3.1.24 — a bordered one's box as the body's: band and rules run
      // out past the box's outline (fn-bdr2 xA, xF).
      const box = turnDeg === 0 && !block ? sh.textLineBoxes?.get(i) : undefined;
      const part = box
        ? boxPartItems(
            line.resolved,
            box,
            {
              left: x + sh.insetLeftPt,
              right: x + sh.insetLeftPt + innerWidth,
              topY: paragraphTop,
              textFootY: textY,
              first: partFirst,
              last: line.isLastInParagraph === true,
            },
            pageHeight,
          )
        : undefined;
      if (part) {
        sink.push(...part.items);
        if (box?.joinsBelow === true && line.isLastInParagraph === true) boxEnd = part.endY;
      }
      const band =
        turnDeg === 0 && !block && !part
          ? paragraphShadingItem(
              line.resolved,
              x + sh.insetLeftPt + line.resolved.indentLeft,
              x + sh.insetLeftPt + innerWidth - line.resolved.indentRight,
              paragraphTop,
              textY,
              pageHeight,
              // Word's band stops at the outline's inner edge (probes tB, tG, tJ).
              [x + (sh.outlineInPt ?? 0), x + sh.widthPt - (sh.outlineInPt ?? 0)],
            )
          : undefined;
      if (band) sink.push(band);
      paragraphTop = undefined;
    }
    const nested = sh.textCharts?.get(i);
    if (nested) {
      sink.push(
        ...chartPageItems(nested, x + sh.insetLeftPt + blockOffset, textY, pageHeight, figId),
      );
      return;
    }
    const drawing = sh.textShapes?.get(i);
    if (drawing) {
      emitShapeItems(drawing, x + sh.insetLeftPt + blockOffset, textY, sink, pageHeight, figId);
      return;
    }
    const table = sh.textTables?.get(i);
    if (table) {
      // The line reserved the table's height, so its rows run from the line's
      // TOP down, the way the band and the page draw a table.
      let rowY = textY + table.heightPt;
      const drawn: Array<PageItem> = [];
      for (const row of table.rows) {
        emitRowChunk(
          drawn,
          row,
          x + sh.insetLeftPt + blockOffset + table.xOffsetPt,
          rowY,
          pageHeight,
          table.colCount,
        );
        rowY -= row.heightPt;
      }
      // The table paints inside the box's picture, in the order it is pushed
      // (see emitShapeItems), so it is pushed in the order the page's passes
      // would paint it: every fill, then images, then every rule, then shapes.
      // Row by row instead, the next row's shading lands on the rule under
      // the row above it.
      sink.push(...inPassOrder(drawn));
      return;
    }
    // §17.3.1.12 — the paragraph's indent, which the page, the band and a table
    // cell all apply and a text box did not: the bullets of a slide stood in
    // the margin and their text began wherever the dot ended
    // (ArtisticEffectSample's list hangs its text 40pt in).
    const indentLeft = lineLeftPt(line.resolved, line.firstLine);
    const origin = spinAboutCentre(
      x + boundsLeft + indentLeft + lineOffset,
      textY + lineBaselineOffset(line, line.resolved),
      centreX,
      centreY,
      turnDeg,
    );
    // A box that cuts its text cuts each line at its top and foot, and at its
    // sides where it says so; elsewhere the cut reaches as far as the line
    // does, so that it cuts nothing there. A box that turns would need the cut
    // turned with it.
    const cut = sh.textClip && turnDeg === 0 ? sh.textClip : undefined;
    const clip = cut
      ? {
          left: cut.horizontal ? x : Math.min(x, origin.x),
          right: cut.horizontal
            ? x + sh.widthPt
            : Math.max(x + sh.widthPt, origin.x + line.contentWidthPt),
          top: cut.vertical ? shapeTop : Math.max(shapeTop, lineTop),
          foot: cut.vertical ? bottomYUp : Math.min(bottomYUp, textY),
        }
      : undefined;
    sink.push({
      type: 'line',
      line,
      originX: pt(origin.x),
      baselineY: pt(pageHeight - origin.y),
      ...(turnDeg !== 0 ? { rotationDeg: turnDeg } : {}),
      ...(clip
        ? {
            clip: {
              x: pt(clip.left),
              y: pt(pageHeight - clip.top),
              width: pt(clip.right - clip.left),
              height: pt(clip.top - clip.foot),
            },
          }
        : {}),
      ...(figId !== undefined ? { structId: figId } : {}),
    });
    textY -= sh.textLineGaps?.get(i) ?? 0;
  });
}

/**
 * A point spun about another, counter-clockwise in the y-up page frame.
 *
 * @param px  The point's x.
 * @param py  The point's y (y-up).
 * @param cx  The centre's x.
 * @param cy  The centre's y (y-up).
 * @param deg How far to turn, counter-clockwise; zero returns the point.
 * @returns The turned point.
 */
function spinAboutCentre(
  px: number,
  py: number,
  cx: number,
  cy: number,
  deg: number,
): { x: number; y: number } {
  if (deg === 0) return { x: px, y: py };
  const rad = (deg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const dx = px - cx;
  const dy = py - cy;
  return { x: cx + dx * cos - dy * sin, y: cy + dx * sin + dy * cos };
}
/**
 * §20.1.9.10 — place a WordArt body's lines in the block's own frame and hand
 * each one the warp that maps that frame onto the shape's box.
 *
 * The block is laid out flat: its lines stack by their own heights, each
 * aligned within the widest of them, and its ink starts at the box's top-left
 * corner. Nothing here bends anything — the emitter does that, glyph by glyph,
 * from the two frames this records.
 *
 * @param sh         The laid-out shape.
 * @param warp       The shape's warp and the block's ink reach.
 * @param x          The shape's left edge on the page.
 * @param bottomYUp  The shape's bottom edge, y-up from the page's bottom.
 * @param sink       Where the line items are pushed.
 * @param pageHeight The page's height, for the y-up ⇄ top-left conversion.
 * @param figId      The tagged-PDF Figure this text belongs to, when it has one.
 */
function emitWarpedText(
  sh: ShapeBlockLaidOut,
  warp: NonNullable<ShapeBlockLaidOut['textWarp']>,
  x: number,
  bottomYUp: number,
  sink: Array<PageItem>,
  pageHeight: number,
  figId: number | undefined,
): void {
  const boxX = x + sh.insetLeftPt;
  const boxY = pageHeight - (bottomYUp + sh.heightPt) + sh.insetTopPt;
  const boxWidth = Math.max(1, sh.widthPt - sh.insetLeftPt - sh.insetRightPt);
  const boxHeight = Math.max(1, sh.heightPt - sh.insetTopPt - sh.insetBottomPt);
  // The block is as wide as its widest line; a shorter one sits inside it by
  // its own alignment, so a centred second line stays centred once bent.
  const srcWidth = Math.max(1, ...sh.textLines.map((l) => l.contentWidthPt));
  // Walk the lines down the block, then shift the whole stack so its ink — not
  // its first line box — begins at the box's top edge.
  const baselines: Array<number> = [];
  let top = 0;
  sh.textLines.forEach((line, i) => {
    const h = computeLineHeight(line, line.resolved);
    baselines.push(top + h - lineBaselineOffset(line, line.resolved));
    top += h + (sh.textLineGaps?.get(i) ?? 0);
  });
  const first = baselines[0] ?? 0;
  const last = baselines[baselines.length - 1] ?? 0;
  const srcTop = boxY;
  const srcHeight = Math.max(1, last - first + warp.inkAbovePt + warp.inkBelowPt);
  const shift = srcTop + warp.inkAbovePt - first;
  sh.textLines.forEach((line, i) => {
    // A warped line holds words and nothing else: a chart, a nested drawing or
    // a table inside a WordArt body has no glyphs for the curve to bend, and
    // the flat path already draws all three.
    if (sh.textCharts?.has(i) === true || sh.textShapes?.has(i) === true) return;
    if (sh.textTables?.has(i) === true) return;
    sink.push({
      type: 'line',
      line,
      originX: pt(boxX + alignmentOffset(lineAlignment(line), line.contentWidthPt, srcWidth)),
      baselineY: pt(baselines[i]! + shift),
      warp: {
        preset: warp.preset,
        ...(warp.adjust !== undefined ? { adjust: warp.adjust } : {}),
        boxX: pt(boxX),
        boxY: pt(boxY),
        boxWidth: pt(boxWidth),
        boxHeight: pt(boxHeight),
        srcX: pt(boxX),
        srcWidth: pt(srcWidth),
        srcTop: pt(srcTop),
        srcHeight: pt(srcHeight),
      },
      ...(figId !== undefined ? { structId: figId } : {}),
    });
  });
}

// One shape, `bottomYUp` being its own bottom edge. §20.5.2.17 — a group
// draws nothing itself and then draws its members, each at the corner it
// holds within the group's box.
/**
 * §20.4.2.4 — what a cell needs to place a drawing anchored inside it: the
 * page's float layers to draw into, the page boxes an anchor may name, and the
 * exclusion the wrapped ones claim from the body text.
 */
interface CellAnchorCtx {
  /** The layer a float of this z-order belongs in, behind or in front. */
  readonly sink: (behind: boolean, zOrder: number | undefined) => Array<PageItem>;
  /** The page and margin boxes; the column and anchor are replaced per cell. */
  readonly frame: FloatFrame;
  readonly exclude: (
    f: FloatAnchor,
    x: number,
    topYUp: number,
    widthPt: number,
    heightPt: number,
  ) => void;
  readonly pageHeight: number;
  /**
   * Place the outline item a cell's line opens (`Line.outline`) on this page,
   * at the cell's left edge and the line's top, with the structure node that
   * line is tagged with. Absent where a heading opens no item: a header row
   * repeated on the next page, a nested table.
   */
  readonly outline?: (
    seed: OutlineSeed,
    xLeftPt: number,
    yTopPt: number,
    structId: number | undefined,
  ) => void;
}

/** The page a table is being drawn onto, as a cell's floats need to see it. */
function cellAnchorCtx(asm: PageAssembler): CellAnchorCtx {
  return {
    sink: (behind, zOrder) =>
      PageAssembler.zSink(behind ? asm.floatsBehind : asm.floatsFront, zOrder),
    frame: asm.floatFrame(),
    exclude: (f, x, topYUp, widthPt, heightPt) => {
      asm.excludeFloat(f, x, topYUp, widthPt, heightPt);
    },
    pageHeight: asm.ctx.pageHeight,
    ...(asm.outlineMarks
      ? {
          outline: (
            seed: OutlineSeed,
            xLeftPt: number,
            yTopPt: number,
            structId: number | undefined,
          ) => {
            asm.markOutline(seed, seed, xLeftPt, yTopPt, structId);
          },
        }
      : {}),
  };
}

// One drawing anchored in a cell, drawn at the place its anchor names.
function emitCellFloat(cf: CellFloat, ctx: CellAnchorCtx, frame: FloatFrame): void {
  const float = cf.block.float;
  if (!float) return;
  const x = floatXIn(frame, float, cf.block.widthPt);
  const topYUp = floatTopYUpIn(frame, float, cf.block.heightPt);
  emitDrawing(
    cf.block,
    x,
    topYUp,
    ctx.sink(float.behind === true, float.zOrder),
    ctx.pageHeight,
    undefined,
  );
  if (float.wrap !== 'none') {
    ctx.exclude(float, x, topYUp, cf.block.widthPt, cf.block.heightPt);
  }
}

/**
 * A drawing out of the flow — a picture, a shape or a chart — in the items it
 * paints, its top-left corner at `(x, topYUp)` in the y-up cursor frame.
 *
 * @param block      The drawing, laid out.
 * @param x          Its left edge on the page.
 * @param topYUp     Its top, y-up.
 * @param sink       Where its items go.
 * @param pageHeight The page's height, for the flip into the page frame.
 * @param figId      The tagged-PDF Figure its items belong to, if any.
 */
function emitDrawing(
  block: DrawingLaidOut,
  x: number,
  topYUp: number,
  sink: Array<PageItem>,
  pageHeight: number,
  figId: number | undefined,
): void {
  if (block.kind === 'shape') {
    emitShapeItems(block, x, topYUp - block.heightPt, sink, pageHeight, figId);
    return;
  }
  if (block.kind === 'chart') {
    sink.push(...chartPageItems(block, x, topYUp - block.heightPt, pageHeight, figId));
    return;
  }
  const ins = block.drawInset;
  sink.push({
    type: 'image',
    x: pt(x + (ins?.dxPt ?? 0)),
    y: pt(pageHeight - (topYUp - (ins?.dyTopPt ?? 0))),
    width: pt(ins?.widthPt ?? block.widthPt),
    height: pt(ins?.heightPt ?? block.heightPt),
    imageResourceName: block.resourceName,
    ...(block.crop ? { crop: block.crop } : {}),
    ...(block.wash ? { wash: block.wash } : {}),
    ...(block.alpha !== undefined ? { alpha: block.alpha } : {}),
    ...(block.rotationDeg ? { rotationDeg: block.rotationDeg } : {}),
    ...(block.flipH ? { flipH: true } : {}),
    ...(block.flipV ? { flipV: true } : {}),
    ...(figId !== undefined ? { structId: figId } : {}),
  });
  if (block.outline) {
    sink.push(
      ...pictureOutlineItems(
        block.outline,
        x + (ins?.dxPt ?? 0),
        pageHeight - (topYUp - (ins?.dyTopPt ?? 0)),
        ins?.widthPt ?? block.widthPt,
        ins?.heightPt ?? block.heightPt,
        figId,
      ),
    );
  }
}

function emitShapeItems(
  sh: ShapeBlockLaidOut,
  x: number,
  bottomYUp: number,
  sink: Array<PageItem>,
  pageHeight: number,
  figId: number | undefined,
): void {
  const items: Array<PageItem> = [];
  emitShapeParts(sh, x, bottomYUp, items, pageHeight, figId);
  // §17.3.1 — a text box holding a table, or a shaded paragraph, draws cell
  // shading and rules of its OWN, and they lie on the box's fill. Left to the
  // page's passes they were painted with the page's tables — every fill and
  // rule before every shape — and the box's white fill then covered them:
  // issue #136's dark-blue header cell came out white, and its table lost its
  // grid. Word draws the box, then what its text draws, then the text. So the
  // box and everything it draws but its words paint as one PICTURE, in the
  // order they were pushed; the words stay in the text pass, over all of it.
  if (!items.some((c) => c.type === 'fill' || c.type === 'border')) {
    sink.push(...items);
    return;
  }
  const pictureId = nextPictureId++;
  for (const c of items) sink.push(c.type === 'line' ? c : { ...c, pictureId });
}

/**
 * Everything a shape draws — its shadow, fill, outline, the members of a group
 * and its text — in paint order, into `sink`. {@link emitShapeItems} decides
 * how the page is to paint them.
 *
 * @param sh         The laid-out shape.
 * @param x          Left edge of its box.
 * @param bottomYUp  Bottom edge of its box, in the y-up page frame.
 * @param sink       Where the items go.
 * @param pageHeight The page's height, for the flip to the page frame.
 * @param figId      Tagged-PDF structure node the shape belongs to.
 */
function emitShapeParts(
  sh: ShapeBlockLaidOut,
  x: number,
  bottomYUp: number,
  sink: Array<PageItem>,
  pageHeight: number,
  figId: number | undefined,
): void {
  // §20.1.8.14 — a picture fill is the shape's OUTLINE painted with an image,
  // so it is clipped to that outline: fdo77718.docx fills the round nodes of
  // its diagram with photographs and we drew each one as a square.
  // §20.1.8.40 — a shadow falls UNDER the shape it belongs to, and a picture
  // fill leaves the passes: the image paints in the image pass and the shape in
  // the shape pass after it, so the shadow landed on TOP of the picture and
  // darkened it (tdf112209's photograph came out a sixth darker than either
  // reference). The three pieces are tied into one PICTURE so they paint
  // together, in the order they are pushed: shadow, picture, outline.
  const castsUnderPicture = sh.fillImageResourceName !== undefined ? sh.shadow : undefined;
  const shadowedFill = castsUnderPicture !== undefined;
  const group = shadowedFill ? { pictureId: nextPictureId++ } : {};
  if (castsUnderPicture) {
    sink.push({
      type: 'shape',
      shape: {
        paths: sh.paths,
        shadow: castsUnderPicture,
        transform: flipTransform(
          buildShapeTransform(
            x,
            bottomYUp,
            sh.widthPt,
            sh.heightPt,
            sh.rotation60k,
            sh.flipH,
            sh.flipV,
          ),
          pageHeight,
        ),
      },
      ...group,
      ...(figId !== undefined ? { structId: figId } : {}),
    });
  }
  if (sh.fillImageResourceName) {
    const clip = {
      paths: sh.paths,
      transform: flipTransform(
        buildShapeTransform(
          x,
          bottomYUp,
          sh.widthPt,
          sh.heightPt,
          sh.rotation60k,
          sh.flipH,
          sh.flipV,
        ),
        pageHeight,
      ),
    };
    const fig = figId !== undefined ? { structId: figId } : {};
    // §14.1.2.5 — a tiled fill is the same picture laid over the box at its own
    // size, each copy clipped to the shape: NoFillAttrInImagedata.docx papers
    // two text boxes with a texture and stretched it came out a brown blur.
    const tile = sh.fillImageTile;
    if (tile) {
      for (const item of PageAssembler.tileItems(
        sh.fillImageResourceName,
        tile,
        {
          x,
          y: pageHeight - (bottomYUp + sh.heightPt),
          width: sh.widthPt,
          height: sh.heightPt,
        },
        sh.fillImageTileFromCentre === true,
      )) {
        if (item.type !== 'image') continue;
        sink.push({
          ...item,
          clip,
          ...fig,
          ...group,
          ...(sh.fillAlpha !== undefined ? { alpha: sh.fillAlpha } : {}),
        });
      }
    } else {
      // §20.1.8.30 — the picture is stretched into the fill rect, which is the
      // whole box unless the fill insets it.
      const r = sh.fillImageRect;
      const boxX = x + (r ? r.left * sh.widthPt : 0);
      const boxW = sh.widthPt * (r ? 1 - r.left - r.right : 1);
      const boxH = sh.heightPt * (r ? 1 - r.top - r.bottom : 1);
      const boxTop = pageHeight - (bottomYUp + sh.heightPt) + (r ? r.top * sh.heightPt : 0);
      sink.push({
        type: 'image',
        x: pt(boxX),
        y: pt(boxTop),
        width: pt(boxW),
        height: pt(boxH),
        imageResourceName: sh.fillImageResourceName,
        ...(sh.fillImageCrop ? { crop: sh.fillImageCrop } : {}),
        ...(sh.fillAlpha !== undefined ? { alpha: sh.fillAlpha } : {}),
        ...(sh.fillImageDuotone ? { duotone: sh.fillImageDuotone } : {}),
        clip,
        ...fig,
        ...group,
      });
    }
  }
  // The arrowheads ride the same placement as the shape, filled in the
  // stroke's own colour: a decoration is a shape, not a pen.
  if (sh.markerPaths && sh.stroke) {
    sink.push({
      type: 'shape',
      shape: {
        paths: sh.markerPaths,
        fillColorHex: sh.stroke.colorHex,
        transform: flipTransform(
          buildShapeTransform(
            x,
            bottomYUp,
            sh.widthPt,
            sh.heightPt,
            sh.rotation60k,
            sh.flipH,
            sh.flipV,
          ),
          pageHeight,
        ),
      },
      ...(figId !== undefined ? { structId: figId } : {}),
    });
  }
  if (sh.paths.some((path) => path.segments.length > 0)) {
    sink.push({
      type: 'shape',
      shape: {
        paths: sh.paths,
        ...(sh.fillColorHex ? { fillColorHex: sh.fillColorHex } : {}),
        ...(sh.fillGradient ? { fillGradient: sh.fillGradient } : {}),
        ...(sh.fillAlpha !== undefined ? { fillAlpha: sh.fillAlpha } : {}),
        ...(sh.stroke ? { stroke: sh.stroke } : {}),
        // Drawn already, under the picture, when the fill is one.
        ...(sh.shadow && !shadowedFill ? { shadow: sh.shadow } : {}),
        transform: flipTransform(
          buildShapeTransform(
            x,
            bottomYUp,
            sh.widthPt,
            sh.heightPt,
            sh.rotation60k,
            sh.flipH,
            sh.flipV,
          ),
          pageHeight,
        ),
      },
      ...group,
      ...(figId !== undefined ? { structId: figId } : {}),
    });
  }
  for (const child of sh.children ?? []) {
    // A child's y runs DOWN from the group's top; the page frame here
    // runs up, so the group's height turns one into the other.
    emitShapeItems(
      child.laid,
      x + child.xPt,
      bottomYUp + sh.heightPt - child.yPt - child.laid.heightPt,
      sink,
      pageHeight,
      figId,
    );
  }
  if (sh.frameChrome) {
    sink.push(
      ...frameChromeItems(sh.frameChrome, x, bottomYUp, sh.widthPt, sh.heightPt, pageHeight),
    );
  }
  emitShapeText(sh, x, bottomYUp, sink, pageHeight, figId);
}

/**
 * §20.1.2.2.24 — the four rules of a picture's own frame, around the box the
 * picture is drawn in. Borders paint after images and before shapes, so the
 * frame lands on top of the picture the way Word draws it.
 *
 * @param outline  The picture's frame.
 * @param x        Left edge of the picture box.
 * @param topY     Distance from the page TOP down to the box's top edge.
 * @param widthPt  Box width.
 * @param heightPt Box height.
 * @param structId Tagged-PDF structure node the picture belongs to.
 * @returns One {@link BorderItem} per side.
 */
function pictureOutlineItems(
  outline: PictureOutline,
  x: number,
  topY: number,
  widthPt: number,
  heightPt: number,
  structId: number | undefined,
): Array<PageItem> {
  return (['top', 'bottom', 'left', 'right'] as const).map((side) => ({
    type: 'border' as const,
    side,
    x: pt(x),
    y: pt(topY),
    width: pt(widthPt),
    height: pt(heightPt),
    borderSizePt: outline.widthPt,
    borderColorHex: outline.colorHex,
    ...(structId !== undefined ? { structId } : {}),
  }));
}

// `startY` is in the internal y-up frame the band math works in; the emitted
// items carry top-left coordinates like everything else on a page.
function drawBlocksSequentially(
  blocks: ReadonlyArray<LaidOutBlock>,
  startX: number,
  startY: number,
  pageHeight: number,
  contentWidth: number,
  // Tagged PDF: stamp every emitted line with this structure node (used by
  // the footnote band; header/footer bands stay artifact-marked instead).
  structId: number | undefined,
  // §20.4.2.10/§20.4.2.11 — the page and text area an anchored drawing in the
  // band is placed against, as it would be in the body.
  frame: BandFloatFrame,
  // Whether paragraph spacing stacks as Word stacks it (see SpacingStack).
  collapse = false,
  // §17.3.1.11 — a paragraph laid out again at per-line widths: given, the
  // lines beside a drop cap in the band stand beside it, as in the body.
  reflow?: (paragraph: Paragraph, widths: ReadonlyArray<number>) => ParagraphBlock,
): Array<PageItem> {
  const out: Array<PageItem> = [];
  let cursorY = startY;
  const spacing = new SpacingStack(collapse);
  // §17.3.1.24 — where the box of the paragraph above ended, when it goes on
  // into the next (see BorderBox).
  let boxEnd: number | undefined;
  // §17.3.1.11 — the drop caps in the band: the letter's items, its box (y-up)
  // and how far down it is cut, as the body keeps them (PageAssembler.dropCaps).
  const caps: Array<{
    readonly items: Array<PageItem>;
    readonly from: number;
    readonly to: number;
    readonly x0: number;
    readonly x1: number;
    readonly topYUp: number;
    readonly bottomYUp: number;
    readonly heightPt: number;
    footYUp: number;
  }> = [];
  // The drop cap a line from `yTop` down `h` stands beside, and how far its
  // start moves for it: to the frame's edge, or the paragraph's indent where
  // that is further (see PageAssembler.lineGeometryAt).
  const besideCap = (yTop: number, h: number, indentPt: number) => {
    for (const cap of caps) {
      if (cap.x1 <= startX + 1e-6 || cap.x0 >= startX + contentWidth) continue;
      if (yTop - h >= cap.topYUp || !startsAboveDropCapFoot(yTop, h, cap)) continue;
      return { cap, shift: Math.max(0, cap.x1 - startX - Math.max(0, indentPt)) };
    }
    return undefined;
  };
  // An anchored drawing hangs off the paragraph the band's cursor has reached,
  // and its band has one column, its own text area. Its left edge and top, on
  // the page; undefined when the block is not anchored and flows instead.
  const anchoredAt = (
    float: FloatAnchor | undefined,
    widthPt: number,
    heightPt: number,
  ): { readonly x: number; readonly top: number } | undefined => {
    if (!float) return undefined;
    const at: FloatFrame = {
      ...frame,
      columnLeft: startX,
      columnWidth: contentWidth,
      anchorY: cursorY,
    };
    return { x: floatXIn(at, float, widthPt), top: floatTopYUpIn(at, float, heightPt) };
  };
  // §20.4.2.3 `@behindDoc` — a drawing that sits BEHIND the text sits behind
  // everything else in the band too, whatever order it was written in. Such a
  // drawing is out of the flow, so drawing it first costs the cursor nothing.
  // tdf120760_ZOrderInHeader.docx papers its header with one and hangs a red
  // stamp above it; taken in document order the paper covered the stamp.
  const isBehind = (b: LaidOutBlock): boolean =>
    'float' in b && (b as { readonly float?: FloatAnchor }).float?.behind === true;
  const ordered = blocks.some(isBehind)
    ? [...blocks.filter(isBehind), ...blocks.filter((b) => !isBehind(b))]
    : blocks;
  for (const block of ordered) {
    // A header is not only paragraphs. A letterhead is very often ONE TABLE —
    // logo in the left cell, institute in the right — and the band drew
    // paragraphs alone, so such a document lost its header and its footer
    // whole: 090716_Studentische_Arbeit_VWS.docx prints a green crest and two
    // rules across every one of its six pages and we printed none of it.
    // No pagination here and no tagging: a band is one page's worth by
    // construction, and its contents are artifacts.
    if (block.kind === 'table') {
      // §17.4.58 — a floating table in a BAND stands at its anchor like any
      // other float, and takes no room in the band's flow. Drawn in flow, the
      // banner tdf105688.docx pins across the top of its page sat inside the
      // margins and 78pt too low, because a `w:tblpPr` was read everywhere but
      // here.
      const anchored = isOutOfFlowFloat(block.float)
        ? anchoredAt(block.float, block.totalWidthPt, block.heightPt)
        : undefined;
      if (anchored !== undefined) {
        let rowY = anchored.top;
        for (const row of block.rows) {
          emitRowChunk(out, row, anchored.x, rowY, pageHeight, block.colCount);
          rowY -= row.heightPt;
        }
        continue;
      }
      const tableX = startX + block.xOffsetPt;
      for (const row of block.rows) {
        emitRowChunk(out, row, tableX, cursorY, pageHeight, block.colCount);
        cursorY -= row.heightPt;
      }
      spacing.close(0);
      continue;
    }
    // A chart is a band's content too: chart-in-footer.docx puts one in its
    // footer and we printed an empty page. Its primitives live in a local y-up
    // frame, the same one the body's pagination places.
    if (block.kind === 'chart') {
      cursorY -= spacing.open(block.spacingBeforePt) + block.heightPt;
      const offset = alignmentOffset(block.resolvedAlignment, block.widthPt, contentWidth);
      out.push(...chartPageItems(block, startX + offset, cursorY, pageHeight, structId));
      cursorY -= block.spacingAfterPt;
      spacing.close(sharedAfter(block));
      continue;
    }
    // …and a first-page header is very often nothing BUT the crest.
    if (block.kind === 'image') {
      if (block.float) cursorY -= block.spacingBeforePt;
      else cursorY -= spacing.open(block.spacingBeforePt);
      const anchored = anchoredAt(block.float, block.widthPt, block.heightPt);
      const x =
        anchored?.x ??
        startX + alignmentOffset(block.resolvedAlignment, block.widthPt, contentWidth);
      const top = anchored?.top ?? cursorY;
      out.push({
        type: 'image',
        x: pt(x),
        y: pt(pageHeight - top),
        width: pt(block.widthPt),
        height: pt(block.heightPt),
        imageResourceName: block.resourceName,
        ...(block.crop ? { crop: block.crop } : {}),
        ...(block.wash ? { wash: block.wash } : {}),
        ...(block.alpha !== undefined ? { alpha: block.alpha } : {}),
        ...(block.rotationDeg ? { rotationDeg: block.rotationDeg } : {}),
        ...(block.flipH ? { flipH: true } : {}),
        ...(block.flipV ? { flipV: true } : {}),
      });
      if (block.outline) {
        out.push(
          ...pictureOutlineItems(
            block.outline,
            x,
            pageHeight - top,
            block.widthPt,
            block.heightPt,
            structId,
          ),
        );
      }
      // An ANCHORED drawing is out of the flow: it takes no band height, or the
      // two logos FDO78292.docx anchors side by side in its footer stack up
      // instead, each pushing the other off the bottom of the page.
      if (anchored === undefined) cursorY -= block.heightPt;
      cursorY -= block.spacingAfterPt;
      if (anchored === undefined) spacing.close(sharedAfter(block));
      continue;
    }
    // A shape — in a band that is nearly always §17.3.1.11's framed paragraph,
    // the page number Word parks at one edge of the header. Placed at its own
    // anchor across the band's width, since that is the whole point of the
    // frame: FDO73546 numbers its pages this way and we numbered none.
    if (block.kind === 'shape') {
      if (block.float) cursorY -= block.spacingBeforePt;
      else cursorY -= spacing.open(block.spacingBeforePt);
      const anchored = anchoredAt(block.float, block.widthPt, block.heightPt);
      const x =
        anchored?.x ??
        startX + alignmentOffset(block.resolvedAlignment, block.widthPt, contentWidth);
      const top = anchored?.top ?? cursorY;
      const from = out.length;
      emitShapeItems(block, x, top - block.heightPt, out, pageHeight, structId);
      if (anchored !== undefined && block.float?.dropCap && reflow) {
        const gap = block.float.wrapDist?.rightPt ?? 0;
        const bottomYUp = top - block.heightPt;
        caps.push({
          items: out,
          from,
          to: out.length,
          x0: x - gap,
          x1: x + block.widthPt + gap,
          topYUp: top,
          bottomYUp,
          heightPt: block.heightPt,
          footYUp: bottomYUp,
        });
      } else if (block.float?.textFrame === true && !block.float.dropCap) {
        clipTextFrameItems(out, from, x, top, block, pageHeight);
      }
      if (anchored === undefined) cursorY -= block.heightPt;
      cursorY -= block.spacingAfterPt;
      if (anchored === undefined) spacing.close(block.spacingAfterPt);
      continue;
    }
    cursorY -= spacing.open(block.spacingBeforePt);
    // §17.3.1.24 — the box its rules make (see BorderBox): the top rule and its
    // space take their room above the first line; a box that goes on from the
    // paragraph above runs up to where that one's ended.
    const box = block.borderBox;
    const boxTopY = box?.joinsAbove === true && boxEnd !== undefined ? boxEnd : cursorY;
    boxEnd = undefined;
    cursorY -= box?.topPt ?? 0;
    // §17.3.1.11 — beside a drop cap the lines are narrowed to the room it
    // leaves them, as in the body (PageAssembler.lineWidthsFor): Word for Mac
    // sets the three lines of a header and of a footer beside a W three lines
    // deep from the W's edge (probes fn-hf hC–hF).
    const pb = caps.length > 0 && reflow && block.source ? besideCaps(block, cursorY) : block;
    // §17.3.1.24/31 — a band's paragraphs are framed and shaded like any
    // other. SdtContent.docx keeps its whole page in a header whose one
    // paragraph is ruled off underneath, and we drew the words alone.
    const bandTopY = cursorY;
    for (const line of pb.lines) {
      const h = computeLineHeight(line, pb.resolved);
      const beside = caps.length > 0 ? besideCap(cursorY, h, pb.resolved.indentLeft) : undefined;
      // The letter is cut no higher than the foot of the last line beside it.
      if (beside && cursorY - h < beside.cap.footYUp) beside.cap.footYUp = cursorY - h;
      cursorY -= h;
      const indentLeft = lineLeftPt(pb.resolved, line.firstLine);
      const offset = alignmentOffset(
        lineAlignment(line),
        line.contentWidthPt,
        line.availableWidthPt,
      );
      out.push({
        type: 'line',
        line,
        originX: pt(startX + indentLeft + offset + (beside?.shift ?? 0)),
        baselineY: pt(pageHeight - (cursorY + lineBaselineOffset(line, pb.resolved))),
        ...(structId !== undefined ? { structId } : {}),
      });
    }
    if (box) {
      const part = boxPartItems(
        pb.resolved,
        box,
        {
          left: startX,
          right: startX + contentWidth,
          topY: boxTopY,
          textFootY: cursorY,
          first: true,
          last: true,
        },
        pageHeight,
      );
      out.push(...part.items);
      cursorY = part.endY;
      if (box.joinsBelow) boxEnd = part.endY;
    } else {
      out.push(
        ...paragraphDecoration(
          pb.resolved,
          startX + pb.resolved.indentLeft,
          startX + contentWidth - pb.resolved.indentRight,
          bandTopY,
          cursorY,
          pageHeight,
        ),
      );
    }
    cursorY -= pb.spacingAfterPt;
    spacing.close(pb.spacingAfterPt);
  }
  for (const cap of caps) clipDropCapItems(cap, pageHeight);
  return out;

  /**
   * The paragraph broken again to the room the drop caps leave its lines, from
   * `topY` down at its first line's height; itself where none stands beside it.
   */
  function besideCaps(block: ParagraphBlock, topY: number): ParagraphBlock {
    const p = block.resolved;
    const lead = block.lines[0];
    const h0 = lead ? computeLineHeight(lead, p) : 0;
    const lowest = Math.min(...caps.map((c) => c.bottomYUp));
    if (h0 <= 0 || !block.source || !reflow) return block;
    const widths: Array<number> = [];
    let narrowed = false;
    for (let y = topY; widths.length < 200 && y + DROP_CAP_FOOT_PT > lowest; y -= h0) {
      const beside = besideCap(y, h0, p.indentLeft);
      const first = widths.length === 0;
      if (!beside) {
        if (narrowed) break;
        widths.push(
          Math.max(
            1,
            contentWidth - p.indentRight - p.indentLeft - (first ? p.indentFirstLine : 0),
          ),
        );
        continue;
      }
      narrowed = true;
      const room = contentWidth - beside.shift;
      widths.push(
        Math.max(1, room - p.indentRight - p.indentLeft - (first ? p.indentFirstLine : 0)),
      );
    }
    return narrowed ? reflow(block.source, widths) : block;
  }
}

// §17.3.1.31 — how far past its indents Word paints a paragraph's shading
// where no rules frame it (Word for Mac, probes sA–sM, .doc and .docx alike:
// 70.56 to 541.44 between 1-inch margins, 106.56 to 469.44 between indents of
// 36 and 72 pt: 1.5 pt cut to whole dots of its 0.24 pt grid, as a box's
// rules stand off (boxRuleOut)) — as far as a frame's (see frameShape).
// In a table cell it reaches as far, but no further than the cell's edges: a
// cell with no margin is shaded edge to edge, one 14.4 pt in from them is
// shaded 1.44 pt past its text, and a negative indent stops at the edge.
const PARAGRAPH_SHADE_OUT_PT = 1.5;

/**
 * §17.3.1.31 `w:shd` — the band behind a paragraph occupying `topY`…`bottomY`
 * (both in the y-up page frame) between its indents `x0` and `x1`: past them
 * by 1.44 pt each way where no rules frame it, as Word paints it, and line by
 * line, its spacing before and after left bare.
 *
 * @param resolved   The paragraph's resolved properties.
 * @param x0         Left edge of the band: the left indent.
 * @param x1         Right edge of the band: the right indent.
 * @param topY       Top of the paragraph's first line (y-up).
 * @param bottomY    Foot of its last line (y-up).
 * @param pageHeight The page's height, for the flip to the page frame.
 * @param within     The edges the band stops at: a table cell's, a text box's.
 * @returns The fill, or `undefined` when the paragraph is not shaded.
 */
function paragraphShadingItem(
  resolved: ResolvedParagraphProperties,
  x0: number,
  x1: number,
  topY: number,
  bottomY: number,
  pageHeight: number,
  within?: readonly [number, number],
  reach?: { readonly left: number; readonly right: number },
): FillItem | undefined {
  if (!resolved.shading) return undefined;
  // Between rules the band stays inside them, as Ream draws them at the text
  // — but in a body box, as far as Word's reaches (see boxShadeReach).
  const ruled = Object.values(resolved.borders ?? {}).some(
    (edge: Border | undefined) => edge !== undefined && edge.style !== 'none',
  );
  const out = ruled ? 0 : wholeDots(PARAGRAPH_SHADE_OUT_PT);
  // A first line hanging out past the indent is inside the band too, on the
  // right in a right-to-left paragraph — in the body, a cell, a header and a
  // text box alike, as in a box (where `reach` comes with it counted).
  const hang = reach ? 0 : Math.min(0, resolved.indentFirstLine);
  const from = x0 + (resolved.bidi === true ? 0 : hang);
  const to = x1 - (resolved.bidi === true ? hang : 0);
  const left = Math.max(from - (reach?.left ?? out), within?.[0] ?? -Infinity);
  const right = Math.min(to + (reach?.right ?? out), within?.[1] ?? Infinity);
  return {
    type: 'fill',
    x: pt(left),
    y: pt(pageHeight - topY),
    width: pt(Math.max(0, right - left)),
    height: pt(Math.max(0, topY - bottomY)),
    fillColorHex: resolved.shading.colorHex,
  };
}

/** The page's paint passes, in order: what {@link inPassOrder} sorts by. */
const PASS_RANK: Readonly<Record<PageItem['type'], number>> = {
  fill: 0,
  image: 1,
  border: 2,
  shape: 3,
  line: 4,
};

/**
 * Items in the order the page's passes paint them — fills, images, rules,
 * shapes, text — each kind kept in the order it came in. For items that will
 * paint in the order they are listed (a picture), as a table's own would.
 *
 * @param items The items, in the order they were made.
 * @returns A new array, stably sorted by pass.
 */
function inPassOrder(items: ReadonlyArray<PageItem>): Array<PageItem> {
  return items
    .map((item, at) => ({ item, at }))
    .sort((a, b) => PASS_RANK[a.item.type] - PASS_RANK[b.item.type] || a.at - b.at)
    .map(({ item }) => item);
}

/**
 * §17.3.1.31 `w:shd` and §17.3.1.24 `w:pBdr` — the band behind a paragraph and
 * the rules around it, for a paragraph occupying `topY`…`bottomY` (both in the
 * y-up page frame) between `x0` and `x1`.
 *
 * @param shaded Whether to paint the band too: the body paints it part by part.
 * @returns The fill and border items, in paint order.
 */
function paragraphDecoration(
  resolved: ResolvedParagraphProperties,
  x0: number,
  x1: number,
  topY: number,
  bottomY: number,
  pageHeight: number,
  shaded = true,
): Array<PageItem> {
  const out: Array<PageItem> = [];
  const width = Math.max(0, x1 - x0);
  const band = shaded
    ? paragraphShadingItem(resolved, x0, x1, topY, bottomY, pageHeight)
    : undefined;
  if (band) out.push(band);
  const borders = resolved.borders;
  if (!borders) return out;
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    const edge = borders[side];
    if (!edge || edge.style === 'none') continue;
    const gap = edge.spacePt ?? 0;
    const top = topY + gap;
    const bottom = bottomY - gap;
    const size = edge.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT;
    out.push({
      type: 'border',
      side,
      x: pt(x0),
      y: pt(pageHeight - top),
      width: pt(width),
      height: pt(Math.max(0, top - bottom)),
      borderSizePt: size,
      borderColorHex: edge.colorHex ?? '000000',
      ...(edge.style !== 'single'
        ? { borderStyle: edge.style, ...paragraphRuleDash(edge.style, size) }
        : {}),
    });
  }
  return out;
}

// Walk the body in document order, advancing list counters and prepending a
// marker Run (e.g. "1.", "•") plus a tab to every paragraph that references
// a list level. The level's pPr indent is applied if the paragraph has no
// indent of its own — that pushes the body text right of the marker, while a
// hanging indent (negative indentFirstLine) places the marker itself
// to the left of the body indent.

/** The faces of boxes made of each face, so a face has one (see {@link boxesOf}). */
const boxFaces = new WeakMap<ParsedTtf, ParsedTtf>();

/** The faces {@link boxesOf} made. */
const isBoxFace = new WeakSet<ParsedTtf>();

/** The face each of Word's own bolds widens (see {@link widenedFace}). */
const widenedFrom = new WeakMap<ParsedTtf, ParsedTtf>();

/** The face each face of boxes is made of: the one Word draws a list marker in. */
const boxedFace = new WeakMap<ParsedTtf, ParsedTtf>();

/**
 * `parsed` with none of its characters: each one it is asked for is its
 * missing glyph, at that glyph's width, unkerned and never joined — Word's
 * drawing of a symbol font it has no face of (`wordBoxFace`). Arimo's box is
 * Arial's 0.75 em and Tinos's Times New Roman's 0.7778.
 *
 * @param parsed The face whose box is drawn.
 * @returns The face of boxes, the same object for the same face.
 */
function boxesOf(parsed: ParsedTtf): ParsedTtf {
  let out = boxFaces.get(parsed);
  if (!out) {
    out = {
      ...parsed,
      glyphForCodepoint: () => 0,
      ligatures: new Map(),
      kerning: new Map(),
    };
    boxFaces.set(parsed, out);
    isBoxFace.add(out);
    boxedFace.set(out, parsed);
  }
  return out;
}

/**
 * The face a face of boxes is made of, as its own key: what Word draws a
 * character of such a font in where the symbol encoding cannot hold it, and a
 * list marker in, letters and all (see `wordBoxFace`).
 *
 * @param face A face of boxes ({@link boxesOf}).
 * @returns The face it is made of.
 */
function unboxed(face: KeyedFace): KeyedFace {
  return {
    ...face,
    fontKey: face.fontKey.replace(/:boxes$/u, ''),
    parsed: boxedFace.get(face.parsed) ?? face.parsed,
  };
}

// Each face widened as Word's own bold widens it, by the widening in font units
// and the characters it leaves alone.
const wordBoldFaces = new WeakMap<ParsedTtf, Map<string, ParsedTtf>>();

/**
 * `parsed` with each glyph `extra` units wider, as Word's own bold sets a face
 * it has no bold of (see `wordBoldWidening`): all but the blanks it leaves
 * alone and the glyphs with no advance, which are marks.
 *
 * @param parsed    The face.
 * @param extra     The widening, in the face's units.
 * @param unwidened The characters it leaves as wide as they are (see
 *                  `wordBoldUnwidened`).
 * @returns The widened face; the same object for the same face, widening and
 *          characters.
 */
function widenedFace(
  parsed: ParsedTtf,
  extra: number,
  unwidened: ReadonlySet<number> = WORD_BOLD_UNWIDENED,
): ParsedTtf {
  let byExtra = wordBoldFaces.get(parsed);
  if (!byExtra) {
    byExtra = new Map();
    wordBoldFaces.set(parsed, byExtra);
  }
  const at = `${extra}|${[...unwidened].join(',')}`;
  let out = byExtra.get(at);
  if (!out) {
    // The missing glyph is no blank, though a face without a space has it for
    // one: Word widens the box it draws too.
    const blanks = new Set([...unwidened].map((cp) => parsed.glyphForCodepoint(cp)));
    blanks.delete(0);
    out = {
      ...parsed,
      advanceWidths: parsed.advanceWidths.map((w, gid) =>
        w === 0 || blanks.has(gid) ? w : w + extra,
      ),
    };
    byExtra.set(at, out);
    widenedFrom.set(out, parsed);
    // Word's own bold of a face of boxes is a face of boxes too.
    if (isBoxFace.has(parsed)) {
      isBoxFace.add(out);
      boxedFace.set(out, boxedFace.get(parsed) ?? parsed);
    }
  }
  return out;
}

/** The end of the key of a face as Word's own bold sets it (see {@link wordBoldOf}). */
const WORD_BOLD_KEY = /:wordBold~[\d.]+(?:~en-em)?$/u;

// Each face as Word sets the characters of a face of cells in it, by the code
// page, the widening of Word's own bold and the face's squeeze.
const cellFaces = new WeakMap<ParsedTtf, Map<string, ParsedTtf>>();

/**
 * A face drawing the characters of a face of cells as wide as Word sets them
 * (see `wordCellChars`): each glyph at its own width in the middle of a cell
 * of Word's — an α of Noto Sans JP 0.625 em wide, in a cell of one, where
 * squeezed to the cell it stood twice as wide as MS Gothic's. Word's glyphs
 * stand in the middle of their cells: MS Gothic's θ ι κ λ μ ν ξ ο π ρ σ leave
 * 0.17 to 0.39 em of the cell left of their ink and as much right (our probe
 * cells2, 16.12, read from its render), where Ream's, set at the cell's start,
 * left none and half an em. The degree, the primes and the raised and lowered
 * figures stay at the start (see `wordCellStart`). A font of its own, whose program carries the
 * cells as its glyphs' advances and the outlines moved to the middle (see
 * `subsetTtf` and `ParsedTtf.glyphShifts`): moved on by the show operators
 * instead, as Word's own bold is (see {@link widenedFace}), a reader took the
 * rest of each cell for a space.
 *
 * @param face  The face drawing them.
 * @param page  The code page of the face Word draws them in.
 * @param extra What Word's own bold adds to each, in ems.
 * @returns The face, of its own key.
 */
function wordCellsOf<TFace extends KeyedFace>(face: TFace, page: CellSet, extra: number): TFace {
  const scale = face.synthetic?.widthScale ?? 1;
  const at = `${page}~${+(extra * 2048).toFixed(3)}~${+scale.toFixed(6)}`;
  let byKey = cellFaces.get(face.parsed);
  if (!byKey) {
    byKey = new Map();
    cellFaces.set(face.parsed, byKey);
  }
  let parsed = byKey.get(at);
  if (!parsed) {
    const units = face.parsed.unitsPerEm / scale;
    const widths = [...face.parsed.advanceWidths];
    const shifts = new Map(face.parsed.glyphShifts);
    for (const [cp, em] of wordCellChars(page)) {
      const glyph = face.parsed.glyphForCodepoint(cp);
      if (glyph === 0) continue;
      widths[glyph] = (em + extra) * units;
      // In the middle of the cell, or at its start; what Word's own bold
      // adds, after it.
      const gap = em * units - (face.parsed.advanceWidths[glyph] ?? 0);
      if (!wordCellStart(cp) && Math.round(gap / 2) !== 0) shifts.set(glyph, gap / 2);
    }
    parsed = { ...face.parsed, advanceWidths: widths, glyphShifts: shifts };
    byKey.set(at, parsed);
  }
  return { ...face, fontKey: `${face.fontKey}:wordCells~${at}`, parsed };
}

/**
 * A face as Word's own bold sets it: each glyph `em` wider, under the face's
 * squeeze (see `wordBoldWidening`), as a face of its own key, which names the
 * widening (in 2048ths of an em) and whether the en and em spaces are left.
 *
 * @param face      The face, stroked for the weight it lacks.
 * @param em        The widening, in ems.
 * @param unwidened The characters it leaves as wide as they are.
 * @returns The widened face.
 */
function wordBoldOf<TFace extends KeyedFace>(
  face: TFace,
  em: number,
  unwidened: ReadonlySet<number> = WORD_BOLD_UNWIDENED,
): TFace {
  const scale = face.synthetic?.widthScale ?? 1;
  const enEm = unwidened.has(0x2003) ? '~en-em' : '';
  return {
    ...face,
    fontKey: `${face.fontKey}:wordBold~${+(em * 2048).toFixed(3)}${enEm}`,
    parsed: widenedFace(face.parsed, (em * face.parsed.unitsPerEm) / scale, unwidened),
  };
}

/**
 * {@link wordBoldOf} by the face Word makes the bold of: its widening, and the
 * characters it leaves alone.
 *
 * @param face The face, stroked for the weight it lacks.
 * @param name The face Word draws, as the run names it.
 * @returns The widened face.
 */
function wordBoldOfNamed<TFace extends KeyedFace>(face: TFace, name: string | undefined): TFace {
  return wordBoldOf(face, wordOwnBoldWidening(name), wordBoldUnwidened(name));
}

/**
 * Under 'word', whether a bold run in a face named `name` is set in Word's own
 * bold of it: Word has no bold of the face (see `wordHasNoBold`), and Ream
 * draws the face's regular, stroked and widened as Word's, not a bold
 * substitute's wider letters.
 *
 * @param options The render options.
 * @param name    The face's name.
 * @param bold    Whether the run is bold.
 * @returns `true` where Word makes the bold.
 */
function wordMakesBold(
  options: StyledRenderOptions,
  name: string | undefined,
  bold: boolean,
): boolean {
  return (
    bold &&
    options.layoutProfile === 'word' &&
    options.typesetBy === 'word' &&
    name !== undefined &&
    wordHasNoBold(name)
  );
}

/**
 * §17.8.3 — under 'word', the face Symbol's missing-glyph box is drawn in, for
 * a character Word reads into a byte SymbolMT has no glyph at (see
 * `wordSymbolBox`): the missing glyph of the face Symbol's text is set in,
 * squeezed or stretched to SymbolMT's 1229/2048 em, and a bold one is Word's
 * own bold of it, as Word for Mac's PDFs of our probes draw it.
 *
 * @param options The render options.
 * @param name    The family the character's slot names.
 * @param bold    Whether the run is bold.
 * @param italic  Whether the run is italic.
 * @returns The face, or `undefined` outside Word's typesetting.
 */
function symbolBoxFace(
  options: StyledRenderOptions,
  name: string,
  bold: boolean,
  italic: boolean,
  em = SYMBOL_BOX_EM,
): KeyedFace | undefined {
  if (options.layoutProfile !== 'word' || options.typesetBy !== 'word') return undefined;
  const inner = runFontKeyAndParsed(options, name, false, false);
  const own = inner.parsed.advanceWidths[0] ?? 0;
  if (!(own > 0)) return undefined;
  const face = {
    fontKey: `${inner.fontKey}:boxes`,
    parsed: boxesOf(inner.parsed),
    ...syntheticFace('regular', bold, italic, (em * inner.parsed.unitsPerEm) / own),
  };
  return wordMakesBold(options, name, bold) ? wordBoldOfNamed(face, name) : face;
}

/**
 * §17.8.3 — the face a missing glyph is drawn in, for a code a face has no
 * glyph for where Word draws its missing glyph (see `wordSymbolBox`): the
 * missing glyph of the face the slot is set in, at that glyph's own width
 * (Arimo's is Arial's 0.75 em, Carlito's Calibri's 0.507), blank, as Word for
 * Mac's PDFs of our probes wsym2 and wsym3 draw it. Under `'ream'` a symbol
 * face's is drawn so too, at its stand-in's width: the stand-in's missing
 * glyph may be a box (Arimo's is, for Symbol), where Word draws nothing.
 *
 * @param options The render options.
 * @param own     The face the slot is set in.
 * @returns The face, or `undefined` outside Word's typesetting.
 */
function missingGlyphFace(options: StyledRenderOptions, own: KeyedFace): KeyedFace | undefined {
  if (options.typesetBy !== 'word') return undefined;
  if (isBoxFace.has(own.parsed)) return own;
  if (!((own.parsed.advanceWidths[0] ?? 0) > 0)) return undefined;
  return { ...own, fontKey: `${own.fontKey}:boxes`, parsed: boxesOf(own.parsed) };
}

// Resolve a run's font to a (fontKey, parsed) pair. In multi-family mode
// (options.registriesByFamily set) the key is `${familyKey}:${variant}` chosen
// from the run's declared family; otherwise it is just the variant — which keeps
// the single-family output byte-identical to before.
function runFontKeyAndParsed(
  options: StyledRenderOptions,
  ascii: string | undefined,
  bold: boolean,
  italic: boolean,
): { fontKey: string; parsed: ParsedTtf; synthetic?: SyntheticFace } {
  // The document's own embedded font (word/fonts/*.odttf), or the installed face
  // a font provider answered for the family — glyph-exact, takes priority over
  // any substitution. A bold or italic it does not carry is stroked or slanted,
  // as for a substitute: a family installed in its regular face alone drew its
  // bold runs regular.
  // Under 'word', a bold run in a face Word has no bold of is Word's own bold:
  // the regular, stroked and widened (see `wordMakesBold`).
  const wordBold = wordMakesBold(options, ascii, bold);
  if (ascii && options.embeddedFonts) {
    const name = ascii.trim().toLowerCase();
    const emb = options.embeddedFonts.get(name);
    if (emb) {
      const { variant, parsed } = emb.resolveByStyle(bold && !wordBold, italic);
      const face = {
        fontKey: `embed:${name}:${variant}`,
        parsed,
        ...syntheticFace(variant, bold, italic),
      };
      return wordBold ? wordBoldOfNamed(face, ascii) : face;
    }
  }
  // §17.8.3 — a symbol font Word has no face of is drawn as boxes: every
  // character the missing glyph of the face Word falls to (see `wordBoxFace`).
  const boxFace = ascii === undefined ? undefined : options.wordBoxFace?.(ascii);
  if (boxFace !== undefined) {
    const inner = runFontKeyAndParsed(options, boxFace, bold, italic);
    return { ...inner, fontKey: `${inner.fontKey}:boxes`, parsed: boxesOf(inner.parsed) };
  }
  const byFamily = options.registriesByFamily;
  if (byFamily && byFamily.size > 0) {
    // A family name may name the FACE as well (`Arial Black`, `DIN-Bold`), and
    // that is the only place the weight is stated — the run itself is not bold.
    const named = resolveFamilyStyle(ascii);
    let key = named.key;
    let reg = byFamily.get(key);
    if (!reg) {
      key = byFamily.keys().next().value as FamilyKey;
      reg = byFamily.get(key)!;
    }
    const wantBold = bold || named.bold === true;
    const wantItalic = italic || named.italic === true;
    const { variant, parsed } = reg.resolveByStyle(
      wantBold && !(wordBold && named.bold !== true),
      wantItalic,
    );
    const face = {
      fontKey: `${key}:${variant}`,
      parsed,
      ...syntheticFace(
        variant,
        wantBold,
        wantItalic,
        named.widthScales?.[variant] ?? named.widthScale,
      ),
    };
    return wordBold ? wordBoldOfNamed(face, ascii) : face;
  }
  const { variant, parsed } = options.registry.resolveByStyle(bold && !wordBold, italic);
  const named = resolveFamilyStyle(ascii);
  const face = {
    fontKey: variant,
    parsed,
    ...syntheticFace(variant, bold, italic, named.widthScales?.[variant] ?? named.widthScale),
  };
  return wordBold ? wordBoldOfNamed(face, ascii) : face;
}

/**
 * The face a CHARACTER falls back to when the run's own has no glyph for it.
 *
 * The curated substitutes are Latin families: Han, Kana, Hangul, Arabic, Thai,
 * the scripts of India and the geometric symbols are a notdef box in every one
 * of them, and 2145 characters of the corpus are exactly those. A face for the
 * character's writing system is fetched when the document holds one (see
 * `addScriptFonts`), and this is where a run reaches it — followed by every
 * other family already loaded, because a glyph one of them happens to carry is
 * still better than a box.
 *
 * Called from BOTH walks that need it — the glyph-subset collection and the
 * tokenizer — so the face a character is measured, subset and drawn with is one
 * decision made once.
 *
 * @param options The render options (the loaded registries).
 * @param cp      The code point with no glyph in the run's own face.
 * @param bold    Whether the run is bold…
 * @param italic  …and whether it is italic.
 * @param own     The family the run's own face substitutes, for its companion.
 * @param eastAsianLang The language of the run's East Asian text, which picks
 *                the face of its unified Han.
 * @param eastAsianFace The run's East Asian font name, which picks it ahead of
 *                the language where it names a face of one of the three.
 * @returns The face to draw it with, or `undefined` when nobody has it.
 */
function fallbackFaceKey(
  options: StyledRenderOptions,
  cp: number,
  bold: boolean,
  italic: boolean,
  own?: string,
  eastAsianLang?: string,
  eastAsianFace?: string,
): { fontKey: string; parsed: ParsedTtf; widthScale?: number } | undefined {
  const byFamily = options.registriesByFamily;
  if (!byFamily || byFamily.size === 0) return undefined;
  // A twin that lacks a whole alphabet borrows it from a family chosen for it,
  // squeezed to the width of the face the twin stands in for: Cambria's
  // Cyrillic is drawn from Noto Serif, not from the first family loaded.
  const companion = own === undefined ? undefined : companionOf(own);
  const borrowed = companion ? byFamily.get(companion.family) : undefined;
  if (companion && borrowed) {
    const { variant, parsed } = borrowed.resolveByStyle(bold, italic);
    const widthScale = companionScale(companion, cp, variant);
    if (widthScale !== undefined && parsed.glyphForCodepoint(cp) !== 0) {
      return { fontKey: `${companion.family}:${variant}`, parsed, widthScale };
    }
  }
  // Which face draws unified Han is the run's East Asian FACE where it is one
  // of Japan's, China's or Korea's, else its LANGUAGE where it names one, and
  // the document's where neither does — and that answer is already in the map:
  // the converter fetched JP exactly when it is JP, else KR when it is KR (see
  // `scriptsInFlow`). A face the language asks for and the map lacks is no
  // dead end: the loop below goes on to every other face on hand.
  const hanFace =
    hanFaceOfName(eastAsianFace) ??
    hanFaceOfLang(eastAsianLang) ??
    (byFamily.has('jp') ? 'jp' : byFamily.has('kr') ? 'kr' : 'sc');
  const script = scriptForCodepoint(cp, hanFace);
  // Noto Emoji last: the symbol faces draw their pictographs (👍 🀄) in
  // their own shapes, and it only what none of the others has.
  const order: Array<SubstituteKey> = script ? [script] : [];
  for (const key of byFamily.keys()) if (key !== script && key !== 'emoji') order.push(key);
  order.push('emoji');
  for (const key of order) {
    const reg = byFamily.get(key);
    if (!reg) continue;
    const { variant, parsed } = reg.resolveByStyle(bold, italic);
    if (parsed.glyphForCodepoint(cp) !== 0) return { fontKey: `${key}:${variant}`, parsed };
  }
  return undefined;
}

/**
 * A character no face on hand can draw, set as the letters it stands for.
 *
 * `ﬀ` (U+FB00) is one glyph for two f's — a shape of the FACE, not a letter of
 * the alphabet, and most faces carry no such code point at all: they form the
 * ligature from `ff` through their own `liga` table. `𝑝` (U+1D45D) is a lower
 * case p set in italic, given a code point of its own so that mathematics can
 * name a variable in plain text; no ordinary face carries that either. So the
 * run's own face drew nothing, no other loaded face answered, and the character
 * went out as a box or as nothing at all: bug1873345.pdf reads "different" and
 * we set "di erent", bug1529502.pdf reads "p ← trim(p)" and we set "□ ← □".
 * The letters are the same text — the ligature the face is free to form again,
 * the slant is lost, and both beat a box.
 *
 * Only where nobody can draw the character itself: one a face DOES carry is
 * drawn as written.
 *
 * @param faces The face each character of the run is drawn with ({@link runFaces}).
 * @param text  The run's text.
 * @returns The text to set, which is `text` itself unless something was undrawable.
 */
function drawableText(faces: (cp: number) => KeyedFace, text: string): string {
  if (!hasSubstitutable(text) && !hasCombiningMark(text)) return text;
  return drawnPieces(faces, text).join('');
}

/**
 * Offsets in a run's text moved to where they fall in its text as drawn
 * ({@link drawableText}).
 *
 * @param faces   The face each character of the run is drawn with.
 * @param text    The run's text.
 * @param offsets UTF-16 offsets in `text`, each at a character's start.
 * @returns The offsets in the drawn text.
 */
function drawnOffsets(
  faces: (cp: number) => KeyedFace,
  text: string,
  offsets: ReadonlyArray<number>,
): Array<number> {
  const pieces = drawnPieces(faces, text);
  const at = new Map<number, number>();
  let from = 0;
  let to = 0;
  [...text].forEach((ch, i) => {
    at.set(from, to);
    from += ch.length;
    to += pieces[i]!.length;
  });
  at.set(from, to);
  return offsets.map((offset) => at.get(offset) ?? to);
}

/**
 * What is drawn for each character of `text` — itself, the letters of a
 * ligature nobody can draw (see {@link drawableText}), a composed letter in
 * place of a letter and the marks written apart after it, and nothing for those
 * marks.
 *
 * A letter of the Latin, Greek or Cyrillic alphabets followed by combining
 * marks is set as the letter that composes them (Unicode canonical
 * composition, NFC) where the face that would draw it has one: и + U+0306 is
 * drawn as й, а + U+0306 as Chuvash ӑ, о + U+0308 as Altai ӧ. Set as two
 * glyphs the mark stood at its own default place, beside the letter and above
 * it; Word draws the two exactly as it draws the composed letter. What has no
 * composed form — the stressed а, а and U+0301 — is left to the face's anchors (see
 * `shapeMarks`).
 *
 * @param faces The face each character of the run is drawn with ({@link runFaces}).
 * @param text  The run's text.
 * @returns One string per code point of `text`, empty where a mark went into its letter.
 */
function drawnPieces(faces: (cp: number) => KeyedFace, text: string): Array<string> {
  const cps = [...text].map((ch) => ch.codePointAt(0)!);
  const out = cps.map((cp) => String.fromCodePoint(cp));
  for (let i = 0; i < cps.length; i++) {
    let end = i + 1;
    while (end < cps.length && isCombiningMark(cps[end]!)) end++;
    if (end > i + 1 && composesInPlace(cps[i]!)) {
      const cluster = String.fromCodePoint(...cps.slice(i, end));
      const composed = cluster.normalize('NFC');
      const drawable = [...composed].every(
        (ch) => faces(ch.codePointAt(0)!).parsed.glyphForCodepoint(ch.codePointAt(0)!) !== 0,
      );
      if (composed !== cluster && drawable) {
        out[i] = composed;
        for (let k = i + 1; k < end; k++) out[k] = '';
      }
      i = end - 1;
      continue;
    }
    const letters = substituteLetters(cps[i]!);
    if (letters !== undefined && faces(cps[i]!).parsed.glyphForCodepoint(cps[i]!) === 0) {
      out[i] = letters;
    }
  }
  return out;
}

/**
 * Whether a letter's marks are composed into it by the layout: the Latin,
 * Greek and Cyrillic alphabets. The scripts of India compose and reorder in
 * their own shaper, and a CJK compatibility ideograph is not a letter to
 * recompose at all.
 */
function composesInPlace(cp: number): boolean {
  return cp < 0x0530 || (cp >= 0x1e00 && cp <= 0x1fff);
}

/**
 * §9.2.2 — the face a request had to settle for, and what is left to draw.
 *
 * A registry may hold one face and be asked for four: `FontBytesByVariant`
 * requires only `regular`, so a caller who supplies a single file (or a script
 * fallback with no bold cut) had every heading drawn plain. What the file does
 * not carry, the page draws: a stroke around the glyphs for weight, a shear for
 * slant — the same two tricks a word processor calls faux bold and faux italic.
 *
 * @param variant    The face the registry actually gave.
 * @param bold       Whether bold was asked for.
 * @param italic     Whether italic was.
 * @param widthScale The squeeze a condensed NAME asks for, when it does.
 * @returns `{ synthetic }` when something is missing, `{}` when nothing is.
 */
function syntheticFace(
  variant: FontVariant,
  bold: boolean,
  italic: boolean,
  widthScale?: number,
): { synthetic?: SyntheticFace } {
  const missingBold = bold && variant !== 'bold' && variant !== 'boldItalic';
  const missingItalic = italic && variant !== 'italic' && variant !== 'boldItalic';
  if (!missingBold && !missingItalic && widthScale === undefined) return {};
  return {
    synthetic: {
      ...(missingBold ? { bold: true as const } : {}),
      ...(missingItalic ? { italic: true as const } : {}),
      ...(widthScale !== undefined ? { widthScale } : {}),
    },
  };
}

/**
 * `text` cut into the stretches ONE face draws — the whole string as a single
 * piece when the run's own face covers it, which is nearly always.
 *
 * @param plan The run being tokenized.
 * @param text The stretch of it to cut.
 */
function splitByFace(plan: RunPlan, text: string): Array<{ text: string; face: RunFace }> {
  const sequences = plan.faceForSequence;
  const units = sequences ? emojiUnits(text) : undefined;
  const faceOfUnit = (unit: string): RunFace =>
    sequences?.get(unit) ?? faceOf(plan, unit.codePointAt(0) ?? 0);
  const first =
    units?.[0] !== undefined ? faceOfUnit(units[0]) : faceOf(plan, text.codePointAt(0) ?? 0);
  // A tab is a token with no text, and it still has to reach the line: cut
  // into nothing, the tab after a list marker set in two faces was lost.
  if (text === '' || ((!plan.faceFor || plan.faceFor.size === 0) && !sequences)) {
    return [{ text, face: first }];
  }
  const out: Array<{ text: string; face: RunFace }> = [];
  let buf = '';
  let face = first;
  // An emoji sequence is one piece, in the face that draws it whole; one no
  // face draws whole goes character by character.
  const pieces = (units ?? Array.from(text)).flatMap((unit) =>
    [...unit].length > 1 && !sequences?.has(unit) ? Array.from(unit) : [unit],
  );
  for (const ch of pieces) {
    const next = faceOfUnit(ch);
    // One face may be drawn at two widths: a halfwidth jamo beside a syllable.
    const scale = (next.synthetic?.widthScale ?? 1) !== (face.synthetic?.widthScale ?? 1);
    const ruled = next.wordFace !== face.wordFace;
    if (buf !== '' && (next.font !== face.font || scale || ruled)) {
      out.push({ text: buf, face });
      buf = '';
    }
    face = next;
    buf += ch;
  }
  if (buf !== '') out.push({ text: buf, face });
  return out;
}

/**
 * The face a character of a run is drawn with — its own, unless the run carries
 * a fallback for that code point (see {@link facesForRun}).
 */
function faceOf(plan: RunPlan, cp: number): RunFace {
  return (
    plan.faceFor?.get(cp) ?? {
      font: plan.font,
      ...(plan.synthetic ? { synthetic: plan.synthetic } : {}),
    }
  );
}

/** One face a stretch of a run is drawn with. */
interface RunFace {
  readonly font: FontResource;
  readonly synthetic?: SyntheticFace;
  /** The face Word's own rule draws it in (see {@link TextToken.wordFace}). */
  readonly wordFace?: string;
}

// Characters a word of the scripts of India is written with that a Latin face
// may also carry: the join controls, the dotted circle and the no-break space
// a vowel sign is shown on, and the dandas. In such a word they belong to the
// face that draws its letters — drawn by the Latin one, they cut the syllable
// in two and neither half shapes.
const INDIC_JOINS = new Set([0x200c, 0x200d, 0x25cc, 0x00a0, 0x0964, 0x0965]);

/** A face by its key among the font resources, as {@link runFontKeyAndParsed} gives it. */
interface KeyedFace {
  readonly fontKey: string;
  readonly parsed: ParsedTtf;
  readonly synthetic?: SyntheticFace;
  /** The face Word's own rule draws it in (see {@link TextToken.wordFace}). */
  readonly wordFace?: string;
}

/**
 * Whether a family has a face of its OWN on hand — embedded, or a substitute
 * fetched for it — rather than the first registry, which is where
 * {@link runFontKeyAndParsed} sends a family nothing was fetched for.
 *
 * @param options The render options (the loaded faces).
 * @param family  The family's name.
 */
function hasOwnFace(options: StyledRenderOptions, family: string): boolean {
  if (options.embeddedFonts?.has(family.trim().toLowerCase()) === true) return true;
  return options.registriesByFamily?.has(resolveFamilyStyle(family).key) === true;
}

/**
 * §17.3.2.26 — the faces a run's other slots name, where one is on hand and is
 * not the face its ascii slot names.
 *
 * @param options  The render options (the loaded faces).
 * @param resolved The run's resolved properties.
 * @param primary  The run's own face, its ascii slot's.
 * @returns The face per slot, or `undefined` when every slot draws in `primary`.
 */
function slotFaces(
  options: StyledRenderOptions,
  resolved: ResolvedRunProperties,
  primary: KeyedFace,
): Map<FontSlot, KeyedFace> | undefined {
  let out: Map<FontSlot, KeyedFace> | undefined;
  for (const slot of ['hAnsi', 'eastAsia', 'cs'] as const) {
    const family = resolved.fontFamily[slot];
    if (family === undefined || !hasOwnFace(options, family)) continue;
    const face = runFontKeyAndParsed(options, family, resolved.bold, resolved.italic);
    if (face.fontKey !== primary.fontKey) (out ??= new Map()).set(slot, face);
  }
  return out;
}

/**
 * {@link fallbackFaceKey}, with what the face lacks of the run's weight and
 * slant: a script face is fetched in the regular weight only, and a bold run in
 * it is stroked, which is what F3's synthesis is for.
 */
function fallbackFace(
  options: StyledRenderOptions,
  cp: number,
  resolved: ResolvedRunProperties,
  own?: string,
): KeyedFace | undefined {
  const found = fallbackFaceKey(
    options,
    cp,
    resolved.bold,
    resolved.italic,
    own,
    resolved.eastAsianLang,
    resolved.fontFamily.eastAsia,
  );
  if (!found) return undefined;
  const { widthScale, ...face } = found;
  const variant = face.fontKey.split(':')[1];
  const got: FontVariant =
    variant === 'bold' || variant === 'boldItalic' || variant === 'italic' ? variant : 'regular';
  const word = options.layoutProfile === 'word' && options.typesetBy === 'word';
  const named = wordSlotOf(resolved, cp, isComplexScript(resolved)).name;
  // Under 'word', Hangul is as wide as in the face Word draws it in: Noto Sans
  // KR sets a syllable at 0.92 em, Malgun Gothic at one (`wordHangulWidth`).
  const latin = resolved.fontFamily.ascii;
  const hangul =
    word && face.fontKey.startsWith('kr:') ? wordHangulWidth(named, cp, latin) : undefined;
  const drawn = hangul === undefined ? 0 : emOf(face.parsed, cp);
  const scale = drawn > 0 ? hangul! / drawn : widthScale;
  const out = { ...face, ...syntheticFace(got, resolved.bold, resolved.italic, scale) };
  // Under 'word', what Word draws in a face it makes the bold of is widened as
  // Word widens it: a bold Arial run's Han, which Word draws in MS Mincho.
  // A mathematical character Word draws in Cambria Math, which has no bold.
  const em =
    word && resolved.bold
      ? drawnInMathFace(face.fontKey)
        ? wordOwnBoldWidening(WORD_MATH_FACE)
        : wordBoldWidening(named, cp, latin)
      : 0;
  return em > 0 ? wordBoldOf(out, em) : out;
}

/**
 * A face drawing `cp` at `em` wide: its squeeze, times what takes the
 * character's advance there. A face that draws it at no width is left as it is.
 *
 * @param face The face.
 * @param cp   The code point.
 * @param em   The width, in ems.
 * @returns The face, squeezed.
 */
function atWidth(face: KeyedFace, cp: number, em: number): KeyedFace {
  const scale = face.synthetic?.widthScale ?? 1;
  const drawn = emOf(face.parsed, cp) * scale;
  if (drawn <= 0 || Math.abs(drawn - em) < 1e-9) return face;
  return { ...face, synthetic: { ...face.synthetic, widthScale: (scale * em) / drawn } };
}

/**
 * A character's advance in a face, in ems.
 *
 * @param parsed The face.
 * @param cp     The code point.
 * @returns The advance, 0 where the face has no glyph for it.
 */
function emOf(parsed: ParsedTtf, cp: number): number {
  const glyph = parsed.glyphForCodepoint(cp);
  return glyph === 0 ? 0 : (parsed.advanceWidths[glyph] ?? 0) / parsed.unitsPerEm;
}

/**
 * §17.3.2.26 — the face each character of a run is drawn with: the one its
 * slot names ({@link fontSlotOf}), else the run's own, else whichever face on
 * hand has the glyph ({@link fallbackFaceKey}).
 *
 * A run names a face per slot, and Word sets each character in its slot's:
 * "split" in a run's ascii Verdana and "Кириллица" beside it in its hAnsi
 * Courier New. We drew both in Verdana's substitute, and the hAnsi face was
 * read for nothing but the line's height. A slot whose family has no face on
 * hand leaves its characters to the run's own, as before.
 *
 * Called from every walk that needs it — the glyph-subset collection, the
 * tokenizer, a table cell's measure — so the face a character is measured,
 * subset and drawn with is one decision made once.
 *
 * @param options  The render options (the loaded faces).
 * @param resolved The run's resolved properties (its faces, weight, slant, direction).
 * @param primary  The run's own face, the one its ascii slot names.
 * @param text     The run's text, for the scripts of India (see {@link INDIC_JOINS}).
 * @param marker   Whether the run is a list marker, whose complex-script letters
 *                 Word sets in `cs` (see {@link fontSlotOf}).
 * @param symbols  Whether the run's text was read out of a symbol face's
 *                 encoding (see {@link Run.symbolsRead}).
 * @returns The face a code point of the run is drawn with.
 */
function runFaces(
  options: StyledRenderOptions,
  resolved: ResolvedRunProperties,
  primary: KeyedFace,
  text: string,
  marker = false,
  symbols = false,
): RunFaces {
  const slots = slotFaces(options, resolved, primary);
  const complex = isComplexScript(resolved);
  const missing = new Map<string, KeyedFace | null>();
  const typesetByWord = options.layoutProfile === 'word' && options.typesetBy === 'word';
  const latinFaces = new Map<string, KeyedFace | null>();
  // The face Word draws what the run's `w:hint` moves to its eastAsia slot in:
  // MS Mincho where the slot names a Latin face (see `wordHintFace`).
  const hinted =
    wordSlotHint(resolved, marker) === undefined ? undefined : hintFace(options, resolved);
  // The face the slot of a character names, or the run's own.
  const ownOf = (cp: number): KeyedFace => {
    const { slot, moved } = wordSlotOf(resolved, cp, complex, marker, options.layoutProfile);
    return (moved ? hinted : undefined) ?? slots?.get(slot) ?? primary;
  };
  const chosen = (cp: number): KeyedFace => {
    const { name: named } = wordSlotOf(resolved, cp, complex, marker, options.layoutProfile);
    const own = ownOf(cp);
    // A face's missing glyph, where Word draws one (§17.8.3): a symbol face's
    // at a byte it has no glyph at, as wide as Word's under 'word' and as the
    // stand-in's under 'ream', and, under 'word', a text face's for a symbol
    // font's code it has no glyph for, or for U+FFFD where Word's face has
    // none (the face in hand answers for a face Word does not have), as wide
    // as Word's where it is known.
    if (!marker && named !== undefined && wordSymbolBox(cp, named)) {
      const symbolEm = wordMissingGlyphEm(named);
      const word = options.layoutProfile === 'word';
      const lacks = own.parsed.glyphForCodepoint(cp) === 0 || (cp === 0xfffd && wordHasFont(named));
      if (symbolEm !== undefined || (word && lacks)) {
        const em = symbolEm ?? wordTextMissingGlyphEm(named, resolved.bold);
        const key = em === undefined ? own.fontKey : named;
        let face = missing.get(key);
        if (face === undefined) {
          face =
            (em !== undefined && word
              ? symbolBoxFace(options, named, resolved.bold, resolved.italic, em)
              : missingGlyphFace(options, own)) ?? null;
          missing.set(key, face);
        }
        if (face) return face;
      }
    }
    // What a face Word has without Latin letters lacks, Word draws in
    // Cambria, Calibri or Calibri Light (see `wordLatinFrom`): Geeza Pro's
    // `x`, which Ream's stand-in for it has. It stands on that face's line.
    const latin = typesetByWord ? wordLatinFrom(named, cp) : undefined;
    if (latin !== undefined) {
      let face = latinFaces.get(latin);
      if (face === undefined) {
        face = hasOwnFace(options, latin)
          ? {
              ...runFontKeyAndParsed(options, latin, resolved.bold, resolved.italic),
              wordFace: latin,
            }
          : null;
        latinFaces.set(latin, face);
      }
      if (face && face.parsed.glyphForCodepoint(cp) !== 0) return face;
    }
    if (own.parsed.glyphForCodepoint(cp) !== 0) return own;
    if (isBoxFace.has(own.parsed)) {
      // A face of boxes draws what the symbol encoding holds, a box each: Word
      // looks for none of it elsewhere. What it cannot hold is looked for as
      // in a font without it, first in the face the boxes are made of; and a
      // list marker is drawn in that face, its box only where it has none.
      const face = unboxed(own);
      const has = face.parsed.glyphForCodepoint(cp) !== 0;
      if (marker) return has ? face : own;
      if (inWindowsCodePage(cp)) return own;
      if (has) return face;
    }
    if (own !== primary && primary.parsed.glyphForCodepoint(cp) !== 0) return primary;
    // The family the face is a substitute of — `caladea` of `caladea:bold` —
    // for the companion it borrows what it lacks from.
    return fallbackFace(options, cp, resolved, own.fontKey.split(':')[0]) ?? own;
  };
  // Under 'word', a blank is as wide as Word sets it in the face the run
  // names, whichever face draws it: MS Gothic's thin space half an em, where
  // the face Ream draws it in has a fifth (see `wordBlankWidth`).
  const word = options.layoutProfile === 'word' && options.typesetBy === 'word';
  // Whether Word's face of a character's slot lacks it: by its holdings where
  // they are listed (Arimo has the ━ Arial lacks), else as the face Ream holds
  // for it does.
  const wordLacks = (cp: number): boolean =>
    wordFaceLacksSymbol(wordSlotOf(resolved, cp, complex, marker).name, cp) ??
    chosen(cp).fontKey !== ownOf(cp).fontKey;
  // The emoji Word draws in Apple Color Emoji: by the stretch they stand in
  // and the character after it (see `wordEmojiStretches`).
  const emoji = word
    ? wordEmojiStretches(
        text,
        (cp) => wordSlotOf(resolved, cp, complex, marker).name,
        resolved.bold,
        resolved.italic,
        wordLacks,
      )
    : undefined;
  // The face drawing the run's Han, which draws a → or a ① an em wide.
  let han: KeyedFace | undefined;
  const drawn = !word
    ? chosen
    : (cp: number): KeyedFace => {
        const face = chosen(cp);
        const named = wordSlotOf(resolved, cp, complex, marker).name;
        // An emoji arrow Word draws in Apple Color Emoji: an em wide, and its
        // own bold of it a fiftieth wider. The glyph on hand is set at that
        // width, and stands on that face's line.
        // Not in a run read out of a symbol face, but for an arrow.
        if (emoji?.has(cp) === true && (!symbols || isWordEmojiArrow(cp))) {
          const bold = resolved.bold ? wordOwnBoldWidening(WORD_EMOJI_FACE) : 0;
          return { ...atWidth(face, cp, 1 + bold), wordFace: WORD_EMOJI_FACE };
        }
        // …and so is a pictograph past U+1F000 the run's face lacks, whichever
        // face Ream draws it in: 😀 in Noto Emoji, 🀄 in Noto Sans Symbols 2,
        // 12.0 pt at 12 pt where they are 15.24 and 10.9 (see
        // `isWordSupplementaryEmoji`).
        if (!symbols && isWordSupplementaryEmoji(cp) && face.fontKey !== ownOf(cp).fontKey) {
          const bold = resolved.bold ? wordOwnBoldWidening(WORD_EMOJI_FACE) : 0;
          return { ...atWidth(face, cp, 1 + bold), wordFace: WORD_EMOJI_FACE };
        }
        // An isolate's character, as wide as the face its slot names draws
        // it (see `wordDrawsIsolate`): Times New Roman's and Tahoma's own
        // glyph an em wide, another face of Word's its missing glyph, at the
        // width Word draws that at, and a face Word does not have the face in
        // hand's own glyph, else its missing glyph. Ream draws it in whichever
        // face has a glyph for it, blank (Tinos has none, Arimo a bar 0.8 em
        // wide, which Arial lacks).
        if (isIsolateMark(cp)) {
          if (wordDrawsIsolate(named)) return atWidth(face, cp, 1);
          const own = ownOf(cp);
          const known = named !== undefined && wordHasFont(named);
          if (!known && own.parsed.glyphForCodepoint(cp) !== 0) return face;
          const notdef = (own.parsed.advanceWidths[0] ?? 0) / own.parsed.unitsPerEm;
          const em = (known ? wordTextMissingGlyphEm(named, resolved.bold) : undefined) ?? notdef;
          if (em > 0) return atWidth(face, cp, em);
        }
        // A Zapf Dingbats picture, which Word reads by byte and has no face
        // of, Word sets as Cambria's text, on the line of the face it draws it
        // in: ✁ on Segoe UI Symbol's, ● on Times New Roman's, ❶ on Cambria's,
        // whichever face Ream draws it in (see `wordZapfDingbatsFace`; our
        // probe zapf2, 17.12).
        if (symbols && named !== undefined && wordPicturesWithoutFace(named)) {
          return { ...face, wordFace: wordZapfDingbatsFace(cp) };
        }
        // A character read out of a symbol face is that face's glyph to Word,
        // drawn in it and standing on its line, whichever face Ream draws it
        // in: Webdings' `x`, ⦸, which Noto Sans Math draws, on Webdings' line,
        // not Cambria Math's (our probe symline2, 16.12).
        if (symbols && named !== undefined && face.fontKey !== ownOf(cp).fontKey) {
          return { ...face, wordFace: named };
        }
        // A face Word has without Latin letters sets its own script on one
        // line, whichever face draws it, Ream's stand-in or a fallback: Al
        // Bayan's ء at 2031 over 1041, not on Noto Sans Arabic's taller line
        // (see `wordNoLatinScript`; our probe nolines1, 16.12).
        if (named !== undefined && face.wordFace === undefined && wordNoLatinScript(named, cp)) {
          return { ...face, wordFace: named };
        }
        // A symbol the run's face lacks Word draws in one face, whatever the
        // face, and stands on that face's line, whichever face Ream draws it
        // in: a ☐ in an Arial run on Segoe UI Symbol's, 15.96 pt at 12 pt (in
        // Word's PDF 15.84 and 16.08 on its grid), not on Arial's 13.80 (see
        // `wordSymbolFallback`; our probes symfall1 and formbox1).
        // Lacks by Word's own face where its holdings are listed (Arimo has
        // the ━ Arial lacks, Noto Sans JP lacks the ☒ MS Gothic has), else by
        // the face Ream holds for it, but for an East Asian face, whose
        // stand-in holds another set. Not in a symbol face, whose text is its
        // own encoding's (a Wingdings bullet's ❖), nor in a run read out of
        // one, or a form checkbox's box, which stand on the run's line.
        if (
          face.wordFace === undefined &&
          !symbols &&
          (named === undefined || !isSymbolFace(named))
        ) {
          const eastAsian =
            named !== undefined && WORD_EAST_ASIAN_LINES.has(named.trim().toLowerCase());
          const lacks =
            wordFaceLacksSymbol(named, cp) ?? (!eastAsian && face.fontKey !== ownOf(cp).fontKey);
          const fallback = lacks ? wordSymbolFallback(cp, named) : undefined;
          if (fallback !== undefined) {
            // An East Asian face Word falls back to sets the character in its
            // own cells: ※ and Ⅻ an em wide in MS Gothic after Arial, ‵ half
            // an em (our probe symfall2, 17.12), drawn as the run's own face
            // of cells draws them (below).
            const fallbackPage = wordCellPage(fallback);
            const fallbackCell = wordCellEm(fallback, cp);
            if (fallbackPage === undefined || fallbackCell === undefined) {
              return { ...face, wordFace: fallback };
            }
            han ??= chosen(0x65e5);
            const inCell =
              fallbackCell === 1 && han.parsed.glyphForCodepoint(cp) !== 0 ? han : face;
            const widened = resolved.bold ? wordBoldWidening(fallback, cp) : 0;
            return wordCellsOf({ ...inCell, wordFace: fallback }, fallbackPage, widened);
          }
        }
        // An emoji arrow the named face draws itself at one width for all
        // eight: Menlo's at its cell, 0.6 em, where Ream's stand-in is the
        // math face's 0.75.
        const arrow = wordOwnArrowEm(named, cp, resolved.bold, resolved.italic);
        if (arrow !== undefined) {
          const widened = resolved.bold ? wordBoldWidening(named, cp) : 0;
          return atWidth(face, cp, arrow + widened);
        }
        const em = wordBlankWidth(named, cp, resolved.bold);
        if (em !== undefined) {
          const widened = resolved.bold ? wordBoldWidening(named, cp) : 0;
          return atWidth(face, cp, em + widened);
        }
        // A character MS Gothic or SimSun sets a whole em wide, where Ream's
        // stand-in has it at half (see `wordCellEm`): drawn in the face of the
        // run's Han where that has it, whose symbols are an em already, in a
        // cell of an em. Or one MS Gothic sets at half an em, which Ream
        // draws in a symbol face.
        const page = wordCellPage(named);
        const cell = wordCellEm(named, cp);
        if (page === undefined || cell === undefined) return face;
        han ??= chosen(0x65e5);
        const inCell = cell === 1 && han.parsed.glyphForCodepoint(cp) !== 0 ? han : face;
        if (inCell.parsed.glyphForCodepoint(cp) === 0) return inCell;
        return wordCellsOf(inCell, page, resolved.bold ? wordBoldWidening(named, cp) : 0);
      };
  // The Hebrew of a face Word has, which its metric twin draws wider, and the
  // Arabic of one, which the twin lacks and Noto Sans Arabic draws: at the
  // face's widths, in every profile (see `scriptWidthScale` and
  // `scriptFaceWidthScale`). Noto's one cut stands for every cut of the run.
  const drawing = (cp: number): KeyedFace => {
    const face = drawn(cp);
    const parts = face.fontKey.split(':');
    if (parts.length !== 2 || face.wordFace !== undefined) return face;
    const named = wordSlotOf(resolved, cp, complex, marker).name;
    if (named === undefined) return face;
    const scale =
      parts[0] === 'arabic'
        ? scriptFaceWidthScale(named, cp, variantOf(resolved.bold, resolved.italic))
        : resolveFamilyStyle(named).key === parts[0]
          ? scriptWidthScale(named, cp, parts[1] as FontVariant)
          : undefined;
    if (scale === undefined) return face;
    return {
      ...face,
      synthetic: { ...face.synthetic, widthScale: (face.synthetic?.widthScale ?? 1) * scale },
    };
  };
  const marks = markFaces(drawing, text);
  const withMarks = marks ? (cp: number): KeyedFace => marks.get(cp) ?? drawing(cp) : drawing;
  // A join control between Arabic letters belongs to the face that draws
  // them: drawn by the Latin one, which carries it too, it cut the word in
  // two, and a beh before a ZWJ stood isolated where it is initial.
  const arabic = arabicFace(drawing, text);
  const withJoins = arabic
    ? (cp: number): KeyedFace =>
        (cp === 0x200c || cp === 0x200d) && arabic.parsed.glyphForCodepoint(cp) !== 0
          ? arabic
          : withMarks(cp)
    : withMarks;
  const indic = indicFace(drawing, text);
  const each = !indic
    ? withJoins
    : (cp: number): KeyedFace =>
        INDIC_JOINS.has(cp) && indic.parsed.glyphForCodepoint(cp) !== 0 ? indic : withJoins(cp);
  return withSequences(options, resolved, each, text, word);
}

/**
 * The face each character of a run is drawn with ({@link runFaces}), and the
 * face each emoji sequence of it is drawn with whole.
 */
type RunFaces = ((cp: number) => KeyedFace) & {
  /**
   * The face an emoji sequence of the run is drawn in, the whole of it, or
   * `undefined` where no face on hand draws all its parts (see
   * {@link withSequences}).
   */
  readonly sequence?: (sequence: string) => KeyedFace | undefined;
};

/**
 * The faces of a run, with one face for each emoji sequence in it (see
 * `emojiSequences`): a flag, a skin tone on its emoji, a keycap, a family, an
 * emoji asked for by U+FE0F is ONE picture, which Word for Mac draws as one
 * glyph of Apple Color Emoji an em wide (our probe emoseq1, 21.12). Drawn
 * character by character, 👍🏽 was Noto Sans Symbols' thumb and Noto Emoji's
 * swatch of brown beside it, and 🇰🇿 two letters in boxes.
 *
 * Noto Emoji draws it where it draws the whole sequence as one glyph (its
 * `ccmp` makes 🇰🇿, 👍🏽 and 👨‍👩‍👧‍👦 one, and ❤️ is its ❤). Otherwise
 * its parts are drawn in one face: the one its first character is drawn in
 * where that has them all (👍‍👍, two thumbs, as Word draws it), else Noto
 * Emoji where that has them all. A symbol and U+FE0E, which asks for the
 * symbol as text, is drawn in the face the symbol alone is. Under `'word'`
 * Noto Emoji's picture is an em wide, on Apple Color Emoji's line, as every
 * emoji Word draws there.
 *
 * @param options  The render options (the loaded faces).
 * @param resolved The run's resolved properties.
 * @param each     The face each character of the run is drawn with.
 * @param text     The run's text.
 * @param word     Whether Word's rules set the run.
 */
function withSequences(
  options: StyledRenderOptions,
  resolved: ResolvedRunProperties,
  each: (cp: number) => KeyedFace,
  text: string,
  word: boolean,
): RunFaces {
  if (!hasEmojiSequence(text)) return each;
  const reg = options.registriesByFamily?.get('emoji');
  const emoji = ((): KeyedFace | undefined => {
    if (!reg) return undefined;
    const { variant, parsed } = reg.resolveByStyle(resolved.bold, resolved.italic);
    return {
      fontKey: `emoji:${variant}`,
      parsed,
      ...syntheticFace(variant, resolved.bold, resolved.italic),
    };
  })();
  // An em wide under 'word', and Word's own bold of Apple Color Emoji a
  // fiftieth wider, as a single emoji (see `runFaces`).
  const em = 1 + (resolved.bold ? wordOwnBoldWidening(WORD_EMOJI_FACE) : 0);
  const atEm = (face: KeyedFace, advance: number): KeyedFace => {
    if (!word || advance <= 0) return face;
    const scale = face.synthetic?.widthScale ?? 1;
    const drawn = (advance / face.parsed.unitsPerEm) * scale;
    return {
      ...face,
      synthetic: { ...face.synthetic, widthScale: (scale * em) / drawn },
      wordFace: WORD_EMOJI_FACE,
    };
  };
  const decide = (sequence: string): KeyedFace | undefined => {
    const first = each(sequence.codePointAt(0)!);
    if (isTextPresentation(sequence)) return first;
    if (emoji && drawsAsOne(emoji.parsed, sequence)) {
      const run = shapeEmoji(emoji.parsed, sequence, false);
      return atEm(emoji, run?.advances[0] ?? 0);
    }
    const parts = drawnParts(sequence);
    if (parts.every((cp) => first.parsed.glyphForCodepoint(cp) !== 0)) return first;
    if (emoji && parts.every((cp) => emoji.parsed.glyphForCodepoint(cp) !== 0)) {
      const gid = emoji.parsed.glyphForCodepoint(parts[0]!);
      return atEm(emoji, emoji.parsed.advanceWidths[gid] ?? 0);
    }
    return undefined;
  };
  const decided = new Map<string, KeyedFace | undefined>();
  const sequence = (seq: string): KeyedFace | undefined => {
    if (!decided.has(seq)) decided.set(seq, decide(seq));
    return decided.get(seq);
  };
  return Object.assign((cp: number) => each(cp), { sequence });
}

/**
 * The cut a run of this weight and slant is drawn in.
 *
 * @param bold   Whether the run is bold.
 * @param italic Whether it is italic.
 */
function variantOf(bold: boolean, italic: boolean): FontVariant {
  if (bold) return italic ? 'boldItalic' : 'bold';
  return italic ? 'italic' : 'regular';
}

/**
 * The face that draws the first Arabic letter of `text` that joins, if any.
 *
 * @param drawing The face each character is drawn in, letter by letter.
 * @param text    The run's text.
 */
function arabicFace(drawing: (cp: number) => KeyedFace, text: string): KeyedFace | undefined {
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (cp < 0x0620 || cp > 0x06ff) continue;
    const type = arabicJoiningType(cp);
    if (type === 'D' || type === 'R') return drawing(cp);
  }
  return undefined;
}

/**
 * The face each combining mark of `text` is drawn in, where it is not its
 * own: the face of the letter it sits on, when that face has it. A mark is
 * placed on its letter by the anchors of ONE face (see `shapeMarks`), and a
 * Cambria run sets its Cyrillic in the face Caladea borrows it from while
 * Caladea has an acute of its own — so the acute of a stressed а was drawn by Caladea
 * beside a letter drawn by Noto Serif, and missed it. One face per mark per
 * run: the letter it first sits on decides.
 *
 * @param drawing The face each character is drawn in, letter by letter.
 * @param text    The run's text.
 * @returns The marks to draw in another face, or `undefined` when none.
 */
function markFaces(
  drawing: (cp: number) => KeyedFace,
  text: string,
): Map<number, KeyedFace> | undefined {
  if (!hasCombiningMark(text)) return undefined;
  let out: Map<number, KeyedFace> | undefined;
  let base: KeyedFace | undefined;
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (!isCombiningMark(cp)) {
      base = drawing(cp);
      continue;
    }
    if (!base || out?.has(cp) === true) continue;
    const own = drawing(cp);
    if (own.fontKey !== base.fontKey && base.parsed.glyphForCodepoint(cp) !== 0) {
      (out ??= new Map()).set(cp, base);
    }
  }
  return out;
}

/** The face that draws the first letter of the scripts of India in `text`. */
function indicFace(drawing: (cp: number) => KeyedFace, text: string): KeyedFace | undefined {
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (cp < 0x0900 || cp > 0x0d7f || cp === 0x0964 || cp === 0x0965) continue;
    return drawing(cp);
  }
  return undefined;
}

/**
 * `text` cut into the stretches ONE face draws, by the same decision the
 * tokenizer makes — the whole string as a single span when one face draws all
 * of it, which is nearly always.
 *
 * @param faces The face each character of the run is drawn with ({@link runFaces}).
 * @param text  The run's text.
 */
function faceSpans(faces: RunFaces, text: string): Array<KeyedFace & { readonly text: string }> {
  const out: Array<KeyedFace & { readonly text: string }> = [];
  let cur: KeyedFace | undefined;
  let buf = '';
  for (const { text: ch, face } of facedUnits(faces, text)) {
    if (cur && face.fontKey !== cur.fontKey) {
      out.push({ ...cur, text: buf });
      buf = '';
    }
    cur = face;
    buf += ch;
  }
  if (cur) out.push({ ...cur, text: buf });
  return out;
}

/**
 * `text` cut into its characters, but each emoji sequence a face draws whole
 * kept whole (see {@link withSequences}), and the face of each piece.
 *
 * @param faces The faces of the run.
 * @param text  The text.
 */
function facedUnits(
  faces: RunFaces,
  text: string,
): Array<{ readonly text: string; readonly face: KeyedFace }> {
  const out: Array<{ text: string; face: KeyedFace }> = [];
  for (const unit of faces.sequence ? emojiUnits(text) : text) {
    const face = [...unit].length > 1 ? faces.sequence?.(unit) : undefined;
    if (face) {
      out.push({ text: unit, face });
      continue;
    }
    for (const ch of unit) out.push({ text: ch, face: faces(ch.codePointAt(0)!) });
  }
  return out;
}

/**
 * The face for every character of `text` the run's own does not draw.
 *
 * @param fontResources The faces the document embeds, by key.
 * @param primary       The run's own face.
 * @param faces         The face each character is drawn with ({@link runFaces}).
 * @param text          The run's text.
 * @returns A map from code point to face, or `undefined` when the run's own
 *          face draws all of it.
 */
function facesForRun(
  fontResources: ReadonlyMap<string, FontResource>,
  primary: KeyedFace,
  faces: (cp: number) => KeyedFace,
  text: string,
): ReadonlyMap<number, RunFace> | undefined {
  let out: Map<number, RunFace> | undefined;
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (out?.has(cp) === true) continue;
    const face = faces(cp);
    // The run's own face, but at a width of its own (see `atWidth`), is a face
    // of its own here.
    const scale = (face.synthetic?.widthScale ?? 1) === (primary.synthetic?.widthScale ?? 1);
    if (face.fontKey === primary.fontKey && scale && face.wordFace === undefined) continue;
    const font = fontResources.get(face.fontKey);
    if (!font) continue;
    (out ??= new Map<number, RunFace>()).set(cp, {
      font,
      ...(face.synthetic ? { synthetic: face.synthetic } : {}),
      ...(face.wordFace !== undefined ? { wordFace: face.wordFace } : {}),
    });
  }
  return out;
}

/**
 * The face each emoji sequence of `text` is drawn in whole (see
 * {@link withSequences}).
 *
 * @param fontResources The faces the document embeds, by key.
 * @param faces         The faces of the run ({@link runFaces}).
 * @param text          The run's text.
 * @returns A map from sequence to face, or `undefined` when the text holds no
 *          sequence a face draws whole.
 */
function sequenceFacesForRun(
  fontResources: ReadonlyMap<string, FontResource>,
  faces: RunFaces,
  text: string,
): ReadonlyMap<string, RunFace> | undefined {
  if (!faces.sequence) return undefined;
  let out: Map<string, RunFace> | undefined;
  for (const unit of emojiUnits(text)) {
    if ([...unit].length < 2 || out?.has(unit) === true) continue;
    const face = faces.sequence(unit);
    const font = face ? fontResources.get(face.fontKey) : undefined;
    if (!face || !font) continue;
    (out ??= new Map<string, RunFace>()).set(unit, {
      font,
      ...(face.synthetic ? { synthetic: face.synthetic } : {}),
      ...(face.wordFace !== undefined ? { wordFace: face.wordFace } : {}),
    });
  }
  return out;
}

// Tolerant lookup for placeholder fonts (inline-image / math outer run) whose
// declared family may not have been embedded — falls back to any embedded font.
function lookupFont(resources: ReadonlyMap<string, FontResource>, fontKey: string): FontResource {
  return resources.get(fontKey) ?? resources.values().next().value!;
}

function collectFontResources(
  body: ReadonlyArray<BodyElement>,
  headersFooters: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
  options: StyledRenderOptions,
  imageResources: ReadonlyMap<string, ImageResource>,
): Map<string, FontResource> {
  const used = new Map<
    string,
    {
      parsed: ParsedTtf;
      gids: Set<number>;
      glyphText?: Map<number, string>;
      /** Per shared glyph, how often each of its characters drew it. */
      drawnAs?: Map<number, Map<number, number>>;
    }
  >();
  // §17.6.12 — a PAGE field prints in the numerals its section names, so
  // every numeral a section may print goes into the subset with the digits:
  // front matter numbered i, ii, iii needs its i, v and x.
  const formats = new Set(
    [options.section, ...(options.sections ?? []).map((sec) => sec.properties)].flatMap((p) =>
      p?.pageNumberFormat !== undefined ? [p.pageNumberFormat] : [],
    ),
  );
  const numerals = [...formats]
    .map((fmt) => Array.from({ length: 200 }, (_, i) => formatCounter(fmt, i + 1)).join(''))
    .join('');
  // …and a note's reference and its own mark print its number in the
  // numerals its kind is set in: endnotes, i, ii, iii.
  // A section may start its notes past 1: the numerals reach past its start.
  const noteFormats = noteFormatsOf(options);
  const noteStart = Math.max(
    1,
    ...[options.section, ...(options.sections ?? []).map((sec) => sec.properties)].flatMap((p) => [
      p?.footnoteNumberStart ?? 1,
      p?.endnoteNumberStart ?? 1,
    ]),
  );
  const noteNumerals = [...new Set([noteFormats.footnote, noteFormats.endnote])]
    .map((fmt) =>
      Array.from({ length: 200 + noteStart }, (_, i) => formatCounter(fmt, i + 1)).join(''),
    )
    .join('');
  // Reserve the glyphs a face draws a text in, shaped as the page shapes it.
  const reserveShaped = (face: KeyedFace, text: string): { readonly gids: Set<number> } => {
    let sink = used.get(face.fontKey);
    if (!sink) {
      sink = { parsed: face.parsed, gids: new Set<number>() };
      used.set(face.fontKey, sink);
    }
    const shaped = shapeGlyphs(face.parsed, text);
    for (const g of shaped.gids) sink.gids.add(g);
    // A conjunct or a vowel sign's contextual form is reached by no
    // character, and the text layer has to be told what it stands for.
    for (const [g, t] of shaped.glyphText ?? []) {
      sink.glyphText ??= new Map();
      if (!sink.glyphText.has(g)) sink.glyphText.set(g, t);
    }
    // A glyph two characters share — the Latin and the Cyrillic schwa in
    // Arimo — is named in /ToUnicode after the one the page drew.
    if (!shaped.glyphText) countSharedGlyphs(sink, face.parsed, text);
    return sink;
  };
  const addRun = (
    run: {
      text: string;
      properties: { bold?: boolean; italic?: boolean; styleId?: string };
      listMarker?: boolean;
      symbolsRead?: true;
      softHyphens?: ReadonlyArray<number>;
    },
    para: Paragraph,
  ) => {
    const resolved = resolveRunProperties(run.properties, para.properties, options.styles);
    const primary = runFontKeyAndParsed(
      options,
      resolved.fontFamily.ascii,
      resolved.bold,
      resolved.italic,
    );
    const { fontKey, parsed } = primary;
    let bucket = used.get(fontKey);
    if (!bucket) {
      bucket = { parsed, gids: new Set<number>() };
      used.set(fontKey, bucket);
    }
    // Collect the SHAPED glyphs (ligatures applied), matching exactly what the
    // emit phase encodes — otherwise a ligature glyph (e.g. fi) would be
    // rendered but pruned from the subset / absent from the /CIDSet and
    // /ToUnicode (PDF/A §6.3.5 / §6.3.8).
    // A ligature nobody can draw is set as its letters (see
    // {@link drawableText}), so it is those letters the subset must reserve.
    const faces = runFaces(
      options,
      resolved,
      primary,
      run.text,
      run.listMarker === true,
      run.symbolsRead === true,
    );
    const text = drawableText(faces, run.text);
    // A character another slot names a face for, or this face cannot draw, is
    // drawn by ANOTHER one (see {@link runFaces}), and its glyphs have to be
    // reserved in THAT face's subset — the walk that measures and the walk that
    // embeds must agree, or the page draws a glyph the font object does not
    // carry. Each stretch is shaped by the face that draws it: an Arabic
    // letter's medial form is a different glyph from its isolated one, so
    // reserving the code point alone would embed the wrong ones.
    for (const span of faceSpans(faces, text)) {
      // A marker whose glyph the face drawing it lacks is drawn as another
      // character (see {@link markerText}), so the subset must reserve THAT one.
      const shown = run.listMarker === true ? markerText(span.text, span.parsed) : span.text;
      const sink = reserveShaped(span, shown);
      // A word too long for its line is cut (see `splitToCharacters`) and each
      // piece shaped alone, so a letter at a cut takes a form the whole word
      // never gave it: left out of the subset, it drew nothing. Every form of
      // each joining letter is reserved.
      for (const g of joiningLetterForms(span.parsed, shown)) sink.gids.add(g);
      // §17.3.3.29 — the hyphen a line that breaks at a soft hyphen ends in,
      // drawn in the face of the word it ends: in no text, and blank on the
      // page where the subset left it out.
      if ((run.softHyphens?.length ?? 0) > 0) {
        const hyphen = span.parsed.glyphForCodepoint(0x2d);
        if (hyphen !== 0) sink.gids.add(hyphen);
      }
    }
    // §17.3.1.38 — a tab's leader characters are drawn but written nowhere: the
    // layout makes them, from the stop, long after the subset is chosen from
    // the runs. Left out, the subset had no glyph for them and TOC_field_b
    // .docx drew its dot leader as a row of missing-glyph boxes.
    if (run.text.includes('\t')) {
      for (const stop of resolveParagraphProperties(para.properties, options.styles).tabs) {
        const ch = stop.leader === undefined ? undefined : TAB_LEADER_CHARS.get(stop.leader);
        if (ch !== undefined) bucket.gids.add(parsed.glyphForCodepoint(ch.codePointAt(0)!));
      }
    }
  };

  // Inline math glyphs go to the variant the layout engine will use (italic for
  // letters, etc.) so the correct subset is embedded.
  const addMath = (node: MathNode) => {
    for (const seg of mathGlyphSegments(node)) {
      const { bold, italic } = variantStyle(seg.variant);
      const { variant, parsed } = options.registry.resolveByStyle(bold, italic);
      let bucket = used.get(variant);
      if (!bucket) {
        bucket = { parsed, gids: new Set<number>() };
        used.set(variant, bucket);
      }
      for (const ch of seg.text) bucket.gids.add(parsed.glyphForCodepoint(ch.codePointAt(0)!));
    }
  };

  // MS-EMF / MS-WMF — the metafile's own words. Left out of the walk they were
  // drawn with glyph ids the subset never reserved, which is to say not drawn
  // at all: embedded-xlsx.docx's preview lost every label and mathtype.docx
  // its whole equation.
  // A chart's string, in the faces it is measured and drawn in (chartSpans).
  const reserveChartText = (font: ChartFont | undefined, text: string): void => {
    for (const span of chartSpans(options, font, text)) reserveShaped(span, span.text);
  };

  const addMetafile = (resource: string | undefined): void => {
    const pic = resource ? imageResources.get(resource)?.metafile : undefined;
    for (const prim of pic?.prims ?? []) {
      if (prim.kind !== 'text') continue;
      const reg = options.registry.resolveByStyle(prim.bold === true, prim.italic === true);
      let bucket = used.get(reg.variant);
      if (!bucket) {
        bucket = { parsed: reg.parsed, gids: new Set<number>() };
        used.set(reg.variant, bucket);
      }
      for (const ch of prim.text) bucket.gids.add(reg.parsed.glyphForCodepoint(ch.codePointAt(0)!));
    }
  };

  const visit = (elements: ReadonlyArray<BodyElement>) => {
    for (const el of elements) {
      if (el.kind === 'paragraph') {
        for (const run of el.paragraph.runs) addMetafile(run.inlineImage?.resource);
        // §17.3.2.5/33 — a run set in capitals is DRAWN in them, so those are
        // the glyphs the subset needs. Collected from the stored text instead,
        // capitalized.docx asked for "capitalized" and drew "CAPITALIZED" out
        // of a subset that had only the lower-case letters in it.
        for (const run of displayCapsRuns(el.paragraph, options)) {
          if (run.math) {
            addMath(run.math);
            continue;
          }
          // Skip runs that carry an inline image only (no text glyphs needed).
          if (run.inlineImage && !run.text) continue;
          // A PAGE/NUMPAGES field renders substituted digits per page — make
          // sure every digit is in the subset, not just the cached result.
          if (run.field !== undefined) {
            const lang = run.properties.lang ?? options.language;
            addRun(
              {
                text: `${run.text}0123456789${numerals}${pageFieldNumerals(run, lang)}`,
                properties: run.properties,
              },
              el.paragraph,
            );
            continue;
          }
          // Note references and the note's own-number placeholder render
          // substituted numbers — subset every digit for their fonts too.
          if (run.footnoteRef !== undefined || run.endnoteRef !== undefined || run.noteNumber) {
            addRun(
              { text: `${run.text}0123456789${noteNumerals} `, properties: run.properties },
              el.paragraph,
            );
            continue;
          }
          addRun(run, el.paragraph);
        }
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) {
          for (const cell of row.cells) {
            // A number too wide for its column is drawn as a row of `#` in
            // place of its own digits (CellProperties.hashOnOverflow) — a
            // character that appears nowhere in the document's text. Left out
            // of the subset, the page encodes a glyph the embedded font no
            // longer has: bug69812.xlsx is one such cell, and its page came out
            // blank where both references print a number.
            if (cell.properties.hashOnOverflow === true || cell.properties.showHashes === true) {
              for (const inner of cell.content) {
                if (inner.kind !== 'paragraph') continue;
                for (const run of inner.paragraph.runs) {
                  addRun({ text: '#', properties: run.properties }, inner.paragraph);
                }
              }
            }
            // …and so is the character a number format fills its cell with
            // (Run.fillChar): the run that stands for it holds no text at all.
            for (const inner of cell.content) {
              if (inner.kind !== 'paragraph') continue;
              for (const run of inner.paragraph.runs) {
                if (run.fillChar === undefined) continue;
                addRun({ text: run.fillChar, properties: run.properties }, inner.paragraph);
              }
            }
            visit(cell.content);
          }
        }
        // …and the drawings over a spreadsheet grid (TableOverlay): their text
        // is set in glyphs the cells may never use.
        visit(el.table.overlay?.drawings ?? []);
      } else if (el.kind === 'shape') {
        // §20.5.2.17 — including the text of every member of a group, however
        // deep. Missed, the group's captions were drawn with glyph ids the
        // subset never reserved: Tdf147485.docx's logo read "<NQQNFRX IHPJ".
        const shapeText = (sh: ShapeBlock): void => {
          if (sh.text) visit(sh.text.content);
          // A box that ends its last line in "…" sets it in the face of the
          // run it follows (see `endInEllipsis`), any of its runs.
          if (sh.text?.overflowClip?.ellipsis === true) {
            for (const block of sh.text.content) {
              if (block.kind !== 'paragraph') continue;
              for (const run of block.paragraph.runs) {
                addRun({ text: '\u2026', properties: run.properties }, block.paragraph);
              }
            }
          }
          for (const child of sh.children ?? []) shapeText(child.shape);
        };
        shapeText(el.shape);
      } else if (el.kind === 'image') {
        addMetafile(el.image.resource);
      } else {
        // …and what is left is a chart.
        const chart = options.charts?.get(el.chart.chartRelId);
        if (chart) {
          // Each face the chart's text is set in gets every string the chart
          // may draw: which role a string lands in is the geometry's business,
          // and a glyph missing from the face that draws it is drawn blank.
          const strings = new Set<string>();
          forEachChartText(chart, (text) => strings.add(text));
          for (const font of chartFonts(chart)) {
            for (const text of strings) reserveChartText(font, text);
          }
        }
      }
      // image-block elements use no fonts
    }
  };
  visit(body);
  // §17.6.8 — a section numbering its lines draws digits that may appear
  // nowhere else in the document. Under 'word' they are set in the face its
  // "line number" style gives (see `lineNumberFace`), and go into that face.
  // Otherwise the number is set in the face of the line's first word (see
  // `emitLineNumber`), which may be any face the body drew, so the digits go
  // into each of them. Asking for them in the document's default font alone
  // lost every number of tdf131594.docx, whose lines are all SimSun.
  const numbered = [options.section, ...(options.sections ?? []).map((sec) => sec.properties)]
    .filter((p): p is SectionProperties => p?.lineNumbering !== undefined)
    .map((p) => lineNumberFace(options, p));
  if (numbered.includes(undefined)) {
    for (const bucket of used.values())
      for (const ch of LINE_NUMBER_DIGITS)
        bucket.gids.add(bucket.parsed.glyphForCodepoint(ch.codePointAt(0)!));
  }
  // A body with no text has no line to number, and the face would be
  // embedded for nothing (tdf121664.docx).
  for (const own of numbered) {
    if (own && used.size > 0) {
      addRun({ text: LINE_NUMBER_DIGITS, properties: own.run }, { properties: {}, runs: [] });
    }
  }
  for (const hf of headersFooters.values()) visit(hf);
  for (const note of options.footnotes?.values() ?? []) visit(note);
  for (const note of options.endnotes?.values() ?? []) visit(note);
  // §17.11.11 — and the separators, which print like a note.
  for (const separator of options.footnoteSeparators?.values() ?? []) visit(separator);
  for (const separator of options.endnoteSeparators?.values() ?? []) visit(separator);
  // A comment's content is only half of what gets drawn. `commentTailBlocks`
  // synthesises the rest — the author, the date, the `[n]` marker, the `re [n]`
  // reply cue, the `(resolved)` tag — and none of it lives in `comment.content`,
  // so a character appearing ONLY there never reached the subset. The review
  // fixture's author is "Alice Reviewer" and its capital A is nowhere else in
  // the document. Ask the builder for its blocks rather than restating its
  // wording here, and throw in every digit because the numbers are per-document.
  for (const comment of options.comments?.values() ?? []) {
    visit(comment.content);
    visit(commentTailBlocks(comment, 1, { parentN: 1, depth: 1, done: true }));
    visit([
      {
        kind: 'paragraph',
        paragraph: { properties: {}, runs: [{ text: '0123456789', properties: {} }] },
      },
    ]);
  }

  if (used.size === 0) {
    // A document with no text still needs a font RESOURCE — `lookupFont` falls
    // back to the first one and would otherwise hand back undefined — but it
    // needs no font PROGRAM. Seeding `.notdef` here made us embed a 13 KB
    // Roboto subset into 56017.xlsx, whose page draws nothing at all: 89% of
    // the file was a font no operator names. The emitter skips a resource with
    // no glyphs; ISO 32000-1 §7.8.3 wants the resources the stream needs.
    const regular = options.registry.resolveByStyle(false, false);
    used.set(regular.variant, { parsed: regular.parsed, gids: new Set<number>() });
  }

  // Word's own bold of a face is drawn from the face's own program: its glyphs
  // go into the face's subset, under one width table that matches the
  // program's (ISO 19005-2 §6.2.11.5), and the show operators move each glyph
  // on by its widening. As a resource of its own it embedded the program a
  // second time, its /W wider than the program's widths.
  const widened = new Map<string, string>();
  for (const [variant, info] of used) {
    const from = widenedFrom.get(info.parsed);
    const suffix = WORD_BOLD_KEY.exec(variant);
    if (from === undefined || suffix === null) continue;
    const key = variant.slice(0, suffix.index);
    let sink = used.get(key);
    if (!sink) {
      sink = { parsed: from, gids: new Set<number>() };
      used.set(key, sink);
    }
    if (sink.parsed !== from) continue;
    for (const g of info.gids) sink.gids.add(g);
    for (const [g, t] of info.glyphText ?? []) {
      sink.glyphText ??= new Map();
      if (!sink.glyphText.has(g)) sink.glyphText.set(g, t);
    }
    for (const [g, counts] of info.drawnAs ?? []) {
      sink.drawnAs ??= new Map();
      const into = sink.drawnAs.get(g) ?? new Map<number, number>();
      for (const [cp, n] of counts) into.set(cp, (into.get(cp) ?? 0) + n);
      sink.drawnAs.set(g, into);
    }
    widened.set(variant, key);
  }

  const out = new Map<string, FontResource>();
  let counter = 0;
  // E-PARITY FP4: the 'word' profile measures kern-free (Word's default).
  const kern = options.layoutProfile !== 'word';
  // A missing glyph reads back as its character but under 'word' (see
  // `FontResource.missingAsText`).
  const missingAsText = options.layoutProfile !== 'word' ? { missingAsText: true as const } : {};
  // …and a bidi mark orders the text and is then drawn as the profile's
  // renderer draws it (see `FontResource.bidiMarks`).
  const bidiMarks: BidiMarkGlyphs =
    options.layoutProfile === 'word' || options.layoutProfile === 'libreoffice'
      ? options.layoutProfile
      : 'drawn';
  const marks = bidiMarks === 'drawn' ? {} : { bidiMarks };
  for (const [variant, info] of used) {
    if (widened.has(variant)) continue;
    counter++;
    const resourceName = `F${counter}`;
    out.set(variant, {
      resourceName,
      parsed: info.parsed,
      measure: createFontMeasure(info.parsed, kern, info.parsed, bidiMarks),
      gids: info.gids,
      ...(info.glyphText ? { glyphText: info.glyphText } : {}),
      ...(info.drawnAs ? { glyphChars: mostDrawn(info.drawnAs) } : {}),
      ...(isBoxFace.has(info.parsed) ? { boxes: true as const } : {}),
      ...missingAsText,
      ...marks,
    });
  }
  for (const [variant, key] of widened) {
    const parsed = used.get(variant)!.parsed;
    const own = out.get(key)!;
    out.set(variant, {
      resourceName: own.resourceName,
      parsed,
      measure: createFontMeasure(parsed, kern, own.parsed, bidiMarks),
      // Drawn from `own`'s program: nothing of its own to embed.
      gids: new Set<number>(),
      ...(isBoxFace.has(parsed) ? { boxes: true as const } : {}),
      ...missingAsText,
      ...marks,
    });
  }
  return out;
}

/**
 * Count, for each glyph of `text` that several characters share in the face's
 * `cmap`, which of them drew it (see `sharedGlyphCodes`). A U+00AD is not
 * counted: an East Asian face's drawn one (see `typedSoftHyphen`) shares its
 * stand-in's hyphen with the Latin faces' `-`, which the page's text says
 * U+002D, and named after it every hyphen of the face would read U+00AD.
 *
 * @param sink   The face's collected glyphs, which the counts are kept with.
 * @param parsed The face.
 * @param text   The text the face draws.
 */
function countSharedGlyphs(
  sink: { drawnAs?: Map<number, Map<number, number>> },
  parsed: ParsedTtf,
  text: string,
): void {
  const count = (cp: number): void => {
    const gid = parsed.glyphForCodepoint(cp);
    if (gid === 0 || sharedGlyphCodes(parsed, gid) === undefined) return;
    sink.drawnAs ??= new Map();
    let counts = sink.drawnAs.get(gid);
    if (!counts) sink.drawnAs.set(gid, (counts = new Map()));
    counts.set(cp, (counts.get(cp) ?? 0) + 1);
  };
  const cps = [...text].map((ch) => ch.codePointAt(0)!);
  // An Arabic letter is drawn in the form its neighbours give it, and a face
  // may draw two letters' alike: Noto Sans Arabic's medial yeh is ي's
  // (U+FEF4) and ی's (U+FBFF), the scan named it after the Persian letter,
  // and every Arabic word with a yeh inside it read back with ی.
  const forms = hasJoiningLetter(cps) ? assignArabicForms(cps) : undefined;
  cps.forEach((cp, i) => {
    if (cp < 0x80 || cp === 0xad) return;
    count(cp);
    const form = forms?.[i];
    if (form === undefined || form === 'isol') return;
    const code = presentationForm(cp, form);
    if (code !== undefined) count(code);
  });
}

/**
 * The glyphs each Arabic letter of `text` that joins is drawn as, in every
 * form it can take: alone, and joined on either side or both (a ZWJ, which
 * causes joining, standing for the letter beside it).
 *
 * @param parsed The face.
 * @param text   The text the face draws.
 */
function joiningLetterForms(parsed: ParsedTtf, text: string): Array<number> {
  const out: Array<number> = [];
  const seen = new Set<number>();
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (cp < 0x0620 || cp > 0x06ff || seen.has(cp)) continue;
    seen.add(cp);
    const type = arabicJoiningType(cp);
    if (type !== 'D' && type !== 'R') continue;
    for (const form of [ch, `${ch}\u200d`, `\u200d${ch}`, `\u200d${ch}\u200d`]) {
      out.push(...shapeGlyphs(parsed, form).gids);
    }
  }
  return out;
}

/**
 * The character each shared glyph was drawn for most often; the first drawn
 * where two tie. One /ToUnicode entry cannot name both, and a document that
 * spells the same word in both alphabets with one glyph is rarer than one
 * that does not.
 */
function mostDrawn(drawnAs: ReadonlyMap<number, ReadonlyMap<number, number>>): Map<number, number> {
  const out = new Map<number, number>();
  for (const [gid, counts] of drawnAs) {
    let best = -1;
    let most = 0;
    for (const [cp, n] of counts) {
      if (n > most) {
        best = cp;
        most = n;
      }
    }
    out.set(gid, best);
  }
  return out;
}

/**
 * The one line an empty paragraph still occupies — no tokens, but as tall as
 * the paragraph mark's own font (§17.3.1.31 `w:rPr` on the `w:pPr`, which is
 * exactly the run properties Word keeps for a paragraph that holds no runs).
 */
function emptyLine(
  paragraph: Paragraph,
  options: StyledRenderOptions,
  resolved: ResolvedParagraphProperties,
  availableWidthPt: number,
): Line {
  const mark = resolveMarkProperties(
    paragraph.properties.runProperties ?? {},
    paragraph.properties,
    options.styles,
    options.layoutProfile === 'libreoffice',
  );
  const fontSizePt = mark.fontSizePt;
  const model = leadingOf(options);
  const metric = model === 'flat' ? undefined : markLine(paragraph.properties, options, model);
  return {
    tokens: [],
    contentWidthPt: 0,
    maxFontSizePt: fontSizePt,
    availableWidthPt,
    firstLine: true,
    resolved,
    isLastInParagraph: true,
    ...(model === 'word'
      ? { exactAtFourFifths: true as const, wordUnderlines: true as const }
      : {}),
    ...(metric && metric.ascentPt + metric.descentPt > 0
      ? {
          metricHeightPt: metric.ascentPt + metric.descentPt + metric.lineGapPt,
          metricDescentPt: metric.descentPt,
          metricTextHeightPt: metric.ascentPt + metric.descentPt + metric.lineGapPt,
        }
      : {}),
  };
}

/**
 * The single line of a paragraph mark's font (§17.3.1.29 `w:rPr` on the
 * `w:pPr`) under a model that reads faces: what an empty paragraph stands, and
 * what a spacing of more lines adds to a line with no text on it.
 *
 * @param pp      The paragraph's properties.
 * @param options Render options (styles, fonts).
 * @param model   The line model.
 * @returns Its ascent, descent and gap, in points.
 */
function markLine(
  pp: ParagraphProperties,
  options: StyledRenderOptions,
  model: Leading,
): { ascentPt: number; descentPt: number; lineGapPt: number } {
  const mark = resolveMarkProperties(
    pp.runProperties ?? {},
    pp,
    options.styles,
    options.layoutProfile === 'libreoffice',
  );
  const family = mark.fontFamily.ascii;
  const { parsed } = runFontKeyAndParsed(options, family, mark.bold, mark.italic);
  const own = family !== undefined && ownFaceOf(options, family, parsed);
  return fontLeadingPt(parsed, mark.fontSizePt, model, family, own, mark.bold, mark.italic);
}

/**
 * Whether a face is one of a family's own on hand — the document's embedded
 * font or the installed one a provider answered — and not a stand-in.
 *
 * @param options The render options (the loaded faces).
 * @param family  The family's name.
 * @param parsed  The face.
 */
function ownFaceOf(options: StyledRenderOptions, family: string, parsed: ParsedTtf): boolean {
  const reg = options.embeddedFonts?.get(family.trim().toLowerCase());
  if (reg === undefined) return false;
  return [false, true].some((bold) =>
    [false, true].some((italic) => reg.resolveByStyle(bold, italic).parsed === parsed),
  );
}

/**
 * The face Word draws a mathematical character in when the run's own face has
 * none: ∈ ∀ ⟨ ⨁ in an Arial, Calibri or Times New Roman run come out of Word's
 * PDF in Cambria Math, at its widths and on its line, and a bold one as Word's
 * own bold of it (Word for Mac, our probes). Noto Sans Math stands in for it.
 */
const WORD_MATH_FACE = 'Cambria Math';

/**
 * Whether a token holds an emoji arrow the face its slot names draws itself
 * (see `wordEmojiStretches`): it stands on that face's line, not on the line of
 * the face Ream draws it in.
 */
function wordOwnArrowToken(t: TextToken): boolean {
  if (t.wordFace !== undefined) return false;
  const run = t.resolvedRun;
  const complex = isComplexScript(run);
  for (const ch of t.text) {
    const cp = ch.codePointAt(0) ?? 0;
    if (!isWordEmojiArrow(cp)) continue;
    const named = wordSlotOf(run, cp, complex, t.listMarker === true).name;
    if (wordFaceHasArrow(named, cp, run.bold, run.italic)) return true;
  }
  return false;
}

/**
 * The arrows Word draws in Cambria Math where the run's face lacks them that
 * Ream draws in the second symbol face, to keep the shapes the Wingdings bytes
 * read as: ↯, ⇦ to ⇰ and ⇳ (see `scripts.ts`).
 */
function wordMathArrow(cp: number): boolean {
  return cp === 0x21af || (cp >= 0x21e6 && cp <= 0x21f0) || cp === 0x21f3;
}

/**
 * Whether a token is of {@link wordMathArrow} arrows drawn in a face the run
 * fell back to, in a run whose face is no symbol face: it stands on Cambria
 * Math's line, as Word draws them there. A Courier New run's ⇳ stood on
 * Courier New's line, 0.9 pt deeper, and a Calibri run's on Calibri's (our
 * probes arrows1 and arrowline1, 16.12).
 *
 * @param t       The token.
 * @param leading What the paragraph's lines are reckoned from.
 */
function wordMathArrowToken(t: TextToken, leading: LineLeading): boolean {
  const run = t.resolvedRun;
  const complex = isComplexScript(run);
  let any = false;
  for (const ch of t.text) {
    const cp = ch.codePointAt(0) ?? 0;
    if (!wordMathArrow(cp)) return false;
    const named = wordSlotOf(run, cp, complex, t.listMarker === true).name;
    if (named === undefined || isSymbolFace(named)) return false;
    if (leading.drawsFamily?.(named, t.font.parsed, run.bold, run.italic) !== false) return false;
    any = true;
  }
  return any;
}

/**
 * Whether a character is drawn in the face that stands in for Cambria Math
 * ({@link WORD_MATH_FACE}): the one fetched for the mathematical blocks.
 *
 * @param fontKey The key of the face that draws it.
 */
function drawnInMathFace(fontKey: string): boolean {
  return fontKey.startsWith('math:');
}

/**
 * The test {@link LineLeading.mathFace} answers: whether a face is the program
 * of the one fetched for the mathematical blocks, a bold run's stroked or
 * widened face included.
 *
 * @param options The render options (the loaded faces).
 */
function mathFaceOf(options: StyledRenderOptions): ((parsed: ParsedTtf) => boolean) | undefined {
  const math = options.registriesByFamily?.get('math')?.resolveByStyle(false, false).parsed.raw;
  return math === undefined ? undefined : (parsed) => parsed.raw === math;
}

/** What a paragraph's lines are reckoned from, under the layout's model. */
function paragraphLeading(pp: ParagraphProperties, options: StyledRenderOptions): LineLeading {
  const model = leadingOf(options);
  if (model === 'flat') {
    return options.typesetBy === 'powerpoint' || options.markersStand === false
      ? POWERPOINT_LEADING
      : FLAT_LEADING;
  }
  const m = markLine(pp, options, model);
  const mathFace = mathFaceOf(options);
  const drawing = new Map<string, ParsedTtf>();
  return {
    model,
    markLinePt: m.ascentPt + m.descentPt + m.lineGapPt,
    ownFace: (family, parsed) => ownFaceOf(options, family, parsed),
    drawsFamily: (family, parsed, bold, italic) => {
      const key = `${family}|${bold}|${italic}`;
      let face = drawing.get(key);
      if (face === undefined) {
        face = runFontKeyAndParsed(options, family, bold, italic).parsed;
        drawing.set(key, face);
      }
      return face === parsed;
    },
    ...(mathFace ? { mathFace } : {}),
    ...(model === 'word' && options.typesetBy === 'word' ? { blanksStand: true } : {}),
  };
}

function layoutParagraphBlock(
  paragraph: Paragraph,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
  // Float wrapping: explicit per-line widths (overrides first/other widths).
  lineWidths?: LineWidths,
  // §17.3.3.1 — whether the paragraph stands in the body's flow of pages, the
  // one place a page break has a page to break. In a cell, a text box, a band
  // or a note it breaks nothing, and Word sets the words on either side of it
  // on one line: "Latin", a break and "Second" in a cell read "LatinSecond".
  pageFlow = false,
  // Whether the paragraph is a shape's text (see `wordBreakingOf`).
  inShape = false,
): ParagraphBlock {
  const cascaded = resolveParagraphProperties(paragraph.properties, options.styles);
  // §17.6.5 / §17.3.1.32 — the section's grid, carried onto the paragraph so
  // its lines know the pitch they stand on. A paragraph that says
  // `w:snapToGrid w:val="0"` is off the grid — which is what Word's own header
  // and footer styles say, and cjklist30.docx says it in both.
  const onGrid: ResolvedParagraphProperties =
    options.gridLinePitchPt !== undefined && cascaded.snapToGrid !== false
      ? { ...cascaded, gridLinePitchPt: options.gridLinePitchPt }
      : cascaded;
  // §17.15.1.25 — the document's automatic tab stops are stamped the same way:
  // a setting of the whole document that every line's tabs fall back to.
  const baseResolved: ResolvedParagraphProperties =
    options.defaultTabStopPt !== undefined
      ? { ...onGrid, defaultTabStopPt: options.defaultTabStopPt }
      : onGrid;
  // §17.6.17 — the paragraph mark IS the section break, so a paragraph that
  // holds one and nothing else takes no room: no line, no spacing.
  if (paragraph.properties.sectionBreak === true && paragraph.runs.length === 0) {
    return {
      kind: 'paragraph',
      resolved: baseResolved,
      lines: [],
      heightPt: 0,
      spacingBeforePt: 0,
      spacingAfterPt: 0,
    };
  }
  const baseDir = paragraphBaseDirection(paragraph, baseResolved, options.directionStated === true);
  // §17.3.1.13 / §17.3.1.12 — in a `w:bidi` paragraph "left" and "right" are
  // the START and END of the line, not sides of the page, so both the
  // alignment and the indents swap. fdo43093.docx names its paragraphs after
  // where they should land: "RTL Left" asks for `w:jc="right"` and belongs at
  // the left margin, and "RTL Right", indented a inch from its start, keeps
  // that inch on the right. We flipped neither.
  const swapAlign = (a: ResolvedParagraphProperties['alignment']) =>
    a === 'left' ? 'right' : a === 'right' ? 'left' : a;
  const resolved: ResolvedParagraphProperties =
    baseResolved.bidi === true
      ? {
          ...baseResolved,
          alignment: swapAlign(baseResolved.alignment),
          indentLeft: baseResolved.indentRight,
          indentRight: baseResolved.indentLeft,
        }
      : // A paragraph the READER only guesses is RTL (its text is, its
        // properties say nothing) keeps its literal alignment; all that moves
        // is the 'left' the cascade defaults to.
        baseDir === 'rtl' && baseResolved.alignment === 'left'
        ? { ...baseResolved, alignment: 'right' }
        : baseResolved;
  const all = tokenizeParagraph(
    paragraph,
    options,
    fontResources,
    imageResources,
    contentWidth,
    baseDir,
  );
  const tokens = pageFlow ? all : all.filter((t) => !(t.kind === 'text' && t.pageBreak));
  const firstLineWidth = paragraphMaxWidth(resolved, contentWidth, true);
  const otherWidth = paragraphMaxWidth(resolved, contentWidth, false);
  const leading = paragraphLeading(paragraph.properties, options);
  // Measured in Word only (docx and .doc alike): what a slide's or a cell's
  // trailing break leaves is its own application's business.
  const markLine =
    options.typesetBy === 'word'
      ? (width: number): Line => emptyLine(paragraph, options, resolved, Math.max(width, 0))
      : undefined;
  const breaking = wordBreakingOf(options, inShape);
  const runWrap = (
    part: ReadonlyArray<Token>,
    firstWidth: number,
    widths: LineWidths | undefined,
  ): Array<Line> =>
    wrap(
      part,
      firstWidth,
      otherWidth,
      resolved,
      options.hyphenator,
      options.layoutProfile ?? 'ream',
      leading,
      options.doNotExpandShiftReturn === true,
      widths,
      markLine,
      breaking,
    );
  // §17.3.3.1 — a `w:br w:type="column"` splits the paragraph's own flow: what
  // follows it belongs in the NEXT column. Wrapping the parts one at a time is
  // what tells pagination which line that is; columnbreak.docx sets one
  // mid-paragraph and both halves came out in the first column. A page break
  // between its words splits it the same way, to the next page.
  const flow = splitAtBreaks(tokens);
  const columnBreakLines = new Set<number>();
  const pageBreakLines = new Set<number>();
  let wrapped: Array<Line>;
  if (flow.parts.length === 1) {
    wrapped = runWrap(flow.parts[0]!.tokens, firstLineWidth, lineWidths);
  } else {
    wrapped = [];
    for (const [i, part] of flow.parts.entries()) {
      // A continuation is not a first line: it keeps the body indent, not the
      // first-line one, and the float widths carry on where they left off.
      const width = i === 0 ? firstLineWidth : otherWidth;
      const lines = runWrap(part.tokens, width, lineWidths?.slice(wrapped.length));
      // The line a break ends is a line, with nothing else on it or not: two
      // breaks in a row leave an empty one on the page between, and the mark
      // after a column break at the paragraph's end stands in the next column.
      if (lines.length === 0 && (part.opens !== undefined || part.endsPage || part.endsColumn)) {
        lines.push(emptyLine(paragraph, options, resolved, Math.max(width, 0)));
      }
      if (i > 0 && lines.length > 0) {
        (part.opens === 'page' ? pageBreakLines : columnBreakLines).add(wrapped.length);
      }
      wrapped.push(...(i === 0 ? lines : lines.map((l) => ({ ...l, firstLine: false }))));
    }
  }
  // §17.3.1 — a paragraph with nothing in it is still a LINE: the blank line
  // the author typed, as tall as the font it would have been typed in. Wrapping
  // zero tokens yields no line, so the paragraph took no room and everything
  // after it moved up — IllustrativeCases.docx opens each table's label column
  // with an empty paragraph, and every label ended up beside the value of the
  // row ABOVE it, "Gross Income" against "€" and the euro sign's own row gone.
  const lines =
    wrapped.length > 0
      ? wrapped
      : [emptyLine(paragraph, options, resolved, Math.max(firstLineWidth, 0))];
  // §17.11.14 — and a note whose reference no line holds, the mark of one that
  // is nothing but a blank, goes with the paragraph's last line.
  const unheld = footnoteRefsNotHeld(tokens, lines);
  if (unheld.length > 0) {
    const last = lines[lines.length - 1]!;
    lines[lines.length - 1] = { ...last, noteRefs: [...(last.noteRefs ?? []), ...unheld] };
  }

  let heightPt = 0;
  for (const line of lines) heightPt += computeLineHeight(line, resolved);
  const numbering = paragraph.properties.numbering;
  return {
    kind: 'paragraph',
    resolved,
    lines,
    heightPt,
    spacingBeforePt: resolved.spacingBefore,
    spacingAfterPt: resolved.spacingAfter,
    ...(numbering ? { list: { numId: numbering.numId, level: numbering.ilvl } } : {}),
    ...(flow.pageBreakBefore ? { pageBreakBefore: true } : {}),
    ...(flow.pageBreakAfter ? { pageBreakAfter: true } : {}),
    ...(columnBreakLines.size > 0 ? { columnBreakLines } : {}),
    ...(pageBreakLines.size > 0 ? { pageBreakLines } : {}),
    ...(paragraph.bookmarks && paragraph.bookmarks.length > 0
      ? { bookmarks: paragraph.bookmarks }
      : {}),
    source: paragraph,
  };
}

/**
 * A super/subscript at about two thirds of the base size, raised a third of it
 * or dropped a sixth, as Excel draws one, and Ream outside Word's line model.
 * The base line height does not change: a superscript inside a line of body
 * text must not open the leading. Word's own sizes and offsets are its faces'
 * (see {@link wordScript}).
 */
const SCRIPT_SCALE = 0.66;
const SCRIPT_OFFSET: Partial<Record<string, number>> = { superscript: 1 / 3, subscript: -1 / 6 };

interface RunPlan {
  readonly run: LaidRun;
  readonly resolvedRun: ResolvedRunProperties;
  readonly font: FontResource;
  /** What the chosen face lacks and the emitter has to fake. */
  readonly synthetic?: SyntheticFace;
  /**
   * The face each character the run's OWN cannot draw is drawn with — Han,
   * Kana, Arabic and the geometric symbols, which no Latin substitute carries.
   * Absent when the run's face covers all of its text, which is nearly always.
   */
  readonly faceFor?: ReadonlyMap<number, RunFace>;
  /**
   * The face each emoji sequence of the run is drawn in whole — a flag, a skin
   * tone on its emoji, a family (see `withSequences`). Absent where the run
   * holds none.
   */
  readonly faceForSequence?: ReadonlyMap<string, RunFace>;
  /**
   * Per code point of `run.text`, the colour it is drawn in, where a split
   * syllable brought characters of other runs into this one (see
   * {@link LaidRun}) and one of them is coloured otherwise.
   */
  readonly charColorsHex?: ReadonlyArray<string>;
  /**
   * Per code point of `run.text`, the code the document writes it as, where
   * the run is a symbol font's codes read and the profile is `'libreoffice'`
   * (see `TextToken.writtenAs`).
   */
  readonly writtenAs?: ReadonlyArray<string>;
  readonly fontSizePt: number;
  /** How far off the baseline this run draws (super/subscript, raise), in points. */
  readonly risePt?: number;
  /** §17.3.2.24 — the run's raise, part of {@link risePt} (see {@link TextToken.raisePt}). */
  readonly raisePt?: number;
  /** The size a super/subscript's line is measured at (see {@link TextToken.lineSizePt}). */
  readonly lineSizePt?: number;
  readonly isImage: boolean;
  readonly imageWidthPt: number;
  readonly imageHeightPt: number;
  readonly imageResourceName: string;
  /** §20.1.2.2.24 — the frame the picture is drawn with, when it has one. */
  readonly imageOutline?: PictureOutline;
  /** §20.1.8.40 — the shadow the inline picture casts. */
  readonly imageShadow?: ShapeShadow;
  /** §14.1.2.10 — the wash the inline picture is drawn through. */
  readonly imageWash?: { readonly gain: number; readonly black: number };
  /** MS-EMF / MS-WMF — the primitives an inline metafile picture draws. */
  readonly imageMetafile?: MetafileDrawing;
  readonly imageCrop?: ImageCrop;
  /** §20.1.7.6 — the picture's rotation, in degrees clockwise. */
  readonly imageRotationDeg?: number;
  /** §20.1.7.6 — the picture drawn mirrored. */
  readonly imageFlipH?: boolean;
  readonly imageFlipV?: boolean;
  /** §20.4.2.6 — the picture's own rect inside the reserved (effect-extended) box. */
  readonly imageDrawBox?: ImageToken['drawBox'];
  readonly math?: {
    readonly items: ReadonlyArray<ResolvedMathItem>;
    readonly widthPt: number;
    readonly ascentPt: number;
    readonly descentPt: number;
  };
  /**
   * §17.16.5.20 — the run is a form checkbox Word draws itself, in a cell this
   * wide (see {@link formCheckBoxToken}).
   */
  readonly checkBox?: NonNullable<TextToken['formCheckBox']> & { readonly widthPt: number };
}

// Resolve a math box's variant-tagged glyph items to concrete FontResources so
// the emit phase needs no font lookup.
function resolveMathItems(
  items: ReadonlyArray<MathDrawItem>,
  fontFor: (v: MathVariant) => FontResource,
): Array<ResolvedMathItem> {
  return items.map((it): ResolvedMathItem => {
    if (it.kind === 'glyph') {
      return {
        kind: 'glyph',
        x: it.x,
        y: it.y,
        text: it.text,
        font: fontFor(it.variant),
        sizePt: it.sizePt,
      };
    }
    if (it.kind === 'rule') {
      return { kind: 'rule', x: it.x, y: it.y, w: it.w, h: it.h };
    }
    return {
      kind: 'path',
      segments: it.segments,
      ...(it.strokeWidthPt !== undefined ? { strokeWidthPt: it.strokeWidthPt } : {}),
      ...(it.fill ? { fill: true } : {}),
    };
  });
}

/**
 * §17.3.2.5 `w:caps` / §17.3.2.33 `w:smallCaps` — the paragraph's runs as they
 * are DISPLAYED. A capitals run is upper-cased; a small-capitals run is too,
 * and the letters that were lower case are split out to be set smaller.
 *
 * @param paragraph The paragraph.
 * @param options   The render options (for the style cascade).
 * @returns The runs to lay out — the same array when none asks for capitals.
 */
function displayCapsRuns(
  paragraph: Paragraph,
  options: StyledRenderOptions,
): ReadonlyArray<LaidRun> {
  let any = false;
  const out: Array<LaidRun> = [];
  const word = options.layoutProfile === 'word';
  const shown =
    word && paragraph.runs.some((r) => r.text.includes(SOFT_HYPHEN))
      ? capsShownSoftHyphens(paragraph, options)
      : undefined;
  for (const [index, raw] of paragraph.runs.entries()) {
    // A `w:dir`'s or a `w:bdo`'s character, whose direction LibreOffice
    // leaves out (see `Run.bidiElement`).
    if (raw.bidiElement === true && options.layoutProfile === 'libreoffice') {
      any = true;
      continue;
    }
    // A U+00AD typed in the text, which Word draws (see `typedSoftHyphen`).
    if (word && raw.literalSoftHyphen === true) {
      const typed = typedSoftHyphen(raw, paragraph, options);
      const caps = resolveRunProperties(typed.properties, paragraph.properties, options.styles);
      any = true;
      out.push(caps.caps || caps.smallCaps ? { ...typed, text: typed.text.toUpperCase() } : typed);
      continue;
    }
    // §17.3.3.29 `w:softHyphen` — an OPTIONAL hyphen. It marks a place a word
    // may break and prints only if the break is taken there. Kept in the model
    // (the text is what the document holds) and dropped here, where the page
    // is made, with where it stood (`softHyphens`), for the breaker to offer:
    // floatingtbl_with_formula.docx marks "E­­x²" twice and we drew "E--x²".
    const shy = raw.text.includes(SOFT_HYPHEN) ? withoutSoftHyphens(raw.text) : undefined;
    const run: LaidRun = shy
      ? ((any = true),
        { ...raw, text: shy.text, ...(shy.at.length > 0 ? { softHyphens: shy.at } : {}) })
      : raw;
    // A run that is a soft hyphen and nothing else is shown too (see below).
    const resolved =
      run.text.length > 0 || shown?.has(index) === true
        ? resolveRunProperties(run.properties, paragraph.properties, options.styles)
        : undefined;
    if (!resolved || (!resolved.caps && !resolved.smallCaps)) {
      out.push(run);
      continue;
    }
    any = true;
    if (resolved.caps && shown?.has(index) === true) {
      out.push({ ...raw, text: raw.text.replaceAll(SOFT_HYPHEN, '-').toUpperCase() });
      continue;
    }
    if (resolved.caps) {
      const upper = withoutSoftHyphens(raw.text, (part) => part.toUpperCase());
      out.push({
        ...run,
        text: upper.text,
        ...(upper.at.length > 0 ? { softHyphens: upper.at } : {}),
      });
      continue;
    }
    // Small capitals: one segment per stretch that was, or was not, lower case.
    // LibreOffice sets the former at four fifths of the size. Word for Mac sets
    // them at four fifths rounded to the nearest half point, 9.5 at 12 pt and
    // 9 at 11, with every space of the run, U+0020 and U+3000, between
    // capitals too, its "ß" a small "ß", and the line they stand on as the
    // run's own size makes it (our probes sc1 to sc3, 20.12).
    let start = 0;
    const wasLower = (i: number): boolean => {
      const ch = run.text[i]!;
      if (word && (ch === ' ' || ch === IDEOGRAPHIC_SPACE)) return true;
      return ch.toLowerCase() === ch && ch.toUpperCase() !== ch;
    };
    const capitals = (text: string): string =>
      word ? text.replace(/[^\u00df]+/g, (part) => part.toUpperCase()) : text.toUpperCase();
    const smallPt = word
      ? Math.round(resolved.fontSizePt * 0.8 * 2) / 2
      : resolved.fontSizePt * 0.8;
    for (let i = 1; i <= run.text.length; i++) {
      if (i < run.text.length && wasLower(i) === wasLower(start)) continue;
      const segment = capitals(run.text.slice(start, i));
      // Each soft hyphen in the segment's stretch, or at its end where it is
      // the run's last, where the capitals put it.
      const { softHyphens: _all, ...plain } = run;
      const shyAt = (run.softHyphens ?? [])
        .filter((at) => at >= start && (at < i || (at === i && i === run.text.length)))
        .map((at) => capitals(run.text.slice(start, at)).length);
      const own = shyAt.length > 0 ? { softHyphens: shyAt } : {};
      out.push(
        wasLower(start)
          ? {
              ...plain,
              text: segment,
              properties: { ...run.properties, fontSizePt: pt(smallPt) },
              ...(word ? { lineSizePt: resolved.fontSizePt } : {}),
              ...own,
            }
          : { ...plain, text: segment, ...own },
      );
      start = i;
    }
  }
  return mendSplitSyllables(any ? out : paragraph.runs);
}

/**
 * §17.3.2.5 — the runs whose soft hyphens Word shows. Word for Mac draws each
 * soft hyphen set in capitals as a hyphen, and breaks after it as after a typed
 * one, where the stretch of capitals it stands in — across runs, whatever their
 * colour — holds a letter the capitals change: all of that stretch's, between
 * digits as between letters. A stretch already in capitals, or of digits, and
 * a soft hyphen set in capitals among letters that are not, keep theirs
 * optional, as small capitals do (our probes shy3, shy4 and shy5, 17.12).
 *
 * @param paragraph The paragraph.
 * @param options   The render options (for the style cascade).
 * @returns The indexes of those runs in `paragraph.runs`.
 */
function capsShownSoftHyphens(
  paragraph: Paragraph,
  options: StyledRenderOptions,
): ReadonlySet<number> {
  const runs = paragraph.runs;
  const caps = runs.map(
    (run) =>
      run.text.length > 0 &&
      !run.inlineImage &&
      !run.math &&
      resolveRunProperties(run.properties, paragraph.properties, options.styles).caps === true,
  );
  const shown = new Set<number>();
  for (let from = 0; from < runs.length; ) {
    let to = from;
    while (to < runs.length && caps[to]) to++;
    const texts = runs.slice(from, to).map((run) => run.text);
    if (texts.some((t) => t.includes(SOFT_HYPHEN)) && texts.some((t) => t !== t.toUpperCase())) {
      for (let k = from; k < to; k++) shown.add(k);
    }
    from = Math.max(to, from + 1);
  }
  return shown;
}

/**
 * §17.3.3.29 — a U+00AD typed in the text (`Run.literalSoftHyphen`), as Word
 * for Mac draws it: the hyphen of a Latin face, whose page's text says U+002D;
 * an East Asian face's own glyph, as wide as the face sets it (half an em in
 * MS Gothic, MS Mincho and SimSun, an em in BatangChe), whose page's text
 * says U+00AD; and in the eastAsia face where the run's `w:hint` moves it
 * there. A line never breaks at it: a word of them is cut between its letters
 * (our probe shy1, 17.12).
 *
 * @param raw       The run, all of it the character.
 * @param paragraph The paragraph.
 * @param options   The render options (for the style cascade).
 * @returns The run to lay out.
 */
function typedSoftHyphen(
  raw: Paragraph['runs'][number],
  paragraph: Paragraph,
  options: StyledRenderOptions,
): LaidRun {
  const resolved = resolveRunProperties(raw.properties, paragraph.properties, options.styles);
  const { name } = wordSlotOf(resolved, 0xad, isComplexScript(resolved));
  const own = name !== undefined && wordEastAsianName(name);
  return {
    ...raw,
    ...(own ? {} : { text: raw.text.replaceAll(SOFT_HYPHEN, '-') }),
    heldHyphen: true,
  };
}

/**
 * A run's text without its optional hyphens (§17.3.3.29), and where each stood:
 * the offset, in the text without them, of what came after it. Two in a row
 * are one place.
 *
 * @param text    The run's text.
 * @param display How the run shows each stretch between them (its capitals).
 * @returns The text as shown, and the places.
 */
function withoutSoftHyphens(
  text: string,
  display: (part: string) => string = (part) => part,
): { text: string; at: Array<number> } {
  let out = '';
  const at: Array<number> = [];
  text.split(SOFT_HYPHEN).forEach((part, i) => {
    if (i > 0 && at[at.length - 1] !== out.length) at.push(out.length);
    out += display(part);
  });
  return { text: out, at };
}

/** A run of plain text: no picture, equation, field, note mark or list marker. */
function plainTextRun(run: Paragraph['runs'][number]): boolean {
  return (
    run.text.length > 0 &&
    run.inlineImage === undefined &&
    run.math === undefined &&
    run.field === undefined &&
    run.footnoteRef === undefined &&
    run.endnoteRef === undefined &&
    run.noteNumber !== true &&
    run.listMarker !== true
  );
}

// How much either side of a run boundary is enough to see the syllable it cuts.
const SYLLABLE_REACH = 32;

/**
 * A run as the page sets it: a run of the paragraph, or one that a syllable a
 * run boundary cut was given whole to (see {@link mendSplitSyllables}).
 */
type LaidRun = Paragraph['runs'][number] & {
  /**
   * Per code point of `text`, the properties of the run the character was
   * typed in — its own, except for the characters a split syllable brought
   * here from the runs after it. Absent when nothing was brought.
   */
  readonly charProperties?: ReadonlyArray<RunProperties>;
  /**
   * Where the run's optional hyphens stood (§17.3.3.29), dropped from `text`:
   * each the UTF-16 offset in `text` of what came after it. The line may break
   * there, and a hyphen is drawn where it does (see {@link softHyphenBreak}).
   */
  readonly softHyphens?: ReadonlyArray<number>;
  /** The run is a U+00AD typed in the text, drawn: no line breaks after it (see {@link typedSoftHyphen}). */
  readonly heldHyphen?: true;
  /**
   * The size the line the run stands on is measured at, where it is not the
   * run's own: a small capital's run's size (see {@link displayCapsRuns}).
   */
  readonly lineSizePt?: number;
};

/** Per code point of a run's text, the properties of the run each character was typed in. */
function charPropertiesOf(run: LaidRun): ReadonlyArray<RunProperties> {
  return run.charProperties ?? [...run.text].map(() => run.properties);
}

/**
 * A syllable of the scripts of India that a run boundary cuts, given whole to
 * the run it begins in. Word sets runs apart for a colour, a weight, a tracked
 * change or a spelling mark, and nothing stops one from starting at a vowel
 * sign: font issues.docx colours each sign of कृष्ण apart, and
 * Untitled 2.docx ends a bold run on the र् of a reph. Shaped run by run,
 * each sign stood alone on a dotted circle and the reph stayed a Ra and a
 * virama. The syllable now takes the formatting of the run it begins in…
 *
 * …all but its colour. Word draws each sign of कृष्ण in the colour of its
 * own run, on the one shaped syllable, so each character brought along keeps
 * the properties of the run it came from (`charProperties`), and the glyphs
 * are painted from them.
 */
function mendSplitSyllables(runs: ReadonlyArray<LaidRun>): ReadonlyArray<LaidRun> {
  if (!runs.some((r) => hasIndic(r.text))) return runs;
  const out = [...runs];
  let prev = -1;
  for (let k = 0; k < out.length; k++) {
    const run = out[k]!;
    if (!plainTextRun(run)) {
      if (run.text.length > 0 || run.inlineImage !== undefined || run.math !== undefined) prev = -1;
      continue;
    }
    const before = prev >= 0 ? out[prev] : undefined;
    if (before && hasIndic(before.text + run.text)) {
      const tail = [...before.text].slice(-SYLLABLE_REACH);
      const head = [...run.text].slice(0, SYLLABLE_REACH);
      const starts = syllableStarts([...tail, ...head].join(''));
      let moved = 0;
      while (moved < head.length && !starts[tail.length + moved]) moved++;
      if (moved > 0) {
        const take = head.slice(0, moved).join('');
        const brought = charPropertiesOf(run);
        // A soft hyphen goes with the text it stood before.
        const shy = run.softHyphens ?? [];
        const went = shy.filter((at) => at < take.length).map((at) => before.text.length + at);
        const stayed = shy.filter((at) => at >= take.length).map((at) => at - take.length);
        out[prev] = {
          ...before,
          text: before.text + take,
          charProperties: [...charPropertiesOf(before), ...brought.slice(0, moved)],
          ...(went.length > 0 ? { softHyphens: [...(before.softHyphens ?? []), ...went] } : {}),
        };
        out[k] = {
          ...run,
          text: run.text.slice(take.length),
          ...(run.charProperties ? { charProperties: brought.slice(moved) } : {}),
          ...(run.softHyphens ? { softHyphens: stayed } : {}),
        };
      }
    }
    if (out[k]!.text.length > 0) prev = k;
  }
  return out;
}

/**
 * The colour each character of a run is drawn in, where a split syllable
 * brought characters of other runs into it: each takes its own run's colour,
 * resolved through the styles as that run's would be.
 *
 * @param options  The render options (for the style cascade).
 * @param paragraph The paragraph the run is in.
 * @param faces    The face each character of the run is drawn with ({@link runFaces}).
 * @param resolved The run's resolved properties.
 * @param run      The run, as {@link mendSplitSyllables} left it.
 * @param drawn    Its text as drawn ({@link drawableText}).
 * @returns Per code point of `drawn`, its colour — or nothing when every
 *          character is in the run's own.
 */
function charColours(
  options: StyledRenderOptions,
  paragraph: Paragraph,
  faces: (cp: number) => KeyedFace,
  resolved: ResolvedRunProperties,
  run: LaidRun,
  drawn: string,
): ReadonlyArray<string> | undefined {
  const from = run.charProperties;
  if (!from) return undefined;
  const pieces = drawn === run.text ? undefined : drawnPieces(faces, run.text);
  const hexOf = new Map<RunProperties, string>([[run.properties, resolved.colorHex]]);
  const out: Array<string> = [];
  const count = [...run.text].length;
  for (let i = 0; i < count; i++) {
    const props = from[i] ?? run.properties;
    let hex = hexOf.get(props);
    if (hex === undefined) {
      hex = resolveRunProperties(props, paragraph.properties, options.styles).colorHex;
      hexOf.set(props, hex);
    }
    // A ligature no face can draw is set as its letters, each in its colour,
    // and a mark composed into its letter takes no colour of its own.
    const letters = pieces ? [...pieces[i]!].length : 1;
    for (let k = 0; k < letters; k++) out.push(hex);
  }
  return out.some((hex) => hex !== resolved.colorHex) ? out : undefined;
}

/**
 * A token's share of the per-character colours it was cut from: the code
 * points [from, to) of them, kept only when one differs from the token's own.
 *
 * @param colours  The colours of what the token was cut from, if any.
 * @param ownHex   The token's own colour.
 * @param from     The first code point the token takes.
 * @param to       The code point after its last.
 * @returns `{ charColorsHex }` when the token needs them, `{}` when not.
 */
function charColoursOf(
  colours: ReadonlyArray<string> | undefined,
  ownHex: string,
  from: number,
  to: number,
): { charColorsHex?: ReadonlyArray<string> } {
  if (!colours) return {};
  const own = colours.slice(from, to);
  return own.some((hex) => hex !== ownHex) ? { charColorsHex: own } : {};
}

/**
 * A token's share of its run's codes as written (see `RunPlan.writtenAs`): the
 * code points [from, to), where they are not its text itself.
 *
 * @param written The run's codes, per code point of its text.
 * @param text    The token's text.
 * @param from    Where the token starts, in code points of the run's text.
 * @param to      Where it ends.
 */
function writtenOf(
  written: ReadonlyArray<string> | undefined,
  text: string,
  from: number,
  to: number,
): { writtenAs?: string } {
  if (!written) return {};
  const own = written.slice(from, to).join('');
  return own !== text && own.length > 0 ? { writtenAs: own } : {};
}

/**
 * A piece cut out of a text token — its code points [from, from + its text's
 * length) — with the token's formatting and its own share of the per-character
 * colours.
 */
function tokenPiece(tok: TextToken, text: string, from: number, widthPt: number): TextToken {
  const { charColorsHex, writtenAs, ...rest } = tok;
  if (!charColorsHex && writtenAs === undefined) return { ...tok, text, widthPt };
  const to = from + [...text].length;
  return {
    ...rest,
    text,
    widthPt,
    ...charColoursOf(charColorsHex, tok.resolvedRun.colorHex, from, to),
    ...writtenOf(writtenAs === undefined ? undefined : [...writtenAs], text, from, to),
  };
}

function tokenizeParagraph(
  paragraph: Paragraph,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
  baseDir: 'ltr' | 'rtl',
): Array<Token> {
  // §17.3.2.5 / §17.3.2.33 — a run set in capitals is DISPLAYED in them,
  // whatever it stores, and small capitals set what was lower case smaller. The
  // change belongs before the plans are built: everything downstream measures
  // and draws the text it is given.
  const runs = displayCapsRuns(paragraph, options);
  // First pass — resolve each run's style and decide image vs text.
  const plans: Array<RunPlan> = runs.map((run) => {
    if (run.inlineImage) {
      // §20.4.2.6 — the line reserves the picture PLUS its effect extent, and
      // the picture is drawn inset by it. Neither shrinks to the column (see
      // `layoutImageBlock`): a picture wider than the line goes on a line of
      // its own and hangs into the margin, as Word sets it.
      const eff = run.inlineImage.effectExtent;
      const padW = (eff?.leftPt ?? 0) + (eff?.rightPt ?? 0);
      const padH = (eff?.topPt ?? 0) + (eff?.bottomPt ?? 0);
      const widthPt = run.inlineImage.width + padW;
      const heightPt = run.inlineImage.height + padH;
      const drawBox = eff
        ? {
            dxPt: eff.leftPt,
            dyPt: eff.bottomPt,
            widthPt: run.inlineImage.width,
            heightPt: run.inlineImage.height,
          }
        : undefined;
      const res = run.inlineImage.resource
        ? imageResources?.get(run.inlineImage.resource)
        : undefined;
      const resolvedRun = resolveRunProperties(
        run.properties,
        paragraph.properties,
        options.styles,
      );
      const { fontKey } = runFontKeyAndParsed(
        options,
        resolvedRun.fontFamily.ascii,
        resolvedRun.bold,
        resolvedRun.italic,
      );
      return {
        run,
        resolvedRun,
        font: lookupFont(fontResources, fontKey),
        fontSizePt: resolvedRun.fontSizePt,
        isImage: true,
        imageWidthPt: widthPt,
        imageHeightPt: heightPt,
        imageResourceName: res?.resourceName ?? '',
        // MS-EMF / MS-WMF — an inline metafile has no raster to place: it
        // carries the primitives the emitter plays inside the token's box.
        ...(res?.metafile
          ? {
              imageMetafile: metafileDrawing(
                res.metafile,
                drawBox?.widthPt ?? widthPt,
                drawBox?.heightPt ?? heightPt,
                options,
                fontResources,
                undefined,
                res.metafileImages,
              ),
            }
          : {}),
        ...(run.inlineImage.outline ? { imageOutline: run.inlineImage.outline } : {}),
        ...(run.inlineImage.shadow ? { imageShadow: run.inlineImage.shadow } : {}),
        ...(run.inlineImage.wash ? { imageWash: run.inlineImage.wash } : {}),
        ...(run.inlineImage.crop ? { imageCrop: run.inlineImage.crop } : {}),
        ...(run.inlineImage.rotation60k
          ? { imageRotationDeg: run.inlineImage.rotation60k / 60000 }
          : {}),
        ...(run.inlineImage.flipH ? { imageFlipH: true } : {}),
        ...(run.inlineImage.flipV ? { imageFlipV: true } : {}),
        ...(drawBox ? { imageDrawBox: drawBox } : {}),
      };
    }
    if (run.math) {
      const resolvedRun = resolveRunProperties(
        run.properties,
        paragraph.properties,
        options.styles,
      );
      const sizePt = resolvedRun.fontSizePt;
      const fontFor = (v: MathVariant): FontResource => {
        const { bold, italic } = variantStyle(v);
        const r = options.registry.resolveByStyle(bold, italic);
        return (
          fontResources.get(r.variant) ??
          fontResources.get(options.registry.resolveByStyle(false, false).variant)!
        );
      };
      const measure: MeasureMath = (text, sz, v) => fontFor(v).measure.textWidthPt(text, sz);
      const box = layoutMath(run.math, { sizePt }, measure);
      const { variant } = options.registry.resolveByStyle(resolvedRun.bold, resolvedRun.italic);
      return {
        run,
        resolvedRun,
        font: lookupFont(fontResources, variant),
        fontSizePt: sizePt,
        isImage: false,
        imageWidthPt: 0,
        imageHeightPt: 0,
        imageResourceName: '',
        math: {
          items: resolveMathItems(box.items, fontFor),
          widthPt: box.width,
          ascentPt: box.ascent,
          descentPt: box.descent,
        },
      };
    }
    const resolvedRun = resolveRunProperties(run.properties, paragraph.properties, options.styles);
    // A run whose italic is its upright faces leaning (see
    // `RunProperties.italicShear`) leans in every face that draws it.
    const lean = resolvedRun.italicShear;
    const leaning = (face: KeyedFace): KeyedFace =>
      lean === undefined
        ? face
        : { ...face, synthetic: { ...face.synthetic, italic: true, shear: lean } };
    const primary = leaning(
      runFontKeyAndParsed(
        options,
        resolvedRun.fontFamily.ascii,
        resolvedRun.bold,
        resolvedRun.italic,
      ),
    );
    const { fontKey, synthetic } = primary;
    // §17.3.2.42 / §18.4.2 `vertAlign` — a super/subscript run draws SMALLER and
    // off the baseline. The model carried the flag and the HTML writer honoured
    // it; the PDF layout did neither, so a footnote marker and a cell's
    // "Salary⁽²⁾" came out full size, on the line (45540_classic_Header.xlsx).
    const script = SCRIPT_OFFSET[resolvedRun.verticalAlign] ?? 0;
    const own = lookupFont(fontResources, fontKey);
    const family = resolvedRun.fontFamily.ascii;
    const placed =
      script === 0
        ? undefined
        : leadingOf(options) === 'word'
          ? {
              ...wordScript(
                script > 0 ? 'superscript' : 'subscript',
                resolvedRun.fontSizePt,
                own.parsed,
                family,
                family !== undefined && ownFaceOf(options, family, own.parsed),
                resolvedRun.bold,
                resolvedRun.italic,
              ),
              lineSizePt: resolvedRun.fontSizePt,
            }
          : {
              sizePt: resolvedRun.fontSizePt * SCRIPT_SCALE,
              risePt: resolvedRun.fontSizePt * script,
            };
    const ownFaces = runFaces(
      options,
      resolvedRun,
      primary,
      run.text,
      run.listMarker === true,
      run.symbolsRead === true,
    );
    const faces: RunFaces =
      lean === undefined
        ? ownFaces
        : Object.assign((cp: number) => leaning(ownFaces(cp)), {
            ...(ownFaces.sequence
              ? {
                  sequence: (seq: string): KeyedFace | undefined => {
                    const face = ownFaces.sequence?.(seq);
                    return face && leaning(face);
                  },
                }
              : {}),
          });
    // A ligature nobody can draw is set as its letters — before the plans are
    // built, because everything downstream measures and draws what it is given.
    const drawn = ((): typeof run => {
      const text = drawableText(faces, run.text);
      if (text === run.text) return run;
      return {
        ...run,
        text,
        ...(run.softHyphens ? { softHyphens: drawnOffsets(faces, run.text, run.softHyphens) } : {}),
      };
    })();
    const faceFor = facesForRun(fontResources, primary, faces, drawn.text);
    const faceForSequence = sequenceFacesForRun(fontResources, faces, drawn.text);
    const charColorsHex = charColours(options, paragraph, faces, resolvedRun, run, drawn.text);
    // LibreOffice's PDF names a symbol font's code drawn as what it reads as
    // by the code itself, typed or a `w:sym`, in Wingdings, Symbol and
    // Webdings alike (our probe sym1, 21.12).
    const written =
      options.layoutProfile === 'libreoffice' && drawn.writtenAs !== undefined
        ? [...drawn.writtenAs]
        : undefined;
    const writtenAs =
      written !== undefined && written.length === [...drawn.text].length ? written : undefined;
    const raise = resolvedRun.raisePt ?? 0;
    const rise = (placed?.risePt ?? 0) + raise;
    // §17.16.5.20 — a form checkbox Word for Mac draws itself, at the size its
    // `w:size` gives it or the run's, on the line of the run's face at that
    // size, in a cell as wide as that line is tall (see `formCheckBoxShapes`).
    const box = run.formCheckBox;
    const checkBox =
      box !== undefined && options.layoutProfile === 'word'
        ? ((): NonNullable<RunPlan['checkBox']> & { sizePt: number } => {
            const sizePt = box.sizePt ?? resolvedRun.fontSizePt;
            const m = fontLeadingPt(
              own.parsed,
              sizePt,
              'word',
              family,
              family !== undefined && ownFaceOf(options, family, own.parsed),
              resolvedRun.bold,
              resolvedRun.italic,
            );
            const ascentPt = m.ascentPt + m.lineGapPt;
            return {
              checked: box.checked,
              sizePt,
              widthPt: ascentPt + m.descentPt,
              ascentPt,
              descentPt: m.descentPt,
            };
          })()
        : undefined;
    return {
      run: drawn,
      resolvedRun,
      font: own,
      ...(faceFor ? { faceFor } : {}),
      ...(faceForSequence ? { faceForSequence } : {}),
      ...(charColorsHex ? { charColorsHex } : {}),
      ...(writtenAs ? { writtenAs } : {}),
      ...(synthetic ? { synthetic } : {}),
      fontSizePt: checkBox?.sizePt ?? placed?.sizePt ?? resolvedRun.fontSizePt,
      ...(placed || raise !== 0 ? { risePt: rise } : {}),
      ...(raise !== 0 ? { raisePt: raise } : {}),
      ...(checkBox !== undefined
        ? {
            checkBox: {
              checked: checkBox.checked,
              widthPt: checkBox.widthPt,
              ascentPt: checkBox.ascentPt,
              descentPt: checkBox.descentPt,
            },
          }
        : run.lineSizePt !== undefined
          ? { lineSizePt: run.lineSizePt }
          : placed && 'lineSizePt' in placed
            ? { lineSizePt: placed.lineSizePt }
            : {}),
      isImage: false,
      imageWidthPt: 0,
      imageHeightPt: 0,
      imageResourceName: '',
    };
  });

  // Decide whether BiDi processing is needed at all. Pure-LTR paragraphs with
  // no RTL runs skip it entirely (the overwhelming common case).
  const anyRtlRun = plans.some((p) => p.resolvedRun.rtl);
  const anyBidiChars = plans.some((p) => !p.isImage && hasBidiCharacters(p.run.text));
  const needsBidi = baseDir === 'rtl' || anyRtlRun || anyBidiChars;

  if (!needsBidi) {
    // Fast path — everything at level 0, no reordering.
    return tokenizePlansLtr(plans);
  }

  // Per-real-position embedding levels via the core/bidi segment facade —
  // how a run's w:rtl takes part, and U+FFFC objects, live there, not in the
  // PDF layer (stage 6 / A5). Under 'word', Word's way: each stretch of runs
  // that agree in w:rtl resolved on its own, one up against the paragraph
  // (probe bidi1, 17.12: 32 one-line cases, every one as Word for Mac sets it),
  // its numbers read by its runs' language, anew where it changes (probes cd3,
  // cd4, ml1 and ml2, 20.12), a list's marker a stretch of its own (lnb1 and
  // lnb2), a note's mark in the direction of what stands before it (nf1-nf4).
  const wordModel = options.layoutProfile === 'word' && options.typesetBy === 'word';
  const segments: Array<BidiSegment> = plans.map((plan) => ({
    text: plan.run.text,
    ...(plan.isImage || plan.math !== undefined ? { object: true } : {}),
    ...(plan.resolvedRun.rtl ? { rtl: true } : {}),
    ...(plan.resolvedRun.bidiLang !== undefined ? { lang: plan.resolvedRun.bidiLang } : {}),
    ...(plan.run.listMarker === true && wordModel ? { marker: true } : {}),
    ...(wordModel && isWordNoteMark(plan.run) ? { noteMark: true } : {}),
  }));
  // Under 'libreoffice', the paragraph's own direction alone: LibreOffice
  // reads no run's w:rtl for order (probe bidi1, 21.12).
  const realLevels = segmentLevels(
    segments,
    baseDir,
    wordModel ? 'word' : options.layoutProfile === 'libreoffice' ? 'plain' : 'embedding',
  );
  // Under 'word', the stretches Word keeps apart (iso1, iso2, lv1): one shared
  // record per stretch, where the paragraph has more than one.
  let stretches: Array<BidiStretch> | undefined;
  if (wordModel) {
    const index = wordSegmentStretches(segments, baseDir);
    const paragraphLevel = baseDir === 'rtl' ? 1 : 0;
    // The runs after a note's mark that ends a right-to-left stretch stand
    // in it, apart from the mark (nf4).
    const tail = wordMarkTail(segments, baseDir);
    const records: Array<BidiStretch> = [];
    for (const [k, i] of index.entries()) {
      records[i] ??= {
        index: i,
        paragraphLevel,
        ...(k >= tail ? { apartLevel: paragraphLevel + 1 } : {}),
      };
    }
    if (records.length > 1) stretches = index.map((i) => records[i]!);
  }

  return tokenizePlansBidi(plans, realLevels, stretches);
}

/** A stretch of a paragraph between two of its §17.3.3.1 breaks. */
interface FlowPart {
  readonly tokens: Array<Token>;
  /** The break this part follows, which sends it on: none for the first. */
  readonly opens?: 'column' | 'page';
  /** Whether a page break ends it. */
  endsPage: boolean;
  /** Whether a column break ends it. */
  endsColumn?: boolean;
}

/**
 * Split a paragraph's tokens at every §17.3.3.1 column or page break, dropping
 * the break token itself (its line ends there anyway). One part ⇒ no break.
 *
 * A forced page break happens WHERE IT STANDS. One that precedes every word of
 * the paragraph moves the paragraph itself to the next page, one that follows
 * every word sends what FOLLOWS the paragraph there, and neither splits it. One
 * between two of its words splits it there: Word sets "Latin", a page break and
 * "Second" on two pages, and read as a break after the paragraph, both words
 * stood on the first.
 *
 * A PICTURE is not nothing, however empty its run's text: the break after it
 * sends what follows to the next page, it does not move the paragraph. Counted
 * as empty, tdf125657.docx — a full-page image and then a break — kept the
 * break's page to itself and lost the one the mark after it stands on.
 *
 * …and a break is before the paragraph only when something FOLLOWS it. A
 * paragraph that is nothing but the break — a page break typed on a line of its
 * own — keeps its mark with the break, on the page the break ends, and what
 * follows starts the next page at its very top. Word for Mac, in every mode: a
 * document ending in one is one page, two in a row leave the second alone at
 * the top of page 2, and the paragraph after the break stands at the page's
 * first line. Moved to the next page with its mark, it stood an empty line down
 * every such page.
 *
 * A COLUMN break is the other way round: it stays on the line it ends, and the
 * mark after it goes on with what follows. Word sets "C1" and a column break at
 * a paragraph's end on one line and its mark alone on the first line of the
 * next column (of the next page, with one column), the paragraph after it a
 * line below; a paragraph of nothing but a column break takes a line in each
 * column; two in a row leave the second alone in a column of its own. The
 * parts on either side of one are kept however empty: dropped, a trailing
 * column break broke nothing at all, and what followed it ran on in the same
 * column.
 *
 * @param tokens The paragraph's tokens in order.
 * @returns The parts, in order (always at least one), and whether the
 *          paragraph breaks the page before itself and after itself.
 */
function splitAtBreaks(tokens: ReadonlyArray<Token>): {
  parts: Array<FlowPart>;
  pageBreakBefore: boolean;
  pageBreakAfter: boolean;
} {
  const isPage = (t: Token): boolean => t.kind === 'text' && t.pageBreak === true;
  const pageBreakBefore = tokens.length > 0 && isPage(tokens[0]!) && tokens.some((t) => !isPage(t));
  const pageBreakAfter = tokens.length > 0 && isPage(tokens[tokens.length - 1]!);
  const parts: Array<FlowPart> = [{ tokens: [], endsPage: false }];
  const end = pageBreakAfter ? tokens.length - 1 : tokens.length;
  for (const t of tokens.slice(pageBreakBefore ? 1 : 0, end)) {
    if (isPage(t)) {
      parts[parts.length - 1]!.endsPage = true;
      parts.push({ tokens: [], opens: 'page', endsPage: false });
    } else if (t.kind === 'text' && t.columnBreak) {
      parts[parts.length - 1]!.endsColumn = true;
      parts.push({ tokens: [], opens: 'column', endsPage: false });
    } else parts[parts.length - 1]!.tokens.push(t);
  }
  if (pageBreakAfter) parts[parts.length - 1]!.endsPage = true;
  // An empty stretch a break opens or ends is still the line it stands on.
  return { parts, pageBreakBefore, pageBreakAfter };
}

// Fast LTR tokenization — splits each run on whitespace only.
function tokenizePlansLtr(plans: ReadonlyArray<RunPlan>): Array<Token> {
  const tokens: Array<Token> = [];
  // A soft hyphen that ended the run before: a place to break before the next
  // word, if the next run goes on with one.
  let shyBefore = false;
  for (const plan of plans) {
    if (plan.isImage) {
      tokens.push({
        kind: 'image',
        imageResourceName: plan.imageResourceName,
        widthPt: plan.imageWidthPt,
        heightPt: plan.imageHeightPt,
        ...(plan.imageOutline ? { outline: plan.imageOutline } : {}),
        ...(plan.imageShadow ? { shadow: plan.imageShadow } : {}),
        ...(plan.imageWash ? { wash: plan.imageWash } : {}),
        ...(plan.imageMetafile ? { metafile: plan.imageMetafile } : {}),
        ...(plan.imageCrop ? { crop: plan.imageCrop } : {}),
        ...(plan.imageRotationDeg ? { rotationDeg: plan.imageRotationDeg } : {}),
        ...(plan.imageFlipH ? { flipH: true } : {}),
        ...(plan.imageFlipV ? { flipV: true } : {}),
        ...(plan.imageDrawBox ? { drawBox: plan.imageDrawBox } : {}),
        isSpace: false,
        bidiLevel: 0,
      });
      continue;
    }
    if (plan.math) {
      tokens.push({
        kind: 'math',
        items: plan.math.items,
        widthPt: plan.math.widthPt,
        ascentPt: plan.math.ascentPt,
        descentPt: plan.math.descentPt,
        isSpace: false,
        bidiLevel: 0,
      });
      continue;
    }
    if (plan.checkBox !== undefined) {
      tokens.push(formCheckBoxToken(plan, plan.checkBox, 0));
      continue;
    }
    if (plan.run.listMarkerSpace === true) {
      tokens.push(markerSpaceToken(plan, 0));
      continue;
    }
    if (plan.run.blankWidthOf !== undefined || plan.run.fillChar !== undefined) {
      tokens.push(formatPieceToken(plan, 0));
      continue;
    }
    const highlight = (plan.run.commentRangeRefs?.length ?? 0) > 0;
    // The code point of the run's text the next token starts at, for its share
    // of the per-character colours (counted only where there are some).
    let at = 0;
    const shy = plan.run.listMarker === true ? [] : (plan.run.softHyphens ?? []);
    for (const t of tokenizeText(plan.run.text)) {
      // …and split again wherever the face changes: a token carries one font,
      // and a Latin substitute cannot draw the Han beside it.
      let offset = t.at;
      for (const piece of splitByFace(plan, t.text)) {
        const text =
          plan.run.listMarker === true
            ? markerText(piece.text, piece.face.font.parsed)
            : piece.text;
        const from = at;
        if (plan.charColorsHex || plan.writtenAs) at += t.tab ? 1 : [...piece.text].length;
        const start = offset;
        offset += piece.text.length;
        const token: TextToken = {
          kind: 'text',
          text,
          isSpace: t.isSpace,
          ...charColoursOf(plan.charColorsHex, plan.resolvedRun.colorHex, from, at),
          ...writtenOf(plan.writtenAs, text, from, at),
          ...(t.tab ? { tab: true as const } : {}),
          ...(plan.run.href !== undefined ? { href: plan.run.href } : {}),
          ...(plan.run.footnoteRef !== undefined ? { footnoteRef: plan.run.footnoteRef } : {}),
          ...(plan.run.placeId !== undefined ? { placeId: plan.run.placeId } : {}),
          ...((plan.run.footnoteRef !== undefined || plan.run.endnoteRef !== undefined) &&
          plan.run.customMark !== true
            ? { noteMark: true as const }
            : {}),
          ...(plan.run.anchor !== undefined ? { anchor: plan.run.anchor } : {}),
          ...(plan.run.listMarker ? { listMarker: true } : {}),
          ...(plan.run.columnBreak ? { columnBreak: true as const } : {}),
          ...(highlight ? { highlight: true } : {}),
          resolvedRun: plan.resolvedRun,
          font: piece.face.font,
          ...(piece.face.synthetic ? { synthetic: piece.face.synthetic } : {}),
          ...(piece.face.wordFace !== undefined ? { wordFace: piece.face.wordFace } : {}),
          fontSizePt: plan.fontSizePt,
          ...(plan.risePt !== undefined ? { risePt: plan.risePt } : {}),
          ...(plan.raisePt !== undefined ? { raisePt: plan.raisePt } : {}),
          ...(plan.lineSizePt !== undefined ? { lineSizePt: plan.lineSizePt } : {}),
          widthPt: measureRunText(plan, text, piece.face),
          bidiLevel: 0,
        };
        tokens.push(token);
        if (t.isSpace) {
          shyBefore = false;
          continue;
        }
        if (plan.run.heldHyphen === true) HELD_HYPHENS.add(token);
        // The soft hyphens inside the word, by code point, and one just before it.
        const inside = shy
          .filter((s) => s > start && s < offset)
          .map((s) => [...piece.text.slice(0, s - start)].length);
        const before = shyBefore || shy.includes(start);
        if (inside.length > 0 || before) SOFT_HYPHENS.set(token, { inside, before });
        shyBefore = false;
      }
    }
    // …a run that is a soft hyphen and nothing else is one.
    if (shy.includes(plan.run.text.length)) shyBefore = true;
    if (plan.run.pageBreak) tokens.push(pageBreakToken(plan));
  }
  return tokens;
}

/**
 * §17.3.3.1 — the mark a `w:br w:type="page"` leaves among its paragraph's
 * tokens: nothing to draw, only where the break stands. A run that holds text
 * as well breaks after it, the way the writer writes one. It never reaches a
 * line: the paragraph is split at it before it is wrapped.
 *
 * @param plan The break's run.
 * @returns An empty text token flagged `pageBreak`.
 */
function pageBreakToken(plan: RunPlan): TextToken {
  return {
    kind: 'text',
    text: '',
    isSpace: false,
    pageBreak: true,
    resolvedRun: plan.resolvedRun,
    font: plan.font,
    fontSizePt: plan.fontSizePt,
    widthPt: 0,
    bidiLevel: 0,
  };
}

/** Arial's space, as a fraction of the em: 569 of its 2048 units. */
const MARKER_SPACE_EM = 569 / 2048;

/**
 * §17.9.29 — the space a list level's `w:suff="space"` puts after its marker,
 * as Word sets it: a gap of 0.278 em of the marker's size, whatever the
 * marker's face — Arial's space, though the marker is in none of it. Measured
 * in Word for Mac at 48pt, Courier New, Verdana, Times New Roman, Georgia,
 * Calibri, Tahoma, Impact and Songti markers all leave the same 13.4pt before
 * the text; a space of each face would have ranged from 8.5 to 28.8. Nothing is
 * drawn in it, and a justified line does not stretch it.
 */
function markerSpaceToken(plan: RunPlan, bidiLevel: number): TextToken {
  return {
    kind: 'text',
    text: '',
    isSpace: false,
    listMarker: true,
    listMarkerSpace: true,
    resolvedRun: plan.resolvedRun,
    font: plan.font,
    fontSizePt: plan.fontSizePt,
    widthPt: MARKER_SPACE_EM * plan.fontSizePt,
    bidiLevel,
  };
}

/**
 * §17.16.5.20 — a form checkbox as Word for Mac draws it: one token of the
 * cell's width in the run's own face at the box's size, which shows no text
 * and stands on that face's line, its square stroked by the page's writer
 * (TextToken.formCheckBox).
 *
 * @param plan      The checkbox's run.
 * @param box       Its tick and cell.
 * @param bidiLevel The level it stands at.
 * @returns The token.
 */
function formCheckBoxToken(
  plan: RunPlan,
  box: NonNullable<RunPlan['checkBox']>,
  bidiLevel: number,
): TextToken {
  return {
    kind: 'text',
    text: '',
    isSpace: false,
    ...(plan.run.href !== undefined ? { href: plan.run.href } : {}),
    ...(plan.run.anchor !== undefined ? { anchor: plan.run.anchor } : {}),
    resolvedRun: plan.resolvedRun,
    font: plan.font,
    fontSizePt: plan.fontSizePt,
    ...(plan.risePt !== undefined ? { risePt: plan.risePt } : {}),
    ...(plan.raisePt !== undefined ? { raisePt: plan.raisePt } : {}),
    formCheckBox: { checked: box.checked, ascentPt: box.ascentPt, descentPt: box.descentPt },
    widthPt: box.widthPt,
    bidiLevel,
  };
}

/**
 * A blank or the fill of a spreadsheet number format (Run.blankWidthOf,
 * Run.fillChar) as the single token it is. Neither is whitespace to the line:
 * a blank holds its room at the end of a right-aligned cell, where a space is
 * dropped, and is never stretched. The blank draws the space it reads as, so
 * the page's text says what the cell says, and is measured as the character it
 * keeps room for, in the face that would draw that character. The fill starts
 * out empty, to be filled against its cell's width (fillCellLine).
 */
function formatPieceToken(plan: RunPlan, bidiLevel: number): TextToken {
  const sized = plan.run.fillChar ?? plan.run.blankWidthOf ?? ' ';
  const face = splitByFace(plan, sized)[0]?.face ?? { font: plan.font };
  const base = {
    kind: 'text' as const,
    isSpace: false,
    ...(plan.run.href !== undefined ? { href: plan.run.href } : {}),
    ...(plan.run.anchor !== undefined ? { anchor: plan.run.anchor } : {}),
    resolvedRun: plan.resolvedRun,
    fontSizePt: plan.fontSizePt,
    ...(plan.risePt !== undefined ? { risePt: plan.risePt } : {}),
    ...(plan.raisePt !== undefined ? { raisePt: plan.raisePt } : {}),
    ...(plan.lineSizePt !== undefined ? { lineSizePt: plan.lineSizePt } : {}),
    bidiLevel,
  };
  if (plan.run.fillChar !== undefined) {
    return {
      ...base,
      text: '',
      fill: plan.run.fillChar,
      font: face.font,
      ...(face.synthetic ? { synthetic: face.synthetic } : {}),
      widthPt: 0,
    };
  }
  return {
    ...base,
    text: plan.run.text,
    gap: true,
    font: plan.font,
    ...(plan.synthetic ? { synthetic: plan.synthetic } : {}),
    widthPt: measureRunText(plan, sized, face),
  };
}

/**
 * A LIST MARKER the font has no glyph for, swapped for the dot every text font
 * carries.
 *
 * §21.1.2.4.5 — a bullet is stated in a face of its own, and the symbol faces
 * are not alphabets: Wingdings `l` is a filled circle, U+25CF once translated.
 * The font a document is RENDERED with may have no such character — Roboto does
 * not — and a missing glyph is a box: 45541_Header wore a row of them down
 * eleven slides. The marker is the one place where the shape matters more than
 * the code point, so it takes the nearest thing the font can draw.
 *
 * Asked of the face that DRAWS the character, not of the run's own: a marker
 * may be set in two faces, and a character another face draws is no business
 * of the run's. chtoutline.docx numbers its chapters "第 1 章" in a Latin
 * heading face with the Han in a face of their own; asked of the Latin one, 第
 * and 章 became dots set in the Han face's subset, which had reserved neither,
 * and the heading printed nothing but its "1".
 *
 * @param text   The marker's text.
 * @param parsed The face that draws it.
 * @returns The text to draw.
 */
function markerText(text: string, parsed: ParsedTtf): string {
  let out = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0;
    const missing = cp > 0x7f && parsed.glyphForCodepoint(cp) === 0;
    out += missing && parsed.glyphForCodepoint(0x2022) !== 0 ? '\u2022' : ch;
  }
  return out;
}

/**
 * §17.3.2.35 — a run's text measured with the space it puts between its
 * characters. PDF adds the same amount per glyph through `Tc`, so the width the
 * line is broken at and the width the page draws agree.
 *
 * @param plan The run being tokenized.
 * @param text The token's text.
 * @returns The advance width in points.
 */
function measureRunText(plan: RunPlan, text: string, face?: RunFace, rtl = false): number {
  // A condensed face sets narrower than the substitute we have, and the squeeze
  // decides where the line BREAKS — measured at full width, an Arial Narrow
  // column overflows by a fifth.
  const drawn = face ?? {
    font: plan.font,
    ...(plan.synthetic ? { synthetic: plan.synthetic } : {}),
  };
  // §17.3.2.43 — and a run set narrower or wider than its face, glyph by glyph.
  const base =
    drawn.font.measure.textWidthPt(text, plan.fontSizePt, rtl) *
    (drawn.synthetic?.widthScale ?? 1) *
    (plan.resolvedRun.widthScale ?? 1);
  const extra = plan.resolvedRun.letterSpacingPt;
  // Per character — or per cluster, where the Indic shaper set the text and a
  // consonant and its vowel sign are one letter.
  return extra === undefined || extra === 0
    ? base
    : base + extra * drawn.font.measure.spacingSlots(text);
}

// BiDi-aware tokenization — splits each run on whitespace boundaries AND on
// embedding-level changes so every token carries a single uniform level, and
// the stretch Word keeps its run in (`stretches`, one per plan, under 'word').
function tokenizePlansBidi(
  plans: ReadonlyArray<RunPlan>,
  realLevels: ReadonlyArray<number>,
  stretches?: ReadonlyArray<BidiStretch>,
): Array<Token> {
  const tokens: Array<Token> = [];
  let realIdx = 0;
  // A soft hyphen that ended the run before, as on the LTR path (see
  // {@link tokenizePlansLtr}).
  let shyBefore = false;
  for (let r = 0; r < plans.length; r++) {
    const plan = plans[r]!;
    const stretch = stretches?.[r];
    const inStretch = stretch === undefined ? {} : { bidiStretch: stretch };
    if (plan.isImage) {
      tokens.push({
        kind: 'image',
        imageResourceName: plan.imageResourceName,
        widthPt: plan.imageWidthPt,
        heightPt: plan.imageHeightPt,
        ...(plan.imageOutline ? { outline: plan.imageOutline } : {}),
        ...(plan.imageShadow ? { shadow: plan.imageShadow } : {}),
        ...(plan.imageWash ? { wash: plan.imageWash } : {}),
        ...(plan.imageMetafile ? { metafile: plan.imageMetafile } : {}),
        ...(plan.imageCrop ? { crop: plan.imageCrop } : {}),
        ...(plan.imageRotationDeg ? { rotationDeg: plan.imageRotationDeg } : {}),
        ...(plan.imageFlipH ? { flipH: true } : {}),
        ...(plan.imageFlipV ? { flipV: true } : {}),
        ...(plan.imageDrawBox ? { drawBox: plan.imageDrawBox } : {}),
        isSpace: false,
        bidiLevel: realLevels[realIdx] ?? 0,
        ...inStretch,
      });
      realIdx++;
      continue;
    }
    if (plan.math) {
      tokens.push({
        kind: 'math',
        items: plan.math.items,
        widthPt: plan.math.widthPt,
        ascentPt: plan.math.ascentPt,
        descentPt: plan.math.descentPt,
        isSpace: false,
        bidiLevel: realLevels[realIdx] ?? 0,
        ...inStretch,
      });
      realIdx++;
      continue;
    }
    if (plan.checkBox !== undefined) {
      tokens.push({
        ...formCheckBoxToken(plan, plan.checkBox, realLevels[realIdx] ?? 0),
        ...inStretch,
      });
      realIdx += [...plan.run.text].length;
      continue;
    }
    if (plan.run.listMarkerSpace === true) {
      tokens.push({ ...markerSpaceToken(plan, realLevels[realIdx] ?? 0), ...inStretch });
      realIdx += [...plan.run.text].length;
      continue;
    }
    if (plan.run.blankWidthOf !== undefined || plan.run.fillChar !== undefined) {
      tokens.push({ ...formatPieceToken(plan, realLevels[realIdx] ?? 0), ...inStretch });
      realIdx += [...plan.run.text].length;
      continue;
    }
    // Iterate code points, grouping by (isSpace, level, face) — a character the
    // run's own face cannot draw is drawn by another one, and a token carries
    // exactly one font, and the one face Word's rule draws it in (see
    // {@link TextToken.wordFace}), as on the LTR path.
    //
    // A tab is a token of its own, as {@link tokenizeText} makes it on the LTR
    // path: it advances to a stop, and draws nothing.
    // Grouped with the spaces around it, it reached the page as a character,
    // and no face has a glyph for one: FDO74106.docx numbers its list with
    // Hebrew letters, which sends the paragraph down this path, and every
    // marker printed a box where its tab was, with the text against it.
    const chars = [...plan.run.text];
    // §17.3.3.29 — where the run's soft hyphens stood, in UTF-16 units of its
    // text (see `LaidRun.softHyphens`), and where each code point starts in
    // it: a Hebrew word's soft hyphens are places to break it as a Latin
    // word's are. Word breaks `אבגדה|וזחטי|…` at the last one that fits in a
    // `w:bidi` paragraph and in a left-to-right one (our probes shy6–shy8,
    // 17.12), and so does LibreOffice; on this path none was offered, and the
    // whole word went down a line.
    const shy = plan.run.listMarker === true ? [] : (plan.run.softHyphens ?? []);
    const unitAt: Array<number> = [0];
    for (const ch of chars) unitAt.push(unitAt[unitAt.length - 1]! + ch.length);
    // An emoji sequence is drawn whole in the face that draws it (see
    // `withSequences`): each of its characters takes that face.
    const sequenceFaceAt: Array<RunFace | undefined> = [];
    if (plan.faceForSequence) {
      let at = 0;
      for (const unit of emojiUnits(plan.run.text)) {
        const n = [...unit].length;
        const face = n > 1 ? plan.faceForSequence.get(unit) : undefined;
        if (face) for (let k = 0; k < n; k++) sequenceFaceAt[at + k] = face;
        at += n;
      }
    }
    let bufStart = 0;
    let curSpace = false;
    let curLevel = -1;
    let curFace: RunFace = { font: plan.font };
    const flush = (endExclusive: number, tab = false) => {
      if (endExclusive <= bufStart) return;
      const raw = tab ? '' : chars.slice(bufStart, endExclusive).join('');
      const text = plan.run.listMarker === true ? markerText(raw, curFace.font.parsed) : raw;
      const token: TextToken = {
        kind: 'text',
        text,
        isSpace: curSpace,
        ...charColoursOf(plan.charColorsHex, plan.resolvedRun.colorHex, bufStart, endExclusive),
        ...writtenOf(plan.writtenAs, text, bufStart, endExclusive),
        ...(tab ? { tab: true as const } : {}),
        ...(plan.run.href !== undefined ? { href: plan.run.href } : {}),
        ...(plan.run.footnoteRef !== undefined ? { footnoteRef: plan.run.footnoteRef } : {}),
        ...(plan.run.placeId !== undefined ? { placeId: plan.run.placeId } : {}),
        ...((plan.run.footnoteRef !== undefined || plan.run.endnoteRef !== undefined) &&
        plan.run.customMark !== true
          ? { noteMark: true as const }
          : {}),
        ...(plan.run.anchor !== undefined ? { anchor: plan.run.anchor } : {}),
        ...(plan.run.listMarker ? { listMarker: true } : {}),
        ...(plan.run.columnBreak ? { columnBreak: true as const } : {}),
        ...((plan.run.commentRangeRefs?.length ?? 0) > 0 ? { highlight: true } : {}),
        resolvedRun: plan.resolvedRun,
        font: curFace.font,
        ...(curFace.synthetic ? { synthetic: curFace.synthetic } : {}),
        ...(curFace.wordFace !== undefined ? { wordFace: curFace.wordFace } : {}),
        fontSizePt: plan.fontSizePt,
        ...(plan.risePt !== undefined ? { risePt: plan.risePt } : {}),
        ...(plan.raisePt !== undefined ? { raisePt: plan.raisePt } : {}),
        ...(plan.lineSizePt !== undefined ? { lineSizePt: plan.lineSizePt } : {}),
        widthPt: measureRunText(plan, text, curFace, curLevel % 2 === 1),
        bidiLevel: curLevel,
        ...inStretch,
      };
      tokens.push(token);
      if (curSpace) {
        shyBefore = false;
        return;
      }
      if (plan.run.heldHyphen === true) HELD_HYPHENS.add(token);
      // The soft hyphens inside the word, by code point, and one just before it.
      const start = unitAt[bufStart]!;
      const end = unitAt[endExclusive]!;
      const inside = shy
        .filter((at) => at > start && at < end)
        .map((at) => unitAt.indexOf(at, bufStart) - bufStart);
      const before = shyBefore || shy.includes(start);
      if (inside.length > 0 || before) SOFT_HYPHENS.set(token, { inside, before });
      shyBefore = false;
    };
    for (let c = 0; c < chars.length; c++) {
      const ch = chars[c]!;
      const tab = ch === '\t';
      const isSpace = /\s/.test(ch);
      const level = realLevels[realIdx] ?? 0;
      // A tab has no character to draw: it takes the run's own face, the one
      // {@link splitByFace} gives the LTR path's empty tab text (and a leader
      // is filled in it).
      const face = sequenceFaceAt[c] ?? faceOf(plan, tab ? 0 : ch.codePointAt(0)!);
      if (c === bufStart) {
        curSpace = isSpace;
        curLevel = level;
        curFace = face;
      } else if (
        tab ||
        isSpace !== curSpace ||
        level !== curLevel ||
        face.font !== curFace.font ||
        // One face at two widths, as in {@link splitByFace}: a Hebrew word led
        // by an RLM or a quote took their width, not its letters' own.
        (face.synthetic?.widthScale ?? 1) !== (curFace.synthetic?.widthScale ?? 1) ||
        face.wordFace !== curFace.wordFace
      ) {
        flush(c);
        bufStart = c;
        curSpace = isSpace;
        curLevel = level;
        curFace = face;
      }
      if (tab) {
        flush(c + 1, true);
        bufStart = c + 1;
      }
      realIdx++;
    }
    flush(chars.length);
    // …a run that is a soft hyphen and nothing else is one.
    if (shy.includes(plan.run.text.length)) shyBefore = true;
    if (plan.run.pageBreak) tokens.push(pageBreakToken(plan));
  }
  return tokens;
}

/**
 * The paragraph's base direction (UAX #9 P2, P3). Right to left if it says so.
 * Where every paragraph states its direction, one that does not say so runs
 * left to right: Word sets a .docx paragraph without `w:bidi`, or a .doc one
 * without sprmPFBiDi, at the left margin whatever letters it starts with
 * (probes bidi1, dirdoc1). Where none does, its first strong character sets it.
 *
 * @param paragraph The paragraph.
 * @param resolved  Its resolved properties.
 * @param stated    Whether every paragraph states its direction.
 * @returns Its base direction.
 */
function paragraphBaseDirection(
  paragraph: Paragraph,
  resolved: ResolvedParagraphProperties,
  stated: boolean,
): 'ltr' | 'rtl' {
  if (resolved.bidi) return 'rtl';
  // A paragraph that says it runs left to right does, in a flow that states
  // nothing else: a spreadsheet cell read left to right (§18.8.1
  // `readingOrder` 1), a slide paragraph without `rtl` (§21.1.2.2.7).
  if (stated || paragraph.properties.bidi === false) return 'ltr';
  let text = '';
  for (const run of paragraph.runs) {
    // The list marker is synthesised from the numbering definition, not typed
    // by the author: a Hebrew numeral (§17.18.59 `hebrew1`) would otherwise
    // turn a plain English list right-to-left, marker and text and all.
    if (run.listMarker === true) continue;
    if (!run.inlineImage) text += run.text;
    if (text.length > 64) break; // first strong char is near the start
  }
  if (!hasBidiCharacters(text)) return 'ltr';
  return analyzeString(text, 'auto').paragraphLevel === 1 ? 'rtl' : 'ltr';
}

function paragraphMaxWidth(
  p: ResolvedParagraphProperties,
  contentWidth: number,
  firstLine: boolean,
): number {
  const indentLeft = p.indentLeft;
  const indentRight = p.indentRight;
  const firstLineExtra = firstLine ? p.indentFirstLine : 0;
  return Math.max(1, contentWidth - indentLeft - indentRight - firstLineExtra);
}

/**
 * The indent a paragraph's lines START from, and the one they end at.
 *
 * §17.3.1.12 — a `w:bidi` paragraph's lines start on the right. By the time
 * its lines are laid out, {@link layoutParagraph} has turned its indents into
 * sides of the page, so the start is `indentRight` there. Tab stops count
 * from the start, and so do the first-line and hanging indents. Word for Mac
 * wraps its RTL lines only that way (probes in `.git/wip-bidi-indent/`):
 * with an end indent of 100pt and a stop at 200pt, the fourth word after
 * the tab goes down, which a tab measured from the left would have kept.
 */
function lineIndents(p: ResolvedParagraphProperties): { startPt: number; endPt: number } {
  return p.bidi === true
    ? { startPt: p.indentRight, endPt: p.indentLeft }
    : { startPt: p.indentLeft, endPt: p.indentRight };
}

/**
 * Where a laid-out line's box begins, from the left of its column: the left
 * indent, plus the first-line (or hanging) indent on the paragraph's first
 * line when that line starts on the left. A `w:bidi` line starts on the
 * right, so its first-line indent comes off that end
 * ({@link lineIndents}), and its box still begins at the left indent.
 * tdf129659.docx hangs its endnotes 17pt, and the note marks stood 17pt in
 * from the right margin, where Word and LibreOffice set them at the margin.
 */
function lineLeftPt(p: ResolvedParagraphProperties, firstLine: boolean): number {
  return p.indentLeft + (firstLine && p.bidi !== true ? p.indentFirstLine : 0);
}

/**
 * How far along a turned line begins from the edge its reading starts at, in
 * a text box turned `vert` or `vert270` or a table cell turned `tbRl` or
 * `btLr`: its paragraph's start indent, then its share of the slack between
 * the indents, as a level line's. Word for Mac counts both (probes al aB, aC,
 * tA, tB: a right-aligned line indented 36 and 18 pt ends 18 pt short of the
 * far edge, a left one starts 36 pt in), where the indents were dropped and
 * the slack taken along the whole length.
 *
 * @param line   The laid-out line.
 * @param length The length its lines run along, insets or margins taken off.
 * @returns The distance from the start edge to where the line's text begins.
 */
/** One column of a stacked cell (CellProperties.stacked). */
interface StackColumn {
  /** How wide it stands: its deepest slot, times its line spacing. */
  readonly pitchPt: number;
  /** Its characters, top down. */
  readonly slots: ReadonlyArray<StackSlot>;
}

/** One character of a stacked column, upright in a square slot. */
interface StackSlot {
  /** The line that holds it, by its index in the cell's lines. */
  readonly line: number;
  /** How far down the column it stands, from the column's top. */
  readonly topPt: number;
  /** How deep (and wide) its slot is. */
  readonly depthPt: number;
  /** Where its baseline stands, down from the slot's top. */
  readonly baselinePt: number;
}

/**
 * The slot a stacked character stands in: 7/6 of its face's Windows line
 * (`usWinAscent` + `usWinDescent`) deep and as wide, the face's line centred
 * in it. PowerPoint sets Calibri 14 in 19.94 pt slots, Arial 14 in 18.25,
 * Times New Roman 14 in 18.09, Calibri 10 and 28 in 14.24 and 39.88, a W and
 * an i alike (probes i8v, i8w).
 */
function stackedSlot(line: Line): { readonly depthPt: number; readonly baselinePt: number } {
  const t = line.tokens.find((k): k is TextToken => k.kind === 'text' && !k.isSpace);
  if (!t) {
    const depthPt = (line.maxFontSizePt || 12) * 1.2 * (7 / 6);
    return { depthPt, baselinePt: depthPt * 0.8 };
  }
  const face = t.font.parsed;
  const scale = t.fontSizePt / face.unitsPerEm;
  const ascent = face.vmetrics.winAscent * scale;
  const cell = ascent + face.vmetrics.winDescent * scale;
  return { depthPt: cell * (7 / 6), baselinePt: cell / 12 + ascent };
}

/**
 * A stacked cell's one-character lines set in columns (CellProperties.stacked),
 * as PowerPoint sets them (probes i8v, i8w). A column holds `alongPt`; a word
 * that does not fit what is left of it starts the next, and one longer than a
 * column is broken between its characters. A space after a word takes a slot
 * where one is left and hangs past the foot where none is: in a row one slot
 * deep "Stacked text" stands as eleven columns, S t a c k e d t e x t. Each
 * paragraph starts a column of its own, and a column is as wide as its
 * deepest slot times its line spacing (150 % → 1.5 slots).
 *
 * @param lines   The cell's lines, a character each (its trailing spaces with it).
 * @param alongPt How deep a column may run.
 * @returns The columns, and how deep the deepest one's characters run.
 */
function stackColumns(
  lines: ReadonlyArray<Line>,
  alongPt: number,
): { readonly columns: Array<StackColumn>; readonly depthPt: number } {
  const columns: Array<StackColumn> = [];
  let slots: Array<StackSlot> = [];
  let used = 0;
  let pitch = 0;
  let deepest = 0;
  const close = (): void => {
    if (slots.length > 0) columns.push({ pitchPt: pitch, slots });
    slots = [];
    used = 0;
    pitch = 0;
  };
  const fits = (depth: number): boolean => used === 0 || used + depth <= alongPt + 1e-6;
  let word: Array<number> = [];
  const place = (): void => {
    const sized = word.map((i) => ({ i, ...stackedSlot(lines[i]!) }));
    word = [];
    const depth = sized.reduce((sum, s) => sum + s.depthPt, 0);
    if (!fits(depth)) close();
    for (const s of sized) {
      if (!fits(s.depthPt)) close();
      const line = lines[s.i]!;
      slots.push({ line: s.i, topPt: used, depthPt: s.depthPt, baselinePt: s.baselinePt });
      used += s.depthPt;
      deepest = Math.max(deepest, Math.min(used, alongPt));
      pitch = Math.max(pitch, s.depthPt * lineMultiple(line.resolved));
      used += spacesAfter(line) * s.depthPt;
    }
  };
  for (const [i, line] of lines.entries()) {
    if (line.firstLine && i > 0) {
      if (word.length > 0) place();
      close();
    }
    word.push(i);
    if (line.isLastInParagraph || spacesAfter(line) > 0) place();
  }
  if (word.length > 0) place();
  close();
  return { columns, depthPt: deepest };
}

/** The spaces after a line's character: those it holds and those its break dropped. */
function spacesAfter(line: Line): number {
  const held = line.tokens.reduce(
    (n, k) => n + (k.kind === 'text' && k.isSpace ? k.text.length : 0),
    0,
  );
  return held + (line.droppedSpaces ?? 0);
}

/** §17.3.1.33 — how many lines a paragraph's "multiple" spacing asks for. */
function lineMultiple(p: ResolvedParagraphProperties): number {
  if (p.spacingLineRule === 'exact' || p.spacingLineRule === 'atLeast') return 1;
  const lineTwips = Math.round(p.spacingLine * 20);
  return lineTwips > 0 ? lineTwips / 240 : 1;
}

function turnedLineStart(line: Line, length: number): number {
  return (
    lineLeftPt(line.resolved, line.firstLine) +
    alignmentOffset(
      lineAlignment(line),
      line.contentWidthPt,
      paragraphMaxWidth(line.resolved, length, line.firstLine),
    )
  );
}

// UAX #14 class BA — the hyphens a line may break just after. The soft hyphen
// (U+00AD) is not here: it is the hyphenator's own, and shows only when used.
// The non-breaking one (U+2011) is not either.
const HYPHENS = new Set([0x2d, 0x2010, 0x2013, 0x2014]);

// What a break after a typed hyphen costs the total-fit breaker: TeX's
// \exhyphenpenalty, a little dearer than a space. First-fit breaks there as
// readily as at a space, which is what Word does.
const EXPLICIT_HYPHEN_PENALTY = 50;

// The break a typed hyphen offers the breaker: no glyph is added at it, the
// hyphen is already there.
function explicitHyphenBreak(): StreamEntry {
  return {
    item: { type: 'penalty', width: 0, penalty: EXPLICIT_HYPHEN_PENALTY, flagged: true },
    token: null,
  };
}

/**
 * Whether a line may break between two characters for a hyphen: just after
 * one, whatever follows it but another hyphen or dash. Word breaks there between
 * letters ("e-" and "mail"), between digits ("12345-" and "67890"), after an en
 * or an em dash, after one that opens a word (" -" and "1234567890"), before
 * a bracket, a quote, a slash or a stop, and leaves one letter on the next line
 * as readily as five; a run of hyphens breaks after its last, and an em dash
 * after a hyphen stays with it. U+2011 never breaks. (Courier New probes,
 * Word 16 for Mac, in .git/wip-hyphen.)
 */
function hyphenBreakBetween(before: number, after: number): boolean {
  return HYPHENS.has(before) && !HYPHENS.has(after) && !/\p{M}/u.test(String.fromCodePoint(after));
}

// A text token cut after each hyphen a line may break at (see
// hyphenBreakBetween), each piece mapped to the token it is part of: a word
// whose pieces all end up on one line is set as the one token it was.
const HYPHEN_PIECES = new WeakMap<Token, { whole: Token; index: number; count: number }>();

// §17.3.3.29 — where a word's optional hyphens stood (see `LaidRun.softHyphens`):
// before which of its code points, and whether one stood just before it.
// A hyphen Word draws for a U+00AD typed in the text (see `typedSoftHyphen`):
// no line breaks after it.
const HELD_HYPHENS = new WeakSet<Token>();

const SOFT_HYPHENS = new WeakMap<
  TextToken,
  { readonly inside: ReadonlyArray<number>; readonly before: boolean }
>();

/**
 * §17.3.3.29 — the break an optional hyphen offers the breaker: flagged, as a
 * hyphenation point is, and a hyphen in the face of the word before it drawn
 * where the line breaks there, and nowhere else. Word breaks a word at its
 * soft hyphens, at the last one that fits, and draws `-` at the end of the line
 * (our probe shy1, 17.12: twenty `abcdefgh` joined by `w:softHyphen`, in Arial,
 * MS Gothic and BatangChe, broke after the tenth with a hyphen); LibreOffice
 * breaks there too.
 *
 * @param word The word the hyphen would end.
 * @returns The penalty.
 */
function softHyphenBreak(word: TextToken): StreamEntry {
  const width = tokenTextWidth(word, '-');
  return {
    item: { type: 'penalty', width, penalty: HYPHENATION_PENALTY, flagged: true },
    token: null,
    hyphenWidthPt: width,
  };
}

/**
 * §17.3.3.29 — the break a soft hyphen offers under Word's rules
 * ({@link WordBreaking.softHyphenByDirection}). Word leaves the line room for
 * the hyphen only in a word that runs its paragraph's way: Latin without
 * `w:rtl` in a left-to-right paragraph, Hebrew with it in a `w:bidi` one. In
 * any other the line breaks at the last soft hyphen whose part fits without
 * one, and the hyphen is drawn only where it still fits; at Latin without
 * `w:rtl` in a `w:bidi` paragraph it never is. Our probes shy9–shy11 (17.12),
 * Times New Roman 12pt, the measure narrowed by half a point at a time: Latin
 * and `w:bidi` Hebrew in their paragraphs' direction break a part sooner as
 * soon as part and hyphen no longer fit; Hebrew with `w:rtl` in a
 * left-to-right paragraph, Latin with it and Hebrew without it in a `w:bidi`
 * one keep the part for 4pt more, the hyphen's width, and draw none; Latin
 * without `w:rtl` in a `w:bidi` paragraph broke there with 55pt to spare and
 * drew none (shy7). Whatever the run's language, and whether the word is a
 * run of its own or not.
 *
 * @param word         The word the hyphen would end.
 * @param paragraphRtl Whether the paragraph is `w:bidi`.
 * @returns The penalty.
 */
function wordSoftHyphenBreak(word: TextToken, paragraphRtl: boolean): StreamEntry {
  const odd = word.bidiLevel % 2 === 1;
  const rtlRun = word.resolvedRun.rtl === true;
  if (odd === paragraphRtl && rtlRun === paragraphRtl) return softHyphenBreak(word);
  const item: Item = { type: 'penalty', width: 0, penalty: HYPHENATION_PENALTY, flagged: true };
  if (paragraphRtl && !rtlRun && !odd) return { item, token: null };
  return { item, token: null, hyphenWidthPt: tokenTextWidth(word, '-'), hyphenIfRoom: true };
}

/**
 * Text measured as a token's own is (see `measureRunText`): in its face, at the
 * face's squeeze and the run's `w:w`, with the run's character spacing.
 *
 * @param tok  The token the text is part of.
 * @param text The text.
 * @returns Its advance width in points.
 */
function tokenTextWidth(tok: TextToken, text: string): number {
  const base =
    tok.font.measure.textWidthPt(text, tok.fontSizePt) *
    (tok.synthetic?.widthScale ?? 1) *
    (tok.resolvedRun.widthScale ?? 1);
  const extra = tok.resolvedRun.letterSpacingPt;
  return extra === undefined || extra === 0
    ? base
    : base + extra * tok.font.measure.spacingSlots(text);
}

/**
 * A word cut after each hyphen a line may break at (see `hyphenBreakBetween`)
 * and at each of its soft hyphens (see `SOFT_HYPHENS`), each piece with whether
 * the break before it is a soft hyphen's.
 *
 * @param tok The word.
 * @returns The pieces, or `undefined` where it has no such break.
 */
function splitAfterHyphens(tok: TextToken): Array<{ piece: TextToken; soft: boolean }> | undefined {
  if (tok.listMarker || tok.tab || tok.gap || tok.fill !== undefined) return undefined;
  const cps = [...tok.text];
  const soft = new Set(SOFT_HYPHENS.get(tok)?.inside ?? []);
  const cuts: Array<number> = [];
  for (let i = 0; i + 1 < cps.length; i++) {
    if (
      soft.has(i + 1) ||
      hyphenBreakBetween(cps[i]!.codePointAt(0)!, cps[i + 1]!.codePointAt(0)!)
    ) {
      cuts.push(i + 1);
    }
  }
  if (cuts.length === 0) return undefined;
  const pieces: Array<{ piece: TextToken; soft: boolean }> = [];
  let from = 0;
  for (const to of [...cuts, cps.length]) {
    const text = cps.slice(from, to).join('');
    pieces.push({
      piece: tokenPiece(tok, text, from, tokenTextWidth(tok, text)),
      // A typed hyphen right before the soft one is the break already.
      soft: from > 0 && soft.has(from) && !hyphenBreakBetween(cps[from - 1]!.codePointAt(0)!, 0x61),
    });
    from = to;
  }
  pieces.forEach(({ piece }, index) =>
    HYPHEN_PIECES.set(piece, { whole: tok, index, count: pieces.length }),
  );
  return pieces;
}

// The tokens of a line with each word cut at its hyphens set whole again where
// every piece of it is on the line, in order.
function rejoinHyphenPieces(tokens: ReadonlyArray<Token>): Array<Token> {
  const out: Array<Token> = [];
  for (let i = 0; i < tokens.length; i++) {
    const at = HYPHEN_PIECES.get(tokens[i]!);
    let whole = at !== undefined && at.index === 0 && i + at.count <= tokens.length;
    for (let j = 1; whole && j < at!.count; j++) {
      const next = HYPHEN_PIECES.get(tokens[i + j]!);
      whole = next?.whole === at!.whole && next.index === j;
    }
    if (whole) {
      out.push(at!.whole);
      i += at!.count - 1;
    } else out.push(tokens[i]!);
  }
  return out;
}

/** §17.3.3.29 — the optional hyphen, printed only where a line breaks on it. */
const SOFT_HYPHEN = '\u00AD';
// U+3000, the ideographic space: one of the spaces Word sets small in small capitals.
const IDEOGRAPHIC_SPACE = '\u3000';

function tokenizeText(
  text: string,
): Array<{ text: string; isSpace: boolean; tab?: true; at: number }> {
  const out: Array<{ text: string; isSpace: boolean; tab?: true; at: number }> = [];
  if (text.length === 0) return out;
  // §17.3.1.38 — a tab is not whitespace that happens to be wide: it advances
  // to a POSITION, so it gets a token of its own to be measured against the
  // stops from wherever its line puts it.
  const re = /(\t)|(\s+)|(\S+)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    if (m[1] !== undefined) out.push({ text: '', isSpace: true, tab: true, at: m.index });
    else if (m[2] !== undefined) out.push({ text: m[2], isSpace: true, at: m.index });
    else if (m[3] !== undefined) {
      // CJK runs carry no whitespace, so split them into per-ideograph pieces —
      // each becomes its own box and a wrap opportunity opens between them
      // (see paragraphItemStream). A segment with no CJK is returned unchanged,
      // so Latin tokenization stays byte-identical.
      let at = m.index;
      for (const piece of splitCjkSegment(m[3])) {
        out.push({ text: piece, isSpace: false, at });
        at += piece.length;
      }
    }
  }
  return out;
}

// Penalty value for hyphenation breaks — small enough that KP prefers a
// hyphen break over a badly stretched line, but large enough to avoid
// hyphenating when a clean glue break is available.
const HYPHENATION_PENALTY = 50;

// Line-wrap a token stream using Knuth-Plass. With a hyphenator supplied,
// word tokens are split at allowed positions and each split becomes a
// flagged penalty (KP may "buy" a line break here at a small cost). When
// the chosen break lands on a hyphenation penalty, the last token of the
// line gets a trailing "-" so the reader sees the word was hyphenated.
// One entry per Knuth–Plass item: the displayable token it came from (null
// for glue/penalties/sentinels) and, on hyphenation penalties, the hyphen
// width to fold onto the previous fragment when a line breaks here. Replaces
// four parallel arrays (oop-design §4.3, A6).
interface StreamEntry {
  readonly item: Item;
  readonly token: Token | null;
  readonly hyphenWidthPt?: number;
  /**
   * The hyphen is drawn only where the line has room for it: the break left
   * it none (see `wordSoftHyphenBreak`).
   */
  readonly hyphenIfRoom?: true;
  /** The forced break here is a soft line break (`w:br`), not the paragraph's end. */
  readonly softBreak?: boolean;
  /**
   * The token the soft break came from, carrying its run: what a line holding
   * nothing but this break is measured by (see {@link lineFromRange}).
   */
  readonly breakToken?: Token;
  /**
   * A break inside a word no line can hold, cut after each character: usable
   * only on a line that starts at or after this entry, where the word's unit
   * (it and whatever is glued to it since the last break opportunity) opened
   * a line. See {@link withUnitBreaks}.
   */
  readonly unitStart?: number;
}

// Tokens → the Knuth–Plass item stream: spaces become glue, images/math are
// atomic boxes, text optionally splits at hyphenation points with flagged
// penalties, and the paragraph closes with infinite glue + a forced break.
// The last Unicode code point of a string (surrogate-pair aware).
function lastCodePoint(s: string): number {
  const chars = [...s];
  return chars.length > 0 ? chars[chars.length - 1]!.codePointAt(0)! : 0;
}

function paragraphItemStream(
  tokens: ReadonlyArray<Token>,
  hyphenator: Hyphenator | undefined,
  // The widest line this paragraph will be broken to, when there is one, and
  // the narrowest. A word wider than the WIDEST can never be placed, and has to
  // break inside itself — into pieces that fit the NARROWEST, the line they may
  // come to stand on.
  lineWidthsPt?: { readonly widest: number; readonly narrowest: number },
  // Whether a line's spaces may be squeezed to make it fit: only a justified
  // paragraph's are, since only its lines are drawn to the measure (see
  // `computeJustifyExtra`). Offered to a ragged line, the squeeze let the
  // breaker keep a word the line was too short for, and the line, drawn at
  // its natural width, ran past the margin — a Chuvash sentence in Courier New
  // by 13pt where Word broke it a word earlier.
  squeeze = true,
  // Word's rules where they differ from Ream's (see `WordBreaking`): a word no
  // line can hold is cut as soon as it is wider than the line, after as many
  // characters as fit, and a squeezed space gives up a quarter of itself.
  breaking: WordBreaking = NO_WORD_BREAKING,
  // Whether the paragraph is `w:bidi`: what Word's soft hyphens go by (see
  // `wordSoftHyphenBreak`).
  paragraphRtl = false,
): Array<StreamEntry> {
  const cutAnyWord = breaking.cutAnyWord;
  const softBreak = (word: TextToken): StreamEntry =>
    breaking.softHyphenByDirection
      ? wordSoftHyphenBreak(word, paragraphRtl)
      : softHyphenBreak(word);
  const entries: Array<StreamEntry> = [];
  // Last code point of the previous text box, for CJK wrap-opportunity detection;
  // reset at spaces / images / math (a break is already present or not wanted).
  let prevBoxEndCp: number | null = null;
  // Whether the previous item was an inline picture (a break opportunity opens
  // between two of them).
  let prevWasImage = false;
  // One word (or piece of one) of the stream: hyphenated where the hyphenator
  // allows, cut to fit when it is wider than any line, else one box.
  const pushWord = (tok: TextToken): void => {
    // Try hyphenation; if no breaks (or too short), one box covers the whole word.
    const positions = hyphenator ? hyphenator.hyphenate(tok.text) : [];
    if (positions.length === 0) {
      // …unless the word is wider than the line itself, and so can never be
      // placed: a URL has no spaces and no hyphenation points, and one box for
      // it is a line that overflows by however long the URL is. The cell then
      // clips it and everything past the first box width is gone —
      // no_drawing_patriarch.xlsx keeps a catalogue link in every one of its
      // 7 465 rows and lost all of them. Excel, Calc and every browser break
      // such a word between characters; so do we, at the last one that fits.
      // A tenth of headroom, the same the projection gives its own estimates:
      // a word that overruns its box by a hair is drawn and clipped, as it
      // always was. Without it an 11-digit product code in a column measured
      // for the WORKBOOK's font — narrower than the face we draw with — broke
      // across two lines on every one of no_drawing_patriarch.xlsx's 7 465
      // rows.
      // A word with hyphens in it comes here a piece at a time, cut after
      // each (see `splitAfterHyphens`): fdo76316.docx's case number
      // `24F-1422-10/2011`, wider than its cell, breaks after `1422-`, as both
      // references break it, and only a piece wider still is cut between
      // characters.
      // Cut to the widest, the pieces of a 497pt link in fdo81492.docx's
      // bibliography were 448pt for the 451pt first line its hanging indent
      // leaves, and wider than every line after it: none could be placed, and
      // total-fit spilt the whole link past the margin of the first.
      // Word keeps neither the headroom nor the floor `splitToWidth` holds a
      // break to: its faces are the ones we measure with, so a word a hair
      // too wide is too wide, and it cuts after however few characters fit.
      // In F16-narrow-columns.docx's 1 cm column Word sets "1.10 / .12" and
      // "комп / л." where both overran the cell whole (PT-1751).
      // A word glued to the box before it — a tab, a list marker, the end of
      // a word in another run — does not start its line: what it is glued to
      // does, and a piece cut to a whole line ran past the margin by however
      // much that is. 52420.doc's form puts 300 underscores after a tab, and
      // the first 515pt of them ran off the page at 36pt. Word sets the whole
      // unit — from the last break opportunity, a space or the break before a
      // tab — on a line of its own, and breaks it there after as many
      // characters as fit (Courier New probes, .git/wip-widepic): "ab", a tab
      // and 200 x's leave "ab" alone and set the tab and 59 x's on the next
      // line; "yyyyy" and the x's in another run go down together. Only at a
      // paragraph's start does the unit fill the line it is on. So such a word
      // may break after any character, but only on a line its unit opened.
      const widest = lineWidthsPt?.widest ?? 0;
      const glued = entries.length > 0 && entries[entries.length - 1]!.item.type === 'box';
      const chunks =
        widest > 0 && tok.widthPt > (cutAnyWord ? widest + 0.01 : widest * 1.1)
          ? glued
            ? splitToCharacters(tok, lineWidthsPt!.narrowest, cutAnyWord)
            : (splitToWidth(tok, lineWidthsPt!.narrowest, cutAnyWord) ??
              splitToWidth(tok, widest, cutAnyWord))
          : undefined;
      if (chunks) {
        let unitStart = entries.length;
        while (unitStart > 0 && entries[unitStart - 1]!.item.type === 'box') unitStart--;
        chunks.forEach((chunk, ci) => {
          if (ci > 0) {
            entries.push({
              item: { type: 'penalty', width: 0, penalty: 0, flagged: false },
              token: null,
              ...(glued ? { unitStart } : {}),
            });
          }
          entries.push({ item: { type: 'box', width: chunk.widthPt }, token: chunk });
        });
        return;
      }
      entries.push({ item: { type: 'box', width: tok.widthPt }, token: tok });
      return;
    }
    const hyphenWidth = tokenTextWidth(tok, '-');
    let prev = 0;
    for (let pi = 0; pi <= positions.length; pi++) {
      const end = pi < positions.length ? positions[pi]! : tok.text.length;
      const fragText = tok.text.substring(prev, end);
      const fragWidth = tokenTextWidth(tok, fragText);
      const fragTok: Token = {
        kind: 'text',
        text: fragText,
        isSpace: false,
        resolvedRun: tok.resolvedRun,
        font: tok.font,
        fontSizePt: tok.fontSizePt,
        widthPt: fragWidth,
        bidiLevel: tok.bidiLevel,
        ...(tok.bidiStretch !== undefined ? { bidiStretch: tok.bidiStretch } : {}),
        ...(tok.charColorsHex
          ? charColoursOf(
              tok.charColorsHex,
              tok.resolvedRun.colorHex,
              [...tok.text.slice(0, prev)].length,
              [...tok.text.slice(0, end)].length,
            )
          : {}),
      };
      entries.push({ item: { type: 'box', width: fragWidth }, token: fragTok });
      if (pi < positions.length) {
        entries.push({
          item: {
            type: 'penalty',
            width: hyphenWidth,
            penalty: HYPHENATION_PENALTY,
            flagged: true,
          },
          token: null,
          hyphenWidthPt: hyphenWidth,
        });
      }
      prev = end;
    }
  };
  for (const tok of tokens) {
    // §17.3.1.37 — a tab is not a space for a line to end in. Word breaks a
    // line BEFORE a tab, never after it: the tab goes down with what follows
    // it and reaches for its stop again from the start of the next line. In
    // Word for Mac, "aa", a tab to a stop at 200pt and a word too long to
    // follow it there leave "aa" alone on its line and set the word at 200pt on
    // the next; two tabs in a row part between them. So a tab is a box, as wide
    // as {@link tabbedLineWidth} finds it on whichever line it lands, with the
    // break in front of it — though not between a list marker and its tab.
    if (tok.kind === 'text' && tok.tab === true) {
      if (entries[entries.length - 1]?.item.type === 'box' && tok.listMarker !== true) {
        entries.push({
          item: { type: 'penalty', width: 0, penalty: 0, flagged: false },
          token: null,
        });
      }
      entries.push({ item: { type: 'box', width: 0 }, token: tok });
      prevBoxEndCp = null;
      prevWasImage = false;
      continue;
    }
    // §17.3.3.1 `<w:br/>` — a soft line break, which the reader carries as a
    // newline inside the run's text. Left to the whitespace path it became
    // glue, and the line builder drew the glue's own characters: a newline has
    // no glyph, so each break printed as a replacement box. 60329.docx puts 85
    // of them inside its table cells and every paragraph in there ran on with
    // a pair of them mid-sentence. The pair below — stretchy glue, then a
    // forced penalty — is the same one that ends a paragraph.
    const breaks = tok.isSpace ? (tok.text.match(/\r\n|[\r\n]/gu)?.length ?? 0) : 0;
    if (breaks > 0) {
      // One break per newline, so the two the author typed leave the blank
      // line between paragraphs that they asked for.
      for (let i = 0; i < breaks; i++) {
        entries.push({ item: { type: 'glue', width: 0, stretch: 1e6, shrink: 0 }, token: null });
        entries.push({
          item: { type: 'penalty', width: 0, penalty: FORCED_BREAK, flagged: false },
          token: null,
          softBreak: true,
          breakToken: tok,
        });
      }
      prevBoxEndCp = null;
      continue;
    }
    if (tok.isSpace || tok.kind === 'image' || tok.kind === 'math') {
      // A line may break BEFORE an inline picture: it is a character of its
      // own, and text with a picture stuck to it is not one long word. Without
      // the opportunity, VariousPictures.docx's five pictures were one
      // unbreakable box 739pt wide on a 468pt line, and the two we could draw
      // ran off the right edge of the paper; fdo82123.docx writes "Test file"
      // against a 102pt picture in a 135pt cell and we broke the WORDS apart
      // to keep the picture with "file", where Word and LibreOffice break
      // between the text and the picture.
      if (tok.kind === 'image' && (prevWasImage || prevBoxEndCp !== null)) {
        entries.push({
          item: { type: 'penalty', width: 0, penalty: 0, flagged: false },
          token: null,
        });
      }
      prevWasImage = tok.kind === 'image';
      // Spaces are glue; images and math boxes are atomic (un-hyphenatable) boxes.
      entries.push({
        item: tok.isSpace
          ? {
              type: 'glue',
              width: tok.widthPt,
              stretch: tok.widthPt * 0.6,
              // A tab is a box, above, so Word squeezes only the spaces
              // between words.
              shrink: !squeeze
                ? 0
                : breaking.shrinkJustified
                  ? tok.widthPt * WORD_SPACE_SHRINK
                  : tok.widthPt * GLUE_SHRINK_RATIO,
            }
          : { type: 'box', width: tok.widthPt },
        token: tok,
      });
      prevBoxEndCp = null;
      continue;
    }
    // Text non-space token. A CJK wrap opportunity opens before it when a wide
    // ideograph sits on either side of the boundary (core/line-breaker/cjk) —
    // mark it with a zero-width, zero-cost penalty. `cjkBreakBetween` is false for
    // non-CJK boundaries, so Latin item streams stay byte-identical.
    const startCp = tok.text.codePointAt(0) ?? 0;
    // …and AFTER one, for the same reason.
    if (prevWasImage || (prevBoxEndCp !== null && cjkBreakBetween(prevBoxEndCp, startCp))) {
      entries.push({
        item: { type: 'penalty', width: 0, penalty: 0, flagged: false },
        token: null,
      });
    } else if (prevBoxEndCp !== null && hyphenBreakBetween(prevBoxEndCp, startCp)) {
      // A hyphen that ends one run and a letter that opens the next are a
      // break as much as the two inside one word are.
      entries.push(explicitHyphenBreak());
    } else if (SOFT_HYPHENS.get(tok)?.before === true) {
      // …and so is a soft hyphen between them.
      const last = entries[entries.length - 1];
      if (last?.item.type === 'box' && last.token?.kind === 'text') {
        entries.push(softBreak(last.token));
      }
    }
    prevWasImage = false;
    // A drawn U+00AD typed in the text holds the line as U+2011 does.
    prevBoxEndCp = HELD_HYPHENS.has(tok) ? 0x2011 : lastCodePoint(tok.text);
    // A typed hyphen is a place to break the line (UAX #14 BA), wherever the
    // word stands: as one box, `e-mail@example.test` went down a line whole in
    // F10-word-images.doc where Word and LibreOffice set `e-` at the end of
    // the line above. Each piece is hyphenated, or cut to fit, on its own.
    const pieces = splitAfterHyphens(tok);
    if (pieces) {
      pieces.forEach(({ piece, soft }, pi) => {
        if (pi > 0) entries.push(soft ? softBreak(pieces[pi - 1]!.piece) : explicitHyphenBreak());
        pushWord(piece);
      });
      continue;
    }
    pushWord(tok);
  }
  if (lineWidthsPt !== undefined && lineWidthsPt.widest > 0) {
    entries.splice(0, entries.length, ...withWideUnitsCut(entries, lineWidthsPt, cutAnyWord));
  }

  // Final glue + forced penalty — same convention as before.
  entries.push({ item: { type: 'glue', width: 0, stretch: 1e6, shrink: 0 }, token: null });
  entries.push({
    item: { type: 'penalty', width: 0, penalty: FORCED_BREAK, flagged: false },
    token: null,
  });
  return entries;
}

/**
 * The automatic tab stops' interval when a document names none: §17.15.1.25
 * reads an absent `w:defaultTabStop` as 720 twips, half an inch. A document
 * that names one is laid on its own (see {@link ResolvedParagraphProperties.defaultTabStopPt}).
 */
const DEFAULT_TAB_STOP_PT = 36;

const TAB_LEADER_CHARS: ReadonlyMap<string, string> = new Map([
  ['dot', '.'],
  ['hyphen', '-'],
  ['underscore', '_'],
  ['middleDot', '\u00b7'],
]);

/**
 * Give each tab on a line the width that carries it to its stop, and the
 * leader that fills the way there.
 *
 * §17.3.1.37 — a tab advances to a POSITION, not by a fixed amount, and where
 * that position is depends on how far the line has already run. Measured as
 * ordinary whitespace it collapsed to a space: the page numbers of
 * FDO77715.docx's index sat against their titles with no dot leader between,
 * and its header ran its left and right halves together on one line.
 *
 * A `right`, `center` or `decimal` stop positions the text AFTER the tab, so
 * each is resolved against the segment that follows it.
 *
 * The tabs are settled one after another, each from where the one before it
 * left the pen, and a stop is passed once the pen has reached it.
 *
 * @param tokens   The line's tokens, replaced in place.
 * @param resolved The paragraph's resolved properties: the stops and indents.
 * @param isFirst  Whether this is the paragraph's first line.
 * @param availableWidthPt The line's width, from where it starts.
 */
function resolveTabs(
  tokens: Array<Token>,
  resolved: ResolvedParagraphProperties,
  isFirst: boolean,
  availableWidthPt: number,
): void {
  let x = lineIndents(resolved).startPt + (isFirst ? resolved.indentFirstLine : 0);
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (!tok) continue;
    if (!(tok.kind === 'text' && tok.tab === true)) {
      x += tok.widthPt;
      continue;
    }
    // The run of tokens up to the next tab: what this stop has to place. It is
    // aligned by its INK — the spaces at its end hang past the stop. Word ends
    // "XY" and two spaces at a right stop with the Y, and centres the "XY" on
    // a centre stop; leading spaces count (Courier New probes in
    // .git/wip-br-tabs; LibreOffice counts the trailing ones as well).
    let segment = 0;
    let ink = 0;
    let decimalAt: number | undefined;
    for (let j = i + 1; j < tokens.length; j++) {
      const next = tokens[j]!;
      if (next.kind === 'text' && next.tab === true) break;
      if (decimalAt === undefined && next.kind === 'text') {
        const dot = next.text.indexOf('.');
        if (dot >= 0) {
          decimalAt =
            segment + next.font.measure.textWidthPt(next.text.slice(0, dot), next.fontSizePt);
        }
      }
      segment += next.widthPt;
      if (!next.isSpace) ink = segment;
    }
    const { widthPt, stop } = tabAdvance(resolved, isFirst, availableWidthPt, x, ink, decimalAt);
    const leaderChar = stop?.leader === undefined ? undefined : TAB_LEADER_CHARS.get(stop.leader);
    const text = leaderChar === undefined ? '' : fillLeader(tok, leaderChar, widthPt);
    tokens[i] = { ...tok, widthPt, text };
    x += widthPt;
  }
}

/**
 * How far one tab carries its line: to the first stop past where it stands,
 * or, for a right, centre or decimal stop, to wherever that puts the text
 * after it against the stop. {@link resolveTabs} gives a laid-out line's tabs
 * these widths, and {@link tabbedLineWidth} gives the breaker the same ones
 * while it is still choosing the line.
 *
 * @param resolved         The paragraph's resolved properties: the stops, indents and grid.
 * @param isFirst          Whether this is the paragraph's first line.
 * @param availableWidthPt The line's width.
 * @param x                Where the tab stands, from the margin its line starts at
 *                         ({@link lineIndents}: the right one in a `w:bidi` paragraph).
 * @param ink              How wide the text after it is, up to the next tab or
 *                         the line's end, to the end of its ink: the spaces it
 *                         ends in hang past the stop.
 * @param decimalAt        How far into that text its first `.` stands, when it has one.
 * @returns The tab's width; the stop it reaches for, when it is one of the
 *          paragraph's own; whether the line reaches it at all — a left stop
 *          past the end of the column is one it never does; and how far, from
 *          that same margin, the line may run once the tab is on it.
 */
function tabAdvance(
  resolved: ResolvedParagraphProperties,
  isFirst: boolean,
  availableWidthPt: number,
  x: number,
  ink: number,
  decimalAt: number | undefined,
): { widthPt: number; stop: TabStop | undefined; reaches: boolean; runsToPt: number } {
  const stopAt = (sp: TabStop): number => tabStopAt(sp, availableWidthPt);
  const stop = resolved.tabs.find((sp) => stopAt(sp) > x + 0.01);
  // A hanging indent is itself a tab stop (§17.3.1.12): the first line starts
  // out at the negative offset and the tab after the marker brings the text
  // back to the body indent. dont-add-new-styles.docx numbers three levels
  // that way — `w:ind w:left="360" w:hanging="360"` and no stop of its own —
  // and sending the tab to the default half-inch grid instead put every
  // caption 18pt past where Word and LibreOffice place it.
  const { startPt, endPt } = lineIndents(resolved);
  const hangingStop =
    isFirst && resolved.indentFirstLine < 0 && startPt > x + 0.01 ? startPt : undefined;
  const explicitAt = stop ? stopAt(stop) : undefined;
  // §17.15.1.25 — past every stop of its own, a tab falls to the document's
  // automatic grid, counted from the text margin, not the indent. Word lays
  // a 708-twip grid at 35.4pt steps (ten tabs end at 354pt where a 720-twip
  // one ends at 360), and twelve tabs and 42pt of Courier fit a 468pt line
  // on it where at 36pt they wrap; LibreOffice agrees. A grid of zero is no
  // grid: there both give a tab no width at all.
  const grid = resolved.defaultTabStopPt ?? DEFAULT_TAB_STOP_PT;
  const gridAt = grid > 0 ? (Math.floor(x / grid) + 1) * grid : x;
  const position =
    explicitAt !== undefined && (hangingStop === undefined || explicitAt <= hangingStop)
      ? explicitAt
      : (hangingStop ?? gridAt);
  const alignment = stop?.alignment ?? 'left';
  const lineEnd = startPt + (isFirst ? resolved.indentFirstLine : 0) + availableWidthPt;
  // Where the column ends: the end indent keeps the line short of it, and a
  // stop of the paragraph's own may still be set beyond the indent.
  const columnEnd = lineEnd + Math.max(0, endPt);
  const own = stop !== undefined && position === explicitAt;
  // Where a stop lies past the end of the line, as Word for Mac sets it. One
  // of the paragraph's own that still lies within the column is a position
  // like any other: tdf156078.docx and n793998.docx set a right stop past a
  // right indent, and Word puts the text at the stop, and lets the line run on
  // to the margin after it. Past the margin, a right, centre or decimal stop
  // ends its text at the line's end — a header's right stop set for a wider
  // page is common — and a left one is out of reach, as is a stop of the
  // default grid past the indent: the tab moves down to the next line, and
  // where it opens a line it advances nothing (Word leaves it alone there and
  // starts the text on the line after).
  const within = position <= (own ? columnEnd : lineEnd) + 0.01;
  const runsToPt = within && position > lineEnd + 0.01 ? columnEnd : lineEnd;
  if (alignment === 'left') {
    return { widthPt: within ? Math.max(0, position - x) : 0, stop, reaches: within, runsToPt };
  }
  // A right/centre/decimal stop with nothing to place before the next tab
  // still takes the pen to it, and the next tab goes on from there to the
  // stop after it, as a left stop and the default grid do (each of
  // fdo79915.docx's six tabs advances one stop of the grid). Issue #146: a
  // footer's text, two tabs and a PAGE field against a centre stop at 8222
  // and a right one at 9356 twips — Word and LibreOffice end the number at
  // the right stop. Handing the centre stop on to the second tab instead
  // centred the number on it, 57pt short. Measured in Word for every kind:
  // centre, right or decimal and then right, centre or left, at the line's
  // start and mid-line, in RTL paragraphs too, and past the last stop the
  // next tab takes the default grid. Where the next tab has no stop left on
  // the line, Word moves it down a line and sets what follows it against
  // the stop from there — "ab" and two tabs against one right stop at the
  // margin end "XYZ" at the margin on the line below — and so does the
  // breaker: that tab does not reach ({@link tabbedLineWidth}).
  let target = lineEnd - ink;
  if (within) {
    if (alignment === 'right') target = position - ink;
    else if (alignment === 'center') target = position - ink / 2;
    else target = position - (decimalAt ?? ink);
  }
  return { widthPt: Math.max(0, target - x), stop, reaches: true, runsToPt };
}

/**
 * Where a tab stop stands, from the text margin. §17.3.3.23 — an absolute
 * position tab has no distance of its own: it reaches for the middle or the
 * far side of the column, wherever those fall.
 *
 * @param sp               The stop.
 * @param availableWidthPt The line's width.
 * @returns Its position, in points.
 */
function tabStopAt(sp: TabStop, availableWidthPt: number): number {
  if (sp.relativeTo === 'center') return availableWidthPt / 2;
  if (sp.relativeTo === 'right') return availableWidthPt;
  return sp.positionPt;
}

/**
 * As many leader characters as fit the gap, measured as the tab's own font
 * draws them: at its squeeze or stretch and the run's, each with the run's
 * letter spacing. Counted at the face's bare width, a stretched face's dots
 * (Lucida Sans Unicode's Arimo, a tenth wider) ran on past the page number.
 */
function fillLeader(tab: TextToken, leader: string, widthPt: number): string {
  const unit =
    tab.font.measure.textWidthPt(leader, tab.fontSizePt) *
      (tab.synthetic?.widthScale ?? 1) *
      (tab.resolvedRun.widthScale ?? 1) +
    [...leader].length * (tab.resolvedRun.letterSpacingPt ?? 0);
  if (!(unit > 0)) return '';
  return leader.repeat(Math.max(0, Math.floor(widthPt / unit)));
}

/**
 * Cut an unbreakable word into the widest pieces that fit `widthPt`, measured
 * with the token's own font. Each piece keeps the run's formatting, so the line
 * builder reassembles them exactly as it does hyphenation fragments.
 *
 * @param tok      The text token.
 * @param widthPt  The line width to fit each piece into.
 * @param anyCount Word's way: a piece is as many characters as fit, one at
 *                 the least, with no floor of {@link MIN_SPLIT_CHARS}.
 * @returns The pieces in order, or undefined when even one character overruns
 *          (nothing can be gained by splitting then).
 */
function splitToWidth(tok: Token, widthPt: number, anyCount = false): Array<Token> | undefined {
  if (tok.kind !== 'text') return undefined;
  const chars = [...tok.text];
  // A break that leaves two or three characters to the line is not a line
  // break, it is shredding — and a box that narrow is usually a width nobody
  // meant (a nested table's cell measured before its own grid is known). Below
  // that, the word keeps its shape and overflows, as it did before. Word has
  // no such floor: a cell 17.6pt wide takes "1.10" of "1.10.12", and one
  // narrower than a character takes a character a line.
  if (!anyCount && tokenTextWidth(tok, chars.slice(0, MIN_SPLIT_CHARS).join('')) > widthPt) {
    return undefined;
  }
  const out: Array<Token> = [];
  let start = 0;
  while (start < chars.length) {
    let end = start + 1;
    let text = chars[start]!;
    let width = tokenTextWidth(tok, text);
    if (width > widthPt && start === 0 && chars.length === 1) return undefined;
    while (end < chars.length) {
      const next = text + chars[end]!;
      const nextWidth = tokenTextWidth(tok, next);
      if (nextWidth > widthPt) break;
      text = next;
      width = nextWidth;
      end++;
    }
    out.push(tokenPiece(tok, text, start, width));
    start = end;
  }
  return out.length > 1 ? out : undefined;
}

/**
 * Cut an unbreakable word into its characters, for a line breaker to break
 * after any one of them. A mark, a joiner or a variation selector stays with
 * the character before it.
 *
 * @param tok      The text token.
 * @param widthPt  The narrowest line the word may be set on.
 * @param anyCount Word's way: no floor of {@link MIN_SPLIT_CHARS} characters.
 * @returns The pieces in order, or undefined when the word stays whole: a
 *          single character, or (not Word's way) a line narrower than the
 *          floor's worth of them.
 */
function splitToCharacters(
  tok: Token,
  widthPt: number,
  anyCount: boolean,
): Array<Token> | undefined {
  if (tok.kind !== 'text') return undefined;
  const clusters: Array<string> = [];
  // An emoji sequence is never cut: it is one picture.
  for (const ch of emojiUnits(tok.text)) {
    if (clusters.length > 0 && clingsToPrevious(ch)) {
      clusters[clusters.length - 1] += ch;
    } else {
      clusters.push(ch);
    }
  }
  if (clusters.length < 2) return undefined;
  if (!anyCount && tokenTextWidth(tok, clusters.slice(0, MIN_SPLIT_CHARS).join('')) > widthPt) {
    return undefined;
  }
  let from = 0;
  return clusters.map((text) => {
    const piece = tokenPiece(tok, text, from, tokenTextWidth(tok, text));
    from += [...text].length;
    return piece;
  });
}

/**
 * A unit no line can hold that is made of more than one box: cut it after each
 * character, and let a line its unit opened break there.
 *
 * A unit is everything since the last break opportunity. When one word in it is
 * too wide, {@link paragraphItemStream} cuts that word; a unit of many narrow
 * boxes, none too wide alone, stayed whole and ran past the margin. e22's 80
 * endnote references glued to "30." ran on to x 612 on a page whose text ends
 * at 540. Word for Mac breaks such a unit the way it breaks one long word: it
 * goes to a line of its own and fills it, a reference mark a character that is
 * never cut ("Line" alone, then "30." and the marks to xlvii, then xlviii to
 * lxxx; 120 footnote marks after "word" as 1–61, 62–113 and 114–120). A unit
 * that fits a line still goes down whole: "word" and ten marks too wide for
 * the end of their line leave none behind.
 *
 * Too wide is what it is for one word: under Word's rules wider than the line,
 * under Ream's a tenth wider, and long enough to leave {@link MIN_SPLIT_CHARS}
 * on each side of a cut (see {@link paragraphItemStream}). A shape's "2Tc" with
 * its subscript in a run of its own stays whole in a box a hair narrower than
 * it, as one word of three letters does.
 *
 * @param entries      The paragraph's item stream, without its closing pair.
 * @param lineWidthsPt The widest line the paragraph may be set on, and the
 *                     narrowest.
 * @param cutAnyWord   Word's rules: no headroom, and no floor under a cut.
 * @returns The stream with each such unit cut.
 */
function withWideUnitsCut(
  entries: ReadonlyArray<StreamEntry>,
  lineWidthsPt: { readonly widest: number; readonly narrowest: number },
  cutAnyWord: boolean,
): Array<StreamEntry> {
  const limit = cutAnyWord ? lineWidthsPt.widest + 0.01 : lineWidthsPt.widest * 1.1;
  const inUnit = (e: StreamEntry): boolean => e.item.type === 'box' || e.unitStart !== undefined;
  const out: Array<StreamEntry> = [];
  for (let i = 0; i < entries.length; ) {
    let j = i;
    let width = 0;
    let boxes = 0;
    let chars = 0;
    while (j < entries.length && inUnit(entries[j]!)) {
      const { item, token } = entries[j]!;
      if (item.type === 'box') {
        width += item.width;
        boxes++;
        chars += token?.kind === 'text' && token.noteMark !== true ? [...token.text].length : 1;
      }
      j++;
    }
    if (j === i) {
      out.push(entries[i]!);
      i++;
      continue;
    }
    const start = out.length;
    if (boxes < 2 || width <= limit || (!cutAnyWord && chars < 2 * MIN_SPLIT_CHARS)) {
      for (let k = i; k < j; k++) {
        const e = entries[k]!;
        out.push(e.unitStart === undefined ? e : { ...e, unitStart: start });
      }
      i = j;
      continue;
    }
    for (let k = i; k < j; k++) {
      const e = entries[k]!;
      if (e.item.type !== 'box') {
        out.push({ ...e, unitStart: start });
        continue;
      }
      const tok = e.token;
      const pieces =
        tok?.kind === 'text' && tok.tab !== true && tok.noteMark !== true
          ? (splitToCharacters(tok, lineWidthsPt.narrowest, cutAnyWord) ?? [tok])
          : [tok];
      for (const piece of pieces) {
        const before = out[out.length - 1];
        const cling =
          piece?.kind === 'text' &&
          (clingsToPrevious([...piece.text][0] ?? '') ||
            (piece.tab === true && piece.listMarker === true));
        if (out.length > start && before?.item.type === 'box' && !cling) {
          out.push({
            item: { type: 'penalty', width: 0, penalty: 0, flagged: false },
            token: null,
            unitStart: start,
          });
        }
        out.push(
          piece === tok ? e : { item: { type: 'box', width: piece!.widthPt }, token: piece! },
        );
      }
    }
    i = j;
  }
  return out;
}

/** A mark, a zero-width (non-)joiner or a variation selector: no break before it. */
function clingsToPrevious(ch: string): boolean {
  const cp = ch.codePointAt(0) ?? 0;
  return cp === 0x200c || cp === 0x200d || (cp >= 0xfe00 && cp <= 0xfe0f) || /\p{M}/u.test(ch);
}

/** The fewest characters a mid-word break may leave on a line. */
const MIN_SPLIT_CHARS = 6;

/**
 * The entries of the break range [start, breakIdx) a line is made of, with its
 * edges trimmed.
 *
 * Leading nulls go, and on a CONTINUATION line the spaces the break left
 * there. On the first line they are the author's: 45540_classic_Header.xlsx
 * indents a footnote's continuation by writing four spaces into the cell
 * (`<t xml:space="preserve">    in September…`), and dropping them put the text
 * flush against the column edge. A tab that opens a continuation line stays:
 * the break went in front of it, and it reaches for its stop from there — Word
 * sets the words after a tab that follows a `w:br` at the first stop.
 *
 * Trailing nulls and spaces go — except a space that paints. Whitespace is
 * dropped at a line end because it is invisible, and an underlined or struck
 * space is not: Excel and LibreOffice both rule right across the run of them
 * that a header pads its region with (tdf171828.xlsx underlines its title and
 * the 130 spaces after it, which is where the rule across the page comes from).
 *
 * @param entries          The paragraph's item stream.
 * @param start            The first entry of the range.
 * @param breakIdx         The entry the line breaks at, which it does not hold.
 * @param isFirst          Whether this is the paragraph's first line.
 * @param keepTrailingTabs Keep a tab at the line's end: it still has to reach its
 *                         stop on this line, for the breaker to know whether it can.
 * @returns The trimmed range, `[st, et)`.
 */
function lineSpan(
  entries: ReadonlyArray<StreamEntry>,
  start: number,
  breakIdx: number,
  isFirst: boolean,
  keepTrailingTabs = false,
): [number, number] {
  const isTab = (t: Token | null): boolean => t?.kind === 'text' && t.tab === true;
  let st = start;
  let et = breakIdx;
  while (st < et) {
    const t = entries[st]!.token;
    if (!(t === null || (!isFirst && t.isSpace && !isTab(t)))) break;
    st++;
  }
  const paints = (t: Token): boolean =>
    t.kind === 'text' && (t.resolvedRun.underline !== 'none' || t.resolvedRun.strike);
  while (et > st) {
    const t = entries[et - 1]!.token;
    if (!(t === null || (t.isSpace && !paints(t) && !(keepTrailingTabs && isTab(t))))) break;
    et--;
  }
  return [st, et];
}

// Rebuild one Line from the chosen break range [start, breakIdx): trim
// edge spaces/sentinels, fold the hyphen glyph when the break sits on a
// hyphenation penalty, and aggregate the line metrics.
function lineFromRange(
  entries: ReadonlyArray<StreamEntry>,
  start: number,
  breakIdx: number,
  availableWidthPt: number,
  isFirst: boolean,
  resolved: ResolvedParagraphProperties,
  leading: LineLeading,
  allowEmpty = false,
  // Whether a line a soft break leaves empty is measured by that break's run
  // (Word's way, see below) rather than by a default size.
  emptyByBreak = false,
): Line | null {
  const [st, et] = lineSpan(entries, start, breakIdx, isFirst);
  // An empty range is a line with nothing on it. In the MIDDLE of a paragraph
  // it is the blank line two `<w:br/>` in a row ask for, and dropping it ran
  // the paragraphs of 60329.docx's table cells together. At the end it is what
  // follows the last forced break: nothing at all when that break is the
  // paragraph's own, and the line its mark stands on when it is a `w:br` —
  // which `wrap` sets in the mark's size.
  if (st >= et && !allowEmpty) return null;

  const pieces: Array<Token> = [];
  for (let i = st; i < et; i++) {
    const ft = entries[i]!.token;
    if (ft) pieces.push(ft);
  }
  const lineTokens = rejoinHyphenPieces(pieces);

  resolveTabs(lineTokens, resolved, isFirst, availableWidthPt);

  // If the chosen break is at a hyphenation penalty, fold the hyphen glyph
  // onto the last text token of the line — where the break left it no room,
  // only if the line has some.
  const hyphenAt = entries[breakIdx];
  const hyphenWidth = hyphenAt?.hyphenWidthPt;
  if (
    hyphenWidth !== undefined &&
    (hyphenAt?.hyphenIfRoom !== true ||
      lineTokens.reduce((w, t) => w + t.widthPt, 0) + hyphenWidth <= availableWidthPt + 1e-6)
  ) {
    const lastIdx = lineTokens.length - 1;
    const last = lineTokens[lastIdx];
    if (last && last.kind === 'text') {
      lineTokens[lastIdx] = {
        ...last,
        text: last.text + '-',
        widthPt: last.widthPt + hyphenWidth,
      };
    }
  }

  const tokenLineSize = (t: Token): number =>
    t.kind === 'text' ? (t.lineSizePt ?? t.fontSizePt) : t.kind === 'image' ? t.heightPt : 0;
  let contentWidth = 0;
  let maxSize = 0;
  let mathAscent = 0;
  let mathDescent = 0;
  // §17.3.1.33 — where the model reads the faces, the line stands as tall as
  // the tallest ascent on it (with the gap its face sets above the text) and
  // the deepest descent, each taken on its own: Word sets 11pt Verdana beside
  // Courier New 14.36pt apart, Verdana's ascent over Courier's descent. The
  // paragraph mark is not on it: 6pt Times New Roman lines stand 6.90pt apart
  // in Word under a 6pt mark and a 20pt one alike (only a line with nothing on
  // it stands on the mark's, see emptyLine).
  const useMetric = leading.model !== 'flat';
  let textAscent = 0;
  let textDescent = 0;
  // A list marker adds its ascent and nothing below: Word stands a 20pt
  // Courier New bullet over 11pt Calibri 19.59pt apart, the bullet's ascent
  // over the text's descent.
  let markerAscent = 0;
  let markerDescent = 0;
  // A picture stands on the baseline and reaches as high as it is.
  let pictureHeight = 0;
  // §17.3.1.33 — a line stands as tall as what PRINTS on it. Word measures the
  // spaces of a line at the size of its text, not their own: tdf117988.docx
  // says so in its own words — "The height of 72pt spaces is ignored?" — and
  // sets a line of 9pt words between 72pt spaces, which we drew 72pt tall and
  // spilled onto a second page. A line that is NOTHING but spaces keeps its
  // own size: there is nothing else to measure it by.
  //
  // §17.3.3.1 — and a line with nothing on it at all stands as tall as the
  // `w:br` that ends it, though that break counts for nothing beside text. In
  // Word a paragraph of one 22pt `w:br` and a 12pt mark is a 24.5pt line over
  // a 13.45pt one; "P17", a 12pt break and a 24pt one stand 13.45, 27.2 and
  // 13.45pt tall; and a 24pt break after 12pt text leaves that line 12pt
  // (Courier New, probes in .git/wip-br-tabs). Measured at a default 12pt
  // instead, every such line came out 14.4pt whatever the text around it.
  //
  // Word's spaces are the space, the en, em and four-per-em spaces and the
  // ideographic space. Every other blank stands on its line as a character
  // does, at its own size: a 72pt no-break space lifts a line of 12pt Arial
  // to 82.8pt (see WORD_LINE_BLANKS). PowerPoint's lines are not measured.
  const sizer = emptyByBreak && lineTokens.length === 0 ? entries[breakIdx]?.breakToken : undefined;
  const measured = sizer ? [sizer] : lineTokens;
  const blank = (t: Token): boolean =>
    t.isSpace &&
    !(
      leading.blanksStand === true &&
      [...t.text].some((ch) => WORD_LINE_BLANKS.has(ch.codePointAt(0)!))
    );
  const prints = measured.some((t) => !blank(t));
  const isMarker = (t: Token): boolean => t.kind === 'text' && t.listMarker === true;
  const markerLess =
    leading.markerStands === false && measured.some((t) => !isMarker(t) && !blank(t));
  for (const t of measured) {
    if (t !== sizer) contentWidth += t.widthPt;
    if (prints && blank(t)) continue;
    const sz = markerLess && isMarker(t) ? 0 : tokenLineSize(t);
    if (sz > maxSize) maxSize = sz;
    if (t.kind === 'math') {
      mathAscent = Math.max(mathAscent, t.ascentPt);
      mathDescent = Math.max(mathDescent, t.descentPt);
    } else if (useMetric && t.kind === 'text') {
      // A character Word draws in Cambria Math stands on Cambria Math's line,
      // not on the run's family's, nor on its stand-in's, a third taller; an
      // emoji arrow on Apple Color Emoji's, or, where the run's face draws it
      // itself, on that face's (Menlo's), whatever face Ream draws it in.
      const word = leading.model === 'word';
      const chosen: WordFamily =
        word && t.wordFace !== undefined
          ? { family: t.wordFace, ruled: t.wordFace !== WORD_EMOJI_FACE }
          : word &&
              ((leading.mathFace?.(t.font.parsed) === true && !wordOwnArrowToken(t)) ||
                wordMathArrowToken(t, leading))
            ? { family: WORD_MATH_FACE, ruled: false }
            : wordFamilyOf(t, leading.ownFace);
      const { family } = chosen;
      const own = family !== undefined && leading.ownFace?.(family, t.font.parsed) === true;
      const { bold, italic } = t.resolvedRun;
      const m = fontLeadingPt(
        t.font.parsed,
        t.lineSizePt ?? t.fontSizePt,
        leading.model,
        family,
        own,
        bold,
        italic,
        family === undefined ||
          chosen.ruled ||
          leading.drawsFamily?.(family, t.font.parsed, bold, italic) !== false,
      );
      // §17.3.2.24 — raised text reaches that much higher, lowered text
      // that much lower, and the line with it.
      const lift = t.raisePt ?? 0;
      const above = m.ascentPt + m.lineGapPt + Math.max(0, lift);
      const below = m.descentPt + Math.max(0, -lift);
      if (t.listMarker === true) {
        markerAscent = Math.max(markerAscent, above);
        markerDescent = Math.max(markerDescent, below);
      } else {
        textAscent = Math.max(textAscent, above);
        textDescent = Math.max(textDescent, below);
      }
    } else if (useMetric && t.kind === 'image') {
      pictureHeight = Math.max(pictureHeight, t.heightPt);
    }
  }
  // A line of nothing but a marker is measured by it whole.
  const hasText = textAscent + textDescent > 0;
  const ascent = Math.max(textAscent, markerAscent);
  const descent = hasText ? textDescent : markerDescent;
  // …and one of nothing but a picture is exactly as tall as the picture: Word
  // stands a 30pt picture alone on its line 29.97pt from the next, with no
  // descent under it. What a spacing of more lines adds to it is the
  // paragraph mark's.
  const hasMetric = useMetric && ascent + descent + pictureHeight > 0;
  const textLine = ascent + descent > 0 ? ascent + descent : leading.markLinePt;
  return {
    tokens: lineTokens,
    contentWidthPt: contentWidth,
    maxFontSizePt: maxSize,
    availableWidthPt,
    firstLine: isFirst,
    resolved,
    isLastInParagraph: false,
    mathAscentPt: mathAscent,
    mathDescentPt: mathDescent,
    ...(leading.model === 'word'
      ? { exactAtFourFifths: true as const, wordUnderlines: true as const }
      : {}),
    ...(hasMetric
      ? {
          metricHeightPt: Math.max(ascent, pictureHeight) + descent,
          metricDescentPt: descent,
          metricTextHeightPt: textLine,
        }
      : {}),
    ...droppedSpacesAfter(entries, et),
  };
}

/**
 * The footnotes `tokens` refer to that none of `lines` holds, in a token or
 * in its `noteRefs`: a paragraph's references its wrapping set nowhere.
 *
 * @param tokens The paragraph's tokens.
 * @param lines  Its lines.
 */
function footnoteRefsNotHeld(
  tokens: ReadonlyArray<Token>,
  lines: ReadonlyArray<Line>,
): Array<string> {
  const refs: Array<string> = [];
  for (const t of tokens) {
    if (t.kind === 'text' && t.footnoteRef !== undefined && !refs.includes(t.footnoteRef)) {
      refs.push(t.footnoteRef);
    }
  }
  if (refs.length === 0) return refs;
  const held = new Set<string>();
  for (const line of lines) {
    for (const t of line.tokens) if (t.kind === 'text' && t.footnoteRef) held.add(t.footnoteRef);
    for (const id of line.noteRefs ?? []) held.add(id);
  }
  return refs.filter((id) => !held.has(id));
}

/**
 * The footnotes the tokens of `entries[from, to)` refer to (see
 * `Line.noteRefs`): of the blanks a line drops.
 *
 * @param entries The paragraph's item stream.
 * @param from    The first entry.
 * @param to      The entry after the last.
 */
function dropFootnoteRefs(
  entries: ReadonlyArray<StreamEntry>,
  from: number,
  to: number,
): Array<string> {
  const out: Array<string> = [];
  for (let i = from; i < to; i++) {
    const t = entries[i]!.token;
    if (t?.kind === 'text' && t.footnoteRef !== undefined && !out.includes(t.footnoteRef)) {
      out.push(t.footnoteRef);
    }
  }
  return out;
}

/**
 * The spaces that stood after a line's last token in its paragraph and that
 * no line holds, the break having dropped them (Line.droppedSpaces).
 */
function droppedSpacesAfter(
  entries: ReadonlyArray<StreamEntry>,
  from: number,
): { droppedSpaces?: number } {
  let count = 0;
  for (let i = from; i < entries.length; i++) {
    const t = entries[i]!.token;
    if (t === null) continue;
    if (t.kind !== 'text' || !t.isSpace || t.tab === true) break;
    count += t.text.length;
  }
  return count > 0 ? { droppedSpaces: count } : {};
}

/**
 * The width the breaker sees for a line that holds tabs ({@link LineMeasure}):
 * each tab as wide as {@link tabAdvance} makes it from where that line puts it
 * — the width {@link resolveTabs} gives it once the line is chosen, known while
 * the line is still being built. Settled only afterwards, a tab was nothing to
 * the breaker unless it opened the paragraph, and a line whose tabs carried it
 * far ran out of its column: tdf129659.docx's second endnote — a reference
 * mark, two tabs, a Hebrew label, a tab and a Latin address — was broken as
 * 350pt of text, and drawn 420pt wide in a 415pt column. Word for Mac, given
 * "aa", a tab and nine words that fit the line only if the tab is nothing,
 * sends the ninth word down.
 *
 * A left stop the line cannot reach leaves no room on it for the tab after
 * anything else: Word moves such a tab to the next line. One of the
 * paragraph's own stops past its right indent lets the line run on to the
 * margin.
 *
 * @param entries  The paragraph's item stream.
 * @param resolved The paragraph's resolved properties: the stops and indents.
 * @param widths   The lines' widths, the last one for every line after.
 * @returns The measure, or undefined when the paragraph has no tabs.
 */
/**
 * A line measure that refuses a break inside a word no line can hold unless
 * the line starts where the word's unit does, or later (see
 * {@link StreamEntry.unitStart}); otherwise `inner`'s answer.
 *
 * @param entries The paragraph's item stream.
 * @param inner   The measure the lines are otherwise taken by, if any.
 * @returns The measure, or `inner` when no break of the stream is bound so.
 */
function withUnitBreaks(
  entries: ReadonlyArray<StreamEntry>,
  inner: LineMeasure | undefined,
): LineMeasure | undefined {
  if (!entries.some((e) => e.unitStart !== undefined)) return inner;
  return (start, breakAt, line) => {
    const unit = entries[breakAt]?.unitStart;
    if (unit !== undefined && start < unit) return Infinity;
    return inner?.(start, breakAt, line);
  };
}

function tabbedLineWidth(
  entries: ReadonlyArray<StreamEntry>,
  resolved: ResolvedParagraphProperties,
  widths: ReadonlyArray<number>,
): LineMeasure | undefined {
  // The items' widths summed as the breakers sum them (a tab's box is 0), and
  // where the tabs are.
  const before = [0];
  const tabs: Array<number> = [];
  for (const [i, { item, token }] of entries.entries()) {
    before.push(before[i]! + (item.type === 'penalty' ? 0 : item.width));
    if (token?.kind === 'text' && token.tab === true) tabs.push(i);
  }
  if (tabs.length === 0) return undefined;
  // Before each entry, the last one that inks the line — not a space, a tab
  // or a break — for where the text after a tab ends: the spaces it ends in
  // hang past a right or centre stop (see `resolveTabs`).
  const lastInk = [-1];
  for (const [i, { token }] of entries.entries()) {
    lastInk.push(token !== null && !token.isSpace ? i : lastInk[i]!);
  }
  // For each tab, where the first `.` after it stands, if one does before the
  // next tab.
  const dots: Array<{ at: number; offsetPt: number } | undefined> = [];
  for (const [k, t] of tabs.entries()) {
    let dot: { at: number; offsetPt: number } | undefined;
    for (let e = t + 1; e < (tabs[k + 1] ?? entries.length) && dot === undefined; e++) {
      const tok = entries[e]!.token;
      const at = tok?.kind === 'text' ? tok.text.indexOf('.') : -1;
      if (tok?.kind === 'text' && at >= 0) {
        dot = {
          at: e,
          offsetPt: tok.font.measure.textWidthPt(tok.text.slice(0, at), tok.fontSizePt),
        };
      }
    }
    dots.push(dot);
  }
  return (start, breakAt, line) => {
    const isFirst = line === 0;
    const [st, et] = lineSpan(entries, start, breakAt, isFirst, true);
    let k = 0;
    for (let hi = tabs.length; k < hi; ) {
      const mid = (k + hi) >> 1;
      if (tabs[mid]! < st) k = mid + 1;
      else hi = mid;
    }
    if (k === tabs.length || tabs[k]! >= et) return undefined;
    const width = widths[Math.min(line, widths.length - 1)]!;
    const x0 = lineIndents(resolved).startPt + (isFirst ? resolved.indentFirstLine : 0);
    let advanced = 0;
    let runsTo = x0 + width;
    for (; k < tabs.length && tabs[k]! < et; k++) {
      const t = tabs[k]!;
      const next = k + 1 < tabs.length && tabs[k + 1]! < et ? tabs[k + 1]! : et;
      const x = x0 + before[t]! - before[st]! + advanced;
      const dot = dots[k];
      const inkEnd = lastInk[next]!;
      const tab = tabAdvance(
        resolved,
        isFirst,
        width,
        x,
        inkEnd > t ? before[inkEnd + 1]! - before[t + 1]! : 0,
        dot !== undefined && dot.at < next
          ? before[dot.at]! - before[t + 1]! + dot.offsetPt
          : undefined,
      );
      const tabTok = entries[t]!.token;
      const marker = tabTok?.kind === 'text' && tabTok.listMarker === true;
      if (!tab.reaches && x > x0 + 0.01 && !marker) return Infinity;
      advanced += tab.widthPt;
      runsTo = Math.max(runsTo, tab.runsToPt);
    }
    const item = entries[breakAt]!.item;
    // A `w:bidi` paragraph's line that holds a tab keeps the spaces it ends
    // in, and the one it breaks at: they do not hang past its end as they do
    // on any other line. Word for Mac, given a tab and words that fill the
    // line exactly, sends the last word down until the line has room for one
    // more space as well: 3pt in Times New Roman at 12pt, 6pt at 24pt, and
    // 6pt for 12pt words with 24pt spaces, wherever the tab stands on the
    // line. The same line without its tab, or left to right, hangs them
    // (probes in `.git/wip-rle/word/`).
    const trailing =
      resolved.bidi === true
        ? before[breakAt]! -
          before[et]! +
          (item.type === 'glue' && entries[breakAt]!.token?.isSpace === true ? item.width : 0)
        : 0;
    // Room a tab past the indent opened up to the margin is room the line has:
    // it is measured that much shorter against its width.
    const natural =
      before[et]! - before[st]! + advanced + (item.type === 'penalty' ? item.width : 0) + trailing;
    return natural - (runsTo - (x0 + width));
  };
}

function wrap(
  tokens: ReadonlyArray<Token>,
  firstLineWidth: number,
  otherWidth: number,
  resolved: ResolvedParagraphProperties,
  hyphenator: Hyphenator | undefined,
  profile: LayoutProfile,
  leading: LineLeading,
  // §17.15.1.35: leave a line that ends at a soft break unstretched.
  noExpandShiftReturn: boolean,
  // Float text wrapping: explicit per-line widths (the last reuses for the
  // tail, the Knuth-Plass convention). Overrides first/other when given.
  lineWidths?: LineWidths,
  // In a document Word typesets: the line the paragraph mark stands on alone,
  // at a width. Given, a soft break at the paragraph's end leaves that line
  // after it, and a line a soft break leaves empty is measured by its break.
  markLine?: (widthPt: number) => Line,
  // Word's own breaking rules, where the 'word' profile sets a Word document.
  breaking: WordBreaking = NO_WORD_BREAKING,
): Array<Line> {
  if (tokens.length === 0) return [];

  const widths = lineWidths ?? [firstLineWidth, otherWidth];
  // The WIDEST line the paragraph will be broken to: a word that fits one of
  // them can be placed, and only a word too wide for all of them has to break
  // inside itself.
  const justified = resolved.alignment === 'both' || resolved.alignment === 'distribute';
  const widest = Math.max(0, ...widths);
  const narrowest = Math.min(widest, ...widths.filter((w) => w > 0));
  const entries = paragraphItemStream(
    tokens,
    hyphenator,
    { widest, narrowest },
    justified,
    breaking,
    resolved.bidi === true,
  );
  const items = entries.map((e) => e.item);
  // A tab's width depends on where its line starts, which is what the breaker
  // is deciding, so the breaker asks for it line by line. A tab that OPENS the
  // paragraph — Word's own way of indenting a first line — is half an inch the
  // first line has to know it has spent: FDO76248.docx runs its Malthus
  // paragraph a tab-stop past the right margin if it does not. So is the tab
  // after a list marker: seen as nothing, it left the first line of every
  // item some 30pt it did not have, and justified bulleted items ran up to
  // 21pt into the right margin where LibreOffice keeps them in.
  const measure = withUnitBreaks(entries, tabbedLineWidth(entries, resolved, widths));
  // E-PARITY FP3: a renderer-compat profile breaks lines greedily (first-fit,
  // like Word/LibreOffice); the default 'ream' keeps Knuth-Plass total-fit —
  // where total-fit can rate the paragraph at all.
  //
  // It rates a line by how far its glue must stretch, and a line with no glue
  // is infinitely loose: every line of a run of Chinese or Japanese, whose
  // break opportunities are penalties between glyph boxes, and a long word
  // alone in a narrow cell. When EVERY way to break the paragraph holds such a
  // line, every answer scores ∞, and which one comes back is the DP's tie-break:
  // it keeps the oldest node, which fills the lines from the paragraph's END
  // and leaves the remainder on its FIRST line. Issue #131: a 33-character
  // Chinese sentence at 18pt in an eight-character text box came out 1/8/8/8/8,
  // where PowerPoint sets 8/8/8/8/1; Japanese, a long Chinese paragraph and
  // words in a narrow cell fell the same way. TeX's number for that line —
  // badness 10 000 instead of ∞ — does not break the tie (still 1/8/8/8/8: all
  // such lines cost the same), and capping a line's badness lets a lone word
  // beat a loose pair in a paragraph total-fit CAN rate ([15, 15, 40] on 50pt
  // went from two lines to three). Nor does rating the line by the room it
  // leaves (TeX's \emergencystretch pass): that balances the paragraph's ragged
  // edge, and moved a kana down a line where PowerPoint fills the line to the
  // measure. So an unrated answer is not used: such a paragraph breaks
  // first-fit, as PowerPoint and Word set it and the 'word' profile already
  // does. A paragraph total-fit can rate keeps every break it had.
  const total = profile === 'ream' ? breakLines(items, widths, measure) : undefined;
  // PT-1753 — Word 2013 and later fill a justified line with one more word
  // when squeezing its spaces makes it fit (see WORD_SPACE_SHRINK). Breaking
  // at the natural width, F17-justified-text.docx set each of its sixteen
  // items in four lines where Word sets three, and took two pages for one.
  const squeezed = breaking.shrinkJustified && justified;
  // §17.3.1.11 — the sides of a text frame the first-fit pass left blank.
  const sides = lineWidths?.sides;
  const skipped = new Set<number>();
  const breaks =
    total !== undefined && !total.ratios.includes(Infinity)
      ? total.breaks
      : greedyBreakLines(items, widths, {
          shrink: squeezed,
          ...(measure ? { measure } : {}),
          ...(sides ? { sides: new Set(sides.keys()), skipped } : {}),
        });

  const buildLines = (at: ReadonlyArray<number>, blank: ReadonlySet<number>): Array<Line> => {
    const out: Array<Line> = [];
    let start = 0;
    let isFirst = true;
    let lineIdx = 0;
    // The footnotes referred to by blanks no line holds, waiting for a line.
    let pending: Array<string> = [];
    // A line takes the footnotes its dropped blanks referred to (see
    // `Line.noteRefs`); one that comes out empty passes them on.
    const takeNotes = (refs: ReadonlyArray<string>): void => {
      const last = out.at(-1);
      if (refs.length === 0) return;
      if (last === undefined) {
        pending.push(...refs);
        return;
      }
      out[out.length - 1] = { ...last, noteRefs: [...(last.noteRefs ?? []), ...refs] };
    };
    for (const [i, breakIdx] of at.entries()) {
      while (blank.has(lineIdx)) lineIdx++;
      const width = lineIdx < widths.length ? widths[lineIdx]! : widths[widths.length - 1]!;
      // A frame's side left blank: the line after a blank near side stands on
      // the far one at the same baseline, and a blank far side ends the
      // baseline at the line before it.
      const blankSide =
        sides?.get(lineIdx) === 'far' && blank.has(lineIdx - 1)
          ? ('near' as const)
          : sides?.get(lineIdx) === 'near' && blank.has(lineIdx + 1)
            ? ('far' as const)
            : undefined;
      const last = i === at.length - 1;
      let line = lineFromRange(
        entries,
        start,
        breakIdx,
        width,
        isFirst,
        resolved,
        leading,
        !last,
        markLine !== undefined,
      );
      // §17.3.3.1 — a `w:br` (or §17.3.3.4 `w:cr`) at the very end of a
      // paragraph still ends a line, and the paragraph mark stands on the
      // next one by itself, in the mark's own size and the paragraph's
      // spacing: Word and LibreOffice set a heading that ends "Scanned
      // Assets", a tab and a `w:br` two lines tall (issue #144), a paragraph
      // of nothing but a `w:br` two lines, and a 12pt break before a 24pt mark
      // 13.45 + 27.65pt. Whatever spaces or tabs follow the break do not count
      // there: a 24pt space or tab after it leaves the line 12pt, the mark's.
      // The same in table cells, headers and text boxes. Dropped, the next
      // paragraph started a line too high, and a cover page that opens with
      // such a paragraph sat a line higher than in Word.
      if (line === null && last && markLine && i > 0 && entries[at[i - 1]!]?.softBreak) {
        line = { ...markLine(width), firstLine: false };
      }
      // §17.15.1.35 — the compat flag fdo106029.docx sets: a line the author
      // ended with Shift+Enter is not the paragraph's last, but it reads like
      // one, and stretching "Lorem ipsum … elit." across the whole measure is
      // what the flag exists to stop.
      // §17.11.14 — a blank the line drops still refers to its note: a custom
      // mark that is only a blank (tdf129912.docx marks a footnote with
      // Symbol's F020) at a line's end, or the blank the line breaks at.
      // Blanks dropped from a line's start go with the line before, which is
      // where blanks after a wrap stand in Word. Dropped with them, the note
      // was set nowhere: every profile lost tdf129912's "nolabel" note.
      const [st, et] = lineSpan(entries, start, breakIdx, isFirst);
      takeNotes(dropFootnoteRefs(entries, start, st));
      const after = dropFootnoteRefs(entries, et, Math.min(breakIdx + 1, entries.length));
      if (line) {
        const squeezedLine = squeezed ? { ...line, spaceShrink: WORD_SPACE_SHRINK } : line;
        const own = blankSide ? { ...squeezedLine, blankSide } : squeezedLine;
        const refs = [...pending, ...after];
        pending = [];
        const shiftReturn = noExpandShiftReturn && entries[breakIdx]?.softBreak;
        const noted = refs.length > 0 ? { ...own, noteRefs: refs } : own;
        out.push(shiftReturn ? { ...noted, noJustify: true } : noted);
      } else {
        takeNotes(after);
      }
      start = breakIdx + 1;
      isFirst = false;
      lineIdx++;
    }
    // …and with no line to take them, they go with the paragraph's first
    // line, if it has one.
    const first = out[0];
    if (pending.length > 0 && first !== undefined) {
      out[0] = { ...first, noteRefs: [...pending, ...(first.noteRefs ?? [])] };
    }
    return out;
  };

  let lines = buildLines(breaks, skipped);
  // One word too wide for the measure must not cost the paragraph every OTHER
  // break. Knuth-Plass scores a line by how badly it fits, and a line that
  // cannot stretch — one word alone in a narrow cell — is infinitely loose,
  // while an overfull line clamps to a small fixed badness. So the total-fit
  // answer for a wrapping cell holding "SELF EMPLOYED" in a column that fits
  // neither word was ONE overfull line, spilling across the cells beside it,
  // where breaking after "SELF" costs nothing but white space. First-fit has no
  // such preference: it breaks wherever the next box will not fit.
  //
  // Only when the whole paragraph collapsed to that single line. A longer one
  // that overflows somewhere in the middle made its own trade — a tight line
  // against a gaping one — and keeps it; taking first-fit there would rewrite
  // every break in the paragraph to fix one.
  const spill = (ls: ReadonlyArray<Line>): number =>
    Math.max(0, ...ls.map((l) => l.contentWidthPt - l.availableWidthPt));
  // The lines a break leaves empty — the mark's after a trailing `w:br` among
  // them — are not lines the breaker chose, and do not count.
  const chosen = (ls: ReadonlyArray<Line>): number => ls.filter((l) => l.tokens.length > 0).length;
  if (profile === 'ream' && chosen(lines) === 1 && spill(lines) > 0.01) {
    const greedy = buildLines(
      greedyBreakLines(items, widths, measure ? { measure } : {}),
      new Set(),
    );
    if (chosen(greedy) > 1 && spill(greedy) < spill(lines) - 0.01) lines = greedy;
  }

  if (lines.length > 0) lines[lines.length - 1]!.isLastInParagraph = true;
  return lines;
}

/**
 * §17.3.2.26 — the family Word sets a token's characters in: a complex-script
 * run's (`w:rtl`, `w:cs`) in its `cs` font, East Asian text in its `eastAsia`
 * one, the rest in `ascii` — `hAnsi` above ASCII, but for Hebrew and Arabic
 * (see {@link fontSlotOf}); a list marker's complex-script letters in `cs`.
 * The layout draws each character in its slot's face where that face is
 * loaded, and in what it falls back to where not, so the name the run gives for
 * THESE characters is the one Word's line is looked up by: a Chinese sentence
 * in a Calibri run does not stand on Calibri's line.
 *
 * Nor on the line of any face that cannot draw it. Word sets East Asian text
 * the run's `eastAsia` family has no glyphs for — a Latin family, or one Word
 * does not have — in a face of its own (see {@link WORD_EAST_ASIAN_FALLBACK}),
 * and so does its line: Han in a Calibri run, or in a family nobody has, stands
 * 14.26 apart at 11pt where Calibri stands 13.42.
 *
 * @param t   The text token.
 * @param own Whether the face that draws it is the family's own (see
 *            {@link LineLeading.ownFace}).
 * @returns The family's name, when the run gives one for that slot, and
 *          whether Word's rule chose it (see {@link WordFamily.ruled}).
 */
function wordFamilyOf(
  t: TextToken,
  own?: (family: string, parsed: ParsedTtf) => boolean,
): WordFamily {
  const fonts = t.resolvedRun.fontFamily;
  // A right-to-left run's European number stands on its ascii face's line,
  // the face Word draws it in (see `RunProperties.europeanNumber`).
  if (t.resolvedRun.europeanNumber === true) return { family: fonts.ascii, ruled: false };
  // Its fullwidth number on the line its eastAsia slot gives, as Word draws
  // it (see `RunProperties.eastAsianNumber`).
  if (isComplexScript(t.resolvedRun) && t.resolvedRun.eastAsianNumber !== true) {
    return { family: fonts.cs, ruled: false };
  }
  let high = false;
  for (const ch of t.text) {
    const cp = ch.codePointAt(0) ?? 0;
    const marker = t.listMarker === true;
    const hint = wordSlotHint(t.resolvedRun, marker);
    const slot = fontSlotOf(cp, false, marker, hint);
    if (slot === 'cs') return { family: fonts.cs, ruled: false };
    // A blank Word draws in another face stands on that face's line: Courier
    // New's thin space on Cambria Math's.
    const blank =
      slot === 'eastAsia' ? undefined : wordBlankLineFace(fonts.hAnsi ?? fonts.ascii, cp);
    if (blank !== undefined) return { family: blank, ruled: true };
    if (slot === 'eastAsia') {
      // What a list marker's hint moves where the slot is unset, Word draws in
      // MS Mincho (see `wordSlotHint`), and stands on its line.
      const moved = hint !== undefined && fontSlotOf(cp, false, marker) !== slot;
      const family =
        wordSlotName(t.resolvedRun, 'eastAsia') ?? (moved ? wordHintFace('') : undefined);
      if (family !== undefined && own?.(family, t.font.parsed) === true) {
        return { family, ruled: true };
      }
      // Han, Kana and Hangul stand on the line of the face Word draws them
      // in: the named face where it has the script, else the one Word falls
      // back to (Malgun Gothic's for MS Mincho's Hangul, Batang's after Times
      // New Roman). Apple SD Gothic Neo's Hangul stands on its own line,
      // 18.72pt at 12pt, not on Malgun Gothic's. One with no line of its own
      // here keeps the fallback's.
      const script = scriptForCodepoint(cp);
      if (script === 'kr' || script === 'jp' || script === 'sc') {
        const drawing = wordEastAsianDrawingFace(family, cp, fonts.ascii);
        return {
          family:
            WORD_EAST_ASIAN_LINES.has(drawing) || wordFaceLine(drawing) !== undefined
              ? drawing
              : wordEastAsianFace(family, cp, fonts.ascii),
          ruled: true,
        };
      }
      if (family === undefined) return { family: undefined, ruled: false };
      return {
        family: WORD_EAST_ASIAN_LINES.has(family.trim().toLowerCase())
          ? family
          : WORD_EAST_ASIAN_FALLBACK,
        ruled: true,
      };
    }
    if (slot === 'hAnsi') high = true;
  }
  // Word draws the pictures of a face it reads by byte in that face: Monotype
  // Sorts' ❘, its `x`, which Ream draws in a symbol face it falls back to.
  const family = high ? (fonts.hAnsi ?? fonts.ascii) : fonts.ascii;
  return { family, ruled: family !== undefined && wordDrawsPictures(family, t.text) };
}

/**
 * §17.3.2.26 — the name Word reads a run's font slot by, to pick the face it
 * draws East Asian text in: the slot's family, or `''` for an eastAsia slot
 * stated by a pointer at an empty theme font, which Word reads as a face
 * without the script (see {@link ResolvedRunProperties.eastAsiaEmpty}).
 *
 * @param resolved The run's resolved properties.
 * @param slot     The slot.
 * @returns The name, or `undefined` where no layer states the slot.
 */
function wordSlotName(resolved: ResolvedRunProperties, slot: FontSlot): string | undefined {
  const family = resolved.fontFamily[slot];
  return family === undefined && slot === 'eastAsia' && resolved.eastAsiaEmpty === true
    ? ''
    : family;
}

/**
 * §17.3.2.26 — how far a run's `w:hint="eastAsia"` moves characters to its
 * eastAsia slot (see {@link fontSlotOf}): not at all where the slot is unset or
 * names Times New Roman, which Word reads as naming no face — ¡ α – → stay in
 * the run's Arial (Word for Mac's PDF of our probes hint5 and hint6, 16.12);
 * the letters of pinyin as well where the run's East Asian language is
 * Chinese. A list marker's hint, its level's own (see `applyNumbering`), moves
 * its ● ★ → • α ° – “ ① ¡ ※ where the slot is unset or names Times New Roman
 * too, to MS Mincho (our probes mhint1 and mhint2b, 17.12).
 *
 * @param resolved The run's resolved properties.
 * @param marker   Whether the run is a list marker.
 * @returns The hint, or `undefined` where it moves nothing.
 */
function wordSlotHint(resolved: ResolvedRunProperties, marker = false): SlotHint | undefined {
  if (resolved.fontHint !== 'eastAsia') return undefined;
  const name = wordSlotName(resolved, 'eastAsia');
  if (!marker && (name === undefined || name.trim().toLowerCase() === 'times new roman')) {
    return undefined;
  }
  return resolved.eastAsianLang?.toLowerCase().startsWith('zh') === true ? 'chinese' : 'eastAsia';
}

/**
 * The slot a character of a run is set in, `w:hint` and all (see
 * {@link wordSlotHint}), and the name of the face Word draws it in by: the
 * slot's (see {@link wordSlotName}), or, for a character the hint moved to the
 * eastAsia slot, the face Word draws those in (see `wordHintFace`).
 *
 * @param resolved The run's resolved properties.
 * @param cp       The code point.
 * @param complex  Whether the run is complex script whole.
 * @param marker   Whether the run is a list marker.
 * @param profile  The layout profile, whose rule sets a character of a run
 *                 no script type is stated for (see {@link fontSlotOf}).
 * @returns The slot, the name, and whether the hint moved the character.
 */
function wordSlotOf(
  resolved: ResolvedRunProperties,
  cp: number,
  complex: boolean,
  marker = false,
  profile?: LayoutProfile,
): { slot: FontSlot; name: string | undefined; moved: boolean } {
  // A right-to-left run's European number is set in the ascii slot, every
  // character of it (see `RunProperties.europeanNumber`).
  if (resolved.europeanNumber === true) {
    return { slot: 'ascii', name: wordSlotName(resolved, 'ascii'), moved: false };
  }
  // A character LibreOffice typed in its type's slot, whatever its own script
  // (see `RunProperties.scriptType`): the blank after Han in eastAsia.
  if (resolved.scriptType !== undefined) {
    const slot = SLOT_OF_SCRIPT_TYPE[resolved.scriptType];
    return { slot, name: wordSlotName(resolved, slot), moved: false };
  }
  // Its fullwidth number by the slots of a run that is not complex script:
  // eastAsia (see `RunProperties.eastAsianNumber`).
  const whole = complex && resolved.eastAsianNumber !== true;
  const hint = wordSlotHint(resolved, marker);
  const slot = fontSlotOf(cp, whole, marker, hint, profile);
  if (
    hint !== undefined &&
    slot === 'eastAsia' &&
    fontSlotOf(cp, whole, marker, undefined, profile) !== slot
  ) {
    return { slot, name: wordHintFace(wordSlotName(resolved, slot) ?? ''), moved: true };
  }
  return { slot, name: wordSlotName(resolved, slot), moved: false };
}

/**
 * The face drawing what a run's `w:hint` moves to its eastAsia slot (see
 * `wordHintFace`), where Ream has one for it.
 *
 * @param options  The render options (the loaded faces).
 * @param resolved The run's resolved properties.
 * @returns The face, or `undefined` where none is loaded.
 */
function hintFace(
  options: StyledRenderOptions,
  resolved: ResolvedRunProperties,
): KeyedFace | undefined {
  const name = wordHintFace(wordSlotName(resolved, 'eastAsia') ?? '');
  if (!hasOwnFace(options, name)) return undefined;
  return runFontKeyAndParsed(options, name, resolved.bold, resolved.italic);
}

/** The family whose line a token stands on in Word (see {@link wordFamilyOf}). */
interface WordFamily {
  /** The family's name, when the run gives one for the token's slot. */
  readonly family: string | undefined;
  /**
   * Whether Word's rule chose it: the face Word draws East Asian text, a
   * blank or a face's pictures in. Word draws these characters in that face,
   * so they stand on its line whatever face Ream draws them in: Apple SD
   * Gothic Neo's Hangul, which Ream draws in a Korean face it falls back to,
   * and Monotype Sorts' ❘ (see `wordDrawsPictures`).
   */
  readonly ruled: boolean;
}

/**
 * §17.3.2.30, §17.3.2.7 — whether a run is complex script whole, `w:rtl` or
 * `w:cs`: Word sets every character of such a run in its `cs` font (see
 * {@link fontSlotOf}). A run LibreOffice's script type is stated for is so
 * where the type is complex, whatever it is marked (see
 * `RunProperties.scriptType`).
 */
function isComplexScript(resolved: ResolvedRunProperties): boolean {
  if (resolved.scriptType !== undefined) return resolved.scriptType === 'complex';
  return resolved.rtl || resolved.complexScript === true;
}

/** The slot of a run's fonts LibreOffice sets characters of a script type in. */
const SLOT_OF_SCRIPT_TYPE: Readonly<Record<ScriptType, FontSlot>> = {
  latin: 'ascii',
  asian: 'eastAsia',
  complex: 'cs',
};

/**
 * §17.3.2.42 `vertAlign` — where Word draws a super- or subscript, and at what
 * size: the face's own `OS/2` script size and offset (see
 * {@link WORD_SCRIPT_METRICS}), each a whole half-point, the offset held so the
 * small text stays inside the line its run's own size makes. A superscript's
 * ascent rises no higher than the line's top, its ascent and the gap above it;
 * a subscript's descent drops no lower than its bottom.
 *
 * Measured in Word for Mac by the glyph origins in its PDF, every half point
 * from 5 to 30pt and on to 72 in 19 faces: an 11pt Arial superscript is 7pt
 * (22 × 1331/2048 half-points, rounded), Baskerville Old Face's 4.5 (its
 * 0.416), Bauhaus 93's 9.5 at 24pt (its 0.400); Cambria's and Georgia's rise
 * by their own offsets (0.246, 0.265 of the size), Arial's 0.477 is held to
 * 0.350 by the line's top, Candara's 0.453 is not (its gap leaves room), and
 * a face that asks for no subscript offset gets none. A line of super- or
 * subscripts alone stands its run's own line (12.65 for 11pt Arial), not the
 * small text's. Within half a point of Word throughout, and exact where the
 * offset holds; where the line caps it, Word's rounding is a half point off
 * either way at some sizes (11pt Arial rises 4.5, the cap 4.0). Garamond, and
 * Cambria from 60pt, Word draws smaller than they ask, by a rule not found.
 *
 * @param align  Which of the two.
 * @param sizePt The run's own size.
 * @param parsed The face the run is drawn with.
 * @param family The family the run names.
 * @param own    Whether `parsed` is that family's own face.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @returns The size the small text is drawn at, and how far its baseline moves
 *   up (negative: down).
 */
function wordScript(
  align: 'superscript' | 'subscript',
  sizePt: number,
  parsed: ParsedTtf,
  family: string | undefined,
  own: boolean,
  bold = false,
  italic = false,
): { sizePt: number; risePt: number } {
  const known =
    family === undefined ? undefined : WORD_SCRIPT_METRICS.get(family.trim().toLowerCase());
  const k = 2048 / parsed.unitsPerEm;
  const face = parsed.scripts;
  const asked =
    known ??
    (face !== undefined && face.superSize > 0 && face.subSize > 0
      ? ([face.superSize * k, face.superOffset * k, face.subSize * k, face.subOffset * k] as const)
      : WORD_SCRIPT_METRICS.get('arial')!);
  const halfPoints = (points: number): number => Math.round(points * 2) / 2;
  const line = fontLeadingPt(parsed, sizePt, 'word', family, own, bold, italic);
  const [size, offset] = align === 'superscript' ? [asked[0], asked[1]] : [asked[2], asked[3]];
  const small = halfPoints((sizePt * size) / 2048);
  if (small <= 0) return { sizePt: sizePt * SCRIPT_SCALE, risePt: 0 };
  const shrink = 1 - small / sizePt;
  const room =
    align === 'superscript' ? line.lineGapPt + line.ascentPt * shrink : line.descentPt * shrink;
  const shift = Math.max(0, Math.min(halfPoints((sizePt * offset) / 2048), halfPoints(room)));
  return { sizePt: small, risePt: align === 'superscript' ? shift : -shift };
}

/**
 * A face's single line at a size: its ascent, its descent, and the gap set
 * above the text. Under `'word'` a family Word's own line is known for takes
 * that: its bold, italic or bold italic face's where Word sets that cut at
 * another line (`wordFaceCutLine`), else {@link WORD_LINE_METRICS},
 * {@link WORD_EAST_ASIAN_LINES} or the line of any other face Word has
 * (`wordFaceLine`); a family's own East Asian face, Word's rule for one
 * ({@link eastAsianLine}); otherwise the face in hand gives its hhea line, or
 * the OS/2 typo one when it sets USE_TYPO_METRICS.
 *
 * @param parsed The face the run is drawn with.
 * @param sizePt The run's size.
 * @param model  The line model (never `'flat'`, which asks no face).
 * @param family The family the run names, when it names one.
 * @param own    Whether `parsed` is that family's own face, not a stand-in.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @param drawn  Whether `parsed` is the face the layout draws that family's
 *               cut with, not one it fell back to for a character that face
 *               lacks (see {@link LineLeading.drawsFamily}): only then do
 *               `wordFaceCutLine` and `wordFaceLine` answer.
 * @returns The three, in points; the descent as a magnitude.
 */
function fontLeadingPt(
  parsed: ParsedTtf,
  sizePt: number,
  model: Leading,
  family?: string,
  own = false,
  bold = false,
  italic = false,
  drawn = true,
): { ascentPt: number; descentPt: number; lineGapPt: number } {
  const key = family?.trim().toLowerCase();
  const excel =
    model === 'excel' && key !== undefined
      ? (EXCEL_LINE_METRICS.get(key) ?? WORD_LINE_METRICS.get(key))
      : undefined;
  const known =
    excel ??
    (model === 'word' && key !== undefined
      ? ((drawn ? wordFaceCutLine(key, bold, italic) : undefined) ??
        WORD_LINE_METRICS.get(key) ??
        WORD_EAST_ASIAN_LINES.get(key) ??
        (drawn ? wordFaceLine(key) : undefined))
      : undefined);
  const line =
    known ??
    (model === 'word' && own && isEastAsianFace(parsed)
      ? eastAsianLine(parsed.ascender, -parsed.descender, parsed.unitsPerEm)
      : undefined);
  if (line) {
    const k = sizePt / 2048;
    return { ascentPt: line[0] * k, lineGapPt: line[1] * k, descentPt: line[2] * k };
  }
  const s = sizePt / parsed.unitsPerEm;
  const vm = parsed.vmetrics;
  // descender/typoDescent are stored negative.
  const asc = vm.useTypoMetrics ? vm.typoAscent : parsed.ascender;
  const desc = vm.useTypoMetrics ? vm.typoDescent : parsed.descender;
  const gap = vm.useTypoMetrics ? vm.typoLineGap : parsed.lineGap;
  return { ascentPt: asc * s, descentPt: -desc * s, lineGapPt: gap * s };
}

function computeLineHeight(line: Line, p: ResolvedParagraphProperties): number {
  const natural = naturalLineHeight(line, p);
  // §17.6.5 — on a document grid every line stands a whole number of grid
  // lines tall, so a line taller than the pitch takes as many as it needs.
  // fdo80902.docx rules an 18pt grid over 10.5pt text and its two paragraphs
  // sat a bare line height apart.
  const pitch = p.gridLinePitchPt;
  if (pitch !== undefined && pitch > 0) return Math.ceil(natural / pitch - 1e-6) * pitch;
  return natural;
}

function naturalLineHeight(line: Line, p: ResolvedParagraphProperties): number {
  const fontSize = line.maxFontSizePt || 12;
  // Natural single-line height: the faces' own line where the model reads
  // them, else Ream's flat 1.2×. The spacing rules below scale it.
  const natural = line.metricHeightPt ?? fontSize * 1.2;
  // A math box straddles the baseline; the line must be at least tall enough to
  // hold its full ascent+descent (plus a little leading).
  const mathH = (line.mathAscentPt ?? 0) + (line.mathDescentPt ?? 0);
  const mathNeed = mathH > 0 ? mathH * 1.05 : 0;
  // §17.3.1.33 — "exact" means exactly that, zero included: a line told to be
  // no tall is no tall. (Absent spacing resolves to 'auto', so this reads only
  // a height the document actually declared.)
  if (p.spacingLineRule === 'exact' && p.spacingLine >= 0) {
    return Math.max(p.spacingLine, mathNeed);
  }
  if (p.spacingLineRule === 'atLeast' && p.spacingLine > 0) {
    return Math.max(natural, p.spacingLine, mathNeed);
  }
  // "Multiple" spacing is defined in 240ths (240 twips = single). Recover the
  // integer twips before dividing — historically this divided the raw int, and
  // (twips*(1/20))/12 differs from twips/240 in the last ulp.
  const lineTwips = Math.round(p.spacingLine * 20);
  const multiple = lineTwips > 0 ? lineTwips / 240 : 1;
  // A face-metric line grows by lines of its TEXT: in Word a 30pt picture
  // among 11pt Calibri stands 32.99pt at single spacing, 35.00 at 1.15 and
  // 46.38 at double — 2.01 and 13.4 more, the text's line, not the picture's.
  const scaled =
    line.metricTextHeightPt === undefined
      ? natural * multiple
      : natural + (multiple - 1) * line.metricTextHeightPt;
  return Math.max(scaled, mathNeed);
}

function lineDescent(line: Line): number {
  const fs = line.maxFontSizePt || 12;
  // Metric descent under a layoutProfile (E-PARITY), else the flat 0.2×.
  const base = line.metricDescentPt ?? fs * 0.2;
  return Math.max(base, line.mathDescentPt ?? 0);
}

/**
 * §17.3.1.33 — how far the baseline stands above the BOTTOM of the line box,
 * which is what says where the extra height of a spaced-out line goes.
 *
 * A line given a least height (`atLeast`) hangs from the bottom of its box:
 * the space a taller `w:line` asks for opens ABOVE the text, which is what
 * makes "at least 24pt" push a heading down its own line.
 *
 * A line given its height `exact`ly stands its baseline four fifths of the way
 * down, whatever the faces on it: Word for Mac sets the baseline 24.00 under
 * the top of a 30pt line in Arial, Courier New, Calibri, Cambria, Georgia,
 * Verdana and MS Gothic alike, at 6, 11 and 22pt, 9.60 under the top of a 12pt
 * line holding 22pt text, 48.00 in a 60pt line, in compatibility modes 14, 15
 * and none. LibreOffice's fixed line takes 80% for its ascent too. Hung from
 * the bottom by the faces' descent, an exact 30pt line of 11pt Arial stood its
 * text 3.67pt low. That is Word's line model ({@link Line.exactAtFourFifths});
 * elsewhere an exact line hangs from the bottom as it did, PowerPoint's and the
 * PDF reader's lines not being Word's to measure.
 *
 * `auto` — Word's "Multiple", the 1.15 every modern template sets — scales the
 * line instead, and the space it gains falls BELOW: the first line of a spaced
 * paragraph starts exactly where a single-spaced one does. Read the other way
 * round, fdo80800.docx's 1.5-line cells sat 6.6pt under the plain cell beside
 * them, where Word and LibreOffice write all three on one baseline.
 *
 * §17.6.5 — the extra a document GRID adds is not the paragraph's at all, and
 * is split evenly: the line is centred on its grid row.
 *
 * @param line The laid-out line.
 * @param p    The owning paragraph's resolved properties.
 * @returns The distance from the line box's bottom edge up to the baseline.
 */
function lineBaselineOffset(line: Line, p: ResolvedParagraphProperties): number {
  const descent = lineDescent(line);
  const natural = naturalLineHeight(line, p);
  // What this line would stand at spacing 1 — its font's own height, or the
  // math box that outgrows it. Whatever the multiple adds on top of that is
  // the space that falls below the text.
  const centred = (computeLineHeight(line, p) - natural) / 2;
  // A math box taller than the line outgrows it, and stands on its descent.
  if (line.exactAtFourFifths && p.spacingLineRule === 'exact' && natural === p.spacingLine) {
    return natural / 5 + centred;
  }
  const singled = naturalLineHeight(line, { ...p, spacingLineRule: 'auto', spacingLine: pt(0) });
  const extraBelow = p.spacingLineRule === 'auto' ? Math.max(0, natural - singled) : 0;
  return descent + extraBelow + centred;
}

function alignmentOffset(
  alignment: ResolvedParagraphProperties['alignment'],
  lineWidth: number,
  available: number,
): number {
  if (alignment === 'right') return Math.max(0, available - lineWidth);
  if (alignment === 'center') return Math.max(0, (available - lineWidth) / 2);
  return 0;
}

/**
 * §17.3.1.13 — the alignment a line is SET by. A justified line its spaces do
 * not stretch (its paragraph's last, one that ends at a soft break under
 * `w:doNotExpandShiftReturn`, one with no space in it) stays where its
 * paragraph's lines start, and a `w:bidi` paragraph's start on the right.
 * Placed by `both` itself, every such line was set from the left of its box:
 * tdf129659.docx ended a Hebrew paragraph a third of the way across the page,
 * and tdf87533_bidi.docx drew a one-line list item from the left margin with
 * its bullet mid-page. Word sets both flush right (probes in
 * `.git/wip-bidi-justify/`).
 *
 * @param line The laid-out line.
 * @returns `right` for such a line in a right-to-left paragraph, else its
 *   paragraph's own alignment.
 */
function lineAlignment(line: Line): ResolvedParagraphProperties['alignment'] {
  const { alignment, bidi } = line.resolved;
  if (bidi !== true || (alignment !== 'both' && alignment !== 'distribute')) return alignment;
  return computeJustifyExtra(line) === 0 ? 'right' : alignment;
}

/**
 * How far a line's INK reaches either side of its baseline — the union of its
 * glyphs' own bounding boxes, not the line box its font metrics describe. Only
 * WordArt needs this: it stretches the marks it draws onto its shape, and the
 * empty band an ascender or descender reserves is not one of them.
 *
 * @param line The laid-out line.
 * @returns Points above the baseline the ink rises, and below it that it drops.
 */
function lineInk(line: Line): { above: number; below: number } {
  let above = 0;
  let below = 0;
  for (const tok of line.tokens) {
    if (tok.kind !== 'text' || tok.isSpace) continue;
    const ink = tok.font.measure.textInkPt(tok.text, tok.fontSizePt);
    const rise = tok.risePt ?? 0;
    above = Math.max(above, ink.above + rise);
    below = Math.max(below, ink.below - rise);
  }
  return { above, below };
}

/**
 * §17.4.85 `w:vMerge` — a vertical merge is ONE cell, so its continuation rows
 * are painted with the START cell's shading. Word writes the fill on the cell
 * that opens the merge and nothing on the rest; painting only what is written,
 * tdf123104.docx's three-row banner came out a staircase of yellow with white
 * notches where every merged cell continued.
 */
function withMergedShading(table: Table, roles: ReadonlyArray<ReadonlyArray<MergeRole>>): Table {
  // A merge runs down a COLUMN, and rows hold different numbers of cells, so
  // the walk up is by column position — not by the cell's place in its row.
  const columnOf = table.rows.map((row) => {
    const at: Array<number> = [];
    let col = row.properties.gridBefore ?? 0;
    for (const cell of row.cells) {
      at.push(col);
      col += Math.max(1, cell.properties.colSpan ?? 1);
    }
    return at;
  });
  let changed = false;
  const rows = table.rows.map((row, r) => {
    const cells = row.cells.map((cell, c) => {
      const role = roles[r]?.[c] ?? 'standalone';
      if (role !== 'middle' && role !== 'end') return cell;
      if (cell.properties.shading?.colorHex) return cell;
      const col = columnOf[r]?.[c];
      if (col === undefined) return cell;
      for (let up = r - 1; up >= 0; up--) {
        const idx = columnOf[up]?.indexOf(col) ?? -1;
        if (idx < 0) break;
        const above = table.rows[up]?.cells[idx];
        const aboveRole = roles[up]?.[idx] ?? 'standalone';
        if (!above) break;
        if (aboveRole === 'start') {
          const shading = above.properties.shading;
          if (!shading?.colorHex) break;
          changed = true;
          return { ...cell, properties: { ...cell.properties, shading } };
        }
        if (aboveRole !== 'middle') break;
      }
      return cell;
    });
    return { ...row, cells };
  });
  // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition -- `changed` is set inside the map callback; flow analysis cannot see it.
  return changed ? { ...table, rows } : table;
}

/**
 * The height the rows of each vertical merge state together, by the row and
 * the index in it of the cell that opens the merge: its own row's and that of
 * every row below that goes on with it in the same grid column. PowerPoint
 * breaks a turned merged cell's lines at that height (probe i8t: a vert270
 * cell over three 28.8 pt rows sets "Grade Five" / "Label" in 79.2 pt, where
 * one row's 21.6 pt had cut every word of customGeo.pptx's "Grade Five").
 * Undefined for a cell that opens none, or whose row states no height.
 */
function mergedStatedHeights(
  table: Table,
  roles: ReadonlyArray<ReadonlyArray<MergeRole>>,
): Array<Array<number | undefined>> {
  const columnOf = table.rows.map((row) => {
    const at: Array<number> = [];
    let col = row.properties.gridBefore ?? 0;
    for (const cell of row.cells) {
      at.push(col);
      col += Math.max(1, cell.properties.colSpan ?? 1);
    }
    return at;
  });
  return table.rows.map((row, r) =>
    row.cells.map((_cell, c) => {
      const own = row.properties.height;
      if (roles[r]?.[c] !== 'start' || own === undefined) return undefined;
      const col = columnOf[r]?.[c];
      let total: number = own;
      for (let down = r + 1; down < table.rows.length; down++) {
        const idx = columnOf[down]?.indexOf(col ?? -1) ?? -1;
        const role = idx < 0 ? undefined : roles[down]?.[idx];
        if (role !== 'middle' && role !== 'end') break;
        total += table.rows[down]!.properties.height ?? 0;
      }
      return total;
    }),
  );
}

function layoutTableBlock(
  table: Table,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
): TableBlock {
  const columnWidthsPt = computeColumnWidths(table, options, fontResources, contentWidth);
  // Vertical-merge roles are resolved by the readers (CellProperties.merge);
  // standalone cells carry no marker.
  const mergeRoles: Array<Array<MergeRole>> = table.rows.map((r) =>
    r.cells.map((c) => c.properties.merge ?? 'standalone'),
  );
  table = withMergedShading(table, mergeRoles);
  const spanHeights = mergedStatedHeights(table, mergeRoles);

  const rows: Array<RowLayout> = [];
  const colCount = columnWidthsPt.length;
  // Per-column borders of the row above (for a cell's top-border fallback to the
  // cell above's bottom). Rebuilt after each row. A cell that states no borders
  // is there all the same, with the table's inside edge for its bottom: an
  // empty set, not a missing neighbour (undefined is a column no cell above
  // covers).
  let aboveBordersByCol: Array<CellBorders | undefined> = [];
  let verticalsAbove: ReadonlyArray<Border | undefined> | undefined;
  for (let r = 0; r < table.rows.length; r++) {
    const laidRow = layoutTableRow(
      table.rows[r]!,
      r,
      table.rows.length,
      colCount,
      table.properties,
      columnWidthsPt,
      options,
      fontResources,
      imageResources,
      mergeRoles[r] ?? [],
      aboveBordersByCol,
      spanHeights[r] ?? [],
    );
    const rl = laidRow.borderBands && verticalsAbove ? { ...laidRow, verticalsAbove } : laidRow;
    verticalsAbove = gridVerticals(laidRow.cells, colCount);
    const nextAbove: Array<CellBorders | undefined> = [];
    let ci = table.rows[r]!.properties.gridBefore ?? 0;
    for (const cell of table.rows[r]!.cells) {
      const span = Math.max(1, cell.properties.colSpan ?? 1);
      for (let k = 0; k < span; k++) nextAbove[ci + k] = cell.properties.borders ?? {};
      ci += span;
    }
    aboveBordersByCol = nextAbove;
    const rp = table.rows[r]!.properties;
    const breakBefore = rp.pageBreakBefore || rowOpensPage(table.rows[r]!, r, options);
    rows.push(
      rp.isHeader || breakBefore || rp.sheetTopPt !== undefined
        ? {
            ...rl,
            ...(rp.isHeader ? { isHeader: true } : {}),
            ...(breakBefore ? { breakBefore: true } : {}),
            ...(rp.sheetTopPt !== undefined ? { sheetTopPt: rp.sheetTopPt } : {}),
          }
        : rl,
    );
  }
  growRowsForMerges(rows);
  const heightPt = rows.reduce((s, r) => s + r.heightPt, 0);
  const totalWidthPt = columnWidthsPt.reduce((s, w) => s + w, 0);
  // §17.4.65 — the table's own indent from the text margin, before the slack a
  // narrow table's alignment shares out.
  const xOffsetPt =
    (table.properties.indentPt ?? 0) +
    tableXOffset(table.properties.alignment, contentWidth, totalWidthPt) -
    legacyTableOutdent(table, rows, options) +
    tableBorderShift(table, rows, options);
  const overlay = table.overlay
    ? layoutOverlay(table.overlay, options, fontResources, imageResources, contentWidth)
    : undefined;
  return {
    kind: 'table',
    ...(table.properties.float ? { float: table.properties.float } : {}),
    rows,
    heightPt,
    totalWidthPt,
    colCount,
    xOffsetPt,
    ...headingRules(options),
    ...(overlay ? { overlay } : {}),
  };
}

/**
 * §17.3.1.23 — whether a row of a Word table begins a page: the paragraph its
 * first cell opens with states `w:pageBreakBefore`, itself or by its style.
 * Word for Mac, in mode 14 and 15: the row goes on to the next page, under the
 * heading rows repeated there, whichever row of the table it is; stated by a
 * later paragraph of the cell, by another cell's first or inside a nested
 * table, it breaks nothing (our probe tpb, 22.12). LibreOffice breaks before
 * the table's first row alone.
 *
 * @param row     The row.
 * @param index   Its index in the table.
 * @param options The layout's options.
 * @returns True when the row begins a page.
 */
function rowOpensPage(row: TableRow, index: number, options: StyledRenderOptions): boolean {
  if (options.typesetBy !== 'word') return false;
  if (index > 0 && options.layoutProfile === 'libreoffice') return false;
  const first = row.cells[0]?.content[0];
  return (
    first?.kind === 'paragraph' &&
    resolveParagraphProperties(first.paragraph.properties, options.styles).pageBreakBefore
  );
}

/**
 * §17.4.49 — how a table's heading rows (`w:tblHeader`) bind the pages it runs
 * over, by who sets it (see {@link TableBlock.headingKept} and
 * {@link TableBlock.headingHoldsRoom}).
 *
 * @param options The layout's options.
 * @returns The two rules that hold.
 */
function headingRules(
  options: StyledRenderOptions,
): Pick<TableBlock, 'headingKept' | 'headingHoldsRoom'> {
  if (options.typesetBy !== 'word') return {};
  const byLibreOffice = options.layoutProfile === 'libreoffice';
  const inMode15 = (options.compatibilityMode ?? 0) >= 15;
  return {
    ...(byLibreOffice ? { headingKept: 'withinPage' } : inMode15 ? { headingKept: 'always' } : {}),
    ...(!byLibreOffice && inMode15 ? { headingHoldsRoom: true } : {}),
  };
}

/**
 * How far down from its top a sheet's text box reaches on paper: the foot of
 * its lowest line, its glyphs' descent below the baseline, and half that
 * line's height more, whether the words run out of the box or not. Excel for
 * Mac prints a sheet's rows down to the one that holds it: one box at 100 pt,
 * 46 tall, three lines of 20 pt Calibri running out below it, stops the page
 * at the foot of the row that holds their foot and 11 to 13.6 pt more (our
 * probes pa, pb), three lines of 10 pt 6 pt into a row at that row's foot
 * (w1), and one line held in a 34 pt box a row past the box's own (f1).
 *
 * @param block The text box, laid out.
 * @returns The reach in points below its top, or undefined where it has no
 *          line of text, or its lines turn.
 */
function shapeTextReach(block: ShapeBlockLaidOut): number | undefined {
  const items: Array<PageItem> = [];
  emitDrawing(block, 0, 0, items, 0, undefined);
  let reach: number | undefined;
  for (const item of items) {
    if (item.type !== 'line' || item.rotationDeg !== undefined) continue;
    const { line } = item;
    const height = line.metricHeightPt ?? line.maxFontSizePt * 1.2;
    const descent = line.metricDescentPt ?? height * 0.2;
    reach = Math.max(reach ?? 0, item.baselineY + descent + height / 2);
  }
  return reach;
}

/**
 * The drawings over a spreadsheet grid (TableOverlay), each laid out as the
 * float it is and placed by its corner in the sheet's own frame.
 *
 * @param overlay        The drawings and the part of the sheet the table prints.
 * @param options        The render options.
 * @param fontResources  The fonts the drawings' text is set in.
 * @param imageResources The pictures they show.
 * @param contentWidth   The width between the margins.
 * @returns The overlay laid out, or undefined when none of it draws.
 */
function layoutOverlay(
  overlay: TableOverlay,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  contentWidth: number,
): OverlayLaidOut | undefined {
  const drawings: Array<OverlayLaidOut['drawings'][number]> = [];
  for (const el of overlay.drawings) {
    if (el.kind !== 'image' && el.kind !== 'shape' && el.kind !== 'chart') continue;
    const block = layoutBodyElement(el, options, fontResources, imageResources, contentWidth);
    if (block.kind !== 'image' && block.kind !== 'shape' && block.kind !== 'chart') continue;
    // A turned drawing shows past its frame: a bar turned a quarter stands
    // across the columns its frame stands down, and would be passed over on
    // the pages that show it if looked for where its frame is (our probe x8i).
    const turn =
      el.kind === 'shape'
        ? el.shape.transform?.rotation60k
        : el.kind === 'image'
          ? el.image.rotation60k
          : undefined;
    const theta = ((turn ?? 0) / 60000) * (Math.PI / 180);
    const cos = Math.abs(Math.cos(theta));
    const sin = Math.abs(Math.sin(theta));
    const w = block.widthPt;
    const h = block.heightPt;
    const textReachPt = block.kind === 'shape' && !turn ? shapeTextReach(block) : undefined;
    drawings.push({
      block,
      xPt: block.float?.posH?.offsetPt ?? 0,
      yPt: block.float?.posV?.offsetPt ?? 0,
      swingXPt: turn ? Math.max(0, (w * cos + h * sin - w) / 2) : 0,
      swingYPt: turn ? Math.max(0, (w * sin + h * cos - h) / 2) : 0,
      ...(textReachPt !== undefined ? { textReachPt } : {}),
    });
  }
  if (drawings.length === 0) return undefined;
  return {
    sheetLeftPt: overlay.sheetLeftPt,
    widthPt: overlay.widthPt,
    leftPt: overlay.leftPt,
    mirrored: overlay.mirrored === true,
    drawings,
  };
}

/**
 * §17.4.85 `w:vMerge` — make every vertical merge fit. Each row is already as
 * tall as its own (unmerged) cells; a merge that needs more than its rows add
 * up to grows the LAST row of the run, which is where Word puts the slack.
 *
 * @param rows The table's laid-out rows, adjusted in place.
 */
function growRowsForMerges(rows: Array<RowLayout>): void {
  for (let r = 0; r < rows.length; r++) {
    for (const cell of rows[r]!.cells) {
      if (cell.mergeRole !== 'start') continue;
      // The run reaches down while the column below carries a continuation.
      let last = r;
      for (let k = r + 1; k < rows.length; k++) {
        const below = rows[k]!.cells.find((c) => c.colStart === cell.colStart);
        if (!below || (below.mergeRole !== 'middle' && below.mergeRole !== 'end')) break;
        last = k;
        if (below.mergeRole === 'end') break;
      }
      let have = 0;
      for (let k = r; k <= last; k++) have += rows[k]!.heightPt;
      const deficit = cell.totalHeightPt - have;
      if (deficit > 0.01) rows[last] = { ...rows[last]!, heightPt: rows[last]!.heightPt + deficit };
    }
  }
}

/**
 * [MS-DOCX] `compatibilityMode` — how far a table stands out past its indent
 * in a document laid out as Word 2010 and earlier lay it out. There the
 * indent places the first cell's TEXT, not the table's edge, so the table
 * stands out by that cell's left margin. Measured in Word for Mac: with
 * first-cell margins of 5.4, 15 and 20pt, the text stands at the margin in a
 * document of mode 14 and in one that states no mode, and 5.4, 15 and 20pt in
 * at mode 15. A 36pt `w:tblInd` puts the text 36pt in, not 41.4. A centred
 * table does not move. Only a Word document's table moves; a spreadsheet has
 * no such history. The text stands its inset in, half its border where that
 * is more than its margin (borderedCellInset): with no margins and a 3 pt
 * edge the table stands out 1.5pt, its rule at 69–72 (fn-brm).
 *
 * @param table   The table.
 * @param rows    Its laid-out rows, the first cell's margin resolved.
 * @param options Render options: whose document, and which mode.
 * @returns The points to move the table left by, 0 where it stays.
 */
function legacyTableOutdent(
  table: Table,
  rows: ReadonlyArray<RowLayout>,
  options: StyledRenderOptions,
): number {
  if (options.typesetBy !== 'word' || (options.compatibilityMode ?? 0) >= 15) return 0;
  if (table.properties.legacyOutdent === false) return 0;
  if ((table.properties.alignment ?? 'left') !== 'left' || table.properties.float) return 0;
  const first = rows[0];
  // A row that starts some columns in (§17.4.14 `w:gridBefore`) has no cell
  // at the table's edge to line up.
  if (!first || first.columnXOffsets[0] !== 0) return 0;
  return first.cells[0]?.padLeftPt ?? 0;
}

/**
 * [MS-DOCX] `compatibilityMode` 15 — how far right a table stands of its
 * indent in a document laid out as Word 2013 and later lay it out: by half its
 * first cell's left border, so that the border's outer edge, not its middle,
 * stands at the indent. Word for Mac draws a 0.5 pt edge at 72–72.48 and a
 * 3 pt one at 72–74.88 on a 72 pt margin, every vertical edge of the table
 * moved with it (fn-cm cA, cJ, cK); in a document of mode 14 or none it draws
 * them about the grid line (cF, cL).
 *
 * @param table   The table.
 * @param rows    Its laid-out rows, the first cell's borders resolved.
 * @param options Render options: whose document, and which mode.
 * @returns The points to move the table right by, 0 where it stays.
 */
function tableBorderShift(
  table: Table,
  rows: ReadonlyArray<RowLayout>,
  options: StyledRenderOptions,
): number {
  if (options.typesetBy !== 'word' || (options.compatibilityMode ?? 0) < 15) return 0;
  if ((table.properties.alignment ?? 'left') !== 'left' || table.properties.float) return 0;
  const first = rows[0];
  if (!first || first.columnXOffsets[0] !== 0) return 0;
  return borderWeight(first.cells[0]?.borders.left) / 2;
}

/**
 * How far a cell's text stands in from the middle of its edge's border: its
 * margin, or half the border where that is more, as Word sets it. In Word for
 * Mac a 3 pt edge keeps text 1.5 pt in from its middle with margins of 0 and
 * 0.5 pt alike (fn-cm cJ, cK); a 0.5 pt edge keeps text its 0.5 pt margin in
 * (cA), and 0.25 pt with none (cG); margins of 5.4 and 10 pt are 5.4 and 10 pt
 * (cB, cE). On both sides, and below mode 15 too, where the rules stand about
 * the grid lines (see tableBorderShift): with no margins a 3 pt edge keeps
 * text 1.5 pt in and a 0.75 pt one 0.375 pt, in mode 14 and with no mode
 * alike (fn-brm), and a table that stands out stands out by that much
 * (legacyTableOutdent).
 *
 * @param marginPt The cell's margin on that side.
 * @param border   The border on that edge.
 * @param options  Render options: whose document, and which mode.
 * @returns The inset.
 */
function borderedCellInset(
  marginPt: number,
  border: Border | undefined,
  options: StyledRenderOptions,
): number {
  if (options.typesetBy !== 'word') return marginPt;
  return Math.max(marginPt, borderWeight(border) / 2);
}

// ECMA-376 §17.4.27 (w:jc) — horizontal placement of a table narrower than the
// content width. Left (default) ⇒ 0; center ⇒ half the slack; right ⇒ all of it.
function tableXOffset(
  alignment: TableProperties['alignment'],
  contentWidth: number,
  totalWidthPt: number,
): number {
  const slack = contentWidth - totalWidthPt;
  if (slack <= 0 || !alignment || alignment === 'left') return 0;
  return alignment === 'center' ? slack / 2 : slack;
}

// ECMA-376 Part 1 §17.4.20 — tblLayout.
//   "fixed"     → use tblGrid widths verbatim (scaled to tblW if set)
//   "auto"|absent → auto-fit: column widths derived from cell content widths;
//                   tblGrid is treated as a hint only.
function computeColumnWidths(
  table: Table,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  contentWidth: number,
): Array<number> {
  let colCount = table.grid.length;
  for (const row of table.rows) {
    let rowCols = row.properties.gridBefore ?? 0;
    for (const cell of row.cells) rowCols += Math.max(1, cell.properties.colSpan ?? 1);
    if (rowCols > colCount) colCount = rowCols;
  }
  if (colCount === 0) return [];

  // A Word document's table is laid out as Word lays it out on opening the
  // file: from the cells' `w:tcW`, their text and the table's `w:tblW`, the
  // grid standing only where it is what the cells declare (see
  // word-table-columns).
  if (options.typesetBy === 'word') {
    const reach = legacyCellReach(table, options);
    const availablePt = contentWidth + reach.left + reach.right;
    return (
      wordColumnWidths(table, {
        colCount,
        availablePt,
        // A table that does not stand out by its first cell's margin (no
        // default table style) reaches past the column by the last's alone.
        ...(table.properties.legacyOutdent === false && reach.left > 0
          ? { limitPt: availablePt - reach.left }
          : {}),
        padding: (cell) => cellPadding(table, cell),
        content: (cell) => cellContentWidths(cell, options, fontResources, contentWidth),
      }) ?? gridWidthsScaled(table, availablePt, colCount)
    );
  }

  // Anywhere else the grid is the table's own geometry, not a hint: a slide's
  // `a:gridCol`, the columns a PDF page draws. The text does not resize it.
  //
  // The measured autofit stays for a table that brings no grid at all.
  // `fixed` with cell widths: the cells' widths are the layout, and where they
  // disagree with the grid it is the grid that is stale. A grid too short for
  // the rows cannot place them at all, whatever the layout mode says.
  const gridShort = gridColTwips(table).length < colCount;
  const declared = declaredColumnWidths(table, colCount, contentWidth, gridShort);
  if (declared) return declared;

  if (gridColTwips(table).some((w) => w > 0)) {
    return gridWidthsScaled(table, contentWidth, colCount);
  }

  const colNaturalWidths = new Array<number>(colCount).fill(0);
  for (const row of table.rows) {
    let colIdx = row.properties.gridBefore ?? 0;
    for (let i = 0; i < row.cells.length; i++) {
      const cell = row.cells[i]!;
      const span = Math.max(1, cell.properties.colSpan ?? 1);
      const { left: padLeft, right: padRight } = cellPadding(table, cell);
      let maxContent = 0;
      for (const el of cell.content) {
        if (el.kind !== 'paragraph') continue;
        const w = measureSingleLine(el.paragraph, options, fontResources);
        if (w > maxContent) maxContent = w;
      }
      const need = maxContent + padLeft + padRight;
      const perColumn = need / span;
      for (let k = 0; k < span && colIdx + k < colCount; k++) {
        if (perColumn > colNaturalWidths[colIdx + k]!) colNaturalWidths[colIdx + k] = perColumn;
      }
      colIdx += span;
    }
  }

  const naturalTotal = colNaturalWidths.reduce((s, w) => s + w, 0);
  const explicitTarget = explicitTableTargetWidth(table, contentWidth);

  if (naturalTotal === 0) return gridWidthsScaled(table, contentWidth, colCount);

  if (explicitTarget !== undefined && explicitTarget > 0) {
    const scale = explicitTarget / naturalTotal;
    return colNaturalWidths.map((w) => w * scale);
  }

  if (naturalTotal > contentWidth) {
    const scale = contentWidth / naturalTotal;
    return colNaturalWidths.map((w) => w * scale);
  }

  return colNaturalWidths;
}

/**
 * [MS-DOCX] `compatibilityMode` — how much wider than the text column a table
 * may be in a document laid out as Word 2010 and earlier lay it out. There the
 * cells' TEXT spans the column: the table stands out by its first cell's left
 * margin (see {@link legacyTableOutdent}) and reaches past the right one by
 * its last cell's right margin. Measured in Word for Mac, modes 14 and none
 * alike: a 100% table was 534.1pt on a 523.3pt column with 5.4pt margins, a
 * 50% one 267.05pt; with 20pt and 40pt margins at the two ends 583.3pt and
 * 291.65pt; an autofit table of 5in+5in stopped at 534.1pt. A table stated in
 * points did not change. At mode 15 every one of them measured the column
 * alone. With no default table style, where the table does not stand out
 * (see legacyTableOutdent), a percentage still measures both margins past
 * the column, but an autofit table stops where it would have: its right edge
 * the column's plus the last margin (fn-reach: 100% of a 468pt column with
 * 20pt and 40pt margins drew 528pt at 72–600 with no style and at 52–580
 * under Normal Table; an autofit one 508pt at 72–580 and 528pt at 52–580).
 *
 * @param table   The table.
 * @param options Render options: whose document, and which mode.
 * @returns The points a percentage and the page's limit measure past the
 *          column on each side, 0 where the table stands at it.
 */
function legacyCellReach(
  table: Table,
  options: StyledRenderOptions,
): { readonly left: number; readonly right: number } {
  const none = { left: 0, right: 0 };
  if (options.typesetBy !== 'word' || (options.compatibilityMode ?? 0) >= 15) return none;
  if ((table.properties.alignment ?? 'left') !== 'left' || table.properties.float) return none;
  const first = table.rows[0];
  if (!first || (first.properties.gridBefore ?? 0) > 0) return none;
  const head = first.cells[0];
  const tail = first.cells[first.cells.length - 1];
  if (!head || !tail) return none;
  return { left: cellPadding(table, head).left, right: cellPadding(table, tail).right };
}

/** A cell's left and right margins: its own, else the table's, else Word's 0.08in. */
function cellPadding(table: Table, cell: TableCell): { left: number; right: number } {
  return {
    left:
      cell.properties.margins?.left ??
      table.properties.defaultCellMargins?.left ??
      DEFAULT_CELL_PADDING_TWIPS * TWIP_TO_PT,
    right:
      cell.properties.margins?.right ??
      table.properties.defaultCellMargins?.right ??
      DEFAULT_CELL_PADDING_TWIPS * TWIP_TO_PT,
  };
}

/**
 * How wide a table cell's content is, set as narrow as it breaks and as wide
 * as it runs on one line: what Word's autofit sizes a column by. A floating
 * drawing takes no room in the cell, so it counts for nothing.
 *
 * @param cell          The cell.
 * @param options       The render options.
 * @param fontResources The faces the text is measured in.
 * @param contentWidth  The width the cell's table stands in, for a nested table.
 * @returns The cell's content widths, its margins left out.
 */
function cellContentWidths(
  cell: TableCell,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  contentWidth: number,
): CellContentWidths {
  let minPt = 0;
  let maxPt = 0;
  // Turned text runs down the cell: its lines stack across the width, which
  // they do not set (tdf127814.docx's "a hónap napjai" stands in a 30pt column).
  if (cell.properties.textDirection) return { minPt, maxPt };
  for (const el of cell.content) {
    let lo = 0;
    let hi = 0;
    if (el.kind === 'paragraph') {
      ({ minPt: lo, maxPt: hi } = paragraphContentWidths(el.paragraph, options, fontResources));
    } else if (el.kind === 'table') {
      lo = hi = nestedTableWidth(el.table, options, fontResources, contentWidth);
    } else {
      const block = el.kind === 'image' ? el.image : el.kind === 'shape' ? el.shape : el.chart;
      if (!block.float) lo = hi = block.width;
    }
    if (lo > minPt) minPt = lo;
    if (hi > maxPt) maxPt = hi;
  }
  return { minPt, maxPt };
}

/**
 * A paragraph's narrowest and widest setting: its longest unbreakable piece (a
 * word, which may run across runs, the part of one up to a hyphen, an
 * ideograph, an inline picture), and its longest line with no wrapping. The
 * first line stands at the first-line indent, the rest at the left one. A word
 * is reckoned at whichever indent leaves it more room: all_gaps_word.docx sets
 * "4 ½ pt" with a 72pt hanging indent in a 51.6pt column Word did not widen.
 */
function paragraphContentWidths(
  paragraph: Paragraph,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
): CellContentWidths {
  let line = 0;
  let firstLine: number | undefined;
  let otherLines = 0;
  let word = 0;
  let widestWord = 0;
  // The last run ended inside a word, so the next run's first piece joins it.
  let inWord = false;
  const endWord = (): void => {
    if (word > widestWord) widestWord = word;
    word = 0;
    inWord = false;
  };
  const endLine = (): void => {
    endWord();
    if (firstLine === undefined) firstLine = line;
    else if (line > otherLines) otherLines = line;
    line = 0;
  };
  for (const run of paragraph.runs) {
    if (run.pageBreak || run.columnBreak) endLine();
    if (run.inlineImage) {
      endWord();
      word = run.inlineImage.width;
      inWord = true;
      line += word;
      endWord();
      continue;
    }
    if (run.math || run.text.length === 0) continue;
    const resolved = resolveRunProperties(run.properties, paragraph.properties, options.styles);
    const primary = runFontKeyAndParsed(
      options,
      resolved.fontFamily.ascii,
      resolved.bold,
      resolved.italic,
    );
    const faces = runFaces(
      options,
      resolved,
      primary,
      run.text,
      run.listMarker === true,
      run.symbolsRead === true,
    );
    const measure = (text: string): number => {
      let total = 0;
      for (const span of faceSpans(faces, text)) {
        total +=
          lookupFont(fontResources, span.fontKey).measure.textWidthPt(
            span.text,
            resolved.fontSizePt,
          ) * (span.synthetic?.widthScale ?? 1);
      }
      return total * (resolved.widthScale ?? 1);
    };
    run.text.split('\n').forEach((part, k) => {
      if (k > 0) endLine();
      tokenizeText(part).forEach((tok, t) => {
        if (tok.isSpace) {
          // A tab is at least a space wide; where it ends depends on the stops.
          line += measure(tok.tab ? ' ' : tok.text);
          endWord();
          return;
        }
        // Pieces of one run are separate boxes (ideographs break between
        // them); a run's first piece carries on the word the last one ended.
        if (t > 0) endWord();
        for (const piece of hyphenPieces(tok.text)) {
          const w = measure(piece.text);
          line += w;
          word += w;
          inWord = true;
          if (piece.breakAfter) endWord();
        }
      });
    });
  }
  endLine();
  const pp = resolveParagraphProperties(paragraph.properties, options.styles);
  const left = Math.max(0, pp.indentLeft);
  const right = Math.max(0, pp.indentRight);
  const first = Math.max(0, pp.indentLeft + pp.indentFirstLine);
  return {
    minPt: widestWord + Math.min(left, first) + right,
    maxPt: Math.max((firstLine ?? 0) + first, otherLines > 0 ? otherLines + left : 0) + right,
  };
}

/** A word cut after each hyphen a line may break at (see `HYPHENS`, `SOFT_HYPHEN`). */
function hyphenPieces(text: string): Array<{ text: string; breakAfter: boolean }> {
  const out: Array<{ text: string; breakAfter: boolean }> = [];
  let buf = '';
  for (const ch of text) {
    buf += ch;
    if (ch === SOFT_HYPHEN || HYPHENS.has(ch.codePointAt(0)!)) {
      out.push({ text: buf, breakAfter: true });
      buf = '';
    }
  }
  if (buf) out.push({ text: buf, breakAfter: false });
  return out;
}

// Nested tables measured for the autofit of the table they stand in, per
// layout (the font resources are one layout's), so a deep nest is not
// re-measured at every level.
const nestedWidths = new WeakMap<ReadonlyMap<string, FontResource>, WeakMap<Table, number>>();

/**
 * How much of a cell a table nested in it takes: the width of its columns
 * plus its indent. A table sized as a share of its cell fits whatever it gets,
 * so it asks for nothing (Word: a 2in fixed table in an autofit cell made the
 * column 2in and its margins).
 */
function nestedTableWidth(
  table: Table,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  contentWidth: number,
): number {
  if (table.properties.float || table.properties.widthType === 'pct') return 0;
  let cache = nestedWidths.get(fontResources);
  if (!cache) nestedWidths.set(fontResources, (cache = new WeakMap()));
  const hit = cache.get(table);
  if (hit !== undefined) return hit;
  const widths = computeColumnWidths(table, options, fontResources, contentWidth);
  const w = widths.reduce((s, v) => s + v, 0) + Math.max(0, table.properties.indentPt ?? 0);
  cache.set(table, w);
  return w;
}

// Recover the integer twips behind a Pt grid column. Grid ratios and sums were
// historically computed on the raw ints; float-summing the Pt values instead
// would drift in the last ulp and break the byte-identical gate.
function gridColTwips(table: Table): Array<number> {
  return table.grid.map((w) => Math.round(w * 20));
}

/**
 * §17.4.53 — column widths taken from the cells' own `w:tcW` for a table laid
 * out `fixed`. Each cell shares its preferred width over the columns it spans
 * and the widest claim wins; a column nobody declares keeps its grid share.
 * Returns `undefined` (⇒ the grid decides) unless the table says `fixed` and
 * enough of it is declared to trust.
 */
function declaredColumnWidths(
  table: Table,
  colCount: number,
  contentWidth: number,
  // The grid does not reach every column the rows use, so it cannot be the
  // answer whatever the layout mode says.
  gridShort = false,
): Array<number> | undefined {
  if (table.properties.layout !== 'fixed' && !gridShort) return undefined;
  const target = totalTableTarget(table, contentWidth);
  const declaredWidth = (cell: TableCell): number | undefined => {
    const p = cell.properties;
    if (p.widthFraction !== undefined) return p.widthFraction * target;
    if (p.width !== undefined && p.widthType !== 'auto' && p.widthType !== 'nil') return p.width;
    return undefined;
  };
  const claimed = new Array<number>(colCount).fill(0);
  const spanning: Array<{ start: number; span: number; widthPt: number }> = [];
  let anyDeclared = false;
  // How far the rows that actually divide the table reach. A grid column past
  // that is Word's own bookkeeping, touched only by a caption row spanning the
  // lot: fdo38414.docx carries a twelfth of an inch of it, and giving it width
  // hung that one row out past every other.
  let reach = 0;
  for (const row of table.rows) {
    if (row.cells.length < 2) continue;
    let span = row.properties.gridBefore ?? 0;
    for (const cell of row.cells) span += Math.max(1, cell.properties.colSpan ?? 1);
    if (span > reach) reach = span;
  }
  const phantomFrom = reach > 0 && reach < colCount ? reach : colCount;
  for (const row of table.rows) {
    let colIdx = row.properties.gridBefore ?? 0;
    for (const cell of row.cells) {
      const span = Math.max(1, cell.properties.colSpan ?? 1);
      const widthPt = declaredWidth(cell);
      if (widthPt !== undefined && widthPt > 0) {
        anyDeclared = true;
        // A cell that spans columns says nothing about any ONE of them — only
        // about their sum. Sharing it out per column instead let the full-width
        // caption row of fdo38414.docx overrule every column above it.
        if (span === 1) {
          if (widthPt > claimed[colIdx]!) claimed[colIdx] = widthPt;
        } else {
          spanning.push({ start: colIdx, span, widthPt });
        }
      }
      colIdx += span;
    }
  }
  if (!anyDeclared) return undefined;
  // A span's width is a floor under the columns it covers: whatever it asks for
  // beyond what they already claim goes to the ones still undecided, or is
  // shared out when every one of them is settled.
  for (const s of spanning) {
    const end = Math.min(s.start + s.span, phantomFrom);
    let have = 0;
    const blank: Array<number> = [];
    for (let i = s.start; i < end; i++) {
      have += claimed[i]!;
      if (claimed[i]! === 0) blank.push(i);
    }
    const deficit = s.widthPt - have;
    if (deficit <= 0) continue;
    if (blank.length > 0) {
      const each = deficit / blank.length;
      for (const i of blank) claimed[i] = each;
    } else if (have > 0) {
      for (let i = s.start; i < end; i++) claimed[i] = claimed[i]! * (s.widthPt / have);
    }
  }
  // Columns still undeclared take their grid share of whatever the table has
  // left over, so a partly-declared table keeps its overall width.
  const gridTwips = gridColTwips(table);
  const rest: Array<number> = [];
  let claimedTotal = 0;
  for (let i = 0; i < phantomFrom; i++) {
    if (claimed[i]! > 0) claimedTotal += claimed[i]!;
    else rest.push(i);
  }
  if (rest.length > 0) {
    const leftover = Math.max(0, target - claimedTotal);
    const restGrid = rest.reduce((s, i) => s + (gridTwips[i] ?? 0), 0);
    for (const i of rest) {
      claimed[i] =
        restGrid > 0 ? ((gridTwips[i] ?? 0) / restGrid) * leftover : leftover / rest.length;
    }
  }
  const total = claimed.reduce((s, w) => s + w, 0);
  if (total <= 0) return undefined;
  // Declared widths are taken as authored: only a table that asks for more than
  // it has is pulled in, and one that asks for less keeps the gap the author
  // left rather than being stretched to the margin.
  const scale = total > target ? target / total : 1;
  return claimed.map((w) => w * scale);
}

function gridWidthsScaled(table: Table, contentWidth: number, colCount: number): Array<number> {
  const gridTwips = gridColTwips(table);
  const totalGridTwips = gridTwips.reduce((s, w) => s + w, 0);
  if (totalGridTwips > 0) {
    const target = totalTableTarget(table, contentWidth);
    return gridTwips.map((w) => (w / totalGridTwips) * target);
  }
  const each = contentWidth / colCount;
  return new Array<number>(colCount).fill(each);
}

function totalTableTarget(table: Table, contentWidth: number): number {
  const explicit = explicitTableTargetWidth(table, contentWidth);
  if (explicit !== undefined && explicit > 0) return explicit;
  const sum = gridColTwips(table).reduce((s, g) => s + g, 0);
  if (sum > 0) return sum * TWIP_TO_PT;
  return contentWidth;
}

function explicitTableTargetWidth(table: Table, contentWidth: number): number | undefined {
  const w = table.properties.widthPt;
  const type = table.properties.widthType;
  if (w !== undefined && w > 0 && type === 'dxa') return w;
  const f = table.properties.widthFraction;
  if (f !== undefined && type === 'pct') return f * contentWidth;
  return undefined;
}

function measureSingleLine(
  paragraph: Paragraph,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
): number {
  let total = 0;
  for (const run of paragraph.runs) {
    const resolved = resolveRunProperties(run.properties, paragraph.properties, options.styles);
    // The same resolution every other phase uses (embedded → per-family →
    // base registry). The old direct registry lookup keyed fontResources by
    // bare variant — with registriesByFamily/embeddedFonts those keys do not
    // exist, so table auto-layout measured with the wrong font or crashed.
    const primary = runFontKeyAndParsed(
      options,
      resolved.fontFamily.ascii,
      resolved.bold,
      resolved.italic,
    );
    // …and each character in the face that draws it (see {@link runFaces}).
    for (const span of faceSpans(
      runFaces(
        options,
        resolved,
        primary,
        run.text,
        run.listMarker === true,
        run.symbolsRead === true,
      ),
      run.text,
    )) {
      total +=
        lookupFont(fontResources, span.fontKey).measure.textWidthPt(
          span.text,
          resolved.fontSizePt,
        ) *
        (span.synthetic?.widthScale ?? 1) *
        (resolved.widthScale ?? 1);
    }
  }
  return total;
}

/**
 * The vertical rule at each grid edge of a laid-out row, undefined where
 * none stands: a cell's left at the edge it starts on, its right at the one
 * it ends on, the heavier where two cells meet.
 *
 * @param cells    The row's cells, their borders resolved.
 * @param colCount The table's grid columns.
 * @returns One rule, or none, for each of the `colCount + 1` edges.
 */
function gridVerticals(
  cells: ReadonlyArray<CellLayout>,
  colCount: number,
): Array<Border | undefined> {
  const out = new Array<Border | undefined>(colCount + 1).fill(undefined);
  for (const c of cells) {
    const end = Math.min(colCount, c.colStart + c.colSpan);
    out[c.colStart] = heavierBorder(out[c.colStart], c.borders.left);
    out[end] = heavierBorder(out[end], c.borders.right);
  }
  return out;
}

/**
 * The above-neighbour a cell resolves its top edge against.
 *
 * A spanning cell covers several columns and paints ONE top across all of them,
 * so taking the first column's neighbour throws away any rule the others
 * declare. tdf100034.xlsx rules the bottom of its two header cells, and a label
 * overflowing from two columns to their left spanned over both and wiped that
 * rule off the page. Take the heaviest bottom under the span instead — it is
 * the one edge the span can draw, so it should be the strongest claim on it.
 */
function aboveOfSpan(
  aboveBordersByCol: ReadonlyArray<CellBorders | undefined>,
  colIdx: number,
  span: number,
): CellBorders | undefined {
  const first = aboveBordersByCol[colIdx];
  if (span <= 1) return first;
  let bottom = first?.bottom;
  for (let k = 1; k < span; k++) {
    const b = aboveBordersByCol[colIdx + k]?.bottom;
    if (heavierBorder(bottom, b) === b) bottom = b;
  }
  if (bottom === first?.bottom) return first;
  return { ...first, ...(bottom ? { bottom } : {}) };
}

/**
 * The top of a cell spanning columns in a Word table, column by column: the
 * cell's own top against the bottom of the cell above each column, runs of
 * columns that come to the same rule made one piece. Undefined where they all
 * come to one rule.
 *
 * Word rules the edge column by column. Measured on our own probe, a cell
 * spanning three columns under cells that state a 0.5pt red bottom, a 3pt
 * blue one and none is ruled red, blue and not at all, and a box around the
 * middle cell above leaves its bottom under that cell alone. With a 1pt green
 * top of its own the span is ruled green, blue, green; under a table insideH,
 * black, blue, black. aboveOfSpan drew the heaviest of them across the whole
 * span: tdf123705 ruled the full width of the page under two boxes.
 *
 * @param ownTop       The span's own top, or the table's insideH it takes.
 * @param aboveByCol   The borders of the cell above each grid column.
 * @param insideH      The table's insideH, the bottom of a cell above that
 *                     states none.
 * @param columnWidths The grid's column widths, in points.
 * @param colIdx       The span's first column.
 * @param span         How many columns it spans.
 * @returns The pieces, left to right, or undefined.
 */
function topSegmentsOf(
  ownTop: Border | undefined,
  aboveByCol: ReadonlyArray<CellBorders | undefined>,
  insideH: Border | undefined,
  columnWidths: ReadonlyArray<number>,
  colIdx: number,
  span: number,
): Array<TopSegment> | undefined {
  const same = (a: Border | undefined, b: Border | undefined): boolean =>
    a === b ||
    (a !== undefined &&
      b !== undefined &&
      a.style === b.style &&
      a.width === b.width &&
      a.colorHex === b.colorHex);
  const out: Array<{ -readonly [K in keyof TopSegment]: TopSegment[K] }> = [];
  let offsetPt = 0;
  for (let k = 0; k < span && colIdx + k < columnWidths.length; k++) {
    const above = aboveByCol[colIdx + k];
    const border = heavierBorder(ownTop, above ? (above.bottom ?? insideH) : undefined);
    const widthPt = columnWidths[colIdx + k]!;
    const last = out[out.length - 1];
    if (last && same(last.border, border)) {
      last.widthPt += widthPt;
      last.toEdge = colIdx + k + 1;
    } else {
      out.push({
        offsetPt,
        widthPt,
        fromEdge: colIdx + k,
        toEdge: colIdx + k + 1,
        ...(border ? { border } : {}),
      });
    }
    offsetPt += widthPt;
  }
  return out.length > 1 ? out : undefined;
}

/**
 * A cell's top at its left or right end: its first or last piece where it
 * has them (CellLayout.topSegments).
 *
 * @param cell The laid-out cell.
 * @param end  Which end.
 * @returns The rule, or undefined where none stands there.
 */
function topBorderAt(cell: CellLayout, end: 'start' | 'end'): Border | undefined {
  const segs = cell.topSegments;
  if (!segs || segs.length === 0) return cell.borders.top;
  return (end === 'start' ? segs[0] : segs[segs.length - 1])!.border;
}

function layoutTableRow(
  row: TableRow,
  rowIdx: number,
  rowCount: number,
  colCount: number,
  tableProps: TableProperties,
  columnWidthsPt: ReadonlyArray<number>,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  rowMergeRoles: ReadonlyArray<MergeRole>,
  aboveBordersByCol: ReadonlyArray<CellBorders | undefined>,
  spanHeightsPt: ReadonlyArray<number | undefined> = [],
): RowLayout {
  const cells: Array<CellLayout> = [];
  const columnXOffsets: Array<number> = [];
  // §17.4.14 `w:gridBefore` — the row starts this many grid columns in, and
  // those columns hold nothing at all. gridbefore.docx puts its one cell in the
  // third column of three, and started at the first it sat over the row below.
  const skip = Math.min(Math.max(0, row.properties.gridBefore ?? 0), columnWidthsPt.length);
  let cursorX = columnWidthsPt.slice(0, skip).reduce((sum, w) => sum + w, 0);
  let colIdx = skip;
  for (let cellIdx = 0; cellIdx < row.cells.length; cellIdx++) {
    const cell = row.cells[cellIdx]!;
    const span = Math.max(1, cell.properties.colSpan ?? 1);
    let widthPt = 0;
    for (let k = 0; k < span && colIdx + k < columnWidthsPt.length; k++) {
      widthPt += columnWidthsPt[colIdx + k]!;
    }
    // A text-overflow span is wider than the box the cell's own fill and rules
    // belong in (CellProperties.paintColumns).
    const paintSpan = Math.min(span, Math.max(1, cell.properties.paintColumns ?? span));
    // …at the span's far end, when the text ran leftwards out of its cell.
    const paintFrom = cell.properties.paintAtEnd === true ? span - paintSpan : 0;
    let paintWidthPt = 0;
    let paintOffsetPt = 0;
    for (let k = 0; k < paintFrom + paintSpan && colIdx + k < columnWidthsPt.length; k++) {
      if (k < paintFrom) paintOffsetPt += columnWidthsPt[colIdx + k]!;
      else paintWidthPt += columnWidthsPt[colIdx + k]!;
    }
    columnXOffsets.push(cursorX);
    const mergeRole = rowMergeRoles[cellIdx] ?? 'standalone';
    // The cell to the left, which takes the table's inside edge for its right
    // when it states no borders of its own.
    const leftNeighbor =
      cellIdx > 0 ? (row.cells[cellIdx - 1]!.properties.borders ?? {}) : undefined;
    const cellLayout = layoutTableCell(
      cell,
      tableProps,
      widthPt,
      options,
      fontResources,
      imageResources,
      rowIdx,
      colIdx,
      span,
      rowCount,
      colCount,
      mergeRole,
      leftNeighbor,
      aboveOfSpan(aboveBordersByCol, colIdx, span),
      // A vertical merge's cell, the height its rows state together.
      spanHeightsPt[cellIdx] ?? row.properties.height,
    );
    const topSegments =
      options.typesetBy === 'word' && rowIdx > 0 && span > 1 && cellLayout.borders.top
        ? topSegmentsOf(
            cell.properties.borders?.top ?? tableProps.borders?.insideH,
            aboveBordersByCol,
            tableProps.borders?.insideH,
            columnWidthsPt,
            colIdx,
            span,
          )
        : undefined;
    const laidCell = topSegments ? { ...cellLayout, topSegments } : cellLayout;
    cells.push(
      paintWidthPt < widthPt
        ? { ...laidCell, paintWidthPt, ...(paintOffsetPt > 0 ? { paintOffsetPt } : {}) }
        : laidCell,
    );
    cursorX += widthPt;
    colIdx += span;
  }
  const bands =
    options.typesetBy === 'word' ? withBorderBands(cells, rowIdx === rowCount - 1) : undefined;
  const bandSpread = bands && (bands.topPt > 0 || bands.bottomPt > 0) ? bands : undefined;
  if (bandSpread) cells.splice(0, cells.length, ...bandSpread.cells);
  const borderBands = bandSpread
    ? { borderBands: { topPt: bandSpread.topPt, bottomPt: bandSpread.bottomPt } }
    : {};
  let heightPt = 0;
  // A cell that starts a vertical merge is as tall as its content, but that
  // content has EVERY row of the merge to sit in — the row it starts in does
  // not have to hold it alone. Counting it here made fdo38414.docx's first row
  // six lines deep and pushed the rest of the table half a page down; the
  // table pass below grows the merge's LAST row if the run comes up short.
  for (const c of cells) {
    if (c.mergeRole === 'start') continue;
    if (c.totalHeightPt > heightPt) heightPt = c.totalHeightPt;
  }
  if (row.properties.height && row.properties.heightRule === 'exact') {
    // §17.4.81 — the rule above a pinned row is inside its height, the
    // table's bottom edge under its last row is not. Word, under 3pt rules:
    // 34pt rows 33.98pt apart; the paragraph after the table 34.05pt below
    // the last row's text, which stands 3.2pt below the row's top — a 37.25pt
    // last row.
    heightPt = row.properties.height + (bandSpread ? bandSpread.bottomPt : 0);
    // A row pinned to a height keeps it, and what does not fit is CUT — Excel
    // and Word both clip a cell to its row rather than run it over the row
    // below. Drawing the overflow instead put tdf118668.xlsx's second lines on
    // top of the next row's text: a form of 9.75pt rows whose labels wrap.
    return {
      heightPt,
      cells: cells.map((c) => clipCellToHeight(c, heightPt)),
      columnXOffsets,
      rowIdx,
      rowCount,
      ...(row.properties.cantSplit ? { cantSplit: true } : {}),
      exactHeight: true,
      ...borderBands,
    };
  }
  // §17.4.81 — a minimum is the row's own, and the room its borders take
  // (withBorderBands) comes on top of it, as it does on top of a row's text.
  // Word, rows of one 13.4pt line under a 34pt minimum: 37.00pt apart under
  // 3pt rules, in compatibility modes 15, 14 and none alike, whether the rule
  // is the table's, the cell's own top or only the bottom of the cell above
  // it (LibreOffice gives that last one 34: tdf127814.docx's rows); 34.5pt
  // under 0.5pt rules. The last row has the table's bottom edge on top as
  // well: the paragraph after stands 36.4pt below its text, a 39.6pt row.
  const minHeightPt =
    row.properties.height && row.properties.heightRule === 'atLeast'
      ? row.properties.height + (bandSpread ? bandSpread.topPt + bandSpread.bottomPt : 0)
      : undefined;
  if (minHeightPt !== undefined) heightPt = Math.max(heightPt, minHeightPt);
  return {
    heightPt,
    cells,
    columnXOffsets,
    rowIdx,
    rowCount,
    ...(row.properties.cantSplit ? { cantSplit: true } : {}),
    ...(minHeightPt !== undefined ? { minHeightPt } : {}),
    ...borderBands,
  };
}

/**
 * §17.4.38 — a table row as Word sets it: every horizontal border takes the
 * room it is wide, the edge above a row in that row and the table's bottom
 * edge in its last one, and the text stands clear of it. Measured in Word for
 * Mac, a row of 11pt Calibri with no cell margins stands 13.44pt apart from
 * the next with no borders, 13.92 under 0.5pt ones, 14.94 under 1.5pt and
 * 16.43 under 3pt; a one-row table between two paragraphs adds its top and
 * its bottom border whole, 3pt each at 3pt. LibreOffice does the same. The
 * room is the widest border along the edge, and it goes into the cells' top
 * and bottom padding, which is what places their text and sizes the row.
 *
 * @param cells   The row's laid-out cells, their borders resolved.
 * @param lastRow Whether the row is the table's last, whose bottom border is
 *                the table's own.
 * @returns The cells with the room in their padding, and the room taken.
 */
function withBorderBands(
  cells: ReadonlyArray<CellLayout>,
  lastRow: boolean,
): { cells: Array<CellLayout>; topPt: number; bottomPt: number } {
  let topPt = 0;
  let bottomPt = 0;
  for (const c of cells) {
    topPt = Math.max(topPt, borderWeight(c.borders.top));
    if (lastRow) bottomPt = Math.max(bottomPt, borderWeight(c.borders.bottom));
  }
  return {
    cells: cells.map((c) => ({
      ...c,
      padTopPt: c.padTopPt + topPt,
      padBottomPt: c.padBottomPt + bottomPt,
      totalHeightPt: c.totalHeightPt + topPt + bottomPt,
    })),
    topPt,
    bottomPt,
  };
}

/**
 * A cell with only the lines that fit inside `heightPt`.
 *
 * Whole lines only: half a line of text reads as a rendering fault, where a
 * missing one reads as the clipping it is. A cell that already fits, or whose
 * first line does not, is returned untouched — the first line always draws, as
 * it does in Excel.
 *
 * @param cell     The laid-out cell.
 * @param heightPt The row's pinned height.
 * @returns The cell, clipped.
 */
function clipCellToHeight(cell: CellLayout, heightPt: number): CellLayout {
  const room = heightPt - cell.padTopPt - cell.padBottomPt;
  if (cell.lines.length <= 1 || cell.contentHeightPt <= room) return cell;
  const kept: Array<Line> = [];
  let used = 0;
  for (const line of cell.lines) {
    const h = computeLineHeight(line, line.resolved);
    // A line stays while its BASELINE is in the row: what hangs below it, a
    // hair of descender, is cut by the cell's own box, the way Excel and
    // LibreOffice cut it. Dropped whole for being a fifth of a point too tall,
    // the second line of formats.xlsx's "Hello, / Calc!" vanished from the
    // 23.85pt row its two lines of Arial 10 are set in.
    const below = line.metricDescentPt ?? line.maxFontSizePt * 0.2;
    if (kept.length > 0 && used + h - below > room) break;
    kept.push(line);
    used += h;
  }
  return { ...cell, lines: kept, contentHeightPt: used, ...(used > room ? { clipped: true } : {}) };
}

/**
 * The one run a picture BLOCK is made of, so a context that lays out paragraphs
 * (a table cell) can draw it without a block path of its own.
 *
 * @param image The image block.
 * @returns A run carrying it as an inline picture.
 */
function imageRun(image: ImageBlock): Paragraph['runs'][number] {
  return {
    text: '',
    properties: {},
    inlineImage: {
      ...(image.resource ? { resource: image.resource } : {}),
      ...(image.outline ? { outline: image.outline } : {}),
      ...(image.wash ? { wash: image.wash } : {}),
      width: image.width,
      height: image.height,
      ...(image.crop ? { crop: image.crop } : {}),
      ...(image.rotation60k ? { rotation60k: image.rotation60k } : {}),
      ...(image.flipH ? { flipH: true } : {}),
      ...(image.flipV ? { flipV: true } : {}),
      ...(image.effectExtent ? { effectExtent: image.effectExtent } : {}),
    },
  };
}

function layoutTableCell(
  cell: TableCell,
  tableProps: TableProperties,
  widthPt: number,
  options: StyledRenderOptions,
  fontResources: ReadonlyMap<string, FontResource>,
  imageResources: ReadonlyMap<string, ImageResource> | undefined,
  rowIdx: number,
  colStart: number,
  colSpan: number,
  rowCount: number,
  colCount: number,
  mergeRole: MergeRole,
  leftNeighborBorders?: CellBorders,
  aboveNeighborBorders?: CellBorders,
  statedRowHeightPt?: number,
): CellLayout {
  const cellMar = cell.properties.margins;
  const tableMar = tableProps.defaultCellMargins;
  const padTopPt = cellMar?.top ?? tableMar?.top ?? 0;
  const padBottomPt = cellMar?.bottom ?? tableMar?.bottom ?? 0;
  const colEnd = colStart + colSpan - 1;
  const { borders, pageTop, pageBottom } = resolveCellBorders(
    cell.properties.borders,
    tableProps.borders,
    rowIdx,
    colStart,
    colEnd,
    rowCount,
    colCount,
    mergeRole,
    leftNeighborBorders,
    aboveNeighborBorders,
  );
  const margin = (side: number | undefined): number =>
    side ?? DEFAULT_CELL_PADDING_TWIPS * TWIP_TO_PT;
  const padLeftBase = borderedCellInset(
    margin(cellMar?.left ?? tableMar?.left),
    borders.left,
    options,
  );
  const padRightBase = borderedCellInset(
    margin(cellMar?.right ?? tableMar?.right),
    borders.right,
    options,
  );
  // A conditional-format icon (E-SHEET SC1c) reserves a left gutter; the cell's
  // text is inset past it so the glyph and the value never overlap.
  const padLeftPt = padLeftBase + (cell.properties.icon ? CF_ICON_GUTTER_PT : 0);
  // A data-validation dropdown is NOT laid out. The arrow is a selection
  // affordance: it appears when a cell is selected and neither Excel nor
  // LibreOffice ever prints it. Drawing it put a grey button inside printed
  // table cells, and its gutter and minimum height pushed tdf58243.xlsx onto a
  // third page the reference fits in two. CellProperties.dropdown survives for
  // the HTML writer, which renders an interactive view rather than a page.
  const padRightPt = padRightBase;

  // §17.4.71 — a turned cell's lines run along its HEIGHT, which is what the
  // row is about to be sized from, so there is no measure to wrap them at yet:
  // they are laid out unbroken and the row grows to hold the longest.
  // PowerPoint instead breaks them at the height the row asks for and keeps it
  // (CellProperties.turnedMeasure): tdf100926's 119 pt header row stays 119 pt
  // with its turned text in two lines, where LibreOffice grows it to 204.
  const turned =
    mergeRole === 'middle' || mergeRole === 'end' ? undefined : cell.properties.textDirection;
  const innerWidth = Math.max(1, widthPt - padLeftPt - padRightPt);
  const turnedWidth =
    cell.properties.turnedMeasure === 'row' && statedRowHeightPt !== undefined
      ? Math.max(1, statedRowHeightPt - padTopPt - padBottomPt)
      : NO_WRAP_MEASURE_WIDTH;
  // A stacked cell (CellProperties.stacked) is set a character to a line, its
  // columns made of those lines once they are laid.
  const stacked =
    turned === undefined &&
    cell.properties.stacked === true &&
    mergeRole !== 'middle' &&
    mergeRole !== 'end';
  const measureWidth = turned ? turnedWidth : stacked ? STACKED_MEASURE_PT : innerWidth;
  const lines: Array<Line> = [];
  const nestedTables: Array<{ block: TableBlock; afterLine: number }> = [];
  const cellShapes: Array<{ block: ShapeBlockLaidOut; afterLine: number }> = [];
  const cellFloats: Array<CellFloat> = [];
  // §17.3.1.33 — the gap a paragraph keeps from the one above it, by the index
  // of the line it opens with. A cell's lines are one flat list, so the gaps
  // ride beside them: counted in the height but never drawn, the two paragraphs
  // in each cell of negative-cell-margin-twips.docx ran together and the space
  // they should have been given piled up under the last one.
  const lineGaps = new Map<number, number>();
  // Word 2013 on (mode 15) only: Word 2010 and before, and a document that
  // names no mode, break a row line by line, widow or not (Word for Mac).
  const rowWidows = (options.compatibilityMode ?? 0) >= 15;
  const widowParas: Array<number> = [];
  let paraOrdinal = 0;
  let contentHeightPt = 0;
  let clipped = false;
  let pendingGapPt = 0;
  // §17.3.1.24 — the room the box of the paragraph above takes under its text
  // (see BorderBox), which stacks with no spacing.
  let pendingRoomPt = 0;
  let afterPt = 0;
  // §17.3.1.24 — the box each line's paragraph makes, by line (see BorderBox).
  const lineBoxes = new Map<number, BorderBox>();
  const collapse = collapsesSpacing(options);
  const openParagraph = (spacingBeforePt: number, roomPt = 0): void => {
    // Word's, the larger of the two (see SpacingStack).
    const gap =
      (collapse ? Math.max(pendingGapPt, spacingBeforePt) : pendingGapPt + spacingBeforePt) +
      pendingRoomPt +
      roomPt;
    pendingGapPt = 0;
    pendingRoomPt = 0;
    if (gap <= 0) return;
    lineGaps.set(lines.length, (lineGaps.get(lines.length) ?? 0) + gap);
    contentHeightPt += gap;
  };
  // Continuation cells (vMerge=continue) render no content — their text lives
  // in the 'start' cell above.
  // The paragraph just laid out, while nothing else has come between it and
  // the next element.
  let abovePara: ParagraphBlock | undefined;
  if (mergeRole !== 'middle' && mergeRole !== 'end') {
    // A spreadsheet cell that does not ask to wrap never does (see below).
    const noWrap = cell.properties.noWrap === true;
    // The cell's paragraphs laid out first, for the box a bordered one makes to
    // see the paragraph after it: Word sets a cell's as the body's (fn-bdr2
    // kA–kG).
    const paraBlocks = cell.content.map((el) =>
      el.kind === 'paragraph'
        ? layoutParagraphBlock(
            el.paragraph,
            options,
            fontResources,
            imageResources,
            noWrap ? NO_WRAP_MEASURE_WIDTH : measureWidth,
          )
        : undefined,
    );
    const boxes = borderBoxes(paraBlocks);
    for (const [elIdx, el] of cell.content.entries()) {
      const above = abovePara;
      abovePara = undefined;
      if (el.kind === 'paragraph') {
        // A spreadsheet cell that does not ask to wrap never does: the text runs
        // as far as its box allows and the rest is cut. Only the layout knows
        // where that falls — it has the font metrics and the resolved width — so
        // the projection marks the cell and the layout does the cutting.
        //
        // It has to cut at the GLYPH, though. Taking the line breaker's first
        // line instead looks equivalent and is not: the breaker only breaks at
        // spaces, so a string a hair too wide loses its whole last word rather
        // than its last letter. tdf82984's "Carta geologica - litologica" came
        // out as "Carta" where every other reader shows "Carta geol" — 22pt of
        // white space in a column whose neighbours run full. So measure the
        // whole line, then trim it to the box.
        const block = paraBlocks[elIdx]!;
        // Up to the cell's right EDGE, not to its inner box: the right padding
        // keeps wrapped text off the border, but a clip is the border. Excel and
        // LibreOffice both run the text to it — measured against the inner box
        // instead, tdf167019's dates lost their last digit and printed
        // "25/10/201".
        const cutAt = widthPt - padLeftPt;
        // §18.8.31 `*x` — a line its number format fills runs from edge to edge
        // of the room it is set in, which only now is known.
        const room = innerWidth - block.resolved.indentLeft - block.resolved.indentRight;
        const filled = block.lines.map((line) => fillCellLine(line, room));
        if (noWrap && (filled[0]?.contentWidthPt ?? 0) > cutAt) clipped = true;
        const keep =
          cell.properties.showHashes === true
            ? filled.slice(0, 1).map((line) => hashFill(line, innerWidth))
            : noWrap
              ? oneLineInBox(filled, cutAt, innerWidth, cell.properties.hashOnOverflow === true)
              : filled;
        // §17.4.20 — a cell that hides its end-of-cell mark contributes no
        // height for an EMPTY paragraph: the mark is all such a line holds.
        const markOnly =
          cell.properties.hideMark === true && el.paragraph.runs.every((r) => r.text === '');
        // §17.3.1.9 — a list in a cell sits together as it does in the body
        // (see contextualDrop). Applied to the body alone, the items of a list
        // set in a borderless one-cell table — a common way to lay out a form —
        // each stood 8pt from the next where Word and LibreOffice set none.
        const drop = above ? contextualDrop(above, block) : KEEP_BOTH;
        if (drop.after) pendingGapPt = 0;
        const box = markOnly ? undefined : boxes[elIdx];
        if (!markOnly) openParagraph(drop.before ? 0 : block.spacingBeforePt, box?.topPt);
        // A heading in a cell opens an outline item as one in the body does:
        // Word gives it its level (a Heading 1 in a cell reads as level 1) and
        // LibreOffice bookmarks it. Its first line carries the item to the
        // page it is printed on.
        const seed = keep.length > 0 ? outlineSeedsOf(block.resolved, el.paragraph)[0] : undefined;
        const widow = rowWidows && !markOnly && block.resolved.widowControl ? paraOrdinal : -1;
        paraOrdinal++;
        for (const [i, line] of keep.entries()) {
          if (box) lineBoxes.set(lines.length, box);
          lines.push(i === 0 && seed ? { ...line, outline: seed } : line);
          widowParas.push(widow);
          if (!markOnly) contentHeightPt += computeLineHeight(line, block.resolved);
        }
        // The space AFTER is the gap before whatever follows — `openParagraph`
        // adds it there, together with that paragraph's own space before.
        // Added here as well, every gap inside a cell counted twice:
        // tdf119054.docx's 18pt-after headings made a 685pt cell 991pt tall,
        // more than the page it fits on, and the row was split where no reader
        // splits it.
        if (!markOnly) pendingGapPt = block.spacingAfterPt;
        if (box) pendingRoomPt = box.bottomPt;
        abovePara = block;
      } else if (el.kind === 'table') {
        // Nested table (a w:tbl inside this w:tc): lay it out within the cell's
        // inner width; it renders below the cell's paragraph lines.
        const nested = layoutTableBlock(
          el.table,
          options,
          fontResources,
          imageResources,
          innerWidth,
        );
        // Where it sits among the cell's lines: fdo53985.docx opens a cell
        // with a nested table and follows it with a paragraph, and drawing
        // every table after every line printed the two the wrong way round.
        nestedTables.push({ block: nested, afterLine: lines.length });
        contentHeightPt += nested.heightPt;
      } else if (el.kind === 'image' && !isOutOfFlowFloat(el.image.float)) {
        // A lone picture in a cell reaches the layout as an image BLOCK — the
        // reader collapses a paragraph whose only content is a drawing. A cell
        // lays out paragraphs, so it is laid out as the paragraph it came
        // from: one run holding the picture, which reserves its height on the
        // line and draws exactly as a picture beside text does.
        // form_footnotes.docx opens its visa form with a crest in the first
        // cell of the header table, and we printed the form without it.
        const block = layoutParagraphBlock(
          { properties: el.image.paragraphProperties, runs: [imageRun(el.image)] },
          options,
          fontResources,
          imageResources,
          innerWidth,
        );
        openParagraph(block.spacingBeforePt);
        paraOrdinal++;
        for (const line of block.lines) {
          lines.push(line);
          widowParas.push(-1);
          contentHeightPt += computeLineHeight(line, block.resolved);
        }
        // Its space after is the gap before whatever follows, as a paragraph's
        // is; counted here as well, it stood twice under the picture.
        pendingGapPt = block.spacingAfterPt;
      } else if (el.kind === 'shape' && !isOutOfFlowFloat(el.shape.float)) {
        // …and a lone SHAPE in a cell reaches the layout the same way. It is
        // not a run — a drawing that is a group or a text box has no inline
        // form — so it rides beside the cell's lines the way a nested table
        // does. shape-in-floattable.docx puts its whole diagram in one cell
        // and we printed an empty page.
        const block = layoutShapeBlock(
          el.shape,
          options,
          fontResources,
          imageResources,
          innerWidth,
        );
        openParagraph(block.spacingBeforePt);
        cellShapes.push({ block, afterLine: lines.length });
        contentHeightPt += block.heightPt;
        pendingGapPt = block.spacingAfterPt;
      }
      // §20.4.2.4 with `layoutInCell` — a drawing ANCHORED in the cell rather
      // than standing in its flow. It keeps its own place, so it takes no room
      // in the cell and is drawn from the cell's box at pagination, where the
      // page position is known: fdo68607.docx hangs its title over the first
      // cell of the glossary and tdf129888dml.docx its page number over the
      // last, and both were dropped for having nowhere to stand.
      else if (el.kind === 'image' && isOutOfFlowFloat(el.image.float)) {
        cellFloats.push({
          block: layoutImageBlock(el.image, imageResources, innerWidth),
          afterLine: lines.length,
        });
      } else if (el.kind === 'shape' && isOutOfFlowFloat(el.shape.float)) {
        cellFloats.push({
          block: layoutShapeBlock(el.shape, options, fontResources, imageResources, innerWidth),
          afterLine: lines.length,
        });
      }
      // A chart inside a cell is not yet rendered.
    }
    // …and the space after the LAST paragraph, which nothing follows to claim
    // it: the cell is that much taller, even though no line stands there.
    contentHeightPt += pendingGapPt + pendingRoomPt;
    afterPt = pendingGapPt + pendingRoomPt;
  }
  // A worksheet's gridlines on a screen (TableProperties.gridlines): the edges
  // no border claims, round a cell no fill covers, and none inside a merge.
  // Each edge is ruled once — on the cell below it or to its right, and the
  // table's own bottom and right edges on the cells that bound it.
  const grid = tableProps.gridlines;
  const ruled =
    grid && !cell.properties.shading?.colorHex
      ? {
          ...(borders.top || mergeRole === 'middle' || mergeRole === 'end' ? {} : { top: grid }),
          ...(borders.left ? {} : { left: grid }),
          ...(borders.bottom ||
          rowIdx !== rowCount - 1 ||
          mergeRole === 'start' ||
          mergeRole === 'middle'
            ? {}
            : { bottom: grid }),
          ...(borders.right || colEnd !== colCount - 1 ? {} : { right: grid }),
        }
      : undefined;
  // A turned cell is as tall as its longest line is long, and its stack of
  // lines runs across the width instead. One broken at its row's height asks
  // for no more than that height: PowerPoint keeps the row whatever the turned
  // text holds, and a word our breaker leaves a hair too long for the line
  // (see withWideUnitsCut) runs past the margin rather than deepen the row.
  const longestPt = turned ? lines.reduce((a, l) => Math.max(a, l.contentWidthPt), 0) : 0;
  const alongPt =
    turnedWidth < NO_WRAP_MEASURE_WIDTH ? Math.min(longestPt, turnedWidth) : longestPt;
  const stack = stacked
    ? stackColumns(
        lines,
        statedRowHeightPt !== undefined
          ? Math.max(1, statedRowHeightPt - padTopPt - padBottomPt)
          : Number.POSITIVE_INFINITY,
      )
    : undefined;
  const heightPt = turned ? alongPt : stack ? stack.depthPt : contentHeightPt;
  const totalHeightPt =
    mergeRole === 'middle' || mergeRole === 'end' ? 0 : padTopPt + heightPt + padBottomPt;
  return {
    widthPt,
    padTopPt,
    padRightPt,
    padBottomPt,
    padLeftPt,
    borders: ruled ? { ...ruled, ...borders } : borders,
    ...(pageTop ? { pageTop } : {}),
    ...(pageBottom ? { pageBottom } : {}),
    ...(cell.properties.shading?.colorHex
      ? { shadingColorHex: cell.properties.shading.colorHex }
      : {}),
    ...(cell.properties.dataBar ? { dataBar: cell.properties.dataBar } : {}),
    ...(cell.properties.icon ? { icon: cell.properties.icon } : {}),
    ...(cell.properties.sparkline ? { sparkline: cell.properties.sparkline } : {}),
    ...(cell.properties.noteFlag ? { noteFlag: cell.properties.noteFlag } : {}),
    lines,
    ...(lineGaps.size > 0 ? { lineGaps } : {}),
    ...(lineBoxes.size > 0 ? { lineBoxes } : {}),
    ...(widowParas.some((w) => w >= 0) ? { widowParas } : {}),
    ...(afterPt > 0 ? { afterPt } : {}),
    ...(nestedTables.length > 0 ? { nestedTables } : {}),
    ...(cellShapes.length > 0 ? { shapes: cellShapes } : {}),
    ...(cellFloats.length > 0 ? { floats: cellFloats } : {}),
    contentHeightPt: heightPt,
    totalHeightPt,
    ...(turned ? { textDirection: turned } : {}),
    ...(turned && cell.properties.turnedMeasure === 'row' ? { stackAligned: true as const } : {}),
    ...(stack ? { stack: stack.columns } : {}),
    ...(cell.properties.verticalAlign ? { verticalAlign: cell.properties.verticalAlign } : {}),
    colStart,
    colSpan,
    mergeRole,
    ...(clipped ? { clipped: true } : {}),
  };
}

// ECMA-376 Part 1 §17.4.39 — cell border resolution.
// Outer cell edges inherit from the table's top/bottom/left/right; internal
// edges inherit from insideH (horizontal) and insideV (vertical). No default
// fallback: if neither cell nor table specifies a border, none is drawn.
//
// For vMerge cells (mergeRole != 'standalone') we suppress the borders that
// would split the merge group — middle/end cells lose their top, start/middle
// cells lose their bottom. Span cells use colStart/colEnd to decide first/last
// column status so a right border still snaps to the last spanned column.
// Style precedence for breaking a same-width border conflict (CSS border-collapse
// / §17.4 ordering): a heavier line style wins.
const BORDER_STYLE_RANK: Readonly<Record<BorderStyle, number>> = {
  double: 5,
  thick: 4,
  single: 3,
  dashed: 2,
  dashSmallGap: 2,
  dashDot: 2,
  dashDotDot: 2,
  dotted: 1,
  none: 0,
};

// Effective weight of a border for conflict resolution: its width in points
// point (default 4 = ½pt), or 0 when absent / explicitly 'none'.
function borderWeight(b: Border | undefined): number {
  if (!b || b.style === 'none') return 0;
  return b.width ?? 0.5;
}

// §17.4 — the winner of a shared cell edge: the heavier border, ties broken by
// style precedence. A side with weight 0 (absent or 'none') loses to any real
// border; if both are empty the edge stays unbordered.
function heavierBorder(a: Border | undefined, b: Border | undefined): Border | undefined {
  const wa = borderWeight(a);
  const wb = borderWeight(b);
  if (wa !== wb) return wa > wb ? a : b;
  if (wa === 0) return undefined;
  return BORDER_STYLE_RANK[a!.style] >= BORDER_STYLE_RANK[b!.style] ? a : b;
}

function resolveCellBorders(
  cellBorders: CellBorders | undefined,
  tableBorders: CellBorders | undefined,
  rowIdx: number,
  colStart: number,
  colEnd: number,
  rowCount: number,
  colCount: number,
  mergeRole: MergeRole,
  leftNeighbor?: CellBorders,
  aboveNeighbor?: CellBorders,
): { borders: CellBorders; pageTop?: Border; pageBottom?: Border } {
  const isFirstRow = rowIdx === 0;
  const isLastRow = rowIdx === rowCount - 1;
  const isFirstCol = colStart === 0;
  const isLastCol = colEnd === colCount - 1;
  const out: { -readonly [K in keyof CellBorders]: CellBorders[K] } = {};
  // Each cell edge takes the cell's own specified border, inheriting the table
  // default (insideH/insideV for internal edges, top/left/bottom/right for the
  // table's outer edges) when the cell omits it.
  const ownTop = cellBorders?.top ?? (isFirstRow ? tableBorders?.top : tableBorders?.insideH);
  const ownBottom =
    cellBorders?.bottom ?? (isLastRow ? tableBorders?.bottom : tableBorders?.insideH);
  const ownLeft = cellBorders?.left ?? (isFirstCol ? tableBorders?.left : tableBorders?.insideV);
  const ownRight = cellBorders?.right ?? (isLastCol ? tableBorders?.right : tableBorders?.insideV);
  // §17.4 border-conflict resolution: an INTERNAL edge is shared by two cells and
  // drawn once (we draw it on the lower/right cell's top/left side). The two
  // facing borders compete — the heavier wins (§17.4.* table border conflict).
  // The neighbour's facing border also inherits the table's insideH/insideV,
  // a neighbour with no borders of its own too: Word draws the inside edge
  // between a cell whose top says none and the plain cell above it, and
  // leaves it out only where both say none.
  const aboveBottom = aboveNeighbor ? (aboveNeighbor.bottom ?? tableBorders?.insideH) : undefined;
  const leftRight = leftNeighbor ? (leftNeighbor.right ?? tableBorders?.insideV) : undefined;
  const top = isFirstRow ? ownTop : heavierBorder(ownTop, aboveBottom);
  const left = isFirstCol ? ownLeft : heavierBorder(ownLeft, leftRight);
  const bottom = ownBottom;
  const right = ownRight;
  const suppressTop = mergeRole === 'middle' || mergeRole === 'end';
  const suppressBottom = mergeRole === 'start' || mergeRole === 'middle';
  if (top && !suppressTop) out.top = top;
  if (bottom && !suppressBottom) out.bottom = bottom;
  if (left) out.left = left;
  if (right) out.right = right;
  // Where a page break cuts the table, each page's part of it is edged as a
  // table of its own: the cell keeps, beside the edges it meets its
  // neighbours on, the top and bottom it would have there (rowOnCarriedPage,
  // emitPageBottomEdge).
  const pageTop = cellBorders?.top ?? tableBorders?.top;
  const pageBottom = cellBorders?.bottom ?? tableBorders?.bottom;
  return {
    borders: out,
    ...(pageTop && !suppressTop ? { pageTop } : {}),
    ...(pageBottom && !suppressBottom ? { pageBottom } : {}),
  };
}

// Map a paragraph's resolved properties to a tagged-PDF structure type
// (ISO 32000-1 §14.8.4). A heading comes from the resolved outline level
// (w:outlineLvl, 0–8 → H1–H9 clamped to the H1–H6 range), or — when a heading
// style carried no outline level — from a "Heading N" / "Title" style id.
// Everything else is body text (P).
function paragraphStructType(resolved: ResolvedParagraphProperties): StructType {
  const lvl = headingLevelOf(resolved);
  return lvl !== undefined ? (`H${String(lvl)}` as StructType) : 'P';
}

/**
 * The structure of a table cell that holds a heading: one element per
 * paragraph under the cell's TH/TD, the heading's an Hn like one in the body.
 * Any other cell keeps its words in one P. A heading inside that P would be
 * body text to assistive technology, with no element of its own for its
 * outline item's `/SE` to name. H1–H6 are block-level elements (ISO 32000-1
 * §14.8.4.3.1 Table 334) and a cell is what groups them (§14.8.4.3.4
 * Table 337), so the paragraphs around the heading take a P each, in the
 * order they are read.
 *
 * @param builder  The structure tree being built.
 * @param cellNode The cell's TH/TD.
 * @param lines    The cell's lines, all of them, before the row is cut into pages.
 * @returns The element of each line, and the one the cell's other content
 *   (a nested table, a shape) belongs to; `undefined` for a cell with no heading.
 */
function cellParagraphNodes(
  builder: StructTreeBuilder,
  cellNode: StructNode,
  lines: ReadonlyArray<Line>,
): { byLine: Map<Line, number>; rest: number } | undefined {
  const opens = (line: Line, i: number): boolean => i === 0 || line.firstLine;
  if (!lines.some((line, i) => opens(line, i) && paragraphStructType(line.resolved) !== 'P')) {
    return undefined;
  }
  const byLine = new Map<Line, number>();
  let current = 0;
  let rest: number | undefined;
  for (const [i, line] of lines.entries()) {
    if (opens(line, i)) {
      const type = paragraphStructType(line.resolved);
      current = builder.create(type, cellNode).id;
      if (type === 'P') rest ??= current;
    }
    byLine.set(line, current);
  }
  return { byLine, rest: rest ?? byLine.get(lines[0]!)! };
}

// The document-outline items a paragraph opens (ISO 32000-1 §12.3.3): the
// entries it states (a sheet's, a slide's, a source PDF's bookmarks), or else
// the one a heading with something to say opens. A heading with no words opens
// none — LibreOffice drops an empty one too, and an item without a title is a
// blank line in the panel.
function outlineSeedsOf(
  resolved: ResolvedParagraphProperties,
  paragraph: Paragraph,
): ReadonlyArray<OutlineSeed> {
  const stated = (paragraph.outlineEntries ?? []).filter((e) => e.title.trim() !== '');
  if (stated.length > 0) {
    return stated.map((e) => ({
      title: e.title.trim(),
      level: Math.min(Math.max(1, Math.floor(e.level)), 9),
      stated: true,
      ...(e.open === false ? { open: false } : {}),
      ...(e.topPt !== undefined ? { topPt: e.topPt } : {}),
      ...(e.order !== undefined ? { order: e.order } : {}),
      ...(e.uri !== undefined ? { uri: e.uri } : {}),
    }));
  }
  const level = outlineLevelOf(resolved);
  if (level === undefined) {
    // A heading run in with the text after it (Word's style separator).
    const heading = paragraph.runInHeading;
    return heading !== undefined && heading.title !== '' ? [heading] : [];
  }
  const title = outlineTitleOf(paragraph.runs);
  return title !== '' ? [{ title, level }] : [];
}

// The dominant natural language of a paragraph's text tokens (weighted by
// character count), or undefined when no run carries a w:lang. Drives the
// tagged-PDF per-element /Lang.
function dominantParagraphLang(lines: ReadonlyArray<Line>): string | undefined {
  const counts = new Map<string, number>();
  for (const line of lines) {
    for (const tok of line.tokens) {
      if (tok.kind !== 'text') continue;
      const l = tok.resolvedRun.lang;
      if (l) counts.set(l, (counts.get(l) ?? 0) + tok.text.length);
    }
  }
  let best: string | undefined;
  let bestN = 0;
  for (const [l, n] of counts) {
    if (n > bestN) {
      best = l;
      bestN = n;
    }
  }
  return best;
}

// Create a Figure structure node under the document root with non-empty /Alt.
// PDF/A-1a requires every Figure to carry alternate text; fall back to a generic
// label when the drawing has no docPr description. Returns the node id.
function createFigure(
  builder: StructTreeBuilder,
  alt: string | undefined,
  fallback: string,
): number {
  const node = builder.create('Figure', builder.root);
  node.alt = alt && alt.trim().length > 0 ? alt : fallback;
  return node.id;
}

// One open list level on the nesting stack: its L element and the most recent
// item's LBody (where a deeper nested list attaches).
interface ListFrame {
  readonly level: number;
  readonly numId: string;
  readonly listNode: StructNode;
  lbody: StructNode | null;
}

// Resolve the structure nodes for a list-item paragraph, growing/shrinking
// the open-list stack by nesting level (w:ilvl). Each item is L → LI →
// [Lbl +] LBody → P; a deeper level opens a nested L inside the parent item's
// LBody. `wantLbl` creates the marker's Lbl element (§14.8.4.3.3) — requested
// only when the first line will actually split its marker tokens out.
function listItemParagraphNode(
  builder: StructTreeBuilder,
  stack: Array<ListFrame>,
  list: { numId: string; level: number },
  wantLbl: boolean,
): { pId: number; lblId?: number } {
  const lvl = list.level;
  // Close any deeper levels, or a same-level list with a different numId.
  while (stack.length > 0) {
    const t = stack[stack.length - 1]!;
    if (t.level > lvl || (t.level === lvl && t.numId !== list.numId)) stack.pop();
    else break;
  }
  let frame = stack[stack.length - 1];
  if (!frame || frame.level < lvl) {
    // Open a new L: nested in the parent item's LBody, or at the document root.
    const parent = frame?.lbody ?? builder.root;
    const listNode = builder.create('L', parent);
    frame = { level: lvl, numId: list.numId, listNode, lbody: null };
    stack.push(frame);
  }
  const li = builder.create('LI', frame.listNode);
  const lblId = wantLbl ? builder.create('Lbl', li).id : undefined;
  const lbody = builder.create('LBody', li);
  frame.lbody = lbody;
  return {
    pId: builder.create('P', lbody).id,
    ...(lblId !== undefined ? { lblId } : {}),
  };
}

/**
 * A9 (oop-design §4.3): the page-assembly state machine, extracted verbatim from
 * `paginateSections`. One instance assembles all pages of a document: fields are
 * the former local state, methods the former closures — the block loop drives it.
 * Push order into `current`/`pages` IS the byte order of the emitted PDF, so the
 * bodies move unchanged.
 */
class PageAssembler {
  /**
   * @param sectionCtxs      The per-section render contexts, in order; assembly
   *                         starts on the first section's first page.
   * @param builder          The tagged-PDF structure builder, or `undefined` for
   *                         untagged output.
   * @param notes            The footnote plan (lazy per-section layout), or
   *                         `undefined` when there are none.
   * @param bookmarkPositions Out-param: bookmark name → its GoTo destination.
   */
  constructor(
    readonly sectionCtxs: ReadonlyArray<SectionRenderCtx>,
    readonly builder: StructTreeBuilder | undefined,
    readonly notes: NotePlan | undefined,
    readonly bookmarkPositions: Map<string, BookmarkPosition> | undefined,
    /** §17.2.1 — the resource name of a PICTURE page background, if any. */
    readonly backgroundImage?: { name: string; widthPt: number; heightPt: number },
  ) {
    this.ctx = sectionCtxs[0]!;
    this.pageStartCtx = this.ctx;
    this.pageNumber = this.ctx.properties.pageNumberStart ?? 1;
    this.cursorY = this.pageTopY();
    this.colStartY = this.cursorY;
    this.bandTopY = this.cursorY;
    this.bandLowY = undefined;
  }

  readonly pages: Array<LaidOutPage> = [];

  /**
   * The document outline's items as they are placed, by what opens each (see
   * {@link markOutline}); `undefined` when the document asked for none.
   */
  outlineMarks: Map<unknown, OutlineMark> | undefined;

  /**
   * Place an outline item on the page being assembled. One laid again under
   * the same key keeps its place in the order and takes the new position.
   *
   * @param key     What opens the item: a body block's index, a cell line's seed.
   * @param seed    The item's title and level.
   * @param xLeftPt The x its destination puts at the window's left edge.
   * @param yTopPt  The y-up point its destination puts at the window's top.
   * @param structId The structure node holding the heading's words, when tagging.
   */
  markOutline(
    key: unknown,
    seed: OutlineSeed,
    xLeftPt: number,
    yTopPt: number,
    structId?: number,
  ): void {
    this.outlineMarks?.set(key, {
      ...seed,
      pageIdx: this.pages.length,
      xLeftPt,
      yTopPt,
      ...(structId !== undefined ? { structId } : {}),
    });
  }

  ctx: SectionRenderCtx;
  secIdx = 0;
  pageInSection = 0;
  globalPageIdx = 0;
  /**
   * §17.6.12 — the number the NEXT page prints for a PAGE field. Counts up with
   * the pages and restarts wherever a section names a `w:pgNumType w:start`.
   */
  pageNumber = 1;
  current: Array<PageItem> = [];
  pendingPageBreak = false;
  cursorY: number;
  /** Whether paragraph spacing stacks as Word stacks it (see {@link SpacingStack}). */
  collapseSpacing = false;
  /**
   * Where the last block's space after ended, on which page, and how much of
   * it a paragraph right below may share — nothing once the cursor has moved
   * on, to a new column or page or past a table.
   */
  spacingMark:
    | { readonly y: number; readonly page: ReadonlyArray<PageItem>; readonly shared: number }
    | undefined = undefined;

  /**
   * Whether the next block opens a section on a page of its own (the
   * document's first included), whose space before Word keeps at the top.
   */
  sectionStart = true;
  /** Whether the next block opens a continuous section on a page begun before it. */
  bandStart = false;
  /** The space before spent at the top of the band in hand, on this page. */
  bandBeforePt = 0;
  /** How the page bears a continuous section (see {@link SectionRules}). */
  sectionRules: SectionRules = {};
  /**
   * Whether a paragraph that breaks to a new page by its own
   * `w:pageBreakBefore` keeps its space before there — Word 2010 and earlier
   * (compatibilityMode below 15, or none) keep it; Word 2013 drops it.
   */
  keepsBeforeAtOwnBreak = false;

  /**
   * §17.3.1.33 — the room to open above a block, where the spacing stacks as
   * Word stacks it (see {@link SpacingStack}): the space after the block right
   * above it shared, and nothing at all at the top of a page or column. Word
   * for Mac drops a 24pt space before there whether the paragraph ran over
   * onto the page, broke to it after a `w:br w:type="page"` or ran into the
   * next column, in every mode; it keeps it for the first paragraph of the
   * document and of a section, and — below mode 15 — for a paragraph that
   * breaks to the page by its own `w:pageBreakBefore`.
   *
   * @param beforePt     A block's own space before.
   * @param opensSection Whether the block is the first of a section on a page of its own.
   * @param ownBreak     Whether the block broke to this page by its own `w:pageBreakBefore`.
   * @param opensBand    Whether it is the first of a continuous section, which stands under the
   *                     one before it as a paragraph under another (Word for Mac and LibreOffice).
   * @returns The room to open above it.
   */
  openBefore(beforePt: number, opensSection = false, ownBreak = false, opensBand = false): number {
    const before = this.beforeOver(beforePt, opensSection, ownBreak, opensBand);
    this.spacingMark = undefined;
    if (opensBand && this.bandOpened) this.bandOpened.y = this.cursorY - before;
    if (opensSection || opensBand) this.bandBeforePt = before;
    return before;
  }

  /** What {@link openBefore} opens, without opening it. */
  private beforeOver(
    beforePt: number,
    opensSection: boolean,
    ownBreak: boolean,
    opensBand: boolean,
  ): number {
    const mark = this.spacingMark;
    if (!this.collapseSpacing) return beforePt;
    const underAnother = opensBand && (this.sectionRules.byWord || this.pageHasContent());
    if (!this.colHasContent() && !underAnother) {
      return opensSection || (ownBreak && this.keepsBeforeAtOwnBreak) ? beforePt : 0;
    }
    if (!mark || mark.page !== this.current || mark.y !== this.cursorY) return beforePt;
    return Math.max(0, beforePt - mark.shared);
  }

  /** @param sharedPt The space after the block just placed, as far as a paragraph below may share it. */
  closeAfter(sharedPt: number): void {
    this.spacingMark = { y: this.cursorY, page: this.current, shared: sharedPt };
  }

  /**
   * §17.6.4 multi-column flow: content fills column after column before the page
   * flushes. `colStartLen` marks where the current column's items begin in
   * `current` — the single-column "page has content" guard generalizes to "this
   * column has content" (identical when there is one column).
   */
  colIdx = 0;
  colStartLen = 0;
  /** The cursor's y at the top of the current column — see {@link colHasContent}. */
  colStartY: number;
  /**
   * Where this page's column band begins. The top margin on an ordinary page;
   * further down when a §17.6.22 `continuous` section started mid-page, whose
   * columns run beside each other from there, not from the paper's top.
   */
  bandTopY: number;
  /**
   * The lowest the band's earlier columns reached, y-up: what a `continuous`
   * section after the band starts under. Undefined while the band is in its
   * first column.
   */
  bandLowY: number | undefined;
  /** The current column's left edge (`marginLeft` plus the column x-offset). */
  colLeft = (): number => this.ctx.marginLeft + (this.ctx.columns?.[this.colIdx]?.xOffsetPt ?? 0);
  /** The current column's width (the section content width when single-column). */
  colWidth = (): number => this.ctx.columns?.[this.colIdx]?.widthPt ?? this.ctx.contentWidth;
  /**
   * The measure the section's blocks were BROKEN at — the first column's, since
   * that is all the block pass can know. A column of another width has to
   * re-break what lands in it.
   */
  builtWidth = (): number => this.ctx.columns?.[0]?.widthPt ?? this.ctx.contentWidth;
  /**
   * Whether the current column is already in use.
   *
   * This gates every overflow break, so that a block too tall for an empty page
   * is placed rather than looping forever. It used to ask whether the column had
   * received any drawable ITEM, which is not the same question: a run of empty
   * table rows consumes vertical space and draws nothing, so the guard stayed
   * false, no break ever fired, and the rows marched off the bottom of the page.
   * A spreadsheet is full of such rows — the sheet in tdf171828.xlsx has 162 of
   * them — and they were silently costing whole pages of pagination.
   *
   * Consumed space counts as use, whether or not any ink went with it.
   */
  colHasContent = (): boolean =>
    this.current.length > this.colStartLen || this.cursorY < this.colStartY;
  /**
   * Whether a line the column cannot hold may go on to the next: the column
   * holds something, or its band does — a note carried on that fills the page
   * leaves it to the note, and the text goes on under what is left of it on
   * the next (Word for Mac: a note of 120 lines carried from the first page
   * takes the whole of the second, in mode 14 and 15). Each page takes some of
   * the note, so the text does come.
   */
  mayLeaveColumn = (): boolean => this.colInUse() || this.pageNotes.length > 0;
  /**
   * Whether the column in hand is not a page's whole one: it holds something,
   * or it begins under another section's text, so that what it has no room for
   * finds more on the next page. Asked only whether it held something, the
   * first line of a continuous section begun at a page's foot stood in the
   * margin under it.
   */
  colInUse = (): boolean => this.colHasContent() || this.bandBeganLow();
  /** Whether the band in hand began under another section's text (see {@link colInUse}). */
  bandBeganLow = (): boolean => this.bandTopY < this.pageTopY() - 1e-6 && this.pageHasContent();
  /**
   * Whether this page has ANYTHING on it — including drawings, which is the
   * whole point: a page carrying only floats has an empty `current`, so a page
   * break asked for after it was silently dropped and the next band's drawings
   * landed on top of the first's. tdf111980_radioButtons.xlsx has no cells at
   * all and eleven controls wider than its page.
   */
  pageHasContent = (): boolean =>
    this.current.length > 0 ||
    this.floatsBehind.length > 0 ||
    this.floatsFront.length > 0 ||
    // …and so is a page that holds nothing but notes carried onto it.
    this.pageNotes.length > 0;
  /**
   * §17.10 — the body's margins on the page being laid out: below the header
   * band that page shows and above its footer band (see `bandMargins`).
   */
  pageMargins = (): BodyMargins => {
    const ctx = this.pageStartCtx;
    const own = { top: ctx.marginTop, bottom: ctx.marginBottom };
    return ctx.bandMargins?.[this.pageBand()] ?? own;
  };

  /** §17.10 — which of its section's headers and footers the page in hand has. */
  pageBand = (): HfBand =>
    bandForPage(
      this.pageInSection,
      this.globalPageIdx,
      this.pageStartCtx.titlePg,
      this.pageStartCtx.evenAndOddHeaders,
    );

  /** Where the body of the page being laid out begins, y-up. */
  pageTopY = (): number => this.ctx.pageHeight - this.pageMargins().top;

  /** Overflow step: next column on this page, or a fresh page after the last. */
  advanceColumn = (): void => {
    if (this.ctx.columns && this.colIdx + 1 < this.ctx.columns.length) {
      // §17.11 — the column's footnotes stand under it, and the next column's
      // band opens with what they carried on, as a page's does (Word for Mac);
      // or they stand across the page, under every column (mode 15).
      const across = this.notesAcross();
      if (across) {
        this.pageColsLowY = Math.min(this.pageColsLowY ?? this.cursorY, this.cursorY);
        this.markFlowCut();
        this.flowBase += this.colStartY - this.cursorY;
      } else {
        this.current.push(...this.renderNotesBand());
        this.notesInColumns ||= this.pageNotes.length > 0;
        this.pageNotes = [];
        this.noteReserve = 0;
      }
      this.colIdx++;
      this.bodyClosed = false;
      this.leadOverhangPt = 0;
      this.lastLineFootYUp = undefined;
      this.colStartLen = this.current.length;
      this.bandLowY = Math.min(this.bandLowY ?? this.cursorY, this.cursorY);
      this.cursorY = this.bandTopY;
      this.colStartY = this.cursorY;
      // The next column of a balanced band gets the same share — except the
      // LAST, which takes whatever the rounding left over rather than spilling
      // onto a page of its own.
      const isLast = this.colIdx + 1 >= this.ctx.columns.length;
      this.balanceBottomY =
        this.balanceHeightPt > 0 && !isLast ? this.cursorY - this.balanceHeightPt : undefined;
      if (!across) {
        this.openCarriedBand();
        this.openNoteLead();
      }
    } else {
      this.flushPage(false, true);
    }
  };

  /** The sections before the one in hand that the first columns of its band are of, a column each. */
  columnsBefore: Array<SectionRenderCtx> = [];

  /**
   * §17.6.22 — start a section in the next column of the page in hand, which
   * stays the page of the section it began in, as a page that continuous
   * sections share does.
   *
   * @param next The section, of as many columns as the one in hand.
   * @returns False after the page's last column, and where its columns have no
   *          room for text: it takes a page of its own there.
   */
  startColumnSection = (next: SectionRenderCtx): boolean => {
    const here = this.ctx;
    const count = here.columns?.length ?? 1;
    if (this.colIdx + 1 >= count || next.columns?.length !== count) return false;
    this.advanceColumn();
    while (this.columnsBefore.length < this.colIdx) this.columnsBefore.push(here);
    this.secIdx++;
    this.ctx = next;
    this.sectionStart = true;
    this.restartPageNumbers(next);
    return true;
  };

  /**
   * §17.6.8 — the running line count for the margin numbers. Reset by the
   * section's own `w:restart` rule.
   */
  lineNumber = 0;

  /**
   * §17.6.8 — the margin number for the body line just placed, if the section
   * asks for one at this count. Pushed at the line's own baseline, right-
   * aligned a quarter inch off the text (Word's, measured: the digits end
   * 18 pt short of the text's left edge, `w:distance` when it is given).
   *
   * @param baselineY The line's baseline, in page (y-down) coordinates.
   * @param line      The line being numbered — its font draws the digits,
   *                  unless the section sets them in a face of their own.
   */
  emitLineNumber = (baselineY: number, line: Line): void => {
    const ln = this.ctx.properties.lineNumbering;
    if (!ln) return;
    this.lineNumber++;
    const n = ln.start + this.lineNumber - 1;
    if ((n - ln.start + 1) % ln.countBy !== 0) return;
    // The number is set in the line's own first font, so a line of nothing but
    // a picture carries none.
    const token = line.tokens.find((t): t is TextToken => t.kind === 'text');
    if (!token) return;
    const text = String(n);
    // Word's are in the run its "line number" style gives (see
    // `lineNumberFace`): a Courier 24 line and an Arial 8 one alike carry the
    // number in the default paragraph style's face and size.
    const own = this.ctx.lineNumbers;
    const font = own?.font ?? token.font;
    const sizePt = own?.run.fontSizePt ?? token.fontSizePt;
    const widthPt = font.measure.textWidthPt(text, sizePt);
    // A token of that font and size, carrying nothing else the line's had —
    // no link, no tab, no note reference.
    const digits: TextToken = {
      kind: 'text',
      text,
      isSpace: false,
      resolvedRun: own?.run ?? token.resolvedRun,
      font,
      ...(own?.synthetic ? { synthetic: own.synthetic } : {}),
      fontSizePt: sizePt,
      widthPt,
      bidiLevel: 0,
    };
    const numbered: Line = { ...line, tokens: [digits], contentWidthPt: widthPt };
    this.current.push({
      type: 'line',
      line: numbered,
      originX: pt(this.colLeft() - (ln.distancePt ?? LINE_NUMBER_GAP_PT) - widthPt),
      baselineY: pt(baselineY),
    });
  };

  /**
   * The number the page in hand opened with, where a continuous section that
   * starts its own count has begun on it since: the page keeps that number, for
   * the text of both sections and the header, and the next page is the one
   * after the section's start. Word numbers a page 1 on which such a section
   * starts at 20, and the next 21 (our probe pg4, 22.12).
   */
  openedAs: number | undefined;

  /** The first section with text on the page in hand, by index. */
  firstSection = 0;
  /** Where on the page a continuous section last began under another, and how much was drawn by then. */
  bandOpened: { y: number; readonly drawn: number } | undefined;
  /** How many things are drawn on the page in hand. */
  drawnOnPage = (): number =>
    this.current.length + this.floatsBehind.length + this.floatsFront.length;
  /**
   * §17.6.22 — whether the section in hand began on this page and has nothing
   * on it: the next page is then its first, its title page if it has one, and
   * numbered from its start (Word for Mac: 46 lines that fill a page, a
   * continuous section after them).
   */
  get sectionToCome(): boolean {
    const from = this.bandOpened;
    return from !== undefined && this.cursorY > from.y - 1e-6 && this.drawnOnPage() === from.drawn;
  }

  /**
   * §17.6.12 — a section that names its own first page number restarts the
   * count there; one that names none carries on from the section before.
   *
   * @param next  The section being entered.
   * @param later The page is not its own, nor the count: a page it opens restarts that.
   */
  restartPageNumbers = (next: SectionRenderCtx, later = false): void => {
    const start = next.properties.pageNumberStart;
    if (start !== undefined && !later) {
      if (this.pageHasContent()) this.openedAs ??= this.pageNumber;
      this.pageNumber = start;
    }
    // §17.6.8 — a section that restarts its line count does so here too.
    if ((next.properties.lineNumbering?.restart ?? 'newPage') !== 'continuous') {
      this.lineNumber = 0;
    }
  };

  /**
   * §17.6.22 — start a `continuous` section on the page in hand: its columns
   * begin where the section does, not at the top of the paper.
   *
   * @param next The section to continue into.
   */
  startBandSection = (next: SectionRenderCtx): void => {
    this.bandRules.push(...this.columnSeparatorItems());
    this.secIdx++;
    this.ctx = next;
    this.bandStart = true;
    this.bandNoted = false;
    const opensPage = !this.pageHasContent();
    if (opensPage) {
      const untouched = this.cursorY === this.pageTopY();
      this.firstSection = next.index;
      this.pageStartCtx = next;
      this.pageInSection = this.sectionRules.pagesByStyle ? 1 : 0;
      if (untouched) this.cursorY = this.pageTopY();
    }
    this.restartPageNumbers(next, !opensPage && this.sectionRules.pagesByStyle === true);
    this.colIdx = 0;
    this.colStartLen = this.current.length;
    // The section's own top margin governs an empty page alone, as the first
    // thing on the paper: past that the cursor is where it is, under the LOWEST
    // column of the band before. An unbalanced band — one a column
    // break ends — is longest in its first column as often as not, and Word
    // starts the next section under that one ("X1", "X2" and a column break,
    // the next section a line under "X2"); from the last column's cursor it
    // was set over the first.
    this.cursorY = Math.min(this.cursorY, this.bandLowY ?? this.cursorY);
    this.bandOpened = opensPage ? undefined : { y: this.cursorY, drawn: this.drawnOnPage() };
    // Its first paragraph shares the space after the last one above it, though
    // a longer column ended lower (Word for Mac: five lines in two columns, 12
    // after the last, 24 before the next: 12 under the longer column).
    const mark = this.spacingMark;
    if (this.sectionRules.byWord && mark?.page === this.current) {
      this.spacingMark = { ...mark, y: this.cursorY };
    }
    this.bandLowY = undefined;
    this.columnsBefore = [];
    this.bandTopY = this.cursorY;
    this.colStartY = this.cursorY;
    this.flowCuts = [0];
    this.flowBase = 0;
    // …and not in the even columns the band before may have had.
    this.balanceHeightPt = 0;
    this.balanceBottomY = undefined;
    this.bandBeforePt = 0;
  };

  /**
   * §17.6.4 — even the columns of the band that starts at the cursor (see
   * {@link balancedColumnHeight}). A band too tall for the page fills column
   * after column as before; there is nothing to even out when it will spill
   * anyway.
   *
   * @param band   Everything the band holds, from the cursor on.
   * @param usedPt What the first column holds of it already, on a page it
   *               went on to: the columns are evened from the column's top.
   */
  beginBalancedBand = (band: ReadonlyArray<LaidOutBlock>, usedPt = 0): void => {
    const colCount = this.ctx.columns?.length ?? 1;
    const top = usedPt > 0 ? this.colStartY : this.cursorY;
    const room = top - (this.pageMargins().bottom + this.noteReserve);
    // The space the band opens with, which its first column holds: spent
    // already, or the first paragraph's still to come.
    const first = band[0];
    const before =
      usedPt > 0
        ? this.bandBeforePt
        : first?.kind === 'paragraph'
          ? this.beforeOver(first.spacingBeforePt, this.sectionStart, false, this.bandStart)
          : 0;
    const apart = this.sectionRules.evensUnderBefore ? before : 0;
    const even = balancedColumnHeight(
      band,
      colCount,
      room - apart,
      this.collapseSpacing,
      Math.max(0, usedPt - apart),
      usedPt > 0 ? undefined : before - apart,
    );
    const share = even > 0 ? even + apart : 0;
    this.balanceHeightPt = share;
    this.balanceBottomY = share > 0 ? top - share : undefined;
  };

  /**
   * §17.6.4 — whether the page just begun should see whether the rest of a
   * band that ends at a continuous break fits it, to balance it: Word evens
   * the band's last page, not only a band that fits the page it starts on
   * (130 lines in two columns: 51 and 51, then 14 and 14).
   */
  balanceCheck = false;

  /**
   * Whether the page in hand is still to see to its band (see balanceCheck):
   * asked once, in the first column — the asking settles it.
   */
  takeBalanceCheck = (): boolean => {
    if (this.colIdx !== 0 || !this.balanceCheck) return false;
    this.balanceCheck = false;
    return true;
  };

  /**
   * §20.4.2.3 out-of-flow drawings (wrap `'none'`): they render at their anchored
   * position without moving the cursor. `behindDoc` sinks below the body text,
   * everything else above it; both flush with the page.
   */
  /**
   * §20.4.2.3 — a float layer, drawn in `relativeHeight` order. A stable sort
   * by z leaves the ones that state none where the document put them:
   * dml-rectangle-relsize.docx writes its blue bar first and gives it the
   * higher z, and drawn in document order the white rectangle covered it.
   */
  /** A float layer that stamps each item it takes with the float's z-order. */
  static readonly zSink = (target: Array<PageItem>, z: number | undefined): Array<PageItem> =>
    z === undefined
      ? target
      : ({
          push: (...items: Array<PageItem>): number =>
            target.push(...items.map((i) => ({ ...i, z }))),
        } as unknown as Array<PageItem>);

  static readonly byZ = (items: ReadonlyArray<PageItem>): Array<PageItem> =>
    items.every((i) => i.z === undefined)
      ? [...items]
      : [...items].sort((a, b) => (a.z ?? 0) - (b.z ?? 0));

  floatsBehind: Array<PageItem> = [];
  floatsFront: Array<PageItem> = [];
  /**
   * The front floats as the page paints them: over its text, when the
   * document's floats cover what is under them (StyledRenderOptions
   * floatsOverText); in the ordinary passes, under it, otherwise.
   */
  private inFront(items: ReadonlyArray<PageItem>): ReadonlyArray<PageItem> {
    return this.ctx.options?.floatsOverText === true
      ? items.map((item) => ({ ...item, over: true }))
      : items;
  }
  /**
   * Side-wrapping floats (wrapSquare/tight/through): rectangles the body text
   * must flow around. Page-scoped, like the float graphics.
   */
  exclusions: Array<{
    x0: number;
    x1: number;
    topYUp: number;
    bottomYUp: number;
    /** §20.4.2.3 `@wrapText` — whether text may stand on BOTH sides of it. */
    wrapBothSides?: boolean;
    /** A drop cap's frame (see {@link FloatAnchor.dropCap}). */
    dropCap?: boolean;
    /** A drop cap's frame's height, as its line gives it (see startsAboveDropCapFoot). */
    capHeightPt?: number;
    /** A text frame's (see {@link FloatAnchor.textFrame}). */
    textFrame?: boolean;
  }> = [];
  /**
   * §17.3.1.11 — the drop caps on this page, each with the items its letter
   * was drawn as and the box Word cuts them to (see {@link clipDropCap}).
   */
  dropCaps: Array<{
    readonly items: Array<PageItem>;
    readonly from: number;
    readonly to: number;
    readonly x0: number;
    readonly x1: number;
    readonly topYUp: number;
    readonly bottomYUp: number;
    readonly heightPt: number;
    footYUp: number;
  }> = [];
  /**
   * §17.3.1.11 — a drop cap's letter as Word draws it: cut to its frame,
   * `w:hSpace` wider each side, from its top down to the foot of the last
   * line beside it (or its own, where none is), over every whole point it
   * reaches (see `clipDropCapItems`). A descender below the frame is cut at
   * the next line's top: Word for Mac clips a 4-line W at 123 pt, its fourth
   * line ending at 122.6, and "Lqgp" 3 lines deep at 111 pt, its third line
   * ending at 109.95 (fn-dc dQ).
   */
  clipDropCap = (cap: (typeof this.dropCaps)[number]): void => {
    clipDropCapItems(cap, this.ctx.pageHeight);
  };
  /**
   * A body line has been placed from `yTop` down `h`: the drop caps it stands
   * beside (as {@link exclusionAt} finds them) are cut no higher than its foot.
   */
  besideDropCaps = (yTop: number, h: number): void => {
    const cl = this.colLeft();
    for (const cap of this.dropCaps) {
      // One standing in the margin has no line beside it.
      if (cap.x1 <= cl + 1e-6 || cap.x0 >= cl + this.colWidth()) continue;
      if (yTop - h >= cap.topYUp || !startsAboveDropCapFoot(yTop, h, cap)) continue;
      if (yTop - h >= cap.footYUp) continue;
      cap.footYUp = yTop - h;
      this.clipDropCap(cap);
    }
  };
  /**
   * Claim the area a side-wrapping float keeps to itself: its own box grown by
   * the §20.4.2.3 `distT/B/L/R` stand-off the anchor asks for.
   */
  excludeFloat = (f: FloatAnchor, x: number, topYUp: number, w: number, h: number): void => {
    const d = f.wrapDist;
    // §17.18.104 `notBeside` — the band is the whole COLUMN, however narrow the
    // frame is: what the mode forbids is text beside it, not text near it.
    const wide = f.wrap === 'notBeside';
    this.exclusions.push({
      x0: wide ? this.colLeft() : x - (d?.leftPt ?? 0),
      x1: wide ? this.colLeft() + this.colWidth() : x + w + (d?.rightPt ?? 0),
      topYUp: topYUp + (d?.topPt ?? 0),
      bottomYUp: topYUp - h - (d?.bottomPt ?? 0),
      ...(f.wrapSide === 'bothSides' ? { wrapBothSides: true } : {}),
      ...(f.dropCap ? { dropCap: true, capHeightPt: h } : {}),
      ...(f.textFrame ? { textFrame: true } : {}),
    });
  };
  /**
   * The frame a float anchored in the body flow is resolved against: the
   * page, the text area THIS page's bands leave it (a page under a taller
   * header than the rest has a shorter `margin` box), the column, the page's
   * parity, and — for a picture aligned inside or outside the page itself —
   * half the header's and footer's distances from the edges, which is where
   * Word stops it.
   */
  floatFrame = (): FloatFrame => {
    const margins = this.pageMargins();
    return {
      pageLeft: 0,
      pageWidth: this.ctx.pageWidth,
      pageTopYUp: this.ctx.pageHeight,
      pageBottomYUp: 0,
      marginLeft: this.ctx.marginLeft,
      contentWidth: this.ctx.contentWidth,
      marginTopYUp: this.ctx.pageHeight - margins.top,
      marginBottomYUp: margins.bottom,
      columnLeft: this.colLeft(),
      columnWidth: this.colWidth(),
      anchorY: this.cursorY,
      evenPage: this.globalPageIdx % 2 === 1,
      pageInsetTopPt: (this.ctx.headerOffsetPt ?? WORD_BAND_OFFSET_PT) / 2,
      pageInsetBottomPt: (this.ctx.footerOffsetPt ?? WORD_BAND_OFFSET_PT) / 2,
    };
  };
  /** The float's left edge on the page, resolved from its horizontal anchor. */
  floatX = (f: FloatAnchor, widthPt: number): number => floatXIn(this.floatFrame(), f, widthPt);
  /**
   * The drawing's TOP in the y-up cursor frame. Paragraph/line-relative offsets
   * hang off the anchoring paragraph's current position.
   */
  floatTopYUp = (f: FloatAnchor, heightPt = 0): number =>
    floatTopYUpIn(this.floatFrame(), f, heightPt);
  /**
   * Tagged PDF: the stack of open list levels (for L/LI/LBody nesting). Cleared
   * whenever a non-list-item block interrupts the run of list paragraphs.
   */
  readonly listStack: Array<ListFrame> = [];

  /**
   * §17.11 footnotes: `pageNotes` reserved for the CURRENT page (greedy — a line
   * carrying a reference pulls its note's height out of the page bottom, so the
   * line and its note land together). `placedNotes` is global: a note renders
   * once, on its first reference's page.
   */
  pageNotes: Array<PageNote> = [];
  noteReserve = 0;
  /** Whether a column before the one in hand has footnotes under it. */
  notesInColumns = false;
  /** Whether the band in hand has footnotes on this page. */
  bandNoted = false;
  /** Whether the page in hand holds a footnote, or a part of one. */
  pageHoldsNotes = (): boolean => this.notesInColumns || this.pageNotes.length > 0;
  readonly placedNotes = new Set<string>();
  /**
   * §17.11 — the notes, or the parts of them, this page's band could not hold,
   * in order: the next page's band opens with them, under the continuation
   * separator. Word keeps a reference's line where it fits and carries its note
   * on rather than move the line, once the page has a note of its own.
   */
  carriedNotes: Array<PageNote> = [];
  /** Whether this page's band opens with a note continued from the page before. */
  bandContinues = false;
  /**
   * §17.11 — where the footnotes of a page of columns stand. Word 2010 and
   * before (compatibility mode 14 and under) give each column a band of its
   * own, under it and at its width; Word 2013 on (mode 15) sets them in ONE
   * band across the foot of the page, under every column, its separator the
   * page's width and its notes in columns of their own — as many as the
   * section's, or `w15:footnoteColumns` — balanced. Measured in Word for Mac:
   * a note referred to in the second of two columns stands under the second
   * column in mode 14 and the first column is not shortened; in mode 15 it
   * stands at the left, both columns shortened by the band, four one-line
   * notes two and two.
   */
  wideNoteBand = false;
  /**
   * §17.11 — mode 15: the room the band takes from every column of a page, by
   * the page's index, from the pass before. A note referred to in a later
   * column takes room from the columns before it too, which a greedy pass has
   * already filled; the pass after reserves it from the page's top (see
   * {@link NoteFit}).
   */
  noteFit: NoteFit | undefined = undefined;
  /** §17.3.1.11 — the text frames pinned by the passes before (see {@link FramePins}). */
  framePins: FramePins | undefined = undefined;
  /** The foot (y-up) of the last body line set in this column of this page. */
  lastLineFootYUp: number | undefined = undefined;
  /** Claim the room of the frames pinned to this page, from its top (see {@link FramePins}). */
  claimPinnedFrames = (): void => {
    for (const pin of this.framePins?.pinned.values() ?? []) {
      if (pin.page === this.pages.length) this.exclusions.push({ ...pin.room });
    }
  };
  /** The room reserved for the band from the top of this page (see {@link noteFit}). */
  noteFloor = 0;
  /**
   * The lowest an earlier column of this page reached, y-up: the band may not
   * rise above it.
   */
  pageColsLowY: number | undefined = undefined;

  /**
   * §17.11.11 — Word 2013 on (compatibility mode 15) opens the band of a page a
   * footnote goes on to with the footnotes' separator, not their continuation
   * separator; Word 2010 and before with the continuation separator. Measured
   * in Word for Mac with separators of their own text: in mode 15 the page a
   * note goes on to shows the separator's, in one column or in two, in mode
   * 14 the continuation separator's. Endnotes go on under the continuation
   * separator in either.
   */
  carriesUnderSeparator = false;

  /** The separator this page's (or column's) band opens with. */
  bandSeparatorKind = (): NoteSeparatorKind =>
    this.bandContinues && !this.carriesUnderSeparator ? 'continuationSeparator' : 'separator';

  /**
   * §17.11 — where the body of this page may pass from one of its columns to
   * the next, as heights through the columns from the band's top, the first
   * 0: the foot of each line a column may end under, and each column's end.
   * Kept where the notes stand across the page (see {@link leastBodyHeight}).
   */
  flowCuts: Array<number> = [0];
  /** The height of the columns before this one, through the page (see {@link flowCuts}). */
  flowBase = 0;

  /** Note that a column may end under the line just placed (see {@link flowCuts}). */
  markFlowCut = (): void => {
    if (!this.noteFit || !this.notesAcross()) return;
    const at = this.flowBase + this.colStartY - this.cursorY;
    if (at > (this.flowCuts[this.flowCuts.length - 1] ?? 0) + 1e-6) this.flowCuts.push(at);
  };

  /**
   * §17.11 — the least height of this page's columns at which a line, its foot
   * `lineBottomY` (y-up) in the current column, still stands on the page: the
   * body through it set in the columns in turn (see {@link flowCuts}). Word
   * gives a note it cannot hold whole the rest of the page (mode 15; see
   * placeNotes).
   *
   * @param lineBottomY The foot of the line, y-up.
   * @returns The height, or undefined when the columns cannot hold it at all.
   */
  leastBodyHeight = (lineBottomY: number): number | undefined => {
    const count = this.ctx.columns?.length ?? 1;
    const through = this.flowBase + this.colStartY - lineBottomY;
    const cuts = [...this.flowCuts.filter((c) => c < through - 1e-6), through];
    return leastFillHeight(cuts, count, this.bandTopY - this.pageMargins().bottom);
  };

  /** Whether this page's notes stand in one band across it (see {@link wideNoteBand}). */
  notesAcross = (): boolean =>
    this.wideNoteBand &&
    (this.ctx.columns !== undefined || this.pageStartCtx.columns !== undefined);

  /**
   * The section whose margins and columns the footnotes stand in: the one that
   * refers to them, or in mode 15 the one the page began in — Word for Mac (our
   * probe cse, 22.12), a section of two columns and one indented half an inch
   * after it: the second's note in the first's second column.
   */
  noteCtx = (): SectionRenderCtx => (this.wideNoteBand ? this.pageStartCtx : this.ctx);

  /** The columns the band's notes are set in, x from the left margin. */
  noteColumns = (): ReadonlyArray<{ readonly xOffsetPt: number; readonly widthPt: number }> => {
    const ctx = this.noteCtx();
    if (!this.wideNoteBand) {
      return [{ xOffsetPt: this.colLeft() - ctx.marginLeft, widthPt: this.colWidth() }];
    }
    if (!ctx.columns) return [{ xOffsetPt: 0, widthPt: ctx.contentWidth }];
    const cols = ctx.properties.columns;
    const count = ctx.properties.footnoteColumns ?? cols?.count ?? 1;
    if (count === ctx.columns.length) return ctx.columns;
    const across =
      count > 1 && cols
        ? buildColumnGeometry(
            { count, spacePt: cols.explicit?.[0]?.spacePt ?? cols.spacePt },
            ctx.contentWidth,
          )
        : undefined;
    return across ?? [{ xOffsetPt: 0, widthPt: ctx.contentWidth }];
  };

  /** The width the band's notes are laid out at. */
  noteWidth = (): number => this.noteColumns()[0]!.widthPt;

  /**
   * The width the band's separators are laid out at: the column's, or the
   * page's where the band runs across it (Word for Mac, mode 15: its rule is
   * 144 pt long under three columns of 132).
   */
  separatorWidth = (): number =>
    this.wideNoteBand ? this.noteCtx().contentWidth : this.colWidth();

  /**
   * §17.11 — `pieces` set in the band's columns as Word sets them: the least
   * height at which they fill the columns in turn, each cut only where it may
   * be. Measured in Word for Mac (mode 15, two columns): four one-line notes
   * stand two and two, three two and one; a note of three lines and two of
   * one, three and two; one of eight lines, four and four; one of one line
   * and one of three that widow control keeps whole, one and three.
   *
   * @param pieces The band's notes, in order.
   * @returns The height of the tallest column and what each column holds.
   */
  balancedNotes = (
    pieces: ReadonlyArray<PageNote>,
  ): { readonly heightPt: number; readonly columns: ReadonlyArray<ReadonlyArray<PageNote>> } => {
    const count = this.notesAcross() ? this.noteColumns().length : 1;
    const total = pieces.reduce((sum, x) => sum + x.heightPt, 0);
    if (count <= 1 || pieces.length === 0) return { heightPt: total, columns: [pieces] };
    const fill = (limit: number): Array<Array<PageNote>> | undefined => {
      const columns: Array<Array<PageNote>> = [[]];
      let used = 0;
      const queue = [...pieces];
      while (queue.length > 0) {
        const x = queue.shift()!;
        const column = columns[columns.length - 1]!;
        if (used + x.heightPt <= limit + 1e-6) {
          column.push(x);
          used += x.heightPt;
          continue;
        }
        let cut: NoteCut | undefined;
        for (const c of this.noteCuts(x)) {
          if (used + c.heightPt > limit + 1e-6) break;
          cut = c;
        }
        const [head, tail] = cut && cut.heightPt > 0 ? splitNote(x, cut) : [undefined, x];
        if (head) column.push(head);
        if (tail) queue.unshift(tail);
        if (!head && column.length === 0) return undefined;
        if (columns.length === count) return undefined;
        columns.push([]);
        used = 0;
      }
      return columns;
    };
    // The least height that holds them, to a hundredth of a point: what fits
    // at one height fits at any greater.
    let lo = total / count;
    let hi = total;
    let best = fill(hi) ?? [[...pieces]];
    for (let i = 0; i < 40 && hi - lo > 0.01; i++) {
      const mid = (lo + hi) / 2;
      const columns = fill(mid);
      if (columns) {
        hi = mid;
        best = columns;
      } else {
        lo = mid;
      }
    }
    const heightPt = Math.max(...best.map((c) => c.reduce((sum, x) => sum + x.heightPt, 0)));
    return { heightPt, columns: best };
  };

  /** The height of a band holding `pieces`: its separator and its notes. */
  bandHeightOf = (pieces: ReadonlyArray<PageNote>): number =>
    pieces.length === 0 ? 0 : this.separatorHeight() + this.balancedNotes(pieces).heightPt;

  /**
   * The room an earlier column of the page leaves the band to grow by: none
   * past the lowest line it holds.
   */
  earlyRoom = (): number =>
    this.notesAcross() && this.pageColsLowY !== undefined
      ? this.pageColsLowY - (this.pageMargins().bottom + this.noteReserve)
      : Number.POSITIVE_INFINITY;

  /** Whether one of `notes` is referred to by a line that has to begin a page (see {@link NoteFit}). */
  breaksBefore = (notes: ReadonlyArray<PageNote>): boolean =>
    this.noteFit !== undefined && notes.some((x) => this.noteFit!.breakBefore.has(x.id));
  /**
   * §17.11.11 — what a page opens with while the notes after the body go on
   * to it: their continuation separator. Set from their first block to their
   * last.
   */
  noteLead: SeparatorLayout | undefined = undefined;
  /**
   * §17.11 — whether the column ended with the line whose note went on to the
   * next page. Measured in Word for Mac: the 2.85 pt left under such a line
   * takes no more of the body, not even 1 pt lines; they start the next page.
   */
  bodyClosed = false;
  /**
   * §17.6.4 — where the current column must stop. Normally the page's bottom
   * margin (plus any footnote reserve); inside a BALANCED band it is the line
   * the band's share of the height reaches, so the columns come out even.
   */
  /**
   * The lowest a line may reach that brings notes needing `need` onto the page
   * (see notesNeed), over a band already `reserve` taller than the page's: under
   * the band and the room their first piece takes. Across the page, the room
   * the pass before reserved from the top (NoteFit) is the band's own: the
   * piece stands in it, as it was reserved for.
   *
   * @param need    The room the notes' first piece needs.
   * @param reserve What the band has grown by already, beyond `noteReserve`.
   */
  lineLimit = (need: number, reserve = 0): number => {
    const limit = this.bottomLimit() + reserve;
    if (need === 0) return limit;
    if (!this.notesAcross()) return limit + need;
    return Math.max(limit, this.pageMargins().bottom + this.noteReserve + reserve + need);
  };

  bottomLimit = (): number =>
    Math.max(
      this.pageMargins().bottom + Math.max(this.noteReserve, this.noteFloor) - this.leadOverhangPt,
      this.balanceBottomY ?? Number.NEGATIVE_INFINITY,
      this.bodyClosed ? this.cursorY : Number.NEGATIVE_INFINITY,
    );

  /**
   * §17.6.4 — a `continuous` section of several columns whose content fits the
   * page is BALANCED: Word evens the columns out rather than filling the first
   * to the bottom. Set while such a band is being laid out; the height each
   * column is given is `balanceHeightPt`. IndexFieldFlagF.docx sets its index
   * that way and we filled column one and left the rest empty.
   */
  balanceBottomY: number | undefined;
  balanceHeightPt = 0;

  /**
   * The first exclusion a line spanning `[yTop-h, yTop]` collides with in the
   * current column (x-overlap with the column required).
   */
  exclusionAt = (
    yTop: number,
    h: number,
  ):
    | {
        x0: number;
        x1: number;
        topYUp: number;
        bottomYUp: number;
        wrapBothSides?: boolean;
        dropCap?: boolean;
        textFrame?: boolean;
      }
    | undefined => {
    const cl = this.colLeft();
    const cr = cl + this.colWidth();
    for (const e of this.exclusions) {
      // A drop cap keeps beside it only the lines that start above its foot,
      // as Word's sum finds them (see startsAboveDropCapFoot). Arial 11's
      // lines beside a frame of 759 twips run four deep because they are
      // 252.98 twips each, the fourth starting at 758.93 (fn-dc dA).
      const below =
        e.dropCap === true && e.capHeightPt !== undefined
          ? !startsAboveDropCapFoot(yTop, h, { topYUp: e.topYUp, heightPt: e.capHeightPt })
          : yTop <= e.bottomYUp;
      if (yTop - h >= e.topYUp || below) continue; // no y overlap
      if (e.x1 <= cl || e.x0 >= cr) continue; // outside this column
      return e;
    }
    return undefined;
  };

  /**
   * Per-line geometry beside an exclusion: the narrowed width and the x shift.
   * Text goes on the WIDER side of the float (one side per line, v1).
   */
  lineGeometryAt = (
    yTop: number,
    h: number,
    indentPt = 0,
  ): {
    width: number;
    xOffset: number;
    blockedUntilYUp?: number;
    /**
     * §20.4.2.3 `wrapText="bothSides"` — the OTHER side of the float, filled at
     * the same baseline once this one is full.
     */
    pair?: { width: number; xOffset: number };
    /** The two sides are a text frame's: either may stand blank. */
    frameSides?: true;
  } => {
    const full = this.colWidth();
    const e = this.exclusionAt(yTop, h);
    if (!e) return { width: full, xOffset: 0 };
    const cl = this.colLeft();
    const leftRoom = e.x0 - cl;
    // Right of a text frame that stands in from the column's left edge, Word
    // starts the text a twip early: at 215.95 beside a frame whose stand-off
    // ends at 216 (probes fE, fJ, fS–fW), and at 230.4 beside one flush with
    // the margin (fB, fD).
    const rightRoom = cl + full - e.x1 + (e.textFrame === true && leftRoom > 0 ? 0.05 : 0);
    // A side text may fill: a drawing's of 36 pt or more, a frame's of more
    // than a quarter inch.
    const fills = (room: number): boolean =>
      e.textFrame === true ? room > FRAME_MIN_SIDE_PT + 1e-6 : room >= MIN_WRAP_WIDTH;
    // A float as wide as the column leaves no side to flow down: the line
    // belongs BELOW it, not squeezed into a 36pt gutter that would print on
    // top of the drawing. effect-extent-line-width.docx anchors a text box
    // spanning the whole measure and carries the paragraph's tail underneath.
    if (!fills(Math.max(leftRoom, rightRoom))) {
      return { width: full, xOffset: 0, blockedUntilYUp: e.bottomYUp };
    }
    // Room on BOTH sides: the text fills the left gap and carries on in the
    // right one at the same baseline, which is what `bothSides` asks for and
    // what fdo65718.docx sets its paragraph around a plane icon to do. Taking
    // the wider side alone left the narrow one blank.
    if (fills(leftRoom) && fills(rightRoom) && e.wrapBothSides) {
      return {
        width: leftRoom,
        xOffset: 0,
        pair: { width: rightRoom, xOffset: full - rightRoom },
        ...(e.textFrame === true ? { frameSides: true as const } : {}),
      };
    }
    // Beside a drop cap the paragraph's indent counts from the column's edge,
    // and the frame only moves the line's start out to its own: under an
    // indent of 36 pt the lines beside a W 43.9 pt wide start at 43.9.
    if (e.dropCap === true && rightRoom >= leftRoom) {
      const shift = Math.max(0, full - rightRoom - Math.max(0, indentPt));
      return { width: full - shift, xOffset: shift };
    }
    if (rightRoom >= leftRoom) return { width: rightRoom, xOffset: full - rightRoom };
    return { width: leftRoom, xOffset: 0 };
  };

  /**
   * Estimated per-line widths for a paragraph starting at `startY`: narrowed
   * while lines (estimated at the first line's height) overlap an exclusion, then
   * one full width Knuth-Plass reuses for the tail. `undefined` when nothing
   * overlaps — the caller keeps the original block.
   */
  lineWidthsFor = (
    block: { readonly lines: ReadonlyArray<Line>; readonly resolved: ResolvedParagraphProperties },
    startY: number,
  ): LineWidths | undefined => {
    if (this.exclusions.length === 0 || block.lines.length === 0) return undefined;
    const h0 = computeLineHeight(block.lines[0]!, block.resolved);
    if (h0 <= 0) return undefined;
    // What a line holds is the room beside the float less the paragraph's own
    // indents, which the placement adds to where the line starts: widths taken
    // straight from the float set tdf60351.docx's first line, indented 18pt,
    // 18pt into the picture beside it. On the float's left the line ends at
    // the float or at the right indent, whichever comes first; on its right
    // the right indent stands where it always does.
    const p = block.resolved;
    const full = this.colWidth();
    const hold = (width: number, xOffset: number, first: boolean): number =>
      Math.max(
        1,
        (xOffset > 0 ? width - p.indentRight : Math.min(width, full - p.indentRight)) -
          p.indentLeft -
          (first ? p.indentFirstLine : 0),
      );
    const widths: Array<number> = [];
    // A text frame's sides, by line: the near one of a baseline, and the far.
    const sides = new Map<number, 'near' | 'far'>();
    let narrowed = false;
    let y = startY;
    for (let i = 0; i < 200; i++) {
      const g = this.lineGeometryAt(y, h0, p.indentLeft);
      // A blocked line is not narrowed — it moves below the float whole, and
      // the placement loop is what moves it.
      if (g.blockedUntilYUp !== undefined) {
        widths.push(hold(full, 0, widths.length === 0));
        y = g.blockedUntilYUp - h0;
        if (y < this.bottomLimit()) break;
        continue;
      }
      if (g.frameSides) sides.set(widths.length, 'near');
      widths.push(hold(g.width, g.xOffset, widths.length === 0));
      // The pair is the same baseline's other half: both widths, one step down.
      if (g.pair) {
        if (g.frameSides) sides.set(widths.length, 'far');
        widths.push(hold(g.pair.width, g.pair.xOffset, false));
      }
      if (g.width < this.colWidth()) narrowed = true;
      // The scan stops at the first full-width line PAST the float — stopping
      // at any full-width line gave up before ever reaching one anchored part
      // way down the paragraph (effect-extent-line-width.docx puts its box
      // 109pt below the paragraph's own top).
      else if (narrowed) break;
      y -= h0;
      if (y < this.bottomLimit()) break;
    }
    return narrowed ? (sides.size > 0 ? Object.assign(widths, { sides }) : widths) : undefined;
  };

  /**
   * New (unplaced) footnotes referenced by a line's tokens, with their layout at
   * the current section's width.
   */
  lineFootnotes = (
    line: Line,
  ): Array<{ id: string; n: number; blocks: ReadonlyArray<LaidOutBlock>; heightPt: number }> => {
    if (!this.notes) return [];
    const out: Array<{
      id: string;
      n: number;
      blocks: ReadonlyArray<LaidOutBlock>;
      heightPt: number;
    }> = [];
    const ids: Array<string> = [];
    for (const tok of line.tokens) {
      if (tok.kind === 'text' && tok.footnoteRef !== undefined) ids.push(tok.footnoteRef);
    }
    for (const id of [...ids, ...(line.noteRefs ?? [])]) {
      if (this.placedNotes.has(id) || out.some((o) => o.id === id)) continue;
      const laid = this.notes.layout(this.ctx, id, this.noteWidth());
      const n = this.notes.numbers.get(id);
      if (!laid || n === undefined) continue;
      out.push({ id, n, blocks: laid.blocks, heightPt: laid.heightPt });
    }
    return out;
  };

  /**
   * §17.11 — the new footnotes a row (or the piece of it a page takes) refers
   * to: its cells' lines and the tables nested in them, in order.
   */
  rowFootnotes = (row: RowLayout): Array<PageNote> => {
    const out: Array<PageNote> = [];
    const visit = (r: RowLayout): void => {
      for (const cell of r.cells) {
        for (const line of cell.lines) {
          for (const x of this.lineFootnotes(line))
            if (!out.some((o) => o.id === x.id)) out.push(x);
        }
        for (const nested of cell.nestedTables ?? []) for (const nr of nested.block.rows) visit(nr);
      }
    };
    if (this.notes) visit(row);
    return out;
  };

  /** Open the band just started with its first paragraph's space, above every column of it. */
  openBand = (beforePt: number): void => {
    this.cursorY -= this.openBefore(beforePt, false, false, true);
    this.bandStart = false;
    this.bandTopY = this.cursorY;
    this.colStartY = this.cursorY;
  };

  /** Whether a block of the body refers to a footnote no page holds yet. */
  blockHoldsNote = (block: LaidOutBlock): boolean =>
    this.notes !== undefined &&
    (block.kind === 'paragraph'
      ? block.lines.some((line) => this.lineFootnotes(line).length > 0)
      : block.kind === 'table' && block.rows.some((row) => this.rowFootnotes(row).length > 0));

  /** The height of the separator this column's (or page's) band opens with. */
  separatorHeight = (): number =>
    this.notes?.separator(this.ctx, this.bandSeparatorKind(), this.separatorWidth()).heightPt ?? 0;

  private readonly noteCutCache = new WeakMap<
    ReadonlyArray<LaidOutBlock>,
    ReadonlyArray<NoteCut>
  >();

  /** Where `note` may be cut between pages (see {@link noteCutsOf}). */
  noteCuts = (note: PageNote): ReadonlyArray<NoteCut> => {
    let cuts = this.noteCutCache.get(note.blocks);
    if (!cuts) {
      cuts = noteCutsOf(note.blocks, this.collapseSpacing);
      this.noteCutCache.set(note.blocks, cuts);
    }
    return cuts;
  };

  /**
   * §17.11 — the room under a line that the notes it brings need for the line
   * to stay on the page. On a page whose band is already open, none: a note
   * that cannot begin there goes on to the next page and the line stays. On a
   * page with no note yet, the separator and the first piece of the first note
   * (its first line, or more where widow control keeps more together). Measured
   * in Word for Mac: with 2.85 pt left under it a line moves on with its note;
   * under a note of its own page's, the same line stays and the note goes on.
   *
   * In compatibility mode 15 every note the line brings must begin on the
   * page, after what the band holds already, its own page's notes and those
   * carried onto it: all but the last whole, and the first piece of the last.
   * A line that cannot have them goes on, unless the page holds nothing yet.
   * Across the page, the room is what the balanced band grows by. Measured in
   * Word for Mac, one-line notes: "word" referring to 61 of them on the third
   * line of a page goes on to the next, where 49 stand and twelve go on; the
   * line after it, with 52 more, goes on past the page that holds those
   * twelve; a line with 40 under one with 40 goes on to the next page, widow
   * control or none. In two columns, lines of 15 each: the sixth goes on to
   * the second column and the band holds 90, the seventh to the next page.
   *
   * @param notes The new notes a line, or a piece of a row, refers to.
   * @returns The room they ask for, in points.
   */
  notesNeed = (notes: ReadonlyArray<PageNote>): number => {
    const first = notes[0];
    if (!first || this.carriedNotes.length > 0) return 0;
    const open = this.pageNotes.length > 0;
    if (this.wideNoteBand) {
      const last = notes[notes.length - 1]!;
      const cut = this.noteCuts(last)[0];
      const begun = [...notes.slice(0, -1), cut ? splitNote(last, cut)[0] : last];
      if (this.notesAcross()) {
        const held = this.pageNotes;
        return Math.max(0, this.bandHeightOf([...held, ...begun]) - this.bandHeightOf(held));
      }
      return begun.reduce((sum, x) => sum + x.heightPt, open ? 0 : this.separatorHeight());
    }
    if (open) return 0;
    return this.separatorHeight() + (this.noteCuts(first)[0]?.heightPt ?? first.heightPt);
  };

  /**
   * What placing `notes` under a line does: each in turn takes as much as the
   * room left holds, cut where it may be, and once one is carried on every
   * note after it is too, so that the notes keep their order.
   *
   * @param notes    The notes, in order.
   * @param room     The room between the line and the band, in points.
   * @param open     Whether the band is open already (has its separator).
   * @param carrying Whether a note is already being carried on.
   * @param pieces   Where the band runs across the page: what it holds
   *                 already, which the new notes are balanced with.
   * @returns Each note's cut (undefined: carried whole), the height the band
   *          grows by, and the state after.
   */
  planNotes = (
    notes: ReadonlyArray<PageNote>,
    room: number,
    open: boolean,
    carrying: boolean,
    pieces: ReadonlyArray<PageNote> = open ? this.pageNotes : [],
  ): {
    readonly cuts: ReadonlyArray<NoteCut | undefined>;
    readonly grow: number;
    readonly open: boolean;
    readonly carrying: boolean;
    readonly pieces: ReadonlyArray<PageNote>;
  } => {
    if (this.notesAcross()) return this.planAcross(notes, room, carrying, pieces);
    const cuts: Array<NoteCut | undefined> = [];
    let grow = 0;
    for (const x of notes) {
      if (carrying) {
        cuts.push(undefined);
        continue;
      }
      const sep = open ? 0 : this.separatorHeight();
      let cut: NoteCut | undefined;
      for (const c of this.noteCuts(x)) {
        if (c.heightPt > room - grow - sep + 1e-6) break;
        cut = c;
      }
      cuts.push(cut);
      if (!cut) {
        carrying = true;
        continue;
      }
      grow += sep + cut.heightPt;
      open = true;
      if (splitNote(x, cut)[1]) carrying = true;
    }
    return { cuts, grow, open, carrying, pieces };
  };

  /**
   * {@link planNotes} for a band across the page: a note takes as much as the
   * room holds of the height the BALANCED band grows by — a note in the
   * second band column grows it by nothing at all.
   */
  planAcross = (
    notes: ReadonlyArray<PageNote>,
    room: number,
    carrying: boolean,
    pieces: ReadonlyArray<PageNote>,
  ): {
    readonly cuts: ReadonlyArray<NoteCut | undefined>;
    readonly grow: number;
    readonly open: boolean;
    readonly carrying: boolean;
    readonly pieces: ReadonlyArray<PageNote>;
  } => {
    if (notes.length === 0) {
      return { cuts: [], grow: 0, open: pieces.length > 0, carrying, pieces };
    }
    const base = this.bandHeightOf(pieces);
    const held = [...pieces];
    const cuts: Array<NoteCut | undefined> = [];
    const count = this.noteColumns().length;
    for (const x of notes) {
      if (carrying) {
        cuts.push(undefined);
        continue;
      }
      // The furthest cut that fits — not the last before the first that does
      // not: set in columns, a piece widow control keeps whole may stand
      // taller than a longer one it lets be cut (three lines three and none,
      // four two and two).
      // Past a piece that no balancing could fit, none longer fits either.
      let cut: NoteCut | undefined;
      const heldPt = held.reduce((sum, h) => sum + h.heightPt, 0);
      const least = (c: NoteCut): number =>
        this.separatorHeight() + (heldPt + c.heightPt) / count - base;
      for (const c of this.noteCuts(x)) {
        if (least(c) > room + 1e-6) break;
        if (this.bandHeightOf([...held, splitNote(x, c)[0]]) - base > room + 1e-6) continue;
        cut = c;
      }
      cuts.push(cut);
      if (!cut) {
        carrying = true;
        continue;
      }
      const [head, tail] = splitNote(x, cut);
      held.push(head);
      if (tail) carrying = true;
    }
    return {
      cuts,
      grow: this.bandHeightOf(held) - base,
      open: held.length > 0,
      carrying,
      pieces: held,
    };
  };

  /**
   * Put `notes` at the foot of the page in hand, as much of them as the room
   * under the line holds; the rest goes on to the next page.
   *
   * @param notes The notes, in order.
   * @param room  The room between the line and the band; by default, from the cursor.
   */
  placeNotes = (
    notes: ReadonlyArray<PageNote>,
    room = this.cursorY - (this.pageMargins().bottom + this.noteReserve),
  ): void => {
    if (notes.length === 0) return;
    const open = this.pageNotes.length > 0;
    const carrying = this.carriedNotes.length > 0;
    // Across the page, the band may not rise past what an earlier column holds
    // either. What it would have taken but for them, the next pass reserves
    // from the page's top (see NoteFit) — and the notes whole, where a later
    // column could take the line: Word lays the page out again with the band
    // that holds them, and the line moves on to the next column (Word for Mac,
    // mode 15: a note of 24 lines referred to on the 40th line of the first
    // column stands whole, twelve and twelve, the line in the second column).
    //
    // A note the page cannot hold whole beside the line is cut where the line
    // still stands on it with the least body the columns take: Word gives the
    // rest of the page to the note (Word for Mac, mode 15, two columns: a note
    // of 70 lines referred to on the 40th line leaves 20 and 20 lines above a
    // band of 30 and 30; one of 50 on the 70th, 35 and 35 above 15 and 15).
    // Where not even its first piece fits so, the line goes on to the next
    // page (NoteFit).
    const early = this.earlyRoom();
    const plan = this.planNotes(notes, Math.min(room, early), open, carrying);
    const later = this.ctx.columns !== undefined && this.colIdx + 1 < this.ctx.columns.length;
    if (this.noteFit && this.notesAcross()) {
      const whole = this.planNotes(notes, Number.POSITIVE_INFINITY, open, carrying);
      const pageRoom = this.bandTopY - (this.pageMargins().bottom + this.noteReserve);
      const body = this.leastBodyHeight(this.pageMargins().bottom + this.noteReserve + room);
      const most =
        body === undefined
          ? undefined
          : this.bandTopY - this.pageMargins().bottom - body - this.noteReserve - 0.01;
      let free: typeof plan;
      if (most === undefined) {
        free =
          later && whole.grow < pageRoom / 2 ? whole : this.planNotes(notes, room, open, carrying);
      } else if (whole.grow <= most + 1e-6) {
        free = whole;
      } else {
        const split = this.planNotes(notes, most, open, carrying);
        free = split.grow > 0 ? split : whole;
      }
      if (free.grow > plan.grow + 1e-6) {
        const page = this.pages.length;
        const want = this.noteReserve + free.grow;
        const had = this.noteFit.wants.get(page);
        this.noteFit.wants.set(page, {
          heightPt: Math.max(had?.heightPt ?? 0, want),
          ids: [...(had?.ids ?? []), ...notes.map((x) => x.id)],
        });
      }
    }
    if (!open && plan.open) this.noteReserve += this.separatorHeight();
    for (const [i, x] of notes.entries()) {
      this.placedNotes.add(x.id);
      this.takeNote(x, plan.cuts[i]);
    }
    if (this.notesAcross()) this.noteReserve = this.bandHeightOf(this.pageNotes);
    // The page's body ends with the line whose note goes on (Word for Mac) —
    // in one column. Across the page the columns run on to the band: the line
    // after it stands under it (mode 15: a note of eight lines referred to on
    // the 93rd line, the 94th the last of the second column above the band).
    if (this.carriedNotes.length > 0 && !this.notesAcross()) this.bodyClosed = true;
  };

  /**
   * Stand the part of `note` above `cut` in this page's band and carry the
   * rest on; the whole note when there is no cut.
   *
   * @param note The note.
   * @param cut  Where it is cut, if any of it stays.
   */
  takeNote = (note: PageNote, cut: NoteCut | undefined): void => {
    if (!cut || this.carriedNotes.length > 0) {
      this.carriedNotes.push(note);
      return;
    }
    const [head, tail] = splitNote(note, cut);
    this.pageNotes.push(head);
    this.bandNoted = true;
    this.noteReserve += head.heightPt;
    if (tail) this.carriedNotes.push(tail);
  };

  /**
   * Open the band of the page just started with the notes the page before
   * carried on, under the continuation separator: as much of them as the page
   * holds, and at least the first piece of the first, so that a note taller
   * than a page still moves on.
   */
  openCarriedBand = (): void => {
    const carried = this.carriedNotes;
    this.carriedNotes = [];
    this.bandContinues = carried.length > 0;
    if (carried.length === 0) return;
    const sep = this.separatorHeight();
    const room = this.cursorY - this.pageMargins().bottom;
    const plan = this.planNotes(carried, room, false, false);
    this.noteReserve += sep;
    for (const [i, x] of carried.entries()) {
      this.takeNote(x, plan.cuts[i] ?? (i === 0 ? this.noteCuts(x)[0] : undefined));
    }
    if (this.notesAcross()) this.noteReserve = this.bandHeightOf(this.pageNotes);
  };

  /**
   * §17.3.1.44, §17.11 — how many of a paragraph's lines a column keeps when
   * the note of its line `i` goes on to the next page: the column's body ends
   * with that line, as {@link bodyClosed} says, but not where widow control
   * forbids it. A first line does not stand alone, and the line after it
   * stays too; nor does a last line go on alone, and it stays with the rest.
   * The band gives up the room they take.
   *
   * Measured in Word for Mac, 120 notes of a line each referred to by "word"
   * on the third line of a page, the marks running on over three lines: in
   * compatibility mode 14 the three stand on the first page above 45 notes
   * (47 under the first line alone, widow control off); with four lines of
   * text after them in the paragraph, the first two stand there. In mode 15
   * the paragraph goes on to the next page instead, and the same holds where
   * it opens a page: three lines and two. Measured in one column only.
   *
   * @param pb      The paragraph.
   * @param i       The line whose note goes on.
   * @param opening Whether the paragraph's first line on this column opened it.
   * @returns The line the column ends before: `i + 1` where nothing is held.
   */
  heldLinesEnd = (pb: ParagraphBlock, i: number, opening: boolean): number => {
    const n = pb.lines.length;
    const { widowControl, keepLines } = pb.resolved;
    if (!widowControl || keepLines || this.notesAcross()) return i + 1;
    if (this.wideNoteBand && !opening) return i + 1;
    let end = i === 0 ? Math.min(n, 2) : i + 1;
    if (n - end === 1) end = n;
    return end;
  };

  /**
   * Whether the column can hold a paragraph's lines `i + 1` to `end` under
   * line `i` and still open its band under them: the room the lines take
   * comes out of the band's, which must keep the separator and the first
   * piece of the first note where it has none yet.
   *
   * @param pb     The paragraph.
   * @param i      The line whose note goes on.
   * @param end    The line the column ends before (see {@link heldLinesEnd}).
   * @param notes  The new notes line `i` brings.
   * @param room   The room under line `i` above the band.
   * @param open   Whether the band is open already.
   * @param pieces What the band holds already.
   */
  holdsLines = (
    pb: ParagraphBlock,
    i: number,
    end: number,
    notes: ReadonlyArray<PageNote>,
    room: number,
    open: boolean,
    pieces: ReadonlyArray<PageNote>,
  ): boolean => {
    let rest = 0;
    for (let k = i + 1; k < end; k++) rest += computeLineHeight(pb.lines[k]!, pb.resolved);
    if (open) return room - rest >= 0;
    const plan = this.planNotes(notes, room - rest, open, false, pieces);
    return plan.open;
  };

  /**
   * The first of a paragraph's lines, from `from` on, that the current column
   * no longer holds: each line is counted with the notes it brings onto the
   * page, the way the line loop places it, and an explicit column or page break
   * ends the column where it stands.
   *
   * @param pb   The paragraph being placed.
   * @param from The first line not yet placed.
   * @returns The index of the first line that does not stay in this column;
   *          `pb.lines.length` when every one does.
   */
  firstLineOverflowing = (pb: ParagraphBlock, from: number, startYUp = this.cursorY): number => {
    const opening = !this.mayLeaveColumn();
    let y = startYUp;
    let reserve = 0;
    let open = this.pageNotes.length > 0;
    let carrying = this.carriedNotes.length > 0;
    let pieces: ReadonlyArray<PageNote> = this.pageNotes;
    const counted = new Set<string>();
    for (let i = from; i < pb.lines.length; i++) {
      if (i > from && (pb.columnBreakLines?.has(i) || pb.pageBreakLines?.has(i))) return i;
      const line = pb.lines[i]!;
      const h = computeLineHeight(line, pb.resolved);
      const notes = this.lineFootnotes(line).filter((x) => !counted.has(x.id));
      const first = notes[0];
      const need =
        first && !open && !carrying
          ? this.separatorHeight() + (this.noteCuts(first)[0]?.heightPt ?? first.heightPt)
          : 0;
      if (y - h < this.lineLimit(need, reserve)) return i;
      y -= h;
      const room = y - (this.pageMargins().bottom + this.noteReserve + reserve);
      const plan = this.planNotes(notes, room, open, carrying, pieces);
      // The column ends with this line, keeping those widow control holds.
      if (!carrying && plan.carrying) {
        const end = this.heldLinesEnd(pb, i, opening);
        if (end > i + 1 && this.holdsLines(pb, i, end, notes, room, open, pieces)) return end;
      }
      reserve += plan.grow;
      open = plan.open;
      carrying = plan.carrying;
      pieces = plan.pieces;
      for (const x of notes) counted.add(x.id);
    }
    return pb.lines.length;
  };

  /**
   * The notes band for the flushing page: separator rule + each note's blocks
   * stacked inside the reserved area. Tagged: each note is a Note→P element.
   */
  renderNotesBand = (): Array<PageItem> => {
    if (this.pageNotes.length === 0) return [];
    const out: Array<PageItem> = [];
    const top = this.pageMargins().bottom + this.noteReserve; // y-up top of the reserve
    // §17.11.11 — the band opens with its separator paragraphs: the continuation
    // separator over a note the page before carried on, the separator else.
    // §17.6.4 — under the column it belongs to, at that column's width: Word
    // gives each column a band of its own; or across the page, the notes in
    // columns of their own (see wideNoteBand).
    const left = this.wideNoteBand ? this.noteCtx().marginLeft : this.colLeft();
    const width = this.separatorWidth();
    const sep = this.notes?.separator(this.ctx, this.bandSeparatorKind(), width);
    if (sep) {
      if (sep.drawn) {
        out.push(
          ...drawBlocksSequentially(
            sep.blocks,
            left,
            top,
            this.ctx.pageHeight,
            width,
            undefined,
            this.floatFrame(),
            this.collapseSpacing,
          ),
        );
      }
      for (const rule of sep.rules) {
        out.push({
          type: 'fill',
          x: pt(left + rule.x),
          y: pt(this.ctx.pageHeight - (top - rule.top)),
          width: pt(rule.width),
          height: pt(rule.thickness),
          fillColorHex: rule.colorHex,
        });
      }
    }
    const notesTop = top - (sep?.heightPt ?? 0);
    const columns = this.noteColumns();
    const { columns: held } = this.balancedNotes(this.pageNotes.sort((a, b) => a.n - b.n));
    for (const [c, column] of held.entries()) {
      const geometry = columns[c] ?? columns[0]!;
      const x = this.noteCtx().marginLeft + geometry.xOffsetPt;
      let cursor = notesTop;
      for (const note of column) {
        let structId: number | undefined;
        if (this.builder) {
          const noteNode = this.builder.create('Note', this.builder.root);
          structId = this.builder.create('P', noteNode).id;
        }
        out.push(
          ...drawBlocksSequentially(
            note.blocks,
            x,
            cursor,
            this.ctx.pageHeight,
            geometry.widthPt,
            structId,
            this.floatFrame(),
            this.collapseSpacing,
          ),
        );
        cursor -= note.heightPt;
      }
    }
    return out;
  };

  /**
   * Dynamic PAGE/NUMPAGES bands re-render after pagination (both numbers are
   * known only then); each use records where its commands must be spliced.
   */
  readonly dynBands: Array<{
    pageIdx: number;
    /** The page the band's anchored drawings are placed against. */
    page: BandPage;
    /** The section whose band it is, by index. */
    section: number;
    position: 'header' | 'footer';
    render: (place: PageFieldPlace, page?: BandPage) => Array<PageItem>;
  }> = [];

  /**
   * Finish the in-progress page: pick the header/footer band, queue any dynamic
   * band, push the assembled commands as a page, then reset all per-page state
   * (cursor, floats, exclusions, notes, columns) for the next one.
   *
   * @param force Emit a page even when no body content was placed (used to
   *              guarantee one page for a header/footer-only document).
   * @param ranOver The text goes on to the next page for want of room, not by a break.
   */
  flushPage = (force = false, ranOver = false): void => {
    // A page counts as used when it holds drawn items OR when something consumed
    // vertical space on it. Testing only for items discarded pages made of empty
    // rows — and, because the early return also skips the cursor reset below,
    // let the cursor keep descending so every later row piled onto the same
    // page. See colHasContent for the same conflation on the other side.
    // …and drawings count. A page whose only content floats — a sheet of form
    // controls with no cells at all — has an empty `current` and an untouched
    // cursor, so it was discarded and the next band's drawings piled onto the
    // page before it.
    if (!this.pageHasContent() && this.cursorY >= this.colStartY && !force) return;
    const band = this.pageBand();
    const header = pickBand(this.pageStartCtx.headerSet, band);
    const footer = pickBand(this.pageStartCtx.footerSet, band);
    const { sectionToCome } = this;
    // Whose the next page is: LibreOffice hands it to a continuous section at
    // a page break alone, and then not as its title page.
    const byStyle = this.sectionRules.pagesByStyle === true;
    const next = byStyle && ranOver ? this.pageStartCtx : this.ctx;
    const opensNext = byStyle ? next !== this.pageStartCtx : sectionToCome;
    // §17.6.20 — a section whose lines run down the sheet was laid out in the
    // frame its text reads in, and everything but the bands turns onto the
    // sheet here; the header and the footer were laid out on the sheet.
    const sheet = this.ctx.sheet;
    // §20.4.3.1 — the bands' anchored drawings are placed against this page:
    // its parity (the sheet's own count) and the text area it ends up with.
    const bandPage: BandPage = {
      evenPage: this.globalPageIdx % 2 === 1,
      margins: sheet ? { top: sheet.marginTop, bottom: sheet.marginBottom } : this.pageMargins(),
    };
    if (header.renderDynamic) {
      this.dynBands.push({
        pageIdx: this.pages.length,
        page: bandPage,
        section: this.pageStartCtx.index,
        position: 'header',
        render: header.renderDynamic,
      });
    }
    if (footer.renderDynamic) {
      this.dynBands.push({
        pageIdx: this.pages.length,
        page: bandPage,
        section: this.pageStartCtx.index,
        position: 'footer',
        render: footer.renderDynamic,
      });
    }
    const onSheet = (items: ReadonlyArray<PageItem>): ReadonlyArray<PageItem> =>
      sheet ? items.map((item) => turnOntoSheet(item, sheet.width)) : items;
    this.pages.push({
      commands: [
        // §17.2.1 — the page background is under everything, paper and all.
        ...onSheet(this.pageBackgroundItems()),
        ...onSheet(this.pageBorderItems()),
        ...onSheet([...this.bandRules, ...this.columnSeparatorItems()]),
        ...(header.drawFor?.(bandPage) ?? header.commands),
        // §20.4.2.3 — what the page puts behind its content paints before all
        // of it, in this order, rather than riding the passes where every
        // shape lands on top of every image.
        ...onSheet(PageAssembler.byZ(this.floatsBehind).map((item) => ({ ...item, behind: true }))),
        ...onSheet(this.current),
        ...onSheet(this.inFront(PageAssembler.byZ(this.floatsFront))),
        ...onSheet(this.renderNotesBand()),
        ...(footer.drawFor?.(bandPage) ?? footer.commands),
      ],
      width: pt(sheet?.width ?? this.ctx.pageWidth),
      height: pt(sheet?.height ?? this.ctx.pageHeight),
      pageNumber: this.openedAs ?? this.pageNumber,
      sections: [this.firstSection, this.ctx.index - (sectionToCome ? 1 : 0)],
    });
    this.openedAs = undefined;
    this.bandOpened = undefined;
    this.firstSection = this.ctx.index;
    if (this.noteFit) {
      const page = this.pages.length - 1;
      this.noteFit.bands.set(page, this.noteReserve);
      for (const x of this.pageNotes) {
        if (!this.noteFit.placedOn.has(x.id)) this.noteFit.placedOn.set(x.id, page);
      }
    }
    this.current = [];
    this.floatsBehind = [];
    this.floatsFront = [];
    this.exclusions = [];
    this.claimPinnedFrames();
    this.lastLineFootYUp = undefined;
    this.dropCaps = [];
    this.pageNotes = [];
    this.notesInColumns = false;
    this.bandNoted = false;
    this.bandRules = [];
    this.columnsBefore = [];
    this.noteReserve = 0;
    this.noteFloor = this.noteFit?.floors.get(this.pages.length) ?? 0;
    this.pageColsLowY = undefined;
    this.flowCuts = [0];
    this.flowBase = 0;
    this.leadOverhangPt = 0;
    this.colIdx = 0;
    this.colStartLen = 0;
    this.pageInSection = opensNext && !byStyle ? 0 : this.pageInSection + 1;
    this.globalPageIdx++;
    this.pageNumber =
      (opensNext ? next.properties.pageNumberStart : undefined) ?? this.pageNumber + 1;
    // §17.6.8 — the count starts again on each page unless the section says
    // otherwise.
    if ((this.ctx.properties.lineNumbering?.restart ?? 'newPage') === 'newPage') {
      this.lineNumber = 0;
    }
    this.pageStartCtx = next;
    this.cursorY = this.pageTopY();
    this.colStartY = this.cursorY;
    this.bandTopY = this.cursorY;
    this.bandLowY = undefined;
    this.balanceBottomY = undefined;
    this.balanceHeightPt = 0;
    this.bandBeforePt = 0;
    this.balanceCheck = true;
    this.bodyClosed = false;
    this.openCarriedBand();
    this.openNoteLead();
  };

  /**
   * Open the page just started with the continuation separator of the notes
   * after the body, when they go on to it: its paragraphs where they hold
   * anything to draw, its rules, and the room they take.
   */
  openNoteLead = (): void => {
    const lead = this.noteLead;
    if (!lead) return;
    // Word 2013 on (mode 15) drops its space before at the top of the page,
    // and the column it opens takes as much more below as it stands tall
    // (see leadTakesNoRoom).
    const first = lead.blocks[0];
    const drop = this.leadTakesNoRoom && first?.kind === 'paragraph' ? first.spacingBeforePt : 0;
    const top = this.cursorY + drop;
    // In the column it opens, at that column's width: where the notes stand
    // apart across the page (mode 15) the next column starts at the page's top.
    const left = this.colLeft();
    if (lead.drawn) {
      this.current.push(
        ...drawBlocksSequentially(
          lead.blocks,
          left,
          top,
          this.ctx.pageHeight,
          this.colWidth(),
          undefined,
          this.floatFrame(),
          this.collapseSpacing,
        ),
      );
    }
    for (const rule of lead.rules) {
      this.current.push({
        type: 'fill',
        x: pt(left + rule.x),
        y: pt(this.ctx.pageHeight - (top - rule.top)),
        width: pt(rule.width),
        height: pt(rule.thickness),
        fillColorHex: rule.colorHex,
      });
    }
    this.cursorY -= lead.heightPt - drop;
    this.colStartY = this.cursorY;
    if (this.leadTakesNoRoom) this.leadOverhangPt = lead.heightPt - drop;
  };

  /**
   * §17.11.11 — Word 2013 on (compatibility mode 15) gives the continuation
   * separator over the notes after the body no room of the page: the column
   * it opens holds as many lines under it as it would without it, and runs
   * below the margin by its height; its space before is dropped at the top of
   * the page. Word 2010 and before (mode 14) count it, space before and all.
   * Measured in Word for Mac: a page of notes under it holds 51 lines of
   * 12.65 pt in mode 15, the last 9.8 pt under the margin, and 51 under a
   * separator 30 pt tall, 50 and 48 in mode 14.
   */
  leadTakesNoRoom = false;
  /** How far the column in hand may run below the margin (see leadTakesNoRoom). */
  leadOverhangPt = 0;

  /**
   * §17.6.4 `w:cols w:sep` — the rules between the columns of the band in
   * hand, in the middle of each gutter, from the band's top to the foot of its
   * longest column: a page that several sections share has each one's own, and
   * a page of one column after a page of two has none. Word for Mac rules a
   * gutter only beside a column with text in it, LibreOffice each of them (our
   * probe css, 22.12). Where a section begins in the next column (see
   * {@link startColumnSection}), a gutter goes by the section on its right.
   *
   * @returns One border item per gutter ruled; none when the section asks for no rule.
   */
  columnSeparatorItems = (): Array<PageItem> => {
    const ctx = this.ctx;
    const cols = ctx.columns;
    const rulers = [...this.columnsBefore, ctx];
    if (!cols || !rulers.some((c) => c.properties.columns?.separator === true)) return [];
    const top = this.bandTopY;
    // Where each column has footnotes of its own under it, they are its foot.
    const foot = this.pageHoldsNotes() && !this.notesAcross() ? this.pageMargins().bottom : top;
    const height = top - Math.min(this.cursorY, this.bandLowY ?? this.cursorY, foot);
    if (height <= 0) return [];
    const out: Array<PageItem> = [];
    const last = this.sectionRules.byWord ? this.colIdx : cols.length - 1;
    for (let i = 1; i <= last; i++) {
      const of = this.columnsBefore[i] ?? ctx;
      if (of.properties.columns?.separator !== true) continue;
      const left = of.columns![i - 1]!;
      const right = of.columns![i]!;
      const x = of.marginLeft + (left.xOffsetPt + left.widthPt + right.xOffsetPt) / 2;
      out.push({
        type: 'border',
        side: 'left',
        x: pt(x),
        y: pt(ctx.pageHeight - top),
        width: pt(0),
        height: pt(height),
        borderSizePt: this.sectionRules.separatorPt ?? COLUMN_SEPARATOR_PT.word,
        borderColorHex: '000000',
      });
    }
    return out;
  };

  /** The rules between the columns of the bands above the one in hand (see {@link columnSeparatorItems}). */
  bandRules: Array<PageItem> = [];

  /**
   * The section the page in hand began in. Of the sections that share a page
   * it is the one the page belongs to: its header and footer, first page or
   * not, its number's format, its margins at the top and the foot, its borders
   * (Word for Mac in mode 14 and 15, our probes shr14 and shr15, 22.12), and
   * in mode 15 the footnotes' band (see {@link noteCtx}).
   */
  pageStartCtx: SectionRenderCtx;

  /**
   * §17.6.10 `w:pgBorders` — the rules around the page. `@w:offsetFrom` says
   * what each edge's space is measured from: the paper's own edge, or the text
   * margin the rule stands outside of. a4andborders.docx frames every page and
   * we drew nothing.
   *
   * @returns The border items for this page, in paint order.
   */
  /**
   * §17.2.1 — what the page is painted before anything is drawn on it: the
   * `v:background`'s PICTURE or GRADIENT when it has one, else the flat
   * `w:background @w:color`. Read as the colour alone, fill.docx's five-stop
   * sweep came out the navy of its fallback and tdf126533_pageBitmap.docx's
   * paper came out plain.
   *
   * @returns The background items for this page (at most one).
   */
  /**
   * §14.1.2.5 `@type="tile"` — the picture repeated over a box at its own size,
   * as image items. A tile is a texture, so its natural size is what makes it
   * one: stretched over the page it is a blur, and its 128 pixels are 96 points
   * at the resolution Office measures a picture in.
   */
  static readonly tileItems = (
    resourceName: string,
    natural: { widthPt: number; heightPt: number },
    box: { x: number; y: number; width: number; height: number },
    fromCentre = false,
  ): Array<PageItem> => {
    const tw = Math.max(1, natural.widthPt);
    const th = Math.max(1, natural.heightPt);
    // Where the FIRST copy starts. Pinned to the corner the grid simply runs
    // from it; centred, one copy is centred on the box and the rest step out
    // from that one, so a copy larger than the box shows the picture's MIDDLE
    // and not its corner (119877's tiled photographs are three times the cell
    // they paper, and cornered they came out as a patch of empty sky).
    const first = (start: number, span: number, step: number): number => {
      if (!fromCentre) return start;
      let at = start + span / 2 - step / 2;
      while (at > start) at -= step;
      return at;
    };
    const x0 = first(box.x, box.width, tw);
    const y0 = first(box.y, box.height, th);
    const cols = Math.min(200, Math.max(1, Math.ceil((box.x + box.width - x0) / tw)));
    const rows = Math.min(200, Math.max(1, Math.ceil((box.y + box.height - y0) / th)));
    const out: Array<PageItem> = [];
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        out.push({
          type: 'image',
          x: pt(x0 + c * tw),
          y: pt(y0 + r * th),
          width: pt(tw),
          height: pt(th),
          imageResourceName: resourceName,
        });
      }
    }
    return out;
  };

  pageBackgroundItems = (): Array<PageItem> => {
    const options = this.ctx.options;
    const w = this.ctx.pageWidth;
    const h = this.ctx.pageHeight;
    const fill = options?.pageBackgroundFill;
    if (fill?.kind === 'picture' && this.backgroundImage !== undefined) {
      const bg = this.backgroundImage;
      // A tiled background papers the page; a framed one is stretched over it.
      return fill.tiled
        ? PageAssembler.tileItems(bg.name, bg, { x: 0, y: 0, width: w, height: h })
        : [
            {
              type: 'image',
              x: pt(0),
              y: pt(0),
              width: pt(w),
              height: pt(h),
              imageResourceName: bg.name,
            },
          ];
    }
    if (fill?.kind === 'gradient' && fill.gradient) {
      return [
        {
          type: 'shape',
          shape: {
            paths: [rectAtPath(0, 0, w, h)],
            // The flat approximation stays beside the gradient: PDF/A has no
            // device colour space for a shading pattern to live in, and the
            // writers that know only solid fills read this one.
            fillColorHex: gradientToSolid(fill.gradient),
            fillGradient: fill.gradient,
            transform: flipTransform([1, 0, 0, 1, 0, 0], h),
          },
        },
      ];
    }
    if (options?.pageBackgroundColorHex !== undefined) {
      return [
        {
          type: 'fill',
          x: pt(0),
          y: pt(0),
          width: pt(w),
          height: pt(h),
          fillColorHex: options.pageBackgroundColorHex,
        },
      ];
    }
    return [];
  };

  pageBorderItems = (): Array<PageItem> => {
    const ctx = this.pageStartCtx;
    const pg = ctx.properties.pageBorders;
    if (!pg) return [];
    // §17.6.10 @w:display — the section's first page alone, or all but it.
    if (pg.display === 'firstPage' && this.pageInSection !== 0) return [];
    if (pg.display === 'notFirstPage' && this.pageInSection === 0) return [];
    const { pageWidth, pageHeight, marginLeft, marginTop, marginBottom, contentWidth } = ctx;
    return pageBorderItems(
      pg.borders,
      pg.offsetFrom === 'text',
      {
        width: pageWidth,
        height: pageHeight,
        textLeft: marginLeft,
        textRight: marginLeft + contentWidth,
        textTop: marginTop,
        textBottom: pageHeight - marginBottom,
      },
      this.ctx.options?.layoutProfile === 'libreoffice',
    );
  };

  /**
   * Throw the in-progress page away and reset for the next one.
   *
   * A section boundary reached with a page that draws nothing is the one place
   * this is wanted: {@link flushPage} keeps such a page whenever the cursor
   * moved at all, which is right in the middle of a flow and wrong at a
   * boundary, where the space consumed was the section break itself.
   */
  dropPage = (): void => {
    this.current = [];
    this.columnsBefore = [];
    this.floatsBehind = [];
    this.floatsFront = [];
    this.exclusions = [];
    this.claimPinnedFrames();
    this.lastLineFootYUp = undefined;
    this.dropCaps = [];
    this.pageNotes = [];
    this.noteReserve = 0;
    this.bandContinues = false;
    this.bodyClosed = false;
    this.colIdx = 0;
    this.colStartLen = 0;
    this.cursorY = this.pageTopY();
    this.colStartY = this.cursorY;
    this.bandTopY = this.cursorY;
    this.bandLowY = undefined;
    this.balanceBottomY = undefined;
    this.balanceHeightPt = 0;
  };
}

/**
 * §20.5 — one spreadsheet table's drawings as its pages show them
 * (TableBlock.overlay). The table lays its rows down page by page, and each
 * stretch of sheet rows a page takes unbroken is a window onto the sheet:
 * every drawing over that stretch is drawn where it stands relative to those
 * rows and cut off at the window's edges. A chart across a page break so
 * prints in two pieces, one on each page, and a drawing in the title rows on
 * every page that repeats them — which is what Excel prints.
 */
class SheetView {
  private runs: Array<{
    sheetTop: number;
    sheetBottom: number;
    topYUp: number;
    bottomYUp: number;
  }> = [];
  private readonly figures = new Map<number, number>();
  /** How tall the last row laid down stands: the step of the rows past the grid. */
  private lastRowPt = 0;

  /**
   * @param overlay The table's drawings and the part of the sheet it prints.
   * @param tableX  The table's left edge on the page.
   * @param builder The tagged-PDF structure, when the document is tagged.
   */
  constructor(
    private readonly overlay: OverlayLaidOut,
    private readonly tableX: number,
    private readonly builder: StructTreeBuilder | undefined,
  ) {}

  /**
   * A row, or a piece of one, laid down on the page in hand.
   *
   * @param sheetTop Where its top stands on the sheet; undefined for a row the sheet does not have.
   * @param topYUp   Where its top stands on the page, y-up.
   * @param heightPt How tall it was laid out.
   */
  lay(sheetTop: number | undefined, topYUp: number, heightPt: number): void {
    if (sheetTop === undefined) return;
    this.lastRowPt = heightPt;
    const last = this.runs[this.runs.length - 1];
    if (
      last &&
      Math.abs(last.bottomYUp - topYUp) < 0.01 &&
      Math.abs(last.sheetBottom - sheetTop) < 0.5
    ) {
      last.sheetBottom = sheetTop + heightPt;
      last.bottomYUp = topYUp - heightPt;
      return;
    }
    this.runs.push({
      sheetTop,
      sheetBottom: sheetTop + heightPt,
      topYUp,
      bottomYUp: topYUp - heightPt,
    });
  }

  /**
   * Draw what the page's rows show of the drawings, and start over for the
   * next page.
   *
   * @param asm   The page assembler, still on the page the rows were laid on.
   * @param final Whether the table ends on this page: its last window then
   *              reaches down to the row that holds the words of its text
   *              boxes (see {@link shapeTextReach}), rows past the grid as
   *              tall as its last, and no further than the page's foot.
   *              Excel for Mac prints the line our probe x8l runs out below a
   *              box on its last row, which we cut at the row's foot.
   */
  show(asm: PageAssembler, final = false): void {
    const o = this.overlay;
    const pageHeight = asm.ctx.pageHeight;
    const lastRun = this.runs[this.runs.length - 1];
    if (final && lastRun && this.lastRowPt > 0) {
      const reach = o.drawings.reduce(
        (r, d) => (d.textReachPt === undefined ? r : Math.max(r, d.yPt + d.textReachPt)),
        Number.NEGATIVE_INFINITY,
      );
      if (reach > lastRun.sheetBottom + 1e-6) {
        const rows = Math.ceil((reach - lastRun.sheetBottom) / this.lastRowPt - 1e-6);
        const room = lastRun.bottomYUp - asm.pageMargins().bottom;
        const more = Math.max(0, Math.min(rows * this.lastRowPt, room));
        lastRun.sheetBottom += more;
        lastRun.bottomYUp -= more;
      }
    }
    for (const run of this.runs) {
      const window: PageWindow = {
        x: pt(this.tableX + o.leftPt),
        y: pt(pageHeight - run.topYUp),
        width: pt(o.widthPt),
        height: pt(run.topYUp - run.bottomYUp),
      };
      o.drawings.forEach((d, i) => {
        const { block } = d;
        // A drawing that only touches the window still shows in it: the
        // outer half of its line falls inside. Excel prints a page for that
        // half alone when a chart ends exactly on a page break.
        if (
          d.yPt - d.swingYPt > run.sheetBottom ||
          d.yPt + block.heightPt + d.swingYPt < run.sheetTop
        ) {
          return;
        }
        const left = d.xPt - o.sheetLeftPt;
        if (left - d.swingXPt > o.widthPt || left + block.widthPt + d.swingXPt < 0) return;
        const x = this.tableX + o.leftPt + (o.mirrored ? o.widthPt - left - block.widthPt : left);
        const items: Array<PageItem> = [];
        emitDrawing(block, x, run.topYUp - (d.yPt - run.sheetTop), items, pageHeight, undefined);
        // Only what the window shows goes on the page: the rest of a chart cut
        // by a page break is invisible here, and its words would still be
        // found and copied from a page they are not on.
        const shown = items.filter((item) => {
          const box = pageItemBounds(item);
          return (
            box.x1 >= window.x &&
            box.x0 <= window.x + window.width &&
            box.y1 >= window.y &&
            box.y0 <= window.y + window.height
          );
        });
        if (shown.length === 0) return;
        const figId = this.figure(i, block);
        seenThrough(PageAssembler.zSink(asm.floatsFront, block.float?.zOrder), window).push(
          ...(figId === undefined ? shown : shown.map((item) => ({ ...item, structId: figId }))),
        );
      });
    }
    this.runs = [];
  }

  /** The tagged-PDF Figure a drawing is, made once however many pages show it. */
  private figure(i: number, block: DrawingLaidOut): number | undefined {
    if (!this.builder) return undefined;
    let id = this.figures.get(i);
    if (id === undefined) {
      const role =
        block.kind === 'chart'
          ? (block.figureRole ?? 'Chart')
          : block.kind === 'image'
            ? 'Image'
            : 'Shape';
      id = createFigure(this.builder, block.altText, role);
      this.figures.set(i, id);
    }
    return id;
  }
}

/** A sink that marks each item it takes as seen through `window` (PageItemBase.window). */
const seenThrough = (target: Array<PageItem>, window: PageWindow): Array<PageItem> =>
  ({
    push: (...items: Array<PageItem>): number =>
      target.push(...items.map((item) => ({ ...item, window }))),
  }) as unknown as Array<PageItem>;

/**
 * What a block asks of pagination as a paragraph: a paragraph's own keeps and
 * breaks, or those of the paragraph an inline drawing stands for (see
 * {@link StandsForParagraph}); undefined for a table or an anchored drawing,
 * which stand for no paragraph.
 *
 * @param block The block, if any.
 * @returns Its keeps and breaks, and the space it leaves below.
 */
function asKeptParagraph(block: LaidOutBlock | undefined):
  | {
      readonly keepNext: boolean;
      readonly keepLines: boolean;
      /** §17.3.1.23, or §17.3.3.1 a page break before its first word. */
      readonly breaksBefore: boolean;
      readonly pageBreakAfter: boolean;
      readonly spacingAfterPt: number;
    }
  | undefined {
  if (block === undefined || block.kind === 'table') return undefined;
  if (block.kind === 'paragraph') {
    return {
      keepNext: block.resolved.keepNext,
      keepLines: block.resolved.keepLines,
      breaksBefore: block.resolved.pageBreakBefore || block.pageBreakBefore === true,
      pageBreakAfter: block.pageBreakAfter === true,
      spacingAfterPt: block.spacingAfterPt,
    };
  }
  if (block.float) return undefined;
  return {
    keepNext: block.keepNext === true,
    // One line, the drawing's own: there is nothing to keep together.
    keepLines: false,
    breaksBefore: block.pageBreakBefore === true,
    pageBreakAfter: false,
    spacingAfterPt: block.spacingAfterPt,
  };
}

/**
 * §17.3.1.14/15 — the height a paragraph needs in one column: all of its lines
 * where it keeps them together, and where it keeps with the next, the whole of
 * every paragraph in the chain it heads and as much of the block after as has
 * to stand beside it — a paragraph's first line, or its first two (all of a
 * short one) where its own widow control would not leave one alone; a table's
 * first row; a picture. The space between them counts, the chain's own space
 * before does not. A chain is decided at its head: one that follows a
 * paragraph kept with it moved with that paragraph or not at all, and asks
 * only whether its own lines stay together. An inline drawing standing for its
 * paragraph heads a chain and links one as that paragraph would.
 *
 * @param blocks The section's blocks.
 * @param from   The paragraph asked about.
 * @param end    The section's end: nothing is kept with what lies past it.
 * @returns The height, or undefined where the paragraph asks for neither.
 */
function keptTogetherHeight(
  blocks: ReadonlyArray<LaidOutBlock>,
  from: number,
  end: number,
  // Whether paragraph spacing stacks as Word stacks it (see SpacingStack).
  collapse = false,
): number | undefined {
  const first = blocks[from];
  const own = asKeptParagraph(first);
  if (first === undefined || own === undefined) return undefined;
  const before = asKeptParagraph(blocks[from - 1]);
  const inChain =
    before !== undefined && before.keepNext && !before.pageBreakAfter && !own.breaksBefore;
  const keepsNext = own.keepNext && !inChain;
  if (!keepsNext && !own.keepLines) return undefined;
  let height = first.heightPt;
  let current = own;
  for (let i = from + 1; keepsNext && current.keepNext && !current.pageBreakAfter; i++) {
    const next = i < end ? blocks[i] : undefined;
    if (next?.kind === 'paragraph') {
      if (next.resolved.pageBreakBefore || next.pageBreakBefore) break;
      height += collapse
        ? Math.max(current.spacingAfterPt, next.spacingBeforePt)
        : current.spacingAfterPt + next.spacingBeforePt;
      if (next.resolved.keepNext) {
        height += next.heightPt;
        current = asKeptParagraph(next)!;
        continue;
      }
      const count = next.lines.length;
      const stays = next.resolved.keepLines
        ? count
        : next.resolved.widowControl
          ? count <= 3
            ? count
            : 2
          : 1;
      for (const line of next.lines.slice(0, stays)) {
        height += computeLineHeight(line, next.resolved);
      }
    } else if (next?.kind === 'table' && !next.float) {
      height += current.spacingAfterPt + (next.rows[0]?.heightPt ?? 0);
    } else if (next !== undefined && next.kind !== 'table' && !next.float) {
      if (next.pageBreakBefore) break;
      height += current.spacingAfterPt + next.heightPt;
      if (next.keepNext) {
        current = asKeptParagraph(next)!;
        continue;
      }
    }
    break;
  }
  return height;
}

function paginateSections(
  blocks: ReadonlyArray<LaidOutBlock>,
  sectionCtxs: ReadonlyArray<SectionRenderCtx>,
  builder?: StructTreeBuilder,
  defaultLang = 'en-US',
  notes?: NotePlan,
  // §17.13.6.2 — out-param: bookmark name → its destination (the page and
  // y-up top of the anchoring paragraph's first line).
  bookmarkPositions?: Map<string, BookmarkPosition>,
  // Re-runs a paragraph's layout at a given measure — with per-line widths for
  // float wrapping, or with none to simply re-break it at another width.
  reflowParagraph?: (
    paragraph: Paragraph,
    width: number,
    widths?: ReadonlyArray<number>,
  ) => ParagraphBlock,
  // §17.2.1 — the resource name of a PICTURE page background: the resource
  // table is the only thing that knows it, and it lives a caller away.
  backgroundImage?: { name: string; widthPt: number; heightPt: number },
  // Whether the document is set as Word sets it (see TypesetBy): its spacing
  // stacks as Word stacks it (SpacingStack), its drawings stand before the
  // paragraph they are anchored in.
  typesetByWord = false,
  // [MS-DOCX] compatibilityMode — the Word whose page tops the spacing follows.
  compatibilityMode?: number,
  // Out-param: the document outline's items, by what opens each (see
  // PdfLayoutAux.outline).
  outlineMarks?: Map<unknown, OutlineMark>,
  // §17.11.11 — the blocks the notes after the body take, and what opens each
  // page they go on to.
  tail?: NoteTail,
  // §17.11 — mode 15: what the pass before learnt of the band's room (NoteFit).
  noteFit?: NoteFit,
  // §17.3.1.11 — the text frames the passes before pinned (FramePins).
  framePins?: FramePins,
  // §17.6.22 — how a page with footnotes or a page break bears a continuous
  // section (SectionRules).
  sections: SectionRules = {},
): Array<LaidOutPage> {
  if (sectionCtxs.length === 0) return [];
  const asm = new PageAssembler(sectionCtxs, builder, notes, bookmarkPositions, backgroundImage);
  asm.framePins = framePins;
  asm.claimPinnedFrames();
  asm.outlineMarks = outlineMarks;
  asm.collapseSpacing = typesetByWord;
  asm.keepsBeforeAtOwnBreak = (compatibilityMode ?? 0) < 15;
  asm.wideNoteBand = (compatibilityMode ?? 0) >= 15;
  asm.carriesUnderSeparator = (compatibilityMode ?? 0) >= 15;
  asm.leadTakesNoRoom = (compatibilityMode ?? 0) >= 15;
  asm.sectionRules = sections;
  asm.noteFit = noteFit;
  asm.noteFloor = noteFit?.floors.get(0) ?? 0;

  // §17.6.4 — a multi-column section that ENDS at a continuous break has its
  // columns evened out: the break says "carry on down this page", so the
  // section's content is a band with a bottom. default-sect-break-cols.docx
  // sets two words in two columns that way, one beside the other, and we
  // stacked both in the first column.
  // What the blocks from each on hold at the least (their own heights, no
  // spacing): whether the rest of a band may fit a page, at a glance.
  const heightsFrom: Array<number> = new Array<number>(blocks.length + 1).fill(0);
  for (let i = blocks.length - 1; i >= 0; i--) {
    const b = blocks[i]!;
    const own = b.kind !== 'paragraph' && isOutOfFlowFloat(b.float) ? 0 : b.heightPt;
    heightsFrom[i] = heightsFrom[i + 1]! + own;
  }
  /**
   * §17.6.4 — balance the band from `fromBlock` on, if a continuous break ends
   * it and it fits the page in hand.
   *
   * @param fromBlock The first block of the band still to place.
   * @param usedPt    What the first column holds of it already.
   * @param head      The lines of the paragraph in hand still to place, when
   *                  the page begins inside it: Word evens them too (Word for
   *                  Mac: the last 28 lines of a note of 200 in two columns
   *                  stand 14 and 14).
   */
  const balanceIfEndsContinuous = (fromBlock: number, usedPt = 0, head?: LaidOutBlock): void => {
    const here = asm.ctx;
    const next = sectionCtxs[asm.secIdx + 1];
    const colCount = here.columns?.length ?? 1;
    if (colCount < 2) return;
    if (next) {
      if (!next.continuous && !here.endsBalanced) return;
      if (next.pageWidth !== here.pageWidth || next.pageHeight !== here.pageHeight) return;
      if ((next.sheet === undefined) !== (here.sheet === undefined)) return;
    } else if (!here.endsBalanced) {
      return;
    }
    const end = Math.min(here.endIndex, blocks.length);
    const room = asm.colStartY - (asm.pageMargins().bottom + asm.noteReserve);
    const own = head?.heightPt ?? 0;
    if (usedPt + own + heightsFrom[fromBlock]! - heightsFrom[end]! > room * colCount) return;
    const rest = blocks.slice(fromBlock, end);
    const band = head ? [head, ...rest] : rest;
    // …nor where a footnote on the page sends what follows on to the next one,
    // which ends the band as the page's foot does (Word for Mac, mode 14: four
    // lines in two columns, the third with a note, stand in the first).
    if (notesEndPage(band)) return;
    asm.beginBalancedBand(band, usedPt);
  };
  /**
   * §17.6.22 — whether the page in hand, with footnotes on it or none, ends
   * where the section does, a continuous one after it (SectionRules).
   *
   * @param toCome The section's blocks still to be set on it.
   * @returns True when the next section begins on a page of its own.
   */
  const notesEndPage = (toCome: ReadonlyArray<LaidOutBlock> = []): boolean => {
    if (sections.notesEndPage === undefined) return false;
    const ofBand = sections.notesEndPage === 'columns';
    if (ofBand && (asm.ctx.columns?.length ?? 1) < 2) return false;
    return (ofBand ? asm.bandNoted : asm.pageHoldsNotes()) || toCome.some(asm.blockHoldsNote);
  };
  balanceIfEndsContinuous(0);
  asm.balanceCheck = false;

  // The paragraph whose own page break its anchored drawings already took.
  let brokenFor: number | undefined;
  // §17.3.1.24 — where the last paragraph of a box that goes on below ended,
  // so that the next one's band and side rules run up to it over the space
  // between them (fn-bdr pM, pT, pU).
  let boxGoesOn:
    | { readonly page: number; readonly colLeft: number; readonly yUp: number }
    | undefined;
  // Where a keep may reach from a block: the section's end, or for the notes
  // after the body, which lie past the last section's, the notes' own end —
  // their separator keeps with the first note.
  const keepEnd = (blockIdx: number): number =>
    tail && blockIdx >= tail.start && blockIdx < tail.end ? tail.end : asm.ctx.endIndex;
  for (let blockIdx = 0; blockIdx < blocks.length; blockIdx++) {
    if (tail && blockIdx === tail.first) asm.noteLead = tail.lead;
    if (tail && blockIdx === tail.end) asm.noteLead = undefined;
    // Advance to the section that owns this block. A section boundary forces
    // a page break before the next section's first block.
    while (asm.secIdx < sectionCtxs.length - 1 && blockIdx >= asm.ctx.endIndex) {
      const next = sectionCtxs[asm.secIdx + 1]!;
      // §17.6.22 — a `continuous` section starts on the page in hand, where the
      // one before it stopped. Ending the page instead put every section on its
      // own: IndexFieldFlagF.docx writes its index as five continuous sections
      // of differing column counts and printed five pages of one line each,
      // where LibreOffice fits the lot on one. Word makes the break a page
      // break anyway when the paper changes, since a page has one size.
      // …and a page has one direction for its lines (§17.6.20).
      const samePaper =
        next.pageWidth === asm.ctx.pageWidth &&
        next.pageHeight === asm.ctx.pageHeight &&
        (next.sheet === undefined) === (asm.ctx.sheet === undefined);
      const onSamePaper = next.continuous && samePaper;
      // §17.6.22 — one of the type `nextColumn` starts in the next column of it,
      // where no page break ends the section before it.
      if (next.nextColumn && samePaper && !asm.pendingPageBreak && asm.startColumnSection(next)) {
        continue;
      }
      // §17.3.3.1 — a page break that ends the section's last paragraph and
      // the page the next one begins are one break, not a blank page between.
      if (sections.breaksOnce && (!onSamePaper || sections.dropsLastBreak)) {
        asm.pendingPageBreak = false;
      }
      // …and Word up to 2010 makes it one where the page holds a footnote,
      // though a section of its break alone stays with what it stands under.
      const opened = blocks[blockIdx];
      const breakAlone =
        next.endIndex === blockIdx + 1 && opened?.kind === 'paragraph' && opened.staysPut === true;
      if (onSamePaper && (breakAlone || !notesEndPage())) {
        asm.startBandSection(next);
        if (sections.overColumns && next.columns && opened?.kind === 'paragraph') {
          asm.openBand(opened.spacingBeforePt);
        }
        // §17.6.4 — a band of columns is evened out where a continuous break
        // ends it, not a next-page one or the document's end (Word for Mac in
        // mode 14 and 15, and LibreOffice: four lines in two columns stand in
        // the first).
        balanceIfEndsContinuous(blockIdx);
        asm.balanceCheck = false;
        continue;
      }
      // Forced: a section owns a page even when the body it holds draws
      // nothing. A title page is written exactly that way — one empty
      // paragraph carrying the sectPr, everything visible living in the
      // header — and letting the page go took the header with it.
      // 090716_Studentische_Arbeit_VWS.docx lost the crest off its first page
      // while keeping it on the rest. Only when the section has produced no
      // page yet, though: past that an empty tail is an empty tail, and the
      // page it would make is thrown away rather than printed blank.
      if (asm.pageHasContent() || asm.pageInSection === 0) asm.flushPage(true);
      else asm.dropPage();
      // §17.6.22 — `oddPage` and `evenPage` name the SHEET the next section
      // opens on, not merely that it opens one: where the count falls on the
      // wrong parity the sheet between is printed BLANK, which is how a
      // chapter always starts on a right-hand page. The blank belongs to the
      // section that ends here — it is printed before the next one begins —
      // so it is flushed while that section's header and footer still stand.
      const opening = sectionCtxs[asm.secIdx + 1]?.properties;
      const wants = opening?.sectionStart;
      if (wants === 'oddPage' || wants === 'evenPage') {
        const first = opening?.pageNumberStart ?? asm.pageNumber;
        if ((first % 2 === 1) !== (wants === 'oddPage')) {
          asm.cursorY = asm.pageTopY();
          asm.flushPage(true);
        }
      }
      asm.secIdx++;
      asm.ctx = sectionCtxs[asm.secIdx]!;
      asm.pageStartCtx = asm.ctx;
      asm.firstSection = asm.ctx.index;
      asm.restartPageNumbers(asm.ctx);
      asm.pageInSection = 0;
      // Every column from the section's own top margin: the page was begun at
      // that of the section before.
      asm.cursorY = asm.pageTopY();
      asm.colStartY = asm.cursorY;
      asm.bandTopY = asm.cursorY;
      asm.sectionStart = true;
      balanceIfEndsContinuous(blockIdx);
      asm.balanceCheck = false;
    }
    // §17.6.4 — a band that ends at a continuous break, gone on to a page of
    // its own, is evened there if the rest of it fits (see balanceCheck).
    if (asm.takeBalanceCheck() && asm.balanceHeightPt === 0) {
      balanceIfEndsContinuous(blockIdx, asm.colStartY - asm.cursorY);
    }

    const block = blocks[blockIdx]!;
    // A drawing anchored out of the flow opens nothing: the paragraph it hangs
    // off, placed after it, is still the section's first.
    const opensSection = asm.sectionStart;
    const anchored = 'float' in block && isOutOfFlowFloat(block.float);
    const opensBand = asm.bandStart;
    if (!anchored) {
      asm.sectionStart = false;
      asm.bandStart = false;
    }
    // A forced page break (w:br w:type="page") carried by the previous block:
    // start this block on a fresh page.
    if (asm.pendingPageBreak) {
      asm.pendingPageBreak = false;
      // Forced: a break on a page that holds nothing still ends it. Two breaks
      // in a row are how a document asks for a blank page — 60293.docx does
      // exactly that and prints three, of which we printed two, collapsing the
      // pair into one.
      asm.flushPage(true);
    }
    // §17.3.1.23 — a drawing anchored off a paragraph that breaks to a new page
    // goes to that page with it. A Word document's reader puts the anchored
    // drawings before their paragraph among the blocks, so placed first they
    // stayed on the page the break ends: Word stands such a picture on the
    // paragraph's own page, and we left it at the foot of the one before.
    // (A spreadsheet's drawings belong to the sheet before the break.)
    if (typesetByWord && anchored && asm.pageHasContent() && brokenFor === undefined) {
      let owner = blockIdx + 1;
      while (owner < blocks.length) {
        const b = blocks[owner]!;
        if (!('float' in b && isOutOfFlowFloat(b.float))) break;
        owner++;
      }
      const para = blocks[owner];
      if (para?.kind === 'paragraph' && para.resolved.pageBreakBefore) {
        asm.flushPage();
        brokenFor = owner;
      }
    }
    // A non-list-item block ends any open list run (tagged PDF).
    if (builder && !(block.kind === 'paragraph' && block.list)) asm.listStack.length = 0;
    // §17.3.1.15/23 — an inline drawing standing for its paragraph (see
    // standingForParagraph) breaks to the next page as that paragraph would,
    // and goes on to the next column where what it keeps with does not fit
    // beside it. Word for Mac opens the page with such a picture or shape;
    // placed where the last block ended, it stood under the page before.
    const drawingBreak =
      block.kind !== 'paragraph' &&
      block.kind !== 'table' &&
      block.pageBreakBefore === true &&
      asm.pageHasContent();
    if (drawingBreak) asm.flushPage();
    const openDrawing = (drawing: DrawingBlock): void => {
      const columnInUse = asm.colInUse();
      asm.cursorY -= asm.openBefore(drawing.spacingBeforePt, opensSection, drawingBreak, opensBand);
      const kept = drawing.keepNext
        ? keptTogetherHeight(blocks, blockIdx, keepEnd(blockIdx), typesetByWord)
        : undefined;
      if (
        kept !== undefined &&
        columnInUse &&
        asm.exclusions.length === 0 &&
        kept > asm.cursorY - asm.bottomLimit()
      ) {
        asm.advanceColumn();
      } else if (asm.cursorY - drawing.heightPt < asm.bottomLimit() && asm.colInUse()) {
        asm.advanceColumn();
      }
    };
    if (block.kind === 'paragraph') {
      // Its drawings may have taken the break already (see above).
      const brokeAhead = brokenFor === blockIdx;
      brokenFor = undefined;
      const ownBreak = block.resolved.pageBreakBefore && (brokeAhead || asm.pageHasContent());
      if (
        !brokeAhead &&
        (block.resolved.pageBreakBefore || block.pageBreakBefore) &&
        asm.pageHasContent()
      ) {
        // A break the paragraph begins with is itself on the page it ends: a
        // section it opens has its first page there.
        if (!block.resolved.pageBreakBefore) asm.bandOpened = undefined;
        asm.flushPage();
      }
      const columnInUse = asm.colInUse();
      // …and HTML's automatic space before is not given to the document's
      // first paragraph: Word for Mac starts one at 72.00 in modes 14 and 15,
      // where a stated 24pt starts at 95.45.
      const opensDocument = opensSection && asm.pages.length === 0 && asm.secIdx === 0;
      const beforePt =
        asm.collapseSpacing && opensDocument && block.resolved.spacingBeforeAuto !== undefined
          ? 0
          : block.spacingBeforePt;
      // §17.11.11 — the endnotes' separator keeps its space before at the top
      // of the page it moves to with the first note, as a section's first
      // paragraph does (Word for Mac).
      const opensNotes = tail !== undefined && blockIdx === tail.start;
      // In LibreOffice a section's break alone parts no spacing: the space
      // after what stands over it is shared with the next section's first
      // paragraph, where Word adds the two up (our probe csm, 22.12).
      const sharedOver =
        sections.sharesOverBreak && block.lines.length === 0 && block.resolved.sectionBreak === true
          ? asm.spacingMark
          : undefined;
      asm.cursorY -= asm.openBefore(beforePt, opensSection || opensNotes, ownBreak, opensBand);
      // …and so does a continuous section's that goes on to the next page.
      const keepsBefore = opensNotes || (opensBand && sections.byWord === true);
      // §17.3.1.14/15 — a paragraph that keeps its lines together, or keeps with
      // the start of the next, goes whole to the next column where this one
      // cannot hold what it keeps: a heading is not left at the foot of a page
      // with its text on the next. Word and LibreOffice move it even where no
      // page would hold it all, and break it there. It moves the way a first
      // line that runs past the foot does, its space before spent here. Not
      // beside a float, whose exclusions shape lines the count cannot foresee.
      const kept = keptTogetherHeight(blocks, blockIdx, keepEnd(blockIdx), typesetByWord);
      if (
        kept !== undefined &&
        columnInUse &&
        asm.exclusions.length === 0 &&
        kept > asm.cursorY - asm.bottomLimit()
      ) {
        asm.advanceColumn();
        if (keepsBefore) asm.cursorY -= asm.openBefore(beforePt, true);
      }
      // Float text wrapping: when the paragraph overlaps an exclusion, re-wrap
      // it with per-line widths (the source paragraph re-lays at the column
      // width); the line loop below adds the matching x offsets.
      let pb = block;
      // §17.6.4 `w:equalWidth="0"` — the blocks were all broken at the FIRST
      // column's measure, because nothing knows which column a block lands in
      // until it is placed. In a section whose columns differ, a paragraph that
      // begins in another one is re-broken at ITS width: fdo77812.docx sets a
      // 132pt column beside a 300pt one and we set the wide one narrow, which
      // cost a page.
      const colW = asm.colWidth();
      if (reflowParagraph && pb.source && Math.abs(colW - asm.builtWidth()) > 0.5) {
        pb = reflowParagraph(pb.source, colW);
      }
      if (reflowParagraph && pb.source && asm.exclusions.length > 0) {
        const widths = asm.lineWidthsFor(pb, asm.cursorY);
        if (widths) pb = reflowParagraph(pb.source, colW, widths);
      }
      // Tagged PDF: a plain paragraph → one P (or heading) element; a list item
      // → an L/LI/LBody/P built on the nesting stack. Its lines all reference
      // the resulting leaf by MCID.
      // Where the paragraph's own rules would go, and the page it started on —
      // moved with it when its first line goes to the next column.
      let borderTopY = asm.cursorY;
      let borderPage = asm.pages.length;
      // §17.3.1.24 — the box its rules make (see BorderBox): the top rule and
      // its space take their room above the first line, wherever that goes.
      const box = block.borderBox;
      const boxRules = box ? ruledSides(pb.resolved.borders) : {};
      const topRule = box && !box.joinsAbove ? boxRules.top : undefined;
      const topDepth = topRule ? frameRuleDepth(topRule) + ruleShadow(topRule) : 0;
      const topRoom = box?.topPt ?? 0;
      const insideH = pb.resolved.borders?.insideH;
      const betweenRule =
        box?.joinsBelow === true && insideH && insideH.style !== 'none' ? insideH : undefined;
      // The box's sides, from the left of the column: a hanging first line
      // stands in it (pN), one indented further does not (pO).
      const { left: boxLeft, right: boxRight } = boxSides(pb.resolved);
      const ownBox = boxGoesOn;
      boxGoesOn = undefined;
      // The top of the part of the box in this column, and whether a line of
      // the paragraph stands anywhere yet.
      let partTopY = asm.cursorY;
      let firstPart = true;
      let linePlaced = false;
      if (
        box?.joinsAbove === true &&
        ownBox?.page === asm.pages.length &&
        ownBox.colLeft === asm.colLeft()
      ) {
        partTopY = ownBox.yUp;
      }
      asm.cursorY -= topRoom;
      // §17.3.1.31 — the shading of the part of the paragraph in each column
      // it runs through, painted as the part ends there: Word shades a
      // paragraph broken over pages on every page it reaches (probes sJ, sK).
      let shadeTopY = partTopY - topDepth;
      const shadeBand = (): void => {
        if (!linePlaced || !pb.resolved.shading || asm.cursorY >= shadeTopY - 0.01) return;
        const band = box
          ? paragraphShadingItem(
              pb.resolved,
              asm.colLeft() + boxLeft,
              asm.colLeft() + asm.colWidth() - boxRight,
              shadeTopY,
              asm.cursorY,
              asm.ctx.pageHeight,
              undefined,
              boxShadeReach(pb.resolved.borders),
            )
          : paragraphShadingItem(
              pb.resolved,
              asm.colLeft() + pb.resolved.indentLeft,
              asm.colLeft() + asm.colWidth() - pb.resolved.indentRight,
              shadeTopY,
              asm.cursorY,
              asm.ctx.pageHeight,
            );
        if (band) asm.current.push(band);
      };
      // §17.3.1.24 — the rules of the part of the box in this column: its side
      // rules all the way, the top rule over its first part and the bottom one
      // under its last, none where it breaks (pP).
      const rulePart = (last: boolean): void => {
        if (!box || !linePlaced || asm.cursorY >= partTopY - 0.01) return;
        const bottomRule = last && !box.joinsBelow ? boxRules.bottom : undefined;
        const top = firstPart ? topRule : undefined;
        const x = asm.colLeft() + boxLeft;
        const width = Math.max(0, asm.colWidth() - boxLeft - boxRight);
        asm.current.push(
          ...frameChromeItems(
            {
              rules: {
                ...(top ? { top } : {}),
                ...(bottomRule ? { bottom: bottomRule } : {}),
                ...(boxRules.left ? { left: boxRules.left } : {}),
                ...(boxRules.right ? { right: boxRules.right } : {}),
              },
            },
            x,
            asm.cursorY,
            width,
            partTopY - ruleShadow(top) - asm.cursorY,
            asm.ctx.pageHeight,
            true,
          ),
        );
        firstPart = false;
      };
      const shadePart = (): void => {
        shadeBand();
        rulePart(false);
      };
      // A new part of the paragraph, in the column the cursor stands in now:
      // the box's top moves with a first line not placed yet.
      const openPart = (): void => {
        partTopY = asm.cursorY;
        if (!linePlaced) {
          borderTopY = asm.cursorY;
          borderPage = asm.pages.length;
          asm.cursorY -= topRoom;
        }
        shadeTopY = linePlaced ? asm.cursorY : partTopY - topDepth;
      };
      // §17.3.1.44 — where the current column has to end for the paragraph's
      // lines from `from` on, so that neither its first line stands alone at
      // the foot of a column nor its last alone at the head of the next;
      // undefined where the rest of it stays here or nothing asks for it. Not
      // planned beside a float, whose exclusions shape lines the count cannot
      // foresee.
      const keptColumnEnd = (from: number): number | undefined => {
        const n = pb.lines.length;
        // Where the line will stand: under the floats that leave it no room,
        // as the walk below puts it…
        let start = asm.cursorY;
        const first = pb.lines[from];
        for (let guard = 0; first && guard < 8 && asm.exclusions.length > 0; guard++) {
          const h = computeLineHeight(first, pb.resolved);
          const blocked = asm.lineGeometryAt(start, h).blockedUntilYUp;
          if (blocked === undefined || blocked >= start) break;
          start = blocked;
        }
        // …and a float that stands wholly above it sets none of the lines left:
        // Word holds an orphan under a frame as under text (fn-fr9 nM).
        const beside = asm.exclusions.some((e) => e.bottomYUp < start - 0.01);
        if (!pb.resolved.widowControl || n < 2 || beside) return undefined;
        let end = asm.firstLineOverflowing(pb, from, start);
        if (end >= n) return undefined;
        // A break the author put there ends the column, and leaves nothing
        // alone that the column could keep: Word moves none of the lines
        // before a column or page break on with the one after it.
        if (pb.columnBreakLines?.has(end) || pb.pageBreakLines?.has(end)) return undefined;
        if (n - end === 1) end--;
        if (from === 0 && end === 1) end = 0;
        // A column that holds nothing yet takes a line however the rest falls,
        // or nothing would ever be placed.
        if (end <= from) return asm.mayLeaveColumn() ? from : from + 1;
        return end;
      };
      // The next column, for a line not placed yet: the paragraph's rules move
      // with its first line.
      const advanceBefore = (lineIdx: number): void => {
        openedHere = undefined;
        shadePart();
        asm.advanceColumn();
        if (lineIdx === 0 && keepsBefore) asm.cursorY -= asm.openBefore(beforePt, true);
        openPart();
      };
      // Whether the paragraph's first line in this column opened it, and the
      // line before which the lines widow control holds under one whose note
      // went on end (see heldLinesEnd).
      let openedHere: boolean | undefined;
      let heldUntil = pb.staysPut ? 1 : -1;
      let columnEnd = keptColumnEnd(0);
      let structId: number | undefined;
      let markerLblId: number | undefined;
      // §14.8.4.3.3 Lbl: the first line's leading marker tokens split into
      // their own marked-content sequence when the geometry is simple — base
      // LTR, left-aligned (the dominant list case). Justified/centered/RTL
      // lines keep the marker inside the P, exactly as before.
      const firstLine = pb.lines[0];
      const splitMarker =
        builder !== undefined &&
        pb.list !== undefined &&
        firstLine !== undefined &&
        pb.resolved.alignment === 'left' &&
        pb.resolved.bidi !== true &&
        !firstLine.tokens.some((t) => t.bidiLevel % 2 === 1) &&
        firstLine.tokens.some((t) => t.kind === 'text' && t.listMarker) &&
        firstLine.tokens.some((t) => !(t.kind === 'text' && t.listMarker));
      if (builder) {
        if (pb.list) {
          const nodes = listItemParagraphNode(builder, asm.listStack, pb.list, splitMarker);
          structId = nodes.pId;
          markerLblId = nodes.lblId;
        } else {
          structId = builder.create(paragraphStructType(pb.resolved), builder.root).id;
        }
        // §14.9.2 per-element /Lang: tag a paragraph whose dominant run language
        // differs from the document default so AT switches pronunciation.
        const lang = dominantParagraphLang(pb.lines);
        if (lang && lang !== defaultLang) builder.node(structId).lang = lang;
      }
      let firstLineOfBlock = true;
      // The x of the far side of a float, when the line before this one filled
      // the near side of it and left this one its other half.
      let pairPending: number | undefined;
      for (const [lineIdx, line] of pb.lines.entries()) {
        // §17.3.3.1 — the line after a page break starts the next page, from
        // whichever column of this one the break stands in…
        if (pb.pageBreakLines?.has(lineIdx) && asm.pageHasContent()) {
          shadePart();
          asm.flushPage();
          openPart();
          openedHere = undefined;
          columnEnd = keptColumnEnd(lineIdx);
        }
        // …and the line after a column break the next column, even when this
        // one has room to spare.
        if (pb.columnBreakLines?.has(lineIdx) && asm.colHasContent()) {
          advanceBefore(lineIdx);
          columnEnd = keptColumnEnd(lineIdx);
        }
        // §17.3.1.44 — …and so does the line the column has to end before, so
        // that the paragraph's first or last line does not stand alone.
        if (lineIdx === columnEnd && asm.mayLeaveColumn()) {
          advanceBefore(lineIdx);
          columnEnd = keptColumnEnd(lineIdx);
        }
        const h = computeLineHeight(line, pb.resolved);
        let newNotes = asm.lineFootnotes(line);
        // §17.11 — the line whose note the page could not make room for, once
        // the columns before it gave theirs, begins the next page (NoteFit).
        if (asm.breaksBefore(newNotes) && asm.pageHasContent()) {
          shadePart();
          asm.flushPage(false, true);
          openPart();
          openedHere = undefined;
          newNotes = asm.lineFootnotes(line);
          columnEnd = keptColumnEnd(lineIdx);
        }
        // On until a column holds it: a note carried on that fills the page it
        // goes on to leaves no room on that one either (see mayLeaveColumn).
        // Each page takes some of the note, and one it does not open holds
        // the line as before. Nor does any column of a band begun too low.
        let moved = false;
        const held = lineIdx < heldUntil;
        while (
          !held &&
          asm.cursorY - h < asm.lineLimit(asm.notesNeed(newNotes)) &&
          (moved ? asm.pageNotes.length > 0 || asm.bandBeganLow() : asm.mayLeaveColumn())
        ) {
          advanceBefore(lineIdx);
          moved = true;
          newNotes = asm.lineFootnotes(line); // reserve restarts on the fresh page
          columnEnd = keptColumnEnd(lineIdx);
        }
        // §17.6.4 — a page the paragraph goes on to evens the rest of a band
        // a continuous break ends (see balanceCheck).
        if (lineIdx > 0 && asm.takeBalanceCheck() && asm.balanceHeightPt === 0) {
          const rest = paragraphLines(pb, lineIdx, pb.lines.length);
          balanceIfEndsContinuous(blockIdx + 1, asm.colStartY - asm.cursorY, rest);
        }
        openedHere ??= !asm.mayLeaveColumn();
        let noteRoom = asm.cursorY - h - (asm.pageMargins().bottom + asm.noteReserve);
        // §17.3.1.44 — a note this line sends on ends the column with it,
        // unless widow control keeps more of the paragraph here: the band
        // leaves them their room, and their notes go on too.
        if (!held && newNotes.length > 0 && asm.carriedNotes.length === 0) {
          const open = asm.pageNotes.length > 0;
          const room = Math.min(noteRoom, asm.earlyRoom());
          if (asm.planNotes(newNotes, room, open, false).carrying) {
            const end = asm.heldLinesEnd(pb, lineIdx, openedHere);
            const pieces = open ? asm.pageNotes : [];
            if (
              end > lineIdx + 1 &&
              asm.holdsLines(pb, lineIdx, end, newNotes, room, open, pieces)
            ) {
              heldUntil = end;
              for (let k = lineIdx + 1; k < end; k++) {
                noteRoom -= computeLineHeight(pb.lines[k]!, pb.resolved);
              }
            }
          }
        }
        asm.placeNotes(newNotes, noteRoom);
        if (firstLineOfBlock) {
          firstLineOfBlock = false;
          linePlaced = true;
          // ISO 32000-1 §12.3.3 — a heading opens an outline item, jumping to
          // the top of its first line. The column's left edge rather than the
          // text's: a viewer that honours /XYZ's left puts it at the window's
          // edge, and an RTL heading set at the right would otherwise start
          // off the window to its left.
          if (outlineMarks && pb.source) {
            for (const [k, seed] of outlineSeedsOf(pb.resolved, pb.source).entries()) {
              const key = k === 0 ? blockIdx : `${String(blockIdx)}/${String(k)}`;
              const own = seed.stated === true ? undefined : structId;
              asm.markOutline(key, seed, asm.colLeft(), seed.topPt ?? asm.cursorY, own);
            }
          }
          if (pb.bookmarks && asm.bookmarkPositions) {
            for (const bookmarkName of pb.bookmarks) {
              if (!asm.bookmarkPositions.has(bookmarkName)) {
                asm.bookmarkPositions.set(bookmarkName, {
                  pageIdx: asm.pages.length,
                  yTopPt: asm.cursorY,
                });
              }
            }
          }
        }
        // §20.4.2.3 `bothSides` — this line is the RIGHT half of the baseline
        // the last one opened, on the far side of the float between them: it
        // stands at that same baseline rather than a line below it.
        const pairedNow = pairPending;
        pairPending = undefined;
        // A frame's near side left blank: this line opens the baseline, and
        // stands on its far side.
        const farOnly = line.blankSide === 'near';
        if (pairedNow === undefined) {
          // A float that leaves no room beside it pushes the line under itself.
          // Two of them stacked push twice, so the walk repeats — bounded, since
          // each step lands strictly below the exclusion it cleared.
          for (let guard = 0; guard < 8 && asm.exclusions.length > 0; guard++) {
            const blocked = asm.lineGeometryAt(asm.cursorY, h).blockedUntilYUp;
            if (blocked === undefined || blocked >= asm.cursorY) break;
            asm.cursorY = blocked;
          }
          asm.cursorY -= h;
          // §17.11 — a column may end under this line, as widow control and
          // keeping the lines together let it (see flowCuts).
          const left = pb.lines.length - lineIdx - 1;
          const { keepLines, widowControl } = pb.resolved;
          if (left === 0 || (!keepLines && (!widowControl || (lineIdx >= 1 && left >= 2)))) {
            asm.markFlowCut();
          }
        }
        const indentLeft = lineLeftPt(pb.resolved, line.firstLine);
        const offset = alignmentOffset(
          lineAlignment(line),
          line.contentWidthPt,
          line.availableWidthPt,
        );
        const baselineY = pt(
          asm.ctx.pageHeight - (asm.cursorY + lineBaselineOffset(line, pb.resolved)),
        );
        const geometry =
          asm.exclusions.length > 0
            ? asm.lineGeometryAt(asm.cursorY + h, h, pb.resolved.indentLeft)
            : undefined;
        if (asm.dropCaps.length > 0) asm.besideDropCaps(asm.cursorY + h, h);
        asm.lastLineFootYUp = asm.cursorY;
        const exclusionShift =
          pairedNow ?? (farOnly ? geometry?.pair?.xOffset : undefined) ?? geometry?.xOffset ?? 0;
        // …and if the float here leaves room on both sides, the NEXT line fills
        // the other one at this same baseline — unless that side stands blank.
        if (
          pairedNow === undefined &&
          !farOnly &&
          line.blankSide !== 'far' &&
          geometry?.pair &&
          Math.abs(line.availableWidthPt - geometry.width) < 1
        ) {
          pairPending = geometry.pair.xOffset;
        }
        const originX = asm.colLeft() + indentLeft + offset + exclusionShift;
        if (markerLblId !== undefined && line === firstLine) {
          // Marker glyphs → Lbl, the rest of the line → P. Both segments keep
          // the original baseline; the body segment starts where the marker's
          // advance ends (left-aligned guard ⇒ offset is 0 for both).
          let k = 0;
          let markerWidth = 0;
          while (k < line.tokens.length) {
            const t = line.tokens[k]!;
            if (t.kind !== 'text' || !t.listMarker) break;
            markerWidth += t.widthPt;
            k++;
          }
          asm.current.push({
            type: 'line',
            line: { ...line, tokens: line.tokens.slice(0, k), isLastInParagraph: false },
            originX: pt(originX),
            baselineY,
            structId: markerLblId,
          });
          asm.current.push({
            type: 'line',
            line: { ...line, tokens: line.tokens.slice(k) },
            originX: pt(originX + markerWidth),
            baselineY,
            ...(structId !== undefined ? { structId } : {}),
          });
        } else {
          asm.current.push({
            type: 'line',
            line,
            originX: pt(originX),
            baselineY,
            ...(structId !== undefined ? { structId } : {}),
          });
        }
        asm.emitLineNumber(baselineY, line);
        // §17.11.23 — a separator mark's rule, on its own line.
        if (lineIdx === 0 && pb.rules) {
          const lineTop = asm.ctx.pageHeight - (asm.cursorY + h);
          for (const rule of pb.rules) {
            asm.current.push({
              type: 'fill',
              x: pt(asm.colLeft() + rule.x),
              y: pt(lineTop + rule.dy),
              width: pt(rule.width),
              height: pt(rule.thickness),
              fillColorHex: rule.colorHex,
            });
          }
        }
      }
      // §17.3.1.24 — the bottom rule stands its space under the last line,
      // and the band reaches it; a box that goes on below runs on from here.
      const bottomRule = box && !box.joinsBelow ? boxRules.bottom : undefined;
      if (bottomRule) asm.cursorY -= bottomRule.spacePt ?? 0;
      if (betweenRule) asm.cursorY -= betweenRule.spacePt ?? 0;
      // §17.3.1.31 — the shading of the paragraph's last part.
      shadeBand();
      if (bottomRule) asm.cursorY -= frameRuleDepth(bottomRule);
      if (betweenRule && linePlaced) {
        asm.current.push(
          ...betweenRuleItems(
            pb.resolved,
            betweenRule,
            asm.colLeft(),
            asm.colLeft() + asm.colWidth(),
            asm.cursorY,
            asm.ctx.pageHeight,
          ),
        );
        asm.cursorY -= frameRuleDepth(betweenRule);
      }
      if (box) {
        rulePart(true);
        // §17.3.4 — and its shadow under it.
        asm.cursorY -= ruleShadow(bottomRule);
        if (box.joinsBelow) {
          boxGoesOn = { page: asm.pages.length, colLeft: asm.colLeft(), yUp: asm.cursorY };
        }
      }
      // §17.3.1.24 `w:pBdr` — the rules around a paragraph outside a box, each
      // standing `w:space` points off the text it frames. Drawn only when the
      // paragraph stayed on one page: a rule around a fragment is a rule in
      // the wrong place, and one drawn nowhere is what such a paragraph got
      // before.
      if (!box && asm.pages.length === borderPage) {
        asm.current.push(
          ...paragraphDecoration(
            pb.resolved,
            asm.colLeft() + pb.resolved.indentLeft,
            asm.colLeft() + asm.colWidth() - pb.resolved.indentRight,
            borderTopY,
            asm.cursorY,
            asm.ctx.pageHeight,
            false,
          ),
        );
      }
      asm.cursorY -= pb.spacingAfterPt;
      asm.closeAfter(pb.spacingAfterPt);
      if (sharedOver) asm.spacingMark = sharedOver;
      if (pb.pageBreakAfter) asm.pendingPageBreak = true;
    } else if (block.kind === 'image') {
      const figId = builder ? createFigure(builder, block.altText, 'Image') : undefined;
      const emitImageAt = (x: number, topYUp: number, sink: Array<PageItem>) => {
        const ins = block.drawInset;
        sink.push({
          type: 'image',
          x: pt(x + (ins?.dxPt ?? 0)),
          y: pt(asm.ctx.pageHeight - (topYUp - (ins?.dyTopPt ?? 0))),
          width: pt(ins?.widthPt ?? block.widthPt),
          height: pt(ins?.heightPt ?? block.heightPt),
          imageResourceName: block.resourceName,
          ...(block.crop ? { crop: block.crop } : {}),
          ...(block.wash ? { wash: block.wash } : {}),
          ...(block.alpha !== undefined ? { alpha: block.alpha } : {}),
          ...(block.rotationDeg ? { rotationDeg: block.rotationDeg } : {}),
          ...(block.flipH ? { flipH: true } : {}),
          ...(block.flipV ? { flipV: true } : {}),
          ...(block.flipH ? { flipH: true } : {}),
          ...(block.flipV ? { flipV: true } : {}),
          ...(figId !== undefined ? { structId: figId } : {}),
        });
        if (block.outline) {
          sink.push(
            ...pictureOutlineItems(
              block.outline,
              x + (ins?.dxPt ?? 0),
              asm.ctx.pageHeight - (topYUp - (ins?.dyTopPt ?? 0)),
              ins?.widthPt ?? block.widthPt,
              ins?.heightPt ?? block.heightPt,
              figId,
            ),
          );
        }
      };
      if (isOutOfFlowFloat(block.float)) {
        const fx = asm.floatX(block.float, block.widthPt);
        const fy = asm.floatTopYUp(block.float, block.heightPt);
        emitImageAt(
          fx,
          fy,
          PageAssembler.zSink(
            block.float.behind ? asm.floatsBehind : asm.floatsFront,
            block.float.zOrder,
          ),
        );
        if (block.float.wrap !== 'none') {
          asm.excludeFloat(block.float, fx, fy, block.widthPt, block.heightPt);
        }
      } else {
        openDrawing(block);
        asm.cursorY -= block.heightPt;
        // §17.3.1.13 — a picture standing on its own line is placed by its
        // paragraph's alignment, exactly as a shape below is.
        // n764745-alignment.docx right-aligns its banner and we drew it against
        // the left margin.
        const offset = alignmentOffset(block.resolvedAlignment, block.widthPt, asm.colWidth());
        emitImageAt(asm.colLeft() + offset, asm.cursorY + block.heightPt, asm.current);
        asm.cursorY -= block.spacingAfterPt;
        asm.closeAfter(sharedAfter(block));
      }
    } else if (block.kind === 'shape') {
      // Shapes are atomic — never split across asm.pages.
      const figId = builder ? createFigure(builder, block.altText, 'Shape') : undefined;
      const emitShapeAt = (x: number, bottomYUp: number, sink: Array<PageItem>) =>
        emitShapeItems(block, x, bottomYUp, sink, asm.ctx.pageHeight, figId);
      if (isOutOfFlowFloat(block.float)) {
        // A text frame an earlier pass pinned stands there (see FramePins),
        // its room claimed from the page's top.
        const pin = asm.framePins?.pinned.get(block);
        const pinned = pin !== undefined && pin.page === asm.pages.length ? pin : undefined;
        // One anchored to the text that would cross the foot of the page goes
        // on to the next, and the text after it with it: Word for Mac moves a
        // frame 72 pt tall with 53.5 pt left to the next page's top, whether
        // text may stand beside it or not (probes fn-fr9 nK, nL), and keeps
        // one 24 pt tall (nM).
        if (
          !pinned &&
          textAnchored(block.float) &&
          asm.mayLeaveColumn() &&
          asm.floatTopYUp(block.float, block.heightPt) - block.heightPt < asm.lineLimit(0) - 0.01
        ) {
          asm.advanceColumn();
        }
        const fx = asm.floatX(block.float, block.widthPt);
        const fy = pinned ? pinned.topYUp : asm.floatTopYUp(block.float, block.heightPt);
        const sink = PageAssembler.zSink(
          block.float.behind ? asm.floatsBehind : asm.floatsFront,
          block.float.zOrder,
        );
        const from = sink.length;
        emitShapeAt(fx, fy - block.heightPt, sink);
        if (block.float.dropCap && sink === asm.floatsFront) {
          const gap = block.float.wrapDist?.rightPt ?? 0;
          const bottomYUp = fy - block.heightPt;
          const cap = {
            items: sink,
            from,
            to: sink.length,
            x0: fx - gap,
            x1: fx + block.widthPt + gap,
            topYUp: fy,
            bottomYUp,
            heightPt: block.heightPt,
            footYUp: bottomYUp,
          };
          asm.dropCaps.push(cap);
          asm.clipDropCap(cap);
        } else if (block.float.textFrame === true && !block.float.dropCap) {
          clipTextFrameItems(sink, from, fx, fy, block, asm.ctx.pageHeight);
        }
        if (block.float.wrap !== 'none' && !pinned) {
          asm.excludeFloat(block.float, fx, fy, block.widthPt, block.heightPt);
          // A frame anchored to the text whose room lines already set reach
          // into: the next pass sets them around it (see FramePins).
          const foot = asm.lastLineFootYUp;
          const reach = fy + (block.float.wrapDist?.topPt ?? 0);
          if (
            asm.framePins &&
            textAnchored(block.float) &&
            foot !== undefined &&
            foot < reach - 0.01
          ) {
            asm.framePins.wants.push({
              block,
              page: asm.pages.length,
              topYUp: fy,
              room: { ...asm.exclusions[asm.exclusions.length - 1]! },
            });
          }
        }
      } else {
        openDrawing(block);
        asm.cursorY -= block.heightPt;
        const offset = alignmentOffset(block.resolvedAlignment, block.widthPt, asm.colWidth());
        emitShapeAt(asm.colLeft() + offset, asm.cursorY, asm.current);
        asm.cursorY -= block.spacingAfterPt;
        asm.closeAfter(block.spacingAfterPt);
      }
    } else if (block.kind === 'chart') {
      // Charts are atomic. Their primitives are in a local y-up frame; the
      // stored transform translates to the chart box's bottom-left (x, y in the
      // internal y-up cursor frame) composed with the page flip. The whole
      // chart is one Figure (alt = its title); its shapes + labels carry that id.
      const figId = builder
        ? createFigure(builder, block.altText, block.figureRole ?? 'Chart')
        : undefined;
      const emitChartAt = (x: number, bottomYUp: number, sink: Array<PageItem>) => {
        sink.push(...chartPageItems(block, x, bottomYUp, asm.ctx.pageHeight, figId));
      };
      if (isOutOfFlowFloat(block.float)) {
        const fx = asm.floatX(block.float, block.widthPt);
        const fy = asm.floatTopYUp(block.float, block.heightPt);
        emitChartAt(
          fx,
          fy - block.heightPt,
          PageAssembler.zSink(
            block.float.behind ? asm.floatsBehind : asm.floatsFront,
            block.float.zOrder,
          ),
        );
        if (block.float.wrap !== 'none') {
          asm.excludeFloat(block.float, fx, fy, block.widthPt, block.heightPt);
        }
      } else {
        openDrawing(block);
        asm.cursorY -= block.heightPt;
        const offset = alignmentOffset(block.resolvedAlignment, block.widthPt, asm.colWidth());
        emitChartAt(asm.colLeft() + offset, asm.cursorY, asm.current);
        asm.cursorY -= block.spacingAfterPt;
        asm.closeAfter(sharedAfter(block));
      }
    } else {
      const colCount = block.rows.reduce(
        (max, r) =>
          Math.max(
            max,
            r.cells.reduce((s, c) => Math.max(s, c.colStart + c.colSpan), 0),
          ),
        0,
      );
      // §17.4.58 — a FLOATING table stands at its own anchor, whole, and the
      // flow runs past it. fdo77887.docx anchors a form to the top of the page
      // and we laid it out in the flow, where its first row alone is taller
      // than the space left and pushed the whole page down to the next one.
      // …but only when it FITS the page it is anchored to. A float is emitted
      // whole, and a table taller than the page would lose every row past the
      // bottom edge; laid out in the flow it is merely in the wrong place, and
      // all of it is there. Word and LibreOffice break a floating table across
      // pages, which the float sinks have no way to express.
      const anchorY = isOutOfFlowFloat(block.float)
        ? asm.floatTopYUp(block.float, block.heightPt)
        : 0;
      if (isOutOfFlowFloat(block.float) && anchorY - block.heightPt >= asm.ctx.marginBottom) {
        const fx = asm.floatX(block.float, block.totalWidthPt);
        const fy = anchorY;
        const sink = PageAssembler.zSink(
          block.float.behind ? asm.floatsBehind : asm.floatsFront,
          block.float.zOrder,
        );
        let rowY = fy;
        for (const [ri, row] of block.rows.entries()) {
          // A vertical merge's box, as the flow measures it: the table stands
          // here whole, so all of it. Left to its first row, a slide table's
          // turned cell over three rows set its lines up from the first row's
          // foot, over the header above it (customGeo.pptx's "Grade Five").
          const mergedHeights = row.cells.some((c) => c.mergeRole === 'start')
            ? row.cells.map((c) =>
                c.mergeRole === 'start'
                  ? mergedBoxHeightPt(block.rows, ri, c.colStart, Number.POSITIVE_INFINITY)
                  : undefined,
              )
            : undefined;
          emitRowChunk(
            sink,
            row,
            fx,
            rowY,
            asm.ctx.pageHeight,
            colCount,
            undefined,
            mergedHeights,
            cellAnchorCtx(asm),
          );
          rowY -= row.heightPt;
          // Its notes stand at the foot of the page it is anchored on.
          asm.placeNotes(asm.rowFootnotes(row));
        }
        if (block.float.wrap !== 'none') {
          asm.excludeFloat(block.float, fx, fy, block.totalWidthPt, block.heightPt);
        }
        continue;
      }
      // Leading header rows (w:tblHeader / _xlnm.Print_Titles) repeat at the top
      // of every continuation page. Only the maximal leading prefix repeats —
      // a header flagged mid-table is not a repeating title.
      const headerRows: Array<RowLayout> = [];
      for (const r of block.rows) {
        if (r.isHeader) headerRows.push(r);
        else break;
      }
      const headerHeightPt = headerRows.reduce((s, r) => s + r.heightPt, 0);
      /**
       * Whether the heading rows go on to the next page with the row after
       * them, which begins there: no room is left under them for it, or for
       * the first piece of it a page break may cut (TableBlock.headingKept).
       */
      const headingMovesOn = (): boolean => {
        const next = block.rows[headerRows.length];
        const under = asm.cursorY - asm.bottomLimit() - headerHeightPt;
        if (!next) return under < 0;
        if (next.breakBefore) return true;
        const room = under - pageBottomRoom(next);
        if (next.heightPt <= room) return false;
        return room <= 0 || rowMovesWhole(next, room) || brokenAt(next, room, room) === undefined;
      };
      const headingHolds = (): boolean =>
        block.headingKept !== 'withinPage' || headerHeightPt <= asm.ctx.pageContentHeight;
      // Whether the page in hand opened with a row the heading would not go over.
      let headingLeftOut = false;

      // Tagged PDF: Table → one TR per row → one TD per logical cell (skipping
      // vMerge continuation cells, which are covered by the origin's span) → P
      // holding the cell's content — or, in a cell holding a heading, one
      // element per paragraph (see cellParagraphNodes). The same TD/P node is
      // reused across row chunks (page splits), so its MCRs accumulate like a
      // split paragraph.
      const tableNode = builder ? builder.create('Table', builder.root) : undefined;
      // §17.6.4 — in the column it stands in: a table that runs on to the
      // next column of a section goes on at that column's left, not over the
      // first's (Word for Mac: rows 52 on at x 324 in two columns of 216).
      let tableX = asm.colLeft() + block.xOffsetPt;
      // §20.5 — the drawings over a spreadsheet grid go down the pages with
      // it (TableBlock.overlay), each page showing what lies over its rows.
      const sheetView = block.overlay ? new SheetView(block.overlay, tableX, builder) : undefined;
      // The table's row, or piece of one, set last, which closes the page
      // when a break comes before the next (emitPageBottomEdge).
      let lastPiece: RowLayout | undefined;
      for (let ri = 0; ri < block.rows.length; ri++) {
        const row = block.rows[ri]!;
        const isLeadingHeader = ri < headerRows.length;
        let cellStructIds: Array<number | undefined> | undefined;
        let lineStructIds: Map<Line, number> | undefined;
        if (builder && tableNode) {
          const b = builder;
          const tr = b.create('TR', tableNode);
          // Header-row cells are TH with /Scope /Column (§14.8.5.2) so AT binds
          // them to the data cells beneath; all other cells are TD. Spanning
          // cells carry /ColSpan (gridSpan) and /RowSpan (vertical merge).
          cellStructIds = row.cells.map((cell) => {
            if (cell.mergeRole === 'middle' || cell.mergeRole === 'end') return undefined;
            const cellNode = b.create(row.isHeader ? 'TH' : 'TD', tr);
            if (row.isHeader) cellNode.scope = 'Column';
            if (cell.colSpan > 1) cellNode.colSpan = cell.colSpan;
            const rowSpan = tableCellRowSpan(block.rows, ri, cell.colStart);
            if (rowSpan > 1) cellNode.rowSpan = rowSpan;
            const own = cellParagraphNodes(b, cellNode, cell.lines);
            if (!own) return b.create('P', cellNode).id;
            lineStructIds ??= new Map();
            for (const [line, id] of own.byLine) lineStructIds.set(line, id);
            return own.rest;
          });
        }
        // §17.4.6 — a row that will not fit is BROKEN at the page's edge, not
        // moved whole: Word splits a row unless `w:cantSplit` forbids it. The
        // first piece takes the room left here and the rest a page apiece, so
        // table-row-data-displayed-twice.docx's one 713pt row now ends where
        // the page does instead of printing over what follows.
        // §17.4.66 — a Word row keeps room under it for the bottom it draws
        // where the page ends after it (emitPageBottomEdge), and a piece of it
        // carried onto a page for the top it draws there (rowOnCarriedPage).
        const closePt = typesetByWord ? pageBottomRoom(row) : 0;
        // A manual <rowBreaks> break, or a Word row's w:pageBreakBefore, forces
        // a new page even when the row would fit, and leaves it no room here. A
        // header row further down cannot break — it only repeats — but the
        // table's FIRST row can, header or not: a spreadsheet band after the
        // first starts on a page of its own, and with the headings printed
        // its first row is the letters. Refused there, every band ran on
        // under the one before it, mid-page.
        // …and a page carrying only a FLOAT is a page: a spreadsheet band
        // whose columns hold no cells but which a drawing runs across is
        // exactly that, and measured by `current` alone the band after it
        // never broke — picture.xlsx's coin ran over three page-columns and
        // the last two landed on one page, side by side.
        const opensOwnPage =
          row.breakBefore === true && (ri === 0 || !isLeadingHeader) && asm.pageHasContent();
        const room = opensOwnPage ? 0 : asm.cursorY - asm.bottomLimit() - closePt;
        const fullPage = asm.ctx.pageContentHeight;
        const page = fullPage - closePt;
        const restPage = typesetByWord ? page - pageTopRoom(row) : page;
        // §17.4.49 — each page a Word row goes on to opens with the heading
        // rows, and its piece there has the room under them (Word for Mac, 46
        // lines to the page: a row of 100 lines under a heading of three goes
        // 43, 43 and 14, the heading over each).
        const underHeading =
          typesetByWord && !isLeadingHeader && headerRows.length > 0
            ? restPage - headerHeightPt
            : undefined;
        // …and the heading rows are never broken themselves, but where one is
        // taller than a page. LibreOffice breaks even a w:cantSplit row that is
        // taller than the room under them, which Word sets without them.
        const movesWhole = (roomPt: number): boolean =>
          (typesetByWord && isLeadingHeader && headingHolds()) ||
          (rowMovesWhole(row, roomPt) &&
            !(
              block.headingKept === 'withinPage' &&
              row.cantSplit === true &&
              underHeading !== undefined &&
              row.heightPt > underHeading &&
              roomPt >= underHeading - 1e-6 &&
              !rowMovesWhole({ ...row, cantSplit: false }, roomPt)
            ));
        const chunksFor = (roomPt: number): Array<RowLayout> => {
          if (row.heightPt <= roomPt) return [row];
          if (asm.colInUse() && roomPt > 0 && !movesWhole(roomPt)) {
            const beneath =
              underHeading !== undefined ? brokenAt(row, roomPt, underHeading) : undefined;
            const pieces = beneath?.every((piece, i) => i === 0 || piece.heightPt <= underHeading!)
              ? beneath
              : brokenAt(row, roomPt, restPage);
            if (pieces) return pieces;
          }
          // It goes on to the next page whole, and is broken there where it is
          // taller than the room under the heading.
          if (
            underHeading !== undefined &&
            row.heightPt > underHeading &&
            underHeading > 0 &&
            !movesWhole(underHeading)
          ) {
            const pieces = brokenAt(row, underHeading, underHeading);
            if (pieces) return pieces;
          }
          if (row.heightPt <= fullPage) return [row];
          return row.exactHeight
            ? // A pinned row taller than the page: Word gives it a page of
              // its own and carries nothing of it over — an 800pt row on a
              // 728.5pt page, and the next row at the top of the next one.
              [clipRowToHeight(row, fullPage)]
            : // Taller than any page: chunked whatever the row says, because
              // the alternative is losing everything past the first page.
              splitRowIntoChunks(row, page, restPage);
        };
        let chunks = chunksFor(room);
        // §17.11 — a footnote stands at the foot of the page its reference
        // does, a reference in a cell as one in the text: the piece of the
        // row this page takes leaves room for the notes its lines bring. Word
        // breaks a row of twenty lines with notes in its 3rd and 18th after
        // the 10th, the first note under it and the second on the next page.
        // Held back for the notes of lines the piece then leaves to the next
        // page, the room goes back to the row: the piece is the most lines
        // that fit together with their own notes.
        const fitsWithNotes = (piece: RowLayout): boolean =>
          piece.heightPt + asm.notesNeed(asm.rowFootnotes(piece)) <= room;
        /**
         * How far down `piece` the line ends whose note will not fit whole in
         * the band under it — the first that goes on, as placeNotes takes
         * them in order — or undefined when they all fit.
         */
        const cutUnderCarriedNote = (piece: RowLayout): number | undefined => {
          const refs = asm.rowFootnotes(piece);
          if (refs.length === 0) return undefined;
          let left = asm.cursorY - piece.heightPt - (asm.pageMargins().bottom + asm.noteReserve);
          if (asm.pageNotes.length === 0) left -= asm.separatorHeight();
          const goesOn = refs.find((x) => (left -= x.heightPt) < -1e-6);
          if (!goesOn) return undefined;
          let at: number | undefined;
          for (const cell of piece.cells) {
            let y = cell.padTopPt;
            for (const [i, line] of cell.lines.entries()) {
              y += (cell.lineGaps?.get(i) ?? 0) + computeLineHeight(line, line.resolved);
              if (asm.lineFootnotes(line).some((x) => x.id === goesOn.id)) {
                at = Math.min(at ?? y, y);
                break;
              }
            }
          }
          return at !== undefined && at < piece.heightPt - 1e-6 ? at : undefined;
        };
        let reserve = 0;
        for (let k = 0; k < 6; k++) {
          const need = asm.notesNeed(asm.rowFootnotes(chunks[0]!));
          if (chunks[0]!.heightPt + need <= room) {
            if (need >= reserve) break;
            const wider = chunksFor(room - need);
            if (!fitsWithNotes(wider[0]!)) break;
            chunks = wider;
            reserve = need;
            continue;
          }
          if (need <= reserve) break;
          reserve = need;
          chunks = chunksFor(room - reserve);
        }
        // §17.11 — the page's body ends with the line whose note goes on, in a
        // cell as in the text: the row breaks under it where a note it refers
        // to does not fit whole beside it (Word for Mac, one column, modes 14
        // and 15: a four-line row with a note of 60 lines on its second line
        // breaks after that line). Across the page (mode 15) the columns run on.
        if (asm.notes && !asm.notesAcross() && !opensOwnPage) {
          const cut = cutUnderCarriedNote(chunks[0]!);
          if (cut !== undefined) {
            const recut = chunksFor(cut + 0.01);
            if (recut.length > 1) chunks = recut;
          }
        }

        // How far down the row the chunk in hand starts, for the drawings.
        let chunkOffsetPt = 0;
        for (let ci = 0; ci < chunks.length; ci++) {
          const chunk = chunks[ci]!;
          // The first piece takes the break the row asks for (opensOwnPage); an
          // overflow break starts a page when a piece will not fit this one.
          const forcedBreak = ci === 0 && opensOwnPage;
          // The notes its lines refer to come onto the page with it.
          const chunkNotes = asm.rowFootnotes(chunk);
          const overflows = (): boolean =>
            asm.cursorY - chunk.heightPt - (typesetByWord ? pageBottomRoom(chunk) : 0) <
            asm.lineLimit(asm.notesNeed(chunkNotes));
          const overflow =
            (overflows() ||
              (block.headingKept !== undefined &&
                ri === 0 &&
                ci === 0 &&
                headingHolds() &&
                headingMovesOn())) &&
            asm.mayLeaveColumn();
          // Whether the row opens the page it goes on, and the header row
          // repeated over it there, if one is.
          let opensPage = false;
          let underHeader: RowLayout | undefined;
          if (forcedBreak || overflow) {
            opensPage = true;
            // The row, or piece, it follows closes the page it leaves.
            if (typesetByWord && lastPiece) {
              emitPageBottomEdge(asm.current, lastPiece, tableX, asm.cursorY, asm.ctx.pageHeight);
            }
            sheetView?.show(asm);
            if (forcedBreak) asm.flushPage();
            else asm.advanceColumn();
            // On past a column a note carried on fills, as a line goes (see
            // mayLeaveColumn): Word, mode 14, two columns, sets the rest of a
            // row broken under a note of 70 lines atop the next page.
            while (asm.pageNotes.length > 0 && !asm.colHasContent() && overflows()) {
              asm.advanceColumn();
            }
            tableX = asm.colLeft() + block.xOffsetPt;
            // Re-emit the header rows on the fresh page (visual repetition →
            // artifacts, no structIds), but only when the breaking row is not
            // itself a header and the row still fits beneath the repeated band.
            headingLeftOut =
              !isLeadingHeader &&
              headerRows.length > 0 &&
              asm.cursorY - headerHeightPt - chunk.heightPt < asm.bottomLimit() - 1e-6;
            if (!isLeadingHeader && headerRows.length > 0 && !headingLeftOut) {
              underHeader = headerRows[headerRows.length - 1];
              for (const hr of headerRows) {
                emitRowChunk(
                  asm.current,
                  hr,
                  tableX,
                  asm.cursorY,
                  asm.ctx.pageHeight,
                  colCount,
                  undefined,
                );
                sheetView?.lay(hr.sheetTopPt, asm.cursorY, hr.heightPt);
                asm.cursorY -= hr.heightPt;
              }
            }
          }
          // §17.4.66 — over a page a Word table is carried onto, a row meets
          // the header repeated there, or nothing, and not the row it followed;
          // its rules end against what stands over it on this page (see
          // emitCellBorders).
          const piece =
            typesetByWord && opensPage
              ? withVerticalsOnPage(rowOnCarriedPage(chunk, underHeader), underHeader, colCount)
              : chunk;
          // A vertical merge's box for vertical alignment: measured only for a
          // row the page takes whole, and only against the room left on the
          // page, so a merge that a break cuts aligns inside the part that is
          // actually here.
          const mergedHeights =
            chunks.length === 1 && row.cells.some((c) => c.mergeRole === 'start')
              ? row.cells.map((c) =>
                  c.mergeRole === 'start'
                    ? mergedBoxHeightPt(block.rows, ri, c.colStart, asm.cursorY - asm.bottomLimit())
                    : undefined,
                )
              : undefined;
          emitRowChunk(
            asm.current,
            piece,
            tableX,
            asm.cursorY,
            asm.ctx.pageHeight,
            colCount,
            cellStructIds,
            mergedHeights,
            cellAnchorCtx(asm),
            lineStructIds,
          );
          sheetView?.lay(
            row.sheetTopPt !== undefined ? row.sheetTopPt + chunkOffsetPt : undefined,
            asm.cursorY,
            piece.heightPt,
          );
          chunkOffsetPt += piece.heightPt;
          asm.cursorY -= piece.heightPt;
          asm.placeNotes(chunkNotes);
          // A column may end under any row, or piece of one, the table sets:
          // Word gives the columns over a note it cuts the least height that
          // holds the reference's row, rows whole (mode 15, two columns of
          // four-line rows: 20 and 20 lines over the band, the reference on
          // the 38th).
          asm.markFlowCut();
          lastPiece = piece;
          // Only the table's last row paints its bottom edge — every other
          // horizontal rule is the next row's top (see emitCellBorders). That
          // convention has no notion of a page: when the next row starts a new
          // page, the edge it owed this one is drawn up there, and the table is
          // left hanging open at the bottom of the page it just left. Look
          // ahead and close it. tdf58243.xlsx shows the seam plainly — the
          // vertical rules run past the last row into white space. (A Word
          // table is closed where the break comes, by the piece before it.)
          if (!typesetByWord && ci === chunks.length - 1 && ri < block.rows.length - 1) {
            const next = block.rows[ri + 1]!;
            const nextHeight = Math.min(next.heightPt, asm.ctx.pageContentHeight);
            const nextForced =
              next.breakBefore && ri + 1 >= headerRows.length && asm.current.length > 0;
            const nextOverflow =
              asm.cursorY - nextHeight < asm.lineLimit(asm.notesNeed(asm.rowFootnotes(next))) &&
              asm.colHasContent();
            if (nextForced || nextOverflow) {
              emitRowBottomEdge(asm.current, piece, tableX, asm.cursorY, asm.ctx.pageHeight);
            }
          }
        }
      }
      sheetView?.show(asm, true);
      if (headingLeftOut && block.headingHoldsRoom) {
        asm.cursorY = Math.min(asm.cursorY, asm.bottomLimit());
      }
    }
  }

  asm.noteLead = undefined;
  // §17.11 — the notes the last column carried on go to the next column of
  // the page while it has one…
  while (
    asm.carriedNotes.length > 0 &&
    !asm.notesAcross() &&
    asm.ctx.columns &&
    asm.colIdx + 1 < asm.ctx.columns.length
  ) {
    asm.advanceColumn();
  }
  // Trailing content on the last in-progress page.
  asm.flushPage();
  // §17.11 — and the notes the last pages carried on, on pages of their own.
  while (asm.pageNotes.length > 0 || asm.carriedNotes.length > 0) asm.flushPage(true);
  // A body that produced no flushable content (e.g. text lives only in the
  // header/footer bands — a header/footer-only document) must still emit one
  // page so those bands render, instead of falling back to a blank page.
  if (asm.pages.length === 0) asm.flushPage(true);

  // Every page exists now, so the page fields all have values: render the
  // dynamic bands and splice them where the static band would have sat
  // (header before the body content, footer after). A band's fields stand in
  // the section the band is of: Word prints the header of a page a section ends
  // on in that section's numerals (our probe pg4, 22.12).
  for (const d of asm.dynBands) {
    const cmds = d.render(placeOnPage(asm.pages, d.pageIdx, d.section, sectionCtxs), d.page);
    const page = asm.pages[d.pageIdx]!;
    if (d.position === 'header') page.commands.unshift(...cmds);
    else page.commands.push(...cmds);
  }
  for (const page of asm.pages) coalesceVerticalFills(page.commands);
  return asm.pages;
}

/**
 * What the page fields of a section's text print on a page.
 *
 * @param pages    The document's pages.
 * @param page     Which of them the text is on.
 * @param section  The text's section, by index.
 * @param sections The document's sections.
 * @returns The place.
 */
function placeOnPage(
  pages: ReadonlyArray<LaidOutPage>,
  page: number,
  section: number,
  sections: ReadonlyArray<{ readonly properties: SectionProperties }>,
): PageFieldPlace {
  const on = (p: LaidOutPage): boolean =>
    p.sections !== undefined && p.sections[0] <= section && section <= p.sections[1];
  return {
    pageNumber: pages[page]!.pageNumber ?? page + 1,
    pageNumberFormat: sections[section]?.properties.pageNumberFormat,
    totalPages: pages.length,
    section: section + 1,
    sectionPages: Math.max(1, pages.filter(on).length),
  };
}

// Join a column of same-coloured cell fills into one rectangle.
//
// Runs ACROSS a row are already merged where they are emitted, for the reason
// given there: two rects composited separately share an edge that lands
// mid-pixel, and each side contributes partial coverage where one whole one
// belongs — a block of one colour shows a pale grid of seams exactly on its
// cell boundaries. Down the page each row still painted its own slice and
// leaned on FILL_SEAM_PT, which is a fifteenth of a point: a fifth of a device
// pixel at 300 DPI, not enough to make the boundary pixel opaque. 51710.xlsx
// paints its column A grey down 46 pages and showed a rung at every row.
//
// Rows are emitted in order, so a run is a stretch of consecutive fills with
// the same left edge, width and colour whose boxes meet.
function coalesceVerticalFills(commands: Array<PageItem>): void {
  const touching = (a: FillItem, b: FillItem): boolean =>
    Math.abs(a.x - b.x) < 0.01 &&
    Math.abs(a.width - b.width) < 0.01 &&
    a.fillColorHex === b.fillColorHex &&
    Math.min(a.y + a.height, b.y + b.height) >= Math.max(a.y, b.y) - 0.01;

  const open = new Map<string, FillItem>();
  const dead = new Set<PageItem>();
  for (const item of commands) {
    if (item.type !== 'fill') continue;
    const fill = item as FillItem;
    const k = `${fill.x.toFixed(2)}|${fill.width.toFixed(2)}|${fill.fillColorHex}`;
    const prev = open.get(k);
    if (prev && touching(prev, fill)) {
      const top = Math.max(prev.y + prev.height, fill.y + fill.height);
      const bottom = Math.min(prev.y, fill.y);
      (prev as { y: Pt }).y = pt(bottom);
      (prev as { height: Pt }).height = pt(top - bottom);
      dead.add(item);
      continue;
    }
    open.set(k, fill);
  }
  if (dead.size === 0) return;
  const kept = commands.filter((c) => !dead.has(c));
  commands.length = 0;
  commands.push(...kept);
}

interface FillItem {
  readonly type: 'fill';
  x: Pt;
  y: Pt;
  width: Pt;
  height: Pt;
  readonly fillColorHex: string;
}

// §14.8.5.2 /RowSpan — how many rows a vertical-merge origin spans. Walk down
// from the origin row at the same column, counting vMerge continuation cells
// (mergeRole middle/end) until the group ends. A standalone cell spans 1.
// How tall a vertical merge's box is FROM this row down — the height its own
// row and its continuation rows add up to, stopping at whatever still fits the
// page. A merge cut by a page break has only the part that is on the page, and
// aligning its text inside the whole box would put it past the paper.
function mergedBoxHeightPt(
  rows: ReadonlyArray<RowLayout>,
  startRowIdx: number,
  colStart: number,
  availablePt: number,
): number {
  let height = rows[startRowIdx]!.heightPt;
  for (let r = startRowIdx + 1; r < rows.length; r++) {
    const cont = rows[r]!.cells.find(
      (c) => c.colStart === colStart && (c.mergeRole === 'middle' || c.mergeRole === 'end'),
    );
    if (!cont) break;
    if (height + rows[r]!.heightPt > availablePt) break;
    height += rows[r]!.heightPt;
    if (cont.mergeRole === 'end') break;
  }
  return height;
}

function tableCellRowSpan(
  rows: ReadonlyArray<RowLayout>,
  startRowIdx: number,
  colStart: number,
): number {
  let span = 1;
  for (let r = startRowIdx + 1; r < rows.length; r++) {
    const cont = rows[r]!.cells.find(
      (c) => c.colStart === colStart && (c.mergeRole === 'middle' || c.mergeRole === 'end'),
    );
    if (!cont) break;
    span++;
    if (cont.mergeRole === 'end') break;
  }
  return span;
}

function emitRowChunk(
  out: Array<PageItem>,
  row: RowLayout,
  marginLeft: number,
  cursorY: number,
  pageHeight: number,
  colCount: number,
  cellStructIds?: ReadonlyArray<number | undefined>,
  mergedHeights?: ReadonlyArray<number | undefined>,
  // §20.4.2.4 — where a drawing ANCHORED in a cell goes, and the page boxes it
  // is placed against. Absent for the paths that have no page to place one on
  // (a spreadsheet's cells, a nested row already inside one).
  anchored?: CellAnchorCtx,
  // The element a line is tagged with where it is not its cell's: the lines of
  // a cell holding a heading (see cellParagraphNodes).
  lineStructIds?: ReadonlyMap<Line, number>,
): void {
  const rowTop = cursorY;
  const rowBottom = cursorY - row.heightPt;
  // Cell fills FIRST, and consecutive cells of one colour as a single
  // rectangle. Two abutting fills are composited separately, so a shared edge
  // landing mid-pixel takes each side's partial coverage instead of one whole
  // one, and a block of same-filled cells shows a pale grid of seams exactly
  // where its cell boundaries are. Excel and LibreOffice paint the run once and
  // have no seams to show; so does this now. (Row to row the same edge is still
  // shared, which is what FILL_SEAM_PT covers.)
  {
    let i = 0;
    while (i < row.cells.length) {
      const cell = row.cells[i]!;
      // A vertical merge's continuation rows paint too. They were skipped here
      // because they arrived with no shading of their own, which made a merged
      // block exactly one row tall however many rows it spanned; they now carry
      // the merge's fill, and each row painting its own slice (plus the seam
      // below) gives the block its full height with no join to show for it.
      if (!cell.shadingColorHex) {
        i++;
        continue;
      }
      // A text-overflow span is wider than the cell's own paint box.
      let width = cell.paintWidthPt ?? cell.widthPt;
      let j = i + 1;
      while (j < row.cells.length && cell.paintWidthPt === undefined) {
        const next = row.cells[j]!;
        if (next.mergeRole === 'middle' || next.mergeRole === 'end') break;
        if (next.shadingColorHex !== cell.shadingColorHex) break;
        width += next.paintWidthPt ?? next.widthPt;
        j++;
      }
      out.push({
        type: 'fill',
        x: pt(marginLeft + (row.columnXOffsets[i] ?? 0) + (cell.paintOffsetPt ?? 0)),
        y: pt(pageHeight - rowBottom - row.heightPt - FILL_SEAM_PT),
        width: pt(width),
        height: pt(row.heightPt + FILL_SEAM_PT),
        fillColorHex: cell.shadingColorHex,
      });
      i = j;
    }
  }
  for (let i = 0; i < row.cells.length; i++) {
    const cell = row.cells[i]!;
    const cellX = marginLeft + (row.columnXOffsets[i] ?? 0);
    const structId = cellStructIds?.[i];
    // Conditional-format data bar (E-SHEET SC1c): a fraction-width fill over the
    // shading, under the text. Pushed after the shading fill so it paints on top.
    if (cell.dataBar && cell.mergeRole !== 'middle' && cell.mergeRole !== 'end') {
      const start = Math.max(0, Math.min(1, cell.dataBar.startFraction ?? 0));
      // Excel keeps a bar 2px inside its cell on every side, and measures its
      // length across what is left: 2336 of 3750 is 97pt of the 155 inside a
      // 159pt merge in its own PDF.
      const inner = Math.max(0, cell.widthPt - 2 * DATA_BAR_INSET_PT);
      const barWidth = inner * Math.max(0, Math.min(1, cell.dataBar.fraction));
      if (barWidth > 0) {
        // §18.3.1.28 — Excel paints a data bar as a GRADIENT that fades away
        // from the axis the bar grows out of: solid at the axis end, white at
        // the tip. Drawn flat, databar.xlsx's five gauges read as blocks where
        // both references read as bars. A negative bar grows leftwards, so its
        // solid end is its right one — and a bar the 2009 extension makes
        // solid (`gradient="0"`) is one colour throughout.
        const barX = cellX + DATA_BAR_INSET_PT + inner * start;
        // A merged cell's bar fills the merge, down through every row of it:
        // simple-monthly-budget.xlsx's gauge spans E4:G5, and drawn one row
        // tall it filled the top half of its box.
        const boxHeightPt = Math.max(row.heightPt, mergedHeights?.[i] ?? row.heightPt);
        const barHeightPt = Math.max(0, boxHeightPt - 2 * DATA_BAR_INSET_PT);
        const barBottomYUp = rowBottom + row.heightPt - boxHeightPt + DATA_BAR_INSET_PT;
        out.push({
          type: 'shape',
          shape: {
            paths: [rectAtPath(0, 0, barWidth, barHeightPt)],
            // The solid approximation writers without gradients paint (and the
            // one PDF/A falls back to) is the bar's own colour.
            fillColorHex: cell.dataBar.colorHex,
            ...(cell.dataBar.solid
              ? {}
              : {
                  fillGradient: {
                    kind: 'linear' as const,
                    angle: cell.dataBar.negative ? 180 : 0,
                    stops: [
                      { offset: 0, colorHex: cell.dataBar.colorHex },
                      { offset: 1, colorHex: 'FFFFFF' },
                    ],
                  },
                }),
            transform: flipTransform([1, 0, 0, 1, barX, barBottomYUp], pageHeight),
          },
        });
      }
    }
    // Conditional-format icon (E-SHEET SC1c): a vector glyph in the left gutter,
    // vertically centred in the row. Painted in the shapes pass (over fills,
    // under text); its local y-up frame is flipped onto the page.
    if (cell.icon && cell.mergeRole !== 'middle' && cell.mergeRole !== 'end') {
      const iconSize = Math.min(CF_ICON_SIZE_PT, Math.max(0, row.heightPt - 1));
      if (iconSize > 0) {
        const iconX = cellX + (CF_ICON_GUTTER_PT - iconSize) / 2;
        const iconBottomYUp = rowBottom + (row.heightPt - iconSize) / 2;
        const iconTransform = flipTransform([1, 0, 0, 1, iconX, iconBottomYUp], pageHeight);
        for (const prim of buildCellIconShape(cell.icon, iconSize)) {
          out.push({
            type: 'shape',
            shape: {
              paths: prim.paths,
              ...(prim.fillColorHex ? { fillColorHex: prim.fillColorHex } : {}),
              ...(prim.stroke ? { stroke: prim.stroke } : {}),
              transform: iconTransform,
            },
          });
        }
      }
    }
    // Data-validation dropdown (E-SHEET SV1): a small button + ▾ at the cell's
    // right edge, painted in the shapes pass (over fills, under text). The cell
    // reserves a right gutter so it never covers the value.
    if (cell.dropdown && cell.mergeRole !== 'middle' && cell.mergeRole !== 'end') {
      const btn = Math.min(DROPDOWN_BUTTON_PT, Math.max(0, row.heightPt - 2));
      if (btn > 1) {
        const btnX = cellX + cell.widthPt - btn - 1.5;
        const btnBottomYUp = rowBottom + (row.heightPt - btn) / 2;
        const btnTransform = flipTransform([1, 0, 0, 1, btnX, btnBottomYUp], pageHeight);
        for (const prim of buildDropdownPrims(btn)) {
          out.push({
            type: 'shape',
            shape: {
              paths: prim.paths,
              ...(prim.fillColorHex ? { fillColorHex: prim.fillColorHex } : {}),
              ...(prim.stroke ? { stroke: prim.stroke } : {}),
              transform: btnTransform,
            },
          });
        }
      }
    }
    // A cell carrying a note (E-SHEET W7): a window flags it with a small
    // triangle in the top corner of the side the cell ends at — red for a
    // note, purple for a threaded comment.
    if (cell.noteFlag && cell.mergeRole !== 'middle' && cell.mergeRole !== 'end') {
      const left = cell.paintOffsetPt ?? 0;
      const right = left + (cell.paintWidthPt ?? cell.widthPt);
      const side = Math.min(NOTE_FLAG_PT, row.heightPt, right - left);
      const top = row.heightPt;
      const corner = cell.noteFlag.atLeft
        ? new PathBuilder()
            .moveTo(left, top)
            .lineTo(left + side, top)
            .lineTo(left, top - side)
        : new PathBuilder()
            .moveTo(right - side, top)
            .lineTo(right, top)
            .lineTo(right, top - side);
      out.push({
        type: 'shape',
        shape: {
          paths: [corner.close().build()],
          fillColorHex: cell.noteFlag.kind === 'thread' ? NOTE_THREAD_HEX : NOTE_FLAG_HEX,
          transform: flipTransform([1, 0, 0, 1, cellX, rowBottom], pageHeight),
        },
      });
    }
    // Sparkline (E-SHEET SC2): a mini chart filling the cell's content box,
    // painted in the shapes pass. Its local y-up frame is flipped onto the cell.
    if (
      cell.sparkline &&
      cell.sparkline.values.length > 0 &&
      cell.mergeRole !== 'middle' &&
      cell.mergeRole !== 'end'
    ) {
      const inset = 1.5;
      const sw = cell.widthPt - 2 * inset;
      const sh = row.heightPt - 2 * inset;
      if (sw > 0 && sh > 0) {
        const prims = buildSparkline(
          cell.sparkline.kind,
          cell.sparkline.values,
          sw,
          sh,
          cell.sparkline.colorHex,
        );
        const transform = flipTransform([1, 0, 0, 1, cellX + inset, rowBottom + inset], pageHeight);
        for (const prim of prims) {
          out.push({
            type: 'shape',
            shape: {
              paths: prim.paths,
              ...(prim.fillColorHex ? { fillColorHex: prim.fillColorHex } : {}),
              ...(prim.stroke ? { stroke: prim.stroke } : {}),
              transform,
            },
          });
        }
      }
    }
    emitCellBorders(
      out,
      cell,
      cellX,
      rowBottom,
      row.heightPt,
      pageHeight,
      row.rowIdx,
      row.rowCount,
      colCount,
      row.borderBands,
      row.verticalsAbove,
      i > 0 ? row.cells[i - 1] : undefined,
      row.cells[i + 1],
    );
    // Diagonal cell strokes (Excel diagonal borders): a line across the cell box,
    // drawn in the shapes pass like the icon / dropdown glyphs. diagonalDown runs
    // top-left → bottom-right, diagonalUp bottom-left → top-right.
    const diagDown = cell.borders.diagonalDown;
    const diagUp = cell.borders.diagonalUp;
    if ((diagDown || diagUp) && cell.mergeRole !== 'middle' && cell.mergeRole !== 'end') {
      const transform = flipTransform([1, 0, 0, 1, cellX, rowBottom], pageHeight);
      const w = cell.widthPt;
      const h = row.heightPt;
      const pushDiagonal = (b: Border, y0: number, y1: number): void => {
        out.push({
          type: 'shape',
          shape: {
            paths: [new PathBuilder().moveTo(0, y0).lineTo(w, y1).build()],
            stroke: { colorHex: b.colorHex ?? '000000', widthPt: b.width ?? 0.75 },
            transform,
          },
        });
      };
      if (diagDown) pushDiagonal(diagDown, h, 0);
      if (diagUp) pushDiagonal(diagUp, 0, h);
    }
    if (cell.mergeRole === 'middle' || cell.mergeRole === 'end') continue;
    // A box taller than its content: a spreadsheet cell sits at the BOTTOM of
    // it unless it says otherwise, which is what Excel and LibreOffice both do
    // and what a declared row height makes visible. A vertical merge's box is
    // taller than this one row — the caller measures it and passes it down, so
    // 50299.xlsx's `vertical="center"` label sits in the middle of a two-row
    // merge rather than at the top of its first row.
    const boxHeightPt = mergedHeights?.[i] ?? row.heightPt;
    const slack =
      cell.verticalAlign !== undefined
        ? boxHeightPt - cell.padTopPt - cell.contentHeightPt - cell.padBottomPt
        : 0;
    const vOffset =
      slack <= 0
        ? 0
        : cell.verticalAlign === 'bottom'
          ? slack
          : cell.verticalAlign === 'center'
            ? slack / 2
            : 0;
    let textY = rowTop - cell.padTopPt - vOffset;
    const nestedX = cellX + cell.padLeftPt;
    // Draw the nested tables that belong before line `n`, in document order.
    const drawNestedBefore = (n: number): void => {
      for (const nt of cell.nestedTables ?? []) {
        if (nt.afterLine !== n) continue;
        for (const nrow of nt.block.rows) {
          const nestedIds = structId !== undefined ? nrow.cells.map(() => structId) : undefined;
          emitRowChunk(
            out,
            nrow,
            nestedX,
            textY,
            pageHeight,
            nt.block.colCount,
            nestedIds,
            undefined,
            anchored,
          );
          textY -= nrow.heightPt;
        }
      }
      for (const cs of cell.shapes ?? []) {
        if (cs.afterLine !== n) continue;
        const offset = alignmentOffset(
          cs.block.resolvedAlignment,
          cs.block.widthPt,
          cell.widthPt - cell.padLeftPt - cell.padRightPt,
        );
        textY -= cs.block.heightPt;
        emitShapeItems(cs.block, nestedX + offset, textY, out, pageHeight, structId);
      }
      // §20.4.2.4 `layoutInCell` — a drawing anchored in the cell. Its COLUMN
      // is the cell's content box and its paragraph is the line it hangs off;
      // page- and margin-relative anchors reach past the table to the page, as
      // they do anywhere else.
      for (const cf of cell.floats ?? []) {
        if (cf.afterLine !== n || !anchored) continue;
        const inner = cell.widthPt - cell.padLeftPt - cell.padRightPt;
        const cellTop = rowTop - cell.padTopPt;
        const cellBottom = rowTop - (mergedHeights?.[i] ?? row.heightPt) + cell.padBottomPt;
        // §20.4.2.3 `@layoutInCell` — with it (the default) every box the
        // anchor can name IS this cell; without it the drawing reaches past
        // the table to the page's own boxes.
        const own = cf.block.float?.inCell !== false;
        emitCellFloat(cf, anchored, {
          ...anchored.frame,
          ...(own
            ? {
                pageLeft: nestedX,
                pageWidth: inner,
                pageTopYUp: cellTop,
                pageBottomYUp: cellBottom,
                marginLeft: nestedX,
                contentWidth: inner,
                marginTopYUp: cellTop,
                marginBottomYUp: cellBottom,
              }
            : {}),
          columnLeft: nestedX,
          columnWidth: inner,
          anchorY: textY,
        });
      }
    };
    // §21.1.3.17 — a stacked cell: each character upright in its slot, down
    // its column, the columns left to right from where the anchor puts them,
    // `top` at the left margin (CellProperties.stacked).
    if (cell.stack) {
      const columnsPt = cell.stack.reduce((sum, c) => sum + c.pitchPt, 0);
      const room = cell.widthPt - cell.padLeftPt - cell.padRightPt - columnsPt;
      let left =
        cellX +
        cell.padLeftPt +
        (cell.verticalAlign === 'bottom' ? room : cell.verticalAlign === 'center' ? room / 2 : 0);
      for (const column of cell.stack) {
        for (const slot of column.slots) {
          const line = cell.lines[slot.line]!;
          const lineId = lineStructIds?.get(line) ?? structId;
          out.push({
            type: 'line',
            line,
            originX: pt(left + (column.pitchPt - line.contentWidthPt) / 2),
            baselineY: pt(pageHeight - rowTop + cell.padTopPt + slot.topPt + slot.baselinePt),
            ...(lineId !== undefined ? { structId: lineId } : {}),
          });
        }
        left += column.pitchPt;
      }
      drawNestedBefore(cell.lines.length);
      continue;
    }
    // §17.4.71 — a turned cell: each line runs along the cell's HEIGHT and the
    // stack of them crosses its width, so a quarter turn puts a line's local +x
    // on the page's +y (`vert270`, reading up) or −y (`vert`, reading down).
    // The same arithmetic a turned SHAPE's text uses, over the cell's box.
    if (cell.textDirection !== undefined) {
      const up = cell.textDirection === 'vert270';
      const along = Math.max(1, boxHeightPt - cell.padTopPt - cell.padBottomPt);
      const cellBottomYUp = rowTop - boxHeightPt;
      // PowerPoint's anchor places the stack across the cell from the side
      // the lines' tops face, and a stack wider than the cell keeps that place
      // and runs out past the far side (probes i8p, i8r): the room left over
      // may be negative.
      const stackSlack = cell.stackAligned
        ? cell.widthPt -
          cell.padLeftPt -
          cell.padRightPt -
          cell.lines.reduce((sum, l) => sum + computeLineHeight(l, l.resolved), 0)
        : 0;
      let across =
        (cell.stackAligned && !up ? cell.padRightPt : cell.padLeftPt) +
        (cell.verticalAlign === 'bottom'
          ? stackSlack
          : cell.verticalAlign === 'center'
            ? stackSlack / 2
            : 0);
      for (const line of cell.lines) {
        const lineId = lineStructIds?.get(line) ?? structId;
        const h = computeLineHeight(line, line.resolved);
        const lineOffset = turnedLineStart(line, along);
        // The line's top faces the side the stack begins on (see the turned
        // text box): the left for `btLr`, the right for `tbRl` (al tB).
        const off = lineBaselineOffset(line, line.resolved);
        const baselineAcross = across + h - off;
        out.push({
          type: 'line',
          line,
          originX: pt(up ? cellX + baselineAcross : cellX + cell.widthPt - baselineAcross),
          baselineY: pt(
            pageHeight -
              (up
                ? cellBottomYUp + cell.padBottomPt + lineOffset
                : rowTop - cell.padTopPt - lineOffset),
          ),
          rotationDeg: up ? 90 : -90,
          ...(lineId !== undefined ? { structId: lineId } : {}),
        });
        across += h;
      }
      drawNestedBefore(cell.lines.length);
      continue;
    }
    // Where the paragraph the current line belongs to began (y-up): for a
    // bordered one, where the part of its box in this piece of the row does.
    let paragraphTop: number | undefined;
    // §17.3.1.24 — whether that part holds the paragraph's first line, and
    // where the box above ended when it goes on into this one (see BorderBox).
    let partFirst = false;
    let boxEnd: number | undefined;
    for (const [lineIdx, line] of cell.lines.entries()) {
      const lineId = lineStructIds?.get(line) ?? structId;
      drawNestedBefore(lineIdx);
      textY -= cell.lineGaps?.get(lineIdx) ?? 0;
      if (line.firstLine || paragraphTop === undefined) {
        const box = cell.lineBoxes?.get(lineIdx);
        partFirst = line.firstLine;
        paragraphTop =
          box && line.firstLine
            ? box.joinsAbove && boxEnd !== undefined
              ? boxEnd
              : textY + box.topPt
            : textY;
        boxEnd = undefined;
      }
      if (line.outline) anchored?.outline?.(line.outline, cellX, textY, lineId);
      const h = computeLineHeight(line, line.resolved);
      textY -= h;
      // §17.3.1.31 — a paragraph shaded inside a cell is shaded there too, over
      // the cell's own fill (pushed first, above). We drew the cell's alone:
      // issue #137's probe shades a paragraph white in a dark-blue cell, and
      // Word paints the white band — and its text black on it.
      if (line.isLastInParagraph || lineIdx === cell.lines.length - 1) {
        // §17.3.1.24 — a bordered one's box as the body's, its rules out past
        // the cell and its band cut at the cell's edges (fn-bdr2 kA–kG).
        const box = cell.lineBoxes?.get(lineIdx);
        if (box) {
          const part = boxPartItems(
            line.resolved,
            box,
            {
              left: cellX + cell.padLeftPt,
              right: cellX + cell.widthPt - cell.padRightPt,
              topY: paragraphTop,
              textFootY: textY,
              first: partFirst,
              last: line.isLastInParagraph === true,
            },
            pageHeight,
            [cellX, cellX + cell.widthPt],
          );
          out.push(...cutRulesToCell(part.items, cellX, cellX + cell.widthPt));
          if (box.joinsBelow && line.isLastInParagraph === true) boxEnd = part.endY;
        } else {
          const band = paragraphShadingItem(
            line.resolved,
            cellX + cell.padLeftPt + line.resolved.indentLeft,
            cellX + cell.widthPt - cell.padRightPt - line.resolved.indentRight,
            paragraphTop,
            textY,
            pageHeight,
            [cellX, cellX + cell.widthPt],
          );
          if (band) out.push(band);
        }
        paragraphTop = undefined;
      }
      // A clipped cell's line may be wider than its box, and it is set the way
      // its alignment says all the same — centred over the box, or ending at
      // its right — for the box to cut it on the side Excel cuts it. The slack
      // is the room between the paragraph's indents, as in the body: taken
      // across the whole cell, a right-aligned line in a paragraph indented
      // 4.25 pt each side ran 8.5 pt past its right indent and a centred one
      // 4.25 pt (the fit probe fA: Word ends "31 192,22" at 120.99 where we
      // ended it at 129.50), and an Excel cell's right indent (§18.8.1
      // `indent`, which the print model makes the paragraph's) was ignored.
      const offset = (cell.clipped === true ? overrunOffset : alignmentOffset)(
        lineAlignment(line),
        line.contentWidthPt,
        paragraphMaxWidth(
          line.resolved,
          cell.widthPt - cell.padLeftPt - cell.padRightPt,
          line.firstLine,
        ),
      );
      // A paragraph's own left indent counts inside a cell too. The body path
      // has always added it; this one did not, so §18.8.1's `indent` reached the
      // model and stopped there — 45544.xlsx indents five rows under "Not
      // Seeking Employment" and we drew them flush with it.
      const indentLeft = lineLeftPt(line.resolved, line.firstLine);
      out.push({
        type: 'line',
        line,
        originX: pt(cellX + cell.padLeftPt + indentLeft + offset),
        baselineY: pt(pageHeight - (textY + lineBaselineOffset(line, line.resolved))),
        // The cell's own box. For a vertical merge that is the MERGED height,
        // not this row's: the text is centred over the whole box (see
        // mergedHeights), so a one-row clip would fall entirely above it.
        ...(cell.clipped
          ? {
              clip: {
                x: pt(cellX),
                y: pt(pageHeight - rowTop),
                width: pt(cell.widthPt),
                height: pt(boxHeightPt),
              },
            }
          : {}),
        ...(lineId !== undefined ? { structId: lineId } : {}),
      });
    }
    // Whatever is left goes after the last line, inset to the cell's content
    // box. Each nested row reuses emitRowChunk; when tagged, its content is
    // marked under the parent cell's structId.
    drawNestedBefore(cell.lines.length);
  }
}

// Slice an oversized row into vertical chunks, each ≤ capacity. Each chunk is
// shaped like a normal RowLayout so the emit code doesn't have to special-case
// it. Convention:
//   - first chunk keeps padTop and the top border, and the top's band
//   - last chunk keeps padBottom and the bottom border, and the bottom's band
//   - middle chunks have no top/bottom padding or borders (a Word table gives
//     them the edges of the pages they are on: rowOnCarriedPage,
//     emitPageBottomEdge)
// Left/right borders and shading are kept on every chunk.
function splitRowIntoChunks(
  row: RowLayout,
  capacity: number,
  restCapacity = capacity,
): Array<RowLayout> {
  // A cell containing a nested table is not split across pages — the nested
  // layout would be duplicated into every chunk. Keep such a row whole.
  if (row.cells.some((c) => c.nestedTables && c.nestedTables.length > 0)) return [row];
  type QueuedLine = { line: Line; gapPt: number; para: number; box?: BorderBox };
  type Queue = { remaining: Array<QueuedLine>; template: CellLayout };
  const queues: Array<Queue> = row.cells.map((c) => ({
    remaining: c.lines.map((line, i) => {
      const box = c.lineBoxes?.get(i);
      return {
        line,
        gapPt: c.lineGaps?.get(i) ?? 0,
        para: c.widowParas?.[i] ?? -1,
        ...(box ? { box } : {}),
      };
    }),
    template: c,
  }));

  const anyHasLines = () =>
    queues.some((q) =>
      q.template.mergeRole === 'middle' || q.template.mergeRole === 'end'
        ? false
        : q.remaining.length > 0,
    );

  const out: Array<RowLayout> = [];
  let isFirst = true;
  // Cap iterations as a safety net — a malformed input shouldn't hang the renderer.
  let safety = 1000;
  while (anyHasLines() && safety-- > 0) {
    const chunkCells: Array<CellLayout> = [];
    let chunkHeight = 0;
    // A cell the break cuts that keeps none of its lines here (see below).
    let cutBare = false;

    for (let i = 0; i < queues.length; i++) {
      const q = queues[i]!;
      const tpl = q.template;
      if (tpl.mergeRole === 'middle' || tpl.mergeRole === 'end') {
        chunkCells.push(tpl);
        continue;
      }
      const padTop = isFirst ? tpl.padTopPt : 0;
      const capacityForLines = Math.max(0, (isFirst ? capacity : restCapacity) - padTop);
      const taken: Array<{ line: Line; gapPt: number; box?: BorderBox }> = [];
      // What each taken line came off the queue as, and the height it took.
      const took: Array<{ item: QueuedLine; heightPt: number }> = [];
      let takenHeight = 0;
      while (q.remaining.length > 0) {
        const next = q.remaining[0]!;
        // §17.3.1.33 — the gap the line's paragraph keeps from the one above is
        // height the page has to give it too. Counted nowhere, a chunk measured
        // 518pt where its own lines needed 713 and ran off the bottom of the
        // page (table-row-data-displayed-twice.docx).
        // …except at the top of a page the row is carried onto, where the gap
        // goes, as it does above a paragraph a page break carries over: Word
        // sets the third line of a three-paragraph row broken after its
        // second at the top margin, 57.75pt down, where every row starts.
        // §17.3.1.24 — but not the room a box's top rule takes over the line,
        // which goes with it as in the body (see BorderBox).
        const gapPt =
          !isFirst && taken.length === 0
            ? next.line.firstLine
              ? (next.box?.topPt ?? 0)
              : 0
            : next.gapPt;
        const lh = computeLineHeight(next.line, next.line.resolved) + gapPt;
        // Always take at least one line per chunk to guarantee forward progress
        // even when a single line is taller than capacity.
        if (taken.length > 0 && takenHeight + lh > capacityForLines) break;
        taken.push({ line: next.line, gapPt, ...(next.box ? { box: next.box } : {}) });
        took.push({ item: next, heightPt: lh });
        takenHeight += lh;
        q.remaining.shift();
      }
      // §17.3.1.44 — a paragraph under widow control that the break cuts
      // leaves neither its first line alone at the foot nor its last at the
      // top: a line goes back to the next piece where two stay, the whole
      // paragraph where they do not (Word for Mac, mode 15: four-line rows
      // with room for three break two and two, with room for one move whole;
      // see layoutTableCell for the modes before). Not where the piece would
      // be left empty past the first, so the row still moves on.
      const cutPara = q.remaining[0]?.para ?? -1;
      if (cutPara >= 0 && took.length > 0 && took[took.length - 1]!.item.para === cutPara) {
        let before = 0;
        while (before < took.length && took[took.length - 1 - before]!.item.para === cutPara)
          before++;
        let after = 0;
        while (after < q.remaining.length && q.remaining[after]!.para === cutPara) after++;
        const back = before < 2 ? before : after < 2 ? (before >= 3 ? 1 : before) : 0;
        if (back > 0 && (isFirst || back < took.length)) {
          for (let k = 0; k < back; k++) {
            const t = took.pop()!;
            taken.pop();
            takenHeight -= t.heightPt;
            q.remaining.unshift(t.item);
          }
          if (taken.length === 0) cutBare = true;
        }
      }
      // §17.3.1.33 — the space after the cell's last paragraph goes where that
      // paragraph ends. Measured from its lines alone, the piece came out short
      // by it and the row below started that much higher: Word keeps it, 22.95pt
      // from the third line of a broken row to the next row's first, which is
      // the line, its 8pt after and the 0.5pt rule. What the page has no room
      // for it loses, as it does under a paragraph at the foot of a page.
      if (taken.length > 0 && q.remaining.length === 0 && tpl.afterPt) {
        takenHeight += Math.min(tpl.afterPt, Math.max(0, capacityForLines - takenHeight));
      }
      // §17.3.1.24 — and the room under a box that ends in the piece, which the
      // next line's gap held and the next piece does not open with.
      const lastTaken = taken[taken.length - 1];
      if (q.remaining.length > 0 && lastTaken?.box && lastTaken.line.isLastInParagraph === true) {
        takenHeight += Math.min(
          lastTaken.box.bottomPt,
          Math.max(0, capacityForLines - takenHeight),
        );
      }
      const cellHeight = padTop + takenHeight;
      const gaps = new Map<number, number>();
      const boxes = new Map<number, BorderBox>();
      taken.forEach((t, li) => {
        if (t.gapPt > 0) gaps.set(li, t.gapPt);
        if (t.box) boxes.set(li, t.box);
      });
      // The gaps are keyed BY LINE INDEX, so a chunk that keeps some of the
      // lines needs its own map; a drawing beside them belongs to the chunk
      // that holds the line it stands after, which is the first.
      const {
        lineGaps: _g,
        lineBoxes: _b,
        widowParas: _w,
        shapes: _s,
        floats: _f,
        ...restOfCell
      } = tpl;
      const chunkCell: CellLayout = {
        ...restOfCell,
        ...(boxes.size > 0 ? { lineBoxes: boxes } : {}),
        ...(isFirst && tpl.shapes ? { shapes: tpl.shapes } : {}),
        ...(isFirst && tpl.floats ? { floats: tpl.floats } : {}),
        ...(gaps.size > 0 ? { lineGaps: gaps } : {}),
        padTopPt: padTop,
        padBottomPt: 0,
        lines: taken.map((t) => t.line),
        contentHeightPt: takenHeight,
        totalHeightPt: cellHeight,
      };
      chunkCells.push(chunkCell);
      if (cellHeight > chunkHeight) chunkHeight = cellHeight;
    }

    const isLast = !anyHasLines();
    if (isLast) {
      // Apply padBottom to all real cells; recompute chunkHeight.
      for (let i = 0; i < chunkCells.length; i++) {
        const tpl = queues[i]!.template;
        if (tpl.mergeRole === 'middle' || tpl.mergeRole === 'end') continue;
        const cell = chunkCells[i]!;
        const total = cell.padTopPt + cell.contentHeightPt + tpl.padBottomPt;
        chunkCells[i] = {
          ...cell,
          padBottomPt: tpl.padBottomPt,
          totalHeightPt: total,
        };
        if (total > chunkHeight) chunkHeight = total;
      }
      // §17.4.81 — the part of a row that a page break carries over is still a
      // row of at least its minimum height. A 34pt-minimum row of three lines,
      // broken after two, ends 34.8pt below the top margin in Word where its
      // third line alone (22.95pt) would end. (LibreOffice gives that part its
      // lines' 23pt; Word is followed.)
      if (!isFirst && row.minHeightPt !== undefined) {
        chunkHeight = Math.max(chunkHeight, Math.min(row.minHeightPt, restCapacity));
      }
    }

    // A cell that widow control leaves without a line on the page takes the
    // row with it: the row moves whole, as one that cannot split does. Each
    // other cell breaks where it may on its own (Word for Mac, mode 15: beside
    // a cell whose two-line paragraph has room for one, a one-line cell goes
    // on too; beside one with room for two of four, a three-line cell stays).
    if (isFirst && cutBare) return [row];

    // Borders: keep top only on first chunk, bottom only on last; left/right always.
    for (let i = 0; i < chunkCells.length; i++) {
      const cell = chunkCells[i]!;
      const src = cell.borders;
      const borders: CellBorders = {
        ...(isFirst && src.top ? { top: src.top } : {}),
        ...(isLast && src.bottom ? { bottom: src.bottom } : {}),
        ...(src.left ? { left: src.left } : {}),
        ...(src.right ? { right: src.right } : {}),
      };
      chunkCells[i] = { ...(isFirst ? cell : withoutTopSegments(cell)), borders };
    }

    // §17.4.38 — the room a Word row gives its top and bottom rules goes
    // with the padding it is in: the first piece's top, the last piece's
    // bottom (withBorderBands), and their rules stand in it there. Word, a
    // row of sixty lines broken across a page under a 1.5pt rule: the rule
    // from 123.12pt to 124.56, the band's middle, not astride its top.
    const topPt = isFirst ? (row.borderBands?.topPt ?? 0) : 0;
    const bottomPt = isLast ? (row.borderBands?.bottomPt ?? 0) : 0;
    out.push({
      heightPt: chunkHeight,
      cells: chunkCells,
      columnXOffsets: row.columnXOffsets,
      rowIdx: row.rowIdx,
      rowCount: row.rowCount,
      ...(row.isHeader ? { isHeader: true } : {}),
      ...(topPt > 0 || bottomPt > 0 ? { borderBands: { topPt, bottomPt } } : {}),
      // …and the first piece meets what stands above the row, as it does.
      ...(isFirst && row.verticalsAbove ? { verticalsAbove: row.verticalsAbove } : {}),
    });
    isFirst = false;
  }

  // One piece is no break at all: every cell's lines went into it, so the row
  // moves to the next page whole — at its own height. Handed on as that one
  // piece instead, it was as tall as its lines and nothing else: the first row
  // of every page a long table ran onto (and each one squeezed in at the foot
  // of a page) lost its height rule, its cells' bottom margins and its last
  // paragraph's space after — 15.24pt for a 34pt exact row (issue #139).
  return out.length > 1 ? out : [row];
}

/**
 * §17.6.22 — how a Word document bears a continuous section begun on a page
 * that other things end, by the version of Word it is laid out for
 * ([MS-DOCX] `compatibilityMode`; our probes csa to csd, 22.12).
 */
interface SectionRules {
  /**
   * The section begins on the next page where this one holds a footnote or a
   * part of one: Word up to 2010 (mode 14 and none), whatever the sections'
   * columns, margins and numbering. Under `w:footnoteLayoutLikeWW8` only a
   * section of several columns ends so, with a note of its own (`'columns'`). Word 2013 on (mode 15)
   * and LibreOffice go on beneath the text, over the notes.
   */
  readonly notesEndPage?: 'always' | 'columns';
  /**
   * A page break that ends the last paragraph of the section before is none:
   * Word for Mac of a document of Word up to 2010 (mode 14, and none stated).
   * In mode 15, and in LibreOffice, the section begins on the page after it;
   * and so Word 2007 itself had it, by the `w:lastRenderedPageBreak`s it left
   * in 090716_Studentische_Arbeit_VWS.docx, so that only 'word' drops it.
   */
  readonly dropsLastBreak?: true;
  /** Before a section on a new page it is none in any Word, nor in LibreOffice. */
  readonly breaksOnce?: true;
  /**
   * Whether Word sets the document, of any version. Its section's first
   * paragraph keeps its space before at the top of a page it goes on to, and
   * shares the space after the last one whichever column that ends; and a band
   * has a separator only beside a column with text in it. LibreOffice drops
   * the space, shares nothing over another column, and rules every gutter.
   */
  readonly byWord?: true;
  /**
   * Even columns are as tall as they would be with no space before the first
   * paragraph, and that space: Word up to 2010. Later ones count it as the
   * first column's text (five lines with 24 before them in two columns stand
   * three and two, or two and three).
   */
  readonly evensUnderBefore?: true;
  /**
   * What a section of the type `nextColumn` with the columns of the one before
   * it comes to (see {@link sectionsLaidOut}); unset, a page break.
   */
  readonly nextColumn?: 'column' | 'pageOfOneColumn';
  /** That space stands above every column, not over the first alone: LibreOffice. */
  readonly overColumns?: true;
  /** …and shares the space after the text above over a paragraph of the break alone: ibid. */
  readonly sharesOverBreak?: true;
  /**
   * A page is of a style, which a section begun on a new page brings, and a
   * continuous one at the first page break in it, without a title page: its
   * header, footer, margins, borders and numbers are that section's on every
   * page the text runs over to, whatever sections follow on them. LibreOffice
   * (our probes shr14 and shb14, 22.12); Word gives each page to the section it
   * begins in.
   */
  readonly pagesByStyle?: true;
  /** How heavy the rule between columns is, where not as Word draws it. */
  readonly separatorPt?: number;
}

/**
 * The {@link SectionRules} a document is laid out by.
 *
 * @param options The layout's options.
 * @returns The rules that hold: none where the document is not a Word one.
 */
function sectionRules(options: StyledRenderOptions): SectionRules {
  if (options.typesetBy !== 'word') return {};
  const upTo2010 = (options.compatibilityMode ?? 0) < 15;
  if (options.layoutProfile === 'libreoffice')
    return {
      ...(upTo2010 ? { nextColumn: 'pageOfOneColumn' } : {}),
      breaksOnce: true,
      overColumns: true,
      sharesOverBreak: true,
      pagesByStyle: true,
      separatorPt: COLUMN_SEPARATOR_PT.libreOffice,
    };
  if (!upTo2010) return { byWord: true, breaksOnce: true };
  return {
    nextColumn: 'column',
    byWord: true,
    breaksOnce: true,
    notesEndPage: options.footnoteLayoutLikeWW8 === true ? 'columns' : 'always',
    ...(options.layoutProfile === 'word' ? { dropsLastBreak: true } : {}),
    evensUnderBefore: true,
  };
}

/**
 * A row broken where a page's room for it ends, or undefined where it cannot
 * be: {@link splitRowIntoChunks} takes a line whatever the room, and one taller
 * than its room is no piece of that page. Taken for one, the first line of a
 * row begun with less than a line of room had the next page to itself.
 *
 * @param row    The row laid out.
 * @param roomPt The room for the first piece.
 * @param restPt The room for each piece after it.
 * @returns The pieces, two or more, or undefined.
 */
function brokenAt(row: RowLayout, roomPt: number, restPt: number): Array<RowLayout> | undefined {
  const pieces = splitRowIntoChunks(row, roomPt, restPt);
  return pieces.length > 1 && pieces[0]!.heightPt <= roomPt + 1e-6 ? pieces : undefined;
}

/**
 * Whether a row that does not fit in the room left on the page has to move to
 * the next one whole rather than break across the two (§17.4.6, §17.4.81).
 *
 * Measured in Word for Mac on rows of a long table, every one of them allowed
 * to break across pages (no `w:cantSplit`):
 * - an `exact` row never breaks: a 34pt row with 14.5pt of room moves to the
 *   next page and keeps its 34pt there, and so does one whose text is taller
 *   than the row;
 * - an `atLeast` row breaks only where the room left holds its minimum: a
 *   100pt-minimum row of six lines moves whole with 52pt left, two lines'
 *   worth, while a 34pt-minimum row of three breaks with 48.6pt left.
 *
 * @param row  The row laid out.
 * @param room The room left on the page, in points.
 * @returns True when the row may not be broken here.
 */
function rowMovesWhole(row: RowLayout, room: number): boolean {
  if (row.cantSplit || row.exactHeight) return true;
  return row.minHeightPt !== undefined && room < row.minHeightPt;
}

/**
 * A pinned row cut down to a height, for one taller than the page it has to
 * stand on: it keeps its first page and loses the rest, as Word prints it.
 *
 * The cut is the page's edge, not the row's: every line that starts above it
 * stays, and the cell's box clips the one it runs through. Its lines are
 * placed with the gaps between their paragraphs, so those count here: by its
 * lines alone, a cell of forty paragraphs of a 14.5pt line and 8pt after
 * comes to 580pt of the 900 it takes, and would pass for fitting a 728.5pt
 * page it runs off the foot of.
 *
 * @param row      The row laid out.
 * @param heightPt The height to cut it to.
 * @returns The row, that tall, with its cells cut to it.
 */
function clipRowToHeight(row: RowLayout, heightPt: number): RowLayout {
  const cut = (cell: CellLayout): CellLayout => {
    const room = heightPt - cell.padTopPt;
    let used = 0;
    let kept = 0;
    for (const line of cell.lines) {
      used += cell.lineGaps?.get(kept) ?? 0;
      if (kept > 0 && used >= room) break;
      used += computeLineHeight(line, line.resolved);
      kept++;
    }
    // (Its own contentHeightPt cannot decide this: a pinned cell's is its
    // kept lines' heights, without the gaps — see clipCellToHeight.)
    if (kept === cell.lines.length && used <= room) return cell;
    return {
      ...cell,
      lines: cell.lines.slice(0, kept),
      contentHeightPt: room,
      totalHeightPt: heightPt,
      clipped: true,
    };
  };
  return { ...row, heightPt, cells: row.cells.map(cut) };
}

// How far a row's fill runs past its own box, to close the seam against the row
// below. A fifteenth of a point: invisible where the colours differ, and the
// difference between a flat field and a chequerboard where they do not.
const FILL_SEAM_PT = 0.07;

// Each shared edge between adjacent cells is the same physical line, so we
// render it exactly once. Convention: every cell paints its top + left; the
// last row paints its bottom and the last spanned column paints its right.
// A row that gives its horizontal borders room (RowLayout.borderBands) has
// them hang from the top of it rather than astride its edge, and, being a
// Word table's, each rule ending where Word ends it. Measured on our own probe
// (Word for Mac's PDF fills, each side its own colour): a horizontal rule runs
// from the outer edge of the vertical at the table's side to that of the one
// at the other, square, whether it is the heavier or not, and stops at the
// table's edge where no vertical stands. Each cell's part of it reaches over
// the verticals at its ends, so a corner closes inside the table too, where a
// box around one cell otherwise lost its corners. A vertical runs from the
// foot of the rule above it to the head of the rule below, and only inside
// the table through the rule it crosses: an inside vertical where it is the
// heavier of the two, the table's side wherever their weights differ (a
// 0.5 pt side runs through a 3 pt insideH, which a 0.5 pt insideV does not;
// at equal weights the darker closes the corner). Where a vertical stands
// both above and below a row's top, the corner is one rule down the room's
// depth (topJunction); where one stands only below it, as at the table's top,
// the lighter of the two tops closes the corner and the heavier stops beside
// the vertical, and so do the table's bottoms over the verticals above them.
// The top and foot of a page the table breaks over are its edges too (a 6 pt
// insideV starts under the 0.5 pt rule over the second page, as under the
// table's top); see emitRowBottomEdge for the foot.
// Stroked with ends projecting half a width, a 6 pt top overhung a table by
// 3 pt each side and every vertical ran down through a 6 pt bottom.
function emitCellBorders(
  out: Array<PageItem>,
  cell: CellLayout,
  cellX: number,
  cellY: number,
  rowHeight: number,
  pageHeight: number,
  rowIdx: number,
  rowCount: number,
  colCount: number,
  bands?: RowLayout['borderBands'],
  // The verticals of the row above at each grid edge (RowLayout.verticalsAbove),
  // and the cells before and after this one in its row.
  verticalsAbove?: ReadonlyArray<Border | undefined>,
  before?: CellLayout,
  after?: CellLayout,
): void {
  const lastCol = cell.colStart + cell.colSpan - 1 === colCount - 1;
  const lastRow = rowIdx === rowCount - 1;
  // How far a Word table's horizontal rule reaches past the cell, square, to
  // the far edge of the heaviest vertical at each end (a top rule's corner
  // has one above it as well); how far a vertical stands off the row's top and
  // bottom, at the foot of the rules above it and the head of the rule below.
  // The rules along an edge hang from the top of the room the row gives them:
  // a 0.5pt rule beside a 3pt one starts where it does, not a point and a
  // quarter lower in the middle of that room (our probe: 0.5, 3 and 1pt tops
  // of one row, and of the table's last row's bottoms, all start at one y).
  const bottom = lastRow ? borderWeight(cell.borders.bottom) : 0;
  const end = Math.min(colCount, cell.colStart + cell.colSpan);
  const above = (edge: number): Border | undefined => verticalsAbove?.[edge];
  const reachAt = (own: Border | undefined, edge: number, side: 'top' | 'bottom'): number =>
    bands ? Math.max(borderWeight(own), side === 'top' ? borderWeight(above(edge)) : 0) / 2 : 0;
  // A rule of one line between two rows is a side of the boxes over and under
  // it: past a vertical of more than one line at its end it reaches over the
  // line nearest its cells only, not over the vertical's gap, unless it is
  // the heavier; past a single one it reaches over it whole (our probes td: a
  // 0.5 pt insideH between double insideVs, and beside a double or a compound
  // table side, stops at its inner line). The table's top and foot ring it
  // and reach over them whole.
  const boxReach = (
    rule: Border,
    own: Border | undefined,
    edge: number,
    at: 'start' | 'end',
  ): number => {
    const reaches = [own, above(edge)]
      .filter((v): v is Border => borderWeight(v) > 0)
      .map((v) => {
        const d = borderWeight(v);
        const ls = ruleLines(v, 'left');
        if (ls.length === 1 || borderWeight(rule) > d) return d / 2;
        return at === 'start'
          ? d / 2 - ls[ls.length - 1]!.from
          : ls[0]!.from + ls[0]!.width - d / 2;
      });
    return reaches.length > 0 ? Math.max(...reaches) : 0;
  };
  // The cells beside this one, where they meet it.
  const left = before && before.colStart + before.colSpan === cell.colStart ? before : undefined;
  const right = after && after.colStart === end ? after : undefined;
  // The corners of the row's top at the cell's left edge and, the table's
  // last column, at its right (see topJunction).
  const atStart = bands
    ? topJunction(
        left ? topBorderAt(left, 'end') : undefined,
        topBorderAt(cell, 'start'),
        above(cell.colStart),
        cell.borders.left,
        verticalsAbove !== undefined,
        cell.colStart === 0,
        bands.topPt,
      )
    : undefined;
  const atEnd =
    bands && lastCol
      ? topJunction(
          topBorderAt(cell, 'end'),
          undefined,
          above(end),
          cell.borders.right,
          verticalsAbove !== undefined,
          true,
          bands.topPt,
        )
      : undefined;
  // Along the table's bottom the lighter of two rules closes the corner over
  // the vertical between them, and the heavier stops beside it, the rest of
  // the corner left empty (Word: a 0.5pt bottom beside a 3pt one closes it,
  // and the 3pt starts at the vertical's far edge; a 1pt one to the right of
  // a 3pt one, and the 3pt ends at the vertical's near edge).
  const lighter = (other: CellLayout | undefined): boolean =>
    bands !== undefined &&
    lastRow &&
    other !== undefined &&
    borderWeight(other.borders.bottom) > 0 &&
    borderWeight(other.borders.bottom) < bottom;
  const bottomStops = lighter(left);
  const bottomStopsRight = lighter(right);
  const foot = !bands || bottom === 0 ? 0 : bands.bottomPt;
  // What a rule in a compound or 3-D pattern meets at its ends, to be drawn
  // in boxes (nestedRuleItems): a horizontal the verticals at the cell's
  // edges, above it and below; a vertical the rules over and under the row,
  // of its own cell and of the one before it.
  const rowTop = pageHeight - cellY - rowHeight;
  const rowFoot = rowTop + rowHeight - (bands && lastRow ? bands.bottomPt : 0);
  const cross = (b: Border | undefined, at: number, centred: boolean): CrossBand | undefined =>
    b && b.style !== 'none'
      ? {
          at: centred ? at - (b.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT) / 2 : at,
          border: b,
        }
      : undefined;
  const rightX = cellX + cell.widthPt;
  const nestOf = (side: 'top' | 'right' | 'bottom' | 'left'): RuleNest => {
    if (side === 'top' || side === 'bottom') {
      const top = side === 'top';
      return {
        startBefore: top ? cross(above(cell.colStart), cellX, true) : undefined,
        startAfter: cross(cell.borders.left, cellX, true),
        endBefore: top ? cross(above(end), rightX, true) : undefined,
        endAfter: cross(right?.borders.left ?? cell.borders.right, rightX, true),
        startEdge: cell.colStart === 0,
        endEdge: lastCol,
        outsideBefore: top && verticalsAbove === undefined,
        outsideAfter: !top,
        startJoined: top ? (left ? topBorderAt(left, 'end') : undefined) : left?.borders.bottom,
      };
    }
    const own = side === 'left' ? undefined : cell;
    return {
      startBefore: cross(topBorderAt(own ?? left ?? cell, 'end'), rowTop, false),
      startAfter: cross(topBorderAt(cell, side === 'left' ? 'start' : 'end'), rowTop, false),
      endBefore: cross((own ?? left ?? cell).borders.bottom, rowFoot, false),
      endAfter: cross(cell.borders.bottom, rowFoot, false),
      startEdge: verticalsAbove === undefined,
      endEdge: lastRow,
      outsideBefore: side === 'left' && cell.colStart === 0,
      outsideAfter: side === 'right',
    };
  };
  const pushSide = (
    side: 'top' | 'right' | 'bottom' | 'left',
    border: CellBorders[keyof CellBorders],
    // A piece of a spanning cell's top (CellLayout.topSegments), and how far
    // it reaches past its ends.
    piece?: { offsetPt: number; widthPt: number; reach: number; reachRight: number },
  ) => {
    if (!border || border.style === 'none') return;
    const sz = border.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT;
    const vertical = side === 'left' || side === 'right';
    // The box the side is the edge of: a top rule lowered, a bottom one raised,
    // to hang from the top of the room the row gives it; a vertical between.
    const lowered =
      side === 'top'
        ? bands
          ? sz / 2
          : 0
        : vertical
          ? ((side === 'left' ? atStart : atEnd)?.headPt ?? 0)
          : 0;
    const raised = side === 'bottom' ? (bands ? bands.bottomPt - sz / 2 : 0) : vertical ? foot : 0;
    const across = side === 'top' || side === 'bottom' ? side : undefined;
    const boxed =
      bands !== undefined &&
      !piece &&
      side === 'top' &&
      verticalsAbove !== undefined &&
      ruleLineCount(border) === 1;
    const reach =
      piece?.reach ??
      (side === 'top' && atStart?.rightStops
        ? -atStart.rightStops / 2
        : side === 'bottom' && bottomStops
          ? -borderWeight(cell.borders.left) / 2
          : boxed
            ? boxReach(border, cell.borders.left, cell.colStart, 'start')
            : across
              ? reachAt(cell.borders.left, cell.colStart, across)
              : 0);
    const reachRight =
      piece?.reachRight ??
      (side === 'bottom' && bottomStopsRight
        ? -borderWeight(cell.borders.right) / 2
        : boxed
          ? boxReach(border, cell.borders.right, end, 'end')
          : across
            ? reachAt(cell.borders.right, end, across)
            : 0);
    const item: BorderItem = {
      type: 'border',
      side,
      // A left rule closes the whole span; the others edge the painted box.
      x: pt(
        (piece
          ? cellX + piece.offsetPt
          : side === 'left'
            ? cellX
            : cellX + (cell.paintOffsetPt ?? 0)) - reach,
      ),
      y: pt(pageHeight - cellY - rowHeight + lowered),
      // A rule belongs to the CELL, not to the run of empty neighbours its text
      // borrowed. The fill beside it already knows that; the border did not, so
      // 53734.xlsx framed one bold cell in a box twice its width, running out
      // past its own green fill and past where both references close it.
      width: pt((piece?.widthPt ?? cell.paintWidthPt ?? cell.widthPt) + reach + reachRight),
      height: pt(rowHeight - lowered - raised),
      borderSizePt: sz,
      borderColorHex: border.colorHex ?? '000000',
      ...(border.style !== 'single' ? { borderStyle: border.style } : {}),
      ...(bands ? { exactEnds: true } : {}),
    };
    out.push(
      ...((bands && !piece
        ? nestedRuleItems(item, border, nestOf(side))
        : patternedRuleItems(item, border)) ?? [item]),
    );
  };
  // The corner where a vertical stands above and below the row's top: one
  // rule down the room's depth, over the ends of the tops beside it.
  const pushCorner = (at: TopJunction | undefined, x: number): void => {
    if (!bands || !at?.fill) return;
    out.push({
      type: 'border',
      side: 'left',
      x: pt(x),
      y: pt(pageHeight - cellY - rowHeight),
      width: pt(0),
      height: pt(bands.topPt),
      borderSizePt: at.widthPt,
      borderColorHex: at.fill.colorHex ?? '000000',
      exactEnds: true,
    });
  };
  if (cell.topSegments) {
    // Each piece reaches over the verticals at its ends: the cell's own at
    // the cell's, the ones above it between (a box's bottom closes its
    // corners over the span).
    const over = (edge: number): number => (bands ? borderWeight(above(edge)) / 2 : 0);
    for (const seg of cell.topSegments) {
      pushSide('top', seg.border, {
        offsetPt: seg.offsetPt,
        widthPt: seg.widthPt,
        reach:
          seg.fromEdge === cell.colStart
            ? atStart?.rightStops
              ? -atStart.rightStops / 2
              : reachAt(cell.borders.left, cell.colStart, 'top')
            : over(seg.fromEdge),
        reachRight: seg.toEdge === end ? reachAt(cell.borders.right, end, 'top') : over(seg.toEdge),
      });
    }
  } else {
    pushSide('top', cell.borders.top);
  }
  pushCorner(atStart, cellX);
  pushSide('left', cell.borders.left);
  if (lastRow) pushSide('bottom', cell.borders.bottom);
  if (lastCol) pushSide('right', cell.borders.right);
  pushCorner(atEnd, cellX + cell.widthPt);
}

/**
 * Where a Word table row's top meets a vertical at a grid edge (see
 * topJunction).
 */
interface TopJunction {
  /** Where the vertical under the corner starts, down from the row's top. */
  readonly headPt: number;
  /**
   * The rule the corner is filled with down the depth of the room the row
   * gives its tops, over the ends of the tops beside it; absent where they
   * close it themselves.
   */
  readonly fill?: Border;
  /** How wide that fill is: the heavier of the verticals above and below. */
  readonly widthPt: number;
  /**
   * The width of the vertical the top to the right of the corner stops
   * beside, where the lighter top to its left closes the corner; 0 where it
   * reaches over it.
   */
  readonly rightStops: number;
}

/**
 * How a Word table's row top meets a vertical at one grid edge: the top to
 * the left of it and the one to the right, the vertical of the row above and
 * the row's own. Measured in Word for Mac's PDF fills on our own probes, each
 * rule its own colour:
 * - Where a vertical stands both above and below, the corner is one rule down
 *   the depth of the room the row gives its tops, the vertical below starting
 *   under it, and the vertical is the heavier of the two, the one above where
 *   they weigh the same. Where the tops weigh the same on both sides, the top
 *   to the right closes the corner if it is at least as heavy as the vertical
 *   (a 0.5pt orange over a 0.5pt black vertical; a 1.5pt teal with a 1.5pt
 *   blue to its left), down its own depth where it is the heavier, the
 *   vertical below starting at its foot, and the vertical runs through where
 *   it is the heavier (6pt through 3pt). Where they differ, or one side has
 *   none, the corner goes to the vertical unless a top weighs what the
 *   vertical does; then the darker of the two, by R + B + 2G (dark red over a
 *   green vertical beside a 3pt blue top, a green vertical over a 0.5pt
 *   orange, black over orange; a 3pt blue top over a 3pt purple vertical
 *   below it beside a 1.5pt teal). A 0.5pt vertical between a 3pt and a 1pt
 *   top runs through in the colour above.
 * - Where a vertical stands only below, as at the table's top, the lighter
 *   top closes the corner down its own depth, the heavier stopping at the
 *   vertical's far edge, and the vertical starts at its foot (a 0.5pt red
 *   beside a 3pt blue, the 3pt blue starting past the vertical).
 * - Where one stands only above, the top to the right closes it (a 3pt blue
 *   beside a 1pt teal).
 * The corner goes to the rules as they were measured only where every rule
 * at it is single; any other meets as before, a vertical running through
 * where it is the heavier and, at the table's side, wherever the weights
 * differ.
 *
 * @param leftTop   The top to the left of the edge, if any.
 * @param rightTop  The top to the right of it, if any.
 * @param above     The vertical of the row above at the edge, if any.
 * @param below     The row's own vertical there, if any.
 * @param rowAbove  Whether a row stands above this one on the page.
 * @param tableSide Whether the edge is the table's left or right side.
 * @param bandPt    The room the row gives its tops.
 * @returns How the corner is drawn.
 */
function topJunction(
  leftTop: Border | undefined,
  rightTop: Border | undefined,
  above: Border | undefined,
  below: Border | undefined,
  rowAbove: boolean,
  tableSide: boolean,
  bandPt: number,
): TopJunction {
  const lw = borderWeight(leftTop);
  const rw = borderWeight(rightTop);
  const aw = borderWeight(above);
  const bw = borderWeight(below);
  // Two tops meet a vertical: it starts at the foot of the lighter.
  const meets = lw > 0 && rw > 0 ? Math.min(lw, rw) : Math.max(lw, rw);
  const plain = [leftTop, rightTop, above, below].every(
    (b) => borderWeight(b) === 0 || (b!.style === 'single' && !b!.parts && !b!.strokes),
  );
  if (!plain) {
    // A top of more than one line boxes the cells over and under it in its
    // outer and inner lines: an inside vertical stops at it unless it is the
    // heavier, and the table's side, a single line ringing the table, runs
    // through it (our probes td: a 0.5 pt insideV stops under a double
    // insideH, a 0.5 pt side runs through it).
    const boxed = ruleLineCount(leftTop) > 1 || ruleLineCount(rightTop) > 1;
    const through =
      meets === 0 ||
      (rowAbove &&
        (boxed
          ? tableSide
            ? ruleLineCount(below) === 1
            : bw > meets
          : bw > meets || (tableSide && bw !== meets)));
    return { headPt: through ? 0 : meets, widthPt: 0, rightStops: 0 };
  }
  if (bw === 0) return { headPt: 0, widthPt: 0, rightStops: 0 };
  if (aw === 0) {
    return { headPt: meets, widthPt: 0, rightStops: lw > 0 && lw < rw ? bw : 0 };
  }
  const vertical = bw > aw ? below! : above!;
  const vw = Math.max(aw, bw);
  // The corner is drawn of its own only where the rules beside it leave it
  // otherwise: the vertical below runs through where it is the one that
  // closes it, and a top that fills the room closes it where it is the last
  // to reach over it (the one to the right of it, or the only one).
  const corner = (fill: Border): TopJunction => {
    const same = (a: Border | undefined): boolean =>
      a !== undefined &&
      borderWeight(a) === vw &&
      (a.colorHex ?? '000000').toLowerCase() === (fill.colorHex ?? '000000').toLowerCase();
    if (fill === vertical && same(below)) return { headPt: 0, widthPt: 0, rightStops: 0 };
    const last = rw > 0 ? rightTop : leftTop;
    if (fill === last && borderWeight(fill) >= bandPt) {
      return { headPt: bandPt, widthPt: 0, rightStops: 0 };
    }
    return { headPt: bandPt, ...(bandPt > 0 ? { fill } : {}), widthPt: vw, rightStops: 0 };
  };
  if (lw > 0 && lw === rw) {
    if (vw < lw) return { headPt: lw, widthPt: 0, rightStops: 0 };
    return corner(vw === lw ? rightTop! : vertical);
  }
  const tie = lw === vw ? leftTop : rw === vw ? rightTop : undefined;
  return corner(tie && brightness(tie) <= brightness(vertical) ? tie : vertical);
}

/**
 * How bright a rule's colour is, as Word weighs two rules of one weight that
 * meet: R + B + 2G, the darker the less; an automatic colour is black.
 */
function brightness(b: Border): number {
  const hex = /^[0-9a-f]{6}$/i.test(b.colorHex ?? '') ? b.colorHex! : '000000';
  const [r, g, bl] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  return r! + bl! + 2 * g!;
}

// Wide enough that the line breaker never breaks: a non-wrapping cell is laid
// out as one line and then cut to its box. Not Infinity — the breaker does
// arithmetic with this width.
const NO_WRAP_MEASURE_WIDTH = 1e6;

/**
 * The measure a stacked cell's text is broken at (CellProperties.stacked):
 * narrower than any character, so each stands on a line of its own, a space
 * after it hanging there.
 */
const STACKED_MEASURE_PT = 0.01;

/**
 * The one line a non-wrapping spreadsheet cell shows — WHOLE. Excel and
 * LibreOffice set such a cell's text on one line and let its box cut it, through
 * the glyph the edge falls on: on the right of left-aligned text, on both sides
 * of centred text, on the left of right-aligned text. So the caller marks the
 * cell, sets the line by its alignment (see {@link overrunOffset}) and the
 * emitters clip it to the box (TextLineItem.clip).
 *
 * It was trimmed to the glyph that straddles the edge instead, which cut every
 * centred and right-aligned cell on the wrong side and left the page's text
 * holding only what showed — "Монтаж кровл" of "Монтаж кровли".
 *
 * @param lines          The cell paragraph's lines, laid out unbroken.
 * @param widthPt        How far the cell's box reaches.
 * @param innerWidthPt   The room inside the cell's padding, which `#` fill.
 * @param hashOnOverflow Whether a number too wide for the box shows as `#`.
 * @returns The first line, or the `#` that stand for it.
 */
function oneLineInBox(
  lines: ReadonlyArray<Line>,
  widthPt: number,
  innerWidthPt: number,
  hashOnOverflow = false,
): Array<Line> {
  const line = lines[0];
  if (!line) return [];
  // A number under its own format is never shown truncated — see
  // CellProperties.hashOnOverflow.
  if (hashOnOverflow && line.contentWidthPt > widthPt) return [hashFill(line, innerWidthPt)];
  return [line];
}

/**
 * §18.8.31 `*x` — a spreadsheet cell's line with its fill (TextToken.fill)
 * spread across what `roomPt` leaves of it, or the line as it is when it has
 * no fill, or no room for one.
 *
 * Excel's own PDF (2026-11-20) repeats only WHOLE characters, as many as the
 * room takes, and keeps the text after the `*` against the right edge whatever
 * the cell's alignment says — `"$"* #,##0` writes $ at the left and 1,234 at
 * the right of a left-, right- or centre-aligned cell alike. What alignment
 * decides is where the room the fill cannot use goes (the line's alignment is
 * set for that by the print model's fillAlignment): left, between the fill
 * and the text after it; right, before everything; centre, half of each. So the
 * line is made exactly as wide as the room, the leading share a gap of its own
 * and the rest inside the fill token, after its characters.
 *
 * @param line   The laid-out line.
 * @param roomPt The width the line is set in.
 */
function fillCellLine(line: Line, roomPt: number): Line {
  const at = line.tokens.findIndex((t) => t.kind === 'text' && t.fill !== undefined);
  if (at < 0) return line;
  const tok = line.tokens[at] as TextToken;
  const free = roomPt - line.contentWidthPt;
  const unit =
    tok.font.measure.textWidthPt(tok.fill!, tok.fontSizePt) *
    (tok.synthetic?.widthScale ?? 1) *
    (tok.resolvedRun.widthScale ?? 1);
  if (!(free > 0) || !(unit > 0)) return line;
  // A hair under a whole character is a whole character: the room is a sum
  // of measured widths and need not come out exact.
  const count = Math.floor(free / unit + 1e-6);
  const spare = Math.max(0, free - count * unit);
  const alignment = line.resolved.alignment;
  const lead = alignment === 'right' ? spare : alignment === 'center' ? spare / 2 : 0;
  const tokens: Array<Token> = [...line.tokens];
  tokens[at] = { ...tok, text: tok.fill!.repeat(count), widthPt: count * unit + spare - lead };
  if (lead > 0) tokens.unshift(leadGap(tok, lead));
  return { ...line, tokens, contentWidthPt: roomPt };
}

/** An empty gap of `widthPt` at the head of a line, in the style of `like`. */
function leadGap(like: TextToken, widthPt: number): TextToken {
  return {
    kind: 'text',
    text: '',
    isSpace: false,
    gap: true,
    resolvedRun: like.resolvedRun,
    font: like.font,
    fontSizePt: like.fontSizePt,
    widthPt,
    bidiLevel: like.bidiLevel,
  };
}

/**
 * {@link alignmentOffset} for a line that may be wider than its room: the
 * offset may go below zero, putting the start of a centred or right-aligned
 * line before the box for the box's clip to cut.
 */
function overrunOffset(
  alignment: ResolvedParagraphProperties['alignment'],
  lineWidth: number,
  available: number,
): number {
  if (alignment === 'right') return available - lineWidth;
  if (alignment === 'center') return (available - lineWidth) / 2;
  return 0;
}

/**
 * The line as a row of `#` across `widthPt`, the room inside the cell's
 * padding — what Excel and LibreOffice put in a cell whose number does not fit.
 * At least one, so the cell is never blank: a column too narrow even for a
 * single `#` still has to say something.
 *
 * As many as fit that room, centred in it whatever the cell's alignment: Excel's
 * own PDF (2026-11-20) sets 18 `#` of 5px in a cell with 91px inside its
 * padding 1px in from the left, in one with 94px 2px in from each side, and 15
 * in one with 75px flush — in left-, right- and centre-aligned cells alike.
 * We counted them against the box less its left padding only and set them by
 * the cell's alignment, so a number's `#` stood against the right edge.
 */
function hashFill(line: Line, widthPt: number): Line {
  const first =
    line.tokens.find(
      (t): t is TextToken => t.kind === 'text' && t.gap !== true && t.fill === undefined,
    ) ?? line.tokens.find((t): t is TextToken => t.kind === 'text');
  if (!first) return line;
  const one = first.font.measure.textWidthPt('#', first.fontSizePt);
  const count = one > 0 ? Math.max(1, Math.floor(widthPt / one + 1e-6)) : 1;
  const text = '#'.repeat(count);
  const drawn = first.font.measure.textWidthPt(text, first.fontSizePt);
  const spare = Math.max(0, widthPt - drawn);
  const token: TextToken = {
    kind: 'text',
    text,
    isSpace: false,
    ...(first.href !== undefined ? { href: first.href } : {}),
    resolvedRun: first.resolvedRun,
    font: first.font,
    ...(first.synthetic ? { synthetic: first.synthetic } : {}),
    fontSizePt: first.fontSizePt,
    widthPt: drawn + spare / 2,
    bidiLevel: first.bidiLevel,
  };
  const tokens: Array<Token> = spare > 0 ? [leadGap(first, spare / 2), token] : [token];
  return { ...line, tokens, contentWidthPt: drawn + spare };
}

/**
 * A row, or a piece of one, as it stands at the top of a page a Word table is
 * carried onto (§17.4.66). The table's part on that page is edged as a table
 * of its own: the row draws the top it states, or else the table's own top
 * edge, and not the insideH it would meet the row above with, which is on the
 * page before, where it drew its own bottom (emitPageBottomEdge). Under a
 * header row repeated over it the row meets the header instead, its top the
 * heavier of the header's bottom and that one. The room its band gives that
 * top (§17.4.38, withBorderBands) is the room of the line it draws.
 *
 * Measured in Word for Mac:
 * - on tables of cantSplit rows broken between two, no header: an edge only
 *   the upper row's bottom states is drawn under it on the first page and not
 *   again over the second, whose text stands 0.48pt higher for it, the room
 *   of the half-point line; an edge only the lower row's top states is drawn
 *   over the second page alone; under a table's black 0.5pt top, purple 2.25pt
 *   bottom and red 1.5pt insideH the second page opens with the black line,
 *   and with no top on the table, with none;
 * - on a row of sixty lines broken inside itself, the same: the row's own
 *   0.5pt green top over its part on the second page, nothing where it states
 *   none, the table's black top where only the table states one;
 * - under a repeated header: a 3pt red header bottom is drawn over the row
 *   whether the row states no top or a 0.5pt green one, the row's own 3pt
 *   green top beats a 0.5pt red header bottom, and under a header with no
 *   bottom the row has no line over it, the 1pt blue bottom of the row it
 *   followed nowhere, and its text 3.12pt higher than under the 3pt line.
 *
 * @param piece  The row, or the piece of it a page break cuts that opens the
 *               page.
 * @param header The last header row repeated over it on the page, if one is.
 * @returns The piece with the tops it draws there, and their room.
 */
function rowOnCarriedPage(piece: RowLayout, header?: RowLayout): RowLayout {
  const tops = piece.cells.map((c) =>
    header ? heavierBorder(c.pageTop, headerBottomOver(header, c)) : c.pageTop,
  );
  if (piece.cells.every((c, i) => c.borders.top === tops[i])) return piece;
  const cells = piece.cells.map((c, i): CellLayout => {
    const { top: _top, ...rest } = c.borders;
    const top = tops[i];
    return { ...c, borders: top ? { ...rest, top } : rest };
  });
  // Every row of a Word table gives its top border room (layoutTableRow),
  // which a piece a break carries on from the row's first has none of.
  const bandTopPt = piece.borderBands?.topPt ?? 0;
  const topPt = Math.max(0, ...tops.map(borderWeight));
  const morePt = topPt - bandTopPt;
  if (morePt === 0) return { ...piece, cells };
  const bottomPt = piece.borderBands?.bottomPt ?? 0;
  return {
    ...piece,
    // A pinned row keeps its height: the rule above it is inside it.
    heightPt: piece.exactHeight ? piece.heightPt : piece.heightPt + morePt,
    ...(piece.minHeightPt !== undefined ? { minHeightPt: piece.minHeightPt + morePt } : {}),
    cells: cells.map((c) => ({
      ...c,
      padTopPt: c.padTopPt + morePt,
      totalHeightPt: c.totalHeightPt + morePt,
    })),
    ...(topPt > 0 || bottomPt > 0 ? { borderBands: { topPt, bottomPt } } : {}),
  };
}

/**
 * The room a Word row's top takes where it opens a page (rowOnCarriedPage),
 * at most: its cells' widest top there.
 */
function pageTopRoom(row: RowLayout): number {
  return Math.max(0, ...row.cells.map((c) => borderWeight(c.pageTop)));
}

/**
 * The room a Word row, or a piece of one, needs under it to close a page
 * (emitPageBottomEdge): its cells' widest bottom there, less what its band
 * already gives the table's bottom edge.
 */
function pageBottomRoom(row: RowLayout): number {
  const widest = Math.max(0, ...row.cells.map((c) => borderWeight(c.pageBottom)));
  return Math.max(0, widest - (row.borderBands?.bottomPt ?? 0));
}

/**
 * The bottom a header row gives the cell under it: the heaviest of its cells'
 * bottoms over the columns the cell spans (as aboveOfSpan takes the row above).
 */
function headerBottomOver(header: RowLayout, cell: CellLayout): Border | undefined {
  const from = cell.colStart;
  const to = cell.colStart + cell.colSpan;
  let bottom: Border | undefined;
  for (const h of header.cells) {
    if (h.colStart >= to || h.colStart + h.colSpan <= from) continue;
    const b = h.borders.bottom;
    if (heavierBorder(bottom, b) === b) bottom = b;
  }
  return bottom;
}

/**
 * A row at the top of a page, with the verticals that stand over it there:
 * those of the header row repeated over it, or none. A spanning cell's top
 * is the one rowOnCarriedPage gives it, whole: its pieces were cut against
 * the row it followed, on the page before (CellLayout.topSegments).
 *
 * @param row      The row laid out.
 * @param header   The last header row repeated over it on the page, if one is.
 * @param colCount The table's grid columns.
 * @returns The row with its {@link RowLayout.verticalsAbove} on the page.
 */
function withVerticalsOnPage(
  row: RowLayout,
  header: RowLayout | undefined,
  colCount: number,
): RowLayout {
  const whole = row.cells.some((c) => c.topSegments)
    ? { ...row, cells: row.cells.map(withoutTopSegments) }
    : row;
  if (header && whole.borderBands) {
    return { ...whole, verticalsAbove: gridVerticals(header.cells, colCount) };
  }
  if (whole.verticalsAbove === undefined) return whole;
  const { verticalsAbove: _above, ...rest } = whole;
  return rest;
}

/**
 * A cell whose top is one rule again (see CellLayout.topSegments).
 *
 * @param cell The laid-out cell.
 * @returns The cell without its top's pieces.
 */
function withoutTopSegments(cell: CellLayout): CellLayout {
  if (!cell.topSegments) return cell;
  const { topSegments: _pieces, ...rest } = cell;
  return rest;
}

/**
 * The bottom edge of a row that ends a page — the rule the row below it owed it
 * and drew on the next page instead. See the call site: a table that spills over
 * a break is closed on both sides of it, the way Excel prints one. (A Word
 * table is closed by emitPageBottomEdge.)
 *
 * A cell whose bottom is suppressed (a vertical merge continuing past the break)
 * stays open; inventing an edge there would cut the merge in half.
 */
function emitRowBottomEdge(
  out: Array<PageItem>,
  row: RowLayout,
  marginLeft: number,
  rowBottom: number,
  pageHeight: number,
): void {
  for (let i = 0; i < row.cells.length; i++) {
    const cell = row.cells[i]!;
    const border = cell.borders.bottom;
    if (!border || border.style === 'none') continue;
    const item: BorderItem = {
      type: 'border',
      side: 'bottom',
      x: pt(marginLeft + (row.columnXOffsets[i] ?? 0)),
      y: pt(pageHeight - rowBottom - row.heightPt),
      width: pt(cell.widthPt),
      height: pt(row.heightPt),
      borderSizePt: border.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT,
      borderColorHex: border.colorHex ?? '000000',
      ...(border.style !== 'single' ? { borderStyle: border.style } : {}),
    };
    out.push(...(patternedRuleItems(item, border) ?? [item]));
  }
}

/**
 * §17.4.66 — the bottom a Word row, or the piece of one a page break cuts,
 * draws where it is the last of its table on a page: the table's part on that
 * page is edged as a table of its own, so each cell draws the bottom it
 * states, or else the table's own bottom edge, and not the insideH it would
 * meet the row below with, which is on the next page (rowOnCarriedPage). The
 * line stands in room of its own under the row (§17.4.38), which the page
 * kept for it (pageBottomRoom).
 *
 * Measured in Word for Mac: under a table's black 0.5pt top, purple 2.25pt
 * bottom and red 1.5pt insideH, the first page closes on the purple line,
 * whether the table breaks between two rows or inside a row of sixty lines;
 * under a 0.5pt green bottom and the same insideH, on the green one; a cell's
 * own 1pt blue bottom closes it where the cell states one, and nothing where
 * neither the cell nor the table states one. The line stands under the row's
 * last line, a 6pt one from 709.44pt to 715.44 under text ending at 709.38,
 * and a row the room for it does not fit goes to the next page: a row of 6pt
 * bottoms that would end at 715.9pt, short of the 720pt margin, starts page 2,
 * and a row of sixty lines with a 2.25pt bottom leaves the line that would end
 * at 718.98pt to it. It ends as the table's bottom does: a 0.5pt line under
 * the first page's last row lies in the room under the row (687.12 to
 * 687.60), the verticals stop at its head, a 6pt insideV among them, and it
 * passes over them, square.
 *
 * A cell whose bottom is suppressed (a vertical merge continuing past the
 * break) stays open.
 */
function emitPageBottomEdge(
  out: Array<PageItem>,
  row: RowLayout,
  marginLeft: number,
  rowBottom: number,
  pageHeight: number,
): void {
  // Hung from the top of the room the line has under the row's text: the
  // band the table's last row already has (withBorderBands), and what the
  // page kept under it past that (pageBottomRoom), as emitCellBorders hangs
  // a rule in its band (in Word, 0.5, 3 and 1pt bottoms of a table's last
  // row start at one y, the lighter not centred in the room the 3pt takes).
  const bandPt = row.borderBands?.bottomPt ?? 0;
  for (let i = 0; i < row.cells.length; i++) {
    const cell = row.cells[i]!;
    const border = cell.pageBottom;
    if (!border || border.style === 'none') continue;
    // Square over the verticals at its ends (as emitCellBorders draws a Word
    // table's bottom), but for a vertical a lighter line beside it closes:
    // there it stops at the vertical's edge.
    const lighter = (other: CellLayout | undefined, meets: boolean): boolean =>
      other !== undefined &&
      meets &&
      borderWeight(other.pageBottom) > 0 &&
      borderWeight(other.pageBottom) < borderWeight(border);
    const before = row.cells[i - 1];
    const after = row.cells[i + 1];
    const end = cell.colStart + cell.colSpan;
    const reach =
      (lighter(before, before !== undefined && before.colStart + before.colSpan === cell.colStart)
        ? -1
        : 1) *
      (borderWeight(cell.borders.left) / 2);
    const reachRight =
      (lighter(after, after?.colStart === end) ? -1 : 1) * (borderWeight(cell.borders.right) / 2);
    const item: BorderItem = {
      type: 'border',
      side: 'bottom',
      x: pt(marginLeft + (row.columnXOffsets[i] ?? 0) - reach),
      y: pt(pageHeight - rowBottom - row.heightPt),
      width: pt(cell.widthPt + reach + reachRight),
      height: pt(row.heightPt - bandPt + borderWeight(border) / 2),
      borderSizePt: border.width ?? DEFAULT_BORDER_SIZE_EIGHTH * EIGHTH_PT,
      borderColorHex: border.colorHex ?? '000000',
      ...(border.style !== 'single' ? { borderStyle: border.style } : {}),
      exactEnds: true,
    };
    out.push(...(patternedRuleItems(item, border) ?? [item]));
  }
}
