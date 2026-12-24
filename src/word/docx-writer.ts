// docx writer (E-DOCX): FlowDoc → WordprocessingML package — the inverse of
// the docx reader, and the fifth adapter overall. A flow medium with zero
// layout and zero I/O, like the HTML writer.
//
// v1 contract (epics.md, variant A): the writer emits a DENORMALIZED but
// valid document. FlowDoc's body carries RESOLVED properties (the stage-6
// cascade is already collapsed), so what we write is direct formatting — only
// the defaults a property stated nowhere takes (see `stylesXml`), and the bare
// names of the styles where a paragraph's spacing goes by them (see
// `writtenStyles`). The round-trip guarantee is therefore semantic, not textual:
// readDocx(writeDocx(flow)) yields an equivalent FlowDoc, never the original
// bytes. What the package cannot carry and a reader would see is reported as a
// loss (a picture whose bytes are missing or of a kind Word does not open, a
// chart with no data, a spreadsheet cell's data bar, a font the source embeds);
// what no reader would see is in the site's scope guide alone.
//
// Coverage (the docx-writer epic, D1–D7 + T1–T3): paragraphs and runs with
// full formatting, page breaks, numbered lists, hyperlinks and bookmarks,
// tables (spans, borders, shading, nesting), images of every format the
// package carries (raster PNG/JPEG/JPEG2000/GIF/BMP/TIFF and vector EMF/WMF,
// plus an embedded PDF picture — see mediaInfo), DrawingML shapes (preset and
// custom geometry, fill, line, shadow, text body, inline or anchored where they
// float — see shapeDrawingXml),
// headers/footers, and multi-section geometry (per-section sectPr —
// mid-document breaks ride the section's last paragraph's pPr, the final
// section a body-level sectPr; page size/margins, columns, titlePg). The
// round-trip gate proves zero writer failures across 1100 corpus documents,
// 1099 of them a full IR identity (POI 110/110, LibreOffice 989/990 — the one
// miss is an input whose referenced image part was stripped from the package,
// so the bytes do not exist to carry). Footnotes/endnotes (WT2), charts and
// OfficeMath (WT3) all write back.

import { omathXml } from './omml-serializer';
import type {
  BodyElement,
  Border,
  CellBorders,
  CellMargins,
  CellProperties,
  Chart,
  ChartBlock,
  Comment,
  FloatAnchor,
  FontFamilyMap,
  FormulaGeometry,
  FormulaPathCmd,
  FrameProperties,
  ImageBlock,
  ImageCrop,
  LineEnd,
  LinkTarget,
  NoteNumberRestart,
  NoteSeparatorKind,
  Numbering,
  NumberingFormat,
  NumberingLevel,
  NumberingReference,
  Paragraph,
  ParagraphProperties,
  RelativeSize,
  Run,
  RunProperties,
  Section,
  SectionColumns,
  SectionProperties,
  ShapeBlock,
  ShapeFill,
  ShapeGeometry,
  ShapeGroupChild,
  ShapeGuide,
  ShapeLine,
  ShapeTextBody,
  ShapeTransform,
  TabStop,
  Table,
  TableCell,
  TableProperties,
  TableRow,
  TurnedCellText,
} from '@/core/document-model';
import type { ResolvedParagraphProperties, ResolvedRunProperties } from '@/core/style-cascade';
import type { ShapeGradient } from '@/core/vector';
import type { DocumentWriter, WriteResult } from '@/core/ir/adapters';
import type { FaceFamily, FaceOutlines, FlowDoc } from '@/core/ir/flow';
import type { Loss, Pt, ResourceId, ResourceStore } from '@/core/ir';
import type { OpcPart, Relationship } from '@/core/opc';
import type { CanvasTextLoss } from '@/word/canvas-text';
import { framedChart } from '@/core/document-model/chart-frame';

import { FEATURES, pt } from '@/core/ir';
import { chartAtScale } from '@/core/drawingml/chart-scale';
import { chartSpaceLosses, chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { gradFillXml, shadowXml, srgbXml } from '@/core/drawingml/fill-xml';
import { drawnGradient, mixesOnCurve } from '@/core/drawingml/office-shade';
import { FULL_TURN_60K } from '@/core/drawingml/group-turn';
import { srcRectXml, turnAttrs } from '@/core/drawingml/shape-xml';
import { isKnownPreset } from '@/core/drawingml/preset-geometry';
import { shapeTextRect } from '@/core/drawingml/shape-render';
import { standardFace, standardWidth } from '@/pdf-reader/standard-widths';
import { detectImageFormat } from '@/core/images';
import { keptHref } from '@/core/links';
import { effectiveAbstract } from '@/core/numbering/state';
import { canvasTextXml } from '@/word/canvas-text';
import { CUSTOM_FORMATS } from '@/word/numbering-parser';
import { REL_CORE_PROPERTIES, buildOpcPackage, corePropertiesXml } from '@/core/opc';
import { OBFUSCATED_FONT_CONTENT_TYPE, embedFaces } from '@/word/font-embed';
import { HIGHLIGHT_COLORS } from '@/word/run-properties';
import { stBorderName, stBorderSz } from '@/word/st-border';
import { WORD_THEME_MINOR_FACE } from '@/word/styles-parser';
import { SLIDE_LINE, slideBaseline, spacedDescent } from '@/core/fonts/slide-face-lines';
import { wordLineOf } from '@/core/fonts/word-face-lines';
import { wordFaceLacksSymbol, wordSymbolFallbackOf } from '@/core/fonts/word-symbol-fallback';
import { REL_THEME, THEME_CONTENT_TYPE, THEME_PART, themeXml } from '@/word/theme-writer';
import { escapeAttr, escapeXml } from '@/word/xml-escape';
import {
  EMPTY_STYLE_SHEET,
  resolveParagraphProperties,
  resolveRunProperties,
} from '@/core/style-cascade';

const encoder = new TextEncoder();

// The reader stored RESOLVED properties back onto each run/paragraph (stage
// 6). The defaults are what the same resolver yields for empty input over the
// empty sheet — a field equal to these is implicit and is NOT serialized, so a
// re-read materializes the same value. This delta keeps the emitted rPr/pPr
// minimal and the round-trip an IR identity.
const DEFAULT_RUN = resolveRunProperties({}, {}, EMPTY_STYLE_SHEET);
const DEFAULT_PARA = resolveParagraphProperties({}, EMPTY_STYLE_SHEET);

const DOC_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const NUMBERING_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';
const REL_OFFICE_DOCUMENT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const REL_NUMBERING =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';
const REL_HYPERLINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const NUMBERING_PART = 'word/numbering.xml';
const REL_FONT_TABLE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable';
const FONT_TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml';
const FONT_TABLE_PART = 'word/fontTable.xml';
const REL_SETTINGS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
const SETTINGS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml';
const SETTINGS_PART = 'word/settings.xml';
const REL_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const STYLES_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const STYLES_PART = 'word/styles.xml';
const REL_FOOTNOTES =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes';
const REL_ENDNOTES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes';
const FOOTNOTES_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml';
const ENDNOTES_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml';
const FOOTNOTES_PART = 'word/footnotes.xml';
const ENDNOTES_PART = 'word/endnotes.xml';
const REL_COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const COMMENTS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
const COMMENTS_PART = 'word/comments.xml';
// Microsoft commentsExtended (w15) — the reply/resolved thread map (CM4).
const REL_COMMENTS_EXTENDED =
  'http://schemas.microsoft.com/office/2011/relationships/commentsExtended';
const COMMENTS_EXTENDED_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml';
const COMMENTS_EXTENDED_PART = 'word/commentsExtended.xml';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/**
 * The namespaces a part's root declares: WordprocessingML's and the
 * relationships', and — where the part uses one — Word 2010's `w14`, which a
 * reader that does not know it is told to pass over (ECMA-376 Part 3
 * `mc:Ignorable`) rather than to refuse the file.
 *
 * @param inner The part's content, to see whether it uses `w14`.
 * @returns The attributes, each with its leading space.
 */
function rootNamespaces(inner: string): string {
  // …and VML's two for a page's picture or gradient background and a list's
  // picture bullets.
  const vml = inner.includes('<v:') ? VML_NS : '';
  const base =
    ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
    ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"${vml}`;
  // …and Word 2013's `w15` likewise (a section's w15:footnoteColumns).
  const ignorable = [
    ...(inner.includes('<w14:') ? ['w14'] : []),
    ...(inner.includes('<w15:') ? ['w15'] : []),
    ...(inner.includes('<wp14:') ? ['wp14'] : []),
  ];
  if (ignorable.length === 0) return base;
  const declared = ignorable
    .map((prefix) => ` xmlns:${prefix}="${IGNORABLE_NS[prefix]!}"`)
    .join('');
  return `${base}${declared} xmlns:mc="${MC_NS}" mc:Ignorable="${ignorable.join(' ')}"`;
}
const VML_NS =
  ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
const IGNORABLE_NS: Readonly<Record<string, string>> = {
  w14: W14_NS,
  w15: W15_NS,
  wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
};
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

// 1 pt = 12700 EMU (English Metric Units, the DrawingML coordinate).
const EMU_PER_PT = 12700;

// The raster formats the PDF path embeds (detectImageFormat) → media naming.
//
// JPEG 2000 is deliberately absent. §15.2.14 lists the image parts a
// WordprocessingML package may carry and it is not among them: no consumer of a
// .docx displays one. Written anyway — which it was — the picture is a hole in
// the page and the file carries the bytes for nothing. S2.pdf put six of them
// in, and both of its plates came back blank in Word and in LibreOffice alike.
const RASTER_MEDIA: Readonly<Record<string, { ext: string; contentType: string }>> = {
  png: { ext: 'png', contentType: 'image/png' },
  jpeg: { ext: 'jpeg', contentType: 'image/jpeg' },
  gif: { ext: 'gif', contentType: 'image/gif' },
  bmp: { ext: 'bmp', contentType: 'image/bmp' },
};

/**
 * Why an image was not written, in terms of the image — for the loss report,
 * which used to say "image bytes missing" whatever the reason, including for
 * bytes that were all there and in a format the format does not admit.
 */
function imageRefusal(resource: ResourceId | undefined, state: WriteState): string {
  const bytes = resource === undefined ? undefined : state.resources.get(resource);
  if (!bytes) return 'image bytes missing';
  const format = detectImageFormat(bytes);
  if (format === 'jpeg2000') {
    return 'JPEG 2000 picture dropped — §15.2.14 admits no such image part, and no reader of a .docx shows one';
  }
  return `picture dropped — ${format ?? 'an unrecognised'} is not an image part a .docx may carry`;
}

// The writer round-trips a docx; it transfers image bytes verbatim, so it
// names media files for EVERY OOXML image format — including the vector /
// legacy ones the PDF path cannot render (GIF, BMP, TIFF, EMF, WMF). The
// reader stores the bytes regardless of format, so this is the only place
// format knowledge is needed on the write side.
function mediaInfo(bytes: Uint8Array): { ext: string; contentType: string } | undefined {
  const raster = detectImageFormat(bytes);
  if (raster) return RASTER_MEDIA[raster];
  const b = (i: number): number => bytes[i] ?? -1;
  // GIF — "GIF8".
  if (b(0) === 0x47 && b(1) === 0x49 && b(2) === 0x46 && b(3) === 0x38) {
    return { ext: 'gif', contentType: 'image/gif' };
  }
  // BMP — "BM".
  if (b(0) === 0x42 && b(1) === 0x4d) return { ext: 'bmp', contentType: 'image/bmp' };
  // TIFF — "II*\0" (little-endian) or "MM\0*" (big-endian).
  if ((b(0) === 0x49 && b(1) === 0x49 && b(2) === 0x2a) || (b(0) === 0x4d && b(1) === 0x4d)) {
    return { ext: 'tiff', contentType: 'image/tiff' };
  }
  // EMF — EMR_HEADER record (iType=1) with the " EMF" signature at byte 40.
  if (
    b(0) === 0x01 &&
    b(1) === 0 &&
    b(2) === 0 &&
    b(3) === 0 &&
    b(40) === 0x20 &&
    b(41) === 0x45 &&
    b(42) === 0x4d &&
    b(43) === 0x46
  ) {
    return { ext: 'emf', contentType: 'image/x-emf' };
  }
  // WMF — Aldus placeable header (D7 CD C6 9A) or a standard metafile header.
  if (
    (b(0) === 0xd7 && b(1) === 0xcd && b(2) === 0xc6 && b(3) === 0x9a) ||
    (b(0) === 0x01 && b(1) === 0x00 && b(2) === 0x09 && b(3) === 0x00)
  ) {
    return { ext: 'wmf', contentType: 'image/x-wmf' };
  }
  // PDF — "%PDF". Word/LibreOffice embed a PDF as a picture (with a raster
  // fallback for display); we carry the bytes for the round-trip.
  if (b(0) === 0x25 && b(1) === 0x50 && b(2) === 0x44 && b(3) === 0x46) {
    return { ext: 'pdf', contentType: 'application/pdf' };
  }
  return undefined;
}

const HEADER_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
const FOOTER_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
const REL_HEADER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
const REL_FOOTER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';

// Document-global state (shared across every part): the resource store, the
// shared word/media parts (content-addressed file dedup), a document-wide
// bookmark and drawing id counter.
interface WriteState {
  readonly losses: Array<Loss>;
  readonly resources: ResourceStore;
  readonly mediaParts: Array<OpcPart>;
  // ResourceId → its shared media target (relative to word/, e.g.
  // 'media/image1.png'); a resource yields one file regardless of who uses it.
  readonly mediaFileByResource: Map<ResourceId, string>;
  bookmarkSeq: number;
  drawingSeq: number;
  // §21.2 charts (WT3): the parsed chart data by part path, plus the chart parts
  // emitted while serializing the body, and a global chart-part counter.
  readonly charts?: ReadonlyMap<string, Chart>;
  readonly chartParts: Array<OpcPart>;
  chartSeq: number;
  // The family each face a run names belongs to (a PDF's `Inter-SemiBold` is
  // Word's `Inter`), and the families written, for the font table.
  readonly faceFamilies?: ReadonlyMap<string, FaceFamily>;
  readonly familiesUsed: Map<string, FaceFamily>;
  // The outlines of the faces a run names, where the source carried them, and
  // the faces the runs written name — the ones the package embeds.
  readonly faceOutlines?: ReadonlyMap<string, FaceOutlines>;
  readonly facesUsed: Set<string>;
  // Every z-order the document's floats state, by rank (see `relativeHeight`).
  readonly zRanks: ReadonlyMap<number, number>;
  // What stands behind the pictures that have it, written with them.
  readonly backs: ReadonlyMap<ImageBlock | ShapeBlock, PictureBack>;
  // The drawings over a spreadsheet grid already written, each once
  // (TableOverlay) — one lying across two column bands is in both tables.
  readonly overlaid: Set<BodyElement>;
  // The document carries the numbering definitions its lists are written with:
  // a list item's marker comes back from them, and is not written itself. A
  // .doc's lists come with none, and their markers stay text.
  readonly numbered: boolean;
  // The numbering definitions themselves, for the level a list item's indents
  // are written against.
  readonly numbering?: Numbering;
  // The document is set as Word sets it (FlowDoc `typesetBy`): its anchored
  // drawings stand before the paragraph they are anchored in, a page-opening
  // one included (see `drawingsHungOff`).
  readonly typesetByWord: boolean;
  // The text of the boxes is the drawing engine's, a deck's or a sheet's, and
  // PowerPoint's rule for the space after the last paragraph holds in them (see
  // `boxContentOf`).
  readonly drawnText: boolean;
  readonly typesetByPowerPoint: boolean;
  // The text is a slide's, of either format: a .ppt's is not `typesetByPowerPoint`.
  readonly onSlides: boolean;
  // A drawing turned through a quarter is placed by its extent on its side, as
  // Word places one from compatibility mode 14 on (see `anchorOfDrawing`).
  readonly boxesTurn: boolean;
  // The package's defaults do not state the model's own 11pt: some run or
  // paragraph mark of this Word document states its size nowhere (see
  // `sizeStatedNowhere`), its package leaves `w:rPrDefault` out, or states
  // another size there. Every size a run does state is written on it.
  readonly sizeStatedNowhere: boolean;
  // §17.3.2.39 — the size those defaults give a complex script.
  readonly rootCsPt: number;
  // The defaults or Normal name the document's own faces, so every face a run
  // states is written on it, the model's default ones too.
  readonly facesStated: boolean;
  // The face and size of the document's default paragraph style, which Normal
  // states: Word prints the numbers beside the lines in them, and LibreOffice
  // sets a formula's line by them, a note's number and a style separator's
  // paragraph. The size only where every run and mark states its own.
  readonly normal: Pick<RunProperties, 'fontFamily' | 'fontSizePt'>;
  // §17.7.5 — the halves of `w:docDefaults` the document's own package leaves
  // out, which Word fills from its template (see `StyleSheet.wordTemplate`):
  // left out of this one too, and what a paragraph does state is on it.
  readonly template: { readonly run: boolean; readonly paragraph: boolean };
  // The id each paragraph style is written under, where the document's
  // paragraphs name theirs (see `writtenStyles`); empty where they need not.
  readonly styles: ReadonlyMap<string, WrittenStyle>;
  // The table written last, and whether it names a style (see `standsApart`).
  tableBefore?: { readonly xml: string; readonly table: Table; readonly styled: boolean };
  // Whether the package gets Word's "Normal Table", and the styles written
  // beside it that some table names (see `WRITTEN_TABLE_STYLES`).
  readonly normalTable: boolean;
  readonly tableStyles: Set<WrittenTableStyle>;
  // The kinds of note whose own numbers name a character style.
  readonly noteMarks: Set<'footnote' | 'endnote'>;
}

/** A paragraph style as the package names it: its id and its §17.7.4.9 name. */
interface WrittenStyle {
  readonly id: string;
  readonly name: string;
  // The face and size of a note's paragraphs, by which LibreOffice sets the
  // note's own number.
  readonly run?: Pick<RunProperties, 'fontFamily' | 'fontSizePt'>;
}

// Per-PART relationship scope (OPC §9.3 — rIds are scoped to their owning
// part). document.xml has one; each header/footer part has its own, so a media
// reference resolves against the right .rels.
interface PartScope {
  readonly rels: Array<Relationship>;
  relSeq: number;
  // Set while emitting a footnotes/endnotes part, so a note-number run (WT2)
  // emits the right §17.11.13/.5 mark.
  noteKind?: 'footnote' | 'endnote';
  // How wide the column is that a header's or a footer's paragraphs are set in
  // (see `tabsXml`); nothing in any other part, and in a cell of theirs.
  columnPt: number | undefined;
  // Set inside a text box, whose text holds no floating drawing and no shape of
  // Word's own: only pictures, charts and locked canvases in its lines.
  inTextBox?: boolean;
  // ResourceId → the rId allocated FOR THIS PART (distinct from the shared file).
  readonly relIdByResource: Map<ResourceId, string>;
}

function newScope(): PartScope {
  return { rels: [], relSeq: 0, columnPt: undefined, relIdByResource: new Map() };
}

/**
 * Serialize a {@link FlowDoc} to a WordprocessingML package (E-DOCX) — the
 * inverse of the docx reader. A flow medium with zero layout and zero I/O: the
 * body's resolved properties are written as direct (denormalized) formatting, so
 * the round-trip is semantic, not byte-for-byte. Emits the main document plus
 * numbering, footnotes/endnotes, comments (+ commentsExtended), per-section
 * headers/footers, charts and media parts; anything not yet serialized is
 * reported as a {@link Loss}.
 *
 * @param flow The interlayer to write back.
 * @returns The encoded `.docx` bytes and the loss report.
 */
export function writeDocx(flow: FlowDoc): WriteResult {
  const losses: Array<Loss> = [];
  const body: Array<string> = [];
  const defaults = flow.styles.defaultRunProperties;
  const nowhere = flow.typesetBy === 'word' && someSizeStatedNowhere(flow);
  const normal = flow.typesetBy === 'word' ? defaultParagraphRun(flow) : undefined;
  const normalFaces =
    normal?.fontFamily !== undefined && !someFaceStatedNowhere(flow)
      ? normal.fontFamily
      : undefined;
  const normalSizePt = nowhere ? undefined : normal?.fontSizePt;
  const styles = writtenStyles(flow, !nowhere, !someFaceStatedNowhere(flow));
  const ofNotes = [...styles.values()].flatMap(({ run }) => (run ? [run] : []));
  const sizeStatedNowhere =
    flow.typesetBy === 'word' &&
    (nowhere ||
      ofNotes.some(
        ({ fontSizePt }) => (fontSizePt ?? DEFAULT_RUN.fontSizePt) !== DEFAULT_RUN.fontSizePt,
      ) ||
      flow.styles.wordTemplate?.run !== undefined ||
      defaults.fontSizePt !== DEFAULT_RUN.fontSizePt ||
      (normalSizePt ?? DEFAULT_RUN.fontSizePt) !== DEFAULT_RUN.fontSizePt);
  const state: WriteState = {
    losses,
    resources: flow.resources,
    mediaParts: [],
    mediaFileByResource: new Map(),
    bookmarkSeq: 0,
    drawingSeq: 0,
    chartParts: [],
    chartSeq: 0,
    ...(flow.charts ? { charts: flow.charts } : {}),
    ...(flow.faceFamilies ? { faceFamilies: flow.faceFamilies } : {}),
    familiesUsed: new Map(),
    ...(flow.faceOutlines ? { faceOutlines: flow.faceOutlines } : {}),
    facesUsed: new Set(),
    zRanks: zRanksOf(flow),
    backs: pictureBacks(flow.body),
    boxesTurn: (flow.compatibilityMode ?? 0) >= 14,
    overlaid: new Set(),
    numbered: flow.numbering !== undefined,
    ...(flow.numbering ? { numbering: flow.numbering } : {}),
    typesetByWord: flow.typesetBy === 'word',
    drawnText:
      flow.typesetBy === 'powerpoint' || flow.typesetBy === 'excel' || flow.markersStand === false,
    typesetByPowerPoint: flow.typesetBy === 'powerpoint',
    onSlides: flow.typesetBy === 'powerpoint' || flow.markersStand === false,
    sizeStatedNowhere,
    rootCsPt: !sizeStatedNowhere
      ? DEFAULT_RUN.fontSizePt
      : flow.styles.wordTemplate?.run !== undefined
        ? 12
        : (defaults.fontSizeCsPt ?? 10),
    facesStated:
      (defaults.fontFamily ?? normalFaces) !== undefined ||
      ofNotes.some(({ fontFamily }) => fontFamily !== undefined),
    normal: {
      ...(normalFaces ? { fontFamily: normalFaces } : {}),
      ...(normalSizePt !== undefined ? { fontSizePt: normalSizePt } : {}),
    },
    template: {
      run: flow.styles.wordTemplate?.run !== undefined,
      paragraph: flow.styles.wordTemplate?.paragraph !== undefined,
    },
    styles,
    normalTable: hasNormalTable(flow),
    tableStyles: new Set(),
    noteMarks: new Set(),
  };
  const docScope = newScope();
  const extraParts: Array<OpcPart> = [];
  const extraPartRels: Array<{ sourcePart: string; relationships: Array<Relationship> }> = [];
  // Header/footer parts referenced by more than one section are emitted once
  // (original relationship id → the document rId reused everywhere).
  const hfCache = new Map<string, string>();

  // §17.6.17 — sections. Each section's sectPr carries its own headers/footers.
  // A mid-document section's sectPr lives in the pPr of its LAST paragraph
  // (body[endIndex-1], the carrier the reader keeps); the final section's
  // sectPr is a direct body child.
  const sections =
    flow.sections.length > 0
      ? flow.sections
      : flow.section
        ? [{ properties: flow.section, endIndex: flow.body.length }]
        : [];
  const sectPrByClosingIndex = new Map<number, string>();
  let finalSectPr = '';
  let before: HeaderFooterRefs | undefined;
  sections.forEach((sec, i) => {
    const refs = emitHeadersFooters(
      flow,
      sec.properties,
      state,
      docScope,
      extraParts,
      extraPartRels,
      hfCache,
      losses,
    );
    const own = ownReferences(
      refs,
      before,
      (sec.properties.titlePg ?? false) === (sections[i - 1]?.properties.titlePg ?? false),
    );
    before = refs;
    // What a Word document states itself is written as it stands.
    const properties =
      flow.typesetBy === 'word' ? sec.properties : onWordsPaper(sec.properties, losses);
    const sp = sectPrXml(properties, own);
    if (i === sections.length - 1) finalSectPr = sp;
    else sectPrByClosingIndex.set(sec.endIndex - 1, sp);
  });

  emitBody(body, flow.body, losses, state, docScope, sectPrByClosingIndex);
  if (finalSectPr) body.push(finalSectPr);

  const bodyXml = body.join('');
  const background = backgroundXml(flow, state, docScope, losses);
  const documentXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:document${rootNamespaces(background + bodyXml)}>` +
    `${background}<w:body>${bodyXml}</w:body>` +
    '</w:document>';

  // §17.9 numbering: re-emit the raw definitions whenever a paragraph carries
  // a list reference (the markers were stripped above — re-read regenerates
  // them). Lives at the fixed word/numbering.xml path the reader expects. A
  // list in a table, a band or a note is one too: looked for in the body's
  // top level alone, a list written in a cell lost its numbers, its markers
  // stripped and nothing to bring them back.
  const usesNumbering = flowUsesNumbering(flow);
  const bulletScope = newScope();
  const numberingPart =
    usesNumbering && flow.numbering
      ? {
          path: NUMBERING_PART,
          data: encoder.encode(numberingXml(flow.numbering, state, bulletScope)),
          contentType: NUMBERING_CONTENT_TYPE,
        }
      : undefined;
  if (numberingPart) {
    if (bulletScope.rels.length > 0) {
      extraPartRels.push({ sourcePart: NUMBERING_PART, relationships: bulletScope.rels });
    }
    docScope.rels.push({
      id: `rId${++docScope.relSeq}`,
      type: REL_NUMBERING,
      target: 'numbering.xml',
      targetMode: 'Internal',
    });
  }

  // §17.11 footnotes / endnotes (WT2): emit the parts + a document relationship
  // whenever the document carries note content.
  emitNotes(
    flow.footnotes,
    flow.footnoteSeparators,
    {
      noteKind: 'footnote',
      partPath: FOOTNOTES_PART,
      rootTag: 'w:footnotes',
      noteTag: 'w:footnote',
      contentType: FOOTNOTES_CONTENT_TYPE,
      relType: REL_FOOTNOTES,
      target: 'footnotes.xml',
    },
    state,
    losses,
    docScope,
    extraParts,
    extraPartRels,
  );
  emitNotes(
    flow.endnotes,
    flow.endnoteSeparators,
    {
      noteKind: 'endnote',
      partPath: ENDNOTES_PART,
      rootTag: 'w:endnotes',
      noteTag: 'w:endnote',
      contentType: ENDNOTES_CONTENT_TYPE,
      relType: REL_ENDNOTES,
      target: 'endnotes.xml',
    },
    state,
    losses,
    docScope,
    extraParts,
    extraPartRels,
  );
  // §17.13.4 review comments → word/comments.xml + a document relationship (CM3),
  // plus commentsExtended.xml for reply threads and resolved flags (CM4).
  const commentParaIds = emitComments(
    flow.comments,
    state,
    losses,
    docScope,
    extraParts,
    extraPartRels,
  );
  emitCommentsExtended(flow.comments, commentParaIds, docScope, extraParts);

  // §17.8.1 — the faces the runs name, embedded where the source carried
  // their outlines and their licence lets them travel.
  const embedded =
    state.faceOutlines && state.faceFamilies
      ? embedFaces(state.facesUsed, state.faceOutlines, state.faceFamilies, losses)
      : undefined;
  for (const name of flow.embeddedFonts?.keys() ?? []) {
    losses.push({
      severity: 'degraded',
      feature: FEATURES.fontsEmbedding,
      detail: `the font "${name}" the document embeds is named and not embedded`,
    });
  }
  if (embedded && embedded.relationships.length > 0) {
    extraPartRels.push({ sourcePart: FONT_TABLE_PART, relationships: [...embedded.relationships] });
  }

  // §17.8.3 — the font table: every family the runs name, with the kind of
  // face it is (§17.8.3.10), so a reader without it substitutes a face of the
  // same kind instead of its default serif.
  const fontTablePart =
    state.familiesUsed.size > 0 || (flow.fontTable?.size ?? 0) > 0
      ? {
          path: FONT_TABLE_PART,
          data: encoder.encode(fontTableXml(state.familiesUsed, embedded?.elements, flow)),
          contentType: FONT_TABLE_CONTENT_TYPE,
        }
      : undefined;
  if (fontTablePart) {
    docScope.rels.push({
      id: `rId${++docScope.relSeq}`,
      type: REL_FONT_TABLE,
      target: 'fontTable.xml',
      targetMode: 'Internal',
    });
  }

  // §17.15.1 — the settings the document is set by, where it states any. Left
  // out, a document with headers for its even pages printed its odd pages'
  // on every page once saved, and one bound along its head was bound along
  // its side.
  const settings = settingsXml(flow, sections, (embedded?.parts.length ?? 0) > 0);
  const settingsPart =
    settings !== undefined
      ? { path: SETTINGS_PART, data: encoder.encode(settings), contentType: SETTINGS_CONTENT_TYPE }
      : undefined;
  if (settingsPart) {
    docScope.rels.push({
      id: `rId${++docScope.relSeq}`,
      type: REL_SETTINGS,
      target: 'settings.xml',
      targetMode: 'Internal',
    });
  }

  // §17.7.5 — what a property stated nowhere is, stated (see `stylesXml`).
  const stylesPart = {
    path: STYLES_PART,
    data: encoder.encode(stylesXml(state, flow)),
    contentType: STYLES_CONTENT_TYPE,
  };
  docScope.rels.push({
    id: `rId${++docScope.relSeq}`,
    type: REL_STYLES,
    target: 'styles.xml',
    targetMode: 'Internal',
  });

  // The theme, where the text goes by its body font: with no `w:rPrDefault`
  // stated (see `StyleSheet.wordTemplate`) and no theme, Word's Aptos.
  const templateFonts = flow.styles.wordTemplate?.run?.fontFamily;
  const themePart =
    templateFonts?.ascii !== undefined && templateFonts.ascii !== WORD_THEME_MINOR_FACE
      ? {
          path: THEME_PART,
          data: encoder.encode(themeXml(templateFonts)),
          contentType: THEME_CONTENT_TYPE,
        }
      : undefined;
  if (themePart) {
    docScope.rels.push({
      id: `rId${++docScope.relSeq}`,
      type: REL_THEME,
      target: 'theme/theme1.xml',
      targetMode: 'Internal',
    });
  }

  const core = corePropertiesXml(flow.info, escapeXml);
  const corePart =
    core !== undefined
      ? {
          path: CORE_PROPERTIES_PART,
          data: encoder.encode(core),
          contentType: CORE_PROPERTIES_CONTENT_TYPE,
        }
      : undefined;

  const partRelationships = [
    ...(docScope.rels.length > 0
      ? [{ sourcePart: 'word/document.xml', relationships: docScope.rels }]
      : []),
    ...extraPartRels,
  ];

  const bytes = buildOpcPackage({
    parts: [
      {
        path: 'word/document.xml',
        data: encoder.encode(documentXml),
        contentType: DOC_CONTENT_TYPE,
      },
      stylesPart,
      ...(numberingPart ? [numberingPart] : []),
      ...(fontTablePart ? [fontTablePart] : []),
      ...(settingsPart ? [settingsPart] : []),
      ...(themePart ? [themePart] : []),
      ...(corePart ? [corePart] : []),
      ...extraParts,
      ...state.chartParts,
      ...state.mediaParts,
      ...(embedded?.parts ?? []),
    ],
    ...((embedded?.parts.length ?? 0) > 0
      ? { defaultsByExtension: { odttf: OBFUSCATED_FONT_CONTENT_TYPE } }
      : {}),
    rootRelationships: [
      {
        id: 'rId1',
        type: REL_OFFICE_DOCUMENT,
        target: 'word/document.xml',
        targetMode: 'Internal',
      },
      ...(corePart
        ? [
            {
              id: 'rId2',
              type: REL_CORE_PROPERTIES,
              target: CORE_PROPERTIES_PART,
              targetMode: 'Internal' as const,
            },
          ]
        : []),
    ],
    ...(partRelationships.length > 0 ? { partRelationships } : {}),
  });

  return { bytes, losses };
}

const CORE_PROPERTIES_PART = 'docProps/core.xml';
const CORE_PROPERTIES_CONTENT_TYPE = 'application/vnd.openxmlformats-package.core-properties+xml';

/** Whether the document's pages have a background (§17.2.1). */
function hasBackground(flow: FlowDoc): boolean {
  return flow.pageBackgroundColorHex !== undefined || flow.pageBackgroundFill !== undefined;
}

/**
 * §17.2.1 `w:background` — the colour the document's pages are filled with, and
 * the gradient or the picture over it, which stands in VML beside the colour.
 */
function backgroundXml(
  flow: FlowDoc,
  state: WriteState,
  scope: PartScope,
  losses: Array<Loss>,
): string {
  if (!hasBackground(flow)) return '';
  const fill = flow.pageBackgroundFill;
  const first = fill?.gradient?.stops[0]?.colorHex;
  const color = flow.pageBackgroundColorHex ?? first ?? 'FFFFFF';
  let inner = '';
  if (fill?.kind === 'gradient' && fill.gradient) {
    inner = vmlGradientXml(fill.gradient);
  } else if (fill?.kind === 'picture') {
    const relId =
      fill.imageResource !== undefined ? mediaRelId(fill.imageResource, state, scope) : undefined;
    if (relId === undefined) {
      losses.push({
        severity: 'dropped',
        feature: FEATURES.images,
        detail: `page background: ${imageRefusal(fill.imageResource, state)}`,
      });
    } else {
      inner = `<v:fill r:id="${relId}" recolor="t" type="${fill.tiled === true ? 'tile' : 'frame'}"/>`;
    }
  }
  if (inner === '') return `<w:background w:color="${color}"/>`;
  return (
    `<w:background w:color="${color}"><v:background id="_x0000_s1025" o:bwmode="white"` +
    ` fillcolor="#${first ?? color}">${inner}</v:background></w:background>`
  );
}

/**
 * §14.1.2.5 `v:fill` — a gradient as VML states it, read back by the rule of
 * {@link officeGradient}: from the shape's own colour to `color2`, which stands
 * at `focus`. Two colours mixed as Office mixes them are named alone; the stops
 * of any other gradient are listed in `colors`, which are mixed evenly. The
 * angle is counted from downwards, against the clock, and is never negative,
 * since that would change the colours round; a slanted one that does not go by
 * the page's proportions says so. A sweep names the point it starts from.
 */
function vmlGradientXml(g: ShapeGradient): string {
  // Its first colour is the shape's own: out to the last one, and back to it.
  const { stops } = g;
  const mixed = g.mix !== undefined && mixesOnCurve(stops);
  const listed = mixed ? [] : drawnGradient(g).stops;
  const colors = mixed
    ? ''
    : ` colors="${listed.map((s) => `${String(Math.round(s.offset * 65536))}f #${s.colorHex}`).join(';')}"`;
  const last = mixed ? stops[1]! : stops[stops.length - 1]!;
  const angle = g.kind === 'radial' ? 0 : Math.round((((90 - (g.angle ?? 0)) % 360) + 360) % 360);
  const from = g.center ?? { x: 0.5, y: 0.5 };
  const point = [from.x, from.y].map((v) => `${String(Math.round(v * 65536))}f`).join(',');
  // §14.2.2.13 — VML's angle goes by the proportions of the page unless it says so.
  const level = g.kind === 'linear' && g.scaled !== true && angle % 90 !== 0;
  return (
    `<v:fill color2="#${last.colorHex}"${angle !== 0 ? ` angle="${String(angle)}"` : ''}${colors}` +
    `${g.kind === 'radial' ? ` focusposition="${point}"` : ''}` +
    ` focus="${String(mixed ? Math.round(last.offset * 100) : 100)}%"` +
    ` type="${g.kind === 'radial' ? 'gradientRadial' : 'gradient'}"` +
    (level ? '><o:fill v:ext="view" type="gradientUnscaled"/></v:fill>' : '/>')
  );
}

/**
 * §17.15.1.78 `w:settings` — the document-wide settings the model carries, in
 * the order CT_Settings declares them: `w:displayBackgroundShape` where the
 * document's pages have a background, `w:embedTrueTypeFonts` and
 * `w:saveSubsetFonts` (§17.15.1.42, .74) where the package embeds its faces,
 * `w:gutterAtTop` (§17.15.1.49), the automatic tab stops' interval
 * `w:defaultTabStop` (§17.15.1.25), `w:evenAndOddHeaders` (§17.15.1.36, which a
 * section carries in the model), and inside `w:compat` §17.15.3.4's
 * `w:doNotExpandShiftReturn`, `w:footnoteLayoutLikeWW8`,
 * `w:adjustLineHeightInTable`, `w:doNotUseHTMLParagraphAutoSpacing` and
 * `w:splitPgBreakAndParaMark` before the version of Word the document is laid
 * out for ([MS-DOCX] `w:compatSetting` `compatibilityMode`), which CT_Compat
 * keeps last.
 *
 * @param flow        The document.
 * @param sections    The sections being written.
 * @param embedsFonts Whether the package embeds fonts — which then stay
 *                    embedded, as subsets, when the document is saved again.
 * @returns The part's XML, or undefined where the document states none.
 */
function settingsXml(
  flow: FlowDoc,
  sections: ReadonlyArray<Section>,
  embedsFonts: boolean,
): string | undefined {
  const parts: Array<string> = [];
  // §17.15.1.28 — the page's background is printed only where this says so.
  if (hasBackground(flow)) parts.push('<w:displayBackgroundShape/>');
  if (embedsFonts) parts.push('<w:embedTrueTypeFonts/><w:saveSubsetFonts/>');
  if (flow.gutterAtTop === true) parts.push('<w:gutterAtTop/>');
  if (flow.defaultTabStopPt !== undefined) {
    parts.push(`<w:defaultTabStop w:val="${String(twips(flow.defaultTabStopPt))}"/>`);
  }
  if (sections.some((sec) => sec.properties.evenAndOddHeaders === true)) {
    parts.push('<w:evenAndOddHeaders/>');
  }
  // §17.11.12/§17.11.4 — the numerals the document's notes print in, which
  // CT_Settings keeps after the drawing grid and before w:compat; and, after
  // them, the ids of the separators the notes part writes (§17.11.11): Word
  // takes a separator from the part only where the settings name it.
  const notePr = (
    tag: 'footnote' | 'endnote',
    format: NumberingFormat | undefined,
    named: boolean,
  ): void => {
    if (format === undefined && !named) return;
    const ids = named ? `<w:${tag} w:id="-1"/><w:${tag} w:id="0"/>` : '';
    parts.push(
      `<w:${tag}Pr>${format !== undefined ? noteNumFmtXml(format) : ''}${ids}</w:${tag}Pr>`,
    );
  };
  notePr(
    'footnote',
    flow.footnoteFormat,
    writesSeparators(flow.footnotes, flow.footnoteSeparators),
  );
  notePr('endnote', flow.endnoteFormat, writesSeparators(flow.endnotes, flow.endnoteSeparators));
  const compat = [
    ...(flow.doNotExpandShiftReturn === true ? ['<w:doNotExpandShiftReturn/>'] : []),
    ...(flow.footnoteLayoutLikeWW8 === true ? ['<w:footnoteLayoutLikeWW8/>'] : []),
    ...(flow.adjustLineHeightInTable === true ? ['<w:adjustLineHeightInTable/>'] : []),
    ...(flow.doNotUseHTMLParagraphAutoSpacing === true
      ? ['<w:doNotUseHTMLParagraphAutoSpacing/>']
      : []),
    ...(flow.splitPgBreakAndParaMark === true ? ['<w:splitPgBreakAndParaMark/>'] : []),
    ...(flow.compatibilityMode !== undefined
      ? [
          '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word"' +
            ` w:val="${String(flow.compatibilityMode)}"/>`,
        ]
      : []),
  ];
  if (compat.length > 0) parts.push(`<w:compat>${compat.join('')}</w:compat>`);
  if (parts.length === 0) return undefined;
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${parts.join('')}</w:settings>`
  );
}

/** What the document's default paragraph style (§17.7.4.17) says of its runs. */
function defaultParagraphRun(flow: FlowDoc): RunProperties | undefined {
  return [...flow.styles.styles.values()].find(
    (style) => style.type === 'paragraph' && style.isDefault,
  )?.runProperties;
}

// §17.3.2.38 — whether a document Word sets has a run or paragraph mark whose
// size no layer states (`fontSizeDefault`, the cascade's root): Word sets it
// in its own 10pt, and the 'word' profile with it. With the package's 11pt
// default stated, form_footnotes.docx's every line came back in 11pt under
// 'word'. Elsewhere such a size is the model's 11pt, which the defaults give.
function someSizeStatedNowhere(flow: FlowDoc): boolean {
  return someWithin(flow, (v) => (v as { fontSizeDefault?: unknown }).fontSizeDefault === true);
}

// Whether a run's text is in a face no layer names: it stands in a style that
// is not based on the default one, whose faces, stated on the package's Normal,
// it would take (tdf108350_noFontdefaults.docx).
function someFaceStatedNowhere(flow: FlowDoc): boolean {
  return someWithin(flow, (v) => {
    const run = v as Partial<Run>;
    return (
      typeof run.text === 'string' &&
      run.text !== '' &&
      run.properties !== undefined &&
      run.properties.fontFamily?.ascii === undefined
    );
  });
}

// Whether anything the package's parts hold — a paragraph, a run, their
// properties — passes the test, asked of each object once.
function someWithin(flow: FlowDoc, test: (v: object) => boolean): boolean {
  const seen = new Set<object>();
  const visit = (v: unknown): boolean => {
    if (typeof v !== 'object' || v === null || ArrayBuffer.isView(v) || seen.has(v)) return false;
    seen.add(v);
    if (test(v)) return true;
    return (v instanceof Map ? [...v.values()] : Object.values(v)).some(visit);
  };
  return [flow.body, flow.headersFooters, flow.footnotes, flow.endnotes, flow.comments].some(visit);
}

/**
 * The paragraph styles the package names, each by its own name and with
 * nothing in it: what a style says is on the paragraphs (see the note at the
 * top). None at all, but where a paragraph asks for §17.3.1.9
 * `w:contextualSpacing`, which goes by whether the paragraph beside it is in
 * the SAME style: with every paragraph in the default one, the last item of a
 * list lost its space from the text under it.
 *
 * …and those of a Word document's notes, with their face and size: LibreOffice
 * sets a note's number by them, whatever the number's own run states, and the
 * copies of fdo68787.docx, fdo77725.docx and tdf123262_textFootnoteSeparators.docx
 * had it in Normal's 12pt over notes of 10.
 *
 * @param flow  The document.
 * @param sizes Whether a style may state a size (see `sizeStatedNowhere`).
 * @param faces Whether it may state faces (see `someFaceStatedNowhere`).
 * @returns Its paragraph styles in use, by the id its paragraphs name them by.
 */
function writtenStyles(
  flow: FlowDoc,
  sizes: boolean,
  faces: boolean,
): ReadonlyMap<string, WrittenStyle> {
  const out = new Map<string, WrittenStyle>();
  type Named = { readonly contextualSpacing?: unknown; readonly styleId?: unknown };
  const ofNotes = new Set<string>();
  if (flow.typesetBy === 'word') {
    for (const notes of [flow.footnotes, flow.endnotes]) {
      for (const block of [...(notes?.values() ?? [])].flat()) {
        const id = block.kind === 'paragraph' ? block.paragraph.properties.styleId : undefined;
        if (id !== undefined) ofNotes.add(id);
      }
    }
  }
  const all = someWithin(flow, (v) => (v as Named).contextualSpacing === true);
  if (!all && ofNotes.size === 0) return out;
  const used = new Set(ofNotes);
  someWithin(flow, (v) => {
    const { styleId } = v as Named;
    if (all && typeof styleId === 'string') used.add(styleId);
    return false;
  });
  // The two the package has of its own (see `stylesXml`).
  const ids = new Set(['Normal', 'TableNormal']);
  const names = new Set(['normal', 'normal table']);
  for (const id of used) {
    const style = flow.styles.styles.get(id);
    if (style?.type !== 'paragraph') continue;
    if (style.isDefault) {
      out.set(id, { id: 'Normal', name: 'Normal' });
      continue;
    }
    let own = id;
    while (ids.has(own)) own += '_';
    let name = style.name ?? own;
    while (names.has(name.toLowerCase())) name += '_';
    ids.add(own);
    names.add(name.toLowerCase());
    const { fontFamily, fontSizePt } = ofNotes.has(id) ? styleRun(flow, id) : {};
    const run = {
      ...(faces && fontFamily ? { fontFamily } : {}),
      ...(sizes && fontSizePt !== undefined ? { fontSizePt } : {}),
    };
    out.set(id, { id: own, name, ...(Object.keys(run).length > 0 ? { run } : {}) });
  }
  return out;
}

/** The face and size a paragraph style gives, by itself or by those it is based on (§17.7.4.3). */
function styleRun(flow: FlowDoc, id: string): { fontFamily?: FontFamilyMap; fontSizePt?: Pt } {
  const chain: Array<RunProperties> = [];
  const seen = new Set<string>();
  for (let at: string | undefined = id; at !== undefined && !seen.has(at); ) {
    seen.add(at);
    const style = flow.styles.styles.get(at);
    if (style?.runProperties) chain.unshift(style.runProperties);
    at = style?.basedOn;
  }
  const fontFamily = chain.reduce<FontFamilyMap>((map, run) => ({ ...map, ...run.fontFamily }), {});
  const fontSizePt = chain.reduce<Pt | undefined>((pt, run) => run.fontSizePt ?? pt, undefined);
  return {
    ...(Object.keys(fontFamily).length > 0 ? { fontFamily } : {}),
    ...(fontSizePt !== undefined ? { fontSizePt } : {}),
  };
}

// §17.7.4.17 — Word's built-in "Normal Table", as Word writes it into every
// package: the margins the layout gives a cell nothing else sets (108 twips
// left and right, none top and bottom). Word knows the style by its name and
// takes these values from it whatever the file says, so the name is what
// counts (see foldTableStyleChain).
const NORMAL_TABLE_MARGINS =
  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>';
const NORMAL_TABLE_STYLE =
  '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
  '<w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>' +
  `<w:tblPr><w:tblInd w:w="0" w:type="dxa"/>${NORMAL_TABLE_MARGINS}</w:tblPr></w:style>`;

/**
 * The table styles written beside "Normal Table", each with the name it has:
 *
 * - "Table Apart" is for a table to stand apart from the one before
 *   (`standsApart`), and is as Normal Table, or empty where there is none.
 * - "Table Inset" is for one that Word keeps within the column in a document of
 *   Word 2010 and earlier (`legacyOutdent`), where Normal Table's stand out of
 *   it. It states no indent, which is what tells the two apart, and the second
 *   is for such a table that has to stand apart too.
 */
const WRITTEN_TABLE_STYLES = {
  TableApart: 'Table Apart',
  TableInset: 'Table Inset',
  TableInsetApart: 'Table Inset Apart',
} as const;
type WrittenTableStyle = keyof typeof WRITTEN_TABLE_STYLES;

const writtenTableStyleXml = (id: WrittenTableStyle, asNormal: boolean): string =>
  `<w:style w:type="table" w:customStyle="1" w:styleId="${id}">` +
  `<w:name w:val="${WRITTEN_TABLE_STYLES[id]}"/><w:uiPriority w:val="99"/>` +
  (asNormal && id === 'TableApart'
    ? `<w:tblPr><w:tblInd w:w="0" w:type="dxa"/>${NORMAL_TABLE_MARGINS}</w:tblPr>`
    : '') +
  '</w:style>';

/**
 * Whether the package gets Word's "Normal Table": not where every table of the
 * document stays within the column (`legacyOutdent`), as in a package that has
 * no such style.
 */
function hasNormalTable(flow: FlowDoc): boolean {
  const tables = (stays: boolean) => (v: object) => {
    const { rows, grid, properties } = v as Partial<Table>;
    return (
      Array.isArray(rows) && Array.isArray(grid) && (properties?.legacyOutdent === false) === stays
    );
  };
  return someWithin(flow, tables(false)) || !someWithin(flow, tables(true));
}

/**
 * §17.7.2 `w:styles` — what a property the document states nowhere IS: the
 * values the model resolves an empty sheet to (`DEFAULT_RUN`, `DEFAULT_PARA`
 * — the very values a run or paragraph is written without), as §17.7.5
 * `w:docDefaults`, under a default paragraph style (§17.7.4.17) that states the
 * document's own face and size.
 *
 * A package with no styles part leaves them to its reader, and Word fills
 * them from its own template's Normal: 8pt after every paragraph, lines 1.08
 * apart, runs in 12pt — so every paragraph of a reconstruction stood 8pt
 * further down than its page set it, and a run of the model's own 11pt, which
 * states no size, was set in 12.
 *
 * …and the default table style (§17.7.4.17), Word's "Normal Table": a table
 * whose cell margins nothing states is laid out 108 twips in from each side
 * and none from the top and bottom, which is that style's, and the writer
 * names no style on a table. With no default table style in the package,
 * Word for Mac set such a table's text against its left rule, 0.48pt in from
 * it where the model and Word's own documents put it 5.4pt in.
 */
function stylesXml(
  state: Pick<
    WriteState,
    | 'sizeStatedNowhere'
    | 'rootCsPt'
    | 'normal'
    | 'template'
    | 'styles'
    | 'normalTable'
    | 'tableStyles'
    | 'noteMarks'
  >,
  flow: FlowDoc,
): string {
  const defaults = flow.styles.defaultRunProperties;
  const size = Math.round(DEFAULT_RUN.fontSizePt * 2);
  // …except the size, where the document's own runs state theirs nowhere: Word
  // sets those in its own 10pt (§17.3.2.38), which a size here states away.
  // And the 10pt is Word's under a `w:rPrDefault` alone, an empty one too:
  // where the package has none it sets them in its template's 12pt, so only a
  // document whose own package has none is written without (our probe dn). The
  // same holds of the paragraph half, whose template's spacing is 8pt after.
  const own = defaults.fontSizePt;
  const sizes = !state.sizeStatedNowhere
    ? `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`
    : (own !== undefined ? `<w:sz w:val="${String(Math.round(own * 2))}"/>` : '') +
      (state.rootCsPt !== 10 ? `<w:szCs w:val="${String(Math.round(state.rootCsPt * 2))}"/>` : '');
  // The faces the document's own defaults name: what no run states them for —
  // a list's number, a line's, a note's mark — is set in.
  const faces = defaults.fontFamily ? rawRFontsXml(defaults.fontFamily) : '';
  const rPrDefault = state.template.run
    ? ''
    : `<w:rPrDefault><w:rPr>${faces}${sizes}${langXml(defaults)}</w:rPr></w:rPrDefault>`;
  // §17.3.2.20 — the language: the defaults', the default paragraph style's, or
  // the one the document is said to be in, a PDF's too, where neither has any.
  const normal = defaultParagraphRun(flow);
  const said = LANGUAGE_TAG.test(flow.language ?? '') ? { lang: flow.language! } : {};
  const lang = langXml(defaults) !== '' ? '' : langXml(normal ?? {}) || langXml(said);
  const ofNormal = styleRunXml(state.normal) + lang;
  const normalRun = ofNormal !== '' ? `<w:rPr>${ofNormal}</w:rPr>` : '';
  const widowControl = DEFAULT_PARA.widowControl
    ? '<w:widowControl/>'
    : '<w:widowControl w:val="0"/>';
  const spacing =
    `<w:spacing w:before="${twips(DEFAULT_PARA.spacingBefore)}"` +
    ` w:after="${twips(DEFAULT_PARA.spacingAfter)}"` +
    ` w:line="${twips(DEFAULT_PARA.spacingLine)}" w:lineRule="${DEFAULT_PARA.spacingLineRule}"/>`;
  const pPrDefault = state.template.paragraph
    ? ''
    : `<w:pPrDefault><w:pPr>${widowControl}${spacing}</w:pPr></w:pPrDefault>`;
  const named = [...state.styles.values()]
    .filter((style) => style.id !== 'Normal')
    .map(
      ({ id, name, run }) =>
        `<w:style w:type="paragraph" w:styleId="${escapeAttr(id)}">` +
        `<w:name w:val="${escapeAttr(name)}"/><w:basedOn w:val="Normal"/>` +
        `${run ? `<w:rPr>${styleRunXml(run)}</w:rPr>` : ''}</w:style>`,
    )
    .join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults>' +
    rPrDefault +
    pPrDefault +
    '</w:docDefaults>' +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${normalRun}</w:style>` +
    named +
    [...state.noteMarks].map(noteMarkStyleXml).join('') +
    lineNumberStyleXml(flow) +
    (state.normalTable ? NORMAL_TABLE_STYLE : '') +
    [...state.tableStyles].map((id) => writtenTableStyleXml(id, state.normalTable)).join('') +
    '</w:styles>'
  );
}

/** Word's built-in character styles of a note's number, in the text and in the note. */
const NOTE_MARK_STYLES = {
  footnote: { id: 'FootnoteReference', name: 'footnote reference' },
  endnote: { id: 'EndnoteReference', name: 'endnote reference' },
} as const;

/** One of them as the package states it: raised, and nothing more. */
function noteMarkStyleXml(kind: 'footnote' | 'endnote'): string {
  const { id, name } = NOTE_MARK_STYLES[kind];
  return (
    `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${name}"/>` +
    '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
  );
}

/** §17.7.5.1 — the face and size a written paragraph style states. */
function styleRunXml(run: Pick<RunProperties, 'fontFamily' | 'fontSizePt'>): string {
  return (
    (run.fontFamily ? rawRFontsXml(run.fontFamily) : '') +
    (run.fontSizePt !== undefined
      ? `<w:sz w:val="${String(Math.round(run.fontSizePt * 2))}"/>`
      : '')
  );
}

/** §22.9.2.6 ST_Lang — a language tag, as a PDF's `/Lang` need not be one. */
const LANGUAGE_TAG = /^[a-z]{2,3}(?:-[a-z0-9]{2,8}){0,3}$/iu;

/**
 * §17.6.8 — Word prints the numbers beside a section's lines in its built-in
 * "line number" character style: written with what the model resolved it to.
 */
function lineNumberStyleXml(flow: FlowDoc): string {
  const run = [...flow.sections.map((s) => s.properties), flow.section]
    .map((p) => p?.lineNumbering?.runProperties)
    .find((r) => r !== undefined);
  if (!run) return '';
  // (`w14:ligatures` is not of this part's namespaces, nor of a digit's.)
  const { ligatures: _ligatures, ...plain } = run;
  return (
    '<w:style w:type="character" w:styleId="LineNumber"><w:name w:val="line number"/>' +
    `${rawRunPrXml(plain)}</w:style>`
  );
}

// §17.8.3.9 CT_Font — family (§17.8.3.10) before pitch (§17.8.3.13), and the
// embedded faces (§17.8.3.3–6) after both: the schema's order.
function fontTableXml(
  families: ReadonlyMap<string, FaceFamily>,
  embeds: ReadonlyMap<string, string> | undefined,
  flow: FlowDoc,
): string {
  // What a Word document's own table says of its fonts (§17.8.3): Word chooses
  // a face by it for a font it does not have, and a copy without one was set
  // in another.
  const names = flow.fontTable ? fontNames(flow) : new Map<string, string>();
  const own = [...(flow.fontTable ?? [])].filter(([key]) => !families.has(key));
  const listed = own.map(([key, { altName, charset, family }]) => {
    const said =
      (altName !== undefined ? `<w:altName w:val="${escapeAttr(altName)}"/>` : '') +
      (charset !== undefined && /^[0-9A-F]{1,2}$/u.test(charset)
        ? `<w:charset w:val="${charset}"/>`
        : '') +
      (family !== undefined && FONT_FAMILIES.has(family) ? `<w:family w:val="${family}"/>` : '');
    return `<w:font w:name="${escapeAttr(names.get(key) ?? key)}">${said}</w:font>`;
  });
  const fonts = [...families.values()]
    .map(
      (f) =>
        `<w:font w:name="${escapeAttr(f.family)}"><w:family w:val="${f.generic}"/>` +
        `<w:pitch w:val="${f.generic === 'modern' ? 'fixed' : 'variable'}"/>` +
        `${embeds?.get(f.family) ?? ''}</w:font>`,
    )
    .join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
    ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${fonts}${listed.join('')}</w:fonts>`
  );
}

/** §17.18.30 ST_FontFamily. */
const FONT_FAMILIES = new Set(['auto', 'decorative', 'modern', 'roman', 'script', 'swiss']);

/** The fonts the document's runs name, as they spell them, by their names in lower case. */
function fontNames(flow: FlowDoc): Map<string, string> {
  const names = new Map<string, string>();
  const add = (name: unknown): void => {
    if (typeof name === 'string' && name !== '') names.set(name.toLowerCase(), name);
  };
  const { defaultRunProperties, wordTemplate } = flow.styles;
  const levels = [...(flow.numbering?.abstractNums.values() ?? [])].flatMap((a) => [
    ...a.levels.values(),
  ]);
  for (const fonts of [
    defaultRunProperties.fontFamily,
    wordTemplate?.run?.fontFamily,
    ...levels.map((level) => level.runProperties.fontFamily),
  ]) {
    for (const name of Object.values(fonts ?? {})) add(name);
  }
  someWithin(flow, (v) => {
    const { ascii, hAnsi, eastAsia, cs, symbolFont } = v as Record<string, unknown>;
    for (const name of [ascii, hAnsi, eastAsia, cs, symbolFont]) add(name);
    return false;
  });
  return names;
}

/**
 * §20.4.2.16 — the outline of a drawing the text hugs, which the schema asks for:
 * the one it states, or its extent.
 */
function wrapPolygonXml(float: FloatAnchor): string {
  const box: NonNullable<FloatAnchor['wrapPolygon']> = [
    [0, 0],
    [0, 21600],
    [21600, 21600],
    [21600, 0],
    [0, 0],
  ];
  const points = (float.wrapPolygon ?? box).map(
    ([x, y], i) =>
      `<wp:${i === 0 ? 'start' : 'lineTo'} x="${String(Math.round(x))}" y="${String(Math.round(y))}"/>`,
  );
  return `<wp:wrapPolygon edited="0">${points.join('')}</wp:wrapPolygon>`;
}

/**
 * §20.4.2.3 `relativeHeight` — a float's z-order, written the way Word writes
 * it: a rank over every z-order the document states, counted up from Word's
 * own floor.
 *
 * The model's z-order is an ORDER, and may be any number. Written as it stood,
 * a PDF's first two marks got 0 and 1 — which Word, and LibreOffice after it,
 * read as "above everything": an "APPROVED" stamp's blue box came back over
 * its own lettering. A tagged reading counts up from minus a million, and a
 * negative number is not a value the attribute admits at all.
 */
function relativeHeight(zOrder: number | undefined, state: WriteState): number {
  const rank = zOrder !== undefined ? state.zRanks.get(zOrder) : undefined;
  // A float that states no order stands over those that do, in document order.
  const at = rank ?? state.zRanks.size + ++state.drawingSeq;
  const step = Math.max(1, Math.min(Z_STEP, Math.floor((Z_CEILING - Z_FLOOR) / Z_ROOM)));
  return Math.min(Z_FLOOR + at * step, Z_CEILING);
}

/** Word's first float, and the highest value §20.4.2.3 lets a float take. */
const Z_FLOOR = 0xf000000;
const Z_CEILING = 0x1dffffff;
/** …and the step Word counts up in, while there is room for it. */
const Z_STEP = 1024;
const Z_ROOM = 1 << 17;

/** Every z-order the document's floats state, and each one's rank among them. */
function zRanksOf(flow: FlowDoc): Map<number, number> {
  const seen = new Set<number>();
  const visit = (blocks: ReadonlyArray<BodyElement>): void => {
    for (const el of blocks) {
      const z =
        el.kind === 'image'
          ? el.image.float?.zOrder
          : el.kind === 'shape'
            ? el.shape.float?.zOrder
            : el.kind === 'chart'
              ? el.chart.float?.zOrder
              : undefined;
      if (z !== undefined && Number.isFinite(z)) seen.add(z);
      if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) visit(cell.content);
        visit(el.table.overlay?.drawings ?? []);
      }
    }
  };
  visit(flow.body);
  for (const band of flow.headersFooters?.values() ?? []) visit(band);
  for (const note of flow.footnotes?.values() ?? []) visit(note);
  for (const note of flow.endnotes?.values() ?? []) visit(note);
  return new Map([...seen].sort((a, b) => a - b).map((z, i) => [z, i] as const));
}

/** What stands behind a picture of a slide: its ground, the line round it and its shadow. */
type PictureBack = ShapeBlock & Required<Pick<ShapeBlock, 'behindPicture'>>;

/**
 * The pictures with a shape behind them, which comes right before each. The two
 * are one `pic:pic` in Word, as they were one picture on the slide; written as
 * two drawings, LibreOffice laid the ground of some over the picture (60810.pptx).
 */
function pictureBacks(
  blocks: ReadonlyArray<BodyElement>,
): Map<ImageBlock | ShapeBlock, PictureBack> {
  const backs = new Map<ImageBlock | ShapeBlock, PictureBack>();
  for (const [i, el] of blocks.entries()) {
    const before = blocks[i - 1];
    if (el.kind !== 'image' || before?.kind !== 'shape') continue;
    const { behindPicture } = before.shape;
    if (behindPicture && behindPicture.resource === el.image.resource) {
      const back = { ...before.shape, behindPicture };
      backs.set(el.image, back).set(before.shape, back);
    }
  }
  return backs;
}

/** Whether a shape is what stands behind a picture, and is written with it. */
function isWrittenWithPicture(shape: ShapeBlock, state: WriteState): boolean {
  return shape.behindPicture !== undefined && state.backs.has(shape);
}

interface NoteConfig {
  readonly noteKind: 'footnote' | 'endnote';
  readonly partPath: string;
  readonly rootTag: string;
  readonly noteTag: string;
  readonly contentType: string;
  readonly relType: string;
  readonly target: string;
}

/**
 * §17.11.11 — whether a notes part writes the document's own separators (and
 * the settings name them): where it has notes and the document states them.
 *
 * @param notes      The notes by id.
 * @param separators The separator paragraphs by kind.
 * @returns Whether both kinds are written.
 */
function writesSeparators(
  notes: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  separators: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>> | undefined,
): boolean {
  return (
    notes !== undefined &&
    notes.size > 0 &&
    separators?.get('separator') !== undefined &&
    separators.get('continuationSeparator') !== undefined
  );
}

// §17.11 — emit a footnotes.xml / endnotes.xml part from the note content by id,
// opened with the separator and continuation separator Word expects: the
// document's own paragraphs where it states them (which the settings then
// name), else a bare stub of each (the reader skips those on re-read). A note's
// blocks go through emitBlock with a scope flagged so its number-mark run emits
// w:footnoteRef / w:endnoteRef.
function emitNotes(
  notes: ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined,
  separators: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>> | undefined,
  cfg: NoteConfig,
  state: WriteState,
  losses: Array<Loss>,
  docScope: PartScope,
  extraParts: Array<OpcPart>,
  extraPartRels: Array<{ sourcePart: string; relationships: Array<Relationship> }>,
): void {
  if (!notes || notes.size === 0) return;
  const scope = newScope();
  scope.noteKind = cfg.noteKind;
  const own = writesSeparators(notes, separators);
  const special = (type: NoteSeparatorKind, id: number): string => {
    const inner: Array<string> = [];
    const content = own ? separators?.get(type) : undefined;
    if (content) emitBlocks(inner, content, losses, state, scope);
    const body = inner.join('') || `<w:p><w:r><w:${type}/></w:r></w:p>`;
    return `<${cfg.noteTag} w:type="${type}" w:id="${id}">${body}</${cfg.noteTag}>`;
  };
  const noteXmls: Array<string> = [];
  for (const [id, content] of notes) {
    const inner: Array<string> = [];
    emitBlocks(inner, content, losses, state, scope);
    noteXmls.push(
      `<${cfg.noteTag} w:id="${escapeAttr(id)}">${inner.join('') || '<w:p/>'}</${cfg.noteTag}>`,
    );
  }
  const notesXml = noteXmls.join('');
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<${cfg.rootTag}${rootNamespaces(notesXml)}>` +
    special('separator', -1) +
    special('continuationSeparator', 0) +
    notesXml +
    `</${cfg.rootTag}>`;
  extraParts.push({ path: cfg.partPath, data: encoder.encode(xml), contentType: cfg.contentType });
  if (scope.rels.length > 0) {
    extraPartRels.push({ sourcePart: cfg.partPath, relationships: scope.rels });
  }
  docScope.rels.push({
    id: `rId${++docScope.relSeq}`,
    type: cfg.relType,
    target: cfg.target,
    targetMode: 'Internal',
  });
}

// A deterministic 8-hex w14:paraId for a comment id (FNV-1a). Threads link by
// these ids, so only their internal consistency matters — not the originals.
function paraIdFor(commentId: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < commentId.length; i++) {
    h ^= commentId.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0 || 1).toString(16).toUpperCase().padStart(8, '0');
}

// Stamp a w14:paraId onto a single paragraph's opening tag (paragraphXml always
// emits a bare `<w:p>`); leaves any other shape untouched.
const PARA_OPEN = '<w:p>';
function injectParaId(paragraphXmlString: string, paraId: string): string {
  return paragraphXmlString.startsWith(PARA_OPEN)
    ? `<w:p w14:paraId="${paraId}">` + paragraphXmlString.slice(PARA_OPEN.length)
    : paragraphXmlString;
}

// §17.13.4 — emit word/comments.xml from the comments by id. Unlike notes a
// comment carries author/date/initials attributes (and has no separator stubs);
// the body's commentReference runs (emitted inline) point back by id (CM3). Each
// comment's last paragraph gets a w14:paraId so commentsExtended can thread it
// (CM4); the assigned ids are returned for emitCommentsExtended.
function emitComments(
  comments: ReadonlyMap<string, Comment> | undefined,
  state: WriteState,
  losses: Array<Loss>,
  docScope: PartScope,
  extraParts: Array<OpcPart>,
  extraPartRels: Array<{ sourcePart: string; relationships: Array<Relationship> }>,
): Map<string, string> {
  const paraIds = new Map<string, string>();
  if (!comments || comments.size === 0) return paraIds;
  const scope = newScope();
  const commentXmls: Array<string> = [];
  for (const [id, c] of comments) {
    let lastParaIdx = -1;
    for (let i = 0; i < c.content.length; i++) {
      if (c.content[i]!.kind === 'paragraph') lastParaIdx = i;
    }
    const paraId = lastParaIdx >= 0 ? paraIdFor(id) : undefined;
    const inner: Array<string> = [];
    for (let i = 0; i < c.content.length; i++) {
      if (i === lastParaIdx && paraId !== undefined) {
        const buf: Array<string> = [];
        emitBlock(buf, c.content[i]!, losses, state, scope);
        inner.push(injectParaId(buf.join(''), paraId));
      } else {
        emitBlock(inner, c.content[i]!, losses, state, scope);
      }
    }
    if (paraId !== undefined) paraIds.set(id, paraId);
    const attrs =
      `w:id="${escapeAttr(id)}"` +
      (c.author !== undefined ? ` w:author="${escapeAttr(c.author)}"` : '') +
      (c.date !== undefined ? ` w:date="${escapeAttr(c.date)}"` : '') +
      (c.initials !== undefined ? ` w:initials="${escapeAttr(c.initials)}"` : '');
    commentXmls.push(`<w:comment ${attrs}>${inner.join('') || '<w:p/>'}</w:comment>`);
  }
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
    ` xmlns:w14="${W14_NS}">` +
    commentXmls.join('') +
    '</w:comments>';
  extraParts.push({
    path: COMMENTS_PART,
    data: encoder.encode(xml),
    contentType: COMMENTS_CONTENT_TYPE,
  });
  if (scope.rels.length > 0) {
    extraPartRels.push({ sourcePart: COMMENTS_PART, relationships: scope.rels });
  }
  docScope.rels.push({
    id: `rId${++docScope.relSeq}`,
    type: REL_COMMENTS,
    target: 'comments.xml',
    targetMode: 'Internal',
  });
  return paraIds;
}

// §commentsEx (w15) — emit word/commentsExtended.xml linking replies to parents
// (paraIdParent) and flagging resolved threads (done), keyed by the paraIds
// emitComments stamped (CM4). Emitted only when there is thread info to carry.
function emitCommentsExtended(
  comments: ReadonlyMap<string, Comment> | undefined,
  paraIds: Map<string, string>,
  docScope: PartScope,
  extraParts: Array<OpcPart>,
): void {
  if (!comments || paraIds.size === 0) return;
  const hasThreadInfo = [...comments].some(
    ([id, c]) =>
      paraIds.has(id) && ((c.parentId !== undefined && paraIds.has(c.parentId)) || c.done === true),
  );
  if (!hasThreadInfo) return;
  const rows: Array<string> = [];
  for (const [id, c] of comments) {
    const pid = paraIds.get(id);
    if (pid === undefined) continue;
    const parentPid = c.parentId !== undefined ? paraIds.get(c.parentId) : undefined;
    rows.push(
      `<w15:commentEx w15:paraId="${pid}"` +
        (parentPid !== undefined ? ` w15:paraIdParent="${parentPid}"` : '') +
        ` w15:done="${c.done === true ? '1' : '0'}"/>`,
    );
  }
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w15:commentsEx xmlns:w15="${W15_NS}">` +
    rows.join('') +
    '</w15:commentsEx>';
  extraParts.push({
    path: COMMENTS_EXTENDED_PART,
    data: encoder.encode(xml),
    contentType: COMMENTS_EXTENDED_CONTENT_TYPE,
  });
  docScope.rels.push({
    id: `rId${++docScope.relSeq}`,
    type: REL_COMMENTS_EXTENDED,
    target: 'commentsExtended.xml',
    targetMode: 'Internal',
  });
}

interface HeaderFooterRefs {
  readonly headers: Array<{ type: string; relId: string }>;
  readonly footers: Array<{ type: string; relId: string }>;
}

// §17.10.5 — a section that names no band of a type takes the one the section
// before it has, and Word writes a band two sections share so: named on the
// first only. Named again, the same part is a band of its own to Word, which
// counts its list items on from the first's: F16's second section printed
// 8–13 where Word's own file prints its first section's 1, 4, 5, 6, 7 again.
// A section left naming no band takes the first-page choice of the one before
// it too (`withInheritedBands` in the reader), so one whose own differs keeps
// its references.
function ownReferences(
  refs: HeaderFooterRefs,
  before: HeaderFooterRefs | undefined,
  sameTitlePg: boolean,
): HeaderFooterRefs {
  if (!before) return refs;
  const shared = (
    ref: { type: string; relId: string },
    prev: ReadonlyArray<{ type: string; relId: string }>,
  ): boolean => prev.some((p) => p.type === ref.type && p.relId === ref.relId);
  const headers = refs.headers.filter((h) => !shared(h, before.headers));
  const footers = refs.footers.filter((f) => !shared(f, before.footers));
  if (headers.length === 0 && footers.length === 0 && !sameTitlePg) return refs;
  return { headers, footers };
}

// Emit the header/footer parts the section references, returning the sectPr
// references. Each part is parsed back at the fixed path the reader resolves
// via the document relationship; images inside it use the part's own scope.
function emitHeadersFooters(
  flow: FlowDoc,
  section: SectionProperties | undefined,
  state: WriteState,
  docScope: PartScope,
  extraParts: Array<OpcPart>,
  extraPartRels: Array<{ sourcePart: string; relationships: Array<Relationship> }>,
  // Original relationship id → emitted document rId, so a header/footer part
  // shared by several sections is emitted once.
  hfCache: Map<string, string>,
  losses: Array<Loss>,
): HeaderFooterRefs {
  const refs: HeaderFooterRefs = { headers: [], footers: [] };
  if (!section || !flow.headersFooters) return refs;

  const emitOne = (
    kind: 'header' | 'footer',
    relationshipId: string,
    type: string,
  ): string | undefined => {
    const cached = hfCache.get(relationshipId);
    if (cached !== undefined) return cached;
    const content = flow.headersFooters!.get(relationshipId);
    if (!content) return undefined;
    const n = extraParts.filter((p) => p.path.includes(`/${kind}`)).length + 1;
    const path = `word/${kind}${n}.xml`;
    const root = kind === 'header' ? 'w:hdr' : 'w:ftr';
    const scope = newScope();
    const { pageSize, margins } = section;
    if (pageSize && margins) scope.columnPt = pageSize.width - margins.left - margins.right;
    const inner: Array<string> = [];
    emitBlocks(inner, content, losses, state, scope);
    const bandXml = inner.join('');
    const xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<${root}${rootNamespaces(bandXml)}>${bandXml}</${root}>`;
    extraParts.push({
      path,
      data: encoder.encode(xml),
      contentType: kind === 'header' ? HEADER_CONTENT_TYPE : FOOTER_CONTENT_TYPE,
    });
    if (scope.rels.length > 0) extraPartRels.push({ sourcePart: path, relationships: scope.rels });
    const relId = `rId${++docScope.relSeq}`;
    docScope.rels.push({
      id: relId,
      type: kind === 'header' ? REL_HEADER : REL_FOOTER,
      target: `${kind}${n}.xml`,
      targetMode: 'Internal',
    });
    hfCache.set(relationshipId, relId);
    return relId;
  };

  for (const h of section.headers) {
    const relId = emitOne('header', h.relationshipId, h.type);
    if (relId) refs.headers.push({ type: h.type, relId });
  }
  for (const f of section.footers) {
    const relId = emitOne('footer', f.relationshipId, f.type);
    if (relId) refs.footers.push({ type: f.type, relId });
  }
  return refs;
}

/**
 * The {@link DocumentWriter} registration for `.docx`: its id, the medium it
 * consumes (`flow`), the feature set it supports, and the {@link writeDocx}
 * entry point.
 */
export const docxWriter: DocumentWriter<FlowDoc> = {
  id: 'docx',
  consumes: 'flow',
  supports: new Set([FEATURES.text, FEATURES.fontsEmbedding]),
  write: (doc) => writeDocx(doc),
};

/**
 * The document body, with consecutive floating drawings gathered into one
 * carrier paragraph.
 *
 * §20.4.2.3 — a floating drawing is placed by its anchor and not by where its
 * paragraph lands, so the paragraph is only somewhere for the anchor to hang
 * from. Given one paragraph EACH, a page of placed artwork is that many
 * paragraphs of flow: 160F-2019.pdf's one-page form is 355 drawings, and Word
 * ran it to sixteen pages of empty lines with the artwork anchored to them.
 * Gathered, the page costs one paragraph however much is placed on it.
 *
 * A block that closes a section keeps its own paragraph — the section break
 * rides that paragraph's properties, and it must be the last one in the
 * section. Drawings lifted out of the paragraph after them go back into it
 * (see {@link drawingsHungOff}) and need no carrier.
 */
function emitBody(
  out: Array<string>,
  blocks: ReadonlyArray<BodyElement>,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
  sectPrByClosingIndex: ReadonlyMap<number, string>,
): void {
  const hung = drawingsHungOff(blocks, state.typesetByWord, sectPrByClosingIndex);
  const lifted = new Set([...hung.values()].flat());
  let carried: Array<string> = [];
  // The paragraph the drawings are anchored in is the first one's own: a mark
  // the page drew where it stands comes with a carrier that takes no room, and
  // written bare the carrier took the reader's default line — a blank line in
  // the flow for every run of rules and fills an invoice draws.
  let carrier: ParagraphProperties | undefined;
  const flush = (): void => {
    if (carried.length > 0)
      out.push(`<w:p>${pPrWithSect(carrier ?? {}, state)}${carried.join('')}</w:p>`);
    carried = [];
    carrier = undefined;
  };
  blocks.forEach((el, idx) => {
    if (lifted.has(idx)) return;
    const closing = sectPrByClosingIndex.get(idx);
    // A floating table hangs off the paragraph after it, and stands on the page
    // that one opens. A slide's belongs to the page before: bug62513.pptx's
    // accounts came out on the slide after their own. It gets a paragraph there.
    const above = blocks[idx - 1];
    if (
      !state.typesetByWord &&
      el.kind === 'paragraph' &&
      el.paragraph.properties.pageBreakBefore === true &&
      above?.kind === 'table' &&
      above.table.properties.float
    ) {
      out.push(POINT_HIGH_PARAGRAPH);
    }
    const anchored =
      closing === undefined ? floatingDrawingRun(el, losses, state, scope) : undefined;
    if (anchored !== undefined) {
      carrier ??=
        el.kind === 'image'
          ? el.image.paragraphProperties
          : el.kind === 'shape'
            ? el.shape.paragraphProperties
            : undefined;
      carried.push(anchored);
      return;
    }
    flush();
    emitBlock(
      out,
      el,
      losses,
      state,
      scope,
      closing,
      hungRuns(blocks, hung.get(idx), losses, state, scope),
    );
  });
  flush();
}

/**
 * A sequence of blocks that is not the body — a cell's, a header's, a note's,
 * a text box's — each block a paragraph of its own, except the drawings that
 * go back into the paragraph after them (see {@link drawingsHungOff}).
 */
function emitBlocks(
  out: Array<string>,
  blocks: ReadonlyArray<BodyElement>,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): void {
  const hung = drawingsHungOff(blocks, state.typesetByWord);
  const lifted = new Set([...hung.values()].flat());
  blocks.forEach((el, idx) => {
    if (lifted.has(idx)) return;
    emitBlock(
      out,
      el,
      losses,
      state,
      scope,
      undefined,
      hungRuns(blocks, hung.get(idx), losses, state, scope),
    );
  });
}

const NO_SECTION_BREAKS: ReadonlyMap<number, string> = new Map();

/**
 * §20.4.2.3 — the anchored drawings that go back into the paragraph after
 * them, by that paragraph's index.
 *
 * A Word document anchors a drawing IN a paragraph, and both Word readers lift
 * it out and set it just ahead of that paragraph, stating no paragraph
 * properties of its own (the docx reader's `parseBodyElements`, the .doc
 * reader's paragraph blocks); the layout hangs it off the paragraph it meets
 * next. Written in a paragraph of its own instead, the drawing brought a line
 * with it: to Word, and to the reader, that paragraph is one more empty line.
 * F10-word-images.doc anchors its JPEG in the paragraph that wraps it, and
 * after a trip through .docx the paragraph began a line under the picture —
 * one line fewer beside it, and both tables a row lower.
 *
 * A drawing that comes with a paragraph of its own keeps it: the PDF
 * reconstruction states one that takes no room (FLOAT_CARRIER), and that is
 * where its marks hang. A paragraph that opens a page (§17.3.1.23) takes the
 * drawings before it only in a document set as Word sets it, whose drawings
 * all belong to the paragraph after them — the layout carries them to that
 * paragraph's page. Anywhere else what comes before such a paragraph stands
 * on the page before: a slide's shapes follow the paragraph that opens their
 * slide, ahead of the one that opens the next. Written in a carrier of their
 * own, a Word document's drawings anchored in a paragraph that opens a page
 * were anchored in a paragraph on the page before, and drawn there.
 *
 * @param blocks               The sequence the drawings and paragraphs are in.
 * @param typesetByWord        Whether the document is set as Word sets it
 *                             (FlowDoc `typesetBy`).
 * @param sectPrByClosingIndex The blocks that close a section; such a drawing
 *                             carries the break and keeps its own paragraph.
 * @returns Each receiving paragraph's index → its drawings' indices, in order.
 */
function drawingsHungOff(
  blocks: ReadonlyArray<BodyElement>,
  typesetByWord: boolean,
  sectPrByClosingIndex: ReadonlyMap<number, string> = NO_SECTION_BREAKS,
): ReadonlyMap<number, ReadonlyArray<number>> {
  const hung = new Map<number, ReadonlyArray<number>>();
  let pending: Array<number> = [];
  blocks.forEach((el, idx) => {
    if (!sectPrByClosingIndex.has(idx) && (liftedOutOfParagraph(el) || standsInLine(el))) {
      pending.push(idx);
      return;
    }
    if (el.kind === 'paragraph') {
      // Of the drawings before it, the paragraph's own: as many that stood in
      // its lines as it has marks for, and every anchored one after the last
      // that stands by itself.
      let inLine = el.paragraph.runs.filter((run) => run.liftedDrawing === true).length;
      let from = pending.length;
      while (from > 0 && !(standsInLine(blocks[pending[from - 1]!]!) && inLine-- <= 0)) from--;
      const taken = pending.slice(from);
      if (
        taken.length > 0 &&
        inLine <= 0 &&
        (typesetByWord || el.paragraph.properties.pageBreakBefore !== true)
      ) {
        hung.set(idx, taken);
      }
    }
    pending = [];
  });
  return hung;
}

/** An anchored drawing that states no paragraph of its own. */
function liftedOutOfParagraph(el: BodyElement): boolean {
  const own =
    el.kind === 'image' && el.image.float
      ? el.image.paragraphProperties
      : el.kind === 'shape' && el.shape.float
        ? el.shape.paragraphProperties
        : el.kind === 'chart' && el.chart.float
          ? el.chart.paragraphProperties
          : undefined;
  return own !== undefined && Object.values(own).every((v) => v === undefined);
}

/** The paragraph a shape or a chart states for itself. */
function drawingProperties(el: BodyElement): ParagraphProperties | undefined {
  if (el.kind === 'shape') return el.shape.paragraphProperties;
  return el.kind === 'chart' ? el.chart.paragraphProperties : undefined;
}

/** A shape or a chart that takes room in the text's flow: in a line, or by itself. */
function standsInLine(el: BodyElement): boolean {
  return (
    (el.kind === 'shape' && el.shape.float === undefined) ||
    (el.kind === 'chart' && el.chart.float === undefined)
  );
}

/** The drawings a paragraph takes back. */
interface HungRuns {
  /** The runs of those anchored in it, which go ahead of its own. */
  readonly ahead: ReadonlyArray<string>;
  /** Those that stood in its lines, in order, one for each `liftedDrawing` run. */
  readonly inLine: ReadonlyArray<string>;
  /** One of those opens a page, as the paragraph did it was lifted from. */
  readonly opensPage: boolean;
}

/** The runs of the drawings a paragraph takes back. */
function hungRuns(
  blocks: ReadonlyArray<BodyElement>,
  drawings: ReadonlyArray<number> | undefined,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): HungRuns | undefined {
  if (drawings === undefined) return undefined;
  const ahead: Array<string> = [];
  const inLine: Array<string> = [];
  let opensPage = false;
  for (const i of drawings) {
    const el = blocks[i]!;
    if (standsInLine(el)) {
      inLine.push(drawingRun(el, losses, state, scope) ?? '');
      opensPage ||= drawingProperties(el)?.pageBreakBefore === true;
    } else ahead.push(floatingDrawingRun(el, losses, state, scope) ?? '');
  }
  return { ahead, inLine, opensPage };
}

/** The properties of the run a drawing goes in: its own, and §17.3.2.41 hidden where that run is. */
function blockRPr(
  drawing: { readonly hidden?: true; readonly runProperties?: RunProperties },
  state: WriteState,
): string {
  const { runProperties, hidden } = drawing;
  if (!runProperties) return hidden === true ? '<w:rPr><w:vanish/></w:rPr>' : '';
  const own = { ...runProperties, ...(hidden === true ? { hidden } : {}) };
  return rPrXml(own as ResolvedRunProperties, state);
}

/**
 * The run holding one block's drawing, when that block states where on the page
 * it goes — `undefined` for everything that flows, which the ordinary block
 * emitter handles.
 */
function floatingDrawingRun(
  el: BodyElement,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string | undefined {
  if (el.kind === 'image' && el.image.float) {
    const drawing = imageDrawingXml(el.image, losses, state, scope);
    if (drawing === '') {
      losses.push({
        severity: 'dropped',
        feature: FEATURES.images,
        detail: imageRefusal(el.image.resource, state),
      });
      return '';
    }
    return `<w:r>${blockRPr(el.image, state)}${drawing}</w:r>`;
  }
  if (el.kind === 'shape' && isWrittenWithPicture(el.shape, state)) return '';
  return standsInLine(el) ? undefined : drawingRun(el, losses, state, scope);
}

/** The run holding a shape's or a chart's drawing. */
function drawingRun(
  el: BodyElement,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string | undefined {
  if (el.kind === 'shape') {
    return `<w:r>${blockRPr(el.shape, state)}${shapeDrawingXml(el.shape, losses, state, scope)}</w:r>`;
  }
  if (el.kind === 'chart') {
    const drawing = chartBlockXml(el.chart, state, scope, losses);
    return drawing === '' ? '' : `<w:r>${blockRPr(el.chart, state)}${drawing}</w:r>`;
  }
  return undefined;
}

function emitBlock(
  out: Array<string>,
  el: BodyElement,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
  // §17.6.17 — a mid-document section's sectPr to attach as this block's
  // section break (it closes the section at this body element).
  closingSectPr?: string,
  // §20.4.2.3 — the runs of the drawings this paragraph holds, which stood
  // ahead of it in the model (see `drawingsHungOff`).
  hung?: HungRuns,
): void {
  if (el.kind === 'paragraph') {
    const paragraph =
      hung?.opensPage === true
        ? {
            ...el.paragraph,
            properties: { ...el.paragraph.properties, pageBreakBefore: true },
          }
        : el.paragraph;
    out.push(paragraphXml(paragraph, state, scope, closingSectPr, hung));
    return;
  }
  if (el.kind === 'table') {
    // A table of no rows, all of them moved elsewhere (TC-table-DnD-move.docx),
    // is nothing to draw, and no table Word writes.
    if (el.table.rows.length > 0) {
      const styled = standsApart(out, el.table, state);
      const inset = state.normalTable && el.table.properties.legacyOutdent === false;
      const style = inset
        ? styled
          ? 'TableInsetApart'
          : 'TableInset'
        : styled
          ? 'TableApart'
          : undefined;
      if (style) state.tableStyles.add(style);
      const xml = tableXml(el.table, losses, state, scope, style);
      state.tableBefore = { xml, table: el.table, styled };
      out.push(xml);
    }
    // The drawings over a spreadsheet grid float after it, where they stand on
    // the sheet (TableOverlay) — before the section closes.
    for (const drawing of el.table.overlay?.drawings ?? []) {
      if (state.overlaid.has(drawing)) continue;
      state.overlaid.add(drawing);
      emitBlock(out, drawing, losses, state, scope);
    }
    if (closingSectPr) out.push(`<w:p><w:pPr>${closingSectPr}</w:pPr></w:p>`);
    return;
  }
  if (el.kind === 'image') {
    const drawing = imageDrawingXml(el.image, losses, state, scope);
    if (drawing) {
      // An image is emitted as a paragraph, so a closing section break rides
      // its pPr (like a text paragraph) rather than a separate carrier — which
      // would otherwise re-read as an extra empty paragraph.
      out.push(
        `<w:p>${pPrWithSect(el.image.paragraphProperties, state, closingSectPr)}<w:r>${blockRPr(el.image, state)}${drawing}</w:r></w:p>`,
      );
    } else {
      losses.push({
        severity: 'dropped',
        feature: FEATURES.images,
        detail: imageRefusal(el.image.resource, state),
      });
      if (closingSectPr) out.push(`<w:p><w:pPr>${closingSectPr}</w:pPr></w:p>`);
    }
    return;
  }
  if (el.kind === 'shape') {
    if (isWrittenWithPicture(el.shape, state)) {
      if (closingSectPr) out.push(`<w:p><w:pPr>${closingSectPr}</w:pPr></w:p>`);
      return;
    }
    // §20.4 — a DrawingML shape as its own paragraph (the re-read collapses it
    // back to a ShapeBlock); a closing section break rides its pPr, no carrier.
    const drawing = shapeDrawingXml(el.shape, losses, state, scope);
    out.push(
      `<w:p>${pPrWithSect(el.shape.paragraphProperties, state, closingSectPr)}<w:r>${blockRPr(el.shape, state)}${drawing}</w:r></w:p>`,
    );
    return;
  }
  // §21.2 — a chart block (WT3), emitted as its own paragraph like an image.
  const chartDrawing = chartBlockXml(el.chart, state, scope, losses);
  if (chartDrawing) {
    out.push(
      `<w:p>${pPrWithSect(el.chart.paragraphProperties, state, closingSectPr)}<w:r>${blockRPr(el.chart, state)}${chartDrawing}</w:r></w:p>`,
    );
  } else if (closingSectPr) {
    out.push(`<w:p><w:pPr>${closingSectPr}</w:pPr></w:p>`);
  }
}

// §21.2 — a chart block as a w:drawing. Returns '' when the chart data is missing
// (the caller already drops the block).
function chartBlockXml(
  chart: ChartBlock,
  state: WriteState,
  scope: PartScope,
  losses: Array<Loss>,
): string {
  const graphic = chartGraphicXml(chart, state, scope, losses);
  if (graphic === '') return '';
  const cx = Math.round(chart.width * EMU_PER_PT);
  const cy = Math.round(chart.height * EMU_PER_PT);
  const id = ++state.drawingSeq;
  const descr = chart.altText ? ` descr="${escapeAttr(chart.altText)}"` : '';
  return drawingFrame(
    chart.float,
    cx,
    cy,
    `<wp:docPr id="${id}" name="Chart ${id}"${descr}/>`,
    graphic,
    state,
    scope,
    chart,
  );
}

/**
 * The `a:graphic` a chart is drawn by, naming the chart part it is written to
 * (the shared chart-serializer, also used by the xlsx writer); '' when the
 * document carries no chart of that name.
 */
function chartGraphicXml(
  chart: ChartBlock,
  state: WriteState,
  scope: PartScope,
  losses: Array<Loss>,
): string {
  const data = state.charts?.get(chart.chartRelId);
  if (!data) {
    losses.push({ severity: 'dropped', feature: FEATURES.charts, detail: 'chart data missing' });
    return '';
  }
  for (const loss of chartSpaceLosses(data)) losses.push({ ...loss, feature: FEATURES.charts });
  const cid = ++state.chartSeq;
  state.chartParts.push({
    path: `word/charts/chart${cid}.xml`,
    data: encoder.encode(chartSpaceXml(chartAtScale(data, chart.scale ?? 1))),
    contentType: CHART_CONTENT_TYPE,
  });
  const relId = `rId${++scope.relSeq}`;
  scope.rels.push({
    id: relId,
    type: REL_CHART,
    target: `charts/chart${cid}.xml`,
    targetMode: 'Internal',
  });
  return (
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
    '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"' +
    ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${relId}"/>` +
    '</a:graphicData></a:graphic>'
  );
}

/**
 * §20.4.2.3 — the frame a drawing is placed by: `wp:anchor` where the block
 * states where on the page it belongs, `wp:inline` where it belongs in the run
 * of text.
 *
 * Everything used to be inline. The document model has carried the anchor since
 * the reader learned to read one, and the PDF reconstruction fills it in for
 * every line and rule it lifts off a page — and all of it was thrown away here,
 * so a converted page came out as a column of drawings stacked in document
 * order. S2.pdf's two colour wheels marched down the left margin as eighteen
 * separate wedges; 160F-2019.pdf's one-page form ran to sixteen pages, because
 * each of its 355 drawings took a paragraph of its own in the flow.
 *
 * The attribute list is not decoration: CT_Anchor requires `simplePos`,
 * `relativeHeight`, `behindDoc`, `locked`, `layoutInCell` and `allowOverlap`,
 * and the children are a SEQUENCE — position, extent, wrap, docPr, graphic —
 * that Word refuses out of order.
 *
 * @param float The placement, or `undefined` for a drawing that flows.
 * @param cx    Width in EMU.
 * @param cy    Height in EMU.
 * @param head  The `wp:docPr` (and anything else) that precedes the graphic.
 * @param graphic The `a:graphic` element the frame carries.
 * @param look  Its turn, the share of the page it is sized by, and the space a
 *              drawing in the line states around itself.
 */
function drawingFrame(
  float: FloatAnchor | undefined,
  cx: number,
  cy: number,
  head: string,
  graphic: string,
  state: WriteState,
  scope: PartScope,
  look: {
    readonly rotation60k?: number;
    readonly relativeSize?: RelativeSize;
    readonly effectExtent?: ImageBlock['effectExtent'];
  } = {},
): string {
  const WP_NS =
    ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
  // A text box holds its drawings in its lines: Word anchors none there.
  if (float && scope.inTextBox) {
    state.losses.push({
      severity: 'degraded',
      feature: FEATURES.shapes,
      detail: 'a floating drawing inside a text box, set in its lines',
    });
  }
  if (!float || scope.inTextBox) {
    // §20.4.2.8 — the four distances a drawing keeps from the text around it.
    // Absent, Word reads them as zero and LibreOffice supplies its own frame
    // spacing: bug1708040.pdf's logo, an inline picture at the margin, came
    // back nine points right of where the page draws it.
    return `<w:drawing><wp:inline${WP_NS} distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>${statedExtentXml(look.effectExtent)}${head}${graphic}</wp:inline></w:drawing>`;
  }
  const emu = (pt: number | undefined): number =>
    Number.isFinite(pt) ? Math.round((pt ?? 0) * EMU_PER_PT) : 0;
  const d = float.wrapDist;
  const dist =
    ` distT="${String(emu(d?.topPt))}" distB="${String(emu(d?.bottomPt))}"` +
    ` distL="${String(emu(d?.leftPt))}" distR="${String(emu(d?.rightPt))}"`;
  // §20.4.2.3 — the z-order among the page's floats. A drawing that states none
  // still needs a number, and one that rises with document order keeps the
  // painting order the source had.
  const z = relativeHeight(float.zOrder, state);
  const attrs =
    `${dist} simplePos="0" relativeHeight="${String(z)}"` +
    ` behindDoc="${float.behind ? '1' : '0'}" locked="0"` +
    ` layoutInCell="${float.inCell === false ? '0' : '1'}" allowOverlap="${float.noOverlap ? '0' : '1'}"`;
  const pos = (
    tag: 'wp:positionH' | 'wp:positionV',
    p: { relativeFrom: string; offsetPt?: number; align?: string } | undefined,
    fallback: string,
  ): string => {
    const from = p?.relativeFrom ?? fallback;
    // An offset is the precise answer and an alignment the coarse one; a
    // drawing that states neither sits at the origin of what it is measured in.
    const body =
      p?.align !== undefined
        ? `<wp:align>${p.align}</wp:align>`
        : `<wp:posOffset>${String(emu(p?.offsetPt))}</wp:posOffset>`;
    return `<${tag} relativeFrom="${escapeAttr(from)}">${body}</${tag}>`;
  };
  // `notBeside` is the FRAME's mode — the drawing keeps its place and no text
  // may stand beside it, which of the anchor's wraps is topAndBottom.
  const side = ` wrapText="${float.wrapSide ?? 'bothSides'}"`;
  const wrap =
    float.wrap === 'square'
      ? `<wp:wrapSquare${side}/>`
      : float.wrap === 'tight'
        ? `<wp:wrapTight${side}>${wrapPolygonXml(float)}</wp:wrapTight>`
        : float.wrap === 'through'
          ? `<wp:wrapThrough${side}>${wrapPolygonXml(float)}</wp:wrapThrough>`
          : float.wrap === 'topAndBottom' || float.wrap === 'notBeside'
            ? '<wp:wrapTopAndBottom/>'
            : '<wp:wrapNone/>';
  return (
    `<w:drawing><wp:anchor${WP_NS}${attrs}>` +
    '<wp:simplePos x="0" y="0"/>' +
    pos('wp:positionH', float.posH, 'column') +
    pos('wp:positionV', float.posV, 'paragraph') +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    (typeof float.effectExtent === 'object'
      ? statedExtentXml(float.effectExtent)
      : effectExtentXml(cx, cy, look.rotation60k, state.boxesTurn)) +
    wrap +
    head +
    graphic +
    relativeSizeXml(look.relativeSize) +
    '</wp:anchor></w:drawing>'
  );
}

/**
 * [MS-ODRAWXML] `wp14:sizeRelH` / `wp14:sizeRelV` — the share of the page, or
 * of a margin, the drawing is as wide and as high as, after the graphic. The
 * extent beside it is what a reader without the namespace goes by.
 */
function relativeSizeXml(r: RelativeSize | undefined): string {
  const pct = (v: number): string => String(Math.round(v * 100000));
  return (
    (r?.widthPct !== undefined
      ? `<wp14:sizeRelH relativeFrom="${r.widthFrom ?? 'margin'}"><wp14:pctWidth>${pct(r.widthPct)}</wp14:pctWidth></wp14:sizeRelH>`
      : '') +
    (r?.heightPct !== undefined
      ? `<wp14:sizeRelV relativeFrom="${r.heightFrom ?? 'margin'}"><wp14:pctHeight>${pct(r.heightPct)}</wp14:pctHeight></wp14:sizeRelV>`
      : '')
  );
}

/** §20.4.2.6 — the space a drawing states around itself. */
function statedExtentXml(e: ImageBlock['effectExtent']): string {
  if (!e) return '';
  const emu = (v: number): string => String(Math.round(v * EMU_PER_PT));
  return `<wp:effectExtent l="${emu(e.leftPt)}" t="${emu(e.topPt)}" r="${emu(e.rightPt)}" b="${emu(e.bottomPt)}"/>`;
}

/**
 * §20.4.2.3 `wp:effectExtent` — how far the drawing reaches PAST the extent.
 *
 * `wp:extent` is the shape's own size, unrotated: fdo75722-dml.docx states
 * 1964690 × 1240790 there and repeats it in `a:ext`, then carries the turn's
 * overhang here (l 198120, t 433705, r 199390, b 430530). Written as zeroes —
 * which they always were — a renderer reserves the flat box for a shape that
 * draws across the turned one, and 160F-2019.pdf's "Nature", set on its side
 * down the middle of a column, came back lying flat across it.
 *
 * A box `w × h` turned by θ about its centre spans `|w·cosθ| + |h·sinθ|`
 * across and `|w·sinθ| + |h·cosθ|` down; half of each growth hangs off each
 * side. A turn that makes the box no wider hangs off by nothing.
 *
 * @param cx          The extent's width, in EMU.
 * @param cy          The extent's height.
 * @param rotation60k The turn, in 60000ths of a degree.
 * @param boxTurns    The overhang is past the extent on its side, where the
 *                    drawing is turned through a quarter.
 * @returns The element.
 */
function effectExtentXml(
  cx: number,
  cy: number,
  rotation60k: number | undefined,
  boxTurns: boolean,
): string {
  const none = '<wp:effectExtent l="0" t="0" r="0" b="0"/>';
  if (rotation60k === undefined || !Number.isFinite(rotation60k) || rotation60k % 21600000 === 0) {
    return none;
  }
  const rad = ((rotation60k / 60000) * Math.PI) / 180;
  const c = Math.abs(Math.cos(rad));
  const s = Math.abs(Math.sin(rad));
  const overhang = (span: number, turned: number): number =>
    Math.max(0, Math.round((turned - span) / 2));
  const halfTurn = ((rotation60k % 10800000) + 10800000) % 10800000;
  const onSide = boxTurns && halfTurn >= 2700000 && halfTurn < 8100000;
  const h = overhang(onSide ? cy : cx, cx * c + cy * s);
  const v = overhang(onSide ? cx : cy, cx * s + cy * c);
  return h === 0 && v === 0
    ? none
    : `<wp:effectExtent l="${String(h)}" t="${String(v)}" r="${String(h)}" b="${String(v)}"/>`;
}

// Allocate (or reuse) a media part + image relationship for a resource, then
// emit the w:drawing markup the reader round-trips. Returns '' when
// the resource has no bytes (an unresolved image — the caller drops it).
function drawingXml(
  resource: ResourceId | undefined,
  widthPt: number,
  heightPt: number,
  altText: string | undefined,
  state: WriteState,
  scope: PartScope,
  float?: FloatAnchor,
  look?: PictureLook,
  frame?: string,
): string {
  if (resource === undefined) return '';
  const relId = mediaRelId(resource, state, scope);
  if (relId === undefined) return '';
  const cx = Math.round(widthPt * EMU_PER_PT);
  const cy = Math.round(heightPt * EMU_PER_PT);
  const id = ++state.drawingSeq;
  const descr = altText ? ` descr="${escapeAttr(altText)}"` : '';
  const graphic =
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `${pictureXml(relId, id, look ?? {}, cx, cy, undefined, frame)}</a:graphicData></a:graphic>`;
  return drawingFrame(
    float,
    cx,
    cy,
    `<wp:docPr id="${id}" name="Image ${id}"${descr}${clickXml(look?.link, state, scope)}`,
    graphic,
    state,
    scope,
    look,
  );
}

/**
 * A picture's drawing: with what stands behind it on a slide, in the frame it has
 * there, its line about that frame's edge and the picture in the part of it the
 * crop leaves.
 */
function imageDrawingXml(
  image: ImageBlock,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const { resource, width, height, altText, float } = image;
  const back = state.backs.get(image);
  if (!back) return drawingXml(resource, width, height, altText, state, scope, float, image);
  const { outsetPt = 0, imageCrop: crop, imageFillRect: part } = back.behindPicture;
  const { posH, posV } = back.float ?? {};
  const inward = (at: number | undefined): Pt => pt((at ?? 0) + outsetPt);
  return drawingXml(
    resource,
    back.width - 2 * outsetPt,
    back.height - 2 * outsetPt,
    altText,
    state,
    scope,
    {
      wrap: 'none',
      ...float,
      ...(posH ? { posH: { ...posH, offsetPt: inward(posH.offsetPt) } } : {}),
      ...(posV ? { posV: { ...posV, offsetPt: inward(posV.offsetPt) } } : {}),
    },
    { ...image, ...(part ? { crop: cropLeaving(part, crop) } : {}) },
    fillXml(back.fill, losses, state, scope) +
      (back.line ? lineXml(back.line) : '') +
      shadowXml(back.shadow),
  );
}

/** The crop that shows a picture, cut as `crop` cuts it, in `part` of its frame. */
function cropLeaving(
  part: NonNullable<ShapeFill['imageFillRect']>,
  crop: ImageCrop = { left: 0, top: 0, right: 0, bottom: 0 },
): ImageCrop {
  // How much of the picture the whole frame would show.
  const across = (1 - crop.left - crop.right) / (1 - part.left - part.right);
  const down = (1 - crop.top - crop.bottom) / (1 - part.top - part.bottom);
  return {
    left: crop.left - part.left * across,
    top: crop.top - part.top * down,
    right: crop.right - part.right * across,
    bottom: crop.bottom - part.bottom * down,
  };
}

/** What of a picture's own look the frame writes. */
type PictureLook = Pick<
  ImageBlock,
  | 'crop'
  | 'rotation60k'
  | 'flipH'
  | 'flipV'
  | 'alpha'
  | 'outline'
  | 'shadow'
  | 'wash'
  | 'colorChange'
  | 'relativeSize'
  | 'effectExtent'
  | 'link'
> &
  Pick<ShapeFill, 'duotone'>;

/**
 * §20.2.2.5 `pic:pic` — how a picture is drawn into its frame: how opaque and
 * in which colours, which part of the source, turned or mirrored, the line
 * round it and the shadow under it. Read from a .docx and never written back,
 * a cropped picture came back whole and squeezed into the frame its crop was
 * sized for.
 */
function pictureXml(
  relId: string,
  id: number,
  look: PictureLook,
  cx: number,
  cy: number,
  at?: { readonly x: number; readonly y: number },
  frame?: string,
): string {
  const { outline } = look;
  return (
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:nvPicPr><pic:cNvPr id="${id}" name="Image ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill>${blipXml(relId, look)}${srcRectXml(look.crop)}` +
    '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr>${xfrmXml(look, cx, cy, at)}` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    (frame ??
      (outline ? lineXml({ width: outline.widthPt, colorHex: outline.colorHex }) : '') +
        shadowXml(look.shadow)) +
    '</pic:spPr></pic:pic>'
  );
}

/**
 * §20.1.8.13 `a:blip` — the picture itself, and what is done to its pixels: its
 * opacity (§20.1.8.4), a colour of it replaced or taken out (§20.1.8.16), the
 * two tones it is drawn in (§20.1.8.23) and its brightness and contrast
 * (§20.1.8.42), which VML states as a black level and a gain.
 */
function blipXml(
  relId: string,
  look: Pick<PictureLook, 'alpha' | 'colorChange' | 'duotone' | 'wash'>,
): string {
  const { alpha, colorChange: change, duotone, wash } = look;
  const pct = (v: number): string => String(Math.round(Math.max(-1, Math.min(1, v)) * 100000));
  const inner =
    (alpha !== undefined && alpha < 1 ? `<a:alphaModFix amt="${pct(Math.max(0, alpha))}"/>` : '') +
    (change
      ? `<a:clrChange><a:clrFrom>${srgbXml(change.fromHex, undefined)}</a:clrFrom>` +
        `<a:clrTo>${srgbXml(change.toHex, change.transparent ? 0 : undefined)}</a:clrTo></a:clrChange>`
      : '') +
    (duotone?.threshold !== undefined ? `<a:biLevel thresh="${pct(duotone.threshold)}"/>` : '') +
    (duotone && duotone.threshold === undefined
      ? `<a:duotone>${srgbXml(duotone.shadowHex, undefined)}${srgbXml(duotone.highlightHex, undefined)}</a:duotone>`
      : '') +
    (wash
      ? `<a:lum bright="${pct(wash.black * 2)}" contrast="${pct(wash.gain > 1 ? 1 - 1 / wash.gain : wash.gain - 1)}"/>`
      : '');
  return inner === ''
    ? `<a:blip r:embed="${relId}"/>`
    : `<a:blip r:embed="${relId}">${inner}</a:blip>`;
}

// §20.4 wp:inline holding a wps:wsp — the inverse of drawing-parser's parseWsp.
// The reader collapses a lone shape paragraph to a ShapeBlock, so emitting the
// shape (rather than dropping it and leaving an empty carrier paragraph) keeps
// the round-trip's block structure stable.
const WPS_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';

function shapeDrawingXml(
  stated: ShapeBlock,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const shape = scope.inTextBox ? stated : withRoomForLines(withRoomForWords(stated, state), state);
  const cx = Math.round(shape.width * EMU_PER_PT);
  const cy = Math.round(shape.height * EMU_PER_PT);
  const id = ++state.drawingSeq;
  const descr = shape.altText ? ` descr="${escapeAttr(shape.altText)}"` : '';
  const members = shape.children ?? [];
  const box = { x: 0, y: 0, cx, cy };
  const data = scope.inTextBox
    ? `<a:graphicData uri="${CANVAS_URI}">` +
      groupXml(
        'lc:lockedCanvas',
        members.length > 0 ? shape : { children: [{ shape, xPt: pt(0), yPt: pt(0) }] },
        box,
        losses,
        state,
        scope,
      )
    : members.length > 0
      ? `<a:graphicData uri="${WPG_URI}">` + groupXml('wpg:wgp', shape, box, losses, state, scope)
      : `<a:graphicData uri="${WPS_URI}">` + wspXml(shape, cx, cy, undefined, losses, state, scope);
  const graphic =
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    `${data}</a:graphicData></a:graphic>`;
  return drawingFrame(
    shape.float,
    cx,
    cy,
    `<wp:docPr id="${id}" name="Shape ${id}"${descr}${clickXml(shape.link, state, scope)}`,
    graphic,
    state,
    scope,
    {
      ...(shape.transform?.rotation60k !== undefined
        ? { rotation60k: shape.transform.rotation60k }
        : {}),
      ...(shape.relativeSize ? { relativeSize: shape.relativeSize } : {}),
      ...(shape.effectExtent ? { effectExtent: shape.effectExtent } : {}),
    },
  );
}

/**
 * `wps:wsp` — one shape: its box, geometry, fill and outline, and the text it
 * holds. `id` is its own `wps:cNvPr` inside a group, where the members name
 * themselves; a shape alone is named by the frame's `wp:docPr`.
 */
function wspXml(
  shape: ShapeBlock,
  cx: number,
  cy: number,
  member: { readonly id: number; readonly x: number; readonly y: number } | undefined,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const spPr =
    `<wps:spPr>${xfrmXml(shape.transform, cx, cy, member)}${geomXml(shape.geometry)}` +
    `${fillXml(shape.fill, losses, state, scope)}${shape.line ? lineXml(shape.line) : ''}` +
    `${shadowXml(shape.shadow)}</wps:spPr>`;
  if (scope.inTextBox) return canvasShapeXml(shape, spPr, member?.id ?? 0, losses, state);
  const txbx = shape.text ? txbxXml(shape.text, losses, state, scope) : '';
  if (shape.text?.columns) {
    losses.push({
      severity: 'degraded',
      feature: FEATURES.text,
      detail: 'the columns the text of a shape is set in: Word sets a text box in one',
    });
  }
  return (
    `<wps:wsp xmlns:wps="${WPS_URI}">` +
    (member ? `<wps:cNvPr id="${member.id}" name="Shape ${member.id}"/>` : '') +
    '<wps:cNvSpPr/>' +
    spPr +
    txbx +
    bodyPrXml(insideOutline(boxTextOf(shape, state), shape.line, state)) +
    '</wps:wsp>'
  );
}

/**
 * §20.1.2.2.33 `a:sp` — a shape of a locked canvas, its words DrawingML's. It is
 * what Word keeps a shape as inside a text box.
 */
function canvasShapeXml(
  shape: ShapeBlock,
  spPr: string,
  id: number,
  losses: Array<Loss>,
  state: WriteState,
): string {
  const text = boxTextOf(shape, state);
  const lose = (what: CanvasTextLoss): void => {
    const gone = what === 'a drawing' || what === 'an equation' || what === 'a note';
    losses.push({
      severity: gone ? 'dropped' : 'degraded',
      feature: FEATURES.shapes,
      detail: `${what} in the text of a shape inside a text box`,
    });
  };
  return (
    `<a:sp><a:nvSpPr><a:cNvPr id="${id}" name="Shape ${id}"/><a:cNvSpPr/></a:nvSpPr>` +
    spPr.replace('<wps:spPr>', '<a:spPr>').replace(/<\/wps:spPr>$/u, '</a:spPr>') +
    (text ? canvasTextXml(text, bodyPrXml(text, 'a:bodyPr'), lose) : '') +
    '</a:sp>'
  );
}

const CANVAS_URI = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
const WPG_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';

/**
 * §20.5.2.17 `wpg:wgp` / `wpg:grpSp` — a group: its box, and its members in
 * the order they are painted. The members are placed in a child space the
 * same as the box, so a member's offset from the group's corner is its offset
 * in the file. The inverse of drawing-parser's `groupChildren`.
 *
 * Written as one shape, the group came back an empty box: a figure's paths
 * and labels were thrown away with it.
 */
function groupXml(
  tag: 'wpg:wgp' | 'wpg:grpSp' | 'lc:lockedCanvas',
  group: Pick<ShapeBlock, 'transform' | 'children'>,
  box: { readonly x: number; readonly y: number; readonly cx: number; readonly cy: number },
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const ns = tag === 'wpg:wgp' ? ` xmlns:wpg="${WPG_URI}"` : '';
  const xfrm =
    `<a:xfrm${turnAttrs(group.transform)}><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${box.cx}" cy="${box.cy}"/></a:xfrm>`;
  const inner = (group.children ?? []).map((m) => memberXml(m, losses, state, scope)).join('');
  if (scope.inTextBox) {
    // §20.3 — a canvas holds its members under DrawingML's own names.
    const canvas = tag === 'lc:lockedCanvas';
    const id = canvas ? 0 : ++state.drawingSeq;
    return (
      (canvas ? `<${tag} xmlns:lc="${CANVAS_URI}">` : '<a:grpSp>') +
      `<a:nvGrpSpPr><a:cNvPr id="${id}" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr>` +
      `<a:grpSpPr>${xfrm}</a:grpSpPr>${inner}${canvas ? `</${tag}>` : '</a:grpSp>'}`
    );
  }
  return `<${tag}${ns}><wpg:cNvGrpSpPr/><wpg:grpSpPr>${xfrm}</wpg:grpSpPr>${inner}</${tag}>`;
}

/**
 * Whether a shape filled with a picture is no more than that picture in its
 * frame. One of another outline, one that holds text, and one whose picture is
 * repeated or fills a part of it goes back as the shape it is.
 */
function plainPicture(s: ShapeBlock): boolean {
  const { geometry: g, fill, text } = s;
  return (
    g.kind === 'preset' &&
    (g.preset ?? 'rect') === 'rect' &&
    text === undefined &&
    fill.tiled !== true &&
    fill.imageFillRect === undefined
  );
}

/**
 * One member of a group: a group of its own, a picture (`pic:pic`, a shape
 * whose fill is the picture — how the reader brings one in), a chart
 * (`wpg:graphicFrame`, a shape that frames one: {@link framedChart}), or a shape.
 */
function memberXml(
  member: ShapeGroupChild,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const s = scope.inTextBox ? member.shape : withRoomForWords(member.shape, state);
  const x = Math.round(member.xPt * EMU_PER_PT);
  const y = Math.round(member.yPt * EMU_PER_PT);
  const cx = Math.round(s.width * EMU_PER_PT);
  const cy = Math.round(s.height * EMU_PER_PT);
  if (s.children !== undefined && s.children.length > 0) {
    return groupXml('wpg:grpSp', s, { x, y, cx, cy }, losses, state, scope);
  }
  const chart = framedChart(s);
  if (chart) {
    const graphic = chartGraphicXml(chart, state, scope, losses);
    if (graphic === '') return '';
    const frame = ++state.drawingSeq;
    const descr = chart.altText ? ` descr="${escapeAttr(chart.altText)}"` : '';
    if (scope.inTextBox) {
      return (
        `<a:graphicFrame><a:nvGraphicFramePr><a:cNvPr id="${frame}" name="Chart ${frame}"${descr}/>` +
        `<a:cNvGraphicFramePr/></a:nvGraphicFramePr>${graphic}` +
        `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></a:graphicFrame>`
      );
    }
    return (
      `<wpg:graphicFrame><wpg:cNvPr id="${frame}" name="Chart ${frame}"${descr}/><wpg:cNvFrPr/>` +
      `<wpg:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></wpg:xfrm>` +
      `${graphic}</wpg:graphicFrame>`
    );
  }
  const id = ++state.drawingSeq;
  if (s.fill.kind !== 'picture' || !plainPicture(s)) {
    return wspXml(s, cx, cy, { id, x, y }, losses, state, scope);
  }
  const relId =
    s.fill.imageResource !== undefined ? mediaRelId(s.fill.imageResource, state, scope) : undefined;
  if (relId === undefined) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.images,
      detail: imageRefusal(s.fill.imageResource, state),
    });
    return '';
  }
  const { alpha, duotone, imageCrop } = s.fill;
  const { line, shadow } = s;
  const picture = pictureXml(
    relId,
    id,
    {
      ...s.transform,
      ...(alpha !== undefined ? { alpha } : {}),
      ...(duotone ? { duotone } : {}),
      ...(imageCrop ? { crop: imageCrop } : {}),
      ...(line && line.fill !== 'none'
        ? { outline: { colorHex: line.colorHex ?? '000000', widthPt: line.width ?? pt(0.75) } }
        : {}),
      ...(shadow ? { shadow } : {}),
    },
    cx,
    cy,
    { x, y },
  );
  // §20.1.2.2.30 `a:pic` — in a canvas, a picture too goes by DrawingML's name.
  return scope.inTextBox
    ? picture.replace(/ xmlns:pic="[^"]*"/u, '').replace(/(<\/?)pic:/gu, '$1a:')
    : picture;
}

// §20.1.7.6 a:xfrm — rotation/flips plus the off+ext the reader uses as a size
// fallback. Always emitted so a re-read recovers the box even without extent;
// a group's member states where in the group it stands.
function xfrmXml(
  t: ShapeTransform | undefined,
  cx: number,
  cy: number,
  at?: { readonly x: number; readonly y: number },
): string {
  return (
    `<a:xfrm${turnAttrs(t)}><a:off x="${at?.x ?? 0}" y="${at?.y ?? 0}"/>` +
    `<a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
  );
}

/**
 * The factor that carries a path into whole units, and the space it lands in.
 *
 * §20.1.10.16 — ST_Coordinate is a LONG: a path states its geometry in whole
 * units, and a fractional one is not a value the attribute admits. Word does
 * not round it, and does not ignore the shape: it refuses the document, saying
 * only that it "experienced an error trying to open the file".
 *
 * A path space is arbitrary — `a:path w`/`h` declare the coordinate system the
 * shape's extent is mapped onto — so a path that does not land on whole units
 * is restated in a finer space rather than rounded where it stands. A path read
 * off a PDF is in points, and a point split ten thousand ways is finer than any
 * renderer draws. The factor is bounded so the space stays far inside the
 * coordinate range whatever the path's own size, and a path already on whole
 * units is left exactly as it is.
 */
const PATH_SPACE = 1e7;

function pathScale(g: NonNullable<ShapeGeometry['custom']>): number {
  const values = [g.pathWidth, g.pathHeight];
  for (const c of g.commands) {
    if (c.cmd === 'move' || c.cmd === 'line') values.push(c.x, c.y);
    else if (c.cmd === 'cubic') values.push(c.x1, c.y1, c.x2, c.y2, c.x, c.y);
    else if (c.cmd === 'quad') values.push(c.x1, c.y1, c.x, c.y);
    else if (c.cmd === 'arc') values.push(c.wR, c.hR);
  }
  if (values.every((v) => Number.isInteger(v))) return 1;
  // Folded rather than spread: a label's traced letters are one path of tens of
  // thousands of numbers, past what a call takes as arguments.
  const span = values.reduce(
    (most, v) => (Number.isFinite(v) ? Math.max(most, Math.abs(v)) : most),
    1,
  );
  return Math.max(1, Math.floor(PATH_SPACE / span));
}

// §20.1.9.8 — a geometry by formulas, as its file stated it. The values it was
// drawn at stay its own, so that Word works them out at whatever size the shape
// is given there.
function formulaGeomXml({ adjust, guides, textRect, paths }: FormulaGeometry): string {
  const list = (all: ReadonlyArray<ShapeGuide>): string =>
    all.map((g) => `<a:gd name="${escapeAttr(g.name)}" fmla="${escapeAttr(g.formula)}"/>`).join('');
  const command = (c: FormulaPathCmd): string => {
    if (c.cmd === 'close') return '<a:close/>';
    if (c.cmd === 'arc') {
      const [wR, hR, stAng, swAng] = [c.wR, c.hR, c.stAng, c.swAng].map(escapeAttr);
      return `<a:arcTo wR="${wR}" hR="${hR}" stAng="${stAng}" swAng="${swAng}"/>`;
    }
    const points = c.points.map((p) => `<a:pt x="${escapeAttr(p.x)}" y="${escapeAttr(p.y)}"/>`);
    return `<a:${PATH_ELEMENTS[c.cmd]}>${points.join('')}</a:${PATH_ELEMENTS[c.cmd]}>`;
  };
  const drawn = paths.map(({ width, height, fillMode, unstroked, commands }) => {
    const size =
      (width === undefined ? '' : ` w="${width}"`) + (height === undefined ? '' : ` h="${height}"`);
    const painted = (fillMode ? ` fill="${fillMode}"` : '') + (unstroked ? ' stroke="0"' : '');
    return `<a:path${size}${painted}>${commands.map(command).join('')}</a:path>`;
  });
  const { left, top, right, bottom } = textRect ?? WHOLE_BOX;
  const [l, t, r, b] = [left, top, right, bottom].map(escapeAttr);
  return (
    `<a:custGeom><a:avLst>${list(adjust)}</a:avLst><a:gdLst>${list(guides)}</a:gdLst>` +
    `<a:rect l="${l}" t="${t}" r="${r}" b="${b}"/>` +
    `<a:pathLst>${drawn.join('')}</a:pathLst></a:custGeom>`
  );
}

const PATH_ELEMENTS = {
  move: 'moveTo',
  line: 'lnTo',
  quad: 'quadBezTo',
  cubic: 'cubicBezTo',
} as const;

const WHOLE_BOX = { left: 'l', top: 't', right: 'r', bottom: 'b' };

function geomXml(g: ShapeGeometry): string {
  if (g.formulas) return formulaGeomXml(g.formulas);
  if (g.kind === 'custom' && g.custom) {
    const k = pathScale(g.custom);
    // A coordinate that is no number states nothing, and the origin is the one
    // place a path can start from that draws nothing wrong.
    const c1 = (v: number): number => (Number.isFinite(v) ? Math.round(v * k) : 0);
    const cmds = g.custom.commands
      .map((c) => {
        switch (c.cmd) {
          case 'move':
            return `<a:moveTo><a:pt x="${c1(c.x)}" y="${c1(c.y)}"/></a:moveTo>`;
          case 'line':
            return `<a:lnTo><a:pt x="${c1(c.x)}" y="${c1(c.y)}"/></a:lnTo>`;
          case 'cubic':
            return (
              '<a:cubicBezTo>' +
              `<a:pt x="${c1(c.x1)}" y="${c1(c.y1)}"/>` +
              `<a:pt x="${c1(c.x2)}" y="${c1(c.y2)}"/>` +
              `<a:pt x="${c1(c.x)}" y="${c1(c.y)}"/>` +
              '</a:cubicBezTo>'
            );
          case 'quad':
            return (
              `<a:quadBezTo><a:pt x="${c1(c.x1)}" y="${c1(c.y1)}"/>` +
              `<a:pt x="${c1(c.x)}" y="${c1(c.y)}"/></a:quadBezTo>`
            );
          case 'arc':
            // The radii are coordinates and scale with the space; the angles are
            // in 60000ths of a degree (§20.1.10.3) and do not.
            return (
              `<a:arcTo wR="${c1(c.wR)}" hR="${c1(c.hR)}" ` +
              `stAng="${Math.round(c.stAng)}" swAng="${Math.round(c.swAng)}"/>`
            );
          case 'close':
            return '<a:close/>';
        }
      })
      .join('');
    // §20.1.9.15 `a:path @w/@h` — the coordinate space the shape's extent is
    // mapped onto, so a zero is a space with no size in that direction and
    // nothing can be mapped into it: a horizontal rule written `h="0"` is in
    // the package and on no page, which is what became of
    // annotation-line-without-appearance-empty-Rect.pdf's red line and of
    // every flat rule drawn as a path.
    const w = Math.max(1, c1(g.custom.pathWidth));
    const h = Math.max(1, c1(g.custom.pathHeight));
    // §20.1.9.22 — the text rectangle counts in the shape's own EMU and not in the
    // path's: Word prints no words at all in one of a thousand by six hundred.
    return (
      '<a:custGeom><a:avLst/><a:gdLst/><a:rect l="l" t="t" r="r" b="b"/>' +
      `<a:pathLst><a:path w="${w}" h="${h}">${cmds}</a:path></a:pathLst></a:custGeom>`
    );
  }
  const gds =
    g.adjust && g.adjust.size > 0
      ? [...g.adjust].map(([n, v]) => `<a:gd name="${escapeAttr(n)}" fmla="val ${v}"/>`).join('')
      : '';
  // A name the schema does not have makes Word refuse the whole file.
  const preset = g.preset !== undefined && isKnownPreset(g.preset) ? g.preset : 'rect';
  return `<a:prstGeom prst="${preset}"><a:avLst>${gds}</a:avLst></a:prstGeom>`;
}

function fillXml(f: ShapeFill, losses: Array<Loss>, state: WriteState, scope: PartScope): string {
  if (f.kind === 'solid' && f.colorHex)
    return `<a:solidFill>${srgbXml(f.colorHex, f.alpha)}</a:solidFill>`;
  if (f.kind === 'gradient' && f.gradient) return gradFillXml(f.gradient, f.alpha);
  if (f.kind === 'picture') return blipFillXml(f, losses, state, scope);
  return '<a:noFill/>';
}

/** §20.1.10.53 ST_RectAlignment — where a tiled fill's first copy stands. */
function tileAlign({ tileFromCentre, tileAnchor }: ShapeFill): string {
  if (tileFromCentre === true) return 'ctr';
  const { x, y } = tileAnchor ?? { x: 0, y: 0 };
  const down = y === 0 ? 't' : y === 1 ? 'b' : '';
  const across = x === 0 ? 'l' : x === 1 ? 'r' : '';
  return down + across || 'ctr';
}

/**
 * §20.1.8.14 `a:blipFill` — the picture a shape is filled with: the part of it
 * shown, and stretched over the shape's box or the part of it `a:fillRect`
 * leaves (§20.1.8.30), or repeated at its own size (§20.1.8.58).
 */
function blipFillXml(
  f: ShapeFill,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const relId =
    f.imageResource !== undefined ? mediaRelId(f.imageResource, state, scope) : undefined;
  if (relId === undefined) {
    losses.push({
      severity: 'dropped',
      feature: FEATURES.images,
      detail: imageRefusal(f.imageResource, state),
    });
    return '<a:noFill/>';
  }
  const pct = (v: number): string => String(Math.round(v * 100000));
  const emu = (v: number): string => String(Math.round(v * EMU_PER_PT));
  const { tileScale: scale, imageFillRect: rect } = f;
  const { x: tx, y: ty } = f.tileOffsetPt ?? { x: 0, y: 0 };
  if (f.tiled === true && f.tileSizePt) {
    losses.push({
      severity: 'degraded',
      feature: FEATURES.shapes,
      detail: 'a tiled fill whose tiles state a size: they are drawn at the picture’s own',
    });
  }
  const mode =
    f.tiled === true
      ? `<a:tile tx="${emu(tx)}" ty="${emu(ty)}" sx="${pct(scale?.sx ?? 1)}" sy="${pct(scale?.sy ?? 1)}"` +
        ` flip="${f.tileFlip ?? 'none'}" algn="${tileAlign(f)}"/>`
      : `<a:stretch>${
          rect
            ? `<a:fillRect l="${pct(rect.left)}" t="${pct(rect.top)}" r="${pct(rect.right)}" b="${pct(rect.bottom)}"/>`
            : '<a:fillRect/>'
        }</a:stretch>`;
  return (
    `<a:blipFill dpi="0" rotWithShape="${f.imageHeldToPage ? '0' : '1'}">${blipXml(relId, f)}` +
    `${srcRectXml(f.imageCrop) || '<a:srcRect/>'}${mode}</a:blipFill>`
  );
}

function lineXml(l: ShapeLine): string {
  const w = l.width !== undefined ? ` w="${Math.round(l.width * EMU_PER_PT)}"` : '';
  const cap =
    l.cap === 'round'
      ? ' cap="rnd"'
      : l.cap === 'square'
        ? ' cap="sq"'
        : l.cap === 'flat'
          ? ' cap="flat"'
          : '';
  const inner: Array<string> = [];
  if (l.fill === 'none') inner.push('<a:noFill/>');
  else if (l.colorHex) inner.push(`<a:solidFill>${srgbXml(l.colorHex, l.alpha)}</a:solidFill>`);
  // §20.1.8.21 — the author's own pattern wins over a preset beside it, in
  // thousandths of a percent of the line's width, a dash and a space a pair.
  const custom = l.customDash ?? [];
  if (custom.length >= 2) {
    const pairs: Array<string> = [];
    for (let i = 0; i + 1 < custom.length; i += 2)
      pairs.push(
        `<a:ds d="${Math.round(custom[i]! * 100000)}" sp="${Math.round(custom[i + 1]! * 100000)}"/>`,
      );
    inner.push(`<a:custDash>${pairs.join('')}</a:custDash>`);
  } else if (l.dash) inner.push(`<a:prstDash val="${l.dash}"/>`);
  // §20.1.8.38 / §20.1.8.57 — what stands at its ends.
  const end = (tag: string, e: LineEnd | undefined): string =>
    e
      ? `<${tag} type="${e.type}"${e.width ? ` w="${e.width}"` : ''}${e.length ? ` len="${e.length}"` : ''}/>`
      : '';
  inner.push(end('a:headEnd', l.headEnd), end('a:tailEnd', l.tailEnd));
  const cmpd = l.compound ? ` cmpd="${l.compound}"` : '';
  return `<a:ln${w}${cap}${cmpd}>${inner.join('')}</a:ln>`;
}

function txbxXml(
  text: ShapeTextBody,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  // A box that continues another's text says which, and holds none of its own.
  const { chain } = text;
  if (chain && chain.seq > 0) {
    return `<wps:linkedTxbx id="${escapeAttr(chain.id)}" seq="${String(chain.seq)}"/>`;
  }
  const inner: Array<string> = [];
  scope.inTextBox = true;
  emitBlocks(inner, boxContentOf(text, state), losses, state, scope);
  scope.inTextBox = false;
  endInParagraph(inner);
  const id = chain ? ` id="${escapeAttr(chain.id)}"` : '';
  return `<wps:txbx${id}><w:txbxContent>${inner.join('')}</w:txbxContent></wps:txbx>`;
}

/**
 * A box's blocks, their spaces stated so that Word sets the text where the
 * document it comes from does.
 *
 * The drawing engine, which sets the text of a deck, of a sheet's shapes, of a
 * diagram and of a locked canvas, leaves out the space before a box's first
 * paragraph and, in a deck, a diagram and a canvas, the one after its last
 * (§21.1.2.1.1 `@spcFirstLastPara`), and adds up those between two paragraphs.
 * A Word text box keeps the outer ones and gives two paragraphs the larger of
 * the two between them: smartart.docx's labels, centred over 9.65 points after
 * each, came back 4.8 points higher.
 */
function boxContentOf(text: ShapeTextBody, state: WriteState): ReadonlyArray<BodyElement> {
  if (!setByDrawingEngine(text, state)) return text.content;
  // Text on its side that does not start its box gives nothing back (see boxTextOf).
  const across = text.vertical !== undefined && (text.anchor ?? 't') !== 't';
  const stated = slideBlocks(text.content, state);
  const lines = across ? stated.map((block) => ({ ...block, lower: 0 })) : stated;
  const blocks = [...spacesAddedUp(lines)];
  const first = blocks[0];
  if (first?.kind === 'paragraph') {
    const { lower, raised } = lines[0]!;
    blocks[0] = respaced(first, { spacingBefore: pt(Math.max(0, lower - raised)) });
  }
  const last = blocks.at(-1);
  const leftOut = text.insetFromEdge === true || state.typesetByPowerPoint;
  if (last?.kind === 'paragraph' && leftOut) {
    blocks[blocks.length - 1] = respaced(last, { spacingAfter: pt(0) });
  }
  return blocks;
}

/** A block as Word is to be told of it, and what its spaces have to make up for. */
interface StatedBlock {
  readonly el: BodyElement;
  /** How much lower than in Word, in points, the words stand in their lines on the slide. */
  readonly lower: number;
  /** How much higher its first line is in Word than on the slide. */
  readonly raised: number;
}

/**
 * A slide's blocks as Word is to be told of them: their lines as high as
 * PowerPoint sets them, and a bullet that fills its indent, or has none, right
 * before its words. The blanks the run of one with no indent ends in part the
 * two where nothing is laid out, and Word's tab after one that fills its indent
 * goes to the next stop. How wide a bullet is is known of a picture alone.
 */
function slideBlocks(
  blocks: ReadonlyArray<BodyElement>,
  state: WriteState,
): ReadonlyArray<StatedBlock> {
  return blocks.map((el) => {
    if (!state.onSlides || el.kind !== 'paragraph') return { el, lower: 0, raised: 0 };
    const { paragraph } = el;
    const runs = paragraph.runs.map((run, i) => {
      const room = run.listMarker === true ? run.listMarkerIndentPt : undefined;
      const picture = paragraph.runs[i - 1]?.inlineImage;
      return room !== undefined && room <= (picture?.width ?? 0)
        ? { ...run, text: run.text.trimEnd() }
        : run;
    });
    const { properties, lower, raised } = slideLine(paragraph);
    return { el: { ...el, paragraph: { ...paragraph, properties, runs } }, lower, raised };
  });
}

/**
 * A slide's paragraph, its lines stated so that Word sets them as high as
 * PowerPoint: 1.2 times the size of the words whatever their face, or the share
 * of that `a:spcPct` states. Word counts the share of the face's own line, 1.15
 * of the size in Arial and 1.54 in Lucida Sans Unicode, so what is written is
 * the multiple of it that comes to the slide's. A paragraph whose faces Word's
 * line is not known of keeps the share.
 *
 * The bullet counts for nothing on a slide. In Word it makes its line higher
 * where it is larger or of a taller face, as a ➤ is that Arial lacks: `raised` is
 * by how much.
 *
 * Word puts all that a multiple adds under the words, and scales the line whole where it
 * is under 100 %. A slide's line leaves a quarter under them: they are `lower` in it.
 */
function slideLine({ properties, runs }: Paragraph): {
  readonly properties: Paragraph['properties'];
  readonly lower: number;
  readonly raised: number;
} {
  if (properties.spacingLineRule !== 'auto') return { properties, lower: 0, raised: 0 };
  const bullets = runs.filter((run) => run.listMarker === true);
  const words = runs.filter((run) => run.listMarker !== true).map((run) => run.properties);
  const line = singleLineInWord(words.length > 0 ? words : [properties.runProperties]);
  if (!line) return { properties, lower: 0, raised: 0 };
  const share = properties.spacingLine ?? DEFAULT_PARA.spacingLine;
  const multiple = (share * SLIDE_LINE * line.size) / (line.above + line.below);
  let [above, below, picture] = [line.above, line.below, 0];
  for (const { text, properties: own, inlineImage } of bullets) {
    picture = Math.max(picture, inlineImage?.height ?? 0);
    // The tab after a bullet, or its blanks, make no line higher.
    const shown = [...text.trim()];
    const bullet = shown.length > 0 ? singleLineInWord([own], shown) : undefined;
    above = Math.max(above, bullet?.above ?? 0);
    below = Math.max(below, bullet?.below ?? 0);
  }
  const times = multiple / DEFAULT_PARA.spacingLine;
  // More lines than one are more lines of the text, not of a picture in it.
  const raised = times * (above + below - line.above - line.below) + Math.max(0, picture - above);
  const inWord = Math.min(1, times) * line.above;
  const single = SLIDE_LINE * line.size;
  const onSlide = Math.max(
    ...(words.length > 0 ? words : [properties.runProperties]).map((own) =>
      slideBaseline(
        {
          family: own?.fontFamily?.ascii ?? '',
          bold: own?.bold === true,
          italic: own?.italic === true,
        },
        own?.fontSizePt ?? 0,
      ),
    ),
  );
  const height = (share / DEFAULT_PARA.spacingLine) * single;
  const lower = height - spacedDescent(single - onSlide, single, height) - inWord;
  return {
    properties: { ...properties, spacingLine: pt(multiple) },
    lower: Math.max(0, lower),
    raised,
  };
}

/**
 * How high Word sets a line of text of these properties, in points above the
 * baseline and below it, and the size of the largest.
 *
 * @param texts   The properties of the runs on the line.
 * @param symbols Characters among them. One a face lacks stands on the line of
 *   the face Word draws it in.
 * @returns The line, or `undefined` where Word's is known of no face of them.
 */
function singleLineInWord(
  texts: ReadonlyArray<RunProperties | undefined>,
  symbols: ReadonlyArray<string> = [],
): { readonly size: number; readonly above: number; readonly below: number } | undefined {
  let [size, above, below] = [0, 0, 0];
  for (const text of texts) {
    const face = text?.fontFamily?.ascii;
    if (face === undefined || text?.fontSizePt === undefined) continue;
    const faces: Array<string | undefined> = [face];
    for (const symbol of symbols) {
      const cp = symbol.codePointAt(0)!;
      if (wordFaceLacksSymbol(face, cp) === true) faces.push(wordSymbolFallbackOf(cp));
    }
    for (const name of faces) {
      const line = name === undefined ? undefined : wordLineOf(name, text.bold, text.italic);
      if (!line) continue;
      size = Math.max(size, text.fontSizePt);
      above = Math.max(above, line.above * text.fontSizePt);
      below = Math.max(below, line.below * text.fontSizePt);
    }
  }
  return size > 0 ? { size, above, below } : undefined;
}

/**
 * Blocks whose spaces add up, stated for Word, which takes the larger of the
 * space after a paragraph and the one before the next: the first of the two
 * paragraphs is given both, and what brings the lines of the second to where
 * the slide has them. The first line of all is its caller's.
 */
function spacesAddedUp(blocks: ReadonlyArray<StatedBlock>): ReadonlyArray<BodyElement> {
  const out = blocks.map(({ el }) => el);
  for (let i = 1; i < out.length; i++) {
    const [above, below] = [out[i - 1]!, out[i]!];
    if (above.kind !== 'paragraph' || below.kind !== 'paragraph') continue;
    const after = above.paragraph.properties.spacingAfter ?? 0;
    const before = below.paragraph.properties.spacingBefore ?? 0;
    const moved = blocks[i]!.lower - blocks[i]!.raised - blocks[i - 1]!.lower;
    if (moved === 0 && (after <= 0 || before <= 0)) continue;
    out[i - 1] = respaced(above, { spacingAfter: pt(Math.max(0, after + before + moved)) });
    out[i] = respaced(below, { spacingBefore: pt(0) });
  }
  return out;
}

/**
 * The blocks of a cell of a slide's or a sheet's table. Their lines stay where
 * Word has them: what brought them lower would make the row higher.
 */
function cellBlocks(
  content: ReadonlyArray<BodyElement>,
  state: WriteState,
): ReadonlyArray<BodyElement> {
  const stated = slideBlocks(content, state).map((block) => ({ ...block, lower: 0 }));
  const blocks = [...spacesAddedUp(stated)];
  const first = blocks[0];
  const before = first?.kind === 'paragraph' && first.paragraph.properties.spacingBefore;
  if (first?.kind === 'paragraph' && before) {
    blocks[0] = respaced(first, { spacingBefore: pt(Math.max(0, before - stated[0]!.raised)) });
  }
  return blocks;
}

function respaced(
  el: Extract<BodyElement, { kind: 'paragraph' }>,
  spaces: Pick<ParagraphProperties, 'spacingBefore' | 'spacingAfter'>,
): BodyElement {
  const { paragraph } = el;
  return { ...el, paragraph: { ...paragraph, properties: { ...paragraph.properties, ...spaces } } };
}

const ruleWidth = (b: Border | undefined): number =>
  !b || b.style === 'none' ? 0 : (b.width ?? 0.5);

/**
 * The width of the rule at each edge of a slide's table's rows, its top first and
 * its foot last: the widest any cell has there. Between two cells merged down there
 * is none.
 */
function rowRules({ rows }: Table): Array<number> {
  return Array.from({ length: rows.length + 1 }, (_, edge) => {
    const under = (rows[edge]?.cells ?? [])
      .filter(({ properties: { merge } }) => merge !== 'middle' && merge !== 'end')
      .map((c) => c.properties.borders?.top);
    const over = (rows[edge - 1]?.cells ?? [])
      .filter(({ properties: { merge } }) => merge !== 'start' && merge !== 'middle')
      .map((c) => c.properties.borders?.bottom);
    return Math.max(0, ...[...under, ...over].map(ruleWidth));
  });
}

/**
 * A slide's table with the room in it that Word gives its rules. On a slide a
 * rule lies on the edge between two rows, half its width in each, and takes none.
 * In Word it lies in the row under that edge, over the row's text, and counts on
 * top of the least height the row states: 29 rows of 15.5 pt under rules of 1 pt
 * ended 20 pt lower than workarea.ppt's. So a row states its height, and the
 * margins of its cells above and below their text, less half the rule there.
 */
function withRoomForRules(table: Table): Table {
  const rules = rowRules(table);
  if (rules.every((w) => w === 0)) return table;
  const rows = table.rows.map((row, r): TableRow => {
    const [over, under] = [rules[r]! / 2, rules[r + 1]! / 2];
    const { height } = row.properties;
    return {
      properties: {
        ...row.properties,
        ...(height !== undefined ? { height: pt(height - over - under) } : {}),
      },
      cells: row.cells.map((cell) => {
        const { margins } = cell.properties;
        const top = (margins?.top ?? 0) - over;
        const bottom = (margins?.bottom ?? 0) - under;
        // What one margin has too little of, the other gives.
        return {
          ...cell,
          properties: {
            ...cell.properties,
            margins: {
              ...margins,
              top: pt(Math.max(0, top + Math.min(0, bottom))),
              bottom: pt(Math.max(0, bottom + Math.min(0, top))),
            },
          },
        };
      }),
    };
  });
  const { float } = table.properties;
  const down = float?.posV?.offsetPt;
  const raised =
    float?.posV && down !== undefined
      ? { float: { ...float, posV: { ...float.posV, offsetPt: pt(down - rules[0]! / 2) } } }
      : {};
  return { ...table, rows, properties: { ...table.properties, ...raised } };
}

/**
 * §17.4.81 — a slide's table with the heights of its rows less the margins of their
 * cells: on a slide a row's height is the whole row's, and Word stands both margins
 * on top of a least height. Its rows came out 7.2 pt too high each, where their text
 * was not higher yet.
 */
function withHeightsLessMargins(table: Table): Table {
  const rows = table.rows.map((row): TableRow => {
    const { height } = row.properties;
    if (height === undefined) return row;
    const margins = row.cells
      .filter(({ properties: { merge } }) => merge !== 'middle' && merge !== 'end')
      .map((c) => c.properties.margins);
    const top = Math.max(0, ...margins.map((m) => m?.top ?? 0));
    const bottom = Math.max(0, ...margins.map((m) => m?.bottom ?? 0));
    return {
      ...row,
      properties: { ...row.properties, height: pt(Math.max(0, height - top - bottom)) },
    };
  });
  return { ...table, rows };
}

/**
 * A slide's table as Word is to be told of it. Its columns keep the widths of
 * its grid whatever its cells hold, and its edge stands at its place: in a
 * document of no stated mode Word stands the first cell's text there, and takes
 * the number written for a twip past the distance.
 */
function slideTableProperties(table: Table): TableProperties {
  const { properties, rows } = table;
  const { float } = properties;
  const across = float?.posH?.offsetPt;
  const down = float?.posV?.offsetPt;
  const margin =
    rows[0]?.cells[0]?.properties.margins?.left ?? properties.defaultCellMargins?.left ?? 0;
  return {
    layout: 'fixed',
    ...properties,
    ...(float
      ? {
          float: {
            ...float,
            ...(float.posH && across !== undefined
              ? { posH: { ...float.posH, offsetPt: pt(across + margin + 1 / 20) } }
              : {}),
            ...(float.posV && down !== undefined
              ? { posV: { ...float.posV, offsetPt: pt(down + 1 / 20) } }
              : {}),
          },
        }
      : {}),
  };
}

// A shape's text as a `wps:bodyPr` says it, where that says a thing otherwise
// than the document the shape was read from.
function boxTextOf(shape: ShapeBlock, state: WriteState): ShapeTextBody | undefined {
  const { text } = shape;
  if (text === undefined) return undefined;
  // VML's text runs up or down the PAGE however its box is turned. In a box
  // turned the same way, DrawingML's level text does.
  const turned = (((shape.transform?.rotation60k ?? 0) / 60000) % 360) + 360;
  const along = text.vertical === undefined ? undefined : text.vertical === 'vert270' ? 270 : 90;
  if (shape.vml === true && turned % 360 === along && shape.transform?.flipV !== true) {
    const { vertical: _vertical, upright: _upright, ...level } = text;
    return level;
  }
  if (!setByDrawingEngine(text, state)) return text;
  const lower = slideBlocks(text.content, state).at(-1)?.lower ?? 0;
  if (text.autoFit === true) return lower > 0 ? withLessUnder(text, lower) : text;
  // Text the drawing engine sets is not cut at its insets, and Word cuts a text
  // box's: the copy keeps only as much of them as gives the text its place. Down
  // the box, that is; text on its side has its lines' ends there.
  if (text.vertical !== undefined) return text;
  const top = text.insetTop ?? DEFAULT_INSET_TB_PT;
  const bottom = text.insetBottom ?? DEFAULT_INSET_TB_PT;
  // What brought the words of the last line down in it stands over the text,
  // and would lift one that ends at the foot of its box, or half of it a centred one.
  if (text.anchor === 'b') return withLessUnder({ ...text, insetTop: pt(0) }, lower);
  if (text.anchor !== 'ctr') return { ...text, insetTop: pt(top), insetBottom: pt(0) };
  const over = top - bottom + lower;
  return { ...text, insetTop: pt(Math.max(0, over)), insetBottom: pt(Math.max(0, -over)) };
}

/** A box's text with so much less room under it, as far as there is any. */
function withLessUnder(text: ShapeTextBody, less: number): ShapeTextBody {
  const under = text.insetBottom ?? DEFAULT_INSET_TB_PT;
  return { ...text, insetBottom: pt(Math.max(0, under - less)) };
}

/**
 * A shape whose text does not wrap (`wrap="none"`) as a box of Word's that
 * leaves its words where a slide sets them. Word makes such a box as wide as its
 * longest line and leaves its left side where it is: words centred in it stood
 * at its left, and its fill ended with them. A box with room for every line
 * looks the same wrapped, and so does one without words: it is written as one
 * that wraps, and
 *
 * - where the words need the room of its insets too, these give way, on the side
 *   or the sides the words run out to;
 * - where they need more than the whole box, one that shows nothing but them is
 *   written as wide as they need. Word leaves it in its place past the page's
 *   sides as well (our probe bxe15).
 *
 * What is left does not wrap: words too wide for a box that shows itself or that
 * stands in a group, and those that start at the left, where Word's side is the
 * slide's.
 */
function withRoomForWords(shape: ShapeBlock, state: WriteState): ShapeBlock {
  const { text, line, float, width } = shape;
  if (!text || text.noWrap !== true || !setByDrawingEngine(text, state)) return shape;
  const { noWrap: _noWrap, ...wrapped } = text;
  if (text.content.every(isEmptyParagraph)) return { ...shape, text: wrapped };
  // Words centred by their own bounds, set along the box or bent are not placed
  // by its sides.
  if (text.anchorCtr || text.vertical || text.warp) return shape;
  const rect = shapeTextRect(shape.geometry, width, shape.height);
  // Word counts the insets from the inner edge of the outline: they reach at
  // least as far in as the outline does.
  const drawn = line !== undefined && line.fill !== 'none';
  const least = drawn ? (line.width ?? DEFAULT_LINE_PT) / 2 : 0;
  const left = Math.max(least, text.insetLeft ?? DEFAULT_INSET_LR_PT);
  const right = Math.max(least, text.insetRight ?? DEFAULT_INSET_LR_PT);
  const lines = text.content.map((el) =>
    el.kind === 'paragraph'
      ? { width: atMostWide(el.paragraph), side: sideOf(el.paragraph) }
      : { width: Infinity, side: undefined },
  );
  const room = width - (rect ? rect.left + rect.right : 0) - left - right;
  const short = Math.max(0, ...lines.map((each) => each.width)) - room;
  if (short <= 0) return { ...shape, text: wrapped };
  const [side, ...others] = new Set(lines.map((each) => each.side));
  if (side === undefined || others.length > 0 || !Number.isFinite(short)) return shape;
  const over = { left: 0, center: short / 2, right: short }[side];
  if (left - over >= least && right - (short - over) >= least) {
    const insets = { insetLeft: pt(left - over), insetRight: pt(right - (short - over)) };
    return { ...shape, text: { ...wrapped, ...insets } };
  }
  const offset = float?.posH?.offsetPt;
  if (side === 'left' || !showsWordsAlone(shape) || offset === undefined) return shape;
  if (width + short > MOST_WIDE_PT) return shape;
  return {
    ...shape,
    width: pt(width + short),
    float: { ...float!, posH: { ...float!.posH!, offsetPt: pt(offset - over) } },
    text: wrapped,
  };
}

/**
 * A box of a slide with the height its lines need. A slide shows the lines that
 * run over the foot of their box, or over both ends of one they are centred in;
 * Word cuts them there, and has centred ones and those at the foot begin at the
 * top (our probe bxf0). So a box that shows nothing but its words is written
 * higher, to the side or the sides they run out to: they stand where they stood,
 * whole. Word leaves it in its place past the page's edge as well. One that
 * shows itself, is turned or stands in a group stays as it is.
 *
 * How many lines there are is not known without a face to measure with, and is
 * counted high (see {@link atMostWideLetter}).
 */
function withRoomForLines(shape: ShapeBlock, state: WriteState): ShapeBlock {
  const { text, float, height, width } = shape;
  const offset = float?.posV?.offsetPt;
  if (!text || !state.onSlides || offset === undefined || !showsWordsAlone(shape)) return shape;
  if (text.vertical || text.warp) return shape;
  const across = (text.insetLeft ?? DEFAULT_INSET_LR_PT) + (text.insetRight ?? DEFAULT_INSET_LR_PT);
  const wide = text.noWrap === true ? Infinity : width - across;
  const heights = boxContentOf(text, state).map((el) =>
    el.kind === 'paragraph' ? atMostHigh(el.paragraph, wide) : 0,
  );
  const stated = boxTextOf(shape, state) ?? text;
  const down =
    (stated.insetTop ?? DEFAULT_INSET_TB_PT) + (stated.insetBottom ?? DEFAULT_INSET_TB_PT);
  const short = heights.reduce((sum, h) => sum + h, 0) + down - height;
  if (short <= 0 || height + short > MOST_WIDE_PT) return shape;
  const over = { t: 0, ctr: short / 2, b: short }[text.anchor ?? 't'];
  return {
    ...shape,
    height: pt(height + short),
    float: { ...float!, posV: { ...float!.posV!, offsetPt: pt(offset - over) } },
  };
}

/** Whether a drawing stands level and shows nothing but the words in it. */
function showsWordsAlone({
  fill,
  line,
  shadow,
  transform,
  geometry,
  width,
  height,
}: ShapeBlock): boolean {
  return (
    fill.kind === 'none' &&
    (line === undefined || line.fill === 'none') &&
    !shadow &&
    !transform?.rotation60k &&
    !shapeTextRect(geometry, width, height)
  );
}

/** Whether a block is a paragraph that shows nothing. */
function isEmptyParagraph(block: BodyElement): boolean {
  if (block.kind !== 'paragraph') return false;
  return block.paragraph.runs.every((run) => run.text === '' && !run.inlineImage);
}

/** The widest a drawing of Word's can be: 22 inches, as its pages. */
const MOST_WIDE_PT = 22 * 72;

/** The side of its box that a paragraph's lines stand at, or its middle; none for one set to both. */
function sideOf({ properties }: Paragraph): 'left' | 'center' | 'right' | undefined {
  const { alignment = 'left', bidi } = properties;
  if (alignment === 'center') return 'center';
  return bidi !== true && (alignment === 'left' || alignment === 'right') ? alignment : undefined;
}

/**
 * A width in points that the lines of a paragraph stay within, its indents
 * included. The writer has no faces to measure with: it goes by the widths of
 * the standard ones, and by a quarter more for a face that is none of them,
 * which Verdana needs and Calibri does not. What it cannot tell the width of is
 * as wide as can be.
 */
function atMostWide({ properties, runs }: Paragraph): number {
  let [line, widest] = [0, 0];
  for (const run of runs) {
    const { fontSizePt, letterSpacingPt = 0, caps, smallCaps } = run.properties;
    if (fontSizePt === undefined || run.inlineImage || run.text.includes('\t')) return Infinity;
    const wide = atMostWideLetter(run.properties);
    for (const char of caps || smallCaps ? run.text.toUpperCase() : run.text) {
      line = char === '\n' ? 0 : line + wide(char) * fontSizePt + Math.max(0, letterSpacingPt);
      widest = Math.max(widest, line);
    }
  }
  const { indentLeft = 0, indentRight = 0, indentFirstLine = 0 } = properties;
  return widest + Math.max(0, indentLeft) + Math.max(0, indentRight) + Math.max(0, indentFirstLine);
}

/**
 * A height in points that a slide's paragraph stays within in lines so wide, its
 * spaces included: its lines broken by the widths {@link atMostWide} goes by.
 */
function atMostHigh({ properties, runs }: Paragraph, widePt: number): number {
  const { indentLeft = 0, indentRight = 0, indentFirstLine = 0, spacingLineRule } = properties;
  const room = Math.max(1, widePt - Math.max(0, indentLeft) - Math.max(0, indentRight));
  let [lines, line, word] = [1, Math.max(0, indentFirstLine), 0];
  const put = (width: number): void => {
    word += width;
    if (line + word <= room) return;
    // The word goes to the next line, and over as many as it is long.
    if (line > 0) lines++;
    line = 0;
    while (word > room) [lines, word] = [lines + 1, word - room];
  };
  const endWord = (blank = 0): void => {
    [line, word] = [line + word + blank, 0];
  };
  for (const { text, properties: own, listMarker } of runs) {
    // The bullet hangs in the indent.
    if (listMarker === true) continue;
    const size = own.fontSizePt ?? DEFAULT_SLIDE_SIZE_PT;
    const letter = atMostWideLetter(own);
    const spaced = Math.max(0, own.letterSpacingPt ?? 0);
    for (const char of own.caps || own.smallCaps ? text.toUpperCase() : text) {
      if (char === '\n') [lines, line, word] = [lines + 1, 0, 0];
      else if (char === '\t') endWord(FARTHEST_TAB_PT);
      else if (/\s/u.test(char)) endWord(letter(char) * size + spaced);
      else {
        put(letter(char) * size + spaced);
        if (char === '-' || char > '\u2e7f') endWord();
      }
    }
  }
  const words = runs.map((run) => run.properties);
  const own = words.length > 0 ? words : [properties.runProperties];
  const inWord = singleLineInWord(own);
  const size = Math.max(...own.map((each) => each?.fontSizePt ?? DEFAULT_SLIDE_SIZE_PT));
  const { spacingLine = DEFAULT_PARA.spacingLine } = properties;
  const each =
    spacingLineRule === 'exact'
      ? spacingLine
      : (spacingLine / DEFAULT_PARA.spacingLine) *
        (inWord ? inWord.above + inWord.below : TALLEST_LINE * size);
  return (
    lines * each +
    Math.max(0, properties.spacingBefore ?? 0) +
    Math.max(0, properties.spacingAfter ?? 0)
  );
}

/** How high a line of any face is at the most, in shares of its size. */
const TALLEST_LINE = 1.6;

/** §21.1.2.1.1 — how far a tab goes at the most, where a text states no stops: an inch. */
const FARTHEST_TAB_PT = 72;

/** §21.1.2.3.9 `@sz` — a slide's words where nothing states their size. */
const DEFAULT_SLIDE_SIZE_PT = 18;

/** How wide a letter is at the most in a run's face, in shares of the size. */
function atMostWideLetter({ fontFamily, bold }: RunProperties): (char: string) => number {
  const family = (fontFamily?.ascii ?? '').trim();
  const measured = /^(?:arial|helvetica|times new roman|times|courier new|courier)$/iu.test(family);
  const even = !measured && /mono|consol|menlo|monaco|code|typewriter|courier/iu.test(family);
  const face = (measured && standardFace(bold ? `${family} Bold` : family)) || undefined;
  const standard = face ?? (bold ? 'Helvetica-Bold' : 'Helvetica');
  // A fiftieth for the face that stands in for a measured one.
  const share = (measured ? 1.02 : 1.25) / 1000;
  return (char) => {
    const width = standardWidth(standard, -1, char);
    return width === undefined ? 1.2 : even ? 0.62 : width * share;
  };
}

// §21.1.2.1.1 `@tIns`/`@bIns`, `@lIns`/`@rIns` — what they are where the text
// states none.
const DEFAULT_INSET_TB_PT = 3.6;
const DEFAULT_INSET_LR_PT = 7.2;

/**
 * A box's insets as Word counts them, from the inner edge of its outline. The
 * drawing engine counts them from the box's own edge, half the line further out.
 */
function insideOutline(
  text: ShapeTextBody | undefined,
  line: ShapeLine | undefined,
  state: WriteState,
): ShapeTextBody | undefined {
  if (!text || !setByDrawingEngine(text, state) || !line || line.fill === 'none') return text;
  const half = (line.width ?? DEFAULT_LINE_PT) / 2;
  const within = (inset: number): Pt => pt(Math.max(0, inset - half));
  return {
    ...text,
    insetLeft: within(text.insetLeft ?? DEFAULT_INSET_LR_PT),
    insetTop: within(text.insetTop ?? DEFAULT_INSET_TB_PT),
    insetRight: within(text.insetRight ?? DEFAULT_INSET_LR_PT),
    insetBottom: within(text.insetBottom ?? DEFAULT_INSET_TB_PT),
  };
}

// §20.1.2.2.24 `a:ln@w` — how wide an outline is that does not say.
const DEFAULT_LINE_PT = 0.75;

/** Whether a text is the drawing engine's: a diagram's, a locked canvas's, a deck's, a sheet's. */
function setByDrawingEngine(text: ShapeTextBody, state: WriteState): boolean {
  return text.insetFromEdge === true || state.drawnText;
}

function bodyPrXml(text: ShapeTextBody | undefined, tag = 'wps:bodyPr'): string {
  if (!text) return `<${tag}/>`;
  const ins = (v: number | undefined, name: string): string =>
    v !== undefined ? ` ${name}="${Math.round(v * EMU_PER_PT)}"` : '';
  const anchor = text.anchor ? ` anchor="${text.anchor}"` : '';
  // Word makes a box that does not wrap as wide as its longest line. A locked
  // canvas's text leaves its box as wide as it states, and so must its copy.
  const keeps = text.insetFromEdge === true && tag === 'wps:bodyPr';
  const wrap = text.noWrap === true && !keeps ? ' wrap="none"' : '';
  // §20.1.10.83 — the reader keeps 'vert270' and reads every other stacked
  // mode as 'vert'; §20.1.10.55 upright text; §20.1.10.28 a box that grows to
  // its text, which went back a box of its stated height.
  const vert = text.vertical ? ` vert="${text.vertical}"` : '';
  const upright = text.upright === true ? ' upright="1"' : '';
  const centred = text.anchorCtr === true ? ' anchorCtr="1"' : '';
  const turned = text.rotation60k !== undefined ? ` rot="${String(text.rotation60k)}"` : '';
  const columns = text.columns
    ? ` numCol="${String(text.columns.count)}"` +
      ins(text.columns.gap, 'spcCol') +
      (text.columns.rightToLeft === true ? ' rtlCol="1"' : '')
    : '';
  // `@vertOverflow` / `@horzOverflow` — the text that stops at its box.
  const clip = text.overflowClip;
  const clipped =
    (clip?.vertical === true || clip?.ellipsis === true
      ? ` vertOverflow="${clip.ellipsis === true ? 'ellipsis' : 'clip'}"`
      : '') + (clip?.horizontal === true ? ' horzOverflow="clip"' : '');
  // §20.1.9.19 — WordArt: the curve its text is bent through.
  const { warp } = text;
  const adjust =
    warp?.adjust !== undefined ? `<a:gd name="adj" fmla="val ${String(warp.adjust)}"/>` : '';
  const preset = warp?.preset;
  const inner =
    (preset !== undefined
      ? `<a:prstTxWarp prst="${escapeAttr(preset)}"><a:avLst>${adjust}</a:avLst></a:prstTxWarp>`
      : '') +
    (text.autoFit === true
      ? '<a:spAutoFit/>'
      : text.shrinkToFit !== undefined && text.shrinkToFit !== false
        ? '<a:normAutofit/>'
        : '') +
    (text.cameraTurn60k !== undefined
      ? '<a:scene3d><a:camera prst="orthographicFront">' +
        `<a:rot lat="0" lon="0" rev="${String(FULL_TURN_60K - text.cameraTurn60k)}"/></a:camera>` +
        '<a:lightRig rig="threePt" dir="t"/></a:scene3d>'
      : '');
  return (
    `<${tag}` +
    turned +
    clipped +
    vert +
    wrap +
    ins(text.insetLeft, 'lIns') +
    ins(text.insetTop, 'tIns') +
    ins(text.insetRight, 'rIns') +
    ins(text.insetBottom, 'bIns') +
    columns +
    anchor +
    centred +
    upright +
    (inner !== '' ? `>${inner}</${tag}>` : '/>')
  );
}

// The media FILE is content-addressed and shared across parts; the rId is
// allocated within the CURRENT part's scope (OPC §9.3).
function mediaRelId(resource: ResourceId, state: WriteState, scope: PartScope): string | undefined {
  // Per-part rId reuse: same resource referenced twice in one part → one rId.
  const existingRel = scope.relIdByResource.get(resource);
  if (existingRel !== undefined) return existingRel;

  // Shared media file (content-addressed): create once per distinct resource.
  let target = state.mediaFileByResource.get(resource);
  if (target === undefined) {
    const bytes = state.resources.get(resource);
    if (!bytes) return undefined;
    const info = mediaInfo(bytes);
    if (!info) return undefined;
    const n = state.mediaParts.length + 1;
    target = `media/image${n}.${info.ext}`;
    state.mediaParts.push({ path: `word/${target}`, data: bytes, contentType: info.contentType });
    state.mediaFileByResource.set(resource, target);
  }

  const relId = `rId${++scope.relSeq}`;
  scope.rels.push({ id: relId, type: REL_IMAGE, target, targetMode: 'Internal' });
  scope.relIdByResource.set(resource, relId);
  return relId;
}

/**
 * Whether the table to write names a style to stand apart ({@link WRITTEN_TABLE_STYLES}). Two `w:tbl` one
 * right after the other are one table to Word and to LibreOffice, unless their
 * styles differ ([MS-DOC] 2.4.3). The styles themselves are not written: what
 * they give is on the cells. So of tables that stood apart every second names an
 * empty one: a Word document's, whose styles differ, and any other source's.
 *
 * @param out   What is written before it.
 * @param table The table.
 * @param state The state of the writing, which knows the table before.
 */
function standsApart(out: ReadonlyArray<string>, table: Table, state: WriteState): boolean {
  const before = state.tableBefore;
  if (!before || out[out.length - 1] !== before.xml) return false;
  const joined =
    state.typesetByWord && before.table.properties.styleId === table.properties.styleId;
  return joined ? before.styled : !before.styled;
}

// §17.4 — w:tbl: properties, the column grid, then rows. Cell content recurses
// through emitBlock, so nested tables and per-cell paragraphs round-trip.
function tableXml(
  table: Table,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
  style?: WrittenTableStyle,
): string {
  // §17.4.1 — of a table that reads from right to left the file holds the cell
  // drawn rightmost first, the model the leftmost.
  if (table.properties.rightToLeft) {
    table = {
      ...table,
      grid: [...table.grid].reverse(),
      rows: table.rows.map((row) => ({ ...row, cells: [...row.cells].reverse() })),
    };
  }
  if (state.onSlides) table = withHeightsLessMargins(withRoomForRules(table));
  const grid = table.grid.map((w) => `<w:gridCol w:w="${twips(w)}"/>`).join('');
  const rows = table.rows.map((row) => rowXml(row, table.grid, losses, state, scope)).join('');
  const properties = state.drawnText ? slideTableProperties(table) : table.properties;
  return `<w:tbl>${tblPrXml(properties, style)}<w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl>`;
}

/**
 * §17.4.60 — `w:tblPr`. CT_Tbl declares it `minOccurs="1"`: a table states its
 * properties even when it has none to state, and Word refuses to open a file
 * whose `w:tbl` opens straight into its grid. Nothing else in the wild writes
 * one without it — 5432 tables across the LibreOffice, Word and POI corpora,
 * every one of them with a `w:tblPr` — and it went unnoticed here because a
 * table read from a real document always carries SOMETHING (a width, a border,
 * an alignment). One reconstructed from a PDF's glyph positions carries none of
 * it, so `Ream.parse(pdf).convert('docx')` wrote a document Word turned away.
 */
function tblPrXml(p: TableProperties, style?: WrittenTableStyle): string {
  const out: Array<string> = [];
  if (style) out.push(`<w:tblStyle w:val="${style}"/>`);
  if (p.float) out.push(tblpPrXml(p.float));
  if (p.float?.noOverlap) out.push('<w:tblOverlap w:val="never"/>');
  if (p.rightToLeft) out.push('<w:bidiVisual/>');
  if (p.widthType !== undefined) {
    const w =
      p.widthType === 'pct'
        ? Math.round((p.widthFraction ?? 0) * 5000)
        : p.widthPt !== undefined
          ? twips(p.widthPt)
          : 0;
    out.push(`<w:tblW w:w="${w}" w:type="${p.widthType}"/>`);
  }
  if (p.alignment && p.alignment !== 'left') out.push(`<w:jc w:val="${p.alignment}"/>`);
  // §17.4.65 — how far in from the margin the table stands, which the model
  // carried and the writer never wrote: every table a PDF set in from its
  // margin came back against it.
  // A stated 0 is written too: LibreOffice hangs the first cell's text at the
  // margin, as Word before 2013 does, only where the table or its style does.
  if (p.indentPt !== undefined) {
    out.push(`<w:tblInd w:w="${twips(p.indentPt)}" w:type="dxa"/>`);
  }
  const borders = bordersXml('w:tblBorders', p.borders);
  if (borders) out.push(borders);
  // §17.4.53 — a FIXED table is laid out by its grid and nothing else. Left
  // unsaid, a reader sizes the columns to their contents, and a receipt's
  // last column came back too narrow for the number it was ruled to hold.
  if (p.layout === 'fixed') out.push('<w:tblLayout w:type="fixed"/>');
  const margins = cellMarginsXml('w:tblCellMar', p.defaultCellMargins);
  if (margins) out.push(margins);
  return `<w:tblPr>${out.join('')}</w:tblPr>`;
}

/**
 * §17.4.58 `w:tblpPr` — where a floating table stands: the column, the text
 * area or the page across, the paragraph, the text area or the page down, an
 * offset from each or an alignment to it, and the stand-off its text keeps.
 */
function tblpPrXml(f: FloatAnchor): string {
  const { posH, posV, wrapDist } = f;
  const attr = (name: string, value: number | string | undefined): string =>
    value === undefined || value === 0 ? '' : ` w:${name}="${String(value)}"`;
  const away = (d: number | undefined): number | undefined =>
    d === undefined ? undefined : twips(d);
  const named = (from: string | undefined): string =>
    from === 'page' || from === 'margin' ? from : 'text';
  return (
    '<w:tblpPr' +
    attr('leftFromText', away(wrapDist?.leftPt)) +
    attr('rightFromText', away(wrapDist?.rightPt)) +
    attr('topFromText', away(wrapDist?.topPt)) +
    attr('bottomFromText', away(wrapDist?.bottomPt)) +
    attr('vertAnchor', named(posV?.relativeFrom)) +
    attr('horzAnchor', named(posH?.relativeFrom)) +
    (posH?.align !== undefined
      ? attr('tblpXSpec', posH.align)
      : attr('tblpX', away(posH?.offsetPt))) +
    (posV?.align !== undefined
      ? attr('tblpYSpec', posV.align)
      : attr('tblpY', away(posV?.offsetPt))) +
    '/>'
  );
}

function rowXml(
  row: TableRow,
  grid: Table['grid'],
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const trPr: Array<string> = [];
  // §17.4.14 — the grid columns the row leaves empty before its first cell, and
  // (§17.4.86) how wide they are together, which Word writes beside their count.
  const before = row.properties.gridBefore ?? 0;
  if (before > 0) {
    const widthPt = grid.slice(0, before).reduce((sum, w) => sum + w, 0);
    trPr.push(`<w:gridBefore w:val="${String(before)}"/>`);
    trPr.push(`<w:wBefore w:w="${String(twips(widthPt))}" w:type="dxa"/>`);
  }
  // §17.4.15, §17.4.85 — and those after its last one, where the row said so.
  // Left unsaid, LibreOffice drew the row out to the grid's end:
  // tdf104061_tableSectionColumns.docx's third table came back 16pt wider. Said
  // of a row that did not, it moves the cells: gridbefore.docx's second row.
  const after = row.properties.gridAfter ?? 0;
  if (after > 0) {
    const widthPt = grid.slice(Math.max(0, grid.length - after)).reduce((sum, w) => sum + w, 0);
    trPr.push(`<w:gridAfter w:val="${String(after)}"/>`);
    trPr.push(`<w:wAfter w:w="${String(twips(widthPt))}" w:type="dxa"/>`);
  }
  if (row.properties.height !== undefined) {
    const rule = row.properties.heightRule ?? 'atLeast';
    trPr.push(`<w:trHeight w:val="${twips(row.properties.height)}" w:hRule="${rule}"/>`);
  }
  if (row.properties.isHeader) trPr.push('<w:tblHeader/>');
  if (row.properties.cantSplit) trPr.push('<w:cantSplit/>');
  // §17.4.20 — the row's mark hidden, without which Word prints the empty row.
  if (row.properties.hidden) trPr.push('<w:hidden/>');
  if (row.properties.alignment) trPr.push(`<w:jc w:val="${row.properties.alignment}"/>`);
  const trPrXml = trPr.length > 0 ? `<w:trPr>${trPr.join('')}</w:trPr>` : '';
  const cells = row.cells.map((cell) => cellXml(cell, losses, state, scope)).join('');
  return `<w:tr>${trPrXml}${cells}</w:tr>`;
}

/**
 * §17.4.66 — a cell's text ends in a paragraph, and a text box's: one that holds
 * nothing gets an empty one, one that ends in a table a line a point high under it.
 */
function endInParagraph(content: Array<string>): void {
  const last = content.at(-1);
  if (last === undefined) content.push('<w:p/>');
  else if (last.endsWith('</w:tbl>')) content.push(POINT_HIGH_PARAGRAPH);
}

const POINT_HIGH_PARAGRAPH =
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>';

function cellXml(
  cell: TableCell,
  losses: Array<Loss>,
  state: WriteState,
  scope: PartScope,
): string {
  const turnsHere = quarterTurn(cell.properties.turnedText);
  if (cell.properties.turnedText && !turnsHere) {
    losses.push({
      severity: 'degraded',
      feature: FEATURES.cellFormatting,
      detail:
        'a cell’s text turned by less than a quarter, or stacked, is set level in a Word table',
    });
  }
  if (cell.properties.turnedText) cell = wordTurned(cell, turnsHere);
  const content: Array<string> = [];
  const { columnPt } = scope;
  scope.columnPt = undefined;
  const blocks = state.drawnText ? cellBlocks(cell.content, state) : cell.content;
  emitBlocks(content, blocks, losses, state, scope);
  scope.columnPt = columnPt;
  endInParagraph(content);
  for (const [key, what] of CELL_LOSSES) {
    if (cell.properties[key] === undefined || cell.properties[key] === false) continue;
    losses.push({ severity: 'degraded', feature: FEATURES.cellFormatting, detail: what });
  }
  return `<w:tc>${tcPrXml(cell.properties)}${content.join('')}</w:tc>`;
}

/** What a spreadsheet's or a deck's cell shows that a Word table has nothing for. */
const CELL_LOSSES: ReadonlyArray<[keyof CellProperties, string]> = [
  ['dataBar', 'a data bar is not drawn in a Word table'],
  ['icon', 'a conditional format’s icon is not drawn in a Word table'],
  ['sparkline', 'a sparkline is not drawn in a Word table'],
  ['showHashes', 'a cell shown as a row of # shows its number in a Word table'],
  ['stacked', 'a cell’s letters stacked one under another run along its line in a Word table'],
];

/** A worksheet cell's quarter turn as a Word cell has it, or undefined for any other. */
function quarterTurn(text: TurnedCellText | undefined): 'vert' | 'vert270' | undefined {
  return text?.turn === 90 ? 'vert270' : text?.turn === -90 ? 'vert' : undefined;
}

/**
 * A worksheet cell with turned text as a Word table has it. Turned through a
 * quarter, its lines stand where they stood along the cell, and Word's vertical
 * alignment, which counts from the side their tops face, is the sheet's
 * horizontal one. At any other angle the text is level and aligned as stated.
 */
function wordTurned(cell: TableCell, textDirection: 'vert' | 'vert270' | undefined): TableCell {
  const { across } = cell.properties.turnedText!;
  if (textDirection) {
    const first = textDirection === 'vert' ? 'right' : 'left';
    const verticalAlign = across === 'center' ? 'center' : across === first ? 'top' : 'bottom';
    return { ...cell, properties: { ...cell.properties, textDirection, verticalAlign } };
  }
  return {
    ...cell,
    content: cell.content.map((el) =>
      el.kind === 'paragraph'
        ? {
            ...el,
            paragraph: {
              ...el.paragraph,
              properties: { ...el.paragraph.properties, alignment: across },
            },
          }
        : el,
    ),
  };
}

// §17.4.71 — the cell's quarter turn, as `w:textDirection` spells it.
const CELL_TEXT_DIRECTION = { vert: 'tbRl', vert270: 'btLr' } as const;

// §17.4.70 CT_TcPr is a SEQUENCE: tcW, gridSpan, vMerge, tcBorders, shd,
// noWrap, tcMar, textDirection, tcFitText, vAlign, hideMark. The shading was
// written after the margins.
function tcPrXml(p: CellProperties): string {
  const out: Array<string> = [];
  // §17.4.72 — a percentage width goes back as one (fiftieths of a percent);
  // re-spelling it in twips would move the cell on the next read. A cell that
  // states its width `auto` or `nil` says so with no width at all.
  if (p.widthFraction !== undefined) {
    out.push(`<w:tcW w:w="${Math.round(p.widthFraction * 5000)}" w:type="pct"/>`);
  } else if (p.width !== undefined) {
    out.push(`<w:tcW w:w="${twips(p.width)}" w:type="dxa"/>`);
  } else if (p.widthType === 'auto' || p.widthType === 'nil') {
    out.push(`<w:tcW w:w="0" w:type="${p.widthType}"/>`);
  }
  if (p.colSpan !== undefined && p.colSpan > 1) {
    out.push(`<w:gridSpan w:val="${p.colSpan}"/>`);
  }
  if (p.merge !== undefined) {
    // §17.4.85 — 'start' restarts a vertical merge; 'middle'/'end' continue it.
    out.push(p.merge === 'start' ? '<w:vMerge w:val="restart"/>' : '<w:vMerge w:val="continue"/>');
  }
  const borders = bordersXml('w:tcBorders', p.borders);
  if (borders) out.push(borders);
  if (p.shading) out.push(`<w:shd w:val="clear" w:color="auto" w:fill="${p.shading.colorHex}"/>`);
  const margins = cellMarginsXml('w:tcMar', p.margins);
  if (margins) out.push(margins);
  if (p.textDirection) {
    out.push(`<w:textDirection w:val="${CELL_TEXT_DIRECTION[p.textDirection]}"/>`);
  }
  // §17.4.84 — where the content sits in a row taller than itself. Dropped,
  // tdf118668.xlsx's date and its bottom-aligned figures came back at the top
  // of their cells through .docx.
  if (p.verticalAlign !== undefined) out.push(`<w:vAlign w:val="${p.verticalAlign}"/>`);
  // §17.4.20 — the cell's end-of-cell mark is not counted in the row's height.
  // It goes with the mark: once an empty cell's mark came back at its own size
  // and this flag did not, bnc865381.docx's empty cells came back taller.
  if (p.hideMark === true) out.push('<w:hideMark/>');
  return out.length > 0 ? `<w:tcPr>${out.join('')}</w:tcPr>` : '';
}

const BORDER_SIDES: ReadonlyArray<[keyof CellBorders, string]> = [
  ['top', 'w:top'],
  ['left', 'w:left'],
  ['bottom', 'w:bottom'],
  ['right', 'w:right'],
  ['insideH', 'w:insideH'],
  ['insideV', 'w:insideV'],
  // §17.4.73 / §17.4.79 — a cell's alone.
  ['diagonalDown', 'w:tl2br'],
  ['diagonalUp', 'w:tr2bl'],
];

function bordersXml(
  tag: 'w:tblBorders' | 'w:tcBorders' | 'w:pBdr' | 'w:pgBorders',
  borders: CellBorders | undefined,
): string {
  if (!borders) return '';
  const sides = BORDER_SIDES.map(([key, name]) => {
    const b = borders[key];
    if (!b) return '';
    // §17.3.1.24 CT_PBdr has no inside edges: the one between two paragraphs
    // of a bordered set is §17.3.1.5 `w:between`, and a paragraph has no
    // vertical inside edge at all. Written as `w:insideH` Word refuses the file.
    if (tag === 'w:pBdr' && key === 'insideV') return '';
    if (tag !== 'w:tcBorders' && (key === 'diagonalDown' || key === 'diagonalUp')) return '';
    const el = tag === 'w:pBdr' && key === 'insideH' ? 'w:between' : name;
    // §17.4.x — w:sz in eighths of a point, a double's one of its lines, as
    // the reader takes it (st-border.ts). A pattern the model draws as
    // something else, as the document spelled it: a wave read as 3 pt of
    // strokes came back a solid 3 pt rule.
    const spelled = b.spelled;
    const sz = spelled
      ? spelled.sz !== undefined
        ? ` w:sz="${String(spelled.sz)}"`
        : ''
      : b.width !== undefined
        ? ` w:sz="${stBorderSz(b.style, b.width)}"`
        : '';
    // §17.3.4 `w:space` — how far a paragraph's rule stands off its text, in
    // whole points (ST_PointMeasure). Read and not written, a rule set off its
    // text came back hard against it.
    const space =
      b.spacePt !== undefined && Math.round(b.spacePt) > 0
        ? ` w:space="${Math.min(Math.round(b.spacePt), MOST_BORDER_SPACE_PT)}"`
        : '';
    const color = b.colorHex !== undefined ? ` w:color="${b.colorHex}"` : '';
    // §17.3.4 `w:shadow`, which the model keeps for a page's rules alone.
    const shadow = b.shadow === true ? ' w:shadow="1"' : '';
    return `<${el} w:val="${spelled?.val ?? stBorderName(b.style)}"${sz}${space}${color}${shadow}/>`;
  }).join('');
  return sides ? `<${tag}>${sides}</${tag}>` : '';
}

/** §17.3.4 — the farthest a border may stand off its text, in points. */
const MOST_BORDER_SPACE_PT = 31;

function cellMarginsXml(tag: 'w:tblCellMar' | 'w:tcMar', margins: CellMargins | undefined): string {
  if (!margins) return '';
  const sides: Array<[keyof CellMargins, string]> = [
    ['top', 'w:top'],
    ['left', 'w:left'],
    ['bottom', 'w:bottom'],
    ['right', 'w:right'],
  ];
  const inner = sides
    .map(([key, el]) => {
      const v = margins[key];
      return v !== undefined ? `<${el} w:w="${twips(v)}" w:type="dxa"/>` : '';
    })
    .join('');
  return inner ? `<${tag}>${inner}</${tag}>` : '';
}

function paragraphXml(
  p: Paragraph,
  state: WriteState,
  scope: PartScope,
  closingSectPr?: string,
  // The drawings the paragraph holds, anchored in it or in its lines.
  hung?: HungRuns,
): string {
  // The runs the reader actually kept: list markers re-materialize from
  // numbering.xml (where there is one to write, and the paragraph names a list
  // of it: a bullet of DrawingML text in the same document stays text), and a
  // run is visible if it has text or an inline image.
  const visible = p.runs.filter(
    (run) =>
      (!run.listMarker || !state.numbered || p.properties.numbering === undefined) &&
      (run.math !== undefined ||
        run.text !== '' ||
        // §17.16.18 — a page number its field states no result for, which Word
        // counts all the same: tdf131203.docx's feet came back with none.
        run.field !== undefined ||
        run.inlineImage !== undefined ||
        (run.liftedDrawing === true && hung !== undefined) ||
        run.pageBreak ||
        // §17.11 — a note reference / in-note number mark (WT2).
        run.footnoteRef !== undefined ||
        run.endnoteRef !== undefined ||
        run.noteNumber === true ||
        // §17.11.23 — a separator's mark, which draws its rule.
        run.noteSeparator !== undefined ||
        // §17.13.4.1 — a comment reference (CM3): an empty run that anchors a
        // comment must survive the round-trip.
        run.commentRef !== undefined ||
        // An empty run that still carries a link target keeps the hyperlink
        // alive (e.g. a TOC field whose page number a tracked change deleted).
        run.href !== undefined ||
        run.anchor !== undefined),
  );

  // §17.16.22 — group adjacent runs sharing a hyperlink target back into one
  // w:hyperlink container (the reader stamped href/anchor onto every run
  // inside it; this is the inverse).
  const inner: Array<string> = [];
  const ptabs = positionTabs({ ...p, runs: visible });
  // A run a drawing stood in, that drawing first.
  let inLine = 0;
  const runs = (run: Run): string => {
    const drawing = run.liftedDrawing === true ? (hung?.inLine[inLine++] ?? '') : '';
    const bare = drawing !== '' && run.text === '' && run.href === undefined;
    return bare ? inRun(drawing, run) : drawing + runXml(run, state, scope, ptabs);
  };
  // The run a drawing leaves behind is an empty one, and an empty run's size
  // counts in its line: the drawing's own run states it again.
  const inRun = (drawing: string, run: Run | undefined): string =>
    run === undefined || drawing.startsWith('<w:r><w:rPr>')
      ? drawing
      : drawing.replace(
          '<w:r>',
          () => `<w:r>${rPrXml(run.properties as ResolvedRunProperties, state)}`,
        );
  const left = p.runs.filter((run) => run.text === '' && !visible.includes(run));
  const ahead = (hung?.ahead ?? []).map((drawing, k) => inRun(drawing, left[k])).join('');
  let i = 0;
  while (i < visible.length) {
    const run = visible[i]!;
    const key = run.href ?? run.anchor;
    if (key === undefined) {
      inner.push(runs(run));
      i++;
      continue;
    }
    let j = i + 1;
    while (j < visible.length && (visible[j]!.href ?? visible[j]!.anchor) === key) j++;
    const group = visible.slice(i, j).map(runs).join('');
    // A hyperlink whose runs are all empty still carries its target — give it a
    // single empty run so the link survives the round-trip rather than emitting
    // an empty <w:hyperlink/> that a re-read would discard.
    inner.push(hyperlinkXml(run, group === '' ? '<w:r/>' : group, state, scope));
    i = j;
  }

  // §17.13.6.2 bookmarks: opened at the paragraph (start + end with a unique
  // id each); the reader reads the start, the end keeps the markup valid.
  const bookmarks = (p.bookmarks ?? [])
    .map((name) => {
      const id = state.bookmarkSeq++;
      return `<w:bookmarkStart w:id="${id}" w:name="${escapeAttr(name)}"/><w:bookmarkEnd w:id="${id}"/>`;
    })
    .join('');

  // §17.6.17 — a mid-document section break: its sectPr is appended inside the
  // pPr of this (the section's last) paragraph. A list reference with no
  // numbering to name is not written: its marker is in the text.
  //
  // A list item states every indent its level states, the ones at the default
  // too: its own are what it stands at, and an indent it leaves out is the
  // level's.
  //
  // §17.3.1.29 — and every paragraph its mark's properties: a list item's
  // number is set in them, and so is the line of an empty paragraph, of one
  // that ends in a break, of one that holds nothing but tabs. Written for list
  // items alone, tdf124398_groupshapeChart.docx's empty 12pt paragraphs came
  // back at the default 11, and its two pages ran onto one.
  const { numbering, ...unlisted } = p.properties;
  const listed = numbering !== undefined && state.numbered;
  const props = withBulletStop(p, numbering && !state.numbered ? unlisted : p.properties);
  const level = listed ? listLevelOf(state, numbering)?.paragraphProperties : undefined;
  const mark = p.properties.runProperties
    ? rPrXml(p.properties.runProperties as ResolvedRunProperties, state)
    : '';
  const pPrInner =
    pPrBody(props as ResolvedParagraphProperties, state, level, scope.columnPt) +
    mark +
    (closingSectPr ?? '');
  const pPr = pPrInner !== '' ? `<w:pPr>${pPrInner}</w:pPr>` : '';
  return `<w:p>${pPr}${bookmarks}${ahead}${inner.join('')}</w:p>`;
}

// w:hyperlink container: @r:id for an external target (allocates a rel),
// @w:anchor for an internal bookmark reference.
function hyperlinkXml(run: Run, inner: string, state: WriteState, scope: PartScope): string {
  if (run.href !== undefined) {
    const id = externalLink(run.href, state, scope);
    return id === undefined ? inner : `<w:hyperlink r:id="${id}">${inner}</w:hyperlink>`;
  }
  return `<w:hyperlink w:anchor="${escapeAttr(run.anchor!)}">${inner}</w:hyperlink>`;
}

/** The relationship of an external link; nothing for one a file may not have, which is told. */
function externalLink(href: string, state: WriteState, scope: PartScope): string | undefined {
  const target = keptHref(href);
  if (target !== undefined) return linkRel(target, 'External', scope);
  state.losses.push({
    severity: 'degraded',
    feature: FEATURES.hyperlinks,
    detail: 'a link whose target has a disallowed scheme is written as plain text',
  });
  return undefined;
}

function linkRel(target: string, targetMode: 'External' | 'Internal', scope: PartScope): string {
  const id = `rId${++scope.relSeq}`;
  scope.rels.push({ id, type: REL_HYPERLINK, target, targetMode });
  return id;
}

/**
 * The end of a drawing's `wp:docPr`, with its link in it (§21.1.2.3.5). A bookmark
 * is a target within the file, `#` and its name, as Word writes one (tdf127339.docx).
 */
function clickXml(link: LinkTarget | undefined, state: WriteState, scope: PartScope): string {
  const id =
    link?.href !== undefined
      ? externalLink(link.href, state, scope)
      : link?.anchor !== undefined
        ? linkRel(`#${encodeURIComponent(link.anchor)}`, 'Internal', scope)
        : undefined;
  if (id === undefined) return '/>';
  return `><a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:id="${id}"/></wp:docPr>`;
}

// §17.3.3.29 — the character the reader reads a `w:softHyphen` as.
const SOFT_HYPHEN = '\u00AD';

function runXml(
  run: Run,
  state: WriteState,
  scope: PartScope,
  // What is left of the paragraph's `positionTabs`, each taken by its tab.
  ptabs: Array<string | undefined> = [],
): string {
  // §22 — a math run is an <m:oMath> (the m: namespace declared here), not a
  // w:r: hidden (§17.3.2.41), its face, colour and size are said by each run in it.
  if (run.math !== undefined) {
    const { hidden, fontSizePt, fontSizeDefault } = run.properties as ResolvedRunProperties;
    // A band's run comes with what it states alone, and may state no colour.
    const { fontFamily, colorAuto, colorHex } = run.properties;
    const face = fontFamily?.ascii ?? 'Cambria Math';
    const nowhere = state.sizeStatedNowhere;
    const sized = nowhere ? fontSizeDefault !== true : fontSizePt !== DEFAULT_RUN.fontSizePt;
    const half = Math.round(fontSizePt * 2);
    const inner =
      rFontsXml({ ascii: face, hAnsi: face }, state) +
      (hidden === true ? '<w:vanish/>' : '') +
      (colorHex === undefined || colorAuto === true || colorHex === DEFAULT_RUN.colorHex
        ? ''
        : `<w:color w:val="${colorHex}"/>`) +
      (sized && stated(half) ? `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>` : '');
    const math = omathXml(run.math, inner !== '' ? `<w:rPr>${inner}</w:rPr>` : '');
    const ns = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
    if (run.mathPara === undefined) return `<m:oMath ${ns}>${math}</m:oMath>`;
    return (
      `<m:oMathPara ${ns}><m:oMathParaPr><m:jc m:val="${run.mathPara}"/></m:oMathParaPr>` +
      `<m:oMath>${math}</m:oMath></m:oMathPara>`
    );
  }
  const rPr = rPrXml(run.properties as ResolvedRunProperties, state);
  if (run.inlineImage !== undefined) {
    const img = run.inlineImage;
    const drawing = drawingXml(
      img.resource,
      img.width,
      img.height,
      img.altText,
      state,
      scope,
      undefined,
      img,
    );
    if (drawing) return `<w:r>${rPr}${drawing}</w:r>`;
    state.losses.push({
      severity: 'dropped',
      feature: FEATURES.images,
      detail: imageRefusal(img.resource, state),
    });
    // Unresolved inline image with no text and no break: nothing to emit.
    if (run.text === '' && !run.pageBreak) return '';
  }
  // §17.11 — note references and the in-note number mark (WT2).
  // §17.11.14 — a custom mark follows its reference, in the same run.
  const symbols = symbolsXml(run);
  const mark = run.customMark
    ? (symbols ?? (run.text !== '' ? `<w:t xml:space="preserve">${escapeXml(run.text)}</w:t>` : ''))
    : undefined;
  const follows = mark !== undefined ? ' w:customMarkFollows="1"' : '';
  if (run.footnoteRef !== undefined) {
    return `<w:r>${rPr}<w:footnoteReference${follows} w:id="${escapeAttr(run.footnoteRef)}"/>${mark ?? ''}</w:r>`;
  }
  if (run.endnoteRef !== undefined) {
    return `<w:r>${rPr}<w:endnoteReference${follows} w:id="${escapeAttr(run.endnoteRef)}"/>${mark ?? ''}</w:r>`;
  }
  if (run.noteNumber) {
    // §17.11.6, §17.11.13 — under Word's built-in style for it where it is raised:
    // LibreOffice raises the number by that style alone, not by what the run says.
    const kind = scope.noteKind === 'endnote' ? 'endnote' : 'footnote';
    const raised = run.properties.verticalAlign === 'superscript';
    if (raised) state.noteMarks.add(kind);
    const styled = raised
      ? rPr.replace(/^<w:rPr>/, `$&<w:rStyle w:val="${NOTE_MARK_STYLES[kind].id}"/>`)
      : rPr;
    return `<w:r>${styled}<w:${kind}Ref/></w:r>`;
  }
  // §17.11.23 — a separator's mark, its run's size the rule's weight.
  if (run.noteSeparator !== undefined) return `<w:r>${rPr}<w:${run.noteSeparator}/></w:r>`;
  // §17.13.4.1 — a review comment reference (CM3).
  if (run.commentRef !== undefined) {
    return `<w:r>${rPr}<w:commentReference w:id="${escapeAttr(run.commentRef)}"/></w:r>`;
  }
  // §17.3.3.1 — a page break is a run-level <w:br w:type="page"/>; emit it so a
  // run that is ONLY a break (no text, no image) survives the round-trip.
  const brk = run.pageBreak ? '<w:br w:type="page"/>' : '';
  // §17.16.19 `w:fldSimple` — a page number is not the text "1", it is the
  // number of the sheet it stands on. Written as text, the foot a PDF's every
  // page shares came back saying "Page 1 of 2" on the second page as well.
  //
  // §17.16.18 — written as a COMPLEX field, every piece of it a run in the
  // run's own properties. Inside `w:fldSimple` LibreOffice sets the result in
  // the paragraph's default size, and a receipt's "Page 1 of 2" came back with
  // its two numbers half as large again as the words around them.
  if (run.field !== undefined) {
    const piece = (inner: string): string => `<w:r>${rPr}${inner}</w:r>`;
    const code = run.field + (run.fieldSwitches !== undefined ? ` ${run.fieldSwitches}` : '');
    const lock = run.fieldLocked === true ? ' w:fldLock="1"' : '';
    return (
      piece(`<w:fldChar w:fldCharType="begin"${lock}/>`) +
      piece(`<w:instrText xml:space="preserve"> ${escapeXml(code)} </w:instrText>`) +
      piece('<w:fldChar w:fldCharType="separate"/>') +
      (run.text !== '' ? piece(`<w:t xml:space="preserve">${escapeXml(run.text)}</w:t>`) : '') +
      piece('<w:fldChar w:fldCharType="end"/>') +
      brk
    );
  }
  // §17.16.5.20 — a form checkbox is its field, which holds no text: written as
  // the ☐ it reads as, it was a character of the run's face, and no box to tick.
  if (run.formCheckBox !== undefined) return checkBoxXml(run.formCheckBox, rPr) + brk;
  if (run.text === '') return brk ? `<w:r>${rPr}${brk}</w:r>` : '';
  // §17.3.3.30 — a TAB is an ELEMENT, not a character: written inside `w:t` it
  // is whitespace, and Word draws it as nothing at all. The reconstruction of a
  // PDF sets a line the page laid out on stops with them — an invoice's "Bill
  // to" block stands beside the address it belongs to — and written as text the
  // two ran together.
  //
  // §17.3.3.1 — and so is a line BREAK: the reader reads `w:br` as a newline in
  // the run's text, and written back inside `w:t` a newline is whitespace, so
  // every address, verse and signature read and written again ran its lines
  // together. A run the reader marked as a column break breaks to the next
  // column there instead.
  const lineBreak = run.columnBreak
    ? '<w:br w:type="column"/>'
    : run.clearBreak
      ? `<w:br w:type="textWrapping" w:clear="${run.clearBreak}"/>`
      : '<w:br/>';
  // §17.3.3.29 — and so is an optional hyphen: the reader reads `w:softHyphen`
  // as U+00AD, and written back inside `w:t` that is a hyphen Word draws
  // wherever it stands. Only one the text had typed is written there again
  // (`Run.literalSoftHyphen`).
  const texts = (line: string): string =>
    (run.literalSoftHyphen === true ? [line] : line.split(SOFT_HYPHEN))
      .map((part) => (part === '' ? '' : `<w:t xml:space="preserve">${escapeXml(part)}</w:t>`))
      .join('<w:softHyphen/>');
  if (symbols !== undefined) return `<w:r>${rPr}${symbols}${brk}</w:r>`;
  const body = run.text
    .split('\t')
    .map((piece, i) => {
      const lines = piece
        .split('\n')
        .map((line) => (line === '' ? '' : texts(line)))
        .join(lineBreak);
      return i === 0 ? lines : `${ptabs.shift() ?? '<w:tab/>'}${lines}`;
    })
    .join('');
  return `<w:r>${rPr}${body}${brk}</w:r>`;
}

// §17.3.3.30 `w:sym` — a run read from a symbol font's codes goes back by them:
// the Unicode characters it reads as may be none the run's own face has.
function symbolsXml(run: Run): string | undefined {
  const font = run.symbolFont ?? run.properties.fontFamily?.ascii;
  if (run.writtenAs === undefined || font === undefined) return undefined;
  return [...run.writtenAs]
    .map((c) => {
      const code = c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0');
      return `<w:sym w:font="${escapeAttr(font)}" w:char="${code}"/>`;
    })
    .join('');
}

// §17.16.5.20 FORMCHECKBOX, its state in the §17.16.17 `w:ffData` of the field's
// opening character, as Word writes one with no name and no macro.
function checkBoxXml(box: NonNullable<Run['formCheckBox']>, rPr: string): string {
  const piece = (inner: string): string => `<w:r>${rPr}${inner}</w:r>`;
  const size =
    box.sizePt !== undefined
      ? `<w:size w:val="${String(Math.round(box.sizePt * 2))}"/>`
      : '<w:sizeAuto/>';
  return (
    piece(
      '<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val=""/><w:enabled/>' +
        `<w:calcOnExit w:val="0"/><w:checkBox>${size}<w:default w:val="0"/>` +
        `${box.checked ? '<w:checked/>' : ''}</w:checkBox></w:ffData></w:fldChar>`,
    ) +
    piece('<w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText>') +
    piece('<w:fldChar w:fldCharType="separate"/>') +
    piece('<w:fldChar w:fldCharType="end"/>')
  );
}

// §17.3.2 — run properties as a delta from the resolved defaults.
function rPrXml(r: ResolvedRunProperties, state?: WriteState): string {
  // §17.3.2.28 CT_RPr is a SEQUENCE, and a reader may drop what arrives out of
  // it: rFonts, b, i, strike, color, kern, sz, u, shd, vertAlign, rtl, cs, lang, and
  // Word 2010's own after them. Written
  // in the old order — `w:u` ahead of `w:rFonts` — LibreOffice ignored the
  // underline outright, so annotation-squiggly.pdf's wavy blue rule was in the
  // package and on no page.
  const out: Array<string> = [];
  // A property that is not THERE is not a property with a different value.
  // The header and footer parts are written from raw properties, not resolved
  // ones, and compared straight against the defaults every absent field came
  // out as the string "undefined": `<w:color w:val="undefined"/>` in the foot
  // of every reconstructed PDF, which is not a colour and not valid markup.
  const states = <TKey extends keyof ResolvedRunProperties>(key: TKey): boolean =>
    r[key] !== undefined && r[key] !== DEFAULT_RUN[key];
  const fonts = rFontsXml(r.fontFamily, state, r.fontHint);
  if (fonts) out.push(fonts);
  // §17.3.2.2/§17.3.2.17/§17.3.2.39 — Word sets a complex script (Arabic,
  // Hebrew, Thai) by its OWN weight, slant and size, and the run has one of
  // each: stated for Latin text alone, ArabicCIDTrueType.pdf's 36pt lines came
  // back at the reader's default ten.
  //
  // A document of Word's states both, and its run holds both (`boldCs`,
  // `italicCs`, `fontSizeCsPt`; the last is stated at the root of every such
  // cascade): a right-to-left run is SET in the second and keeps the first in
  // `latinForm`. Written over by the first, the Hebrew of a bold Latin word
  // came back bold, and the 11pt of a 9pt run's Arabic came back at 9.
  const latin: Pick<RunProperties, 'bold' | 'italic' | 'fontSizePt' | 'fontSizeDefault'> =
    r.latinForm ?? r;
  const both = r.fontSizeCsPt !== undefined;
  const cut = (tag: 'w:b' | 'w:i', on: boolean | undefined, cs: boolean | undefined): void => {
    if (on === true) out.push(`<${tag}/>`);
    if ((both ? cs : on) === true) out.push(`<${tag}Cs/>`);
  };
  cut('w:b', latin.bold, r.boldCs);
  cut('w:i', latin.italic, r.italicCs);
  // §17.3.2.5/§17.3.2.33 — capitals and small capitals, between the slant and
  // the strike. Read and never written: tdf104354's heading, set in capitals,
  // and FDO77715's small capitals came back in the case they were typed in.
  if (states('caps')) out.push(toggle('w:caps', r.caps));
  if (states('smallCaps')) out.push(toggle('w:smallCaps', r.smallCaps));
  if (states('strike')) out.push(toggle('w:strike', r.strike));
  // §17.3.2.41/§17.3.2.44 — hidden text stays in the file, and stays hidden.
  if (states('hidden')) out.push(toggle('w:vanish', r.hidden === true));
  if (states('webHidden')) out.push(toggle('w:webHidden', r.webHidden === true));
  // §17.3.2.6 — a stated 000000 is not the automatic colour, which Word sets
  // white over a dark background; equal to the default's hex, it was left out
  // and read back as automatic.
  if (states('colorHex') || r.colorAuto !== DEFAULT_RUN.colorAuto) {
    out.push(`<w:color w:val="${r.colorAuto === true ? 'auto' : r.colorHex}"/>`);
  }
  // §17.3.2.35 `w:spacing` — how much wider or tighter the characters stand,
  // in twips, between the colour and the kerning. Read from a .docx and never
  // written back: text set expanded or condensed came back at the face's own
  // spacing.
  if (r.letterSpacingPt !== undefined && r.letterSpacingPt !== 0) {
    const twips = Math.round(r.letterSpacingPt * 20);
    if (twips !== 0) out.push(`<w:spacing w:val="${String(twips)}"/>`);
  }
  // §17.3.2.43 `w:w` — the share of its width each glyph is set at, in whole
  // percent (ST_TextScale, up to 600), after the spacing.
  if (r.widthScale !== undefined) {
    const percent = Math.min(600, Math.max(1, Math.round(r.widthScale * 100)));
    if (percent !== 100) out.push(`<w:w w:val="${String(percent)}"/>`);
  }
  // §17.3.2.19 `w:kern` — after the colour and before the size, the schema's
  // place for it; half-points, like the size.
  if (r.kerningMinPt !== undefined && states('kerningMinPt')) {
    out.push(`<w:kern w:val="${Math.round(r.kerningMinPt * 2)}"/>`);
  }
  // §17.3.2.24 `w:position` — after the kerning, before the size.
  if (r.raisePt !== undefined && r.raisePt !== 0) {
    out.push(`<w:position w:val="${String(Math.round(r.raisePt * 2))}"/>`);
  }
  // In a package whose defaults state no size, every size a layer stated goes
  // on the run, 11pt included, and only one stated nowhere is left out. (A
  // band's runs come with raw properties, where a size nobody stated is absent.)
  // §17.3.2.38 w:sz — half-points. And §17.3.2.39 w:szCs, where it is not the
  // size the package's root gives it: the default stated there, or Word's own
  // 10pt under a `w:rPrDefault` that states none and 12 without one.
  const nowhere = state?.sizeStatedNowhere === true;
  const size = latin.fontSizeDefault === true && nowhere ? undefined : latin.fontSizePt;
  const sized = size !== undefined && (nowhere || size !== DEFAULT_RUN.fontSizePt);
  if (sized) out.push(`<w:sz w:val="${Math.round(size * 2)}"/>`);
  const rootCs = state?.rootCsPt ?? DEFAULT_RUN.fontSizePt;
  const sizeCs = both ? r.fontSizeCsPt : sized ? size : undefined;
  if (sizeCs !== undefined && (!both || sizeCs !== rootCs)) {
    out.push(`<w:szCs w:val="${Math.round(sizeCs * 2)}"/>`);
  }
  out.push(...highlightXml(r.highlightColorHex));
  // §17.3.2.40 — `w:u @w:color`, the rule's own colour where it has one: a
  // PDF's `/Underline` annotation states its colour and nothing else does.
  if (states('underline') || r.underlineColorHex !== undefined) out.push(underlineXml(r));
  // §17.3.2.32 — the wash behind the glyphs, which is what a PDF's `/Highlight`
  // annotation marks its words with.
  if (r.shadingColorHex !== undefined) out.push(runShdXml(r.shadingColorHex));
  if (states('verticalAlign')) {
    out.push(`<w:vertAlign w:val="${r.verticalAlign}"/>`);
  }
  if (states('rtl')) out.push(toggle('w:rtl', r.rtl));
  // §17.3.2.7 — after `w:rtl` in CT_RPr. Dropped, a Thai run Word sets in its
  // `cs` font came back set in `hAnsi`.
  if (r.complexScript === true) out.push('<w:cs/>');
  // §17.3.2.20 — the Latin language, and `@w:eastAsia` the East Asian one:
  // which drawing of a unified Han character the run is in. Left out, a
  // Japanese document's Han came back in the Chinese drawing.
  const lang = langXml(r);
  if (lang) out.push(lang);
  // §17.3.2.36 — the style separator's mark, after the language.
  if (r.specVanish === true) out.push('<w:specVanish/>');
  // [MS-DOCX] `w14:textOutline` — a line drawn round the glyphs themselves.
  if (r.textOutline?.widthPt === 0) {
    out.push('<w14:textOutline w14:w="0"><w14:noFill/></w14:textOutline>');
  } else if (r.textOutline !== undefined) {
    const { colorHex, widthPt } = r.textOutline;
    out.push(
      `<w14:textOutline w14:w="${String(Math.round(widthPt * EMU_PER_PT))}" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr">` +
        `<w14:solidFill><w14:srgbClr w14:val="${colorHex}"/></w14:solidFill>` +
        '<w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>',
    );
  }
  // [MS-DOCX] `w14:textFill` — letters that let the page through, or are not
  // filled at all. `w14:alpha` says how much shows through, not how much covers.
  if (r.textAlpha !== undefined && r.textAlpha < 1) {
    const through = String(Math.round((1 - r.textAlpha) * 100000));
    out.push(
      r.textAlpha <= 0
        ? '<w14:textFill><w14:noFill/></w14:textFill>'
        : `<w14:textFill><w14:solidFill><w14:srgbClr w14:val="${r.colorHex}">` +
            `<w14:alpha w14:val="${through}"/></w14:srgbClr></w14:solidFill></w14:textFill>`,
    );
  }
  // [MS-DOCX] `w14:ligatures` — Word 2010's own, after every element of the
  // base schema (see `rootNamespaces` for the namespace it is declared in).
  if (r.ligatures !== undefined && states('ligatures')) {
    out.push(`<w14:ligatures w14:val="${r.ligatures}"/>`);
  }
  return out.length > 0 ? `<w:rPr>${out.join('')}</w:rPr>` : '';
}

// §17.3.2.20 `w:lang` — the languages a run states, or a document's defaults.
function langXml(r: RunProperties): string {
  const lang = [
    ...(r.lang !== undefined ? [`w:val="${escapeAttr(r.lang)}"`] : []),
    ...(r.eastAsianLang !== undefined ? [`w:eastAsia="${escapeAttr(r.eastAsianLang)}"`] : []),
    ...(r.bidiLang !== undefined ? [`w:bidi="${escapeAttr(r.bidiLang)}"`] : []),
  ];
  return lang.length > 0 ? `<w:lang ${lang.join(' ')}/>` : '';
}

// §17.3.2.40 `w:u` — the style, and the colour when the run states one.
// A colour alone draws nothing, and waits there for a line some layer draws.
function underlineXml(r: { underline?: string; underlineColorHex?: string }): string {
  const color = r.underlineColorHex !== undefined ? ` w:color="${r.underlineColorHex}"` : '';
  // §17.18.99 spells the heavy dash `dashedHeavy`, where the model (and a
  // DrawingML run) says `dashHeavy`.
  const val = r.underline === 'dashHeavy' ? 'dashedHeavy' : r.underline;
  return `<w:u${val !== undefined ? ` w:val="${val}"` : ''}${color}/>`;
}

/** §17.18.40 — each highlight colour's name, the way `w:highlight` states it. */
const HIGHLIGHT_NAMES: ReadonlyMap<string, string> = new Map(
  [...HIGHLIGHT_COLORS].map(([colorName, hex]) => [hex, colorName] as const),
);

// §17.3.2.15 `w:highlight` — the marker pen, by name, where the schema puts it
// (after the size, before the underline). Written as the run's `w:shd` it was
// read back as shading, which Word judges an automatic colour by and a
// highlight it does not.
function highlightXml(hex: string | undefined): Array<string> {
  const colorName = hex !== undefined ? HIGHLIGHT_NAMES.get(hex) : undefined;
  return colorName !== undefined ? [`<w:highlight w:val="${colorName}"/>`] : [];
}

// §17.3.2.32 `w:rPr/w:shd` — a solid wash behind the run's own glyphs.
function runShdXml(fill: string): string {
  return `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
}

// §17.3.1 — paragraph properties as a delta from the resolved defaults, the
// §17.3.1.11 `w:framePr` — the box a text frame takes and where it hangs, in
// the attributes the reader reads, each only where the frame states it. Read
// and never written: Bug51170's page number left its frame at the right of
// the foot for the left margin, a line above it.
function framePrXml(f: FrameProperties): string {
  const attrs: Array<string> = [];
  const length = (name: string, v: number | undefined): void => {
    if (v !== undefined && stated(v)) attrs.push(`w:${name}="${String(twips(v))}"`);
  };
  const word = (name: string, v: string | undefined): void => {
    if (v !== undefined) attrs.push(`w:${name}="${v}"`);
  };
  word('dropCap', f.dropCap);
  word('lines', f.lines === undefined ? undefined : String(f.lines));
  length('w', f.widthPt);
  length('h', f.heightPt);
  word('hRule', f.heightRule);
  length('hSpace', f.hSpacePt);
  length('vSpace', f.vSpacePt);
  word('wrap', f.wrap);
  word('hAnchor', f.hAnchor);
  word('vAnchor', f.vAnchor);
  length('x', f.xPt);
  word('xAlign', f.xAlign);
  length('y', f.yPt);
  word('yAlign', f.yAlign);
  return attrs.length > 0 ? `<w:framePr ${attrs.join(' ')}/>` : '';
}

// INNER content of w:pPr (no wrapper, so a section break can be appended).
function pPrBody(
  p: ResolvedParagraphProperties,
  state: WriteState,
  level?: ParagraphProperties,
  columnPt?: number,
): string {
  // §17.3.1.26 CT_PPrBase is a SEQUENCE, and Word enforces it: a child out of
  // order is a file it refuses or a property it drops on the floor. The order
  // below is the schema's — pStyle, keepNext, keepLines, pageBreakBefore,
  // framePr, widowControl, numPr, suppressLineNumbers, pBdr, shd, tabs, bidi, snapToGrid, spacing,
  // ind, contextualSpacing, jc, textDirection, outlineLvl — and it is not
  // the order these were written in until now: `w:pBdr` and `w:tabs` were
  // appended after `w:jc`, which LibreOffice reads anyway and Word does not.
  const out: Array<string> = [];
  // §17.3.1.27 — the style's name alone (see `writtenStyles`).
  const style = p.styleId !== undefined ? state.styles.get(p.styleId) : undefined;
  if (style) out.push(`<w:pStyle w:val="${escapeAttr(style.id)}"/>`);
  if (p.keepNext) out.push('<w:keepNext/>');
  if (p.keepLines) out.push('<w:keepLines/>');
  if (p.pageBreakBefore) out.push('<w:pageBreakBefore/>');
  if (p.frame) out.push(framePrXml(p.frame));
  // §17.3.1.44 — on is what the styles part states, so only off is said here.
  if (p.widowControl === false) out.push('<w:widowControl w:val="0"/>');
  if (p.numbering) {
    // §17.3.1.19 — list membership; the marker itself comes from numbering.xml.
    out.push(
      `<w:numPr><w:ilvl w:val="${p.numbering.ilvl}"/><w:numId w:val="${escapeAttr(p.numbering.numId)}"/></w:numPr>`,
    );
  }
  if (p.suppressLineNumbers) out.push('<w:suppressLineNumbers/>');
  // §17.3.1.24 `w:pBdr` — the rules the paragraph is drawn with. A PDF has no
  // paragraph borders and draws lines; the reconstruction gives the line to the
  // paragraph it separates (see `pdf-reader/layout`).
  const pBdr = bordersXml('w:pBdr', p.borders);
  if (pBdr) out.push(pBdr);
  // §17.3.1.31 `w:shd` — the paragraph's own background. Read from a .docx and
  // not written back, a heading set white on a dark band came back white on
  // the page.
  if (p.shading) out.push(`<w:shd w:val="clear" w:color="auto" w:fill="${p.shading.colorHex}"/>`);
  // §17.3.1.38 `w:tabs` — the stops the paragraph's own tabs stand on. Without
  // them a tab falls to the default half-inch grid, which is not where the page
  // that was read set its second column.
  //
  // The header and footer path hands this raw properties rather than resolved
  // ones, so the field the type promises may not be there.
  const tabs = tabsXml(withAutomaticStops(p), level?.tabs, columnPt);
  if (tabs) out.push(tabs);
  // A drawing's carrier and a band's lines come with RAW properties, where a
  // direction nobody stated is absent — not the opposite of the default.
  // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition
  if (p.bidi !== undefined && p.bidi !== DEFAULT_PARA.bidi) out.push(toggle('w:bidi', p.bidi));
  // §17.3.1.32 — on is what a paragraph is that does not say.
  if (p.snapToGrid === false) out.push('<w:snapToGrid w:val="0"/>');
  const spacing = spacingXml(p, state.template.paragraph);
  if (spacing) out.push(spacing);
  const ind = indXml(p, level);
  if (ind) out.push(ind);
  // §17.3.1.9 — a list's items sit together by it. Read and never written, a
  // list converted came back with every item its style's 10pt off the next.
  if (p.contextualSpacing) out.push('<w:contextualSpacing/>');
  if (JC.has(p.alignment) && p.alignment !== DEFAULT_PARA.alignment) {
    out.push(`<w:jc w:val="${p.alignment}"/>`);
  }
  // §17.3.1.41 — a side tab's text, running up or down the page.
  if (p.textDirection) out.push(`<w:textDirection w:val="${p.textDirection}"/>`);
  if (p.outlineLevel !== undefined) out.push(`<w:outlineLvl w:val="${p.outlineLevel}"/>`);
  return out.join('');
}

/** The most stops Word takes on one paragraph, and the widest page it has. */
const MOST_STOPS = 64;
const WIDEST_PAGE_PT = 1584;

/**
 * A slide's bullet whose words begin elsewhere than at the paragraph's margin,
 * where its indent reaches past the edge of the text: the stop the tab behind
 * it goes to. At the margin the hanging indent is one (§17.3.1.12).
 *
 * @param p     The paragraph.
 * @param props Its properties as they are to be written.
 * @returns The properties, with that stop where it takes one.
 */
function withBulletStop(p: Paragraph, props: ParagraphProperties): ParagraphProperties {
  const hang = p.runs.find((r) => r.listMarkerIndentPt !== undefined)?.listMarkerIndentPt ?? 0;
  const left = props.indentLeft ?? 0;
  const at = left + (props.indentFirstLine ?? 0) + hang;
  if (hang <= 0 || Math.abs(at - left) < 0.05) return props;
  const others = (props.tabs ?? []).filter((t) => t.positionPt > at + 0.05);
  return { ...props, tabs: [{ positionPt: pt(at), alignment: 'left' }, ...others] };
}

/**
 * A paragraph's stops, and after the last of them the automatic ones a slide's
 * paragraph states a distance of its own for: Word has one distance for the
 * whole document (§17.15.1.25).
 */
function withAutomaticStops(p: Partial<ResolvedParagraphProperties>): ReadonlyArray<TabStop> {
  const { tabs = [], defaultTabStopPt: step } = p;
  if (step === undefined || !(step > 0)) return tabs;
  const last = tabs[tabs.length - 1]?.positionPt ?? 0;
  const out = [...tabs];
  for (let k = Math.floor(last / step) + 1; k * step <= WIDEST_PAGE_PT; k++) {
    if (out.length === MOST_STOPS) break;
    out.push({ positionPt: pt(k * step), alignment: 'left' });
  }
  return out;
}

/**
 * §17.3.1.38 `w:tabs` — a paragraph's stops, and §17.18.90 `clear` for the ones
 * the list level it is an item of states and it has taken away. A stop that
 * reaches for an edge of the column is written where its tab stands (see
 * `positionTabs`), and Word goes by that alone. LibreOffice takes the tab for a
 * plain one and goes by the stops, so in a header or a footer, whose column is
 * known, the paragraph has one there as well, as Word's own Header style does.
 */
function tabsXml(
  tabs: ReadonlyArray<TabStop>,
  level: ReadonlyArray<TabStop> = [],
  columnPt?: number,
): string {
  const own = tabs.filter((t) => t.relativeTo === undefined);
  for (const { relativeTo, ...edge } of tabs) {
    if (relativeTo === undefined || columnPt === undefined || !(columnPt > 0)) continue;
    const at = relativeTo === 'center' ? columnPt / 2 : columnPt;
    if (own.some((t) => Math.abs(t.positionPt - at) < 0.05)) continue;
    own.push({ ...edge, positionPt: pt(at) });
  }
  const cleared = level.filter(
    (t) => !own.some((o) => Math.abs(o.positionPt - t.positionPt) < 0.01),
  );
  const stops = [
    ...cleared.map((t) => ({ pos: t.positionPt, xml: `<w:tab w:val="clear"` })),
    ...own.map((t) => ({
      pos: t.positionPt,
      // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition
      xml: `<w:tab w:val="${escapeAttr(t.alignment ?? 'left')}"`,
      leader: t.leader,
    })),
  ]
    .sort((a, b) => a.pos - b.pos)
    .map((t) => {
      const leader = 'leader' in t && t.leader !== undefined ? ` w:leader="${t.leader}"` : '';
      return `${t.xml} w:pos="${String(twips(t.pos))}"${leader}/>`;
    });
  return stops.length > 0 ? `<w:tabs>${stops.join('')}</w:tabs>` : '';
}

/**
 * §17.3.3.15 `w:ptab` — the paragraph's tabs that go to the middle or the far
 * side of the column, as its text holds them: the reader gives each a stop of
 * its own (`TabStop.relativeTo`), last in the list and in the order of the
 * text. Written as a stop at 0, the date Word keeps against the right of a
 * header came back hard against its left part. Every tab of the 21 paragraphs
 * of the corpus that hold one is such a tab; where there are more tabs than
 * such stops, the last ones are taken to be theirs.
 *
 * @param p The paragraph.
 * @returns For each tab of its text in order, the `w:ptab`, or `undefined` for a plain one.
 */
function positionTabs(p: Paragraph): Array<string | undefined> {
  const stops = (p.properties.tabs ?? []).filter((t) => t.relativeTo !== undefined);
  if (stops.length === 0) return [];
  const count = p.runs.reduce((n, run) => n + run.text.split('\t').length - 1, 0);
  const plain = Math.max(0, count - stops.length);
  return [
    ...Array.from({ length: plain }, () => undefined),
    ...stops.map(
      (t) =>
        `<w:ptab w:relativeTo="margin" w:alignment="${t.relativeTo!}" w:leader="${t.leader ?? 'none'}"/>`,
    ),
  ];
}

// A pPr with an optional mid-document section break (§17.6.17) appended — for
// block elements that emit as a paragraph (image/shape), so a closing sectPr
// rides their own pPr instead of a separate carrier paragraph.
//
// §17.3.1.29 — the paragraph's mark goes between the two, where CT_PPr puts
// it: what a spacing of more lines adds to a picture alone on its line is a
// line of the mark. Left out here when every other paragraph wrote its own, a
// .doc's 30pt picture at 1.5 lines over a 24pt mark came back 6.34pt closer
// to the line below it (7.27pt under 'word').
function pPrWithSect(p: ParagraphProperties, state: WriteState, closingSectPr?: string): string {
  const mark = p.runProperties ? rPrXml(p.runProperties as ResolvedRunProperties, state) : '';
  const inner = pPrBody(p as ResolvedParagraphProperties, state) + mark + (closingSectPr ?? '');
  return inner !== '' ? `<w:pPr>${inner}</w:pPr>` : '';
}

/**
 * Whether a measurement is one the file can state.
 *
 * A property that was COMPUTED rather than read can arrive `NaN` — an
 * `undefined` that went through arithmetic, a share of a width that was zero —
 * and `NaN` is not a value ST_SignedTwipsMeasure admits. Word does not ignore
 * the attribute: it refuses the whole document, with no indication of what it
 * objected to. `Ream.parse(pdf).convert('docx')` wrote 355 of them on one form.
 *
 * So a measurement is written only when there IS one, and a paragraph that
 * cannot say how it is indented says nothing and inherits, which is what an
 * absent attribute means (§17.3.1.12).
 */
const stated = (pt: number): boolean => Number.isFinite(pt);

/** §17.18.44 ST_Jc — the tokens the attribute admits, so nothing else is written. */
const JC: ReadonlySet<string> = new Set(['left', 'right', 'center', 'both', 'distribute']);

function indXml(p: ResolvedParagraphProperties, levelIndents?: ParagraphProperties): string {
  const attrs: Array<string> = [];
  // An indent at the default is left out — but not where a list level the
  // paragraph is an item of states one, which it would then stand at.
  const writes = (key: 'indentLeft' | 'indentRight' | 'indentFirstLine'): boolean =>
    stated(p[key]) && (p[key] !== DEFAULT_PARA[key] || levelIndents?.[key] !== undefined);
  if (writes('indentLeft')) {
    attrs.push(`w:left="${twips(p.indentLeft)}"`);
  }
  if (writes('indentRight')) {
    attrs.push(`w:right="${twips(p.indentRight)}"`);
  }
  if (writes('indentFirstLine')) {
    // A negative first-line indent is a hanging indent (§17.3.1.12).
    if (p.indentFirstLine < 0) attrs.push(`w:hanging="${twips(-p.indentFirstLine)}"`);
    else attrs.push(`w:firstLine="${twips(p.indentFirstLine)}"`);
  }
  return attrs.length > 0 ? `<w:ind ${attrs.join(' ')}/>` : '';
}

function spacingXml(p: ResolvedParagraphProperties, template: boolean): string {
  const attrs: Array<string> = [];
  // §17.3.1.3/§17.3.1.1 — an automatic space goes back as its flag, beside the
  // length it stands over: the length alone read as a stated one, and Word
  // gives that to a document's first paragraph.
  // Beside a space in lines, which Word goes by, the length LibreOffice does.
  const { spacingBeforeLines: beforeLines, spacingAfterLines: afterLines } = p;
  const before = beforeLines?.byLength ?? p.spacingBeforeStated ?? p.spacingBefore;
  const after = afterLines?.byLength ?? p.spacingAfterStated ?? p.spacingAfter;
  if (stated(before) && before !== DEFAULT_PARA.spacingBefore) {
    attrs.push(`w:before="${twips(before)}"`);
  }
  // In a package that leaves its paragraph defaults to Word's template, what a
  // layer states is written though it is the default, and what none does is not.
  const afterStated = template
    ? p.spacingAfterDefault !== true
    : after !== DEFAULT_PARA.spacingAfter;
  if (stated(after) && afterStated) attrs.push(`w:after="${twips(after)}"`);
  if (beforeLines) attrs.push(`w:beforeLines="${String(beforeLines.hundredths)}"`);
  if (afterLines) attrs.push(`w:afterLines="${String(afterLines.hundredths)}"`);
  if ((p.spacingBeforeAuto ?? p.spacingBeforeAutoIdle) !== undefined) {
    attrs.push('w:beforeAutospacing="1"');
  }
  if ((p.spacingAfterAuto ?? p.spacingAfterAutoIdle) !== undefined) {
    attrs.push('w:afterAutospacing="1"');
  }
  // A line below zero is written too: Word's own files hold them.
  const lineStated = template
    ? p.spacingLineDefault !== true
    : p.spacingLineRule !== DEFAULT_PARA.spacingLineRule ||
      p.spacingLine !== DEFAULT_PARA.spacingLine;
  if (lineStated && stated(p.spacingLine) && p.spacingLine !== 0) {
    // §17.3.1.33: 'auto' line spacing is in 240ths of a line, exact/atLeast
    // in twips — and the reader reads either as twips, so an 'auto' line is
    // twelve points a single line (see the HTML writer's `line-height`), and
    // the number goes back as it came. Written as twelfths, Word's own 1.08
    // lines (259) came back as 0.65 of one (155), each line over the last.
    attrs.push(`w:line="${twips(p.spacingLine)}"`, `w:lineRule="${p.spacingLineRule}"`);
  }
  return attrs.length > 0 ? `<w:spacing ${attrs.join(' ')}/>` : '';
}

// §17.3.2.26 w:rFonts — only the slots that differ from the resolved default,
// each named by its FAMILY where the source named a face (see FlowDoc
// `faceFamilies`): a reader looks a font up by the name it was installed under.
// And `w:hint="eastAsia"`, which sets ‘ ” — α → in the eastAsia slot's face.
function rFontsXml(
  fonts: FontFamilyMap | undefined,
  state?: WriteState,
  hint?: RunProperties['fontHint'],
): string {
  const hinted = hint !== undefined && hint !== 'default' ? ` w:hint="${hint}"` : '';
  // A band's runs come with RAW properties, and a run that names no face has
  // no font map at all: ZapfDingbats.pdf's foot threw here, and the whole
  // package with it.
  if (fonts === undefined) return hinted === '' ? '' : `<w:rFonts${hinted}/>`;
  const d: FontFamilyMap = state?.facesStated === true ? {} : DEFAULT_RUN.fontFamily;
  const family = (name: string): string => {
    const known = state?.faceFamilies?.get(name);
    if (known === undefined) return name;
    state?.familiesUsed.set(known.family, known);
    if (state?.faceOutlines?.has(name) === true) state.facesUsed.add(name);
    return known.family;
  };
  const attrs: Array<string> = [];
  if (fonts.ascii && fonts.ascii !== d.ascii)
    attrs.push(`w:ascii="${escapeAttr(family(fonts.ascii))}"`);
  if (fonts.hAnsi && fonts.hAnsi !== d.hAnsi)
    attrs.push(`w:hAnsi="${escapeAttr(family(fonts.hAnsi))}"`);
  // A face a PDF drew in drew EVERY character of the run — the Arabic and the
  // Han as well as the Latin — so every slot a reader picks by script names it.
  const face =
    fonts.ascii !== undefined && state?.faceFamilies?.has(fonts.ascii) === true
      ? family(fonts.ascii)
      : undefined;
  // The face the run's East Asian text is set in. Left out, a document's
  // SimSun or MS Mincho came back with no East Asian face at all.
  if (fonts.eastAsia && fonts.eastAsia !== d.eastAsia) {
    attrs.push(`w:eastAsia="${escapeAttr(family(fonts.eastAsia))}"`);
  } else if (face !== undefined && fonts.eastAsia === undefined) {
    attrs.push(`w:eastAsia="${escapeAttr(face)}"`);
  }
  if (fonts.cs && fonts.cs !== d.cs) attrs.push(`w:cs="${escapeAttr(family(fonts.cs))}"`);
  else if (face !== undefined) attrs.push(`w:cs="${escapeAttr(face)}"`);
  if (hinted !== '') attrs.push(hinted.trim());
  return attrs.length > 0 ? `<w:rFonts ${attrs.join(' ')}/>` : '';
}

// A boolean toggle property (§17.3.2.x): present-true is bare; present-false is
// w:val="false" (overrides an inherited true — exact on re-read here).
function toggle(tag: string, on: boolean): string {
  return on ? `<${tag}/>` : `<${tag} w:val="false"/>`;
}

// Whether any paragraph the package holds — in the body, its tables and text
// cells, a header or footer, a note or a comment — names a list.
function flowUsesNumbering(flow: FlowDoc): boolean {
  const uses = (els: ReadonlyArray<BodyElement>): boolean =>
    els.some((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.properties.numbering !== undefined
        : el.kind === 'table' &&
          el.table.rows.some((row) => row.cells.some((cell) => uses(cell.content))),
    );
  const bodies = [
    flow.body,
    ...(flow.headersFooters?.values() ?? []),
    ...(flow.footnotes?.values() ?? []),
    ...(flow.endnotes?.values() ?? []),
    ...[...(flow.comments?.values() ?? [])].map((c) => c.content),
  ];
  return bodies.some(uses);
}

// The level a list reference numbers by, in the document's numbering.
function listLevelOf(
  state: WriteState,
  ref: NumberingReference | undefined,
): NumberingLevel | undefined {
  const instance = ref ? state.numbering?.numInstances.get(ref.numId) : undefined;
  if (!state.numbering || !instance || !ref) return undefined;
  return effectiveAbstract(state.numbering, instance)?.levels.get(ref.ilvl);
}

// §17.9.1 numbering.xml: every abstractNum (levels with start/numFmt/lvlText
// and the level's raw pPr/rPr), then the num instances binding numId →
// abstractNumId, with the levels each one starts again (§17.9.28) or sets
// in its own way (§17.9.27). Re-emitted from the FlowDoc's raw `numbering`
// round-trip material, so re-read regenerates identical markers.
function numberingXml(numbering: Numbering, state: WriteState, scope: PartScope): string {
  // §17.9.21 — the pictures the levels take for a bullet, each once, before
  // the definitions that name them by number.
  const bullets: Array<string> = [];
  const ids = new Map<string, number>();
  const bulletId = (level: NumberingLevel): number | undefined => {
    if (!level.picBullet) return undefined;
    const { resource, widthPt, heightPt } = level.picBullet;
    const key = `${resource} ${String(widthPt)} ${String(heightPt)}`;
    const known = ids.get(key);
    if (known !== undefined) return known;
    const relId = mediaRelId(resource, state, scope);
    if (relId === undefined) return undefined;
    const id = ids.size;
    ids.set(key, id);
    bullets.push(
      `<w:numPicBullet w:numPicBulletId="${String(id)}"><w:pict>` +
        `<v:shape id="_x0000_i${String(1025 + id)}" style="width:${String(widthPt)}pt;height:${String(heightPt)}pt" o:bullet="t">` +
        `<v:imagedata r:id="${relId}" o:title=""/></v:shape></w:pict></w:numPicBullet>`,
    );
    return id;
  };
  const out: Array<string> = [];
  for (const abstractNum of numbering.abstractNums.values()) {
    out.push(`<w:abstractNum w:abstractNumId="${escapeAttr(abstractNum.id)}">`);
    for (const level of [...abstractNum.levels.values()].sort((a, b) => a.ilvl - b.ilvl)) {
      out.push(levelXml(level, bulletId(level)));
    }
    out.push('</w:abstractNum>');
  }
  for (const inst of numbering.numInstances.values()) {
    const overridden = new Set([
      ...(inst.startOverrides?.keys() ?? []),
      ...(inst.levelOverrides?.keys() ?? []),
    ]);
    const overrides = [...overridden]
      .sort((a, b) => a - b)
      .map((ilvl) => {
        const start = inst.startOverrides?.get(ilvl);
        const level = inst.levelOverrides?.get(ilvl);
        return (
          `<w:lvlOverride w:ilvl="${ilvl}">` +
          (start !== undefined ? `<w:startOverride w:val="${start}"/>` : '') +
          (level ? levelXml(level, bulletId(level)) : '') +
          '</w:lvlOverride>'
        );
      })
      .join('');
    out.push(
      `<w:num w:numId="${escapeAttr(inst.numId)}">` +
        `<w:abstractNumId w:val="${escapeAttr(inst.abstractNumId)}"/>${overrides}</w:num>`,
    );
  }
  const inner = bullets.join('') + out.join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
    (bullets.length > 0
      ? ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' + VML_NS
      : '') +
    ` xmlns:w14="${W14_NS}" xmlns:mc="${MC_NS}" mc:Ignorable="w14">${inner}</w:numbering>`
  );
}

// Word's own number formats beyond §17.18.59, by the `w:format` sample it
// names each with in a `w:numFmt w:val="custom"` (the reader's CUSTOM_FORMATS).
const CUSTOM_FORMAT_SAMPLES: ReadonlyMap<NumberingFormat, string> = new Map(
  [...CUSTOM_FORMATS].map(([sample, format]) => [format, sample]),
);

/**
 * §17.9.17 `w:numFmt`. One of Word's own formats goes out as Word writes it: the
 * `custom` numFmt with its sample as the Choice of an `mc:AlternateContent`
 * that requires `w14`, and decimal as the Fallback for a reader without it.
 */
function numFmtXml(format: NumberingFormat): string {
  const sample = CUSTOM_FORMAT_SAMPLES.get(format);
  return sample === undefined
    ? `<w:numFmt w:val="${format}"/>`
    : '<mc:AlternateContent><mc:Choice Requires="w14">' +
        `<w:numFmt w:val="custom" w:format="${escapeAttr(sample)}"/>` +
        '</mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>';
}

/**
 * §17.11.17 `w:numFmt` of a `w:footnotePr` or `w:endnotePr`: plain, because a
 * note's numerals take no `custom` sample; one of Word's own formats with a
 * sample is written as decimal, its Fallback.
 */
function noteNumFmtXml(format: NumberingFormat): string {
  return `<w:numFmt w:val="${CUSTOM_FORMAT_SAMPLES.has(format) ? 'decimal' : format}"/>`;
}

function levelXml(level: NumberingLevel, bulletId: number | undefined): string {
  const inner: Array<string> = [`<w:start w:val="${level.start}"/>`, numFmtXml(level.format)];
  // §17.9.11, then §17.9.4 legal numbering: after `w:numFmt` (and before and after the `w:pStyle`
  // not written) in the schema's order.
  if (level.restartAfter !== undefined) {
    inner.push(`<w:lvlRestart w:val="${String(level.restartAfter)}"/>`);
  }
  if (level.isLegal === true) inner.push('<w:isLgl/>');
  // §17.9.29 — between `w:numFmt` and `w:lvlText` in the schema's order; left
  // out, the marker re-reads with the default tab after it.
  if (level.suffix !== undefined) inner.push(`<w:suff w:val="${level.suffix}"/>`);
  inner.push(`<w:lvlText w:val="${escapeAttr(level.lvlText)}"/>`);
  // §17.9.9 — the picture in the glyph's place.
  if (bulletId !== undefined) inner.push(`<w:lvlPicBulletId w:val="${String(bulletId)}"/>`);
  const pPr = rawParaPrXml(level.paragraphProperties);
  if (pPr) inner.push(pPr);
  const rPr = rawRunPrXml(level.runProperties);
  if (rPr) inner.push(rPr);
  return `<w:lvl w:ilvl="${level.ilvl}">${inner.join('')}</w:lvl>`;
}

// A numbering level's RAW (sparse) paragraph props — present fields only,
// no delta-against-defaults (unlike the resolved-body serializer above).
function rawParaPrXml(p: ParagraphProperties): string {
  const attrs: Array<string> = [];
  // `!== undefined` is not enough: `NaN` is defined, and no measurement.
  if (p.indentLeft !== undefined && stated(p.indentLeft)) {
    attrs.push(`w:left="${twips(p.indentLeft)}"`);
  }
  if (p.indentRight !== undefined && stated(p.indentRight)) {
    attrs.push(`w:right="${twips(p.indentRight)}"`);
  }
  if (p.indentFirstLine !== undefined && stated(p.indentFirstLine)) {
    if (p.indentFirstLine < 0) attrs.push(`w:hanging="${twips(-p.indentFirstLine)}"`);
    else attrs.push(`w:firstLine="${twips(p.indentFirstLine)}"`);
  }
  // §17.18.90 `num` — the stop the text after the number stands at, as Word
  // spells it in a level.
  const stops = (p.tabs ?? []).map((t) => {
    const val = t.alignment === 'left' ? 'num' : t.alignment;
    const leader = t.leader !== undefined ? ` w:leader="${t.leader}"` : '';
    return `<w:tab w:val="${val}" w:pos="${String(twips(t.positionPt))}"${leader}/>`;
  });
  const tabs = stops.length > 0 ? `<w:tabs>${stops.join('')}</w:tabs>` : '';
  const ind = attrs.length > 0 ? `<w:ind ${attrs.join(' ')}/>` : '';
  const jc =
    p.alignment !== undefined && JC.has(p.alignment) ? `<w:jc w:val="${p.alignment}"/>` : '';
  // §17.3.1.26 — the schema's order; see `pPrBody`.
  const inner = tabs + ind + jc;
  return inner !== '' ? `<w:pPr>${inner}</w:pPr>` : '';
}

function rawRunPrXml(r: RunProperties): string {
  // §17.3.2.28 — the schema's own order; see `rPrXml`.
  const out: Array<string> = [];
  const fonts =
    r.fontFamily || r.fontHint !== undefined ? rawRFontsXml(r.fontFamily ?? {}, r.fontHint) : '';
  if (fonts) out.push(fonts);
  const flags: ReadonlyArray<readonly [string, boolean | undefined]> = [
    ['w:b', r.bold],
    ['w:bCs', r.boldCs],
    ['w:i', r.italic],
    ['w:iCs', r.italicCs],
    ['w:caps', r.caps],
    ['w:smallCaps', r.smallCaps],
    ['w:strike', r.strike],
    ['w:vanish', r.hidden],
    ['w:webHidden', r.webHidden],
  ];
  for (const [tag, on] of flags) if (on !== undefined) out.push(toggle(tag, on));
  if (r.colorHex !== undefined) {
    out.push(`<w:color w:val="${r.colorAuto === true ? 'auto' : r.colorHex}"/>`);
  }
  if (r.letterSpacingPt !== undefined) {
    out.push(`<w:spacing w:val="${String(Math.round(r.letterSpacingPt * 20))}"/>`);
  }
  if (r.widthScale !== undefined) {
    out.push(
      `<w:w w:val="${String(Math.min(600, Math.max(1, Math.round(r.widthScale * 100))))}"/>`,
    );
  }
  if (r.kerningMinPt !== undefined) {
    out.push(`<w:kern w:val="${String(Math.round(r.kerningMinPt * 2))}"/>`);
  }
  if (r.raisePt !== undefined) {
    out.push(`<w:position w:val="${String(Math.round(r.raisePt * 2))}"/>`);
  }
  if (r.fontSizePt !== undefined) out.push(`<w:sz w:val="${Math.round(r.fontSizePt * 2)}"/>`);
  if (r.fontSizeCsPt !== undefined) {
    out.push(`<w:szCs w:val="${Math.round(r.fontSizeCsPt * 2)}"/>`);
  }
  out.push(...highlightXml(r.highlightColorHex));
  if (r.underline !== undefined || r.underlineColorHex !== undefined) out.push(underlineXml(r));
  if (r.shadingColorHex !== undefined) out.push(runShdXml(r.shadingColorHex));
  if (r.verticalAlign !== undefined) out.push(`<w:vertAlign w:val="${r.verticalAlign}"/>`);
  if (r.rtl !== undefined) out.push(toggle('w:rtl', r.rtl));
  if (r.complexScript !== undefined) out.push(toggle('w:cs', r.complexScript));
  const lang = langXml(r);
  if (lang) out.push(lang);
  if (r.specVanish !== undefined) out.push(toggle('w:specVanish', r.specVanish));
  if (r.ligatures !== undefined) out.push(`<w14:ligatures w14:val="${r.ligatures}"/>`);
  return out.length > 0 ? `<w:rPr>${out.join('')}</w:rPr>` : '';
}

function rawRFontsXml(fonts: FontFamilyMap, hint?: RunProperties['fontHint']): string {
  const attrs: Array<string> = [];
  if (fonts.ascii) attrs.push(`w:ascii="${escapeAttr(fonts.ascii)}"`);
  if (fonts.hAnsi) attrs.push(`w:hAnsi="${escapeAttr(fonts.hAnsi)}"`);
  if (fonts.eastAsia) attrs.push(`w:eastAsia="${escapeAttr(fonts.eastAsia)}"`);
  if (fonts.cs) attrs.push(`w:cs="${escapeAttr(fonts.cs)}"`);
  if (hint !== undefined) attrs.push(`w:hint="${hint}"`);
  return attrs.length > 0 ? `<w:rFonts ${attrs.join(' ')}/>` : '';
}

/** The longest side of a page Word makes: 22 inches, in twips. */
const WORD_PAGE_MAX_TWIPS = 31_680;

/**
 * §17.6.13 — a section on a page Word makes. A PDF's page and a slide may be
 * larger than any of Word's; such a side is written at 22 inches, and what
 * stands past it is off the paper. The right and the bottom margin give up what
 * the page loses, as far as they reach, so that the lines stay as wide as they
 * were.
 *
 * @param section The section's properties.
 * @param losses  Told of each size of page cut so, once.
 */
function onWordsPaper(section: SectionProperties, losses: Array<Loss>): SectionProperties {
  const { pageSize, margins } = section;
  if (!pageSize) return section;
  const most = pt(WORD_PAGE_MAX_TWIPS / 20);
  const side = (length: Pt): Pt => (Math.round(length * 20) > WORD_PAGE_MAX_TWIPS ? most : length);
  const [width, height] = [side(pageSize.width), side(pageSize.height)];
  if (width === pageSize.width && height === pageSize.height) return section;
  const inches = (length: number): string => String(Math.round((length / 72) * 10) / 10);
  const detail =
    `a page of ${inches(pageSize.width)} × ${inches(pageSize.height)} inches is written as one of ` +
    `${inches(width)} × ${inches(height)}: Word makes none longer than 22`;
  if (!losses.some((loss) => loss.detail === detail)) {
    losses.push({ severity: 'degraded', feature: FEATURES.sections, detail });
  }
  const less = (margin: Pt, by: number): Pt => pt(Math.min(margin, Math.max(0, margin - by)));
  return {
    ...section,
    pageSize: { ...pageSize, width, height },
    ...(margins
      ? {
          margins: {
            ...margins,
            right: less(margins.right, pageSize.width - width),
            bottom: less(margins.bottom, pageSize.height - height),
          },
        }
      : {}),
  };
}

// §17.6.17 — the section. Header/footer references first (Word's child order),
// then page size/margins, columns, the titlePg toggle and the text direction.
function sectPrXml(s: SectionProperties, hf: HeaderFooterRefs): string {
  const parts: Array<string> = [];
  for (const h of hf.headers) {
    parts.push(`<w:headerReference w:type="${h.type}" r:id="${h.relId}"/>`);
  }
  for (const f of hf.footers) {
    parts.push(`<w:footerReference w:type="${f.type}" r:id="${f.relId}"/>`);
  }
  // §17.11.11/§17.11.5 — the numerals the section's notes print in, the
  // number they start at and where their count starts again, after the
  // references, in the schema's order.
  const notePr = (
    tag: 'footnotePr' | 'endnotePr',
    format: NumberingFormat | undefined,
    start: number | undefined,
    restart: NoteNumberRestart | undefined,
  ): void => {
    const inner =
      (format !== undefined ? noteNumFmtXml(format) : '') +
      (start !== undefined ? `<w:numStart w:val="${start}"/>` : '') +
      (restart !== undefined ? `<w:numRestart w:val="${restart}"/>` : '');
    if (inner !== '') parts.push(`<w:${tag}>${inner}</w:${tag}>`);
  };
  notePr('footnotePr', s.footnoteFormat, s.footnoteNumberStart, s.footnoteNumberRestart);
  notePr('endnotePr', s.endnoteFormat, s.endnoteNumberStart, s.endnoteNumberRestart);
  // §17.6.22 — where the section starts, which Word writes between the
  // references and the page size. Left out, a section that asked for the next
  // odd sheet came back asking for the next sheet.
  if (s.sectionStart !== undefined && s.sectionStart !== 'nextPage') {
    parts.push(`<w:type w:val="${s.sectionStart}"/>`);
  }
  if (s.pageSize) {
    const orient = s.pageSize.orientation === 'landscape' ? ' w:orient="landscape"' : '';
    parts.push(
      `<w:pgSz w:w="${twips(s.pageSize.width)}" w:h="${twips(s.pageSize.height)}"${orient}/>`,
    );
  }
  if (s.margins) {
    const m = s.margins;
    // §17.6.11 — the schema requires all seven. A header or footer whose place
    // is not stated stands half an inch in, as the layout sets it; the binding
    // space is on the side `w:gutterAtTop` leaves it.
    parts.push(
      `<w:pgMar w:top="${twips(m.top)}" w:right="${twips(m.right)}"` +
        ` w:bottom="${twips(m.bottom)}" w:left="${twips(m.left)}"` +
        ` w:header="${twips(m.header ?? 36)}" w:footer="${twips(m.footer ?? 36)}"` +
        ` w:gutter="${twips(m.gutter ?? 0)}"/>`,
    );
  }
  // §17.6.10 — the rules around the page, and the pages they are drawn on.
  if (s.pageBorders) {
    const { borders, offsetFrom, display } = s.pageBorders;
    const attrs =
      (display !== undefined ? ` w:display="${display}"` : '') +
      (offsetFrom === 'page' ? ' w:offsetFrom="page"' : '');
    parts.push(bordersXml('w:pgBorders', borders).replace('<w:pgBorders', `$&${attrs}`));
  }
  // §17.6.8 — the numbers beside the section's lines. `w:start` is how many are
  // passed over before the first (MS-OI29500 2.1.215).
  if (s.lineNumbering) {
    const { countBy, start, distancePt, restart } = s.lineNumbering;
    parts.push(
      `<w:lnNumType w:countBy="${String(countBy)}"` +
        (start !== 1 ? ` w:start="${String(start - 1)}"` : '') +
        (distancePt !== undefined ? ` w:distance="${twips(distancePt)}"` : '') +
        (restart !== 'newPage' ? ` w:restart="${restart}"` : '') +
        '/>',
    );
  }
  // §17.6.12 — how the section numbers its pages, and from what. Left out,
  // front matter numbered i, ii, iii printed 1, 2, 3 and the body went on
  // counting from there instead of starting again at 1.
  if (s.pageNumberFormat !== undefined || s.pageNumberStart !== undefined) {
    // A page number in one of Word's own formats has no §17.18.59 name, and
    // Word writes it decimal, as the list format's Fallback.
    const pgFmt = s.pageNumberFormat;
    const fmt =
      pgFmt !== undefined ? ` w:fmt="${CUSTOM_FORMAT_SAMPLES.has(pgFmt) ? 'decimal' : pgFmt}"` : '';
    const start = s.pageNumberStart !== undefined ? ` w:start="${String(s.pageNumberStart)}"` : '';
    parts.push(`<w:pgNumType${fmt}${start}/>`);
  }
  if (s.columns) parts.push(colsXml(s.columns));
  if (s.titlePg) parts.push('<w:titlePg/>');
  // §17.6.20 — which way the lines run, after the title-page toggle as
  // CT_SectPr orders them.
  if (s.textDirection) parts.push(`<w:textDirection w:val="${s.textDirection}"/>`);
  // §17.6.5 — the grid the section's lines stand on, all but those of a
  // paragraph that says `w:snapToGrid w:val="0"`. Left out, a page ruled at 18pt
  // came back at its fonts' own line heights.
  if (s.gridLinePitchPt !== undefined) {
    parts.push(`<w:docGrid w:type="lines" w:linePitch="${twips(s.gridLinePitchPt)}"/>`);
  }
  // [MS-DOCX] — the columns the footnotes are set in, last, as Word writes it.
  if (s.footnoteColumns !== undefined) {
    parts.push(`<w15:footnoteColumns w:val="${String(s.footnoteColumns)}"/>`);
  }
  if (parts.length === 0) return '';
  return `<w:sectPr>${parts.join('')}</w:sectPr>`;
}

// §17.6.4 w:cols: explicit per-column widths when present, else N equal columns
// with the shared gutter.
function colsXml(cols: SectionColumns): string {
  // §17.6.4 `w:sep` — the rule down each gap.
  const sep = cols.separator === true ? ' w:sep="1"' : '';
  if (cols.explicit && cols.explicit.length > 0) {
    const inner = cols.explicit
      .map((c) => `<w:col w:w="${twips(c.widthPt)}" w:space="${twips(c.spacePt)}"/>`)
      .join('');
    return `<w:cols w:num="${cols.explicit.length}"${sep} w:equalWidth="0">${inner}</w:cols>`;
  }
  return `<w:cols w:num="${cols.count}"${sep} w:space="${twips(cols.spacePt)}"/>`;
}

const twips = (pt: number): number => Math.round(pt * 20);
