// Legacy `.doc` reader (DOC-1..11) — the DocumentReader that sniffs a Word
// 97–2003 binary file (an OLE2/CFB container with a `WordDocument` stream) and
// reads its text, run/paragraph formatting, tables, inline images,
// headers/footers and list items into the same FlowDoc the OOXML docx reader
// produces, so the whole render pipeline (projection → PDF/SVG/HTML, re-write to
// .docx) works on a legacy `.doc` the way it already does for `.xls`. The shared
// CFB container reader (`src/core/ole`) is the keystone both legacy formats reuse.
//
// Scope: paragraphs of formatted runs — bold / italic / underline / font size /
// fonts / colour / highlight / shading (CHPX) on each run, alignment / indentation /
// spacing / tab stops (PAPX) on each paragraph, tables (in-table paragraphs grouped
// into a row/cell grid on the union of every row's cell edges from sprmTDefTable,
// with spans, cells of several paragraphs, header rows and row heights), inline
// images (the picture char's CHPX → a PICF in the Data stream), floating pictures
// (an FSPA anchor joined to its OfficeArt shape and BLIP), fields (resolved to their
// cached result), the section's headers/footers (the PlcfHdd stories), list items
// (sprmPIlfo/sprmPIlvl → the LST/LVL number format or bullet — DOC-10 — and the
// document's numbering: each LST an abstract list, each LFO an instance) and table
// cell borders + merges (the row's TC80 array in sprmTDefTable — DOC-11).

import type {
  AbstractNumbering,
  Alignment,
  BodyElement,
  Border,
  CellBorders,
  CellMargins,
  CellMerge,
  FloatAnchor,
  FontFamilyMap,
  FrameProperties,
  HeaderFooterReference,
  HeaderFooterType,
  ImageBlock,
  InlineImage,
  NoteNumberRestart,
  NoteSeparatorKind,
  Numbering,
  NumberingFormat,
  NumberingInstance,
  NumberingLevel,
  NumberingSuffix,
  PageMargins,
  ParagraphProperties,
  RowProperties,
  Run,
  RunProperties,
  Section,
  SectionColumns,
  SectionProperties,
  ShapeBlock,
  ShapeFill,
  ShapeTextBody,
  Style,
  StyleSheet,
  TabStop,
  Table,
  TableCell,
  UnderlineStyle,
} from '@/core/document-model';
import type { DocumentReader, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss, Pt } from '@/core/ir';
import type {
  DocBorder,
  DocCellEdge,
  DocCharProps,
  DocColumns,
  DocContent,
  DocDrawingsNotRead,
  DocFloat,
  DocListTables,
  DocLvl,
  DocMargins,
  DocNoteSeparators,
  DocPageBorders,
  DocParaEdge,
  DocParaProps,
  DocParagraph,
  DocPicture,
  DocRun,
  DocSection,
  DocShape,
  DocSpin,
  DocTab,
  DocTableBorders,
  DocTc,
  DocTextFlow,
} from '@/word/doc/doc-text';

import { FEATURES, ResourceStore, pt, twipsToPt } from '@/core/ir';
import { formatCounter, startsAgain } from '@/core/numbering';
import { isCfb, openCfb } from '@/core/ole/cfb';
import {
  customGeometryOf,
  isLineShapeType,
  shapeFillOf,
  shapeLineOf,
  textAnchorOf,
} from '@/core/ole/office-art';
import { cropInFrame } from '@/core/drawingml/picture-frame';
import { legacyGeometry } from '@/core/ole/legacy-shapes';
import { EMPTY_STYLE_SHEET, resolveBodyStyles } from '@/core/style-cascade';
import { isTextFrame } from '@/core/style-cascade/text-frame';
import { extractDocContent, listLevel } from '@/word/doc/doc-text';
import { lcidTag } from '@/word/doc/lcid';
import { textPathBody, textPathPaint } from '@/word/word-art';
import { HTML_AUTO_SPACING_PT } from '@/word/paragraph-properties';
import { stBorderRule } from '@/word/st-border';
import { tellOnce } from '@/core/drawingml/shape-losses';
import { sectionDirection, tellOfVerticalWords } from '@/word/vertical-words';

const ZERO_WIDTH_SPACE = '​';

// US Letter (612pt) minus one-inch margins each side — the table's column band.
const CONTENT_WIDTH_PT = 468;
// A list item whose level the list tables don't hold renders with a generic
// bullet per level + a quarter-inch indent per level.
const LIST_BULLETS = ['•', '◦', '▪'];
const LIST_INDENT_PT = 18;
const DEFAULT_COLUMN_SPACE_TWIPS = 720; // what sprmSDxaColumns is taken for unstated

// What each LVLF ixchFollow puts after the number text: 0 a tab, 1 a space,
// 2 nothing.
const LVL_SUFFIX: ReadonlyArray<NumberingSuffix> = ['tab', 'space', 'nothing'];

// The MSONFC codes ([MS-DOC] MSONFC) a number is set in → the .docx format,
// by index: what Word for Mac prints for each code and writes for it in a .docx
// (its own .doc of every format, and its own .doc with each code patched in).
// 40 is no format Word writes and numbers in digits; 60–68 are Word's formats
// beyond §17.18.59 (Greek, the zero-padded, Turkish and Bulgarian). Word writes
// bahtText and dollarText as 0, decimal.
const NFC_FORMATS: ReadonlyArray<NumberingFormat> = [
  'decimal', // 0
  'upperRoman', // 1
  'lowerRoman', // 2
  'upperLetter', // 3
  'lowerLetter', // 4
  'ordinal', // 5
  'cardinalText', // 6
  'ordinalText', // 7
  'hex', // 8
  'chicago', // 9
  'ideographDigital', // 10
  'japaneseCounting', // 11
  'aiueo', // 12
  'iroha', // 13
  'decimalFullWidth', // 14
  'decimalHalfWidth', // 15
  'japaneseLegal', // 16
  'japaneseDigitalTenThousand', // 17
  'decimalEnclosedCircle', // 18
  'decimalFullWidth2', // 19
  'aiueoFullWidth', // 20
  'irohaFullWidth', // 21
  'decimalZero', // 22
  'bullet', // 23
  'ganada', // 24
  'chosung', // 25
  'decimalEnclosedFullstop', // 26
  'decimalEnclosedParen', // 27
  'decimalEnclosedCircleChinese', // 28
  'ideographEnclosedCircle', // 29
  'ideographTraditional', // 30
  'ideographZodiac', // 31
  'ideographZodiacTraditional', // 32
  'taiwaneseCounting', // 33
  'ideographLegalTraditional', // 34
  'taiwaneseCountingThousand', // 35
  'taiwaneseDigital', // 36
  'chineseCounting', // 37
  'chineseLegalSimplified', // 38
  'chineseCountingThousand', // 39
  'decimal', // 40
  'koreanDigital', // 41
  'koreanCounting', // 42
  'koreanLegal', // 43
  'koreanDigital2', // 44
  'hebrew1', // 45
  'arabicAlpha', // 46
  'hebrew2', // 47
  'arabicAbjad', // 48
  'hindiVowels', // 49
  'hindiConsonants', // 50
  'hindiNumbers', // 51
  'hindiCounting', // 52
  'thaiLetters', // 53
  'thaiNumbers', // 54
  'thaiCounting', // 55
  'vietnameseCounting', // 56
  'numberInDash', // 57
  'russianLower', // 58
  'russianUpper', // 59
  'greekLower', // 60
  'greekUpper', // 61
  'decimalZero3', // 62
  'decimalZero4', // 63
  'decimalZero5', // 64
  'turkishLower', // 65
  'turkishUpper', // 66
  'bulgarianLower', // 67
  'bulgarianUpper', // 68
];
const NFC_NONE = 0xff;
function nfcFormat(nfc: number): NumberingFormat {
  return NFC_FORMATS[nfc] ?? 'none';
}
// A code no format has — 69 and up, but 255 — and Word prints no marker at all,
// the level's template with it: "(%1)" in nfc 254 is nothing, where nfc 255
// (msonfcNone) prints the "()". It writes such a level to a .docx as
// numFmt none with an empty lvlText.
function blankLevel(lvl: DocLvl): boolean {
  return lvl.nfc >= NFC_FORMATS.length && lvl.nfc !== NFC_NONE;
}

// A level's number text is literal — a bullet, or a template that numbers
// nothing — and is written as it stands, but for the placeholders (code units
// 0–8) a bullet's may hold, which are no text.
function literalLevel(lvl: DocLvl): boolean {
  return lvl.nfc === 23 || !lvl.xst.some((cu) => cu <= 8);
}
function literalText(lvl: DocLvl): string {
  return String.fromCharCode(...lvl.xst.filter((cu) => cu > 8));
}

/**
 * A list item's number: the marker text, what parts it from the item's text,
 * and the level it is numbered at (a simple list's one, whatever the item says).
 */
interface ListMarker {
  readonly text: string;
  readonly follow: NumberingSuffix;
  readonly ilvl: number;
}

// A list marker resolver (DOC-10): maps a list paragraph's (ilfo, ilvl) to its
// rendered marker text — a real number ("1.", "a)", "iii.") or a bullet glyph,
// with whatever the level puts after it — keeping per-(lsid, level) running
// counters across the body. Returns undefined when the list tables can't
// resolve the level (the caller uses a generic bullet).
//
// It counts as the .docx numbering (`NumberingState`) a .doc is written into
// counts, and as Word numbers that .docx: one count per LIST, whichever of its
// LFOs an item names (57603.doc has ten LFOs over its list -5) — items of two
// LFOs over one list, alternating, are 1, 2, 3, 4 in Word, as two `w:num`s over
// one `w:abstractNum` — every item a level further out starting the deeper
// levels again, a bullet's too, but those the list says count on
// (LVLF.fNoRestart), and an LFO that starts a level again (LFOLVL
// fStartAt) doing so once, where it is first used, as a `w:startOverride`
// does: 1, 2, then 5, 6 and on to 7 under the first LFO.
//
// A number in words or an ordinal is spelled in the language of the item's
// mark, as Word spells a .docx's (see `applyNumbering`).
//
// The lists in the text boxes of what it numbers count apart from it, together
// (`boxes`), as a .docx's do.
interface ListMarkers {
  readonly marker: (ilfo: number, ilvl: number, lang?: string) => ListMarker | undefined;
  readonly boxes: () => ListMarkers;
}
function createListMarkers(tables: DocListTables | undefined): ListMarkers {
  let inBoxes: ListMarkers | undefined;
  const counters = new Map<number, Array<number | undefined>>();
  const restarted = new Set<string>();
  const resolve = (ilfo: number, ilvl: number) => listLevel(tables, ilfo, ilvl);
  return {
    boxes: () => (inBoxes ??= createListMarkers(tables)),
    marker(ilfo: number, ilvl: number, lang?: string): ListMarker | undefined {
      const r = resolve(ilfo, ilvl);
      if (!r) return undefined;
      const { lsid, list, lvl } = r;
      const at = r.ilvl;
      // [MS-DOC] §2.9.150 ixchFollow — what parts the number from the text: a
      // tab, a space, or nothing. The note under 53379.doc's Table 6 asks for
      // the tab, which carries its first line out to the hanging indent its
      // second line hangs at; the space we always wrote stopped it short.
      const follow = LVL_SUFFIX[lvl.follow] ?? 'tab';
      // Advance this level's counter; the deeper levels start again.
      const col = counters.get(lsid) ?? [];
      const startOf = (l: number): number | undefined =>
        l === at ? (r.startAt ?? lvl.iStartAt) : resolveStart(ilfo, l);
      const key = `${ilfo}:${at}`;
      if (r.startAt !== undefined && !restarted.has(key)) {
        restarted.add(key);
        col[at] = r.startAt;
      } else {
        col[at] = col[at] === undefined ? (startOf(at) ?? 0) : col[at] + 1;
      }
      for (let l = at + 1; l < col.length; l++) {
        if (startsAgain(l, list.levels[l]?.restartAfter, at)) col[l] = undefined;
      }
      counters.set(lsid, col);
      if (blankLevel(lvl)) return { text: '', follow, ilvl: at };
      // A bullet / placeholder-less template renders literally.
      if (literalLevel(lvl)) {
        return { text: literalText(lvl), follow, ilvl: at };
      }
      // Each placeholder → the number of that level, formatted by that level's
      // nfc — in arabic digits, a level above this one, when this level is a
      // legal one (LVLF.fLegal).
      let out = '';
      for (const cu of lvl.xst) {
        if (cu <= 8) {
          const other = cu === at ? r : resolve(ilfo, cu);
          const nfc = other?.ilvl === cu ? other.lvl.nfc : 0;
          const format = lvl.legal === true && cu !== at ? 'decimal' : nfcFormat(nfc);
          out += formatCounter(format, col[cu] ?? startOf(cu) ?? 0, lang);
        } else {
          out += String.fromCharCode(cu);
        }
      }
      return { text: out, follow, ilvl: at };
    },
  };
  // Where an LFO starts one of its levels: its own override's start, else the
  // level's. A simple list has no level but its first.
  function resolveStart(ilfo: number, ilvl: number): number | undefined {
    const r = listLevel(tables, ilfo, ilvl);
    return r?.ilvl === ilvl ? (r.startAt ?? r.lvl.iStartAt) : undefined;
  }
}

/**
 * The document's lists as a .docx numbering (§17.9): every list (LSTF and its
 * LVLs) an abstract definition named by its place in the PlfLst, every LFO an
 * instance of the list it names — numbered by the `sprmPIlfo` that names it —
 * and the LFO's LFOLVLs that instance's level overrides. A paragraph's list
 * reference (`numId` = its ilfo) resolves through it to the marker
 * `createListMarkers` gives it, so a .doc written as a .docx comes back with
 * the numbers it was read with.
 *
 * Each level states its number's format, template, start and what follows it,
 * and the indents, stops and character properties its items take; the
 * paragraph's own (style → level → own, already resolved) are written beside
 * it and win.
 */
function toNumbering(tables: DocListTables | undefined): Numbering | undefined {
  if (!tables || tables.lfos.length === 0) return undefined;
  const abstractNums = new Map<string, AbstractNumbering>();
  for (const list of tables.lists.values()) {
    const levels = new Map<number, NumberingLevel>();
    list.levels.forEach((lvl, ilvl) => levels.set(ilvl, toNumberingLevel(lvl, ilvl)));
    abstractNums.set(String(list.index), { id: String(list.index), levels });
  }
  const numInstances = new Map<string, NumberingInstance>();
  tables.lfos.forEach((lfo, i) => {
    const list = tables.lists.get(lfo.lsid);
    if (!list) return;
    const numId = String(i + 1);
    const startOverrides = new Map<number, number>();
    const levelOverrides = new Map<number, NumberingLevel>();
    for (const o of lfo.levels ?? []) {
      if (list.simple && o.ilvl !== 0) continue;
      if (o.startAt !== undefined) startOverrides.set(o.ilvl, o.startAt);
      if (o.lvl) levelOverrides.set(o.ilvl, toNumberingLevel(o.lvl, o.ilvl));
    }
    numInstances.set(numId, {
      numId,
      abstractNumId: String(list.index),
      ...(startOverrides.size > 0 ? { startOverrides } : {}),
      ...(levelOverrides.size > 0 ? { levelOverrides } : {}),
    });
  });
  return numInstances.size > 0 ? { abstractNums, numInstances } : undefined;
}

// One LVL → a .docx level. The xst's placeholders (code units 0–8, the
// zero-based level whose number goes there) are §17.9.11's %1–%9.
function toNumberingLevel(lvl: DocLvl, ilvl: number): NumberingLevel {
  const lvlText = blankLevel(lvl)
    ? ''
    : literalLevel(lvl)
      ? literalText(lvl)
      : lvl.xst.map((cu) => (cu <= 8 ? `%${cu + 1}` : String.fromCharCode(cu))).join('');
  const suffix = LVL_SUFFIX[lvl.follow] ?? 'tab';
  const para = lvl.para;
  const paragraphProperties: ParagraphProperties = para
    ? toParaProperties({
        ...(para.indentLeftTwips !== undefined ? { indentLeftTwips: para.indentLeftTwips } : {}),
        ...(para.indentRightTwips !== undefined ? { indentRightTwips: para.indentRightTwips } : {}),
        ...(para.indentFirstTwips !== undefined ? { indentFirstTwips: para.indentFirstTwips } : {}),
        ...(para.tabs ? { tabs: para.tabs } : {}),
      })
    : {};
  return {
    ilvl,
    start: lvl.iStartAt,
    format: nfcFormat(lvl.nfc),
    lvlText,
    ...(lvl.legal ? { isLegal: true } : {}),
    ...(lvl.restartAfter !== undefined ? { restartAfter: lvl.restartAfter } : {}),
    ...(suffix !== 'tab' ? { suffix } : {}),
    paragraphProperties,
    runProperties: lvl.chars ? toRunProperties(lvl.chars) : {},
  };
}

// A legacy `.doc` is an OLE2 container with a `WordDocument` stream. The check
// also keeps a `.xls`/`.ppt` (or an encrypted OOXML, also a CFB) from
// mis-routing here.
function looksLikeDoc(bytes: Uint8Array): boolean {
  if (!isCfb(bytes)) return false;
  try {
    return openCfb(bytes).hasStream('WordDocument');
  } catch {
    return false;
  }
}

// The text + run + paragraph formatting is read; the higher-level structure is
// not all read. Reported (degraded, keyed on text) so a caller's loss report is
// honest.
const DOC_TEXT_LOSS: Loss = {
  severity: 'degraded',
  feature: FEATURES.text,
  detail:
    "legacy .doc: the document text, run formatting (bold/italic/underline/size/colour/highlight/shading), paragraph formatting (alignment/indent/spacing/borders/shading), tables (with column widths, merged cells, cell borders, cell background shading, repeated header rows and row heights), inline and floating pictures (JPEG/PNG/GIF/BMP and EMF/WMF metafiles), text boxes and autoshapes (their geometry, fill, outline and arrowheads, and groups of them), fields, the section's headers/footers, footnotes and endnotes (with their custom marks and number formats) and list items (with their number format / bullet) are read; comments and a shape's adjust handles, shadow and 3-D are not (re-save as .docx for full fidelity)",
};

// The drawn objects of this document that were not read, named by kind, on a
// line of their own: what the general line above says may be missing, this one
// says is.
function drawingsLoss(n: DocDrawingsNotRead): Loss {
  const count = (k: number, one: string, many: string): string => `${k} ${k === 1 ? one : many}`;
  const parts = [
    ...(n.textBoxes > 0
      ? [
          count(
            n.textBoxes,
            'text box whose words were not found',
            'text boxes whose words were not found',
          ),
        ]
      : []),
    ...(n.shapes > 0
      ? [
          count(
            n.shapes,
            'shape that could not be drawn (a type with no preset, or a path built from formulas)',
            'shapes that could not be drawn (types with no preset, or paths built from formulas)',
          ),
        ]
      : []),
    ...(n.pictures > 0
      ? [
          count(
            n.pictures,
            'picture that could not be decoded',
            'pictures that could not be decoded',
          ),
        ]
      : []),
  ];
  return {
    severity: 'dropped',
    feature: FEATURES.shapes,
    detail: `legacy .doc: not read — ${parts.join(', ')}`,
  };
}

const DOC_ENCRYPTED_LOSS: Loss = {
  severity: 'dropped',
  feature: FEATURES.text,
  detail: 'legacy .doc is encrypted/obfuscated — its text cannot be read',
};

// A Word 6.0/95 file is read as a Word 97 one is, but for what that format
// keeps its own way: drawing objects of a kind before OfficeArt, and numbering
// stated as Word 6's autonumbered paragraphs rather than lists.
const DOC_WORD6_LOSS: Loss = {
  severity: 'degraded',
  feature: FEATURES.text,
  detail:
    'legacy .doc is a Word 6.0/95 file: the document text, run formatting, paragraph formatting, styles, tables, inline pictures, fields and the sections with their headers/footers are read; drawing objects, automatic paragraph numbering, footnotes, endnotes and comments are not (re-save as .docx for full fidelity)',
};

// The cascade of a file whose settings give no automatic space (§17.15.3).
const STATED_SPACING: StyleSheet = { ...EMPTY_STYLE_SHEET, statesSpacing: true };

/**
 * Read a legacy Word 6.0–2003 `.doc` (DOC-1..11) into the same {@link FlowDoc} the
 * OOXML docx reader produces: paragraphs of formatted runs, tables (column widths,
 * cell borders, horizontal and vertical merges, shading, header rows), inline and
 * floating pictures, text boxes and autoshapes, list items, the sections' page
 * setup, headers/footers, footnotes and endnotes. Comments and shape effects are
 * not read, so a `degraded` {@link Loss} is reported — with a
 * `dropped` one counting the drawn objects left out, if any — or a `dropped`
 * one for an encrypted file. A Word
 * 6.0/95 file is read the same way, but for its drawing objects, automatic
 * numbering and notes, which its own `degraded` loss names.
 *
 * @param bytes The `.doc` (OLE2/CFB) bytes.
 * @returns The projected {@link FlowDoc} and the read loss(es).
 */
export function readDoc(bytes: Uint8Array): ReadResult<FlowDoc> {
  const content = extractDocContent(bytes);
  const resources = new ResourceStore();
  const { body, sectionEnds } = buildBody(content, resources);
  const numbering = toNumbering(content.listTables);

  // Header/footer stories → a named-body map + each section's references. A
  // story a section takes from the one before is the same array, and so the
  // same band.
  const headersFooters = new Map<string, ReadonlyArray<BodyElement>>();
  const bandIds = new Map<ReadonlyArray<DocParagraph>, string>();
  // Word numbers the list items of the headers and footers in one count of
  // their own, the body's apart, story by story in the order the .doc keeps
  // them ([MS-DOC] PlcfHdd): each section's even header, header, even
  // footer, footer, first-page header, first-page footer — 1, 2–3, 4, 5, 6, 7
  // in Word's own .doc of such a document, and 8 in the next section's own
  // header. A story a section takes from the one before is counted once, where
  // it first appears. Mapped without a count, every band's list item stood
  // behind a generic bullet.
  const sheet = content.doNotUseHTMLParagraphAutoSpacing ? STATED_SPACING : EMPTY_STYLE_SHEET;
  const bandMarkers = createListMarkers(content.listTables);
  const bandBodies = new Map<ReadonlyArray<DocParagraph>, Array<BodyElement>>();
  for (const hf of content.headerFooters ?? []) {
    const stories = [
      hf.evenHeader,
      hf.defaultHeader,
      hf.evenFooter,
      hf.defaultFooter,
      hf.firstHeader,
      hf.firstFooter,
    ];
    for (const story of stories) {
      if (!story || bandBodies.has(story)) continue;
      bandBodies.set(
        story,
        story.flatMap((p) => mapParagraph(p, resources, bandMarkers)),
      );
    }
  }
  const bands = (
    index: number,
  ): { headers: Array<HeaderFooterReference>; footers: Array<HeaderFooterReference> } => {
    const headers: Array<HeaderFooterReference> = [];
    const footers: Array<HeaderFooterReference> = [];
    const hf = content.headerFooters?.[index];
    const add = (
      story: ReadonlyArray<DocParagraph> | undefined,
      kind: 'header' | 'footer',
      type: HeaderFooterType,
    ): void => {
      if (!story) return;
      let id = bandIds.get(story);
      if (id === undefined) {
        id = `${kind}-${type}-${index}`;
        bandIds.set(story, id);
        headersFooters.set(
          id,
          resolveBodyStyles(
            bandBodies.get(story) ?? story.flatMap((p) => mapParagraph(p, resources, bandMarkers)),
            sheet,
          ),
        );
      }
      (kind === 'header' ? headers : footers).push({ type, relationshipId: id });
    };
    add(hf?.defaultHeader, 'header', 'default');
    add(hf?.firstHeader, 'header', 'first');
    add(hf?.evenHeader, 'header', 'even');
    add(hf?.defaultFooter, 'footer', 'default');
    add(hf?.firstFooter, 'footer', 'first');
    add(hf?.evenFooter, 'footer', 'even');
    return { headers, footers };
  };

  // A section's page size (SEP sprmSXaPage/sprmSYaPage), US Letter when it gives
  // none, where it starts (sprmSBkc), its margins and its headers and footers:
  // the first page's own when the section asks (sprmSFTitlePage), the even
  // pages' own when the document does (Dop.fFacingPages). Its page numbers are
  // what a PAGE field prints: Word numbers a section that starts its count
  // again (sprmSFPgnRestart) from sprmSPgnStart97, in the numerals sprmSNfcPgn
  // names.
  const sectionProperties = (sec: DocSection | undefined, index: number): SectionProperties => {
    const ps = sec?.pageSize;
    const sectionStart = sec?.bkc !== undefined ? sectionStartOf(sec.bkc) : undefined;
    const pageNumberFormat =
      sec?.pageNumberNfc !== undefined ? pageNumberFormatOf(sec.pageNumberNfc) : undefined;
    const footnoteFormat =
      sec?.footnoteNfc !== undefined ? noteFormatOf(sec.footnoteNfc) : undefined;
    const endnoteFormat = sec?.endnoteNfc !== undefined ? noteFormatOf(sec.endnoteNfc) : undefined;
    const footnoteNumberRestart = noteRestartOf(sec?.footnoteRnc);
    const endnoteNumberRestart = noteRestartOf(sec?.endnoteRnc);
    return {
      pageSize: ps
        ? {
            width: pt(ps.widthPt),
            height: pt(ps.heightPt),
            orientation: ps.widthPt > ps.heightPt ? 'landscape' : 'portrait',
          }
        : { width: pt(612), height: pt(792) },
      margins: toMargins(sec?.margins),
      ...bands(index),
      ...(sec?.titlePage ? { titlePg: true } : {}),
      ...sectionDirection(sec?.textFlow),
      ...(content.facingPages ? { evenAndOddHeaders: true } : {}),
      ...(sectionStart ? { sectionStart } : {}),
      ...(sec?.columns ? { columns: toColumns(sec.columns) } : {}),
      ...(sec?.pageNumberStart !== undefined ? { pageNumberStart: sec.pageNumberStart } : {}),
      ...(pageNumberFormat ? { pageNumberFormat } : {}),
      ...(footnoteFormat ? { footnoteFormat } : {}),
      ...(endnoteFormat ? { endnoteFormat } : {}),
      ...(sec?.footnoteStart !== undefined ? { footnoteNumberStart: sec.footnoteStart } : {}),
      ...(footnoteNumberRestart ? { footnoteNumberRestart } : {}),
      ...(sec?.endnoteStart !== undefined ? { endnoteNumberStart: sec.endnoteStart } : {}),
      ...(endnoteNumberRestart ? { endnoteNumberRestart } : {}),
      ...(sec?.lineNumbers
        ? { lineNumbering: toLineNumbering(sec.lineNumbers, content.lineNumberChars) }
        : {}),
      ...(sec?.pageBorders ? { pageBorders: toPageBorders(sec.pageBorders) } : {}),
    };
  };
  // §2.8.26 — a document of more than one section is laid out section by
  // section: each runs up to the paragraph its section mark closes, and the
  // next one starts where its bkc says. Read as one, a .doc of new-page
  // sections ran them all together on the first section's pages.
  const docSections = content.sections ?? [];
  const sections: Array<Section> = [];
  for (const end of sectionEnds) {
    const last = sections[sections.length - 1]?.endIndex ?? 0;
    if (end.endIndex <= last || end.endIndex >= body.length) continue;
    sections.push({
      properties: sectionProperties(docSections[end.section], end.section),
      endIndex: end.endIndex,
    });
  }
  if (sections.length > 0) {
    sections.push({
      properties: sectionProperties(docSections[docSections.length - 1], docSections.length - 1),
      endIndex: body.length,
    });
  }
  // The notes print in the numerals the last section names, as a .docx's do;
  // a document of one section has it as its only `section`. Where a tracked
  // change deleted every break, that is the last one's, as in a .docx.
  const only = sectionEnds.length === 0 ? Math.max(docSections.length - 1, 0) : 0;
  const section = sectionProperties(docSections[only], only);
  const lastSection = sections[sections.length - 1]?.properties ?? section;
  const footnotes = noteBodies(content.footnotes, content.listTables, resources, sheet);
  const endnotes = noteBodies(content.endnotes, content.listTables, resources, sheet);
  const footnoteSeparators = separatorBodies(content.footnoteSeparators, resources, sheet);
  const endnoteSeparators = separatorBodies(content.endnoteSeparators, resources, sheet);
  const doc: FlowDoc = {
    kind: 'flow',
    body: resolveBodyStyles(body, sheet),
    sections,
    section,
    styles: namedStyles(content.styleNames, content.normalChars),
    ...(numbering ? { numbering } : {}),
    resources,
    ...(headersFooters.size > 0 ? { headersFooters } : {}),
    ...(footnotes ? { footnotes } : {}),
    ...(endnotes ? { endnotes } : {}),
    ...(footnoteSeparators ? { footnoteSeparators } : {}),
    ...(endnoteSeparators ? { endnoteSeparators } : {}),
    ...(lastSection.footnoteFormat ? { footnoteFormat: lastSection.footnoteFormat } : {}),
    ...(lastSection.endnoteFormat ? { endnoteFormat: lastSection.endnoteFormat } : {}),
    ...(content.defaultTabTwips !== undefined
      ? { defaultTabStopPt: twipsToPt(content.defaultTabTwips) }
      : {}),
    ...(content.footnoteLayoutLikeWW8 ? { footnoteLayoutLikeWW8: true } : {}),
    ...(content.doNotUseHTMLParagraphAutoSpacing ? { doNotUseHTMLParagraphAutoSpacing: true } : {}),
    ...(content.fontTable ? { fontTable: content.fontTable } : {}),
    typesetBy: 'word',
    directionStated: true,
    floatsOverText: 'drawings',
  };
  if (content.encrypted) return { doc, losses: [DOC_ENCRYPTED_LOSS] };
  const losses: Array<Loss> = [
    content.word6 ? DOC_WORD6_LOSS : DOC_TEXT_LOSS,
    ...(content.drawingsNotRead ? [drawingsLoss(content.drawingsNotRead)] : []),
  ];
  tellOfVerticalWords(doc, tellOnce(losses));
  return { doc, losses };
}

/**
 * A kind of note's stories, by id, as the body is read: paragraphs, tables and
 * pictures. Word numbers the list items of all the footnotes in one count of
 * their own, note after note in the order the body refers to them, which is
 * the order the .doc keeps them in; and the endnotes' in another (see
 * `applyNumberingToNotes`).
 */
function noteBodies(
  stories: ReadonlyArray<ReadonlyArray<DocParagraph>> | undefined,
  listTables: DocListTables | undefined,
  resources: ResourceStore,
  sheet: StyleSheet,
): ReadonlyMap<string, ReadonlyArray<BodyElement>> | undefined {
  if (!stories || stories.length === 0) return undefined;
  const markers = createListMarkers(listTables);
  const notes = new Map<string, ReadonlyArray<BodyElement>>();
  stories.forEach((story, i) => {
    notes.set(String(i + 1), resolveBodyStyles(groupTables(story, resources, markers, []), sheet));
  });
  return notes;
}

// What a kind of note opens with, as a .docx's separators are read.
function separatorBodies(
  separators: DocNoteSeparators | undefined,
  resources: ResourceStore,
  sheet: StyleSheet,
): ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>> | undefined {
  if (!separators) return undefined;
  return new Map(
    [...separators].map(([kind, story]) => [
      kind,
      resolveBodyStyles(groupTables(story, resources, createListMarkers(undefined), []), sheet),
    ]),
  );
}

// Where a section ends in the body: the index past the last element of the
// paragraph its section mark closes, and that section's index.
interface SectionEnd {
  readonly section: number;
  readonly endIndex: number;
}

// Group the extracted paragraphs into the FlowDoc body: runs of in-table
// paragraphs become Tables; everything else is a paragraph. doc-text has already
// split paragraphs at the CR / cell / section mark and cleaned the control
// characters.
function buildBody(
  content: DocContent,
  resources: ResourceStore,
): { body: Array<BodyElement>; sectionEnds: ReadonlyArray<SectionEnd> } {
  const markers = createListMarkers(content.listTables);
  const sectionEnds: Array<SectionEnd> = [];
  const body = groupTables(content.paragraphs, resources, markers, sectionEnds);
  // A document ends with a trailing paragraph mark — drop the empty tail it adds.
  while (body.length > 1 && isEmptyParagraph(body[body.length - 1]!)) body.pop();
  if (body.length === 0) body.push(emptyParagraph());
  return { body, sectionEnds };
}

// Consecutive in-table paragraphs (sprmPFInTable) collapse into one Table; the
// rest map straight to paragraphs (and image blocks). Each paragraph a section
// mark closes notes where its section ends in `sectionEnds`.
function groupTables(
  paras: ReadonlyArray<DocParagraph>,
  resources: ResourceStore,
  markers: ListMarkers,
  sectionEnds: Array<SectionEnd>,
): Array<BodyElement> {
  const out: Array<BodyElement> = [];
  let i = 0;
  while (i < paras.length) {
    if (paras[i]!.props.inTable) {
      const group: Array<DocParagraph> = [];
      while (i < paras.length && paras[i]!.props.inTable) group.push(paras[i++]!);
      const rows = tableRows(group);
      if (rows.length > 0) {
        out.push({ kind: 'table', table: buildTable(rows, resources, markers) });
      }
    } else {
      const p = paras[i++]!;
      out.push(...mapParagraph(p, resources, markers));
      if (p.sectionEnd !== undefined) {
        // Its mark is the break itself, a line only where one is due (see the
        // layout's sectionMark), as a .docx paragraph's that holds `w:sectPr`.
        const el = out[out.length - 1];
        if (el?.kind === 'paragraph') {
          const { paragraph } = el;
          const properties = { ...paragraph.properties, sectionBreak: true };
          out[out.length - 1] = { ...el, paragraph: { ...paragraph, properties } };
        }
        sectionEnds.push({ section: p.sectionEnd, endIndex: out.length });
      }
    }
  }
  return out;
}

// Split a run of in-table paragraphs into rows at each TTP (rowEnd), less those
// a tracked change deleted: the row's own mark says so, as `w:trPr/w:del` does,
// or every mark in it (see `isDeletedRow` of the .docx's tables).
function tableRows(group: ReadonlyArray<DocParagraph>): Array<Array<DocParagraph>> {
  const rows: Array<Array<DocParagraph>> = [];
  let row: Array<DocParagraph> = [];
  const close = (): void => {
    const own = row.find((p) => p.props.rowEnd);
    const marks = row.filter((p) => p !== own);
    const emptied = marks.length > 0 && marks.every((p) => p.mark?.deleted);
    if (!own?.mark?.deleted && !emptied) rows.push(row);
    row = [];
  };
  for (const p of group) {
    row.push(p);
    if (p.props.rowEnd) close();
  }
  if (row.length > 0) close(); // no TTP
  return rows;
}

// Each row is laid on the table's grid by its OWN cell edges: a .doc states them
// per row (each TTP's sprmTDefTable), and a row with fewer, wider cells — F10's
// "Итого", two cells over five columns — spans the columns its edges cover.
// Per-cell borders come from the row's TC80s (DOC-7/DOC-11); vertical-merge
// markers are resolved down each grid column into CellMerge roles. A default
// thin border keeps an undescribed grid visible.
function buildTable(
  rowGroups: ReadonlyArray<ReadonlyArray<DocParagraph>>,
  resources: ResourceStore,
  markers: ListMarkers,
): Table {
  // Each row's cells and the edges they use. A row with no definition of its
  // own (the last, when the table ends without a TTP) takes the one above's.
  // A definition that names more cells than the row has keeps the edges of
  // the cells there are: F11's "Итого" row declares five cells over two cell
  // marks, a table Word itself opens only by repairing it.
  let above: ReadonlyArray<number> | undefined;
  const rows = rowGroups.map((paras) => {
    const ttp = paras.find((p) => p.props.rowEnd);
    const own = (ttp?.props.cellEdgesTwips ? ttp : paras.find((p) => p.props.cellEdgesTwips))?.props
      .cellEdgesTwips;
    const defined = own ?? above;
    above = defined;
    const cells = cellParagraphs(paras);
    const edges = defined?.slice(0, cells.length + 1);
    return { paras, ttp, cells, edges: edges && edges.length >= 2 ? edges : undefined };
  });
  const grid = tableGrid(rows.map((r) => r.edges));
  const rawRows = rows.map((r) =>
    buildRawRow(r.paras, r.ttp, r.cells, r.edges, grid, resources, markers),
  );
  resolveVerticalMerges(rawRows);
  // The table's borders are its first row's: what a .doc states is each row's
  // own TAP, and Word draws no grid a row does not state (F19's 1×2 table,
  // Word's own .doc of a .docx table with no borders, prints with none). A row
  // whose table borders are not the first's takes its own into its cells.
  const tableBorders = rows.find((r) => r.ttp)?.ttp?.props.tableBorders;
  const tableKey = JSON.stringify(tableBorders ?? {});
  rows.forEach((r, i) => {
    if (!r.ttp || JSON.stringify(r.ttp.props.tableBorders ?? {}) === tableKey) return;
    stateRowBorders(rawRows[i]!, r.ttp.props.tableBorders ?? {}, i === 0, i === rows.length - 1);
  });
  const borders = toTableBorders(tableBorders);

  const cols = Math.max(
    grid.length - 1,
    ...rawRows.map((row) => row.cells.reduce((end, c) => Math.max(end, c.gridCol + c.colSpan), 0)),
  );
  // The cells' padding, from the first row that states one: Word lets each
  // row say it, but the table's own is what the docx writer has a place for.
  // A table whose rows define their cells but state no padding has none
  // beside its text: dxaGapHalf is 0 in the TAP a row starts from ([MS-DOC]
  // TAP), not the 5.4pt (108 twips) a .docx assumes. F11 states none, and read
  // with the .docx's padding its "Кол. 10" broke onto two lines.
  const padding = rows.find((r) => r.ttp?.props.cellPaddingTwips)?.ttp?.props.cellPaddingTwips;
  const margins =
    padding || grid.length >= 2 ? toCellMargins({ left: 0, right: 0, ...padding }) : undefined;
  // Where the table stands: its first edge is the left side of its first
  // cell, in twips from the text margin. A table indent counts to the TEXT in
  // that cell (the layout sets the border its padding further out), so the
  // padding goes back on. Word 97's table at the margin, edge −108 with a gap
  // of 108, stands where it did; one indented an inch is no longer flush.
  const indentTwips = grid.length >= 2 ? grid[0]! + (padding?.left ?? 0) : 0;
  return {
    properties: {
      ...(borders ? { borders } : {}),
      layout: 'fixed',
      ...(margins ? { defaultCellMargins: margins } : {}),
      ...(indentTwips !== 0 ? { indentPt: twipsToPt(indentTwips) } : {}),
    },
    grid: columnWidths(grid, Math.max(1, cols)),
    rows: rawRows.map((row) => ({ properties: row.properties, cells: row.cells.map(toTableCell) })),
  };
}

// The cells' padding in twips → the model's margins (only the sides stated).
function toCellMargins(p: NonNullable<DocParaProps['cellPaddingTwips']>): CellMargins {
  return {
    ...(p.top !== undefined ? { top: twipsToPt(p.top) } : {}),
    ...(p.right !== undefined ? { right: twipsToPt(p.right) } : {}),
    ...(p.bottom !== undefined ? { bottom: twipsToPt(p.bottom) } : {}),
    ...(p.left !== undefined ? { left: twipsToPt(p.left) } : {}),
  };
}

// Cell edges this close (twips) are one line of the grid: rows that mean the
// same column boundary may round it a twip or two apart.
const GRID_SNAP_TWIPS = 4;

// The table's grid: every row's cell edges, in order, the ones within a few
// twips of the last kept read as that one.
function tableGrid(rows: ReadonlyArray<ReadonlyArray<number> | undefined>): Array<number> {
  const all = rows.flatMap((edges) => edges ?? []).sort((a, b) => a - b);
  const grid: Array<number> = [];
  for (const x of all)
    if (grid.length === 0 || x - grid[grid.length - 1]! > GRID_SNAP_TWIPS) grid.push(x);
  return grid;
}

// The grid line nearest an edge.
function gridLine(grid: ReadonlyArray<number>, x: number): number {
  let best = 0;
  for (let i = 1; i < grid.length; i++) {
    if (Math.abs(grid[i]! - x) < Math.abs(grid[best]! - x)) best = i;
  }
  return best;
}

// The grid's column widths (twips → points). Columns past the grid — cells a
// row has beyond the edges it defines — take the grid's mean width, or share
// the content width evenly in a table that defines none.
function columnWidths(grid: ReadonlyArray<number>, cols: number) {
  const widths = [];
  for (let i = 0; i + 1 < grid.length; i++)
    widths.push(twipsToPt(Math.max(0, grid[i + 1]! - grid[i]!)));
  const span = grid.length >= 2 ? grid[grid.length - 1]! - grid[0]! : 0;
  const fill =
    widths.length > 0 && span > 0 ? twipsToPt(span / widths.length) : pt(CONTENT_WIDTH_PT / cols);
  while (widths.length < cols) widths.push(fill);
  return widths;
}

// A row's cells, each the paragraphs up to the one a cell mark (0x07) ends: a
// cell of two paragraphs has a CR between them and the mark after the second
// (F11, table 2, row 4: "4" and "Строка 04 …" in one cell). The TTP ends the
// row; holding no text, it is no cell. A row with no cell mark before its TTP
// is read a cell to each paragraph, as it was before cells held more than one.
function cellParagraphs(rowParas: ReadonlyArray<DocParagraph>): Array<Array<DocParagraph>> {
  const marked = rowParas.some((p) => p.cellMark && !p.props.rowEnd);
  const cells: Array<Array<DocParagraph>> = [];
  let pending: Array<DocParagraph> = [];
  for (const p of rowParas) {
    if (p.props.rowEnd) {
      if (!isBlank(p)) pending.push(p);
      if (pending.length > 0) cells.push(pending);
      pending = [];
      continue;
    }
    pending.push(p);
    if (!marked || p.cellMark) {
      cells.push(pending);
      pending = [];
    }
  }
  if (pending.length > 0) cells.push(pending);
  return cells;
}

// A row before its cells' vertical-merge roles are resolved.
interface RawRow {
  readonly cells: Array<RawCell>;
  readonly properties: RowProperties;
}

// A cell before its vertical-merge role is resolved, at the grid column it
// starts in and over the columns it spans.
interface RawCell {
  readonly content: Array<BodyElement>;
  width: Pt | undefined;
  borders: CellBorders | undefined;
  readonly shading: string | undefined; // background-fill hex from sprmTDefTableShd
  readonly vMergeRaw: 'restart' | 'continue' | undefined;
  readonly hMergeRaw: 'first' | 'merged' | undefined;
  readonly vertAlign: 'center' | 'bottom' | undefined;
  readonly textFlow: DocTextFlow | undefined;
  readonly gridCol: number;
  colSpan: number;
  merge?: CellMerge;
}

function buildRawRow(
  rowParas: ReadonlyArray<DocParagraph>,
  ttp: DocParagraph | undefined,
  cellParas: ReadonlyArray<ReadonlyArray<DocParagraph>>,
  edges: ReadonlyArray<number> | undefined,
  grid: ReadonlyArray<number>,
  resources: ResourceStore,
  markers: ListMarkers,
): RawRow {
  // The row's TC80 descriptors (borders + merges) + per-cell shading ride on
  // its TTP.
  const descriptors = rowParas.find((p) => p.props.cellDescriptors)?.props.cellDescriptors;
  const shadings = rowParas.find((p) => p.props.cellShadings)?.props.cellShadings;
  const gridBefore = edges ? gridLine(grid, edges[0]!) : 0;
  const cells: Array<RawCell> = [];
  let next = gridBefore;
  cellParas.forEach((paras, i) => {
    const tc = descriptors?.[i];
    const left = edges?.[i];
    const right = edges?.[i + 1];
    let gridCol = next;
    let colSpan = 1;
    let width: Pt | undefined;
    if (left !== undefined && right !== undefined && right > left) {
      gridCol = gridLine(grid, left);
      colSpan = Math.max(1, gridLine(grid, right) - gridCol);
      width = twipsToPt(right - left);
    }
    next = gridCol + colSpan;
    const cell: RawCell = {
      content: paras.flatMap((p) => mapParagraph(p, resources, markers)),
      width,
      borders: tc?.borders ? toCellBorders(tc.borders) : undefined,
      shading: shadings?.[i],
      vMergeRaw: tc?.vMerge,
      hMergeRaw: tc?.hMerge,
      vertAlign: tc?.vertAlign,
      textFlow: tc?.textFlow,
      gridCol,
      colSpan,
    };
    // Word 97's horizontal merge: a cell marked merged joins the one that
    // opened the run, which then spans its columns too, takes its right
    // border and keeps whatever text it held.
    const opened = cells[cells.length - 1];
    if (cell.hMergeRaw === 'merged' && opened?.hMergeRaw === 'first') {
      opened.colSpan = cell.gridCol + cell.colSpan - opened.gridCol;
      if (opened.width !== undefined && cell.width !== undefined)
        opened.width = pt(opened.width + cell.width);
      const rightBorder = cell.borders?.right;
      const { right: _, ...rest } = opened.borders ?? {};
      opened.borders = rightBorder
        ? { ...rest, right: rightBorder }
        : opened.borders
          ? rest
          : undefined;
      opened.content.push(...cell.content.filter((el) => !isEmptyParagraph(el)));
      return;
    }
    cells.push(cell);
  });
  if (cells.length === 0) {
    cells.push({
      content: [emptyParagraph()],
      width: undefined,
      borders: undefined,
      shading: undefined,
      vMergeRaw: undefined,
      hMergeRaw: undefined,
      vertAlign: undefined,
      textFlow: undefined,
      gridCol: gridBefore,
      colSpan: 1,
    });
  }
  // The row's own properties ride on its TTP: whether it repeats as a header,
  // whether it may break across pages, and its height (sprmTDyaRowHeight:
  // positive at least that, negative exactly its size, 0 as tall as it needs).
  const h = ttp?.props.rowHeightTwips;
  const properties: RowProperties = {
    ...(gridBefore > 0 ? { gridBefore } : {}),
    ...(ttp?.props.rowHeader ? { isHeader: true } : {}),
    ...(ttp?.props.rowCantSplit ? { cantSplit: true } : {}),
    // The TTP is the row's own mark, which a .docx's §17.4.20 `w:hidden` hides.
    ...(ttp?.mark?.hidden ? { hidden: true } : {}),
    ...(h ? { height: twipsToPt(Math.abs(h)), heightRule: h < 0 ? 'exact' : 'atLeast' } : {}),
  };
  return { cells, properties };
}

// Resolve the per-cell vertical-merge markers (DOC-11) into CellMerge roles: in
// each grid column, a `restart` followed by ≥1 `continue` becomes start /
// middle… / end (the renderer then spans the start cell down). A lone restart
// stays a normal cell. A span follows the grid column its cells start in, not
// their place in the row: rows of different cell counts would pair a cell with
// one in another column.
function resolveVerticalMerges(rows: ReadonlyArray<RawRow>): void {
  const open = new Map<number, Array<RawCell>>();
  const close = (col: number): void => {
    const span = open.get(col);
    if (span && span.length >= 2) {
      span[0]!.merge = 'start';
      span[span.length - 1]!.merge = 'end';
      for (let k = 1; k < span.length - 1; k++) span[k]!.merge = 'middle';
    }
    open.delete(col);
  };
  for (const row of rows) {
    const starts = new Set(row.cells.map((c) => c.gridCol));
    for (const col of [...open.keys()]) if (!starts.has(col)) close(col);
    for (const cell of row.cells) {
      const span = open.get(cell.gridCol);
      if (cell.vMergeRaw === 'restart') {
        close(cell.gridCol);
        open.set(cell.gridCol, [cell]);
      } else if (cell.vMergeRaw === 'continue' && span) {
        span.push(cell);
      } else {
        close(cell.gridCol);
      }
    }
  }
  for (const col of [...open.keys()]) close(col);
}

function toTableCell(raw: RawCell): TableCell {
  return {
    properties: {
      ...(raw.width ? { width: raw.width } : {}),
      ...(raw.colSpan > 1 ? { colSpan: raw.colSpan } : {}),
      ...(raw.borders ? { borders: raw.borders } : {}),
      ...(raw.shading ? { shading: { colorHex: raw.shading } } : {}),
      ...(raw.merge ? { merge: raw.merge } : {}),
      ...(raw.vertAlign ? { verticalAlign: raw.vertAlign } : {}),
      ...(raw.textFlow
        ? { textDirection: raw.textFlow === 'btLr' ? ('vert270' as const) : ('vert' as const) }
        : {}),
      ...(raw.textFlow === 'tbRlV' ? { uprightEastAsian: true as const } : {}),
    },
    content: raw.content,
  };
}

// One paragraph rule → the model's Border, as a .docx w:pBdr edge is read
// (paragraph-properties.ts, stBorderRule): a compound pattern line by line, a
// 3-D one in its greys, a wave or a hatched one in strokes, with its shadow
// and its w:space; `'none'` takes the style's away.
function toParaBorder(edge: DocParaEdge): Border {
  if (edge === 'none') return { style: 'none' };
  return {
    ...stBorderRule(edge.lineType, edge.widthEighths, edge.colorHex),
    colorHex: edge.colorHex,
    ...(edge.spacePt !== undefined ? { spacePt: pt(edge.spacePt) } : {}),
    ...(edge.shadow === true ? { shadow: true } : {}),
  };
}

// §17.3.1.24 — the paragraph's rules, by side, or undefined when it states none.
function toParaBorders(p: DocParaProps): CellBorders | undefined {
  const out: { -readonly [K in keyof CellBorders]: Border } = {};
  if (p.brcTop) out.top = toParaBorder(p.brcTop);
  if (p.brcLeft) out.left = toParaBorder(p.brcLeft);
  if (p.brcBottom) out.bottom = toParaBorder(p.brcBottom);
  if (p.brcRight) out.right = toParaBorder(p.brcRight);
  if (p.brcBetween) out.insideH = toParaBorder(p.brcBetween);
  return Object.keys(out).length > 0 ? out : undefined;
}

// §17.6.10 — a section's page rules, each drawn as a paragraph's is, with its
// space and its shadow.
function toPageBorders(b: DocPageBorders): NonNullable<SectionProperties['pageBorders']> {
  const borders: { -readonly [K in keyof CellBorders]: Border } = {};
  for (const side of ['top', 'left', 'bottom', 'right'] as const) {
    const line = b[side];
    if (line) borders[side] = toParaBorder(line);
  }
  return { borders, offsetFrom: b.offsetFrom, ...(b.display ? { display: b.display } : {}) };
}

// One border line → the model's Border.
function toBorder(db: DocBorder): Border {
  return { ...stBorderRule(db.lineType, db.widthEighths, db.colorHex), colorHex: db.colorHex };
}

// The table's own borders → the model's (only the sides that have a line), or
// undefined when it has none.
function toTableBorders(b: DocTableBorders | undefined): CellBorders | undefined {
  if (!b) return undefined;
  const out: { -readonly [K in keyof CellBorders]: Border } = {};
  for (const side of ['top', 'right', 'bottom', 'left', 'insideH', 'insideV'] as const) {
    const line = b[side];
    if (line) out[side] = toBorder(line);
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

// A row whose table borders differ from the table's: Word draws each row by
// its own TAP, so its cells take, on each side they leave unset, what that TAP
// gives their place — the outer side at the table's edge, the inside edge
// within — and none where it gives nothing, which keeps the table's away.
// 53379.doc's ninth table runs six rows of table borders into seven that
// state none and draw lines cell by cell.
function stateRowBorders(row: RawRow, b: DocTableBorders, first: boolean, last: boolean): void {
  const line = (db: DocBorder | undefined): Border => (db ? toBorder(db) : { style: 'none' });
  row.cells.forEach((cell, i) => {
    const own = cell.borders ?? {};
    cell.borders = {
      ...own,
      top: own.top ?? line(first ? b.top : b.insideH),
      bottom: own.bottom ?? line(last ? b.bottom : b.insideH),
      left: own.left ?? line(i === 0 ? b.left : b.insideV),
      right: own.right ?? line(i === row.cells.length - 1 ? b.right : b.insideV),
    };
  });
}

// One TC80's borders → the model's CellBorders: a line, or 'none' for an edge
// the cell takes the table's border away from; an unset edge is left out.
function toCellBorders(b: NonNullable<DocTc['borders']>): CellBorders {
  const edge = (db: DocCellEdge | undefined): Border | undefined =>
    db === undefined ? undefined : db === 'none' ? { style: 'none' } : toBorder(db);
  const top = edge(b.top);
  const left = edge(b.left);
  const bottom = edge(b.bottom);
  const right = edge(b.right);
  return {
    ...(top ? { top } : {}),
    ...(left ? { left } : {}),
    ...(bottom ? { bottom } : {}),
    ...(right ? { right } : {}),
  };
}

function isBlank(p: DocParagraph): boolean {
  return p.runs.every(
    (r) => r.text.length === 0 && r.picture === undefined && r.shape === undefined,
  );
}

// A paragraph → its text paragraph, each inline picture in the line where its
// character stands. As the docx reader gives one, a picture alone in its
// paragraph is a block, and that paragraph: two of them share a line, which
// blocks could not.
function mapParagraph(
  p: DocParagraph,
  resources: ResourceStore,
  markers?: ListMarkers,
): Array<BodyElement> {
  const out: Array<BodyElement> = [];
  const textRuns = p.runs.filter((r) => r.picture === undefined && r.shape === undefined);
  const inline = p.runs.filter((r) => r.picture !== undefined && !r.picture.float);
  const ilvl = p.props.listIlvl ?? 0;
  const isList = (p.props.listIlfo ?? 0) > 0;
  // The paragraph mark's properties, which the paragraph carries as a .docx
  // one carries its `w:pPr/w:rPr`, list or not: the layout sets in them the
  // line a trailing break leaves and what a spacing of more lines adds to a
  // line of nothing but a picture. 53379.doc's marks state Verdana 11 pt bold
  // and 53446.doc's Times New Roman 12 pt, through their styles; dropped,
  // every mark but a list item's came out the cascade root's.
  const mark = p.mark ? toRunProperties(p.mark) : undefined;
  const paraProps = (): ParagraphProperties => ({
    ...toParaProperties(p.props),
    ...(p.istd !== undefined ? { styleId: styleIdOf(p.istd) } : {}),
    ...(mark ? { runProperties: mark } : {}),
  });
  const holds = (r: DocRun): boolean =>
    r.text.length > 0 ||
    r.pageBreak === true ||
    r.field !== undefined ||
    r.footnoteRef !== undefined ||
    r.endnoteRef !== undefined ||
    r.noteNumber === true ||
    r.noteSeparator !== undefined;
  const asLine = textRuns.some(holds) || isList || inline.length > 1;
  if (asLine) {
    const lineRuns = p.runs.filter((r) => textRuns.includes(r) || inline.includes(r));
    const runs: Array<Run> = lineRuns.map((r) => ({
      text: r.text,
      properties: toRunProperties(r.props),
      ...(r.pageBreak ? { pageBreak: true } : {}),
      ...(r.columnBreak ? { columnBreak: true } : {}),
      ...(r.field ? { field: r.field } : {}),
      ...(r.fieldSwitches !== undefined ? { fieldSwitches: r.fieldSwitches } : {}),
      ...(r.footnoteRef !== undefined ? { footnoteRef: r.footnoteRef } : {}),
      ...(r.endnoteRef !== undefined ? { endnoteRef: r.endnoteRef } : {}),
      ...(r.customMark ? { customMark: true } : {}),
      ...(r.noteNumber ? { noteNumber: true } : {}),
      ...(r.noteSeparator ? { noteSeparator: r.noteSeparator } : {}),
      ...(r.symbolsRead && r.text !== '' ? { symbolsRead: true as const } : {}),
      ...(r.writtenAs !== undefined && r.text !== '' ? { writtenAs: r.writtenAs } : {}),
      ...(r.symbolFont !== undefined && r.text !== '' ? { symbolFont: r.symbolFont } : {}),
      ...(r.literalSoftHyphen ? { literalSoftHyphen: true as const } : {}),
      ...(r.picture ? { inlineImage: pictureOf(r.picture, resources) } : {}),
    }));
    // A paragraph that ends in a page or column break has its mark set on a
    // line of its own at the head of the next page or column, in Word's .doc
    // whatever Copts.fSplitPgBreakAndParaMark says: "one", a break, then "two"
    // puts "two" on the second line of page 2, and a last paragraph of nothing
    // but a break makes a page of its own. Word's .docx keeps the mark with the
    // break, which is what the layout does, so the line the mark makes is set
    // here.
    const last = lineRuns[lineRuns.length - 1];
    if (last?.pageBreak || last?.columnBreak) {
      runs.push({ text: ZERO_WIDTH_SPACE, properties: mark ?? {} });
    }
    let properties = paraProps();
    if (isList) {
      // The LST/LVL number format (DOC-10) → a real "1." / "a)" / bullet marker
      // and what follows it, set in the paragraph mark's properties with the
      // level's over them, and the paragraph where its level (or it) indents
      // it. An unresolved list falls back to a generic per-level bullet and a
      // space, a quarter inch further in per level.
      //
      // The marker is a `listMarker` run, as a .docx list's is: the layout
      // gives the tab after it its width before it breaks the first line
      // (counted as nothing, the tab left 53379.doc's note a word it had no
      // room for, past the margin), and the paragraph names its list and
      // level, which a markdown list nests by and the document's `Numbering`
      // (see `toNumbering`) resolves to this marker: the .docx writer writes
      // the reference, and the marker comes back from it. The space a level
      // puts after its number is a run of its own, as the .docx reader gives
      // it (`listMarkerSpace`): Word sets it at a width of its own. The mark's
      // properties, which Word sets a number in under the level's, the .docx
      // writer states on a list item's mark.
      const marker = markers?.marker(p.props.listIlfo!, ilvl, mark?.lang);
      if (marker !== undefined) {
        const markerProps = p.markerProps ?? { ...p.mark, hidden: false, webHidden: false };
        const props = toRunProperties(markerProps);
        runs.unshift(
          {
            text: marker.text + (marker.follow === 'tab' ? '\t' : ''),
            properties: props,
            listMarker: true,
          },
          ...(marker.follow === 'space'
            ? [
                {
                  text: ' ',
                  properties: props,
                  listMarker: true as const,
                  listMarkerSpace: true as const,
                },
              ]
            : []),
        );
        properties = {
          ...properties,
          numbering: { numId: String(p.props.listIlfo), ilvl: marker.ilvl },
        };
      } else {
        runs.unshift({ text: `${LIST_BULLETS[ilvl % LIST_BULLETS.length]} `, properties: {} });
        properties = { ...properties, indentLeft: pt((ilvl + 1) * LIST_INDENT_PT) };
      }
    }
    out.push({
      kind: 'paragraph',
      paragraph: {
        properties,
        runs,
      },
    });
  }
  // A floating picture or shape comes before the paragraph it is anchored in,
  // as the docx reader gives one: it places itself against that paragraph, and
  // the paragraph's lines wrap round it. An inline picture alone in it is that
  // paragraph, in its properties, and an inline shape, which no line can hold
  // here, follows the text in them.
  const floats: Array<BodyElement> = [];
  for (const r of p.runs) {
    const hidden = r.props.hidden ? { hidden: true as const } : {};
    // The run it stands in, which its line is set by where it is alone there.
    const run = asLine ? {} : { runProperties: toRunProperties(r.props) };
    // A hidden one alone in its paragraph leaves that paragraph's line, and
    // beside its text nothing (see `withoutHiddenText`).
    // The paragraph's page break is before its text, and not here once more.
    const own = (): ParagraphProperties => {
      const props = paraProps();
      if (out.length === 0) return props;
      return {
        ...props,
        ...(props.pageBreakBefore === true ? { pageBreakBefore: false } : {}),
        ...(r.props.hidden ? { runProperties: { ...mark, hidden: true } } : {}),
      };
    };
    if (r.picture) {
      if (asLine && !r.picture.float) continue; // …it stands in the line above
      const { image } = imageBlock(r.picture, resources, r.picture.float ? {} : own());
      if (r.picture.float) floats.push({ kind: 'image', image: { ...image, ...hidden } });
      else out.push({ kind: 'image', image: { ...image, ...run, ...hidden } });
    } else if (r.shape) {
      const shape = shapeBlock(r.shape, resources, markers);
      if (r.shape.float) floats.push({ kind: 'shape', shape: { ...shape, ...hidden } });
      else {
        const placed = { ...shape, paragraphProperties: own(), ...run, ...hidden };
        out.push({ kind: 'shape', shape: placed });
      }
    }
  }
  // Preserve the (empty) line: in its paragraph's spacing and indents, and in
  // its mark's size, as Word sets it. Without them a run of empty Normal
  // paragraphs lost the style's space after each. A paragraph that holds
  // nothing but a floating picture's anchor is such a line too.
  if (out.length === 0) out.push(emptyParagraph(paraProps(), p.mark));
  return [...floats, ...out];
}

// A picture's bytes and the size it is drawn at.
function pictureOf(pic: DocPicture, resources: ResourceStore): InlineImage {
  return {
    resource: resources.put(pic.bytes),
    width: twipsToPt(pic.widthTwips),
    height: twipsToPt(pic.heightTwips),
    ...pic.tints,
    ...(pic.crop ? { crop: pic.crop } : {}),
    ...(turn60k(pic) !== 0 ? { rotation60k: turn60k(pic) } : {}),
    ...(pic.flipH ? { flipH: true } : {}),
    ...(pic.flipV ? { flipV: true } : {}),
  };
}

/** §20.1.7.6 — a drawing's turn as DrawingML states one: clockwise, from 0 up to a full turn. */
function turn60k(s: DocSpin): number {
  const rot = Math.round((s.rotationDeg ?? 0) * 60000) % 21600000;
  return rot < 0 ? rot + 21600000 : rot;
}

function imageBlock(
  pic: DocPicture,
  resources: ResourceStore,
  paragraphProperties: ParagraphProperties,
): Extract<BodyElement, { kind: 'image' }> {
  const image: ImageBlock = {
    ...pictureOf(pic, resources),
    paragraphProperties,
    ...(pic.float ? { float: toFloatAnchor(pic.float) } : {}),
  };
  return { kind: 'image', image };
}

// [MS-ODRAW] — a drawn shape as the document model draws it: its preset (or a
// freeform's own path), its fill and outline, turned and flipped as it says;
// a text box's story as the text inside it, set in by its insets; a group as a
// box its members stand in, each at its offset.
function shapeBlock(s: DocShape, resources: ResourceStore, markers?: ListMarkers): ShapeBlock {
  const rotation60k = turn60k(s);
  const transform =
    rotation60k !== 0 || s.flipH || s.flipV
      ? {
          ...(rotation60k !== 0 ? { rotation60k } : {}),
          ...(s.flipH ? { flipH: true } : {}),
          ...(s.flipV ? { flipV: true } : {}),
        }
      : undefined;
  const area = !isLineShapeType(s.shapeType);
  const { crop, part } = cropInFrame(s.crop);
  const fill: ShapeFill =
    s.picture && area
      ? {
          kind: 'picture',
          imageResource: resources.put(s.picture),
          ...(s.tiled ? { tiled: true } : {}),
          ...(crop ? { imageCrop: crop } : {}),
          ...(part ? { imageFillRect: part } : {}),
          ...s.tints,
        }
      : area
        ? shapeFillOf(s)
        : { kind: 'none' };
  const width = twipsToPt(s.widthTwips);
  const height = twipsToPt(s.heightTwips);
  const letters = s.textPath
    ? textPathBody(s.textPath, textPathPaint(fill, s.line && shapeLineOf(s.line)), width, height)
    : undefined;
  if (letters) {
    return {
      ...(s.float ? { float: toFloatAnchor(s.float) } : {}),
      width,
      height,
      geometry: { kind: 'preset', preset: 'rect', adjust: new Map() },
      fill: { kind: 'none' },
      ...(transform ? { transform } : {}),
      text: letters,
      vml: true,
      paragraphProperties: {},
    };
  }
  const text = s.text;
  const body: ShapeTextBody | undefined = text
    ? {
        content: groupTables(
          text.paragraphs,
          resources,
          markers?.boxes() ?? createListMarkers(undefined),
          [],
        ),
        insetLeft: pt(text.insetsEmu.left / EMU_PER_PT),
        insetTop: pt(text.insetsEmu.top / EMU_PER_PT),
        insetRight: pt(text.insetsEmu.right / EMU_PER_PT),
        insetBottom: pt(text.insetsEmu.bottom / EMU_PER_PT),
        anchor: textAnchorOf(text.anchor),
        ...(text.flow === 2
          ? { vertical: 'vert270' as const }
          : text.flow === 1 || text.flow === 3 || text.flow === 5
            ? { vertical: 'vert' as const }
            : {}),
        // [MS-ODRAW] msotxflTtoBA — the letters of an `@` face, upright in lines that run down.
        ...(text.flow === 1 ? { uprightEastAsian: true as const } : {}),
        ...(text.noWrap ? { noWrap: true } : {}),
        frame: s.shapeType === TEXT_BOX ? 'box' : 'none',
        ...(text.chain
          ? {
              chain: {
                id: `doc-txbx-${text.chain.header ? 'h' : 'm'}${text.chain.story}`,
                seq: text.chain.seq,
              },
            }
          : {}),
      }
    : undefined;
  return {
    ...(s.float ? { float: toFloatAnchor(s.float) } : {}),
    width,
    height,
    ...(s.children
      ? {
          children: s.children.map((c) => ({
            shape: shapeBlock(c.shape, resources, markers),
            xPt: twipsToPt(c.xTwips),
            yPt: twipsToPt(c.yTwips),
          })),
        }
      : {}),
    geometry: s.path
      ? customGeometryOf(s.path)
      : (legacyGeometry(s.shapeType, width, height, s.adjust, 'word') ?? {
          kind: 'preset',
          preset: 'rect',
          adjust: new Map(),
        }),
    fill,
    ...(s.line && !s.children ? { line: shapeLineOf(s.line) } : {}),
    ...(transform ? { transform } : {}),
    ...(body ? { text: body } : {}),
    paragraphProperties: {},
  };
}

const TEXT_BOX = 202; // msosptTextBox

// FSPA wr → how text runs past the picture: 0 is "like 2", the square wrap.
const WRAP_OF_WR: ReadonlyArray<FloatAnchor['wrap']> = [
  'square',
  'topAndBottom',
  'square',
  'none',
  'tight',
  'through',
];
// FSPA wrk → the sides text may stand on.
const WRAP_SIDE_OF_WRK: ReadonlyArray<NonNullable<FloatAnchor['wrapSide']>> = [
  'bothSides',
  'left',
  'right',
  'largest',
];
type RelH = NonNullable<FloatAnchor['posH']>['relativeFrom'];
type RelV = NonNullable<FloatAnchor['posV']>['relativeFrom'];
// FSPA bx / by — what the offsets count from, unless the shape's posrelh /
// posrelv ([MS-ODRAW]) says otherwise. Those count from 0 as well, as Word
// reads them: it puts a shape whose posrelh and posrelv are 1 against the page.
const REL_H_OF_BX: ReadonlyArray<RelH> = ['margin', 'page', 'column'];
const REL_V_OF_BY: ReadonlyArray<RelV> = ['margin', 'page', 'paragraph'];
const REL_H_OF_POSRELH: ReadonlyArray<RelH> = ['margin', 'page', 'column', 'character'];
const REL_V_OF_POSRELV: ReadonlyArray<RelV> = ['margin', 'page', 'paragraph', 'line'];
// The shape's posh / posv ([MS-ODRAW]): an alignment in place of the
// offset; 0 is the offset itself.
const ALIGN_OF_POSH: ReadonlyArray<NonNullable<FloatAnchor['posH']>['align'] | undefined> = [
  undefined,
  'left',
  'center',
  'right',
  'inside',
  'outside',
];
const ALIGN_OF_POSV: ReadonlyArray<NonNullable<FloatAnchor['posV']>['align'] | undefined> = [
  undefined,
  'top',
  'center',
  'bottom',
  'inside',
  'outside',
];
const EMU_PER_PT = 12700;

// A floating picture's FSPA and shape → the anchor the docx reader reads from
// `wp:anchor`. F10's JPEG: wr 2 (square, both sides), bx 2 and by 2 (column and
// paragraph), posh 3 — it stands at the right of the column, whatever its
// offset says.
function toFloatAnchor(f: DocFloat): FloatAnchor {
  const wrap = WRAP_OF_WR[f.wr] ?? 'square';
  const alignH = f.posh !== undefined ? ALIGN_OF_POSH[f.posh] : undefined;
  const alignV = f.posv !== undefined ? ALIGN_OF_POSV[f.posv] : undefined;
  const relH =
    (f.posrelh !== undefined ? REL_H_OF_POSRELH[f.posrelh] : undefined) ??
    REL_H_OF_BX[f.bx] ??
    'column';
  const relV =
    (f.posrelv !== undefined ? REL_V_OF_POSRELV[f.posrelv] : undefined) ??
    REL_V_OF_BY[f.by] ??
    'paragraph';
  const d = f.wrapDistEmu;
  const sideways = wrap === 'square' || wrap === 'tight' || wrap === 'through';
  return {
    wrap,
    ...(sideways ? { wrapSide: WRAP_SIDE_OF_WRK[f.wrk] ?? 'bothSides' } : {}),
    ...(f.wrapPolygon && sideways && wrap !== 'square' ? { wrapPolygon: f.wrapPolygon } : {}),
    ...(wrap === 'none' && f.belowText ? { behind: true } : {}),
    ...(f.noOverlap ? { noOverlap: true } : {}),
    zOrder: f.order,
    // It states no reach, and its box lies on its side with it (our probes
    // rwf15d and rwi15d, 23.12).
    ...(f.turned ? { effectExtent: 'turned' as const, boxTurns: true as const } : {}),
    posH: {
      relativeFrom: relH,
      ...(alignH ? { align: alignH } : { offsetPt: twipsToPt(f.xTwips) }),
    },
    posV: {
      relativeFrom: relV,
      ...(alignV ? { align: alignV } : { offsetPt: twipsToPt(f.yTwips) }),
    },
    ...(d.left + d.top + d.right + d.bottom > 0
      ? {
          wrapDist: {
            topPt: pt(d.top / EMU_PER_PT),
            bottomPt: pt(d.bottom / EMU_PER_PT),
            leftPt: pt(d.left / EMU_PER_PT),
            rightPt: pt(d.right / EMU_PER_PT),
          },
        }
      : {}),
  };
}

// A paragraph of nothing but its mark, as the docx reader gives one: no runs,
// the mark's properties on the paragraph, which the layout stands its one line
// in. A zero-width space set in the mark's properties stood the same line, but
// it is a character: written to a .docx, Word found one in every empty
// paragraph and section-break paragraph of the document.
function emptyParagraph(
  properties: ParagraphProperties = {},
  mark: DocCharProps | undefined = undefined,
): BodyElement {
  return {
    kind: 'paragraph',
    paragraph: {
      properties: mark ? { ...properties, runProperties: toRunProperties(mark) } : properties,
      runs: [],
    },
  };
}

function isEmptyParagraph(el: BodyElement): boolean {
  return el.kind === 'paragraph' && el.paragraph.runs.length === 0;
}

function toRunProperties(p: DocCharProps): RunProperties {
  const underline = p.underlineKul ? underlineStyle(p.underlineKul) : undefined;
  const size = p.sizeHalfPts && p.sizeHalfPts > 0 ? pt(p.sizeHalfPts / 2) : undefined;
  const sizeCs = p.sizeBiHalfPts && p.sizeBiHalfPts > 0 ? pt(p.sizeBiHalfPts / 2) : undefined;
  const fontFamily = toFontFamily(p);
  // The automatic colour is the docx reader's `w:color w:val="auto"`: black,
  // unless the layout turns it white over a dark background.
  const color =
    p.color === 'auto'
      ? { colorHex: '000000', colorAuto: true }
      : p.color
        ? { colorHex: p.color }
        : {};
  // The languages, as a .docx's w:lang names them: the run's own is the one
  // Word spells its mark's list number in.
  const lang = lcidTag(p.lid);
  const eastAsianLang = lcidTag(p.lidEastAsia);
  const bidiLang = lcidTag(p.lidBi);
  return {
    ...(p.bold ? { bold: true } : {}),
    ...(p.italic ? { italic: true } : {}),
    ...(underline ? { underline } : {}),
    ...(size ? { fontSizePt: size } : {}),
    ...(fontFamily ? { fontFamily } : {}),
    ...(p.rtl ? { rtl: true } : {}),
    ...(p.complexScript ? { complexScript: true } : {}),
    // What such a run is set in (see `withComplexScriptForm`).
    ...(p.boldBi ? { boldCs: true } : {}),
    ...(p.italicBi ? { italicCs: true } : {}),
    ...(sizeCs ? { fontSizeCsPt: sizeCs } : {}),
    ...(lang ? { lang } : {}),
    ...(eastAsianLang ? { eastAsianLang } : {}),
    ...(bidiLang ? { bidiLang } : {}),
    ...color,
    ...(p.highlight && p.highlight !== 'none' ? { highlightColorHex: p.highlight } : {}),
    ...(p.shading && p.shading !== 'none' ? { shadingColorHex: p.shading } : {}),
    ...(p.strike ? { strike: true } : {}),
    ...(p.caps ? { caps: true } : {}),
    ...(p.smallCaps ? { smallCaps: true } : {}),
    ...(p.hidden ? { hidden: true } : {}),
    ...(p.webHidden ? { webHidden: true } : {}),
    ...(p.specVanish ? { specVanish: true } : {}),
    ...(p.vertAlign && p.vertAlign !== 'baseline' ? { verticalAlign: p.vertAlign } : {}),
    ...(p.raiseHalfPts ? { raisePt: pt(p.raiseHalfPts / 2) } : {}),
    ...(p.spacingTwips ? { letterSpacingPt: pt(p.spacingTwips / 20) } : {}),
    ...(p.charScale !== undefined && p.charScale !== 100 ? { widthScale: p.charScale / 100 } : {}),
    ...(p.kernHalfPts !== undefined ? { kerningMinPt: pt(p.kernHalfPts / 2) } : {}),
  };
}

// A run's fonts in the slots of w:rFonts: the font of the characters neither
// ASCII nor East Asian (sprmCRgFtc2) is the high-ANSI one, the one Word sets
// Cyrillic in.
function toFontFamily(p: DocCharProps): FontFamilyMap | undefined {
  const fonts: FontFamilyMap = {
    ...(p.fontAscii ? { ascii: p.fontAscii } : {}),
    ...(p.fontOther ? { hAnsi: p.fontOther } : {}),
    ...(p.fontEastAsia ? { eastAsia: p.fontEastAsia } : {}),
    ...(p.fontBi ? { cs: p.fontBi } : {}),
  };
  return Object.keys(fonts).length > 0 ? fonts : undefined;
}

// [MS-DOC] LSPD → the docx `w:spacing` line it stands for: 240ths of a line
// are what `w:line` holds under `lineRule="auto"`, and a length is twips under
// `exact` or `atLeast`.
function lineSpacingOf(
  lspd: NonNullable<DocParaProps['lineSpacing']>,
): Pick<ParagraphProperties, 'spacingLine' | 'spacingLineRule'> {
  if (lspd.multiple) return { spacingLine: pt(lspd.dyaLine / 20), spacingLineRule: 'auto' };
  if (lspd.dyaLine < 0) return { spacingLine: pt(-lspd.dyaLine / 20), spacingLineRule: 'exact' };
  return { spacingLine: pt(lspd.dyaLine / 20), spacingLineRule: 'atLeast' };
}

// §17.3.1.1/§17.3.1.3, as `sprmPFDyaBeforeAuto` and `sprmPFDyaAfterAuto` say
// it: HTML's space, or 0, the length stated after all.
const autoSpace = (on: boolean): Pt | false => on && pt(HTML_AUTO_SPACING_PT);

/** The id a .doc's paragraph style goes by, which the file does not give it. */
const styleIdOf = (istd: number): string => `s${istd}`;

/**
 * A .doc's paragraph styles by name alone: what each gives its paragraphs is
 * read into them (see doc-text), and that two are of one style is what
 * `w:contextualSpacing` goes by.
 *
 * @param names The names, by istd; 0 is Normal, the default.
 */
function namedStyles(
  names: ReadonlyMap<number, string> | undefined,
  normal: DocCharProps | undefined,
): StyleSheet {
  if (!names) return EMPTY_STYLE_SHEET;
  const styles = new Map(
    [...names].map(([istd, name]): [string, Style] => [
      styleIdOf(istd),
      {
        id: styleIdOf(istd),
        type: 'paragraph',
        isDefault: istd === 0,
        name,
        runProperties: istd === 0 && normal ? toRunProperties(normal) : {},
        paragraphProperties: {},
      },
    ]),
  );
  return { ...EMPTY_STYLE_SHEET, styles };
}

function toParaProperties(p: DocParaProps): ParagraphProperties {
  const alignment = p.jc !== undefined ? alignmentFromJc(p.jc) : undefined;
  const borders = toParaBorders(p);
  // Twips → points (20 twips per point); indents may be negative (hanging).
  return {
    ...(alignment ? { alignment } : {}),
    ...(p.bidi !== undefined ? { bidi: p.bidi } : {}),
    ...(p.indentLeftTwips !== undefined ? { indentLeft: pt(p.indentLeftTwips / 20) } : {}),
    ...(p.indentRightTwips !== undefined ? { indentRight: pt(p.indentRightTwips / 20) } : {}),
    ...(p.indentFirstTwips !== undefined ? { indentFirstLine: pt(p.indentFirstTwips / 20) } : {}),
    ...(p.spaceBeforeTwips !== undefined ? { spacingBefore: pt(p.spaceBeforeTwips / 20) } : {}),
    ...(p.spaceAfterTwips !== undefined ? { spacingAfter: pt(p.spaceAfterTwips / 20) } : {}),
    ...(p.spaceBeforeAuto !== undefined ? { spacingBeforeAuto: autoSpace(p.spaceBeforeAuto) } : {}),
    ...(p.spaceAfterAuto !== undefined ? { spacingAfterAuto: autoSpace(p.spaceAfterAuto) } : {}),
    ...(p.contextualSpacing !== undefined ? { contextualSpacing: p.contextualSpacing } : {}),
    ...(p.spaceBesideLatin !== undefined ? { spaceBesideLatin: p.spaceBesideLatin } : {}),
    ...(p.spaceBesideDigits !== undefined ? { spaceBesideDigits: p.spaceBesideDigits } : {}),
    ...(p.noLineNumbers !== undefined ? { suppressLineNumbers: p.noLineNumbers } : {}),
    ...(p.lineSpacing ? lineSpacingOf(p.lineSpacing) : {}),
    ...(p.widowControl !== undefined ? { widowControl: p.widowControl } : {}),
    ...(p.keepNext !== undefined ? { keepNext: p.keepNext } : {}),
    ...(p.keepLines !== undefined ? { keepLines: p.keepLines } : {}),
    ...(p.pageBreakBefore !== undefined ? { pageBreakBefore: p.pageBreakBefore } : {}),
    ...(p.tabs ? { tabs: toTabStops(p.tabs) } : {}),
    ...(p.outlineLevel !== undefined ? { outlineLevel: p.outlineLevel } : {}),
    // §17.3.1.31 — 'none' takes away what the style paints (see ParagraphProperties.shading).
    ...(p.shading !== undefined
      ? { shading: { colorHex: p.shading === 'none' ? 'auto' : p.shading } }
      : {}),
    ...(borders ? { borders } : {}),
    ...withFrame(p),
  };
}

// [MS-DOC] PositionCodeOperand's pcHorz and pcVert → the anchors of the docx
// `w:framePr` (§17.3.1.11); 3 is "no change", left to the default.
const PC_HORZ: ReadonlyArray<FrameProperties['hAnchor']> = ['text', 'margin', 'page'];
const PC_VERT: ReadonlyArray<FrameProperties['vAnchor']> = ['margin', 'page', 'text'];
// XAS/YAS: the negative codes that name an alignment, not a place.
const XAS_ALIGN = new Map<number, NonNullable<FrameProperties['xAlign']>>([
  [-4, 'center'],
  [-8, 'right'],
  [-12, 'inside'],
  [-16, 'outside'],
]);
const YAS_ALIGN = new Map<number, NonNullable<FrameProperties['yAlign']>>([
  [-4, 'top'],
  [-8, 'center'],
  [-12, 'bottom'],
  [-16, 'inside'],
  [-20, 'outside'],
]);
// sprmPWr → §17.18.104 ST_Wrap.
const WR: ReadonlyArray<FrameProperties['wrap']> = [
  'auto',
  'notBeside',
  'around',
  'none',
  'tight',
  'through',
];

/**
 * The text frame a .doc paragraph stands in, as the docx `w:framePr` Word
 * saves for it: Word 16 for Mac saving its own frames and drop caps as Word
 * 97 (2026-12-16) writes `sprmPPc` with the anchors, `sprmPDxaAbs`/
 * `sprmPDyaAbs` for a place other than 0 (an alignment as a negative code),
 * `sprmPDxaWidth`, `sprmPWHeightAbs` (bit 15: at least), `sprmPWr`,
 * `sprmPDxaFromText`/`sprmPDyaFromText`, `sprmPFrameTextFlow` and, for a drop cap, `sprmPDcs`
 * (fdct 1 drop, 2 margin; then the lines) — and reads it back as the same
 * frame. Those of a table's paragraphs are the table's: Word 97 floated one so
 * (see `withFramedTables`).
 */
function withFrame(p: DocParaProps): Pick<ParagraphProperties, 'frame' | 'textDirection'> {
  const dcs = p.frameDcs ?? 0;
  const dropCap = (dcs & 7) === 1 ? 'drop' : (dcs & 7) === 2 ? 'margin' : undefined;
  const pc = p.framePc;
  const h = p.frameHeightAbs ?? 0;
  const heightTwips = h & 0x7fff;
  const xas = p.frameXas ?? 0;
  const yas = p.frameYas ?? 0;
  const xAlign = XAS_ALIGN.get(xas);
  const yAlign = YAS_ALIGN.get(yas);
  const frame: FrameProperties = {
    ...(p.frameWidthTwips ? { widthPt: pt(p.frameWidthTwips / 20) } : {}),
    ...(heightTwips > 0
      ? { heightPt: pt(heightTwips / 20), heightRule: h & 0x8000 ? 'atLeast' : 'exact' }
      : {}),
    ...(xAlign ? { xAlign } : xas !== 0 ? { xPt: pt(xas / 20) } : {}),
    ...(yAlign ? { yAlign } : yas !== 0 ? { yPt: pt(yas / 20) } : {}),
    ...(pc !== undefined && PC_HORZ[(pc >> 6) & 3] ? { hAnchor: PC_HORZ[(pc >> 6) & 3]! } : {}),
    ...(pc !== undefined && PC_VERT[(pc >> 4) & 3] ? { vAnchor: PC_VERT[(pc >> 4) & 3]! } : {}),
    ...(p.frameWr !== undefined && WR[p.frameWr] ? { wrap: WR[p.frameWr]! } : {}),
    ...(p.frameHSpaceTwips ? { hSpacePt: pt(p.frameHSpaceTwips / 20) } : {}),
    ...(p.frameVSpaceTwips ? { vSpacePt: pt(p.frameVSpaceTwips / 20) } : {}),
    ...(dropCap ? { dropCap } : {}),
    ...(dropCap && dcs >> 3 > 0 ? { lines: dcs >> 3 } : {}),
  };
  // Each paragraph of a frame says all of it, so one that makes none is none.
  if (!isTextFrame(frame)) return {};
  return { frame, ...(p.frameTextFlow ? { textDirection: p.frameTextFlow } : {}) };
}

// [MS-DOC] TabJC → the stop's alignment. A bar tab (4) draws a rule and places
// no text, so it is no stop. A list tab (6) is the docx `num` stop, and Word
// sets text at it as at a left one: on a Courier probe, "ab", a tab and "N"
// with a `num` stop at 72pt put the N at 72.0, where the 36pt grid would have
// put it at 36. LibreOffice reads it as a left stop too.
const TAB_JC: ReadonlyArray<TabStop['alignment'] | undefined> = [
  'left',
  'center',
  'right',
  'decimal',
  undefined,
  undefined,
  'left',
];

// [MS-DOC] TabLC → the leader; tlcHeavy is, by the spec, the underscore.
const TAB_TLC: ReadonlyArray<TabStop['leader'] | undefined> = [
  undefined,
  'dot',
  'hyphen',
  'underscore',
  'underscore',
  'middleDot',
];

// The paragraph's custom tab stops as the docx reader gives them. Every one is
// stated, the style's included, so an empty list still says "none": the
// paragraph's style sheet holds nothing to fall back on.
function toTabStops(tabs: ReadonlyArray<DocTab>): Array<TabStop> {
  const out: Array<TabStop> = [];
  for (const t of tabs) {
    const alignment = TAB_JC[t.jc];
    if (!alignment) continue;
    const leader = TAB_TLC[t.tlc];
    out.push({ positionPt: twipsToPt(t.posTwips), alignment, ...(leader ? { leader } : {}) });
  }
  return out;
}

/**
 * [MS-DOC] sprmCKul — Word's `kul` underline code → the document-model style.
 * Read from the .doc Word for Mac saves of our probe u1, one run in each
 * §17.18.99 kind: 1 single, 2 words, 3 double, 4 dotted, 6 thick, 7 dash,
 * 9 dotDash, 10 dotDotDash, 11 wave, 20 dottedHeavy, 23 dashedHeavy,
 * 25 dashDotHeavy, 26 dashDotDotHeavy, 27 wavyHeavy, 39 dashLong,
 * 43 wavyDouble, 55 dashLongHeavy. We read three and drew the rest single.
 * A code past these is a single rule.
 */
const KUL_STYLES: ReadonlyMap<number, UnderlineStyle> = new Map<number, UnderlineStyle>([
  [1, 'single'],
  [2, 'words'],
  [3, 'double'],
  [4, 'dotted'],
  [6, 'thick'],
  [7, 'dash'],
  [9, 'dotDash'],
  [10, 'dotDotDash'],
  [11, 'wave'],
  [20, 'dottedHeavy'],
  [23, 'dashHeavy'],
  [25, 'dashDotHeavy'],
  [26, 'dashDotDotHeavy'],
  [27, 'wavyHeavy'],
  [39, 'dashLong'],
  [43, 'wavyDouble'],
  [55, 'dashLongHeavy'],
]);

function underlineStyle(kul: number): UnderlineStyle | undefined {
  if (kul === 0) return undefined;
  return KUL_STYLES.get(kul) ?? 'single';
}

// A section's margins (twips) → the model's. Where the SEP says nothing, Word
// sets an inch on every side and the header and footer half an inch off the
// edge (measured: a .doc whose SEP states no margin opens with exactly these).
function toMargins(m: DocMargins | undefined): PageMargins {
  const side = (twips: number | undefined): Pt => twipsToPt(twips ?? 1440);
  return {
    top: side(m?.topTwips),
    right: side(m?.rightTwips),
    bottom: side(m?.bottomTwips),
    left: side(m?.leftTwips),
    ...(m?.headerTwips !== undefined ? { header: twipsToPt(m.headerTwips) } : {}),
    ...(m?.footerTwips !== undefined ? { footer: twipsToPt(m.footerTwips) } : {}),
    ...(m?.gutterTwips ? { gutter: twipsToPt(m.gutterTwips) } : {}),
  };
}

// A section's columns → the model's, as a .docx's `w:cols`: half an inch apart
// where the section does not say.
function toColumns(c: DocColumns): SectionColumns {
  return {
    count: c.count,
    spacePt: twipsToPt(c.spaceTwips ?? DEFAULT_COLUMN_SPACE_TWIPS),
    ...(c.uneven
      ? {
          explicit: c.uneven.map((col) => ({
            widthPt: twipsToPt(col.widthTwips),
            spacePt: twipsToPt(col.spaceTwips),
          })),
        }
      : {}),
    ...(c.ruled ? { separator: true } : {}),
  };
}

// A section's `bkc` → where the model's section starts. A new column is a new
// page, as for a section of one column; so is any code past the spec's.
function sectionStartOf(bkc: number): SectionProperties['sectionStart'] {
  switch (bkc) {
    case 0:
      return 'continuous';
    case 1:
      return 'nextColumn';
    case 3:
      return 'evenPage';
    case 4:
      return 'oddPage';
    default:
      return 'nextPage';
  }
}

// The numerals a section's page numbers print in (sprmSNfcPgn): an MSONFC code
// like a list level's — Word writes a .docx section's pgNumType numberInDash
// as 57, hebrew1 as 45, ideographTraditional as 30 — and arabic (0), a code
// with no format or the none no page number takes left to print arabic.
// The numerals a section's notes print in (sprmSNfcFtnRef / sprmSNfcEdnRef):
// any MSONFC that prints a number, decimal included, which is no endnote's
// default.
function noteFormatOf(nfc: number): NumberingFormat | undefined {
  const format = NFC_FORMATS[nfc];
  return format === 'bullet' || format === 'none' ? undefined : format;
}

// The numbers beside a section's lines, printed in the run given.
function toLineNumbering(
  lines: NonNullable<DocSection['lineNumbers']>,
  chars: DocCharProps | undefined,
): NonNullable<SectionProperties['lineNumbering']> {
  const { countBy, passedOver, distanceTwips, lnc } = lines;
  return {
    countBy,
    start: passedOver + 1,
    ...(distanceTwips !== undefined ? { distancePt: pt(distanceTwips / 20) } : {}),
    restart: lnc === 1 ? 'newSection' : lnc === 2 ? 'continuous' : 'newPage',
    ...(chars ? { runProperties: toRunProperties(chars) } : {}),
  };
}

// Where a section's notes start their count again (sprmSRncFtn /
// sprmSRncEdn, an Rnc): 0 never, 1 at the section, 2 on each page; any other
// value states nothing.
function noteRestartOf(rnc: number | undefined): NoteNumberRestart | undefined {
  return rnc === 0 ? 'continuous' : rnc === 1 ? 'eachSect' : rnc === 2 ? 'eachPage' : undefined;
}

function pageNumberFormatOf(nfc: number): NumberingFormat | undefined {
  const format = nfc === 0 ? undefined : NFC_FORMATS[nfc];
  return format === 'bullet' || format === 'none' ? undefined : format;
}

// Word's `jc` justification code → the document-model alignment (0 = left default).
function alignmentFromJc(jc: number): Alignment | undefined {
  switch (jc) {
    case 1:
      return 'center';
    case 2:
      return 'right';
    case 3:
      return 'both';
    case 4:
      return 'distribute';
    default:
      return undefined;
  }
}

/**
 * The {@link DocumentReader} for legacy `.doc`: sniffs a Word 97–2003 binary (a
 * CFB with a `WordDocument` stream) and reads it via {@link readDoc} into a
 * {@link FlowDoc}.
 */
export const docReader: DocumentReader<FlowDoc> = {
  id: 'doc',
  produces: 'flow',
  supports: new Set([FEATURES.text]),
  sniff: looksLikeDoc,
  read: (bytes) => readDoc(bytes),
};
