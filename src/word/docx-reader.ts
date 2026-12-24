// DOCX reader (ir-design §7): bytes → FlowDoc. The document-derived half of
// what convertDocxToPdfSync used to do inline — everything here comes from the
// .docx itself; caller-supplied conversion options (fonts, PDF/A, signature)
// stay with the converter/facade.

import type { ColorResolver } from '@/core/drawingml/colors';
import type { BulletPictures } from '@/core/drawingml/picture-bullet';
import type {
  BodyElement,
  Chart,
  Comment,
  DocumentInfo,
  HeaderFooterReference,
  NoteSeparatorKind,
  Numbering,
  Section,
  SectionProperties,
  StyleSheet,
} from '@/core/document-model';
import type { DocumentReader, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { Loss, ResourceId } from '@/core/ir';
import type { CoreProperties } from '@/core/opc';
import type { HyperlinkResolver, ImageResolver, ParseContext, ResolvedDiagram } from '@/word';
import type { ChartSurroundings } from '@/core/drawingml/chart-part';
import type { ChartTextDefaults } from '@/core/drawingml/chart-text';
import { cachedDiagramTree, laidOutDiagramTree } from '@/core/drawingml/diagram/run';
import { parseXml } from '@/core/opc/part-xml';
import { packageHasPart } from '@/core/bytes';
import {
  applyNumbering,
  applyNumberingToHeadersFooters,
  applyNumberingToNotes,
  noteReferenceOrder,
  wordBandOrder,
} from '@/core/numbering';
import {
  resolveBodyStyles,
  resolveHeadersFootersStyles,
  resolveLineNumberRun,
  resolveParagraphProperties,
  resolveRunProperties,
  resolveTableStyles,
} from '@/core/style-cascade';

import { FEATURES, ResourceStore } from '@/core/ir';
import { chartHostOf } from '@/core/drawingml/chart-parser';
import { chartLosses, unreadChartLoss } from '@/core/drawingml/chart-losses';
import { shapeLosses, tellOnce } from '@/core/drawingml/shape-losses';
import { tellOfLetterForms } from '@/word/letter-forms';
import { tellOfVerticalWords } from '@/word/vertical-words';
import { parseChartPart } from '@/core/drawingml/chart-part';
import { parseChartShapes } from '@/excel/chart-shape-parser';
import { bulletPictures } from '@/core/drawingml/picture-bullet';
import { DEFAULT_THEME_PALETTE, makeColorResolver } from '@/core/drawingml/colors';
import {
  parseTheme,
  parseThemeBgFillStyles,
  parseThemeEffectStyles,
  parseThemeFillStyles,
  parseThemeFonts,
  parseThemeLines,
} from '@/core/drawingml/theme-parser';
import { OpcPackage, isOoxmlRel, parseCoreProperties } from '@/core/opc';
import { firstTagMatch } from '@/core/opc/tag-scan';
import {
  EMPTY_NUMBERING,
  EMPTY_SECTION,
  EMPTY_SETTINGS,
  applyAuthorIds,
  bodyIndexForBlock,
  loadEmbeddedFonts,
  newBlockCounter,
  parseBackgroundColor,
  parseBackgroundFill,
  parseCommentThreads,
  parseDocument,
  parseHeaderFooter,
  parseNoteSeparators,
  parseNotes,
  parseNumbering,
  parsePeople,
  parseSections,
  parseSettings,
  parseStyles,
  stylesWithoutPart,
} from '@/word';
import { themeFontsForLanguages } from '@/word/theme-fonts';
import { readFontTableEntries, wordTokenFaces } from '@/word/font-table';

const STYLES_PART = 'word/styles.xml';
const FOOTNOTES_PART = 'word/footnotes.xml';
const ENDNOTES_PART = 'word/endnotes.xml';
const COMMENTS_PART = 'word/comments.xml';
const COMMENTS_EXTENDED_PART = 'word/commentsExtended.xml';
const PEOPLE_PART = 'word/people.xml';
const NUMBERING_PART = 'word/numbering.xml';
const SETTINGS_PART = 'word/settings.xml';
const CORE_PROPS_PART = 'docProps/core.xml';
// OPC §11.1 names the main document part through the package's `officeDocument`
// relationship, not by a fixed path — `word/document.xml` is only what every
// producer happens to choose. tdf104713_undefinedStyles.docx calls its
// `word/trial.xml` and hangs its footer off that part's own .rels, so every
// lookup keyed on the conventional name came back empty.
const MAIN_DOCUMENT_PART = 'word/document.xml';

const REL_HYPERLINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const THEME_PART = 'word/theme/theme1.xml';

/**
 * Read a `.docx` package into the {@link FlowDoc} interlayer (ir-design §7): the
 * document-derived half of what the converter used to do inline. Parses the main
 * document, styles, numbering, notes, comments, headers/footers, charts, embedded
 * fonts and core properties, runs the body through the stage-6 FlowDoc transforms
 * (list markers then the style cascade), and returns the tree plus any
 * graceful-degradation losses. Caller-supplied conversion options (fonts, PDF/A,
 * signature) stay with the converter/facade.
 *
 * @param docx The raw `.docx` (OPC ZIP) bytes.
 * @returns The parsed {@link FlowDoc} and the losses recorded while reading.
 */
export function readDocx(docx: Uint8Array): ReadResult<FlowDoc> {
  const pkg = OpcPackage.open(docx);
  const main = pkg.getMainDocument();
  // Theme-backed colour resolver (schemeClr → hex); falls back to the built-in
  // Office palette when there is no theme part.
  const resolveColor = buildColorResolver(pkg, main.path);
  // §20.1.4.2.19 — the theme's own lines, which a gallery-styled shape
  // indexes by `a:lnRef idx` for its outline.
  const themeData = loadTheme(pkg, main.path);
  const themeLines = themeData ? parseThemeLines(themeData) : undefined;
  const settingsData = pkg.getPart(SETTINGS_PART);
  const settings = settingsData ? parseSettings(settingsData) : EMPTY_SETTINGS;
  // §20.1.4.1.16 — the two typefaces the theme names. A document points at them
  // by slot (`w:asciiTheme="minorHAnsi"`) far more often than it spells a font
  // out: 828 of the corpus's docx do, and 414 name a font no other way. Which of
  // a font's per-script faces it means is up to its languages (§17.15.1.88).
  // The DrawingML tokens it writes into `w:rFonts` are font names to Word, set
  // in what its font table substitutes for them (see `rFontsSlotFont`).
  // §17.8.3 — what the font table says of a font Word lacks decides the face
  // it sets it in: the reader reads it for those tokens, the layout under
  // 'word' for every name no face is had for (see `wordSubstituteFont`).
  const fontTable = readFontTableEntries(pkg);
  const themeFonts = themeData
    ? {
        ...themeFontsForLanguages(parseThemeFonts(themeData), settings.themeFontLang),
        tokenFaces: wordTokenFaces(pkg, fontTable),
        resolveColor,
      }
    : undefined;
  const themeStyles = themeData
    ? {
        fills: parseThemeFillStyles(themeData),
        bgFills: parseThemeBgFillStyles(themeData),
        effects: parseThemeEffectStyles(themeData),
      }
    : undefined;
  // Content-addressed store for binary resources; the image resolver fills it
  // lazily as the parsers meet drawing relationships (identical bytes dedupe).
  const resources = new ResourceStore();
  const resolveHyperlink = makeHyperlinkResolver(pkg, main.path);
  // Graceful-degradation notices recorded while parsing the body (E-SMARTART
  // SA3: a SmartArt with no drawing override). Headers/footers and notes don't
  // resolve diagrams, so the sink rides only on the main-body context.
  const losses: Array<Loss> = [];
  const onLoss = (loss: Loss): void => void losses.push(loss);
  const stylesData = pkg.getPart(STYLES_PART);
  const sheet = stylesData ? parseStyles(stylesData, themeFonts) : stylesWithoutPart(themeFonts);
  // Word 2013 and later take the setting as on where it is not written.
  const overNormal = !(settings.overrideTableStyle ?? (settings.compatibilityMode ?? 0) >= 15);
  const styles: StyleSheet = {
    ...sheet,
    ...(overNormal ? { tableStyleOverNormal: true } : {}),
    ...(settings.doNotUseHTMLParagraphAutoSpacing ? { statesSpacing: true } : {}),
  };
  // §17.3.2.41 — hidden text may be so by a style, the run's or its paragraph's.
  const isHiddenRun: ParseContext['isHiddenRun'] = (run, paragraph) =>
    resolveRunProperties(run, paragraph, styles).hidden === true;
  const numberingData = pkg.getPart(NUMBERING_PART);
  // §17.9.21 — a picture bullet's image is a relationship of the NUMBERING part.
  const numbering = numberingData
    ? parseNumbering(numberingData, makeImageResolver(pkg, resources, NUMBERING_PART), themeFonts)
    : EMPTY_NUMBERING;
  const isListItem: ParseContext['isListItem'] = (paragraph) => {
    const { numbering: ref } = resolveParagraphProperties(paragraph, styles);
    return ref !== undefined && numbering.numInstances.has(ref.numId);
  };
  // The parts of the charts a frame shows, which are fewer than the package has:
  // a chart of a kind Office 2016 brought is a part too, with a picture for a frame.
  const framed = new Set<string>();
  const ctx: ParseContext = {
    resolveColor,
    isHiddenRun,
    isListItem,
    ...(themeLines && themeLines.length > 0 ? { themeLines } : {}),
    ...(themeStyles ? { themeStyles } : {}),
    ...(themeFonts ? { themeFonts } : {}),
    ...partPictures(pkg, resources, main.path, onLoss),
    resolveHyperlink,
    resolveDiagram: makeDiagramResolver(pkg, main.path, resources, onLoss),
    resolveChartPart: makeChartResolver(pkg, main.path, framed),
    onLoss,
    undrawn: tellOnce(losses),
    // Tracks open comment ranges across the body so runs carry commentRangeRefs.
    openCommentRanges: new Set<string>(),
  };
  // A paragraph carrying anchored drawings emits several body elements, while
  // parseSections counts source blocks — so the section boundaries have to be
  // translated, or a landscape first section covers three elements instead of
  // a hundred (fdo74605 draws its whole diagram on one landscape page).
  const blocks = newBlockCounter();
  const body = parseDocument(main.data, ctx, blocks);
  const backgroundColorHex = parseBackgroundColor(main.data);
  const backgroundFill = parseBackgroundFill(main.data, ctx.resolveImage);
  const rawSections = parseSections(main.data).map((s) => ({
    ...s,
    endIndex: bodyIndexForBlock(blocks, s.endIndex),
  }));

  // §17.11 notes: parsed with per-part resolvers (their rels own their
  // images/links), then run through the same FlowDoc transforms as the body.
  const noteCtx = (part: string): ParseContext => ({
    resolveColor,
    isHiddenRun,
    isListItem,
    ...(themeFonts ? { themeFonts } : {}),
    ...(themeLines && themeLines.length > 0 ? { themeLines } : {}),
    ...(themeStyles ? { themeStyles } : {}),
    ...partPictures(pkg, resources, part, onLoss),
    resolveHyperlink: makeHyperlinkResolver(pkg, part),
    resolveChartPart: makeChartResolver(pkg, part, framed),
  });
  const footnotesData = pkg.getPart(FOOTNOTES_PART);
  const rawFootnotes = footnotesData
    ? parseNotes(footnotesData, 'w:footnotes', 'w:footnote', noteCtx(FOOTNOTES_PART))
    : undefined;
  // §17.11.11 — what the footnote band opens with: the separators the settings
  // name, else Word's own, resolved like any note's content.
  const footnoteSeparators =
    rawFootnotes && rawFootnotes.size > 0
      ? transformSeparators(
          parseNoteSeparators(
            footnotesData,
            'w:footnotes',
            'w:footnote',
            settings.footnoteSpecialIds,
            noteCtx(FOOTNOTES_PART),
          ),
          styles,
        )
      : undefined;
  const endnotesData = pkg.getPart(ENDNOTES_PART);
  const rawEndnotes = endnotesData
    ? parseNotes(endnotesData, 'w:endnotes', 'w:endnote', noteCtx(ENDNOTES_PART))
    : undefined;
  // …and what the endnotes open with after the body, the same way.
  const endnoteSeparators =
    rawEndnotes && rawEndnotes.size > 0
      ? transformSeparators(
          parseNoteSeparators(
            endnotesData,
            'w:endnotes',
            'w:endnote',
            settings.endnoteSpecialIds,
            noteCtx(ENDNOTES_PART),
          ),
          styles,
        )
      : undefined;
  const commentsData = pkg.getPart(COMMENTS_PART);
  const commentsExtendedData = pkg.getPart(COMMENTS_EXTENDED_PART);
  const peopleData = pkg.getPart(PEOPLE_PART);
  let rawComments = commentsData
    ? parseCommentThreads(commentsData, commentsExtendedData, noteCtx(COMMENTS_PART))
    : undefined;
  // word/people.xml resolves each author to a presence identity (usually email).
  if (rawComments && peopleData) {
    rawComments = applyAuthorIds(rawComments, parsePeople(peopleData));
  }

  // evenAndOddHeaders lives in settings.xml; replicate the flag onto every
  // section so the renderer sees a per-section view of header bands.
  // §17.6.8 — and a section that numbers its lines prints them as the "line
  // number" style has it, which only the styles can say.
  const sections: Array<Section> = withInheritedBands(
    rawSections.length > 0
      ? rawSections.map((s) => ({
          ...s,
          properties: withLineNumberRun(
            settings.evenAndOddHeaders
              ? { ...s.properties, evenAndOddHeaders: true }
              : s.properties,
            styles,
          ),
        }))
      : [
          {
            properties: settings.evenAndOddHeaders
              ? { ...EMPTY_SECTION, evenAndOddHeaders: true }
              : EMPTY_SECTION,
            endIndex: body.length,
          },
        ],
  ) as Array<Section>;

  const headersFooters = loadHeadersFootersForSections(
    pkg,
    sections,
    ctx,
    resources,
    main.path,
    framed,
  );
  // A header's and a footer's tables are of the document's table styles, the
  // default one too: Word's stand by it as the body's do (our probes cwh 17, cwj 2).
  for (const content of headersFooters.values()) resolveTableStyles(content, styles);
  const chartHost = chartHostOf(
    pkg,
    themeLines?.map((line) => line.widthPt),
    styles.defaultRunProperties.eastAsianLang,
  );
  // The text a chart leaves unsaid is in the theme's minor font, as Excel's
  // is; a document without a theme has Office 2023's (our probe wc2b).
  const chartText: ChartTextDefaults = {
    ...(themeFonts ? { themeFonts } : {}),
    family: themeFonts?.minor.latin ?? 'Aptos',
  };
  const charts = loadCharts(
    pkg,
    chartOwningParts(pkg, sections, main.path),
    {
      resolveColor,
      textDefaults: chartText,
      host: chartHost,
      ...(themeStyles ? { styles: themeStyles } : {}),
      readShapes: parseChartShapes,
    },
    resources,
  );
  for (const part of framed) {
    const chart = charts.get(part);
    losses.push(...(chart ? chartLosses(chart) : [unreadChartLoss()]));
  }
  // The document's own embedded fonts (de-obfuscated). A run whose w:ascii
  // matches one renders with the real font instead of a substitute.
  const embeddedFonts = loadEmbeddedFonts(pkg);

  const coreData = pkg.getPart(CORE_PROPS_PART);
  const coreProps = coreData ? parseCoreProperties(coreData) : undefined;
  const info = infoFromCore(coreProps);
  // Document language for the tagged-PDF /Lang.
  const language = detectDocxLanguage(stylesData, main.data);

  const doc: FlowDoc = {
    kind: 'flow',
    // Stage-6 FlowDoc transforms, in renderer order: list markers first, then
    // the style cascade — the tree carries final effective properties, so
    // every writer sees ready paragraphs. `numbering`/`styles` stay as raw
    // material for round-trip writers; render projections must NOT re-apply
    // them (the projector sends EMPTY_STYLE_SHEET).
    body: resolveBodyStyles(
      applyNumbering(resolveTableStyles(body, styles), numbering, styles),
      styles,
    ),
    sections,
    styles,
    numbering,
    ...(rawFootnotes && rawFootnotes.size > 0
      ? {
          footnotes: transformNotes(
            rawFootnotes,
            styles,
            numbering,
            noteReferenceOrder(body, 'footnote'),
          ),
        }
      : {}),
    ...(footnoteSeparators ? { footnoteSeparators } : {}),
    ...(endnoteSeparators ? { endnoteSeparators } : {}),
    ...(rawEndnotes && rawEndnotes.size > 0
      ? {
          endnotes: transformNotes(
            rawEndnotes,
            styles,
            numbering,
            noteReferenceOrder(body, 'endnote'),
          ),
        }
      : {}),
    ...(rawComments && rawComments.size > 0
      ? { comments: transformComments(rawComments, styles, numbering) }
      : {}),
    headersFooters: resolveHeadersFootersStyles(
      applyNumberingToHeadersFooters(
        headersFooters,
        numbering,
        styles,
        wordBandOrder(sections.map((s) => s.properties)),
      ),
      styles,
    ),
    charts,
    resources,
    ...(embeddedFonts.size > 0 ? { embeddedFonts } : {}),
    ...(info ? { info } : {}),
    ...(language ? { language } : {}),
    ...(settings.doNotExpandShiftReturn ? { doNotExpandShiftReturn: true } : {}),
    ...(settings.footnoteLayoutLikeWW8 ? { footnoteLayoutLikeWW8: true } : {}),
    ...(settings.adjustLineHeightInTable ? { adjustLineHeightInTable: true } : {}),
    ...(settings.splitPgBreakAndParaMark ? { splitPgBreakAndParaMark: true } : {}),
    ...(settings.doNotUseHTMLParagraphAutoSpacing
      ? { doNotUseHTMLParagraphAutoSpacing: true }
      : {}),
    // §17.2.1 / §17.15.1.28 — the page background is a colour AND a flag: Word
    // keeps the colour in every document that ever had one and prints it only
    // when `w:displayBackgroundShape` is set.
    ...(settings.displayBackgroundShape && backgroundFill
      ? { pageBackgroundFill: backgroundFill }
      : {}),
    ...(settings.displayBackgroundShape && backgroundColorHex
      ? { pageBackgroundColorHex: backgroundColorHex }
      : {}),
    ...(settings.gutterAtTop ? { gutterAtTop: true } : {}),
    ...(settings.compatibilityMode !== undefined
      ? { compatibilityMode: settings.compatibilityMode }
      : {}),
    ...(settings.defaultTabStopPt !== undefined
      ? { defaultTabStopPt: settings.defaultTabStopPt }
      : {}),
    ...noteFormats(sections),
    fontTable,
    typesetBy: 'word',
    directionStated: true,
    floatsOverText: 'drawings',
  };
  // What its groups told while they were read is not told again.
  const tell = tellOnce(losses);
  for (const { severity, feature, detail } of shapeLosses(doc)) tell(severity, feature, detail);
  tellOfVerticalWords(doc, tell);
  tellOfLetterForms(doc, tell);
  return { doc, losses };
}

// §17.11.11 — the numerals the notes print in: the last section's, as Word
// writes them into every section, else none (Word's own). Word for Mac reads
// no `w:footnotePr` of the settings: a document whose settings alone ask for
// upperRoman footnotes, its sections stating nothing or no section at all,
// prints them 1, 2, 3 (our probes nsti and nstk, 20.12).
function noteFormats(
  sections: ReadonlyArray<Section>,
): Pick<FlowDoc, 'footnoteFormat' | 'endnoteFormat'> {
  const last = sections[sections.length - 1]?.properties;
  const footnoteFormat = last?.footnoteFormat;
  const endnoteFormat = last?.endnoteFormat;
  return {
    ...(footnoteFormat !== undefined ? { footnoteFormat } : {}),
    ...(endnoteFormat !== undefined ? { endnoteFormat } : {}),
  };
}

/**
 * The {@link DocumentReader} registration for `.docx`: its id, the FlowDoc
 * feature set it supports, the sniffer, and the {@link readDocx} entry point.
 */
export const docxReader: DocumentReader<FlowDoc> = {
  id: 'docx',
  produces: 'flow',
  supports: new Set([
    FEATURES.text,
    FEATURES.tables,
    FEATURES.tablesNested,
    FEATURES.lists,
    FEATURES.sections,
    FEATURES.headersFooters,
    FEATURES.images,
    FEATURES.shapes,
    FEATURES.charts,
    FEATURES.math,
    FEATURES.rtl,
    FEATURES.trackedChanges,
    FEATURES.fontsEmbedding,
  ]),
  // A docx is a ZIP whose central directory names the WordprocessingML parts,
  // so the directory is what gets asked — cheap, and it cannot be fooled by a
  // part name that belongs to a document EMBEDDED in this one.
  //
  // The MAIN part's name is not fixed: OPC names it through the package's
  // `officeDocument` relationship, which the reader already follows.
  // tdf104713_undefinedStyles.docx calls it `word/trial.xml`, and a probe for
  // `word/document.xml` alone refused a file the reader behind it reads.
  // `word/styles.xml` is what every producer writes beside it, and neither an
  // xlsx (`xl/`) nor a pptx (`ppt/`) has anything under `word/`.
  sniff: (bytes) =>
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    (packageHasPart(bytes, 'word/document.xml') ||
      packageHasPart(bytes, 'word/styles.xml') ||
      packageHasPart(bytes, 'word/_rels/')),
  read: (bytes) => readDocx(bytes),
};

// The document-derived half of the old converter mergeInfo: docProps/core.xml
// mapped into DocumentInfo. The converter spreads caller overrides on top.
function infoFromCore(core: CoreProperties | undefined): DocumentInfo | undefined {
  if (!core) return undefined;
  return {
    ...(core.title ? { title: core.title } : {}),
    ...(core.creator ? { author: core.creator } : {}),
    ...(core.subject ? { subject: core.subject } : {}),
    ...(core.keywords ? { keywords: core.keywords } : {}),
    ...(core.created ? { creationDate: core.created } : {}),
    ...(core.modified ? { modificationDate: core.modified } : {}),
  };
}

// SmartArt: a data relationship id (dgm:relIds @r:dm) → the diagram's
// pre-rendered drawing override (its dsp:spTree). Follows the doc part →
// diagrams/data#.xml → (rel type .../diagramDrawing) → diagrams/drawing#.xml.
// A file that ships no drawing carries the parts to MAKE one — data, layout,
// colours — and those are run instead, in the frame the drawing states.
// Undefined when there is no drawing and no layout this engine runs either
// (E-SMARTART SA2).
function makeDiagramResolver(
  pkg: OpcPackage,
  partName: string,
  store: ResourceStore,
  onLoss: (loss: Loss) => void,
): (
  relId: string,
  frame: { readonly cx: number; readonly cy: number },
) => ResolvedDiagram | undefined {
  const cache = new Map<string, ResolvedDiagram | undefined>();
  return (relId, frame) => {
    // The layout's answer depends on the frame, so two frames are two entries.
    const key = `${relId}|${frame.cx}x${frame.cy}`;
    if (cache.has(key)) return cache.get(key);
    let resolved: ResolvedDiagram | undefined;
    const dataRel = pkg.getPartRelationships(partName).find((r) => r.id === relId);
    const data = dataRel ? pkg.resolveRelatedPart(partName, dataRel) : undefined;
    if (data) {
      const own = pkg
        .getPartRelationships(data.path)
        .find((r) => r.type.endsWith('/diagramDrawing'));
      const draw = own
        ? pkg.resolveRelatedPart(data.path, own)
        : drawingFromOwner(pkg, partName, data.path);
      const cached = draw ? cachedDiagramTree(draw.data, parseXml) : undefined;
      if (cached && draw) {
        // A node's picture fill names a relationship of the DRAWING part,
        // not of the document (fdo74792 fills four nodes with clip art).
        resolved = { spTree: cached, ...partPictures(pkg, store, draw.path, onLoss) };
      } else {
        const spTree = laidOutDiagramTree(
          {
            data: data.data,
            layout: siblingPart(pkg, partName, data.path, '/diagramLayout'),
            colors: siblingPart(pkg, partName, data.path, '/diagramColors'),
          },
          frame,
          parseXml,
        );
        // A picture put into a node is named by the data the layout is run from.
        if (spTree) resolved = { spTree, ...partPictures(pkg, store, data.path, onLoss) };
      }
    }
    cache.set(key, resolved);
    return resolved;
  };
}

// The number a part's name ends in before its extension — `data3.xml` → `3`,
// `''` with none — as `/(\d*)\.[^.]+$/u` read it off, read back from the end:
// that expression tried every digit of a long run as its start.
function partIndex(path: string): string {
  const dot = path.lastIndexOf('.');
  if (dot < 0 || dot === path.length - 1) return '';
  let from = dot;
  while (from > 0 && path.charCodeAt(from - 1) >= 0x30 && path.charCodeAt(from - 1) <= 0x39) from--;
  return path.slice(from, dot);
}

// A diagram's other parts, wherever the producer hung them: off the data part
// itself, or off the part that owns the diagram — the same split `drawingFromOwner`
// deals with, and Word writes the layout and the colours next to the data rel
// on the document.
function siblingPart(
  pkg: OpcPackage,
  ownerPart: string,
  dataPart: string,
  type: string,
): Uint8Array | undefined {
  const own = pkg.getPartRelationships(dataPart).find((r) => r.type.endsWith(type));
  if (own) return pkg.resolveRelatedPart(dataPart, own)?.data;
  const want = partIndex(dataPart);
  const rels = pkg.getPartRelationships(ownerPart).filter((r) => r.type.endsWith(type));
  const rel =
    rels.find((r) => partIndex(r.target) === want) ?? (rels.length === 1 ? rels[0] : undefined);
  return rel ? pkg.resolveRelatedPart(ownerPart, rel)?.data : undefined;
}

// Half the SmartArt in the corpus (5 of 9 files, fdo73227 among them) gives the
// data part no .rels of its own and hangs the `.../2007/relationships/
// diagramDrawing` off the part that OWNS the diagram instead. The relationship
// then names no data part, so the pairing is the one Word writes into the file
// names: diagrams/data2.xml belongs with diagrams/drawing2.xml. A lone drawing
// pairs with whatever data part asked, index or no index.
function drawingFromOwner(
  pkg: OpcPackage,
  ownerPart: string,
  dataPart: string,
): { readonly path: string; readonly data: Uint8Array } | undefined {
  const drawings = pkg
    .getPartRelationships(ownerPart)
    .filter((r) => r.type.endsWith('/diagramDrawing'));
  if (drawings.length === 0) return undefined;
  const want = partIndex(dataPart);
  const rel =
    drawings.find((r) => partIndex(r.target) === want) ??
    (drawings.length === 1 ? drawings[0] : undefined);
  return rel ? pkg.resolveRelatedPart(ownerPart, rel) : undefined;
}

function makeImageResolver(
  pkg: OpcPackage,
  store: ResourceStore,
  partName: string = MAIN_DOCUMENT_PART,
): ImageResolver {
  // Relationship ids are scoped to their OWNING part (OPC §9.3) — a header's
  // rId must resolve against the header's own .rels, not the main document's
  // (oop-design §8, C5: shared-resolver bug fixed).
  const byRelId = new Map<string, Uint8Array>();
  for (const rel of pkg.getPartRelationships(partName)) {
    if (!isOoxmlRel(rel.type, 'image')) continue;
    const resolved = pkg.resolveRelatedPart(partName, rel);
    if (resolved) byRelId.set(rel.id, resolved.data);
  }
  const cache = new Map<string, ResourceId | undefined>();
  return (relId) => {
    if (cache.has(relId)) return cache.get(relId);
    const bytes = byRelId.get(relId);
    const id = bytes ? store.put(bytes) : undefined;
    cache.set(relId, id);
    return id;
  };
}

/** The pictures one part names: those it draws, and those of bullets in DrawingML text. */
function partPictures(
  pkg: OpcPackage,
  store: ResourceStore,
  partName: string,
  onLoss?: (loss: Loss) => void,
): { readonly resolveImage: ImageResolver; readonly bulletPicture: BulletPictures } {
  const resolveImage = makeImageResolver(pkg, store, partName);
  return { resolveImage, bulletPicture: bulletPictures(resolveImage, store, onLoss) };
}

// Notes get the same FlowDoc transforms as the body: table styles, list
// markers, the resolved cascade. The footnotes' lists count as one, in the
// order the body refers to the notes, apart from the body's, and so do the
// endnotes' (see `applyNumberingToNotes`).
function transformNotes(
  notes: Map<string, Array<BodyElement>>,
  styles: StyleSheet,
  numbering: Numbering,
  order: ReadonlyArray<string>,
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  for (const content of notes.values()) resolveTableStyles(content, styles);
  return resolveHeadersFootersStyles(
    applyNumberingToNotes(notes, numbering, styles, order),
    styles,
  );
}

// A notes band's separators are resolved like notes, but number no list: a
// separator is no note and holds none.
function transformSeparators(
  separators: Map<NoteSeparatorKind, Array<BodyElement>>,
  styles: StyleSheet,
): ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>> {
  for (const content of separators.values()) {
    resolveTableStyles(content, styles);
    resolveBodyStyles(content, styles);
  }
  return separators;
}

// Comments get the same FlowDoc transforms as notes, applied to each comment's
// content; its author/date metadata rides through unchanged (E-COMMENTS CM0).
function transformComments(
  comments: Map<string, Comment>,
  styles: StyleSheet,
  numbering: Numbering,
): ReadonlyMap<string, Comment> {
  const contentById = new Map<string, Array<BodyElement>>();
  for (const [id, c] of comments) {
    const content = [...c.content];
    resolveTableStyles(content, styles);
    // Each comment numbers its own lists: how Word counts across them is
    // not measured.
    contentById.set(id, applyNumbering(content, numbering));
  }
  const transformed = resolveHeadersFootersStyles(contentById, styles);
  const out = new Map<string, Comment>();
  for (const [id, c] of comments) out.set(id, { ...c, content: transformed.get(id) ?? c.content });
  return out;
}

// §17.16.22 + OPC §9.3: hyperlink relationship ids are scoped to their OWNING
// part, and only TargetMode="External" targets are URLs (internal-mode
// hyperlink rels point at parts, not the web).
function makeHyperlinkResolver(
  pkg: OpcPackage,
  partName: string = MAIN_DOCUMENT_PART,
): HyperlinkResolver {
  const byRelId = new Map<string, string>();
  for (const rel of pkg.getPartRelationships(partName)) {
    if (rel.type === REL_HYPERLINK && rel.targetMode === 'External') {
      byRelId.set(rel.id, rel.target);
    }
  }
  return (relId) => byRelId.get(relId);
}

// Resolve & parse every chart part referenced by the main document, keyed by
// its relationship id (which ChartBlock.chartRelId points to).
// Charts live in every part that can hold a drawing, not just the body:
// chart-in-footer.docx anchors one in a footer, whose rels are its own (OPC
// §9.3). Key by the chart part's path — unique across owning parts, and the
// same key the .xlsx and .pptx readers use — and let each part's context map
// its local r:id onto it (see makeChartResolver).
function loadCharts(
  pkg: OpcPackage,
  parts: ReadonlyArray<string>,
  around: ChartSurroundings,
  resources: ResourceStore,
): ReadonlyMap<string, Chart> {
  const out = new Map<string, Chart>();
  for (const part of parts) {
    for (const rel of pkg.getPartRelationships(part)) {
      if (!isOoxmlRel(rel.type, 'chart')) continue;
      const resolved = pkg.resolveRelatedPart(part, rel);
      if (!resolved || out.has(resolved.path)) continue;
      const chart = parseChartPart(pkg, resolved.path, resolved.data, around, resources);
      if (chart) out.set(resolved.path, chart);
    }
  }
  return out;
}

// A drawing's `c:chart` `@r:id` → the chart part's path, i.e. the key
// {@link loadCharts} files it under. Absent ⇒ the parser keeps the raw rel id.
// Each part a frame asks for is put in `framed`.
function makeChartResolver(
  pkg: OpcPackage,
  partName: string,
  framed: Set<string>,
): (relId: string) => string | undefined {
  const byRelId = new Map<string, string>();
  for (const rel of pkg.getPartRelationships(partName)) {
    if (!isOoxmlRel(rel.type, 'chart')) continue;
    const resolved = pkg.resolveRelatedPart(partName, rel);
    if (resolved) byRelId.set(rel.id, resolved.path);
  }
  return (relId) => {
    const part = byRelId.get(relId);
    if (part !== undefined) framed.add(part);
    return part;
  };
}

// Theme colour resolver: merge the document's theme palette (if any) over the
// built-in Office defaults, so schemeClr references resolve to the document's
// actual accent colours and unspecified slots still have sensible values.
function buildColorResolver(pkg: OpcPackage, mainPart: string): ColorResolver {
  const themeData = loadTheme(pkg, mainPart);
  if (!themeData) return makeColorResolver(DEFAULT_THEME_PALETTE);
  const palette = new Map(DEFAULT_THEME_PALETTE);
  for (const [slot, hex] of parseTheme(themeData)) palette.set(slot, hex);
  return makeColorResolver(palette);
}

function loadTheme(pkg: OpcPackage, mainPart: string): Uint8Array | undefined {
  for (const rel of pkg.getPartRelationships(mainPart)) {
    if (!isOoxmlRel(rel.type, 'theme')) continue;
    const resolved = pkg.resolveRelatedPart(mainPart, rel);
    if (resolved) return resolved.data;
  }
  return pkg.getPart(THEME_PART);
}

// The bands a section draws: its own of each type, the previous section's of
// any type it does not name.
function byType(
  inherited: ReadonlyArray<HeaderFooterReference>,
  own: ReadonlyArray<HeaderFooterReference>,
): ReadonlyArray<HeaderFooterReference> {
  if (own.length === 0) return inherited;
  const rest = inherited.filter((r) => !own.some((o) => o.type === r.type));
  return rest.length === 0 ? own : [...own, ...rest];
}

/**
 * The section with the run its line numbers print as resolved from the
 * document's styles (see {@link resolveLineNumberRun}); the same section when
 * it numbers none.
 *
 * @param properties The section's properties.
 * @param styles     The document's styles.
 * @returns The properties, their line numbering carrying its run.
 */
function withLineNumberRun(properties: SectionProperties, styles: StyleSheet): SectionProperties {
  const numbering = properties.lineNumbering;
  if (!numbering) return properties;
  return {
    ...properties,
    lineNumbering: { ...numbering, runProperties: resolveLineNumberRun(styles) },
  };
}

/**
 * §17.10.1 — a section that declares no header (or footer) of a given type
 * takes the one before it. endingSectionProps.docx puts its references on the
 * FIRST section and ends with a continuous one that states none, and reading
 * each section alone left the page with no header and no footer at all.
 *
 * @param sections The sections in document order.
 * @returns The same sections, each carrying the bands it inherits.
 */
function withInheritedBands(sections: ReadonlyArray<Section>): ReadonlyArray<Section> {
  const out: Array<Section> = [];
  let headers: ReadonlyArray<HeaderFooterReference> = [];
  let footers: ReadonlyArray<HeaderFooterReference> = [];
  // §17.10.6 — the flag that chooses BETWEEN the inherited bands comes with
  // them: endingSectionProps.docx marks its first section `titlePg`, and the
  // continuous section after it draws the same first-page footer.
  let titlePg = false;
  for (const section of sections) {
    const own = section.properties;
    // §17.10.5 — Word inherits each TYPE of band on its own: a section that
    // names only its default header draws the first-page header and footer of
    // the section before it on its first page (Word for Mac, on a probe of two
    // sections; LibreOffice draws the same in inheritFirstHeader.docx). Taken
    // as a set, a section naming any header of its own lost every other one.
    const inherits = own.headers.length === 0 && own.footers.length === 0;
    headers = byType(headers, own.headers);
    footers = byType(footers, own.footers);
    titlePg = inherits ? titlePg : (own.titlePg ?? false);
    out.push(
      headers === own.headers && footers === own.footers && titlePg === (own.titlePg ?? false)
        ? section
        : {
            ...section,
            properties: { ...own, headers, footers, ...(titlePg ? { titlePg: true } : {}) },
          },
    );
  }
  return out;
}

function loadHeadersFootersForSections(
  pkg: OpcPackage,
  sections: ReadonlyArray<Section>,
  ctx: ParseContext,
  store: ResourceStore,
  mainPart: string,
  framed: Set<string>,
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  const wanted = new Set<string>();
  for (const s of sections) {
    for (const h of s.properties.headers) wanted.add(h.relationshipId);
    for (const f of s.properties.footers) wanted.add(f.relationshipId);
  }
  if (wanted.size === 0) return new Map();
  const rels = pkg.getPartRelationships(mainPart);
  if (rels.length === 0) return new Map();

  const out = new Map<string, ReadonlyArray<BodyElement>>();
  for (const rel of rels) {
    if (!wanted.has(rel.id)) continue;
    if (!isOoxmlRel(rel.type, 'header') && !isOoxmlRel(rel.type, 'footer')) continue;
    const resolved = pkg.resolveRelatedPart(mainPart, rel);
    if (!resolved) continue;
    const hfCtx: ParseContext = {
      resolveColor: ctx.resolveColor,
      ...(ctx.isHiddenRun ? { isHiddenRun: ctx.isHiddenRun } : {}),
      ...(ctx.isListItem ? { isListItem: ctx.isListItem } : {}),
      ...partPictures(pkg, store, resolved.path, ctx.onLoss),
      resolveHyperlink: makeHyperlinkResolver(pkg, resolved.path),
      resolveChartPart: makeChartResolver(pkg, resolved.path, framed),
      // §20.1.4.1 — a band's drawings answer to the same theme the body's do.
      // Built without it, the page-sized backdrop in fdo78957.docx's header
      // took the bare colour of its `a:fillRef` (white) instead of the
      // background fill style that reference names.
      ...(ctx.themeLines ? { themeLines: ctx.themeLines } : {}),
      ...(ctx.themeStyles ? { themeStyles: ctx.themeStyles } : {}),
    };
    out.set(rel.id, parseHeaderFooter(resolved.data, hfCtx));
  }
  return out;
}

// The parts whose relationships may point at a chart: the body, every
// header/footer the sections actually use, the notes and the comments.
function chartOwningParts(
  pkg: OpcPackage,
  sections: ReadonlyArray<Section>,
  mainPart: string,
): Array<string> {
  const wanted = new Set<string>();
  for (const s of sections) {
    for (const h of s.properties.headers) wanted.add(h.relationshipId);
    for (const f of s.properties.footers) wanted.add(f.relationshipId);
  }
  const parts = [mainPart];
  for (const rel of pkg.getPartRelationships(mainPart)) {
    if (!wanted.has(rel.id)) continue;
    if (!isOoxmlRel(rel.type, 'header') && !isOoxmlRel(rel.type, 'footer')) continue;
    const resolved = pkg.resolveRelatedPart(mainPart, rel);
    if (resolved) parts.push(resolved.path);
  }
  // And a note may hold one: tdf115557.docx has its only chart in a footnote.
  return [...parts, FOOTNOTES_PART, ENDNOTES_PART, COMMENTS_PART];
}

// Best-effort document language for the tagged-PDF catalog /Lang. The default
// language lives in styles.xml docDefaults/rPrDefault/rPr/w:lang @w:val; fall
// back to the first w:lang in the document body. A cheap regex (cf.
// detectDocxFontFamily) — no need to resolve the cascade for a document hint.
function detectDocxLanguage(
  stylesData: Uint8Array | undefined,
  documentData: Uint8Array,
): string | undefined {
  const decoder = new TextDecoder();
  for (const data of [stylesData, documentData]) {
    if (!data) continue;
    // Sticky and run through tagMatches: searched for as it is, a part of
    // `<w:lang` with no `>` was read to its end from each of them.
    const m = firstTagMatch(
      decoder.decode(data),
      '<w:lang',
      true,
      /<w:lang\b[^>]*\bw:val="([^"]+)"/y,
    );
    if (m?.[1]) return m[1];
  }
  return undefined;
}
