// Ream — the object face of the library.
//
// One parse into the interlayer (FlowDoc), any number of conversions out of
// it, never re-reading the source:
//
//   const doc = Ream.parse(bytes);              // sniff → reader → FlowDoc
//   const pdf = await doc.convert('pdf', { fonts });
//   const svg = await doc.convert('svg', { fonts });
//
// The class is a thin GRASP Controller: readers parse, flowRenderOptions
// projects the FlowDoc, layout/emit and the svg writer do the work. It is
// the one deliberate composition root besides createConverter, so importing
// it pulls every format module — use the per-format functions when bundle
// size matters more than convenience.
//
// It keeps the source bytes for the two source-touching features only:
// substitute-font auto-detection (docx) and PDF/A-3 `embedSource`.

import type { ConvertResult } from '@/core/converter/facade';
import type { SourceDoc } from '@/core/converter/readers';
import type { FontBytesByVariant } from '@/core/font';
import type { FamilyKey, FetchLike, SubstituteKey } from '@/core/fonts';
import type { FontProvider } from '@/core/fonts/provider';
import type { Loss } from '@/core/ir';
import type { DocumentReader, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { SheetDoc } from '@/core/ir/sheet';
import type { StreamFilters } from '@/pdf-reader/document';
import type { SignatureOptions, StyledRenderOptions } from '@/pdf';
import { DEFAULT_READERS, toFlowDoc } from '@/core/converter/readers';
import {
  flowAsTypeset,
  flowRenderOptions,
  withExactFaces,
  wordSubstitutedNames,
} from '@/core/converter/project';
import { layoutSheetImages, workbookDigitWidthPt } from '@/core/converter/sheet-images';
import { FontRegistry } from '@/core/font';
import { fetchFontSet, fetchScriptFont, resolveFamilyKey } from '@/core/fonts';
import { companionsInFlow, scriptsInFlow } from '@/core/fonts/scripts';
import { familiesInFlow } from '@/core/fonts/families';
import { namesWithOwnFaces, resolveFacesViaChain } from '@/core/fonts/chain-faces';
import { ConversionLossError } from '@/core/ir';
import { lockLosses } from '@/core/converter/lock-loss';
import { notYetTold } from '@/core/web-picture';
import { openPackage } from '@/core/crypto/offcrypto';
import { writeDocx } from '@/word/docx-writer';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { writeXlsx } from '@/excel/xlsx-writer';
import { writeHtml } from '@/html/html-writer';
import { writeMarkdown } from '@/markdown/markdown-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { renderStyledPdf, renderStyledPdfEncrypted, signPdf } from '@/pdf';
import { writeSvg } from '@/svg/svg-writer';

/** The output formats {@link Ream.convert} can produce. */
export type ReamTarget = 'pdf' | 'svg' | 'html' | 'md' | 'docx' | 'xlsx';

/** Options for {@link Ream.parse}. */
export interface ReamParseOptions {
  /** Reader registry override; defaults to the built-in docx + xlsx readers. */
  readonly readers?: ReadonlyArray<DocumentReader<SourceDoc>>;
  /**
   * The password an encrypted source is opened with: a PDF's user password
   * (ISO 32000 §7.6) or an Office document's (MS-OFFCRYPTO), a `.xls`, `.doc` and
   * `.ppt` as well. Defaults to the empty string, which opens a PDF's common
   * permissions-only encryption (EP14) and what Excel and PowerPoint lock with a
   * password of their own; any other encrypted document needs its own.
   */
  readonly password?: string;
  /**
   * PDF only: decoders for `/Filter` names the reader does not implement
   * (§7.4). A filter it cannot undo leaves that stream unread — and when the
   * unread one is the cross-reference, the whole document is missing — so a
   * caller who needs such a file supplies the decoder rather than the library
   * carrying one for every filter anyone might write:
   *
   * ```ts
   * // browser: any wasm/JS decoder you ship — brotli-dec-wasm is ~200 KB
   * import brotliPromise from 'brotli-dec-wasm';
   * const brotli = await brotliPromise;
   * Ream.parse(pdf, { filters: { BrotliDecode: (b) => brotli.decompress(b) } });
   * ```
   *
   * ```ts
   * // node, where the runtime already carries one
   * import { brotliDecompressSync } from 'node:zlib';
   * Ream.parse(pdf, { filters: { BrotliDecode: (b) => brotliDecompressSync(b) } });
   * ```
   *
   * Absent, or throwing, the filter is reported unreadable by name.
   */
  readonly filters?: StreamFilters;
}

/**
 * Options for {@link Ream.convert} and {@link Ream.convertWithReport}. Extends
 * the low-level {@link StyledRenderOptions} (minus the font `registry`, the
 * `styles` and the `losses` sink, which Ream builds itself) with font
 * resolution and source-touching conveniences.
 */
export interface ReamConvertOptions extends Omit<
  StyledRenderOptions,
  'registry' | 'styles' | 'losses'
> {
  /** Explicit font bytes per variant (regular/bold/italic/bold-italic). */
  readonly fonts?: FontBytesByVariant;
  /** Shorthand for supplying a single regular-variant font as raw bytes. */
  readonly fontBytes?: Uint8Array;
  /** Substitute family hint for the auto-download path. */
  readonly fontFamily?: string;
  /** Injectable `fetch` for the auto-download path (defaults to the global `fetch`). */
  readonly fontFetch?: FetchLike;
  /**
   * Font resolution chain (caller/embedded/local/remote), used when neither
   * `fonts` nor `fontBytes` is given. It is asked for the document's default
   * faces, then for each family the document names (and does not embed), then
   * for the face of each writing system its text holds; the first provider to
   * answer a request wins it. A remote or local winner records a substitution
   * {@link Loss}. When no provider answers the default faces, the faces
   * answered by name are kept and the rest is downloaded as without a chain.
   */
  readonly fontProviders?: ReadonlyArray<FontProvider>;
  /** Throw {@link ConversionLossError} on the first loss instead of reporting it. */
  readonly strict?: boolean;
  /** PDF/A-3 only: embed the parsed source file (`/AFRelationship /Source`). */
  readonly embedSource?: boolean;
  /** Digitally sign the output (ISO 32000 §12.8, WebCrypto). */
  readonly signature?: SignatureOptions;
  /**
   * Reference date for spreadsheet conditional-format `timePeriod` rules and for
   * `TODAY()`/`NOW()` in `expression` rules (E-SHEET W9). Supplying it re-projects
   * a spreadsheet source so those clock-relative rules resolve against this date —
   * an explicit input, never the wall clock. Omitted, they no-op and are reported.
   * It is also the day and the time (UTC) a sheet's header or footer prints (`&D`, `&T`),
   * and the day told by a date of a .ppt that follows the day the presentation is
   * opened, in US English text; omitted, these are left out and reported.
   */
  readonly now?: Date;
  /**
   * §18.3.1.34 `&F` — the workbook's file name, for a spreadsheet whose header
   * or footer prints it. A byte-oriented reader cannot know it; supplied here,
   * the code resolves, and omitted it is dropped and reported.
   */
  readonly fileName?: string;
  /**
   * Markdown only: how a picture reaches the output — inlined as a `data:` URI
   * (the default), named under `./media/` for a caller that writes the bytes
   * itself, or dropped. See {@link MarkdownWriteOptions}.
   */
  readonly images?: 'dataUri' | 'link' | 'drop';
  /**
   * Markdown only: what a page break becomes — nothing (the default), or the
   * `---` thematic break a slide deck wants between its slides. See
   * {@link MarkdownWriteOptions}.
   */
  readonly pageBreaks?: 'rule' | 'drop';
  /**
   * Markdown from a SPREADSHEET only: open each sheet with a heading carrying
   * its tab name. On by default — markdown has no pages to tell one sheet from
   * the next by, so without them a workbook is a pile of tables with nothing to
   * say which is which. Set `false` for the bare tables.
   */
  readonly sheetNames?: boolean;
}

/** OOXML / legacy MIME types by reader id, for the PDF/A-3 embedded source file. */
const SOURCE_MIME: Readonly<Record<string, string>> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
  pdf: 'application/pdf',
};

/**
 * The object face of the library: parse a document once into the format-neutral
 * {@link FlowDoc} interlayer, then convert it to any number of targets without
 * re-reading the source.
 *
 * ```ts
 * const doc = Ream.parse(bytes); // sniff → reader → FlowDoc
 * const pdf = await doc.convert('pdf', { fonts });
 * const svg = await doc.convert('svg', { fonts });
 * ```
 *
 * It is a thin GRASP Controller: readers parse, `flowRenderOptions` projects the
 * FlowDoc, and layout/emit plus the writers do the work. As a deliberate
 * composition root, importing it pulls in every format module — prefer the
 * per-format functions when bundle size matters more than convenience. The
 * source bytes are retained only for the two source-touching features: docx
 * substitute-font auto-detection and PDF/A-3 `embedSource`.
 */
export class Ream {
  /**
   * @param flow     The interlayer — the parsed, format-neutral document tree.
   * @param sheet    The native SpreadsheetML tree when the source is a spreadsheet
   *                 (xlsx); {@link Ream.flow} is its projection through the print model.
   * @param losses   Losses recorded while reading the source.
   * @param source   The original source bytes (kept only for docx auto-fonts and
   *                 PDF/A-3 `embedSource`).
   * @param readerId The id of the reader that parsed the source.
   * @param flowing  The source read as a document that flows, where the reader
   *                 kept it as a page for marks Markdown drops anyway (see
   *                 {@link ReadResult.flowing}).
   * @param readLosses The reader's own losses, without what a workbook's pages
   *                   leave out: each target that projects the workbook anew
   *                   tells its own.
   * @param dated    The source read again with a day for its "today", where it
   *                 has one (see {@link ReadResult.dated}).
   * @param unlocked What an Office file written from a locked source lacks.
   */
  private constructor(
    readonly flow: FlowDoc,
    readonly sheet: SheetDoc | undefined,
    readonly losses: ReadonlyArray<Loss>,
    private readonly source: Uint8Array,
    private readonly readerId: string,
    private readonly flowing?: () => ReadResult<FlowDoc>,
    private readonly readLosses: ReadonlyArray<Loss> = losses,
    private readonly dated?: (now: Date) => ReadResult<SourceDoc>,
    private readonly unlocked: ReadonlyArray<Loss> = [],
  ) {}

  /** The flowing reading, once Markdown has asked for it. */
  private flowingRead: ReadResult<FlowDoc> | undefined;

  /**
   * Sniff the format and parse the bytes once into the {@link FlowDoc} interlayer.
   *
   * @param bytes   The raw document bytes; the format is detected by sniffing.
   * @param options Optional reader-registry override and/or password for an
   *                encrypted source.
   * @returns A reusable {@link Ream} instance.
   * @throws Error when no registered reader recognizes the bytes.
   * @throws WrongPasswordError when the bytes are encrypted — an Office document
   *         or a PDF — and the password does not open them, or none was given
   *         where one is needed.
   */
  static parse(bytes: Uint8Array, options: ReamParseOptions = {}): Ream {
    const readers = options.readers ?? DEFAULT_READERS;
    // ECMA-376 §2.3 — an encrypted package is an OLE container holding the whole
    // OPC zip as ciphertext, which every reader correctly declines. Given the
    // password it opens here, and what comes out is an ordinary document.
    const { bytes: source, wasLocked } = openPackage(bytes, options.password);
    const reader = readers.find((r) => r.sniff(source));
    if (!reader) {
      throw new Error(
        `Unrecognized document format (readers: ${readers.map((r) => r.id).join(', ')})`,
      );
    }
    const { doc, losses, flowing, dated } = reader.read(source, {
      password: options.password,
      ...(options.filters ? { filters: options.filters } : {}),
    });
    // The reader's native tree — a SheetDoc for spreadsheets — is projected to
    // the FlowDoc the render path consumes; the SheetDoc is kept for inspection.
    const sheet = doc.kind === 'sheet' ? doc : undefined;
    const reflow = flowing
      ? (): ReadResult<FlowDoc> => {
          const read = flowing();
          return { doc: toFlowDoc(read.doc), losses: read.losses };
        }
      : undefined;
    // …and tells what of the workbook its pages leave out.
    const projected: Array<Loss> = [];
    const flow = toFlowDoc(doc, { losses: projected });
    return new Ream(
      flow,
      sheet,
      [...losses, ...projected],
      bytes,
      reader.id,
      reflow,
      losses,
      dated,
      lockLosses(wasLocked),
    );
  }

  /** The source format id (`'docx'`, `'xlsx'`, …). */
  get format(): string {
    return this.readerId;
  }

  /**
   * Convert the parsed document to `to` and return just the output bytes. A thin
   * wrapper over {@link Ream.convertWithReport} that drops the loss report.
   *
   * @param to      The target format.
   * @param options Font resolution and target-specific options.
   * @returns The encoded output bytes.
   */
  async convert(to: ReamTarget, options: ReamConvertOptions = {}): Promise<Uint8Array> {
    return (await this.convertWithReport(to, options)).bytes;
  }

  /**
   * Convert the parsed document to `to`, returning the output bytes together with
   * the accumulated {@link Loss} report (read-time losses plus any added while
   * writing). HTML, Markdown, DOCX and XLSX are produced straight from the
   * interlayer — no layout, no fonts, zero I/O; SVG and PDF run the layout
   * engine and resolve fonts first.
   *
   * @param to      The target format. `'xlsx'` requires a spreadsheet source.
   * @param options Font resolution and target-specific options.
   * @returns The encoded bytes and the loss report.
   * @throws Error when `to` is `'xlsx'` but the source has no grid.
   * @throws ConversionLossError when `options.strict` is set and any loss was recorded.
   */
  async convertWithReport(
    to: ReamTarget,
    options: ReamConvertOptions = {},
  ): Promise<ConvertResult> {
    // A date the source leaves to the day it is opened takes the caller's day.
    if (options.now && this.dated) {
      const { doc, losses: read } = this.dated(options.now);
      const projected: Array<Loss> = [];
      return new Ream(
        toFlowDoc(doc, { losses: projected }),
        doc.kind === 'sheet' ? doc : undefined,
        [...read, ...projected],
        this.source,
        this.readerId,
        undefined,
        read,
        undefined,
        this.unlocked,
      ).convertWithReport(to, options);
    }
    const losses: Array<Loss> = [...this.readLosses];
    // What `flow` below leaves out of a workbook. A target that projects it
    // otherwise tells its own instead: a note the paper shows, a window hides.
    const flowLosses: Array<Loss> = [];

    // W9: a caller-supplied reference date re-projects the sheet so conditional-
    // format timePeriod / TODAY() rules resolve against it. Without it (or for a
    // non-sheet source) the parse-time flow — byte-identical to before — is used.
    const flow =
      this.sheet && (options.now || options.fileName)
        ? projectSheetDoc(this.sheet, {
            ...(options.now ? { now: options.now } : {}),
            ...(options.fileName ? { fileName: options.fileName } : {}),
            losses: flowLosses,
          })
        : this.flow;
    if (flow === this.flow) flowLosses.push(...this.losses.slice(this.readLosses.length));

    if (to === 'html') {
      // Flow medium: no layout, no fonts to embed — zero I/O.
      //
      // A workbook re-projects for the screen: a web page shows the sheet as
      // Excel's window does — every column at once, the drawings over the
      // grid, the tabs by name — and the printed page it is parsed into is cut
      // into column bands and shrunk to fit paper that is not there.
      const html = writeHtml(
        this.sheet
          ? projectSheetDoc(this.sheet, {
              ...(options.now ? { now: options.now } : {}),
              ...(options.fileName ? { fileName: options.fileName } : {}),
              screen: true,
              losses,
            })
          : flow,
      );
      losses.push(...notYetTold(losses, html.losses));
      this.enforceStrict(options, losses);
      return { bytes: html.bytes, losses };
    }

    if (to === 'md') {
      // Flow medium as well, and the narrowest of them: markdown keeps the
      // document's structure and drops its geometry, reporting each omission.
      //
      // A workbook re-projects, because markdown has no pages to tell one sheet
      // from the next by: the projection is asked for the tab NAMES, which it
      // withholds from a printed page because Excel and Calc print none — and
      // for each cell's text in its own column, with none of it running on
      // over its neighbours as a page or a window shows it.
      //
      // A source the reader kept as a PAGE only for marks markdown drops anyway
      // comes here as the document it reads as without them, with that
      // reading's losses in place of the page's (see ReadResult.flowing).
      if (this.flowing) {
        this.flowingRead ??= this.flowing();
        losses.splice(0, this.readLosses.length, ...this.flowingRead.losses);
      }
      const named = this.sheet && options.sheetNames !== false;
      if (!named) losses.push(...flowLosses);
      const source = named
        ? projectSheetDoc(this.sheet, {
            ...(options.now ? { now: options.now } : {}),
            ...(options.fileName ? { fileName: options.fileName } : {}),
            sheetHeadings: true,
            spill: false,
            losses,
          })
        : (this.flowingRead?.doc ?? flow);
      const markdown = writeMarkdown(source, {
        ...(options.images ? { images: options.images } : {}),
        ...(options.pageBreaks ? { pageBreaks: options.pageBreaks } : {}),
      });
      losses.push(...notYetTold(losses, markdown.losses));
      this.enforceStrict(options, losses);
      return { bytes: markdown.bytes, losses };
    }

    if (to === 'docx') {
      // Flow medium too: the writer re-serializes the interlayer — no layout,
      // no fonts, zero I/O. Output is denormalized (resolved properties as
      // direct formatting) but valid; see docx-writer.ts.
      const docx = writeDocx(flow);
      losses.push(...flowLosses, ...docx.losses, ...this.unlocked);
      this.enforceStrict(options, losses);
      return { bytes: docx.bytes, losses };
    }

    if (to === 'xlsx') {
      // The native grid medium (E-SHEET SD1): the writer consumes the SheetDoc
      // directly — a docx (no grid) cannot be written to xlsx. Zero I/O.
      if (!this.sheet) {
        throw new Error("convert('xlsx') requires a spreadsheet source; this document has no grid");
      }
      const xlsx = writeXlsx(this.sheet);
      losses.push(...xlsx.losses, ...this.unlocked);
      this.enforceStrict(options, losses);
      return { bytes: xlsx.bytes, losses };
    }

    // The faces are fetched for the text as the layout will set it: under
    // 'word', a Word document's text that names no font is Times New Roman,
    // and a font no face is had for is set in Word's substitute — unless a
    // font provider has one for it.
    const typeset = flowAsTypeset(
      flow,
      options.layoutProfile,
      options.fontProviders && !options.fonts && !options.fontBytes
        ? await namesWithOwnFaces(
            options.fontProviders,
            wordSubstitutedNames(flow, options.layoutProfile),
          )
        : undefined,
    );
    const { fonts, registriesByFamily, exactFaces } = await this.resolveFonts(
      options,
      losses,
      typeset,
    );
    const registry = FontRegistry.fromBytes(fonts);

    // §18.3.1.13 measures a column in Maximum Digit Widths — of the font it is
    // drawn in. The parse-time projection has no font, so a paginated target
    // re-projects the grid against the face it is about to render with;
    // otherwise every column is laid out to one font's digit and filled with
    // another's, and the text that does not fit is clipped away.
    const sheetOptions = {
      ...(options.now ? { now: options.now } : {}),
      ...(options.fileName ? { fileName: options.fileName } : {}),
      ...(options.layoutProfile === 'libreoffice' ? { byLibreOffice: true } : {}),
      digitWidthPt: workbookDigitWidthPt(registry),
      textRooms: true,
      // A PDF's outline names each sheet, as LibreOffice's export does.
      ...(to === 'pdf' && options.outline !== false ? { outlineEntries: true } : {}),
      losses,
    };

    const {
      fonts: _a,
      fontBytes: _b,
      fontFamily: _c,
      fontFetch: _d,
      fontProviders: _e,
      strict: _f,
      embedSource,
      signature,
      info: callerInfo,
      attachments: callerAttachments,
      ...renderOptions
    } = options;
    void _a;
    void _b;
    void _c;
    void _d;
    void _e;
    void _f;

    if (to === 'svg') {
      // A workbook is drawn as images of its sheets — each whole on a page of
      // its own, as its window shows it — not as the pages it prints on. Laid
      // out in the faces the PDF would be, each family in its own, and with
      // the caller's layout options: given only the one registry, every run
      // of every family was measured in the same face.
      const faces = { registry, ...(registriesByFamily ? { registriesByFamily } : {}) };
      const laid = this.sheet
        ? layoutSheetImages(
            this.sheet,
            { ...faces, ...(exactFaces ? { exactFaces } : {}) },
            sheetOptions,
            { ...renderOptions, losses },
          )
        : layoutStyledDocument(typeset.body, {
            ...faces,
            ...withExactFaces(flowRenderOptions(typeset), exactFaces),
            ...renderOptions,
            losses,
          });
      const svg = writeSvg(laid);
      losses.push(...svg.losses);
      this.enforceStrict(options, losses);
      return { bytes: svg.bytes, losses };
    }

    const paginated = this.sheet ? projectSheetDoc(this.sheet, sheetOptions) : typeset;

    // Caller overrides spread over the document's own metadata.
    const info = paginated.info || callerInfo ? { ...paginated.info, ...callerInfo } : undefined;
    const attachments = [...(callerAttachments ?? [])];
    if (embedSource && options.pdfA?.startsWith('PDF/A-3')) {
      attachments.push({
        name: `source.${this.readerId}`,
        bytes: this.source,
        mimeType: SOURCE_MIME[this.readerId] ?? 'application/octet-stream',
        relationship: 'Source',
        description: 'Source document',
      });
    }

    const styled = {
      registry,
      ...(registriesByFamily ? { registriesByFamily } : {}),
      ...withExactFaces(flowRenderOptions(paginated), exactFaces),
      ...(info ? { info } : {}),
      ...(attachments.length > 0 ? { attachments } : {}),
      ...(signature ? { signaturePlaceholder: signature } : {}),
      ...renderOptions,
      losses,
    };
    // §7.6: encryption runs on this async path (WebCrypto); the plain branch
    // stays the byte-stable sync render.
    let pdf = styled.encrypt
      ? await renderStyledPdfEncrypted(paginated.body, styled)
      : renderStyledPdf(paginated.body, styled);
    if (signature) pdf = await signPdf(pdf, signature);
    this.enforceStrict(options, losses);
    return { bytes: pdf, losses };
  }

  /**
   * Resolve the font set for a layout/PDF conversion. Explicit `fonts`/`fontBytes`
   * win; otherwise the provider chain is asked, per family the document names
   * and per writing system, then an open substitute set is auto-downloaded (per
   * family the document names) when the chain gave no default faces. Any
   * substitution is appended to `losses`.
   *
   * @param options The convert options carrying the font preferences.
   * @param losses  The mutable loss list a substitution is appended to.
   * @param flow    The parsed document.
   * @returns The font bytes and, where the document needs them, the per-family
   *          registries and the faces a provider answered for a family by name.
   */
  private async resolveFonts(
    options: ReamConvertOptions,
    losses: Array<Loss>,
    flow: FlowDoc,
  ): Promise<{
    fonts: FontBytesByVariant;
    registriesByFamily?: StyledRenderOptions['registriesByFamily'];
    exactFaces?: ReadonlyMap<string, FontRegistry>;
  }> {
    const explicit =
      options.fonts ?? (options.fontBytes ? { regular: options.fontBytes } : undefined);
    if (explicit) return { fonts: explicit };

    // The faces a provider answered by name (an installed family) are kept when
    // the chain has no default faces: the automatic path draws the rest.
    let exactFaces: ReadonlyMap<string, FontRegistry> | undefined;
    if (options.fontProviders && options.fontProviders.length > 0) {
      const chained = await resolveFacesViaChain(options.fontProviders, flow, losses);
      if (chained.fonts) {
        return {
          fonts: chained.fonts,
          ...(chained.registriesByFamily ? { registriesByFamily: chained.registriesByFamily } : {}),
          ...(chained.exactFaces ? { exactFaces: chained.exactFaces } : {}),
        };
      }
      exactFaces = chained.exactFaces;
    }
    const exact = exactFaces ? { exactFaces } : {};

    // Auto-download an open substitute set, one per family the document names
    // (families-in-flow, so every format is served the same way — a deck whose
    // theme is Times and whose body is Calibri gets both).
    const fetchOpt = options.fontFetch ? { fetch: options.fontFetch } : {};
    const keys = options.fontFamily
      ? new Set<FamilyKey>([resolveFamilyKey(options.fontFamily)])
      : familiesInFlow(flow, exactFaces);
    const companions = companionsInFlow(flow, keys);
    if (keys.size <= 1 && companions.size === 0 && scriptsInFlow(flow).scripts.size === 0) {
      const family = keys.values().next().value;
      return {
        fonts: await fetchFontSet({ ...(family ? { family } : {}), ...fetchOpt }),
        ...exact,
      };
    }
    const registriesByFamily = new Map<SubstituteKey, FontRegistry>();
    let baseBytes: FontBytesByVariant | undefined;
    for (const key of keys) {
      const bytes = await fetchFontSet({ family: key, ...fetchOpt });
      registriesByFamily.set(key, FontRegistry.fromBytes(bytes));
      // The registry a run falls back to when its family is none of these.
      if (key === 'arimo' || !baseBytes) baseBytes = bytes;
    }
    await this.addCompanionFonts(registriesByFamily, companions, fetchOpt, losses);
    await this.addScriptFonts(registriesByFamily, flow, options, losses);
    return { fonts: baseBytes!, registriesByFamily, ...exact };
  }

  /**
   * Fetch the family each twin borrows the letters it lacks from: Caladea,
   * Cambria's twin, has no Cyrillic and no Greek, and without its companion a
   * Cambria run set every Russian or Kazakh letter in whichever face was loaded
   * first — a grotesque beside the roman around it.
   *
   * A companion that fails to arrive is a recorded loss, not a throw: its
   * letters still fall to another face on hand.
   *
   * @param into       The registry map the run resolver looks in.
   * @param companions The companion families the document's text needs.
   * @param fetchOpt   The injectable `fetch`, when the caller gave one.
   * @param losses     Where a companion that could not be fetched records itself.
   */
  private async addCompanionFonts(
    into: Map<SubstituteKey, FontRegistry>,
    companions: ReadonlySet<FamilyKey>,
    fetchOpt: { readonly fetch?: FetchLike },
    losses: Array<Loss>,
  ): Promise<void> {
    for (const family of companions) {
      if (into.has(family)) continue;
      try {
        into.set(family, FontRegistry.fromBytes(await fetchFontSet({ family, ...fetchOpt })));
      } catch {
        losses.push({
          feature: 'font',
          detail: `the ${family} face could not be fetched; the letters it draws for a substitute fall to another face`,
          severity: 'substituted',
        });
      }
    }
  }

  /**
   * Fetch one face per writing system the document holds text in — the curated
   * families are Latin, and Han, Kana, Hangul, Arabic, the scripts of India and
   * the geometric symbols are a notdef box in every one of them.
   *
   * Only the regular weight is fetched: Noto Sans SC is ten megabytes, and a
   * bold run in it is better stroked (see `SyntheticFace`) than downloaded four
   * times over. A face that fails to arrive is a recorded loss, not a throw —
   * the rest of the document still renders.
   *
   * @param into    The registry map the run resolver looks in.
   * @param flow    The parsed document.
   * @param options The convert options (for the injectable `fetch`).
   * @param losses  Where a face that could not be fetched records itself.
   */
  private async addScriptFonts(
    into: Map<SubstituteKey, FontRegistry>,
    flow: FlowDoc,
    options: ReamConvertOptions,
    losses: Array<Loss>,
  ): Promise<void> {
    const { scripts } = scriptsInFlow(flow);
    for (const script of scripts) {
      const bytes = await fetchScriptFont(script, options.fontFetch);
      if (!bytes) {
        losses.push({
          feature: 'font',
          detail: `no face could be fetched for the ${script} script; its text draws as boxes`,
          severity: 'substituted',
        });
        continue;
      }
      into.set(script, FontRegistry.fromBytes(bytes));
    }
  }

  /**
   * In strict mode, throw {@link ConversionLossError} for the first recorded loss.
   *
   * @param options The convert options (checked for `strict`).
   * @param losses  The losses accumulated so far.
   * @throws ConversionLossError when `options.strict` is set and `losses` is non-empty.
   */
  private enforceStrict(options: ReamConvertOptions, losses: ReadonlyArray<Loss>): void {
    if (options.strict && losses.length > 0) throw new ConversionLossError(losses[0]!);
  }
}
