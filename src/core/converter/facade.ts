// Conversion facade (ir-design §7): the registry-driven entry point that
// composes readers → layout → writers, one call from bytes to bytes. What is
// laid out, PDF and SVG, is Ream's to lay out; the flowed targets and the grid
// go from their reader to their writer here.
//
// The async boundary lives HERE (font fetching); readers/writers stay sync.

import type { SourceDoc } from '@/core/converter/readers';
import type { FontProvider } from '@/core/fonts/provider';
import type { Loss, LossReport } from '@/core/ir';
import type { DocumentReader, ReadResult } from '@/core/ir/adapters';
import type { FlowDoc } from '@/core/ir/flow';
import type { ProjectSheetOptions } from '@/excel/sheet-to-flow';
import type { ConvertDocxOptions } from '@/word/docx-to-pdf';
import { DEFAULT_READERS, toFlowDoc } from '@/core/converter/readers';
import { Ream } from '@/core/converter/ream';
import { isEncryptedPackage, openPackage } from '@/core/crypto/offcrypto';
import { lockLosses } from '@/core/converter/lock-loss';
import { ConversionLossError } from '@/core/ir';
import { writeXlsx } from '@/excel/xlsx-writer';
import { writeHtml } from '@/html/html-writer';
import { writeMarkdown } from '@/markdown/markdown-writer';
import { writeDocx } from '@/word/docx-writer';

export { DEFAULT_READERS, toFlowDoc } from '@/core/converter/readers';
export type { SourceDoc } from '@/core/converter/readers';

/** Options for a {@link Converter.convert} call (extends the docx PDF options). */
export interface ConvertOptions extends ConvertDocxOptions {
  /**
   * Target: 'pdf' (default), 'svg' (page-stack preview), 'html'/'md'/'docx'
   * (flowed), or 'xlsx' (the native grid writer — spreadsheet input only).
   */
  readonly to?: 'pdf' | 'svg' | 'html' | 'md' | 'docx' | 'xlsx';
  /**
   * Strict mode (handoff v1 §5): throw ConversionLossError on the first
   * recorded loss instead of returning it in the report.
   */
  readonly strict?: boolean;
  /**
   * The password an encrypted source is opened with: a PDF's (the user's or the
   * owner's, ISO 32000 §7.6) or an Office document's (MS-OFFCRYPTO). A wrong one, or
   * none where one is needed, throws `WrongPasswordError`. It opens the source and
   * nothing else: the output is not encrypted, and a loss or an error never holds it.
   */
  readonly password?: string;
  /**
   * E-SHEET W9 — reference date for conditional-format `timePeriod` rules and
   * TODAY()/NOW() in `expression` rules (spreadsheet input), for the date and the
   * time (UTC) in a sheet's header or footer, and for a date of a .ppt that follows
   * the day it is opened. An explicit input, never the wall clock; omitted ⇒ those
   * rules no-op, those dates are left out, and both are reported.
   */
  readonly now?: Date;
  /**
   * §18.3.1.34 `&F` — the workbook's file name, for a spreadsheet whose header
   * or footer prints it. Absent, the code is dropped and reported.
   */
  readonly fileName?: string;
  /**
   * Font resolution chain (ir-design §8), for the PDF and SVG targets. When set
   * (and neither `fonts` nor `fontBytes` is), the converter asks these
   * providers as `Ream.convert` does: for the document's default faces, then
   * for each family the document names but does not embed, then for the
   * companion a remote substitute borrows letters from, then for each writing
   * system its text holds. A face a remote or local provider gives is reported
   * as a 'substituted' loss.
   *
   * When no provider answers the default faces, they are fetched as they are
   * without a chain, and the faces answered by name still draw their families.
   */
  readonly fontProviders?: ReadonlyArray<FontProvider>;
}

/** The output of a conversion: the encoded bytes and the accumulated losses. */
export interface ConvertResult {
  /** The encoded output bytes (PDF / SVG / HTML / DOCX / XLSX). */
  readonly bytes: Uint8Array;
  /** Every {@link Loss} recorded while reading the source and writing the target. */
  readonly losses: LossReport;
}

function readToFlow(
  read: ReadResult<SourceDoc>,
  options: ProjectSheetOptions = {},
  placesNothing = false,
): ReadResult<FlowDoc> {
  // A medium that places nothing reads a source kept as a page for marks it
  // drops anyway as the document it is without them (see ReadResult.flowing).
  const { doc, losses } = (placesNothing ? read.flowing?.() : undefined) ?? read;
  // A workbook loses more on the way to its pages than its reader could tell.
  const projected: Array<Loss> = [];
  return {
    doc: toFlowDoc(doc, { ...options, losses: projected }),
    losses: [...losses, ...projected],
  };
}

/** A registry-driven converter: readers → layout → writers (ir-design §7). */
export interface Converter {
  /** The registered readers, in sniffing order. */
  readonly readers: ReadonlyArray<DocumentReader<SourceDoc>>;
  /**
   * Detect the input format by reader sniffing; undefined when unknown, and for an
   * encrypted `.docx`, `.xlsx` or `.pptx`, whose format shows once it is opened
   * (`isEncryptedPackage` tells one).
   */
  detect: (bytes: Uint8Array) => DocumentReader<SourceDoc> | undefined;
  /**
   * Read the bytes and convert them to the requested target (default `'pdf'`).
   * Rejects with `WrongPasswordError` where the source is encrypted and
   * {@link ConvertOptions.password} does not open it.
   */
  convert: (bytes: Uint8Array, options?: ConvertOptions) => Promise<ConvertResult>;
}

/** Options for {@link createConverter}. */
export interface CreateConverterOptions {
  /** Override / extend the reader registry (defaults to {@link DEFAULT_READERS}). */
  readonly readers?: ReadonlyArray<DocumentReader<SourceDoc>>;
}

/**
 * Build a {@link Converter} over a reader registry. The async boundary (font
 * fetching) lives here; readers and writers stay synchronous.
 *
 * @param opts Optional reader-registry override.
 * @returns A converter exposing `readers`, `detect` and `convert`.
 */
export function createConverter(opts: CreateConverterOptions = {}): Converter {
  const readers = opts.readers ?? DEFAULT_READERS;

  const detect = (bytes: Uint8Array): DocumentReader<SourceDoc> | undefined =>
    readers.find((r) => r.sniff(bytes));

  const convert = async (
    bytes: Uint8Array,
    options: ConvertOptions = {},
  ): Promise<ConvertResult> => {
    const { to = 'pdf', strict = false, fontProviders, password, ...rest } = options;
    const known = (source: Uint8Array): DocumentReader<SourceDoc> => {
      const reader = detect(source);
      if (reader) return reader;
      throw new Error('Unrecognized input format (no registered reader sniffs these bytes)');
    };
    let wasLocked = false;
    const read = (): ReadResult<SourceDoc> => {
      const opened = openPackage(bytes, password);
      wasLocked = opened.wasLocked;
      return known(opened.bytes).read(opened.bytes, {
        ...(password !== undefined ? { password } : {}),
        ...(rest.now ? { now: rest.now } : {}),
      });
    };
    const losses: Array<Loss> = [];
    if (to === 'docx') {
      // FlowDoc → docx writer directly: re-serialization, zero I/O.
      const { doc: flow, losses: readLosses } = readToFlow(
        read(),
        rest.now ? { now: rest.now } : undefined,
      );
      losses.push(...readLosses);
      const out = writeDocx(flow);
      losses.push(...out.losses, ...lockLosses(wasLocked));
      if (strict && losses.length > 0) throw new ConversionLossError(losses[0]!);
      return { bytes: out.bytes, losses };
    }

    if (to === 'html') {
      // FlowDoc → html writer directly: no layout and no fonts — zero I/O. A
      // workbook is projected for the screen, as Ream.convert does.
      const { doc: flow, losses: readLosses } = readToFlow(read(), {
        ...(rest.now ? { now: rest.now } : {}),
        screen: true,
      });
      losses.push(...readLosses);
      const html = writeHtml(flow);
      losses.push(...html.losses);
      if (strict && losses.length > 0) throw new ConversionLossError(losses[0]!);
      return { bytes: html.bytes, losses };
    }

    if (to === 'md') {
      // FlowDoc → markdown writer directly: the same flow medium as html,
      // narrower — structure kept, geometry dropped and reported.
      const { doc: flow, losses: readLosses } = readToFlow(
        read(),
        // Each cell's text in its own column: markdown has no widths for it to
        // run on over (ProjectSheetOptions.spill).
        { ...(rest.now ? { now: rest.now } : {}), spill: false },
        true,
      );
      losses.push(...readLosses);
      const markdown = writeMarkdown(flow);
      losses.push(...markdown.losses);
      if (strict && losses.length > 0) throw new ConversionLossError(losses[0]!);
      return { bytes: markdown.bytes, losses };
    }

    if (to === 'xlsx') {
      // SheetDoc → xlsx writer directly (E-SHEET SD1): the writer needs the
      // native grid, so a flow source (docx) cannot target xlsx. Zero I/O.
      const { doc, losses: readLosses } = read();
      losses.push(...readLosses);
      if (doc.kind !== 'sheet') {
        throw new Error("to: 'xlsx' requires a spreadsheet input; a flow document has no grid");
      }
      const out = writeXlsx(doc);
      losses.push(...out.losses, ...lockLosses(wasLocked));
      if (strict && losses.length > 0) throw new ConversionLossError(losses[0]!);
      return { bytes: out.bytes, losses };
    }

    // The page targets are laid out, and that way there is one: Ream's. The
    // facade had its own to PDF, which read whatever was no workbook as a .docx:
    // a deck came out as a blank page, a .doc, a .ppt and a PDF threw, and no
    // loss of any reader was told. Ream opens an encrypted document too, which
    // takes a second or more and is not to be done twice.
    if (!isEncryptedPackage(bytes)) known(bytes);
    const { losses: sink, ...laidOut } = rest;
    const laid = await Ream.parse(bytes, {
      readers,
      ...(password !== undefined ? { password } : {}),
    }).convertWithReport(to, {
      ...laidOut,
      ...(fontProviders ? { fontProviders } : {}),
    });
    sink?.push(...laid.losses);
    if (strict && laid.losses.length > 0) throw new ConversionLossError(laid.losses[0]!);
    return laid;
  };

  return { readers, detect, convert };
}
