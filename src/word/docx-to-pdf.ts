import type { BodyElement } from '@/core/document-model';
import type { FontBytesByVariant } from '@/core/font';
import type { FamilyKey, FetchLike } from '@/core/fonts';
import type { SignatureOptions, StyledRenderOptions } from '@/pdf';
import type { WordThemeFonts } from '@/word/theme-fonts';
import { FontRegistry } from '@/core/font';
import { companionOf, fetchFontSet, resolveFamilyKey } from '@/core/fonts';
import { parseThemeFonts } from '@/core/drawingml/theme-parser';
import { rFontsSlotFont, themeFontsForLanguages } from '@/word/theme-fonts';
import { parseFontTable, readFontTableEntries, wordTokenFaces } from '@/word/font-table';
import { wordBoxFaces, wordFontSubstitute } from '@/core/fonts/word-substitute';
import { parseSettings } from '@/word/settings-parser';
import { OpcPackage } from '@/core/opc';
import { tagMatches } from '@/core/opc/tag-scan';
import { flowRenderOptions } from '@/core/converter/project';
import { WORD_DEFAULT_FONT } from '@/core/style-cascade';
import { readDocx } from '@/word/docx-reader';
import { renderStyledPdf, renderStyledPdfEncrypted, signPdf } from '@/pdf';

const STYLES_PART = 'word/styles.xml';
const THEME_PART = 'word/theme/theme1.xml';
const SETTINGS_PART = 'word/settings.xml';
const MAIN_DOCUMENT_PART = 'word/document.xml';
const FONT_TABLE_PART = 'word/fontTable.xml';

// A `w:rFonts` start tag up to its `>` — sticky, and run through tagMatches:
// searched for as it is, a part of `<w:rFonts` with no `>` was read to its end
// from each of them.
const RFONTS_TAG = /<w:rFonts\b[^>]*/y;
// The ASCII slot's two attributes, outright and by theme slot, and the
// high-ANSI slot's, which Word sets the letters above ASCII in.
const SLOT_ATTRS = {
  ascii: [/\bw:ascii="([^"]+)"/, /\bw:asciiTheme="([^"]+)"/],
  hAnsi: [/\bw:hAnsi="([^"]+)"/, /\bw:hAnsiTheme="([^"]+)"/],
} as const;

/**
 * §17.3.2.26 — what a `w:rFonts` tag says of one slot, read as the run reader
 * reads it ({@link rFontsSlotFont}): `undefined` when the tag writes neither
 * attribute, else the typeface, or `''` for a theme font left empty.
 */
function tagSlotFont(
  tag: string,
  slot: keyof typeof SLOT_ATTRS,
  themeFonts: WordThemeFonts | undefined,
): string | undefined {
  const [literal, pointer] = SLOT_ATTRS[slot];
  const written = literal.exec(tag)?.[1];
  const pointed = pointer.exec(tag)?.[1];
  if (written === undefined && pointed === undefined) return undefined;
  return rFontsSlotFont(written, pointed, themeFonts) ?? '';
}

/**
 * Options for the `.docx` → PDF converters. Extends the low-level
 * {@link StyledRenderOptions} (minus the font `registry` and `styles`, which the
 * converter builds itself) with font supply, substitute-font hints and two
 * source-touching conveniences.
 */
export interface ConvertDocxOptions extends Omit<StyledRenderOptions, 'registry' | 'styles'> {
  /** A single regular-variant font as raw bytes. */
  readonly fontBytes?: Uint8Array;
  /** Explicit font bytes per variant (regular/bold/italic/bold-italic). */
  readonly fonts?: FontBytesByVariant;
  /**
   * Force a substitute font family for the auto-download path (e.g. `'serif'`).
   * Ignored when `fonts`/`fontBytes` are supplied.
   */
  readonly fontFamily?: string;
  /** Injectable `fetch` for the auto-download path (defaults to the global `fetch`). */
  readonly fontFetch?: FetchLike;
  /**
   * For PDF/A-3 only: embed the input `.docx` as an associated source file
   * (`/AFRelationship /Source`) so the archive carries its own source. Ignored
   * for other profiles (PDF/A-1/2 forbid arbitrary embedded files).
   */
  readonly embedSource?: boolean;
  /**
   * Digitally sign the output (ISO 32000 §12.8). Requires the async
   * {@link convertDocxToPdf} (signing uses WebCrypto); ignored by the sync converter.
   */
  readonly signature?: SignatureOptions;
}

/**
 * Synchronous one-shot conversion (requires `fonts`/`fontBytes`, no network).
 *
 * Internal since 1.0 — see the async variant above.
 */
export function convertDocxToPdfSync(docx: Uint8Array, options: ConvertDocxOptions): Uint8Array {
  const args = prepareDocxStyledRender(docx, options);
  return renderStyledPdf(args.body, args.styled);
}

// The shared docx → styled-render arguments (fonts, FlowDoc projection, info,
// PDF/A-3 source embedding): the sync converter renders them directly, the
// async path may route them through the encrypting renderer.
function prepareDocxStyledRender(
  docx: Uint8Array,
  options: ConvertDocxOptions,
): { body: ReadonlyArray<BodyElement>; styled: StyledRenderOptions } {
  const fonts: FontBytesByVariant | undefined =
    options.fonts ?? (options.fontBytes ? { regular: options.fontBytes } : undefined);
  if (!fonts) {
    throw new Error('convertDocxToPdfSync requires options.fonts or options.fontBytes');
  }
  const registry = FontRegistry.fromBytes(fonts);

  // All document-derived state now comes from the docx reader (ir-design §7).
  const { doc: flow } = readDocx(docx);

  const {
    fontBytes: _ignoreA,
    fonts: _ignoreB,
    info: callerInfo,
    embedSource,
    attachments: callerAttachments,
    signature: _ignoreSig,
    ...renderOptions
  } = options;
  void _ignoreA;
  void _ignoreB;
  void _ignoreSig;
  // Caller overrides spread over the document's own metadata.
  const info = flow.info || callerInfo ? { ...flow.info, ...callerInfo } : undefined;
  // PDF/A-3 only: optionally embed the input .docx as an associated source file.
  const attachments = [...(callerAttachments ?? [])];
  if (embedSource && options.pdfA?.startsWith('PDF/A-3')) {
    attachments.push({
      name: 'source.docx',
      bytes: docx,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      relationship: 'Source',
      description: 'Source Word document',
    });
  }
  return {
    body: flow.body,
    styled: {
      registry,
      ...flowRenderOptions(flow),
      ...(info ? { info } : {}),
      ...(attachments.length > 0 ? { attachments } : {}),
      ...renderOptions,
    },
  };
}

/**
 * The distinct curated font families the document references — the `w:ascii`
 * and `w:hAnsi` of `styles.xml` + `document.xml`, and the theme slots they point
 * at instead (§17.3.2.26) — always including the sans default `'arimo'` as a
 * fallback for unstyled runs / math / charts. The async path fetches one
 * substitute set per family so each run renders in the right one.
 *
 * Under `layoutProfile` `'word'`, a font neither the document nor Word has a
 * face for counts as the face Word substitutes for it, by the document's font
 * table (§17.8.3, see `wordSubstituteFont`), as the layout sets it.
 *
 * @param docx          The `.docx` bytes.
 * @param layoutProfile The profile the document will be laid out under.
 * @returns The resolved {@link FamilyKey} set; just the default when the package
 *   cannot be opened.
 */
export function detectDocxFamilyKeys(
  docx: Uint8Array,
  layoutProfile?: StyledRenderOptions['layoutProfile'],
): Set<FamilyKey> {
  const keys = new Set<FamilyKey>(['arimo']);
  let pkg: OpcPackage;
  try {
    pkg = OpcPackage.open(docx);
  } catch {
    return keys;
  }
  const substitute = layoutProfile === 'word' ? docxWordSubstitute(pkg) : undefined;
  const boxes = layoutProfile === 'word' ? docxWordSubstitute(pkg, wordBoxFaces) : undefined;
  const decoder = new TextDecoder('utf-8');
  const themeFonts = docxThemeFonts(pkg);
  for (const part of [STYLES_PART, MAIN_DOCUMENT_PART]) {
    const data = pkg.getPart(part);
    if (!data) continue;
    const xml = decoder.decode(data);
    for (const [tag] of tagMatches(xml, '<w:rFonts', true, RFONTS_TAG)) {
      for (const slot of ['ascii', 'hAnsi'] as const) {
        const name = tagSlotFont(tag, slot, themeFonts);
        if (name) keys.add(resolveFamilyKey(boxes?.(name) ?? substitute?.(name) ?? name));
      }
    }
  }
  return keys;
}

/**
 * §17.8.3 — the face Word sets each font name of the package in that neither
 * it nor Word has a face for ({@link wordFontSubstitute}), or draws its boxes
 * in ({@link wordBoxFaces}): the font table's entries, and the fonts the
 * package embeds as its own.
 */
function docxWordSubstitute(
  pkg: OpcPackage,
  bind: typeof wordFontSubstitute = wordFontSubstitute,
): ((name: string) => string | undefined) | undefined {
  try {
    const table = pkg.getPart(FONT_TABLE_PART);
    const embedded = new Set(
      table ? parseFontTable(table).map((entry) => entry.name.trim().toLowerCase()) : [],
    );
    return bind(readFontTableEntries(pkg), (name) => embedded.has(name));
  } catch {
    return undefined;
  }
}

/**
 * §20.1.4.1.16 — the theme's font scheme, for the slots `w:rFonts` points at,
 * each typeface picked by the document's languages as the reader picks it
 * (§17.15.1.88).
 */
function docxThemeFonts(pkg: OpcPackage): WordThemeFonts | undefined {
  const data = pkg.getPart(THEME_PART);
  if (!data) return undefined;
  try {
    const settings = pkg.getPart(SETTINGS_PART);
    return {
      ...themeFontsForLanguages(
        parseThemeFonts(data),
        settings ? parseSettings(settings).themeFontLang : undefined,
      ),
      tokenFaces: wordTokenFaces(pkg),
    };
  } catch {
    return undefined;
  }
}

/**
 * One-shot .docx → PDF (auto-downloads a substitute font set when the caller
 * supplies none; zero network with `fonts`/`fontBytes`).
 *
 * Internal since 1.0 — the public entries are `Ream.parse(bytes).convert('pdf')`
 * and `createConverter().convert(bytes)`, which goes the same way; the test
 * suite drives this directly.
 */
export async function convertDocxToPdf(
  docx: Uint8Array,
  options: ConvertDocxOptions = {},
): Promise<Uint8Array> {
  // A signature (SignatureOptions) is also a SignaturePlaceholder, so it doubles
  // as the render-time placeholder; the crypto runs afterwards on the result.
  const { signature } = options;
  const renderOptions: ConvertDocxOptions = signature
    ? { ...options, signaturePlaceholder: signature }
    : options;
  const pdf = await buildUnsignedDocxPdf(docx, renderOptions);
  return signature ? signPdf(pdf, signature) : pdf;
}

async function buildUnsignedDocxPdf(
  docx: Uint8Array,
  options: ConvertDocxOptions,
): Promise<Uint8Array> {
  const withFonts =
    (options.fonts ?? options.fontBytes)
      ? options
      : { ...options, ...(await resolveDocxAutoFonts(docx, options)) };
  // §7.6: encryption needs WebCrypto, so it lives on this async path — the
  // sync core would throw on it.
  if (withFonts.encrypt) {
    const args = prepareDocxStyledRender(docx, withFonts);
    return renderStyledPdfEncrypted(args.body, args.styled);
  }
  return convertDocxToPdfSync(docx, withFonts);
}

/**
 * Substitute-font auto-download for a `.docx` without caller-supplied fonts:
 * detect the families used and fetch an open set per family (a single-family
 * document takes the simple one-family path). `Ream` fetches by the parsed
 * document instead, for every format alike (see `familiesInFlow`).
 *
 * @param docx    The `.docx` bytes.
 * @param options Optional `fontFamily` override, injectable `fontFetch`, and
 *   the `layoutProfile` the document will be laid out under.
 * @returns The base font bytes plus, for a multi-family document, a per-family
 *   registry map so each run resolves to its own substitute.
 */
export async function resolveDocxAutoFonts(
  docx: Uint8Array,
  options: {
    readonly fontFamily?: string;
    readonly fontFetch?: FetchLike;
    readonly layoutProfile?: StyledRenderOptions['layoutProfile'];
  } = {},
): Promise<{
  fonts: FontBytesByVariant;
  registriesByFamily?: Map<FamilyKey, FontRegistry>;
}> {
  const fetchOpt = options.fontFetch ? { fetch: options.fontFetch } : {};
  const keys = options.fontFamily
    ? new Set<FamilyKey>([resolveFamilyKey(options.fontFamily)])
    : detectDocxFamilyKeys(docx, options.layoutProfile);
  // Under 'word' the layout sets text that names no font in Word's default
  // (see withWordDefaultFont), which the raw-XML scan cannot tell apart.
  if (!options.fontFamily && options.layoutProfile === 'word') {
    keys.add(resolveFamilyKey(WORD_DEFAULT_FONT));
  }

  const companions = detectDocxCompanions(docx, keys);

  // Single family (e.g. an all-sans document) → simple one-family path.
  if (keys.size <= 1 && companions.size === 0) {
    const family = keys.values().next().value;
    return { fonts: await fetchFontSet({ ...(family ? { family } : {}), ...fetchOpt }) };
  }

  // Multiple families → fetch a substitute set for each, resolve per run.
  const registriesByFamily = new Map<FamilyKey, FontRegistry>();
  let baseBytes: FontBytesByVariant | undefined;
  for (const key of keys) {
    const bytes = await fetchFontSet({ family: key, ...fetchOpt });
    registriesByFamily.set(key, FontRegistry.fromBytes(bytes));
    if (key === 'arimo' || !baseBytes) baseBytes = bytes;
  }
  // …and the family each twin borrows what it lacks from, best effort: its
  // letters still fall to another face when it cannot be fetched.
  for (const family of companions) {
    if (registriesByFamily.has(family)) continue;
    try {
      registriesByFamily.set(
        family,
        FontRegistry.fromBytes(await fetchFontSet({ family, ...fetchOpt })),
      );
    } catch {
      // The run resolver falls back to the families it has.
    }
  }
  return { fonts: baseBytes!, registriesByFamily };
}

/**
 * The companions a `.docx`'s substitutes need (see `companionOf`): those whose
 * blocks the document's text holds a character of — a Cambria document in
 * Russian needs Noto Serif for its letters, one in English does not.
 *
 * @param docx     The `.docx` bytes.
 * @param families The substitute families it names.
 * @returns The companion families to fetch.
 */
function detectDocxCompanions(docx: Uint8Array, families: ReadonlySet<FamilyKey>): Set<FamilyKey> {
  const wanted = [...families].flatMap((key) => {
    const companion = companionOf(key);
    return companion ? [companion] : [];
  });
  const out = new Set<FamilyKey>();
  if (wanted.length === 0) return out;
  let xml: string;
  try {
    const main = OpcPackage.open(docx).getPart(MAIN_DOCUMENT_PART);
    if (!main) return out;
    xml = new TextDecoder('utf-8').decode(main);
  } catch {
    return out;
  }
  for (const c of wanted) {
    for (const ch of xml) {
      const cp = ch.codePointAt(0)!;
      if (c.ranges.some(([lo, hi]) => cp >= lo && cp <= hi)) {
        out.add(c.family);
        break;
      }
    }
  }
  return out;
}

/**
 * Best-effort detection of the document's primary font family, used to choose a
 * substitute for auto-download. Prefers the document defaults' font — spelled
 * out or pointed at in the theme — then falls back to the most frequent run
 * font. A cheap regex over the XML: no need to fully parse for this hint.
 *
 * @param docx The `.docx` bytes.
 * @returns The detected family name, or `undefined` when none is found.
 */
export function detectDocxFontFamily(docx: Uint8Array): string | undefined {
  let pkg: OpcPackage;
  try {
    pkg = OpcPackage.open(docx);
  } catch {
    return undefined;
  }
  const decoder = new TextDecoder('utf-8');
  const themeFonts = docxThemeFonts(pkg);
  const styles = pkg.getPart(STYLES_PART);
  if (styles) {
    const xml = decoder.decode(styles);
    // The first such `w:rFonts` past `<w:docDefaults>`, as
    // `/<w:docDefaults>[\s\S]*?<w:rFonts…/` finds it: a later docDefaults
    // could only find one later still.
    const at = xml.indexOf('<w:docDefaults>');
    if (at >= 0) {
      for (const [tag] of tagMatches(xml, '<w:rFonts', true, RFONTS_TAG, at + 15)) {
        const from = tagSlotFont(tag, 'ascii', themeFonts);
        if (from === undefined) continue;
        if (from !== '') return from;
        break;
      }
    }
  }
  const main = pkg.getPart(MAIN_DOCUMENT_PART);
  if (main) {
    const xml = decoder.decode(main);
    const counts = new Map<string, number>();
    for (const [tag] of tagMatches(xml, '<w:rFonts', true, RFONTS_TAG)) {
      const name = tagSlotFont(tag, 'ascii', themeFonts);
      if (!name) continue;
      counts.set(name, (counts.get(name) ?? 0) + 1);
    }
    let best: string | undefined;
    let bestCount = 0;
    for (const [name, count] of counts) {
      if (count > bestCount) {
        best = name;
        bestCount = count;
      }
    }
    return best;
  }
  return undefined;
}
