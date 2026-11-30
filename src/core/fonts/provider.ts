// FontProvider chain (ir-design §8, handoff v1 §6) — font resolution as an
// adapter pipeline. A request (family, bold, italic) walks the providers; the
// first byte-level answer wins. Everything below an exact caller/embedded hit
// is a substitution the conversion reports as a Loss (severity 'substituted').
//
// The caller orders the chain (`fontProviders`); the document's own embedded
// fonts are used before any of it. `Ream.convert` asks it for the faces with
// no family (the document default), then for each family the document names,
// then for each writing system its text holds. The 'metrics' answer kind
// (canvas-metrics measuring without bytes) is declared per the design but
// intentionally unimplemented — it is the experimental stage and lands behind
// a flag once the chain is stable.

import type { FamilyKey, FetchLike, ScriptKey } from '@/core/fonts/remote-fonts';
import type { FontBytesByVariant, FontRegistry, FontVariant } from '@/core/font';

import { pickVariant } from '@/core/font';
import {
  fetchFontSet,
  fetchScriptFont,
  isFamilyKey,
  resolveFamilyKey,
} from '@/core/fonts/remote-fonts';

/** A font resolution request: the wanted family and style. */
export interface FontRequest {
  /**
   * Family name as the document references it (e.g. "Times New Roman").
   * Absent, the request is for the document's default faces, or for a
   * writing system (`script`).
   */
  readonly family?: string;
  /**
   * A writing system the document's text holds and the Latin substitutes
   * cannot draw (Japanese, Arabic, Devanagari…): the request is for the face
   * that draws it, regular only. Set without a `family`.
   */
  readonly script?: ScriptKey;
  /** Whether a bold face is wanted. */
  readonly bold: boolean;
  /** Whether an italic face is wanted. */
  readonly italic: boolean;
}

/** A provider's answer: resolved bytes, or `none` to fall through to the next provider. */
export type FontAnswer =
  | {
      readonly kind: 'bytes';
      readonly bytes: Uint8Array;
      /** Face the bytes actually are (for substitution reporting). */
      readonly faceName: string;
      /** Which provider answered (chain bookkeeping). */
      readonly providerId: string;
    }
  | { readonly kind: 'none' };

/** The shared `none` answer — a provider that cannot satisfy a request. */
export const NO_FONT: FontAnswer = { kind: 'none' };

/** One stage in the font-resolution chain (ir-design §8). */
export interface FontProvider {
  /** Provider id: `'embedded'` | `'caller'` | `'local'` | `'remote'` | a custom id. */
  readonly id: string;
  /** Resolve a request to bytes, or {@link NO_FONT} to defer to the next provider. */
  resolve: (req: FontRequest) => Promise<FontAnswer>;
}

/** First byte-level answer wins; 'none' falls through to the next provider. */
export function chainProviders(providers: ReadonlyArray<FontProvider>): FontProvider {
  return {
    id: 'chain',
    resolve: async (req) => {
      for (const p of providers) {
        const answer = await p.resolve(req);
        if (answer.kind !== 'none') return answer;
      }
      return NO_FONT;
    },
  };
}

function variantFor(req: FontRequest): FontVariant {
  if (req.bold && req.italic) return 'boldItalic';
  if (req.bold) return 'bold';
  if (req.italic) return 'italic';
  return 'regular';
}

/**
 * Caller-supplied bytes — answers every request, whatever family or writing
 * system it names (the caller chose these fonts deliberately), so no provider
 * after it in a chain is ever asked. Falls back through bold/italic → regular
 * like the registry.
 */
export function callerFontProvider(fonts: FontBytesByVariant): FontProvider {
  return {
    id: 'caller',
    resolve: (req) => {
      const v = variantFor(req);
      const picked = pickVariant((x) => fonts[x] !== undefined, req.bold, req.italic) ?? 'regular';
      const bytes = fonts[picked] ?? fonts.regular;
      return Promise.resolve({
        kind: 'bytes',
        bytes,
        faceName: `caller:${v}`,
        providerId: 'caller',
      });
    },
  };
}

/**
 * Fonts embedded in the source document itself (docx fontTable), keyed by the
 * normalized family name — an exact-name match, never a substitution.
 */
export function embeddedDocFontProvider(embedded: ReadonlyMap<string, FontRegistry>): FontProvider {
  return {
    id: 'embedded',
    resolve: (req) => {
      const name = req.family?.trim().toLowerCase();
      const registry = name ? embedded.get(name) : undefined;
      if (!registry) return Promise.resolve(NO_FONT);
      const { parsed } = registry.resolveByStyle(req.bold, req.italic);
      return Promise.resolve({
        kind: 'bytes',
        bytes: parsed.raw,
        faceName: req.family!,
        providerId: 'embedded',
      });
    },
  };
}

/**
 * Open CDN substitutes (Arimo / Tinos / Cousine / Carlito / Caladea — the
 * LibreOffice metric-compatible mapping), and the Noto face of a writing
 * system they cannot draw.
 * Always answers a family request; the chain reports it as a substitution. A
 * family that is a curated key itself (`'notoserif'`) is that substitute. A
 * `script` request is answered with that writing system's regular face, or
 * {@link NO_FONT} when it cannot be downloaded.
 *
 * A family's set is shared by every request for it, those made while the
 * download is in flight included, and a whole set is downloaded once per
 * provider. A set whose regular face cannot be downloaded rejects `resolve`
 * with {@link fetchFontSet}'s error rather than answering {@link NO_FONT}: this
 * is the chain's last resort, and a chain that answers none sends the
 * conversion to the auto-download path, which records no substitution. The
 * failed set is not kept, so the next request asks the network again.
 *
 * Nor is a set kept that came without a bold or italic face. The requests that
 * waited on it fall back to the faces it has, and the next request assembles
 * the set anew: a face the network lost is asked for again, and one the CDN
 * answered with an HTTP error is not, since the download cache beneath
 * {@link fetchFontSet} remembers it as missing.
 *
 * @param options An injectable `fetch` (defaults to the global one).
 * @returns The `'remote'` provider.
 */
export function remoteFontProvider(options: { readonly fetch?: FetchLike } = {}): FontProvider {
  const cache = new Map<FamilyKey, Promise<FontBytesByVariant>>();
  return {
    id: 'remote',
    resolve: async (req) => {
      if (req.family === undefined && req.script !== undefined) {
        // One face, kept by the download cache beneath: a script face that did
        // not come is asked for again on the next request.
        const face = await fetchScriptFont(req.script, options.fetch);
        if (!face) return NO_FONT;
        return { kind: 'bytes', bytes: face.regular, faceName: req.script, providerId: 'remote' };
      }
      const family = isFamilyKey(req.family) ? req.family : resolveFamilyKey(req.family ?? '');
      let set = cache.get(family);
      if (!set) {
        set = fetchFontSet({ family, ...(options.fetch ? { fetch: options.fetch } : {}) });
        cache.set(family, set);
      }
      let fonts: FontBytesByVariant;
      try {
        fonts = await set;
      } catch (error) {
        // The regular face never came: offline, an HTTP error, a dropped
        // connection. Kept, the failed set answered every later request for the
        // family with the same error and never asked again, for as long as the
        // provider lived, and a server builds its chain once. So it is
        // forgotten, unless a newer download already stands in its place.
        if (cache.get(family) === set) cache.delete(family);
        throw error;
      }
      // A bold or italic face that did not come is just missing from the set,
      // whether the network lost it or the CDN never had it. Kept, the set
      // answered every later request for that face with another, for as long as
      // the provider lived. So it is forgotten too, unless a newer download
      // already stands in its place. The next request assembles the set anew
      // from the download cache, which asks the network again only for a lost
      // face: one the CDN answered with an error, it remembers as missing.
      const partial =
        fonts.bold === undefined || fonts.italic === undefined || fonts.boldItalic === undefined;
      if (partial && cache.get(family) === set) cache.delete(family);
      // The shared cascade restores boldItalic→bold/italic degradation here —
      // fetchFontSet is best-effort, so a face can legitimately be missing.
      const picked = pickVariant((x) => fonts[x] !== undefined, req.bold, req.italic) ?? 'regular';
      const bytes = fonts[picked] ?? fonts.regular;
      return { kind: 'bytes', bytes, faceName: family, providerId: 'remote' };
    },
  };
}

// ---------------------------------------------------------------------------
// Local Font Access (Chromium): real system-font bytes, with the OS/2 fsType
// licensing gate. https://wicg.github.io/local-font-access/
// ---------------------------------------------------------------------------

interface LocalFontData {
  readonly family: string;
  readonly fullName: string;
  readonly style: string;
  blob: () => Promise<{ arrayBuffer: () => Promise<ArrayBuffer> }>;
}

type QueryLocalFonts = (options?: {
  readonly postscriptNames?: ReadonlyArray<string>;
}) => Promise<ReadonlyArray<LocalFontData>>;

/**
 * OS/2 fsType embedding permissions (OpenType §OS/2). Returns undefined when
 * the table is absent/corrupt. The licensing nibble: 0 = installable,
 * 2 = RESTRICTED (no embedding), 4 = preview & print, 8 = editable.
 */
export function readOs2FsType(bytes: Uint8Array): number | undefined {
  if (bytes.length < 12) return undefined;
  const u16 = (o: number): number => (bytes[o]! << 8) | bytes[o + 1]!;
  const u32 = (o: number): number => u16(o) * 0x10000 + u16(o + 2);
  const numTables = u16(4);
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16;
    if (rec + 16 > bytes.length) return undefined;
    const tag = String.fromCharCode(bytes[rec]!, bytes[rec + 1]!, bytes[rec + 2]!, bytes[rec + 3]!);
    if (tag !== 'OS/2') continue;
    const offset = u32(rec + 8);
    if (offset + 10 > bytes.length) return undefined;
    return u16(offset + 8);
  }
  return undefined;
}

/** True when the fsType licensing nibble forbids embedding entirely. */
export function isEmbeddingRestricted(fsType: number | undefined): boolean {
  if (fsType === undefined) return false; // absent table ⇒ installable default
  return (fsType & 0x000f) === 0x0002;
}

/**
 * System fonts via the Local Font Access API (Chromium 103+, permission
 * prompt). OPT-IN by design: never wired in implicitly. Answers only a request
 * that names a family, with the installed face of that exact name. Returns
 * 'none' when the API is unavailable (Node, Safari, Firefox), the request names
 * no family (the document default, a writing system), the family is not
 * installed, or the face's OS/2 fsType marks embedding as restricted —
 * embedding a restricted font into a PDF would violate its license, so the
 * chain falls through to a substitute instead.
 */
export function localFontProvider(): FontProvider {
  const query = (globalThis as { queryLocalFonts?: QueryLocalFonts }).queryLocalFonts;
  return {
    id: 'local',
    resolve: async (req) => {
      if (!query || !req.family) return NO_FONT;
      let faces: ReadonlyArray<LocalFontData>;
      try {
        faces = await query();
      } catch {
        return NO_FONT; // permission denied / API error → substitute
      }
      const family = req.family.trim().toLowerCase();
      const wantBold = req.bold;
      const wantItalic = req.italic;
      const candidates = faces.filter((f) => f.family.trim().toLowerCase() === family);
      if (candidates.length === 0) return NO_FONT;
      const styleMatches = (f: LocalFontData): boolean => {
        const s = f.style.toLowerCase();
        return (
          s.includes('bold') === wantBold &&
          (s.includes('italic') || s.includes('oblique')) === wantItalic
        );
      };
      const face = candidates.find(styleMatches) ?? candidates[0]!;
      try {
        const blob = await face.blob();
        const bytes = new Uint8Array(await blob.arrayBuffer());
        if (isEmbeddingRestricted(readOs2FsType(bytes))) return NO_FONT;
        return { kind: 'bytes', bytes, faceName: face.fullName, providerId: 'local' };
      } catch {
        return NO_FONT;
      }
    },
  };
}
