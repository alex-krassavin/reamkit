import { readFileSync } from 'node:fs';

import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import { buildXls, fontRec, labelSstRec, xfRec } from './fixtures/build-xls';
import type { ConvertOptions } from '@/core/converter/facade';
import type { FontAnswer, FontProvider } from '@/core/fonts/provider';
import type { FetchLike } from '@/core/fonts/remote-fonts';
import type { Loss } from '@/core/ir';
import { Ream } from '@/index';
import { ConversionLossError } from '@/core/ir';
import { createConverter } from '@/core/converter/facade';
import {
  NO_FONT,
  callerFontProvider,
  chainProviders,
  isEmbeddingRestricted,
  localFontProvider,
  readOs2FsType,
  remoteFontProvider,
} from '@/core/fonts/provider';
import { clearFontCache } from '@/core/fonts/remote-fonts';
import { FontRegistry } from '@/core/font';
import { resolveFacesViaChain } from '@/core/fonts/chain-faces';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';

const ROBOTO = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
const ROBOTO_BOLD = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf'));

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));
const ARIMO = font('Arimo-Regular');
const CALADEA = font('Caladea-subset');
const NOTO_SERIF = font('NotoSerif-subset');
const NOTO_JP = font('NotoSansJP-subset');
// The CDN, from disk, recording the file each request asks for: Tinos is
// served as Roboto, to tell it apart from Arimo in the PDF; Caladea, Noto
// Serif and Noto Sans JP as their cut-down copies; every other face as Arimo.
const cdn =
  (asked: Array<string>): FetchLike =>
  (url) => {
    asked.push(url.split('/').pop() ?? url);
    const bytes = url.includes('/tinos/')
      ? ROBOTO
      : url.includes('/caladea/')
        ? CALADEA
        : url.includes('/noto-serif/')
          ? NOTO_SERIF
          : url.includes('/noto-sans-jp/')
            ? NOTO_JP
            : ARIMO;
    return Promise.resolve({
      ok: true,
      arrayBuffer: () => Promise.resolve(bytes.slice().buffer),
    });
  };
/** A paragraph of one run in a named family. */
const runIn = (family: string, text: string): string =>
  `<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/></w:rPr>` +
  `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** The face the first page draws `text` in, as the PDF names it. */
const faceOf = (pdf: Uint8Array, text: string): string | undefined => {
  const file = PdfFile.parse(pdf);
  return extractPageText(file, file.pages()[0]!).find((run) => run.text.includes(text))?.fontName;
};
const details = (losses: ReadonlyArray<{ readonly detail?: string }>): Array<string> =>
  losses.map((l) => l.detail ?? '');
/**
 * Local Font Access, stubbed: the machine has Roboto Regular, and every query
 * is counted in `queries`.
 */
const stubInstalledRoboto = (queries: Array<unknown>): void => {
  vi.stubGlobal('queryLocalFonts', (options?: unknown) => {
    queries.push(options);
    return Promise.resolve([
      {
        family: 'Roboto',
        fullName: 'Roboto Regular',
        style: 'Regular',
        blob: () => Promise.resolve({ arrayBuffer: () => Promise.resolve(ROBOTO.slice().buffer) }),
      },
    ]);
  });
};

describe('chainProviders', () => {
  it('first byte answer wins; none falls through', async () => {
    const never = { id: 'never', resolve: () => Promise.resolve(NO_FONT) };
    const always = callerFontProvider({ regular: ROBOTO });
    const chain = chainProviders([never, always]);
    const a = await chain.resolve({ bold: false, italic: false });
    expect(a.kind).toBe('bytes');
    if (a.kind !== 'bytes') throw new Error('unreachable');
    expect(a.providerId).toBe('caller');
  });

  it('empty chain answers none', async () => {
    const a = await chainProviders([]).resolve({ bold: false, italic: false });
    expect(a.kind).toBe('none');
  });
});

describe('callerFontProvider', () => {
  it('picks the variant and falls back to regular', async () => {
    const p = callerFontProvider({ regular: ROBOTO, bold: ROBOTO_BOLD });
    const bold = await p.resolve({ bold: true, italic: false });
    const italic = await p.resolve({ bold: false, italic: true });
    if (bold.kind !== 'bytes' || italic.kind !== 'bytes') throw new Error('unreachable');
    expect(bold.bytes).toBe(ROBOTO_BOLD);
    expect(italic.bytes).toBe(ROBOTO); // no italic supplied → regular
  });
});

describe('OS/2 fsType licensing gate', () => {
  it('reads fsType from a real font (Roboto is installable: 0 or preview/editable)', () => {
    const fsType = readOs2FsType(ROBOTO);
    expect(fsType).toBeDefined();
    expect(isEmbeddingRestricted(fsType)).toBe(false);
  });

  it('flags a restricted-licensing font', () => {
    // Synthetic sfnt: one OS/2 table whose fsType (offset+8) = 0x0002.
    const table = new Uint8Array(12);
    table[8] = 0x00;
    table[9] = 0x02;
    const header = new Uint8Array(12 + 16 + table.length);
    header[4] = 0; // numTables hi
    header[5] = 1; // numTables lo
    header.set(new TextEncoder().encode('OS/2'), 12);
    const offset = 12 + 16;
    header[12 + 8] = 0;
    header[12 + 9] = 0;
    header[12 + 10] = (offset >> 8) & 0xff;
    header[12 + 11] = offset & 0xff;
    header.set(table, offset);
    expect(readOs2FsType(header)).toBe(2);
    expect(isEmbeddingRestricted(2)).toBe(true);
    expect(isEmbeddingRestricted(0)).toBe(false);
    expect(isEmbeddingRestricted(4)).toBe(false); // preview & print → allowed (subset)
    expect(isEmbeddingRestricted(8)).toBe(false); // editable → allowed
    expect(isEmbeddingRestricted(undefined)).toBe(false);
  });
});

describe('remoteFontProvider fallback cascade', () => {
  it('degrades boldItalic to bold when the CDN set is partial (A4 fix)', async () => {
    // fetchFontSet is best-effort: italic faces fail here, bold succeeds.
    const fakeFetch = (url: string) => {
      if (url.includes('Italic')) {
        return Promise.resolve({
          ok: false,
          status: 404,
          arrayBuffer: () => Promise.resolve(new ArrayBuffer(0)),
        });
      }
      const bytes = url.includes('Bold') ? ROBOTO_BOLD : ROBOTO;
      return Promise.resolve({
        ok: true,
        status: 200,
        arrayBuffer: () => Promise.resolve(bytes.buffer.slice(0)),
      });
    };
    const p = remoteFontProvider({ fetch: fakeFetch });
    const a = await p.resolve({ bold: true, italic: true });
    if (a.kind !== 'bytes') throw new Error('unreachable');
    // Pre-fix this fell straight through to regular.
    expect(Buffer.from(a.bytes).equals(Buffer.from(ROBOTO_BOLD))).toBe(true);
  });
});

describe('remoteFontProvider, after a set the network lost', () => {
  // Serves the Roboto fixtures, except that the first `lost` requests reject,
  // as fetch does offline or when a DNS lookup fails. Records every URL asked.
  const flakyFetch = (urls: Array<string>, lost: number) => (url: string) => {
    urls.push(url);
    if (urls.length <= lost) return Promise.reject(new TypeError('fetch failed'));
    const bytes = url.includes('Bold') ? ROBOTO_BOLD : ROBOTO;
    return Promise.resolve({ ok: true, arrayBuffer: () => Promise.resolve(bytes.buffer.slice(0)) });
  };

  it('asks again on the next request, not answering it with the same error for good', async () => {
    clearFontCache();
    const urls: Array<string> = [];
    // One provider for the life of the process, as a server builds its chain.
    const provider = remoteFontProvider({ fetch: flakyFetch(urls, 1) });
    const regular = { family: 'Arial', bold: false, italic: false };
    // The regular face is the one a set cannot do without, so the loss is thrown.
    await expect(provider.resolve(regular)).rejects.toThrow(
      /Failed to download font from .*Arimo_400Regular\.ttf/,
    );
    const a = await provider.resolve(regular);
    if (a.kind !== 'bytes') throw new Error('unreachable');
    expect(Buffer.from(a.bytes).equals(Buffer.from(ROBOTO))).toBe(true);
    expect(urls.filter((u) => u.endsWith('Arimo_400Regular.ttf'))).toHaveLength(2);
  });

  it('is one download for the requests made while it is in flight, lost or not', async () => {
    clearFontCache();
    const urls: Array<string> = [];
    const provider = remoteFontProvider({ fetch: flakyFetch(urls, 1) });
    // The four faces a conversion asks the chain for at once.
    const four = () =>
      Promise.allSettled(
        [false, true].flatMap((bold) =>
          [false, true].map((italic) => provider.resolve({ family: 'Arial', bold, italic })),
        ),
      );
    const errors = (await four()).flatMap((r) => (r.status === 'rejected' ? [r.reason] : []));
    expect(errors).toHaveLength(4);
    // One request, lost once, and one error for all four: each would have
    // thrown its own had the provider started a set per request.
    expect(urls).toHaveLength(1);
    expect(new Set(errors).size).toBe(1);
    // Asked again, the set is downloaded anew: each face once, for all four.
    const found = await four();
    expect(found.map((r) => r.status)).toEqual([
      'fulfilled',
      'fulfilled',
      'fulfilled',
      'fulfilled',
    ]);
    expect(urls).toHaveLength(5);
  });
});

describe('remoteFontProvider, after a face the network lost', () => {
  // Serves Roboto Bold for a bold face and Roboto for any other, and records
  // every URL asked. The first request for a face `lose` matches rejects, as
  // fetch does when the network blips; a face `refuse` matches is answered with
  // an HTTP error, as the CDN answers for a file it does not have.
  const faceFetch =
    (urls: Array<string>, faces: { lose?: RegExp; refuse?: RegExp }) => (url: string) => {
      const again = urls.includes(url);
      urls.push(url);
      if (faces.lose?.test(url) && !again) return Promise.reject(new TypeError('fetch failed'));
      if (faces.refuse?.test(url)) {
        return Promise.resolve({
          ok: false,
          arrayBuffer: () => Promise.resolve(new ArrayBuffer(0)),
        });
      }
      const bytes = url.includes('Bold') ? ROBOTO_BOLD : ROBOTO;
      return Promise.resolve({
        ok: true,
        arrayBuffer: () => Promise.resolve(bytes.buffer.slice(0)),
      });
    };
  const LOSE_BOLD = /Arimo_700Bold\.ttf$/;
  // The weight an answer is set in, told by the fixture it carries.
  const weight = (answer: FontAnswer): 'bold' | 'regular' => {
    if (answer.kind !== 'bytes') throw new Error('unreachable');
    return Buffer.from(answer.bytes).equals(Buffer.from(ROBOTO_BOLD)) ? 'bold' : 'regular';
  };
  const arial = (bold: boolean, italic: boolean) => ({ family: 'Arial', bold, italic });

  it('asks for it again on the next request, not answering bold with regular for good', async () => {
    clearFontCache();
    const urls: Array<string> = [];
    // One provider for the life of the process, as a server builds its chain.
    const provider = remoteFontProvider({ fetch: faceFetch(urls, { lose: LOSE_BOLD }) });
    // The set came without its bold face, so bold falls to regular…
    expect(weight(await provider.resolve(arial(true, false)))).toBe('regular');
    // …this once: the next request asks for the face again.
    expect(weight(await provider.resolve(arial(true, false)))).toBe('bold');
    expect(urls.filter((u) => u.endsWith('Arimo_700Bold.ttf'))).toHaveLength(2);
    // The three faces that came are not asked for again.
    expect(urls).toHaveLength(5);
  });

  it('asks for it once for the requests made at once, and keeps the set once whole', async () => {
    clearFontCache();
    const urls: Array<string> = [];
    const provider = remoteFontProvider({ fetch: faceFetch(urls, { lose: LOSE_BOLD }) });
    // The four faces a conversion asks the chain for at once (regular, bold,
    // italic, bold italic), and the weight each is answered in.
    const four = async () =>
      (
        await Promise.all([
          provider.resolve(arial(false, false)),
          provider.resolve(arial(true, false)),
          provider.resolve(arial(false, true)),
          provider.resolve(arial(true, true)),
        ])
      ).map(weight);
    // A request per face, and bold, lost, falls to regular.
    expect(await four()).toEqual(['regular', 'regular', 'regular', 'bold']);
    expect(urls).toHaveLength(4);
    // One more request for the next four: the lost face, asked for again.
    expect(await four()).toEqual(['regular', 'bold', 'regular', 'bold']);
    expect(urls).toHaveLength(5);
    // Whole, the set is the provider's own: with the download cache beneath it
    // emptied, four more requests are answered without a download.
    clearFontCache();
    expect(await four()).toEqual(['regular', 'bold', 'regular', 'bold']);
    expect(urls).toHaveLength(5);
  });

  it('does not ask again for a face the CDN answered with an error', async () => {
    clearFontCache();
    const urls: Array<string> = [];
    // The CDN has no italic faces, and the network loses the bold one once.
    const provider = remoteFontProvider({
      fetch: faceFetch(urls, { lose: LOSE_BOLD, refuse: /Italic/ }),
    });
    // Bold italic falls to bold, and to regular while bold is lost.
    expect(weight(await provider.resolve(arial(true, true)))).toBe('regular');
    expect(weight(await provider.resolve(arial(true, true)))).toBe('bold');
    expect(weight(await provider.resolve(arial(true, true)))).toBe('bold');
    // The set is never whole, yet each face the CDN refused was asked for once:
    // the download cache remembers it as missing. Only the lost face was asked
    // for again.
    expect(urls.filter((u) => u.includes('Italic'))).toHaveLength(2);
    expect(urls).toHaveLength(5);
  });
});

describe('localFontProvider', () => {
  it('answers none where Local Font Access is unavailable (Node)', async () => {
    const a = await localFontProvider().resolve({ family: 'Arial', bold: false, italic: false });
    expect(a.kind).toBe('none');
  });
});

describe('fontProviders inside Ream.convert, per family the document names', () => {
  const queries: Array<unknown> = [];
  beforeEach(() => {
    clearFontCache();
    queries.length = 0;
    stubInstalledRoboto(queries);
  });
  // The download cache is keyed by URL and outlives a test: what this one
  // serves for Tinos must not be what the next one is given.
  afterEach(() => {
    vi.unstubAllGlobals();
    clearFontCache();
  });

  it('draws a run in the installed face its family names', async () => {
    // Asked once, for the whole document and with no family, the local
    // provider never answered: the run came out in Arimo.
    const providers = [localFontProvider(), remoteFontProvider({ fetch: cdn([]) })];
    const docx = buildDocxFromBody(runIn('Roboto', 'installed'));
    const { bytes, losses } = await Ream.parse(docx).convertWithReport('pdf', {
      fontProviders: providers,
    });
    expect(queries.length).toBeGreaterThan(0);
    expect(faceOf(bytes, 'installed')).toMatch(/^roboto/u);
    expect(details(losses)).toContain('Roboto rendered with Roboto Regular (provider: local)');
  });

  it('strokes a bold run in an installed family that has only its regular face', async () => {
    // The local provider answers bold with the regular face it has. Kept as
    // the bold face, it drew the run regular; left out, the layout strokes it.
    const contentOf = async (rPr: string): Promise<string> => {
      const docx = buildDocxFromBody(
        `<w:p><w:r><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/>${rPr}</w:rPr>` +
          '<w:t>installed</w:t></w:r></w:p>',
      );
      const pdf = await Ream.parse(docx).convert('pdf', {
        fontProviders: [localFontProvider(), remoteFontProvider({ fetch: cdn([]) })],
      });
      const file = PdfFile.parse(pdf);
      return new TextDecoder('latin1').decode(file.pageContent(file.pages()[0]!));
    };
    expect(await contentOf('<w:b/>')).toMatch(/\b2 Tr\b/u);
    expect(await contentOf('')).not.toMatch(/\b2 Tr\b/u);
  });

  it('with no default faces in the chain, draws the installed family and fetches the rest', async () => {
    const asked: Array<string> = [];
    const docx = buildDocxFromBody(runIn('Roboto', 'installed') + runIn('Arial', 'fetched'));
    const { bytes } = await Ream.parse(docx).convertWithReport('pdf', {
      fontProviders: [localFontProvider()],
      fontFetch: cdn(asked),
    });
    expect(faceOf(bytes, 'installed')).toMatch(/^roboto/u);
    expect(faceOf(bytes, 'fetched')).toMatch(/^arimo/u);
    expect(asked).toContain('Arimo_400Regular.ttf');
  });

  it('sets each family in its own remote substitute', async () => {
    // Asked with no family, the remote provider set a Times document in Arimo.
    const asked: Array<string> = [];
    const docx = buildDocxFromBody(runIn('Times New Roman', 'serif') + runIn('Arial', 'sans'));
    const { bytes, losses } = await Ream.parse(docx).convertWithReport('pdf', {
      fontProviders: [remoteFontProvider({ fetch: cdn(asked) })],
    });
    expect(faceOf(bytes, 'serif')).toMatch(/^roboto/u); // Tinos, as the CDN here serves it
    expect(faceOf(bytes, 'sans')).toMatch(/^arimo/u);
    expect(asked).toContain('Tinos_400Regular.ttf');
    expect(details(losses)).toEqual([
      'document fonts rendered with arimo (provider: remote)',
      'Times New Roman rendered with tinos (provider: remote)',
    ]);
  });

  it('fetches the companion a remote substitute borrows letters from', async () => {
    const asked: Array<string> = [];
    const docx = buildDocxFromBody(runIn('Cambria', 'Cambria Барлық адамдар'));
    const { bytes } = await Ream.parse(docx).convertWithReport('pdf', {
      fontProviders: [remoteFontProvider({ fetch: cdn(asked) })],
    });
    expect(asked).toContain('NotoSerif_400Regular.ttf');
    expect(faceOf(bytes, 'Cambria')).toMatch(/^caladea/u);
    expect(faceOf(bytes, 'Барлық')).toMatch(/^notoserif/u);
  });

  it('asks for the face of each writing system the text holds', async () => {
    const asked: Array<string> = [];
    const docx = buildDocxFromBody(runIn('Arial', 'あれは'));
    const { bytes, losses } = await Ream.parse(docx).convertWithReport('pdf', {
      fontProviders: [remoteFontProvider({ fetch: cdn(asked) })],
    });
    expect(asked).toContain('NotoSansJP_400Regular.ttf');
    expect(losses.filter((l) => l.feature === 'text')).toEqual([]);
    for (const ch of 'あれは') expect(faceOf(bytes, ch)).toMatch(/^notosansjp/u);
  });

  it('with the remote provider alone, lays the document out as the automatic path does', async () => {
    // Every family, companion and writing system the automatic path fetches,
    // the chain now asks for: the two PDFs are the same bytes.
    const docx = buildDocxFromBody(
      runIn('Times New Roman', 'serif') +
        runIn('Arial', 'sans') +
        runIn('Cambria', 'Cambria Барлық') +
        runIn('Arial', 'あれは'),
    );
    const doc = Ream.parse(docx);
    const viaChain = await doc.convert('pdf', {
      fontProviders: [remoteFontProvider({ fetch: cdn([]) })],
    });
    clearFontCache();
    const automatic = await doc.convert('pdf', { fontFetch: cdn([]) });
    expect(Buffer.from(viaChain).equals(Buffer.from(automatic))).toBe(true);
  });

  it('does not ask for a family the document embeds', async () => {
    // The document's own font draws its runs, before any provider.
    const parsed = Ream.parse(buildDocxFromBody(runIn('Roboto', 'embedded'))).flow;
    const flow = {
      ...parsed,
      embeddedFonts: new Map([['roboto', FontRegistry.fromBytes({ regular: ROBOTO_BOLD })]]),
    };
    const losses: Array<Loss> = [];
    const faces = await resolveFacesViaChain(
      [localFontProvider(), remoteFontProvider({ fetch: cdn([]) })],
      flow,
      losses,
    );
    expect(queries).toEqual([]);
    expect(faces.exactFaces).toBeUndefined();
    expect(details(losses)).toEqual(['document fonts rendered with arimo (provider: remote)']);
  });

  it('leaves a caller chain in the caller’s faces, byte for byte, without a download', async () => {
    // The caller answers every request alike, so nothing past the default
    // faces is kept: the PDF is the one `fonts` gives.
    vi.stubGlobal('fetch', () => Promise.reject(new Error('no network in this test')));
    const docx = buildDocxFromBody(
      runIn('Times New Roman', 'serif') + runIn('Cambria', 'Барлық') + runIn('Arial', 'あれは'),
    );
    const doc = Ream.parse(docx);
    const viaChain = await doc.convert('pdf', {
      fontProviders: [callerFontProvider({ regular: ROBOTO, bold: ROBOTO_BOLD })],
    });
    const viaFonts = await doc.convert('pdf', {
      fonts: { regular: ROBOTO, bold: ROBOTO_BOLD, italic: ROBOTO, boldItalic: ROBOTO_BOLD },
    });
    expect(Buffer.from(viaChain).equals(Buffer.from(viaFonts))).toBe(true);
  });
});

describe('facade × font chain', () => {
  const DOCX = buildDocxFromBody('<w:p><w:r><w:t>chain</w:t></w:r></w:p>');
  const facade = (bytes: Uint8Array, options: ConvertOptions) =>
    createConverter().convert(bytes, options);

  const queries: Array<unknown> = [];
  beforeEach(() => {
    clearFontCache();
    queries.length = 0;
    stubInstalledRoboto(queries);
  });
  afterEach(() => {
    vi.unstubAllGlobals();
    clearFontCache();
  });

  it('draws a run in the installed face its family names', async () => {
    // Asked once, for the whole document and with no family, the local
    // provider never answered: the run came out in Arimo.
    const docx = buildDocxFromBody(runIn('Roboto', 'installed') + runIn('Arial', 'fetched'));
    const { bytes, losses } = await facade(docx, {
      fontProviders: [localFontProvider(), remoteFontProvider({ fetch: cdn([]) })],
    });
    expect(queries.length).toBeGreaterThan(0);
    expect(faceOf(bytes, 'installed')).toMatch(/^roboto/u);
    expect(faceOf(bytes, 'fetched')).toMatch(/^arimo/u);
    expect(details(losses)).toContain('Roboto rendered with Roboto Regular (provider: local)');
  });

  it('with no default faces in the chain, draws the installed family and fetches the rest', async () => {
    const asked: Array<string> = [];
    const docx = buildDocxFromBody(runIn('Roboto', 'installed') + runIn('Arial', 'fetched'));
    const { bytes } = await facade(docx, {
      fontProviders: [localFontProvider()],
      fontFetch: cdn(asked),
    });
    expect(faceOf(bytes, 'installed')).toMatch(/^roboto/u);
    expect(faceOf(bytes, 'fetched')).toMatch(/^arimo/u);
    expect(asked).toContain('Arimo_400Regular.ttf');
  });

  it('sets each family in its own remote substitute, with its companion and each script', async () => {
    // Asked with no family, the remote provider set every run here in Arimo.
    const asked: Array<string> = [];
    const docx = buildDocxFromBody(
      runIn('Times New Roman', 'serif') +
        runIn('Arial', 'sans') +
        runIn('Cambria', 'Cambria Барлық') +
        runIn('Arial', 'あれは'),
    );
    const { bytes, losses } = await facade(docx, {
      fontProviders: [remoteFontProvider({ fetch: cdn(asked) })],
    });
    expect(faceOf(bytes, 'serif')).toMatch(/^roboto/u); // Tinos, as the CDN here serves it
    expect(faceOf(bytes, 'sans')).toMatch(/^arimo/u);
    expect(faceOf(bytes, 'Cambria')).toMatch(/^caladea/u);
    expect(faceOf(bytes, 'Барлық')).toMatch(/^notoserif/u);
    for (const ch of 'あれは') expect(faceOf(bytes, ch)).toMatch(/^notosansjp/u);
    expect(asked).toEqual(
      expect.arrayContaining([
        'Tinos_400Regular.ttf',
        'NotoSerif_400Regular.ttf',
        'NotoSansJP_400Regular.ttf',
      ]),
    );
    expect(details(losses)).toEqual(
      expect.arrayContaining([
        'document fonts rendered with arimo (provider: remote)',
        'Times New Roman rendered with tinos (provider: remote)',
      ]),
    );
  });

  it('gives the PDF and SVG Ream.convert gives with the same chain', async () => {
    const docx = buildDocxFromBody(
      runIn('Roboto', 'installed') +
        runIn('Times New Roman', 'serif') +
        runIn('Cambria', 'Cambria Барлық') +
        runIn('Arial', 'あれは'),
    );
    const chain = () => [localFontProvider(), remoteFontProvider({ fetch: cdn([]) })];
    for (const to of ['pdf', 'svg'] as const) {
      const viaFacade = await facade(docx, { to, fontProviders: chain() });
      const viaReam = await Ream.parse(docx).convertWithReport(to, { fontProviders: chain() });
      expect(Buffer.from(viaFacade.bytes).equals(Buffer.from(viaReam.bytes))).toBe(true);
    }
  });

  it('draws the SVG in the installed face, not in the remote substitute', async () => {
    const docx = buildDocxFromBody(runIn('Roboto', 'installed'));
    const svgWith = async (providers: ReadonlyArray<FontProvider>) =>
      new TextDecoder().decode((await facade(docx, { to: 'svg', fontProviders: providers })).bytes);
    const installed = await svgWith([localFontProvider(), remoteFontProvider({ fetch: cdn([]) })]);
    const substitute = await svgWith([remoteFontProvider({ fetch: cdn([]) })]);
    expect(installed).toContain('>installed</text>');
    expect(installed).not.toBe(substitute);
  });

  it('leaves a caller chain in the caller’s faces, byte for byte, without a download', async () => {
    vi.stubGlobal('fetch', () => Promise.reject(new Error('no network in this test')));
    const docx = buildDocxFromBody(
      runIn('Times New Roman', 'serif') + runIn('Cambria', 'Барлық') + runIn('Arial', 'あれは'),
    );
    const viaChain = await facade(docx, {
      fontProviders: [callerFontProvider({ regular: ROBOTO, bold: ROBOTO_BOLD })],
    });
    const viaFonts = await facade(docx, {
      fonts: { regular: ROBOTO, bold: ROBOTO_BOLD, italic: ROBOTO, boldItalic: ROBOTO_BOLD },
    });
    // No substitution is told of; the kana no face here holds are, either way.
    expect(viaChain.losses).toEqual(viaFonts.losses);
    expect(viaChain.losses.map((l) => l.feature)).toEqual(['text']);
    expect(Buffer.from(viaChain.bytes).equals(Buffer.from(viaFonts.bytes))).toBe(true);
  });

  it('draws a workbook cell in the installed face its font names, .xlsx and .xls', async () => {
    const xlsx = buildXlsx({
      rows: [[{ value: 'installed', styleIndex: 1 }, 'fetched']],
      stylesXml:
        '<fonts count="2"><font><sz val="11"/><name val="Arial"/></font>' +
        '<font><sz val="11"/><name val="Roboto"/></font></fonts>' +
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
        '<borders count="1"><border/></borders>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellXfs>',
    });
    const xls = buildXls({
      sst: ['installed', 'fetched'],
      styleRecords: [
        fontRec({ name: 'Arial' }), // font 0
        fontRec({ name: 'Roboto' }), // font 1
        xfRec({}), // XF 0
        xfRec({ fontId: 1 }), // XF 1
      ],
      sheets: [{ name: 'Sheet1', records: [labelSstRec(0, 0, 0, 1), labelSstRec(0, 1, 1)] }],
    });
    for (const book of [xlsx, xls]) {
      const { bytes } = await facade(book, {
        fontProviders: [localFontProvider(), remoteFontProvider({ fetch: cdn([]) })],
      });
      expect(faceOf(bytes, 'installed')).toMatch(/^roboto/u);
      expect(faceOf(bytes, 'fetched')).toMatch(/^arimo/u);
    }
  });

  it('caller provider in the chain → no losses', async () => {
    const ream = createConverter();
    const r = await ream.convert(DOCX, {
      fontProviders: [callerFontProvider({ regular: ROBOTO, bold: ROBOTO_BOLD })],
    });
    expect(r.losses).toEqual([]);
    expect(r.bytes.length).toBeGreaterThan(0);
  });

  it('remote winner → substituted loss; strict throws', async () => {
    // Inject a fetch that serves the local Roboto fixtures (no network).
    const fakeFetch = (url: string) => {
      const bytes = url.includes('Bold') ? ROBOTO_BOLD : ROBOTO;
      return Promise.resolve({
        ok: true,
        status: 200,
        arrayBuffer: () => Promise.resolve(bytes.buffer.slice(0)),
      });
    };
    const providers = [
      localFontProvider(), // nothing installed for the families asked → falls through
      remoteFontProvider({ fetch: fakeFetch }),
    ];

    const ream = createConverter();
    const r = await ream.convert(DOCX, { fontProviders: providers });
    expect(r.losses).toHaveLength(1);
    expect(r.losses[0]!.severity).toBe('substituted');
    expect(r.losses[0]!.feature).toBe('fonts.substitution');

    await expect(ream.convert(DOCX, { fontProviders: providers, strict: true })).rejects.toThrow(
      ConversionLossError,
    );
  });
});
