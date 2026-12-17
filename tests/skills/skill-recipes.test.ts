// Executable checks for the agent skills shipped in skills/ (TanStack Intent).
//
// Each block runs the recipe a skill recommends against the public API, as a
// consumer would call it, and asserts the behaviour the skill states — the
// failure paths included, so a change in the library that would make a skill
// wrong fails here. Everything runs offline: fonts come from tests/fixtures
// or from a `fontFetch` that serves them, and the global `fetch` throws.

import { webcrypto } from 'node:crypto';
import { readFileSync } from 'node:fs';

import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { buildDocx, buildDocxFromBody } from '../fixtures/build-docx';
import { buildPptx } from '../fixtures/build-pptx';
import { buildXlsx } from '../fixtures/build-xlsx';
import type { FetchLike } from '@/index';
import {
  ConversionLossError,
  Ream,
  WrongPasswordError,
  callerFontProvider,
  formatLoss,
  isEncryptedPackage,
  localFontProvider,
  remoteFontProvider,
} from '@/index';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}`));

const FONTS = {
  regular: font('Roboto-Regular.ttf'),
  bold: font('Roboto-Bold.ttf'),
  italic: font('Roboto-Italic.ttf'),
  boldItalic: font('Roboto-BoldItalic.ttf'),
};

const CDN = 'https://cdn.jsdelivr.net/npm/@expo-google-fonts/';
const decode = (b: Uint8Array): string => new TextDecoder().decode(b);
const latin1 = (b: Uint8Array): string => new TextDecoder('latin1').decode(b);
const ascii = (b: Uint8Array, n: number): string => latin1(b.subarray(0, n));

const run = (text: string, rPr = ''): string =>
  `<w:p><w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** A minimal theme whose minor (body) font is `minor`. */
const minorTheme = (minor: string): string =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements>' +
  '<a:clrScheme name="T"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
  '<a:fontScheme name="T"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  `<a:minorFont><a:latin typeface="${minor}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  '<a:fmtScheme name="T"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>' +
  '</a:themeElements></a:theme>';

/** A fontFetch serving fixture files for the URLs it knows, a 404 for the rest. */
function mirror(files: Record<string, Uint8Array>): FetchLike & { urls: Array<string> } {
  const urls: Array<string> = [];
  const fetchLike: FetchLike = (url) => {
    urls.push(url);
    const hit = Object.entries(files).find(([needle]) => url.includes(needle));
    const bytes = hit?.[1];
    return Promise.resolve({
      ok: bytes !== undefined,
      arrayBuffer: () => Promise.resolve(bytes ? new Uint8Array(bytes).buffer : new ArrayBuffer(0)),
    });
  };
  return Object.assign(fetchLike, { urls });
}

/** A slide whose only shape is a text box saying `text`. */
const slide = (text: string): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="6000000" cy="900000"/></a:xfrm></p:spPr>' +
  `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;

beforeEach(() => {
  // A recipe that reaches for the network fails loudly instead of downloading.
  vi.stubGlobal('fetch', () => Promise.reject(new Error('network disabled in skill checks')));
});

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('skill convert-documents', () => {
  it('parses once and converts to every target from the same instance', async () => {
    const doc = Ream.parse(buildDocx(['Quarterly report', 'Revenue grew.']));
    expect(doc.format).toBe('docx');

    const pdf = await doc.convert('pdf', { fonts: FONTS });
    const html = decode(await doc.convert('html'));
    const md = decode(await doc.convert('md'));
    const docx = await doc.convert('docx');
    const svg = decode(await doc.convert('svg', { fonts: FONTS }));

    expect(ascii(pdf, 5)).toBe('%PDF-');
    expect(ascii(docx, 2)).toBe('PK');
    expect(html).toContain('Revenue grew.');
    expect(md).toContain('Revenue grew.');
    expect(svg).toContain('<svg');
  });

  it('needs no network for html, md, docx and xlsx', async () => {
    const doc = Ream.parse(buildDocx(['Offline']));
    await expect(doc.convert('html')).resolves.toBeInstanceOf(Uint8Array);
    await expect(doc.convert('md')).resolves.toBeInstanceOf(Uint8Array);
    await expect(doc.convert('docx')).resolves.toBeInstanceOf(Uint8Array);
    const book = Ream.parse(buildXlsx([['a', 1]]));
    await expect(book.convert('xlsx')).resolves.toBeInstanceOf(Uint8Array);
  });

  it('takes a Buffer as it is and refuses an ArrayBuffer', () => {
    const bytes = buildDocx(['Buffer']);
    expect(Ream.parse(Buffer.from(bytes)).format).toBe('docx');
    const arrayBuffer = new Uint8Array(bytes).buffer;
    expect(() => Ream.parse(arrayBuffer as unknown as Uint8Array)).toThrow(TypeError);
    expect(() => Ream.parse(new TextEncoder().encode('not a document'))).toThrow(
      /Unrecognized document format/u,
    );
  });

  it('writes xlsx only from a spreadsheet source', async () => {
    const book = Ream.parse(
      buildXlsx([
        ['Region', 'Sales'],
        ['North', 42],
      ]),
    );
    expect(book.format).toBe('xlsx');
    expect(ascii(await book.convert('xlsx'), 2)).toBe('PK');

    await expect(Ream.parse(buildDocx(['No grid'])).convert('xlsx')).rejects.toThrow(
      "convert('xlsx') requires a spreadsheet source; this document has no grid",
    );
  });

  it('opens a password-protected PDF with the open() loop, and the output is in the clear', async () => {
    const locked = await Ream.parse(buildDocx(['Secret plan'])).convert('pdf', {
      fonts: FONTS,
      encrypt: { userPassword: 'right', ownerPassword: 'owner' },
    });
    // isEncryptedPackage answers for Office packages only; a PDF has to be tried.
    expect(isEncryptedPackage(locked)).toBe(false);
    expect(() => Ream.parse(locked)).toThrow(WrongPasswordError);

    const answers = ['wrong', 'right'];
    const askForPassword = (): Promise<string> => Promise.resolve(answers.shift()!);
    async function open(bytes: Uint8Array): Promise<Ream> {
      let password = isEncryptedPackage(bytes) ? await askForPassword() : '';
      for (;;) {
        try {
          return Ream.parse(bytes, { password });
        } catch (error) {
          if (!(error instanceof WrongPasswordError)) throw error;
          password = await askForPassword();
        }
      }
    }

    const doc = await open(locked);
    expect(answers).toHaveLength(0);
    const reopened = await doc.convert('pdf', { fonts: FONTS });
    expect(latin1(reopened)).not.toContain('/Encrypt');
    expect(decode(await doc.convert('html'))).toContain('Secret plan');
  });

  it('reports losses, and strict mode throws ConversionLossError with the loss', async () => {
    const centered = buildDocxFromBody(
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>',
    );
    const { losses } = await Ream.parse(centered).convertWithReport('md');
    expect(losses.length).toBeGreaterThan(0);
    expect(formatLoss(losses[0]!)).toMatch(/^\[(dropped|degraded|substituted)\] /u);

    const strict = Ream.parse(centered).convert('md', { strict: true });
    await expect(strict).rejects.toBeInstanceOf(ConversionLossError);
    await strict.catch((error: ConversionLossError) => expect(error.loss.detail).toBeTruthy());
  });

  it('reads a PDF back and records which reading it chose', async () => {
    const pdf = await Ream.parse(buildDocx(['First paragraph.', 'Second paragraph.'])).convert(
      'pdf',
      { fonts: FONTS },
    );
    const doc = Ream.parse(pdf);
    expect(doc.format).toBe('pdf');
    expect(doc.losses.find((l) => /read as a/u.test(l.detail))).toBeDefined();
    expect(ascii(await doc.convert('docx'), 2)).toBe('PK');
    expect(decode(await doc.convert('html'))).toContain('Second paragraph.');
  });
});

describe('skill supply-fonts', () => {
  it('uses only the fonts passed, with no network', async () => {
    const pdf = await Ream.parse(buildDocx(['Own typeface'])).convert('pdf', { fonts: FONTS });
    expect(ascii(pdf, 5)).toBe('%PDF-');
    expect(latin1(pdf)).toContain('Roboto');
  });

  it('rejects where the network is unreachable and no font is given', async () => {
    // Courier New → Cousine, a set no other check here downloads (the font
    // cache lives for the module, and only failures are forgotten).
    const doc = Ream.parse(
      buildDocxFromBody(run('Mono', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>')),
    );
    const conversion = doc.convert('pdf');
    await expect(conversion).rejects.toThrow(
      /Failed to download font from https:\/\/cdn\.jsdelivr\.net\//u,
    );
    await conversion.catch((error: Error) => expect(error.cause).toBeInstanceOf(Error));
  });

  it('keeps the automatic choice offline through fontFetch, asked with CDN URLs', async () => {
    const fontFetch = mirror({ '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf') });
    const { bytes, losses } = await Ream.parse(buildDocx(['Mirrored'])).convertWithReport('pdf', {
      fontFetch,
    });
    expect(ascii(bytes, 5)).toBe('%PDF-');
    expect(fontFetch.urls.length).toBeGreaterThan(0);
    expect(fontFetch.urls.every((url) => url.startsWith(CDN))).toBe(true);
    // A missing bold or italic face is simply absent, not an error.
    expect(losses.filter((l) => l.feature === 'text' && l.severity === 'dropped')).toEqual([]);
  });

  it('fetches a script face through fontFetch only for the script the document holds', async () => {
    const fontFetch = mirror({
      '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf'),
      '/noto-sans-jp/': font('NotoSansJP-subset.ttf'),
    });
    await Ream.parse(buildDocx(['ひらがな'])).convert('pdf', { fontFetch });
    expect(fontFetch.urls.some((url) => url.includes('/noto-sans-jp/'))).toBe(true);
    expect(fontFetch.urls.some((url) => url.includes('/noto-sans-kr/'))).toBe(false);
  });

  it('sets a Word document’s text that names no font in Times New Roman under layoutProfile word', async () => {
    const fontFetch = mirror({
      '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf'),
      '/tinos/Tinos_400Regular.ttf': font('Roboto-Italic.ttf'),
    });
    // The package writes its run defaults, naming no font in them.
    const docx = buildDocxFromBody(run('No font named'), {
      stylesXml: '<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>',
    });
    const word = await Ream.parse(docx).convert('pdf', { fontFetch, layoutProfile: 'word' });
    expect(fontFetch.urls.some((url) => url.includes('/tinos/'))).toBe(true);
    expect(latin1(word)).toMatch(/\/BaseFont \/[A-Z]{6}\+Roboto-Italic/u);
    const plain = await Ream.parse(docx).convert('pdf', { fontFetch });
    expect(latin1(plain)).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Roboto-Italic/u);
    expect(latin1(plain)).toMatch(/\/BaseFont \/[A-Z]{6}\+Arimo-Regular/u);
  });

  it('sets a Word document that writes no run defaults in its theme’s minor font under layoutProfile word', async () => {
    const fontFetch = mirror({
      '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf'),
      '/tinos/Tinos_400Regular.ttf': font('Roboto-Italic.ttf'),
      '/cousine/': font('Roboto-Bold.ttf'),
    });
    // No styles part, and a theme whose minor font is Courier New: Word sets
    // the text in it, from its own template's run defaults.
    const docx = buildDocxFromBody(run('No font named'), { themeXml: minorTheme('Courier New') });
    const word = await Ream.parse(docx).convert('pdf', { fontFetch, layoutProfile: 'word' });
    expect(fontFetch.urls.some((url) => url.includes('/cousine/'))).toBe(true);
    expect(latin1(word)).toMatch(/\/BaseFont \/[A-Z]{6}\+Roboto-Bold/u);
    expect(latin1(word)).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Roboto-Italic/u);
  });

  it('sets a family neither Ream nor Word has in Word’s substitute under layoutProfile word', async () => {
    const fontFetch = mirror({
      '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf'),
      '/tinos/Tinos_400Regular.ttf': font('Roboto-Italic.ttf'),
      '/caladea/': font('Caladea-subset.ttf'),
    });
    // A roman face no one has: Word sets it in Cambria, by its font table.
    const docx = buildDocxFromBody(
      run('Plain words', '<w:rFonts w:ascii="Kelvane" w:hAnsi="Kelvane"/>'),
      {
        fontTableXml: '<w:font w:name="Kelvane"><w:family w:val="roman"/></w:font>',
      },
    );
    const word = await Ream.parse(docx).convert('pdf', { fontFetch, layoutProfile: 'word' });
    expect(fontFetch.urls.some((url) => url.includes('/caladea/'))).toBe(true);
    expect(latin1(word)).toMatch(/\/BaseFont \/[A-Z]{6}\+Caladea-Regular/u);
    const plain = await Ream.parse(docx).convert('pdf', { fontFetch });
    expect(latin1(plain)).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Caladea-Regular/u);
    expect(latin1(plain)).toMatch(/\/BaseFont \/[A-Z]{6}\+Arimo-Regular/u);
  });

  it('sets a family Ream knows and Word lacks in Word’s substitute under layoutProfile word', async () => {
    const fontFetch = mirror({
      '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf'),
      '/tinos/Tinos_400Regular.ttf': font('Roboto-Italic.ttf'),
      '/cousine/': font('Roboto-Bold.ttf'),
      '/caladea/': font('Caladea-subset.ttf'),
    });
    // Ream draws Liberation Mono in its twin Cousine, but Word for Mac has
    // no such font: with no font table entry it sets it in Cambria.
    const docx = buildDocxFromBody(
      run('Plain words', '<w:rFonts w:ascii="Liberation Mono" w:hAnsi="Liberation Mono"/>'),
      { fontTableXml: '<w:font w:name="Arial"><w:family w:val="swiss"/></w:font>' },
    );
    const word = await Ream.parse(docx).convert('pdf', { fontFetch, layoutProfile: 'word' });
    expect(latin1(word)).toMatch(/\/BaseFont \/[A-Z]{6}\+Caladea-Regular/u);
    expect(latin1(word)).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Roboto-Bold/u);
    const plain = await Ream.parse(docx).convert('pdf', { fontFetch });
    expect(latin1(plain)).toMatch(/\/BaseFont \/[A-Z]{6}\+Roboto-Bold/u);
    expect(latin1(plain)).not.toMatch(/\/BaseFont \/[A-Z]{6}\+Caladea-Regular/u);
  });

  it('records a script face that does not download as a substituted font loss', async () => {
    const fontFetch = mirror({ '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf') });
    const { losses } = await Ream.parse(buildDocx(['한국어'])).convertWithReport('pdf', {
      fontFetch,
    });
    expect(losses.some((l) => l.severity === 'substituted' && l.feature === 'font')).toBe(true);
  });

  describe('with the fonts installed on the machine', () => {
    // Local Font Access, stubbed: "Brand Sans" is installed (Roboto's bytes),
    // and every query is counted. localFontProvider reads the API when it is
    // made, so the stub comes first.
    let queries = 0;
    beforeEach(() => {
      queries = 0;
      vi.stubGlobal('queryLocalFonts', () => {
        queries += 1;
        return Promise.resolve([
          {
            family: 'Brand Sans',
            fullName: 'Brand Sans Regular',
            style: 'Regular',
            blob: () =>
              Promise.resolve({ arrayBuffer: () => Promise.resolve(FONTS.regular.slice().buffer) }),
          },
        ]);
      });
    });
    const brandDocx = (): Uint8Array =>
      buildDocxFromBody(run('Installed', '<w:rFonts w:ascii="Brand Sans" w:hAnsi="Brand Sans"/>'));

    it('draws a family in its installed face, through localFontProvider', async () => {
      const cdn = mirror({ '/arimo/Arimo_400Regular.ttf': font('Arimo-Regular.ttf') });
      const { bytes, losses } = await Ream.parse(brandDocx()).convertWithReport('pdf', {
        fontProviders: [localFontProvider(), remoteFontProvider({ fetch: cdn })],
      });
      expect(queries).toBeGreaterThan(0);
      expect(latin1(bytes)).toContain('Roboto');
      expect(losses.map((l) => l.detail)).toContain(
        'Brand Sans rendered with Brand Sans Regular (provider: local)',
      );
    });

    it('never asks a provider after callerFontProvider', async () => {
      const { bytes, losses } = await Ream.parse(brandDocx()).convertWithReport('pdf', {
        fontProviders: [
          callerFontProvider({ regular: font('Arimo-Regular.ttf') }),
          localFontProvider(),
        ],
      });
      expect(queries).toBe(0);
      expect(latin1(bytes)).not.toContain('Roboto');
      expect(losses.some((l) => l.detail.includes('provider: local'))).toBe(false);
    });
  });

  it('draws characters the given fonts lack as boxes and reports them as dropped text', async () => {
    const fontFetch = mirror({});
    const { losses } = await Ream.parse(buildDocx(['ひらがな'])).convertWithReport('pdf', {
      fonts: FONTS,
      fontFetch,
    });
    // Explicit fonts replace the per-script selection: nothing was fetched.
    expect(fontFetch.urls).toEqual([]);
    const boxes = losses.find((l) => l.feature === 'text' && l.severity === 'dropped');
    expect(boxes?.detail).toMatch(/U\+3072/u);
    expect(boxes?.where).toBe('page 1');
  });
});

describe('skill documents-to-markdown', () => {
  async function attachmentToMarkdown(bytes: Uint8Array): Promise<string> {
    const doc = Ream.parse(bytes);
    const deck = doc.format === 'pptx' || doc.format === 'ppt';
    const md = await doc.convert('md', {
      images: 'drop',
      pageBreaks: deck ? 'rule' : 'drop',
    });
    return new TextDecoder().decode(md);
  }

  it('turns a Word document into Markdown with its words', async () => {
    const md = await attachmentToMarkdown(buildDocx(['Hello from Word']));
    expect(md).toContain('Hello from Word');
  });

  it('heads each sheet of a workbook with its tab name', async () => {
    const xlsx = buildXlsx({
      sheets: [
        { name: 'Revenue', rows: [['Q1', 10]] },
        { name: 'Costs', rows: [['Q1', 4]] },
      ],
    });
    const md = await attachmentToMarkdown(xlsx);
    expect(md).toMatch(/^# Revenue$/mu);
    expect(md).toMatch(/^# Costs$/mu);
    expect(md.split(/^(?=# )/mu)).toHaveLength(2);
    const bare = decode(await Ream.parse(xlsx).convert('md', { sheetNames: false }));
    expect(bare).not.toMatch(/^# /mu);
  });

  it('separates the slides of a deck with --- only when asked', async () => {
    const pptx = buildPptx([slide('Alpha'), slide('Beta'), slide('Gamma')]);
    const md = await attachmentToMarkdown(pptx);
    const chunks = md.split(/^---$/mu);
    expect(chunks).toHaveLength(3);
    expect(chunks[0]).toContain('Alpha');
    expect(chunks[2]).toContain('Gamma');

    const runTogether = decode(await Ream.parse(pptx).convert('md'));
    expect(runTogether).not.toMatch(/^---$/mu);
  });

  it('flags a document with no words', async () => {
    const md = await attachmentToMarkdown(buildPptx([''])); // one empty slide
    expect(/\p{L}|\p{N}/u.test(md)).toBe(false);
  });
});

describe('skill pdf-compliance', () => {
  const doc = Ream.parse(buildDocx(['Archive me']));
  const subtle = webcrypto.subtle;
  const CERT = new Uint8Array(readFileSync('tests/fixtures/sign/signer-cert.der'));
  const KEY = new Uint8Array(readFileSync('tests/fixtures/sign/signer-key.pkcs8'));
  const rsaKey = () =>
    subtle.importKey('pkcs8', KEY, { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, false, ['sign']);

  it('refuses encryption under PDF/A and alongside a signature', async () => {
    await expect(
      doc.convert('pdf', { fonts: FONTS, pdfA: 'PDF/A-2b', encrypt: { userPassword: 'x' } }),
    ).rejects.toThrow('PDF/A forbids encryption (ISO 19005)');
    await expect(
      doc.convert('pdf', {
        fonts: FONTS,
        encrypt: { userPassword: 'x' },
        signature: { certificate: CERT, privateKey: await rsaKey() },
      }),
    ).rejects.toThrow('encryption combined with a digital signature is not supported (v1)');
  });

  it('embeds the source only under PDF/A-3, and silently not under PDF/A-2', async () => {
    const pdfa3 = latin1(
      await doc.convert('pdf', { fonts: FONTS, pdfA: 'PDF/A-3b', embedSource: true }),
    );
    expect(pdfa3).toContain('/AFRelationship /Source');
    const pdfa2 = latin1(
      await doc.convert('pdf', { fonts: FONTS, pdfA: 'PDF/A-2b', embedSource: true }),
    );
    expect(pdfa2).not.toContain('/EmbeddedFile');
  });

  it('signs a PDF/A file with an RSA key imported for SHA-256', async () => {
    const signed = latin1(
      await doc.convert('pdf', {
        fonts: FONTS,
        pdfA: 'PDF/A-2b',
        signature: { certificate: CERT, privateKey: await rsaKey(), reason: 'Approved' },
      }),
    );
    expect(signed).toContain('/SubFilter /adbe.pkcs7.detached');
    expect(signed).toMatch(/\/ByteRange \[0 \d+ \d+ \d+ *\]/u);
    expect(signed).toContain('pdfaid:part');
  });

  it('combines PDF/UA with encryption and writes an outline from headings', async () => {
    const headed = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Chapter one</w:t></w:r></w:p>' +
          run('Body text.'),
      ),
    );
    const locked = latin1(
      await headed.convert('pdf', {
        fonts: FONTS,
        pdfUA: true,
        info: { title: 'Accessible' },
        encrypt: { userPassword: '', permissions: { copying: false } },
      }),
    );
    expect(locked).toContain('/Encrypt');
    const outlined = latin1(
      await headed.convert('pdf', { fonts: FONTS, outline: { maxLevel: 3, openPanel: true } }),
    );
    expect(outlined).toContain('/Outlines');
    expect(outlined).toContain('/PageMode /UseOutlines');
  });
});
