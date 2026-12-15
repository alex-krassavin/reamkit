// E-FONT F1 — §17.3.2.26 `w:rFonts`: the typeface a document points at in its
// theme instead of spelling out. 828 of the corpus's 1121 .docx name a font
// that way and 414 name it no other way, their theme reading Calibri; left
// unresolved every one of them came out in the default sans.

import { describe, expect, it } from 'vitest';

import { zipSync } from 'fflate';

import { detectDocxFamilyKeys, detectDocxFontFamily } from '@/word/docx-to-pdf';
import { parseThemeFonts } from '@/core/drawingml/theme-parser';
import { readDocx } from '@/word/docx-reader';
import { withWordDefaultFont } from '@/core/style-cascade';
import { parseSettings } from '@/word/settings-parser';
import {
  resolveWordThemeFont,
  themeFontsForLanguages,
  themeScriptOfLanguage,
} from '@/word/theme-fonts';

const enc = new TextEncoder();
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';

const THEME =
  `<?xml version="1.0"?>\n<a:theme xmlns:a="${A_NS}" name="doc"><a:themeElements>` +
  `<a:fontScheme name="doc">` +
  `<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
  `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Meiryo"/><a:cs typeface="Arial"/></a:minorFont>` +
  `</a:fontScheme></a:themeElements></a:theme>`;

/**
 * A .docx whose only font statement is the one `rPr` makes (in the defaults and
 * on its one run, unless `runRPr` gives the run its own), with `themeFontLang`
 * written into its settings when given.
 */
function docx(
  rPr: string,
  opts: {
    theme?: boolean | string;
    themeFontLang?: string;
    runRPr?: string;
    /** The `w:font` elements of a `word/fontTable.xml`, when the document has one. */
    fontTable?: string;
  } = {},
): Uint8Array {
  const rels = (inner: string): Uint8Array =>
    enc.encode(`<?xml version="1.0"?>\n<Relationships xmlns="${PKG}">${inner}</Relationships>`);
  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': enc.encode(
      `<?xml version="1.0"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
        `</Types>`,
    ),
    '_rels/.rels': rels(
      `<Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`,
    ),
    'word/document.xml': enc.encode(
      `<?xml version="1.0"?>\n<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>` +
        `<w:p><w:r><w:rPr>${opts.runRPr ?? rPr}</w:rPr><w:t>hi</w:t></w:r></w:p></w:body></w:document>`,
    ),
    'word/styles.xml': enc.encode(
      `<?xml version="1.0"?>\n<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr>${rPr}</w:rPr>` +
        `</w:rPrDefault></w:docDefaults></w:styles>`,
    ),
  };
  if (opts.theme !== false) {
    files['word/theme/theme1.xml'] = enc.encode(
      typeof opts.theme === 'string' ? opts.theme : THEME,
    );
  }
  if (opts.fontTable !== undefined) {
    files['word/fontTable.xml'] = enc.encode(
      `<?xml version="1.0"?>\n<w:fonts xmlns:w="${W_NS}">${opts.fontTable}</w:fonts>`,
    );
  }
  if (opts.themeFontLang !== undefined) {
    files['word/settings.xml'] = enc.encode(
      `<?xml version="1.0"?>\n<w:settings xmlns:w="${W_NS}"><w:themeFontLang ${opts.themeFontLang}/></w:settings>`,
    );
  }
  return zipSync(files);
}

const THEMED = '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>';

describe('a font named by theme slot (E-FONT F1)', () => {
  it('resolves each slot to the typeface the scheme names', () => {
    const fonts = parseThemeFonts(enc.encode(THEME));
    expect(resolveWordThemeFont('minorHAnsi', fonts)).toBe('Calibri');
    expect(resolveWordThemeFont('minorAscii', fonts)).toBe('Calibri');
    expect(resolveWordThemeFont('majorHAnsi', fonts)).toBe('Cambria');
    expect(resolveWordThemeFont('minorEastAsia', fonts)).toBe('Meiryo');
    expect(resolveWordThemeFont('minorBidi', fonts)).toBe('Arial');
    // An unknown slot names nothing rather than itself.
    expect(resolveWordThemeFont('somethingElse', fonts)).toBeUndefined();
    expect(resolveWordThemeFont('minorHAnsi', undefined)).toBeUndefined();
  });

  it('reaches the run properties a document is read into', () => {
    const { doc } = readDocx(docx(THEMED));
    expect(doc.styles.defaultRunProperties.fontFamily?.ascii).toBe('Calibri');
    const para = doc.body[0];
    expect(
      para?.kind === 'paragraph' ? para.paragraph.runs[0]?.properties.fontFamily : undefined,
    ).toMatchObject({ ascii: 'Calibri' });
  });

  it('names the substitute the auto-download path fetches', () => {
    // Without the theme this document declared no family at all, so the
    // downloader took the default sans — Arial's widths for Calibri's text.
    expect(detectDocxFontFamily(docx(THEMED))).toBe('Calibri');
    expect([...detectDocxFamilyKeys(docx(THEMED))]).toContain('carlito');
    // A document with no theme part is back to naming nothing.
    expect(detectDocxFontFamily(docx(THEMED, { theme: false }))).toBeUndefined();
  });

  it('reads a DrawingML token written into the literal attribute as a font Word lacks', () => {
    // fdo74605.docx spells `w:cs="+mn-cs"` — the OTHER dialect's token, in the
    // slot meant for a name. Word does not follow it to the theme: on our probe
    // it reported the token as the run's font and set `+mn-lt`, `+mj-lt` and
    // `+mn-cs` alike, in Cambria, under a theme whose minor fonts were Verdana
    // and Arial and under an Office one. Read as a pointer, this was Arial.
    const fonts = (rPr: string, fontTable?: string): unknown =>
      readDocx(
        docx(rPr, {
          themeFontLang: 'w:bidi="ar-SA"',
          ...(fontTable === undefined ? {} : { fontTable }),
        }),
      ).doc.styles.defaultRunProperties.fontFamily;
    expect(fonts('<w:rFonts w:ascii="Verdana" w:cs="+mn-cs"/>')).toEqual({
      ascii: 'Verdana',
      cs: 'Cambria',
    });
    expect(fonts('<w:rFonts w:ascii="+mn-lt" w:hAnsi="+mn-lt"/>')).toEqual({
      ascii: 'Cambria',
      hAnsi: 'Cambria',
    });
    // Its font table decides the substitute, as it does for any font Word
    // lacks: the alternative name it gives, else Calibri for a swiss or
    // modern family; a roman one, as LibreOffice writes for fdo74605, stays
    // Cambria.
    const entry = (body: string): string =>
      `<w:font w:name="+mn-cs"><w:panose1 w:val="00000000000000000000"/>${body}</w:font>`;
    expect(
      fonts('<w:rFonts w:cs="+mn-cs"/>', entry('<w:altName w:val="Times New Roman"/>')),
    ).toEqual({ cs: 'Times New Roman' });
    expect(fonts('<w:rFonts w:cs="+mn-cs"/>', entry('<w:family w:val="swiss"/>'))).toEqual({
      cs: 'Calibri',
    });
    expect(fonts('<w:rFonts w:cs="+mn-cs"/>', entry('<w:family w:val="roman"/>'))).toEqual({
      cs: 'Cambria',
    });
    // The font detection that picks what to download reads it the same way.
    expect(detectDocxFontFamily(docx('<w:rFonts w:ascii="+mn-lt" w:hAnsi="+mn-lt"/>'))).toBe(
      'Cambria',
    );
  });

  it('lets the theme slot win over a font spelled out beside it', () => {
    // §17.3.2.26: the literal "shall be ignored". Word, on the probe: a run
    // writing w:ascii="Courier New" w:asciiTheme="minorHAnsi" set ten letters
    // where the theme's Verdana puts the next word (187.50 pt), not Courier New
    // (204.15).
    const both = '<w:rFonts w:ascii="Verdana" w:asciiTheme="minorHAnsi"/>';
    expect(detectDocxFontFamily(docx(both))).toBe('Calibri');
    expect([...detectDocxFamilyKeys(docx(both))]).toContain('carlito');
    expect(readDocx(docx(both)).doc.styles.defaultRunProperties.fontFamily?.ascii).toBe('Calibri');
    // With no theme part the pointer names nothing, and the literal stands.
    expect(detectDocxFontFamily(docx(both, { theme: false }))).toBe('Verdana');
    expect(runFonts(docx(both, { theme: false }))).toEqual({ ascii: 'Verdana' });
  });
});

// A theme the way Office writes one: the East Asian and complex-script faces
// left empty and named per writing system instead. The faces are the probe's,
// one distinct face per entry.
const OFFICE_THEME =
  `<?xml version="1.0"?>\n<a:theme xmlns:a="${A_NS}" name="doc"><a:themeElements>` +
  `<a:fontScheme name="doc">` +
  `<a:majorFont><a:latin typeface="Impact"/><a:ea typeface="Georgia"/><a:cs typeface="Trebuchet MS"/>` +
  `<a:font script="Arab" typeface="Comic Sans MS"/><a:font script="Hebr" typeface="Arial Black"/>` +
  `<a:font script="Jpan" typeface="Tahoma"/></a:majorFont>` +
  `<a:minorFont><a:latin typeface="Verdana"/><a:ea typeface=""/><a:cs typeface=""/>` +
  `<a:font script="Arab" typeface="Arial"/><a:font script="Hebr" typeface="Georgia"/>` +
  `<a:font script="Thai" typeface="Tahoma"/><a:font script="Jpan" typeface="Trebuchet MS"/>` +
  `<a:font script="Hans" typeface="Comic Sans MS"/><a:font script="Hang" typeface="Impact"/>` +
  `<a:font script="Hant" typeface="Arial Black"/><a:font script="Viet" typeface="Arial Black"/>` +
  `</a:minorFont></a:fontScheme></a:themeElements></a:theme>`;

const BY_THEME =
  '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" ' +
  'w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>';

/** The fonts the document's one run is read with. */
function runFonts(bytes: Uint8Array): unknown {
  const para = readDocx(bytes).doc.body[0];
  return para?.kind === 'paragraph' ? para.paragraph.runs[0]?.properties.fontFamily : undefined;
}

describe('a theme font named per writing system (§17.15.1.88 w:themeFontLang)', () => {
  it('reads the faces a theme font names per script', () => {
    const fonts = parseThemeFonts(enc.encode(OFFICE_THEME));
    expect(fonts.minor.cs).toBeUndefined();
    expect(fonts.minor.scripts?.get('Arab')).toBe('Arial');
    expect(fonts.major.scripts?.get('Jpan')).toBe('Tahoma');
  });

  it('reads the languages the settings state for the theme fonts', () => {
    const settings = (attrs: string): unknown =>
      parseSettings(
        enc.encode(`<w:settings xmlns:w="${W_NS}"><w:themeFontLang ${attrs}/></w:settings>`),
      ).themeFontLang;
    expect(settings('w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"')).toEqual({
      latin: 'en-US',
      eastAsia: 'ja-JP',
      bidi: 'ar-SA',
    });
    expect(settings('w:val="ru-RU"')).toEqual({ latin: 'ru-RU' });
  });

  it("sets a document's complex-script and East Asian text in the face its languages pick", () => {
    // Word, on the probe: under w:bidi="ar-SA" a minorBidi run is in the
    // theme's Arab face, and under w:eastAsia="ja-JP" a minorEastAsia one in
    // its Jpan face. Read as the empty a:cs and a:ea they used to name nothing.
    const bytes = docx(BY_THEME, {
      theme: OFFICE_THEME,
      themeFontLang: 'w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"',
    });
    expect(runFonts(bytes)).toEqual({
      ascii: 'Verdana',
      hAnsi: 'Verdana',
      eastAsia: 'Trebuchet MS',
      cs: 'Arial',
    });
  });

  it("goes by the document's language, not the run's", () => {
    // A run in Hebrew under a document whose theme language is Arabic is still
    // in the Arab face: Word set ten letters to the same width whatever the
    // run's w:lang said (ar-IQ, he-IL, th-TH, en-US or none).
    const bytes = docx(BY_THEME, {
      theme: OFFICE_THEME,
      themeFontLang: 'w:val="en-US" w:bidi="ar-SA"',
      runRPr: '<w:rtl/><w:lang w:val="en-US" w:bidi="he-IL"/>',
    });
    expect(runFonts(bytes)).toMatchObject({ cs: 'Arial' });
    const hebrew = docx(BY_THEME, {
      theme: OFFICE_THEME,
      themeFontLang: 'w:val="en-US" w:bidi="he-IL"',
      runRPr: '<w:rtl/><w:lang w:val="en-US" w:bidi="ar-SA"/>',
    });
    expect(runFonts(hebrew)).toMatchObject({ cs: 'Georgia' });
  });

  it('names no complex-script or East Asian face where the document states no language for it', () => {
    // tdf87533_bidi.docx states only w:val="ru-RU": Word set its minorBidi
    // runs in Times New Roman, its own default, and ignored a filled-in a:cs.
    for (const themeFontLang of [
      'w:val="ru-RU"',
      'w:val="en-US" w:eastAsia="x-none" w:bidi="x-none"',
    ]) {
      const fonts = runFonts(docx(BY_THEME, { theme: OFFICE_THEME, themeFontLang }));
      expect(fonts).toEqual({ ascii: 'Verdana', hAnsi: 'Verdana' });
    }
    const unset = themeFontsForLanguages(parseThemeFonts(enc.encode(OFFICE_THEME)), undefined);
    expect(unset.major).toMatchObject({ latin: 'Impact' });
    expect(unset.major.cs).toBeUndefined();
    expect(unset.major.ea).toBeUndefined();
  });

  it("takes the font's own typeface for a script it names no face for", () => {
    // th-TH in a major font with no Thai entry: Word used its a:cs.
    const fonts = themeFontsForLanguages(parseThemeFonts(enc.encode(OFFICE_THEME)), {
      eastAsia: 'ko-KR',
      bidi: 'th-TH',
    });
    expect(fonts.major).toMatchObject({ ea: 'Georgia', cs: 'Trebuchet MS' });
    expect(fonts.minor).toMatchObject({ ea: 'Impact', cs: 'Tahoma' });
  });

  it('picks the latin face by the latin language, and a:latin where no entry matches', () => {
    const fonts = parseThemeFonts(enc.encode(OFFICE_THEME));
    expect(themeFontsForLanguages(fonts, { latin: 'vi-VN' }).minor.latin).toBe('Arial Black');
    expect(themeFontsForLanguages(fonts, { latin: 'vi-VN' }).major.latin).toBe('Impact');
    expect(themeFontsForLanguages(fonts, { latin: 'en-US' }).minor.latin).toBe('Verdana');
  });

  it('lets a theme font the document leaves empty hide what the layers below name', () => {
    // Word, on the probe: a character style naming Comic Sans MS, Georgia and
    // Tahoma, under runs pointing at the theme of a document that states no
    // theme language. w:cstheme="minorBidi" set ten letters where Times New
    // Roman's widths put the next word (168.55 pt), not Tahoma's (174.85);
    // w:asciiTheme="minorBidi" too, not Comic Sans MS (185.15); and
    // w:eastAsiaTheme reported the empty theme font, not Georgia. The slot is
    // stated, and the application's to fill.
    const below =
      '<w:rFonts w:ascii="Comic Sans MS" w:hAnsi="Comic Sans MS" w:eastAsia="Georgia" w:cs="Tahoma"/>';
    const pointers =
      '<w:rFonts w:asciiTheme="minorBidi" w:hAnsiTheme="minorBidi" ' +
      'w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>';
    const none = docx(below, {
      theme: OFFICE_THEME,
      themeFontLang: 'w:val="en-US"',
      runRPr: pointers,
    });
    expect(runFonts(none)).toEqual({});
    const body = withWordDefaultFont(readDocx(none).doc.body);
    const para = body[0];
    expect(
      para?.kind === 'paragraph' ? para.paragraph.runs[0]?.properties.fontFamily : undefined,
    ).toMatchObject({ ascii: 'Times New Roman', hAnsi: 'Times New Roman', cs: 'Times New Roman' });
    // Under the languages that fill those fonts, the same pointers name them.
    const filled = docx(below, {
      theme: OFFICE_THEME,
      themeFontLang: 'w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"',
      runRPr: pointers,
    });
    expect(runFonts(filled)).toEqual({
      ascii: 'Arial',
      hAnsi: 'Arial',
      eastAsia: 'Trebuchet MS',
      cs: 'Arial',
    });
  });

  it('lets an empty theme font hide the font spelled out beside it', () => {
    // Word, on the probe: w:cs="Courier New" w:cstheme="minorBidi" set Times
    // New Roman's widths (168.55 pt), not Courier New's (204.15).
    const fonts = runFonts(
      docx('<w:rFonts w:cs="Tahoma"/>', {
        theme: OFFICE_THEME,
        themeFontLang: 'w:val="en-US"',
        runRPr: '<w:rFonts w:cs="Courier New" w:cstheme="minorBidi"/><w:rtl/>',
      }),
    );
    expect(fonts).toEqual({});
  });

  it('leaves a pointer it cannot read to the layers below', () => {
    // No theme part, or a value that is no theme font: nothing is stated.
    const below = '<w:rFonts w:cs="Tahoma"/>';
    for (const [runRPr, theme] of [
      ['<w:rFonts w:cstheme="minorBidi"/>', false],
      ['<w:rFonts w:cstheme="somethingElse"/>', OFFICE_THEME],
    ] as const) {
      expect(runFonts(docx(below, { theme, themeFontLang: 'w:val="en-US"', runRPr }))).toEqual({
        cs: 'Tahoma',
      });
    }
  });

  it('knows the writing system of the languages Word was measured with', () => {
    const scripts = Object.fromEntries(
      [
        'ar-SA',
        'ar-IQ',
        'fa-IR',
        'ur-PK',
        'he-IL',
        'yi',
        'th-TH',
        'syr-SY',
        'ja-JP',
        'ko-KR',
        'zh-CN',
        'zh-SG',
        'zh-TW',
        'zh-HK',
        'zh-MO',
        'vi-VN',
        'ka-GE',
        'ru-RU',
        'zh-Hant',
        'sr-Cyrl-RS',
        'en-US',
        'x-none',
        '',
      ].map((l) => [l, themeScriptOfLanguage(l)]),
    );
    expect(scripts).toEqual({
      'ar-SA': 'Arab',
      'ar-IQ': 'Arab',
      'fa-IR': 'Arab',
      'ur-PK': 'Arab',
      'he-IL': 'Hebr',
      yi: 'Hebr',
      'th-TH': 'Thai',
      'syr-SY': 'Syrc',
      'ja-JP': 'Jpan',
      'ko-KR': 'Hang',
      'zh-CN': 'Hans',
      'zh-SG': 'Hans',
      'zh-TW': 'Hant',
      'zh-HK': 'Hant',
      'zh-MO': 'Hant',
      'vi-VN': 'Viet',
      'ka-GE': 'Geor',
      'ru-RU': 'Cyrl',
      'zh-Hant': 'Hant',
      'sr-Cyrl-RS': 'Cyrl',
      'en-US': undefined,
      'x-none': undefined,
      '': undefined,
    });
  });
});
