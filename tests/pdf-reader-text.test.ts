// E-PDF EP2 — /ToUnicode CMap parsing and end-to-end page text extraction. The
// honest test reads the text back out of a PDF Ream itself wrote.

import { readFileSync } from 'node:fs';

import { describe, expect, it, vi } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { TextRun } from '@/pdf-reader/content';
import type { PdfVector } from '@/pdf-reader/vector';
import { Ream } from '@/core/converter/ream';
import { parseToUnicodeCMap } from '@/pdf-reader/cmap';
import { PdfFile } from '@/pdf-reader/document';
import { collectEmbeddedFonts } from '@/pdf-reader/embedded-fonts';
import { textForGlyphName } from '@/pdf-reader/glyph-names';
import { patternTint } from '@/pdf-reader/pattern-tint';
import { extractPageText } from '@/pdf-reader/text';
import { collectPageAppearances } from '@/pdf-reader/annots';
import { withMeasuredMargins } from '@/pdf-reader/flow-build';
import { readPdf } from '@/pdf-reader/reader';
import { displayOf, placeRuns, placeVectors } from '@/pdf-reader/display';
import { markDrawnRules } from '@/pdf-reader/text-rules';
import { collectPageVectors } from '@/pdf-reader/vector';
import { reconstructByLayout } from '@/pdf-reader/layout';
import { parseTtf } from '@/core/font/ttf-parser';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

describe('/ToUnicode CMap parser (E-PDF EP2)', () => {
  it('parses bfchar and bfrange blocks and the code width', () => {
    const cmap = [
      'begincmap',
      '1 begincodespacerange <0000> <FFFF> endcodespacerange',
      '2 beginbfchar <0003> <0020> <0011> <0048> endbfchar',
      '1 beginbfrange <0041> <0043> <0061> endbfrange',
      'endcmap',
    ].join('\n');
    const { map, codeBytes } = parseToUnicodeCMap(new TextEncoder().encode(cmap));
    expect(codeBytes).toBe(2);
    expect(map.get(0x0003)).toBe(' '); // bfchar → U+0020
    expect(map.get(0x0011)).toBe('H'); // bfchar → U+0048
    expect(map.get(0x0041)).toBe('a'); // bfrange base U+0061
    expect(map.get(0x0042)).toBe('b'); // +1
    expect(map.get(0x0043)).toBe('c'); // +2
  });

  it('counts an astral destination up as a CHARACTER, not as UTF-16 units', () => {
    // bug1529502.pdf maps seven codes to the mathematical italic letters a..g
    // with one range, and UTF-16 writes each of them as a surrogate pair.
    // Measuring the destination in units made all seven "𝑎": the page reads
    // "HKDF(s, version, e, 32)" and we read "version, a".
    const cmap = [
      'begincmap',
      '1 begincodespacerange <0000> <FFFF> endcodespacerange',
      '1 beginbfrange <043B> <0441> <D835DC4E> endbfrange',
      'endcmap',
    ].join('\n');
    const { map } = parseToUnicodeCMap(new TextEncoder().encode(cmap));
    expect(map.get(0x043b)).toBe('\u{1d44e}'); // 𝑎
    expect(map.get(0x043f)).toBe('\u{1d452}'); // 𝑒, four along
    expect(map.get(0x0441)).toBe('\u{1d454}'); // 𝑔, at the end of the range
  });

  it('judges U+0000 code by code in a range that starts on it', () => {
    // TCPDF maps every code to itself, 256 at a time, and the first range
    // starts at U+0000. Only code 0 is the unknown character; the rest are
    // the Latin letters its pages are written in.
    const cmap = [
      'begincmap',
      '1 begincodespacerange <0000> <FFFF> endcodespacerange',
      '2 beginbfrange <0000> <00ff> <0000> <0100> <01ff> <0100> endbfrange',
      'endcmap',
    ].join('\n');
    const { map } = parseToUnicodeCMap(new TextEncoder().encode(cmap));
    expect(map.has(0x0000)).toBe(false);
    expect(map.get(0x0043)).toBe('C');
    expect(map.get(0x0068)).toBe('h');
    expect(map.get(0x0101)).toBe('ā');
  });

  it('parses an array-form bfrange', () => {
    const cmap = '1 beginbfrange <0001> <0002> [<0058> <0059>] endbfrange';
    const { map } = parseToUnicodeCMap(new TextEncoder().encode(cmap));
    expect(map.get(0x0001)).toBe('X');
    expect(map.get(0x0002)).toBe('Y');
  });
});

/**
 * A one-page PDF holding one text-showing operator in a SIMPLE TrueType font
 * whose `/ToUnicode` declares the two-byte codespace Distiller writes for every
 * font, simple or not. Hand-built because Ream's own writer never emits that
 * combination — and it is exactly the combination that broke.
 */
function simpleFontPdf(text: string): Uint8Array {
  const cmap = [
    '/CIDInit /ProcSet findresource begin 12 dict begin begincmap',
    '1 begincodespacerange <0000> <FFFF> endcodespacerange',
    // One entry per distinct byte of `text`, mapped to itself.
    `${String(new Set(text).size)} beginbfchar`,
    ...[...new Set(text)].map((c) => {
      const hex = c.charCodeAt(0).toString(16).padStart(2, '0').toUpperCase();
      return `<${hex}> <00${hex}>`;
    }),
    'endbfchar',
    'endcmap end end',
  ].join('\n');
  const content = `BT /F1 12 Tf 72 720 Td (${text}) Tj ET`;
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
      '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 32 /LastChar 255 ' +
      '/Encoding /WinAnsiEncoding /ToUnicode 6 0 R >>',
    `<< /Length ${String(cmap.length)} >>\nstream\n${cmap}\nendstream`,
  ];

  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

/**
 * One line of text in a font named `baseFont`. `descriptor` is the
 * `/FontDescriptor` body, or `undefined` for a font that carries none at all —
 * the standard-14 case (§9.6.2.2), where the name is the only witness.
 */
function styledFontPdf(baseFont: string, descriptor?: string): Uint8Array {
  const content = 'BT /F1 12 Tf 72 720 Td (Styled) Tj ET';
  const font =
    `<< /Type /Font /Subtype /TrueType /BaseFont /${baseFont} ` +
    `/FirstChar 32 /LastChar 255 /Encoding /WinAnsiEncoding` +
    `${descriptor !== undefined ? ' /FontDescriptor 5 0 R' : ''} >>`;
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
      '/Resources << /Font << /F1 4 0 R >> >> /Contents 6 0 R >>',
    font,
    descriptor !== undefined
      ? `<< /Type /FontDescriptor /FontName /${baseFont} ${descriptor} >>`
      : '<< >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

const styleOf = (baseFont: string, descriptor?: string) => {
  const file = PdfFile.parse(styledFontPdf(baseFont, descriptor));
  const run = extractPageText(file, file.pages()[0]!)[0];
  return { bold: run?.bold, italic: run?.italic };
};

/**
 * A simple Type1 font that states NO `/ToUnicode` and says what its codes are
 * only through `/Encoding /Differences` — the shape every PDF from TeX takes.
 * The codes start at 5 because a subset font's codes start wherever the subset
 * does, not at any character's value.
 */
function namedGlyphPdf(): Uint8Array {
  const content = 'BT /F1 12 Tf 72 720 Td <050607080905> Tj ET';
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
      '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /KUEKMM+OpenSans ' +
      '/FirstChar 5 /LastChar 10 /Encoding 6 0 R >>',
    '<< /Type /Encoding /Differences [5 /L /a /T /e /X /five.os] >>',
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

describe('a font that names its glyphs rather than mapping them (§9.6.6.1)', () => {
  it('reads the names, where reading the codes gives rubble', () => {
    // issue10640.pdf is a LaTeX document: a subset font whose codes start at 5,
    // and not a /ToUnicode in the file. Read as Latin-1 — all that is left
    // without the names — its title came back as "!48 SUPPORT" where it reads
    // "LaTeX support", and its author as "-OHAMED %LORABITY".
    const file = PdfFile.parse(namedGlyphPdf());
    const run = extractPageText(file, file.pages()[0]!)[0];
    // Codes 5,6,7,8,9 are L,a,T,e,X; code 5 again closes it.
    expect(run?.text).toBe('LaTeXL');
  });

  it('reads a variant suffix as the shape it is, not a character', () => {
    // `five.os` is the oldstyle five — a shape, and still a "5".
    expect(textForGlyphName('five.os')).toBe('5');
    expect(textForGlyphName('a.sc')).toBe('a');
  });

  it('composes an accented name, and joins a ligature name', () => {
    expect(textForGlyphName('eacute')).toBe('é');
    expect(textForGlyphName('ccedilla')).toBe('ç');
    expect(textForGlyphName('f_i')).toBe('fi');
    expect(textForGlyphName('ff')).toBe('ﬀ');
  });

  it('reads the four card suits as the Adobe Glyph List names them: the black ones', () => {
    // AGL: club 2663, diamond 2666, heart 2665, spade 2660, all four black;
    // the white suits are named `diamondwhite`, `heartwhite` and so on. Symbol
    // names its ♦ and ♥ `diamond` and `heart`, and they came back hollow.
    expect(textForGlyphName('club')).toBe('\u2663');
    expect(textForGlyphName('diamond')).toBe('\u2666');
    expect(textForGlyphName('heart')).toBe('\u2665');
    expect(textForGlyphName('spade')).toBe('\u2660');
  });

  it('reads the Greek and the mathematics TeX names its glyphs by', () => {
    // comments.pdf sets "The α symbol is used…" with its α in CMMI9, named
    // `alpha`, and the letter was traced and left out of the line.
    expect(textForGlyphName('alpha')).toBe('α');
    expect(textForGlyphName('Gamma')).toBe('Γ');
    expect(textForGlyphName('epsilon1')).toBe('ϵ');
    expect(textForGlyphName('arrowdblright')).toBe('⇒');
    expect(textForGlyphName('asteriskmath')).toBe('∗');
    expect(textForGlyphName('element')).toBe('∈');
  });

  it('reads the algorithmic names, and says nothing for a slot number', () => {
    expect(textForGlyphName('uni0041')).toBe('A');
    expect(textForGlyphName('uni00410042')).toBe('AB');
    expect(textForGlyphName('u1F600')).toBe('😀');
    // `g42` names a slot in the program, not a character.
    expect(textForGlyphName('g42')).toBeUndefined();
  });
});

/**
 * A one-page PDF drawing `hex` in one of the fourteen standard faces, with
 * whatever `/Encoding` entry `encoding` gives (none by default).
 */
function standardFacePdf(baseFont: string, hex: string, encoding = ''): Uint8Array {
  const content = `BT /F1 12 Tf 72 720 Td <${hex}> Tj ET`;
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
      '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    `<< /Type /Font /Subtype /Type1 /BaseFont /${baseFont} ${encoding} >>`,
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

const standardFaceText = (baseFont: string, hex: string, encoding = ''): string | undefined => {
  const file = PdfFile.parse(standardFacePdf(baseFont, hex, encoding));
  return extractPageText(file, file.pages()[0]!)[0]?.text;
};

describe('the encoding a font is read through (Annex D.2)', () => {
  it('reads a standard Latin face by its BUILT-IN encoding, not Latin-1', () => {
    // ZapfDingbats.pdf sets its title in Times with no /Encoding at all, and
    // read as Latin-1 "Character Sets — Zapf Dingbats" came back as
    // "Character Sets Ð Zapf Dingbats": 0xD0 is Eth there and an em dash here.
    expect(standardFaceText('Times-Roman', 'd0b1')).toBe('—–');
    // The typewriter quotes are the typographic ones, which is how a TeX page
    // writes ``quoted'' — bug1050040.pdf is that and nothing else.
    expect(standardFaceText('Times-Roman', '606061612727')).toBe('‘‘aa’’');
  });

  it('reads the punctuation block of a font that names WinAnsiEncoding', () => {
    // Latin-1 has C1 CONTROLS where CP-1252 has the curly quotes and the
    // dashes, and a control is dropped as unreadable: the words closed up.
    expect(standardFaceText('Helvetica', '93619492', '/Encoding /WinAnsiEncoding')).toBe('“a”’');
    expect(standardFaceText('Helvetica', '968097', '/Encoding /WinAnsiEncoding')).toBe('–€—');
  });

  it('reads MacRomanEncoding, where the dashes sit elsewhere again', () => {
    expect(standardFaceText('Helvetica', 'd0d1d5', '/Encoding /MacRomanEncoding')).toBe('–—’');
    // …and through /BaseEncoding inside an /Encoding dictionary, under which
    // /Differences still has the last word.
    const dict =
      '/Encoding << /Type /Encoding /BaseEncoding /MacRomanEncoding ' +
      '/Differences [208 /bullet] >>';
    expect(standardFaceText('Helvetica', 'd0d1', dict)).toBe('•—');
  });

  it('reads a code the font’s own /Differences leave .notdef as no character', () => {
    // issue11403_reduced.pdf writes a UTF-8 no-break space (C2 A0) into a
    // Helvetica whose /Differences name both bytes `.notdef`; read through
    // StandardEncoding the C2 came back an acute accent before the line.
    const dict = '/Encoding << /Type /Encoding /Differences [160 /.notdef 194 /.notdef] >>';
    expect(standardFaceText('Helvetica', 'c2a02041', dict)).toBe(' A');
  });

  it('leaves a face whose encoding nobody knows to Latin-1', () => {
    // A subset of some sans: its built-in encoding is in the program, and what
    // a producer meant by its high codes is nearly always Latin-1.
    expect(standardFaceText('ABCDEF+SomeSans', 'd0e9')).toBe('Ðé');
  });
});

describe('a ligature is the letters it joins', () => {
  it('reads the Latin presentation forms as their letters', () => {
    // StandardEncoding sets `fi` at 0xAE and `fl` at 0xAF, and their names are
    // the ligature forms U+FB01 and U+FB02. Kept as those, a word neither
    // searches nor edits as itself — freeculture.pdf's "ﬁrst", "ofﬁce" — and
    // a face without the form sets it in another's, wider:
    // copy_paste_ligatures.pdf's one line ran off its page.
    expect(standardFaceText('Times-Roman', '41AE42AF43')).toBe('AfiBflC');
    // …the long s of `ﬅ` kept, a letter of its own.
    const named = '/Encoding << /Differences [65 /ff /ffi /ffl /uniFB05 /uniFB06] >>';
    expect(standardFaceText('Times-Roman', '4142434445', named)).toBe('ffffifflſtst');
  });
});

describe('a standard face whose own encoding is not the Latin one (Annex D.6)', () => {
  it('reads ZapfDingbats as the pictures it draws', () => {
    // The face states no /Encoding — none of the fourteen need to — and read
    // through the Latin encoding, which is all that is left for a font that
    // says nothing, ZapfDingbats.pdf's five hundred pictures came back as the
    // alphabet: K L M for ✫ ✬ ✭.
    expect(standardFaceText('ZapfDingbats', '4b4c4d')).toBe('✫✬✭');
    // A subset keeps the encoding of the face it was cut from.
    expect(standardFaceText('ABCDEF+ZapfDingbats', '4b')).toBe('✫');
  });

  it('reads the pictures by NAME as well, for a font that names its glyphs', () => {
    expect(textForGlyphName('a38')).toBe('✫');
    expect(textForGlyphName('a1')).toBe('✁');
    expect(textForGlyphName('a202')).toBe('✃');
    // `a` alone is a letter, not a dingbat.
    expect(textForGlyphName('a')).toBe('a');
  });

  it('leaves the other thirteen faces to the Latin encoding', () => {
    expect(standardFaceText('Helvetica', '4b4c4d')).toBe('KLM');
  });
});

describe('the face a run was shown in (§9.8.1)', () => {
  it('reads the weight and the slant off the descriptor', () => {
    // 160F-2019.pdf sets its title in Arial-BoldMT at /FontWeight 700, and
    // rebuilt without it the whole heading came back light.
    expect(styleOf('Arial-BoldMT', '/Flags 32 /FontWeight 700 /ItalicAngle 0')).toEqual({
      bold: true,
      italic: undefined,
    });
    expect(styleOf('ArialMT', '/Flags 32 /FontWeight 400 /ItalicAngle 0')).toEqual({
      bold: undefined,
      italic: undefined,
    });
    expect(styleOf('ArialMT', '/Flags 96 /ItalicAngle -12')).toEqual({
      bold: undefined,
      italic: true,
    });
  });

  it('takes the ForceBold flag as a weight of its own', () => {
    expect(styleOf('Whatever', '/Flags 262176').bold).toBe(true);
  });

  it('lets a STATED weight overrule the ForceBold flag', () => {
    // §9.8.2 — ForceBold says whether the rasteriser should thicken the stems
    // at very small sizes, not that the face is a bold cut.
    // issue10084_reduced.pdf sets "abcdefg" in a Helvetica of /FontWeight 400
    // with the flag set, and read off the flag the whole page came back bold.
    expect(styleOf('Helvetica', '/Flags 262176 /FontWeight 400').bold).toBeUndefined();
    expect(styleOf('Helvetica', '/Flags 262176 /FontWeight 700').bold).toBe(true);
  });

  it('lets a name that states a light weight overrule the ForceBold flag', () => {
    // bug898853.pdf sets "Canadian" in FrutigerLTStd-Light — no /FontWeight,
    // ForceBold set — and read off the flag the light word came back heavy.
    expect(styleOf('FrutigerLTStd-Light', '/Flags 262178').bold).toBeUndefined();
    expect(styleOf('FrutigerLTStd-Bold', '/Flags 262178').bold).toBe(true);
  });

  it('reads the class off a name the substitution knows, over the flags', () => {
    // The same descriptor calls that Frutiger Serif, and read off the flag
    // the sans came back in a roman.
    const flow = Ream.parse(styledFontPdf('FrutigerLTStd-Light', '/Flags 262178')).flow;
    const families = [...(flow.faceFamilies?.values() ?? [])];
    expect(families.map((f) => f.generic)).toEqual(['swiss']);
    // A name nobody knows still takes the class the flags state.
    const unknown = Ream.parse(styledFontPdf('SomeFoundryFace', '/Flags 34')).flow;
    expect([...(unknown.faceFamilies?.values() ?? [])].map((f) => f.generic)).toEqual(['roman']);
  });

  it('takes a weight below 100 for no weight at all', () => {
    // §9.8.1 gives the weight as one of 100…900, and a producer writing
    // anything else has written a placeholder: issue10519_reduced.pdf states
    // `/FontWeight 0` on a face called "Calibri,Bold", and taken at its word
    // every bold word on the page went light.
    expect(styleOf('Calibri,Bold', '/Flags 262176 /FontWeight 0').bold).toBe(true);
  });

  it('believes a descriptor that states no weight, whatever the name says', () => {
    // "New Basrah Bold" and "Damascus Bold" are family names, not weights, and
    // their descriptors give neither /FontWeight nor ForceBold.
    // ArabicCIDTrueType.pdf sets two of its four lines in them, and reading the
    // name over the descriptor set two lines heavy that no reader sets heavy.
    expect(styleOf('NewBasrahBold', '/Flags 4 /ItalicAngle 0').bold).toBeUndefined();
  });

  it('takes the weight from the embedded program where the descriptor states none', () => {
    // bigboundingbox.pdf names its faces `CalibriBold` and `Calibri` — no
    // separator, no /FontWeight, no ForceBold — and every heading of its
    // invoice came back light. The program's own header says which is bold.
    const run = (program: string): boolean | undefined => {
      const file = PdfFile.parse(identityHNoToUnicodePdf('Hi', program, 'SUBSET+RobotoBold'));
      return extractPageText(file, file.pages()[0]!)[0]?.bold;
    };
    expect(run('Roboto-Bold.ttf')).toBe(true);
    // …and a family whose program says Regular is regular, whatever it is called.
    expect(run('Roboto-Regular.ttf')).toBeUndefined();
  });

  it('falls back to the name only where there is no descriptor at all', () => {
    // §9.6.2.2 — a standard-14 font carries none, so the name is all there is.
    expect(styleOf('Helvetica-BoldOblique')).toEqual({ bold: true, italic: true });
    expect(styleOf('Helvetica')).toEqual({ bold: undefined, italic: undefined });
    // The subset prefix is six arbitrary capitals and may spell anything.
    expect(styleOf('BOLDLY+Helvetica').bold).toBeUndefined();
  });
});

/**
 * A composite `Identity-H` font with NO `/ToUnicode`, embedding a real
 * TrueType: the codes are glyph indices, and the only place their Unicode is
 * written down is the font program's own `cmap`.
 */
function identityHNoToUnicodePdf(
  word: string,
  program = 'Roboto-Regular.ttf',
  baseFont = 'Roboto',
): Uint8Array {
  const face = new Uint8Array(readFileSync(`tests/fixtures/fonts/${program}`));
  const gidOf = parseTtf(face).glyphForCodepoint;
  const codes = [...word].map((c) => gidOf(c.codePointAt(0)!));
  const hex = codes.map((g) => g.toString(16).padStart(4, '0')).join('');
  const content = `BT /F1 12 Tf 20 100 Td <${hex}> Tj ET`;
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] ' +
      '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    `<< /Type /Font /Subtype /Type0 /BaseFont /${baseFont} /Encoding /Identity-H ` +
      '/DescendantFonts [6 0 R] >>',
    `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${baseFont} /DW 500 ` +
      '/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> ' +
      '/FontDescriptor 7 0 R >>',
    `<< /Type /FontDescriptor /FontName /Roboto /Flags 4 /FontFile2 8 0 R >>`,
    `<< /Length ${String(face.length)} /Length1 ${String(face.length)} >>`,
  ];
  const parts: Array<Uint8Array> = [];
  const push = (s: string): void => void parts.push(new TextEncoder().encode(s));
  let at = 0;
  const offsets: Array<number> = [];
  const add = (s: string): void => {
    offsets.push(at);
    push(s);
    at += s.length;
  };
  push('%PDF-1.7\n');
  at = 9;
  objects.forEach((body, i) => {
    if (i === 7) {
      offsets.push(at);
      const head = `8 0 obj\n${body}\nstream\n`;
      push(head);
      parts.push(face);
      const tail = '\nendstream\nendobj\n';
      push(tail);
      at += head.length + face.length + tail.length;
      return;
    }
    add(`${String(i + 1)} 0 obj\n${body}\nendobj\n`);
  });
  const xref = at;
  let trailer = `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) trailer += `${String(off).padStart(10, '0')} 00000 n \n`;
  trailer += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
  push(trailer);
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let cursor = 0;
  for (const p of parts) {
    out.set(p, cursor);
    cursor += p.length;
  }
  return out;
}

describe('a composite font with no /ToUnicode (§9.10.2)', () => {
  it('reads its glyphs’ Unicode out of the font program it embeds', () => {
    // Brotli-Prototype-FileA.pdf sets a floor plan's room names in an
    // Identity-H font that ships no /ToUnicode. Decoded to nothing, every run
    // in it was dropped where it stood: "LIVING ROOM" never reached the page.
    const file = PdfFile.parse(identityHNoToUnicodePdf('LIVING'));
    const runs = extractPageText(file, file.pages()[0]!);
    expect(runs.map((r) => r.text).join('')).toBe('LIVING');
  });
});

/** A page whose text is filled with a tiling pattern that paints magenta. */
function patternTextPdf(): Uint8Array {
  const tile = '1 0 1 rg 0 0 5 5 re f';
  const content = '/Pattern cs /P1 scn BT /F1 24 Tf 20 100 Td (tinted) Tj ET';
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R ' +
      '/Resources << /Font << /F1 5 0 R >> /Pattern << /P1 6 0 R >> >> >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] ' +
      `/XStep 10 /YStep 10 /Resources << >> /Length ${String(tile.length)} >>\n` +
      `stream\n${tile}\nendstream`,
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

/** A page whose one line is filled with a blue-to-red axial SHADING pattern. */
function gradientTextPdf(): Uint8Array {
  const content = '/Pattern cs /P1 scn BT /F1 24 Tf 20 100 Td (swept) Tj ET';
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R ' +
      '/Resources << /Font << /F1 5 0 R >> /Pattern << /P1 6 0 R >> >> >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB ' +
      '/Coords [0 0 200 0] /Function 7 0 R /Extend [true true] >> >>',
    '<< /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [1 0 0] /N 1 >>',
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

describe('type filled with a shading pattern (§8.7.4.5)', () => {
  it('takes the middle of the sweep, and says the sweep was lost', () => {
    // ShowText-ShadingPattern.pdf sets two of its four lines in a blue-to-red
    // gradient. The map of the page's patterns reached the VECTOR pass and not
    // this one, so the pattern said nothing here and the colour in force stood:
    // both lines came back black, which is neither end of the sweep nor
    // anywhere between them.
    const file = PdfFile.parse(gradientTextPdf());
    const run = extractPageText(file, file.pages()[0]!)[0];
    expect(run?.text).toBe('swept');
    // Halfway from blue to red, since a run carries one colour and no end of a
    // sweep is more the colour of the words than the other.
    expect(run?.colorHex).toBe('800080');
    expect(run?.gradientFill).toBe(true);
    const doc = readPdf(gradientTextPdf());
    expect(doc.losses.some((l) => /shading pattern/u.test(l.detail))).toBe(true);
  });
});

describe('type filled with a pattern (§8.6.6.2)', () => {
  it('takes the pattern’s colour, at the pattern’s own strength', () => {
    // ContentStreamCycleType3insideType3.pdf fills its glyphs with a magenta
    // tiling pattern. A pattern is a content stream, not a colour, and the fill
    // still standing from before painted the words solid black.
    //
    // The tile here paints a 5×5 square on a 10×10 cell — a quarter of it — so
    // the words read as a quarter-strength magenta over white paper, not as
    // solid magenta.
    const file = PdfFile.parse(patternTextPdf());
    const run = extractPageText(file, file.pages()[0]!)[0];
    expect(run?.text).toBe('tinted');
    expect(run?.fillPatternName).toBe('P1');
    expect(run?.colorHex).toBe('FFBFFF');
  });

  it('measures the cell it repeats on, not the marks it paints', () => {
    // A tile is clipped to its /BBox and repeats on /XStep × /YStep, and the
    // marks need agree with neither: the fixture that started this tiles on
    // 55 × 32 and paints two 300 × 300 squares, one of them starting 400 units
    // out. Summed by area, its ink is a hundred times the cell.
    const file = PdfFile.parse(patternTextPdf());
    const page = file.pages()[0]!;
    const tint = patternTint(file, page.resources, 'P1');
    expect(tint?.colorHex).toBe('FF00FF');
    expect(tint?.coverage).toBeCloseTo(0.25, 1);
  });

  it('reads a pattern that covers its whole cell as the solid colour', () => {
    const solid = new TextDecoder()
      .decode(patternTextPdf())
      .replace('1 0 1 rg 0 0 5 5 re f', '1 0 1 rg 0 0 9 9 re f');
    const file = PdfFile.parse(new TextEncoder().encode(solid));
    expect(patternTint(file, file.pages()[0]!.resources, 'P1')?.coverage).toBeGreaterThan(0.75);
  });

  it('says so, because the pattern’s shape is lost even where its colour is not', () => {
    const { losses } = reconstructByLayout(PdfFile.parse(patternTextPdf()), 'positional');
    expect(losses.map((l) => l.severity)).toContain('degraded');
    expect(losses.some((l) => l.detail.includes('tiling pattern'))).toBe(true);
  });
});

describe('the faces a file carries (§9.9)', () => {
  it('lifts the embedded program under the name a run will ask for', () => {
    // A substituted face is never the one the author used: its glyphs are a
    // fraction wider, so every word drifts from where the page put it and the
    // drift runs on down the line.
    const file = PdfFile.parse(identityHNoToUnicodePdf('LIVING'));
    const fonts = collectEmbeddedFonts(file, file.pages());
    expect([...fonts.keys()]).toEqual(['roboto']);
    // A one-face registry answers every style request with the face it has.
    expect(fonts.get('roboto')!.resolveByStyle(false, false).parsed.numGlyphs).toBeGreaterThan(0);
  });

  it('inflates the program once, however many walks and runs ask for it', () => {
    // Every walk of a page builds its fonts afresh and every run asks whether
    // its face can be lifted, and each asked the file to inflate the program
    // again: a LibreOffice PDF of 1.3 MB inflated each of its six programs over
    // seven hundred times, half of all the time its parse took.
    const file = PdfFile.parse(identityHNoToUnicodePdf('LIVING'));
    const inflate = vi.spyOn(file, 'streamData');
    reconstructByLayout(file, 'positional');
    const program = inflate.mock.calls.filter(([s]) => s.dict.has('Length1'));
    expect(program).toHaveLength(1);
  });

  it('names that face on the run, which is how the layout finds it', () => {
    const file = PdfFile.parse(identityHNoToUnicodePdf('LIVING'));
    const runs = extractPageText(file, file.pages()[0]!);
    expect(runs[0]!.fontName).toBe('roboto');
    const { doc } = reconstructByLayout(file, 'positional');
    expect([...(doc.embeddedFonts ?? new Map()).keys()]).toEqual(['roboto']);
    const shape = doc.body.find((b) => b.kind === 'shape');
    if (shape?.kind !== 'shape') throw new Error('expected a placed line');
    const para = shape.shape.text?.content[0];
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(para.paragraph.runs[0]?.properties.fontFamily?.ascii).toBe('roboto');
  });
});

describe('a simple font reads its codes one byte at a time (§9.6)', () => {
  it('ignores the /ToUnicode codespace width, which is the CMap’s and not the font’s', () => {
    // Read two bytes at a time, every string came apart into pairs: 160F-2019.pdf
    // showed "rémunérations brutes" as "isr".
    const file = PdfFile.parse(simpleFontPdf('Certificat'));
    const runs = extractPageText(file, file.pages()[0]!);
    expect(runs.map((r) => r.text).join('')).toBe('Certificat');
  });
});

describe('page text extraction — real Ream output (E-PDF EP2)', () => {
  it('reads the text back out of a docx → pdf conversion', async () => {
    const docx = buildDocxFromBody('<w:p><w:r><w:t>Extract this text</w:t></w:r></w:p>');
    const pdf = await Ream.parse(docx).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const runs = extractPageText(file, file.pages()[0]!);
    const all = runs
      .map((r) => r.text)
      .join('')
      .replace(/\s+/g, '');
    expect(all).toContain('Extractthistext');
  });

  it('extracts text positioned down the page in reading order', async () => {
    const docx = buildDocxFromBody(
      '<w:p><w:r><w:t>FirstLine</w:t></w:r></w:p><w:p><w:r><w:t>SecondLine</w:t></w:r></w:p>',
    );
    const pdf = await Ream.parse(docx).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const runs = extractPageText(file, file.pages()[0]!);
    const first = runs.find((r) => r.text.replace(/\s/g, '').includes('FirstLine'));
    const second = runs.find((r) => r.text.replace(/\s/g, '').includes('SecondLine'));
    expect(first).toBeDefined();
    expect(second).toBeDefined();
    // PDF y grows upward, so the first line sits higher on the page.
    expect(first!.y).toBeGreaterThan(second!.y);
  });
});

/**
 * One line of text with a text-markup annotation over it. `annot` states the
 * subtype and its colour; the quad is the box round the line.
 */
function markedTextPdf(
  annot: string,
  content = 'BT /F1 12 Tf 72 720 Td (Marked) Tj ET',
  quad = '70 734 140 734 70 716 140 716',
): Uint8Array {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
      '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R ' +
      `/Annots [<< /Type /Annot ${annot} /Rect [70 716 140 734] ` +
      `/QuadPoints [${quad}] >>] >>`,
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 32 /LastChar 255 ' +
      '/Encoding /WinAnsiEncoding >>',
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

describe('text-markup annotations (§12.5.6.10)', () => {
  it('marks the WORDS a highlight covers, not the paper under them', () => {
    // Lifted as artwork a highlight is a band anchored to the page, which is
    // right until the text re-sets and is then a band between two paragraphs
    // it does not mark. Carried on the run it survives the reflow, and Word
    // gets what the annotation meant.
    const file = PdfFile.parse(markedTextPdf('/Subtype /Highlight /C [1 1 0]'));
    const [run] = extractPageText(file, file.pages()[0]!);
    expect(run?.markup?.highlightHex).toBe('FFFF00');
    // And the band itself is NOT painted a second time.
    expect(collectPageAppearances(file, file.pages()[0]!)).toHaveLength(0);
  });

  it('marks only what the quad covers, cutting the run at its edges', () => {
    // A quad round ONE WORD of a line must not claim the line:
    // highlight_popup.pdf marks "PDF.js" in "Hello PDF.js World", which the
    // page sets as a single run, and the whole line came back highlighted.
    const file = PdfFile.parse(
      new TextEncoder().encode(
        new TextDecoder().decode(markedTextPdf('/Subtype /Highlight /C [1 1 0]')).replace(
          '/QuadPoints [70 734 140 734 70 716 140 716]',
          // The middle third of the run's advance, which spans 70 to 106.
          '/QuadPoints [82 734 094 734 82 716 094 716]',
        ),
      ),
    );
    const runs = extractPageText(file, file.pages()[0]!);
    expect(runs.map((r) => r.text).join('')).toBe('Marked');
    expect(runs.filter((r) => r.markup !== undefined).map((r) => r.text)).not.toEqual(['Marked']);
    expect(runs.some((r) => r.markup === undefined)).toBe(true);
  });

  it('mixes the wash with the paper it would have shown through (§12.5.2)', () => {
    // highlight_popup.pdf marks its words in a violet at four tenths, and
    // painted at full strength the line came back solid purple.
    const solid = PdfFile.parse(markedTextPdf('/Subtype /Highlight /C [0 0 1]'));
    expect(extractPageText(solid, solid.pages()[0]!)[0]?.markup?.highlightHex).toBe('0000FF');
    const faint = PdfFile.parse(markedTextPdf('/Subtype /Highlight /C [0 0 1] /CA 0.4'));
    expect(extractPageText(faint, faint.pages()[0]!)[0]?.markup?.highlightHex).toBe('9999FF');
  });

  it('reads an underline, a squiggle and a strikeout off the same quads', () => {
    const under = PdfFile.parse(markedTextPdf('/Subtype /Underline /C [0 0.6 0]'));
    expect(extractPageText(under, under.pages()[0]!)[0]?.markup).toEqual({
      underline: 'single',
      underlineHex: '009900',
    });
    const wavy = PdfFile.parse(markedTextPdf('/Subtype /Squiggly /C [0 0 1]'));
    expect(extractPageText(wavy, wavy.pages()[0]!)[0]?.markup?.underline).toBe('wave');
    const struck = PdfFile.parse(markedTextPdf('/Subtype /StrikeOut /C [1 0 0]'));
    expect(extractPageText(struck, struck.pages()[0]!)[0]?.markup?.strike).toBe(true);
  });

  it('marks the white between two words it marks, which the page never wrote', () => {
    // TeX writes no space: it moves the pen, and the space between two words
    // is this reader's own. comments.pdf highlights whole lines, and with its
    // spaces left bare the band came back broken at every word.
    const file = PdfFile.parse(
      markedTextPdf(
        '/Subtype /Highlight /C [1 1 0]',
        'BT /F1 12 Tf 72 720 Td (Marked) Tj 46 0 Td (words) Tj ET',
        '70 734 160 734 70 716 160 716',
      ),
    );
    const [first] = reconstructByLayout(file).doc.body;
    expect(first?.kind).toBe('paragraph');
    if (first?.kind !== 'paragraph') return;
    expect(first.paragraph.runs.map((r) => r.text).join('')).toBe('Marked words');
    expect(first.paragraph.runs.every((r) => r.properties.shadingColorHex === 'FFFF00')).toBe(true);
  });

  it('leaves a line the quads do not cover unmarked', () => {
    // A quad drawn round one line of a paragraph must not claim the lines
    // above and below it, so the test is the baseline falling inside the box.
    const file = PdfFile.parse(
      new TextEncoder().encode(
        new TextDecoder().decode(markedTextPdf('/Subtype /Highlight /C [1 1 0]')).replace(
          '/QuadPoints [70 734 140 734 70 716 140 716]',
          // The same quad, two lines further up the page.
          '/QuadPoints [70 764 140 764 70 746 140 746]',
        ),
      ),
    );
    const [run] = extractPageText(file, file.pages()[0]!);
    // The line is still read — it is only no longer claimed by the quad.
    expect(run?.text).toBe('Marked');
    expect(run?.markup).toBeUndefined();
  });
});

/**
 * One line of text with a filled bar drawn near it — the shape a PDF gives an
 * underline, a strikeout, and also a table's cell border.
 */
function ruledTextPdf(bar: string): Uint8Array {
  const content = `BT /F1 10 Tf 72 720 Td (Underlined) Tj ET ${bar}`;
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
      '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 32 /LastChar 255 ' +
      '/Encoding /WinAnsiEncoding >>',
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

/** The runs and the paths of a one-page PDF, both placed on the shown page. */
function pageOf(bytes: Uint8Array): { runs: Array<TextRun>; vectors: Array<PdfVector> } {
  const file = PdfFile.parse(bytes);
  const page = file.pages()[0]!;
  const shown = displayOf(page);
  return {
    runs: placeRuns(extractPageText(file, page), shown),
    vectors: placeVectors(collectPageVectors(file, page, []).vectors, shown),
  };
}

describe('the underline a PDF draws rather than states', () => {
  it('reads a bar under the words onto the run, and takes the bar', () => {
    // Nothing in ISO 32000-1 says a run is underlined: the page paints a thin
    // bar beneath it. Anchored where it was drawn it is a dash between two
    // lines the moment the text re-sets.
    const { runs, vectors } = pageOf(ruledTextPdf('0 0 0.5 rg 72 718 48 0.7 re f'));
    const ruled = markDrawnRules(runs, vectors);
    expect(ruled.runs[0]?.markup).toEqual({ underline: 'single', underlineHex: '000080' });
    expect(ruled.consumed.size).toBe(1);
  });

  it('leaves a table’s rule alone, however like an underline it looks', () => {
    // A cell border begins at the CELL and ends at the cell's other edge,
    // however short the text stops: TAMReview.pdf rules its tables 86 to 509
    // across a measure whose text stops well before it, and a proportional
    // allowance read all fourteen of them as underlines.
    const { runs, vectors } = pageOf(ruledTextPdf('0 0 0.5 rg 72 718 300 0.7 re f'));
    const ruled = markDrawnRules(runs, vectors);
    expect(ruled.runs[0]?.markup).toBeUndefined();
    expect(ruled.consumed.size).toBe(0);
  });

  it('does not underline in white, and does not read a seam as a mark', () => {
    const white = pageOf(ruledTextPdf('1 1 1 rg 72 718 48 0.7 re f'));
    expect(markDrawnRules(white.runs, white.vectors).consumed.size).toBe(0);
    const seam = pageOf(ruledTextPdf('0 0 0.5 rg 72 718 48 0.05 re f'));
    expect(markDrawnRules(seam.runs, seam.vectors).consumed.size).toBe(0);
  });

  it('reads a STROKED line as an underline too', () => {
    // A page draws an underline either way, and the stroked one is the
    // commoner. TAMReview.pdf strokes its copyright licence; read as a filled
    // bar only it was not a mark at all, stayed artwork, and after the words
    // re-set it came back crossing the line it should have sat under.
    const { runs, vectors } = pageOf(ruledTextPdf('0.5 w 0 0 0.5 RG 72 718 m 120 718 l S'));
    const ruled = markDrawnRules(runs, vectors);
    expect(ruled.runs[0]?.markup).toEqual({ underline: 'single', underlineHex: '000080' });
    expect(ruled.consumed.size).toBe(1);
  });

  it('joins an underline a page drew in PIECES', () => {
    // A producer may stroke it a word at a time — TAMReview.pdf draws its
    // licence as six segments end to end. Matched one by one none of them
    // covers enough of the run it belongs to, and the phrase came back bare.
    const { runs, vectors } = pageOf(
      ruledTextPdf('0.5 w 0 0 0.5 RG 72 718 m 90 718 l S 91 718 m 120 718 l S'),
    );
    const ruled = markDrawnRules(runs, vectors);
    expect(ruled.runs[0]?.markup?.underline).toBe('single');
    // Both pieces are taken over, or the leftover is drawn again as artwork.
    expect(ruled.consumed.size).toBe(2);
  });

  it('does not join two rules a word space apart is too far for', () => {
    // A row of separate table rules is not a broken underline.
    const { runs, vectors } = pageOf(
      ruledTextPdf('0.5 w 0 0 0.5 RG 72 718 m 82 718 l S 108 718 m 120 718 l S'),
    );
    expect(markDrawnRules(runs, vectors).runs[0]?.markup?.underline).toBeUndefined();
  });

  it('reads a bar ACROSS the words as a strikeout', () => {
    const { runs, vectors } = pageOf(ruledTextPdf('0 0 0 rg 72 723 48 0.7 re f'));
    expect(markDrawnRules(runs, vectors).runs[0]?.markup?.strike).toBe(true);
  });
});

describe('the margins a page\u2019s words say it had', () => {
  const runAt = (y: number, sizePt: number): TextRun =>
    ({
      text: 'x',
      x: 72,
      y,
      endX: 200,
      endY: y,
      fontSizePt: sizePt,
      fontKey: 'F1',
    }) as TextRun;

  it('measures the top margin to the top of the LINE, not to its baseline', () => {
    // A run carries a baseline and a margin is to the top of the line, so a
    // margin measured to the baseline puts every converted PDF a whole
    // ascender too low: on annotation-stamp.pdf the word "Stamp" slid under
    // the stamp anchored above it.
    const section = { pageSize: { width: 612, height: 792 } } as never;
    const page = [{ width: 612, height: 792 }];
    const small = withMeasuredMargins(section, page, [[runAt(700, 10)]]);
    const large = withMeasuredMargins(section, page, [[runAt(700, 30)]]);
    // The same baseline in a bigger face starts higher up the page, so less
    // paper is left above it — as much as the exact box the line is set in
    // reaches above its baseline: four fifths of a single-spaced line.
    expect((small?.margins?.top ?? 0) as number).toBeCloseTo(792 - 700 - 9.6, 3);
    expect((large?.margins?.top ?? 0) as number).toBeCloseTo(792 - 700 - 28.8, 3);
  });
});

describe('the space a page steps across but never writes', () => {
  /**
   * A page of `count` short runs, each `gapEm` past where the last one ended.
   * With our flat metrics a glyph is half its size wide, so the arithmetic is
   * exact and the test measures the RULE rather than a font.
   */
  const steppedPdf = (count: number, gapEm: number, drawsSpaces: boolean): Uint8Array => {
    const size = 10;
    const word = drawsSpaces ? 'ab ' : 'ab';
    const advance = word.length * size * 0.5;
    let x = 40;
    let content = '';
    for (let i = 0; i < count; i++) {
      content += `BT /F1 ${String(size)} Tf ${String(x)} 720 Td (${word}) Tj ET `;
      x += advance + gapEm * size;
    }
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
        '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      // Every glyph exactly half its size, stated by the file: the arithmetic
      // above is then exact and the test measures the RULE, not a face.
      '<< /Type /Font /Subtype /TrueType /BaseFont /Flat /FirstChar 32 /LastChar 126 ' +
        `/Widths [${new Array(95).fill('500').join(' ')}] /Encoding /WinAnsiEncoding >>`,
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
    pdf += `startxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  const flowText = (bytes: Uint8Array): string =>
    reconstructByLayout(PdfFile.parse(bytes))
      .doc.body.flatMap((b) =>
        b.kind === 'paragraph' ? [b.paragraph.runs.map((r) => r.text).join('')] : [],
      )
      .join(' ')
      .replace(/\s+/gu, ' ')
      .trim();

  const TEN = 'ab ab ab ab ab ab ab ab ab ab';

  it('reads a step narrower than a quarter em as the space it is', () => {
    // bigboundingbox.pdf steps 0.226 em between its words and never writes a
    // space, so at a quarter em its every line ran together —
    // "OrangeDemoInc.", "Whenpayingbycheck,pleasecompletethispaymentadvice".
    expect(flowText(steppedPdf(10, 0.2, false))).toBe(TEN);
  });

  it('leaves a narrow step alone where the page writes its own spaces', () => {
    // A page that draws spaces has already said where its words divide, and a
    // gap between two of its runs is a column or a placement — 160F-2019.pdf
    // is ruled into fields a quarter-inch apart. At a fifth of an em the pieces
    // run together, which is what the page shows.
    expect(flowText(steppedPdf(10, 0.2, true))).toBe(TEN);
    expect(flowText(steppedPdf(10, 0.05, false))).toBe('abababababababababab');
  });
});

describe('the metrics of a face the file does not measure (§9.6.2.2)', () => {
  /** A page that shows `text` in `baseFont`, stating no `/Widths` at all. */
  const unmeasuredPdf = (baseFont: string, text: string): Uint8Array => {
    const content = `BT /F1 12 Tf 72 720 Td (${text}) Tj ET`;
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
        '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      `<< /Type /Font /Subtype /Type1 /BaseFont /${baseFont} >>`,
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
    pdf += `startxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  const advance = (baseFont: string, text: string): number => {
    const file = PdfFile.parse(unmeasuredPdf(baseFont, text));
    const [run] = extractPageText(file, file.pages()[0]!);
    return (run?.endX ?? 0) - (run?.x ?? 0);
  };

  it('measures a standard face by Adobe’s own numbers, not by a flat guess', () => {
    // "Chapter 1 " is 4669/1000 of an em in Helvetica, 4890 in Helvetica-Bold
    // and 4166 in Times-Roman; a flat 500 a glyph made it 5000 in all three,
    // and every line width, run gap, alignment and column came off that.
    expect(advance('Helvetica', 'Chapter 1 ')).toBeCloseTo((4669 / 1000) * 12, 2);
    expect(advance('Helvetica-Bold', 'Chapter 1 ')).toBeCloseTo((4890 / 1000) * 12, 2);
    // Times is not Helvetica, and the file said nothing about either.
    expect(advance('Times-Roman', 'Chapter 1 ')).toBeCloseTo((4166 / 1000) * 12, 2);
    // A typewriter face is one width throughout.
    expect(advance('Courier', 'Chapter 1 ')).toBeCloseTo((6000 / 1000) * 12, 2);
    expect(advance('Courier-BoldOblique', 'iiii')).toBeCloseTo((2400 / 1000) * 12, 2);
  });

  it('measures Arial as Helvetica, which is what it is standing in for', () => {
    // A file that names Arial and embeds nothing is asking for the
    // metric-compatible face every reader substitutes.
    expect(advance('ArialMT', 'Chapter 1 ')).toBeCloseTo(advance('Helvetica', 'Chapter 1 '), 5);
    expect(advance('Arial-BoldMT', 'Chapter 1 ')).toBeCloseTo(
      advance('Helvetica-Bold', 'Chapter 1 '),
      5,
    );
  });

  it('leaves a face the file DOES measure alone', () => {
    // A file that says its Helvetica is 700 wide has said so, however unlike
    // Helvetica that is.
    const content = 'BT /F1 12 Tf 72 720 Td (AA) Tj ET';
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
        '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /FirstChar 65 /LastChar 65 ' +
        '/Widths [700] >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    const file = PdfFile.parse(new TextEncoder().encode(pdf));
    const [run] = extractPageText(file, file.pages()[0]!);
    expect((run?.endX ?? 0) - (run?.x ?? 0)).toBeCloseTo((1400 / 1000) * 12, 2);
  });
});

describe('what a page shows that this reader cannot state', () => {
  /** A page showing one string in a font built from `fontBody`. */
  const showing = (fontBody: string, size: string, text: string): Uint8Array => {
    const content = `BT /F1 ${size} Tf 72 720 Td (${text}) Tj ET`;
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
        '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      fontBody,
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  const SIMPLE =
    '<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 32 /LastChar 126 ' +
    '/Encoding << /Type /Encoding /Differences [119 /LW010000 /LW020000] >> >>';
  const TYPE3 =
    '<< /Type /Font /Subtype /Type3 /FontBBox [0 0 0 0] ' +
    '/FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << >> ' +
    '/Encoding << /Type /Encoding /Differences [119 /LW010000 /LW020000] >> >>';

  it('takes the size a NEGATIVE Tf shows at, not the sign it states', () => {
    // §9.3.1 — a negative size flips the text rather than shrinking it, and a
    // size below zero is not one any downstream format states. bug1011159.pdf
    // sets its line at −20.
    const file = PdfFile.parse(showing(SIMPLE, '-20', 'ab'));
    expect(extractPageText(file, file.pages()[0]!)[0]?.fontSizePt).toBeCloseTo(20, 5);
  });

  it('will not guess at a TYPE 3 font whose glyph names are not characters', () => {
    // §9.6.5 — a Type 3 font's /Encoding is the only mapping it has: its codes
    // select drawings, and there is no standard encoding underneath. Read as
    // Latin-1 — the only guess left — bug1011159.pdf's line came back "¦¦¦K".
    const file = PdfFile.parse(showing(TYPE3, '20', 'ww'));
    expect(extractPageText(file, file.pages()[0]!)[0]?.text).toBe('\uFFFD\uFFFD');
    // …and the reconstruction reports it rather than passing it on.
    const { losses } = readPdf(showing(TYPE3, '20', 'ww'));
    expect(losses.some((l) => l.detail.includes('map to no character'))).toBe(true);
  });

  it('leaves every other font its fallback, names or no names', () => {
    // A subset TrueType commonly maps its codes to names that say nothing while
    // the codes themselves are still the characters. Marking those unreadable
    // cost TAMReview.pdf eight thousand of its nine thousand words.
    const file = PdfFile.parse(showing(SIMPLE, '20', 'ww'));
    expect(extractPageText(file, file.pages()[0]!)[0]?.text).toBe('ww');
  });
});

describe('the box a viewer shows (§14.11.2)', () => {
  /** A page with a MediaBox of 612×792 and the CropBox given. */
  const cropped = (crop: string, content = 'BT /F1 12 Tf 100 700 Td (Hi) Tj ET'): Uint8Array => {
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ${crop} ` +
        '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  it('is the crop box, and the page is the size of what is shown', () => {
    // bug1844576.pdf is 612×792 of paper cropped to 181×53.75, and read as its
    // media box the form on it arrived a fifth of the way down a letter page.
    const page = PdfFile.parse(cropped('/CropBox [90 690 290 740]')).pages()[0]!;
    expect(page.cropBox).toEqual([90, 690, 290, 740]);
    const shown = displayOf(page);
    expect([shown.width, shown.height]).toEqual([200, 50]);
    // …and the content is placed against the crop's corner, not the sheet's.
    expect(shown.place(100, 700)).toEqual({ x: 10, y: 10 });
  });

  it('leaves BEHIND what the crop cuts away', () => {
    // §14.11.2 — the crop is the region "to which the contents of the page
    // shall be clipped", and a page cropped to less than its sheet generally
    // has something outside it. freeculture.pdf carries a printer's slug —
    // "14773_07_347-348_r4jm.qxd 2/10/04 4:45 PM Page 347" — in the 42 points
    // the crop cuts off the top; lifted with the rest it stood at the head of
    // the page and pushed the sheet taller to hold it.
    const pdf = cropped(
      '/CropBox [90 690 290 740]',
      'BT /F1 12 Tf 100 700 Td (Inside) Tj 0 -600 Td (Slug) Tj ET',
    );
    const file = PdfFile.parse(pdf);
    const page = file.pages()[0]!;
    const placed = placeRuns(extractPageText(file, page), displayOf(page));
    expect(placed.map((r) => r.text)).toEqual(['Inside']);
  });

  it('keeps the media box where the crop states nothing usable', () => {
    // A crop box outside the sheet, or of no size, is one no viewer honours.
    expect(PdfFile.parse(cropped('/CropBox [0 0 0 0]')).pages()[0]!.cropBox).toEqual([
      0, 0, 612, 792,
    ]);
    // …and one larger than the sheet is clipped to it.
    expect(PdfFile.parse(cropped('/CropBox [-50 -50 900 900]')).pages()[0]!.cropBox).toEqual([
      0, 0, 612, 792,
    ]);
  });
});

describe('a CMap the file NAMES rather than embeds (§9.7.5.2)', () => {
  it('splits a mixed-width code space and reads its bytes as its own encoding', () => {
    // `90ms-RKSJ` is Shift-JIS: one byte for 00–80 and A0–DF, two for 81–9F
    // and E0–FC. issue11555.pdf shows `<6162632082a082a282a4>`, which is
    // "abc " in one-byte codes and あいう in two; read as Identity-H, two
    // bytes to a code, it came apart into six codes of nonsense.
    const content = 'BT /F0 12 Tf 20 100 Td <6162632082a082a282a4> Tj ET';
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Contents 4 0 R ' +
        '/Resources << /Font << /F0 5 0 R >> >> >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type0 /BaseFont /KozMinPro6N-Regular ' +
        '/Encoding /90ms-RKSJ-V /DescendantFonts [6 0 R] >>',
      '<< /Type /Font /Subtype /CIDFontType0 /BaseFont /KozMinPro6N-Regular /DW 1000 ' +
        '/CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 6 >> ' +
        '/FontDescriptor 7 0 R >>',
      '<< /Type /FontDescriptor /FontName /KozMinPro6N-Regular /Flags 4 /ItalicAngle 0 ' +
        '/FontBBox [0 0 1000 1000] /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    const file = PdfFile.parse(new TextEncoder().encode(pdf));
    const runs = extractPageText(file, file.pages()[0]!);
    expect(runs.map((r) => r.text)).toEqual(['abc あいう']);
    // §9.4.4 / §9.7.4.3 — and a `…-V` CMap sets its text DOWN the page: the pen
    // advances by `/DW2`'s displacement, one em down by default, not across by
    // the glyph's width. Read as horizontal the two shows in issue11555.pdf
    // both sat on one baseline, the second continuing the first sideways where
    // the file puts it underneath.
    const run = runs[0]!;
    expect(run.endX).toBeCloseTo(run.x, 3);
    expect(run.y - run.endY).toBeCloseTo(7 * 12, 3); // seven glyphs, one em each
  });
});

describe('an annotation the file drew no appearance for (§12.5.5)', () => {
  /** A page whose only content is the annotations given. */
  const annotated = (annots: ReadonlyArray<string>): Uint8Array => {
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [] >> >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Annots [${annots
        .map((_, i) => `${String(i + 4)} 0 R`)
        .join(' ')}] >>`,
      ...annots,
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  const shapesOf = (pdf: Uint8Array): number => {
    const file = PdfFile.parse(pdf);
    return collectPageVectors(file, file.pages()[0]!).vectors.length;
  };

  it('sets a free-text note in the face its /DA names', () => {
    // §12.5.6.6 — a free-text annotation IS its text. bug1865341.pdf's one
    // note, "Załącznik", has no appearance, and the page came back blank.
    const file = PdfFile.parse(
      annotated([
        '<< /Type /Annot /Subtype /FreeText /Rect [20 150 120 170] /DA (/Helv 10 Tf 0 g) ' +
          '/Contents <FEFF005A0061014201050063007A006E0069006B> >>',
      ]),
    );
    const text = extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('');
    expect(text).toBe('Załącznik');
  });

  it('reads a right-to-left line with a full stop in it in reading order', () => {
    // A line of Arabic painted glyph by glyph stands in visual order, and one
    // with a full stop in it is MIXED: left as painted, every such line of
    // freetext_no_appearance.pdf read back to front.
    const file = PdfFile.parse(
      annotated([
        '<< /Type /Annot /Subtype /FreeText /Rect [20 150 180 170] /DA (/Helv 10 Tf 0 g) ' +
          '/Contents <FEFF064506360649002E0020062506460647> >>',
      ]),
    );
    const text = extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('');
    expect(text).toBe('\u0645\u0636\u0649. \u0625\u0646\u0647');
  });

  it('draws a ticked check box, and nothing for an unticked one', () => {
    // §12.7.4.2 — the state is `/AS`, or `/V` where the widget states none, and
    // `/Off` means nothing is drawn. checkbox_no_appearance.pdf is two boxes
    // and no `/AP` between them; the page reconstructed to nothing at all.
    const on = shapesOf(
      annotated([
        '<< /Type /Annot /Subtype /Widget /FT /Btn /V /Yes /AS /Yes /Rect [30 140 70 180] >>',
      ]),
    );
    const off = shapesOf(
      annotated([
        '<< /Type /Annot /Subtype /Widget /FT /Btn /V /Off /AS /Off /Rect [90 140 130 180] >>',
      ]),
    );
    expect(on).toBeGreaterThan(0);
    expect(off).toBe(0);
  });

  it('draws a text markup where the page has no words to carry it', () => {
    // §12.5.6.10 — a markup normally goes ON the runs it covers. bug1538111.pdf
    // has none: four of them over an empty page, and skipped as marks about
    // text that is not there the page came back blank.
    const marked = shapesOf(
      annotated([
        '<< /Type /Annot /Subtype /Highlight /C [1 1 0] /Rect [20 100 180 120] ' +
          '/QuadPoints [20 120 180 120 20 100 180 100] >>',
      ]),
    );
    expect(marked).toBeGreaterThan(0);
  });
});

describe('a stream wearing a transport filter (§7.4.2–7.4.5)', () => {
  it('undoes ASCIIHex on the PAGE CONTENT, not only inside an image', () => {
    // asciihexdecode.pdf writes its whole page as `42540A2F46312033302054660A…`
    // — that is `BT /F1 30 Tf …`. The general-purpose filters were passed
    // through on the reasoning that the image decoder undoes them, which is
    // true of an image and false of every other stream a PDF holds, so the
    // page came back blank.
    const inner = 'BT /F1 12 Tf 20 100 Td (Hex) Tj ET';
    const hex = `${[...inner].map((c) => c.charCodeAt(0).toString(16).padStart(2, '0')).join('')}>`;
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R ' +
        '/Resources << /Font << /F1 5 0 R >> >> >>',
      `<< /Length ${String(hex.length)} /Filter /ASCIIHexDecode >>\nstream\n${hex}\nendstream`,
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    const file = PdfFile.parse(new TextEncoder().encode(pdf));
    expect(extractPageText(file, file.pages()[0]!).map((r) => r.text)).toEqual(['Hex']);
  });
});

describe('the layers a file turns off (§8.11)', () => {
  /** A page drawing "Shown" bare and "Hidden" inside `/OC /L1 BDC`. */
  const layered = (config: string): Uint8Array => {
    const content =
      'BT /F1 12 Tf 20 100 Td (Shown) Tj ET\n' +
      '/OC /L1 BDC BT /F1 12 Tf 20 60 Td (Hidden) Tj ET EMC';
    const objects = [
      `<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [6 0 R] /D << ${config} >> >> >>`,
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R ' +
        '/Resources << /Font << /F1 5 0 R >> /Properties << /L1 6 0 R >> >> >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
      '<< /Type /OCG /Name (Layer 1) >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  const wordsOf = (config: string): Array<string> => {
    const file = PdfFile.parse(layered(config));
    return extractPageText(file, file.pages()[0]!).map((r) => r.text);
  };

  it('leaves out what the default configuration turns off', () => {
    // §8.11.4.3 — the `/OFF` array names the groups a viewer does not show, and
    // reading them anyway is not a smaller loss than reading none: the hidden
    // layers are drawn OVER the visible one.  issue11144_reduced.pdf keeps
    // three versions of its page on three layers, two of them off, and came
    // back showing text no viewer shows and colours no viewer shows either.
    expect(wordsOf('/OFF [6 0 R]')).toEqual(['Shown']);
  });

  it('shows a group the file says nothing about, and one it turns on', () => {
    expect(wordsOf('')).toEqual(['Shown', 'Hidden']);
    expect(wordsOf('/ON [6 0 R]')).toEqual(['Shown', 'Hidden']);
  });

  it('takes /BaseState /OFF as "all of them, unless named in /ON"', () => {
    expect(wordsOf('/BaseState /OFF')).toEqual(['Shown']);
    expect(wordsOf('/BaseState /OFF /ON [6 0 R]')).toEqual(['Shown', 'Hidden']);
  });
});

describe('a composite font that says nothing about its characters (§9.10.2)', () => {
  /** A page showing two codes in a Type0 font with neither /ToUnicode nor a program. */
  const speechless = (): Uint8Array => {
    const content = 'BT /C0 12 Tf 20 100 Td <000D0007> Tj ET';
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R ' +
        '/Resources << /Font << /C0 5 0 R >> >> >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type0 /BaseFont /AAAAAA+Sub /Encoding /Identity-H ' +
        '/DescendantFonts [6 0 R] >>',
      '<< /Type /Font /Subtype /CIDFontType2 /BaseFont /AAAAAA+Sub /DW 500 ' +
        '/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> ' +
        '/FontDescriptor 7 0 R >>',
      '<< /Type /FontDescriptor /FontName /AAAAAA+Sub /Flags 4 /ItalicAngle 0 ' +
        '/FontBBox [0 0 1000 1000] /Ascent 750 /Descent -250 /CapHeight 700 /StemV 80 >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };

  it('reports the text as unrecoverable rather than returning a blank page', () => {
    // issue11131_reduced.pdf is one line, "Operating Account Consolidated
    // Statement", in a subset whose program carries neither `cmap` nor `post`.
    // Its codes are glyph indices with no way back to text, and decoded to the
    // empty string every run was dropped where it stood — the page came back
    // blank with nothing said about it.
    const doc = Ream.parse(speechless());
    expect(
      doc.losses.some((l) => l.severity === 'dropped' && /map to no character/u.test(l.detail)),
    ).toBe(true);
  });

  it('does not fall back to a C0 control, which is no glyph', () => {
    // A simple font with no `/ToUnicode` and no glyph names falls back to
    // Latin-1, which is a good guess for a text font and a bad one below
    // U+0020: issue11549_reduced.pdf's one line came back as U+0007 through
    // U+0011 and was drawn as six empty boxes over a page that shows nothing,
    // and TAMReview.pdf carried 47,084 control characters into its text.
    const content = 'BT /F1 12 Tf 20 100 Td <0741420B> Tj ET';
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R ' +
        '/Resources << /Font << /F1 5 0 R >> >> >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /TrueType /BaseFont /AAAAAA+Sub /FirstChar 0 /LastChar 255 >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    const file = PdfFile.parse(new TextEncoder().encode(pdf));
    // 0x07 and 0x0B are controls and go; 0x41 and 0x42 are "AB" and stay.
    const text = extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('');
    expect(text.replaceAll('\uFFFD', '')).toBe('AB');
  });

  it('still leaves the replacement character out of the words', () => {
    const doc = Ream.parse(speechless());
    const text = JSON.stringify(doc.flow.body);
    expect(text).not.toContain('�');
  });
});

describe('text colour through a named space (§8.6.8)', () => {
  it('takes a `1 scn` in a /Separation as the ink it is, not as white', () => {
    // The text pass read no `/ColorSpace` resources at all, so `cs` found
    // nothing and `scn` said nothing — the colour in force simply stood.
    // TAMReview.pdf fills its figure boxes white and then sets their labels in
    // `/Cs8 cs 1 scn`, a `/Separation` whose full tint is black: the labels
    // came out white on white, invisible on a page that shows them plainly.
    const spot =
      '[/Separation /Black /DeviceGray << /FunctionType 2 /Domain [0 1] ' +
      '/C0 [1] /C1 [0] /N 1 >>]';
    const content = '1 1 1 rg 0 0 200 100 re f BT /F0 12 Tf 20 40 Td /Cs cs 1 scn (Ink) Tj ET';
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] /Contents 4 0 R ' +
        `/Resources << /Font << /F0 5 0 R >> /ColorSpace << /Cs ${spot} >> >> >>`,
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    const file = PdfFile.parse(new TextEncoder().encode(pdf));
    const run = extractPageText(file, file.pages()[0]!).find((r) => r.text.includes('Ink'));
    expect(run).toBeDefined();
    // Tint 1 through this transform is grey 0, which is black.
    expect(run?.colorHex).toBe('000000');
  });
});

describe('the same text struck twice (§9.4.3)', () => {
  it('reads a re-struck line once, not once per strike', () => {
    // A page with no bold face to hand fakes one by drawing its text several
    // times a fraction of a point apart. bug900822.pdf draws one line FOUR
    // times — twice 0.16pt apart across, twice 0.32pt apart down — and read as
    // four lines its letters came back interleaved: "TTTTeeeesssstttt" where
    // the page shows "Test test".
    const strikes = [
      '20 40 Td (Test) Tj',
      '1 0 0 1 20.16 40 Tm (Test) Tj',
      '1 0 0 1 20 39.68 Tm (Test) Tj',
      '1 0 0 1 20.16 39.68 Tm (Test) Tj',
    ].join(' ');
    const runs = runsOf(`BT /F0 16 Tf ${strikes} ET`);
    expect(runs.map((r) => r.text)).toEqual(['Test']);
  });

  it('keeps a letter the page really does repeat', () => {
    // The tolerance is well inside the advance of even the narrowest letter,
    // so "ll" is two letters and not one struck twice.
    const runs = runsOf('BT /F0 16 Tf 20 40 Td (l) Tj 1 0 0 1 24 40 Tm (l) Tj ET');
    expect(runs.map((r) => r.text)).toEqual(['l', 'l']);
  });
});

/** The runs a one-page PDF of this content stream yields. */
function runsOf(content: string): Array<TextRun> {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] /Contents 4 0 R ' +
      '/Resources << /Font << /F0 5 0 R >> >> >>',
    `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ];
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
  const file = PdfFile.parse(new TextEncoder().encode(pdf));
  return extractPageText(file, file.pages()[0]!);
}

describe('a composite font that names a system face and embeds nothing (§9.7.4)', () => {
  /** A page showing `hex` in a non-embedded TrueType CIDFont named `face`. */
  const shown = (face: string, hex: string): string | undefined => {
    const content = `BT /F0 12 Tf 10 30 Td <${hex}> Tj ET`;
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 50] /Contents 4 0 R ' +
        '/Resources << /Font << /F0 5 0 R >> >> >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      `<< /Type /Font /Subtype /Type0 /BaseFont /${face} /Encoding /Identity-H /DescendantFonts [6 0 R] >>`,
      `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${face} ` +
        '/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor 7 0 R >>',
      `<< /Type /FontDescriptor /FontName /${face} /Flags 32 /Ascent 764 /Descent -206 ` +
        '/CapHeight 727 /ItalicAngle 0 /StemV 80 /FontBBox [-550 -303 1707 1072] >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\nstartxref\n${String(xref)}\n%%EOF\n`;
    const file = PdfFile.parse(new TextEncoder().encode(pdf));
    return extractPageText(file, file.pages()[0]!)[0]?.text;
  };

  it('reads its codes as the glyph order the core faces share', () => {
    // issue11242_reduced.pdf shows "VAT Code" in a Verdana it does not embed,
    // with no /ToUnicode: its codes are glyph indices into the system face,
    // whose first 258 glyphs stand in the standard Macintosh order. Read as
    // characters they are "9$7&RGH"; read as nothing, the page came back blank.
    expect(shown('Verdana', '0039002400370026')).toBe('VATC');
    expect(shown('Verdana-Bold', '00030039')).toBe(' V');
  });

  it('leaves a face nobody knows unread', () => {
    // Its glyph order is its own, and guessing at it is inventing text.
    expect(shown('SomeFoundryFace', '0039002400370026')).not.toBe('VATC');
  });
});

describe('an accent struck over a letter (§9.4.3)', () => {
  /** "naïve" in Helvetica as TeX sets it: the dieresis, and a dotless i drawn back under it. */
  const accentedPdf = (under: string): Uint8Array => {
    const content =
      'BT /F1 12 Tf 1 0 0 1 72 720 Tm (na) Tj ' +
      `1 0 0 1 85.34 720 Tm (\\310) Tj 1 0 0 1 ${under} 720 Tm (\\365ve) Tj ET`;
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] ' +
        '/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
      `<< /Length ${String(content.length)} >>\nstream\n${content}\nendstream`,
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ];
    let pdf = '%PDF-1.7\n';
    const offsets: Array<number> = [];
    objects.forEach((body, i) => {
      offsets.push(pdf.length);
      pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
    for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
    pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
    pdf += `startxref\n${String(xref)}\n%%EOF\n`;
    return new TextEncoder().encode(pdf);
  };
  const textOf = (pdf: Uint8Array): string => {
    const file = PdfFile.parse(pdf);
    return extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('');
  };

  it('composes it with the letter the pen was taken back to', () => {
    // comments.pdf's "naïve" came back "na¨ıve", the accent a character of
    // the word and the i without its dot.
    expect(textOf(accentedPdf('85.34'))).toBe('na\u00efve');
  });

  it('leaves an accent the pen moved on from as it stands', () => {
    expect(textOf(accentedPdf('89.34'))).toBe('na\u00a8\u0131ve');
  });
});
