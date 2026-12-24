import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { convertXlsxToPdfSync } from '@/core/converter';
import { Ream } from '@/core/converter/ream';
import { FontRegistry, createFontMeasure, parseTtf } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// One long paragraph wraps into many single-spaced lines on the page, so the
// gap between consecutive baselines IS the line height — no inter-paragraph
// spacing in the way. (E-PARITY FP2.)
const docx = buildDocxFromBody(
  `<w:p><w:r><w:t xml:space="preserve">${'word '.repeat(200)}</w:t></w:r></w:p>`,
);

// `flat`: the layout as a document that asks for no line model gets it.
function lineCmds(profile?: LayoutProfile, flat = false): ReadonlyArray<TextLineItem> {
  const flow = Ream.parse(docx).flow;
  const { typesetBy: _asked, ...options } = flowRenderOptions(flow);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...(flat ? options : flowRenderOptions(flow)),
    ...(profile ? { layoutProfile: profile } : {}),
  });
  return laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
}

// Line height = the gap between the 2nd and 3rd baselines (skip line 0, which
// also carries the block's leading-edge offset).
function lineHeightOf(profile?: LayoutProfile, flat = false): number {
  const lines = lineCmds(profile, flat);
  return Math.abs(lines[2]!.baselineY - lines[1]!.baselineY);
}

describe('the sfnt tags a font program may wear', () => {
  it("reads a font whose tag is Apple's `true`, not 0x00010000", () => {
    // Both are TrueType. Rejected outright, the reader could not read the
    // program a file embedded and so could not say what its glyphs were:
    // complex_ttf_font.pdf, PDFJS-7562-reduced.pdf and
    // arial_unicode_en_cidfont.pdf each carry one.
    const apple = new Uint8Array(FONTS.regular);
    apple[0] = 0x74;
    apple[1] = 0x72;
    apple[2] = 0x75;
    apple[3] = 0x65;
    expect(parseTtf(apple).unitsPerEm).toBe(parseTtf(FONTS.regular).unitsPerEm);
  });

  it('still refuses bytes that are no font at all', () => {
    expect(() => parseTtf(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]))).toThrow(/Not a TrueType/u);
  });
});

describe('layoutProfile — metric-derived leading (E-PARITY FP2)', () => {
  const parsed = parseTtf(FONTS.regular);
  const upem = parsed.unitsPerEm;
  const size = lineCmds()[1]!.line.maxFontSizePt; // body font size (same for all)

  const hhea = ((parsed.ascender - parsed.descender + parsed.lineGap) / upem) * size;

  it("default is the 'ream' profile, with the lines the document asks for", () => {
    const def = lineCmds().map((c) => c.baselineY);
    const ream = lineCmds('ream').map((c) => c.baselineY);
    expect(def).toEqual(ream);
    // A Word document asks for Word's lines: a family Word's table does not
    // know stands on the line of the face that draws it…
    expect(lineHeightOf()).toBeCloseTo(hhea, 4);
    // …and a layout nothing asks gets the flat model, 1.2× the font size.
    expect(lineHeightOf(undefined, true)).toBeCloseTo(size * 1.2, 4);
  });

  it("'word' stands lines as Word does whatever the document asks", () => {
    // Asked for nothing, the layout still takes the face's line under the
    // profile (Roboto's hhea line and usWin cell agree; see
    // word-line-heights.test.ts for a family Word's own line is known for).
    expect(lineHeightOf('word', true)).toBeCloseTo(hhea, 4);
    expect(lineHeightOf('word', true)).not.toBeCloseTo(size * 1.2, 2);
  });

  it("'libreoffice' derives leading from the hhea triple", () => {
    const expected = ((parsed.ascender - parsed.descender + parsed.lineGap) / upem) * size;
    expect(lineHeightOf('libreoffice')).toBeCloseTo(expected, 4);
  });
});

describe('the line of a face in LibreOffice', () => {
  const [TOP, SIZE] = [72, 20];
  /** How far under the head of the text two lines have their baselines, in 2048ths of the size. */
  const baselines = (
    family: string,
    profile: LayoutProfile,
    regular = FONTS.regular,
  ): Array<number> => {
    const rPr = `<w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/><w:sz w:val="${String(2 * SIZE)}"/></w:rPr>`;
    const body =
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>' +
      `<w:r>${rPr}<w:t>a</w:t><w:br/><w:t>b</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="9000" w:h="8000"/>` +
      `<w:pgMar w:top="${String(TOP * 20)}" w:right="720" w:bottom="720" w:left="720" w:header="200" w:footer="200"/></w:sectPr>`;
    const { flow } = Ream.parse(buildDocxFromBody(body));
    const { pages } = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ ...FONTS, regular }),
      ...flowRenderOptions(flow),
      layoutProfile: profile,
    });
    return pages[0]!.commands
      .filter((c): c is TextLineItem => c.type === 'line')
      .map(({ baselineY }) => Math.round(((baselineY - TOP) * 2048) / SIZE));
  };

  it('has the face’s gap under the words', () => {
    const { tables, ascender, descender } = parseTtf(FONTS.regular);
    const gapped = new Uint8Array(FONTS.regular);
    // `lineGap` is the fifth field of `hhea`.
    new DataView(gapped.buffer).setInt16(tables.get('hhea')!.offset + 8, 300);
    expect(parseTtf(gapped)).toMatchObject({ lineGap: 300, ascender, descender });
    const step = ascender - descender + 300;
    expect(baselines('No Such Face', 'libreoffice', gapped)).toEqual([ascender, ascender + step]);
  });

  it('is the named face’s own where that is known, whatever face stands in', () => {
    for (const name of ['Calibri', 'Calibri Light', 'Carlito']) {
      expect(baselines(name, 'libreoffice')).toEqual([1536, 1536 + 2500]);
    }
    for (const name of ['Cambria', 'Caladea']) {
      expect(baselines(name, 'libreoffice')).toEqual([1946, 1946 + 2401]);
    }
    // Theirs, not those of the twins, which stand on others of their own.
    for (const name of ['Georgia', 'Gelasio']) {
      expect(baselines(name, 'libreoffice')).toEqual([1878, 1878 + 2327]);
    }
    for (const name of ['Comic Sans MS', 'Comic Relief']) {
      expect(baselines(name, 'libreoffice')).toEqual([2257, 2257 + 2854]);
    }
    // Word has the same height parted otherwise.
    expect(baselines('Calibri', 'word')).toEqual([1950, 1950 + 2500]);
    // …and Candara’s gap over the words.
    expect(baselines('Candara', 'word')).toEqual([1484 + 452, 1484 + 452 + 2500]);
  });
});

describe('ttf-parser exposes vertical metrics (E-PARITY FP2)', () => {
  it('reads the hhea line gap and the OS/2 win/typo verticals', () => {
    const p = parseTtf(FONTS.regular);
    expect(p.lineGap).toBeGreaterThanOrEqual(0);
    const vm = p.vmetrics;
    expect(vm.winAscent).toBeGreaterThan(0);
    expect(vm.winDescent).toBeGreaterThan(0);
    expect(vm.typoAscent).toBeGreaterThan(0);
    expect(vm.typoDescent).toBeLessThan(0); // stored negative
    expect(typeof vm.useTypoMetrics).toBe('boolean');
  });
});

// A paragraph of varied-length words: Knuth-Plass rebalances it differently than
// greedy first-fit, so the two break it into different lines. (E-PARITY FP3.)
const varied = Array.from({ length: 160 }, (_, i) => 'x'.repeat(2 + ((i * 7) % 11))).join(' ');
// A narrow column makes each break decision count, so greedy first-fit and
// total-fit diverge (on a wide page they often coincide). The run states its
// size: under 'word' one that states none is 10 pt, and the profiles would
// break different widths.
const SZ_11 = '<w:rPr><w:sz w:val="22"/></w:rPr>';
const variedDocx = buildDocxFromBody(
  `<w:p><w:r>${SZ_11}<w:t xml:space="preserve">${varied}</w:t></w:r></w:p>` +
    `<w:sectPr><w:pgSz w:w="3200" w:h="20000"/>` +
    `<w:pgMar w:top="720" w:right="360" w:bottom="720" w:left="360"/></w:sectPr>`,
);

function variedLines(profile?: LayoutProfile): ReadonlyArray<TextLineItem> {
  const flow = Ream.parse(variedDocx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  });
  return laid.pages.flatMap((p) => p.commands.filter((c): c is TextLineItem => c.type === 'line'));
}

// Per-line text-token count across the whole paragraph — a fingerprint of where
// the lines break, independent of pagination.
function breakShape(profile?: LayoutProfile): ReadonlyArray<number> {
  return variedLines(profile).map((l) => l.line.tokens.filter((t) => t.kind === 'text').length);
}

// The words, in order, with breaking collapsed away — must be identical whatever
// the breaker does.
function wordsInOrder(profile?: LayoutProfile): string {
  return variedLines(profile)
    .flatMap((l) =>
      l.line.tokens
        .filter((t): t is TextToken => t.kind === 'text' && !t.isSpace)
        .map((t) => t.text),
    )
    .join('|');
}

describe('layoutProfile — greedy line breaking (E-PARITY FP3)', () => {
  it('breaks lines greedily under a profile, unlike default Knuth-Plass', () => {
    // Default stays total-fit…
    expect(breakShape()).toEqual(breakShape('ream'));
    // …and a profile diverges from it (greedy first-fit packs lines differently).
    expect(breakShape('word')).not.toEqual(breakShape('ream'));
  });

  it("'word' and 'libreoffice' share the greedy break structure (leading aside)", () => {
    // Both profiles break greedily; only their leading differs, and leading does
    // not move horizontal break points.
    expect(breakShape('word')).toEqual(breakShape('libreoffice'));
  });

  it('preserves every word and its order regardless of the breaker', () => {
    expect(wordsInOrder('word')).toBe(wordsInOrder('ream'));
    expect(wordsInOrder('libreoffice')).toBe(wordsInOrder('ream'));
  });
});

// A paragraph full of classic kern pairs (A-V, W-A, T-o, Y-a, V-o, …). (FP4.)
const kernRich = Array.from({ length: 40 }, () => 'WAVE AVATAR Tomato Yawn Active Vote Wax').join(
  ' ',
);
const kernDocx = (kern: string): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:r><w:rPr>${kern}<w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${kernRich}</w:t></w:r></w:p>`,
    // Without run defaults Word would take those of its template, which kerns.
    { stylesXml: '<w:docDefaults><w:rPrDefault/></w:docDefaults>' },
  );

// Total width of the word (non-space) tokens — independent of where lines break
// (each word is measured once), so it isolates the kerning difference.
function sumWordWidth(kern: string, profile?: LayoutProfile): number {
  const flow = Ream.parse(kernDocx(kern)).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  });
  let sum = 0;
  for (const page of laid.pages) {
    for (const c of page.commands.filter((x): x is TextLineItem => x.type === 'line')) {
      for (const t of c.line.tokens) if (t.kind === 'text' && !t.isSpace) sum += t.widthPt;
    }
  }
  return sum;
}

describe('layoutProfile — kerning (E-PARITY FP4)', () => {
  it("'word' measures kern-free; the default keeps kerning", () => {
    const p = parseTtf(FONTS.regular);
    const kerned = createFontMeasure(p, true).textWidthPt('AVATAR', 100);
    const unkerned = createFontMeasure(p, false).textWidthPt('AVATAR', 100);
    expect(unkerned).toBeGreaterThan(kerned); // dropping the negative pair kerns widens it
    expect(createFontMeasure(p).textWidthPt('AVATAR', 100)).toBe(kerned); // default = kerned
  });

  it('a Word document is kerned where it asks for it, in every profile', () => {
    for (const profile of ['word', 'ream', 'libreoffice'] as const) {
      const [plain, off, on] = ['', '<w:kern w:val="0"/>', '<w:kern w:val="2"/>'].map((kern) =>
        sumWordWidth(kern, profile),
      ) as [number, number, number];
      expect(off).toBeCloseTo(plain, 6);
      expect(on).toBeLessThan(plain - 1);
    }
  });
});

describe('layoutProfile is a flowing-text knob — xlsx ignores it (E-PARITY FP0)', () => {
  it('xlsx output is byte-identical with and without a layoutProfile', () => {
    // Spreadsheet row heights follow the Calc print model, not font-metric
    // leading, so the profile must not touch xlsx geometry. (Corpus FP0 showed
    // a metric leading regresses Calc parity.)
    const xlsx = buildXlsx({
      rows: [
        ['Name', 'Score'],
        ['Ada', 42],
        ['Lin', 7],
      ],
    });
    const plain = convertXlsxToPdfSync(xlsx, { fonts: FONTS });
    const profiled = convertXlsxToPdfSync(xlsx, { fonts: FONTS, layoutProfile: 'libreoffice' });
    expect(profiled).toEqual(plain);
  });
});
