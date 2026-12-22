/**
 * The bidi embeddings, overrides and isolates in a document's own text, as
 * Word for Mac and LibreOffice 26.8 draw them (our probe emb1, 21.12): an
 * override's opening and closing characters stand with the text before them,
 * Word knows no isolates and reckons each with the character before it, and
 * neither renderer's PDF has an embedding's characters, where LibreOffice's
 * keeps the isolates at no width.
 */
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { computeBidi, reorderVisual } from '@/core/bidi/algorithm';
import { hasBidiCharacters, segmentLevels } from '@/core/bidi';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { createFontMeasure } from '@/core/font/measure';
import { parseTtf } from '@/core/font/ttf-parser';
import { clearFontCache } from '@/core/fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ARIMO_BYTES = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const ARIMO = parseTtf(ARIMO_BYTES);

const ch = (cp: number): string => String.fromCharCode(cp);
const [LRE, RLE, PDF, LRO, RLO] = [0x202a, 0x202b, 0x202c, 0x202d, 0x202e].map(ch);
const [LRI, FSI, PDI] = [0x2066, 0x2068, 0x2069].map(ch);
/** Hebrew letters by Latin stand-ins: "abgdhv" → א ב ג ד ה ו. */
const he = (s: string): string => [...s].map((c) => ch(0x05d0 + 'abgdhv'.indexOf(c))).join('');
const CONTROLS = /[\u202A-\u202E\u2066-\u2069\u200B]/gu;

/** The text drawn left to right by `levels`, without the controls. */
const visual = (text: string, levels: ReadonlyArray<number>): string => {
  const cps = [...text];
  return reorderVisual(levels)
    .map((i) => cps[i]!)
    .join('')
    .replace(CONTROLS, '');
};

describe('an embedding or override in the bidi algorithm', () => {
  it("stands with the text before it, as UAX #9's retained characters do", () => {
    // Word and LibreOffice: "ו גדה בא", the Hebrew one run with the override
    // inside it. At its own level the LRO cut the run in two.
    const text = `${he('ab')}${LRO}${he('gdh')}${PDF}${he('v')}`;
    const { levels } = computeBidi(
      [...text].map((c) => c.codePointAt(0)!),
      'ltr',
    );
    expect(visual(text, levels)).toBe(he('vgdhba'));
  });

  it('brings a paragraph of Latin alone to the algorithm', () => {
    for (const c of [RLO, RLE, LRE, LRO, PDF, LRI, FSI, PDI]) {
      expect(hasBidiCharacters(`ab${c}cd`)).toBe(true);
    }
    expect(hasBidiCharacters('abcd')).toBe(false);
  });
});

describe('an isolate', () => {
  const text = `ab${FSI}${he('gd')} ef${PDI}gh`;
  it('is no isolate to Word: it stands with the character before it', () => {
    // Word draws "ab דג ef gh", the Hebrew turned on its own.
    expect(visual(text, segmentLevels([{ text }], 'ltr', 'word'))).toBe(`ab${he('dg')} efgh`);
  });
  it('isolates under UAX #9, as LibreOffice draws it', () => {
    expect(visual(text, segmentLevels([{ text }], 'ltr', 'plain'))).toBe(`abef ${he('dg')}gh`);
  });
});

/** The first line's tokens of a paragraph of `text` in Arimo. */
const lineOf = (text: string, profile: LayoutProfile) => {
  const docx = buildDocxFromBody(`<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`);
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: ARIMO_BYTES }),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  const line = laid.pages[0]!.commands.find((c) => c.type === 'line') as unknown as {
    line: { tokens: ReadonlyArray<{ kind: string; text?: string; bidiLevel: number }> };
  };
  return line.line.tokens;
};

describe('an override in a paragraph of Latin', () => {
  for (const profile of ['ream', 'word', 'libreoffice'] as const) {
    it(`sets the text it overrides right to left, under '${profile}'`, () => {
      const tokens = lineOf(`ab${RLO}cde${PDF}fg`, profile);
      const cde = tokens.find((t) => t.text?.includes('cde'));
      expect(cde?.bidiLevel).toBe(1);
    });
  }
});

/** The levels of the Latin letters of a `w:bidi` paragraph of `text`, letter by letter. */
const latinLevels = (text: string, profile: LayoutProfile, rtlRun = false): string => {
  const rPr = rtlRun ? '<w:rPr><w:rtl/></w:rPr>' : '';
  const docx = buildDocxFromBody(
    `<w:p><w:pPr><w:bidi/></w:pPr><w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
  );
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: ARIMO_BYTES }),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  const line = laid.pages[0]!.commands.find((c) => c.type === 'line') as unknown as {
    line: { tokens: ReadonlyArray<{ text?: string; bidiLevel: number }> };
  };
  return line.line.tokens
    .flatMap((t) =>
      [...(t.text ?? '')].filter((c) => /[a-z]/u.test(c)).map((c) => `${c}${t.bidiLevel}`),
    )
    .join(' ');
};

describe("an RLO in a w:bidi paragraph's run without w:rtl", () => {
  // Word for Mac sets "ab RLO cde PDF fg" there as written, where UAX #9
  // reverses "cde" (our probes emb1 to emb4, 21.12).
  it("overrides nothing under 'word' where what it holds has no right-to-left letter", () => {
    expect(latinLevels(`ab${RLO}cde${PDF}fg`, 'word')).toBe('a2 b2 c2 d2 e2 f2 g2');
    expect(latinLevels(`ab${RLO}cde`, 'word')).toBe('a2 b2 c2 d2 e2');
    // The LRE around it stays, an even level, and sets its Latin as written.
    expect(latinLevels(`ab${LRE}c${RLO}de${PDF}f${PDF}g`, 'word')).toBe('a2 b2 c4 d4 e4 f4 g2');
  });

  it("overrides what it holds under 'word' where that has a Hebrew letter, or in a w:rtl run", () => {
    expect(latinLevels(`ab${RLO}c${he('gd')}e${PDF}fg`, 'word')).toBe('a2 b2 c3 e3 f2 g2');
    expect(latinLevels(`ab${RLO}cde${PDF}fg`, 'word', true)).toMatch(/c3 d3 e3/u);
  });

  it("overrides it under 'ream' and 'libreoffice', as UAX #9 does", () => {
    for (const profile of ['ream', 'libreoffice'] as const) {
      expect(latinLevels(`ab${RLO}cde${PDF}fg`, profile)).toBe('a2 b2 c3 d3 e3 f2 g2');
    }
  });
});

describe('the controls in the measure', () => {
  const plain = createFontMeasure(ARIMO, true, ARIMO, 'drawn');
  const word = createFontMeasure(ARIMO, true, ARIMO, 'word');
  const lo = createFontMeasure(ARIMO, true, ARIMO, 'libreoffice');
  it('leaves the embeddings out under Word and LibreOffice', () => {
    for (const c of [LRE, RLE, PDF, LRO, RLO]) {
      for (const m of [word, lo]) {
        expect(m.encodeTextAsCidHex(`ab${c}cd`)).toBe(m.encodeTextAsCidHex('abcd'));
      }
    }
  });
  it('draws the isolates at no width under LibreOffice, and as the face has them under Word', () => {
    expect(plain.textWidthPt(`ab${LRI}cd`, 12)).toBeGreaterThan(plain.textWidthPt('abcd', 12));
    expect(word.textWidthPt(`ab${LRI}cd`, 12)).toBe(plain.textWidthPt(`ab${LRI}cd`, 12));
    expect(lo.textWidthPt(`ab${LRI}cd`, 12)).toBeCloseTo(lo.textWidthPt('abcd', 12), 6);
    expect(lo.encodeTextAsCidHex(`ab${LRI}cd`)).not.toBe(lo.encodeTextAsCidHex('abcd'));
  });
});

/** The width of the line a run of `text` in `face`, 12 pt, is set as. */
const widthIn = (face: string, text: string, profile: LayoutProfile): number => {
  const docx = buildDocxFromBody(
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="24"/></w:rPr>` +
      `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
  );
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: ARIMO_BYTES }),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  const line = laid.pages[0]!.commands.find((c) => c.type === 'line') as unknown as {
    line: { tokens: ReadonlyArray<{ widthPt: number }> };
  };
  return line.line.tokens.reduce((sum, t) => sum + t.widthPt, 0);
};

describe("an isolate's character under 'word'", () => {
  // Word knows it as no isolate, and draws it as the face its slot names
  // draws it (our probes iso1 and emb1, 21.12): Times New Roman's and Tahoma's
  // own glyph an em wide, and in any other face of Word's the face's missing
  // glyph, at the width Word draws that at. Arimo has it, a bar 0.8 em wide.
  const isolate = (face: string, profile: LayoutProfile = 'word'): number =>
    widthIn(face, `ab${LRI}cd${PDI}ef`, profile) - widthIn(face, 'abcdef', profile);

  it('is an em wide in Times New Roman and Tahoma, which have it', () => {
    expect(isolate('Times New Roman')).toBeCloseTo(24, 4);
    expect(isolate('Tahoma')).toBeCloseTo(24, 4);
  });

  it("is the face's missing glyph in any other face of Word's", () => {
    expect(isolate('Arial')).toBeCloseTo(18, 4);
    expect(isolate('Calibri')).toBeCloseTo((2 * 12 * 1038) / 2048, 4);
    expect(isolate('Verdana')).toBeCloseTo(24, 4);
  });

  it("is Cambria's missing glyph in a name Word reads as Cambria, and Arimo's under 'ream'", () => {
    // Word set 'Zqx Unheard Sans' in Cambria, and its isolates 7.9 pt wide.
    expect(isolate('Zqx Unheard Sans')).toBeCloseTo((2 * 12 * 1348) / 2048, 4);
    expect(isolate('Arial', 'ream')).toBeCloseTo(2 * 12 * 0.8, 1);
    expect(isolate('Times New Roman', 'ream')).toBeCloseTo(2 * 12 * 0.8, 1);
  });
});

/** The text layer of a paragraph of `text` in Arial. */
const readBack = async (text: string, profile: LayoutProfile): Promise<string> => {
  clearFontCache();
  const docx = buildDocxFromBody(
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>' +
      `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
  );
  const pdf = await Ream.parse(docx).convert('pdf', {
    fonts: { regular: ARIMO_BYTES },
    layoutProfile: profile,
  });
  return new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
};

describe('the controls in the text layer', () => {
  const text = `ab${RLE}cd${PDF}ef gh${LRI}ij${PDI}kl`;
  it("has no embedding under 'word' and 'libreoffice', as neither renderer's PDF has", async () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      expect(await readBack(text, profile)).not.toMatch(/[\u202A-\u202E]/u);
    }
  });
  it("keeps the isolates under 'libreoffice', and every control under 'ream'", async () => {
    expect(await readBack(text, 'libreoffice')).toContain(`gh${LRI}ij${PDI}kl`);
    const ream = await readBack(text, 'ream');
    expect(ream).toContain(RLE);
    expect(ream).toContain(LRI);
  });
});

/** The runs of the first paragraph of a body. */
const runsOf = (body: string) => {
  const first = Ream.parse(buildDocxFromBody(body)).flow.body[0];
  return first?.kind === 'paragraph' ? first.paragraph.runs : [];
};
const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

describe('w:dir and w:bdo, the embedding and the override written as elements', () => {
  it('reads the runs they hold, between the characters they stand for', () => {
    const runs = runsOf(`<w:p>${r('ab')}<w:bdo w:val="rtl">${r('cde')}</w:bdo>${r('fg')}</w:p>`);
    expect(runs.map((run) => run.text)).toEqual(['ab', RLO, 'cde', PDF, 'fg']);
    expect(runs.map((run) => run.bidiElement === true)).toEqual([false, true, false, true, false]);
    const dir = runsOf(`<w:p><w:dir w:val="ltr">${r('x')}${r('y')}</w:dir></w:p>`);
    expect(dir.map((run) => run.text)).toEqual([LRE, 'x', 'y', PDF]);
    const rtl = runsOf(`<w:p><w:dir w:val="rtl">${r('x')}</w:dir></w:p>`);
    expect(rtl.map((run) => run.text)).toEqual([RLE, 'x', PDF]);
  });

  it('keeps the text of one with no direction it knows', () => {
    // tdf119143.docx lost the half of its paragraph a w:dir holds.
    expect(runsOf(`<w:p>${r('ab')}<w:dir>${r('cd')}</w:dir></w:p>`).map((run) => run.text)).toEqual(
      ['ab', 'cd'],
    );
  });

  for (const profile of ['ream', 'word'] as const) {
    it(`sets them as the characters typed under '${profile}', as Word does`, () => {
      const docx = buildDocxFromBody(
        `<w:p>${r('ab')}<w:bdo w:val="rtl">${r('cde')}</w:bdo>${r('fg')}</w:p>`,
      );
      const flow = Ream.parse(docx).flow;
      const laid = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes({ regular: ARIMO_BYTES }),
        ...flowRenderOptions(flow),
        layoutProfile: profile,
      });
      const line = laid.pages[0]!.commands.find((c) => c.type === 'line') as unknown as {
        line: { tokens: ReadonlyArray<{ text?: string; bidiLevel: number }> };
      };
      expect(line.line.tokens.find((t) => t.text?.includes('cde'))?.bidiLevel).toBe(1);
    });
  }

  it("leaves their direction out under 'libreoffice', as LibreOffice does", () => {
    const docx = buildDocxFromBody(
      `<w:p>${r('ab')}<w:bdo w:val="rtl">${r('cde')}</w:bdo>${r('fg')}</w:p>`,
    );
    const flow = Ream.parse(docx).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ regular: ARIMO_BYTES }),
      ...flowRenderOptions(flow),
      layoutProfile: 'libreoffice',
    });
    const line = laid.pages[0]!.commands.find((c) => c.type === 'line') as unknown as {
      line: { tokens: ReadonlyArray<{ text?: string; bidiLevel: number }> };
    };
    const text = line.line.tokens.map((t) => t.text ?? '').join('');
    expect(text).toBe('abcdefg');
    expect(line.line.tokens.every((t) => t.bidiLevel === 0)).toBe(true);
  });
});
