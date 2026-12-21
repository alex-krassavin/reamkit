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
