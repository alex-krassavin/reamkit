import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { bidiClass } from '@/core/bidi/char-types';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// A paragraph's direction. WordprocessingML states it: a paragraph without
// `w:bidi` (§17.3.1.6), or a .doc paragraph without sprmPFBiDi, runs left to
// right, flush left, whatever letters it starts with; Word and LibreOffice set
// a Hebrew paragraph without it at the left margin (probes bidi1, dirdoc1).
// Ream guessed right to left from the first strong letter in every format. A
// flow that states no direction keeps that guess (UAX #9 P2, P3), and finds
// the right first strong character: RLM is R, and a byte order mark or a word
// joiner is no letter at all.

const here = dirname(fileURLToPath(import.meta.url));
// Arimo has the Hebrew letters.
const registry = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
});
const PROFILES: ReadonlyArray<LayoutProfile> = ['word', 'ream', 'libreoffice'];
const HEBREW = 'אב גד הו';

/** Each line's left and right ends, in page order. */
function lineEnds(flow: FlowDoc, profile: LayoutProfile): Array<{ left: number; right: number }> {
  const laid = layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .map((c) => ({
      left: c.originX,
      right: c.originX + c.line.tokens.reduce((w, t) => w + t.widthPt, 0),
    }));
}

const para = (text: string, pPr = ''): string =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

describe('a .docx paragraph states its direction', () => {
  const flow = Ream.parse(
    buildDocxFromBody(
      para('abc') + para(HEBREW) + para(HEBREW, '<w:bidi/>') + para(`${HEBREW} abc`),
    ),
  ).flow;

  for (const profile of PROFILES) {
    it(`runs left to right, flush left, without w:bidi, under '${profile}'`, () => {
      const [latin, hebrew, bidi, mixed] = lineEnds(flow, profile);
      expect(hebrew!.left).toBeCloseTo(latin!.left, 3);
      expect(mixed!.left).toBeCloseTo(latin!.left, 3);
      // With it, the paragraph stands at the right margin.
      expect(bidi!.left).toBeGreaterThan(latin!.left + 100);
    });
  }
});

describe('a .doc paragraph states its direction', () => {
  // A Latin paragraph for the margin, then Hebrew ones; sprmPFBiDi, sprmPJc80
  // and sprmPJc as Word for Mac writes them (dirdoc1-w.doc): the start of a
  // right-to-left paragraph is the right side of the page, sprmPJc80 2 and no
  // sprmPJc; its end is sprmPJc80 0 and sprmPJc 2.
  const text = `abc\r${HEBREW}\r${HEBREW}\r${HEBREW}\r${HEBREW}\r`;
  const n = HEBREW.length + 1;
  const flowOf = (): FlowDoc =>
    Ream.parse(
      buildDoc([{ text, compressed: false }], {
        paraRuns: [
          { length: 4 },
          { length: n },
          { length: n, jc: 2, bidi: true },
          { length: n, jc: 0, bidi: true, jcLogical: 2 },
          { length: n, jc: 1, bidi: true, jcLogical: 1 },
        ],
      }),
    ).flow;

  for (const profile of PROFILES) {
    it(`runs left to right without sprmPFBiDi, and from its start with it, under '${profile}'`, () => {
      const [latin, plain, start, end, centre] = lineEnds(flowOf(), profile);
      expect(plain!.left).toBeCloseTo(latin!.left, 3);
      expect(start!.left).toBeGreaterThan(latin!.left + 100);
      expect(end!.left).toBeCloseTo(latin!.left, 3);
      expect(centre!.left).toBeGreaterThan(latin!.left + 50);
      expect(centre!.left).toBeLessThan(start!.left - 50);
    });
  }

  it('reads the paragraph right to left', () => {
    const bidi = flowOf().body.flatMap((b) =>
      b.kind === 'paragraph' ? [b.paragraph.properties.bidi === true] : [],
    );
    expect(bidi).toEqual([false, false, true, true, true]);
  });
});

describe('a flow that states no direction', () => {
  // The same document, its paragraphs' direction left unstated.
  const unstated = (body: string): FlowDoc => {
    const { directionStated: _stated, ...flow } = Ream.parse(buildDocxFromBody(body)).flow;
    return flow;
  };

  for (const profile of PROFILES) {
    it(`takes its first strong character's direction under '${profile}'`, () => {
      const [latin, hebrew, mixed, rlm, bom, joiner] = lineEnds(
        unstated(
          para('abc') +
            para(HEBREW) +
            para(`abc ${HEBREW}`) +
            // RLM is a right-to-left mark…
            para('\u200fabc') +
            // …a byte order mark and a word joiner no letters.
            para('\ufeffabc') +
            para(`\u2060${HEBREW}`),
        ),
        profile,
      );
      expect(hebrew!.left).toBeGreaterThan(latin!.left + 100);
      expect(mixed!.left).toBeCloseTo(latin!.left, 3);
      expect(rlm!.left).toBeGreaterThan(latin!.left + 100);
      expect(bom!.left).toBeCloseTo(latin!.left, 3);
      expect(joiner!.left).toBeGreaterThan(latin!.left + 100);
    });
  }
});

describe('the bidi classes of the invisible marks', () => {
  it('has RLM right to left and LRM left to right', () => {
    expect(bidiClass(0x200f)).toBe('R');
    expect(bidiClass(0x200e)).toBe('L');
  });

  it('has the byte order mark, the word joiner and the invisible operators boundary neutral', () => {
    for (const cp of [0xfeff, 0x2060, 0x2061, 0x2062, 0x2063, 0x2064]) {
      expect(bidiClass(cp), cp.toString(16)).toBe('BN');
    }
  });
});
