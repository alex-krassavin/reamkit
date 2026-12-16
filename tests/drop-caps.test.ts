import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §17.3.1.11 `w:dropCap` and §17.3.2.24 `w:position` as Word for Mac sets them
// (probes in .git/wip-fn-band, fn-dc: a W of 46.5 pt over Arial 11 lines).
// Lines here are exact 20 pt and broken by w:br, so the page's arithmetic
// holds whatever the font: a Letter page with 1-inch margins, the text from
// x 72, y 72 down.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const exact = (twips: number): string =>
  `<w:spacing w:before="0" w:after="0" w:line="${String(twips)}" w:lineRule="exact"/>`;
const t = (text: string, rPr = ''): string =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const br = '<w:r><w:br/></w:r>';
const p = (inner: string, pPr = exact(400)): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
/** The paragraph beside the letter: lines "One" to "Five", 20 pt each. */
const anchor = (pPr = ''): string =>
  p(['One', 'Two', 'Three', 'Four', 'Five'].map((w) => t(w)).join(br), exact(400) + pPr);

interface Cap {
  readonly kind?: 'drop' | 'margin';
  readonly hAnchor?: 'text' | 'page';
  readonly hSpace?: number;
  readonly line?: number;
}
/** The letter's paragraph, as Word writes it: a 60 pt W on a line `line` twips tall. */
const cap = (c: Cap = {}): string =>
  p(
    t('W', '<w:sz w:val="120"/>'),
    `<w:keepNext/><w:framePr w:dropCap="${c.kind ?? 'drop'}" w:lines="3"${
      c.hSpace ? ` w:hSpace="${String(c.hSpace)}"` : ''
    } w:wrap="around" w:vAnchor="text" w:hAnchor="${c.hAnchor ?? 'text'}"/>` +
      exact(c.line ?? 1200),
  );

interface Laid {
  readonly pages: ReadonlyArray<{ readonly commands: ReadonlyArray<{ type: string }> }>;
}
interface LineAt {
  readonly text: string;
  readonly x: number;
  readonly baseline: number;
  readonly clip?: { x: number; y: number; width: number; height: number };
}

function layoutOf(body: string): Laid {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

function linesOf(laid: Laid): Array<LineAt> {
  return laid.pages[0]!.commands.filter((c) => c.type === 'line').map((c) => {
    const item = c as unknown as {
      line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
      originX: number;
      baselineY: number;
      clip?: LineAt['clip'];
    };
    return {
      text: item.line.tokens.map((k) => (k.kind === 'text' ? (k.text ?? '') : '')).join(''),
      x: item.originX,
      baseline: item.baselineY,
      ...(item.clip ? { clip: item.clip } : {}),
    };
  });
}

function lineOf(laid: Laid, text: string): LineAt {
  const line = linesOf(laid).find((l) => l.text.trim() === text);
  expect(line, text).toBeDefined();
  return line!;
}

/** The W's width: where the first line beside it starts, with no gap. */
function letterWidth(): number {
  return lineOf(layoutOf(cap() + anchor()), 'One').x - 72;
}

describe('a drop cap (§17.3.1.11 w:dropCap)', () => {
  it('stands at the start of the next paragraph, its lines beside it down to its foot', () => {
    // Word: a frame 3 lines tall keeps the line that starts at its foot beside
    // it too — 4 lines; 1 twip shorter, 3.
    const laid = layoutOf(cap() + anchor());
    const w = letterWidth();
    expect(w).toBeGreaterThan(20);
    expect(lineOf(laid, 'W').x).toBeCloseTo(72, 1);
    for (const word of ['One', 'Two', 'Three', 'Four'])
      expect(lineOf(laid, word).x).toBeCloseTo(72 + w, 1);
    expect(lineOf(laid, 'Five').x).toBeCloseTo(72, 1);
    const shorter = layoutOf(cap({ line: 1199 }) + anchor());
    expect(lineOf(shorter, 'Three').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(shorter, 'Four').x).toBeCloseTo(72, 1);
  });

  it('keeps its hSpace from the text', () => {
    const w = letterWidth();
    const laid = layoutOf(cap({ hSpace: 288 }) + anchor());
    expect(lineOf(laid, 'W').x).toBeCloseTo(72, 1);
    expect(lineOf(laid, 'One').x).toBeCloseTo(72 + w + 14.4, 1);
  });

  it("stands at the column's edge; the lines beside it start at it or at their indent, whichever is further", () => {
    // Word: under an indent of 36 pt and a first line of 18 the W stays at
    // the margin, the first line starts 18 pt past its edge, the next at it,
    // and the lines below it at the indent.
    const w = letterWidth();
    const narrow = layoutOf(cap() + anchor('<w:ind w:left="360" w:firstLine="360"/>'));
    expect(lineOf(narrow, 'W').x).toBeCloseTo(72, 1);
    expect(lineOf(narrow, 'One').x).toBeCloseTo(72 + w + 18, 1);
    expect(lineOf(narrow, 'Two').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(narrow, 'Five').x).toBeCloseTo(90, 1);
    const wide = layoutOf(cap() + anchor('<w:ind w:left="1440"/>'));
    expect(lineOf(wide, 'Two').x).toBeCloseTo(144, 1);
  });

  it('in the margin, measured from the page, stands hSpace short of the text and nothing runs beside it', () => {
    // Word draws a margin drop cap measured from the text as a drop.
    const w = letterWidth();
    const laid = layoutOf(cap({ kind: 'margin', hAnchor: 'page', hSpace: 288 }) + anchor());
    expect(lineOf(laid, 'W').x).toBeCloseTo(72 - 14.4 - w, 1);
    for (const word of ['One', 'Two', 'Five']) expect(lineOf(laid, word).x).toBeCloseTo(72, 1);
    const fromText = layoutOf(cap({ kind: 'margin', hAnchor: 'text' }) + anchor());
    expect(lineOf(fromText, 'W').x).toBeCloseTo(72, 1);
    expect(lineOf(fromText, 'One').x).toBeCloseTo(72 + w, 1);
  });

  it("stands above the next paragraph's space before", () => {
    const flush = layoutOf(p(t('Before')) + cap() + anchor());
    const spaced = layoutOf(
      p(t('Before')) +
        cap() +
        p(t('One') + br + t('Two'), exact(400).replace('w:before="0"', 'w:before="240"')),
    );
    expect(lineOf(spaced, 'W').baseline).toBeCloseTo(lineOf(flush, 'W').baseline, 1);
    expect(lineOf(spaced, 'One').baseline - lineOf(flush, 'One').baseline).toBeCloseTo(12, 1);
  });

  it('is cut down to the foot of the last line beside it, or to its own', () => {
    // Word clips the letter, each edge out to the whole point: a descender
    // below the frame stops at the next line.
    const w = letterWidth();
    const clip = lineOf(layoutOf(cap({ hSpace: 288 }) + anchor()), 'W').clip;
    expect(clip).toBeDefined();
    expect(clip!.x).toBe(Math.floor(72 - 14.4));
    expect(clip!.x + clip!.width).toBe(Math.ceil(72 + w + 14.4));
    expect(clip!.y).toBe(72);
    expect(clip!.y + clip!.height).toBe(72 + 80);
    const margin = lineOf(layoutOf(cap({ kind: 'margin', hAnchor: 'page' }) + anchor()), 'W').clip;
    expect(margin!.y + margin!.height).toBe(72 + 60);
  });

  it('is read and written back', () => {
    const body =
      cap({ hSpace: 288 }) +
      p(t('Low', '<w:position w:val="-9"/>') + t('High', '<w:position w:val="6"/>'));
    const xml = strFromU8(
      unzipSync(writeDocx(readDocx(buildDocxFromBody(body + SECT)).doc).bytes)[
        'word/document.xml'
      ]!,
    );
    expect(xml).toMatch(/<w:framePr [^>]*w:dropCap="drop"/);
    expect(xml).toMatch(/<w:framePr [^>]*w:lines="3"/);
    expect(xml).toContain('<w:position w:val="-9"/>');
    expect(xml).toContain('<w:position w:val="6"/>');
  });
});

describe('raised and lowered text (§17.3.2.24 w:position)', () => {
  // Word grows a line's ascent by a raise and its descent by a lowering,
  // point for point (Arial 11, 2 to 10 pt either way).
  const auto = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
  const para = (rPr: string): string =>
    p(t('Top') + t(' moved', rPr), auto) + p(t('Next'), auto) + p(t('Last'), auto);
  const pitch = (laid: Laid): { first: number; second: number } => ({
    first: lineOf(laid, 'Next').baseline - lineOf(laid, 'Top moved').baseline,
    second: lineOf(laid, 'Last').baseline - lineOf(laid, 'Next').baseline,
  });

  it('a raise makes its line taller above, a lowering below', () => {
    const plain = pitch(layoutOf(para('')));
    const raised = layoutOf(para('<w:position w:val="20"/>'));
    // The raise moves the line's own baseline down by 10: it is measured
    // against the line above, which here is none — the page top.
    expect(
      lineOf(raised, 'Top moved').baseline - lineOf(layoutOf(para('')), 'Top moved').baseline,
    ).toBeCloseTo(10, 1);
    expect(pitch(raised).first).toBeCloseTo(plain.first, 1);
    const lowered = pitch(layoutOf(para('<w:position w:val="-20"/>')));
    expect(lowered.first - plain.first).toBeCloseTo(10, 1);
    expect(lowered.second).toBeCloseTo(plain.second, 1);
  });
});
