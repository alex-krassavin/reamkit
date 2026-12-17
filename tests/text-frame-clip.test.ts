import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { PageItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.11 — Word for Mac draws a text frame's words cut to the frame, as
// far out each side as text keeps off it, over whole points as it cuts a drop
// cap's letter: a frame exactly 18 pt tall over three lines shows the first,
// the top of the second and nothing of the third (probe fc cA, cut at
// 396–541 × 84–103), a footer's 10 pt frame shows the top of an 18 pt page
// number (cC), and a frame 144 pt wide with an hSpace of 14.4 is cut 14.4 out
// each side (fn-fr fB, 57–231). We drew every frame uncut, so an exact
// frame's last lines ran over the text below it.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const sect = (footer: boolean): string =>
  `<w:sectPr>${footer ? '<w:footerReference w:type="default" r:id="rId11"/>' : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const frame = (attrs: string): string =>
  `<w:framePr ${attrs} w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:y="1"/>`;
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, k) => `${tag}${String(k + 1)} lorem ipsum dolor`).join(' ');

function lay(body: string, footer?: string): ReadonlyArray<PageItem> {
  const raw = buildDocxFromBody(body + sect(footer !== undefined), {
    ...(footer !== undefined ? { footerXml: footer } : {}),
  });
  const flow = Ream.parse(raw).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
}

const lineOf = (items: ReadonlyArray<PageItem>, word: string): TextLineItem =>
  items.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === word),
  )!;

describe('a text frame exactly shorter than its words', () => {
  // 144 pt wide at the column's right (396–540), 18 pt tall, three lines of
  // 11 pt in it, then text that runs beside and below it.
  const items = lay(
    p(words('Z', 3)) +
      p(
        'F1 first framed line F2 second framed line F3 third framed line',
        frame('w:w="2880" w:h="360" w:hRule="exact" w:xAlign="right"'),
      ) +
      p(words('B', 30)),
  );

  it('cuts its lines to the frame over whole points', () => {
    const clip = lineOf(items, 'F1').clip!;
    expect(clip).toBeDefined();
    expect(clip.x).toBe(396);
    expect(clip.width).toBe(541 - 396);
    expect([18, 19]).toContain(clip.height);
    // Every line of the frame shares the one cut.
    expect(lineOf(items, 'F2').clip).toEqual(clip);
  });

  it('leaves its third line outside the cut', () => {
    const clip = lineOf(items, 'F1').clip!;
    const framed = items.filter(
      (c): c is TextLineItem => c.type === 'line' && c.clip !== undefined,
    );
    expect(framed).toHaveLength(3);
    // The last one's baseline less the font's ascent still lies below the
    // cut's foot: nothing of it shows.
    const third = framed.reduce((a, b) => (b.baselineY > a.baselineY ? b : a));
    expect(third.baselineY - 0.75 * 11).toBeGreaterThan(clip.y + clip.height);
  });

  it('leaves the text beside it uncut', () => {
    expect(lineOf(items, 'B1').clip).toBeUndefined();
  });
});

describe('a footer frame exactly shorter than its page number', () => {
  const r18 = '<w:rPr><w:sz w:val="36"/></w:rPr>';
  const items = lay(
    p(words('A', 5)),
    `<w:p><w:pPr>${frame('w:h="200" w:hRule="exact" w:xAlign="right"')}</w:pPr><w:r>${r18}<w:t>7</w:t></w:r></w:p>` +
      '<w:p/>',
  );

  it('cuts the number to the frame’s 10 pt, its foot below the cut', () => {
    const number = lineOf(items, '7');
    const clip = number.clip!;
    expect(clip).toBeDefined();
    expect([10, 11]).toContain(clip.height);
    expect(number.baselineY).toBeGreaterThan(clip.y + clip.height);
  });
});

describe('a text frame that keeps text off its sides', () => {
  // 144 pt wide at the margin, hSpace 14.4: cut at 57.6 → 57 and 230.4 → 231.
  const items = lay(
    p('F1 frame text', frame('w:w="2880" w:h="1440" w:hRule="exact" w:hSpace="288" w:x="0"')) +
      p(words('B', 20)),
  );

  it('cuts its words as far out each side as it keeps text', () => {
    const clip = lineOf(items, 'F1').clip!;
    expect(clip.x).toBe(57);
    expect(clip.width).toBe(231 - 57);
  });
});
