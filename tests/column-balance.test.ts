import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.6.4 — the columns of a section that a continuous break ends, balanced as
// Word for Mac balances them (our probes in Word): the least height at which
// the lines fill the columns in turn, so that the first columns take the odd
// lines; a paragraph cut only where widow control lets it be; and the band's
// last page evened too, when it runs on from pages before.
//
// Lines here are exact 20 pt: a Letter page with 1-inch margins has 648 pt, 32
// lines a column; columns 0.5 inch apart.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const PAGE =
  '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const LINE = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/**
 * Paragraphs of `sizes[i]` lines each ("Line k.", broken by w:br) in `cols`
 * columns, then a continuous one-column section of one line, "After.".
 */
function layoutOf(cols: number, sizes: ReadonlyArray<number>, widowControl = false) {
  const pPr = `<w:widowControl${widowControl ? '' : ' w:val="0"'}/>${LINE}`;
  let body = '';
  let k = 0;
  for (const [i, n] of sizes.entries()) {
    let inner = t(`Line ${String(++k)}.`);
    for (let j = 1; j < n; j++) inner += `<w:r><w:br/>${t(`Line ${String(++k)}.`).slice(5)}`;
    const sect =
      i === sizes.length - 1
        ? `<w:sectPr>${PAGE}<w:cols w:num="${String(cols)}" w:space="720"/></w:sectPr>`
        : '';
    body += `<w:p><w:pPr>${pPr}${sect}</w:pPr>${inner}</w:p>`;
  }
  body += `<w:p><w:pPr>${pPr}</w:pPr>${t('After.')}</w:p>`;
  body += `<w:sectPr><w:type w:val="continuous"/>${PAGE}<w:cols w:space="720"/></w:sectPr>`;
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

type Laid = ReturnType<typeof layoutOf>;

/** Each page's columns, as the numbers of the lines each holds, left to right. */
function columnsOf(laid: Laid): Array<Array<Array<number>>> {
  return laid.pages.map((page) => {
    const byX = new Map<number, Array<number>>();
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      const line = c as unknown as {
        line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
        originX: number;
      };
      const text = line.line.tokens.map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
      const n = /^Line (\d+)\./u.exec(text);
      if (!n) continue;
      const x = Math.round(line.originX);
      byX.set(x, [...(byX.get(x) ?? []), Number(n[1])]);
    }
    return [...byX.entries()].sort((a, b) => a[0] - b[0]).map(([, lines]) => lines);
  });
}

/** How many lines each column of each page holds. */
const counts = (laid: Laid): Array<Array<number>> =>
  columnsOf(laid).map((page) => page.map((column) => column.length));

/** The baseline of the line that reads `text`, y-down. */
function baselineOf(laid: Laid, text: string): number {
  for (const page of laid.pages) {
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      const line = c as unknown as {
        line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
        baselineY: number;
      };
      const own = line.line.tokens.map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
      if (own === text) return line.baselineY;
    }
  }
  throw new Error(`no line reads ${text}`);
}

describe('balanced columns (§17.6.4) as Word balances them', () => {
  it('give the first column the odd line', () => {
    // 45 lines: 23 and 22. An even share put 22 in the first and 23 in the last.
    const laid = layoutOf(
      2,
      Array.from({ length: 45 }, () => 1),
    );
    expect(counts(laid)).toEqual([[23, 22]]);
    // …and the next section starts under the longer column.
    expect(baselineOf(laid, 'After.')).toBeCloseTo(baselineOf(laid, 'Line 23.') + 20, 3);
  });

  it('take the least height that holds the lines, the last column what is left', () => {
    expect(
      counts(
        layoutOf(
          3,
          Array.from({ length: 10 }, () => 1),
        ),
      ),
    ).toEqual([[4, 4, 2]]);
    expect(
      counts(
        layoutOf(
          3,
          Array.from({ length: 7 }, () => 1),
        ),
      ),
    ).toEqual([[3, 3, 1]]);
    expect(
      counts(
        layoutOf(
          3,
          Array.from({ length: 5 }, () => 1),
        ),
      ),
    ).toEqual([[2, 2, 1]]);
  });

  it('cut a paragraph only where widow control lets it be cut', () => {
    // Three paragraphs of three lines: 6 and 3, not 5 and 4 (a paragraph of
    // three cut leaves one line alone) — nor 3 and 6.
    expect(counts(layoutOf(2, [3, 3, 3], true))).toEqual([[6, 3]]);
    expect(counts(layoutOf(2, [3, 3, 3, 3, 3], true))).toEqual([[9, 6]]);
    // Without widow control the same lines are cut anywhere: 5 and 4.
    expect(counts(layoutOf(2, [3, 3, 3]))).toEqual([[5, 4]]);
  });

  it("even the band's last page when it runs on from the pages before", () => {
    // 80 lines: 32 and 32 on the first page, the other 16 eight and eight.
    const laid = layoutOf(
      2,
      Array.from({ length: 80 }, () => 1),
    );
    expect(counts(laid)).toEqual([
      [32, 32],
      [8, 8],
    ]);
  });
});
