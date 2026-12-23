import { readFileSync } from 'node:fs';

import { buildDocxFromBody } from './build-docx';
import type { Loss } from '@/core/ir';
import type { PageItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// The pages of our probes tfl, tff, ntb and tcm (23.12): 400 by 400 pt, margins
// of 40, every line 20 pt high to the point, so sixteen to a page. A text names
// its place in the document, a letter and a number, and a page is told as the
// runs of them it holds: `r1-10@156` is r1 to r10, the first with its baseline
// 156 pt down the page.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const LINE = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>';

/** A paragraph of one line. */
export const line = (text: string, spacing = LINE): string =>
  `<w:p><w:pPr>${spacing}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** `count` of them, numbered from 1. */
export const lines = (letter: string, count: number, from = 1): string =>
  Array.from({ length: count }, (_, i) => line(letter + String(from + i))).join('');
/** Titles of one line each, kept with the next (§17.3.1.15), `t1` on. */
export const titles = (count: number): string =>
  Array.from({ length: count }, (_, i) => line(`t${String(i + 1)}`, `<w:keepNext/>${LINE}`)).join(
    '',
  );
export const cell = (content: string, tcPr = '', widthPt = 150): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${String(widthPt * 20)}" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
export const row = (cells: string, trPr = ''): string =>
  `<w:tr><w:trPr>${trPr}</w:trPr>${cells}</w:tr>`;
/** `count` rows of one line. */
export const rows = (letter: string, count: number, trPr = '', widthPt = 150): string =>
  Array.from({ length: count }, (_, i) =>
    row(cell(line(letter + String(i + 1)), '', widthPt), trPr),
  ).join('');
/** A table of columns so wide, with no cell margins above or below and no rules but those stated. */
export const table = (
  content: string,
  {
    widths = [150],
    tblPr = '',
    rules = 0,
  }: { widths?: ReadonlyArray<number>; tblPr?: string; rules?: number } = {},
): string => {
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  const borders = sides
    .map((s) => `<w:${s} w:val="single" w:sz="${String(rules * 8)}" w:space="0" w:color="auto"/>`)
    .join('');
  const all = widths.reduce((a, b) => a + b, 0) * 20;
  return (
    `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="${String(all)}" w:type="dxa"/>` +
    (rules > 0 ? `<w:tblBorders>${borders}</w:tblBorders>` : '') +
    '<w:tblLayout w:type="fixed"/></w:tblPr>' +
    `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${String(w * 20)}"/>`).join('')}</w:tblGrid>` +
    `${content}</w:tbl>`
  );
};

const SECTION =
  '<w:sectPr><w:pgSz w:w="8000" w:h="8000"/><w:pgMar w:top="800" w:right="800" w:bottom="800" ' +
  'w:left="800" w:header="200" w:footer="200" w:gutter="0"/></w:sectPr>';

export interface Pages {
  readonly pages: ReadonlyArray<string>;
  readonly losses: ReadonlyArray<Loss>;
  /** All that each page draws. */
  readonly items: ReadonlyArray<ReadonlyArray<PageItem>>;
}

/** The document laid out, each page as the runs of numbered texts on it, down it. */
export const layPages = (
  body: string,
  {
    mode = 15,
    profile = 'word',
    tagged = false,
  }: { mode?: number; profile?: LayoutProfile; tagged?: boolean } = {},
): Pages => {
  const settingsXml =
    '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
    `w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;
  const { flow } = Ream.parse(buildDocxFromBody(body + SECTION, { settingsXml }));
  const losses: Array<Loss> = [];
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
    tagged,
    losses,
  });
  const pages = laid.pages.map((page) => {
    const texts = page.commands
      .flatMap((c) =>
        c.type === 'line'
          ? [
              {
                text: c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join(''),
                x: Math.round(c.originX),
                y: c.baselineY,
              },
            ]
          : [],
      )
      .filter((t) => t.text !== '');
    const runs: Array<{ letter: string; from: number; to: number; x: number; y: number }> = [];
    for (const t of texts) {
      const m = /^(\D+)(\d+)$/.exec(t.text)!;
      const [letter, n] = [m[1]!, Number(m[2])];
      const last = runs.find((r) => r.letter === letter && r.to === n - 1 && r.x === t.x);
      if (last) last.to = n;
      else runs.push({ letter, from: n, to: n, x: t.x, y: t.y });
    }
    return runs
      .sort((a, b) => a.y - b.y || a.x - b.x)
      .map(
        (r) =>
          r.letter +
          (r.from === r.to ? String(r.from) : `${String(r.from)}-${String(r.to)}`) +
          `@${String(Math.round(r.y))}`,
      )
      .join(' ');
  });
  return { pages, losses, items: laid.pages.map((page) => page.commands) };
};
