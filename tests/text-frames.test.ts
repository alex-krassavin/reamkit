import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.11 `w:framePr` — the text beside a frame, as Word for Mac sets it
// (probes in .git/wip-fn-band: fn-fr, fn-fr2–fn-fr5, a frame 1440 or 2880 tw
// wide and 1440 tw tall over Arial 11). Here the lines are exact 20 pt, on a
// Letter page with 1-inch margins: the column runs from x 72 to 540, the
// text from y 72 down, and a frame 72 pt tall stands from 72 to 144.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string, pPr = ''): string => `<w:p><w:pPr>${pPr}${EXACT}</w:pPr>${t(text)}</w:p>`;
const RULES = ['top', 'left', 'bottom', 'right']
  .map((s) => `<w:${s} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`)
  .join('');

/** Up to mode 14 a side of less than an inch stays blank (see framed-tables.test.ts). */
const MODE_15 =
  '<w:compat><w:compatSetting w:name="compatibilityMode" ' +
  'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';

interface Frame {
  readonly x?: number;
  readonly w?: number;
  readonly hSpace?: number;
  readonly vSpace?: number;
  readonly wrap?: 'around' | 'notBeside';
  readonly ruled?: boolean;
}
/** A frame paragraph, `w` twips wide and 1440 tall, at `x` twips from the margin. */
const frame = (f: Frame = {}): string =>
  p(
    'F',
    `<w:framePr w:w="${String(f.w ?? 1440)}" w:h="1440" w:hRule="exact" w:wrap="${f.wrap ?? 'around'}"` +
      (f.hSpace ? ` w:hSpace="${String(f.hSpace)}"` : '') +
      (f.vSpace ? ` w:vSpace="${String(f.vSpace)}"` : '') +
      ` w:hAnchor="margin" w:vAnchor="text" w:x="${String(f.x ?? 0)}" w:y="0"/>` +
      (f.ruled ? `<w:pBdr>${RULES}</w:pBdr>` : ''),
  );
/** The paragraph beside it: `n` words. */
const text = (words: ReadonlyArray<string>): string => p(words.join(' '));
const many = (word: string, n = 120): Array<string> => Array.from({ length: n }, () => word);

interface LineAt {
  readonly text: string;
  readonly x: number;
  readonly baseline: number;
}

function linesOf(body: string, layoutProfile: LayoutProfile = 'word'): Array<LineAt> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT, { settingsXml: MODE_15 })).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  return laid.pages[0]!.commands.filter((c) => c.type === 'line')
    .map((c) => {
      const item = c as unknown as {
        line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
        originX: number;
        baselineY: number;
      };
      return {
        text: item.line.tokens.map((k) => (k.kind === 'text' ? (k.text ?? '') : '')).join(''),
        x: item.originX,
        baseline: item.baselineY,
      };
    })
    .filter((l) => l.text.trim() !== 'F');
}

/** The lines on each baseline, left to right. */
function rows(lines: ReadonlyArray<LineAt>): Array<Array<LineAt>> {
  const out = new Map<number, Array<LineAt>>();
  for (const l of lines) {
    const key = Math.round(l.baseline * 100);
    out.set(key, [...(out.get(key) ?? []), l]);
  }
  return [...out.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([, ls]) => ls.sort((a, b) => a.x - b.x));
}

describe('the text beside a frame (§17.3.1.11 w:framePr)', () => {
  it('stands on both of its sides, w:hSpace off each', () => {
    // A frame from 216 to 288, 288 tw off the text: Word ends the words left
    // of it short of 201.6 and starts those right of it at 302.35 — a twip
    // inside the stand-off, as it does beside every frame that stands in
    // from the column's left edge.
    const all = rows(linesOf(frame({ x: 2880, hSpace: 288 }) + text(many('lorem'))));
    for (const row of all.slice(0, 4)) {
      expect(row.map((l) => l.x)).toEqual([72, expect.closeTo(302.35, 2)]);
    }
    expect(all[4]!.map((l) => l.x)).toEqual([72]);
  });

  it('starts flush with the stand-off beside a frame at the column’s left edge', () => {
    const all = rows(linesOf(frame({ w: 2880, hSpace: 288 }) + text(many('lorem'))));
    expect(all[0]!.map((l) => l.x)).toEqual([expect.closeTo(230.4, 2)]);
  });

  it('fills a side only where it is a quarter inch or more', () => {
    // Word left a side of 360 tw blank and filled one of 361 (probes fZ,
    // fZ1), the text right of the frame a twip inside its edge in both.
    const blank = rows(linesOf(frame({ x: 360 }) + text(many('i'))));
    expect(blank[0]!.map((l) => l.x)).toEqual([expect.closeTo(161.95, 2)]);
    const filled = rows(linesOf(frame({ x: 361 }) + text(many('i'))));
    expect(filled[0]!.map((l) => l.x)).toEqual([72, expect.closeTo(162, 2)]);
  });

  it('leaves a side blank where the next word does not fit it, and goes on beyond the frame', () => {
    // A left side of 28.8 pt (the frame 864 tw in, 288 tw off the text): "i"
    // stands in it, the long word after it does not, and stands right of the
    // frame on the same baseline; the line after opens with a long word, so
    // its left side stays blank (probe fR).
    const words = ['i', ...many('mmmmmm', 60)];
    const all = rows(linesOf(frame({ x: 864, hSpace: 288 }) + text(words)));
    expect(all[0]!.map((l) => [l.x, l.text.trim()])).toEqual([
      [72, 'i'],
      [expect.closeTo(201.55, 2), expect.stringMatching(/^mmmmmm/)],
    ]);
    expect(all[1]!.map((l) => l.x)).toEqual([expect.closeTo(201.55, 2)]);
    expect(all[1]![0]!.baseline - all[0]![0]!.baseline).toBeCloseTo(20, 1);
  });

  it('keeps off both of two that overlap, whichever comes first', () => {
    // From 216, 72 and 144 pt wide: Word begins the words right of the wider.
    const narrow = frame({ x: 2880 });
    const wide = frame({ x: 2880, w: 2880 });
    const beside = (...frames: ReadonlyArray<string>): Array<number> =>
      rows(linesOf(frames.join('') + text(many('lorem'))))[0]!.map((l) => l.x);
    const alone = beside(wide);
    expect(alone[1]!).toBeCloseTo(360, 0);
    expect(beside(narrow, wide)).toEqual(alone);
    expect(beside(wide, narrow)).toEqual(alone);
  });

  it('runs beside it every line within w:vSpace of its foot', () => {
    // 72 to 144, 288 tw off: the line from 152 to 172 is beside it too.
    const besideOf = (vSpace: number): number =>
      rows(linesOf(frame({ w: 2880, vSpace }) + text(many('lorem')))).filter(
        (row) => row[0]!.x > 72,
      ).length;
    expect(besideOf(0)).toBe(4);
    expect(besideOf(288)).toBe(5);
  });

  it('keeps the text under a notBeside frame w:vSpace below it', () => {
    const top = (vSpace: number): number =>
      linesOf(frame({ w: 2880, vSpace, wrap: 'notBeside' }) + text(many('lorem', 10)))[0]!.baseline;
    expect(top(288) - top(0)).toBeCloseTo(14.4, 2);
  });

  it('keeps w:hSpace off its side rules, which stand 1.5 pt out from it', () => {
    // A 1 pt rule round a frame from 72 to 216: Word draws it from 217.5 to
    // 218.5 and starts the text 288 tw past that (probes fY, bA).
    const all = rows(linesOf(frame({ w: 2880, hSpace: 288, ruled: true }) + text(many('lorem'))));
    expect(all[0]!.map((l) => l.x)).toEqual([expect.closeTo(232.9, 2)]);
    const flush = rows(linesOf(frame({ w: 2880, ruled: true }) + text(many('lorem'))));
    expect(flush[0]!.map((l) => l.x)).toEqual([expect.closeTo(218.5, 2)]);
  });

  it('is as high as it is wide under w:hRule exact or atLeast with no w:h', () => {
    // Word for Mac (our probe texf15): 60 pt of a frame 60 wide, 30 of one 30 wide;
    // one of `w:h="0"`, or with neither side stated, goes by its text.
    const beside = (attrs: string, profile?: LayoutProfile): number => {
      const framed = p(
        'F',
        `<w:framePr ${attrs} w:wrap="around" w:hAnchor="margin" w:vAnchor="text" w:x="2880" w:y="0"/>`,
      );
      const all = rows(linesOf(framed + text(many('lorem')), profile));
      return all.findIndex((row) => row.length === 1);
    };
    expect(beside('w:w="2000" w:hRule="exact"')).toBe(5);
    expect(beside('w:w="1000" w:hRule="exact"')).toBe(3);
    expect(beside('w:w="2000" w:hRule="atLeast"')).toBe(5);
    expect(beside('w:w="2000" w:hRule="auto"')).toBe(1);
    expect(beside('w:w="2000"')).toBe(1);
    expect(beside('w:w="2000" w:h="0" w:hRule="exact"')).toBe(1);
    expect(beside('w:hRule="exact"')).toBe(1);
    // LibreOffice knows no such height.
    expect(beside('w:w="2000" w:hRule="exact"', 'libreoffice')).toBe(1);
  });
});
