import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.11 w:framePr w:vAnchor="text" — where Word for Mac sets a frame
// anchored to the text, and the lines around it (probes fn-fr fL, fn-fr6
// gA–gF and fn-fr8 nA–nG, Arial 11). The frame stands where the flow has
// reached when its paragraph comes, its w:y below, and takes no room in the
// flow: two notBeside frames in a row stand at the same place. Every line
// within its w:vSpace is set around it, the lines set BEFORE it included:
// beside it where it lets text stand there, below it where not, the frame
// staying put. And the next frame stands where those lines leave the flow.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const NO_SPACE = '<w:spacing w:before="0" w:after="0"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr>${NO_SPACE}${pPr}</w:pPr>${text ? t(text) : ''}</w:p>`;
const SHD = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, i) => `${tag}${String(i + 1)} lorem ipsum dolor`).join(' ');
const BODY = p(words('A', 40));

/** A frame anchored to the text at the margin, w:x 0, of the width, y, height and wrap given. */
const frame = (text: string, attrs: string): string =>
  `<w:p><w:pPr><w:framePr ${attrs} w:hAnchor="margin" w:vAnchor="text" w:x="0"/>${NO_SPACE}${SHD}</w:pPr>${t(text)}</w:p>`;
const notBeside = (width: number, y: number, vSpace: number): string =>
  `w:w="${String(width)}" w:h="720" w:hRule="exact" w:wrap="notBeside" w:vSpace="${String(vSpace)}" w:y="${String(y)}"`;

interface Item {
  readonly type: string;
  readonly y: number;
  readonly height: number;
  readonly fillColorHex?: string;
  readonly baselineY?: number;
  readonly originX?: number;
  readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}

function pagesOf(body: string): Array<ReadonlyArray<Item>> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages.map((page) => page.commands as unknown as ReadonlyArray<Item>);
}

const itemsOf = (body: string): ReadonlyArray<Item> => pagesOf(body)[0]!;

/** The frames' shading, top and foot (y down), in the order painted. */
const framesOf = (items: ReadonlyArray<Item>): Array<{ top: number; foot: number }> =>
  items
    .filter((c) => c.type === 'fill' && c.fillColorHex?.toUpperCase() === 'D9D9D9')
    .map((c) => ({ top: c.y, foot: c.y + c.height }));

const textOf = (c: Item): string =>
  (c.line?.tokens ?? []).map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
/** The lines whose text starts with `start`, in order. */
const linesStarting = (items: ReadonlyArray<Item>, start: string): Array<Item> =>
  items.filter((c) => c.type === 'line' && textOf(c).startsWith(start));

// The page's line: its pitch and where its baseline stands below its top.
const plain = itemsOf(BODY).filter((c) => c.type === 'line');
const LINE = plain[1]!.baselineY! - plain[0]!.baselineY!;
const ASCENT = plain[0]!.baselineY! - 72;

describe('a frame anchored to the text (§17.3.1.11 w:vAnchor="text")', () => {
  it('stands where the flow has reached, two notBeside frames in a row at the same place', () => {
    // gC: two frames 36 pt tall and 14.4 pt off the text, then a paragraph.
    const items = itemsOf(
      frame('First', notBeside(2880, 0, 288)) + frame('Second', notBeside(4320, 0, 288)) + BODY,
    );
    expect(framesOf(items)).toEqual([
      { top: 72, foot: 108 },
      { top: 72, foot: 108 },
    ]);
    expect(linesStarting(items, 'A1')[0]!.baselineY).toBeCloseTo(108 + 14.4 + ASCENT, 6);
  });

  it('stands its w:y below, and the lines above its room stay', () => {
    // gF: the frames 28.4 pt down: the paragraph's lines that end above them
    // stand there (two of Word's Arial 11 lines), and the rest of it goes on
    // below them.
    const items = itemsOf(
      frame('First', notBeside(2880, 568, 0)) + frame('Second', notBeside(4320, 568, 0)) + BODY,
    );
    expect(framesOf(items)[0]!.top).toBeCloseTo(100.4, 6);
    expect(framesOf(items)[0]!.foot).toBeCloseTo(136.4, 6);
    const lines = items.filter(
      (c) => c.type === 'line' && !['First', 'Second'].includes(textOf(c).trim()),
    );
    const above = Math.floor((100.4 - 72) / LINE);
    expect(above).toBeGreaterThan(0);
    for (let k = 0; k < above; k++) {
      expect(lines[k]!.baselineY).toBeCloseTo(72 + k * LINE + ASCENT, 6);
    }
    expect(lines[above]!.baselineY).toBeCloseTo(136.4 + ASCENT, 6);
  });

  it('moves the line before it that comes within its w:vSpace on below it', () => {
    // gB: a paragraph of one line, then a notBeside frame 14.4 pt off the
    // text: the frame stands where the paragraph ended, and the paragraph
    // goes on below it.
    const items = itemsOf(p(words('P', 2)) + frame('Frame', notBeside(2880, 0, 288)) + BODY);
    expect(framesOf(items)).toEqual([{ top: 72 + LINE, foot: 72 + LINE + 36 }]);
    const after = 72 + LINE + 36 + 14.4;
    expect(linesStarting(items, 'P1')[0]!.baselineY).toBeCloseTo(after + ASCENT, 6);
    expect(linesStarting(items, 'A1')[0]!.baselineY).toBeCloseTo(after + LINE + ASCENT, 6);
  });

  it('sets the lines before it that come within its w:vSpace beside it', () => {
    // fL: a paragraph of two lines, then a frame text runs around, 14.4 pt
    // off it in Word's Arial 11 lines, 18 pt in these taller ones: the
    // paragraph's lines run beside the frame where it ended.
    const two = words('P', 6);
    const reference = itemsOf(p(two) + BODY).filter((c) => c.type === 'line');
    const natural = reference.findIndex((c) => textOf(c).startsWith('A1'));
    expect(natural).toBe(2);
    const items = itemsOf(
      p(two) +
        frame(
          'Frame',
          'w:w="2880" w:h="1440" w:hRule="exact" w:wrap="around" w:hSpace="288" w:vSpace="360" w:y="0"',
        ) +
        BODY,
    );
    expect(framesOf(items)[0]!.top).toBeCloseTo(72 + natural * LINE, 6);
    expect(linesStarting(items, 'P1')[0]!.originX).toBeCloseTo(216 + 14.4, 6);
  });

  it('stands the next frame where the lines the first moved leave the flow', () => {
    // nA (tdf105035_framePrB's title and authors): an empty paragraph, then
    // two notBeside frames 9.35 pt off the text: the empty line goes on below
    // the first, the second stands under it, and the line goes on below that.
    const ieee = (width: number): string =>
      `w:w="${String(width)}" w:wrap="notBeside" w:vSpace="187" w:y="0"`;
    const items = itemsOf(p('') + frame('Title', ieee(9360)) + frame('Authors', ieee(9072)) + BODY);
    const [title, authors] = framesOf(items);
    expect(title!.top).toBeCloseTo(72 + LINE, 6);
    expect(authors!.top).toBeCloseTo(title!.foot + 9.35 + LINE, 6);
    expect(linesStarting(items, 'A1')[0]!.baselineY).toBeCloseTo(
      authors!.foot + 9.35 + LINE + ASCENT,
      6,
    );
  });
  it("goes on to the next page when it would cross the page's foot, and the text after it with it", () => {
    // nK, nL: a frame 72 pt tall after the page's lines: whether text may
    // stand beside it or not, it stands at the next page's top.
    const all = Array.from({ length: 80 }, (_, i) => p(`Line ${String(i + 1)}`)).join('');
    const plainPage = pagesOf(all)[0]!.filter((c) => c.type === 'line').length;
    const lines = Array.from({ length: plainPage - 2 }, (_, i) => p(`Line ${String(i + 1)}`)).join(
      '',
    );
    for (const wrap of ['notBeside', 'around']) {
      const laid = pagesOf(
        lines +
          frame(
            'Frame',
            `w:w="2880" w:h="1440" w:hRule="exact" w:wrap="${wrap}" w:vSpace="0" w:y="0"`,
          ),
      );
      const page1 = laid[0]!;
      const last = page1.filter((c) => c.type === 'line').at(-1)!;
      const room = 720 - (last.baselineY! - ASCENT + LINE);
      expect(room).toBeLessThan(72);
      expect(framesOf(page1)).toEqual([]);
      const top = framesOf(laid[1]!)[0]!;
      expect(top.top).toBeCloseTo(72, 6);
    }
  });

  it('holds an orphan under it as under text', () => {
    // nM: a frame that fits at the page's foot, then a paragraph whose first
    // line alone would fit under it: widow control moves the line on.
    const all = Array.from({ length: 80 }, (_, i) => p(`Line ${String(i + 1)}`)).join('');
    const plainPage = pagesOf(all)[0]!.filter((c) => c.type === 'line').length;
    const before = Array.from({ length: plainPage - 3 }, (_, i) => p(`Line ${String(i + 1)}`)).join(
      '',
    );
    const exact = (h: number): string =>
      `w:w="2880" w:h="${String(h)}" w:hRule="exact" w:wrap="notBeside" w:vSpace="0" w:y="0"`;
    // The frame two lines tall leaves room for one line of the paragraph after it.
    const h = Math.round(LINE * 2 * 20);
    const held = p(words('A', 40), '<w:widowControl/>');
    const laid = pagesOf(before + frame('Frame', exact(h)) + held);
    expect(framesOf(laid[0]!)).toHaveLength(1);
    expect(laid[0]!.some((c) => c.type === 'line' && textOf(c).startsWith('A1'))).toBe(false);
    expect(linesStarting(laid[1]!, 'A1')).toHaveLength(1);
  });
  it('leaves widow control on under a float that stands wholly above the line', () => {
    // nN: a frame anchored to the page, text around it, at the page's top;
    // at the foot a paragraph whose first line alone would fit: Word moves
    // the line on, as on a page with no frame (nO).
    const all = Array.from({ length: 80 }, (_, i) => p(`Line ${String(i + 1)}`)).join('');
    const plainPage = pagesOf(all)[0]!.filter((c) => c.type === 'line').length;
    const lines = Array.from({ length: plainPage - 1 }, (_, i) => p(`Line ${String(i + 1)}`)).join(
      '',
    );
    const pinned =
      `<w:p><w:pPr><w:framePr w:w="2880" w:h="720" w:hRule="exact" w:wrap="around" w:hAnchor="margin" ` +
      `w:vAnchor="page" w:x="0" w:y="1440"/>${NO_SPACE}${SHD}</w:pPr>${t('Frame')}</w:p>`;
    const held = p(words('A', 40), '<w:widowControl/>');
    const laid = pagesOf(pinned + lines + held);
    expect(framesOf(laid[0]!)).toHaveLength(1);
    expect(laid[0]!.some((c) => c.type === 'line' && textOf(c).startsWith('A1'))).toBe(false);
    expect(linesStarting(laid[1]!, 'A1')).toHaveLength(1);
  });
});
