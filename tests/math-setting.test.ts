// How a formula is set: the room between its characters, the signs drawn for
// typed ones, the shapes of its brackets, accents and arrows, and where its parts
// stand. The room is that of Unicode Technical Note 28, by the author of Office's
// math engine; the rest is what Word for Mac prints (probes fml1 and fml2, 24pt).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { MathBorderBox, MathNode, MathRun } from '@/core/document-model';
import type { MathToken } from '@/layout/page-doc';
import type { MathBox, MathDrawItem } from '@/layout/math-layout';
import type { PathSegment } from '@/core/vector';
import { layoutMath } from '@/layout/math-layout';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { mathChars, mathText } from '@/core/document-model/math-text';
import { mathKind } from '@/layout/math-spacing';

const SIZE = 18;
/** Every character half an em wide. */
const measure = (text: string, size: number): number => [...text].length * size * 0.5;
const run = (text: string, more: Partial<MathRun> = {}): MathRun => ({
  type: 'run',
  text,
  ...more,
});
const row = (...children: ReadonlyArray<MathNode>): MathNode => ({ type: 'row', children });
const lay = (node: MathNode): MathBox => layoutMath(node, { sizePt: SIZE }, measure);
/** The same as a formula on a line of its own. */
const layOwn = (node: MathNode): MathBox => layoutMath(node, { sizePt: SIZE, own: true }, measure);

interface Glyph {
  readonly x: number;
  readonly y: number;
  readonly size: number;
}
/** Where a text stands, and its size, in ems of the formula. */
function glyph(box: MathBox, text: string): Glyph {
  for (const item of box.items)
    if (item.kind === 'glyph' && item.text === text)
      return { x: item.x / SIZE, y: item.y / SIZE, size: item.sizePt / SIZE };
  throw new Error(`no ${text}`);
}

/** The room before each character of a row of single characters, in 1/18 em. */
function room(node: MathNode): Record<string, number> {
  const out: Record<string, number> = {};
  let end = 0;
  for (const item of lay(node).items) {
    if (item.kind !== 'glyph') continue;
    for (const [k, ch] of [...item.text].entries()) {
      const x = item.x + k * SIZE * 0.5;
      out[ch] = Math.round((x - end) * 100) / 100;
      end = x + SIZE * 0.5;
    }
  }
  return out;
}

const segmentsOf = (items: ReadonlyArray<MathDrawItem>): ReadonlyArray<PathSegment> =>
  items.flatMap((item) => (item.kind === 'path' ? [...item.segments] : []));

const OMML = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const omml = (inner: string): Uint8Array =>
  buildDocxFromBody(`<w:p><m:oMath ${OMML}>${inner}</m:oMath></w:p>`);
function mathOf(docx: Uint8Array): MathNode {
  const [el] = Ream.parse(docx).flow.body;
  if (el?.kind !== 'paragraph') throw new Error('no paragraph');
  const { math } = el.paragraph.runs[0]!;
  if (math?.type !== 'row') throw new Error('no formula');
  return math.children.length === 1 ? math.children[0]! : math;
}

describe('the room between the characters of a formula', () => {
  it('is 4/18 em about a binary operator and 5/18 about a relation', () => {
    expect(room(run('a+b=c'))).toEqual({ a: 0, '+': 4, b: 4, '=': 5, c: 5 });
    expect(room(run('x\u2208A\u222aB'))).toEqual({ x: 0, '\u2208': 5, A: 5, '\u222a': 4, B: 4 });
  });

  it('is none about a sign that is its operand\u2019s own', () => {
    expect(room(run('-x'))).toEqual({ '\u2212': 0, x: 0 });
    expect(room(run('a=-b'))).toEqual({ a: 0, '=': 5, '\u2212': 5, b: 0 });
    expect(room(run('(+y)'))).toEqual({ '(': 0, '+': 0, y: 0, ')': 0 });
  });

  it('is 3/18 em after a comma, and none in a number', () => {
    expect(room(run('f,g;h'))).toEqual({ f: 0, ',': 0, g: 3, ';': 0, h: 3 });
    expect(room(run('1,2.3'))).toEqual({ '1': 0, ',': 0, '2': 0, '.': 0, '3': 0 });
  });

  it('is an operator\u2019s about a multiplication sign, and none about a solidus', () => {
    expect(room(run('a\u00d7b/c'))).toEqual({ a: 0, '\u00d7': 4, b: 4, '/': 0, c: 0 });
  });

  it('is 3/18 em after a factorial, and about dots between letters', () => {
    expect(room(run('n!k'))).toEqual({ n: 0, '!': 0, k: 3 });
    expect(room(run('a\u2026b'))).toEqual({ a: 0, '\u2026': 3, b: 3 });
    expect(room(run('n!+k'))).toEqual({ n: 0, '!': 0, '+': 4, k: 4 });
  });

  it('is 3/18 em between a fraction and a letter, and none at a bracket', () => {
    const fraction: MathNode = { type: 'fraction', num: run('x'), den: run('y') };
    const { width } = lay(fraction);
    const letters = 2 * SIZE * 0.5;
    expect(lay(row(run('a'), fraction, run('b'))).width).toBeCloseTo(letters + width + 6);
    expect(lay(row(run('('), fraction, run(')'))).width).toBeCloseTo(letters + width);
    expect(lay(row(run('='), fraction)).width).toBeCloseTo(SIZE * 0.5 + 5 + width);
  });

  it('is as after any operator where the row ends with one', () => {
    expect(room(run('a+'))).toEqual({ a: 0, '+': 4 });
  });

  it('is the same where the characters stand in runs and parts of their own', () => {
    const square: MathNode = { type: 'script', base: run('a'), sup: run('2') };
    const items = lay(row(square, run('+'), run('b'))).items;
    const [, , plus, b] = items.map((item) => (item.kind === 'glyph' ? item.x : NaN));
    const end = lay(square).width;
    expect(plus! - end).toBeCloseTo(4);
    expect(b! - plus! - SIZE * 0.5).toBeCloseTo(4);
  });

  it('is none in a script', () => {
    const box = lay({ type: 'script', base: run('a'), sup: run('n+1') });
    const sup = box.items.slice(1).map((item) => (item.kind === 'glyph' ? item : undefined)!);
    for (let i = 1; i < sup.length; i++) {
      expect(sup[i]!.x - sup[i - 1]!.x).toBeCloseTo(measure('n', sup[i - 1]!.sizePt));
    }
  });

  it('is none in ordinary text', () => {
    expect(room(run('a+b', { nor: true }))).toEqual({ a: 0, '+': 0, b: 0 });
  });

  it('counts an operator with a word over it as the operator', () => {
    const over: MathNode = { type: 'limit', base: run('='), lim: run('d'), pos: 'upp' };
    const box = lay(row(run('a'), over, run('b')));
    expect(box.width).toBeCloseTo(3 * SIZE * 0.5 + 10);
  });

  it('knows a sign by what stands before it', () => {
    expect(mathKind('\u2212', undefined, undefined, 'x')).toBe('unary');
    expect(mathKind('\u2212', 'rel', undefined, 'x')).toBe('unary');
    expect(mathKind('\u2212', 'close', undefined, 'x')).toBe('binary');
    expect(mathKind('\u2212', 'ord', undefined, undefined)).toBe('binary');
  });
});

describe('the characters of a formula', () => {
  const drawn = (node: MathRun): string =>
    mathChars(node)
      .map(({ text }) => text)
      .join('');

  it('are a minus, a prime and an asterisk for the signs typed', () => {
    expect(drawn(run("a-b*f'"))).toBe('a\u2212b\u2217f\u2032');
    expect(drawn(run("a-b*f'", { nor: true }))).toBe("a-b*f'");
  });

  it('are not those that say how it is read', () => {
    expect(drawn(run('f\u2061(x)\u2062y'))).toBe('f(x)y');
  });

  it('are the plain letters of Unicode\u2019s mathematical alphabets, in their style', () => {
    expect(mathChars(run('\u{1d434}=\u{1d70b}\u{1d42b}'))).toEqual([
      { text: 'A', bold: false, italic: true },
      { text: '=' },
      { text: '\u03c0', bold: false, italic: true },
      { text: 'r', bold: true, italic: false },
    ]);
  });

  it('are of the alphabet a run names', () => {
    expect(drawn(run('RQa1', { script: 'double-struck' }))).toBe('\u211d\u211a\u{1d552}\u{1d7d9}');
    expect(drawn(run('LAg', { script: 'script' }))).toBe('\u2112\u{1d49c}\u210a');
    expect(drawn(run('LA', { script: 'script', bold: true }))).toBe('\u{1d4db}\u{1d4d0}');
    expect(drawn(run('CA', { script: 'fraktur' }))).toBe('\u212d\u{1d504}');
    expect(drawn(run('x', { script: 'monospace' }))).toBe('\u{1d6a1}');
    expect(drawn(run('x+', { script: 'sans-serif' }))).toBe('x+');
  });

  it('slant where they are letters and the run does not say they stand upright', () => {
    const variants = (more: Partial<MathRun>): ReadonlyArray<string> =>
      lay(run('x2', more)).items.map((item) => (item.kind === 'glyph' ? item.variant : item.kind));
    expect(variants({})).toEqual(['italic', 'regular']);
    expect(variants({ italic: false })).toEqual(['regular']);
    expect(variants({ bold: true })).toEqual(['boldItalic', 'bold']);
    expect(variants({ bold: true, italic: false })).toEqual(['bold']);
    expect(variants({ nor: true })).toEqual(['regular']);
  });

  it('ask a face for what no path draws, a bracket\u2019s and an accent\u2019s included', () => {
    const d = (begChr: string, endChr: string): MathNode => ({
      type: 'delimiter',
      begChr,
      endChr,
      children: [run('x')],
    });
    expect(mathText(d('\u230a', '\u230b'))).toBe('x');
    expect(mathText(d('\u231c', '\u231d'))).toBe('\u231c\u231dx');
    expect(mathText({ type: 'accent', char: '\u0301', base: run('x') })).toBe('x');
    expect(mathText({ type: 'groupChr', char: '=', base: run('d'), pos: 'bot' })).toBe('=d');
  });
});

// What a bracket looks like, read off its path: how many upright strokes it has
// from top to foot, whether an arm leaves them at the top and at the foot, and
// how many points it makes at half its height.
interface Look {
  readonly uprights: number;
  readonly top: boolean;
  readonly foot: boolean;
  readonly points: number;
  readonly curved: boolean;
}

describe('a bracket', () => {
  const CONTENT = run('x');
  /** Two lines of letters. */
  const twoLines: MathNode = { type: 'eqArr', rows: [run('a'), run('a')] };
  const delimiter = (begChr: string, endChr: string): MathNode => ({
    type: 'delimiter',
    begChr,
    endChr,
    children: [CONTENT],
  });

  /** The path before the content of a delimiter, and the one after it. */
  const paths = (begChr: string, endChr: string): ReadonlyArray<ReadonlyArray<PathSegment>> => {
    const { items } = lay(delimiter(begChr, endChr));
    const at = items.findIndex((item) => item.kind === 'glyph' && item.text === 'x');
    return [segmentsOf(items.slice(0, at)), segmentsOf(items.slice(at + 1))];
  };

  const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.01;
  /** As far apart as an arm's middle and the end of a stroke beside it at most. */
  const level = (a: number, b: number): boolean => Math.abs(a - b) < 0.1 * SIZE;

  function look(segments: ReadonlyArray<PathSegment>): Look {
    const ends = segments.flatMap((s) => (s.op === 'close' ? [] : [s]));
    const top = Math.max(...ends.map((s) => s.y));
    const foot = Math.min(...ends.map((s) => s.y));
    const mid = (top + foot) / 2;
    let uprights = 0;
    let points = 0;
    const arms = { top: false, foot: false };
    let from = ends[0]!;
    for (const s of ends.slice(1)) {
      if (s.op === 'line') {
        if (near(s.x, from.x) && level(Math.abs(s.y - from.y), top - foot)) uprights++;
        if (near(s.y, from.y) && !near(s.x, from.x)) arms[level(s.y, top) ? 'top' : 'foot'] = true;
      }
      if (s.op !== 'move' && near(s.y, mid)) points++;
      from = s;
    }
    return { uprights, ...arms, points, curved: ends.some((s) => s.op === 'cubic') };
  }

  const PLAIN: Look = {
    uprights: 0,
    top: false,
    foot: false,
    points: 0,
    curved: false,
  };
  const PAIRS: ReadonlyArray<readonly [name: string, pair: string, look: Look]> = [
    ['a parenthesis', '()', { ...PLAIN, curved: true }],
    ['a square bracket', '[]', { ...PLAIN, uprights: 1, top: true, foot: true }],
    ['a floor', '\u230a\u230b', { ...PLAIN, uprights: 1, foot: true }],
    ['a ceiling', '\u2308\u2309', { ...PLAIN, uprights: 1, top: true }],
    ['a white square bracket', '\u27e6\u27e7', { ...PLAIN, uprights: 2, top: true, foot: true }],
    ['a curly bracket', '{}', { ...PLAIN, points: 1, curved: true }],
    ['an angle bracket', '\u27e8\u27e9', { ...PLAIN, points: 1 }],
    ['an angle bracket, U+2329', '\u2329\u232a', { ...PLAIN, points: 1 }],
    ['an angle bracket, U+3008', '\u3008\u3009', { ...PLAIN, points: 1 }],
    ['a double angle bracket', '\u27ea\u27eb', { ...PLAIN, points: 2 }],
    ['a double angle bracket, U+300A', '\u300a\u300b', { ...PLAIN, points: 2 }],
    ['a bar', '||', { ...PLAIN, uprights: 1 }],
    ['a bar, U+2223', '\u2223\u2223', { ...PLAIN, uprights: 1 }],
    ['a double bar', '\u2016\u2016', { ...PLAIN, uprights: 2 }],
    ['a double bar, U+2225', '\u2225\u2225', { ...PLAIN, uprights: 2 }],
  ];

  it.each(PAIRS)('of a pair is drawn as what it is: %s, %s', (_name, pair, expected) => {
    const [open, close] = paths(pair[0]!, pair[1]!);
    expect(look(open!)).toEqual(expected);
    expect(look(close!)).toEqual(expected);
  });

  it.each(PAIRS)('closes as it opens, turned about: %s, %s', (_name, pair) => {
    const box = lay(delimiter(pair[0]!, pair[1]!));
    const [open, close] = paths(pair[0]!, pair[1]!);
    const xs = (segments: ReadonlyArray<PathSegment>): ReadonlyArray<number> =>
      segments
        .flatMap((s) => (s.op === 'close' ? [] : [s.x]))
        .map((x) => Math.round(x * 100) / 100)
        .sort((a, b) => a - b);
    const mirrored = xs(open!)
      .map((x) => Math.round((box.width - x) * 100) / 100)
      .reverse();
    xs(close!).forEach((x, i) => expect(x).toBeCloseTo(mirrored[i]!, 1));
  });

  it.each([
    ['[', '\u230a'],
    ['|', '\u230a'],
    ['[', '\u27e6'],
    ['|', '\u2016'],
    ['{', '\u27e8'],
    ['(', '\u27e8'],
  ])('is not another one: %s and %s', (one, other) => {
    expect(paths(one, ')')[0]).not.toEqual(paths(other, ')')[0]);
  });

  it('that is curly stands straight between its arms and its tip, as an angle does not', () => {
    const tall: MathNode = { type: 'fraction', num: run('a'), den: run('b') };
    const stems = (begChr: string): number => {
      const box = lay({ type: 'delimiter', begChr, endChr: '', children: [tall] });
      let from: PathSegment | undefined;
      let count = 0;
      for (const s of segmentsOf(box.items)) {
        if (s.op === 'line' && from !== undefined && from.op !== 'close' && near(s.x, from.x))
          count++;
        from = s;
      }
      return count;
    };
    expect(stems('{')).toBe(2);
    expect(stems('\u27e8')).toBe(0);
  });

  /** How tall the brackets of a pair are about a text, in ems. */
  const height = (pair: string, inside: MathNode): number => {
    const box = lay({
      type: 'delimiter',
      begChr: pair[0]!,
      endChr: pair[1]!,
      children: [inside],
    });
    const ys = segmentsOf(box.items).flatMap((s) => (s.op === 'close' ? [] : [s.y]));
    return (Math.max(...ys) - Math.min(...ys)) / SIZE;
  };

  it('grows with what it holds, by the steps of a bracket and then with every line', () => {
    const lines = (n: number): MathNode => ({
      type: 'eqArr',
      rows: Array.from({ length: n }, () => run('a')),
    });
    expect(height('||', run('x'))).toBeCloseTo(0.925);
    expect(height('||', twoLines)).toBeCloseTo(1.645);
    // What asks for a little more than a step has it all the same.
    expect(height('||', { type: 'fraction', num: run('x'), den: run('y') })).toBeCloseTo(1.645);
    // Nine tenths of the text, or all of it but half an em.
    const three = lay(lines(3));
    const reach = (three.ascent + three.descent) / SIZE;
    expect(height('||', lines(3))).toBeCloseTo(Math.max(0.901 * reach, reach - 0.5));
    expect(height('||', lines(6)) - height('||', lines(5))).toBeCloseTo(1.1724);
  });

  it('is an angle a seventh taller than the others, but for those of East Asian text', () => {
    expect(height('\u27e8\u27e9', twoLines)).toBeCloseTo(1.15 * 1.645);
    expect(height('\u27ea\u27eb', twoLines)).toBeCloseTo(1.15 * 1.645);
    for (const pair of ['\u2329\u232a', '\u3008\u3009'])
      expect(height(pair, twoLines)).toBeCloseTo(0.925);
  });

  it('is a size larger about a text in brackets', () => {
    expect(height('||', delimiter('(', ')'))).toBeCloseTo(1.21);
  });

  it('turned the wrong way stays so: ]a, b[', () => {
    const [open, close] = paths(']', '[');
    const [right, left] = paths('[', ']');
    const width = (s: ReadonlyArray<PathSegment>): ReadonlyArray<number> =>
      s.flatMap((p) => (p.op === 'close' ? [] : [p.x - (s[0]!.op === 'close' ? 0 : s[0]!.x)]));
    expect(width(open!)).toEqual(width(left!).map((x) => expect.closeTo(x) as number));
    expect(width(close!)).toEqual(width(right!).map((x) => expect.closeTo(x) as number));
  });

  it('that has no path here is its own character, not a bar', () => {
    const { items } = lay(delimiter('\u231c', '\u231d'));
    expect(items.map((item) => (item.kind === 'glyph' ? item.text : item.kind))).toEqual([
      '\u231c',
      'x',
      '\u231d',
    ]);
  });

  it('is none where its element names none, and a parenthesis where there is no element', () => {
    const d = (pr: string): MathNode =>
      mathOf(omml(`<m:d><m:dPr>${pr}</m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>`));
    expect(d('<m:begChr/>')).toMatchObject({ begChr: '', endChr: ')' });
    expect(d('<m:endChr m:val=""/>')).toMatchObject({ begChr: '(', endChr: '' });
  });

  it('parts what it holds with a bar as tall as itself where no other sign is named', () => {
    const two = (more: { readonly sepChr?: string }): MathBox =>
      lay({ type: 'delimiter', begChr: '(', endChr: ')', children: [run('a'), run('b')], ...more });
    const bars = (box: MathBox): number =>
      box.items.filter((item) => item.kind === 'path' && look(item.segments).uprights > 0).length;
    expect(bars(two({}))).toBe(1);
    expect(bars(two({ sepChr: '\u2016' }))).toBe(1);
    expect(bars(two({ sepChr: '' }))).toBe(0);
    const comma = two({ sepChr: ',' });
    expect(bars(comma)).toBe(0);
    // A comma has 3/18 em after it, as in a row.
    expect(comma.width - two({ sepChr: '' }).width).toBeCloseTo(SIZE * 0.5 + 3);
  });
});

describe('an accent', () => {
  const ACCENTS =
    '\u0300\u0301\u0302\u0303\u0305\u0306\u0307\u0308\u030a\u030c\u033f\u20d0\u20d1\u20d6\u20d7\u20db\u20e1';
  const mark = (char: string): string =>
    JSON.stringify(lay({ type: 'accent', char, base: run('a') }).items.slice(1));

  it('is drawn as what it is, no two alike', () => {
    expect(new Set([...ACCENTS].map(mark)).size).toBe([...ACCENTS].length);
  });

  it('leans as it should: an acute rises to the right, a grave to the left', () => {
    const rise = (char: string): number => {
      const [from, to] = segmentsOf(lay({ type: 'accent', char, base: run('a') }).items);
      if (from?.op !== 'move' || to?.op !== 'line') throw new Error('no stroke');
      return (to.x - from.x) * (to.y - from.y);
    };
    expect(rise('\u0301')).toBeGreaterThan(0);
    expect(rise('\u0300')).toBeLessThan(0);
  });

  it('spans its base where it is an arrow or a bar', () => {
    const width = (char: string): number => {
      const [item] = lay({ type: 'accent', char, base: run('ABCD') }).items.slice(-1);
      if (item?.kind === 'rule') return item.w;
      const xs = segmentsOf([item!]).flatMap((s) => (s.op === 'close' ? [] : [s.x]));
      return Math.max(...xs) - Math.min(...xs);
    };
    expect(width('\u20d7')).toBeGreaterThan(SIZE * 1.5);
    expect(width('\u0305')).toBeGreaterThan(SIZE * 1.5);
  });

  it('is as wide over any letter, and stretches over a text to 1.8 em where it is a hat', () => {
    const width = (char: string, base: string): number => {
      const xs = segmentsOf(lay({ type: 'accent', char, base: run(base) }).items).flatMap((s) =>
        s.op === 'close' ? [] : [s.x],
      );
      return (Math.max(...xs) - Math.min(...xs)) / SIZE;
    };
    expect(width('\u0302', 'a')).toBeCloseTo(0.35);
    expect(width('\u0302', 'ABC')).toBeCloseTo(1.3);
    expect(width('\u0302', 'ABCDEFG')).toBeCloseTo(1.75);
    expect(width('\u0306', 'ABC')).toBeCloseTo(width('\u0306', 'a'));
  });
});

describe('a character over or under a text', () => {
  const group = (char: string, pos: 'top' | 'bot', onChar = false): MathBox =>
    lay({ type: 'groupChr', char, base: run('ab'), pos, ...(onChar ? { onChar } : {}) });

  it('is the one named: an arrow is no brace', () => {
    const chars = '\u23de\u23dc\u23b4\u2190\u2192\u2194\u21d0\u21d2\u21d4';
    const shapes = [...chars].map((c) => JSON.stringify(group(c, 'top').items.slice(1)));
    expect(new Set(shapes).size).toBe([...chars].length);
  });

  it('points away from its text where it is a brace', () => {
    const tip = (char: string, pos: 'top' | 'bot'): number => {
      const [from, to] = segmentsOf(group(char, pos).items);
      if (from?.op !== 'move' || to?.op !== 'cubic') throw new Error('no brace');
      return to.y - from.y;
    };
    expect(tip('\u23de', 'top')).toBeGreaterThan(0);
    expect(tip('\u23df', 'bot')).toBeLessThan(0);
  });

  it('stands on the line itself where m:vertJc says so, its text over it', () => {
    const text = (box: MathBox): number =>
      box.items.flatMap((item) => (item.kind === 'glyph' ? [item.y] : []))[0]!;
    expect(text(group('\u2192', 'bot'))).toBe(0);
    expect(text(group('\u2192', 'bot', true))).toBeGreaterThan(0);
    const read = (pr: string): MathNode =>
      mathOf(
        omml(
          `<m:groupChr><m:groupChrPr>${pr}</m:groupChrPr><m:e><m:r><m:t>a</m:t></m:r></m:e></m:groupChr>`,
        ),
      );
    const arrow = '<m:chr m:val="\u2192"/>';
    expect(read(`${arrow}<m:vertJc m:val="bot"/>`)).toMatchObject({ pos: 'bot', onChar: true });
    expect(read(arrow)).not.toHaveProperty('onChar');
    expect(read(`${arrow}<m:pos m:val="top"/><m:vertJc m:val="bot"/>`)).not.toHaveProperty(
      'onChar',
    );
  });
});

describe('a fraction', () => {
  const fraction = (slanted?: 'lin' | 'skw'): MathBox =>
    lay({ type: 'fraction', num: run('a'), den: run('b'), ...(slanted ? { slanted } : {}) });
  const heights = (box: MathBox): ReadonlyArray<number> =>
    box.items.flatMap((item) => (item.kind === 'glyph' ? [item.y] : []));

  it('is stacked, stands on the line, or slants, as its type says', () => {
    const [above, below] = heights(fraction());
    expect(above).toBeGreaterThan(below!);
    expect(heights(fraction('lin'))).toEqual([0, 0]);
    const [raised, lowered] = heights(fraction('skw'));
    expect(raised).toBeGreaterThan(0);
    expect(raised! / SIZE).toBeCloseTo(0.33);
    expect(lowered! / SIZE).toBeCloseTo(-0.45);
    expect(segmentsOf(fraction('lin').items)).toHaveLength(2);
    expect(segmentsOf(fraction().items)).toHaveLength(0);
  });
});

describe('a formula in a line of text, and one on a line of its own', () => {
  const fraction: MathNode = { type: 'fraction', num: run('a'), den: run('b') };
  const sum = (limLoc?: 'undOvr' | 'subSup'): MathNode => ({
    type: 'nary',
    op: '\u2211',
    sub: run('k'),
    sup: run('n'),
    body: run('x'),
    ...(limLoc ? { limLoc } : {}),
  });

  it('sets the parts of a fraction as small as a script, and as large as itself', () => {
    expect(glyph(lay(fraction), 'a')).toMatchObject({ y: expect.closeTo(0.59), size: 0.73 });
    expect(glyph(lay(fraction), 'b').y).toBeCloseTo(-0.5);
    expect(glyph(layOwn(fraction), 'a')).toMatchObject({ y: expect.closeTo(0.76), size: 1 });
    expect(glyph(layOwn(fraction), 'b').y).toBeCloseTo(-0.67);
    const rule = lay(fraction).items.find((item) => item.kind === 'rule');
    expect(rule).toMatchObject({ h: expect.closeTo(0.06 * SIZE) });
    expect(rule?.kind === 'rule' && (rule.y + rule.h / 2) / SIZE).toBeCloseTo(0.287);
  });

  it('has the limits of a sum beside it, and over and under it', () => {
    for (const limLoc of [undefined, 'undOvr'] as const) {
      const inLine = lay(sum(limLoc));
      expect(glyph(inLine, 'n').x).toBeGreaterThan(0.7);
      const own = layOwn(sum(limLoc));
      expect(glyph(own, 'n').x).toBeLessThan(0.7);
      expect(glyph(own, 'n').y).toBeCloseTo(1.237 + 0.25 + 0.01 * 0.73);
      expect(glyph(own, 'k').y).toBeCloseTo(-0.673 - 0.611, 1);
    }
    expect(glyph(layOwn(sum('subSup')), 'n').x).toBeGreaterThan(1.3);
  });

  it('has a larger sum on its own line, and an ordinary one in a fraction there', () => {
    const height = (box: MathBox): number => {
      const ys = segmentsOf(box.items).flatMap((s) => (s.op === 'close' ? [] : [s.y]));
      return (Math.max(...ys) - Math.min(...ys)) / SIZE;
    };
    expect(height(lay(sum()))).toBeCloseTo(0.91);
    expect(height(layOwn(sum()))).toBeCloseTo(1.91);
    expect(height(layOwn({ type: 'fraction', num: sum(), den: run('c') }))).toBeCloseTo(0.91);
  });

  it('leans the limits of an integral with it', () => {
    const own = layOwn({
      type: 'nary',
      op: '\u222b',
      sub: run('0'),
      sup: run('1'),
      body: run('x'),
      limLoc: 'subSup',
    });
    expect(glyph(own, '1').x - glyph(own, '0').x).toBeCloseTo(0.369);
  });
});

describe('the scripts of a base', () => {
  const script = (base: MathNode, more: { sup?: MathNode; sub?: MathNode }): MathBox =>
    lay({ type: 'script', base, ...more });

  it('stand at the same height beside any letter, and lower and higher at anything tall', () => {
    for (const letter of ['x', 'X', 'y']) {
      expect(glyph(script(run(letter), { sup: run('2') }), '2').y).toBeCloseTo(0.37);
      expect(glyph(script(run(letter), { sub: run('2') }), '2').y).toBeCloseTo(-0.2);
    }
    const tall: MathNode = {
      type: 'delimiter',
      begChr: '(',
      endChr: ')',
      children: [{ type: 'fraction', num: run('a'), den: run('b') }],
    };
    const { ascent, descent } = lay(tall);
    expect(glyph(script(tall, { sup: run('2') }), '2').y).toBeCloseTo(ascent / SIZE - 0.217);
    expect(glyph(script(tall, { sub: run('2') }), '2').y).toBeCloseTo(-descent / SIZE - 0.157);
  });

  it('are 0.73 of its size, theirs 0.58, and no script smaller', () => {
    const box = script(run('x'), {
      sup: {
        type: 'script',
        base: run('a'),
        sup: { type: 'script', base: run('b'), sup: run('c') },
      },
    });
    expect(['x', 'a', 'b', 'c'].map((ch) => glyph(box, ch).size)).toEqual([1, 0.73, 0.58, 0.58]);
  });

  it('give way to each other where both stand beside a letter', () => {
    const box = script(run('x'), { sup: run('2'), sub: run('i') });
    expect(glyph(box, '2').y).toBeGreaterThan(0.37);
    expect(glyph(box, 'i').y).toBeLessThan(-0.2);
  });

  it('rise less under a root', () => {
    const box = lay({
      type: 'radical',
      radicand: { type: 'script', base: run('b'), sup: run('2') },
    });
    expect(glyph(box, '2').y).toBeCloseTo(0.3);
  });
});

describe('a root', () => {
  /** How tall the sign of a root over a text is, in ems. */
  const height = (radicand: MathNode): number => {
    const ys = segmentsOf(lay({ type: 'radical', radicand }).items).flatMap((s) =>
      s.op === 'close' ? [] : [s.y],
    );
    return (Math.max(...ys) - Math.min(...ys)) / SIZE;
  };

  it('has one height over every letter without a descender, and more by steps', () => {
    expect(height(run('x'))).toBeCloseTo(height(run('b')), 1);
    expect(height(run('y'))).toBeGreaterThan(height(run('b')) + 0.2);
    expect(height({ type: 'fraction', num: run('a'), den: run('b') })).toBeCloseTo(2.12, 1);
  });

  it('carries its degree over the foot of its sign', () => {
    const box = lay({ type: 'radical', radicand: run('x'), degree: run('3') });
    expect(glyph(box, '3')).toMatchObject({ x: expect.closeTo(0.075), size: 0.58 });
    expect(glyph(box, '3').y).toBeGreaterThan(0.4);
  });
});

describe('the lines of an array', () => {
  const array = (...rows: ReadonlyArray<string>): MathBox =>
    lay({ type: 'eqArr', rows: rows.map((text) => row(run(text))) });

  it('follow one another at the line of Cambria Math, about the axis', () => {
    const box = array('a', 'b', 'c');
    expect(glyph(box, 'a').y - glyph(box, 'b').y).toBeCloseTo(1.1724);
    expect(glyph(box, 'b').y - glyph(box, 'c').y).toBeCloseTo(1.1724);
    expect((box.ascent - box.descent) / 2 / SIZE).toBeCloseTo(0.287);
  });

  it('meet at their ampersands, which are not drawn, and are centred without', () => {
    const met = array('a&=b', 'ccc&=d');
    const texts = met.items.map((item) => (item.kind === 'glyph' ? item.text : ''));
    expect(texts.join('')).toBe('a=bccc=d');
    const signs = met.items.flatMap((item) =>
      item.kind === 'glyph' && item.text === '=' ? [item.x] : [],
    );
    expect(signs[0]).toBeCloseTo(signs[1]!);
    const centred = array('a', 'bbb');
    expect(glyph(centred, 'a').x).toBeCloseTo(0.5);
    expect(glyph(centred, 'bbb').x).toBeCloseTo(0);
  });

  it('are the rows of a matrix, its columns centred and an em apart', () => {
    const box = lay({
      type: 'matrix',
      rows: [
        [run('a'), run('b')],
        [run('ccc'), run('d')],
      ],
    });
    expect(glyph(box, 'a').x).toBeCloseTo(0.5);
    expect(glyph(box, 'b').x).toBeCloseTo(2.5);
    expect(glyph(box, 'a').y - glyph(box, 'ccc').y).toBeCloseTo(1.1724);
  });
});

describe('a part of a formula left empty', () => {
  const empty: MathNode = row();

  it('keeps the room Word\u2019s dotted box has, and prints nothing', () => {
    const box = lay({ type: 'fraction', num: empty, den: run('b') });
    expect(box.width / SIZE).toBeCloseTo(0.918 * 0.73);
    expect(box.items.filter((item) => item.kind === 'glyph')).toHaveLength(1);
  });

  it('has none where the whole formula is empty', () => {
    expect(lay(empty)).toMatchObject({ width: 0, items: [] });
  });
});

describe('a box about a part of a formula', () => {
  const box = (more: Partial<MathBorderBox> = {}): MathBox =>
    lay({ type: 'borderBox', base: run('abc'), ...more });
  const rules = (b: MathBox): number => b.items.filter((item) => item.kind === 'rule').length;

  it('has the sides that are not left out', () => {
    expect(rules(box())).toBe(4);
    expect(rules(box({ open: ['top', 'left'] }))).toBe(2);
    expect(rules(box({ open: ['top', 'bot', 'left', 'right'] }))).toBe(0);
  });

  it('strikes out what it holds, from edge to edge', () => {
    const none = { open: ['top', 'bot', 'left', 'right'] } as const;
    const [across] = box({ ...none, strikes: ['h'] }).items.slice(-1);
    expect(across).toMatchObject({ kind: 'rule', x: 0, w: lay(run('abc')).width });
    const slope = (stroke: 'bltr' | 'tlbr'): number => {
      const [from, to] = segmentsOf(box({ ...none, strikes: [stroke] }).items);
      if (from?.op !== 'move' || to?.op !== 'line') throw new Error('no stroke');
      return (to.y - from.y) / (to.x - from.x);
    };
    expect(slope('bltr')).toBeGreaterThan(0);
    expect(slope('tlbr')).toBeLessThan(0);
  });
});

describe('a phantom', () => {
  const base = run('abc');

  it('takes the room of what it does not draw', () => {
    const { items, ...room } = lay({ type: 'phantom', base, hidden: true });
    expect(items).toHaveLength(0);
    const { width, ascent, descent } = lay(base);
    expect(room).toEqual({ width, ascent, descent });
    expect(mathText({ type: 'phantom', base, hidden: true })).toBe('');
  });

  it('draws what it gives no room', () => {
    const shown = lay({ type: 'phantom', base, zero: ['width', 'ascent'] });
    expect(shown).toMatchObject({ width: 0, ascent: 0, descent: lay(base).descent });
    expect(shown.items.length).toBeGreaterThan(0);
  });
});

describe('a formula written back to a .docx', () => {
  const t = (text: string, pr = ''): string => `<m:r>${pr}<m:t>${text}</m:t></m:r>`;
  const e = (tag: string, inner: string): string => `<m:${tag}>${inner}</m:${tag}>`;
  const back = async (inner: string): Promise<{ xml: string; math: MathNode }> => {
    const { bytes } = await Ream.parse(omml(inner)).convertWithReport('docx');
    const xml = strFromU8(unzipSync(bytes)['word/document.xml']!);
    return { xml: /<m:oMath\b.*<\/m:oMath>/s.exec(xml)![0], math: mathOf(bytes) };
  };

  it('has the scripts before a base ahead of it, as the schema does', async () => {
    const { xml, math } = await back(
      e('sPre', e('sub', t('1')) + e('sup', t('2')) + e('e', t('a'))),
    );
    expect(xml.replace(/<m:ctrlPr>.*?<\/m:ctrlPr>/gs, '').match(/<m:(sub|sup|e)>/g)).toEqual([
      '<m:sub>',
      '<m:sup>',
      '<m:e>',
    ]);
    expect(math).toMatchObject({ type: 'script', pre: true });
  });

  it.each([
    ['ordinary text', '<m:nor/>', { nor: true }],
    ['upright letters', '<m:sty m:val="p"/>', { italic: false }],
    ['bold upright ones', '<m:sty m:val="b"/>', { italic: false, bold: true }],
    ['bold slanted ones', '<m:sty m:val="bi"/>', { bold: true }],
    ['an alphabet', '<m:scr m:val="fraktur"/><m:sty m:val="p"/>', { script: 'fraktur' }],
  ])('keeps %s', async (_what, pr, expected) => {
    const docx = omml(t('x', `<m:rPr>${pr}</m:rPr>`));
    const math = mathOf(docx);
    expect(math).toMatchObject(expected);
    expect((await back(t('x', `<m:rPr>${pr}</m:rPr>`))).math).toEqual(math);
  });

  it('keeps an arrow with a word over it', async () => {
    const { math } = await back(
      e(
        'groupChr',
        `<m:groupChrPr><m:chr m:val="\u2192"/><m:vertJc m:val="bot"/></m:groupChrPr>${e('e', t('a'))}`,
      ),
    );
    expect(math).toMatchObject({ char: '\u2192', pos: 'bot', onChar: true });
  });

  it.each([
    ['a linear fraction', 'f', '<m:fPr><m:type m:val="lin"/></m:fPr>', { slanted: 'lin' }],
    ['a skewed one', 'f', '<m:fPr><m:type m:val="skw"/></m:fPr>', { slanted: 'skw' }],
    ['a frame', 'borderBox', '', { type: 'borderBox' }],
    [
      'a strike',
      'borderBox',
      '<m:borderBoxPr><m:hideTop m:val="1"/><m:hideBot/><m:strikeH m:val="1"/><m:strikeBLTR/></m:borderBoxPr>',
      { open: ['top', 'bot'], strikes: ['h', 'bltr'] },
    ],
    [
      'a phantom',
      'phant',
      '<m:phantPr><m:show m:val="0"/><m:zeroAsc m:val="1"/></m:phantPr>',
      { hidden: true, zero: ['ascent'] },
    ],
  ])('keeps %s', async (_what, tag, pr, expected) => {
    const content = tag === 'f' ? e('num', t('a')) + e('den', t('b')) : e('e', t('a'));
    const { math } = await back(e(tag, pr + content));
    expect(math).toMatchObject(expected);
  });

  it('keeps it on a line of its own, at its side', async () => {
    const own = (pr: string): Uint8Array =>
      buildDocxFromBody(
        `<w:p><m:oMathPara ${OMML}>${pr}<m:oMath>${t('x')}</m:oMath></m:oMathPara></w:p>`,
      );
    const side = (docx: Uint8Array): string | undefined => {
      const [el] = Ream.parse(docx).flow.body;
      return el?.kind === 'paragraph' ? el.paragraph.runs[0]?.mathPara : undefined;
    };
    for (const [pr, expected] of [
      ['', 'centerGroup'],
      ['<m:oMathParaPr><m:jc m:val="right"/></m:oMathParaPr>', 'right'],
    ] as const) {
      expect(side(own(pr))).toBe(expected);
      expect(side(await Ream.parse(own(pr)).convert('docx'))).toBe(expected);
    }
    expect(side(omml(t('x')))).toBeUndefined();
  });

  it('keeps its colour and the face it names', async () => {
    const rPr =
      '<w:rPr><w:rFonts w:ascii="Asana Math" w:hAnsi="Asana Math"/><w:color w:val="C00000"/></w:rPr>';
    const { xml } = await back(`<m:r>${rPr}<m:t>x</m:t></m:r>`);
    expect(xml).toContain('w:ascii="Asana Math"');
    expect(xml).toContain('<w:color w:val="C00000"/>');
  });
});

describe('a formula on the page', () => {
  const file = (name: string): Uint8Array =>
    new Uint8Array(readFileSync(new URL(`./fixtures/fonts/${name}`, import.meta.url)));
  const roboto = FontRegistry.fromBytes({ regular: file('Roboto-Regular.ttf') });
  const tokens = (docx: Uint8Array): ReadonlyArray<MathToken> => {
    const { flow } = Ream.parse(docx);
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: roboto,
    });
    return pages.flatMap((page) =>
      page.commands.flatMap((cmd) =>
        cmd.type === 'line'
          ? cmd.line.tokens.flatMap((tok) => (tok.kind === 'math' ? [tok] : []))
          : [],
      ),
    );
  };

  it('is in the colour its runs share', () => {
    const red = '<w:rPr><w:color w:val="C00000"/></w:rPr>';
    expect(tokens(omml(`<m:r>${red}<m:t>x</m:t></m:r>`))[0]?.colorHex).toBe('C00000');
  });

  const LONG = 'abcdefghijklmnopqrstuvwxyz'.repeat(3).split('').join('+');
  const size = '<w:rPr><w:sz w:val="48"/></w:rPr>';
  const long = `<m:r>${size}<m:t>${LONG}</m:t></m:r>`;
  /** The lines of a document that have a formula, as their tokens. */
  const formulaLines = (docx: Uint8Array): ReadonlyArray<ReadonlyArray<MathToken>> => {
    const { flow } = Ream.parse(docx);
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: roboto,
    });
    return pages.flatMap((page) =>
      page.commands.flatMap((cmd) => {
        if (cmd.type !== 'line') return [];
        const found = cmd.line.tokens.flatMap((tok) =>
          tok.kind === 'math' && !tok.isSpace ? [tok] : [],
        );
        return found.length > 0 ? [found] : [];
      }),
    );
  };
  const textOf = (toks: ReadonlyArray<MathToken>): string =>
    toks
      .flatMap(({ items }) => items.flatMap((item) => (item.kind === 'glyph' ? [item.text] : [])))
      .join('');

  it('goes on in the next line after an operator where it stands in a text', () => {
    const lines = formulaLines(omml(long));
    expect(lines.length).toBeGreaterThan(2);
    for (const line of lines.slice(0, -1)) expect(textOf(line)).toMatch(/\+$/);
    for (const line of lines.slice(1)) expect(textOf(line)).toMatch(/^[a-z]/);
    expect(lines.map(textOf).join('')).toBe(LONG);
  });

  it('goes on before an operator, an inch in, where it has a line of its own', () => {
    const own = buildDocxFromBody(
      `<w:p><m:oMathPara ${OMML}><m:oMath>${long}</m:oMath></m:oMathPara></w:p>`,
    );
    const lines = formulaLines(own);
    expect(lines.length).toBeGreaterThan(2);
    for (const line of lines.slice(1)) expect(textOf(line)).toMatch(/^\+/);
    expect(lines.map(textOf).join('')).toBe(LONG);
    const starts = lines
      .map(([tok]) => tok!.items[0]!)
      .map((item) => (item.kind === 'path' ? NaN : item.x));
    expect(starts[0]).toBeCloseTo(0);
    for (const x of starts.slice(1)) expect(x).toBeCloseTo(72);
    // One width for all, so that the group is centred and not each line.
    expect(new Set(lines.map(([tok]) => tok!.widthPt)).size).toBe(1);
  });

  /** A formula of 24pt on lines of its own, in a text as wide as is said: its lines. */
  const broken = (
    text: string,
    widthPt: number,
    side?: string,
  ): { texts: Array<string>; starts: Array<number>; ends: Array<number>; widthPt: number } => {
    const jc = side ? `<m:oMathParaPr><m:jc m:val="${side}"/></m:oMathParaPr>` : '';
    // The fixture's page is 468pt wide between its margins.
    const pPr = `<w:pPr><w:ind w:right="${(468 - widthPt) * 20}"/></w:pPr>`;
    const lines = formulaLines(
      buildDocxFromBody(
        `<w:p>${pPr}<m:oMathPara ${OMML}>${jc}<m:oMath><m:r>${size}<m:t>${text}</m:t></m:r>` +
          '</m:oMath></m:oMathPara></w:p>',
      ),
    ).map(([tok]) => tok!);
    const starts = lines.map(({ items: [first] }) => (first?.kind === 'glyph' ? first.x : NaN));
    const wide = (tok: MathToken): number =>
      Math.max(
        ...tok.items.map((item) =>
          item.kind === 'glyph'
            ? item.x + item.font.measure.textWidthPt(item.text, item.sizePt)
            : 0,
        ),
      );
    return {
      texts: lines.map((tok) => textOf([tok])),
      starts: starts.map((x) => Math.round(x)),
      ends: lines.map((tok) => Math.round(wide(tok))),
      widthPt: lines[0]!.widthPt,
    };
  };
  const NAMES = 'abcd+efgh+kmnp+abcd';

  it('has every later line an inch in, or none where one has no room for it', () => {
    const wide = broken(NAMES, 180);
    expect(wide.texts).toEqual(['abcd+efgh', '+kmnp', '+abcd']);
    expect(wide.starts).toEqual([0, 72, 72]);
    // Of the later lines one would fit with the inch, the other would not.
    const narrow = broken(NAMES, 146);
    expect(narrow.texts).toEqual(['abcd+efgh', '+kmnp', '+abcd']);
    expect(narrow.starts).toEqual([0, 0, 0]);
    // It is centred as one, and as wide as its widest line.
    expect(Math.round(narrow.widthPt)).toBe(Math.max(...narrow.ends));
  });

  it('ends a line before a relation where the later ones have no inch', () => {
    expect(broken('abc=efgh+kmnp', 180).texts).toEqual(['abc=efgh', '+kmnp']);
    expect(broken('abc=efgh+kmnp', 140).texts).toEqual(['abc', '=efgh', '+kmnp']);
  });

  it('has its first line at the side it states, and the later ones an inch from the left', () => {
    for (const side of ['left', 'center', 'right'] as const) {
      const { starts, ends, widthPt } = broken(NAMES, 180, side);
      expect(widthPt).toBeCloseTo(180);
      expect(starts.slice(1)).toEqual([72, 72]);
      const [before, after] = [starts[0]!, 180 - ends[0]!];
      if (side !== 'right') expect(before).toBe(side === 'left' ? 0 : before);
      if (side === 'right') expect(after).toBe(0);
      if (side === 'center') expect(Math.abs(before - after)).toBeLessThanOrEqual(1);
    }
    expect(broken(NAMES, 140, 'right').starts.slice(1)).toEqual([0, 0]);
  });

  it('has the hyphen as typed where no face at hand has a minus', () => {
    const texts = tokens(omml('<m:r><m:t>a\u2212b*c</m:t></m:r>')).flatMap(({ items }) =>
      items.flatMap((item) => (item.kind === 'glyph' ? [item.text] : [])),
    );
    const lacks = (cp: number): boolean =>
      roboto.resolveByStyle(false, false).parsed.glyphForCodepoint(cp) === 0;
    expect(lacks(0x2217)).toBe(true);
    expect(texts.join('')).toBe(`a${lacks(0x2212) ? '-' : '\u2212'}b*c`);
  });
});
