import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import type { PptProps9 } from './fixtures/build-ppt';
import { flowAsTypeset } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';

// The numbers PowerPoint gives a list by itself (§21.1.2.4.1 `a:buAutoNum`, [MS-PPT]
// TextAutoNumberScheme). How they count is read off the thumbnails PowerPoint left in
// NumberedList-12ab-ab-34.pptx and n90255.pptx.

/** A line: its level, its scheme and start (or a bullet, or nothing), and its words. */
type Line = readonly [level: number, scheme: string, startAt?: number | undefined, words?: string];

const deck = (lines: ReadonlyArray<Line>): Uint8Array => {
  const paragraphs = lines.map(([level, scheme, startAt, words = 'words']) => {
    const start = startAt === undefined ? '' : ` startAt="${startAt}"`;
    const bullet =
      scheme === ''
        ? '<a:buNone/>'
        : scheme === '•'
          ? '<a:buChar char="•"/>'
          : `<a:buAutoNum type="${scheme}"${start}/>`;
    const run = words === '' ? '' : `<a:r><a:rPr/><a:t>${words}</a:t></a:r>`;
    return `<a:p><a:pPr marL="342900" indent="-342900" lvl="${level}">${bullet}</a:pPr>${run}</a:p>`;
  });
  return buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="b"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>' +
      '<a:off x="0" y="0"/><a:ext cx="6000000" cy="5000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>' +
      `</a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs.join('')}</p:txBody></p:sp>`,
  ]);
};

/** The numbers of a deck's lines, '' for a line without one. */
const numbers = (bytes: Uint8Array): ReadonlyArray<string> =>
  flowAsTypeset(Ream.parse(bytes).flow, 'word').body.flatMap((el) =>
    el.kind !== 'shape'
      ? []
      : (el.shape.text?.content ?? []).flatMap((c) =>
          c.kind !== 'paragraph'
            ? []
            : [c.paragraph.runs.find((r) => r.listMarker)?.text.trim() ?? ''],
        ),
  );

/** [MS-PPT] TextAutoNumberSchemeEnum in its order, each at four. */
const SCHEMES: ReadonlyArray<readonly [string, string]> = [
  ['alphaLcPeriod', 'd.'],
  ['alphaUcPeriod', 'D.'],
  ['arabicParenR', '4)'],
  ['arabicPeriod', '4.'],
  ['romanLcParenBoth', '(iv)'],
  ['romanLcParenR', 'iv)'],
  ['romanLcPeriod', 'iv.'],
  ['romanUcPeriod', 'IV.'],
  ['alphaLcParenBoth', '(d)'],
  ['alphaLcParenR', 'd)'],
  ['alphaUcParenBoth', '(D)'],
  ['alphaUcParenR', 'D)'],
  ['arabicParenBoth', '(4)'],
  ['arabicPlain', '4'],
  ['romanUcParenBoth', '(IV)'],
  ['romanUcParenR', 'IV)'],
  ['ea1ChsPlain', '四'],
  ['ea1ChsPeriod', '四.'],
  ['circleNumDbPlain', '④'],
  ['circleNumWdWhitePlain', '④'],
  ['circleNumWdBlackPlain', '❹'],
  ['ea1ChtPlain', '四'],
  ['ea1ChtPeriod', '四.'],
  ['arabic1Minus', 'ث-'],
  ['arabic2Minus', 'د-'],
  ['hebrew2Minus', 'ד-'],
  ['ea1JpnKorPlain', '四'],
  ['ea1JpnKorPeriod', '四.'],
  ['arabicDbPlain', '４'],
  ['arabicDbPeriod', '４．'],
  ['thaiAlphaPeriod', 'ง.'],
  ['thaiAlphaParenR', 'ง)'],
  ['thaiAlphaParenBoth', '(ง)'],
  ['thaiNumPeriod', '๔.'],
  ['thaiNumParenR', '๔)'],
  ['thaiNumParenBoth', '(๔)'],
  ['hindiAlphaPeriod', 'ई.'],
  ['hindiNumPeriod', '४.'],
  ['ea1JpnChsDbPeriod', '四．'],
  ['hindiNumParenR', '४)'],
  ['hindiAlpha1Period', 'घ.'],
];
/** A number without the marks that say its direction and its joining. */
const bare = (text: string): string => text.replace(/[\u200b-\u200f]/gu, '');

describe('the numbers of a slide’s list', () => {
  it('are written as their scheme says, each of the 41', () => {
    const lines = SCHEMES.map(([scheme]): Line => [0, scheme, 4]);
    expect(numbers(deck(lines)).map(bare)).toEqual(SCHEMES.map(([, text]) => text));
  });

  it('repeat a letter past the last: 27 is aa, 28 bb, 53 aaa', () => {
    const at = [26, 27, 28, 52, 53].map((n): Line => [0, 'alphaLcPeriod', n]);
    expect(numbers(deck(at))).toEqual(['z.', 'aa.', 'bb.', 'zz.', 'aaa.']);
  });

  it('are black in their circles up to ten, and digits after', () => {
    const at = [1, 10, 11].map((n): Line => [0, 'circleNumWdBlackPlain', n]);
    expect(numbers(deck(at))).toEqual(['❶', '❿', '11']);
  });

  it('go on past the lines below them, and begin again after a line without one', () => {
    const outer: Line = [0, 'arabicPeriod'];
    const inner: Line = [1, 'alphaLcPeriod'];
    const lines = [outer, outer, inner, inner, [1, ''] as Line, inner, inner, outer, outer, inner];
    expect(numbers(deck(lines))).toEqual([
      '1.',
      '2.',
      'a.',
      'b.',
      '',
      'a.',
      'b.',
      '3.',
      '4.',
      'a.',
    ]);
  });

  it('count on where each line states the same start, and begin afresh with another scheme', () => {
    const lines = [
      ...[3, 3].map((n): Line => [0, 'arabicPeriod', n]),
      ...[2, 2].map((n): Line => [0, 'romanUcPeriod', n]),
      ...[3, 3].map((n): Line => [0, 'alphaUcPeriod', n]),
      ...[4, 4].map((n): Line => [0, 'romanLcPeriod', n]),
      ...[6, 6].map((n): Line => [0, 'alphaLcParenR', n]),
    ];
    expect(numbers(deck(lines))).toEqual([
      '3.',
      '4.',
      'II.',
      'III.',
      'C.',
      'D.',
      'iv.',
      'v.',
      'f)',
      'g)',
    ]);
  });

  it('pass over a line without words', () => {
    const lines: ReadonlyArray<Line> = [
      [0, 'alphaLcPeriod', 1, 'words'],
      [0, 'alphaLcPeriod', 1, ''],
      [0, 'alphaLcPeriod', 1, 'words'],
    ];
    expect(numbers(deck(lines))).toEqual(['a.', '', 'b.']);
  });

  const list = deck([
    [0, 'alphaLcParenBoth', 2],
    [0, 'alphaLcParenBoth', 2],
  ]);
  it('are in a written .docx and in HTML', async () => {
    const doc = Ream.parse(list);
    const xml = strFromU8(unzipSync(await doc.convert('docx'))['word/document.xml']!);
    const html = strFromU8(await doc.convert('html'));
    for (const n of ['(b)', '(c)']) {
      expect(xml).toContain(`>${n}`);
      expect(html).toContain(`>${n}`);
    }
  });

  it('are numbers in Markdown, which has no letters for them, and reported', async () => {
    const { bytes, losses } = await Ream.parse(list).convertWithReport('md');
    expect(strFromU8(bytes)).toContain('2. words\n3. words');
    const LETTERS = 'numbers of a list not in digits render as decimal';
    expect(losses.map((l) => l.detail)).toContain(LETTERS);
    const digits = Ream.parse(deck([[0, 'arabicParenBoth']]));
    expect((await digits.convertWithReport('md')).losses.map((l) => l.detail)).not.toContain(
      LETTERS,
    );
  });
});

describe('the levels of a slide’s list in Markdown', () => {
  const markdown = async (bytes: Uint8Array): Promise<string> =>
    strFromU8(await Ream.parse(bytes).convert('md')).trim();
  const lines: ReadonlyArray<Line> = [
    [0, 'arabicPeriod', undefined, 'One'],
    [1, '•', undefined, 'under one'],
    [2, '•', undefined, 'under that'],
    [0, 'arabicPeriod', undefined, 'Two'],
    [1, 'alphaLcPeriod', undefined, 'first'],
    [1, 'alphaLcPeriod', undefined, 'second'],
  ];

  it('stand under the line they belong to', async () => {
    expect(await markdown(deck(lines))).toBe(
      '1. One\n   - under one\n     - under that\n2. Two\n   1. first\n   2. second',
    );
  });

  it('do so in a .ppt', async () => {
    const text = 'One\runder one\rTwo';
    const paraRuns = [4, 10, 4].map((length, i) => ({
      length,
      level: i % 2,
      hasBullet: true,
      bulletChar: 0x2022,
    }));
    const anchor = { x: 1, y: 1, w: 6, h: 4 };
    const bytes = buildPpt([{ boxes: [{ anchor, text, paraRuns }] }]);
    expect(await markdown(bytes)).toBe('- One\n  - under one\n- Two');
  });

  it('are a list of their own where the count begins afresh', async () => {
    const roman: Line = [0, 'romanUcPeriod', 2];
    const afresh = await markdown(deck([...lines.slice(0, 1), roman, roman, lines[0]!]));
    expect(afresh).toBe('1. One\n2. words\n3. words\n1) One');
  });

  it('go on in one column where a list began below its first level', async () => {
    const inner: Line = [1, 'alphaLcPeriod', undefined, 'in'];
    const outer: Line = [0, 'arabicPeriod', undefined, 'out'];
    expect(await markdown(deck([inner, inner, outer]))).toBe('1. in\n2. in\n1) out');
  });
});

describe('the numbers of a .ppt’s list', () => {
  /** A text of a line for each entry, each with the numbers that says. */
  const ppt = (entries: ReadonlyArray<PptProps9>): Uint8Array => {
    const text = entries.map(() => 'line').join('\r');
    const runs = entries.map((_, i) => ({ length: 5, pp9rt: i % 16 }));
    const charRuns = [...runs.slice(0, -1), { ...runs.at(-1)!, length: 4 }];
    const paraRuns = [{ length: text.length, hasBullet: true, bulletChar: 0x2022 }];
    const anchor = { x: 1, y: 1, w: 6, h: 4 };
    return buildPpt([{ boxes: [{ anchor, text, charRuns, paraRuns, props9: entries }] }]);
  };

  it('are those of a .pptx, by the number of the scheme', () => {
    const entries = SCHEMES.map((_, i): PptProps9 => ({ numbered: true, scheme: [i, 4] }));
    expect(numbers(ppt(entries)).map(bare)).toEqual(SCHEMES.map(([, text]) => text));
  });

  it('count on, and are plain ones where the file states no scheme or an unknown one', () => {
    const three: PptProps9 = { numbered: true, scheme: [7, 3] };
    expect(numbers(ppt([three, three, { numbered: false }, three]))).toEqual([
      'III.',
      'IV.',
      '•',
      'III.',
    ]);
    const plain: PptProps9 = { numbered: true, scheme: false };
    expect(numbers(ppt([plain, plain]))).toEqual(['1.', '2.']);
    expect(numbers(ppt([{ numbered: true, scheme: [99, 5] }]))).toEqual(['5.']);
  });

  it('lose nothing', () => {
    const { losses } = Ream.parse(ppt([{ numbered: true, scheme: [0, 1] }]));
    expect(losses.filter((l) => /number|bullet/u.test(l.detail))).toEqual([]);
  });
});
