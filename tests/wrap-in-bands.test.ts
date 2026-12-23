import { describe, expect, it } from 'vitest';

import { PAGE, lines, p, pagesOf, picture, row, t, words } from './fixtures/wrapped-text';
import type { Picture, Profile } from './fixtures/wrapped-text';

// §20.4.2.17/18/20 — the text of a header, of a footer and of the page itself round
// what is anchored in the header and the footer, as Word for Mac and LibreOffice set
// it (probes cwh, cwi and cwj in .git/wip-wsym/cw, 48 cases in compatibility modes 14
// and 15). A header begins 36 pt down the page, and a footer ends 36 pt up it.

type Mode = 14 | 15;
const EVERY = [
  [15, 'word'],
  [14, 'word'],
  [15, 'libreoffice'],
  [14, 'libreoffice'],
] as const;
const body = p(t('body')) + p(t('b2'));
const headed = (header: string, mode: Mode = 15, profile: Profile = 'word', page = body) =>
  pagesOf(page, mode, profile, { header })[0]!;
const frame = p(t('F')).replace(
  '<w:pPr>',
  '<w:pPr><w:framePr w:w="1000" w:h="600" w:hRule="exact" w:hAnchor="margin" w:vAnchor="page" w:x="0" w:y="720" w:wrap="around"/>',
);
const floating = row(p(t('T'))).replace(
  '<w:tblPr>',
  '<w:tblPr><w:tblpPr w:horzAnchor="margin" w:vertAnchor="page" w:tblpX="0" w:tblpY="720"/>',
);

describe('the text of a header beside what is anchored in it', () => {
  it('goes round a drawing from mode 15 on, and runs on past it before', () => {
    const header = p(picture({ w: 50 }) + t(words(20)));
    const round = ['[pic] 72 36', 'n*11 122 36', 'n*9 122 56'];
    expect(headed(header).slice(0, 3)).toEqual(round);
    expect(headed(header, 14)).toContain('n*13 72 36');
    for (const mode of [14, 15] as const) {
      expect(headed(header, mode, 'libreoffice')).toContain('n*14 72 36');
    }
    const behind = p(picture({ w: 50, behind: true }) + t(words(20)));
    expect(headed(behind).slice(0, 3)).toEqual(round);
  });

  it('goes round one that reaches up to lines before it', () => {
    const header = p(t(words(16))) + p(picture({ y: -30, w: 50 }) + t('h'));
    expect(headed(header).slice(0, 4)).toEqual([
      'n*11 122 36',
      '[pic] 72 46',
      'n*5 122 56',
      'h 122 76',
    ]);
  });

  it('goes below one wrapped top and bottom, from any of its lines', () => {
    const under = picture({ y: 25, h: 30, wrap: 'TopAndBottom' });
    const long = p(under + t(words(20)));
    expect(headed(long).slice(0, 4)).toEqual([
      'n*13 72 36',
      '[pic] 72 61',
      'n*7 72 91',
      'body 72 111',
    ]);
    expect(headed(long, 14).slice(0, 2)).toEqual(['n*13 72 36', 'n*7 72 56']);
    // The space before a paragraph is kept under it too, as in the body.
    const spaced = p(picture({ h: 30, wrap: 'TopAndBottom' }) + t('h'), 10);
    expect(headed(spaced)).toEqual(['[pic] 72 36', 'h 72 76', 'body 72 96', 'b2 72 116']);
    expect(pagesOf(spaced)[0]).toEqual(['[pic] 72 72', 'h 72 112']);
  });

  it('makes the header as tall as it reaches', () => {
    const header = p(picture({ h: 60, wrap: 'TopAndBottom' }) + t('h'));
    expect(headed(header)).toEqual(['[pic] 72 36', 'h 72 96', 'body 72 116', 'b2 72 136']);
    // Before, the header ends with its line, and the page's text goes below the picture.
    expect(headed(header, 14)).toContain('h 72 36');
    expect(headed(header, 14)).toContain('body 72 96');
  });

  it('makes a footer rise by it', () => {
    const footer = p(picture({ h: 60, wrap: 'TopAndBottom' }) + t('f'));
    const foot = (mode: Mode, profile?: Profile) =>
      pagesOf(body, mode, profile, { footer })[0]!.slice(2);
    expect(foot(15)).toEqual(['[pic] 72 676', 'f 72 736']);
    // Held on the paper, 792 pt tall.
    expect(foot(14)).toEqual(['[pic] 72 732', 'f 72 736']);
    expect(foot(15, 'libreoffice')).toEqual(['[pic] 72 732', 'f 72 736']);
  });

  it('goes round a frame and a floating table by the mode in LibreOffice too', () => {
    // Beside a table Word keeps half a point off: 372.5.
    for (const [first, x, byLibreOffice] of [
      [frame, 122, 122],
      [floating, 373, 372],
    ] as const) {
      const from = (mode: Mode, profile: Profile): number =>
        Number(
          headed(first + p(t(words(14))), mode, profile)
            .find((s) => s.startsWith('n*'))!
            .split(' ')[1],
        );
      expect(EVERY.map(([mode, profile]) => from(mode, profile))).toEqual([
        x,
        72,
        byLibreOffice,
        72,
      ]);
    }
  });

  it('holds a drawing on the paper up to mode 14, and nowhere after', () => {
    const header = p(picture({ y: -60, x: 200 }) + t('h'));
    const tops = EVERY.map(([mode, profile]) => headed(header, mode, profile)[0]);
    expect(tops).toEqual(['[pic] 272 -24', '[pic] 272 0', '[pic] 272 0', '[pic] 272 0']);
  });

  it('leaves a drawing behind it by its own paragraph', () => {
    const header = p(t('h')) + p(picture({ y: 5, w: 50, behind: true }) + t('i'));
    for (const [mode, profile] of EVERY) {
      expect(headed(header, mode, profile)).toContain('[pic] 72 61');
    }
  });

  it('sets a table beside a drawing that leaves it room', () => {
    expect(headed(p(picture({ y: 20 }) + t('h')) + row(p(t('one'))))).toEqual(
      expect.arrayContaining(['h 72 36', '[pic] 72 56', 'one 132 56', 'two 332 56']),
    );
  });
});

describe('the text of a page beside what its header and its footer hold', () => {
  const page = p(t(words(14))) + p(t(words(80)));

  it('goes round a drawing, behind the text too, or below it', () => {
    for (const [mode, profile] of EVERY) {
      const [across, beside] = profile === 'word' ? [13, 11] : [14, 12];
      for (const behind of [false, true]) {
        const at = headed(p(picture({ y: 100, w: 50, behind }) + t('h')), mode, profile, page);
        expect(at).toContain(`n*${String(across)} 72 112`);
        for (const y of [132, 152, 172])
          expect(at).toContain(`n*${String(beside)} 122 ${String(y)}`);
        expect(at).toContain(`n*${String(across)} 72 192`);
      }
      const under = headed(p(picture({ y: 50, wrap: 'TopAndBottom' }) + t('h')), mode, profile);
      expect(under).toEqual(['h 72 36', '[pic] 72 86', 'body 72 136', 'b2 72 156']);
      const over = headed(p(picture({ y: 36, wrap: 'None' }) + t('h')), mode, profile);
      expect(over).toContain('body 72 72');
    }
  });

  it('goes round a footer’s, a frame and a floating table', () => {
    const footer = p(picture({ y: -100, w: 50 }) + t('f'));
    const [first] = pagesOf(lines('a', 40), 15, 'word', { footer });
    expect(first!.slice(27)).toEqual(
      [
        'a28 72 612',
        '[pic] 72 636',
        'a29 122 632',
        'a30 122 652',
        'a31 122 672',
        'a32 72 692',
        'f 72 736',
      ].sort((a, b) => Number(a.split(' ')[2]) - Number(b.split(' ')[2])),
    );
    const lower = (s: string): string => s.replace(/(w:(tblpY|y)=)"720"/, '$1"1440"');
    expect(headed(lower(frame) + p(t('h')))).toContain('body 122 72');
    expect(headed(lower(floating) + p(t('h')))).toContain('body 373 72');
  });

  it('goes round one that moved the header’s own lines, and one in its table', () => {
    const up = p(t('h1')) + p(t('h2')) + p(picture({ y: -30, w: 50, h: 80 }) + t('h3'));
    expect(headed(up).slice(-2)).toEqual(['body 122 96', 'b2 122 116']);
    expect(headed(up, 14).slice(-2)).toEqual(['body 122 96', 'b2 122 116']);
    // A picture in a cell, 10 pt past the foot of the header.
    const inCell = row(p(picture({ y: 0, w: 50, h: 80, inCell: 0 }) + t('one')), p(t('two')), {
      height: 20,
      exact: true,
    });
    expect(headed(inCell, 14)).toContain('body 122 72');
  });

  it('goes round it on the pages that show it', () => {
    const header = p(picture({ y: 36, w: 50 }) + t('h'));
    const pages = pagesOf(lines('a', 70), 15, 'word', { header, section: '<w:titlePg/>' });
    expect(pages.map((s) => s.find((k) => /^a\d/.test(k)))).toEqual([
      'a1 72 72',
      'a33 122 72',
      'a65 122 72',
    ]);
  });

  it('goes beside one down the whole page that leaves it a side', () => {
    const header = p(picture({ x: 200, y: 30, w: 268, h: 690 }) + t('h'));
    expect(headed(header, 15, 'word', p(t(words(12)))).slice(2)).toEqual([
      'n*5 72 72',
      'n*5 72 92',
      'n*2 72 112',
    ]);
  });

  it('goes round it with a paragraph that goes on to its page', () => {
    // Bug51170.docx, 53379.doc: a page number in a frame at each page's foot.
    const header = p(picture({ from: 'page', x: 72, y: 72, w: 100, h: 40 }) + t('h'));
    const first = p(t(`${words(12)}`) + '<w:r><w:br w:type="page"/></w:r>' + t(words(30)));
    for (const mode of [14, 15] as const) {
      const carried = pagesOf(lines('a', 27) + p(t(words(90))), mode, 'word', { header });
      expect(carried[0]!.slice(-2)).toEqual(['n*13 72 672', 'n*13 72 692']);
      const round = ['n*10 172 72', 'n*10 172 92', 'n*5 72 112'];
      expect(carried[1]!.slice(2)).toEqual(round);
      const loose = p(t(words(90))).replace('<w:pPr>', '<w:pPr><w:widowControl w:val="0"/>');
      expect(pagesOf(lines('a', 27) + loose, mode, 'word', { header })[1]!.slice(2)).toEqual(round);
      // …and after a page break in it.
      expect(pagesOf(first, mode, 'word', { header }).map((s) => s.slice(2))).toEqual([
        ['n*10 172 72', 'n*2 172 92'],
        ['n*10 172 72', 'n*10 172 92', 'n*10 72 112'],
      ]);
    }
  });

  it('leaves its own drawing behind with a line that goes on to the next page', () => {
    // special_styles.docx: a line broken beside a frame stood so on the page after.
    const ref = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const text = p(
      picture({ w: 100, h: 80 }) + t(words(20)) + t(' m m') + ref + t(` ${words(30)}`),
    );
    const pages = pagesOf(lines('a', 28) + text, 15, 'word', { notes: [p(t('note'))] });
    expect(pages[0]!.slice(-2)).toEqual(['n*10 172 632', 'n*10 172 652']);
    expect(pages[1]!.slice(0, 2)).toEqual([`m m1 ${words(12)} 72 72`, 'n*13 72 92']);
  });

  it('asks nothing of the text where it stands wholly outside it', () => {
    // 53379.doc: a page number in a frame, in a footer.
    const foot = p(t('9')).replace(
      '<w:pPr>',
      '<w:pPr><w:framePr w:w="400" w:wrap="around" w:hAnchor="margin" w:vAnchor="text" w:xAlign="right" w:y="1"/>',
    );
    const text = lines('a', 31) + p(t(words(60)));
    for (const mode of [14, 15] as const) {
      const pages = pagesOf(text, mode, 'word', { footer: foot + p(t('f')) });
      // Its first line does not stand alone at the foot of the page.
      expect(pages[0]!.filter((s) => /^[an]/.test(s)).at(-1)).toBe('a31 72 672');
      expect(pages[1]!.slice(0, 2)).toEqual(['n*13 72 72', 'n*13 72 92']);
    }
  });

  it('goes round it in the column that reaches it', () => {
    const header = p(picture({ from: 'page', x: 330, y: 72, w: 100, h: 40 }) + t('h'));
    const section = '<w:cols w:num="2" w:space="720"/>';
    const [page] = pagesOf(lines('a', 29) + p(t(words(40))), 15, 'word', { header, section });
    expect(page!.filter((s) => s.startsWith('n*'))).toEqual([
      'n*3 430 72',
      'n*3 430 92',
      'n*6 324 112',
      'n*6 324 132',
      'n*4 324 152',
      'n*6 72 652',
      'n*6 72 672',
      'n*6 72 692',
    ]);
  });

  it('goes round none on the first page of a section that has no such header', () => {
    const header = p(picture({ y: 36, w: 50 }) + t('h'));
    const first = p(t('one')).replace(
      '</w:pPr>',
      `<w:sectPr><w:headerReference w:type="default" r:id="rId10"/>${PAGE}</w:sectPr></w:pPr>`,
    );
    const pages = pagesOf(first + p(t('two')), 15, 'word', { header, section: '<w:titlePg/>' });
    expect(pages.map((s) => s.at(-1))).toEqual(['one 122 72', 'two 72 72']);
  });

  it('leaves the lines of a turned sheet as they are', () => {
    const section = '<w:textDirection w:val="tbRl"/>';
    const plain = pagesOf(body, 15, 'word', { header: p(t('h')), section })[0]!;
    // It stands where the first line would, on a sheet that is not turned.
    const header = p(picture({ y: 216, w: 50 }) + t('h'));
    const drawn = pagesOf(body, 15, 'word', { header, section })[0]!;
    expect(drawn.filter((s) => !s.startsWith('[pic]'))).toEqual(plain);
  });

  it('goes round it where the header counts its pages', () => {
    const field =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    expect(headed(p(picture({ y: 36, w: 50 }) + field))).toContain('body 122 72');
  });

  it('runs over one that leaves it no room on the page', () => {
    for (const [mode, profile] of EVERY) {
      for (const f of [
        { w: 460, h: 700 },
        { w: 468, h: 680 },
        { w: 100, h: 690, wrap: 'TopAndBottom' },
      ] satisfies Array<Picture>) {
        const header = p(picture({ y: 30, ...f }) + t('h'));
        const pages = pagesOf(body, mode, profile, { header });
        expect(pages).toEqual([['h 72 36', '[pic] 72 66', 'body 72 72', 'b2 72 92']]);
      }
    }
  });
});

describe('a drawing over the lines before it that leaves them no room', () => {
  // What Word does here has not been asked. A text frame goes on to the next page
  // (tests/framed-tables.test.ts); a drawing stays with them, as before.
  it('stays on their page, unlike a text frame', () => {
    for (const [mode, profile] of EVERY)
      for (const wrap of ['Square', 'TopAndBottom'] as const) {
        const over = p(t('b') + picture({ w: 468, h: 600, wrap, from: 'margin' }));
        const [first] = pagesOf(lines('a', 3) + over + lines('q', 2), mode, profile);
        expect(first!.some((item) => item.startsWith('[pic]'))).toBe(true);
      }
  });
});
