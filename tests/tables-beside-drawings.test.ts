import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import {
  FONTS,
  PAGE,
  PNG,
  lines,
  modeXml,
  p,
  pagesOf,
  picture,
  row,
  t,
  words,
} from './fixtures/wrapped-text';
import type { Picture, Profile } from './fixtures/wrapped-text';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §20.4.2.3 — a table beside the drawings of its page, as Word for Mac and
// LibreOffice set it (probes cwk to cwp in .git/wip-wsym/cw, 144 cases, most in
// compatibility modes 14 and 15). The column runs from x 72 to 540, a row is 20 pt.

interface Kind {
  readonly pr?: string;
  /** Of an automatic width, its columns by their text. */
  readonly auto?: boolean;
  readonly text?: string;
  readonly margin?: number;
  readonly rules?: boolean;
  /** Its columns by their text, whatever width it states. */
  readonly autofit?: boolean;
  /** The lines of each row, `text` or its own word on each. */
  readonly tall?: number;
}
const IND = '<w:tblInd w:w="0" w:type="dxa"/>';
const CENTRED = '<w:jc w:val="center"/>';
const RIGHT = '<w:jc w:val="right"/>';
const COLOURS = {
  top: 'FF0000',
  left: '000000',
  bottom: '00FF00',
  right: '000000',
  insideH: '0000FF',
};
const RULES = `<w:tblBorders>${Object.entries(COLOURS)
  .map(([s, c]) => `<w:${s} w:val="single" w:sz="8" w:space="0" w:color="${c}"/>`)
  .join('')}</w:tblBorders>`;
/** A table of one column, its rows `q1` and on. */
const table = (w: number, rows: number, kind: Kind = {}): string => {
  const { pr = IND, auto = false, text, margin = 0, rules = false, tall = 1 } = kind;
  const { autofit = auto } = kind;
  const width = auto ? 'w:w="0" w:type="auto"' : `w:w="${String(w * 20)}" w:type="dxa"`;
  const side = `w:w="${String(margin * 20)}" w:type="dxa"`;
  const cells = Array.from(
    { length: rows },
    (_, i) =>
      `<w:tr><w:tc><w:tcPr><w:tcW ${width}/></w:tcPr>${p(t(text ?? `q${String(i + 1)}`)).repeat(tall)}</w:tc></w:tr>`,
  );
  return (
    `<w:tbl><w:tblPr><w:tblW ${width}/>${pr}${rules ? RULES : ''}${autofit ? '' : '<w:tblLayout w:type="fixed"/>'}` +
    `<w:tblCellMar><w:left ${side}/><w:right ${side}/></w:tblCellMar></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="${String(w * 20)}"/></w:tblGrid>${cells.join('')}</w:tbl>`
  );
};
/** A line `x` with a drawing of 100 by 70 pt, which stands from its top. */
const drawing = (f: Picture = {}): string => p(picture({ w: 100, h: 70, ...f }) + t('x'));

type Mode = 14 | 15;
/** Where the rows of the table stand, the pages parted by `|`. */
const rowsOf = (body: string, mode?: Mode, profile?: Profile, header?: string): Array<string> =>
  pagesOf(body + p(t('end')), mode, profile, header === undefined ? {} : { header }).flatMap(
    (page, i) => [
      ...(i > 0 ? ['|'] : []),
      ...page
        .filter((s) => /^(q|n)/.test(s))
        .map((s) => (s.startsWith('q') ? s.split(' ').slice(1).join(' ') : s)),
    ],
  );
/** `n` rows from this height, all at `x`. */
const at = (x: number, y: number, n = 4): Array<string> =>
  Array.from({ length: n }, (_, i) => `${String(x)} ${String(y + 20 * i)}`);

describe('a table beside a drawing', () => {
  it('stands in the room it has there, or below', () => {
    for (const mode of [14, 15] as const) {
      expect(rowsOf(drawing() + table(100, 4), mode)).toEqual(at(172, 92));
      expect(rowsOf(drawing() + table(368, 4), mode)).toEqual(at(172, 92));
      expect(rowsOf(drawing() + table(370, 4), mode)).toEqual(at(72, 142));
      // LibreOffice moves none across.
      for (const w of [100, 370]) {
        const by = rowsOf(drawing() + table(w, 4), mode, 'libreoffice');
        expect(by).toEqual(at(72, 142));
      }
    }
  });

  it('takes any room that holds it in mode 15, up to 14 the one a line begins in', () => {
    // 60 pt before the drawing and 308 after it.
    const body = drawing({ x: 60 }) + table(100, 4);
    expect(rowsOf(body, 15)).toEqual(at(232, 92));
    expect(rowsOf(body, 14)).toEqual(at(72, 142));
    expect(rowsOf(body, 15, 'libreoffice')).toEqual(at(72, 142));
  });

  it('lines up in its room, and at the right is asked from the right in mode 15', () => {
    const centred = drawing() + table(100, 4, { pr: CENTRED });
    const right = drawing({ x: 150 }) + table(100, 4, { pr: RIGHT });
    for (const mode of [14, 15] as const) {
      expect(rowsOf(centred, mode)).toEqual(at(306, 92));
      // LibreOffice centres it in the column, where it meets nothing.
      expect(rowsOf(centred, mode, 'libreoffice')).toEqual(at(256, 92));
      const under = drawing({ x: 'right' }) + table(100, 4, { pr: RIGHT });
      expect(rowsOf(under, mode)).toEqual(at(340, 92));
      expect(rowsOf(under, mode, 'libreoffice')).toEqual(at(440, 142));
    }
    expect(rowsOf(right, 15)).toEqual(at(440, 92));
    expect(rowsOf(right, 14)).toEqual(at(122, 92));
  });

  it('from right to left stands beside none up to mode 14', () => {
    const body = drawing() + table(100, 4, { pr: '<w:bidiVisual/>' });
    expect(rowsOf(body, 15)).toEqual(at(440, 92));
    expect(rowsOf(body, 14)).toEqual(at(440, 142));
    // From the right, as one set there.
    const middle = drawing({ x: 150 }) + table(100, 4, { pr: '<w:bidiVisual/>' });
    expect(rowsOf(middle, 15)).toEqual(at(440, 92));
    // One set at its far side, the left, takes the room (our probe cwq 10, 11).
    const left = table(100, 4, { pr: `<w:bidiVisual/>${RIGHT}` });
    expect(rowsOf(drawing() + left, 14)).toEqual(at(172, 92));
  });

  it('goes below one wrapped top and bottom, narrow as it is', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      for (const mode of [14, 15] as const) {
        const across = drawing({ y: 20, wrap: 'TopAndBottom' }) + table(100, 2);
        expect(rowsOf(across, mode, profile)).toEqual(at(72, 162, 2));
      }
    }
  });

  it('takes no room up to mode 14 that would hold no line', () => {
    // 14 pt, though the table is narrower yet.
    expect(rowsOf(drawing({ w: 454, y: 20 }) + table(10, 2), 14)[0]).toBe('72 162');
    expect(rowsOf(drawing({ w: 440, y: 20 }) + table(10, 2), 14)[0]).toBe('512 92');
  });

  it('goes below a frame that lets nothing stand beside it', () => {
    const frame = (wrap: string): string =>
      p(t('f')).replace(
        '<w:pPr>',
        `<w:pPr><w:framePr w:w="2000" w:h="1400" w:hRule="exact" w:wrap="${wrap}" w:vAnchor="page" w:hAnchor="page" w:x="1440" w:y="1440"/>`,
      );
    for (const mode of [14, 15] as const) {
      expect(rowsOf(frame('notBeside') + table(100, 2), mode)).toEqual(at(72, 142, 2));
      expect(rowsOf(frame('around') + table(100, 2), mode)).toEqual(at(172, 72, 2));
    }
  });

  it('keeps an indent out of the room with every row', () => {
    const body = drawing() + table(375, 4, { pr: '<w:tblInd w:w="-200" w:type="dxa"/>' });
    expect(rowsOf(body, 15)).toEqual(at(162, 92));
  });

  it('is asked again under the first of two that ends', () => {
    // 68 pt between them; under the left one 268.
    const two =
      p(picture({ w: 200, h: 40 }) + picture({ w: 200, h: 90, x: 268 }) + t('x')) + table(250, 3);
    for (const mode of [14, 15] as const) expect(rowsOf(two, mode)).toEqual(at(72, 112, 3));
  });

  it('stands at the wider side of one that has text there alone', () => {
    const body = drawing({ x: 100, side: 'largest' }) + table(90, 4);
    expect(rowsOf(body, 15)).toEqual(at(272, 92));
    // LibreOffice lets a table run under one with text at one side only…
    const wide = drawing({ x: 100, side: 'largest' }) + table(200, 4);
    expect(rowsOf(wide, 15, 'libreoffice')).toEqual(at(72, 92));
    // …and moves one across beside a floating table.
    const floating = table(100, 3, {
      pr: '<w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1440" w:tblpY="1440"/>',
      text: 'float',
    });
    expect(rowsOf(floating + p(t('x')) + table(100, 2), 15, 'libreoffice')[0]).toBe('172 92');
  });

  it('begins over a drawing the text hugs, and runs on beside it, up to mode 14', () => {
    const body = drawing({ y: 30, wrap: 'Tight' }) + table(400, 3);
    // The first row is 20 pt from y 92, the drawing begins at 102.
    expect(rowsOf(body, 14)).toEqual(['72 92', ...at(72, 172, 2)]);
    expect(rowsOf(body, 15)).toEqual(at(72, 172, 3));
    const square = drawing({ y: 30 }) + table(400, 3);
    expect(rowsOf(square, 14)).toEqual(at(72, 172, 3));
    // Beside another too: the first row stands right of the one, over the other,
    // and the next go below the other, at the column's edge again.
    const two =
      p(
        picture({ w: 100, h: 70, wrap: 'Tight' }) +
          picture({ w: 60, h: 70, x: 300, y: 30, wrap: 'Tight' }) +
          t('x'),
      ) + table(360, 3);
    expect(rowsOf(two, 14)).toEqual(['172 92', ...at(72, 172, 2)]);
  });

  it('hangs its margins out of the room up to mode 14', () => {
    const wide = (w: number): string => drawing() + table(w, 4, { margin: 5 });
    expect(rowsOf(wide(378), 14)[0]).toBe('172 92');
    expect(rowsOf(wide(380), 14)[0]).toBe('72 142');
    expect(rowsOf(wide(368), 15)[0]).toBe('177 92');
    expect(rowsOf(wide(370), 15)[0]).toBe('77 142');
  });
});

describe('a table that comes to stand beside a drawing further down', () => {
  const under = drawing({ y: 60 });

  it('goes row by row up to mode 14, and whole from 15 on', () => {
    expect(rowsOf(under + table(400, 6), 14)).toEqual([...at(72, 92, 2), ...at(72, 202)]);
    expect(rowsOf(under + table(400, 6), 15)).toEqual(at(72, 202, 6));
    expect(rowsOf(under + table(400, 6), 15, 'libreoffice')).toEqual(at(72, 202, 6));
    // Beside it, the rows over it stand where they would, or with the rest.
    expect(rowsOf(under + table(100, 6), 14)).toEqual([...at(72, 92, 2), ...at(172, 132)]);
    expect(rowsOf(under + table(100, 6), 15)).toEqual(at(172, 92, 6));
  });

  it('moves a row across by the room, with the place it began in', () => {
    // Centred at 256, a row beside the drawing stands 100 further right, and one
    // that has no such place there goes below (our probe cwq 5–8).
    const centred = (w: number): Array<string> =>
      rowsOf(drawing({ w, y: 60 }) + table(100, 6, { pr: CENTRED }), 14);
    expect(centred(100)).toEqual([...at(256, 92, 2), ...at(356, 132)]);
    expect(centred(200)).toEqual([...at(256, 92, 2), ...at(256, 202)]);
    // Its margins hang out there as at its start (cwq 1–4).
    const margins = (w: number): Array<string> =>
      rowsOf(under + table(w, 4, { margin: 5 }), 14).slice(2);
    expect(margins(378)).toEqual(at(172, 132, 2));
    expect(margins(380)).toEqual(at(72, 202, 2));
    // One from right to left goes below.
    const turned = rowsOf(
      drawing({ y: 60, x: 368 }) + table(100, 4, { pr: '<w:bidiVisual/>' }),
      14,
    );
    expect(turned).toEqual([...at(440, 92, 2), ...at(440, 202, 2)]);
  });

  it('begins at the edge of the column again below a drawing it had no room beside', () => {
    // Our probe cwr 15: 400 pt go beside the first, not the second.
    const body =
      p(picture({ w: 60, h: 40, y: 60 }) + picture({ w: 120, h: 40, y: 110 }) + t('x')) +
      table(400, 6);
    expect(rowsOf(body, 14)).toEqual([...at(72, 92, 2), ...at(132, 132, 2), ...at(72, 222, 2)]);
  });

  it('goes into a gap between two only if that is as tall as the way it came', () => {
    // Our probes cwr and cws. The third row, from y 132, meets the first drawing at
    // 140 and comes to its foot at 160: 28 pt.
    const rows = (gap: number): Array<string> =>
      rowsOf(
        p(picture({ y: 68, h: 20 }) + picture({ y: 88 + gap, h: 20 }) + t('x')) + table(450, 5),
        14,
      );
    expect(rows(28)).toEqual([...at(72, 92, 2), '72 160', ...at(72, 208, 2)]);
    expect(rows(27)).toEqual([...at(72, 92, 2), ...at(72, 207, 3)]);
    // So does the first row of one, from y 92 to 122.
    const first = (gap: number): string =>
      rowsOf(
        p(picture({ y: 0, h: 50 }) + picture({ y: 50 + gap, h: 20 }) + t('x')) + table(450, 1),
        14,
      )[0]!;
    expect(first(30)).toBe('72 122');
    expect(first(29)).toBe('72 171');
  });

  it('goes back to its own place on the next page', () => {
    const long = drawing({ y: 560, h: 85 }) + table(100, 40);
    const rows = rowsOf(long, 14);
    const turn = rows.indexOf('|');
    expect(rows[0]).toBe('72 92');
    expect(rows[turn - 1]!.split(' ')[0]).toBe('172');
    expect(rows[turn + 1]).toBe('72 72');
  });

  it('breaks over it where the page has no room under it', () => {
    // The page holds 32 rows, and 28 of them over the drawing.
    const body = drawing({ y: 580, h: 60 }) + table(400, 34);
    for (const mode of [14, 15] as const) {
      expect(rowsOf(body, mode)).toEqual([...at(72, 92, 28), '|', ...at(72, 72, 6)]);
    }
    // One in the bottom margin is not asked, however long the table.
    const margin = p(picture({ w: 100, h: 40, y: 730, from: 'page' }) + t('x')) + table(100, 40);
    expect(rowsOf(margin, 15)[0]).toBe('72 92');
    // One that stands at the page's top leaves it none over it either.
    const tall = drawing({ h: 640 }) + table(400, 2);
    for (const profile of ['word', 'libreoffice'] as const) {
      for (const mode of [14, 15] as const) {
        expect(rowsOf(tall, mode, profile)).toEqual(['|', ...at(72, 72, 2)]);
      }
    }
  });

  it('parts with rules of its own at either side of the gap', () => {
    const rulesOf = (body: string): Array<string> => {
      const { flow } = Ream.parse(
        buildDocxFromBody(`${body}<w:sectPr>${PAGE}</w:sectPr>`, {
          images: { rIdP: PNG },
          settingsXml: modeXml(14),
        }),
      );
      const { pages } = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        layoutProfile: 'word',
      });
      const all = pages[0]!.commands.flatMap((c) => {
        if (c.type !== 'border' || (c.side !== 'top' && c.side !== 'bottom')) return [];
        const y = Math.round(c.side === 'top' ? c.y : c.y + c.height);
        return [`${String(y)} ${c.borderColorHex.replace('#', '')}`];
      });
      return [...new Set(all)].sort((a, b) => parseInt(a, 10) - parseInt(b, 10));
    };
    // With its rules a row is 21 pt: one stands over the drawing, three under it.
    // The top is red, the bottom green and what is between them blue.
    const inBody = rulesOf(under + table(400, 4, { rules: true }) + p(t('end')));
    const rules = (from: number, to: number): Array<string> => [
      `${String(from)} FF0000`,
      ...at(0, from + 21, (to - from) / 21 - 1).map(
        (_, i) => `${String(from + 21 * (i + 1))} 0000FF`,
      ),
      `${String(to)} 00FF00`,
    ];
    expect(inBody).toEqual([...rules(93, 114), ...rules(203, 266)]);
    // In a cell too.
    const inCell = rulesOf(
      row(p(picture({ w: 80, h: 70, y: 60 }) + t('x')) + table(140, 4, { rules: true }) + p('')),
    );
    expect(inCell).toEqual([...rules(93, 114), ...rules(203, 266)]);
  });
});

describe('a table of an automatic width beside a drawing', () => {
  const body = drawing({ w: 368 }) + table(468, 2, { auto: true, text: words(6) });

  it('is narrowed to the room up to mode 14, and goes below from 15 on', () => {
    expect(rowsOf(body, 14)).toEqual(
      [92, 112, 132, 152, 172, 192].map((y) => `n*2 440 ${String(y)}`),
    );
    expect(rowsOf(body, 15)).toEqual(['n*6 72 142', 'n*6 72 162']);
    expect(rowsOf(body, 14, 'libreoffice')).toEqual(['n*6 72 142', 'n*6 72 162']);
    // One of a stated width is not.
    for (const autofit of [false, true]) {
      const stated = drawing({ w: 368 }) + table(200, 2, { text: words(3), autofit });
      expect(rowsOf(stated, 14)[0], String(autofit)).toBe('n*3 72 142');
    }
    // Nor one that is half the column wide.
    const half = table(234, 2, { autofit: true }).replace(
      '<w:tblW w:w="4680" w:type="dxa"/>',
      '<w:tblW w:w="2500" w:type="pct"/>',
    );
    expect(half).toContain('"pct"');
    expect(rowsOf(drawing({ w: 368 }) + half, 14)[0]).toBe('72 142');
    // Nor one whose columns are fixed.
    const fixed = drawing({ w: 368 }) + table(200, 2, { auto: true, autofit: false, text: 'q' });
    expect(rowsOf(fixed, 14)[0]).toBe('72 142');
  });

  it('begins narrowed where its first line has room on the page', () => {
    // Our probe cwq 15; the page ends at 720.
    const from = (n: number): Array<string> =>
      rowsOf(
        lines('l', n) +
          p(picture({ w: 368, h: 60 }) + t('x')) +
          table(468, 2, { auto: true, text: words(6) }),
        14,
      );
    expect(from(29).slice(0, 4)).toEqual(['n*2 440 672', 'n*2 440 692', '|', 'n*2 440 72']);
    expect(from(31)).toEqual(['|', 'n*6 72 72', 'n*6 72 92']);
  });

  it('is laid once: one the page turn brings under a drawing keeps its width', () => {
    const header = p(picture({ w: 368, h: 60, x: 72, y: 72, from: 'page' }) + t('h'));
    const body = lines('l', 32) + table(468, 2, { auto: true, text: words(6) });
    expect(rowsOf(body, 14, 'word', header)).toEqual(['|', 'n*6 72 132', 'n*6 72 152']);
  });

  it('is narrowed in a cell by its own text, whatever the table round it says', () => {
    const inner = table(200, 3, { auto: true, text: words(3), rules: true });
    const body = row(p(picture({ w: 120, h: 90 }) + t('x')) + inner + p(''));
    const at14 = rowsOf(body, 14);
    // Two words to a line in the 80 pt, and no gap between the rows.
    expect(at14.map((s) => s.split(' ')[0])).toEqual(['n*2', 'n*1', 'n*2', 'n*1', 'n*2', 'n*1']);
    const ys = at14.map((s) => Number(s.split(' ')[2]));
    expect(Math.max(...ys.slice(1).map((y, i) => y - ys[i]!))).toBeLessThanOrEqual(21);
  });
});

describe('a table in a cell, and one under a header’s drawing', () => {
  it('follows the same rules in a cell', () => {
    const inCell = (f: Picture, w: number, n: number): string =>
      row(p(picture({ w: 80, h: 70, ...f }) + t('x')) + table(w, n) + p(''));
    for (const mode of [14, 15] as const) {
      expect(rowsOf(inCell({}, 100, 3), mode)).toEqual(at(152, 92, 3));
      expect(rowsOf(inCell({}, 140, 3), mode)).toEqual(at(72, 142, 3));
      expect(rowsOf(inCell({}, 100, 3), mode, 'libreoffice')).toEqual(at(72, 142, 3));
    }
    // 40 pt before the drawing, 80 after it; and one further down.
    expect(rowsOf(inCell({ x: 40 }, 60, 3), 15)).toEqual(at(192, 92, 3));
    expect(rowsOf(inCell({ x: 40 }, 60, 3), 14)).toEqual(at(72, 142, 3));
    expect(rowsOf(inCell({ y: 60 }, 140, 4), 14)).toEqual([...at(72, 92, 2), ...at(72, 202, 2)]);
    expect(rowsOf(inCell({ y: 60 }, 140, 4), 15)).toEqual(at(72, 202));
  });

  it('goes below the drawing of a header on each page it runs on to', () => {
    const header = p(picture({ w: 200, h: 90, x: 0, y: 72, from: 'page' }) + t('h'));
    for (const mode of [14, 15] as const) {
      const all = rowsOf(table(400, 30), mode, 'word', header);
      const turn = all.indexOf('|');
      expect(all[0]).toBe('72 162');
      expect(all[turn + 1]).toBe('72 162');
      expect(turn).toBe(27);
      // Beside it where it has the room, on both.
      const beside = rowsOf(table(100, 40), mode, 'word', header);
      expect(beside[0]).toBe('200 72');
      expect(beside[beside.indexOf('|') + 1]).toBe('200 72');
    }
  });

  it('does not move across on a later page in mode 15', () => {
    const header = p(picture({ w: 128, h: 90, x: 72, y: 72, from: 'page' }) + t('h'));
    const body = lines('l', 6) + table(100, 40);
    const rows = rowsOf(body, 15, 'word', header);
    expect(rows[0]).toBe('72 192');
    expect(rows[rows.indexOf('|') + 1]).toBe('72 162');
  });

  it('breaks a tall row for the room under it, and leaves one it cannot break', () => {
    const header = p(picture({ w: 400, h: 90, x: 72, y: 72, from: 'page' }) + t('h'));
    const tallRow = table(450, 1, { text: words(1), tall: 90 });
    for (const mode of [14, 15] as const) {
      const rows = rowsOf(tallRow, mode, 'word', header);
      expect(rows.filter((s) => s !== '|')).toHaveLength(90);
      for (const [i, s] of rows.entries()) if (rows[i - 1] === '|') expect(s).toBe('n*1 72 162');
      // 600 pt of an exact height go nowhere under it.
      const exact = table(450, 2).replace(
        /<w:tr>(?!.*<w:tr>)/s,
        '<w:tr><w:trPr><w:trHeight w:val="12000" w:hRule="exact"/></w:trPr>',
      );
      expect(rowsOf(exact, mode, 'word', header).slice(-1)).toEqual(['72 72']);
    }
  });
});

/** A line `x` with a shape of 100 by 70 pt from its top on, of a preset or a turn, with words or none. */
interface Shape {
  readonly prst?: string;
  readonly words?: boolean;
  readonly turn?: number;
  readonly side?: string;
}
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const wsp = (id: number, { prst = 'rect', words: said = true, turn = 0 }: Shape = {}): string =>
  `<wps:wsp xmlns:wps="${WPS}"><wps:cNvPr id="${String(id)}" name="S"/><wps:cNvSpPr/><wps:spPr>` +
  `<a:xfrm${turn ? ` rot="${String(turn * 60000)}"` : ''}><a:off x="0" y="0"/><a:ext cx="1270000" cy="889000"/></a:xfrm>` +
  `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom></wps:spPr>` +
  (said ? `<wps:txbx><w:txbxContent>${p(t('in'))}</w:txbxContent></wps:txbx>` : '') +
  '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>';
const anchored = (uri: string, inner: string, side = 'bothSides'): string =>
  p(
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      `<wp:extent cx="1270000" cy="889000"/><wp:wrapSquare wrapText="${side}"/><wp:docPr id="1" name="S"/>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic>` +
      '</wp:anchor></w:drawing></w:r>' +
      t('x'),
  );
const shape = (f?: Shape): string => anchored(WPS, wsp(2, f), f?.side);
const vml = (name: string, inner: string, attrs = ''): string =>
  p(
    `<w:r><w:pict><v:${name} xmlns:v="urn:schemas-microsoft-com:vml" ${attrs}style="position:absolute;margin-left:0;margin-top:0;width:100pt;height:70pt">` +
      `${inner}<w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="square"/></v:${name}></w:pict></w:r>` +
      t('x'),
  );
const SAID = `<v:textbox inset="0,0,0,0"><w:txbxContent>${p(t('in'))}</w:txbxContent></v:textbox>`;

describe('a table beside a drawn shape in LibreOffice (probes twg to twn in .git/wip-wsym/twr)', () => {
  /** The first row's height, the same in both modes; the table is 90 pt wide in its place. */
  const top = (body: string, w = 90, profile: Profile = 'libreoffice'): number => {
    const rows = ([14, 15] as const).map(
      (mode) => rowsOf(body + table(w, 2), mode, profile).find((s) => /^72 /.test(s))!,
    );
    expect(rows[0]).toBe(rows[1]);
    return Number(rows[0]!.split(' ')[1]);
  };

  it('runs under one without words, and goes below a picture', () => {
    expect(top(shape({ words: false }))).toBe(92);
    expect(top(shape({ words: false, prst: 'ellipse' }))).toBe(92);
    expect(top(drawing())).toBe(142);
    // Turned, a picture is a drawn shape to it.
    expect(top(drawing({ turn: 30 }))).toBe(92);
    expect(top(drawing({ turn: 180 }))).toBe(92);
    // Word asks any of them.
    expect(rowsOf(shape({ words: false }) + table(100, 1), 15)[0]).toBe('172 92');
  });

  it('goes below the words of one, and the 0.2 cm under them', () => {
    expect(top(shape())).toBe(148);
    // An ellipse holds them in the box inside it: 10 pt higher, and 15 pt in.
    expect(top(shape({ prst: 'ellipse' }))).toBe(137);
    expect(top(shape({ prst: 'ellipse' }), 14)).toBe(92);
  });

  it('goes below them whichever side the text takes, and under a picture with text at one side', () => {
    for (const side of ['right', 'largest']) expect(top(shape({ side }))).toBe(148);
    for (const side of ['right', 'largest'] as const) {
      expect(top(drawing({ side }))).toBe(92);
    }
  });

  it('asks each shape of a group', () => {
    const wpg = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
    const group = (said: boolean): string =>
      anchored(
        wpg,
        `<wpg:wgp xmlns:wpg="${wpg}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="889000"/>` +
          '<a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1778000"/></a:xfrm></wpg:grpSpPr>' +
          `${wsp(3, { words: said })}${wsp(4, { words: false })}</wpg:wgp>`,
      );
    // The first of the two fills the upper half: 35 pt, and what is left under it.
    expect(top(group(true))).toBe(113);
    expect(top(group(false))).toBe(92);
  });

  it('keeps clear of a VML box with words as of a frame, and of any other by its box', () => {
    expect(top(vml('rect', ''))).toBe(92);
    expect(top(vml('rect', SAID))).toBe(142);
    expect(top(vml('shape', SAID, 'type="#_x0000_t202" '))).toBe(142);
    expect(top(vml('oval', SAID))).toBe(148);
    expect(top(vml('oval', ''))).toBe(92);
  });
});
