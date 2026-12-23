import { describe, expect, it } from 'vitest';

import { p, pagesOf, picture, t, words } from './fixtures/wrapped-text';
import type { Picture, Profile } from './fixtures/wrapped-text';
import type { OutlinePoint, WrapOutline } from '@/layout/wrap-outline';

import { outlineAsPlaced, outlineSpans, ringsOfPaths } from '@/layout/wrap-outline';

// §20.4.2.16/18/19 — text along the outline of a drawing it hugs, as Word for Mac
// (probes tws14 and tws15 in .git/wip-wsym/twr, 72 cases each) and LibreOffice (twl
// and twm there) set it. A drawing here is 120 pt square, from x 222 and y 72.

const UP: ReadonlyArray<OutlinePoint> = [
  [10800, 0],
  [21600, 21600],
  [0, 21600],
];
const BOX: ReadonlyArray<OutlinePoint> = [
  [0, 0],
  [21600, 0],
  [21600, 21600],
  [0, 21600],
];
// A cup: walls of 3000 and a floor from 14400 down.
const CUP: ReadonlyArray<OutlinePoint> = [
  [0, 0],
  [3000, 0],
  [3000, 14400],
  [18600, 14400],
  [18600, 0],
  [21600, 0],
  [21600, 21600],
  [0, 21600],
];
const RIGHT: ReadonlyArray<OutlinePoint> = [
  [0, 0],
  [21600, 21600],
  [0, 21600],
];
const MODES = [14, 15] as const;
const PROFILES: ReadonlyArray<Profile> = ['word', 'libreoffice'];
const paragraph = (f: Picture): string =>
  p(picture({ w: 120, h: 120, x: 150, wrap: 'Tight', ...f }) + t(words(120)));
/** What stands on the first page beside the drawing. */
const page = (body: string, mode: 14 | 15 = 15, profile: Profile = 'word'): Array<string> =>
  pagesOf(body, mode, profile)[0]!.filter((s) => !s.startsWith('[pic]'));
/** Where the text of each line begins, a line of 20 pt after the other: its stretches' x. */
const startsOf = (...on: Parameters<typeof page>): Array<string> => {
  const down = new Map<string, Array<string>>();
  for (const [, x, y] of page(...on).map((s) => s.split(' '))) {
    down.set(y!, [...(down.get(y!) ?? []), x!]);
  }
  return [...down.values()].map((xs) => xs.join(' '));
};
const starts = (f: Picture, mode?: 14 | 15, profile?: Profile): Array<string> =>
  startsOf(paragraph(f), mode, profile);

describe('text along a drawing it hugs (§20.4.2.18 wrapTight, §20.4.2.19 wrapThrough)', () => {
  it('begins where the outline ends between the line’s top and its foot', () => {
    // The triangle is 120 pt tall and leans 10 pt out a line of 20.
    const slope = ['72 292', '72 302', '72 312', '72 322', '72 332', '72 342', '72', '72'];
    for (const profile of PROFILES) {
      for (const mode of MODES) {
        const label = `${profile} ${String(mode)}`;
        expect(starts({ outline: UP }, mode, profile).slice(0, 8), label).toEqual(slope);
      }
    }
    const upsideDown = starts({ outline: UP, turn: 180 }).slice(0, 7);
    expect(upsideDown).toEqual(['72 342', '72 332', '72 322', '72 312', '72 302', '72 292', '72']);
  });

  it('goes by the outline stated in Word, and by the one drawn in LibreOffice', () => {
    const drawnUp = { draws: UP, outline: BOX };
    expect(starts(drawnUp).slice(0, 2)).toEqual(['72 342', '72 342']);
    expect(starts(drawnUp, 15, 'libreoffice').slice(0, 2)).toEqual(['72 292', '72 302']);
    // A picture turned goes by its box there.
    const turned = { outline: UP, turn: 180 };
    expect(starts(turned, 15, 'libreoffice').slice(0, 2)).toEqual(['72 342', '72 342']);
    // So does one upside down, and one mirrored across goes by the points.
    const mirrored = (flip: 'H' | 'V', profile?: Profile): Array<string> =>
      starts({ outline: RIGHT, flip }, 15, profile).slice(0, 2);
    expect(mirrored('V', 'libreoffice')).toEqual(['72 342', '72 342']);
    expect(mirrored('H', 'libreoffice')).toEqual(['72 342', '72 342']);
    expect(starts({ outline: RIGHT }, 15, 'libreoffice').slice(0, 2)).toEqual(['72 242', '72 262']);
    expect(mirrored('V')).toEqual(['72 342', '72 322']);
  });

  it('goes by an outline past the drawing’s extent in Word, and by what lies in it in LibreOffice', () => {
    // 20 pt further on every side: it ends at x 362, a line under the picture.
    const past: Array<OutlinePoint> = BOX.map(([x, y]) => [x ? 25200 : -3600, y ? 25200 : -3600]);
    const six = (x: string): Array<string> => Array.from({ length: 6 }, () => x);
    expect(starts({ outline: past }).slice(0, 8)).toEqual([...six('72 362'), '72 362', '72']);
    expect(starts({ outline: past }, 15, 'libreoffice').slice(0, 7)).toEqual([
      ...six('72 342'),
      '72',
    ]);
  });

  it('goes by the wrapcoords of a VML shape, turned and mirrored with it', () => {
    // Probe twf in both programs: 120 pt square, from x 222 and y 72.
    const vml = (points?: ReadonlyArray<OutlinePoint>, style = '', type = 'tight'): string =>
      p(
        '<w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" ' +
          (points ? `wrapcoords="${points.flat().join(' ')}" ` : '') +
          'style="position:absolute;margin-left:150pt;margin-top:0;width:120pt;height:120pt;' +
          `mso-wrap-distance-left:0;mso-wrap-distance-right:0;${style}">` +
          `<w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="${type}"/>` +
          '</v:rect></w:pict></w:r>' +
          t(words(120)),
      );
    const first = (...of: Parameters<typeof vml>): Array<string> =>
      startsOf(vml(...of)).slice(0, 2);
    expect(first(UP)).toEqual(['72 292', '72 302']);
    expect(first(RIGHT)).toEqual(['72 242', '72 262']);
    expect(first(RIGHT, 'flip:x;')).toEqual(['72 342', '72 342']);
    expect(first(UP, 'rotation:180;')).toEqual(['72 342', '72 332']);
    expect(first(CUP, '', 'through')[0]).toBe('72 239 342');
    expect(first(CUP, '', 'tight')[0]).toBe('72 342');
    // One that names no outline keeps the text off its box, and so does a square one.
    expect(first()).toEqual(['72 342', '72 342']);
    expect(first(UP, '', 'square')).toEqual(['72 342', '72 342']);
  });

  it('goes by the shapes of a group in LibreOffice, each as it stands', () => {
    const member = (x: number, y: number, w: number, h: number, turn = 0): string =>
      `<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm rot="${String(turn * 60000)}"><a:off x="${String(x)}" y="${String(y)}"/><a:ext cx="${String(w)}" cy="${String(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>`;
    const box = '<a:off x="0" y="0"/><a:ext cx="1524000" cy="1524000"/>';
    const group =
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wpg:cNvGrpSpPr/>' +
      `<wpg:grpSpPr><a:xfrm>${box}<a:chOff x="0" y="0"/><a:chExt cx="120" cy="120"/></a:xfrm></wpg:grpSpPr>` +
      // A floor of 20 that hangs out at the foot, and a box of 40 × 20 turned upright, from 30 to 50.
      `${member(0, 110, 120, 20)}${member(20, 0, 40, 20, 90)}</wpg:wgp></a:graphicData>`;
    const of = (profile: Profile): Array<string> =>
      startsOf(
        p(
          picture({ w: 120, h: 120, x: 150, wrap: 'Tight', draws: BOX }).replace(
            /<a:graphicData.*<\/a:graphicData>/u,
            group,
          ) + t(words(120)),
        ),
        15,
        profile,
      );
    const beside = ['72 272', '72 272', '72', '72', '72', '72 342', '72 342', '72'];
    expect(of('libreoffice').slice(0, 8)).toEqual(beside);
    expect(of('word').slice(0, 2)).toEqual(['72 342', '72 342']);
  });

  it('goes through one with a gap in it, in each stretch of the line', () => {
    const wide = { outline: CUP, x: 100, w: 240 };
    // Walls of 33.3 pt round a gap of 173.3, and a floor from 80 pt down.
    const cup = ['72 205 412', '72 205 412', '72 205 412', '72 205 412', '72 412', '72 412', '72'];
    for (const profile of PROFILES) {
      expect(starts({ ...wide, wrap: 'Through' }, 15, profile).slice(0, 7), profile).toEqual(cup);
      expect(starts(wide, 15, profile).slice(0, 2), profile).toEqual(['72 412', '72 412']);
    }
    expect(page(paragraph({ ...wide, wrap: 'Through' })).slice(0, 4)).toEqual([
      'n*2 72 72',
      'n*4 205 72',
      'n*3 412 72',
      'n*2 72 92',
    ]);
  });

  it('passes over a stretch beyond the second that is too narrow for a word', () => {
    // 27 pt at the right, a word being 33.
    const narrow = { outline: CUP, x: 100, w: 341, wrap: 'Through' as const };
    expect(starts(narrow).slice(0, 2)).toEqual(['72 219', '72 219']);
  });

  it('keeps the distances off the outline', () => {
    const off = { outline: UP, over: 20, under: 20, aside: 9 };
    // Up to mode 14 none over and under it.
    const aside = ['72 301', '72 311', '72 321', '72 331', '72 341', '72 351', '72'];
    expect(starts(off, 14).slice(0, 7)).toEqual(aside);
    // From mode 15 on a line keeps off what stands within them, by the whole of those aside.
    const round = ['72 311', '72 321', '72 331', '72 341', '72 351', '72 351', '72 351', '72'];
    expect(starts(off).slice(0, 8)).toEqual(round);
    // LibreOffice rounds them off: 9 pt aside at the outline's height, 5.4 at 20 of 25 below.
    const last = starts({ ...off, under: 25 }, 15, 'libreoffice').slice(5, 8);
    expect(last).toEqual(['72 351', '72 351', '72 347']);
  });

  it('goes down beside a slope line by line until a word has room', () => {
    // As wide as the column: at the top there is room beside it, lower down none.
    const wide = { outline: UP, x: 0, w: 468 };
    expect(starts(wide).slice(0, 7)).toEqual([
      '72 345',
      '72 384',
      '72 423',
      '72 462',
      '72 501',
      '72',
      '72',
    ]);
    const down = page(paragraph({ ...wide, turn: 180 }));
    expect(down[0]).toMatch(/ 72 92$/u);
    // One as wide as the column for ten lines, and narrowing from there.
    const deep: Array<OutlinePoint> = [
      [0, 0],
      [21600, 0],
      [21600, 14400],
      [10800, 21600],
      [0, 14400],
    ];
    expect(page(paragraph({ x: 0, w: 468, h: 300, outline: deep }))[0]).toMatch(/ 72 292$/u);
    // Under a box as wide as the column it begins at the box's foot, beside the outline.
    const both = p(
      picture({ w: 468, h: 30 }) +
        picture({ w: 120, h: 120, x: 150, wrap: 'Tight', outline: BOX }) +
        t(words(60)),
    );
    expect(page(both).slice(0, 2)).toEqual(['n*4 72 102', 'n*5 342 102']);
  });

  it('goes on in three stretches over the page', () => {
    // Two posts down the whole page, joined above its text.
    const posts: Array<OutlinePoint> = [
      [0, 0],
      [21600, 0],
      [21600, 21600],
      [18600, 21600],
      [18600, 600],
      [3000, 600],
      [3000, 21600],
      [0, 21600],
    ];
    const drawing: Picture = { from: 'page', x: 172, y: 50, w: 240, h: 700, wrap: 'Through' };
    const [first, second] = pagesOf(p(t(words(400))), 15, 'word', {
      header: p(picture({ ...drawing, outline: posts }) + t('h')),
    }).map((on) => on.filter((s) => s.startsWith('n')).map((s) => s.split(' ')[1]!));
    const line = ['72', '205', '412'];
    expect(first!.slice(0, 6)).toEqual([...line, ...line]);
    expect(first).toHaveLength(32 * 3);
    expect(second!.slice(0, 6)).toEqual([...line, ...line]);
  });

  it('keeps the stretches at the side the drawing names', () => {
    expect(starts({ outline: UP, side: 'right' }).slice(0, 2)).toEqual(['292', '302']);
    expect(starts({ outline: UP, side: 'left' }).slice(0, 2)).toEqual(['72', '72']);
  });
});

describe('outlineSpans', () => {
  const NONE = { leftPt: 0, topPt: 0, rightPt: 0, bottomPt: 0 };
  const line = (topPt: number, footPt: number) => ({ topPt, footPt });
  const of = (...rings: Array<ReadonlyArray<OutlinePoint>>): WrapOutline => ({ rings });

  it('covers nothing over, under and beside the outline', () => {
    const box: ReadonlyArray<OutlinePoint> = [
      [10, 10],
      [20, 10],
      [20, 20],
      [10, 20],
    ];
    expect(outlineSpans(of(box), line(0, 10), NONE)).toEqual([]);
    expect(outlineSpans(of(box), line(20, 30), NONE)).toEqual([]);
    expect(outlineSpans(of(box), line(9, 11), NONE)).toEqual([[10, 20]]);
    // One of no width parts the line, and a level one covers the line it runs through.
    const upright: ReadonlyArray<OutlinePoint> = [
      [5, 0],
      [5, 30],
    ];
    expect(outlineSpans(of(upright), line(10, 20), NONE)).toEqual([[5, 5]]);
    const level: ReadonlyArray<OutlinePoint> = [
      [0, 15],
      [40, 15],
    ];
    expect(outlineSpans(of(level), line(10, 20), NONE)).toEqual([[0, 40]]);
    expect(outlineSpans(of(level), line(15, 20), NONE)).toEqual([]);
  });

  it('takes a slope for one stretch, also of an outline the text goes through', () => {
    const spans = outlineSpans({ rings: [UP], through: true }, line(10000, 12000), NONE);
    expect(spans).toEqual([[4800, 16800]]);
    const bent: ReadonlyArray<OutlinePoint> = [
      [5, 0],
      [10, 5],
      [5, 10],
    ];
    expect(outlineSpans({ rings: [bent], through: true }, line(0, 10), NONE)).toEqual([[5, 10]]);
  });

  it('rounds the distances off where LibreOffice does', () => {
    const point: ReadonlyArray<OutlinePoint> = [
      [0, 0],
      [100, 0],
      [100, 50],
      [0, 50],
    ];
    const keep = { leftPt: 10, topPt: 20, rightPt: 10, bottomPt: 20 };
    const [[x0, x1]] = outlineSpans(
      { rings: [point], rounded: true },
      line(62, 70),
      keep,
    ) as unknown as [[number, number]];
    // 12 of 20 away: 0.8 of the 10 aside.
    expect(x0).toBeCloseTo(-8, 6);
    expect(x1).toBeCloseTo(108, 6);
    expect(outlineSpans(of(point), line(62, 70), keep)).toEqual([[-10, 110]]);
    // Off a slope the farthest point lies between its ends: 45°, a circle of 10.
    const slope: ReadonlyArray<OutlinePoint> = [
      [0, 0],
      [50, 50],
      [0, 50],
    ];
    const round = { leftPt: 10, topPt: 10, rightPt: 10, bottomPt: 10 };
    const spans = outlineSpans({ rings: [slope], rounded: true }, line(0, 20), round);
    expect(spans[0]![1]).toBeCloseTo(20 + 10 * Math.SQRT2, 6);
    // Where the slope ends before that, at its end: 2 of 10 away.
    const short: ReadonlyArray<OutlinePoint> = [
      [0, 20],
      [10, 20],
      [12, 22],
      [0, 22],
    ];
    const ended = outlineSpans({ rings: [short], rounded: true }, line(0, 20), round);
    expect(ended[0]![1]).toBeCloseTo(12 + 10 * Math.sqrt(0.96), 6);
  });

  it('follows what a path draws, its curves too', () => {
    // A half circle of 10 over a box of 20 × 10, y up from the foot.
    const k = 10 * 0.5523;
    const segments = [
      { op: 'move', x: 0, y: 0 },
      { op: 'line', x: 0, y: 10 },
      { op: 'cubic', x1: 0, y1: 10 + k, x2: 10 - k, y2: 20, x: 10, y: 20 },
      { op: 'cubic', x1: 10 + k, y1: 20, x2: 20, y2: 10 + k, x: 20, y: 10 },
      { op: 'line', x: 20, y: 0 },
      { op: 'close' },
    ] as const;
    const [[x0, x1]] = outlineSpans(of(...ringsOfPaths([{ segments }], 20)), line(0, 4), NONE) as [
      [number, number],
    ];
    expect(x0).toBeCloseTo(2, 1);
    expect(x1).toBeCloseTo(18, 1);
  });

  it('mirrors the outline before it turns it', () => {
    const [ring] = outlineAsPlaced([[[0, 0]]], 40, 20, { turnDeg: 90, flipH: true });
    // The top left goes to the top right, and a quarter on to the right foot.
    expect(ring![0]![0]).toBeCloseTo(30, 6);
    expect(ring![0]![1]).toBeCloseTo(30, 6);
    expect(outlineAsPlaced([[[0, 0]]], 40, 20, { flipV: true })).toEqual([[[0, 20]]]);
  });
});
