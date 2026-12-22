import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, FillItem, ImageItem, PageItem, ShapeItem } from '@/layout/page-doc';
import type { BoxCut } from '@/layout/box-cut';
import { rectPath } from '@/core/drawingml/preset-geometry';
import { ConversionLossError, pt } from '@/core/ir';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { cutToBox } from '@/layout/box-cut';
import { layoutStyledDocument } from '@/layout/styled-layout';

// What a text box in a Word document shows of text it has no room for: Word for
// Mac cuts it between the box's top and bottom insets and at the box's sides,
// begins tall text at the top whatever its anchor, and keeps the hidden words
// in its PDF (probes tbx, tby and tci, modes 14 and 15). Every line here is
// 15 pt high, its baseline 12 pt down.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const EMU = 12700;
const LINE = '<w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/>';
const p = (text: string, pPr = LINE): string =>
  `<w:p><w:pPr>${pPr}</w:pPr>${text && `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p>`;
const lines = (n: number): string =>
  Array.from({ length: n }, (_, i) => p(`line${String(i + 1)}`)).join('');

interface Box {
  readonly w?: number;
  readonly h: number;
  readonly inner: string;
  /** Left, top, right and bottom inset. */
  readonly ins?: readonly [number, number, number, number];
  readonly anchor?: 't' | 'ctr' | 'b';
  readonly rot?: number;
  readonly fit?: string;
  readonly vert?: string;
}
/** A box at 100, 200 of the page with no outline. */
const box = ({
  w = 200,
  h,
  inner,
  ins = [5, 4, 5, 4],
  anchor = 't',
  rot = 0,
  fit = '<a:noAutofit/>',
  vert = 'horz',
}: Box): string => {
  const e = (n: number): string => String(n * EMU);
  const [l, t, r, b] = ins;
  return (
    '<w:p><w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
    `<wp:positionH relativeFrom="page"><wp:posOffset>${e(100)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${e(200)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${e(w)}" cy="${e(h)}"/><wp:wrapNone/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/>` +
    `<wps:spPr><a:xfrm${rot ? ` rot="${String(rot * 60000)}"` : ''}><a:off x="0" y="0"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>` +
    `<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr wrap="square" vert="${vert}" lIns="${e(l)}" tIns="${e(t)}" rIns="${e(r)}" bIns="${e(b)}" anchor="${anchor}">${fit}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`
  );
};

/** A document set in Arial unless a run says otherwise, whose twin's letters are as wide. */
const docx = (body: string, face = 'Arial'): Uint8Array =>
  buildDocxFromBody(body, {
    stylesXml: `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>`,
  });

interface Drawn {
  readonly text: string;
  readonly top: number;
  readonly clip?: { x: number; y: number; width: number; height: number; turnDeg?: number };
  readonly cutAway: boolean;
}
type Profile = 'word' | 'libreoffice' | 'ream';
function pageOf(body: string, layoutProfile: Profile = 'word', face?: string) {
  const flow = Ream.parse(docx(body, face)).flow;
  return layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile,
  }).pages[0]!.commands;
}
const drawn = (items: ReadonlyArray<PageItem>): Array<Drawn> =>
  items.flatMap((c) =>
    c.type === 'line'
      ? [
          {
            text: c.line.tokens.map((t) => (t.kind === 'text' ? t.text : ' ')).join(''),
            top: c.baselineY,
            ...(c.clip ? { clip: { ...c.clip } } : {}),
            cutAway: c.cutAway === 'box',
          },
        ]
      : [],
  );
const inBox = (b: Box, profile?: Profile, face?: string): Array<Drawn> =>
  drawn(pageOf(box(b), profile, face)).filter((l) => l.text !== '');
const lossesOf = async (body: string, to: 'pdf' | 'svg' | 'html' | 'md' | 'docx') =>
  (await Ream.parse(docx(body)).convertWithReport(to, { fonts: FONTS })).losses.filter(
    (l) => l.feature === 'text box',
  );

describe('text a box has no room for', () => {
  it('is cut between the insets, down, and at the sides of the box, across', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      const got = inBox({ h: 45, inner: lines(6) }, profile);
      expect(got.map((l) => l.text)).toEqual([1, 2, 3, 4, 5, 6].map((n) => `line${String(n)}`));
      // Two lines of 15 stand in the 37 pt between the insets, and part of a third.
      expect(got[0]!.clip).toBeUndefined();
      expect(got[1]!.clip).toBeUndefined();
      for (const l of got.slice(2)) {
        expect(l.clip).toEqual({ x: 100, y: 204, width: 200, height: 37 });
      }
      expect(got.map((l) => l.cutAway)).toEqual([false, false, true, true, true, true]);
    }
  });

  it('is cut on whole points, outward (tbx 3)', () => {
    const [, , third] = inBox({ h: 45.4, inner: lines(3), ins: [5, 4.3, 5, 4.7] });
    // From 204.3 to 240.7.
    expect(third!.clip).toMatchObject({ y: 204, height: 37 });
  });

  it('begins at the top whatever its anchor, where text that fits goes by it (tbx 2, 28, tby 22)', () => {
    for (const anchor of ['t', 'ctr', 'b'] as const) {
      const tall = inBox({ h: 45, inner: lines(6), anchor });
      expect(tall[0]!.top).toBeCloseTo(inBox({ h: 45, inner: lines(1) })[0]!.top, 2);
    }
    const [low] = inBox({ h: 45, inner: lines(1), anchor: 'b' });
    expect(low!.top - inBox({ h: 45, inner: lines(1) })[0]!.top).toBeCloseTo(22, 2);
  });

  it('is no loss where only the tails of its last line are cut', () => {
    const [, , third] = inBox({ h: 51, inner: lines(3) });
    expect(third!.clip).toBeDefined();
    expect(third!.cutAway).toBe(false);
    // Nor is a box that its text just fills cut at all.
    expect(inBox({ h: 53, inner: lines(3) }).some((l) => l.clip !== undefined)).toBe(false);
  });

  it('is not cut where a box just holds Word’s lines of its font, whoever’s letters stand in', () => {
    const auto = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
    // The faces' own lines at 11 pt, in thirds of the box between its insets.
    const line = { Calibri: 1.2207, 'Times New Roman': 1.1494, Arial: 1.1494, Cambria: 1.1724 };
    for (const [face, ems] of Object.entries(line)) {
      const h = 8 + 3 * 11 * ems;
      const three = [1, 2, 3].map((n) => p(`line${String(n)}`, auto)).join('');
      const got = inBox({ h, inner: three }, 'word', face);
      expect(got.map((l) => l.cutAway)).toEqual([false, false, false]);
      const less = inBox({ h: h - 11 * ems, inner: three }, 'word', face);
      expect(less.map((l) => l.cutAway)).toEqual([false, false, true]);
    }
  });

  it('is left whole in a font that no face is had for: its stand-in’s letters may be wider', () => {
    for (const profile of ['word', 'libreoffice', 'ream'] as const) {
      for (const face of ['Montserrat Light', 'Verdana']) {
        const got = inBox({ h: 45, inner: lines(6) }, profile, face);
        expect(got.some((l) => l.clip !== undefined || l.cutAway)).toBe(false);
      }
    }
  });

  it('breaks a word wider than the box by letters, one a line at the narrowest (tct 5)', () => {
    const got = inBox({ w: 16, h: 200, inner: p('words'), ins: [5, 4, 5, 4] });
    expect(got.map((l) => l.text)).toEqual(['w', 'o', 'r', 'd', 's']);
  });

  it('is shown whole in a box that grows to its text', () => {
    const got = inBox({ h: 45, inner: lines(6), fit: '<a:spAutoFit/>' });
    expect(got.some((l) => l.clip !== undefined || l.cutAway)).toBe(false);
  });

  it('is cut across a box of vertical text, and in one turned with its words', () => {
    // Three lines side by side in the 37 pt between the side insets.
    const down = inBox({ w: 47, h: 100, inner: lines(3), vert: 'vert' });
    expect(down.map((l) => l.cutAway)).toEqual([false, false, true]);
    expect(down[2]!.clip).toMatchObject({ x: 105, width: 37 });
    // A box 200 wide and 45 high stands on its end about its centre, 200, 222.5.
    const turned = inBox({ h: 45, inner: lines(6), rot: 90 });
    expect(turned.at(-1)!.clip).toMatchObject({ width: 37, height: 200 });
    expect(turned.at(-1)!.clip!.x + 18.5).toBeCloseTo(200, 2);
    // At any other angle the cut turns too.
    expect(inBox({ h: 45, inner: lines(6), rot: 30 }).at(-1)!.clip!.turnDeg).toBeCloseTo(-30, 6);
  });

  it('turns the insets with vertical text in LibreOffice, and not in Word (lvi 1-3)', () => {
    const at = (vert: string, profile: Profile) =>
      inBox({ w: 100, h: 150, inner: lines(9), ins: [5, 10, 15, 20], vert }, profile).at(-1)!.clip;
    // The box runs from 100 to 200, and what LibreOffice cuts is what its lines cross.
    expect(at('vert', 'libreoffice')).toMatchObject({ x: 120, width: 70 });
    expect(at('vert270', 'libreoffice')).toMatchObject({ x: 110, width: 70 });
    expect(at('vert', 'word')).toMatchObject({ x: 105, width: 80 });
    expect(at('vert270', 'word')).toMatchObject({ x: 105, width: 80 });
  });

  it('keeps the space before its first paragraph (tcj 1-14), but an automatic one (tcj 15)', () => {
    const first = (pPr: string, more: Partial<Box> = {}): number =>
      inBox({ h: 120, inner: p('one', pPr), ...more })[0]!.top;
    const spaced = LINE.replace('w:before="0"', 'w:before="400"');
    for (const anchor of ['t', 'ctr', 'b'] as const) {
      const by = { t: 20, ctr: 10, b: 0 }[anchor];
      expect(first(spaced, { anchor }) - first(LINE, { anchor })).toBeCloseTo(by, 2);
    }
    const auto = LINE.replace('w:before="0"', 'w:before="400" w:beforeAutospacing="1"');
    expect(first(auto)).toBeCloseTo(first(LINE), 2);
  });
});

describe('the loss for it', () => {
  const cut = box({ h: 45, inner: lines(6) });

  it('counts the lines no reader sees and quotes the first, in a PDF and an SVG', async () => {
    for (const to of ['pdf', 'svg'] as const) {
      expect(await lossesOf(cut, to)).toEqual([
        {
          severity: 'dropped',
          feature: 'text box',
          detail:
            '4 lines or drawings in text boxes too small for them are cut off, as Word cuts them; the first is "line3"',
          where: 'page 1',
        },
      ]);
    }
    await expect(
      Ream.parse(docx(cut)).convert('pdf', { fonts: FONTS, strict: true }),
    ).rejects.toThrow(ConversionLossError);
    expect(await lossesOf(box({ h: 53, inner: lines(3) }), 'pdf')).toEqual([]);
  });

  it('leaves the words in the PDF, where a search finds them', async () => {
    const pdf = await Ream.parse(docx(cut)).convert('pdf', { fonts: FONTS });
    const back = new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
    for (const n of [1, 2, 3, 4, 5, 6]) expect(back).toContain(`line${String(n)}`);
  });

  it('is none where nothing is cut: Markdown, HTML and .docx hold the whole text', async () => {
    for (const to of ['md', 'html', 'docx'] as const) {
      expect(await lossesOf(cut, to)).toEqual([]);
    }
    const md = await Ream.parse(docx(cut)).convert('md');
    expect(new TextDecoder().decode(md)).toContain('line6');
  });

  it('cuts an SVG’s lines behind a clip path', async () => {
    const svg = new TextDecoder().decode(
      await Ream.parse(docx(cut)).convert('svg', { fonts: FONTS }),
    );
    expect(svg).toMatch(/<clipPath[^>]*><rect x="100" y="204" width="200" height="37"/);
  });
});

describe('cutToBox', () => {
  const cut: BoxCut = {
    x0: 100,
    y0: 200,
    x1: 300,
    y1: 230,
    pictureX1: 295,
    turnDeg: 0,
    centreX: 200,
    centreY: 215,
  };
  const at = (x: number, y: number, width: number, height: number) => ({
    x: pt(x),
    y: pt(y),
    width: pt(width),
    height: pt(height),
  });
  const run = (item: PageItem): Array<PageItem> => {
    const items: Array<PageItem> = [{ type: 'fill', ...at(0, 0, 1, 1) } as FillItem, item];
    cutToBox(items, 1, cut, () => ({ above: 10, below: 2 }));
    // What stood on the page before the box is not its own.
    expect(items[0]).toMatchObject(at(0, 0, 1, 1));
    return items.slice(1);
  };

  it('cuts a cell’s shading and rules where the box ends', () => {
    const fill = { type: 'fill', fillColorHex: 'F4B29B' } as const;
    expect(run({ ...fill, ...at(90, 220, 50, 40) })).toEqual([
      { ...fill, ...at(100, 220, 40, 10) },
    ]);
    expect(run({ ...fill, ...at(100, 230, 50, 40) })).toEqual([]);
    const rule = (side: BorderItem['side']): PageItem =>
      ({ type: 'border', side, ...at(90, 210, 300, 40) }) as BorderItem;
    expect(run(rule('top'))).toMatchObject([{ x: 100, width: 200, y: 210, exactEnds: true }]);
    // Its foot stands at 250 and its sides at 90 and 390, past the cut.
    for (const side of ['bottom', 'left', 'right'] as const) expect(run(rule(side))).toEqual([]);
  });

  it('cuts a picture and a drawing behind a clip, lost where their middle is', () => {
    const image = { type: 'image', resourceName: 'Im1' } as unknown as ImageItem;
    const [part] = run({ ...image, ...at(280, 205, 30, 20) });
    expect(part).toMatchObject({ clip: { transform: [1, 0, 0, -1, 100, 230] } });
    expect(part!.cutAway).toBeUndefined();
    expect(run({ ...image, ...at(295, 205, 30, 20) })[0]!.cutAway).toBe('box');
    expect(run({ ...image, ...at(110, 205, 30, 20) })).toEqual([
      { ...image, ...at(110, 205, 30, 20) },
    ]);
    const shape = {
      type: 'shape',
      shape: { paths: [rectPath(30, 40)], transform: [1, 0, 0, 1, 110, 205] },
    } as unknown as ShapeItem;
    expect(run(shape)).toMatchObject([{ clip: at(100, 200, 200, 30) }]);
  });
});
