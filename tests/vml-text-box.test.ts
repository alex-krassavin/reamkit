import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { pageItemBounds } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §14.1.2.19, §14.1.2.22 — a VML text box as Word for Mac sets it, and as
// LibreOffice does (probes tbx 11–24, tby 9–19, tbz 15–25 and tch, modes 14
// and 15). The box stands at 50 pt of the column and at the top of the page's
// text, 72 pt down, on a page whose text is 468 pt wide. Every line is 15 pt
// high, its baseline 12 pt down.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
type Profile = 'word' | 'libreoffice';
const LINE = '<w:pPr><w:spacing w:after="0" w:line="300" w:lineRule="exact"/></w:pPr>';
const p = (text: string): string => `<w:p>${LINE}<w:r><w:t>${text}</w:t></w:r></w:p>`;

interface Vml {
  /** The shape's style past its place. */
  readonly style?: string;
  readonly box?: string;
  readonly attrs?: string;
  readonly inner?: string;
}
const vml = ({ style = 'width:200pt;height:80pt', box = '', attrs = '', inner = p('one') }: Vml) =>
  `<w:p>${LINE}<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:rect style="position:absolute;margin-left:50pt;margin-top:0;${style}" filled="t" fillcolor="#CFE4F1" stroked="f"${attrs}>` +
  `<v:textbox${box}><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>`;

interface Placed {
  readonly text: string;
  readonly x: number;
  readonly y: number;
  readonly deg: number;
}
const layout = (v: Vml, profile?: Profile) => layoutOf(buildDocxFromBody(vml(v)), profile);
function layoutOf(docx: Uint8Array, layoutProfile: Profile = 'word') {
  const flow = Ream.parse(docx).flow;
  const { commands } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile,
  }).pages[0]!;
  const lines = commands.flatMap((c): Array<Placed> => {
    if (c.type !== 'line') return [];
    const text = c.line.tokens.map((t) => (t.kind === 'text' ? t.text : ' ')).join('');
    if (text === '') return [];
    // From the box's own left edge and top.
    const tenth = (n: number): number => Math.round(n * 10) / 10;
    const [x, y] = [tenth(c.originX - 122), tenth(c.baselineY - 72)];
    return [{ text, x, y, deg: c.rotationDeg ?? 0 }];
  });
  const boxes = commands.flatMap((c) => {
    if (c.type !== 'shape') return [];
    const { x0, y0, x1, y1 } = pageItemBounds(c);
    // A shape's bounds leave a point about it for its outline.
    return [{ x: x0 - 121, y: y0 - 71, w: x1 - x0 - 2, h: y1 - y0 - 2 }];
  });
  return { lines, box: boxes[0]! };
}
const first = (v: Vml, profile?: Profile): Placed => layout(v, profile).lines[0]!;

describe('a VML text box', () => {
  it('takes its insets left, top, right and bottom, a side left out keeping its default', () => {
    expect(first({})).toMatchObject({ x: 7.2, y: 3.6 + 12 });
    expect(first({ box: ' inset="10pt,20pt,30pt,5pt"' })).toMatchObject({ x: 10, y: 32 });
    expect(first({ box: ' inset=",20pt"' })).toMatchObject({ x: 7.2, y: 32 });
    expect(first({ box: ' inset="1in"' })).toMatchObject({ x: 72, y: 15.6 });
    expect(first({ box: ' inset="0,0,0,0"' })).toMatchObject({ x: 0, y: 12 });
  });

  it('goes by v-text-anchor, which LibreOffice does not', () => {
    const y = (anchor: string, profile?: Profile): number =>
      first({ style: `width:200pt;height:80pt;v-text-anchor:${anchor}` }, profile).y;
    expect(y('top')).toBeCloseTo(15.6, 1);
    expect(y('middle')).toBeCloseTo(40 - 7.5 + 12, 1);
    expect(y('bottom')).toBeCloseTo(80 - 3.6 - 3, 1);
    expect(y('middle-center')).toBeCloseTo(y('middle'), 1);
    expect(y('bottom', 'libreoffice')).toBeCloseTo(15.6, 1);
  });

  it('is fitted to its text both ways, where LibreOffice only lets it grow', () => {
    const fit = ' style="mso-fit-shape-to-text:t"';
    const h = (inner: string, profile?: Profile, box = fit): number =>
      layout({ box, inner }, profile).box.h;
    const many = Array.from({ length: 8 }, (_, i) => p(`l${String(i)}`)).join('');
    expect(h(p('one'))).toBeCloseTo(15 + 7.2, 1);
    expect(h(many)).toBeCloseTo(120 + 7.2, 1);
    expect(h(p('one'), 'libreoffice')).toBeCloseTo(80, 1);
    expect(h(many, 'libreoffice')).toBeCloseTo(120 + 7.2, 1);
    expect(h(many, 'word', '')).toBeCloseTo(80, 1);
  });

  it('is as large as its share of the page says, which LibreOffice does not read', () => {
    const style = 'width:200pt;height:80pt;mso-width-percent:500;mso-width-relative:margin';
    expect(layout({ style }).box.w).toBeCloseTo(234, 1);
    expect(layout({ style }).box.h).toBeCloseTo(80, 1);
    expect(layout({ style }, 'libreoffice').box.w).toBeCloseTo(200, 1);
  });

  it('is placed by the last of two properties of one name', () => {
    const { lines } = layout({ style: 'width:200pt;height:80pt;margin-top:30pt' });
    expect(lines[0]!.y).toBeCloseTo(30 + 15.6, 1);
  });
});

describe('vertical text in a VML box (layout-flow)', () => {
  it('comes through a .docx copy in a box turned the way the text runs', () => {
    const up = 'layout-flow:vertical;mso-layout-flow-alt:bottom-to-top';
    for (const [turn, flow] of [
      [-90, up],
      [270, up],
      [90, 'layout-flow:vertical'],
    ] as const) {
      for (const anchor of ['top', 'middle', 'bottom']) {
        const box = vml({
          style: `width:200pt;height:60pt;rotation:${String(turn)};v-text-anchor:${anchor}`,
          box: ` style="${flow}" inset="10pt,4pt,20pt,8pt"`,
          inner: p('one two three four') + p('five'),
        });
        const file = buildDocxFromBody(box);
        const lines = (docx: Uint8Array): ReadonlyArray<Placed> =>
          layoutOf(docx).lines.map((l) => ({ ...l, deg: (l.deg + 360) % 360 }));
        expect(lines(file)).toHaveLength(2);
        expect(lines(writeDocx(readDocx(file).doc).bytes)).toEqual(lines(file));
      }
    }
  });

  const TALL = 'width:80pt;height:150pt';
  const two = p('one') + p('two');
  const flow = (style: string, more: Partial<Vml> = {}): Vml => ({
    style: TALL,
    box: ` style="${style}"`,
    inner: two,
    ...more,
  });

  it('runs down the box from the right, or up it from the left (tbz 15-19)', () => {
    for (const style of ['layout-flow:vertical', 'layout-flow:vertical-ideographic']) {
      const [one, next] = layout(flow(style)).lines;
      expect(one).toMatchObject({ deg: -90, y: 3.6 });
      expect(one!.x).toBeCloseTo(80 - 7.2 - 12, 1);
      expect(next!.x).toBeCloseTo(one!.x - 15, 1);
    }
    for (const style of [
      'layout-flow:vertical;mso-layout-flow-alt:bottom-to-top',
      'mso-layout-flow-alt:bottom-to-top',
    ]) {
      const [one, next] = layout(flow(style)).lines;
      expect(one).toMatchObject({ deg: 90, y: 150 - 3.6 });
      expect(one!.x).toBeCloseTo(7.2 + 12, 1);
      expect(next!.x).toBeCloseTo(one!.x + 15, 1);
    }
    expect(first(flow('layout-flow:horizontal')).deg).toBe(0);
  });

  it('keeps each inset on its side, and goes by the anchor across the box (tch 13-18)', () => {
    const box = ' style="layout-flow:vertical" inset="2pt,8pt,14pt,20pt"';
    const at = (anchor: string, b = box): Placed =>
      first({ style: `${TALL};v-text-anchor:${anchor}`, box: b, inner: two });
    expect(at('top')).toMatchObject({ y: 8 });
    expect(at('top').x).toBeCloseTo(80 - 14 - 12, 1);
    // The two lines take 30 of the 64 pt between the insets.
    expect(at('middle').x).toBeCloseTo(80 - 14 - 17 - 12, 1);
    expect(at('bottom').x).toBeCloseTo(2 + 30 - 12, 1);
    const up = box.replace('vertical"', 'vertical;mso-layout-flow-alt:bottom-to-top"');
    expect(at('top', up)).toMatchObject({ y: 130 });
    expect(at('top', up).x).toBeCloseTo(2 + 12, 1);
    expect(at('bottom', up).x).toBeCloseTo(80 - 14 - 30 + 12, 1);
  });

  it('has its width fitted, its height kept (tch 19-22)', () => {
    const { box, lines } = layout(flow('layout-flow:vertical;mso-fit-shape-to-text:t'));
    expect(box.w).toBeCloseTo(30 + 14.4, 1);
    expect(box.h).toBeCloseTo(150, 1);
    expect(lines[0]!.x).toBeCloseTo(44.4 - 7.2 - 12, 1);
  });

  it('runs down the page in a box that is turned, whichever way that is (tch 1-12)', () => {
    // 80 by 150 about its centre, 40, 75: turned a quarter it covers 150 by 80,
    // from -35 to 115 across and from 35 to 115 down.
    for (const rotation of ['90', '-90', '45']) {
      const style = `${TALL};rotation:${rotation}`;
      const down = first(flow('layout-flow:vertical', { style }));
      expect(down.deg).toBe(-90);
      expect(down.y).toBeGreaterThan(35);
      expect(down.y).toBeLessThan(35 + 8);
      expect(down.x).toBeGreaterThan(115 - 8 - 12);
      const up = first(flow('mso-layout-flow-alt:bottom-to-top', { style }));
      expect(up.deg).toBe(90);
      expect(up.x).toBeLessThan(-35 + 8 + 12);
    }
    const half = first(flow('layout-flow:vertical', { style: `${TALL};rotation:180` }));
    expect(half).toMatchObject({ deg: -90, y: 3.6 });
  });

  it('counts the top inset from where the lines begin in LibreOffice, which anchors none of it', () => {
    const box = ' style="layout-flow:vertical" inset="2pt,8pt,14pt,20pt"';
    const at = first({ style: `${TALL};v-text-anchor:bottom`, box, inner: two }, 'libreoffice');
    expect(at).toMatchObject({ deg: -90, y: 2 });
    expect(at.x).toBeCloseTo(80 - 8 - 12, 1);
  });
});
