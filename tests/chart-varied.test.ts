// §21.2.2.227 `c:varyColors` and [MS-XLS] §2.4.48 ChartFormat's fVaried — the
// points of a chart's one series in a colour each; and a chart that paints
// nothing past its frame.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { rec } from './fixtures/build-xls';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import type { ShapeItem } from '@/layout/page-doc';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { forEachChartText } from '@/core/drawingml/chart-strings';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { FontRegistry } from '@/core/font';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const numbers = (tag: string, values: ReadonlyArray<number>): string =>
  `<c:${tag}><c:numLit>${points(values)}</c:numLit></c:${tag}>`;
const fill = (hex: string): string =>
  `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr>`;
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const XY_AXES =
  '<c:valAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const HEAD: Readonly<Record<string, string>> = {
  bar: '<c:barDir val="col"/><c:grouping val="clustered"/>',
  line: '<c:grouping val="standard"/>',
};
interface Look {
  /** The value of its `c:varyColors`; absent, the file writes none. */
  readonly vary?: 0 | 1;
  /** Each series' own fill and points. */
  readonly own?: ReadonlyArray<string>;
  /** What the group says after its series. */
  readonly group?: string;
}
const xmlOf = (kind: string, { vary, own = [''], group = '' }: Look = {}): string => {
  const series = own.map((said, i) => {
    const start = `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i + 1}</c:v></c:tx>${said}`;
    return kind === 'bubble'
      ? `${start}${numbers('xVal', [0.5, 1.5, 2.5])}${numbers('yVal', [10, 20, 30])}${numbers('bubbleSize', [9, 4, 1])}</c:ser>`
      : `${start}<c:cat><c:strLit>${points(['Oak', 'Elm', 'Ash'])}</c:strLit></c:cat>${numbers('val', [4, 3, 2])}</c:ser>`;
  });
  const said = vary === undefined ? '' : `<c:varyColors val="${vary}"/>`;
  const ids = kind === 'pie' ? '' : '<c:axId val="1"/><c:axId val="2"/>';
  const axes = kind === 'pie' ? '' : kind === 'bubble' ? XY_AXES : AXES;
  return (
    `<c:chartSpace ${NS}><c:roundedCorners val="0"/><c:chart><c:plotArea><c:${kind}Chart>${HEAD[kind] ?? ''}${said}${series.join('')}` +
    `${group}${ids}</c:${kind}Chart>${axes}</c:plotArea>` +
    '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>'
  );
};
const read = (xml: string): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver)!;
const chartOf = (kind: string, look?: Look): Chart => read(xmlOf(kind, look));
const sceneOf = (chart: Chart) =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5)!;
/** The colours of what is as tall as a bar or as wide as a bubble, and of what is as small as a key. */
const coloursOf = (chart: Chart) => {
  const { rects, wedges } = sceneOf(chart);
  const parts = [
    ...rects.map((r) => ({ size: Math.max(r.w, r.h), hex: r.fillHex })),
    ...wedges.map((w) => ({ size: 2 * w.r, hex: w.fillHex })),
  ].filter((part) => part.hex);
  return {
    parts: parts.filter(({ size }) => size > 12).map(({ hex }) => hex),
    keys: parts.filter(({ size }) => size <= 12).map(({ hex }) => hex),
  };
};
const textsOf = (chart: Chart): ReadonlyArray<string> => sceneOf(chart).labels.map((l) => l.text);
const [FIRST, SECOND, THIRD] = ['4472C4', 'ED7D31', 'A5A5A5'];

describe('the points of a chart that vary their colours', () => {
  it.each(['bar', 'bubble', 'pie'])('take each its turn: %s', (kind) => {
    const { parts, keys } = coloursOf(chartOf(kind, { vary: 1 }));
    expect(parts).toEqual([FIRST, SECOND, THIRD]);
    expect(keys).toEqual([FIRST, SECOND, THIRD]);
  });

  it('are named in the legend, by their category or their x value', () => {
    expect(textsOf(chartOf('bar', { vary: 1 }))).not.toContain('S1');
    expect(textsOf(chartOf('bar', { vary: 1 })).filter((t) => t === 'Oak')).toHaveLength(2);
    const bubbles = chartOf('bubble', { vary: 1 });
    expect(textsOf(bubbles).slice(-3)).toEqual(['0.5', '1.5', '2.5']);
  });

  it('bring their names to the faces and the subsets', () => {
    const said: Array<string> = [];
    const chart = chartOf('bar', { vary: 1 });
    forEachChartText({ ...chart, text: { legend: { family: 'L' } } }, (text, style) => {
      if (style?.family === 'L') said.push(text);
    });
    expect(said).toEqual(expect.arrayContaining(['Oak', 'Elm', 'Ash']));
  });

  it('keep the colour their series states, but for the point that states one', () => {
    const own = [`${fill('112233')}<c:dPt><c:idx val="1"/>${fill('445566')}</c:dPt>`];
    for (const kind of ['bar', 'bubble', 'pie']) {
      const { parts, keys } = coloursOf(chartOf(kind, { vary: 1, own }));
      expect(parts).toEqual(['112233', '445566', '112233']);
      expect(keys).toEqual(['112233', '445566', '112233']);
    }
  });

  it('do not where another series stands beside theirs, or the chart says they do not', () => {
    const two = coloursOf(chartOf('bar', { vary: 1, own: ['', ''] }));
    expect(two.keys).toEqual([FIRST, SECOND]);
    expect(new Set(two.parts)).toEqual(new Set([FIRST, SECOND]));
    expect(coloursOf(chartOf('bar', { vary: 0 })).parts).toEqual([FIRST, FIRST, FIRST]);
    expect(coloursOf(chartOf('bubble', { vary: 0 })).keys).toEqual([FIRST]);
  });

  it('do not in a pie that says so: every slice is in the first colour', () => {
    const { parts, keys } = coloursOf(chartOf('pie', { vary: 0 }));
    expect(parts).toEqual([FIRST, FIRST, FIRST]);
    expect(keys).toEqual([FIRST, FIRST, FIRST]);
    expect(coloursOf(chartOf('pie')).parts).toEqual([FIRST, SECOND, THIRD]);
  });

  it('are said to be in one colour along a line', () => {
    expect(chartOf('line', { vary: 1 }).undrawn).toEqual(['oneColorLine']);
    expect(chartOf('line', { vary: 0 }).undrawn).toBeUndefined();
    expect(chartOf('line', { vary: 1, own: ['', ''] }).undrawn).toBeUndefined();
    expect(chartOf('bar', { vary: 1 }).undrawn).toBeUndefined();
  });

  it.each([
    ['bar', 1],
    ['bubble', 1],
    ['pie', 0],
  ] as const)('are written again as they are drawn: %s', (kind, vary) => {
    const chart = chartOf(kind, { vary });
    const xml = chartSpaceXml(chart);
    expect(chartFaults(xml)).toEqual([]);
    expect(xml).toContain(`<c:varyColors val="${vary}"/>`);
    expect(coloursOf(read(xml))).toEqual(coloursOf(chart));
  });
});

describe('a bubble chart of an .xls that varies its colours', () => {
  const none = new Uint8Array(0);
  const words = (...values: ReadonlyArray<number>): Uint8Array =>
    Uint8Array.from(values.flatMap((v) => [v & 0xff, v >> 8]));
  const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
    rec(type, data),
    rec(0x1033, none),
    ...body,
    rec(0x1034, none),
  ];
  const link = (id: number, c: number): Uint8Array =>
    rec(0x1051, Uint8Array.of(id, 2, 0, 0, 0, 0, 9, 0, 0x25, 0, 0, 2, 0, c, 0, c, 0));
  const chartOfFlag = (varied: number, type: Uint8Array): Chart => {
    const format = new Uint8Array(20);
    format[16] = varied;
    const records = block(0x1002, new Uint8Array(16), [
      ...block(0x1003, new Uint8Array(12), [link(1, 1), link(2, 0), link(3, 2)]),
      ...block(0x1041, new Uint8Array(18), block(0x1014, format, [type])),
    ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
    const cells = [0, 1, 2].flatMap((row) =>
      [row + 1, 10 * (row + 1), 9 - row].map((v, column) => ({
        row,
        column,
        type: 'n' as const,
        rawValue: String(v),
      })),
    );
    return parseBiffChart(records, { cells }, [])!;
  };

  it('gives each bubble its turn of the palette', () => {
    const bubbles = rec(0x101b, words(100, 1, 1));
    const hexes = (varied: number) => coloursOf(chartOfFlag(varied, bubbles)).parts;
    expect(hexes(1)).toEqual(['9999FF', '993366', 'FFFFCC']);
    expect(new Set(hexes(0)).size).toBe(1);
  });

  it('says so of the points of a line', () => {
    const line = rec(0x1018, words(0));
    expect(chartOfFlag(1, line).undrawn).toEqual(['oneColorLine']);
    expect(chartOfFlag(0, line).undrawn).toBeUndefined();
  });
});

describe('a bubble that runs past the frame of its chart', () => {
  const big = xmlOf('bubble', { vary: 0, group: '<c:bubbleScale val="300"/>' });
  const small = xmlOf('bubble', { vary: 0, group: '<c:bubbleScale val="50"/>' });

  it('is marked, and no other', () => {
    const cut = (xml: string) => sceneOf(read(xml)).wedges.map((w) => w.cut === true);
    expect(cut(big)).toEqual([true, false, false, false]);
    expect(cut(small)).toEqual([false, false, false, false]);
  });

  const docOf = (xml: string) => {
    const drawing =
      '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5080000" cy="3810000"/><wp:docPr id="1" name="c"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId8"/>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    return Ream.parse(buildDocxFromBody(drawing, { charts: { rId8: xml } }));
  };
  const discsOf = async (xml: string): Promise<ReadonlyArray<ShapeItem>> => {
    const { flow } = docOf(xml);
    const fonts = {
      regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
    };
    const doc = await layoutStyledDocument(flow.body, {
      ...flow,
      registry: FontRegistry.fromBytes(fonts),
    });
    return doc.pages[0]!.commands.filter((item) => item.type === 'shape').filter((item) =>
      item.shape.paths[0]!.segments.some((seg) => seg.op === 'cubic'),
    );
  };

  it('is cut there on the page', async () => {
    const [first, ...others] = await discsOf(big);
    expect(first!.clip).toMatchObject({ width: 400, height: 300 });
    expect(others).toHaveLength(3);
    for (const item of [...others, ...(await discsOf(small))]) expect(item.clip).toBeUndefined();
  });

  it('is cut there in HTML', async () => {
    const html = async (xml: string) => new TextDecoder().decode(await docOf(xml).convert('html'));
    const cuts = '<svg width="400" height="300" overflow="hidden">';
    expect((await html(big)).split(cuts).length - 1).toBe(1);
    expect(await html(small)).not.toContain(cuts);
  });
});
