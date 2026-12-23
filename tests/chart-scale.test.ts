// §18.3.1.63 `pageSetup@scale` and §18.3.1.65 `fitToPage` — a sheet printed smaller
// takes its charts with it, and all that stands in them.

import { readFileSync } from 'node:fs';

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { ChartBlock } from '@/core/document-model';
import type { ChartScene } from '@/core/drawingml/chart-geometry';
import { chartFrame, framedChart } from '@/core/document-model/chart-frame';
import { scaledShape } from '@/core/document-model/scaled-shape';
import { sceneAtScale } from '@/core/drawingml/chart-scale';
import { FontRegistry } from '@/core/font';
import { pt } from '@/core/ir';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const CHART =
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="2000"/></a:pPr>` +
  '<a:r><a:rPr sz="2000"/><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>' +
  '<c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
  `<c:spPr>${solid('4472C4')}<a:ln w="38100">${solid('FF0000')}</a:ln><a:effectLst>` +
  '<a:outerShdw blurRad="0" dist="50800" dir="0"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></c:spPr>' +
  '<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx></c:plotArea>' +
  '<c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>';

/** A sheet with one chart, printed at a scale in percent. */
const sheet = (scale: number): Uint8Array =>
  buildXlsx({ rows: [['x']], sheetChart: { chartXml: CHART }, pageSetup: { paperSize: 9, scale } });
const looksOf = async (bytes: Uint8Array) => {
  const { flow } = Ream.parse(bytes);
  const doc = await layoutStyledDocument(flow.body, {
    ...flow,
    registry: FontRegistry.fromBytes(FONTS),
  });
  const items = doc.pages[0]!.commands;
  const shapes = items.flatMap((i) => (i.type === 'shape' ? [i.shape] : []));
  return {
    // The sheet's own cell is an `x`, and shrinks by a rule of its own.
    words: items
      .flatMap((i) => (i.type === 'line' ? i.line.tokens : []))
      .flatMap((t) =>
        t.kind === 'text' && t.text !== 'x' ? [{ text: t.text, sizePt: t.fontSizePt }] : [],
      ),
    rules: shapes.flatMap((s) => (s.stroke ? [s.stroke.widthPt] : [])),
    falls: shapes.flatMap((s) => (s.shadow ? [s.shadow.dxPt] : [])),
  };
};

describe('a chart on a sheet printed at a scale', () => {
  it('sets its words, draws its rules and lets its shadows fall at it', async () => {
    const whole = await looksOf(sheet(100));
    const half = await looksOf(sheet(50));
    expect(whole.words).toContainEqual({ text: 'Sales', sizePt: 20 });
    expect(whole.words.length).toBeGreaterThan(5);
    expect(half.words).toEqual(whole.words.map((w) => ({ ...w, sizePt: w.sizePt / 2 })));
    expect(whole.rules).toContain(3);
    expect(half.rules).toEqual(whole.rules.map((widthPt) => widthPt / 2));
    expect(whole.falls[0]).toBeCloseTo(4, 3);
    expect(half.falls[0]).toBeCloseTo(2, 3);
  });

  it('says its sizes at it in a .docx, which draws no chart at a scale', async () => {
    const chartOf = async (scale: number): Promise<string> => {
      const parts = unzipSync(await Ream.parse(sheet(scale)).convert('docx'));
      return new TextDecoder().decode(parts['word/charts/chart1.xml']);
    };
    expect(await chartOf(100)).toContain('sz="2000"');
    const half = await chartOf(50);
    expect(half).toContain('sz="1000"');
    expect(half).toContain('<a:ln w="19050">');
    expect(half).toContain('<c:v>7</c:v>');
  });
});

describe('a chart among shapes at a scale', () => {
  const chart: ChartBlock = {
    chartRelId: 'c1',
    width: pt(300),
    height: pt(200),
    paragraphProperties: {},
  };

  it('is drawn at it in its frame', () => {
    const framed = framedChart(scaledShape(chartFrame(chart), 0.5));
    expect(framed).toMatchObject({ width: 150, height: 100, scale: 0.5 });
  });
});

describe('a scene at a scale', () => {
  it('gives a rule nobody states a width for the point it is painted at, scaled', () => {
    const scene: ChartScene = {
      rects: [{ x: 10, y: 20, w: 30, h: 40, fillHex: 'FF0000', strokeHex: '000000' }],
      polylines: [],
      wedges: [
        { cx: 5, cy: 5, r: 4, startRad: 0, sweepRad: 1, fillHex: '00FF00', strokeHex: '000000' },
      ],
      labels: [],
    };
    const small = sceneAtScale(scene, 0.25);
    expect(small.rects[0]).toMatchObject({ x: 2.5, y: 5, w: 7.5, h: 10, strokeWidthPt: 0.25 });
    expect(small.wedges[0]).toMatchObject({ cx: 1.25, r: 1, sweepRad: 1, strokeWidthPt: 0.25 });
    expect(sceneAtScale(scene, 1)).toBe(scene);
  });
});
