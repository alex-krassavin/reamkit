import { readFileSync } from 'node:fs';

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import { Ream } from '@/core/converter/ream';
import { MOST_CHART_POINTS } from '@/core/drawingml/chart-parser';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const C_NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const BAR_CHART = `<c:chartSpace ${C_NS}>
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sheet Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea><c:barChart>
      <c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:order val="0"/>
        <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
        <c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="1"><c:v>9</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser>
    </c:barChart></c:plotArea>
  </c:chart>
</c:chartSpace>`;

// A custom two-colour cycle: first series must come out 112233.
const COLORS = `<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10">
  <a:srgbClr val="112233"/>
  <a:srgbClr val="445566"/>
</cs:colorStyle>`;

const ROWS = [
  ['Item', 'Qty'],
  ['A', 4],
  ['B', 9],
];

describe('charts on xlsx sheets (§20.5 SpreadsheetDrawingML)', () => {
  it('loads the drawing part and renders the chart after the grid', () => {
    const xlsx = buildXlsx({ rows: ROWS, sheetChart: { chartXml: BAR_CHART } });
    const flow = Ream.parse(xlsx).flow;
    expect(flow.charts?.size).toBe(1);
    const chartBlock = sheetDrawings(flow.body).find((el) => el.kind === 'chart');
    expect(chartBlock).toBeDefined();
    if (chartBlock?.kind !== 'chart') throw new Error('unreachable');
    expect(chartBlock.chart.chartRelId).toBe('xl/charts/chart1.xml');
    // twoCellAnchor B2..H17: 6 default columns × 48pt, 15 default rows × 15pt.
    expect(chartBlock.chart.width).toBeCloseTo(6 * 48, 0);
    expect(chartBlock.chart.height).toBeCloseTo(15 * 15, 0);
    // On paper the chart rides the sheet's table (TableOverlay): it is printed
    // on the page its rows are, wherever the grid's pages break.
    const table = flow.body.find((el) => el.kind === 'table');
    if (table?.kind !== 'table') throw new Error('no table');
    expect(table.table.overlay?.drawings).toContain(chartBlock);
  });

  it('renders chart geometry into the PDF page commands', () => {
    const xlsx = buildXlsx({ rows: ROWS, sheetChart: { chartXml: BAR_CHART } });
    const flow = Ream.parse(xlsx).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const shapes = laid.pages[0]!.commands.filter((c) => c.type === 'shape');
    expect(shapes.length).toBeGreaterThan(2); // bars + axes
    // The chart title text rides along as a line command.
    const text = laid.pages[0]!.commands.filter((c) => c.type === 'line')
      .map((c) =>
        (c as unknown as { line: { tokens: ReadonlyArray<{ text?: string }> } }).line.tokens
          .map((t) => t.text ?? '')
          .join(''),
      )
      .join('\n');
    expect(text).toContain('Sheet Sales');
  });

  it('applies the colorsN.xml series cycle over the default palette', () => {
    const xlsx = buildXlsx({
      rows: ROWS,
      sheetChart: { chartXml: BAR_CHART, colorsXml: COLORS },
    });
    const flow = Ream.parse(xlsx).flow;
    const chart = flow.charts?.get('xl/charts/chart1.xml');
    expect(chart?.seriesColorCycle).toEqual(['112233', '445566']);
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const fills = laid.pages[0]!.commands.filter((c) => c.type === 'shape').map(
      (c) => (c as unknown as { shape: { fillColorHex?: string } }).shape.fillColorHex,
    );
    expect(fills).toContain('112233'); // bars use the custom cycle
    expect(fills).not.toContain('4472C4'); // not the built-in accent palette
  });

  it('reads no more cells than a series keeps from a range the file names', () => {
    // A chart without caches reads its references from the sheet, and the
    // range is the file's to name: each of B2:B99999999999's hundred billion
    // cells was searched for through the whole sheet.
    const chartXml = `<c:chartSpace ${C_NS}><c:chart><c:plotArea><c:barChart>
      <c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:order val="0"/>
        <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$99999999999</c:f></c:strRef></c:cat>
        <c:val><c:numRef><c:f>Sheet1!$B$2:$B$99999999999</c:f></c:numRef></c:val>
      </c:ser>
    </c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const flow = Ream.parse(buildXlsx({ rows: ROWS, sheetChart: { chartXml } })).flow;
    const chart = flow.charts?.get('xl/charts/chart1.xml');
    expect(chart?.series[0]?.values).toHaveLength(MOST_CHART_POINTS);
    expect(chart?.series[0]?.values.slice(0, 3)).toEqual([4, 9, 0]);
    expect(chart?.categories.slice(0, 3)).toEqual(['A', 'B', '']);
  });

  it.each([
    ['4', '123820', '868686'],
    ['7', '124226', '868686'],
    ['7', '153222', '898989'],
    ['7', '166925', '898989'],
    ['4', undefined, '898989'],
  ])('frames a chart by lastEdited %s, theme version %s', (lastEdited, version, frame) => {
    // As Excel for Mac prints our probes x9ta to x9tf. The themeless workbook
    // takes Office 2023's first line style, 1 pt.
    const parts = unzipSync(buildXlsx({ rows: ROWS, sheetChart: { chartXml: BAR_CHART } }));
    const workbook = new TextDecoder().decode(parts['xl/workbook.xml']);
    parts['xl/workbook.xml'] = new TextEncoder().encode(
      workbook.replace(
        '  <sheets>',
        `  <fileVersion appName="xl" lastEdited="${lastEdited}"/>\n` +
          (version ? `  <workbookPr defaultThemeVersion="${version}"/>\n` : '') +
          '  <sheets>',
      ),
    );
    const chart = Ream.parse(zipSync(parts)).flow.charts?.get('xl/charts/chart1.xml');
    expect(chart).toMatchObject({ frameLineHex: frame, frameLineWidthPt: 1 });
  });

  it('is a chart of Office 2007 by the version of the application alone', () => {
    // As Excel for Mac prints our probes ch12, which say nothing in the workbook part.
    const bar = BAR_CHART.replace(/<c:invertIfNegative[^>]*>/, '').replace('<c:v>4<', '<c:v>-4<');
    const chartOf = (version: string) => {
      const parts = unzipSync(buildXlsx({ rows: ROWS, sheetChart: { chartXml: bar } }));
      parts['docProps/app.xml'] = new TextEncoder().encode(
        `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><AppVersion>${version}</AppVersion></Properties>`,
      );
      return Ream.parse(zipSync(parts)).flow.charts?.get('xl/charts/chart1.xml');
    };
    expect(chartOf('12.0000')?.series[0]!.invertsNegative).toBeUndefined();
    expect(chartOf('16.0300')?.series[0]!.invertsNegative).toBe(true);
  });

  it('sheets without drawings are untouched', () => {
    const xlsx = buildXlsx({ rows: ROWS });
    const flow = Ream.parse(xlsx).flow;
    expect(flow.charts).toBeUndefined();
    expect(sheetDrawings(flow.body).some((el) => el.kind === 'chart')).toBe(false);
  });
});
