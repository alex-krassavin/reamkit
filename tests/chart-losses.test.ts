// What a chart holds that no page shows is said, in the report and under `strict`:
// a chart of a kind we do not draw, and what is drawn over a chart we do.

import { readFileSync } from 'node:fs';

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXls, chartRecords, numberRec, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import { ConversionLossError } from '@/core/ir';
import { createConverter } from '@/core/converter/facade';
import { parseBiffChart } from '@/excel/xls/biff-chart';
import { Ream } from '@/index';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const encode = (s: string) => new TextEncoder().encode(s);

const ser = (more = '') =>
  `<c:ser><c:idx val="0"/><c:order val="0"/>${more}<c:val><c:numLit><c:ptCount val="1"/>` +
  '<c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>';
const group = (kind: string, inside = ser()) => `<c:${kind}>${inside}</c:${kind}>`;
const chartXml = (plot: string) =>
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;

const graphic = (uri = C, name = 'c:chart') =>
  `<a:graphic xmlns:a="${A}"><a:graphicData uri="${uri}">` +
  `<${name} xmlns:${name.split(':')[0]!}="${uri}" xmlns:r="${REL}" r:id="rId8"/></a:graphicData></a:graphic>`;
const FRAME =
  '<p:graphicFrame><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3200400"/></p:xfrm>' +
  `${graphic()}</p:graphicFrame>`;
const FILES = {
  docx: (xml: string) =>
    buildDocxFromBody(
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        `<wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/>${graphic()}</wp:inline></w:drawing></w:r></w:p>`,
      { charts: { rId8: xml } },
    ),
  pptx: (xml: string) =>
    buildPptx(['', FRAME], {
      media: { 'ppt/charts/chart1.xml': encode(xml) },
      slideRels: [
        '',
        `<Relationship Id="rId8" Type="${REL}/chart" Target="../charts/chart1.xml"/>`,
      ],
    }),
  xlsx: (xml: string) => buildXlsx({ rows: [['x']], sheetChart: { chartXml: xml } }),
};
const WHERE = { docx: undefined, pptx: 'slide 2', xlsx: 'sheet "Sheet1"' };

const said = (losses: ReadonlyArray<Loss>): Array<string> =>
  losses.filter((l) => l.feature === 'charts').map((l) => `${l.severity}: ${l.detail}`);
const inPlot = (plot: string): Array<string> => said(Ream.parse(FILES.docx(chartXml(plot))).losses);

describe('a chart of a kind nothing draws', () => {
  const KINDS = {
    surfaceChart: 'surface',
    surface3DChart: 'surface',
    bubbleChart: 'bubble',
    ofPieChart: 'pie-of-pie or bar-of-pie',
  };
  for (const [format, build] of Object.entries(FILES)) {
    it(`is reported in a .${format}`, () => {
      for (const [kind, name] of Object.entries(KINDS)) {
        const losses = Ream.parse(build(chartXml(group(kind)))).losses;
        expect(losses, kind).toEqual([
          {
            severity: 'dropped',
            feature: 'charts',
            detail: `a ${name} chart is left out: its frame is empty`,
            ...(format === 'docx' ? {} : { where: WHERE[format as keyof typeof WHERE] }),
          },
        ]);
      }
    });

    it(`stops a strict conversion of a .${format}`, async () => {
      const strict = (plot: string) =>
        Ream.parse(build(chartXml(plot))).convert('html', { strict: true });
      await expect(strict(group('surfaceChart'))).rejects.toThrow(ConversionLossError);
      await expect(strict(group('barChart'))).resolves.toBeInstanceOf(Uint8Array);
    });
  }

  it('is reported in a .xls', () => {
    const [bof, , ...rest] = chartRecords({ values: { r0: 0, r1: 1, c0: 0, c1: 0 } });
    const book = (kind: number, data = 22) =>
      buildXls({
        sheets: [
          {
            name: 'S',
            records: [
              numberRec(0, 0, 1),
              numberRec(1, 0, 2),
              bof!,
              rec(kind, new Uint8Array(data)),
              ...rest,
            ],
          },
        ],
      });
    const detail = (kind: number): Array<string> => said(Ream.parse(book(kind)).losses);
    expect(detail(0x103f)).toEqual(['dropped: a surface chart is left out: its frame is empty']);
    expect(detail(0x1061)).toEqual([
      'dropped: a pie-of-pie or bar-of-pie chart is left out: its frame is empty',
    ]);
    expect(detail(0x1017)).toEqual([]);
    expect(Ream.parse(book(0x103f)).losses.at(-1)?.where).toBe('sheet "S"');
  });

  it('is reported beside a kind that is drawn', () => {
    expect(inPlot(group('barChart') + group('bubbleChart'))).toEqual([
      'dropped: the bubble part of a chart is left out',
    ]);
  });
});

describe('what is drawn over a chart, or how', () => {
  it('is reported where the page has none of it', () => {
    const cases: ReadonlyArray<readonly [plot: string, detail: string]> = [
      [group('barChart', ser('<c:trendline/>')), 'the trend lines of a chart are left out'],
      [group('lineChart', ser('<c:errBars/>')), 'the error bars of a chart are left out'],
      [
        group('barChart', `${ser()}<c:serLines/>`),
        'the lines joining the series of a stacked chart are left out',
      ],
      [
        group('areaChart', `${ser()}<c:dropLines/>`),
        'the drop lines of an area chart are left out',
      ],
      [`${group('barChart')}<c:dTable/>`, 'the data table under a chart is left out'],
    ];
    for (const [plot, detail] of cases) expect(inPlot(plot)).toEqual([`dropped: ${detail}`]);
    // A line chart's drop lines are drawn.
    expect(inPlot(group('lineChart', `${ser()}<c:dropLines/>`))).toEqual([]);
  });

  it('is reported where it is drawn plainer than it is', () => {
    const scale = '<c:valAx><c:scaling><c:logBase val="10"/></c:scaling></c:valAx>';
    expect(inPlot(group('barChart') + scale)).toEqual([
      'degraded: a logarithmic axis of a chart is drawn linear',
    ]);
    expect(inPlot(group('line3DChart'))).toEqual([
      'degraded: a 3-D line or area chart is drawn flat',
    ]);
    const shaped = (shape: string) => inPlot(group('bar3DChart', `${ser()}${shape}`));
    expect(shaped('<c:shape val="cone"/>')).toEqual([
      'degraded: the cylinders, cones or pyramids of a 3-D bar chart are drawn as boxes',
    ]);
    expect(shaped('<c:shape val="box"/>')).toEqual([]);
  });

  it('is reported where shapes are drawn over it', () => {
    const over = (anchor: string) => {
      const parts = unzipSync(FILES.docx(chartXml(group('barChart'))));
      parts['word/charts/_rels/chart1.xml.rels'] = encode(
        `<Relationships xmlns="${PACKAGE_REL}"><Relationship Id="rId1" Type="${REL}/chartUserShapes" Target="../drawings/drawing1.xml"/></Relationships>`,
      );
      parts['word/drawings/drawing1.xml'] = encode(
        `<c:userShapes xmlns:c="${C}" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing">${anchor}</c:userShapes>`,
      );
      return said(Ream.parse(zipSync(parts)).losses);
    };
    expect(over('<cdr:relSizeAnchor></cdr:relSizeAnchor>')).toEqual([
      'dropped: the shapes drawn over a chart are left out',
    ]);
    expect(over('')).toEqual([]);
  });

  it('is told by the records of an .xls chart', () => {
    const none = new Uint8Array(0);
    const block = (type: number, data: Uint8Array, body: ReadonlyArray<Uint8Array>) => [
      rec(type, data),
      rec(0x1033, none),
      ...body,
      rec(0x1034, none),
    ];
    const values = chartRecords({ values: { r0: 0, r1: 0, c0: 0, c1: 0 } })[3]!;
    interface Parts {
      readonly kind?: number;
      readonly typeData?: ReadonlyArray<number>;
      readonly group?: ReadonlyArray<Uint8Array>;
      readonly series?: ReadonlyArray<Uint8Array>;
      readonly axes?: ReadonlyArray<Uint8Array>;
      readonly chart?: ReadonlyArray<Uint8Array>;
    }
    const undrawn = (parts: Parts) => {
      const records = block(0x1002, new Uint8Array(16), [
        ...(parts.chart ?? []),
        ...block(0x1003, new Uint8Array(12), [values]),
        ...(parts.series ? block(0x1003, new Uint8Array(12), [values, ...parts.series]) : []),
        ...block(0x1041, new Uint8Array(18), [
          ...(parts.axes ?? []),
          ...block(0x1014, new Uint8Array(20), [
            rec(parts.kind ?? 0x1017, Uint8Array.from(parts.typeData ?? [0, 0, 0, 0, 0, 0])),
            ...(parts.group ?? []),
          ]),
        ]),
      ]).map((r) => ({ type: r[0]! | (r[1]! << 8), data: r.subarray(4) }));
      const cells = [{ row: 0, column: 0, type: 'n' as const, rawValue: '7' }];
      return parseBiffChart(records, { cells }, [])!.undrawn;
    };
    const line = (id: number) => rec(0x101c, Uint8Array.of(id, 0));
    const chart3d = rec(0x103a, new Uint8Array(14));
    const bars = (riser: number, taper: number) =>
      block(0x1006, new Uint8Array(8), [rec(0x105f, Uint8Array.of(riser, taper))]);
    const scale = (flags: number) =>
      block(0x101d, Uint8Array.of(1, ...new Array<number>(17).fill(0)), [
        rec(0x101f, Uint8Array.of(...new Array<number>(40).fill(0), flags, 0)),
      ]);

    expect(undrawn({})).toBeUndefined();
    // Bubbles come out as a scatter's points, all of one size.
    expect(undrawn({ kind: 0x101b, typeData: [100, 0, 1, 0, 1, 0] })).toEqual(['bubbleSizes']);
    expect(undrawn({ kind: 0x101b, typeData: [100, 0, 1, 0, 0, 0] })).toBeUndefined();
    expect(undrawn({ series: [rec(0x104b, new Uint8Array(28))] })).toEqual(['trendline']);
    expect(undrawn({ series: [rec(0x105b, new Uint8Array(14))] })).toEqual(['errorBars']);
    expect(undrawn({ group: [line(2)] })).toEqual(['seriesLines']);
    expect(undrawn({ kind: 0x101a, group: [line(0)] })).toEqual(['dropLines']);
    expect(undrawn({ kind: 0x1018, group: [line(0)] })).toBeUndefined();
    expect(undrawn({ kind: 0x1018, group: [chart3d] })).toEqual(['flat']);
    expect(undrawn({ group: [chart3d, ...bars(1, 0)] })).toEqual(['barShape']);
    expect(undrawn({ group: [chart3d, ...bars(0, 0)] })).toBeUndefined();
    expect(undrawn({ chart: [rec(0x1063, new Uint8Array(2))] })).toEqual(['dataTable']);
    expect(undrawn({ axes: scale(0x20) })).toEqual(['logScale']);
    expect(undrawn({ axes: scale(0x1f) })).toBeUndefined();
  });
});

describe('a chart whose part cannot be read', () => {
  const NOT_READ = 'dropped: a chart is left out: its part holds no chart that can be read';

  it('is reported', () => {
    for (const build of Object.values(FILES)) {
      expect(said(Ream.parse(build(`<c:chartSpace xmlns:c="${C}"/>`)).losses)).toEqual([NOT_READ]);
    }
  });

  it('is not where no frame shows it', () => {
    // As in chartex.docx, whose newer charts are parts too, a picture in the frame.
    const parts = unzipSync(FILES.docx('<cx:chartSpace xmlns:cx="urn:cx"/>'));
    const document = new TextDecoder().decode(parts['word/document.xml']);
    parts['word/document.xml'] = encode(document.replace(/<w:drawing>.*<\/w:drawing>/su, ''));
    expect(Ream.parse(zipSync(parts)).losses).toEqual([]);
  });

  it('is reported on a sheet where its kind is of a newer format', () => {
    const parts = unzipSync(FILES.xlsx(chartXml(group('barChart'))));
    const path = 'xl/drawings/_rels/drawing1.xml.rels';
    const rels = new TextDecoder().decode(parts[path]);
    parts[path] = encode(
      rels.replace(
        '</Relationships>',
        '<Relationship Id="rId7" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/></Relationships>',
      ),
    );
    expect(said(Ream.parse(zipSync(parts)).losses)).toEqual([
      'dropped: a chart of a kind Office 2016 brought is left out',
    ]);
  });
});

describe('a formula in the text of a drawing', () => {
  const formula =
    '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
    '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath></a14:m>';
  const shape = (inside: string) =>
    '<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>' +
    `<p:txBody><a:bodyPr/><a:p>${inside}</a:p></p:txBody></p:sp>`;

  it('is reported on a slide', () => {
    expect(Ream.parse(buildPptx([shape(formula)])).losses).toEqual([
      {
        severity: 'dropped',
        feature: 'math',
        detail: '1 formula(s) in the text of a drawing left out',
        where: 'slide 1',
      },
    ]);
  });

  it('is not where its fallback stands for it', () => {
    const offered =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      `<mc:Choice Requires="a14">${shape(formula)}</mc:Choice>` +
      `<mc:Fallback>${shape('<a:r><a:t>x</a:t></a:r>')}</mc:Fallback></mc:AlternateContent>`;
    expect(Ream.parse(buildPptx([offered])).losses).toEqual([]);
  });
});

describe("what a workbook's pages leave out", () => {
  const book = FILES.xlsx(chartXml(group('bubbleChart')));
  const LOST = 'dropped: a bubble chart is left out: its frame is empty';
  const timesTold = (losses: ReadonlyArray<Loss>): number =>
    said(losses).filter((loss) => loss === LOST).length;

  it('is told once by every target', async () => {
    const fontBytes = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    for (const to of ['html', 'md', 'docx', 'xlsx', 'pdf', 'svg'] as const) {
      // The .xlsx writer writes what was read, and says itself what it could not.
      const times = to === 'xlsx' ? 0 : 1;
      const byReam = await Ream.parse(book).convertWithReport(to, { fontBytes });
      expect(timesTold(byReam.losses), to).toBe(times);
      const byConverter = await createConverter().convert(book, { to, fontBytes });
      expect(timesTold(byConverter.losses), `${to}, by the converter`).toBe(times);
    }
  });

  it('is told of a chart written into another workbook', async () => {
    const lined = FILES.xlsx(chartXml(group('barChart', ser('<c:trendline/>'))));
    const { losses } = await Ream.parse(lined).convertWithReport('xlsx');
    expect(said(losses)).toEqual([
      'dropped: sheet "Sheet1": the trend lines of a chart are left out',
    ]);
  });
});
