// §20.1.6.12 a:themeOverride — a chart pasted with its source formatting brings the
// theme it was made in along, in a part of its own.

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Chart } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const encode = (s: string) => new TextEncoder().encode(s);

/** Column by scheme colour, its axes' text in the theme's text colour. */
const chartXml = (map = ''): string =>
  `<c:chartSpace xmlns:c="${CHART_NS}" ${A}>${map}<c:chart><c:plotArea><c:barChart><c:barDir val="col"/>` +
  ['<c:spPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></c:spPr>', '']
    .map(
      (fill, k) =>
        `<c:ser><c:idx val="${k}"/><c:order val="${k}"/>${fill}<c:val><c:numLit><c:ptCount val="1"/>` +
        '<c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>',
    )
    .join('') +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>' +
  '</c:plotArea></c:chart></c:chartSpace>';

const SLOTS = [
  ...['dk1', 'lt1', 'dk2', 'lt2'],
  ...['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'],
];
/** Slot k is `kkkkkk`: dk1 000000, accent1 444444, accent2 555555… */
const COLOURS =
  '<a:clrScheme name="Own">' +
  SLOTS.map(
    (slot, k) => `<a:${slot}><a:srgbClr val="${k.toString(16).repeat(6)}"/></a:${slot}>`,
  ).join('') +
  '</a:clrScheme>';
const FONTS =
  '<a:fontScheme name="Own"><a:majorFont><a:latin typeface="Verdana"/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Georgia"/></a:minorFont></a:fontScheme>';
const LINES =
  '<a:fmtScheme name="Own"><a:fillStyleLst/><a:lnStyleLst><a:ln w="38100"/><a:ln w="50800"/>' +
  '<a:ln w="63500"/></a:lnStyleLst><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>';

const graphic =
  `<a:graphic ${A}><a:graphicData uri="${CHART_NS}">` +
  `<c:chart xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}" r:id="rId8"/></a:graphicData></a:graphic>`;
const files = {
  docx: (xml: string) =>
    buildDocxFromBody(
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        `<wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/>${graphic}</wp:inline></w:drawing></w:r></w:p>`,
      { charts: { rId8: xml } },
    ),
  pptx: (xml: string, slideMap?: string) =>
    buildPptx(
      [
        '<p:graphicFrame><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3200400"/></p:xfrm>' +
          `${graphic}</p:graphicFrame>`,
      ],
      {
        media: { 'ppt/charts/chart1.xml': encode(xml) },
        slideRels: [
          `<Relationship Id="rId8" Type="${REL_NS}/chart" Target="../charts/chart1.xml"/>`,
        ],
        layoutMaster: {
          theme: '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>',
        },
        ...(slideMap ? { slideClrMapOvr: [slideMap] } : {}),
      },
    ),
  xlsx: (xml: string) => buildXlsx({ rows: [['x']], sheetChart: { chartXml: xml } }),
};

/** The file's one chart, with the theme part it brings along where it has one. */
function chartIn(bytes: Uint8Array, override?: string): Chart {
  const parts = unzipSync(bytes);
  if (override !== undefined) {
    const path = Object.keys(parts).find((name) => /charts\/chart\d*\.xml$/u.test(name))!;
    const [root] = path.split('/');
    parts[path.replace('charts/', 'charts/_rels/') + '.rels'] = encode(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL_NS}/themeOverride" Target="../theme/themeOverride1.xml"/>` +
        '</Relationships>',
    );
    parts[`${root}/theme/themeOverride1.xml`] = encode(
      `<a:themeOverride ${A}>${override}</a:themeOverride>`,
    );
  }
  return [...Ream.parse(zipSync(parts)).flow.charts!.values()][0]!;
}

describe('a chart with a theme of its own', () => {
  for (const [kind, build] of Object.entries(files)) {
    it(`is in that theme's colours, faces and lines in a .${kind}`, () => {
      const chart = chartIn(build(chartXml()), COLOURS + FONTS + LINES);
      expect(chart.series[0]!.colorHex).toBe('555555');
      expect(chart.seriesColorCycle).toEqual([
        '444444',
        '555555',
        '666666',
        '777777',
        '888888',
        '999999',
      ]);
      expect(chart.text?.catAxis).toMatchObject({ family: 'Georgia', colorHex: '000000' });
      // The first of its line styles, which an axis with no line of its own takes.
      expect(chart.catAxisLine?.widthPt).toBe(3);
    });
  }

  it('is in the colours of the file where its own theme states fonts alone', () => {
    const plain = chartIn(files.docx(chartXml()));
    const chart = chartIn(files.docx(chartXml()), FONTS);
    expect(chart.series[0]!.colorHex).toBe(plain.series[0]!.colorHex);
    expect(chart.text?.catAxis?.family).toBe('Georgia');
    expect(plain.text?.catAxis?.family).not.toBe('Georgia');
  });
});

it('a chart that says what its text colours stand for keeps them on a slide that turns them', () => {
  const turned = 'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"';
  const own = '<c:clrMapOvr bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>';
  expect(chartIn(files.pptx(chartXml(), turned)).text?.catAxis?.colorHex).toBe('FFFFFF');
  expect(chartIn(files.pptx(chartXml(own), turned)).text?.catAxis?.colorHex).toBe('000000');
});
