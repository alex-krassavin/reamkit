// What a chart leaves to its application, in the copies Ream writes of its file:
// a title made up of the series' name, automatic colours and rules, the text of a
// part that is set as the whole chart is. A copy that keeps the workbook's theme
// leaves them so again; one without that theme is told them once.

import { strToU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildXlsx } from './fixtures/build-xlsx';
import { chartFaults } from './fixtures/chart-schema';
import type { Chart } from '@/core/document-model';
import type { ChartHost } from '@/core/drawingml/chart-parser';
import { Ream } from '@/core/converter/ream';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const TITLE = '<c:title><c:overlay val="0"/></c:title>';

/** What a chart of columns says of itself; all it does not is the application's. */
interface Said {
  readonly head?: string;
  readonly title?: string;
  readonly series?: string;
  readonly idx?: number;
  readonly labels?: string;
  readonly plot?: string;
  readonly valAxis?: string;
  readonly legend?: string;
  readonly foot?: string;
}
const xmlOf = (said: Said = {}): string =>
  `<c:chartSpace ${C} ${A}>${said.head ?? ''}<c:chart>${said.title ?? TITLE}<c:autoTitleDeleted val="0"/><c:plotArea>` +
  '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  `<c:ser><c:idx val="${said.idx ?? 0}"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx>` +
  `${said.series ?? ''}<c:invertIfNegative val="0"/>${said.labels ?? ''}` +
  '<c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  `<c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:minorGridlines/>${said.valAxis ?? '<c:numFmt formatCode="0.0" sourceLinked="1"/>'}<c:crossAx val="1"/></c:valAx>` +
  `${said.plot ?? ''}</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/>${said.legend ?? ''}</c:legend><c:plotVisOnly val="1"/></c:chart>${said.foot ?? ''}</c:chartSpace>`;

const HOST: ChartHost = { themeLineWidths: [0.5] };
const read = (xml: string, host = HOST): Chart =>
  parseChart(strToU8(xml), defaultColorResolver, undefined, { family: 'Calibri' }, host)!;
/** The chart written into a workbook that keeps its theme. */
const copyOf = (said?: Said, host = HOST): string => {
  const xml = chartSpaceXml(read(xmlOf(said), host), undefined, true);
  expect(chartFaults(xml)).toEqual([]);
  return xml;
};
const text = (attrs: string, inner = ''): string =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr${attrs}>${inner}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';

describe('a chart copied into a file that keeps its theme', () => {
  it('leaves its colours, rules, text and title to the application again', () => {
    const xml = copyOf();
    expect(xml).not.toContain('spPr>');
    expect(xml).not.toContain('txPr>');
    expect(xml).not.toContain('<c:tx><c:rich>');
    expect(xml).not.toContain('style val=');
    expect(xml).toContain('<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>');
  });

  it('is read as the chart it is a copy of', () => {
    const chart = read(xmlOf());
    expect(read(chartSpaceXml(chart, undefined, true))).toMatchObject({
      title: 'Sales',
      frameFillHex: chart.frameFillHex,
      frameLineHex: chart.frameLineHex,
      catAxisLine: chart.catAxisLine,
      gridLine: chart.gridLine,
      text: chart.text,
      automatic: chart.automatic,
    });
  });

  it('says each thing the chart itself says', () => {
    const xml = copyOf({
      head: '<c:style val="26"/>',
      series: `<c:spPr>${RED}</c:spPr>`,
      plot: '<c:spPr><a:noFill/></c:spPr>',
      legend: `<c:overlay val="0"/>${text(' sz="800"')}`,
      foot: `<c:spPr><a:noFill/><a:ln w="25400">${RED}</a:ln></c:spPr>${text(' b="1"')}`,
    });
    expect(xml).toContain('<c:style val="26"/>');
    expect(xml).toContain(`<c:spPr>${RED}</c:spPr><c:invertIfNegative`);
    expect(xml).toContain('<c:spPr><a:noFill/></c:spPr></c:plotArea>');
    // The legend is bold because the chart is: it says its size alone.
    expect(xml).toContain('<a:defRPr sz="800"></a:defRPr>');
    expect(xml).toContain(`<c:spPr><a:noFill/><a:ln w="25400">${RED}</a:ln></c:spPr><c:txPr>`);
    expect(xml).toContain(
      '<a:defRPr b="1"></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>',
    );
    expect(xml.match(/<c:txPr>/g)).toHaveLength(2);
  });

  it.each([
    ['Office 2007', {}, { ...HOST, office2007: true }, 102],
    [
      'Office 2010 and later',
      {
        head: '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:style val="110"/></mc:Choice><mc:Fallback><c:style val="10"/></mc:Fallback></mc:AlternateContent>',
      },
      HOST,
      110,
    ],
  ])('keeps the grey rules of %s by the style that brings them', (_, said, host, style) => {
    const xml = copyOf(said, host);
    expect(xml).toContain(`<c14:style val="${style}"/></mc:Choice>`);
    expect(xml).toContain(`<mc:Fallback><c:style val="${style - 100}"/></mc:Fallback>`);
    const again = read(xml);
    expect(again.gridLine?.colorHex).toBe('898989');
    expect(again.automatic?.style ?? 2).toBe(style - 100);
  });

  it.each([
    ['nothing', '', HOST, 10],
    ['nothing, in a file of Office 2007', '', { ...HOST, office2007: true }, 18],
    ['8pt', text(' sz="800"'), HOST, 9.6],
    ['the 10pt it would have anyway', text(' sz="1000"'), HOST, 12],
  ])('leaves the size of a title to it where the chart states %s', (_, foot, host, pt) => {
    const chart = read(xmlOf({ foot }), host);
    expect(chart.text!.title!.sizePt).toBe(pt);
    const xml = copyOf({ foot }, host);
    expect(xml).toContain('<c:title><c:overlay val="0"/></c:title>');
    expect(read(xml).text).toEqual(chart.text);
  });

  it('says how a title is set whose words had no paragraph properties', () => {
    const chart = read(
      xmlOf({
        title:
          '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Mine</a:t></a:r></a:p></c:rich></c:tx></c:title>',
      }),
    );
    expect(chart.text!.title).toMatchObject({ family: 'Arial', sizePt: 18, bold: false });
    for (const same of [true, false]) {
      const again = read(chartSpaceXml(chart, undefined, same));
      expect(again.title).toBe('Mine');
      expect(again.text!.title).toEqual(chart.text!.title);
    }
  });

  it('gives a series the turn of the colours it had', () => {
    expect(copyOf({ idx: 4 })).toContain('<c:ser><c:idx val="4"/><c:order val="0"/>');
  });

  it('links an axis to its cells where it was, and to nothing where it was not', () => {
    expect(copyOf()).toContain('<c:numFmt formatCode="0.0" sourceLinked="1"/><c:majorTickMark');
    expect(copyOf({ valAxis: '<c:numFmt formatCode="0.0" sourceLinked="0"/>' })).toContain(
      '<c:numFmt formatCode="0.0" sourceLinked="0"/>',
    );
  });

  it('writes what was changed after it was read', () => {
    const chart = read(xmlOf());
    const xml = chartSpaceXml(
      {
        ...chart,
        title: 'Mine',
        numberFormat: '0%',
        frameFillHex: 'EEEEEE',
        plotFillHex: 'DDDDDD',
        gridLine: { colorHex: '00FF00', widthPt: 1 },
        text: { ...chart.text, legend: { ...chart.text?.legend, sizePt: 7 } },
      },
      undefined,
      true,
    );
    expect(xml).toContain('<a:t>Mine</a:t>');
    expect(xml).toContain('formatCode="0%" sourceLinked="0"');
    expect(xml).toContain('<a:srgbClr val="EEEEEE"/>');
    expect(xml).toContain('<a:srgbClr val="DDDDDD"/>');
    expect(xml).toContain(
      '<c:majorGridlines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"/>',
    );
    expect(xml).toContain('<a:defRPr sz="700"></a:defRPr>');
  });

  it('says a label is set otherwise only where it is', () => {
    const label = (idx: number, own: string): string =>
      `<c:dLbl><c:idx val="${idx}"/>${own}<c:showLegendKey val="0"/><c:showVal val="1"/></c:dLbl>`;
    const xml = copyOf({
      labels: `<c:dLbls>${label(0, '<c:dLblPos val="ctr"/>')}${label(1, text(' i="1"'))}<c:showLegendKey val="0"/><c:showVal val="1"/></c:dLbls>`,
    });
    expect(xml.match(/<c:txPr>/g)).toHaveLength(1);
    expect(xml).toMatch(/<c:dLbl><c:idx val="1"\/><c:txPr>.*?<a:defRPr i="1"><\/a:defRPr>/);
  });
});

describe('a chart copied into a file without its theme', () => {
  it('is told its colours, and its text once for all its parts', () => {
    const xml = chartSpaceXml(read(xmlOf()));
    expect(chartFaults(xml)).toEqual([]);
    // Its title says beside that how large it is: applications make it larger.
    expect(xml.match(/<c:txPr>/g)).toHaveLength(2);
    expect(xml).toContain(
      '<a:defRPr sz="1000"></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:title>',
    );
    expect(xml).toMatch(/<a:defRPr sz="1000">.*?typeface="Calibri".*?<\/c:txPr><\/c:chartSpace>$/);
    expect(xml).toContain('<a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="6350">');
    expect(xml).toMatch(/<\/c:tx><c:spPr><a:solidFill>/);
  });

  it('has its title made up again, as large as it was', () => {
    const xml = chartSpaceXml(read(xmlOf({ title: `<c:title>${text(' sz="1600"')}</c:title>` })));
    // It lay over the plot, which it did not say.
    expect(xml).toContain('<c:title><c:overlay val="1"/><c:txPr>');
    expect(xml).toContain('<a:defRPr sz="1600"></a:defRPr>');
  });

  it.each([
    ['its own theme', {}, { ...HOST, ownTheme: true }],
    [
      'its own colour map',
      { head: '<c:clrMapOvr bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"/>' },
      HOST,
    ],
  ])('is told them in its own workbook as well where it had %s', (_, said, host) => {
    expect(copyOf(said, host)).toMatch(/<\/c:tx><c:spPr><a:solidFill>/);
  });

  it('keeps its own map where that is the usual one', () => {
    const head = '<c:clrMapOvr bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>';
    expect(copyOf({ head })).not.toContain('spPr>');
  });
});

describe('a chart nobody read', () => {
  const chart: Chart = {
    type: 'bar',
    categories: ['a'],
    series: [{ name: 'S', values: [1] }],
    hasLegend: false,
    title: 'T',
  };
  it('says all of itself, whatever the file has', () => {
    expect(chartSpaceXml(chart, undefined, true)).toBe(chartSpaceXml(chart));
    expect(chartSpaceXml(chart)).toContain('<c:spPr><a:noFill/></c:spPr></c:plotArea>');
  });
});

describe('the files Ream writes', () => {
  const THEME =
    '<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Own"><a:themeElements><a:clrScheme name="Own"><a:dk1><a:srgbClr val="101010"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="10A10B"/></a:accent1></a:clrScheme><a:fontScheme name="Own"><a:majorFont><a:latin typeface="Verdana"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme><a:fmtScheme name="Own"><a:fillStyleLst/><a:lnStyleLst><a:ln w="6350"/><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>';
  const partOf = async (file: Uint8Array, to: 'xlsx' | 'docx', path: string) =>
    new TextDecoder().decode(unzipSync(await Ream.parse(file).convert(to))[path]);
  const book = (themeXml?: string): Uint8Array =>
    buildXlsx({
      rows: [
        ['', 'Sales'],
        ['a', 1],
        ['b', 2],
      ],
      sheetChart: { chartXml: xmlOf() },
      ...(themeXml ? { themeXml } : {}),
    });

  it('leave a workbook with a theme what it had left unsaid', async () => {
    const xml = await partOf(book(THEME), 'xlsx', 'xl/charts/chart1.xml');
    expect(xml).toContain('<c:f>Sheet1!$B$2:$B$3</c:f>');
    expect(xml).not.toContain('spPr>');
    expect(xml).not.toContain('txPr>');
  });

  it('tell a workbook that cannot keep its own, and a document', async () => {
    // A beta of Excel 2007 had other names for a theme, which Excel does not know.
    const beta = THEME.replaceAll('drawingml/2006/main', 'drawingml/2006/3/main');
    expect(beta).not.toBe(THEME);
    const plain = await partOf(book(beta), 'xlsx', 'xl/charts/chart1.xml');
    expect(plain).toMatch(/<\/c:tx><c:spPr><a:solidFill>/);
    const docx = await partOf(book(THEME), 'docx', 'word/charts/chart1.xml');
    expect(docx).toContain('<a:srgbClr val="10A10B"/>');
    expect(docx).toContain('typeface="Verdana"');
  });

  it('tell a document the theme of the document it was in', async () => {
    const file = buildDocxFromBody(
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="3000000" cy="2000000"/><wp:docPr id="1" name="c"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdC"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
      { charts: { rIdC: xmlOf() } },
    );
    const xml = await partOf(file, 'docx', 'word/charts/chart1.xml');
    expect(xml).toContain('<c:title><c:overlay val="0"/>');
    expect(xml).toMatch(/<\/c:tx><c:spPr><a:solidFill>/);
  });
});
