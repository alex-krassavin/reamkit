// The charts of a workbook that is read and written: a chart nobody changed goes back as its
// file had it, and one that holds what is not handed on, or that was changed, is written from
// the tree with a word on what it has no more.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import type { SheetDoc } from '@/core/ir/sheet';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const CHART = 'xl/charts/chart1.xml';
const LOOK =
  '<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10">' +
  '<a:schemeClr val="accent1"/></cs:colorStyle>';
const NAMES =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const ID =
  '<c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}" ' +
  'xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart">' +
  '<c16:uniqueId val="{00000000-0000-4000-8000-000000000001}"/></c:ext></c:extLst>';
const PAGE =
  '<c:printSettings><c:headerFooter><c:oddHeader>&amp;CMine</c:oddHeader></c:headerFooter>' +
  '<c:pageMargins l="0.5" r="0.5" t="0.75" b="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings>';

interface Pieces {
  /** Beside the chart, before it. */
  readonly before?: string;
  /** In its one series, after the values. */
  readonly inSeries?: string;
  /** After the chart. */
  readonly after?: string;
  readonly values?: string;
}
const chartXml = ({ before = '', inSeries = '', after = '', values }: Pieces = {}): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace ${NAMES}><c:lang val="nl-NL"/>` +
  '<mc:AlternateContent><mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">' +
  '<c14:style val="110"/></mc:Choice><mc:Fallback><c:style val="10"/></mc:Fallback></mc:AlternateContent>' +
  `${before}<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
  '<c:spPr><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></c:spPr>' +
  `<c:val><c:numRef><c:f>${values ?? 'Sheet1!$A$1:$A$2'}</c:f><c:numCache><c:formatCode>General</c:formatCode>` +
  '<c:ptCount val="2"/><c:pt idx="0"><c:v>1234</c:v></c:pt><c:pt idx="1"><c:v>5678</c:v></c:pt>' +
  `</c:numCache></c:numRef></c:val>${inSeries}</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
  '<c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>' +
  `</c:plotArea></c:chart>${after}</c:chartSpace>`;

const read = (xml: string, more: Readonly<Record<string, string>> = {}): SheetDoc => {
  const parts = unzipSync(
    buildXlsx({
      sheets: [
        { name: 'Sheet1', rows: [[1234], [5678], ['other']] },
        { name: 'Two', rows: [[9]] },
      ],
      sheetChart: { chartXml: xml, colorsXml: LOOK },
    }),
  );
  for (const [name, text] of Object.entries(more)) parts[name] = strToU8(text);
  return readXlsxToSheetDoc(zipSync(parts));
};

function written(doc: SheetDoc) {
  const { bytes, losses } = writeXlsx(doc);
  const parts = unzipSync(bytes);
  return {
    losses: losses.map(({ detail }) => detail),
    names: Object.keys(parts),
    part: (name: string) => (parts[name] ? strFromU8(parts[name]) : ''),
    withText: (text: string) =>
      Object.keys(parts).filter((name) => strFromU8(parts[name]!).includes(text)),
  };
}

/** The first sheet with another value in the cell of a row of column A. */
const withValue = (doc: SheetDoc, row: number, rawValue: string): SheetDoc => {
  const [sheet, ...others] = doc.sheets;
  const cells = sheet!.grid.cells.map((cell) =>
    cell.row === row ? { row, column: 0, type: 'n' as const, rawValue } : cell,
  );
  return { ...doc, sheets: [{ ...sheet!, grid: { ...sheet!.grid, cells } }, ...others] };
};

/** What names the program that wrote a workbook. */
const by = (version: string): Readonly<Record<string, string>> => ({
  'docProps/app.xml':
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
    `<Application>Microsoft Excel</Application><AppVersion>${version}</AppVersion></Properties>`,
});

// Excel takes what a chart leaves out for a no in a file of Office 2007 and for a yes in
// any other (our prints of 2026-12-23), and a written workbook names no program.
describe('a chart of Office 2007, which leaves out what is off', () => {
  const lines =
    `<c:chartSpace ${NAMES}><c:lang val="nl-NL"/><c:style val="10"/><c:chart>` +
    '<c:title><c:layout/></c:title><c:plotArea><c:lineChart><c:grouping val="standard"/>' +
    '<c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:dLbl><c:idx val="0"/><c:showVal val="1"/></c:dLbl>' +
    '<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl></c:dLbls>' +
    '<c:val><c:numRef><c:f>Sheet1!$A$1:$A$2</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>' +
    '<c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
    '<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:majorTickMark val="in"/><c:crossAx val="1"/></c:valAx>' +
    '</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>';

  it('says so in a workbook that names no program', () => {
    const { part, losses } = written(read(lines, by('12.0000')));
    expect(losses).toEqual([]);
    const labels = (own: string): string =>
      ['LegendKey', 'Val', 'CatName', 'SerName', 'Percent', 'BubbleSize']
        .map((name) => `<c:show${name} val="${name === own ? 1 : 0}"/>`)
        .join('');
    const xml = part(CHART);
    for (const said of [
      '<c:lang val="nl-NL"/><c:roundedCorners val="0"/><mc:AlternateContent ',
      '<c14:style val="110"/></mc:Choice><mc:Fallback><c:style val="10"/></mc:Fallback></mc:AlternateContent><c:chart>',
      '<c:title><c:layout/><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea>',
      '<c:grouping val="standard"/><c:varyColors val="0"/><c:ser>',
      `<c:dLbl><c:idx val="0"/>${labels('Val')}</c:dLbl>`,
      '<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl>',
      `</c:dLbl>${labels('')}</c:dLbls>`,
      '</c:val><c:smooth val="0"/></c:ser>',
      '<c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/>' +
        '<c:crossAx val="2"/><c:auto val="0"/><c:noMultiLvlLbl val="0"/></c:catAx>',
      '<c:majorTickMark val="in"/><c:minorTickMark val="none"/><c:crossAx val="1"/></c:valAx>',
      '<c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>',
    ]) {
      expect(xml).toContain(said);
    }
    expect(xml.match(/<c:style /g)).toHaveLength(1);
  });

  it('is read from its copy as from its file', () => {
    const labels =
      '<c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>';
    const said = lines.replace('</c:dLbl></c:dLbls>', `</c:dLbl>${labels}</c:dLbls>`);
    const doc = read(said, by('12.0000'));
    const again = readXlsxToSheetDoc(writeXlsx(doc).bytes);
    expect([...again.chartData!.values()]).toEqual([...doc.chartData!.values()]);
  });

  it('is written from the tree where a label leaves out what those around it show', () => {
    const around = lines.replace(
      '</c:dLbl></c:dLbls>',
      '</c:dLbl><c:showSerName val="1"/></c:dLbls>',
    );
    expect(around).not.toBe(lines);
    const { part, losses } = written(read(around, by('12.0000')));
    expect(part(CHART)).not.toContain('nl-NL');
    expect(losses).toHaveLength(1);
    expect(losses[0]).toContain('a chart is written anew');
  });

  it('has the angles its view leaves out, and those of a pie', () => {
    const of = (plot: string): string =>
      `<c:chartSpace ${NAMES}><c:chart><c:view3D/><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;
    const view = (plot: string): string | undefined =>
      /<c:view3D>.*<\/c:view3D>/.exec(written(read(of(plot), by('12.0000'))).part(CHART))?.[0];
    const series = '<c:ser><c:idx val="0"/><c:order val="0"/></c:ser>';
    expect(view(`<c:pie3DChart>${series}</c:pie3DChart>`)).toBe(
      '<c:view3D><c:rotX val="15"/><c:rotY val="0"/><c:rAngAx val="0"/></c:view3D>',
    );
    const axes = '<c:axId val="1"/><c:axId val="2"/>';
    const bars = `<c:bar3DChart><c:barDir val="col"/>${series}${axes}</c:bar3DChart>`;
    const [cat, val] = [
      '<c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>',
      '<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>',
    ];
    expect(view(bars + cat + val)).toContain('<c:rotX val="15"/><c:rotY val="20"/>');
  });

  it('is as its file had it where a later Office wrote that', () => {
    for (const more of [by('16.0300'), {}]) {
      expect(written(read(lines, more)).part(CHART)).toBe(lines);
    }
  });
});

describe('a chart nobody changed', () => {
  const xml = chartXml({ inSeries: ID, after: PAGE });

  it('goes back as its file had it, with the look Excel offers for it', () => {
    const { part, names, losses } = written(read(xml));
    expect(part(CHART)).toBe(xml);
    expect(part('xl/charts/colors1.xml')).toBe(LOOK);
    expect(part('xl/charts/_rels/chart1.xml.rels')).toContain('/chartColorStyle"');
    expect(names.filter((name) => /charts\/[^_]/.test(name))).toHaveLength(2);
    expect(losses).toEqual([]);
  });

  it('has the numbers its cells hold now, and is otherwise as it was', () => {
    const { part, withText, losses } = written(withValue(read(xml), 0, '42'));
    expect(withText('1234')).toEqual([]);
    expect(part(CHART)).toBe(xml.replace('<c:v>1234</c:v>', '<c:v>42</c:v>'));
    expect(losses).toEqual([]);
  });

  it('goes back where cells it does not plot have changed', () => {
    expect(written(withValue(read(xml), 2, '7')).part(CHART)).toBe(xml);
  });

  it('goes back without what a comment says', () => {
    const { part } = written(read(xml.replace('<c:chart>', '<!-- Alice --><c:chart>')));
    expect(part(CHART)).toBe(xml);
  });

  it('keeps its copy of another workbook while the link to it is there', () => {
    const doc = read(chartXml({ values: "'[1]Pay roll'!$A$1:$A$2" }));
    expect(written(withValue(doc, 2, '7')).part(CHART)).toContain('<c:v>1234</c:v>');
    expect(written(withValue(doc, 2, '7')).part(CHART)).toContain('nl-NL');
  });

  it('has no copy where a name nobody worked out here may stand for cells that have changed', () => {
    const given = read(chartXml({ values: '[0]!pay' }));
    const names = [{ name: 'pay', value: 'OFFSET(Sheet1!$A$1,0,0,2)' }];
    const doc = { ...given, definedNames: names };
    const whole = written(given);
    expect(whole.part(CHART)).toContain('<c:v>1234</c:v>');
    expect(whole.losses).toEqual([]);
    const { withText, part, losses } = written(withValue(doc, 0, '42'));
    expect(withText('1234')).toEqual([]);
    expect(part(CHART)).toContain('<c:val><c:numRef><c:f>[0]!pay</c:f></c:numRef></c:val>');
    expect(part(CHART)).toContain('nl-NL');
    expect(losses).toEqual([expect.stringContaining('written without a copy of them')]);
  });

  it('leaves out rows that were hidden since', () => {
    const doc = read(xml);
    const [sheet, ...others] = doc.sheets;
    const rowHeights = [{ row: 0, heightPt: 15, customHeight: false, hidden: true }];
    const hidden = { ...sheet!, grid: { ...sheet!.grid, rowHeights } };
    const { part } = written({ ...doc, sheets: [hidden, ...others] });
    expect(part(CHART)).toContain('<c:ptCount val="1"/><c:pt idx="0"><c:v>5678</c:v></c:pt>');
    expect(part(CHART)).toContain(PAGE);
  });
});

describe('a chart is written from the tree', () => {
  const isAnew = (doc: SheetDoc): ReadonlyArray<string> => {
    const { part, losses } = written(doc);
    expect(part(CHART)).toContain('<c:barChart>');
    expect(part(CHART)).not.toContain('nl-NL');
    return losses.filter((detail) => detail.startsWith('a chart is written anew'));
  };

  it('where a caller has changed it, and says what it has no more', () => {
    const doc = read(chartXml({ after: PAGE }));
    const chartData = new Map([...doc.chartData!].map(([at, c]) => [at, { ...c, title: 'Mine' }]));
    const [loss] = isAnew({ ...doc, chartData });
    expect(loss).toContain('the page it prints on by itself');
    expect(loss).toContain('the look Excel offers for it');
    expect(written({ ...doc, chartData }).part(CHART)).toContain('Mine');
  });

  it('where it was changed in place', () => {
    const doc = read(chartXml());
    const [chart] = doc.chartData!.values();
    (chart as { title?: string }).title = 'Mine';
    isAnew(doc);
  });

  it('where the sheet it plots has another name or is gone', () => {
    const doc = read(chartXml({ values: 'Two!$A$1:$A$1' }));
    const [one, two] = doc.sheets;
    isAnew({ ...doc, sheets: [one!, { ...two!, name: 'Else' }] });
    isAnew({ ...doc, sheets: [one!] });
  });

  it('where the workbook has another theme', () => {
    const { theme: _, ...doc } = read(chartXml(), {});
    const themed = {
      ...doc,
      theme: { xml: strToU8('<a:theme xmlns:a="http://x/"/>') },
    } as unknown as SheetDoc;
    isAnew(themed);
  });

  // A relationship can stand there with nothing in the chart that names it.
  it.each([
    ['a workbook of its own', 'package', '../embeddings/own.xlsx'],
    ['shapes over it', 'chartUserShapes', '../drawings/drawing9.xml'],
    ['a picture', 'image', '../media/image9.png'],
    ['a program', 'oleObject', 'file:///c:/a.xls" TargetMode="External'],
    ['nothing that is there', 'chartStyle', 'style9.xml'],
  ])('where its relationships lead to %s, and leads there no more', (_, kind, target) => {
    const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const doc = read(chartXml(), {
      'xl/charts/_rels/chart1.xml.rels':
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${type}/${kind}" Target="${target}"/></Relationships>`,
      'xl/embeddings/own.xlsx': 'x',
      'xl/drawings/drawing9.xml': '<x/>',
      'xl/media/image9.png': 'x',
    });
    isAnew(doc);
    const { names, withText } = written(doc);
    expect(names.filter((name) => /^xl\/(?:charts\/_rels|embeddings|media)/.test(name))).toEqual(
      [],
    );
    expect(withText(target.split('/').at(-1)!.split('"')[0]!)).toEqual([]);
  });

  it.each([
    [
      'a pivot table',
      { before: '<c:pivotSource><c:name>[a]b!c</c:name><c:fmtId val="0"/></c:pivotSource>' },
    ],
    ['a workbook of its own', { after: '<c:externalData r:id="rId9"/>' }],
    ['a part it names', { after: '<c:printSettings><c:pageSetup r:id="rId9"/></c:printSettings>' }],
    ['shapes over it', { after: '<c:userShapes r:id="rId9"/>' }],
    [
      'an extension nobody listed',
      { inSeries: '<c:extLst><c:ext uri="{00000000-0000-0000-0000-000000000000}"/></c:extLst>' },
    ],
    [
      'an element of another namespace',
      { after: '<x:secret xmlns:x="http://example.org/">s</x:secret>' },
    ],
    ['a name for two things', { after: '<a:ln xmlns:a="http://example.org/"/>' }],
    ['a processing instruction', { after: '<?mso-program run?>' }],
    ['another program (DDE)', { values: "Excel|'c:\\a.xls'!A1" }],
    ['a function', { values: 'OFFSET(Sheet1!$A$1,0,0)' }],
  ] satisfies ReadonlyArray<[string, Pieces]>)('where it leads to or holds %s', (_, pieces) => {
    isAnew(read(chartXml(pieces)));
  });

  it.each([
    ['in another order', (xml: string) => xml.replace(/(<c:idx [^>]*>)(<c:order [^>]*>)/, '$2$1')],
    ['without one it is to have', (xml: string) => xml.replace('<c:axPos val="b"/>', '')],
    ['twice', (xml: string) => xml.replace(/(<c:barDir [^>]*>)/, '$1$1')],
    ['with words between them', (xml: string) => xml.replace('<c:plotArea>', '<c:plotArea>words')],
    [
      'with a series of another plot',
      (xml: string) => xml.replace('</c:ser>', '<c:smooth val="1"/></c:ser>'),
    ],
  ])('where its elements stand %s', (_, spoil) => {
    const xml = spoil(chartXml());
    expect(xml).not.toBe(chartXml());
    isAnew(read(xml));
  });

  it('where its part has a document type', () => {
    isAnew(read(chartXml().replace('<c:chartSpace', '<!DOCTYPE a><c:chartSpace')));
  });

  it('where what it copies is gone and cells have changed since', () => {
    const doc = read(chartXml({ values: '#REF!' }));
    expect(written(doc).part(CHART)).toContain('nl-NL');
    isAnew(withValue(doc, 2, '7'));
  });

  it('where the labels of its points are of cells that have changed', () => {
    const labels =
      '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" ' +
      'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange>' +
      '<c15:f>Sheet1!$A$3</c15:f><c15:dlblRangeCache><c:ptCount val="1"/><c:pt idx="0"><c:v>other</c:v></c:pt>' +
      '</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>';
    const doc = read(chartXml({ inSeries: labels }));
    expect(written(doc).part(CHART)).toContain('nl-NL');
    const changed = withValue(doc, 2, '7');
    isAnew(changed);
    expect(written(changed).withText('other')).toEqual([]);
  });
});
