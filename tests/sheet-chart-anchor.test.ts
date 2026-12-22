import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync, zipSync } from 'fflate';

import { buildXlsx } from './fixtures/build-xlsx';
import type { SheetChartRef, SheetDoc } from '@/core/ir/sheet';

import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

// A written .xlsx holds its charts by the cells they were held by. Our probe
// x9y, read and written with every chart set in points instead, had them a
// quarter too narrow in Excel for Mac, whose own default column is wider than
// the 64 pixels the points were counted in.

const EMU = 12700;
const CHART =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart>' +
  '<c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/>' +
  '<c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>';
const FRAME =
  '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
  '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
  '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>' +
  '</a:graphicData></a:graphic></xdr:graphicFrame>';
const point = (tag: string, col: number, dx: number, row: number, dy: number): string =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${dx * EMU}</xdr:colOff>` +
  `<xdr:row>${row}</xdr:row><xdr:rowOff>${dy * EMU}</xdr:rowOff></xdr:${tag}>`;

/** A workbook of one chart in the anchor given, read into its tree. */
const sheetWith = (anchor: string, sheetFormat = ''): SheetDoc => {
  const parts = unzipSync(
    buildXlsx({ rows: [[1, 2, 3]], sheetChart: { chartXml: CHART } }),
  ) as Record<string, Uint8Array>;
  const drawing = strFromU8(parts['xl/drawings/drawing1.xml']!);
  const sheetPath = Object.keys(parts).find((p) => /worksheets\/sheet1\.xml$/u.test(p))!;
  parts['xl/drawings/drawing1.xml'] = new TextEncoder().encode(
    drawing.replace(/<xdr:twoCellAnchor>.*<\/xdr:twoCellAnchor>/su, anchor),
  );
  parts[sheetPath] = new TextEncoder().encode(
    strFromU8(parts[sheetPath]!).replace('<sheetData>', `${sheetFormat}<sheetData>`),
  );
  return readXlsxToSheetDoc(zipSync(parts));
};
const written = (doc: SheetDoc): Record<string, string> =>
  Object.fromEntries(
    Object.entries(unzipSync(writeXlsx(doc).bytes)).map(([p, d]) => [p, strFromU8(d)]),
  );
const drawingOf = (doc: SheetDoc): string => written(doc)['xl/drawings/drawing1.xml']!;
/** The same workbook, its chart's reference changed. */
const withChart = (doc: SheetDoc, change: (ref: SheetChartRef) => SheetChartRef): SheetDoc => ({
  ...doc,
  sheets: doc.sheets.map((s) => ({ ...s, charts: (s.charts ?? []).map(change) })),
});
const unanchored = ({ anchor: _, ...ref }: SheetChartRef): SheetChartRef => ref;

describe("a written workbook's charts", () => {
  it('are held by the cells they were held by, as they were', () => {
    const cells = point('from', 1, 6, 2, 3) + point('to', 5, 12, 9, 4);
    const doc = sheetWith(
      `<xdr:twoCellAnchor editAs="oneCell">${cells}${FRAME}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    expect(drawingOf(doc)).toContain(`<xdr:twoCellAnchor editAs="oneCell">${cells}`);
  });

  it('keep their size where they start in a cell and end in none', () => {
    const place = `${point('from', 2, 0, 1, 5)}<xdr:ext cx="${200 * EMU}" cy="${100 * EMU}"/>`;
    const doc = sheetWith(
      `<xdr:oneCellAnchor>${place}${FRAME}<xdr:clientData/></xdr:oneCellAnchor>`,
    );
    expect(drawingOf(doc)).toContain(`<xdr:oneCellAnchor>${place}`);
  });

  it('stay in points where the file set them so', () => {
    const place = `<xdr:pos x="${50 * EMU}" y="${40 * EMU}"/><xdr:ext cx="${200 * EMU}" cy="${100 * EMU}"/>`;
    const doc = sheetWith(
      `<xdr:absoluteAnchor>${place}${FRAME}<xdr:clientData/></xdr:absoluteAnchor>`,
    );
    expect(drawingOf(doc)).toContain(`<xdr:absoluteAnchor>${place}`);
  });

  it('are held by the cells under them where only their place is known', () => {
    // Default columns of 48pt and rows of 15: 60pt across is 12 into the second
    // column, 200 more is 20 into the sixth.
    const doc = withChart(
      sheetWith(
        `<xdr:absoluteAnchor><xdr:pos x="${60 * EMU}" y="${40 * EMU}"/><xdr:ext cx="${200 * EMU}" cy="${100 * EMU}"/>` +
          `${FRAME}<xdr:clientData/></xdr:absoluteAnchor>`,
      ),
      unanchored,
    );
    expect(drawingOf(doc)).toContain(
      `<xdr:twoCellAnchor>${point('from', 1, 12, 2, 10)}${point('to', 5, 20, 9, 5)}`,
    );
  });

  it('read back where they were, in columns and rows of the size the sheet states', () => {
    const cells = point('from', 1, 6, 2, 3) + point('to', 5, 12, 9, 4);
    const format =
      '<sheetFormatPr baseColWidth="10" defaultColWidth="12.5" defaultRowHeight="20" customHeight="1"/>';
    const doc = sheetWith(
      `<xdr:twoCellAnchor>${cells}${FRAME}<xdr:clientData/></xdr:twoCellAnchor>`,
      format,
    );
    expect(written(doc)['xl/worksheets/sheet1.xml']).toContain(format);
    const again = readXlsxToSheetDoc(writeXlsx(doc).bytes);
    const box = (d: SheetDoc): Array<number | undefined> => {
      const c = d.sheets[0]!.charts![0]!;
      return [c.xPt, c.yPt, c.widthPt, c.heightPt];
    };
    expect(box(doc)[1]).toBe(2 * 20 + 3);
    expect(box(again)).toEqual(box(doc));
    // …and by the cells computed for it as well, in the same columns.
    expect(box(readXlsxToSheetDoc(writeXlsx(withChart(doc, unanchored)).bytes))).toEqual(box(doc));
  });
});
