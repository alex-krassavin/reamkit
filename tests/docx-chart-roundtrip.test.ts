// E-DOCX WT3 (charts) — a docx chart survives docx → FlowDoc → docx: the body
// keeps an inline chart drawing and a re-serialized word/charts/chartN.xml
// carries the data (the shared chart-serializer, also used by the xlsx writer).

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';
import { writeDocx } from '@/word/docx-writer';

const C_NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const BAR_CHART = `<c:chartSpace ${C_NS}>
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Quarterly Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea><c:barChart>
      <c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:order val="0"/>
        <c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>2024</c:v></c:pt></c:strCache></c:strRef></c:tx>
        <c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>
        <c:cat><c:strRef><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat>
        <c:val><c:numRef><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>15</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser>
      <c:axId val="111"/><c:axId val="222"/>
    </c:barChart><c:catAx><c:axId val="111"/><c:delete val="0"/></c:catAx><c:valAx><c:axId val="222"/><c:delete val="0"/></c:valAx></c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>`;

const chartDrawing = (rId: string): string =>
  `<w:p><w:r><w:drawing>
    <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
      <wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                   xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rId}"/>
        </a:graphicData>
      </a:graphic>
    </wp:inline>
  </w:drawing></w:r></w:p>`;

describe('docx chart write-back (WT3)', () => {
  it('keeps the room its line has round it (§20.4.2.6)', () => {
    const reach = '<wp:effectExtent l="127000" t="0" r="25400" b="12700"/>';
    const body = chartDrawing('rId50').replace('<wp:docPr', `${reach}<wp:docPr`);
    const { flow } = Ream.parse(buildDocxFromBody(body, { charts: { rId50: BAR_CHART } }));
    const [chart] = Ream.parse(writeDocx(flow).bytes).flow.body;
    if (chart?.kind !== 'chart') throw new Error('no chart');
    expect(chart.chart.effectExtent).toEqual({ leftPt: 10, topPt: 0, rightPt: 2, bottomPt: 1 });
  });

  it('round-trips a chart through docx → FlowDoc → docx', async () => {
    const docx = buildDocxFromBody(chartDrawing('rId50'), { charts: { rId50: BAR_CHART } });
    expect(Ream.parse(docx).flow.charts?.size).toBe(1);

    const { bytes, losses } = await Ream.parse(docx).convertWithReport('docx');
    expect(losses.some((l) => /chart/i.test(l.detail))).toBe(false);

    const flow = Ream.parse(bytes).flow;
    expect(flow.charts?.size).toBe(1);
    const chart = [...(flow.charts?.values() ?? [])][0];
    expect(chart?.type).toBe('bar');
    expect(chart?.title).toBe('Quarterly Sales');
    expect(chart?.categories).toEqual(['Q1', 'Q2', 'Q3']);
    expect(chart?.series[0]?.values).toEqual([10, 20, 15]);
    expect(chart?.series[0]?.name).toBe('2024');
    expect(flow.body.some((el) => el.kind === 'chart')).toBe(true);
  });

  // As Word for Mac prints our probe wc1: a document Office 2007 wrote ruled in
  // grey, a later one's chart without a c14:style in black but for its frame.
  it.each([
    ['12.0000', '898989', '898989'],
    ['16.0000', '000000', '898989'],
  ])('rules a chart by the version its document says wrote it, %s', (version, axis, frame) => {
    const ln = '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>';
    const parts = unzipSync(
      buildDocxFromBody(chartDrawing('rId50'), {
        charts: { rId50: BAR_CHART },
        themeXml:
          '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements>' +
          `<a:fmtScheme name="T"><a:fillStyleLst/><a:lnStyleLst>${ln.repeat(3)}</a:lnStyleLst><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>` +
          '</a:themeElements></a:theme>',
      }),
    );
    parts['docProps/app.xml'] = new TextEncoder().encode(
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><AppVersion>${version}</AppVersion></Properties>`,
    );
    const [chart] = Ream.parse(zipSync(parts)).flow.charts!.values();
    expect(chart).toMatchObject({
      catAxisLine: { colorHex: axis, widthPt: 0.75 },
      valAxisLine: { colorHex: axis, widthPt: 0.75 },
      frameLineHex: frame,
      frameLineWidthPt: 0.75,
    });
  });
});
