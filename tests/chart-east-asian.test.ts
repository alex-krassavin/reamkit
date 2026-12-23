// The Han, Kana and Hangul of a chart. Its title, axis titles, categories,
// legend and data labels were each set in one Latin face, whatever they said:
// every Chinese category and legend entry of 12843-1.xls came out as a box,
// beside a sheet that drew the same words. And its dates: a chart holds them as
// serials, and those of 12843-1.xls and tdf82824.docx ran 37270, 37284 along the
// axis for 1月14日, 1月28日.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import {
  buildXls,
  chartRecords,
  fontRec,
  formatRec,
  labelSstRec,
  numberRec,
  rec,
  xfRec,
} from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Chart } from '@/core/document-model';
import type { FetchLike } from '@/core/fonts';
import { Ream } from '@/core/converter/ream';
import { clearFontCache } from '@/core/fonts';
import { scriptsInFlow } from '@/core/fonts/scripts';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';

const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** A title's rich text, in the language its run states. */
const titled = (text: string, lang: string): string =>
  `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="${lang}"/><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;

/** Text properties, in the language of the application that wrote them. */
const inLang = (lang: string): string =>
  `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="${lang}"/></a:p></c:txPr>`;

const strCache = (texts: ReadonlyArray<string>): string =>
  `<c:strCache><c:ptCount val="${texts.length}"/>` +
  texts.map((t, i) => `<c:pt idx="${i}"><c:v>${t}</c:v></c:pt>`).join('') +
  '</c:strCache>';

interface ChartParts {
  readonly title?: string;
  readonly name?: string;
  readonly cat: string;
  readonly points?: number;
  readonly dLbls?: string;
  readonly catAx?: string;
  readonly valAx?: string;
  readonly legend?: string;
  readonly space?: string;
}

const chartXml = (p: ChartParts): string =>
  `<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${A_NS}" xmlns:r="${REL_NS}">${p.space ?? ''}<c:chart>${p.title ?? ''}` +
  `<c:plotArea><c:barChart><c:barDir val="col"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
  `<c:tx><c:strRef><c:f>S!A1</c:f>${strCache([p.name ?? 'S'])}</c:strRef></c:tx>${p.dLbls ?? ''}` +
  `<c:cat>${p.cat}</c:cat><c:val><c:numRef><c:f>S!B1</c:f><c:numCache><c:ptCount val="${p.points ?? 1}"/>` +
  Array.from(
    { length: p.points ?? 1 },
    (_, i) => `<c:pt idx="${i}"><c:v>${i + 5}</c:v></c:pt>`,
  ).join('') +
  `</c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
  `<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/>${p.catAx ?? ''}</c:catAx>` +
  `<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/>${p.valAx ?? ''}</c:valAx></c:plotArea>` +
  `${p.legend ?? ''}</c:chart></c:chartSpace>`;

const xlsxOf = (xml: string): Uint8Array =>
  buildXlsx({ rows: [['x', 1]], sheetChart: { chartXml: xml } });

const docxOf = (xml: string, options: Parameters<typeof buildDocxFromBody>[1] = {}): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
      `<wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic xmlns:a="${A_NS}">` +
      `<a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}" r:id="rId50"/>` +
      `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
    { ...options, charts: { rId50: xml } },
  );

const pptxOf = (xml: string): Uint8Array =>
  buildPptx(
    [
      `<p:graphicFrame><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3200400"/></p:xfrm>` +
        `<a:graphic><a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" r:id="rId8"/>` +
        `</a:graphicData></a:graphic></p:graphicFrame>`,
    ],
    {
      media: { 'ppt/charts/chart1.xml': new TextEncoder().encode(xml) },
      slideRels: [`<Relationship Id="rId8" Type="${REL_NS}/chart" Target="../charts/chart1.xml"/>`],
    },
  );

const chartOf = (file: Uint8Array): Chart => {
  const [chart] = [...(Ream.parse(file).flow.charts?.values() ?? [])];
  if (!chart) throw new Error('no chart');
  return chart;
};

/** Each stretch of East Asian text a file draws, and the face it is drawn in. */
async function drawn(file: Uint8Array): Promise<Array<string>> {
  // Noto Sans SC and JP cut down to 这是中文字あれは漢字 (JP's lacks 这, as the
  // face itself does). Everything else is served Roboto.
  const font = (name: string): Uint8Array =>
    new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));
  const fetchFont: FetchLike = (url) => {
    const name = ['NotoSansSC', 'NotoSansJP'].find((n) => url.includes(n));
    const bytes = font(name ? `${name}-subset` : 'Roboto-Regular');
    return Promise.resolve({ ok: true, arrayBuffer: () => Promise.resolve(bytes.slice().buffer) });
  };
  clearFontCache();
  const { bytes, losses } = await Ream.parse(file).convertWithReport('pdf', {
    fontFetch: fetchFont,
  });
  clearFontCache();
  expect(losses.filter((l) => l.detail.includes('no available font'))).toEqual([]);
  const pdf = PdfFile.parse(bytes);
  return pdf.pages().flatMap((page) =>
    extractPageText(pdf, page)
      .filter((run) => /[぀-ヿ一-鿿]/u.test(run.text))
      .map((run) => `${run.text} ${run.fontName ?? '?'}`),
  );
}

/** A chart whose title is Chinese and whose categories and legend are Japanese. */
const MIXED = chartXml({
  title: titled('这是中文字', 'zh-CN'),
  name: 'あれは漢字',
  cat: `<c:strRef><c:f>S!A2</c:f>${strCache(['漢字'])}</c:strRef>`,
  catAx: titled('字は漢', 'ja-JP') + inLang('ja-JP'),
  valAx: titled('是中文', 'zh-CN'),
  legend: `<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${inLang('ja-JP')}</c:legend>`,
});

describe('East Asian text of a chart', () => {
  it.each([
    ['.xlsx', xlsxOf],
    ['.docx', docxOf],
    ['.pptx', pptxOf],
  ])('is drawn in the face of its own language in %s', async (_, build) => {
    expect((await drawn(build(MIXED))).sort()).toEqual(
      [
        '这是中文字 notosanssc-regular',
        '是中文 notosanssc-regular',
        'あれは漢字 notosansjp-regular',
        '漢字 notosansjp-regular',
        '字は漢 notosansjp-regular',
      ].sort(),
    );
  });

  it('is drawn in the face of its language in a pie’s data labels', async () => {
    const pie =
      `<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${A_NS}"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/>` +
      `<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>あれ</a:t></a:r></a:p></c:rich></c:tx></c:dLbl>` +
      `${inLang('ja-JP')}<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>` +
      `<c:cat><c:strRef><c:f>S!A1:A2</c:f>${strCache(['漢字', '中文'])}</c:strRef></c:cat>` +
      `<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>6</c:v></c:pt></c:numLit></c:val>` +
      `</c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`;
    expect((await drawn(xlsxOf(pie))).sort()).toEqual([
      'あれ notosansjp-regular',
      '漢字 notosansjp-regular',
    ]);
  });

  it('is drawn in the face of its Font record’s character set in .xls', async () => {
    // SimSun (134) is the workbook's first font, and what a text with no FontX
    // of its own is set in; the legend's names one of 128, as Excel does where
    // the author chose it.
    const block = (head: Uint8Array, body: ReadonlyArray<Uint8Array>): Array<Uint8Array> => [
      head,
      rec(0x1033, new Uint8Array(0)),
      ...body,
      rec(0x1034, new Uint8Array(0)),
    ];
    const [bof, type, series, ...links] = chartRecords({
      values: { r0: 0, r1: 0, c0: 1, c1: 1 },
      categories: { r0: 0, r1: 0, c0: 0, c1: 0 },
      nameRef: { row: 1, col: 0 },
    });
    const text = (body: ReadonlyArray<Uint8Array>): Array<Uint8Array> =>
      block(rec(0x1025, new Uint8Array(32)), body);
    const titleText = Uint8Array.of(0, 0, 3, 1, 0x2f, 0x66, 0x2d, 0x4e, 0x87, 0x65); // 是中文
    const xls = buildXls({
      sst: ['这是中文字', 'あれは漢字'],
      styleRecords: [
        fontRec({ name: 'SimSun', charset: 134 }),
        fontRec({ name: 'MS PGothic', charset: 128 }),
        xfRec({}),
      ],
      sheets: [
        {
          name: 'S',
          records: [
            labelSstRec(0, 0, 0),
            numberRec(0, 1, 5),
            labelSstRec(1, 0, 1),
            bof!,
            ...block(rec(0x1002, new Uint8Array(16)), [
              ...block(series!, links.slice(0, -1)),
              ...text([rec(0x100d, titleText), rec(0x1027, Uint8Array.of(1, 0, 0, 0, 0, 0))]),
              ...block(rec(0x1041, new Uint8Array(18)), [
                ...block(rec(0x1014, new Uint8Array(20)), [
                  type!,
                  ...block(
                    rec(0x1015, new Uint8Array(20)),
                    text([rec(0x1026, Uint8Array.of(1, 0))]),
                  ),
                ]),
              ]),
            ]),
            links.at(-1)!,
          ],
        },
      ],
    });
    // A cell is laid a character at a time, a chart's label whole.
    const labels = (await drawn(xls)).filter((run) => run.indexOf(' ') > 1);
    expect(labels.sort()).toEqual([
      'あれは漢字 notosansjp-regular',
      '是中文 notosanssc-regular',
      '这是中文字 notosanssc-regular',
    ]);
  });

  // Which face unified Han is drawn in, by what states the language: the
  // chart's own text before the chart's language before the file's.
  const han = (over: Partial<ChartParts>): string =>
    chartXml({ cat: `<c:strRef><c:f>S!A2</c:f>${strCache(['漢字'])}</c:strRef>`, ...over });
  const scripts = (file: Uint8Array): Array<string> =>
    [...scriptsInFlow(Ream.parse(file).flow).scripts].sort();
  const LANG = (lang: string): string => `<c:lang val="${lang}"/>`;

  it.each([
    ['no language', '', '', 'sc'],
    ['the chart’s Korean', LANG('ko-KR'), '', 'kr'],
    ['the chart’s English, which says nothing of Han', LANG('en-US'), '', 'sc'],
    ['the axis’ Japanese in a Korean chart', LANG('ko-KR'), inLang('ja-JP'), 'jp'],
    [
      'the axis’ East Asian face',
      LANG('ko-KR'),
      '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:ea typeface="MS Mincho"/></a:defRPr></a:pPr></a:p></c:txPr>',
      'jp',
    ],
  ])('takes %s for its Han', (_, space, catAx, script) => {
    expect(scripts(pptxOf(han({ space, catAx })))).toEqual([script]);
  });

  it('takes the document’s East Asian language where the chart states none', () => {
    const docx = (space: string): Uint8Array =>
      docxOf(han({ space }), {
        stylesXml:
          '<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="ko-KR"/>' +
          '</w:rPr></w:rPrDefault></w:docDefaults>',
      });
    expect(scripts(docx(''))).toEqual(['kr']);
    expect(scripts(docx(LANG('ja-JP')))).toEqual(['jp']);
  });

  it('takes the character set of a workbook’s first font where the chart states none', () => {
    const xlsx = buildXlsx({
      rows: [['x', 1]],
      sheetChart: { chartXml: han({}) },
      stylesXml:
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><charset val="129"/></font></fonts>' +
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
        '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
        '<cellXfs count="1"><xf fontId="0"/></cellXfs>',
    });
    expect(scripts(xlsx)).toEqual(['kr']);
  });
});

describe('a ligature of a chart', () => {
  it('is kept in the font with the letters it stands for', async () => {
    // chartTitle_withTitle.xlsx's "Original title" came out "Original   tle":
    // the letters were kept, the ligature Carlito sets them as was not.
    const xlsx = xlsxOf(chartXml({ title: titled('Office first', 'en-US'), cat: `<c:strLit/>` }));
    const { bytes } = await Ream.parse(xlsx).convertWithReport('pdf', {
      fonts: { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) },
    });
    const pdf = PdfFile.parse(bytes);
    const text = pdf.pages().flatMap((page) => extractPageText(pdf, page).map((run) => run.text));
    expect(text).toContain('Office first');
  });
});

describe('the dates of a category axis', () => {
  const dates = (format: string, points: ReadonlyArray<string> = []): string =>
    `<c:numRef><c:f>S!A2:A3</c:f><c:numCache><c:formatCode>${format}</c:formatCode><c:ptCount val="2"/>` +
    `<c:pt idx="0"${points[0] ?? ''}><c:v>37270</c:v></c:pt><c:pt idx="1"${points[1] ?? ''}><c:v>37284</c:v></c:pt>` +
    '</c:numCache></c:numRef>';
  const numFmt = (code: string, linked: 0 | 1): string =>
    `<c:numFmt formatCode="${code}" sourceLinked="${linked}"/>`;
  const labels = (parts: Partial<ChartParts>): ReadonlyArray<string> =>
    chartOf(xlsxOf(chartXml({ cat: dates('m/d/yyyy'), points: 2, ...parts }))).categories;

  it('are printed in their cells’ format, or the axis’ where it is not linked to it', () => {
    expect(labels({ catAx: numFmt('General', 1) })).toEqual(['1/14/2002', '1/28/2002']);
    expect(labels({})).toEqual(['1/14/2002', '1/28/2002']);
    expect(labels({ catAx: numFmt('d.m.yy', 0) })).toEqual(['14.1.02', '28.1.02']);
    // An axis its author set to General prints the serials, as Excel does.
    expect(labels({ catAx: numFmt('General', 0) })).toEqual(['37270', '37284']);
    // §21.2.2.121: one point's own format over the rest's.
    expect(labels({ cat: dates('m/d/yyyy', [' formatCode="yyyy"']) })).toEqual([
      '2002',
      '1/28/2002',
    ]);
    expect(labels({ space: '<c:date1904 val="1"/>' })).toEqual(['1/15/2006', '1/29/2006']);
    expect(labels({ cat: dates('General') })).toEqual(['37270', '37284']);
  });

  it('are printed alike in .docx and .pptx', () => {
    const xml = chartXml({ cat: dates('m/d/yyyy'), points: 2 });
    expect(chartOf(docxOf(xml)).categories).toEqual(['1/14/2002', '1/28/2002']);
    expect(chartOf(pptxOf(xml)).categories).toEqual(['1/14/2002', '1/28/2002']);
  });

  it('are printed in .xls in the format of the axis, of the link, then of the cells', () => {
    const categories = (link: number, axis?: number): ReadonlyArray<string> => {
      const [bof, type, series, values, dated, end] = chartRecords({
        values: { r0: 0, r1: 1, c0: 1, c1: 1 },
        categories: { r0: 0, r1: 1, c0: 0, c1: 0 },
      });
      // §2.4.29 BRAI: fUnlinkedIfmt, and the format that then stands.
      dated![6] = link === 0 ? 0 : 1;
      dated![8] = link;
      const group = (head: Uint8Array, ...body: ReadonlyArray<Uint8Array>): Array<Uint8Array> => [
        head,
        rec(0x1033, new Uint8Array(0)),
        ...body,
        rec(0x1034, new Uint8Array(0)),
      ];
      const xls = buildXls({
        styleRecords: [
          fontRec({}),
          formatRec(164, 'd.m.yy'),
          formatRec(165, 'yyyy-mm-dd'),
          formatRec(166, 'mmm d'),
          xfRec({}),
          xfRec({ numFmtId: 164 }),
        ],
        sheets: [
          {
            name: 'S',
            records: [
              numberRec(0, 0, 37270, 1),
              numberRec(1, 0, 37284, 1),
              numberRec(0, 1, 5),
              numberRec(1, 1, 6),
              bof!,
              ...group(
                rec(0x1002, new Uint8Array(16)),
                ...group(series!, values!, dated!),
                ...group(
                  rec(0x1041, new Uint8Array(18)),
                  ...group(
                    rec(0x101d, new Uint8Array(18)),
                    ...(axis === undefined ? [] : [rec(0x104e, Uint8Array.of(axis, 0))]),
                  ),
                  ...group(rec(0x1014, new Uint8Array(20)), type!),
                ),
              ),
              end!,
            ],
          },
        ],
      });
      return chartOf(xls).categories;
    };
    expect(categories(0)).toEqual(['14.1.02', '28.1.02']);
    expect(categories(165)).toEqual(['2002-01-14', '2002-01-28']);
    expect(categories(165, 166)).toEqual(['Jan 14', 'Jan 28']);
    expect(categories(0, 0)).toEqual(['37270', '37284']);
  });
});
