// §18.3.1.46 `&"font,style"` — the face, the weight and the slant a header or footer of a
// sheet names. What names no face is in the workbook's Normal font: Excel for Mac prints
// our probe s3 so, a header without a word on fonts over a sheet of Calibri. `-` and `+`
// are the faces of the theme's body and headings (Microsoft's page on the codes of
// headers, and probe w13).

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXls, numberRec, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Run } from '@/core/document-model';
import type { XlsxFont } from '@/core/spreadsheet-model';
import { Ream } from '@/core/converter/ream';
import { buildHeaderFooterContent } from '@/excel/header-footer';
import { projectSheetDoc } from '@/excel/sheet-to-flow';

const NORMAL: XlsxFont = { name: 'Georgia', sizePt: 10 };

const runsOf = (format: string, normalFont = NORMAL): ReadonlyArray<Run> =>
  buildHeaderFooterContent(format, 'Sheet1', { normalFont }).flatMap((el) =>
    el.kind === 'paragraph' ? el.paragraph.runs : [],
  );

/** A theme with these two faces. */
const theme = (major: string, minor: string): string =>
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="t"><a:themeElements><a:fontScheme name="f">' +
  `<a:majorFont><a:latin typeface="${major}"/></a:majorFont><a:minorFont><a:latin typeface="${minor}"/></a:minorFont>` +
  '</a:fontScheme></a:themeElements></a:theme>';

/** Each run's words and face. */
const faces = (format: string): ReadonlyArray<string> =>
  runsOf(format)
    .filter(({ text }) => text !== '\t')
    .map(({ text, properties }) => `${text}: ${properties.fontFamily?.ascii ?? 'none'}`);

describe('the face of a sheet’s header', () => {
  it('is the one it names, from there on', () => {
    expect(faces('&CA&"Arial,Regular"B&"Times New Roman"C')).toEqual([
      'A: Georgia',
      'B: Arial',
      'C: Times New Roman',
    ]);
  });

  it('is the Normal font’s where it names none, and in every region anew', () => {
    expect(faces('&L&"Arial,Bold"A&"-,Bold"B&"Arial,Bold"C&RD')).toEqual([
      'A: Arial',
      'B: Georgia',
      'C: Arial',
      'D: Georgia',
    ]);
    const last = runsOf('&L&"Arial,Bold"A&RD').at(-1);
    expect(last?.properties.bold).toBeUndefined();
  });

  it('is one of the theme’s two for a hyphen and a plus', () => {
    const themeFaces = { heading: 'Cambria', body: 'Verdana' };
    const runs = buildHeaderFooterContent(
      '&C&"-,Bold"body&"+,Regular"heading&"Arial,Regular"named',
      'Sheet1',
      { normalFont: NORMAL, themeFaces },
    ).flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs : []));
    expect(runs.map(({ text, properties }) => [text, properties.fontFamily?.ascii])).toEqual([
      ['body', 'Verdana'],
      ['heading', 'Cambria'],
      ['named', 'Arial'],
    ]);
  });

  // Excel for Mac printed a book of ours without a theme (probe w13), its Normal font
  // Courier New, with Aptos Narrow for the hyphen: the theme that Excel begins with.
  it.each([
    ['the theme of the book', theme('Georgia', 'Candara'), 'Courier New', 'Candara', 'Georgia'],
    [
      'Office’s newest where it has none',
      undefined,
      'Courier New',
      'Aptos Narrow',
      'Aptos Display',
    ],
    ['Office 2007’s for one in Calibri', undefined, 'Calibri', 'Calibri', 'Cambria'],
  ])('takes them from %s', (_, themeXml, normal, body, heading) => {
    const { sheet } = Ream.parse(
      buildXlsx({
        rows: [['x']],
        stylesXml:
          `<fonts count="1"><font><sz val="11"/><name val="${normal}"/></font></fonts>` +
          '<cellXfs count="1"><xf fontId="0"/></cellXfs>',
        ...(themeXml === undefined ? {} : { themeXml }),
      }),
    );
    expect(sheet?.themeFaces).toEqual({ body, heading });
  });

  // [MS-XLS] Theme: the version names one of Office's own.
  it.each([
    [undefined, 'Cambria', 'Calibri'],
    [124226, 'Cambria', 'Calibri'],
    [153222, 'Calibri Light', 'Calibri'],
    [202300, 'Aptos Display', 'Aptos Narrow'],
  ])('takes them from the theme %s of an .xls', (version, heading, body) => {
    const record = new Uint8Array(16);
    new DataView(record.buffer).setUint32(12, version ?? 0, true);
    const { sheet } = Ream.parse(
      buildXls({
        sheets: [{ name: 'S', records: [numberRec(0, 0, 1)] }],
        globalRecords: version === undefined ? [] : [rec(0x0896, record)],
      }),
    );
    expect(sheet?.themeFaces).toEqual({ heading, body });
  });

  it('is the Normal font’s for a hyphen under LibreOffice’s profile', () => {
    const { sheet } = Ream.parse(
      buildXlsx({
        rows: [['x']],
        stylesXml:
          '<fonts count="1"><font><sz val="11"/><name val="Georgia"/></font></fonts>' +
          '<cellXfs count="1"><xf fontId="0"/></cellXfs>',
        headerFooter: { oddHeader: '&C&"-,Bold"hyphen' },
      }),
    );
    const faceUnder = (byLibreOffice: boolean): ReadonlyArray<string | undefined> =>
      [...(projectSheetDoc(sheet!, { byLibreOffice }).headersFooters?.values() ?? [])]
        .flat()
        .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []))
        .map(({ properties }) => properties.fontFamily?.ascii);
    expect(faceUnder(true)).toEqual(['Georgia']);
    expect(faceUnder(false)).toEqual(['Aptos Narrow']);
  });

  it('is that of a page number too', () => {
    const [page] = runsOf('&C&"Arial,Bold"&P');
    expect(page).toMatchObject({
      field: 'PAGE',
      properties: { fontFamily: { ascii: 'Arial' }, bold: true, fontSizePt: 10 },
    });
  });

  it('keeps the bold it had where the face comes without a style', () => {
    expect(runsOf('&C&B&"Arial"A')[0]?.properties).toMatchObject({
      bold: true,
      fontFamily: { ascii: 'Arial' },
    });
  });

  it('reads what a symbol font draws', () => {
    expect(runsOf('&C&"Wingdings,Regular"ü&"-,Regular" done').map(({ text }) => text)).toEqual([
      '✓',
      ' done',
    ]);
  });

  it('knows Han by the character set of the Normal font', () => {
    const [run] = runsOf('&C&"Arial,Regular"字', { ...NORMAL, charset: 136 });
    expect(run?.properties.eastAsianLang).toBe('zh-TW');
  });

  it('reaches the page from the workbook', () => {
    const doc = Ream.parse(
      buildXlsx({
        rows: [['x']],
        stylesXml:
          '<fonts count="1"><font><sz val="11"/><name val="Cambria"/></font></fonts>' +
          '<cellXfs count="1"><xf fontId="0"/></cellXfs>',
        headerFooter: { oddHeader: '&Lplain&R&"Courier New,Italic"named' },
      }),
    ).flow;
    const runs = [...(doc.headersFooters?.values() ?? [])]
      .flat()
      .flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));
    expect(runs.find(({ text }) => text === 'plain')?.properties.fontFamily?.ascii).toBe('Cambria');
    expect(runs.find(({ text }) => text === 'named')?.properties.fontFamily?.ascii).toBe(
      'Courier New',
    );
  });
});

describe('the style of a sheet’s header font', () => {
  // What Excel for Mac calls them in the languages it speaks (its own strings), and what
  // Arial calls its styles in its `name` table where that is another word.
  const STYLES: Readonly<Record<string, ReadonlyArray<string>>> = {
    regular:
      'Regular Standard Normal Normál Normálne Normale Normaali Normalny Standaard Standardowy Obyčejné Обычный Κανονικά 標準 常规 보통 Reguler ธรรมดา عادي רגיל Arrunta Navadno'.split(
        ' ',
      ),
    bold: 'Bold Fett Gras Negrita Negrito Grassetto Vet Fet Fed Halvfet Lihavoitu Pogrubiony Pogrubiona Tučné Félkövér Полужирный Kalın Έντονα Tebal 粗體 加粗 太字 굵게 ตัวหนา غامق מודגש Krepko Lodia Negreta đậm'.split(
      ' ',
    ),
    italic:
      'Italic Italique Kursiv Cursiva Corsivo Itálico Cursief Kursivoitu Kursywa Kurzíva Dőlt Курсив İtalik Πλάγια Miring 斜體 倾斜 斜体 기울임꼴 ตัวเอียง مائل הטה Poševno Etzana nghiêng Oblique'.split(
        ' ',
      ),
    both: [
      'Bold Italic',
      'Fett Kursiv',
      'Gras italique',
      'Corsivo grassetto',
      'Vet en cursief',
      'Tučná kurzíva',
      'Félkövér dőlt',
      'полужирный курсив',
      'Pogrubiona kursywa',
      'Έντονη πλάγια γραφή',
      '粗斜體',
      '加粗倾斜',
      '太字 斜体',
      '굵은 기울임꼴',
      'ตัวเอียงหนา',
      'غامق مائل',
      'מודגש נטוי',
      'Lodi etzana',
    ],
  };

  it.each(Object.entries(STYLES))('is read in any language: %s', (kind, names) => {
    const read = names.map((name) => {
      const { bold, italic } = runsOf(`&C&"Arial,${name}"A`)[0]!.properties;
      return `${name}: ${bold ? (italic ? 'both' : 'bold') : italic ? 'italic' : 'regular'}`;
    });
    expect(read).toEqual(names.map((name) => `${name}: ${kind}`));
  });
});
