import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

// Word stands East Asian letters upright in lines that run down; ours lie on their
// side with the others, which is told of once a document.

const LOSS = 'East Asian letters upright in vertical lines lie on their side';
const isTold = (file: Uint8Array): boolean => {
  const told = Ream.parse(file).losses.filter(({ detail }) => detail === LOSS);
  expect(told.length).toBeLessThan(2);
  expect(told.every(({ severity, feature }) => severity === 'degraded' && feature === 'text')).toBe(
    true,
  );
  return told.length === 1;
};

const paragraph = (text: string, pPr = ''): string =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const direction = (val: string): string => (val === '' ? '' : `<w:textDirection w:val="${val}"/>`);
const document = (body: string, sectPr = ''): Uint8Array =>
  buildDocxFromBody(`${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>${sectPr}</w:sectPr>`);

const cell = (val: string, content: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${direction(val)}</w:tcPr>${content}</w:tc>`;
const table = (...cells: ReadonlyArray<string>): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`;

const NS =
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ' +
  'xmlns:v="urn:schemas-microsoft-com:vml"';
const drawn = (inner: string): string => `<w:p ${NS}><w:r>${inner}</w:r></w:p>`;
const box = (vert: string, text: string): string =>
  drawn(
    '<w:drawing><wp:inline><wp:extent cx="914400" cy="1828800"/><wp:docPr id="1" name="B"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="1828800"/>' +
      '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>' +
      `${paragraph(text)}</w:txbxContent></wps:txbx><wps:bodyPr vert="${vert}"/></wps:wsp>` +
      '</a:graphicData></a:graphic></wp:inline></w:drawing>',
  );
const oldBox = (flow: string, text: string): string =>
  drawn(
    '<w:pict><v:shape id="b" style="width:72pt;height:144pt" path="m0,0l100,0,100,100,0,100xe" coordsize="100,100">' +
      `<v:textbox style="${flow}"><w:txbxContent>${paragraph(text)}</w:txbxContent></v:textbox></v:shape></w:pict>`,
  );

describe('East Asian letters in lines that run down, in a Word document', () => {
  const holders: ReadonlyArray<{ what: string; body: (text: string) => string; sectPr?: string }> =
    [
      { what: 'a cell', body: (text) => table(cell('tbRlV', paragraph(text))) },
      { what: 'a Mongolian cell', body: (text) => table(cell('tbLrV', paragraph(text))) },
      {
        what: 'a table in a cell',
        body: (text) => table(cell('tbRlV', table(cell('', paragraph(text))) + '<w:p/>')),
      },
      {
        what: 'a frame',
        body: (text) =>
          paragraph(text, `<w:framePr w:w="600" w:h="2400" w:hRule="exact"/>${direction('tbRlV')}`),
      },
      { what: 'a box', body: (text) => box('eaVert', text) },
      { what: 'a Mongolian one', body: (text) => box('mongolianVert', text) },
      { what: 'a VML box', body: (text) => oldBox('layout-flow:vertical-ideographic', text) },
      { what: 'a section', body: paragraph, sectPr: direction('tbRl') },
    ];
  it.each(holders)('are told of in $what, and other letters are not', ({ body, sectPr }) => {
    expect(isTold(document(body('縦書き'), sectPr))).toBe(true);
    expect(isTold(document(body('한글'), sectPr))).toBe(true);
    expect(isTold(document(body('words 12'), sectPr))).toBe(false);
  });

  it.each([
    // In a cell and a frame Word lays the letters of `tbRl` down (our ea1 and ea2).
    ['a cell whose letters are all turned', table(cell('tbRl', paragraph('縦書き')))],
    ['a cell read upwards', table(cell('btLr', paragraph('縦書き')))],
    [
      'a frame whose letters are all turned',
      paragraph('縦書き', `<w:framePr w:w="600" w:h="2400" w:hRule="exact"/>${direction('tbRl')}`),
    ],
    [
      'a level cell beside a turned one',
      table(cell('tbRlV', paragraph('a')), cell('', paragraph('縦'))),
    ],
    ['a level frame', paragraph('縦書き', '<w:framePr w:w="600" w:h="2400" w:hRule="exact"/>')],
    ['a box whose letters are all turned', box('vert', '縦書き')],
    ['a VML box whose letters are all turned', oldBox('layout-flow:vertical', '縦書き')],
    [
      'a VML box that reads upwards',
      oldBox('layout-flow:vertical-ideographic;mso-layout-flow-alt:bottom-to-top', '縦書き'),
    ],
    ['a level section', paragraph('縦書き')],
  ])('are not told of in %s', (_, body) => {
    expect(isTold(document(body))).toBe(false);
  });

  it('are not told of in a section whose letters are all turned', () => {
    // Its lines run down as those of `tbRl` do (our ea3).
    expect(isTold(document(paragraph('縦書き'), direction('btLr')))).toBe(false);
  });

  it('run down in a cell and a frame, and go back as they came', async () => {
    const direct = async (val: string): Promise<ReadonlyArray<string | undefined>> => {
      const cells = table(cell(val, paragraph('縦書き')));
      const frame = paragraph(
        '縦',
        `<w:framePr w:w="600" w:h="2400" w:hRule="exact"/>${direction(val)}`,
      );
      const ream = Ream.parse(document(cells + frame));
      const [first] = ream.flow.body;
      const held = first?.kind === 'table' ? first.table.rows[0]?.cells[0]?.properties : undefined;
      const xml = strFromU8(unzipSync(await ream.convert('docx'))['word/document.xml']!);
      const written = [...xml.matchAll(/<w:textDirection w:val="([^"]*)"/gu)].map(([, v]) => v);
      return [held?.textDirection, ...written];
    };
    expect(await direct('tbRlV')).toEqual(['vert', 'tbRlV', 'tbRlV']);
    expect(await direct('tbRl')).toEqual(['vert', 'tbRl', 'tbRl']);
    expect(await direct('btLr')).toEqual(['vert270', 'btLr', 'btLr']);
    // Level lines, in which Word turns those letters alone: not drawn, not kept.
    expect(await direct('lrTbV')).toEqual([undefined]);
  });

  it('counts a section by its own words', () => {
    const turned = `<w:p><w:pPr><w:sectPr>${direction('tbRl')}</w:sectPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>`;
    expect(isTold(document(turned + paragraph('縦書き')))).toBe(false);
    expect(isTold(document(turned.replace('>a<', '>縦<') + paragraph('b')))).toBe(true);
  });

  it('leaves out the words of a drawing in a turned section, which keep their own way', () => {
    expect(isTold(document(box('horz', '縦書き'), direction('tbRl')))).toBe(false);
  });

  it('are told of in a box of a .doc whose text flow has them upright', () => {
    const boxed = (flow: number, text = '縦書き'): Uint8Array =>
      buildDoc([{ text: 'a\u0008b\r', compressed: false }], {
        shapes: [
          {
            cp: 1,
            rectTwips: [0, 0, 1440, 2880],
            type: 202,
            text: `${text}\r`,
            props: [[0x0088, flow]],
          },
        ],
      });
    expect([0, 1, 2, 3, 5].filter((flow) => isTold(boxed(flow)))).toEqual([1]);
    expect(isTold(boxed(1, 'words'))).toBe(false);
  });
});
