// §20.1.2.2.8 `hidden`, VML's `visibility:hidden` and [MS-ODRAW] fHidden — an
// object hidden in Office's Selection Pane stays in the file and is not shown.

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXls, msoDrawingShapesRec, numberRec, txoRecs } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { BodyElement, ShapeBlock } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { parseVmlDrawing } from '@/excel/vml-drawing';
import { readDoc } from '@/word/doc/doc-reader';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const OFFICE = 'http://schemas.microsoft.com/office/word/2010';
const VML =
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const HIDDEN = 0x00020002; // fUsefHidden and fHidden
const encode = (s: string) => new TextEncoder().encode(s);

/** The fill of every shape on show, a group's members in its place. */
const fills = (body: ReadonlyArray<BodyElement>): Array<string | undefined> => {
  const of = (s: Pick<ShapeBlock, 'children' | 'fill'>): Array<string | undefined> =>
    s.children ? s.children.flatMap((c) => of(c.shape)) : [s.fill.colorHex];
  return body.flatMap((el) => (el.kind === 'shape' ? of(el.shape) : []));
};
const words = (body: ReadonlyArray<BodyElement>) =>
  body.flatMap((el) =>
    el.kind === 'paragraph' ? [el.paragraph.runs.map((r) => r.text).join('')] : [],
  );

const box = `<a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
const filled = (hex: string) => `${box}<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;

describe('a hidden drawing of a .docx', () => {
  const drawing = (hidden: string, uri: string, inside: string) =>
    `<w:r><w:drawing><wp:anchor xmlns:wp="${WP}" behindDoc="0"><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="127000" cy="127000"/><wp:wrapNone/>` +
    `<wp:docPr id="1" name="Shape 1"${hidden}/><a:graphic xmlns:a="${A}"><a:graphicData uri="${OFFICE}/${uri}">` +
    `${inside}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  const shape = (hex: string, hidden = '') =>
    `<wps:wsp xmlns:wps="${OFFICE}/wordprocessingShape"><wps:cNvPr id="2" name="Shape 2"${hidden}/><wps:cNvSpPr/>` +
    `<wps:spPr>${filled(hex)}</wps:spPr><wps:bodyPr/></wps:wsp>`;
  const group = (tag: string, inside: string, hidden = '') =>
    `<wpg:${tag} xmlns:wpg="${OFFICE}/wordprocessingGroup"><wpg:cNvPr id="3" name="Group 3"${hidden}/><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>` +
    '<a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/><a:chOff x="0" y="0"/><a:chExt cx="127000" cy="127000"/>' +
    `</a:xfrm></wpg:grpSpPr>${inside}</wpg:${tag}>`;
  const read = (inside: string) =>
    Ream.parse(buildDocxFromBody(`<w:p>${inside}<w:r><w:t>Text</w:t></w:r></w:p>`)).flow.body;

  it('is left out, and its paragraph is not', () => {
    const body = read(
      drawing(' hidden="1"', 'wordprocessingShape', shape('FF0000')) +
        drawing(' hidden="true"', 'wordprocessingShape', shape('00FF00')) +
        drawing(' hidden="0"', 'wordprocessingShape', shape('0000FF')),
    );
    expect(fills(body)).toEqual(['0000FF']);
    expect(words(body)).toEqual(['Text']);
  });

  it('leaves its paragraph an empty line where there is nothing else in it', () => {
    const alone = `<w:p>${drawing(' hidden="1"', 'wordprocessingShape', shape('FF0000'))}</w:p>`;
    const { body } = Ream.parse(buildDocxFromBody(alone)).flow;
    expect(fills(body)).toEqual([]);
    expect(words(body)).toEqual(['']);
  });

  it('is left out of its group, and a hidden group with all it holds', () => {
    const inside =
      shape('FF0000', ' hidden="1"') +
      shape('00FF00') +
      group('grpSp', shape('0000FF'), ' hidden="1"') +
      group('grpSp', shape('FFFF00'));
    const body = read(drawing('', 'wordprocessingGroup', group('wgp', inside)));
    expect(fills(body)).toEqual(['00FF00', 'FFFF00']);
  });

  it('keeps its room in the line: Word prints a picture and a chart, and a group’s empty', () => {
    const inline = (uri: string, inside: string) =>
      `<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="In line" hidden="1"/>` +
      `<a:graphic xmlns:a="${A}"><a:graphicData uri="${uri}">${inside}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const picture = inline(
      'http://schemas.openxmlformats.org/drawingml/2006/picture',
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>',
    );
    const chart = inline(
      'http://schemas.openxmlformats.org/drawingml/2006/chart',
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId8"/>',
    );
    const grouped = inline(`${OFFICE}/wordprocessingGroup`, group('wgp', shape('00FF00')));
    const { body } = Ream.parse(
      buildDocxFromBody([picture, chart, grouped].map((d) => `<w:p>${d}</w:p>`).join(''), {
        images: {
          rId9: {
            extension: 'png',
            contentType: 'image/png',
            bytes: buildTinyPng(2, 2, [0, 0, 255, 255]),
          },
        },
        charts: {
          rId8: '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
        },
      }),
    ).flow;
    expect(body.map((el) => el.kind)).toEqual(['image', 'chart', 'shape']);
    expect(fills(body)).toEqual([undefined]);
    expect(body[2]).toMatchObject({ shape: { width: 10, height: 10, fill: { kind: 'none' } } });
  });

  it('is left out where VML hides it, alone and in a group', () => {
    const rect = (hex: string, style: string) =>
      `<v:rect ${VML} fillcolor="#${hex}" style="${style}"/>`;
    const at = 'position:absolute;left:0;top:0;width:10pt;height:10pt';
    const pict = (inside: string) => `<w:r><w:pict>${inside}</w:pict></w:r>`;
    const body = read(
      pict(rect('ff0000', `${at};visibility:hidden`)) +
        pict(rect('00ff00', `${at};visibility:visible`)) +
        pict(
          `<v:group ${VML} style="${at}" coordsize="100,100">` +
            rect('0000ff', 'position:absolute;left:0;top:0;width:50;height:50;visibility:hidden') +
            rect('ffff00', 'position:absolute;left:0;top:0;width:50;height:50') +
            '</v:group>',
        ),
    );
    expect(fills(body)).toEqual(['00FF00', 'FFFF00']);
  });
});

describe('a hidden object of a slide', () => {
  const nv = (kind: string, hidden: string) =>
    `<p:nv${kind}Pr><p:cNvPr id="2" name="Object 2"${hidden}/><p:cNv${kind}Pr/><p:nvPr/></p:nv${kind}Pr>`;
  const shape = (hex: string, hidden = '') =>
    `<p:sp>${nv('Sp', hidden)}<p:spPr>${filled(hex)}</p:spPr></p:sp>`;
  const group = (inside: string, hidden = '') =>
    `<p:grpSp>${nv('GrpSp', hidden)}<p:grpSpPr/>${inside}</p:grpSp>`;
  const line = (hidden: string) =>
    `<p:cxnSp>${nv('CxnSp', hidden)}<p:spPr>${box}<a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`;

  it('is left out, a group with all it holds', () => {
    const slide =
      shape('FF0000', ' hidden="1"') +
      shape('00FF00') +
      line(' hidden="1"') +
      group(shape('0000FF'), ' hidden="1"') +
      group(shape('FFFF00') + shape('FF00FF', ' hidden="true"'));
    expect(fills(Ream.parse(buildPptx([slide])).flow.body)).toEqual(['00FF00', 'FFFF00']);
  });

  it('is left out of a .ppt by fHidden, where fUsefHidden states it', () => {
    const at = { x: 0, y: 0, w: 100, h: 100 };
    const of = (hex: string, bools?: number) => ({
      shapeType: 1,
      anchor: at,
      fillColorHex: hex,
      ...(bools !== undefined ? { props: [[0x03bf, bools]] as const } : {}),
    });
    const child = (hex: string) => ({
      shapeType: 1,
      childAnchor: [0, 0, 50, 50] as const,
      fillColorHex: hex,
    });
    const ppt = buildPpt([
      {
        boxes: [of('FF0000', HIDDEN), of('00FF00', 0x00000002), of('0000FF', 0x00020000)],
        groups: [
          {
            anchor: at,
            box: [0, 0, 100, 100],
            boxes: [child('FF0000')],
            props: [[0x03bf, HIDDEN]],
          },
          { anchor: at, box: [0, 0, 100, 100], boxes: [child('FFFF00')] },
        ],
      },
    ]);
    expect(fills(Ream.parse(ppt).flow.body).sort()).toEqual(['0000FF', '00FF00', 'FFFF00']);
  });
});

describe('a hidden object of a sheet', () => {
  const shape = (hex: string, hidden = '') =>
    `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="Shape 5"${hidden}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${filled(hex)}</xdr:spPr></xdr:sp>`;
  const group = (inside: string, hidden = '') =>
    `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="Group 2"${hidden}/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>` +
    '<a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/><a:chOff x="0" y="0"/><a:chExt cx="127000" cy="127000"/>' +
    `</a:xfrm></xdr:grpSpPr>${inside}</xdr:grpSp>`;
  const drawn = (rawShapeXml: string) => {
    const { flow } = Ream.parse(buildXlsx({ rows: [['x']], sheetShape: { rawShapeXml } }));
    return fills(
      flow.body.flatMap((el) => (el.kind === 'table' ? (el.table.overlay?.drawings ?? []) : [el])),
    );
  };

  it('is left out, a group with all it holds', () => {
    expect(drawn(group(shape('FF0000', ' hidden="1"') + shape('00FF00')))).toEqual(['00FF00']);
    expect(drawn(group(shape('FF0000'), ' hidden="1"'))).toEqual([]);
    const inner = group(shape('FF0000'), ' hidden="1"') + shape('00FF00');
    expect(drawn(group(inner))).toEqual(['00FF00']);
  });

  it('is left out where it is a control whose VML hides it, and a note is not lost by it', () => {
    const control = (id: number, type: string, style: string) =>
      `<v:shape id="_x0000_s${id}" type="#_x0000_t201" style="position:absolute;width:72pt;height:18pt${style}">` +
      `<x:ClientData ObjectType="${type}"><x:Row>1</x:Row><x:Column>2</x:Column></x:ClientData></v:shape>`;
    const vml = parseVmlDrawing(
      encode(
        `<xml ${VML} xmlns:x="urn:schemas-microsoft-com:office:excel">` +
          control(1025, 'Button', ';visibility:hidden') +
          control(1026, 'Button', '') +
          control(1027, 'Note', ';visibility:hidden') +
          '</xml>',
      ),
    );
    expect(vml.controls.map((c) => c.shapeId)).toEqual(['1026']);
    expect([...vml.nonPrinting]).toEqual(['1025']);
    expect(vml.notes).toMatchObject([{ row: 1, column: 2, visible: false }]);
  });

  it('is left out of an .xls by fHidden, and leaves its words to no other', () => {
    const book = (records: ReadonlyArray<Uint8Array>) =>
      readXlsToSheetDoc(
        buildXls({ sheets: [{ name: 'S', records: [numberRec(0, 0, 1), ...records] }] }),
      ).sheets[0]?.shapes ?? [];
    // A cell's note is a hidden text box, 0x000A0002 in Excel's own files.
    const shapes = book([
      msoDrawingShapesRec([
        { shapeType: 202, hasText: true, groupShapeBools: 0x000a0002 },
        { shapeType: 202, hasText: true, fillRgb: [0, 255, 0] },
      ]),
      ...txoRecs('A note'),
      ...txoRecs('A label'),
    ]);
    expect(shapes.map((s) => s.fill.colorHex)).toEqual(['00FF00']);
    expect(words(shapes[0]!.text!.content)).toEqual(['A label']);
    const grouped = (groupShapeBools: number) =>
      book([
        msoDrawingShapesRec([{ shapeType: 1, childAnchor: [0, 0, 500, 500] }], {
          box: [0, 0, 1000, 1000],
          cells: [0, 0, 4, 4],
          groupShapeBools,
        }),
      ]);
    expect(grouped(HIDDEN)).toHaveLength(0);
    expect(grouped(0x00020000)).toHaveLength(1);
  });
});

it('a hidden shape of a .doc is left out, alone and in a group, and none is said to be missing', () => {
  const at = [0, 0, 1440, 1440] as const;
  const red = [0x0181, 0x0000ff] as const;
  const green = [0x0181, 0x00ff00] as const;
  const hide = [0x03bf, HIDDEN] as const;
  const { doc, losses } = readDoc(
    buildDoc([{ text: '\u0008\u0008\u0008Text\r', compressed: false }], {
      shapes: [
        { cp: 0, rectTwips: at, type: 1, props: [red, hide] },
        { cp: 1, rectTwips: at, type: 1, props: [green] },
        {
          cp: 2,
          rectTwips: at,
          type: 0,
          group: {
            box: [0, 0, 1000, 1000],
            members: [
              { anchor: [0, 0, 500, 500], type: 1, props: [red, hide] },
              { anchor: [500, 500, 1000, 1000], type: 1, props: [green] },
            ],
          },
        },
      ],
    }),
  );
  expect(fills(doc.body)).toEqual(['00FF00', '00FF00']);
  // The reader's standing note on the format is under `text`.
  expect(losses.filter((l) => l.feature !== 'text')).toEqual([]);
});
