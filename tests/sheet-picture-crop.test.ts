// A picture on a sheet of which its author shows a part only: §20.1.8.55 `a:srcRect` in an
// .xlsx, §2.3.23 `cropFrom*` in an .xls. Read without it, the whole of the picture stood
// squeezed into the frame (cell-anchored-hidden-shapes.xlsx, 15556.xls).

import { readFileSync } from 'node:fs';

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildXls, msoDrawingGroupRec, msoDrawingShapesRec, numberRec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { ImageCrop } from '@/core/document-model';
import { FEATURES } from '@/core/ir';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const pic = (srcRect: string) =>
  '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
  `<xdr:blipFill><a:blip r:embed="rId1"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>';

const anchored = (body: string) =>
  '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  `${body}<xdr:clientData/></xdr:twoCellAnchor>`;

// The fixture's own picture, which states no crop, and one more anchor beside it.
const book = (body: string) =>
  Ream.parse(
    buildXlsx({
      rows: [['cell']],
      sheetImage: { pngBytes: PNG_1x1, anchorsAfter: anchored(body) },
    }),
  );

const cropsOf = (doc: { readonly flow: { readonly body: Parameters<typeof sheetDrawings>[0] } }) =>
  sheetDrawings(doc.flow.body).flatMap((el) => (el.kind === 'image' ? [el.image.crop] : []));

describe('a cropped picture on a sheet of an .xlsx', () => {
  const crop: ImageCrop = { left: 0.1, top: 0.42, right: 0, bottom: 0.35 };

  it('shows the part its `a:srcRect` leaves, in either spelling of a percentage', () => {
    expect(cropsOf(book(pic('<a:srcRect l="10000" t="42000" b="35000"/>')))).toEqual([
      undefined,
      crop,
    ]);
    expect(cropsOf(book(pic('<a:srcRect l="10%" t="42%" b="35%"/>')))).toEqual([undefined, crop]);
    expect(cropsOf(book(pic('<a:srcRect/>')))).toEqual([undefined, undefined]);
  });

  it('leaves the frame free where the crop goes past the picture', async () => {
    const wide = book(pic('<a:srcRect l="-50000" b="25000"/>'));
    expect(cropsOf(wide)).toEqual([undefined, { left: -0.5, top: 0, right: 0, bottom: 0.25 }]);
    const xml = new TextDecoder().decode(
      unzipSync(await wide.convert('docx'))['word/document.xml'],
    );
    expect(xml.match(/<a:srcRect[^>]*>/g)).toEqual(['<a:srcRect l="-50000" b="25000"/>']);
  });

  it('does so inside a group', () => {
    const group =
      '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="8" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>' +
      '<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></xdr:grpSpPr>' +
      `${pic('<a:srcRect r="25000"/>')}</xdr:grpSp>`;
    expect(cropsOf(book(group))).toContainEqual({ left: 0, top: 0, right: 0.25, bottom: 0 });
  });

  it('hands the crop to the page', () => {
    const { flow } = book(pic('<a:srcRect l="10000" t="42000" b="35000"/>'));
    const regular = new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf'));
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes({ regular }),
    });
    const images = pages.flatMap((page) =>
      page.commands.flatMap((c) => (c.type === 'image' ? [c.crop] : [])),
    );
    expect(images).toEqual([undefined, crop]);
  });

  it('keeps it in a .docx', async () => {
    const docx = await book(pic('<a:srcRect l="10000" t="42000" b="35000"/>')).convert('docx');
    const xml = new TextDecoder().decode(unzipSync(docx)['word/document.xml']);
    expect(xml.match(/<a:srcRect[^>]*>/g)).toEqual(['<a:srcRect l="10000" t="42000" b="35000"/>']);
  });
});

describe('a cropped picture on a sheet of an .xls', () => {
  const PIB = 0x0104;
  const [TOP, BOTTOM, LEFT, RIGHT] = [0x0100, 0x0101, 0x0102, 0x0103];
  const picture = (props: ReadonlyArray<readonly [number, number]>) =>
    Ream.parse(
      buildXls({
        styleRecords: [msoDrawingGroupRec([PNG_1x1])],
        sheets: [
          {
            name: 'S',
            records: [
              numberRec(0, 0, 1),
              msoDrawingShapesRec([{ shapeType: 75, props: [[PIB, 1], ...props] }]),
            ],
          },
        ],
      }),
    );

  it('shows the part its four fractions of the source leave, and reports no loss', () => {
    const doc = picture([
      [TOP, 0x8000],
      [BOTTOM, 0x4000],
      [LEFT, 0x2000],
      [RIGHT, 0x1000],
    ]);
    expect(cropsOf(doc)).toEqual([{ left: 0.125, top: 0.5, right: 0.0625, bottom: 0.25 }]);
    expect(doc.losses.filter((loss) => loss.feature === FEATURES.images)).toEqual([]);
  });

  it('leaves the frame free where a fraction is below nought', () => {
    const doc = picture([
      [LEFT, 0xffff8000],
      [BOTTOM, 0x4000],
    ]);
    expect(cropsOf(doc)).toEqual([{ left: -0.5, top: 0, right: 0, bottom: 0.25 }]);
  });

  it('is whole where it states none, or one that leaves nothing', () => {
    expect(cropsOf(picture([]))).toEqual([undefined]);
    expect(
      cropsOf(
        picture([
          [LEFT, 0x8000],
          [RIGHT, 0x8000],
        ]),
      ),
    ).toEqual([undefined]);
  });
});
