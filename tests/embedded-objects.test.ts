import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildTinyPng } from './fixtures/build-png';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import { legacyShapePlaces } from '@/excel/sheet-drawing';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';

// §18.3.1.59 `oleObject`: a file embedded in a sheet. What Excel shows of it is
// the picture its program left, which its legacy shape has.

const enc = new TextEncoder();
const dec = new TextDecoder();
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG = buildTinyPng(4, 4, [0, 200, 0, 255]);

interface Book {
  /** The attributes of the shape 1025 beyond its id and type, and its style's words. */
  readonly shape?: string;
  readonly style?: string;
  /** Inside its `x:ClientData`, after its anchor. */
  readonly client?: string;
  /** The preview's bytes; null for a relationship that leads nowhere. */
  readonly picture?: Uint8Array | null;
  /** Inside `<oleObjects>`; the object 1025 where it is left out. */
  readonly objects?: string;
  /** Without the legacy drawing altogether. */
  readonly bare?: boolean;
}

/** A sheet of 64 px columns and 20 px rows with one embedded object at C3, 128 x 40 px. */
function book({ shape, style, client, picture = PNG, objects, bare }: Book = {}): Uint8Array {
  const parts: Record<string, Uint8Array> = unzipSync(
    buildXlsx({
      rows: [['a']],
      ...(bare
        ? {}
        : {
            legacyVmlXml:
              `<v:shape id="_x0000_s1025" type="#_x0000_t75" style="position:absolute;${style ?? ''}width:96pt;height:30pt" ${shape ?? ''}>` +
              '<v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="Pict">' +
              `<x:Anchor>2, 0, 2, 0, 4, 0, 4, 0</x:Anchor>${client ?? ''}</x:ClientData></v:shape>`,
          }),
    }),
  );
  const patch = (part: string, from: string, to: string): void => {
    const xml = dec.decode(parts[part]);
    expect(xml).toContain(from);
    parts[part] = enc.encode(xml.replace(from, to));
  };
  patch(
    'xl/worksheets/sheet1.xml',
    '</worksheet>',
    `<oleObjects xmlns:r="${R}">${objects ?? '<oleObject progId="Worksheet" shapeId="1025" r:id="rId9"/>'}</oleObjects></worksheet>`,
  );
  patch(
    '[Content_Types].xml',
    '</Types>',
    '<Default Extension="png" ContentType="image/png"/></Types>',
  );
  const rels = (id: string, target: string): string =>
    `<Relationship Id="${id}" Type="${R}/image" Target="${target}"/>`;
  parts['xl/drawings/_rels/vmlDrawing1.vml.rels'] = enc.encode(
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels('rId1', '../media/image1.png')}</Relationships>`,
  );
  const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels';
  const own = rels('rId8', '../media/image2.png');
  if (parts[sheetRels]) patch(sheetRels, '</Relationships>', `${own}</Relationships>`);
  else
    parts[sheetRels] = enc.encode(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${own}</Relationships>`,
    );
  if (picture) parts['xl/media/image1.png'] = picture;
  parts['xl/media/image2.png'] = PNG;
  return zipSync(parts);
}

/** What a sheet's page draws, and what the conversion says it lost. */
function drawn(bytes: Uint8Array): { items: Array<unknown>; losses: Array<string> } {
  const losses: Array<Loss> = [];
  const flow = projectSheetDoc(readXlsxToSheetDoc(bytes, losses), { losses });
  const all = flow.body.flatMap((el) =>
    el.kind === 'table' ? (el.table.overlay?.drawings ?? []) : [el],
  );
  const items = all.flatMap((el): Array<unknown> => {
    if (el.kind === 'image')
      return [['image', el.image.width, el.image.height, el.image.outline ?? null]];
    if (el.kind === 'shape') return [['ground', el.shape.width, el.shape.fill]];
    return [];
  });
  return { items, losses: losses.map((l) => `${l.severity} ${l.detail}`) };
}

const NOT_DRAWN = [expect.stringMatching(/^dropped 1 embedded object\(s\) not rendered/)];

describe('an embedded object on a sheet', () => {
  it('shows its preview in its place, and is no loss', () => {
    const [image, ...more] = readXlsxToSheetDoc(book()).sheets[0]!.images!;
    expect(more).toEqual([]);
    expect(image).toMatchObject({ xPt: 96, yPt: 30, widthPt: 96, heightPt: 30 });
    expect(drawn(book())).toEqual({ items: [['image', 96, 30, null]], losses: [] });
  });

  it('has a ground and a line only where the file states them', () => {
    const ground = ['ground', 96, { kind: 'solid', colorHex: 'FFFFFF' }];
    const line = { colorHex: '000000', widthPt: 0.75 };
    // As Excel writes them.
    const both = 'filled="t" fillcolor="window [65]" stroked="t" strokecolor="windowText [64]"';
    expect(drawn(book({ shape: both })).items).toEqual([ground, ['image', 96, 30, line]]);
    expect(drawn(book({ shape: 'filled="t"' })).items).toEqual([ground, ['image', 96, 30, null]]);
    // Colours with neither turned on are the picture type's, which has neither.
    const off = 'fillcolor="window [65]" strokecolor="windowText [64]"';
    expect(drawn(book({ shape: off })).items).toEqual([['image', 96, 30, null]]);
    const thick = 'stroked="t" strokecolor="#ff0000" strokeweight="3pt"';
    expect(drawn(book({ shape: thick })).items).toEqual([
      ['image', 96, 30, { colorHex: 'FF0000', widthPt: 3 }],
    ]);
  });

  it('stands on the cells its own properties name, before the shape’s', () => {
    // Excel 2010 writes both; the shape's offsets are in the pixels of its screen.
    const at = (tag: string, col: number, off: number, row: number): string =>
      `<${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${off}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></${tag}>`;
    const objects =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<mc:Choice Requires="x14"><oleObject progId="Package" shapeId="1025" r:id="rId9"><objectPr defaultSize="0" r:id="rId8">' +
      '<anchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">' +
      `${at('from', 1, 127000, 1)}${at('to', 2, 254000, 5)}</anchor></objectPr></oleObject></mc:Choice>` +
      '<mc:Fallback><oleObject progId="Package" shapeId="1025" r:id="rId9"/></mc:Fallback></mc:AlternateContent>';
    const place = { xPt: 58, yPt: 15, widthPt: 58, heightPt: 60 };
    const images = readXlsxToSheetDoc(book({ objects })).sheets[0]!.images!;
    expect(images).toHaveLength(1);
    expect(images[0]).toMatchObject(place);
    // …and names its picture, which is enough without a legacy drawing.
    const alone = readXlsxToSheetDoc(book({ objects, bare: true })).sheets[0]!.images!;
    expect(alone).toHaveLength(1);
    expect(alone[0]).toMatchObject(place);
  });

  it('is shown when it is linked, with no part of its own', () => {
    const objects = '<oleObject progId="Word.Document.8" link="[1]!\'\'" shapeId="1025"/>';
    expect(drawn(book({ objects }))).toEqual({ items: [['image', 96, 30, null]], losses: [] });
  });

  it('is left out in silence when its author hid it, or does not print it', () => {
    expect(drawn(book({ style: 'visibility:hidden;' }))).toEqual({ items: [], losses: [] });
    const onScreen = book({ client: '<x:PrintObject>False</x:PrintObject>' });
    expect(drawn(onScreen)).toEqual({ items: [], losses: [] });
    expect(readXlsxToSheetDoc(onScreen).sheets[0]!.images![0]!.screenOnly).toBe(true);
  });

  it('is reported when the workbook has no picture of it', () => {
    expect(drawn(book({ picture: null }))).toEqual({ items: [], losses: NOT_DRAWN });
    expect(drawn(book({ bare: true }))).toEqual({ items: [], losses: NOT_DRAWN });
  });

  it('is reported when its picture cannot be read', () => {
    const { losses } = drawn(book({ picture: enc.encode('no picture at all') }));
    expect(losses).toHaveLength(1);
    expect(losses[0]).toMatch(/picture/);
  });

  it('stands among the drawings where the drawing part has its place', () => {
    const X = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"';
    const A14 = 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"';
    const anchor = (inner: string): string => `<xdr:twoCellAnchor>${inner}</xdr:twoCellAnchor>`;
    const stand = (id: number): string =>
      anchor(
        `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" hidden="1"><a14:compatExt ${A14} spid="_x0000_s${id}"/></xdr:cNvPr></xdr:nvSpPr></xdr:sp>`,
      );
    const wrapped = (id: number): string =>
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">${stand(id)}</mc:Choice><mc:Fallback/></mc:AlternateContent>`;
    const other = anchor('<xdr:pic/>');
    const places = legacyShapePlaces(
      enc.encode(`<xdr:wsDr ${X}>${other}${wrapped(1025)}${other}${stand(1026)}</xdr:wsDr>`),
    );
    // The two pictures are 0 and 1: one object between them, the other over both.
    expect(places.get('1025')).toBeGreaterThan(0.999);
    expect(places.get('1025')).toBeLessThan(1);
    expect(places.get('1026')).toBe(2);
  });
});
