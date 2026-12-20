// E-SHEET W1 — floating pictures on a worksheet. The sheet drawing part used to
// yield charts only; `xdr:pic` anchors now resolve their media bytes into the
// SheetDoc resource store and project to an ImageBlock after the grid (like
// chart frames). PDF embeds an image XObject; HTML emits a data URI.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import { readXlsx, readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { Ream } from '@/core/converter/ream';
import { convertXlsxToPdfSync } from '@/core/converter';

// A 1×1 transparent PNG — the smallest valid image the decoder accepts.
const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const imageXlsx = () => buildXlsx({ rows: [['cell']], sheetImage: { pngBytes: PNG_1x1 } });

describe('sheet pictures — resolve (E-SHEET W1)', () => {
  it('resolves an anchored picture into Sheet.images with its bytes', () => {
    const doc = readXlsxToSheetDoc(imageXlsx());
    const sheet = doc.sheets[0]!;
    expect(sheet.images).toHaveLength(1);
    const img = sheet.images![0]!;
    expect(img.widthPt).toBeGreaterThan(0);
    expect(img.heightPt).toBeGreaterThan(0);
    // The bytes are content-addressed into the SheetDoc resource store.
    expect(doc.resources.get(img.resourceId)).toEqual(PNG_1x1);
  });

  it('leaves a sheet with no drawing without an images field', () => {
    const sheet = readXlsxToSheetDoc(buildXlsx({ rows: [[1]] })).sheets[0]!;
    expect(sheet.images).toBeUndefined();
  });
});

// §20.1.7.6 — a turned picture stands in its anchor as a turned shape does:
// about the anchor's centre, the anchor being its frame turned back by the
// quarter its turn rounds to (Excel's PDF of probe x8e). Read for the anchor
// alone, tdf169496_hidden_graphic.xlsx's airplane, turned 180°, flew up the page.
describe('sheet pictures — turned and flipped', () => {
  const picture = (xfrmAttrs: string) =>
    readXlsxToSheetDoc(
      buildXlsx({ rows: [['cell']], sheetImage: { pngBytes: PNG_1x1, xfrmAttrs } }),
    ).sheets[0]!.images![0]!;

  it('turns a picture about its anchor’s centre, swapping its frame past 45°', () => {
    const upright = picture('');
    const leaning = picture(' rot="2289027" flipH="1"');
    expect(leaning.rotation60k).toBe(2289027);
    expect(leaning.flipH).toBe(true);
    expect([leaning.widthPt, leaning.heightPt, leaning.xPt]).toEqual([
      upright.widthPt,
      upright.heightPt,
      upright.xPt,
    ]);
    const quarter = picture(' rot="5400000"');
    expect(quarter.widthPt).toBeCloseTo(upright.heightPt, 6);
    expect(quarter.heightPt).toBeCloseTo(upright.widthPt, 6);
    const centre = (p: typeof upright) => [p.xPt! + p.widthPt / 2, p.yPt! + p.heightPt / 2];
    expect(centre(quarter)[0]).toBeCloseTo(centre(upright)[0]!, 6);
    expect(centre(quarter)[1]).toBeCloseTo(centre(upright)[1]!, 6);
  });

  it('hands the turn and the flip to the picture it draws', () => {
    const flow = Ream.parse(
      buildXlsx({
        rows: [['cell']],
        sheetImage: { pngBytes: PNG_1x1, xfrmAttrs: ' rot="10800000" flipV="1"' },
      }),
    ).flow;
    const image = sheetDrawings(flow.body).find((el) => el.kind === 'image');
    if (image?.kind !== 'image') throw new Error('expected an image block');
    expect(image.image.rotation60k).toBe(10800000);
    expect(image.image.flipV).toBe(true);
  });
});

// §20.5.2.35 — a drawing's objects paint in the order the drawing writes them,
// whatever their kind and whatever row they are anchored at (Excel's PDF of
// probe x8f). Painted kind by kind, each by its row, a picture written over a
// shape still lay under it.
describe('sheet drawings — paint order', () => {
  const rect = (id: number, fromRow: number, toRow: number, hex: string) =>
    `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
    `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="R${id}"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
    `<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></xdr:spPr></xdr:sp>` +
    `<xdr:clientData/></xdr:twoCellAnchor>`;

  it('paints a drawing’s shapes and pictures in the order it writes them', () => {
    const flow = Ream.parse(
      buildXlsx({
        rows: [['cell']],
        sheetImage: {
          pngBytes: PNG_1x1,
          anchor: { from: [2, 3], to: [5, 9] },
          // Written first but anchored lowest; written last but anchored highest.
          anchorsBefore: rect(10, 6, 14, '00B050'),
          anchorsAfter: rect(11, 0, 7, 'FFFF00'),
        },
      }),
    ).flow;
    const painted = sheetDrawings(flow.body).map((el) =>
      el.kind === 'shape'
        ? [el.shape.fill.colorHex, el.shape.float?.zOrder]
        : el.kind === 'image'
          ? ['picture', el.image.float?.zOrder]
          : [el.kind],
    );
    expect(painted).toEqual([
      ['00B050', 0],
      ['picture', 1],
      ['FFFF00', 2],
    ]);
  });
});

describe('sheet pictures — projection (E-SHEET W1)', () => {
  it('projects the picture as an image block carrying the resource', () => {
    const flow = Ream.parse(imageXlsx()).flow;
    const image = sheetDrawings(flow.body).find((el) => el.kind === 'image');
    if (image?.kind !== 'image') throw new Error('expected an image block');
    expect(image.image.resource).toBeDefined();
    expect(flow.resources.get(image.image.resource!)).toEqual(PNG_1x1);
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
  italic: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Italic.ttf')),
  boldItalic: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-BoldItalic.ttf')),
};

describe('sheet pictures — render (E-SHEET W1)', () => {
  it('emits the picture as a PNG data URI in HTML', async () => {
    const html = new TextDecoder().decode(await Ream.parse(imageXlsx()).convert('html'));
    expect(html).toContain('data:image/png;base64,');
  });

  it('renders a sheet with a picture to a valid PDF', () => {
    const pdf = convertXlsxToPdfSync(imageXlsx(), { fonts: FONTS });
    expect(pdf.length).toBeGreaterThan(1000);
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('a picture we cannot draw says so (never silently wrong)', () => {
  it('reports a metafile picture instead of dropping it in silence', () => {
    // A placeable WMF header. WithDrawing.xlsx anchors five pictures and three
    // are metafiles — both references draw them, no page of ours does, and the
    // read came back with an empty loss report.
    const wmf = Uint8Array.from([
      0xd7, 0xcd, 0xc6, 0x9a, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
      0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    ]);
    const { losses } = readXlsx(buildXlsx({ rows: [['cell']], sheetImage: { pngBytes: wmf } }));
    const dropped = losses.find((l) => l.feature === 'images');
    expect(dropped?.severity).toBe('dropped');
    expect(dropped?.detail).toMatch(/metafile/i);
  });

  it('says nothing about a picture it can draw', () => {
    const { losses } = readXlsx(imageXlsx());
    expect(losses.filter((l) => l.feature === 'images')).toEqual([]);
  });
});
