// The shapes of a sheet when it is written as .xlsx: one by one, in groups and those of
// a diagram, with their words, and what the file had of them that is not written.

import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { ARIMO } from './fixtures/arimo';
import { buildTinyPng } from './fixtures/build-png';
import { buildXls, msoDrawingShapesRec, rec, txoRecs } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Paragraph, ShapeBlock, UndrawnEffect } from '@/core/document-model';
import type { Sheet, SheetDoc } from '@/core/ir/sheet';
import { Ream, createConverter } from '@/index';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAWING = 'xl/drawings/drawing1.xml';

const at = (tag: 'from' | 'to', col: number, row: number): string =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>12700</xdr:colOff>` +
  `<xdr:row>${row}</xdr:row><xdr:rowOff>25400</xdr:rowOff></xdr:${tag}>`;
const anchored = (content: string, attrs = '', data = ''): string =>
  `<xdr:twoCellAnchor${attrs}>${at('from', 1, 1)}${at('to', 5, 9)}${content}` +
  `<xdr:clientData${data}/></xdr:twoCellAnchor>`;
const box = (x: number, y: number, cx: number, cy: number, attrs = ''): string =>
  `<a:xfrm${attrs}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
const GOLD = '<a:solidFill><a:srgbClr val="FFC000"/></a:solidFill>';
/** A shape: how it looks, what it says, and what stands in its `xdr:cNvPr` and before it. */
const sp = (look: string, words = '', name = 'name="Box"/>', attrs = ''): string =>
  `<xdr:sp${attrs}><xdr:nvSpPr><xdr:cNvPr id="2" ${name}<xdr:cNvSpPr/></xdr:nvSpPr>` +
  `<xdr:spPr>${look}</xdr:spPr>${words}</xdr:sp>`;
const RECT = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
const body = (paragraphs: string, attrs = ''): string =>
  `<xdr:txBody><a:bodyPr${attrs}/><a:lstStyle/>${paragraphs}</xdr:txBody>`;

/** A workbook whose drawing holds these anchors, with these parts beside it. */
function book(
  anchors: string,
  relationships = '',
  more: Readonly<Record<string, Uint8Array>> = {},
): Uint8Array {
  const parts = unzipSync(buildXlsx({ rows: [['a']], sheetShape: { rawAnchorXml: anchors } }));
  const rels = 'xl/drawings/_rels/drawing1.xml.rels';
  parts[rels] = strToU8(
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`,
  );
  const types = '[Content_Types].xml';
  const defaults = ['png', 'jpeg']
    .filter((ext) => !strFromU8(parts[types]!).includes(`Extension="${ext}"`))
    .map((ext) => `<Default Extension="${ext}" ContentType="image/${ext}"/>`);
  parts[types] = strToU8(
    strFromU8(parts[types]!).replace(/(<Types[^>]*>)/, `$1${defaults.join('')}`),
  );
  return zipSync({ ...parts, ...more });
}

const read = (...from: Parameters<typeof book>): SheetDoc => readXlsxToSheetDoc(book(...from));

/** The sheet, the parts and the losses of a workbook written from this one. */
function again(doc: SheetDoc): {
  readonly sheet: Sheet;
  readonly drawing: string;
  readonly part: (name: string) => string;
  readonly losses: ReadonlyArray<string>;
} {
  const { bytes, losses } = writeXlsx(doc);
  const parts = unzipSync(bytes);
  const part = (name: string): string => strFromU8(parts[name]!);
  return {
    sheet: readXlsxToSheetDoc(bytes).sheets[0]!,
    drawing: parts[DRAWING] ? part(DRAWING) : '',
    part,
    losses: losses.map(({ severity, detail }) => `${severity}: ${detail}`),
  };
}

/** What a sheet's shapes are and where they stand. */
const drawingsOf = ({ shapes, shapeAnchors, shapeOrder, screenOnlyShapes }: Sheet): unknown => ({
  shapes,
  shapeAnchors,
  shapeOrder,
  screenOnlyShapes,
});

describe('a shape of a written sheet', () => {
  it('is the shape it was, held by the same cells', () => {
    const look =
      box(0, 0, 100, 100, ' rot="1800000" flipH="1"') +
      '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 30000"/></a:avLst></a:prstGeom>' +
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000">' +
      '<a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>' +
      '<a:ln w="25400" cap="rnd"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>' +
      '<a:prstDash val="dash"/></a:ln><a:effectLst><a:outerShdw blurRad="50800" dist="38100"' +
      ' dir="2700000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>';
    const words = body(
      '<a:p><a:pPr algn="ctr" marL="127000"><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr>' +
        '<a:r><a:rPr lang="en-US" sz="1400" b="1" u="sng"><a:solidFill><a:srgbClr val="112233"/>' +
        '</a:solidFill><a:latin typeface="Georgia"/></a:rPr><a:t>One &amp; two</a:t></a:r></a:p>' +
        '<a:p><a:r><a:rPr sz="900" i="1"/><a:t>below</a:t></a:r></a:p>',
      ' lIns="0" tIns="12700" anchor="ctr" vertOverflow="clip" horzOverflow="clip"',
    );
    const doc = read(anchored(sp(look, words), ' editAs="oneCell"', ' fPrintsWithSheet="0"'));
    const { sheet, losses } = again(doc);
    const [first] = doc.sheets;
    expect(first!.shapes).toHaveLength(1);
    expect(first!.shapeAnchors).toEqual([
      {
        from: { col: 1, colOffPt: 1, row: 1, rowOffPt: 2 },
        to: { col: 5, colOffPt: 1, row: 9, rowOffPt: 2 },
        editAs: 'oneCell',
      },
    ]);
    expect(first!.screenOnlyShapes).toEqual(new Set([0]));
    expect(drawingsOf(sheet)).toEqual(drawingsOf(first!));
    expect(losses).toEqual([]);
  });

  it('keeps the outline its author drew', () => {
    const path =
      '<a:custGeom><a:avLst/><a:gdLst/><a:pathLst><a:path w="100" h="50"><a:moveTo><a:pt x="0" y="0"/>' +
      '</a:moveTo><a:cubicBezTo><a:pt x="20" y="50"/><a:pt x="60" y="50"/><a:pt x="100" y="0"/>' +
      '</a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom>';
    const doc = read(anchored(sp(box(0, 0, 9, 9) + path + GOLD)));
    const { sheet, drawing } = again(doc);
    expect(drawing).toContain('<a:custGeom>');
    expect(sheet.shapes).toEqual(doc.sheets[0]!.shapes);
  });

  it('is filled with the picture it was filled with', () => {
    const fill =
      '<a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdP"/>' +
      '<a:stretch><a:fillRect/></a:stretch></a:blipFill>';
    const doc = read(
      anchored(sp(RECT + fill)),
      `<Relationship Id="rIdP" Type="${OFFICE_REL}/image" Target="../media/image1.png"/>`,
      { 'xl/media/image1.png': buildTinyPng(4, 3, [200, 30, 30, 255]) },
    );
    const { sheet, drawing, part, losses } = again(doc);
    expect(doc.sheets[0]!.shapes?.[0]?.fill.kind).toBe('picture');
    expect(drawing).toMatch(/<a:blipFill[^>]*><a:blip r:embed="rId1"/);
    expect(part('xl/drawings/_rels/drawing1.xml.rels')).toContain('Target="../media/image1.png"');
    expect(sheet.shapes?.[0]?.fill).toEqual(doc.sheets[0]!.shapes?.[0]?.fill);
    expect(losses).toEqual([]);
  });

  it('grows with its words where it did', () => {
    const words =
      '<xdr:txBody><a:bodyPr><a:spAutoFit/></a:bodyPr><a:p><a:r><a:t>x</a:t></a:r></a:p></xdr:txBody>';
    const { sheet, drawing } = again(read(anchored(sp(RECT, words))));
    expect(drawing).toContain('<a:spAutoFit/>');
    expect(sheet.shapes?.[0]?.text?.isFitted).toBe(true);
  });

  it('that is a connector is one again', () => {
    const line =
      '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Line"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>' +
      '<xdr:spPr><a:prstGeom prst="straightConnector1"/><a:ln w="12700"><a:solidFill>' +
      '<a:srgbClr val="FF0000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>';
    const doc = read(anchored(line));
    const { sheet, drawing } = again(doc);
    expect(drawing).toContain('<xdr:cxnSp macro="">');
    expect(sheet.shapes).toEqual(doc.sheets[0]!.shapes);
  });

  it('says what it shows and leads where it led, on every kind of page', async () => {
    const name =
      'name="Box" descr="To the site"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdL"/></xdr:cNvPr>';
    const bytes = book(
      anchored(sp(RECT + GOLD, '', name)),
      `<Relationship Id="rIdL" Type="${OFFICE_REL}/hyperlink" Target="https://example.org/" TargetMode="External"/>`,
    );
    const doc = readXlsxToSheetDoc(bytes);
    expect(doc.sheets[0]!.shapes?.[0]).toMatchObject({
      altText: 'To the site',
      link: { href: 'https://example.org/' },
    });
    expect(drawingsOf(again(doc).sheet)).toEqual(drawingsOf(doc.sheets[0]!));
    const pages = async (to: 'html' | 'pdf' | 'svg'): Promise<string> =>
      strFromU8((await createConverter().convert(bytes, { to, fonts: ARIMO })).bytes, true);
    expect(await pages('pdf')).toContain('/URI (https://example.org/)');
    expect(await pages('html')).toMatch(/href="https:\/\/example\.org\/"/);
    expect(await pages('svg')).toMatch(
      /<a href="https:\/\/example\.org\/" aria-label="To the site"/,
    );
  });

  it.each(['pdf', 'svg', 'html', 'md'] as const)(
    'starts no program from a page, and that is told of: %s',
    async (to) => {
      const name =
        'name="Box"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdL"/></xdr:cNvPr>';
      const bytes = book(
        anchored(sp(RECT + GOLD, body('<a:p><a:r><a:t>Run it</a:t></a:r></a:p>'), name)),
        `<Relationship Id="rIdL" Type="${OFFICE_REL}/hyperlink" Target="file:///C:/run.exe" TargetMode="External"/>`,
      );
      const { bytes: page, losses } = await Ream.parse(bytes).convertWithReport(to, {
        fonts: ARIMO,
      });
      expect(strFromU8(page, true)).not.toContain('run.exe');
      expect(losses.filter(({ feature }) => feature === 'hyperlinks')).toHaveLength(1);
    },
  );

  it('that leads to a place in the workbook does so in the file, and nowhere on a page', async () => {
    const name =
      'name="Box"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdL"/></xdr:cNvPr>';
    const bytes = book(
      anchored(sp(RECT + GOLD, '', name)),
      `<Relationship Id="rIdL" Type="${OFFICE_REL}/hyperlink" Target="#Sheet1!B2"/>`,
    );
    const doc = readXlsxToSheetDoc(bytes);
    expect(doc.sheets[0]!.shapes?.[0]?.link).toEqual({ anchor: 'Sheet1!B2' });
    expect(again(doc).sheet.shapes?.[0]?.link).toEqual({ anchor: 'Sheet1!B2' });
    const html = strFromU8((await createConverter().convert(bytes, { to: 'html' })).bytes);
    expect(html).not.toContain('Sheet1!B2');
  });
});

describe('the groups of a written sheet', () => {
  /** A group in its own space of these members. */
  const group = (xfrm: string, members: string, name = 'name="G"/>'): string =>
    `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" ${name}<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
    `<xdr:grpSpPr>${xfrm}</xdr:grpSpPr>${members}</xdr:grpSp>`;
  const space = (attrs: string, size: number): string =>
    `<a:xfrm${attrs}><a:off x="0" y="0"/><a:ext cx="${size}" cy="${size}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${size}" cy="${size}"/></a:xfrm>`;
  const member = (x: number, words: string): string =>
    sp(box(x, x, 300, 200) + RECT + GOLD, body(`<a:p><a:r><a:t>${words}</a:t></a:r></a:p>`));

  it('are one group each, whose members stand and are turned as they were', () => {
    const inner = group(space(' rot="5400000"', 1000), member(100, 'two') + member(500, 'three'));
    const doc = read(
      anchored(group(space(' rot="1200000"', 1000), member(0, 'one') + inner)) +
        anchored(sp(RECT + GOLD)),
    );
    const { sheet, drawing, losses } = again(doc);
    expect(doc.sheets[0]!.shapes).toHaveLength(4);
    expect(drawing.match(/<xdr:grpSp>/g)).toHaveLength(1);
    expect(drawing.match(/<xdr:twoCellAnchor/g)).toHaveLength(2);
    expect(sheet.shapeAnchors).toEqual(doc.sheets[0]!.shapeAnchors);
    expect(sheet.shapeOrder).toEqual([0.25, 0.5, 0.75, 1]);
    doc.sheets[0]!.shapes!.forEach((shape, i) => {
      const { float, width, height, transform, text } = sheet.shapes![i]!;
      expect([transform, text]).toEqual([shape.transform, shape.text]);
      expect(float!.posH!.offsetPt).toBeCloseTo(shape.float!.posH!.offsetPt!, 3);
      expect(float!.posV!.offsetPt).toBeCloseTo(shape.float!.posV!.offsetPt!, 3);
      expect([width, height].map((v) => v.toFixed(3))).toEqual(
        [shape.width, shape.height].map((v) => v.toFixed(3)),
      );
    });
    expect(losses).toEqual([]);
  });

  it('leave a member that is alone to cells of its own', () => {
    const doc = read(anchored(group(space('', 1000), member(500, 'one'))));
    const { sheet, drawing } = again(doc);
    expect(drawing).not.toContain('grpSp');
    const [was, is] = [doc.sheets[0]!.shapes![0]!, sheet.shapes![0]!];
    expect(is.float!.posV!.offsetPt).toBeCloseTo(was.float!.posV!.offsetPt!, 3);
    expect(is.height).toBeCloseTo(was.height, 3);
  });

  it('are held by the cells under them where their file names none', () => {
    const { source: _, ...doc } = readXlsxToSheetDoc(buildXlsx({ rows: [['a']] }));
    const shape = (x: number): ShapeBlock => ({
      float: {
        wrap: 'none',
        posH: { relativeFrom: 'margin', offsetPt: x as never },
        posV: { relativeFrom: 'margin', offsetPt: 30 as never },
      },
      width: 40 as never,
      height: 20 as never,
      geometry: { kind: 'preset', preset: 'ellipse' },
      fill: { kind: 'solid', colorHex: 'FFC000' },
      paragraphProperties: {},
    });
    const sheets = [
      { ...doc.sheets[0]!, shapes: [shape(10), shape(100)], shapeOrder: [2.25, 2.5] },
    ];
    const { sheet, drawing } = again({ ...doc, sheets });
    expect(drawing).toContain('<a:off x="127000" y="381000"/><a:ext cx="1651000" cy="254000"/>');
    expect(sheet.shapes?.map((s) => Math.round(s.float!.posH!.offsetPt!))).toEqual([10, 100]);
  });

  it('are what a diagram becomes, whose own data is told of', () => {
    const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
    const node = (x: number): string =>
      `<dsp:sp modelId="{${x}}"><dsp:spPr>${box(x, 0, 127000, 127000)}${RECT}${GOLD}</dsp:spPr></dsp:sp>`;
    const frame =
      '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="D"/><xdr:cNvGraphicFramePr/>' +
      `</xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="d"><dgm:relIds xmlns:dgm="d"/>` +
      '</a:graphicData></a:graphic></xdr:graphicFrame>';
    const doc = read(
      anchored(frame),
      '<Relationship Id="rIdD" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>',
      {
        'xl/diagrams/drawing1.xml': strToU8(
          `<dsp:drawing xmlns:dsp="${DSP}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
            `<dsp:spTree>${node(0)}${node(254000)}</dsp:spTree></dsp:drawing>`,
        ),
      },
    );
    const { sheet, drawing, losses } = again(doc);
    expect(doc.sheets[0]!.shapes).toHaveLength(2);
    expect(drawing.match(/<xdr:grpSp>/g)).toHaveLength(1);
    expect(drawingsOf(sheet)).toEqual(drawingsOf(doc.sheets[0]!));
    expect(losses).toEqual([
      'dropped: the workbook also has the data of its diagrams; none of it is written',
    ]);
  });
});

describe('the shapes of an .xls in a written .xlsx', () => {
  // A probe of our own as Excel saved it: 25 shapes, eleven of them in three groups.
  const saved = (name: string): Uint8Array =>
    new Uint8Array(
      inflateSync(readFileSync(new URL(`./fixtures/xls/${name}.bin`, import.meta.url))),
    );

  it('stand where they stood, a group as one', () => {
    const doc = readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records: [saved('rows')] }] }));
    const { sheet, drawing, losses } = again(doc);
    const was = doc.sheets[0]!.shapes!;
    expect(was).toHaveLength(25);
    expect(sheet.shapes).toHaveLength(25);
    expect(drawing.match(/<xdr:grpSp>/g)!.length).toBeGreaterThan(2);
    was.forEach((shape, i) => {
      const is = sheet.shapes![i]!;
      expect(is.geometry.preset, String(i)).toBe(shape.geometry.preset);
      expect(is.transform ?? {}, String(i)).toEqual(shape.transform ?? {});
      const places = [is, shape].map(({ float, width, height }) =>
        [float!.posH!.offsetPt!, float!.posV!.offsetPt!, width, height].map((v) => v.toFixed(2)),
      );
      expect(places[0], String(i)).toEqual(places[1]);
    });
    expect(losses).toEqual([]);
  });

  it('keep their size where their anchor says so, and grow with their words', () => {
    // §2.5.193 fSize alone is a drawing that moves with its cells and keeps its size.
    const shape = { shapeType: 202, hasText: true, props: [[0x00bf, 0x00020002]] as const };
    const drawing = msoDrawingShapesRec([
      { ...shape, anchorFlags: 2 },
      { ...shape, anchorFlags: 3 },
      shape,
    ]);
    const records = [drawing, ...['One', 'Two', 'Three'].flatMap((words) => txoRecs(words))];
    const doc = readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records }] }));
    const written = again(doc);
    expect(written.sheet.shapeAnchors).toEqual(doc.sheets[0]!.shapeAnchors);
    expect(written.drawing.match(/<xdr:twoCellAnchor[^>]*>/g)).toEqual([
      '<xdr:twoCellAnchor editAs="oneCell">',
      '<xdr:twoCellAnchor editAs="absolute">',
      '<xdr:twoCellAnchor>',
    ]);
    expect(written.drawing.match(/<a:spAutoFit\/>/g)).toHaveLength(3);
    expect(written.drawing).toContain('<a:t>Two</a:t>');
  });

  it('are told of where their text is a cell’s', () => {
    // §2.4.329 TxO — the length of its formula stands after its other fields.
    const text = new Uint8Array(24);
    text[16] = 6;
    const doc = readXlsToSheetDoc(
      buildXls({ sheets: [{ name: 'S', records: [rec(0x01b6, text)] }] }),
    );
    expect(again(doc).losses).toEqual([
      'dropped: the workbook also has the links of shapes to the cells whose text they show; none of it is written',
    ]);
  });
});

describe('the words of a shape in a written sheet', () => {
  const written = (paragraphs: string): { readonly now: string; readonly same: boolean } => {
    const doc = read(anchored(sp(RECT, body(paragraphs))));
    const { sheet, drawing } = again(doc);
    const contentOf = (s: Sheet): ReadonlyArray<Paragraph> =>
      (s.shapes?.[0]?.text?.content ?? []).flatMap((e) =>
        e.kind === 'paragraph' ? [e.paragraph] : [],
      );
    const texts = (s: Sheet): unknown =>
      contentOf(s).map(({ runs, properties }) => [
        runs.map((r) => r.text),
        properties.indentLeft ?? 0,
        properties.alignment,
      ]);
    expect(texts(sheet)).toEqual(texts(doc.sheets[0]!));
    return { now: drawing, same: true };
  };
  const item = (pPr: string, words: string): string =>
    `<a:p><a:pPr ${pPr}</a:pPr><a:r><a:rPr sz="1000"/><a:t>${words}</a:t></a:r></a:p>`;

  it('are numbered on, and anew after another level', () => {
    const one = (n: string): string => item(`marL="228600" indent="-228600">${n}`, 'x');
    const FROM_3 = '<a:buAutoNum type="arabicPeriod" startAt="3"/>';
    const { now } = written(
      one(FROM_3) +
        one(FROM_3) +
        item('marL="457200" lvl="1" indent="-228600"><a:buChar char="–"/>', 'deeper') +
        one(FROM_3),
    );
    expect([...now.matchAll(/<a:bu(?:AutoNum|Char)[^>]*>/g)].map(([m]) => m)).toEqual([
      FROM_3,
      FROM_3,
      '<a:buChar char="–"/>',
      FROM_3,
    ]);
    expect(now).toContain('marL="457200" lvl="1"');
  });

  it('are numbered on past an empty paragraph as deep in the list', () => {
    const deeper = (inner: string): string =>
      `<a:p><a:pPr marL="457200" lvl="1" indent="-228600"><a:buAutoNum type="arabicPeriod" startAt="3"/></a:pPr>${inner}</a:p>`;
    const words = '<a:r><a:rPr sz="1000"/><a:t>x</a:t></a:r>';
    const { now } = written(
      item('marL="228600" indent="-228600"><a:buAutoNum type="arabicPeriod"/>', 'x') +
        deeper(words) +
        deeper('<a:endParaRPr sz="1000"/>') +
        deeper(words),
    );
    expect(now.match(/<a:buAutoNum type="arabicPeriod" startAt="3"\/>/g)).toHaveLength(3);
  });

  it('are numbered anew past an empty paragraph that ends the list', () => {
    const one = (inner: string): string =>
      item('marL="228600" indent="-228600"><a:buAutoNum type="arabicPeriod"/>', inner);
    const { now } = written(
      one('x') + one('y') + '<a:p><a:endParaRPr sz="1000"/></a:p>' + one('z'),
    );
    expect(now.match(/<a:buAutoNum/g)).toHaveLength(3);
  });

  it('are marked in the colour, the size and the face of their markers', () => {
    const { now } = written(
      item(
        'marL="228600" indent="-228600"><a:buClr><a:srgbClr val="FF0000"/></a:buClr>' +
          '<a:buSzPct val="200000"/><a:buFont typeface="Arial"/><a:buChar char="•"/>',
        'x',
      ),
    );
    expect(now).toMatch(
      /<a:buClr><a:srgbClr val="FF0000"\/><\/a:buClr><a:buSzPts val="2000"\/><a:buFont typeface="Arial"\/><a:buChar char="•"\/>/,
    );
  });

  it('stand at the side they stood, from right to left too', () => {
    const { now } = written(
      '<a:p><a:pPr algn="r" rtl="1"/><a:r><a:t>שלום</a:t></a:r></a:p>' +
        '<a:p><a:pPr algn="l" rtl="1"/><a:r><a:t>שלום</a:t></a:r></a:p>',
    );
    expect([...now.matchAll(/<a:pPr[^>]*>/g)].map(([m]) => m)).toEqual([
      '<a:pPr algn="r" rtl="1"/>',
      '<a:pPr algn="l" rtl="1"/>',
    ]);
  });
});

describe('what the shapes of a written sheet lack', () => {
  const lossesOf = (...from: Parameters<typeof book>): ReadonlyArray<string> =>
    again(read(...from)).losses;
  const unread = (what: string): string =>
    `dropped: the workbook also has ${what}; none of it is written`;

  it.each([
    ['the macros its drawings run', sp(RECT + GOLD, '', undefined, ' macro="[0]!Go"')],
    [
      'the links of shapes to the cells whose text they show',
      sp(RECT + GOLD, '', undefined, ' macro="" textlink="$A$1"'),
    ],
    ['hidden drawings', sp(RECT + GOLD, '', 'name="Box" hidden="1"/>')],
    [
      'the shapes its connectors hold on to',
      '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Line"/><xdr:cNvCxnSpPr>' +
        '<a:stCxn id="2" idx="3"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>' +
        `<xdr:spPr><a:prstGeom prst="line"/><a:ln>${GOLD}</a:ln></xdr:spPr></xdr:cxnSp>`,
    ],
    [
      'the descriptions and the links of its groups of drawings',
      '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="G" descr="Both"/><xdr:cNvGrpSpPr/>' +
        '</xdr:nvGrpSpPr><xdr:grpSpPr/></xdr:grpSp>',
    ],
  ])('tells of %s', (what, content) => {
    expect(lossesOf(anchored(content))).toEqual([unread(what)]);
    // Not of any of it where a drawing only has room for it.
    expect(lossesOf(anchored(sp(RECT + GOLD, '', undefined, ' macro="" textlink=""')))).toEqual([]);
  });

  it('writes no name of a macro', () => {
    const { drawing } = again(read(anchored(sp(RECT + GOLD, '', undefined, ' macro="[0]!Go"'))));
    expect(drawing).toContain('macro=""');
    expect(drawing).not.toContain('Go');
  });

  it('tells of a hatch, a line of many colours, an effect and a name of no shape', () => {
    const base = read(anchored(sp(RECT + GOLD)));
    const [first] = base.sheets;
    const shape = first!.shapes![0]!;
    const changed: ShapeBlock = {
      ...shape,
      geometry: { kind: 'preset', preset: 'noSuchShape' },
      fill: { ...shape.fill, ofPattern: true },
      line: { colorHex: 'FF0000', painted: 'gradient' },
      undrawnEffects: ['glow' satisfies UndrawnEffect],
    };
    const sheets = [{ ...first!, shapes: [changed, changed] }];
    expect(again({ ...base, sheets }).losses).toEqual([
      'degraded: a shape named "noSuchShape" is not one we know: it is written as its box',
      'dropped: the glow of a shape',
      'degraded: a hatch in a shape is written as the tint it comes to',
      'degraded: a line painted with a gradient is written in one colour',
    ]);
  });
});
