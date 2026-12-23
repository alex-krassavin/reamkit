// A picture that fills a SmartArt node. It is named by a relationship of the part
// that says so, which is not the slide's or the document's: the DRAWING the
// producer cached (§ MS-ODRAWXML 2.1), or, where it cached none and the layout is
// run here, the DATA (§21.4.2). A node's picture is there on a point of the model,
// either the point of the one box it was put into (`type="pres"`) or the node's
// own, and then it goes into the box the layout keeps for one (§21.4.3.5
// `dgm:shape@blipPhldr`).

import { readFileSync } from 'node:fs';

import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildTinyPng } from './fixtures/build-png';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { ShapeBlock, ShapeFill } from '@/core/document-model';
import type { ResourceStore } from '@/core/ir';

import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { paintedInOrder } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';

const enc = new TextEncoder();
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const RED = buildTinyPng(4, 4, [255, 0, 0, 255]);
const BLUE = buildTinyPng(4, 4, [0, 0, 255, 255]);

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const DRAWING_REL = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';

const relationships = (...inner: ReadonlyArray<string>): Uint8Array =>
  enc.encode(
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${inner.join('')}</Relationships>`,
  );
const rel = (id: string, type: string, target: string): string =>
  `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${R}/${type}`}" Target="${target}"/>`;

const blipFill = (id: string, more = '<a:stretch><a:fillRect/></a:stretch>'): string =>
  `<a:blipFill rotWithShape="1"><a:blip r:embed="${id}"><a:extLst><a:ext uri="{x}"/></a:extLst></a:blip>${more}</a:blipFill>`;

// Two parts of a diagram's package name two pictures by the SAME id, and so does
// the slide that hosts it: only the right part's relationships give the right one.
const drawingXml =
  `<?xml version="1.0"?><dsp:drawing xmlns:dsp="${DSP}" xmlns:a="${A}" xmlns:r="${R}"><dsp:spTree>` +
  `<dsp:sp><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>` +
  `<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${blipFill('rId1')}</dsp:spPr></dsp:sp>` +
  `</dsp:spTree></dsp:drawing>`;

interface Parts {
  readonly data: string;
  readonly layout?: string;
  readonly drawing?: string;
}

/** A layout of one cell a node: the words in `label`, and beside them `photo`. */
const LAYOUT =
  `<dgm:layoutDef xmlns:dgm="${DGM}" xmlns:r="${R}"><dgm:layoutNode name="top"><dgm:alg type="lin"/>` +
  `<dgm:constrLst><dgm:constr type="w" for="ch" forName="cell" refType="w"/></dgm:constrLst>` +
  `<dgm:forEach name="each" axis="ch" ptType="node"><dgm:layoutNode name="cell"><dgm:alg type="composite"/>` +
  `<dgm:constrLst>` +
  `<dgm:constr type="l" for="ch" forName="label"/><dgm:constr type="t" for="ch" forName="label"/>` +
  `<dgm:constr type="w" for="ch" forName="label" refType="w"/>` +
  `<dgm:constr type="h" for="ch" forName="label" refType="h" fact="0.5"/>` +
  `<dgm:constr type="l" for="ch" forName="photo"/>` +
  `<dgm:constr type="t" for="ch" forName="photo" refType="h" fact="0.5"/>` +
  `<dgm:constr type="w" for="ch" forName="photo" refType="w"/>` +
  `<dgm:constr type="h" for="ch" forName="photo" refType="h" fact="0.5"/>` +
  `</dgm:constrLst>` +
  `<dgm:layoutNode name="label"><dgm:alg type="tx"/><dgm:shape type="rect" r:blip=""/>` +
  `<dgm:presOf axis="self" ptType="node"/></dgm:layoutNode>` +
  `<dgm:layoutNode name="photo"><dgm:alg type="sp"/><dgm:shape type="ellipse" r:blip="" blipPhldr="1"/>` +
  `<dgm:presOf/></dgm:layoutNode>` +
  `</dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>`;

const NODE = '{00000000-0000-0000-0000-000000000001}';

/** One node's data part. `node` is its own formatting, `pres` more points of the model. */
const data = (node: string, pres = ''): string =>
  `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}" xmlns:r="${R}"><dgm:ptLst><dgm:pt modelId="doc" type="doc"/>` +
  `<dgm:pt modelId="${NODE}"><dgm:prSet/><dgm:spPr>${node}</dgm:spPr>` +
  `<dgm:t><a:bodyPr/><a:p><a:r><a:t>Label</a:t></a:r></a:p></dgm:t></dgm:pt>${pres}</dgm:ptLst>` +
  `<dgm:cxnLst><dgm:cxn modelId="c" srcId="doc" destId="${NODE}" srcOrd="0"/></dgm:cxnLst></dgm:dataModel>`;

const pres = (box: string, spPr: string): string =>
  `<dgm:pt modelId="p-${box}" type="pres"><dgm:prSet presAssocID="${NODE}" presName="${box}"/>` +
  `<dgm:spPr>${spPr}</dgm:spPr></dgm:pt>`;

function diagramParts(at: string, parts: Parts): Record<string, Uint8Array> {
  return {
    [`${at}/diagrams/data1.xml`]: enc.encode(parts.data),
    [`${at}/diagrams/_rels/data1.xml.rels`]: relationships(
      rel('rId1', 'image', '../media/blue.png'),
      ...(parts.drawing === undefined ? [] : [rel('rId9', DRAWING_REL, 'drawing1.xml')]),
    ),
    ...(parts.layout === undefined
      ? {}
      : { [`${at}/diagrams/layout1.xml`]: enc.encode(parts.layout) }),
    ...(parts.drawing === undefined
      ? {}
      : {
          [`${at}/diagrams/drawing1.xml`]: enc.encode(parts.drawing),
          [`${at}/diagrams/_rels/drawing1.xml.rels`]: relationships(
            rel('rId1', 'image', '../media/red.png'),
          ),
        }),
    [`${at}/media/red.png`]: RED,
    [`${at}/media/blue.png`]: BLUE,
  };
}

const RELS = [
  rel('rId100', 'diagramData', 'DIR/data1.xml'),
  rel('rId101', 'diagramLayout', 'DIR/layout1.xml'),
];

function deck(parts: Parts): Uint8Array {
  const frame =
    `<p:graphicFrame><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="2743200"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${DGM}"><dgm:relIds xmlns:dgm="${DGM}" r:dm="rId100" r:lo="rId101"/>` +
    `</a:graphicData></a:graphic></p:graphicFrame>`;
  return buildPptx([frame], {
    slideRels: [RELS.join('').replaceAll('DIR', '../diagrams')],
    media: diagramParts('ppt', parts),
  });
}

function docx(parts: Parts): Uint8Array {
  const body =
    `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="5486400" cy="2743200"/>` +
    `<wp:docPr id="1" name="Diagram"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${DGM}">` +
    `<dgm:relIds xmlns:dgm="${DGM}" r:dm="rId100" r:lo="rId101"/></a:graphicData></a:graphic>` +
    `</wp:inline></w:drawing></w:r></w:p>`;
  return zipSync({
    '[Content_Types].xml': enc.encode(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    ),
    '_rels/.rels': relationships(rel('rId1', 'officeDocument', 'word/document.xml')),
    'word/document.xml': enc.encode(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`,
    ),
    'word/_rels/document.xml.rels': relationships(...RELS.map((r) => r.replace('DIR', 'diagrams'))),
    ...diagramParts('word', parts),
  });
}

interface Drawn {
  readonly preset?: string;
  readonly fill: ShapeFill['kind'];
  readonly picture?: 'red' | 'blue';
}

const isSame = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.every((v, i) => v === b[i]);
const childrenOf = (shape: ShapeBlock): Array<ShapeBlock> =>
  (shape.children ?? []).flatMap((c) => [c.shape, ...childrenOf(c.shape)]);

/** A shape, with the picture it is filled with. */
function shown(shape: ShapeBlock, resources: ResourceStore): Drawn {
  const id = shape.fill.imageResource;
  const stored = id === undefined ? undefined : resources.get(id);
  const same = (png: Uint8Array): boolean => stored !== undefined && isSame(stored, png);
  return {
    ...(shape.geometry.kind === 'preset' ? { preset: shape.geometry.preset } : {}),
    fill: shape.fill.kind,
    ...(same(RED) ? { picture: 'red' as const } : same(BLUE) ? { picture: 'blue' as const } : {}),
  };
}

/** Every shape of a deck or a document. */
function drawn(bytes: Uint8Array): Array<Drawn> {
  const { flow } = Ream.parse(bytes);
  const all = (shape: ShapeBlock): Array<ShapeBlock> =>
    shape.children ? shape.children.flatMap((c) => all(c.shape)) : [shape];
  return flow.body
    .flatMap((el) => (el.kind === 'shape' ? all(el.shape) : []))
    .map((shape) => shown(shape, flow.resources));
}

const EITHER = [
  ['a deck', deck],
  ['a document', docx],
] as const;

describe.each(EITHER)('a picture in a SmartArt node of %s', (_, build) => {
  it('is the one the cached drawing names', () => {
    expect(drawn(build({ data: data(''), drawing: drawingXml }))).toEqual([
      { preset: 'ellipse', fill: 'picture', picture: 'red' },
    ]);
  });

  it('goes into the box the data puts it into, where the layout is run here', () => {
    const boxes = drawn(build({ data: data('', pres('photo', blipFill('rId1'))), layout: LAYOUT }));
    expect(boxes).toEqual([
      { preset: 'rect', fill: 'solid' },
      { preset: 'ellipse', fill: 'picture', picture: 'blue' },
    ]);
  });

  it('leads its words, where the cached drawing gives them a picture bullet', () => {
    const pPr = '<a:pPr><a:buBlip><a:blip r:embed="rId1"/></a:buBlip></a:pPr>';
    const words = '<a:r><a:rPr sz="2000"/><a:t>Label</a:t></a:r>';
    const led = (parts: Parts): unknown => {
      const { flow } = Ream.parse(build(parts));
      const first = flow.body
        .flatMap((el) => (el.kind === 'shape' ? [el.shape, ...childrenOf(el.shape)] : []))
        .flatMap((shape) => shape.text?.content ?? [])
        .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs : []))[0];
      const bytes = first?.inlineImage && flow.resources.get(first.inlineImage.resource!);
      return bytes && { red: isSame(bytes, RED), size: first.inlineImage.height };
    };
    const body = `<dsp:txBody><a:bodyPr/><a:p>${pPr}${words}</a:p></dsp:txBody></dsp:sp>`;
    const drawing = drawingXml.replace('</dsp:sp>', body);
    expect(led({ data: data(''), drawing })).toEqual({ red: true, size: 14 });
  });

  it("goes into the layout's place for one, where the node itself has it", () => {
    const boxes = drawn(build({ data: data(blipFill('rId1')), layout: LAYOUT }));
    expect(boxes.map((b) => b.picture)).toEqual([undefined, 'blue']);
  });
});

it('keeps a picture in a SmartArt node when a document is written again', async () => {
  const source = docx({ data: data('', pres('photo', blipFill('rId1'))), layout: LAYOUT });
  const written = await Ream.parse(source).convert('docx');
  expect(drawn(written)).toContainEqual({ preset: 'ellipse', fill: 'picture', picture: 'blue' });
});

describe('what the author set on one box of a SmartArt node', () => {
  const colour = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
  const colours = (bytes: Uint8Array): Array<string | undefined> =>
    Ream.parse(bytes).flow.body.flatMap((el) =>
      el.kind === 'shape' ? [el.shape.fill.colorHex] : [],
    );

  it('draws a picture over the outline of the shape under it, as the drawing orders them', () => {
    // fdo77718.docx: round pictures on the edge of a large one, which is outlined.
    // A page paints all its pictures first, and the outline came out over them.
    const node = (preset: string, x: number, size: number): string =>
      `<dsp:sp><dsp:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="${size}" cy="${size}"/></a:xfrm>` +
      `<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${blipFill('rId1')}` +
      `<a:ln w="25400"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></dsp:spPr></dsp:sp>`;
    const drawn = (x: number): ReadonlyArray<string> => {
      const drawing = drawingXml.replace(
        /<dsp:sp>.*<\/dsp:sp>/u,
        node('rect', 0, 1828800) + node('ellipse', x, 914400),
      );
      const { flow } = Ream.parse(docx({ data: data(''), drawing }));
      const { pages } = layoutStyledDocument(flow.body, {
        ...flowRenderOptions(flow),
        registry: FontRegistry.fromBytes(FONTS),
      });
      return paintedInOrder(pages[0]!.commands).flatMap((item) =>
        item.type === 'image' || (item.type === 'shape' && item.shape.stroke) ? [item.type] : [],
      );
    };
    expect(drawn(1371600)).toEqual(['image', 'shape', 'image', 'shape']);
    // One that stands clear of it needs no order of its own.
    expect(drawn(2743200)).toEqual(['image', 'image', 'shape', 'shape']);
  });

  it("paints that box, whatever the node's own colour is", () => {
    const own = data(colour('00AA00'), pres('label', colour('C00000')));
    expect(colours(deck({ data: own, layout: LAYOUT }))).toEqual(['C00000', '00AA00']);
  });

  it('is no matter to a box that says nothing', () => {
    const own = data(colour('00AA00'), pres('label', ''));
    expect(colours(deck({ data: own, layout: LAYOUT }))).toEqual(['00AA00', '00AA00']);
  });
});

describe('a picture that fills a shape of a sheet', () => {
  it('is drawn, and was an empty shape', () => {
    const shape =
      `<xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
      `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Photo"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
      `<xdr:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${blipFill('rId1')}</xdr:spPr></xdr:sp>` +
      `<xdr:clientData/></xdr:twoCellAnchor>`;
    const book = readXlsxToSheetDoc(
      buildXlsx({
        sheets: [{ name: 'S', rows: [['a']] }],
        sheetImage: { pngBytes: RED, anchorsAfter: shape },
      }),
    );
    expect(book.sheets[0]!.shapes!.map((s) => shown(s, book.resources))).toContainEqual({
      preset: 'ellipse',
      fill: 'picture',
      picture: 'red',
    });
  });
});
