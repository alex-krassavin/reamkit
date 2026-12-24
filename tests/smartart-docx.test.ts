// E-SMARTART SA2/SA3 — a SmartArt diagram inline in a docx paragraph. The reader
// follows the data relationship (dgm:relIds @r:dm) → diagrams/data1.xml →
// diagrams/drawing1.xml and renders the override's dsp:sp nodes as the members
// of one block the size of the drawing. SA3 adds scheme-colour
// resolution through the document theme, an explicit loss when no override
// ships, and an end-to-end render (PDF + HTML).

import { readFileSync } from 'node:fs';

import { unzipSync, zipSync } from 'fflate';

import { describe, expect, it } from 'vitest';

import type { ShapeGroupChild } from '@/core/document-model';
import type { StyledRenderOptions } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';

const enc = new TextEncoder();
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const srgb = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
// accent1 scheme fill markup — for the SA3 theme-resolution test.
const SCHEME_ACCENT1 = `<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>`;

function smartArtDocx(
  withOverride = true,
  opts: {
    readonly fillA?: string;
    readonly theme?: string;
    /** NodeA's own turn, and the frame its words are given. */
    readonly turnA?: number;
    readonly labelA?: string;
    /** How NodeA's words are anchored, and what their one paragraph states. */
    readonly wordsA?: { readonly body: string; readonly paragraph: string };
    /** `wp:anchor` with this in it, and not `wp:inline`. */
    readonly anchor?: string;
  } = {},
): Uint8Array {
  const holder = opts.anchor === undefined ? 'wp:inline' : 'wp:anchor';
  const drawing =
    `<w:drawing><${holder} xmlns:wp="${WP_NS}">${opts.anchor ?? ''}` +
    `<wp:extent cx="5486400" cy="2743200"/><wp:docPr id="1" name="Diagram"/>` +
    `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${DGM}">` +
    `<dgm:relIds xmlns:dgm="${DGM}" r:dm="rId100"/>` +
    `</a:graphicData></a:graphic></${holder}></w:drawing>`;
  const document =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>` +
    `<w:p><w:r>${drawing}</w:r></w:p></w:body></w:document>`;

  const node = (
    text: string,
    x: number,
    fill: string,
    turn = 0,
    label = '',
    words: typeof opts.wordsA = undefined,
  ): string =>
    `<dsp:sp><dsp:spPr>` +
    `<a:xfrm rot="${turn}"><a:off x="${x}" y="0"/><a:ext cx="2743200" cy="1371600"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `${fill}</dsp:spPr>` +
    `<dsp:txBody><a:bodyPr${words?.body ?? ''}/><a:p>${words?.paragraph ?? ''}` +
    `<a:r><a:t>${text}</a:t></a:r></a:p></dsp:txBody>${label}</dsp:sp>`;
  const drawingXml =
    `<?xml version="1.0"?>\n<dsp:drawing xmlns:dsp="${DSP}" xmlns:a="${A_NS}"><dsp:spTree>` +
    node('NodeA', 0, opts.fillA ?? srgb('4472C4'), opts.turnA, opts.labelA, opts.wordsA) +
    node('NodeB', 2743200, srgb('ED7D31')) +
    `</dsp:spTree></dsp:drawing>`;
  const rels = (inner: string): Uint8Array =>
    enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
        `<Relationships xmlns="${PKG}">${inner}</Relationships>`,
    );

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
        `</Types>`,
    ),
    '_rels/.rels': rels(
      `<Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`,
    ),
    'word/document.xml': enc.encode(document),
  };
  if (withOverride) {
    files['word/_rels/document.xml.rels'] = rels(
      `<Relationship Id="rId100" Type="${R_NS}/diagramData" Target="diagrams/data1.xml"/>`,
    );
    files['word/diagrams/data1.xml'] = enc.encode(
      `<?xml version="1.0"?>\n<dgm:dataModel xmlns:dgm="${DGM}"/>`,
    );
    files['word/diagrams/_rels/data1.xml.rels'] = rels(
      `<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="drawing1.xml"/>`,
    );
    files['word/diagrams/drawing1.xml'] = enc.encode(drawingXml);
  }
  if (opts.theme) {
    files['word/theme/theme1.xml'] = enc.encode(
      `<?xml version="1.0"?>\n<a:theme xmlns:a="${A_NS}" name="doc"><a:themeElements>` +
        `<a:clrScheme name="doc">${opts.theme}</a:clrScheme></a:themeElements></a:theme>`,
    );
  }
  return zipSync(files);
}

// The same document, but shipping the parts a diagram is MADE from — data,
// layout, colours — and no cached drawing, which is what a generator writes.
function laidOutSmartArtDocx(
  opts: {
    /** What the layout states besides: the size of its words. */
    readonly constraints?: string;
    readonly labels?: readonly [string, string];
    /** The second label's own run properties. */
    readonly ownB?: string;
  } = {},
): Uint8Array {
  const { constraints = '', labels = ['NodeA', 'NodeB'], ownB = '' } = opts;
  const document =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body><w:p><w:r>` +
    `<w:drawing><wp:inline xmlns:wp="${WP_NS}">` +
    `<wp:extent cx="5486400" cy="2743200"/><wp:docPr id="1" name="Diagram"/>` +
    `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${DGM}">` +
    `<dgm:relIds xmlns:dgm="${DGM}" r:dm="rId100"/>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing>` +
    `</w:r></w:p></w:body></w:document>`;
  const pt = (id: string, text: string, own = ''): string =>
    `<dgm:pt modelId="${id}"><dgm:t><a:p><a:r>${own}<a:t>${text}</a:t></a:r></a:p></dgm:t></dgm:pt>`;
  const data =
    `<?xml version="1.0"?>\n<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A_NS}"><dgm:ptLst>` +
    `<dgm:pt modelId="doc" type="doc"/>${pt('a', labels[0])}${pt('b', labels[1], ownB)}</dgm:ptLst>` +
    `<dgm:cxnLst>` +
    `<dgm:cxn modelId="c1" srcId="doc" destId="a" srcOrd="0"/>` +
    `<dgm:cxn modelId="c2" srcId="doc" destId="b" srcOrd="1"/>` +
    `</dgm:cxnLst></dgm:dataModel>`;
  // The Basic Block List: a row of boxes with a tenth of a box between them.
  const layout =
    `<?xml version="1.0"?>\n<dgm:layoutDef xmlns:dgm="${DGM}"><dgm:layoutNode name="top">` +
    `<dgm:alg type="snake"/><dgm:constrLst>` +
    `<dgm:constr type="w" for="ch" forName="node" refType="w"/>` +
    `<dgm:constr type="w" for="ch" forName="sibTrans" refType="w" refFor="ch" refForName="node" fact="0.1"/>` +
    `${constraints}</dgm:constrLst>` +
    `<dgm:forEach name="each" axis="ch" ptType="node">` +
    `<dgm:layoutNode name="node" styleLbl="node1"><dgm:alg type="tx"/><dgm:shape type="rect"/></dgm:layoutNode>` +
    `</dgm:forEach></dgm:layoutNode></dgm:layoutDef>`;
  const colors =
    `<?xml version="1.0"?>\n<dgm:colorsDef xmlns:dgm="${DGM}" xmlns:a="${A_NS}" uniqueId="u">` +
    `<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat">` +
    `<a:srgbClr val="AA0000"/><a:srgbClr val="00AA00"/>` +
    `</dgm:fillClrLst></dgm:styleLbl></dgm:colorsDef>`;
  const rels = (inner: string): Uint8Array =>
    enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
        `<Relationships xmlns="${PKG}">${inner}</Relationships>`,
    );
  return zipSync({
    '[Content_Types].xml': enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
        `</Types>`,
    ),
    '_rels/.rels': rels(
      `<Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`,
    ),
    'word/document.xml': enc.encode(document),
    'word/_rels/document.xml.rels': rels(
      `<Relationship Id="rId100" Type="${R_NS}/diagramData" Target="diagrams/data1.xml"/>` +
        `<Relationship Id="rId101" Type="${R_NS}/diagramLayout" Target="diagrams/layout1.xml"/>` +
        `<Relationship Id="rId102" Type="${R_NS}/diagramColors" Target="diagrams/colors1.xml"/>`,
    ),
    'word/diagrams/data1.xml': enc.encode(data),
    'word/diagrams/layout1.xml': enc.encode(layout),
    'word/diagrams/colors1.xml': enc.encode(colors),
  });
}

function shapeText(shape: { text?: { content: ReadonlyArray<unknown> } }): string {
  return (shape.text?.content ?? [])
    .flatMap((c) =>
      (c as { kind: string; paragraph?: { runs: Array<{ text: string }> } }).kind === 'paragraph'
        ? (c as { paragraph: { runs: Array<{ text: string }> } }).paragraph.runs.map((r) => r.text)
        : [],
    )
    .join('');
}

// The diagram's nodes: the members of the one block the drawing becomes.
function diagramNodes(docx: Uint8Array): ReadonlyArray<ShapeGroupChild> {
  const blocks = Ream.parse(docx).flow.body.filter((e) => e.kind === 'shape');
  expect(blocks).toHaveLength(1);
  return blocks[0]!.shape.children ?? [];
}

describe('SmartArt diagrams in docx (E-SMARTART SA2/SA3)', () => {
  it('keeps the anchor of a floating one, as fdo73227.docx has it', () => {
    const at = (from: string, offset: number): string =>
      `relativeFrom="${from}"><wp:posOffset>${String(offset)}</wp:posOffset>`;
    const anchor =
      `<wp:positionH ${at('column', 1371600)}</wp:positionH>` +
      `<wp:positionV ${at('paragraph', 4286250)}</wp:positionV><wp:wrapNone/>`;
    const [block] = Ream.parse(smartArtDocx(true, { anchor })).flow.body;
    if (block?.kind !== 'shape') throw new Error('no diagram');
    expect(block.shape.float).toMatchObject({
      posH: { relativeFrom: 'column', offsetPt: 108 },
      posV: { relativeFrom: 'paragraph', offsetPt: 337.5 },
    });
  });

  it('renders the drawing-override nodes as the members of one block', () => {
    const texts = diagramNodes(smartArtDocx()).map((c) => shapeText(c.shape));
    expect(texts).toContain('NodeA');
    expect(texts).toContain('NodeB');
  });

  it('the block reserves the drawing extent and holds each node at its offset', () => {
    const blocks = Ream.parse(smartArtDocx()).flow.body.filter((e) => e.kind === 'shape');
    // wp:extent 5486400 × 2743200 EMU = 432 × 216pt, the space an INLINE
    // diagram takes in the flow.
    expect(Math.round(blocks[0]!.shape.width)).toBe(432);
    expect(Math.round(blocks[0]!.shape.height)).toBe(216);
    const xs = (blocks[0]!.shape.children ?? [])
      .map((c) => Math.round(c.xPt))
      .sort((a, b) => a - b);
    // NodeA at 0; NodeB at 2743200 EMU = 216pt inside the diagram's box.
    expect(xs).toEqual([0, 216]);
  });

  it('sets a node outlined 6 pt with its insets from the box edge, not the outline', () => {
    // A Word text box measures its insets from its outline's inner edge; a
    // diagram's label is set by the drawing engine, and NodeA keeps 7.2 pt from
    // its edge as NodeB does.
    const ln = `<a:ln w="76200">${srgb('000000')}</a:ln>`;
    const flow = Ream.parse(smartArtDocx(true, { fillA: srgb('4472C4') + ln })).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    const at = (word: string): number => {
      const items = laid.pages[0]!.commands as unknown as ReadonlyArray<{
        readonly type: string;
        readonly originX?: number;
        readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
      }>;
      const line = items.find(
        (c) =>
          c.type === 'line' &&
          (c.line?.tokens ?? []).some((tok) => tok.kind === 'text' && tok.text === word),
      );
      return line!.originX!;
    };
    expect(at('NodeB') - at('NodeA')).toBeCloseTo(216, 1);
  });

  it('leaves the space before the first paragraph and after the last out of a label', () => {
    // LibreOffice, as PowerPoint does in a deck. A producer states 35 % of a line
    // after every label, and one centred stood that much too high.
    const spaced =
      '<a:pPr><a:spcBef><a:spcPts val="3000"/></a:spcBef><a:spcAft><a:spcPts val="2000"/></a:spcAft></a:pPr>';
    const baseline = (anchor: string, paragraph: string, typesetBy: 'word' | 'libreoffice') => {
      const wordsA = { body: ` anchor="${anchor}"`, paragraph };
      const flow = Ream.parse(smartArtDocx(true, { wordsA })).flow;
      const { pages } = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        ...(typesetBy === 'libreoffice' ? { layoutProfile: 'libreoffice' as const } : {}),
      });
      return pages[0]!.commands.flatMap((c) =>
        c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === 'NodeA')
          ? [c.baselineY]
          : [],
      )[0]!;
    };
    for (const by of ['word', 'libreoffice'] as const) {
      for (const anchor of ['t', 'ctr', 'b']) {
        expect(baseline(anchor, spaced, by)).toBeCloseTo(baseline(anchor, '', by), 3);
      }
      expect(baseline('b', '', by)).toBeGreaterThan(baseline('ctr', '', by) + 20);
    }
  });

  it('adds up the spaces between two paragraphs of a label, under LibreOffice takes the larger', () => {
    // Word for Mac (our probe dgc15, case u) and LibreOffice on the same file.
    const between = (pPr: string, more: Partial<StyledRenderOptions>): number => {
      const paragraph = `${pPr}<a:r><a:t>Over</a:t></a:r></a:p><a:p>${pPr}`;
      const flow = Ream.parse(smartArtDocx(true, { wordsA: { body: '', paragraph } })).flow;
      const { pages } = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(flow),
        ...more,
      });
      const at = (word: string): number =>
        pages[0]!.commands.flatMap((c) =>
          c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === word)
            ? [c.baselineY]
            : [],
        )[0]!;
      return at('NodeA') - at('Over');
    };
    const spaced =
      '<a:pPr><a:spcBef><a:spcPts val="3000"/></a:spcBef><a:spcAft><a:spcPts val="2000"/></a:spcAft></a:pPr>';
    const opened = (more: Partial<StyledRenderOptions>): number =>
      between(spaced, more) - between('', more);
    expect(opened({})).toBeCloseTo(50, 3);
    expect(opened({ layoutProfile: 'word' })).toBeCloseTo(50, 3);
    expect(opened({ layoutProfile: 'libreoffice' })).toBeCloseTo(30, 3);
  });

  it('sets a label in the frame the diagram gives it, turned as that frame is', () => {
    // A ring of a target list is 216 x 108 pt here, and its words stand in the
    // 24 pt band at its top that the ring inside it leaves free.
    const labelled = (turnA: number, turn: string) =>
      diagramNodes(
        smartArtDocx(true, {
          turnA,
          labelA:
            `<dsp:txXfrm${turn}><a:off x="457200" y="76200"/>` +
            `<a:ext cx="1828800" cy="304800"/></dsp:txXfrm>`,
        }),
      ).filter((c) => c.xPt < 200);
    const box = (c: ShapeGroupChild) =>
      [c.xPt, c.yPt, c.shape.width, c.shape.height].map(Math.round);
    const [ring, label] = labelled(0, '');
    expect(shapeText(ring!.shape)).toBe('');
    expect(box(ring!)).toEqual([0, 0, 216, 108]);
    expect(shapeText(label!.shape)).toBe('NodeA');
    expect(box(label!)).toEqual([36, 6, 144, 24]);
    expect(label!.shape.transform).toBeUndefined();
    // The frame's turn is counted from the shape's: one undoes the other here,
    // and a frame turned in a level shape stands its words on end.
    expect(labelled(5400000, ' rot="-5400000"')[1]!.shape.transform).toBeUndefined();
    expect(labelled(0, ' rot="16200000"')[1]!.shape.transform?.rotation60k).toBe(16200000);
  });

  it('keeps a label that fills its shape on the shape', () => {
    const labelA = `<dsp:txXfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1371600"/></dsp:txXfrm>`;
    expect(diagramNodes(smartArtDocx(true, { labelA })).map((c) => shapeText(c.shape))).toEqual([
      'NodeA',
      'NodeB',
    ]);
  });

  it('resolves a node scheme-colour fill through the document theme (SA3)', () => {
    // NodeA fills with accent1; the document theme maps accent1 → FF8800. The
    // shared ColorResolver that styles ordinary drawings styles diagrams too.
    const docx = smartArtDocx(true, {
      fillA: SCHEME_ACCENT1,
      theme: `<a:accent1><a:srgbClr val="FF8800"/></a:accent1>`,
    });
    const nodeA = diagramNodes(docx).find((c) => shapeText(c.shape) === 'NodeA');
    expect(nodeA?.shape.fill.colorHex).toBe('FF8800'); // the theme accent1, not the default 4472C4
  });

  it('flows the diagram nodes through to PDF and HTML (SA3 demo)', async () => {
    const docx = smartArtDocx();
    const html = new TextDecoder().decode(await Ream.parse(docx).convert('html'));
    expect(html).toContain('NodeA');
    expect(html).toContain('NodeB');

    const file = PdfFile.parse(await Ream.parse(docx).convert('pdf', { fonts: FONTS }));
    const text = extractPageText(file, file.pages()[0]!)
      .map((r) => r.text)
      .join('')
      .replace(/\s/g, '');
    expect(text).toContain('NodeA');
    expect(text).toContain('NodeB');
  });

  it('keeps the paragraph and records a loss when nothing at all ships (SA3)', () => {
    const doc = Ream.parse(smartArtDocx(false));
    expect(doc.flow.body.filter((e) => e.kind === 'shape')).toHaveLength(0);
    // SA3: the dropped diagram is reported, not silently swallowed.
    const loss = doc.losses.find((l) => l.feature === 'shapes.smartArt');
    expect(loss?.severity).toBe('dropped');
  });

  // §21.4.3 — the same engine the slides use. A generator writes data, layout,
  // colours and style and leaves the picture to the reader; before this the
  // document reader asked only for a cached drawing and reported a loss.
  it('runs the layout when the file ships the parts but no drawing', () => {
    const docx = laidOutSmartArtDocx();
    const doc = Ream.parse(docx);
    expect(doc.losses.find((l) => l.feature === 'shapes.smartArt')).toBeUndefined();
    const nodes = diagramNodes(docx);
    expect(nodes.map((c) => shapeText(c.shape))).toEqual(['NodeA', 'NodeB']);
    // Laid out in the frame the drawing states (5486400 × 2743200 EMU = 432 ×
    // 216pt): two boxes across with a tenth of a box between them.
    const w = 432 / 2.1;
    expect(nodes[0]?.shape.width).toBeCloseTo(w, 1);
    expect(nodes[1]?.xPt).toBeCloseTo(w * 1.1, 1);
    // ...and each box takes its place in the colour part's run.
    expect(nodes[0]?.shape.fill.colorHex).toBe('AA0000');
    expect(nodes[1]?.shape.fill.colorHex).toBe('00AA00');
  });
});

// `op="equ"` on the size a layout states: the words of all its boxes are as large as the
// smallest of them has to be, as PowerPoint's own pictures of smartart-background.pptx show.
describe('the size the boxes of a diagram share', () => {
  const size = (op: string): string =>
    `<dgm:constr type="primFontSz" for="ch" forName="node"${op} val="65"/>`;
  const LABELS = ['be', 'Background of it'] as const;
  const EQUAL = ' op="equ"';

  const drawn = (docx: Uint8Array, layoutProfile?: 'libreoffice'): Array<number> => {
    const { flow } = Ream.parse(docx);
    const { pages } = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes(FONTS),
      ...(layoutProfile ? { layoutProfile } : {}),
    });
    const sizes = pages[0]!.commands.flatMap((c) =>
      c.type === 'line' ? c.line.tokens.flatMap((tok) => (tok.kind === 'text' ? [tok] : [])) : [],
    );
    return LABELS.map((label) => {
      const word = sizes.find((tok) => label.startsWith(tok.text));
      return word!.resolvedRun.fontSizePt;
    });
  };
  const written = async (docx: Uint8Array): Promise<Array<string>> => {
    const parts = unzipSync(await Ream.parse(docx).convert('docx'));
    const xml = new TextDecoder().decode(parts['word/document.xml']);
    // Those of the words: a paragraph's mark has a size of its own.
    const runs = xml.matchAll(/<w:r><w:rPr>(?:(?!<\/w:rPr>).)*<w:sz w:val="(\d+)"/gu);
    return [...new Set([...runs].map((m) => m[1]!))];
  };

  it('is the size of the smallest', () => {
    const docx = laidOutSmartArtDocx({ constraints: size(EQUAL), labels: LABELS });
    for (const profile of [undefined, 'libreoffice'] as const) {
      const [short, long] = drawn(docx, profile);
      expect(short).toBe(long);
      expect(short).toBeLessThan(60);
    }
  });

  it('is each its own where the layout does not ask for one', () => {
    const [short, long] = drawn(laidOutSmartArtDocx({ constraints: size(''), labels: LABELS }));
    expect(short).toBe(65);
    expect(long).toBeLessThan(60);
  });

  it('is not that of a box whose words the author sized', () => {
    const ownB = '<a:rPr sz="6000"/>';
    const docx = laidOutSmartArtDocx({ constraints: size(EQUAL), labels: LABELS, ownB });
    expect(drawn(docx)[0]).toBe(65);
  });

  it('is written to a .docx as one size', async () => {
    const equal = laidOutSmartArtDocx({ constraints: size(EQUAL), labels: LABELS });
    expect(await written(equal)).toHaveLength(1);
    const apart = laidOutSmartArtDocx({ constraints: size(''), labels: LABELS });
    expect(await written(apart)).toHaveLength(2);
  });
});
