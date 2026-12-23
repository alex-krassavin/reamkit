// A formula in the text of a drawing ([MS-ODRAWXML] `a14:m`): on a slide, on a sheet and in a
// SmartArt node, read as a document's is and set in what the text around it says.

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { BodyElement, Paragraph, Run, ShapeBlock } from '@/core/document-model';
import type { MathToken } from '@/layout/page-doc';
import { mathText } from '@/core/document-model/math-text';
import { DEFAULT_THEME_PALETTE, makeColorResolver } from '@/core/drawingml/colors';
import { DiagramData } from '@/core/drawingml/diagram/data-model';
import { diagramDrawingXml } from '@/core/drawingml/diagram/to-drawing';
import { parseSheetShapes } from '@/excel/sheet-shape-parser';
import { parseWorksheet } from '@/excel/worksheet-parser';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/index';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { parseXml } from '@/core/opc/part-xml';
import { readPptx } from '@/pptx/pptx-reader';

const ROBOTO = new Uint8Array(
  readFileSync(new URL('./fixtures/fonts/Roboto-Regular.ttf', import.meta.url)),
);
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const A14 = 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"';
const mr = (text: string, rPr = '') => `<m:r>${rPr}<m:t>${text}</m:t></m:r>`;
const inline = (inside: string) => `<a14:m ${A14}><m:oMath ${M}>${inside}</m:oMath></a14:m>`;
const own = (inside: string, side?: string) =>
  `<a14:m ${A14}><m:oMathPara ${M}>` +
  (side === undefined ? '' : `<m:oMathParaPr><m:jc m:val="${side}"/></m:oMathParaPr>`) +
  `<m:oMath>${inside}</m:oMath></m:oMathPara></a14:m>`;
const text = (words: string) => `<a:r><a:rPr sz="2000"/><a:t>${words}</a:t></a:r>`;
const SQUARE = `<m:sSup><m:e>${mr('r')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup>`;

const box = (paragraphs: string, body = '<a:bodyPr/>') =>
  '<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="1828800"/></a:xfrm></p:spPr>' +
  `<p:txBody>${body}${paragraphs}</p:txBody></p:sp>`;

const paragraphsOf = (content: ReadonlyArray<BodyElement>): Array<Paragraph> =>
  content.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
const inShape = (shape: ShapeBlock | undefined): Array<Paragraph> =>
  paragraphsOf(shape?.text?.content ?? []);
const onSlide = (deck: Uint8Array): Array<Paragraph> =>
  readPptx(deck).doc.body.flatMap((el) => (el.kind === 'shape' ? inShape(el.shape) : []));
const inBox = (paragraphs: string, body?: string): Array<Paragraph> =>
  onSlide(buildPptx([box(paragraphs, body)]));
const words = (runs: ReadonlyArray<Run>): Array<string> =>
  runs.map((run) => (run.math ? `[${mathText(run.math)}]` : run.text));

describe('a formula in the text of a slide', () => {
  it('is read in its place among the runs', () => {
    const [p] = inBox(`<a:p>${text('so ')}${inline(mr('A=π') + SQUARE)}${text(' holds')}</a:p>`);
    expect(words(p!.runs)).toEqual(['so ', '[A=πr2]', ' holds']);
    expect(p!.runs[1]!.math).toMatchObject({ type: 'row', children: [{ type: 'run' }, {}] });
  });

  it('takes the size and the colour its runs state, and else what the text has', () => {
    const stated =
      '<a:rPr sz="6000"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>' +
      '<a:latin typeface="Cambria Math"/></a:rPr>';
    const deck = buildPptx(
      [box(`<a:p>${inline(mr('x', stated))}</a:p><a:p>${inline(mr('x'))}</a:p>`)],
      {
        layoutMaster: {},
        defaultTextStyle:
          '<a:lvl1pPr><a:defRPr sz="3200"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill>' +
          '<a:latin typeface="Georgia"/></a:defRPr></a:lvl1pPr>',
      },
    );
    const [a, b] = onSlide(deck);
    expect(a!.runs[0]!.properties).toMatchObject({
      fontSizePt: 60,
      colorHex: 'FF0000',
      fontFamily: { ascii: 'Cambria Math' },
    });
    expect(b!.runs[0]!.properties).toMatchObject({
      fontSizePt: 32,
      colorHex: '00B050',
      fontFamily: { ascii: 'Cambria Math' },
    });
  });

  it('shrinks with the text of its box', () => {
    const [p] = inBox(
      `<a:p>${inline(mr('x', '<a:rPr sz="4000"/>'))}</a:p>`,
      '<a:bodyPr><a:normAutofit fontScale="50000"/></a:bodyPr>',
    );
    expect(p!.runs[0]!.properties.fontSizePt).toBe(20);
  });

  it('on a line of its own stands where it says, unless the paragraph does', () => {
    const sideOf = (formula: string, pPr = '') =>
      inBox(`<a:p>${pPr}${formula}</a:p>`)[0]!.properties.alignment;
    expect(sideOf(own(mr('x')))).toBe('center');
    expect(sideOf(own(mr('x'), 'right'))).toBe('right');
    expect(sideOf(own(mr('x'), 'centerGroup'), '<a:pPr algn="r"/>')).toBe('right');
    expect(sideOf(inline(mr('x')))).not.toBe('center');
    expect(inBox(`<a:p>${own(mr('x'), 'left')}</a:p>`)[0]!.runs[0]!.mathPara).toBe('left');
  });

  it('stands at the left of its text where the later lines have no room for their inch', () => {
    const big = '<a:rPr sz="6000"/>';
    const linesIn = (textPt: number): ReadonlyArray<MathToken> => {
      // The box is 360pt wide.
      const body = `<a:bodyPr lIns="${(360 - textPt) * 12700}" rIns="0"/>`;
      const { doc } = readPptx(buildPptx([box(`<a:p>${own(mr('A=πr+B', big))}</a:p>`, body)]));
      const { pages } = layoutStyledDocument(doc.body, {
        ...flowRenderOptions(doc),
        registry: FontRegistry.fromBytes({ regular: ROBOTO }),
      });
      return pages.flatMap(({ commands }) =>
        commands.flatMap((cmd) =>
          cmd.type === 'line'
            ? cmd.line.tokens.flatMap((tok) => (tok.kind === 'math' ? [tok] : []))
            : [],
        ),
      );
    };
    const startsOf = (lines: ReadonlyArray<MathToken>): Array<number> =>
      lines.map(({ items: [first] }) => (first?.kind === 'glyph' ? Math.round(first.x) : NaN));
    const narrow = linesIn(130);
    expect(startsOf(narrow)).toEqual([0, 0, 0]);
    for (const { widthPt } of narrow) expect(widthPt).toBeCloseTo(130);
    const wide = linesIn(170);
    expect(startsOf(wide)).toEqual([0, 72]);
    for (const { widthPt } of wide) expect(widthPt).toBeLessThan(170);
  });

  it('keeps a line break that follows it', () => {
    const [p] = inBox(`<a:p>${inline(mr('x'))}<a:br/>${text('next')}</a:p>`);
    expect(words(p!.runs)).toEqual(['[x]', '\n', 'next']);
  });

  it('is not told as lost', () => {
    const { losses } = Ream.parse(buildPptx([box(`<a:p>${inline(SQUARE)}</a:p>`)]));
    expect(losses).toEqual([]);
  });

  it('gives way to the picture PowerPoint keeps of it', () => {
    const offered =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      `<mc:Choice Requires="a14">${box(`<a:p>${inline(SQUARE)}</a:p>`)}</mc:Choice>` +
      `<mc:Fallback>${box(`<a:p>${text(' ')}</a:p>`)}</mc:Fallback></mc:AlternateContent>`;
    const deck = buildPptx([offered]);
    expect(onSlide(deck).flatMap((p) => words(p.runs))).toEqual([' ']);
    expect(readPptx(deck).losses).toEqual([]);
  });
});

describe('a formula in the text of a shape on a sheet', () => {
  it('is read', () => {
    const drawing =
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor>' +
      '<xdr:pos x="0" y="0"/><xdr:ext cx="1828800" cy="914400"/><xdr:sp><xdr:nvSpPr>' +
      '<xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/>' +
      '<a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
      `<xdr:txBody><a:bodyPr/><a:p>${inline(SQUARE)}</a:p></xdr:txBody></xdr:sp><xdr:clientData/>` +
      '</xdr:absoluteAnchor></xdr:wsDr>';
    const shapes = parseSheetShapes(
      new TextEncoder().encode(drawing),
      parseWorksheet(new TextEncoder().encode('<worksheet><sheetData/></worksheet>')),
      makeColorResolver(DEFAULT_THEME_PALETTE),
    );
    expect(inShape(shapes[0]?.shape).flatMap((p) => words(p.runs))).toEqual(['[r2]']);
  });
});

describe('a formula in a SmartArt node', () => {
  const node =
    '<dgm:pt modelId="1"><dgm:t><a:bodyPr/><a:p>' +
    `${text('so ')}${inline(
      `<m:sSup><m:sSupPr><m:ctrlPr><a:rPr sz="900"/></m:ctrlPr></m:sSupPr><m:e>${mr('r&lt;')}</m:e>` +
        `<m:sup>${mr('2', '<m:rPr><m:sty m:val="p"/></m:rPr><a:rPr sz="4400" i="1"/>')}</m:sup></m:sSup>`,
    )}</a:p></dgm:t></dgm:pt>`;
  const [data] = parseXml(
    new TextEncoder().encode(
      '<dgm:dataModel xmlns:dgm="d" xmlns:a="a"><dgm:ptLst><dgm:pt modelId="0" type="doc"/>' +
        `${node}</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="2" srcId="0" destId="1" srcOrd="0"/>` +
        '</dgm:cxnLst></dgm:dataModel>',
    ),
  );
  const model = new DiagramData([data!]);
  const point = model.children('0', 'node')[0]!;

  it('counts among its words', () => {
    expect(DiagramData.textOf(point)).toBe('so r<2');
  });

  it('is in the drawing we lay out, in the size and colour of the node', () => {
    const xml = diagramDrawingXml(
      [{ point, shapeType: 'rect', index: 0, x: 0, y: 0, cx: 100, cy: 100, fontSizePt: 30 }],
      { cx: 100, cy: 100 },
    );
    const at = xml.indexOf('<a14:m>');
    expect(xml.slice(at, xml.indexOf('</a14:m>', at) + 8)).toBe(
      '<a14:m><m:oMath><m:sSup><m:sSupPr></m:sSupPr>' +
        '<m:e><m:r><a:rPr lang="en-US" sz="3000"/><m:t>r&lt;</m:t></m:r></m:e>' +
        '<m:sup><m:r><m:rPr><m:sty m:val="p"></m:sty></m:rPr><a:rPr lang="en-US" sz="4400" i="1"/>' +
        '<m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></a14:m>',
    );
    expect(() => parseXml(new TextEncoder().encode(xml))).not.toThrow();
  });
});
