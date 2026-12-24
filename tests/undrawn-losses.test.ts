import { describe, expect, it } from 'vitest';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import { Ream } from '@/core/converter/ream';

// What a slide asks for that is not drawn is a loss, told once a deck; what
// changes nothing on the page is none.

const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
const SWEEP =
  '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
  '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
const HATCH =
  '<a:pattFill prst="dkUpDiag"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>' +
  '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>';
const LINE = `<a:ln w="25400">${RED}</a:ln>`;
const effects = (inner: string): string => `<a:effectLst>${inner}</a:effectLst>`;
const glow = (rad: number, alpha = 100000): string =>
  `<a:glow rad="${rad}"><a:srgbClr val="FF0000"><a:alpha val="${alpha}"/></a:srgbClr></a:glow>`;
const box = (x: number): string =>
  `<a:xfrm><a:off x="${x}" y="914400"/><a:ext cx="3000000" cy="1500000"/></a:xfrm>`;

interface ShapeParts {
  readonly spPr?: string;
  readonly body?: string;
  readonly bodyIn?: string;
  readonly pPr?: string;
  readonly runs?: string;
}
const run = (inner = '', attrs = '', text = 'words'): string =>
  `<a:r><a:rPr lang="en-US" ${attrs}>${inner}</a:rPr><a:t>${text}</a:t></a:r>`;
const shape = ({ spPr = '', body = '', bodyIn = '', pPr = '', runs = run() }: ShapeParts): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="5" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${box(914400)}` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</p:spPr>` +
  `<p:txBody><a:bodyPr ${body}>${bodyIn}</a:bodyPr><a:lstStyle/><a:p>${pPr}${runs}</a:p></p:txBody></p:sp>`;
const picture = (blip = '', spPr = '', crop = '', at = 'r:embed="rId7"'): string =>
  '<p:pic><p:nvPicPr><p:cNvPr id="6" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill><a:blip ${at}>${blip}</a:blip>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr>${box(914400)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</p:spPr></p:pic>`;
const frame = (uri: string, inner: string): string =>
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="T"/><p:cNvGraphicFramePr/><p:nvPr/>' +
  '</p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4000000" cy="1000000"/></p:xfrm>' +
  `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`;
const table = (tcPr: string, tblPr = '', attrs = '', text = 'words'): string =>
  frame(
    'http://schemas.openxmlformats.org/drawingml/2006/table',
    `<a:tbl><a:tblPr>${tblPr}</a:tblPr><a:tblGrid><a:gridCol w="4000000"/></a:tblGrid><a:tr h="500000">` +
      `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run('', '', text)}</a:p></a:txBody>` +
      `<a:tcPr ${attrs}>${tcPr}</a:tcPr></a:tc>` +
      '</a:tr></a:tbl>',
  );
const groupWith = (effect: string): string =>
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>' +
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="9000000" cy="6000000"/><a:chOff x="0" y="0"/>' +
  `<a:chExt cx="9000000" cy="6000000"/></a:xfrm>${effects(effect)}</p:grpSpPr>${shape({})}</p:grpSp>`;

const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
function lossesOf(slides: ReadonlyArray<string>): ReadonlyArray<string> {
  const deck = buildPptx([...slides], {
    media: { 'ppt/media/image1.png': buildTinyPng(4, 4, [200, 60, 60, 255]) },
    slideRels: slides.map(
      () => `<Relationship Id="rId7" Target="../media/image1.png" Type="${IMAGE}"/>`,
    ),
  });
  return Ream.parse(deck).losses.map(
    ({ severity, detail, where }) => `${severity}: ${detail}${where ? ` (${where})` : ''}`,
  );
}

describe('what a slide asks for and does not get', () => {
  it.each([
    ['a glow of a group', groupWith(glow(101600)), 'dropped: the glow of a group of shapes'],
    [
      'a shadow of a group',
      groupWith('<a:outerShdw dist="38100"><a:srgbClr val="000000"/></a:outerShdw>'),
      'dropped: the shadow of a group of shapes',
    ],
    [
      'a glow round its words',
      shape({ runs: run(effects(glow(101600))) }),
      'dropped: the glow of a shape’s words',
    ],
    [
      'letters one under another',
      shape({ body: 'vert="wordArtVert"' }),
      'degraded: letters that stand one under another are set in turned lines',
    ],
    [
      'East Asian letters in lines that run down',
      shape({ body: 'vert="eaVert"', runs: run('', '', '縦書き') }),
      'degraded: East Asian letters upright in vertical lines lie on their side',
    ],
    [
      'the same in a table',
      table('', '', 'vert="eaVert"', '縦書き'),
      'degraded: East Asian letters upright in vertical lines lie on their side',
    ],
    [
      'words seen from the side',
      shape({
        bodyIn:
          '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>',
      }),
      'dropped: the 3-D camera of a shape’s words',
    ],
    [
      'letters centred on their line',
      shape({ pPr: '<a:pPr fontAlgn="ctr"/>', runs: run('', 'sz="1200"') + run('', 'sz="4000"') }),
      'degraded: letters of several sizes in a line stand on its baseline',
    ],
    [
      'a chart of a newer kind',
      frame('http://schemas.microsoft.com/office/drawing/2014/chartex', ''),
      'dropped: a graphic of a kind that is not drawn: http://schemas.microsoft.com/office/drawing/2014/chartex',
    ],
    [
      'a picture it only links to',
      picture('', '', '', 'r:link="rId9"'),
      'dropped: a picture the file links to and does not hold',
    ],
    [
      'a picture in another hue',
      picture('<a:hsl hue="7200000"/>'),
      'degraded: a picture is drawn without another hue',
    ],
    [
      'a glow round a picture',
      picture('', effects(glow(101600))),
      'dropped: the glow of a picture',
    ],
    [
      'a cell filled with a hatch',
      table(HATCH),
      'degraded: a hatch in a table’s cell is drawn as the tint it comes to',
    ],
    [
      'a cell filled with a picture',
      table('<a:blipFill><a:blip r:embed="rId9"/></a:blipFill>'),
      'dropped: a picture a table’s cell is filled with',
    ],
    [
      'a line across a cell',
      table(`<a:lnTlToBr w="12700">${RED}</a:lnTlToBr>`),
      'dropped: a line across a table’s cell from corner to corner',
    ],
    [
      'a shadow under a table',
      table('', effects('<a:outerShdw dist="38100"><a:srgbClr val="000000"/></a:outerShdw>')),
      'dropped: the shadow of a table',
    ],
  ])('%s', (_what, slide, loss) => {
    expect(lossesOf([slide])).toContain(`${loss} (slide 1)`);
  });

  it.each([
    ['a hatch', shape({ spPr: HATCH }), 'a hatch in a shape is drawn as the tint it comes to'],
    [
      'a broken line of two',
      shape({ spPr: `<a:ln w="50800" cmpd="dbl">${RED}<a:prstDash val="dash"/></a:ln>` }),
      'a broken line of several side by side is drawn as one',
    ],
    [
      'a line that is a sweep',
      shape({ spPr: `<a:ln w="50800">${SWEEP}</a:ln>` }),
      'a line painted with a gradient is drawn in one colour',
    ],
  ])('%s, of a shape', (_what, slide, loss) => {
    expect(lossesOf([slide])).toContain(`degraded: ${loss}`);
  });

  const FADING = SWEEP.replace('"0000FF"/>', '"0000FF"><a:alpha val="0"/></a:srgbClr>');
  const DOUBLE = `<a:ln w="50800" cmpd="dbl">${RED}</a:ln>`;
  it.each([
    ['a hatch', run(HATCH), 'letters filled with a hatch or a picture are drawn in one colour'],
    ['a sweep that fades', run(FADING), 'letters that fade out are as see-through all over'],
    [
      'a line that is a sweep',
      run(`<a:ln>${SWEEP}</a:ln>`),
      'a line round letters in more than one colour is drawn in one',
    ],
    ['a line of two', run(DOUBLE), 'a line of several round letters is drawn as one'],
    [
      'an underline of its own colour and width',
      run(`<a:uLn w="50800">${RED}</a:uLn>`, 'u="sng"'),
      'a line of its own under words is drawn as an underline is',
    ],
  ])('%s, of letters', (_what, runs, loss) => {
    expect(lossesOf([shape({ runs })])).toEqual([`degraded: ${loss} (slide 1)`]);
  });

  it('tells of nothing where the letters do lie on their side, or are stacked as asked', () => {
    const shapes =
      shape({ body: 'vert="eaVert"' }) + shape({ body: 'vert="vert"', runs: run('', '', '縦') });
    expect(lossesOf([shapes])).toEqual([]);
    expect(lossesOf([table('', '', 'vert="wordArtVert"', '縦')])).toEqual([]);
  });

  it('draws a line that is a sweep in the colour it comes to', () => {
    const { flow } = Ream.parse(buildPptx([shape({ spPr: `<a:ln w="50800">${SWEEP}</a:ln>` })]));
    const drawn = flow.body.flatMap((e) => (e.kind === 'shape' ? [e.shape.line?.colorHex] : []));
    expect(drawn).toEqual(['800080']);
  });

  it('draws a sweep between two colours no more than they are seen', () => {
    const stop = (at: number, hex: string, alpha: number) =>
      `<a:gs pos="${at}"><a:srgbClr val="${hex}"><a:alpha val="${alpha}"/></a:srgbClr></a:gs>`;
    const line = (first: number, last: number) =>
      shape({
        spPr:
          `<a:ln w="50800"><a:gradFill><a:gsLst>${stop(0, 'FF0000', first)}` +
          `${stop(100000, '0000FF', last)}</a:gsLst><a:lin ang="0"/></a:gradFill></a:ln>`,
      });
    const lineOf = (slide: string) =>
      Ream.parse(buildPptx([slide])).flow.body.flatMap((e) =>
        e.kind === 'shape' ? [e.shape.line] : [],
      )[0];
    const fading = lineOf(line(100000, 0));
    expect(fading?.colorHex).toBe('FF0000');
    expect(fading?.alpha).toBeCloseTo(0.5, 2);
    expect(lineOf(line(0, 0))?.alpha).toBe(0);
    expect(lossesOf([line(0, 0)])).toEqual([]);
  });

  it('is told once, of the first slide that asks', () => {
    const glowing = shape({ runs: run(effects(glow(101600))) });
    const told = lossesOf([shape({}), glowing, glowing + glowing]);
    expect(told).toEqual(['dropped: the glow of a shape’s words (slide 2)']);
  });

  it.each([
    [
      'a glow and a soft edge of no size',
      shape({ spPr: RED + effects(`${glow(0)}<a:softEdge rad="0"/>`) }),
    ],
    ['a glow in a clear colour', shape({ spPr: RED + effects(glow(101600, 0)) })],
    ['a glow of words that are blank', shape({ runs: run(effects(glow(101600)), '', ' ') })],
    ['no effect over those it would inherit', shape({ runs: run('<a:effectLst/>') })],
    ['letters of one size, centred on their line', shape({ pPr: '<a:pPr fontAlgn="ctr"/>' })],
    ['letters in a sweep of colours', shape({ runs: run(SWEEP) })],
    [
      'letters with a line round and through them',
      shape({ runs: run(LINE, 'strike="sngStrike"') }),
    ],
    ['letters with no fill but a line', shape({ runs: run(`${LINE}<a:noFill/>`) })],
    ['a picture no brighter than it is', picture('<a:lum/>')],
    ['a plain picture, shape and table', picture() + shape({ spPr: RED }) + table(RED)],
  ])('nothing for %s', (_what, slide) => {
    expect(lossesOf([slide])).toEqual([]);
  });
});
