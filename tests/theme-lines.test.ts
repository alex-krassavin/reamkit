import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { ShapeFill, ShapeLine } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { lineOver } from '@/core/drawingml/theme-line';

// §20.1.4.1.21 `a:lnStyleLst` — of a line a shape's style names (§20.1.4.2.19 `a:lnRef`)
// not only the width counts, but how its ends are cut and how many lines there are.

const line = (attrs: string, dash = '<a:prstDash val="solid"/>'): string =>
  `<a:ln ${attrs}><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>${dash}</a:ln>`;
const PLACED = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const sweep = (way: string): string =>
  '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>' +
  `<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst>${way}</a:gradFill>`;
const LINES =
  `<a:fillStyleLst>${PLACED}${sweep('<a:lin ang="5400000" scaled="1"/>')}` +
  `${sweep('<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>')}</a:fillStyleLst>` +
  '<a:lnStyleLst>' +
  line('w="19050" cap="rnd" cmpd="sng" algn="ctr"') +
  line('w="55000" cap="flat" cmpd="thickThin" algn="ctr"') +
  line('w="63500"') +
  line('w="12700"', '<a:prstDash val="sysDash"/>') +
  line('w="12700"', '<a:custDash><a:ds d="300000" sp="100000"/></a:custDash>') +
  '</a:lnStyleLst>';

/** A line across the slide, in a line of the theme. */
const connector = (idx: number, ln = ''): string =>
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="L"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>' +
  '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="0"/></a:xfrm>' +
  `<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${ln}</p:spPr>` +
  `<p:style><a:lnRef idx="${String(idx)}"><a:srgbClr val="112233"/></a:lnRef><a:fillRef idx="0"/>` +
  '<a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style></p:cxnSp>';
const deck = (...shapes: ReadonlyArray<string>): Uint8Array =>
  buildPptx([shapes.join('')], { layoutMaster: { theme: '', themeFmt: LINES } });
const linesOf = (bytes: Uint8Array): Array<ShapeLine | undefined> =>
  Ream.parse(bytes).flow.body.flatMap((el) => (el.kind === 'shape' ? [el.shape.line] : []));

describe('a line of the theme', () => {
  it('has the ends and the lines the theme gives it', () => {
    const [round, several, plain] = linesOf(deck(connector(1), connector(2), connector(3)));
    expect(round).toEqual({ fill: 'solid', colorHex: '112233', width: 1.5, cap: 'round' });
    expect(several).toMatchObject({ compound: 'thickThin' });
    expect(several!.width).toBeCloseTo(55000 / 12700, 6);
    expect(plain).toEqual({ fill: 'solid', colorHex: '112233', width: 5 });
  });

  it('keeps what the shape states itself', () => {
    const [flat, one, wide] = linesOf(
      deck(
        connector(1, '<a:ln cap="flat"/>'),
        connector(2, '<a:ln cmpd="sng"/>'),
        connector(1, '<a:ln w="38100"/>'),
      ),
    );
    expect(flat).toMatchObject({ width: 1.5, cap: 'flat' });
    expect(one).toMatchObject({ compound: 'sng' });
    expect(wide).toMatchObject({ width: 3, cap: 'round' });
  });

  it('has the dashes the theme gives it, unless the shape states its own', () => {
    const solid = '<a:ln><a:prstDash val="solid"/></a:ln>';
    const [dashed, own, plain, over, wide] = linesOf(
      deck(
        connector(4),
        connector(5),
        connector(4, solid),
        connector(5, solid),
        connector(
          4,
          '<a:ln w="38100"><a:custDash><a:ds d="100000" sp="200000"/></a:custDash></a:ln>',
        ),
      ),
    );
    expect(dashed).toMatchObject({ dash: 'sysDash' });
    expect(own).toMatchObject({ customDash: [3, 1] });
    expect(plain).toMatchObject({ dash: 'solid' });
    expect(over).toEqual({ fill: 'solid', colorHex: '112233', width: 1, dash: 'solid' });
    expect(wide).toEqual({ fill: 'solid', colorHex: '112233', width: 3, customDash: [1, 2] });
  });

  it('is none at index 0', () => {
    expect(linesOf(deck(connector(0), connector(3)))).toHaveLength(1);
    const lineOnSheet = (idx: number, ln = ''): ShapeLine | undefined => {
      const shape =
        '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>' +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln}</xdr:spPr><xdr:style><a:lnRef idx="${idx}">` +
        '<a:srgbClr val="112233"/></a:lnRef><a:fillRef idx="1"><a:srgbClr val="445566"/></a:fillRef>' +
        '<a:effectRef idx="0"/><a:fontRef idx="minor"/></xdr:style></xdr:sp>';
      const { flow } = Ream.parse(buildXlsx({ rows: [['a']], sheetShape: { rawShapeXml: shape } }));
      const el = sheetDrawings(flow.body).find((block) => block.kind === 'shape');
      if (el?.kind !== 'shape') throw new Error('no shape');
      return el.shape.line;
    };
    expect(lineOnSheet(0)).toBeUndefined();
    expect(lineOnSheet(1)).toMatchObject({ colorHex: '112233' });
    const stated = '<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
    expect(lineOnSheet(0, stated)).toEqual({ colorHex: 'FF0000', width: 2 });
  });

  it('is drawn so', async () => {
    const page = strFromU8(await Ream.parse(deck(connector(1))).convert('html'));
    expect(page).toContain('stroke-linecap="round"');
    expect(strFromU8(await Ream.parse(deck(connector(3))).convert('html'))).not.toContain(
      'stroke-linecap',
    );
  });

  it('is written to Word so', async () => {
    const docx = unzipSync(await Ream.parse(deck(connector(1))).convert('docx'));
    expect(strFromU8(docx['word/document.xml']!)).toMatch(/<a:ln w="19050" cap="rnd"/u);
  });
});

// Excel's print of our probe dml2.
describe('a gradient that states no direction', () => {
  const filled = (fill: string, style: string): ShapeFill => {
    const shape =
      '<p:sp><p:nvSpPr><p:cNvPr id="4" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>' +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>${style}</p:sp>`;
    const [el] = Ream.parse(deck(shape)).flow.body.filter((block) => block.kind === 'shape');
    return el!.shape.fill;
  };
  const styled = (idx: number): string =>
    `<p:style><a:lnRef idx="0"/><a:fillRef idx="${idx}"><a:srgbClr val="112233"/></a:fillRef>` +
    '<a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style>';
  const own = (way: string): string =>
    sweep(way).replaceAll('<a:schemeClr val="phClr"/>', '<a:srgbClr val="FF0000"/>');

  it('runs the way of the theme’s fill its style names', () => {
    const down = filled(own(''), styled(2)).gradient;
    expect(down).toMatchObject({ kind: 'linear', angle: 90, scaled: true });
    expect(down!.stops[0]).toMatchObject({ colorHex: 'FF0000' });
    expect(filled(own(''), styled(3)).gradient).toMatchObject({
      kind: 'radial',
      center: { x: 0.5, y: 0.5 },
    });
  });

  it('runs from left to right with no style, with a plain one, and as it says where it says', () => {
    for (const style of ['', styled(0), styled(1)]) {
      const { gradient } = filled(own(''), style);
      expect(gradient).toMatchObject({ kind: 'linear', angle: 0 });
      expect(gradient).not.toHaveProperty('scaled');
    }
    const stated = filled(own('<a:lin ang="2700000"/>'), styled(2)).gradient;
    expect(stated).toMatchObject({ kind: 'linear', angle: 45 });
    expect(stated).not.toHaveProperty('scaled');
  });
});

describe('lineOver', () => {
  it('takes each part from the one that states it', () => {
    const lent: ShapeLine = { colorHex: '000000', cap: 'round', compound: 'tri' };
    expect(lineOver(lent, { colorHex: 'FF0000', compound: 'sng' })).toEqual({
      colorHex: 'FF0000',
      cap: 'round',
      compound: 'sng',
    });
    expect(lineOver(undefined, { cap: 'flat' })).toEqual({ cap: 'flat' });
  });
});
