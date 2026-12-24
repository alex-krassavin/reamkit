import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { ShapeLine } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { lineOver } from '@/core/drawingml/theme-line';

// §20.1.4.1.21 `a:lnStyleLst` — of a line a shape's style names (§20.1.4.2.19 `a:lnRef`)
// not only the width counts, but how its ends are cut and how many lines there are.

const line = (attrs: string): string =>
  `<a:ln ${attrs}><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>`;
const LINES =
  '<a:lnStyleLst>' +
  line('w="19050" cap="rnd" cmpd="sng" algn="ctr"') +
  line('w="55000" cap="flat" cmpd="thickThin" algn="ctr"') +
  line('w="63500"') +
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
