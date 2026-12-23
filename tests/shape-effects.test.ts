import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { ShapeBlock } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';

// §20.1.8.25 `a:effectLst`, §20.1.4.2.8 `a:effectRef` — where a slide's shape
// has its effects from: itself, its style's place in the theme, its prototype.

const shadowBy = (dist: number, color: string): string =>
  `<a:outerShdw blurRad="50800" dist="${dist}" dir="5400000">${color}</a:outerShdw>`;
const NAMED = '<a:schemeClr val="phClr"/>';
const HALF = '<a:schemeClr val="phClr"><a:alpha val="50000"/></a:schemeClr>';
const THEME =
  `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>` +
  `<a:effectStyle><a:effectLst>${shadowBy(127000, NAMED)}</a:effectLst></a:effectStyle>` +
  `<a:effectStyle><a:effectLst>${shadowBy(254000, HALF)}<a:glow rad="1"/></a:effectLst>` +
  `<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera></a:scene3d>` +
  `<a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d></a:effectStyle></a:effectStyleLst>`;

interface Look {
  readonly tag?: 'sp' | 'cxnSp';
  readonly idx?: number;
  /** What the shape's own properties hold beside its box and its fill. */
  readonly own?: string;
  readonly ph?: string;
}

const spOf = ({ tag = 'sp', idx = 0, own = '', ph = '' }: Look): string =>
  `<p:${tag}><p:nvSpPr><p:cNvPr id="3" name="s"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>${own}</p:spPr>` +
  `<p:style><a:lnRef idx="0"/><a:fillRef idx="0"/>` +
  `<a:effectRef idx="${idx}"><a:srgbClr val="4488CC"/></a:effectRef><a:fontRef idx="minor"/></p:style></p:${tag}>`;

const read = (look: Look, layoutSpTree?: string): ReturnType<typeof Ream.parse> =>
  Ream.parse(
    buildPptx([spOf(look)], {
      layoutMaster: { themeFmt: THEME, ...(layoutSpTree ? { layoutSpTree } : {}) },
    }),
  );
const shapeOf = (look: Look, layoutSpTree?: string): ShapeBlock | undefined =>
  read(look, layoutSpTree).flow.body.flatMap((e) => (e.kind === 'shape' ? [e.shape] : []))[0];

describe('the shadow of a slide shape', () => {
  it('is the one its style names in the theme, in the colour of the reference', () => {
    const named = { dyPt: 10, blurPt: 4, colorHex: '4488CC', alpha: 1 };
    expect(shapeOf({ idx: 2 })?.shadow).toMatchObject(named);
    expect(shapeOf({ idx: 3 })?.shadow).toMatchObject({ dyPt: 20, alpha: 0.5 });
    expect(shapeOf({ idx: 2, tag: 'cxnSp' })?.shadow?.dyPt).toBe(10);
  });

  it('is none where the style names no place, an empty one, or one the theme does not have', () => {
    for (const idx of [0, 1, 4]) expect(shapeOf({ idx })?.shadow).toBeUndefined();
  });

  it('is its own over the style’s, and none where its own list is empty', () => {
    const red = shadowBy(381000, '<a:srgbClr val="FF0000"/>');
    const own = shapeOf({ idx: 2, own: `<a:effectLst>${red}</a:effectLst>` });
    expect(own?.shadow).toMatchObject({ dyPt: 30, colorHex: 'FF0000' });
    expect(shapeOf({ idx: 2, own: '<a:effectLst/>' })?.shadow).toBeUndefined();
  });

  it('is its style’s over its prototype’s, and its prototype’s where the style names none', () => {
    const ph = '<p:ph type="body" idx="1"/>';
    const red = shadowBy(381000, '<a:srgbClr val="FF0000"/>');
    const proto = spOf({ ph, own: `<a:effectLst>${red}</a:effectLst>` });
    expect(shapeOf({ ph, idx: 2 }, proto)?.shadow?.dyPt).toBe(10);
    expect(shapeOf({ ph }, proto)?.shadow?.dyPt).toBe(30);
    expect(shapeOf({ ph, own: '<a:effectLst/>' }, proto)?.shadow).toBeUndefined();
  });
});

describe('an effect that is not drawn', () => {
  const details = (look: Look): ReadonlyArray<string> => read(look).losses.map((l) => l.detail);

  it('is a loss, stated by the shape or by the theme', () => {
    expect(details({ own: '<a:effectLst><a:softEdge rad="12700"/></a:effectLst>' })).toEqual([
      'the soft edge of a shape',
    ]);
    expect(details({ idx: 3 })).toEqual(['the glow of a shape', 'the bevel of a shape']);
    const askew =
      '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="1200000" rev="0"/></a:camera></a:scene3d>';
    expect(details({ own: askew })).toEqual(['the 3-D camera of a shape']);
  });

  it('is none where the shape is looked at from the front and has no depth', () => {
    expect(details({ idx: 2 })).toEqual([]);
    const flat =
      '<a:scene3d><a:camera prst="orthographicFront"/></a:scene3d><a:sp3d extrusionH="0"><a:bevelT w="0" h="0"/></a:sp3d>';
    expect(details({ own: flat })).toEqual([]);
  });
});
