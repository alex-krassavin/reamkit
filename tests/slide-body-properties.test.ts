import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { ShapeTextBody } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { pt } from '@/core/ir';

// §21.1.2.1.1 `a:bodyPr` of a placeholder: an attribute the slide leaves out is its
// layout's, and its master's where the layout leaves it out too.

const box = (placeholder: string, attrs: string, x = 914400): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="b"/><p:cNvSpPr/><p:nvPr>${placeholder}</p:nvPr></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="914400"/><a:ext cx="4572000" cy="1828800"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr ${attrs}/><a:lstStyle/><a:p><a:r><a:t>words</a:t></a:r></a:p></p:txBody></p:sp>`;

/** The text of a slide's body, whose slide, layout and master state these attributes. */
const body = (
  slide: string,
  layout: string,
  master: string,
  placeholder = '<p:ph type="body" idx="1"/>',
): ShapeTextBody => {
  const bytes = buildPptx([box(placeholder, slide)], {
    layoutMaster: {
      layoutSpTree: box('<p:ph type="body" idx="1"/>', layout),
      masterSpTree: box('<p:ph type="body"/>', master),
    },
  });
  const texts = Ream.parse(bytes).flow.body.flatMap((el) =>
    el.kind === 'shape' && el.shape.text ? [el.shape.text] : [],
  );
  expect(texts).toHaveLength(1);
  return texts[0]!;
};

describe('what a placeholder’s text takes from its layout and its master', () => {
  it.each<
    [attrs: string, other: string, said: Partial<ShapeTextBody>, left: Partial<ShapeTextBody>]
  >([
    ['lIns="0"', 'lIns="25400"', { insetLeft: pt(0) }, { insetLeft: pt(2) }],
    ['tIns="50800"', 'tIns="0"', { insetTop: pt(4) }, { insetTop: pt(0) }],
    ['rIns="0"', 'rIns="25400"', { insetRight: pt(0) }, { insetRight: pt(2) }],
    ['bIns="50800"', 'bIns="0"', { insetBottom: pt(4) }, { insetBottom: pt(0) }],
    ['vert="eaVert"', 'vert="vert270"', { vertical: 'vert' }, { vertical: 'vert270' }],
    ['anchor="ctr"', 'anchor="b"', { anchor: 'ctr' }, { anchor: 'b' }],
    ['rot="5400000"', 'rot="600000"', { rotation60k: 5400000 }, { rotation60k: 600000 }],
  ])('%s, or what stands nearer: %s', (attrs, other, said, left) => {
    expect(body('', attrs, '')).toMatchObject(said);
    expect(body('', '', attrs)).toMatchObject(said);
    expect(body('', other, attrs)).toMatchObject(left);
    expect(body(other, attrs, attrs)).toMatchObject(left);
  });

  it.each([
    ['wrap', 'none', 'square', 'noWrap'],
    ['anchorCtr', '1', '0', 'anchorCtr'],
    ['upright', '1', '0', 'upright'],
  ] as const)('%s, which the slide may take back', (name, on, off, key) => {
    expect(body('', `${name}="${on}"`, '')[key]).toBe(true);
    expect(body('', '', `${name}="${on}"`)[key]).toBe(true);
    expect(body(`${name}="${off}"`, `${name}="${on}"`, '')[key]).toBeUndefined();
    expect(body('', `${name}="${off}"`, `${name}="${on}"`)[key]).toBeUndefined();
  });

  it('each part from the nearest that states it', () => {
    const text = body(
      'tIns="0"',
      'lIns="0" numCol="2"',
      'lIns="25400" rIns="25400" spcCol="50800"',
    );
    expect(text).toMatchObject({ insetTop: 0, insetLeft: 0, insetRight: 2 });
    expect(text.columns).toEqual({ count: 2, gap: 4 });
    expect(text.insetBottom).toBeUndefined();
  });

  it('and a text box takes nothing', () => {
    const text = body('', 'lIns="0" vert="vert" wrap="none"', 'rIns="0"', '');
    expect([text.insetLeft, text.insetRight, text.vertical, text.noWrap]).toEqual([
      undefined,
      undefined,
      undefined,
      undefined,
    ]);
  });

  it('and what is told of a direction is told of an inherited one', () => {
    const deck = buildPptx([box('<p:ph type="body" idx="1"/>', '')], {
      layoutMaster: { layoutSpTree: box('<p:ph type="body" idx="1"/>', 'vert="wordArtVert"') },
    });
    expect(Ream.parse(deck).losses.map((loss) => loss.detail)).toContain(
      'letters that stand one under another are set in turned lines',
    );
  });
});
