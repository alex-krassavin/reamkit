// A slide is a section of a deck's HTML, and its ground (§19.3.1.1 `p:bg`) stands behind what is
// on it. It was a drawing of its own above the words, and white words stood on white.

import { describe, expect, it } from 'vitest';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';

const box = (words: string): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="900000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></p:txBody></p:sp>`;

const ground = (fill: string): string => `<p:bg><p:bgPr>${fill}</p:bgPr></p:bg>`;
const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const shade =
  '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs>' +
  '<a:gs pos="100000"><a:srgbClr val="445566"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

const sections = (html: string): ReadonlyArray<string> =>
  [...html.matchAll(/<section class="slide[^]*?<\/section>/gu)].map(([section]) => section);

describe('the ground of a slide in HTML', () => {
  it('stands behind the words of its own slide', async () => {
    const html = await htmlOf(
      buildPptx([box('first'), box('second')], {
        slideBg: [ground(solid('000000')), ground(solid('ABCDEF'))],
      }),
    );
    const [first, second, ...more] = sections(html);
    expect(more).toEqual([]);
    expect(first).toMatch(/^<section class="slide" style="background-color:#000000">/u);
    expect(first).toContain('first');
    expect(second).toMatch(/^<section class="slide" style="background-color:#ABCDEF">/u);
    expect(second).toContain('second');
    // It is no drawing any more: only the two boxes are.
    expect(html.match(/<figure/gu)).toHaveLength(2);
  });

  it('is written once for all slides that have it, where it is drawn', async () => {
    const html = await htmlOf(
      buildPptx([box('a'), box('b'), box('c')], {
        slideBg: [ground(shade), ground(shade), ground(solid('FFFFFF'))],
      }),
    );
    expect(sections(html).map((s) => /^<section[^>]*>/u.exec(s)?.[0])).toEqual([
      '<section class="slide ground1">',
      '<section class="slide ground1">',
      '<section class="slide" style="background-color:#FFFFFF">',
    ]);
    const rules = html.match(/\.ground\d+\{[^}]*\}/gu) ?? [];
    expect(rules).toHaveLength(1);
    const [, drawn = ''] =
      /url\('data:image\/svg\+xml,([^']*)'\) 0 0\/100% 100%/u.exec(rules[0]!) ?? [];
    expect(drawn).not.toMatch(/["<>#]/u);
    const svg = decodeURIComponent(drawn);
    expect(svg).toMatch(/^<svg viewBox="0 0 960 540" preserveAspectRatio="none"[^]*<\/svg>$/u);
    expect(svg).toContain('stop-color="#112233"');
    expect(svg).toMatch(/fill="url\(#\w+\)"/u);
  });

  it('is that of a .ppt slide too', async () => {
    const html = await htmlOf(
      buildPpt([{ boxes: [{ shapeType: 1, background: true, fillColorHex: '102030' }] }]),
    );
    expect(sections(html)).toHaveLength(1);
    expect(html).toContain('<section class="slide" style="background-color:#102030">');
    expect(html).not.toContain('<figure');
    // The slide is 10 in wide, and so is its section.
    expect(html).toContain('<article style="max-width: 720pt">');
  });

  it('leaves a document without slides as it was', async () => {
    const html = await htmlOf(
      buildDocxFromBody('<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>text</w:t></w:r></w:p>'),
    );
    expect(html).not.toContain('class="slide');
  });
});
