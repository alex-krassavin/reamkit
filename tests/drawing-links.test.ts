import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildTinyPng } from './fixtures/build-png';
import { buildWmf, meta, u16 } from './fixtures/build-wmf';
import type { PptBoxInput, PptGroupInput } from './fixtures/build-ppt';
import type { LinkTarget } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { forEachElementInFlow } from '@/core/ir/walk-flow';
import { Ream } from '@/core/converter/ream';

// §21.1.2.3.5 `a:hlinkClick` in the name of a shape, a picture or a group (`p:cNvPr`), and
// the InteractiveInfo container of a .ppt shape's client data: a click anywhere on it leads there.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS =
  `<Relationship Id="rId7" Type="${R}/slide" Target="slide2.xml"/>` +
  `<Relationship Id="rId8" Type="${R}/hyperlink" Target="https://a.b/" TargetMode="External"/>` +
  `<Relationship Id="rId9" Type="${R}/image" Target="../media/i.png"/>`;
const PNG = buildTinyPng(2, 2, [255, 0, 0, 255]);

const JUMP = '<a:hlinkClick r:id="rId7" action="ppaction://hlinksldjump"/>';
const AWAY = '<a:hlinkClick r:id="rId8"/>';
const MACRO = '<a:hlinkClick r:id="rId8" action="ppaction://macro?name=Go"/>';
const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
const name = (link: string, descr = ''): string =>
  `<p:cNvPr id="2" name="n"${descr && ` descr="${descr}"`}>${link}</p:cNvPr>`;
const spPr = (look: string, rot = ''): string =>
  `<p:spPr><a:xfrm${rot}><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}</p:spPr>`;
const words = (text: string, link = ''): string =>
  `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr>${link}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody>`;
const shape = (link: string, inside = '', look = RED, rot = ''): string =>
  `<p:sp><p:nvSpPr>${name(link)}<p:cNvSpPr/><p:nvPr/></p:nvSpPr>${spPr(look, rot)}${inside}</p:sp>`;
const picture = (link: string, look = '', descr = ''): string =>
  `<p:pic><p:nvPicPr>${name(link, descr)}<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>` +
  `<a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>${spPr(look)}</p:pic>`;
const group = (link: string, inside: string): string =>
  `<p:grpSp><p:nvGrpSpPr>${name(link)}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${inside}</p:grpSp>`;

/** Two slides, the first with these drawings. */
const deck = (drawings: string): Ream =>
  Ream.parse(
    buildPptx([drawings, shape('', words('two'))], {
      slideRels: [RELS],
      media: { 'ppt/media/i.png': PNG },
    }),
  );
function linksOf({ flow }: { readonly flow: FlowDoc }): ReadonlyArray<string> {
  const said = (link: LinkTarget | undefined): string =>
    link?.anchor === undefined ? (link?.href ?? '-') : `#${link.anchor}`;
  const links: Array<string> = [];
  forEachElementInFlow(flow, (el) => {
    if (el.kind === 'shape') links.push(said(el.shape.link));
    if (el.kind === 'image') links.push(`picture ${said(el.image.link)}`);
  });
  return links.slice(0, -1); // the second slide's box has none
}
const pdfOf = async (from: Ream, more = {}): Promise<string> =>
  Buffer.from(await from.convert('pdf', { fonts: FONTS, ...more })).toString('latin1');
/** The boxes of a PDF's links, in points from the lower left corner. */
const areas = (pdf: string): ReadonlyArray<string> =>
  [...pdf.matchAll(/\/Subtype \/Link\s+\/Rect \[([^\]]*)\]/g)].map(([, box]) =>
    box!
      .split(' ')
      .map((v) => String(Math.round(Number(v))))
      .join(' '),
  );

describe('a drawing that is a link', () => {
  it.each([
    ['a shape', shape(JUMP), ['#slide2']],
    ['a shape, to the web', shape(AWAY), ['https://a.b/']],
    ['a picture', picture(JUMP), ['picture #slide2']],
    [
      'a picture with a line of its own, not the line',
      picture(JUMP, `<a:ln w="9525">${RED}</a:ln>`),
      ['-', 'picture #slide2'],
    ],
    [
      'a picture cut to a shape',
      picture(JUMP).replace('prst="rect"', 'prst="ellipse"'),
      ['#slide2'],
    ],
    [
      'a connector',
      shape(AWAY, '', `<a:ln w="9525">${RED}</a:ln>`)
        .replaceAll('p:sp>', 'p:cxnSp>')
        .replaceAll('SpPr>', 'CxnSpPr>')
        .replaceAll('p:spPr', 'p:spPr'),
      ['https://a.b/'],
    ],
    [
      'a group’s member',
      group(JUMP, shape('') + picture(AWAY)),
      ['#slide2', 'picture https://a.b/'],
    ],
    ['a member of a group within', group(JUMP, group('', shape(''))), ['#slide2']],
    ['no macro', shape(MACRO), ['-']],
    ['no macro in a group that is one', group(JUMP, shape(MACRO)), ['-']],
  ])('is %s', (_what, drawings, links) => {
    expect(linksOf(deck(drawings))).toEqual(links);
  });

  it('is clicked on all over its box in a PDF, turned with it', async () => {
    const pdf = await pdfOf(deck(shape(JUMP) + shape(AWAY, '', RED, ' rot="5400000"')));
    expect(areas(pdf)).toEqual(['100 340 300 440', '150 290 250 490']);
    expect(pdf).toMatch(/\(slide2\) \[\d+ 0 R \/FitH 540\]/);
    expect(pdf).toContain('/URI (https://a.b/)');
  });

  it('is told of by its words, or as its picture is', async () => {
    const pdf = await pdfOf(deck(shape(JUMP, words('Go on')) + picture(AWAY, '', 'A map')));
    expect(pdf).toContain('/Contents (Go on)');
    expect(pdf).toContain('/Contents (A map)');
  });

  it('lies under the links of its words', async () => {
    const pdf = await pdfOf(deck(shape(JUMP, words('Go on', AWAY))));
    expect(pdf.indexOf('/S /GoTo')).toBeGreaterThan(0);
    expect(pdf.indexOf('/S /GoTo')).toBeLessThan(pdf.indexOf('/S /URI'));
  });

  it('is one link where a see-through shape is painted solid, and where nothing of it is seen', async () => {
    const clear = (alpha: number): string =>
      RED.replace('/>', `><a:alpha val="${alpha}"/></a:srgbClr>`);
    const line = `<a:ln w="38100">${clear(50000)}</a:ln>`;
    const pdf = await pdfOf(
      deck(shape(JUMP, '', clear(40000) + line) + shape(AWAY, '', clear(0))),
      {
        pdfA: 'PDF/A-1b',
      },
    );
    expect(areas(pdf)).toHaveLength(2);
  });

  it('is a figure’s in a tagged PDF', async () => {
    const pdf = await pdfOf(deck(shape(JUMP) + picture(AWAY)), { pdfA: 'PDF/A-2a', title: 'T' });
    expect(areas(pdf)).toHaveLength(2);
    expect(pdf.match(/\/S \/Link/g)).toHaveLength(2);
  });

  it('is one in HTML, its words in their own look', async () => {
    const html = strFromU8(
      await deck(shape(JUMP, words('Go on')) + shape(AWAY) + picture(JUMP)).convert('html'),
    );
    expect(html).toMatch(
      /<figure[^>]*><a href="#bm-slide2" style="color:inherit;text-decoration:none"><div[^]*?Go on[^]*?<\/a><\/figure>/,
    );
    expect(html).toMatch(/<figure[^>]*><a href="https:\/\/a\.b\/"><svg/);
    expect(html).toMatch(/<figure[^>]*><a href="#bm-slide2"><img/);
    expect(html).toContain('id="bm-slide2"');
  });

  it('is one round a drawn metafile in HTML', async () => {
    const parsed = Ream.parse(
      buildPptx([picture(AWAY)], {
        slideRels: [RELS.replace('i.png', 'i.wmf')],
        media: { 'ppt/media/i.wmf': buildWmf(meta(0x041b, u16(100, 50, 0, 0))) },
      }),
    );
    expect(strFromU8(await parsed.convert('html'))).toMatch(
      /<figure[^>]*><a href="https:\/\/a\.b\/"><svg/,
    );
  });

  it('leaves its words their own link in HTML', async () => {
    const html = strFromU8(await deck(shape(JUMP, words('Go on', AWAY))).convert('html'));
    expect(html).toMatch(/<a href="#bm-slide2"><svg[^]*?<\/svg><\/a>/);
    expect(html).toMatch(/<a href="https:\/\/a\.b\/"><span[^>]*>Go on<\/span><\/a>/);
    // No link stands in another.
    expect(html).not.toMatch(/<a href(?:(?!<\/a>)[^])*<a href/);
  });

  it('is its words and its picture in Markdown', async () => {
    const md = strFromU8(
      await deck(shape(JUMP, words('Go on')) + picture(AWAY, '', 'A map')).convert('md'),
    );
    expect(md).toContain('[Go on](#slide2)');
    expect(md).toMatch(/\[!\[A map\]\(data:[^)]*\)\]\(https:\/\/a\.b\/\)/);
  });

  it('is one in a written .docx, a slide as Word writes a bookmark', async () => {
    const files = unzipSync(await deck(shape(AWAY) + picture(JUMP)).convert('docx'));
    const names = [
      ...strFromU8(files['word/document.xml']!).matchAll(
        /<wp:docPr [^>]*><a:hlinkClick [^>]*r:id="(rId\d+)"\/><\/wp:docPr>/g,
      ),
    ];
    const rels = strFromU8(files['word/_rels/document.xml.rels']!);
    expect(
      names.map(([, id]) => new RegExp(`Id="${id!}"[^>]*Target="([^"]*)"`).exec(rels)?.[1]),
    ).toEqual(['https://a.b/', '#slide2']);
  });

  it('is no link where a page may not have its address', async () => {
    const bad = buildPptx([shape(AWAY)], {
      slideRels: [RELS.replace('https://a.b/', 'javascript:x')],
    });
    const parsed = Ream.parse(bad);
    expect(areas(await pdfOf(parsed))).toEqual([]);
    expect(strFromU8(await parsed.convert('html'))).not.toContain('javascript:');
    expect(JSON.stringify(unzipSync(await parsed.convert('docx')))).not.toContain('hlinkClick');
  });

  it('is told of as lost on a table', () => {
    const table =
      `<p:graphicFrame><p:nvGraphicFramePr>${name(JUMP)}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
      '<p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData/></a:graphic></p:graphicFrame>';
    expect(deck(table).losses.map(({ detail }) => detail)).toContain(
      'a link on a chart, a table or a diagram as a whole is left out',
    );
  });
});

describe('a .ppt shape that is a link', () => {
  const anchor = { x: 0, y: 0, w: 144, h: 72 };
  const red = { anchor, shapeType: 1, fillColorHex: 'ff0000' };
  const on = (box: PptBoxInput): Ream =>
    Ream.parse(
      buildPpt([{ boxes: [box] }, { boxes: [{ anchor, text: 'two' }] }], {
        hyperlinks: [{ id: 3, target: 'https://a.b/' }],
      }),
    );
  const next = { action: 3, jump: 1 };

  it.each([
    ['its box', { ...red, clicks: [next] }, ['#slide2']],
    ['its words, on top of its box', { ...red, text: 'Go', clicks: [next] }, ['-', '#slide2']],
    ['a page of the web', { ...red, clicks: [{ id: 3 }] }, ['https://a.b/']],
    [
      'a click, not the mouse over it',
      { ...red, clicks: [{ ...next, over: true }, { id: 3 }] },
      ['https://a.b/'],
    ],
    ['no macro', { ...red, clicks: [{ action: 1, jump: 1, linkTo: 0 }] }, ['-']],
  ])('is %s', (_what, box, links) => {
    expect(linksOf(on(box))).toEqual(links);
  });

  it('is one of a group with a link: where the group leads, but for a link of its own', () => {
    const member = { shapeType: 1, fillColorHex: 'ff0000', childAnchor: [0, 0, 50, 50] } as const;
    const box = [0, 0, 100, 100] as const;
    const web = { clicks: [{ id: 3 }] };
    const inGroup = (...clicks: ReadonlyArray<PptGroupInput['clicks']>): ReadonlyArray<string> => {
      const [own, nested] = clicks;
      const group = {
        ...{ anchor, box, boxes: [member, { ...member, ...web }] },
        ...(own ? { clicks: own } : {}),
        nested: {
          ...{ childAnchor: [50, 50, 100, 100] as const, box, boxes: [member] },
          ...(nested ? { clicks: nested } : {}),
        },
      };
      const slides = [{ boxes: [red], groups: [group] }, { boxes: [{ anchor, text: 'two' }] }];
      const hyperlinks = [{ id: 3, target: 'https://a.b/' }];
      return linksOf(Ream.parse(buildPpt(slides, { hyperlinks })));
    };
    expect(inGroup()).toEqual(['-', '-', 'https://a.b/', '-']);
    expect(inGroup([next])).toEqual(['-', '#slide2', 'https://a.b/', '#slide2']);
    expect(inGroup([next], [{ id: 3 }])).toEqual(['-', '#slide2', 'https://a.b/', 'https://a.b/']);
    // The mouse over the group, and a click that does nothing, are no link.
    expect(inGroup([{ ...next, over: true }], [{ action: 0, linkTo: 0xff }])).toEqual([
      ...['-', '-', 'https://a.b/', '-'],
    ]);
  });

  it('is one in a PDF', async () => {
    expect(areas(await pdfOf(on({ ...red, text: 'Go', clicks: [next] })))).toEqual([
      '0 468 144 540',
    ]);
  });
});
