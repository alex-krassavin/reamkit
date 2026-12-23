import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import type { PptTextLink } from './fixtures/build-ppt';
import type { BuildPptxOptions } from './fixtures/build-pptx';
import type { Paragraph, Run } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { forEachElementInFlow } from '@/core/ir/walk-flow';
import { Ream } from '@/core/converter/ream';

// A click that leads to another slide ([MS-OI29500] §21.1.2.3.5, `ppaction://hlinksldjump`
// and `hlinkshowjump`; [MS-PPT] InteractiveInfoAtom): the slide it leads to stands under a
// bookmark, and every writer leads there as it does within a Word document.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const jumpTo = (slide: number): string =>
  `<Relationship Id="rId7" Type="${R}/slide" Target="slide${slide}.xml"/>`;
const outside = (target: string): string =>
  `<Relationship Id="rId7" Type="${R}/hyperlink" Target="${target}" TargetMode="External"/>`;
const click = (action: string, id = 'rId7'): string =>
  `<a:hlinkClick r:id="${id}"${action ? ` action="ppaction://${action}"` : ''}/>`;
const show = (jump: string): string => click(`hlinkshowjump?jump=${jump}`, '');
const box = (text: string, link = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="b"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>' +
  '<a:off x="0" y="0"/><a:ext cx="3000000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr>${link}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
/** Four slides, the third hidden, each with the box given for it. */
const deck = (
  links: ReadonlyArray<string>,
  slideRels: ReadonlyArray<string> = [],
  more: BuildPptxOptions = {},
): Uint8Array =>
  buildPptx(
    ['one', 'two', 'three', 'four'].map((text, i) => box(text, links[i])),
    { slideRels, hiddenSlides: [false, false, true, false], ...more },
  );

function found({ body }: FlowDoc): { places: ReadonlyArray<unknown>; led: ReadonlyArray<string> } {
  const places: Array<unknown> = [];
  const led: Array<string> = [];
  const paragraphs: Array<Paragraph> = [];
  forEachElementInFlow({ body } as FlowDoc, (el) => {
    if (el.kind === 'paragraph') paragraphs.push(el.paragraph);
  });
  for (const { bookmarks, outlineEntries, runs } of paragraphs) {
    if (outlineEntries) places.push(bookmarks?.join());
    for (const run of runs) if (run.anchor ?? run.href) led.push(`${run.text}>${leads(run)}`);
  }
  return { places, led };
}
const leads = ({ anchor, href }: Run): string => (anchor === undefined ? href! : `#${anchor}`);
const read = (...from: Parameters<typeof deck>): ReturnType<typeof found> =>
  found(Ream.parse(deck(...from)).flow);

describe('a click on the words of a slide', () => {
  it.each([
    ['another slide', 0, click('hlinksldjump'), jumpTo(4), '#slide3'],
    ['its own slide', 1, click('hlinksldjump'), jumpTo(2), '#slide2'],
    ['the first slide', 3, show('firstslide'), '', '#slide1'],
    ['the last one', 0, show('lastslide'), '', '#slide3'],
    ['the next one', 0, show('nextslide'), '', '#slide2'],
    ['the next one that is shown', 1, show('nextslide'), '', '#slide3'],
    ['the one before', 1, show('previousslide'), '', '#slide1'],
    ['the slide of a number, the hidden ones counted', 0, show('4'), '', '#slide3'],
    ['a page of the web', 0, click(''), outside('https://a.b/'), 'https://a.b/'],
    ['a file', 0, click('hlinkfile'), outside('https://a.b/c.docx'), 'https://a.b/c.docx'],
    ['another deck', 0, click('hlinkpres?slideindex=3'), outside('d.pptx'), 'd.pptx'],
  ])('leads to %s', (_what, slide, link, rel, target) => {
    const at = (value: string): Array<string> =>
      Array.from({ length: 4 }, (_, i) => (i === slide ? value : ''));
    const { places, led } = read(at(link), at(rel));
    expect(led).toEqual([`${['one', 'two', '', 'four'][slide]!}>${target}`]);
    // …and only the slide it leads to has a bookmark.
    const anchor = target.startsWith('#') ? target.slice(1) : undefined;
    expect(places).toEqual(
      ['slide1', 'slide2', 'slide3'].map((name) => (name === anchor ? name : undefined)),
    );
  });

  it.each([
    ['a hidden slide', click('hlinksldjump'), jumpTo(3)],
    ['a hidden slide’s number', show('3'), ''],
    ['a slide there is not', show('9'), ''],
    ['the slide before the first', show('previousslide'), ''],
    ['the end of the show', show('endshow'), ''],
    ['the slide seen last', show('lastslideviewed'), ''],
    ['a show of some slides', click('customshow?id=0', ''), ''],
    ['a macro', click('macro?name=Go'), outside('https://a.b/')],
    ['a program', click('program'), outside('https://a.b/tool.exe')],
    ['an object’s verb', click('ole?verb=0'), outside('https://a.b/')],
    ['a film', click('media'), outside('https://a.b/film.avi')],
    ['nothing', click('noaction'), outside('https://a.b/')],
    ['an action nobody knows', click('launch'), outside('https://a.b/')],
  ])('does not lead to %s', (_what, link, rel) => {
    expect(read([link], [rel])).toEqual({ places: [undefined, undefined, undefined], led: [] });
  });

  it('leads past the last slide nowhere', () => {
    expect(read(['', '', '', show('nextslide')]).led).toEqual([]);
  });

  it('leads from the words of a layout by the slide that shows them', () => {
    const layoutSpTree =
      box('on', show('nextslide')) + box('back', show('previousslide')) + box('home', show('1'));
    const { led, places } = read([], [], { layoutMaster: { masterSpTree: '', layoutSpTree } });
    expect(led).toEqual([
      ...['on>#slide2', 'home>#slide1'],
      ...['on>#slide3', 'back>#slide1', 'home>#slide1'],
      ...['back>#slide2', 'home>#slide1'],
    ]);
    expect(places).toEqual(['slide1', 'slide2', 'slide3']);
  });

  it('is told of once where a layout is read for every slide', () => {
    const [bevel] = [
      box('on', show('nextslide')).replace(
        '</p:spPr>',
        '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:sp3d><a:bevelT w="90000" h="90000"/></a:sp3d></p:spPr>',
      ),
    ];
    const layoutMaster = { masterSpTree: '', layoutSpTree: bevel };
    const { losses } = Ream.parse(deck([], [], { layoutMaster }));
    expect(losses.filter((loss) => loss.detail.includes('bevel'))).toHaveLength(1);
  });

  it('is one in a PDF, in HTML, in Markdown and in a written .docx', async () => {
    const parsed = Ream.parse(deck([click('hlinksldjump')], [jumpTo(4)]));
    const pdf = Buffer.from(await parsed.convert('pdf', { fonts: FONTS })).toString('latin1');
    expect(pdf).toContain('/S /GoTo');
    expect(pdf).toMatch(/\(slide3\) \[\d+ 0 R \/FitH 540\]/);
    const html = strFromU8(await parsed.convert('html'));
    expect(html).toMatch(/<a href="#bm-slide3"><span[^>]*>one<\/span><\/a>/);
    expect(html.indexOf('id="bm-slide3"')).toBeGreaterThan(html.indexOf('>two<'));
    expect(html.indexOf('id="bm-slide3"')).toBeLessThan(html.indexOf('>four<'));
    expect(strFromU8(await parsed.convert('md'))).toContain('(#slide3)');
    const docx = strFromU8(unzipSync(await parsed.convert('docx'))['word/document.xml']!);
    expect(docx).toContain('<w:hyperlink w:anchor="slide3"');
    expect(docx).toMatch(/<w:bookmarkStart [^>]*w:name="slide3"/);
  });
});

describe('a click on the words of a .ppt', () => {
  const hyperlinks = [
    { id: 1, location: '257,2,Slide 2' },
    { id: 2, location: '999,9,Slide 9' },
    { id: 3, target: 'https://a.b/' },
    { id: 4, target: 'other.ppt', location: '257,2,Slide 2' },
  ];
  const slides = (slide: number, link: Omit<PptTextLink, 'from' | 'to'>): Uint8Array =>
    buildPpt(
      ['one', 'two', 'six'].map((text, i) => ({
        boxes: [
          {
            anchor: { x: 0, y: 0, w: 2000, h: 400 },
            text,
            ...(i === slide ? { links: [{ from: 0, to: 3, ...link }] } : {}),
          },
        ],
      })),
      { hyperlinks },
    );
  const ledTo = (slide: number, link: Omit<PptTextLink, 'from' | 'to'>): ReadonlyArray<string> =>
    found(Ream.parse(slides(slide, link)).flow).led.map((run) => run.slice(4));

  it.each([
    ['the next slide', 0, { action: 3, jump: 1 }, '#slide2'],
    ['the one before', 2, { action: 3, jump: 2 }, '#slide2'],
    ['the first one', 2, { action: 3, jump: 3 }, '#slide1'],
    ['the last one', 0, { action: 3, jump: 4 }, '#slide3'],
    ['the next slide by a link', 1, { linkTo: 0 }, '#slide3'],
    ['the one before by a link', 1, { linkTo: 1 }, '#slide1'],
    ['the first one by a link', 1, { linkTo: 2 }, '#slide1'],
    ['the last one by a link', 1, { linkTo: 3 }, '#slide3'],
    ['a slide by its number', 0, { linkTo: 7, id: 1 }, '#slide2'],
    ['a slide as LibreOffice writes it', 0, { linkTo: 8, id: 1 }, '#slide2'],
    ['a page of the web', 0, { linkTo: 8, id: 3 }, 'https://a.b/'],
  ])('leads to %s', (_what, slide, link, target) => {
    expect(ledTo(slide, link)).toEqual([target]);
  });

  it.each([
    ['the end of the show', { action: 3, jump: 6 }],
    ['the slide seen last', { action: 3, jump: 5 }],
    ['the slide before the first', { action: 3, jump: 2 }],
    ['a slide there is not', { linkTo: 7, id: 2 }],
    ['another deck’s slide', { linkTo: 7, id: 4 }],
    ['a show of some slides', { linkTo: 6 }],
    ['a macro', { action: 1, jump: 1, linkTo: 0 }],
    ['a program', { action: 2, jump: 1, linkTo: 0 }],
    ['the next slide for the mouse over them', { action: 3, jump: 1, over: true }],
  ])('does not lead to %s', (_what, link) => {
    expect(ledTo(0, link)).toEqual([]);
  });

  it('is one in a PDF, whose page the slide is', async () => {
    const pdf = await Ream.parse(slides(0, { action: 3, jump: 4 })).convert('pdf', {
      fonts: FONTS,
    });
    expect(Buffer.from(pdf).toString('latin1')).toMatch(/\(slide3\) \[\d+ 0 R \/FitH [\d.]+\]/);
  });
});
