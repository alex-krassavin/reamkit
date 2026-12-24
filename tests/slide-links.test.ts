import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { PptBoxInput, PptTextLink } from './fixtures/build-ppt';
import type { Run } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { flowAsTypeset } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { withPlainLetters } from '@/core/style-cascade/libreoffice-letters';

// What a link makes of its words (`a:hlinkClick`, [MS-PPT] InteractiveInfoAtom): the
// theme's colour for links and a line under them, by the thumbnails PowerPoint left in
// tdf148966, tdf54037 and tdf137367.pptx, and by LibreOffice's page of a deck of ours.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const LINK = '0563C1';
const BLACK = '000000';
const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const CLICK = '<a:hlinkClick r:id="rId9"/>';
const colored = (val: string): string =>
  '<a:hlinkClick r:id="rId9"><a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}">' +
  `<ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="${val}"/>` +
  '</a:ext></a:extLst></a:hlinkClick>';
const run = (inner: string, attrs = ''): string =>
  `<a:r><a:rPr ${attrs}>${inner}</a:rPr><a:t>words</a:t></a:r>`;
const box = (paragraph: string, list = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="b"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>' +
  '<a:off x="0" y="0"/><a:ext cx="3000000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `</p:spPr><p:txBody><a:bodyPr/><a:lstStyle>${list}</a:lstStyle><a:p>${paragraph}</a:p></p:txBody></p:sp>`;
const table = (paragraph: string): string =>
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
  '<p:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="900000"/></p:xfrm><a:graphic>' +
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
  '<a:tblGrid><a:gridCol w="3000000"/></a:tblGrid><a:tr h="900000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' +
  `<a:p>${paragraph}</a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

const file = (shape: string, target = 'https://example.com/'): Uint8Array =>
  buildPptx([shape], {
    slideRels: [`<Relationship Id="rId9" Type="${REL}" Target="${target}" TargetMode="External"/>`],
  });
const deck = (shape: string): FlowDoc => Ream.parse(file(shape)).flow;
function runsOf(flow: FlowDoc): ReadonlyArray<Run> {
  const [el] = flow.body.filter((e) => e.kind === 'shape' || e.kind === 'table');
  const [text] =
    el?.kind === 'table'
      ? el.table.rows[0]!.cells[0]!.content
      : el?.kind === 'shape'
        ? el.shape.text!.content
        : [];
  return text?.kind === 'paragraph' ? text.paragraph.runs : [];
}
const look = ({ properties: p }: Run): ReadonlyArray<unknown> => [p.colorHex, p.underline];
const lookOf = (paragraph: string, list = ''): ReadonlyArray<unknown> =>
  look(runsOf(deck(box(paragraph, list)))[0]!);

describe('the words of a link on a slide', () => {
  it.each([
    ['a link', run(CLICK), [LINK, 'single']],
    ['over a colour of their own', run(RED + CLICK), [LINK, 'single']],
    ['or in it, where the link says so', run(RED + colored('tx')), ['FF0000', 'single']],
    ['and not where it says the opposite', run(RED + colored('hlink')), [LINK, 'single']],
    ['ruled though they say they are not', run(CLICK, 'u="none"'), [LINK, 'single']],
    ['with the line they state', run(CLICK, 'u="dbl"'), [LINK, 'double']],
    [
      'a jump',
      run('<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>'),
      [LINK, 'single'],
    ],
    ['for the mouse over them', run('<a:hlinkMouseOver r:id="rId9"/>'), [LINK, 'single']],
    ['no link, without a target', run('<a:hlinkClick r:id=""/>'), [BLACK, 'none']],
    ['nor with a dead one', run('<a:hlinkClick r:id="rId7"/>'), [BLACK, 'none']],
  ])('%s', (_what, words, shown) => {
    expect(lookOf(words)).toEqual(shown);
  });

  it('take the colour in place of a gradient, of no fill and of a see-through one', () => {
    const propsOf = (fill: string): Run['properties'] =>
      runsOf(deck(box(run(fill + CLICK))))[0]!.properties;
    const stops =
      '<a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="00FF00"/></a:gs>';
    const swept = propsOf(`<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="0"/></a:gradFill>`);
    expect([swept.colorHex, swept.textGradient]).toEqual([LINK, undefined]);
    const hollow = propsOf('<a:noFill/>');
    expect([hollow.colorHex, hollow.textAlpha]).toEqual([LINK, undefined]);
    const clear = propsOf(
      '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="40000"/></a:srgbClr></a:solidFill>',
    );
    expect([clear.colorHex, clear.textAlpha]).toEqual([LINK, undefined]);
    // LibreOffice lets the page through them all the same.
    const inLibreOffice = withPlainLetters(clear);
    expect([inLibreOffice.colorHex, inLibreOffice.textAlpha]).toEqual([LINK, 0.4]);
    expect(inLibreOffice.underline).toBe('single');
  });

  it('are not ruled in LibreOffice where the run says so, but where only its list does', () => {
    const inLibreOffice = (attrs: string, list = ''): ReadonlyArray<unknown> => {
      const flow = flowAsTypeset(deck(box(run(CLICK, attrs), list)), 'libreoffice');
      return look(runsOf(flow)[0]!);
    };
    expect(inLibreOffice('u="none"')).toEqual([LINK, 'none']);
    expect(inLibreOffice('')).toEqual([LINK, 'single']);
    const none = '<a:lvl1pPr><a:defRPr u="none"/></a:lvl1pPr>';
    expect(inLibreOffice('', none)).toEqual([LINK, 'single']);
  });

  it('lead somewhere in a table too', () => {
    const [linked] = runsOf(deck(table(run(CLICK))));
    expect([linked!.href, ...look(linked!)]).toEqual(['https://example.com/', LINK, 'single']);
  });

  it.each([
    ['a dot', '<a:buChar char="&#8226;"/>', '•'],
    ['a number', '<a:buAutoNum type="arabicPeriod"/>', '1.'],
  ])('leave %s before them as it is without the link', (_what, bullet, sign) => {
    const list = `<a:pPr marL="285750" indent="-285750">${bullet}</a:pPr>`;
    const [marker, linked] = runsOf(deck(box(list + run(RED + CLICK))));
    expect(marker!.text.trim()).toBe(sign);
    expect(look(marker!)).toEqual(['FF0000', 'none']);
    expect(look(linked!)).toEqual([LINK, 'single']);
    // …and a line under or through plain words does not run on under it.
    const [plain] = runsOf(deck(box(list + run('', 'u="sng" strike="sngStrike"'))));
    expect([plain!.properties.underline, plain!.properties.strike]).toEqual(['none', false]);
  });
});

it('the words of a link in a sheet’s text box are ruled and in its colour too', () => {
  const rawAnchorXml =
    '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="3000000" cy="900000"/><xdr:sp><xdr:nvSpPr>' +
    '<xdr:cNvPr id="2" name="b"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/>' +
    `</a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p>${run(RED + CLICK)}</a:p></xdr:txBody></xdr:sp>` +
    '<xdr:clientData/></xdr:absoluteAnchor>';
  const { flow } = Ream.parse(buildXlsx({ rows: [['x']], sheetShape: { rawAnchorXml } }));
  expect(look(runsOf({ ...flow, body: sheetDrawings(flow.body) })[0]!)).toEqual([
    '467886',
    'single',
  ]);
});

describe('the words of a link in a .ppt', () => {
  const SCHEME = ['FFFFFF', '000000', '808080', '000000', 'BBE0E3', '333399', '009999', '99CC00'];
  const ppt = (
    links: ReadonlyArray<PptTextLink>,
    more: Partial<PptBoxInput> = {},
    target = 'https://example.com/a',
  ): Uint8Array =>
    buildPpt(
      [
        {
          colorScheme: SCHEME,
          boxes: [
            { anchor: { x: 0, y: 0, w: 2000, h: 400 }, text: 'see here now', links, ...more },
          ],
        },
      ],
      {
        hyperlinks: [
          { id: 3, name: 'here', target, location: 'b' },
          { id: 4, name: 'nowhere' },
        ],
      },
    );
  const words = (links: ReadonlyArray<PptTextLink>, more?: Partial<PptBoxInput>) =>
    runsOf(Ream.parse(ppt(links, more)).flow).map((r) => [r.text, ...look(r), r.href]);

  it('are ruled and in the seventh colour of the scheme', () => {
    expect(words([{ from: 4, to: 8, id: 3 }])).toEqual([
      ['see ', BLACK, 'none', undefined],
      ['here', '009999', 'single', 'https://example.com/a#b'],
      [' now', BLACK, 'none', undefined],
    ]);
  });

  it('so are those of a jump, a macro and the mouse over them, which lead to no URL', () => {
    for (const link of [{ action: 3 }, { action: 1 }, { id: 3, over: true }, { id: 4 }]) {
      const [, linked] = words([{ from: 4, to: 8, ...link }]);
      expect(linked).toEqual(['here', '009999', 'single', undefined]);
    }
  });

  it('are as the others where a click does nothing', () => {
    expect(words([{ from: 4, to: 8, action: 0 }])).toHaveLength(1);
  });

  it('leave the bullet before them as it is', () => {
    const [marker, linked] = words([{ from: 0, to: 12, id: 3 }], {
      paraRuns: [{ length: 12, hasBullet: true, bulletChar: 0x2022 }],
      charRuns: [{ length: 12, colorHex: 'FF0000' }],
    });
    expect(marker!.slice(1)).toEqual(['FF0000', 'none', undefined]);
    expect(linked!.slice(1, 3)).toEqual(['009999', 'single']);
  });

  it.each([
    ['a .ppt', (target: string) => ppt([{ from: 4, to: 8, id: 3 }], {}, target)],
    ["a slide's table", (target: string) => file(table(run(CLICK)), target)],
    ['a shape of a slide', (target: string) => file(box(run(CLICK)), target)],
  ])('lead from %s to no address that runs something', async (_where, made) => {
    const outputs = async (target: string): Promise<ReadonlyArray<string>> => {
      const parsed = Ream.parse(made(target));
      const pdf = await parsed.convert('pdf', { fonts: FONTS });
      const docx = unzipSync(await parsed.convert('docx'));
      return [
        strFromU8(await parsed.convert('html')),
        strFromU8(await parsed.convert('md')),
        Buffer.from(pdf).toString('latin1'),
        strFromU8(docx['word/_rels/document.xml.rels']!) + strFromU8(docx['word/document.xml']!),
      ];
    };
    for (const out of await outputs('https://example.com/x'))
      expect(out).toContain('example.com/x');
    for (const out of await outputs('javascript:alert(1)')) expect(out).not.toMatch(/javascript:/i);
  });
});
