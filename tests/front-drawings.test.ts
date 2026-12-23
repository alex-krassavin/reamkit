import { readFileSync } from 'node:fs';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { BuildDocxOptions } from './fixtures/build-docx';
import { ConversionLossError } from '@/core/ir';
import { Ream } from '@/core/converter/ream';

// What a drawing in front of a Word document's text hides. Word for Mac paints
// it over all that is on the page, tables, frames, notes and the header too; a
// header's own drawing covers the header's words and stands under the body's
// (probe frt, 18 cases, modes 14 and 15 alike).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
type Profile = 'word' | 'libreoffice' | 'ream';
const EMU = 12700;
const YELLOW = '<a:solidFill><a:srgbClr val="FFFF99"/></a:solidFill>';

interface Box {
  readonly y?: number;
  readonly h?: number;
  readonly z?: number;
  readonly fill?: string;
  readonly geom?: string;
  readonly text?: string;
  readonly behind?: boolean;
  readonly wrap?: string;
}
/** A box 200 pt wide at the page's left margin, 72 pt in, as a run. */
const box = ({
  y = 60,
  h = 100,
  z = 5,
  fill = YELLOW,
  geom = 'rect',
  text = '',
  behind = false,
  wrap = '<wp:wrapNone/>',
}: Box = {}) => {
  const e = (n: number): string => String(n * EMU);
  return (
    `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${String(z)}" behindDoc="${behind ? '1' : '0'}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="page"><wp:posOffset>${e(72)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${e(y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${e(200)}" cy="${e(h)}"/>${wrap}<wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/>` +
    `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(200)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill}<a:ln><a:noFill/></a:ln></wps:spPr>` +
    (text ? `<wps:txbx><w:txbxContent>${p(text)}</w:txbxContent></wps:txbx>` : '') +
    `<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  );
};
const vmlBox = (style: string): string =>
  `<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:rect style="position:absolute;margin-left:72pt;margin-top:60pt;width:200pt;height:100pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page${style}" fillcolor="#ffff99" stroked="f"/></w:pict></w:r>`;
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string, more = '', pPr = ''): string =>
  `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${more}${text && run(text)}</w:p>`;
const table = (word: string, pr = ''): string =>
  `<w:tbl><w:tblPr>${pr}<w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(word)}</w:tc></w:tr></w:tbl>`;
const HEADED =
  '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="1300"/></w:sectPr>';

const docx = (body: string, options: BuildDocxOptions = {}): Uint8Array =>
  buildDocxFromBody(body, options);
/** What the page paints, in its order: its words, and "box" for a yellow box. */
async function painted(
  source: Uint8Array,
  layoutProfile: Profile = 'word',
): Promise<Array<string>> {
  const svg = new TextDecoder().decode(
    await Ream.parse(source).convert('svg', { fonts: FONTS, layoutProfile }),
  );
  return [...svg.matchAll(/fill="#FFFF99"|<text\b[^>]*>(?:<tspan[^>]*>)?([^<]+)/gi)].map((m) =>
    m[1] === undefined ? 'box' : m[1].trim(),
  );
}
const covered = async (source: Uint8Array, to: 'pdf' | 'md' = 'pdf', layoutProfile?: Profile) =>
  (
    await Ream.parse(source).convertWithReport(to, {
      fonts: FONTS,
      ...(layoutProfile ? { layoutProfile } : {}),
    })
  ).losses.filter((l) => l.feature === 'covered text');

describe('a drawing in front of the text', () => {
  it('is painted over the words, whichever paragraph holds it', async () => {
    for (const profile of ['word', 'ream', 'libreoffice'] as const) {
      expect(await painted(docx(p('first', box()) + p('last')), profile)).toEqual([
        'first',
        'last',
        'box',
      ]);
      expect(await painted(docx(p('first') + p('last', box())), profile)).toEqual([
        'first',
        'last',
        'box',
      ]);
    }
  });

  it('is painted over a table, and one of VML with or without a z-index as well', async () => {
    expect(await painted(docx(p('line', box()) + table('cell') + p('')))).toEqual([
      'line',
      'cell',
      'box',
    ]);
    for (const style of [';z-index:7', '']) {
      expect(await painted(docx(p('line', vmlBox(style))))).toEqual(['line', 'box']);
    }
  });

  it('stands under the words when it is behind the text', async () => {
    expect(await painted(docx(p('line', box({ behind: true }))))).toEqual(['box', 'line']);
    expect(await painted(docx(p('line', vmlBox(';z-index:-7'))))).toEqual(['box', 'line']);
  });

  it('covers the words of a lower box, whichever comes first in the file', async () => {
    const lower = box({ z: 1, text: 'lower' });
    const upper = box({ z: 9 });
    for (const both of [lower + upper, upper + lower]) {
      expect(await painted(docx(p('line', both)))).toEqual(['line', 'box', 'lower', 'box']);
    }
  });

  it('covers a floating table and a frame, whose words LibreOffice sets over it', async () => {
    const floating = table(
      'cell',
      '<w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1500" w:tblpY="1500"/>',
    );
    const frame = p(
      'framed',
      '',
      '<w:framePr w:w="2000" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="1500" w:y="1500"/>',
    );
    for (const [part, word] of [
      [floating, 'cell'],
      [frame, 'framed'],
    ] as const) {
      const source = docx(p('line', box()) + part + p('end'));
      expect((await painted(source)).at(-1)).toBe('box');
      expect((await painted(source, 'libreoffice')).at(-1)).toBe(word);
    }
  });

  it("hides the header's words, and one of the header stands under the body's", async () => {
    const body = p('body') + HEADED;
    const plain = docx(p('body', box()) + HEADED, { headerXml: p('head') });
    expect((await painted(plain)).at(-1)).toBe('box');
    // The header's box, over its own words: LibreOffice leaves those on top.
    const own = docx(body, { headerXml: p('head', box()) });
    expect(await painted(own)).toEqual(['head', 'box', 'body']);
    expect((await painted(own, 'libreoffice'))[0]).toBe('box');
    // One that covers none of the header's words.
    const beside = docx(body, { headerXml: p('head', box({ y: 300 })) });
    expect((await painted(beside))[0]).toBe('box');
  });
});

describe('a drawing on a page with a colour of its own', () => {
  /** The document with its pages coloured, and whether a box is painted after the colour. */
  const coloured = async (source: Uint8Array): Promise<boolean> => {
    const parts = unzipSync(source);
    const xml = strFromU8(parts['word/document.xml']!);
    parts['word/document.xml'] = strToU8(
      xml.replace('<w:body>', '<w:background w:color="CCEEFF"/><w:body>'),
    );
    const svg = new TextDecoder().decode(
      await Ream.parse(zipSync(parts)).convert('svg', { fonts: FONTS, layoutProfile: 'word' }),
    );
    const at = svg.search(/fill="#CCEEFF"/i);
    expect(at).toBeGreaterThan(-1);
    return svg.search(/fill="#FFFF99"/i) > at;
  };

  it('is painted over it, behind the text and in a header alike', async () => {
    const settingsXml = '<w:displayBackgroundShape/>';
    expect(await coloured(docx(p('one', box({ behind: true })), { settingsXml }))).toBe(true);
    const headerXml = p('head', box({ h: 30 }));
    expect(await coloured(docx(p('body') + HEADED, { headerXml, settingsXml }))).toBe(true);
  });
});

describe('a drawing the text should go round', () => {
  const wrap = '<wp:wrapSquare wrapText="bothSides"/>';
  const cell = (more: string, tcPr = ''): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr>${p('one two three four five', more)}</w:tc></w:tr></w:tbl>${p('')}`;

  it('hides none of it in a cell, where it goes round', async () => {
    // The box is placed 72 pt into the cell, layoutInCell being on.
    for (const [more, words] of [
      [box({ y: 0 }), 1],
      [box({ y: 0, wrap }), 0],
    ] as const) {
      const source = docx(cell(more));
      const [top] = (await painted(source)).filter(Boolean);
      expect(top).not.toBe('box');
      expect(await covered(source)).toHaveLength(words);
    }
  });

  it('hides none in a turned cell, where Ream does not take it round', async () => {
    const turned = docx(cell(box({ y: 0, wrap }), '<w:textDirection w:val="btLr"/>'));
    expect((await painted(turned)).find(Boolean)).toBe('box');
    expect(await covered(turned)).toEqual([]);
  });

  it('leaves a header’s stamp over the paper behind its words', async () => {
    // tdf120760_ZOrderInHeader.docx: the paper is written last.
    const paper = box({ y: 0, h: 200, behind: true, fill: YELLOW.replace('FFFF99', 'AADDEE') });
    // The first covers the header's word, the other stands clear of it.
    for (const y of [65, 120]) {
      const headerXml = p('head', box({ y, h: 30 }) + paper);
      const svg = new TextDecoder().decode(
        await Ream.parse(docx(p('body') + HEADED, { headerXml })).convert('svg', {
          fonts: FONTS,
          layoutProfile: 'word',
        }),
      );
      expect(svg.search(/fill="#AADDEE"/i)).toBeGreaterThan(-1);
      expect(svg.search(/fill="#FFFF99"/i)).toBeGreaterThan(svg.search(/fill="#AADDEE"/i));
    }
  });

  it('hides a header’s up to mode 14, where Word does not take it round', async () => {
    for (const [mode, profile, words] of [
      ['14', 'word', 1],
      ['15', 'word', 0],
      ['14', 'libreoffice', 0],
    ] as const) {
      const settingsXml = `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>`;
      const headerXml = p('head', box({ y: 65, h: 30, wrap }));
      const headed = docx(p('body') + HEADED, { headerXml, settingsXml });
      expect(await covered(headed, 'pdf', profile)).toHaveLength(words);
    }
  });
});

describe('a drawing in front of the text of a .doc', () => {
  it('covers the text and the boxes under it in the order the file draws them', async () => {
    // F24: Word prints the lower box's words, the upper box over them, and on
    // the second page the text over the box behind it.
    const source = new Uint8Array(readFileSync('tests/fixtures/doc/F24-lo-front-drawings.doc'));
    const all = await painted(source);
    const second = all.findIndex((what) => what.startsWith('c15'));
    const kinds = (items: ReadonlyArray<string>) =>
      items.map((what) => /lower|line/.exec(what)?.[0] ?? what);
    const page = Array<string>(7).fill('line');
    // The box behind the second page's text is painted before it.
    expect(kinds(all.slice(0, second - 1))).toEqual([...page, 'box', 'lower', 'box']);
    expect(kinds(all.slice(second - 1))).toEqual(['box', ...page]);
  });
});

describe('the words no reader sees', () => {
  it('are counted on each page, and the first line of them quoted', async () => {
    const source = docx(p('one two', box()) + p('three'));
    const [loss, ...rest] = await covered(source);
    expect(rest).toEqual([]);
    expect(loss).toMatchObject({ severity: 'dropped', where: 'page 1' });
    expect(loss!.detail).toBe(
      '3 words lie under a drawing in front of the text and cannot be read; they stay in the ' +
        'text layer, where a search finds them; the first line is "one two"',
    );
    const next = '<w:pageBreakBefore/>';
    const two = await covered(docx(p('one', box()) + p('two', box(), next) + p('three', '', next)));
    expect(two.map((l) => [l.where, l.detail.slice(0, 11)])).toEqual([
      ['page 1', '1 word lies'],
      ['page 2', '1 word lies'],
    ]);
    await expect(
      Ream.parse(source).convertWithReport('pdf', { fonts: FONTS, strict: true }),
    ).rejects.toThrow(ConversionLossError);
    // Markdown holds the text, so it loses nothing.
    expect(await covered(source, 'md')).toEqual([]);
  });

  it('are none under a clear, an empty or a missed drawing', async () => {
    const half =
      '<a:solidFill><a:srgbClr val="FFFF99"><a:alpha val="50000"/></a:srgbClr></a:solidFill>';
    for (const more of [
      box({ fill: half }),
      box({ fill: '<a:noFill/>' }),
      box({ y: 400 }),
      box({ behind: true }),
    ]) {
      expect(await covered(docx(p('one two', more)))).toEqual([]);
    }
  });

  it('leave out a picture in the line, which is no word, and count a formula', async () => {
    const e = String(20 * EMU);
    const picture = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${e}" cy="${e}"/><wp:docPr id="2" name="i"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="2" name="i"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId20"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e}" cy="${e}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const images = {
      rId20: {
        contentType: 'image/png',
        extension: 'png',
        bytes: buildTinyPng(4, 4, [0, 0, 255, 255]),
      },
    };
    expect(await covered(docx(p('', box() + picture), { images }))).toEqual([]);
    const formula =
      '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>';
    const [loss] = await covered(docx(p('one', box() + picture + formula), { images }));
    expect(loss!.detail).toContain('2 words lie under');
  });

  it('are counted by the outline, not by the box round it', async () => {
    // The line stands at the ellipse's top left corner, outside the curve.
    const at = (geom: string) => covered(docx(p('one', box({ y: 70, h: 100, geom }))));
    expect(await at('rect')).toHaveLength(1);
    expect(await at('ellipse')).toEqual([]);
  });

  it("are the header's under its own drawing, except as LibreOffice sets them", async () => {
    const own = docx(p('body') + HEADED, { headerXml: p('head', box({ h: 30 })) });
    expect((await covered(own))[0]!.detail).toContain('"head"');
    expect(await covered(own, 'pdf', 'libreoffice')).toEqual([]);
  });
});
