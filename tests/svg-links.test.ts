import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { Ream } from '@/core/converter/ream';

// The links of an SVG page: an area over all the page draws for each, and an element with the
// bookmark's id where a jump arrives. In headless Chrome no point of a link was within reach when it
// stood round the letters: the unseen words of the line, laid over them, took every click.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const away = (text: string, id = 'rId30'): string =>
  `<w:hyperlink r:id="${id}">${run(text)}</w:hyperlink>`;
const jump = (text: string, to: string): string =>
  `<w:hyperlink w:anchor="${to}">${run(text)}</w:hyperlink>`;
const p = (inside: string, pPr = ''): string => `<w:p><w:pPr>${pPr}</w:pPr>${inside}</w:p>`;
const word = (body: string, address = 'https://a.b/?c=1&d=2'): Ream =>
  Ream.parse(buildDocxFromBody(body, { hyperlinks: { rId30: address } }));

const svgOf = async (doc: Ream): Promise<string> =>
  new TextDecoder().decode(await doc.convert('svg', { fonts: FONTS }));
const LINK = /<a href="([^"]*)" aria-label="([^"]*)"[^>]*><rect ([^>]*)\/><\/a>/g;
/** The links of an SVG: where each leads, and what a reader who does not see it is told. */
const linksOf = (svg: string): ReadonlyArray<string> =>
  [...svg.matchAll(LINK)].map(([, href, label]) => `${href!} ${label!}`);
/** Their boxes: left, top, width, height and turn. */
const boxesOf = (svg: string): ReadonlyArray<ReadonlyArray<number>> =>
  [...svg.matchAll(LINK)].map(([, , , rect]) =>
    [...rect!.matchAll(/(?:x|y|width|height)="([^"]*)"|rotate\((\S+)/g)].map(([, n, turn]) =>
      Math.round(Number(n ?? turn)),
    ),
  );

describe('a link in SVG', () => {
  it('is an area over its words, on top of the page', async () => {
    const svg = await svgOf(word(p(run('To ') + away('the web') + run(' now'))));
    expect(linksOf(svg)).toEqual(['https://a.b/?c=1&amp;d=2 the web']);
    expect(svg.match(/<a /g)).toHaveLength(1);
    expect(svg).toContain('fill="none" pointer-events="all"');
    expect(svg.lastIndexOf('</text>')).toBeLessThan(svg.indexOf('<a '));
  });

  it('is one for the words of a stretch, and one on each line it goes on over', async () => {
    const long = Array.from({ length: 30 }, () => 'words').join(' ');
    const svg = await svgOf(word(p(away('one ') + away('and one') + run(' x ') + away(long))));
    const [first, ...others] = linksOf(svg);
    expect(first).toMatch(/ one and one$/);
    expect(others.join(' ').match(/words/g)).toHaveLength(30);
    const tops = boxesOf(svg).map(([, top]) => top!);
    expect(tops.slice(1)).toEqual([...new Set(tops)]);
  });

  it('leads to a bookmark of the document, where an element has its name', async () => {
    const mark = '<w:bookmarkStart w:id="1" w:name="Глава"/><w:bookmarkEnd w:id="1"/>';
    const body = p(jump('go', 'Глава') + run(' ') + jump('nowhere', 'gone'));
    const svg = await svgOf(word(body + p(mark + run('There'), '<w:pageBreakBefore/>')));
    const id = `bm-${encodeURIComponent('Глава')}`;
    expect(linksOf(svg)).toEqual([`#${id} go`]);
    const [, second] = svg.split('data-page="2"');
    expect(second).toMatch(new RegExp(`<rect id="${id}" x="0" y="\\d+(\\.\\d+)?" `));
    expect(svg.match(/id="bm-/g)).toHaveLength(1);
  });

  it('turns with its words, in a PDF too', async () => {
    const cell = (inside: string, tcPr = ''): string =>
      `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${p(inside)}</w:tc>`;
    const table =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>' +
      '<w:trPr><w:trHeight w:val="2000" w:hRule="exact"/></w:trPr>' +
      `${cell(away('upward'), '<w:textDirection w:val="btLr"/>')}</w:tr></w:tbl>${p('')}`;
    const doc = word(table);
    const [box] = boxesOf(await svgOf(doc));
    expect(box![4]).toBe(-90);
    const pdf = Buffer.from(await doc.convert('pdf', { fonts: FONTS })).toString('latin1');
    const rect = /\/Rect \[(\S+) (\S+) (\S+) (\S+)\]/.exec(pdf)!.slice(1).map(Number);
    // As wide as the line is high, and as high as the words are long.
    expect(Math.round(rect[2]! - rect[0]!)).toBe(box![3]);
    expect(Math.round(rect[3]! - rect[1]!)).toBe(box![2]);
  });

  it('of a drawing lies under that of the words in it', async () => {
    const box = {
      anchor: { x: 40, y: 40, w: 200, h: 100 },
      ...{ shapeType: 1, fillColorHex: 'ff0000', text: 'Go' },
      clicks: [{ action: 3, jump: 1 }],
      links: [{ from: 0, to: 2, id: 3 }],
    };
    const two = { anchor: { x: 0, y: 0, w: 144, h: 72 }, text: 'two' };
    const hyperlinks = [{ id: 3, target: 'https://a.b/' }];
    const svg = await svgOf(
      Ream.parse(buildPpt([{ boxes: [box] }, { boxes: [two] }], { hyperlinks })),
    );
    expect(linksOf(svg)).toEqual(['#bm-slide2 Go', 'https://a.b/ Go']);
    expect(boxesOf(svg)[0]).toEqual([40, 40, 200, 100]);
  });

  it('starts no program, and is told of, once for all of them, in every format', async () => {
    const told = { severity: 'degraded', feature: 'hyperlinks' };
    for (const address of ['javascript:alert(1)', 'data:text/html,x', 'file:///etc/passwd']) {
      const doc = word(p(away('go')) + p(away('and go')), address);
      expect(await svgOf(doc)).not.toContain('<a ');
      for (const to of ['svg', 'pdf'] as const) {
        const { losses } = await doc.convertWithReport(to, { fonts: FONTS });
        expect(losses).toEqual([expect.objectContaining(told)]);
      }
    }
    const { losses } = await word(p(away('go'))).convertWithReport('svg', { fonts: FONTS });
    expect(losses).toEqual([]);
  });
});
