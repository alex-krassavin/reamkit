// §20.5.2.17, §19.3.1 — drawings lie over one another in the order they are
// written, words and all: what is drawn after a line of text and stands over it
// hides it. Word for Mac prints the box and not the chart's category under it.

import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { PageItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { paintPlan } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const OFFICE = 'http://schemas.microsoft.com/office/word/2010';
const EMU = 12700;
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

type Box = readonly [x: number, y: number, w: number, h: number];
const at = ([x, y, w, h]: Box, tag = '') =>
  `<a:${tag ? 'chOff' : 'off'} x="${x * EMU}" y="${y * EMU}"/><a:${tag ? 'chExt' : 'ext'} cx="${w * EMU}" cy="${h * EMU}"/>`;
const filled = (box: Box, hex: string) =>
  `<a:xfrm>${at(box)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;

/** What a page paints, in order: the fill of each shape and the words of each line. */
function painted(bytes: Uint8Array): Array<string> {
  const flow = Ream.parse(bytes).flow;
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  const plan = paintPlan(laid.pages[0]!.commands);
  const order: Array<PageItem> = [
    ...plan.shapes,
    ...plan.pictures.flat(),
    ...plan.ordered.flat(),
    ...plan.lines,
  ];
  return order.flatMap((item) => {
    if (item.type === 'shape') return item.shape.fillColorHex ? [item.shape.fillColorHex] : [];
    if (item.type !== 'line') return [];
    const words = item.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
    return /\p{L}/u.test(words) ? [words] : [];
  });
}

const UNDER: Box = [0, 0, 100, 30];
const OVER: Box = [0, 0, 60, 30];
const ASIDE: Box = [150, 0, 60, 30];

/** A shape of a .docx with a word in it. */
const wordBox = (box: Box, hex: string, text: string) =>
  `<wps:wsp><wps:cNvPr id="6" name="Box"/><wps:cNvSpPr txBox="1"/><wps:spPr>${filled(box, hex)}</wps:spPr>` +
  `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
  '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>';
const NS = `xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wpg="${OFFICE}/wordprocessingGroup" xmlns:wps="${OFFICE}/wordprocessingShape"`;
const wordGroup = (members: string) =>
  `<w:p><w:r><w:drawing ${NS}><wp:inline><wp:extent cx="${300 * EMU}" cy="${60 * EMU}"/><wp:docPr id="1" name="Group"/>` +
  `<a:graphic><a:graphicData uri="${OFFICE}/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/>` +
  `<wpg:grpSpPr><a:xfrm>${at([0, 0, 300, 60])}${at([0, 0, 300, 60], 'ch')}</a:xfrm></wpg:grpSpPr>${members}</wpg:wgp>` +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

describe('words that something drawn later covers', () => {
  it('lie under the member of a group that stands over them', () => {
    const covered = wordGroup(wordBox(UNDER, 'DDDDDD', 'Under') + wordBox(OVER, 'FFFF00', 'Over'));
    expect(painted(buildDocxFromBody(covered))).toEqual(['DDDDDD', 'Under', 'FFFF00', 'Over']);
    // Side by side the group's words stay in the page's text.
    const apart = wordGroup(wordBox(UNDER, 'DDDDDD', 'Under') + wordBox(ASIDE, 'FFFF00', 'Aside'));
    expect(painted(buildDocxFromBody(apart))).toEqual(['DDDDDD', 'FFFF00', 'Under', 'Aside']);
  });

  it('lie under the anchored drawing with the higher relativeHeight', () => {
    const anchored = (z: number, box: string) =>
      `<w:r><w:drawing ${NS}><wp:anchor relativeHeight="${z}" behindDoc="0"><wp:positionH relativeFrom="page"><wp:posOffset>${72 * EMU}</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="page"><wp:posOffset>${200 * EMU}</wp:posOffset></wp:positionV><wp:extent cx="${100 * EMU}" cy="${30 * EMU}"/><wp:wrapNone/>` +
      `<wp:docPr id="${z}" name="Box ${z}"/><a:graphic><a:graphicData uri="${OFFICE}/wordprocessingShape">${box}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const body = `<w:p>${anchored(2, wordBox(UNDER, 'FFFF00', 'Over'))}${anchored(1, wordBox(UNDER, 'DDDDDD', 'Under'))}<w:r><w:t>Text</w:t></w:r></w:p>`;
    expect(painted(buildDocxFromBody(body))).toEqual(['DDDDDD', 'Under', 'FFFF00', 'Text', 'Over']);
  });

  const slideBox = (box: Box, hex: string, text: string) =>
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr>${filled(box, hex)}</p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>` +
    `<a:p><a:r><a:rPr sz="1000"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;

  it('lie under the shape of a slide that stands over them, and no other', () => {
    const slide = [
      slideBox(UNDER, 'DDDDDD', 'Under') +
        slideBox(OVER, 'FFFF00', 'Over') +
        slideBox(ASIDE, '00FFFF', 'Aside'),
    ];
    expect(painted(buildPptx(slide))).toEqual([
      'DDDDDD',
      'Under',
      'FFFF00',
      '00FFFF',
      'Over',
      'Aside',
    ]);
  });

  it('lie under the shape of a sheet that stands over them', () => {
    const cell = (col: number, row: number) =>
      `<xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
    const shape = (hex: string, text: string) =>
      `<xdr:twoCellAnchor><xdr:from>${cell(0, 0)}</xdr:from><xdr:to>${cell(3, 5)}</xdr:to>` +
      `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${filled(UNDER, hex)}</xdr:spPr>` +
      `<xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1000"/><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
    const bytes = buildXlsx({
      rows: [['x']],
      sheetShape: { rawAnchorXml: shape('DDDDDD', 'Under') + shape('FFFF00', 'Over') },
    });
    expect(painted(bytes).filter((s) => s !== 'x')).toEqual(['DDDDDD', 'Under', 'FFFF00', 'Over']);
  });

  it('stay a part of their figure in a tagged PDF', async () => {
    const bytes = buildDocxFromBody(
      wordGroup(wordBox(UNDER, 'DDDDDD', 'Under') + wordBox(OVER, 'FFFF00', 'Over')),
    );
    const pdf = await Ream.parse(bytes).convert('pdf', { fonts: FONTS, tagged: true });
    const drawn = contents(pdf).find((s) => s.includes('/Figure <</MCID'))!;
    // Every string it shows stands in the figure, none in an artifact.
    const marked = [...drawn.matchAll(/\/(\w+) (?:<<\/MCID \d+>> BDC|BMC)([\s\S]*?)EMC/gu)];
    const tags = marked.flatMap(([, tag, inside]) => (/T[jJ]/u.test(inside!) ? [tag] : []));
    expect(tags.length).toBeGreaterThan(0);
    expect(new Set(tags)).toEqual(new Set(['Figure']));
  });
});

/** The streams of a PDF, inflated where they are deflated. */
function contents(pdf: Uint8Array): Array<string> {
  const latin1 = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1');
  const text = latin1(pdf);
  return [...text.matchAll(/stream\r?\n/gu)].flatMap((m) => {
    const from = m.index + m[0].length;
    const to = text.indexOf('endstream', from);
    const deflated = pdf[from] === 0x78;
    return [deflated ? latin1(unzlibSync(pdf.subarray(from, to))) : text.slice(from, to)];
  });
}
