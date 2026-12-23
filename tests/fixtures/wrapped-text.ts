import { readFileSync } from 'node:fs';

import { buildDocxFromBody } from './build-docx';
import { buildTinyPng } from './build-png';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// Documents of short words round drawings, and where the words and the drawings
// stand on each page. Lines are exact 20 pt here, a word of five letters is about
// 33 pt and a blank 3; the text area begins at x 72, y 72.

export const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
export const PNG = {
  contentType: 'image/png',
  bytes: buildTinyPng(4, 4, [48, 112, 208, 255]),
  extension: 'png' as const,
};
export const PAGE =
  '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const emu = (n: number): string => String(Math.round(n * 12700));

export interface Picture {
  readonly w?: number;
  readonly h?: number;
  readonly x?: number | 'right' | 'bottom' | 'top';
  readonly y?: number;
  readonly from?: 'column' | 'margin' | 'page';
  readonly wrap?: 'Square' | 'Tight' | 'Through' | 'TopAndBottom' | 'None';
  /** The outline a tight or a through one states, in 21600ths; its box without. */
  readonly outline?: ReadonlyArray<readonly [number, number]>;
  /** Its turn in degrees, and what it is mirrored by. */
  readonly turn?: number;
  readonly flip?: 'H' | 'V';
  /** The points a shape in its place draws, in 21600ths; a picture without. */
  readonly draws?: ReadonlyArray<readonly [number, number]>;
  readonly behind?: boolean;
  /** The sides it has text at. */
  readonly side?: 'bothSides' | 'left' | 'right' | 'largest';
  /** The stand-off at the foot, over it, and at its sides. */
  readonly under?: number;
  readonly over?: number;
  readonly aside?: number;
  readonly inCell?: 0 | 1;
  /** Whether it may overlap others. */
  readonly overlap?: 0 | 1;
}
const BOX: NonNullable<Picture['outline']> = [
  [0, 0],
  [0, 21600],
  [21600, 21600],
  [21600, 0],
];
const wrapXml = ({ wrap = 'Square', side = 'bothSides', outline = BOX }: Picture): string => {
  if (wrap === 'None' || wrap === 'TopAndBottom') return `<wp:wrap${wrap}/>`;
  if (wrap === 'Square') return `<wp:wrapSquare wrapText="${side}"/>`;
  const points = [...outline, outline[0]!].map(
    ([x, y], i) => `<wp:${i === 0 ? 'start' : 'lineTo'} x="${String(x)}" y="${String(y)}"/>`,
  );
  return `<wp:wrap${wrap} wrapText="${side}"><wp:wrapPolygon edited="0">${points.join('')}</wp:wrapPolygon></wp:wrap${wrap}>`;
};
export const picture = (f: Picture = {}): string => {
  const { w = 60, h = 50, x = 0, y = 0, from = 'column', under = 0, over = 0, aside = 0 } = f;
  const { inCell = 1, behind = false, overlap = 1, turn = 0, flip, draws } = f;
  const xfrm =
    `<a:xfrm${turn ? ` rot="${String(turn * 60000)}"` : ''}${flip ? ` flip${flip}="1"` : ''}>` +
    `<a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`;
  const path = draws?.map(([px, py], i) => {
    const tag = i === 0 ? 'moveTo' : 'lnTo';
    return `<a:${tag}><a:pt x="${String(px)}" y="${String(py)}"/></a:${tag}>`;
  });
  const what = path
    ? '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr>${xfrm}<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="21600" h="21600">${path.join('')}<a:close/></a:path></a:pathLst></a:custGeom><a:noFill/></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`
    : '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
      '<pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      `<pic:spPr>${xfrm}<a:prstGeom prst="rect"/></pic:spPr>` +
      '</pic:pic></a:graphicData></a:graphic>';
  const across =
    typeof x === 'number' ? `<wp:posOffset>${emu(x)}</wp:posOffset>` : `<wp:align>${x}</wp:align>`;
  const down = from === 'column' ? 'paragraph' : from;
  return (
    `<w:r><w:drawing><wp:anchor distT="${emu(over)}" distB="${emu(under)}" distL="${emu(aside)}" distR="${emu(aside)}" simplePos="0" relativeHeight="1" behindDoc="${behind ? '1' : '0'}" locked="0" layoutInCell="${String(inCell)}" allowOverlap="${String(overlap)}">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${from}">${across}</wp:positionH>` +
    `<wp:positionV relativeFrom="${down}"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/>${wrapXml(f)}<wp:docPr id="1" name="P1"/>` +
    `${what}</wp:anchor></w:drawing></w:r>`
  );
};
export const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const p = (inner: string, before = 0, after = 0): string =>
  `<w:p><w:pPr><w:spacing w:before="${String(before * 20)}" w:after="${String(after * 20)}" w:line="400" w:lineRule="exact"/></w:pPr>${inner}</w:p>`;
export const lines = (key: string, n: number): string =>
  Array.from({ length: n }, (_, i) => p(t(`${key}${String(i + 1)}`))).join('');
export const words = (n: number): string => Array.from({ length: n }, () => 'nnnnn').join(' ');

interface Row {
  readonly height?: number;
  readonly exact?: boolean;
  readonly align?: 'center' | 'bottom';
  readonly margin?: number;
}
/** A table of one row and two cells, 200 and 100 pt wide. */
export const row = (first: string, second = p(t('two')), f: Row = {}): string => {
  const { height, exact = false, align, margin = 0 } = f;
  const mar = `<w:tblCellMar><w:left w:w="${String(margin * 20)}" w:type="dxa"/><w:right w:w="${String(margin * 20)}" w:type="dxa"/></w:tblCellMar>`;
  const cell = (w: number, content: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="${String(w * 20)}" w:type="dxa"/>${align ? `<w:vAlign w:val="${align}"/>` : ''}</w:tcPr>${content}</w:tc>`;
  const trPr =
    height === undefined
      ? ''
      : `<w:trPr><w:trHeight w:val="${String(height * 20)}" w:hRule="${exact ? 'exact' : 'atLeast'}"/></w:trPr>`;
  return (
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>${mar}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
    `<w:tr>${trPr}${cell(200, first)}${cell(100, second)}</w:tr></w:tbl>`
  );
};

export type Profile = 'word' | 'libreoffice';
export const modeXml = (mode: 14 | 15): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`;

/** How far under its line's top a word's baseline is, by the profile. */
const BASELINE = new Map<Profile, number>();
const baselineOf = (profile: Profile): number => {
  const known = BASELINE.get(profile);
  if (known !== undefined) return known;
  BASELINE.set(profile, 0);
  const own = topOf(pagesOf(p(t('a')), 15, profile)[0]![0]!) - 72;
  BASELINE.set(profile, own);
  return own;
};
export const topOf = (item: string): number => Number(item.split(' ').at(-1));

/** What stands round the body. */
interface Around {
  readonly header?: string;
  readonly footer?: string;
  /** The right margin. */
  readonly right?: number;
  /** More of its section. */
  readonly section?: string;
  /** Its footnotes, from the first on. */
  readonly notes?: ReadonlyArray<string>;
}

/** What each page shows, down it: `n*3 132 72` for three words at x and y, `[pic] 72 72`. */
export function pagesOf(
  body: string,
  mode: 14 | 15 = 15,
  layoutProfile: Profile = 'word',
  { header, footer, right = 72, section = '', notes }: Around = {},
): Array<Array<string>> {
  const refs =
    (header ? '<w:headerReference w:type="default" r:id="rId10"/>' : '') +
    (footer ? '<w:footerReference w:type="default" r:id="rId11"/>' : '');
  const size = PAGE.replace('w:right="1440"', `w:right="${String(right * 20)}"`);
  const { flow } = Ream.parse(
    buildDocxFromBody(`${body}<w:sectPr>${refs}${size}${section}</w:sectPr>`, {
      images: { rIdP: PNG },
      settingsXml: modeXml(mode),
      ...(notes
        ? {
            footnotesXml: notes
              .map((s, i) => `<w:footnote w:id="${String(i + 1)}">${s}</w:footnote>`)
              .join(''),
          }
        : {}),
      ...(header ? { headerXml: header, headerImages: { rIdP: PNG } } : {}),
      ...(footer ? { footerXml: footer, footerImages: { rIdP: PNG } } : {}),
    }),
  );
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  const at = (n: number): string => String(Math.round(n));
  return laid.pages.map((page) =>
    page.commands
      .flatMap((c): Array<{ x: number; y: number; s: string }> => {
        if (c.type === 'image') {
          return [{ x: c.x, y: c.y, s: `[pic] ${at(c.x)} ${at(c.y)}` }];
        }
        if (c.type !== 'line') return [];
        const text = c.line.tokens
          .map((k) => (k.kind === 'text' ? k.text : ''))
          .join('')
          .trim();
        if (!text) return [];
        const y = c.baselineY - baselineOf(layoutProfile);
        const n = text.split(' ').length;
        const said = /^(nnnnn ?)+$/.test(text) ? `n*${String(n)}` : text;
        return [{ x: c.originX, y, s: `${said} ${at(c.originX)} ${at(y)}` }];
      })
      .sort((a, b) => Math.round(a.y) - Math.round(b.y) || a.x - b.x)
      .map((r) => r.s),
  );
}
