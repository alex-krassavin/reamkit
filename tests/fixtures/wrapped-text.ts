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
  readonly wrap?: 'Square' | 'Tight' | 'TopAndBottom' | 'None';
  readonly behind?: boolean;
  /** The sides a square one has text at. */
  readonly side?: 'bothSides' | 'left' | 'right' | 'largest';
  /** The stand-off at the foot. */
  readonly under?: number;
  readonly inCell?: 0 | 1;
  /** Whether it may overlap others. */
  readonly overlap?: 0 | 1;
}
const TIGHT =
  '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>';
export const picture = (f: Picture = {}): string => {
  const { w = 60, h = 50, x = 0, y = 0, from = 'column', wrap = 'Square', under = 0 } = f;
  const { inCell = 1, behind = false, side = 'bothSides', overlap = 1 } = f;
  const across =
    typeof x === 'number' ? `<wp:posOffset>${emu(x)}</wp:posOffset>` : `<wp:align>${x}</wp:align>`;
  const down = from === 'column' ? 'paragraph' : from;
  return (
    `<w:r><w:drawing><wp:anchor distT="0" distB="${emu(under)}" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="${behind ? '1' : '0'}" locked="0" layoutInCell="${String(inCell)}" allowOverlap="${String(overlap)}">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${from}">${across}</wp:positionH>` +
    `<wp:positionV relativeFrom="${down}"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/>${wrap === 'Tight' ? TIGHT : `<wp:wrap${wrap}${wrap === 'Square' ? ` wrapText="${side}"` : ''}/>`}<wp:docPr id="1" name="P1"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
    '<pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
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
