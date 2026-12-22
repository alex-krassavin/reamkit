// §20.5.2.13 xdr:cxnSp — a line or an arrow drawn on a sheet: a shape with no
// text, often of no height or no width, whose colour its style states.

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { ShapeBlock } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';

const EMU = 12700;
const xfrm = (x: number, y: number, w: number, h: number, more = '') =>
  `<a:xfrm${more}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;
/** As Excel writes one from its gallery: the line's colour and width are the style's. */
const STYLE =
  '<xdr:style><a:lnRef idx="1"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent2"/></a:fillRef>' +
  '<a:effectRef idx="0"><a:schemeClr val="accent2"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></xdr:style>';
const connector = (box: string, line = '', style = STYLE, preset = 'straightConnector1') =>
  '<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Straight Arrow Connector 2"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>' +
  `<xdr:spPr>${box}<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${line}</xdr:spPr>${style}</xdr:cxnSp>`;
const marker = (tag: string, col: number, row: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

const shapes = (rawAnchorXml: string): Array<ShapeBlock> =>
  Ream.parse(buildXlsx({ rows: [['x']], sheetShape: { rawAnchorXml } })).flow.body.flatMap((el) => {
    const drawn = el.kind === 'table' ? (el.table.overlay?.drawings ?? []) : [el];
    return drawn.flatMap((d) => (d.kind === 'shape' ? [d.shape] : []));
  });
const place = (s: ShapeBlock) =>
  [s.float?.posH?.offsetPt ?? 0, s.float?.posV?.offsetPt ?? 0, s.width, s.height].map(
    (v) => Math.round(v * 100) / 100,
  );

describe('a connector on a sheet', () => {
  it('is drawn in its style’s colour, with the arrowhead its own line states', () => {
    const [arrow, ...rest] = shapes(
      `<xdr:twoCellAnchor>${marker('from', 0, 1)}${marker('to', 2, 4)}` +
        `${connector(xfrm(0, 15, 96, 45), '<a:ln><a:tailEnd type="triangle"/></a:ln>')}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    expect(rest).toEqual([]);
    expect(arrow?.geometry).toMatchObject({ kind: 'preset', preset: 'straightConnector1' });
    expect(arrow?.fill.kind).toBe('none');
    // Office's accent 2, where the workbook brings no theme of its own.
    expect(arrow?.line?.colorHex).toMatch(/^[0-9A-F]{6}$/);
    expect(arrow?.line?.width).toBeGreaterThan(0);
    expect(arrow?.line?.tailEnd).toMatchObject({ type: 'triangle' });
    const plain = shapes(
      `<xdr:twoCellAnchor>${marker('from', 0, 1)}${marker('to', 2, 4)}` +
        `${connector(xfrm(0, 15, 96, 45))}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    expect(plain[0]?.line?.colorHex).toBe(arrow?.line?.colorHex);
    expect(plain[0]?.line?.tailEnd).toBeUndefined();
  });

  it('says its own colour and width over its style’s', () => {
    const line = '<a:ln w="25400"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln>';
    const [own] = shapes(
      `<xdr:twoCellAnchor>${marker('from', 0, 0)}${marker('to', 2, 2)}` +
        `${connector(xfrm(0, 0, 96, 30), line)}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    expect(own?.line).toMatchObject({ colorHex: 'C00000', width: 2 });
  });

  it('is there though it is level or upright', () => {
    const level = shapes(
      `<xdr:twoCellAnchor>${marker('from', 0, 2)}${marker('to', 3, 2)}` +
        `${connector(xfrm(0, 30, 144, 0))}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    expect(level.map((s) => [s.width > 0, s.height])).toEqual([[true, 0]]);
    const upright = shapes(
      `<xdr:oneCellAnchor>${marker('from', 1, 0)}<xdr:ext cx="0" cy="${40 * EMU}"/>` +
        `${connector(xfrm(48, 0, 0, 40))}<xdr:clientData/></xdr:oneCellAnchor>`,
    );
    expect(upright.map((s) => [s.width, s.height])).toEqual([[0, 40]]);
  });

  it('is turned and mirrored as its transform says', () => {
    const [elbow] = shapes(
      `<xdr:absoluteAnchor><xdr:pos x="${20 * EMU}" y="${30 * EMU}"/><xdr:ext cx="${80 * EMU}" cy="${40 * EMU}"/>` +
        `${connector(xfrm(20, 30, 80, 40, ' flipH="1"'), '', STYLE, 'bentConnector3')}<xdr:clientData/></xdr:absoluteAnchor>`,
    );
    expect(elbow).toMatchObject({
      transform: { flipH: true },
      geometry: { preset: 'bentConnector3' },
    });
    expect(place(elbow!)).toEqual([20, 30, 80, 40]);
  });

  it('is a member of a group, one of lines alone too', () => {
    const group = (ext: string, inside: string) =>
      `<xdr:absoluteAnchor><xdr:pos x="${10 * EMU}" y="${10 * EMU}"/><xdr:ext ${ext}/>` +
      '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>' +
      `<a:off x="0" y="0"/><a:ext ${ext}/><a:chOff x="0" y="0"/><a:chExt ${ext}/></a:xfrm></xdr:grpSpPr>${inside}` +
      '</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor>';
    const both = shapes(
      group(
        `cx="${100 * EMU}" cy="${50 * EMU}"`,
        connector(xfrm(0, 20, 100, 0)) + connector(xfrm(30, 0, 0, 50)),
      ),
    );
    expect(both.map(place)).toEqual([
      [10, 30, 100, 0],
      [40, 10, 0, 50],
    ]);
    const level = shapes(
      group(
        `cx="${100 * EMU}" cy="0"`,
        connector(xfrm(0, 0, 40, 0)) + connector(xfrm(60, 0, 40, 0)),
      ),
    );
    expect(level.map(place)).toEqual([
      [10, 10, 40, 0],
      [70, 10, 40, 0],
    ]);
  });
});
