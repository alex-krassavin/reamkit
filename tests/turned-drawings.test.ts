import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement, FloatAnchor } from '@/core/document-model';
import type { AnchorRules, FloatFrame } from '@/layout/float-position';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { pt } from '@/core/ir';
import { anchorOfDrawing, floatTopYUpIn, floatXIn, standOff } from '@/layout/float-position';
import { layoutStyledDocument } from '@/layout/styled-layout';

// The box Word places an anchored drawing by, and the room its text keeps clear
// of it. The numbers are those of Word for Mac's own print of our probes rwf,
// rwg, rwh and rwi (23.12), and of LibreOffice's of the same files: a drawing of
// 120 by 40 pt, 100 pt across and 140 pt down from the corner of a text area of
// 288 by 288 pt that stands 36 pt in from the edges of its page.

/** The nearest whole number, and no minus on a nought. */
const whole = (v: number): number => Math.round(v) + 0;
const W = 120;
const H = 40;
const FRAME: FloatFrame = {
  pageLeft: 0,
  pageWidth: 360,
  pageTopYUp: 360,
  pageBottomYUp: 0,
  marginLeft: 36,
  contentWidth: 288,
  marginTopYUp: 324,
  marginBottomYUp: 36,
  columnLeft: 36,
  columnWidth: 288,
  anchorY: 324,
};
const REACH = { leftPt: pt(10), topPt: pt(20), rightPt: pt(30), bottomPt: pt(5) };

interface Case {
  readonly turnDeg?: number;
  readonly mode?: number;
  readonly lo?: boolean;
  readonly picture?: boolean;
  readonly anchor?: Partial<FloatAnchor>;
}
const placed = ({ turnDeg = 0, mode = 15, lo = false, picture = true, anchor = {} }: Case) => {
  const rules: AnchorRules = { compatibilityMode: mode, byLibreOffice: lo };
  const float: FloatAnchor = {
    wrap: 'square',
    posH: { relativeFrom: 'column', offsetPt: pt(100) },
    posV: { relativeFrom: 'paragraph', offsetPt: pt(140) },
    ...anchor,
  };
  return anchorOfDrawing(float, { widthPt: W, heightPt: H, turnDeg, picture }, rules);
};
/** The box the text keeps clear of, from the text area's corner: left, right, top, bottom. */
const room = (c: Case): Array<number> => {
  const f = placed(c);
  const off = standOff(f);
  return [100 - off.leftPt, 100 + W + off.rightPt, 140 - off.topPt, 140 + H + off.bottomPt].map(
    whole,
  );
};
/** The bounds of the turned drawing where it is painted, likewise. */
const drawn = (c: Case): Array<number> => {
  const f = placed(c);
  const a = ((c.turnDeg ?? 0) * Math.PI) / 180;
  const [cos, sin] = [Math.abs(Math.cos(a)), Math.abs(Math.sin(a))];
  const x = floatXIn(FRAME, f, W) - 36 + W / 2;
  const y = 324 - floatTopYUpIn(FRAME, f, H) + H / 2;
  const [w, h] = [(W * cos + H * sin) / 2, (W * sin + H * cos) / 2];
  return [x - w, x + w, y - h, y + h].map(whole);
};
const left = { posH: { relativeFrom: 'column', align: 'left' } } as const;
const right = { posH: { relativeFrom: 'column', align: 'right' } } as const;
const centre = { posH: { relativeFrom: 'column', align: 'center' } } as const;

describe('the room text keeps clear of a drawing', () => {
  it('is its extent, on its side from mode 14 on where it is turned through a quarter', () => {
    expect(room({})).toEqual([100, 220, 140, 180]);
    for (const mode of [14, 15]) {
      expect(room({ turnDeg: 90, mode })).toEqual([140, 180, 100, 220]);
      expect(room({ turnDeg: 75, mode })).toEqual([140, 180, 100, 220]);
      expect(room({ turnDeg: 45, mode })).toEqual([140, 180, 100, 220]);
      expect(room({ turnDeg: 225, mode })).toEqual([140, 180, 100, 220]);
      for (const turnDeg of [30, 44, 135, 315]) {
        expect(room({ turnDeg, mode })).toEqual([100, 220, 140, 180]);
      }
    }
    expect(room({ turnDeg: 90, mode: 12 })).toEqual([100, 220, 140, 180]);
  });

  it('is wider by the reach the drawing states, whatever its turn really takes', () => {
    const anchor = { effectExtent: REACH };
    expect(room({ anchor })).toEqual([90, 250, 120, 185]);
    expect(room({ anchor, turnDeg: 30 })).toEqual([90, 250, 120, 185]);
    expect(room({ anchor, turnDeg: 90 })).toEqual([130, 210, 80, 225]);
    expect(room({ anchor, turnDeg: 90, mode: 12 })).toEqual([90, 250, 120, 185]);
    const wrapDist = { leftPt: pt(10), topPt: pt(10), rightPt: pt(10), bottomPt: pt(10) };
    expect(room({ anchor: { ...anchor, wrapDist } })).toEqual([80, 260, 110, 195]);
  });

  it('is what the turn takes for a VML shape, which states no reach', () => {
    const anchor = { effectExtent: 'turned' } as const;
    expect(room({ anchor, turnDeg: 30 })).toEqual([98, 222, 113, 207]);
    expect(room({ anchor, turnDeg: 75 })).toEqual([125, 195, 97, 223]);
    expect(room({ anchor, turnDeg: 90 })).toEqual([140, 180, 100, 220]);
    expect(room({ anchor, turnDeg: 90, mode: 12 })).toEqual([100, 220, 100, 220]);
    // A .doc's lies on its side in every mode.
    expect(room({ anchor: { ...anchor, boxTurns: true }, turnDeg: 90, mode: 0 })).toEqual([
      140, 180, 100, 220,
    ]);
  });

  it('is the turned bounds where the text hugs the drawing', () => {
    const anchor = { wrap: 'tight', effectExtent: REACH } as const;
    expect(room({ anchor })).toEqual([100, 220, 140, 180]);
    expect(room({ anchor, turnDeg: 30 })).toEqual([98, 222, 113, 207]);
  });

  it('is never less high than the turned bounds in LibreOffice', () => {
    const lo = true;
    const anchor = { effectExtent: REACH };
    expect(room({ lo, turnDeg: 30 })).toEqual([100, 220, 113, 207]);
    expect(room({ lo, turnDeg: 75 })).toEqual([140, 180, 97, 223]);
    expect(room({ lo, turnDeg: 90, mode: 12 })).toEqual([100, 220, 100, 220]);
    expect(room({ lo, turnDeg: 90, mode: 12, picture: false, anchor })).toEqual([
      130, 210, 80, 225,
    ]);
    // It takes no reach from a picture that is not turned, and one from a shape.
    expect(room({ lo, anchor })).toEqual([100, 220, 140, 180]);
    expect(room({ lo, anchor, picture: false })).toEqual([90, 250, 120, 185]);
  });
});

describe('where a drawing with a reach stands', () => {
  it('is aligned by the box, the reach with it', () => {
    const effectExtent = REACH;
    expect(drawn({ anchor: { effectExtent, ...left } })).toEqual([10, 130, 140, 180]);
    expect(drawn({ anchor: { effectExtent, ...right } })).toEqual([138, 258, 140, 180]);
    expect(drawn({ anchor: { effectExtent, ...centre } })).toEqual([74, 194, 140, 180]);
    const down = (align: 'top' | 'center' | 'bottom') =>
      drawn({ anchor: { effectExtent, posV: { relativeFrom: 'margin', align } } }).slice(2);
    expect(down('top')).toEqual([20, 60]);
    expect(down('bottom')).toEqual([243, 283]);
    expect(down('center')).toEqual([132, 172]);
    expect(drawn({ turnDeg: 90, anchor: left })).toEqual([0, 40, 100, 220]);
    expect(drawn({ turnDeg: 90, anchor: left, mode: 12 })).toEqual([40, 80, 100, 220]);
    expect(drawn({ turnDeg: 75, anchor: right })).toEqual([233, 303, 97, 223]);
  });

  it('is moved by its reach along its offset too, up to mode 14', () => {
    const anchor = { effectExtent: REACH, ...left };
    for (const mode of [12, 14]) {
      expect(drawn({ anchor, mode })).toEqual([10, 130, 160, 200]);
      // Not one both of whose places are offsets.
      expect(drawn({ anchor: { effectExtent: REACH }, mode })).toEqual([100, 220, 140, 180]);
    }
    const vml = { effectExtent: 'turned', ...left } as const;
    expect(drawn({ anchor: vml, turnDeg: 90, mode: 12 })).toEqual([40, 80, 140, 260]);
    expect(drawn({ anchor: vml, turnDeg: 90, mode: 14 })).toEqual([0, 40, 100, 220]);
  });

  it('is aligned by the turned bounds in LibreOffice, without the reach', () => {
    const anchor = { effectExtent: REACH, ...right };
    expect(drawn({ lo: true, anchor })).toEqual([168, 288, 140, 180]);
    expect(drawn({ lo: true, turnDeg: 75, anchor: left })).toEqual([0, 70, 97, 223]);
    expect(drawn({ lo: true, turnDeg: 90, anchor: left, mode: 12 })).toEqual([0, 40, 100, 220]);
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const E = 12700;
const SECT =
  '<w:sectPr><w:pgSz w:w="7200" w:h="7200"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
const shape = (rot: number, reach: string, place: { y?: number; wrap?: string } = {}): string =>
  `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${String(100 * E)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${String((place.y ?? 140) * E)}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${String(W * E)}" cy="${String(H * E)}"/>${reach}${place.wrap ?? '<wp:wrapSquare wrapText="bothSides"/>'}<wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/>` +
  `<wps:spPr><a:xfrm rot="${String(rot * 60000)}"><a:off x="0" y="0"/><a:ext cx="${String(W * E)}" cy="${String(H * E)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFF99"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const reach = (l: number, t: number, r: number, b: number): string =>
  `<wp:effectExtent l="${String(l * E)}" t="${String(t * E)}" r="${String(r * E)}" b="${String(b * E)}"/>`;
const vml = (style: string): string =>
  `<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word"><v:rect style="position:absolute;margin-left:100pt;margin-top:140pt;width:120pt;height:40pt;mso-wrap-distance-left:0;mso-wrap-distance-right:0;${style}" fillcolor="#ffff99" stroked="f"><w10:wrap type="square"/></v:rect></w:pict></w:r>`;
const SMALL = '<w:pPr><w:spacing w:before="0" w:after="0" w:line="80" w:lineRule="exact"/></w:pPr>';
const page = (drawing: string, mode = 15): Uint8Array =>
  buildDocxFromBody(
    `<w:p>${SMALL}${drawing}<w:r><w:rPr><w:sz w:val="8"/></w:rPr><w:t xml:space="preserve">${'i '.repeat(14000)}</w:t></w:r></w:p>${SECT}`,
    {
      settingsXml: `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`,
    },
  );

/** The first drawing of a document's body, as it was read. */
const anchorOf = (body: ReadonlyArray<BodyElement>): FloatAnchor => {
  for (const el of body) {
    if (el.kind === 'shape' && el.shape.float) return el.shape.float;
    if (el.kind === 'image' && el.image.float) return el.image.float;
  }
  throw new Error('no drawing');
};
const read = (drawing: string): FloatAnchor => anchorOf(Ream.parse(page(drawing)).flow.body);
/** The anchor of the .docx written of a document. */
const copied = async (source: Uint8Array): Promise<string> => {
  const parts = unzipSync(await Ream.parse(source).convert('docx'));
  return strFromU8(parts['word/document.xml']!);
};

describe('the reach of an anchored drawing', () => {
  it('is read as it is stated, and one of nothing where the drawing is turned', () => {
    expect(read(shape(0, reach(10, 20, 30, 5))).effectExtent).toEqual(REACH);
    expect(read(shape(0, reach(0, 0, 0, 0))).effectExtent).toBeUndefined();
    const none = { leftPt: 0, topPt: 0, rightPt: 0, bottomPt: 0 };
    expect(read(shape(30, reach(0, 0, 0, 0))).effectExtent).toEqual(none);
    expect(read(vml('rotation:30')).effectExtent).toBe('turned');
    expect(read(vml('')).effectExtent).toBeUndefined();
  });

  it('is written back, and worked out for a drawing that states none', async () => {
    expect(await copied(page(shape(0, reach(10, 20, 30, 5))))).toContain(
      '<wp:effectExtent l="127000" t="254000" r="381000" b="63500"/>',
    );
    expect(await copied(page(shape(30, reach(0, 0, 0, 0))))).toContain(
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
    );
    // Past the extent on its side where the document's version of Word takes it
    // so, and past the extent as it lies where it does not.
    expect(await copied(page(vml('rotation:90'), 15))).toContain(
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
    );
    expect(await copied(page(vml('rotation:90'), 12))).toContain(
      '<wp:effectExtent l="0" t="508000" r="0" b="508000"/>',
    );
  });
});

/** The lines that leave room in their middle, from the text's top: the first, the last, and where they go on. */
function gap(source: Uint8Array): { from: number; to: number; x: number } {
  const { flow } = Ream.parse(source);
  const { pages } = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile: 'word',
  });
  const rows = new Map<number, Array<number>>();
  for (const c of pages[0]!.commands) {
    if (c.type !== 'line') continue;
    const y = Math.round(c.baselineY - 36);
    rows.set(y, [...(rows.get(y) ?? []), Math.round(c.originX - 36)]);
  }
  const split = [...rows].filter(([, xs]) => xs.length > 1);
  const ys = split.map(([y]) => y);
  return { from: Math.min(...ys), to: Math.max(...ys), x: Math.max(...split[0]![1]) };
}
const near = (got: ReturnType<typeof gap>, from: number, to: number, x: number): void => {
  // A line of 4 pt stands in the room or out of it.
  expect(Math.abs(got.from - from)).toBeLessThanOrEqual(5);
  expect(Math.abs(got.to - to)).toBeLessThanOrEqual(5);
  expect(Math.abs(got.x - x)).toBeLessThanOrEqual(1);
};

describe('text beside a turned drawing', () => {
  it('goes on where the drawing is over, by the version of Word', () => {
    near(gap(page(shape(75, reach(0, 0, 0, 0)))), 100, 220, 180);
    near(gap(page(shape(75, reach(0, 43.1, 0, 43.1)), 12)), 97, 223, 220);
    near(gap(page(vml('rotation:30'))), 113, 207, 222);
    near(gap(page(vml('rotation:90'), 12)), 100, 220, 220);
  });

  it('is held off on the page by the box, at its head as at its foot', () => {
    // Up to mode 14 the paper holds the drawing, and from 15 on the margins do.
    const far = (turn: number, y: number, mode: number) =>
      gap(page(shape(turn, reach(0, 0, 0, 0), { y }), mode));
    near(far(0, 400, 15), 248, 288, 220);
    near(far(0, -100, 15), 0, 40, 220);
    near(far(90, 400, 15), 168, 288, 180);
    near(far(90, -200, 15), 0, 120, 180);
    near(far(90, -200, 14), 0, 84, 180);
  });
});

describe('a turned picture of a .doc', () => {
  const source = new Uint8Array(readFileSync('tests/fixtures/doc/F25-lo-turned-pictures.doc'));

  it('has its own box and its turn back, and lies on its side', () => {
    const [aligned, square] = Ream.parse(source).flow.body.flatMap((el) =>
      el.kind === 'image' ? [el.image] : [],
    );
    for (const image of [aligned!, square!]) {
      expect(Math.round(image.width)).toBe(W);
      expect(Math.round(image.height)).toBe(H);
      expect(image.rotation60k! / 60000).toBeCloseTo(75, 1);
      expect(image.float!.effectExtent).toBe('turned');
      expect(image.float!.boxTurns).toBe(true);
    }
    expect(aligned!.float!.posH!.align).toBe('left');
  });
});

describe('a VML shape beside the text', () => {
  const at = (rel: string): FloatAnchor =>
    read(vml(`mso-position-horizontal:center;mso-position-horizontal-relative:${rel}`));

  it('is placed in the margin it names', () => {
    expect(at('left-margin-area').posH).toEqual({ relativeFrom: 'leftMargin', align: 'center' });
    expect(at('right-margin-area').posH).toEqual({ relativeFrom: 'rightMargin', align: 'center' });
    expect(at('text').posH!.relativeFrom).toBe('column');
    const down = read(vml('mso-position-vertical-relative:bottom-margin-area')).posV!;
    expect(down.relativeFrom).toBe('bottomMargin');
  });
});
