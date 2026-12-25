import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { ARIMO } from './fixtures/arimo';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';
import { placeInSweep, sweepCircles } from '@/core/drawingml/sweep-circles';

// §20.1.8.46 `a:path` — Excel for Mac's print of our probe dml1, page 1: a box of 100 by 60 pt,
// a sweep in circles from the middle and out of its top left corner, and one by an ellipse.

const BOX = { minX: 0, minY: 0, maxX: 100, maxY: 60 };
const HALF = Math.hypot(50, 30);

const stop = (pos: number, hex: string): string =>
  `<a:gs pos="${String(pos)}"><a:srgbClr val="${hex}"/></a:gs>`;
const shape = (preset: string, path: string): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="G"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
  '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="1270000" cy="762000"/></a:xfrm>' +
  `<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst>` +
  `${stop(0, 'FF0000')}${stop(100000, '0000FF')}</a:gsLst>${path}</a:gradFill></p:spPr></p:sp>`;
const CORNER = '<a:path path="circle"><a:fillToRect r="100000" b="100000"/></a:path>';
const svgOf = async (file: string, libreOffice = false): Promise<string> =>
  strFromU8(
    await Ream.parse(buildPptx([file])).convert('svg', {
      fonts: ARIMO,
      ...(libreOffice ? { layoutProfile: 'libreoffice' } : {}),
    }),
  );
/** What the definition of the sweep says, its numbers to a hundredth. */
const sweepIn = (svg: string): Record<string, number> =>
  Object.fromEntries(
    [
      ...(/<radialGradient [^>]*>/u.exec(svg)?.[0] ?? '').matchAll(/ (f?[cr]?[xyr])="([\d.]+)"/gu),
    ].map(([, key, value]) => [key, Math.round(Number(value) * 100) / 100]),
  );

describe('a sweep in circles', () => {
  it('runs from the middle to the corners, and out of a corner to a circle round the box', () => {
    expect(sweepCircles({ kind: 'radial', stops: [] }, BOX)).toEqual({
      focus: { x: 50, y: 30 },
      outer: { x: 50, y: 30, r: HALF },
    });
    const { focus, outer } = sweepCircles(
      { kind: 'radial', center: { x: 0, y: 0 }, stops: [] },
      BOX,
    );
    expect(focus).toEqual({ x: 0, y: 60 });
    expect([outer.x, outer.y]).toEqual([50, 30]);
    // 757967.6 EMU in Excel's print, of half a diagonal of 740530.9.
    expect(outer.r * 12700).toBeCloseTo(757967.6, -2);
  });

  it('starts outside of the box where the file says so, as in PowerPoint’s picture of tdf94238', () => {
    // `t="150000" b="-50000"`, a box twice as wide as high: a height below its middle, inside
    // the circle through its corners.
    const { focus, outer } = sweepCircles(
      { kind: 'radial', center: { x: 0.5, y: 1.5 }, stops: [] },
      { minX: 0, minY: 0, maxX: 80, maxY: 40 },
    );
    expect(focus).toEqual({ x: 40, y: -20 });
    expect(outer).toEqual({ x: 40, y: 20, r: Math.hypot(40, 20) });
  });

  it('runs out to the corners of the box it is laid in, where that is not the shape’s', async () => {
    // As PowerPoint writes one "from the corner": the box it is laid in is twice the shape's.
    const TILE = '<a:tileRect l="-100000" t="-100000"/>';
    const office = sweepIn(await svgOf(shape('rect', CORNER + TILE)));
    expect(office).toEqual({ cx: 0, cy: 60, r: 116.62 });
    const libreOffice = sweepIn(await svgOf(shape('rect', CORNER + TILE), true));
    expect(libreOffice).toEqual({ cx: 0, cy: 60, r: 58.31 });
  });

  it('keeps both in a .docx written of it', async () => {
    const FAR = '<a:path path="circle"><a:fillToRect l="50000" t="-80000" r="50000" b="180000"/>';
    const deck = buildPptx([shape('rect', `${FAR}</a:path><a:tileRect r="-100000"/>`)]);
    const xml = strFromU8(
      unzipSync(await Ream.parse(deck).convert('docx'))['word/document.xml'] ?? new Uint8Array(),
    );
    expect(xml).toContain('<a:fillToRect l="50000" t="-80000" r="50000" b="180000"/>');
    expect(xml).toContain('<a:tileRect l="0" t="0" r="-100000" b="0"/>');
  });

  it('starts at the edge of the box in LibreOffice’s look, however far off the file has it', () => {
    const { focus, outer } = sweepCircles(
      { kind: 'radial', center: { x: 0.5, y: -0.8 }, aboutFocus: true, stops: [] },
      BOX,
    );
    expect(focus).toEqual({ x: 50, y: 60 });
    expect(outer).toEqual({ x: 50, y: 60, r: HALF });
  });

  it('has its first colour at the focus and its last in the corner across', () => {
    const at = placeInSweep(
      sweepCircles({ kind: 'radial', center: { x: 0, y: 0 }, stops: [] }, BOX),
    );
    expect(at(0, 60)).toBeCloseTo(0, 6);
    expect(at(50, 30)).toBeCloseTo(0.5, 1);
    expect(at(100, 0)).toBeCloseTo(1, 1);
  });

  it('is so in the drawing, and about its focus where LibreOffice’s look is asked for', async () => {
    const office = sweepIn(await svgOf(shape('rect', CORNER)));
    expect(office).toEqual({ cx: 50, cy: 30, r: 59.68, fx: 0, fy: 60 });
    const libreOffice = sweepIn(await svgOf(shape('rect', CORNER), true));
    expect(libreOffice).toEqual({ cx: 0, cy: 60, r: 58.31 });
  });

  it('is the same in the PDF', async () => {
    const pdf = strFromU8(
      await Ream.parse(buildPptx([shape('rect', CORNER)])).convert('pdf', { fonts: ARIMO }),
      true,
    );
    const coords = /\/ShadingType 3.*?\/Coords \[([^\]]*)\]/su.exec(pdf)?.[1]?.trim().split(/\s+/u);
    expect(coords?.map((v) => Math.round(Number(v) * 100) / 100)).toEqual([
      0, 60, 0, 50, 30, 59.68,
    ]);
  });
});

describe('a sweep by the shape', () => {
  const BY_SHAPE =
    '<a:path path="shape"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>';

  it('is one of ellipses in an ellipse, and of rectangles in a box', async () => {
    const pdf = async (preset: string): Promise<string> =>
      strFromU8(
        await Ream.parse(buildPptx([shape(preset, BY_SHAPE)])).convert('pdf', { fonts: ARIMO }),
        true,
      );
    expect(await pdf('ellipse')).toContain('dup mul exch dup mul add sqrt');
    expect(await pdf('rect')).toContain('2 copy lt { exch } if pop');
  });
});
