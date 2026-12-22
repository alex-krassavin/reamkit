// §20.1.7.6 `a:xfrm` on a sheet shape, and §20.1.9.18's block-arrow geometry.
// tdf135828_Shape_Rect.xlsx turns an `upArrow` 76.9° with `rot="4616172"`: we
// read the rotation nowhere and drew the arrow lying flat across the page.

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import { sheetDrawings } from './fixtures/sheet-drawings';
import type { ShapeBlock } from '@/core/document-model';
import { presetPaths } from '@/core/drawingml/preset-geometry';
import { Ream } from '@/core/converter/ream';

/** The `a:ext` of tdf135828_Shape_Rect.xlsx's arrow: 23.25pt × 156pt. */
const EXT = '<a:ext cx="295275" cy="1981200"/>';

function shapeWith(
  xfrm: string,
  prst = 'upArrow',
  anchor?: { from: [number, number]; to: [number, number] },
): ShapeBlock | undefined {
  const { flow } = Ream.parse(
    buildXlsx({
      rows: [['a']],
      sheetShape: {
        ...(anchor ? { anchor } : {}),
        rawShapeXml:
          '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="arrow"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
          `<xdr:spPr>${xfrm}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>` +
          '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></xdr:spPr></xdr:sp>',
      },
    }),
  );
  const el = sheetDrawings(flow.body).find((b) => b.kind === 'shape');
  return el?.kind === 'shape' ? el.shape : undefined;
}

describe('a turned sheet shape (§20.1.7.6)', () => {
  it('reads the rotation and the flips', () => {
    expect(shapeWith(`<a:xfrm rot="4616172" flipV="1">${EXT}</a:xfrm>`)?.transform).toEqual({
      rotation60k: 4616172,
      flipV: true,
    });
  });

  // The fixture's anchor runs from B2 to E7: three 48 pt columns by five 15 pt
  // rows, 144 × 75 pt about the centre (120, 52.5).
  const centre = (shape: ShapeBlock | undefined): [number, number] => {
    const at = shape?.float;
    return [
      (at?.posH?.offsetPt ?? NaN) + (shape?.width ?? NaN) / 2,
      (at?.posV?.offsetPt ?? NaN) + (shape?.height ?? NaN) / 2,
    ];
  };

  it('reads the anchor as its frame swapped about the centre from 45° to 135°', () => {
    // Excel draws the anchor turned back a quarter: our probe xr1 swaps it
    // at 45°, 60°, 89°, 90°, 120°, 134°, 225°, 270° and 314°, and keeps it at
    // 0°, 30°, 44°, 135°, 150°, 180°, 224°, 315° and 330°, the centre always
    // the anchor's. tdf135828_Shape_Rect.xlsx's arrow, turned 76.9°, fills its
    // anchor on its side.
    const plain = shapeWith(`<a:xfrm>${EXT}</a:xfrm>`);
    for (const deg of [45, 60, 76.9, 90, 134, 225, 270, 314]) {
      const shape = shapeWith(`<a:xfrm rot="${String(Math.round(deg * 60000))}">${EXT}</a:xfrm>`);
      expect([shape?.width, shape?.height]).toEqual([plain?.height, plain?.width]);
      expect(centre(shape)).toEqual(centre(plain));
    }
    for (const deg of [30, 44, 135, 180, 224, 315]) {
      const shape = shapeWith(`<a:xfrm rot="${String(deg * 60000)}">${EXT}</a:xfrm>`);
      expect([shape?.width, shape?.height]).toEqual([plain?.width, plain?.height]);
    }
  });

  it('takes nothing from a:ext, as Excel takes nothing', () => {
    // xr1 draws a rectangle whose a:ext is half its anchor, or the anchor
    // swapped, exactly as one whose a:ext is empty.
    const plain = shapeWith('<a:xfrm><a:ext cx="0" cy="0"/></a:xfrm>');
    expect(plain?.width).toBeCloseTo(144, 5);
    expect(plain?.height).toBeCloseTo(75, 5);
    const turned = shapeWith(`<a:xfrm rot="16200000"><a:ext cx="0" cy="0"/></a:xfrm>`);
    expect([turned?.width, turned?.height]).toEqual([plain?.height, plain?.width]);
    const half = shapeWith(`<a:xfrm rot="1800000"><a:ext cx="914400" cy="476250"/></a:xfrm>`);
    expect([half?.width, half?.height]).toEqual([plain?.width, plain?.height]);
  });

  it('draws a line anchored across no rows, its breadth none', () => {
    // bnc762542.xlsx's leader lines: a line 0 × 54 px turned a quarter and
    // anchored 54 px wide on one row and offset, nothing tall.
    const line = shapeWith('<a:xfrm rot="5400000" flipV="1"/>', 'line', {
      from: [1, 2],
      to: [4, 2],
    });
    expect([line?.width, line?.height]).toEqual([0, 144]);
    expect(shapeWith('<a:xfrm/>', 'rect', { from: [1, 2], to: [1, 2] })).toBeUndefined();
  });

  it('leaves an unturned shape on its anchor', () => {
    const shape = shapeWith(`<a:xfrm>${EXT}</a:xfrm>`);
    expect(shape?.transform).toBeUndefined();
    expect(shape?.height).not.toBeCloseTo(156, 2);
  });
});

describe('block arrow geometry (§20.1.9.18)', () => {
  /** Every point the path visits. */
  function points(w: number, h: number): Array<{ x: number; y: number }> {
    const path = presetPaths('upArrow', w, h, new Map())?.[0];
    return (path?.segments ?? []).flatMap((seg) =>
      'x' in seg && 'y' in seg ? [{ x: seg.x, y: seg.y }] : [],
    );
  }

  it('measures the head against the SHORTER side of the box', () => {
    // 20 wide, 200 tall. At the default 50 % the head is half of 20, not half
    // of 200 — a compact triangle rather than a spike down two thirds of the
    // shaft. The shaft's far edge therefore sits 10pt short of the tip.
    const ys = points(20, 200).map((p) => p.y);
    expect(Math.max(...ys)).toBeCloseTo(200, 5);
    expect(ys.some((y) => Math.abs(y - 190) < 1e-6)).toBe(true);
  });

  it('measures the shaft against it too', () => {
    // 10pt across, centred in a 20pt box: edges at 5 and 15.
    const xs = points(20, 200).map((p) => p.x);
    expect(xs.some((x) => Math.abs(x - 5) < 1e-6)).toBe(true);
    expect(xs.some((x) => Math.abs(x - 15) < 1e-6)).toBe(true);
  });
});
