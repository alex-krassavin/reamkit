import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { VectorPath } from '@/core/vector';
import { Ream } from '@/core/converter/ream';
import { presetPaths, presetTextRect } from '@/core/drawingml/preset-geometry';
import { emitVectorShape } from '@/pdf/vector-graphics';
import { paintedParts, pathFillColor } from '@/core/drawingml/shape-render';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// A path's fill mode (a:path fill, ST_PathFillMode) as Word for Mac shades the
// shape's fill (our probes po oH–oL and oM–oV: a cube, a can and a bevel, the
// bevel in eleven fills, every face read from Word's PDF). We drew every face
// in the fill itself.
describe('a preset path’s fill mode', () => {
  it('lays white or black over each channel, as Word does', () => {
    // The fill, then the bevel's top (lightenLess), foot (darkenLess), left
    // (lighten) and right (darken), as Word paints them.
    const WORD: ReadonlyArray<readonly [string, string, string, string, string]> = [
      ['BFBFBF', 'CCCCCC', '9A9A9A', 'D9D9D9', '737373'],
      ['FFFFFF', 'FFFFFF', 'CDCDCD', 'FFFFFF', '999999'],
      ['808080', '999999', '676767', 'B3B3B3', '4D4D4D'],
      ['000000', '323232', '000000', '666666', '000000'],
      ['FF0000', 'FF3232', 'CD0000', 'FF6666', '990000'],
      ['4472C4', '698ED0', '375C9E', '8FAADC', '294476'],
      ['FFC000', 'FFCC32', 'CD9A00', 'FFD966', '997300'],
      ['70AD47', '8CBD6B', '5A8B39', 'A9CE91', '43682B'],
      ['99CCFF', 'ADD6FF', '7BA4CD', 'C2E0FF', '5C7A99'],
    ];
    for (const [fill, lightenLess, darkenLess, lighten, darken] of WORD) {
      expect(pathFillColor(fill, 'lightenLess')).toBe(lightenLess);
      expect(pathFillColor(fill, 'darkenLess')).toBe(darkenLess);
      expect(pathFillColor(fill, 'lighten')).toBe(lighten);
      expect(pathFillColor(fill, 'darken')).toBe(darken);
      expect(pathFillColor(fill, undefined)).toBe(fill);
    }
  });

  it('shades a cube’s side and top, a bevel’s four faces and a can’s lid', () => {
    // The faces alone: their lines are paths of their own, with no fill.
    const modes = (preset: string): Array<string | undefined> =>
      presetPaths(preset, 288, 216, new Map())!
        .map((p) => p.fillMode)
        .filter((mode) => mode !== 'none');
    expect(modes('cube')).toEqual([undefined, 'darkenLess', 'lightenLess']);
    expect(modes('bevel')).toEqual([undefined, 'lightenLess', 'darken', 'darkenLess', 'lighten']);
    expect(modes('can')).toEqual([undefined, 'lighten']);
    // The flowchart's disk is the same cylinder, its lid a line across it.
    expect(modes('flowChartMagneticDisk')).toEqual([undefined]);
  });

  it('draws a bevel’s faces in their shades, in the PDF, SVG and HTML', async () => {
    const box = (prst: string): string => `<w:p><w:r><w:drawing>
        <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
          <wp:extent cx="3657600" cy="2743200"/>
          <wp:positionH relativeFrom="page"><wp:posOffset>1371600</wp:posOffset></wp:positionH>
          <wp:positionV relativeFrom="page"><wp:posOffset>1828800</wp:posOffset></wp:positionV>
          <wp:wrapNone/><wp:docPr id="1" name="Shape"/>
          <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
              <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="2743200"/></a:xfrm>
                  <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
                  <a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill>
                  <a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></wps:spPr>
                <wps:bodyPr/>
              </wps:wsp>
            </a:graphicData>
          </a:graphic>
        </wp:anchor>
      </w:drawing></w:r></w:p>`;
    const docx = buildDocxFromBody(box('bevel'));
    const pdf = new TextDecoder('latin1').decode(
      await Ream.parse(docx).convert('pdf', { fonts: FONTS }),
    );
    const hex = (v: string): string =>
      Math.round(parseFloat(v) * 255)
        .toString(16)
        .padStart(2, '0')
        .toUpperCase();
    const fills = new Set(
      [...pdf.matchAll(/([\d.]+) ([\d.]+) ([\d.]+) rg/g)].map(
        (m) => hex(m[1]!) + hex(m[2]!) + hex(m[3]!),
      ),
    );
    for (const shade of ['BFBFBF', 'CCCCCC', '9A9A9A', 'D9D9D9', '737373']) {
      expect(fills).toContain(shade);
    }
    for (const target of ['svg', 'html'] as const) {
      const out = new TextDecoder().decode(
        await Ream.parse(docx).convert(target, { fonts: FONTS }),
      );
      for (const shade of ['BFBFBF', 'CCCCCC', '9A9A9A', 'D9D9D9', '737373']) {
        expect(out, target).toContain(`fill="#${shade}"`);
      }
    }
  });
});

// §20.1.10.55 foldedCorner and smileyFace, which we drew as their box: Word for
// Mac draws them as their definitions do (our probes po oK and oL, 288 x 216,
// every point of Word's paths and where it sets the text).
describe('the folded corner and the smiley face', () => {
  const points = (path: VectorPath): Array<readonly [number, number]> =>
    path.segments.flatMap((s) =>
      s.op === 'close' ? [] : [[Math.round(s.x * 100) / 100, Math.round(s.y * 100) / 100] as const],
    );

  it('folds the corner up a sixth of the shorter side, the fold darkened a little', () => {
    const [page, fold] = presetPaths('foldedCorner', 288, 216, new Map())!;
    expect(points(page!)).toEqual([
      [0, 216],
      [288, 216],
      [288, 36],
      [252, 0],
      [0, 0],
    ]);
    expect(points(fold!)).toEqual([
      [252, 0],
      [259.2, 28.8],
      [288, 36],
    ]);
    expect(fold!.fillMode).toBe('darkenLess');
    const rect = presetTextRect('foldedCorner', 288, 216, new Map())!;
    expect([rect.left, rect.top, rect.right]).toEqual([0, 0, 0]);
    // 216 · 16667/100000.
    expect(rect.bottom).toBeCloseTo(36, 2);
  });

  it('gives the face eyes darkened a little and a smile only stroked', () => {
    const [face, eyes, mouth] = presetPaths('smileyFace', 288, 216, new Map())!;
    expect(face!.fillMode).toBeUndefined();
    expect(eyes!.fillMode).toBe('darkenLess');
    expect(mouth!.fillMode).toBe('none');
    // Word's eyes from x 82.87 and 175.13, 75.70 down; its smile from
    // (65.95, 155.10) to (221.87, 155.10) down, bent to 181.90.
    const eye = points(eyes!);
    expect(eye[0]).toEqual([82.87, 140.3]);
    expect(eye.some(([x, y]) => x === 175.13 && y === 140.3)).toBe(true);
    const curve = mouth!.segments[1]!;
    expect(points(mouth!)).toEqual([
      [65.95, 60.9],
      [221.87, 60.9],
    ]);
    expect(curve.op === 'cubic' ? Math.round(curve.y1 * 100) / 100 : undefined).toBe(34.1);
    expect(presetTextRect('smileyFace', 288, 216, new Map())).toEqual(
      presetTextRect('ellipse', 288, 216, new Map()),
    );
  });

  it('strokes the smile without filling it', () => {
    const ops = paintedParts({
      paths: presetPaths('smileyFace', 288, 216, new Map())!,
      fillColorHex: 'BFBFBF',
      stroke: { colorHex: 'FF0000', widthPt: 1 },
      transform: [1, 0, 0, 1, 0, 0],
    }).flatMap((part) => emitVectorShape(part));
    // The face and the eyes filled, then all three stroked.
    expect(ops.filter((o) => o === 'f')).toHaveLength(2);
    expect(ops.filter((o) => o === 'S')).toHaveLength(1);
  });
});
