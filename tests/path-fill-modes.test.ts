import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';
import { presetPaths } from '@/core/drawingml/preset-geometry';
import { pathFillColor } from '@/core/drawingml/shape-render';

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
    const modes = (preset: string): Array<string | undefined> =>
      presetPaths(preset, 288, 216, new Map())!.map((p) => p.fillMode);
    expect(modes('cube')).toEqual([undefined, 'darkenLess', 'lightenLess']);
    expect(modes('bevel')).toEqual(['lightenLess', 'lighten', 'darkenLess', 'darken', undefined]);
    expect(modes('can')).toEqual([undefined, 'lighten']);
    // The flowchart's disk is the same cylinder, its lid unshaded.
    expect(modes('flowChartMagneticDisk')).toEqual([undefined, undefined]);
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
