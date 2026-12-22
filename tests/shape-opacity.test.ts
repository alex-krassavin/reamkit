import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const colour = (hex: string, alpha?: number): string =>
  `<a:solidFill><a:srgbClr val="${hex}">` +
  (alpha === undefined ? '' : `<a:alpha val="${alpha * 100000}"/>`) +
  '</a:srgbClr></a:solidFill>';

/** One shape on the page: a preset, its fill and its line. */
const shape = (prst: string, props: string): string => `<w:p><w:r><w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
      <wp:extent cx="1270000" cy="1270000"/>
      <wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>
      <wp:wrapNone/><wp:docPr id="1" name="Shape"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>
              <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${props}</wps:spPr>
            <wps:bodyPr/>
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:anchor>
  </w:drawing></w:r></w:p>`;

const drawn = async (body: string, to: 'pdf' | 'svg' | 'html'): Promise<string> => {
  const bytes = await Ream.parse(buildDocxFromBody(body)).convert(to, { fonts: FONTS });
  return new TextDecoder('latin1').decode(bytes);
};

/** Every painting operator of a PDF with the fill and the line opacity it is under. */
const painted = (pdf: string): Array<string> => {
  const states = new Map(
    [...pdf.matchAll(/\/(GS\w+) <<\/ca ([\d.]+)/g)].map((m) => [m[1]!, m[2]!]),
  );
  const open: Array<string> = [];
  const seen: Array<string> = [];
  let own = '1';
  for (const line of pdf.split('\n')) {
    if (line === 'q') open.push(own);
    else if (line === 'Q') own = open.pop() ?? '1';
    else if (/^\/GS\w+ gs$/.test(line)) own = states.get(line.slice(1, -3)) ?? '?';
    else if (/^[fSB]\*?$/.test(line)) seen.push(`${line} ${own}`);
  }
  return seen;
};

// themes.pptx draws hexagons with a white fill at 5% to 20% and a white line at
// 20% over a green slide, backgrounds.pptx fills at half under solid lines.
describe('the opacity of a shape’s line', () => {
  it('is its own, whatever the fill’s is', async () => {
    const both = shape(
      'rect',
      `${colour('FFFFFF', 0.25)}<a:ln w="12700">${colour('FF0000', 0.5)}</a:ln>`,
    );
    expect(painted(await drawn(both, 'pdf'))).toEqual(['f 0.25', 'S 0.5']);
    const solidLine = shape(
      'rect',
      `${colour('FFFFFF', 0.25)}<a:ln w="12700">${colour('FF0000')}</a:ln>`,
    );
    expect(painted(await drawn(solidLine, 'pdf'))).toEqual(['f 0.25', 'S 1']);
    const solidFill = shape(
      'rect',
      `${colour('FFFFFF')}<a:ln w="12700">${colour('FF0000', 0.5)}</a:ln>`,
    );
    expect(painted(await drawn(solidFill, 'pdf'))).toEqual(['f 1', 'S 0.5']);
    const lineAlone = shape('rect', `<a:noFill/><a:ln w="12700">${colour('FF0000', 0.5)}</a:ln>`);
    expect(painted(await drawn(lineAlone, 'pdf'))).toEqual(['S 0.5']);
  });

  it('is stated beside the fill’s in SVG and HTML', async () => {
    const both = shape(
      'rect',
      `${colour('FFFFFF', 0.25)}<a:ln w="12700">${colour('FF0000', 0.5)}</a:ln>`,
    );
    for (const to of ['svg', 'html'] as const) {
      const path = /<path [^>]* stroke="#[^>]*>/.exec(await drawn(both, to))![0];
      expect(path).toContain('fill="#FFFFFF" fill-opacity="0.25"');
      expect(path).toContain('stroke-opacity="0.5"');
    }
    const solid = shape('rect', `${colour('FFFFFF')}<a:ln w="12700">${colour('FF0000')}</a:ln>`);
    for (const to of ['svg', 'html'] as const)
      expect(await drawn(solid, to)).not.toContain('-opacity');
  });

  it('is that of the arrowheads it ends in', async () => {
    const arrow = shape(
      'line',
      `<a:ln w="12700">${colour('FF0000', 0.5)}<a:tailEnd type="triangle"/></a:ln>`,
    );
    expect(painted(await drawn(arrow, 'pdf')).sort()).toEqual(['S 0.5', 'f 0.5']);
    for (const to of ['svg', 'html'] as const) {
      expect(await drawn(arrow, to)).toMatch(/ fill="#\w{6}" fill-opacity="0.5"/);
    }
  });
});
