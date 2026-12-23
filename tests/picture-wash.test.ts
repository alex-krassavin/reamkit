import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { washLine } from '@/core/drawingml/picture-colors';
import { washVeil } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { writeSvg } from '@/svg/svg-writer';

// §14.1.2.10 `v:imagedata @gain`/`@blacklevel` and §20.1.8.42 `a:lum` — the
// contrast and the brightness a picture is drawn through: how Word washes out a
// picture watermark. The numbers are Word for Mac's print of a grey ramp (our
// probe wash15).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const PNG = buildTinyPng(4, 4, [200, 100, 50, 255]);
const picture = (look: string): string =>
  '<w:p><w:r><w:pict><v:shape style="width:100pt;height:50pt">' +
  `<v:imagedata r:id="rId9"${look}/></v:shape></w:pict></w:r></w:p>`;
const docx = (body: string): Uint8Array =>
  buildDocxFromBody(body, {
    images: {
      rId9: { bytes: PNG, extension: 'png', contentType: 'image/png' },
    },
  });
const pdf = (body: string): string =>
  Buffer.from(convertDocxToPdfSync(docx(body), { fonts: FONTS })).toString('latin1');
const pictures = (text: string): Array<string> =>
  [...text.matchAll(/<<[^>]*\/Subtype \/Image[^>]*>>/gu)]
    .map((m) => m[0])
    .filter((image) => image.includes('/DeviceRGB')); // not its soft mask

const WASHOUT = ' gain="19661f" blacklevel="22938f"';

describe('a picture’s brightness and contrast', () => {
  it('put each channel through the line Word does', () => {
    const at = (gain: number, black: number): [number, number] => {
      const { slope, offset } = washLine({ gain, black });
      return [slope, Number(offset.toFixed(3))];
    };
    // Half the brightness goes on before the contrast and half after it.
    expect(at(0.3, 0.35)).toEqual([0.3, 0.805]);
    expect(at(0.5, 0)).toEqual([0.5, 0.25]);
    expect(at(1, 0.25)).toEqual([1, 0.5]);
    expect(at(0.5, -0.25)).toEqual([0.5, -0.125]);
    expect(at(2, 0.25)).toEqual([2, 0.25]);
    expect(at(2, -0.25)).toEqual([2, -1.25]);
    expect(at(0.3, 0.2)).toEqual([0.3, 0.61]);
  });

  it('are the picture’s colour space in the PDF, which holds it once', () => {
    const text = pdf(picture(WASHOUT) + picture(WASHOUT));
    const [one, ...rest] = pictures(text);
    expect(rest).toEqual([]);
    expect(one).toMatch(
      /\/ColorSpace \[\/DeviceN \[\/ReamRed \/ReamGreen \/ReamBlue\] \/DeviceRGB/u,
    );
    expect(text).toContain('{ 0.3 mul 0.805 add 3 1 roll 0.3 mul 0.805 add 3 1 roll');
  });

  it('leave the picture itself where it is drawn plain as well', () => {
    const both = pictures(pdf(picture('') + picture(WASHOUT)));
    expect(both.map((p) => p.includes('/DeviceN'))).toEqual([false, true]);
  });

  it('read a gain above one as the number it is', () => {
    expect(pdf(picture(' gain="2"'))).toContain('{ 2 mul -0.5 add 3 1 roll');
  });

  it('are a filter in SVG', () => {
    const flow = Ream.parse(docx(picture(WASHOUT))).flow;
    const laid = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes(FONTS),
    });
    const svg = new TextDecoder().decode(writeSvg(laid).bytes);
    expect(svg).toMatch(/<feFuncR type="linear" slope="0\.3" intercept="0\.80[45]\d*"\/>/u);
    expect(svg).toMatch(/<image [^>]*filter="url\(#tint\d+\)"/u);
  });

  it('are a veil over a picture whose samples stay as they are', () => {
    // No veil is whiter than white: as near as one comes to a washout.
    expect(washVeil({ gain: 0.3, black: 0.35 })).toEqual({ alpha: 0.7, grey: 1 });
    expect(washVeil({ gain: 1, black: 0 })).toBeUndefined();
  });
});
