// E-PDF EP16 — gradient fills. A docx a:gradFill is parsed into a real gradient
// (not averaged to a solid) and rendered faithfully: SVG and HTML emit a
// <linearGradient>/<radialGradient>, docx round-trips the a:gradFill, and the
// PDF/layout path falls back to the gradient's solid average (byte-stable).

import { readFileSync } from 'node:fs';

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { PdfDict, PdfValue } from '@/pdf/objects';
import { Ream } from '@/core/converter/ream';
import { OpcPackage } from '@/core/opc';
import { PdfFile } from '@/pdf-reader/document';
import { readFunction } from '@/pdf-reader/function';
import { parseDocument } from '@/word/document-parser';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const decoder = new TextDecoder();

const shapeRun = (spPrInner: string): string =>
  `<w:r><w:drawing>
    <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
      <wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Shape 1"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>${spPrInner}</wps:spPr>
            <wps:bodyPr/>
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:inline>
  </w:drawing></w:r>`;

const GRAD =
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:gradFill><a:gsLst>' +
  '<a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
  '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>' +
  '</a:gsLst><a:lin ang="0"/></a:gradFill>';

const gradientDocx = (): Uint8Array => buildDocxFromBody(`<w:p>${shapeRun(GRAD)}</w:p>`);

describe('gradient fills (E-PDF EP16)', () => {
  it('renders a gradient shape as an SVG linearGradient with its stops', async () => {
    const svg = new TextDecoder().decode(
      await Ream.parse(gradientDocx()).convert('svg', { fonts: FONTS }),
    );
    expect(svg).toContain('<linearGradient');
    expect(svg).toContain('stop-color="#FF0000"');
    expect(svg).toContain('stop-color="#0000FF"');
    expect(svg).toContain('fill="url(#grad0)"');
  });

  it("centres a radial gradient where DrawingML puts it, in the shape's y-up box", async () => {
    // `fillToRect` collapsed onto the top-left corner lights the shape from
    // there. The box is the shape's local one, y up, so the top of this one of
    // 144 × 72 pt is y = 72 in it; the sweep runs into the circle round the box
    // (see sweep-circles.test.ts), as in a PDF.
    const radial = GRAD.replace(
      '<a:lin ang="0"/>',
      '<a:path path="circle"><a:fillToRect l="0" t="0" r="100000" b="100000"/></a:path>',
    );
    const svg = new TextDecoder().decode(
      await Ream.parse(buildDocxFromBody(`<w:p>${shapeRun(radial)}</w:p>`)).convert('svg', {
        fonts: FONTS,
      }),
    );
    expect(svg).toMatch(
      /<radialGradient id="grad\d+" gradientUnits="userSpaceOnUse" cx="72" cy="36" r="82.3902" fx="0" fy="72">/u,
    );
  });

  it('renders a gradient shape as an HTML inline-SVG gradient', async () => {
    const html = new TextDecoder().decode(await Ream.parse(gradientDocx()).convert('html'));
    expect(html).toContain('<linearGradient');
    expect(html).toContain('stop-color="#FF0000"');
    expect(html).toContain('stop-color="#0000FF"');
  });

  it('round-trips the gradient through docx', async () => {
    const out = await Ream.parse(gradientDocx()).convert('docx');
    const reparsed = parseDocument(OpcPackage.open(out).getMainDocument().data);
    const shape = reparsed.find((el) => el.kind === 'shape');
    expect(shape?.kind).toBe('shape');
    if (shape?.kind !== 'shape') return;
    expect(shape.shape.fill.kind).toBe('gradient');
    expect(shape.shape.fill.gradient?.stops).toEqual([
      { offset: 0, colorHex: 'FF0000' },
      { offset: 1, colorHex: '0000FF' },
    ]);
  });

  it('emits a gradient as a PDF axial shading pattern (E-PDF EP16b)', async () => {
    const pdf = await Ream.parse(gradientDocx()).convert('pdf', { fonts: FONTS });
    const file = PdfFile.parse(pdf);
    const page = file.pages()[0]!;
    const patterns = file.get(page.resources!, 'Pattern');
    expect(patterns instanceof Map).toBe(true);
    const pattern = file.resolve((patterns as PdfDict).get('Sh0')!);
    expect((pattern as PdfDict).get('PatternType')).toBe(2);
    const shading = file.resolve((pattern as PdfDict).get('Shading')!);
    expect((shading as PdfDict).get('ShadingType')).toBe(2); // axial (a:lin)
    const at = readFunction(file, (shading as PdfDict).get('Function'))!;
    expect(at([0])).toEqual([1, 0, 0]); // FF0000
    expect(at([1])).toEqual([0, 0, 1]); // 0000FF
    const content = new TextDecoder('latin1').decode(file.pageContent(page));
    expect(content).toContain('/Pattern cs');
    expect(content).toContain('/Sh0 scn');
  });

  it('holds a stop that does not start at the edge where the file puts it', async () => {
    // §20.1.8.36 — a ramp whose first stop sits a fifth of the way along holds
    // its first colour flat for that fifth and only then begins. Dragged back
    // to the edge, the whole ramp stretches over it: themes.pptx's last slide
    // states exactly that and its background came out a bucket too dark across
    // the middle of the page.
    const offset =
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:gradFill><a:gsLst>' +
      '<a:gs pos="20000"><a:srgbClr val="FF0000"/></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>' +
      '</a:gsLst><a:lin ang="0"/></a:gradFill>';
    const pdf = await Ream.parse(buildDocxFromBody(`<w:p>${shapeRun(offset)}</w:p>`)).convert(
      'pdf',
      { fonts: FONTS },
    );
    const file = PdfFile.parse(pdf);
    const page = file.pages()[0]!;
    const patterns = file.get(page.resources!, 'Pattern') as PdfDict;
    const pattern = file.resolve(patterns.get('Sh0')!) as PdfDict;
    const shading = file.resolve(pattern.get('Shading')!) as PdfDict;
    const fn = file.resolve(shading.get('Function')!) as PdfDict;
    // A stitching function: red held to 0.2, then red → blue over the rest.
    expect(fn.get('FunctionType')).toBe(3);
    expect(fn.get('Bounds')).toEqual([0.2]);
    const parts = (fn.get('Functions') as Array<PdfValue>).map((f) => file.resolve(f) as PdfDict);
    expect(parts[0]?.get('C0')).toEqual([1, 0, 0]);
    expect(parts[0]?.get('C1')).toEqual([1, 0, 0]);
    expect(parts[1]?.get('C1')).toEqual([0, 0, 1]);
  });

  it('reaches the edge on every side of the point a sweep in rectangles starts from', async () => {
    // Word's print (probe grd16): out of the top left corner the last colour
    // stands at the two sides across, not halfway to them; out of a point a
    // fifth of the way in it is as far to the near side as to the far one.
    const sweep = async (fillToRect: string): Promise<(x: number, y: number) => string> => {
      // A stop halfway has the colours mixed evenly, so that they say how far
      // along the sweep a place is.
      const fill = GRAD.replace(
        '<a:lin ang="0"/>',
        `<a:path path="rect"><a:fillToRect ${fillToRect}/></a:path>`,
      ).replace(
        '<a:gs pos="100000">',
        '<a:gs pos="50000"><a:srgbClr val="800080"/></a:gs><a:gs pos="100000">',
      );
      const pdf = await Ream.parse(buildDocxFromBody(`<w:p>${shapeRun(fill)}</w:p>`)).convert(
        'pdf',
        { fonts: FONTS },
      );
      const file = PdfFile.parse(pdf);
      const dictOf = (v: PdfValue): PdfDict => file.resolve(v) as PdfDict;
      const [page] = file.pages();
      const patterns = dictOf(file.get(page!.resources!, 'Pattern'));
      const [pattern] = patterns.keys();
      const shading = dictOf(file.get(dictOf(file.get(patterns, pattern!)), 'Shading'));
      const [x0, x1, y0, y1] = file.get(shading, 'Domain') as Array<number>;
      const at = readFunction(file, file.get(shading, 'Function'))!;
      // A place in the box, down from its top left corner; its frame is y up.
      return (x, y) =>
        at([x0! + x * (x1! - x0!), y1! - y * (y1! - y0!)])
          .map((c) => String(Math.round(c * 100)))
          .join(' ');
    };
    const corner = await sweep('l="0" t="0" r="100000" b="100000"');
    expect(corner(0, 0)).toBe('100 0 0');
    expect(corner(0.5, 0.25)).toBe('50 0 50');
    expect(corner(0.25, 0.75)).toBe('25 0 75');
    expect(corner(1, 0)).toBe('0 0 100');
    const inside = await sweep('l="20000" t="50000" r="80000" b="50000"');
    expect(inside(0.2, 0.5)).toBe('100 0 0');
    expect(inside(0.1, 0.5)).toBe('50 0 50');
    expect(inside(0.6, 0.5)).toBe('50 0 50');
    expect(inside(0.2, 0.75)).toBe('50 0 50');
  });

  // Word, Excel and PowerPoint mix two colours on a curve: halfway from red to
  // blue each stands at BC and not at 80 (probes grd16 and grd17).
  it('mixes two colours as Office does, in a PDF, an SVG and HTML alike', async () => {
    const middle = async (
      layoutProfile?: LayoutProfile,
    ): Promise<{ pdf: string; svg: Array<string> }> => {
      const options = { fonts: FONTS, ...(layoutProfile ? { layoutProfile } : {}) };
      const pdf = PdfFile.parse(await Ream.parse(gradientDocx()).convert('pdf', options));
      const dictOf = (v: PdfValue): PdfDict => pdf.resolve(v) as PdfDict;
      const patterns = dictOf(pdf.get(pdf.pages()[0]!.resources!, 'Pattern'));
      const shading = dictOf(pdf.get(dictOf(patterns.get('Sh0')!), 'Shading'));
      const hex = readFunction(pdf, shading.get('Function'))!([0.5]).map((c) =>
        Math.round(c * 255).toString(16),
      );
      const svg = decoder.decode(await Ream.parse(gradientDocx()).convert('svg', options));
      return { pdf: hex.join(' '), svg: svg.match(/<stop offset="0\.5"[^>]*>/gu) ?? [] };
    };
    const office = { pdf: 'bc 0 bc', svg: ['<stop offset="0.5" stop-color="#BC00BC"/>'] };
    expect(await middle()).toEqual(office);
    expect(await middle('word')).toEqual(office);
    expect(await middle('libreoffice')).toEqual({ pdf: '80 0 80', svg: [] });
    const html = decoder.decode(await Ream.parse(gradientDocx()).convert('html'));
    expect(html).toContain('<stop offset="0.5" stop-color="#BC00BC"/>');
  });

  it('writes a .docx the two stops of its own file, and a third for an even mix', async () => {
    const written = async (source: Uint8Array): Promise<Array<string>> => {
      const docx = unzipSync(await Ream.parse(source).convert('docx'))['word/document.xml']!;
      return decoder.decode(docx).match(/<a:gs pos="\d+"><a:srgbClr val="\w+"/gu) ?? [];
    };
    expect(await written(gradientDocx())).toEqual([
      '<a:gs pos="0"><a:srgbClr val="FF0000"',
      '<a:gs pos="100000"><a:srgbClr val="0000FF"',
    ]);
    // The two colours of this PDF run evenly, and would not in Word.
    const even = await Ream.parse(gradientDocx()).convert('pdf', {
      fonts: FONTS,
      layoutProfile: 'libreoffice',
    });
    expect(await written(even)).toEqual([
      '<a:gs pos="0"><a:srgbClr val="FF0000"',
      '<a:gs pos="50000"><a:srgbClr val="800080"',
      '<a:gs pos="100000"><a:srgbClr val="0000FF"',
    ]);
  });

  it('fades a stop once, in an SVG and in HTML', async () => {
    const drawn = async (first: string): Promise<Array<string>> => {
      const alpha = (hex: string, val: string): [string, string] => [
        `<a:srgbClr val="${hex}"/>`,
        `<a:srgbClr val="${hex}"><a:alpha val="${val}"/></a:srgbClr>`,
      ];
      const fading = GRAD.replace(...alpha('FF0000', first)).replace(...alpha('0000FF', '40000'));
      const source = buildDocxFromBody(`<w:p>${shapeRun(fading)}</w:p>`);
      const svg = decoder.decode(await Ream.parse(source).convert('svg', { fonts: FONTS }));
      return [svg, decoder.decode(await Ream.parse(source).convert('html'))];
    };
    const last = '<stop offset="1" stop-color="#0000FF" stop-opacity="0.4"/>';
    for (const page of await drawn('100000')) {
      expect(page).toContain('<stop offset="0" stop-color="#FF0000"/>');
      expect(page).toContain(last);
    }
    // No stop is opaque here, and the fill has no transparency on top of theirs.
    for (const page of await drawn('60000')) {
      expect(page).toContain('<stop offset="0" stop-color="#FF0000" stop-opacity="0.6"/>');
      expect(page).toContain(last);
      expect(page).not.toContain('fill-opacity');
    }
  });

  it('reads a PDF shading pattern back into a gradient fill (E-PDF EP16c)', async () => {
    const pdf = await Ream.parse(gradientDocx()).convert('pdf', { fonts: FONTS });
    const back = Ream.parse(pdf);
    const shape = back.flow.body.find(
      (el) => el.kind === 'shape' && el.shape.fill.kind === 'gradient',
    );
    expect(shape?.kind).toBe('shape');
    if (shape?.kind !== 'shape') return;
    const g = shape.shape.fill.gradient;
    expect(g?.kind).toBe('linear');
    const stops = g?.stops ?? [];
    expect(stops[0]?.colorHex).toBe('FF0000');
    expect(stops[stops.length - 1]?.colorHex).toBe('0000FF');
  });

  // §20.1.2.3.1 — a stop's own transparency, read as transparency rather than as
  // a colour washed toward white. The glow on tdf123684's master is three stops
  // at 7%, 6% and nothing, and composited over the paper it was an opaque white
  // disc on a dark slide.
  it('reads a stop’s alpha as the fill’s transparency, colour unwashed', () => {
    const faint =
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' +
      '<a:gradFill><a:gsLst>' +
      '<a:gs pos="0"><a:srgbClr val="80C0FF"><a:alpha val="7000"/></a:srgbClr></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="80C0FF"><a:alpha val="0"/></a:srgbClr></a:gs>' +
      '</a:gsLst><a:path path="circle"/></a:gradFill>';
    const parsed = parseDocument(
      OpcPackage.open(buildDocxFromBody(`<w:p>${shapeRun(faint)}</w:p>`)).getMainDocument().data,
    );
    const el = parsed.find((e) => e.kind === 'shape');
    expect(el?.kind).toBe('shape');
    if (el?.kind !== 'shape') return;
    const fill = el.shape.fill;
    expect(fill.kind).toBe('gradient');
    // The strongest stop decides whether the shape is there at all.
    expect(fill.alpha).toBeCloseTo(0.07, 5);
    expect(fill.gradient?.stops[0]?.alpha).toBeCloseTo(0.07, 5);
    expect(fill.gradient?.stops[1]?.alpha).toBe(0);
    // …and the colour is the stop's own, not a 7% wash of it over white. The
    // recovery is off by a couple of levels — a 7% composite lands every colour
    // within four levels of white, and coming back out multiplies the rounding
    // by fourteen — which is invisible at the opacity it is drawn with.
    const stop = fill.gradient?.stops[0]?.colorHex ?? '';
    for (const [i, want] of [0x80, 0xc0, 0xff].entries()) {
      expect(Math.abs(parseInt(stop.slice(i * 2, i * 2 + 2), 16) - want)).toBeLessThan(10);
    }
  });

  // §11.6.5.2 — a PDF shading has one colour per point and no alpha, so a
  // gradient that FADES OUT is painted through a luminosity mask of the same
  // sweep: white where the stop is opaque, black where it is clear. Painted
  // flat, tdf123684's 7%-and-fading glow was an opaque disc on a dark slide.
  it('paints a fading gradient through a luminosity soft mask', async () => {
    const faint =
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' +
      '<a:gradFill><a:gsLst>' +
      '<a:gs pos="0"><a:srgbClr val="80C0FF"><a:alpha val="7000"/></a:srgbClr></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="80C0FF"><a:alpha val="0"/></a:srgbClr></a:gs>' +
      '</a:gsLst><a:path path="circle"/></a:gradFill>';
    const pdf = await Ream.parse(buildDocxFromBody(`<w:p>${shapeRun(faint)}</w:p>`)).convert(
      'pdf',
      { fonts: FONTS },
    );
    const text = new TextDecoder('latin1').decode(pdf);
    expect(text).toContain('/Luminosity');
    expect(text).toMatch(/\/SMask/u);
    // …and an opaque gradient needs none.
    const plain = await Ream.parse(gradientDocx()).convert('pdf', { fonts: FONTS });
    expect(new TextDecoder('latin1').decode(plain)).not.toContain('/Luminosity');
  });

  it.each(['PDF/A-1b', 'PDF/A-2b', 'PDF/A-3b'] as const)(
    'is the same shading pattern under %s',
    async (pdfA) => {
      const pdf = await Ream.parse(gradientDocx()).convert('pdf', { fonts: FONTS, pdfA });
      const file = PdfFile.parse(pdf);
      const page = file.pages()[0]!;
      const patterns: PdfValue = file.get(page.resources!, 'Pattern');
      expect(patterns instanceof Map).toBe(true);
      expect(new TextDecoder('latin1').decode(pdf)).toContain('/ShadingType 2');
    },
  );
});
