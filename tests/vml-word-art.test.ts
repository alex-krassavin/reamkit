import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import { showPattern } from './fixtures/pdf-show';
import type { BodyElement, Paragraph } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry, createFontMeasure, parseTtf } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { writeHtml } from '@/html/html-writer';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { writeSvg } from '@/svg/svg-writer';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §14.1.2.22 `v:textpath` — the legacy WordArt a Word document holds, and the
// text watermark Word itself writes as one. Word for Mac stretches the letters
// until their ink fills the shape's box (probes wart14, wars14, wmk15): across
// and down alike, on the box less a text box's default insets unless the text
// path is trimmed.

const PNG = buildTinyPng(4, 4, [200, 100, 50, 255]);
const PICTURE =
  '<w:r><w:pict><v:shape style="width:60pt;height:20pt"><v:imagedata r:id="rId9"/></v:shape></w:pict></w:r>';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const PARSED = parseTtf(FONTS.regular);
type Profile = 'ream' | 'word' | 'libreoffice';

const art = (string: string, style: string, attrs = 'stroked="f"', inner = '', path = 'trim="t"') =>
  '<w:r><w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136"><v:textpath on="t" fitshape="t"/></v:shapetype>' +
  `<v:shape id="s" type="#_x0000_t136" style="${style}" ${attrs}>${inner}<v:textpath ${path} style="font-family:&quot;Roboto&quot;" string="${string}"/></v:shape></w:pict></w:r>`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const words = (t: string): string => `<w:r><w:t>${t}</w:t></w:r>`;
/** Word's own watermark, less its size and look: centred in the margins, behind the text. */
const CENTRED =
  'position:absolute;margin-left:0;margin-top:0;z-index:-251658752;mso-position-horizontal:center;' +
  'mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin;';

function contentOf(docx: Uint8Array, layoutProfile: Profile = 'word'): string {
  const pdf = Buffer.from(convertDocxToPdfSync(docx, { fonts: FONTS, layoutProfile })).toString(
    'latin1',
  );
  return [...pdf.matchAll(/stream\r?\n([\s\S]*?)endstream/gu)]
    .map((m) => m[1]!)
    .filter((s) => / T[Jj]/u.test(s))
    .join('\n');
}
const pdfOf = (body: string, profile?: Profile): string =>
  contentOf(buildDocxFromBody(body), profile);

/** Where the letters' ink lies on the page, from the operators that draw them. */
function inkOf(content: string): { x0: number; y0: number; x1: number; y1: number } {
  const loca = new Map<number, [number, number, number, number]>();
  const box = (gid: number): [number, number, number, number] | undefined => {
    if (!loca.size) {
      const measure = createFontMeasure(PARSED);
      for (const ch of 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz') {
        const g = Number.parseInt(measure.encodeTextAsCidHex(ch), 16);
        const ink = measure.textInkPt(ch, 1);
        loca.set(g, [ink.left, -ink.below, measure.textWidthPt(ch, 1) - ink.right, ink.above]);
      }
    }
    return loca.get(gid);
  };
  const xs: Array<number> = [];
  const ys: Array<number> = [];
  const size = Number(/\/F\d+ ([\d.]+) Tf/u.exec(content)![1]);
  for (const m of content.matchAll(
    /([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) Tm\n<([0-9A-F]{4})> Tj/gu,
  )) {
    const [a, b, c, d, e, f] = m.slice(1, 7).map(Number) as [
      number,
      number,
      number,
      number,
      number,
      number,
    ];
    const g = box(Number.parseInt(m[7]!, 16));
    if (!g) continue;
    for (const x of [g[0] * size, g[2] * size]) {
      for (const y of [g[1] * size, g[3] * size]) {
        xs.push(a * x + c * y + e);
        ys.push(b * x + d * y + f);
      }
    }
  }
  return { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
}
const sizeOf = (body: string, profile?: Profile): [number, number] => {
  const ink = inkOf(pdfOf(body, profile));
  return [Math.round(ink.x1 - ink.x0), Math.round(ink.y1 - ink.y0)];
};

describe('the letters of a VML WordArt (§14.1.2.22)', () => {
  it('fill its box with their ink, across and down', () => {
    for (const [w, h] of [
      [200, 40],
      [200, 80],
      [90, 120],
    ] as const) {
      const style = `width:${String(w)}pt;height:${String(h)}pt`;
      expect([w, h, sizeOf(p(art('HEAD', style)))]).toEqual([w, h, [w, h]]);
    }
  });

  it('stand where the paragraph sends its line, with something after them in it', () => {
    // fdo77727.docx: a page break; fdo74110.docx: a line break.
    const left = (jc: string, rest: string): number =>
      Math.round(
        inkOf(
          pdfOf(
            p(
              `<w:pPr>${jc}</w:pPr>` +
                art('HEAD', 'width:200pt;height:40pt') +
                `<w:r>${rest}</w:r>`,
            ),
          ),
        ).x0,
      );
    for (const rest of ['', '<w:br/>']) {
      expect([rest, left('', rest)]).toEqual([rest, 72]);
      expect([rest, left('<w:jc w:val="center"/>', rest)]).toEqual([rest, 206]);
      expect([rest, left('<w:jc w:val="right"/>', rest)]).toEqual([rest, 340]);
    }
    // Words in the line go with them: the two together stand at its side.
    const ends = (jc: string): Array<number> => {
      const flow = Ream.parse(
        buildDocxFromBody(
          p(
            `<w:pPr>${jc}</w:pPr>${art('HEAD', 'width:200pt;height:40pt')}<w:r><w:t>and words</w:t></w:r>`,
          ),
        ),
      ).flow;
      const { pages } = layoutStyledDocument(flow.body, {
        ...flowRenderOptions(flow),
        registry: FontRegistry.fromBytes(FONTS),
        layoutProfile: 'word',
      });
      const lines = pages[0]!.commands.filter((c) => c.type === 'line');
      const set = lines.find((c) => !c.warp)!;
      const box = lines.find((c) => c.warp)!.warp!;
      return [box.boxX, set.originX + set.line.contentWidthPt].map((x) => Math.round(x));
    };
    const [from, to] = ends('');
    expect(from).toBe(72);
    expect(to).toBeGreaterThan(272 + 40);
    expect(ends('<w:jc w:val="right"/>')).toEqual([540 - (to! - 72), 540]);
  });

  it('open the page their paragraph opens, and stand on it with its words', () => {
    const body =
      p(words('before')) +
      p(
        '<w:pPr><w:pageBreakBefore/></w:pPr>' +
          art('HEAD', 'width:200pt;height:40pt') +
          words('after'),
      );
    const flow = Ream.parse(buildDocxFromBody(body)).flow;
    const pages = (docx: FlowDoc): Array<number> =>
      layoutStyledDocument(docx.body, {
        ...flowRenderOptions(docx),
        registry: FontRegistry.fromBytes(FONTS),
        layoutProfile: 'word',
      }).pages.map((page) => page.commands.filter((c) => c.type === 'line').length);
    expect(pages(flow)).toEqual([1, 2]);
    expect(pages(Ream.parse(writeDocx(flow).bytes).flow)).toEqual([1, 2]);
  });

  it('leave the insets of a text box where the path is not trimmed', () => {
    const style = 'width:200pt;height:80pt';
    expect(sizeOf(p(art('HEAD', style, 'stroked="f"', '', '')))).toEqual([186, 73]);
    // `fitpath` changes nothing.
    expect(sizeOf(p(art('HEAD', style, 'stroked="f"', '', 'fitpath="t"')))).toEqual([186, 73]);
    // LibreOffice has no insets there.
    expect(sizeOf(p(art('HEAD', style, 'stroked="f"', '', '')), 'libreoffice')[0]).toBe(200);
  });

  it('stand on as many lines as the string has, and break at none of its spaces', () => {
    const rows = (string: string, w: number): number => {
      const content = pdfOf(p(art(string, `width:${String(w)}pt;height:134.8pt`)));
      const at = [...content.matchAll(/ ([-\d.]+) Tm\n/gu)].map((m) => Math.round(Number(m[1])));
      return new Set(at).size;
    };
    for (const w of [90, 180.7, 400]) {
      expect([w, rows('The Space Race', w), rows('WORD-ART', w)]).toEqual([w, 1, 1]);
    }
    expect(rows('two&#10;lines', 400)).toBe(2);
  });

  it('give no room to a line with nothing in it', () => {
    const style = 'width:200pt;height:80pt';
    const one = pdfOf(p(art('HEAD', style)));
    expect(pdfOf(p(art('HEAD&#10;', style)))).toBe(one);
    expect(pdfOf(p(art('&#10;HEAD', style)))).toBe(one);
    expect(pdfOf(p(art('HEAD&#10;&#10;HEAD', style)))).toBe(pdfOf(p(art('HEAD&#10;HEAD', style))));
  });

  it('stand in the bands of a stack, a line in each', () => {
    const stack = art('HEAD&#10;HEAD&#10;HEAD', 'width:200pt;height:160pt').replaceAll(
      '136',
      '167',
    );
    const content = pdfOf(p(stack));
    const base = [...content.matchAll(/ ([-\d.]+) Tm\n/gu)].map((m) => Number(m[1]));
    const last = Math.min(...base);
    const ends = [0, 1, 2].map((n) => Math.max(...base.slice(n * 4, n * 4 + 4)) - last);
    // The second band ends at 0.64 to 0.72 of the box, the third at its foot.
    expect(ends[2]).toBeLessThan(1);
    expect(ends[1]).toBeGreaterThan(160 * 0.28);
    expect(ends[1]).toBeLessThan(160 * 0.37);
    expect(ends[0]).toBeGreaterThan(160 * 0.7);
  });

  it('break first at the size they state, where DrawingML holds them', () => {
    // Word breaks "HEAD EDGE" of 60 pt in a box of 250 and stretches both lines.
    const rows = (profile: Profile, wrap: string): number => {
      const e = (n: number): string => String(n * 12700);
      const content = pdfOf(
        p(
          '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
            `<wp:extent cx="${e(250)}" cy="${e(80)}"/><wp:docPr id="1" name="a"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
            `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(250)}" cy="${e(80)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
            '<wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:sz w:val="120"/></w:rPr><w:t>HEAD EDGE</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
            `<wps:bodyPr wrap="${wrap}"><a:prstTxWarp prst="textPlain"><a:avLst/></a:prstTxWarp></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`,
        ),
        profile,
      );
      return new Set([...content.matchAll(/ ([-\d.]+) Tm\n/gu)].map((m) => m[1])).size;
    };
    expect(rows('word', 'square')).toBe(2);
    expect(rows('word', 'none')).toBe(1);
    expect(rows('libreoffice', 'square')).toBe(1);
  });

  it('take the path’s face, its bold and its italic', () => {
    const run = (style: string) => {
      const { doc } = readDocx(
        buildDocxFromBody(
          p(
            '<w:r><w:pict><v:shape style="width:90pt;height:30pt">' +
              `<v:textpath style="${style}" string="Art"/></v:shape></w:pict></w:r>`,
          ),
        ),
      );
      const block = doc.body[0]!;
      const text = block.kind === 'shape' ? block.shape.text! : undefined;
      const first = text!.content[0]! as Extract<BodyElement, { kind: 'paragraph' }>;
      return first.paragraph.runs[0]!.properties;
    };
    expect(run('font-family:&quot;Arial Black&quot;;font-weight:bold')).toMatchObject({
      bold: true,
      fontFamily: { ascii: 'Arial Black' },
    });
    expect(run('font-family:&quot;Georgia&quot;;font-style:italic')).toMatchObject({
      italic: true,
      fontFamily: { ascii: 'Georgia' },
    });
  });

  it('draws nothing for a shape that names no string or no size', () => {
    expect(pdfOf(p('<w:r><w:pict><v:shape style="width:100pt;height:50pt"/></w:pict></w:r>'))).toBe(
      '',
    );
    expect(
      pdfOf(p('<w:r><w:pict><v:shape><v:textpath string="X"/></v:shape></w:pict></w:r>')),
    ).toBe('');
  });

  it('are a v:shape’s: a v:rect with a text path is the box it is', () => {
    const rect =
      '<w:r><w:pict><v:rect style="position:absolute;width:200pt;height:80pt" fillcolor="#ffff99">' +
      '<v:textpath on="t" string="HEAD"/><v:textbox><w:txbxContent><w:p><w:r><w:t>words</w:t></w:r></w:p>' +
      '</w:txbxContent></v:textbox></v:rect></w:pict></w:r>';
    const { body } = readDocx(buildDocxFromBody(p(rect))).doc;
    const shape = body.find((b) => b.kind === 'shape')!.shape;
    expect(shape.fill).toMatchObject({ kind: 'solid', colorHex: 'FFFF99' });
    expect(shape.text?.warp).toBeUndefined();
    expect(JSON.stringify(shape.text?.content)).toContain('words');
  });

  it('are not taken for those of a text box that holds a WordArt', () => {
    // fdo78300.docx: read as WordArt itself, the text box lost its other words.
    const content = pdfOf(
      p(
        '<w:r><w:pict><v:shape style="position:absolute;width:300pt;height:200pt"><v:textbox><w:txbxContent>' +
          p(words('beside')) +
          p(art('HEAD', 'width:100pt;height:20pt')) +
          '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>',
      ),
    );
    expect(content).toMatch(showPattern(PARSED, 'beside'));
    expect([...content.matchAll(/> Tj/gu)].length).toBeGreaterThanOrEqual(5);
  });
});

describe('the look of a VML WordArt', () => {
  const look = (attrs: string, inner = ''): string =>
    pdfOf(p(art('HEAD', 'width:200pt;height:40pt', attrs, inner)));

  it('is white in a black line of 0.75 pt where the shape states nothing', () => {
    const content = look('');
    expect(content).toContain('2 Tr 0.75 w');
    expect(content).toContain('0 0 0 RG');
    expect(content).toContain('1 1 1 rg');
  });

  it('is the outline alone where the shape is not filled', () => {
    const content = look('filled="f" strokecolor="navy" strokeweight="1.5pt"');
    expect(content).toContain('1 Tr 1.5 w');
    expect(content).toContain('0 0 0.502 RG');
  });

  it('takes a named colour and one of three digits', () => {
    expect(look('fillcolor="silver" stroked="f"')).toContain('0.753 0.753 0.753 rg');
    expect(look('fillcolor="#c00" stroked="f"')).toContain('0.8 0 0 rg');
    expect(look('fillcolor="#c00" stroked="f"')).not.toMatch(/[12] Tr/u);
  });

  it('takes the mean of a gradient, and black for a picture', () => {
    // White to #aaa, mixed as Word mixes them: its white end alone would leave
    // nothing to read.
    expect(look('stroked="f"', '<v:fill color2="#aaa" type="gradient"/>')).toContain(
      '0.886 0.886 0.886 rg',
    );
    const docx = buildDocxFromBody(
      p(
        art('HEAD', 'width:200pt;height:40pt', 'stroked="f"', '<v:fill r:id="rId9" type="frame"/>'),
      ),
      { images: { rId9: { bytes: PNG, extension: 'png', contentType: 'image/png' } } },
    );
    expect(contentOf(docx)).toContain('0 0 0 rg');
  });

  it('lets the page through its fill, the opacity written either way', () => {
    for (const opacity of ['.5', '32768f', '50%']) {
      const docx = buildDocxFromBody(
        p(art('HEAD', 'width:200pt;height:40pt', '', `<v:fill opacity="${opacity}"/>`)),
      );
      const pdf = Buffer.from(
        convertDocxToPdfSync(docx, { fonts: FONTS, layoutProfile: 'word' }),
      ).toString('latin1');
      expect(pdf).toMatch(/\/GSt0 <<\/ca 0\.5>>/u);
      expect(contentOf(docx)).toContain('/GSt0 gs');
    }
  });

  it('goes back to solid for the words after it', () => {
    const content = pdfOf(
      p(
        art('HEAD', `width:200pt;height:40pt;${CENTRED}`, '', '<v:fill opacity=".5"/>') +
          words('x'),
      ),
    );
    // The state is set inside a saved one, and the words follow the restore.
    expect(content.indexOf('/GSt0 gs')).toBeLessThan(content.lastIndexOf('Q\n'));
    expect(content.slice(content.lastIndexOf('Q\n'))).toMatch(showPattern(PARSED, 'x'));
  });
});

describe('a text watermark as Word writes it', () => {
  const mark = (more = 'rotation:315'): string =>
    art('DRAFT', `width:300pt;height:100pt;${more};${CENTRED}`, 'fillcolor="silver" stroked="f"');

  it('stands in the middle of the margins, turned, and takes no room', () => {
    const plain = pdfOf(p(words('letter')));
    const content = pdfOf(p(mark() + words('letter')));
    const place = (c: string): string | undefined =>
      /1 0 0 1 ([\d.]+ [\d.]+) Tm/u.exec(c.slice(c.lastIndexOf('BT')))?.[1];
    expect(place(content)).toBe(place(plain));
    // Behind the words, so drawn before them.
    expect(content.indexOf('0.753 0.753 0.753 rg')).toBeLessThan(content.lastIndexOf('BT'));
    const ink = inkOf(content.slice(0, content.lastIndexOf('BT')));
    expect((ink.x0 + ink.x1) / 2).toBeCloseTo(306, 0);
    expect((ink.y0 + ink.y1) / 2).toBeCloseTo(396, 0);
    // 300 x 100 at 45 degrees is a square of 283 pt.
    expect(ink.x1 - ink.x0).toBeGreaterThan(250);
    expect(Math.abs(ink.x1 - ink.x0 - (ink.y1 - ink.y0))).toBeLessThan(12);
  });

  it('is kept beside a picture of the same paragraph', () => {
    // fdo78659.docx: a header's picture in the line, and the watermark.
    const docx = buildDocxFromBody(p(mark() + PICTURE + mark('rotation:0')), {
      images: { rId9: { bytes: PNG, extension: 'png', contentType: 'image/png' } },
    });
    const { body } = readDocx(docx).doc;
    expect(body.map((b) => b.kind)).toEqual(['shape', 'shape', 'paragraph']);
    const content = contentOf(docx);
    expect([...content.matchAll(/> Tj/gu)]).toHaveLength(10);
    expect(content).toMatch(/\/Im\d+ Do/u);
  });

  it('turns the other way when it is mirrored about one axis', () => {
    // Its first letter stands low for 315 degrees and high for the mirror of it.
    const slope = (more: string): number => {
      const m = /([-\d.]+) ([-\d.]+) [-\d.]+ [-\d.]+ [-\d.]+ [-\d.]+ Tm\n<[0-9A-F]{4}> Tj/u.exec(
        pdfOf(p(mark(more))),
      )!;
      return Math.sign(Number(m[2]));
    };
    expect(slope('rotation:30')).toBe(-1);
    expect(slope('rotation:30;flip:x')).toBe(1);
  });

  const copyOf = (body: string): FlowDoc =>
    readDocx(writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes).doc;

  it('comes through a .docx copy with its place, its turn, its stretch and its look', () => {
    const body = p(
      art(
        'DRAFT',
        `width:300pt;height:100pt;rotation:315;${CENTRED}`,
        'fillcolor="#c00" strokecolor="navy"',
        '<v:fill opacity=".25"/>',
      ) + words('letter'),
    );
    const before = readDocx(buildDocxFromBody(body)).doc;
    const shapeOf = (d: FlowDoc) => {
      const found = d.body.flatMap((b) => (b.kind === 'shape' ? [b.shape] : []));
      expect(found).toHaveLength(1);
      return found[0]!;
    };
    const a = shapeOf(before);
    const b = shapeOf(copyOf(body));
    expect(b.text!.warp).toEqual({ preset: 'textPlain' });
    expect(b.transform).toEqual(a.transform);
    const middle = { relativeFrom: 'margin', align: 'center' };
    expect(b.float).toMatchObject({ behind: true, wrap: 'none', posH: middle, posV: middle });
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes).getMainDocument()
        .data,
    );
    expect(xml).toContain(
      '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="CC0000"><w14:alpha w14:val="75000"/>',
    );
    expect(xml).toMatch(
      /<w14:textOutline w14:w="9525"[^>]*><w14:solidFill><w14:srgbClr w14:val="000080"/u,
    );
    // Word breaks a line at the size it states before it stretches it: five
    // letters of 25 pt go on one line of 300 pt, and of 100 pt they do not.
    const size = Number(/<w:sz w:val="(\d+)"/u.exec(xml)![1]) / 2;
    expect(size * 5).toBeLessThan(300 - 14.4);
  });

  it('is drawn the same in SVG', () => {
    const flow = Ream.parse(
      buildDocxFromBody(
        p(
          art(
            'DRAFT',
            `width:300pt;height:100pt;${CENTRED}`,
            'fillcolor="#c00" strokecolor="navy"',
            '<v:fill opacity=".25"/>',
          ),
        ),
      ),
    ).flow;
    const laid = layoutStyledDocument(flow.body, {
      ...flowRenderOptions(flow),
      registry: FontRegistry.fromBytes(FONTS),
      layoutProfile: 'word',
    });
    const svg = new TextDecoder().decode(writeSvg(laid).bytes);
    expect(svg).toContain(
      'fill="#CC0000" fill-opacity="0.25" stroke="#000080" stroke-width="0.75"',
    );
    // Round the letters as they stand on the page, so the stretch leaves it so.
    expect(svg).toMatch(/<path d="[^"]*" fill="#CC0000" fill-opacity="0.25" stroke="#000080"/u);
    expect(svg).not.toContain('vector-effect');
    expect(new TextDecoder().decode(writeHtml(flow).bytes)).toContain('color:#CC000040');
  });
});
