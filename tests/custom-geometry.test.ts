import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { ShapeBlock } from '@/core/document-model';
import type { VectorPath, VectorShape } from '@/core/vector';
import { OpcPackage } from '@/core/opc';
import { Ream } from '@/core/converter/ream';
import { buildShapePaths, paintedParts, shapeTextRect } from '@/core/drawingml/shape-render';
import { emitVectorShape } from '@/pdf/vector-graphics';
import { gradientBoxOf } from '@/core/drawingml/gradient-axis';
import { parseDocument } from '@/word';

// A custom geometry (§20.1.9.8) as Word and Excel for Mac print it. Every number
// here was read from their prints of our probes cg1 and cg2: the two agree in all
// 41 geometries of the first.
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const CX = 1270000; // 100 pt
const CY = 762000; // 60 pt

const LINE = '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
const BLUE = '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>';

const docxOf = (geometry: string, rest = BLUE + LINE, words = ''): Uint8Array =>
  buildDocxFromBody(`<w:p><w:r><w:drawing>
    <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
      <wp:extent cx="${CX}" cy="${CY}"/><wp:docPr id="1" name="Shape"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${CX}" cy="${CY}"/></a:xfrm>
              <a:custGeom>${geometry}</a:custGeom>${rest}</wps:spPr>
            ${words ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` : ''}
            <wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:inline></w:drawing></w:r></w:p>`);

const shapeOf = (docx: Uint8Array): ShapeBlock => {
  const [first] = parseDocument(OpcPackage.open(docx).getMainDocument().data);
  if (first?.kind !== 'shape') throw new Error('no shape');
  return first.shape;
};

const geometryOf = (geometry: string): ShapeBlock['geometry'] => shapeOf(docxOf(geometry)).geometry;
const pathsOf = (geometry: string): Array<VectorPath> =>
  buildShapePaths(geometryOf(geometry), 100, 60);

const pt = (x: number | string, y: number | string): string => `<a:pt x="${x}" y="${y}"/>`;
const move = (x: number | string, y: number | string): string => `<a:moveTo>${pt(x, y)}</a:moveTo>`;
const line = (x: number | string, y: number | string): string => `<a:lnTo>${pt(x, y)}</a:lnTo>`;
const box = (l: number, t: number, r: number, b: number): string =>
  `${move(l, t)}${line(r, t)}${line(r, b)}${line(l, b)}<a:close/>`;
const path = (commands: string, attributes = 'w="1000" h="600"'): string =>
  `<a:path ${attributes}>${commands}</a:path>`;
const paths = (...all: ReadonlyArray<string>): string => `<a:pathLst>${all.join('')}</a:pathLst>`;

/** Where a path's points stand, a shape of 100 by 60 pt taken as 1000 by 600, y down. */
const places = ({ segments }: VectorPath): Array<readonly [number, number]> =>
  segments.flatMap((s) =>
    s.op === 'close' ? [] : [[Math.round(s.x * 10), Math.round((60 - s.y) * 10)] as const],
  );

describe('an arc of a custom geometry', () => {
  const arcTo = (at: [number, number], arc: string, more = ''): Array<readonly [number, number]> =>
    places(pathsOf(paths(path(`${move(...at)}<a:arcTo ${arc}/>${more}`)))[0]!);

  it('counts its angles as the eye sees them, not along the ellipse', () => {
    const end = (at: [number, number], arc: string): readonly [number, number] | undefined =>
      arcTo(at, arc).at(-1);
    // 300 by 100 from 45° by 90°: from one ray to the other, 190 apart. By the
    // ellipse's own parameter it would end 424 away, at 276.
    expect(end([700, 200], 'wR="300" hR="100" stAng="2700000" swAng="5400000"')).toEqual([
      510, 200,
    ]);
    expect(end([700, 300], 'wR="300" hR="120" stAng="1800000" swAng="12000000"')).toEqual([
      434, 88,
    ]);
    expect(end([700, 300], 'wR="300" hR="120" stAng="1800000" swAng="-6000000"')).toEqual([
      572, 83,
    ]);
    // On a circle, and at the quarters of an ellipse, the two are one.
    expect(end([500, 100], 'wR="300" hR="150" stAng="0" swAng="5400000"')).toEqual([200, 250]);
  });

  it('goes round once at most, and through an ellipse of no width in a line', () => {
    const full = 'wR="200" hR="100" stAng="0" swAng=';
    expect(arcTo([700, 300], `${full}"27000000"`, line(900, 500))).toEqual(
      arcTo([700, 300], `${full}"21600000"`, line(900, 500)),
    );
    expect(arcTo([700, 300], `${full}"-27000000"`).at(-1)).toEqual([700, 300]);
    expect(arcTo([500, 100], 'wR="0" hR="100" stAng="16200000" swAng="10800000"')).toEqual([
      [500, 100],
      [500, 300],
    ]);
  });
});

describe('the size a path states', () => {
  const triangle = (w: number, h: number): string =>
    move(0.1 * w, h / 6) + line(0.9 * w, h / 6) + line(0.9 * w, (5 * h) / 6);
  const THERE = [
    [100, 100],
    [900, 100],
    [900, 500],
  ];

  it('is the shape’s own in EMU where it states none, each way by itself', () => {
    expect(places(pathsOf(paths(path(triangle(CX, CY), '')))[0]!)).toEqual(THERE);
    expect(places(pathsOf(paths(path(triangle(CX, CY), 'w="0" h="0"')))[0]!)).toEqual(THERE);
    expect(places(pathsOf(paths(path(triangle(1000, CY), 'w="1000"')))[0]!)).toEqual(THERE);
  });

  it('does not touch the guides, which are worked out in EMU', () => {
    // The middle of the shape's right side, in a path of twice its size.
    const named = path(move('r', 'vc') + line('hc', 'b'), `w="${2 * CX}" h="${CY}"`);
    expect(places(pathsOf(paths(named))[0]!)).toEqual([
      [500, 300],
      [250, 600],
    ]);
  });
});

describe('the formulas of a custom geometry', () => {
  /** What a formula comes to, among guides that stand before it. */
  const worth = (fmla: string, before = ''): number => {
    const geometry = geometryOf(
      `<a:avLst><a:gd name="adj" fmla="val 400"/></a:avLst>` +
        `<a:gdLst>${before}<a:gd name="g" fmla="${fmla}"/></a:gdLst>` +
        paths(path(move('g', 0) + line(0, 0), 'w="1000" h="600"')),
    );
    const [first] = buildShapePaths(geometry, 100, 60)[0]!.segments;
    return first?.op === 'move' ? Math.round(first.x * 1e4) / 1e3 : NaN;
  };

  it('are worked out as the standard says, fractions and all (§20.1.10.27)', () => {
    const WORTH: ReadonlyArray<readonly [string, number]> = [
      ['val 250', 250],
      ['*/ 10 1 3', 3.333],
      ['*/ adj 3 4', 300],
      ['+- adj 300 50', 650],
      ['+/ adj 200 3', 200],
      ['?: 1 200 300', 200],
      ['?: 0 200 300', 300],
      ['?: -1 200 300', 300],
      ['abs -120', 120],
      ['sqrt 90000', 300],
      ['min adj 300', 300],
      ['max adj 300', 400],
      ['mod 200 300 600', 700],
      ['pin 300 adj 350', 350],
      ['pin 450 adj 500', 450],
      ['pin 300 adj 500', 400],
      ['sin 400 1800000', 200],
      ['cos 400 3600000', 200],
      ['tan 400 2700000', 400],
      ['cat2 500 300 400', 300],
      ['sat2 500 300 400', 400],
    ];
    for (const [fmla, value] of WORTH) expect(worth(fmla), fmla).toBeCloseTo(value, 2);
  });

  it('take the arc tangent of y over x in 60000ths of a degree', () => {
    const guide = '<a:gd name="turn" fmla="at2 300 300"/>';
    expect(worth('*/ turn 1 6000', guide)).toBeCloseTo(450, 2);
  });

  it('go by the guides before them, and know a shape’s own names', () => {
    const guide = '<a:gd name="half" fmla="*/ adj 1 2"/>';
    expect(worth('+- half 10 0', guide)).toBe(210);
    const share = (name: string): number => worth(`*/ ${name} 1000 w`);
    expect([share('w'), share('hc'), share('wd4'), share('h'), share('ss')]).toEqual([
      1000, 500, 250, 600, 600,
    ]);
    expect([share('ls'), share('hd4'), share('ssd16'), share('t'), share('b')]).toEqual([
      1000, 150, 37.5, 0, 600,
    ]);
    expect(worth('*/ 3cd8 1 21600')).toBe(375);
    expect(worth('*/ cd4 1 21600')).toBe(250);
  });

  it('draw at whatever size the shape has', () => {
    const geometry = geometryOf(
      '<a:gdLst><a:gd name="in" fmla="*/ ss 1 6"/><a:gd name="x" fmla="+- r 0 in"/></a:gdLst>' +
        paths(path(move('in', 't') + line('x', 't'), '')),
    );
    const ends = (w: number, h: number): Array<number> =>
      buildShapePaths(geometry, w, h)[0]!.segments.map((s) => (s.op === 'close' ? 0 : s.x));
    expect(ends(100, 60)).toEqual([10, 90]);
    expect(ends(300, 120)).toEqual([20, 280]);
  });
});

describe('the paths of a custom geometry', () => {
  const placed = (geometry: string, rest: Partial<VectorShape> = {}): VectorShape => ({
    paths: pathsOf(geometry),
    fillColorHex: '4472C4',
    stroke: { colorHex: 'FF0000', widthPt: 1 },
    transform: [1, 0, 0, 1, 0, 0],
    ...rest,
  });
  const painted = (shape: VectorShape): Array<string> =>
    paintedParts(shape)
      .flatMap((part) => emitVectorShape(part))
      .filter((op) => /^(?:f\*?|S|B\*?|n)$/.test(op) || op.endsWith(' rg'));

  it('are filled one after another and then ruled one after another', () => {
    const two = placed(paths(path(box(100, 50, 600, 400)), path(box(400, 200, 900, 550))));
    const BLUE_RG = '0.266667 0.447059 0.768627 rg';
    expect(painted(two)).toEqual([BLUE_RG, 'f*', BLUE_RG, 'f*', 'S', 'S']);
  });

  it('leave a hole where one path lies over itself, whichever way it runs', () => {
    const back = move(300, 200) + line(300, 400) + line(700, 400) + line(700, 200) + '<a:close/>';
    for (const inner of [box(300, 200, 700, 400), back]) {
      const [only, ...more] = pathsOf(paths(path(box(100, 50, 900, 550) + inner)));
      expect(more).toEqual([]);
      expect(only!.fillRule).toBe('evenodd');
    }
  });

  it('take a shade of the fill, or none, and a line or none', () => {
    const shape = placed(
      paths(
        path(box(0, 0, 100, 600), 'w="1000" h="600" fill="darken"'),
        path(box(200, 0, 300, 600), 'w="1000" h="600" fill="lighten" stroke="0"'),
        path(box(400, 0, 1000, 600), 'w="1000" h="600" fill="none"'),
      ),
    );
    expect(painted(shape)).toEqual([
      '0.160784 0.266667 0.462745 rg',
      'f*',
      '0.560784 0.666667 0.862745 rg',
      'f*',
      'S',
      'S',
    ]);
  });

  it('shade a gradient’s colours, over the paths that are filled', () => {
    const shape = placed(
      paths(
        path(box(500, 100, 1000, 500)),
        path(box(0, 100, 300, 500), 'w="1000" h="600" fill="darken"'),
        path(box(0, 0, 1000, 600), 'w="1000" h="600" fill="none"'),
      ),
      {
        fillGradient: {
          kind: 'linear',
          angle: 0,
          stops: [
            { offset: 0, colorHex: '000000' },
            { offset: 1, colorHex: 'FFFFFF' },
          ],
        },
      },
    );
    const [plain, dark, ...lines] = paintedParts(shape);
    expect(lines).toHaveLength(3);
    for (const part of [plain!, dark!]) {
      expect(gradientBoxOf(part)).toEqual({ minX: 0, minY: 10, maxX: 100, maxY: 50 });
    }
    expect(dark!.fillGradient!.stops.map((s) => s.colorHex)).toEqual(['000000', '999999']);
  });

  it('come out the same in the PDF, the SVG and the HTML', async () => {
    const docx = docxOf(
      paths(
        path(box(0, 0, 400, 600)),
        path(box(500, 0, 900, 600), 'w="1000" h="600" fill="darkenLess" stroke="false"'),
      ),
    );
    const pdf = new TextDecoder('latin1').decode(
      await Ream.parse(docx).convert('pdf', { fonts: FONTS }),
    );
    expect(pdf.includes('0.266667 0.447059 0.768627 rg')).toBe(true);
    expect(pdf.includes('0.215686 0.360784 0.619608 rg')).toBe(true);
    for (const target of ['svg', 'html'] as const) {
      const out = new TextDecoder().decode(
        await Ream.parse(docx).convert(target, { fonts: FONTS }),
      );
      expect(out.includes('fill="#4472C4" fill-rule="evenodd"'), target).toBe(true);
      expect(out.includes('fill="#375C9E" fill-rule="evenodd"'), target).toBe(true);
      expect(out.match(/stroke="#FF0000"/g), target).toHaveLength(1);
    }
  });

  it('are what a VML outline makes of its e', () => {
    const vml = (outline: string): Array<VectorPath> => {
      const docx = buildDocxFromBody(`<w:p><w:r><w:pict>
        <v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:60pt"
          coordsize="1000,600" path="${outline}" fillcolor="#4472C4"/></w:pict></w:r></w:p>`);
      return buildShapePaths(shapeOf(docx).geometry, 100, 60);
    };
    const [one, two] = ['m100,50l600,50,600,400,100,400x', 'm400,200l900,200,900,550,400,550x'];
    expect(vml(`${one}${two}e`).map((p) => p.fillRule)).toEqual(['evenodd']);
    const apart = vml(`${one}e${two}e`);
    expect(apart.map((p) => p.apart)).toEqual([true, true]);
    expect(places(apart[1]!)[0]).toEqual([400, 200]);
  });
});

describe('the text rectangle of a custom geometry (§20.1.9.22)', () => {
  const rect = (l: string, t: string, r: string, b: string): ReturnType<typeof shapeTextRect> =>
    shapeTextRect(
      geometryOf(
        '<a:gdLst><a:gd name="x1" fmla="*/ w 1 4"/><a:gd name="x2" fmla="*/ w 3 4"/></a:gdLst>' +
          `<a:rect l="${l}" t="${t}" r="${r}" b="${b}"/>${paths(path(box(0, 0, 1000, 600)))}`,
      ),
      100,
      60,
    );

  it('goes by the guides, in the shape’s EMU', () => {
    expect(rect('x1', 't', 'x2', 'vc')).toEqual({ left: 25, top: 0, right: 25, bottom: 30 });
    expect(rect('127000', '254000', 'r', 'b')).toEqual({ left: 10, top: 20, right: 0, bottom: 0 });
  });

  it('is the box where it has no room, so that the words are still read', () => {
    expect(rect('l', 't', 'r', 'b')).toBeNull();
    expect(rect('0', '0', '0', '0')).toBeNull();
    expect(rect('x2', 't', 'x1', 'b')).toBeNull();
    expect(rect('0', '0', '1000', '600')).toBeNull();
  });
});

describe('a custom geometry written to a .docx', () => {
  const written = async (docx: Uint8Array): Promise<string> => {
    const out = await Ream.parse(docx).convert('docx', { fonts: FONTS });
    return new TextDecoder().decode(OpcPackage.open(out).getMainDocument().data);
  };

  it('keeps its formulas, its paths and its text rectangle', async () => {
    const xml = await written(
      docxOf(
        '<a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst>' +
          '<a:gdLst><a:gd name="x1" fmla="*/ w adj 100000"/></a:gdLst>' +
          '<a:rect l="x1" t="t" r="r" b="b"/>' +
          paths(
            path(
              `${move('x1', 't')}<a:arcTo wR="x1" hR="hd2" stAng="3cd4" swAng="cd4"/><a:close/>`,
              '',
            ),
            path(box(0, 0, 1000, 600), 'w="1000" h="600" fill="none" stroke="0"'),
          ),
      ),
    );
    expect(xml).toContain('<a:gd name="adj" fmla="val 25000"/>');
    expect(xml).toContain('<a:gd name="x1" fmla="*/ w adj 100000"/>');
    expect(xml).toContain('<a:rect l="x1" t="t" r="r" b="b"/>');
    expect(xml).toContain('<a:arcTo wR="x1" hR="hd2" stAng="3cd4" swAng="cd4"/>');
    expect(xml).toContain('<a:path w="1000" h="600" fill="none" stroke="0">');
  });

  it('states the whole box for the text of a path in numbers, not the path’s size', async () => {
    // Word printed no words at all in a rectangle of 1000 by 600 EMU.
    const xml = await written(docxOf(paths(path(box(0, 0, 1000, 600))), BLUE, 'words'));
    expect(xml).toContain('<a:rect l="l" t="t" r="r" b="b"/>');
  });
});
