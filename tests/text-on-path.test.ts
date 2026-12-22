import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import type { PathLine, PathSetter, WarpPath } from '@/core/drawingml/text-warp';
import type { TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { followsPath, warpDrop, warpLetters, warpPaths } from '@/core/drawingml/text-warp';
import { FontRegistry, createFontMeasure, parseTtf } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';

// §20.1.9.10 `a:prstTxWarp` — the presets that bend no letter and set the text
// along an arch, a circle or a button's three lines. Word's rule was read letter
// by letter from what Word for Mac prints (probes arcb15, arcd15, arce15 and
// arcg15), PowerPoint's from its own thumbnails of two corpus decks, and
// LibreOffice's from its PDFs of Word's probes.

const line = (above: number, below = 0, width = 100, more: Partial<PathLine> = {}): PathLine => ({
  ink: { above, below, from: 0, to: width },
  align: 'center',
  sizePt: 20,
  heightPt: 24,
  ...more,
});
const BLANK: PathLine = { align: 'center', sizePt: 20, heightPt: 24 };
const paths = (
  preset: string,
  lines: ReadonlyArray<PathLine>,
  by: PathSetter = 'word',
  more: { adjust?: number; fillsPath?: boolean } = {},
): ReadonlyArray<WarpPath | undefined> => warpPaths({ preset, ...more }, by, 300, 160, lines);
const deg = (rad: number): number => Math.round((rad * 180) / Math.PI);

describe('text on a path, as Word sets it', () => {
  it('is made smaller together with its path until its ink fits in the box', () => {
    const [arch] = paths('textArchUp', [line(20, 5)]);
    const k = 150 / (150 + 25);
    expect(arch!.scale).toBeCloseTo(k, 6);
    expect(arch!.rx).toBeCloseTo(150 * k, 6);
    expect(arch!.ry).toBeCloseTo(80 * k, 6);
  });

  it('has each line on a path of its own, by the ink of the two', () => {
    // From 10 pt of ink to 20: 0.35 × 10 + 0.65 × 20; and on to 10: 0.35 × 20 + 0.65 × 10.
    const lines = [line(10), line(20), line(5, 5)];
    const k = 150 / (150 + 16.5 + 13.5 + 20);
    const out = (preset: string): Array<number> =>
      paths(preset, lines).map((p) => Math.round((p!.rx / k - 150) * 1000) / 1000);
    expect(paths('textArchUp', lines)[0]!.scale).toBeCloseTo(k, 6);
    // The last one over the top and round the circle stands on the box's own.
    expect(out('textArchUp')).toEqual([30, 13.5, 0]);
    expect(out('textCircle')).toEqual([30, 13.5, 0]);
    expect(out('textArchDown')).toEqual([0, 16.5, 30]);
  });

  it('deals a button’s lines out over its arch, its middle and its foot', () => {
    const one = paths('textButton', [line(20), line(20), line(20)]);
    expect(one.map((p) => p!.ry !== undefined)).toEqual([true, false, true]);
    expect(one[0]!.sweep).toBeCloseTo(Math.PI, 6);
    expect(one[2]!.sweep).toBeCloseTo(-Math.PI, 6);
    expect(one[1]!.lift).toBe(0);
    // Two in the middle stand about it, their ink and not their paths centred.
    const five = paths('textButton', [line(20), line(20), line(20), line(20), line(20)]);
    const k = five[0]!.scale;
    expect(five[2]!.lift / k).toBeCloseTo((20 + 0.35 * 20 - 0.65 * 20) / 2, 6);
    expect(five[3]!.lift / k).toBeCloseTo((20 + 0.35 * 20 - 0.65 * 20) / 2 - 20, 6);
  });

  it('gives a line that shows nothing no room, but its turn in the button', () => {
    const [first, none, last] = paths('textArchUp', [line(20), BLANK, line(20)]);
    expect(none).toBeUndefined();
    expect((first!.rx - last!.rx) / last!.scale).toBeCloseTo(20, 6);
    const button = paths('textButton', [line(20), BLANK, line(20)]);
    expect(button.map((p) => p && Math.sign(p.sweep))).toEqual([1, undefined, -1]);
  });

  it('begins at the path’s start with its first ink, and ends with its last', () => {
    const inset = (align: PathLine['align']): number => {
      const l = { ...line(20, 0, 100), align, ink: { above: 20, below: 0, from: 2, to: 98 } };
      return paths('textButton', [BLANK, l, BLANK])[1]!.start;
    };
    const k = 150 / 170;
    expect(inset('left')).toBeCloseTo(-2 * k, 6);
    expect(inset('center')).toBeCloseTo((300 - 96) * 0.5 * k - 2 * k, 6);
    expect(inset('right')).toBeCloseTo((300 - 96) * k - 2 * k, 6);
  });

  it('is set smaller where it is longer than its path, and fills it', () => {
    const [, long] = paths('textButton', [BLANK, line(20, 0, 600), BLANK]);
    const k = 150 / 170;
    expect(long!.scale).toBeCloseTo((300 * k) / 600, 6);
    expect(long!.start).toBeCloseTo(0, 6);
  });
});

describe('where a path begins and ends', () => {
  const run = (preset: string, adjust: number, nth = 0): [number, number] => {
    const lines = preset === 'textButton' ? [line(9), line(9), line(9)] : [line(9)];
    const p = paths(preset, lines, 'word', { adjust: adjust * 60000 })[nth]!;
    return [deg(p.from), deg(p.sweep)];
  };

  it('runs an arch from its angle to that angle’s mirror', () => {
    expect(run('textArchUp', 180)).toEqual([180, 180]);
    expect(run('textArchUp', 225)).toEqual([225, 90]);
    expect(run('textArchUp', 150)).toEqual([150, 240]);
    expect(run('textArchUp', 0)).toEqual([0, 180]);
    expect(run('textArchUp', 90)).toEqual([90, 360]);
    expect(run('textArchDown', 0)).toEqual([180, -180]);
    expect(run('textArchDown', 45)).toEqual([135, -90]);
  });

  it('runs a circle round to its mirror, once round from its left', () => {
    expect(run('textCircle', 180)).toEqual([180, 360]);
    expect(run('textCircle', 0)).toEqual([0, 360]);
    expect(run('textCircle', 30)).toEqual([30, 300]);
    expect(run('textCircle', 270)).toEqual([270, 180]);
  });

  it('keeps a button’s two arches on their own halves', () => {
    expect(run('textButton', 180)).toEqual([180, 180]);
    expect(run('textButton', 180, 2)).toEqual([180, -180]);
    expect(run('textButton', 225, 2)).toEqual([135, -90]);
    expect(run('textButton', 135)).toEqual([180, 180]);
    expect(run('textButton', 135, 2)).toEqual([180, -180]);
  });
});

describe('text on a path, as PowerPoint and LibreOffice set it', () => {
  const lines = [line(20, 4), line(16, 6)];
  const out = (preset: string, by: PathSetter): Array<number> =>
    paths(preset, lines, by).map((p) => Math.round(p!.rx - 150));

  it('keeps its size and stands outside the box', () => {
    expect(paths('textArchUp', lines, 'powerpoint')[0]!.scale).toBe(1);
    expect(paths('textArchUp', lines, 'libreoffice')[0]!.scale).toBe(1);
  });

  it('has PowerPoint’s lines a line height apart and LibreOffice’s a size', () => {
    expect(out('textArchUp', 'powerpoint')).toEqual([24, 0]);
    expect(out('textArchDown', 'powerpoint')).toEqual([0, 24]);
    // The first line stands on the path wherever it runs, the others below it.
    expect(out('textArchUp', 'libreoffice')).toEqual([0, -20]);
    expect(out('textArchDown', 'libreoffice')).toEqual([0, 20]);
  });

  it('has the middle of the ink on LibreOffice’s path', () => {
    const [first] = paths('textArchUp', lines, 'libreoffice');
    expect(first!.drop).toBe((20 - 6) / 2);
    expect(paths('textArchUp', lines, 'powerpoint')[0]!.drop).toBeUndefined();
  });

  it('is set as large as fills its path where it is old WordArt, all lines alike', () => {
    const both = paths(
      'textArchDown',
      [line(20, 0, 100), line(20, 0, 50, { align: 'left' })],
      'powerpoint',
      { fillsPath: true },
    );
    const half = Math.PI * 150 * 0.7846; // half the ellipse's way round, Ramanujan's to 0.01
    expect(both[0]!.scale).toBeCloseTo(half / 100, 1);
    expect(both[1]!.scale).toBe(both[0]!.scale);
    // …and the lines as much further apart.
    expect(both[1]!.rx - 150).toBeCloseTo(24 * both[0]!.scale, 6);
  });
});

const frame = (path: WarpPath) => ({
  preset: 'textArchUp',
  boxX: 0,
  boxY: 0,
  boxWidth: 200,
  boxHeight: 200,
  srcX: 0,
  srcWidth: 100,
  srcTop: 50,
  srcHeight: 10,
  path,
});
const quarter: WarpPath = {
  rx: 100,
  ry: 100,
  from: Math.PI,
  sweep: Math.PI,
  lift: 0,
  scale: 1,
  start: 0,
};

describe('a letter on a path', () => {
  const FACE = {
    unitsPerEm: 1000,
    vmetrics: {
      typoAscent: 700,
      typoDescent: -200,
      typoLineGap: 100,
      winAscent: 900,
      winDescent: 200,
      useTypoMetrics: false,
    },
  };
  it('is turned as the path runs at its middle, and keeps its shape', () => {
    // Its middle a quarter of the way round: at the top of the ring, level.
    const top = Math.PI * 50;
    const [m] = warpLetters(frame({ ...quarter, start: top - 5 }), [10], 1, 0, 10, 50);
    expect(m!.map((v) => Math.round(v * 10) / 10 + 0)).toEqual([1, 0, 0, -1, 95, 0]);
    // And at the path's very start it runs straight up the box's left side.
    const [up] = warpLetters(frame({ ...quarter, start: -5 }), [10], 1, 0, 10, 50);
    expect(up![0]).toBeCloseTo(0, 1);
    expect(up![1]).toBeCloseTo(-1, 2);
    expect(up![4]).toBeCloseTo(0, 1);
    expect(up![5]).toBeCloseTo(105, 1);
  });

  it('leaves the spacing after each letter where it is, and not in the letter', () => {
    const straight: WarpPath = { rx: 100, from: 0, sweep: 0, lift: 0, scale: 0.5, start: 10 };
    const at = warpLetters(frame(straight), [10, 10], 1, 0, 30, 50).map((m) => m![4]);
    expect(at).toEqual([10, 10 + 15 * 0.5]);
    // A run set at half its width takes half the room for each.
    const narrow = warpLetters(frame(straight), [10, 10], 0.5, 0, 10, 50).map((m) => m![4]);
    expect(narrow).toEqual([10, 10 + 5 * 0.5]);
  });

  it('stands with the path at 0.35 of its own line’s height', () => {
    expect(warpDrop(frame(quarter), FACE, 10)).toBeCloseTo((0.35 * 1.1 - 0.2) * 10, 6);
    const typo = { ...FACE, vmetrics: { ...FACE.vmetrics, useTypoMetrics: true } };
    expect(warpDrop(frame(quarter), typo, 10)).toBeCloseTo((0.35 * 1.0 - 0.2) * 10, 6);
    expect(warpDrop(frame({ ...quarter, drop: 3 }), FACE, 10)).toBe(3);
    const { path: _, ...bent } = frame(quarter);
    expect(warpDrop(bent, FACE, 10)).toBe(0);
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const PARSED = parseTtf(FONTS.regular);

/** The lines set along a path on a document's first page. */
function linesOf(
  bytes: Uint8Array,
  layoutProfile: 'ream' | 'word' | 'libreoffice' = 'ream',
): Array<TextLineItem> {
  const { flow } = Ream.parse(bytes);
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  return laid.pages[0]!.commands.flatMap((c) => (c.type === 'line' && c.warp?.path ? [c] : []));
}

/** A text box 300 × 160 pt in a .docx, its words in Roboto at 20 pt. */
const arch = (words: ReadonlyArray<string>, preset = 'textArchUp', body = '', rPr = ''): string =>
  '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="3810000" cy="2032000"/><wp:docPr id="1" name="a"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="2032000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx><w:txbxContent>${words.map((t) => `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/><w:sz w:val="40"/>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`).join('')}</w:txbxContent></wps:txbx>` +
  `<wps:bodyPr wrap="square" ${body || 'lIns="0" tIns="0" rIns="0" bIns="0"'}><a:prstTxWarp prst="${preset}"><a:avLst/></a:prstTxWarp></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const docx = (...args: Parameters<typeof arch>): Uint8Array => buildDocxFromBody(arch(...args));

describe('WordArt on a path through the layout', () => {
  it('is one line however long, in each profile', () => {
    const long = Array.from({ length: 40 }, () => 'words').join(' ');
    for (const profile of ['ream', 'word', 'libreoffice'] as const) {
      const lines = linesOf(docx([long]), profile);
      expect(lines, profile).toHaveLength(1);
      expect(lines[0]!.warp!.path!.scale, profile).toBeLessThan(0.5);
    }
  });

  it('has Word take the box’s insets off it, and LibreOffice not', () => {
    const insets = 'lIns="457200" tIns="0" rIns="0" bIns="228600"';
    const [word] = linesOf(docx(['HHH'], 'textArchUp', insets));
    expect(word!.warp!.boxWidth).toBeCloseTo(300 - 36, 6);
    expect(word!.warp!.boxHeight).toBeCloseTo(160 - 18, 6);
    const [libre] = linesOf(docx(['HHH'], 'textArchUp', insets), 'libreoffice');
    expect(libre!.warp!.boxWidth).toBeCloseTo(300, 6);
    expect(libre!.warp!.path!.scale).toBe(1);
  });

  it('measures the ink and not what surrounds it', () => {
    // Blanks at a line's ends and the spacing after its last letter are not its own.
    const at = (text: string, rPr = ''): WarpPath =>
      linesOf(docx([text], 'textArchUp', '', rPr))[0]!.warp!.path!;
    const cap = (PARSED.capHeight / PARSED.unitsPerEm) * 20;
    expect(at('HHH').scale).toBeCloseTo(150 / (150 + cap), 3);
    const { textWidthPt } = createFontMeasure(PARSED);
    const middle = (p: WarpPath, spaces: number, spacing: number): number =>
      p.start +
      p.scale * (textWidthPt(' '.repeat(spaces) + 'H', 20) + textWidthPt('H', 10) + spacing);
    expect(middle(at('  HHH'), 2, 0)).toBeCloseTo(middle(at('HHH'), 0, 0), 2);
    // Three letters 5 pt apart: the two gaps between them count, the third does not.
    expect(middle(at('HHH', '<w:spacing w:val="100"/>'), 0, 5)).toBeCloseTo(
      middle(at('HHH'), 0, 0),
      2,
    );
  });

  it('draws two sizes with the path at the same share of each', async () => {
    const two = arch(['H']).replace(
      '</w:r></w:p></w:txbxContent>',
      '</w:r><w:r><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/><w:sz w:val="20"/></w:rPr><w:t>H</w:t></w:r></w:p></w:txbxContent>',
    );
    const svg = (await Ream.parse(buildDocxFromBody(two)).convert('svg', {
      fonts: FONTS,
    })) as unknown;
    const text = typeof svg === 'string' ? svg : Buffer.from(svg as Uint8Array).toString();
    const letters = [...text.matchAll(/matrix\(([-\d. ]+)\)/gu)]
      .map((m) => m[1]!.split(' ').map(Number) as [number, number, number, number, number, number])
      .filter(([a, b]) => Math.hypot(a, b) > 5);
    expect(letters).toHaveLength(2);
    expect(Math.hypot(letters[0]![0], letters[0]![1])).toBeCloseTo(
      2 * Math.hypot(letters[1]![0], letters[1]![1]),
      1,
    );
    // The box is 300 × 160 pt from (72, 72); the ellipse is that much smaller.
    const cap = (PARSED.capHeight / PARSED.unitsPerEm) * 20;
    const k = 150 / (150 + cap);
    const half = createFontMeasure(PARSED).textWidthPt('H', 1) / 2;
    const up = warpDrop(frame(quarter), PARSED, 1);
    for (const [a, b, c, d, e, f] of letters) {
      const [x, y] = [e + a * half + c * up - 222, f + b * half + d * up - 152];
      expect(Math.hypot(x / (150 * k), y / (80 * k))).toBeCloseTo(1, 2);
    }
  });
});

/** A slide with one box of 300 × 160 pt whose words follow a path. */
const slide = (words: ReadonlyArray<string>, attrs = ''): Uint8Array =>
  buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="W"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="2032000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      `<p:txBody><a:bodyPr${attrs}><a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp></a:bodyPr><a:lstStyle/>` +
      `${words.map((t) => `<a:p><a:r><a:rPr sz="2000"/><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`,
  ]);

describe('WordArt on a path on a slide', () => {
  it('keeps its size, on the ellipse of the whole box', () => {
    const [only] = linesOf(slide(['HHH']));
    expect(only!.warp!.path).toMatchObject({ scale: 1, rx: 150, ry: 80 });
  });

  it('is read word by word, though its letters stand apart', async () => {
    const pdf = await Ream.parse(slide(['Да HHH'])).convert('pdf', {
      fonts: FONTS,
    });
    const words = [
      ...Buffer.from(pdf as Uint8Array)
        .toString('latin1')
        .matchAll(/\/ActualText <([0-9A-F]+)>>> BDC([\s\S]*?)EMC/gu),
    ];
    expect(words.map((m) => m[1])).toEqual(['FEFF04140430', 'FEFF004800480048']);
    expect(words.map((m) => m[2]!.match(/ Tm/gu)!.length)).toEqual([2, 3]);
  });

  it('fills the path where it is old WordArt, and only then', () => {
    const [old] = linesOf(slide(['HHH'], ' fromWordArt="1"'));
    expect(old!.warp!.path!.scale).toBeGreaterThan(5);
    // Word sets such a box as any other (arcg15, cases 1 to 5).
    const [word] = linesOf(docx(['HHH'], 'textArchUp', 'fromWordArt="1"'));
    expect(word!.warp!.path!.scale).toBeLessThan(1);
  });
});

describe('a VML text path that follows one', () => {
  const vml = (type: number, attrs = ''): Uint8Array =>
    buildDocxFromBody(
      `<w:p><w:r><w:pict><v:shapetype id="_x0000_t${type}" o:spt="${type}"><v:textpath on="t" fitpath="t"/></v:shapetype>` +
        `<v:shape type="#_x0000_t${type}" style="width:300pt;height:160pt" ${attrs}><v:textpath trim="t" style="font-family:&quot;Roboto&quot;" string="HHHHHH"/></v:shape></w:pict></w:r></w:p>`,
    );

  it('is an arch, a circle or a button that its words fill', () => {
    const presets = [144, 145, 146, 147].map((t) => {
      const [only] = linesOf(vml(t), 'word');
      expect(only!.warp!.path!.start).toBeLessThan(0.01);
      expect(only!.warp!.boxWidth).toBeCloseTo(300, 6);
      // Not made smaller for its ink to fit, as Word makes DrawingML's.
      expect(only!.warp!.path!.rx).toBeCloseTo(150, 6);
      return only!.warp!.preset;
    });
    expect(presets).toEqual(['textArchUp', 'textArchDown', 'textCircle', 'textButton']);
    expect(presets.every(followsPath)).toBe(true);
  });

  it('begins where the shape says', () => {
    const [half] = linesOf(vml(144, `adj="${225 * 65536}"`));
    expect(deg(half!.warp!.path!.from)).toBe(225);
    // Angles past the half are written below nothing.
    const [below] = linesOf(vml(144, `adj="${-135 * 65536}"`));
    expect(deg(below!.warp!.path!.sweep)).toBe(90);
  });

  it('comes through a .docx copy as DrawingML’s', async () => {
    const copy = await Ream.parse(vml(144)).convert('docx');
    const shape = JSON.stringify(readDocx(copy).doc.body);
    expect(shape).toContain('"preset":"textArchUp"');
  });
});
