import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { softShadow } from './fixtures/read-shadow';
import type { RunProperties } from '@/core/document-model';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { shadowOfLetters } from '@/core/drawingml/shape-shadow';
import { drawnParagraphsXml } from '@/core/drawingml/text-xml';

// §20.1.8.45 `a:outerShdw` in an `a:rPr`, and that of a shape that is not filled.
// Excel's prints of our probes shd1, dml1 and dml2 say which letters cast what.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const HARD = 'blurRad="0" dist="127000" dir="0"';
/** How far that falls from letters of 40 pt that state it themselves: 0.4 + 9.6 × (40 / 77) ** 0.7. */
const NEAR = 6.47;
const effects = (attrs: string, hex = 'FF00FF', mods = ''): string =>
  `<a:effectLst><a:outerShdw ${attrs}><a:srgbClr val="${hex}">${mods}</a:srgbClr></a:outerShdw></a:effectLst>`;
const GLOW = '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>';
const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;

interface Look {
  readonly rPr?: string;
  readonly attrs?: string;
  readonly under?: string;
  readonly spPr?: string;
  readonly body?: string;
  readonly xfrm?: string;
  readonly text?: string;
}
const box = (look: Look = {}): string => {
  const { rPr = '', attrs = '', under = '', spPr = '', body = '', xfrm = '', text = 'HI' } = look;
  return (
    '<p:sp><p:nvSpPr><p:cNvPr id="5" name="B"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>' +
    `<a:xfrm ${xfrm}><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</p:spPr><p:txBody><a:bodyPr>${body}</a:bodyPr>` +
    `<a:lstStyle><a:lvl1pPr><a:defRPr>${under}</a:defRPr></a:lvl1pPr></a:lstStyle>` +
    text
      .split('|')
      .map((t) => `<a:p><a:r><a:rPr sz="4000" ${attrs}>${rPr}</a:rPr><a:t>${t}</a:t></a:r></a:p>`)
      .join('') +
    '</p:txBody></p:sp>'
  );
};
const deckOf = (look: Look): Uint8Array => buildPptx([box(look)], { layoutMaster: {} });

const wordsOf = (look: Look): RunProperties => {
  const [shape] = Ream.parse(deckOf(look)).flow.body.filter((el) => el.kind === 'shape');
  const [inner] = shape!.shape.text!.content;
  if (inner?.kind !== 'paragraph') throw new Error('no words');
  return inner.paragraph.runs[0]!.properties;
};

interface Box {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
}
type Matrix = ReadonlyArray<number>;

/** The box of a path's points where a matrix takes them. */
function boxOf(d: string, [a, b, c, e, f, g]: Matrix): Box {
  const n = [...d.matchAll(/-?[\d.]+/g)].map((m) => Number(m[0]));
  const xs: Array<number> = [];
  const ys: Array<number> = [];
  for (let i = 0; i + 1 < n.length; i += 2) {
    xs.push(a! * n[i]! + c! * n[i + 1]! + f!);
    ys.push(b! * n[i]! + e! * n[i + 1]! + g!);
  }
  return {
    x0: Math.min(...xs),
    y0: Math.min(...ys),
    x1: Math.max(...xs),
    y1: Math.max(...ys),
  };
}
const joined = (boxes: ReadonlyArray<Box>): Box => ({
  x0: Math.min(...boxes.map((b) => b.x0)),
  y0: Math.min(...boxes.map((b) => b.y0)),
  x1: Math.max(...boxes.map((b) => b.x1)),
  y1: Math.max(...boxes.map((b) => b.y1)),
});
const numbers = (list: string): Array<number> => list.split(' ').map(Number);

/** The letters of a page and the shadows under them, by their boxes; turned lines are left turned back. */
async function drawn(
  look: Look,
  layoutProfile?: LayoutProfile,
): Promise<{ letters: Box; shadows: Array<Box>; svg: string }> {
  const svg = strFromU8(
    await Ream.parse(deckOf(look)).convert('svg', {
      fonts: FONTS,
      ...(layoutProfile ? { layoutProfile } : {}),
    }),
  );
  return drawnIn(svg);
}
function drawnIn(svg: string): { letters: Box; shadows: Array<Box>; svg: string } {
  const glyphs = new Map(
    [...svg.matchAll(/<path id="(g[^"]+)" d="([^"]+)"/g)].map((m) => [m[1]!, m[2]!]),
  );
  const letters = [
    ...svg.matchAll(/<g transform="matrix\(([^)]+)\)" fill="[^"]+">((?:<use[^>]*>)+)<\/g>/g),
  ].flatMap(([, matrix, uses]) =>
    [...uses!.matchAll(/href="#([^"]+)"(?: x="([^"]+)")?/g)].map((use) => {
      const [a, b, c, d, e, f] = numbers(matrix!) as [
        number,
        number,
        number,
        number,
        number,
        number,
      ];
      const x = Number(use[2] ?? 0);
      return boxOf(glyphs.get(use[1]!)!, [a, b, c, d, e + a * x, f + b * x]);
    }),
  );
  const shadows = [
    ...svg.matchAll(
      /<g opacity="[\d.]+"[^>]*><path d="([^"]+)" fill="#[^>]*matrix\(([^)]+)\)"\/>/g,
    ),
  ].map((m) => boxOf(m[1]!, numbers(m[2]!)));
  return { letters: joined(letters), shadows, svg };
}
const expectBox = (box: Box | undefined, want: Box, digits = 1): void => {
  for (const side of ['x0', 'y0', 'x1', 'y1'] as const) {
    expect(box?.[side], side).toBeCloseTo(want[side], digits);
  }
};
const moved = (b: Box, dx: number, dy: number): Box => ({
  x0: b.x0 + dx,
  y0: b.y0 + dy,
  x1: b.x1 + dx,
  y1: b.y1 + dy,
});

describe('the shadow a run states for its letters', () => {
  it('goes over the one of the level, whatever effects it states', () => {
    const under = effects(HARD, '00FF00');
    expect(wordsOf({ under }).letterShadow?.colorHex).toBe('00FF00');
    expect(wordsOf({ under, rPr: effects(HARD) }).letterShadow?.colorHex).toBe('FF00FF');
    expect(wordsOf({ under, rPr: '<a:effectLst/>' }).letterShadow).toBeUndefined();
    expect(wordsOf({ under, rPr: GLOW }).letterShadow).toBeUndefined();
    const clear = effects(HARD, '000000', '<a:alpha val="0"/>');
    expect(wordsOf({ rPr: clear }).letterShadow).toBeUndefined();
  });

  it('is a copy of them, one for all the lines of a box', async () => {
    const { letters, shadows } = await drawn({ rPr: effects(HARD), text: 'HI|HI' });
    expect(shadows).toHaveLength(1);
    expectBox(shadows[0], moved(letters, NEAR, 0));
  });

  it.each([
    // Size, distance, and how far Excel's print has it, all in points (its text stands on a grid of 0.24).
    [8, 6, 1.52],
    [12, 6, 1.88],
    [20, 0.5, 0.44],
    [20, 2, 1.03],
    [20, 6, 2.6],
    [20, 24, 9.68],
    [32, 6, 3.42],
    [40, 3, 2.06],
    [40, 12, 7.81],
    [60, 6, 5.1],
  ])('falls from letters of %d pt at %d as far as Excel has it', (size, dist, away) => {
    const stated = { dxPt: dist, dyPt: 0, blurPt: dist, colorHex: '000000', alpha: 1 };
    const { dxPt, blurPt } = shadowOfLetters(stated, size);
    expect(Math.abs(dxPt - away)).toBeLessThan(0.1);
    expect(blurPt).toBe(dxPt);
  });

  it('is never further than stated, however large the letters or small the distance', () => {
    const stated = { dxPt: 0, dyPt: -6, blurPt: 0, colorHex: '000000', alpha: 1 };
    expect(shadowOfLetters(stated, 200)).toEqual(stated);
    const close = { ...stated, dyPt: 0.3 };
    expect(shadowOfLetters(close, 8)).toEqual(close);
  });

  it('falls from small letters as far as from the large ones of the line', async () => {
    const run = (sz: number, t: string): string =>
      `<a:r><a:rPr sz="${sz}">${effects(HARD)}</a:rPr><a:t>${t}</a:t></a:r>`;
    const slide = box().replace(/<a:p>.*<\/a:p>/u, `<a:p>${run(1200, 'H')}${run(4000, 'I')}</a:p>`);
    const { letters, shadows } = drawnIn(
      strFromU8(
        await Ream.parse(buildPptx([slide], { layoutMaster: {} })).convert('svg', { fonts: FONTS }),
      ),
    );
    expectBox(shadows[0], moved(letters, NEAR, 0));
  });

  it('is a picture in greys where it is soft', async () => {
    const soft = effects('blurRad="127000" dist="0"');
    const { letters } = await drawn({ rPr: soft });
    const pdf = await Ream.parse(deckOf({ rPr: soft })).convert('pdf', { fonts: FONTS });
    const { x, width, values } = softShadow(pdf);
    // As far out as the blur can be seen: three sigmas of 0.338 of its radius.
    expect(x).toBeLessThan(letters.x0 - 5);
    expect(x + width).toBeGreaterThan(letters.x1 + 5);
    expect(Math.max(...values)).toBeGreaterThan(100);
  });

  it('falls off to the turned side with a turned box, unless it is held to the page', async () => {
    const quarter = { xfrm: 'rot="5400000"' };
    const at = async (attrs: string): Promise<Box> =>
      (await drawn({ ...quarter, rPr: effects(attrs) })).shadows[0]!;
    const still = await at('blurRad="0" dist="0"');
    expectBox(await at(HARD), moved(still, 0, NEAR));
    expectBox(await at(`${HARD} rotWithShape="0"`), moved(still, NEAR, 0));
  });

  it('has the lines under them and through them', async () => {
    const plain = (await drawn({ rPr: effects(HARD) })).shadows;
    const ruled = await drawn({ rPr: effects(HARD), attrs: 'u="sng"' });
    expect(plain).toHaveLength(1);
    expect(ruled.shadows).toHaveLength(1);
    expect(ruled.shadows[0]!.y1).toBeGreaterThan(plain[0]!.y1 + 2);
  });

  it('is scaled on each line about the point it names of that line’s box', async () => {
    const half = effects('blurRad="0" dist="0" sy="50000" algn="bl"');
    const one = await drawn({ rPr: half });
    // The foot of the line is under the baseline the letters stand on, and stays where it is.
    const foot = 2 * one.shadows[0]!.y1 - one.letters.y1;
    expect(foot - one.letters.y1).toBeGreaterThan(8);
    expect(foot - one.letters.y1).toBeLessThan(11);
    expectBox(one.shadows[0], {
      ...one.letters,
      y0: (foot + one.letters.y0) / 2,
      y1: (foot + one.letters.y1) / 2,
    });
    const two = await drawn({ rPr: half, text: 'HI|HI' });
    expect(two.shadows).toHaveLength(2);
    expectBox(two.shadows[0], one.shadows[0]!);
    expectBox(two.shadows[1], moved(one.shadows[0]!, 0, two.letters.y1 - one.letters.y1));
  });

  it('is scaled about one point for two runs of a line', async () => {
    const half = effects('blurRad="0" dist="0" sx="50000" algn="bl"');
    const run = (rPr: string): string =>
      `<a:r><a:rPr sz="4000">${rPr}${half}</a:rPr><a:t>HI</a:t></a:r>`;
    const slide = box().replace(/<a:p>.*<\/a:p>/u, `<a:p>${run('')}${run(solid('0000FF'))}</a:p>`);
    const svg = strFromU8(
      await Ream.parse(buildPptx([slide], { layoutMaster: {} })).convert('svg', { fonts: FONTS }),
    );
    const { letters, shadows } = drawnIn(svg);
    expect(shadows).toHaveLength(1);
    const wide = shadows[0]!.x1 - shadows[0]!.x0;
    expect(wide).toBeCloseTo((letters.x1 - letters.x0) / 2, 1);
  });

  it('follows letters bent on a path', async () => {
    const body = '<a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp>';
    const { letters, shadows } = await drawn({ rPr: effects(HARD), body });
    expectBox(shadows[0], moved(letters, NEAR, 0));
  });

  it('is as faint as the letters', async () => {
    const half = `<a:solidFill><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:solidFill>`;
    const { svg } = await drawn({ rPr: half + effects(HARD) });
    expect(svg).toMatch(/fill="#FF00FF" fill-opacity="0.5"/);
  });

  it('is none in LibreOffice, bent or level', async () => {
    const body = '<a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp>';
    const rPr = effects(HARD);
    expect((await drawn({ rPr }, 'libreoffice')).shadows).toEqual([]);
    expect((await drawn({ rPr, body }, 'libreoffice')).shadows).toEqual([]);
  });

  it('is told no more, and the effects beside it are', () => {
    const lossesOf = (look: Look): Array<string> =>
      Ream.parse(deckOf(look)).losses.map((l) => l.detail);
    expect(lossesOf({ rPr: effects(HARD) })).toEqual([]);
    expect(lossesOf({ rPr: GLOW })).toEqual(['the glow of a shape’s words']);
  });
});

describe('the shadow of a shape that is not filled', () => {
  const bare = `<a:noFill/>${effects(HARD)}`;

  it.each(['word', 'libreoffice'] as const)('is one of its words under %s', async (profile) => {
    const { letters, shadows } = await drawn({ spPr: bare }, profile);
    expect(shadows).toHaveLength(1);
    expectBox(shadows[0], moved(letters, 10, 0));
  });

  it('is of the shape alone where it is filled, and of the words beside a line', async () => {
    const filled = await drawn({ spPr: solid('00FFFF') + effects(HARD) });
    expect(filled.shadows).toHaveLength(1);
    expect(filled.shadows[0]!.x1 - filled.shadows[0]!.x0).toBeCloseTo(200, 1);
    const spPr = `<a:noFill/><a:ln>${solid('00FFFF')}</a:ln>${effects(HARD)}`;
    for (const profile of ['word', 'libreoffice'] as const) {
      const lined = await drawn({ spPr }, profile);
      expect(lined.shadows).toHaveLength(1);
      expectBox(lined.shadows[0], moved(lined.letters, 10, 0));
      expect(lined.svg).toMatch(/<g opacity="1"><path d="[^"]+" fill="none" stroke="#FF00FF"/);
    }
  });

  it('is none of the words where it is scaled or skewed, but in LibreOffice', async () => {
    const spPr = `<a:noFill/>${effects(`${HARD} sy="50000" algn="bl"`)}`;
    expect((await drawn({ spPr })).shadows).toEqual([]);
    expect((await drawn({ spPr }, 'libreoffice')).shadows).toHaveLength(1);
  });

  it('is cast by the letters and by a shadow of their own', async () => {
    const { letters, shadows, svg } = await drawn({
      spPr: bare,
      rPr: effects('blurRad="0" dist="127000" dir="5400000"', '00FF00'),
    });
    expect(shadows).toHaveLength(3);
    expectBox(shadows[0], moved(letters, 10, NEAR));
    expectBox(shadows[1], moved(letters, 10, 0));
    expectBox(shadows[2], moved(letters, 0, NEAR));
    const colours = [...svg.matchAll(/<g opacity="1"><path d="[^"]+" fill="#(\w+)"/gu)];
    expect(colours.map(([, hex]) => hex)).toEqual(['FF00FF', 'FF00FF', '00FF00']);
  });
});

describe('a written copy', () => {
  const html = async (look: Look): Promise<string> =>
    strFromU8(await Ream.parse(deckOf(look)).convert('html', { fonts: FONTS }));

  it('has it in HTML, of a run and of a shape', async () => {
    const soft = effects('blurRad="127000" dist="127000" dir="5400000"', '112233');
    const css = 'text-shadow:0pt 10pt 6.76pt #112233';
    expect(await html({ rPr: soft })).toContain('text-shadow:0pt 6.47pt 4.37pt #112233');
    expect(await html({ spPr: `<a:noFill/>${soft}` })).toContain(`flex-start;${css}`);
    expect(await html({ spPr: solid('00FFFF') + soft })).not.toContain('text-shadow');
    const lined = `<a:noFill/><a:ln>${solid('00FFFF')}</a:ln>${soft}`;
    expect(await html({ spPr: lined })).toContain(`flex-start;${css}`);
    const flat = effects(`${HARD} sy="50000"`);
    expect(await html({ spPr: `<a:noFill/>${flat}` })).not.toContain('text-shadow');
  });

  it('has both in HTML where a shape and its letters state one', async () => {
    const own = effects('blurRad="0" dist="127000" dir="5400000"', '00FF00');
    const spPr = `<a:noFill/>${effects(HARD)}`;
    expect(await html({ spPr, rPr: own })).toContain(
      'text-shadow:0pt 6.47pt 0pt #00FF00,10pt 0pt 0pt #FF00FF,10pt 6.47pt 0pt #FF00FF',
    );
    const faint =
      '<a:solidFill><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:solidFill>';
    expect(await html({ spPr, rPr: faint })).toContain('text-shadow:10pt 0pt 0pt #FF00FF80');
  });

  it.each([
    // The words run down by their writing mode, up by that and half a turn, and lean by a turn.
    ['5400000', ['0pt 6.47pt', '0pt 10pt'], ['6.47pt 0pt', '10pt 0pt']],
    ['10800000', ['6.47pt 0pt', '10pt 0pt'], ['-6.47pt 0pt', '-10pt 0pt']],
    ['16200000', ['0pt 6.47pt', '0pt 10pt'], ['-6.47pt 0pt', '-10pt 0pt']],
    ['1800000', ['6.47pt 0pt', '10pt 0pt'], ['5.6pt -3.23pt', '8.66pt -5pt']],
  ])('falls in HTML as on the page in a box turned by %s', async (rot, turned, held) => {
    const xfrm = `rot="${rot}"`;
    const falls = async (attrs: string): Promise<Array<string>> => {
      const look = effects(`${HARD}${attrs}`);
      const pages = [
        await html({ xfrm, rPr: look }),
        await html({ xfrm, spPr: `<a:noFill/>${look}` }),
      ];
      return pages.map((page) => /text-shadow:(.*?) 0pt #/u.exec(page)![1]!);
    };
    expect(await falls('')).toEqual(turned);
    expect(await falls(' rotWithShape="0"')).toEqual(held);
  });

  it('casts it in HTML by the ground a sweep of colours is cut out of', async () => {
    const sweep =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
    const page = await html({ rPr: sweep + effects(HARD) });
    expect(page).toContain('filter:drop-shadow(6.47pt 0pt 0pt #FF00FF)');
    expect(page).not.toContain('text-shadow');
    const ofShape = `<a:noFill/>${effects(HARD, '00FF00')}`;
    expect(await html({ spPr: ofShape, rPr: sweep + effects(HARD) })).toContain(
      'filter:drop-shadow(6.47pt 0pt 0pt #FF00FF) drop-shadow(10pt 0pt 0pt #00FF00);text-shadow:none',
    );
  });

  it('has none in HTML that is skewed, and says so', async () => {
    const look = { rPr: effects(`${HARD} kx="-1800000" sy="30000"`), text: 'HI|HI' };
    const { losses, bytes } = await Ream.parse(deckOf(look)).convertWithReport('html', {
      fonts: FONTS,
    });
    expect(strFromU8(bytes)).not.toContain('text-shadow');
    expect(losses.map((l) => l.detail)).toEqual(['a shadow of letters that is scaled or skewed']);
  });

  it('has it in a .docx as Word writes it, before the line round the letters', async () => {
    const rPr =
      `<a:ln w="12700">${solid('FF0000')}</a:ln>` +
      effects('blurRad="50800" dist="38100" dir="2700000"', '000000', '<a:alpha val="40000"/>');
    const docx = await Ream.parse(deckOf({ rPr })).convert('docx');
    expect(strFromU8(unzipSync(docx)['word/document.xml']!)).toContain(
      '<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000" w14:sx="100000" ' +
        'w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000">' +
        '<w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow><w14:textOutline ',
    );
  });

  it('has it in the words of a drawing', () => {
    const properties = wordsOf({ rPr: effects(HARD) });
    const paragraph = { properties: {}, runs: [{ text: 'HI', properties }] };
    const xml = drawnParagraphsXml([{ kind: 'paragraph', paragraph }], () => undefined);
    expect(xml).toContain(
      '<a:effectLst><a:outerShdw blurRad="0" dist="127000" dir="0" rotWithShape="1">',
    );
  });
});

describe('letters of a .ppt with a shadow', () => {
  // [MS-PPT] CFStyle.shadow states no more than that there is one. The colours and the place
  // are those of the .pptx PowerPoint made of 45541_Header.ppt, alterman_security.ppt and others.
  const shadowOn = (ground: string, colorHex: string, shadow?: boolean) => {
    const deck = buildPpt([
      {
        boxes: [
          { shapeType: 1, background: true, fillColorHex: ground },
          {
            anchor: { x: 100, y: 80, w: 2000, h: 600 },
            text: 'Fin',
            charRuns: [
              { length: 3, sizePt: 40, colorHex, ...(shadow === undefined ? {} : { shadow }) },
            ],
          },
        ],
      },
    ]);
    const shapes = Ream.parse(deck).flow.body.flatMap((el) =>
      el.kind === 'shape' ? [el.shape] : [],
    );
    const inner = shapes.find((shape) => shape.text)?.text?.content[0];
    if (inner?.kind !== 'paragraph') throw new Error('no words');
    return inner.paragraph.runs[0]!.properties.letterShadow;
  };

  it.each([
    ['on a light ground', 'FFFFFF', '000000', 'C0C0C0'],
    ['on a light ground, of any colour', 'FFFFFF', 'FF0000', 'C0C0C0'],
    ['on a dark ground', '0066CC', 'F6F002', '000000'],
    ['on a dark ground, black', '0066CC', '000000', 'FFFFFF'],
  ])('cast the one PowerPoint writes for them %s', (_, ground, letters, colorHex) => {
    const cast = shadowOn(ground, letters, true);
    expect(cast).toMatchObject({ colorHex, blurPt: 3, alpha: 1 });
    expect(Math.hypot(cast!.dxPt, cast!.dyPt)).toBeCloseTo(3);
    expect(cast!.dxPt).toBeCloseTo(cast!.dyPt);
  });

  it('cast none where the bit is off or not stated', () => {
    expect(shadowOn('FFFFFF', '000000', false)).toBeUndefined();
    expect(shadowOn('FFFFFF', '000000')).toBeUndefined();
  });
});
