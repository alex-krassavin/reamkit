// A run's shading and its underline lie under its own glyphs on a line set
// right to left. The PDF emitter laid them out in the order the runs were
// written while it drew the glyphs in the order they are seen (UAX #9 L2), so
// in "שלום abc", read right to left and drawn "abc םולש", the rule and the
// shading of "abc" fell under the Hebrew word and the space after it.
import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FetchLike } from '@/core/fonts';
import type { LayoutProfile } from '@/layout/styled-layout';
import { Ream } from '@/core/converter/ream';
import { parseTtf } from '@/core/font';

const ARIMO = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const offline: FetchLike = () => Promise.reject(new Error('offline'));
const latin1 = new TextDecoder('latin1');
const PROFILES: ReadonlyArray<LayoutProfile> = ['word', 'ream', 'libreoffice'];

const SHALOM = 'שלום';
const run = (text: string, rPr = ''): string =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const docx = buildDocxFromBody(
  `<w:p><w:pPr><w:bidi/></w:pPr>${run(`${SHALOM} `, '<w:rtl/>')}${run(
    'abc',
    '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:u w:val="single"/>',
  )}</w:p>`,
);

/** A PDF as Latin-1 text, then every Flate stream of it, inflated. */
function inflated(pdf: Uint8Array): Array<string> {
  const text = latin1.decode(pdf);
  const out: Array<string> = [text];
  const re = /\/FlateDecode[^]*?stream\r?\n/gu;
  for (let m = re.exec(text); m; m = re.exec(text)) {
    const start = m.index + m[0].length;
    try {
      out.push(latin1.decode(unzlibSync(pdf.subarray(start, text.indexOf('endstream', start)))));
    } catch {
      // Not a stream this test reads.
    }
  }
  return out;
}

/**
 * Where the page draws "abc", and where it lays the yellow shading and the
 * rule: the x each starts at, in points.
 */
async function placed(
  profile: LayoutProfile,
): Promise<{ glyphs: number; shading: number; rule: number }> {
  const pdf = await Ream.parse(docx).convert('pdf', {
    fonts: { regular: ARIMO },
    fontFetch: offline,
    layoutProfile: profile,
  });
  const streams = inflated(pdf);
  const cmap = streams.find((s) => s.includes('begincmap'))!;
  const names = new Map<string, string>();
  for (const m of cmap.matchAll(/^<([0-9A-F]{4})> <([0-9A-F]+)>$/gmu)) {
    const units = m[2]!.match(/.{4}/gu)!.map((u) => parseInt(u, 16));
    names.set(m[1]!, String.fromCharCode(...units));
  }
  const page = streams.find((s) => / Tm\b/u.test(s) && / re\b/u.test(s))!;
  let glyphs = NaN;
  for (const m of page.matchAll(
    /(-?[\d.]+) (-?[\d.]+) Tm\s+(?:\/Span[^\n]*\s+)?<([0-9A-F]+)> ?Tj/gu,
  )) {
    const text = m[3]!
      .match(/.{4}/gu)!
      .map((c) => names.get(c) ?? '?')
      .join('');
    if (text === 'abc') glyphs = Number(m[1]);
  }
  // The shading is painted in yellow, the rule in the text's black; each is
  // one rectangle.
  const rect = (colour: string): number => {
    const at = page.indexOf(`${colour} rg`);
    const m = /(-?[\d.]+) (-?[\d.]+) (-?[\d.]+) (-?[\d.]+) re/u.exec(page.slice(at));
    return Number(m![1]);
  };
  return { glyphs, shading: rect('1 1 0'), rule: rect('0 0 0') };
}

/** The same three places on the SVG page. */
async function placedSvg(
  profile: LayoutProfile,
): Promise<{ glyphs: number; shading: number; rule: number }> {
  const svg = new TextDecoder().decode(
    await Ream.parse(docx).convert('svg', {
      fonts: { regular: ARIMO },
      fontFetch: offline,
      layoutProfile: profile,
    }),
  );
  const face = parseTtf(ARIMO);
  const gids = [...'abc'].map((ch) => face.glyphForCodepoint(ch.codePointAt(0)!)).join(',');
  let glyphs = NaN;
  for (const m of svg.matchAll(
    /<g transform="matrix\([^ ]+ 0 0 [^ ]+ ([^ ]+) [^)]+\)"[^>]*>(.*?)<\/g>/gu,
  )) {
    const drawn = [...m[2]!.matchAll(/href="#g\d+-(\d+)"/gu)].map((u) => u[1]).join(',');
    if (drawn === gids) glyphs = Number(m[1]);
  }
  const rect = (fill: string): number =>
    Number(new RegExp(`<rect x="([^"]+)"[^>]*fill="#${fill}"`, 'u').exec(svg)![1]);
  return { glyphs, shading: rect('FFFF00'), rule: rect('000000') };
}

describe('a run decorated on a line set right to left', () => {
  for (const profile of PROFILES) {
    it(`lays its shading and its rule under its own glyphs under '${profile}'`, async () => {
      for (const at of [await placed(profile), await placedSvg(profile)]) {
        expect(at.glyphs).toBeGreaterThan(0);
        expect(at.shading).toBeCloseTo(at.glyphs, 2);
        expect(at.rule).toBeCloseTo(at.glyphs, 2);
      }
    });
  }
});
