// A Word run's underline in every §17.18.99 ST_Underline kind, as Word for
// Mac saves and draws them (our probes u1–u4: each kind at 8 to 72 pt, mid
// line and twice in one line, saved as .docx and as .doc). The .docx reader
// kept nine kinds, so `words`, the long dash, the dot-dash kinds,
// `dashedHeavy` and the heavy and double waves lost their underline; the .doc
// reader read three `kul` codes and drew every other one single. Word fills
// each pattern in fixed lengths from the start of its run, where we stroked
// one in multiples of the rule's weight from each word's start, and draws a
// wave as a wave, where we drew a plain rule.

import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { UnderlineStyle } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { convertDocxToPdfSync } from '@/core/converter';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

/** Every kind a .docx names, and the model's style for it. */
const KINDS: ReadonlyArray<[string, UnderlineStyle]> = [
  ['single', 'single'],
  ['words', 'words'],
  ['double', 'double'],
  ['thick', 'thick'],
  ['dotted', 'dotted'],
  ['dottedHeavy', 'dottedHeavy'],
  ['dash', 'dash'],
  ['dashedHeavy', 'dashHeavy'],
  ['dashLong', 'dashLong'],
  ['dashLongHeavy', 'dashLongHeavy'],
  ['dotDash', 'dotDash'],
  ['dashDotHeavy', 'dashDotHeavy'],
  ['dotDotDash', 'dotDotDash'],
  ['dashDotDotHeavy', 'dashDotDotHeavy'],
  ['wave', 'wave'],
  ['wavyHeavy', 'wavyHeavy'],
  ['wavyDouble', 'wavyDouble'],
];

/** A .docx of a paragraph a kind, each run underlined in it. */
function docx(kinds: ReadonlyArray<string>, text = (k: string): string => k): Uint8Array {
  return buildDocxFromBody(
    kinds
      .map(
        (k) =>
          `<w:p><w:r><w:rPr><w:sz w:val="40"/><w:u w:val="${k}"/></w:rPr>` +
          `<w:t xml:space="preserve">${text(k)}</w:t></w:r></w:p>`,
      )
      .join(''),
  );
}

/** Each paragraph's first run's underline. */
function underlines(doc: FlowDoc): Array<UnderlineStyle | undefined> {
  return doc.body.flatMap((el) =>
    el.kind === 'paragraph' ? [el.paragraph.runs[0]?.properties.underline] : [],
  );
}

/** The PDF a .docx draws, its content as text. */
function pdfText(bytes: Uint8Array): string {
  return new TextDecoder('latin1').decode(convertDocxToPdfSync(bytes, { fonts: FONTS }));
}

describe('a Word run underlined in each kind', () => {
  it('reads every kind a .docx names, dashedHeavy as the heavy dash', () => {
    expect(underlines(readDocx(docx(KINDS.map(([k]) => k))).doc)).toEqual(KINDS.map(([, s]) => s));
  });

  it("reads every kul code Word saves in a .doc's CHPX", () => {
    // Word for Mac's own .doc of u1: one run in each kind, in KINDS' order.
    const kuls = [1, 2, 3, 6, 4, 20, 7, 23, 39, 55, 9, 25, 10, 26, 11, 27, 43];
    const text = kuls.map(() => 'x\r').join('');
    const doc = readDoc(
      buildDoc([{ text, compressed: false }], {
        formatRuns: kuls.flatMap((underlineKul) => [{ length: 1, underlineKul }, { length: 1 }]),
      }),
    ).doc;
    expect(underlines(doc)).toEqual(KINDS.map(([, s]) => s));
  });

  it('writes every kind back as the .docx named it', () => {
    const written = writeDocx(readDocx(docx(KINDS.map(([k]) => k))).doc).bytes;
    const xml = strFromU8(unzipSync(written)['word/document.xml']!);
    expect([...xml.matchAll(/<w:u w:val="(\w+)"/gu)].map((m) => m[1])).toEqual(
      KINDS.map(([k]) => k),
    );
    expect(underlines(readDocx(written).doc)).toEqual(KINDS.map(([, s]) => s));
  });

  it("fills a dotted rule 1.44 on and 1.44 off from its run's start, on across its words", () => {
    const pdf = pdfText(docx(['dotted'], () => 'dotted  Hxg'));
    const strokes = [
      ...pdf.matchAll(/\[1\.44 1\.44\] ([\d.]+) d\s+[\d.]+ [\d.]+ [\d.]+ RG\s+([\d.]+) [\d.]+ m/gu),
    ];
    expect(strokes.length).toBeGreaterThan(1);
    const from = Number(strokes[0]![2]);
    expect(Number(strokes[0]![1])).toBe(0);
    for (const [, phase, x] of strokes) {
      expect(Number(phase)).toBeCloseTo((Number(x) - from) % 2.88, 2);
    }
  });

  it('dashes the long dash and the dot-dash kinds in fixed lengths, whatever the weight', () => {
    const pdf = pdfText(docx(['dashLong', 'dashDotHeavy', 'dotDotDash']));
    expect(pdf).toContain('[7.92 3.84] 0 d');
    expect(pdf).toContain('[2.88 0.96 0.96 0.96] 0 d');
    expect(pdf).toContain('[2.16 0.72 0.72 0.72 0.72 0.72] 0 d');
  });

  it('rules the words of a words run and not its spaces', () => {
    const ruled = (k: string): number =>
      [...pdfText(docx([k], () => 'ab  cd')).matchAll(/ [\d.]+ 0\.977 re f/gu)].length;
    expect(ruled('single')).toBe(3);
    expect(ruled('words')).toBe(2);
  });

  // Word sets a plain rule from the face's own post table: its top
  // underlinePosition below the baseline, its depth underlineThickness, each
  // times the size (u1–u4, Arial 7.92–72 pt). Roboto states 150 and 100 of
  // 2048: at 20 pt the rule stands 1.465 pt down and 0.977 pt deep, where we
  // set 0.12 and 0.06 of the size, 2.4 and 1.2. A thick rule keeps its own.
  it("sets a plain rule where the face's post table says, and a thick one as before", () => {
    const rule = (k: string): { drop: number; depth: number } => {
      const m = /[\d.]+ ([\d.]+) [\d.]+ ([\d.]+) re f\s[\s\S]*?1 0 0 1 [\d.]+ ([\d.]+) Tm/u.exec(
        pdfText(docx([k], () => 'Hx')),
      );
      const [y, h, base] = [Number(m![1]), Number(m![2]), Number(m![3])];
      return { drop: base - (y + h), depth: h };
    };
    const single = rule('single');
    expect(single.drop).toBeCloseTo((150 / 2048) * 20, 2);
    expect(single.depth).toBeCloseTo((100 / 2048) * 20, 2);
    const thick = rule('thick');
    expect(thick.drop).toBeCloseTo(2.4, 2);
    expect(thick.depth).toBeCloseTo(2.4, 2);
  });

  it('draws a wave as a wave, a heavy one wider, a double one twice', () => {
    const curves = (k: string): { widths: Array<string>; rows: Set<string> } => {
      const pdf = pdfText(docx([k], () => 'wave'));
      const widths = [...pdf.matchAll(/[\d.]+ [\d.]+ [\d.]+ RG\s+(0\.24|0\.96) w/gu)].map(
        (m) => m[1]!,
      );
      const rows = new Set(
        [...pdf.matchAll(/[\d.]+ ([\d.]+) m [\d.]+ [\d.]+ [\d.]+ [\d.]+ [\d.]+ [\d.]+ c S/gu)].map(
          (m) => m[1]!,
        ),
      );
      return { widths, rows };
    };
    const wave = curves('wave');
    expect(wave.widths).toEqual(['0.24']);
    expect(wave.rows.size).toBe(2);
    expect(curves('wavyHeavy').widths).toEqual(['0.96']);
    expect(curves('wavyDouble').rows.size).toBe(4);
  });
});
