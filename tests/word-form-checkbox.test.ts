// §17.16.5.20 FORMCHECKBOX as Word for Mac draws it (our probes cb1 to cb3,
// 20.12): not a glyph of any face, but a square it strokes itself, 0.72pt, in
// the run's colour, 1.08pt inside a cell as wide as the line of the run's face
// at the box's size is tall, and on that line; a ticked box crossed by its
// diagonals, 0.48pt. The size is its `w:size`, else the run's: 13.80pt cells
// for Times New Roman and Arial at 12pt, 23pt at a `w:size` of 20pt, where Ream
// set a ☐ of Noto Sans Symbols 2, 9.85pt at any size.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Run } from '@/core/document-model';
import type { TextLineItem, TextToken } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const ARIMO = new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf'));
const registry = FontRegistry.fromBytes({ regular: ARIMO });

const rPr = (extra = ''): string =>
  `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${extra}<w:sz w:val="24"/></w:rPr>`;
const text = (t: string, extra = ''): string => `<w:r>${rPr(extra)}<w:t>${t}</w:t></w:r>`;
/** A FORMCHECKBOX field whose `w:checkBox` holds `state`. */
const box = (state: string, extra = ''): string =>
  `<w:r>${rPr(extra)}<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Check"/><w:enabled/>` +
  `<w:calcOnExit w:val="0"/><w:checkBox>${state}</w:checkBox></w:ffData></w:fldChar></w:r>` +
  `<w:r>${rPr(extra)}<w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>` +
  `<w:r>${rPr(extra)}<w:fldChar w:fldCharType="separate"/></w:r>` +
  `<w:r>${rPr(extra)}<w:fldChar w:fldCharType="end"/></w:r>`;
const paragraph = (inner: string): string => `<w:p>${inner}</w:p>`;

const lines = (body: string, layoutProfile: 'word' | 'ream'): Array<TextLineItem> => {
  const flow = Ream.parse(buildDocxFromBody(body)).flow;
  return layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile,
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
};
const textTokens = (line: TextLineItem): Array<TextToken> =>
  line.line.tokens.filter((t): t is TextToken => t.kind === 'text');

/** Arial's line in Word, 2355 units of 2048, at a size. */
const arialLine = (sizePt: number): number => (2355 / 2048) * sizePt;

describe('form checkboxes as Word draws them', () => {
  it('reads the size its w:size gives it, in points', () => {
    const flow = Ream.parse(
      buildDocxFromBody(
        paragraph(box('<w:size w:val="40"/><w:default w:val="1"/>')) +
          paragraph(box('<w:sizeAuto/><w:default w:val="0"/>')),
      ),
    ).flow;
    const boxes = flow.body.flatMap((el) =>
      el.kind === 'paragraph'
        ? el.paragraph.runs.flatMap((r: Run) => (r.formCheckBox ? [r.formCheckBox] : []))
        : [],
    );
    expect(boxes).toEqual([{ checked: true, sizePt: 20 }, { checked: false }]);
  });

  it("sets it in a cell as wide as the line of the run's face at its size", () => {
    const [auto, sized] = lines(
      paragraph(text('x') + box('<w:sizeAuto/>') + text('y')) +
        paragraph(text('x') + box('<w:size w:val="40"/><w:default w:val="1"/>') + text('y')),
      'word',
    );
    const cell = textTokens(auto!).find((t) => t.formCheckBox !== undefined)!;
    expect(cell.text).toBe('');
    expect(cell.widthPt).toBeCloseTo(arialLine(12), 2);
    expect(cell.formCheckBox).toEqual({
      checked: false,
      ascentPt: expect.closeTo(((1854 + 67) / 2048) * 12, 2),
      descentPt: expect.closeTo((434 / 2048) * 12, 2),
    });
    const big = textTokens(sized!).find((t) => t.formCheckBox !== undefined)!;
    expect(big.widthPt).toBeCloseTo(arialLine(20), 2);
    expect(big.formCheckBox?.checked).toBe(true);
  });

  it('stands a line holding a 20pt box as a line of 20pt text', () => {
    const step = (first: string): number => {
      const [a, b] = lines(paragraph(first) + paragraph(text('x')), 'word');
      return b!.baselineY - a!.baselineY;
    };
    expect(step(text('x') + box('<w:size w:val="40"/>'))).toBeCloseTo(
      step(text('x') + `<w:r>${rPr().replace('w:val="24"', 'w:val="40"')}<w:t>x</w:t></w:r>`),
      2,
    );
  });

  it('keeps the ☐ LibreOffice sets under the other profiles', () => {
    const [line] = lines(paragraph(text('x') + box('<w:size w:val="40"/>')), 'ream');
    const tokens = textTokens(line!);
    expect(tokens.some((t) => t.formCheckBox !== undefined)).toBe(false);
    expect(tokens.map((t) => t.text).join('')).toBe('x\u2610');
  });

  it("strokes its square and its diagonals in the run's colour, showing no text", async () => {
    const svg = new TextDecoder().decode(
      await Ream.parse(
        buildDocxFromBody(
          paragraph(box('<w:sizeAuto/><w:default w:val="1"/>', '<w:color w:val="FF0000"/>')),
        ),
      ).convert('svg', { fonts: { regular: ARIMO }, layoutProfile: 'word' }),
    );
    expect(svg).toMatch(
      /stroke="#FF0000"[^>]*stroke-width="0\.72"|stroke-width="0\.72"[^>]*stroke="#FF0000"/iu,
    );
    expect(svg).toMatch(
      /stroke="#FF0000"[^>]*stroke-width="0\.48"|stroke-width="0\.48"[^>]*stroke="#FF0000"/iu,
    );
    expect(svg).not.toContain('\u2612');
  });
});
