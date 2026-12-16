import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.11 w:framePr in a footnote: Word sets no frame there, and no drop
// cap. The paragraph stands in the note's flow as any other, on its own line
// spacing, and the note's text goes on below it, its lines where they stand
// without it (Word for Mac, probes fn-fnc cA–cF, Arial 11: a 3-line drop cap
// on its exact 37.95 pt line above the note's text; a frame 36 pt tall with
// text around it, or none beside it, one line of shading across the column).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const t = (text: string, rPr = ''): string =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${pPr}</w:pPr>${inner}</w:p>`;
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, i) => `${tag}${String(i + 1)} lorem ipsum dolor`).join(' ');
const BODY = p(t('Ref') + '<w:r><w:footnoteReference w:id="1"/></w:r>') + p(t(words('A', 30)));
const MARK = '<w:r><w:footnoteRef/></w:r>';
const NOTE_TEXT = p(MARK + t(` ${words('N', 24)}`));

const CAP_LINE = 759; // twips: the 3-line cap's exact line
const CAP = p(
  t('W', '<w:sz w:val="93"/>'),
  `<w:keepNext/><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>` +
    `<w:spacing w:line="${String(CAP_LINE)}" w:lineRule="exact"/>`,
);
const FRAME = (wrap: string): string =>
  p(
    t('Frame text'),
    `<w:framePr w:w="2880" w:h="720" w:hRule="exact" w:wrap="${wrap}" w:hAnchor="margin" w:vAnchor="text" w:x="0" w:y="0"/>` +
      '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>',
  );

interface Item {
  readonly type: string;
  readonly x?: number;
  readonly y: number;
  readonly width?: number;
  readonly height: number;
  readonly fillColorHex?: string;
  readonly baselineY?: number;
  readonly originX?: number;
  readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}

function itemsOf(note: string): ReadonlyArray<Item> {
  const notes = `<w:footnote w:id="1">${note}</w:footnote>`;
  const flow = Ream.parse(buildDocxFromBody(BODY + SECT, { footnotesXml: notes })).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands as unknown as ReadonlyArray<Item>;
}

const textOf = (c: Item): string =>
  (c.line?.tokens ?? []).map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
/** The note's text lines: from the one that opens with N1 on, in order. */
const noteLines = (items: ReadonlyArray<Item>): Array<Item> => {
  const lines = items.filter((c) => c.type === 'line');
  const first = lines.findIndex((c) => textOf(c).includes('N1 '));
  return first < 0 ? [] : lines.slice(first);
};

describe('a frame or a drop cap in a footnote (§17.3.1.11)', () => {
  const plain = noteLines(itemsOf(NOTE_TEXT));
  const LINE = plain[1]!.baselineY! - plain[0]!.baselineY!;

  it('sets a drop cap as a paragraph of the note, the text below it where it stands without it', () => {
    const items = itemsOf(CAP + NOTE_TEXT);
    const lines = noteLines(items);
    expect(lines.map((c) => [c.originX, c.baselineY])).toEqual(
      plain.map((c) => [c.originX, c.baselineY]),
    );
    // The letter on its own line, above the text's first: the band stands
    // that line higher.
    const letter = items.filter((c) => c.type === 'line' && textOf(c) === 'W');
    expect(letter).toHaveLength(1);
    expect(letter[0]!.baselineY!).toBeLessThan(lines[0]!.baselineY! - LINE);
    expect(letter[0]!.baselineY!).toBeGreaterThan(lines[0]!.baselineY! - CAP_LINE / 20 - LINE);
  });

  it('sets a frame as a paragraph of the note, whether text may stand beside it or not', () => {
    for (const wrap of ['around', 'notBeside']) {
      const items = itemsOf(FRAME(wrap) + NOTE_TEXT);
      expect(noteLines(items).map((c) => [c.originX, c.baselineY])).toEqual(
        plain.map((c) => [c.originX, c.baselineY]),
      );
      const shade = items.filter(
        (c) => c.type === 'fill' && c.fillColorHex?.toUpperCase() === 'D9D9D9',
      );
      expect(shade).toHaveLength(1);
      expect(shade[0]!.height).toBeCloseTo(LINE, 6);
      // Across the column, not the frame's 144 pt.
      expect(shade[0]!.width).toBeGreaterThan(468);
    }
  });
});
