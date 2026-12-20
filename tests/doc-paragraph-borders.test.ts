import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import type { DocParaFormat } from './fixtures/build-doc';
import type { BodyElement } from '@/core/document-model';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';

// [MS-DOC] §2.6.2 sprmPBrcTop80…sprmPBrcBetween80 and sprmPBrcTop…
// sprmPBrcBetween — a paragraph's rules in a Word 97 .doc, as Word for Mac
// reads them: it saves the .docx probes fn-bdr pA–pR as .doc with a Brc80 and
// a Brc for every side, dptSpace their w:space, and draws the .doc exactly as
// the .docx (§17.3.1.24 w:pBdr, tests/paragraph-borders.test.ts).

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const TEXT = 'Ruled words stand in their box.\rNext\r';
const RULED = TEXT.indexOf('\r') + 1;

function docOf(ruled: Omit<DocParaFormat, 'length'>, styles = false): Uint8Array {
  return buildDoc([{ text: TEXT, compressed: false }], {
    ...(styles
      ? {
          styles: [
            { istd: 0, kind: 'paragraph' as const },
            {
              istd: 1,
              kind: 'paragraph' as const,
              base: 0,
              para: {
                brc80: {
                  top: { width: 8, brcType: 1, space: 4 },
                  left: { width: 8, brcType: 1, space: 4 },
                  bottom: { width: 8, brcType: 1, space: 4 },
                  right: { width: 8, brcType: 1, space: 4 },
                },
              },
            },
          ],
        }
      : {}),
    paraRuns: [{ length: RULED, ...ruled }, { length: TEXT.length - RULED }],
  });
}

const firstParagraph = (body: ReadonlyArray<BodyElement>) =>
  body.find((el) => el.kind === 'paragraph')?.paragraph.properties;

describe('a .doc paragraph’s rules (sprmPBrc*)', () => {
  it('reads Word 97’s Brc80 of each side: its line, width, colour and space', () => {
    // pK, as Word writes it.
    const props = firstParagraph(
      readDoc(
        docOf({
          brc80: {
            top: { width: 4, brcType: 1, ico: 6, space: 2 },
            left: { width: 16, brcType: 1, ico: 2, space: 6 },
            bottom: { width: 24, brcType: 1, ico: 11, space: 0 },
            right: { width: 8, brcType: 3, ico: 5, space: 12 },
          },
        }),
      ).doc.body,
    );
    expect(props?.borders).toEqual({
      top: { style: 'single', width: 0.5, colorHex: 'FF0000', spacePt: 2 },
      left: { style: 'single', width: 2, colorHex: '0000FF', spacePt: 6 },
      bottom: { style: 'single', width: 3, colorHex: '008000' },
      right: { style: 'double', width: 3, colorHex: 'FF00FF', spacePt: 12 },
    });
  });

  it('takes the colour of the Brc Word 2000 writes beside each Brc80', () => {
    const props = firstParagraph(
      readDoc(
        docOf({
          brc80: { top: { width: 8, brcType: 1, ico: 5, space: 1 } },
          brc: { top: { cv: 0xa03070, width: 8, brcType: 1, space: 1 } },
        }),
      ).doc.body,
    );
    expect(props?.borders?.top).toEqual({
      style: 'single',
      width: 1,
      colorHex: '7030A0',
      spacePt: 1,
    });
  });

  it('reads the between rule, and keeps the sides of its style a paragraph does not state', () => {
    const props = firstParagraph(
      readDoc(
        docOf(
          {
            istd: 1,
            brc80: { top: 'nil', between: { width: 8, brcType: 1, ico: 6, space: 4 } },
          },
          true,
        ),
      ).doc.body,
    );
    expect(props?.borders?.top).toEqual({ style: 'none' });
    expect(props?.borders?.insideH).toEqual({
      style: 'single',
      width: 1,
      colorHex: 'FF0000',
      spacePt: 4,
    });
    for (const side of ['left', 'bottom', 'right'] as const) {
      expect(props?.borders?.[side]).toEqual({
        style: 'single',
        width: 1,
        colorHex: '000000',
        spacePt: 4,
      });
    }
  });

  it('sets the ruled paragraph as the .docx one: its rules out of the text, its text below the top rule', () => {
    // pB: every side 3 pt wide, 10 pt off the text.
    const side = { width: 24, brcType: 1, space: 10 };
    const layout = (ruled: Omit<DocParaFormat, 'length'>) => {
      const doc = readDoc(docOf(ruled)).doc;
      return layoutStyledDocument(doc.body, {
        registry: FontRegistry.fromBytes(FONTS),
        ...flowRenderOptions(doc),
      }).pages[0]!.commands as unknown as ReadonlyArray<{
        type: string;
        side?: string;
        x: number;
        y: number;
        width: number;
        baselineY?: number;
      }>;
    };
    const ruled = layout({ brc80: { top: side, left: side, bottom: side, right: side } });
    const plain = layout({});
    const top = ruled.find((c) => c.type === 'border' && c.side === 'top')!;
    expect(top.y).toBeCloseTo(72 + 1.5, 6);
    expect(top.x).toBeCloseTo(72 - 14.28, 6);
    expect(top.x + top.width).toBeCloseTo(540 + 14.28, 6);
    expect(ruled.find((c) => c.type === 'border' && c.side === 'left')!.x).toBeCloseTo(59.22, 6);
    const first = (items: typeof ruled) => items.find((c) => c.type === 'line')!.baselineY!;
    expect(first(ruled) - first(plain)).toBeCloseTo(13, 6);
  });
});
