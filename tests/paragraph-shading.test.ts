import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { DocParaFormat, DocStyleDef } from './fixtures/build-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.31 w:shd and [MS-DOC] §2.6.2 sprmPShd / sprmPShd80 — a paragraph's
// shading as Word for Mac paints it (probes sA–sK, written as .docx and saved
// by Word as Word 97: its PDFs of the two paint every band alike): past the
// indents by 1.5 pt each way, line by line, on every page the paragraph
// reaches; a pattern as its colour blended over the fill; and a paragraph
// whose own `w:shd` paints nothing unshaded, whatever its style paints.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const LINE20 = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const br = '<w:r><w:br/></w:r>';
const p = (inner: string, pPr = ''): string => `<w:p><w:pPr>${pPr}${LINE20}</w:pPr>${inner}</w:p>`;
const shd = (fill: string): string => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;

interface Laid {
  readonly pages: ReadonlyArray<{ readonly commands: ReadonlyArray<{ type: string }> }>;
}
interface Fill {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

function layoutOf(doc: string | Uint8Array, stylesXml?: string): Laid {
  const bytes =
    typeof doc === 'string' ? buildDocxFromBody(doc + SECT, stylesXml ? { stylesXml } : {}) : doc;
  const flow = Ream.parse(bytes).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

/** The fills of `colorHex` a page paints, rounded to the hundredth. */
function fillsOf(laid: Laid, colorHex: string, page = 0): Array<Fill> {
  const r = (v: number): number => Math.round(v * 100) / 100;
  return (laid.pages[page]?.commands ?? [])
    .filter(
      (c) =>
        c.type === 'fill' &&
        (c as unknown as { fillColorHex: string }).fillColorHex.toUpperCase() === colorHex,
    )
    .map((c) => {
      const f = c as unknown as Fill;
      return { x: r(f.x), y: r(f.y), width: r(f.width), height: r(f.height) };
    });
}

/** "Plain", a paragraph of `shaded` formatting, "After": a .doc, each paragraph a 20 pt line. */
function docOf(
  shaded: Omit<DocParaFormat, 'length'>,
  styles?: ReadonlyArray<DocStyleDef>,
): Uint8Array {
  const exact = { lineSpacing: { dyaLine: -400 } };
  return buildDoc([{ text: 'Plain\rShaded words\rAfter\r', compressed: true }], {
    paraRuns: [
      { length: 6, ...exact },
      { length: 13, ...exact, ...shaded },
      { length: 6, ...exact },
    ],
    pageSizeTwips: { width: 12240, height: 15840 },
    ...(styles ? { styles } : {}),
  });
}

describe('paragraph shading (§17.3.1.31, [MS-DOC] sprmPShd)', () => {
  it('paints past the indents by 1.44 pt each way, over its lines only', () => {
    // Word: 70.56 to 541.44 between 1-inch margins; 106.56 to 469.44 between
    // indents of 36 and 72 pt: 1.5 pt cut to whole dots of its 0.24 pt grid.
    const laid = layoutOf(
      p(t('Plain')) +
        p(t('Shaded') + br + t('twice'), '<w:ind w:left="720" w:right="1440"/>' + shd('D9D9D9')) +
        p(t('After')),
    );
    expect(fillsOf(laid, 'D9D9D9')).toEqual([{ x: 106.56, y: 92, width: 362.88, height: 40 }]);
  });

  it("reads a .doc paragraph's sprmPShd80 and paints it as the .docx one", () => {
    // A Shd80 of icoBack 7 (yellow) under a clear pattern.
    const laid = layoutOf(docOf({ shd80: 7 << 5 }));
    expect(fillsOf(laid, 'FFFF00')).toEqual([{ x: 70.56, y: 92, width: 470.88, height: 20 }]);
  });

  it("reads a .doc paragraph's sprmPShd: a pattern as its colour blended over the fill", () => {
    // sE: 25 % of red over yellow is Word's FFBF00.
    const laid = layoutOf(docOf({ shd: { fore: 0x0000ff, back: 0x00ffff, ipat: 5 } }));
    expect(fillsOf(laid, 'FFBF00')).toHaveLength(1);
  });

  it("a paragraph whose own shading paints nothing is unshaded under its style's (.docx and .doc)", () => {
    // sH: the style paints FFE599; the second paragraph in it states clear
    // over auto, and Word paints the first alone.
    const styles =
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      `<w:style w:type="paragraph" w:styleId="Boxed"><w:name w:val="Boxed"/><w:pPr>${shd('FFE599')}</w:pPr></w:style>`;
    const boxed = '<w:pStyle w:val="Boxed"/>';
    const docx = layoutOf(
      p(t('Plain')) + p(t('Boxed'), boxed) + p(t('Unboxed'), boxed + shd('auto')) + p(t('After')),
      styles,
    );
    expect(fillsOf(docx, 'FFE599')).toEqual([{ x: 70.56, y: 92, width: 470.88, height: 20 }]);
    const auto = 0xff000000;
    const doc = buildDoc([{ text: 'Plain\rBoxed\rUnboxed\rAfter\r', compressed: true }], {
      paraRuns: [
        { length: 6, lineSpacing: { dyaLine: -400 } },
        { length: 6, istd: 1, lineSpacing: { dyaLine: -400 } },
        {
          length: 8,
          istd: 1,
          lineSpacing: { dyaLine: -400 },
          shd: { fore: auto, back: auto, ipat: 0 },
        },
        { length: 6, lineSpacing: { dyaLine: -400 } },
      ],
      pageSizeTwips: { width: 12240, height: 15840 },
      styles: [
        { istd: 0, kind: 'paragraph' },
        {
          istd: 1,
          kind: 'paragraph',
          base: 0,
          para: { shd: { fore: auto, back: 0x99e5ff, ipat: 0 } },
        },
      ],
    });
    expect(fillsOf(layoutOf(doc), 'FFE599')).toEqual([
      { x: 70.56, y: 92, width: 470.88, height: 20 },
    ]);
  });

  it('paints the part on every page a paragraph reaches', () => {
    // Thirty lines fill 600 of the page's 648 pt: two of the paragraph's six
    // stand on page 1, the other four on page 2 (sJ, sK: Word shades both).
    let body = '';
    for (let k = 1; k <= 30; k++) body += p(t(`Line ${String(k)}.`));
    const lines = ['a', 'b', 'c', 'd', 'e', 'f'].map((w) => t(w)).join(br);
    const laid = layoutOf(body + p(lines, '<w:widowControl w:val="0"/>' + shd('D9D9D9')));
    expect(fillsOf(laid, 'D9D9D9', 0)).toEqual([{ x: 70.56, y: 672, width: 470.88, height: 40 }]);
    expect(fillsOf(laid, 'D9D9D9', 1)).toEqual([{ x: 70.56, y: 72, width: 470.88, height: 80 }]);
  });

  it("in a table cell, reaches 1.44 pt past the indents but stops at the cell's edges", () => {
    // sM: a cell with no margins is shaded edge to edge; one with 14.4 pt
    // margins 1.44 pt past its text, on Word's grid.
    const tc = (mar: number, text: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/><w:tcMar><w:left w:w="${String(mar)}" w:type="dxa"/><w:right w:w="${String(mar)}" w:type="dxa"/></w:tcMar></w:tcPr>` +
      `<w:p><w:pPr>${shd('D9D9D9')}</w:pPr>${t(text)}</w:p></w:tc>`;
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="0" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>' +
      `<w:tr>${tc(0, 'edge')}${tc(288, 'in')}</w:tr></w:tbl>`;
    const bands = fillsOf(layoutOf(table + p(t('After'))), 'D9D9D9').map((f) => [
      f.x,
      f.x + f.width,
    ]);
    expect(bands).toHaveLength(2);
    const [edge, inner] = bands as [Array<number>, Array<number>];
    expect(edge[1]! - edge[0]!).toBeCloseTo(72, 2);
    expect(inner[1]! - inner[0]!).toBeCloseTo(72 - 2 * 14.4 + 2 * 1.44, 2);
  });

  it('in a frame, the box paints it once', () => {
    // sF: one fill, the frame's box 1.44 pt wider each side where hSpace
    // leaves it room (fn-fr7 rK: 70.56 to 217.44); the paragraph inside
    // paints none of its own.
    const laid = layoutOf(
      p(
        t('Frame text'),
        '<w:framePr w:w="2880" w:h="1440" w:hRule="exact" w:wrap="around" w:hSpace="288" w:hAnchor="margin" w:vAnchor="text" w:x="0" w:y="0"/>' +
          shd('D9D9D9'),
      ) + p(t('After')),
    );
    const painted = laid.pages[0]!.commands.filter((c) => {
      const k = c as { fillColorHex?: string; shape?: { fillColorHex?: string } };
      return (k.fillColorHex ?? k.shape?.fillColorHex)?.toUpperCase() === 'D9D9D9';
    });
    expect(painted.map((c) => c.type)).toEqual(['fill']);
    // The frame at the margin, 144 pt wide and 72 tall.
    expect(fillsOf(laid, 'D9D9D9')).toEqual([{ x: 70.56, y: 72, width: 146.88, height: 72 }]);
  });
});
