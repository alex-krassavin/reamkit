import { readFileSync } from 'node:fs';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDoc6 } from './fixtures/build-doc6';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { DocParaFormat } from './fixtures/build-doc';
import type { BodyElement, FrameProperties } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §17.3.1.11 `w:dropCap` and §17.3.2.24 `w:position` as Word for Mac sets them
// (probes in .git/wip-fn-band, fn-dc: a W of 46.5 pt over Arial 11 lines).
// Lines here are exact 20 pt and broken by w:br, so the page's arithmetic
// holds whatever the font: a Letter page with 1-inch margins, the text from
// x 72, y 72 down.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const exact = (twips: number): string =>
  `<w:spacing w:before="0" w:after="0" w:line="${String(twips)}" w:lineRule="exact"/>`;
const t = (text: string, rPr = ''): string =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const br = '<w:r><w:br/></w:r>';
const p = (inner: string, pPr = exact(400)): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
/** The paragraph beside the letter: lines "One" to "Five", 20 pt each. */
const anchor = (pPr = ''): string =>
  p(['One', 'Two', 'Three', 'Four', 'Five'].map((w) => t(w)).join(br), exact(400) + pPr);

interface Cap {
  readonly kind?: 'drop' | 'margin';
  readonly hAnchor?: 'text' | 'page';
  readonly hSpace?: number;
  readonly line?: number;
}
/** The letter's paragraph, as Word writes it: a 60 pt W on a line `line` twips tall. */
const cap = (c: Cap = {}): string =>
  p(
    t('W', '<w:sz w:val="120"/>'),
    `<w:keepNext/><w:framePr w:dropCap="${c.kind ?? 'drop'}" w:lines="3"${
      c.hSpace ? ` w:hSpace="${String(c.hSpace)}"` : ''
    } w:wrap="around" w:vAnchor="text" w:hAnchor="${c.hAnchor ?? 'text'}"/>` +
      exact(c.line ?? 1200),
  );

interface Laid {
  readonly pages: ReadonlyArray<{ readonly commands: ReadonlyArray<{ type: string }> }>;
}
interface LineAt {
  readonly text: string;
  readonly x: number;
  readonly baseline: number;
  readonly clip?: { x: number; y: number; width: number; height: number };
}

function layoutOf(body: string | Uint8Array): Laid {
  const flow = Ream.parse(typeof body === 'string' ? buildDocxFromBody(body + SECT) : body).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

function linesOf(laid: Laid): Array<LineAt> {
  return laid.pages[0]!.commands.filter((c) => c.type === 'line').map((c) => {
    const item = c as unknown as {
      line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
      originX: number;
      baselineY: number;
      clip?: LineAt['clip'];
    };
    return {
      text: item.line.tokens.map((k) => (k.kind === 'text' ? (k.text ?? '') : '')).join(''),
      x: item.originX,
      baseline: item.baselineY,
      ...(item.clip ? { clip: item.clip } : {}),
    };
  });
}

function lineOf(laid: Laid, text: string): LineAt {
  const line = linesOf(laid).find((l) => l.text.trim() === text);
  expect(line, text).toBeDefined();
  return line!;
}

/** The W's width: where the first line beside it starts, with no gap. */
function letterWidth(): number {
  return lineOf(layoutOf(cap() + anchor()), 'One').x - 72;
}

describe('a drop cap (§17.3.1.11 w:dropCap)', () => {
  it('stands at the start of the next paragraph, its lines beside it down to its foot', () => {
    // Word: a frame 3 lines tall keeps beside it the lines that start above
    // its foot, and sets the one that starts at it at the margin, of the same
    // paragraph or the next (fn-cg gA–gF); a twip deeper, that one too.
    const laid = layoutOf(cap() + anchor());
    const w = letterWidth();
    expect(w).toBeGreaterThan(20);
    expect(lineOf(laid, 'W').x).toBeCloseTo(72, 1);
    for (const word of ['One', 'Two', 'Three']) expect(lineOf(laid, word).x).toBeCloseTo(72 + w, 1);
    for (const word of ['Four', 'Five']) expect(lineOf(laid, word).x).toBeCloseTo(72, 1);
    const deeper = layoutOf(cap({ line: 1201 }) + anchor());
    expect(lineOf(deeper, 'Four').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(deeper, 'Five').x).toBeCloseTo(72, 1);
    const next = layoutOf(
      cap() + p(['Alpha', 'Beta', 'Gamma'].map((x) => t(x)).join(br)) + anchor(),
    );
    expect(lineOf(next, 'Gamma').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(next, 'One').x).toBeCloseTo(72, 1);
  });

  it("keeps the line at its foot beside it where Word's sum of the lines falls short of the foot", () => {
    // Word adds the lines' heights from the frame's top, one by one, in
    // points: three of 20.7 come to less than 62.1, three of 20.35 to 61.05
    // (fn-cq cq02, cq01: a frame of 3 × 414 twips keeps its fourth line of
    // 414 beside it, one of 3 × 407 sets its fourth of 407 at the margin).
    const w = letterWidth();
    const lines = (tw: number): string =>
      cap({ line: 3 * tw }) +
      p(['One', 'Two', 'Three', 'Four', 'Five'].map((x) => t(x)).join(br), exact(tw));
    const short = layoutOf(lines(414));
    expect(lineOf(short, 'Four').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(short, 'Five').x).toBeCloseTo(72, 1);
    const even = layoutOf(lines(407));
    expect(lineOf(even, 'Three').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(even, 'Four').x).toBeCloseTo(72, 1);
  });

  it('keeps its hSpace from the text', () => {
    const w = letterWidth();
    const laid = layoutOf(cap({ hSpace: 288 }) + anchor());
    expect(lineOf(laid, 'W').x).toBeCloseTo(72, 1);
    expect(lineOf(laid, 'One').x).toBeCloseTo(72 + w + 14.4, 1);
  });

  it("stands at the column's edge; the lines beside it start at it or at their indent, whichever is further", () => {
    // Word: under an indent of 36 pt and a first line of 18 the W stays at
    // the margin, the first line starts 18 pt past its edge, the next at it,
    // and the lines below it at the indent.
    const w = letterWidth();
    const narrow = layoutOf(cap() + anchor('<w:ind w:left="360" w:firstLine="360"/>'));
    expect(lineOf(narrow, 'W').x).toBeCloseTo(72, 1);
    expect(lineOf(narrow, 'One').x).toBeCloseTo(72 + w + 18, 1);
    expect(lineOf(narrow, 'Two').x).toBeCloseTo(72 + w, 1);
    expect(lineOf(narrow, 'Five').x).toBeCloseTo(90, 1);
    const wide = layoutOf(cap() + anchor('<w:ind w:left="1440"/>'));
    expect(lineOf(wide, 'Two').x).toBeCloseTo(144, 1);
  });

  it('in the margin, measured from the page, stands hSpace short of the text and nothing runs beside it', () => {
    // Word draws a margin drop cap measured from the text as a drop.
    const w = letterWidth();
    const laid = layoutOf(cap({ kind: 'margin', hAnchor: 'page', hSpace: 288 }) + anchor());
    expect(lineOf(laid, 'W').x).toBeCloseTo(72 - 14.4 - w, 1);
    for (const word of ['One', 'Two', 'Five']) expect(lineOf(laid, word).x).toBeCloseTo(72, 1);
    const fromText = layoutOf(cap({ kind: 'margin', hAnchor: 'text' }) + anchor());
    expect(lineOf(fromText, 'W').x).toBeCloseTo(72, 1);
    expect(lineOf(fromText, 'One').x).toBeCloseTo(72 + w, 1);
  });

  it("stands above the next paragraph's space before", () => {
    const flush = layoutOf(p(t('Before')) + cap() + anchor());
    const spaced = layoutOf(
      p(t('Before')) +
        cap() +
        p(t('One') + br + t('Two'), exact(400).replace('w:before="0"', 'w:before="240"')),
    );
    expect(lineOf(spaced, 'W').baseline).toBeCloseTo(lineOf(flush, 'W').baseline, 1);
    expect(lineOf(spaced, 'One').baseline - lineOf(flush, 'One').baseline).toBeCloseTo(12, 1);
  });

  it('is cut down to the foot of the last line beside it, or to its own', () => {
    // Word clips the letter over every whole point it reaches: a descender
    // below the frame stops at the next line, and a foot on a whole point
    // takes the point below it (fn-cf cA: lines ending at 132, cut at 133;
    // fn-cg gA: the same with a fourth line at the foot, set at the margin).
    const w = letterWidth();
    const clip = lineOf(layoutOf(cap({ hSpace: 288 }) + anchor()), 'W').clip;
    expect(clip).toBeDefined();
    expect(clip!.x).toBe(Math.floor(72 - 14.4));
    expect(clip!.x + clip!.width).toBe(Math.floor(72 + w + 14.4) + 1);
    expect(clip!.y).toBe(72);
    expect(clip!.y + clip!.height).toBe(72 + 60 + 1);
    const margin = lineOf(layoutOf(cap({ kind: 'margin', hAnchor: 'page' }) + anchor()), 'W').clip;
    expect(margin!.y + margin!.height).toBe(72 + 60 + 1);
  });

  it("is cut on Word's grid: each edge at the 1/300 inch nearest it, a tenth of a point in", () => {
    // fn-dc dA and dJ: a W of 46.5 pt, its frame's right edge at 115.89, is
    // cut at 117; its third line of Arial 11 beside it ends at 109.95 and is
    // cut at 111. On whole points 116 and 110 (fn-cq, fn-cr, fn-cs: 105 of
    // 110 clips as Word's, against 70). Our W of 49.5 pt ends at 115.92.
    const arial = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
    const letter = p(
      t('W', `${arial}<w:sz w:val="99"/>`),
      '<w:keepNext/><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>' +
        exact(506),
    );
    const words = Array.from({ length: 40 }, (_, i) => `A${String(i + 1)} lorem ipsum`).join(' ');
    const beside = p(
      t(words, `${arial}<w:sz w:val="22"/>`),
      '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>',
    );
    const clip = lineOf(layoutOf(letter + beside), 'W').clip;
    expect(clip).toBeDefined();
    expect(clip!.x).toBe(72);
    expect(clip!.x + clip!.width).toBe(117);
    expect(clip!.y).toBe(72);
    expect(clip!.y + clip!.height).toBe(111);
  });

  it('is read and written back', () => {
    const body =
      cap({ hSpace: 288 }) +
      p(t('Low', '<w:position w:val="-9"/>') + t('High', '<w:position w:val="6"/>'));
    const xml = strFromU8(
      unzipSync(writeDocx(readDocx(buildDocxFromBody(body + SECT)).doc).bytes)[
        'word/document.xml'
      ]!,
    );
    expect(xml).toMatch(/<w:framePr [^>]*w:dropCap="drop"/);
    expect(xml).toMatch(/<w:framePr [^>]*w:lines="3"/);
    expect(xml).toContain('<w:position w:val="-9"/>');
    expect(xml).toContain('<w:position w:val="6"/>');
  });
});

describe('a drop cap in a header or a footer', () => {
  // Word for Mac sets the lines of a header and of a footer beside a W three
  // lines deep from the W's edge, and cuts the letter as in the body (probes
  // fn-hf hC–hF): its lines ending at 96, at 97. Both bands stand 36 pt from
  // the page's edge.
  const SECT_HF =
    '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/><w:footerReference w:type="default" r:id="rId11"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  const band = (where: 'header' | 'footer'): Laid => {
    const raw = buildDocxFromBody(p(t('Body')) + SECT_HF, {
      [where === 'header' ? 'headerXml' : 'footerXml']: cap() + anchor(),
    });
    return layoutOf(raw);
  };

  it('in a header: the lines beside it start at its edge, and it is cut at the last', () => {
    const w = letterWidth();
    const laid = band('header');
    expect(lineOf(laid, 'W').x).toBeCloseTo(72, 1);
    for (const word of ['One', 'Two', 'Three']) expect(lineOf(laid, word).x).toBeCloseTo(72 + w, 1);
    expect(lineOf(laid, 'Four').x).toBeCloseTo(72, 1);
    const clip = lineOf(laid, 'W').clip;
    expect(clip).toBeDefined();
    expect(clip!.y).toBe(36);
    expect(clip!.y + clip!.height).toBe(36 + 60 + 1);
  });

  it('in a footer the same, the band standing up from its foot', () => {
    const w = letterWidth();
    const laid = band('footer');
    for (const word of ['One', 'Three']) expect(lineOf(laid, word).x).toBeCloseTo(72 + w, 1);
    expect(lineOf(laid, 'Four').x).toBeCloseTo(72, 1);
    const top = 792 - 36 - 100;
    const clip = lineOf(laid, 'W').clip;
    expect(clip!.y).toBe(top);
    expect(clip!.y + clip!.height).toBe(top + 60 + 1);
  });
});

describe('raised and lowered text (§17.3.2.24 w:position)', () => {
  // Word grows a line's ascent by a raise and its descent by a lowering,
  // point for point (Arial 11, 2 to 10 pt either way).
  const auto = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
  const para = (rPr: string): string =>
    p(t('Top') + t(' moved', rPr), auto) + p(t('Next'), auto) + p(t('Last'), auto);
  const pitch = (laid: Laid): { first: number; second: number } => ({
    first: lineOf(laid, 'Next').baseline - lineOf(laid, 'Top moved').baseline,
    second: lineOf(laid, 'Last').baseline - lineOf(laid, 'Next').baseline,
  });

  it('a raise makes its line taller above, a lowering below', () => {
    const plain = pitch(layoutOf(para('')));
    const raised = layoutOf(para('<w:position w:val="20"/>'));
    // The raise moves the line's own baseline down by 10: it is measured
    // against the line above, which here is none — the page top.
    expect(
      lineOf(raised, 'Top moved').baseline - lineOf(layoutOf(para('')), 'Top moved').baseline,
    ).toBeCloseTo(10, 1);
    expect(pitch(raised).first).toBeCloseTo(plain.first, 1);
    const lowered = pitch(layoutOf(para('<w:position w:val="-20"/>')));
    expect(lowered.first - plain.first).toBeCloseTo(10, 1);
    expect(lowered.second).toBeCloseTo(plain.second, 1);
  });
});

describe('a .doc frame ([MS-DOC] §2.6.2 sprmPPc, sprmPDxaAbs … sprmPDcs)', () => {
  // Word 16 for Mac saving its frames and drop caps as Word 97 (probes fn-fr,
  // fn-dc, 2026-12-16) writes these sprms, and reads the .doc back as the same
  // frames: its PDFs of the .doc and of the .docx set every line alike.
  const framesOf = (flow: Pick<FlowDoc, 'body'>): Array<FrameProperties | undefined> =>
    flow.body.map((el: BodyElement) =>
      el.kind === 'paragraph' ? el.paragraph.properties.frame : undefined,
    );
  /** "W", then "One" to "Five" broken by vertical tabs: the cap and its paragraph. */
  const capDoc = (frame: DocParaFormat['frame']): Uint8Array =>
    buildDoc([{ text: 'W\rOne\vTwo\vThree\vFour\vFive\r', compressed: true }], {
      formatRuns: [{ length: 1, sizeHalfPts: 120 }],
      paraRuns: [
        { length: 2, keepNext: true, lineSpacing: { dyaLine: -1200 }, ...(frame ? { frame } : {}) },
        { length: 24, lineSpacing: { dyaLine: -400 } },
      ],
      pageSizeTwips: { width: 12240, height: 15840 },
    });

  it('reads a drop cap as w:framePr w:dropCap, and sets it as the .docx one', () => {
    // dA-drop3: sprmPPc 0x20 (column, paragraph), sprmPWr 2 (around),
    // sprmPDcs 0x19 (fdct 1 drop, 3 lines).
    const bytes = capDoc({ pc: 0x20, wr: 2, dcs: 0x19 });
    expect(framesOf(readDoc(bytes).doc)[0]).toEqual({
      hAnchor: 'text',
      vAnchor: 'text',
      wrap: 'around',
      dropCap: 'drop',
      lines: 3,
    });
    const doc = layoutOf(bytes);
    const docx = layoutOf(cap() + anchor());
    for (const line of ['One', 'Three', 'Four', 'Five'])
      expect(lineOf(doc, line).x, line).toBeCloseTo(lineOf(docx, line).x, 2);
    // Four's top is the letter's foot (3 × 20 pt): at the margin, as Word sets
    // the .docx (fn-cg gA); Three's beside it.
    expect(lineOf(doc, 'Three').x).toBeGreaterThan(72 + 20);
    expect(lineOf(doc, 'Four').x).toBeCloseTo(72, 2);
  });

  it('reads a margin drop cap, and its distance from the text', () => {
    // dD-margin-page: sprmPPc 0xA0 (page, paragraph), fdct 2, hSpace 288.
    expect(
      framesOf(readDoc(capDoc({ pc: 0xa0, wr: 2, dcs: 0x1a, hSpaceTwips: 288 })).doc)[0],
    ).toEqual({
      hAnchor: 'page',
      vAnchor: 'text',
      wrap: 'around',
      hSpacePt: 14.4,
      dropCap: 'margin',
      lines: 3,
    });
  });

  it('reads a frame: its box, its place or alignment, its anchors and its wrap', () => {
    const one = (frame: DocParaFormat['frame']): FrameProperties | undefined =>
      framesOf(
        readDoc(
          buildDoc([{ text: 'Frame\rBody\r', compressed: true }], {
            paraRuns: [{ length: 6, ...(frame ? { frame } : {}) }, { length: 5 }],
          }),
        ).doc,
      )[0];
    // fC-right-h: 2880 × 1440 exact, xAlign right (XAS −8), margin/paragraph
    // (sprmPPc 0x60), around, hSpace 288.
    expect(
      one({ pc: 0x60, xas: -8, widthTwips: 2880, heightAbs: 1440, wr: 2, hSpaceTwips: 288 }),
    ).toEqual({
      widthPt: 144,
      heightPt: 72,
      heightRule: 'exact',
      xAlign: 'right',
      hAnchor: 'margin',
      vAnchor: 'text',
      wrap: 'around',
      hSpacePt: 14.4,
    });
    // fF-page-hv: x 2880, y 2880 from the page (sprmPPc 0x90), no height;
    // fG: notBeside (sprmPWr 1); bit 15 of sprmPWHeightAbs: at least.
    expect(
      one({ pc: 0x90, xas: 2880, yas: 2880, widthTwips: 2880, wr: 1, vSpaceTwips: 288 }),
    ).toEqual({
      widthPt: 144,
      xPt: 144,
      yPt: 144,
      hAnchor: 'page',
      vAnchor: 'page',
      wrap: 'notBeside',
      vSpacePt: 14.4,
    });
    expect(one({ pc: 0x40, yas: -12, widthTwips: 1440, heightAbs: 0x8000 | 720 })).toMatchObject({
      heightPt: 36,
      heightRule: 'atLeast',
      yAlign: 'bottom',
      vAnchor: 'margin',
    });
    // One neither sized nor placed is a frame by its wrap or its anchors (our
    // probe tfs); none by the page as the vertical one, or a distance.
    expect(one({ pc: 0x60, wr: 2 })).toEqual({
      hAnchor: 'margin',
      vAnchor: 'text',
      wrap: 'around',
    });
    expect(one({ pc: 0x10, wr: 0, hSpaceTwips: 288 })).toBeUndefined();
  });

  it("reads the frame of a floating table's paragraphs", () => {
    // Word 97 wrote a positioned table as frame sprms on its cells' paragraphs.
    const doc = readDoc(
      buildDoc([{ text: 'a\x07b\x07\x07After\r', compressed: true }], {
        paraRuns: [
          { length: 2, inTable: true, frame: { pc: 0x60, widthTwips: 2880, wr: 2 } },
          { length: 2, inTable: true, frame: { pc: 0x60, widthTwips: 2880, wr: 2 } },
          {
            length: 1,
            inTable: true,
            rowEnd: true,
            cellEdgesTwips: [0, 1440, 2880],
            frame: { pc: 0x60, widthTwips: 2880, wr: 2 },
          },
          { length: 6 },
        ],
      }),
    ).doc;
    const [table] = doc.body;
    const cells = table?.kind === 'table' ? table.table.rows[0]!.cells : [];
    const frame = { widthPt: 144, hAnchor: 'margin', vAnchor: 'text', wrap: 'around' };
    expect(cells.map((c) => framesOf({ body: c.content }))).toEqual([[frame], [frame]]);
  });

  it('reads Word 6 frame sprms as the Word 97 ones', () => {
    // Word 6 numbers the same sprms two higher: sprmPPc 29, sprmPWr 37,
    // sprmPDcs 46, sprmPDxaWidth 28, sprmPDxaFromText 49.
    const flow = readDoc(
      buildDoc6({
        text: 'W\rBody\r',
        paras: [
          { length: 2, grpprl: [29, 0x20, 37, 2, 46, 0x19, 0, 49, 0x20, 0x01] },
          { length: 5 },
        ],
      }),
    ).doc;
    expect(framesOf(flow)[0]).toEqual({
      hAnchor: 'text',
      vAnchor: 'text',
      wrap: 'around',
      hSpacePt: 14.4,
      dropCap: 'drop',
      lines: 3,
    });
  });

  it('keeps a raised run apart from the plain text around it', () => {
    // dP-position saved as .doc: "Hline ", "Hp4" raised 2 pt (sprmCHpsPos 4),
    // " Hafter" — all else alike, so the runs were merged as one and the
    // raise went with the first's formatting.
    const flow = readDoc(
      buildDoc([{ text: 'Hline Hp4 Hafter\r', compressed: true }], {
        formatRuns: [{ length: 6 }, { length: 3, hpsPos: 4 }, { length: 8 }],
      }),
    ).doc;
    const para = flow.body[0]!;
    expect(para.kind).toBe('paragraph');
    const runs = (para as Extract<BodyElement, { kind: 'paragraph' }>).paragraph.runs.map((r) => [
      (r as { text?: string }).text,
      r.properties.raisePt,
    ]);
    expect(runs).toEqual([
      ['Hline ', undefined],
      ['Hp4', 2],
      [' Hafter', undefined],
    ]);
  });
});
