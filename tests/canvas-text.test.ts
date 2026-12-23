import { describe, expect, it } from 'vitest';

import type {
  BodyElement,
  ParagraphProperties,
  Run,
  RunProperties,
  TableRow,
} from '@/core/document-model';
import type { ResolvedRunProperties } from '@/core/style-cascade';
import {
  EMPTY_STYLE_SHEET,
  resolveParagraphProperties,
  resolveRunProperties,
} from '@/core/style-cascade';
import { canvasTextXml } from '@/word/canvas-text';
import { pt } from '@/core/ir';

// §20.1.2.2.41 `a:txSp` — a canvas knows no style and no list of the document's:
// what a run and a paragraph look like stands beside them in full, and what
// DrawingML has no word for is told.

const looks = (own: RunProperties = {}): ResolvedRunProperties =>
  resolveRunProperties(own, {}, EMPTY_STYLE_SHEET);
const para = (
  runs: ReadonlyArray<Partial<Run> & { own?: RunProperties }>,
  own: ParagraphProperties = {},
): BodyElement => ({
  kind: 'paragraph',
  paragraph: {
    properties: {
      ...resolveParagraphProperties(own, EMPTY_STYLE_SHEET),
      ...(own.numbering ? { numbering: own.numbering } : {}),
      ...(own.runProperties ? { runProperties: looks(own.runProperties) } : {}),
    },
    runs: runs.map(({ own: look, ...run }) => ({ text: '', ...run, properties: looks(look) })),
  },
});
const written = (...content: ReadonlyArray<BodyElement>): { xml: string; lost: Array<string> } => {
  const lost: Array<string> = [];
  const xml = canvasTextXml({ content }, '<a:bodyPr/>', (what) => lost.push(what));
  return { xml, lost };
};
/** The attributes of a run's `a:rPr`, but for the three every run states. */
const run = (own: RunProperties): string =>
  /<a:rPr(?: lang="[^"]*")? sz="\d+" b="[01]" i="[01]"([^>]*)>/u.exec(
    written(para([{ text: 'x', own }])).xml,
  )![1]!;
const paragraph = (own: ParagraphProperties): string =>
  /<a:pPr.*?(?:\/>(?=<a:r>)|<\/a:pPr>)/u.exec(written(para([{ text: 'x' }], own)).xml)![0];

describe('the words of a shape in a written locked canvas (§20.3)', () => {
  it('states how a run looks', () => {
    expect(run({})).toBe('');
    expect(run({ underline: 'single' })).toBe(' u="sng"');
    expect(run({ underline: 'thick' })).toBe(' u="heavy"');
    expect(run({ underline: 'wavyDouble' })).toBe(' u="wavyDbl"');
    expect(run({ underline: 'dotted' })).toBe(' u="dotted"');
    expect(run({ strike: true })).toBe(' strike="sngStrike"');
    expect(run({ caps: true, smallCaps: true })).toBe(' cap="all"');
    expect(run({ smallCaps: true })).toBe(' cap="small"');
    expect(run({ letterSpacingPt: pt(1.5) })).toBe(' spc="150"');
    expect(run({ verticalAlign: 'superscript' })).toBe(' baseline="30000"');
    expect(run({ verticalAlign: 'subscript' })).toBe(' baseline="-25000"');
  });

  it('states how a paragraph stands', () => {
    expect(paragraph({ spacingBefore: pt(6), spacingAfter: pt(3) })).toContain(
      '<a:spcBef><a:spcPts val="600"/></a:spcBef><a:spcAft><a:spcPts val="300"/></a:spcAft>',
    );
    // Lines one and a half apart, exactly 20 pt, at least 20 pt, and single.
    expect(paragraph({ spacingLine: pt(18), spacingLineRule: 'auto' })).toContain(
      '<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>',
    );
    expect(paragraph({ spacingLine: pt(20), spacingLineRule: 'exact' })).toContain(
      '<a:lnSpc><a:spcPts val="2000"/></a:lnSpc>',
    );
    for (const own of [
      { spacingLine: pt(20), spacingLineRule: 'atLeast' as const },
      { spacingLine: pt(12), spacingLineRule: 'auto' as const },
    ]) {
      expect(paragraph(own)).not.toContain('lnSpc');
    }
    const drawnIn = paragraph({
      alignment: 'center',
      indentLeft: pt(10),
      indentRight: pt(5),
      indentFirstLine: pt(-2),
    });
    expect(drawnIn).toContain(' marL="127000" marR="63500" indent="-25400" algn="ctr"');
    expect(paragraph({ bidi: true })).toContain(' rtl="1"');
    expect(paragraph({ bidi: false })).not.toContain('rtl');
  });

  it('keeps the size of the paragraph mark, a line break, and leaves hidden words out', () => {
    const { xml, lost } = written(
      para([{ text: 'one\ntwo' }, { text: 'gone', own: { hidden: true } }], {
        runProperties: { fontSizePt: pt(30) },
      }),
    );
    expect(xml.match(/<a:t>.*?<\/a:t>|<a:br>/gu)).toEqual([
      '<a:t>one</a:t>',
      '<a:br>',
      '<a:t>two</a:t>',
    ]);
    expect(/<a:endParaRPr[^>]* sz="(\d+)"/u.exec(xml)?.[1]).toBe('3000');
    expect(lost).toEqual([]);
  });

  it('tells what it cannot hold', () => {
    const told = (own: Partial<Run>): Array<string> => written(para([{ text: 'x', ...own }])).lost;
    expect(told({ math: {} as NonNullable<Run['math']> })).toEqual(['an equation']);
    expect(told({ field: {} as NonNullable<Run['field']> })).toEqual(['a field']);
    expect(told({ href: 'https://example.com/' })).toEqual(['a link']);
    expect(told({ anchor: 'top' })).toEqual(['a link']);
    expect(told({ footnoteRef: '1' })).toEqual(['a note']);
    expect(told({ endnoteRef: '1' })).toEqual(['a note']);
    const framed = (own: ParagraphProperties): Array<string> => written(para([], own)).lost;
    expect(framed({ shading: { colorHex: 'FFFF00' } })).toEqual(['a border or a fill']);
    expect(framed({ numbering: { numId: '1', ilvl: 0 } })).toEqual(['a list marker']);
  });

  it('sets the paragraphs of a table one after another', () => {
    const row = (...cells: ReadonlyArray<string>): TableRow =>
      ({ cells: cells.map((text) => ({ content: [para([{ text }])] })) }) as unknown as TableRow;
    const table = { kind: 'table', table: { rows: [row('a', 'b'), row('c', 'd')] } };
    const { xml, lost } = written(table as unknown as BodyElement);
    expect(xml.match(/(?<=<a:t>).(?=<\/a:t>)/gu)).toEqual(['a', 'b', 'c', 'd']);
    expect(lost).toEqual(['a table']);
  });

  it('leaves half a surrogate pair out', () => {
    const { xml } = written(para([{ text: `a${String.fromCharCode(0xd800)}b` }]));
    expect(xml).toContain('<a:t>ab</a:t>');
  });
});
