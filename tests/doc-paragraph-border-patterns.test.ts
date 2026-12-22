import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { BodyElement, Border } from '@/core/document-model';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';

// [MS-DOC] §2.9.16 Brc — a .doc paragraph's rule in one of §17.18.2's special
// patterns. Word for Mac saves the .docx probes cmp c01–c14, sp d4 and e0 and
// the shadowed sA and sE as .doc with the pattern's brcType, its w:sz as
// dptLineWidth and w:shadow as fShadow, and draws each .doc as the .docx
// (probes dpat, Word's PDFs of both). We drew a compound pattern as one line,
// a 3-D one in its colour alone, a wave as a solid rule, and no shadow.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const TEXT = 'Ruled words stand in their box.\rNext\r';
const RULED = TEXT.indexOf('\r') + 1;
const SIDES = ['top', 'left', 'bottom', 'right'] as const;

interface Pattern {
  readonly val: string;
  readonly brcType: number;
  readonly sz: number;
  readonly cv?: number;
  readonly color?: string;
  readonly shadow?: boolean;
}

const docOf = (p: Pattern): Uint8Array => {
  const brc = {
    cv: p.cv ?? 0,
    width: p.sz,
    brcType: p.brcType,
    space: 4,
    shadow: p.shadow === true,
  };
  return buildDoc([{ text: TEXT, compressed: false }], {
    paraRuns: [
      { length: RULED, brc: { top: brc, left: brc, bottom: brc, right: brc } },
      { length: TEXT.length - RULED },
    ],
  });
};
const docxOf = (p: Pattern): Uint8Array => {
  const side = (s: string): string =>
    `<w:${s} w:val="${p.val}" w:sz="${String(p.sz)}" w:space="4" w:color="${p.color ?? '000000'}"${
      p.shadow ? ' w:shadow="1"' : ''
    }/>`;
  return buildDocxFromBody(
    `<w:p><w:pPr><w:pBdr>${SIDES.map(side).join('')}</w:pBdr></w:pPr><w:r><w:t>Ruled words stand in their box.</w:t></w:r></w:p>` +
      '<w:p><w:r><w:t>Next</w:t></w:r></w:p>' +
      SECT,
  );
};
const bordersOf = (body: ReadonlyArray<BodyElement>) =>
  body.find((el) => el.kind === 'paragraph')?.paragraph.properties.borders;

const PATTERNS: ReadonlyArray<Pattern> = [
  { val: 'triple', brcType: 10, sz: 4 },
  { val: 'thinThickSmallGap', brcType: 11, sz: 12 },
  { val: 'thinThickMediumGap', brcType: 14, sz: 24 },
  { val: 'thickThinLargeGap', brcType: 18, sz: 12 },
  { val: 'wave', brcType: 20, sz: 12 },
  { val: 'doubleWave', brcType: 21, sz: 4 },
  { val: 'dashDotStroked', brcType: 23, sz: 24 },
  { val: 'threeDEmboss', brcType: 24, sz: 24 },
  { val: 'threeDEngrave', brcType: 25, sz: 2 },
  { val: 'threeDEmboss', brcType: 24, sz: 4, cv: 0x0000ff, color: 'FF0000' },
  { val: 'single', brcType: 1, sz: 12, shadow: true },
  { val: 'double', brcType: 3, sz: 6, shadow: true },
];

describe('a .doc paragraph’s rule in a special pattern (Brc)', () => {
  for (const p of PATTERNS) {
    it(`reads ${p.val} at ${String(p.sz)}${p.color ? ` in ${p.color}` : ''}${p.shadow ? ', shadowed,' : ''} as the .docx rule`, () => {
      const doc = bordersOf(readDoc(docOf(p)).doc.body);
      const docx = bordersOf(readDocx(docxOf(p)).doc.body);
      expect(docx?.top).toBeDefined();
      for (const side of SIDES) expect(doc?.[side]).toEqual(docx?.[side]);
    });
  }

  it('draws a 3-D rule in its three greys, outside to in', () => {
    const doc = readDoc(docOf({ val: 'threeDEmboss', brcType: 24, sz: 24 })).doc;
    const top: Border | undefined = bordersOf(doc.body)?.top;
    expect(top?.parts).toEqual([1.5, 0, 3, 0, 1.5]);
    const commands = layoutStyledDocument(doc.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(doc),
    }).pages[0]!.commands as unknown as ReadonlyArray<{ type: string; borderColorHex?: string }>;
    const colours = new Set(commands.map((c) => c.borderColorHex).filter((c) => c !== undefined));
    for (const grey of ['C0C0C0', '606060', '000000']) expect(colours).toContain(grey);
  });
});
