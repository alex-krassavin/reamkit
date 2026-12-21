// §17.6.10 — the rules round a .doc section's pages, read from the sprms Word
// for Mac writes to the .doc it saves from our probes pgb6 (w:pgBorders in each
// pattern, each side its own colour, offset from the page at w:space 24 and
// from the text at 4) and pgb7 (w:display): a Brc80 and a Brc for each side
// (sprmSBrcTop80 … sprmSBrcRight, the Brc with the exact colour), and
// sprmSPgbProp, whose pgbApplyTo names the pages and pgbOffsetFrom what the
// space is measured from. Word prints each .doc as it prints the .docx it came
// from; we read no page rules from a .doc at all, and drew a w:display'ed
// page border on every page of its section.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FlowDoc } from '@/core/ir/flow';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const PB = String.fromCharCode(0x0c); // a page break, or, closing a section, its mark

// A grpprl from Word's own bytes: each sprm's opcode (as written, big end
// first here) and its operand.
const sprms = (spec: string): Uint8Array =>
  Uint8Array.from(
    spec
      .trim()
      .split(/\s+/u)
      .flatMap((pair) => {
        const [op, arg] = pair.split(':') as [string, string];
        const code = parseInt(op, 16);
        const bytes = Buffer.from(arg, 'hex');
        // A Brc's sprm takes a count byte before its operand.
        return [code & 0xff, code >> 8, ...(code >> 13 === 6 ? [bytes.length] : []), ...bytes];
      }),
  );

const SIDES = ['top', 'left', 'bottom', 'right'] as const;

// h7-shadow-all.doc, as Word wrote its two sections.
const H7 = [
  sprms(
    '702b:18010638 702c:18010b38 702d:18010a38 702e:18010538 522f:2000 ' +
      'd234:ff00000018013800 d235:00b0500018013800 d236:0070c00018013800 d237:7030a00018013800',
  ),
  sprms(
    '702b:18010624 702c:18010b24 702d:18010a24 702e:18010524 ' +
      'd234:ff00000018012400 d235:00b0500018012400 d236:0070c00018012400 d237:7030a00018012400',
  ),
];

// p7-display.doc: firstPage from the page edge, then notFirstPage from the text.
const P7 = [
  sprms(
    '702b:0c010618 702c:0c010618 702d:0c010618 702e:0c010618 522f:2100 ' +
      'd234:ff0000000c011800 d235:ff0000000c011800 d236:ff0000000c011800 d237:ff0000000c011800',
  ),
  sprms(
    '702b:06030a04 702c:06030a04 702d:06030a04 702e:06030a04 522f:0200 ' +
      'd234:0070c00006030400 d235:0070c00006030400 d236:0070c00006030400 d237:0070c00006030400',
  ),
];

const PAGE =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const COLORS: Record<string, string> = {
  top: 'FF0000',
  left: '00B050',
  bottom: '0070C0',
  right: '7030A0',
};

// The .docx the probe was: the same two sections in w:pgBorders.
function docxOf(sections: ReadonlyArray<string>): FlowDoc {
  const [first, second] = sections as [string, string];
  return Ream.parse(
    buildDocxFromBody(
      '<w:p><w:r><w:t>one</w:t></w:r></w:p>' +
        `<w:p><w:pPr><w:sectPr>${PAGE}${first}</w:sectPr></w:pPr></w:p>` +
        '<w:p><w:r><w:t>two</w:t></w:r></w:p>' +
        `<w:sectPr>${PAGE}${second}</w:sectPr>`,
    ),
  ).flow;
}

const rules = (val: string, sz: number, space: number, color?: string, shadow = false): string =>
  SIDES.map(
    (s) =>
      `<w:${s} w:val="${val}" w:sz="${String(sz)}" w:space="${String(space)}" ` +
      `w:color="${color ?? COLORS[s]!}"${shadow ? ' w:shadow="1"' : ''}/>`,
  ).join('');

// Whether each page draws a page rule.
function ruledPages(doc: FlowDoc): Array<boolean> {
  return layoutStyledDocument(doc.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(doc),
  }).pages.map((page) => page.commands.some((c) => c.type === 'border'));
}

describe('.doc page borders', () => {
  it('reads each side’s rule, its space and shadow, and where the space is measured from', () => {
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two\r`, compressed: false }], {
        sections: [
          { length: 4, sprms: H7[0]! },
          { length: 4, sprms: H7[1]! },
        ],
      }),
    ).doc;
    const docx = docxOf([
      `<w:pgBorders w:offsetFrom="page">${rules('single', 24, 24, undefined, true)}</w:pgBorders>`,
      `<w:pgBorders w:offsetFrom="text">${rules('single', 24, 4, undefined, true)}</w:pgBorders>`,
    ]);
    expect(doc.sections.map((s) => s.properties.pageBorders)).toEqual(
      docx.sections.map((s) => s.properties.pageBorders),
    );
    expect(doc.sections[0]?.properties.pageBorders?.offsetFrom).toBe('page');
    expect(doc.sections[1]?.properties.pageBorders?.borders.left?.colorHex).toBe('00B050');
  });

  it('takes a side’s Brc80 where the section states no Brc', () => {
    // h3-top-only's first section without its sprmSBrcTop: ico 6 is red.
    const doc = readDoc(
      buildDoc([{ text: 'one\r', compressed: false }], {
        sections: [{ length: 4, sprms: sprms('702b:18010618 522f:2000') }],
      }),
    ).doc;
    // A document of one section has it as its only `section`.
    const pg = doc.section?.pageBorders;
    expect(pg?.borders.top).toMatchObject({ colorHex: 'FF0000', spacePt: 24 });
    expect(pg?.borders.left).toBeUndefined();
  });

  it('draws them on the pages pgbApplyTo and w:display name', () => {
    const doc = readDoc(
      buildDoc([{ text: `one${PB}two${PB}three${PB}four\r`, compressed: false }], {
        sections: [
          { length: 8, sprms: P7[0]! },
          { length: 11, sprms: P7[1]! },
        ],
      }),
    ).doc;
    expect(doc.sections.map((s) => s.properties.pageBorders?.display)).toEqual([
      'firstPage',
      'notFirstPage',
    ]);
    // Word for Mac (pgb7): page 1, the first section's first; page 4, the
    // second section's second.
    expect(ruledPages(doc)).toEqual([true, false, false, true]);
    const docx = Ream.parse(
      buildDocxFromBody(
        '<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/><w:t>two</w:t></w:r></w:p>' +
          `<w:p><w:pPr><w:sectPr>${PAGE}<w:pgBorders w:display="firstPage" w:offsetFrom="page">${rules('single', 12, 24, 'FF0000')}</w:pgBorders></w:sectPr></w:pPr></w:p>` +
          '<w:p><w:r><w:t>three</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/><w:t>four</w:t></w:r></w:p>' +
          `<w:sectPr>${PAGE}<w:pgBorders w:display="notFirstPage" w:offsetFrom="text">${rules('double', 6, 4, '0070C0')}</w:pgBorders></w:sectPr>`,
      ),
    ).flow;
    expect(ruledPages(docx)).toEqual([true, false, false, true]);
  });
});
