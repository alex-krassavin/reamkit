import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BorderItem, PageItem, TextLineItem } from '@/layout/page-doc';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.4 w:shadow — a paragraph's box casting a shadow, as Word for Mac draws
// it (our probes sA–sG, single and double rules at w:sz 4, 12 and 24, space
// 4, measured in Word's PDF): a solid line as deep as the rule right of the
// right rule, from the top rule's inner edge down past the bottom rule by its
// depth, and under the bottom rule, from the left rule's inner edge right past
// the right rule by its depth. The box keeps the depth again over a shadowed
// top rule, empty, and under a shadowed bottom one, for the shadow.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const p = (text: string, pPr = ''): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const box = (shadow: boolean, sides = ['top', 'left', 'bottom', 'right']): string =>
  '<w:pBdr>' +
  sides
    .map(
      (s) =>
        `<w:${s} w:val="single" w:sz="12" w:space="4" w:color="000000"${shadow ? ' w:shadow="1"' : ''}/>`,
    )
    .join('') +
  '</w:pBdr>';

function lay(body: string): ReadonlyArray<PageItem> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  }).pages[0]!.commands;
}

const rules = (items: ReadonlyArray<PageItem>, side: BorderItem['side']): Array<BorderItem> =>
  items.filter((c): c is BorderItem => c.type === 'border' && c.side === side);

const baseline = (items: ReadonlyArray<PageItem>, word: string): number =>
  items.find(
    (c): c is TextLineItem =>
      c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === word),
  )!.baselineY;

const boxed = (shadow: boolean, sides?: Array<string>): string =>
  p('Above') + p('Boxed', box(shadow, sides)) + p('Below');

describe('a paragraph box casting a shadow', () => {
  it('draws the shadow right of the right rule and under the bottom one, as deep as the rule', () => {
    const items = lay(boxed(true));
    const [top] = rules(items, 'top');
    const [left] = rules(items, 'left');
    const right = rules(items, 'right').sort((a, b) => a.x - b.x);
    const bottom = rules(items, 'bottom').sort((a, b) => a.y - b.y);
    expect(right).toHaveLength(2);
    expect(bottom).toHaveLength(2);
    const [rule, shadow] = right;
    const [footRule, footShadow] = bottom;
    // Right of the right rule, from the top rule's inner edge…
    expect(shadow!.borderSizePt).toBe(1.5);
    expect(shadow!.x - 0.75).toBeCloseTo(rule!.x + 0.75, 6);
    expect(shadow!.y).toBeCloseTo(top!.y + 0.75, 6);
    // …down past the bottom rule by its depth.
    expect(shadow!.y + shadow!.height).toBeCloseTo(footRule!.y + 0.75 + 1.5, 6);
    // Under the bottom rule, from the left rule's inner edge right past the right rule.
    expect(footShadow!.borderSizePt).toBe(1.5);
    expect(footShadow!.y - 0.75).toBeCloseTo(footRule!.y + 0.75, 6);
    expect(footShadow!.x).toBeCloseTo(left!.x + 0.75, 6);
    expect(footShadow!.x + footShadow!.width).toBeCloseTo(rule!.x + 0.75 + 1.5, 6);
  });

  it('keeps the depth again over the top rule and under the bottom one', () => {
    const plain = lay(boxed(false));
    const shadowed = lay(boxed(true));
    expect(baseline(shadowed, 'Above')).toBeCloseTo(baseline(plain, 'Above'), 6);
    expect(baseline(shadowed, 'Boxed') - baseline(plain, 'Boxed')).toBeCloseTo(1.5, 6);
    expect(baseline(shadowed, 'Below') - baseline(plain, 'Below')).toBeCloseTo(3, 6);
    // The top rule stands under the empty room.
    const [plainTop] = rules(plain, 'top');
    const [shadowTop] = rules(shadowed, 'top');
    expect(shadowTop!.y - plainTop!.y).toBeCloseTo(1.5, 6);
  });

  it('casts none from a top or left rule alone, though the top keeps its room', () => {
    const plain = lay(boxed(false, ['top', 'left']));
    const shadowed = lay(boxed(true, ['top', 'left']));
    expect(rules(shadowed, 'right')).toHaveLength(0);
    expect(rules(shadowed, 'bottom')).toHaveLength(0);
    expect(baseline(shadowed, 'Boxed') - baseline(plain, 'Boxed')).toBeCloseTo(1.5, 6);
    expect(baseline(shadowed, 'Below') - baseline(plain, 'Below')).toBeCloseTo(1.5, 6);
  });

  it('keeps the room in a table cell too', () => {
    const cell = (shadow: boolean): string =>
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>' +
      p('Boxed', box(shadow)) +
      p('Below') +
      '</w:tc></w:tr></w:tbl>' +
      p('');
    const plain = lay(cell(false));
    const shadowed = lay(cell(true));
    expect(baseline(shadowed, 'Boxed') - baseline(plain, 'Boxed')).toBeCloseTo(1.5, 6);
    expect(baseline(shadowed, 'Below') - baseline(plain, 'Below')).toBeCloseTo(3, 6);
  });
});
