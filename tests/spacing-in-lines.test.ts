// ECMA-376 Part 1 §17.3.1.33 — `w:beforeLines` and `w:afterLines`, the space
// before and after a paragraph in hundredths of a line. Measured in Word for Mac
// and LibreOffice (our probe lns, 17 cases): Word takes it over any length and
// counts a line of the section's grid, LibreOffice the length, and 12 pt a line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const registry = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
});
const LINE = 14;
const p = (text: string, spacing = '', style = ''): string =>
  `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ''}` +
  `<w:spacing ${spacing} w:line="280" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** Word's template leaves 8 pt after a paragraph that says nothing of it. */
const NONE = 'w:after="0"';
const style = (id: string, spacing: string): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/>` +
  `<w:pPr><w:spacing ${spacing}/></w:pPr></w:style>`;
const stylesXml =
  style('Lines', 'w:beforeLines="150" w:afterLines="100"') +
  style('Points', 'w:before="240" w:after="120"');
const lines = (type: string, pitch: number): string =>
  `<w:docGrid${type ? ` w:type="${type}"` : ''} w:linePitch="${String(pitch)}"/>`;
const doc = (body: string, grid = ''): FlowDoc =>
  Ream.parse(
    buildDocxFromBody(
      `${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" ` +
        `w:bottom="1440" w:left="1440"/>${grid}</w:sectPr>`,
      { stylesXml },
    ),
  ).flow;

/** The spaces between the lines a, b and c, under Word's rules and LibreOffice's. */
function gaps(flow: FlowDoc): Record<'word' | 'libreoffice', Array<number>> {
  const under = (layoutProfile: 'word' | 'libreoffice'): Array<number> => {
    const options = { registry, ...flowRenderOptions(flow), layoutProfile };
    const at = layoutStyledDocument(flow.body, options).pages[0]!.commands.flatMap((c) =>
      c.type === 'line' ? [c.baselineY as number] : [],
    );
    return at.slice(1).map((y, i) => Math.round((y - at[i]! - LINE) * 100) / 100);
  };
  return { word: under('word'), libreoffice: under('libreoffice') };
}
const between = (b: string, grid = ''): ReturnType<typeof gaps> =>
  gaps(doc(p('a', NONE) + b + p('c'), grid));

describe('spacing stated in lines (§17.3.1.33)', () => {
  it('is 12 pt a line without a grid of lines', () => {
    const half = p('b', 'w:beforeLines="150" w:afterLines="77"');
    for (const grid of ['', lines('', 480)]) {
      expect(between(half, grid)).toEqual({ word: [18, 9.24], libreoffice: [18, 9.24] });
    }
  });

  it('counts the lines of the section’s grid in Word', () => {
    const b = p('b', 'w:beforeLines="150" w:afterLines="50"');
    expect(between(b, lines('lines', 480))).toEqual({ word: [36, 12], libreoffice: [18, 6] });
    expect(between(b, lines('linesAndChars', 360)).word).toEqual([27, 9]);
  });

  it('beats the length beside it in Word, and is beaten by it in LibreOffice', () => {
    const b = p('b', 'w:beforeLines="150" w:before="100" w:afterLines="100" w:after="100"');
    expect(between(b)).toEqual({ word: [18, 12], libreoffice: [5, 5] });
    // 0 lines are none stated.
    const none = p('b', 'w:beforeLines="0" w:before="240" w:afterLines="0" w:after="240"');
    expect(between(none)).toEqual({ word: [12, 12], libreoffice: [12, 12] });
  });

  it('beats a length whichever layer states either in Word', () => {
    const length = 'w:before="100" w:after="100"';
    expect(between(p('b', length, 'Lines'))).toEqual({ word: [18, 12], libreoffice: [5, 5] });
    const off = `w:beforeLines="0" w:afterLines="0" ${length}`;
    expect(between(p('b', off, 'Lines'))).toEqual({ word: [5, 5], libreoffice: [5, 5] });
    const half = p('b', 'w:beforeLines="50" w:afterLines="50"', 'Points');
    expect(between(half)).toEqual({ word: [6, 6], libreoffice: [6, 6] });
  });

  it('gives way to an automatic space', () => {
    const flags = 'w:beforeAutospacing="1" w:afterAutospacing="1"';
    const b = p('b', `w:beforeLines="150" w:afterLines="150" ${flags}`);
    expect(between(b, lines('lines', 480))).toEqual({ word: [14, 14], libreoffice: [14, 14] });
  });

  it('is written back, with the length LibreOffice goes by', () => {
    const b = p('b', 'w:beforeLines="150" w:before="100" w:afterLines="50"', 'Points');
    const flow = doc(p('a', NONE) + b + p('c'), lines('lines', 480));
    const back = readDocx(writeDocx(flow).bytes).doc;
    expect(gaps(back)).toEqual(gaps(flow));
    expect(gaps(back)).toEqual({ word: [36, 12], libreoffice: [5, 6] });
  });
});
