// The pages of a sheet's strip of columns past the last with something on it are
// left out, and `&N` counts the pages there are.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxCellSpec } from './fixtures/build-xlsx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};

/** What the pages of a sheet of 100 rows show, whose column N holds a word in the rows named. */
function pagesOf(...filled: ReadonlyArray<number>): Array<string> {
  const rows = Array.from({ length: 100 }, (_, r) =>
    Array.from(
      { length: 14 },
      (__, c): XlsxCellSpec => ({
        value: c === 0 ? 'a' : c === 13 && filled.includes(r + 1) ? 'n' : null,
      }),
    ),
  );
  const { flow } = Ream.parse(
    buildXlsx({ sheets: [{ name: 'S', rows, headerFooter: { oddFooter: '&C&P/&N' } }] }),
  );
  const { pages } = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
  });
  return pages.map((page) =>
    page.commands
      .flatMap((c) =>
        c.type === 'line'
          ? [c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('')]
          : [],
      )
      .filter((text) => text !== '' && text !== 'a')
      .join(' '),
  );
}

describe('the number of pages in a sheet’s footer', () => {
  it('counts no page that is left out', () => {
    expect(pagesOf(1, 100)).toEqual(['1/6', '2/6', '3/6', 'n 4/6', '5/6', 'n 6/6']);
    expect(pagesOf(1)).toEqual(['1/4', '2/4', '3/4', 'n 4/4']);
  });
});
