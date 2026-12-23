// A sheet's words in a face that stands in for the one they name. Every face is
// Roboto here: it has Calibri's name as a face of its own widths, and Tahoma's
// as a stand-in's, so the two differ by the allowance for a stand-in alone.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { TextLineItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

interface Case {
  readonly face?: string;
  readonly widthChars: number;
  readonly heightPt?: number;
  readonly mergeRefs?: ReadonlyArray<string>;
  readonly layoutProfile?: LayoutProfile;
}

/** A cell that wraps, set in `face`: its lines as the page has them, and where the row under it stands. */
function set(
  words: string,
  { face = 'Tahoma', widthChars, heightPt, mergeRefs, layoutProfile }: Case,
): { seen: Array<string>; unseen: Array<string>; share: number; underPt: number } {
  const cell = (value: string) => ({ value, styleIndex: 1 });
  const flow = Ream.parse(
    buildXlsx({
      rows: [[cell(words)], [cell('')], [cell('under')]],
      columns: [{ min: 1, max: 1, widthChars }],
      ...(heightPt !== undefined
        ? { rowHeights: [0, 1].map((row) => ({ row, heightPt, customHeight: true })) }
        : {}),
      ...(mergeRefs ? { mergeRefs: [...mergeRefs] } : {}),
      stylesXml:
        '<fonts count="2"><font><sz val="10"/><name val="Calibri"/></font>' +
        `<font><sz val="10"/><name val="${face}"/></font></fonts>` +
        '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
        '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/>' +
        '<xf fontId="1" applyFont="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf></cellXfs>',
    }),
  ).flow;
  const lines = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    ...(layoutProfile ? { layoutProfile } : {}),
    registry: FontRegistry.fromBytes(FONTS),
  }).pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
  const text = (item: TextLineItem): string =>
    item.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
  const own = lines.filter((l) => text(l) !== 'under');
  const [first] = own[0]!.line.tokens;
  if (first?.kind !== 'text') throw new Error('no words');
  return {
    seen: own.filter((l) => !l.unseen).map(text),
    unseen: own.filter((l) => l.unseen).map(text),
    share: first.resolvedRun.widthScale ?? 1,
    underPt: lines.find((l) => text(l) === 'under')!.baselineY,
  };
}

const HEADING = 'Valuation Date Remaining';
const LEAST = 1 / 1.1;

describe('a word of a sheet’s cell too wide for its column', () => {
  it('is cut in a face of its own widths', () => {
    expect(set('Cumulative', { widthChars: 10.6, face: 'Calibri' }).seen).toEqual([
      'Cumulativ',
      'e',
    ]);
  });

  it('stays whole in a stand-in, its letters narrower, and gives the row no second line', () => {
    const { seen, share, underPt } = set('Cumulative', { widthChars: 10.6 });
    expect(seen).toEqual(['Cumulative']);
    expect(share).toBeCloseTo(LEAST);
    expect(underPt).toBe(set('Short', { widthChars: 10.6 }).underPt);
  });

  it('is cut in a stand-in too where a tenth is not enough, its letters as they are', () => {
    const { seen, share } = set('Cumulative', { widthChars: 9.6 });
    expect(seen).toEqual(['Cumulati', 've']);
    expect(share).toBe(1);
  });
});

describe('the lines of a sheet’s cell its row has no room for', () => {
  const pinned = { widthChars: 15, heightPt: 26 };

  it('are fewer in a stand-in with its letters as much narrower as that needs', () => {
    const own = set(HEADING, { ...pinned, face: 'Calibri' });
    expect(own).toMatchObject({ seen: ['Valuation', 'Date'], unseen: [' Remaining'], share: 1 });
    const { seen, unseen, share, underPt } = set(HEADING, pinned);
    expect([seen, unseen]).toEqual([['Valuation Date', 'Remaining'], []]);
    expect(share).toBeGreaterThan(LEAST + 0.02);
    expect(share).toBeLessThan(1);
    expect(underPt).toBe(own.underPt);
  });

  it('are so in a cell merged down as well', () => {
    const merged = { widthChars: 15, heightPt: 13, mergeRefs: ['A1:A2'] };
    expect(set(HEADING, { ...merged, face: 'Calibri' }).unseen).toEqual([' Remaining']);
    expect(set(HEADING, merged)).toMatchObject({
      seen: ['Valuation Date', 'Remaining'],
      unseen: [],
    });
  });

  it('stay out of sight where narrower letters do not bring them all in', () => {
    const far = { widthChars: 13, heightPt: 26 };
    expect(set(HEADING, far)).toEqual(set(HEADING, { ...far, face: 'Calibri' }));
  });

  it('are LibreOffice’s own under its profile, which measures in the face it has', () => {
    const { seen, share } = set(HEADING, { ...pinned, layoutProfile: 'libreoffice' });
    expect(seen).toEqual(['Valuation', 'Date']);
    expect(share).toBe(1);
  });
});
