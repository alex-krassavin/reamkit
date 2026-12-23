import { describe, expect, it } from 'vitest';

import { cell, layPages, line, lines, row, table } from './fixtures/table-pages';

// §17.4.85 — a cell merged down over rows it needs more height than. The rules
// are those of Word for Mac's own print of our probe vm1 (23.12), which
// LibreOffice's of the same file agrees with.

const exact = (pts: number): string => `<w:trHeight w:val="${String(pts * 20)}" w:hRule="exact"/>`;
const least = (pts: number): string => `<w:trHeight w:val="${String(pts * 20)}"/>`;

/** `m1` to `m6` in a cell merged down over rows `r1` on, and the line after them. */
const laid = (rules: ReadonlyArray<string>, count = 6, vAlign = 'top'): string => {
  const at = `<w:vAlign w:val="${vAlign}"/>`;
  const merged = (i: number): string =>
    i === 0
      ? cell(lines('m', count), `<w:vMerge w:val="restart"/>${at}`)
      : cell('<w:p/>', `<w:vMerge/>${at}`);
  const t = rules.map((rule, i) => row(merged(i) + cell(line(`r${String(i + 1)}`)), rule));
  return layPages(table(t.join(''), { widths: [150, 150] }) + line('a1')).pages[0]!;
};
/** Where the line after the table stands: 56 and the height of its rows. */
const after = (page: string): number => Number(/a1@(\d+)/.exec(page)![1]) - 56;

describe('a cell merged down over rows too low for it', () => {
  it('makes the last of them taller', () => {
    expect(after(laid([least(20), least(20), least(20)]))).toBe(120);
    expect(laid([least(20), least(20), least(20)])).toContain('m1-6@56');
    expect(laid([exact(20), exact(20), least(20)])).toBe('m1-6@56 r1-3@56 a1@176');
  });

  it('makes none taller where the last has an exact height, though another might be', () => {
    for (const rules of [
      [exact(20), exact(20), exact(20)],
      [exact(20), least(20), exact(20)],
      [least(20), exact(20), exact(20)],
      [exact(20), '', exact(20)],
    ]) {
      expect(after(laid(rules))).toBe(60);
    }
  });

  it('shows its words from the top then, and as it is aligned where it has room', () => {
    const rules = [exact(20), exact(20), exact(15)];
    for (const at of ['top', 'center', 'bottom']) {
      expect(laid(rules, 6, at)).toMatch(/^m1-\d@56 /);
    }
    expect(laid(rules, 1, 'bottom')).toContain('m1@91');
    expect(laid(rules, 1, 'center')).toContain('m1@74');
  });
});
