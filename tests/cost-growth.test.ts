// The judge of the tests that say "in time linear in it": it has to tell a cost
// that grows with the size from one that grows with its square, or they hold
// nothing.

import { describe, expect, it } from 'vitest';

import { costGrowth, expectLinear } from './fixtures/cost-growth';

const numbers = (n: number): Array<number> => Array.from({ length: n }, (_, i) => i);

describe('costGrowth', () => {
  it('passes a list looked up in a map', () => {
    expectLinear((n) => {
      const list = numbers(n);
      return () => {
        const at = new Map(list.map((v, i) => [v, i]));
        return list.reduce((sum, v) => sum + at.get(v)!, 0);
      };
    }, 20_000);
  }, 60_000);

  it('fails the same list searched through for each of its members', () => {
    const work = (n: number) => {
      const list = numbers(n);
      return () => list.reduce((sum, v) => sum + list.findIndex((x) => x === v), 0);
    };
    expect(costGrowth(work, 10_000)).toBeGreaterThan(100);
    expect(() => {
      expectLinear(work, 10_000);
    }).toThrow('sixteen times');
  }, 60_000);

  it('fails an expression that tries every blank of a run as its start', () => {
    expect(() => {
      expectLinear((n) => {
        const text = `x${' '.repeat(n)}y`;
        return () => text.replace(/\s+$/, '');
      }, 10_000);
    }).toThrow('sixteen times');
  }, 60_000);
});
