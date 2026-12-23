// Whether a work's cost grows with its size, and no faster — told neither by how
// fast the machine is nor by how busy.
//
// A wall clock under a fixed limit answers both of those instead: a second that
// is ample alone is too short beside five other jobs. So the same work is done
// at two sizes, one sixteen times the other, and only their quotient is judged:
// 16 for a cost linear in the size, 256 for the square of it, less for either
// where a part of the cost is the same at any size. What is measured is the
// processor's time, which does not run while another job has the processor, and
// of several rounds the least counts: whatever disturbs one only ever adds.

import { expect } from 'vitest';

/** How many times the smaller size the larger one is. */
const TIMES = 16;
/** Between 16 and 256, as far from the one as from the other. */
const TOO_STEEP = 64;
/** The shortest stretch measured, in milliseconds; a quicker work is repeated. */
const STRETCH_MS = 4;
/** A round this long, in milliseconds, is no disturbance: it is not tried again. */
const DECIDED_MS = 1500;
/** The rounds a verdict takes at least, for the compiler to be done with the work, and at most. */
const ROUNDS = { least: 4, most: 10 };

/** A work of one size: what it prepares is not measured, the function returned is. */
export type SizedWork = (size: number) => () => unknown;

/** The processor's time so far, in milliseconds: this thread's where Node tells it. */
function cpuMs(): number {
  const { user, system } =
    typeof process.threadCpuUsage === 'function' ? process.threadCpuUsage() : process.cpuUsage();
  return (user + system) / 1000;
}

/** What one run costs, in milliseconds, over as many runs as fill a stretch. */
function costOf(run: () => unknown): number {
  for (let runs = 1; ; runs *= 4) {
    const start = cpuMs();
    for (let i = 0; i < runs; i++) run();
    const spent = cpuMs() - start;
    if (spent >= STRETCH_MS) return spent / runs;
  }
}

/** How many times its cost at a sixteenth of `size` a work costs at `size`. */
export function costGrowth(work: SizedWork, size: number): number {
  const small = work(Math.round(size / TIMES));
  const large = work(size);
  const least = { small: Infinity, large: Infinity };
  for (let round = 1; round <= ROUNDS.most; round++) {
    least.small = Math.min(least.small, costOf(small));
    least.large = Math.min(least.large, costOf(large));
    const settled = round >= ROUNDS.least && least.large < least.small * TOO_STEEP;
    if (settled || least.large > DECIDED_MS) break;
  }
  return least.large / least.small;
}

/** Fails for a work whose cost grows faster than its size. */
export function expectLinear(work: SizedWork, size: number): void {
  expect(costGrowth(work, size), 'the cost at sixteen times the size').toBeLessThan(TOO_STEEP);
}
