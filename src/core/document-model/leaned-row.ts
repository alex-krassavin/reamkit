// §18.8.1 `textRotation` — the cells of a worksheet's row that lean with their
// text, as Excel for Mac draws them (probes trA and trC, 2026-12-23).

import type { Border, CellBorders, CellShading, TableCell } from './types';

/** What a leaned cell draws along its slope (TurnedCellText.leans). */
export interface CellLean {
  /** The ground between its sides. */
  readonly shading?: CellShading;
  /** The rule along its left side, from the foot of the cell's left edge. */
  readonly left?: Border;
  /** The rule along its right side, from the foot of the cell's right edge. */
  readonly right?: Border;
  /** The rule over it, at the row's top, as far off as the slope takes it. */
  readonly top?: Border;
}

/** A border that draws nothing and lets none of the table's own be drawn. */
const NO_RULE: Border = { style: 'none' };

function weight(b: Border | undefined): number {
  return !b || b.style === 'none' ? 0 : (b.width ?? 0.5);
}

/** The rule two cells share: the heavier, the left one's where they weigh the same. */
function shared(before: Border | undefined, after: Border | undefined): Border | undefined {
  const rule = weight(after) > weight(before) ? after : before;
  return weight(rule) > 0 ? rule : undefined;
}

/**
 * A row's cells with what the leaned ones draw taken off them and off their
 * neighbours: a leaned cell's ground, its top, and the rules of its two sides,
 * the neighbours' rules on those edges among them. A side between two leaned
 * cells goes with the later one, whose slope Excel gives it. Where a leaned
 * cell has neither a ground nor a rule on a side, the table's own rule there
 * (a printed gridline) stays.
 *
 * @param cells The row's cells, left to right.
 * @returns The same cells, unless one of them leans; and what each leaned one
 *   draws, by its place in the row.
 */
export function leanedRow(cells: ReadonlyArray<TableCell>): {
  readonly cells: ReadonlyArray<TableCell>;
  readonly leans: ReadonlyMap<number, CellLean>;
} {
  const leans = new Map<number, CellLean>();
  const isLeaned = (i: number): boolean => cells[i]?.properties.turnedText?.leans === true;
  if (!cells.some((_, i) => isLeaned(i))) return { cells, leans };
  const out = cells.map((c) => ({ ...c, properties: { ...c.properties } }));
  const setSide = (i: number, side: 'left' | 'right', rule: Border): void => {
    const cell = out[i];
    if (cell) cell.properties.borders = { ...cell.properties.borders, [side]: rule };
  };
  const bordersOf = (i: number): CellBorders => cells[i]?.properties.borders ?? {};
  for (let i = 0; i < cells.length; i++) {
    if (!isLeaned(i)) continue;
    const { shading, borders } = cells[i]!.properties;
    const left = shared(bordersOf(i - 1).right, borders?.left);
    const right = isLeaned(i + 1) ? undefined : shared(borders?.right, bordersOf(i + 1).left);
    const top = weight(borders?.top) > 0 ? borders!.top : undefined;
    leans.set(i, {
      ...(shading ? { shading } : {}),
      ...(left ? { left } : {}),
      ...(right ? { right } : {}),
      ...(top ? { top } : {}),
    });
    const own = out[i]!.properties;
    delete own.shading;
    if (top) {
      const { top: _shifted, ...rest } = own.borders ?? {};
      own.borders = rest;
    }
    if (left || shading) {
      setSide(i, 'left', NO_RULE);
      setSide(i - 1, 'right', NO_RULE);
    }
    if (right || shading || isLeaned(i + 1)) {
      setSide(i, 'right', NO_RULE);
      setSide(i + 1, 'left', NO_RULE);
    }
  }
  return { cells: out, leans };
}
