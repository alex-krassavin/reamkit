// Formulas in the text of a drawing: found by every reader of one, drawn by none.

import type { Loss } from '@/core/ir';
import type { PoNode } from '@/core/po-helpers';
import { FEATURES } from '@/core/ir';
import { poChildren, poIs } from '@/core/po-helpers';

/**
 * The loss of the formulas in a drawing's text: `a14:m` ([MS-ODRAWXML]) stands
 * among the runs of a paragraph, and no reader of ours takes it for one. A part
 * read with its alternate content resolved holds only those no picture stands in
 * for: PowerPoint and Excel write one as the fallback of a shape with a formula.
 *
 * @param drawing The drawing's tree.
 * @param where   Where it stands, for the report.
 * @returns One loss for them all; none where there is none.
 */
export function formulaLosses(drawing: PoNode, where?: string): ReadonlyArray<Loss> {
  const count = countOf(drawing, 'a14:m');
  if (count === 0) return [];
  return [
    {
      severity: 'dropped',
      feature: FEATURES.math,
      detail: `${count} formula(s) in the text of a drawing left out`,
      ...(where ? { where } : {}),
    },
  ];
}

function countOf(node: PoNode, tag: string): number {
  return poChildren(node).reduce((n, c) => n + (poIs(c, tag) ? 1 : countOf(c, tag)), 0);
}
