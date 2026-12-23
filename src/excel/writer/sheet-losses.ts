// What lies over the cells of a sheet and does not go into a written `.xlsx`,
// each by its name.

import type { Loss } from '@/core/ir';
import type { Sheet } from '@/core/ir/sheet';

import { FEATURES } from '@/core/ir';
import { parseAreaRef } from '@/excel/defined-name-ref';

/**
 * What of a sheet a written workbook lacks.
 *
 * @param sheet The sheet.
 * @returns A loss for its notes, its shapes, its controls and what is embedded in it, where it has any.
 */
export function leftOfSheet(sheet: Sheet): ReadonlyArray<Loss> {
  const { name, grid, comments = [], shapes, formControls, activeXControls } = sheet;
  const nowhere = comments.filter(({ ref }) => !parseAreaRef(ref)).length;
  const controls = (formControls?.length ?? 0) + (activeXControls?.length ?? 0);
  const objects = (grid.oleObjects ?? []).filter(({ progId }) => !/^Forms\./i.test(progId ?? ''));
  const where = `sheet "${name}"`;
  const left = [
    [nowhere, 'note(s) that name no cell', FEATURES.comments] as const,
    [shapes?.length ?? 0, 'shape(s)', FEATURES.shapes] as const,
    [controls, 'control(s)', FEATURES.shapes] as const,
  ]
    .filter(([count]) => count > 0)
    .map(([count, what, feature]): Loss => {
      return { severity: 'dropped', feature, detail: `${count} ${what} are not written`, where };
    });
  if (objects.length === 0) return left;
  const detail = `${objects.length} embedded object(s) are not written, only the pictures of them`;
  return [...left, { severity: 'dropped', feature: FEATURES.unread, detail, where }];
}
