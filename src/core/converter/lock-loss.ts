// What an Office file written from a locked one lacks.

import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';

/**
 * The loss of an Office file that is written from one with a password: it opens without.
 *
 * @param wasLocked Whether a password somebody chose opened the file that is read.
 * @returns The loss; none for a file nobody was kept from reading.
 */
export function lockLosses(wasLocked: boolean): ReadonlyArray<Loss> {
  if (!wasLocked) return [];
  return [
    {
      severity: 'dropped',
      feature: FEATURES.encryption,
      detail: 'the source needs a password to open; the written file does not',
    },
  ];
}
