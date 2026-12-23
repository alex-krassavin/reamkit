// What an Office file written from a locked one lacks.

import type { Loss } from '@/core/ir';
import { FEATURES } from '@/core/ir';
import { isLocked } from '@/core/crypto/offcrypto';

/**
 * The loss of an Office file that is written from one with a password: it opens without.
 *
 * @param bytes    The file that is read.
 * @param password The password the caller gave.
 * @returns The loss; none for a file nobody was kept from reading.
 */
export function lockLosses(bytes: Uint8Array, password: string | undefined): ReadonlyArray<Loss> {
  if (!isLocked(bytes, password)) return [];
  return [
    {
      severity: 'dropped',
      feature: FEATURES.encryption,
      detail: 'the source needs a password to open; the written file does not',
    },
  ];
}
