// The face a page is laid out in where a test names no other, so that nothing is downloaded.

import { readFileSync } from 'node:fs';

/** Arimo, regular, as the `fonts` of a conversion. */
export const ARIMO = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Arimo-Regular.ttf')),
};
