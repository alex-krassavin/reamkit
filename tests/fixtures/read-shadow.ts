// Reads the picture of a soft shadow back out of a PDF.

import { unzlibSync } from 'fflate';

/** A shadow as the PDF has it: how dark each of its points is, and where it stands. */
export interface SoftShadow {
  readonly columns: number;
  readonly rows: number;
  /** 0…255, the rows from the top. */
  readonly values: Uint8Array;
  /** Its box in points, `y` that of its foot. */
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** The first shadow of a PDF, which has to be a picture. */
export function softShadow(pdf: Uint8Array): SoftShadow {
  const s = Buffer.from(pdf).toString('latin1');
  const objectOf = (id: string | undefined): number =>
    s.search(new RegExp(`\\b${id ?? 'x'} 0 obj\\s`));
  const picture = objectOf(/\/Shd0 (\d+) 0 R/.exec(s)?.[1]);
  const mask = objectOf(/\/SMask (\d+) 0 R/.exec(s.slice(picture))?.[1]);
  const placed = /^([\d.]+) 0 0 ([\d.]+) ([-\d.]+) ([-\d.]+) cm\n\/Shd0 Do$/m.exec(s);
  if (picture < 0 || mask < 0 || !placed) throw new Error('no soft shadow');
  const head = s.slice(mask, s.indexOf('stream', mask));
  const entry = (key: string): number => Number(new RegExp(`/${key} (\\d+)`).exec(head)?.[1]);
  const start = s.indexOf('\n', s.indexOf('stream', mask)) + 1;
  const values = unzlibSync(pdf.slice(start, start + entry('Length')));
  const [width, height, x, y] = placed.slice(1).map(Number) as [number, number, number, number];
  return { columns: entry('Width'), rows: entry('Height'), values, x, y, width, height };
}
