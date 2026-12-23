// Windows metafiles of a few records ([MS-WMF] §2.3), 100 by 100 units.

/** 16-bit numbers as the file has them. */
export const u16 = (...values: ReadonlyArray<number>): Array<number> =>
  values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]);
/** A 32-bit number as the file has it. */
export const u32 = (v: number): Array<number> => u16(v & 0xffff, v >>> 16);

/** One record: its function and its parameters. */
export const meta = (fn: number, params: ReadonlyArray<number> = []): Array<number> => [
  ...u32(3 + params.length / 2),
  ...u16(fn),
  ...params,
];

/** A placeable WMF of 100 by 100 with these records. */
export const buildWmf = (...records: ReadonlyArray<ReadonlyArray<number>>): Uint8Array =>
  Uint8Array.from([
    ...u32(0x9ac6cdd7),
    ...u16(0, 0, 0, 100, 100, 100),
    ...u32(0),
    ...u16(0),
    ...u16(1, 9, 0x0300, 0, 0, 0, 0, 0, 0),
    ...meta(0x020b, u16(0, 0)),
    ...meta(0x020c, u16(100, 100)),
    ...records.flat(),
    ...meta(0),
  ]);
