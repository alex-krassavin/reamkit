// An `.xls` with a password to open ([MS-XLS] §2.4.117 FilePass): the heads of its
// records are in the clear and their data is not. Read as if it were, the kinds of
// its sheets were noise too, and it was refused for having no worksheets.

import { describe, expect, it } from 'vitest';

import { buildCfb } from './fixtures/build-cfb';
import { buildWorkbookStream, labelSstRec, numberRec, rec } from './fixtures/build-xls';
import { rc4 } from '@/core/crypto/primitives';
import { Ream, createConverter } from '@/index';

const BOF = 0x0809;
const BOUNDSHEET = 0x0085;

/** A workbook as Excel 97 locks one: RC4 over each record's data, but for a few. */
function lockedXls(): Uint8Array {
  const plain = buildWorkbookStream({
    sst: ['secret'],
    sheets: [{ name: 'Sheet1', records: [labelSstRec(0, 0, 0), numberRec(0, 1, 7)] }],
  });
  const view = new DataView(plain.buffer);
  // The first record is the BOF of the globals; the FilePass comes after it.
  const bof = 4 + view.getUint16(2, true);
  const filePass = rec(0x002f, Uint8Array.of(1, 0, 1, 0, 1, 0, ...new Uint8Array(48)));
  const out = new Uint8Array(plain.length + filePass.length);
  out.set(plain.subarray(0, bof));
  out.set(filePass, bof);
  const key = Uint8Array.of(9, 8, 7, 6, 5);
  for (let at = bof; at < plain.length; ) {
    const type = view.getUint16(at, true);
    const end = at + 4 + view.getUint16(at + 2, true);
    const to = at + filePass.length;
    out.set(plain.subarray(at, at + 4), to);
    // A sheet's place in the stream stays readable (§2.2.10), as does a BOF.
    const clear = type === BOF ? end - at - 4 : type === BOUNDSHEET ? 4 : 0;
    const data = plain.subarray(at + 4, end);
    out.set(rc4(key, data), to + 4);
    out.set(data.subarray(0, clear), to + 4);
    if (type === BOUNDSHEET) {
      new DataView(out.buffer).setUint32(
        to + 4,
        view.getUint32(at + 4, true) + filePass.length,
        true,
      );
    }
    at = end;
  }
  return buildCfb([{ name: 'Workbook', data: out }]);
}

describe('an .xls with a password to open', () => {
  it('is refused for that, whatever password is given', async () => {
    expect(() => Ream.parse(lockedXls())).toThrow(/^\.xls: locked with a password/);
    const { convert } = createConverter();
    await expect(convert(lockedXls(), { to: 'html', password: 'secret' })).rejects.toThrow(
      /^\.xls: locked with a password/,
    );
  });
});
