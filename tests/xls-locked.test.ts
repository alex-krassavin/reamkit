// An `.xls` with a password to open ([MS-XLS] §2.4.117 FilePass), handed to the reader
// itself, which takes no password: the heads of its records are in the clear and their
// data is not. Read as if it were, the kinds of its sheets were noise too, and it was
// refused for having no worksheets. What opens one is tested in binary-lock.test.ts.

import { describe, expect, it } from 'vitest';

import { buildXls, labelSstRec, numberRec } from './fixtures/build-xls';
import { lockXls } from './fixtures/lock-binary';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';

describe('an .xls with a password to open', () => {
  it('is refused by the reader, which says what takes the password', () => {
    const plain = buildXls({
      sst: ['secret'],
      sheets: [{ name: 'Sheet1', records: [labelSstRec(0, 0, 0), numberRec(0, 1, 7)] }],
    });
    for (const kind of ['xor', 'rc4', 'cryptoapi'] as const) {
      expect(() => readXlsToSheetDoc(lockXls(plain, 'secret', kind))).toThrow(
        /^\.xls: locked with a password — open it with `Ream\.parse`/,
      );
    }
  });
});
