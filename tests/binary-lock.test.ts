// A `.xls`, `.doc` or `.ppt` with a password to open ([MS-OFFCRYPTO] §2.3.5–§2.3.7):
// each of the three ciphers opens to the very bytes that were locked, and what does not
// open says so by class. The files are locked by fixtures/lock-binary.ts, whose .xls and
// .doc LibreOffice opens to the same text in every kind but the CryptoAPI's 40-bit key.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildCfb } from './fixtures/build-cfb';
import { buildDoc } from './fixtures/build-doc';
import { buildPpt } from './fixtures/build-ppt';
import { buildXls, chartRecords, labelSstRec, numberRec, rec } from './fixtures/build-xls';
import { lockDoc, lockPpt, lockXls } from './fixtures/lock-binary';
import type { LockKind } from './fixtures/lock-binary';
import type { ConvertOptions } from '@/index';
import { openCfb, withStreams } from '@/core/ole/cfb';
import {
  ConversionLossError,
  Ream,
  WrongPasswordError,
  createConverter,
  isEncryptedPackage,
} from '@/index';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const PNG = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);
const PASSWORD = 'Pferd-9';

const lines = (count: number): Array<string> =>
  Array.from({ length: count }, (_, i) => `line ${String(i)} behind a lock`);

/** Two sheets, the second more than one block of the cipher long, with a chart inside. */
const XLS = buildXls({
  sst: lines(120),
  sheets: [
    { name: 'First', records: [labelSstRec(0, 0, 0), numberRec(0, 1, 7)] },
    {
      name: 'Second',
      records: [
        ...Array.from({ length: 120 }, (_, i) => labelSstRec(i, 0, i)),
        ...Array.from({ length: 120 }, (_, i) => numberRec(i, 1, i / 7)),
      ],
    },
  ],
});
const DOC = buildDoc([
  { text: `${lines(60).join('\r')}\r`, compressed: false },
  { text: `${lines(60).join('\r')}\r`, compressed: true },
]);
const PPT = buildPpt([{ text: 'behind a lock' }, { text: 'the second', imageRef: 1 }], {
  images: [PNG],
});

const KINDS: ReadonlyArray<LockKind> = ['xor', 'rc4', 'cryptoapi', 'cryptoapi-40'];

/** What a reader makes of a file: its tree, whose pictures are named by their bytes, and its losses. */
function reading(file: Uint8Array, password?: string): unknown {
  const doc = Ream.parse(file, password === undefined ? {} : { password });
  return [doc.sheet?.sheets ?? doc.flow.body, doc.flow.resources.ids(), doc.losses];
}

function thrown(act: () => unknown): Error {
  try {
    act();
  } catch (error) {
    return error as Error;
  }
  throw new Error('nothing was thrown');
}

const { convert } = createConverter();

describe('a .xls with a password to open', () => {
  it.each(KINDS)('opens to the workbook that was locked: %s', (kind) => {
    const locked = lockXls(XLS, PASSWORD, kind);
    expect(isEncryptedPackage(locked)).toBe(true);
    expect(reading(locked, PASSWORD)).toEqual(reading(XLS));
  });

  it('opens where the start of a chart in a sheet is ciphered too, as LibreOffice does it', () => {
    const chart = chartRecords({ values: { r0: 0, r1: 1, c0: 0, c1: 0 } });
    const file = buildXls({
      sheets: [{ name: 'S', records: [numberRec(0, 0, 1), numberRec(1, 0, 2), ...chart] }],
    });
    for (const kind of KINDS) {
      const locked = lockXls(file, PASSWORD, kind, { isChartStartCiphered: true });
      expect(reading(locked, PASSWORD)).toEqual(reading(file));
    }
  });

  it('is opened by its password alone, whatever letters it has', () => {
    for (const password of ['Süß', 'пароль', 'a', 'more than fifteen letters']) {
      for (const kind of KINDS) {
        // The XOR lock knows fifteen letters, and one byte of each.
        const locked = lockXls(XLS, kind === 'xor' ? password.slice(0, 15) : password, kind);
        expect(reading(locked, password)).toEqual(reading(XLS));
      }
    }
  });

  it('opens an XOR lock whose letters were bytes of a code page', () => {
    // «пароль» in Windows-1251, as a program of that day wrote it.
    const bytes = String.fromCharCode(0xef, 0xe0, 0xf0, 0xee, 0xeb, 0xfc);
    expect(reading(lockXls(XLS, bytes, 'xor'), 'пароль')).toEqual(reading(XLS));
  });
});

describe('a .doc with a password to open', () => {
  it.each(KINDS)('opens to the document that was locked: %s', (kind) => {
    const locked = lockDoc(DOC, PASSWORD, kind);
    expect(isEncryptedPackage(locked)).toBe(true);
    expect(reading(locked, PASSWORD)).toEqual(reading(DOC));
  });
});

describe('a .ppt with a password to open', () => {
  it.each(['cryptoapi', 'cryptoapi-40'] as const)(
    'opens to the deck that was locked, with its pictures: %s',
    (kind) => {
      const locked = lockPpt(PPT, PASSWORD, kind);
      expect(isEncryptedPackage(locked)).toBe(true);
      expect(Ream.parse(PPT).flow.resources.size).toBeGreaterThan(0);
      expect(reading(locked, PASSWORD)).toEqual(reading(PPT));
    },
  );
});

const LOCKED: ReadonlyArray<readonly [string, Uint8Array, Uint8Array]> = [
  ...KINDS.map((kind) => [`.xls ${kind}`, XLS, lockXls(XLS, PASSWORD, kind)] as const),
  ...KINDS.map((kind) => [`.doc ${kind}`, DOC, lockDoc(DOC, PASSWORD, kind)] as const),
  ['.ppt cryptoapi', PPT, lockPpt(PPT, PASSWORD)],
];

describe('a locked .xls, .doc or .ppt that is not opened', () => {
  it.each(LOCKED)('%s: another password is refused, and is in no word of it', (_, __, locked) => {
    for (const wrong of ['pferd-9', 'Pferd-8', 'пароль', 'x'.repeat(300)]) {
      const error = thrown(() => Ream.parse(locked, { password: wrong }));
      expect(error).toBeInstanceOf(WrongPasswordError);
      expect(error.message).toBe('Wrong password for this document');
    }
  });

  it.each(LOCKED)('%s: without a password it says which option takes one', (_, __, locked) => {
    for (const none of [{}, { password: '' }]) {
      const error = thrown(() => Ream.parse(locked, none));
      expect(error).toBeInstanceOf(WrongPasswordError);
      expect(error.message).toMatch(/needs a password to open — pass it as `password`/);
    }
  });

  it('a cipher nobody has described is an error of another kind', () => {
    const doc = lockDoc(DOC, PASSWORD, 'rc4');
    const table = openCfb(doc).hasStream('1Table') ? '1Table' : '0Table';
    const header = openCfb(doc).readStream(table)!.slice();
    header[0] = 9;
    const error = thrown(() =>
      Ream.parse(withStreams(doc, new Map([[table, header]])), { password: PASSWORD }),
    );
    expect(error).not.toBeInstanceOf(WrongPasswordError);
    expect(error.message).toBe('Unsupported Office encryption (version 9.1)');
  });

  it('a lock cut short is damage, not a wrong password', () => {
    const bof = rec(0x0809, Uint8Array.of(0, 6, 5, 0, ...new Uint8Array(12)));
    const file = buildCfb([
      {
        name: 'Workbook',
        data: Buffer.concat([bof, rec(0x002f, Uint8Array.of(1, 0, 2)), rec(0x000a, PNG)]),
      },
    ]);
    const error = thrown(() => Ream.parse(file, { password: PASSWORD }));
    expect(error).not.toBeInstanceOf(WrongPasswordError);
    expect(error.message).toBe('The encryption of this file is damaged');
  });
});

describe('what the program locks with a password of its own', () => {
  const EXCEL = 'VelvetSweatshop';
  const POWERPOINT = '/01Hannes Ruescher/01';

  it('opens without one: Excel’s workbooks and PowerPoint’s decks', () => {
    for (const kind of KINDS) {
      expect(reading(lockXls(XLS, EXCEL, kind))).toEqual(reading(XLS));
    }
    expect(reading(lockPpt(PPT, POWERPOINT))).toEqual(reading(PPT));
  });

  it('opens with another password too, tried after the caller’s, and had no lock', async () => {
    const files = [
      [lockXls(XLS, EXCEL, 'rc4'), XLS],
      [lockPpt(PPT, POWERPOINT), PPT],
    ] as const;
    for (const [locked, plain] of files) {
      expect(reading(locked, PASSWORD)).toEqual(reading(plain));
      const { losses } = await convert(locked, { to: 'docx', password: PASSWORD });
      expect(losses).toEqual((await convert(plain, { to: 'docx' })).losses);
    }
  });

  it('and only that: neither is tried on another format', () => {
    const others = [
      lockDoc(DOC, EXCEL, 'rc4'),
      lockDoc(DOC, POWERPOINT, 'rc4'),
      lockXls(XLS, POWERPOINT, 'rc4'),
      lockPpt(PPT, EXCEL),
    ];
    for (const locked of others) {
      expect(() => Ream.parse(locked)).toThrow(WrongPasswordError);
      expect(() => Ream.parse(locked, { password: PASSWORD })).toThrow(/^Wrong password/);
    }
  });
});

describe('the converter and a locked .xls, .doc or .ppt', () => {
  // A lock is the file's: a page has none to lack.
  const UNLOCKED = {
    severity: 'dropped',
    feature: 'encryption',
    detail: 'the source needs a password to open; the written file does not',
  };
  const opened = LOCKED.filter(([name]) => name.endsWith(' cryptoapi'));

  it.each(opened)('%s: comes out as the plain file does', async (_, plain, locked) => {
    for (const to of ['pdf', 'html', 'md', 'docx'] as const) {
      const options: ConvertOptions = { to, fonts: FONTS };
      const [a, b] = [
        await convert(plain, options),
        await convert(locked, { ...options, password: PASSWORD }),
      ];
      expect(Buffer.from(b.bytes).equals(Buffer.from(a.bytes))).toBe(true);
      expect(b.losses).toEqual([...a.losses, ...(to === 'docx' ? [UNLOCKED] : [])]);
      expect(JSON.stringify(b.losses)).not.toContain(PASSWORD);
    }
  });

  it('tells that the .xlsx of a locked .xls has no lock, but not of Excel’s own', async () => {
    const { losses } = await convert(lockXls(XLS, PASSWORD, 'rc4'), {
      to: 'xlsx',
      password: PASSWORD,
    });
    expect(losses).toContainEqual(UNLOCKED);
    const own = await convert(lockXls(XLS, 'VelvetSweatshop', 'rc4'), { to: 'xlsx' });
    expect(own.losses).not.toContainEqual(UNLOCKED);
    await expect(
      convert(lockDoc(DOC, PASSWORD, 'rc4'), { to: 'docx', password: PASSWORD, strict: true }),
    ).rejects.toThrow(ConversionLossError);
  });

  it('leaves a file without a lock as it is, with a password or not', () => {
    for (const file of [XLS, DOC, PPT]) {
      expect(isEncryptedPackage(file)).toBe(false);
      expect(reading(file, PASSWORD)).toEqual(reading(file));
    }
  });
});
