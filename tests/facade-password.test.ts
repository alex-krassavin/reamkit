// A protected source through `createConverter`: the password opens it for every
// target, a wrong one and a missing one are refused by class and by words, and
// what comes back never holds the password. The packages are locked by
// fixtures/encrypt-package.ts, which LibreOffice opens as well; the PDF is one of ours.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { encryptPackage } from './fixtures/encrypt-package';
import type { ConvertOptions } from '@/index';

import { ConversionLossError, Ream, WrongPasswordError, createConverter } from '@/index';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
const PASSWORD = 'Süß-Pferd-9';

const DOCX = buildDocxFromBody('<w:p><w:r><w:t>behind a lock</w:t></w:r></w:p>');
const XLSX = buildXlsx([['behind a lock', 7]]);
const PPTX = buildPptx(['']);

const { convert } = createConverter();
const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

async function failure(bytes: Uint8Array, options: ConvertOptions): Promise<unknown> {
  return convert(bytes, options).then(
    () => undefined,
    (error: unknown) => error,
  );
}

describe('createConverter opens a protected Office package', () => {
  const docx = encryptPackage(DOCX, PASSWORD);
  const xlsx = encryptPackage(XLSX, PASSWORD);

  // A lock is the file's: a page has none to lack.
  const UNLOCKED = {
    severity: 'dropped',
    feature: 'encryption',
    detail: 'the source needs a password to open; the written file does not',
  };

  it.each(['html', 'md', 'docx', 'svg', 'pdf'] as const)(
    'for %s, to what the plain document gives',
    async (to) => {
      const plain = await convert(DOCX, { to, fonts: FONTS });
      const opened = await convert(docx, { to, fonts: FONTS, password: PASSWORD });
      expect(Buffer.from(opened.bytes).equals(Buffer.from(plain.bytes))).toBe(true);
      expect(opened.losses).toEqual([...plain.losses, ...(to === 'docx' ? [UNLOCKED] : [])]);
    },
  );

  it('tells that a written workbook is no longer locked, and refuses it under strict', async () => {
    const { losses } = await convert(xlsx, { to: 'xlsx', password: PASSWORD });
    expect(losses).toEqual([UNLOCKED]);
    const again = await Ream.parse(xlsx, { password: PASSWORD }).convertWithReport('xlsx');
    expect(again.losses).toEqual([UNLOCKED]);
    expect(await failure(xlsx, { to: 'xlsx', password: PASSWORD, strict: true })).toBeInstanceOf(
      ConversionLossError,
    );
    // Excel's own keeps nobody out, and is given by nobody.
    const own = encryptPackage(XLSX, 'VelvetSweatshop');
    expect((await convert(own, { to: 'xlsx' })).losses).toEqual([]);
  });

  it('for xlsx, and a deck as well', async () => {
    const plain = await convert(XLSX, { to: 'xlsx' });
    const opened = await convert(xlsx, { to: 'xlsx', password: PASSWORD });
    expect(Buffer.from(opened.bytes).equals(Buffer.from(plain.bytes))).toBe(true);
    const deck = encryptPackage(PPTX, PASSWORD);
    expect(text((await convert(deck, { to: 'html', password: PASSWORD })).bytes)).toContain('<');
  });

  it('refuses a wrong password, and says what to do about a missing one', async () => {
    for (const to of ['html', 'xlsx', 'pdf'] as const) {
      const wrong = await failure(xlsx, { to, password: 'Suess-Pferd-9' });
      expect(wrong).toBeInstanceOf(WrongPasswordError);
      expect((wrong as Error).message).toBe('Wrong password for this document');
      for (const none of [{}, { password: '' }]) {
        const missing = await failure(xlsx, { to, ...none });
        expect(missing).toBeInstanceOf(WrongPasswordError);
        expect((missing as Error).message).toMatch(/needs a password to open .*`password`/);
      }
    }
  });

  it('opens a workbook locked with the password Excel tries by itself, unasked', async () => {
    const own = encryptPackage(XLSX, 'VelvetSweatshop');
    expect(text((await convert(own, { to: 'md' })).bytes)).toContain('behind a lock');
    expect(Ream.parse(own).format).toBe('xlsx');
  });

  it('…and after the caller’s, which such a workbook does not have', async () => {
    const own = encryptPackage(XLSX, 'VelvetSweatshop');
    const { bytes, losses } = await convert(own, { to: 'xlsx', password: PASSWORD });
    const plain = await convert(XLSX, { to: 'xlsx' });
    expect(Buffer.from(bytes).equals(Buffer.from(plain.bytes))).toBe(true);
    expect(losses).toEqual(plain.losses);
    expect(Ream.parse(own, { password: PASSWORD }).losses).toEqual(plain.losses);
  });
});

describe('createConverter opens a protected PDF', () => {
  const locked = Ream.parse(DOCX).convert('pdf', {
    fonts: FONTS,
    encrypt: { userPassword: PASSWORD, ownerPassword: 'der-Besitzer' },
  });

  it.each([
    ['its user, to Markdown', PASSWORD, 'md'],
    ['its owner, to HTML', 'der-Besitzer', 'html'],
    ['its user, to SVG', PASSWORD, 'svg'],
  ] as const)('with the password of %s', async (_, password, to) => {
    const { bytes } = await convert(await locked, { to, fonts: FONTS, password });
    expect(text(bytes)).toContain(to === 'svg' ? '<svg' : 'behind a lock');
  });

  it('refuses a wrong password', async () => {
    expect(await failure(await locked, { to: 'md', password: 'nobody' })).toBeInstanceOf(
      WrongPasswordError,
    );
  });

  it('says what to do about a missing one', async () => {
    const missing = await failure(await locked, { to: 'md' });
    expect(missing).toBeInstanceOf(WrongPasswordError);
    expect((missing as Error).message).toMatch(/needs a password to open/);
  });
});

describe('a password stays with the caller', () => {
  it('and is in no output, no loss and no error', async () => {
    const xlsx = encryptPackage(XLSX, PASSWORD);
    for (const to of ['svg', 'html'] as const) {
      const { bytes, losses } = await convert(xlsx, { to, fonts: FONTS, password: PASSWORD });
      expect(Buffer.from(bytes).includes(PASSWORD)).toBe(false);
      expect(JSON.stringify(losses)).not.toContain(PASSWORD);
    }
    const wrong = (await failure(xlsx, { to: 'html', password: 'nobody-knows' })) as Error;
    expect(`${wrong.message}${wrong.stack}`).not.toContain('nobody-knows');
  });
});
