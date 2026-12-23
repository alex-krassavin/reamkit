// An Office package behind a password (MS-OFFCRYPTO §2.3.4.10, the agile scheme of
// Office 2010 and later), made with Node's own ciphers so that the reader is not
// tested against itself. The rounds of the password's hash are a parameter of the
// file: Office writes 100 000, a test does with a few.

import { createCipheriv, createHash, createHmac } from 'node:crypto';

import { buildCfb } from './build-cfb';

const SEGMENT = 4096;

function bytes(...parts: ReadonlyArray<Uint8Array | ReadonlyArray<number>>): Uint8Array {
  return Uint8Array.from(parts.flatMap((part) => [...part]));
}

function u32(value: number): Uint8Array {
  const out = new Uint8Array(4);
  new DataView(out.buffer).setUint32(0, value, true);
  return out;
}

function sha512(...parts: ReadonlyArray<Uint8Array | ReadonlyArray<number>>): Uint8Array {
  return createHash('sha512')
    .update(bytes(...parts))
    .digest();
}

function encrypt(key: Uint8Array, iv: Uint8Array, data: Uint8Array): Uint8Array {
  const cipher = createCipheriv('aes-256-cbc', key, iv.subarray(0, 16)).setAutoPadding(false);
  const padded = new Uint8Array(Math.ceil(data.length / 16) * 16);
  padded.set(data);
  return bytes(cipher.update(padded), cipher.final());
}

const base64 = (data: Uint8Array): string => Buffer.from(data).toString('base64');
const filled = (length: number, from: number): Uint8Array =>
  Uint8Array.from({ length }, (_, i) => (from + i * 7) % 256);

/**
 * Lock a package with a password.
 *
 * @param zip      The plain `.docx`, `.xlsx` or `.pptx`.
 * @param password What opens it.
 * @param rounds   How often the password is hashed (`spinCount`).
 * @returns The compound file Office would write.
 */
export function encryptPackage(zip: Uint8Array, password: string, rounds = 8): Uint8Array {
  const salt = filled(16, 3);
  const keySalt = filled(16, 101);
  const key = filled(32, 57);

  const stream: Array<Uint8Array> = [u32(zip.length), u32(0)];
  for (let i = 0; i * SEGMENT < zip.length; i++) {
    const iv = sha512(salt, u32(i));
    stream.push(encrypt(key, iv, zip.subarray(i * SEGMENT, (i + 1) * SEGMENT)));
  }
  const locked = bytes(...stream);

  let hash = sha512(keySalt, new Uint8Array(Buffer.from(password, 'utf16le')));
  for (let i = 0; i < rounds; i++) hash = sha512(u32(i), hash);
  const underPassword = (block: ReadonlyArray<number>, data: Uint8Array): string =>
    base64(encrypt(sha512(hash, block).subarray(0, 32), keySalt, data));
  const underKey = (block: ReadonlyArray<number>, data: Uint8Array): string =>
    base64(encrypt(key, sha512(salt, block), data));

  const verifier = filled(16, 11);
  const hmacKey = filled(64, 29);
  const hmac = createHmac('sha512', hmacKey).update(locked).digest();
  const cipher =
    'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" ' +
    'cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const office = 'http://schemas.microsoft.com/office/2006';
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    `<encryption xmlns="${office}/encryption" ` +
    `xmlns:p="${office}/keyEncryptor/password">` +
    `<keyData ${cipher} saltValue="${base64(salt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${underKey([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6], hmacKey)}" ` +
    `encryptedHmacValue="${underKey([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33], hmac)}"/>` +
    `<keyEncryptors><keyEncryptor uri="${office}/keyEncryptor/password">` +
    `<p:encryptedKey spinCount="${rounds}" ${cipher} saltValue="${base64(keySalt)}" ` +
    `encryptedVerifierHashInput="${underPassword([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79], verifier)}" ` +
    `encryptedVerifierHashValue="${underPassword([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e], sha512(verifier))}" ` +
    `encryptedKeyValue="${underPassword([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6], key)}"/>` +
    '</keyEncryptor></keyEncryptors></encryption>';
  return buildCfb(
    [
      // Version 4.4, and the 0x40 that says the rest is XML.
      {
        name: 'EncryptionInfo',
        data: bytes([4, 0, 4, 0, 0x40, 0, 0, 0], new TextEncoder().encode(xml)),
      },
      { name: 'EncryptedPackage', data: locked },
    ],
    // §2.2.4: which transform it went through. No reader needs it to be told that.
    { storages: [{ name: String.fromCharCode(6) + 'DataSpaces', streams: [] }] },
  );
}
