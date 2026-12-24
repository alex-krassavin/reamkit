// Locks a `.xls`, `.doc` or `.ppt` with a password to open, as Office does
// ([MS-OFFCRYPTO] §2.3.5–§2.3.7, [MS-XLS] §2.2.10, [MS-DOC] §2.2.6, [MS-PPT] §2.3.7).
// Its own reading of the specification, with nothing of the opener under test but the
// RC4 cipher; LibreOffice opens the .xls and .doc it makes, in every kind.

import { createHash } from 'node:crypto';

import { buildCfb } from './build-cfb';
import { openCfb } from '@/core/ole/cfb';
import { rc4 } from '@/core/crypto/primitives';

/** The three ciphers, the last with a key of 128 and of 40 bits. */
export type LockKind = 'xor' | 'rc4' | 'cryptoapi' | 'cryptoapi-40';

interface Cipher {
  /** What a reader checks the password by. */
  readonly header: Buffer;
  readonly keyOf: (block: number) => Buffer;
}

const hash = (name: 'md5' | 'sha1', ...parts: ReadonlyArray<Uint8Array>): Buffer => {
  const sum = createHash(name);
  for (const part of parts) sum.update(part);
  return sum.digest();
};

const u16 = (...values: ReadonlyArray<number>): Buffer => {
  const out = Buffer.alloc(values.length * 2);
  values.forEach((value, i) => out.writeUInt16LE(value, i * 2));
  return out;
};

const u32 = (...values: ReadonlyArray<number>): Buffer => {
  const out = Buffer.alloc(values.length * 4);
  values.forEach((value, i) => out.writeUInt32LE(value >>> 0, i * 4));
  return out;
};

const SALT = Buffer.from('c4dc85699113ec1cf1e529060e4900b3', 'hex');
const VERIFIER = Buffer.from('00112233445566778899aabbccddeeff', 'hex');

function cipherOf(kind: Exclude<LockKind, 'xor'>, password: string): Cipher {
  const text = Buffer.from(password, 'utf16le');
  if (kind === 'rc4') {
    const salted = Buffer.concat([hash('md5', text).subarray(0, 5), SALT]);
    const base = hash('md5', ...Array.from({ length: 16 }, () => salted)).subarray(0, 5);
    const keyOf = (block: number): Buffer => hash('md5', base, u32(block));
    const proof = rc4(keyOf(0), Buffer.concat([VERIFIER, hash('md5', VERIFIER)]));
    return { header: Buffer.concat([u16(1, 1), SALT, proof]), keyOf };
  }
  const bits = kind === 'cryptoapi' ? 128 : 40;
  const base = hash('sha1', SALT, text);
  const keyOf = (block: number): Buffer => {
    const key = Buffer.alloc(16);
    hash('sha1', base, u32(block)).copy(key, 0, 0, bits / 8);
    return key;
  };
  const proof = rc4(keyOf(0), Buffer.concat([VERIFIER, hash('sha1', VERIFIER)]));
  const provider = Buffer.from('Microsoft Enhanced Cryptographic Provider v1.0\0', 'utf16le');
  // fCryptoAPI and fDocProps: the properties stay in the clear.
  const about = Buffer.concat([u32(0x0c, 0, 0x6801, 0x8004, bits, 1, 0, 0), provider]);
  return {
    header: Buffer.concat([
      u16(4, 2),
      u32(0x0c, about.length),
      about,
      u32(16),
      SALT,
      proof.subarray(0, 16),
      u32(20),
      proof.subarray(16),
    ]),
    keyOf,
  };
}

function inBlocks(data: Uint8Array, keyOf: Cipher['keyOf'], size: number): Buffer {
  const out: Array<Uint8Array> = [];
  for (let at = 0; at < data.length; at += size) {
    out.push(rc4(keyOf(at / size), data.subarray(at, at + size)));
  }
  return Buffer.concat(out);
}

// §2.3.7.2, the tables as they are printed there.
const PAD = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0, 0xbe, 0x0f, 0, 0xbf, 0x0f, 0];
const INITIAL_CODE = [
  0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9,
  0x280c, 0xa96a, 0x4ec3,
];
const XOR_MATRIX = [
  0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09, 0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7,
  0x9dcf, 0x2bbf, 0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0, 0x0375, 0x06ea, 0x0dd4,
  0x1ba8, 0x3750, 0x6ea0, 0xdd40, 0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5, 0x6f45,
  0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a, 0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc,
  0x5fd9, 0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0, 0xb861, 0x60e3, 0xc1c6, 0x93ad,
  0x377b, 0x6ef6, 0xddec, 0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10, 0xaa51, 0x4483,
  0x8906, 0x022d, 0x045a, 0x08b4, 0x1168, 0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c,
  0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad, 0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373,
  0x06e6, 0x0dcc, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4,
];

interface XorLock {
  readonly key: number;
  readonly verifier: number;
  readonly array: ReadonlyArray<number>;
}

const turnedLeft = (byte: number, by: number): number => ((byte << by) | (byte >> (8 - by))) & 0xff;

function xorLock(password: Uint8Array): XorLock {
  let key = INITIAL_CODE[password.length - 1]!;
  let element = 104;
  for (let at = password.length - 1; at >= 0; at--) {
    for (let bit = 0x40; bit > 0; bit >>= 1) {
      if ((password[at]! & bit) !== 0) key ^= XOR_MATRIX[element]!;
      element--;
    }
  }
  let verifier = 0;
  for (const byte of [password.length, ...password].reverse()) {
    verifier = ((verifier & 0x4000) === 0 ? 0 : 1) | ((verifier * 2) & 0x7fff);
    verifier ^= byte;
  }
  const array = [...password, ...PAD]
    .slice(0, 16)
    .map((byte, i) => turnedLeft(byte ^ (i % 2 === 0 ? key & 0xff : key >> 8), 7));
  return { key, verifier: verifier ^ 0xce4b, array };
}

const streamOf = (file: Uint8Array, name: string): Buffer | undefined => {
  const data = openCfb(file).readStream(name);
  return data && Buffer.from(data);
};

/** A directory entry apart, so that the file has a tree of its streams, as a real one has. */
const TREE = { storages: [{ name: 'Apart', streams: [{ name: 'Nothing', data: u32(0) }] }] };

const FILE_PASS = 0x2f;
const BOUND_SHEET = 0x85;
const EOF = 0x0a;
/** BOF, UsrExcl, FileLock, InterfaceHdr, RRDInfo, RRDHead. */
const CLEAR = [0x809, 0x194, 0x195, 0xe1, 0x196, 0x138];

/**
 * A workbook with a password to open.
 *
 * @param file     The `.xls`.
 * @param password The password; its characters below 256 where the kind is `xor`.
 * @param kind     The cipher.
 * @param options  `isChartStartCiphered`: the BOF of a chart inside a sheet is ciphered
 *   too, as LibreOffice writes it and Excel does not.
 */
export function lockXls(
  file: Uint8Array,
  password: string,
  kind: LockKind,
  options: { readonly isChartStartCiphered?: boolean } = {},
): Uint8Array {
  const plain = streamOf(file, 'Workbook')!;
  const xor = kind === 'xor' ? xorLock(Buffer.from(password, 'latin1')) : undefined;
  const cipher = kind === 'xor' ? undefined : cipherOf(kind, password);
  const pass = xor ? u16(0, xor.key, xor.verifier) : Buffer.concat([u16(1), cipher!.header]);
  const bof = 4 + plain.readUInt16LE(2);
  const clear = Buffer.concat([
    plain.subarray(0, bof),
    u16(FILE_PASS, pass.length),
    pass,
    plain.subarray(bof),
  ]);
  const by = pass.length + 4;
  const whole = cipher && inBlocks(clear, cipher.keyOf, 1024);
  const out = Buffer.from(clear);
  let depth = 1;
  for (let at = bof + by; at + 4 <= clear.length; ) {
    const [type, length] = [clear.readUInt16LE(at), clear.readUInt16LE(at + 2)];
    const [from, end] = [at + 4, at + 4 + length];
    if (type === BOUND_SHEET) out.writeUInt32LE(clear.readUInt32LE(from) + by, from);
    if (type === CLEAR[0]) depth++;
    if (type === EOF) depth--;
    const isChartStart = type === CLEAR[0] && depth === 2 && options.isChartStartCiphered === true;
    if (isChartStart || !CLEAR.includes(type)) {
      for (let i = type === BOUND_SHEET ? from + 4 : from; i < end; i++) {
        out[i] = whole ? whole[i]! : turnedLeft(clear[i]!, 5) ^ xor!.array[(i + length) % 16]!;
      }
    }
    at = end;
  }
  return buildCfb([{ name: 'Workbook', data: out }], TREE);
}

/** The places of the FIB: its flags, its key, and the pairs that point into the table. */
const [FLAGS, KEY, PAIR_COUNT, PAIRS] = [10, 14, 152, 154];

/**
 * A Word document with a password to open.
 *
 * @param file     The `.doc`, of Word 97 or later.
 * @param password The password; its characters below 256 where the kind is `xor`.
 * @param kind     The cipher.
 */
export function lockDoc(file: Uint8Array, password: string, kind: LockKind): Uint8Array {
  const main = streamOf(file, 'WordDocument')!;
  const flags = main.readUInt16LE(FLAGS);
  const name = (flags & 0x0200) === 0 ? '0Table' : '1Table';
  let table = streamOf(file, name)!;
  const data = streamOf(file, 'Data');
  let open: (stream: Uint8Array) => Buffer;
  let header: Buffer = Buffer.alloc(0);
  if (kind === 'xor') {
    const { key, verifier, array } = xorLock(Buffer.from(password, 'latin1'));
    open = (stream) =>
      Buffer.from(
        stream.map((byte, i) =>
          byte === 0 || byte === array[i % 16] ? byte : byte ^ array[i % 16]!,
        ),
      );
    main.writeUInt16LE(flags | 0x8100, FLAGS);
    main.writeUInt32LE(((key << 16) | verifier) >>> 0, KEY);
  } else {
    const cipher = cipherOf(kind, password);
    open = (stream) => inBlocks(stream, cipher.keyOf, 512);
    header = cipher.header;
    main.writeUInt16LE(flags | 0x0100, FLAGS);
    main.writeUInt32LE(header.length, KEY);
    // The header stands before what the table held. (A built document does not say how
    // many pairs it has: Word 97's 93.)
    table = Buffer.concat([header, table]);
    for (let i = 0; i < (main.readUInt16LE(PAIR_COUNT) || 93); i++) {
      const at = PAIRS + i * 8;
      if (main.readUInt32LE(at + 4) > 0) {
        main.writeUInt32LE(main.readUInt32LE(at) + header.length, at);
      }
    }
  }
  const lockedMain = open(main);
  main.copy(lockedMain, 0, 0, 68);
  const lockedTable = open(table);
  header.copy(lockedTable);
  return buildCfb(
    [
      { name: 'WordDocument', data: lockedMain },
      { name, data: lockedTable },
      ...(data ? [{ name: 'Data', data: open(data) }] : []),
    ],
    TREE,
  );
}

/** The fields of a picture's record, each a run of the cipher from its start. */
function pictureFields(data: Buffer): Array<number> {
  const out: Array<number> = [];
  for (let at = 0; at + 8 <= data.length; ) {
    const end = at + 8 + data.readUInt32LE(at + 4);
    const [instance, type] = [data.readUInt16LE(at) >> 4, data.readUInt16LE(at + 2)];
    const isTwice = [0x217, 0x3d5, 0x46b, 0x543, 0x6e1, 0x6e3, 0x6e5, 0x7a9].includes(instance);
    const isMetafile = type >= 0xf01a && type <= 0xf01c;
    const head = [2, 2, 4, 16, ...(isTwice ? [16] : []), isMetafile ? 34 : 1];
    out.push(...head, end - at - head.reduce((a, b) => a + b));
    at = end;
  }
  return out;
}

/**
 * A deck with a password to open: the persist objects ciphered each by the key of its
 * number, and the header of the cipher in one more, named by a new last edit.
 *
 * @param file     The `.ppt`.
 * @param password The password.
 * @param kind     The cipher; PowerPoint has only CryptoAPI's.
 */
export function lockPpt(
  file: Uint8Array,
  password: string,
  kind: 'cryptoapi' | 'cryptoapi-40' = 'cryptoapi',
): Uint8Array {
  const deck = streamOf(file, 'PowerPoint Document')!;
  const user = streamOf(file, 'Current User')!;
  const { header, keyOf } = cipherOf(kind, password);
  // The newest edit first: an object it has hides the ones before it.
  const objects = new Map<number, number>();
  const last = user.readUInt32LE(16);
  for (let edit = last, more = true; more; ) {
    const directory = deck.readUInt32LE(edit + 20);
    const end = directory + 8 + deck.readUInt32LE(directory + 4);
    for (let at = directory + 8; at < end; ) {
      const entry = deck.readUInt32LE(at);
      at += 4;
      for (let i = 0; i < entry >>> 20; i++, at += 4) {
        const id = (entry & 0xfffff) + i;
        if (!objects.has(id)) objects.set(id, deck.readUInt32LE(at));
      }
    }
    edit = deck.readUInt32LE(edit + 16);
    more = edit !== 0;
  }
  const out = Buffer.from(deck);
  for (const [id, at] of objects) {
    const end = at + 8 + deck.readUInt32LE(at + 4);
    out.set(rc4(keyOf(id), deck.subarray(at, end)), at);
  }
  const session = Math.max(...objects.keys()) + 1;
  const crypt = Buffer.concat([u16(0x0f, 0x2f14), u32(header.length), header]);
  const entries = [...objects, [session, deck.length] as const].flatMap(([id, at]) => [
    (id | (1 << 20)) >>> 0,
    at,
  ]);
  const directory = Buffer.concat([u16(0, 0x1772), u32(entries.length * 4), u32(...entries)]);
  const edit = Buffer.concat([
    u16(0, 0x0ff5),
    u32(32),
    deck.subarray(last + 8, last + 16),
    u32(0, deck.length + crypt.length),
    deck.subarray(last + 24, last + 28),
    u32(session + 1),
    deck.subarray(last + 32, last + 36),
    u32(session),
  ]);
  user.writeUInt32LE(0xf3d1c4df, 12);
  user.writeUInt32LE(deck.length + crypt.length + directory.length, 16);
  const pictures = streamOf(file, 'Pictures');
  let at = 0;
  const locked =
    pictures &&
    pictureFields(pictures).map((length) => rc4(keyOf(0), pictures.subarray(at, (at += length))));
  return buildCfb(
    [
      { name: 'PowerPoint Document', data: Buffer.concat([out, crypt, directory, edit]) },
      { name: 'Current User', data: user },
      ...(locked ? [{ name: 'Pictures', data: Buffer.concat(locked) }] : []),
    ],
    TREE,
  );
}
