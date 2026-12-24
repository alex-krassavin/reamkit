// MS-OFFCRYPTO §2.3.5–§2.3.7 — open a password-protected .xls, .doc or .ppt.
//
// The old binary formats are locked in place: the compound file, its streams and their
// lengths are what they were, and stretches of some streams are ciphertext. Three
// ciphers are in the wild:
//
//   * XOR (§2.3.7) — a 16-byte array spun out of the password. Office 95 and what
//     wrote files for it.
//   * RC4 (§2.3.6) — a 40-bit key, a new one for every block. Office 97 and 2000,
//     and LibreOffice's own export.
//   * RC4 by CryptoAPI (§2.3.5) — a key of up to 128 bits. Office 2002 and later.
//
// Which stretches, and how the blocks are counted, is each format's own affair
// ([MS-XLS] §2.2.10, [MS-DOC] §2.2.6, [MS-PPT] §2.3.7). What comes out is the same file
// unlocked, which the ordinary readers open. Decryption only.

import type { Cfb } from '@/core/ole/cfb';
import { md5, rc4, sha1 } from '@/core/crypto/primitives';
import { WrongPasswordError } from '@/core/crypto/password-error';
import { isCfb, openCfb, withStreams } from '@/core/ole/cfb';

/** The streams of a file, unlocked, by their names. */
type Streams = ReadonlyMap<string, Uint8Array>;

/** What keeps a file shut. */
interface Lock {
  /** Its streams, readable; throws {@link WrongPasswordError} for another's password. */
  readonly open: (password: string) => Streams;
  /**
   * The password its program locks a file with that nobody was to be kept from
   * reading, and tries by itself before it asks.
   */
  readonly ownPassword?: string;
}

/** The key of a block. */
type KeyOf = (block: number) => Uint8Array;

const viewOf = (bytes: Uint8Array): DataView =>
  new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

function joined(...parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

const isSame = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.every((byte, i) => byte === b[i]);

function u32Bytes(value: number): Uint8Array {
  const out = new Uint8Array(4);
  viewOf(out).setUint32(0, value, true);
  return out;
}

function utf16(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) viewOf(out).setUint16(i * 2, text.charCodeAt(i), true);
  return out;
}

/**
 * Whether bytes are a .xls, .doc or .ppt that asks for a password to open.
 *
 * @param bytes The file.
 */
export function isLockedBinary(bytes: Uint8Array): boolean {
  return lockOf(bytes) !== undefined;
}

/** Excel's own password, for a workbook that is only protected from changes (§2.4.2.2). */
export const EXCEL_OWN_PASSWORD = 'VelvetSweatshop';

/** PowerPoint's, for a deck with a password to modify and none to open (§2.4.2.3). */
export const POWERPOINT_OWN_PASSWORD = '/01Hannes Ruescher/01';

/** The error of a file that asks for a password and got none. */
export const needsPassword = (): WrongPasswordError =>
  new WrongPasswordError('This Office document needs a password to open — pass it as `password`');

/**
 * A .xls, .doc or .ppt with its lock taken off.
 *
 * @param bytes    The file.
 * @param password The password to open it with, if the caller has one.
 * @returns The same file with its streams readable; the bytes themselves where it has no lock.
 * @throws WrongPasswordError when the password is not the file's, or none was given
 *   where one is needed, and Error when it is locked in a way this reader does not know.
 */
export function unlockBinary(bytes: Uint8Array, password = ''): Uint8Array {
  const lock = lockOf(bytes);
  if (!lock) return bytes;
  const key = password === '' ? lock.ownPassword : password;
  if (key === undefined) throw needsPassword();
  try {
    return withStreams(bytes, lock.open(key));
  } catch (error) {
    if (error instanceof WrongPasswordError && password === '') throw needsPassword();
    if (error instanceof RangeError) throw new Error('The encryption of this file is damaged');
    throw error;
  }
}

function lockOf(bytes: Uint8Array): Lock | undefined {
  if (!isCfb(bytes)) return undefined;
  try {
    const cfb = openCfb(bytes);
    return workbookLock(cfb) ?? documentLock(cfb) ?? deckLock(cfb);
  } catch {
    // A file too broken to be looked at is for its reader to refuse.
    return undefined;
  }
}

// ——— the ciphers ————————————————————————————————————————————————————————

/**
 * The keys of an RC4 lock, once the password has opened its verifier.
 *
 * @param header The encryption header: §2.3.6.1 for version 1.1, §2.3.5.1 for the later ones.
 */
function rc4Keys(header: Uint8Array, password: string): KeyOf {
  const view = viewOf(header);
  const [major, minor] = [view.getUint16(0, true), view.getUint16(2, true)];
  if (major === 1 && minor === 1) return plainKeys(header, password);
  if (major >= 2 && major <= 4 && minor === 2) return cryptoApiKeys(header, password);
  throw new Error(`Unsupported Office encryption (version ${String(major)}.${String(minor)})`);
}

// §2.3.6.2 — MD5 all the way, five bytes of it at a time.
function plainKeys(header: Uint8Array, password: string): KeyOf {
  const salted = joined(md5(utf16(password)).subarray(0, 5), header.subarray(4, 20));
  const base = md5(joined(...Array.from({ length: 16 }, () => salted))).subarray(0, 5);
  const keyOf: KeyOf = (block) => md5(joined(base, u32Bytes(block)));
  // One run of the cipher over the verifier and its hash (§2.3.6.4).
  const opened = rc4(keyOf(0), header.subarray(20, 52));
  if (!isSame(md5(opened.subarray(0, 16)), opened.subarray(16))) throw new WrongPasswordError();
  return keyOf;
}

const ALG_RC4 = 0x6801;

// §2.3.5.2 — SHA-1, and as much of it as the header asks for.
function cryptoApiKeys(header: Uint8Array, password: string): KeyOf {
  const view = viewOf(header);
  const algorithm = view.getUint32(20, true);
  if (algorithm !== 0 && algorithm !== ALG_RC4) {
    throw new Error(`Unsupported Office encryption (algorithm 0x${algorithm.toString(16)})`);
  }
  const keyBytes = (view.getUint32(28, true) || 40) / 8;
  const verifier = 12 + view.getUint32(8, true);
  const base = sha1(joined(header.subarray(verifier + 4, verifier + 20), utf16(password)));
  const keyOf: KeyOf = (block) => {
    const key = sha1(joined(base, u32Bytes(block))).subarray(0, keyBytes);
    // A key of 40 bits is used as one of 128 whose rest is zeros.
    return keyBytes === 5 ? joined(key, new Uint8Array(11)) : key;
  };
  // The verifier, the length of its hash in the clear, and the hash (§2.3.3).
  const opened = rc4(
    keyOf(0),
    joined(
      header.subarray(verifier + 20, verifier + 36),
      header.subarray(verifier + 40, verifier + 60),
    ),
  );
  if (!isSame(sha1(opened.subarray(0, 16)), opened.subarray(16))) throw new WrongPasswordError();
  return keyOf;
}

/** A stream deciphered from its start, with a new key for every block of it. */
function rc4Blocks(data: Uint8Array, keyOf: KeyOf, blockSize: number): Uint8Array {
  const out = new Uint8Array(data.length);
  for (let block = 0; block * blockSize < data.length; block++) {
    const at = block * blockSize;
    out.set(rc4(keyOf(block), data.subarray(at, at + blockSize)), at);
  }
  return out;
}

// §2.3.7.2 — what fills the array of the XOR lock behind the password.
const PAD = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0, 0xbe, 0x0f, 0, 0xbf, 0x0f, 0];

/** The verifier of a password (§2.3.7.1). */
function xorVerifier(password: Uint8Array): number {
  let verifier = 0;
  for (const byte of [...password].reverse().concat(password.length)) {
    verifier = (((verifier >> 14) & 1) | ((verifier << 1) & 0x7fff)) ^ byte;
  }
  return verifier ^ 0xce4b;
}

/** The register of CRC-CCITT, one bit on. */
const shifted = (register: number): number =>
  ((register << 1) ^ ((register & 0x8000) === 0 ? 0 : 0x1021)) & 0xffff;

/**
 * The key of a password (§2.3.7.2, CreateXorKey_Method1). The two tables of the
 * specification are the states of one register: InitialCode from 0xFFFF, a step for each
 * eight bits, and XorMatrix from 0x8000, a step for each bit and without every eighth.
 */
function xorKey(password: Uint8Array): number {
  let start = 0xffff;
  let element = 0x8000;
  let key = 0;
  for (const byte of [...password].reverse()) {
    for (let bit = 0; bit < 8; bit++) {
      start = shifted(start);
      element = shifted(element);
      if (bit < 7 && ((byte >> bit) & 1) === 1) key ^= element;
    }
  }
  return key ^ start;
}

const turnedLeft = (byte: number, by: number): number => ((byte << by) | (byte >> (8 - by))) & 0xff;

/** The array a password makes, each byte turned to the right by one (§2.3.7.2, §2.3.7.5). */
function xorArray(password: Uint8Array): Uint8Array {
  const key = xorKey(password);
  return Uint8Array.from({ length: 16 }, (_, i) => {
    const byte = password[i] ?? PAD[i - password.length]!;
    return turnedLeft(byte ^ (i % 2 === 0 ? key & 0xff : key >> 8), 7);
  });
}

/** The code pages of Windows that have one byte for a character. */
const CODE_PAGES = [1252, 1250, 1251, 1253, 1254, 1255, 1256, 1257, 1258, 874];

/**
 * A password as bytes, in each of the ways there are (§2.3.7.4): the low byte of each
 * character, and its place in a code page. Which page the writer had is not told.
 */
function* bytesOf(password: string): Iterable<Uint8Array> {
  const chars = [...password.slice(0, 15)];
  yield Uint8Array.from(chars, (char) => {
    const code = char.charCodeAt(0);
    return (code & 0xff) === 0 ? code >> 8 : code & 0xff;
  });
  if (/^[\x20-\x7e]*$/.test(password)) return;
  for (const page of CODE_PAGES) {
    const letters = new TextDecoder(`windows-${String(page)}`).decode(
      Uint8Array.from({ length: 256 }, (_, i) => i),
    );
    const places = chars.map((char) => letters.indexOf(char));
    if (!places.includes(-1)) yield Uint8Array.from(places);
  }
}

/** The bytes of a password that make the stored verifier and key. */
function xorPassword(password: string, verifier: number, key: number): Uint8Array {
  for (const bytes of bytesOf(password)) {
    if (bytes.length > 0 && xorVerifier(bytes) === verifier && xorKey(bytes) === key) return bytes;
  }
  throw new WrongPasswordError();
}

// ——— .xls ([MS-XLS] §2.2.10) ————————————————————————————————————————————

const BIFF8 = 0x0600;
const REC_BOF = 0x0809;
const REC_EOF = 0x000a;
const REC_FILE_PASS = 0x002f;
const REC_BOUND_SHEET = 0x0085;
/** BOF, UsrExcl, FileLock, InterfaceHdr, RRDInfo and RRDHead stay in the clear. */
const CLEAR_RECORDS: ReadonlySet<number> = new Set([
  REC_BOF,
  0x0194,
  0x0195,
  0x00e1,
  0x0196,
  0x0138,
]);
/** The number of no record, which every reader passes over. */
const REC_NONE = 0x0fff;

function workbookLock(cfb: Cfb): Lock | undefined {
  const stream = cfb.readStream('Workbook');
  if (!stream || stream.length < 8) return undefined;
  const view = viewOf(stream);
  if (view.getUint16(0, true) !== REC_BOF || view.getUint16(4, true) !== BIFF8) return undefined;
  let pass = 0;
  let type = REC_BOF;
  while (type !== REC_FILE_PASS) {
    pass += 4 + view.getUint16(pass + 2, true);
    if (pass + 4 > stream.length) return undefined;
    type = view.getUint16(pass, true);
    if (type === REC_EOF) return undefined;
  }
  const open = (password: string): Streams => {
    const first = pass + 4 + view.getUint16(pass + 2, true);
    const data = stream.subarray(pass + 4, first);
    const opened =
      data[0] === 0 ? xorRecords(stream, data, password) : rc4Records(stream, data, password);
    const out = stream.slice();
    viewOf(out).setUint16(pass, REC_NONE, true);
    for (let at = first; at + 4 <= stream.length; ) {
      const kind = view.getUint16(at, true);
      const [from, end] = [at + 4, Math.min(at + 4 + view.getUint16(at + 2, true), stream.length)];
      // LibreOffice ciphers the BOF of a chart inside a sheet, which Excel does not.
      const isCiphered =
        kind === REC_BOF && end - from >= 2 && view.getUint16(from, true) !== BIFF8;
      if (isCiphered || !CLEAR_RECORDS.has(kind)) {
        // Where a sheet begins is readable, for a program that only passes it on.
        const clear = kind === REC_BOUND_SHEET ? 4 : 0;
        out.set(opened(from, end).subarray(clear), from + clear);
      }
      at = end;
    }
    return new Map([['Workbook', out]]);
  };
  return { open, ownPassword: EXCEL_OWN_PASSWORD };
}

/** Deciphers the data of the record that lies between two places of the stream. */
type OpenRecord = (from: number, end: number) => Uint8Array;

/** The heads of the records are not ciphered, and yet the cipher runs over them. */
function rc4Records(stream: Uint8Array, pass: Uint8Array, password: string): OpenRecord {
  const whole = rc4Blocks(stream, rc4Keys(pass.subarray(2), password), 1024);
  return (from, end) => whole.slice(from, end);
}

function xorRecords(stream: Uint8Array, pass: Uint8Array, password: string): OpenRecord {
  const view = viewOf(pass);
  const array = xorArray(xorPassword(password, view.getUint16(4, true), view.getUint16(2, true)));
  // §2.3.7.3, begun for each record at its place in the stream and its length.
  return (from, end) =>
    stream.slice(from, end).map((byte, i) => turnedLeft(byte ^ array[(end + i) % 16]!, 3));
}

// ——— .doc ([MS-DOC] §2.2.6) —————————————————————————————————————————————

const WORD_97 = 0x00c1;
const F_ENCRYPTED = 0x0100;
const F_WHICH_TABLE = 0x0200;
const F_OBFUSCATED = 0x8000;
const [FIB_VERSION, FIB_FLAGS, FIB_KEY] = [2, 10, 14];
/** The head of the WordDocument stream that is never ciphered. */
const CLEAR_FIB = 68;

function documentLock(cfb: Cfb): Lock | undefined {
  const main = cfb.readStream('WordDocument');
  if (!main || main.length < CLEAR_FIB) return undefined;
  const view = viewOf(main);
  const flags = view.getUint16(FIB_FLAGS, true);
  if ((flags & F_ENCRYPTED) === 0 || view.getUint16(FIB_VERSION, true) < WORD_97) return undefined;
  const tableName = (flags & F_WHICH_TABLE) === 0 ? '0Table' : '1Table';
  const table = cfb.readStream(tableName) ?? new Uint8Array(0);
  const key = view.getUint32(FIB_KEY, true);
  const open = (password: string): Streams => {
    const isXor = (flags & F_OBFUSCATED) !== 0;
    const clearOf = isXor
      ? xorStream(xorArray(xorPassword(password, key & 0xffff, key >>> 16)))
      : rc4Stream(rc4Keys(table, password));
    const clearFrom = (data: Uint8Array, clear: number): Uint8Array => {
      const out = clearOf(data);
      out.set(data.subarray(0, clear));
      return out;
    };
    const fib = clearFrom(main, CLEAR_FIB);
    viewOf(fib).setUint16(FIB_FLAGS, flags & ~(F_ENCRYPTED | F_OBFUSCATED), true);
    viewOf(fib).setUint32(FIB_KEY, 0, true);
    // The key's place in the FIB is the length of the header the table begins with.
    const streams = new Map<string, Uint8Array>([
      ['WordDocument', fib],
      [tableName, clearFrom(table, isXor ? 0 : key)],
    ]);
    const data = cfb.readStream('Data');
    if (data) streams.set('Data', clearOf(data));
    return streams;
  };
  return { open };
}

const rc4Stream =
  (keyOf: KeyOf) =>
  (data: Uint8Array): Uint8Array =>
    rc4Blocks(data, keyOf, 512);

/** §2.3.7.6: a zero stays one, and so does a byte that would become one. */
const xorStream =
  (array: Uint8Array) =>
  (data: Uint8Array): Uint8Array =>
    data.map((byte, i) => (byte === 0 || byte === array[i % 16] ? byte : byte ^ array[i % 16]!));

// ——— .ppt ([MS-PPT] §2.3.7) —————————————————————————————————————————————

const RT_USER_EDIT = 0x0ff5;
const RT_PERSIST_DIRECTORY = 0x1772;
const RT_CRYPT_SESSION = 0x2f14;
const TOKEN_PLAIN = 0xe391c05f;

function deckLock(cfb: Cfb): Lock | undefined {
  const user = cfb.readStream('Current User');
  const deck = cfb.readStream('PowerPoint Document');
  if (!user || !deck || user.length < 20) return undefined;
  const view = viewOf(deck);
  // The last edit names the object that holds the encryption header (§2.3.3).
  const edit = viewOf(user).getUint32(16, true);
  if (edit + 40 > deck.length || view.getUint16(edit + 2, true) !== RT_USER_EDIT) return undefined;
  if (view.getUint32(edit + 4, true) < 32) return undefined;
  const objects = persistObjects(deck, view.getUint32(edit + 20, true));
  const session = objects.get(view.getUint32(edit + 36, true));
  if (session === undefined || view.getUint16(session + 2, true) !== RT_CRYPT_SESSION) {
    return undefined;
  }
  const open = (password: string): Streams => {
    const length = view.getUint32(session + 4, true);
    const keyOf = rc4Keys(deck.subarray(session + 8, session + 8 + length), password);
    const out = deck.slice();
    // No byte belongs to two objects: a file that says so is not followed for ever.
    let left = deck.length;
    for (const [id, at] of objects) {
      if (at === session) continue;
      // The length of the object is ciphered with it, by the key of its number.
      const key = keyOf(id);
      const head = rc4(key, deck.subarray(at, at + 8));
      const object = deck.subarray(at, at + 8 + viewOf(head).getUint32(4, true));
      left -= object.length;
      if (left < 0) break;
      out.set(rc4(key, object), at);
    }
    const current = user.slice();
    viewOf(current).setUint32(12, TOKEN_PLAIN, true);
    const streams = new Map<string, Uint8Array>([
      ['PowerPoint Document', out],
      ['Current User', current],
    ]);
    const pictures = cfb.readStream('Pictures');
    if (pictures) streams.set('Pictures', openPictures(pictures, keyOf(0)));
    return streams;
  };
  return { open, ownPassword: POWERPOINT_OWN_PASSWORD };
}

/** The places of a deck's objects by their numbers (§2.3.4). */
function persistObjects(deck: Uint8Array, directory: number): ReadonlyMap<number, number> {
  const objects = new Map<number, number>();
  if (directory + 8 > deck.length) return objects;
  const view = viewOf(deck);
  if (view.getUint16(directory + 2, true) !== RT_PERSIST_DIRECTORY) return objects;
  const end = Math.min(directory + 8 + view.getUint32(directory + 4, true), deck.length);
  for (let at = directory + 8; at + 4 <= end; ) {
    const entry = view.getUint32(at, true);
    at += 4;
    for (let i = 0; i < entry >>> 20 && at + 4 <= end; i++, at += 4) {
      const place = view.getUint32(at, true);
      if (place + 8 <= deck.length) objects.set((entry & 0xfffff) + i, place);
    }
  }
  return objects;
}

const RT_FBSE = 0xf007;
/** The fields of a picture's store entry up to its name (§2.2.32 of [MS-ODRAW]). */
const FBSE_FIELDS = [1, 1, 16, 2, 4, 4, 4, 1, 1, 1, 1];
/** Where among them the length of the name stands. */
const FBSE_NAME_LENGTH = 33;
/** EMF, WMF and PICT, which have a header of 34 bytes where the others have a tag of one. */
const METAFILES: ReadonlySet<number> = new Set([0xf01a, 0xf01b, 0xf01c]);
/** The instances of the pictures that hold two digests of themselves, not one. */
const TWO_DIGESTS: ReadonlySet<number> = new Set([
  0x217, 0x3d5, 0x46b, 0x543, 0x6e1, 0x6e3, 0x6e5, 0x7a9,
]);

/** The Pictures stream: every field of every record is ciphered from the start of block 0. */
function openPictures(data: Uint8Array, key: Uint8Array): Uint8Array {
  const out = data.slice();
  const view = viewOf(out);
  const field = (at: number, length: number): number => {
    const end = Math.min(at + Math.max(length, 0), data.length);
    out.set(rc4(key, data.subarray(at, end)), at);
    return end;
  };
  const fields = (at: number, lengths: ReadonlyArray<number>): number => lengths.reduce(field, at);
  const head = (at: number): number => fields(at, [2, 2, 4]);
  const picture = (at: number, end: number): void => {
    const isMetafile = METAFILES.has(view.getUint16(at + 2, true));
    const digests = TWO_DIGESTS.has(view.getUint16(at, true) >> 4) ? [16, 16] : [16];
    const pixels = fields(at + 8, [...digests, isMetafile ? 34 : 1]);
    field(pixels, end - pixels);
  };
  for (let at = 0; at + 8 <= data.length; ) {
    const from = head(at);
    const end = Math.min(from + view.getUint32(at + 4, true), data.length);
    if (view.getUint16(at + 2, true) === RT_FBSE) {
      const name = fields(from, FBSE_FIELDS);
      const inside = field(
        name,
        from + 36 <= data.length ? view.getUint8(from + FBSE_NAME_LENGTH) : 0,
      );
      if (inside + 8 <= end) {
        head(inside);
        picture(inside, end);
      }
    } else picture(at, end);
    at = end;
  }
  return out;
}
