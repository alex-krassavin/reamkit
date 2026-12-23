// The shared strings of a `.xls` (BIFF8): the SST record and the CONTINUE records
// after it, and the fonts inside a string.

import type { SheetRichRun, XlsxFont } from '@/core/spreadsheet-model';

const REC_FONT = 0x0031;
const NO_FONT = 4; // §2.5.129 FontIndex: no font has this number, and the fifth record is 5

/** The strings cells share, and where in each another font begins. */
export interface SharedStrings {
  readonly texts: ReadonlyArray<string>;
  /** For each string, the characters a font begins at, and that font's index. */
  readonly formats: ReadonlyArray<ReadonlyArray<{ readonly at: number; readonly font: number }>>;
}

/**
 * §2.4.265 SST — read the shared-string table: `cstTotal`/`cstUnique` then
 * `cstUnique` rich strings, via a continuation-aware reader (a string can split
 * across a CONTINUE boundary, and the byte after the boundary is a fresh
 * `fHighByte` flag for the rest).
 *
 * @param blocks The SST record's data followed by each CONTINUE record's data.
 * @param most   The most strings to read, whatever the record says it holds.
 * @returns The unique shared strings, in index order.
 */
export function readSst(blocks: ReadonlyArray<Uint8Array>, most = Infinity): SharedStrings {
  const r = new SstReader(blocks);
  r.u32(); // cstTotal (ignored — cstUnique drives the count)
  const cstUnique = Math.min(r.u32(), most);
  const texts: Array<string> = [];
  const formats: Array<SharedStrings['formats'][number]> = [];
  for (let i = 0; i < cstUnique && !r.atEnd(); i++) {
    const { text, runs } = r.readString();
    texts.push(text);
    formats.push(runs);
  }
  return { texts, formats };
}

/** Where a text's stretches of one font begin, and the numbers of those fonts. */
type Cuts = ReadonlyArray<{ readonly at: number; readonly font: number }>;

/** Cuts a text into its pieces; undefined for one that is in one font, the cell's own. */
export type TextCutter = (text: string, cuts: Cuts) => ReadonlyArray<SheetRichRun> | undefined;

/**
 * What cuts the workbook's texts into the pieces of one font.
 *
 * @param globals The workbook's records: a Font record says how its words stand.
 * @param fonts   The Font records, as they are numbered.
 * @returns The cutter.
 */
export function textCutter(
  globals: ReadonlyArray<{ readonly type: number; readonly data: Uint8Array }>,
  fonts: ReadonlyArray<XlsxFont | undefined>,
): TextCutter {
  const positions = globals
    .filter(({ type }) => type === REC_FONT)
    .map(({ data }) => position(data));
  return (text, stated) => {
    const cuts = stated.filter(({ at }) => at < text.length);
    if (cuts.length === 0) return undefined;
    // What stands before the first of them is in the cell's own font.
    const pieces: Array<SheetRichRun> =
      cuts[0]!.at > 0 ? [{ text: text.slice(0, cuts[0]!.at) }] : [];
    for (const [n, { at, font }] of cuts.entries()) {
      const words = text.slice(at, cuts[n + 1]?.at);
      if (words === '') continue;
      const vertAlign = positions[font < NO_FONT ? font : font - 1];
      pieces.push({ text: words, ...runFont(fonts[font]), ...(vertAlign ? { vertAlign } : {}) });
    }
    return pieces;
  };
}

/**
 * The shared strings that are in more than one font, piece by piece.
 *
 * @param shared The shared strings.
 * @param cut    What cuts a text into its pieces.
 * @returns The pieces of each string that has them, undefined when none has.
 */
export function richTexts(
  { texts, formats }: SharedStrings,
  cut: TextCutter,
): ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined> | undefined {
  if (formats.every((runs) => runs.length === 0)) return undefined;
  return texts.map((text, i) => cut(text, formats[i]!));
}

// A piece's font is the whole of it: what it does not say, the piece has not.
function runFont(font: XlsxFont | undefined): Omit<SheetRichRun, 'text'> {
  if (!font) return {};
  const { bold = false, italic = false, strike = false, underline, name, ...rest } = font;
  return {
    bold,
    italic,
    strike,
    ...(underline ? { underline } : {}),
    ...(name !== undefined ? { fontName: name } : {}),
    ...rest,
  };
}

// §2.4.122 Font, sss: 1 raised, 2 lowered.
function position(font: Uint8Array): SheetRichRun['vertAlign'] {
  const sss = (font[8] ?? 0) | ((font[9] ?? 0) << 8);
  return sss === 1 ? 'superscript' : sss === 2 ? 'subscript' : undefined;
}

/**
 * A cursor over the SST's record blocks. Header/flag reads stay within a block
 * (the spec never splits them); only the character array crosses boundaries, and
 * each crossing re-reads the `fHighByte` flag.
 */
class SstReader {
  private bi = 0;
  private off = 0;
  /** @param blocks The SST record's data followed by each CONTINUE record's data. */
  constructor(private readonly blocks: ReadonlyArray<Uint8Array>) {}

  /** Whether the cursor has consumed every block. */
  atEnd(): boolean {
    this.settle();
    return this.bi >= this.blocks.length;
  }

  /** Advance off the end of exhausted blocks (a "skip" crossing — no flag byte). */
  private settle(): void {
    while (this.bi < this.blocks.length && this.off >= this.blocks[this.bi]!.length) {
      this.bi++;
      this.off = 0;
    }
  }

  /** Read one byte, advancing across exhausted blocks; 0 past the end. */
  byte(): number {
    this.settle();
    if (this.bi >= this.blocks.length) return 0;
    return this.blocks[this.bi]![this.off++]!;
  }
  /** Read a little-endian unsigned 16-bit integer. */
  u16(): number {
    return this.byte() | (this.byte() << 8);
  }
  /** Read a little-endian unsigned 32-bit integer. */
  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0;
  }

  /** Skip `n` bytes (the phonetic tail, which carries no flags). */
  private skip(n: number): void {
    let left = n;
    while (left > 0) {
      this.settle();
      if (this.bi >= this.blocks.length) return;
      const take = Math.min(left, this.blocks[this.bi]!.length - this.off);
      this.off += take;
      left -= take;
    }
  }

  /**
   * Read one XLUnicodeRichExtendedString: a 16-bit char count, a flags byte, the
   * optional rich-run / phonetic sizes, the (possibly continuation-split)
   * characters, then where each font begins (§2.5.132 FormatRun), and the
   * phonetic tail, which is skipped.
   */
  readString(): { readonly text: string; readonly runs: SharedStrings['formats'][number] } {
    const cch = this.u16();
    const flags = this.byte();
    let highByte = (flags & 0x01) !== 0;
    const rich = (flags & 0x08) !== 0;
    const phonetic = (flags & 0x04) !== 0;
    const cRun = rich ? this.u16() : 0;
    const cbExtRst = phonetic ? this.u32() : 0;
    let text = '';
    for (let i = 0; i < cch; i++) {
      if (this.off >= this.blocks[this.bi]!.length) {
        // Character-array boundary: the continuation starts with a fresh flag.
        this.bi++;
        this.off = 0;
        if (this.bi >= this.blocks.length) break;
        highByte = (this.blocks[this.bi]![this.off++]! & 0x01) !== 0;
      }
      const block = this.blocks[this.bi]!;
      if (highByte) {
        text += String.fromCharCode(block[this.off]! | (block[this.off + 1]! << 8));
        this.off += 2;
      } else {
        text += String.fromCharCode(block[this.off]!);
        this.off += 1;
      }
    }
    // Neither the runs nor the phonetic block have flag bytes.
    const runs: Array<SharedStrings['formats'][number][number]> = [];
    for (let i = 0; i < cRun && !this.atEnd(); i++) runs.push({ at: this.u16(), font: this.u16() });
    this.skip(cbExtRst);
    return { text, runs };
  }
}
