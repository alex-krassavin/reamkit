// A Word 6.0 `.doc`, as 52117.doc and 57843.doc are laid out: one WordDocument
// stream (no table stream) whose FIB is Word 6's (wIdent 0xA5DC, nFib 101), the
// text at fcMin one byte a character, then the CHPX and PAPX FKP pages and the
// tables — STSH, PlcfSed and its Sepxs, PlcfHdd, the bin tables, SttbfFfn, Dop
// and, for a fast-saved file, a Clx. Every grpprl is given as Word 6 writes it:
// one-byte sprms, their operands after them.

import { buildCfb } from './build-cfb';

/** A run of characters and the Word 6 grpprl of its CHPX. */
export interface Doc6Run {
  readonly length: number;
  readonly grpprl?: ReadonlyArray<number>;
}

/** A paragraph's characters (its mark the last), its style and its grpprl. */
export interface Doc6Para {
  readonly length: number;
  readonly istd?: number;
  readonly grpprl?: ReadonlyArray<number>;
}

/** A style at its istd. */
export interface Doc6Style {
  readonly istd: number;
  readonly name: string;
  /** 1 a paragraph style, 2 a character style. */
  readonly sgc: 1 | 2;
  readonly sti?: number;
  readonly base?: number;
  readonly papx?: ReadonlyArray<number>;
  readonly chpx?: ReadonlyArray<number>;
}

/** A section: its characters and its Sepx's grpprl. */
export interface Doc6Section {
  readonly length: number;
  readonly grpprl?: ReadonlyArray<number>;
}

export interface Doc6Input {
  /** The main text, then the header stories' — as bytes, or a string of single bytes. */
  readonly text: ReadonlyArray<number> | string;
  /** How much of `text` is the main text (the rest is the header stories). */
  readonly ccpText?: number;
  readonly runs?: ReadonlyArray<Doc6Run>;
  readonly paras?: ReadonlyArray<Doc6Para>;
  /**
   * The font table: each font's name and charset, its family (ff, roman when
   * not given) and alternate name.
   */
  readonly fonts?: ReadonlyArray<{
    readonly name: string;
    readonly chs: number;
    readonly ff?: number;
    readonly alt?: string;
  }>;
  readonly styles?: ReadonlyArray<Doc6Style>;
  /** The Stshi's ftcStandardChpStsh. */
  readonly styleFont?: number;
  readonly sections?: ReadonlyArray<Doc6Section>;
  /** The Plcfhdd's CPs, from the header stories' start. */
  readonly headerCps?: ReadonlyArray<number>;
  readonly dop?: {
    readonly facingPages?: boolean;
    readonly grpfIhdt?: number;
    readonly dxaTab?: number;
  };
  /**
   * Fast-saved: the main text in pieces, each `length` characters from where
   * the last left off, written to the file in reverse order.
   */
  readonly pieces?: ReadonlyArray<number>;
  /**
   * The bin tables name no page; the FIB's pnFirst and cpnBte alone say
   * where the FKPs are.
   */
  readonly emptyBinTables?: boolean;
}

const FC_MIN = 0x300;
const FKP = 512;

/**
 * Build a Word 6.0 `.doc` (a CFB with its WordDocument stream).
 *
 * @param input What it holds.
 * @returns The file's bytes.
 */
export function buildDoc6(input: Doc6Input): Uint8Array {
  const text =
    typeof input.text === 'string'
      ? Array.from(input.text, (c) => c.charCodeAt(0) & 0xff)
      : [...input.text];
  const ccpText = input.ccpText ?? text.length;
  const out: Array<number> = new Array<number>(FC_MIN).fill(0);
  const put16 = (at: number, v: number): void => {
    out[at] = v & 0xff;
    out[at + 1] = (v >> 8) & 0xff;
  };
  const put32 = (at: number, v: number): void => {
    put16(at, v & 0xffff);
    put16(at + 2, (v >>> 16) & 0xffff);
  };
  const append = (bytes: ReadonlyArray<number>): number => {
    if (out.length % 2 !== 0) out.push(0);
    const at = out.length;
    out.push(...bytes);
    return at;
  };
  const toPage = (): void => {
    while (out.length % FKP !== 0) out.push(0);
  };

  // The text: in order at fcMin, or in pieces written last-first.
  const pieceFcs: Array<number> = [];
  if (input.pieces) {
    const starts: Array<number> = [];
    let cp = 0;
    for (const len of input.pieces) {
      starts.push(cp);
      cp += len;
    }
    const fcs = new Array<number>(input.pieces.length);
    for (let i = input.pieces.length - 1; i >= 0; i--) {
      fcs[i] = out.length;
      out.push(...text.slice(starts[i], starts[i]! + input.pieces[i]!));
    }
    pieceFcs.push(...fcs);
    if (cp < text.length) {
      pieceFcs.push(out.length); // the header stories, a piece of their own
      out.push(...text.slice(cp));
    }
  } else {
    out.push(...text);
  }
  const fcMac = out.length;
  // Where character `cp` stands in the file.
  const fcOf = (cp: number): number => {
    if (!input.pieces) return FC_MIN + cp;
    let start = 0;
    for (let i = 0; i < input.pieces.length; i++) {
      if (cp < start + input.pieces[i]!) return pieceFcs[i]! + (cp - start);
      start += input.pieces[i]!;
    }
    return pieceFcs[input.pieces.length]! + (cp - start);
  };

  // FKP pages: a CHPX page and a PAPX page, one FC range per run (pieces may
  // put a run's characters apart, so each character range is cut at them).
  const fcRanges = (spans: ReadonlyArray<{ readonly length: number }>) => {
    const ranges: Array<{ from: number; to: number; i: number }> = [];
    let cp = 0;
    spans.forEach((span, i) => {
      for (let k = 0; k < span.length; k++) {
        const fc = fcOf(cp + k);
        const last = ranges[ranges.length - 1];
        if (last && last.i === i && last.to === fc) last.to = fc + 1;
        else ranges.push({ from: fc, to: fc + 1, i });
      }
      cp += span.length;
    });
    return ranges.sort((a, b) => a.from - b.from);
  };
  const pages: { chp?: number; pap?: number } = {};
  if (input.runs) {
    toPage();
    const ranges = fcRanges(input.runs);
    const page = new Array<number>(FKP).fill(0);
    const crun = ranges.length;
    let end = FKP - 1;
    ranges.forEach((r, k) => {
      writeU32(page, k * 4, r.from);
      writeU32(page, (k + 1) * 4, r.to);
      const grpprl = input.runs![r.i]!.grpprl ?? [];
      if (grpprl.length === 0) return;
      end -= 1 + grpprl.length;
      end -= end % 2;
      page[end] = grpprl.length;
      grpprl.forEach((b, j) => (page[end + 1 + j] = b));
      page[(crun + 1) * 4 + k] = end / 2;
    });
    page[FKP - 1] = crun;
    pages.chp = out.length / FKP;
    out.push(...page);
  }
  if (input.paras) {
    toPage();
    const ranges = fcRanges(input.paras);
    const page = new Array<number>(FKP).fill(0);
    const cpara = ranges.length;
    let end = FKP - 1;
    ranges.forEach((r, k) => {
      writeU32(page, k * 4, r.from);
      writeU32(page, (k + 1) * 4, r.to);
      const para = input.paras![r.i]!;
      const body = [(para.istd ?? 0) & 0xff, (para.istd ?? 0) >> 8, ...(para.grpprl ?? [])];
      if (body.length % 2 !== 0) body.push(0);
      end -= 1 + body.length;
      end -= end % 2;
      page[end] = body.length / 2; // a count of words
      body.forEach((b, j) => (page[end + 1 + j] = b));
      page[(cpara + 1) * 4 + k * 7] = end / 2; // BX: the offset, then a PHE of 6
    });
    page[FKP - 1] = cpara;
    pages.pap = out.length / FKP;
    out.push(...page);
  }

  // The tables, after the pages.
  const field = (fcAt: number, bytes: ReadonlyArray<number>): void => {
    const at = append(bytes);
    put32(fcAt, at);
    put32(fcAt + 4, bytes.length);
  };
  const binTable = (page: number): Array<number> => {
    if (input.emptyBinTables) return [];
    const plc: Array<number> = [];
    pushU32(plc, FC_MIN);
    pushU32(plc, fcMac);
    plc.push(page & 0xff, page >> 8);
    return plc;
  };
  if (pages.chp !== undefined) {
    field(0xb8, binTable(pages.chp));
    put16(0x18a, pages.chp);
    put16(0x18e, 1);
  }
  if (pages.pap !== undefined) {
    field(0xc0, binTable(pages.pap));
    put16(0x18c, pages.pap);
    put16(0x190, 1);
  }
  if (input.fonts) {
    const ffns: Array<number> = [];
    for (const font of input.fonts) {
      const alt = font.alt ? [...Array.from(font.alt, (c) => c.charCodeAt(0)), 0] : [];
      const body = [
        ((font.ff ?? 1) << 4) | 0x06,
        0x90,
        0x01,
        font.chs,
        alt.length > 0 ? font.name.length + 1 : 0,
        ...Array.from(font.name, (c) => c.charCodeAt(0)),
        0,
        ...alt,
      ];
      ffns.push(body.length, ...body);
    }
    field(0xd0, [(ffns.length + 2) & 0xff, (ffns.length + 2) >> 8, ...ffns]);
  }
  if (input.styles) {
    const cstd = Math.max(...input.styles.map((s) => s.istd)) + 1;
    const stsh: Array<number> = [];
    const stshi = [cstd, 8, 1, 75, 15, 0, input.styleFont ?? 0];
    pushU16(stsh, stshi.length * 2);
    for (const v of stshi) pushU16(stsh, v);
    for (let istd = 0; istd < cstd; istd++) {
      const style = input.styles.find((s) => s.istd === istd);
      if (!style) {
        pushU16(stsh, 0);
        continue;
      }
      const std: Array<number> = [];
      pushU16(std, style.sti ?? 0x0ffe);
      pushU16(std, style.sgc | ((style.base ?? 0x0fff) << 4));
      pushU16(std, (style.sgc === 1 ? 2 : 1) | (istd << 4));
      pushU16(std, 0);
      std.push(style.name.length, ...Array.from(style.name, (c) => c.charCodeAt(0)), 0);
      const upxs =
        style.sgc === 1
          ? [[istd & 0xff, istd >> 8, ...(style.papx ?? [])], style.chpx ?? []]
          : [style.chpx ?? []];
      for (const upx of upxs) {
        if (std.length % 2 !== 0) std.push(0);
        pushU16(std, upx.length);
        std.push(...upx);
      }
      if (std.length % 2 !== 0) std.push(0);
      pushU16(stsh, std.length);
      stsh.push(...std);
    }
    field(0x60, stsh);
  }
  if (input.sections) {
    const sepxAt = input.sections.map((section) => {
      const grpprl = section.grpprl ?? [];
      return append([grpprl.length & 0xff, grpprl.length >> 8, ...grpprl]);
    });
    const plc: Array<number> = [];
    let cp = 0;
    pushU32(plc, 0);
    for (const section of input.sections) pushU32(plc, (cp += section.length));
    for (const at of sepxAt) {
      pushU16(plc, 0);
      pushU32(plc, at);
      pushU16(plc, 0);
      pushU32(plc, 0xffffffff);
    }
    field(0x88, plc);
  }
  if (input.headerCps) {
    const plc: Array<number> = [];
    for (const cp of input.headerCps) pushU32(plc, cp);
    field(0xb0, plc);
    put32(0x3c, text.length - ccpText); // ccpHdd
  }
  if (input.dop) {
    const dop = new Array<number>(84).fill(0);
    dop[0] = input.dop.facingPages ? 1 : 0;
    dop[1] = input.dop.grpfIhdt ?? 0;
    dop[10] = (input.dop.dxaTab ?? 720) & 0xff;
    dop[11] = (input.dop.dxaTab ?? 720) >> 8;
    field(0x150, dop);
  }
  if (input.pieces) {
    const plc: Array<number> = [];
    let cp = 0;
    pushU32(plc, 0);
    for (const len of input.pieces) pushU32(plc, (cp += len));
    if (cp < text.length) pushU32(plc, text.length);
    pieceFcs.forEach((fc) => {
      pushU16(plc, 0);
      pushU32(plc, fc);
      pushU16(plc, 0);
    });
    field(0x160, [0x02, ...u32Bytes(plc.length), ...plc]);
  }

  put16(0x00, 0xa5dc); // wIdent
  put16(0x02, 101); // nFib: Word 6.0
  put16(0x0a, input.pieces ? 0x0004 : 0); // fComplex
  put32(0x18, FC_MIN);
  put32(0x1c, input.pieces ? out.length : fcMac);
  put32(0x20, out.length); // cbMac
  put32(0x34, ccpText);
  return buildCfb([{ name: 'WordDocument', data: Uint8Array.from(out) }]);
}

function writeU32(d: Array<number>, at: number, v: number): void {
  for (let i = 0; i < 4; i++) d[at + i] = (v >>> (i * 8)) & 0xff;
}
function pushU16(d: Array<number>, v: number): void {
  d.push(v & 0xff, (v >> 8) & 0xff);
}
function pushU32(d: Array<number>, v: number): void {
  d.push(...u32Bytes(v));
}
function u32Bytes(v: number): Array<number> {
  return [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff];
}
