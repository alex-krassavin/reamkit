// Word 6.0 and Word 95 `.doc` — the format before Word 97 — as the Word 97 reader
// can take it. Its FIB is shorter and places its fc/lcb pairs elsewhere; it has
// no table stream (the WordDocument stream holds everything) and no Unicode
// text, each character one byte in the code page of its font's charset; a bin
// table's page numbers are two bytes, and a page's PAPX is counted in words;
// a sprm is one byte, the sprm's number, not the two-byte opcode Word 97 made of
// it. 52117.doc and 57843.doc, from Word 6.0, are what was read against
// LibreOffice's reading of them.
//
// What differs is turned into what the Word 97 reader reads: a grpprl is
// rewritten sprm by sprm into Word 97's (the ones the reader decodes; the rest
// are dropped), a TC into a TC80, a BRC into a BRC80. Where Word 6 left
// structures out — the header stories a section has none of — they are put back
// empty, so the Word 97 layout holds.
//
// The sprm numbers and operand lengths are LibreOffice's (sw/source/filter/ww8,
// GetWW6SprmSearcher); the FIB offsets are those both files have.

import type { WordFontEntry } from '@/core/fonts/word-substitute';

/** The Word 6 FIB's offsets read here (fc/lcb pairs and counts). */
export const WORD6_FIB = {
  /** fcMin — the main text's first byte. */
  fcMin: 0x18,
  /** fcMac — past the text's last byte. */
  fcMac: 0x1c,
  ccpText: 0x34,
  ccpFtn: 0x38,
  ccpHdd: 0x3c,
  fcStshf: 0x60,
  lcbStshf: 0x64,
  fcPlcfSed: 0x88,
  lcbPlcfSed: 0x8c,
  fcPlcfHdd: 0xb0,
  lcbPlcfHdd: 0xb4,
  fcPlcfBteChpx: 0xb8,
  lcbPlcfBteChpx: 0xbc,
  fcPlcfBtePapx: 0xc0,
  lcbPlcfBtePapx: 0xc4,
  fcSttbfFfn: 0xd0,
  lcbSttbfFfn: 0xd4,
  fcDop: 0x150,
  lcbDop: 0x154,
  fcClx: 0x160,
  lcbClx: 0x164,
  /** The first CHPX page, and how many there are (u16 each). */
  pnChpFirst: 0x18a,
  pnPapFirst: 0x18c,
  cpnBteChp: 0x18e,
  cpnBtePap: 0x190,
} as const;

/** FIB flag: the text is in pieces (a fast save), found through the Clx. */
export const WORD6_FLAG_COMPLEX = 0x0004;

// An operand's length: a count of bytes, or VAR (a byte of count first) or VAR2
// (two bytes of count, one more than the bytes after them, as in Word 97's
// sprmTDefTable). A sprm no table names is VAR, as LibreOffice reads it.
const VAR = -1;
const VAR2 = -2;
const FIXED: ReadonlyArray<readonly [number, number]> = [
  [0, 0],
  [2, 2],
  [4, 1],
  [5, 1],
  [6, 1],
  [7, 1],
  [8, 1],
  [9, 1],
  [10, 1],
  [11, 1],
  [13, 1],
  [14, 1],
  [16, 2],
  [17, 2],
  [18, 2],
  [19, 2],
  [20, 4],
  [21, 2],
  [22, 2],
  [24, 1],
  [25, 1],
  [26, 2],
  [27, 2],
  [28, 2],
  [29, 1],
  [30, 2],
  [31, 2],
  [32, 2],
  [33, 2],
  [34, 2],
  [35, 2],
  [36, 2],
  [37, 1],
  [38, 2],
  [39, 2],
  [40, 2],
  [41, 2],
  [42, 2],
  [43, 2],
  [44, 1],
  [45, 2],
  [46, 2],
  [47, 2],
  [48, 2],
  [49, 2],
  [50, 1],
  [51, 1],
  [52, 0],
  [65, 1],
  [66, 1],
  [67, 1],
  [69, 2],
  [70, 4],
  [71, 1],
  [72, 2],
  [73, 3],
  [75, 1],
  [80, 2],
  [83, 0],
  [85, 1],
  [86, 1],
  [87, 1],
  [88, 1],
  [89, 1],
  [90, 1],
  [91, 1],
  [92, 1],
  [93, 2],
  [94, 1],
  [95, 3],
  [96, 2],
  [97, 2],
  [98, 1],
  [99, 2],
  [100, 1],
  [101, 2],
  [102, 1],
  [104, 1],
  [107, 2],
  [109, 2],
  [110, 2],
  [117, 1],
  [118, 1],
  [119, 1],
  [121, 2],
  [122, 2],
  [123, 2],
  [124, 2],
  [131, 1],
  [132, 1],
  [136, 3],
  [137, 3],
  [138, 1],
  [139, 1],
  [140, 2],
  [141, 2],
  [142, 1],
  [143, 1],
  [144, 2],
  [145, 2],
  [146, 1],
  [147, 1],
  [148, 2],
  [149, 2],
  [150, 1],
  [151, 1],
  [152, 1],
  [153, 1],
  [154, 2],
  [155, 2],
  [156, 2],
  [157, 2],
  [158, 1],
  [159, 1],
  [160, 2],
  [161, 2],
  [162, 1],
  [163, 0],
  [164, 2],
  [165, 2],
  [166, 2],
  [167, 2],
  [168, 2],
  [169, 2],
  [170, 2],
  [171, 2],
  [182, 2],
  [183, 2],
  [184, 2],
  [185, 1],
  [186, 1],
  [187, 12],
  [189, 2],
  [192, 4],
  [193, 5],
  [194, 4],
  [195, 2],
  [196, 4],
  [197, 2],
  [198, 2],
  [199, 5],
  [200, 4],
];
const OPERAND_LEN: ReadonlyArray<number> = (() => {
  const len = new Array<number>(256).fill(VAR);
  for (const [sprm, n] of FIXED) len[sprm] = n;
  len[188] = VAR2; // sprmTDefTable10
  len[190] = VAR2; // sprmTDefTable
  return len;
})();

const SPRM_P_CHG_TABS = 23; // its count of 255 says the operand is longer
const SPRM_C_PIC_LOCATION = 68; // VAR, its operand the picture's offset
const SPRM_C_FTC = 93; // the run's one font, for every script
const SPRM_T_DEF_TABLE = 190;

// Word 6 sprm → the Word 97 opcode of the same property, with an operand of the
// same bytes. A Word 97 opcode's spra gives its length, which is the Word 6
// operand's for every pair here.
const TO_WORD97: ReadonlyMap<number, number> = new Map([
  // Paragraph.
  [2, 0x4600], // sprmPIstd
  [5, 0x2403], // sprmPJc
  [7, 0x2405], // sprmPFKeep
  [8, 0x2406], // sprmPFKeepFollow
  [9, 0x2407], // sprmPFPageBreakBefore
  [15, 0xc60d], // sprmPChgTabsPapx (VAR, its count kept)
  [16, 0x840e], // sprmPDxaRight
  [17, 0x840f], // sprmPDxaLeft
  [19, 0x8411], // sprmPDxaLeft1
  [20, 0x6412], // sprmPDyaLine
  [21, 0xa413], // sprmPDyaBefore
  [22, 0xa414], // sprmPDyaAfter
  [23, 0xc615], // sprmPChgTabs (VAR, its count kept)
  [24, 0x2416], // sprmPFInTable
  [25, 0x2417], // sprmPFTtp
  [26, 0x8418], // sprmPDxaAbs
  [27, 0x8419], // sprmPDyaAbs
  [28, 0x841a], // sprmPDxaWidth
  [29, 0x261b], // sprmPPc
  [37, 0x2423], // sprmPWr
  [45, 0x442b], // sprmPWHeightAbs
  [46, 0x442c], // sprmPDcs
  [48, 0x842e], // sprmPDyaFromText
  [49, 0x842f], // sprmPDxaFromText
  [51, 0x2431], // sprmPFWidowControl
  // Character.
  [73, 0xea08], // sprmCChs: fChsDiff, then the charset the run's bytes are in
  [65, 0x0800], // sprmCFStrikeRM → sprmCFRMarkDel
  [75, 0x080a], // sprmCFOle2
  [80, 0x4a30], // sprmCIstd
  [85, 0x0835], // sprmCFBold
  [86, 0x0836], // sprmCFItalic
  [87, 0x0837], // sprmCFStrike
  [88, 0x0838], // sprmCFOutline
  [89, 0x0839], // sprmCFShadow
  [90, 0x083a], // sprmCFSmallCaps
  [91, 0x083b], // sprmCFCaps
  [92, 0x083c], // sprmCFVanish
  [94, 0x2a3e], // sprmCKul
  [96, 0x8840], // sprmCDxaSpace
  [97, 0x486d], // sprmCLid → sprmCRgLid0_80
  [98, 0x2a42], // sprmCIco
  [99, 0x4a43], // sprmCHps
  [101, 0x4845], // sprmCHpsPos
  [104, 0x2a48], // sprmCIss
  [107, 0x484b], // sprmCHpsKern
  [117, 0x0855], // sprmCFSpec
  [118, 0x0856], // sprmCFObj
  // Section.
  [131, 0x3000], // sprmScnsPgn
  [132, 0x3001], // sprmSiHeadingPgn
  [136, 0xf203], // sprmSDxaColWidth
  [137, 0xf204], // sprmSDxaColSpacing
  [138, 0x3005], // sprmSFEvenlySpaced
  [139, 0x3006], // sprmSFProtected
  [140, 0x5007], // sprmSDmBinFirst
  [141, 0x5008], // sprmSDmBinOther
  [142, 0x3009], // sprmSBkc
  [143, 0x300a], // sprmSFTitlePage
  [144, 0x500b], // sprmSCcolumns
  [145, 0x900c], // sprmSDxaColumns
  [146, 0x300d], // sprmSFAutoPgn
  [147, 0x300e], // sprmSNfcPgn
  [148, 0xb00f], // sprmSDyaPgn
  [149, 0xb010], // sprmSDxaPgn
  [150, 0x3011], // sprmSFPgnRestart
  [151, 0x3012], // sprmSFEndnote
  [152, 0x3013], // sprmSLnc
  [153, 0x3014], // sprmSGprfIhdt: which header stories the section has
  [154, 0x5015], // sprmSNLnnMod
  [155, 0x9016], // sprmSDxaLnn
  [156, 0xb017], // sprmSDyaHdrTop
  [157, 0xb018], // sprmSDyaHdrBottom
  [158, 0x3019], // sprmSLBetween
  [159, 0x301a], // sprmSVjc
  [160, 0x501b], // sprmSLnnMin
  [161, 0x501c], // sprmSPgnStart97
  [162, 0x301d], // sprmSBOrientation
  [164, 0xb01f], // sprmSXaPage
  [165, 0xb020], // sprmSYaPage
  [166, 0xb021], // sprmSDxaLeft
  [167, 0xb022], // sprmSDxaRight
  [168, 0x9023], // sprmSDyaTop
  [169, 0x9024], // sprmSDyaBottom
  [170, 0xb025], // sprmSDzaGutter
  [171, 0x5026], // sprmSDmPaperReq
  // Table.
  [182, 0x5400], // sprmTJc
  [183, 0x9601], // sprmTDxaLeft
  [184, 0x9602], // sprmTDxaGapHalf
  [185, 0x3403], // sprmTFCantSplit
  [186, 0x3404], // sprmTTableHeader
  [189, 0x9407], // sprmTDyaRowHeight
  [191, 0xd609], // sprmTDefTableShd → sprmTDefTableShd80, the same Shd per cell
]);

const W97_RG_FTC = [0x4a4f, 0x4a50, 0x4a51]; // sprmCRgFtc0, 1 and 2
const W97_PIC_LOCATION = 0x6a03;
const W97_DEF_TABLE = 0xd608;
const TC6_SIZE = 10; // rgf (u16), then four BRCs of two bytes
const TC80_SIZE = 20; // tcgrf, wWidth, then four BRC80s of four bytes

/**
 * A Word 6 grpprl as the Word 97 one the reader decodes: each sprm it knows,
 * under its Word 97 opcode, the font of sprmCFtc as the three fonts of
 * sprmCRgFtc0–2, sprmCPicLocation as the four bytes of Word 97's, and
 * sprmTDefTable with its TCs widened to TC80s. Any other sprm is dropped, and a
 * sprm that runs past the grpprl ends it.
 *
 * @param g The Word 6 grpprl.
 * @returns The Word 97 grpprl.
 */
export function word6Grpprl(g: Uint8Array): Uint8Array {
  const out: Array<number> = [];
  const opcode = (op: number): void => {
    out.push(op & 0xff, op >> 8);
  };
  let p = 0;
  while (p < g.length) {
    const sprm = g[p]!;
    let op = p + 1;
    let len = OPERAND_LEN[sprm]!;
    let count: number | undefined; // a VAR operand's count byte, kept
    if (len === VAR) {
      if (op >= g.length) break;
      count = g[op]!;
      len = count;
      op++;
      if (sprm === SPRM_P_CHG_TABS && count === 255) {
        // The counts say the size: four bytes per deletion, three per addition.
        const cDel = g[op] ?? 0;
        const cAdd = g[op + 1 + 4 * cDel] ?? 0;
        len = 2 + 4 * cDel + 3 * cAdd;
      }
    } else if (len === VAR2) {
      if (op + 2 > g.length) break;
      len = Math.max(0, (g[op]! | (g[op + 1]! << 8)) - 1);
      op += 2;
    }
    if (op + len > g.length) break;
    const operand = g.subarray(op, op + len);
    p = op + len;
    if (sprm === SPRM_C_FTC) {
      for (const w97 of W97_RG_FTC) {
        opcode(w97);
        out.push(operand[0]!, operand[1]!);
      }
    } else if (sprm === SPRM_C_PIC_LOCATION) {
      if (len < 4) continue;
      opcode(W97_PIC_LOCATION);
      out.push(operand[0]!, operand[1]!, operand[2]!, operand[3]!);
    } else if (sprm === SPRM_T_DEF_TABLE) {
      const def = defTable97(operand);
      opcode(W97_DEF_TABLE);
      out.push((def.length + 1) & 0xff, (def.length + 1) >> 8, ...def);
    } else {
      const w97 = TO_WORD97.get(sprm);
      if (w97 === undefined) continue;
      opcode(w97);
      if (count !== undefined) out.push(count); // a VAR operand keeps its count
      out.push(...operand);
    }
  }
  return Uint8Array.from(out);
}

// sprmTDefTable's operand with Word 97's TCs: itcMac, the itcMac + 1 cell
// edges, then a TC80 per TC the row has. A Word 6 TC keeps only which cells are
// merged across (fFirstMerged, fMerged): merging down came with Word 97.
function defTable97(d: Uint8Array): Array<number> {
  const cols = d[0] ?? 0;
  const edgesEnd = Math.min(d.length, 1 + (cols + 1) * 2);
  const out = Array.from(d.subarray(0, edgesEnd));
  const tcs = Math.min(cols, Math.floor((d.length - edgesEnd) / TC6_SIZE));
  for (let i = 0; i < tcs; i++) {
    const at = edgesEnd + i * TC6_SIZE;
    const tc = new Array<number>(TC80_SIZE).fill(0);
    tc[0] = d[at]! & 0x03;
    for (let side = 0; side < 4; side++) {
      const brc = brc80(d[at + 2 + side * 2]! | (d[at + 3 + side * 2]! << 8));
      for (let b = 0; b < 4; b++) tc[4 + side * 4 + b] = brc[b]!;
    }
    out.push(...tc);
  }
  return out;
}

// A Word 6 BRC — dxpLineWidth (3 bits, ¾ pt each, 6 dotted and 7 dashed),
// brcType (2 bits), fShadow, ico (5 bits), dxpSpace (5 bits) — as a BRC80:
// the width in eighths of a point, the type, the ico, then dptSpace and
// fShadow. No type is no border.
function brc80(v: number): readonly [number, number, number, number] {
  const lineWidth = v & 0x07;
  const type = (v >> 3) & 0x03;
  if (type === 0) return [0, 0, 0, 0];
  const shadow = (v >> 5) & 0x01;
  const ico = (v >> 6) & 0x1f;
  const space = (v >> 11) & 0x1f;
  const brcType = lineWidth === 6 ? 6 : lineWidth === 7 ? 7 : type;
  const width = (lineWidth >= 1 && lineWidth <= 5 ? lineWidth : 1) * 6;
  return [width, brcType, ico, space | (shadow << 5)];
}

/** A Word 6 font table: each font's name and the charset its bytes are in. */
export interface Word6Fonts {
  readonly names: Array<string>;
  readonly charsets: Array<number>;
  /** What each font says of itself, by name in lower case ({@link ffnFontEntry}). */
  readonly table: Map<string, WordFontEntry>;
}

/** An FFN's `ff`, by the name a `.docx`'s `w:family` gives it: FF_DONTCARE is `auto`. */
const FFN_FAMILIES = ['auto', 'roman', 'swiss', 'modern', 'script', 'decorative'] as const;

/**
 * What a `.doc`'s font table says of one font, as a `.docx`'s says it (see
 * `wordSubstituteFont`): the family its FFN's `ff` names, its charset in
 * upper-case hex, and its alternate name where it has one. Word for Mac reads
 * a `.doc`'s entry for a font it lacks as it reads a `.docx`'s: on our own
 * probe, saved as `.doc` by Word and its FFNs patched in place under names
 * Word had not met that session, an alternate name Word has was the face
 * (Georgia, Verdana), else ff roman set Cambria and swiss or none Calibri,
 * the alternate name it lacked passed over (`.git/wip-doc-ffn`). Word itself
 * writes the face it set a font in as the alternate name.
 *
 * @param flags   The FFN's byte of prq, fTrueType and ff.
 * @param chs     Its charset.
 * @param altName Its alternate name; `''` for none.
 * @returns The entry.
 */
export function ffnFontEntry(flags: number, chs: number, altName: string): WordFontEntry {
  const family = FFN_FAMILIES[(flags >> 4) & 7];
  return {
    ...(altName !== '' ? { altName } : {}),
    ...(family !== undefined ? { family } : {}),
    charset: chs.toString(16).toUpperCase().padStart(2, '0'),
  };
}

/**
 * The Word 6 SttbfFfn: a u16 of its size, then each FFN behind a byte of its
 * length less one — a byte of flags, a u16 weight, the charset (chs), the
 * alternate name's offset into the name and the name, eight-bit and
 * NUL-terminated, the alternate name after it.
 *
 * @param wd The WordDocument stream.
 * @param fc Where the table starts.
 * @param lcb Its size.
 * @returns The fonts' names and charsets, by index, and their entries by name.
 */
export function readWord6Fonts(wd: Uint8Array, fc: number, lcb: number): Word6Fonts {
  const names: Array<string> = [];
  const charsets: Array<number> = [];
  const table = new Map<string, WordFontEntry>();
  if (lcb < 2 || fc + lcb > wd.length) return { names, charsets, table };
  const end = fc + lcb;
  const text = (from: number, to: number): string => {
    let s = '';
    for (let q = from; q < to && wd[q] !== 0; q++) s += String.fromCharCode(wd[q]!);
    return s;
  };
  let p = fc + 2;
  while (p < end) {
    const next = Math.min(end, p + 1 + wd[p]!);
    const name = text(p + 6, next);
    names.push(name);
    charsets.push(p + 4 < next ? wd[p + 4]! : DEFAULT_CHARSET);
    const key = name.trim().toLowerCase();
    if (key !== '' && !table.has(key)) {
      const ib = wd[p + 5]!;
      table.set(key, ffnFontEntry(wd[p + 1]!, wd[p + 4]!, ib > 0 ? text(p + 6 + ib, next) : ''));
    }
    p = next;
  }
  return { names, charsets, table };
}

/**
 * The header stories as Word 97 lays them out, from a Word 6 Plcfhdd: Word 6
 * writes only the stories that are there — the six footnote and endnote
 * separators the Dop's grpfIhdt names, then for each section the ones its
 * sprmSGprfIhdt names, in the same order as Word 97's six — and Word 97 writes
 * all of them, those a section has none of with no characters (which the
 * reader reads as the previous section's, as Word 6 means a missing one).
 *
 * @param cps The Word 6 Plcfhdd's CPs.
 * @param dopGrpfIhdt The Dop's grpfIhdt.
 * @param sectionGrpfIhdt Each section's grpfIhdt.
 * @returns The CPs of the Word 97 layout.
 */
export function word6HeaderCps(
  cps: ReadonlyArray<number>,
  dopGrpfIhdt: number,
  sectionGrpfIhdt: ReadonlyArray<number>,
): Array<number> {
  const out: Array<number> = [];
  let i = 0;
  const at = (): number => cps[Math.min(i, cps.length - 1)] ?? 0;
  const take = (flags: number): void => {
    for (let bit = 0; bit < 6; bit++) {
      out.push(at());
      if ((flags >> bit) & 1 && i + 1 < cps.length) i++;
    }
  };
  take(dopGrpfIhdt);
  for (const flags of sectionGrpfIhdt) take(flags);
  out.push(at());
  return out;
}

/** The Windows charset that names no code page: the language says it. */
export const DEFAULT_CHARSET = 1;
const SYMBOL_CHARSET = 2;

// Windows charset → its code page.
const CHARSET_CODE_PAGE: ReadonlyMap<number, number> = new Map([
  [0, 1252],
  [77, 10000],
  [128, 932],
  [129, 949],
  [134, 936],
  [136, 950],
  [161, 1253],
  [162, 1254],
  [163, 1258],
  [177, 1255],
  [178, 1256],
  [186, 1257],
  [204, 1251],
  [222, 874],
  [238, 1250],
]);

// The primary language of a lid → the Windows code page of its script.
const LANGUAGE_CODE_PAGE: ReadonlyMap<number, number> = new Map([
  [0x01, 1256], // Arabic
  [0x02, 1251], // Bulgarian
  [0x04, 936], // Chinese (950 for Taiwan and Hong Kong)
  [0x05, 1250], // Czech
  [0x08, 1253], // Greek
  [0x0d, 1255], // Hebrew
  [0x0e, 1250], // Hungarian
  [0x11, 932], // Japanese
  [0x12, 949], // Korean
  [0x15, 1250], // Polish
  [0x18, 1250], // Romanian
  [0x19, 1251], // Russian
  [0x1a, 1250], // Croatian (1251 for Serbian in Cyrillic)
  [0x1b, 1250], // Slovak
  [0x1c, 1250], // Albanian
  [0x1e, 874], // Thai
  [0x1f, 1254], // Turkish
  [0x20, 1256], // Urdu
  [0x22, 1251], // Ukrainian
  [0x23, 1251], // Belarusian
  [0x24, 1250], // Slovenian
  [0x25, 1257], // Estonian
  [0x26, 1257], // Latvian
  [0x27, 1257], // Lithuanian
  [0x29, 1256], // Farsi
  [0x2a, 1258], // Vietnamese
  [0x2f, 1251], // Macedonian
  [0x3f, 1251], // Kazakh
  [0x44, 1251], // Tatar
]);

/**
 * The code page a run's bytes are in: its charset's, where the charset names
 * one; else its language's; else Windows-1252. A Symbol font's bytes are read
 * as Windows-1252, as the Word 97 reader reads them.
 *
 * @param charset The Windows charset of the run's font, or of sprmCChs.
 * @param lid The run's language.
 * @returns The code page.
 */
export function word6CodePage(charset: number | undefined, lid: number | undefined): number {
  if (charset === SYMBOL_CHARSET) return 1252;
  const byCharset = charset !== undefined ? CHARSET_CODE_PAGE.get(charset) : undefined;
  if (byCharset !== undefined) return byCharset;
  if (lid === undefined) return 1252;
  if (lid === 0x0404 || lid === 0x0c04 || lid === 0x1404) return 950;
  if (lid === 0x0c1a) return 1251;
  return LANGUAGE_CODE_PAGE.get(lid & 0x3ff) ?? 1252;
}

const ENCODING_LABEL: ReadonlyMap<number, string> = new Map([
  [874, 'windows-874'],
  [932, 'shift_jis'],
  [936, 'gbk'],
  [949, 'euc-kr'],
  [950, 'big5'],
  [10000, 'macintosh'],
  ...[1250, 1251, 1252, 1253, 1254, 1255, 1256, 1257, 1258].map(
    (cp) => [cp, `windows-${cp}`] as [number, string],
  ),
]);

/** How the bytes of one code page read: one at a time, or a lead byte and the next. */
export interface ByteDecoder {
  /** Whether the byte starts a two-byte character. */
  readonly lead: (b: number) => boolean;
  /** A two-byte character, or -1 where the pair is none. */
  readonly pair: (b0: number, b1: number) => number;
  /** A one-byte character. */
  readonly single: (b: number) => number;
}

const decoders = new Map<number, ByteDecoder>();

// Windows-1252 over 0x80–0x9F, Latin-1 above: what a byte a code page leaves
// undefined, or a runtime without that code page, reads as.
const CP1252_HIGH = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152,
  0x8d, 0x17d, 0x8f, 0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122,
  0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
];
const cp1252 = (b: number): number => (b >= 0x80 && b <= 0x9f ? CP1252_HIGH[b - 0x80]! : b);

/**
 * The decoder of a code page, made once: a TextDecoder's reading of the 256
 * bytes for a one-byte code page, and of each pair for a two-byte one.
 *
 * @param codePage The Windows code page.
 * @returns Its {@link ByteDecoder}.
 */
export function byteDecoder(codePage: number): ByteDecoder {
  const hit = decoders.get(codePage);
  if (hit) return hit;
  const label = ENCODING_LABEL.get(codePage);
  let decoder: TextDecoder | undefined;
  try {
    decoder = label && codePage !== 1252 ? new TextDecoder(label) : undefined;
  } catch {
    decoder = undefined; // a runtime without that code page
  }
  let made: ByteDecoder;
  const none = (): boolean => false;
  if (!decoder) {
    made = { lead: none, pair: () => -1, single: cp1252 };
  } else if (codePage === 932 || codePage === 936 || codePage === 949 || codePage === 950) {
    const sjis = codePage === 932;
    const dbcs = decoder;
    made = {
      lead: (b) =>
        sjis ? (b >= 0x81 && b <= 0x9f) || (b >= 0xe0 && b <= 0xfc) : b >= 0x81 && b <= 0xfe,
      pair: (b0, b1) => {
        const s = dbcs.decode(Uint8Array.of(b0, b1));
        return s.length === 1 && s !== '�' ? s.charCodeAt(0) : -1;
      },
      // A byte that is no lead: ASCII, or Shift-JIS's half-width katakana.
      single: (b) => {
        const s = dbcs.decode(Uint8Array.of(b));
        return s.length === 1 && s !== '�' ? s.charCodeAt(0) : cp1252(b);
      },
    };
  } else {
    const all = decoder.decode(Uint8Array.from({ length: 256 }, (_, i) => i));
    const table = Array.from(all, (ch, i) => (ch === '�' ? cp1252(i) : ch.charCodeAt(0)));
    made = {
      lead: none,
      pair: () => -1,
      single: (b) => (table.length === 256 ? table[b]! : cp1252(b)),
    };
  }
  decoders.set(codePage, made);
  return made;
}
