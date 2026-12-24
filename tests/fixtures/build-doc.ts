// Minimal Word 97–2003 `.doc` builder for tests — packs a `WordDocument` stream
// (the FIB fields the reader needs, the piece text and optional CHPX/PAPX FKP
// pages) and a table stream (the CLX piece table plus optional PlcBteChpx /
// PlcBtePapx bin tables) into a CFB container, so the `.doc` reader has a
// deterministic input without a checked-in binary. Mirrors build-xls.ts: it
// writes exactly the bytes doc-text.ts reads back (FibBase offsets, PlcPcd,
// FcCompressed, FKP, sprm), so the round trip validates the offset / compression
// / formatting logic rather than restating it.
//
// CHPX/PAPX formatting is synthesised against the FIRST piece's FC mapping, so
// tests that pass `formatRuns` / `paraRuns` use a single piece (enough to
// exercise the reader's FKP → sprm → FC→CP path; the reader handles multi-piece).

import { buildCfb } from './build-cfb';

export interface DocPiece {
  readonly text: string;
  // true → stored as 8-bit Windows-1252 ("compressed"); false → 16-bit UTF-16LE.
  readonly compressed: boolean;
}

// A run of character formatting over `length` characters of the document text.
export interface DocFormatRun {
  readonly length: number;
  // On, off, or a toggle operand as Word stores it: 0x80 as the style, 0x81 its opposite.
  readonly bold?: boolean | number;
  readonly italic?: boolean | number;
  readonly charStyle?: number; // sprmCIstd — the run's character style
  readonly underlineKul?: number; // Word `kul` code (0 = none, 1 = single, …)
  readonly sizeHalfPts?: number; // font size in half-points
  // The fonts, each an index into the font table (`fonts`): of ASCII characters
  // (sprmCRgFtc0), East Asian ones (sprmCRgFtc1), the others (sprmCRgFtc2) and
  // complex-script ones (sprmCFtcBi).
  readonly fontAscii?: number;
  readonly fontEastAsia?: number;
  readonly fontOther?: number;
  readonly fontBi?: number;
  // The run is right-to-left (sprmCFBiDi) / complex script whole (sprmCFComplexScripts).
  readonly rtl?: boolean | number;
  readonly complexScript?: boolean | number;
  // Bold, italic and the size of a run so marked: sprmCFBoldBi, sprmCFItalicBi
  // (toggles as bold is) and sprmCHpsBi (half-points).
  readonly boldBi?: boolean | number;
  readonly italicBi?: boolean | number;
  readonly sizeBiHalfPts?: number;
  // The run's language, a LCID: sprmCRgLid0, and sprmCRgLid0_80 (written before
  // it, as Word 2000 on writes both); the language of its East Asian text,
  // sprmCRgLid1; the language of its complex-script text, sprmCLidBi.
  readonly lid?: number;
  readonly lid80?: number;
  readonly lidEastAsia?: number;
  readonly lidBi?: number;
  readonly picOffset?: number; // a picture: sprmCFSpec + sprmCPicLocation → Data offset
  // A symbol character, the docx w:sym: sprmCSymbol, the font (an index into
  // `fonts`) and its code there; the text holds a `(` where it stands.
  readonly symbol?: { readonly font: number; readonly code: number };
  // Text colour: sprmCCv (a 6-hex COLORREF, or 'auto') and the older sprmCIco
  // (an index into the 16-colour palette, 0 = auto); Word writes both.
  readonly colorCv?: string;
  readonly colorIco?: number;
  readonly highlightIco?: number; // sprmCHighlight — palette index, 0 = none
  readonly shadingFill?: string; // sprmCShd — a solid fill (cvBack), 6-hex
  readonly strike?: boolean | number; // sprmCFStrike, a toggle as bold is
  readonly caps?: boolean | number; // sprmCFCaps
  readonly smallCaps?: boolean | number; // sprmCFSmallCaps
  readonly vanish?: boolean | number; // sprmCFVanish — hidden text
  readonly deleted?: boolean | number; // sprmCFRMarkDel — a tracked change's deletion
  readonly inserted?: boolean | number; // sprmCFRMarkIns — and its insertion
  readonly webHidden?: boolean; // sprmCFWebHidden
  readonly specVanish?: boolean; // sprmCFSpecVanish — a style separator's mark
  readonly iss?: number; // sprmCIss — 0 baseline, 1 superscript, 2 subscript
  readonly hpsPos?: number; // sprmCHpsPos — the text raised, in signed half-points
  readonly dxaSpaceTwips?: number; // sprmCDxaSpace — signed twips after each character
  readonly charScale?: number; // sprmCCharScale — percent of each character's width
  readonly kernHalfPts?: number; // sprmCHpsKern — the least size kerned, 0 for none
}

// A paragraph's formatting, over its `length` characters (including the CR / cell
// mark that terminates it).
export interface DocParaFormat {
  readonly length: number;
  // sprmPJc80: 0 left, 1 center, 2 right, 3 both, 4 distribute — the side of the
  // page, left and right swapped in a right-to-left paragraph.
  readonly jc?: number;
  // sprmPJc: the same codes, left and right the start and the end of the line.
  readonly jcLogical?: number;
  readonly bidi?: boolean; // sprmPFBiDi — the paragraph runs right to left
  readonly indentLeftTwips?: number;
  readonly indentRightTwips?: number;
  readonly indentFirstTwips?: number; // signed (negative = hanging)
  readonly spaceBeforeTwips?: number;
  readonly spaceAfterTwips?: number;
  readonly spaceBeforeAuto?: boolean; // sprmPFDyaBeforeAuto
  readonly spaceAfterAuto?: boolean; // sprmPFDyaAfterAuto
  readonly contextualSpacing?: boolean; // sprmPFContextualSpacing
  readonly spaceBesideLatin?: boolean; // sprmPFAutoSpaceDE
  readonly spaceBesideDigits?: boolean; // sprmPFAutoSpaceDN
  readonly noLineNumbers?: boolean; // sprmPFNoLineNumb
  // sprmPDyaLine — an LSPD: 240ths of a line with `multiple`, else twips (at
  // least, or exactly when negative).
  readonly lineSpacing?: { readonly dyaLine: number; readonly multiple?: boolean };
  readonly inTable?: boolean; // sprmPFInTable — the paragraph is a table cell
  readonly rowEnd?: boolean; // sprmPFTtp — the row's terminating paragraph
  readonly widowControl?: boolean; // sprmPFWidowControl
  readonly keepNext?: boolean; // sprmPFKeepFollow
  readonly keepLines?: boolean; // sprmPFKeep
  readonly pageBreakBefore?: boolean; // sprmPFPageBreakBefore
  readonly outlineLevel?: number; // sprmPOutLvl — 0–8 the zero-based level, 9 body text
  // The paragraph's text frame, each sprm's operand as Word writes it:
  // sprmPPc (the PositionCodeOperand byte), sprmPDxaAbs/sprmPDyaAbs (XAS/YAS),
  // sprmPDxaWidth, sprmPWHeightAbs, sprmPWr, sprmPDxaFromText/sprmPDyaFromText
  // and sprmPDcs.
  readonly frame?: {
    readonly pc?: number;
    readonly xas?: number;
    readonly yas?: number;
    readonly widthTwips?: number;
    readonly heightAbs?: number;
    readonly wr?: number;
    readonly hSpaceTwips?: number;
    readonly vSpaceTwips?: number;
    readonly dcs?: number;
    readonly textFlow?: number; // sprmPFrameTextFlow
  };
  // The paragraph's shading as Word writes it: `shd80` a Shd80 (icoFore,
  // icoBack << 5, ipat << 10) for sprmPShd80; `shd` the cvFore and cvBack
  // COLORREFs (0xFF000000 for auto) and the ipat of a Shd for sprmPShd.
  readonly shd80?: number;
  readonly shd?: { readonly fore: number; readonly back: number; readonly ipat: number };
  // The paragraph's rules as Word writes them: `brc80` a Brc80 per side for
  // sprmPBrcTop80…sprmPBrcBetween80 (dptSpace in points, `nil` for brcNil),
  // `brc` a Brc per side for sprmPBrcTop…sprmPBrcBetween (cv a COLORREF).
  readonly brc80?: { readonly [K in DocParaSide]?: DocParaBrc80Input };
  readonly brc?: { readonly [K in DocParaSide]?: DocParaBrcInput };
  readonly cellEdgesTwips?: ReadonlyArray<number>; // sprmTDefTable cell boundaries
  // Per-cell TC80 descriptors (DOC-11): borders (each a Brc80) + vertical merge.
  readonly cellTc?: ReadonlyArray<{
    readonly borders?: {
      readonly top?: DocBrcInput;
      readonly left?: DocBrcInput;
      readonly bottom?: DocBrcInput;
      readonly right?: DocBrcInput;
    };
    readonly vMerge?: 'restart' | 'continue';
    // Word 97's horizontal merge: the first cell of a run (fFirstMerged) and the
    // cells merged into it (fMerged).
    readonly hMerge?: 'first' | 'merged';
    readonly textFlow?: number; // tcgrf bits 2–4
  }>;
  // sprmTCellBrcType — each cell's four border types (top, left, bottom, right),
  // cell after cell; the cells past the end are left out, as Word does.
  readonly cellBrcTypes?: ReadonlyArray<readonly [number, number, number, number]>;
  readonly cellTextFlows?: ReadonlyArray<readonly [number, number, number]>; // sprmTTextFlow: itcFirst, itcLim, tf
  readonly rowHeader?: boolean; // sprmTTableHeader — the row repeats on each page
  readonly rowCantSplit?: boolean; // sprmTFCantSplit
  readonly rowHeightTwips?: number; // sprmTDyaRowHeight — negative = exact
  // Per-cell background fill (sprmTDefTableShd): a 6-hex colour, or undefined for an
  // auto (no-fill) cell. Indexed parallel to cellTc.
  readonly cellShadings?: ReadonlyArray<string | undefined>;
  readonly listIlfo?: number; // sprmPIlfo — list override (>0 ⇒ a list item)
  readonly listIlvl?: number; // sprmPIlvl — list level
  readonly istd?: number; // the paragraph's style (the istd before its grpprl)
  // Custom tab stops (§2.6.2), written first in the grpprl so the sprms after
  // them are read only if its operand is skipped by its true length: a
  // sprmPChgTabsPapx deleting the stops at `del` and adding `add` (position in
  // twips, TabJC, TabLC); with `close` (one per deletion), a sprmPChgTabs whose
  // deletions take out the stops that near, and with `cb255` its operand says
  // its size is to be counted (cb 255).
  readonly tabs?: DocTabsChange;
}

// One tab sprm of a fixture paragraph or style.
export interface DocTabsChange {
  readonly del?: ReadonlyArray<number>;
  readonly add?: ReadonlyArray<{
    readonly pos: number;
    readonly jc?: number;
    readonly tlc?: number;
  }>;
  readonly close?: ReadonlyArray<number>;
  readonly cb255?: boolean;
}

// One level of a fixture list: its LVLF, the paragraph and character sprms its
// items take (grpprlPapx: the indents, as sprmPDxaLeft80 / sprmPDxaLeft1_80, or
// with `indent2000` as the Word 2000 sprmPDxaLeft / sprmPDxaLeft1; grpprlChpx:
// sprmCFBold for its number), and its number text.
export interface DocListLevel {
  readonly nfc: number;
  readonly iStartAt?: number;
  readonly xst: ReadonlyArray<number>;
  readonly follow?: number; // LVLF.ixchFollow — 0 tab (the default), 1 space, 2 nothing
  readonly indentLeftTwips?: number;
  readonly indentFirstTwips?: number; // signed (negative = hanging)
  readonly indent2000?: boolean;
  readonly markerBold?: boolean;
  readonly legal?: boolean; // LVLF.fLegal
  readonly restartLim?: number; // LVLF.ilvlRestartLim, with fNoRestart set
}

// One LFOLVL of a fixture LFO: `startAt` sets fStartAt with that iStartAt,
// `lvl` sets fFormatting and the LVL after it. The bits Word leaves set above
// fFormatting (grfhic and unused) are set too, as 53379.doc's LFO 66 has them.
export interface DocLfoLevelInput {
  readonly ilvl: number;
  readonly startAt?: number;
  readonly lvl?: DocListLevel;
}

// A fixture LFO: the lsid of its list, or that and its LFOLVL overrides.
export type DocLfoInput =
  | number
  | { readonly lsid: number; readonly overrides?: ReadonlyArray<DocLfoLevelInput> };

// A paragraph's sides, in the order of their sprms.
type DocParaSide = 'top' | 'left' | 'bottom' | 'right' | 'between';
const DOC_PARA_SIDES: ReadonlyArray<DocParaSide> = ['top', 'left', 'bottom', 'right', 'between'];

// One paragraph Brc80: width (⅛ pt), brcType, Ico and dptSpace (points), or
// brcNil (0xFFFFFFFF).
type DocParaBrc80Input =
  | 'nil'
  | {
      readonly width: number;
      readonly brcType: number;
      readonly ico?: number;
      readonly space?: number;
      readonly shadow?: boolean;
    };

// One paragraph Brc: a COLORREF, width (⅛ pt), brcType and dptSpace (points).
interface DocParaBrcInput {
  readonly cv: number;
  readonly width: number;
  readonly brcType: number;
  readonly space?: number;
  readonly shadow?: boolean;
}

// One Brc80 edge for the fixture: width in eighths of a point, brcType (1 single /
// 3 double), and the Ico colour index.
interface DocBrcInput {
  readonly widthEighthPt?: number;
  readonly brcType?: number;
  readonly ico?: number;
}

// A drawn object of the fixture ([MS-ODRAW]), anchored by an FSPA at the 0x08
// character at `cp` over `rectTwips` (left, top, right, bottom). Its shape is
// of MSOSPT `type` with the simple FOPT properties `props` (id, value) and the
// FSP flags `fspFlags` over fHaveAnchor and fHaveSpt; `fspaFlags` are the
// FSPA's (bx, by, wr …), the page and no wrap unless given. A text box's
// `text` is its story, each paragraph ending in a CR, and gives it its lTxid.
// A `group` is a box in its own coordinates and the members laid out in it.
/** A property of a shape by its id: a number, or a complex one, a string or its bytes. */
export type DocShapeProp = readonly [number, number | string | Uint8Array];

export interface DocShapeInput {
  readonly cp: number;
  readonly rectTwips: readonly [number, number, number, number];
  readonly type: number;
  readonly props?: ReadonlyArray<DocShapeProp>;
  readonly fspFlags?: number;
  readonly fspaFlags?: number;
  readonly text?: string;
  readonly group?: {
    readonly box: readonly [number, number, number, number];
    readonly members: ReadonlyArray<DocShapeMemberInput>;
  };
}

// A group's member: its rectangle in the group's box, and its shape.
export interface DocShapeMemberInput {
  readonly anchor: readonly [number, number, number, number];
  readonly type: number;
  readonly props?: ReadonlyArray<DocShapeProp>;
  readonly fspFlags?: number;
  readonly text?: string;
}

// Where piece text starts in the WordDocument stream — past every FIB field the
// fixtures write (fibRgFcLcb97 runs to 0x382: the list tables at 0x2E2, the text
// box stories at 0x25A).
const TEXT_BASE = 0x400;
const FKP_SIZE = 512;

export function buildDoc(
  pieces: ReadonlyArray<DocPiece>,
  opts: {
    readonly whichTable?: '0Table' | '1Table';
    readonly encrypted?: boolean;
    readonly formatRuns?: ReadonlyArray<DocFormatRun>;
    readonly paraRuns?: ReadonlyArray<DocParaFormat>;
    // First section's page size in twips → a SEP (sprmSXaPage/sprmSYaPage) plus
    // the PlcfSed that points at it. Landscape is just width > height.
    readonly pageSizeTwips?: { readonly width: number; readonly height: number };
    // The main text's sections, in order: each `length` characters long, counting
    // the section mark (0x0C) every section but the last ends with, and starting
    // as `bkc` says (sprmSBkc: 0 continuous, 2 new page, 3 even, 4 odd page). Each
    // gets its own SEP, with its own page size or else `pageSizeTwips`, and the
    // margins it states (twips; top and bottom signed, as Word stores them).
    readonly sections?: ReadonlyArray<{
      readonly length: number;
      readonly bkc?: number;
      readonly pageSizeTwips?: { readonly width: number; readonly height: number };
      readonly marginsTwips?: DocSepMargins;
      readonly titlePage?: boolean; // sprmSFTitlePage
      // sprmSNfcPgn (the MSONFC of its page numbers) and, with restartAt,
      // sprmSFPgnRestart + sprmSPgnStart97 (the number its first page is given).
      readonly pageNumbers?: { readonly nfc?: number; readonly restartAt?: number };
      // sprmSNfcFtnRef / sprmSNfcEdnRef: the MSONFC its footnotes and endnotes print in;
      // sprmSNFtn / sprmSNEdn the number they start at, sprmSRncFtn / sprmSRncEdn where
      // their count starts again (0 never, 1 at the section, 2 on each page).
      readonly noteNumbers?: DocNoteNumbers;
      // Further sprms, as raw bytes, written after the rest of the section's SEP.
      readonly sprms?: Uint8Array;
    }>;
    readonly data?: Uint8Array; // the Data stream (embedded pictures: see buildPicf)
    // The header/footer stories: one set for the first section, or one per section.
    // An absent story has no characters, which a later section reads as the
    // previous section's; an empty string is a story of one empty paragraph.
    readonly headerFooter?: DocBands | ReadonlyArray<DocBands>;
    readonly facingPages?: boolean; // Dop.fFacingPages — even pages have their own bands
    readonly dxaTab?: number; // Dop.dxaTab — the automatic tab stops' interval, in twips
    // The byte of Dop2000's Copts after its Copts80: bit 1 fFtnLayoutLikeWW8, bit 2
    // fDontUseHTMLParagraphAutoSpacing. Without it the Dop is as short as Word 97's.
    readonly copts?: number;
    // List tables (DOC-10): `lfos` maps each 1-based ilfo to a list's lsid; `lstfs`
    // gives each list its levels (nfc + iStartAt + the xst number-text code units
    // + the ixchFollow after it).
    // The style sheet (STSH): each style at its istd, based on `base`, with the
    // paragraph and run properties it gives.
    readonly styles?: ReadonlyArray<DocStyleDef>;
    // The style sheet's default fonts (Stshi ftcAsci, ftcFE, ftcOther, and the
    // ftcBi after them, which lengthens the Stshi to 20 bytes), as font indices.
    readonly styleFonts?: {
      readonly ascii?: number;
      readonly eastAsia?: number;
      readonly other?: number;
      readonly bi?: number;
    };
    // The font table (SttbfFfn): each font's name, at its index.
    readonly fonts?: ReadonlyArray<string>;
    // Floating shapes and text boxes (see DocShapeInput), in CP order; the
    // main text holds a 0x08 character at each one's CP.
    readonly shapes?: ReadonlyArray<DocShapeInput>;
    // The PNG pictures the shapes name by pib (0x0104), counted from 1.
    readonly pictures?: ReadonlyArray<Uint8Array>;
    readonly lists?: {
      readonly lfos: ReadonlyArray<DocLfoInput>;
      readonly lstfs: ReadonlyArray<{
        readonly lsid: number;
        readonly simple?: boolean;
        readonly levels: ReadonlyArray<DocListLevel>;
      }>;
    };
  } = {},
): Uint8Array {
  const whichTable = opts.whichTable ?? '1Table';

  // Lay each piece's bytes into the WordDocument stream from TEXT_BASE, keeping
  // every piece 2-byte aligned (UTF-16 needs it; the compressed offset is halved).
  let cursor = TEXT_BASE;
  const placed: Array<{ offset: number; bytes: Uint8Array; chars: number; compressed: boolean }> =
    [];
  for (const p of pieces) {
    if (cursor % 2 !== 0) cursor++;
    const bytes = p.compressed ? encodeCp1252(p.text) : encodeUtf16(p.text);
    placed.push({ offset: cursor, bytes, chars: p.text.length, compressed: p.compressed });
    cursor += bytes.length;
  }
  const mainChars = placed.reduce((sum, p) => sum + p.chars, 0);

  // Optional header/footer stories: appended after the main text so they sit at
  // CP ≥ ccpText, with a PlcfHdd dividing them.
  let headerCps: Array<number> | undefined;
  let headerChars = 0;
  if (opts.headerFooter) {
    const story = buildHeaderStream(
      Array.isArray(opts.headerFooter) ? opts.headerFooter : [opts.headerFooter],
    );
    headerCps = story.cps;
    if (cursor % 2 !== 0) cursor++;
    const bytes = encodeUtf16(story.text);
    placed.push({ offset: cursor, bytes, chars: story.text.length, compressed: false });
    headerChars = story.text.length;
    cursor += bytes.length;
  }
  // The text boxes' stories: after the header story, each paragraph ending in
  // a CR, and one more CR closing the last (the PlcftxbxTxt's dummy entry).
  const drawings = opts.shapes ? buildDrawings(opts.shapes, mainChars, opts.pictures) : undefined;
  if (drawings && drawings.storyText.length > 0) {
    if (cursor % 2 !== 0) cursor++;
    const bytes = encodeUtf16(drawings.storyText);
    placed.push({ offset: cursor, bytes, chars: drawings.storyText.length, compressed: false });
    cursor += bytes.length;
  }
  const totalChars = placed.reduce((sum, p) => sum + p.chars, 0);

  // PlcPcd: (n+1) character positions then n 8-byte Pcds.
  const n = placed.length;
  const plc = new Uint8Array((n + 1) * 4 + n * 8);
  const pv = new DataView(plc.buffer);
  let cpAcc = 0;
  pv.setUint32(0, 0, true);
  for (let i = 0; i < n; i++) {
    cpAcc += placed[i]!.chars;
    pv.setUint32((i + 1) * 4, cpAcc, true);
  }
  const pcdBase = (n + 1) * 4;
  for (let i = 0; i < n; i++) {
    const pc = placed[i]!;
    // FcCompressed: bit 30 = fCompressed; for a compressed piece the stored fc is
    // twice the byte offset (the reader halves it).
    const fc = pc.compressed ? (0x40000000 | (pc.offset * 2)) >>> 0 : pc.offset;
    pv.setUint16(pcdBase + i * 8, 0, true); // Pcd flags
    pv.setUint32(pcdBase + i * 8 + 2, fc, true); // FcCompressed
    pv.setUint16(pcdBase + i * 8 + 6, 0, true); // prm
  }

  // CLX: a lone Pcdt (clxt 0x02, u32 length, PlcPcd) — no property modifiers.
  const clx = new Uint8Array(5 + plc.length);
  clx[0] = 0x02;
  new DataView(clx.buffer).setUint32(1, plc.length, true);
  clx.set(plc, 5);

  // Append FKP pages (in the WordDocument stream, 512-aligned, after the text)
  // and bin tables (in the table stream, 4-aligned, after the CLX). Each FKP page
  // is named by a one-entry PlcBte that points at it.
  const first = placed[0];
  const step = first?.compressed ? 1 : 2;
  const fkpPages: Array<{ offset: number; page: Uint8Array }> = [];
  const binTables: Array<{ offset: number; data: Uint8Array }> = [];
  const fibFields: Array<{ fc: number; off: number; lcb: number }> = [];
  let wdEnd = cursor;
  let tableEnd = clx.length;

  const addFkp = (page: Uint8Array): number => {
    const offset = Math.ceil(wdEnd / FKP_SIZE) * FKP_SIZE;
    fkpPages.push({ offset, page });
    wdEnd = offset + FKP_SIZE;
    return offset / FKP_SIZE;
  };
  const addBinTable = (data: Uint8Array): number => {
    const offset = Math.ceil(tableEnd / 4) * 4;
    binTables.push({ offset, data });
    tableEnd = offset + data.length;
    return offset;
  };
  const addBte = (page: Uint8Array, fcFieldOff: number): void => {
    const pageNumber = addFkp(page);
    const bte = buildPlcBte(first!.offset, first!.offset + totalChars * step, pageNumber);
    const tableOff = addBinTable(bte);
    fibFields.push({ fc: fcFieldOff, off: tableOff, lcb: bte.length });
  };

  if (first && opts.formatRuns && opts.formatRuns.length > 0) {
    addBte(buildChpxFkp(first.offset, step, opts.formatRuns), 0xfa);
  }
  if (first && opts.paraRuns && opts.paraRuns.length > 0) {
    addBte(buildPapxFkp(first.offset, step, opts.paraRuns), 0x102);
  }
  if (headerCps) {
    const plcfHdd = new Uint8Array(headerCps.length * 4);
    const hv = new DataView(plcfHdd.buffer);
    headerCps.forEach((cp, i) => hv.setUint32(i * 4, cp, true));
    fibFields.push({ fc: 0xf2, off: addBinTable(plcfHdd), lcb: plcfHdd.length }); // PlcfHdd
  }
  if (opts.facingPages || opts.dxaTab !== undefined || opts.copts !== undefined) {
    // A Dop of its first bits only: fFacingPages is bit 0 of byte 0. With a
    // dxaTab it runs on to the u16 at byte 10, past copts60.
    const dop = new Uint8Array(opts.copts !== undefined ? 544 : opts.dxaTab !== undefined ? 12 : 4);
    if (opts.copts !== undefined) dop[512] = opts.copts;
    if (opts.facingPages) dop[0] = 0x01;
    if (opts.dxaTab !== undefined) {
      dop[10] = opts.dxaTab & 0xff;
      dop[11] = opts.dxaTab >> 8;
    }
    fibFields.push({ fc: 0x192, off: addBinTable(dop), lcb: dop.length }); // fcDop/lcbDop
  }
  if (opts.styles) {
    const stsh = buildStsh(opts.styles, opts.styleFonts);
    fibFields.push({ fc: 0xa2, off: addBinTable(stsh), lcb: stsh.length }); // fcStshf/lcbStshf
  }
  if (opts.fonts) {
    const sttbfFfn = buildSttbfFfn(opts.fonts);
    fibFields.push({ fc: 0x112, off: addBinTable(sttbfFfn), lcb: sttbfFfn.length }); // fcSttbfFfn
  }
  if (drawings) {
    fibFields.push({ fc: 0x1da, off: addBinTable(drawings.plcSpa), lcb: drawings.plcSpa.length }); // fcPlcSpaMom
    fibFields.push({ fc: 0x22a, off: addBinTable(drawings.content), lcb: drawings.content.length }); // fcDggInfo
    if (drawings.plcTxbx) {
      fibFields.push({
        fc: 0x25a,
        off: addBinTable(drawings.plcTxbx),
        lcb: drawings.plcTxbx.length,
      }); // fcPlcftxbxTxt
    }
  }
  if (opts.lists) {
    const { plfLst, lcbLstfs, plfLfo } = buildListTables(opts.lists);
    fibFields.push({ fc: 0x2e2, off: addBinTable(plfLst), lcb: lcbLstfs }); // fcPlfLst/lcbPlfLst
    fibFields.push({ fc: 0x2ea, off: addBinTable(plfLfo), lcb: plfLfo.length }); // fcPlfLfo/lcb
  }

  // Sections (F4): a Sepx per section (sprmSBkc, and sprmSXaPage/sprmSYaPage
  // for the page size) appended to the WordDocument stream, addressed by a
  // PlcfSed in the table stream. A page size alone makes one section.
  const sections = opts.sections ?? (opts.pageSizeTwips ? [{ length: mainChars }] : []);
  const sepxs: Array<{ offset: number; bytes: Uint8Array }> = [];
  if (sections.length > 0) {
    // PlcfSed: n+1 CPs (0, then each section's end) then n 12-byte SEDs.
    const plcfSed = new Uint8Array((sections.length + 1) * 4 + sections.length * 12);
    const sv = new DataView(plcfSed.buffer);
    let cp = 0;
    sections.forEach((section, i) => {
      const grpprl = buildSepGrpprl(
        section.bkc,
        section.pageSizeTwips ?? opts.pageSizeTwips,
        section.marginsTwips,
        section.titlePage,
        section.pageNumbers,
        section.noteNumbers,
        section.sprms,
      );
      const sepxBytes = new Uint8Array(2 + grpprl.length); // cb + grpprl
      new DataView(sepxBytes.buffer).setUint16(0, grpprl.length, true);
      sepxBytes.set(grpprl, 2);
      const sed = (sections.length + 1) * 4 + i * 12;
      sv.setUint32(sed + 2, wdEnd, true); // SED.fcSepx
      sv.setUint32(sed + 8, 0xffffffff, true); // SED.fcMpr (none)
      sepxs.push({ offset: wdEnd, bytes: sepxBytes });
      wdEnd += sepxBytes.length;
      cp += section.length;
      sv.setUint32((i + 1) * 4, cp, true);
    });
    fibFields.push({ fc: 0xca, off: addBinTable(plcfSed), lcb: plcfSed.length }); // fcPlcfSed/lcb
  }

  // Assemble the table stream: CLX then the bin tables.
  const table = new Uint8Array(tableEnd);
  table.set(clx, 0);
  for (const b of binTables) table.set(b.data, b.offset);

  // Assemble the WordDocument stream: FIB fields, piece bytes, FKP pages.
  const wd = new Uint8Array(wdEnd);
  const wv = new DataView(wd.buffer);
  wv.setUint16(0x00, 0xa5ec, true); // wIdent
  wv.setUint16(0x02, 0x00c1, true); // nFib (Word 97)
  wv.setUint16(
    0x0a,
    (whichTable === '1Table' ? 0x0200 : 0x0000) | (opts.encrypted ? 0x0100 : 0x0000),
    true,
  ); // fWhichTblStm | fEncrypted
  wv.setUint32(0x4c, mainChars, true); // ccpText (the header story sits past it)
  if (headerCps) {
    wv.setUint32(0x50, 0, true); // ccpFtn (no footnotes)
    wv.setUint32(0x54, headerChars, true); // ccpHdd
  }
  if (drawings) wv.setUint32(0x64, drawings.storyText.length, true); // ccpTxbx
  for (const f of fibFields) {
    wv.setUint32(f.fc, f.off, true); // fcPlcfBte{Chpx,Papx}
    wv.setUint32(f.fc + 4, f.lcb, true); // lcbPlcfBte{Chpx,Papx}
  }
  wv.setUint32(0x1a2, 0, true); // fcClx — CLX at offset 0 of the table stream
  wv.setUint32(0x1a6, clx.length, true); // lcbClx
  for (const p of placed) wd.set(p.bytes, p.offset);
  for (const f of fkpPages) wd.set(f.page, f.offset);
  for (const sepx of sepxs) wd.set(sepx.bytes, sepx.offset);

  return buildCfb([
    { name: 'WordDocument', data: wd },
    { name: whichTable, data: table },
    ...(opts.data ? [{ name: 'Data', data: opts.data }] : []),
  ]);
}

// An OfficeArtFOPT: a shape's properties.
export function buildFopt(props: ReadonlyArray<DocShapeProp>): Uint8Array {
  const fixed = new Uint8Array(props.length * 6);
  const v = new DataView(fixed.buffer);
  // A string is written after the array, in UTF-16 with its NUL: the property
  // holds how long it is. So are bytes, as they come.
  const strings: Array<Uint8Array> = [];
  props.forEach(([id, value], i) => {
    if (value instanceof Uint8Array) {
      v.setUint16(i * 6, id | 0x8000, true);
      v.setUint32(i * 6 + 2, value.length, true);
      strings.push(value);
      return;
    }
    const complex = typeof value === 'string';
    v.setUint16(i * 6, complex ? id | 0x8000 : id, true);
    v.setUint32(i * 6 + 2, complex ? (value.length + 1) * 2 : value >>> 0, true);
    if (complex) {
      const units = new Uint8Array((value.length + 1) * 2);
      const u = new DataView(units.buffer);
      [...value].forEach((_, k) => u.setUint16(k * 2, value.charCodeAt(k), true));
      strings.push(units);
    }
  });
  const body = concatParts([fixed, ...strings]);
  return artRecord(3, props.length, 0xf00b, body);
}

// The drawings of `shapes`: the PlcSpaMom (n+1 CPs, then n 26-byte FSPAs), the
// OfficeArtContent (a drawing group of the pictures alone, then drawing 0: a patriarch and
// each shape, a group as an SpgrContainer of its own shape and its members'),
// and the text boxes' stories with the PlcftxbxTxt that divides them.
function buildDrawings(
  shapes: ReadonlyArray<DocShapeInput>,
  mainChars: number,
  pictures: ReadonlyArray<Uint8Array> = [],
): { plcSpa: Uint8Array; content: Uint8Array; plcTxbx?: Uint8Array; storyText: string } {
  const stories: Array<{ text: string; spid: number }> = [];
  let nextSpid = 1026;
  const optFor = (
    spid: number,
    props: ReadonlyArray<DocShapeProp> | undefined,
    text: string | undefined,
  ): Uint8Array => {
    const all = [...(props ?? [])];
    if (text !== undefined) {
      stories.push({ text, spid });
      all.unshift([0x0080, stories.length << 16]); // lTxid: the story, counted from 1
    }
    return buildFopt(all);
  };
  const fsp = (type: number, spid: number, flags: number): Uint8Array => {
    const body = new Uint8Array(8);
    const v = new DataView(body.buffer);
    v.setUint32(0, spid, true);
    v.setUint32(4, flags, true);
    return artRecord(2, type, 0xf00a, body);
  };
  const rect = (type: number, ver: number, r: readonly [number, number, number, number]) => {
    const body = new Uint8Array(16);
    const v = new DataView(body.buffer);
    r.forEach((x, i) => v.setInt32(i * 4, x, true));
    return artRecord(ver, 0, type, body);
  };
  const sp = (...children: Array<Uint8Array>): Uint8Array =>
    artRecord(0xf, 0, 0xf004, concatParts(children));
  const spgr = (...children: Array<Uint8Array>): Uint8Array =>
    artRecord(0xf, 0, 0xf003, concatParts(children));

  const spids: Array<number> = [];
  const containers: Array<Uint8Array> = [sp(rect(0xf009, 1, [0, 0, 0, 0]), fsp(0, 1024, 0x5))];
  for (const s of shapes) {
    const spid = nextSpid++;
    spids.push(spid);
    if (s.group) {
      const head = sp(
        rect(0xf009, 1, s.group.box),
        fsp(0, spid, 0x201 | (s.fspFlags ?? 0)),
        optFor(spid, s.props, undefined),
      );
      const members = s.group.members.map((m) => {
        const mspid = nextSpid++;
        return sp(
          fsp(m.type, mspid, 0xa02 | (m.fspFlags ?? 0)),
          optFor(mspid, m.props, m.text),
          rect(0xf00f, 0, m.anchor),
        );
      });
      containers.push(spgr(head, ...members));
    } else {
      containers.push(
        sp(fsp(s.type, spid, 0xa00 | (s.fspFlags ?? 0)), optFor(spid, s.props, s.text)),
      );
    }
  }
  const dg = artRecord(0xf, 0, 0xf002, spgr(...containers));
  const store = artRecord(0xf, pictures.length, 0xf001, concatParts(pictures.map(pictureEntry)));
  const dgg = artRecord(0xf, 0, 0xf000, pictures.length > 0 ? store : new Uint8Array(0));
  const content = concatParts([dgg, Uint8Array.of(0), dg]);

  const n = shapes.length;
  const plcSpa = new Uint8Array((n + 1) * 4 + n * 26);
  const pv = new DataView(plcSpa.buffer);
  shapes.forEach((s, i) => {
    pv.setUint32(i * 4, s.cp, true);
    const at = (n + 1) * 4 + i * 26;
    pv.setUint32(at, spids[i]!, true);
    s.rectTwips.forEach((x, k) => pv.setInt32(at + 4 + k * 4, x, true));
    pv.setUint16(at + 20, s.fspaFlags ?? (1 << 1) | (1 << 3) | (3 << 5), true); // page, page, wr none
  });
  pv.setUint32(n * 4, mainChars, true);

  if (stories.length === 0) return { plcSpa, content, storyText: '' };
  const storyText = stories.map((s) => s.text).join('') + '\r';
  const m = stories.length + 1; // the stories and the dummy after them
  const plcTxbx = new Uint8Array((m + 1) * 4 + m * 22);
  const tv = new DataView(plcTxbx.buffer);
  let cp = 0;
  stories.forEach((s, i) => {
    tv.setUint32(i * 4, cp, true);
    cp += s.text.length;
    const at = (m + 1) * 4 + i * 22;
    tv.setInt32(at, 1, true); // cTxbx: one box shows it
    tv.setInt32(at + 10, -1, true); // itxbxsDest
    tv.setUint32(at + 14, s.spid, true); // lid: the box's spid
  });
  tv.setUint32(stories.length * 4, cp, true);
  tv.setUint32(m * 4, cp + 1, true);
  return { plcSpa, content, plcTxbx, storyText };
}

// A PNG in the drawing group's store: an OfficeArtFBSE and the BLIP inside it, which
// starts with the picture's 16-byte name and a tag.
function pictureEntry(png: Uint8Array): Uint8Array {
  const blip = artRecord(0, 0x6e0, 0xf01e, concatParts([new Uint8Array(17), png]));
  const head = new Uint8Array(36);
  head[0] = 6; // btWin32: PNG
  head[1] = 6;
  new DataView(head.buffer).setUint32(20, blip.length, true); // size
  new DataView(head.buffer).setUint32(24, 1, true); // cRef
  return artRecord(2, 6, 0xf007, concatParts([head, blip]));
}

// An OfficeArt record: its 8-byte header (version and instance, type, length)
// and its body.
function artRecord(ver: number, inst: number, type: number, body: Uint8Array): Uint8Array {
  const out = new Uint8Array(8 + body.length);
  const v = new DataView(out.buffer);
  v.setUint16(0, (ver & 0xf) | (inst << 4), true);
  v.setUint16(2, type, true);
  v.setUint32(4, body.length, true);
  out.set(body, 8);
  return out;
}

function concatParts(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

// A section's margins as its SEP states them, in twips.
export interface DocSepMargins {
  readonly left?: number; // sprmSDxaLeft
  readonly right?: number; // sprmSDxaRight
  readonly top?: number; // sprmSDyaTop (signed)
  readonly bottom?: number; // sprmSDyaBottom (signed)
  readonly header?: number; // sprmSDyaHdrTop
  readonly footer?: number; // sprmSDyaHdrBottom
  readonly gutter?: number; // sprmSDzaGutter
}

// How a section's notes are numbered: their MSONFCs, their starts and their Rncs.
interface DocNoteNumbers {
  readonly footnoteNfc?: number;
  readonly endnoteNfc?: number;
  readonly footnoteStart?: number;
  readonly endnoteStart?: number;
  readonly footnoteRnc?: number;
  readonly endnoteRnc?: number;
}

// A section's grpprl: sprmSBkc (its break kind, a 1-byte operand), the title
// page and page numbering, then sprmSXaPage/sprmSYaPage (the page size in
// twips), then the margins (2 bytes each).
function buildSepGrpprl(
  bkc: number | undefined,
  page: { readonly width: number; readonly height: number } | undefined,
  margins?: DocSepMargins,
  titlePage?: boolean,
  pageNumbers?: { readonly nfc?: number; readonly restartAt?: number },
  noteNumbers?: DocNoteNumbers,
  sprms?: Uint8Array,
): Uint8Array {
  const bytes: Array<number> = [];
  const word = (sprm: number, v: number): void => {
    bytes.push(sprm & 0xff, sprm >> 8, v & 0xff, (v >> 8) & 0xff);
  };
  if (bkc !== undefined) bytes.push(0x09, 0x30, bkc); // sprmSBkc
  if (titlePage !== undefined) bytes.push(0x0a, 0x30, titlePage ? 1 : 0); // sprmSFTitlePage
  if (pageNumbers?.nfc !== undefined) bytes.push(0x0e, 0x30, pageNumbers.nfc); // sprmSNfcPgn
  if (pageNumbers?.restartAt !== undefined) {
    bytes.push(0x11, 0x30, 1); // sprmSFPgnRestart
    word(0x501c, pageNumbers.restartAt); // sprmSPgnStart97
  }
  if (noteNumbers?.footnoteNfc !== undefined) word(0x5040, noteNumbers.footnoteNfc); // sprmSNfcFtnRef
  if (noteNumbers?.endnoteNfc !== undefined) word(0x5042, noteNumbers.endnoteNfc); // sprmSNfcEdnRef
  if (noteNumbers?.footnoteRnc !== undefined) bytes.push(0x3c, 0x30, noteNumbers.footnoteRnc); // sprmSRncFtn
  if (noteNumbers?.endnoteRnc !== undefined) bytes.push(0x3e, 0x30, noteNumbers.endnoteRnc); // sprmSRncEdn
  if (noteNumbers?.footnoteStart !== undefined) word(0x503f, noteNumbers.footnoteStart); // sprmSNFtn
  if (noteNumbers?.endnoteStart !== undefined) word(0x5041, noteNumbers.endnoteStart); // sprmSNEdn
  if (page) {
    word(0xb01f, page.width); // sprmSXaPage
    word(0xb020, page.height); // sprmSYaPage
  }
  if (margins?.left !== undefined) word(0xb021, margins.left);
  if (margins?.right !== undefined) word(0xb022, margins.right);
  if (margins?.top !== undefined) word(0x9023, margins.top);
  if (margins?.bottom !== undefined) word(0x9024, margins.bottom);
  if (margins?.header !== undefined) word(0xb017, margins.header);
  if (margins?.footer !== undefined) word(0xb018, margins.footer);
  if (margins?.gutter !== undefined) word(0xb025, margins.gutter);
  if (sprms) bytes.push(...sprms);
  return Uint8Array.from(bytes);
}

// The list tables (DOC-10): PlfLfo (lfoMac + 16-byte LFOs, lsid @0 and clfolvl
// @12, then each LFO's LFOData: a cp and its LFOLVLs) and PlfLst (cLst + 28-byte
// LSTFs, then the appended LVL array). lcbPlfLst covers only the LSTFs; the LVLs
// follow contiguously.
function buildListTables(lists: {
  readonly lfos: ReadonlyArray<DocLfoInput>;
  readonly lstfs: ReadonlyArray<{
    readonly lsid: number;
    readonly simple?: boolean;
    readonly levels: ReadonlyArray<DocListLevel>;
  }>;
}): { plfLst: Uint8Array; lcbLstfs: number; plfLfo: Uint8Array } {
  const lfos = lists.lfos.map((l) => (typeof l === 'number' ? { lsid: l } : l));
  const lfoParts: Array<Uint8Array> = [];
  const head = new Uint8Array(4 + lfos.length * 16);
  const fv = new DataView(head.buffer);
  fv.setUint32(0, lfos.length, true); // lfoMac
  lfos.forEach((lfo, i) => {
    fv.setInt32(4 + i * 16, lfo.lsid, true); // LFO.lsid
    head[4 + i * 16 + 12] = lfo.overrides?.length ?? 0; // LFO.clfolvl
  });
  lfoParts.push(head);
  for (const lfo of lfos) {
    lfoParts.push(Uint8Array.of(0xff, 0xff, 0xff, 0xff)); // LFOData.cp
    for (const o of lfo.overrides ?? []) {
      const lfolvl = new Uint8Array(8);
      const ov = new DataView(lfolvl.buffer);
      // iStartAt — without fStartAt, what 53379.doc's LFO 66 leaves there.
      ov.setInt32(0, o.startAt ?? 31954300, true);
      let bits = o.ilvl & 0x0f;
      if (o.startAt !== undefined) bits |= 0x10; // fStartAt
      if (o.lvl) bits |= 0x20 | 0xffffffc0; // fFormatting, and what Word leaves set
      ov.setUint32(4, bits >>> 0, true);
      lfoParts.push(lfolvl);
      if (o.lvl) lfoParts.push(...lvlBytes(o.lvl));
    }
  }
  const plfLfo = concat(lfoParts);

  const cLst = lists.lstfs.length;
  const lcbLstfs = 2 + cLst * 28;
  const lstfPart = new Uint8Array(lcbLstfs);
  const lv = new DataView(lstfPart.buffer);
  lv.setInt16(0, cLst, true); // cLst
  lists.lstfs.forEach((lst, i) => {
    const base = 2 + i * 28;
    lv.setInt32(base, lst.lsid, true); // LSTF.lsid
    lstfPart[base + 26] = lst.simple ? 0x01 : 0x00; // flags: fSimpleList
  });

  const parts: Array<Uint8Array> = [lstfPart];
  for (const lst of lists.lstfs) {
    const count = lst.simple ? 1 : 9;
    for (let l = 0; l < count; l++) {
      const lvl: DocListLevel = lst.levels[l] ??
        lst.levels[lst.levels.length - 1] ?? { nfc: 23, xst: [0x2022] };
      parts.push(...lvlBytes(lvl));
    }
  }
  return { plfLst: concat(parts), lcbLstfs, plfLfo };
}

// One LVL: its 28-byte LVLF, grpprlPapx, grpprlChpx and the xst.
function lvlBytes(lvl: DocListLevel): Array<Uint8Array> {
  const papx: Array<number> = [];
  const indent = (op: number, v: number | undefined): void => {
    if (v !== undefined) papx.push(op & 0xff, op >> 8, v & 0xff, (v >> 8) & 0xff);
  };
  indent(lvl.indent2000 ? 0x845e : 0x840f, lvl.indentLeftTwips); // sprmPDxaLeft(80)
  indent(lvl.indent2000 ? 0x8460 : 0x8411, lvl.indentFirstTwips); // sprmPDxaLeft1(_80)
  const chpx = lvl.markerBold !== undefined ? [0x35, 0x08, lvl.markerBold ? 1 : 0] : [];
  const lvlf = new Uint8Array(28);
  new DataView(lvlf.buffer).setInt32(0, lvl.iStartAt ?? 1, true);
  lvlf[4] = lvl.nfc;
  lvlf[5] = (lvl.legal ? 0x04 : 0x00) | (lvl.restartLim !== undefined ? 0x08 : 0x00); // fLegal, fNoRestart
  lvlf[15] = lvl.follow ?? 0; // ixchFollow
  lvlf[24] = chpx.length; // cbGrpprlChpx
  lvlf[25] = papx.length; // cbGrpprlPapx
  lvlf[26] = lvl.restartLim ?? 0; // ilvlRestartLim
  const xst = new Uint8Array(2 + lvl.xst.length * 2);
  const xv = new DataView(xst.buffer);
  xv.setUint16(0, lvl.xst.length, true);
  lvl.xst.forEach((cu, j) => xv.setUint16(2 + j * 2, cu, true));
  return [lvlf, Uint8Array.from(papx), Uint8Array.from(chpx), xst];
}

function concat(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

// §2.8.26 PlcfHdd — lay the 12 header/footer stories (indices 0–5 are doc-wide
// separators, left empty; 6–11 are section 0's even/odd/first header and footer)
// as CR-terminated text, returning the concatenated story stream and the 13 CP
// boundaries that divide it.
// One section's header/footer stories.
export interface DocBands {
  readonly defaultHeader?: string;
  readonly defaultFooter?: string;
  readonly firstHeader?: string;
  readonly firstFooter?: string;
  readonly evenHeader?: string;
  readonly evenFooter?: string;
}

function buildHeaderStream(sections: ReadonlyArray<DocBands>): {
  text: string;
  cps: Array<number>;
} {
  const cr = String.fromCharCode(0x0d);
  const slots = [
    ...['', '', '', '', '', ''], // doc-wide separators
    ...sections.flatMap((hf) =>
      [
        hf.evenHeader, // 6 + 6k
        hf.defaultHeader, // 7 + 6k (odd-page = primary)
        hf.evenFooter, // 8 + 6k
        hf.defaultFooter, // 9 + 6k (odd-page = primary)
        hf.firstHeader, // 10 + 6k
        hf.firstFooter, // 11 + 6k
      ].map((t) => (t === undefined ? '' : t + cr)),
    ),
  ];
  const cps = [0];
  let text = '';
  for (const s of slots) {
    text += s;
    cps.push(text.length);
  }
  return { text, cps };
}

// §2.9.158 PICF — a picture descriptor (68-byte header) then the image bytes, as
// stored in the Data stream. The image sits right after the header so the reader's
// magic scan finds it at the region start.
export function buildPicf(image: Uint8Array, widthTwips: number, heightTwips: number): Uint8Array {
  const cbHeader = 0x44; // 68
  const out = new Uint8Array(cbHeader + image.length);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, out.length, true); // lcb
  dv.setUint16(4, cbHeader, true); // cbHeader
  dv.setUint16(6, 0x0064, true); // mm — not a metafile (an OfficeArt blip)
  dv.setUint16(0x1c, widthTwips, true); // dxaGoal
  dv.setUint16(0x1e, heightTwips, true); // dyaGoal
  dv.setUint16(0x20, 1000, true); // mx — 100%
  dv.setUint16(0x22, 1000, true); // my — 100%
  out.set(image, cbHeader);
  return out;
}

// The PICF Word writes after a SHAPE field's anchor: an OfficeArtInlineSpContainer
// of one msosptPictureFrame shape and no picture, the shape's size its goal.
export function buildFramePicf(widthTwips: number, heightTwips: number): Uint8Array {
  const frame = new Uint8Array(24);
  const dv = new DataView(frame.buffer);
  dv.setUint16(0, 0x000f, true); // OfficeArtSpContainer
  dv.setUint16(2, 0xf004, true);
  dv.setUint32(4, 16, true);
  dv.setUint16(8, (75 << 4) | 2, true); // OfficeArtFSP of msosptPictureFrame
  dv.setUint16(10, 0xf00a, true);
  dv.setUint32(12, 8, true);
  dv.setUint32(16, 1025, true); // spid
  dv.setUint32(20, 0x0a00, true); // fHaveAnchor, fHaveSpt
  return buildPicf(frame, widthTwips, heightTwips);
}

// §2.9.55 ChpxFkp — (crun+1) FCs, crun word-offsets to each CHPX (0 = none), the
// CHPX blobs (u8 length + grpprl) at word-aligned offsets, and crun in byte 511.
function buildChpxFkp(fcBase: number, step: number, runs: ReadonlyArray<DocFormatRun>): Uint8Array {
  const crun = runs.length;
  const page = new Uint8Array(FKP_SIZE);
  const dv = new DataView(page.buffer);
  dv.setUint32(0, fcBase, true);
  let cum = 0;
  for (let i = 0; i < crun; i++) {
    cum += runs[i]!.length;
    dv.setUint32((i + 1) * 4, fcBase + cum * step, true);
  }
  const rgbBase = (crun + 1) * 4;
  let blobOff = rgbBase + crun;
  for (let i = 0; i < crun; i++) {
    const grpprl = buildChpxGrpprl(runs[i]!);
    if (grpprl.length === 0) {
      page[rgbBase + i] = 0; // no formatting
      continue;
    }
    if (blobOff % 2 !== 0) blobOff++; // CHPX offsets are in 2-byte words
    page[blobOff] = grpprl.length; // cb
    page.set(grpprl, blobOff + 1);
    page[rgbBase + i] = blobOff / 2;
    blobOff += 1 + grpprl.length;
  }
  page[FKP_SIZE - 1] = crun;
  return page;
}

// §2.9.23 PapxFkp — (cpara+1) FCs, cpara 13-byte BX (first byte = word-offset of
// the PapxInFkp), the PapxInFkp blobs at word-aligned offsets, and cpara in byte
// 511. Every paragraph has a PAPX (unlike CHPX, where 0 means "no formatting").
function buildPapxFkp(
  fcBase: number,
  step: number,
  runs: ReadonlyArray<DocParaFormat>,
): Uint8Array {
  const cpara = runs.length;
  const page = new Uint8Array(FKP_SIZE);
  const dv = new DataView(page.buffer);
  dv.setUint32(0, fcBase, true);
  let cum = 0;
  for (let i = 0; i < cpara; i++) {
    cum += runs[i]!.length;
    dv.setUint32((i + 1) * 4, fcBase + cum * step, true);
  }
  const bxBase = (cpara + 1) * 4;
  let blobOff = bxBase + cpara * 13;
  for (let i = 0; i < cpara; i++) {
    const blob = buildPapxInFkp(buildPapxGrpprl(runs[i]!), runs[i]!.istd ?? 0);
    if (blobOff % 2 !== 0) blobOff++; // PapxInFkp offsets are in 2-byte words
    page.set(blob, blobOff);
    page[bxBase + i * 13] = blobOff / 2; // BX bOffset; the rest of the BX is PHE (0)
    blobOff += blob.length;
  }
  page[FKP_SIZE - 1] = cpara;
  return page;
}

// §2.9.24 PapxInFkp — a u8 cb then GrpPrlAndIstd (istd + grpprl). cb≠0 ⇒ size is
// 2·cb−1 (odd); cb=0 ⇒ a second u8 gives 2·cb2 (even).
function buildPapxInFkp(grpprl: Uint8Array, istd: number): Uint8Array {
  const size = 2 + grpprl.length; // GrpPrlAndIstd: istd (2 bytes) + grpprl
  const id = [istd & 0xff, istd >> 8];
  if (size % 2 === 1) {
    return Uint8Array.from([(size + 1) / 2, ...id, ...grpprl]); // cb, istd lo/hi, grpprl
  }
  return Uint8Array.from([0, size / 2, ...id, ...grpprl]); // cb=0, cb2, istd lo/hi, grpprl
}

// One style of the fixture's style sheet.
export interface DocStyleDef {
  readonly istd: number;
  // StdfBase.sti — which built-in style this is (1–9: "heading 1" … "heading
  // 9"); absent ⇒ Normal's 0 at istd 0, and a user-defined style's 0x0FFE at
  // any other istd, so a fixture style is no built-in heading unless it says so.
  readonly sti?: number;
  readonly kind: 'paragraph' | 'character';
  readonly base?: number; // istdBase; absent ⇒ based on none
  readonly para?: Omit<DocParaFormat, 'length'>;
  readonly chars?: Omit<DocFormatRun, 'length'>;
}

// §2.9.271 STSH — a u16 cbStshi and an 18-byte Stshi (cstd, cbSTDBaseInFile 10,
// zeros, then ftcAsci, ftcFE and ftcOther), 20 bytes with an ftcBi after them,
// then a u16 cbStd and the STD for each istd up to the last one defined (0 for
// none). An STD: a 10-byte Stdf (sti, then stk | istdBase << 4,
// cupx | istdNext << 4, bchUpe, grfstd), the name as an Xstz, then its UPXs —
// a paragraph style's PAPX (istd + grpprl) and CHPX, a character style's CHPX —
// each a u16 cbUpx and the bytes, padded to an even length.
function buildStsh(
  styles: ReadonlyArray<DocStyleDef>,
  fonts: {
    readonly ascii?: number;
    readonly eastAsia?: number;
    readonly other?: number;
    readonly bi?: number;
  } = {},
): Uint8Array {
  const u16 = (v: number): Array<number> => [v & 0xff, (v >> 8) & 0xff];
  const cstd = Math.max(...styles.map((st) => st.istd)) + 1;
  const out: Array<number> = [
    ...u16(fonts.bi !== undefined ? 20 : 18),
    ...u16(cstd),
    ...u16(10),
    ...new Array<number>(8).fill(0),
    ...u16(fonts.ascii ?? 0),
    ...u16(fonts.eastAsia ?? 0),
    ...u16(fonts.other ?? 0),
    ...(fonts.bi !== undefined ? u16(fonts.bi) : []),
  ];
  for (let istd = 0; istd < cstd; istd++) {
    const st = styles.find((x) => x.istd === istd);
    if (!st) {
      out.push(...u16(0));
      continue;
    }
    const para = st.kind === 'paragraph';
    const upxs = para
      ? [
          Uint8Array.from([...u16(istd), ...buildPapxGrpprl({ length: 0, ...st.para })]),
          buildChpxGrpprl({ length: 0, ...st.chars }),
        ]
      : [buildChpxGrpprl({ length: 0, ...st.chars })];
    const name = `S${istd}`;
    const std: Array<number> = [
      ...u16((st.sti ?? (istd === 0 ? 0 : 0x0ffe)) & 0x0fff),
      ...u16((para ? 1 : 2) | ((st.base ?? 0x0fff) << 4)),
      ...u16(upxs.length | (istd << 4)),
      ...u16(0),
      ...u16(0),
      ...u16(name.length),
      ...[...name].flatMap((c) => u16(c.charCodeAt(0))),
      ...u16(0),
    ];
    for (const upx of upxs) {
      std.push(...u16(upx.length), ...upx);
      if (upx.length % 2 === 1) std.push(0);
    }
    out.push(...u16(std.length), ...std);
  }
  return Uint8Array.from(out);
}

// §2.9.286 SttbfFfn — a u16 count, a u16 cbExtra (0), then each FFN: its size
// less one, then prq/ff, wWeight, chs, ixchSzAlt, PANOSE and FONTSIGNATURE (39
// bytes, zero here) and the name, NUL-terminated UTF-16.
function buildSttbfFfn(fonts: ReadonlyArray<string>): Uint8Array {
  const out: Array<number> = [fonts.length & 0xff, fonts.length >> 8, 0, 0];
  for (const name of fonts) {
    const xsz = [...name, '\0'].flatMap((c) => [c.charCodeAt(0) & 0xff, c.charCodeAt(0) >> 8]);
    out.push(39 + xsz.length, ...new Array<number>(39).fill(0), ...xsz);
  }
  return Uint8Array.from(out);
}

// §2.6.1 — the character sprm list for a run.
function buildChpxGrpprl(run: DocFormatRun): Uint8Array {
  const parts: Array<number> = [];
  const sprm = (op: number, ...operand: Array<number>): void => {
    parts.push(op & 0xff, (op >> 8) & 0xff, ...operand);
  };
  const toggle = (v: boolean | number): number => (v === true ? 1 : v === false ? 0 : v);
  if (run.charStyle !== undefined) sprm(0x4a30, run.charStyle & 0xff, run.charStyle >> 8); // sprmCIstd
  if (run.bold !== undefined) sprm(0x0835, toggle(run.bold)); // sprmCFBold
  if (run.italic !== undefined) sprm(0x0836, toggle(run.italic)); // sprmCFItalic
  if (run.strike !== undefined) sprm(0x0837, toggle(run.strike)); // sprmCFStrike
  if (run.smallCaps !== undefined) sprm(0x083a, toggle(run.smallCaps)); // sprmCFSmallCaps
  if (run.vanish !== undefined) sprm(0x083c, toggle(run.vanish)); // sprmCFVanish
  if (run.deleted !== undefined) sprm(0x0800, toggle(run.deleted)); // sprmCFRMarkDel
  if (run.inserted !== undefined) sprm(0x0801, toggle(run.inserted)); // sprmCFRMarkIns
  if (run.webHidden !== undefined) sprm(0x0811, toggle(run.webHidden)); // sprmCFWebHidden
  if (run.specVanish !== undefined) sprm(0x0818, toggle(run.specVanish)); // sprmCFSpecVanish
  if (run.caps !== undefined) sprm(0x083b, toggle(run.caps)); // sprmCFCaps
  if (run.iss !== undefined) sprm(0x2a48, run.iss & 0xff); // sprmCIss
  if (run.hpsPos !== undefined) sprm(0x4845, run.hpsPos & 0xff, (run.hpsPos >> 8) & 0xff); // sprmCHpsPos
  if (run.dxaSpaceTwips !== undefined) {
    const v = run.dxaSpaceTwips & 0xffff;
    sprm(0x8840, v & 0xff, v >> 8); // sprmCDxaSpace
  }
  if (run.charScale !== undefined) sprm(0x4852, run.charScale & 0xff, run.charScale >> 8); // sprmCCharScale
  if (run.kernHalfPts !== undefined) sprm(0x484b, run.kernHalfPts & 0xff, run.kernHalfPts >> 8); // sprmCHpsKern
  if (run.underlineKul) sprm(0x2a3e, run.underlineKul & 0xff); // sprmCKul
  if (run.sizeHalfPts) sprm(0x4a43, run.sizeHalfPts & 0xff, (run.sizeHalfPts >> 8) & 0xff); // sprmCHps
  const ftc = (op: number, v: number | undefined): void => {
    if (v !== undefined) sprm(op, v & 0xff, v >> 8);
  };
  ftc(0x4a4f, run.fontAscii); // sprmCRgFtc0
  ftc(0x4a50, run.fontEastAsia); // sprmCRgFtc1
  ftc(0x4a51, run.fontOther); // sprmCRgFtc2
  ftc(0x4a5e, run.fontBi); // sprmCFtcBi
  if (run.rtl !== undefined) sprm(0x085a, toggle(run.rtl)); // sprmCFBiDi
  if (run.complexScript !== undefined) sprm(0x0882, toggle(run.complexScript)); // sprmCFComplexScripts
  if (run.boldBi !== undefined) sprm(0x085c, toggle(run.boldBi)); // sprmCFBoldBi
  if (run.italicBi !== undefined) sprm(0x085d, toggle(run.italicBi)); // sprmCFItalicBi
  if (run.sizeBiHalfPts) sprm(0x4a61, run.sizeBiHalfPts & 0xff, (run.sizeBiHalfPts >> 8) & 0xff); // sprmCHpsBi
  ftc(0x486d, run.lid80); // sprmCRgLid0_80
  ftc(0x4873, run.lid); // sprmCRgLid0
  ftc(0x4874, run.lidEastAsia); // sprmCRgLid1
  ftc(0x485f, run.lidBi); // sprmCLidBi
  if (run.picOffset !== undefined) {
    sprm(0x0855, 0x01); // sprmCFSpec — special character (picture)
    const fc = run.picOffset >>> 0;
    sprm(0x6a03, fc & 0xff, (fc >> 8) & 0xff, (fc >> 16) & 0xff, (fc >> 24) & 0xff); // sprmCPicLocation
  }
  if (run.symbol !== undefined) {
    const { font, code } = run.symbol;
    sprm(0x6a09, font & 0xff, font >> 8, code & 0xff, code >> 8); // sprmCSymbol
  }
  // A COLORREF: red, green, blue, then 0xFF for auto (cvAuto) or 0.
  const colorRef = (hex: string): Array<number> =>
    hex === 'auto'
      ? [0, 0, 0, 0xff]
      : [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) & 0xff).concat(0);
  if (run.colorIco !== undefined) sprm(0x2a42, run.colorIco & 0xff); // sprmCIco
  if (run.colorCv !== undefined) sprm(0x6870, ...colorRef(run.colorCv)); // sprmCCv
  if (run.highlightIco !== undefined) sprm(0x2a0c, run.highlightIco & 0xff); // sprmCHighlight
  if (run.shadingFill !== undefined) {
    // SDHOperand: cb (10), then a Shd — cvFore, cvBack and ipat 0 (clear: the fill is cvBack).
    sprm(0xca71, 10, ...colorRef('auto'), ...colorRef(run.shadingFill), 0, 0); // sprmCShd
  }
  return Uint8Array.from(parts);
}

// §2.6.2 — the paragraph sprm list. Indents are signed 2-byte twips.
function buildPapxGrpprl(run: DocParaFormat): Uint8Array {
  const parts: Array<number> = [];
  const sprm = (op: number, ...operand: Array<number>): void => {
    parts.push(op & 0xff, (op >> 8) & 0xff, ...operand);
  };
  const i16 = (v: number): Array<number> => [v & 0xff, (v >> 8) & 0xff];
  if (run.tabs) {
    // PChgTabsPapxOperand / PChgTabsOperand: cb, then the deletions (with
    // their tolerances, for sprmPChgTabs), then the additions and their TBDs.
    const { del = [], add = [], close } = run.tabs;
    const operand = [
      del.length,
      ...del.flatMap(i16),
      ...(close ? close.flatMap(i16) : []),
      add.length,
      ...add.flatMap((t) => i16(t.pos)),
      ...add.map((t) => ((t.jc ?? 0) & 0x07) | (((t.tlc ?? 0) & 0x07) << 3)),
    ];
    const cb = run.tabs.cb255 ? 255 : operand.length;
    sprm(close ? 0xc615 : 0xc60d, cb, ...operand); // sprmPChgTabs / sprmPChgTabsPapx
  }
  if (run.jc !== undefined) sprm(0x2403, run.jc & 0xff); // sprmPJc80
  if (run.indentLeftTwips !== undefined) sprm(0x840f, ...i16(run.indentLeftTwips)); // sprmPDxaLeft
  if (run.indentRightTwips !== undefined) sprm(0x840e, ...i16(run.indentRightTwips)); // sprmPDxaRight
  if (run.indentFirstTwips !== undefined) sprm(0x8411, ...i16(run.indentFirstTwips)); // sprmPDxaLeft1
  if (run.spaceBeforeTwips !== undefined) sprm(0xa413, ...i16(run.spaceBeforeTwips)); // sprmPDyaBefore
  if (run.spaceAfterTwips !== undefined) sprm(0xa414, ...i16(run.spaceAfterTwips)); // sprmPDyaAfter
  if (run.spaceBeforeAuto !== undefined) sprm(0x245b, run.spaceBeforeAuto ? 1 : 0);
  if (run.spaceAfterAuto !== undefined) sprm(0x245c, run.spaceAfterAuto ? 1 : 0);
  if (run.contextualSpacing !== undefined) sprm(0x246d, run.contextualSpacing ? 1 : 0);
  if (run.spaceBesideLatin !== undefined) sprm(0x2437, run.spaceBesideLatin ? 1 : 0);
  if (run.spaceBesideDigits !== undefined) sprm(0x2438, run.spaceBesideDigits ? 1 : 0);
  if (run.noLineNumbers !== undefined) sprm(0x240c, run.noLineNumbers ? 1 : 0);
  if (run.lineSpacing) {
    const { dyaLine, multiple } = run.lineSpacing;
    sprm(0x6412, ...i16(dyaLine), ...i16(multiple ? 1 : 0)); // sprmPDyaLine
  }
  if (run.widowControl !== undefined) sprm(0x2431, run.widowControl ? 1 : 0); // sprmPFWidowControl
  if (run.keepNext !== undefined) sprm(0x2406, run.keepNext ? 1 : 0); // sprmPFKeepFollow
  if (run.keepLines !== undefined) sprm(0x2405, run.keepLines ? 1 : 0); // sprmPFKeep
  if (run.pageBreakBefore !== undefined) sprm(0x2407, run.pageBreakBefore ? 1 : 0); // sprmPFPageBreakBefore
  // After the rest, as Word writes them (probe dirdoc1).
  if (run.bidi !== undefined) sprm(0x2441, run.bidi ? 1 : 0); // sprmPFBiDi
  if (run.jcLogical !== undefined) sprm(0x2461, run.jcLogical & 0xff); // sprmPJc
  if (run.outlineLevel !== undefined) sprm(0x2640, run.outlineLevel & 0xff); // sprmPOutLvl
  const fr = run.frame;
  if (fr?.pc !== undefined) sprm(0x261b, fr.pc & 0xff); // sprmPPc
  if (fr?.xas !== undefined) sprm(0x8418, ...i16(fr.xas)); // sprmPDxaAbs
  if (fr?.yas !== undefined) sprm(0x8419, ...i16(fr.yas)); // sprmPDyaAbs
  if (fr?.widthTwips !== undefined) sprm(0x841a, ...i16(fr.widthTwips)); // sprmPDxaWidth
  if (fr?.wr !== undefined) sprm(0x2423, fr.wr & 0xff); // sprmPWr
  if (fr?.heightAbs !== undefined) sprm(0x442b, ...i16(fr.heightAbs)); // sprmPWHeightAbs
  if (fr?.dcs !== undefined) sprm(0x442c, ...i16(fr.dcs)); // sprmPDcs
  if (run.shd80 !== undefined) sprm(0x442d, ...i16(run.shd80)); // sprmPShd80
  DOC_PARA_SIDES.forEach((side, i) => {
    const b80 = run.brc80?.[side];
    if (b80 !== undefined) {
      // sprmPBrcTop80 (0x6424) … sprmPBrcBetween80 (0x6428).
      const bytes =
        b80 === 'nil'
          ? [0xff, 0xff, 0xff, 0xff]
          : [
              b80.width,
              b80.brcType,
              b80.ico ?? 0,
              ((b80.space ?? 0) & 0x1f) | (b80.shadow === true ? 0x20 : 0),
            ];
      sprm(0x6424 + i, ...bytes);
    }
    const b = run.brc?.[side];
    if (b !== undefined) {
      // sprmPBrcTop (0xC64E) … sprmPBrcBetween (0xC652): cb 8, then the Brc.
      const cv = [b.cv & 0xff, (b.cv >>> 8) & 0xff, (b.cv >>> 16) & 0xff, (b.cv >>> 24) & 0xff];
      const flags = ((b.space ?? 0) & 0x1f) | (b.shadow === true ? 0x20 : 0);
      sprm(0xc64e + i, 8, ...cv, b.width, b.brcType, flags, 0);
    }
  });
  if (run.shd) {
    // sprmPShd: an SDHOperand — cb (10), then the Shd.
    const u32 = (v: number): Array<number> => [
      v & 0xff,
      (v >>> 8) & 0xff,
      (v >>> 16) & 0xff,
      v >>> 24,
    ];
    sprm(0xc64d, 10, ...u32(run.shd.fore), ...u32(run.shd.back), ...i16(run.shd.ipat));
  }
  if (fr?.textFlow !== undefined) sprm(0x443a, ...i16(fr.textFlow)); // sprmPFrameTextFlow
  if (fr?.vSpaceTwips !== undefined) sprm(0x842e, ...i16(fr.vSpaceTwips)); // sprmPDyaFromText
  if (fr?.hSpaceTwips !== undefined) sprm(0x842f, ...i16(fr.hSpaceTwips)); // sprmPDxaFromText
  // sprmTDefTable (a long-operand sprm) goes before the table flags so the reader
  // must skip its 2-byte-length operand correctly to still reach sprmPFTtp.
  if (run.cellEdgesTwips) {
    const content = [(run.cellEdgesTwips.length - 1) & 0xff, ...run.cellEdgesTwips.flatMap(i16)];
    // After the boundaries, the itcMac × TC80 cell descriptors (DOC-11).
    if (run.cellTc) {
      const brc = (e?: DocBrcInput): Array<number> =>
        e ? [e.widthEighthPt ?? 8, e.brcType ?? 1, e.ico ?? 1, 0] : [0, 0, 0, 0];
      for (const tc of run.cellTc) {
        const tcgrf =
          (tc.vMerge === 'restart' ? 0x60 : tc.vMerge === 'continue' ? 0x20 : 0) |
          (tc.hMerge === 'first' ? 0x01 : tc.hMerge === 'merged' ? 0x02 : 0) |
          ((tc.textFlow ?? 0) << 2);
        content.push(
          ...i16(tcgrf),
          ...i16(0), // wWidth
          ...brc(tc.borders?.top),
          ...brc(tc.borders?.left),
          ...brc(tc.borders?.bottom),
          ...brc(tc.borders?.right),
        );
      }
    }
    const cb = content.length + 1; // a 2-byte count that includes the count field
    sprm(0xd608, cb & 0xff, (cb >> 8) & 0xff, ...content); // sprmTDefTable
  }
  // sprmTDefTableShd — a 1-byte-length operand of Shd entries (cvFore/cvBack/ipat),
  // cvBack carrying each cell's fill (sRGB) or auto (no fill).
  if (run.cellShadings) {
    const hex2 = (s: string, i: number): number => parseInt(s.slice(i, i + 2), 16) & 0xff;
    const shd: Array<number> = [];
    for (const fill of run.cellShadings) {
      shd.push(0, 0, 0, 0xff); // cvFore = auto
      if (fill) shd.push(hex2(fill, 0), hex2(fill, 2), hex2(fill, 4), 0x00);
      else shd.push(0, 0, 0, 0xff); // cvBack = auto (no fill)
      shd.push(0, 0); // ipat
    }
    sprm(0xd612, shd.length & 0xff, ...shd); // sprmTDefTableShd
  }
  for (const [first, lim, flow] of run.cellTextFlows ?? []) sprm(0x7629, first, lim, flow, 0);
  if (run.cellBrcTypes) {
    const types = run.cellBrcTypes.flat();
    sprm(0xd662, types.length & 0xff, ...types); // sprmTCellBrcType
  }
  if (run.rowHeader) sprm(0x3404, 0x01); // sprmTTableHeader
  if (run.rowCantSplit) sprm(0x3403, 0x01); // sprmTFCantSplit
  if (run.rowHeightTwips !== undefined) sprm(0x9407, ...i16(run.rowHeightTwips)); // sprmTDyaRowHeight
  if (run.listIlvl !== undefined) sprm(0x260a, run.listIlvl & 0xff); // sprmPIlvl
  if (run.listIlfo !== undefined) sprm(0x460b, run.listIlfo & 0xff, (run.listIlfo >> 8) & 0xff); // sprmPIlfo
  if (run.inTable) sprm(0x2416, 0x01); // sprmPFInTable
  if (run.rowEnd) sprm(0x2417, 0x01); // sprmPFTtp
  return Uint8Array.from(parts);
}

// §2.8.5/§2.8.6 PlcBte — a one-entry PLC: two FCs (the covered range) and one
// page number naming the FKP.
function buildPlcBte(fcStart: number, fcEnd: number, pageNumber: number): Uint8Array {
  const plc = new Uint8Array(12);
  const dv = new DataView(plc.buffer);
  dv.setUint32(0, fcStart, true);
  dv.setUint32(4, fcEnd, true);
  dv.setUint32(8, pageNumber, true);
  return plc;
}

function encodeUtf16(s: string): Uint8Array {
  const out = new Uint8Array(s.length * 2);
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    out[i * 2] = c & 0xff;
    out[i * 2 + 1] = (c >> 8) & 0xff;
  }
  return out;
}

// Windows-1252 high range (0x80–0x9F); the rest is Latin-1 (== Unicode 0–0xFF).
const CP1252_HIGH = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152,
  0x8d, 0x17d, 0x8f, 0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122,
  0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
];

function encodeCp1252(s: string): Uint8Array {
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c < 0x80 || (c >= 0xa0 && c <= 0xff)) out[i] = c;
    else {
      const idx = CP1252_HIGH.indexOf(c);
      out[i] = idx >= 0 ? 0x80 + idx : 0x3f; // unmappable → '?'
    }
  }
  return out;
}
