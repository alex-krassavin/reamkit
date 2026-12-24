// Legacy `.doc` text + formatting (DOC-1..4) — pulls the document out of a Word
// 97–2003 binary file as paragraphs of formatted runs. A `.doc` is a CFB (the
// same OLE2 container as `.xls`) holding a `WordDocument` stream and a table
// stream (`0Table` / `1Table`). Three separate structures have to be joined,
// all keyed by file character position (FC):
//   - the piece table (CLX) maps character positions (CPs) to FCs and tells
//     whether each piece is 16-bit Unicode or 8-bit Windows-1252 ("compressed");
//   - CHPX runs (in FKP pages, found through PlcBteChpx) carry run formatting;
//   - PAPX runs (in FKP pages, found through PlcBtePapx) carry paragraph
//     formatting, one run per paragraph.
// This walks the text character by character, attaches each character's CHPX,
// splits paragraphs at the CR mark (and the 0x07 table cell mark, and a section's
// closing mark), attaches each paragraph's PAPX, and emits maximal same-formatting
// runs. A floating picture or shape is a drawn object: its character (0x08) is
// anchored by an FSPA in the PlcfSpa, whose shape id names a shape in the
// OfficeArt drawing ([MS-ODRAW]) — a picture's BLIP, or a shape's type and
// properties, and a text box's story among the text boxes' text.
//
// Spec: [MS-DOC] §2.5 (FIB), §2.8.35 (PlcPcd), §2.9.38 (Clx), §2.9.73
// (FcCompressed), §2.8.6 (PlcBteChpx), §2.8.5 (PlcBtePapx), §2.9.55 (ChpxFkp),
// §2.9.23 (PapxFkp), §2.8.26 (PlcfSed), §2.9.286 (SttbfFfn), §2.9.271 (STSH),
// §2.9.260 (StdfBase), §2.6.1 (sprm), §2.6.2 (paragraph sprms). Every offset is
// bounds-checked; a structurally odd file yields no text rather than throwing.

import type { ImageCrop, NoteSeparatorKind, PageField } from '@/core/document-model/types';
import type { PageFieldCode } from '@/core/numbering/page-fields';
import type { OfficeShade } from '@/core/drawingml/office-shade';
import type { PictureLook } from '@/core/drawingml/picture-colors';
import type { OfficeArtGeometry, OfficeArtLine } from '@/core/ole/office-art';
import type { WordFontEntry } from '@/core/fonts/word-substitute';
import type { TextPath } from '@/word/word-art';
import { pageFieldCode } from '@/core/numbering/page-fields';
import { ART_GROUP_SHAPE_BOOLS, isHiddenArt, isKeptApartArt } from '@/core/drawingml/hidden-object';
import { isWmf } from '@/core/metafile/wmf';
import { isSymbolFace, symbolFontChar, symbolOwnGlyph } from '@/core/metafile/symbol-fonts';
import { openCfb } from '@/core/ole/cfb';
import { readEscherBlip } from '@/core/ole/escher-blip';
import {
  PROP_ADJUST_VALUE,
  directColor,
  isQuarterTurned,
  optComplex,
  pictureCrop,
  pictureTints,
  readFreeformGeometry,
  readOfficeArtPaint,
  readWrapPolygon,
  turnAfterFlips,
} from '@/core/ole/office-art';
import { binaryArc, isKnownShapeType, statedAdjust } from '@/core/ole/legacy-shapes';
import { readTextPath } from '@/word/word-art';
import { shadingFillHex } from '@/word/shading';
import {
  DEFAULT_CHARSET,
  WORD6_FIB,
  WORD6_FLAG_COMPLEX,
  byteDecoder,
  ffnFontEntry,
  readWord6Fonts,
  word6CodePage,
  word6Grpprl,
  word6HeaderCps,
} from '@/word/doc/doc-word6';

const WIDENT = 0xa5ec; // FibBase.wIdent — the "this is a Word doc" magic
// Word 6.0 and Word 95 write 0xA5DC there and an nFib of 101 or 104; Word 97
// on writes 0xA5EC and an nFib of 0xC1 (0xC0 and 0xC2 in some writers).
const WIDENT_WORD6 = 0xa5dc;
const NFIB_WORD97 = 0xc0;
const OFF_FLAGS1 = 0x0a; // FibBase bit field (fEncrypted, fWhichTblStm, …)
const OFF_CCPTEXT = 0x4c; // fibRgLw97.ccpText — main-document char count
const OFF_CCPFTN = 0x50; // fibRgLw97.ccpFtn — footnote story char count
const OFF_CCPHDD = 0x54; // fibRgLw97.ccpHdd — header/footer story char count
const OFF_CCPATN = 0x5c; // fibRgLw97.ccpAtn — comment story char count
const OFF_CCPEDN = 0x60; // fibRgLw97.ccpEdn — endnote story char count
const OFF_CCPTXBX = 0x64; // fibRgLw97.ccpTxbx — the main text's text boxes' char count
const OFF_FCPLCFFNDREF = 0xaa; // fibRgFcLcb97.fcPlcffndRef — where the footnotes are referred to
const OFF_FCPLCFFNDTXT = 0xb2; // fibRgFcLcb97.fcPlcffndTxt — the footnote story's divisions
const OFF_FCPLCFENDREF = 0x20a; // fibRgFcLcb97.fcPlcfendRef — where the endnotes are referred to
const OFF_FCPLCFENDTXT = 0x212; // fibRgFcLcb97.fcPlcfendTxt — the endnote story's divisions
const OFF_FCPLCFHDD = 0xf2; // fibRgFcLcb97.fcPlcfHdd — header/footer story divisions
const OFF_LCBPLCFHDD = 0xf6;
const OFF_FCDOP = 0x192; // fibRgFcLcb97.fcDop — the document properties (Dop)
const OFF_LCBDOP = 0x196;
const DOP_DXATAB = 0x0a; // DopBase.dxaTab — the automatic tab stops' interval, in twips
// Dop2000.copts, 508 bytes in, starts with the Copts80 a Word 97 file has too;
// the byte after it holds fFtnLayoutLikeWW8, its second bit, and
// fDontUseHTMLParagraphAutoSpacing, its third.
const DOP_COPTS_LAYOUT = 512;
const COPTS_FTN_LAYOUT_LIKE_WW8 = 0x02;
const COPTS_NO_HTML_AUTO_SPACING = 0x04;
const OFF_FCSTSHF = 0xa2; // fibRgFcLcb97.fcStshf — the style sheet (STSH)
const OFF_LCBSTSHF = 0xa6;
const OFF_FCSTTBFFFN = 0x112; // fibRgFcLcb97.fcSttbfFfn — the font table
const OFF_LCBSTTBFFFN = 0x116;
const OFF_FCPLCFBTECHPX = 0xfa; // fibRgFcLcb97.fcPlcfBteChpx — CHPX bin table
const OFF_LCBPLCFBTECHPX = 0xfe;
const OFF_FCPLCFBTEPAPX = 0x102; // fibRgFcLcb97.fcPlcfBtePapx — PAPX bin table
const OFF_LCBPLCFBTEPAPX = 0x106;
const OFF_FCCLX = 0x1a2; // fibRgFcLcb97.fcClx — CLX offset in the table stream
const OFF_LCBCLX = 0x1a6; // fibRgFcLcb97.lcbClx — CLX byte length
const OFF_FCPLCFSED = 0xca; // fibRgFcLcb97.fcPlcfSed — section descriptors (PlcfSed)
const OFF_LCBPLCFSED = 0xce;
const OFF_FCPLFLST = 0x2e2; // fibRgFcLcb97.fcPlfLst — the list table (PlfLst)
const OFF_LCBPLFLST = 0x2e6; // (excludes the appended LVL array)
const OFF_FCPLFLFO = 0x2ea; // fibRgFcLcb97.fcPlfLfo — the list-format-override table
const OFF_LCBPLFLFO = 0x2ee;
const OFF_FCPLCSPAMOM = 0x1da; // fibRgFcLcb97.fcPlcSpaMom — the main text's drawn-object anchors
const OFF_LCBPLCSPAMOM = 0x1de;
const OFF_FCPLCSPAHDR = 0x1e2; // fibRgFcLcb97.fcPlcSpaHdr — the headers' and footers' anchors
const OFF_LCBPLCSPAHDR = 0x1e6;
const OFF_FCDGGINFO = 0x22a; // fibRgFcLcb97.fcDggInfo — the OfficeArt drawings (OfficeArtContent)
const OFF_LCBDGGINFO = 0x22e;
const OFF_FCPLCFTXBXTXT = 0x25a; // fibRgFcLcb97.fcPlcftxbxTxt — the main text's text box stories
const OFF_LCBPLCFTXBXTXT = 0x25e;
const OFF_FCPLCFHDRTXBXTXT = 0x26a; // fibRgFcLcb97.fcPlcfHdrtxbxTxt — the headers' text box stories
const OFF_LCBPLCFHDRTXBXTXT = 0x26e;
const FLAG_ENCRYPTED = 0x0100; // FibBase.fEncrypted
const FLAG_WHICH_TBL = 0x0200; // FibBase.fWhichTblStm — 1 ⇒ 1Table, 0 ⇒ 0Table

const FC_COMPRESSED = 0x40000000; // FcCompressed.fCompressed — 8-bit piece
const FC_MASK = 0x3fffffff; // FcCompressed.fc — the 30-bit offset field

const FKP_SIZE = 512; // an FKP is one 512-byte page
const PN_MASK = 0x3fffff; // PnFkp.pn — the low 22 bits address the page
const CR = 0x0d; // paragraph mark

// sprm opcodes (§2.6.1). Operand size is `SPRA_LEN[sprm >> 13]`; spra 6 is
// variable (length-prefixed); other sprms are skipped by that size.
const SPRM_C_FRMARK_DEL = 0x0800; // text a tracked change deleted (w:del)
const SPRM_C_FBOLD = 0x0835;
const SPRM_C_FITALIC = 0x0836;
const SPRM_C_FSTRIKE = 0x0837; // struck through, a toggle
const SPRM_C_FSMALL_CAPS = 0x083a; // small capitals, a toggle
const SPRM_C_FCAPS = 0x083b; // capitals, a toggle
const SPRM_C_FVANISH = 0x083c; // hidden text, a toggle (w:vanish)
const SPRM_C_FWEB_HIDDEN = 0x0811; // hidden on a web page (w:webHidden)
const SPRM_C_FSPEC_VANISH = 0x0818; // a style separator's paragraph mark (w:specVanish)
const SPRM_C_ISS = 0x2a48; // 0 on the baseline, 1 superscript, 2 subscript
const SPRM_C_HPS_POS = 0x4845; // the text raised, in signed half-points (w:position)
const SPRM_C_DXA_SPACE = 0x8840; // space added after each character (signed twips)
const SPRM_C_CHAR_SCALE = 0x4852; // each character at this percentage of its width
const SPRM_C_KUL = 0x2a3e; // underline kind
const SPRM_C_HPS = 0x4a43; // font size, half-points
const SPRM_C_HPS_KERN = 0x484b; // the size its pairs are kerned from, half-points
const SPRM_C_FSPEC = 0x0855; // fSpec — special character (e.g. a picture placeholder)
const SPRM_C_FBIDI = 0x085a; // the run is right-to-left (w:rtl)
const SPRM_C_FCOMPLEX_SCRIPTS = 0x0882; // the run is complex script whole (w:cs)
const SPRM_C_FBOLD_BI = 0x085c; // bold, in a run so marked (w:bCs), a toggle
const SPRM_C_FITALIC_BI = 0x085d; // italic, in a run so marked (w:iCs), a toggle
const SPRM_C_HPS_BI = 0x4a61; // the size, in a run so marked (w:szCs), half-points
const SPRM_C_PIC_LOCATION = 0x6a03; // picture data offset into the Data stream
const SPRM_C_SYMBOL = 0x6a09; // a symbol character: the font (ftc), then its code
const SPRM_C_ISTD = 0x4a30; // the run's character style
const SPRM_C_RG_FTC0 = 0x4a4f; // the font of ASCII characters (an index into the font table)
const SPRM_C_RG_FTC1 = 0x4a50; // the font of East Asian characters
const SPRM_C_RG_FTC2 = 0x4a51; // the font of the other characters
const SPRM_C_FTC_BI = 0x4a5e; // the font of complex-script characters
const SPRM_C_CHS = 0xea08; // fChsDiff, then the charset the run's bytes are in
const SPRM_C_RG_LID0_80 = 0x486d; // the run's language
const SPRM_C_RG_LID1_80 = 0x486e; // the language of its East Asian text
const SPRM_C_RG_LID0 = 0x4873; // the run's language, Word 2000 on, over sprmCRgLid0_80
const SPRM_C_RG_LID1 = 0x4874; // the language of its East Asian text, over sprmCRgLid1_80
const SPRM_C_LID_BI = 0x485f; // the language of its complex-script text
const SPRM_C_CV = 0x6870; // the text colour, a COLORREF (Word 2000 on)
const SPRM_C_ICO = 0x2a42; // the text colour, an Ico of the 16-colour palette
const SPRM_C_HIGHLIGHT = 0x2a0c; // the highlighter's colour, an Ico (0 = none)
const SPRM_C_SHD = 0xca71; // the run's shading, an SDHOperand: cb, then a Shd
const SPRM_C_SHD80 = 0x4866; // the run's shading as Word 97 states it, a Shd80
const PIC_CHAR = 0x01; // the special character a picture occupies in the text
// The rule a page's notes open with, and the one where a note runs on from the
// page before, each alone in the header story that is its separator.
const NOTE_SEPARATORS: ReadonlyMap<number, NoteSeparatorKind> = new Map([
  [0x03, 'separator'],
  [0x04, 'continuationSeparator'],
]);
const NOTE_MARK = 0x02; // an automatically numbered note's reference, and its number in the note
const DRAWN_OBJECT = 0x08; // the special character a drawn object (FSPA) is anchored at
// The paragraph's justification: sprmPJc80 names the side of the page, left
// and right swapped in a right-to-left paragraph; sprmPJc the start or the end
// of its lines, as the docx w:jc does. Word for Mac writes sprmPJc80 for every
// alignment it sets and sprmPJc for every one but the start (dirdoc1-w.doc).
const SPRM_P_JC80 = 0x2403;
const SPRM_P_JC = 0x2461;
const SPRM_P_F_BIDI = 0x2441; // the paragraph runs right to left (w:bidi)
const SPRM_P_DXA_RIGHT = 0x840e; // right indent (twips)
const SPRM_P_DXA_LEFT = 0x840f; // left indent (twips)
const SPRM_P_DXA_LEFT1 = 0x8411; // first-line indent (twips, signed)
// The same three as Word 2000 and later write them beside the Word 97 ones (a
// list level of F10 states both), and as LibreOffice writes them alone.
const SPRM_P_DXA_RIGHT_2000 = 0x845d;
const SPRM_P_DXA_LEFT_2000 = 0x845e;
const SPRM_P_DXA_LEFT1_2000 = 0x8460;
const SPRM_P_DYA_BEFORE = 0xa413; // space before (twips)
const SPRM_P_DYA_AFTER = 0xa414; // space after (twips)
// The space before and the space after are the reader's own, HTML's (w:beforeAutospacing).
const SPRM_P_F_DYA_BEFORE_AUTO = 0x245b;
const SPRM_P_F_DYA_AFTER_AUTO = 0x245c;
const SPRM_P_F_NO_LINE_NUMB = 0x240c; // no numbers beside its lines (w:suppressLineNumbers)
const SPRM_P_F_CONTEXTUAL_SPACING = 0x246d; // no space between two of one style (w:contextualSpacing)
// Whether its East Asian letters stand apart from Latin ones (w:autoSpaceDE) and from
// digits (w:autoSpaceDN). They do where nothing is said.
const SPRM_P_F_AUTO_SPACE_DE = 0x2437;
const SPRM_P_F_AUTO_SPACE_DN = 0x2438;
const SPRM_P_DYA_LINE = 0x6412; // line spacing (LSPD)
const SPRM_P_F_IN_TABLE = 0x2416; // paragraph is in a table
const SPRM_P_F_TTP = 0x2417; // table terminating paragraph (end of row)
const SPRM_P_F_WIDOW_CONTROL = 0x2431; // widow and orphan control
const SPRM_P_F_KEEP = 0x2405; // keep the paragraph's lines together
const SPRM_P_F_KEEP_FOLLOW = 0x2406; // keep the paragraph with the next
const SPRM_P_F_PAGE_BREAK_BEFORE = 0x2407; // the paragraph starts a new page
const SPRM_P_OUT_LVL = 0x2640; // the paragraph's outline level (0–8, or 9 for body text)
// [MS-DOC] §2.6.2 — the text frame a paragraph stands in (docx `w:framePr`).
const SPRM_P_PC = 0x261b; // PositionCodeOperand: what the frame's place is measured from
const SPRM_P_DXA_ABS = 0x8418; // XAS: the frame's x, or an alignment
const SPRM_P_DYA_ABS = 0x8419; // YAS: the frame's y, or an alignment
const SPRM_P_DXA_WIDTH = 0x841a; // the frame's width (twips)
const SPRM_P_W_HEIGHT_ABS = 0x442b; // WHeightAbs: the frame's height, and whether at least
const SPRM_P_WR = 0x2423; // how the text runs past the frame
const SPRM_P_DXA_FROM_TEXT = 0x842f; // the frame's horizontal distance from the text (twips)
const SPRM_P_DYA_FROM_TEXT = 0x842e; // its vertical distance from the text (twips)
const SPRM_P_FRAME_TEXT_FLOW = 0x443a; // which way the frame's lines run (see TEXT_FLOWS)
const SPRM_P_DCS = 0x442c; // DCS: the paragraph is a drop cap, and how many lines deep
const SPRM_P_SHD80 = 0x442d; // the paragraph's shading as Word 97 states it, a Shd80
const SPRM_P_SHD = 0xc64d; // the paragraph's shading, an SDHOperand: cb, then a Shd
// The paragraph's rules, top, left, bottom, right and between: a Brc80 each as
// Word 97 states them, and a Brc each (cb, then the Brc) with their exact
// colours, as Word 2000 on writes beside them (§2.6.2).
const SPRM_P_BRC_80 = [0x6424, 0x6425, 0x6426, 0x6427, 0x6428] as const;
const SPRM_P_BRC = [0xc64e, 0xc64f, 0xc650, 0xc651, 0xc652] as const;
const PARA_BRC_SIDES = ['top', 'left', 'bottom', 'right', 'between'] as const;
const SPRM_P_HUGE_PAPX = 0x6646; // the paragraph's properties are in the Data stream, at this offset
const BODY_TEXT_LEVEL = 9; // sprmPOutLvl's "body text", the highest value it may take
const SPRM_T_DEF_TABLE = 0xd608; // table definition (cell boundaries + descriptors)
const SPRM_T_DEF_TABLE_SHD = 0xd612; // per-cell shading array (Shd: cvFore/cvBack/ipat)
const SPRM_T_DEF_TABLE_SHD80 = 0xd609; // the same as Word 97 states it, an Shd80 per cell
const SPRM_T_TABLE_BORDERS_80 = 0xd605; // the table's six borders, a Brc80 each
const SPRM_T_TABLE_BORDERS = 0xd613; // the same with their exact colours, a Brc each (Word 2000 on)
// Each cell's border colours, a COLORREF per cell for one side: the exact
// colour of a TC80 border, whose ico names only the nearest of 16.
const SPRM_T_CELL_COLORS: ReadonlyArray<readonly [number, 'top' | 'left' | 'bottom' | 'right']> = [
  [0xd61a, 'top'],
  [0xd61b, 'left'],
  [0xd61c, 'bottom'],
  [0xd61d, 'right'],
];
// Each cell's four border types, a brcType byte each (top, left, bottom,
// right), cell after cell: Word writes it beside a TC80 that has a type its
// Brc80 cannot name (`outset`, `inset`), and the TC80 a type it can.
const SPRM_T_CELL_BRC_TYPE = 0xd662;
const SPRM_T_TABLE_HEADER = 0x3404; // the row repeats at the top of every page the table runs onto
const SPRM_T_F_CANT_SPLIT = 0x3403; // the row is not broken across pages
const SPRM_T_F_CANT_SPLIT_90 = 0x3466; // the same, as Word 97 states it
const SPRM_T_DYA_ROW_HEIGHT = 0x9407; // the row's height (twips: > 0 at least, < 0 exactly)
const SPRM_T_DXA_GAP_HALF = 0x9602; // half the space between cells: each cell's text inset (Word 97)
const SPRM_T_TEXT_FLOW = 0x7629; // cells itcFirst to itcLim (u8 each) and their TextFlow (u16)
const SPRM_T_CELL_PADDING_DEFAULT = 0xd634; // the cells' default padding, a CSSA (Word 2000 on)
const FTS_DXA = 3; // a width in twips (Fts)
const MAX_ROW_CELLS = 256; // a row's cell count is small; guard a crafted huge array
const SPRM_P_ILVL = 0x260a; // list level (0–8)
const SPRM_P_ILFO = 0x460b; // list-format override index (>0 ⇒ the paragraph is a list item)
const SPRM_S_BKC = 0x3009; // where the section starts (bkc)
// The section's columns (§2.6.4): how many, less one; the space between them
// where they are even, which they are unless the section says otherwise; each
// one's width and the space after it where they are not; and the rule between.
const SPRM_S_C_COLUMNS = 0x500b;
const SPRM_S_DXA_COLUMNS = 0x900c;
const SPRM_S_F_EVENLY_SPACED = 0x3005;
const SPRM_S_DXA_COL_WIDTH = 0xf203; // the column's index (u8), its width (twips)
const SPRM_S_DXA_COL_SPACING = 0xf204; // the index of the column before the space, the space
const SPRM_S_L_BETWEEN = 0x3019;
const MAX_COLUMNS = 44; // sprmSCcolumns holds 43 at most
const SPRM_S_TEXT_FLOW = 0x5033; // which way the section's lines run (see TEXT_FLOWS)
const SPRM_S_F_TITLE_PAGE = 0x300a; // the section's first page has its own header/footer
const SPRM_S_NFC_PGN = 0x300e; // the numerals of the section's page numbers (MSONFC)
const SPRM_S_NFC_FTN_REF = 0x5040; // the numerals of the section's footnotes (MSONFC)
const SPRM_S_NFC_EDN_REF = 0x5042; // the numerals of the section's endnotes (MSONFC)
// Where the section's footnotes and endnotes start their count again (Rnc: 0
// never, 1 at the section, 2 on each page) and the number they start at, as
// Word writes them: its .doc of our probe nstd states 0x303C = 1 and 0x503F =
// 10 for a section of footnotes starting again at 10 (20.12).
const SPRM_S_RNC_FTN = 0x303c;
const SPRM_S_RNC_EDN = 0x303e;
const SPRM_S_N_FTN = 0x503f;
const SPRM_S_N_EDN = 0x5041;
// The numbers beside the section's lines (w:lnNumType): every how many lines one is
// printed (0: none), how many lines are passed over before the first, how far they
// stand off the text in twips (0: Word's own) and where the count starts again.
const SPRM_S_N_LNN_MOD = 0x5015;
const SPRM_S_LNN_MIN = 0x501b;
const SPRM_S_DXA_LNN = 0x9016;
const SPRM_S_LNC = 0x3013;
const SPRM_S_F_PGN_RESTART = 0x3011; // the section's page numbers start again
const SPRM_S_PGN_START_97 = 0x501c; // the number they start again at
const SPRM_S_XA_PAGE = 0xb01f; // section page width in twips (xaPage)
const SPRM_S_YA_PAGE = 0xb020; // section page height in twips (yaPage)
const SPRM_S_DXA_LEFT = 0xb021; // left margin (twips)
const SPRM_S_DXA_RIGHT = 0xb022; // right margin (twips)
const SPRM_S_DYA_TOP = 0x9023; // top margin (twips, signed: < 0 ⇒ exactly that)
const SPRM_S_DYA_BOTTOM = 0x9024; // bottom margin (twips, signed likewise)
const SPRM_S_DYA_HDR_TOP = 0xb017; // header's distance from the top edge (twips)
const SPRM_S_DYA_HDR_BOTTOM = 0xb018; // footer's distance from the bottom edge (twips)
const SPRM_S_DZA_GUTTER = 0xb025; // binding space beside the left margin (twips)
// Which header and footer stories the section has — read only from a Word 6
// file, where it says which the Plcfhdd holds (Word 97's holds all six).
const SPRM_S_GPRF_IHDT = 0x3014;
// The page's rules, top, left, bottom, right: a Brc80 each as Word 97 states
// them, then a Brc each (a count byte, then the Brc) with their exact colours,
// and sprmSPgbProp, whose pgbApplyTo (bits 0–2) draws them on the section's
// first page alone (1) or on all its pages but the first (2), and whose
// pgbOffsetFrom (bits 5–7) measures their space from the paper's edge (1) or
// from the text (0). Word for Mac writes them so for the .doc it saves from our
// probes pgb6 (w:pgBorders in each pattern, each side its own colour) and pgb7
// (w:display), the property only where it is not 0.
const SPRM_S_BRC_80 = [0x702b, 0x702c, 0x702d, 0x702e] as const;
const SPRM_S_BRC = [0xd234, 0xd235, 0xd236, 0xd237] as const;
const SPRM_S_PGB_PROP = 0x522f;
const PAGE_BRC_SIDES = ['top', 'left', 'bottom', 'right'] as const;
const MAX_PAGE_TWIPS = 31680; // Word's max page dimension (22 inches) — sanity bound
const SPRA_LEN = [1, 1, 2, 4, 2, 2, 0, 3];
// spra-6 sprms whose operand is prefixed by a 2-byte (not 1-byte) length. Only
// sprmTDefTable: sprmPChgTabsPapx (0xC60D) was listed here too, and its cb read
// as two bytes with the deletion count ran past the grpprl whenever it deleted
// a stop, losing every sprm after it — a centring read as left.
const SPRM_LONG_OPERAND = new Set([0xd608]); // sprmTDefTable
// [MS-DOC] §2.6.2 — the paragraph's custom tab stops: sprmPChgTabsPapx (a
// PChgTabsPapxOperand, in PAPXs and styles) and sprmPChgTabs (§2.9.182
// PChgTabsOperand, whose deletions carry a tolerance each). Both delete stops
// from the ones the paragraph has so far, then add their own.
const SPRM_P_CHG_TABS_PAPX = 0xc60d;
const SPRM_P_CHG_TABS = 0xc615;
// PChgTabsDel / PChgTabsDelClose — a deletion takes out any stop within 25
// twips of where it is, or within its rgdxaClose if that is wider.
const TAB_DEL_CLOSE_MIN = 25;
// sprmPChgTabs' cb of 255: the operand is longer than a byte can say, and its
// size is read from its own counts.
const CB_COMPUTED = 255;
const MAX_TABS = 64; // PChgTabsAdd.cTabs and PChgTabsDel.cTabs — at most 64 each

const CELL_MARK = 0x07; // ends a table cell (and, on the TTP, a row)
const PAGE_BREAK = 0x0c; // a manual page break — or, closing a section, its section mark
const COLUMN_BREAK = 0x0e; // a manual column break
const LINE_BREAK = 0x0b; // a manual line break, within the paragraph
const TAB = 0x09; // a tab character
const FIELD_BEGIN = 0x13; // a field begins; its code (read, never shown) follows
const FIELD_SEPARATOR = 0x14; // the code ends; the cached result (shown) follows
const FIELD_END = 0x15; // the field ends
// The two hyphens Word writes as control characters: a w:noBreakHyphen and a
// w:softHyphen (our probe shydoc1, 17.12: Word for Mac saves them so, and a
// U+00AD typed in the text as 0xAD).
const NON_BREAKING_HYPHEN = 0x1e;
const OPTIONAL_HYPHEN = 0x1f;
const SOFT_HYPHEN_CODE = 0xad; // U+00AD typed in the text
const MAX_FIELD_INSTR = 64; // how much of a field's code is read for its keyword and switches

const MAX_TEXT = 1 << 24; // 16M-char guard against a crafted piece table

const STK_PARAGRAPH = 1; // a paragraph style (Stdf.stk)
const STK_CHARACTER = 2; // a character style
const ISTD_NIL = 0x0fff; // no style: the istdBase of a style based on none
// StdfBase.sti of Word's "heading 1" … "heading 9" (the "Index within Built-in
// Styles" of ECMA-376 Part 1 §17.7.4.9, which [MS-DOC] §2.9.260 points to).
const STI_HEADING_1 = 1;
const STI_HEADING_9 = 9;
const STI_LINE_NUMBER = 40; // …and of the character style of its line numbers
const MAX_STYLE_DEPTH = 16; // a chain of bases longer than this is a loop
// What a run is set in when neither its CHPX nor its styles say: [MS-DOC]
// §2.6.1 gives sprmCHps a default of 20 half-points. Word for Mac reads F13,
// its own .doc of a .docx that states no size, at 10 pt (`font size of font
// object`, 2026-12-14), and LibreOffice writes F13's Normal style back with
// w:sz 20. Read without it, such a run fell to the cascade root's 11 pt.
// sprmCHpsBi's default is 20 as well, the size Word gives a .docx run marked
// w:rtl or w:cs that no layer gives a w:szCs (see `withComplexScriptForm`).
const DEFAULT_CHARS: DocCharProps = { sizeHalfPts: 20, sizeBiHalfPts: 20 };

/** Run (character) formatting decoded from a CHPX grpprl. */
export interface DocCharProps {
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** Word `kul` underline code (0 = none). */
  readonly underlineKul?: number;
  /** Font size in half-points. */
  readonly sizeHalfPts?: number;
  /**
   * Bold, italic and the size (half-points) of a run marked `rtl` or
   * `complexScript`, which Word sets it in instead of the three above —
   * `sprmCFBoldBi`, `sprmCFItalicBi`, `sprmCHpsBi`.
   */
  readonly boldBi?: boolean;
  readonly italicBi?: boolean;
  readonly sizeBiHalfPts?: number;
  /** The font of ASCII characters, by name — `sprmCRgFtc0`. */
  readonly fontAscii?: string;
  /** The font of East Asian characters — `sprmCRgFtc1`. */
  readonly fontEastAsia?: string;
  /** The font of the characters neither ASCII nor East Asian — `sprmCRgFtc2`. */
  readonly fontOther?: string;
  /** The font of complex-script characters — `sprmCFtcBi`. */
  readonly fontBi?: string;
  /** The run is right-to-left — `sprmCFBiDi`, the docx `w:rtl`. */
  readonly rtl?: boolean;
  /** The run is complex script whole — `sprmCFComplexScripts`, the docx `w:cs`. */
  readonly complexScript?: boolean;
  /**
   * The run's language, a LCID — `sprmCRgLid0` (or `sprmCRgLid0_80`), the docx
   * `w:lang @w:val`: what Word spells a list number in words in, its mark's.
   */
  readonly lid?: number;
  /** The language of its East Asian text — `sprmCRgLid1`, `w:lang @w:eastAsia`. */
  readonly lidEastAsia?: number;
  /** The language of its complex-script text — `sprmCLidBi`, `w:lang @w:bidi`. */
  readonly lidBi?: number;
  /** The character is special — `sprmCFSpec` (e.g. a picture placeholder). */
  readonly fSpec?: boolean;
  /** `sprmCPicLocation` — offset into the `Data` stream of the picture's PICF. */
  readonly picOffset?: number;
  /**
   * `sprmCSymbol` — the character is one of a symbol font, the docx `w:sym`:
   * the font it is taken from, by name, and its code there. The text holds a
   * `(` where it stands.
   */
  readonly symbol?: { readonly font?: string; readonly code: number };
  /**
   * The text colour, as an upper-case 6-hex RGB or `'auto'`: `sprmCCv` where
   * the grpprl has it (the exact colour, which Word 2000 on writes), else the
   * palette colour of `sprmCIco`, where 0 is auto.
   */
  readonly color?: string;
  /** `sprmCHighlight` — the highlighter's colour, a 6-hex RGB, or `'none'`. */
  readonly highlight?: string;
  /**
   * `sprmCFRMarkDel` — deleted by a tracked change (`w:del`). Such text is left
   * out as the text is read; on a table row's mark it deletes the row.
   */
  readonly deleted?: boolean;
  /** `sprmCFStrike` — struck through. */
  readonly strike?: boolean;
  /** `sprmCFCaps` — shown in capitals, whatever the text stores. */
  readonly caps?: boolean;
  /** `sprmCFSmallCaps` — its lower-case letters shown as small capitals. */
  readonly smallCaps?: boolean;
  /** `sprmCFVanish` — hidden text (`w:vanish`). */
  readonly hidden?: boolean;
  /** `sprmCFWebHidden` — hidden where the document is shown as a web page. */
  readonly webHidden?: boolean;
  /** `sprmCFSpecVanish` — a hidden paragraph mark that is a style separator's. */
  readonly specVanish?: boolean;
  /** `sprmCIss` — set above or below the baseline (`w:vertAlign`). */
  readonly vertAlign?: 'baseline' | 'superscript' | 'subscript';
  /** `sprmCHpsPos` — raised (lowered where negative), in half-points (`w:position`). */
  readonly raiseHalfPts?: number;
  /** `sprmCDxaSpace` — space after each character, in twips (negative tightens). */
  readonly spacingTwips?: number;
  /** `sprmCCharScale` — each character at this percentage of its own width. */
  readonly charScale?: number;
  /** `sprmCHpsKern` — the size its pairs are kerned from, in half-points; 0 for not at all. */
  readonly kernHalfPts?: number;
  /**
   * `sprmCShd` (or `sprmCShd80`) — what is painted behind the run's glyphs, the
   * pattern already blended over the fill: a 6-hex RGB, or `'none'`.
   */
  readonly shading?: string;
}

type FontKey = 'fontAscii' | 'fontEastAsia' | 'fontOther' | 'fontBi';

/**
 * Where a floating picture stands ([MS-DOC] FSPA, with what its
 * OfficeArt shape says about it, [MS-ODRAW]): its top-left corner in
 * twips from the origin `bx`/`by` name, how text runs past it and the
 * alignment that replaces the offset where the shape states one.
 */
export interface DocFloat {
  /** FSPA `xaLeft` — twips from the horizontal origin. */
  readonly xTwips: number;
  /** FSPA `yaTop` — twips from the vertical origin. */
  readonly yTwips: number;
  /** FSPA `bx` — 0 the margin, 1 the page, 2 the column. */
  readonly bx: number;
  /** FSPA `by` — 0 the margin, 1 the page, 2 the paragraph. */
  readonly by: number;
  /** FSPA `wr` — 0 and 2 square, 1 top and bottom, 3 none, 4 tight, 5 through. */
  readonly wr: number;
  /** FSPA `wrk` — the sides text may stand on: 0 both, 1 left, 2 right, 3 the larger. */
  readonly wrk: number;
  /** FSPA `fBelowText` — behind the text. */
  readonly belowText: boolean;
  /** Whether it may overlap no other anchored drawing. */
  readonly noOverlap?: true;
  /** The shape's place among its drawing's, which lists them from the back to the front. */
  readonly order: number;
  /** The drawing is turned about its centre. */
  readonly turned?: true;
  /** OfficeArt `posh` — 0 absolute, 1 left, 2 centre, 3 right, 4 inside, 5 outside. */
  readonly posh?: number;
  /** OfficeArt `posrelh` — 0 the margin, 1 the page, 2 the column, 3 the character. */
  readonly posrelh?: number;
  /** OfficeArt `posv` — 0 absolute, 1 top, 2 centre, 3 bottom, 4 inside, 5 outside. */
  readonly posv?: number;
  /** OfficeArt `posrelv` — 0 the margin, 1 the page, 2 the paragraph, 3 the line. */
  readonly posrelv?: number;
  /**
   * OfficeArt `dxWrapDistLeft` … `dyWrapDistBottom` — how far wrapped text
   * stays off each side, in EMUs; absent ones are the defaults, an eighth of
   * an inch beside the picture and nothing above and below.
   */
  readonly wrapDistEmu: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
  /** OfficeArt `pWrapPolygonVertices` — the outline that text hugs, in 21600ths of the drawing. */
  readonly wrapPolygon?: ReadonlyArray<readonly [x: number, y: number]>;
}

/** How a drawing is mirrored in its box, and turned about its centre ([MS-ODRAW] FSP, `rotation`). */
export interface DocSpin {
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /** Clockwise as it is seen, in degrees. */
  readonly rotationDeg?: number;
}

/** An embedded picture: the extracted image bytes and its display size (twips), before it is turned. */
export interface DocPicture extends DocSpin {
  readonly bytes: Uint8Array;
  readonly widthTwips: number;
  readonly heightTwips: number;
  /** Set when the picture floats: a drawn object anchored at a 0x08 character. */
  readonly float?: DocFloat;
  /** The colours it is drawn in: a watermark's washout, greys. */
  readonly tints?: PictureLook;
  /** The part of it its frame shows (see {@link pictureCrop}). */
  readonly crop?: ImageCrop;
}

/**
 * A drawn object that is no picture — an autoshape, a line, a freeform, a text
 * box or a group of them — as its OfficeArt shape states it ([MS-ODRAW]).
 */
export interface DocShape {
  /** The width of the shape's own box, before it is turned. */
  readonly widthTwips: number;
  /** The height of the shape's own box, before it is turned. */
  readonly heightTwips: number;
  /** The MSOSPT shape type (the FSP's recInstance). */
  readonly shapeType: number;
  /** A freeform's own path (pVertices and pSegmentInfo), in its geometry box. */
  readonly path?: OfficeArtGeometry;
  /** The adjust values it states, in its type's own order (see {@link statedAdjust}). */
  readonly adjust?: ReadonlyArray<number | undefined>;
  /** The fill colour as 6-hex; absent when the shape is not filled. */
  readonly fillHex?: string;
  /** How opaque that colour is, `0..1`; absent, it is opaque. */
  readonly fillAlpha?: number;
  /** The picture the shape is filled with, or is (a picture in a group). */
  readonly picture?: Uint8Array;
  /** The part of a picture in a group that its frame shows. */
  readonly crop?: ImageCrop;
  /** The colours a picture in a group is drawn in. */
  readonly tints?: PictureLook;
  /** The picture fill repeats at its own size (a texture) rather than stretching. */
  readonly tiled?: boolean;
  /** A shaded fill, as the shape states it. */
  readonly gradient?: OfficeShade;
  /** The outline; absent when the shape has none. */
  readonly line?: OfficeArtLine;
  /** FSP fFlipH — mirrored left to right. */
  readonly flipH?: boolean;
  /** FSP fFlipV — mirrored top to bottom. */
  readonly flipV?: boolean;
  /** OfficeArt `rotation` — degrees, clockwise. */
  readonly rotationDeg?: number;
  /** A text box's words. */
  readonly text?: DocShapeText;
  /** The words the shape IS, where it is WordArt, a text watermark among it. */
  readonly textPath?: TextPath;
  /** A group's members, each at its offset (twips) inside the group's box. */
  readonly children?: ReadonlyArray<{
    readonly shape: DocShape;
    readonly xTwips: number;
    readonly yTwips: number;
  }>;
  /** Where the shape floats: set on the shape an anchor names, not on a group's members. */
  readonly float?: DocFloat;
}

/** A text box's words, how far in from the box's edges they are set, and how. */
export interface DocShapeText {
  readonly paragraphs: ReadonlyArray<DocParagraph>;
  /** dxTextLeft … dyTextBottom, in EMUs. */
  readonly insetsEmu: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
  /** anchorText — 0 top, 1 middle, 2 bottom; 3 to 9 the same, centred or on a baseline. */
  readonly anchor: number;
  /** txflTextFlow — 0 across, 1, 3 and 5 top to bottom, 2 bottom to top. */
  readonly flow: number;
  /** WrapText 2 — the lines run as far as their words do. */
  readonly noWrap: boolean;
  /**
   * The box is one of a chain of linked boxes: the story they share (in the
   * main text's or the headers' list) and the box's place in it, 0 the box
   * that holds the words.
   */
  readonly chain?: { readonly story: number; readonly header: boolean; readonly seq: number };
}

/** What a drawn object's anchor character stands for: a picture or a shape. */
export type DocAnchored = { readonly picture: DocPicture } | { readonly shape: DocShape };

/**
 * The drawn objects of a document that are not read, by kind: text boxes whose
 * story is not there, shapes with nothing to draw them by (a type with no
 * preset and no path of its own, or a member with no place in its group) and
 * pictures, inline or floating, whose bytes are missing or in a format the
 * reader does not decode (a Mac PICT).
 */
export interface DocDrawingsNotRead {
  readonly textBoxes: number;
  readonly shapes: number;
  readonly pictures: number;
}

/**
 * One border line (DOC-11) from a Brc80 or a Brc: its pattern, width and
 * colour.
 */
export interface DocBorder {
  /**
   * The line's pattern, its `brcType` by the §17.18.2 ST_Border name a .docx
   * spells it with (`single`, `dotDash`, `thinThickSmallGap`…).
   */
  readonly lineType: string;
  /** `dptLineWidth`: the width of one of its lines, in eighths of a point. */
  readonly widthEighths: number;
  readonly colorHex: string;
  /** `dptSpace`: how far the line stands off the text it frames, in points. */
  readonly spacePt?: number;
  /** `fShadow`: the line casts a shadow (§17.3.4 `w:shadow`). */
  readonly shadow?: boolean;
}

/**
 * A paragraph's rule on one side as its sprm states it: a line, or `'none'`
 * where the sprm takes away the line its style draws there (a Brc of no line,
 * or brcNil).
 */
export type DocParaEdge = DocBorder | 'none';

/**
 * A cell edge as its TC80 states it: a line, `'none'` where the cell takes the
 * table's border away (`brcType` 0 with any other byte set, or brcNil), and
 * absent where all four bytes are 0, the cell stating nothing and the table's
 * border holding. Word for Mac writes a .docx cell's `w:val="none"` edge as
 * width 4, type 0, and draws that edge, and a brcNil one, without the table's
 * line; an edge it writes all zero it draws with it.
 */
export type DocCellEdge = DocBorder | 'none';

/**
 * A table's own borders (`sprmTTableBorders`, or Word 97's
 * `sprmTTableBorders80`): the line each outer side and each inside edge takes
 * where a cell's TC80 states none. A side with no line is absent.
 */
export interface DocTableBorders {
  readonly top?: DocBorder;
  readonly left?: DocBorder;
  readonly bottom?: DocBorder;
  readonly right?: DocBorder;
  readonly insideH?: DocBorder;
  readonly insideV?: DocBorder;
}

/**
 * A table cell's TC80 descriptor (DOC-11): its four edge borders and its
 * vertical-merge marker (`restart` = the top of a vertical span, `continue` = a
 * cell merged into the one above). Carried per cell on the row's TTP.
 */
export interface DocTc {
  readonly borders?: {
    readonly top?: DocCellEdge;
    readonly left?: DocCellEdge;
    readonly bottom?: DocCellEdge;
    readonly right?: DocCellEdge;
  };
  readonly vMerge?: 'restart' | 'continue';
  /**
   * The horizontal merge of Word 97 (`tcgrf` fFirstMerged, fMerged): `first`
   * opens a run of merged cells, `merged` is merged into the cell before it.
   */
  readonly hMerge?: 'first' | 'merged';
  /** `tcgrf` vertAlign — where the cell's text sits in a taller cell; absent, the top. */
  readonly vertAlign?: 'center' | 'bottom';
  /** `tcgrf` textFlow, or `sprmTTextFlow` over it — which way its lines run; absent, level. */
  readonly textFlow?: DocTextFlow;
}

/**
 * One custom tab stop ([MS-DOC] PChgTabsAdd and its TBD): where it stands, in
 * twips from the text margin (signed), how text sits against it — `jc`, a
 * TabJC: 0 left, 1 center, 2 right, 3 decimal, 4 bar, 6 list — and the leader
 * drawn up to it — `tlc`, a TabLC: 0 none, 1 dot, 2 hyphen, 3 underscore,
 * 4 heavy (drawn as the underscore), 5 middle dot, 7 none.
 */
export interface DocTab {
  readonly posTwips: number;
  readonly jc: number;
  readonly tlc: number;
}

/** Paragraph formatting decoded from a PAPX grpprl. */
export interface DocParaProps {
  /**
   * Word justification (0 left, 1 center, 2 right, 3 both, 4 distribute), left
   * and right the start and the end of the paragraph's lines, as the docx
   * `w:jc`.
   */
  readonly jc?: number;
  /** The paragraph runs right to left: sprmPFBiDi, the docx `w:bidi`. */
  readonly bidi?: boolean;
  readonly indentLeftTwips?: number;
  readonly indentRightTwips?: number;
  /** First-line indent, signed (negative = hanging). */
  readonly indentFirstTwips?: number;
  readonly spaceBeforeTwips?: number;
  readonly spaceAfterTwips?: number;
  /** The space before is HTML's, whatever length is stated — `sprmPFDyaBeforeAuto`. */
  readonly spaceBeforeAuto?: boolean;
  /** The space after is HTML's, whatever length is stated — `sprmPFDyaAfterAuto`. */
  readonly spaceAfterAuto?: boolean;
  /** No space stands between it and one of its own style — `sprmPFContextualSpacing`. */
  readonly contextualSpacing?: boolean;
  /** East Asian letters stand apart from Latin ones beside them — `sprmPFAutoSpaceDE`. */
  readonly spaceBesideLatin?: boolean;
  /** …and from digits — `sprmPFAutoSpaceDN`. */
  readonly spaceBesideDigits?: boolean;
  /** The numbers beside the section's lines pass it over — `sprmPFNoLineNumb`. */
  readonly noLineNumbers?: boolean;
  /**
   * `sprmPDyaLine` — the LSPD (§2.9.150): with `multiple`, `dyaLine` is the
   * spacing in 240ths of a line (240 single, 360 one and a half); without it,
   * the line is at least `dyaLine` twips tall, or exactly −`dyaLine` twips when
   * that is negative.
   */
  readonly lineSpacing?: { readonly dyaLine: number; readonly multiple: boolean };
  /** The paragraph is in a table — `sprmPFInTable`. */
  readonly inTable?: boolean;
  /** This is the row's terminating paragraph (TTP) — `sprmPFTtp`. */
  readonly rowEnd?: boolean;
  /**
   * `sprmTDefTable` rgdxaCenter — the (cols+1) cell-boundary x-positions (twips);
   * present on the TTP. Cell `i` width = `edge[i+1] − edge[i]`.
   */
  readonly cellEdgesTwips?: ReadonlyArray<number>;
  /**
   * `sprmTDefTable` TC80 per-cell descriptors (borders + vertical merge), one per
   * cell, present on the TTP alongside `cellEdgesTwips` (DOC-11).
   */
  readonly cellDescriptors?: ReadonlyArray<DocTc>;
  /**
   * `sprmTDefTableShd` — each cell's background fill hex (cvBack), or `undefined`
   * for an auto (no-fill) cell. Indexed parallel to `cellDescriptors`.
   */
  readonly cellShadings?: ReadonlyArray<string | undefined>;
  /**
   * `sprmTTableBorders` (over Word 97's `sprmTTableBorders80`) — the table's
   * own borders as the row states them; present on the TTP. A row that states
   * none has no table borders: Word draws no grid the file does not hold.
   */
  readonly tableBorders?: DocTableBorders;
  /** `sprmTTableHeader` — the row repeats at the top of each page the table runs onto. */
  readonly rowHeader?: boolean;
  /** `sprmTFCantSplit` (or Word 97's `sprmTFCantSplit90`) — the row is not broken across pages. */
  readonly rowCantSplit?: boolean;
  /** `sprmTDyaRowHeight` — the row's height in twips: > 0 at least that, < 0 exactly its size. */
  readonly rowHeightTwips?: number;
  /**
   * The cells' default padding in twips, by side: what `sprmTCellPaddingDefault`
   * states, over `sprmTDxaGapHalf` — Word 97's inset of each cell's text — on
   * the left and right.
   */
  readonly cellPaddingTwips?: {
    readonly top?: number;
    readonly left?: number;
    readonly bottom?: number;
    readonly right?: number;
  };
  /** `sprmPIlfo` — list-format override index (>0 ⇒ the paragraph is a list item). */
  readonly listIlfo?: number;
  /** `sprmPIlvl` — list level (0–8). */
  readonly listIlvl?: number;
  /** `sprmPFWidowControl` — no first or last line left alone on a page. */
  readonly widowControl?: boolean;
  /** `sprmPFKeepFollow` — on the same page as the start of the next paragraph. */
  readonly keepNext?: boolean;
  /** `sprmPFKeep` — every line on one page. */
  readonly keepLines?: boolean;
  /** `sprmPFPageBreakBefore` — the paragraph starts a new page. */
  readonly pageBreakBefore?: boolean;
  /**
   * The text frame the paragraph stands in ([MS-DOC] §2.6.2), each sprm's
   * operand as it is, field by field so that a paragraph changing one of
   * them keeps its style's others: `sprmPPc`'s byte, `sprmPDxaAbs`/
   * `sprmPDyaAbs` (XAS/YAS), `sprmPDxaWidth`, `sprmPWHeightAbs`, `sprmPWr`,
   * `sprmPDxaFromText`/`sprmPDyaFromText` and `sprmPDcs`.
   */
  readonly framePc?: number;
  readonly frameXas?: number;
  readonly frameYas?: number;
  readonly frameWidthTwips?: number;
  readonly frameHeightAbs?: number;
  readonly frameWr?: number;
  readonly frameHSpaceTwips?: number;
  readonly frameVSpaceTwips?: number;
  readonly frameDcs?: number;
  /** `sprmPFrameTextFlow` — which way the frame's lines run; absent, level. */
  readonly frameTextFlow?: DocTextFlow;
  /**
   * `sprmPShd` (or `sprmPShd80`) — what is painted behind the paragraph, the
   * pattern already blended over the fill: a 6-hex RGB, or `'none'`, which
   * takes away what its style paints.
   */
  readonly shading?: string;
  /**
   * `sprmPBrcTop`, `sprmPBrcLeft`, `sprmPBrcBottom`, `sprmPBrcRight` and
   * `sprmPBrcBetween` (or Word 97's `…80` of each): the paragraph's rules,
   * each side on its own, so that a paragraph stating one side keeps its
   * style's others.
   */
  readonly brcTop?: DocParaEdge;
  readonly brcLeft?: DocParaEdge;
  readonly brcBottom?: DocParaEdge;
  readonly brcRight?: DocParaEdge;
  readonly brcBetween?: DocParaEdge;
  /**
   * The zero-based outline level, 0–8, or 9 for body text: `sprmPOutLvl`
   * ([MS-DOC] §2.6.2), the style's or the paragraph's own, or the level a
   * built-in heading style fixes (see {@link DocStyles}).
   */
  readonly outlineLevel?: number;
  /**
   * The paragraph's custom tab stops in ascending position: its style's (and
   * that style's bases'), as the tab sprms of each style down the chain and of
   * the paragraph's own PAPX delete and add them. Absent when none of them
   * says anything about tabs.
   */
  readonly tabs?: ReadonlyArray<DocTab>;
}

/** One maximal same-formatting run of text, or an embedded picture. */
export interface DocRun {
  readonly text: string;
  readonly props: DocCharProps;
  /** Set instead of `text` when the run is an embedded picture. */
  readonly picture?: DocPicture;
  /** Set instead of `text` when the run is a floating shape's anchor. */
  readonly shape?: DocShape;
  /** The run is a manual page break (0x0C), alone in a run with no text. */
  readonly pageBreak?: boolean;
  /** The run is a manual column break (0x0E), alone in a run whose text is `\n`. */
  readonly columnBreak?: boolean;
  /**
   * The run is the result of a page field (see `Run.field`), whose `text` is
   * the number Word cached when it last saved.
   */
  readonly field?: PageField;
  /** What follows the field's name in its code (see `Run.fieldSwitches`). */
  readonly fieldSwitches?: string;
  /**
   * The run refers to a footnote or an endnote, by its id (its 1-based place
   * in [MS-DOC] PlcffndRef / PlcfendRef). An automatically numbered one has
   * no text; one with a mark of its own (FRD.nAuto 0) has the mark's first
   * character, and `customMark`.
   */
  readonly footnoteRef?: string;
  readonly endnoteRef?: string;
  readonly customMark?: true;
  /** The run's text is a symbol font's characters, read as they draw (`sprmCSymbol`). */
  readonly symbolsRead?: true;
  /** Where `symbolsRead`: the codes it was read from, a code point for each of its text's. */
  readonly writtenAs?: string;
  /** The symbol face such characters are drawn in, where the run keeps its own (see `Run.symbolFont`). */
  readonly symbolFont?: string;
  /** In a note, the note's own number (its 0x02 character): a run with no text. */
  readonly noteNumber?: true;
  /** In a separator's story, the rule (its 0x03 or 0x04 character): a run with no text. */
  readonly noteSeparator?: NoteSeparatorKind;
  /** The run is a U+00AD typed in the text, alone in a run (see `Run.literalSoftHyphen`). */
  readonly literalSoftHyphen?: true;
}

/** One paragraph: its runs plus the decoded paragraph properties. */
export interface DocParagraph {
  readonly runs: ReadonlyArray<DocRun>;
  readonly props: DocParaProps;
  /** Its paragraph style, an index into the style sheet, where the file has one. */
  readonly istd?: number;
  /**
   * The paragraph was ended by a cell mark (0x07) rather than a CR — i.e. it
   * closes a table cell. With `props.rowEnd` it also closes the row.
   */
  readonly cellMark?: boolean;
  /**
   * The paragraph was ended by the section mark of the (zero-based) section it
   * is the last of — the index into {@link DocContent.sections}.
   */
  readonly sectionEnd?: number;
  /** The paragraph mark's own character properties: what an empty line is set in. */
  readonly mark?: DocCharProps;
  /**
   * A list item's number is set in its paragraph mark's character properties
   * with its list level's (the LVL's grpprlChpx) over them: these, when the
   * level states any.
   */
  readonly markerProps?: DocCharProps;
}

/** What a kind of note opens with: each separator's paragraphs (see {@link DocRun.noteSeparator}). */
export type DocNoteSeparators = ReadonlyMap<NoteSeparatorKind, ReadonlyArray<DocParagraph>>;

/** A section's columns (§2.6.4), in twips. */
export interface DocColumns {
  readonly count: number;
  /** `sprmSDxaColumns` — the space between even columns; absent, the application's own. */
  readonly spaceTwips?: number;
  /**
   * `sprmSDxaColWidth` / `sprmSDxaColSpacing` — each column's width and the
   * space after it, where `sprmSFEvenlySpaced` says that they differ.
   */
  readonly uneven?: ReadonlyArray<{ readonly widthTwips: number; readonly spaceTwips: number }>;
  /** `sprmSLBetween` — a rule stands between the columns. */
  readonly ruled?: boolean;
}

/** One section of the main document (§2.8.26 PlcfSed): what its SEP says. */
export interface DocSection {
  /**
   * `sprmSBkc` — where the section starts: 0 on the page in hand, 1 in the next
   * column, 2 on a new page, 3 on an even page, 4 on an odd page. Absent when
   * the SEP says nothing, which is a new page.
   */
  readonly bkc?: number;
  /** The page size in points (xaPage/yaPage), when present and sane. */
  readonly pageSize?: { readonly widthPt: number; readonly heightPt: number };
  /** `sprmSFTitlePage` — the first page shows the first-page header and footer. */
  readonly titlePage?: boolean;
  /** `sprmSTextFlow` — which way the section's lines run; absent, level. */
  readonly textFlow?: DocTextFlow;
  /** `sprmSCcolumns` and its kin — the section's columns, where it has several. */
  readonly columns?: DocColumns;
  /** The margins the SEP states, in twips; each absent one is Word's default. */
  readonly margins?: DocMargins;
  /**
   * `sprmSFPgnRestart` with `sprmSPgnStart97` — the number the section's first
   * page is printed with, when the section starts its count again; absent, the
   * count runs on from the section before.
   */
  readonly pageNumberStart?: number;
  /** `sprmSNfcPgn` — the MSONFC the section's page numbers print in; absent, arabic. */
  readonly pageNumberNfc?: number;
  /** `sprmSNfcFtnRef` / `sprmSNfcEdnRef` — the MSONFC its notes print in, where it states one. */
  readonly footnoteNfc?: number;
  readonly endnoteNfc?: number;
  /**
   * `sprmSRncFtn` / `sprmSRncEdn` — where its notes start their count again
   * (0 never, 1 at the section, 2 on each page), and `sprmSNFtn` /
   * `sprmSNEdn` the number they start at, where it states them. Word reads
   * no Dop's nFtn or rncFtn (our probes nstdp1 and nstdp2, 20.12).
   */
  readonly footnoteRnc?: number;
  readonly endnoteRnc?: number;
  readonly footnoteStart?: number;
  readonly endnoteStart?: number;
  /**
   * `sprmSNLnnMod` and its kin — the numbers beside the section's lines: every
   * how many lines one is printed, how many are passed over before the first,
   * how far they stand off the text where that is stated, and where the count
   * starts again (`sprmSLnc`: 0 on each page, 1 at the section, 2 never).
   */
  readonly lineNumbers?: {
    readonly countBy: number;
    readonly passedOver: number;
    readonly distanceTwips?: number;
    readonly lnc: number;
  };
  /**
   * `sprmSBrcTop` … `sprmSBrcRight` (or Word 97's `…80` of each) and
   * `sprmSPgbProp`: the rules drawn around the section's pages, by side, and
   * whether their space is measured from the paper's edge or from the text.
   * Absent when no side has a line.
   */
  readonly pageBorders?: DocPageBorders;
}

/** A section's page rules (see {@link DocSection.pageBorders}). */
export interface DocPageBorders {
  readonly top?: DocBorder;
  readonly left?: DocBorder;
  readonly bottom?: DocBorder;
  readonly right?: DocBorder;
  readonly offsetFrom: 'page' | 'text';
  readonly display?: 'firstPage' | 'notFirstPage';
}

/**
 * A section's margins in twips (§2.6.4 sprmSDxaLeft … sprmSDzaGutter). A top or
 * bottom margin is stored signed, negative for one the header or footer may not
 * push; its size is the same either way.
 */
export interface DocMargins {
  readonly leftTwips?: number;
  readonly rightTwips?: number;
  readonly topTwips?: number;
  readonly bottomTwips?: number;
  readonly headerTwips?: number;
  readonly footerTwips?: number;
  readonly gutterTwips?: number;
}

/**
 * One section's header/footer stories ([MS-DOC] Plcfhdd: six per section, after
 * the six separator stories). `default` is the odd-page (primary) one. A story
 * the section leaves empty is the previous section's, the very same array; one
 * that holds no text is absent.
 */
export interface DocHeaderFooters {
  readonly defaultHeader?: ReadonlyArray<DocParagraph>;
  readonly defaultFooter?: ReadonlyArray<DocParagraph>;
  readonly firstHeader?: ReadonlyArray<DocParagraph>;
  readonly firstFooter?: ReadonlyArray<DocParagraph>;
  readonly evenHeader?: ReadonlyArray<DocParagraph>;
  readonly evenFooter?: ReadonlyArray<DocParagraph>;
}

/**
 * One list level (LVL) — the format of its number (DOC-10). `nfc` is the MSONFC
 * code (0 arabic, 1/2 upper/lower roman, 3/4 upper/lower letter, 23 bullet, 0xFF
 * none); `xst` is the number-text template as UTF-16 code units, where a code unit
 * ≤ 8 is a placeholder for the number of that (zero-based) level.
 */
export interface DocLvl {
  readonly nfc: number;
  readonly iStartAt: number;
  readonly xst: ReadonlyArray<number>;
  /** `ixchFollow` — what follows the number text: 0 a tab, 1 a space, 2 nothing. */
  readonly follow: number;
  /**
   * The level's paragraph sprms (grpprlPapx): the indents, and the stops, its
   * items take over their style's and under their own.
   */
  readonly grpprlPapx?: Uint8Array;
  /** The level's character sprms (grpprlChpx): what its number is set in over the mark's. */
  readonly grpprlChpx?: Uint8Array;
  /**
   * The level's own indents and stops (grpprlPapx), read over nothing: what a
   * .docx level's `w:pPr` states.
   */
  readonly para?: DocParaProps;
  /** The level's own character properties (grpprlChpx), read over nothing. */
  readonly chars?: DocCharProps;
  /** `LVLF.fLegal` — the levels above this one are numbered in arabic digits. */
  readonly legal?: boolean;
  /**
   * `LVLF.ilvlRestartLim` where `fNoRestart` is set — the level starts again only after an
   * item of a level under this one, counted from 0; at 0 it never does.
   */
  readonly restartAfter?: number;
}

/**
 * One LFOLVL of an LFO ([MS-DOC] §2.9.133): what the override changes at one
 * level of its list. `startAt` (fStartAt) is the number the level starts again
 * at where the LFO is first used; `lvl` (fFormatting) is a level the LFO
 * numbers by in place of its list's.
 */
export interface DocLfoLevel {
  readonly ilvl: number;
  readonly startAt?: number;
  readonly lvl?: DocLvl;
}

/** One LFO ([MS-DOC] §2.9.132): the list it numbers by, and its overrides. */
export interface DocLfo {
  readonly lsid: number;
  readonly levels?: ReadonlyArray<DocLfoLevel>;
}

/** One list (LSTF and its LVLs): where it stands in the PlfLst, and its levels. */
export interface DocList {
  /** Its 0-based place in the PlfLst — what a .docx names its `w:abstractNum` by. */
  readonly index: number;
  readonly simple: boolean;
  readonly levels: ReadonlyArray<DocLvl>;
}

/**
 * The document's list tables (DOC-10): the LFOs (a paragraph's 1-based
 * `sprmPIlfo` indexes them) and, per lsid, the list each names.
 */
export interface DocListTables {
  readonly lfos: ReadonlyArray<DocLfo>;
  readonly lists: ReadonlyMap<number, DocList>;
}

/** Everything extracted from a `.doc`'s `WordDocument` stream. */
export interface DocContent {
  readonly paragraphs: ReadonlyArray<DocParagraph>;
  /** Each section's header/footer stories, in section order. */
  readonly headerFooters?: ReadonlyArray<DocHeaderFooters>;
  /**
   * The footnotes' and the endnotes' stories, in the order the main text
   * refers to them: the one at index i is the note whose id is i + 1.
   */
  readonly footnotes?: ReadonlyArray<ReadonlyArray<DocParagraph>>;
  readonly endnotes?: ReadonlyArray<ReadonlyArray<DocParagraph>>;
  /** What the footnotes and the endnotes open with, where the file states it. */
  readonly footnoteSeparators?: DocNoteSeparators;
  readonly endnoteSeparators?: DocNoteSeparators;
  /** The names of the file's paragraph styles, by {@link DocParagraph.istd}. */
  readonly styleNames?: ReadonlyMap<number, string>;
  /** What Normal, the paragraph style at istd 0, says of its text. */
  readonly normalChars?: DocCharProps;
  /** What the numbers beside its lines are printed in (see {@link DocSection.lineNumbers}). */
  readonly lineNumberChars?: DocCharProps;
  /** `Dop.fFacingPages` — even pages show the even header and footer. */
  readonly facingPages?: boolean;
  /** Copts `fFtnLayoutLikeWW8` — footnotes are laid out as Word 97 did. */
  readonly footnoteLayoutLikeWW8?: boolean;
  /**
   * Copts `fDontUseHTMLParagraphAutoSpacing` — the spaces between paragraphs add
   * up, and an automatic one is none. A file of Word 97 and before, which has no
   * place for it, was set so.
   */
  readonly doNotUseHTMLParagraphAutoSpacing?: boolean;
  /**
   * `Dop.dxaTab` — the interval of the automatic tab stops, in twips: what a
   * .docx states as §17.15.1.25 `w:defaultTabStop`. Absent when the Dop is too
   * short to hold it.
   */
  readonly defaultTabTwips?: number;
  /** The list tables resolving a paragraph's (ilfo, ilvl) to its number format. */
  readonly listTables?: DocListTables;
  /**
   * Every section of the main document, in order, when the PlcfSed is usable. A
   * section with no page size takes the reader's default (US Letter).
   */
  readonly sections?: ReadonlyArray<DocSection>;
  /** The drawn objects the reader could not read, when there are any. */
  readonly drawingsNotRead?: DocDrawingsNotRead;
  /**
   * What the font table says of each font, by its name in lower case: the
   * family, charset and alternate name Word reads to choose a face for a font
   * it does not have (see `ffnFontEntry`). The first FFN of a name is kept.
   */
  readonly fontTable?: ReadonlyMap<string, WordFontEntry>;
  /** The file is encrypted/obfuscated — text cannot be read without the key. */
  readonly encrypted: boolean;
  /**
   * The file is a Word 6.0 or Word 95 one, the binary format before Word 97:
   * its text, formatting, styles, tables, sections and headers are read the
   * way a Word 97 file's are, and its drawing objects and automatic numbering
   * are not.
   */
  readonly word6?: true;
}

// The inline picture, or shape, whose PICF stands at a Data-stream offset.
type PictureSource = (fcPic: number) => DocAnchored | undefined;

interface Piece {
  readonly cpStart: number;
  readonly cpEnd: number;
  readonly fc: number; // byte offset of the piece's first character
  readonly compressed: boolean;
  /**
   * The piece's characters, one per CP, where its bytes are in a code page
   * of their own (a Word 6 file's): -1 for the second byte of a two-byte one.
   */
  readonly units?: Int32Array;
}

interface BteRun<TProps> {
  readonly fcStart: number;
  readonly fcEnd: number;
  readonly props: TProps;
  /** The grpprl `props` were read from, read again over a style's. */
  readonly grpprl?: Uint8Array;
  /** A PAPX's paragraph style. */
  readonly istd?: number;
}

/**
 * The style sheet (§2.9.271 STSH), resolved along each style's bases. A
 * paragraph style gives its paragraphs paragraph properties and their runs
 * character properties; a character style lays its own over a run's.
 */
interface DocStyles {
  readonly paragraph: (istd: number) => {
    /** The style itself: 0, Normal, for an index that names no paragraph style. */
    readonly istd: number;
    readonly para: DocParaProps;
    readonly chars: DocCharProps;
    /**
     * The outline level (0–8) the style fixes when it is Word's built-in
     * "heading N" — sti N, §2.9.260 StdfBase — for every paragraph set in it,
     * whatever the paragraph's own `sprmPOutLvl` says (§2.6.2: it "MUST be
     * ignored" in the styles at istd 1–9, which §2.9.271 STSH reserves for
     * sti 1–9).
     */
    readonly fixedOutlineLevel?: number;
  };
  readonly character: (istd: number, base: DocCharProps) => DocCharProps;
  /** What a style says of the code page of its runs' bytes (a Word 6 file's). */
  readonly codeHints: (istd: number) => CodeHints;
  /** What Word prints line numbers in: its "line number" character style over Normal. */
  readonly lineNumber: DocCharProps;
  /** The paragraph styles' names, by istd. */
  readonly names: ReadonlyMap<number, string>;
}

// The font (ftc), charset (sprmCChs) and language a grpprl gives its runs:
// what says which code page a Word 6 run's bytes are in.
interface CodeHints {
  readonly ftc?: number;
  readonly chs?: number;
  readonly lid?: number;
}

const EMPTY: DocContent = { paragraphs: [], encrypted: false };

// The main document's sections (§2.8.26 PlcfSed): each one's SEP (§2.6.4), and
// where each but the last closes — the CP just past its last character, which is
// its section mark, mapped to the section's index. The mark is the same
// character as a manual page break (0x0C) and is told from one only by standing
// there. It ends the section's last paragraph the way a CR would; whether the
// next section starts a page is that section's own bkc.
//
// Each SED's fcSepx points at a Sepx in the WordDocument stream, whose grpprl
// carries sprmSBkc, sprmSXaPage/sprmSYaPage (page width/height in twips), the
// margins and how the pages are numbered.
// Word stores already-swapped dimensions for a landscape section (xaPage >
// yaPage), so they map straight to the page size — no orientation fix-up. A
// SED with no Sepx (fcSepx 0xFFFFFFFF) is a section with every default.
//
// A Word 6 file's SEDs and Sepxs are laid out the same; its sprms are read as
// Word 97's, and its sprmSGprfIhdt — which header stories the section has, which
// Word 97 writes all of — is kept for the Word 6 Plcfhdd.
function readSections(
  wd: Uint8Array,
  table: Uint8Array,
  word6 = false,
): { sections: Array<DocSection>; ends: Map<number, number>; grpfIhdt: Array<number> } {
  const sections: Array<DocSection> = [];
  const ends = new Map<number, number>();
  const grpfIhdt: Array<number> = [];
  const fc = u32(wd, word6 ? WORD6_FIB.fcPlcfSed : OFF_FCPLCFSED);
  const lcb = u32(wd, word6 ? WORD6_FIB.lcbPlcfSed : OFF_LCBPLCFSED);
  // PlcfSed = (n+1) CPs (4 bytes each) then n SED structures (12 bytes); n ≥ 1.
  if (lcb < 4 + 16 || fc + lcb > table.length) return { sections, ends, grpfIhdt };
  const plc = table.subarray(fc, fc + lcb);
  const n = Math.floor((lcb - 4) / 16);
  for (let i = 0; i < n; i++) {
    // aCP[n] is no section's end of text: it may lie past the main document.
    if (i + 1 < n) ends.set(u32(plc, (i + 1) * 4), i);
    const fcSepx = u32(plc, (n + 1) * 4 + i * 12 + 2); // SED.fcSepx (offset 2 in the SED)
    if (fcSepx === 0xffffffff || fcSepx + 2 > wd.length) {
      sections.push({});
      grpfIhdt.push(0);
      continue;
    }
    const cb = u16(wd, fcSepx);
    const sepx = wd.subarray(fcSepx + 2, Math.min(wd.length, fcSepx + 2 + cb));
    const grpprl = word6 ? word6Grpprl(sepx) : sepx;
    let hdrs = 0;
    let bkc: number | undefined;
    let titlePage: boolean | undefined;
    let textFlow: DocTextFlow | undefined;
    let nfcPgn: number | undefined;
    let nfcFtn: number | undefined;
    let nfcEdn: number | undefined;
    let rncFtn: number | undefined;
    let rncEdn: number | undefined;
    let nFtn: number | undefined;
    let nEdn: number | undefined;
    let lnnMod = 0;
    let lnnMin = 0;
    let dxaLnn = 0;
    let lnc = 0;
    let restart = false;
    let pgnStart = 1;
    let xa = 0;
    let ya = 0;
    // A side's Brc, where the SEP states one, overrides its Brc80: the same
    // line with its exact colour.
    const brc80: Partial<Record<(typeof PAGE_BRC_SIDES)[number], DocBorder | 'none'>> = {};
    const brc: Partial<Record<(typeof PAGE_BRC_SIDES)[number], DocBorder | 'none'>> = {};
    let pgbProp = 0;
    let count = 1;
    let space: number | undefined;
    let even = true;
    let ruled = false;
    const colWidths = new Map<number, number>();
    const colSpaces = new Map<number, number>();
    const margins: { -readonly [K in keyof DocMargins]: number } = {};
    // A margin past the largest page is no margin: it is left to the default.
    const margin = (key: keyof DocMargins, twips: number): void => {
      if (twips <= MAX_PAGE_TWIPS) margins[key] = twips;
    };
    for (const { sprm, op, len } of sprms(grpprl)) {
      if (sprm === SPRM_S_BKC) bkc = grpprl[op];
      else if (sprm === SPRM_S_F_TITLE_PAGE) titlePage = grpprl[op] !== 0;
      else if (sprm === SPRM_S_TEXT_FLOW) textFlow = TEXT_FLOWS.get(u16(grpprl, op));
      else if (sprm === SPRM_S_C_COLUMNS) count = u16(grpprl, op) + 1;
      else if (sprm === SPRM_S_DXA_COLUMNS) space = u16(grpprl, op);
      else if (sprm === SPRM_S_F_EVENLY_SPACED) even = grpprl[op] !== 0;
      else if (sprm === SPRM_S_DXA_COL_WIDTH) colWidths.set(grpprl[op]!, u16(grpprl, op + 1));
      else if (sprm === SPRM_S_DXA_COL_SPACING) colSpaces.set(grpprl[op]!, u16(grpprl, op + 1));
      else if (sprm === SPRM_S_L_BETWEEN) ruled = grpprl[op] !== 0;
      else if (sprm === SPRM_S_NFC_PGN) nfcPgn = grpprl[op];
      else if (sprm === SPRM_S_NFC_FTN_REF) nfcFtn = u16(grpprl, op);
      else if (sprm === SPRM_S_NFC_EDN_REF) nfcEdn = u16(grpprl, op);
      else if (sprm === SPRM_S_RNC_FTN) rncFtn = grpprl[op];
      else if (sprm === SPRM_S_RNC_EDN) rncEdn = grpprl[op];
      else if (sprm === SPRM_S_N_FTN) nFtn = u16(grpprl, op);
      else if (sprm === SPRM_S_N_EDN) nEdn = u16(grpprl, op);
      else if (sprm === SPRM_S_N_LNN_MOD) lnnMod = u16(grpprl, op);
      else if (sprm === SPRM_S_LNN_MIN) lnnMin = u16(grpprl, op);
      else if (sprm === SPRM_S_DXA_LNN) dxaLnn = u16(grpprl, op);
      else if (sprm === SPRM_S_LNC) lnc = grpprl[op]!;
      else if (sprm === SPRM_S_F_PGN_RESTART) restart = grpprl[op] !== 0;
      else if (sprm === SPRM_S_PGN_START_97) pgnStart = u16(grpprl, op);
      else if (sprm === SPRM_S_XA_PAGE) xa = u16(grpprl, op);
      else if (sprm === SPRM_S_YA_PAGE) ya = u16(grpprl, op);
      else if (sprm === SPRM_S_DXA_LEFT) margin('leftTwips', u16(grpprl, op));
      else if (sprm === SPRM_S_DXA_RIGHT) margin('rightTwips', u16(grpprl, op));
      else if (sprm === SPRM_S_DYA_TOP) margin('topTwips', Math.abs(i16(grpprl, op)));
      else if (sprm === SPRM_S_DYA_BOTTOM) margin('bottomTwips', Math.abs(i16(grpprl, op)));
      else if (sprm === SPRM_S_DYA_HDR_TOP) margin('headerTwips', u16(grpprl, op));
      else if (sprm === SPRM_S_DYA_HDR_BOTTOM) margin('footerTwips', u16(grpprl, op));
      else if (sprm === SPRM_S_DZA_GUTTER) margin('gutterTwips', u16(grpprl, op));
      else if (sprm === SPRM_S_GPRF_IHDT) hdrs = grpprl[op]!;
      else if (sprm === SPRM_S_PGB_PROP) pgbProp = u16(grpprl, op);
      else {
        const old = (SPRM_S_BRC_80 as ReadonlyArray<number>).indexOf(sprm);
        const exact = (SPRM_S_BRC as ReadonlyArray<number>).indexOf(sprm);
        if (old >= 0) brc80[PAGE_BRC_SIDES[old]!] = parseBrc80(grpprl, op) ?? 'none';
        else if (exact >= 0 && len >= 8)
          brc[PAGE_BRC_SIDES[exact]!] = parseBrc(grpprl, op) ?? 'none';
      }
    }
    const pageBorders: { -readonly [K in keyof DocPageBorders]?: DocPageBorders[K] } = {};
    for (const side of PAGE_BRC_SIDES) {
      const line = brc[side] ?? brc80[side];
      if (line !== undefined && line !== 'none') pageBorders[side] = line;
    }
    grpfIhdt.push(hdrs);
    // Uneven columns state a width each; one left out leaves them even.
    const uneven = even
      ? []
      : Array.from({ length: Math.min(count, MAX_COLUMNS) }, (_, c) => ({
          widthTwips: colWidths.get(c) ?? 0,
          spaceTwips: colSpaces.get(c) ?? 0,
        }));
    const columns: DocColumns | undefined =
      count > 1 && count <= MAX_COLUMNS
        ? {
            count,
            ...(space !== undefined && space <= MAX_PAGE_TWIPS ? { spaceTwips: space } : {}),
            ...(uneven.length > 0 && uneven.every((c) => c.widthTwips > 0) ? { uneven } : {}),
            ...(ruled ? { ruled } : {}),
          }
        : undefined;
    const sane = xa >= 1 && ya >= 1 && xa <= MAX_PAGE_TWIPS && ya <= MAX_PAGE_TWIPS;
    sections.push({
      ...(bkc !== undefined ? { bkc } : {}),
      ...(sane ? { pageSize: { widthPt: xa / 20, heightPt: ya / 20 } } : {}),
      ...(titlePage ? { titlePage } : {}),
      ...(textFlow ? { textFlow } : {}),
      ...(columns ? { columns } : {}),
      ...(Object.keys(margins).length > 0 ? { margins } : {}),
      // The start is read only where the count starts again, as Word reads it.
      ...(restart ? { pageNumberStart: pgnStart } : {}),
      ...(nfcPgn ? { pageNumberNfc: nfcPgn } : {}),
      ...(nfcFtn !== undefined ? { footnoteNfc: nfcFtn } : {}),
      ...(nfcEdn !== undefined ? { endnoteNfc: nfcEdn } : {}),
      ...(rncFtn !== undefined ? { footnoteRnc: rncFtn } : {}),
      ...(rncEdn !== undefined ? { endnoteRnc: rncEdn } : {}),
      ...(nFtn !== undefined ? { footnoteStart: nFtn } : {}),
      ...(nEdn !== undefined ? { endnoteStart: nEdn } : {}),
      ...(lnnMod > 0
        ? {
            lineNumbers: {
              countBy: lnnMod,
              passedOver: lnnMin,
              ...(dxaLnn > 0 && dxaLnn <= MAX_PAGE_TWIPS ? { distanceTwips: dxaLnn } : {}),
              lnc,
            },
          }
        : {}),
      ...(Object.keys(pageBorders).length > 0
        ? {
            pageBorders: {
              ...pageBorders,
              offsetFrom: ((pgbProp >> 5) & 0x7) === 1 ? ('page' as const) : ('text' as const),
              ...((pgbProp & 0x7) === 1
                ? { display: 'firstPage' as const }
                : (pgbProp & 0x7) === 2
                  ? { display: 'notFirstPage' as const }
                  : {}),
            },
          }
        : {}),
    });
  }
  return { sections, ends, grpfIhdt };
}

/**
 * Extract a `.doc`'s `WordDocument` stream into its main-document paragraphs plus
 * the section's header/footer stories, list tables and sections.
 * Joins the piece table (CLX → CPs/FCs), CHPX run formatting and PAPX paragraph
 * formatting, splitting at the CR / cell marks. Every offset is bounds-checked, so
 * a structurally odd file yields no text rather than throwing.
 *
 * @param bytes The `.doc` (OLE2/CFB) bytes.
 * @returns The extracted {@link DocContent}; `encrypted` is set (with no
 *   paragraphs) for an encrypted file and `word6` for a Word 6.0/95 one (whose
 *   format is out of scope), and an empty result is returned when the stream is
 *   missing, not a Word file, or has no piece table.
 */
export function extractDocContent(bytes: Uint8Array): DocContent {
  const cfb = openCfb(bytes);
  const wd = cfb.readStream('WordDocument');
  if (!wd || wd.length < 4) return EMPTY;
  // 52117.doc and 57843.doc are Word 6.0 files; read as Word 97 they came out
  // empty.
  if (u16(wd, 0) === WIDENT_WORD6 || (u16(wd, 0) === WIDENT && u16(wd, 2) < NFIB_WORD97)) {
    return extractWord6Content(wd);
  }
  if (wd.length < OFF_LCBCLX + 4) return EMPTY;
  if (u16(wd, 0) !== WIDENT) return EMPTY;

  const flags = u16(wd, OFF_FLAGS1);
  if ((flags & FLAG_ENCRYPTED) !== 0) return { paragraphs: [], encrypted: true };

  const primary = (flags & FLAG_WHICH_TBL) !== 0 ? '1Table' : '0Table';
  const table =
    cfb.readStream(primary) ?? cfb.readStream(primary === '1Table' ? '0Table' : '1Table');
  if (!table) return EMPTY;

  const fcClx = u32(wd, OFF_FCCLX);
  const lcbClx = u32(wd, OFF_LCBCLX);
  if (lcbClx === 0 || fcClx + lcbClx > table.length) return EMPTY;

  const plcPcd = findPlcPcd(table.subarray(fcClx, fcClx + lcbClx));
  if (!plcPcd) return EMPTY;

  const pieces = parsePieces(plcPcd);
  const { names: fonts, table: fontTable } = readFonts(wd, table);
  const chpx = parsePlcBte<DocCharProps>(
    wd,
    table,
    OFF_FCPLCFBTECHPX,
    OFF_LCBPLCFBTECHPX,
    (page, out) => parseChpxFkp(page, out, fonts),
  );
  const data = cfb.readStream('Data'); // embedded picture store (PICF + image)
  const papx = withHugePapx(
    parsePlcBte(wd, table, OFF_FCPLCFBTEPAPX, OFF_LCBPLCFBTEPAPX, parsePapxFkp),
    data,
  );
  const ccpText = u32(wd, OFF_CCPTEXT);
  const { sections, ends } = readSections(wd, table);
  const styles = parseStyles(wd, table, fonts);
  const listTables = parseListTables(wd, table, fonts);
  // An inline picture is read where its character stands; one that cannot be
  // (a PICT, or a PICF that is not there) is counted with the drawings not read.
  let inlineNotRead = 0;
  const picture: PictureSource = (fcPic) => {
    const pic = data ? extractPicture(data, fcPic) : undefined;
    if (!pic) inlineNotRead++;
    return pic;
  };
  // [MS-DOC] §2.4.1 — the text boxes' stories follow the endnotes: the main
  // text's boxes first (ccpTxbx characters), then the headers'. PlcftxbxTxt
  // and PlcfHdrtxbxTxt divide each into the stories, by CP from its start.
  const txbxStart =
    ccpText + u32(wd, OFF_CCPFTN) + u32(wd, OFF_CCPHDD) + u32(wd, OFF_CCPATN) + u32(wd, OFF_CCPEDN);
  const mainStories = textBoxStories(wd, table, OFF_FCPLCFTXBXTXT, OFF_LCBPLCFTXBXTXT);
  const headerStories = textBoxStories(wd, table, OFF_FCPLCFHDRTXBXTXT, OFF_LCBPLCFHDRTXBXTXT);
  const story: TextBoxStory = (header, index) => {
    const range = (header ? headerStories : mainStories)[index];
    if (!range) return undefined;
    const base = header ? txbxStart + u32(wd, OFF_CCPTXBX) : txbxStart;
    return buildParagraphs(
      wd,
      pieces,
      chpx,
      papx,
      base + range.start,
      base + range.end,
      picture,
      new Map(),
      styles,
      fonts,
      new Map(),
      listTables,
    );
  };
  const drawings = readDrawings(wd, table, ccpText + u32(wd, OFF_CCPFTN), story);
  const floats = drawings.floats;
  // [MS-DOC] §2.4.1 — the footnotes' story follows the main text, and the
  // endnotes' the headers' and the comments'. Each plex of references says
  // where the main text refers to its notes, in order; the plex of texts
  // divides the story into them, in the same order.
  const footnotes = readNotes(
    wd,
    table,
    'footnote',
    OFF_FCPLCFFNDREF,
    OFF_FCPLCFFNDTXT,
    ccpText,
    u32(wd, OFF_CCPFTN),
  );
  const endnotes = readNotes(
    wd,
    table,
    'endnote',
    OFF_FCPLCFENDREF,
    OFF_FCPLCFENDTXT,
    ccpText,
    u32(wd, OFF_CCPEDN),
  );
  const noteRefs = new Map([...footnotes.refs, ...endnotes.refs]);
  const main = buildParagraphs(
    wd,
    pieces,
    chpx,
    papx,
    0,
    ccpText,
    picture,
    ends,
    styles,
    fonts,
    floats,
    listTables,
    noteRefs,
  );
  const noteStories = (notes: DocNotes, base: number): ReadonlyArray<ReadonlyArray<DocParagraph>> =>
    notes.stories.map(({ start, end }) =>
      buildParagraphs(
        wd,
        pieces,
        chpx,
        papx,
        base + start,
        base + end,
        picture,
        new Map(),
        styles,
        fonts,
        new Map(),
        listTables,
        new Map(),
        'note',
      ),
    );
  const footnoteStories = noteStories(footnotes, ccpText);
  const endnoteStories = noteStories(
    endnotes,
    ccpText + u32(wd, OFF_CCPFTN) + u32(wd, OFF_CCPHDD) + u32(wd, OFF_CCPATN),
  );
  const hddCps = readHddCps(
    wd,
    table,
    u32(wd, OFF_CCPHDD),
    u32(wd, OFF_FCPLCFHDD),
    u32(wd, OFF_LCBPLCFHDD),
  );
  // [MS-DOC] §2.8.22 — the first six header stories: the footnotes' separator,
  // continuation separator and continuation notice, then the endnotes'. Each is
  // a paragraph of its own style and size, closed by a mark that is no line, as
  // a header's story is: Word for Mac sets the notes of its own .doc of our
  // probe fn2 24.9 pt below the text, the line and space of its Normal, where
  // the separator Word has for a file that states none is 12.5 pt.
  const separatorsAt = (first: number): DocNoteSeparators | undefined => {
    const out = new Map<NoteSeparatorKind, ReadonlyArray<DocParagraph>>();
    for (const [i, kind] of [...NOTE_SEPARATORS.values()].entries()) {
      const from = hddCps?.[first + i];
      const to = hddCps?.[first + i + 1];
      if (from === undefined || to === undefined || to <= from) continue;
      const start = ccpText + u32(wd, OFF_CCPFTN);
      const story = buildParagraphs(
        wd,
        pieces,
        chpx,
        papx,
        start + from,
        start + to,
        picture,
        new Map(),
        styles,
        fonts,
        new Map(),
        listTables,
        new Map(),
        'separator',
      );
      if (story[story.length - 1]?.runs.length === 0) story.pop(); // the closing mark
      if (story.some((p) => p.runs.length > 0)) out.set(kind, story);
    }
    return out.size > 0 ? out : undefined;
  };
  const footnoteSeparators = footnoteStories.length > 0 ? separatorsAt(0) : undefined;
  const endnoteSeparators = endnoteStories.length > 0 ? separatorsAt(3) : undefined;
  const headerFooters = extractHeaderFooters(
    wd,
    hddCps ? { start: ccpText + u32(wd, OFF_CCPFTN), cps: hddCps } : undefined,
    pieces,
    chpx,
    papx,
    picture,
    Math.max(1, sections.length),
    styles,
    fonts,
    floats,
    listTables,
    sectionsGone(ends, main),
  );
  const { facingPages, dxaTab, footnoteLayoutLikeWW8, doNotUseHTMLParagraphAutoSpacing } = readDop(
    table,
    u32(wd, OFF_FCDOP),
    u32(wd, OFF_LCBDOP),
  );
  const drawingsNotRead =
    inlineNotRead > 0
      ? {
          textBoxes: drawings.notRead?.textBoxes ?? 0,
          shapes: drawings.notRead?.shapes ?? 0,
          pictures: (drawings.notRead?.pictures ?? 0) + inlineNotRead,
        }
      : drawings.notRead;
  return {
    paragraphs: main,
    ...(headerFooters ? { headerFooters } : {}),
    ...(footnoteStories.length > 0 ? { footnotes: footnoteStories } : {}),
    ...(endnoteStories.length > 0 ? { endnotes: endnoteStories } : {}),
    ...(footnoteSeparators ? { footnoteSeparators } : {}),
    ...(endnoteSeparators ? { endnoteSeparators } : {}),
    ...(styles
      ? {
          styleNames: styles.names,
          normalChars: styles.paragraph(0).chars,
          lineNumberChars: styles.lineNumber,
        }
      : {}),
    ...(facingPages ? { facingPages } : {}),
    ...(footnoteLayoutLikeWW8 ? { footnoteLayoutLikeWW8 } : {}),
    ...(doNotUseHTMLParagraphAutoSpacing ? { doNotUseHTMLParagraphAutoSpacing } : {}),
    ...(dxaTab !== undefined ? { defaultTabTwips: dxaTab } : {}),
    ...(listTables ? { listTables } : {}),
    ...(sections.length > 0 ? { sections } : {}),
    ...(drawingsNotRead ? { drawingsNotRead } : {}),
    fontTable,
    encrypted: false,
  };
}

// Where the main text refers to a note: its kind, its id, and whether it has
// a mark of its own.
interface DocNoteRef {
  readonly kind: 'footnote' | 'endnote';
  readonly id: string;
  readonly custom: boolean;
}

// A kind of note: the main text's references to them by CP, and each one's
// story, by CP from the start of the kind's own story.
interface DocNotes {
  readonly refs: ReadonlyMap<number, DocNoteRef>;
  readonly stories: ReadonlyArray<{ readonly start: number; readonly end: number }>;
}

/**
 * [MS-DOC] §2.8.13 PlcffndRef (§2.8.9 PlcfendRef): n + 1 CPs, each note's
 * reference in the main text, and n two-byte FRDs, whose nAuto is 0 for a note
 * with a mark of its own. §2.8.14 PlcffndTxt (§2.8.10 PlcfendTxt): n + 2 CPs
 * into the kind's story, which note i runs from the i-th to the next; the last
 * is a story of its own, the one Word ends the notes with, and no note. In
 * Word's own .doc of fn2.docx the footnote references are 0x02 and, for the
 * note marked "*", the "*" itself; each note's text starts with 0x02, but the
 * marked one's, which starts with its mark.
 */
function readNotes(
  wd: Uint8Array,
  table: Uint8Array,
  kind: 'footnote' | 'endnote',
  refOffset: number,
  txtOffset: number,
  ccpText: number,
  ccpStory: number,
): DocNotes {
  const none: DocNotes = { refs: new Map(), stories: [] };
  if (ccpStory === 0 || wd.length < txtOffset + 8) return none;
  const refFc = u32(wd, refOffset);
  const refLcb = u32(wd, refOffset + 4);
  const txtFc = u32(wd, txtOffset);
  const txtLcb = u32(wd, txtOffset + 4);
  if (refLcb < 10 || refFc + refLcb > table.length) return none;
  if (txtLcb < 8 || txtFc + txtLcb > table.length) return none;
  const n = Math.floor((refLcb - 4) / 6);
  const cps = Math.min(n + 1, Math.floor(txtLcb / 4));
  const refs = new Map<number, DocNoteRef>();
  const stories: Array<{ start: number; end: number }> = [];
  for (let i = 0; i + 1 < cps; i++) {
    const start = Math.min(u32(table, txtFc + i * 4), ccpStory);
    const end = Math.min(u32(table, txtFc + (i + 1) * 4), ccpStory);
    const cp = u32(table, refFc + i * 4);
    if (end < start || cp >= ccpText) break;
    const nAuto = i16(table, refFc + (n + 1) * 4 + i * 2);
    refs.set(cp, { kind, id: String(i + 1), custom: nAuto === 0 });
    stories.push({ start, end });
  }
  return { refs, stories };
}

// The Dop's facing pages (fFacingPages, its first bit), the interval of the
// automatic tab stops ([MS-DOC] DopBase: dxaTab, the u16 after two 32-bit
// words of bits and copts60, at byte 10), whether footnotes are laid out as
// Word 97 did (Dop2000's Copts: fFtnLayoutLikeWW8, a .docx's
// `w:footnoteLayoutLikeWW8`; no Dop of Word 97's own is that long) and, in a
// Word 6 file, the footnote and endnote separators the Plcfhdd holds (grpfIhdt,
// its second byte). A Word 6 Dop starts as Word 97's does.
function readDop(
  table: Uint8Array,
  fc: number,
  lcb: number,
): {
  facingPages: boolean;
  dxaTab?: number;
  footnoteLayoutLikeWW8: boolean;
  doNotUseHTMLParagraphAutoSpacing: boolean;
  grpfIhdt: number;
} {
  const facingPages = lcb > 0 && fc < table.length && (table[fc]! & 0x01) !== 0;
  const dxaTab =
    lcb >= DOP_DXATAB + 2 && fc + DOP_DXATAB + 2 <= table.length
      ? u16(table, fc + DOP_DXATAB)
      : undefined;
  const grpfIhdt = lcb >= 2 && fc + 2 <= table.length ? table[fc + 1]! : 0;
  const copts =
    lcb > DOP_COPTS_LAYOUT && fc + DOP_COPTS_LAYOUT < table.length
      ? table[fc + DOP_COPTS_LAYOUT]!
      : undefined;
  const footnoteLayoutLikeWW8 = ((copts ?? 0) & COPTS_FTN_LAYOUT_LIKE_WW8) !== 0;
  const doNotUseHTMLParagraphAutoSpacing =
    lcb > 0 && ((copts ?? COPTS_NO_HTML_AUTO_SPACING) & COPTS_NO_HTML_AUTO_SPACING) !== 0;
  return {
    facingPages,
    ...(dxaTab !== undefined ? { dxaTab } : {}),
    footnoteLayoutLikeWW8,
    doNotUseHTMLParagraphAutoSpacing,
    grpfIhdt,
  };
}

// A Word 6.0 or Word 95 file (doc-word6.ts): read the way a Word 97 file is,
// from the WordDocument stream alone, which holds what Word 97 keeps in the
// table stream. Its drawing objects, a format of their own, and its automatic
// numbering are not read; nor are its footnotes and endnotes.
function extractWord6Content(wd: Uint8Array): DocContent {
  if (wd.length < WORD6_FIB.cpnBtePap + 2) return EMPTY;
  const flags = u16(wd, OFF_FLAGS1);
  if ((flags & FLAG_ENCRYPTED) !== 0) return { paragraphs: [], encrypted: true };
  const {
    names: fonts,
    charsets,
    table: fontTable,
  } = readWord6Fonts(wd, u32(wd, WORD6_FIB.fcSttbfFfn), u32(wd, WORD6_FIB.lcbSttbfFfn));
  const chpx = parsePlcBte<DocCharProps>(
    wd,
    wd,
    WORD6_FIB.fcPlcfBteChpx,
    WORD6_FIB.lcbPlcfBteChpx,
    (page, out) => parseChpxFkp(page, out, fonts, true),
    { pnFirst: u16(wd, WORD6_FIB.pnChpFirst), cpnBte: u16(wd, WORD6_FIB.cpnBteChp) },
  );
  const papx = parsePlcBte<DocParaProps>(
    wd,
    wd,
    WORD6_FIB.fcPlcfBtePapx,
    WORD6_FIB.lcbPlcfBtePapx,
    (page, out) => parsePapxFkp(page, out, true),
    { pnFirst: u16(wd, WORD6_FIB.pnPapFirst), cpnBte: u16(wd, WORD6_FIB.cpnBtePap) },
  );
  const styles = parseStyles(wd, wd, fonts, true);
  const { sections, ends, grpfIhdt } = readSections(wd, wd, true);
  const pieces = word6Pieces(wd, flags, chpx, papx, styles, charsets);
  // A Word 6 file's pictures are in the WordDocument stream: it has no Data.
  let inlineNotRead = 0;
  const picture: PictureSource = (fcPic) => {
    const pic = extractPicture(wd, fcPic);
    if (!pic) inlineNotRead++;
    return pic;
  };
  const ccpText = u32(wd, WORD6_FIB.ccpText);
  const main = buildParagraphs(wd, pieces, chpx, papx, 0, ccpText, picture, ends, styles, fonts);
  const {
    facingPages,
    dxaTab,
    doNotUseHTMLParagraphAutoSpacing,
    grpfIhdt: separators,
  } = readDop(wd, u32(wd, WORD6_FIB.fcDop), u32(wd, WORD6_FIB.lcbDop));
  const hddCps = readHddCps(
    wd,
    wd,
    u32(wd, WORD6_FIB.ccpHdd),
    u32(wd, WORD6_FIB.fcPlcfHdd),
    u32(wd, WORD6_FIB.lcbPlcfHdd),
  );
  const headerFooters = extractHeaderFooters(
    wd,
    hddCps
      ? {
          start: ccpText + u32(wd, WORD6_FIB.ccpFtn),
          cps: word6HeaderCps(hddCps, separators, grpfIhdt),
        }
      : undefined,
    pieces,
    chpx,
    papx,
    picture,
    Math.max(1, sections.length),
    styles,
    fonts,
    new Map(),
    undefined,
    sectionsGone(ends, main),
  );
  return {
    paragraphs: main,
    ...(styles ? { lineNumberChars: styles.lineNumber } : {}),
    ...(headerFooters ? { headerFooters } : {}),
    ...(facingPages ? { facingPages } : {}),
    ...(dxaTab !== undefined ? { defaultTabTwips: dxaTab } : {}),
    ...(doNotUseHTMLParagraphAutoSpacing ? { doNotUseHTMLParagraphAutoSpacing } : {}),
    ...(sections.length > 0 ? { sections } : {}),
    ...(inlineNotRead > 0
      ? { drawingsNotRead: { textBoxes: 0, shapes: 0, pictures: inlineNotRead } }
      : {}),
    fontTable,
    encrypted: false,
    word6: true,
  };
}

// A Word 6 file's text: one byte a character, at fcMin, or — fast-saved — in
// the pieces of its Clx, whose FCs have no compressed flag, every piece eight-bit.
// Each byte is read in the code page of its run: the charset of sprmCChs, else
// of the run's font, else of its paragraph style's font, else the language's,
// as LibreOffice reads it. 52117.doc's Cyrillic words are in a font of charset
// 204, Windows-1251, between ASCII ones in a font of charset 0.
function word6Pieces(
  wd: Uint8Array,
  flags: number,
  chpx: ReadonlyArray<BteRun<DocCharProps>>,
  papx: ReadonlyArray<BteRun<DocParaProps>>,
  styles: DocStyles | undefined,
  charsets: ReadonlyArray<number>,
): Array<Piece> {
  let spans: Array<Piece>;
  if ((flags & WORD6_FLAG_COMPLEX) !== 0) {
    const fcClx = u32(wd, WORD6_FIB.fcClx);
    const lcbClx = u32(wd, WORD6_FIB.lcbClx);
    const plc =
      lcbClx > 0 && fcClx + lcbClx <= wd.length
        ? findPlcPcd(wd.subarray(fcClx, fcClx + lcbClx))
        : undefined;
    spans = plc ? parsePieces(plc, true) : [];
  } else {
    const fcMin = u32(wd, WORD6_FIB.fcMin);
    const fcMac = Math.min(u32(wd, WORD6_FIB.fcMac), wd.length);
    spans =
      fcMac > fcMin ? [{ cpStart: 0, cpEnd: fcMac - fcMin, fc: fcMin, compressed: true }] : [];
  }
  const known = (ftc: number | undefined): number | undefined => {
    const chs = ftc !== undefined ? charsets[ftc] : undefined;
    return chs === DEFAULT_CHARSET ? undefined : chs;
  };
  const memo = new Map<BteRun<DocCharProps> | undefined, Map<number, number>>();
  const codePageAt = (fc: number): number => {
    const run = lookupRun(chpx, fc);
    const istd = lookupRun(papx, fc)?.istd ?? 0;
    let byStyle = memo.get(run);
    if (!byStyle) memo.set(run, (byStyle = new Map()));
    const hit = byStyle.get(istd);
    if (hit !== undefined) return hit;
    const own = run?.grpprl ? codeHintsOf(run.grpprl) : {};
    const para = styles?.codeHints(istd) ?? {};
    const chs = own.chs ?? known(own.ftc) ?? para.chs ?? known(para.ftc);
    const cp = word6CodePage(chs, own.lid ?? para.lid);
    byStyle.set(istd, cp);
    return cp;
  };
  return spans.map((piece) => {
    const len = Math.max(0, Math.min(piece.cpEnd - piece.cpStart, wd.length - piece.fc, MAX_TEXT));
    const units = new Int32Array(len);
    for (let k = 0; k < len; k++) {
      const b = wd[piece.fc + k]!;
      if (b < 0x80) {
        units[k] = b;
        continue;
      }
      const decoder = byteDecoder(codePageAt(piece.fc + k));
      if (decoder.lead(b) && k + 1 < len) {
        const ch = decoder.pair(b, wd[piece.fc + k + 1]!);
        if (ch >= 0) {
          units[k] = ch;
          units[k + 1] = -1; // the second byte is no character of its own
          k++;
          continue;
        }
      }
      units[k] = decoder.single(b);
    }
    return { ...piece, units };
  });
}

// §2.9.286 SttbfFfn — the font table, in the table stream: a u16 count and a
// u16 cbExtra (0), then each FFN (§2.9.82) behind a byte of its length
// (cbFfnM1, the FFN's size less that byte). A run's font sprms and the Stshi
// name a font by its index here. An FFN's name, xszFfn, is a NUL-terminated
// UTF-16 string after the 39 bytes that follow the length (prq/fTrueType/ff,
// wWeight, chs, ixchSzAlt, the PANOSE and the FONTSIGNATURE); the alternate
// name, where ixchSzAlt is not 0, starts that many characters into it. An FFN
// too short to hold a name keeps its index, named "".
function readFonts(
  wd: Uint8Array,
  table: Uint8Array,
): { names: Array<string>; table: Map<string, WordFontEntry> } {
  const names: Array<string> = [];
  const entries = new Map<string, WordFontEntry>();
  const fc = u32(wd, OFF_FCSTTBFFFN);
  const lcb = u32(wd, OFF_LCBSTTBFFFN);
  if (lcb < 4 || fc + lcb > table.length) return { names, table: entries };
  const sttb = table.subarray(fc, fc + lcb);
  const count = u16(sttb, 0);
  let p = 4;
  for (let i = 0; i < count && p < sttb.length; i++) {
    const end = Math.min(sttb.length, p + 1 + sttb[p]!);
    const text = (from: number): string => {
      let s = '';
      for (let q = from; q + 1 < end; q += 2) {
        const c = u16(sttb, q);
        if (c === 0) break;
        s += String.fromCharCode(c);
      }
      return s;
    };
    const name = text(p + 40);
    names.push(name);
    const key = name.trim().toLowerCase();
    if (key !== '' && !entries.has(key)) {
      const ix = sttb[p + 5]!;
      entries.set(
        key,
        ffnFontEntry(sttb[p + 1]!, sttb[p + 4]!, ix > 0 ? text(p + 40 + 2 * ix) : ''),
      );
    }
    p = end;
  }
  return { names, table: entries };
}

// One style of the STSH, as far as the reader takes it: which built-in style it
// is (0x0FFE for none), its kind, the style it is based on and the grpprls it
// lays over that one's.
interface Std {
  readonly sti: number;
  readonly stk: number;
  readonly base: number;
  /** Its primary name: the file writes its other names after it, a comma before each. */
  readonly name?: string;
  readonly papx?: Uint8Array;
  readonly chpx?: Uint8Array;
}

// §2.9.271 STSH — the style sheet in the table stream: a u16 cbStshi and the
// Stshi (cstd, the count of styles, and cbSTDBaseInFile, the size of each
// STD's Stdf), then one LPStd per istd: a u16 cbStd and the STD, none when 0.
// An STD is its Stdf (§2.9.260 StdfBase: sti in its first u16, stk and
// istdBase in its second, cupx in its third), its name (an Xstz: u16 cch, the
// characters, a u16 terminator) and cupx LPUpx: a u16 cbUpx, the UPX, a pad
// byte when cbUpx is odd. A paragraph style's UPXs are its PAPX (the istd, then
// a grpprl) and its CHPX; a character style's, its CHPX.
//
// Without it every paragraph read as if styled by nothing: the heading styles'
// size and weight, and the Normal style's size, never reached a run, and a
// style's spacing, indents and keeps never reached a paragraph.
//
// The Stshi's ftcAsci, ftcFE and ftcOther (§2.9.274, 12 bytes into it) and the
// ftcBi after them are the fonts of a run that nothing else gives one, under
// every style. Word writes its Normal style with no
// font and names the document's font there: a .doc from Word 2007 on is in
// Calibri or Cambria that way, and read without it, in no font at all.
//
// A Word 6 STSH is the same but for its STDs (see parseStd) and its sprms, read
// as Word 97's; its Stshi has room for one font, ftcStandardChpStsh, where
// Word 97's ftcAsci stands.
function parseStyles(
  wd: Uint8Array,
  table: Uint8Array,
  fonts: ReadonlyArray<string>,
  word6 = false,
): DocStyles | undefined {
  const fc = u32(wd, word6 ? WORD6_FIB.fcStshf : OFF_FCSTSHF);
  const lcb = u32(wd, word6 ? WORD6_FIB.lcbStshf : OFF_LCBSTSHF);
  if (lcb < 6 || fc + lcb > table.length) return undefined;
  const stsh = table.subarray(fc, fc + lcb);
  const cbStshi = u16(stsh, 0);
  if (cbStshi < 4 || 2 + cbStshi > stsh.length) return undefined;
  const cstd = u16(stsh, 2);
  const cbStdBase = u16(stsh, 4);
  const font = (key: FontKey, off: number): DocCharProps => {
    const name = cbStshi >= off ? fonts[u16(stsh, off)] : undefined;
    return name ? { [key]: name } : {};
  };
  // Word 6's one font is every script's, as its sprmCFtc is.
  const defaults: DocCharProps = word6
    ? {
        ...DEFAULT_CHARS,
        ...font('fontAscii', 14),
        ...font('fontEastAsia', 14),
        ...font('fontOther', 14),
      }
    : {
        ...DEFAULT_CHARS,
        ...font('fontAscii', 14),
        ...font('fontEastAsia', 16),
        ...font('fontOther', 18),
        ...font('fontBi', 20),
      };
  const stds: Array<Std | undefined> = [];
  let p = 2 + cbStshi;
  for (let istd = 0; istd < cstd && p + 2 <= stsh.length; istd++) {
    const cbStd = u16(stsh, p);
    p += 2;
    stds.push(
      cbStd > 0 && p + cbStd <= stsh.length
        ? parseStd(stsh.subarray(p, p + cbStd), cbStdBase, word6)
        : undefined,
    );
    p += cbStd;
  }

  type ParagraphStyle = ReturnType<DocStyles['paragraph']>;
  const none: ParagraphStyle = { istd: 0, para: {}, chars: defaults };
  const memo = new Map<number, ParagraphStyle>();
  const paragraph = (istd: number, depth = 0): ParagraphStyle => {
    const hit = memo.get(istd);
    if (hit) return hit;
    const std = stds[istd];
    let out: ParagraphStyle;
    if (depth >= MAX_STYLE_DEPTH) out = none;
    else if (std?.stk !== STK_PARAGRAPH)
      out = istd !== 0 ? paragraph(0, depth + 1) : none; // read as Normal
    else {
      const base =
        std.base !== ISTD_NIL && std.base !== istd ? paragraph(std.base, depth + 1) : none;
      const para: DocParaProps = std.papx
        ? {
            ...base.para,
            ...decodePapxGrpprl(std.papx),
            // A style's tab sprms change its base's stops, not none.
            ...tabsOver(std.papx, base.para.tabs),
          }
        : base.para;
      // A built-in heading's level is its sti's, whatever its own sprmPOutLvl
      // says, and as the style's own level the styles based on it inherit it.
      // Word 16 for Mac, reading back a .doc it saved itself (`outline level
      // of paragraph format`, 2026-11-20): "heading 4", saved with no
      // sprmPOutLvl, is level 4, and a style based on it level 4 too;
      // "heading 5", saved with sprmPOutLvl 1, is level 5, and a style based on
      // it that states nothing is level 5 as well, not 2. A style based on
      // "heading 1" that states body text (9) is body text.
      const fixed = std.sti >= STI_HEADING_1 && std.sti <= STI_HEADING_9 ? std.sti - 1 : undefined;
      out = {
        istd,
        para: fixed !== undefined ? { ...para, outlineLevel: fixed } : para,
        chars: std.chpx
          ? { ...base.chars, ...decodeChpxGrpprl(std.chpx, base.chars, fonts) }
          : base.chars,
        ...(fixed !== undefined ? { fixedOutlineLevel: fixed } : {}),
      };
    }
    memo.set(istd, out);
    return out;
  };
  const character = (istd: number, under: DocCharProps, depth = 0): DocCharProps => {
    const std = stds[istd];
    if (std?.stk !== STK_CHARACTER || depth >= MAX_STYLE_DEPTH) return under;
    const base =
      std.base !== ISTD_NIL && std.base !== istd ? character(std.base, under, depth + 1) : under;
    return std.chpx ? { ...base, ...decodeChpxGrpprl(std.chpx, base, fonts) } : base;
  };
  // The font, charset and language a style gives its runs, along its bases:
  // with nothing, the Stshi's font.
  const plain: CodeHints = cbStshi >= 14 ? { ftc: u16(stsh, 14) } : {};
  const hintMemo = new Map<number, CodeHints>();
  const codeHints = (istd: number, depth = 0): CodeHints => {
    const hit = hintMemo.get(istd);
    if (hit) return hit;
    const std = stds[istd];
    if (!std || depth >= MAX_STYLE_DEPTH) return plain;
    const base =
      std.base !== ISTD_NIL && std.base !== istd ? codeHints(std.base, depth + 1) : plain;
    const out = std.chpx ? { ...base, ...codeHintsOf(std.chpx) } : base;
    hintMemo.set(istd, out);
    return out;
  };
  return {
    paragraph: (istd) => paragraph(istd),
    character: (istd, base) => character(istd, base),
    codeHints: (istd) => codeHints(istd),
    lineNumber: character(
      stds.findIndex((std) => std?.sti === STI_LINE_NUMBER),
      paragraph(0).chars,
    ),
    names: new Map(
      stds.flatMap((std, istd) =>
        std?.stk === STK_PARAGRAPH && std.name ? [[istd, std.name] as const] : [],
      ),
    ),
  };
}

// A Word 6 STD's base is 8 bytes, not 10, and its name eight-bit: a byte of
// length, the characters and a NUL. Its UPXs then start on an even byte of the
// STD, as Word 97's do; their sprms are rewritten as Word 97's.
function parseStd(std: Uint8Array, cbStdBase: number, word6 = false): Std | undefined {
  if (std.length < 6) return undefined;
  const sti = u16(std, 0) & 0x0fff;
  const stk = u16(std, 2) & 0x0f;
  const base = u16(std, 2) >> 4;
  const cupx = u16(std, 4) & 0x0f;
  let q = cbStdBase;
  if (q + 2 > std.length) return { sti, stk, base };
  // The name and its terminator.
  const cch = word6 ? std[q]! : u16(std, q);
  let names = '';
  if (word6) {
    names = String.fromCharCode(...std.subarray(q + 1, q + 1 + cch));
    q += 1 + cch + 1;
    q += q & 1;
  } else {
    for (let at = q + 2; at < q + 2 + cch * 2 && at + 2 <= std.length; at += 2) {
      names += String.fromCharCode(u16(std, at));
    }
    q += 2 + cch * 2 + 2;
  }
  const name = names.split(',')[0]!;
  const upx: Array<Uint8Array> = [];
  for (let k = 0; k < cupx && q + 2 <= std.length; k++) {
    const cb = u16(std, q);
    q += 2;
    if (q + cb > std.length) break;
    upx.push(std.subarray(q, q + cb));
    q += cb + (cb & 1);
  }
  const grpprl = (g: Uint8Array): Uint8Array => (word6 ? word6Grpprl(g) : g);
  if (stk === STK_PARAGRAPH) {
    const papx = upx[0] && upx[0].length >= 2 ? grpprl(upx[0].subarray(2)) : undefined; // past its istd
    const chpx = upx[1] ? grpprl(upx[1]) : undefined;
    return { sti, stk, base, name, ...(papx ? { papx } : {}), ...(chpx ? { chpx } : {}) };
  }
  if (stk === STK_CHARACTER) {
    return { sti, stk, base, ...(upx[0] ? { chpx: grpprl(upx[0]) } : {}) };
  }
  return { sti, stk, base };
}

// What a (Word 97) grpprl says of its runs' code page: the font of
// sprmCRgFtc0, the charset of a sprmCChs that sets one, the language of
// sprmCRgLid0_80.
function codeHintsOf(d: Uint8Array): CodeHints {
  let ftc: number | undefined;
  let chs: number | undefined;
  let lid: number | undefined;
  for (const s of sprms(d)) {
    if (s.sprm === SPRM_C_RG_FTC0) ftc = u16(d, s.op);
    else if (s.sprm === SPRM_C_CHS && d[s.op] !== 0) chs = d[s.op + 1];
    else if (s.sprm === SPRM_C_RG_LID0_80) lid = u16(d, s.op);
  }
  return {
    ...(ftc !== undefined ? { ftc } : {}),
    ...(chs !== undefined ? { chs } : {}),
    ...(lid !== undefined ? { lid } : {}),
  };
}

// The character style a run's CHPX names (sprmCIstd), if it names one.
function charStyleOf(grpprl: Uint8Array): number | undefined {
  let istd: number | undefined;
  for (const s of sprms(grpprl)) if (s.sprm === SPRM_C_ISTD) istd = u16(grpprl, s.op);
  return istd;
}

// The list tables (DOC-10): PlfLfo (the LFOs, then each one's LFOLVL overrides)
// and PlfLst (the LSTFs + the LVL array appended after them). Bounds-checked
// throughout — structural doubt yields no/fewer lists (so a list item falls back
// to a generic bullet) or no overrides, never a wrong number. [MS-DOC]
// §2.9.{129,130,131,132,133,150}; the LVL array starts at fcPlfLst + lcbPlfLst
// (lcbPlfLst covers only the LSTFs).
function parseListTables(
  wd: Uint8Array,
  table: Uint8Array,
  fonts: ReadonlyArray<string>,
): DocListTables | undefined {
  const lstFc = u32(wd, OFF_FCPLFLST);
  const lstLcb = u32(wd, OFF_LCBPLFLST);
  if (lstLcb === 0 || lstFc + 2 > table.length) return undefined;

  const lfos = readLfos(wd, table, fonts);

  // PlfLst: cLst (i16) then cLst × 28-byte LSTF (lsid @0, flags @26 fSimpleList b0).
  const cLst = i16(table, lstFc);
  if (cLst <= 0 || cLst > 0xffff) return undefined;
  const lstfs: Array<{ lsid: number; simple: boolean }> = [];
  for (let i = 0; i < cLst && lstFc + 2 + i * 28 + 28 <= table.length; i++) {
    const base = lstFc + 2 + i * 28;
    lstfs.push({ lsid: u32(table, base) | 0, simple: (table[base + 26]! & 0x01) !== 0 });
  }

  // The LVL array follows the LSTFs, in list order; each list contributes 1 LVL
  // (fSimpleList) or 9, in level order. Each LVL is variable-length, so walk it.
  const lists = new Map<number, DocList>();
  let p = lstFc + lstLcb;
  lstfs.forEach((lstf, index) => {
    const levels: Array<DocLvl> = [];
    for (let l = 0; l < (lstf.simple ? 1 : 9); l++) {
      const lvl = readLvl(table, p, fonts);
      if (!lvl) {
        p = table.length;
        break;
      }
      levels.push(lvl.info);
      p = lvl.next;
    }
    if (!lists.has(lstf.lsid)) lists.set(lstf.lsid, { index, simple: lstf.simple, levels });
  });
  return lfos.length > 0 || lists.size > 0 ? { lfos, lists } : undefined;
}

// PlfLfo: lfoMac (u32), lfoMac × 16-byte LFO (lsid @0, clfolvl @12), then one
// LFOData per LFO in the same order: a 4-byte cp and the LFO's clfolvl LFOLVLs.
// An LFOLVL is iStartAt (i32) and a 32-bit word (iLvl b0–3, fStartAt b4,
// fFormatting b5; the rest is grfhic and unused bits, which Word leaves set),
// followed by a whole LVL when fFormatting is on. 53379.doc's LFOs 2 and 66
// redefine level 0 of list -2 that way. The overrides are read only while they
// fit the PlfLfo; past that every LFO keeps its list as it is.
function readLfos(wd: Uint8Array, table: Uint8Array, fonts: ReadonlyArray<string>): Array<DocLfo> {
  const fc = u32(wd, OFF_FCPLFLFO);
  const lcb = u32(wd, OFF_LCBPLFLFO);
  if (fc + 4 > table.length) return [];
  const end = Math.min(table.length, lcb > 0 ? fc + lcb : table.length);
  const lfoMac = u32(table, fc);
  const heads: Array<{ lsid: number; clfolvl: number }> = [];
  for (let i = 0; i < lfoMac && fc + 4 + i * 16 + 16 <= table.length; i++) {
    const base = fc + 4 + i * 16;
    heads.push({ lsid: u32(table, base) | 0, clfolvl: table[base + 12]! });
  }
  const overrides: Array<Array<DocLfoLevel> | undefined> = [];
  let p = fc + 4 + heads.length * 16;
  read: for (const head of heads) {
    // clfolvl "MUST be less than or equal to 0x09".
    if (head.clfolvl > 9 || p + 4 > end) break;
    p += 4; // cp
    const levels: Array<DocLfoLevel> = [];
    for (let k = 0; k < head.clfolvl; k++) {
      if (p + 8 > end) break read;
      const iStartAt = u32(table, p) | 0;
      const bits = table[p + 4]!;
      p += 8;
      const ilvl = bits & 0x0f;
      let lvl: DocLvl | undefined;
      if ((bits & 0x20) !== 0) {
        const read = readLvl(table, p, fonts);
        if (!read || read.next > end) break read;
        lvl = read.info;
        p = read.next;
      }
      if (ilvl > 8) continue;
      // With the formatting comes the level's own start, as a .docx's
      // `w:lvlOverride/w:lvl` brings its `w:start`.
      const startAt = (bits & 0x10) !== 0 ? (lvl ? lvl.iStartAt : iStartAt) : undefined;
      if (startAt === undefined && !lvl) continue;
      levels.push({ ilvl, ...(startAt !== undefined ? { startAt } : {}), ...(lvl ? { lvl } : {}) });
    }
    overrides.push(levels.length > 0 ? levels : undefined);
  }
  return heads.map((h, i) => {
    const levels = overrides[i];
    return levels ? { lsid: h.lsid, levels } : { lsid: h.lsid };
  });
}

// One LVL = LVLF (28 bytes: iStartAt i32 @0, nfc u8 @4, the jc/fLegal/… bits
// @5, ixchFollow u8 @15, cbGrpprlChpx @24, cbGrpprlPapx @25, ilvlRestartLim @26)
// + grpprlPapx + grpprlChpx + the Xst number-text template (u16 cch then cch UTF-16LE code
// units). Returns the level + the next offset.
function readLvl(
  d: Uint8Array,
  off: number,
  fonts: ReadonlyArray<string>,
): { info: DocLvl; next: number } | undefined {
  if (off + 28 > d.length) return undefined;
  const iStartAt = u32(d, off) | 0;
  const nfc = d[off + 4]!;
  const legal = (d[off + 5]! & 0x04) !== 0;
  const noRestart = (d[off + 5]! & 0x08) !== 0;
  const follow = d[off + 15]!;
  const cbChpx = d[off + 24]!;
  const cbPapx = d[off + 25]!;
  const papxAt = off + 28;
  let p = papxAt + cbPapx + cbChpx;
  if (p + 2 > d.length) return undefined;
  const grpprlPapx = d.subarray(papxAt, papxAt + cbPapx);
  const grpprlChpx = d.subarray(papxAt + cbPapx, p);
  const cch = u16(d, p);
  p += 2;
  const xst: Array<number> = [];
  for (let i = 0; i < cch && p + 2 <= d.length; i++) {
    xst.push(u16(d, p));
    p += 2;
  }
  const para = cbPapx > 0 ? { ...decodePapxGrpprl(grpprlPapx), ...tabsOver(grpprlPapx, []) } : {};
  const chars = cbChpx > 0 ? decodeChpxGrpprl(grpprlChpx, {}, fonts) : {};
  return {
    info: {
      nfc,
      iStartAt,
      xst,
      follow,
      ...(cbPapx > 0 ? { grpprlPapx } : {}),
      ...(cbChpx > 0 ? { grpprlChpx } : {}),
      ...(Object.keys(para).length > 0 ? { para } : {}),
      ...(Object.keys(chars).length > 0 ? { chars } : {}),
      ...(legal ? { legal } : {}),
      ...(noRestart ? { restartAfter: d[off + 26]! } : {}),
    },
    next: p,
  };
}

/**
 * The list level a list item stands at: its 1-based `ilfo` names the list (by
 * its LFO's lsid), `ilvl` the level — the LFO's own where it redefines it — and
 * a simple list has the one level, which `ilvl` comes back as. Undefined when
 * the tables don't hold it.
 */
export function listLevel(
  tables: DocListTables | undefined,
  ilfo: number,
  ilvl: number,
):
  | {
      readonly lsid: number;
      readonly list: DocList;
      readonly ilvl: number;
      readonly lvl: DocLvl;
      /** Where the LFO starts the level again (its fStartAt), if it does. */
      readonly startAt?: number;
    }
  | undefined {
  if (!tables || ilfo < 1 || ilfo > tables.lfos.length) return undefined;
  const lfo = tables.lfos[ilfo - 1]!;
  const list = tables.lists.get(lfo.lsid);
  if (!list) return undefined;
  const at = list.simple ? 0 : ilvl;
  const override = lfo.levels?.find((o) => o.ilvl === at);
  const lvl = override?.lvl ?? list.levels[at];
  if (!lvl) return undefined;
  return {
    lsid: lfo.lsid,
    list,
    ilvl: at,
    lvl,
    ...(override?.startAt !== undefined ? { startAt: override.startAt } : {}),
  };
}

// The [MS-DOC] Ico colour index (§2.9.59) → "RRGGBB" (0 = auto → black for a
// border). 0x0D is dark-red #800000 (the spec HTML's duplicate of 0x0C is errata).
const ICO_RGB: ReadonlyArray<string> = [
  '000000',
  '000000',
  '0000FF',
  '00FFFF',
  '00FF00',
  'FF00FF',
  'FF0000',
  'FFFF00',
  'FFFFFF',
  '000080',
  '008080',
  '008000',
  '800080',
  '800000',
  '808000',
  '808080',
  'C0C0C0',
];

/**
 * Which way the lines of a cell, a frame or a section run, where they are not level: the
 * docx `w:textDirection` Word has for it.
 */
export type DocTextFlow = 'tbRl' | 'btLr' | 'tbRlV';

// [MS-DOC] TextFlow, a frame's three flags (vertical, backwards, font rotated) read as one
// number, and the MSOTXFL of a section, whose 1, 3 and 5 are what Word makes of a .docx
// section's `tbRl`, `btLr` and `tbRlV`. 4 is level, with the East Asian letters turned.
const TEXT_FLOWS: ReadonlyMap<number, DocTextFlow> = new Map([
  [1, 'tbRl'],
  [3, 'btLr'],
  [5, 'tbRlV'],
]);

// One TC80 (§2.9.328): tcgrf (u16) + wWidth (i16) + 4 × Brc80 (top, left, bottom,
// right). The 2-bit vertMerge field (tcgrf bits 5–6): 1 = continuation, 3 = restart.
// Bits 0 and 1 are the horizontal merge of Word 97 (TCGRF fFirstMerged,
// fMerged), which Word still reads in a file that uses it; bits 7–8 vertAlign
// (0 top, 1 centre, 2 bottom) — every cell of F11 is centred. Bits 2–4 between them are
// its text flow.
function parseTc80(d: Uint8Array, off: number): DocTc {
  const tcgrf = u16(d, off);
  const vm = (tcgrf >> 5) & 0x3;
  const hMerge = (tcgrf & 0x2) !== 0 ? 'merged' : (tcgrf & 0x1) !== 0 ? 'first' : undefined;
  const va = (tcgrf >> 7) & 0x3;
  const vertAlign = va === 1 ? 'center' : va === 2 ? 'bottom' : undefined;
  const textFlow = TEXT_FLOWS.get((tcgrf >> 2) & 0x7);
  const top = tcEdge(d, off + 4);
  const left = tcEdge(d, off + 8);
  const bottom = tcEdge(d, off + 12);
  const right = tcEdge(d, off + 16);
  const borders = {
    ...(top ? { top } : {}),
    ...(left ? { left } : {}),
    ...(bottom ? { bottom } : {}),
    ...(right ? { right } : {}),
  };
  return {
    ...(Object.keys(borders).length > 0 ? { borders } : {}),
    ...(vm === 3 ? { vMerge: 'restart' as const } : {}),
    ...(vm === 1 ? { vMerge: 'continue' as const } : {}),
    ...(hMerge ? { hMerge } : {}),
    ...(vertAlign ? { vertAlign } : {}),
    ...(textFlow ? { textFlow } : {}),
  };
}

// One TC80 edge (a Brc80MayBeNil): unset when all four bytes are 0, so that the
// table's border holds; 'none' when it draws no line, which takes the table's
// away; else its line.
function tcEdge(d: Uint8Array, off: number): DocCellEdge | undefined {
  if (off + 4 > d.length) return undefined;
  if (d[off] === 0 && d[off + 1] === 0 && d[off + 2] === 0 && d[off + 3] === 0) return undefined;
  return parseBrc80(d, off) ?? 'none';
}

// One Brc80 (§2.9.18): dptLineWidth (u8, ⅛ pt), brcType (u8), ico (u8). An "on"
// border has a real line style; nil (0x00 / 0xFF) or zero width → no border.
function parseBrc80(d: Uint8Array, off: number): DocBorder | undefined {
  if (off + 4 > d.length) return undefined;
  return borderLine(
    d[off]!,
    d[off + 1]!,
    ICO_RGB[d[off + 2]!] ?? '000000',
    d[off + 3]! & 0x1f,
    (d[off + 3]! & 0x20) !== 0,
  );
}

// One Brc (§2.9.16): cv (a COLORREF), dptLineWidth (u8, ⅛ pt), brcType (u8),
// then dptSpace and the flags (u16). An automatic colour is drawn black.
function parseBrc(d: Uint8Array, off: number): DocBorder | undefined {
  if (off + 8 > d.length) return undefined;
  const cv = colorRefHex(d, off);
  return borderLine(
    d[off + 4]!,
    d[off + 5]!,
    cv === 'auto' ? '000000' : cv,
    d[off + 6]! & 0x1f,
    (d[off + 6]! & 0x20) !== 0,
  );
}

// [MS-DOC] §2.9.16 brcType → the ST_Border name of the same pattern. Word for
// Mac saves a .docx cell boxed in each pattern as exactly these (our probe of
// all of them), except `outset` and `inset`: their TC80 says
// thickThinLargeGap (18) and thinThickLargeGap (17), with 26 and 27 in
// sprmTCellBrcType beside it (a table's own sprmTTableBorders says 26 and
// 27). Word draws the two as a single line, the TC80's types as a double.
// 5 is Word 97's hairline, which ST_Border has no name for: a thin single. A
// type with no name here (the art borders from 0x40) is drawn as a single.
const BRC_TYPES: ReadonlyArray<string | undefined> = [
  undefined,
  'single',
  'thick',
  'double',
  undefined,
  'single', // hairline
  'dotted',
  'dashed',
  'dotDash',
  'dotDotDash',
  'triple',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
  'thinThickMediumGap',
  'thickThinMediumGap',
  'thinThickThinMediumGap',
  'thinThickLargeGap',
  'thickThinLargeGap',
  'thinThickThinLargeGap',
  'wave',
  'doubleWave',
  'dashSmallGap',
  'dashDotStroked',
  'threeDEmboss',
  'threeDEngrave',
  'outset',
  'inset',
];

// A border's line from its width (⅛ pt), brcType and dptSpace (points): none
// for type 0 or nil (0xFF), or for no width.
function borderLine(
  width: number,
  brcType: number,
  hex: string,
  spacePt = 0,
  shadow = false,
): DocBorder | undefined {
  if (brcType === 0x00 || brcType === 0xff || width === 0) return undefined;
  return {
    lineType: BRC_TYPES[brcType] ?? 'single',
    widthEighths: Math.max(2, width),
    colorHex: hex,
    ...(spacePt > 0 ? { spacePt } : {}),
    ...(shadow ? { shadow } : {}),
  };
}

// The table's six borders from sprmTTableBorders80 (a Brc80 each, `size` 4)
// or sprmTTableBorders (a Brc each, `size` 8): top, left, bottom, right, then
// the inside horizontal and vertical edges.
function tableBorders(
  d: Uint8Array,
  op: number,
  len: number,
  size: 4 | 8,
): DocTableBorders | undefined {
  if (len < 6 * size) return undefined;
  const read = size === 4 ? parseBrc80 : parseBrc;
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const;
  const out: { -readonly [K in keyof DocTableBorders]: DocBorder } = {};
  sides.forEach((side, i) => {
    const line = read(d, op + i * size);
    if (line) out[side] = line;
  });
  return out;
}

// An (r, g, b) byte triple → an upper-case 6-hex-digit colour (a COLORREF stores
// its channels as R, G, B in that order).
function colorHex(r: number, g: number, b: number): string {
  return [r, g, b]
    .map((c) => c.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

// A COLORREF at `off` — red, green, blue and fAuto, which is 0xFF for the
// automatic colour — as a 6-hex RGB or 'auto'.
function colorRefHex(d: Uint8Array, off: number): string {
  return d[off + 3] === 0xff ? 'auto' : colorHex(d[off]!, d[off + 1]!, d[off + 2]!);
}

// An Ico as a 6-hex RGB, or 'auto' for 0 and for an index past the
// palette.
function icoHex(ico: number): string {
  return ico > 0 ? (ICO_RGB[ico] ?? 'auto') : 'auto';
}

// [MS-DOC] Ipat — a shading pattern, as the ST_Shd it is in a .docx: what
// `shadingFillHex` blends by. 0xFFFF (ipatNil) paints nothing; a pattern with
// no counterpart there is drawn as its fill alone.
const IPAT_SHD: ReadonlyMap<number, string> = new Map([
  [0x00, 'clear'],
  [0x01, 'solid'],
  [0x02, 'pct5'],
  [0x03, 'pct10'],
  [0x04, 'pct20'],
  [0x05, 'pct25'],
  [0x06, 'pct30'],
  [0x07, 'pct40'],
  [0x08, 'pct50'],
  [0x09, 'pct60'],
  [0x0a, 'pct70'],
  [0x0b, 'pct75'],
  [0x0c, 'pct80'],
  [0x0d, 'pct90'],
  [0x0e, 'horzStripe'],
  [0x0f, 'vertStripe'],
  [0x10, 'diagStripe'],
  [0x11, 'diagStripe'],
  [0x12, 'horzCross'],
  [0x13, 'diagCross'],
  [0x14, 'thinHorzStripe'],
  [0x15, 'thinVertStripe'],
  [0x16, 'thinDiagStripe'],
  [0x17, 'thinDiagStripe'],
  [0x18, 'thinHorzCross'],
  [0x19, 'thinDiagCross'],
  [0x25, 'pct12'],
  [0x26, 'pct15'],
  [0x2b, 'pct35'],
  [0x2c, 'pct37'],
  [0x2e, 'pct45'],
  [0x31, 'pct55'],
  [0x33, 'pct62'],
  [0x34, 'pct65'],
  [0x39, 'pct85'],
  [0x3a, 'pct87'],
  [0x3c, 'pct95'],
  [0xffff, 'nil'],
]);

// A Shd's colours and pattern → what it paints, or 'none'.
function shdHex(fore: string, back: string, ipat: number): string {
  return shadingFillHex(IPAT_SHD.get(ipat) ?? 'clear', fore, back) ?? 'none';
}

// The sections whose break is not in the text: a tracked change deleted it.
function sectionsGone(
  ends: ReadonlyMap<number, number>,
  main: ReadonlyArray<DocParagraph>,
): ReadonlySet<number> {
  const kept = new Set(main.map((p) => p.sectionEnd));
  return new Set([...ends.values()].filter((section) => !kept.has(section)));
}

// [MS-DOC] Plcfhdd — the header/footer stories live in the same piece-table
// stream, after the main text and footnotes; Plcfhdd is a plex of CPs (relative
// to that start) dividing it into stories. The first 6 are doc-wide separators;
// then 6 per section: even/odd page header, even/odd page footer, first-page
// header, first-page footer. A story with no characters at all is the previous
// section's, as Word's "same as previous" writes it (53379.doc leaves two of its
// eight sections so); one whose characters hold no text has no header or footer.
// Each story ends with one paragraph mark more than its paragraphs, which no
// page shows: LibreOffice writes a one-line header as "text", CR, CR.
function extractHeaderFooters(
  wd: Uint8Array,
  hdd: HeaderStories | undefined,
  pieces: ReadonlyArray<Piece>,
  chpx: ReadonlyArray<BteRun<DocCharProps>>,
  papx: ReadonlyArray<BteRun<DocParaProps>>,
  picture: PictureSource,
  sectionCount: number,
  styles: DocStyles | undefined,
  fonts: ReadonlyArray<string>,
  floats: ReadonlyMap<number, DocAnchored>,
  listTables: DocListTables | undefined,
  gone: ReadonlySet<number>, // the sections whose break a tracked change deleted
): ReadonlyArray<DocHeaderFooters> | undefined {
  if (!hdd) return undefined;
  const n = hdd.cps.length; // CP entries
  const hddStart = hdd.start; // the header story's first CP

  // Story i spans CP[i]..CP[i+1] (relative to hddStart): `inherit` when it has
  // no characters (or the plex ends before it), else its paragraphs, or
  // undefined when they hold no text.
  const story = (i: number): ReadonlyArray<DocParagraph> | undefined | 'inherit' => {
    if (i + 1 >= n) return 'inherit';
    const a = hddStart + hdd.cps[i]!;
    const b = hddStart + hdd.cps[i + 1]!;
    if (b <= a) return 'inherit';
    const paras = buildParagraphs(
      wd,
      pieces,
      chpx,
      papx,
      a,
      b,
      picture,
      undefined,
      styles,
      fonts,
      floats,
      listTables,
    );
    const last = paras[paras.length - 1];
    if (last && last.runs.length === 0) paras.pop(); // the story's closing mark
    const hasContent = paras.some((p) =>
      p.runs.some((r) => r.text.length > 0 || r.picture || r.shape),
    );
    return hasContent ? paras : undefined;
  };

  // Each section's six stories begin at index 6 + 6 × section, in the order of
  // SLOTS; an inherited one is the previous section's very array.
  const SLOTS = [
    'evenHeader',
    'defaultHeader', // odd-page = the primary header
    'evenFooter',
    'defaultFooter', // odd-page = the primary footer
    'firstHeader',
    'firstFooter',
  ] as const;
  const out: Array<DocHeaderFooters> = [];
  let prev: DocHeaderFooters = {};
  // The last section's that is one of the document's yet.
  let prevKept: DocHeaderFooters = {};
  for (let sec = 0; sec < sectionCount; sec++) {
    const hf: { -readonly [K in keyof DocHeaderFooters]: DocHeaderFooters[K] } = {};
    const stories = SLOTS.map((_, k) => story(6 + sec * 6 + k));
    // After a section whose break was deleted, one with any story of its own is
    // the same as the section before both, and one with none has all of its.
    const from = stories.every((got) => got === 'inherit') ? prev : prevKept;
    SLOTS.forEach((slot, k) => {
      const got = stories[k];
      const paras = got === 'inherit' ? from[slot] : got;
      if (paras) hf[slot] = paras;
    });
    out.push(hf);
    prev = hf;
    if (!gone.has(sec)) prevKept = hf;
  }
  return out.some((hf) => Object.keys(hf).length > 0) ? out : undefined;
}

// The header stories: where they start, and the Plcfhdd's CPs from there.
interface HeaderStories {
  readonly start: number;
  readonly cps: ReadonlyArray<number>;
}

// A Plcfhdd's CPs, or none when the stories have no characters or it is not
// there to read.
function readHddCps(
  wd: Uint8Array,
  table: Uint8Array,
  ccpHdd: number,
  fc: number,
  lcb: number,
): Array<number> | undefined {
  if (ccpHdd === 0 || lcb < 8 || fc + lcb > table.length) return undefined;
  return Array.from({ length: Math.floor(lcb / 4) }, (_, i) => u32(table, fc + i * 4));
}

// §2.9.38 Clx — zero or more Prc (each a 0x01 byte + i16 length + grpprl) then
// the Pcdt: a 0x02 byte, a u32 length, and the PlcPcd of that length.
function findPlcPcd(clx: Uint8Array): Uint8Array | undefined {
  let p = 0;
  while (p < clx.length) {
    const clxt = clx[p];
    if (clxt === 0x01) {
      if (p + 3 > clx.length) return undefined;
      p += 3 + u16(clx, p + 1);
    } else if (clxt === 0x02) {
      if (p + 5 > clx.length) return undefined;
      const lcb = u32(clx, p + 1);
      const start = p + 5;
      if (start + lcb > clx.length) return undefined;
      return clx.subarray(start, start + lcb);
    } else {
      return undefined;
    }
  }
  return undefined;
}

// §2.8.35 PlcPcd — (n+1) CPs then n Pcds (8 bytes). Piece i spans CP[i]..CP[i+1];
// its Pcd.fc gives the byte offset and 8-vs-16-bit encoding. A Word 6 Pcd.fc is
// the offset as it stands, of eight-bit text.
function parsePieces(plc: Uint8Array, word6 = false): Array<Piece> {
  if (plc.length < 4 + 8) return [];
  const n = Math.floor((plc.length - 4) / 12);
  if (n <= 0) return [];
  const pcdBase = (n + 1) * 4;
  const pieces: Array<Piece> = [];
  for (let i = 0; i < n; i++) {
    const fcRaw = u32(plc, pcdBase + i * 8 + 2);
    if (word6) {
      pieces.push({
        cpStart: u32(plc, i * 4),
        cpEnd: u32(plc, (i + 1) * 4),
        fc: fcRaw,
        compressed: true,
      });
      continue;
    }
    const compressed = (fcRaw & FC_COMPRESSED) !== 0;
    pieces.push({
      cpStart: u32(plc, i * 4),
      cpEnd: u32(plc, (i + 1) * 4),
      fc: compressed ? (fcRaw & FC_MASK) >>> 1 : fcRaw & FC_MASK,
      compressed,
    });
  }
  return pieces;
}

// §2.8.5/§2.8.6 PlcBte{Papx,Chpx} — a PLC of (n+1) FCs then n PnFkp (u32, page in
// the low 22 bits). Each names a 512-byte FKP page; `parsePage` reads its runs.
//
// A Word 6 file's PNs are two bytes, and its PLC may name fewer pages than the
// FIB counts (cpnBte): then the pages are cpnBte from the first (pnFirst) on,
// one after another, as LibreOffice reads them.
function parsePlcBte<TProps>(
  wd: Uint8Array,
  table: Uint8Array,
  fcOff: number,
  lcbOff: number,
  parsePage: (page: Uint8Array, out: Array<BteRun<TProps>>) => void,
  word6?: { readonly pnFirst: number; readonly cpnBte: number },
): Array<BteRun<TProps>> {
  const fcPlc = u32(wd, fcOff);
  const lcbPlc = u32(wd, lcbOff);
  const pnSize = word6 ? 2 : 4;
  const plc =
    lcbPlc >= 4 + pnSize && fcPlc + lcbPlc <= table.length
      ? table.subarray(fcPlc, fcPlc + lcbPlc)
      : new Uint8Array(0);
  const n = plc.length > 0 ? Math.floor((plc.length - 4) / (4 + pnSize)) : 0;
  const pages: Array<number> = [];
  if (word6 && word6.cpnBte > n) {
    for (let i = 0; i < word6.cpnBte; i++) pages.push(word6.pnFirst + i);
  } else {
    const pnBase = (n + 1) * 4;
    for (let i = 0; i < n; i++) {
      pages.push(word6 ? u16(plc, pnBase + i * 2) : u32(plc, pnBase + i * pnSize) & PN_MASK);
    }
  }
  const out: Array<BteRun<TProps>> = [];
  for (const pn of pages) {
    const pageOff = pn * FKP_SIZE;
    if (pageOff + FKP_SIZE > wd.length) continue;
    parsePage(wd.subarray(pageOff, pageOff + FKP_SIZE), out);
  }
  out.sort((a, b) => a.fcStart - b.fcStart);
  return out;
}

// §2.9.55 ChpxFkp — (crun+1) FCs, crun 1-byte word-offsets to each CHPX (0 = no
// formatting), and crun in byte 511. A CHPX is a u8 length then grpprl bytes.
function parseChpxFkp(
  page: Uint8Array,
  out: Array<BteRun<DocCharProps>>,
  fonts: ReadonlyArray<string>,
  word6 = false,
): void {
  const crun = page[FKP_SIZE - 1]!;
  if (crun === 0 || (crun + 1) * 4 + crun > FKP_SIZE - 1) return;
  for (let i = 0; i < crun; i++) {
    const fcStart = u32(page, i * 4);
    const fcEnd = u32(page, (i + 1) * 4);
    if (fcEnd <= fcStart) continue;
    const wordOff = page[(crun + 1) * 4 + i]!;
    if (wordOff !== 0) {
      const chpxOff = wordOff * 2;
      const cb = chpxOff < FKP_SIZE ? page[chpxOff]! : 0;
      if (cb > 0 && chpxOff + 1 + cb <= FKP_SIZE) {
        const chpx = page.subarray(chpxOff + 1, chpxOff + 1 + cb);
        const grpprl = word6 ? word6Grpprl(chpx) : chpx;
        out.push({ fcStart, fcEnd, props: decodeChpxGrpprl(grpprl, {}, fonts), grpprl });
        continue;
      }
    }
    out.push({ fcStart, fcEnd, props: {} });
  }
}

// §2.9.23 PapxFkp — (cpara+1) FCs, then cpara 13-byte BX (first byte = word-offset
// of the PapxInFkp, the rest is the ignored PHE), and cpara in byte 511. A
// PapxInFkp is a u8 cb (cb≠0 ⇒ GrpPrlAndIstd is 2·cb−1 bytes; cb=0 ⇒ a second u8
// gives 2·cb2 bytes), whose first 2 bytes are the istd and the rest the grpprl.
//
// A Word 6 BX is 7 bytes (its PHE 6), and a PAPX's byte counts words: 2·cw
// bytes, the istd and the grpprl, its sprms read as Word 97's.
function parsePapxFkp(page: Uint8Array, out: Array<BteRun<DocParaProps>>, word6 = false): void {
  const cpara = page[FKP_SIZE - 1]!;
  const bxSize = word6 ? 7 : 13;
  if (cpara === 0 || (cpara + 1) * 4 + cpara * bxSize > FKP_SIZE - 1) return;
  const bxBase = (cpara + 1) * 4;
  for (let i = 0; i < cpara; i++) {
    const fcStart = u32(page, i * 4);
    const fcEnd = u32(page, (i + 1) * 4);
    if (fcEnd <= fcStart) continue;
    const papxOff = page[bxBase + i * bxSize]! * 2;
    if (papxOff !== 0 && papxOff < FKP_SIZE) {
      const cb = page[papxOff]!;
      const size = word6 ? 2 * cb : cb !== 0 ? 2 * cb - 1 : 2 * (page[papxOff + 1] ?? 0);
      const start = word6 || cb !== 0 ? papxOff + 1 : papxOff + 2;
      if (size >= 2 && start + size <= FKP_SIZE) {
        const papx = page.subarray(start + 2, start + size);
        const grpprl = word6 ? word6Grpprl(papx) : papx;
        const istd = u16(page, start);
        out.push({ fcStart, fcEnd, props: decodePapxGrpprl(grpprl), grpprl, istd });
        continue;
      }
    }
    out.push({ fcStart, fcEnd, props: {} });
  }
}

// §2.6.2 sprmPHugePapx — a paragraph whose properties do not fit its FKP page
// keeps them in the Data stream, at the offset its PAPX gives: a PrcData, an
// i16 cbGrpprl and that many bytes of grpprl. Word does it for the TTP of a
// wide table (F10's ten-column one, whose sprmTDefTable alone is 223 bytes);
// read only from the page, the row lost even sprmPFInTable and fell out of its
// table. The run's grpprl becomes the page's with the Data stream's after it.
function withHugePapx(
  runs: Array<BteRun<DocParaProps>>,
  data: Uint8Array | undefined,
): Array<BteRun<DocParaProps>> {
  if (!data) return runs;
  return runs.map((run) => {
    if (!run.grpprl) return run;
    let off: number | undefined;
    for (const s of sprms(run.grpprl)) if (s.sprm === SPRM_P_HUGE_PAPX) off = u32(run.grpprl, s.op);
    if (off === undefined || off + 2 > data.length) return run;
    const cb = i16(data, off);
    if (cb <= 0) return run;
    const huge = data.subarray(off + 2, Math.min(data.length, off + 2 + cb));
    const grpprl = new Uint8Array(run.grpprl.length + huge.length);
    grpprl.set(run.grpprl);
    grpprl.set(huge, run.grpprl.length);
    return { ...run, props: decodePapxGrpprl(grpprl), grpprl };
  });
}

// §2.6.1 — pick the character sprms out of a grpprl, skipping the rest by their
// spra-derived operand size so the walk stays aligned.
// `style` is what the run's style gives it: a toggle (0x80, 0x81) is read against it.
// A font sprm names its font by its index in `fonts`, the font table; one past
// the end of it, or one with no name, names none.
function decodeChpxGrpprl(
  d: Uint8Array,
  style: DocCharProps = {},
  fonts: ReadonlyArray<string> = [],
): DocCharProps {
  let deleted: boolean | undefined;
  let bold: boolean | undefined;
  let italic: boolean | undefined;
  let strike: boolean | undefined;
  let caps: boolean | undefined;
  let smallCaps: boolean | undefined;
  let hidden: boolean | undefined;
  let webHidden: boolean | undefined;
  let specVanish: boolean | undefined;
  let vertAlign: DocCharProps['vertAlign'];
  let raiseHalfPts: number | undefined;
  let spacingTwips: number | undefined;
  let charScale: number | undefined;
  let kernHalfPts: number | undefined;
  let underlineKul: number | undefined;
  let sizeHalfPts: number | undefined;
  let boldBi: boolean | undefined;
  let italicBi: boolean | undefined;
  let sizeBiHalfPts: number | undefined;
  let fSpec: boolean | undefined;
  let picOffset: number | undefined;
  let symbol: DocCharProps['symbol'];
  let rtl: boolean | undefined;
  let complexScript: boolean | undefined;
  // Word 2000 on writes each language twice, as the sprm of Word 97 and as its
  // own; its own wins wherever it stands.
  let lid0: number | undefined;
  let lid0Of97: number | undefined;
  let lid1: number | undefined;
  let lid1Of97: number | undefined;
  let lidBi: number | undefined;
  // Word writes the exact colour (sprmCCv) beside the nearest of the palette
  // (sprmCIco): F10's dark red C00000 comes with ico 13, 800000. The exact one
  // wins whichever comes first; the palette's is for a file that has no other.
  let cv: string | undefined;
  let ico: string | undefined;
  let highlight: string | undefined;
  let shd: string | undefined;
  let shd80: string | undefined;
  const named: { [K in FontKey]?: string } = {};
  const font = (key: FontKey, ftc: number): void => {
    const name = fonts[ftc];
    if (name) named[key] = name;
  };
  for (const s of sprms(d)) {
    switch (s.sprm) {
      case SPRM_C_FBOLD:
        bold = toggleBool(d[s.op]!, style.bold);
        break;
      case SPRM_C_FITALIC:
        italic = toggleBool(d[s.op]!, style.italic);
        break;
      case SPRM_C_FSTRIKE:
        strike = toggleBool(d[s.op]!, style.strike);
        break;
      case SPRM_C_FRMARK_DEL:
        deleted = toggleBool(d[s.op]!, style.deleted);
        break;
      case SPRM_C_FCAPS:
        caps = toggleBool(d[s.op]!, style.caps);
        break;
      case SPRM_C_FSMALL_CAPS:
        smallCaps = toggleBool(d[s.op]!, style.smallCaps);
        break;
      case SPRM_C_FVANISH:
        hidden = toggleBool(d[s.op]!, style.hidden);
        break;
      case SPRM_C_FWEB_HIDDEN:
        webHidden = toggleBool(d[s.op]!, style.webHidden);
        break;
      case SPRM_C_FSPEC_VANISH:
        specVanish = toggleBool(d[s.op]!, style.specVanish);
        break;
      case SPRM_C_ISS:
        // §2.6.1 — "MUST be one of" 0, 1 and 2, so any other says nothing.
        vertAlign = (['baseline', 'superscript', 'subscript'] as const)[d[s.op]!];
        break;
      case SPRM_C_HPS_POS:
        raiseHalfPts = i16(d, s.op);
        break;
      case SPRM_C_DXA_SPACE:
        spacingTwips = i16(d, s.op);
        break;
      case SPRM_C_CHAR_SCALE: {
        // A percentage of 1 to 600; Word writes nothing else.
        const v = u16(d, s.op);
        if (v >= 1 && v <= 600) charScale = v;
        break;
      }
      case SPRM_C_HPS_KERN:
        kernHalfPts = u16(d, s.op);
        break;
      case SPRM_C_KUL:
        underlineKul = d[s.op]!;
        break;
      case SPRM_C_HPS:
        sizeHalfPts = u16(d, s.op);
        break;
      case SPRM_C_FBOLD_BI:
        boldBi = toggleBool(d[s.op]!, style.boldBi);
        break;
      case SPRM_C_FITALIC_BI:
        italicBi = toggleBool(d[s.op]!, style.italicBi);
        break;
      case SPRM_C_HPS_BI:
        sizeBiHalfPts = u16(d, s.op);
        break;
      case SPRM_C_RG_FTC0:
        font('fontAscii', u16(d, s.op));
        break;
      case SPRM_C_SYMBOL: {
        const name = fonts[u16(d, s.op)];
        symbol = { ...(name ? { font: name } : {}), code: u16(d, s.op + 2) };
        break;
      }
      case SPRM_C_RG_FTC1:
        font('fontEastAsia', u16(d, s.op));
        break;
      case SPRM_C_RG_FTC2:
        font('fontOther', u16(d, s.op));
        break;
      case SPRM_C_FTC_BI:
        font('fontBi', u16(d, s.op));
        break;
      case SPRM_C_FSPEC:
        fSpec = d[s.op] !== 0;
        break;
      // Which slot of the run's fonts a letter is set in turns on these two: in
      // a run marked neither, Word sets Arabic in the ASCII font, not in the
      // complex-script one (see `fontSlotOf`).
      case SPRM_C_FBIDI:
        rtl = toggleBool(d[s.op]!, style.rtl);
        break;
      case SPRM_C_FCOMPLEX_SCRIPTS:
        complexScript = toggleBool(d[s.op]!, style.complexScript);
        break;
      case SPRM_C_PIC_LOCATION:
        picOffset = u32(d, s.op);
        break;
      case SPRM_C_RG_LID0:
        lid0 = u16(d, s.op);
        break;
      case SPRM_C_RG_LID0_80:
        lid0Of97 = u16(d, s.op);
        break;
      case SPRM_C_RG_LID1:
        lid1 = u16(d, s.op);
        break;
      case SPRM_C_RG_LID1_80:
        lid1Of97 = u16(d, s.op);
        break;
      case SPRM_C_LID_BI:
        lidBi = u16(d, s.op);
        break;
      case SPRM_C_CV:
        cv = colorRefHex(d, s.op);
        break;
      case SPRM_C_ICO:
        ico = icoHex(d[s.op]!);
        break;
      case SPRM_C_HIGHLIGHT: {
        const hex = icoHex(d[s.op]!);
        highlight = hex === 'auto' ? 'none' : hex;
        break;
      }
      case SPRM_C_SHD:
        // Shd: cvFore, cvBack (COLORREFs) and ipat (u16).
        if (s.len >= 10)
          shd = shdHex(colorRefHex(d, s.op), colorRefHex(d, s.op + 4), u16(d, s.op + 8));
        break;
      case SPRM_C_SHD80: {
        // Shd80: icoFore (5 bits), icoBack (5 bits), ipat (6 bits).
        const v = u16(d, s.op);
        shd80 = shdHex(icoHex(v & 0x1f), icoHex((v >> 5) & 0x1f), v >> 10);
        break;
      }
    }
  }
  const color = cv ?? ico;
  const shading = shd ?? shd80;
  const lid = lid0 ?? lid0Of97;
  const lidEastAsia = lid1 ?? lid1Of97;
  return {
    ...(deleted !== undefined ? { deleted } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
    ...(strike !== undefined ? { strike } : {}),
    ...(caps !== undefined ? { caps } : {}),
    ...(smallCaps !== undefined ? { smallCaps } : {}),
    ...(hidden !== undefined ? { hidden } : {}),
    ...(webHidden !== undefined ? { webHidden } : {}),
    ...(specVanish !== undefined ? { specVanish } : {}),
    ...(vertAlign !== undefined ? { vertAlign } : {}),
    ...(raiseHalfPts !== undefined ? { raiseHalfPts } : {}),
    ...(spacingTwips !== undefined ? { spacingTwips } : {}),
    ...(charScale !== undefined ? { charScale } : {}),
    ...(kernHalfPts !== undefined ? { kernHalfPts } : {}),
    ...(underlineKul !== undefined ? { underlineKul } : {}),
    ...(sizeHalfPts !== undefined ? { sizeHalfPts } : {}),
    ...(boldBi !== undefined ? { boldBi } : {}),
    ...(italicBi !== undefined ? { italicBi } : {}),
    ...(sizeBiHalfPts !== undefined ? { sizeBiHalfPts } : {}),
    ...named,
    ...(rtl !== undefined ? { rtl } : {}),
    ...(complexScript !== undefined ? { complexScript } : {}),
    ...(lid !== undefined ? { lid } : {}),
    ...(lidEastAsia !== undefined ? { lidEastAsia } : {}),
    ...(lidBi !== undefined ? { lidBi } : {}),
    ...(fSpec ? { fSpec } : {}),
    ...(picOffset !== undefined ? { picOffset } : {}),
    ...(symbol !== undefined ? { symbol } : {}),
    ...(color !== undefined ? { color } : {}),
    ...(highlight !== undefined ? { highlight } : {}),
    ...(shading !== undefined ? { shading } : {}),
  };
}

// The paragraph sprms — justification, indents (signed twips) and the before/
// after spacing (twips).
function decodePapxGrpprl(d: Uint8Array): DocParaProps {
  let jc: number | undefined;
  let jc80: number | undefined;
  let bidi: boolean | undefined;
  let indentLeftTwips: number | undefined;
  let indentRightTwips: number | undefined;
  let indentFirstTwips: number | undefined;
  let spaceBeforeTwips: number | undefined;
  let spaceAfterTwips: number | undefined;
  let spaceBeforeAuto: boolean | undefined;
  let spaceAfterAuto: boolean | undefined;
  let contextualSpacing: boolean | undefined;
  let spaceBesideLatin: boolean | undefined;
  let spaceBesideDigits: boolean | undefined;
  let noLineNumbers: boolean | undefined;
  let lineSpacing: { dyaLine: number; multiple: boolean } | undefined;
  let inTable: boolean | undefined;
  let rowEnd: boolean | undefined;
  let cellEdgesTwips: Array<number> | undefined;
  let cellDescriptors: Array<DocTc> | undefined;
  let cellShadings: Array<string | undefined> | undefined;
  let cellShadings80: Array<string | undefined> | undefined;
  let tableBorders80: DocTableBorders | undefined;
  let tableBorders97: DocTableBorders | undefined;
  // The paragraph's rules, by side: the Brc80s and the Brcs.
  const brc80: { [K in (typeof PARA_BRC_SIDES)[number]]?: DocParaEdge } = {};
  const brc: { [K in (typeof PARA_BRC_SIDES)[number]]?: DocParaEdge } = {};
  const cellColors = new Map<'top' | 'left' | 'bottom' | 'right', { op: number; len: number }>();
  let cellBrcTypes: { op: number; len: number } | undefined;
  const textFlows: Array<{ first: number; lim: number; code: number }> = [];
  let listIlfo: number | undefined;
  let listIlvl: number | undefined;
  let widowControl: boolean | undefined;
  let keepNext: boolean | undefined;
  let keepLines: boolean | undefined;
  let pageBreakBefore: boolean | undefined;
  let outlineLevel: number | undefined;
  let shd: string | undefined;
  let shd80: string | undefined;
  const frame: {
    framePc?: number;
    frameXas?: number;
    frameYas?: number;
    frameWidthTwips?: number;
    frameHeightAbs?: number;
    frameWr?: number;
    frameHSpaceTwips?: number;
    frameVSpaceTwips?: number;
    frameDcs?: number;
    frameTextFlow?: DocTextFlow;
  } = {};
  let rowHeader: boolean | undefined;
  let cantSplit: boolean | undefined;
  let cantSplit90: boolean | undefined;
  let rowHeightTwips: number | undefined;
  let gapHalf: number | undefined;
  const padding: { top?: number; left?: number; bottom?: number; right?: number } = {};
  for (const s of sprms(d)) {
    switch (s.sprm) {
      // The row's own properties ride on its TTP beside sprmTDefTable.
      case SPRM_T_TABLE_HEADER:
        rowHeader = d[s.op] !== 0;
        break;
      case SPRM_T_F_CANT_SPLIT:
        cantSplit = d[s.op] !== 0;
        break;
      case SPRM_T_F_CANT_SPLIT_90:
        cantSplit90 = d[s.op] !== 0;
        break;
      case SPRM_T_DYA_ROW_HEIGHT:
        rowHeightTwips = i16(d, s.op);
        break;
      case SPRM_T_DXA_GAP_HALF:
        gapHalf = i16(d, s.op);
        break;
      case SPRM_T_CELL_PADDING_DEFAULT: {
        // CSSA: itcFirst, itcLim, grfbrc (top 1, left 2, bottom 4,
        // right 8), ftsWidth and wWidth. F10 states 10 twips left and right.
        const grfbrc = d[s.op + 2] ?? 0;
        if (s.len < 6 || d[s.op + 3] !== FTS_DXA) break;
        const w = u16(d, s.op + 4);
        if (grfbrc & 0x1) padding.top = w;
        if (grfbrc & 0x2) padding.left = w;
        if (grfbrc & 0x4) padding.bottom = w;
        if (grfbrc & 0x8) padding.right = w;
        break;
      }
      case SPRM_P_JC80:
        jc80 = d[s.op]!;
        break;
      case SPRM_P_JC:
        jc = d[s.op]!;
        break;
      case SPRM_P_F_BIDI:
        bidi = d[s.op] !== 0;
        break;
      case SPRM_P_DXA_LEFT:
      case SPRM_P_DXA_LEFT_2000:
        indentLeftTwips = i16(d, s.op);
        break;
      case SPRM_P_DXA_RIGHT:
      case SPRM_P_DXA_RIGHT_2000:
        indentRightTwips = i16(d, s.op);
        break;
      case SPRM_P_DXA_LEFT1:
      case SPRM_P_DXA_LEFT1_2000:
        indentFirstTwips = i16(d, s.op);
        break;
      case SPRM_P_DYA_BEFORE:
        spaceBeforeTwips = u16(d, s.op);
        break;
      case SPRM_P_DYA_AFTER:
        spaceAfterTwips = u16(d, s.op);
        break;
      case SPRM_P_F_DYA_BEFORE_AUTO:
        spaceBeforeAuto = d[s.op] !== 0;
        break;
      case SPRM_P_F_DYA_AFTER_AUTO:
        spaceAfterAuto = d[s.op] !== 0;
        break;
      case SPRM_P_F_NO_LINE_NUMB:
        noLineNumbers = d[s.op] !== 0;
        break;
      case SPRM_P_F_CONTEXTUAL_SPACING:
        contextualSpacing = d[s.op] !== 0;
        break;
      case SPRM_P_F_AUTO_SPACE_DE:
        spaceBesideLatin = d[s.op] !== 0;
        break;
      case SPRM_P_F_AUTO_SPACE_DN:
        spaceBesideDigits = d[s.op] !== 0;
        break;
      case SPRM_P_DYA_LINE:
        lineSpacing = { dyaLine: i16(d, s.op), multiple: i16(d, s.op + 2) === 1 };
        break;
      case SPRM_P_F_IN_TABLE:
        inTable = d[s.op] !== 0;
        break;
      case SPRM_P_F_TTP:
        rowEnd = d[s.op] !== 0;
        break;
      case SPRM_P_F_WIDOW_CONTROL:
        widowControl = d[s.op] !== 0;
        break;
      case SPRM_P_F_KEEP_FOLLOW:
        keepNext = d[s.op] !== 0;
        break;
      case SPRM_P_PC:
        frame.framePc = d[s.op]!;
        break;
      case SPRM_P_DXA_ABS:
        frame.frameXas = i16(d, s.op);
        break;
      case SPRM_P_DYA_ABS:
        frame.frameYas = i16(d, s.op);
        break;
      case SPRM_P_DXA_WIDTH:
        frame.frameWidthTwips = i16(d, s.op);
        break;
      case SPRM_P_W_HEIGHT_ABS:
        frame.frameHeightAbs = u16(d, s.op);
        break;
      case SPRM_P_WR:
        frame.frameWr = d[s.op]!;
        break;
      case SPRM_P_DXA_FROM_TEXT:
        frame.frameHSpaceTwips = i16(d, s.op);
        break;
      case SPRM_P_DYA_FROM_TEXT:
        frame.frameVSpaceTwips = i16(d, s.op);
        break;
      case SPRM_P_FRAME_TEXT_FLOW: {
        const flow = TEXT_FLOWS.get(u16(d, s.op) & 0x7);
        if (flow) frame.frameTextFlow = flow;
        else delete frame.frameTextFlow;
        break;
      }
      case SPRM_P_DCS:
        frame.frameDcs = u16(d, s.op);
        break;
      case SPRM_P_BRC_80[0]:
      case SPRM_P_BRC_80[1]:
      case SPRM_P_BRC_80[2]:
      case SPRM_P_BRC_80[3]:
      case SPRM_P_BRC_80[4]:
        // A Brc80 of no line takes the style's away; so does brcNil.
        if (s.op + 4 <= d.length) {
          brc80[PARA_BRC_SIDES[(SPRM_P_BRC_80 as ReadonlyArray<number>).indexOf(s.sprm)]!] =
            parseBrc80(d, s.op) ?? 'none';
        }
        break;
      case SPRM_P_BRC[0]:
      case SPRM_P_BRC[1]:
      case SPRM_P_BRC[2]:
      case SPRM_P_BRC[3]:
      case SPRM_P_BRC[4]:
        if (s.len >= 8) {
          brc[PARA_BRC_SIDES[(SPRM_P_BRC as ReadonlyArray<number>).indexOf(s.sprm)]!] =
            parseBrc(d, s.op) ?? 'none';
        }
        break;
      case SPRM_P_SHD:
        // §2.6.2 — an SDHOperand, its cb read: a Shd, cvFore, cvBack and ipat.
        if (s.len >= 10)
          shd = shdHex(colorRefHex(d, s.op), colorRefHex(d, s.op + 4), u16(d, s.op + 8));
        break;
      case SPRM_P_SHD80: {
        // A Shd80: icoFore (5 bits), icoBack (5 bits), ipat (6 bits).
        const v = u16(d, s.op);
        shd80 = shdHex(icoHex(v & 0x1f), icoHex((v >> 5) & 0x1f), v >> 10);
        break;
      }
      case SPRM_P_F_KEEP:
        keepLines = d[s.op] !== 0;
        break;
      case SPRM_P_F_PAGE_BREAK_BEFORE:
        pageBreakBefore = d[s.op] !== 0;
        break;
      case SPRM_P_OUT_LVL:
        // §2.6.2 — 0–8 the zero-based level, 9 body text; the operand "MUST
        // be one of" those, so any other says nothing.
        if (d[s.op]! <= BODY_TEXT_LEVEL) outlineLevel = d[s.op]!;
        break;
      case SPRM_T_DEF_TABLE: {
        // The operand is itcMac (u8), (itcMac+1) cell-boundary positions, then the
        // itcMac × TC80 cell descriptors (borders + vertical merge) — DOC-11.
        const cols = d[s.op] ?? 0;
        const edges: Array<number> = [];
        for (let i = 0; i <= cols && s.op + 1 + i * 2 + 2 <= d.length; i++) {
          edges.push(i16(d, s.op + 1 + i * 2));
        }
        if (edges.length >= 2) cellEdgesTwips = edges;
        const tcBase = s.op + 1 + (cols + 1) * 2;
        const descriptors: Array<DocTc> = [];
        for (let i = 0; i < cols && tcBase + i * 20 + 20 <= d.length; i++) {
          descriptors.push(parseTc80(d, tcBase + i * 20));
        }
        if (descriptors.length > 0) cellDescriptors = descriptors;
        break;
      }
      case SPRM_P_ILVL:
        // A level past the ninth is none a list has: Word 97's "List Bullet"
        // says 10, over a list of the old kind (ilfo 2047).
        listIlvl = d[s.op]! <= 8 ? d[s.op]! : 0;
        break;
      case SPRM_T_DEF_TABLE_SHD: {
        // §2.6.3 sprmTDefTableShd — an array of Shd (cvFore[4] cvBack[4] ipat[2]),
        // one per cell. cvBack is the cell's background fill (= the OOXML w:shd
        // @fill); a COLORREF whose 4th byte is 0x00 is a literal sRGB, 0xFF is auto.
        const shd: Array<string | undefined> = [];
        for (let i = 0; s.op + i * 10 + 10 <= d.length && i < MAX_ROW_CELLS; i++) {
          const o = s.op + i * 10 + 4; // cvBack
          shd.push(d[o + 3] === 0x00 ? colorHex(d[o]!, d[o + 1]!, d[o + 2]!) : undefined);
        }
        if (shd.length > 0) cellShadings = shd;
        break;
      }
      case SPRM_T_DEF_TABLE_SHD80: {
        // §2.6.3 sprmTDefTableShd80 — an Shd80 per cell (icoFore, icoBack and
        // ipat in a u16), all a row of Word 97's says and all Word 6's (its
        // sprmTDefTableShd) can: what each paints, pattern blended over fill.
        const shd: Array<string | undefined> = [];
        for (let i = 0; (i + 1) * 2 <= s.len && i < MAX_ROW_CELLS; i++) {
          const v = u16(d, s.op + i * 2);
          const hex = shdHex(icoHex(v & 0x1f), icoHex((v >> 5) & 0x1f), v >> 10);
          shd.push(hex === 'none' || hex === 'auto' ? undefined : hex);
        }
        if (shd.length > 0) cellShadings80 = shd;
        break;
      }
      case SPRM_T_TABLE_BORDERS_80:
        tableBorders80 = tableBorders(d, s.op, s.len, 4) ?? tableBorders80;
        break;
      case SPRM_T_TABLE_BORDERS:
        tableBorders97 = tableBorders(d, s.op, s.len, 8) ?? tableBorders97;
        break;
      case SPRM_T_TEXT_FLOW:
        textFlows.push({ first: d[s.op]!, lim: d[s.op + 1]!, code: u16(d, s.op + 2) });
        break;
      case SPRM_T_CELL_BRC_TYPE:
        cellBrcTypes = { op: s.op, len: s.len };
        break;
      case SPRM_P_ILFO:
        listIlfo = u16(d, s.op);
        break;
      default: {
        const side = SPRM_T_CELL_COLORS.find(([sprm]) => sprm === s.sprm)?.[1];
        if (side) cellColors.set(side, { op: s.op, len: s.len });
      }
    }
  }
  if (cellDescriptors && cellColors.size > 0) {
    cellDescriptors = cellDescriptors.map((tc, i) => recolorTc(tc, i, d, cellColors));
  }
  if (cellDescriptors && cellBrcTypes) {
    const at = cellBrcTypes;
    cellDescriptors = cellDescriptors.map((tc, i) => retypeTc(tc, i, d, at));
  }
  // …and each range of cells whose flow is stated apart, over the TC80s'.
  if (cellDescriptors && textFlows.length > 0) {
    cellDescriptors = cellDescriptors.map((tc, i) => {
      // The last one that names the cell.
      const stated = textFlows.filter(({ first, lim }) => i >= first && i < lim).pop();
      if (!stated) return tc;
      const { textFlow: _, ...rest } = tc;
      const textFlow = TEXT_FLOWS.get(stated.code);
      return { ...rest, ...(textFlow ? { textFlow } : {}) };
    });
  }
  // Word 2000 on writes both; the Brcs' exact colours win where they are.
  const tableBordersOf = tableBorders97 ?? tableBorders80;
  // …and the Shd's.
  const shading = shd ?? shd80;
  // …and the paragraph's own Brcs'.
  const edge = (side: (typeof PARA_BRC_SIDES)[number]): DocParaEdge | undefined =>
    brc[side] ?? brc80[side];
  const brcTop = edge('top');
  const brcLeft = edge('left');
  const brcBottom = edge('bottom');
  const brcRight = edge('right');
  const brcBetween = edge('between');
  // sprmPJc where Word wrote it; else sprmPJc80's side of the page, which in a
  // right-to-left paragraph is the other end of its lines.
  const logicalJc =
    jc ?? (jc80 !== undefined && bidi === true && (jc80 === 0 || jc80 === 2) ? 2 - jc80 : jc80);
  return {
    ...(logicalJc !== undefined ? { jc: logicalJc } : {}),
    ...(bidi !== undefined ? { bidi } : {}),
    ...(indentLeftTwips !== undefined ? { indentLeftTwips } : {}),
    ...(indentRightTwips !== undefined ? { indentRightTwips } : {}),
    ...(indentFirstTwips !== undefined ? { indentFirstTwips } : {}),
    ...(spaceBeforeTwips !== undefined ? { spaceBeforeTwips } : {}),
    ...(spaceBeforeAuto !== undefined ? { spaceBeforeAuto } : {}),
    ...(spaceAfterAuto !== undefined ? { spaceAfterAuto } : {}),
    ...(contextualSpacing !== undefined ? { contextualSpacing } : {}),
    ...(spaceBesideLatin !== undefined ? { spaceBesideLatin } : {}),
    ...(spaceBesideDigits !== undefined ? { spaceBesideDigits } : {}),
    ...(noLineNumbers !== undefined ? { noLineNumbers } : {}),
    ...(spaceAfterTwips !== undefined ? { spaceAfterTwips } : {}),
    ...(lineSpacing ? { lineSpacing } : {}),
    ...(inTable ? { inTable } : {}),
    ...(rowEnd ? { rowEnd } : {}),
    ...(cellEdgesTwips ? { cellEdgesTwips } : {}),
    ...(cellDescriptors ? { cellDescriptors } : {}),
    // Word 2000 on writes both; the Shd's exact colours win where they are.
    ...(cellShadings ? { cellShadings } : cellShadings80 ? { cellShadings: cellShadings80 } : {}),
    ...(tableBordersOf ? { tableBorders: tableBordersOf } : {}),
    ...(listIlfo !== undefined ? { listIlfo } : {}),
    ...(listIlvl !== undefined ? { listIlvl } : {}),
    ...(widowControl !== undefined ? { widowControl } : {}),
    ...(keepNext !== undefined ? { keepNext } : {}),
    ...(keepLines !== undefined ? { keepLines } : {}),
    ...(pageBreakBefore !== undefined ? { pageBreakBefore } : {}),
    ...(outlineLevel !== undefined ? { outlineLevel } : {}),
    ...(shading !== undefined ? { shading } : {}),
    ...(brcTop ? { brcTop } : {}),
    ...(brcLeft ? { brcLeft } : {}),
    ...(brcBottom ? { brcBottom } : {}),
    ...(brcRight ? { brcRight } : {}),
    ...(brcBetween ? { brcBetween } : {}),
    ...frame,
    ...(rowHeader ? { rowHeader } : {}),
    // Word writes both; the newer one says what the row is where it is there.
    ...((cantSplit ?? cantSplit90) ? { rowCantSplit: true } : {}),
    ...(rowHeightTwips ? { rowHeightTwips } : {}),
    ...(gapHalf !== undefined || Object.keys(padding).length > 0
      ? {
          cellPaddingTwips: {
            ...(gapHalf !== undefined && gapHalf >= 0 ? { left: gapHalf, right: gapHalf } : {}),
            ...padding,
          },
        }
      : {}),
  };
}

// Iterate a grpprl, yielding each sprm opcode, the offset of its operand and
// the operand's length past any count that prefixes it.
function* sprms(d: Uint8Array): Generator<{ sprm: number; op: number; len: number }> {
  let p = 0;
  while (p + 2 <= d.length) {
    const sprm = u16(d, p);
    p += 2;
    const spra = sprm >> 13;
    let op = p;
    let len = SPRA_LEN[spra]!;
    if (spra === 6) {
      if (SPRM_LONG_OPERAND.has(sprm)) {
        if (p + 2 > d.length) break;
        const cb = u16(d, p); // a 2-byte count, including the count field itself
        if (cb < 1) break;
        len = cb - 1;
        op = p + 2;
      } else {
        if (p >= d.length) break;
        len = d[p]!;
        op = p + 1;
        if (sprm === SPRM_P_CHG_TABS && len === CB_COMPUTED) {
          // §2.9.182 — the two counts, four bytes for each deletion (where and
          // how close) and three for each addition (where and its TBD).
          const cDel = d[op] ?? 0;
          const cAdd = d[op + 1 + 4 * cDel] ?? 0;
          len = 2 + 4 * cDel + 3 * cAdd;
        }
      }
    }
    if (op + len > d.length) break;
    yield { sprm, op, len };
    p = op + len;
  }
}

// A cell's TC80 with the types sprmTCellBrcType gives its `i`th cell, four
// bytes from `at.op + 4i` (top, left, bottom, right): a line takes the type
// named there. Word for Mac writes a .docx cell's `outset` top as
// thickThinLargeGap (18) in the TC80 and 26 here, and draws it as a single
// line; a cell past the end of the operand (Word leaves out the last ones)
// keeps its TC80's types.
function retypeTc(tc: DocTc, i: number, d: Uint8Array, at: { op: number; len: number }): DocTc {
  const b = tc.borders;
  if (!b || (i + 1) * 4 > at.len) return tc;
  const sides = ['top', 'left', 'bottom', 'right'] as const;
  const out: { -readonly [K in keyof NonNullable<DocTc['borders']>]: DocCellEdge } = {};
  sides.forEach((side, k) => {
    const line = b[side];
    if (!line) return;
    const type = BRC_TYPES[d[at.op + i * 4 + k]!];
    out[side] = line === 'none' || !type ? line : { ...line, lineType: type };
  });
  return { ...tc, borders: out };
}

// A cell's TC80 with the exact colours sprmTCellTopColor … sprmTCellRightColor
// give its `i`th cell, a COLORREF each: a line keeps its ico's colour where
// the colour is automatic or not given. Word for Mac writes a .docx cell's
// FFC000 bottom as ico 7, yellow, and that orange beside it, and draws it orange.
function recolorTc(
  tc: DocTc,
  i: number,
  d: Uint8Array,
  colors: ReadonlyMap<'top' | 'left' | 'bottom' | 'right', { op: number; len: number }>,
): DocTc {
  const b = tc.borders;
  if (!b) return tc;
  const edge = (side: 'top' | 'left' | 'bottom' | 'right'): DocCellEdge | undefined => {
    const line = b[side];
    const at = colors.get(side);
    if (!line || line === 'none' || !at || (i + 1) * 4 > at.len) return line;
    const cv = colorRefHex(d, at.op + i * 4);
    return cv === 'auto' ? line : { ...line, colorHex: cv };
  };
  const top = edge('top');
  const left = edge('left');
  const bottom = edge('bottom');
  const right = edge('right');
  return {
    ...tc,
    borders: {
      ...(top ? { top } : {}),
      ...(left ? { left } : {}),
      ...(bottom ? { bottom } : {}),
      ...(right ? { right } : {}),
    },
  };
}

// The custom tab stops a grpprl leaves a paragraph with, over the ones it had
// (`under`): each tab sprm in turn deletes the stops near its deletions, then
// adds its own, an addition replacing a stop at the same place. Undefined when
// the grpprl has no tab sprm. A malformed operand — counts that run past it or
// past 64 — changes nothing, the way LibreOffice discards it.
function changeTabs(
  d: Uint8Array,
  under: ReadonlyArray<DocTab> = [],
): ReadonlyArray<DocTab> | undefined {
  let tabs: Array<DocTab> | undefined;
  for (const s of sprms(d)) {
    if (s.sprm !== SPRM_P_CHG_TABS_PAPX && s.sprm !== SPRM_P_CHG_TABS) continue;
    const close = s.sprm === SPRM_P_CHG_TABS; // PChgTabsDelClose, with rgdxaClose
    const end = s.op + s.len;
    const cDel = d[s.op] ?? 0;
    const delStride = close ? 4 : 2;
    const addAt = s.op + 1 + delStride * cDel;
    if (cDel > MAX_TABS || addAt + 1 > end) continue;
    const cAdd = d[addAt]!;
    if (cAdd > MAX_TABS || addAt + 1 + 3 * cAdd > end) continue;
    let next = [...(tabs ?? under)];
    for (let i = 0; i < cDel; i++) {
      const at = i16(d, s.op + 1 + 2 * i);
      // rgdxaClose follows the whole of rgdxaDel; one under 25 twips is 25.
      const within = close
        ? Math.max(TAB_DEL_CLOSE_MIN, i16(d, s.op + 1 + 2 * cDel + 2 * i))
        : TAB_DEL_CLOSE_MIN;
      next = next.filter((t) => Math.abs(t.posTwips - at) > within);
    }
    for (let i = 0; i < cAdd; i++) {
      const posTwips = i16(d, addAt + 1 + 2 * i);
      const tbd = d[addAt + 1 + 2 * cAdd + i]!;
      next = next.filter((t) => t.posTwips !== posTwips);
      next.push({ posTwips, jc: tbd & 0x07, tlc: (tbd >> 3) & 0x07 });
    }
    tabs = next.sort((a, b) => a.posTwips - b.posTwips);
  }
  return tabs;
}

// The `tabs` field a grpprl gives a paragraph over `under`, to spread.
function tabsOver(
  d: Uint8Array | undefined,
  under: ReadonlyArray<DocTab> | undefined,
): { tabs?: ReadonlyArray<DocTab> } {
  const tabs = d ? changeTabs(d, under) : undefined;
  return tabs ? { tabs } : {};
}

// A toggle sprm operand: 0 off, 1 on, 0x80 what the style says, 0x81 the
// opposite of what it says (a style that says nothing is off).
function toggleBool(v: number, style: boolean | undefined): boolean | undefined {
  if (v === 0) return false;
  if (v === 1) return true;
  if (v === 0x80) return style;
  if (v === 0x81) return style !== true;
  return undefined;
}

// §2.9.158 PICF — the picture descriptor at a Data-stream offset: a header
// (cbHeader bytes) then the image. dxaGoal/dyaGoal are the natural size in twips,
// scaled by mx/my (per-mille) to what is shown of it, whatever its shape cuts off
// ([MS-DOC] PICMID). What follows the header depends on mfpf.mm: at
// MM_SHAPE / MM_SHAPEFILE an OfficeArtInlineSpContainer (§2.9.165), the shape
// and then the FBSE records whose BLIPs hold the picture, which may be a raster
// or a deflated metafile; at any other mapping mode the metafile itself, a WMF
// without its placeable header, as Word 6 stored it. 53379.doc's flow diagram is
// two such WMF BLIPs, and scanning for a raster signature lost both.
const MM_SHAPE = 0x0064;
const MM_SHAPEFILE = 0x0066;

// The picture a PICF's image region holds, as bytes the renderer can sniff.
function pictureBytes(region: Uint8Array, mm: number): Uint8Array | undefined {
  if (mm !== MM_SHAPE && mm !== MM_SHAPEFILE) {
    return isWmf(region) ? region : scanImage(region);
  }
  for (const rec of artRecords(region, 0, region.length)) {
    if (rec.type === ART_FBSE && rec.end - rec.body >= FBSE_HEADER) {
      const named = rec.body + FBSE_HEADER + region[rec.body + 33]!;
      const blip = artRecords(region, named, rec.end).next().value;
      const bytes = blip ? blipBytes(region, blip) : undefined;
      if (bytes) return bytes;
    } else if (rec.type >= ART_BLIP_FIRST && rec.type <= ART_BLIP_LAST) {
      const bytes = blipBytes(region, rec);
      if (bytes) return bytes;
    }
  }
  return scanImage(region);
}

// An OfficeArt BLIP record's picture: a raster as it stands, a metafile out of
// its (usually deflated) header — the reader `.ppt` and `.xls` share.
// A Mac PICT is left out, and counted among the drawings not read: nothing
// downstream draws one.
const ART_BLIP_PICT = 0xf01c;

function blipBytes(d: Uint8Array, rec: ArtRecord): Uint8Array | undefined {
  if (rec.type < ART_BLIP_FIRST || rec.type > ART_BLIP_LAST || rec.type === ART_BLIP_PICT) {
    return undefined;
  }
  return readEscherBlip(rec.type, rec.inst, d.subarray(rec.body, rec.end));
}

// An inline picture, or the WordArt that stands in a line with no picture of it:
// the PICF's shape is then a text path, drawn as one that floats is.
function extractPicture(data: Uint8Array, fcPic: number): DocAnchored | undefined {
  if (fcPic < 0 || fcPic + 0x24 > data.length) return undefined;
  const lcb = u32(data, fcPic);
  const cbHeader = u16(data, fcPic + 4);
  if (cbHeader < 0x2e || lcb <= cbHeader || fcPic + lcb > data.length) return undefined;
  const dxaGoal = u16(data, fcPic + 0x1c);
  const dyaGoal = u16(data, fcPic + 0x1e);
  const mx = u16(data, fcPic + 0x20) || 1000;
  const my = u16(data, fcPic + 0x22) || 1000;
  const widthTwips = Math.round((dxaGoal * mx) / 1000);
  const heightTwips = Math.round((dyaGoal * my) / 1000);
  const region = data.subarray(fcPic + cbHeader, fcPic + lcb);
  const mm = u16(data, fcPic + 6);
  const container =
    mm === MM_SHAPE || mm === MM_SHAPEFILE
      ? artRecords(region, 0, region.length).next().value
      : undefined;
  const art =
    container?.type === ART_SP_CONTAINER ? artShape(region, container, 0)?.shape : undefined;
  const bytes = pictureBytes(region, mm);
  if (bytes) {
    return { picture: { bytes, widthTwips, heightTwips, ...(art ? shownAs(art.props) : {}) } };
  }
  if (!art || !readTextPath(art.type, art.opt)) return undefined;
  const shape = docShape(art, widthTwips, heightTwips, 0, {
    art: { shapes: new Map(), blips: [] },
    story: () => undefined,
    chained: new Set(),
    notRead: { textBoxes: 0, shapes: 0, pictures: 0 },
  });
  return shape ? { shape } : undefined;
}

const IMAGE_MAGICS: ReadonlyArray<ReadonlyArray<number>> = [
  [0x89, 0x50, 0x4e, 0x47], // PNG
  [0xff, 0xd8, 0xff], // JPEG
  [0x47, 0x49, 0x46, 0x38], // GIF
  [0x42, 0x4d], // BMP
  [0x49, 0x49, 0x2a, 0x00], // TIFF (LE)
  [0x4d, 0x4d, 0x00, 0x2a], // TIFF (BE)
];

// The first known raster magic in the region → the bytes from there to the end
// (the OfficeArt blip header precedes the image payload).
function scanImage(region: Uint8Array): Uint8Array | undefined {
  const limit = Math.min(region.length, 512);
  for (let off = 0; off < limit; off++) {
    for (const magic of IMAGE_MAGICS) {
      if (off + magic.length <= region.length && magicAt(region, off, magic)) {
        return region.subarray(off);
      }
    }
  }
  return undefined;
}

function magicAt(d: Uint8Array, off: number, magic: ReadonlyArray<number>): boolean {
  for (let i = 0; i < magic.length; i++) if (d[off + i] !== magic[i]) return false;
  return true;
}

// [MS-ODRAW] record types and shape properties the floating pictures need.
const ART_DGG_CONTAINER = 0xf000;
const ART_BSTORE_CONTAINER = 0xf001;
const ART_DG_CONTAINER = 0xf002;
const ART_SP_CONTAINER = 0xf004;
const ART_FBSE = 0xf007;
const ART_FSP = 0xf00a;
const ART_FOPT = 0xf00b;
const ART_SECONDARY_FOPT = 0xf121;
const ART_TERTIARY_FOPT = 0xf122;
const ART_BLIP_FIRST = 0xf018; // [MS-ODRAW] OfficeArtBlip — any record type in 0xF018…0xF117
const ART_BLIP_LAST = 0xf117;
const FBSE_HEADER = 36; // OfficeArtFBSE up to its name
const OPT_LTXID = 0x0080; // the shape holds text: a text box
const OPT_PIB = 0x0104; // the picture's FBSE in the BStore, counted from 1
const OPT_POSH = 0x038f;
const OPT_POSRELH = 0x0390;
const OPT_POSV = 0x0391;
const OPT_POSRELV = 0x0392;
const OPT_WRAP_LEFT = 0x0384; // dxWrapDistLeft … dyWrapDistBottom, in EMUs
const OPT_WRAP_TOP = 0x0385;
const OPT_WRAP_RIGHT = 0x0386;
const OPT_WRAP_BOTTOM = 0x0387;
const ART_SPGR_CONTAINER = 0xf003; // a group: its own shape, then its members
const ART_FSPGR = 0xf009; // a group's own coordinate box
const ART_CHILD_ANCHOR = 0xf00f; // a member's rectangle in its group's box
const FSP_DELETED = 0x0008; // OfficeArtFSP flags
const FSP_FLIP_H = 0x0040;
const FSP_FLIP_V = 0x0080;
const OPT_ROTATION = 0x0004; // 16.16 fixed degrees, clockwise
const OPT_TEXT_LEFT = 0x0081; // dxTextLeft … dyTextBottom, in EMUs
const OPT_TEXT_TOP = 0x0082;
const OPT_TEXT_RIGHT = 0x0083;
const OPT_TEXT_BOTTOM = 0x0084;
const OPT_WRAP_TEXT = 0x0085; // 2: the lines do not wrap
const WRAP_TEXT_NONE = 2;
const OPT_ANCHOR_TEXT = 0x0087;
const OPT_TEXT_FLOW = 0x0088; // txflTextFlow
const OPT_VERTICES = 0x0145; // a freeform's pVertices
const OPT_FILL_TYPE = 0x0180;
const OPT_FILL_BLIP = 0x0186; // a picture or texture fill's FBSE, counted from 1
const FILL_TEXTURE = 2; // msofillTexture: a picture tiled at its own size
const FILL_PICTURE = 3; // msofillPicture: a picture stretched over the shape
const TEXT_INSET_SIDE_EMU = 91440; // a tenth of an inch, a text box's default side inset
const TEXT_INSET_EDGE_EMU = 45720; // and a twentieth above and below
const WRAP_SIDE_EMU = 114300; // an eighth of an inch, the default beside a picture
const FSPA_SIZE = 26;
const FTXBXS_SIZE = 22;
const MAX_ART_DEPTH = 16;

// One OfficeArt record: its header's version, instance and type, where its
// body starts and where the record ends.
interface ArtRecord {
  readonly ver: number;
  readonly inst: number;
  readonly type: number;
  readonly body: number;
  readonly end: number;
}

// The records laid end to end in d[start, end); a record whose length runs
// past `end` ends the walk.
function* artRecords(d: Uint8Array, start: number, end: number): Generator<ArtRecord> {
  let p = start;
  while (p + 8 <= end) {
    const verInst = u16(d, p);
    const body = p + 8;
    const recEnd = body + u32(d, p + 4);
    if (recEnd > end) return;
    yield { ver: verInst & 0x0f, inst: verInst >> 4, type: u16(d, p + 2), body, end: recEnd };
    p = recEnd;
  }
}

// What the OfficeArtContent ([MS-DOC] OfficeArtContent, at fcDggInfo) holds for the
// drawn objects: each shape by spid, and the bytes of each BStore entry's picture
// (undefined for one whose BLIP cannot be read).
interface OfficeArt {
  readonly shapes: Map<number, ArtShape>;
  readonly blips: Array<Uint8Array | undefined>;
}

// One OfficeArtSpContainer: its MSOSPT (the FSP's recInstance) and FSP flags,
// the simple values of its three FOPTs by property id, the primary FOPT itself
// (a freeform's path is complex data there), the drawing it is in (its dgglbl:
// 0 the main text, 1 the headers), and for a group's shapes the box the group
// lays its members out in (OfficeArtFSPGR), each member's rectangle in its
// group's box (OfficeArtChildAnchor) and the group's members by spid.
interface ArtShape {
  readonly type: number;
  readonly flags: number;
  readonly props: Map<number, number>;
  readonly opt?: { readonly data: Uint8Array; readonly count: number };
  readonly drawing: number;
  readonly groupBox?: ArtRect;
  readonly childAnchor?: ArtRect;
  members?: ReadonlyArray<number>;
}

// A rectangle as OfficeArt writes it: left, top, right, bottom.
type ArtRect = readonly [number, number, number, number];

// The drawing group (OfficeArtDggContainer, whose BStore lists the pictures),
// then each drawing (a dgglbl byte, 0 the main text and 1 the headers, and an
// OfficeArtDgContainer of shapes). An FBSE carries its BLIP after its name,
// or leaves it in the WordDocument stream at foDelay. A group is an
// OfficeArtSpgrContainer: its first shape is the group's own, the anchor names
// it, and the shapes and groups after it are its members.
function readOfficeArt(content: Uint8Array, wd: Uint8Array): OfficeArt {
  const shapes: OfficeArt['shapes'] = new Map();
  const blips: OfficeArt['blips'] = [];
  const blipAt = (d: Uint8Array, off: number): Uint8Array | undefined => {
    const rec = artRecords(d, off, d.length).next().value;
    return rec ? blipBytes(d, rec) : undefined;
  };
  const readBStore = (rec: ArtRecord): void => {
    for (const entry of artRecords(content, rec.body, rec.end)) {
      if (entry.type === ART_FBSE && entry.end - entry.body >= FBSE_HEADER) {
        const named = entry.body + FBSE_HEADER + content[entry.body + 33]!;
        const foDelay = u32(content, entry.body + 28);
        blips.push(
          entry.end - named >= 8
            ? blipAt(content.subarray(0, entry.end), named)
            : foDelay !== 0xffffffff && foDelay < wd.length
              ? blipAt(wd, foDelay)
              : undefined,
        );
      } else if (entry.type >= ART_BLIP_FIRST && entry.type <= ART_BLIP_LAST) {
        blips.push(blipBytes(content, entry));
      } else blips.push(undefined);
    }
  };
  const readShape = (rec: ArtRecord, drawing: number): number | undefined => {
    const read = artShape(content, rec, drawing);
    if (!read || shapes.has(read.spid) || (read.shape.flags & FSP_DELETED) !== 0) return undefined;
    shapes.set(read.spid, read.shape);
    return read.spid;
  };
  // The spids of the shapes and groups laid end to end in [start, end), a
  // group by its own shape's.
  const walk = (start: number, end: number, depth: number, drawing: number): Array<number> => {
    const spids: Array<number> = [];
    if (depth > MAX_ART_DEPTH) return spids;
    for (const rec of artRecords(content, start, end)) {
      if (rec.type === ART_SP_CONTAINER) {
        const spid = readShape(rec, drawing);
        if (spid !== undefined) spids.push(spid);
      } else if (rec.type === ART_SPGR_CONTAINER) {
        const [head, ...members] = walk(rec.body, rec.end, depth + 1, drawing);
        const group = head !== undefined ? shapes.get(head) : undefined;
        if (group && head !== undefined) {
          group.members = members;
          spids.push(head);
        }
      } else if (rec.type === ART_BSTORE_CONTAINER) readBStore(rec);
      else if (rec.ver === 0x0f) spids.push(...walk(rec.body, rec.end, depth + 1, drawing));
    }
    return spids;
  };
  let p = 0;
  const first = artRecords(content, 0, content.length).next().value;
  if (first?.type === ART_DGG_CONTAINER) {
    walk(first.body, first.end, 1, 0);
    p = first.end;
  }
  // Each drawing: its dgglbl byte, then its container.
  while (p + 9 <= content.length) {
    const rec = artRecords(content, p + 1, content.length).next().value;
    if (rec?.type !== ART_DG_CONTAINER) break;
    walk(rec.body, rec.end, 1, content[p]!);
    p = rec.end;
  }
  return { shapes, blips };
}

// One OfficeArtSpContainer: the shape in it, and the id it goes by.
function artShape(
  content: Uint8Array,
  rec: ArtRecord,
  drawing: number,
): { readonly spid: number; readonly shape: ArtShape } | undefined {
  let spid: number | undefined;
  let type = 0;
  let flags = 0;
  let opt: ArtShape['opt'];
  let groupBox: ArtRect | undefined;
  let childAnchor: ArtRect | undefined;
  const props = new Map<number, number>();
  for (const child of artRecords(content, rec.body, rec.end)) {
    if (child.type === ART_FSP && child.end - child.body >= 8) {
      spid = u32(content, child.body);
      flags = u32(content, child.body + 4);
      type = child.inst;
    } else if (child.type === ART_FSPGR) {
      groupBox = artRect(content, child);
    } else if (child.type === ART_CHILD_ANCHOR) {
      childAnchor = artRect(content, child);
    } else if (
      child.type === ART_FOPT ||
      child.type === ART_SECONDARY_FOPT ||
      child.type === ART_TERTIARY_FOPT
    ) {
      // recInstance properties of 6 bytes each: the id (complex and blip
      // flags in its top bits) and the value; complex data follows them.
      if (child.type === ART_FOPT) {
        opt = { data: content.subarray(child.body, child.end), count: child.inst };
      }
      for (let k = 0; k < child.inst && child.body + k * 6 + 6 <= child.end; k++) {
        const at = child.body + k * 6;
        props.set(u16(content, at) & 0x3fff, u32(content, at + 2));
      }
    }
  }
  if (spid === undefined) return undefined;
  return {
    spid,
    shape: {
      type,
      flags,
      props,
      ...(opt ? { opt } : {}),
      drawing,
      ...(groupBox ? { groupBox } : {}),
      ...(childAnchor ? { childAnchor } : {}),
    },
  };
}

function artRect(content: Uint8Array, rec: ArtRecord): ArtRect | undefined {
  if (rec.end - rec.body < 16) return undefined;
  return [
    i32(content, rec.body),
    i32(content, rec.body + 4),
    i32(content, rec.body + 8),
    i32(content, rec.body + 12),
  ];
}

// §2.8.24 PlcftxbxTxt — n+1 CPs and n 22-byte FTXBXS: story i runs from CP i
// to CP i+1, counted from the start of its text boxes' text. The last entry
// is no story but the end of the last one.
function textBoxStories(
  wd: Uint8Array,
  table: Uint8Array,
  fcOff: number,
  lcbOff: number,
): Array<{ start: number; end: number }> {
  const fc = u32(wd, fcOff);
  const lcb = u32(wd, lcbOff);
  if (lcb < 4 + FTXBXS_SIZE || fc + lcb > table.length) return [];
  const n = Math.floor((lcb - 4) / (4 + FTXBXS_SIZE));
  const stories: Array<{ start: number; end: number }> = [];
  for (let i = 0; i + 1 < n; i++) {
    const start = u32(table, fc + i * 4);
    const end = u32(table, fc + (i + 1) * 4);
    stories.push(end > start ? { start, end } : { start, end: start });
  }
  return stories;
}

// A text box's story, as a text box's lTxid names it: the stories of the main
// text's boxes, or of the headers' (`header`), counted from 0.
type TextBoxStory = (header: boolean, index: number) => ReadonlyArray<DocParagraph> | undefined;

// The drawn objects of a document by the CP of the 0x08 character each is
// anchored at, and a count of those that are not read. The main text's anchors
// are in PlcSpaMom and the headers' in PlcSpaHdr, whose CPs count from the
// start of the header text (`hddStart`): each a PlcfSpa ([MS-DOC]), n+1 CPs
// then n FSPAs of 26 bytes. An FSPA names its shape by spid. A shape with a
// pib is a picture, which the BStore holds; any other is drawn as its shape
// type and FOPT say (see {@link docShape}), and a text box's words are the
// story its lTxid names.
function readDrawings(
  wd: Uint8Array,
  table: Uint8Array,
  hddStart: number,
  story: TextBoxStory,
): { floats: Map<number, DocAnchored>; notRead: DocDrawingsNotRead | undefined } {
  const floats = new Map<number, DocAnchored>();
  const anchors: Array<{ cp: number; at: number; plc: Uint8Array }> = [];
  const plcfSpa = (fcOff: number, lcbOff: number, base: number): void => {
    const fc = u32(wd, fcOff);
    const lcb = u32(wd, lcbOff);
    if (lcb < 4 + FSPA_SIZE || fc + lcb > table.length) return;
    const plc = table.subarray(fc, fc + lcb);
    const n = Math.floor((lcb - 4) / (4 + FSPA_SIZE));
    for (let i = 0; i < n; i++) {
      anchors.push({ cp: base + u32(plc, i * 4), at: (n + 1) * 4 + i * FSPA_SIZE, plc });
    }
  };
  plcfSpa(OFF_FCPLCSPAMOM, OFF_LCBPLCSPAMOM, 0);
  plcfSpa(OFF_FCPLCSPAHDR, OFF_LCBPLCSPAHDR, hddStart);
  if (anchors.length === 0) return { floats, notRead: undefined };
  const fcDgg = u32(wd, OFF_FCDGGINFO);
  const lcbDgg = u32(wd, OFF_LCBDGGINFO);
  const art =
    lcbDgg > 0 && fcDgg + lcbDgg <= table.length
      ? readOfficeArt(table.subarray(fcDgg, fcDgg + lcbDgg), wd)
      : undefined;
  const notRead = { textBoxes: 0, shapes: 0, pictures: 0 };
  // [MS-ODRAW] lists a drawing's shapes from the back to the front.
  const orders = new Map([...(art?.shapes.keys() ?? [])].map((spid, i) => [spid, i]));
  // The stories more than one box shares: a chain of linked text boxes.
  const chained = new Set<string>();
  for (const s of art?.shapes.values() ?? []) {
    const txid = s.props.get(OPT_LTXID);
    if (txid !== undefined && (txid & 0xffff) > 0) chained.add(`${s.drawing}:${txid >>> 16}`);
  }
  const shapeOf = (s: ArtShape, widthTwips: number, heightTwips: number, depth: number) =>
    art
      ? docShape(s, widthTwips, heightTwips, depth, {
          art,
          story,
          chained,
          notRead,
        })
      : undefined;
  for (const { cp, at, plc } of anchors) {
    const spid = u32(plc, at);
    const shape = art?.shapes.get(spid);
    const props = shape?.props;
    // One its author has hidden is on no page, and is no drawing gone missing.
    if (isHiddenArt(props?.get(ART_GROUP_SHAPE_BOOLS))) continue;
    const pib = props?.get(OPT_PIB);
    const width = i32(plc, at + 12) - i32(plc, at + 4);
    const height = i32(plc, at + 16) - i32(plc, at + 8);
    if (!shape || !props || width < 0 || height < 0) {
      notRead.shapes++; // a shape not found, or one with no size
      continue;
    }
    const flags = u16(plc, at + 20);
    // A drawing turned through a quarter (45° to 135°, or 225° to 315°) is
    // anchored by the box it fills once turned: its own box is that one's
    // width and height swapped, about the same centre.
    const onSide = isQuarterTurned(props.get(OPT_ROTATION));
    const w = onSide ? height : width;
    const h = onSide ? width : height;
    const spin = spinOf(shape);
    const wrapPolygon = shape.opt && readWrapPolygon(shape.opt.data, shape.opt.count);
    const float: DocFloat = {
      xTwips: i32(plc, at + 4) + (width - w) / 2,
      yTwips: i32(plc, at + 8) + (height - h) / 2,
      ...(spin.rotationDeg !== undefined ? { turned: true } : {}),
      bx: (flags >> 1) & 0x3,
      by: (flags >> 3) & 0x3,
      wr: (flags >> 5) & 0xf,
      wrk: (flags >> 9) & 0xf,
      belowText: (flags & 0x4000) !== 0,
      ...(isKeptApartArt(props.get(ART_GROUP_SHAPE_BOOLS)) ? { noOverlap: true } : {}),
      order: orders.get(spid) ?? 0,
      ...(props.has(OPT_POSH) ? { posh: props.get(OPT_POSH)! } : {}),
      ...(props.has(OPT_POSRELH) ? { posrelh: props.get(OPT_POSRELH)! } : {}),
      ...(props.has(OPT_POSV) ? { posv: props.get(OPT_POSV)! } : {}),
      ...(props.has(OPT_POSRELV) ? { posrelv: props.get(OPT_POSRELV)! } : {}),
      wrapDistEmu: {
        left: props.get(OPT_WRAP_LEFT) ?? WRAP_SIDE_EMU,
        top: props.get(OPT_WRAP_TOP) ?? 0,
        right: props.get(OPT_WRAP_RIGHT) ?? WRAP_SIDE_EMU,
        bottom: props.get(OPT_WRAP_BOTTOM) ?? 0,
      },
      ...(wrapPolygon ? { wrapPolygon } : {}),
    };
    if (pib !== undefined && !shape.members && !props.has(OPT_LTXID)) {
      const bytes = art?.blips[pib - 1];
      if (!bytes || width === 0 || height === 0) {
        notRead.pictures++; // a picture whose bytes are not there, or a PICT
        continue;
      }
      floats.set(cp, {
        picture: {
          bytes,
          widthTwips: w,
          heightTwips: h,
          ...spin,
          float,
          ...shownAs(props),
        },
      });
      continue;
    }
    const drawn = shapeOf(shape, w, h, 0);
    if (!drawn) {
      notRead.shapes++; // a shape type with no geometry to draw it by
      continue;
    }
    floats.set(cp, { shape: { ...drawn, float } });
  }
  const any = notRead.textBoxes + notRead.shapes + notRead.pictures > 0;
  return { floats, notRead: any ? notRead : undefined };
}

function spinOf(s: ArtShape): DocSpin {
  const flipH = (s.flags & FSP_FLIP_H) !== 0;
  const flipV = (s.flags & FSP_FLIP_V) !== 0;
  const rotation = (s.props.get(OPT_ROTATION) ?? 0) | 0;
  const rotationDeg = turnAfterFlips(rotation / 65536, flipH, flipV);
  return {
    ...(flipH ? { flipH } : {}),
    ...(flipV ? { flipV } : {}),
    ...(rotationDeg !== 0 ? { rotationDeg } : {}),
  };
}

// What building a shape needs from the document around it.
interface ShapeContext {
  readonly art: OfficeArt;
  readonly story: TextBoxStory;
  readonly chained: ReadonlySet<string>;
  readonly notRead: { textBoxes: number; shapes: number; pictures: number };
}

const MAX_GROUP_DEPTH = 8;

// [MS-ODRAW] — one shape as it is drawn, at the size its anchor gives it. Its
// geometry is its shape type (a preset), or the path a freeform states; its
// fill and outline are the FOPT's, each on unless it is turned off (fFilled,
// fLine), white and a black 0.75 pt line unless it says otherwise; a text box
// holds the story its lTxid names. A group is the box its members are laid out
// in: each member's child anchor, in the group's own coordinates (its FSPGR),
// scaled to the group's size. A shape with neither a known type nor a path,
// and nothing else to draw, is not drawn.
function docShape(
  s: ArtShape,
  widthTwips: number,
  heightTwips: number,
  depth: number,
  ctx: ShapeContext,
): DocShape | undefined {
  const props = s.props;
  const placed = { widthTwips, heightTwips, shapeType: s.type, ...spinOf(s) };
  if (s.members) {
    if (depth >= MAX_GROUP_DEPTH || !s.groupBox) return undefined;
    const [gl, gt, gr, gb] = s.groupBox;
    const sx = gr !== gl ? widthTwips / (gr - gl) : 1;
    const sy = gb !== gt ? heightTwips / (gb - gt) : 1;
    const children: Array<{ shape: DocShape; xTwips: number; yTwips: number }> = [];
    for (const spid of s.members) {
      const member = ctx.art.shapes.get(spid);
      if (isHiddenArt(member?.props.get(ART_GROUP_SHAPE_BOOLS))) continue;
      const a = member?.childAnchor;
      if (!member || !a) {
        ctx.notRead.shapes++;
        continue;
      }
      const turned = isQuarterTurned(member.props.get(OPT_ROTATION));
      const bw = (a[2] - a[0]) * sx;
      const bh = (a[3] - a[1]) * sy;
      const w = turned ? bh : bw;
      const h = turned ? bw : bh;
      const pib = member.props.get(OPT_PIB);
      const picture = pib !== undefined && !member.members ? ctx.art.blips[pib - 1] : undefined;
      const shape = picture
        ? {
            widthTwips: w,
            heightTwips: h,
            shapeType: member.type,
            picture,
            ...shownAs(member.props),
            ...((member.flags & FSP_FLIP_H) !== 0 ? { flipH: true } : {}),
            ...((member.flags & FSP_FLIP_V) !== 0 ? { flipV: true } : {}),
          }
        : docShape(member, w, h, depth + 1, ctx);
      if (!shape) {
        if (pib !== undefined && !member.members) ctx.notRead.pictures++;
        else ctx.notRead.shapes++;
        continue;
      }
      children.push({
        shape,
        xTwips: (a[0] - gl) * sx + (bw - w) / 2,
        yTwips: (a[1] - gt) * sy + (bh - h) / 2,
      });
    }
    return children.length > 0 ? { ...placed, children } : undefined;
  }
  const path =
    (s.opt && props.has(OPT_VERTICES)
      ? readFreeformGeometry(s.opt.data, s.opt.count)
      : undefined) ?? binaryArc(s.type, s.opt);
  const txid = props.get(OPT_LTXID);
  const text = txid !== undefined ? textBoxText(s, txid, ctx) : undefined;
  if (txid !== undefined && !text) ctx.notRead.textBoxes++;
  const known = isKnownShapeType(s.type);
  const textPath = readTextPath(s.type, s.opt);
  if (!path && !known && txid === undefined && !textPath) return undefined;
  const prop = (id: number): number | undefined => props.get(id);
  const { fillHex, ...paint } = readOfficeArtPaint(prop, s.type, directColor);
  const fillPib = props.get(OPT_FILL_BLIP);
  const fillType = props.get(OPT_FILL_TYPE) ?? 0;
  const fillPicture =
    fillHex !== undefined &&
    (fillType === FILL_TEXTURE || fillType === FILL_PICTURE) &&
    fillPib !== undefined
      ? ctx.art.blips[fillPib - 1]
      : undefined;
  const adjust = statedAdjust((i) => props.get(PROP_ADJUST_VALUE + i));
  return {
    ...placed,
    ...(path ? { path } : {}),
    ...(adjust.length > 0 ? { adjust } : {}),
    ...(fillHex !== undefined ? { fillHex } : {}),
    ...paint,
    ...(fillPicture
      ? { picture: fillPicture, ...(fillType === FILL_TEXTURE ? { tiled: true } : {}) }
      : {}),
    ...(text ? { text } : {}),
    ...(textPath ? { textPath } : {}),
  };
}

/** How a picture's shape says it is shown: the part its frame has, and the colours it is in. */
function shownAs(props: ReadonlyMap<number, number>): Pick<DocPicture, 'crop' | 'tints'> {
  const stated = (id: number): number | undefined => props.get(id);
  const crop = pictureCrop(stated);
  const tints = pictureTints(stated);
  return { ...(crop ? { crop } : {}), ...(Object.keys(tints).length > 0 ? { tints } : {}) };
}

// A text box's words: the story its lTxid names (the story in its high word,
// counted from 1, and its place in a chain of linked boxes in its low word —
// the first box holds the words, the others take what overruns it), set in by
// the FOPT's insets, anchored and turned as it says.
function textBoxText(s: ArtShape, txid: number, ctx: ShapeContext): DocShapeText | undefined {
  const index = (txid >>> 16) - 1;
  const seq = txid & 0xffff;
  const header = s.drawing === 1;
  const paragraphs = seq === 0 ? ctx.story(header, index) : [];
  if (!paragraphs || index < 0) return undefined;
  const props = s.props;
  const chained = ctx.chained.has(`${s.drawing}:${txid >>> 16}`);
  return {
    paragraphs,
    insetsEmu: {
      left: props.get(OPT_TEXT_LEFT) ?? TEXT_INSET_SIDE_EMU,
      top: props.get(OPT_TEXT_TOP) ?? TEXT_INSET_EDGE_EMU,
      right: props.get(OPT_TEXT_RIGHT) ?? TEXT_INSET_SIDE_EMU,
      bottom: props.get(OPT_TEXT_BOTTOM) ?? TEXT_INSET_EDGE_EMU,
    },
    anchor: props.get(OPT_ANCHOR_TEXT) ?? 0,
    flow: props.get(OPT_TEXT_FLOW) ?? 0,
    noWrap: props.get(OPT_WRAP_TEXT) === WRAP_TEXT_NONE,
    ...(chained || seq > 0 ? { chain: { story: index, header, seq } } : {}),
  };
}

// Walk the pieces character by character: attach each character's CHPX (by FC),
// split paragraphs at the CR mark (attaching each paragraph's PAPX, also by FC),
// clean the in-paragraph control characters, and coalesce same-formatting runs.
// `sectionEnds` maps the CP past each section mark of the main document to the
// index of the section the mark closes. With `styles`, a paragraph's properties
// are its style's with its PAPX over them, and a run's are its paragraph style's
// with its character style's and its CHPX over them. A list item's list level
// (from `listTables`) lays its paragraph sprms between the two.
function buildParagraphs(
  wd: Uint8Array,
  pieces: ReadonlyArray<Piece>,
  chpx: ReadonlyArray<BteRun<DocCharProps>>,
  papx: ReadonlyArray<BteRun<DocParaProps>>,
  cpStart: number,
  cpEnd: number,
  picture: PictureSource,
  sectionEnds: ReadonlyMap<number, number> = new Map(),
  styles?: DocStyles,
  fonts: ReadonlyArray<string> = [],
  floats: ReadonlyMap<number, DocAnchored> = new Map(),
  listTables?: DocListTables,
  noteRefs: ReadonlyMap<number, DocNoteRef> = new Map(),
  special: 'note' | 'separator' | undefined = undefined,
): Array<DocParagraph> {
  const end = Math.min(cpEnd, cpStart + MAX_TEXT);
  const paragraphs: Array<DocParagraph> = [];
  // The paragraph's runs so far, each beside the CHPX it was read from: what
  // they look like depends on the paragraph's style, known only at its end.
  let runs: Array<DocRun> = [];
  let chpxOf: Array<BteRun<DocCharProps> | undefined> = [];
  let cur = '';
  let curChpx: BteRun<DocCharProps> | undefined;
  let lastFc = 0;
  // Field nesting: a field is `0x13 code 0x14 result 0x15`; nothing inside a
  // code shows, the cached result does. codeDepth counts fields currently inside
  // their code portion (which may nest), so any text there is suppressed. The
  // code of a field opened in view is read for its keyword (`instr`), and only
  // its start: the first word is all that is asked of it.
  let fieldDepth = 0;
  let codeDepth = 0;
  let instr = '';
  // Where the first letter of that code stands: a page field prints its number
  // in the formatting of it (see `pageFieldCode`).
  let codeFc: number | undefined;
  // Whether each field open at this point was deleted, the outermost first.
  const fieldGone: Array<boolean> = [];
  // Whether a tracked change deleted the character at an FC. One CHPX covers
  // many characters: the last one found is asked first.
  let near: BteRun<DocCharProps> | undefined;
  const deletedAt = (fc: number): boolean => {
    if (!near || fc < near.fcStart || fc >= near.fcEnd) near = lookupRun(chpx, fc);
    return near?.props.deleted === true;
  };
  // The page field whose result is being read: its code, how deep it is, and
  // the paragraph and run its result starts at.
  let page:
    | {
        code: PageFieldCode;
        depth: number;
        paragraph: number;
        at: number;
        sep?: BteRun<DocCharProps>;
      }
    | undefined;
  // The SHAPE field whose result is being read, by its depth, and whether its
  // drawing has been read: Word's .doc form of a shape set in line with the
  // text. Word for Mac saves an inline wps:wsp as a field `SHAPE  \* MERGEFORMAT`
  // whose result is the shape's 0x08 anchor (an FSPA at the character and the
  // line, wrapped "none") and then a 0x01 picture: an empty picture frame of
  // the shape's spid and size, standing in for it. Word lays the shape out in
  // line, its height on its line, as it does the .docx's.
  let shapeField: { depth: number; drawn: boolean } | undefined;

  const push = (run: DocRun, from: BteRun<DocCharProps> | undefined): void => {
    runs.push(run);
    chpxOf.push(from);
  };
  const flushRun = (): void => {
    if (cur.length > 0) {
      push({ text: cur, props: curChpx?.props ?? {} }, curChpx);
      cur = '';
    }
  };
  // A run's properties over what its paragraph's style gives it: its character
  // style's (sprmCIstd), then its own CHPX.
  const runProps = (from: BteRun<DocCharProps> | undefined, base: DocCharProps): DocCharProps => {
    if (!from?.grpprl) return base;
    const cistd = charStyleOf(from.grpprl);
    const under = cistd !== undefined && styles ? styles.character(cistd, base) : base;
    return { ...under, ...decodeChpxGrpprl(from.grpprl, under, fonts) };
  };
  const endParagraph = (fc: number, cellMark: boolean, sectionEnd?: number): void => {
    flushRun();
    const pap = lookupRun(papx, fc);
    const style = styles?.paragraph(pap?.istd ?? 0);
    // What the style gives a run; in a file with no style sheet, the defaults.
    const chars = style?.chars ?? DEFAULT_CHARS;
    // Each run read over the style, and runs of text that come out alike as one.
    const settled: Array<DocRun> = [];
    runs.forEach((run, i) => {
      const own = runProps(chpxOf[i], chars);
      // A drawing takes nothing of its character's but whether it is hidden, unless
      // it stands in the line: its run's size and height over the baseline set that.
      const props =
        !run.picture?.float && !run.shape?.float
          ? own
          : { ...run.props, ...(own.hidden === true ? { hidden: true } : {}) };
      // A symbol character stands in the text as `(`: it is the character its
      // font draws at its code, as a docx `w:sym` is (see `symbolFontChar`),
      // and a run of its own, in that font where it is an ordinary one, or
      // where it is a glyph of the symbol face alone (its missing glyph).
      const sym = props.symbol;
      if (sym !== undefined && plainText(run)) {
        const char = symbolFontChar(sym.font, sym.code);
        const face =
          sym.font !== undefined && (!isSymbolFace(sym.font) || symbolOwnGlyph(char))
            ? sym.font
            : undefined;
        settled.push({
          ...run,
          text: run.text.replaceAll('(', char),
          symbolsRead: true,
          ...([...char].length === 1
            ? { writtenAs: run.text.replaceAll('(', String.fromCodePoint(sym.code)) }
            : {}),
          ...(face === undefined && sym.font !== undefined ? { symbolFont: sym.font } : {}),
          props: face
            ? { ...props, fontAscii: face, fontOther: face, fontEastAsia: face, fontBi: face }
            : props,
        });
        return;
      }
      const prev = settled[settled.length - 1];
      if (prev && plainText(prev) && plainText(run) && sameProps(prev.props, props)) {
        settled[settled.length - 1] = { text: prev.text + run.text, props: prev.props };
      } else settled.push({ ...run, props });
    });
    const markChpx = lookupRun(chpx, fc);
    const mark = runProps(markChpx, chars);
    // A list item takes its level's indents (and stops) over its style's, and
    // its own over the level's, as Word sets them: F10's items state no indent
    // of their own and stand where their levels put them, the number at 0 and
    // the text hanging at 567 twips, the second level's a level further in.
    const ilfo = pap?.props.listIlfo ?? style?.para.listIlfo ?? 0;
    const ilvl = pap?.props.listIlvl ?? style?.para.listIlvl ?? 0;
    const lvl = ilfo > 0 ? listLevel(listTables, ilfo, ilvl)?.lvl : undefined;
    const lvlPara = lvl?.grpprlPapx ? decodePapxGrpprl(lvl.grpprlPapx) : {};
    const lvlTabs = tabsOver(lvl?.grpprlPapx, style?.para.tabs).tabs ?? style?.para.tabs;
    // The PAPX's tab sprms delete and add over its style's stops: read over
    // none, a paragraph that adds one stop would lose every stop its style
    // gives it.
    const props: DocParaProps = {
      ...style?.para,
      ...lvlPara,
      ...(lvlTabs ? { tabs: lvlTabs } : {}),
      ...pap?.props,
      ...tabsOver(pap?.grpprl, lvlTabs),
      // A paragraph in a built-in heading style stands at the style's level
      // (§2.6.2: its sprmPOutLvl "MUST be ignored"). Word reads a Heading 2
      // paragraph whose own level says body text as level 2, and saving it as
      // .doc drops that level.
      ...(style?.fixedOutlineLevel !== undefined ? { outlineLevel: style.fixedOutlineLevel } : {}),
    };
    paragraphs.push({
      runs: settled,
      props,
      ...(style ? { istd: style.istd } : {}),
      ...(cellMark ? { cellMark: true } : {}),
      ...(sectionEnd !== undefined ? { sectionEnd } : {}),
      mark,
      ...(lvl?.grpprlChpx
        ? {
            markerProps: {
              ...mark,
              // Whether the number is hidden is its level's to say, not the
              // mark's (as of a .docx's, see `applyNumbering`).
              hidden: false,
              webHidden: false,
              specVanish: false,
              ...decodeChpxGrpprl(lvl.grpprlChpx, mark, fonts),
            },
          }
        : {}),
    });
    runs = [];
    chpxOf = [];
  };

  // The FC of a CP of this story, and the code of the character there.
  let nearPiece: Piece | undefined;
  const at = (cp: number): { fc: number; code: number } | undefined => {
    if (cp >= end) return undefined;
    if (!nearPiece || cp < nearPiece.cpStart || cp >= nearPiece.cpEnd) {
      nearPiece = pieces.find((p) => cp >= p.cpStart && cp < p.cpEnd);
    }
    if (!nearPiece) return undefined;
    const k = cp - nearPiece.cpStart;
    const fc = nearPiece.fc + k * (nearPiece.compressed ? 1 : 2);
    if (nearPiece.units) return { fc, code: nearPiece.units[k] ?? -1 };
    return { fc, code: nearPiece.compressed ? byteCode(wd, fc) : unitCode(wd, fc) };
  };
  // The CP past the rows a tracked change deleted from a CP on (see `tableRows`
  // of the reader, which leaves them out), and whether a paragraph in a table
  // stands there; undefined at the story's end.
  const pastDeletedRows = (from: number): { cp: number; inTable: boolean } | undefined => {
    let cp = from;
    let marks = 0;
    let live = 0;
    for (let i = from; ; i++) {
      const char = at(i);
      const props = char && lookupRun(papx, char.fc)?.props;
      if (!char || props?.inTable !== true) {
        if (live > 0) return { cp, inTable: true }; // a row with no TTP
        return char ? { cp: i, inTable: false } : undefined;
      }
      if (char.code !== CR && char.code !== CELL_MARK) continue;
      const gone = deletedAt(char.fc);
      if (!props.rowEnd) {
        marks++;
        if (!gone) live++;
      } else if (gone || (marks > 0 && live === 0)) {
        cp = i + 1;
        marks = 0;
        live = 0;
      } else return { cp, inTable: true };
    }
  };
  // A paragraph's end that a tracked change deleted ends none: the text runs on
  // into the next paragraph, whose properties are the joined one's, past a table
  // that was deleted whole. (Word's rules, measured on a .docx: they are those of
  // `joinedAtDeletedMarks`.) Before a table, after one, or at the story's end
  // there is nothing to join: what text is left stays a paragraph, and an empty
  // one is gone but where one is needed. `skipTo` is where the text goes on.
  let skipTo = 0;
  const isJoined = (fc: number, cp: number, cellMark: boolean): boolean => {
    const empty = cur.length === 0 && runs.length === 0;
    const prev = paragraphs[paragraphs.length - 1];
    if (cellMark) {
      // The mark at a cell's end stays: the paragraph before it is the last.
      if (!empty || !prev?.props.inTable || prev.cellMark || prev.props.rowEnd) return false;
      paragraphs[paragraphs.length - 1] = { ...prev, cellMark: true };
      return true;
    }
    if (lookupRun(papx, fc)?.props.inTable) {
      const after = at(cp + 1);
      return after !== undefined && lookupRun(papx, after.fc)?.props.inTable === true;
    }
    const next = pastDeletedRows(cp + 1);
    if (next?.inTable === false) {
      skipTo = next.cp;
      return true;
    }
    return empty && (next !== undefined || (prev !== undefined && !prev.props.inTable));
  };

  for (const piece of pieces) {
    if (piece.cpStart >= end) break;
    if (piece.cpEnd <= cpStart) continue; // the piece is entirely before the window
    const step = piece.compressed ? 1 : 2;
    const kStart = Math.max(0, cpStart - piece.cpStart);
    const kEnd = Math.min(piece.cpEnd - piece.cpStart, end - piece.cpStart);
    for (let k = kStart; k < kEnd; k++) {
      if (piece.cpStart + k < skipTo) continue;
      const fc = piece.fc + k * step;
      lastFc = fc;
      const code = piece.units
        ? (piece.units[k] ?? -1)
        : piece.compressed
          ? byteCode(wd, fc)
          : unitCode(wd, fc);
      if (code < 0) continue;
      // What a tracked change deleted is left out, as a .docx's `w:del` is, and
      // what one inserted is text like any other: read as live, 53446.doc's
      // table set "13,444", deleted, before the "30,000" that replaced it, and
      // printed "13,44430,000". It is the text and all that stands in it, a
      // picture, a note's reference, a field. A field's marks go together, by
      // its first: one left open would hide what follows.
      let gone = deletedAt(fc);
      if (code === FIELD_BEGIN) fieldGone.push(gone);
      else if (code === FIELD_SEPARATOR) gone = fieldGone.at(-1) ?? false;
      else if (code === FIELD_END) gone = fieldGone.pop() ?? false;
      // A CR ends a paragraph; a cell mark (0x07) ends a table cell (and, on the
      // TTP, a row); a section mark ends the section's last paragraph — all three
      // terminate the current paragraph. Word's PAPX runs end at a section mark,
      // after text or alone in a paragraph, and never at a page break.
      const sectionEnd = code === PAGE_BREAK ? sectionEnds.get(piece.cpStart + k + 1) : undefined;
      if (code === CR || code === CELL_MARK || sectionEnd !== undefined) {
        if (!gone || !isJoined(fc, piece.cpStart + k, code === CELL_MARK)) {
          endParagraph(fc, code === CELL_MARK, gone ? undefined : sectionEnd);
        }
        continue;
      }
      if (gone) continue;
      // Field delimiters: enter the code, reach the separator (the result
      // follows), or end the field. The markers themselves are dropped.
      if (code === FIELD_BEGIN) {
        if (codeDepth === 0) {
          instr = '';
          codeFc = undefined;
        }
        fieldDepth++;
        codeDepth++;
        continue;
      }
      if (code === FIELD_SEPARATOR) {
        const ended = codeDepth > 0;
        if (ended) codeDepth--;
        // A page field prints the number of the page it is set on or a count
        // of pages, which the layout knows and Word's cache does
        // not: kept as the cached result, 53446.doc's footer read "Page 9" on
        // all twelve pages. Its result becomes one run that says which field it
        // is, the way the docx reader gives it.
        if (ended && codeDepth === 0 && isShapeField(instr)) {
          shapeField = { depth: fieldDepth, drawn: false };
        }
        const field = ended && codeDepth === 0 && !page ? pageFieldCode(instr) : undefined;
        if (field) {
          flushRun();
          const sep = lookupRun(chpx, codeFc ?? fc);
          page = {
            code: field,
            depth: fieldDepth,
            paragraph: paragraphs.length,
            at: runs.length,
            ...(sep ? { sep } : {}),
          };
        }
        continue;
      }
      if (code === FIELD_END) {
        // A page field's result that runs on past its paragraph stays as it was.
        if (page?.depth === fieldDepth) {
          if (page.paragraph === paragraphs.length) {
            flushRun();
            const result = runs.splice(page.at);
            const stored = chpxOf.splice(page.at)[0];
            const { field, switches, keepsResultFormat } = page.code;
            const from = keepsResultFormat ? (stored ?? page.sep) : page.sep;
            const text = result.map((r) => r.text).join('');
            push(
              {
                text,
                props: from?.props ?? {},
                field,
                ...(switches !== undefined ? { fieldSwitches: switches } : {}),
              },
              from,
            );
          }
          page = undefined;
        }
        if (shapeField?.depth === fieldDepth) shapeField = undefined;
        if (fieldDepth > 0) fieldDepth--;
        if (codeDepth > fieldDepth) codeDepth = fieldDepth; // a field with no separator
        continue;
      }
      if (codeDepth > 0) {
        // Inside a field's code — suppress everything, and read the start of
        // the code of a field opened in view.
        if (codeDepth === 1 && instr.length < MAX_FIELD_INSTR) {
          instr += String.fromCharCode(code);
          if (codeFc === undefined && code > 0x20) codeFc = fc;
        }
        continue;
      }
      // A note's reference is a run of its own, as a .docx one is: an
      // automatically numbered one prints its number, which the layout gives
      // it, and has no text; one with a mark of its own is the mark.
      const ref = noteRefs.get(piece.cpStart + k);
      if (ref) {
        flushRun();
        const from = lookupRun(chpx, fc);
        const custom = ref.custom && code !== NOTE_MARK;
        push(
          {
            text: custom && code >= 0x20 ? String.fromCharCode(code) : '',
            props: from?.props ?? {},
            ...(ref.kind === 'footnote' ? { footnoteRef: ref.id } : { endnoteRef: ref.id }),
            ...(custom ? { customMark: true as const } : {}),
          },
          from,
        );
        continue;
      }
      // In a note, its 0x02 is where its number stands.
      if (special === 'note' && code === NOTE_MARK) {
        flushRun();
        const from = lookupRun(chpx, fc);
        push({ text: '', props: from?.props ?? {}, noteNumber: true }, from);
        continue;
      }
      const noteSeparator = special === 'separator' ? NOTE_SEPARATORS.get(code) : undefined;
      if (noteSeparator) {
        flushRun();
        const from = lookupRun(chpx, fc);
        push({ text: '', props: from?.props ?? {}, noteSeparator }, from);
        continue;
      }
      // A picture occupies a special 0x01 character whose CHPX points (via
      // sprmCPicLocation) at a PICF in the Data stream.
      if (code === PIC_CHAR) {
        // The picture frame standing in for a SHAPE field's drawing is no
        // picture: read, it was an empty one, counted among those not read.
        if (shapeField?.drawn) continue;
        const props = lookup(chpx, fc) ?? {};
        const pic =
          props.fSpec && props.picOffset !== undefined ? picture(props.picOffset) : undefined;
        if (pic) {
          flushRun();
          push({ text: '', props: {}, ...pic }, lookupRun(chpx, fc));
        }
        continue; // the 0x01 placeholder itself is not text
      }
      // A drawn object is anchored at a 0x08 character, and its FSPA at the
      // same CP says where it stands. A floating picture or shape becomes a run
      // of its own there, and one in a SHAPE field's result stands in line; the
      // character itself is not text, and an object that is not read is left
      // out (and counted among the drawings not read).
      if (code === DRAWN_OBJECT) {
        const drawn = floats.get(piece.cpStart + k);
        if (drawn) {
          flushRun();
          push(
            { text: '', props: {}, ...(shapeField ? inLine(drawn) : drawn) },
            lookupRun(chpx, fc),
          );
          if (shapeField) shapeField.drawn = true;
        }
        continue;
      }
      // A manual page or column break stands where it is in the paragraph: what
      // comes before it ends its line there, what comes after starts the next
      // page or column. Dropped with the other control characters, a page break
      // printed "Latin", the break and "Second" as "LatinSecond" on one page. It
      // is a run of its own, the way the docx reader cuts a run at a `w:br`.
      if (code === PAGE_BREAK || code === COLUMN_BREAK) {
        flushRun();
        const from = lookupRun(chpx, fc);
        const props = from?.props ?? {};
        push(
          code === PAGE_BREAK
            ? { text: '', props, pageBreak: true }
            : { text: '\n', props, columnBreak: true },
          from,
        );
        continue;
      }
      // §17.3.3.29 — a U+00AD typed in the text is not the optional hyphen
      // 0x1F is, though it reads as the same character: Word draws it and
      // never breaks at it, in a .doc as in a .docx (our probe shydoc1, 17.12,
      // Word's own .doc of one). A run of its own, marked as the .docx reader
      // marks it.
      if (code === SOFT_HYPHEN_CODE) {
        flushRun();
        const from = lookupRun(chpx, fc);
        push({ text: '\u00AD', props: from?.props ?? {}, literalSoftHyphen: true }, from);
        continue;
      }
      // A line break ends its line and goes on in the paragraph, as `\n` does in a
      // docx run: read as a space, "Latin", a break and "Second" set one line.
      // A tab is a tab, as `\t` is in a docx run: read as a space, the text
      // after it fell wherever the space before it ended, not on a stop.
      // An optional hyphen is the U+00AD a docx `w:softHyphen` is read as, and a
      // non-breaking hyphen the U+2011 of its `w:noBreakHyphen`: dropped with
      // the other control characters, "Donau" 0x1F "dampf" set as one word Word
      // breaks with a hyphen, and "Donau" 0x1E "dampf" lost its hyphen.
      const ch =
        code === LINE_BREAK
          ? '\n'
          : code === TAB
            ? '\t'
            : code === OPTIONAL_HYPHEN
              ? '\u00AD'
              : code === NON_BREAKING_HYPHEN
                ? '\u2011'
                : code < 0x20
                  ? ''
                  : String.fromCharCode(code);
      if (ch.length === 0) continue; // drop the other control characters
      const from = lookupRun(chpx, fc);
      if (cur.length === 0) curChpx = from;
      else if (from !== curChpx) {
        flushRun();
        curChpx = from;
      }
      cur += ch;
    }
  }
  // Flush a final paragraph only when text didn't end on a terminator — otherwise
  // the trailing mark would add a spurious empty paragraph (and a phantom row in a
  // table that ends, as it must, on the TTP).
  if (cur.length > 0 || runs.length > 0) endParagraph(lastFc, false);
  return paragraphs;
}

// Binary search the FC-sorted runs for the one covering `fc`.
function lookup<TProps>(runs: ReadonlyArray<BteRun<TProps>>, fc: number): TProps | undefined {
  return lookupRun(runs, fc)?.props;
}

function lookupRun<TProps>(
  runs: ReadonlyArray<BteRun<TProps>>,
  fc: number,
): BteRun<TProps> | undefined {
  let lo = 0;
  let hi = runs.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const r = runs[mid]!;
    if (fc < r.fcStart) hi = mid - 1;
    else if (fc >= r.fcEnd) lo = mid + 1;
    else return r;
  }
  return undefined;
}

// A run of nothing but text, which may join the one beside it.
function plainText(run: DocRun): boolean {
  return (
    !run.picture &&
    !run.shape &&
    !run.pageBreak &&
    !run.columnBreak &&
    !run.field &&
    run.footnoteRef === undefined &&
    run.endnoteRef === undefined &&
    !run.noteNumber &&
    !run.noteSeparator &&
    run.symbolsRead !== true &&
    run.literalSoftHyphen !== true
  );
}

function isShapeField(code: string): boolean {
  return /^\s*([A-Za-z]+)/.exec(code)?.[1]?.toUpperCase() === 'SHAPE';
}

// A drawn object as one set in line with the text: the same drawing, floating
// nowhere.
function inLine(drawn: DocAnchored): DocAnchored {
  if ('picture' in drawn) {
    const { float: _float, ...picture } = drawn.picture;
    return { picture };
  }
  const { float: _float, ...shape } = drawn.shape;
  return { shape };
}

function sameProps(a: DocCharProps, b: DocCharProps): boolean {
  return (
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underlineKul === b.underlineKul &&
    a.sizeHalfPts === b.sizeHalfPts &&
    a.boldBi === b.boldBi &&
    a.italicBi === b.italicBi &&
    a.sizeBiHalfPts === b.sizeBiHalfPts &&
    a.fontAscii === b.fontAscii &&
    a.fontEastAsia === b.fontEastAsia &&
    a.fontOther === b.fontOther &&
    a.fontBi === b.fontBi &&
    a.rtl === b.rtl &&
    a.complexScript === b.complexScript &&
    a.lid === b.lid &&
    a.lidEastAsia === b.lidEastAsia &&
    a.lidBi === b.lidBi &&
    a.color === b.color &&
    a.highlight === b.highlight &&
    a.shading === b.shading &&
    a.strike === b.strike &&
    a.caps === b.caps &&
    a.smallCaps === b.smallCaps &&
    (a.hidden ?? false) === (b.hidden ?? false) &&
    (a.webHidden ?? false) === (b.webHidden ?? false) &&
    (a.specVanish ?? false) === (b.specVanish ?? false) &&
    a.vertAlign === b.vertAlign &&
    // sprmCHpsPos 0 raises nothing: as no raise, it parts no runs.
    (a.raiseHalfPts ?? 0) === (b.raiseHalfPts ?? 0) &&
    a.spacingTwips === b.spacingTwips &&
    a.charScale === b.charScale &&
    a.kernHalfPts === b.kernHalfPts
  );
}

// Windows-1252 high range (0x80–0x9F); the rest of 0x00–0xFF maps to U+0000–00FF.
const CP1252_HIGH = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152,
  0x8d, 0x17d, 0x8f, 0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122,
  0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
];

function byteCode(d: Uint8Array, fc: number): number {
  const b = d[fc];
  if (b === undefined) return -1;
  return b >= 0x80 && b <= 0x9f ? CP1252_HIGH[b - 0x80]! : b;
}

function unitCode(d: Uint8Array, fc: number): number {
  if (fc + 1 >= d.length) return -1;
  return d[fc]! | (d[fc + 1]! << 8);
}

function u16(d: Uint8Array, off: number): number {
  return (d[off] ?? 0) | ((d[off + 1] ?? 0) << 8);
}
function i16(d: Uint8Array, off: number): number {
  const v = u16(d, off);
  return v >= 0x8000 ? v - 0x10000 : v;
}
function u32(d: Uint8Array, off: number): number {
  return (
    ((d[off] ?? 0) |
      ((d[off + 1] ?? 0) << 8) |
      ((d[off + 2] ?? 0) << 16) |
      ((d[off + 3] ?? 0) << 24)) >>>
    0
  );
}
function i32(d: Uint8Array, off: number): number {
  return u32(d, off) | 0;
}
