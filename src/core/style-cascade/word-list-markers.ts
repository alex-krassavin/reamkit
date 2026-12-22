// A list's number and bullet, set as Word sets them.

import type { Run, RunProperties } from '@/core/document-model';
import type { Pt } from '@/core/ir';
import { bidiClass } from '@/core/bidi';

/** A Latin letter: of a number's roman numerals or alphabet, or a bullet's "o". */
const LATIN_LETTER = /\p{Script=Latin}/u;

/** A zero-width joiner or non-joiner. */
const JOINERS = /[\u200c\u200d]/u;

/** Whether a code is a symbol face's (§17.3.3.30): a private-use one, F000 to F0FF. */
const isSymbolCode = (cp: number): boolean => cp >= 0xf000 && cp <= 0xf0ff;

/** Whether a character is a right-to-left letter: Hebrew's, Arabic's. */
const isRtlLetter = (c: string): boolean => {
  const cls = bidiClass(c.codePointAt(0)!);
  return cls === 'R' || cls === 'AL';
};

/**
 * How a piece of a marker is set: as a run marked right to left; as a run
 * marked complex script; as a number or a Latin letter of one; as a sign or a
 * Latin letter of a number its level writes in Arabic or Hebrew letters; as a
 * bullet of a symbol face or a Latin letter; as another bullet.
 */
type PieceKind = 'rtl' | 'complex' | 'number' | 'beside' | 'latinBullet' | 'bullet';

/**
 * A paragraph's runs with its list marker set as Word for Mac sets it (our
 * probes lnb1 to lnb3, 20.12).
 *
 * A bullet is bold and italic as its level's own `w:rPr` states, and not as
 * the paragraph mark's, which never reaches it (see `Run.listMarkerForm`);
 * but for a right-to-left paragraph's bullet set as a run marked right to
 * left, a "•", which is bold and leaning as `w:bCs` and `w:iCs` say of the
 * paragraph's style, its mark and its level, as a number is: Word sets it in
 * Arial Bold, leaning, under a style or a mark that states both, upright and
 * regular where the level or the mark turns them off (our probes lv1, lv2).
 *
 * In a right-to-left paragraph (`bidi`), the marker is a run marked right to
 * left of its own: set by its complex-script properties, bold, italic and at
 * the size `w:bCs`, `w:iCs` and `w:szCs` give, and drawn right to left at the
 * line's start, "1." as ".1" before a Latin label, its European digits in the
 * ascii face (see `withWordRtlNumbers`) and the rest in the complex-script
 * face. Word sets "1." under a mark of 7 pt and `w:szCs` 20, bold and italic
 * by `w:b` and `w:i` alone, regular at 20 pt, the "1" in the mark's Courier New
 * and the "." in its Arial; a "•" in Arial at 20 pt. A Latin letter of it, of a
 * roman numeral or an alphabet's number, and a bullet in a symbol face or of a
 * Latin letter keep the Latin side: "A." is an "A" in Courier New bold italic
 * at 7 pt and a "." in Arial at 20; Symbol's bullet and Courier New's "o" stand
 * at 7 pt.
 *
 * In a left-to-right paragraph, the number is set left to right in the ascii
 * face, its bold and italic by the complex-script properties where the level
 * is marked right to left or complex script, its size where the paragraph
 * mark is, and by the Latin ones otherwise: "1." under a mark marked `w:rtl`
 * bold italic at 20 pt, under a level marked so regular at 7. An Arabic or
 * Hebrew letter of it is set by the complex-script properties, as a run marked
 * right to left. A bullet
 * in a symbol face or of a Latin letter stands at the Latin size, another at
 * the mark's: under a mark marked `w:rtl`, Symbol's at 7 and a "•" in Verdana
 * at 20.
 *
 * Word sets a number by the script whose letters its level writes (see
 * `Run.listMarkerLetters`), whatever letters its text shows. The digits, signs
 * and Latin letters of an Arabic or Hebrew level's number are regular at the
 * Latin size: "أ." is an "أ" in Arial at 20 and a "." in Courier New at 7,
 * "3.س." a "3." and a "." so, under any mark, where "3.س.45" of a decimal
 * level is bold italic at 20 under a mark marked `w:rtl`, its "س" alone set
 * apart; in a right-to-left paragraph a Latin "x" of it is regular at 7. A
 * Thai or Hindi level's number in a left-to-right paragraph is a run marked
 * complex script whole: "3.ค." in the complex-script face, regular at 20 (our
 * probes lvq1 and lvq2, 21.12, and opn, 22.12). Its digits' face in a right-to-left paragraph is
 * `withWordRtlNumbers`'.
 *
 * A run's properties are read as resolved: the reader's. Set once, a marker is
 * given back as it is.
 *
 * @param runs The paragraph's runs, in order.
 * @param bidi Whether the paragraph is right to left.
 * @returns The runs, the marker so set; `runs` itself where nothing changes.
 */
export function withWordListMarkers(runs: ReadonlyArray<Run>, bidi: boolean): ReadonlyArray<Run> {
  let out: Array<Run> | undefined;
  runs.forEach((run, r) => {
    const pieces = run.listMarker === true ? markerPieces(run, bidi) : undefined;
    if (pieces !== undefined) out ??= runs.slice(0, r);
    out?.push(...(pieces ?? [run]));
  });
  return out ?? runs;
}

/**
 * A marker's run as Word sets it, cut where its Latin letters start and end in
 * a right-to-left paragraph; `undefined` where it stays as it is.
 *
 * @param run  The marker's run.
 * @param bidi Whether its paragraph is right to left.
 * @returns Its pieces, in order.
 */
function markerPieces(run: Run, bidi: boolean): Array<Run> | undefined {
  // A bullet's bold and italic, its level's alone: set once, the form is
  // dropped, and the run set so is given back as it is; so is the marker's
  // Latin form, once its pieces are cut.
  const { listMarkerForm: own, ...unformed } = run;
  const { listMarkerLatin: latin, ...cut } = unformed;
  const base: RunProperties =
    own === undefined
      ? run.properties
      : sameForm(run.properties, own)
        ? run.properties
        : {
            ...run.properties,
            bold: own.bold === true,
            italic: own.italic === true,
            boldCs: own.boldCs === true,
            italicCs: own.italicCs === true,
          };
  if (run.text.replaceAll('\t', '') === '' || run.inlineImage !== undefined) {
    return own === undefined ? undefined : [{ ...cut, properties: base }];
  }
  const code = run.listMarkerCode;
  const chars = [...run.text];
  // A bullet keeps the Latin side whole, by its code.
  const latinBullet =
    code !== undefined &&
    [...code].some((c) => isSymbolCode(c.codePointAt(0)!) || LATIN_LETTER.test(c));
  // The script its level writes: an Arabic or a Hebrew level's number sets
  // what is no letter of that script apart, a Thai or Hindi one's is complex
  // whole.
  const letters = run.listMarkerLetters;
  const apart: PieceKind = letters === 'arabic' || letters === 'hebrew' ? 'beside' : 'number';
  const kinds: Array<PieceKind> = chars.map((c): PieceKind => {
    if (code !== undefined) return latinBullet ? 'latinBullet' : bidi ? 'rtl' : 'bullet';
    if (bidi) return LATIN_LETTER.test(c) ? apart : 'rtl';
    if (letters === 'thai' || letters === 'devanagari') return 'complex';
    return isRtlLetter(c) ? 'rtl' : apart;
  });
  // A joiner or non-joiner goes with the letter before it.
  chars.forEach((c, k) => {
    if (k > 0 && JOINERS.test(c)) kinds[k] = kinds[k - 1]!;
  });
  // The Latin and the complex-script properties: where the cascade set the
  // marker by the complex-script ones, the Latin ones are kept beside them.
  const latinCut = { bold: latin?.bold ?? base.bold, italic: latin?.italic ?? base.italic };
  const latinSize = latin?.fontSizePt ?? base.fontSizePt;
  const csCut = { bold: base.boldCs === true, italic: base.italicCs === true };
  const csSize = base.fontSizeCsPt ?? base.fontSizePt;
  const bulletCut = { bold: base.bold, italic: base.italic };
  const cascadeCut = {
    boldCs: run.properties.boldCs === true,
    italicCs: run.properties.italicCs === true,
  };
  const csCascade: RunProperties =
    (base.boldCs === true) === cascadeCut.boldCs && (base.italicCs === true) === cascadeCut.italicCs
      ? base
      : { ...base, ...cascadeCut };
  const set = (kind: PieceKind): RunProperties => {
    switch (kind) {
      case 'rtl':
        // A right-to-left paragraph's bullet set so is bold and leaning as the
        // cascade's complex-script properties say: the style's, the mark's and
        // the level's, as a number is.
        return rightToLeft(code === undefined ? base : csCascade);
      case 'complex':
        return complexScript(base);
      case 'number':
        return formed(
          base,
          latin?.level === true ? csCut : latinCut,
          latin?.mark === true ? csSize : latinSize,
        );
      case 'beside':
        return formed(base, csCut, latinSize);
      case 'latinBullet':
        return formed(base, bulletCut, latinSize);
      case 'bullet':
        return formed(base, bulletCut, latin?.mark === true ? csSize : latinSize);
    }
  };
  const pieces: Array<Run> = [];
  let start = 0;
  for (let k = 1; k <= chars.length; k++) {
    if (k < chars.length && kinds[k] === kinds[start]) continue;
    pieces.push({ ...cut, text: chars.slice(start, k).join(''), properties: set(kinds[start]!) });
    start = k;
  }
  const same =
    own === undefined &&
    latin === undefined &&
    pieces.length === 1 &&
    pieces[0]!.properties === run.properties &&
    pieces[0]!.text === run.text;
  return same ? undefined : pieces;
}

/** Whether a run is already bold and italic as a bullet's form says. */
function sameForm(p: RunProperties, own: NonNullable<Run['listMarkerForm']>): boolean {
  return (
    (p.bold === true) === (own.bold === true) &&
    (p.italic === true) === (own.italic === true) &&
    (p.boldCs === true) === (own.boldCs === true) &&
    (p.italicCs === true) === (own.italicCs === true)
  );
}

/**
 * A marker's properties set as a run marked right to left: bold, italic and
 * at the size its complex-script properties give (see
 * `withComplexScriptForm`). Set so, they are given back as they are.
 */
function rightToLeft(p: RunProperties): RunProperties {
  const bold = p.boldCs === true;
  const italic = p.italicCs === true;
  const size = p.fontSizeCsPt ?? p.fontSizePt;
  if (p.rtl === true && p.bold === bold && p.italic === italic && p.fontSizePt === size) return p;
  const { fontSizeDefault: _default, ...stated } = p;
  return {
    ...(size === p.fontSizePt ? p : stated),
    rtl: true,
    bold,
    italic,
    ...(size !== undefined ? { fontSizePt: size } : {}),
  };
}

/**
 * A marker's properties set as a run marked complex script and not right to
 * left: bold, italic and at the size its complex-script properties give, its
 * every character in the complex-script face. Set so, they are given back as
 * they are.
 */
function complexScript(p: RunProperties): RunProperties {
  const bold = p.boldCs === true;
  const italic = p.italicCs === true;
  const size = p.fontSizeCsPt ?? p.fontSizePt;
  if (
    p.complexScript === true &&
    p.rtl !== true &&
    p.bold === bold &&
    p.italic === italic &&
    p.fontSizePt === size
  ) {
    return p;
  }
  const { fontSizeDefault: _default, ...stated } = p;
  return {
    ...(size === p.fontSizePt ? p : stated),
    rtl: false,
    complexScript: true,
    bold,
    italic,
    ...(size !== undefined ? { fontSizePt: size } : {}),
  };
}

/**
 * A marker's properties set as a run marked neither right to left nor complex
 * script, its Latin letters and digits in the ascii face, bold, italic and at
 * the size given; given back as they are where they are so set.
 */
function formed(
  p: RunProperties,
  cut: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined },
  size: Pt | undefined,
): RunProperties {
  const bold = cut.bold === true;
  const italic = cut.italic === true;
  const ltr =
    p.rtl !== true && p.complexScript !== true
      ? p
      : { ...p, rtl: false, ...(p.complexScript === true ? { complexScript: false } : {}) };
  if ((ltr.bold === true) === bold && (ltr.italic === true) === italic && ltr.fontSizePt === size)
    return ltr;
  const { fontSizeDefault: _default, ...stated } = ltr;
  return {
    ...(size === ltr.fontSizePt ? ltr : stated),
    bold,
    italic,
    ...(size !== undefined ? { fontSizePt: size } : {}),
  };
}
