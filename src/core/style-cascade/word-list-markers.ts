// A list's number and bullet, set as Word sets them.

import type { Run, RunProperties } from '@/core/document-model';

/** A Latin letter: of a number's roman numerals or alphabet, or a bullet's "o". */
const LATIN_LETTER = /\p{Script=Latin}/u;

/** Whether a code is a symbol face's (§17.3.3.30): a private-use one, F000 to F0FF. */
const isSymbolCode = (cp: number): boolean => cp >= 0xf000 && cp <= 0xf0ff;

/**
 * A paragraph's runs with its list marker set as Word for Mac sets it (our
 * probes lnb1 to lnb3, 20.12).
 *
 * A bullet is bold and italic as its level's own `w:rPr` states, and not as
 * the paragraph mark's, which never reaches it (see `Run.listMarkerForm`).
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
  if (!bidi || run.text.replaceAll('\t', '') === '' || run.inlineImage !== undefined) {
    return own === undefined ? undefined : [{ ...unformed, properties: base }];
  }
  // Which of its code points keep the Latin side: a bullet whole, by its code.
  const code = run.listMarkerCode;
  const chars = [...run.text];
  const latinSide =
    code !== undefined
      ? new Array<boolean>(chars.length).fill(
          [...code].some((c) => isSymbolCode(c.codePointAt(0)!) || LATIN_LETTER.test(c)),
        )
      : chars.map((c) => LATIN_LETTER.test(c));
  const pieces: Array<Run> = [];
  let start = 0;
  // Under a mark the cascade sets by its complex-script properties, a Latin
  // letter of a number is bold and italic by the Latin ones at the size it
  // has, a bullet at the Latin size: Word sets "A." under a mark marked
  // w:rtl, bold and italic at 7 pt with a w:szCs of 20, as an "A" bold italic
  // at 20 pt, and Symbol's bullet at 7.
  const latinPiece = (p: RunProperties): RunProperties => {
    const ltr = leftToRight(p);
    if (latin === undefined) return ltr;
    return own === undefined
      ? { ...ltr, bold: latin.bold, italic: latin.italic }
      : { ...ltr, fontSizePt: latin.fontSizePt };
  };
  for (let k = 1; k <= chars.length; k++) {
    if (k < chars.length && latinSide[k] === latinSide[start]) continue;
    const text = chars.slice(start, k).join('');
    pieces.push({
      ...cut,
      text,
      properties: latinSide[start] ? latinPiece(base) : rightToLeft(base),
    });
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
 * A marker's properties set as a run marked neither right to left nor complex
 * script: its Latin letters stand in the ascii face.
 */
function leftToRight(p: RunProperties): RunProperties {
  if (p.rtl !== true && p.complexScript !== true) return p;
  return { ...p, rtl: false, ...(p.complexScript === true ? { complexScript: false } : {}) };
}
