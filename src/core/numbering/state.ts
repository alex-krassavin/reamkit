// Numbering counter state and marker formatting.
//
// ECMA-376 Part 1 §17.9.21 (lvl/lvlText) — the lvlText is a printf-style
// template with %N placeholders where N is 1-indexed level. Each %N is
// substituted with the counter of level N-1, formatted according to that
// level's numFmt.

import type {
  AbstractNumbering,
  FontFamilyMap,
  Numbering,
  NumberingInstance,
  NumberingLevel,
  NumberingReference,
} from '@/core/document-model';
import { fontSlotOf } from '@/core/fonts/scripts';
import { formatCounter } from '@/core/numbering/formats';
import { fromSymbolFont } from '@/core/metafile/symbol-fonts';

/**
 * §17.9.27 — the levels an INSTANCE actually numbers by: its abstract
 * definition's, with any `w:lvlOverride/w:lvl` shadowing them. Cached per
 * instance, since every list paragraph asks for it.
 *
 * @param numbering The parsed numbering definitions.
 * @param instance  The `w:num` the paragraph refers to.
 * @returns The effective abstract numbering, or `undefined` when the instance
 *          names one that is not there.
 */
export function effectiveAbstract(
  numbering: Numbering,
  instance: NumberingInstance,
): AbstractNumbering | undefined {
  const base = numbering.abstractNums.get(instance.abstractNumId);
  if (!base || !instance.levelOverrides || instance.levelOverrides.size === 0) return base;
  const hit = effectiveCache.get(instance);
  if (hit) return hit;
  const levels = new Map(base.levels);
  for (const [ilvl, lvl] of instance.levelOverrides) levels.set(ilvl, lvl);
  const merged: AbstractNumbering = { id: base.id, levels };
  effectiveCache.set(instance, merged);
  return merged;
}

const effectiveCache = new WeakMap<NumberingInstance, AbstractNumbering>();

/**
 * Mutable list-counter state for one numbering scope (e.g. a body or a single
 * header/footer band). Tracks a counter per list per level and advances them as
 * paragraphs are visited in order.
 */
export class NumberingState {
  // ABSTRACT numbering id → counters indexed by ilvl (0..8). An empty slot
  // means "not yet started" — a sentinel of 0 could not, since §17.9.25 lets a
  // level START at zero and the second item would then seed itself again.
  //
  // §17.9.23 — the counter belongs to the abstract definition, not the
  // instance: two `w:num`s pointing at the same `w:abstractNumId` are ONE list
  // carried on, which is the whole point of `w:lvlOverride`. Counting per
  // instance numbered NumberingWOverrides.docx's items 1, A, B, A, B, 2 where
  // their own text reads 1, B, C, A, B, 4.
  private readonly counters = new Map<string, Array<number | undefined>>();

  // `numId:ilvl` pairs whose `w:startOverride` has already been honoured: the
  // override RESTARTS the shared counter, once, where the instance first
  // appears — it is not a floor the level is held at.
  private readonly restarted = new Set<string>();

  /**
   * Advance the counter for `ref` (resetting deeper levels) and format its
   * marker text. The first hit at a level seeds it from the level's `start`;
   * subsequent hits increment.
   *
   * @param numbering The parsed numbering definitions.
   * @param ref       The paragraph's `numId` + `ilvl` reference.
   * @param fonts     The fonts the marker is set in — the paragraph mark's with
   *                  the level's on top; the level's own when omitted. A bullet
   *                  stored in a symbol face's code is read in them.
   * @param lang      The language the marker is set in, which Word spells an
   *                  `ordinal`, `cardinalText` or `ordinalText` number in.
   * @returns The formatted marker (e.g. `"2."`, `"•"`), or `null` when the
   *          reference does not resolve to a known list level.
   */
  resolveMarker(
    numbering: Numbering,
    ref: NumberingReference,
    fonts?: FontFamilyMap,
    lang?: string,
  ): string | null {
    const instance = numbering.numInstances.get(ref.numId);
    if (!instance) return null;
    const abstractNum = effectiveAbstract(numbering, instance);
    if (!abstractNum) return null;
    const level = abstractNum.levels.get(ref.ilvl);
    if (!level) return null;

    let arr = this.counters.get(instance.abstractNumId);
    if (!arr) {
      arr = new Array<number | undefined>(9).fill(undefined);
      this.counters.set(instance.abstractNumId, arr);
    }

    // Deeper levels start again whenever a shallower one advances, but for those that say
    // they count on. Word goes by the definition's own word on that, whatever a level the
    // instance redefines says or leaves out (MS-OI29500 on w:lvlRestart; our probe num2).
    const own = numbering.abstractNums.get(instance.abstractNumId)?.levels;
    for (let k = ref.ilvl + 1; k < arr.length; k++) {
      if (startsAgain(k, own?.get(k)?.restartAfter, ref.ilvl)) arr[k] = undefined;
    }

    // §17.9.28 — where THIS instance starts the level, if it says.
    const startAt = (i: number, fallback: number | undefined): number =>
      instance.startOverrides?.get(i) ?? fallback ?? 0;

    const restartKey = `${ref.numId}:${String(ref.ilvl)}`;
    const override = instance.startOverrides?.get(ref.ilvl);
    if (override !== undefined && !this.restarted.has(restartKey)) {
      this.restarted.add(restartKey);
      arr[ref.ilvl] = override;
    } else {
      const current = arr[ref.ilvl];
      arr[ref.ilvl] = current === undefined ? startAt(ref.ilvl, level.start) : current + 1;
    }

    // A level that has not been reached yet still numbers the levels ABOVE it
    // in a multi-level marker; an unstarted one counts as its own start.
    const counts = arr.map((n, i) => n ?? startAt(i, abstractNum.levels.get(i)?.start));
    return formatLevelMarker(abstractNum, level, counts, fonts, lang);
  }
}

/**
 * Whether a list level starts again after an item of a level further out.
 *
 * Word for Mac, our probes num2 and num3 (22.12): a level that names the first starts again
 * after an item of that one and not of the second, one that says 0 never does. One that
 * names the level just before it, itself or a deeper one prints no number at all there, in
 * the plainest list, and its item stands at the margin. The standard has such a value say
 * nothing, or what holds without it, and so it is read here, in every profile: a list is
 * not to lose its numbers over it.
 *
 * @param ilvl         The level, counted from 0.
 * @param restartAfter What it states (`NumberingLevel.restartAfter`), if it does.
 * @param at           The level of the item, further out than `ilvl`.
 * @returns Whether the count of `ilvl` begins anew.
 */
export function startsAgain(ilvl: number, restartAfter: number | undefined, at: number): boolean {
  return at < Math.min(ilvl, restartAfter ?? ilvl);
}

/**
 * A level's marker text for the given counters: the `w:lvlText` template with
 * each `%N` filled in, or the bullet character the level draws.
 *
 * @param abstractNum  The list definition the level belongs to.
 * @param currentLevel The level being numbered.
 * @param counters     The current counter of every level, by `ilvl`.
 * @param fonts        The fonts the marker is set in (the level's own by
 *                     default), which a symbol-face bullet is read in.
 * @param lang         The language the marker is set in (see
 *                     {@link formatCounter}).
 * @returns The marker text.
 */
export function formatLevelMarker(
  abstractNum: AbstractNumbering,
  currentLevel: NumberingLevel,
  counters: ReadonlyArray<number>,
  fonts: FontFamilyMap | undefined = currentLevel.runProperties.fontFamily,
  lang?: string,
): string {
  if (currentLevel.format === 'bullet') {
    return normalizeBullet(currentLevel.lvlText, fonts);
  }
  return currentLevel.lvlText.replace(/%(\d)/g, (_match, n) => {
    const lvlIdx = Number(n) - 1;
    const level = abstractNum.levels.get(lvlIdx);
    const counter = counters[lvlIdx] ?? 0;
    // §17.9.4 — a LEGAL level prints the levels ABOVE it in decimal, whatever
    // format each asks for, and keeps its own: listWithLgl.docx numbers its
    // chapters in Roman and its sections "Sect 1.01", not "Sect I.01".
    const legal = currentLevel.isLegal === true && lvlIdx !== currentLevel.ilvl;
    const fmt = legal ? 'decimal' : (level?.format ?? 'decimal');
    return formatCounter(fmt, counter, lang);
  });
}

// Word stores a bullet set in a symbol face in that face's own code — U+F0xx,
// or the plain byte — and draws it with the face: in the SymbolMT Word ships,
// U+F0B7 is the glyph `bullet` and U+F02D the glyph `minus`. The face a
// document is rendered with has no such codes, so each is translated for the
// face its slot names (§17.3.2.26), the slot the layout will draw it in. Every
// private-use code used to become "•" whatever it drew, and a list Word marks
// with Symbol dashes printed dots; only a code no table knows still does.
function normalizeBullet(lvlText: string, fonts: FontFamilyMap | undefined): string {
  return bulletText(lvlText, fonts);
}

/**
 * A bullet level's marker text: its `w:lvlText` read in the fonts each
 * character's slot names (see {@link normalizeBullet}).
 *
 * @param lvlText The level's text as written.
 * @param fonts   The fonts the marker is set in.
 * @param asCode  Whether a font's codes are drawn as they stand, unread: a
 *                face Word draws the code's own glyph of (see `wordBoxFace`).
 * @returns The marker text.
 */
export function bulletText(
  lvlText: string,
  fonts: FontFamilyMap | undefined,
  asCode?: (name: string) => boolean,
): string {
  if (lvlText.length === 0) return '•';
  let out = '';
  for (const ch of lvlText) {
    const cp = ch.codePointAt(0) ?? 0;
    const name = fonts?.[fontSlotOf(cp, false, true)] ?? fonts?.ascii;
    if (name !== undefined && asCode?.(name) === true) {
      out += ch;
      continue;
    }
    const drawn = fromSymbolFont(ch, name);
    const code = drawn.codePointAt(0) ?? 0;
    out += code >= 0xe000 && code <= 0xf8ff ? '•' : drawn;
  }
  return out;
}
