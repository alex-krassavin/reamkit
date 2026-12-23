// Which typefaces a document asks for — read off the parsed model, not the
// bytes of one format.
//
// The substitute downloader needs to know the families before it fetches, and
// it used to learn them from a regex over `w:rFonts` in the .docx XML. That
// left every other format with ONE family for the whole document: a deck whose
// theme is Times and whose body is Calibri was set entirely in the default
// sans, and no per-run resolution could help because only one registry was ever
// built (45541_Header/Footer sit at 0.399 for exactly this reason).
//
// The model already carries the answer, in one vocabulary, for all seven inputs
// — a run's `fontFamily` after the reader has resolved whatever indirection its
// format spells it with (`w:asciiTheme`, `+mn-lt`). So the walk happens here,
// once, and every format gets the same treatment.

import type { BodyElement, RunProperties, ShapeBlock } from '@/core/document-model';
import type { FamilyKey } from '@/core/fonts/remote-fonts';
import type { FontSlot } from '@/core/fonts/scripts';
import type { FlowDoc } from '@/core/ir/flow';
import { chartTextStylesOf } from '@/core/drawingml/chart-strings';
import { resolveFamilyKey } from '@/core/fonts/remote-fonts';
import { mathText } from '@/core/document-model/math-text';
import { metafileTexts } from '@/core/metafile/read';
import { fontSlotOf } from '@/core/fonts/scripts';
import { wordLatinFromFace } from '@/core/fonts/word-bold';
import { formatCounter } from '@/core/numbering/formats';

const SLOTS: ReadonlyArray<FontSlot> = ['ascii', 'hAnsi', 'eastAsia', 'cs'];

/**
 * The curated substitute families a document's text needs, always including the
 * sans default as the fallback for unstyled runs, math and chart labels.
 *
 * §17.3.2.26 — a run names a family per slot, and the text decides which slots
 * are drawn from (see {@link fontSlotOf}): the hAnsi family of a document all
 * in ASCII is never asked for, and is not fetched.
 *
 * @param flow The parsed document.
 * @param own  The families already drawn in a face of their own (an installed
 *             one a font provider answered), by name in lower case: no
 *             substitute is needed for them.
 * @returns One {@link FamilyKey} per distinct family the document names.
 */
export function familiesInFlow(
  flow: FlowDoc,
  own?: { has: (name: string) => boolean },
): Set<FamilyKey> {
  const keys = new Set<FamilyKey>(['arimo']);
  for (const name of familyNamesInFlow(flow)) {
    if (own?.has(name.toLowerCase()) !== true) keys.add(resolveFamilyKey(name));
  }
  return keys;
}

/**
 * The family names a document's text is drawn in, as the document spells them:
 * what a font provider is asked for, where {@link familiesInFlow} gives the
 * substitutes they map to. The same walk, so a name is here exactly when its
 * substitute is there — the slots the text never draws from are left out.
 *
 * @param flow The parsed document.
 * @returns Each distinct name once, compared without case, in the spelling met
 *          first.
 */
export function familyNamesInFlow(flow: FlowDoc): Set<string> {
  const names: Record<FontSlot, Map<string, string>> = {
    ascii: new Map(),
    hAnsi: new Map(),
    eastAsia: new Map(),
    cs: new Map(),
  };
  const used = new Set<FontSlot>(['ascii']);
  // §17.3.2.26 — whether a run says `w:hint="eastAsia"`, and whether the text
  // holds a character such a hint moves to the eastAsia slot (see `fontSlotOf`):
  // a list marker's too, which its level's hint moves (probe mhint1, 17.12).
  const hint = { hinted: false, shared: false };
  const add = (props: RunProperties | undefined): void => {
    if (props?.fontHint === 'eastAsia') hint.hinted = true;
    for (const slot of SLOTS) {
      const name = props?.fontFamily?.[slot]?.trim();
      if (name === undefined || name === '') continue;
      const key = name.toLowerCase();
      if (!names[slot].has(key)) names[slot].set(key, name);
    }
    if (props?.rtl === true || props?.complexScript === true) used.add('cs');
    // A run LibreOffice's script type is stated for draws from its type's slot
    // (see `RunProperties.scriptType`): an Arabic letter's run from `cs`.
    if (props?.scriptType === 'complex') used.add('cs');
    if (props?.scriptType === 'asian') used.add('eastAsia');
  };
  const read = (text: string, marker = false): void => {
    for (const ch of text) {
      if (used.size === SLOTS.length && hint.shared) return;
      const cp = ch.codePointAt(0) ?? 0;
      if (cp <= 0x7f) continue;
      used.add(fontSlotOf(cp, false, marker));
      if (fontSlotOf(cp, false, marker, 'chinese') === 'eastAsia') hint.shared = true;
    }
  };

  // The styles come first: a run states a family far less often than it inherits
  // one, and the cascade is resolved after this runs.
  add(flow.styles.defaultRunProperties);
  for (const style of flow.styles.styles.values()) {
    add(style.runProperties);
    add(style.paragraphProperties.runProperties);
    add(style.tableLayer?.runProperties);
    for (const c of style.tableConditions ?? []) add(c.layer.runProperties);
  }
  for (const abstract of flow.numbering?.abstractNums.values() ?? []) {
    // §17.9.6 — a bullet names the symbol face it is drawn in, and that face is
    // a family of the document like any other.
    // A marker sets its Hebrew, Arabic, Indic or Thai letters in the cs family
    // (see `fontSlotOf`), those of its w:lvlText and those its format counts in.
    for (const level of abstract.levels.values()) {
      add(level.runProperties);
      read(level.lvlText, true);
      read(formatCounter(level.format, Math.max(1, level.start)), true);
    }
  }

  const shapeText = (shape: ShapeBlock): void => {
    if (shape.text) visit(shape.text.content);
    for (const child of shape.children ?? []) shapeText(child.shape);
  };
  const visit = (elements: ReadonlyArray<BodyElement>): void => {
    for (const el of elements) {
      if (el.kind === 'paragraph') {
        add(el.paragraph.properties.runProperties);
        for (const run of el.paragraph.runs) {
          add(run.properties);
          read(run.math ? mathText(run.math) : run.text);
        }
      } else if (el.kind === 'table') {
        for (const row of el.table.rows) for (const cell of row.cells) visit(cell.content);
        // …and the drawings over a spreadsheet grid (TableOverlay).
        visit(el.table.overlay?.drawings ?? []);
      } else if (el.kind === 'shape') {
        shapeText(el.shape);
      }
    }
  };
  visit(flow.body);
  for (const band of flow.headersFooters?.values() ?? []) visit(band);
  for (const note of flow.footnotes?.values() ?? []) visit(note);
  for (const separator of flow.footnoteSeparators?.values() ?? []) visit(separator);
  for (const separator of flow.endnoteSeparators?.values() ?? []) visit(separator);
  for (const note of flow.endnotes?.values() ?? []) visit(note);
  for (const comment of flow.comments?.values() ?? []) visit(comment.content);
  // A chart's text names families of its own, which its document's need not be.
  for (const chart of flow.charts?.values() ?? []) {
    for (const style of chartTextStylesOf(chart)) {
      for (const [slot, family] of [
        ['ascii', style.family],
        ['eastAsia', style.eastAsia],
      ] as const) {
        const name = family?.trim();
        if (name && !names[slot].has(name.toLowerCase())) names[slot].set(name.toLowerCase(), name);
      }
    }
  }

  // …and so do the words a metafile sets, each in one face for every script.
  for (const { text, fontFamily } of metafileTexts(flow.resources)) {
    if (fontFamily) add({ fontFamily: { ascii: fontFamily, eastAsia: fontFamily } });
    read(text);
  }

  // What a hint moves is drawn in the eastAsia face, or in MS Mincho where that
  // is a Latin face (see `wordHintFace`).
  if (hint.hinted && hint.shared) {
    used.add('eastAsia');
    if (!names.eastAsia.has('ms mincho')) names.eastAsia.set('ms mincho', 'MS Mincho');
  }
  const out = new Map<string, string>();
  for (const slot of used) {
    for (const [key, name] of names[slot]) if (!out.has(key)) out.set(key, name);
  }
  // What a face Word has without Latin letters lacks, Word draws in Cambria,
  // Calibri or Calibri Light (see `wordLatinFrom`): a run of Geeza Pro asks
  // for Cambria too.
  for (const name of [...out.values()]) {
    const from = wordLatinFromFace(name);
    if (from !== undefined && !out.has(from.toLowerCase())) out.set(from.toLowerCase(), from);
  }
  return new Set(out.values());
}
