// The indents of a list paragraph, between its list level and its styles
// (§17.9.22, §17.3.1.12).
//
// Word goes through the paragraph's styles from the base up, and the paragraph
// itself last. Each that names a list, or a level of the one it has, takes the
// indents that level states, and then its own `w:ind` over those, side by side:
// a heading style that names a list and states an indent stands at its own, and
// one whose BASE states an indent at the list's.

import type {
  Numbering,
  NumberingLevel,
  NumberingReference,
  ParagraphProperties,
  Style,
  StyleSheet,
} from '@/core/document-model';
import { effectiveAbstract } from '@/core/numbering/state';
import { defaultParagraphStyleId } from '@/core/style-cascade';
import { pt } from '@/core/ir';

const SIDES = ['indentLeft', 'indentRight', 'indentFirstLine'] as const;
type Indents = Partial<Pick<ParagraphProperties, (typeof SIDES)[number]>>;

/** What a list taken away leaves: the right side stays as the styles have it. */
const NO_LIST: Indents = { indentLeft: pt(0), indentFirstLine: pt(0) };

/**
 * The indents a paragraph has of its list, to state on the paragraph itself:
 * those of its level that no style states over the list, and the zeros a list
 * taken away (`w:numId` 0) leaves, whatever a style under it states. A side that
 * is missing is as the paragraph's own properties and its styles have it.
 *
 * Measured in Word for Mac, modes 14 and 15 alike (our probes lni, lnj and lnm,
 * 65 cases). One stands apart: where two styles name one level of one list, Word
 * takes the first into the list and leaves the second its indents without a
 * number, and a level alone over that second one is no list's. Not done here.
 *
 * @param own       The paragraph's own properties, before the cascade.
 * @param numbering The document's lists.
 * @param styles    The style sheet; without one only the paragraph's own list counts.
 * @returns The indents to state on the paragraph.
 */
export function listIndents(
  own: ParagraphProperties,
  numbering: Numbering,
  styles: StyleSheet | undefined,
): Indents {
  const layers = styles ? styleChain(own.styleId, styles).map((s) => s.paragraphProperties) : [];
  const ofList: { -readonly [K in keyof Indents]: Indents[K] } = {};
  let list: NumberingReference | undefined;
  for (const layer of [...layers, own]) {
    const named =
      layer.numbering ??
      (list && layer.numberingLevel !== undefined
        ? { ...list, ilvl: layer.numberingLevel }
        : undefined);
    if (named) {
      list = named;
      const { indentLeft, indentRight, indentFirstLine } =
        Number(named.numId) === 0
          ? NO_LIST
          : (levelOf(named, numbering)?.paragraphProperties ?? {});
      if (indentLeft !== undefined) ofList.indentLeft = indentLeft;
      if (indentRight !== undefined) ofList.indentRight = indentRight;
      if (indentFirstLine !== undefined) ofList.indentFirstLine = indentFirstLine;
    }
    // What a layer states itself is the cascade's to give.
    for (const side of SIDES) if (layer[side] !== undefined) delete ofList[side];
  }
  return ofList;
}

/** The styles of a paragraph, the base first. */
function styleChain(styleId: string | undefined, sheet: StyleSheet): Array<Style> {
  const chain = new Set<Style>();
  let id = styleId ?? defaultParagraphStyleId(sheet);
  while (id !== undefined) {
    const style = sheet.styles.get(id);
    if (!style || chain.has(style)) break;
    chain.add(style);
    id = style.basedOn;
  }
  return [...chain].reverse();
}

function levelOf(ref: NumberingReference, numbering: Numbering): NumberingLevel | undefined {
  const instance = numbering.numInstances.get(ref.numId);
  return instance ? effectiveAbstract(numbering, instance)?.levels.get(ref.ilvl) : undefined;
}
