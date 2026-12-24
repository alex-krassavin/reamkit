// The forms of its letters and figures a run of a Word document asks its face
// for, beside the ligatures: read, written back, and told of, as none is drawn.

import type { LetterForms, StyleSheet } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import { FEATURES } from '@/core/ir';
import { forEachElementInFlow } from '@/core/ir/walk-flow';
import { resolveRunProperties } from '@/core/style-cascade';

import { asArray, asElement, parseToggle } from '@/word/xml-helpers';

type Figures = NonNullable<LetterForms['figures']>;
type FigureWidths = NonNullable<LetterForms['figureWidths']>;

const FIGURES: ReadonlyArray<Figures> = ['default', 'lining', 'oldStyle'];
const WIDTHS: ReadonlyArray<FigureWidths> = ['default', 'proportional', 'tabular'];

/**
 * [MS-DOCX] `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets` and
 * `w14:cntxtAlts` of a run's `w:rPr`.
 *
 * @param rPr The parsed `w:rPr`.
 * @returns What it states of them, or `undefined` where it states nothing.
 */
export function readLetterForms(rPr: Record<string, unknown>): LetterForms | undefined {
  const oneOf = <TValue>(name: string, values: ReadonlyArray<TValue>): TValue | undefined => {
    const stated = asElement(rPr[name])?.['@_w14:val'];
    return values.find((value) => value === stated);
  };
  const figures = oneOf('w14:numForm', FIGURES);
  const figureWidths = oneOf('w14:numSpacing', WIDTHS);
  const forms: LetterForms = {
    ...(figures ? { figures } : {}),
    ...(figureWidths ? { figureWidths } : {}),
    ...('w14:stylisticSets' in rPr ? { sets: readSets(rPr['w14:stylisticSets']) } : {}),
    ...('w14:cntxtAlts' in rPr ? { contextual: isOn(rPr['w14:cntxtAlts']) } : {}),
  };
  return Object.keys(forms).length > 0 ? forms : undefined;
}

// An on/off value of this namespace carries the namespace's own `w14:val`.
const isOn = (el: unknown): boolean =>
  parseToggle({ '@_w:val': asElement(el)?.['@_w14:val'] }) !== false;

// The sets by their numbers, 1 to 20, those turned off left out.
function readSets(el: unknown): ReadonlyArray<number> {
  return asArray(asElement(el)?.['w14:styleSet'])
    .filter(isOn)
    .map((set) => Number(asElement(set)?.['@_w14:id']))
    .filter((id) => Number.isInteger(id) && id >= 1 && id <= 20);
}

/**
 * The same settings as a run's `w:rPr` states them, in the order Word writes
 * them, after `w14:ligatures`.
 *
 * @param forms The run's settings.
 * @returns The elements, or an empty string.
 */
export function letterFormsXml(forms: LetterForms | undefined): string {
  if (!forms) return '';
  const { figures, figureWidths, sets, contextual } = forms;
  const listed = sets?.map((id) => `<w14:styleSet w14:id="${id}"/>`).join('');
  return [
    figures ? `<w14:numForm w14:val="${figures}"/>` : '',
    figureWidths ? `<w14:numSpacing w14:val="${figureWidths}"/>` : '',
    listed === undefined ? '' : `<w14:stylisticSets>${listed}</w14:stylisticSets>`,
    contextual === undefined ? '' : `<w14:cntxtAlts${contextual ? '' : ' w14:val="0"'}/>`,
  ].join('');
}

/** What a face of Word's has beside the letters and figures it draws unasked. */
interface FaceForms {
  /** The figures it draws unasked: up and down the line, each of its own width. */
  readonly oldStyle?: true;
  /** …and what else it has of them. */
  readonly has: ReadonlyArray<'figures' | 'figureWidths'>;
  /** The characters each stylistic set draws otherwise. */
  readonly sets?: Readonly<Partial<Record<number, RegExp>>>;
  /** Those its contextual alternates do. */
  readonly contextual?: RegExp;
}

const BOTH = ['figures', 'figureWidths'] as const;
const LINING: FaceForms = { has: BOTH };
const OLD_STYLE: FaceForms = { oldStyle: true, has: BOTH };
const APTOS: FaceForms = { has: BOTH, sets: { 1: /I/, 2: /[ag]/, 4: /1/ } };
const ARIAL: FaceForms = { has: BOTH, sets: { 1: /[Il]/, 2: /[AEMNUa-z]/, 3: /[69IKQajklqty]/ } };
const CALIBRI: FaceForms = { has: BOTH, sets: { 4: /g/ } };
const SWASHES = /[A-Zabd-hj-npqrt-wyz]/;

/**
 * Read from the faces Word for Mac comes with: which plain letters and figures
 * each setting draws otherwise. A face that is not here has none of them, or is
 * none of Word's, and nothing is told of it.
 */
const FACES: ReadonlyMap<string, FaceForms> = new Map<string, FaceForms>([
  ...['aptos', 'aptos black', 'aptos extrabold', 'aptos light', 'aptos semibold'].map(
    (name) => [name, APTOS] as const,
  ),
  ['aptos narrow', { has: BOTH, sets: { 1: /I/, 2: /[ag]/ } }],
  ['arial', ARIAL],
  ['arial black', ARIAL],
  ['calibri', CALIBRI],
  ['calibri light', CALIBRI],
  ['cambria', LINING],
  ['cambria math', LINING],
  ['candara', OLD_STYLE],
  [
    'consolas',
    { has: ['figures'], sets: { 4: /[fr]/, 5: /[filr]/, 6: /[fijlr]/, 7: /0/, 8: /0/ } },
  ],
  ['constantia', OLD_STYLE],
  ['corbel', OLD_STYLE],
  ...['dubai', 'dubai light', 'dubai medium'].map(
    (name) => [name, { has: ['figures'] }] as [string, FaceForms],
  ),
  [
    'gabriola',
    {
      oldStyle: true,
      has: ['figures'],
      sets: {
        1: /[ACGSadgkpy]/,
        2: /[bdfghjklpqy]/,
        3: /[ACGSabdfghjklpqy]/,
        4: SWASHES,
        5: SWASHES,
        6: /[A-IK-Za-hj-su-z]/,
        7: /[A-IK-Za-hj-su-z]/,
      },
      contextual: /[fjmnpqrtuvwy]/,
    },
  ],
  ['palatino linotype', LINING],
  ['segoe script', { has: ['figureWidths'], contextual: /[A-Za-z0-9]/ }],
  ['times new roman', LINING],
]);

/**
 * Tells of a word whose letters or figures the file asks its face for in
 * another form: each kind once, and only where the face the run names draws a
 * character of the word otherwise for it.
 *
 * @param flow The parsed document.
 * @param tell Told of each.
 */
export function tellOfLetterForms(flow: FlowDoc, tell: TellUndrawn): void {
  const byStyle = statesForms(flow.styles);
  forEachElementInFlow(flow, (element) => {
    if (element.kind !== 'paragraph') return;
    const { runs, properties } = element.paragraph;
    for (const run of runs) {
      if (!byStyle && !run.properties.letterForms) continue;
      const { letterForms, fontFamily } = resolveRunProperties(
        run.properties,
        properties,
        flow.styles,
      );
      const face = FACES.get((fontFamily.ascii ?? '').toLowerCase());
      if (letterForms && face) tellOfRun(run.text, letterForms, face, tell);
    }
  });
}

const statesForms = ({ defaultRunProperties, styles }: StyleSheet): boolean =>
  defaultRunProperties.letterForms !== undefined ||
  [...styles.values()].some(({ runProperties }) => runProperties.letterForms !== undefined);

function tellOfRun(text: string, forms: LetterForms, face: FaceForms, tell: TellUndrawn): void {
  const { figures = 'default', figureWidths = 'default', sets = [], contextual } = forms;
  const asked = (kind: 'figures' | 'figureWidths', unasked: string, value: string): boolean =>
    face.has.includes(kind) && value !== 'default' && value !== unasked;
  if (
    /\d/.test(text) &&
    (asked('figures', face.oldStyle ? 'oldStyle' : 'lining', figures) ||
      asked('figureWidths', face.oldStyle ? 'proportional' : 'tabular', figureWidths))
  ) {
    tell(
      'degraded',
      FEATURES.text,
      'figures asked for in another form or width are drawn as the font has them',
    );
  }
  if (sets.some((id) => face.sets?.[id]?.test(text))) {
    tell(
      'degraded',
      FEATURES.text,
      'letters asked for from a stylistic set are drawn in their usual form',
    );
  }
  if (contextual && face.contextual?.test(text)) {
    tell(
      'degraded',
      FEATURES.text,
      'letters that may vary with their neighbours are drawn all alike',
    );
  }
}
