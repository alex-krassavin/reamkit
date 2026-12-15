// The faces a FontProvider chain gives a document, picked the way the automatic
// path picks them: the default faces, then one set per family the document
// names, then one face per writing system its text holds.
//
// The chain used to be asked once, for the four faces of the whole document
// and with no family at all. So `localFontProvider`, which can only answer for
// a family it finds installed, never answered; and `remoteFontProvider` set a
// Times or Calibri document entirely in Arimo, without the Noto faces its
// Japanese or Arabic text needs.

import type { FontBytesByVariant } from '@/core/font';
import type { FamilyKey, SubstituteKey } from '@/core/fonts/remote-fonts';
import type { FontAnswer, FontProvider, FontRequest } from '@/core/fonts/provider';
import type { Loss } from '@/core/ir';
import type { FlowDoc } from '@/core/ir/flow';
import { FontRegistry } from '@/core/font';
import { familyNamesInFlow } from '@/core/fonts/families';
import { chainProviders } from '@/core/fonts/provider';
import { resolveFamilyKey } from '@/core/fonts/remote-fonts';
import { companionsInFlow, scriptsInFlow } from '@/core/fonts/scripts';
import { FEATURES } from '@/core/ir/features';

/** A chain's answers for one request's four faces: regular, bold, italic, bold italic. */
export type FaceAnswers = readonly [FontAnswer, FontAnswer, FontAnswer, FontAnswer];

/** What a provider chain gives a document. */
export interface ChainFaces {
  /** The document's default faces — absent when no provider answered them. */
  readonly fonts?: FontBytesByVariant;
  /**
   * One registry per substitute the chain's remote provider chose and per
   * writing system, the default faces first (under `'arimo'`: the registry a
   * run whose family has none of its own falls back to). Absent when the
   * default faces draw everything the exact faces do not.
   */
  readonly registriesByFamily?: Map<SubstituteKey, FontRegistry>;
  /**
   * The faces a provider answered for a family by its own name — an installed
   * face, the caller's for that family — keyed by the name in lower case, as
   * the document's own embedded fonts are.
   */
  readonly exactFaces?: Map<string, FontRegistry>;
}

/**
 * Ask a chain for the four faces of one request.
 *
 * @param chain   The provider chain.
 * @param request The family or writing system asked for; none for the default.
 * @returns The answers, regular first.
 */
export function askFaces(
  chain: FontProvider,
  request: Omit<FontRequest, 'bold' | 'italic'> = {},
): Promise<FaceAnswers> {
  return Promise.all([
    chain.resolve({ ...request, bold: false, italic: false }),
    chain.resolve({ ...request, bold: true, italic: false }),
    chain.resolve({ ...request, bold: false, italic: true }),
    chain.resolve({ ...request, bold: true, italic: true }),
  ]);
}

/**
 * The default faces, as the chain answered them: every face it gave, a fallback
 * to the regular one included.
 *
 * @param answers The chain's answers.
 * @returns The set, or `undefined` when the regular face went unanswered.
 */
export function defaultSetOf(answers: FaceAnswers): FontBytesByVariant | undefined {
  const [regular, bold, italic, boldItalic] = answers;
  if (regular.kind !== 'bytes') return undefined;
  return {
    regular: regular.bytes,
    ...(bold.kind === 'bytes' ? { bold: bold.bytes } : {}),
    ...(italic.kind === 'bytes' ? { italic: italic.bytes } : {}),
    ...(boldItalic.kind === 'bytes' ? { boldItalic: boldItalic.bytes } : {}),
  };
}

/**
 * The `substituted` loss for a face below the caller's own: a remote or local
 * provider answered.
 *
 * @param what   What it drew — `document fonts`, a family's name.
 * @param answer The answer for the regular face.
 * @returns The loss, or `undefined` when the answer is the caller's or embedded.
 */
export function substitutionLoss(what: string, answer: FontAnswer): Loss | undefined {
  if (answer.kind !== 'bytes') return undefined;
  if (answer.providerId !== 'remote' && answer.providerId !== 'local') return undefined;
  return {
    severity: 'substituted',
    feature: FEATURES.fontsSubstitution,
    detail: `${what} rendered with ${answer.faceName} (provider: ${answer.providerId})`,
  };
}

/**
 * Resolve a document's faces through a provider chain: the default faces (no
 * family), then each family the document names but does not embed, then the
 * companion a remote substitute borrows letters from, then a face for each
 * writing system its text holds.
 *
 * An answer the default faces already give is not kept, so a provider that
 * answers everything alike (`callerFontProvider`) leaves the document in its
 * faces, byte for byte as before. Nor is a variant that is the regular face
 * again — a provider falling back — so the layout strokes or slants the
 * regular face itself, as it does for a set without that variant.
 *
 * With no default faces the chain gives only what it answered by name; the
 * rest is the automatic path's.
 *
 * @param providers The provider chain, highest priority first.
 * @param flow      The parsed document.
 * @param losses    Where each face a remote or local provider gave records a
 *                  substitution, and each companion or script face that could
 *                  not be had records its loss.
 * @returns The faces the chain gave.
 */
export async function resolveFacesViaChain(
  providers: ReadonlyArray<FontProvider>,
  flow: FlowDoc,
  losses: Array<Loss>,
): Promise<ChainFaces> {
  const chain = chainProviders(providers);
  const base = await askFaces(chain);
  const fonts = defaultSetOf(base);
  const baseLoss = substitutionLoss('document fonts', base[0]);
  if (fonts && baseLoss) losses.push(baseLoss);

  // A family the document embeds is drawn in its own font, before any of this.
  const names = [...familyNamesInFlow(flow)].filter(
    (name) => flow.embeddedFonts?.has(name.toLowerCase()) !== true,
  );
  const answered = await Promise.all(
    names.map(async (name) => ({ name, answers: await askFaces(chain, { family: name }) })),
  );

  const exactFaces = new Map<string, FontRegistry>();
  const byFamily = new Map<SubstituteKey, FontRegistry>();
  // The answers each substitute's registry was built from.
  const slotAnswers = new Map<FamilyKey, FaceAnswers>();
  if (fonts) {
    byFamily.set('arimo', FontRegistry.fromBytes(fonts));
    slotAnswers.set('arimo', base);
  }
  for (const { name, answers } of answered) {
    const set = ownSetOf(answers);
    if (!set) continue; // no provider has it: the default faces draw it
    if (fonts && sameAnswers(answers, base)) continue;
    const regular = answers[0];
    const key = resolveFamilyKey(name);
    const slot = slotAnswers.get(key);
    // A remote substitute is the family's substitute, shared by every family
    // it stands in for; any other answer is that family's own face.
    if (fonts && regular.kind === 'bytes' && regular.providerId === 'remote') {
      if (!slot) {
        byFamily.set(key, FontRegistry.fromBytes(set));
        slotAnswers.set(key, answers);
      } else if (!sameAnswers(slot, answers)) {
        exactFaces.set(name.toLowerCase(), FontRegistry.fromBytes(set));
      }
    } else {
      exactFaces.set(name.toLowerCase(), FontRegistry.fromBytes(set));
    }
    const loss = substitutionLoss(name, regular);
    if (loss) losses.push(loss);
  }
  if (!fonts) return exactFaces.size > 0 ? { exactFaces } : {};

  await addCompanions(chain, flow, byFamily, [...slotAnswers.keys()], losses);
  await addScripts(chain, flow, byFamily, fonts, losses);

  return {
    fonts,
    ...(byFamily.size > 1 ? { registriesByFamily: byFamily } : {}),
    ...(exactFaces.size > 0 ? { exactFaces } : {}),
  };
}

/**
 * The families a provider chain has a face of their own for, among `names`:
 * the ones {@link resolveFacesViaChain} would keep as exact faces — answered
 * by a provider other than the remote substitutes, with faces that are not the
 * default ones again.
 *
 * Under `'word'` a font no face is had for is set in Word's substitute
 * (`wordSubstitutedNames`), and the chain is asked first so that one it has,
 * a font installed for it, is still drawn in its own face.
 *
 * @param providers The provider chain, highest priority first.
 * @param names     The families to ask for.
 * @returns Those answered with a face of their own, by name in lower case.
 */
export async function namesWithOwnFaces(
  providers: ReadonlyArray<FontProvider>,
  names: ReadonlyArray<string>,
): Promise<Set<string>> {
  const out = new Set<string>();
  if (names.length === 0 || providers.length === 0) return out;
  const chain = chainProviders(providers);
  const base = await askFaces(chain);
  const hasDefault = defaultSetOf(base) !== undefined;
  const answered = await Promise.all(
    names.map(async (name) => ({ name, answers: await askFaces(chain, { family: name }) })),
  );
  for (const { name, answers } of answered) {
    const regular = answers[0];
    if (regular.kind !== 'bytes' || regular.providerId === 'remote') continue;
    if (hasDefault && sameAnswers(answers, base)) continue;
    out.add(name.toLowerCase());
  }
  return out;
}

/**
 * Ask for the family each remote substitute borrows the letters it lacks from,
 * where the text holds them: Caladea, Cambria's twin, has no Cyrillic and no
 * Greek. The companion is asked for by its curated key, which the remote
 * provider takes as it stands.
 *
 * @param chain    The provider chain.
 * @param flow     The parsed document.
 * @param into     The registry map the run resolver looks in.
 * @param families The substitutes on hand.
 * @param losses   Where a companion that could not be had records itself.
 */
async function addCompanions(
  chain: FontProvider,
  flow: FlowDoc,
  into: Map<SubstituteKey, FontRegistry>,
  families: ReadonlyArray<FamilyKey>,
  losses: Array<Loss>,
): Promise<void> {
  for (const family of companionsInFlow(flow, families)) {
    if (into.has(family)) continue;
    let set: FontBytesByVariant | undefined;
    try {
      set = ownSetOf(await askFaces(chain, { family }));
    } catch {
      set = undefined;
    }
    if (set) {
      into.set(family, FontRegistry.fromBytes(set));
      continue;
    }
    losses.push({
      feature: 'font',
      detail: `the ${family} face could not be fetched; the letters it draws for a substitute fall to another face`,
      severity: 'substituted',
    });
  }
}

/**
 * Ask for the face of each writing system the text holds, regular only. A
 * provider that answers with the default face (the caller's) leaves its text
 * there; one that answers none records a loss, as the automatic path does.
 *
 * @param chain  The provider chain.
 * @param flow   The parsed document.
 * @param into   The registry map the run resolver looks in.
 * @param fonts  The default faces.
 * @param losses Where a script nobody answered for records itself.
 */
async function addScripts(
  chain: FontProvider,
  flow: FlowDoc,
  into: Map<SubstituteKey, FontRegistry>,
  fonts: FontBytesByVariant,
  losses: Array<Loss>,
): Promise<void> {
  const scripts = [...scriptsInFlow(flow).scripts];
  const answers = await Promise.all(
    scripts.map((script) => chain.resolve({ script, bold: false, italic: false })),
  );
  scripts.forEach((script, i) => {
    const answer = answers[i]!;
    if (answer.kind !== 'bytes') {
      losses.push({
        feature: 'font',
        detail: `no face could be fetched for the ${script} script; its text draws as boxes`,
        severity: 'substituted',
      });
      return;
    }
    if (sameBytes(answer.bytes, fonts.regular)) return;
    into.set(script, FontRegistry.fromBytes({ regular: answer.bytes }));
  });
}

/**
 * A family's faces as the layout takes them: a variant that is a lesser face
 * again (the regular one for bold or italic; any of the three for bold
 * italic) is the provider falling back, and is left out.
 *
 * @param answers The chain's answers.
 * @returns The set, or `undefined` when the regular face went unanswered.
 */
function ownSetOf(answers: FaceAnswers): FontBytesByVariant | undefined {
  const [regular, bold, italic, boldItalic] = answers;
  if (regular.kind !== 'bytes') return undefined;
  const own = (answer: FontAnswer, lesser: ReadonlyArray<FontAnswer>): Uint8Array | undefined =>
    answer.kind === 'bytes' &&
    !lesser.some((l) => l.kind === 'bytes' && sameBytes(l.bytes, answer.bytes))
      ? answer.bytes
      : undefined;
  const b = own(bold, [regular]);
  const i = own(italic, [regular]);
  const bi = own(boldItalic, [regular, bold, italic]);
  return {
    regular: regular.bytes,
    ...(b ? { bold: b } : {}),
    ...(i ? { italic: i } : {}),
    ...(bi ? { boldItalic: bi } : {}),
  };
}

/** Whether two answer sets are the same faces, byte for byte. */
function sameAnswers(a: FaceAnswers, b: FaceAnswers): boolean {
  return a.every((x, i) => {
    const y = b[i]!;
    if (x.kind !== 'bytes' || y.kind !== 'bytes') return x.kind === y.kind;
    return sameBytes(x.bytes, y.bytes);
  });
}

/** Whether two font files are the same bytes — the same array, or equal ones. */
function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a === b) return true;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}
