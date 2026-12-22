// The language tags a document states, as PDF and HTML take them.
//
// Office names a language by its Windows locale name, which is a language tag
// but for two things: a sorting order may follow an underscore, "es-ES_tradnl"
// for Spanish in the traditional order, and LibreOffice's own files write the
// whole tag with one, "en_US". A PDF's /Lang (ISO 32000-1 §14.9.2) and the
// `lang` of HTML want a tag alone, and PDF/A checks that it is one.

const WELL_FORMED = /^[a-z]{1,8}(?:-[a-z0-9]{1,8})*$/i;

/** What may follow an underscore and still belong to the tag: a region or a script. */
const REGION_OR_SCRIPT = /^(?:[a-z]{2}|\d{3}|[a-z]{4})$/i;

/**
 * A stated language as a well-formed tag.
 *
 * @param stated The language as the document names it.
 * @returns The tag, without a sorting order; undefined where it is none.
 */
export function languageTag(stated: string | undefined): string | undefined {
  if (stated === undefined) return undefined;
  const [first = '', ...rest] = stated.trim().split('_');
  let tag = first;
  for (const part of rest) {
    if (!REGION_OR_SCRIPT.test(part)) break;
    tag += `-${part}`;
  }
  return WELL_FORMED.test(tag) ? tag : undefined;
}
