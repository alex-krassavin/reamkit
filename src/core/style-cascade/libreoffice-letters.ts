// What LibreOffice makes of letters with a fill, a gradient or a line of their
// own (`RunProperties.textAlpha`, `textGradient`, `textOutline`): it draws each
// run in one colour, which its reader has worked out (`plainColor`). A shadow of
// their own (`letterShadow`) it draws nowhere, that of their shape it does.

import type { BodyElement, RunProperties } from '@/core/document-model';
import { mapRuns } from '@/core/numbering/page-fields';

const plainRuns = new WeakMap<RunProperties, RunProperties>();

/**
 * A run's letters as LibreOffice draws them outside WordArt: in one colour, as
 * far as the page shows through it, with no line round them.
 *
 * @param props The run's properties.
 * @returns The same without the effects; `props` itself where it has none.
 */
export function withPlainLetters(props: RunProperties): RunProperties {
  const { textOutline, textAlpha, textGradient, plainColor, letterShadow, ...rest } = props;
  if ((textOutline ?? textAlpha ?? textGradient ?? plainColor ?? letterShadow) === undefined) {
    return props;
  }
  const hit = plainRuns.get(props);
  if (hit) return hit;
  const { textAlpha: seen = textAlpha === 0 ? 1 : textAlpha, ...color } = plainColor ?? {};
  const out: RunProperties = {
    ...rest,
    ...color,
    ...(seen !== undefined && seen < 1 ? { textAlpha: seen } : {}),
  };
  plainRuns.set(props, out);
  return out;
}

/** The same letters without a shadow of their own. */
function unshaded(props: RunProperties): RunProperties {
  if (props.letterShadow === undefined) return props;
  const { letterShadow: _shadow, ...rest } = props;
  return rest;
}

/**
 * The words of a deck's or a sheet's shapes as LibreOffice draws them: those
 * with a colour for it (see `RunProperties.plainColor`) in that, and WordArt,
 * whose fill and line it draws, as they are but for a shadow of their own.
 *
 * @param content The content of the document.
 * @returns The content; `content` itself where no letters change.
 */
export function withLibreOfficeLetters(
  content: ReadonlyArray<BodyElement>,
): ReadonlyArray<BodyElement> {
  const out = content.map((el) => {
    const isWordArt = el.kind === 'shape' && el.shape.text?.warp !== undefined;
    return mapRuns([el], (run) => {
      const { properties: was } = run;
      const isPlain = isWordArt || was.plainColor === undefined;
      const properties = isPlain ? unshaded(was) : withPlainLetters(was);
      return properties === was ? run : { ...run, properties };
    })[0]!;
  });
  return out.some((el, i) => el !== content[i]) ? out : content;
}
