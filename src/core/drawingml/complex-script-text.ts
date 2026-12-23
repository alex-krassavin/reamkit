// The text of a slide or of a sheet's shape that is written in a complex
// script: Hebrew, Arabic, Thai, the scripts of India. DrawingML names its face
// beside the run's others, `a:cs` (§21.1.2.3.1), and nothing in the run says
// which of its characters it is for; Word, which marks such runs, has a slot of
// `w:rFonts` for it instead.

import type { Run } from '@/core/document-model/types';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { ScriptKey } from '@/core/fonts/remote-fonts';
import { themeFontForScript } from '@/core/drawingml/theme-parser';
import { scriptForCodepoint } from '@/core/fonts/scripts';

// The complex scripts, by the name a theme's `a:font` gives each (ISO 15924).
const COMPLEX_SCRIPTS: ReadonlyMap<ScriptKey | undefined, string> = new Map([
  ['arabic', 'Arab'],
  ['hebrew', 'Hebr'],
  ['thai', 'Thai'],
  ['devanagari', 'Deva'],
  ['bengali', 'Beng'],
  ['gurmukhi', 'Guru'],
  ['gujarati', 'Gujr'],
  ['oriya', 'Orya'],
  ['tamil', 'Taml'],
  ['telugu', 'Telu'],
  ['kannada', 'Knda'],
  ['malayalam', 'Mlym'],
]);

/** A letter or a digit, which has a face of its own; a blank or a point goes with its neighbours. */
const WRITTEN = /[\p{L}\p{N}]/u;

/**
 * A run with its complex-script text in the face it names for that text, each
 * stretch a run of its own. A blank or a point goes with the letters before it,
 * and at the run's start with the ones after it.
 *
 * The theme's `+mj-cs` and `+mn-cs` are empty in every Office theme, which
 * names a face for each script instead (`<a:font script="Hebr"
 * typeface="Times New Roman"/>`): the character's own script says which one
 * is meant. PowerPoint's picture of tdf98603.pptx has its Hebrew title, whose
 * theme's Latin face is Calibri Light, in a serif on one line, and set in the
 * Latin face it took two.
 *
 * @param run        The run, its Latin face its `fontFamily.ascii`.
 * @param typeface   Its `a:cs` as the file writes it, where a layer states one.
 * @param themeFonts The theme's faces.
 * @returns The runs that stand for it, `run` itself alone when none is split off.
 */
export function withComplexScriptFaces(
  run: Run,
  typeface: string | undefined,
  themeFonts: ThemeFonts | undefined,
): Array<Run> {
  if (!typeface) return [run];
  const pieces: Array<{ text: string; face: string | undefined; written: boolean }> = [];
  for (const char of run.text) {
    const script = COMPLEX_SCRIPTS.get(scriptForCodepoint(char.codePointAt(0) ?? 0));
    const written = script !== undefined || WRITTEN.test(char);
    const named =
      script !== undefined ? themeFontForScript(typeface, themeFonts, script) : undefined;
    const face = named === run.properties.fontFamily?.ascii ? undefined : named;
    const last = pieces[pieces.length - 1];
    if (last && (!written || !last.written || last.face === face)) {
      last.text += char;
      if (written && !last.written) Object.assign(last, { face, written });
    } else {
      pieces.push({ text: char, face, written });
    }
  }
  if (pieces.every((p) => p.face === undefined)) return [run];
  return pieces.map(({ text, face }) =>
    face === undefined
      ? { ...run, text }
      : {
          ...run,
          text,
          properties: {
            ...run.properties,
            fontFamily: { ...run.properties.fontFamily, ascii: face, hAnsi: face, cs: face },
          },
        },
  );
}
