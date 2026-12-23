// A formula in the text of a drawing ([MS-ODRAWXML] `a14:m`): the OfficeMath of a document
// among the runs of a paragraph, whose own runs say their size, colour and face in an
// `a:rPr`. On a slide, on a sheet and in the drawing of a diagram alike.

import type { Run, RunProperties } from '@/core/document-model';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { PoNode } from '@/core/po-helpers';
import { poChildren, poChildrenWith, poIs } from '@/core/po-helpers';
import { layerRunProps, rPrToRunProps, settleRunProps } from '@/pptx/sp-helpers';
import { mathParaSide, parseMathRuns } from '@/word/omml-parser';

/**
 * The runs an `a14:m` stands for: one a formula.
 *
 * @param node       The `a14:m`.
 * @param defaults   What the text it stands in looks like, where the formula does not say.
 * @param colors     Resolves the drawing's colours.
 * @param themeFonts The theme's faces.
 */
export function drawingFormulas(
  node: PoNode,
  defaults: RunProperties,
  colors: ColorResolver,
  themeFonts?: ThemeFonts,
): ReadonlyArray<Run> {
  const propsOf = (r: PoNode): RunProperties =>
    rPrToRunProps(
      poChildren(r).find((c) => poIs(c, 'a:rPr')),
      colors,
      themeFonts,
    );
  return poChildren(node)
    .flatMap((m) => parseMathRuns(m, propsOf))
    .map((run) => ({
      ...run,
      properties: settleRunProps(layerRunProps(defaults, run.properties)),
    }));
}

/**
 * The side a paragraph's formula asks to stand at, where it has a line of its own (`m:jc`).
 *
 * @param paragraph The `a:p`.
 */
export function formulaSide(paragraph: PoNode): 'left' | 'right' | 'center' | undefined {
  const [own] = poChildrenWith(paragraph, 'a14:m').flatMap((m) => poChildrenWith(m, 'm:oMathPara'));
  const side = own && mathParaSide(own);
  return side === 'centerGroup' ? 'center' : side;
}
