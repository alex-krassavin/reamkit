import type { DrawnPreset, PresetDrawing } from '@/core/drawingml/preset-pen';
import { ARROWS } from '@/core/drawingml/preset-arrows';
import { BANNERS } from '@/core/drawingml/preset-banners';
import { CALLOUTS } from '@/core/drawingml/preset-callouts';
import { FIGURES } from '@/core/drawingml/preset-figures';
import { ACTION_BUTTONS, FLOWCHART } from '@/core/drawingml/preset-flowchart';
import { MATH_SIGNS } from '@/core/drawingml/preset-math';
import { OUTLINES } from '@/core/drawingml/preset-outlines';
import { PresetBox } from '@/core/drawingml/preset-pen';
import { ROUND_ARROWS } from '@/core/drawingml/preset-round-arrows';

const DRAWINGS: ReadonlyMap<string, PresetDrawing> = new Map(
  Object.entries({
    ...FLOWCHART,
    ...ACTION_BUTTONS,
    ...ARROWS,
    ...ROUND_ARROWS,
    ...FIGURES,
    ...OUTLINES,
    ...CALLOUTS,
    ...MATH_SIGNS,
    ...BANNERS,
  }),
);

export const drawnPreset = (
  preset: string,
  w: number,
  h: number,
  adjust: ReadonlyMap<string, number>,
): DrawnPreset | null => DRAWINGS.get(preset)?.(new PresetBox(w, h, adjust)) ?? null;
