// A face whose kerning pairs are known to the unit, for the tests of what is kerned and what is not.

import type { BuiltFace } from '@/core/font';
import { buildTrueType } from '@/core/font';

const BAR: BuiltFace['glyphs'][number]['outline'] = [
  { op: 'move', x: 0.1, y: 0 },
  { op: 'line', x: 0.5, y: 0 },
  { op: 'line', x: 0.5, y: 0.7 },
  { op: 'close' },
];

/** A and V 600 wide, 100 nearer each other side by side; a blank 40 nearer an A. */
export const PAIRS_FACE = buildTrueType({
  family: 'Pairs',
  bold: false,
  italic: false,
  postScriptName: 'Pairs',
  glyphs: [
    { codePoints: [0x20], outline: [], advance: 250 },
    { codePoints: [0x41], outline: BAR, advance: 600 },
    { codePoints: [0x56], outline: BAR, advance: 600 },
  ],
  kerning: [
    { left: 0x41, right: 0x56, value: -100 },
    { left: 0x56, right: 0x41, value: -100 },
    { left: 0x56, right: 0x20, value: -30 },
    { left: 0x20, right: 0x41, value: -40 },
  ],
  ascent: 800,
  descent: -200,
  fsType: 0,
});
