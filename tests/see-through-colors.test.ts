import { describe, expect, it } from 'vitest';

import type { PoNode } from '@/core/po-helpers';
import { defaultColorResolver, ownColorOfNode, resolveColorNode } from '@/core/drawingml/colors';
import { parseFill, parseGradient } from '@/core/drawingml/fill-parser';
import { shapeEffects } from '@/core/drawingml/shape-effects';

// §20.1.2.3.1 `a:alpha` — how opaque a colour is, and nothing of the colour itself.
// The page's white was mixed into it and taken out again, which lost the hue of a
// wholly clear stop and mixed it into every change of colour stated after it.

const el = (tag: string, attrs: Record<string, string>, ...kids: Array<PoNode>): PoNode => ({
  [tag]: kids,
  ':@': Object.fromEntries(Object.entries(attrs).map(([k, v]) => [`@_${k}`, v])),
});
const mod = (name: string, val: number): PoNode => el(`a:${name}`, { val: String(val) });
const rgb = (hex: string, ...mods: Array<PoNode>): PoNode => el('a:srgbClr', { val: hex }, ...mods);
const colors = defaultColorResolver;

describe('a colour that states how opaque it is', () => {
  it('is the same wherever among its changes it states that', () => {
    const darker = [mod('lumMod', 50000), mod('satMod', 80000)];
    const solid = ownColorOfNode(rgb('4F81BD', ...darker), colors);
    const first = ownColorOfNode(rgb('4F81BD', mod('alpha', 40000), ...darker), colors);
    const last = ownColorOfNode(rgb('4F81BD', ...darker, mod('alpha', 40000)), colors);
    expect([first, last]).toEqual([solid, solid]);
  });

  it('is still mixed with the page for who draws it solid', () => {
    expect(resolveColorNode(rgb('000000', mod('alpha', 50000)), colors)).toBe('808080');
  });

  it.each([
    ['a colour', rgb('C00000', mod('alpha', 30000)), 'C00000', 0.3],
    ['a nearly clear one', rgb('123456', mod('alpha', 5000)), '123456', 0.05],
    ['a preset', el('a:prstClr', { val: 'red' }, mod('alpha', 30000)), 'FF0000', 0.3],
    ['a system colour', el('a:sysClr', { val: 'windowText' }, mod('alpha', 30000)), '000000', 0.3],
  ])('fills a shape with %s and with no other', (_what, color, colorHex, alpha) => {
    const spPr = el('p:spPr', {}, el('a:solidFill', {}, color));
    expect(parseFill(spPr, colors)).toMatchObject({ kind: 'solid', colorHex, alpha });
  });

  it('keeps its hue in a stop that is wholly clear', () => {
    const stop = (pos: number, ...mods: Array<PoNode>): PoNode =>
      el('a:gs', { pos: String(pos) }, rgb('FF0000', ...mods));
    const fade = el(
      'a:gradFill',
      {},
      el('a:gsLst', {}, stop(0, mod('alpha', 0)), stop(100000)),
      el('a:lin', { ang: '0' }),
    );
    expect(parseGradient(fade, colors)?.stops).toEqual([
      { offset: 0, colorHex: 'FF0000', alpha: 0 },
      { offset: 1, colorHex: 'FF0000' },
    ]);
  });

  it('casts a shadow of its own colour', () => {
    const outer = el('a:outerShdw', { dist: '12700' }, rgb('C04020', mod('alpha', 10000)));
    const { shadow } = shapeEffects(
      el('p:spPr', {}, el('a:effectLst', {}, outer)),
      undefined,
      colors,
    );
    expect(shadow).toMatchObject({ colorHex: 'C04020', alpha: 0.1 });
  });
});
