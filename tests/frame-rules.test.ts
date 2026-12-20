import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.3.1.24 w:pBdr and §17.3.1.31 w:shd on a text frame's paragraph — the
// rules and the shading as Word for Mac paints them around the frame (probes
// fn-fr5 bA–bF and fn-fr7 rA–rP, a frame 2880 tw wide at the margin's corner
// over Arial 11, within the 0.24 pt Word's PDFs are drawn on). The top and
// bottom rules lie inside the box, and the text keeps their depth and
// `w:space` off them; each side is ruled on its own; and the shading's sides
// reach 1.5 pt and the RIGHT rule's `w:space` past the text, on both sides.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const SHD = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
const BODY = `<w:p>${t(Array.from({ length: 60 }, (_, i) => `A${String(i + 1)} lorem ipsum`).join(' '))}</w:p>`;

type Side = 'top' | 'left' | 'bottom' | 'right';
/** One side's rule: its w:val, w:sz (eighths), w:space (pt) and colour. */
type Rule = readonly [val: string, sz: number, space: number, color?: string];
const pBdr = (rules: Partial<Record<Side, Rule>>): string =>
  `<w:pBdr>${(['top', 'left', 'bottom', 'right'] as const)
    .filter((side) => rules[side])
    .map((side) => {
      const [val, sz, space, color = '000000'] = rules[side]!;
      return `<w:${side} w:val="${val}" w:sz="${String(sz)}" w:space="${String(space)}" w:color="${color}"/>`;
    })
    .join('')}</w:pBdr>`;

/**
 * A frame 2880 tw wide at the margin's top-left with hSpace `hSpace`, of one
 * line, `h` its height rule ('' for auto), then a long paragraph beside it.
 */
const framed = (pPr: string, h = '', hSpace = 288): string =>
  `<w:p><w:pPr><w:framePr w:w="2880"${h ? ` w:h="1440" w:hRule="${h}"` : ''} w:wrap="around"` +
  `${hSpace ? ` w:hSpace="${String(hSpace)}"` : ''} w:hAnchor="margin" w:vAnchor="text" w:x="0" w:y="0"/>` +
  `${pPr}</w:pPr>${t('Frame text')}</w:p>${BODY}`;

interface Item {
  readonly type: string;
  readonly side?: Side;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly borderSizePt?: number;
  readonly borderColorHex?: string;
  readonly borderStyle?: string;
  readonly fillColorHex?: string;
  readonly baselineY?: number;
  readonly originX?: number;
  readonly line?: { readonly tokens: ReadonlyArray<{ kind: string; text?: string }> };
}

function itemsOf(body: string): ReadonlyArray<Item> {
  const flow = Ream.parse(buildDocxFromBody(body + SECT)).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands as unknown as ReadonlyArray<Item>;
}

const r2 = (v: number): number => Math.round(v * 100) / 100;

/** The rule a page draws on `side`, rounded to the hundredth. */
function rule(items: ReadonlyArray<Item>, side: Side): Partial<Item> | undefined {
  const b = items.find((c) => c.type === 'border' && c.side === side);
  if (!b) return undefined;
  return {
    x: r2(b.x),
    y: r2(b.y),
    width: r2(b.width),
    height: r2(b.height),
    borderSizePt: r2(b.borderSizePt!),
    borderColorHex: b.borderColorHex!,
    ...(b.borderStyle ? { borderStyle: b.borderStyle } : {}),
  };
}

/** The shading's fill, rounded to the hundredth. */
function shading(items: ReadonlyArray<Item>): Partial<Item> | undefined {
  const f = items.find((c) => c.type === 'fill' && c.fillColorHex?.toUpperCase() === 'D9D9D9');
  return f && { x: r2(f.x), y: r2(f.y), width: r2(f.width), height: r2(f.height) };
}

const textOf = (c: Item): string =>
  (c.line?.tokens ?? []).map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
/** The line that starts with `start`. */
const lineStarting = (items: ReadonlyArray<Item>, start: string): Item =>
  items.find((c) => c.type === 'line' && textOf(c).startsWith(start))!;

describe('a ruled text frame (§17.3.1.24 on a §17.3.1.11 frame)', () => {
  it('has its top and bottom rules inside its box, and its text below the top one', () => {
    // bB/rD: an exact box 72 pt tall, its top and bottom 3 pt rules 4 pt off
    // the text at its top and its foot, its side rules 1 pt outside it.
    const rules = pBdr({
      top: ['single', 24, 4],
      bottom: ['single', 24, 4],
      left: ['single', 8, 0],
      right: ['single', 8, 0],
    });
    const items = itemsOf(framed(rules, 'exact'));
    // The top and bottom rules run out to the side rules' outer edges.
    expect(rule(items, 'top')).toEqual({
      x: 69.56,
      y: 73.5,
      width: 148.88,
      height: 0,
      borderSizePt: 3,
      borderColorHex: '000000',
    });
    expect(rule(items, 'bottom')).toMatchObject({ x: 69.56, y: 142.5, width: 148.88 });
    // The side rules stand 1.5 pt out, cut to whole dots of Word's 300 dpi
    // grid, 1.44 (bA: Word's left rule 69.60 to 70.56), between them.
    expect(rule(items, 'left')).toMatchObject({
      x: 70.06,
      y: 75,
      width: 0,
      height: 66,
      borderSizePt: 1,
    });
    expect(rule(items, 'right')).toMatchObject({ x: 217.94, y: 75, height: 66 });
    // The text is the rule's 3 pt and its 4 pt space lower than unruled.
    const unruled = itemsOf(framed(SHD, 'exact'));
    const drop =
      lineStarting(items, 'Frame').baselineY! - lineStarting(unruled, 'Frame').baselineY!;
    expect(drop).toBeCloseTo(7, 6);
  });

  it('grows its auto box by its rules and their space, and shades between them', () => {
    // rA–rC: an auto box's text keeps 1 + 4 pt off each rule; the shading
    // runs between the rules, over the spaces, 1.44 + 3.84 pt past the text
    // (1.5 and 4 cut to whole dots; bC: Word's rule inner edge at 66.72).
    const unruled = shading(itemsOf(framed(SHD)))!;
    const sides = {
      top: ['single', 8, 4],
      bottom: ['single', 8, 4],
      left: ['single', 8, 4],
      right: ['single', 8, 4],
    } as const;
    const items = itemsOf(framed(pBdr(sides) + SHD));
    expect(shading(items)).toEqual({
      x: 66.72,
      y: 73,
      width: 154.56,
      height: r2(unruled.height! + 8),
    });
    expect(rule(items, 'top')!.y).toBe(72.5);
    expect(rule(items, 'bottom')!.y).toBe(r2(73 + unruled.height! + 8 + 0.5));
  });

  it('rules each side with its own rule, and keeps the text beside off its own side', () => {
    // rM: a red 3 pt top 2 pt off, a blue 1 pt left 6 pt off, a double of
    // three 0.75 pt lines 1 pt off at the foot, a green 2 pt right on it.
    const items = itemsOf(
      framed(
        pBdr({
          top: ['single', 24, 2, 'FF0000'],
          left: ['single', 8, 6, '0000FF'],
          bottom: ['double', 6, 1],
          right: ['single', 16, 0, '00FF00'],
        }) + SHD,
      ),
    );
    expect(rule(items, 'top')).toMatchObject({
      x: 63.56,
      y: 73.5,
      width: 155.88,
      borderSizePt: 3,
      borderColorHex: 'FF0000',
    });
    expect(rule(items, 'left')).toMatchObject({
      x: 64.06,
      borderSizePt: 1,
      borderColorHex: '0000FF',
    });
    expect(rule(items, 'right')).toMatchObject({
      x: 218.44,
      borderSizePt: 2,
      borderColorHex: '00FF00',
    });
    // The double's two 0.75 pt lines, 0.75 pt apart, each running between
    // the single side rules' outer edges (drawn in rings: ringRuleItems).
    const foot = items
      .filter((c) => c.type === 'border' && c.side === 'bottom')
      .sort((a, b) => a.y - b.y);
    expect(foot.map((c) => [c.x, c.width, c.borderSizePt])).toEqual([
      [63.56, 155.88, 0.75],
      [63.56, 155.88, 0.75],
    ]);
    expect(foot[1]!.y - foot[0]!.y).toBeCloseTo(1.5, 6);
    // The text beside keeps its 14.4 pt off the right rule's outer edge, as
    // the whole points lay it out.
    expect(lineStarting(items, 'A1').originX).toBeCloseTo(219.5 + 14.4, 6);
  });

  it("shades out to the right rule's space on both sides", () => {
    // rN, rO: rules 2 pt off on the left and 6 on the right shade 7.44 pt past
    // both sides (1.44 and 6, whole dots), past the left rule; 6 and 2 shade
    // 3.36 pt (1.44 and 1.92), short of it.
    const spaced = (left: number, right: number): string =>
      framed(
        pBdr({
          top: ['single', 8, 4],
          left: ['single', 8, left],
          bottom: ['single', 8, 4],
          right: ['single', 8, right],
        }) + SHD,
      );
    expect(shading(itemsOf(spaced(2, 6)))).toMatchObject({ x: 64.56, width: 158.88 });
    expect(shading(itemsOf(spaced(6, 2)))).toMatchObject({ x: 68.64, width: 150.72 });
  });

  it('rules only the sides it names', () => {
    // rJ: a top rule alone, hSpace 0: the rule 1.44 pt past the text each way,
    // no other, the shading no wider than the text, the text beside at its edge.
    const items = itemsOf(framed(pBdr({ top: ['single', 24, 4] }) + SHD, '', 0));
    expect(rule(items, 'top')).toMatchObject({ x: 70.56, y: 73.5, width: 146.88 });
    expect(['left', 'right', 'bottom'].map((side) => rule(items, side as Side))).toEqual([
      undefined,
      undefined,
      undefined,
    ]);
    expect(shading(items)).toMatchObject({ x: 72, y: 75, width: 144 });
    expect(lineStarting(items, 'A1').originX).toBeCloseTo(216, 6);
  });
});
