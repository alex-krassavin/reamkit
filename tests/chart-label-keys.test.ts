// §21.2.2.184 c:showLegendKey — the key of the legend beside a data label. The places
// are Excel for Mac's, from its prints of our probes ch12 (a file that says nothing of
// it), ch21 and ch23, and LibreOffice's, from its print of ch27.

import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import type { ChartLabel } from '@/core/drawingml/chart-geometry';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const width = (t: string, sizePt = 10): number => t.length * sizePt * 0.5;
const SIZE = [250, 220] as const;

const flag = (tag: string, on: boolean): string => `<c:show${tag} val="${on ? 1 : 0}"/>`;
interface Says {
  readonly key?: boolean | null;
  readonly value?: boolean;
  readonly head?: string;
}
/** What stands in a `c:dLbls` or a `c:dLbl`; `key: null` says nothing of one. */
const says = ({ key = true, value = true, head = '' }: Says = {}): string =>
  `${head}${key === null ? '' : flag('LegendKey', key)}${flag('Val', value)}` +
  `${flag('CatName', false)}${flag('SerName', false)}${flag('Percent', false)}` +
  flag('BubbleSize', false);
const sized = (sz: number, rot = 0): string =>
  `<c:txPr><a:bodyPr rot="${rot}"/><a:p><a:pPr><a:defRPr sz="${sz}"/></a:pPr></a:p></c:txPr>`;

const list = (tag: string, kind: string, values: ReadonlyArray<number | string>): string =>
  `<c:${tag}><c:${kind}Lit><c:ptCount val="${values.length}"/>` +
  `${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:${kind}Lit></c:${tag}>`;
interface Parts {
  readonly kind?: 'bar' | 'line' | 'area' | 'pie';
  readonly lying?: boolean;
  readonly labels?: string;
  readonly more?: string;
  readonly values?: ReadonlyArray<number>;
}
const xmlOf = ({
  kind = 'bar',
  lying = false,
  labels = says(),
  more = '',
  values = [3, 5, 4],
}: Parts) => {
  const isPie = kind === 'pie';
  const axis = (tag: string, id: number, pos: string): string =>
    `<c:${tag}><c:axId val="${id}"/><c:delete val="0"/><c:axPos val="${pos}"/><c:crossAx val="${3 - id}"/></c:${tag}>`;
  return (
    `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:${kind}Chart>` +
    (kind === 'bar'
      ? `<c:barDir val="${lying ? 'bar' : 'col'}"/><c:grouping val="clustered"/>`
      : '') +
    `<c:varyColors val="${isPie ? 1 : 0}"/><c:ser><c:idx val="0"/><c:order val="0"/>${more}` +
    `<c:dLbls>${labels}</c:dLbls>${list('cat', 'str', ['a', 'b', 'c'])}${list('val', 'num', values)}</c:ser>` +
    (isPie ? '' : '<c:axId val="1"/><c:axId val="2"/>') +
    `</c:${kind}Chart>` +
    (isPie ? '' : axis('catAx', 1, lying ? 'l' : 'b') + axis('valAx', 2, lying ? 'b' : 'l')) +
    '</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>'
  );
};
const read = (xml: string, office2007 = false): Chart =>
  parseChart(new TextEncoder().encode(xml), defaultColorResolver, undefined, {}, { office2007 })!;
const chartOf = (parts: Parts): Chart => read(xmlOf(parts));

/** The labels of the points, the first `n` of their words, in the order of the points. */
const labelsOf = (chart: Chart, words: ReadonlyArray<string>, plain = false) => {
  const scene = buildChartScene(chart, ...SIZE, width, { byLibreOffice: plain })!;
  return words.map((w) => scene.labels.filter((l) => l.text === w).at(-1)!);
};
const VALUES = ['3', '5', '4'];
const startOf = (l: ChartLabel): number => {
  const w = width(l.text, l.sizePt);
  return l.x - (l.align === 'center' ? w / 2 : l.align === 'right' ? w : 0);
};
/** A square key: its left, its side, and how far its middle is over the words' baseline. */
const squareOf = (l: ChartLabel) => {
  const [key] = l.ground!.rects;
  return { left: key!.x, side: key!.w, rise: key!.y + key!.h / 2 - l.y, hex: key!.fillHex };
};
/** The line of a line's key: its left, its length and its height over the baseline. */
const lineOf = (l: ChartLabel) => {
  const [[x0, y0], [x1]] = l.ground!.polylines[0]!.points as [[number, number], [number, number]];
  return { left: x0, long: x1 - x0, rise: y0 - l.y };
};
/** How much further right a label's words begin than where it has no key. */
const shiftOf = (parts: Parts, plain = false): ReadonlyArray<number> => {
  const without = labelsOf(chartOf({ ...parts, labels: says({ key: false }) }), VALUES, plain);
  return labelsOf(chartOf(parts), VALUES, plain).map((l, i) => startOf(l) - startOf(without[i]!));
};

describe('the key of the legend beside a data label', () => {
  it('is a square before the words of a column, and both stand in its middle', () => {
    for (const l of labelsOf(chartOf({}), VALUES)) {
      const key = squareOf(l);
      expect(key.side).toBeCloseTo(5.49, 1);
      expect(startOf(l) - key.left).toBeCloseTo(10.04, 1);
      expect(key.rise).toBeCloseTo(3.9, 1);
    }
    for (const shift of shiftOf({})) expect(shift).toBeCloseTo(13.07 / 2, 1);
  });

  it('is the line of a line, 19.2 pt long in words of 10, and begins where they would', () => {
    const parts: Parts = { kind: 'line', values: [3, 5, 4, 1] };
    const labels = labelsOf(chartOf(parts), VALUES);
    for (const l of labels) expect(lineOf(l).long).toBeCloseTo(19.2, 6);
    for (const shift of shiftOf(parts)) expect(shift).toBeCloseTo(25.45, 1);
    // Above its point, half of its room to either side.
    const above: Parts = { ...parts, labels: says({ head: '<c:dLblPos val="t"/>' }) };
    const [first] = labelsOf(chartOf(above), VALUES);
    expect(startOf(first!) - lineOf(first!).left).toBeCloseTo(26.07 - 2.69, 1);
  });

  it('grows with the words', () => {
    const labels = says({ head: sized(1400) });
    const [column] = labelsOf(chartOf({ labels }), VALUES);
    expect(squareOf(column!).side).toBeCloseTo(7.69, 1);
    const [line] = labelsOf(chartOf({ kind: 'line', labels }), VALUES);
    expect(lineOf(line!).long).toBeCloseTo(26.88, 6);
  });

  it('stands 6.5 pt from where the words of a lying bar would begin', () => {
    const parts: Parts = { lying: true };
    for (const shift of shiftOf(parts)) expect(shift).toBeCloseTo(16.5, 1);
    const [l] = labelsOf(chartOf(parts), VALUES);
    expect(startOf(l!) - squareOf(l!).left).toBeCloseTo(16.5 - 6.48, 1);
  });

  it('is in the colour of its slice, or of its point', () => {
    const pie = chartOf({ kind: 'pie' });
    const scene = buildChartScene(pie, ...SIZE, width)!;
    const slices = scene.wedges.map((w) => w.fillHex);
    expect(new Set(slices).size).toBe(3);
    expect(labelsOf(pie, VALUES).map((l) => squareOf(l).hex)).toEqual(slices);
    const red =
      '<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>';
    const bars = labelsOf(chartOf({ more: red }), VALUES).map((l) => squareOf(l).hex);
    expect(bars[1]).toBe('FF0000');
    expect(bars[0]).not.toBe('FF0000');
  });

  it('is held inside the chart with its words', () => {
    const [, , l] = labelsOf(chartOf({ kind: 'line', values: [3, 5, 4], labels: says({ head: sized(3000) }) }), VALUES); // prettier-ignore
    expect(startOf(l!) + width('4', 30)).toBeLessThanOrEqual(SIZE[0] - 3.4);
    expect(lineOf(l!).left + lineOf(l!).long).toBeLessThan(startOf(l!));
  });

  it('turns with the words', () => {
    // A quarter against the clock: the key is under the words' first letter.
    const labels = says({ head: sized(1000, -5400000) });
    const [l] = labelsOf(chartOf({ labels }), VALUES);
    const { left, side } = squareOf(l!);
    const [key] = l!.ground!.rects;
    expect(l!.rotationDeg).toBe(90);
    expect(left + side / 2 - l!.x).toBeCloseTo(-3.9, 1);
    expect(l!.y - 2.5 - (key!.y + side)).toBeCloseTo(10.04 - 5.49, 1);
  });

  it('is shown by a file of today that says nothing of it, and not by one of Office 2007', () => {
    const xml = xmlOf({ labels: says({ key: null }) });
    expect(labelsOf(read(xml), VALUES)[0]!.ground?.rects).toHaveLength(1);
    expect(labelsOf(read(xml, true), VALUES)[0]!.ground).toBeUndefined();
  });

  it('may be of one point alone, and beside words that were typed', () => {
    const typed = '<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Typed</a:t></a:r></a:p></c:rich></c:tx>';
    const one = (head: string): string =>
      `<c:dLbl><c:idx val="1"/>${says({ head })}</c:dLbl>${says({ key: false })}`;
    const keys = (labels: string, words: ReadonlyArray<string>) =>
      labelsOf(chartOf({ labels }), words).map((l) => l.ground?.rects.length ?? 0);
    expect(keys(one(''), VALUES)).toEqual([0, 1, 0]);
    expect(keys(one(typed), ['3', 'Typed', '4'])).toEqual([0, 1, 0]);
  });

  it('that is all a label shows is not drawn, and told of', () => {
    const alone = chartOf({ labels: says({ value: false }) });
    expect(alone.undrawn).toEqual(['labelKeys']);
    expect(chartOf({}).undrawn).toBeUndefined();
  });

  it('is still asked for in a copy', () => {
    const copy = (parts: Parts) => chartSpaceXml(chartOf(parts));
    expect(copy({})).toContain('<c:showLegendKey val="1"/>');
    expect(read(copy({})).dataLabels!.showLegendKey).toBe(true);
    expect(copy({ labels: says({ key: false }) })).not.toContain('<c:showLegendKey val="1"/>');
  });
});

describe('the key beside a data label, followed as LibreOffice has it', () => {
  it('is a square of 0.6 of the size, a millimetre before the words', () => {
    for (const l of labelsOf(chartOf({}), VALUES, true)) {
      const key = squareOf(l);
      expect(key.side).toBeCloseTo(6, 6);
      expect(startOf(l) - key.left - key.side).toBeCloseTo(2.83, 2);
      expect(key.rise).toBeCloseTo(2.1, 6);
    }
    for (const shift of shiftOf({}, true)) expect(shift).toBeCloseTo((6 + 2.83) / 2, 2);
  });

  it('is a line of 8 mm whatever the size', () => {
    for (const sz of [1000, 1800]) {
      const labels = says({ head: sized(sz) });
      const [l] = labelsOf(chartOf({ kind: 'line', labels }), VALUES, true);
      expect(lineOf(l!).long).toBeCloseTo(22.68, 2);
    }
  });
});
