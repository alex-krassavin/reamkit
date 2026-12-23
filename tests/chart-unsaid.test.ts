// What a chart's part leaves out. Office 2007 writes no element whose value is its own
// default, off or out of the way; an absent one is on in a file of any other version, as
// Excel for Mac prints the same charts in a book of either (our probes ch12 and ch7a).

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import type { Chart } from '@/core/document-model';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { parseChart } from '@/core/drawingml/chart-parser';
import { defaultColorResolver } from '@/core/drawingml/colors';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const points = (values: ReadonlyArray<number | string>): string =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => (v === '' ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('');
interface Look {
  readonly kind?: string;
  readonly head?: string;
  readonly values?: ReadonlyArray<ReadonlyArray<number | string>>;
  readonly labels?: string;
  readonly before?: string;
  readonly after?: string;
  /** What its axes say of themselves beside where they stand. */
  readonly axis?: string;
  /** Whether it says that it has no title made up; said unless this is `false`. */
  readonly untitled?: boolean;
  /** The axis of its series, a surface's. */
  readonly series?: string;
}
const xmlOf = (look: Look): string => {
  const { kind = 'barChart', head = '<c:barDir val="col"/>', values = [[4, 3, 2]] } = look;
  const { labels = '', after = '', axis = '<c:delete val="0"/>' } = look;
  const before = `${look.before ?? ''}${look.untitled === false ? '' : '<c:autoTitleDeleted val="1"/>'}`;
  const round = kind.startsWith('pie');
  const series = values.map(
    (own, i) =>
      `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i + 1}</c:v></c:tx>` +
      `<c:cat><c:strLit>${points(['a', 'b', 'c'])}</c:strLit></c:cat><c:val><c:numLit>${points(own)}</c:numLit></c:val></c:ser>`,
  );
  const axes =
    `<c:catAx><c:axId val="1"/>${axis}<c:axPos val="b"/><c:crossAx val="2"/></c:catAx>` +
    `<c:valAx><c:axId val="2"/>${axis}<c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
  return (
    `<c:chartSpace ${NS}><c:chart>${before}<c:plotArea><c:${kind}>${round ? '' : head}${series.join('')}${labels}` +
    `${round ? '' : '<c:axId val="1"/><c:axId val="2"/>'}${look.series ? '<c:axId val="3"/>' : ''}</c:${kind}>${round ? '' : axes}${look.series ?? ''}</c:plotArea>${after}</c:chart></c:chartSpace>`
  );
};
const read = (look: Look, office2007: boolean, isWorkbook = true): Chart =>
  parseChart(strToU8(xmlOf(look)), defaultColorResolver, undefined, undefined, {
    office2007,
    isWorkbook,
  })!;
/** The same chart as a file of today has it, and one of Office 2007. */
const both = (look: Look): readonly [today: Chart, in2007: Chart] => [
  read(look, false),
  read(look, true),
];
const sceneOf = (chart: Chart, byLibreOffice = false) =>
  buildChartScene(chart, 400, 300, (text, sizePt) => text.length * sizePt * 0.5, {
    byLibreOffice,
  })!;
/** The columns, which begin where the axis is; keys of the legend are smaller. */
const columnsOf = (chart: Chart, byLibreOffice = false) =>
  sceneOf(chart, byLibreOffice).rects.filter((r) => r.h > 15);

describe('what a chart leaves unsaid', () => {
  it('is that its axes are there, which are deleted in a file of any other version', () => {
    const texts = (chart: Chart, byLibreOffice = false) =>
      sceneOf(chart, byLibreOffice).labels.map((label) => label.text);
    const [today, in2007] = both({ axis: '' });
    const [said] = both({});
    expect(today).toMatchObject({ catAxisDeleted: true, valAxisDeleted: true });
    expect(texts(today)).toEqual([]);
    // Its columns fill the plot, which keeps no room for labels.
    const least = (chart: Chart) => Math.min(...columnsOf(chart).map((column) => column.x));
    expect(least(today)).toBeLessThan(least(in2007));
    expect(in2007).not.toHaveProperty('catAxisDeleted');
    expect(texts(in2007)).toEqual(texts(said));
    expect(texts(in2007)).toEqual(expect.arrayContaining(['a', 'b', 'c', '0']));
  });

  it('is that they are there for LibreOffice whatever the version', () => {
    const [today] = both({ axis: '' });
    const [said] = both({});
    expect(sceneOf(today, true)).toEqual(sceneOf(said, true));
    // …but not where they say that they are deleted, by a value or without one.
    for (const axis of ['<c:delete val="1"/>', '<c:delete/>'])
      expect(sceneOf(both({ axis })[0], true).labels).toEqual([]);
  });

  it('is read of the axis of the series of a surface too', () => {
    const surface = (axis: string) =>
      both({
        kind: 'surface3DChart',
        values: [[1, 2, 3], [2, 3, 4]], // prettier-ignore
        head: '',
        axis: `<c:delete val="0"/>`,
        labels: '',
        before: '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/></c:view3D>',
        series: `<c:serAx><c:axId val="3"/>${axis}<c:axPos val="b"/><c:crossAx val="1"/></c:serAx>`,
      });
    const [today, in2007] = surface('');
    expect(today.surface?.seriesAxis?.deleted).toBe(true);
    expect(in2007.surface?.seriesAxis?.deleted).toBeUndefined();
    expect(sceneOf(today, true)).toEqual(sceneOf(surface('<c:delete val="0"/>')[0], true));
  });

  it('is that its bars turn white below zero, but not in Office 2007', () => {
    const colours = (chart: Chart) => columnsOf(chart).map((r) => r.fillHex);
    const [today, in2007] = both({ values: [[4, -3, 2], [1, 2, -3]] }); // prettier-ignore
    expect(colours(today).filter((hex) => hex === 'FFFFFF')).toHaveLength(2);
    expect(colours(in2007)).not.toContain('FFFFFF');
  });

  it('is a view square on, and 15 degrees up and 20 round in Office 2007', () => {
    const view = '<c:view3D><c:perspective val="30"/></c:view3D>';
    const [bars, bars2007] = both({ kind: 'bar3DChart', before: view });
    expect(bars.bar3D).toMatchObject({ rotX: 0, rotY: 0 });
    expect(bars2007.bar3D).toMatchObject({ rotX: 15, rotY: 20 });
    const [pie, pie2007] = both({ kind: 'pie3DChart', before: view });
    expect(pie.pie3D).toEqual({ rotX: 0, rotY: 0 });
    expect(pie2007.pie3D).toEqual({ rotX: 15, rotY: 0 });
  });

  it('is the view of Office 2007 in every file where the chart states none', () => {
    const [bars, bars2007] = both({ kind: 'bar3DChart' });
    expect(bars.bar3D).toMatchObject({ rotX: 15, rotY: 20 });
    expect(bars.bar3D).toEqual(bars2007.bar3D);
    const [pie, pie2007] = both({ kind: 'pie3DChart' });
    expect(pie.pie3D).toEqual({ rotX: 15, rotY: 0 });
    expect(pie.pie3D).toEqual(pie2007.pie3D);
  });

  it('is right angles in the view of a surface that states another thing, but not in Office 2007', () => {
    const view = '<c:view3D><c:perspective val="30"/></c:view3D>';
    const viewOf = (chart: Chart) => chart.surface!.view!;
    const [today, in2007] = both({ kind: 'surface3DChart', before: view });
    expect(viewOf(today)).toMatchObject({ rotX: 0, rotY: 0, rightAngles: true });
    expect(viewOf(in2007)).toMatchObject({ rotX: 15, rotY: 20, perspective: 30 });
    expect(viewOf(in2007)).not.toHaveProperty('rightAngles');
    // Without a view it is seen in perspective in both.
    const [bare, bare2007] = both({ kind: 'surface3DChart' });
    expect(viewOf(bare)).toMatchObject({ rotX: 15, rotY: 20, perspective: 30 });
    expect(viewOf(bare)).not.toHaveProperty('rightAngles');
    expect(viewOf(bare)).toEqual(viewOf(bare2007));
  });

  it('is the view of Office 2007 for LibreOffice, whatever the view states beside it', () => {
    const seen = (kind: string, before: string, byLibreOffice = true) =>
      sceneOf(both({ kind, before })[0], byLibreOffice);
    const some = '<c:view3D><c:perspective val="30"/></c:view3D>';
    for (const kind of ['bar3DChart', 'pie3DChart']) {
      const round = kind === 'pie3DChart' ? 0 : 20;
      const all = `<c:view3D><c:rotX val="15"/><c:rotY val="${round}"/></c:view3D>`;
      expect(seen(kind, some)).toEqual(seen(kind, all));
      expect(seen(kind, some, false)).not.toEqual(seen(kind, all, false));
    }
    // An angle that is stated stays, a zero too.
    const low = '<c:view3D><c:rotX val="0"/></c:view3D>';
    const lowAll = '<c:view3D><c:rotX val="0"/><c:rotY val="20"/></c:view3D>';
    expect(seen('bar3DChart', low)).toEqual(seen('bar3DChart', lowAll));
  });

  it('is a frame with round corners, square in one of Office 2007 and for LibreOffice', () => {
    const [today, in2007] = both({});
    const cornerOf = (chart: Chart, byLibreOffice = false) =>
      sceneOf(chart, byLibreOffice).background!.cornerPt;
    expect(cornerOf(today)).toBe(10);
    expect(cornerOf(in2007)).toBeUndefined();
    expect(cornerOf(today, true)).toBeUndefined();
    // No rounder than its shorter side is long.
    const narrow = buildChartScene(today, 12, 300, () => 1)!;
    expect(narrow.background!.cornerPt).toBe(6);
  });

  it('are ticks across its axes, and outside alone in one of Office 2007', () => {
    const [today, in2007] = both({});
    expect(today.valAxisMarks).toEqual({ major: 'cross', minor: 'cross' });
    expect(today.catAxisMarks).toEqual({ major: 'cross', minor: 'cross' });
    expect(in2007.valAxisMarks).toEqual({ major: 'out' });
    expect(in2007.catAxisMarks).toEqual({ major: 'out' });
  });

  it('is a title over the plot, and above it in one of Office 2007 and for LibreOffice', () => {
    const title = '<c:title><c:tx><c:rich><a:p><a:r><a:t>Rain</a:t></a:r></a:p></c:rich></c:tx></c:title>'; // prettier-ignore
    const [today, in2007] = both({ before: title });
    const top = (chart: Chart, byLibreOffice = false) =>
      Math.max(...columnsOf(chart, byLibreOffice).map((column) => column.y + column.h));
    expect(today.overlaid).toEqual({ title: true });
    expect(in2007).not.toHaveProperty('overlaid');
    // Of a document and a deck it is not known yet.
    expect(read({ before: title }, false, false)).not.toHaveProperty('overlaid');
    // The plot is as high as without one.
    expect(top(today)).toBe(top(both({})[0]));
    expect(top(in2007)).toBeLessThan(top(today) - 10);
    expect(top(today, true)).toBe(top(in2007, true));
    // One that says where it is is there, whatever the version.
    for (const [val, over] of [
      ['0', false],
      ['1', true],
    ] as const) {
      // prettier-ignore
      const said = title.replace('</c:title>', `<c:overlay val="${val}"/></c:title>`);
      for (const chart of both({ before: said }))
        expect(top(chart, true) > top(in2007, true)).toBe(over);
    }
  });

  it('is no title, but in one of Office 2007 the name of its one series', () => {
    const titled = (look: Look) => both({ ...look, untitled: false }).map((chart) => chart.title);
    expect(titled({})).toEqual([undefined, 'S1']);
    const [, in2007] = both({ untitled: false });
    expect(sceneOf(in2007).labels.map((label) => label.text)).toContain('S1');
    // Its own words decide, whatever the version.
    const said = (val: string) => titled({ before: `<c:autoTitleDeleted val="${val}"/>` });
    expect(said('0')).toEqual(['S1', 'S1']);
    expect(said('1')).toEqual([undefined, undefined]);
    // Of several series none gives its name, but the first of a pie, which shows that one alone.
    const values = [[4, 3, 2], [1, 2, 3]]; // prettier-ignore
    expect(titled({ values })).toEqual([undefined, undefined]);
    expect(titled({ values, kind: 'pieChart' })).toEqual([undefined, 'S1']);
  });

  it('is a legend over the plot, and beside it in one of Office 2007 and for LibreOffice', () => {
    const legend = '<c:legend><c:legendPos val="r"/></c:legend>';
    const [today, in2007] = both({ after: legend });
    const right = (chart: Chart, byLibreOffice = false): number =>
      Math.max(...columnsOf(chart, byLibreOffice).map((r) => r.x + r.w));
    expect(today.overlaid).toEqual({ legend: true });
    expect(in2007.overlaid).toBeUndefined();
    const [bare] = both({});
    expect(right(today)).toBeCloseTo(right(bare), 6);
    expect(right(in2007)).toBeLessThan(right(bare) - 10);
    expect(right(today, true)).toBeLessThan(right(bare, true) - 10);
    // One that says so lies over the plot in either.
    const [said] = both({ after: legend.replace('</c:legend>', '<c:overlay/></c:legend>') });
    expect(right(said, true)).toBeCloseTo(right(bare, true), 6);
  });

  it('are points of a colour each, and of one in Office 2007 and for LibreOffice', () => {
    const hexes = (chart: Chart, byLibreOffice = false): number => {
      const { rects, wedges } = sceneOf(chart, byLibreOffice);
      return new Set([...rects, ...wedges].map((part) => part.fillHex)).size;
    };
    for (const look of [{}, { kind: 'pieChart' }]) {
      const [today, in2007] = both(look);
      expect(hexes(today)).toBe(3);
      expect(hexes(in2007)).toBe(1);
      expect(hexes(today, true)).toBe(1);
    }
    // Of two series each has its own; a stock chart has no such element.
    const [two] = both({ values: [[4, 3, 2], [1, 2, 3]] }); // prettier-ignore
    expect(hexes(two)).toBe(2);
    expect(both({ kind: 'stockChart', head: '' })[0].undrawn).toBeUndefined();
    expect(both({ kind: 'lineChart', head: '' })[0].undrawn).toEqual(['oneColorLine']);
  });

  it('are the parts of its labels, and none but the stated in Office 2007', () => {
    const labels = '<c:dLbls><c:showVal val="1"/></c:dLbls>';
    const [today, in2007] = both({ labels });
    const texts = (chart: Chart) => sceneOf(chart).labels.map((l) => l.text);
    expect(texts(today)).toContain('S1, a, 4');
    expect(texts(in2007)).toContain('4');
    expect(texts(in2007).join()).not.toContain('S1');
    // A key beside each is among them, and is not drawn.
    expect(today.undrawn).toEqual(['labelKeys']);
    expect(in2007.undrawn).toBeUndefined();
    const [off] = both({ labels: '<c:dLbls><c:delete val="1"/></c:dLbls>' });
    expect(texts(off).join()).not.toContain('S1');
    expect(off.undrawn).toBeUndefined();
  });

  it('is a line that falls to zero where it has no value, and breaks there in Office 2007', () => {
    const [today, in2007] = both({ kind: 'lineChart', head: '', values: [[4, '', 2]] });
    expect(today.dispBlanksAs).toBeUndefined();
    expect(in2007.dispBlanksAs).toBe('gap');
    expect(in2007.series[0]!.blanks).toEqual([1]);
  });
});
