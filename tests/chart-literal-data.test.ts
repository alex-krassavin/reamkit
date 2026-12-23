// §21.2.2.122 `c:numLit` and §21.2.2.200 `c:strLit`: a chart's values and
// category names written in the chart itself rather than cached from cells.
// They hold the same c:ptCount and c:pt as c:numCache and c:strCache, and
// were read as no points at all: simple-monthly-budget.xlsx's two bars, named
// "Income" and "Expenses" in a c:strLit, were labelled 1 and 2.

import { describe, expect, it } from 'vitest';

import { parseChart } from '@/core/drawingml/chart-parser';
import { defaultColorResolver } from '@/core/drawingml/colors';

const C_NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const enc = new TextEncoder();

const chartOf = (group: string, axes = ''): string =>
  `<c:chartSpace ${C_NS}><c:chart><c:plotArea>${group}${axes}</c:plotArea></c:chart></c:chartSpace>`;

const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';

describe('chart data written in the chart (§21.2.2.122, §21.2.2.200)', () => {
  it('reads category names from a c:strLit and values from a c:numLit', () => {
    const chart = parseChart(
      enc.encode(
        chartOf(
          '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
            '<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Income</c:v></c:pt>' +
            '<c:pt idx="1"><c:v>Expenses</c:v></c:pt></c:strLit></c:cat>' +
            '<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/>' +
            '<c:pt idx="0"><c:v>5100</c:v></c:pt><c:pt idx="1"><c:v>3250.5</c:v></c:pt></c:numLit></c:val>' +
            '</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>',
          AXES,
        ),
      ),
      defaultColorResolver,
    );
    expect(chart?.categories).toEqual(['Income', 'Expenses']);
    expect(chart?.series[0]?.values).toEqual([5100, 3250.5]);
  });

  it('keeps a literal point count past the points it lists', () => {
    const chart = parseChart(
      enc.encode(
        chartOf(
          '<c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
            '<c:val><c:numLit><c:ptCount val="3"/><c:pt idx="1"><c:v>1</c:v></c:pt></c:numLit></c:val>' +
            '</c:ser></c:pieChart>',
        ),
      ),
      defaultColorResolver,
    );
    expect(chart?.series[0]?.values).toEqual([0, 1, 0]);
  });

  it('still prefers a reference cache where both are written', () => {
    const chart = parseChart(
      enc.encode(
        chartOf(
          '<c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f>' +
            '<c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>7</c:v></c:pt></c:numCache></c:numRef></c:val>' +
            '</c:ser></c:pieChart>',
        ),
      ),
      defaultColorResolver,
    );
    expect(chart?.series[0]?.values).toEqual([7]);
  });
});
