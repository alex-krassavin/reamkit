// §21.2.2.159 `c:roundedCorners` — the frame of a chart with its corners rounded.

import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { chartFaults } from './fixtures/chart-schema';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { Chart } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { buildChartScene } from '@/core/drawingml/chart-geometry';
import { rectOutline } from '@/core/drawingml/chart-outlines';
import { parseChart } from '@/core/drawingml/chart-parser';
import { sceneAtScale } from '@/core/drawingml/chart-scale';
import { chartSpaceXml } from '@/core/drawingml/chart-serializer';
import { defaultColorResolver } from '@/core/drawingml/colors';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const xmlOf = (corners: string): string =>
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}">${corners}<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:varyColors val="0"/>` +
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="1"><c:v>9</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '</c:barChart></c:plotArea></c:chart></c:chartSpace>';
const ROUND = '<c:roundedCorners val="1"/>';
const SQUARE = '<c:roundedCorners val="0"/>';
const read = (corners: string): Chart => parseChart(strToU8(xmlOf(corners)), defaultColorResolver)!;

describe('the corners of a chart', () => {
  it('are quarters of a circle 10 pt round, as Excel prints them', () => {
    const scene = buildChartScene(read(ROUND), 250, 220, () => 5)!;
    const { segments } = rectOutline(scene.background!);
    const ops = segments.map((s) => s.op).join(' ');
    expect(ops).toBe('move line cubic line cubic line cubic line cubic close');
    // The arms of its print: 56852 of 127000 EMU from the corner.
    const [first] = segments.filter((s) => s.op === 'cubic');
    const { x1, y1, x2, y2, x, y } = first as unknown as Record<string, number>;
    const near = [x1! - 240, y1!, x2! - 240, y2!, x!, y!];
    [5.523, 0, 10, 4.477, 250, 10].forEach((v, i) => expect(near[i]).toBeCloseTo(v, 2));
    expect(sceneAtScale(scene, 0.5).background!.cornerPt).toBe(5);
  });

  it('are square where it says so', () => {
    const scene = buildChartScene(read(SQUARE), 250, 220, () => 5)!;
    const ops = rectOutline(scene.background!).segments.map((s) => s.op);
    expect(ops.join(' ')).toBe('move line line line close');
  });

  it('are rounded in HTML', async () => {
    const drawing =
      '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      `<wp:extent cx="2540000" cy="2540000"/><wp:docPr id="1" name="c"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${C}">` +
      `<c:chart xmlns:c="${C}" r:id="rId7"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const htmlOf = async (corners: string): Promise<string> => {
      const docx = buildDocxFromBody(drawing, { charts: { rId7: xmlOf(corners) } });
      return new TextDecoder().decode(await Ream.parse(docx).convert('html'));
    };
    expect(await htmlOf(ROUND)).toContain('<rect x="0" y="0" width="200" height="200" rx="10"');
    expect(await htmlOf(SQUARE)).not.toContain(' rx=');
  });

  it('are written back as they were read', () => {
    for (const corners of [ROUND, SQUARE]) {
      const xml = chartSpaceXml(read(corners));
      expect(chartFaults(xml)).toEqual([]);
      expect(xml).toContain(corners);
    }
  });
});
