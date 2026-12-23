/**
 * §21.1.2.3.1 `a:cs`: the face of a slide's Hebrew, Arabic, Thai and Indic
 * letters, which a run names beside its Latin one, and which an Office theme
 * names by script.
 */
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import type { Run } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';
import { resolveFamilyStyle } from '@/core/fonts/remote-fonts';

const SHALOM = '\u05e9\u05dc\u05d5\u05dd';
const SALAM = '\u0633\u0644\u0627\u0645';
const SAWASDEE = '\u0e2a\u0e27\u0e31\u0e2a\u0e14\u0e35';

/** A theme as Office writes it: its complex-script slots empty, a face for each script beside them. */
const OFFICE_FONTS =
  '<a:fontScheme name="t"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/>' +
  '<a:cs typeface=""/><a:font script="Hebr" typeface="Times New Roman"/>' +
  '<a:font script="Arab" typeface="Times New Roman"/></a:majorFont><a:minorFont>' +
  '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>' +
  '<a:font script="Hebr" typeface="Arial"/><a:font script="Thai" typeface="Cordia New"/>' +
  '</a:minorFont></a:fontScheme>';

const FACES = '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>';

const box = (text: string, rPr = ''): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="5486400" cy="914400"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>' +
  `<a:p><a:r><a:rPr lang="he-IL">${rPr}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;

/** Each run of a document's shapes, with the faces its text is set in. */
function facesOf(flow: FlowDoc): Array<[string, string | undefined]> {
  const runs: Array<Run> = [];
  const take = (value: unknown): void => {
    if (Array.isArray(value)) value.forEach(take);
    else if (value !== null && typeof value === 'object') {
      if ('runs' in value && Array.isArray(value.runs)) runs.push(...(value.runs as Array<Run>));
      else Object.values(value).forEach(take);
    }
  };
  take(flow.body);
  // A slide opens on an empty line of its own, which states no face.
  return runs
    .filter((r) => r.properties.fontFamily?.ascii)
    .map((r) => [r.text, r.properties.fontFamily?.ascii]);
}

const slide = (
  text: string,
  { rPr, level = FACES, fonts = OFFICE_FONTS }: { rPr?: string; level?: string; fonts?: string },
): Array<[string, string | undefined]> =>
  facesOf(
    Ream.parse(
      buildPptx([box(text, rPr)], {
        layoutMaster: { themeFonts: fonts },
        defaultTextStyle: `<a:lvl1pPr><a:defRPr sz="1800">${level}</a:defRPr></a:lvl1pPr>`,
      }),
    ).flow,
  );

describe("the face of a slide's complex-script text", () => {
  it("is the one the theme names for the letters' script", () => {
    expect(slide(SHALOM, {})).toEqual([[SHALOM, 'Arial']]);
    expect(slide(SAWASDEE, {})).toEqual([[SAWASDEE, 'Cordia New']]);
    const major = FACES.replaceAll('+mn', '+mj');
    expect(slide(SHALOM, { level: major })).toEqual([[SHALOM, 'Times New Roman']]);
  });

  it('is one of its own beside the Latin text and the digits of the run', () => {
    expect(slide(`${SHALOM}, ${SHALOM} abc 12 ${SHALOM}`, {})).toEqual([
      [`${SHALOM}, ${SHALOM} `, 'Arial'],
      ['abc 12 ', 'Calibri'],
      [SHALOM, 'Arial'],
    ]);
    // What stands before the first letter goes with it.
    expect(slide(`"${SHALOM}"`, {})).toEqual([[`"${SHALOM}"`, 'Arial']]);
  });

  it('is the one the run names, over its level, for these letters alone', () => {
    const rPr = '<a:latin typeface="Georgia"/><a:cs typeface="David"/>';
    expect(slide(`${SHALOM} abc`, { rPr })).toEqual([
      [`${SHALOM} `, 'David'],
      ['abc', 'Georgia'],
    ]);
  });

  it("is the theme's own complex-script face where it names one", () => {
    const fonts = OFFICE_FONTS.replaceAll('<a:cs typeface=""/>', '<a:cs typeface="Tahoma"/>');
    expect(slide(SHALOM, { fonts })).toEqual([[SHALOM, 'Tahoma']]);
  });

  it('stays the Latin one where nothing names another', () => {
    // The minor font names none for Arabic, and the run below names none at all.
    expect(slide(SALAM, {})).toEqual([[SALAM, 'Calibri']]);
    expect(slide(SHALOM, { level: '<a:latin typeface="+mn-lt"/>' })).toEqual([[SHALOM, 'Calibri']]);
    // No token stands for a face anywhere.
    expect(slide('abc', {})).toEqual([['abc', 'Calibri']]);
  });

  it("is read in a sheet's shape as well", () => {
    const shape =
      '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row>' +
      '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff>' +
      '<xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr>' +
      '<xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect">' +
      '<a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="he-IL">' +
      `<a:latin typeface="Georgia"/><a:cs typeface="David"/></a:rPr><a:t>${SHALOM} abc</a:t></a:r>` +
      '</a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>';
    const flow = Ream.parse(buildXlsx({ rows: [['x']], sheetShape: { rawAnchorXml: shape } })).flow;
    const faces = facesOf(flow);
    expect(faces).toContainEqual([`${SHALOM} `, 'David']);
    expect(faces).toContainEqual(['abc', 'Georgia']);
  });

  it('is drawn in a roman for the Hebrew faces of Windows that are one', () => {
    for (const name of ['David', 'FrankRuehl', 'Narkisim'])
      expect(resolveFamilyStyle(name).key).toBe('tinos');
    for (const name of ['Miriam', 'Gisha', 'Aharoni'])
      expect(resolveFamilyStyle(name).key).toBe('arimo');
  });
});
