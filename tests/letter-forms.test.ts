/**
 * [MS-DOCX] `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets`, `w14:cntxtAlts`: a run of a Word
 * document may ask its face for other forms of its letters and figures. None is drawn. It is told
 * of where a character of the run would look otherwise for it in the face the run names, and a
 * written copy asks for the same. Which characters do was read from the faces Word comes with.
 */
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';
import { letterFormsXml, readLetterForms } from '@/word/letter-forms';

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const FIGURES = 'figures asked for in another form or width are drawn as the font has them';
const SETS = 'letters asked for from a stylistic set are drawn in their usual form';
const VARYING = 'letters that may vary with their neighbours are drawn all alike';

const run = (face: string, text: string, forms: string): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/>${forms}</w:rPr><w:t>${text}</w:t></w:r>`;
const document = (...runs: ReadonlyArray<string>): Uint8Array =>
  buildDocxFromBody(`<w:p ${W14}>${runs.join('')}</w:p>`);
const told = (file: Uint8Array): Array<string> =>
  Ream.parse(file)
    .losses.filter(({ detail }) => [FIGURES, SETS, VARYING].includes(detail))
    .map(({ severity, feature, detail }) => {
      expect([severity, feature]).toEqual(['degraded', 'text']);
      return detail;
    });
const toldOf = (face: string, text: string, forms: string): Array<string> =>
  told(document(run(face, text, forms)));

const figures = (val: string): string => `<w14:numForm w14:val="${val}"/>`;
const widths = (val: string): string => `<w14:numSpacing w14:val="${val}"/>`;
const set = (id: number, more = ''): string =>
  `<w14:stylisticSets><w14:styleSet w14:id="${id}"${more}/></w14:stylisticSets>`;

describe('the forms of letters and figures a run asks its face for', () => {
  it('are told of where the run holds figures its face has otherwise', () => {
    expect(toldOf('Calibri', '1990', figures('oldStyle'))).toEqual([FIGURES]);
    expect(toldOf('Calibri', '1990', widths('proportional'))).toEqual([FIGURES]);
    expect(toldOf('Candara', '1990', figures('lining'))).toEqual([FIGURES]);
    expect(toldOf('Constantia', '1990', widths('tabular'))).toEqual([FIGURES]);
  });

  it('are not told of without a figure, nor where the face draws them so unasked', () => {
    expect(toldOf('Calibri', 'the year', figures('oldStyle'))).toEqual([]);
    expect(toldOf('Calibri', '1990', figures('lining') + widths('tabular'))).toEqual([]);
    expect(toldOf('Candara', '1990', figures('oldStyle') + widths('proportional'))).toEqual([]);
    expect(toldOf('Calibri', '1990', figures('default') + widths('default'))).toEqual([]);
    // Consolas has old-style figures and no narrower ones; Verdana has neither.
    expect(toldOf('Consolas', '1990', figures('oldStyle'))).toEqual([FIGURES]);
    expect(toldOf('Consolas', '1990', widths('proportional'))).toEqual([]);
    expect(toldOf('Verdana', '1990', figures('oldStyle'))).toEqual([]);
  });

  it('are told of for a stylistic set by the letters it holds', () => {
    expect(toldOf('Calibri', 'legend', set(4))).toEqual([SETS]);
    expect(toldOf('Calibri', 'letter', set(4))).toEqual([]);
    expect(toldOf('Calibri', 'legend', set(5))).toEqual([]);
    expect(toldOf('Calibri', 'legend', set(4, ' w14:val="0"'))).toEqual([]);
    expect(toldOf('Gabriola', 'Title', set(6))).toEqual([SETS]);
  });

  it('are told of for letters that vary with their neighbours', () => {
    expect(toldOf('Gabriola', 'party', '<w14:cntxtAlts/>')).toEqual([VARYING]);
    expect(toldOf('Gabriola', 'party', '<w14:cntxtAlts w14:val="0"/>')).toEqual([]);
    expect(toldOf('Calibri', 'party', '<w14:cntxtAlts/>')).toEqual([]);
  });

  it('are told of once each, by a style’s word too', () => {
    const twice = run('Calibri', '1', figures('oldStyle')) + run('Arial', '2', figures('oldStyle'));
    expect(told(document(twice, run('Arial', 'Il', set(1))))).toEqual([FIGURES, SETS]);
    const stylesXml =
      `<w:style ${W14} w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>` +
      `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>${figures('oldStyle')}${set(4)}</w:rPr></w:style>`;
    const styled = (rPr: string): Array<string> =>
      told(
        buildDocxFromBody(`<w:p ${W14}><w:r><w:rPr>${rPr}</w:rPr><w:t>page 12</w:t></w:r></w:p>`, {
          stylesXml,
        }),
      );
    expect(styled('')).toEqual([FIGURES, SETS]);
    // The run states one of them otherwise, and the rest stands.
    expect(styled(figures('default'))).toEqual([SETS]);
  });

  it('stand in a written copy', async () => {
    const forms =
      '<w14:ligatures w14:val="standard"/><w14:numForm w14:val="oldStyle"/>' +
      '<w14:numSpacing w14:val="proportional"/><w14:stylisticSets><w14:styleSet w14:id="4"/>' +
      '</w14:stylisticSets><w14:cntxtAlts/>';
    const copy = await Ream.parse(document(run('Calibri', 'page 12', forms))).convert('docx');
    expect(strFromU8(unzipSync(copy)['word/document.xml']!)).toContain(`${forms}</w:rPr>`);
    expect(told(copy)).toEqual([FIGURES, SETS]);
  });

  it('are read as they are written', () => {
    const none = { figures: 'default', figureWidths: 'default', sets: [], contextual: false };
    expect(letterFormsXml(undefined)).toBe('');
    expect(letterFormsXml(none as Parameters<typeof letterFormsXml>[0])).toBe(
      '<w14:numForm w14:val="default"/><w14:numSpacing w14:val="default"/>' +
        '<w14:stylisticSets></w14:stylisticSets><w14:cntxtAlts w14:val="0"/>',
    );
    expect(readLetterForms({ 'w14:numForm': { '@_w14:val': 'roman' } })).toBeUndefined();
    const ids = ['1', '20', '0', '21', 'x'].map((id) => ({ '@_w14:id': id }));
    expect(readLetterForms({ 'w14:stylisticSets': { 'w14:styleSet': ids } })).toEqual({
      sets: [1, 20],
    });
  });
});
