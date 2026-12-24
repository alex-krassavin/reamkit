/**
 * Verdana, Garamond and the like, for which we carry no face of their widths: the stand-in is set
 * as wide as a line of prose is in the face named, by one number a cut. A face that is not our
 * stand-in (the document's own, or one the caller gives) is as wide as it is.
 */
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FontAnswer, FontProvider } from '@/core/fonts/provider';
import type { TextLineItem } from '@/layout/page-doc';
import { FontRegistry, buildTrueType } from '@/core/font';
import { NO_FONT } from '@/core/fonts/provider';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { isSubstituteFace, resolveFamilyStyle } from '@/core/fonts/remote-fonts';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { PdfFile } from '@/pdf-reader/document';
import { extractPageText } from '@/pdf-reader/text';

/** A face whose every letter is half an em wide, under a PostScript name. */
const face = (postScriptName: string): Uint8Array =>
  buildTrueType({
    family: postScriptName.split('-')[0]!,
    bold: false,
    italic: false,
    postScriptName,
    glyphs: [...'abcdefghijklmnopqrstuvwxyz'].map((c) => ({
      codePoints: [c.codePointAt(0)!],
      outline: [
        { op: 'move' as const, x: 0.1, y: 0 },
        { op: 'line' as const, x: 0.4, y: 0 },
        { op: 'line' as const, x: 0.4, y: 0.5 },
        { op: 'close' as const },
      ],
      advance: 500,
    })),
    ascent: 800,
    descent: -200,
    fsType: 0,
  });

const inFont = (name: string): Uint8Array =>
  buildDocxFromBody(
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}"/><w:sz w:val="40"/></w:rPr>` +
      '<w:t>abcdefghij</w:t></w:r></w:p>',
  );

/** The width of ten letters of 20 pt (100 pt in the face as it is), under every profile alike. */
function widthOf(name: string, drawnIn: string): number {
  const { flow } = Ream.parse(inFont(name));
  const widths = (['word', 'ream', 'libreoffice'] as const).map((layoutProfile) => {
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ regular: face(drawnIn) }),
      ...flowRenderOptions(flow),
      layoutProfile,
    });
    const line = laid.pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
    return line.line.tokens.reduce((sum, t) => sum + t.widthPt, 0);
  });
  expect(new Set(widths.map((w) => w.toFixed(6))).size).toBe(1);
  return widths[0]!;
}

describe('a face of its own widths', () => {
  it('sets the stand-in as wide as a line of prose is in it', () => {
    expect(widthOf('Verdana', 'Arimo-Regular')).toBeCloseTo(115.29, 6);
    expect(widthOf('Garamond', 'Tinos-Regular')).toBeCloseTo(96.84, 6);
    expect(widthOf('Constantia', 'Tinos-Regular')).toBeCloseTo(107.91, 6);
    expect(widthOf('Verdana', 'LiberationSans')).toBeCloseTo(115.29, 6);
  });

  it('leaves out the cuts one number does not help', () => {
    expect(widthOf('Tahoma', 'Arimo-Regular')).toBeCloseTo(100, 6);
    expect(resolveFamilyStyle('Tahoma').widthScales).toEqual({ bold: 1.0604 });
    expect(resolveFamilyStyle('Century Gothic').widthScales).toEqual({ regular: 1.0888 });
    expect(resolveFamilyStyle('Trebuchet MS').widthScales).toBeUndefined();
  });

  it('reads the whole name, whose last word may tell of another family', () => {
    const regular = (name: string): number | undefined =>
      resolveFamilyStyle(name).widthScales?.regular;
    expect(regular('Franklin Gothic Book')).toBe(0.9492);
    expect(regular('Franklin Gothic Medium')).toBe(0.9634);
    expect(regular('Franklin Gothic Heavy')).toBeUndefined();
    expect(regular('Rockwell Bold')).toBe(1.0345);
    expect(regular('Rockwell Extra Bold')).toBeUndefined();
    expect(resolveFamilyStyle('Rockwell Condensed')).toEqual({ key: 'arimo', widthScale: 0.82 });
    expect(regular('Verdana-Bold')).toBe(1.1529);
  });

  it('is a serif’s where the face has serifs', () => {
    expect(resolveFamilyStyle('Constantia').key).toBe('tinos');
    expect(resolveFamilyStyle('Perpetua').key).toBe('tinos');
  });

  it('is not laid on a face that is not the stand-in', () => {
    // The caller's own font for the whole document, Verdana itself or another.
    expect(widthOf('Verdana', 'Verdana')).toBeCloseTo(100, 6);
    expect(widthOf('Verdana', 'Corporate-Regular')).toBeCloseTo(100, 6);
    // A roman's number is against Tinos, and says nothing of Arimo.
    expect(widthOf('Garamond', 'Arimo-Regular')).toBeCloseTo(100, 6);
    expect(isSubstituteFace('Tinos-BoldItalic', 'tinos')).toBe(true);
    expect(isSubstituteFace('Tinos-BoldItalic', 'arimo')).toBe(false);
    expect(isSubstituteFace('Verdana-Bold', 'arimo')).toBe(false);
  });

  it('is not laid on the face the document embeds', () => {
    const { flow } = Ream.parse(inFont('Verdana'));
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ regular: face('Arimo-Regular') }),
      ...flowRenderOptions(flow),
      embeddedFonts: new Map([['verdana', FontRegistry.fromBytes({ regular: face('Verdana') })]]),
    });
    const line = laid.pages[0]!.commands.find((c): c is TextLineItem => c.type === 'line')!;
    expect(line.line.tokens.reduce((sum, t) => sum + t.widthPt, 0)).toBeCloseTo(100, 6);
  });

  it('is not laid on the face a provider answers by the name', async () => {
    const answer = (postScriptName: string): FontAnswer => ({
      kind: 'bytes',
      bytes: face(postScriptName),
      faceName: postScriptName,
      providerId: 'mine',
    });
    const mine = (has: boolean): FontProvider => ({
      id: 'mine',
      resolve: ({ family }) =>
        Promise.resolve(
          family === undefined ? answer('Arimo-Regular') : has ? answer('Verdana') : NO_FONT,
        ),
    });
    const width = async (has: boolean): Promise<number> => {
      const pdf = await Ream.parse(inFont('Verdana')).convert('pdf', {
        fontProviders: [mine(has)],
      });
      const file = PdfFile.parse(pdf);
      const runs = extractPageText(file, file.pages()[0]!);
      return Math.max(...runs.map((r) => r.endX)) - Math.min(...runs.map((r) => r.x));
    };
    expect(await width(true)).toBeCloseTo(100, 1);
    expect(await width(false)).toBeCloseTo(115.29, 1);
  });
});
