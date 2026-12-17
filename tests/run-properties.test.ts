import { XMLParser } from 'fast-xml-parser';
import { describe, expect, it } from 'vitest';

import { eighthPtToPt, emuToPt, halfPtToPt, twipsToPt } from '@/core/ir';

import { parseRunProperties } from '@/word';

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  textNodeName: '#text',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
});

function parseRpr(inner: string): unknown {
  const xml = `<root xmlns:w="ns">${inner}</root>`;
  const tree = parser.parse(xml) as { root?: { 'w:rPr'?: unknown } };
  return tree.root?.['w:rPr'];
}

describe('parseRunProperties', () => {
  it('returns empty object when rPr is absent', () => {
    expect(parseRunProperties(parseRpr(''))).toEqual({});
  });

  it('treats a self-closing toggle as true', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:b/></w:rPr>'))).toEqual({ bold: true });
  });

  it('parses explicit val=false toggle', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:b w:val="false"/></w:rPr>'))).toEqual({
      bold: false,
    });
    expect(parseRunProperties(parseRpr('<w:rPr><w:i w:val="0"/></w:rPr>'))).toEqual({
      italic: false,
    });
  });

  it('parses italic, strike, font size, color together', () => {
    const rPr = parseRpr(
      '<w:rPr><w:i/><w:strike/><w:sz w:val="28"/><w:color w:val="ff0000"/></w:rPr>',
    );
    expect(parseRunProperties(rPr)).toEqual({
      italic: true,
      strike: true,
      fontSizePt: halfPtToPt(28),
      colorHex: 'FF0000',
    });
  });

  it('parses underline style', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:u w:val="single"/></w:rPr>'))).toEqual({
      underline: 'single',
    });
  });

  it('gives the underline its own colour (§17.3.2.40)', () => {
    // A themed colour is written alongside the resolved hex it stands for, so
    // reading `w:color` is enough. Ignored, Test_CharUnderlineThemeColor.docx
    // drew a gold rule under black text in black.
    expect(
      parseRunProperties(
        parseRpr('<w:rPr><w:u w:val="single" w:color="C49A00" w:themeColor="accent1"/></w:rPr>'),
      ),
    ).toEqual({ underline: 'single', underlineColorHex: 'C49A00' });
    // "auto" is the text's own colour, which is what an absent one means.
    expect(
      parseRunProperties(parseRpr('<w:rPr><w:u w:val="single" w:color="auto"/></w:rPr>')),
    ).toEqual({ underline: 'single' });
  });

  it('reads the capitals toggles (§17.3.2.5 / §17.3.2.33)', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:caps/></w:rPr>'))).toEqual({ caps: true });
    expect(parseRunProperties(parseRpr('<w:rPr><w:smallCaps/></w:rPr>'))).toEqual({
      smallCaps: true,
    });
    // §17.17.4 — an explicit off is off, not "inherit".
    expect(parseRunProperties(parseRpr('<w:rPr><w:caps w:val="0"/></w:rPr>'))).toEqual({
      caps: false,
    });
  });

  it('rejects malformed color values', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:color w:val="ZZZZZZ"/></w:rPr>'))).toEqual({});
  });

  it('§17.3.2.6 — `auto` is the automatic colour, and overrides the style', () => {
    // Not "inherit": a run that names it takes black back from a style that
    // lends it something else.
    // And it stays the AUTOMATIC colour, which Word sets white over a dark
    // background, where a stated 000000 stays black (issue #137).
    expect(parseRunProperties(parseRpr('<w:rPr><w:color w:val="auto"/></w:rPr>'))).toEqual({
      colorHex: '000000',
      colorAuto: true,
    });
    expect(parseRunProperties(parseRpr('<w:rPr><w:color w:val="000000"/></w:rPr>'))).toEqual({
      colorHex: '000000',
    });
  });

  it('parses rFonts ascii + hAnsi', () => {
    expect(
      parseRunProperties(parseRpr('<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>')),
    ).toEqual({
      fontFamily: { ascii: 'Arial', hAnsi: 'Arial' },
    });
  });

  // §17.3.2.26 — the slot a document points at instead of naming a font. Word
  // writes BOTH attributes on the same element, so the literal has to win; a
  // document that writes only the theme (414 of the corpus's docx) had no
  // family at all and came out in the default sans.
  it('resolves a font the run names by theme slot', () => {
    const theme = { major: { latin: 'Cambria' }, minor: { latin: 'Calibri', ea: 'Meiryo' } };
    expect(
      parseRunProperties(
        parseRpr(
          '<w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/></w:rPr>',
        ),
        theme,
      ),
    ).toEqual({ fontFamily: { ascii: 'Calibri', eastAsia: 'Meiryo' } });
    // The pointer wins over the literal beside it (§17.3.2.26; Word, on the
    // probe, set the theme's face), and one at a font the theme leaves empty
    // states the slot as '', which the cascade hands on unnamed.
    expect(
      parseRunProperties(
        parseRpr('<w:rPr><w:rFonts w:ascii="Verdana" w:asciiTheme="minorHAnsi"/></w:rPr>'),
        theme,
      ),
    ).toEqual({ fontFamily: { ascii: 'Calibri' } });
    expect(
      parseRunProperties(
        parseRpr('<w:rPr><w:rFonts w:cs="Tahoma" w:cstheme="minorBidi"/></w:rPr>'),
        theme,
      ),
    ).toEqual({ fontFamily: { cs: '' } });
    // …and with no theme part, a slot names nothing rather than itself.
    expect(
      parseRunProperties(parseRpr('<w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr>')),
    ).toEqual({});
  });

  it('parses style reference and vertical align', () => {
    expect(
      parseRunProperties(
        parseRpr('<w:rPr><w:rStyle w:val="Emphasis"/><w:vertAlign w:val="superscript"/></w:rPr>'),
      ),
    ).toEqual({ styleId: 'Emphasis', verticalAlign: 'superscript' });
  });

  it('reads the size a run is kerned from (§17.3.2.19), and kerning turned off', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:kern w:val="28"/></w:rPr>'))).toEqual({
      kerningMinPt: halfPtToPt(28),
    });
    expect(parseRunProperties(parseRpr('<w:rPr><w:kern w:val="0"/></w:rPr>'))).toEqual({
      kerningMinPt: 0,
    });
  });

  it('parses w:rtl toggle', () => {
    expect(parseRunProperties(parseRpr('<w:rPr><w:rtl/></w:rPr>'))).toEqual({ rtl: true });
    expect(parseRunProperties(parseRpr('<w:rPr><w:rtl w:val="false"/></w:rPr>'))).toEqual({
      rtl: false,
    });
  });

  // A property written twice, through the flat tree styles.xml and
  // numbering.xml are read into: there a bare element is '' rather than an
  // empty object, and a bare on/off one still says "on" after an "off".
  // tdf102466.docx gives a bullet's font in two `w:rFonts`, and Word takes
  // the faces of both.
  it('reads a property written twice the way Word does', () => {
    expect(
      parseRunProperties(parseRpr('<w:rPr><w:b w:val="false"/><w:b w:val="false"/></w:rPr>')),
    ).toEqual({ bold: false });
    expect(parseRunProperties(parseRpr('<w:rPr><w:i w:val="0"/><w:i/></w:rPr>'))).toEqual({
      italic: true,
    });
    expect(parseRunProperties(parseRpr('<w:rPr><w:i/><w:i w:val="0"/></w:rPr>'))).toEqual({
      italic: false,
    });
    expect(
      parseRunProperties(
        parseRpr(
          '<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>' +
            '<w:rFonts w:cs="Courier New"/></w:rPr>',
        ),
      ),
    ).toEqual({
      fontFamily: { ascii: 'Courier New', hAnsi: 'Courier New', cs: 'Courier New' },
    });
  });
});
