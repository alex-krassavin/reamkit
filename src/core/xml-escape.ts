// Escaping text for the XML of a written file, what XML cannot carry left out.

/**
 * XML 1.0 §2.2 — whether a code point may appear in a document at all.
 *
 * Everything below U+0020 except tab, newline and return is forbidden, and no
 * escape exists for them: `&#2;` is as ill-formed as the byte itself. So is a
 * lone surrogate — half a pair is not a character — and so are U+FFFE/U+FFFF.
 */
function xmlAllows(cp: number): boolean {
  if (cp === 0x9 || cp === 0xa || cp === 0xd) return true;
  if (cp < 0x20) return false;
  if (cp >= 0xd800 && cp <= 0xdfff) return false;
  if (cp === 0xfffe || cp === 0xffff) return false;
  return cp <= 0x10ffff;
}

const WINDOWS_1252 = new TextDecoder('windows-1252');

/**
 * U+007F to U+009F — the control characters XML does carry and Word for Mac does
 * not open a file with (our probe zapf1). In a text they are a byte of Windows'
 * Latin code page some program took for a character: U+0092 is an apostrophe and
 * U+0096 a dash. The bytes that page leaves free, and U+007F, are nothing.
 */
function fromWindowsByte(cp: number): string {
  const ch = WINDOWS_1252.decode(Uint8Array.of(cp));
  return ch.charCodeAt(0) >= 0x7f && ch.charCodeAt(0) <= 0x9f ? '' : ch;
}

/**
 * Escape text for XML, and drop what XML cannot carry or Word cannot open.
 *
 * The dropping is not fussiness: a package with one control character in it is
 * not a document. LibreOffice answers "source file could not be loaded" and
 * Word refuses it too, so the whole conversion is lost over one byte.
 *
 * They reach here from the PDF reader. A subset font that states neither a
 * `/ToUnicode` nor an `/Encoding /Differences` says nothing about what its
 * codes mean, and a subset's codes start at 1, 2, 3 — so the last-resort
 * Latin-1 reading turns a page of prose into control characters. Reading such
 * a font better is `font.ts`'s business; what this guarantees is that nothing
 * the reader believes can produce a package that will not open.
 */
export function escapeXml(s: string): string {
  let out = '';
  for (const ch of s) {
    const cp = ch.codePointAt(0) ?? 0;
    if (!xmlAllows(cp)) continue;
    if (cp >= 0x7f && cp <= 0x9f) {
      out += fromWindowsByte(cp);
      continue;
    }
    out += ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : ch === '>' ? '&gt;' : ch;
  }
  return out;
}

/** The same for an attribute's value. */
export function escapeAttr(s: string): string {
  return escapeXml(s).replace(/"/g, '&quot;');
}
