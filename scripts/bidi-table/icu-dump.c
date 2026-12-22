/*
 * The Unicode properties `scripts/build-bidi-table.ts` reads, from ICU: one
 * line per code point whose Bidi_Class is not L or which has a
 * Bidi_Mirroring_Glyph, tab-separated —
 *
 *   code point (hex), Bidi_Class (short name), Bidi_Mirroring_Glyph (hex, or -)
 *
 * Unassigned code points are included at the class DerivedBidiClass.txt gives
 * them (R in the Hebrew blocks, AL in the Arabic ones, BN for noncharacters
 * and default ignorables, ET in the currency block), as ICU reports them.
 *
 * Build and run against the ICU you have, e.g. Homebrew's icu4c (Apple's own
 * libicucore gives its private-use characters classes of its own):
 *
 *   cc -I$(brew --prefix icu4c)/include -L$(brew --prefix icu4c)/lib -licuuc \
 *     -o icu-dump scripts/bidi-table/icu-dump.c
 *   ./icu-dump > bidi.tsv
 */
#include <stdio.h>
#include <unicode/uchar.h>
#include <unicode/uversion.h>

int main(void) {
  printf("# ICU %s, Unicode %s\n", U_ICU_VERSION, U_UNICODE_VERSION);
  for (UChar32 c = 0; c <= 0x10ffff; c++) {
    UCharDirection d = u_charDirection(c);
    UChar32 m = u_isMirrored(c) ? u_charMirror(c) : c;
    if (d == U_LEFT_TO_RIGHT && m == c) continue;
    const char *name = u_getPropertyValueName(UCHAR_BIDI_CLASS, d, U_SHORT_PROPERTY_NAME);
    if (m == c) printf("%04X\t%s\t-\n", (unsigned)c, name);
    else printf("%04X\t%s\t%04X\n", (unsigned)c, name, (unsigned)m);
  }
  return 0;
}
