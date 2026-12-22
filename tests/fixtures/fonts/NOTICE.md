# Test fonts

The faces the suite sets text in, checked in so that no test waits on a CDN.
Each remains under its original licence, as its own `name` table states.

## Roboto 2.001047 — Apache-2.0

Copyright 2015 Google Inc. <https://www.apache.org/licenses/LICENSE-2.0>

| File | sha256 (16) | Why it is here |
|---|---|---|
| `Roboto-Regular.ttf` | `56a45233d29f11b4` | The face most tests pass as `fonts`. |
| `Roboto-Bold.ttf` | `61f89f8db49261c2` | Its bold cut. |
| `Roboto-Italic.ttf` | `fa0b17bb4aaac4a1` | Its italic cut. |
| `Roboto-BoldItalic.ttf` | `40083ed54338397c` | Its bold italic cut. |

## Arimo 1.33 — OFL-1.1

Copyright 2020 The Arimo Project Authors (<https://github.com/googlefonts/arimo>).
The licence is reproduced in `Arimo-OFL.txt`.

| File | sha256 (16) | Why it is here |
|---|---|---|
| `Arimo-Regular.ttf` | `02219a6ff8456d98` | `Arimo_400Regular.ttf` from `@expo-google-fonts/arimo` on jsDelivr — the face the library downloads for a document that names no font. `tests/ligatures.test.ts` turns on its coverage: no U+FB00, U+FB01/U+FB02 with their private-use twins U+F001/U+F002, and U+210E. `tests/turkic-cyrillic.test.ts` on its one glyph for the Latin and the Cyrillic schwa (U+0259/U+04D9, U+018F/U+04D8), its composed Cyrillic letters and its `mark` anchors (the acute over а at −284, −340, as `hb-shape` 15.0.0 gives it). |

## Caladea 1.001 — OFL-1.1

Copyright 2012 The Caladea Project Authors (<https://github.com/huertatipografica/Caladea>).
The licence is reproduced in `Caladea-OFL.txt`; the font reserves no name.

| File | sha256 (16) | Why it is here |
|---|---|---|
| `Caladea-subset.ttf` | `b0f5a40461161047` | `Caladea_400Regular.ttf` from `@expo-google-fonts/caladea` — Cambria's substitute — cut to printable ASCII and the combining acute with `hb-subset` 15.0.0 (`--unicodes=20-7E,301 --layout-features='*'`). `tests/turkic-cyrillic.test.ts` turns on what it lacks — the face has no Cyrillic at all — and on the acute it has. |

## Noto Serif 2.015 — OFL-1.1

Copyright 2022 The Noto Project Authors (<https://github.com/notofonts/latin-greek-cyrillic>).
The licence, with its copyright line, is reproduced in `Noto-OFL.txt`.

| File | sha256 (16) | Why it is here |
|---|---|---|
| `NotoSerif-subset.ttf` | `48fb9db4c1d019c5` | `NotoSerif_400Regular.ttf` from `@expo-google-fonts/noto-serif` — the face Cambria's Cyrillic is borrowed from — cut with `hb-subset` 15.0.0 to the Cyrillic letters of `tests/turkic-cyrillic.test.ts` and the combining acute (`--unicodes=<them>,301 --layout-features='*'`), its `mark` anchors kept. |

## Noto Sans of the scripts of India, and of Newa — OFL-1.1

Devanagari 2.007, Bengali 3.011, Gurmukhi 2.004, Gujarati 2.106, Oriya 2.007,
Tamil 2.004, Telugu 2.005, Kannada 2.006, Malayalam 2.104, Newa 2.007.
Copyright 2022–2025 The Noto Project Authors (<https://github.com/notofonts>).
The licence, with each face's copyright line, is reproduced in `Noto-OFL.txt`;
none of them reserves its font name.

Each is the `_400Regular.ttf` of its `@expo-google-fonts/noto-sans-*` package
on jsDelivr — the face the library downloads for that script, Newa apart — cut
down with `hb-subset` (HarfBuzz 15.0.0) to the characters its test sets, every
layout feature kept: `hb-subset <face> --unicodes=<the characters>
--layout-features='*'`. The glyph ids, clusters and positions those tests expect
are what `hb-shape` 15.0.0 gives on these same files.

For `tests/opentype-lookups.test.ts`, the lookups one at a time:

| File | sha256 (16) | Why it is here |
|---|---|---|
| `NotoSansDevanagari-subset.ttf` | `0817a4cf2744182a` | हिन्दी श्री विद्यालय क्षमा हूँ कुं क़ुँ राष्ट्र द्वार र्कि ज्ञान, ZWJ and ZWNJ: conjuncts by ligature and by chained context, nukta, the presentation stage, marks on their base, pair kerning, join controls. |
| `NotoSansBengali-subset.ttf` | `5ec728f1d69f412d` | সংস্কৃতি হৃদয় চাঁদ ক্তৃ: a mark on a mark, and positioning by context. |
| `NotoSansKannada-subset.ttf` | `38e777f33682f9dd` | ಙೈ and the two parts of its vowel sign, U+0CC6 U+0CD6: a pair whose second glyph starts the next pair. |
| `NotoSansNewa-subset.ttf` | `53d77b12fd169a0c` | Four Newa syllables: cursive attachment. Of the faces the library downloads only Kannada's has a `curs` feature, and none of its joins moves a glyph. |

For `tests/indic-shaper.test.ts`, a few words of each script shaped whole — the
characters of the words in that test and of those whose text layer
`tests/indic-pdf.test.ts` reads, the dotted circle, and the parts of every
two-part vowel sign among them:

| File | sha256 (16) | What it is cut to |
|---|---|---|
| `NotoSansDevanagari-shaping.ttf` | `e17528dacc9eb8e2` | A pre-base i, a reph, ksha, pa with ra under it, the nukta (written apart and as one code point), ZWJ and ZWNJ in a conjunct, a vowel sign on nothing, अ with a vowel sign it may not take, a reph over श्व, an o with an anusvara drawn as the aa and a mark. |
| `NotoSansBengali-shaping.ttf` | `39bc10f1af1ced75` | O and au in two parts, a pre-base i, ya-phala, a reph, a ZWJ before two marks, a reph the face sets after the ii by swapping their glyphs. |
| `NotoSansGurmukhi-shaping.ttf` | `39a1046bfc4d80c7` | Sihari, a subjoined ra, a bindi before ii. |
| `NotoSansGujarati-shaping.ttf` | `27410c182b3c91dc` | A pre-base i, a reph, a half form. |
| `NotoSansOriya-shaping.ttf` | `e0e71f0620f62bbb` | O and ai in two parts, a reph after the main consonant, ksha. |
| `NotoSansTamil-shaping.ttf` | `7db7a3fe8fa51dd7` | O, ai and au around their consonant, ksha, shri, a pair kerned across a ZWJ. |
| `NotoSansTelugu-shaping.ttf` | `c07847a3af772da0` | A reph asked for with ZWJ, ksha, shri, the ai length mark. |
| `NotoSansKannada-shaping.ttf` | `b3aeb9c110441786` | A reph after the post-base forms, o, ai and ii in two parts, two below-base forms, Ra-virama-ZWJ, a nukta inside a ligature. |
| `NotoSansMalayalam-shaping.ttf` | `50843d3cd1059eba` | O and ai around their consonant, a pre-base ra, the dot reph, a chillu. |

For `tests/indic-pdf.test.ts`, a syllable whose signs are coloured apart — क ि ृ
ष ् ण र and the dotted circle:

| File | sha256 (16) | What it is cut to |
|---|---|---|
| `NotoSansDevanagari-colour.ttf` | `283bee12256dccb3` | कृष्ण with the half form of ष्, the short i before its consonant, and the reph that joins it. |

## Noto Sans Arabic 2.012 — OFL-1.1

Copyright 2022 The Noto Project Authors (<https://github.com/notofonts/arabic>).
The licence, with this copyright line, is reproduced in `Noto-OFL.txt`; the
font reserves no name.

`NotoSansArabic_400Regular.ttf` of `@expo-google-fonts/noto-sans-arabic` on
jsDelivr — the face the library downloads for Arabic script (sha256
`252629ca0e87b623`) — cut with `hb-subset` 15.0.0 to the space, the digits,
W d o r, the Arabic letters U+0621–U+063A and U+0641–U+064A, the tatweel, the
harakat to the sukun, the superscript alef, the Persian and Urdu letters
پ چ ژ ک گ ی ٹ ڈ ڑ ں ھ ہ ے, ZWNJ and ZWJ, and Presentation Forms-A and B
(`--unicodes=20,21,2C,2E,30-39,57,64,6F,72,A0,60C,61B,61F,621-63A,640-652,670,
679,67E,686,688,691,698,6A9,6AF,6BA,6BE,6C1,6CC,6D2,200C,200D,FB50-FBFF,
FE70-FEFC --layout-features='*'`). `tests/arabic-shaping.test.ts` sets its
letters joined, and the widths it expects are what `hb-shape` 15.0.0 gives on
this file.

| File | sha256 (16) |
|---|---|
| `NotoSansArabic-subset.ttf` | `c4bac329734bedad` |

## Noto Sans SC and Noto Sans JP 2.004 — OFL-1.1

(c) 2014-2021 Adobe (<http://www.adobe.com/>), with Reserved Font Name 'Source'
— the faces are Noto Sans CJK, drawn by Adobe as Source Han Sans; neither cut
below carries that name. The licence, with this copyright line, is reproduced
in `Noto-OFL.txt`.

Each is the `_400Regular.ttf` of its `@expo-google-fonts/noto-sans-*` package
on jsDelivr — the face the library downloads for Chinese and for Japanese —
cut with `hb-subset` 15.0.0 to the characters of `tests/font-scripts.test.ts`,
这是中文字あれは漢 (`--unicodes=3042,306F,308C,4E2D,5B57,6587,662F,6F22,8FD9
--layout-features='*'`). The Japanese face has no 这, as the whole face has
none: the test turns on it.

| File | sha256 (16) | Cut from (sha256, 16) |
|---|---|---|
| `NotoSansSC-subset.ttf` | `afe1f0baf3a25cc5` | `NotoSansSC_400Regular.ttf`, `d45f67f0a7c0ca3f` |
| `NotoSansJP-subset.ttf` | `c6a85866ef382c90` | `NotoSansJP_400Regular.ttf`, `d930d5d52d15231c` |
