# reamkit — Skill Spec

Ream (`reamkit` on npm) reads DOCX, XLSX, PPTX, PDF and the legacy DOC, XLS and
PPT formats into one format-neutral tree and writes it as PDF, SVG, HTML,
Markdown, DOCX or XLSX. It is pure TypeScript over `Uint8Array`, implemented
from ECMA-376, ISO 32000 and the Microsoft binary specifications, and runs in
browsers, Node.js, functions and edge workers. These skills are for the
developers and agents who use the package, not for work on its internals.

## Domains

| Domain          | Description                                                     | Skills                |
| --------------- | --------------------------------------------------------------- | --------------------- |
| conversion      | Bytes in, target out, encrypted input, the loss report          | convert-documents     |
| fonts           | Font bytes for PDF and SVG layout                               | supply-fonts          |
| text-extraction | Markdown as a document's text for models and indexes            | documents-to-markdown |
| pdf-output      | PDF/A, PDF/UA, signing, encryption, bookmarks, renderer parity  | pdf-compliance        |

## Skill Inventory

| Skill                 | Type | Domain          | What it covers                                                                 | Failure modes |
| --------------------- | ---- | --------------- | ------------------------------------------------------------------------------ | ------------- |
| convert-documents     | core | conversion      | parse/convert, target matrix, browser and Node I/O, passwords, losses, PDF input | 8           |
| supply-fonts          | core | fonts           | automatic substitutes, fontFetch mirror, own fonts, installed fonts, providers, font losses | 4 |
| documents-to-markdown | core | text-extraction | md options, per-source output, chunking, empty documents                       | 3             |
| pdf-compliance        | core | pdf-output      | PDF/A, PDF/UA, attachments, signature, encryption, outline, info, layoutProfile | 5            |

## Failure Mode Inventory

### convert-documents (8 failure modes)

| #   | Mistake                                              | Priority | Source                                  | Cross-skill?          |
| --- | ---------------------------------------------------- | -------- | --------------------------------------- | --------------------- |
| 1   | Output of an encrypted source assumed protected      | CRITICAL | examples guide ("Decryption only")      | pdf-compliance        |
| 2   | ArrayBuffer instead of Uint8Array                    | HIGH     | ream.ts; skill-recipes test             | —                     |
| 3   | convert used without await                           | HIGH     | ream.ts                                 | —                     |
| 4   | xlsx from a source without a grid                    | HIGH     | ream.ts convertWithReport               | —                     |
| 5   | PDF/SVG without network and without fonts            | HIGH     | remote-fonts.ts fetchTtf                | supply-fonts          |
| 6   | DOCX round-trip expected to keep markup              | MEDIUM   | examples guide                          | —                     |
| 7   | OCR expected from a scan                             | MEDIUM   | examples guide                          | documents-to-markdown |
| 8   | Ream imported where bundle size matters              | MEDIUM   | ream.ts class JSDoc                     | —                     |

### supply-fonts (4 failure modes)

| #   | Mistake                                              | Priority | Source                           | Cross-skill?   |
| --- | ---------------------------------------------------- | -------- | -------------------------------- | -------------- |
| 1   | Latin-only fonts for another script                  | HIGH     | ream.ts resolveFonts; undrawn.ts | pdf-compliance |
| 2   | Default font path where egress is blocked            | HIGH     | remote-fonts.ts                  | convert-documents |
| 3   | callerFontProvider before other providers            | MEDIUM   | provider.ts callerFontProvider; chain-faces.ts | —        |
| 4   | Missing variant or script face expected to throw     | MEDIUM   | ream.ts addScriptFonts           | —              |

Fixed: *fontProviders expected to pick per family* (`resolveFontsViaChain`
asked the chain once, with no family) is fixed in `Ream.convert` and in
`createConverter().convert` in 1.37.0; `domain_map.yaml` keeps it as
`fixed-but-legacy-risk` for 1.36.1 and earlier.

### documents-to-markdown (3 failure modes)

| #   | Mistake                              | Priority | Source                        | Cross-skill?      |
| --- | ------------------------------------ | -------- | ----------------------------- | ----------------- |
| 1   | Pictures inlined as base64 in prompt | HIGH     | markdown-writer.ts options    | —                 |
| 2   | Slide boundaries lost                | HIGH     | examples guide; recipes test  | —                 |
| 3   | strict used for ingestion            | MEDIUM   | recipes test                  | convert-documents |

### pdf-compliance (5 failure modes)

| #   | Mistake                                     | Priority | Source                              | Cross-skill? |
| --- | ------------------------------------------- | -------- | ----------------------------------- | ------------ |
| 1   | encrypt with pdfA or signature              | CRITICAL | styled-page-renderer.ts; recipes test | —          |
| 2   | embedSource without PDF/A-3                 | HIGH     | ream.ts; recipes test               | —            |
| 3   | RSA key imported with a non-SHA-256 hash    | HIGH     | signature.ts; cms.ts                | —            |
| 4   | PDF/A flag taken as conformance             | HIGH     | README (veraPDF-validated profiles) | supply-fonts |
| 5   | Signed PDF post-processed                   | MEDIUM   | signature.ts                        | —            |

## Tensions

| Tension                                  | Skills                                     | Agent implication                                              |
| ---------------------------------------- | ------------------------------------------ | -------------------------------------------------------------- |
| Own fonts versus automatic script coverage | supply-fonts ↔ pdf-compliance            | Latin-only fonts in an archive draw other scripts as boxes     |
| Strictness versus usable text            | convert-documents ↔ documents-to-markdown | strict copied into ingestion rejects ordinary documents        |

## Cross-References

| From              | To                    | Reason                                              |
| ----------------- | --------------------- | --------------------------------------------------- |
| convert-documents | supply-fonts          | PDF and SVG need fonts; offline and CSP fail        |
| convert-documents | documents-to-markdown | Markdown for models has its own options             |
| convert-documents | pdf-compliance        | Protected and archival output are PDF options       |
| pdf-compliance    | supply-fonts          | Reproducible PDF/A wants network-independent fonts  |

## Subsystems & Reference Candidates

| Skill                 | Subsystems | Reference candidates |
| --------------------- | ---------- | -------------------- |
| convert-documents     | —          | —                    |
| supply-fonts          | —          | —                    |
| documents-to-markdown | —          | —                    |
| pdf-compliance        | —          | —                    |

No skill needs a `references/` file yet: each fits its entry point well under
the 500-line limit.

## Remaining Gaps

| Skill                 | Question                                                                                     | Status |
| --------------------- | -------------------------------------------------------------------------------------------- | ------ |
| documents-to-markdown | How does a caller get the image bytes `images: 'link'` names? No stable API returns them.     | open   |
| supply-fonts          | `localFontProvider` never answers inside `Ream.convert` (the chain is asked without a family). Fix, or stop advertising it in the README? | resolved: chain made family-aware (2026-11-30) |
| pdf-compliance        | README and examples guide mention PAdES and RFC 3161 timestamps; `SignatureOptions` has neither. | resolved: docs corrected (2026-11-30) |

## Recommended Skill File Structure

- **Core skills:** convert-documents, supply-fonts, documents-to-markdown, pdf-compliance.
- **Framework skills:** none; the package is framework-agnostic.
- **Lifecycle skills:** none yet (a migration skill would follow a breaking 2.0).
- **Composition skills:** none yet.
- **Reference files:** none yet.

## Composition Opportunities

| Library            | Integration points                         | Composition skill needed? |
| ------------------ | ------------------------------------------ | ------------------------- |
| brotli-dec-wasm    | `filters.BrotliDecode` for PDF input        | no (one line in convert-documents) |

## Measuring Word by language

A rule for a run marked `w:rtl` measured under one complex-script language
(`w:lang w:bidi`) is a rule for that language only: its entry names the
language, and the code does not apply it to others, until a probe repeats its
rows under at least he-IL, ar-SA, fa-IR and no language. Word varied 22 of
the 41 kinds of `w:rtl` case of our probe lang1 by language, and two rules
measured under ar-SA alone were wrong under others: the solidus (4d49521) and
the leaning italic (cs1). The builder that repeats a row by language is
`make-lang.py`, and `read-lang.py` groups the languages Word sets alike.

## Coverage and batch history

### Batch 1 — 2026-11-30, reamkit 1.36.1 (v1 at 6ae139b)

- **Assessed scope:** the public face a consumer uses: `Ream` and its options
  (`src/core/converter/ream.ts`), font resolution (`src/core/fonts/*`,
  `resolveFontsViaChain`), the Markdown writer's options, the PDF option types
  (signature, encryption, PDF/A, outline), and the README plus the docs site's
  getting-started and examples guides. Not assessed: the `@experimental`
  reader/writer adapters and `createConverter`, `renderStyledPdf` and the
  `reamkit/document-model` subpath, hyphenation, and the xlsx-specific
  options `now` and `fileName`.
- **Decisions:** four core skills, no `requires`: each task is discoverable on
  its own and none needs another's text to be completed; they point to each
  other by name. Package-only distribution (the Intent default); repository
  distribution (`.claude-plugin`, `npx skills add`) not chosen yet. `sources`
  were kept narrow on purpose: `src/layout/styled-layout.ts`, where the PDF
  option types are documented, changes in most commits and would reopen review
  on nearly every PR, so `pdf-compliance` tracks the renderer, signature and
  encryption modules instead. `review.ignore: ['**']` in `skill_tree.yaml`
  turns off unmapped-change reporting, which would otherwise fail the Check
  Skills job on nearly every pull request here; only a skill's own `sources`
  reopen review, and `src/index.ts` is one of them so a new export does.
- **Corrections found while authoring:** an `ArrayBuffer` passed to
  `Ream.parse` throws `TypeError: bytes.subarray is not a function`, not
  `Unrecognized document format`; the default font path records no
  `fonts.substitution` loss (only a `fontProviders` chain does). Both are
  written as found.
- **Checks:** `tests/skills/skill-recipes.test.ts` (21 cases, offline) runs
  every recipe against the public API, failure paths included; the Markdown
  picture options are covered by `tests/markdown-writer.test.ts`.
  `intent validate skills` type-checks every TypeScript fence against the
  package. A fresh consumer agent session has not been run: unverified.
- **Remaining work:** the three open gaps above; skills for the lower-level
  pipeline APIs once they leave `@experimental`.

### Signature docs corrected — 2026-11-30, reamkit 1.36.1 (v1 after b527c76)

- **Decision:** the maintainer chose to correct the docs rather than add PAdES
  (`ETSI.CAdES.detached`, signing-certificate-v2) or RFC 3161 timestamps. The
  signature stays `adbe.pkcs7.detached` over SHA-256 (`src/pdf/signature.ts`,
  `src/core/crypto/cms.ts`).
- **Change:** the README's signature section and feature list, and the examples
  guide's "Digital signature" recipe, now name `adbe.pkcs7.detached` and list
  the real `SignatureOptions` fields (`algorithm`, `extraCertificates`,
  `signingTime`, `reason`, `location`, `name`, `contactInfo`, `fieldName`,
  `reserveBytes`); `pades` and `timestampUrl` are gone, and with them from the
  generated `llms-full.txt` / `llms-small.txt`. The pdf-compliance gap is resolved.
- **Skills:** no guidance change. `pdf-compliance` already described only the
  typed options; `convert-documents` and `documents-to-markdown` do not cover
  signing.

### Family-aware font chain — 2026-11-30, reamkit 1.36.1 (v1 after b527c76)

- **Decision:** the maintainer chose to make the `fontProviders` chain
  family-aware rather than stop advertising `localFontProvider`. Before, a
  test with a stubbed `queryLocalFonts` showed it was never called: the chain
  was asked once, with no family, and `remoteFontProvider` set every family in
  Arimo. In the README's order, `callerFontProvider` came first and answered
  everything anyway.
- **Change:** `Ream.convert` asks the chain through `resolveFacesViaChain`
  (`src/core/fonts/chain-faces.ts`). It asks for the default faces, then once
  for each family the document names and does not embed
  (`familyNamesInFlow`), then for the companion a remote Caladea borrows
  Cyrillic and Greek from, then for each writing system
  (`FontRequest.script`, new; `remoteFontProvider` answers it with the Noto
  face).
  - A remote answer goes into `registriesByFamily` under its substitute. Any
    other answer goes into the by-name map, which the layout reads before any
    substitute.
  - An answer the default faces already give is dropped, so a caller-only
    chain produces the same bytes as `fonts`.
  - A chain with no default faces (`[localFontProvider()]`) keeps its by-name
    faces and downloads the rest automatically.
  - Each remote or local family winner records a `fonts.substitution` loss.
  - `createConverter().convert` is unchanged: it still asks once, and its
    JSDoc now says so.
  - The layout now strokes or slants a bold or italic face that a by-name
    face lacks. The embedded-font branch of `runFontKeyAndParsed` never did,
    so a family installed in its regular face alone drew bold runs regular. A
    document that embeds only a font's regular face now gets the same
    treatment. The byte gate is unchanged.
  - The README and the examples guide put `localFontProvider` first and say
    `callerFontProvider` must come last.
- **Skills:** `supply-fonts` gains "Use the fonts installed on the user's
  machine" and a Completion check. The old MEDIUM mistake ("expecting
  `fontProviders` to pick a face per family") is replaced by "putting
  `callerFontProvider` before other providers". The HIGH script mistake now
  names a caller-first chain, not every chain. The description and purpose
  mention installed fonts, and `src/core/fonts/chain-faces.ts` joins the
  sources. `metadata.library_version` stays 1.36.1 until the release that
  ships the change.
- **Checks:** 9 new cases in `tests/font-provider.test.ts`: local face, a
  stroked bold on an installed regular-only family, local with no default
  faces, Tinos per family, Noto Serif companion, Noto Sans JP through the
  chain, a remote-only chain byte-identical to the automatic path, an
  embedded family not asked, and a caller chain byte-identical to `fonts`.
  2 new recipes in `tests/skills/skill-recipes.test.ts` (23 cases): the
  installed face is used, and the caller-first chain never asks the local
  provider. That second
  recipe is the incorrect pattern, and it fails the first recipe's assertions.
  `intent validate skills` passes. A fresh consumer agent session has not been
  run: unverified. Local Font Access was only stubbed; no real Chromium run.
- **Remaining work:** `createConverter` could take the same per-family
  resolution (done in the next entry). Bump `library_version` at release. Add
  a CHANGELOG entry when the release is written.

### Facade on the family-aware chain — 2026-11-30, reamkit 1.36.1 (v1 after 1198960)

- **Change:** `createConverter().convert` asks its `fontProviders` chain
  through `resolveFacesViaChain`, as `Ream.convert` does, for the PDF and SVG
  targets. `resolveFontsViaChain`, which asked once with no family, is gone
  (it was never exported from the package).
  - The facade reads the flow once when a chain is given. The per-family
    registries go to `convertDocxToPdf` and `convertXlsxToPdf` as
    `registriesByFamily`. The by-name faces go as `embeddedFonts`, folded with
    the document's own fonts by `withExactFaces`. Both are existing render
    options, so neither converter changed. The caller's own render options
    still win, as they do over `Ream`'s.
  - The `.xls` path (`renderSheetReaderToPdf`) and the SVG path take the
    same faces directly.
  - Without `fontProviders` the converters get the caller's options as they
    stand: the byte gate is unchanged.
  - A chain with no default faces keeps its by-name faces. The PDF target then
    downloads the rest as before; the SVG target still throws without default
    faces.
  - `ConvertOptions.fontProviders` JSDoc, the examples guide ("Font
    resolution chain") and `supply-fonts` no longer say the facade asks once.
- **Skills:** `supply-fonts` drops its sentence that `createConverter` still
  asks once and sends callers to `Ream`. No other guidance changes; the skill
  teaches `Ream`, and its claims about the chain now hold for the facade too.
- **Checks:** 7 new cases in `tests/font-provider.test.ts` ("facade × font
  chain", stubbed `queryLocalFonts`, fixture `fetch`). They cover:
  - the installed face is drawn, with its `(provider: local)` loss;
  - a local-only chain draws the installed face and downloads the rest;
  - Tinos, Caladea, Noto Serif and Noto Sans JP each draw their own text;
  - PDF and SVG are byte-identical to `Ream.convert` with the same chain;
  - the SVG draws the installed face, not the substitute;
  - a caller-only chain is byte-identical to `fonts`;
  - an `.xlsx` and an `.xls` cell are drawn in the installed face.

  Six of them fail on the old facade, and the `.xls` case fails without the
  faces passed to `renderSheetReaderToPdf`; the caller-only case passes either
  way, as it should. Local Font Access was only stubbed; no real Chromium run.
- **Remaining work:** bump `library_version` at release, and add a CHANGELOG
  entry when the release is written. Outside this change and not covered by a
  skill: the facade sends every non-sheet input to PDF through
  `convertDocxToPdf`, which reads the bytes as a `.docx`. A one-slide `.pptx`
  comes out as a 520-byte PDF with nothing on it; `Ream.convert` draws the
  deck.

### Word's default font under layoutProfile 'word' — 2026-12-14, reamkit 1.37.1 (v1 after 5925b61)

- **Change (PT-1755):** under `layoutProfile: 'word'`, a Word document's
  text whose ASCII or high-ANSI slot no layer of the cascade names a font for
  is set in Times New Roman, as Word sets it (measured in Word for Mac on a
  probe whose styles part names no font). `withWordDefaultFont`
  (`src/core/style-cascade/word-default-font.ts`) names the slots on a copy.
  The layout applies it on entry, and `flowAsTypeset`
  (`src/core/converter/project.ts`) gives the same text to what runs before
  the layout: `Ream`'s font fetch, and the `fontProviders` chain of `Ream` and
  of `createConverter`. Tinos is fetched, and the chain is asked for Times New
  Roman. `createConverter`'s own fetch (`resolveDocxAutoFonts`) adds Tinos
  under 'word'. Other profiles and sources keep
  Arimo. The sans default still draws what the run's face lacks (₸), and
  maths and chart labels. The complex-script slot is left to the layout,
  which sets it in the run's ASCII face, because every Office theme leaves
  its complex-script font empty and the reader takes that for no font.
  Correction (after 4e8d536): that reason assumed Word sets such text in the
  theme's per-script face (Arial for Arabic). Measured, Word sets a `w:rtl`
  run whose complex-script slot names no font in Times New Roman, and picks a
  theme's per-script face only by the document's `w:themeFontLang`. Where the
  slot is unnamed, the run's ASCII face differs from Word.
- **Same branch, no skill impact:** PT-1751 (a word wider than its line is
  cut after as many characters as fit, under 'word') and PT-1753 (justified
  lines squeeze their spaces by a quarter under 'word' in compatibilityMode
  15). Both are line breaking; `pdf-compliance` already says the profile
  changes how text is broken, and no skill states a break rule.
- **Skills:** `supply-fonts` step 2 states the face of text that names no
  font, and lists `project.ts` and `word-default-font.ts` among its sources.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: the Markdown, HTML and DOCX paths are untouched. README's edit in
  5925b61 (.doc text boxes and autoshapes) adds nothing a skill teaches.
- **Checks:** a new `supply-fonts` case in `tests/skills/skill-recipes.test.ts`
  converts a `.docx` that names no font through a `fontFetch` mirror. Under
  'word' it fetches Tinos and draws it; without the profile it draws Arimo.
  It fails on v1 before the change. `tests/word-default-font.test.ts` covers
  the slots, the bands, the ₸ fallback and the provider families.
- **Remaining work:** bump `library_version` at release.

### Word 6.0/95 `.doc` read — 2026-12-14, reamkit 1.37.1 (v1 after 4e8d536)

- **Change:** a Word 6.0 or Word 95 `.doc` (wIdent 0xA5DC, nFib 101/104) is
  read the way a Word 97 one is, where it was reported as not read:
  `src/word/doc/doc-word6.ts` rewrites its one-byte sprms as Word 97's and
  reads its font table; `doc-text.ts` reads its FIB, bin tables, FKPs, STSH,
  sections and header stories, and each run's eight-bit text in the code
  page of its font's charset or its language. Its `degraded` loss names what
  is still not read (drawing objects, automatic numbering, comments). README
  and scope.md say so.
- **Skills:** none changes. `convert-documents` names `.doc` among the inputs
  with no version, and teaches the loss report's shape, not its wording;
  `documents-to-markdown`, `pdf-compliance` and `supply-fonts` state nothing
  of the `.doc` reader.
- **Checks:** `tests/doc-word6.test.ts` (code pages, formatting, styles,
  sections, header stories, a table, a fast-saved file, the FIB's FKP
  pages); the `.doc` corpus before and after changes only 52117.doc and
  57843.doc.
### Theme fonts by the document's languages, and the complex-script default under 'word' — 2026-12-14, reamkit 1.37.1 (v1 after 1bdd042)

- **Change (4e8d536):** a `.docx` theme font is the face its document's
  `w:themeFontLang` (§17.15.1.88, settings.xml) picks: the theme's
  `a:font script=…` entry for the language's writing system, else `a:cs` /
  `a:ea` / `a:latin`; an East Asian or complex-script font names nothing where
  the document states no language for it. Measured in Word for Mac; the run's
  own `w:lang` plays no part. `themeFontsForLanguages`
  (`src/word/theme-fonts.ts`) applies it in the reader and in
  `docx-to-pdf.ts`'s font detection, under every profile.
- **Change (this entry's commit):** under `layoutProfile: 'word'`,
  `withWordDefaultFont` now names the complex-script slot too, in Times New
  Roman, where no layer names it (an rtl run with only `w:ascii`/`w:hAnsi`
  named, or `w:cstheme` under a document with no bidi language). Word sets
  those in Times New Roman, measured. This supersedes the PT-1755 entry's
  "the complex-script slot is left to the layout": that reason (Office
  themes' empty `a:cs` read as no font) went away with 4e8d536, and the
  measurement showed Word does not use Arial there.
- **Skills:** `supply-fonts` step 2 already says that under 'word' a Word
  document's text that names no font is Times New Roman, Tinos fetched and the
  chain asked for Times New Roman; that now covers complex-script text as
  well, and step 3 (a Noto face for a script the Latin faces cannot draw)
  still draws what Tinos lacks. No skill text changes. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are untouched: no option,
  target or loss changes.
- **Checks:** `tests/word-default-font.test.ts`: an rtl run naming only
  Courier New for ASCII and high ANSI is drawn in Tinos under 'word' and in
  Cousine otherwise, and a named `w:cs` is kept; the slot test names `cs`.
  Both fail on v1 before the change. `tests/theme-fonts.test.ts` covers
  4e8d536. Corpus (1149 documents, before and after this commit): under 'word' two
  change, tdf87533_bidi (its rtl runs in Tinos, as Word sets them in Times
  New Roman under `w:val="ru-RU"` alone) and tdf133647_unicode (Arabic lines
  lose the Noto Sans Arabic height: 18.4 pt at 16 pt against Word's 18.42 on
  a probe, 33.8 before); none under the default profile.
- **Remaining work:** an empty theme font still reads as "no font stated", so
  a lower layer's literal `w:cs` shows through where Word sets Times New Roman;
  Arabic/Hebrew letters in a run without `w:rtl` (Word sets them in the
  ASCII/high-ANSI face, Ream in `cs`) are being measured in a separate session.

### An empty theme font states its slot — 2026-12-14, reamkit 1.37.1 (v1 after 8d0b933)

- **Change:** closes the previous entry's first remaining item. A `w:rFonts`
  slot pointed at a theme font the document's languages leave empty is a
  statement: it hides what the layers below name, and the cascade hands the
  slot on unnamed (Times New Roman under 'word' via `withWordDefaultFont`, the
  sans default otherwise). Where one element writes both a literal font and a
  theme pointer, the pointer wins (§17.3.2.26), the empty one included; the
  reader used to take the literal. `rFontsSlotFont` (`src/word/theme-fonts.ts`)
  reads one slot that way for the run reader and for `docx-to-pdf.ts`'s
  font detection; the resolver drops the empty slot at its exit. Measured in
  Word for Mac on our own probe (a character style naming fonts under runs
  pointing at an empty theme font, and literal + pointer pairs).
- **Skills:** none changes. `supply-fonts` step 2 says text that names no
  font is Times New Roman under 'word' and Arimo otherwise; a slot stated by
  an empty pointer is such text, and the faces fetched follow the flow. The
  precedence of a theme pointer over a literal is a reading rule no skill
  states. `word-default-font.ts` changed only in its comment.
- **Checks:** `tests/theme-fonts.test.ts`: the pointer over a literal (also in
  the fetch detection), an empty pointer over a lower layer in all four slots
  (unnamed, then Times New Roman under 'word'; the theme's faces under
  ja-JP/ar-SA), an empty pointer over the literal beside it, and a pointer that
  cannot be read leaving the slot to the layers below. The first three fail on
  v1 before the change. `tests/run-properties.test.ts` pinned the literal over
  the pointer; it now expects the pointer, and `''` for an empty one. Corpus (1149 documents and the 8 `.doc` fixtures),
  both profiles: two change, no page counts. header-border.docx sets its
  `w:asciiTheme="minorBidi"` title (bidi `x-none`) in Tinos under 'word' and
  Arimo otherwise, where the defaults' Calibri showed through; customxml.docx
  draws the same pixels.
- **Remaining work:** Word reads a DrawingML token in `w:rFonts`
  (`w:cs="+mn-cs"`) as an unknown font name, not as a pointer; Ream keeps
  reading it as the pointer (fdo74605.docx), since what Word substitutes for an
  unknown name is not measured.

### Note numerals, custom marks and `.doc` notes — 2026-12-15, reamkit 1.37.1 (v1 after 71cbf29)

- **Change:** notes print as Word prints them: endnotes in lower-case Roman
  numerals unless the document names others (`w:footnotePr` / `w:endnotePr`
  in the settings or the last section; in a `.doc`, the section's
  `sprmSNfcFtnRef` / `sprmSNfcEdnRef`), and a note with a mark of its own
  (`w:customMarkFollows`, a `.doc` FRD's nAuto 0) prints the mark and takes
  no number. A Word 97 `.doc`'s footnotes and endnotes are read (README and
  scope.md say so; its loss text names them). `project.ts` passes the two
  numeral formats to the layout.
- **Skills:** none changes. `convert-documents` names `.doc` among the inputs
  and teaches the loss report's shape, not its wording; `supply-fonts` lists
  `project.ts` for the font options it passes, which this change leaves as
  they were; `documents-to-markdown` and `pdf-compliance` state nothing of
  notes.
- **Checks:** `tests/footnotes.test.ts` (numerals, custom marks, round trips,
  F19's layout) and `tests/doc-word-files.test.ts` (F19, Word's own `.doc` of
  a document with every kind of note; the section's numerals built byte by
  byte). Corpus before and after: of the `.doc` files only F19 has notes;
  11 `.docx` change, every one to Word's numerals or a custom mark.

### Note labels in HTML — 2026-12-15, reamkit 1.37.1 (v1 after 2259317)

- **Change:** `convert('html')` labels notes as the PDF does: the layout's
  counting moves to `src/core/numbering/notes.ts` (`NoteCount`,
  `noteFormatsOf`, `substituteNoteNumber`), and the HTML writer prints each
  note's label at its reference and at its own mark (endnotes i, ii by
  default, the document's numerals otherwise, a custom mark as it is) instead
  of a browser list's 1, 2, 3.
- **Markdown, decided:** `[^fnN]` stays as it was. A GFM renderer numbers
  every footnote itself in one count, so neither Word's numerals nor a custom
  mark has a way into the syntax; the custom note keeps its mark in its
  definition's text. `markdown-writer.ts` changes only in a comment saying so.
- **Skills:** none changes. `documents-to-markdown` says Word's footnotes come
  through, which still holds; no skill states how HTML or the PDF numbers
  notes.
- **Checks:** `tests/html-writer.test.ts` (F19's labels and order, a custom
  mark's anchors and backlink, Word's endnote numerals, chicago and
  upperLetter from the settings, a FlowDoc's own formats; all five fail on
  v1 2259317) and `tests/footnotes.test.ts`.

### A font Word lacks under layoutProfile 'word' — 2026-12-15, reamkit 1.37.1 (v1 after 512f162)

- **Change:** under `layoutProfile: 'word'`, a `.docx` family that the
  document does not embed, no `fontProviders` chain answers by name, Ream's
  substitute tables do not know and Word for Mac does not have is set in the
  face Word substitutes for it, by the document's font table (§17.8.3).
  Measured in Word for Mac on our own probes: Word's own aliases first (Tms
  Rmn, CG Times, New York and Thorndale are Times New Roman, Helv and Albany
  Arial), else the entry's `w:altName` where Word has that face, else
  Cambria for `w:family` roman or a name with no entry and Calibri for any
  other family; `w:panose1` and `w:pitch` play no part. What Word has is its
  own font list (`fontsInfo.plist`, 333 families) and the cloud fonts the
  probe drew (Algerian, Castellar, Sylfaen, Aptos Display, Agency FB, Gisha).
  An entry of an East Asian, Hebrew, Arabic, Thai, Vietnamese or symbol
  character set, a name not in Latin letters and the East Asian slot are left
  as they are. `wordSubstituteFont` (`src/core/fonts/word-substitute.ts`)
  decides; `withWordDefaultFont` applies it in the layout, `flowAsTypeset`
  for `Ream`'s fetch and the chain of `Ream` and `createConverter` (which is
  first asked for the name itself, `namesWithOwnFaces`), and
  `detectDocxFamilyKeys` for `resolveDocxAutoFonts`. It replaces e243606's
  rule for a DrawingML token written as a font name, which closes the last
  entry's remaining work and corrects it: only roman is Cambria.
- **Skills:** `supply-fonts` step 2 states the substitute and lists
  `word-substitute.ts` among its sources. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged: `ream.ts`
  changes only how the fetch is prepared under 'word'; no option, target or
  loss changes.
- **Checks:** a new `supply-fonts` case in `tests/skills/skill-recipes.test.ts`
  converts a `.docx` whose roman family no one has: under 'word' it fetches
  Caladea and draws it, otherwise Arimo. It fails on v1 before the change.
  `tests/word-font-substitute.test.ts` covers the measured table, the faces
  laid out, the fetch detection and a provider's own face. Corpus (1156
  `.docx` and `.doc`), both profiles: 18 change under 'word', none under the
  default, no page counts.
- **Remaining work:** Office's other cloud fonts (no file of Word's lists
  them) are set as fonts Word lacks; non-Latin character sets; a `.doc`'s
  font table is not read for this; names Ream knows and Word lacks
  (Liberation Mono, DejaVu Serif, Arimo, Tinos) keep Ream's stand-in where
  Word sets Cambria.

### The footnote band's separator paragraphs and carry-over — 2026-12-15, reamkit 1.37.1 (v1 after 5c90208)

- **Change:** the footnote band opens with the document's separator
  paragraphs (when the settings' `w:footnotePr` names them; Word's own single
  line otherwise), and a note with no room under its line goes on to the
  next page under the continuation separator, where Ream moved the line.
  `project.ts` passes the separators to the layout and sets them in Word's
  default font and substitute under 'word', the way it already did the
  notes; `word-default-font.ts` only generalises its map helper's key type;
  the font families and scripts a document asks a provider for include the
  separators'. scope.md says what the band does.
- **Skills:** none changes. `supply-fonts` lists `project.ts` and
  `word-default-font.ts` for the font options, the default font and the
  substitute under 'word', which this change applies to the separators as
  it did to the notes, without new options or fonts; `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` state nothing of the note
  band.
- **Checks:** `tests/footnote-band.test.ts` (separator height, the built-in
  separator, empty separator and rule weight, carry-over with and without a
  note on the page, widow control, a table row) and `tests/footnotes.test.ts`
  (cellfn2's carried row note). Our 34 probes in Word for Mac against Ream:
  every page's body ends where Word's does, and the rules within 0.3 pt but
  for two corner cases (a 24 pt paragraph mark under an 11 pt separator, an
  exact 5 pt separator line). Corpus (31 documents with notes) before and
  after: only the band changes, no page counts.

### A `.doc`'s font table under layoutProfile 'word' — 2026-12-15, reamkit 1.37.1 (v1 after 9d03470)

- **Change:** the `.doc` reader reads what each FFN of the font table says of
  its font — the family its `ff` names, its charset and its alternate name —
  into the flow's `fontTable`, Word 97 and Word 6 alike, so a `.doc` font
  Word lacks is set under 'word' in the face Word substitutes, as a
  `.docx`'s is (the previous entry left the `.doc` out). Measured in Word for
  Mac on our own probe saved as `.doc` by Word, its FFNs patched in place
  under names Word had not met that session: an alternate name Word has is
  the face, else ff roman is Cambria and swiss or none Calibri, and an
  alternate name Word lacks is passed over. Word writes the face it set a
  font in as that font's alternate name. `ffnFontEntry`
  (`src/word/doc/doc-word6.ts`) builds the entry; `wordSubstituteFont`
  decides, unchanged.
- **Skills:** `supply-fonts` step 2 names the `.doc` and its alternate name
  beside the `.docx` and `w:altName`. Its sources are unchanged: the rule is
  still `word-substitute.ts`'s, and the `.doc` reader's FFN layout is no
  guidance of the skill's. `convert-documents`, `documents-to-markdown` and
  `pdf-compliance` are unchanged: no option, target or loss changes.
- **Checks:** `tests/doc-word-files.test.ts` reads F22 (Word's own `.doc`
  of the probe, patched) for its entries and sets each patched row in the
  face Word set it in; `tests/doc-word6.test.ts` reads a Word 6 FFN's
  family, charset and alternate name. Both fail on v1 before the change.
  Corpus (25 `.doc`), both profiles: only F22 changes, under 'word'.
- **Remaining work:** non-Latin character sets and names Ream knows but Word
  lacks, as the previous entry says, are being finished in their own branch.

### The endnotes' separator and continuation — 2026-12-15, reamkit 1.37.1 (v1 after 7f9530f)

- **Change:** the endnotes after the body open with the endnotes' own
  separator paragraph (named in `w:endnotePr`; Word's single line otherwise),
  kept with the first note, and each page they go on to opens with the
  continuation separator, where Ream drew a fixed 0.75 pt rule. A
  separator's rule weighs a twentieth of its size on Word's 1/300 in grid.
  `project.ts` passes the endnote separators to the layout and sets them in
  Word's default font and substitute under 'word', as it does the footnote
  separators; the font families and scripts a document asks a provider for
  include them. scope.md says what the endnotes do.
- **Skills:** none changes. `supply-fonts` lists `project.ts` for the font
  options, the default font and the substitute under 'word', which this
  change applies to the endnote separators as it does to the notes, without
  new options or fonts; `convert-documents`, `documents-to-markdown` and
  `pdf-compliance` state nothing of the note band.
- **Checks:** `tests/endnote-band.test.ts` (separator height, the built-in
  separator, empty separator and rule weight, separator text and its glyphs,
  the continuation separator over notes that go on, the separator moving
  with the note). Our 17 endnote
  probes in Word for Mac against Ream: every line within 0.5 pt, rules
  within 0.2 pt. Corpus (43 documents with notes) before and after: the
  endnotes move under their separator paragraph, footnote rules change
  weight only, no page counts.

### Word's substitute for East Asian character sets and the names Ream knows — 2026-12-15, reamkit 1.37.1 (v1 after 6950729)

- **Change:** under `layoutProfile: 'word'`, what Word for Mac has is read
  from its own lists, not from Ream's substitute tables: a family Word or
  macOS ships, a face it finds by its own name (`Gill Sans Light`), an
  Office cloud font, and the measured readings Word gives a name it has no
  font of — a face's name with Bold/Italic/Regular after a family it has
  (`Arial Bold` → Arial upright), the family before a hyphen
  (`Verdana-Bold`), a name opening with Arial/Times/Courier/Helvetica/
  Palatino/Segoe, LibreOffice's Liberation Serif/Sans and DejaVu Sans
  (Times New Roman, Arial, Verdana), Myriad Pro (Segoe UI), Adobe Garamond
  Pro (Garamond). So a name Ream has a face for but Word lacks (Liberation
  Mono, Carlito, Caladea, Arimo, Tinos, DejaVu Serif, Linux Libertine G,
  OpenSymbol) is set in Word's substitute; a stand-in Ream picks for an
  alias (Arial → Arimo) is not a name the document writes and is untouched.
  An entry of an East Asian character set is now read, ahead of any of
  that: Shift-JIS Yu Gothic, Hangul Batang/Malgun Gothic, GB2312
  SimSun/Microsoft YaHei, Big5 PMingLiU/Microsoft JhengHei by the family,
  an East Asian alternative as itself and a Latin one by the face Word pairs
  with it (Liberation Serif, alternative Times New Roman, Shift-JIS →
  Hiragino Mincho ProN). Hebrew, Arabic, Thai and Vietnamese entries
  without a usable alternative get their script's face; the symbol set and
  two pairings the probes could not identify stay as they are. All measured
  in Word for Mac on our own probes under names Word had not met that
  session (it keeps the face it first chose for a name until it quits). A
  name embedded in the document or answered by a font provider is one Word
  is taken to have. The lists are generated into
  `src/core/fonts/word-mac-fonts.ts`; `wordSubstituteFont` decides.
- **Skills:** `supply-fonts` step 2 states the order (East Asian character
  set, Word's reading of the name, `w:altName`, family) and that a name the
  tables know is substituted too; `word-mac-fonts.ts` joins its sources.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option, target or loss changes.
- **Checks:** a new `supply-fonts` case in
  `tests/skills/skill-recipes.test.ts` sets Liberation Mono with no entry in
  Caladea under 'word' and in Cousine otherwise; it fails on v1 before the
  change. `tests/word-font-substitute.test.ts` covers the character-set
  table, the pairings, Word's readings, the "has" lists and a layout of
  names Ream knows (29 of its cases fail on v1). Corpus (1156 `.docx` and
  `.doc`) against v1: 20 `.docx` change under 'word', none under the
  default profile, no page counts, no `.doc`; most of LibreOffice's
  Liberation names land on the stand-in they had (Tinos, Arimo).
- **Remaining work:** Ream's stand-in for Hiragino Mincho ProN, Batang,
  PMingLiU and SimSun is its sans default, so Latin text Word sets in those
  serif faces is drawn sans (fdo47669, tdf103931); the symbol character set
  and GB2312 or modern entries with a Latin alternative are not modelled.

### East Asian serif faces set their Latin in a roman — 2026-12-15, reamkit 1.37.1 (v1 after 155fb47)

- **Change:** a Mincho, Myeongjo, Ming or Song face (Hiragino Mincho, Yu
  Mincho, MS PMincho, Batang, PMingLiU, Songti, AppleMyungjo, by their
  English, PostScript or native names) now resolves to Tinos rather than
  the sans default, and one that sets Latin half an em wide (MS Mincho,
  BatangChe, MingLiU, SimSun, NSimSun) to Cousine squeezed to half an em
  (`widthScale` 1024/1229). Gothic, Hei and Dotum faces stay on Arimo.
  Measured in Word for Mac's own PDF of our probe, which embeds each face
  by its PostScript name: every Mincho/Ming/Song face draws serif Latin,
  every Gothic/Hei one sans; the half-width group sets 29 letters at 20 pt
  in 294.98 pt. Ream ships no serif face for Han, Kana or Hangul, so those
  stay on the Noto Sans faces. The class holds under every profile, since
  the name says it, and `knowsFamily` now knows these names. In the same
  change, a section numbering its lines reserves the digits in every face
  the body draws, not only the default font: a line set in another face
  lost its number (tdf131594, tdf121663, fdo66543).
- **Skills:** `supply-fonts` step 2 says where an East Asian serif face's
  Latin goes and that its Han, Kana and Hangul stay in step 3's faces.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option, target or loss changes.
- **Checks:** new cases in `tests/font-families.test.ts` (serif, half-width,
  Gothic) and `tests/word-font-substitute.test.ts` (LibreOffice's Liberation
  Serif with a Shift-JIS set in Tinos under 'word', MS Mincho at half an em)
  fail on 0a3972d; `tests/line-numbers.test.ts` fails on 155fb47. Corpus
  (1156 `.docx` and `.doc`) against 155fb47: under 'word' fdo47669,
  tdf103931 and fdo69548 go back to serif, tdf131594 is set in Cousine at
  half an em; nonbmpchar draws its CJK Extension B character as Tinos's
  blank .notdef instead of Arimo's box (no face Ream ships has it). The
  line-number fix brings back 4, 117 and 8 missing digits. No page counts.
- **Remaining work:** Gungsuh draws a heavy slab typewriter Latin, left on
  Arimo; Word sets line numbers in the Line Number style, Ream in the
  line's first face.

### Word's font lists cut to what Word was found to set — 2026-12-15, reamkit 1.37.1 (v1 after 3f2aae1)

- **Change:** under `layoutProfile: 'word'`, a name of Word's font lists or
  the system's families counts as one Word has only where Word set it in a
  face of that name (or in its Calibri placeholder for a cloud face) on a
  probe of each of the 1099 names, a Latin line per name with no font table
  entry. Heiti SC/TC, PingFang, Hiragino Sans GB, Hiragino Kaku Gothic ProN
  (Word finds only its W3/W6 faces), Athelas, Iowan Old Style, Seravek, the
  STIX families and about 300 face names (Georgia Italic, Calibri Italic,
  Garamond Bold, Avenir Next Regular) are names Word lacks. Its 85 readings
  of a listed name as another face are a measured table (`WORD_READINGS`:
  Arial Bold → Arial, Futura Bold → Century Gothic, PT Sans Bold → Arial,
  Courier → Courier New, Times → Times New Roman). A face word after a name
  is read off only for Office's cloud fonts. A font installed here with no
  Latin letters stays listed, the probe being unable to say.
- **Skills:** `supply-fonts` step 2 says Word's lists are as Word found each
  name, with examples of names it lacks. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** three cases of `tests/word-font-substitute.test.ts` (the
  readings, the names the lists give that Word lacks, and how those are
  set) fail on 3f2aae1. Every one of the 1099 probed names comes out of
  `wordSubstituteFont` as Word drew it. Corpus (1156 `.docx` and `.doc`)
  against 3f2aae1: no document changes under either profile. Of the names
  affected the corpus writes only Times, Courier, Arial Bold, Arial Narrow
  Bold and Times New Roman Bold, which Word reads as the families they
  already resolved to.
- **Remaining work:** what Word sets Latin text in for a font it has that
  carries no Latin letters (Cambria or Calibri by the font's class, by the
  probe) is not modelled; nor names outside the lists with a face word after
  a family Word has (taken as names it lacks).

### Line numbers in Word's Line Number style — 2026-12-16, reamkit 1.37.1 (v1 after ac4037e)

- **Change:** under `layoutProfile: 'word'`, a section's line numbers are set
  in the run Word prints them as: the built-in "line number" character style
  (found by its name) over the default paragraph style and the document
  defaults, filled with Word's default font and size where it names none.
  Measured in Word for Mac's PDFs of our probes: with Normal in 14 pt
  Georgia every number is Georgia 14, beside Courier 24, Arial 8 and Times
  28 lines alike; a "line number" style of 8 pt Courier New sets them in
  that; an empty Normal leaves them to the defaults' 11 pt Verdana. The
  number stands on the line's baseline, its right edge 18 pt (or
  `w:distance`) short of the text, as before. The `.docx` reader resolves
  the run into the section (`lineNumbering.runProperties`); any other
  profile keeps the face and size of the line's first word.
- **Skills:** none changed: no option, target or loss changes, and no skill
  speaks of line numbers.
- **Checks:** three cases of `tests/line-numbers.test.ts` (Normal's face
  and size under a Courier 24 line, a "line number" style, the defaults
  when Normal names nothing) fail on 54a2ffc. Corpus (1156 `.docx` and
  `.doc`) against 54a2ffc: under 'word' fdo79738 and tdf131594 set their
  numbers in Normal's Calibri (11 pt beside 20 pt lines, 10.5 pt beside
  SimSun 14 pt ones); the four other numbered documents and every document
  under the default profile are unchanged.
- **Since** (22.12, our probe pgb): in a section of several columns the numbers
  end 9 pt from the text, not 18.
- **Remaining work:** Word's numbering of a line holding only a picture,
  and of lines in a frame or a text box, is not measured.

### Symbol fonts Word lacks, and East Asian pairings by family — 2026-12-16, reamkit 1.37.1 (v1 after c4095da)

- **Change:** under `layoutProfile: 'word'`, a font Word has no face of
  whose font table entry gives the symbol character set (`w:charset` 02) is
  set as Word sets it, by Word for Mac's PDFs of our probes. With a symbol
  font Word has for its `w:altName` (Symbol, Wingdings, Wingdings 2,
  Webdings; Wingdings 3 by its kind) it is set in that font. With none, or
  an alternative Word lacks, every character, spaces too, is drawn as
  Arial's missing-glyph box (0.75 em); with a text face Word has for its
  alternative (Georgia, Times New Roman, Courier New, Segoe UI Symbol), as
  that face's box; the family plays no part (`wordBoxFace`). Ream draws the
  stand-in's own missing glyph for each character, borrowing from no other
  face; Arimo's and Tinos's are Arial's and Times New Roman's widths. The
  words keep their text in the PDF through `/ActualText`, as Word's PDF
  does, and the characters are reported as undrawn. An East Asian entry
  with a Latin alternative Word has is now paired by its character set and
  family alone (`EAST_ASIAN_CHARSETS`): GB2312 swiss is Microsoft YaHei
  Light, modern entries a half-width face (MS Mincho, BatangChe, SimHei,
  MingLiU), auto Heiti TC Light, AppleGothic, SimSun or Songti TC Light.
- **Skills:** `supply-fonts` step 2 says how a symbol font Word lacks is
  drawn and that a `fontProviders` face avoids the boxes.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option or target changes, and the loss is the existing
  undrawn-characters one.
- **Checks:** eight cases of `tests/word-font-substitute.test.ts` (the
  per-family pairings, the symbol entries, the boxes' face, width and
  text layer) fail on c4095da. Corpus (1156 `.docx` and `.doc`)
  against 54a2ffc: no document changes under either profile; its two
  symbol fonts Word lacks (StarSymbol, ITC Zapf Dingbats) draw no text.
- **Remaining work:** a symbol entry's text outside Latin and the private
  use area, and a list marker in such a font, are not measured; Ream's
  stand-ins for the half-width Gothic faces (SimHei, MS Gothic, GulimChe)
  are proportional Arimo.

### Half-width East Asian Gothics, and Word's own bold of them — 2026-12-16, reamkit 1.37.1 (v1 after 4ecee48)

- **Change:** the East Asian faces Word for Mac sets with half-width Latin
  now resolve to Cousine squeezed to half an em under every profile, the
  Gothics too: MS Gothic, HGGothicE, HGSoeiKakugothicUB, UD Digi Kyokasho
  N-R, GulimChe, DotumChe, SimHei, KaiTi (whose Latin is SimHei's), and the
  serif HGMinchoE, GungsuhChe, FangSong, SimSun-ExtB/ExtG and the MingLiU
  ExtB/HKSCS/MSCS cuts, by English or native names. Their proportional cuts
  stay proportional (MS PGothic, Gulim, Dotum, Meiryo → Arimo; HGPMinchoE,
  HGSMinchoE, STKaiti, STFangsong, STZhongsong → Tinos). The Chinese names
  match only whole, so Apple's 黑体-简 and Kaiti SC keep their class;
  KaiTi_GB2312 and FangSong_GB2312, which Word lacks, go to its
  substitute. Under `'word'` a bold run of a half-width face is 40/2048 em
  wider a glyph (`wordBoldWidthScale`), as Word emboldens a face with no
  bold: 10.39 pt at 20 pt. Measured in Word for Mac's PDFs of our probes,
  one line per name, regular and bold, 8 to 40 pt.
- **Skills:** `supply-fonts` step 2 names the half-width Gothics.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option, target or loss changes.
- **Checks:** 20 cases of `tests/font-families.test.ts` (the half-width
  names, their proportional cuts, the whole-name match) and one of
  `tests/word-font-substitute.test.ts` (MS Gothic, SimHei and a bold
  GulimChe against Courier New) fail on 4ecee48; the 3f2aae1 case that kept
  MS Gothic and SimHei in the sans now names their proportional cuts.
  Corpus (1156 `.docx` and `.doc`) against 4ecee48: no document sets Latin
  in these faces, so no page changes under either profile; under 'word'
  tdf129659's PDF drops two empty text-show operators of the face its
  Liberation Serif entry names (MS Gothic), nothing drawn moving.
- **Remaining work:** Word's bold of a proportional face with no bold (MS
  PGothic, Gulim) is 40/2048 em wider a glyph too, not modelled; the
  stand-in's Han, Kana and Hangul keep their full width when bold.

### A symbol font Word lacks: text outside its encoding, and list markers — 2026-12-16, reamkit 1.37.1 (v1 after fc76226)

- **Change:** under `layoutProfile: 'word'`, in a font of the symbol
  character set Word has no face of (see `wordBoxFace`), only a character
  with a byte in a Windows code page (874, 1250 to 1257: Latin, Greek,
  Cyrillic, Hebrew, Arabic, Thai, `€`, `№`, `™`) is drawn as a box; any
  other (`ŵ`, `ơ`, arrows, `≤`, Han, Kana, Hangul, symbols, emoji) is looked
  for first in the face the boxes are made of and then as for any font
  that lacks it (`inWindowsCodePage`). A list marker set in such a font is
  drawn in that face, "1.", "•" and "§" as letters, a private-use bullet as
  its box, which the PDF's text layer reads as "•". A bullet is read again
  in the faces Word sets it in (`listMarkerCode`): a Wingdings-alternative
  U+F0A7 is Wingdings' square ▪, not the dot an unknown private-use code
  became. Measured in Word for Mac's PDFs of our probes, ten scripts and
  eight marker kinds in three such fonts.
- **Skills:** `supply-fonts` step 2 says which characters of such a font
  are boxes and that list markers are drawn. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged: no option or
  target changes, and the loss is the existing undrawn-characters one.
- **Checks:** three cases of `tests/word-font-substitute.test.ts` (ŵ and Han
  drawn while Greek stays a box, the markers' faces and the boxed bullet's
  text, the Wingdings square) fail on fc76226. Corpus (1156 `.docx` and
  `.doc`) against 4ecee48: no page changes under either profile; the
  corpus's two such fonts (StarSymbol, ITC Zapf Dingbats) set no text and
  no list item.
- **Remaining work:** body text in a symbol font Word has (Symbol,
  Wingdings, or one by `w:altName`) is drawn by Word as that font's glyph
  at the character's code-page byte (Greek α as Symbol's `a`), and by Ream
  as the letter; Word looks for a character outside the encoding in its own
  faces (MS Mincho, Malgun Gothic, Segoe UI Symbol, Cambria Math, Sylfaen,
  Mangal), Ream in the Noto faces of its fallback chain.

### Text in a symbol font Word has, read as Word reads it — 2026-12-16, reamkit 1.37.1 (v1 after 1f0e4dc)

- **Change:** under `'word'`, a Word document's text in a slot naming a
  symbol font Word has (Symbol, Wingdings, Wingdings 2 and 3, Webdings, or
  the one a charset 02 entry's `w:altName` names for a font Word lacks) is
  laid out as the characters the font's glyphs stand for. A code of the
  font's own encoding (0x20 to 0xFF, U+F020 to U+F0FF) is its glyph there:
  Symbol's `a` is α. In Symbol, and in any symbol font standing in for
  another, every other character a Windows code page holds is the glyph at
  its byte (code pages 1252, 1250, 1251, 1253 to 1257 and 874, tried in that
  order): a Greek α is ⟨, at byte E1 of 1253. Wingdings and the others named
  by the document read no further than Latin-1. Measured in Word for Mac's
  PDFs of probes; the language of the run and the font table's entry play no
  part. Symbol's table now covers all 188 glyphs of SymbolMT, read off its
  glyph names (its suits the black ones), for metafile text and list bullets
  too: form_footnotes.docx's bullets in Symbol's diamond printed dots. A run read so is
  marked `symbolsRead`, as is a `w:sym`, so the typeset step and the layout
  read it once.
- **Skills:** supply-fonts: the passage on Word's substitutes says how text
  in a symbol font Word has is drawn.
- **Checks:** four cases in `tests/word-font-substitute.test.ts` fail on
  1f0e4dc (the character rule, Symbol's codes and Greek laid out, the text
  read once through `Ream.convert`, Wingdings named or standing in), and
  the full table in `tests/symbol-fonts.test.ts`; a `w:sym` in a run naming
  Symbol keeps its character. Corpus (1156 .docx/.doc, both profiles): four
  documents change under `'word'`, two under the default, each a Symbol code
  now read as its glyph; tdf119200's equation ∈ and tdf126723's ∗ have no
  face among the corpus fonts and are drawn as missing glyphs.
- **Remaining work:** where Symbol has no glyph at the byte (`€` at 80, the
  rest of 0x80 to 0xA0), Word draws its missing-glyph box and Ream the
  character as written; the Wingdings and Webdings tables know only the
  bullets, boxes and arrows lists and forms use, so their other codes stay as
  written; text in a symbol font a font provider supplies is still read into
  Unicode rather than drawn in that face.
  No fetched face draws the mathematical operators Symbol holds (∈, ∀, ⟨, the
  bracket pieces); Noto Sans Math would.

### The facade's SVG target with the caller's layout options — 2026-12-16, reamkit 1.37.1 (v1 after de82362)

- **Change:** `createConverter().convert(bytes, { to: 'svg' })` lays the
  document out as `Ream.convert(… 'svg')` does: a flow document as the
  layout will set its text (`flowAsTypeset`, so the faces Word substitutes
  under `'word'`), with the caller's layout options over the document's
  (`layoutProfile`, hyphenation and the rest) and the layout's losses in the
  report; a workbook's columns measured in the digit of the face it is drawn
  in (`workbookDigitWidthPt`, now shared with `Ream.convert`) and its file
  name passed to the header and footer. Before, the SVG path took the flow's
  own options alone: under `'word'` a Word document came out as under the
  default profile (its unsized text 11 pt where Word sets 10), a workbook's
  columns were measured in a default digit, and undrawn characters went
  unreported.
- **Skills:** none changed: no skill says how the facade's SVG target lays a
  document out, and the option names and targets are unchanged.
- **Checks:** three cases of `tests/facade.test.ts` (the facade's SVG equals
  `Ream.convert`'s under `'word'`, a workbook's equals too, unsized Word text
  is 10 pt under `'word'`) fail on de82362; the same comparison under the
  default and `'libreoffice'` profiles passes on both. The corpus harness
  draws its PDFs through `Ream.convert` and does not reach this path.
- **Remaining work:** none known for this path.

### Faces without Latin letters, MT Extra's and Marlett's lines — 2026-12-16, reamkit 1.37.1 (v1 after 2614172)

- **Change:** under `layoutProfile: 'word'`, a face Word for Mac has that
  carries no Latin letters (Geeza Pro, Al Bayan, Arial Hebrew, Kailasa, the
  Noto faces of other scripts) lends what it lacks to Cambria, Calibri or
  Calibri Light, as Word draws it: its letters always, its digits, space and
  punctuation where it lacks those too, the run's bold and italic kept
  (Calibri Light bold in Calibri Bold), on that face's line. Which face, and
  which of U+0020–007E, U+00A0–024F, U+1E00–1EFF, U+2010–204F, U+20A0–20CF
  and U+2100–214F the face keeps, is a list by name (`WORD_MAC_LATIN_FROM`,
  200 names: 105 Cambria, 89 Calibri, 6 Calibri Light), from probes
  nolatin1 to nolatin4 of every face Word has whose `cmap` lacks `x`. The
  Latin class decides mostly, roman Cambria and sans Calibri, but not
  always: a face's typographic name goes to Cambria where its own name
  goes to Calibri ("Noto Sans Caucasian Albanian" against "Noto Sans
  CaucAlban"), and a name Word lacks (Noto Sans Armenian, Zawgyi, Al Nile,
  Damascus) sets all of it in Cambria. No `OS/2` field tells the groups
  apart. Ream drew all of it in its fallback, Arimo, on Arimo's line. The
  document's font list now asks for the face lent to (`familyNamesInFlow`),
  so a font provider is asked for Cambria beside Geeza Pro. MT Extra stands
  at 0.8 of an em above and 0.5 below, no line of its tables; Marlett at
  its `hhea` line with nothing below (probe symline2, 9 to 72 pt beside
  Arial; Webdings, measured alongside, at the table's 1638 over 410).
- **Skills:** `supply-fonts` step 3 says a face without Latin letters asks
  for Cambria or Calibri beside it. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** `tests/word-latin-from.test.ts`: six of its seven cases (the
  lookup, the face asked for, Geeza Pro's `xa` in Caladea on Cambria's line
  with its own `.`, MT Extra's and Marlett's steps) fail on 1dd19ee; the
  `'ream'` case holds on both. Probes nolatin1 to nolatin4 (795 letters,
  digits and marks): every one Word draws in Cambria, Calibri or Calibri
  Light Ream now draws in that face's stand-in, but ẞ, which the stand-ins
  lack, Arabic's tatweel in three Noto faces and ℏ, which Word draws in
  Cambria Math. Summed step error against Word's, 1dd19ee then now:
  nolatin1 88.49 to 10.38 pt, nolatin2 124.11 to 74.97, nolatin3 23.09 to
  10.10, nolatin4 759.41 to 692.34, lines1 33.60 to 10.34, lines2 87.12 to
  41.19. Probe symline2: MT Extra's steps off by more than 0.3 pt 116 of
  116 on 1dd19ee, none now; Marlett's 49 of 116, 2 now. Corpus (1156
  `.docx` and `.doc`, 91 decks) against 1dd19ee, both profiles: no page
  changed.
- **Open:** the line of a face without Latin letters is still its Noto
  stand-in's, nolatin4's rows 1 to 9 pt off Word's. Its `hhea` line, which
  `word-face-lines.ts` would read, does not hold for all of them (Arial
  Hebrew stands about 2580 of 2048 in Word, its `hhea` 2181), and Word draws
  some of their script in another face (Noto Sans Armenian's in Sylfaen, Al
  Nile's hamza in Times New Roman): to be measured face by face (since
  measured, three entries on). Webdings'
  `x`, which Ream reads as ⦸ and draws in Noto Sans Math, stands on Cambria
  Math's line; Word draws it in Webdings, on Webdings' line (symline2, 94
  of 116 steps off, as on 1dd19ee; since set so, two entries on). Word sets the cloud face Aptos's
  italic names in its Calibri placeholder where the face is not downloaded,
  a state of the machine, not modelled. Word reads a family it has with
  Bold, Italic, Oblique, Regular or Normal after it, by a space or a comma,
  as that family on probes of up to 150 fresh names (namevar1 to namevar4,
  oldfmt1), not as a name it lacks: the 921-name probe behind
  `WORD_READINGS` set most such names in Cambria, and set some differently
  on two days. (Since read, in the next entry.)

### Style words after a name Word has — 2026-12-16, reamkit 1.37.1 (v1 after e1ec1b1)

- **Change:** under `layoutProfile: 'word'`, a name Word for Mac has (a
  family, a face found by its own name, one of Office's cloud fonts) with
  Bold, Italic, Oblique, Regular, Normal or BoldItalic after it, by a space
  or a comma, or Bold Italic, Bold Oblique, Italic Bold or Bold Bold, is
  that name's upright face, the run setting the style: `Georgia Italic`,
  `Calibri,Bold`, `Tahoma Oblique`, `Arial Narrow,BoldItalic`, `Avenir Next
  Medium Italic` and `Avenir Next Demi Bold Bold` are Georgia, Calibri,
  Tahoma, Arial Narrow, Avenir Next Medium and Avenir Next Demi Bold. Other
  words are not read past (`Georgia Light`, `Georgia Roman`, `Georgia
  Kursiv` are names Word lacks, so Cambria). A name Word lacks with Bold
  Italic, BoldItalic, Bold Oblique or Italic Bold after it, by a space, is
  Arial whatever its entry's family; the same name with a comma, a hyphen
  or one style word is set as any name Word lacks. Ream read a style word
  only after Office's cloud fonts and set every other such name in Cambria,
  or by `WORD_READINGS` in another family's face (`Futura Bold` in Century
  Gothic, `PT Sans Bold` and `Helvetica Neue Italic` in Arial, `Skia
  Regular` in Verdana): those 72 readings, from a probe of 921 names whose
  results Word did not repeat, are dropped; 13 readings without a style
  word stay (Courier, Times, Avenir Roman, Skia's widths).
- **Skills:** `supply-fonts` step 2's example of a name Word lacks (Georgia
  Italic) becomes the style-word reading. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** two cases of `tests/word-font-substitute.test.ts` (style
  words after a name Word has; a bold and italic style after a name it
  lacks) fail on e1ec1b1. Probes italname1, italname2, namevar1 to
  namevar10 and oldfmt1, 499 names Word had not met (each probe opened in a
  Word that had never set its names, read by the face its PDF embeds):
  `wordSubstituteFont` gives the face Word drew for 485. Corpus (1156
  `.docx` and `.doc`, 91 decks) against e1ec1b1, both profiles: no page
  changed; none of its 1546 font names ends in two style words.
- **Open:** of the 499, Word set ten bold and italic names of a family it
  has in Cambria (`Franklin Gothic Heavy Bold Oblique`, `Kohinoor Devanagari
  Bold Oblique`, `Avenir Next Condensed Heavy Bold Italic`, where `Verdana
  Bold Italic` and `Skia Bold Italic` are their families), and `Al Nile Bold
  Oblique` and `Al Nile BoldItalic` in Arial, `Phosphate Bold Oblique` in
  Phosphate Inline: no rule found. `Hiragino Sans GB Bold Oblique` in
  Cordia New and `Aptos SemiBold,Italic` in Calibri are the machine's state.
  The 13 readings left in `WORD_READINGS` were not probed again: the Word
  that drew them has met the names. (Since probed in a freshly started
  Word, three entries on.)

### A symbol face's characters on its own line, whatever face draws them — 2026-12-16, reamkit 1.37.1 (v1 after 281627d)

- **Change:** under `layoutProfile: 'word'`, a character read out of a
  symbol face's encoding (a run in Symbol, Wingdings 1 to 3 or Webdings, or
  a `w:sym` of one) stands on that face's line, as Word draws it in that
  face, whichever face Ream draws it in. Ream stood the ones its math face
  draws on Cambria Math's line, the line of mathematics a text face lacks:
  Webdings' `x`, ⦸, drawn in Noto Sans Math, stood 14.07 pt at 12 pt where
  Word sets 12.00, Webdings' 1638 over 410 (probe symline2, 16.12).
- **Skills:** `supply-fonts` step 3 says a symbol face's character stands
  on its face's line whichever face draws it. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** a case of `tests/symbol-line.test.ts` (Webdings' `x` typed
  and as a `w:sym`, beside a test math face drawing ⦸) fails on 964c633;
  ⦸ typed in Arial still stands on Cambria Math's line. Probes against
  Word's PDFs, summed step error, 964c633 then now: symline2 248.82 to
  30.78 pt (96 steps off by more than 0.3 pt to 2), wsym1 10.17 to 4.95 (6
  to none); symline1, wsym2, wsym3, hint1 to hint6 and hintline1
  unchanged. Corpus (1156 `.docx` and `.doc`, 91 decks) against 964c633:
  one document changes, under `'word'` only, tdf126723, whose footnote
  mark's Symbol `*`, ∗ in Noto Sans Math, now stands on Symbol's line and
  the line after it 0.03 pt higher; no page count changes.

### The line of a face without Latin letters — 2026-12-16, reamkit 1.37.1 (v1 after f50477d)

- **Change:** under `layoutProfile: 'word'`, the script of a face Word for
  Mac has without Latin letters, and the characters below U+0250 it keeps,
  stand on the line Word sets that face at, whichever face Ream draws them
  in: one value a name (`NO_LATIN_LINES` in `word-face-lines.ts`, 199
  names), Al Bayan's 2031 over 1041 of 2048, where Ream stood its Arabic on
  Noto Sans Arabic's line, 76.03 pt apart at 36 pt against Word's 54.00.
  Some names' script Word draws in another face, and the value is that
  face's line: Noto Sans Armenian's in Sylfaen, Al Nile's and Damascus' in
  Times New Roman, Noto Sans Bamum's in Ebrima, Noto Sans Cham's and the
  STIX faces' in Cambria. A face's own `!` or full stop stands on the line
  of its script (Geeza Pro's `.` at 2096 over 689, not Cambria's line, as
  the earlier entry's test had it). A right-to-left line now keeps, token by
  token, the face Word draws each character in, as a left-to-right line
  does: Arabic and Hebrew stood on the line of whatever face drew them,
  and the Cambria lent to such a run, an emoji arrow or a symbol face's
  character in a right-to-left paragraph lost its line the same way.
- **Skills:** `supply-fonts` step 3 says such a face's script stands on its
  line whichever face draws it. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** three cases of `tests/word-latin-from.test.ts` (Arial
  Hebrew's Hebrew in Arimo and Devanagari MT's on their lines, Al Tarikh's
  Arabic beside Cambria's `x`, Geeza Pro's `xa.`) fail on f50477d. Probes
  nolines1 (each name's script, 36 pt between Aptos and Calibri rows) and
  nolines2 (a character each keeps), summed step error against Word's PDF,
  f50477d then now: nolines1 4526.84 to 59.89 pt (476 steps off by more
  than 0.3 pt to 5), nolines2 2255.80 to 55.47 (192 to 6), nolatin2 74.97
  to 31.34, nolatin4 692.34 to 35.06 (158 to 6); nolatin1, nolatin3,
  lines1 to lines6, hint1 to hint6, hintline1, symline1, symline2, wsym1 to
  wsym3, arrows1, arrowline1 and emojiline1 unchanged. Corpus (1156
  `.docx` and `.doc`, 91 decks) against f50477d, both profiles: no page
  changed.
- **Open:** the entry on faces without Latin letters had Arial Hebrew at
  about 2580 of 2048: nolines1 sets it at 1499 over 686, its `hhea` 1495
  over 686. Noto Sans Mongolian's `·`, which `WORD_MAC_LATIN_FROM` has it
  keep, Word draws in Calibri, and STIXVariants' ℏ in Cambria Math, not
  lent to Cambria. A line of nothing but STIXNonUnicode's no-break spaces
  is not measured.

### The readings a freshly started Word makes — 2026-12-16, reamkit 1.37.1 (v1 after 4454661)

- **Change:** under `layoutProfile: 'word'`, `American Typewriter Condensed
  Bold` is Courier New and `Helvetica Neue UltraLight Italic` Arial, as Word
  for Mac read them on 15.12 and reads them again freshly started, though
  each is a style word after a name Word has, which the style-word rule
  would read as that name (`Helvetica Neue Light Italic` is still Helvetica
  Neue Light); `Helvetica Neue Condensed Bold`, which `WORD_READINGS` had in
  Arial, is a face Word finds by its own name, at its `hhea` line, 1968 and
  57 over 453 of 2048. Probe readfresh1 opened in a Word started a minute
  before, after one probe of invented names only: the 42 readings the
  style-word entry dropped against its rule and the 13 it kept. 40 of the
  42 Word drew as the rule reads them, two as their old reading; 12 of the
  13 kept it, Helvetica Neue Condensed Bold did not.
- **Skills:** none; `supply-fonts` describes the rule, not its exceptions.
- **Checks:** a case of `tests/word-font-substitute.test.ts` fails on
  4454661. `wordSubstituteFont` now gives the face Word drew for all 55
  names of readfresh1 (52 on 4454661), and for the same 485 of the 499
  names of the style-word entry's probes. Corpus (1156 `.docx` and `.doc`,
  91 decks) against 4454661, both profiles: no page changed.
- **Open:** why Word does not read past the style word in those two names
  is not known; `Helvetica Neue UltraLight Italic` is a face of Helvetica
  Neue's own file, as `Helvetica Neue Light Italic` is.

### The line of the face Word draws a missing symbol in — 2026-12-17, reamkit 1.37.1 (v1 after afeeb60)

- **Change:** under `layoutProfile: 'word'`, a symbol of U+2300–2BFF the
  run's face lacks stands on the line of the face Word for Mac draws it in,
  whichever face Ream draws it in. Probe symfall1 set all 2003 assigned
  characters of fifteen symbol blocks (Miscellaneous Technical to
  Miscellaneous Symbols and Arrows) in Arial, Calibri and Times New Roman
  runs, and Word drew every character two or three of the faces lack in the
  same face after each, 1820 in all: Segoe UI Symbol (895), Cambria Math
  (558), an East Asian face (162: MS Gothic after Arial and Calibri, MS
  Mincho after Times New Roman), Apple Color Emoji (152) and Arial (45 that
  Calibri lacks). cells1 bears it out for MS Gothic, MS Mincho, SimSun,
  NSimSun, SimHei, MingLiU, BatangChe, GulimChe and HGGothicE, which send
  the East Asian rows to MS Mincho whatever their class. The faces are a
  table of ranges (`word-symbol-fallback.ts`, coverage only). Whether a
  face lacks a character is read from what Word's own face holds, its cmap
  in the faces Word ships, for Arial, Times New Roman, Calibri, Calibri
  Light, Cambria and the MS, SimSun, MingLiU, Batang, Gulim and HG families
  (coverage only, one set for each family that shares one), and from the
  stand-in elsewhere, but for an East Asian face, whose stand-in holds
  another set. Ream stood such a symbol on the line of the Noto face that
  drew it, or on the run's own where its stand-in held it: Arial's ☐
  13.80 pt apart at 12 pt against Segoe UI Symbol's 15.96 (15.84 and 16.08
  in Word's PDF, on its 1/300-inch grid), Arial's ━, which Arimo holds and
  Word's Arial does not, on Arial's line against MS Gothic's 15.60. A run in
  a symbol face, or read out of one (`symbolsRead`), keeps its line: a
  Wingdings bullet's ❖ is the face's own. A legacy form checkbox
  (FORMCHECKBOX, §17.16.5.20), which Word draws itself, not as a glyph,
  stands on the run's face's line (probe formbox1: Times New Roman's box
  13.68 and 13.92 apart, as its `x`, Arial's and Calibri's likewise), so
  the ☐ or ☒ standing in for it is marked `symbolsRead`.
- **Skills:** `supply-fonts` step 3 says such a symbol stands on the line
  of the face Word draws it in. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** two cases of `tests/word-face-lines.test.ts` (①, ❘ and ━
  beside ─, ♥ and MS Gothic's ☒; a form checkbox beside a typed ☐) fail on
  afeeb60. Probes, summed step error against Word's PDF, afeeb60 then now:
  symfall1 390.73 to 27.89 pt (197 steps off by more than 0.3 pt to 3),
  formbox1 52.90 to 40.67 (14 to 6, the six its fixed sizes), cells1 106.21 to 37.69 (115 to 34),
  cells2 10.80 to 2.13 (9 to none), hint1 36.95 to 18.62, hint2 19.71 to
  12.78, hint3 20.44 to 17.64, hint4 19.23 to 10.57, hint5 17.31 to 13.38,
  hint6 5.64 to 1.37, hintline1 8.92 to 3.35 (4 to 1), arrowctx1 10.21 to
  9.41 (3 to 1); arrows1, arrowline1, emojiline1, symline1, symline2, wsym1
  to wsym3, nolines1, nolines2, nolatin1 to nolatin4, lines1 to lines6 and
  blanks2 to blanks4 unchanged. Corpus (1156 `.docx` and `.doc`, 91 decks)
  against afeeb60: three documents change, under `'word'` only, none in its
  page count: sdt-duplicated-id, whose content control's ☐ stands on Segoe
  UI Symbol's line, its line 1.40 pt lower, and numbering-circle and
  F13-word-number-formats.doc, whose ① and ② stand on Cambria Math's, 0.16
  to 0.38 pt lower. The legacy checkboxes of checkboxes, form_footnotes and
  four more, and the Wingdings bullets of n775906 and tdf123636, are as they
  were.
- **Open:** Word draws a character its face holds in the face its
  neighbours fall to (symfall1: Arial's ♥ in Apple Color Emoji beside ♤ and
  ♧, its ♪ in Segoe UI Symbol beside ♩ and ♬; a lone ♥ is Arial's,
  arrowctx1); Ream keeps such a character in the face, and the neighbours
  carry the line. Not in the table: what Word drew in Roboto (8, U+2B4E to
  2B5F) and what its PDF names no character for (169, U+2B60 to 2BFF among
  them); the WGL4 characters an East Asian face lacks, which Word draws in
  Times New Roman after SimSun and Courier New after the others; and what
  an East Asian face lacks outside these blocks (cells1: SimSun's ⅞ in
  Cambria Math, Ⅼ in MS Mincho, ‗ in Times New Roman), 34 steps of cells1.
  A form checkbox's `w:size` Word draws the box and sets its line at
  (formbox1: 40 half-points 23.04 pt apart, 16 9.36) Ream does not read.

### Zapf Dingbats' pictures on the line of the face Word draws them in — 2026-12-17, reamkit 1.37.1 (v1 after 01e7cbb)

- **Change:** under `layoutProfile: 'word'`, a Zapf Dingbats picture, which
  Word for Mac reads by byte and has no face of, stands on the line of the
  face Word draws it in, whichever face Ream draws it in. Word sets the
  pictures as Cambria's text: in Cambria where Cambria holds the picture
  (❶ to ➓, ♠, →, ↔), in the face of the symbol fallback table where it does
  not (✁ in Segoe UI Symbol, ✂ and ♥ in Apple Color Emoji), and the shapes
  of Windows' WGL4 set Cambria lacks (● ■ ▲ ▼) in Times New Roman, as it
  draws what Calibri lacks of them in Arial. Probe zapf2 set each of the
  188 pictures alone, three to a line at 36 pt between Calibri lines, and
  Word drew every one so: Segoe UI Symbol 137, at 2208 over 521 of 2048,
  Cambria 25 at 1949 over 453, Apple Color Emoji 22 at 2044 over 644, Times
  New Roman 4 at 1908 over 446. Ream stood each on the line of the face it
  drew it in, most on Noto Sans Symbols 2's 2189 over 1290: a ✁ line at
  36 pt 13.18 pt taller than Word's. Monotype Sorts, which Word has, Word
  draws in Monotype Sorts, all 188 bytes, as Ream already stands them.
- **Skills:** `supply-fonts` step 2 says Zapf Dingbats' pictures stand on
  the line of the face Word draws each in. `convert-documents`,
  `documents-to-markdown` and `pdf-compliance` are unchanged.
- **Checks:** a case of `tests/word-face-lines.test.ts` fails on 01e7cbb.
  zapf2's 36 pt lines, summed step error against Word's PDF, 01e7cbb then now:
  4878.87 to 59.70 pt (426 steps off by more than 0.3 pt to 4; 527 steps
  compared now, 483 on 01e7cbb, whose taller lines put more across a page
  break). Corpus (1156 `.docx` and `.doc`, 91 decks) against 01e7cbb,
  both profiles: no page changed.
- **Open:** in a line of its neighbours (zapf2's first part, 16 bytes a
  line), Word draws ♠, ↔ and ↕ in Apple Color Emoji, as it draws what a
  face holds in the face its neighbours fall to; Ream keeps each in its
  own. Zapf Dingbats' U+F0xx codes, which Word draws as U+FFFD, are as they
  were.

### Word's template defaults for a package without them — 2026-12-17, reamkit 1.38.0 (v1 after b5507a8)

- **Change:** under `layoutProfile: 'word'`, a package that writes no
  `w:rPrDefault` (no styles part, an empty `w:styles`, `<w:docDefaults/>`)
  sets a run that names no face or size in Word's own template's run
  defaults: the theme's minor font, Aptos where it has no theme, at 12 pt,
  not Times New Roman 10 pt, which holds under a `w:rPrDefault`, even an
  empty one. A package that writes no `w:pPrDefault` puts 8 pt after a
  paragraph that states no spacing and sets its lines at 278/240, in table
  cells too. Each half on its own; the settings part plays no part.
  Measured in Word for Mac's PDFs of probe dn (`dnA`–`dnN`, `dnT`, `dnU`):
  Times New Roman 12 stated on every run, the marks of dnA in Aptos 12 and
  of dnM in its theme's Georgia, paragraphs 24.00 pt apart (15.985 + 8),
  cell rows 24.48. The style sheet carries the template's defaults
  (`StyleSheet.wordTemplate`, the `wordTemplate` render option); the
  cascade's root marks the spacing it gives (`spacingAfterDefault`,
  `spacingLineDefault`) as it marks a run's size. The default profile keeps
  the specification's.
- **Skills:** `supply-fonts` step 2 says a document that writes no run
  defaults is set in its theme's minor font, Aptos where it has no theme, at
  12 pt. `convert-documents`, `documents-to-markdown` and `pdf-compliance`
  are unchanged: no option, target or loss changes.
- **Checks:** six cases of `tests/word-template-defaults.test.ts` and the
  new `supply-fonts` recipe case fail on b5507a8; the facade, hyphen and
  recipe tests that meant the 10 pt rule now state their defaults, and
  `tests/word-default-font.test.ts`'s package with no styles part expects
  12 pt. All 16 dn probes stand within 0.3 pt of Word on every marked line
  (up to 60 pt off before); rcA, the receipt's structure in neutral text,
  now runs to Word's three pages with its 35 and 15 lines, each within
  1 pt. Corpus (1121 `.docx` and `.doc`) against 92bffed, which the change
  shares with b5507a8 but for the release: no page changed
  under the default profile; under 'word', 42 packages with neither half,
  three of them a page longer (the old converter's receipt and invoice,
  tdf131203).
- **Open:** Word's template is the installed Normal of Word for Mac 16;
  another installation's Normal would give other defaults.

### MS PGothic, MS PMincho and MS UI Gothic in MS Gothic's cells — 2026-12-17, reamkit 1.38.0 (v1 after d404b82)

- **Change:** under `layoutProfile: 'word'`, MS PGothic, MS PMincho and MS
  UI Gothic, whose Latin and Kana are proportional, set the rest of what
  Shift_JIS writes in two bytes as MS Gothic does: `α`, `°`, `×`, `→`, `①`
  and `★` an em wide, in a cell of one, drawn in the Noto Sans face of the
  run's Han. Ten of them they set at half an em, where MS Gothic has an em
  (`¨ ´ ¶ ‐ ‘ ’ “ ” † ‡`), and fifteen of MS Gothic's half-em symbols
  (`☹ ☺ ☻`, the suits, `♩ ♫ ♬ ♮`) they draw at their own widths, left to
  the stand-in, as no width table of theirs is kept. Probe pcells1 set
  cells2's 921 characters in each of the three faces at 10 pt; the three
  set them alike, and all but those 25 as MS Gothic in cells2. Ream's
  stand-in, Arimo, had set an α 0.58 em wide and a ° 0.40.
- **Skills:** `supply-fonts` step 2 says the three faces set what Shift_JIS
  writes in two bytes as MS Gothic does, with the ten at half an em and the
  suits at their own widths. `convert-documents`, `documents-to-markdown`
  and `pdf-compliance` are unchanged.
- **Checks:** a case of `tests/word-hint-cells.test.ts` fails on 92bffed.
  pcells1's advances, summed error against Word's PDF, 92bffed then now:
  MS PGothic and MS UI Gothic 149.17 to 27.51 em (622 characters off by
  more than 0.02 em to 187), MS PMincho 151.95 to 27.18 (619 to 187); no
  character worse. Of the 187, 175 Word draws in Segoe UI Symbol or Apple
  Color Emoji, at widths Ream does not keep, and 12 are the proportional
  suits and faces. The 74 probes with marker rows: every line step as it
  was. Corpus (1156 `.docx` and `.doc`, 91 decks) against 92bffed, both
  profiles: no page changed.
- **Open:** what Word draws in Segoe UI Symbol or Apple Color Emoji keeps
  the widths of the face Ream draws it in (Word's Apple Color Emoji
  pictures are an em wide; the harness supplies no emoji face, so ✅ there
  is Arimo's missing glyph); the suits and faces at Word's own widths; Arial
  Unicode MS's `→` at 0.716 em, outside any face of cells.

### A list marker's w:hint, its level's own — 2026-12-17, reamkit 1.38.0 (v1 after 78c76d1)

- **Change:** under `layoutProfile: 'word'`, a list marker's
  `w:hint="eastAsia"` is its level's own: what it moves (`● ■ ◆ ★ → • ○ □ ※
  α ° – “ ① ¡ ◎ §`, every character our probes set, not ASCII) is drawn in
  the eastAsia face, at that face's widths and on its line, and in MS Mincho
  where the slot names a Latin face, Times New Roman or nothing. A run with
  the slot unset or naming Times New Roman moves nothing (hint5, hint6); a
  marker moves. A hint on the paragraph mark's run, in the paragraph's style
  or in the document's defaults moves nothing in the marker, though the
  marker takes the mark's faces, so `applyNumbering` states the marker's
  hint `default` where the level has none. Ream had moved no marker
  character under any hint, and a document whose only shared characters are
  hinted markers now asks `fontProviders` for MS Mincho too. Word for Mac's
  PDFs of our probes (17.12), each marker at 12 pt with nothing after it:
  mhint1, 16 bullets under seven setups of the level's run and the mark's
  (each hinted one in MS Gothic or MS Mincho, an em wide, `•` `–` `¡` half,
  on a 13.80 pt line); mhint2b, the slot naming Times New Roman (MS Mincho);
  mhint3b and mhint2c, the hint in the defaults or a paragraph style (no
  move); mhint4, numbered levels (`1.` `(1)` `a)` `I.` stay Arial's, `①` `–`
  `§` `．` `第` MS Gothic's).
- **Skills:** `supply-fonts` step 2 says a list marker takes its level's
  hint, not its paragraph mark's, and moves where the slot is unset or names
  Times New Roman too. `convert-documents`, `documents-to-markdown` and
  `pdf-compliance` are unchanged.
- **Checks:** two cases of `tests/word-hint-cells.test.ts` fail on b5507a8;
  its guards for a hint in the defaults or a style fail where the marker
  takes the mark's hint. Summed error against Word's PDF, b5507a8 then now:
  mhint1 marker widths 280.78 to 24.18 pt (79 rows off by more than 0.05 pt
  to 10) and line steps 65.48 to 11.60 pt (79 off by more than 0.3 pt to 2);
  mhint2b 63.68 to 12.09 pt (19 to 5) and 13.64 to 3.19 pt (16 to 1); mhint4
  8.45 to 2.45 pt (3 to 1) and 3.17 to 1.02 pt (3 to 0); mhint3b and mhint2c
  as they were, as Word. What is left in all of them is unhinted markers
  Word draws in Segoe UI Symbol or Cambria Math, at widths Ream does not
  keep, and `※`, which Arial lacks and Word draws in MS Gothic unhinted. The
  75 probes with marker rows: every line step as it was. Corpus (1156
  `.docx` and `.doc`, 91 decks) against b5507a8, both profiles: no page
  changed.
- **Open:** probes mhint2 and mhint3, which held these cases beside plain
  runs and `w:hint="default"` levels, opened in Word as windows its
  scripting could not reach, and the user quit Word to clear them; what in
  them did so is not known: a hinted style or hinted defaults alone, in
  mhint1's build, did not.

### A right-to-left run's italic by its language, and every `w:rtl` rule checked by language — 2026-12-22, reamkit 1.38.0 (v1 after the open items)

- **Change:** Word for Mac leans the upright faces for the italic of a run
  marked `w:rtl` (`w:iCs`) under most complex-script languages, but under
  Hebrew, Yiddish, Syriac and Divehi (he-IL, he, yi, yi-Hebr, syr-SY, dv-MV)
  it sets it in the faces' own italic, Arial Italic and Times New Roman Bold
  Italic, its Latin and digits too, and the number of a right-to-left
  paragraph's list likewise. It leans under none stated, ar-SA, fa-IR, ur-PK,
  ug-CN, ckb-IQ, lad-IL, en-US, fr-FR, th-TH and ja-JP (our probes lang1 and
  lang3, 22.12). Ream leaned it under every language, from probes under ar-SA
  alone (cs1, arw1). `wordLeansItalic` reads the run's language.
- **The check:** the other rules for `w:rtl` runs, repeated under no
  language, ar-SA, he-IL, fa-IR and en-US, hold as Ream has them:
  - lang1, 41 kinds of case, 205 rows (the complex-script properties, `w:cs`
    runs, numbers, signs, Arabic and Persian digits, separators, fullwidth
    digits, mirrored brackets, stretches, embeddings, marks): 201 as Word's
    in order, face, size and cut; the other four are one case (Open).
  - lang2, 28 kinds of list number, 140 rows: all as Word's.
  - The notes' marks and page numbers of nf1 to nf4 under fa-IR, en-US and no
    language: 216 lines, all as Word's but nf1 row 4, the page field's
    format, under each (as Word's since: the entry on page fields).
  - The soft hyphen (shy13: he-IL, ar-SA, fa-IR, none): Word breaks alike
    under all four, and Ream too. Ream's Hebrew lines are 0.8 % wider, so the
    sweeps of shy9 to shy11 change part about 4 pt sooner than Word's.
- **Skills:** none. No skill says which cut draws a right-to-left italic.
- **Checks:**
  - `tests/complex-script-properties.test.ts`, one case more, failing on
    625931f: thirteen languages, own italic or leaning.
  - lang3, 69 rows: each leans, or does not, as Word's.
- **Open:**
  - A number in an LRE embedding inside a `w:rtl` run ("12-34 ab" between
    Hebrew): under every language of the five but he-IL Word draws its digits
    and the Latin after them in the ascii face, Ream in the complex-script
    one. No corpus document has one.
  - Under Hebrew Word draws Arabic letters of an italic run as missing
    glyphs, Arial Italic having none; Ream draws the letters.
  - Pashto, Sindhi, Punjabi and Kashmiri italics are not measured; they lean.

### Page fields wherever they stand — 2026-12-22, reamkit 1.38.0 (v1 after the italic by language)

- **Change:** `PAGE`, `NUMPAGES`, `SECTIONPAGES` and `SECTION` print the real
  numbers in the text, a table, a text box, a footnote and an endnote, and in a
  header's or footer's table and text box, where Ream printed the result the
  file stores: "1" for Word's "56". Measured in Word for Mac with every field
  storing "77" (our probes pg1 to pg4 and opf, 22.12):
  - A field prints the number of the page it stands on, line by line in a
    paragraph and a row over two pages; every repeat of a heading row prints
    what the first does; a note's field prints the page and section of the
    note's reference, for an endnote too, printed pages later.
  - A `PAGE` is in the numerals of its own section, the header's in those of
    the first section on the page. A continuous section that starts its count
    at 20 leaves the page it begins on its number, and the next page is 21.
  - A section's pages are those it has text on, shared ones included.
  - The switches `\* Arabic`, `roman`, `ROMAN`, `alphabetic`, `Ordinal`,
    `CardText`, `OrdText`, `ArabicDash`, `Upper`, `FirstCap` and `\# 000` are
    followed, in a header as in the text.
  - The number is set as the first letter of the field's name in the code is, a
    `w:fldSimple`'s as its paragraph, and as the stored result only with
    `\* MERGEFORMAT`; header and text agree.
  - `w:fldLock` keeps the stored result in the text, not in a header.
  - Under `'libreoffice'` `SECTIONPAGES` and `SECTION` stay stored, as
    LibreOffice prints them.
- **How the numbers settle:** they are known only when the pages are made, so a
  document with such a field is laid out with the stored results, and again
  with the numbers worked out wherever one is another, four times at most. One
  whose stored results are right is laid out once, as is one with no such field
  outside its headers and footers. Timed on a made document of 521 pages: no
  field or a right one, as before (x1.00); a wrong one, two passes and
  x1.6; a real one of 179 pages with a wrong `NUMPAGES` put in, x1.4. All 113
  corpus documents with a page field take one pass.
- **`PAGEREF` stays stored:** 97 of the 150 stored in 23 corpus documents that
  have a bookmark for them are the page Ream lays it on, all of them in 15
  files; the other 53 are in four files, 39 of them in FDO77715.docx. Word's PDF of the probes had each brought up to date in the text and
  not in the notes, with `REF` and `SEQ` beside it, so that shows what its
  export does and not what the document prints as it opens.
- **Skills:** none. No skill says what a field prints.
- **Checks:**
  - `tests/page-fields-in-text.test.ts`, 13 cases; of the 12 that run on
    625931f 11 fail there. Four older ones that held the stored result or its
    formatting are restated.
  - pg1 but for `PAGEREF`, and pg3: every field as Word's, in text and size;
    nf1's fourth row, a `w:fldSimple` among `w:rtl` runs, too.
  - The 1156 corpus Word documents: seven change under `'word'`, none in its
    page count, and the same seven of the 113 with a page field or in `.doc` under
    `'ream'` and `'libreoffice'`. 60329.docx's footer said "Page 1 of 3" on each
    of its four pages, and 2129393649.docx's second page "3 of 3"; three more
    follow a switch, a first section or a section's start; two draw the same
    pages and embed other glyphs. Nothing but the numbers moves on any page.
  - In the 1102 packages: `PAGE` outside headers and footers in three
    documents, `SECTION` and `SECTIONPAGES` in one of them, `NUMPAGES` in none;
    in a header's or footer's table `PAGE` in 11 and `NUMPAGES` in three, in
    its text box `PAGE` in five.
- **Open:**
  - The switches `Lower` and `Caps`, any other `\#` picture, and a page field
    inside another's code (`IF`, `=`), whose stored result is printed.
  - Spelled numbers are measured in English; a field's opens without a list's
    capital, "twelve", in every language.
  - A `.doc`'s lock is not read, and its fields' formatting is by the rule
    measured in a `.docx`.
  - LibreOffice counts pages in the page's numerals ("vi" of six), Ream in
    digits.

### Table rows under repeated heading rows — 2026-12-22, reamkit 1.38.0 (v1 after the page fields)

- **Change:** a row taller than the page leaves room for the heading rows
  (§17.4.49 `w:tblHeader`) on each page it goes on to. Ream cut its pieces to
  the whole page, so a piece and the heading did not fit together and the page
  stood empty but for a line (our probe pg4: Word sets 38 lines there).
  Measured in Word for Mac with rows of one-line paragraphs, 46 to the page
  (our probes tra to trd and tpb: 235 cases a mode, with and without
  `w:tblHeader` and `w:cantSplit`, rows of 5 to 100 lines, headings of 1 to
  60):
  - A row of 100 lines under a heading of three goes 43, 43 and 14, the
    heading over each piece. A heading that leaves no room is left out.
  - In mode 15 and in LibreOffice the heading stays with the row after it,
    and moves with it to the next page. Up to mode 14 it may stand alone at
    the foot. A heading is not broken unless it is taller than a page.
  - A `w:cantSplit` row too tall for the room under the heading is set without
    it. In mode 15 that page still counts the heading's height for what
    follows. LibreOffice breaks the row under the heading.
  - A row's `w:pageBreakBefore` counts in the first paragraph of its first
    cell alone, whichever row it is; LibreOffice reads it in the table's first
    row alone.
- **Skills:** none. No skill says how a table breaks.
- **Checks:**
  - `tests/table-heading-rows.test.ts`, 8 cases; 7 fail on 56b4781.
  - Mode 15: 235 of 235 cases as Word's. Mode 14: 183; the 52 others are under
    "Open".
  - LibreOffice, the same probes: 34 of 235 differ. In 23 it runs a row's
    lines off the foot of the page and loses them; Ream draws them all.
  - Corpus (1156 Word documents, `'word'`, `'ream'`, `'libreoffice'`):
    nine change under `'word'` and `'ream'`, ten under `'libreoffice'`; five of
    them, and bug57031.docx, show it at 50 dpi. bug59058.docx goes from 54
    pages to 53 (LibreOffice 52): its article in one tall row starts on the
    page after its title again. In bug65649.docx, 53379.doc and F11 a row with
    less than a line's room left goes on whole, its centred cells centred, as
    LibreOffice's. bug57031.docx's heading row goes with its table under
    `'libreoffice'`, as there.
- **Open:**
  - Up to mode 14 Word keeps the heading over a `w:cantSplit` row, or one of an
    "at least" height, that has no room under it, and runs the row past the
    page's foot: 45 lines under three on a page of 46. It loses lines so in 35
    of the 52 cases that differ. A heading of 50 lines runs down its page
    unbroken too. Ream sets such a row without the heading and breaks such a
    heading, so that nothing is lost.

### A workbook written again keeps its links, the runs of its texts and Office 2010's validations — 2026-12-23, reamkit 1.40.0 (v1 after 8197a9c)

- **Change:** `writeXlsx` writes the links of the cells (20 workbooks of the corpus, those of an `.xls` too), with the place in what they lead to and
  the hint they show, and those to a place in the workbook itself, which the tree has among the grid's; the runs of a text (22 workbooks), each
  with its font whole; the palette a workbook has in place of Excel's (39); and the validations that Office 2010 keeps in the worksheet's
  `<extLst>` because their formulas read another sheet (7 workbooks), which were not read. All of it went without a word.
- **Drawn, too:** a run's colour is now that of the theme or the palette it names. It was read only where it is stated as `rgb`, and the run took the
  cell's: of 53 workbooks with fonts in their texts or notes two change, sample.xlsx and its strict twin, by "jumps" in orange and "dog" in blue.
- **A link that was taken out of the tree is not written,** nor one whose relationship is missing. One without an address and a place (customxml.xlsx)
  leads nowhere and is left out.
- **Validations of 2010** are in `ParsedWorksheet.extendedValidations`, apart from the others: no drop-down button is drawn for them, as before.
  Excel prints none for any.
- **Both profiles:** the same. **Skills:** `convert-documents` read anew, says nothing of it. **Docs:** `scope.md`.
- **Checks:** `tests/xlsx-writer-texts.test.ts`, 8 cases, all failing on the code before.
- **Open:** the readings of Japanese texts (`<rPh>`, 2 workbooks) are neither read nor told of; a run's double line is written single.

### Rules that hold together, and a rule that stops the others — 2026-12-23, reamkit 1.40.1 (v1 after a09e8cf)

- **Change:** where several rules hold for a cell their formats are put together, and of what two of them name the first one's
  stands (`addFormat`, `src/excel/conditional-format.ts`). A rule with a number format alone hid the fill of the next; a colour scale
  no longer keeps another rule's weight or text colour away, nor the other way round. Microsoft's page on the precedence of rules says
  so ("When rules don't conflict": bold of one and red of another). Each property, and each edge, counts by itself (**measured**, probe w6):
  a DXFN of an .xls has a bit for each edge and each half of a ground (`glLeftNinch`, `icvFNinch`); Excel prints the red left edge of one rule and the blue foot of another on one cell.
- **Change:** `stopIfTrue` (§18.3.1.10) is read, kept and written, and no rule after it is asked where it holds; a rule without a
  format is kept too, which was dropped without a word. The two together hide the icons of the good values in
  ConditionalFormattingSamples.xlsx, whose own text explains it.
- **Change, .xls:** `fStopIfTrue` of the CF12 and the CFEx. A CF with no CFEx stops the others: Excel 97 to 2003 applied the first rule
  that holds. **Inferred**; [MS-XLS] does not say it of the CF.
- **Profiles:** under `libreoffice` the first format alone counts and nothing stops, as before: LibreOffice prints the green icons of
  ConditionalFormattingSamples.xlsx, and leaves the cells of dataValidationTableRange.xlsx white. The projection is told
  (`ProjectSheetOptions.byLibreOffice`). HTML and Markdown follow Excel.
- **Closes** "Not kept" of the entry on the rules of an .xls that are formulas.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/conditional-format.test.ts`, `tests/xlsx-writer-rules.test.ts`, `tests/xls-rules.test.ts`, `tests/xls-reader.test.ts`; 10
  of their 135 tests fail without the change. All rules of the 62 .xlsx with rules are read now; three were not.
- **Corpus:** 2 of 74 workbooks with rules change (ConditionalFormattingSamples.xlsx p. 20 and 24, dataValidationTableRange.xlsx p. 1), looked
  at beside LibreOffice's; none of the 74 under `libreoffice`.

### The icons of a rule are as large as Excel's — 2026-12-24, reamkit 1.40.1 (v1 after ba7d00b)

- **Measured** in Excel for Mac's print of our probe w6 (`.git/wip-excel-data/probes/w6-drawings.xlsx`, printed 24.12): beside letters of
  11 pt an icon is 12 pt high and wide, 2 px from its cell's left edge and 1 px over its foot; on a sheet printed at 88 % all of it is 88 %.
  The 61 icons of an older print (cfx1) are 12 times their sheet's scale too. Ours were 9 pt, in the middle of the row.
- **Change:** an icon goes by the letters of its cell (`CellIcon.lettersPt`, `cellIconSide`), 12 pt for 11, and stands where the cell's words
  are aligned: at the foot, in the middle or at the top, over the whole height of merged cells (`drawnIcon`, `src/layout/styled-layout.ts`).
- **Change:** the triangles of 3Triangles are half as high as the yellow one of 3Signs, .84 by .44 of the square, as in both programs' prints.
- **Inferred:** 12/11 at other sizes of letters, and that the icon follows the vertical alignment. LibreOffice does both: in our book
  of seven sizes (6 to 20 pt) its icon is as high as the letters and stands beside them.
- **Known difference:** Excel's icons are shaded pictures. Ream draws its own flat ones.
- **Not built:** a bar's 2 px inside its cell shrink with a scaled sheet in Excel; ours stay 1.5 pt.
- **Profiles:** under `libreoffice` an icon is as high as the letters (11 by 11). **Outputs:** PDF, SVG, HTML.
- **Skills, docs:** none needed.
- **Checks:** `tests/conditional-format.test.ts`, one new case and two changed. Four of 654 corpus workbooks have icons, on
  twelve pages that change, none in its number of pages. Seven were looked at, five of them beside LibreOffice's: each is nearer to it
  than before, in size and in place.

### The data bars and icon sets of Office 2010 — 2026-12-23, reamkit 1.40.1 (v1 after a09e8cf)

- **What the specification says** ([MS-XLSX] CT_DataBar, CT_Cfvo, CT_CfRule, CT_IconSet, CT_CfIcon, ST_CfvoType,
  ST_DataBarAxisPosition, ST_IconSetType): `autoMin` is "the smaller of zero or the minimum value", `autoMax` the larger; a stop
  says its value in `<xm:f>`; an icon set may pick each of its icons out of another set (`custom`, `cfIcon`, `NoIcons`); the
  threshold of an icon may leave out the value that equals it (`gte="0"`, §18.3.1.11 too; `fEqual` of a CFMStateItem in an .xls).
- **Change:** all of it is read (`x14DataBar`, `withX14Half`, `pickedIcons` in `src/excel/worksheet-parser.ts`). The stops of the
  extension's icon sets were read without their values, so 3Stars, 3Triangles, 5Boxes and picked icons never appeared; an
  automatic minimum was the lowest value, so the lowest bar had no length.
- **Change:** a bar has its border, its colours below zero, its axis at zero or in the middle of the cell and the side it starts at
  (`dataBarOf`, `src/excel/conditional-format.ts`). With all values below zero the bars hang from the end of the cell. A value
  beyond a stop no longer makes a bar longer than its side of the cell.
- **Change:** a bar with no half in the extension is one of Office 2007 and has no axis: the least value has the shortest bar,
  also below zero, in the bar's own colour. It had an axis and red bars. §18.3.1.28 knows neither an axis nor a second colour,
  and Excel prints it so (**measured**, probe w6). 5 of the corpus's 25 bars are such, all in ConditionalFormattingSamples.xlsx, none
  over a value below zero.
- **Change:** each of the twenty sets has its own shapes (`src/core/drawingml/cell-icon.ts`, for pages and HTML): arrows in
  five directions, flags, stars, boxes, signs on a disc (3Symbols) and lights in a frame (3TrafficLights2). Arrows were triangles
  and flags squares; the lowest of 4TrafficLights and of 4RedToBlack is black; 5Rating has four bars, none lit at its lowest.
  They are Ream's own drawings, without Excel's shading and outlines.
- **Change:** all of it is written back (`src/excel/writer/rules-xml.ts`), within the conditions of CT_DataBar: the 2007 half has no
  lengths beside one of 0 and 100 percent, a colour stands there only if what it colours does, `min` and `max` have no
  formula. A bar, scale or icon set whose stop reads another sheet stands in the extension alone.
- **Profiles:** under `libreoffice` a bar has no border, a cell whose bar has no length has no axis, and the bar of a 2007 rule is
  red below zero, though it has no axis there either. Measured in LibreOffice's own prints: the first two in
  NewStyleConditionalFormattings.xlsx and databar.xlsx, the last in a book of five values made for it.
- **Not read:** `activePresent`, and a formula beside the bar, scale or icon set of a rule; none of the corpus's 27 such rules in the
  extension has either.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/conditional-format.test.ts`, `tests/xlsx-writer-rules.test.ts`, `tests/xls-rules.test.ts`; 33 of their 80 tests fail
  on a09e8cf. Written again, the 62 .xlsx with rules read back as before or better, and their sheets fit the schema.
- **Corpus:** of the 62 .xlsx with rules 10 have another PDF, one of them without another pixel at 100 dpi; of the twelve .xls none.
  The 16 changed pages were looked at, those of eight books and one of ConditionalFormattingSamples.xlsx beside LibreOffice's;
  none is worse. LibreOffice has 3Symbols2 on discs, which the standard calls the set without circles.

### What is protected stays protected in a written workbook — 2026-12-23, reamkit 1.40.0 (v1 after 8cf763e)

- **What was lost:** every written `.xlsx` came out with its sheets open, and nothing said so: `sheetProtection` (25 books of the corpus), `protectedRanges`
  (7) and, of an `.xls`, all of it. Written from the tree, a style table lost what a protected sheet does with a cell, so that a copy showed
  formulas their author had hidden.
- **In the tree,** so that it lasts through a change of the sheet and a caller can take it away: `ParsedWorksheet.protection` (§18.3.1.85), `.protectedRanges`
  (§18.3.1.71), `SheetDoc.protection` (§18.2.29), `XlsxCellXf.protection` (§18.8.33). An `.xlsx` states what is locked, `allows` says what is not.
  A sheet that is not protected can say what it would allow (Excel keeps the last choice): that is kept too, `on` is false then.
- **Passwords:** a file holds a hash. It goes back as it was, the sixteen bits of old as well as SHA-512 with its salt; nothing is worked out of it, nothing asked.
- **An `.xls`** ([MS-XLS], published 2025-08-19): Protect (§2.4.207), Password (§2.4.191), ObjProtect, ScenarioProtect, WinProtect, and of Excel 2002 on what
  is allowed as bits in FeatHdr (§2.4.112, EnhancedProtection). A set bit there allows, a set attribute of an `.xlsx` locks. The text puts these
  bits in the globals and lets a sheet have the record as well; LibreOffice reads a sheet's. Here the sheet's own counts, then the globals'; without
  either, choosing cells is allowed and nothing else, as in Excel 2000. **Inferred** from the text: only 15556.xls of the 12 is protected, without
  FeatHdr, and none has a range or a protected workbook.
- **Not written, and told by the loss `unread`:** the ranges of an `.xls` that name the users who may edit them. An `.xlsx` has the list as text
  (SDDL), an `.xls` as bytes. Such a range stays locked: without its list everybody could edit it. Also a password for changing the file, the
  advice to open it for reading only (an `.xlsx` keeps both), and a lock on a history of changes, since the history is not written.
- **A PDF, HTML, SVG and Markdown** lack nothing by it and get no loss: no page shows what is locked. `SheetDoc.unread` holds such things for the writer.
- **Compared:** in every `.xlsx` and `.xlsm` of the corpus that opens, what protects is the same in the original and in the copy, but for 71 empty `<workbookProtection/>` (they
  lock nothing) and the one lock on a history. No part fails a schema it did not fail before. No page changes.
- **Both profiles:** the same. **Docs:** `scope.md`. **Checks:** `tests/xlsx-writer-protection.test.ts`.

### What a written workbook gets back of the file it was read from: the conditions — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

Decided on 2026-12-23, before the parts of sheets are given back; what is not built yet is marked "to come".

- **What it is about:** the tree says what a page needs, and a file holds more: the names of cell styles, what a sheet is protected against, how a
  table is filtered, a pivot table's cache. A workbook written from the tree alone lost that without a word. Now it is taken out of the file again
  when the workbook is written, or it is reported as lost, by name. There is no third way.
- **What reading pays:** the tree keeps one copy of the `.xlsx` as it came (`SheetDoc.source`), and nothing else is done for it before a workbook is
  written. The five largest books of the corpus (0.85 to 2.7 MB) read in the same time within what the machine varies by, and take the file's own
  size more memory.
- **A book that came locked:** `SheetDoc.source` holds the opened bytes, never the password. A written copy opens without one, a `.docx` of a locked
  `.docx` too, and that is a loss (`FEATURES.encryption`, `converter/lock-loss.ts`). A book that only Excel's own password locks keeps nobody out
  and loses nothing.
- **1. An allow list.** What goes back is on a list: elements with their attributes, extensions by `uri`, parts by the kind of relationship that
  leads to them. What is not on it stays out and is a loss that names it, also what nobody has heard of yet. Lists: `WORDS`, `EXTENSIONS` in
  `writer/workbook-xml.ts`, `STYLE_WORDS`, `STYLE_EXTENSIONS` in `writer/styles-xml.ts`, `CARRIED`, `ABOUT_DATA` in `workbook-source.ts`.
  - **Elements of a sheet, to come:** `sheetPr` (tab colour, outline, code name), `sheetViews`, `sheetCalcPr`, `scenarios`, `autoFilter`, `sortState`, `dataConsolidate`, `phoneticPr`, `cellWatches`, `ignoredErrors`, `picture`, `drawing`, `legacyDrawing`,
    `legacyDrawingHF`, `tableParts`, and `controls` where they are form controls. What the tree has of a sheet (its columns, merges, breaks, page
    setup, headers, rules, validations, links) is written from the tree, as now.
  - **Parts of a sheet, to come:** drawings with their charts, pictures and diagrams, comments, threaded comments with their persons, tables, pivot
    tables with their caches, slicers, the settings of form controls and of printers.
  - **Never:** macros and names of macros, ActiveX controls, embedded objects, links by DDE and OLE, connections and query tables, maps to XML. What
    leans on one of them goes with it or becomes plain: the table of a query becomes a table, a pivot table over a connection its cells.
  - **No XML that can reach outside:** a part with a document type, or in another encoding than UTF-8, in which one could be hidden, stays out.
  - **No address outside the file** but those of hyperlinks, which pass the filter all links pass, and of the workbooks formulas read. A picture
    linked from outside stays out.
  - **Every formula in a part that goes back** passes the test the tree's formulas pass (the entry on what asks a program).
- **2. Unchanged means the content.** What the tree has as well is taken from the file only where the tree still says what the file does. The writer
  reads the part again and compares (`sameTree`), so that a change made in place counts, and a copy that says the same is no change. For a sheet
  that is all the tree holds of it (widths, merges, page setup, headers, rules, validations, pictures, shapes, notes, charts), but not what stands
  in its cells: filling in a template is what most callers do. That holds for what does not repeat a cell's content; the next point is about what does. Where a sheet has changed it is
  written from the tree, and one loss names what the tree does not have.
- **What repeats the cells brings nothing old back.** Someone who blacks out a sheet and saves it must not hand the old rows on in a part no sheet
  shows. Proven by changing a cell, writing, and looking for the old text in every part of the package (`tests/xlsx-writer-changed.test.ts`; over the
  corpus `.git/wip-excel-data/roundtrip/leak.mts` puts another number in every cell).
  - **Texts** (`sharedStrings.xml`): one that no cell shows any more keeps its place, empty. Five books have some from the start.
  - **Charts:** their copies of numbers, names and categories are written from the cells, wherever these are in the workbook and worked out
    (`writer/chart-values.ts`). What is a chart's own stays with the tree's chart: a title or labels once taken from a cell, a pivot chart's copy
    of its table, a list typed in.
  - **Tables:** the header cells are the names of the columns. In 94 tables of the corpus 323 of 325 names are the header cell's text to the letter, blanks
    at its end and line breaks (`_x000a_`) too; the two others are empty cells under `Column1` and `Column2`. So the names follow the cells, and the
    formulas that name a column follow the names (`writer/table-names.ts`). Where two header cells say the same, or one holds a number, the table is
    written without a header row and that is a loss. Inferred: that Excel offers to repair such a table; no book of ours has shown it yet.
    To come, with the labels of a totals row: they go back only where the cells of that row still say them.
  - **Another workbook's cells** (`sheetDataSet`, §18.14.12): only while a formula, a name, a rule, a validation, a sparkline or a chart of the tree
    reads that workbook (`writer/external-books.ts`). The link keeps its place, for formulas name it by its number. A loss; in the corpus only five
    books hold such values that nothing reads, all of them empty.
  - **Data of other programs** (`customXml`), and properties linked to a cell (`linkTarget`): only where every sheet still has its name and its
    cells, by a second reading of the file. Ream cannot tell what they repeat. Otherwise a loss.
  - **Pivot tables, to come:** where a cell of the source range is no longer what the file had, or its sheet is gone, the records stay out and the
    cache says `refreshOnLoad="1"`. Its `sharedItems` go back only if every value in them still stands in the source cells, else the pivot table stays
    out with a loss. The same for slicers on such a cache.
- **3. Numbers.** Cells are always written from the tree, with the tree's numbers of texts and styles. A part that names a format by its number (the
  `dxfId` of rules, tables, filters, pivot tables) or a cell style by its name goes back only together with the workbook's own style table; that
  one goes back only where it has as many formats as the tree, and gets the tree's own rule formats at its end. The numbers of sheets, tables and
  relationships stay where they are free.
- **4. Proof.** Every written part of the corpus is held against the schemas of ISO 29500-4, before and after; the originals and the
  copies of 60 books are printed through LibreOffice and compared; books of our own go through Excel.

### A written workbook opens as it did and keeps its cell styles — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

- **Found by** LibreOffice's print of 60 originals and copies: customIndexedColors.xlsx opened on its hidden sheet, five books had a cell in another
  font or a row of another height, 40 cells of one showed `TRUE` for `0`.
- **In the tree:** `Sheet.veryHidden` (§18.18.68; `hidden` is set with it, as before), `SheetDoc.activeSheet` (`activeTab`, §18.2.30), a defined name's
  `comment` (§18.2.5), `SheetDoc.source`. An `.xls` says the first two in BoundSheet8's `hsState` (2 is very hidden) and in Window1's `itabCur`.
- **`xl/workbook.xml`** gets back which program saved it, who may write it, its settings, its protection with the hashes of the passwords as they
  are, its window and the numbers of its sheets. The window opens on the sheet that was in front, or on the first that is shown where that one is
  hidden. Left out in silence, because it tells of the file and not of the workbook: the folder it lay in, the marks of its last save, its
  thumbnail, the order of its last calculation, what `docProps/app.xml` counts.
- **What fetches data as a workbook opens is not given back:** `updateLinks="always"`, `refreshAllConnections`, `allowRefreshQuery`.
- **`xl/styles.xml`** goes back whole where it still says what the tree does. It is taken apart and put together from the words of the standard
  (`knownElement`): a file by a program of its own can hold attributes Excel stops at (picture.xlsx), and a Strict one says `start` for `left`. Written
  from the tree it now names the style `Normal`, which it had left out; whether LibreOffice chose another font for that is to be seen in its next print.
- **What the workbook says of itself:** `docProps/core.xml` while the tree still says the same, its own properties, its label of confidentiality, the
  data it carries (`customXml`); of `docProps/app.xml` the company, the manager and the base its links count from (`HyperlinkBase`; three books of the
  corpus have one, a single blank, which is none).
- **Links pass the filter the links of a written `.docx` pass** (`keptHref`): web and mail addresses, files, servers' directories, telephone numbers and
  what names no scheme. Another (`javascript:` in 53734.xlsx, the only one of the corpus) is left out: the cell keeps its words, and one loss a sheet
  counts them. The base passes it too, and so does the address of a workbook formulas read, which else goes the way of a link to a program.
- **Not claimed:** that Excel saved the file. LibreOffice reads `Application` and takes the stored results and row heights of a file by Excel as
  they are, others it works out again; a copy without it can print other words (`#NAME?` for `#REF!`) or another number of pages. Known, and left.
- **A new loss, `unread`,** one for the workbook: "the workbook also has pivot tables; none of it is written". 60 books of the corpus get it, 29 for pivot
  tables, 17 for maps to XML, 11 for connections. Power Query keeps its queries in `customXml` in UTF-16; those go with the connections.
- **Compared:** all 654 books written before and after: no part fails a schema it did not fail before. The reading of the copy differs in nothing it did
  not differ in before; the core properties of 6 books, the empty tables of tdf100709.xlsx and an alignment of bug60858.xlsx are kept now.
- **Both profiles:** the same. **Docs:** `scope.md`. **Checks:** `tests/xlsx-writer-settings.test.ts`.

### The left and right rules of a Strict workbook's cells — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

- **What is true.** ISO/IEC 29500-1 Strict names the sides of a `border` (§18.8.4) `start` and `end` where a transitional file says `left` and `right`; `top`, `bottom`, `diagonal`, `vertical` and `horizontal` are the same in both. That is seen in the seven Strict workbooks of the corpus, all saved by Excel. The reader knew the transitional names only, so a cell, a rule's format and a table style of a Strict workbook had no rule at its left or right.
- **Now** `parseXlsxStyles` takes `start` for `left` and `end` for `right`, in `borders` and in `dxfs`, where the transitional name is missing.
- **Evidence.** One of the seven states such rules (57914.xlsx) and only for cell styles no cell has: no page of the corpus changes. `tests/xlsx-dialect.test.ts` reads the same border by both names; it fails on the old code.
- **Not looked at.** Whether `start` is the right side on a sheet that runs from right to left: no file of ours has one. Assumed: the left.

### What asks a program is found in every formula of a written workbook — 2026-12-23, reamkit 1.40.0 (v1 after 8b0f470)

- **Change:** `withoutPrograms` (`src/excel/writer/programs.ts`) looked at the formulas of cells and names, for links and what spells one out. It
  knows the functions that ask a program too, and looks at the formulas of conditional formats (the points of a scale among them), of data
  validation and of sparklines.
- **Functions that ask:** `RTD` (a COM server), `CALL` and `REGISTER.ID` (any library), `SQL.REQUEST` (a database), LibreOffice's `DDE`; with or
  without `_xlfn.`/`_xll.` before them, in no text and no longer word. `WEBSERVICE`, `IMAGE` and `HYPERLINK` are written: they ask the web, not a
  program, and Excel asks its user before the first two do.
- **Names for macro functions:** a defined name can call the functions of an Excel 4.0 macro sheet (`GET.CELL`, `EVALUATE`, `FILES`, `EXEC`), and no
  cell can. An `.xlsx` that does not mark such a name (§18.2.5 `xlm`) had it written. It comes to `#REF!`, with one loss under `macros`. A name of
  the workbook's own is not taken for one: `LAMBDA` makes a name a function.
- **What reads such a name** goes the same way, through any number of names, or Excel would work its cells out to `#REF!`. A name is judged by its own
  formula, so a harmless name of the same words on another sheet stays; a cell that reads those words leaves its result, whichever it meant.
- **What becomes of each:** a cell keeps its result, a name leads nowhere, a rule, a validation or a sparkline is left out: it has no result to keep.
- **Charts need no look:** a reference is written only where it comes to cells of the workbook (`chartCellSource`), else the numbers the chart
  keeps. To look at again when charts go back as their file had them.
- **Decided, not measured:** that Excel asks nothing for a rule by a DDE formula was not looked into; it is left out like a cell's.
- **Both profiles:** the same. **Skills:** `convert-documents` read anew, says nothing of it. **Docs:** `scope.md`.
- **Checks:** `tests/xlsx-writer-programs.test.ts`, eleven cases, five failing on the code before; the one on charts holds on it as well. No corpus
  workbook has any of these: all 654 are written byte for byte as before.

### A written workbook starts nothing: no DDE or OLE link, no macro — 2026-12-23, reamkit 1.40.0 (v1 after 8197a9c)

- **Change:** `writeXlsx` leaves out what makes Excel ask or start another program, and tells of it. The parts of external links were
  written as they were since the formulas are kept (`externalBookPart`), so a link to a program would have come through; a workbook
  with macros was written without them and without a word.
- **Links:** §18.14 has three kinds: to a workbook (`externalBook`), by DDE (`ddeLink`, a service and a topic: any program) and by OLE
  (`oleLink`). Only the first is written. The others leave an empty part in their place, since a formula names a link by its number.
  A part that has entities of its own, or that is no such part, is not written either.
- **What reads them:** a formula that names such a link, or spells one out (`program|'topic'!item`, LibreOffice's `DDE(…)`), leaves its result;
  a defined name that does comes to `#REF!`. A bar in a text, a quoted sheet's name or a column's is no link.
- **Macros:** `SheetDoc.macros` says that the file has a Visual Basic project, a macro sheet of Excel 4.0 or names for macros (§18.2.5 `function`,
  `vbProcedure`, `xlm`; [MS-XLS] ObProj, BoundSheet8's type, Lbl's flags). Such names are left out of the tree of an `.xlsx` too, as they were of
  an `.xls`'s.
- **Told of:** one loss for the links and what read them (`formulas`), one for the macros (`macros`); `strict` refuses the workbook.
- **Decided, not measured:** ActiveX controls and embedded objects stay out for the same reason when controls and pictures are written.
- **Both profiles:** the same. **Skills:** `convert-documents` read anew, says nothing of it. **Docs:** `scope.md`.
- **Checks:** `tests/xlsx-writer-programs.test.ts`, seven cases, all failing on the code before. No corpus workbook has a DDE or OLE link
  (43 link parts, all to workbooks); four `.xls` have macros and say so now.

### Workbooks saved without results are worked out — 2026-12-23, reamkit 1.40.0 (v1 after 8197a9c)

- **Change:** a formula whose result an `.xlsx` does not have is worked out as the file is read (`src/excel/calculate-on-opening.ts`,
  `src/excel/recalculation.ts`), with the engine of the conditional formats. The cells, the charts and slicers, Markdown and an
  `.xlsx` written from it have the results. Before, they showed the 0 the writing program had put there, or nothing.
- **Which:** every formula, where the workbook asks for it (`fullCalcOnLoad`, §18.2.2) or names no version of Excel that calculated
  it (no `calcId`); else only a cell that stores no result at all. One written by LibreOffice names no version either, but
  has all of `iterateCount`, `refMode`, `iterate` and `iterateDelta`, and its results stand. One calculated by hand (`calcMode="manual"`)
  keeps what it stores, and a cell without a result is told of: our choice.
- **Never guessed:** a formula that cannot be worked out, and all that use it, keep what is stored. A loss (`formulas`) counts them
  for each sheet and names the three commonest reasons; where nobody asked for the calculation, only those that store 0 or
  nothing. `TODAY()` takes the `now` of the options, and is told of without it.
- **Inferred, not asked of Excel:** that it works out a workbook without `calcId`. A list of twelve probe books is ready
  (`.git/wip-excel-data/calc/probes`).
- **LibreOffice** goes by the program `docProps/app.xml` names, measured on variants of tdf147955.xlsx: under "Apache POI" it
  works out a stored 0 and lets a stored 7 stand, under "Microsoft Excel" the 0 stands too. A cell without a result it works out
  always, and `fullCalcOnLoad` changes nothing.
- **How:** each formula once, those it needs before it; a formula in a circle is told of. Shared formulas are moved to their
  cells, an array formula fills its range, one in a single cell takes its own row or column of a range, as before Excel had
  spilling. `SUBTOTAL` knows the rows that are hidden. A stored `#SPILL!` stays.
- **A copy written again** says of an `.xls`, and of LibreOffice's files, that the results are there: every setting and no version, so
  that reading it works nothing out, and Excel does (`calculated` in the tree).
- **Not so:** an `.xls` keeps what it stores. `TODAY()` in a cell with a stored result stays the day it was saved. `NOW()` has no
  hour.
- **Both profiles:** the same.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/xlsx-calculation.test.ts`, 15 cases, 14 failing on the code before. Of 654 workbooks four change:
  tdf147955.xlsx has 892.75, 130.25 and 762.50 for its zeros, bug60858.xlsx 0.00 and 0 for four empty cells, and tdf98481.xlsx its
  sums to the right as numbers, where they were text, all three as LibreOffice shows them. tdf76047_externalLink.xlsx looks
  the same and says that six formulas point into another workbook.

### A workbook written again keeps its formulas — 2026-12-23, reamkit 1.40.0 (v1 after bac6c68)

- **Change:** the formulas of an `.xlsx` and of an `.xls` are in the tree (`WorksheetCell.formula`) and are written beside their results. They were
  left out without a word: 217 of the corpus's `.xlsx` have any, and a workbook read and written was one of numbers alone.
- **As the file has them:** a shared formula stays shared, by its number, so that reading a workbook to print it works no formula out for
  each cell (no slower with 13,176 of them, 51710.xlsx); an array formula keeps its cells, and one that spills (`cm`, 3 workbooks) its part
  `metadata.xml`. The text of a result stands in its cell, `t="str"`.
- **`.xls`:** the texts are those the rules of conditional formats are read with, `biffFormulaText`; formulas that share one (`SHRFMLA`)
  each get their own, an array's (`ARRAY`) stands in its first cell. It costs 5 µs a formula, 50 ms for the 10,197 of 15228.xls. A cell
  whose formula comes to a text without a character is kept: it was left out, with its borders (15556.xls, 1,047 cells in two files).
- **How a workbook is worked out** (`<calcPr>`, §18.2.2) is written as it was stated: by hand, in circles, with the digits shown. `calcId` says
  which Excel left the results, and stays. An `.xls` has none, and Excel works through what is written from one as it opens it.
- **Other workbooks** (§18.14, 26 files): `[1]` in a formula is the first of the workbook's external parts, so these are kept as they are, each
  at its place, also one whose part is missing. Nine files were written with names that read `[1]` and nothing for it to mean.
- **Told of:** formulas the file does not spell out, by sheet, their results kept: a data table's, a shared one without its first cell, and
  those of an `.xls` that read another workbook or have tokens without words here (10 in 13796.xls and 14330-1.xls).
- **Checked:** the trees of 637 workbooks have the same formulas before and after; of 26,128 formulas none names a sheet, a table or
  a workbook that is not there, but for those whose own file has none (empty_ext_defined_name.xlsx and five more).
- **Inferred:** that Excel takes them. No written workbook was opened in Excel.
- **Left out:** `ca`, which says a formula is to be worked out each time: a volatile function is in any case.
- **Both profiles:** the same. **Skills:** `convert-documents` read anew, says nothing of it. **Docs:** `scope.md`.
- **Checks:** `tests/xlsx-writer-formulas.test.ts`, 15 cases, 14 failing on the code before. Two of the 12 `.xls` print otherwise: 15556.xls has
  the rule under a cell it had lost, 15228.xls the same picture.

### A workbook written again keeps its theme, its page bands and what it says of itself — 2026-12-23, reamkit 1.40.0 (v1 after bac6c68)

- **How it was found:** each of the 654 corpus workbooks was read, written with `writeXlsx` and read again, and the two trees were
  compared, as were the elements and attributes of the parts. 631 of them differed in more than the ids of relationships, and the loss
  report had a word on two, about charts; 224 do now, most by the parts listed under "Open".
- **Written now, by the number of workbooks that have it:** what a workbook says of itself (`docProps/core.xml`, 608); its theme, as
  its part is, with the pictures it names and `defaultThemeVersion` (525); a font's colour as the workbook named it (472), its scheme (416),
  its charset (187) and the line through its text (7); the words above and below a page (§18.3.1.46, 105); whether notes (74) and headings (12)
  are printed; number format, borders and what is turned off of a rule's format (28, 21); table styles of the workbook's own (15);
  the formats Office 2010's rules carry (10); a sheet that is a chart as one (§18.3.1.12, 9); a hidden name as hidden (§18.2.5).
- **A colour by its name** (`theme`, `indexed`, `rgb`) is written only where that name comes to the colour the tree has; elsewhere the colour
  itself is. A theme in the namespace of ISO 29500 Strict is put into the transitional one, for the workbook written is transitional
  (eight files); one in the namespace of a beta of Excel 2007 (sample-beta.xlsx) is left out, and its colours are written as they are.
- **What Excel would have offered to repair:** a rule for words that are missing had `operator="notContainsText"`, which is no name
  (§18.18.15); the icon sets of 2010 and rules that read another sheet stood in the element of 2007; a control character, half a
  surrogate pair or a carriage return went into a cell as it was, and is spelled `_x0001_` now (§22.9.2.19), as is a text that looks so;
  a cell the file states twice was written twice; `<cellXfs>` could have no `<xf>`.
- **How:** the parts of many elements are written in `src/excel/writer/`: `styles-xml.ts`, `rules-xml.ts`, `media.ts`, `xml.ts`.
  `corePropertiesXml` (`src/core/opc/core-properties.ts`) is the one `.docx` is written with too, each with its own escaping.
- **Checked against the schemas** of ECMA-376: 3,977 parts of 637 workbooks. What is left is what the file had (an attribute `panose` of
  one digit, a cell of type `d`, which the first edition's schema does not have) and `xml:space`, which Excel writes as well.
- **Inferred:** that Excel opens them. No written workbook was opened in Excel.
- **Open, not written and not told of yet:** formulas (217 workbooks, the entry above), shapes (43), notes (38), pivot tables (29), pictures (28), runs of a
  text (23), links (20), controls and embedded objects. A fill's or a border's colour by its name: the colour itself is written.
- **Both profiles:** the same; a profile has no part in it.
- **Skills:** `convert-documents` read anew, says nothing of what is kept. **Docs:** `scope.md`.
- **Checks:** `tests/xlsx-writer-keeps.test.ts`, 25 cases, 21 failing on the code before.

### A line of a table in HTML is as high as its letters make it — 2026-12-24, reamkit 1.40.1 (v1 after 5baf65c)

- **Change:** in a table, not one of a worksheet, a paragraph has the face and the size of its smallest letters, and its spacing
  counts in lines of the face and not in letter sizes. Rows of small letters stood too high, all others too low.
- **Why:** a line in CSS is no lower than the font of its paragraph (CSS 2.1 §10.8.1), a browser's own 12 pt where none is told,
  and `line-height:1` is the size of the letters, where one line of Word's (§17.3.1.33 `w:spacing`) is what the face makes it, 1.15
  of the size in Arial and 1.22 in Calibri, and one of PowerPoint's 1.2 in every face (§21.1.2.2.5 `a:lnSpc`).
- **How:** `cellLetters` in src/html/html-writer.ts, from `wordLineOf` and `SLIDE_LINE`, the page's own rules; an empty paragraph
  from its mark (§17.3.1.29); Times New Roman's line where Word does not know the face. Lines stated in points keep their height.
- **Measured** in Chrome against the page's rows: of 2059 rows in 242 Word files 1479 are nearer (by over half a point) and 194
  farther, the mean distance is 6.89 pt and not 8.03; bug59058.docx is off by 113 pt over 149 rows and not by 1,823. Of 299 in 53
  decks 37 are nearer and 9 farther. The farther ones are other faults that weigh more in higher lines: a word that breaks where
  the page's does not, fdo68607.docx's text box, which widens the column it stands in, rows of an exact height, which HTML lets grow.
- **Outputs:** HTML of 191 of 1133 Word files, 26 of 496 decks and 17 of 400 PDFs. No sheet, no other output. WebKit agrees with Chrome.
- **Open:** the text outside tables has the browser's line still.
- **Skills, docs:** none says how high a line in HTML is.
- **Checks:** tests/html-table-lines.test.ts, six, all fail on the code before.

### Raised and lowered letters in HTML are as small and as far off the line as on the page — 2026-12-24, reamkit 1.40.1 (v1 after the links in HTML)

- **Change:** a super- or subscript is written at the size and the distance the page gives it. It had its run's full size, stood
  where a browser puts a `sup`, and made its line higher. The marks of notes and comments have their run's looks as well.
- **How:** the rules moved out of src/layout/styled-layout.ts into src/core/fonts/letter-scripts.ts, for the page and HTML alike:
  Word's by the face (§17.3.2.42; `wordScriptPlace`, by its name alone in `wordScriptOf`, Arial's where the name is not known), and
  two thirds of the size, a third up or a sixth down, elsewhere, or the distance a slide states (`flatScriptPlace`). The tag has the
  run's own size and stays on the line, the letters in it are small, moved and of no height: so the line is as high as the page's.
- **Corpus:** 96 of 2634 files have such letters, 609 paragraphs of 89 change their height in Chrome, freeculture.pdf's by 1,054 pt
  in all. The PDF pages of the 85 that are no PDF themselves are the same byte for byte.
- **Open:** a cell's whole font set in superscript (`vertAlign` of a font in styles.xml) is read by no output; the runs of a cell's
  text are. HTML writes no `w:caps`, `w:smallCaps`, `w:spacing`, `w:position` and `w:w` of a run.
- **Skills, docs:** none says how such letters look in HTML.
- **Checks:** tests/html-raised-letters.test.ts, all four fail on the code before; tests/drawing-symbols.test.ts for slides.

### A link in HTML is blue and underlined where its letters are — 2026-12-24, reamkit 1.40.1 (v1 after the headings in HTML)

- **Change:** an `a` has the colour of what it stands in and no line. A browser paints one blue and underlines it, so a link whose
  letters the file has plain, as a table of contents' and those of most PDFs, looked like no page of it. One in Word's Hyperlink
  style is blue and underlined still: its letters say so.
- **How:** two rules of `BASE_CSS` (src/html/html-writer.ts): a link is underlined while the pointer is on it, so that one with
  plain letters is found.
- **Corpus:** 77 of 2634 files look different, no slide: links of 32, the marks of notes in 26 and those of comments in 21, plain
  as on the page.
- **Known:** nothing tells a plain link from the text round it until the pointer is on it, as in Word and in a PDF.
- **Skills, docs:** none says how a link looks in HTML.
- **Checks:** tests/html-own-styles.test.ts, one more, which fails on the code before.

### A heading in HTML is as bold and as large as its letters — 2026-12-24, reamkit 1.40.1 (v1 after 5420aa8)

- **Change:** `h1`–`h6` and `th` take the size and the weight of what they stand in. A browser's own style sheet makes a heading
  bold and gives its line the room of letters of 24, 18, 14, 12, 10 and 8 pt, and a heading row's cell bold (HTML Standard, Rendering).
  Letters the file has light, as every heading of Word since 2013, were bold, and small ones stood in lines too high.
- **How:** two rules of `BASE_CSS` (src/html/html-writer.ts). The tags stay, for readers of the structure.
- **Rest of a browser's sheet,** looked through: margins, the spacing and the alignment of tables were reset before; links and
  raised letters are entries of their own; `dir` cuts a run off from its neighbours' order, as Word does with one of `w:rtl`.
- **Corpus:** 166 of 1533 .docx, .doc and .pdf files look different, no slide and no sheet: in 78 of them letters are no longer
  bold, in 153 headings of another height (906, 7,073 pt less in all), measured in Chrome.
- **Known:** where a heading's lines are single and its letters small, they are now as low as those of any paragraph in HTML,
  lower than on the page: CSS counts a line in sizes of its letters, Word in lines of the face (fdo69649's contents).
- **Skills, docs:** none says how a heading looks in HTML.
- **Checks:** tests/html-own-styles.test.ts, both fail on the code before.

### A Word table's columns are what its cells ask for in HTML — 2026-12-23, reamkit 1.40.1 (v1 after the automatic width in HTML)

- **Change:** the `<col>`s of a Word document's table are as wide as its cells ask (§17.4.72 `w:tcW`), as on the page and in Word,
  and no longer what the saved grid says. A share is written as a share. A column no cell gives a width has none in an autofit
  table, where the browser fits it to its text, and the grid's in a fixed one, whose own width is the sum of its columns.
- **How:** `askedColumns` (src/layout/word-table-columns.ts) stands beside `wordColumnWidths` and reads the cells with the same
  functions; it stops where the text would have to be measured. A grid that agrees with its cells stands, as on the page.
- **Corpus**, measured as below: 53 files' HTML changes, in 40 tables of 19 files something moves. 11 tables come nearer to the
  page by over 2 pt (fdo76586, 322 pt off, and n780645, 194, now stand right), 2 go farther: table-position-15 by 11 pt, whose
  indented table the page makes narrower to fit, and FDO76312, three of whose four columns ask for nothing and share a stated
  width otherwise in a browser than on the page (35 pt).
- **Not followed:** the 'libreoffice' profile's grid; HTML knows no profile.
- **Skills, docs:** `scope.md` says already that columns are laid out from the cells and not the grid.
- **Checks:** tests/html-word-tables.test.ts, the four on columns; three fail on the code before.

### A Word table of an automatic width is as wide as its columns in HTML — 2026-12-23, reamkit 1.40.1 (v1 after ee57978)

- **Change:** a table's width of 0, which is how Word writes an automatic one (`<w:tblW w:w="0" w:type="auto"/>`), is no width in
  HTML, nor is a share of 0 or any width typed `auto` or `nil`. It was written `width:0pt`, and a browser squeezed every column to
  its longest word, since the first HTML writer (4119a06). The page's own rule (`statedWidth`, src/layout/word-table-columns.ts)
  was right.
- **How:** `emitTable` (src/html/html-writer.ts) asks for the type and for more than 0.
- **Corpus**, measured in Chrome with Carlito and Caladea for Calibri and Cambria, against the columns of our own pages: of 401
  tables in 222 Word files 342 are as wide as on the page (within 4 pt or 2 %), 192 were. 154 files change. The rest are mostly
  11 pt narrower: Word stands a table out of the text by its cells' margins, and a browser keeps one of no width inside it.
- **Others:** the .docx writer writes the type and the 0 back as they were, Markdown has no widths, a slide's table states none.
- **Skills, docs:** none says how wide a table is in HTML.
- **Checks:** tests/html-word-tables.test.ts, two of its three on the width fail on the code before.

### A word too long for its cell is broken in a sheet's HTML — 2026-12-23, reamkit 1.40.1 (v1 after the rows of a sheet in HTML)

- **Change:** in a cell whose text wraps, a word wider than the column goes on on the next line, as in Excel and in the PDF.
  A browser let it run on over the cells beside it, whatever they held. A text that does not wrap was already cut at the next
  cell with something in it.
- **How:** `overflow-wrap: break-word` for the tables of sheets (`SHEETS_CSS`, src/html/html-writer.ts). `mostLines` counts such
  lines too: any two on end hold more than one's width, so that a text of a width of n columns has 2n - 1 at most.
- **Corpus**, measured in Chrome with Carlito and Caladea for Calibri and Cambria: words left a wrapping cell in 3672 cells of 11
  of 545 workbooks, 3609 of them over a cell that holds something; none does now, but for 13 heads of 15228.xls that are centred
  across several columns. Rows that may grow do so for the new lines in three: no_drawing_patriarch.xlsx, whose addresses of a
  hundred letters are the 3522 cells, 49273.xlsx and pivottable_invalid_formats.xlsx.
- **Known:** in a browser without the sheet's own face a stand-in may be wider than the column that was fitted to the word, and
  the word is broken where Excel has room for it.
- **Measured since** in Excel for Mac 16.118 (our probes hgt2 and hgt2v, 23.12, the second signed as Excel's own file, printed alike):
  a row that states a height without `customHeight` is fitted to its text as one that states none. 15 and 30 pt grow for three
  lines and for a word broken in three, as Ream has it on paper and in HTML. 75 pt with one line shrinks to that line.
- **Known difference:** Ream keeps such a height where the text asks for less. One row of one corpus workbook is so
  (tdf166724_cellAnchor.xlsx, 85.5 pt over one line).
- **Skills, docs:** scope.md says it; the skills say nothing of long words.
- **Checks:** tests/sheet-html-rows.test.ts, "have a word too long for its column broken", fails on the code before.

### The rows of a sheet are as high in HTML as the sheet says — 2026-12-23, reamkit 1.40.1 (v1 after 05ae07e)

- **Change:** a browser draws a worksheet's row at the height the sheet states, so that pictures, charts, notes and boxes,
  which stand at their distance from the sheet's corner, stand beside the cells they belong to. 15556.xls had its arrows a
  row and a half too high over the cells, and the notes of 15228.xls lay over figures they are not about.
- **What raised a row**, each measured in Chrome (the height of every `<tr>` against the one it states):
  - The line of a `<p>` is no lower than its own letters would be, 12 pt where nothing says otherwise, however small the
    letters in it (CSS 2.1 §10.8.1, the strut). A sheet's `<table>` has the size of its smallest text.
  - What repeats to fill a cell (`* ` in a format) and the `####` stood in boxes of 1.2 lines. They take one now, and
    a character of no width holds a fill of blanks on the line.
  - A raised or lowered letter made its line higher, and the button of a list was 9.75 pt in a row of 3.75.
  - A row of a stated height grew for a text that wraps. It is cut now, at whole lines from the first, as on a page
    (`textFit`, src/html/html-writer.ts), and one line taller than its row is cut above and below.
- **A row that grows with its text** still does, by the browser's own lines, up to `TableProperties.tallestRow`. A row
  does not for a merged cell, nor for one that `leavesRowHeight`.
- **How many lines a text comes to** only a browser knows. `mostLines` counts the most there can be, each letter as wide as
  it is high; a cut below the last line does nothing.
- **Corpus:** 654 workbooks, 883 sheets of 556 files have rows with a height. A row unlike its height by more than 0.4 pt
  stood in 95 sheets of 54 files, and stands in 20 of 17, all of them texts that wrap in a row that may grow. Of 91 sheets
  with drawings 29 had one, 2 have. 96 tables are nearer to their height, by up to 3694 pt (57523.xlsx, a list of 6800
  letters in a row of 15 pt); none is farther by more than the browser's rounding.
- **Every** sheet's HTML differs, by the two rules of the style sheet and the table's font size.
- **Open:** a table of a Word document or of a slide has the same line of 12 pt under smaller letters, and is left as it was.
  A browser that does not know `overflow: clip` (Safari before 16) cuts such a text at the cell's sides as well.
- **Skills, docs:** scope.md says it; the skills say nothing of row heights.
- **Checks:** tests/sheet-html-rows.test.ts, 7 cases, 6 failing on the code before; the seventh holds a document's table.

### No row of a sheet grows past 409.5 points — 2026-12-23, reamkit 1.40.1 (v1 after a09e8cf)

- **Change:** a row that grows with its wrapped text ends at 409.5 pt, scaled as the sheet is, and shows the whole lines
  that fit in it from the first. It grew to the text's height, over as many pages as that took.
- **Measured** in Excel for Mac 16.118 (our probe hgt1, 23.12, sheets top, foot and longer): the row of a text of 30 lines
  and that of one of 72 both print 381 to 382 pt high where an automatic row of 15 pt prints 14, which makes 409.5.
- **Why:** 409.5 is also the greatest height Excel lets a row be set to.
- **How:** `TableProperties.tallestRow`, set in src/excel/print-model.ts; `layoutTableRow` in src/layout/styled-layout.ts ends
  the row there and cuts its cells as those of a row of an exact height. A row that states more than that has it.
- **LibreOffice** has no such end: its row fills the page. The 'libreoffice' profile keeps that.
- **Known difference:** of the lines there are Excel sets as many as fill the row, the last in part, beginning with the
  first, and aligns that block: at the cell's foot it cuts the first line and in the middle the first and the last alike.
  Ream shows whole lines from the first, so that a cell never ends in half a line.
- **Outputs:** PDF and SVG of .xlsx and .xls.
- **Open:** the texts of a merged range, which grow no row in Excel either.
- **Skills, docs:** scope.md says it; the skills say nothing of row heights.
- **Checks:** tests/sheet-page-edges.test.ts, "a row that grows with its text": two of three fail on the code before. Of
  654 workbooks one changes: CVLKRA-KYC_Download_File_Structure_V3.1.xlsx, page 18, whose cell of 42 lines ends 23 pt sooner.

### What a cell states of the rules at a page's end — 2026-12-23, reamkit 1.40.1 (v1 after a09e8cf)

- **Change:** the first row of a page has at its top what its own cells state there. It also had the foot of the row before
  it, which stands on the page before.
- **Measured** in Excel for Mac 16.118 (our probe hgt1, 23.12): a row's foot is drawn at the foot of its page and not again
  at the top of the next; a row's top is not drawn at the foot of the page before. The sides at a page's side go the same
  way, as they did. LibreOffice prints the probe alike.
- **How:** `CellLayout.pageTopSegments`, the top as the cells of the row state it, is worked out with the rules two cells
  share (`withSpannedRules`, src/layout/styled-layout.ts) and taken by `sheetRowOnPage` for the first row of a page of a
  sheet's table (`TableBlock.isSheets`). Under title rows repeated there, the rule between is that of the two rows that
  meet. Printed gridlines and headings keep their line there.
- **Outputs:** PDF and SVG of .xlsx and .xls, in every profile. A Word table goes by Word's rules, as before.
- **Corrects** the open point of the entry on the rules round a merged cell below: Excel does not draw at the foot of a page
  the top the row after it states.
- **Skills, docs:** none; neither speaks of rules at a page's end.
- **Checks:** tests/sheet-page-edges.test.ts, "the rule between two rows a page break parts": three of four fail on the code before. Of 654
  workbooks ten change, 49 pages of their 428, all by a rule at the top of a page that is gone; 36 of them in
  tdf131575.xlsx, under its printed headings. LibreOffice's page 2 of 49156.xlsx and page 23 of
  Excel_file_with_trash_item.xlsx have none there either.

### The crop of a picture in VML and in a .doc — 2026-12-23, reamkit 1.40.1 (v1 after f787297)

- **Change:** the part of a picture its frame shows is read from VML (§14.1.2.11 `v:imagedata @cropleft` and its like:
  65536ths with an `f`, a fraction or per cent) and from the shape of a picture in a .doc (`cropFromLeft` and its like,
  [MS-ODRAW] §2.3.23.1–.4): in a line of text, floating, and in a .doc's group. Below nought it leaves the frame free, as
  elsewhere. The whole picture was pressed into the frame.
- **The frame** is what is left after the cut in both. VML's box is; a .doc's is its natural size times `mx` and `my`, which
  [MS-DOC] PICMID defines as the final size over the size before any cut. 53379.doc bears it out: 1195 by 1440 twips, 0.830,
  where the part left of 2225 by 1765 is 0.835.
- **How:** `vmlCrop` (src/word/drawing-parser.ts) and `pictureLook` (src/word/doc/doc-text.ts), both through `statedCrop`. A
  picture in a line is built by one function for DrawingML and VML (`inlineImageOf`, src/word/document-parser.ts); VML's own
  copy of it passed no crop on.
- **Corpus:** of 1133 Word files 4 are read otherwise: tdf99135.docx (a picture whose lower half is cut off showed it),
  n764745-alignment.docx, ole-anchor.docx and 53379.doc, whose arms on page 1 were squeezed to two thirds of their width.
- **Assumed:** that Word prints them so; no print of one was made. LibreOffice cuts the first as Ream does now, and squeezes
  the arms of 53379.doc, which the 'libreoffice' profile does not follow.
- **Open:** a crop in the PICF of Word 6 and 95, whose four fields [MS-DOC] says are nought and to be ignored since Word 97; a
  crop in the VML of an embedded object on a sheet or a slide. No corpus file states either.
- **Skills, docs:** scope.md says it; the skills say nothing of crops.
- **Checks:** tests/legacy-picture-crop.test.ts, 7 cases, 6 failing on the code before.

### EMF and WMF pictures are drawn in HTML — 2026-12-23, reamkit 1.40.0 (v1 after 27a2074)

- **Change:** HTML holds an EMF or WMF picture as an `<svg>` of the same lines, areas, words and bitmaps a page draws
  (MS-EMF, MS-WMF). It was left out, and told of since the entry on pictures left out. Alone in a paragraph, in a line of
  text, on a slide and on a sheet; of .docx, .doc, .pptx, .ppt, .xlsx and .xls.
- **How:** `metafileSvg` (src/html/metafile-svg.ts) writes the primitives of `metafileOf`; `scaledText`
  (src/core/metafile/text-size.ts) is the one rule of a text's size and width, for the page and for HTML. `pictureHtml`
  in html-writer.ts is what every picture goes through. The whole picture is drawn, and its frame is a view of it
  (`viewBox`), so that a crop, past its edge too, is the view. The same picture shown again in the same proportions and
  colours is a `<use>` of the first, whatever its size and its crop.
- **Words** are `<text>`: they can be found, and selected where the picture is written. `textLength` is as long as the
  record says; the last character's advance counts only where it is within a quarter of an em of a usual one, for MathType
  puts the room to the next sign there. A browser that lacks the face stretches the letters with it, unless they are spaced
  out. Spaces at a text's ends, which SVG drops, are written as no-break ones.
- **Lines** are half a point wide at least: a browser draws a thinner one paler, and most metafiles state none.
- **Colours** a document changes (`a:clrChange`, a wash, a duotone) are changed in lines, areas and words, as on the page.
- **Not a loss:** a metafile without any record that draws is shown empty (three formulas in 23884_defense_FINAL_OOimport_edit
  .ppt and 42474-2.ppt). One that cannot be read, or has nothing but records not played, is told of as before.
- **Outputs:** HTML alone. The page's drawing is what it was, and Markdown still leaves a metafile out.
- **Corpus:** of 2235 files 82 change (34 .pptx, 32 .docx, 7 .ppt, 6 .xlsx, 2 .xls, 1 .doc), 349 pictures, 68 of them as
  another showing of one; all else in those files is what it was, and no text can be read otherwise. The 269 different
  metafiles were looked at beside the page's drawing of them. The 82 files grow from 43.9 to 47.6 MB; the most, tdf133448.docx,
  by 1.2 MB and 66 ms, 23884 by 0.35 MB and 0.12 s. In two .docx one that fills a shape is still left out.
- **Open:** a turn, a mirror and an opacity are drawn for no picture in HTML; one that fills a shape is left out, and told
  of; the words of one shown again cannot be selected; bitmaps inside one keep their colours when it is recoloured. A
  gradient or a flood fill inside a metafile is not drawn and not told of, in any output; no corpus file has one.
- **Skills, docs:** scope.md says it, and no longer that every omission inside a metafile is told of; the skills say nothing
  of metafiles.
- **Checks:** tests/html-metafiles.test.ts, 10 cases, and one changed in tests/web-picture-losses.test.ts.

### A picture that fills a shape, in HTML — 2026-12-23, reamkit 1.40.0 (v1 after bcea54b)

- **Change:** the picture a shape is filled with (`a:blipFill`, §20.1.8.14; its like in VML, a `.doc` and a `.ppt`)
  stands in the shape in HTML: stretched, or into a part of its box (`a:fillRect`), cropped (§20.1.8.55), laid side by
  side from its anchor and mirrored by turns (§20.1.8.58), and as see-through as the file says. So does a slide's picture
  with an outline of its own (`p:pic`, §19.3.1.37), the ground of a slide, and the picture nodes of SmartArt. The shadow
  is that of what is seen of it. HTML drew the outline and the line with nothing in them.
- **Why now:** customshape-bitmapfill-srcrect.pptx had its picture until the outline of a `p:pic` was read (see "A picture
  on a slide: its frame, its crop, its colours and its shadow"). It is the one corpus file that lost a picture that way; the others had never shown theirs.
- **How:** `shapePicture` (src/html/shape-picture.ts) says where the picture lies, `pictureSvgDef`
  (src/core/drawingml/shadow-svg.ts) makes the SVG pattern of it; shadows in SVG are painted with the same one.
- **A mistake of ours in that pattern,** in SVG shadows too: browsers count what a `<pattern>` holds from the corner of
  its cell, so a cell at `x="-20"` took the picture 20 back, and one that starts away from the corner of its box lay in
  it. The cell is at nought now and `patternTransform` alone moves it. Seen in headless Chrome beside the PDF, on eight
  shapes (tiles from three anchors, mirrored each way, insets, a mirrored shape) and dml-shape-fillbitmapcrop.docx.
- **The shadow of a mirrored tile** is mirrored with it, in PDF, SVG and HTML.
- **Losses,** `images`, `degraded`: a picture shown in its own colours that the file recolours (tdf123684, themes,
  greysscale-graphic, tdf112209.pptx; overtaken the same day, see *A picture in HTML has the colours the file gives it*),
  and one held level in a turned shape, which turns with it (no corpus file). An EMF
  or WMF is told of as everywhere in HTML.
- **Skills:** `convert-documents` read anew, says nothing of it. **Docs:** `scope.md`.
- **Counted:** 57 of 2283 corpus files show more pictures in HTML (41 .pptx, 3 .ppt, 13 .docx; 256 pictures), none fewer. 24 of them
  looked at in headless Chrome before and after; tdf134174.pptx and dml-shape-fillbitmapcrop.docx have the picture where
  our PDF has it, LibreOffice's page of the first too. A picture shows as large as the slide where it is the slide's
  ground, since HTML lays the parts of a slide under each other.
- **Checks:** `tests/html-shape-pictures.test.ts` (eight), two in `tests/slide-pictures.test.ts`.

### Pictures that HTML and Markdown leave out are told of — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

- **Change:** a loss for every picture HTML or Markdown leaves out, once for each kind:
  an EMF or WMF (HTML draws them since the entry on metafiles in HTML), one that fills a
  shape (Markdown alone since the entry on such pictures in HTML), one behind the pages, one whose bytes the file
  does not hold, and, in HTML, one whose format is not known, which Markdown told of
  already. A JPEG 2000 goes out as it is and is told of as degraded, since few
  browsers show one (a TIFF is a PNG there since the entry on it). The bytes of both outputs are what they were.
- **Why:** slide 2 of 23884_defense_FINAL_OOimport_edit.ppt has a table that is a WMF. It
  was missing in HTML, and the report was empty.
- **How:** `webPicture` (src/core/web-picture.ts) is the one rule of what a browser can be
  given, for both writers. Pictures the caller asked Markdown to drop are told of in one
  loss, as before.
- **Corpus** (2283 files, 49 of which cannot be read): HTML and Markdown leave out an EMF
  or WMF in 82 files, a picture that fills a shape in 58, one without bytes in 6, one
  behind the pages in 2; 4 keep a TIFF.
- **Open:** a picture the file only links to is told of twice in a .pptx, by the reader and
  by the writer. Neither the pictures of headers and footers nor what a chart left out of
  Markdown is filled with is named: the loss of the whole stands for them.
- **Skills, docs:** scope.md says it; the skills say nothing of single losses.
- **Checks:** tests/web-picture-losses.test.ts, 6 cases, 5 failing on the code before.

### One reading of a crop, past the picture's edge too — 2026-12-23, reamkit 1.40.0 (v1 after 8d5e07c)

- **Change:** a crop below nought (`a:srcRect` with a negative edge, §20.1.8.55; a
  negative `cropFrom…`, [MS-ODRAW] §2.3.23.1–.4) leaves that part of the frame free in
  .docx and .xlsx as well. There it was read as no cut, and the picture filled the
  frame; .pptx, .ppt and .xls had it right.
- **How:** `statedCrop` (src/core/drawingml/picture-frame.ts) is the one reading, signed,
  behind `parseSrcRect`, `srcRectCrop` and `pictureCrop`. The page, HTML and the
  written .docx take the signed crop as it is. `cropInFrame` parts it into what is cut
  and what of the frame is filled, for slides and for shapes filled with a picture,
  whose ground, line and shadow need the two apart.
- **No crop** is one that leaves nothing of the picture in the frame, whichever way its
  edges add up (`l="120000" r="-60000"`): the picture is shown whole, as before.
- **PDF/A-1:** what is see-through over the free part is mixed with what lies under the
  picture, not with a colour of it (src/pdf/page-ground.ts).
- **Assumed:** that Word and Excel leave the room free as PowerPoint does; LibreOffice
  does so for Word's. The line round a Word picture stays round the whole frame, and so
  does its shadow.
- **Open** then: a crop in VML and in a .doc, read since the entry on them.
- **Skills, docs:** scope.md says it; the skills say nothing of crops.
- **Checks:** a case more in each of tests/image.test.ts, tests/html-picture-crop.test.ts,
  tests/pdfa-1-transparency.test.ts and two in tests/sheet-picture-crop.test.ts; all
  but the .xls one fail on the code before. Corpus: of the 61 files that state a crop
  or are a .ppt or an .xls, two change in PDF: tdf125657.docx, whose picture ends short
  of its line as in LibreOffice, and fdo76803.docx, by less than a point. Only the first
  changes in HTML; the other's picture is in its header.

### A cropped picture is cropped in HTML too — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change:** HTML shows the part of a picture its crop leaves, for every format that
  has pictures: `a:srcRect` (§20.1.8.55) and the `cropFrom…` of the binary ones
  ([MS-ODRAW] §2.3.23.1–.4). It was the whole picture, squeezed into its frame, and
  no loss said so. PDF, SVG and .docx had it right.
- **How:** `imgHtml` (src/html/html-writer.ts): the picture as large as its whole is at
  the scale the frame gives it, in a `<span>` of the frame's size that hides the rest.
  What a slide's picture has behind it (`backCss`) goes on a second `<span>` round that.
  Where nothing is cut the `<img>` is what it was, to the letter.
- **Not `object-view-box`**, which not every browser has.
- **Open:** the bytes of the hidden part are in the file, as they are in a PDF. The
  picture's turn and mirror are still not drawn in HTML.
- **Skills, docs:** scope.md says it.
- **Checks:** tests/html-picture-crop.test.ts, 6 cases, 5 failing on the code before.
  Corpus: 22 of the 50 files that state a crop anywhere change in HTML (4 .docx, 14
  .pptx, 2 .xlsx, one .ppt, one .xls), 69 pictures in all; up to three of each were
  looked at in headless Chrome before and after, and each shows its part.

### How high Excel for Mac prints a row — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change:** none. Ream sets a row as high as the file says, on every page.
- **Measured** in Excel for Mac 16.118 (our probes lng1 and mrg1, 23.12), from the
  rules of its PDF, in points: what the file states, then what is printed.

  | File  | Print | File  | Print | File | Print |
  | ----- | ----- | ----- | ----- | ---- | ----- |
  | 12    | 15    | 16.5  | 20    | 25.5 | 31    |
  | 12.75 | 15    | 18    | 22    | 30   | 37    |
  | 13.5  | 16    | 20    | 25    | 33   | 41    |
  | 14.25 | 17    | 20.25 | 25    | 36   | 44    |
  | 15    | 18    | 21    | 26    | 41   | 51    |
  | 15.75 | 19    | 24    | 29    |      |       |

- All of them are `floor(0.93 × px + 0.15)`, px being the height at 96 to the inch:
  some 1.24 times the file's. A row without a height of its own is 14.0.
- **Why not followed:** it is what Excel for Mac does with a Mac's pixels, as with its
  columns (6 pt to a digit of Calibri 11). The file is in points, and Excel for
  Windows prints those; that part is not measured.
- **For whoever compares with such a print:** a page holds fewer rows in it than in
  ours, so pages end elsewhere without either being wrong.
- **Skills, docs, checks:** none.

### Words from beside a print area run into it — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change:** words that run on out of a cell beside the print area stand in the area
  as far as they come. They were left out: the area was all a page was made from.
- **Measured** in Excel for Mac 16.118 (our probe lng1, sheet "area", 23.12): of a
  text in A5, with a print area from B2 on, the page shows what lies past A's edge,
  cut there and ending at the next cell with something in it. A merged cell that the
  area cuts is shown the same way, which ours did already.
- **How:** `wordsIntoArea` (src/excel/print-model.ts) looks in each row for the
  nearest cell on either side of the area. Where one holds text that may come so
  far, those rows are made once more with the columns between, at the area's own
  scale, and `wordsFromBeside` (src/excel/column-bands.ts) seats the words over the
  area's first or last cell as it does at a page's edge. The area's scale, columns,
  headings and pages are what they were.
- **Outputs:** PDF. SVG and HTML show a sheet whole, whatever its print area; a .docx
  from a workbook keeps to the area and leaves such words out.
- **Assumed:** that words come from the right in the same way (set at the right of
  their cell or centred in it); only the left was printed.
- **Open:** an area with nothing of its own as far as the sheet is filled still
  prints nothing, whatever runs into it.
- **Corrects** "Open" of the entry on what a page's edge cuts, below.
- **Skills, docs:** scope.md says it.
- **Checks:** tests/sheet-area-words.test.ts, 8 cases, 7 failing on the code before.
  Corpus: none of the 29 workbooks with a print area, or in .xls, changes.

### A text that does not wrap shows its first 1024 letters — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change:** on a page and in a picture of a sheet a text on one line ends with
  its 1024th letter, as in Excel. It went on to its end, for as many pages as that
  took: cell-value.xlsx had 26.
- **Measured** in Excel for Mac 16.118 (our probe lng1, 23.12): texts of 1000,
  1024, 1025, 2500 and 6000 letters, one with a line break in it, one a formula's.
  Each prints its first 1024 letters and no more. One of 2500 letters that wraps
  goes on past the 1024th.
- **How:** `firstLetters` (src/excel/print-model.ts), over all runs of a text; half
  a surrogate pair is not left at the end. What a sheet leaves out is one loss.
- **Outputs:** PDF and SVG. HTML, Markdown, .docx and .xlsx keep the whole text,
  as was decided on 23.12.
- **Open:** a wrapped text of 2500 letters prints 28 lines in Excel and ends at the
  foot of its row, ours has 35: how tall Excel lets a row grow is not looked into.
- **Both profiles:** the same. LibreOffice shows more, but its own pages end sooner
  (cell-value.xlsx: 11).
- **Skills, docs:** scope.md says it.
- **Checks:** tests/sheet-shown-letters.test.ts, 5 cases, 3 failing on the code
  before. Corpus: three of 654 workbooks change, each losing pages at its end and
  nothing else: cell-value.xlsx 26 to 12, poc-shared-strings.xlsx 37 to 15,
  tdf171828_fail_to_import_file.xlsx 81 to 77.

### The rows of the title columns on every page across — 2026-12-23, reamkit 1.40.0 (v1 after 226732e)

- **Change:** a page further right that repeats title columns has every row they
  hold something in, whether its own columns do or not. It ended with its own
  last row, so the titles' words under that were missing from it.
- **Measured** in Excel for Mac 16.118 (our probe mrg1, 23.12), title columns A
  and B: on the last strip, with one row of its own, all rows of the titles
  stand. It also settles what the entry on title columns below had open: words
  that run out of the titles are cut at their edge on a later page, a word in
  the column beside them on the first page notwithstanding.
- **How:** `bandedTables` (src/excel/column-bands.ts) keeps the rows the titles
  draw something in; `RowProperties.holdsTitles` tells the layout's cut
  (`asReached`, src/layout/table-reach.ts) that such a row goes only with its
  page. A strip with nothing of its own still prints no page for the titles.
- **Outputs:** the PDF, and .docx from a workbook.
- **Skills, docs:** none; scope.md says the titles stand on every page.
- **Checks:** tests/sheet-title-columns.test.ts, two cases more, both failing on
  the code before. Corpus: none of 654 workbooks changes.

### A cropped picture on a sheet shows the part its crop leaves — 2026-12-23, reamkit 1.40.0 (v1 after 226732e)

- **Change:** a picture on a sheet is cut by the crop its file states: `a:srcRect`
  (§20.1.8.55) in an .xlsx, `cropFromTop`, `…Bottom`, `…Left` and `…Right` in an
  .xls ([MS-ODRAW] §2.3.23.1–.4). It was the whole picture, squeezed into the
  frame its crop was sized for; the .xls reader said so, the .xlsx one did not.
- **How:** the crop the slides and Word files already had, no second one:
  `srcRectCrop` (src/core/drawingml/fill-parser.ts) reads the four percentages,
  written either way, and `pictureCrop` (src/core/ole/office-art.ts, moved out of
  the .ppt reader) the four fixed-point fractions. `SheetImageRef.crop` carries
  it, in a group too.
- **Outputs:** the PDF, SVG and .docx of .xlsx and .xls. The HTML writer crops no
  picture of any format, and says nothing of it: the next piece of work. The
  .xlsx writer writes the crop back (see "The pictures of a sheet are written").
- **Losses:** "a cropped picture is shown whole" of the .xls reader is gone.
- **Skills, docs:** scope.md: Excel, pictures; .xls, what is not drawn.
- **Checks:** tests/sheet-picture-crop.test.ts, six cases, five failing on the
  code before. Of 654 workbooks and twelve .ppt three change, the three that
  state a crop: cell-anchored-hidden-shapes.xlsx, absolute-anchor-over-empty-
  sheet.xlsx and 15556.xls, all as LibreOffice draws them.

### The cells of a merged range draw its outline, each its own part — 2026-12-23, reamkit 1.40.0 (v1 after 226732e)

- **Change:** each cell on the outline of a merged range draws the side it has
  on it, along its own stretch: the top and the foot column by column, the left
  and the right row by row. A first cell with a box and nothing in the others
  gives a corner at its own place; it gave the top, the left and the foot of the
  whole range. A foot that only the last cells state was lost.
- **Measured** in Excel for Mac 16.118 (our probe mrg1, 23.12): seven ranges of
  three by three cells, each with sides stated by the first cell, the last
  column, the last row, the last cell or all of them, in colours of their own.
  Every rule printed is the edge cell's; an inner cell's sides are not drawn,
  and nothing of the first cell's stands in for the others'. Ours match in all
  seven.
- **How:** `mergeRules` in src/excel/print-model.ts gives a row of the range its
  sides, and `CellProperties.spannedRules` the rules of its top and foot by
  column where they differ; `withSpannedRules` in src/layout/styled-layout.ts
  sets them against the row above, and the foot is drawn in pieces
  (`CellLayout.footSegments`) at the end of the table, of a page, and under
  title rows. A table style's or a conditional format's rule is the whole
  range's, as before. A hidden column no longer counts in the lower rows' span.
- **Outputs:** the PDF and SVG of .xlsx and .xls by piece. HTML and .docx draw a
  side of a cell only whole: they take the first cell's top, the last cell's
  right side in the first row, and the foot of the last row's first cell.
  With `layoutProfile: 'libreoffice'` the pieces are left out too.
- **Assumed:** where a rule meets one of the row above or below, the usual rule
  for shared edges (below), a merged cell keeping its own at equal weight.
- **Closed since** (probe hgt1, above): Excel does not draw at the foot of a page
  the top that the row after it states (58616.xlsx has one there), as ours.
- **Corrects** the entry on a merged range's right side below: the first cell's
  side does not stand in where the last cells state none, and its open point on
  a top or foot with different rules is closed.
- **Skills, docs:** none; no skill or guide speaks of a merged cell's rules.
- **Checks:** tests/sheet-merged-sides.test.ts (12 of 13 fail on the code
  before). Of 92 workbooks with merged cells two change: 58616.xlsx, page 4,
  where the foot of a merged cell now ends with the cells that state one, and
  tdf134769.xlsx, whose page looks the same.

### The signs MathType sets in its own faces: MT Extra, MT Symbol, Fences — 2026-12-23, reamkit 1.40.0 (v1 after 9938b53)

- **Change:** a formula's picture (WMF or EMF) shows its hats, dots, tall
  brackets, braces, parentheses and integrals. They were the letters at their
  codes: a matrix stood between rows of L, M, N and O, P, Q, a hat was a "$".
- **Why:** MathType and Equation Editor set these signs in faces of their own,
  which no other computer has. LibreOffice knows MT Extra and draws the letters
  of Fences, so its page is no measure here.
- **How:** `drawnText` in src/core/metafile/formula-fonts.ts, for both readers.
  - MT Extra by Mozilla's table of the face (www-archive.mozilla.org/projects/
    mathml/fonts/encoding/mtextra), set in Times New Roman. The boxes of the
    glyphs in the copy Word for Mac installs agree: its hat is Times' `ˆ` to a
    thousandth of an em, its dots stand where the table says.
  - MT Symbol is Symbol: the deck's objects set its `t` and `a` in the Greek style.
  - Fences: no table of the face was found. The one deck that uses it,
    23884_defense_FINAL_OOimport_edit.ppt, holds its formulas as objects too, and
    their data (MTEF) name the signs of each picture: `a f` and `c h` are
    parentheses, `n s` braces, `z` the integral, `L M N` and `O P Q` the top,
    middle and foot of square brackets. The face is drawn at half its size:
    formulas set it twice as large as their letters, its pieces stand 0.4805 em
    apart, half of Symbol's 1.006 em less a lap, and the integral's middle lies
    on the formula's axis as Symbol's does at half the size.
  - The pieces of a bracket are outlines, which join; the rest are characters.
- **Outputs:** all that draw metafiles; the words of a page hold the signs
  instead of the letters.
- **Assumed:** the height of `c h` (0.55 em) and of `n s` (0.503 em), reckoned from
  what they enclose; the weight of the brackets' strokes, which is Symbol's.
- **Open:** the other codes of Fences (sizes `b d e g i j`, floors, ceilings, the
  pieces of tall parentheses and braces) stay letters until a file shows them,
  and so do MT Extra's parts of long arrows and lying braces.
- **Skills, docs:** scope.md, the paragraph on metafiles; no skill's advice changes.
- **Checks:** tests/formula-fonts.test.ts (five of six fail on the code before).
  Corpus: of the 165 files that can hold metafiles only this deck names the
  faces; ten of its slides change (8, 10, 12 to 19), all looked at.

### A merged range has the right side its last cells state — 2026-12-23, reamkit 1.40.0 (v1 after bac6c68)

- **Change:** the right side of a merged range on a sheet is the rule the last
  cell of each of its rows states. It was the first cell's, so a range whose
  outline is spread over its cells stood open on the right.
- **Why:** a file states the outline of a merged range on the cells it runs
  along (§18.3.1.55 merges cells, each of which keeps its own format), and
  Excel writes it so. LibreOffice draws those pages closed.
- **How:** `withRightOf` in src/excel/print-model.ts, for the first row and for
  the ones below it. A last cell without a rule there leaves the first cell's.
  The rules of the lower rows are now scaled with the sheet too: at 50 % they
  stood twice as heavy as the first row's.
- **Outputs:** the PDF, SVG and HTML of .xlsx and .xls.
- **Assumed:** where both cells state a rule, the last one's shows; and the
  first one's where the last states none. The print since shows the second to be
  wrong (see "The cells of a merged range draw its outline" above).
- **Open:** a top or a foot whose cells state different rules is drawn whole by
  the first of them (15556.xls, tdf134769.xlsx and the two 45540_form books).
- **Corrects** the entry below on words and merged cells over a page's side: its
  open point on the sides of a merged cell. And "the box on page 4 of
  45540_form_Footer.xlsx has a gap" is no more.
- **Skills, docs:** none; no skill or guide speaks of a merged cell's rules.
- **Checks:** tests/sheet-merged-sides.test.ts (four of five fail on the code
  before); tests/sheet-page-count.test.ts holds that `&N` counts the pages there
  are where a sheet's empty ones are left out. Corpus: of 92 workbooks with
  merged cells 18 change, 43 pages, all by sides that were missing or too heavy;
  ten looked at beside LibreOffice's.

### A Word cell merged down over a page's end goes on on the next page — 2026-12-23, reamkit 1.40.0 (v1 after 990c50c)

- **Change:** each page's part of such a cell shows the whole lines that fit in it, and the rest go on at the top of the next
  page's (`MergesCarriedOn`). All of them stood on the first page, over its bottom margin and off the paper. The cell is
  closed at the foot of each page and has a top on the next, as the cells beside it have; it stood open there.
- **Measured** in Word for Mac, mode 15, on our probes vm2 and vm3 (18 tables, 169 lines, each at Word's height to 0.6 pt):
  - The rows but the last are as tall as their own cells, whatever the merge holds. The last grows for the lines the
    others leave over: 14 lines beside eight rows, three of them on the first page, go 4 and 10.
  - It breaks between those lines where it may break: two rows and 12 lines with room for five go 5 and 7. Under
    `w:cantSplit` it goes on whole, one line above it and 11 beside it.
  - One of an exact height grows for none. What is left at its foot is cut: 14 lines beside eight rows of 15 pt go 4
    and 4, and a fifth in part.
  - The first part is aligned as the cell is, in the rows on that page; any after it hang from the top. Words that all
    fit in the first part stand there, and the next page's is empty.
  - Widow control holds: a paragraph of six lines with room for five goes 4 and 2.
- **LibreOffice** goes by the same rules on both probes, its rows a little lower, so that both profiles share the code.
- **Assumed:** that a drawing or a table in such a cell goes with the lines it stands between, as in a row that breaks; that
  a heading row repeated over the next page changes nothing; that the part's edges are those the cell of that row states.
- **Open:** text that runs up or down a cell, a merge in a floating table and one in a table inside a cell are set as before,
  all on the first page. The room for the notes of the lines carried over is found only when the page ends.
- **Outputs:** PDF and SVG.
- **Checks:** `tests/merged-rows-pages.test.ts`, nine cases, all failing on the code before. Of the 1133 corpus files 48 have
  such cells or cannot be searched for them, and one changes: bug65649.docx, on 7 of its 178 pages, where the second half
  of a price stood under the page's margin.

### The rule two cells of a sheet share — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** where two cells of a sheet state different rules of one weight for the edge between them, the earlier cell's
  stands: the left one's right, the upper one's bottom (`yieldsEdge`). Ours was the later cell's.
- **Measured** in Excel for Mac's print of our probe trC, sheet 2: three boxes in a row, red at the left and blue at the
  right, have blue rules between them; under a cell with a black bottom one with a green top has a black rule. A
  leaned cell's top gives way to the bottoms it comes over too. A **merged** cell keeps its own top under cells with a
  bottom.
- **Assumed:** that a merged cell keeps its left side too; and that a rule a table's style gives stands back for one as
  heavy that the next cell states itself (pivottable_invalid_formats.xlsx, 1400 such edges, as before).
- **Open:** with the gridlines printed Excel draws the sheet's outer left and top edge black, over the red and the green the
  cells there state; we draw the cells' own.
- **Under 'libreoffice'** the later cell's rule stands, as LibreOffice prints the same probe. In HTML the earlier one
  already did, by the rules of CSS for collapsed borders.
- **Outputs:** PDF and SVG.
- **Checks:** `tests/sheet-shared-edge.test.ts`, eight cases, four failing on the code before, a fifth without the part for
  table styles. Of the 654 corpus workbooks five change, each by the colour of some rules
  (tdf58243, 56274, totalsRowShown, xf_default_values, pivottable_invalid_formats).

### Notes at the end of a sheet have a page of their own — 2026-12-24, reamkit 1.40.1 (v1 after ba7d00b)

- **Measured** in Excel for Mac's prints of our probes old1.xls (31 notes) and w6-drawings.xlsx: where the page setup says `atEnd`
  (§18.3.1.63) the notes stand on pages after the sheet's, at the sheet's margins and never scaled, in the Normal font. For each `Cell:` and the
  reference, under it `Comment:` and the words, then an empty line. Both labels end at one edge, 47.1 pt from the margin in Calibri 11, and
  what follows begins 3 pt after it, every line of the note. The author is named only where the words do it.
- **Change:** ours are so (`commentBlocks`, `src/excel/sheet-to-flow.ts`), row by row. They were a list "Comments" under the grid, a line for each.
  A threaded comment's words name nobody, so its author stands before them; no print of one was made.
- **Measured** in w6's print: the line of a shown note ends 2 pt to the right of its cell's upper right corner (of the merged cells') and 2 pt under it,
  and leaves its box 4 pt under the top, where the box is beside the cell. Ours left it at the point nearest the corner. The box
  stands over the line. Excel for Mac has no arrowhead; ours stays, as Excel for Windows and LibreOffice have one (8ef2944).
- **Inferred:** that a box over or under its cell is left at the point nearest the corner; the edge of the labels in a Normal font
  that is not Calibri (5.4 of its sizes, room for wider letters); the order by rows.
- **Known difference:** our lines are as high as a row of the Normal font, 15 pt in Calibri 11; Excel for Mac has 14.
- **Settled by w6 too:** notes with a box that is shown or hidden, of two authors, on merged cells, in three fonts, and eight pictures (cropped, turned,
  mirrored, linked) written by Ream open in Excel without a repair and look as in ours. **Still not asked:** a note visible by its style alone, without `x:Visible`.
- **Profiles:** under `libreoffice` the line ends at the corner and the list has the reference beside the words, 47.5 pt before them,
  as in LibreOffice's print of w6. **Outputs:** the line in PDF, SVG and HTML; the page in PDF, SVG and .docx.
- **Docs:** `scope.md`. **Skills:** none needed.
- **Checks:** `tests/sheet-comments.test.ts`, one new case, three changed; `tests/xls-notes.test.ts`, one changed. No corpus workbook prints its notes at the end; 15228.xls
  prints them in place. The line moves by some points in seven workbooks, in the PDF of 15228.xls alone, on four of its 39 pages.

### The notes of an .xls print where the sheet asks for them — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** a shown note of an .xls went onto paper whether or not its sheet prints notes, as a shape among the others, while the
  loss report said it had not been printed. Its box now belongs to the note (`SheetNoteBox.drawn`), by the number of the
  object the Note record names. It prints where the sheet's Setup record has `fNotes` (`cellComments`: `asDisplayed`,
  or `atEnd` with `fEndNotes` too). A window shows it as before. The report counts what is left out.
- It has the line to its cell's corner and the shadow of its shape, as an .xlsx's has; both were missing.
- **Notes after the sheet, measured** in Excel for Mac's print of our old1.xls (31 notes): the entry of 2026-12-24 on the notes' page.
- **Assumed:** that a note lies over every other drawing; the line and the shadow go by the .xlsx's print.
- **Open:** a sheet with nothing but notes that do not print still makes an empty page.
- **Outputs:** PDF, and .docx from a workbook; the line and the shadow in HTML and SVG too.
- **Skills, docs:** `scope.md`: Excel, legacy .xls.
- **Checks:** `tests/xls-notes.test.ts`, seven cases, five failing on the code before. One of the twelve .xls files of the corpus
  has notes: 15228.xls, 29 on seven sheets, 24 of them shown. Four of the sheets ask for them, and 11 of the shown are on
  the other three.

### Column breaks on a fitted sheet — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** a sheet fitted to two or more pages across no longer breaks at its manual column breaks. The scale was found
  without them (`honouredBreaks`), and the columns were then cut at them all the same: 15228.xls asks for two pages
  and had three. LibreOffice prints two, and the row breaks went by this already.
- **Checks:** one case in `tests/sheet-row-breaks.test.ts`, failing on the code before. Of 654 workbooks one has such breaks
  on a sheet fitted to more than one page across: 15228.xls, 40 pages to 39.
- **Seen beside it, open:** our scale for a fitted sheet of this workbook is larger than the one Excel stored in it, by
  a fourteenth to a quarter (0.59 for 55 %, 0.49 for 43 %, 0.92 for 72 %).

### Title columns — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** the columns a sheet repeats (`_xlnm.Print_Titles`, `$A:$B`, alone or beside title rows) stand on every page to
  the right of the one they are on, before that page's own columns. They were read past, and no loss said so.
- **How:** `parseTitleColumnRange` beside the one for rows. A strip of columns after the titles begins with them and holds
  what fits beside them (`ColumnBand.titles`, `computeColumnBands`); a sheet fitted to its pages counts them at each
  page. A drawing over them shows on every page that repeats them, as one over the title rows does
  (`TableOverlay.titles`). A merged cell or words that run out of them are cut at their edge, a strip's page is kept
  only by its own columns, and printed headings have their letters.
- **As LibreOffice prints them;** the same three workbooks have them there. Not measured in Excel: whether words that run out
  of a title column go on over the column beside it on a later page, and what it does where a column has no room
  beside the titles. There we leave them out, as a title row that leaves no room for its page.
- **Open:** title rows or columns that lie outside a stated print area do not print, and nothing says so.
- **Outputs:** PDF, and .docx from a workbook. HTML, SVG and Markdown show the sheet whole and do not change.
- **Skills, docs:** `scope.md`: Excel, the print model.
- **Checks:** `tests/sheet-title-columns.test.ts`, ten cases, seven failing on the code before. Of 654 workbooks three have
  title columns (RepeatingRowsCols.xlsx, tdf112567.xlsx, 15228.xls), and one is wide enough to repeat them: 15228.xls, on
  three pages of two sheets.

### Row breaks and charts over empty cells — 2026-12-23, reamkit 1.40.0 (v1 after 2a05baf)

- **Change, breaks:** a row the file starts a page with starts one also where the rows above it on the page hold nothing
  that draws. The layout asked whether the page had something on it, and a sheet's drawings are put on a page only as it
  ends: a sheet of charts over empty cells kept the breaks among its values and lost all the others, so charts stood
  over a page's foot. Now rows that take room are enough. The rule under the row before the break stays on that row's
  page.
- **Change, charts:** a sheet whose cells hold a format and nothing else, and paint nothing, prints from A1 to its last
  drawing, as one without cells has. It ended with the first page, and every drawing below or to the right of it was
  gone without a word: 24 charts over 144 empty cells gave one page with six. One whose cells are painted goes on past them to
  its drawings, as one with values does.
- **Measured** in Excel for Mac's print of our probe x9a9 (cells in bold that hold nothing, a rectangle beside them): from A1 to
  the rectangle. The pages between breaks follow from the entry on words past the last column: Excel prints every page
  down to the last with something on it.
- **Assumed:** that a break ends a page with nothing on it at all, as LibreOffice does and as above; not asked of Excel
  by itself. ch1-bubble.xlsx, the workbook that showed both faults, is on the list to print.
- **Outputs:** PDF and SVG in pages. In HTML and SVG of a whole sheet, a sheet with painted cells alone has the rows and
  columns under its drawings (tdf91332.xlsx).
- **Skills, docs:** `scope.md`: Excel, drawings.
- **Checks:** `tests/sheet-row-breaks.test.ts`, five cases, four failing on the code before, the fifth without the rule's
  part. Three of
  the 654 corpus workbooks state row breaks (49156.xlsx, ConditionalFormattingSamples.xlsx, 15375.xls) and four have
  drawings over cells that hold no value (tdf91332.xlsx, tdf130959.xlsx, tdf165655.xlsx, bnc762542.xlsx): none of the
  seven changes in the PDF. The probe ch1-bubble.xlsx goes from 2 pages to 5, as LibreOffice prints it.

### Lines that do not fit an old box or a note — 2026-12-23, reamkit 1.40.0 (v1 after 975399c)

- **Change:** a text box of an .xls and a shown note show the lines they have room for, and the first always; what they show
  stands by the box's anchor as though it were all of the text. Before, every line was set, out over the box's foot and
  top. The lines left out are in the page's text, unseen, as those of a cell are (`outOfSight`), and no loss is told, as
  Excel cuts them too. A box that says `vertOverflow="clip"` or `"ellipsis"` lost such words from the PDF altogether:
  they are in its text now, those of a box with no height included.
- **Measured** in Excel for Mac's own prints of our old1.xls and old1.xlsx (7 boxes, 31 notes): of six lines in a box
  of 40 pt two, whatever the anchor; in a box of 8 pt the upper part of the first line. Of six in a note of three rows,
  three. The same boxes in the .xlsx, where nothing is said of what does not fit, show every line: as before.
- **A note's alignment** (`x:TextHAlign`, `x:TextVAlign`), read from the same print. No note that a corpus file shows
  says either. The `text-align` of the note's own `div` stands where the first is absent.
- **The margins Excel leaves round these words are one rule** (`automaticMargins`, `src/excel/text-margins.ts`). At the
  sides the words stand against: a quarter of the font's digit in whole pixels, rounded up, and one more, in whole
  hundredths of an inch. With a pixel a point, as on a Mac, that gives all 20 margins measured, five faces in four sizes
  (1.44, 2.16 and 2.88 pt); at 96 to the inch all six that the 284 boxes of the entry on .xls words state. Ream counts at 96, as it does a column,
  so a note in 8 pt has 2.16 where the Mac's print has 1.44. Notes had 1.5 pt on every side.
- **Left whole:** a box Excel has fitted to its words, one that an Excel with DrawingML left its own copy beside, and
  turned text (vertical), none of them measured. Where our stand-in for the font makes a line too many, the letters are
  narrowed, by a tenth at most, as in a cell.
- **Under 'libreoffice'** every line shows: LibreOffice cuts none, neither of these boxes nor of a note, which it makes
  as tall as its words.
- **Outputs:** PDF and SVG; in HTML only the notes' margins move, and its boxes let the lines run out as before. .docx,
  Markdown and .xlsx are the same.
- **Corrects** the entry on the words of an .xls shape: the margins do hang on the face, by the rule above, and the words
  that do not fit are left out now. The rule above and below the words is still not known: 1.44, 1.8 or 2.16 pt.
- **Checks:** `tests/sheet-old-box-text.test.ts` (new) and `tests/xlsx-shape-text-overflow.test.ts`, whose case of a box
  with no height had never made one. 8 of their cases fail on the code before. Of the 654 corpus workbooks two change,
  in their text alone (45540_form_Footer.xlsx, 45540_form_Header.xlsx: the labels in boxes none tall); the 24 boxes of
  15228.xls are fitted to their words. In SVG six more: the six that show a note, whose words move by under a point; in
  copies of them that print their notes none loses a word.
- **Skills, docs:** `scope.md`: Excel, notes and .xls.

### A locked .xls is refused for its password — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** an `.xls` with a `FilePass` record ([MS-XLS] §2.4.117) throws an error that names the password and the way out. Before,
  the kinds of its sheets were read out of the ciphertext, and it was refused for having "no worksheets".
- **Not a `WrongPasswordError`:** no password opens it here, and a caller that asks again on that class would ask for ever.
- **Open:** opening one. The hashes and RC4 are in `src/core/crypto/primitives.ts`; §2.2.10 and [MS-OFFCRYPTO] §2.3.5 to §2.3.7
  say how. `.doc` and `.ppt` lock themselves the same three ways, and are read as empty with a loss.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/xls-locked.test.ts`, one case, failing on the code before. None of the corpus's twelve `.xls` is locked.

### The converter takes a password — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** `createConverter().convert(bytes, { to, password })` opens a protected `.docx`, `.xlsx`, `.pptx` or PDF for every target.
  Before, it did not know an encrypted package for a document at all, and told the caller of a PDF to pass a `password` it had no
  option for. A wrong password, and none where one is needed, throw `WrongPasswordError`, the second naming the option.
- **How:** `openPackage` (`src/core/crypto/offcrypto.ts`) is now the one way in, for `Ream.parse` and the facade. To PDF and SVG the
  facade leaves it to Ream, so that no package is decrypted twice: Office's 100,000 rounds take a second or more here.
- **Change:** an encrypted package opened without a password is first tried with `VelvetSweatshop`, for both ways in. Excel locks
  with it what nobody was to be kept from reading, and opens it unasked; so does LibreOffice, checked with 58616.xlsx, the one of
  the corpus's eight encrypted packages that has it. It refused to open before. The empty string counts as none.
- **Not logged, not kept:** neither error has the password, nor any loss or output (tested). It lives as long as the call, but for
  a PDF whose `Ream` may read it a second time for Markdown.
- **Not so:** the binary formats. A protected `.doc` or `.ppt` is told of as a loss, whatever the password; `.xls` see its own entry.
  `convertDocxToPdf` and `convertXlsxToPdf` are internal and take none. `detect` cannot name the format of an encrypted package.
- **Skills:** `convert-documents` read anew: says that the converter takes the password, and that such a workbook needs none.
  **Docs:** `examples.md`, `getting-started.md`, `scope.md`, `README.md`.
- **Checks:** `tests/facade-password.test.ts`, 14 cases, 12 failing on the code before. Its packages are locked by a fixture
  with Node's ciphers, not ours, and LibreOffice opens one. No unprotected file of the corpus takes another way than before.

### Functions of worksheets in the formula engine — 2026-12-23, reamkit 1.40.0 (v1 after 2a05baf)

- **Change:** the engine of the conditional formats has 195 functions, 37 more: `TEXT` and `FIXED`, `SUBTOTAL`, `MINIFS` and `MAXIFS`,
  `LOOKUP`, `XLOOKUP` and `TRANSPOSE`, `OFFSET`, `INDIRECT`, `ADDRESS` and `HYPERLINK`, the figures of a loan (`PMT`, `IPMT`, `PPMT`, `PV`,
  `FV`, `NPER`, `NPV`), `WORKDAY`, `NETWORKDAYS`, `DAYS360`, `DATEVALUE` and `TIMEVALUE`, `CEILING.MATH` and its like
  (`src/excel/formula/more-functions.ts`). A range may run to a reference that is worked out: `SUM(H2:INDEX(H:H,9))`.
- **Why:** the next item works a whole workbook out, and these are what the corpus uses most. Of its 38,408 formulas 34,917 come to
  what is stored, 30,319 before; 1,907 are not worked out, 6,543 before. The others are those of files that hold results of
  LibreOffice, a wrong number of arguments or zeros, which the entry below lists, and tdf167019.xlsx, whose `MINIFS` are
  #NAME? from a program that did not have it.
- **`TEXT`** writes a number as a cell of the format would. The 980 stored results of Apache POI's eight books of formats are
  what it was measured by: 493 are the same, and 487 of formats Excel has its own ways with are told of, not guessed: an
  exponent cut by a literal, a fraction after one, hours over 24 that are not the first part. The letters of another
  language (`TT.MM.JJJJ`) are told of too, for nothing says which it was, and so is a time before the first day.
- **`SUBTOTAL`** passes over other subtotals and, from 101 on, hidden rows. The first eleven take the rows hidden by hand and
  not those a filter hides, and a file does not say which it was: with a hidden row among its cells one is told of. A rule
  of a conditional format does not know the rows, so there it is told of always.
- **`XLOOKUP`** by halves (±2) of a list that is not sorted finds what Excel's steps happen on (xlookup.xlsx, 0.22): told of.
- **Fixed on the way:** `T` of a range is its first cell; `ROWS` and `COLUMNS` count an array; `0:5` is a time; a reference across
  sheets (`SUM(Sheet1:Sheet3!A1)`) is told of, and was #NAME?.
- **Left out:** `AGGREGATE` (348 uses), `FREQUENCY` (273), the forecasts, the distributions, matrices, `CELL`, `HEX2DEC`, `DOLLAR`, `RAND`.
- **Both profiles:** the same.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/formula-results.test.ts`, eleven cases more with the results Excel stored in the corpus or Microsoft's
  description gives, all failing on the code before.

### A time of day is taken to the whole second — 2026-12-23, reamkit 1.40.0 (v1 after 2a05baf)

- **Change:** a cell with a time in its number format shows the second nearest to its number, or the nearest tenth, hundredth
  or thousandth where the format shows those, and the minute and the hour that second is in. `am/pm` and `a/p` are read in
  small letters as well: `h:mm am/pm` shows AM and PM, `a/p` the small letter (`formatExcelDate`, `src/core/number-format.ts`).
- **Before:** the fraction was cut off. 17:45 of a day in 2023 is stored as 45000.739583333336, a hair below the minute, and
  `h:mm` read 17:44; so it was with 160 of the 1440 minutes of a day.
- **Evidence:** DateFormatNumberTests.xlsx (Apache POI) keeps Excel's own result of `TEXT(…,"yyyy-mm-dd hh:mm:ss")` for 4 min
  37.64 s: 00:04:38. DateFormatTests.xlsx keeps those of `am/pm`, `a/p` and `A/P`, 45 in all, each as ours now. The minutes
  of 58747.xlsx are LibreOffice's: 13:45 and 16:00, where ours were 13:44 and 15:59.
- **Inferred:** that `h:mm` takes the half second up as `ss` does. tdf76115.xlsx stores .36458, 8:44:59.7, and reads 08:45.
- **LibreOffice** cuts whole seconds: 23:59:58.995 is 23:59:58 there and 23:59:59 here, in either layout profile, for a
  sheet's texts are made before a profile is known.
- **Open:** the first days of 1900: a 0 under a date's format reads 12/30/1899 as in LibreOffice, 1/0/1900 in Excel. `[=-10]`
  met by no number leaves out the sign of one below 0.
- **Skills, docs:** none needed.
- **Checks:** `tests/number-format.test.ts`, two cases more, both failing on the code before; one has every minute of a day.
  Of 654 workbooks five change, 57 cells: column-style-autofilter.xlsx, tdf155046.xlsx, tdf76115.xlsx, 54071.xlsx, 58747.xlsx.

### The pieces of a cell's text are set in their own fonts, at the sheet's scale — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change:** a piece of rich text in a cell (§18.4.4 `<r>`) is set in the face its `<rPr>` names, is underlined only where that
  says so, and has the size it states times what the cell's own font is drawn at: the sheet's print scale, and what
  shrink-to-fit takes off (`richRunProps`, `src/excel/print-model.ts`). Before, the face was the cell's, the cell's underline
  stayed, and the size was the stated one on a page printed at 55 % too.
- **Why:** an `<rPr>` is the whole font of its piece, as the entries on bold and on strike have it. The size was seen on
  45540_classic_Header.xlsx: at 70 to 90 %, the footnotes under its tables stood at full size and ran off to the right.
- **Compared:** the 22 .xlsx and 6 .xls of the corpus with such pieces. Eleven .xlsx and, with the entry below, five .xls change; the
  45540 books and 12843-2.xls (page 4, blanks in brackets) have LibreOffice's lines now, and none is worse. CVLKRA-KYC… has
  66 pages for 67, LibreOffice 60: a row that had grown for its large letters fits its page.
- **Open:** a match's font colour (conditional formats) does not reach a piece that states a colour; Excel was not asked.
- **Skills, docs:** none needed.
- **Checks:** `tests/sheet-rich-text.test.ts`, three cases, all failing on the code before.

### An .xls: fonts inside a text, diagonal borders, and no loss where nothing is lost — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change:** the pieces of a shared string of an .xls are read in the fonts they name ([MS-XLS] §2.4.265 SST, §2.5.132
  FormatRun, §2.4.122 Font with its sss; index 4 is no font, §2.5.129) — `src/excel/xls/shared-strings.ts` — and so are a
  cell's diagonal borders (§2.4.353 XF: grbitDiag, icvDiag, dgDiag). Both are written into an .xlsx too. Before, both were
  dropped without a word: 12843-2.xls printed the tones of its Cantonese words as "sok8" for "sok⁸".
- **The loss every .xls had** ("legacy .xls Excel tables / autofilter are not read"), with which `strict` refused them all, is told
  of the sheets that have one: a table (Feature11, Feature12), whose style is not drawn, and an autofilter
  (AutoFilterInfo), of which the rows it hides are read, as hidden rows.
- **Counted:** of the 12 .xls of the corpus none has a table or an autofilter, six have texts in several fonts (351 cells),
  none has a diagonal. Under `strict` 9 of 12 are converted, 0 before; the others lose parts of charts, notes or a cropping.
- **Open:** a cell's colour that is a theme's or an rgb outside the palette (XFExt) is the palette's nearest, which the file gives beside it
  and Excel 97 to 2003 shows; a cell's own superscript is not read. No corpus .xls has XFExt; the probe cfx1.xls will.
- **Skills, docs:** `scope.md`, the paragraph on what is left out.
- **Checks:** `tests/xls-styling.test.ts` (five cases) and `tests/xls-integration.test.ts` (five), failing on the code before.

### The pictures of a sheet are written — 2026-12-23, reamkit 1.40.0 (v1 after 9133fc8)

- A written `.xlsx` had no picture of a sheet: 28 of 654 workbooks lost 84 of them. They
  are written from the tree, those of an `.xls` too (`src/excel/writer/sheet-drawing-part.ts`,
  `drawing-xml.ts`): the part shown (`a:srcRect`), the turn and the flips, the ground and the
  line of an embedded object's preview, whether it prints, and its place among the charts.
  The same bytes are one part.
- **Its cells:** the tree keeps the cells a picture was anchored to and how it follows them
  (`SheetImageRef.anchor`, `editAs`), and they go back as they were. A picture without them (one
  of an `.xls`, of a group, of a caller's) is anchored to the cells under it. A picture turned
  by an odd number of quarters stands in its anchor turned back, as Excel has it.
- **New in the tree:** what a picture shows (`altText`, from `descr` or `title`) and where it
  leads (`link`, from `a:hlinkClick`; `src/excel/drawing-name.ts`). They reach the pages:
  a sheet's drawings were put on a PDF page by a way of their own that left their links out,
  and now a click on the part of a drawing that a page shows follows them. Of 164 workbooks
  with drawings 12 have another HTML (the words, one link), 1 another Markdown and PDF
  (image_hyperlink.xlsx), none another SVG. A link to a place in the workbook is kept and
  written, but is no link on a page.
- **Told of:** a picture the file only names, outside of it (`r:link` alone, no file of the
  corpus); one of a kind a workbook cannot hold; a link whose address would run something;
  the data of embedded objects, of which only the pictures are written (4 `.xlsx`). An `.xls`
  names for the whole workbook what stands behind its pictures: embedded objects, ActiveX
  controls (15228.xls), linked data, cells (`FtPictFmla` of an `Obj` and the flags of its
  `FtPioGrbit`, [MS-XLS] 2.4.181, 2.5.150, 2.5.151).
  Names of macros on pictures (forcepoint107.xlsx has 7) are never written.
- **LibreOffice** shows the pictures of the 9 written workbooks looked at where it shows
  those of the originals. It takes the size of a picture that does not follow the size of its
  cells (`editAs="oneCell"`) from `a:ext`, which we write from the cells as we measure them:
  the logo of 62629_toMerge.xlsx is 3 % narrower there and 3 % higher. Its anchor is the
  file's own.
- **Open:** a picture's own line and ground (`a:ln`, `a:solidFill` of `xdr:pic`) are not read,
  no file of the corpus has any; of an SVG with a PNG beside it only the PNG is kept
  (tdf169496_hidden_graphic.xlsx); descriptions and links of an `.xls`'s drawings are not read.

### The notes of a sheet are written — 2026-12-23, reamkit 1.40.0 (v1 after bcca996)

- A written `.xlsx` had no note: 38 of 654 workbooks lost 118 of them. Their texts go into
  the part of §18.7, run by run in their own fonts, their boxes into the older drawing
  (Part 4 §19; `src/excel/writer/notes-xml.ts`, `sheet-notes-part.ts`), one block of 1024
  shape numbers to a sheet.
- **New in the tree:** the box of a note that is not shown (`SheetComment.hiddenBox`), with
  its colours, its shadow and how its text is set. No page has it; Excel opens it under a
  pointer, and a copy without it would have every note in the usual size. An `.xls`'s notes
  carry the fonts of their text (`runs`) and how it is set as well.
- A note no box is known of gets the one Excel gives a new note, beside its cell, two columns
  wide and four rows high. LibreOffice writes boxes in negative columns on a sheet that reads
  from the right (tdf66668.xlsx): those are not known.
- **A conversation** becomes a note, each remark under the name of who made it, and that is
  reported (`degraded`, `comments`): its dates are not in the
  tree. What Excel leaves in a conversation's place for older versions ("[Threaded comment]
  …") is not written. 3 workbooks have 4.
- **Checked:** 33 of the 38 workbooks read back note for note as they were, two of them with
  boxes rounded to a pixel; three have conversations, and in tdf66668.xlsx and
  universal-content-strict.xlsx notes without a known box have the usual one. LibreOffice reads the notes of ten written workbooks
  with the words, the places and the visibility of the originals. 15228.xls, whose sheets
  print their notes, comes out on the same 39 pages, 3 of them other by at most 70 pixels at
  60 dpi. No PDF, HTML or Markdown of the 56 workbooks with a note part changes.
- **Open:** commentTest.xlsx, B8: `visibility:visible` without `<x:Visible/>`. LibreOffice
  shows the note, we do not; Excel was not asked.

### A chart on a sheet keeps its description and its link — 2026-12-24, reamkit 1.40.0 (v1 after d33e28e)

- **Change:** the name of a chart's frame (`cNvPr`: `descr` or `title`, `a:hlinkClick`) is read as that of a picture and a
  shape is (`SheetChartRef.altText`, `link`), goes back into a written `.xlsx` and reaches the pages: the description of the
  figure in PDF and HTML, in place of the chart's title, and a click (`ChartBlock.link`). They went without a word.
- **Corpus:** 3 of the 33 workbooks with charts have either. chart_hyperlink.xlsx has a link to an address in its PDF and HTML;
  one to a place in the workbook and one to a file on a disk are written and are no links on a page. 64450.xlsx and
  simple-monthly-budget.xlsx have their descriptions in HTML. No page looks other than before.
- **Open:** a slide has the same (`FRAME_LINK_LOSS` in `slide-parser.ts`); a chart could take its link now.
- **Checks:** `tests/xlsx-writer-drawings.test.ts`, "the charts of a written sheet".

### The shapes of a sheet are written — 2026-12-24, reamkit 1.40.0 (v1 after d33e28e)

- A written `.xlsx` had no shape: 42 of 654 workbooks lost 228 of them, and none does now; 33 of
  the 42 are left without any loss. They are written from the tree, those of an `.xls` too
  (`src/excel/writer/drawing-xml.ts`): outline, ground, line with its heads, shadow, turn and
  flips, words, description and link, whether they print, and their turn among the pictures and
  charts. A connector is an `xdr:cxnSp` again.
- **One writer:** what a shape and its words are in DrawingML is the same in a sheet and in the
  canvas of a `.docx`, so it left `docx-writer.ts` and `canvas-text.ts` for
  `src/core/drawingml/shape-xml.ts` and `text-xml.ts`. Of 340 Word files with drawings two are
  written otherwise: fdo78300 and fdo78663 keep the outline of the letters in their canvases. A
  paragraph of a canvas that reads from the right had its side turned round, and now has not.
- **New in the tree:** the cells a shape is held by (`Sheet.shapeAnchors`), and that a box grows
  with its words (`ShapeTextBody.isFitted`: `a:spAutoFit`, and fFitShapeToText of an `.xls`). An
  `.xlsx`'s is only written again; its pages are set as before.
- **Groups:** the members of a group come to stand in one `xdr:grpSp` again, each where and as
  large as it was. They are known by their place in the order: that of the group and a fraction. A
  group in a group becomes one group, and none keeps its name. A diagram is written as the shapes
  it is drawn with, in a group.
- **Colours** are written as they come out (`a:srgbClr`), so that they no longer follow the theme.
- **Links and descriptions of shapes** are read (`src/excel/drawing-name.ts`) and reach the pages:
  test_115192, textbox-hyperlink and ConditionalFormattingSamples have 1, 2 and 17 links more in
  their PDFs, without another pixel, and in HTML and Markdown; simple-monthly-budget has a
  description more in its HTML. No other of 164 workbooks with drawings changes. A link to a place
  in the workbook is written, but is no link on a page.
- **Told of,** in a written `.xlsx` only (`src/excel/drawing-leftovers.ts`): the macros its
  drawings run (never written), the cells whose text its shapes show, the shapes its connectors
  hold on to, the data of its diagrams, the descriptions and links of its groups, and hidden
  drawings. Told as on a page: effects Ream does not draw, and an outline under a name §20.1.10.55
  does not have.
- **Checked:** all 65 drawing parts written for the 50 workbooks with shapes hold to the schema.
  Read again they differ from what was read in defaults only (`baseline`, no underline, the colour
  of no line, single spacing) and by rounding under 0.001 pt. LibreOffice shows 50 of 50 with the
  originals' shapes in place, but: the check boxes and buttons of controls, which are not written;
  the arrow of tdf133595 without the 3-D camera that mirrors it; 57826 in Calibri (next item).
- **Open, our pages have it so too:** the list style of a shape's own words (`a:lstStyle`) is not
  read, 4 workbooks have one, and 57826 is Arial and centred by it; the ground of a diagram
  (`dgm:bg`) is left out when its stored drawing is used (tdf83671); the words of tdf151818 are
  white on white, as its stored drawing says, where LibreOffice takes the diagram's own colours.
- **Lists, 2026-12-24 (v1 after a8ddfe5):** an empty paragraph in a list says the numbering of the list again where the next words go on in
  it (`passedOver`, `src/core/drawingml/text-xml.ts`). It shows no number and takes none, but without that it ends the list, by the rule of
  probe i8n, and the item after it began anew: WithTextBox2.xlsx had 3 in place of 4. Of 164 workbooks with drawings that one is written
  otherwise, of 836 Word files and decks written as `.docx` none.
- **Not asked of Excel:** whether it shows what we write as it showed the original.

### What lies over the cells of a written workbook is told of by name — 2026-12-23, reamkit 1.40.0 (v1 after 05ae07e)

- A written `.xlsx` had none of a sheet's notes, pictures, shapes and controls, and said
  nothing. Each sheet now reports how many of each it lost: a `dropped` loss of `comments`
  (a cell's note and the conversation on it count once), `images` or `shapes`
  (`src/excel/writer/sheet-losses.ts`). `FEATURES.comments` is new; the projection of a
  sheet had used the word already.
- Measured over 654 workbooks: 42 lose 228 shapes, 38 lose 118 notes, 28 lose 84 pictures,
  10 lose 100 controls; 107 workbooks have at least one of these losses, and 188 any loss.
  `strict` refuses them as `.xlsx` only, their pages are complete.
- Since then notes, pictures and shapes are written (the entries above); controls stay out.

### What a written sheet says beside its cells — 2026-12-24, reamkit 1.40.1 (v1 after 85150a4)

- **What was lost, without a word:** the size and the place a window shows a sheet at, its cursor, the colour of its tab, the groups of its rows and columns, copies, the number
  of the first page, the headers of first and even pages, the settings of its printer, the picture behind it. Counted over 642 `.xlsx`: 480 books have a cursor that is not in A1,
  193 a printer's settings, 45 another size, 26 a coloured tab, 7 groups.
- **Now** (`src/excel/writer/sheet-settings.ts`) they go back as the file had them, by the conditions of the entry on what a written workbook gets back: from a list of elements
  and attributes, one for sheets of cells (§18.3.1.99), one for chart sheets (§18.3.1.12). Each piece is held against what is read of the part again. Where the tree still says
  what the file did the element goes back; where it does not the tree's words stand in it.
- **In the tree, for both kinds of file to fill:** `tabColor`, `zoomPercent`, `rowOutlines`, `columnOutlines`, `summaryAbove`, `summaryLeft`. The `.xls` reader does not fill them yet.
- **A renamed sheet** is found by its place while there are as many sheets as there were; else a loss says that the settings of one that had another name are gone.
- **Left out on purpose, in silence:** more than one selected tab (two books; what is typed into one goes into all), a view of a window the workbook has not, marks of a revision.
- **Printer's settings** go back only while the paper and its direction are what they were. **Headers of first and even pages** go back only while the odd one is what it was.
- **New losses, by name:** filters (25 books), the order a sheet was sorted in, scenarios, views saved by name, properties for other programs, errors that are not to be marked,
  slicers of a sheet, what nobody has heard of. Filters, sorting and the rest of tables are to go back next.
- **Compared:** all 654 books written before and after: nothing read of a copy differs that did not before, no part fails a schema it did not fail before. No page changes.
- **LibreOffice's prints** of 176 originals and their copies: 127 alike, 125 before; none is worse than before. Three files ran into the time limit, broken or very large ones.
- **Both profiles:** the same. **Checks:** `tests/xlsx-writer-sheet-settings.test.ts` (13 cases, all failing on the code before), `tests/xlsx-writer-keeps.test.ts`.

### Formulas come to what Excel stores for them — 2026-12-23, reamkit 1.40.0 (v1 after 4439a0c)

- **How it was found:** every formula of the 216 corpus workbooks that have any was worked out and compared with the result
  its file stores: 38,408 formulas, of which 299 (and more behind them) came to something else. Now none does but those of
  the files listed under "Left". The engine is the one the conditional formats use.
- **Change, values given directly:** a text counts as the number it spells (`SUM("1","2")` is 3, `SUM("x",1)` is #VALUE!), but
  is a logical only as "TRUE" or "FALSE" (`AND("1",1)` is #VALUE!). A number is read the way it is typed: `$1,000`, `12%`,
  `(5)`, `6:00`, `2008-02-29`. `+A1` leaves a text as it is.
- **Change, errors:** an error stays one in `&` and in every function of text; `LEN(#N/A)` was 4. `ATAN2(0,0)`, `FLOOR(1,0)` and
  `0^-1` divide by zero, `0^0` and the deviation of nothing are #NUM!.
- **Change, numbers:** `ROUND` rounds the fifteen digits a number shows (0.764275 to 0.76428), and `=`, `<` and the like compare
  them. `FLOOR` and `CEILING` of a number below 0 go down and up. Serial 60 is 29 February 1900, 0 is the 0th of January;
  `DATE(108,1,2)` is in 2008; `WEEKDAY` knows types 11 to 17.
- **Change, ranges:** `SUMPRODUCT` works conditions out cell by cell (`SUMPRODUCT((A1:A9="x")*B1:B9)`), and a list of criteria
  gives a list of results. A criterion is met by a number written as text, an error, a logical and, for `<>` and `""`, an empty
  cell; `SUMIF` adds as many cells as it tests. `MATCH`, `VLOOKUP` and `HLOOKUP` look by halves where the list is sorted, so
  that one that is not gives the cell Excel finds. `SEARCH` takes `*` and `?`.
- **Change:** a cell or a name of another workbook (`[1]Sheet1!A1`, `[1]!Rate`) is told of, not taken for #REF! or for a name of this
  one. A name whose formula asks for a cell that uses the same name is no circle.
- **Left:** tdf171828 and named-ranges-global hold results their own formulas do not give, saved by LibreOffice; bug-fixes and
  bug67784 a `#NAME?` for a wrong number of arguments; tdf147955 zeros (the next item); Spill.xlsx a `#SPILL!`;
  `MODE(B9,2,D7)` with an empty D7 is #VALUE! in Excel 2013 and 2 here.
- **Both profiles:** the same.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/formula-results.test.ts`, whose results are those Excel 2013 stored in FormulaEvalTestData_Copy.xlsx where
  it has the case, else what Microsoft's description of the function says; 20 of its 23 tests fail on 934602a.
- **Corpus:** none of the 74 workbooks with rules changes a page.

### The rules of an .xls that are formulas are read — 2026-12-23, reamkit 1.40.0 (v1 after e1ac89d)

- **Change:** the formulas of an .xls are read as the text an .xlsx has (`biffFormulaText`, `src/excel/xls/biff-formula.ts`):
  every operator, literal and reference, 3-D ones and names included, the functions of Ftab, those called by name (`_xlfn.`,
  the add-ins'). A token it has no words for leaves the formula unread.
- **Change:** its conditional formats are read whole (`parseSheetRules`, `src/excel/xls/biff-rules.ts`): the CF whose condition or
  operand is a formula, the CF12 that compares, works out a formula or takes a top ten, what a CFEx adds (a rule's place, its
  kind, the theme's colours, a CF12 of a CondFmt), and of the format the weight, slant, strike and underline, the lines, the
  number format and the ground. A solid ground is the pattern's second colour; the first was read, which had black for yellow.
- **Change:** its defined names have their sheet and their `$` (`Sheet1!$A$1:$B$2`; `A1:B2` was written to the .xlsx, where Excel
  takes no print area without a sheet), and constants and formulas are kept. Four names of 15228.xls that point into another
  workbook were read as cells of this one, and are left out. A validation keeps both its formulas; a typed list is cut at its NULs.
- **Change:** a rule underlines its cells, in .xlsx too (`CfOverride.underline`); ConditionalFormattingSamples.xlsx p. 30.
- **Measured** in the XFExt records of the .xls Excel for Mac wrote for the mar1 probes: an ExtProp's `cb` counts its own four bytes,
  and theme colour 0 is the light ground and 1 the dark text, as in an .xlsx (they stand beside the palette's 9 in 7 fonts and 8 in
  41); [MS-XLS] numbers them the other way round.
- **Inferred from [MS-XLS], not seen in a file of Excel's:** the CF12's and the CFEx's own fields — the fShowValue bit of a bar, the
  template numbers, a DXFN12 in place of the CF's DXFN. No .xls at hand holds a rule Excel wrote.
- **Not kept:** the formats of two rules that both match are not put together, and "stop if true" is not read; neither is it in .xlsx.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/biff-formula.test.ts`, `tests/xls-rules.test.ts`, `tests/conditional-format-expression.test.ts`. LibreOffice wrote the 62
  corpus workbooks with rules to .xls: of 179 comparison and formula rules 97 come back the same, and each of the others is one
  LibreOffice does not write (a number format, a reference to another sheet, a text rule). One formula for each function: 265 of
  286 the same, the rest LibreOffice has not. The formulas of the cells of the twelve corpus .xls: 12,050 of 12,060 as LibreOffice
  reads them; the other ten point into another workbook.
- **Corpus:** none of the twelve .xls changes; of 74 workbooks with rules one does.

### A comparison rule's operand is a formula — 2026-12-23, reamkit 1.40.0 (v1 after 81d2710)

- **Change:** a `cellIs` rule's operands are worked out as formulas, moved along with each cell (`cellIsMatches`,
  `src/excel/conditional-format.ts`; §18.3.1.10). `$B$1` was compared as the text "$B$1", so no such rule ever painted: 20
  rules of nine corpus workbooks. The cell is compared as `=A1>B1` does it: number < text < TRUE, letters without their
  case, an error meets nothing, a blank cell is 0 beside a number and `""` beside text. A word is therefore more than 100,
  and a number is not equal to `""`; both were compared as text before.
- **Change:** a rule that cannot be worked out for some cell is reported, once for each reason and sheet (`EvalContext.unread`,
  the `onUnread` of `buildConditionalFormatter`; `dropped`, `cellFormatting`): a function the engine has not, a formula it
  cannot parse, a range where one value is meant, `TODAY()` or a `timePeriod` rule without `now`. An error Excel would have
  too (`1/0`, a name the workbook does not define) is none. In the corpus only the clock is left: three workbooks.
- **Change:** `containsBlanks`, `notContainsBlanks`, `containsErrors` and `notContainsErrors` are read as the formula they
  carry; they were dropped without a word (4 rules in the corpus).
- **Change:** the formula engine reads whole columns and rows (`A:A`, `$1:$3`), an omitted argument (`IF(A1,,2)`), a name
  qualified with a sheet, a name local to a sheet, names and sheets in any alphabet (`Лист1!A1` did not parse), the
  `_xlfn.` and `_xlws.` prefixes, and `INDEX` with a row or column of 0; a search of a whole column stops at the last cell
  the sheet holds.
- **Inferred, not measured:** a relative reference that runs off the grid's edge goes round it, as in a defined name:
  `XFD1` in a rule written for A1 is the cell on the left.
- **Corpus:** 7 of the 74 workbooks with rules change (the other 580 have none). Five of them paint the cells LibreOffice
  paints and did not before; tdf167019.xlsx no longer paints cells that hold `#NAME?` red;
  StructuredRefs-lots-with-lookups.xlsx looks the same.
- **Both profiles:** the rule is the same under `'libreoffice'`, which compares a word with a number as unequal and as nothing
  else; no corpus file shows it.
- **Skills:** none needed. **Docs:** `scope.md`.
- **Checks:** `tests/conditional-format-expression.test.ts`, `tests/formula-eval.test.ts`.

### Words past a sheet's last used column — 2026-12-23, reamkit 1.40.0 (v1 after 5b58775)

- **Change:** a text that runs on past all that its sheet holds goes on to its end, on as many more pages as it needs. Before,
  the sheet ended with the page the text began on, and even there the words were cut where their face was wider than the
  estimate the columns were counted by: in Courier New, about a third, they broke off in the middle of the page.
- **Measured** in Excel for Mac's own print of our run2.xlsx: 39 words in E3 on four pages, 13 words centred in the first
  page's last column on two, 17 pages in all. Ours prints the same 17 with the same words on each.
- **How:** the projection knows only an estimate of how wide words are. It gives the sheet a third more columns than that
  (`ESTIMATE_SLACK`), up to 256, and says which are a guess (`TableProperties.reach`, `RowProperties.ifReached`). The
  layout measures the words and takes away the columns, the last rows and the pages they do not reach (`asReached`,
  `src/layout/table-reach.ts`), so a sheet centred on its page is centred by what it shows. A rule at a page's edge
  gives way to words that cross it, no longer to those thought to.
- **Not so:** a print area ends the words. A sheet fitted to its pages keeps to them: its scale hangs on how wide the
  sheet is. A sheet that reads from the right and is centred on its page goes by the plain estimate.
- **Outputs:** PDF alone.
- **Empty pages, measured** in the sheets "Data" of our lab1.xlsx and dat1.xlsx, 2 and 22 pages down: Excel prints every
  page of the sheet up to the last with something on it, empty ones too, also at the end of a strip of columns that more
  strips follow. Ours prints those between two with something on them (tdf171828_fail_to_import_file.xlsx has 23 now) and,
  as before, leaves out the end of each strip and a strip with nothing in it.
- **Assumed, and not asked of Excel:** how far it goes with a text of thousands of letters. cell-value.xlsx has one that
  takes 26 pages here and ends at the 256th column, 11 in LibreOffice, whose pages after the first show none of it.
- **Open:** the empty pages above that ours leaves out. A face that stands in for one we do not have may make a page for a
  sliver of a letter (48495.xlsx).
- **Corrects** "Open" of the entries on text over a page's edge and over empty cells, both below.
- **Skills, docs:** the scope guide says it.
- **Checks:** `tests/sheet-past-last-column.test.ts`, eight cases, four failing on the code before, and one more in
  `tests/sheet-page-edge.test.ts`. Of 654 workbooks 48 change, with 46 pages and 1387 words more; no page of theirs has a
  word in its text that it does not show. Seventeen change their number of pages: eleven come nearer to LibreOffice's, four go
  farther, and two have none to compare. poc-shared-strings.xlsx has 37 pages for 76, of which 75 were empty.

### A workbook's colour that states the theme and an rgb — 2026-12-23, reamkit 1.40.0 (v1 after 5b58775)

- **Change:** a colour element of a workbook with a `theme` and an `rgb` (§18.8.3) is the theme's colour, and the `rgb`, or
  the palette's, only where the theme has none (`baseColorOf`, `src/excel/styles-parser.ts`). Before, the `rgb` won.
- **Why:** tdf113271.xlsx writes `theme="1" rgb="FFFFFF"` for its black text, and most of its words were white on white, on
  all eleven pages. LibreOffice reads it so. Excel itself was not asked.
- **Open:** a run of rich text inside a cell takes its colour from an `rgb` alone, and keeps the cell's where it names the
  theme or the palette (sample.xlsx and sample.strict.xlsx, two runs each).
- **Skills, docs:** none needed.
- **Checks:** `tests/workbook-colours.test.ts`, three cases, one failing on the code before. Of the .xlsx of the corpus it is
  the only one with a colour stated twice.

### The rule under a sheet's title rows, on every page — 2026-12-23, reamkit 1.40.0 (v1 after 5b58775)

- **Change:** where a page repeats a sheet's title rows (`_xlnm.Print_Titles`), the rule the last of them ends in stands under
  them, as on the first page. Before, no page but the first had it: a rule between two rows is the lower one's to draw, and
  the lower row was not on the page (`underTitles`, `src/layout/styled-layout.ts`).
- **How:** the row that opens the page draws, on each piece of the edge, the heavier of its own rule and the titles', as
  between any two rows of a sheet. A merge that goes on under the titles has none there.
- **Assumed, and not asked of Excel:** that it prints the titles with their rule. LibreOffice does. The rule of the row that
  ended the page before is still drawn over the row that opens the next, under the titles too, as it was.
- **Skills, docs:** none needed.
- **Checks:** `tests/title-rows-rule.test.ts`, four cases, all failing on the code before. Of 654 workbooks six change:
  tdf113271.xlsx, tdf171828_fail_to_import_file.xlsx and CVLKRA-KYC_Download_File_Structure_V3.1.xlsx have such title rows, and
  GeneralFormatTests.xlsx, NumberFormatTests.xlsx and NumberFormatApproxTests.xlsx print the letters of their columns, which
  repeat like them: the rule under the letters is on every page as dark as on the first.

### Text and merged cells over a page's edge — 2026-12-23, reamkit 1.40.0 (v1 after 8520343)

- **Change:** a sheet on paper is laid out whole and then cut into pages. Words that run on over a page's side go on on the
  next page, or on the one before, up to the first cell that holds something. A cell merged over the side, the foot or both is
  wrapped in its whole width and aligned in its whole height, and each page shows the part of it that stands there: words,
  fill and rules. No rule stands at a cut, and the fill goes up to it. Before, a text ended at the page's side, and a merged
  cell was squeezed into the part of it on its first page, its rows growing for it, with nothing of it on the next.
- **Measured** in Excel for Mac's own print of our edge1.xlsx (15 pages, ours 15 now and 13 before) and run2.xlsx: text
  running left, right and to both sides, stopped on the next page; merges across, down and both, wrapped and not, top, centred
  and bottom, rows of stated and of free height. A line the foot goes through is cut in two halves, one
  on each page. LibreOffice prints edge1 the same, but that its fill runs out past the page's side, which is not built.
- **How:** `CellProperties.cut` (`CellCut`) says how much of a cell's box is beside, over and under the cell. The bands of
  columns are cut with it (`BandCutter`, `src/excel/column-bands.ts`), the rows of a merge while the pages are filled
  (`MergesOverPages`, `src/layout/styled-layout.ts`), and `lineInWindow` (`src/layout/page-cut.ts`) keeps of each line
  the words that show. A band is not made for words that only an estimate of their width puts there.
- **The PDF's text** has on each page the words that page shows, one the edge goes through on both. Words no page shows,
  because a filled neighbour or the end of the print range hides them, stay in the text once, as before.
- **Repeated title rows** show of a merge what the first page does, its part in the title rows alone. A merge that
  begins in them and goes on below is cut under them: its part in the title rows stands on every page, the one below them
  on the page it is on. Assumed, and not asked of Excel. LibreOffice does the same with the box, but has its words once
  on each page and does not cut them at the title rows.
- **No row grows** for a merged cell any more, one over a page's edge included.
- **Outputs:** PDF alone. SVG and HTML show a sheet whole, without pages, and `.docx`, Markdown and `.xlsx` have none:
  they are the same byte for byte for all 654 workbooks. Under 'libreoffice' the PDF changes in the same 34.
- **Not confirmed in Excel:** a print area that cuts a merged cell. LibreOffice shows the part of it in the area, set as in the
  whole sheet, also of one that begins over it or left of it; ours does the same now. That a data bar, an icon, a
  sparkline, a dropdown, a note's mark and diagonals stand in a cut cell's first part alone is assumed.
- **Open:** A row taller than its page keeps the older way. Title columns (`_xlnm.Print_Titles` with a column range)
  are not repeated, and that is not reported.
- **Corrects** "Open" of the entry on text over empty cells and "Not yet right" of the one on merged cells, both below.
- **Skills, docs:** the scope guide says it.
- **Checks:** `tests/sheet-page-edge.test.ts`, seventeen cases, sixteen failing on the code before; each word of a cut sheet
  is held against the same sheet on one page. Of 2283 corpus files 34 workbooks change, no Word file and no deck, from 1674
  pages to 1682 and from 255 530 words to 256 430. bug66675.xlsx has 240 words fewer: its titles showed the start of a cell
  that stands on the next page. 28 of the 34 pass veraPDF as PDF/A-1a and 2a, as before; the six longest were not asked.

### The rules of an .xls that are not read are reported — 2026-12-23, reamkit 1.40.0 (v1 after 8520343)

- **Change:** a sheet of an .xls says how many of its conditional format rules are not read (`loseUnreadRules`,
  `src/excel/xls/biff-reader.ts`; `dropped`, `cellFormatting`): one whose condition is a formula (CF record, ct 2), one
  that compares with a cell or an expression, a CF12 record that is no scale, bar or icon set, and one of those in a
  colour of the theme. Every one was dropped without a word. A formula rule was kept as the formula `(formula)`, which
  the .xlsx writer wrote out; it is kept no more.
- **Kept:** the place of a rule among those of its record: the second of two is still the second when the first is not read.
- **Open:** reading them, which is next.
- **Skills:** none needed. **Docs:** `scope.md` said the formula rules are read, and says now what is not.
- **Checks:** `tests/xls-rules.test.ts`, three of its four cases failing on the code before. None of the twelve .xls files
  of the corpus has such a rule.

### A sheet's words in a stand-in's wider letters — 2026-12-23, reamkit 1.40.0 (v1 after e9c5a94)

- **Change:** where a sheet's cell would have a word cut inside, or a line its row has no room for, and its words are in a
  face we have only a stand-in for, its letters are set narrower: as little as brings all of it in, and to 1/1.1 of their
  width at the least (`standInSqueeze`, `wordsWhole`, `clipCellToHeight`, `src/layout/styled-layout.ts`). Where that is not
  enough nothing changes. A slide's box has the same tenth and is set smaller; here the height of a line stays, so that no
  row grows or shrinks for it.
- **Why:** the lines are the author's face's, not ours. 15228.xls states a column of 48 pt for "Cumulative" in Tahoma,
  which sets it 49.0 pt wide and our Arimo 50.0; the word was broken before its "e". "Valuation Date Remaining Inforce" takes
  three lines in Tahoma and took four, the last out of sight.
- **A choice, not measured in Excel:** by the outlines of a Mac's own Tahoma "Cumulative" is wider than its column too, 49.0 pt
  in 48, so Excel itself may break it there. How wide Excel takes the word and the column on that sheet is not known: it
  rounds letters to pixels, and Excel for Mac prints such a column 52 pt wide. Within that doubt the word is kept whole,
  since a reader is better served by it than by "Cumulativ / e".
- **Not** for text that does not wrap, for turned or stacked text, for a face of the document's own or with a metric twin,
  and not under 'libreoffice', which measures in the face it has.
- **Outputs:** PDF and SVG are drawn from the same laid-out page and have the same letters. HTML breaks its lines in the
  browser and is as before.
- **Assumed:** that the stand-in is the wider of the two. Half the faces of a Mac with Office come out wider in ours (see
  `STAND_IN_HEADROOM`); one that is wider than its stand-in may have its word cut in Excel where we set it whole.
- **Corrects** "Open" of the entry on merged cells below: "Inforce" is seen again.
- **Skills, docs:** none needed.
- **Checks:** `tests/stand-in-cells.test.ts`, seven cases, three failing on the code before and four for what stays. Of 654
  workbooks one changes, 15228.xls, on pages 21 (letters at 0.977 of their width) and 28 (at 1/1.1).

### Which cell a rule's formula is written for — 2026-12-23, reamkit 1.40.0 (v1 after 98a0cea)

- **Change:** the formula of a conditional format over several areas is written for the topmost row and the leftmost column
  of them all together (`formulaOrigin`, `src/excel/conditional-format.ts`), whichever area comes first and whether or not
  one holds that cell. It was read as written for the corner of the area named first.
- **Evidence:** three workbooks Excel itself saved: conditional_fmt_origin.xlsx (areas `B3:C6 F1:G2`, formula about B1),
  tdf134769.xlsx (`G17:K17 D8:K8`, about D8) and StructuredRefs-lots-with-lookups.xlsx (areas from B415 up to B13, about B13).
  LibreOffice reads it so.
- **Skills, docs:** none needed.
- **Checks:** `tests/rule-areas.test.ts`, both cases failing on the code before. Of 654 workbooks one changes,
  tdf171828_fail_to_import_file.xlsx (`A32:Q210 A19:AC31`): its rules now close each year, where LibreOffice has them, and
  not the month after. Seven more have a rule over several areas whose first is not the top left one, and look the same.

### A cell that holds nothing but its format is blank — 2026-12-23, reamkit 1.40.0 (v1 after 98a0cea)

- **Change:** a cell with a format and no value (`<c r="B6" s="1"/>`, or `<v/>`; a BLANK or MULBLANK record of an .xls) was
  the number 0 in four places, since §18.3.1.4 gives a cell without a type the type "n". It is blank now:
  - to the formula of a conditional format (`cellToScalar`, `src/excel/conditional-format.ts`): `LEN(B6)>0` is false,
    `ISBLANK(B6)` and `B6=""` are true, `COUNTA` passes it over. `B6=0` stays true, as of every blank;
  - among the numbers of a range: it has no part in the stops of a colour scale, bar or icon set, in the mean or in the
    top and bottom ten, and gets no colour, bar or icon itself;
  - in a sparkline, where it is a gap and not a 0;
  - and a cell typed `t="s"` without a value shows nothing. It showed the first shared string.
- **Kept:** a rule `cellIs` still compares a blank as 0 (48539.xlsx). A formula with no stored result is not blank, and is
  read as 0 as before.
- **Evidence:** LibreOffice's print of xssf-enum.xltx.xlsx (it strikes through the items with an X, we struck every one)
  and of 64508.xlsx and 64667.xlsx (the first heading stood in the empty cell of every order). That Excel leaves blanks
  out of a scale, the top ten and the average is assumed: no print of ours has such a sheet.
- **Open:** a classic conditional format of an .xls whose condition is a formula (CF record, ct 2) is not read, and that is
  not reported. None of the twelve .xls files of the corpus has one.
- **Skills, docs:** `scope.md` says what a blank cell is to a rule.
- **Checks:** `tests/blank-cells.test.ts`, all six cases failing on the code before. Of 654 workbooks four change:
  xssf-enum.xltx.xlsx, 64508.xlsx, 64667.xlsx and tdf171828_fail_to_import_file.xlsx.

### Which row grows for a merged cell, and where its words stand — 2026-12-23, reamkit 1.40.0 (v1 after bc2499d)

- **Change, Word tables:** what a cell merged down needs more than its rows add up to goes to the LAST of them. Where that
  one has an exact height none grows, though another might, and the cell is cut at the foot of them all. Before, the last
  row that may grow did (`fitMerges`, `src/layout/styled-layout.ts`).
- **Change, sheets:** no row grows for a merged cell, merged down or across, whether the file states the row's height or
  not (`CellProperties.leavesRowHeight`). Its words are cut at its foot, and stay in the PDF's text. Under
  'libreoffice' a row grows for a cell merged across it alone, as LibreOffice's does.
- **Change, both:** a cell that shows only some of its lines shows them from its top, though it is centred or at the
  bottom. It showed the same lines, further down. So also in a row of an exact height, not merged.
- **Measured** in the programs' own prints of our probes: vm1.docx (Word for Mac, compatibility mode 15, eleven tables)
  and edge1.xlsx (Excel for Mac), and LibreOffice of both. Word, rows exact/atLeast/exact, atLeast/exact/exact and
  exact/auto/exact: cut. Three exact rows and a last one of at least 15 pt, or all of them so: the last grows. LibreOffice
  agrees with Word in all of them. It differs from Excel where a sheet's cell is centred or at the bottom: there it shows
  the middle lines or the last. That is not built, and we show the first under its profile too.
- **Assumed, and as before:** on a slide the last row that may grow does. A cell whose one line is taller than its room
  shows that line at the place its alignment gives, and one that holds a drawing or a table beside its words keeps its
  place when it is cut: neither print has such a cell.
- **Not yet right:** a merged cell the page's edge cuts is squeezed into the part of it on the page, where Excel lays it out
  whole and cuts it. Until that is built its rows grow, or no_drawing_patriarch.xlsx would lose the ends of headings that
  Excel shows on the next page.
- **Open:** a face that stands in for the sheet's own may break a line more than its own does, and the last line then
  has no room: "Valuation Date Remaining Inforce" in 15228.xls (Tahoma) lost "Inforce".
- **Corrects** the entry below: "assumed and not yet printed" for a Word table, and "the last of those takes what is missing".
- **Skills, docs:** none needed.
- **Checks:** `tests/merged-rows.test.ts` and `tests/sheet-cut-lines.test.ts`, four cases failing on the code before. Of
  2283 corpus files nine workbooks change and no Word file or deck. 15228.xls goes from 41 pages to 40.

### The text after a frame that fills the page — 2026-12-23, reamkit 1.40.0 (v1 after 5061faf)

- **Change:** a line that a text frame (`w:framePr`) or a floating table (`w:tblpPr`) before it leaves no room goes on to
  the next column or page. Where nothing else stood on the page it was set at its foot, in the bottom margin, and the
  rest went on: "Pushed to page 2 by the framed text." of tdf104394_lostTextbox.docx stood at the foot of page 1.
- **Measured** in Word for Mac (our probes tga 17 cases, tgc 13, tgf 10 and tgg 12, each in modes 14 and 15; Ream agrees
  in all of them):
  - The text goes whole, whatever the frame's wrap and anchor, beside a table in one too, and a table after it as well.
    A `w:wrap="none"` frame moves nothing. In a section with columns it goes on to the next that is free.
  - Widow control moves the lines under a frame as those under text, in both modes.
  - `w:keepNext` and `w:keepLines` move a paragraph under a frame from mode 15 on. Up to mode 14 they do so only where
    the page holds text besides. Under text they do in both, with a frame between or without.
  - The lines before a frame that is anchored to the page or the margin go round it as long as the page holds them all
    so. Where it does not, the frame goes on to the next page, the text after it too, and those lines stand as if it
    were not there: three lines and a frame of 300 pt over them share a page of 344, five do not. Of two such frames
    the last goes on. A framed table does as a frame.
- **LibreOffice** has the first two so, and never the third with a frame above. Under `'libreoffice'` Ream agrees with
  it in 16 of 17 cases of tga, 9 of 13 of tgc, 8 of 10 of tgf and 7 of 12 of tgg. It lets a frame go on from two lines
  or more, but where one line stands before the frame it prints the page without that line; Ream loses none and does
  as Word there (tga 7, tgg 3, 5, 11 and 12). It parts three kept lines under a frame after the first, moves a table's
  second row on with the third and a kept line with its frame, and sends three lines on from a frame of 300 pt that
  Word leaves beside them (tgc 5 and 7, tgf 2 and 3, tgg 1).
- **How it is found:** each frame that lines already set reach into is found by one pass of the pagination and let go by
  another, so there are now up to 16 passes in place of 8. The probe of twelve such pages needs 13; no file of the
  corpus more than two.
- **Inferred, not measured:** a frame of the header that fills the page moves nothing, as no drawing there does. A
  drawing of the page itself that leaves no room keeps what it did: under one with text at its sides the line stands at
  the foot of the page, in the margin.
- **Counted:** of the 1156 Word files of the corpus one changes under `'word'` and `'ream'`, tdf104394_lostTextbox.docx, and none under
  `'libreoffice'`. No text gained or lost.
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/framed-tables.test.ts`, and `tests/wrap-in-bands.test.ts` for the drawing; 30 of 33 mutants caught,
  the other three cost only further passes.

### A page longer than Word makes one — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

- **Change:** a page of a PDF, a deck or a sheet with a side over 22 inches (31680 twips) is written to a `.docx` at 22
  on that side. What stands on it keeps its size and place, so that what lies past the edge is off the paper; the right
  and the bottom margin give up what the side loses, as far as they reach, and the lines stay as wide as they were. One
  loss for each size of page names both sizes. A side within 22 inches is left alone, and so is a page that a `.docx` or a
  `.doc` states itself (`typesetBy: 'word'`).
- **Decided** by the maintainer's coordinating session, 23.12: no shrinking, since every measure of the writer would have
  to be scaled for two files. That Word refuses a longer page was not tried; 22 inches is the most its own dialog takes.
- **Counted:** 2 of the 2683 corpus files as we write them: function_based_shading_cmyk.pdf (its second page, 26.1 × 17.5
  inches) and bug65228.pptx (26.7 × 15). No `.docx` of the corpus states such a page.
- **Skills, docs:** `guides/scope.md` says so of the `.docx` output; no skill speaks of it.
- **Checks:** `tests/docx-writer.test.ts`.

### The words of a slide and of a diagram in a written `.docx` — 2026-12-23, reamkit 1.40.0 (v1 after 8d5e07c)

- **Change:** the drawing engine and Word set a box's words by different rules, and the writer now states what gives them
  the same place in Word:
  - The space before a box's first paragraph is written as none, and in a deck, a diagram and a canvas the one after its
    last too. Two inner spaces that add up are written as one, after the first paragraph, since Word takes the larger.
    In a deck's cells only the inner ones, for there the outer ones count.
  - Insets are written less half the outline, from whose inner edge Word counts them.
  - A slide's line is written as the multiple of the face's own that comes to PowerPoint's 1.2 times the size, or to the
    share of it that `a:spcPct` states (250 of 240 in Arial, 187 in Lucida Sans Unicode). Word counts the share of the
    face's own line, and the words of a box drifted up line by line. Known for the faces Word's line is known of
    (`wordLineOf`); any other keeps the share.
  - A bullet counts for nothing in a slide's line. In Word it makes its line higher where it is larger or of a taller face
    (a ➤ in Arial comes from Segoe UI Symbol), and that much is taken off the space above its paragraph. A picture for a
    bullet counts with its own height, not with the size of its run.
  - A bullet with no indent stands right before its words, without the two blanks a text format shows there, and so does a
    picture as wide as its indent: Word's tab after it goes to the next stop.
  - `wrap="none"` is left out where every line surely fits its box: by the widths of the standard faces (Adobe's) for
    Arial, Times New Roman and Courier New, a quarter more than Arial's for another face, 0.62 of the size a letter for
    one that sets all alike. Word makes a box that does not wrap as wide as its longest line and leaves its left side
    where it is, so a centred title stood at the left of its box and the box's fill ended with it.
  - Of the insets above and below, a deck's or a sheet's box keeps what gives its words their place, as a diagram's did:
    Word cuts words at them and a slide does not. Not where the words run down the box.
- **Measured in Word:** our own deck of eight slides, written to `.docx` and printed (dkt5): boxes at every anchor with
  spaces, insets and outlines, lists, bullets with a taller line, large ones and pictures, lines at 80 and 90 %, a
  centred title in a wide box that does not wrap, and three tables. Every word stands within 0.3 pt of our own page of
  the copy, but for two faces that others stand in for here (Lucida Sans Unicode, Verdana).
- **Counted** on our own pages of the copies of 485 decks, the tables included: 407 change, none in its number of pages.
  Of their 35761 words 2589 stand more than 8 pt aside or 12 pt up or down from the slide's (5138 before), and the mean
  distance is 3.85 pt (7.29). Two copies have more such words, by 5 and by 1. The words of the documents with diagrams
  (fdo77718, smartart, strict-smartart, strict, fdo87488) stand where the originals have them; they were 4 to 6 pt higher.
- **Open:**
  - In Arial a box's words stand 0.06 of their size higher than on the slide, the first line as much as the last.
  - A character for a bullet that is wider than its hanging indent has a tab after it that goes to Word's next stop. The
    writer does not know how wide it is.
  - What a bullet adds to the first line of its box has no space above it to come off, nor does what is more than that
    space: such lines stand up to 4 pt low.
  - What becomes of a box whose lines may be wider than it: the entry below.
  - Words that run over their box are cut in the copy, as Word cuts them (group.pptx p. 2, with_japanese.pptx). The
    writer does not know how high the words are.
  - A diagram never breaks a word that is too long for its box, and Word does (fdo79822's "Community").
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`.

### Lines taller than their box in a written `.docx` — 2026-12-23, reamkit 1.40.0 (v1 after a09e8cf)

- **Change:** a slide's box that shows nothing but its words is written as high as its lines may need
  (`withRoomForLines`, `src/word/docx-writer.ts`), to the side they run out to: down for words at the top, up for words at
  the foot, both ways for centred ones. The words stand where they stood.
- **Why:** a slide shows the lines that run over the edge of their box. Word cuts them there, and has centred lines and
  those at the foot begin at the top (our probe bxf0, Word for Mac). It leaves a box past the edge of the paper (bxe15).
- **How high:** the lines are broken by the widths of the standard faces, a quarter more for any other (see "Words wider
  than their box in a written `.docx`"), and each counted 1.6 times its largest size, or its stated height, a
  tab an inch. It may only be too high, which nobody sees.
- **Not touched:** a box with a fill, an outline or a shadow, one that is turned, is no rectangle or stands in a group;
  words down the box and WordArt; one that would be higher than Word lets a drawing be.
- **Counted** in the copies of 485 decks: 88 change; lines cut at the edge of their box fall from 139 to 43, words
  out of place from 2024 to 1930 of 32049. In one, 23884_defense_FINAL (page 26), they are 34 for 31: the line that was
  cut is there now, and the centred lines move by half of it.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`.

### Words wider than their box in a written `.docx` — 2026-12-23, reamkit 1.40.0 (v1 after 3c4f493)

- **Change:** a slide's box that does not wrap its words (`wrap="none"`) is written as one that wraps in more cases than
  where every line surely fits (`withRoomForWords`, `src/word/docx-writer.ts`; the widths are those of the entry above):
  - One without words always. An empty bar narrower than its own insets was left to Word's width.
  - Where the lines need the room of the insets too, these give way: both for centred words, the one on the other side for
    words at the left or the right. Not further than half the outline, from whose inner edge Word counts them.
  - An invisible rectangle, unturned and in no group, whose words are centred or stand at the right, is written as wide as
    they need, its side moved out by as much. The words overlap what they overlapped, and the box shows nothing.
- **Measured in Word** (Word for Mac, mode 15, our probe bxe15, 13 boxes): a box stands where its offset says past either
  side of the paper, or both, filled or not, and centres its words in its whole width. One that does not wrap keeps its
  left side for words at the left, in the middle and at the right alike. Our own page has each within 0.1 pt.
- **Counted** in the copies of 485 decks: 20 change. Of the 608 boxes that did not wrap and had centred words or words at
  the right 21 are left; 948 of the 20 decks' 20096 words stand out of place, 1061 before, in no copy more.
- **Open:** a box that shows itself, stands in a group or is no rectangle, and whose words are wider than it: Word makes
  it as wide as they are (4 boxes). WordArt, words down the box and those centred by their own bounds (17).
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`.

### The row heights of a slide's table in a written `.docx` — 2026-12-23, reamkit 1.40.0 (v1 after a09e8cf)

- **Change:** a row of a deck's table states its height less the margins above and below its cells' words
  (`withHeightsLessMargins`, `src/word/docx-writer.ts`).
- **Why:** on a slide a row's height is the whole row's; Word adds the margins to it (see "A stated row height is without
  the cells' margins"). By the default margins of 3.6 pt each a row higher than its words came out 7.2 pt too high.
- **Counted** in the copies of 485 decks: 48 change, 233 of their 307 rows. Words more than 8 pt across or
  12 pt down from their place on the slide fall from 1549 to 510 of 9515. Word prints the copy of our own deck of four
  tables (dkt6) within 0.2 pt of our page of it, and no row drifts from its place.
- **Not touched:** sheets and PDFs, whose cells have no margin above or below.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`.

### The rules of a slide's table in a written `.docx` — 2026-12-23, reamkit 1.40.0 (v1 after a09e8cf)

- **Change:** a table of a deck states less height for its rows, and less margin over and under its cells' words, by half
  the rule at that edge (`withRoomForRules`, `src/word/docx-writer.ts`), and stands higher by half its top rule.
- **Why:** on a slide a rule lies on the edge between two rows and takes no room. In Word it lies in the row under the
  edge, over the row's text, and is added to the least height the row states: 29 rows of 15.5 pt under rules of 1 pt
  ended 20 pt lower than workarea.ppt's (page 23).
- **Details:** the widest rule of any cell at the edge counts, from either row; there is none inside a merge. What one
  margin has too little of the other gives; none is less than nothing.
- **Counted** in the copies of 485 decks: 49 change; words out of place 691 before, 522 after, of 12395, and none
  has more.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`.

### Where the words stand in a slide's lines in a written `.docx` — 2026-12-24, reamkit 1.40.1 (v1 after ec92849)

- **Change:** a `.docx` written from a deck has the words of each line where the slide has them, not at Word's place in a
  line of the same height. Word puts all that a multiple adds under the words, a slide leaves a quarter of the line there,
  so at 150% the words of a text of 20 pt stood 8 pt too high, and at 100% 0.7 pt. Under 100% Word scales the line whole, and
  they are as low as the slide's or up to 1 pt lower: nothing is added.
  - What the words stand lower on the slide goes over the paragraph, as its space before, less what the paragraph above has
    of it. Over the first one too; over text at the foot it comes off the box's bottom inset, and centred text has it
    over it (`slideLine`, `spacesAddedUp` and `boxTextOf` in `docx-writer.ts`).
- **Measured** on a deck of our own (`dkt7`), its copy printed by Word: our page of that copy has all 72 words within 0.21 pt of
  Word's. By our page, the words of the copy are 1.81 pt from the slide's in the mean, 3.31 before, and 37 of 75 within 0.5 pt, 10
  before.
- **Counted:** 127 of 485 copies change, none its page count. A word of theirs stands 2.19 pt from the slide's place in
  the mean, 2.38 before. 53 copies are nearer by more than 0.1 pt, 3 further, by 0.4 at the most: two whose boxes are
  lower than their words or lie upside down, and one in Japanese. Words out of place (12 pt): 1701 before, 1691 after, of
  32875. The boxes cut 92 lines, as before.
- **Not possible with a space before:** a paragraph under one spaced wider stands too low, as there is no space to take
  off (100% under 150%, of 20 pt: 8 pt), and one at the foot too high where the inset is smaller than what it lacks.
- **Not done:** the baseline of East Asian words, for which the Latin face is asked (0.2 pt); lines in points, a twentieth of their height lower in Word; the words of a table's cells.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`, "gives the words of a line the place in it a slide gives them".

### A slide's table in a written `.docx` — 2026-12-23, reamkit 1.40.0 (v1 after 8d5e07c)

- **Change:** a table of a deck (or of a `.ppt`) is written so that Word draws it on its slide:
  - It stays on its slide's page. Word hangs a floating table off the paragraph after it and stands it on that
    paragraph's page; the one after a slide's last table opens the next slide's. Such a table gets a paragraph one point
    high of its own.
  - Its layout is written as fixed. With a grid alone the columns took their widths from the words in them, and a table
    could run off the slide.
  - Its position counts the left margin of its first cell and the twip Word takes off. A copy states no compatibility
    mode, and up to mode 14 it is the cell's text that stands at `w:tblpX` (see the floating tables).
- **Measured in Word** (dkt1, dkt5): five tables, each on its own slide's page, with the columns and line breaks of the
  slide and its words within 0.1 pt of theirs, rows of two paragraphs too.
- **Counted:** 7 tables in 5 corpus decks stood on the next slide's page; all 85 tables of the decks were written without
  a layout. Of hbcu_leadershipsummit's 1248 words 380 were on the wrong slide or off the paper, and none is now.
- **Skills, docs:** `guides/scope.md` says so of the `.docx` output; no skill speaks of it.
- **Checks:** `tests/deck-to-docx.test.ts`.

### The words of a diagram and of a canvas in a Word document — 2026-12-23, reamkit 1.40.0 (v1 after 47bc6de)

- **Change:** a SmartArt node's words, and a locked canvas's, stand where the drawing engine puts them:
  - The space above the first paragraph and under the last is left out, wherever the words are anchored; it was kept, as
    a Word text box keeps it.
  - Two paragraphs are apart by the space after the one and the space before the other together, not by the larger.
  - A diagram's words take nothing of the document's defaults and Normal style, as a canvas's did already
    (`apartFromDocument`). Where the diagram states no spacing they had the document's.
  - A picture in a group is painted over the shapes that stand before it. fdo77718.docx's photographs lay under the
    circles they fill.
- **Measured** in Word for Mac (our probe dgc15, 21 labels in a canvas, printed 23.12, read off its pixels, for Word
  prints a canvas as one picture): Ream agrees to 0.5 pt on 16 and to 0.9 on the two with spaces in percent. The other three state a rectangle of
  their own (`a:txSp/a:xfrm`), below.
- **LibreOffice** takes the larger of two spaces; followed under `'libreoffice'`. Ream agrees there to 0.5 pt on the same
  labels, but for those of spaces in percent.
- **Inferred:** that a diagram's words are set as a canvas's. Word laid our diagram out anew from its data and did not
  use the drawing it caches (probe dgn15), so that print shows nothing about it.
- **Counted:** 8 of the 1156 Word files change, the same under both profiles: fdo73227, fdo77718, fdo78284, fdo79822, smartart,
  strict-smartart, strict and fdo87488. The words of fdo77718, fdo78284 and smartart stood 11, 9 and 5 pt off
  LibreOffice's and stand 1.1, 0.8 and 0.3 off; strict-smartart's went from 15.3 to 3.0, strict's from 18.7 to 6.3.
- **Open:** a space in percent of a line is a share of 1.2 times the size, PowerPoint's measure. Word takes the face's own
  line for it, LibreOffice the size: for 12 pt Arial 13.8 and 12 where Ream has 14.4. A canvas text's own rectangle is not
  read; Word sets such words off the shape, and no corpus file has one.
- **Skills, docs:** `guides/scope.md` says so of diagrams; no skill speaks of it.
- **Checks:** `tests/smartart-docx.test.ts`, `tests/diagram-pictures.test.ts`.

### Widow control beside a drawing up to mode 14 — 2026-12-23, reamkit 1.40.0 (v1 after 47bc6de)

- **Change:** in a `.docx` of compatibility mode 14 or less, and a `.doc`, a paragraph beside a drawing that would leave
  one line for the next page takes the line before it along only where that one stands at one side of the drawing, the
  next would be as wide, and what is left fits in it. Where the last line on the page has text at both sides, or the
  drawing ends under it, nothing moves.
- **Measured** in Word for Mac (our probes wge, 42 cases, and wfd, 27, in modes 14 and 15, printed 23.12): Ream agrees on
  41 and 24 in mode 14, and on all in mode 15. The others are notes, below.
- **Counted:** no file of the corpus changes.
- **Open:** in mode 14 two lines go over, not one, where the line that would stand alone holds a note's number (wfd 20 to
  22, wge 42), but one in wge 37 to 41, which hold notes too. No rule was found that gives both.
- **Not measured:** a line left over that stands in two stretches on the next page, beside a header's drawing: it is
  left alone.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/wrap-further-down.test.ts`.

### The height of a text frame that states none — 2026-12-23, reamkit 1.40.0 (v1 after 47bc6de)

- **Change:** a `w:framePr` with `w:hRule` `exact` or `atLeast` and no `w:h` is as high as it is wide, and one with
  `w:h="0"`, or with neither side stated, as high as its text. Under `exact` it was as high as its text in the first case
  and of no height in the second.
- **Measured** in Word for Mac (our probe texf15, 12 cases over lines 2 pt high, printed 23.12): Ream agrees on all 12, to
  the line. A frame 60 pt wide keeps 60 pt of text off, one 30 wide 30; `w:vSpace` and a place further down are added as
  to a stated height; under `atLeast` seven lines of 12.65 pt make it higher, under `exact` they do not.
- **LibreOffice** has no such height; its profile is as it was.
- **Counted:** no file of the corpus changes: the two that have such a frame state it 0 wide and 0 high round nothing.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/text-frames.test.ts`.

### Turned groups, and pictures and tiles that fill a shape, in Word — 2026-12-23, reamkit 1.40.0 (v1 after 47bc6de)

- **Change:** a group's turn and flips (§20.1.7.5) are read in a `.docx` too, of a `wpg:wgp`, a `wpg:grpSp`, a locked
  canvas and a VML `v:group`, and written back. Its members go round its centre and take its turn on top of their own, as
  on slides and sheets (`turnedMembers`), pictures too. A picture that fills a turned or mirrored shape turns with it,
  tiles as well; before, it lay level behind the shape's outline. Under `a:blipFill@rotWithShape="0"` it lies level, over
  the upright box round the turned shape. Tiles start where `a:tile` (§20.1.8.58) `@algn`, `@tx` and `@ty` say, in every
  format that fills a shape or a slide's background by that element, and are written back so.
- **Measured** in Word for Mac (our probes grt15, 22 cases, grf15, 18, grh15, 12, and grk15, 15, printed 23.12):
  - All 22 groups agree: turned, mirrored, both, nested, pressed, inline, with words, with pictures, in VML. So does the
    outline that text keeps clear of (twf 9).
  - In a group pressed to half its height a member turned a quarter is half as wide on the page, not half as high: the
    group's scale is taken along the way the member lies, from 45° on (`scaleOf`, as Excel and LibreOffice have it).
  - `rotWithShape` unstated turns the picture with its shape. Of the 18 fills the 13 stretched ones agree.
  - A tile is as large as its picture's own resolution makes it (72, 96, 144 and 300 to the inch; `a:blipFill@dpi` plays
    no part). Under each of the nine `@algn`, with `@tx` and `@ty` either way and at half its size, the first whole tile
    stands where Ream has it, to half a point (grk 1 to 11).
- **Decided:** a picture that states no resolution is tiled at 96 pixels to the inch, as in LibreOffice. Word for Mac sets
  144, on the one machine asked, whose screen has twice 72; that is taken for the screen's doing.
- **Counted:** of the 1156 Word files groupshape-rotation.docx and tdf143476_lockedCanvas_position.docx, under both
  profiles, and of the 126 decks and sheets with groups, tiles or diagrams tdf152070.pptx, 5864.pptx and
  GeomLec1.pptx, by their tiles. groupshape-rotation.docx's two shapes stood level, side by side; they stand where
  LibreOffice has them now. tdf152070.pptx's background, 5.8 levels of grey a pixel off LibreOffice's, is 1.1 off.
- **LibreOffice** keeps a member's own angle in a mirrored group where Word turns it the other way (grt 7), leaves a VML
  group's flips out (21, 22), and lays every picture fill level over the upright box, whatever the file says; the last
  is followed under `'libreoffice'`. That it ignores the cut of such a picture (grf 18) and reads its inset otherwise (11,
  12) is not.
- **Mirrored tiles** (`a:tile@flip`), a commit of their own: every second copy, counted from the one `@algn`, `@tx` and
  `@ty` place, is mirrored across, down or both ways, as Word prints it (grk 12 to 15). LibreOffice mirrors none; so
  it is under `'libreoffice'`. No shape of the corpus states it, only the themes of content-control-shape.docx and
  n779642.docx, so no page changes. An HTML page's chart repeats its picture from the corner, unmirrored.
- **Open:** a picture in two colours (duotone) and a chart are carried round and stay level.
- **Skills, docs:** `guides/scope.md` says that a group is turned as one piece; no skill speaks of it.
- **Checks:** `tests/turned-groups.test.ts`, `tests/drawings-in-text-boxes.test.ts`.

### Automatic text colour as LibreOffice sets it — 2026-12-23, reamkit 1.40.0 (v1 after 990c50c)

- **Change:** under `'libreoffice'` text of the automatic colour (§17.3.2.6) turns white by LibreOffice's rule, not by
  Word's: black on an accent blue or on red is white there, as on LibreOffice's page.
- **Measured** on LibreOffice's own pages (our probes atc to atj, 23.12):
  - The switch is a linear luminance of 88 on the 0–255 scale (sRGB undone, 0.2126, 0.7152, 0.0722). Of 570 fills none
    falls on the wrong side; the last white is at 87.992, the first black at 88.0003.
  - The ground is the run's shading, else its paragraph's, its cell's, its box's fill, and at last the page's own colour,
    where the page shows one. A highlight does not count. That is Word's order, but for the page's colour.
  - A fill in part clear counts as it looks on white, in a dark cell too; a gradient by the mean of its two ends, one
    that mirrors itself by the mean of its end and its middle, and either as that mean looks on white at the mean
    opacity of its two ends (our probes aty and atz, 32 fills).
  - A shape whose style names a font (`a:fontRef`, §20.1.4.2.14) and no colour leaves its fill out, not its
    paragraphs' shading. The model carries it as `fontRefColorless`.
- **Counted:** 11 of the 1156 Word files change, 11 pages, under `'libreoffice'` alone, each closer to LibreOffice's:
  table-alignment, table-position-15, NoFillAttrInImagedata, conditionalstyles-tbllook, para-shading, fdo73247,
  tdf109184, tdf124600, tdf124600b, tdf126533\_axialAngle and axialAngle2.
- **Word's rule for a gradient**, measured in Word for Mac (our probes atw and atx, 26 gradients, DrawingML and VML,
  linear and path): the ground is the mean colour along the gradient's length, each channel rounded, against the same
  59.77; so a white end that takes a tenth of the length changes nothing, and 3B3B3B to 3C3C3C counts as 3C3C3C. How
  clear the fill is counts for nothing, in a solid fill too. Word leaves text black on a dark picture, takes a pattern for
  the colour it looks, and goes by the fill whatever the `a:fontRef` says, as we do. A gradient never turned the text
  before. No corpus file changes: the 11 with words on a gradient are drawn as they were.
- **Not asked:** text on a picture fill in LibreOffice, which stays black. HTML follows Word's rule.
- **Skills, docs:** `guides/scope.md` gives both thresholds; no skill speaks of it.
- **Checks:** `tests/auto-text-color.test.ts`.

### Bytes and last paragraphs that Word needs in a written .docx — 2026-12-23, reamkit 1.40.0 (v1 after 990c50c)

- **Change:** U+007F to U+009F in a text are written as the characters Windows-1252 has at those bytes ("\x92" is a
  curly apostrophe), and the five it leaves undefined are left out. A text box or a cell that ends in a table gets a last
  paragraph of one point, an empty one a plain one.
- **Why:** Word for Mac opened no file that held such a character (our probe zapf1, 16.12), and the schema wants a
  paragraph last in a cell; a text box takes the same content. Whether Word refuses a text box without one was not
  tried.
- **Counted:** 5 of the 2633 written corpus files change: three with such a character (forum-mso-en4-134670.xlsx,
  bug1795263.pdf, a `.ppt` of POI's) and two with a text box that ended in a table (tblppr-shape, tdf102466).
- **Done since:** two copies held a page wider than Word's 22 inches: "A page longer than Word makes one".
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/docx-writer.test.ts`, `tests/drawings-in-text-boxes.test.ts`.

### Drawings inside a text box in a written .docx — 2026-12-23, reamkit 1.40.0 (v1 after 990c50c)

- **Change:** a shape or a group inside a text box is written as a locked canvas (§20.3, `lc:lockedCanvas`): its shapes
  `a:sp`, its pictures `a:pic`, its groups `a:grpSp`, its charts `a:graphicFrame`, and their words DrawingML text
  (§20.1.2.2.41 `a:txSp`) with each run's size, weight, slant, underline, colour, faces, spacing and raise. Up to 1.40.0
  they were written as `wpg:wgp` and `wps:wsp`, and a drawing that floats as `wp:anchor`, inside `w:txbxContent`.
- **Why:** Word keeps neither there. Of 1121 corpus `.docx` files 13 hold a DrawingML drawing in a text box: ten
  pictures, two charts and a locked canvas (two files), each `wp:inline`; three more hold VML. A probe of ours that
  nested shapes and a group (lsd14, 23.12) did not open in Word for Mac, and no other cause was found. The nested form
  has not been sent there again, nor has the new one been printed: it is the form of Word's own files.
- **Reported as losses:** a drawing that floated and stands in the text box's lines now; and in the words of such a
  shape a table (its text stays), a list marker, a border or a fill, a field (its last result stays), a link, and,
  dropped, a drawing, an equation and a note.
- **Counted:** of 2683 corpus files of every format 2633 can be read and were written as `.docx`. Four held a shape
  inside a text box, all of them Word files (fdo76249, fdo78300, fdo78658, fdo78663); none does now. No deck, sheet,
  `.doc` or PDF of the corpus comes out with one. Ream lays the four copies out as their originals, by eye.
- **Skills, docs:** `guides/scope.md` says how shapes in a text box are written; no skill speaks of it.
- **Checks:** `tests/drawings-in-text-boxes.test.ts`.

### Two frames at one place — 2026-12-23, reamkit 1.40.0 (v1 after the tables beside a shape)

- **Change:** text beside two text frames (`w:framePr`, §17.3.1.11) that overlap keeps off both: they are one to it, as
  wide as the two together, whichever comes first. It went by the first alone before, and ran over the other.
- **Measured** in Word for Mac: tfs 36 and tgb 11, printed 23.12, in modes 14 and 15.
- **Counted:** none of the 1156 Word files changes, in any profile.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/text-frames.test.ts`.

### A table beside a shape in LibreOffice — 2026-12-23, reamkit 1.40.0 (v1 after the spacing in lines)

- **Change, under `'libreoffice'` alone:** a table keeps clear of what LibreOffice holds in a frame, and of nothing else that
  is drawn. It went below every drawing with text at its sides.
  - A picture is one, unless it is turned; one with text at one side only is passed over, as before.
  - A shape without words is none: the table runs under it. So is a group's, each shape asked by itself.
  - The words of a DrawingML shape are in one: the shape's text rectangle, and 0.2 cm (5.7 pt) under it, whatever side the
    text takes.
  - A VML box with words is one itself. Any other VML shape holds its words in one of its own size, with the 5.7 pt.
  - In a `.doc` a text box is one and every other shape's words are not; a turned picture stays one.
- **Measured** in LibreOffice (our probes twg, twh, twi, twj, twk and twn, 97 cases, each in modes 14 and 15): Ream
  agrees on all but three, in both modes: a box with words turned a quarter or 30° (twj 8, 9), and a VML text box with text at its larger
  side (twn 8). Of their `.doc` copies 60 of 61 agree.
- **Word** is not touched: it asks any drawing.
- **Counted:** one document of the corpus moves, and under 'libreoffice' alone: poi-docx/checkboxes.docx,
  its table 5.7 pt lower, clear of the text box above it.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/tables-beside-drawings.test.ts`, `tests/doc-reader.test.ts`.

### Paragraph spacing in lines — 2026-12-23, reamkit 1.40.0 (v1 after the outlines of drawings)

- **Change:** `w:beforeLines` and `w:afterLines` (§17.3.1.33) are read, laid out and written; they were ignored. In the
  model they are `spacingBeforeLines` and `spacingAfterLines`, in hundredths of a line.
- **Measured in Word for Mac** (our probe lns, 17 cases in modes 14 and 15, printed 23.12): Ream agrees on all 34 pages, and
  now on asu 10 as well.
  - Lines above 0 stand in place of any length in points, beside them or from a style or the document's defaults.
  - A line is the pitch of a document grid of type `lines` or `linesAndChars`, else 12 pt, whatever the letters' size.
  - 0 lines are as none stated: the length beside them stands.
  - An automatic space (`w:beforeAutospacing`) stands in place of both.
- **LibreOffice** goes by the length in points where one is stated, and takes a line for 12 pt on every grid. So does
  `'libreoffice'`, on all 17 pages.
- **The writer** states the lines, and beside them the length LibreOffice goes by.
- **Inferred:** 0 lines alone over a style's length leave that length; a paragraph off the grid (`w:snapToGrid` 0) and one in
  a cell take the pitch as any other.
- **Open:** a `.doc`'s own properties for it are not read: we have no source for their codes that we could check.
- **Counted:** 6 of the 1156 Word files state lines, 3 of them change and 2 to the eye. On FDO77715.docx's 46 pages it is a
  hundredth of a line; dml-groupshape-paraspacing.docx goes from 6.6 to 3.0 off LibreOffice's page.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/spacing-in-lines.test.ts`.

### Text along the outline of a drawing it hugs — 2026-12-23, reamkit 1.40.0 (v1 after the lines kept beside a drawing)

- **Change:** text wrapped `tight` (§20.4.2.18) or `through` (§20.4.2.19) goes along the outline of its drawing, line by
  line, where it went past the outline's bounds before. Read are `wp:wrapPolygon` (§20.4.2.16), the `wrapcoords` of a VML
  shape with `w10:wrap` of either type, and `pWrapPolygonVertices` (property 0x0383) of a `.doc`'s drawing, all in
  21600ths of the drawing. The geometry is in `src/layout/wrap-outline.ts`.
- **Three rooms and more** beside several drawings are all filled, from left to right, whatever the wrap; two were before.
- **Measured in Word for Mac** (our probes tws, 72 cases in modes 14 and 15, and twf, 24 cases in both, printed 23.12). Ream
  agrees on every page, on twf 9 since the turned groups:
  - The outline is the one stated, whatever the drawing shows, for a picture as for a shape, also past its extent. It
    is turned and mirrored with the drawing. `wp:effectExtent` plays no part. One that states none has its box.
  - A line keeps clear of all of the outline between its top and its foot.
  - `tight` leaves one stretch blank, from the outline's first point there to its last. `through` fills each gap, three
    stretches of a line and more. A stretch beyond the second that is too narrow for the paragraph's widest word is
    passed over.
  - The distances at the sides are added whole. In mode 15 those above and below keep a line off that is nearer, by the
    whole of the ones aside; up to mode 14 they are nothing.
  - An outline of no width parts the line it stands in.
  - twf 9 is a group that is turned: its outline turns with it.
- **Measured in LibreOffice** (tws, twf, and twl and twm, 52 and 26 cases set left and right): it goes by what a shape
  draws, and by the points stated only of a picture that is neither turned nor upside down, as far as they lie in it. Any
  other picture is its extent. The distances go round the corners: a line `d` off keeps what is left there of an ellipse
  of them. Ream agrees on 62 of tws's 72, 21 of twf's 24, 77 of twl's 104 pages and 38 of twm's 52. What is left are lines
  a letter longer or shorter, a picture's pixels, turned pictures with distances, turned groups and bent connectors.
- **A `.doc`'s outline** is read as a `.docx`'s. Word agrees on 16 of the 24 cases of LibreOffice's `.doc` copy of twf
  (twfd15, printed 23.12). There it goes by what a drawing shows: two pictures whose points make a triangle have their
  box, and a group that states none has the one square drawn in it, where Ream has the points and the group's box. The
  shapes do not say that their outline was edited (`fEditedWrap`, [MS-ODRAW] 2.3.4.44), which may be why. The rest are a
  freeform that LibreOffice left as a dot, and turned drawings. No `.doc` of the corpus hugs a drawing. **Open.**
  LibreOffice shifts and stretches one by 15 units of the picture's own size, as it reads and as it writes, and Ream does
  not. No `.doc` of the corpus states one.
- **Counted:** of the 1156 Word files 3 change, in every profile, and no text comes or goes. Off LibreOffice's page, out of
  255, before and after under `'libreoffice'`: tdf143219\_ContourWrap\_rotate.docx 14.0 and 8.8, picture-wrap-polygon.docx
  6.1 and 3.2, position-and-rotation.docx 3.9 and 3.2.
- **Skills, docs:** `guides/scope.md` says it. No skill speaks of wrapping.
- **Checks:** `tests/tight-wrap.test.ts`, `tests/wrap-one-side.test.ts`, and `tests/doc-reader.test.ts` for the `.doc`. 38 of
  41 mutants are caught; the other three cost only further passes.

### Lines kept together beside a drawing — 2026-12-23, reamkit 1.40.0 (v1 after the text beside drawings further down)

- **Change:** widow control (§17.3.1.44) and `w:keepLines` (§17.3.1.14) count lines beside a drawing too. Text at both
  sides of one makes one line of two stretches or more, and is counted once; such a paragraph was broken wherever the
  page ended before.
- **Measured** in Word for Mac (our probe wfd, 27 cases, printed 23.12 in modes 14 and 15): Ream agrees on all 27 in mode 15 and on 21 in mode 14. One line of two or three stretches does not stand
  alone at a page's foot or head, unless `w:widowControl` is off; a paragraph that keeps its lines goes to the next page
  whole; a note stays with the stretch its number stands in.
- **LibreOffice** agrees on 24 of the 27, in both modes. Its 15 differs: with text at one side alone it moves a line more,
  since what is left would be one line of the next page's full width. Ream follows Word there.
- **Counted:** 1 of the 1156 Word files changes, under `'word'` and `'ream'`: special\_styles.docx keeps a line of two
  words with the rest beside an envelope's frame. LibreOffice has both on the page before.
- **Up to mode 14** Word counts what is left otherwise: "Widow control beside a drawing up to mode 14".
- **Open:** a chain of kept titles whose last paragraph stands beside a drawing is asked without the drawing.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/wrap-further-down.test.ts`.

### Text beside drawings further down — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Fixed**, in every layout profile; both faults are in the published versions:
  - A paragraph beside one drawing after another, with full lines between them, went round the first alone. The lines
    beside the second had the column's width and ran across it.
  - Of a line with text at both sides of a drawing, the second stretch went over to the next page where the line was the
    last on its page.
- **Measured:** our probe wfd (27 cases, modes 14 and 15): cases 1 and 2 are two drawings and a gap, 3 to 8 a page's foot.
  Word for Mac and LibreOffice agree with Ream now, but for a word more or less in a line of LibreOffice's 1 and 2.
- **Counted:** no document of the corpus changes with it.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/wrap-further-down.test.ts`.

### The outline of a tight wrap in a written .docx — 2026-12-23, reamkit 1.40.0 (v1 after 81d2710)

- **Change:** a drawing whose text is wrapped `tight` (§20.4.2.18) or `through` (§20.4.2.19) is written with its
  `wp:wrapPolygon` (§20.4.2.16), which the schema asks for and which was left out up to 1.40.0. The points a `.docx`
  states are read into `FloatAnchor.wrapPolygon` and written back; a drawing that states none is written with
  its box.
- **Seen in Word for Mac:** a file of ours whose polygon was empty (probe twr15, 23.12) opened to an alert. What Word
  makes of one that is missing was not tried, for it may be the same alert. A copy Ream wrote of tws15 opens, and Word
  sets the text of all 72 cases as in the original (twc15, printed 23.12).
- **Skills, docs:** no change of guidance; `guides/scope.md` names the wraps already.
- **Checks:** `tests/wrap-polygon.test.ts`.

### Fixed paragraph spacing in place of HTML's — 2026-12-23, reamkit 1.40.0 (v1 after 8520343)

- **Change:** `w:compat/w:doNotUseHTMLParagraphAutoSpacing` (§17.15.3) of a `.docx` and `fDontUseHTMLParagraphAutoSpacing`
  of a `.doc`'s Dop ([MS-DOC] Copts, the bit after fFtnLayoutLikeWW8) are read, and written to a `.docx`. Under it the
  space after a paragraph and the space before the next add up, where the larger of the two stood before, and an
  automatic space (`w:beforeAutospacing`, `w:afterAutospacing`) is none: the length stated beside the flag, or by a
  style below, is the space, and there is none where none is stated. The items of one list keep theirs, and it stands
  at a cell's edges and over the document's and a text box's first paragraph, as any stated space does. The head of a
  page takes a space before as it did. A copy keeps flag and length.
- **Measured in Word for Mac**, modes 14 and 15 alike, page for page (our probes asn 1–8, atn 1–14, asr 1–18 and
  asu 1–13, printed 23.12): Ream agrees on all 106 pages, asu 10 since spacing in lines
  (`w:beforeLines`) is read.
- **Three answers to how much an automatic space is under the setting:**
  - the standard (ECMA-376, "Use Fixed Paragraph Spacing for HTML Auto Setting"): 5 pt before and 10 pt after;
  - LibreOffice: 5 pt before and 5 pt after, whatever is stated, and none between two items of one list;
  - Word: the length stated. Beside a flag of its own Word writes `w:before="100"`, 5 pt, which is where the 5 comes
    from. asu 1–4 and 6 state none, or 0, or 24, and that is what stands.
  Ream goes by Word, and by LibreOffice under `'libreoffice'`.
- **Measured in LibreOffice** (asn, atn, asr): Ream agrees on 76 of 80 pages under `'libreoffice'`. The other 4 are two
  cases (asn 5 and atn 13) in both modes: a length on the paragraph over a flag its style states, and a style's length
  where the paragraph turns the flag off. LibreOffice takes the paragraph's length for both, and leaves nothing. The
  same two cases without the setting (as 5 and at 13, 4 pages more) differ in the same way. Ream goes by Word there:
  Word for Mac printed as and at on 22.12 and asn and atn on 23.12, and the standard says the same (§17.3.1.33, a
  style's attributes are inherited one by one; see "Automatic spacing a style asks for").
- **Inferred:** a `.doc` whose Dop ends before that bit, Word 97's and Word 6's, is taken as set, as in LibreOffice.
- **Counted:** of the 1156 Word files 16 `.docx` and 3 `.doc` state it, and 3 `.doc` are older than it. Two change.
  53379.doc: 339 of 359 gaps between successive lines are LibreOffice's now and 305 of 357 were before, under `'word'`,
  over 30 pages as before; under `'libreoffice'` 307 of 363 and 293 of 374, over 30 pages for 28 (LibreOffice's 28 are in
  a narrower stand-in for its font). n778140.docx moves only under `'libreoffice'`: its one line from 72 to 77 pt, LibreOffice's
  place.
- **Skills, docs:** `guides/scope.md` names it. No skill speaks of spacing.
- **Checks:** `tests/auto-spacing.test.ts`, `tests/doc-reader.test.ts`, `tests/doc-word6.test.ts`,
  `tests/docx-writer.test.ts`.

### Drawings and floating tables that may not overlap — 2026-12-23, reamkit 1.40.0 (v1 after bc2499d)

- **Change:** a drawing with `allowOverlap="0"` (§20.4.2.3), a VML shape with `o:allowoverlap="f"`, a table with
  `w:tblOverlap` `never` (§17.4.56) and a `.doc` drawing with fAllowOverlap off no longer stand over one another
  (`clearOfPlaced` in `src/layout/placed-boxes.ts`). The flag was read nowhere, and lost on the way to a `.docx`.
- **Measured** in Word for Mac (our probes ovl 37 cases, ovm 39, ovn 18 and ovo 20 in modes 14 and 15, and ovq 7 in mode
  14: 234 of 235 pages agree within 1.6 pt):
  - It is enough that one of the two may not. The later one in the document moves, whichever it is, and whatever their
    z-order, paragraphs or distances; touching is no overlap. One that text goes round and one it does not, never mind
    each other. A drawing is met by its extent, a table half a point past its outer rules.
  - It goes to the right, flush with what is in its way and past the next one there too, as long as it ends on the
    paper, margins or not. From mode 15 it goes to the left else.
  - Where neither has room it goes down and looks beside it again: from mode 15 to the nearest foot of what is in its
    way; up to mode 14 by its own height each time, and up again to that foot where it has not gone aside. Up to mode
    14 it goes over the paper's foot, from mode 15 it goes up instead.
  - What the header or the footer holds counts too. Up to mode 14 a drawing that may overlap minds it only from the
    first in the body on that may not.
- **LibreOffice** (ovl to ovo, 224 of 228 pages) moves only one that may not itself, and only
  down: a drawing under those of its own paragraph, where they touch at the side too, a table under the tables before it
  in the body. It holds it on the paper. So does Ream under `'libreoffice'`.
- **Cases that don't agree:** in ovq 2 a drawing beside one of the header that may not, with a second over both that
  may: Word sets the second beside the header's and the first past it by twice its width; Ream sets them in their order.
  In LibreOffice one behind the text in the body goes under those in front of it up to mode 14 (ovl 16 and 21), and VML's
  flag is not read (ovm 28); Ream takes them in their order, and reads it.
- **Inferred, not measured:** a text frame, a drop cap, a drawing in a table's cell and a floating table that the page
  breaks take no part. One hardly high goes down a point at a time.
- **Counted:** of the 1156 Word files one changes, in each profile: tdf124600b.docx, whose header stands its green
  drawing under the red one as LibreOffice does, with the page's text below both. No text gained or lost.
- **Skills, docs:** `guides/scope.md` names the three properties. No skill names the old behaviour.
- **Checks:** `tests/placed-boxes.test.ts`, 20 cases; of 46 breaks of the rule 45 fail one of them or never end, and the
  last, which takes `layoutInCell` for the flag, is the business of the tests of cells.

### How far the text keeps off a floating table — 2026-12-23, reamkit 1.40.0 (v1 after 5061faf)

- **Change:** the text beside a table with `w:tblpPr` begins at the table's outer rule, past the rule's own half, by the
  distance stated (`w:leftFromText`, `w:rightFromText`), or half a point where that is less. Ream kept the distance
  stated from the middle of the rule, and none where none was stated.
- **Measured** in Word for Mac, modes 14 and 15 (our probes tfv 24 cases and tey 30: Ream agrees in all to a tenth of a
  point). The distance above and below is as stated. It is the rule of a table in a frame, less the cells' margins that
  one keeps off by besides.
- **LibreOffice** keeps the distance stated and no more; so does Ream under `'libreoffice'`.
- **Counted:** of the 1156 Word files seven change under `'word'` and `'ream'`, five of them to the eye
  (table-floating.docx, table-floating-margins.docx, tdf125324.docx, fdo76583.docx and n775899.docx), and none under
  `'libreoffice'`. No text gained or lost.
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/framed-tables.test.ts`, `tests/wrap-in-bands.test.ts`; its mutants are among those of the entry above.

### Tables in text frames, and what a frame is — 2026-12-23, reamkit 1.40.0 (v1 after c63e48e)

- **Change:** a table whose paragraphs state a `w:framePr` (§17.3.1.11) floats where the frame says, in a header too,
  and the text goes round it. It stood in the text. A `.doc`'s does as well: Word 97 floated its tables so.
- **Measured** in Word for Mac (our probes tfr 41 cases, tfs 46, tfu 18, tfv 24, tfw 26, tey 30, tez 19 and tgb 12, in modes
  14 and 15, and tfu without one, which is as 14):
  - **What makes a frame** (`isTextFrame`) is any one thing that is not a paragraph's own: a width or a height, an
    offset, an alignment other than `left` or `inline`, a wrap other than `auto`, the page or the margin as the
    horizontal anchor, the text as the vertical one. `w:hSpace`, zeros and the page or the margin as the vertical
    anchor alone make none.
  - A paragraph's `w:framePr` goes over its style's attribute by attribute; one took the other's place whole. An
    offset takes the place of an alignment, and the other way round.
  - A table floats row by row, by the row's first paragraph: that of a table its first cell begins with, where it
    does, and of the rightmost cell of a table that runs from the right. Rows, tables and paragraphs that follow
    each other with the same frame are in one. A merged cell parted so shows its words in each part. `w:tblpPr` beats
    the frame.
  - The frame is as wide as it states, else as the table with its indent, less its last cell's margin up to mode 14
    and with its outer rules from mode 15; under a paragraph, as the column. A height stated exactly hides the rows
    below it.
  - The text keeps off by `w:hSpace` or half a point, whichever is more, and up to mode 14 by the outer cells' margins
    and half their rules besides.
  - An offset from the page or the margin is written a twip long, as a floating table's is, and one across from the
    text also. This takes the place of the twip the text right of a frame had been given.
  - Without a `w:y` the frame stands at its own place up to mode 14, and at the top of its anchor from mode 15.
  - Up to mode 14 a side of the frame of less than an inch stays blank, from mode 15 one of less than 18 pt.
  - The lines set before a frame that is anchored to the page or the margin go round it too. It was printed over them.
- **LibreOffice** (its own prints of the same files), under `'libreoffice'`: no table floats by its frames, and the
  paragraphs of the same frame above and below one stay in the text. A style's frame alone makes none, nor does an
  `inline` one; `w:wrap="auto"` or any vertical anchor alone does. No text stands beside one that states no wrap, or
  `tight` or `through`.
- **Where Ream does not agree with Word** (1 case of 41, 3 of 46, 1 of 18, 2 of 12; the others agree throughout):
  - tfr 40, tfs 17 and 22: a frame anchored to the page's side with no `w:x`, or aligned `left`, is printed 11.3 pt in,
    at the printer's margin. Ream sets it on the edge.
  - tfu 4, and tfs 34 in mode 15: Word leaves out the words of a cell or row that the frame cuts off. Ream draws them
    under the clip: they show nowhere, but are in the text layer.
  - tgb 1 in mode 15: Word prints nothing at all of a table that runs from the right and is framed by its first cell.
    Ream sets it as in mode 14.
- **Inferred, not measured:** a table alone in a frame of no stated size goes on over the foot of the page, as one with
  `w:tblpPr` does; one paragraph's height rule over another's height; and the whole of the `.doc`'s, for no file of the
  corpus has such a table. LibreOffice gives cells without stated margins 5.4 pt where the document has no table style;
  Ream 0, which is most of the difference left in the probes.
- **Counted:** of the 1156 corpus files 19 change under `'word'` and `'ream'`, 13 of them to the eye, and three under
  `'libreoffice'`; no text comes or goes. Against LibreOffice's pages tdf104394_lostTextbox comes 7.5 points nearer
  and fdo60957-2 4.1. special_styles moves 30.1 away and is right: its text goes round the frame now, as in both, and
  its last line turns the page.
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/framed-tables.test.ts`, 23 tests; 54 changes to the code tried, each of which a test catches

### Which lines are numbered, and how — 2026-12-23, reamkit 1.40.0 (v1 after f27e385)

- **Change:** where a section numbers its lines (`w:lnNumType`, §17.6.8):
  - `w:suppressLineNumbers` (§17.3.1.35), by the paragraph or its style, passes the paragraph's lines over: no number,
    and none counted. It was not read. It is written back to a .docx.
  - An empty line and one of nothing but a drawing have their number. They were counted and showed none.
  - The numbers are in the "line number" style over Normal and the defaults in every profile, as they were under
    `'word'` alone. In the others they took the face and size of the line's first word.
- **A `.doc`** has its line numbers now: how many lines apart, from which number, how far off and where they start again
  (`sprmSNLnnMod`, `sprmSLnnMin`, `sprmSDxaLnn`, `sprmSLnc`), the paragraphs passed over (`sprmPFNoLineNumb`) and
  the style (sti 40), of a Word 95 file too.
- **Measured** in Word for Mac (probe lns, 24 cases; Ream agrees in all), and LibreOffice agrees but for the points
  below. Lines of a table or a frame are not counted; a hidden paragraph is none; the number stands on its
  line's baseline whatever the line holds. The `.doc` was compared with LibreOffice's page of its copy of the probe.
- **LibreOffice** sets the number in its style over the document's defaults alone, without Normal, and counts by one
  rule for the whole document. Ream follows Word in both, under `'libreoffice'` too: in the corpus they look alike.
- **Counted:** of the 1156 corpus files three change under `'word'`, four in the other profiles, no line of text:
  tdf121663, tdf121664 and tdf48658_transparentOLEheader gain seven numbers on empty lines, each of which LibreOffice
  shows, and fdo79738's are smaller. No `.doc` of the corpus numbers its lines.
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/line-numbers.test.ts`.

### Lines on a document grid — 2026-12-23, reamkit 1.40.0 (v1 after f27e385)

- **Change:** the lines of a section with a document grid (`w:docGrid` of the type `lines` or `linesAndChars`, §17.6.5)
  stand on it as Word sets them (`onGridRows`). The spaced height had been rounded up to whole rows, so that 1.15 took
  two rows where Word takes one and a bit, and a line of an exact height was rounded too.
- **Measured** in Word for Mac (probe grw, 86 cases in modes 14 and 15; Ream agrees in all, under `'word'` and
  `'ream'`). A line takes as many rows as its content needs at single spacing. Then, by the paragraph's `w:spacing`:
  - `auto`: the height is the rows, or the multiple of one row where that is more, and the content is in the middle of
    it: a drawing as much as words, and one lower than a line of text by its own height.
  - `atLeast`: the rows, or the height stated, which is then above the rows.
  - `exact`: the height stated, off the grid.
  - `linesAndChars` as `lines`; without a type there is no grid.
- **Who stands on it** (probes grc and grs, 18 cases each; all agree): the body, text boxes, frames and notes. A
  table's cells do only under `w:compat/w:adjustLineHeightInTable` (§17.15.3), read and written now, and headers and
  footers never. Text broken anew beside a float had lost the grid and keeps it.
- **LibreOffice** (the same probes), under `'libreoffice'`: a multiple is of all the rows, with the extra under them,
  and adds lines of its text to a paragraph's last line; text is in the middle of a height stated; a line with a
  drawing has it at the head of its rows. Text boxes, frames and notes are off the grid. 83 of the 86 cases agree.
- **Open:** in LibreOffice an empty paragraph of 24 pt takes one row, the last line of a page hangs its extra over the
  foot, and a cell off the grid ignores its paragraphs' spacing but on the last line. What a text box in a cell or a
  header does is not measured; it goes with them. A `.doc`'s grid (`sprmSClm`) is not read: none of the 21 has one.
- **Counted:** 16 of the 1156 corpus files have a grid. Four change under `'word'` and `'libreoffice'`, three under
  `'ream'`, no line by more than 6 pt and no page count: chtoutline, customxml, image-hyperlink, tdf131594 and the two
  of tdf126533.
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/document-grid.test.ts` (new), `tests/line-drawings.test.ts`, `tests/docx-writer.test.ts`.

### VML shape types declared elsewhere in the part — 2026-12-23, reamkit 1.40.0 (v1 after f27e385)

- **Change:** Word writes a `v:shapetype` (§14.1.2.19) once in a part, in the picture that uses it first, and later
  pictures only name it. Ream looked for it in the same `w:pict` alone, so the later ones lost all it says: the drawing
  canvas of WordWithAttachments.docx, a picture frame with `stroked="f"`, was drawn with a black frame. The types of the
  whole part are read now (`ParseContext.vmlTypes`), body, header, footer and notes each by their own; the picture's own
  come first.
- **From the type:** `filled`, `stroked`, `fillcolor`, the path and the values were read already; `strokecolor` and
  `strokeweight` are now.
- **A type no part declares** is known by its number, `#_x0000_t75`. The picture frame (75) then has no line and no fill
  unless the shape states one. That is inferred from the type as Word writes it: MS-ODRAW gives lines and fills no
  default by type, and probe spt1 did not ask of 75.
- **A shape that draws nothing** keeps its room in a line of text, also inferred; floating, it is still left out.
- **Counted:** of the 1156 corpus files 98 shapes in 26 name a type declared in another picture, 20 in 12 one that is
  nowhere. Six look or are written otherwise, in all profiles, three of them to the eye, each nearer to LibreOffice's
  page: WordWithAttachments (the frame), n705956-2 (a red box that was white, its fill by the type of another picture)
  and fdo76316 (two black boxes where empty picture frames stand).
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/vml-shape-types.test.ts` (new).

### A list item that is only a drawing — 2026-12-23, reamkit 1.40.0 (v1 after f27e385)

- **Change:** a paragraph of a list (§17.9) that holds a drawing and nothing else has its number and is counted, whether
  the drawing is a picture, a shape, a group, a chart or an old VML one, in the body, a cell, a header, a footer, a note
  or a text box. The reader took such a paragraph for a block of its own, which has no number, so tdf118701.docx counted
  1, 2, 3 where it has four items. `ParseContext.isListItem` keeps it a paragraph; a style's list counts too.
- **Measured** in Word for Mac and LibreOffice (probes lsfa, lsfb and lsg, 89 lists, modes 14 and 15). Ream agrees with
  Word in all but two, where Word prints an old VML picture wider than 262 pt cut off there:
  - The number stands at the foot of the drawing's line, on its baseline, and in Word adds nothing under the drawing.
    Drawings with a number are drawings alone: their line is as tall as they are, and as the number's line at least, up
    to mode 14 with its descent and from mode 15 on without. LibreOffice has the number's descent under the drawing.
  - A drawing with no room beside its number stays there in Word and hangs past the margin, be it wider than the
    column. LibreOffice moves it to the next line and leaves the number on one of its own (`breakBelowMarker`).
  - Lists in text boxes, and in a group's members, count in one count of their own, apart from the body's. In a header
    or a footer as well, and in a `.doc` (these two INFERRED).
- A paragraph that ends a section and holds a drawing or a formula is an item (INFERRED); an empty one still is none.
- **Other formats:** Markdown and HTML write the number. Markdown keeps the place of a numbered item it can show nothing
  of (`2.`), an empty bullet it still leaves out. A written .docx keeps the item and the picture's `descr`.
- **Alternative text:** an inline picture's (`wp:docPr/@descr`, VML `alt`) was lost, and is now in HTML, Markdown and
  .docx. In a tagged PDF a picture between words is a Figure of its own with it; it had been part of its paragraph's
  words.
- **Open:** LibreOffice starts the drawing it moves down at the first line's indent, where Ream takes the item's, and
  moves it a fraction of a point sooner. A hidden drawing in an item is drawn under `'libreoffice'`, as before.
- **Counted:** 4 of the 1156 corpus files change, in all profiles: tdf118701, chartex, 60316 (a list in text boxes) and
  fdo87488, whose drawing is wider than its column. LibreOffice shows no number of fdo87488's list at all, and there
  Ream moves off its page.
- **Skills, docs:** none names the old behaviour.
- **Checks:** `tests/line-drawings.test.ts`, two new groups, and one hash in `byte-gate` (the tagged file). Of 293
  documents with inline pictures none looks different tagged and untagged but for two that did before.

### The words of a cell merged down over rows of a fixed height — 2026-12-23, reamkit 1.40.0 (v1 after 7793e39)

- **Change:** a cell merged down over rows that all have a fixed height is cut at the foot of the last of them, not of the
  first. tdf118668.xlsx's headings over three rows of 11.45, 11.45 and 41.1 pt showed their first line alone, "Номер" of
  "Номер по порядку". The words had been in the PDF's text all along, out of sight. Where some of the rows may
  grow, the last of those takes what is missing; before, the merge's last row did, fixed or not (`fitMerges`,
  `src/layout/styled-layout.ts`).
- **By** §17.4.81 and §18.3.1.73: a fixed height is the row's, and the cell has all its rows. As LibreOffice draws it. For
  a Word table it is assumed and not yet printed; no Word file of the corpus has such a cell.
- **Counted** in 1787 files (654 workbooks, 1133 Word files): 21 such cells lose lines, in three workbooks:
  tdf118668.xlsx 12, 15556.xls 8, XSSFSheet.copyRows.xlsx 1. All of them hold every line in the rows they have.
- **Seen beside it:** "Расчет произвел" (A9:C9 of the same sheet) loses half a letter at its cell's edge. It is 55.66 pt wide
  in Times New Roman 8 itself and its columns are 54.75 pt, so it is not our face. A merged cell does not run on over its
  neighbours. LibreOffice's columns are a twentieth wider, and it has the whole word.
- **Not taken:** `a:spAutoFit` of an .xlsx, which says what fFitShapeToText says in an .xls (the entry below). Six boxes of
  the corpus state it, all in Calibri or Arial, whose stand-ins have the same widths: none breaks a line for its face.
- **Open:** such a cell that a page's end cuts keeps the part of its box that is on the page, and lines past that run on
  under it, as they did over rows that may grow.
- **Skills, docs:** none needed.
- **Checks:** a case in `tests/sheet-cut-lines.test.ts` that fails on the code before. Of 2283 corpus files the three
  change, on five pages, and no other.

### A drawing over a row that came out taller, and a cell of blanks — 2026-12-23, reamkit 1.40.0 (v1 after ebd3872)

- **Change, all workbooks:** a drawing that lies over a row which came out taller on the page than the sheet has it is
  drawn once, where the row it begins on stands. Such a row ended the stretch of sheet a page shows, the next one began
  a stretch that overlapped it, and what lay over both was drawn in both: 15228.xls had its note (G) twice, a strip of
  it and the whole of it lower down, and its words twice in the text. The file has one. Title rows, hidden rows and a
  page's end still part the stretches (`SheetView`, `src/layout/styled-layout.ts`).
- **Change, all workbooks:** a line of blanks alone in a cell is as tall as the cell's own font. It took the default
  11 pt, at whatever scale the sheet is printed, so a row with a cell of one blank in 5.9 pt stood 12.9 pt tall for its 7.5
  (`src/excel/print-model.ts`). tdf171828_fail_to_import_file.xlsx states rows of 12 pt: they were 13.2, are 12.00, and
  LibreOffice has 11.99.
- **Change, .xls only:** a box Excel has fitted to its words (fFitShapeToText, [MS-ODRAW] §2.3.21.15) holds them where a
  face stands in for theirs: they are set smaller by as much as the stand-in is too wide, by the rule a slide's
  `normAutofit` has here (`shrinkToFit: 'in stand-in'`). The note (E) of 15228.xls is 242.33 pt wide in Tahoma for a room
  of 242.43, and in Arimo it broke. All 24 notes keep their one line now; the entry below spoke of all when 23 did. In
  its own face such a box is left as it is. An .xlsx says the same with `a:spAutoFit`, which is not read so: not counted,
  not changed.
- **Correction:** the margins left to Excel were read from 284 boxes in 9 workbooks, as the entry below says; a comment
  in the code said 289 in 11.
- **Checks:** three cases in `tests/sheet-overlay.test.ts` and `tests/xls-shape-words.test.ts`, each failing on the code
  before. Of the 654 corpus workbooks 13 change: 15228.xls on four pages, tdf171828 on 32, six others on one or two by
  less than a line's height, five in nothing to be seen. tdf171828's first sheet takes 21 pages for 23, LibreOffice's 17;
  its recorded count goes from 36 to 34 in all. The words gone are two pages' headers and footers.
- **Skills, docs:** none needed.

### The words of an .xls shape — 2026-12-23, reamkit 1.40.0 (v1 after 224f32d)

- **Change:** the words of a shape or a text box of an .xls are set in the fonts the file names, stretch by stretch, a
  paragraph for each line, against the side and at the height it gives, turned a quarter where it says so, unwrapped
  where it says so, and within its margins. Before, they were one run of 11 pt at the top left: the 24 notes of
  15228.xls, one line each in Tahoma 8, broke in two and ran out of the yellow boxes that are drawn since the entry
  below. A font that is struck out (Font, fStrikeOut) is so in a cell too; no corpus file has one.
- **Read from** [MS-XLS] §2.4.329 TxO (sides, height, turn), §2.5.272 TxORuns and the Font records (index 4 is none,
  §2.5.129); [MS-ODRAW] §2.3.21: margins, wrapping, direction, fAutoTextMargin (`src/excel/xls/shape-words.ts`). The
  record names one side for all its lines: an .xlsx that sets each its own has lost that in Excel's .xls (probe cg1).
- **Held to** the .xlsx twins of the probes prs1, cg1, xp1 and grp3: face, size, colour, side, height and stated margins
  are theirs in all 801 bodies but for cg1's second lines. A shape that states margins has them, though the drawing
  leaves margins to Excel, as every .xls saved by Excel for Mac does.
- **Margins left to Excel (fAutoTextMargin) come from corpus files, not from a print.** Where Excel wrote such a box into
  an .xlsx it states them in numbers, on the sides the words stand against: 284 boxes, 2.16 pt across (2.88 in Arial 12)
  and 1.44, 1.8 or 2.16 down. Ream takes 2.16 and 1.44, from 12 pt on 2.88 and 1.8; what the face does to them is not
  known, and is at most 0.72 pt. 15228.xls speaks for them too: its 24 boxes were fitted to their words and are 12.7 to
  13.5 pt tall, which the usual 3.6 pt over and under a 9.7 pt line would not go into.
- **An Excel that knows DrawingML** sets the same flag on a box with the usual margins, and leaves a copy of the shape
  beside it (`metroBlob`, §2.3.4.41). Such a box has the usual 7.2 and 3.6 pt, as Excel for Mac prints it (probe mar1, 79
  boxes in six faces from 8 to 24 pt). It reads the copy and not the flags, so its print says nothing of an old file, and
  no print of one was made: a probe with the copy renamed did not open.
- **Open:** Excel's .xlsx of old boxes also says `vertOverflow="clip"` (words that do not fit are not shown) and
  `upright="1"` (they stay level in a turned shape). Neither is followed: Ream shows all the words, and turns them with
  their shape. Letter under letter (rot 1) is set level. The shadow of a note's box, and the line to its cell.
- **Skills, docs:** `scope.md`: Excel, .xls.
- **Checks:** `tests/xls-shape-words.test.ts` (new; 9 of its 11 cases fail on the code before). Of the 12 corpus .xls one
  changes, 15228.xls on nine pages, each beside LibreOffice's.

### What an .xls shape is painted with, and arcs in a freeform's path — 2026-12-23, reamkit 1.40.0 (v1 after c63e48e)

- **Change:** a shape of an .xls has the ground and the line the file gives it. Only a colour written out had been read:
  15556.xls lost the forty lines of its form, 15228.xls the yellow grounds of its text boxes. A freeform with arcs is
  drawn, in an .xls, a .ppt, a .doc and VML; cloud.docx had been a box. Under Word's readers a donut, a no-smoking sign,
  a striped arrow and an arc without a definition are drawn as Word prints them.
- **The paint** ([MS-ODRAW] §2.3.7, §2.3.8), read by one function for .doc and .xls (`readOfficeArtPaint`): the shape's
  own properties, then the drawing group's (OfficeArtDggContainer, §2.2.12), then the format's, which are a white ground
  and a black line of 0.75 pt. A set of flags is merged flag by flag. It covers colour, opacity, shades, width, dashes
  and ends. A colour may be an index into the workbook's palette (`fSchemeIndex`, §2.2.2); 64, 65, 67, 80 and 81 are the
  screen's (window text and ground, button face, the ground and text of a note). A picture or a texture is taken from the
  workbook's store. A pattern is drawn in its first colour and reported. A connector has no ground, whatever it states.
  A form control's shape is left unpainted. WordArt is set as words, as in a .doc.
- **Held to** the .xlsx Excel for Mac makes of the same .xls, or made it from. Of 821 shapes of prs1 none is painted
  otherwise (744 were), of xp1's 100 none (100 were), of shd2's 31 one by a level of colour, of cg1's 48 two (a gradient
  of three colours, `fillShadeColors`, is not read). In prs2 it is the types 24 to 31, for which Excel writes neither
  ground nor line where they hold no words; Ream draws the box the file states.
- **The path** (`src/core/ole/outline-pen.ts`, one pen for §2.2.53, §2.2.54 and VML §14.1.4): arcs of an ellipse by its box
  and two rays, either way round, led to by a line or not (escapes 3 to 6; `at`, `ar`, `wa`, `wr`); both rays the same is
  the whole ellipse. Quarters by turns along either axis (7, 8; `qx`, `qy`). Quadratic curves, whose end is the next
  line's (9; `qb`). A stretch without fill or line (0x0a, 0x0b; `nf`, `ns`). After an end another path is painted over the
  first. The space is 0 to 21600 either way unless stated (§2.3.6.1 to .4); it had been taken from the vertices. Cg1's 48
  shapes are all there, ten were missing, and 17 of the first 20 lie on Excel's print; the other three are what the .xls
  itself lost.
- **Measured in Word** (probe spt2, 40 cases: 38 as Word prints them, before 28; the other two are callout lines whose
  slant is written in another order):
  - 23 and 57 named by number only are as thick along as across: the stated share of the harmonic mean of the box's two
    sides. 93's stripes go by the shorter side. These are the presets `donut`, `noSmoking` and `stripedRightArrow` with
    other numbers. A type the document defines with a path is stretched, as in Excel. A .doc states no path, so it takes
    Word's.
  - 19 without a path is a quarter from the top to the right in the stated space. Its adjust values are ignored.
  - `v:roundrect` with `10923f`, `2637f`, `.5`, `25%` and none, and mso-spt180.docx's callout, are as Ream drew them.
- **Corrected:** a freeform whose path cannot be read was to be reported since the entry "Where the drawings of an .xls
  stand", and never was: its vertices were asked for as a simple property.
- **Open:** an ellipse by its angles (escapes 1 and 2; `ae`, `al`), `v:formulas`, `pGuides`, `fillShadeColors`, vertices
  without `pSegmentInfo` (`shapePath`). The two colours of a pattern. An open note's line to its cell, which LibreOffice
  draws on 15228.xls. PowerPoint was not asked about 23, 57 and 93.
- **Skills, docs:** `scope.md`: Excel, .xls.
- **Checks:** `tests/outline-paths.test.ts` and `tests/xls-shape-paint.test.ts` (new); 25 cases of these and of
  `tests/legacy-shapes.test.ts` fail on the code before. Of 1133 Word files two change, of the 12 .xls two, of the 12 .ppt
  none: cloud.docx, tdf104115.docx (its arc), 15556.xls on both pages, 15228.xls on ten.

### A number is counted in the digit of its own font — 2026-12-23, reamkit 1.40.0 (v1 after b7b875d)

- **Change:** how much of a General number a cell shows, and whether a number under another format shows as `#`, goes by
  the digit of the cell's own font. Before, it went by the workbook's font at the cell's size: -109.66796875 in Arial 10
  kept two digits too many in FormulaEvalTestData_Copy.xlsx and lost its sign, so that 100 and -109.668 read as
  "100109.66797".
- **Change:** General under a number of its own (LibreOffice writes `numFmtId="164"` with the code `General`; 69 corpus
  workbooks) and with a language (`[$-409]General`) is General, narrowed to its cell like any other. Before, it was
  drawn whole and cut, or since the entry below shown as `#`: tdf171828_fail_to_import_file.xlsx has 12.9836066 again.
- **Change:** a number its column holds by that count, but which the face that draws it makes wider, is set narrower
  (`CellProperties.wholeNumber`). Before, its first digit was cut: a date read "2/30/1899" for 12/30/1899 (61652.xlsx), and
  "8.06.2020" for 08.06.2020 (64508.xlsx).
- **Measured** in Excel for Mac's own print (probe gen1: 15 fonts, 13 widths of column, 7 numbers): the digit of the
  cell's font is counted in whole pixels, rounded. A pixel is a point there: Calibri 8, Arial 8 and Tahoma 8 count 4,
  Times New Roman 10 counts 5, Calibri 11 (bold too), Arial 10 (bold too) and 11, Times New Roman 12, Courier New 10 and
  Verdana 10 count 6, Calibri 14 counts 7, Arial 14 counts 8, Calibri 20 counts 10. A custom General and one with a
  language gave the same digits as the built-in one in all 195 cells.
- **Assumed:** Ream counts in the pixels of Excel for Windows, 96 to the inch, as it does for the columns (7 for
  Calibri 11 and Arial 10, 8 for Arial 11), rounded in the same way; Excel for Windows was not asked. A face whose digit
  Ream does not know counts its size's share of seven pixels. A turned number still goes by the width it is drawn.
- **Corpus** (654 workbooks): 20 print differently, 19 .xlsx and one .xls (15228.xls); no page count changes. The numbers
  shared with LibreOffice's print go up in 6 of them (FormulaEvalTestData_Copy.xlsx 2038 to 2070 of 2410). They go down in
  bug66675.xlsx by two, where LibreOffice shows one digit more, and in clone_sheet.xlsx, whose numbers now read "1.6667" and
  "18.333" as in LibreOffice but stand so close to those before them that the text of the page joins them.
- **Open:** Excel shows a number under its own format as `#` as soon as it does not fit; Ream lets it run a tenth over
  first, and now sets it narrower.
- **Skills, docs:** none; no guide says how a number is fitted.
- **Checks:** `tests/sheet-number-width.test.ts` (new).

### The rule over a merged cell in a sheet, and the formats of whole rows and columns in a written .xlsx — 2026-12-23, reamkit 1.40.0 (v1 after b7b875d)

- **Change:** over a merged cell of a sheet each column has the rule the cell above it states, no more. Before, the
  heaviest of them was drawn over the whole merge: 45540_form_Header.xlsx and _Footer.xlsx underlined "Description of
  your company and its activities:", whose cell has no rule, and ran the blank for "Parent Company" on under "Origin of
  Parent Company". A Word table did this already (`topSegmentsOf`, measured in Word).
- **Change:** the `.xlsx` writer writes a row's own format (`s` and `customFormat`, §18.3.1.73) and a column's (`style`,
  §18.3.1.13). They were left out without a word, and an empty cell that had its fill or its rules from its row or its
  column lost them in the copy.
- **Measured** in Excel for Mac's print of a copy written by Ream (run1w): a `<col>` that states a format and no width is
  printed as no column at all. So a width always goes with it, the sheet's usual one where the file gives none.
- **Corpus** (654 workbooks): 5 print differently, all .xlsx (45540_form_Header, 45540_form_Footer, tdf118668, tdf134769,
  49156), on one page each but tdf118668's two, and each now rules where LibreOffice does. No page count changes.
- **Open:** the sides and the foot of a merged cell are its first cell's (style-alternate-content.xlsx). The copy with
  the usual width stated was not printed in Excel again.
- **Skills, docs:** `scope.md`: what the xlsx round-trip keeps.
- **Checks:** `tests/sheet-running-text.test.ts` (the rule over a merged cell), `tests/xlsx-writer.test.ts` (whole columns
  and rows).

### Text over the empty cells beside it, and the empty cells of an .xls — 2026-12-23, reamkit 1.40.0 (v1 after f27e385)

- **Change:** a text wider than its cell runs on over any empty neighbour, as in Excel, whatever that one is filled or
  ruled with; before, a neighbour with a fill or a rule cut it, and where it did run on the cells were joined and lost
  the borders they had. An .xls's cells that hold nothing but a format (Blank, [MS-XLS] §2.4.20, and MulBlank,
  §2.4.174), a row's own format (Row, §2.4.221, fGhostDirty) and a column's (ColInfo, §2.4.53, ixfe) are read: without
  them a form of empty ruled cells had no frame at all.
- **Measured** in Excel for Mac's own print of two workbooks of ours (run1, run2; Calibri 11):
  - The text goes over every cell that holds nothing, left-aligned to the right, right-aligned to the left, centred to
    both sides about its own cell; the neighbour's fill lies under the words. It stops at the first cell that holds
    something, an empty string, a blank or a formula that gives "" included, and at a merge, even an empty one.
  - Every upright rule the words cross is left out, the cell's own and the neighbour's, thin, thick and double alike.
    The rules over and under them stay, and so does a rule past the end of the words and the one the text is stopped at.
  - Wrapped, justified and distributed text stays in its cell, the last two in lines whatever wrapText says. A number
    never runs on: too wide, it shows as `#`.
  - `centerContinuous` (§18.18.40) centres a text or a number across its own cell and the empty ones after it that say
    the same, up to a cell that says otherwise, holds something or is merged; it wraps in the whole of them, no rule
    stands between them, and wider still it runs out on both sides.
  - An empty cell makes the print longer or wider when it has a fill (a white one too) or a border, not for a number
    format, a font or an alignment; a row's or column's format past the data never does. Ours agreed already: 19 pages
    of 19 in run1.
- **How:** `CellProperties.textRoom` and `textAcross` say how far the one line may stand out over cells that stay cells
  of their own; the layout cuts the line there and drops the rules it crosses by the line's measured ends. HTML goes by
  an estimate of the width. The flow a `.docx` is written from keeps the older joined cells
  (`ProjectSheetOptions.textRooms`), now also over a neighbour whose rules differ only by the print scale.
- **Corpus** (654 workbooks): 136 .xlsx and 9 of the 12 .xls print differently, on 220 pages that show it.
  15228.xls has 41 pages for 39 (its white cells past the data, as in Excel; LibreOffice has 44, with a wider default
  column and the notes at the end), FillWithoutColor.xlsx 12 for 11, as LibreOffice. Markdown is the same byte for byte
  for all twelve .xls; the .xlsx written from one holds every empty cell with its format
- **Assumed:** a selection reaches past the last filled column of the sheet as far as its cells do; in a sheet that
  reads from the right it goes to the left. A sparkline in a cell stops the text.
- **Open:** `fill` alignment repeats the text over its cell and the empty `fill` cells after it; ours shows it
  once. A diagonal rule of an empty neighbour is drawn over the words in Excel, not in ours. A General number was
  counted in the workbook's default font and not in the cell's, and the `.xlsx` writer left out a row's and a column's
  own format: both done since, see the entries above.

### Where the drawings of an .xls stand — 2026-12-23, reamkit 1.39.0 (v1 after 15cb22a)

- **Change:** the drawings of an .xls stand where Excel puts them, and none goes missing without a word. Before, a drawing
  stood up to three quarters of a row too high, sheets with a default row height or column width of their own were laid
  out with ours, a turned or mirrored shape lay as if it were neither, a freeform was not drawn at all, and on a sheet
  with charts or long drawings the shapes after a certain place were lost: probe grp2 kept 8 of its 11 drawings, xp1
  16 of 25 on each sheet.
- **The rules** ([MS-XLS]): an anchor counts a column in 1024ths of its width and a row in 256ths of its height
  (§2.5.193). The sheet's own default is DefaultRowHeight (§2.4.87) and DefColWidth (§2.4.89) or DxGCol (§2.4.98). The
  drawing is cut at every shape with an object or words of its own (§2.1.7.20.6), and once it is long it goes on in
  CONTINUE records, after an Obj, a chart or a TxO as well: those begin with an OfficeArt record, an object's or a text's
  own do not. A text object's words may take several CONTINUEs (§2.4.329). Turning, mirroring and groups follow the
  rules a .ppt has (`src/core/ole/art-place.ts`, shared by both).
- **Measured** with Excel for Mac on our own workbooks (xp1, grp2, grp3, cg1, shd2, prs1), each saved as .xls: the place
  of every drawing in the .xls, read by Ream, against the place in the .xlsx it was saved from. All 100 of xp1 and all 11
  of grp2 are found, in the same order, turned and mirrored the same way; all but 8 stand within half a point, and those
  8 belong to a turned group, up to 2.2 pt off, because they were turned on Excel for Mac's wider columns. grp3 agrees
  with Excel's own .xlsx copy in number, order and turn. Three of these sheets are kept in `tests/fixtures/xls`.
- **Excel for Mac counts a digit of Calibri 11 as 6 pt**, Excel for Windows and Ream as 7 px (5.25 pt): a drawing goes with
  its cells, so on a Mac it stands farther right than in ours.
- **A stated default row height is taken as it stands.** Excel for Mac writes 16 pt for a sheet that states none and lays
  it out with 15 on opening it again; the drawings were counted with the 16, and so are Ream's.
- **Its print is no reference for rows:** it sets the rows of such a sheet 14 pt high for shapes without words only.
- **Reported, by sheet:** a drawing that breaks off, a picture whose image cannot be read, a chart without a series (what
  is drawn inside a chart is drawn since 2026-12-24), and a form control without words, as dropped; a cropped picture (shown whole), a control with
  words (drawn as its words), a drawing without a place, as degraded. A freeform whose path cannot be read is not drawn.
- **Open:** shapes that are not to be printed (a picture's crop is read since, see above). The
  ground, the line and arcs in a path are done: see the entry on what an .xls shape is painted with.
- **Skills, docs:** `scope.md`: Excel, .xls.
- **Checks:** `tests/xls-drawing-places.test.ts` (new). Of the 12 .xls of the corpus seven change, of the 12 .ppt none.
  12843-1.xls goes from 75 pages to 79 (LibreOffice 78), 12843-2.xls from 11 to 15 (LibreOffice 16): their rows are as
  high as they state. In 15556.xls the pictures stand in the size and place LibreOffice gives them; 15228.xls,
  12561-1.xls, 12561-2.xls and 15375.xls change by the height of their rows.

### Drawings in a line — 2026-12-23, reamkit 1.39.0 (v1 after 81e6ae3)

- **Change:** a shape, a group or a chart inserted in line with the text (`wp:inline`, §20.4.2.8, and a VML shape that
  says no position) is one character of its line, as a picture is. It stood above the line as a block of its own, so
  tdf123435.docx had two groups with a tab between them one under the other. `line-drawings.ts` makes the character,
  `placeInLine` its box, `computeLine` its line.
- **Measured** in Word for Mac, modes 14 and 15 (probes ila and ilb: 58 layouts, each with a picture, a shape and a
  group). The three are set alike:
  - The foot stands on the baseline. Tab stops, wrapping, alignment, justification, line spacing, `w:bidi` and the
    page's foot treat it as a letter of its width; `distT` and the rest, and its outline, take nothing. One wider than
    the column hangs past it, one taller than the page stands at its top.
  - `wp:effectExtent` is kept clear all round, beside words and alone. Turned from 45 degrees up to 135, or by half a
    turn more, a picture or a shape takes its turned box, a group keeps the box it states.
  - `w:position` lifts it off the baseline and the line grows by as much; lowered, it hangs under the baseline, by no
    more than its own height.
  - A line of nothing but drawings is no lower than the line of the paragraph's mark up to mode 14 (of a tab in it, if
    it has one), the drawings at its foot. From mode 15 on any line with a drawing is no lower than a line of the
    drawing's own run.
- **Alone in its paragraph** a drawing keeps to the same rules. It had been as low as it is.
- **LibreOffice** (measured on the same probes and on a third, ilc), under `'libreoffice'`:
  - The least line is that of the words before the drawing in its paragraph, else of the paragraph's style, the
    drawing at its head; up to mode 14 a line the paragraph wraps after has none.
  - `w:position` is not read for a drawing, nor `wp:effectExtent` for a chart, nor for a picture that is not turned
    and throws no shadow (`a:outerShdw`; a glow does not count).
  - On a document grid (§17.6.5) a line with a drawing stands at the head of its rows, where one of text is centred.
- **Measured in Word later** (probe ild, 60 cases, modes 14 and 15; what ilc asked, which had hung it): a low drawing
  alone on a line the paragraph wraps after has its own height up to mode 14, and a line of drawings that ends at a
  `w:br` is no lower than the break's line. A shadow or a glow takes the room its `wp:effectExtent` states, as anything
  else does. Ream agrees in all but three, where Word paints a glow round the drawing. For the document grid see
  "Lines on a document grid".
- **Not measured in Word:** charts, taken to be set as shapes are.
- **Also mended:** the drawings in a line of a text box are painted over the box's fill, also in an SVG.
- **A `.doc`'s** inline picture alone, or beside words, keeps its run's size and `sprmCHpsPos`. An inline shape beside
  words still stands under them.
- **Written .docx:** the drawing goes back into its line, with its run's properties and its `wp:effectExtent`.
- **Not done:** HTML and Markdown set an inline shape above its paragraph. LibreOffice's box round a group with a
  turned member.
- **Counted:** of the 1156 corpus files 53 change under `'word'` and `'ream'`, 59 under `'libreoffice'`, 67 in all; no page
  count changes. Scored against LibreOffice's pages 32 and 44 of them come nearer (tdf118701, tdf103001, chartex and
  strict most), 12 and 6 move off. Those: drawing.docx (a gap of 371 pt there, 338 before, 368 now, which an older drift
  carries over the foot of page 8), n705956-1 (a picture wider than its box, which Word does not shrink and LibreOffice
  stretches to the box), 128197_compat14, n783638, issue_51265_2, charts in chart-prop and chart-in-footer (LibreOffice
  does not read their reach) and five by under 1 per mille of their ink. No `.doc` changes.
- **Skills, docs:** `scope.md`, graphics.
- **Checks:** `tests/line-drawings.test.ts` (new), and tests in `docx-writer`, `doc-reader` and `smartart-docx`. Five
  test files had the old placement written down (docx-writer, cell-drawings, continuous-sections, keep-together,
  shape) and now have Word's. Against Word's prints 173 of the 180 pages of ila and 160 of the 168 of ilb agree;
  what is left is how Word cuts a turned picture into strips for the PDF (8 pages), a group whose words we give a box
  of their own (2), the space after a drawing wider than the column, which Word sets on the next line up to mode 14
  (3), and a picture lowered right out of a line of an exact height, which Word leaves out (2).

### Shape types of .ppt, .doc, .xls and VML, with their adjust values — 2026-12-23, reamkit 1.39.0 (v1 after d1dc53b)

- **Change:** a legacy shape ([MS-ODRAW] §2.4.24 MSOSPT; VML `o:spt`) is drawn by its type and the values it is
  adjusted to (`adjustValue` … §2.3.6.10 on; VML `adj`). They were read for the trapezoid, the arc and the connectors
  only, and everything else stood with the defaults of the DrawingML preset, which are often not those of the old type:
  a tall brace was nearly square at its corners, a callout's tip pointed elsewhere.
- **Measured** in Excel for Mac, which rewrites each old type as today's shape: an .xls of our own (probe prs2) with
  157 types at their defaults and 92 cases with moved values, each in two sizes, saved by Excel as .xlsx. Of the 498 shapes
  Ream has 492 outlines and 490 text areas within 0.15 pt. The other way round, today's presets saved as .xls (prs1),
  gives the same rules. 338 lines of what Excel wrote are kept in `tests/fixtures/excel-shape-types.ts`.
- **Printed in Word** (probe spt1, 80 VML shapes that name their type by number only, at the defaults and moved):
  the same outlines but for the ones named below. A line, an arc, a brace or a bracket is not filled there, though
  the shape names a colour. The probe's 20 DrawingML presets agree with Ream's as well.
- **The rules** (`src/core/ole/legacy-shapes.ts`): values count in 21600ths of the box, along the side they lie on;
  the presets count from the shorter side, or from the middle. So most types are a preset with other numbers
  (`PRESET_RULES`), and 15 are none and have an outline of their own (`OUTLINE_RULES`): 8, 23, 57, 74, 76, 83, 89, 90,
  91, 93, 95, 99, 100, 101 and 182. An outline of its own goes into a .docx as a custom geometry.
- **VML:** the number is read from the shape's type, from its own `o:spt`, or out of `type="#_x0000_tN"` where the
  document defines no such type; a shape of that kind had been a box. Values come from the shape, then from its type,
  then from the type's defaults. `v:roundrect` takes its `arcsize`, a fifth when it states none.
- **.xls:** shapes are drawn by the same table; they had been a line, an ellipse or a box. A freeform's own path is
  read too, and a shape is filled where it or its type says so.
- **On purpose neither:** Excel for Mac mixes 65536ths and 60000ths of a degree in the text area of a block arc
  (type 95), which sets the words of an arch standing on its feet 14 % of the box too low; Ream takes the same formula
  with degrees all through. It drops the values of an arc (type 19); Ream draws the piece the file states. A heart
  (type 74) is up to 0.56 pt off.
- **Word is not Excel here:** a donut (23), a no-smoking sign (57) and a striped arrow (93) are as thick across as
  along in Word, as today's presets are, where Excel keeps the old shapes, thicker along the longer side. Ream follows
  Word in a .doc and in VML that names the type by number only, Excel elsewhere: see the entry on an .xls shape's paint.
- **Corrected:** the entry below spoke of 186 names; ST_ShapeType has 187. `upArrow` was missing from both references.
  Ream draws it, as `downArrow` upside down. A gradient with no direction (tdf104788.pptx) runs from left to right in
  Excel's print (probe shd1), as in Ream.
- **Open:** the paths and formulas a VML type or a freeform brings with it (`v:formulas`, `pGuides`) are not
  evaluated: the number decides. What was open here for an .xls is done:
  see the entry on where its drawings stand.
  PowerPoint was not asked.
- **Skills, docs:** `scope.md`: Word, .doc, .xls, .ppt, graphics.
- **Checks:** `tests/legacy-shapes.test.ts` (new); four older tests now look at the drawn outline. Of 1133 Word files
  four change, of the 12 .ppt four on 21 pages, of the 12 .xls none. Worst before: 119877.ppt (the tip of its callout
  stood in the middle instead of at the corner, slides 1 to 3), 41246-2.ppt slides 2, 11, 14 and 15,
  42474-2.ppt slides 4, 8, 12, 13, 14, 16, 29 and 44 (braces), 23884_defense.ppt slides 1, 4 and 30, n779627b.docx
  (corners four times too round), vml-adjustments.docx, fdo76016.docx, tdf104115.docx. All eight pass veraPDF as
  PDF/A-1b and PDF/A-2b.

### Preset shapes — 2026-12-23, reamkit 1.39.0 (v1 after acbe601)

- **Change:** all 187 names of ST_ShapeType (§20.1.10.55) are drawn. Ream knew 85; the others, a sun, a funnel, a
  heart, most flowchart symbols, all curved and bent arrows, came out as a box with nothing reported. Of the 85, 16
  agreed with the reference below at every size and adjustment. Wrong with the adjustments left out: circular arrows,
  gears, braces and brackets, `snipRoundRect`, `can`, the punched tape, disk, drum and tape of the flowchart,
  `actionButtonBlank`, `blockArc` (upside down, its two angles changed about), `wedgeRoundRectCallout` (its tail was a
  second outline in the box), notched, striped and bent-up arrows; `frame` read the wrong adjustment. Wrong with
  others: `chevron`, `homePlate`, `pie`, stars of 5, 6, 7 and 10 points, `hexagon`, `halfFrame`, `teardrop`, `donut`,
  `corner`.
- **Measured** in Excel for Mac (probe prs1: every preset at its defaults and with its adjustments moved up and down,
  upright and lying, 744 shapes with a letter in the corner of the text area). Ream has 735 of the 744 outlines and
  733 of the letters. What is left: five shapes whose text area is narrower than the letter, `line` and `lineInv`
  (counted for a fill nobody sees) and 0.6 pt in one callout. Of the prints 308 lines are kept in
  `tests/fixtures/excel-presets.ts`.
- **Compared** with cshapes.pptx of LibreOffice's tests, whose 186 shapes state the same outlines as formulas: at
  four sizes and with moved adjustments 171 agree throughout, and Excel's print agrees with that file in 741 of 744.
  The file served to compare with only; no formula of it is in the repository. The standard's own list of
  definitions was not used either.
- **Where Excel goes another way than that file, Ream follows Excel:** the text of a `pie` stands in the rectangle
  inside its ellipse; a wedge callout whose tip lies inside the shape has it pushed out, straight to the nearer side,
  or along the ray onto the ellipse.
- **On purpose neither:** at the ends of the scale, a `donut`, `blockArc` or `noSmoking` with no hole left, a circular
  arrow of no thickness and a callout with a corner of over a sixth of its side are drawn without the file's
  back-and-forth lines.
- **A name that is none of them** is drawn as its box and reported as degraded (`shapes`), so `strict` stops at it.
  It is written into a .docx as `rect`: Word refuses a file with a name it does not know. No file of the corpus has one.
- **.ppt, .doc and VML** draw a shape type as the preset of its number: the VML reader (`o:spt`) knew eight of them,
  and now has the binary formats' table, the action buttons with it. An arc (type 19, [MS-ODRAW] §2.4.24) is the piece
  of its circle between its two angles, scaled so that the piece fills the box: 37625.ppt's rings and the waves of
  23884_defense.ppt, slide 4, were boxes.
- **In the code** `drawnPreset` looks a name up in the tables of `preset-*.ts`, each written with the pen of
  `preset-pen.ts`; `presetPaths`, `presetTextRect` and the connectors ask it first.
- **Open:** connection sites; PowerPoint was not asked. The adjustments of legacy shapes: see the entry above.
- **Skills, docs:** `scope.md`, graphics.
- **Checks:** `tests/preset-shapes.test.ts` (new) and tests in `shape`, `preset-geometry` and `ppt-reader`. Of 496
  corpus decks 29 change to the eye, of 1133 Word files four, of 654 workbooks two; 40 more files in their bytes only.
  Worst before: tdf150789, tdf44223, tdf114848 slide 3, 23884_defense.ppt slides 1, 3, 4, 8 and 9, 41246-2.ppt slide 2
  (an arrow drawn as a box hid four words), customGeo slides 6, 15 and 36. All 75 pass veraPDF as PDF/A-1b and
  PDF/A-2b.

### A table beside a drawing — 2026-12-23, reamkit 1.39.0 (v1 after 7a996e5)

- **Change:** a table stands in the room beside the drawings, frames, floating tables and drop caps of its page, or
  goes below them, as Word has it: in the text, in a cell and under what a header or a footer holds. It had gone
  below them, or run across one. `RoomFlow.tableSpot` and `RoomFlow.goesOnAt` hold the rules, `TablePlacing` what a
  table wants of a room.
- **Measured in Word** (Word for Mac, our probes cwk, cwl, cwm, cwn, cwp and cwq, 156 cases in modes 14 and 15, and
  cwo, cwr and cws, 54 more in mode 14):
  - **In mode 15 the table goes as a whole.** It takes the first room as wide as it is, from the right for one set at
    the right or running from right to left, and lines up in that room. Half its outer rules count in its width: 318
    pt do not go into 318, 317 do. With no such room it goes below the first drawing to end and asks again.
    Where the page has no room for its first row under the drawing, its rows stand over it and the one that meets it
    goes on to the next page. There it keeps its place across and goes below what it meets.
  - **Up to mode 14 it goes row by row.** A row that touches a drawing takes the room a line of text would begin in,
    or goes below, though the other side be wide enough. It stands as far into that room as the table stood in
    its first, and the margins of its outer cells hang out. The rows after it stay there until one goes
    below a drawing or on to the next page, where the table has its own place again. Of a drawing with a tight
    wrap a row's top alone is asked.
  - A row pushed down, up to mode 14, goes into a gap only as tall as the way it came: one that came 21 pt goes into
    22 pt and not into 20, though it is 13 tall.
  - Up to mode 14 a table of an automatic width that begins beside a drawing is narrowed to the room. One with a
    stated width, a percentage or fixed columns is not. One that stands at the right as it runs from right to left
    goes below any drawing.
  - Where its rows part, the upper part closes with the table's bottom rule and the lower opens with its top, as on
    two pages.
- **LibreOffice** (its own prints of the same probes) leaves a table where it is unless it would touch a drawing, and
  then sets the whole of it below. Only beside a floating table does it move across. It lets a table run under a drop
  cap, and under a drawing with text at one side only. The profile 'libreoffice' follows it.
- **Inferred, not measured:** beside two tight wraps the room is taken by the row's top; in mode 15 the gap rule is
  not applied, and a table that began in a room keeps to it below a drawing on a later page.
- **Counted:** Word agrees on all 156 cases of mode 15 and on 206 of 210 of mode 14. Of 1,156 corpus files two change,
  a page or two each. checkboxes.docx has its table beside a frame it had run across; LibreOffice draws that frame wider
  and has the table under it. tdf104394_lostTextbox.docx has its table on page 2, where LibreOffice has it on page 1:
  the table's paragraphs belong to a frame (`w:framePr`), read since 1.40.0 (see "Tables in text frames").
- **Checks:** `tests/tables-beside-drawings.test.ts`, 27 cases; of 48 breaks of the rule 45 fail one. One of the others
  changes nothing, and two are of what is inferred.
- **Not done, on purpose:** in the four cases left (cwm 20 and 21, cwq 15 and 16) a narrowed table runs on to the next
  page. Word keeps its place there and sets its rows at the full width, so their text runs off the paper; here they
  stay narrow. LibreOffice sets a table longer than the page over the drawing with as many rows as would stand under
  it, and one more, and goes on on the next page (cwk 19, cwm 10); here it goes below.
- **Not done:** a table whose paragraphs are in a frame.

### Text at one side of a drawing — 2026-12-23, reamkit 1.39.0 (v1 after 7a996e5)

- **Change:** a square, tight or through wrap that names a side (`wp:wrap* @wrapText` of `left` or `right`) has
  its text there alone. It had stood at the wider side, whatever was named. A room of exactly 18 pt is a room.
- **Measured in Word** (Word for Mac, our probe cwn 10–15, modes 14 and 15) **and in LibreOffice:** the text stays at
  the side named, in a room of 40 pt and of 18 as well. With no room there it goes below in mode 15 and in
  LibreOffice; up to mode 14 Word sets it at the other side. `largest` is the wider side.
- **Inferred, not measured:** between two drawings the room is closed where either keeps its text from it.
- **Counted:** one of the 1,156 corpus files names a side, 60316.docx.
- **Checks:** `tests/wrap-one-side.test.ts`, five cases.

### Text round what a header or a footer holds — 2026-12-23, reamkit 1.39.0 (v1 after 7a996e5)

- **Change:** the text of a page goes round the drawings, the frames and the floating tables of its header
  and its footer, or below them, wherever on the page they stand. It had run under them or over them. The
  header's own text goes round them by the compatibility mode.
- **Measured in Word** (Word for Mac, our probes cwh, cwi and cwj, 48 cases in modes 14 and 15):
  - The page's text goes round them in either mode, one behind the text too, on each page that shows them,
    and round a drawing of its own beside them.
  - The header's and the footer's text goes round them from mode 15 on, by the rules of the body's, and such a
    drawing stands where it says, past the paper too. Up to mode 14 the text runs on under them all, one
    wrapped top and bottom as well, and a drawing in front hides it. Such a drawing is held on the paper.
    Round one in a cell of its table the cell's text goes in either.
  - A header is as tall as its text reaches, and so is a footer, which rises by it.
  - A table of the page goes beside one or below it, by the rules of the entry above.
- **LibreOffice** (its own prints of the same probes) takes the header's text round frames and floating tables
  alone, and that from mode 15 on. It prints the words over the drawings, and holds a drawing on the paper in
  any mode. The page's text goes round them all. The profile 'libreoffice' follows it.
- **A paragraph that goes on to another page or column** is broken anew there, round what that one shows. It
  kept the lines the page before had given it: special_styles.docx broke "line number" in two for a frame it
  had left behind, and its three pages are LibreOffice's now.
- **Inferred, not measured:** what leaves a page no line an inch wide is passed over, and so is what stands
  wholly outside the text area. Word was not asked: a page that never ends could hold it up.
- **Counted:** Word agrees on 24 of 24, 14 of 14 and 10 of 10 pages of the three probes in both modes. Of 1,156
  corpus files three change to the eye, each on one page or two and each towards LibreOffice's:
  special_styles.docx, floattable-anchorpos.docx and tdf124600b.docx.
- **Checks:** `tests/wrap-in-bands.test.ts`, 22 cases; of 40 breaks of the rule 39 fail one, and the last is a
  call that changes nothing where the page is already the section's.
- **Not done** then: two drawings of a header that may not overlap (tdf124600b.docx, `allowOverlap="0"`) did. They no
  longer do, see "Drawings and floating tables that may not overlap".

### A table in a header takes its table style — 2026-12-23, reamkit 1.39.0 (v1 after 7a996e5)

- **Change:** a table in a header or a footer takes the table style it names, or the document's default one, as
  one in the body does. It took none: its rules, its shading and its cell margins were missing.
- **Measured in Word:** probes cwh 17, cwj 2 and 6. With no such style in the document its cells have no margin.
- **Counted:** 20 corpus files have a table in a header or a footer and 6 of them name a style. Two change to the
  eye, FDO76312.docx and tdf105688.docx, whose blue bar is as tall as LibreOffice's now.
- **Checks:** a case in `tests/table-default-cell-margins.test.ts`.

### Text round a drawing in a table's cell — 2026-12-23, reamkit 1.39.0 (v1 after 7a996e5)

- **Change:** the text of a Word table's cell goes round a drawing anchored in it (`wp:wrapSquare`,
  `wrapTight`, `wrapThrough`), and below one wrapped top and bottom, by the rules of the body's: both
  sides of one baseline, a word too wide for its room, earlier lines a drawing reaches up to. The
  words had stood under it. `RoomFlow` holds those rules for the page, the cell and the band alike.
- **Measured in Word** (Word for Mac, our probes cwc, cwd and cwe, 85 cases in modes 14 and 15):
  - Such a drawing is held in its cell: between the cell's edges, over its margins too, and under the
    top of its content. One wider than the cell begins at its left edge. One the text runs over
    (`wrapNone`) stands where it says.
  - For its anchor `page` is the whole cell across, `margin` and `column` its content; all of them
    begin at the content's top. We had the content for `page` too, 5.4 pt off.
  - The row is as tall as the drawing, with its stand-off below from mode 15 on. The two are aligned in
    the cell together. A row of an exact height cuts the text, and the drawing stands whole over the
    next row. No text of that row, or after the table, goes round it.
  - A table in the cell stands beside a drawing or below it, by the rules of "A table beside a drawing".
  - A row over two pages takes the drawing with its paragraph.
  - From mode 15 on `layoutInCell="0"` changes nothing. Up to mode 14 the drawing stands by the page.
- **LibreOffice** (its own prints of the same probes) has the same but for three: the stand-off below
  is not of the row in any mode, a cell with such a drawing is not aligned but hangs from its top, and a
  table in the cell goes below. The profile 'libreoffice' follows it.
- **A drawing in a cell of a table in a header, a footer, a note or a text box** is drawn: it was on no
  page. tdf105688.docx has its logo again, which LibreOffice paints under the cell's colour.
- **Counted:** Word agrees on 89 of 94 pages of mode 14 and on 93 of 94 of mode 15 (it was 2 of 32 in cwc),
  LibreOffice in all but the cases below. Of 1,156 corpus files seven change, a page each. In
  bnc891663.docx the row holds its signature, as LibreOffice has it.
- **Checks:** `tests/wrap-in-cells.test.ts`, 22 cases; of 34 breaks of the rule 33 fail one, and the last
  is a reset that changes nothing.
- **Not done:** a drawing the page has no room for breaks the row before its paragraph, as in Word's
  mode 15; up to mode 14, and in LibreOffice, it stands on the page's foot and the lines above go round
  it (cwe 4). The rest of a paragraph a page break cuts beside a drawing keeps its narrow lines (cwe 2).
  Up to mode 14 the text of the row that a drawing with `layoutInCell="0"` meets does not go below it
  (cwd 28). Turned and stacked cells go round none.

### Custom geometry by formulas, in several paths — 2026-12-23, reamkit 1.39.0 (v1 after 4a42c95)

- **Change:** an `a:custGeom` (§20.1.9.8) is drawn as its file states it: by guides and adjust values (`a:gd`,
  §20.1.9.11), in every `a:path` (§20.1.9.15) it has, each with its own size, shade of the fill and line, and with
  its text in `a:rect` (§20.1.9.22). Ream read the first path only, took a guide's name for nought, and drew the
  box where a path stated no size: every outline of cshapes.pptx, 186 shapes, came out as a square or a tangle.
- **Measured** in Word and Excel for Mac (probes cg1, 41 geometries, and cg2, 52 shapes; the two prints agree in
  every outline). Ream's outlines agree with Word's in 45 of the 47 of cg1, 29 before.
- **Formulas** (§20.1.10.27) are worked out in the shape's own EMU with their fractions, whatever size the path
  states. `at2` and the angles count in 60000ths of a degree.
- **Size:** a path with no `w` or no `h`, or a nought, counts that way in the shape's EMU, each way by itself.
- **Arcs** (§20.1.9.4): `stAng` and `swAng` are what the eye sees from the middle of the ellipse, in the path's own
  units, not its parameter; Ream took them for the parameter, which is the same on a circle and at the quarters.
  300 by 100 from 45° by 90° ends 190 from where it starts, not 424. A sweep past a whole turn ends after one; an
  ellipse of no width is run through in a line; a path that does not begin with a move is not drawn.
- **Painting:** each path is filled by itself, one over the other, and then each is ruled, see-through ones too.
  Within one path the even-odd rule holds: a square in a square is a hole whichever way it runs. The five shades of
  the fill are the presets', on a gradient's colours too. A gradient lies over the paths that are filled, those
  with `fill="none"` left out.
- **VML** (§14.1.2.19 `path`), measured by the same probe: even-odd as well, and an `e` ends a path, what follows it
  being painted over it. A freeform of a .ppt or a .doc is filled even-odd by that; not measured there.
- **On purpose not as Office:** a text rectangle with no room is not followed. Word prints no words at all in one of
  0 0 0 0, in one inside out and in one of a thousand by six hundred EMU, and Excel piles them up at a point; Ream
  keeps the shape's box. A path that goes on after its close without a move is drawn; Office draws nothing of it.
- **Written back:** a .docx gets the formulas, paths and rectangle as they were read. A path in numbers was written
  with a text rectangle in the path's units, in which Word prints no words: it states the whole box now.
- **In the code** `src/core/drawingml/shape-formulas.ts` works a geometry out at a size, and `paintedParts` takes a
  shape apart into the plain ones it is painted as, so that the PDF, SVG, HTML and PDF/A-1's dots share one rule. A
  cube with a gradient has its faces shaded by it.
- **Open:** handles and connection sites are not kept in a written .docx; a VML path with arcs or formulas falls back to its
  shape type; the outlines of a PDF are filled nonzero, and Word fills them even-odd once they are in a .docx.
- **Skills, docs:** `scope.md`, graphics.
- **Checks:** `tests/custom-geometry.test.ts` (new, eighteen tests) with the prints' numbers. Of 496 corpus decks
  eight change to the eye (cshapes; tdf135843_export, whose page was blank; customGeo slide 6; tdf137675,
  a wave that was filled; tdf169088; tdf114848 slide 6, a can's lid; ArtisticEffectSample; tdf165261), of 1133 Word
  files three (tdf123435, tdf134902, groupshape-fontname), of 654 workbooks none; the other 48 only in their bytes.
  All 60 pass veraPDF as PDF/A-1b and PDF/A-2b.

### The heads a line ends in — 2026-12-23, reamkit 1.40.0 (v1 after d57a4f2)

- **Change:** the heads of a line (`a:headEnd` §20.1.8.38, `a:tailEnd` §20.1.8.57, the VML and the legacy ones too) have
  Office's sizes and shapes, and the line stops where they begin. They were 3, 4.5 and 6 widths of a line taken as one
  point thick at least, a line ran to the tip of its head and out at the sides of it, and an open `arrow` was a filled triangle.
- **Measured** in Excel for Mac's print of our probe cg2 (28 lines, 0.25 to 6 pt, every kind and size). The pen is the
  line's width, two points at the least; all sizes are in pens, for `sm`, `med` and `lg`:
  - `triangle`, `stealth`, `diamond`, `oval`: 2, 3, 5 long, and as wide. The back of a stealth head is cut in to 1, 2, 3
    from its tip. A diamond and an oval have their middle on the end of the line, half of them beyond it.
  - `arrow`: two strokes as thick as the line, mitred at the tip and round at their ends. They go back 2, 3, 4.5 and end
    2.5, 3.5, 5 apart; the mitre's point is the end of the line.
  - The line begins half a pen inside the back of a triangle, at the notch of a stealth head, where the two strokes of an
    arrow meet; under a diamond and an oval it runs to its end. Dashes are counted from where it begins.
  - On a curve a head lies on the chord from its tip to where the line is as far from it as the head is long.
  - The first open path has the head and the last one the tail; one path of two open pieces has both on each. A path that
    ends where it began has none, closed or not.
- **LibreOffice** has the same sizes and the same least pen (70 hundredths of a millimetre). Its open arrow has thinner
  strokes cut square, and each stealth head is cut in to three fifths. Both profiles draw Office's.
- **In the code** `src/core/drawingml/line-ends.ts` gives the paths and the heads for the PDF, SVG and HTML alike. A shape
  that is filled keeps its fill whole. Every corner of the 28 lines is within 0.015 pt of Excel's.
- **Inferred:** that PowerPoint and Word draw them so (one drawing engine; Word's print of cg2 has the same outlines), that a
  line drawn see-through stops at the back of a triangle and not inside it, and which way a diamond is turned on a curve.
- **Counted:** 46 corpus files have such a line and 39 change, none by more than 0.2% of a page: 18 decks, 3 .ppt and 18 Word
  files. In every one the heads are LibreOffice's now; one of fdo74605.docx pointed sideways.
- **Checks:** `tests/line-ends.test.ts` (new, twelve tests).

### What Excel prints of shapes and of their letters — 2026-12-24, reamkit 1.40.1 (v1 after a79ca20)

- **The probe** is dml1.xlsx, printed by Excel for Mac on 24.12 (12 pages, vector; `.git/wip-slides/excel/dml1.pdf`, with what
  each shape states in `probes/probe-dml1.py`). PowerPoint was not asked: DrawingML is drawn by one engine in Office, so what is
  measured here is taken to hold for a slide as well.
- **Change, shapes of a slide and of a sheet (.pptx, .ppt, .xlsx), PDF and SVG:**
  - _The lines under and through letters_ stand where their face says: from `post` underlinePosition down by
    underlineThickness, and from OS/2 yStrikeoutPosition down by yStrikeoutSize. They were 0.12 and 0.26 of the size from the
    baseline and 0.06 deep in every face. Excel rounds both to whole points; Arial at 16, 24 and 32 pt, Calibri at 20 and
    Calibri Bold at 28 fit to the point.
  - _The face is the one the text names_, not the one that stands in for it: Calibri says 232 and 134 (of 2048), Carlito 103
    and 194, and Arial Bold's line is 215 deep where Arimo Bold's is 150. `src/core/fonts/face-rules.ts` has the four
    numbers of 62 families of Office and macOS; another family's are those of the face that draws it.
  - _The kinds of `u`_, by Excel's print of probe x8y (every kind at 20 and 28 pt): a heavy line begins a plain one's depth
    higher and is one and a half as deep (it was two); the pieces of a dotted, dashed or dot-dashed one are counted in
    depths of a plain one, heavy or not, 1 on and 1 off, 3 and 2, 7 and 4 (dots were 1 and 2, dashes 4 and 3); the wavy
    kinds are zigzags, which were drawn straight and told as a loss. A line round broken lines goes round each piece.
  - _Raised and lowered letters_ take both lines with them, by the size they are drawn in. The one under them stayed.
  - _Two lines_ under them are half as deep each, one above the place of a single one and one at it; `strike="dblStrike"` has two
    through them, as deep as one, a depth above and below its place. It was drawn as one and told as a loss.
  - _Letters filled with a gradient_ have both lines in it, as parts of the same sweep; they had its mean colour.
  - _Hollow letters with a line round them_ have hollow lines with that line round them, once round all of the run.
  - _The box of a gradient_ is the whole line's: from its first letter to its last, plain words included, blanks at the end not,
    and as high as the line of its tallest face, the gap over the letters with it. It was that of the letters with the gradient
    alone. Letters along a path have it over the box of their ink.
  - _Linked words_ are solid (see "The look of linked words on a slide").
- **Change, .docx:** `w:dstrike` (§17.3.2.9) is read and written: two lines through the words. They had none, and a run
  struck through twice on a slide came into a .docx with one, as one in a sheet's box did into an .xlsx.
- **Under 'libreoffice'** the lines, the links and the gradients are as they were, but for a wavy line, which is one.
- **Open for Word:** its plain lines stand by the face that draws them (`wordPlainUnderline`), measured with Arial alone;
  the numbers of the face the text names are in `face-rules.ts` for that change too.
- **Inferred:** how far apart two lines through letters stand in Word; the line round each piece of a broken line; the
  numbers of Aptos Display, which no machine here has, are Aptos's; that a bullet has no part in a gradient's box; blanks at
  the start of a line, which are left out of it.
- **Measured, and drawn otherwise by Ream; open, each a change of its own:**
  - A gradient `path="shape"` in an ellipse goes by the ellipse, not by its box; a circle with `a:fillToRect` at a corner runs
    from that corner to a circle about the middle of the box, 1.024 of half its diagonal; Ream has a circle about the corner.
  - A shape's line with `algn="in"` lies wholly inside its edge; Ream centres it.
  - A join that is not stated is round, of shapes, lines and letters; Ream has a mitre in shapes.
  - `cmpd`: `dbl` is 1/3, 1/3 and 1/3 of the width, `thickThin` 60, 20 and 20 % from outside in, `thinThick` 20, 20 and 60 %,
    `tri` 1/6, 1/6, 1/3, 1/6 and 1/6; a dash breaks all of them alike. Ream has one line, and says so.
  - A gradient of a line runs over the box of the shape and half the line's width on each side.
  - A group with an effect casts one shadow, that of all its members, under all of them. A shadow of letters is a solid copy.
  - A shape before a camera turned by `rev` is turned anticlockwise with its words; Ream leaves it, and says so.
  - A picture on a sheet has the ground, line and shadow its `xdr:spPr` states; Ream draws them on slides only.
  - A line of nothing but raised letters is as high as one of letters that are not.
  - `textWave1` follows the curve of presetTextWarpDefinitions; Ream's is flatter, after LibreOffice.
- **A quirk of the print, not followed:** a gradient from red to wholly clear is solid in it, in shapes and letters.
- **In the code** `src/layout/letter-rules.ts` says where each line stands, `src/layout/text-sweep.ts` where a gradient runs,
  for the PDF and the SVG alike. HTML leaves both to the browser: one kind of line for a run that is ruled and struck.
- **Counted:** of 496 decks 32 change, 20 to the eye, by 0.47 % of a page at the most (customGeo.pptx, slide 31); five sheets with
  such letters and one Word file, whose twice struck words had no line. No page count changes, no HTML but of slide-sections
  (its link is solid) and of that Word file. Seen beside LibreOffice's: the ten that change most, each nearer to it.
- **Checks:** `tests/letter-rules.test.ts` (new, twelve), `tests/double-strike.test.ts` (new, five),
  `tests/slide-letters.test.ts` (nine new or rewritten), and cases of `tests/slide-links.test.ts`, `tests/drawingml-underline.test.ts` and
  `tests/undrawn-losses.test.ts`. 29 of them fail on the code before.

### The lines under and through see-through letters — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

- **Change, PDF and SVG:** the line under words and the one through them let through what the letters do, and are not there
  under letters that are not filled at all (`a:noFill`, `a:alpha val="0"`, `w14:textFill`). They were solid. A line under
  the words with a colour of its own (`a:uFill`, `w:u/@w:color`) stays solid. HTML had it so: the browser takes the lines
  from the letters.
- **The line through raised or lowered letters** goes through them where they stand (`a:rPr@baseline`, `w:position`,
  `w:vertAlign`); it stood where it would on letters of the line itself. In Word the line under them stays where it was, in a
  shape of a slide or a sheet it goes with them (see "What Excel prints of shapes").
- **By LibreOffice's page** of a deck of ours: the lines of words at 30 % are as faint as they are, a blue line under words
  struck in their own colour stays blue, and raised words are struck where they stand. It raises the line under them too.
- **Measured in Excel's print of dml1:** both lines have the letters' fill, and a hollow run has none but for the line round
  its letters, which goes round them. **Inferred, no print:** the same of Word, and where it strikes raised letters.
- **Differences left:** a highlight behind see-through letters is solid, where LibreOffice's is as faint as they are.
- **Seen:** slide-sections.pptx, slide 7, the line under a link at 41 %: the one page of the 200 corpus files with a
  see-through colour that changes. No corpus file strikes raised letters.
- **Checks:** four tests in `tests/slide-letters.test.ts`, all failing on the code before.

### A see-through colour is the file's own — 2026-12-23, reamkit 1.40.0 (v1 after 69643dd)

- **Change, every DrawingML shape:** what a fill, a gradient's stop, a line or a shadow is painted with is the colour the
  file states, and how opaque it is (`a:alpha`, §20.1.2.3.1) is kept apart. White had been mixed into the colour by that
  much and taken out again, which left three things wrong: a stop that is wholly clear lost its hue and came out white, so
  that a black fading to nothing went pale halfway; a change stated after the `a:alpha` (`lumMod`, `satMod`) changed the
  paler colour; and a faint colour was off by a step or two (C00000 at 30 % came out as C00202).
- **Seen:** tdf125554.pptx (black at 83 % to black at 0 %) is LibreOffice's page now, dark halfway, where ours was light
  grey. No other file changes to the eye.
- **Still mixed with white** where one solid colour is all there is to give: a border of a table, a chart's parts, a colour
  written into a `.docx` that has no place for the opacity.
- **In the code** `ownColorOfNode` (`src/core/drawingml/colors.ts`) and `ownColorFromContainer`; `resolveColorNode` mixes.
- **Counted:** 200 corpus files state a see-through colour in what is drawn; 55 PDFs differ by a byte, this one visibly.
- **Checks:** `tests/see-through-colors.test.ts` (new, eight tests, seven of which fail on the code before).

### A written .docx leads to nothing that runs — 2026-12-23, reamkit 1.40.0 (v1 after e31bf27)

- **Change:** the `.docx` writer keeps a link whose target is a web or mail address, `file:`, `ftp:`, `ftps:`, `tel:`, or has no
  scheme (a file beside the document, a drive's path). Any other (`javascript:`, `data:`, `ms-msdt:`) is written as plain
  words and told as a loss (`hyperlinks`, degraded), as in HTML. It wrote whatever it was given, from a `.docx`, a deck or a
  workbook; HTML, SVG, Markdown and PDF have had their own, narrower list all along (`sanitizeHref`).
- **In the code** `keptHref` in `src/core/links.ts`.
- **Counted:** no `.docx` or `.pptx` of the corpus has such a target; theirs are http, https, mailto, five `file:` and three with
  no scheme. 53734.xlsx has `javascript://` in a sheet: the `.xlsx` writer does not use this list.
- **Checks:** `tests/links.test.ts` (twelve new), and `tests/slide-links.test.ts` for a slide's shape, its table and a .ppt in
  HTML, Markdown, PDF and `.docx`.

### The hidden slides of a .ppt — 2026-12-24, reamkit 1.40.1 (v1 after turned pictures in HTML)

- **Before:** a slide that a `.ppt` hides was a page like the rest, while one of a `.pptx` (`p:sld @show="0"`) is left out and
  told of.
- **Now:** both alike. The flag is `fHidden`, bit C of [MS-PPT] §2.6.6 `SlideShowSlideInfoAtom` (`isHiddenSlide` in
  `src/pptx/ppt/ppt-text.ts`). The slide counts in the numbers of those after it, a jump to the next slide passes over it, and
  a link to it leads nowhere. Where all slides are hidden, the stream is not searched for slides any more.
- **Counted:** 120 such records in 6 of the 12 corpus decks, none of them hidden: no corpus file changes.
- **Skills:** none. **Docs:** `scope.md`.
- **Checks:** `tests/ppt-hidden-slides.test.ts`, 6 cases, 4 fail on the code before.

### A turned or mirrored picture in HTML — 2026-12-24, reamkit 1.40.1 (v1 after the slide's number)

- **Before:** HTML set every picture upright, whatever its `a:xfrm` says of `@rot`, `@flipH` and `@flipV` (§20.1.7.6), and told
  nothing of it. PDF, SVG and `.docx` turn them.
- **Now:** it is mirrored and then turned about its middle, as in the PDF (`turnedHtml` in `src/html/html-writer.ts`), with the
  window of its crop, its line and its ground. In a flow it has the room it reaches over, so that no words run under it. On a
  sheet it turns in its place. The shadow turns with it unless `rotWithShape="0"` (§20.1.8.45), which CSS would turn: it is
  turned back.
- **Counted:** 16 of 2283 corpus files (10 .docx, 4 .pptx, 2 .xlsx), nine looked at in Chrome beside our PDF. Two more have a turned
  or mirrored picture cut to a shape, which was drawn right: that is a shape filled with it.
- **Open:** a turned *shape* has the room of its upright box in HTML and lies over what is beside it, or past the page's left
  edge (tdf134174.pptx). A mirrored EMF or WMF is mirrored in HTML, while the loss for it, which holds for a page, is told of
  all outputs alike; no corpus file has one.
- **Skills:** none. **Docs:** `scope.md`.
- **Checks:** `tests/html-picture-turn.test.ts`, 9 cases, 8 fail on the code before.

### The slide's number in a master's own text box — 2026-12-24, reamkit 1.40.1 (v1 after a placeholder's insets)

- **Before:** `a:fld type="slidenum"` (§21.1.2.2.4) was its saved text, which a master and a layout have as "‹#›": a deck
  whose number stands in a text box of the master, and not in the placeholder each slide copies, printed that on every page.
- **Now:** the number of the slide the box is drawn on, from `p:presentation @firstSlideNum` on and with the hidden slides
  counted, on a slide itself too, where the saved text may be an older one. PowerPoint and LibreOffice leave a gap for a hidden
  slide; the rule for a `.ppt` is the same (*Slide numbers, dates and footers of a .ppt*).
- **In the code** a master's shapes are read once for all slides, and slide by slide only where one of them asks which it is on:
  for a jump to the next one, and now for its number (`onSlide` in `src/pptx/pptx-reader.ts`).
- **Dates** keep the text they were saved with, on a master as on a slide. No master of the corpus has one outside a placeholder.
- **Counted:** 6 of 496 decks change, each number as LibreOffice prints it. The saved numbers of all 20 decks that have them on
  their slides are right. In a seventh the box has no size and is not drawn.
- **Skills:** none. **Docs:** `scope.md`.
- **Checks:** `tests/slide-number.test.ts`, 5 cases, 4 fail on the code before.

### Where a placeholder's words stand, from its layout and its master — 2026-12-24, reamkit 1.40.1 (v1 after the lists in Markdown)

- **Before:** of an inherited `a:bodyPr` (§21.1.2.1.1) only `anchor` and the columns were read. The insets, `wrap`, `vert`,
  `rot`, `anchorCtr` and `upright` were the slide's own or the default: words stood 0.1 in from the edge of a box whose layout
  has no inset, and a slide of the layout "Title and Vertical Text", which every PowerPoint template has, was set level.
- **Now:** an attribute the slide's placeholder leaves out is its layout's, and its master's where the layout leaves it out too,
  each by itself (`bodyPropsFor` in `src/pptx/placeholder-cascade.ts`). LibreOffice does the same. A `.ppt` had it (`hspMaster`).
- **Not taken over:** `a:normAutofit`, a warp and `a:scene3d`; they are the slide's own only. No case asks yet.
- **New losses** (`tellOfDirection`): letters one under another, asked for by a layout, are told of as a slide's own are; and
  East Asian letters in `vert="eaVert"`, which §20.1.10.83 has stand upright while the others lie, lie with them in Ream
  (`text`, degraded, in a box and in a cell). No corpus file has such words, 7 decks have them in a layout's prompt.
- **Counted:** 25 of 484 decks change visibly, seen beside LibreOffice; none is worse. By most of a page: Maloney's (its box has
  no insets: words 7 pt wider and 3.6 pt higher), KEY02, master-slides, themes page 10, bnc904423, whose red box breaks its line
  where LibreOffice does now, tdf169825_vertical_layouts, vertical for the first time. HTML and `.docx` follow; Markdown is alike.
- **Skills:** none; no option changes. **Docs:** `scope.md`.
- **Checks:** `tests/slide-body-properties.test.ts` (13 cases, 11 fail on the code before), 3 in `tests/undrawn-losses.test.ts` (2 fail).

### Lists in Markdown: a slide's levels, and one that begins again — 2026-12-24, reamkit 1.40.1 (v1 after the numbers)

- **Before:** all the lines of a slide's list stood in one column, a point and the points under it alike. And a list that begins
  again right under another (3. 4. 1. 2.) was read as one: CommonMark counts from a list's first number on, whatever the
  others say, so a reader saw 3 to 6.
- **Now:** a slide's paragraph carries its level (`Paragraph.listPlace`), and Markdown nests by it as it does by `w:ilvl`. Where
  a number does not follow the one before it, the items take the other of CommonMark's two marks, `1)` for `1.`, which begins a
  list of its own (its section on lists: "changing the bullet or ordered list delimiter starts a new list").
- **Counted:** 30 of 2280 files change, all read: 21 decks, each with its points under the line they belong to; 8 .docx, whose
  second list has its own numbers now (ComplexNumberedLists, tdf128245, bug65649); WithTextBox2.xlsx.
- **Skills:** `documents-to-markdown` says that a slide's lists have their numbers and nesting. **Docs:** `scope.md`.
- **Checks:** 4 cases in `tests/auto-numbers.test.ts` and 1 in `tests/markdown-writer.test.ts`, all failing on the code before.

### The numbers of a slide's list — 2026-12-24, reamkit 1.40.1 (v1 after refused links)

- **Before:** `a:buAutoNum` was written in digits whatever its scheme ("a." and "II." as "1." and "2."), "(1)" as "1)", and
  counted on past lines without a number and into another scheme. A `.ppt`'s showed its bullet, and a loss.
- **The schemes** (`src/pptx/auto-numbers.ts`): the 41 of §20.1.10.61, which [MS-PPT] TextAutoNumberSchemeEnum has by number in
  the same words. A name says its numerals by its start and the marks round them by its end; the numerals are Word's
  (`formatCounter`). The standard's own text of `@startAt` has 27 as "aa" and 53 as "aaa": a letter is repeated, as in Word,
  and not counted on as "ab", which is LibreOffice's way.
- **How they count**, read off the thumbnails PowerPoint left in two decks. NumberedList-12ab-ab-34.pptx: 1. 2. a. b., a line of
  the second level without a number, a. b. 3. 4. So a line without one begins its level afresh, and one of a level below does
  not. n90255.pptx: 3. 4. II. III. C. D. iv. v. f) g), each line of a pair with the same `startAt`. So lines that state the same
  scheme and start count on, and another scheme begins at its own. LibreOffice begins at the stated start on each line there
  (3. 3. II. II.; "6." five times on slide 22 of customGeo.pptx). A line without words has no number and takes none (probe i8n).
- **Inferred:** lines of one scheme with another `startAt` begin afresh; a line without words or a number does so too;
  `ea1Chs`, `ea1Cht` and `ea1Jpn` are the plain numerals 一 二 三, by the "1" in the name (LibreOffice has 壹 贰 叁 in the Chinese
  ones); `hindiAlpha` is the vowels, by Aspose's reference, and so `hindiAlpha1` the consonants; circles past the font's last
  (20 white, 10 white or black of Wingdings) are digits; a `.ppt` that states a number and no scheme has arabicPeriod from 1.
- **Not settled:** the face of a number whose `a:buFont` is not the text's. It is drawn in the text's, as LibreOffice does; one
  corpus deck could show it (tdf95932.pptx, `+mj-lt` over Calibri Light), and its thumbnail is too small to tell.
- **LibreOffice** draws no number for 11 of the 41, black circles as white, and Thai numerals as letters (probe of all).
- **Markdown** writes every number in digits, and tells of one that was not: `Paragraph.listNumber` carries it past its text.
- **Counted:** 3 of the 14 numbered decks change, in every output: the two above, each as its thumbnail now, and n83889.pptx
  ("B.", which was "2."). No corpus `.ppt` has a number; the records are those of [MS-PPT] and a fixture's.
- **Skills:** none lists the schemes. **Docs:** `scope.md`.
- **Checks:** `tests/auto-numbers.test.ts`, 11 cases, all failing on the code before.

### A refused link is told of on a page — 2026-12-23, reamkit 1.40.1 (v1 after links in SVG)

- **Change:** PDF and SVG tell, once for all of a document, of links whose address is outside the allowlist (`refusedLinks`,
  src/layout/line-links.ts), in the words HTML and Markdown have for it (`REFUSED_LINK`, src/core/links.ts). The words were
  printed plain and nothing said, so `strict` let the file through.
- **Counted:** 11 of 2235 corpus files, by the addresses in them: 5 .docx, 5 .xlsx and tdf148966.pptx. In six the address is a
  path beside the document, in four a file's (`file:`), in one `javascript:`; no page changes. Two .docx have such an address
  that no text uses, and two .xlsx have one on a chart or a text box of a sheet, whose links are not read (open).
- **Skills, docs:** `scope.md` names the addresses that are followed and those that are not. No skill does.
- **Checks:** one in `tests/svg-links.test.ts`, which fails on the code before.

### Links in SVG — 2026-12-23, reamkit 1.40.1 (v1 after the merges of a slide's table)

- **Before:** the words of a web address stood in an `<a>` that no click reached. Over each line lies the line's text, unseen,
  to be found and copied, and it took every click (headless Chrome, `elementFromPoint` over all of a page: no point in a link).
  A jump, and a link on a shape or a picture, had nothing at all.
- **Now:** over all a page draws lies an area for each link, an `<a>` round a rect without a colour (`src/svg/svg-links.ts`):
  the drawings' first, then the words' own over them, as in a PDF, each turned as what it is on. `aria-label` says what a
  PDF's /Contents does. An address passes `sanitizeHref`; a bookmark's name leads to an element with the id HTML gives it
  (`bm-…`), a line across the page where the bookmark stands, and to nothing where no page has it.
- **One rule for both page writers:** `lineLinkAreas` (`src/layout/line-links.ts`) says where a line's links are, and the PDF
  writer takes its annotations from it. So a turned line that one text matrix sets (`settableInOneMatrix`: no rule under it, no
  tab) has its links in a PDF too; it had none. `drawingLinks` beside it gives a drawing's, cut to the part of a sheet's
  drawing its page shows. `LaidOutDocument.bookmarks` was `pdf.bookmarks`.
- **Counted:** the SVG of 110 of 2235 corpus files changes (57 .docx, 24 .pptx, 15 .xlsx, 13 .pdf, one .ppt), by its links
  alone; 34 of them had none. 830 links, 174 of them jumps, each to an element of the same file. The PDFs of the 125 files with
  a link are the same but for the last digit of a corner in five.
- **Looked at** in headless Chrome, the areas tinted: tdf142648.pptx, tdf150770.pptx, PreserveWfieldTOC.docx, each over its words
  or shapes; a click on a jump brings its line to the top of the window, with the hand over the link.
- **Selecting words** (real mouse input, headless Chrome): a drag over a link and past it takes the words under it, and so does
  "select all"; one that ends on a link runs to the end of the page, since the areas come after all its text. They stay there: a
  drawing laid over an area would take its clicks.
- **Open:** words set along a path have no area, in a PDF as in SVG. A jump in a .ppt arrives 36 pt under the top of the slide,
  since that reader's pages have margins.
- **Skills:** none speaks of links in SVG. **Docs:** `scope.md`.
- **Checks:** `tests/svg-links.test.ts`, 6 cases, of which 5 fail on the code before.

### A merge down in a slide's banded table — 2026-12-23, reamkit 1.40.1 (v1 after the pictures that cannot be read)

- **Change:** the rows under a cell merged down (`a:tc@rowSpan`, §21.1.3.16) paint their slice of the merge in the fill of the
  cell that opens it, or in none where it has none. Each had its own band's fill or its own cell's, so a merge was striped by
  the rows it covers. The Word and Excel readers hand the fill down already. The written .docx has it with the page; HTML had
  it, since it writes the opening cell alone.
- **Office, inferred:** a merge is one cell in PowerPoint. LibreOffice draws it so on every page looked at.
- **A .ppt** has no table of its own: it is a group of shapes, a merged cell one of them, in its one fill.
- **Counted:** 5 of the corpus's decks have a merge down; two pages change. bug60993.pptx p. 1: the foot of a merge was solid
  blue, and the page is LibreOffice's now. table_test2.pptx p. 1: four merges in one fill each. tdf135843_insideH.pptx has the
  same picture, customGeo.pptx and tdf149785.pptx the same bytes: there the opening cell's fill is the band's already.
- **Open:** in table_test2.pptx the text on its side in a merge is broken at the height its rows state (69 pt), though a level
  cell beside it makes them 113 pt high, and it runs over that cell.
- **Skills, docs:** neither speaks of a merge's fill.
- **Checks:** five new in `tests/slide-table-gradient.test.ts`, which fail on the code before.

### A picture Ream cannot read — 2026-12-23, reamkit 1.40.1 (v1 after the link of a .ppt's group)

- **Change:** PDF and SVG tell of a picture they leave out, once for all of them: one whose bytes are damaged or in no format
  Ream knows ("a picture is left out whose data cannot be read"), and a metafile that is malformed or holds nothing but
  records Ream does not play, in the words HTML has for it. Its box stood empty and nothing was said, so `strict` let the
  file through.
- **No loss:** a metafile without any record, which is empty (`isUnplayed`, src/core/metafile/read.ts, one rule for PDF, SVG and
  HTML).
- **Kept as it is, and not told of:** a damaged PNG or JPEG in HTML and Markdown. A browser draws what it can of one, and
  decoding each picture to find out would cost every page.
- **Counted:** none of the pictures of 2235 corpus files is of either kind, so no file changes.
- **Skills, docs:** neither speaks of damaged pictures.
- **Checks:** two new in `tests/web-picture-losses.test.ts`, which fail on the code before.

### A TIFF on a page a browser shows — 2026-12-23, reamkit 1.40.1 (v1 after the pictures of a VML group)

- **Change:** a TIFF goes into HTML, SVG and Markdown as a PNG (`shownPicture`, src/core/web-picture.ts), decoded as the PDF
  writer decodes it, with its alpha. It went out as it is, and Chrome shows a broken picture for one, in SVG none, and SVG
  did not tell. The loss is gone with it.
- **Kept as they are, and told of:** a JPEG 2000, for which Ream has no decoder, in SVG too now; in HTML and Markdown a TIFF
  Ream does not decode (planes, a fax or a JPEG inside, floats). A JBIG2 comes only out of a PDF, whose reader makes a PNG of it.
- **In Markdown with `images: 'link'`** the page only names a picture, and the caller writes its bytes from the document's
  own: there the name stays `.tif`, and the loss stays.
- **Skills:** none names a picture's format. **Docs:** `scope.md`.
- **Counted:** 5 files of the corpus hold a TIFF and 4 show it: fdo77476.docx, tdf115094.docx, tdf115094v2.docx and
  ArtisticEffectSample.pptx (bug65228.pptx has one on a layout no slide uses). Looked at in headless Chrome, before and after:
  each shows where a broken picture was, the last as pale as the file says. Of the 400 .pdf of the corpus 2 have a JPEG 2000
  (S2.pdf, bug_jpx.pdf), told of in SVG and HTML, and 97 a JBIG2.
- **Checks:** three new in `tests/web-picture-losses.test.ts`.

### The colours of a picture in a Word file — 2026-12-23, reamkit 1.40.1 (v1 after ba3e5e4)

- **Change:** a picture of a `.docx` has the two tones (`a:duotone`, §20.1.8.23), the greys (`a:grayscl`, §20.1.8.34), the
  black and white (`a:biLevel`, §20.1.8.11) and the opacity (`a:alphaModFix`, §20.1.8.6) its file gives it: alone in its
  paragraph, in a line of words, anchored and in a `wpg:wgp` group. The reader took `a:lum` and `a:clrChange` alone, a
  group's picture not even those, nor its crop. In VML `@grayscale` and `@bilevel` of `v:imagedata` (§14.1.2.11) are read,
  and in a `.doc` and a `.ppt` the Blip Boolean Properties ([MS-ODRAW], property 0x013F; the upper half says which bits are
  stated) and the contrast and brightness of a shape's picture (0x0108, 0x0109), the last as VML's `gain` and `blacklevel`.
- **How:** `blipLook` and `fillLook` (src/core/drawingml/fill-parser.ts) read an `a:blip` for slides and for Word alike,
  `pictureTints` (src/core/ole/office-art.ts) the binary files. A picture in a line (`ImageToken`) carries the look a
  picture block had already; a PDF bakes its two tones into 8-bit samples or into its colour space, and unpacks a JPEG
  for PDF/A. The bitmaps an EMF or WMF in a line blits are recoloured with it.
- **LibreOffice** (26.8, our probes in .git/wip-slides/probes: vmlgrey.docx, blips.docx, blipsa.docx, bf-*.doc, bf-*.ppt) does
  not read VML's `grayscale` and `bilevel`, nor property 0x013F in a `.doc`; in a `.ppt` it reads the greys, and black and
  white only beside them; `a:alphaModFix` it reads in a group and not on a picture by itself. Its profile draws them so
  (`drawnLook`), the others as the file says.
- **Inferred:** the light black and white are parted at in VML and in the binary files, which name none, is a half.
- **Losses, new:** `images`: a picture the file only links to; a tint or another recolouring Ream does not draw; the
  reflection, glow, bevel or soft edge of a picture; a picture repeated in its frame; one colour changed for another
  (`a:clrChange`) in a photograph of a group, as told of the others; a see-through EMF or WMF, which PDF and SVG draw solid.
  A picture the file does not hold is told of by the reader now, in PDF and SVG too, and no more a second time by the
  writers of HTML and Markdown (`notYetTold`), as it was for slides.
- **Open:** `a:clrChange` in a photograph: LibreOffice changes it, near colours too; no corpus file asks for it.
- **Skills:** none speaks of a picture's colours. **Docs:** `scope.md`.
- **Counted:** 4 of the 1629 .docx, .doc, .pptx and .ppt of the corpus change in PDF and SVG, 3 of them in HTML:
  picture-with-schemecolor.docx is blue, picture_colormode_grayscale.docx and the pale logo of msobrightnesscontrast.docx
  grey, and the logo on the eleven slides of 2cade576….ppt paler, all as in LibreOffice. 4 tell of losses they kept
  quiet about: effect-extent.docx, picture-effects-preservation.docx, tdf115883.docx (its picture is not in the file) and
  FileWithInvalidImageLink.docx.
- **Checks:** `tests/word-picture-colours.test.ts` (21; 20 fail on the code before).

### A picture inside a VML group — 2026-12-23, reamkit 1.40.1 (v1 after ba3e5e4)

- **Change:** a `v:shape` of a `v:group` that holds a `v:imagedata` (§14.1.2.11) is drawn: cropped, washed out and in greys as
  one that stands alone. The group kept its other members and left the picture out without a word. A VML shape filled
  with a picture (`v:fill` with `@type` `frame` or `tile`) finds its picture too.
- **Counted:** one file of the 1629, fdo61343.docx: the drawing of a motor stands over its words, grey as the file
  says (`grayscale="t"`) and in colour in LibreOffice's profile, as LibreOffice draws it.
- **Open:** a picture of a group whose part is missing, or that is only linked, is left out and not told of.
- **Checks:** `tests/vml-group-pictures.test.ts` (5; 4 fail on the code before).

### A picture in HTML has the colours the file gives it — 2026-12-23, reamkit 1.40.1 (v1 after the links on shapes)

- **Change:** HTML draws a photograph in two tones (`a:duotone`, §20.1.8.23), in greys (`a:grayscl`, §20.1.8.34), in black and
  white (`a:biLevel`, §20.1.8.11), washed out or of another brightness and contrast (`a:lum`, §20.1.8.42; VML `@gain` and
  `@blacklevel`), and as see-through as `a:alphaModFix` (§20.1.8.6) says, for every format that states one. It showed the
  picture as it is in the file. That was told of only where the picture fills a shape, which is no loss any more.
- **How:** one filter for HTML and SVG, `pictureFilter` (src/core/drawingml/picture-filter.ts): first the line of the
  wash, then the two tones by how light the picture is, the order `drawnColor` has for the lines of an EMF and the PDF
  writer for its pixels. In HTML a plain `<img>` names it in its CSS and the filter stands beside it in an `<svg>` of no
  size; in a shape it is on the `<image>` of the pattern. What stands behind a picture is on a window round it, so the
  filter and the opacity do not reach it.
- **In SVG** the light of a colour was weighed by 0.2126, 0.7152 and 0.0722, in PDF by 0.3, 0.59 and 0.11 (ISO 32000-1
  §10.3.2); it is the PDF's now, so that a colour near a threshold falls on the same side in both. A washed-out picture in a
  line of words was drawn plain in SVG, and is washed out.
- **`washLine`** and `PictureWash` moved from src/layout/line-paint.ts to src/core/drawingml/picture-colors.ts, beside the
  other colours of a picture. No PDF changes by a byte.
- **Open:** one colour changed for another (`a:clrChange`; tdf113163.pptx) a photograph keeps in every format, and the loss
  says so. A picture that fills a part of a chart keeps its colours and tells.
- **Skills:** none speaks of a picture's colours. **Docs:** `scope.md`.
- **Counted:** 9 of 2283 corpus files change in HTML (eight .pptx, msobrightnesscontrast.docx), 8 in SVG of the 22 that recolour a
  picture or let the page through one, none in PDF. Eight looked at in headless Chrome beside our PDF or LibreOffice's (the ninth,
  ArtisticEffectSample.pptx, fades a TIFF, which Chrome does not show and the page tells of): the grey
  grounds of two slides of themes.pptx are yellow and brown as there, the photograph of greysscale-graphic.pptx is grey, one
  square of tdf89928 is black and one white, the logo of msobrightnesscontrast.docx pale.
- **Checks:** `tests/picture-filter.test.ts` (eleven; the filter is worked out for eight colours and seven looks and held
  against `drawnColor`), one in `tests/html-shape-pictures.test.ts`.

### Links on a slide's shapes and pictures — 2026-12-23, reamkit 1.40.1 (v1 after f787297)

- **Change, .pptx and .ppt:** a shape, a connector or a picture with a link of its own (`a:hlinkClick`, §21.1.2.3.5, in its
  `p:cNvPr`; the MouseClickInteractiveInfoContainer in the client data of a .ppt's shape) is a link all over its box, to an
  address or to a slide, by the rules of the words' links (next entry). Only words were links before.
- **Where it is one:** in a PDF an annotation over the box, turned with it (its bounds), under the links of the shape's own
  words, and in a tagged file under its Figure; in HTML an `<a>` round the figure, whose words keep their look, or round
  the drawing alone where words have links of their own; in Markdown the picture and the words of the shape; in a written
  .docx `a:hlinkClick` in `wp:docPr`, a slide as `Target="#slide3"`, the way Word writes a bookmark (tdf127339.docx).
  LibreOffice follows such a picture in our .docx; for a shape it writes no link into its PDF.
- **What is told** to a reader who does not see it: the alternative text, else the words, else where it leads.
- **A group's link** is that of each member without one of its own, in a .ppt too since the entry below (inferred: no deck of
  the corpus has one). One on a chart, a
  table or a diagram as a whole is left out and told as a loss (none in the corpus). A shape with no fill, no line and no
  words is not drawn and is no link; one with a fill that is all see-through is.
- **By LibreOffice's PDFs:** the same boxes and the same slides in tdf144616 and tdf141704.pptx. It differs in two: the slide
  before the first is its first, where we lead nowhere, and it makes a link to slide 2 of a macro on words
  (keyframes.pptx, pages 16 to 19), where we make none.
- **Not read:** Word's and Excel's own drawings with a link (`wp:docPr`, 18 in the corpus's .docx). In SVG see "Links in SVG".
- **In the code** `link` of `ShapeBlock` and `ImageBlock`; `src/layout/drawing-link.ts` (`drawingLink`, `clickableSink`);
  `PageItemBase.link`, on the first item of the drawing; `linkOfDrawing` in the slide parser.
- **Counted:** 17 of 496 decks gain links with this and the next entry, 76 in PDF, 68 of them on shapes and pictures (keyframes 19, tdf150770 16,
  customGeo 14, tdf141704 6, tdf144616 5); none is dead and none is lost. Every page of the 17 looks as it did, and the PDF
  and the HTML of the other decks are the same bytes.
- **Checks:** `tests/drawing-links.test.ts` (new, 28 tests; 24 fail on the code before, four hold what is no link).

### The link of a group in a .ppt — 2026-12-23, reamkit 1.40.1 (v1 after the TIFFs in HTML)

- **Change:** a click on a group of a .ppt leads where the group's own shape says: the MouseClickInteractiveInfoContainer in the
  client data of the first shape of its container ([MS-ODRAW] §2.2.16 has a group's own shape first). Each member without a
  link of its own is a link to there, that of a group within it too, as in a .pptx. A member with one keeps it; the mouse over
  a group, and a click that does nothing, are no link.
- **Counted:** none of the 602 groups in the corpus's 12 .ppt has one, so no file changes; the rule for members is inferred, as
  for a .pptx.
- **Skills, docs:** neither speaks of a group's link.
- **Checks:** one new in `tests/drawing-links.test.ts`, which fails on the code before; `clicks` of a group in
  `tests/fixtures/build-ppt.ts`.

### Jumps from slide to slide, on words — 2026-12-23, reamkit 1.40.1 (v1 after f787297)

- **Change:** words that jump to a slide lead there, in PDF, HTML, Markdown and a written .docx, from a .pptx and a .ppt: the
  slide stands under a bookmark, `slide3`, which only a slide has that something leads to. They only looked like links.
- **.pptx**, by [MS-OI29500] Part 1 §21.1.2.3.5 (the actions PowerPoint knows): `hlinksldjump` (the slide its relationship
  names), `hlinkshowjump` with `firstslide`, `lastslide`, `nextslide`, `previousslide` or a slide's number. An address counts
  with no action, `hlinkfile` or `hlinkpres` alone: any other action, `program`, `macro`, `ole`, `media`, `noaction`,
  `customshow` or one unknown, leads nowhere, whatever address it brings (it gave its address before).
- **.ppt**, by InteractiveInfoAtom, InteractiveInfoJumpEnum and LinkToEnum of [MS-PPT]: the jumps next, previous, first and
  last, written as a jump (action 3) or as a link (action 4), and a slide by the slideId that opens the link's LocationAtom,
  "257,2,Slide 2". [MS-PPT] does not say what a LocationAtom looks like: read from a .ppt LibreOffice wrote, which calls such a
  link a URL (LT_Url) without an address.
- **A document has no show:** the slide seen last, the end of the show and a custom show lead nowhere, nor do the slide before
  the first and after the last, and a slide that is hidden, which has no page. None of these is told as a loss.
- **From a layout or a master** the next slide and the one before depend on the slide that shows the words: such a layout is
  read again for every slide, what it does not draw told of once.
- **Inferred:** that the number in `hlinkshowjump?jump=3` counts the hidden slides too ("SLIDE_NUM", no file has one), and that
  the next slide is the next one that is shown, as in a show.
- **In the code** `src/pptx/slide-places.ts` (`SlidePlaces`), `makeLinkResolver` in the .pptx reader, `targetOfClick` for a .ppt.
- **Counted:** 18 jumps on words in 6 of 496 decks (tdf142648, tdf149314, tdf150719, tdf54037, tdf65724 and shapes.pptx), none
  to a slide that is not there. The two .ppt of the corpus have none.
- **Checks:** `tests/slide-jumps.test.ts` (new, 49 tests).

### The look of linked words on a slide — 2026-12-23, reamkit 1.40.0 (v1 after e31bf27)

- **Change, .pptx, and shapes of an .xlsx and of a locked canvas in a .docx:** words with a link (`a:hlinkClick`,
  `a:hlinkMouseOver`) are drawn in the theme's `hlink` colour with a line under them. Only their address was read before.
  The same in a table's cells, where not even that was. **.ppt:** the links of the text (InteractiveInfo and
  TextInteractiveInfoAtom, [MS-PPT]) are read: the words get the seventh colour of the slide's scheme, the line and, where
  the ExHyperlink record has one, the address.
- **By PowerPoint's own thumbnails:** tdf148966, tdf54037 and tdf65724.pptx (colour and line; a jump with an action and no
  relationship is a link too; the bullet before the words is in the text's colour and has no line), with_japanese.pptx (the
  link's colour wins over the run's own), tdf137367.pptx (`ahyp:hlinkClr val="tx"`, [MS-ODRAWXML] ST_HyperlinkColor, keeps
  the words' own, still ruled). Microsoft's help page "Remove the underline from hyperlink text" knows no way to be rid of
  the line but a link on a shape over the words, so a run's `u="none"` is not obeyed.
- **By LibreOffice's page of a deck of ours** (18 lines), both profiles: the colour stands for a gradient and for `a:noFill`
  as well (LibreOffice leaves a see-through fill as clear as it was, Office fills it); a double rule stays double; a link with an empty or a dead
  relationship and no action is none; an action that does nothing in a .ppt (action 0) is none.
- **Under 'libreoffice'** the words of a run that itself says `u="none"` have no line, as LibreOffice has them; an inherited
  `none` does not count. It keeps the words' colour for `hlinkClr val="hlink"` too, which [MS-ODRAWXML] says is the theme's:
  not followed.
- **The bullet or number** before linked words has the look they would have without the link, and no bullet is ruled or struck
  through for the words after it, linked or not (LibreOffice's page and the thumbnails agree).
- **Measured in Excel's print of dml1** (24.12): linked words of a shape in the theme's colour, ruled under `u="none"` too,
  solid whatever their own fill let through (they were as clear as that), and a hollow run with a line round its letters
  filled with the link's colour, the line round its underline as well.
- **Inferred:** that PowerPoint has a link's transparency as Excel has; the scheme's seventh colour in a .ppt, which
  [MS-PPT] does not name, by LibreOffice's pages of 41246-1.ppt.
- **Not done:** the colour of a link already followed (`folHlink`: a deck does not say which were).
- **In the code** `src/pptx/text-links.ts`; `PlainColor.underline` for LibreOffice's missing line.
- **Counted:** 16 of 496 decks change to the eye, 47 pages, two of them .ppt (41246-1, 2cade576), 7.8 % of a page at the most
  (customGeo.pptx, p. 32), each now with LibreOffice's colour, line and bare bullets. On 13 of the pages only the line
  under a bullet is gone, before words underlined without a link. No workbook or Word file of the corpus has linked
  words in a shape.
- **Checks:** `tests/slide-links.test.ts` (new, twenty tests; 17 fail on the code before, three hold what is no link).

### Gradients in a slide's table — 2026-12-23, reamkit 1.40.0 (v1 after 8b0f470)

- **Change, .pptx:** a sweep of colours (`a:gradFill`, §20.1.8.33) is drawn in a table wherever one can be stated: in a cell
  (`a:tcPr`), in a part of the table's style, on the ground of that style (`a:tblBg`, §20.1.4.2.25, by `a:fill` or by the
  theme's fill that `a:fillRef` names) and on the table itself (`a:tblPr`). A cell's was not drawn at all and told as a loss,
  a style's ground was one flat colour, and `a:tblBg/a:fill` was not read, not even a solid one.
- **Over the cell or over the table:** the ground is "a shape the size of the whole table" in SDK's words, so its sweep runs
  once over all of it, and PowerPoint draws it so: the thumbnail it left in bnc480256.pptx, whose two styles name the
  theme's second and third fill, has both tables darkest at their foot, and ours is the same row for row. A band that lets
  the ground through is that sweep, each colour of it mixed with the band's. A cell's own runs over the cell, with every row
  and column it spans, as LibreOffice draws it.
- **Under 'libreoffice'** (our decks `tg/cells` and `tg/dirs`): a cell's and a style part's own sweeps are drawn; the ground is
  one colour, the second of three stops or more, else the first (we took the last, and bnc480256 was two shades off); a
  part that names the theme's sweep, and a table that states one, are left bare.
- **Inferred for Office:** that a style part's sweep runs over each cell, and a table's own over the whole of it.
- **In the code** `CellShading.sweep`. Such a cell is a shape behind the page's content, so it paints before the cells of one
  colour and before the rules; among the slide's shapes it covered them. HTML has a cell's own as a CSS gradient and the
  mean colour for one over the table, a `.docx` the mean for both.
- **Losses:** a hatch in a cell is drawn as the tint it comes to, as in a shape, and told as that; a picture in a cell is
  still not drawn; the shadow a style's ground casts (`a:effectRef` in `a:tblBg`, bnc480256.pptx) is told now.
- **Counted:** of 496 decks, 654 workbooks and 1133 Word files two decks change to the eye: bnc480256.pptx, 19.5 % of its
  page, has the sweeps of PowerPoint's thumbnail; tdf150770.pptx, a cell's own, 0.03 %; none is worse.
- **Checks:** `tests/slide-table-gradient.test.ts` (new, eight tests, all of which fail on the code before) and two more in
  `tests/undrawn-losses.test.ts`.

### Words turned by the camera that looks at them — 2026-12-23, reamkit 1.40.0 (v1 after 5ebb6d5)

- **Change, .pptx and .xlsx** (`a:bodyPr/a:scene3d/a:camera`, §20.1.5.5, with its `a:rot`, §20.1.5.11): the camera
  `orthographicFront` turned about the line of sight alone (`rev`, with `lat` and `lon` 0) turns the words. PowerPoint writes
  it where a text box says "do not rotate text" or is given an angle of its own. Such words were drawn level and told as a loss.
- **They turn anticlockwise by `rev`**, on top of the turn of their shape and of the body's own `rot`, about the middle of the
  block they make: as wide as the widest line, as high as all of them. SDK's page of `a:rot` names neither side nor middle, so
  both are measured: PowerPoint's own thumbnails in tdf128206.pptx (`rev` 270°), tdf128212.pptx, tdf128213.pptx and
  tdf128213-shaperot.pptx (90°) fit it to 1.5 pt, which is what a thumbnail can tell, and LibreOffice's pages of those four and
  of 29 decks made of tdf128212.pptx (45, 90, 180, 270°; wrapped and not; anchored at the top, middle and foot; a turned
  shape; `vert`) to 2 pt.
- **Insets that leave the words no width** (212.6 pt from the right in a box of 114.8 pt, tdf128206.pptx) leave them at the
  middle between the two, as LibreOffice and PowerPoint's thumbnail have it: ours went to the left one. Slides and sheets only.
- **Measured in Excel's print of dml1** (24.12): words turned by 90, 180 and 30°, wrapped and not, anchored at the top, the
  middle and the foot, stand where Ream has them.
- **Not done:** a camera from any other side (`lat`, `lon` or another preset, tdf140865Wordart3D.pptx) is still a loss, and so
  is that of a shape itself (`p:spPr/a:scene3d`). The .docx reader does not read a text's camera; whether Word turns words by
  it is unknown (LibreOffice leaves them level in a .docx, those we write from a deck among them). Unwrapped `vert="vert"`
  words stand 3.6 pt from LibreOffice's, as before.
- **Counted:** of 496 decks, 654 workbooks and 1133 Word files six decks change to the eye: the four thumbnails' by the
  camera, 0.7 % of a page at the most, …HowWeRefactor.pptx (p. 10, 1.1 %, the words of its bars) and
  tdf165732.pptx by the insets, each now where LibreOffice has the words. None is worse.
- **Checks:** `tests/slide-text-camera.test.ts` (new, five tests, all of which fail on the code before).

### A picture on a slide: its frame, its crop, its colours and its shadow — 2026-12-23, reamkit 1.40.0 (v1 after fd9b0ed)

- **Change, .pptx** (`p:pic`, §19.3.1.37): the fill the picture's `p:spPr` states stands behind it, and its line, or the one
  its style, layout or master names, round it; its shadow falls; it is cut to the outline its own geometry or its layout's
  placeholder has. **.ppt:** the same fill and line of a picture's shape. A picture frame (shape type 75) that states neither
  has neither, where any other shape has a white fill and a black line: 23884_defense.ppt has 63 such and LibreOffice draws
  each of them bare.
- **The line stands wholly outside the picture:** the white one of 60810.pptx's portraits, 15 pt wide, hides nothing of them
  in LibreOffice, and in Excel's print of dml1, round a square picture and one cut to an ellipse, `algn="in"` or not. It is
  drawn over the picture, since a viewer rounds a picture outward to whole pixels, which hid half of a line of 1 pt.
- **A crop** (`a:srcRect`, §20.1.8.55, "a negative percentage specifies an outset"): one that goes past the picture's edge
  leaves that room free, and the fill is seen there (54542_cropped_bitmap.pptx, and `cropFrom*` of 23884_defense.ppt's second
  slide). An EMF or WMF is cut as a photograph is; ours was squeezed whole into the frame (tdf149206.pptx).
- **Colours:** `a:biLevel` (§20.1.8.11) is white from the threshold up and black below it (tdf89928, both squares right);
  `a:duotone`, `a:grayscl`, `a:lum` and `a:biLevel` hold for a see-through picture, a cropped one, a turned one and a metafile.
  In a PDF/A the wash is in the samples, where they can be read; a JPEG keeps the veil.
- **A picture cut to an outline** (`p:pic` with a geometry of its own) is drawn as a shape filled with it, and turns and is
  mirrored with its frame, as in PowerPoint's thumbnail of mirrored-graphic.pptx (`turnedWithShape`). LibreOffice does the
  same (tdf134174.pptx too), though it lays level the picture that fills a `p:sp` or a `wps:wsp`: `ShapeFill.ofPicture`
  tells them apart under `'libreoffice'`.
- **The shadow of a see-through picture** is that of what is seen of it: tdf128596.pptx's ticks cast one each, as in
  LibreOffice. PDF has it as a soft mask, SVG as a filter over the picture.
- **HTML** writes the frame as the picture's own border, ground and shadow; it shows a picture whole and uncoloured, as before
  (cropped since, see the entry on crops in HTML).
  **A .docx** has them on the one `pic:pic`. Written as a shape and a picture, LibreOffice laid the shape over some pictures
  (60810.pptx's tenth slide), though the picture stood above it in `relativeHeight`.
- **SVG** left out every bitmap a metafile holds (tdf149206.pptx was an empty page).
- **Seen:** 29 decks of the corpus with such pictures and 6 .ppt, each changed page beside LibreOffice's and the thumbnail
  PowerPoint left, where there is one: none for the worse. The most changed: tdf128596 29.8 %, mirrored-graphic 13.8 %,
  23884_defense.ppt p2 11.8 %, tdf149206 8.7 %, tdf134174 7 %, 54542 3.3 %.
- **Losses gone:** the fill behind a picture, its line, its shadow, its negative crop, `a:lum`, `a:grayscl`, `a:biLevel` and
  `a:duotone`. **New:** a picture repeated in its frame (`a:tile`), a mirrored metafile, the shadow of a metafile, `a:clrChange`
  on a photograph (JPEG).
- **In the code** `src/pptx/picture-back.ts` makes the shape behind a picture (`ShapeBlock.behindPicture`),
  `src/core/drawingml/picture-frame.ts` says where in its frame a picture stands, `picture-colors.ts` recolours a metafile.
- **Open:** a compound line round a picture is
  drawn single. LibreOffice lays some panels over the pictures of a .docx made from 23884_defense.ppt (slides 2 and 18),
  as it did before.
- **Checks:** `tests/slide-pictures.test.ts` (new, 25 tests, 23 of which fail before).

### The fill of a slide's letters, the line round them and through them — 2026-12-23, reamkit 1.40.0 (v1 after 93e7830)

- **Change:** `a:rPr` (§21.1.2.3.9) is read for the fill of the letters whole: a colour and how far the page shows through it,
  a gradient of several colours, or none; for the line round them (`a:ln`); and for `strike`. A fill stated anywhere in the
  cascade replaces the one under it whole, its transparency and gradient with it. A bullet with a colour of its own is
  filled with that.
- **Where a gradient runs:** each line of letters shows the whole of it. Seen in the thumbnails PowerPoint saved with
  tdf114848.pptx (a title of two lines, each from the first colour to the last) and tdf125573_FontWorkScaleX.pptx (arched
  WordArt, yellow at the top of the letters and red at their foot). WordArt stretched onto its shape has the gradient
  over the shape's box, WordArt along a path over the box of its letters.
- **Measured in Excel's print of dml1** (24.12): the box is the whole line's, plain words and all; see "What Excel prints of
  shapes". A line round letters with no `w` has the 0.75 pt of a shape's; Excel prints 1 pt, but it rounds a letter's line to
  whole points.
- **Seen in PowerPoint's thumbnails:** `a:noFill` letters are not there (tdf118776.pptx) but for the line round them
  (keyframes.pptx), and an `a:ln` that names no fill draws no line (tdf114848.pptx).
- **Differences from LibreOffice kept on purpose** (the maintainer's decision, 23.12): letters with `a:noFill` and a line are
  hollow, where it paints them in the line's colour (keyframes.pptx, slide 28), and the line is as wide as the file says on
  small letters too, where it draws none (tdf114848.pptx, slide 2).
- **Under 'libreoffice'** letters outside WordArt have one colour and no line round them: the line's colour where it is less
  see-through than they are (keyframes.pptx, HowWeRefactor), else the fill's; of a gradient the first stop, or the second
  where there are more than two (tdf114848.pptx). LibreOffice draws WordArt with both its gradient and its line, and so do we.
- **In the code** `RunProperties.textGradient`; `src/layout/text-sweep.ts` says which box a gradient runs over, a PDF has it
  as a shading pattern, SVG as a rectangle seen through the letters, HTML as a background clipped to the text.
  `plainColor` is what LibreOffice makes of them (`libreoffice-letters.ts`).
- **Losses gone:** letters with a gradient, with no fill, with a line round them or through them. **Left or new:** a hatch or a
  picture in letters, a gradient that fades (as see-through all over), a line in more than one colour, a compound one, a
  wavy underline, `a:uLn`, and `strike="dblStrike"`, drawn as one line.
- **Open:** a `.docx` written from a deck has the stop nearest the gradient's middle for a colour, as before, and
  `w14:textFill` read from a `.docx` the mean of its stops.
- **Checks:** `tests/slide-letters.test.ts` (new, 16 tests) and 10 more in `tests/undrawn-losses.test.ts`.

### The line round WordArt's letters in SVG — 2026-12-23, reamkit 1.40.0 (v1 after 93e7830)

- **Change:** WordArt with a line round its letters is written as the outline of each letter as it stands on the page, with
  the line in the page's points. The letters were a `<use>` in a stretched group with `vector-effect="non-scaling-stroke"`,
  which a `<use>` does not hand to the path it stands for, so the line was stretched with the letter: at 1 pt it was as wide
  as the letter is tall, and the WordArt a blot.
- **Seen** in the SVG of WordWithAttachments.docx, fdo78663.docx and fdo79540.docx through WebKit: each is as the PDF has it
  now. The PDF had it right (ISO 32000-1 §9.3.6), and WordArt without a line is written as before.
- **Checks:** `tests/vml-word-art.test.ts` asks for the path and its width.

### Whose line a slide's shape has — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** the line comes as the fill does: what the shape states, then what its own style names (`a:lnRef`), then what
  its layout or master shape states. The prototype's went before the style's, so a master's `a:noFill` left customGeo's
  titles without their white line.
- **Counted:** 5 decks have a placeholder with such a style and no line of its own, 4 change: customGeo.pptx (19 slides),
  ShapeLineProperties, bnc904423 and aascu…cooper (one box each). Each has LibreOffice's line now, tdf160490 is as it was.
- **The ids of gradients in HTML** were `grad0`… in every drawing of a page, so the second shape took the first one's; that
  was put right with the shadows (5227d1f, `shape0g0`), and has a test now.
- **Checks:** two tests in `tests/pptx-slide.test.ts`; the first fails before.

### What a deck asks for and does not get is a loss — 2026-12-23, reamkit 1.40.0 (v1 after 722dd1e)

- **Change:** each kind of thing the slide readers skip is told once a deck, with the first slide that has it: of words, a
  shadow, glow, reflection, inner shadow, bevel or camera of their own, letters one under another (`wordArtVert`),
  `fontAlgn` other than the baseline where sizes differ, a fill of more than one colour, no fill, a line round the letters,
  a line through them and a wavy underline; of shapes, a hatch, a compound line and a line in a gradient or a hatch
  (drawn in the colour it comes to, where it was the theme's or black); of pictures, the recolourings, the fill behind,
  the line round, the effects, a negative crop, and one the file only links to or lacks; of tables, a cell's gradient,
  hatch or picture, its diagonals and bevel, and the table's effects; and a graphic of a kind Ream does not know.
- **No loss** for a glow, a soft edge or a blur of radius 0, nor for an effect in a colour of alpha 0: nothing of it shows.
- **In the code** `src/core/drawingml/undrawn.ts` has what each reader tells; `tellOnce` (`shape-losses.ts`) keeps one of a
  kind. The words of a sheet's shapes go through the same; a hatch and the lines are told of a .docx as well.
- **Not told, no file or no difference found:** `spcFirstLastPara` (3 decks), `vertOverflow`, the joins of a line (13 decks
  say round), a gradient's `tileRect` and `flip`, `algn="in"` of a line, a group's own effects, a cell's `anchorCtr`.
- **Counted by reading the 2259 Office files of the corpus:** 35 decks and 5 Word files that told of no loss tell of one now
  (`strict` refuses those), 43 decks tell of a new one, and shape-blur-effect.pptx no longer tells of a glow that states no radius.
  The most frequent: the shadow of words (12 decks), a line in a gradient, the line round a picture and the fill
  behind one (6 each).
- **Checks:** `tests/undrawn-losses.test.ts` (new, 24 tests).

### The baseline of a slide's line — 2026-12-23, reamkit 1.40.0 (v1 after ee57978)

- **Change:** a slide's words stand on the baseline PowerPoint gives them, by one function, `slideBaseline`
  (`src/core/fonts/slide-face-lines.ts`), for a `.pptx`, a `.ppt` and whatever else is set as a slide's text.
  - A line is 1.2 times the size of its words, as it was, and is parted over and under the baseline as the face's Windows
    cell is (`OS/2` `usWinAscent` to `usWinDescent`): Calibri's baseline is 0.936 of the size under the line's top, Arial's
    0.972, Times New Roman's 0.966. It was one size under it whatever the face, 6 pt too low for Calibri of 96 pt.
  - A line spaced over 100%, or in points, has a quarter of its height under the baseline, whatever the face, the first
    line of a text too. All that a spacing adds stood under the words.
  - Under 100% what is cut is cut over the words, as it was, until a quarter is left under them: in Calibri from 88% down.
  - Of several faces or sizes on a line the one highest over the baseline counts. A bullet counts for nothing.
  - A face not known by name is parted as the face that draws it, and one that is not there as 5 to 1.
- **Measured, spaced lines and mixed ones:** Office's drawing engine in Word for Mac, our probe cvb15, forty boxes of a
  locked canvas: Calibri, Arial, Times New Roman and Verdana at 50 to 200%, 30 and 72 pt, at the head, the centre and the
  foot. The rule is within 0.3 pt of all lines of 40 pt hung from the top.
  Bold, italic and both stand where the regular face does, at 100 and 150%, alone and beside it (cvb16, the same four faces).
- **Measured, PowerPoint:** the 256-pixel pictures it leaves in its files (`docProps/thumbnail.jpeg`), 105 lines found in
  them both before and after, as shares of the size: the median stood 0.039 too low and stands 0.011 too high, the mean
  distance goes from 0.059 to 0.042, 63 lines are nearer and 22 further. The 31 lines of 12 pixels and more show it best:
  0.055 too low, now 0.009 too high, and 0.056 to 0.026; 20 nearer, 3 further. Thirteen titles at 90% are 0.05 of a pixel
  off. Further are decks made on a Mac, whose Calibri is another, and lines
  of a few pixels, bold ones among them, a third of a pixel off like the regular ones.
- **The height of a text** is that of its lines, the last one's too, spaced or not: boxes PowerPoint made as high as their
  words (`a:spAutoFit`) are that high at 60 and 150% (n83889.pptx, 60810.pptx, a deck of ubc.ca). The canvas in Word leaves the last
  line all the face has under the baseline instead, so there a text at the foot of its box does not move with its spacing.
- **Inferred for PowerPoint:** the quarter of lines in points; the depth of the first line at 110 to 125%.
- **LibreOffice** sets each face on its own line. The page under `'libreoffice'` goes by the faces already and does not
  change (48 decks looked at). Under the default profile the words of 251 decks stand 2.16 pt from LibreOffice's in the
  mean, 1.90 before.
- **Counted:** 485 of the 496 decks change, none its page count.
- **Not done:** a chart's title stands 0.098 of its size lower in PowerPoint. A canvas in a Word document keeps Word's own lines
  at a spacing over 100%, where Word's engine has the quarter.
- **Skills, docs:** `guides/scope.md` says it of a deck's text boxes; no skill speaks of a slide's lines.
- **Checks:** `tests/slide-baselines.test.ts`.

### Turned text in a slide's merged cell — 2026-12-23, reamkit 1.40.0 (v1 after ee57978)

- **Change:** text on its side in a cell of a slide's table is broken at the height the cell comes to have, over all the
  rows it is merged over and as high as their other cells make them. It was broken at the height the file states for its
  first row, so the turned words of table_test2.pptx ("erat, sed diam voluptua…"), in a cell over three rows, stood in nine
  lines that ran over the cell beside them; they stand in five inside their own.
- **Inferred** from PowerPoint's rule for a cell of one row (probes i8p and i8r). No picture it leaves in a file shows a
  merged one, and LibreOffice makes the rows higher until the words need two lines.
- **Counted:** one of the 496 decks changes.
- **Not done:** letters stacked one under another (`wordArtVert`) still break at the stated heights.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/pptx-slide.test.ts`, "breaks turned text at the height its rows come to have".

### What a slide's autofit takes off its lines — 2026-12-23, reamkit 1.40.0 (v1 after 05d0fd6)

- **Change:** `a:normAutofit @lnSpcReduction` is subtracted from a spacing stated in percent and leaves one in points
  as it is: 90 % less 20 % is 70 %. Ream multiplied (72 %), and made a percentage of an exact spacing too.
- **Evidence:** the standard's text for the attribute (the SDK's `NormalAutoFit` page, which names no section) says
  both. PowerPoint's own thumbnails: 3columns.pptx, 15 pt at 90 % less 20 %, has its lines 12.61 pt apart (70 % is
  12.62, 72 % is 12.98); pptx2svg.pptx keeps lines of exactly 20 pt 20.1 pt apart under a reduction of 10 %.
- **LibreOffice multiplies** (12.95 pt in 3columns), and `layoutProfile: 'libreoffice'` still does: the text says what
  was taken off (`ShapeTextBody.lineReduction`) and the layout undoes it. An exact spacing it keeps there too.
- **Skills:** none; no option changes. **Docs:** scope.md says nothing of it.
- **Counted:** 7 of the 17 corpus files that state a reduction change, 6 visibly: 3columns.pptx breaks its columns where
  PowerPoint does, pptx2svg.pptx no longer runs over the shapes below it, and customGeo.pptx, at.ecodesign…pptx,
  GeomLec1.pptx and tdf120028.pptx move by a point or two a line.
- **Checks:** `tests/pptx-slide.test.ts` (a test extended) and `tests/text-columns.test.ts` (one more); both fail before.

### The text of a shape in columns — 2026-12-23, reamkit 1.40.0 (v1 after 4439a0c)

- **The question:** `a:bodyPr @numCol`, `@spcCol` and `@rtlCol` (§21.1.2.1.1) were not read, and nothing said so: the
  text ran across the whole box and out at its foot.
- **The rule** (`fillColumns` and `textColumnsOf` in `src/layout/styled-layout.ts`): the columns are of one width, what
  `spcCol` leaves of the box between its insets; each takes the lines whose whole height stands above the foot of the
  text area, and the last whatever is left. The space after a column's last line is not carried over. Measured in the
  thumbnails PowerPoint saved in 3columns.pptx (three columns, 17 lines, 17 and 14: the 17th stands with 0.2 pt to
  spare) and multicol.pptx; LibreOffice does the same.
- **Where from:** the shape, then its layout's placeholder, then the master's, each attribute by itself. multicol and
  tdf140852.pptx state them in the layout alone. A text box of a sheet has them by the same reader.
- **Inferred, no file asks:** a box is anchored by its deepest column; a box that fits its text (`a:spAutoFit`) keeps
  the height it states; text on its side has its columns along the box; text that does not wrap, WordArt and a chain
  have none.
- **To HTML** the browser fills CSS columns, from the top whatever the anchor. **To .docx** the attributes are written
  and a loss told (`text`, `degraded`): Word has no such setting for a text box and is taken to set one column, as
  LibreOffice does with what we write. A .docx that states them is read as one column, without a loss.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Counted:** the four corpus files that state columns, 3columns, multicol, tdf120028 and tdf140852.pptx; the last has
  too little text for a second one. No old `.ppt`, `.doc` or `.xls` of the corpus states them.
- **Open:** the columns of a `.ppt` (OfficeArt's `ccol` and `dzColMargin`), which no file here has.
- **Checks:** `tests/text-columns.test.ts` (new, eight tests, all fail on the old code).

### Picture bullets of slides — 2026-12-23, reamkit 1.40.0 (v1 after 4439a0c)

- **The question:** a paragraph led by a picture (`a:buBlip`, §21.1.2.4.2; its records in a `.ppt`) showed no bullet
  at all in a `.pptx`, and in a `.ppt` the character stated beside the picture.
- **The rule** (`src/core/drawingml/picture-bullet.ts`): the picture is as tall as 0.7 of the size a character would
  have in its place (the words' own, by `a:buSzPct` or `a:buSzPts`), keeps its proportions, and stands on the baseline.
  The words begin where they do after a character, and the line is no taller for it. Measured in the thumbnails
  PowerPoint saved in tdf114913.pptx (19.6 pt before words of 28) and tdf138148.pptx, to within half a point.
  LibreOffice has the same size, and centres the picture on the line, about a point higher. Inferred: the proportions
  of a picture that is not square, and the size in a `.ppt` (0.7 of `bulletSize`). There LibreOffice draws one size
  before words of 20, 24 and 28 points, by its own way with a master's bullet, and larger than Ream's.
- **Where from:** the slide, its text box's own list, the layout and the master, each by its own relationships; a table
  cell; a drawing of SmartArt; the shapes of a sheet. A picture that cannot be read is a dot and a loss (`images`,
  `degraded`), told only where it would lead a paragraph.
- **In a `.ppt`** ([MS-PPT]) it is in the tags PowerPoint 2000 added under the name `___PPT9`: the pictures in the
  document's `BlipCollection9Container` (§2.9.72), a master's by level in `TextMasterStyle9Atom` (§2.9.37), a text's
  own in `StyleTextProp9Atom` (§2.9.67), in the shape's tags or, for a text of the slide list, in the document's
  `OutlineTextProps9Container` (§2.9.60). An entry of the last two is for a stretch of runs with one `pp9rt`.
  - A level takes no picture from the one above it: 37625.ppt states one at its first level alone, and LibreOffice draws
    the others' characters. The master's picture stands even where the paragraph states a character (62 paragraphs).
  - Numbers a `.ppt` counts itself (`fBulletHasAutoNumber`, no corpus file): see "The numbers of a slide's list".
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Counted:** 5 of the 31 corpus files with such a bullet, or a `.ppt`, change: tdf114913, tdf138148, tdf90626 and
  customGeo.pptx (slide 42), and 15 of the 29 slides of 37625.ppt. Every one now has LibreOffice's pictures. KEY02,
  aptia and tablescale.pptx state pictures no text of theirs uses, in LibreOffice too. Three `.ppt` LibreOffice wrote from
  the decks above are drawn as the decks are.
- **Open:** a SmartArt laid out here (`src/core/drawingml/diagram/`) draws a dot for a node's picture bullet, no file has one.
- **Checks:** `tests/picture-bullets.test.ts` (new, thirteen tests, twelve fail on the old code; the other compares
  the height of lines) and a case of `tests/diagram-pictures.test.ts`.

### Shadows a slide's shapes have from the theme — 2026-12-23, reamkit 1.40.0 (v1 after d57a4f2)

- **Change:** a shape, a line and a connector of a .pptx cast the shadow their style names: `a:effectRef` (§20.1.4.2.8)
  is a place in the theme's `a:effectStyleLst`, counted from 1, and its colour stands for `phClr` there. A .docx and an
  .xlsx had it so; the deck's reader took the shape's own `a:effectLst` and its prototype's, and no other.
- **The order** is that of a fill: the shape's own list, and an empty one says "none"; then the style's; then the layout
  or master shape's. A reference to 0, to an empty style or to one the theme does not have says nothing. An empty
  list of its own beside a reference (41 shapes and 12 diagram nodes of the corpus decks) kept a shadow in a .docx
  and an .xlsx; the three read it alike now. That PowerPoint does so is inferred: from the rule of §20.1.4.2 that what
  a shape states goes over its style, and from LibreOffice's page.
- **A loss** now, `shapes`, `dropped`, one for each kind in a file: a glow, a reflection, a soft edge, an inner shadow, a
  preset shadow, a blur, a fill overlay, a bevel or depth, and a 3-D camera that does not look from the front. None was
  told, and the theme's third style mostly has a bevel. 28 corpus files say one, 25 of them had no loss before, so
  `strict` refuses those now. A bevel of no width and a camera turned by nothing are none.
- **In the code** `src/core/drawingml/shape-effects.ts` reads the effects of a shape for the three formats;
  `ShapeBlock.undrawnEffects` holds what is not drawn.
- **Open:** a group's own `a:effectLst` (`p:grpSpPr`) is not read.
- **Counted:** 19 decks have such a shape and ten of them change, all to the eye: keyframes.pptx (28 slides), customGeo.pptx
  (36), 54542_cropped_bitmap, tdf114848, tdf114845_rotateShape, lineStyle, tdf154858, tdf152335, pptx2svg and tdf123684.
  Every new shadow stands where LibreOffice has one. No Word file and no workbook changes.
- **Checks:** `tests/shape-effects.test.ts` (new, six tests).

### What of a shape casts a shadow, how dark and how soft — 2026-12-23, reamkit 1.40.0 (v1 after 81d2710)

- **Change:** an `a:outerShdw` (§20.1.8.45) is the shadow of what is painted: of the line alone where nothing is
  filled, of the fill and the line round it where both are, as faint as a see-through fill or line is itself. Ream cast
  the whole box, solid, whatever the shape painted: a grey slab over half of bnc862510_5.pptx, a grey field under
  every unfilled box of customGeo.pptx. `sx`, `sy`, `kx`, `ky`, `algn` and `rotWithShape` are read, drawn and written
  back to a .docx; they were read nowhere.
- **Measured** in Excel for Mac (our probes shd1 and shd2, 62 shapes) and in Word for Mac (page 6 of spt1):
  - A line and its heads cast one shadow; the gaps of a dashed line show in it. Where the line lies over the fill the
    two are no darker than one. A gradient whose stops fade casts a shadow that fades.
  - The faces of a preset cast one shadow together (cube, can, smileyFace, bevel, the brackets of bracketPair). The line
    of a callout beside its box casts its own, darker where the two overlap.
  - It turns and is mirrored with the shape, its direction too, unless `rotWithShape="0"`. It is scaled and skewed about
    the point `algn` names of the box round all there is to see, half the line counted in; about the middle of the foot
    where the file names none.
  - A shape with neither a fill nor a line casts the shadow of its words.
  - The soft edge is a Gaussian of 0.338 `blurRad` in Word. Excel's print has 1.375, 300 / 72 times as much: it counts
    the radius in the printer's dots and draws the picture at 72 to the inch. Ream goes by Word's.
- **In the code** `castShadow` and `shadowParts` (`src/core/drawingml/shape-shadow.ts`) say what casts and where it falls,
  for the PDF, SVG, HTML and PDF/A-1 alike. An SVG and HTML soften with an `feGaussianBlur`, of half `blurRad` before.
  A PDF draws a hard shadow as what casts it, through a transparency group where that is more than one piece; a soft one is
  a picture in greys (`silhouette.ts`, `shadow-drawing.ts`), as in Office's own PDFs. It was a stack of up to twelve
  outlines, each larger than the one before. In PDF/A-1 the same picture is looked up in the colours it makes with the
  one it falls on, or cut into dots.
- **HTML** gave the first gradient of every shape the name `grad0`: on a page with several, all but the first took its
  colours. Each has a name of its own.
- **A loss** now, `shapes`, `dropped`: the shadow of the words of a shape with no fill and no line (27 shapes in 6 corpus
  decks; LibreOffice draws it, softened).
- **Open:** a shadow stated for letters themselves (`a:effectLst` in `a:rPr`, 280 runs in 12 decks) is not drawn, nor told.
  Excel and Word round the
  corners of a line that states no join; Ream points them, in the shadow as in the line.
- **Counted:** of 496 decks, 1133 Word files and 654 workbooks 31 change, 28 to the eye: 18 decks, 12 Word files and one
  workbook. Every one is nearer to LibreOffice's page, but for tdf114848.pptx, slide 3, whose skewed shadow
  LibreOffice leaves out. All 31 pass veraPDF as PDF/A-1b and PDF/A-2b. Poppler, MuPDF and Quartz draw them alike.
- **Checks:** `tests/shape-shadow.test.ts` (new, twelve tests), and cases of `tests/floats.test.ts`,
  `tests/pdfa-1-transparency.test.ts` and `tests/docx-writer.test.ts`.

### Slanted gradients — 2026-12-23, reamkit 1.39.0 (v1 after 8836ddb)

- **Change:** `a:lin/@scaled` (§20.1.8.41) and `a:gradFill/@rotWithShape` (§20.1.8.33) are followed. Ream read
  neither: every angle was taken as it stands, and every gradient turned with its shape. An SVG and HTML went by
  neither rule, but skewed a slanted gradient with its box.
- **Measured** in Word and Excel for Mac (probe grd18, 80 boxes, the same in both prints within half a degree):
  with `scaled="1"` the angle is that of the box pressed into a square, so at 45° the middle colour runs through
  the other two corners; 45° in a box of 110 × 50 runs to 65.6° and in one of 50 × 110 to 24.4°. `scaled="0"` and
  no word are the angle on the page. Either way the first and the last colour reach two opposite corners.
  The standard's words can be read as the vector itself stretched with the box, which is not what they draw.
- **`rotWithShape="0"`, measured:** the gradient lies in the upright box round the turned shape, by that box's
  proportions, and is neither turned nor mirrored. Left out, it turns.
- **PowerPoint,** in the pictures it saved: tdf105739 (15) is 1.35 of 255 off on average, 8.26 before; in
  tdf125551 (14, Mac), whose arrows say `rotWithShape="0"` and are turned a quarter, the arrows are 9.8 off where
  they changed, 23.3 before.
- **VML** is always scaled: Word's print of grd15's boxes of 100 × 80 at 45° runs to 51.3°, ten turned and mirrored
  ones as well. Beside a DrawingML gradient with `scaled="0"` Word writes `o:fill type="gradientUnscaled"`
  (§14.2.2.13) into the VML twin (fdo65295.docx), and none beside `scaled="1"`; so it is read. That a page's
  background goes by the page's proportions is taken from the shapes.
- **.ppt and .doc:** type 7 is scaled ([MS-ODRAW] §2.4.11, and Word's print of a .doc); it is what the corpus' files
  state. Type 4 is not, by the standard's words only.
- **In the code** `gradientAxis` says where a gradient runs, for the PDF, SVG, HTML and PDF/A-1's dots alike; the
  model keeps `scaled` and `heldToPage` as the file has them, and a .docx gets them back (`scaled="1"` was written
  for every one). A circle in an SVG and in HTML reaches half the diagonal, as in the PDF.
- **LibreOffice** takes every angle as it stands, and so does `layoutProfile: 'libreoffice'`. It also mirrors a
  gradient with its shape where `rotWithShape="0"`, and ends one of a turned shape a little past the corners; that is
  not copied.
- **Open:** a sweep with `rotWithShape="0"` in a turned shape turns with it; no corpus file's page shows one. An SVG
  has no sweep in rectangles, and draws an ellipse.
- **Skills, docs:** `scope.md`, graphics.
- **Checks:** `tests/gradient-axis.test.ts` (new, eleven tests) with the prints' numbers; Ream's own PDF, SVG, HTML
  and PDF/A-1 of grd18 match Word's print in all 80 boxes; the PDF matched it in 27 before. Of 496 corpus decks
  seven change to the eye (every slide of 23884_defense by its ground), of 1133 Word files the two of tdf126533, of
  654 workbooks none; 23 more files differ in the last digit of a number. All 32 and 28 more with gradients pass
  veraPDF as PDF/A-1b and PDF/A-2b.

### Two colours of a DrawingML gradient — 2026-12-23, reamkit 1.39.0 (v1 after 7b88d41)

- **Change:** an `a:gradFill` (§20.1.8.33) of two colours is drawn on the curve Office mixes them on, as the
  gradients of .ppt, .doc and VML are since db3aaef. Ream mixed them evenly: halfway from black to white it had 80
  where Word, Excel and PowerPoint have BC. Shapes of a .docx, a slide and a sheet, the ground of a slide, and a
  diagram, which goes through the same parser.
- **Which ones, measured** in Word and Excel for Mac (probe grd17, the same 52 boxes in a .docx and an .xlsx, 20 of
  them for this): two stops, at 0 and 100 %; and three, at both ends and anywhere between, whose first and last are
  the same. All else is even: a stop at 90, 99 or 10 %, three colours, a colour stated twice, four stops, five.
- **PowerPoint** is seen in the pictures it saved in its files, Ream's first slide against them where the change
  shows, mean distance of 255: tdf105739 (PowerPoint 15) 33.0 before and 8.3 now, tdf109187 (16) 28.6 and 5.5,
  tdf154858 (16) 20.9 and 5.1, smartart-simple (16, Mac) 21.4 and 8.5, tdf114845_rotateShape (14, Mac) 19.8 and 8.3,
  tdf125551 (14, Mac) 17.6 and 11.9. **Not so** in 45541_Header, 45541_Footer and 45545_Comment (12, decks made in
  an older one): 15.2 before, 18.1 now. There the light is mixed along sin²(πt/2), 0.6 off, as in the picture in
  41246-2.ppt. Whether PowerPoint 2007 drew it so or kept an older picture is not known; today's Office is followed.
- **Transparency** runs evenly from stop to stop while the colours follow the curve: measured on the sweep in
  rectangles, the one kind both print see-through. Both print the other kinds opaque, whatever their stops say; the
  file's word is kept there. PowerPoint's rule for it is not measured.
- **In the model** a gradient keeps the file's own stops, and `ShapeGradient.mix` says how they are mixed.
  `drawnGradient` makes the stops a renderer mixes evenly, eight pieces to a pair of colours, so a PDF, an SVG and
  a browser agree. Under `layoutProfile: 'libreoffice'` it is even, now for .ppt, .doc and VML too.
- **Written back:** a .docx gets the file's own two or three stops. Two colours that run evenly, from a PDF or a
  VML list, get a third stop between them, or Word would curve them.
- **SVG and HTML** draw a stop's transparency (`stop-opacity`); they had drawn such a gradient opaque, or as faint
  as its strongest stop. HTML draws the one transparency of a gradient fill as well.
- **Not touched:** the gradient of a chart's fills, a table cell of a slide, and slide or WordArt text is one flat
  colour, so no curve shows there. Measured and not built: a circle out of a corner reaches the far edges (we stop
  half a diagonal away), and `a:fillToRect` with an area is one flat colour inside it.
- **Skills, docs:** `scope.md`, graphics.
- **Checks:** `tests/office-shade.test.ts`, `tests/gradient-fill.test.ts` and `tests/vml-gradient.test.ts` (eight
  cases fail before). Of 496 corpus decks 16 change, 45 slides; of 1133 Word files five, a page each; of 654
  workbooks two, three pages. LibreOffice mixes evenly, so all of them move away from its pages. The changed files
  and 33 more with gradients pass veraPDF as PDF/A-1b and PDF/A-2b.

### Hebrew and Arabic text on slides — 2026-12-23, reamkit 1.39.0 (v1 after 7844b76)

- **Change:** the letters of a complex script (Hebrew, Arabic, Thai, the scripts of India) on a slide, in a
  sheet's shape and in a diagram are set in the face the run names for them, `a:cs` (§21.1.2.3.1), layer over
  layer like its other faces. They were set in the Latin one. The run is split where the script changes; a blank
  or a point goes with the letters before it, at the run's start with the ones after.
- **The theme's** `+mj-cs` and `+mn-cs` are empty in every Office theme, which names a face for each script
  beside them (`<a:font script="Hebr" typeface="Times New Roman"/>`): the letter's own script says which.
  Nothing named leaves the Latin face.
- **Evidence:** the picture PowerPoint for Windows saved in tdf98603.pptx, one of two corpus decks with such
  text. Its Hebrew title (72 pt, theme Calibri Light, `Hebr` Times New Roman) is in a serif on one line; Ream
  had it in a sans on two, and has it as the picture now.
- **David, FrankRuehl and Narkisim** are set in Tinos, not Arimo, in every format: their letters have serifs.
  David's Hebrew is 4 % narrower than Tinos' and 13 % than Arimo's (Office's own david.ttf; the other two are
  not on this computer).
- **Assumed:** that the letters choose the theme's face and not the run's `lang`; that a European digit in a
  Hebrew or Arabic run keeps the Latin face; how blanks and points between two scripts are shared out.
- **Open:** a run whose `lang` is Hebrew, in a paragraph that reads left to right, has its quotation marks set
  as in right-to-left text in that same picture ("…" opens at the right); Ream orders by the letters alone and
  has them the other way round, as LibreOffice does. One picture; a PowerPoint readout should settle it. A
  `.ppt`'s complex-script face (`csFontRef`, [MS-PPT] TextCFException10) is not read; none of the 12 has such
  text.
- **Corrected here:** an outline takes room from the insets in PowerPoint 97–2003 only. In 13 outlined boxes of
  .pptx decks that PowerPoint 2007 and later fitted to their text (lines of 0.75 to 3 pt), the height is that of
  a plain box to the EMU. Ream gives the outline no room.
- **Skills, docs:** `scope.md`, `supply-fonts`.
- **Checks:** `tests/slide-complex-scripts.test.ts` (new, seven tests; six fail before). Of 496 corpus decks one
  changes and none of 106 sample workbooks. Of 1133 Word files tdf129659.docx does: its notes, in David, stand
  in a serif as in LibreOffice.

### Gradients in VML — 2026-12-23, reamkit 1.39.0 (v1 after db3aaef)

- **Change:** the gradient of a VML shape or of a page's background (`v:fill`, §14.1.2.5) is read by the rule of
  the entry below, which was measured on VML. A fill that states no `focus` begins with `color2`, and began with
  the shape's own colour; a list of colours changes round under a negative angle; `angle` counts against the
  clock, and counted with it; a shape's turn leaves the shade where the page has it unless `rotate="t"`; a sweep
  starts from `focusposition` (the top left corner where none is stated), and from the corner `angle` named
  before; it grows in ellipses in a round shape, but for `o:fill type="gradientCenter"`.
- **`color2`** may be made of the shape's own colours: `fill darken(118)`, `line lighten(51)`. Word follows
  darken, lighten, add, subtract and invert, and takes the named colour as it is for `reversesubtract`,
  `blackwhite` and `gray` (grd15b). None, or `none`, is white. Such a fill was drawn flat.
- **Written back:** a page's background goes into a .docx by the same rule turned round. It was written with no
  `focus`, which Word draws from the last colour to the first. Two colours mixed on Office's curve are named
  alone; any other gradient is listed in `colors`, which Word mixes evenly (measured on lists of three and more,
  taken for two).
- **Not measured, or left:** Word for Mac prints such a fill opaque whatever `opacity` and `o:opacity2` say, as
  Ream does. A positive `focussize`, which leaves a box of the first colour in the middle, is drawn from its
  middle; no corpus file has one. WordArt still takes one colour, the mean of its gradient; that mean goes by
  the curve now.
- **DrawingML** was left mixed evenly by this change; see "Two colours of a DrawingML gradient".
- **Skills, docs:** `scope.md`, text boxes of a .docx.
- **Checks:** `tests/vml-gradient.test.ts` (new, six tests, all fail before), `tests/vml-word-art.test.ts` (the
  mean). Of 1133 corpus Word files six change; the two of tdf126533 now run the way LibreOffice's do. None of the
  106 sample workbooks changes.

### The shaded fills of old decks and documents — 2026-12-23, reamkit 1.39.0 (v1 after 334cd44)

- **Change:** a shaded fill of a .ppt or a .doc runs the way Office draws it. 41246-2.ppt's title slide went
  from white to teal and goes from teal to white; the rules under 2cade576….ppt's titles faded at both ends and
  are solid; 23884_defense's backgrounds are lighter between their two blues.
- **Direction and focus, measured in Word** (probes grd15 and grd15b, 170 VML boxes; the same properties under
  their VML names). `fillAngle` counts from downwards, against the clock. The last colour stands at `fillFocus`
  and the first at both ends, so a shade that states no focus BEGINS with its last colour; under a negative focus
  the first stands at 1 + focus and the last at the ends; under a negative angle the two change places, so -90 is
  not 270. A shade out of a point (types 5 and 6) starts at `fillToLeft`…`fillToBottom`, the top left corner
  where nothing is stated, is folded alike, and takes no notice of its angle.
- **In the binary:** Word prints LibreOffice's .doc of grd15b as it prints the .docx, and Ream draws all 68 of
  its boxes the same way round. LibreOffice rewrites the angles, so this checks the reading of negative ones and
  of types 5 to 7, not that Word's own .doc says what its .docx does. In PowerPoint the picture saved in 41246-2
  has focus 100, the one in 2cade576 an angle of -90 with a focus of 50.
- **Mixing, measured:** each channel goes from its lower value to its higher along sRGB's encoding of sin²(πt/2),
  within 2 of 255 in Word's print. Word does so whatever `method` says; `fillShadeType` is therefore not read.
  Today's PowerPoint for Windows mixes two stops of a .pptx the same way (the picture it saved in tdf105739.pptx,
  red to green, 1.2 of 255 off on average). An older one did not: in the picture saved in 41246-2.ppt the light is
  mixed along sin²(πt/2), not each channel, so its teal is up to 27 of 255 darker than ours half way. A .ppt is
  drawn as today's Office draws it, which is taken from these two and not seen on a .ppt. In eight straight pieces.
- **Reach:** a sweep in rectangles reaches its last colour at the edge on every side of the point it starts from
  (grd15b, and `a:path path="rect"` in grd16). It reached it half a box away, which LibreOffice does: of the
  corpus, fill.docx's page. In a round shape the contours of type 6 are ellipses.
- **Colours:** a colour given by another colour of the shape and a change ([MS-ODRAW] §2.2.2) is read; three
  corpus shades have one.
- **Not measured:** a focus of ±25 or ±75 goes by the standard's words. Word for Mac prints it in uneven bands;
  no corpus file states one. Not read: `fillShadeColors`, `fillBackOpacity`, a rectangle a shade starts from (its
  middle is taken).
- **Differs from LibreOffice:** the red of 23884_defense slide 3's "Atmosphere" is at its ends and not in its
  middle: a type 6 shade with a focus of 100, whose first colour, grey, Word puts at the point it starts from.
- **Skills, docs:** `scope.md`, .ppt shapes and .doc shapes.
- **Checks:** `tests/office-shade.test.ts` (new), `tests/ppt-reader.test.ts`, `tests/doc-reader.test.ts`,
  `tests/gradient-fill.test.ts` (seven cases fail before). Of 496 corpus decks three change, of 1133 Word files
  one (fill.docx), of the 12 .doc none.

### The digit and the space of a sheet's normal font — 2026-12-23, reamkit 1.39.0 (v1 after abdd03a)

- **Change:** the digit a sheet's columns are counted in is Calibri's own, 1038 of 2048, where the table had 1063: at
  11 pt the unit stays 7 px, at 16 and 22 pt it is a pixel less (10 and 14). Verdana's is 1302, and DejaVu Sans,
  which shared its entry, has its own digit (1303) and its own space (651, not 720), which an indent is counted in.
- **Source:** `hmtx` of the fonts that come with Office for Mac (Calibri in four styles, Arial, Times New Roman,
  Tahoma, Verdana) and with LibreOffice (Carlito, DejaVu Sans, Liberation). The other entries agree, and Calibri's
  space (463) too.
- **Guidance:** none; no SKILL.md or scope.md names a digit's width.
- **Checks:** `tests/xlsx-geometry.test.ts`. None of the 654 corpus sheets changes: no .xlsx among them has a normal
  style in Calibri at a size where the pixel moves.

### Turned text in a cell of a sheet — 2026-12-23, reamkit 1.39.0 (v1 after 334cd44)

- **Change:** a cell with a `textRotation` is set as Excel sets it. Every turn, 90 degrees and 30 alike, had
  stood letter under letter. Now 1 to 90 turns the text up, 91 to 180 turns it down (a quarter at 180), and
  255 alone stacks it, one text in each case, in PDF, SVG and HTML.
- **Measured** in Excel for Mac's own PDF, on our probes trA to trD (`.git/wip-wsym/tr/mk.py` writes them):
  - _Place._ The box of the turned text keeps 2 px from every side of the cell and is aligned by it. With no
    horizontal alignment stated the angle decides, for a number as for a word: right at 90 and between 0 and
    -90, left at -90 and between 0 and 90, the middle in a stack. The start of 96 texts comes out within 1.6 px
    of Excel's, which rounds to whole ones.
  - _Lines._ Wrapped lines of a slant begin on one level, each its height over sin(a) along from the last. At a
    quarter turn they stand side by side, and vertical alignment is the side their ends keep to.
  - _Row height._ A row that states none grows to the text. A quarter turn or a stack that wraps there breaks
    as short as its lines still fit abreast. A merge never makes its rows taller.
  - _Too long for the row._ Text keeps its foot, and its top when it reads straight down. A quarter turn and a
    stack are cut at the cell. A slant is cut at the row's top and foot and runs on over the cells beside it,
    whatever they hold.
  - _Numbers_ never wrap. A General one is narrowed to the length the row's height leaves it, any other shows
    `#`, in the middle of the cell. Excel's PDF sets its rows a third taller against its fonts than they are, so
    how many digits it kept there does not carry over; that it narrows by the height does.
  - _Leaning._ A cell with a ground or a rule leans with its slanted text: its ground, its two sides and its top
    go with the slope, over the grounds of upright neighbours and under every text. Upright rules and gridlines
    under the slope are left out. Between two such cells the later one's slope is drawn, and at equal weight the
    earlier one's rule. A merged cell stays upright.
- **Not followed:** wrapped slanted text in a row that states no height. Excel leaves the row a line high and
  scatters letters over it; Ream sets one line and grows the row.
- **Stacks on slides** stand closer too. Arimo's Windows cell is 1.432 of its size where Arial's is 1.117, so a
  stack in Arial 14 had slots of 23.4 pt and has 18.25 now (Excel sets Arial 10 at 13.03 pt).
- **Text layer:** a stack reads as its words, and a slanted line has an `/ActualText` for each word: poppler had
  read "D A T A" and single letters.
- **Formats:** HTML sets wrapped text on one line where it slants or its row states no height, and cuts a number
  where the page shows `#`. A Word table turns a cell by a quarter only; other text is level there, reported as
  a loss.
- **Skills, docs:** `scope.md`, cell formatting. No SKILL.md names cell rotation.
- **Checks:** `tests/turned-cell.test.ts` (35 tests, among them 108 places read from Excel's PDF; 46 changed lines of the
  code each fail one). Of 654 corpus sheets six look different: forum-mso-en4-134670.xlsx (35 column heads; 89
  pages are 87, as in LibreOffice), 47737, 49273, tdf119292, tdf120168 and FormulaEvalTestData_Copy.xlsx, each
  as LibreOffice places it. Four more change in the text layer alone. Of 496 decks and 1156 Word files none looks
  different; in ten the text layer alone changes.
- **Open:** two upright cells that share an edge at equal weight: Excel draws the earlier one's rule, Ream the
  later one's.

### A word too wide in a stand-in for its font, on a slide — 2026-12-23, reamkit 1.39.0 (v1 after da54a4f)

- **Change:** a word on a slide that is set in a stand-in for its font may stand up to a tenth past its line
  before it is cut. It is our face that does not fit then, not the author's. "9/10" of n862510_4.pptx, in Segoe
  UI Light, is 1.6 % too wide in Arimo: the entry below cut it, and its "0" stood white on white under its black
  box. A font that is given, or that we have at the same widths (a metric twin; Arimo squeezed to Arial Narrow;
  Cousine to Consolas, Lucida Console and Lucida Sans Typewriter), is cut at its line as before. So is every
  word under `'libreoffice'`: LibreOffice cuts by the face it has.
- **The tenth is ours, not PowerPoint's.** It comes from how wide our stand-ins set the 6 329 words of the corpus'
  decks against the 462 faces of a Mac with Office that have no metric twin (`.git/wip-fn-band` has the script,
  `standin.mts`). Half of the faces come out wider in ours, 81 % by no more than a tenth. In the text faces the
  decks name, 95 % of the words are wider by at most 7 % (Aptos, Tahoma), 9 % (Trebuchet MS, Segoe UI Symbol),
  11 % (Franklin Gothic Book), 13 % (Corbel, Candara) and 19 % (Gill Sans MT).
- **Cost:** in a font wider than its stand-in (Verdana's words are 13 % wider than Arimo's) a word may stand past
  its line that PowerPoint cuts, as it did before the entry below.
- **Skills, docs:** `scope.md`, typography.
- **Checks:** `tests/slide-long-words.test.ts` (one new test, fails before). Of 496 corpus decks two change:
  n862510_4.pptx, and keyframes.pptx, whose "Assalamu'alaikum…" is whole again in a stand-in for a brush script.
  None of the 106 sample workbooks changes.

### A word wider than its line on a slide — 2026-12-23, reamkit 1.39.0 (v1 after 1a49e11)

- **Change:** a word wider than its line is cut after the last character that fits, in a shape as in a table
  cell, in a `.pptx` and a `.ppt`, in every profile. In a shape it stood up to a tenth past its line, and a
  short one any distance: "SUPPORT" on slide 22 of aascu.org's deck (id=5864), in a box 30 pt wide, ran off
  the slide. The rule was measured for both (probes i8r, i8s) and built for the cell alone, because words
  were cut then that PowerPoint keeps whole. They were too wide in ours: unkerned, off PowerPoint's grid of
  eighths, and in the wrong face (the entries below).
- **A box whose text is set smaller to fit** (a diagram laid out from its layout part, an autofit in a
  stand-in face) keeps its words whole while the size is looked for. A word cut on its line had passed for
  one that fits: "Backgro / und" in smartart-background.pptx.
- **A diagram PowerPoint drew:** by the widths of Office's own fonts, 713 of the 714 words of the corpus'
  cached drawings (Calibri and Arial, `.git/wip-fn-band` has the list's script) stand in their boxes, so
  PowerPoint sizes them for that. The one left is "Knowledge" in customGeo.pptx, 0.24 pt wider than 80.63 pt
  at a size nobody typed. A word there stands up to 0.5 % past its line; the half per cent is ours. LibreOffice
  cuts that word, and so does Ream under `'libreoffice'`.
- **Skills, docs:** `scope.md`, typography.
- **Checks:** `tests/slide-long-words.test.ts` (all five fail before). Five of 496 corpus decks change, one
  page each. In three LibreOffice cuts the word too, in one of them a letter earlier; it cuts "Background",
  which we no longer do; keyframes.pptx's word is wide only in the face we stand in for its own. Of 1787 Word
  files and workbooks none changes.
- **Open:** whether PowerPoint today cuts "Knowledge" (probe list).

### The theme font a shape's style names — 2026-12-23, reamkit 1.39.0 (v1 after 1a49e11)

- **Change:** the words of a shape on a slide are set in the theme font its style names (`p:style/a:fontRef@idx`,
  §20.1.4.2.14: `major` or `minor`), over the deck's default text style and under the shape's own list style
  and its runs. Only the reference's colour was taken: customGeo.pptx's default style says Arial and its
  callouts, title banners and boxes name the minor font, Calibri, and 23 of their lines broke in the wrong place.
- **Skills, docs:** none; `scope.md` speaks of a shape's style already.
- **Checks:** `tests/pptx-slide.test.ts` (one new test). One of 496 corpus decks changes, on 16 slides: every
  moved word stands nearer to LibreOffice's (94 of them on slide 25 from 41 pt to 0.3).
- **Assumed:** that PowerPoint puts the reference's font where it puts its colour. Measured are the colour
  (probe i8o) and the font in a table cell (i6c).

### The width of a glyph on a slide — 2026-12-23, reamkit 1.39.0 (v1 after the kerning)

- **Change:** each glyph on a slide, `.pptx` or `.ppt`, is measured at a whole number of eighths of a point (1/576
  inch, the unit a `.ppt` states its places in) at the size it is set in. Kerning is added unrounded. Within a
  word the glyphs are still drawn at the face's own advances; each word stands at its measured place.
- **Measured in PowerPoint for Mac:** all 46 lines of probes i10a and i10b (Calibri, 8 to 24 pt) are that wide,
  against six without the rounding, nine at a quarter and three at a sixteenth of a point.
- **Measured in PowerPoint for Windows:** 207 of the 210 different boxes it fitted to their words in the 12
  binary decks (`wrap` none; Arial and Times New Roman, 14 to 40 pt) are that wide to a thousandth of a point,
  against 30 without the rounding. Their insets are on the grid too, 7.2 pt as 7.25. Nine of the 207 have an
  outline, and are wider by its whole thickness (1, 1.5 and 2.25 pt): PowerPoint 97–2003 counted the insets from
  inside the outline. PowerPoint 2007 and later gives the outline no room (see the entry on Hebrew and Arabic
  text on slides). The other three miss by 0.009, 0.017 and 0.038 pt and stand in groups that are scaled a little.
- **LibreOffice** rounds nothing, and neither does `layoutProfile: 'libreoffice'`. An SVG has the widths of the
  PDF; HTML has the browser's.
- **Skills, docs:** `scope.md`.
- **Checks:** `tests/slide-kerning.test.ts` (three new tests). Of 496 corpus decks 248 change; lines break anew on
  22 pages in 14 of them. LibreOffice, which does not round, breaks 39 of those lines elsewhere where it was 13;
  the ones looked at stand as their author must have had them ("Relationship-Building Skills" on slide 21 of
  5864.pptx, "Bandwidth (MHz)" and "Start of epoch 1" in 23884's deck, each on one line). No Word file (1133)
  and no workbook (654) changes.
- **Open:** PowerPoint 2007 and later for Windows fits a `.pptx`'s boxes wider than this, by about half a
  hundredth of the size for each letter, with some noise; why is not known, and Ream does not follow it.
  Letter spacing (`spc`) and a size that autofit made broken are not measured. Two lines cannot be judged from
  the files: slide 34 of customGeo.pptx ("… focus, and rigor.") and the title of slide 6 of
  alterman_security.pptx ("… Determining LOA of") break a word earlier with the grid than without and than in
  LibreOffice; text of our own with the same words, face, size and room waits for PowerPoint. The words of an
  outlined box that wraps are laid out in the whole of its insets' room, the outline not taken off, as
  PowerPoint has done since 2007.

### Kerning on a slide — 2026-12-23, reamkit 1.39.0 (v1 after 0a17375)

- **Change:** a run on a slide is kerned from the size its `kern` names (§21.1.2.3.9, hundredths of a point;
  stated on the run or inherited), and not at all where nothing names one or names 0. Every slide was kerned,
  whatever the deck said, by the pairs of a face's plain GPOS lookups only: Calibri's stand-in keeps its own
  behind Extension lookups (LookupType 9) and was never kerned. A `.ppt` has no such property and is unkerned.
  A blank carries the pairs it makes with the letters beside it (Arial and Times have some, Calibri none).
- **LibreOffice** does not follow the attribute and kerns every slide; `layoutProfile: 'libreoffice'` does as it
  does. An SVG draws the letters where the page has them. In HTML the browser sets the text: a deck's page
  states `font-kerning: none`, and `normal` on the runs that ask for it.
- **Measured in PowerPoint for Mac** (line widths to a hundredth of a point): the 46 lines of probes i10a and
  i10b, whose decks state no `kern`, are unkerned; the five of i8d to i8g, whose decks state no styles and so
  have PowerPoint's own with `kern="1200"`, are kerned by Calibri's pairs, unrounded; a title whose style
  states no `kern` is unkerned, though PowerPoint's own title style has it (i8e).
- **Measured in PowerPoint for Windows**, by the boxes it fitted to their words (`wrap="none"`): with `kern`
  stated, three are narrower than their unkerned words (5864.pptx's "SIX-YEAR GRADUATION RATES", layouts.pptx's
  "Default Text", tdf150770.pptx's "Intro"). In the 12 binary decks, all 32 with a pair in them are as wide
  as their unkerned words.
- **The stand-ins** kern as the faces they stand for: Carlito has 611 of Calibri's 612 ASCII pairs, Arimo and
  Tinos all of Arial's and Times New Roman's. Caladea was not compared with Cambria.
- **Skills, docs:** `scope.md`.
- **Checks:** `tests/slide-kerning.test.ts` (new, eleven tests). Of 496 corpus decks 167 change; of the lines
  broken anew LibreOffice breaks 21 elsewhere where it was 67. The moved words stand nearer to its on 197
  pages and further on 75, 59 of them in `.ppt` files and in decks whose title and body styles state no `kern`,
  which LibreOffice kerns all the same. No Word file (1133) and no workbook (654) changes.
- **Assumed:** `kern="0"` turns kerning off (PowerPoint writes it beside its other "none" values); the size the
  threshold is held against is the drawn one, after autofit and for raised text; a blank's pairs count.
- **Open:** text outside slides is kerned as before: by the plain pairs, never by a face's Extension ones.
  Whether Excel kerns a cell is not known. Right-to-left lines take no pairs with a blank.

### The blanks of a `w:t` without `xml:space` — 2026-12-23, reamkit 1.39.0 (v1 after 60c7753)

- **Change:** a Word document's text is read with the blanks Word reads. Unless its `w:t` says
  `xml:space="preserve"`, the blanks, tabs and line ends at its two ends are dropped, and one
  inside it is a blank. With `preserve` they are kept, a tab as a tab and a line end or a
  carriage return as one blank. All of them were kept, and a line end broke the line.
- **Measured** in Word for Mac: the 57 cases of probe wst15 and seven of wcr15. LibreOffice reads
  all 57 alike. A space that is none of XML's own (U+00A0, U+2003) is always kept;
  `xml:space="default"` is as good as none.
- **INFERRED:** the attribute counts on an element around the text as well, which is XML's own
  rule. tdf124670.docx has it on the root alone, and its words are run together otherwise.
- **Not followed:** LibreOffice breaks the line at a carriage return.
- **Not asked of Word:** the texts of an equation (`m:t`) and of a field's code
  (`w:instrText`), which are read as before.
- **For whoever writes a .docx:** a run of `<w:t>one </w:t>` loses its blank in Word.
- **Counted:** seven of 1156 corpus files state such text and five change: Bug60341.docx,
  bug59058.docx, tdf108806.docx, tdf87533_bidi.docx and xml_space.docx, each now with the blanks
  and the lines of LibreOffice's page.
- **Checks:** `tests/word-text-blanks.test.ts`. Seventeen older tests stated such texts and say
  `preserve` now.

### Text along an arch, a circle or a button — 2026-12-23, reamkit 1.39.0 (v1 after 60c7753)

- **Change:** WordArt of the presets `textArchUp`, `textArchDown`, `textCircle` and `textButton`
  stands along its path in PDF and SVG, in a .docx and on a slide, and so do the VML text paths
  144 to 147. It was set straight, in lines that wrapped at the box.
- **Word** (measured in Word for Mac, letter by letter; probes arcb15, arcd15, arce15, arcg15
  and arch15):
  - The path is an ellipse in the box less its insets. Its angles are the ellipse's parameter.
    An arch runs from its `adj` to that angle's mirror over the box's middle line, a circle on
    to it clockwise, once round from its left; a button's two arches never pass its sides.
  - Text and path are made smaller together by `m / (m + S)`: `m` is the greater half axis, `S`
    the ink of all lines of the tallest band. From one line's path to the next it is 0.35 of the
    first one's ink and 0.65 of the other's. The last line stands on the path over the top and
    round a circle, the first under the foot; a button's middle lines about its centre.
  - The path runs 0.35 of a letter's own line height over the foot of that line. A letter keeps
    its shape and is turned as the path runs at its middle. A line longer than its path is made
    smaller; none wraps. Spacing, indents and `fromWordArt` change nothing; justified is centred.
- **PowerPoint** (its own thumbnails in tdf116350-texteffects.pptx and
  tdf125573_FontWorkScaleX.pptx): the stated size on the whole box's ellipse, so the letters
  stand outside it; lines a line height apart; `fromWordArt="1"` sets the text as large as fills
  the path, whatever its size. Sheets are set the same way.
- **LibreOffice** (its PDFs of arcb15, arce15 and arch15): the same, with lines a size apart, the
  first of them on the path and the others below, and the middle of the ink on the path.
- **Reading it back:** every word of bent text, on the envelopes too, is bracketed with its
  `ActualText`, since its letters are set one by one. Poppler reads whole words so, where it read
  letters. MuPDF and Apple's PDFKit still part them where the curve is tight.
- **INFERRED:** that the last line of a slide's arch stands on its path, and how high a slide's
  letters stand over it, is Word's rule. A button's arch from an angle past its right side stops
  there, as one from past its left does (arcg15, case 17).
- **VML 144 to 147** fill their path, from the angle in `adj`, as PowerPoint sets converted
  WordArt and LibreOffice sets these. Word for Mac prints the bare path of such a shape in black
  and no letter (arcv15): not followed.
- **Not followed:**
  - In about a third of Word's lines everything along the path stands at 0.978 of its distance
    from the path's start. No pattern was found. Such a line, centred on an arch over a box of
    300 × 160 pt, is 3 to 4 pt before the middle in Word, and set to the right it ends 7 to 8 pt
    early. At sizes that are no multiple of 6 pt Word's letters are up to 1.2 % larger or smaller.
  - Word sets a circle that begins at exactly 0° about one letter further back (arch15, 9, 10).
  - LibreOffice's own ways with letter spacing, mixed sizes and the foot of a button.
- **Not done:** the `Pour` forms (VML 148 to 151), whose letters are bent, are set straight.
- **Counted:** seven corpus files look different, each looked at beside LibreOffice's page or
  PowerPoint's thumbnail: tdf116350-texteffects, tdf125573_FontWorkScaleX,
  tdf149588_transparentSolidFill and tdf157529 (.pptx), FDO78590, Tdf147485 and WordArt (.docx).
  No other of 1156 Word files, 496 decks and 654 sheets does. tdf114848.pptx's envelopes read
  back as words.
- **Checks:** `tests/text-on-path.test.ts`.

### The words of a master and of a layout — 2026-12-23, reamkit 1.39.0 (v1 after 816e4fd)

- **Change:** a plain box on a master or a layout is set in the deck's default text style
  (`p:defaultTextStyle`, §19.2.1.8) and the theme's typefaces, as one on a slide is. It took neither: its face
  fell back to the document's, its size to 10 pt, and a level's margin, side and colour were lost.
- **Assumed:** that PowerPoint reads a master's plain box as it does a slide's, which is what was measured
  (probes i6 and i8). LibreOffice does.
- **Skills, docs:** none.
- **Checks:** `tests/pptx-slide.test.ts` (one new test, fails on the old code). Of 496 corpus decks 24 change;
  words move in three of them, on four pages, all to LibreOffice's place: slide-sections.pptx from 31 pt off to
  3, WithMaster.pptx from 29 to 2, bug65228.pptx from 316 to 1.
- **Open:** a master's or a layout's own placeholders still show nothing on a slide, by design.

### The lines a break leaves empty on a slide — 2026-12-23, reamkit 1.39.0 (v1 after d74d72f)

- **Change:** a line that a break (`a:br`, §21.1.2.2.1; 0x0B in a `.ppt`) leaves empty is as tall as the break's
  own size makes it. It was 14.4 pt whatever that size, in every format but Word's. On a slide, a break at the
  end of a paragraph now leaves a line under it, as tall as the paragraph's mark (`a:endParaRPr`, §21.1.2.2.3),
  and one that opens a `.pptx` paragraph is kept; both were lost.
- **Seen in PowerPoint's own thumbnails:** KEY02.pptx's title keeps a full line between its two breaks, and
  with_japanese.pptx's box, whose last paragraphs end in a break, has a line after each. In a `.ppt` it is so in
  LibreOffice; PowerPoint is not asked.
- **Skills, docs:** none.
- **Checks:** `tests/pptx-slide.test.ts` and `tests/ppt-reader.test.ts` (two new tests, both fail on the old
  code). Of 496 corpus decks 19 change: the moved words are nearer to LibreOffice's on 17 pages and further on
  one (41246-2.ppt's slide 9, where a line breaks elsewhere for its face). No Word file (1133) changes, and no
  workbook (654): none has such a line with its size stated and room to move.
- **Open:**
  - Whether the line after a trailing break takes the mark's size or the break's: the thumbnail's two are 11
    and 10 pt and cannot tell. The mark's, as in Word and LibreOffice.
  - Whether Excel leaves a line after a cell's trailing break. Ream leaves none, as before.

### First lines, bullets and tabs of a slide — 2026-12-23, reamkit 1.39.0 (v1 after 83a8fc8)

- **Measured in PowerPoint for Mac** (probes i10a and i10b: 43 boxes, each line's and each tabbed character's
  place), for `.pptx`:
  - A first line begins at `marL` and `indent` together, but never left of the text area, at every alignment;
    a centred one is centred from there. Ream took the sum as it stands.
  - A bullet stands where the first line begins, and the words the length of a negative `indent` after it,
    also where that is not `marL` (0/−27 and 13.5/−27 pt: 27 pt); with an `indent` of 0 right behind it. Ream
    set two blanks there, or a tab to `marL`.
  - A tab goes to the stops of `a:tabLst` (§21.1.2.2.14), then to the multiples of `defTabSz` (§21.1.2.2.7),
    72 pt where nothing states it. All count from the text area's edge, not from `marL`; a hanging indent is
    a stop. Ream drew every tab as a blank and read neither.
- **In a `.ppt`** the same rules hold (not asked of PowerPoint). The default size and the stops come from the
  paragraph (`TextPFException`, §2.9.20), the text's ruler (`TextRuler`, §2.9.30), then the master's level. A
  paragraph's own stops count from its left margin where it states one (`TabStop`, §2.9.24). A tab and a
  vertical tab (a line break) in the text were read as blanks.
- **In every format:** a tab after a blank in one run was one blank with it, and drawn as a box; and a tab that
  stands within 0.01 pt of an automatic stop goes on to the next, as at a stop of the paragraph's own.
- **Model:** `ParagraphProperties.defaultTabStopPt`, set on a paragraph that has a tab, and
  `Run.listMarkerIndentPt` on a slide's bullet. The `.docx` writer states a slide's automatic stops, and the
  place of the words after a clamped bullet, as `w:tabs`.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Checks:** `tests/pptx-slide.test.ts` and `tests/ppt-reader.test.ts` (13 new tests; all fail on the old code).
  Our pages of both probes stand as PowerPoint's in every case. Of 496 corpus decks 27 change: the moved words
  are nearer to LibreOffice's on 69 pages and further on 15, where it stands an old deck's bullet off words the
  file does not indent, shrinks the text or has another face. Of the lines broken anew it breaks 19 elsewhere,
  48 before. Of 1133 Word files four change, each toward LibreOffice's; of 654 workbooks none.
- **Open:**
  - A bullet wider than its indent, and a bullet with a positive indent: the words follow right behind it, as
    in LibreOffice. PowerPoint is not asked. That an old deck means it so is seen from 23884_defense…ppt, whose
    author typed a blank after every bullet without an indent.
  - Whether a paragraph's own `a:tabLst` replaces an inherited one whole, as Ream and LibreOffice have it.

### A slide's text at the size PowerPoint settled on — 2026-12-23, reamkit 1.39.0 (v1 after 9675af6)

- **Change:** `a:normAutofit` (§20.1.10.42) without a `fontScale` means 100 %, its default: PowerPoint fitted
  the text and it stands at the size it states, with `lnSpcReduction` alone or with neither. Ream measured
  such text again and set it smaller. It fits text itself only
  - in a diagram it laid out, which nobody has fitted (an attribute of ours in the drawing it writes), and
  - in a slide's box whose text names a face that has no twin of its widths on hand, and no `fontScale`.
  There it now finds the largest size that fits, to a hundredth; the first guess had been kept, and a title
  of three lines went to 71 % where 92 % sets it on two. A word cut by its letters counts as not fitting.
- **Evidence:** the stored pairs of the corpus: PowerPoint's titles state 90 % and no reduction (15 of 15), its
  bodies go 100/10, 92.5/10, 92.5/20, 85/20, 77.5/20 and on down, so "no scale, 10 % off the lines" is its
  first step and "neither" the step before it. GeomLec1.pptx's own thumbnail shows its title, which states
  neither, at full size. On seven slides of four other decks LibreOffice 26.8 has the size stated, or near it.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Checks:** `tests/pptx-slide.test.ts` (three new tests; two fail on the old code, the third holds the new
  search to whole words). Eight of 496 corpus decks change; the moved words are nearer to LibreOffice's on nine
  pages and further on four. Of the lines broken anew it breaks 13 elsewhere, 20 before. No document with a
  diagram changes, nor any of 654 workbooks.
- **Open:**
  - Text that overruns its box in a file that states no scale and no producer (subtitle-animation-save.pptx)
    is set as stated. That PowerPoint shows it so until it is edited is assumed.
  - tdf98603.pptx's Hebrew title takes two lines where PowerPoint's thumbnail has one: the complex-script
    face of a slide's text (`a:cs`, the theme's `Hebr` font) is read nowhere, and the stand-in is wider.

### Paragraph spacing, bullet colours and centred texts from a .ppt's master — 2026-12-23, reamkit 1.39.0 (v1 after 6ea4650)

- **Change:** the paragraph reader of a `.ppt` keeps what a level or a paragraph states apart from what it
  leaves out (`ParaProps`), and looks the rest up in the master, as the run reader has since 012823d:
  - Space before and after stated as a share of a line (`ParaSpacing`, §2.2.20) was read as none, so every
    list stood solid. It is 1.2 times the size of the paragraph's own words times the share, the rule
    measured in PowerPoint for `.pptx` (probe i8k). A line spacing below 0 is an exact height.
  - A bullet has the colour its master or its paragraph states, while `fBulletHasColor` (§2.9.22) is on; it
    took the text's. A colour that names a slot of the scheme is resolved by the slide's scheme, and a level
    that names one is no longer overruled by a level above that states a colour outright.
  - A centre body (text type 5) and a centre title (6) take whatever their own style leaves unsaid from the
    body and the title, colour, bullet and all, as half and quarter bodies did. They took sizes and margins.
  - Margins and indents are signed (§2.2.15).
- **Already right** (1694 paragraphs of 11 corpus decks beside what LibreOffice 26.8 reads from them): space
  after, line spacing, alignment, margins, indents, direction, and the bullet's character, size and face.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Checks:** `tests/ppt-reader.test.ts` (seven new tests and one changed; all eight fail on the old code). Six
  of the 12 corpus decks change. On 41 pages the moved words stand nearer to LibreOffice's, on four further:
  23884_defense_FINAL_OOimport_edit.ppt page 21, 37625.ppt page 3 and 41246-2.ppt page 11, whose text
  LibreOffice shrinks to its box, and page 7 of the damaged 2cade576…ppt. Paragraphs whose space before
  differs from LibreOffice's go from 485 to 24, bullets of another colour from 232 to 63.
- **Open:**
  - A paragraph with words of several sizes: Ream takes the first run's for the share, LibreOffice mostly
    the last's (the 24 above). PowerPoint is not asked. LibreOffice's line is 1.25 of the size, not 1.2.
  - Tab stops and the default tab size; the document's own defaults (`TextPFExceptionAtom`, §2.9.19, in its
    environment); an old deck's text fitted to its box.

### A style's indent and its list's — 2026-12-23, reamkit 1.39.0 (v1 after d618a45)

- **Change:** `src/core/numbering/indents.ts`. The level's indents beat every style's, whichever style named
  the list; now Word's order holds. The layers are the paragraph's styles from the base up, then the paragraph
  itself. One that names a list, or a level alone (`w:ilvl` without `w:numId`, Word's Heading 2 over Heading
  1), takes the indents that level states, side by side; its own `w:ind` goes over them; a later layer's over
  both. A side the level leaves unstated stays as the layers under it have it.
- **`w:numId` 0** leaves no left and no first-line indent, not even a style's own, and the right one as it was;
  an indent stated beside it or after it counts.
- **Measured** in Word for Mac, modes 14 and 15 alike (probes lni, lnj and lnm, 65 cases): 64 as Word has
  them. The other is two styles that name one level of one list. Word takes the first of them into the list; the
  second has the level's indents and NO number (16 cases, its derived styles too). Ream numbers both. No corpus
  file has two such styles, so it is left.
- **A list's number is never cut:** where its line has no room at all, Word sets it whole ("5." 28 pt past the
  margin, probe lnk f); it was cut like a word too wide, one character a line, and an empty item took three
  lines. An item indented off the paper has its number off the paper in Word too (lnk a), and stays a loss.
- **LibreOffice** differs in 9 cases: where a style states any side itself, it takes no side from the list, and
  a level that states one side sets the others to 0. Not done under 'libreoffice'.
- **Compared:** 1156 Word files, three profiles: one changes to the eye, tdf124604.docx, whose centred title
  stood in a column 60 pt wide at the right margin and now stands as in LibreOffice.
- **Not done:** the .doc reader has a rule of its own (`doc-text.ts`): the level over the style as a whole.
- **Checks:** `tests/list-indents.test.ts`.

### Measures a table or a VML group leaves out or overstates — 2026-12-23, reamkit 1.39.0 (v1 after d618a45)

- **A VML pair of one number** (`coordorigin="9201"`): the number left out is the attribute's default, 0 of an
  origin and 1000 of a size. Measured in Word for Mac (probe vgo 2, 3 and 8), and LibreOffice reads the origin
  so. Unread, the pair fell to the group's defaults, and groupshape-sdt.docx's words stood 460 pt to the
  right, off the paper. The `mso-position-*` of a shape inside a group changes nothing (vgo 5 to 7).
- **A table's indent or cell margin of 32 768 twips and over** is none. INFERRED from LibreOffice's reader,
  which says that Word does the same; no probe, since a measure Word rejects may stop it with a dialog.
  large-twips.docx states 65 000, 45 inches, and its table went off the paper.
- **Compared:** 1156 Word files, three profiles: these two files change, no other. Neither loses text now.
- **Not done:** under 'libreoffice' groupshape-sdt.docx's words are cut by their box: that profile turns the
  box's insets with its text, and 54 and 180 pt leave no room in 90. LibreOffice draws them half off the paper.
- **Checks:** `tests/shape.test.ts` (a pair of one number), `tests/table-percent-width.test.ts`.

### A shape's own text area, on slides, on sheets and in a .ppt — 2026-12-23, reamkit 1.39.0 (v1 after 012823d)

- **Change:** the words of a preset shape are set in its text rectangle (§20.1.9.22, `presetTextRect`), not
  across its whole box: inside an ellipse, below a triangle's apex, between a chevron's notch and its point.
  Word documents had it. `homePlate` and `chevron` are new cases of it and reach Word too. A `.ppt`'s autoshape has it as insets, by the preset that draws its type; one with an outline
  of its own, the binary trapezoid's among them, keeps its box.
- **From PowerPoint for Mac** (probe i10b, 10 pt text, each line's place): roundRect, rtTriangle and the
  same flipped both ways, rightArrow, hexagon, chevron and homePlate start their lines where Ream does. A
  triangle flipped top to bottom has its rectangle mirrored and the words turned half round *in it*, so a
  turn of the words' own goes about the rectangle's middle, where Word's goes about the box's.
- **From Word for Mac** (probe tfy15, mode 15, 13 shapes, insets 0): `homePlate` and `chevron`, their
  adjustment unset, 25000 and 100000, have the same rectangles; every line has Ream's words and ends within
  0.6 pt of it. A line wider than its shape begins at the shape's left edge there and runs out at the right
  only, whatever its alignment, so the rule below is for slides and sheets.
- **From Excel for Mac** (probes grp3 and grp4): the same rectangle, turned and flipped. A line wider than the
  area keeps its alignment: centred it runs out on both sides, aligned right it ends at the area's right,
  whether the box wraps or not. PowerPoint's thumbnail of tdf113198.pptx has its label so over an ellipse.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Checks:** `tests/shape-text-area.test.ts` (the places are PowerPoint's; 14 of 18 fail on the old code). Of
  496 corpus decks 47 change, 19 of them by the place of a word: on 26 pages the moved words stand nearer to
  LibreOffice 26.8's, on four further. Of the lines broken anew LibreOffice breaks 19 elsewhere, 65 before.
  5864.pptx's covered labels on slide 33 are uncovered, and its words stand within 0.3 pt of LibreOffice's.
  Of 654 workbooks five change, one by the place of its words; none of 1133 Word files does.
- **Open:** standing text wider than its box, assumed to run out so too; PowerPoint for a `.ppt`; the
  presets Ream has no rectangle for (done, *Preset shapes*); the text a 3-D camera turns (`a:scene3d` in `a:bodyPr`,
  tdf128206.pptx; done, *Words turned by the camera*).

### Bold, italic and underline from a .ppt's master — 2026-12-23, reamkit 1.39.0 (v1 after 042773c)

- **Change:** a run of a `.ppt` that states no weight, slant or underline takes its master's for its text
  type and level. They were left out, as though "off" and "not stated" could not be told apart; the mask
  of a run's or a level's TextCFException (`CFMasks`, §2.9.15) says which bits of its `CFStyle` (§2.9.16)
  are stated, so a run that states "off" stays plain, and so does a centred title whose own style says it.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Checks:** `tests/ppt-reader.test.ts` (three new tests, all fail on the old code). Two of the 12 corpus
  decks change: the titles of all 30 slides of 23884_defense_FINAL_OOimport_edit.ppt are bold, and the second
  level of 37625.ppt is italic on 14 slides. 413 words had a weight or a slant other than LibreOffice
  26.8's there, and none has now.
- **Open:** a type its master leaves out (a centred body, say) takes the weight of the type it varies, as
  it takes its size; no corpus deck shows whether PowerPoint does.

### Turned and mirrored groups, and the words of a flipped box — 2026-12-23, reamkit 1.39.0 (v1 after d618a45)

- **Change:** a group's turn and flips (§20.1.7.5) were read on no slide and no sheet, so what it holds
  lay unturned at its place: group-rot.pptx's seventeen pairs of bars, set round a ring, all stood
  upright. A member goes round the group's centre and takes its turn and flips on top of its own
  (`src/core/drawingml/group-turn.ts`), in `.pptx`, `.ppt` and `.xlsx`, pictures and nested groups too.
  A `.ppt`'s picture is turned and mirrored as its shape says, and a slide's group with no breadth
  or no height keeps what it holds (tdf136830.pptx's "ABC").
- **Measured in Excel for Mac** (probe grp3, 15 cases, words 8 pt):
  - The anchor of a group turned 45° to 135° holds it on its side, as a shape's does; a member has
    its own frame in `a:xfrm`, whatever its turn. Ream swapped the frame of a member turned a
    quarter, and of a diagram's shape in a sheet.
  - A group that scales its two sides differently takes a member that lies on its side by the side it
    lies on (`scaleOf`). PowerPoint does too: sample_pptx_grouping_issues.pptx has its own thumbnail,
    with domes where LibreOffice draws half of them under the base.
  - A flipped box's words are turned half a turn by a flip top to bottom and not at all by one side to
    side, on top of the box's turn, as in Word (fn-pt) and PowerPoint (i10b, D4 and D5). A sheet's
    flipped box had its words level, whatever its turn.
- **`.ppt`:** a box's words turn with it and not with a flip: 41246-2.ppt's pyramid is of trapezoids
  flipped top to bottom, and its words are upright in LibreOffice. Not confirmed in PowerPoint.
- **`a:bodyPr`** (§21.1.2.1.1): `rot`, a turn of the words' own on top of the box's, and `anchorCtr`,
  the text as one block in the middle, are read on slides; a `.docx` copy writes `rot`.
- **Skills:** none; no option changes. **Docs:** scope.md.
- **Checks:** `tests/turned-groups.test.ts` (14 of 15 fail on the old code; the fifteenth holds a `.ppt`'s
  words level). A slide of 25 boxes flipped, turned and in flipped and turned groups has every word the
  way LibreOffice turns it. Corpus: 24 of 496 decks change, none of 654 workbooks and 1133 Word files;
  the pages looked at beside LibreOffice are nearer to it, or to PowerPoint's thumbnail.
- **Open:** Word's turned DrawingML group; a layout's `anchorCtr` or `rot` for its placeholders;
  PowerPoint itself for a flipped box in a turned group (LibreOffice agrees).

### What else kept a file from being the PDF/A it says it is — 2026-12-23, reamkit 1.39.0 (v1 after beae6f3)

- **Counted:** 15 of 1703 corpus files failed veraPDF as PDF/A-1a once nothing in them was
  see-through. As PDF/A-1a and as PDF/A-2a all 1703 pass now.
- **A character no font has** (10 files) is drawn as the font's own box, glyph 0. PDF/A-1 wants to
  know what it stands for (ISO 19005-1 §6.3.8), and PDF/A-2 and PDF/UA-1 allow no glyph 0 at all
  (ISO 19005-2 §6.2.11.8, ISO 14289-1 §7.21.8). In these files the box is drawn by a spare glyph of
  the font (`spareGlyph`, `subsetTtf`'s `missingAt`), which `ToUnicode` maps to U+FFFD. The page
  looks the same, and a PDF that claims none of them keeps glyph 0. The words round it state the
  character the file has as `/ActualText`, in PDF/A as in every PDF, so pdftotext finds it; under
  `'word'` alone they read U+FFFD, as Word's own PDF does.
- **A language that is no tag** (1 file): Office adds a sorting order to a locale's name,
  "es-ES_tradnl", and LibreOffice writes "en_US". `languageTag` (`src/core/language-tag.ts`) makes a
  tag of both, for `/Lang` in every PDF and for `lang` in HTML; what is none is left out.
- **An array of more than 8191 entries** (1 file, 65016.xlsx, whose table has 9807 rows), which
  PDF/A-1 forbids (ISO 19005-1 §6.1.12): the elements stand in groups that mean nothing themselves
  (`NonStruct`), and the `/ParentTree` is one of two levels. The PDF reader looks through the groups.
  A page's own list, and one element's pieces of text, are not split.
- **Letters taken out of a ligature** were the rest, by the entry below.
- **The dots of a gradient** in PDF/A-1 tinted the ground about twice as much as they should in
  poppler, up to 150 dpi: tdf123684.pptx's glow, 7% of white, was a clearly lighter disc. Poppler gives a
  gradient painted through a mask that share wherever a dot covers a part of a pixel, and a plain
  colour the right one. So each gradient is painted as several screens, one a colour
  (`DotScreens.shaded`), 16 steps apart, and dithered between. The disc's green is 143.3 in the plain
  PDF; it was 147.5 and is 143.2 to 143.7. MuPDF had it right before and after.
- **Compared:** the pages of 238 see-through files with the plain PDF's, drawn by poppler at 96 dpi,
  by their tone in blocks of 6 pt. The thirteen with the largest difference were looked at: they
  differ at an edge, or in a line or a word that has one colour over several, which is reported. No
  plain PDF of 1735 corpus files changes by a byte.
- **Checks:** `tests/pdfa-claims.test.ts`, 6 cases, 4 of which fail without the change, and two more
  of `tests/pdfa-1-transparency.test.ts`.

### Letters taken out of a ligature — 2026-12-23, reamkit 1.39.0 (v1 after beae6f3)

- **Fault:** the glyphs a font is embedded with were gathered from whole words, where "fi" is one
  glyph. Bent WordArt (`a:prstTxWarp`) sets a word letter by letter, and a word wider than its line
  is cut, perhaps between the two; the "f" and the "i" drawn then were not in the font, and
  nothing stood in their place. In every PDF, and nothing was reported.
- **Change:** `glyphsDrawnApart` (`src/pdf/styled-page-emitter.ts`) adds the glyphs of such letters
  before the font is cut down. A piece of a cut word is known by `TextToken.isPiece`.
- **Compared:** of 1735 corpus files three decks change, tdf125573_FontWorkScaleX.pptx ("first
  line"), ShapeTextInflateTop.pptx ("textInflateTop") and ShapePlusImage.pptx ("left aligned"),
  each now with the letters LibreOffice shows.
- **Checks:** `tests/letters-drawn-apart.test.ts`: a word of "fi" cut in eight narrow cells, and
  "fi" bent; both fail without the change.

### Covered words and words off the page, in every format — 2026-12-23, reamkit 1.39.0 (v1 after 28e056b)

- **Change:** "covered text" and "text off the page" are told of decks, sheets and every other document that
  is laid out on pages, with the message Word documents have. Only Word documents told them.
- **Covered** is what is painted under a drawing: the order is that of the page's own paint plan
  (`paintedInOrder`, `src/layout/page-doc.ts`), the one the PDF and SVG writers go by, so it needs no rule of
  a format's own: a slide's shapes cover by their place in its tree, a sheet's drawings cover its cells.
  - What a picture (a metafile, a chart) paints over its own words is the picture's, and no loss.
  - A sheet's drawing is painted strip by strip where its rows are laid out taller than the sheet states
    them; a strip hides in its own window only, and a word a cell or a window cuts is not counted here.
  - Marks with nothing to see (the zero-width space of an empty slide) are no words.
- **Compared:** 484 .pptx, 12 .ppt, 642 .xlsx and 12 .xls; the pages are as they were. 12 report covered
  text, keyframes.pptx most: 313 words on 28 slides, texts stacked for an animation. 10 report words off the
  page. LibreOffice hides the same words in most. Where it shows them Ream stands something wrong:
  multicol.pptx (a second column), tdf136830.pptx, 41246-2.ppt (a curved arrow drawn as its box),
  Vertiefungsvortrag_elektronik.pptx and 5864.pptx (text set elsewhere, the cause not looked for). Of 400 PDFs 2 report words off
  the page, freeculture.pdf (a printer's bar code) and bug946506.pdf. The Word files' losses are as they were.
- **Not told:** the text of a cell that its row's height or a filled neighbour cuts, as Excel cuts it: 76 of
  636 corpus sheets have some (17 by a row's height, 63 at the side), and `strict` would refuse one sheet in
  eight. Markdown, HTML and .xlsx have the text whole, and so has the PDF's text layer: see "The lines a
  sheet's row has no room for". scope.md says so.
- **Checks:** `tests/covered-words.test.ts`, its last ten cases.

### Words cut off by a row, or off the paper, are a loss — 2026-12-23, reamkit 1.39.0 (v1 after f124948)

- **Change:** a Word document's words that no reader sees are told in two more cases, `dropped`, one a
  page, with their number and the first line. `strict` refuses both.
  - "table row": what a row of an exact height (`w:hRule="exact"`) has no room for. Its lines were left
    out and nothing said so; they stand behind the row's edge now, as a text box's do, where a search finds
    them. A table in such a row ran on past the row and off the paper; it is cut at the row's foot, as
    Word and LibreOffice cut it (our probe ntb Q).
  - "text off the page": words whose middle stands past an edge of the paper, whatever set them there.
- **Text boxes** that cut their words off are told once a page too, not once a document.
- **Compared:** 1156 Word files. 7 report words off the paper: fdo78659.docx, fdo79008.docx,
  tdf112443.docx and 53379.doc, which LibreOffice cuts there too; tdf124604.docx (a number); and
  large-twips.docx and groupshape-sdt.docx, which LibreOffice shows, wholly or in part. None reports a row.
- **Checks:** `tests/floating-table-pages.test.ts`, its last three cases, and `tests/text-box-cut.test.ts`.

### The lines a sheet's row has no room for — 2026-12-23, reamkit 1.39.0 (v1 after c2a276c)

- **Change:** the lines a row of a fixed height cuts off in a spreadsheet are in the PDF's text layer, where a
  search and a screen reader find them. They were in no PDF at all. No page looks different, and no loss is
  told, as Excel cuts them too.
- **How** (`outOfSight`, `src/layout/out-of-sight.ts`): the words stand along their own cell's foot, half a
  point high or as much smaller as the cell's width asks, not painted (ISO 32000-1 §9.3.6, text rendering
  mode 3). They go on a further line only under a twentieth of a point.
  - A Word row keeps such lines where they would stand, past its foot (`cutToBox`). In a grid that place is
    the cell below, and what is selected there would have them.
  - Drawn behind a clip instead, they are missing from MuPDF, which leaves out what a clip hides.
  - A blank parts two lines, unless the cell's edge cut a word in two. Turned text, set a letter to a line,
    is words again. A face with no blank on the page leaves the room for one.
  - The rules, colours, links and pictures of such lines are not kept.
- **Read back** (one bordered probe): poppler, MuPDF and PDFKit give the words in their own cell. Ream's
  Markdown has them in the cell of a tagged PDF, and in the cell's place on the line of an untagged one; its
  .docx and HTML of a PDF, which show the page as it looks, leave them out.
- **Compared:** 1150 decks and sheets, 'ream' profile. 16 sheets change, by 1046 words, 57523.xlsx most (533);
  every page is the same pixel for pixel (72 dpi) and no word is lost.
- **Checks:** `tests/sheet-cut-lines.test.ts`; `tests/covered-words.test.ts`, "are none of the lines a row of
  a sheet has no room for".

### A title kept with a floating table — 2026-12-23, reamkit 1.39.0 (v1 after afa3e11)

- **Change:** a title (`w:keepNext`) before a floating table goes on to the next page with it; it stayed at
  the foot of the page before, alone. What stands beside a floating table is told to the twip.
- **Measured in Word** (Word for Mac; probes tfk, tfn and tfo, 36 cases, each in compatibility modes 14
  and 15; tfp and tfq, 75 cases, in 12, 14 and 15; tfx, 36 in 14 and 15; tfy):
  - Where the table goes on to the next page, the titles kept with its anchor go with it, one, two or
    three, in both modes. Where any of it stands, they stay: the table ends the chain, and what the
    paragraph after it does moves no title (tfk F). The table is asked with the title's foot as the last
    line before it: one that would stand over the title alone goes on too (tfo A).
  - A title and its table may part again: no row of a table stated 365 pt down a paper of 400 has room on
    any page, so the title stands alone on page 2 and the table on page 3 (tfk A, B).
  - Up to mode 14 a table placed from the page has its first row at its place even where its anchor has
    no line of room left, and goes on with the rest (tfn E to H); in mode 15 it goes on whole.
  - **`w:tblpX`, and `w:tblpY` from the page or the margin, are a twip past the distance**, 0 being none
    ([MS-DOC] stores them so: XAS_plusOne, YAS_plusOne); `w:tblpY` from the text is the distance. A line
    that ends 1600 twips down the page is beside a table stated there, one that ends 400 down from the
    anchor is over a table stated so. LibreOffice takes every number as it is, and so does 'libreoffice'.
  - The line right over a table placed from the text stays over it, however its height falls between the
    twips (tfp): a table does not stand on a whole twip as a drawing does up to mode 14. `w:tblpY="0"`
    under a line of 9.5 pt put that line beside the table.
- **LibreOffice** leaves the title where it is, and so does 'libreoffice'.
- **Open:** a table as wide as the column, stated beside text before its anchor, up to mode 14: Word sets
  the text round all of it, then measures it again from where the anchor went and breaks it, its room left
  empty (tff14 L). Of two tables at one anchor and one place Word sets the second 5 pt lower (tfk M). In
  both Ream shows every row.
- **Compared:** the 42 corpus files with a floating table, and the 34 that would not open to be asked:
  'word' and 'ream' move 18 by a twip and nothing more, 'libreoffice' none. No corpus file has a title
  that this moves.
- **Checks:** `tests/floating-table-pages.test.ts`, its last three groups, and `tests/word-table-room.test.ts`.

### Tables that do not fit their page — 2026-12-23, reamkit 1.39.0 (v1 after f124948)

- **Change:** a floating table (`w:tblpPr`) that does not fit where it stands is broken over pages from
  its place, and a row that holds a table in a cell is broken inside that table. The first was laid out
  in the flow instead, at the wrong place; the second was never broken and ran off the foot of the
  paper, its text lost with nothing said: fdo77887.docx, a form of one outer row with 74 names in a
  table in it, lost ten names, the date and the line to sign on.
- **Measured in Word** (Word for Mac; our probes tfl, tff, tfh, ntb and tcm, 112 cases, each in
  compatibility modes 14 and 15; sixteen lines of 20 pt to the page). Floating tables:
  - The table goes on at the top of the text area of each next page, under its heading rows. What
    follows its anchor stands on the page it ends on, from the top, beside its last piece.
  - Placed from the page or the margin, it is measured by the room from its anchor to the foot of the
    text area. What that holds of it, whole or in part, is what is aligned, and the paper holds it: 280 pt
    of rows stated 140 pt down a paper of 400 begin at 120. Up to mode 14 that piece stands whole, over
    the bottom margin too; in mode 15 it is broken again at the foot of the text area.
  - In mode 15 it goes to the next page where it has to be broken and would stand over the text before
    its anchor, its distance from the text counted, and where its first row has no room at its place. On a
    page of its own it stands there all the same. One that fits, and any up to mode 14, has the text
    before it go round it (`FramePins`, as for drawings).
  - Placed from the text it stands where it says, held nowhere, and is broken at the foot of the text
    area. Up to mode 14 a first row with no room over that foot stands on the paper alone, and goes on to
    the next page where not a line of it has room under its anchor (tfn).
  - Mode 15 breaks a `w:cantSplit` row of a broken floating table as any other; mode 14 does not.
- **Rows broken over pages, every table** (LibreOffice alike but where said):
  - A table in a cell breaks between its rows, and inside one that may break; each part is closed and
    opened as an outer table's. Its heading rows are not repeated (LibreOffice repeats them).
  - A cell's top and bottom margins are kept on every page the row crosses, and so is a paragraph's own
    space before. The text of each piece hangs from its top, whatever `w:vAlign` says (LibreOffice
    aligns it in the piece). LibreOffice breaks a row of an "at least" height wherever a line fits.
  - **The cells of a row share their margins:** each stands under the widest top margin among them and
    over the widest bottom one, broken or not (tcm I, tff V). Ream gave each cell its own.
- **LibreOffice** holds nothing on the paper and breaks at the text area's foot in mode 15, the
  paper's in 14. It loses rows that begin past that; 'libreoffice' shows them.
- **Not followed, so that nothing is lost:** in a section of several columns Word does not break a floating
  table and loses what runs past the foot (tfl Y); Ream lays such a one out in the flow.
- **Open:** see the next entry.
- **Compared:** 1156 Word files, 14 change ('ream' and 'libreoffice' 15), each looked at beside
  LibreOffice's page; all stand nearer to it. The page count changes in two, fdo77887.docx 3 to 2 and
  60329.docx 4 to 3, both LibreOffice's; drawing.docx, 20 pages in one row, has LibreOffice's pages.
- **Checks:** `tests/floating-table-pages.test.ts` and `tests/broken-rows.test.ts`.

### A two-tone picture on a canvas without alpha in Apple's engine — 2026-12-23, reamkit 1.39.0 (v1 after 44d0b14)

- **Change:** a picture in two tones (`a:duotone`, §20.1.8.23) or in greys (`a:grayscl`) is a mask
  of its own light, drawn in a transparency group. That group blended in `DeviceGray`, and Apple's
  PDF engine paints no picture in such a group where it draws on a canvas without an alpha channel
  (a CoreGraphics bitmap, `noneSkipLast`): the photo came out as a flat box of the dark tone, black
  for a grey one. On a canvas with alpha, in Quick Look and in PDFKit's thumbnails it was right.
  Preview and Safari were not looked at. The group now blends in `DeviceRGB`, right on both.
- **Compared:** the four corpus decks with one, greysscale-graphic.pptx, tdf112209.pptx,
  tdf123684.pptx and themes.pptx, drawn by Quartz, MuPDF and poppler. The last two draw each page
  as before, to the pixel; Quartz now shows the pictures.
- **A gradient's mask** is a shading in a grey group, which Quartz does draw; it is as it was.
- **Known in Quartz only:** it weighs strong colours its own way, so a red of FF0000 is grey 130
  there and 77 elsewhere (greys agree), and a clip can leave a faint line at its edge.
- **Checks:** a case of `tests/pptx-slide.test.ts` that fails without the change.

### PDF/A-1 without transparency — 2026-12-23, reamkit 1.39.0 (v1 after 44d0b14)

- **Why:** a file that says it is PDF/A-1 may hold no opacity below 1 and no soft mask (ISO 19005-1
  §6.4). Ours kept both for everything but a picture's own mask: of 1703 corpus files written as
  PDF/A-1a 98 failed veraPDF on that alone. None does now.
- **Change:** `src/pdf/flat-transparency.ts` goes through a page in the order it is painted in and
  makes each see-through thing solid, by what lies under it (`page-ground.ts`):
  - Over one colour the two are mixed, and nothing is told: the page looks the same. This holds for
    fills, lines, words, shadows, gradients that fade, soft masks, washes and duotones.
  - Over anything else a fill, a shadow and a picture become a screen of dots, 300 to the inch, in
    the colour itself (`dot-screen.ts`): a one-bit image mask, which lets what is under it show. A
    line and a word take the colour they have over the mean of what is there. Each kind is a
    `degraded` loss of `pdf.archival`, once a document, with its pages.
  - A half of a see-through line lies on the shape's own fill, and has a colour of its own.
  - A JPEG 2000, which PDF/A-1 does not allow, is left out: `dropped`, `images.jp2`.
- **A picture's soft mask** was laid on white whatever it stood on. It is mixed with the ground it
  has, or cut in dots.
- **Gradients** were one flat colour in every PDF/A. They are shadings in all three parts, and in
  parts 2 and 3 a gradient that fades and a duotone keep their soft masks.
- **Two patterns of dots:** two screens of one pattern fall on each other, and the lower would not
  show. A shadow with a soft edge is one picture, mixed with the one colour it falls on or cut into dots
  (see "What of a shape casts a shadow"); it was a stack of rings.
- **A JPEG** keeps its data; its colour space states the mix, as a wash's does, so `mutool draw`
  shows it right only with `-M 0`. The mean under a line or a word reads a baseline JPEG
  (`src/core/jpeg.ts`, moved from the PDF reader); a progressive one counts as a middle grey.
- **Counted:** the 247 corpus files with a see-through colour, as PDF/A-1b: all pass veraPDF, where
  157 did; 39 have a loss. Each page was compared with the same page of the plain PDF by its tone
  in blocks of 6 pt, and the thirty with the largest difference looked at. No plain PDF of 1735
  corpus files changes by a byte.
- **Drawn by** poppler, MuPDF and Apple's Quartz: in Quartz the dots can be seen on a dark ground
  when the page is shown small.
- **Checks:** `tests/pdfa-1-transparency.test.ts`, 13 cases, 10 of which fail without the change,
  and a slide of `tests/verapdf.test.ts` with every kind of see-through thing, as PDF/A-1a and -1b.
- **What still failed** in the same 1703 files as PDF/A-1a, 15 of them, was something else: see
  "What else kept a file from being the PDF/A it says it is".
- **Not done:** a brightness and contrast of a JPEG in PDF/A-2 and -3 stays a veil.

### A drawing in front of the text hides what stands under it — 2026-12-23, reamkit 1.39.0 (v1 after 44d0b14)

- **Change:** a Word document's drawing in front of the text (`behindDoc="0"`, a VML shape with a
  `z-index` that is not negative or with none, a .doc's with `fBelowText` off) is painted over the
  text and hides it by its fill. Every line was painted after every drawing, so the words of the
  page stood across a filled box. Drawings cover each other's words by their z-order.
- **Measured in Word** (Word for Mac, our probe frt, 18 cases, compatibility modes 14 and 15 alike,
  and LibreOffice's .doc copy of it): a body drawing in front covers body text, tables and their
  rules, the header, footnotes, floating tables and frames. A half-clear fill shows the words pale,
  no fill hides nothing, an ellipse hides by its outline. A header's own drawing in front covers the
  header's words, and the body's text prints over it. Word's PDF keeps the covered words in its text.
- **LibreOffice** has it the same but for three: a header's own words, a floating table and a frame
  stay above the drawing. The profile 'libreoffice' follows it.
- **The words** stay in the PDF's text layer, as in Word's, and whole in Markdown, HTML and .docx.
- **Covered text is a loss** (`dropped`, "covered text", one a page, with the number of
  words and the first line), as cut text is, so `strict` refuses it. Word hides the same words, but
  Ream cannot tell that it does: three more files hid words at first, by a misplacement of ours (the
  entry below mended them). A word counts by its middle, under a fill no light comes through; a
  picture in the line is no word, a formula is one.
- **Text under a drawing it should go round** (`wp:wrapSquare`, `wrapTight`, `wrapThrough`) in a table
  cell, a header or a footer was left to be read, since no text went round a drawing there. It does now
  (see "Text round a drawing in a table's cell" and "Text round what a header or a footer holds"). Up
  to mode 14 the words of a header or a footer do not go round it in Word, which hides them (cwh14 1).
- **Found on the way:** a page colour (`w:background`) was painted over everything that stands
  behind the text. It is painted first now.
- **Compared:** 1156 Word files, 226 change (220 under 'libreoffice'), nearly all in the order of painting
  alone, no page count among them. 8 look different, each looked at beside LibreOffice's page. 7 report
  covered text, under each profile: NoFillAttrInImagedata.docx, drawinglayer-pic-pos.docx, fdo74605.docx,
  n758883.docx, tdf108973_foregroundTextbox.docx, tdf121659_loseColumnBrNextToShape.docx and
  tdf124398_groupshapeChart.docx. LibreOffice hides the same words in all of them.
- **Checks:** `tests/front-drawings.test.ts`, 14 cases, and `tests/fixtures/doc/F24-lo-front-drawings.doc`.

### The box a turned drawing is placed by, and `wp:effectExtent` — 2026-12-23, reamkit 1.39.0 (v1 after 44d0b14)

- **Change:** an anchored drawing that is turned, or that states a reach past its edges, is aligned,
  held on the page and wrapped by the box Word gives it (`anchorOfDrawing`, `src/layout/float-position.ts`).
  Its extent as it lies unturned was used for all three, so text ran under a turned picture.
- **Measured in Word** (Word for Mac, modes 12, 14 and 15; our probes rwr, rwf, rwg, rwh and rwi:
  pictures, shapes, groups and VML):
  - The box is the extent about its centre. From mode 14 on a drawing turned by 45° up to, not
    including, 135° (and the same past a half turn) has the extent on its side. Up to mode 12 it
    never has.
  - `wp:effectExtent` is added to that box as it is stated, whatever the turn takes. A VML shape
    states none and has what its turn takes past the box, never less than nothing.
  - `distT/B/L/R` go round that. Text that hugs a drawing (tight, through) goes by the bounds of
    its turned outline, and the reach does not count.
  - An offset names the place of the extent, not of the box. Up to mode 14, where one axis is
    aligned and the other has an offset, the offset is moved by the reach.
  - Up to mode 14 a wrapped drawing is held on the paper at its top edge as at its foot; from 15 on
    the margins hold it.
- **A .doc's** has the box on its side at every turn through a quarter and states no reach (rwf15d and
  rwi15d, LibreOffice's copies of the probes, printed by Word). A picture of a .doc was drawn unturned
  in the turned box; it has its own box, its turn and its flips now. The flips are INFERRED from the
  shapes' rule.
- **LibreOffice** lays a shape on its side in every mode and a picture from 14 on, aligns by the turned
  bounds without the reach, never lets text into their height, and takes no reach from an unturned
  picture. 'libreoffice' follows that. It lets a turned picture stand past the page (rwi 16, 17, 20);
  that is not followed.
- **VML margin areas:** `mso-position-horizontal-relative` left-, right-, inner- and outer-margin-area
  and the vertical top-, bottom-, inner- and outer- ones were read as the column and the paragraph.
- **The .docx writer** keeps a stated reach, and works one out for a turned drawing that states none.
- **Compared:** 1156 Word files, 32 change under 'word' and 'ream' and 14 under 'libreoffice', no page
  count among them. 22 look different, each looked at beside LibreOffice's page. By the place of their
  words, tdf143475_rotatedWord2007image.docx goes from 157 pt off LibreOffice's to 0.2, tdf123622.docx
  from 265 to 2.8 and tdf124594.docx from 67 to 0.4. position-and-rotation.docx and
  tdf143219_ContourWrap_rotate.docx go further off: they wrap tight, the text ran through the drawing,
  and now it clears the bounds where LibreOffice's follows the slope.
- **Checks:** `tests/turned-drawings.test.ts`, 14 cases; each of 25 breaks of the rule fails one.
- **Done since:** a turned DrawingML group (`wpg:grpSpPr/a:xfrm @rot`).
- **Not done:** text beside a tight-wrapped drawing goes by its bounds, not along its outline (4 corpus files have an outline that
  is no box).

### The picture of a slide's embedded object, by its shape's number — 2026-12-23, reamkit 1.39.0 (v1 after 330ab7c)

- **Change:** a `p:oleObj` names its VML shape by number (`@spid`, `_x0000_s1026`). The shape has
  that number as its `id`, or in `o:spid` where the `id` is the object's name; only the `id` was
  read, so the picture was not found and the object was reported as having none.
- **Counted:** of 30 corpus decks with a VML drawing 2 change, three slides in all, each a chart:
  5864.pptx slide 10 (an Excel sheet), Vertiefungsvortrag_elektronik.pptx slides 21 and 25 (Graph).
  All three were looked at beside LibreOffice's.
- **Checks:** a case of `tests/pptx-slide.test.ts` that fails without the change.
- **Not done:** the shape's own line (slide 21 has a thin red frame round the chart in
  LibreOffice's) is not drawn.
- **Not confirmed in Office:** nothing was printed for this change.

### The opacity of a shape's fill and of its line — 2026-12-23, reamkit 1.39.0 (v1 after 80dae6b)

- **Change:** each is drawn at its own (`a:alpha`, §20.1.2.3.1). In a PDF the fill's faded the
  outline too: 42474-2.ppt slide 4 and alterman_security.pptx slide 10 had grey lines for black.
- **A line's own** was mixed into its colour over white, which is wrong on any other ground:
  themes.pptx slides 4 to 6 draw white lines at 20% over green, and they came out solid.
  `StrokeStyle.alpha` now carries it to the PDF, the SVG and the HTML, and to the arrowheads. A
  picture's frame, which has no opacity, keeps the mixed colour.
- **HTML** drew a see-through fill solid; it states `fill-opacity` as the SVG does.
- **In a PDF** the fill's state is set before the shape's transform: a see-through gradient's is a
  soft mask, which stands where the transform of that moment puts it.
- **Counted:** of 247 corpus files with a see-through colour 43 change, one to three pages each;
  a page of each was looked at beside LibreOffice's. tdf149588_transparentSolidFill.pptx's lines
  at 0% are gone, as there.
- **Checks:** `tests/shape-opacity.test.ts` and a case of `tests/vector-graphics.test.ts`, all
  failing without the change.
- **Not done:** a line's gradient (`a:ln` with `a:gradFill`) is not read, nor its opacity;
  backgrounds.pptx slide 2 has a black line for a light one. A PDF/A-1 file with a see-through
  shape holds a transparency state, which that part does not allow; so it was before.
- **Not confirmed in Office:** nothing was printed for this change.

### A date that follows the day a .ppt is opened — 2026-12-23, reamkit 1.39.0 (v1 after 80dae6b)

- **Change:** such a date (`DateTimeMCAtom`, `RTFDateTimeMCAtom`, a deck with `fHasTodayDate`)
  was left empty and nothing said so. It is now a `dropped` loss (feature "text"), one a deck,
  from `Ream.parse`, `convertWithReport`, `createConverter` and in a strict conversion.
- **`now` tells it.** The option that sheets have for `TODAY()` gives the day; no option is new.
  The wall clock is never read. `ReadOptions.now` and `ReadResult.dated` carry it to the reader.
- **Formats:** the index of §2.9.50 and the deck's `formatId` (§2.4.15.2) are taken as `a:fld`'s
  `datetime1` to `datetime13` (§21.1.2.2.4), in the form of the examples there: "October 12,
  2007", "4:28 PM". That index 0 is `datetime1` and so on is our reading: neither document says it.
- **US English only.** Other languages have formats and an order of their own, which the
  document does not give. There, in a deck that states no language, and for the date an
  `RTFDateTimeMCAtom` states as a picture, the field stays empty and is reported, `now` or not.
- **A box with nothing but such a date** is kept, with its ground, where it was dropped whole.
- **Counted:** no corpus .ppt has such a date, so none changes.
- **Checks:** four cases of `tests/ppt-fields.test.ts`, all failing without the change.
- **Not confirmed in PowerPoint**, neither the formats nor their order.

### A paragraph mark a tracked change deleted — 2026-12-23, reamkit 1.39.0 (v1 after 330ab7c)

- **Change:** the paragraph runs into the next one, in a .docx (`w:pPr/w:rPr/w:del`, §17.13.5.15,
  or `w:moveFrom`, §17.13.5.21) and in a .doc (`sprmCFRMarkDel` on the mark). Each reader ended it there, so a
  paragraph deleted whole left an empty one, a deleted list item was still counted, and a section
  whose break was deleted was still a section. The .docx rules are in `src/word/deleted-marks.ts`;
  the .doc's `buildParagraphs` keeps the same.
- **Measured in Word** (Word for Mac, our probes delm14, delm15, delq15, dels15, delt15 and delh15, each
  printed untouched as "final" and saved with every change accepted; compatibility modes 14 and 15
  agree in all 42 cases of the first):
  - Everything is the LAST paragraph's, the one whose mark is left: alignment, spacing, indents,
    style, list, frame, `w:pageBreakBefore`, though it be empty and the first a heading. The
    letters of the first take its style. Any number of them join so.
  - A content control does not keep two paragraphs apart, nor does a table deleted whole: two
    items of a list on either side of one are one item. Body text before such a table takes the
    bold, the capitals and the centring of the heading after it, an empty one too (delh15).
  - Before a table, and at the end of a cell, a note, a header or a text box, there is nothing to
    join: text that is left stays a paragraph of its own, one with none is gone. A cell keeps the
    one paragraph it has, and a document its last.
  - A section's break goes with its mark, before a table too, and the text has the next section's
    page. If that one names any header or footer, its own hold, and what it does not name is the
    section's before both; if it names none, it takes all those of the section that is gone, but
    not its `w:titlePg`.
- **Where Word's two prints differ** the untouched one is followed: "accept all" pulls the text
  before a table into its first cell, and takes a cell away whose last mark was deleted. A row
  whose every mark is deleted but not the row itself is left out, as "accept all" has it; the
  untouched file prints an empty row there.
- **Compared:** the 1133 Word files of the corpus, 9 change, errors 20 before and after, each looked
  at beside LibreOffice's page. n830205.docx is one page and not four, delins.docx and 58067.docx
  lose the empty lines of what was deleted, tdf115212.docx, tdf123460.docx, tdf104797.docx,
  tdf107969.docx and tdf125894.docx (whose text leaves its frame) join as Word does. In 53446.doc a
  paragraph before a table that was deleted takes the look of the empty heading after it. No word
  that is not deleted is lost, but for n830205.docx's footer, which belongs to a deleted section
  while the last one names a header of its own.
- **Checks:** `tests/deleted-marks.test.ts`, 29 cases, most of them built as a .docx and as a .doc;
  21 fail without the change.
- **A .doc in Word:** one is printed, delh15d.doc, LibreOffice's copy of delh15. All six cases come
  out as ours do, words and places. The copy states the deleted marks but not that the table's rows
  are deleted, so the text before the table keeps its own look there. A .doc whose table states it,
  as 53446.doc's does, goes by the .docx's rule and is not measured.
- **Not done:** a deleted mark at the end of a table's cell inside another cell, in a .doc.

### Text a tracked change deleted, in a .doc — 2026-12-23, reamkit 1.39.0 (v1 after 3f5f1bb)

- **Change:** it is left out: a run with `sprmCFRMarkDel` (0x0800, [MS-DOC] §2.6.1; sprm 65 in a
  Word 6.0/95 file) printed as live text. 53446.doc, a contract, had "13,44430,000" in its table
  for "30,000", and "09/1728/99" at its foot for "09/28/99". What a change inserted
  (`sprmCFRMarkIns`) stays, as plain text.
- **Where:** the text, tables, headers and footers, notes, text boxes; a picture, a drawing, a
  note's reference (the note goes with it), a field or the part of its result an update replaced.
  A field's marks go together, by its first mark: one left open would hide the text after it.
- **Rows:** a table row goes with its own mark (the TTP's), or with every mark in it, and a table
  with its last row. 53446.doc's deleted table carries the change on every mark, the TTPs' too;
  LibreOffice leaves its empty grid.
- **As the .docx reader does** with `w:del`: nothing is reported. A deleted paragraph mark has an
  entry of its own, above.
- **Compared:** 1 of the 12 corpus .doc files changes. 53446.doc's words against LibreOffice's,
  the whole document: one paragraph more in ours, "This proposal contemplates…", which carries no
  deletion in the file, before the deleted table; "(1st)" and "(20th)" are one word in ours; the
  tables break across pages elsewhere. No other word differs.
- **Checks:** `tests/doc-deletions.test.ts`, 14 cases, all failing without the change.
- **Not confirmed in Office:** nothing was printed for this change.

### The fill and the outline of letters (w14:textFill, w14:textOutline) — 2026-12-23, reamkit 1.39.0 (v1 after 6d3a71c)

- **Change:** both are read. Ream wrote them and did not read them, so a copy of a watermark
  drawn by its outline alone (tdf114308.docx) came back blank.
- **Measured in Word for Mac** (probes tof15, tof14 and tof12, 25 cases each: alike in
  compatibility modes 15, 14 and 12):
  - The fill is drawn over the run's `w:color`; underlines take it too. A `w:color` nearer the
    run than the fill's style wins over it, and then the letters are solid.
  - `w14:alpha` is how much shows through. `w14:noFill` draws no letters, only their outline.
  - An outline of no `w14:w`, of 0 or of `w14:noFill` is none, and turns a style's off. One that
    names no fill is black. A `w:color` leaves a style's outline standing.
- **'libreoffice'** draws as LibreOffice 26.8 does on the same probe, all 25 alike: no outline,
  the letters in `w:color`, and of the fill only how much shows through. WordArt it draws by both.
- **Differs from Word:** a gradient is drawn in its mean colour, a dashed outline solid, and an
  outline the page shows through in the paler colour it has on white, also in a written copy.
- **White letters with a shadow or a glow** show by that alone in Word (tofs15). Ream draws
  neither, so they get an edge 0.4 pt wide in its colour; the width is Ream's own.
- **INFERRED:** that a nearer `w:color` makes letters solid was measured over a solid fill only,
  not over a transparent one or none.
- **Not read:** `w14:glow` and `w14:shadow` but for that edge, `w14:reflection`, `w14:props3d`.
- **A PDF's** text outline of width 0 is the thinnest line there is, and is kept 0.1 pt wide.
- **Checks:** `tests/text-effects.test.ts`, 12 cases.
- **Counted:** 8 of 1156 corpus files change under 'word' and 'ream', 2 under 'libreoffice';
  none has a new loss. bib-chernigovka's title is orange now, as the file says; it was black.

### WordArt and watermarks of a .doc — 2026-12-23, reamkit 1.39.0 (v1 after 6d3a71c)

- **Change:** a shape of a .doc that is a text path ([MS-ODRAW] §2.3.22) is drawn as VML's is:
  the watermark of Word's Design > Watermark in each type of header, and WordArt on the page.
  It was left out and reported as a loss. One reading serves both formats (`word-art.ts`).
- **What is read:** the words, their face, bold and italic, whether the ink fills the box
  (`gtextFShrinkFit`, VML's `trim`), the shape's fill, opacity and line, and the curve of its
  type. A flag counts where its "use" bit is set; without one, types 136 to 175 are text paths.
- **Pictures** of a .doc keep their contrast and brightness, so a picture watermark is as pale
  as it says (`wash`).
- **Measured in Word for Mac** (wmk15 and wart14 as .doc by LibreOffice, and wmkf1, the same with
  its flags patched): place, size, turn, mirroring, colours and washout are the .docx's on every
  page. A shape stored at 30 degrees and mirrored left to right prints 30 degrees the other
  way (wmk15d page 9), as 47b69d3 has it; no other turn with a flip was printed from a .doc.
- **Differs from Word:** with `gtextAlign` at 5, "word justify", Word sets the letters thin and
  far apart. LibreOffice writes that value for all WordArt and draws the letters full, and so
  does Ream. With 0, 1 and 2 Word draws them full too, whatever the other flags say.
- **A shape beside its paragraph's words** no longer opens a second page where that paragraph
  opens one (wart14 6).
- **INFERRED:** WordArt that stands in its line with no SHAPE field round it is read from its
  picture record (PICF, [MS-DOC] §2.9.192). No file of ours by Word holds one.
- **Not done:** `gtextAlign`, letter spacing, vertical letters; a .doc's cropped pictures.
- **Counted:** none of the corpus's 21 .doc files and none of the 25 .docx files with WordArt
  changes; no .doc there holds any. **Checks:** `tests/doc-reader.test.ts`, 6 cases more, and
  its fixture `F23-lo-watermarks.doc`.

### Windows, clips and pies of a WMF picture — 2026-12-23, reamkit 1.39.0 (v1 after 47b69d3)

- **Clip:** a clip stays where it is on the page when the window moves on; it was held against the
  new window. The words of three of four coloured bands of 41246-2.ppt slide 3 were gone.
- **Clip lifted:** `META_SELECTCLIPREGION` takes the place of the clip so far. Regions are not
  modelled, so what is under one is drawn whole. The record was passed over, and a file that cuts
  to an empty rectangle and lifts the cut lost what followed: the figure of
  ae.ac.uaeu.faculty_nafaachbili_GeomLec1.pptx slide 10, the axis words of tdf133448.docx, the
  legend and the points of 23884_defense_FINAL_OOimport_edit.ppt slide 25.
- **Window:** `META_SAVEDC` keeps the window with the rest ([MS-WMF] §2.3.5.11 and §3.1.5), and
  `META_SCALEVIEWPORTEXT` (§2.3.5.12) gives a window a share of the picture: 37625.ppt slide 16 is
  two charts inside one picture. All is told in the units of the window the first thing was drawn
  through, and that window is the picture's box. A placeable header's box is used only where no
  window is stated, since it counts in a unit of its own.
- **Pie, chord, arc:** drawn (§2.3.3.13, §2.3.3.2, §2.3.3.1). The table had a wrong number for the
  pie, 0x0922 for 0x081A, so it was not even noted as skipped.
- **Counted:** 5 of the 162 corpus files that hold a metafile or are a .ppt change, each on one
  page, all as LibreOffice has them. No page of Office was printed.
- **Not done:** `META_EXCLUDECLIPRECT` and regions; a viewport set outright (three thumbnails, not
  drawn); a pen of no width is drawn as one unit wide, thicker than LibreOffice's.
- **Checks:** `tests/metafile.test.ts`, five new cases, which fail without the change.

### The words of a slide with an empty placeholder, .ppt — 2026-12-23, reamkit 1.39.0 (v1 after 47b69d3)

- **Change:** a placeholder's words are found where an empty one stands before it. A shape names
  its words by the place of their header in the slide's list ([MS-PPT] §2.9.78 and §2.9.41), and
  an empty text has a header alone; we counted the texts. Slide 1 of
  2cade576206d5bf9a89479446973deeda5a9b549.ppt has an empty title and lost its list of five lines.
- **Counted:** 1 of 12 .ppt changes, as LibreOffice has it.
- **Checks:** a case of `tests/ppt-reader.test.ts`, which fails without the change. LibreOffice's
  pages of 11 decks (it has none of the twelfth) were searched for words ours lack: what is left
  are words of a metafile, two charts and WordArt, and other line ends.

### Slide numbers, dates and footers of a .ppt — 2026-12-22, reamkit 1.39.0 (v1 after 47b69d3)

- **Change:** a field in the text of a slide or a master shows what it stands for. The file keeps
  a "*" in its place and an atom after the text that names the place and the kind ([MS-PPT]
  §2.9.47 to §2.9.52); the "*" was printed. 23884_defense_FINAL_OOimport_edit.ppt had one at the
  foot of all 30 slides, 2cade576206d5bf9a89479446973deeda5a9b549.ppt "Page *" on all 11.
- **The number** counts from the deck's `firstSlideNumber` (§2.4.2). All 12 corpus decks have 1.
- **The date** (`GenericDateMCAtom`) is the words the deck states (`fHasUserDate`, §2.4.15.2), and
  the footer likewise. The day the file is opened (`fHasTodayDate`, `DateTimeMCAtom`,
  `RTFDateTimeMCAtom`) is not in the file: see the entry of 23 December for it.
  A slide has no header, so that field is empty too.
- **The master's number, date and footer boxes** keep the words round their field ("Page *").
  Where the deck keeps them off the title slide (`fOmitTitlePlace`, §2.4.2), no slide with the
  title slide's layout (§2.13.25) has them, the last one of 37625.ppt too, as in LibreOffice.
- **A "*" with no atom** is the file's own: 42474-2.ppt slide 8 has it as a multiplication sign.
- **Counted:** 3 of 12 .ppt change. All 41 slides of the first two show their own number; two of
  each, slide 29 of 37625.ppt and slide 8 of 42474-2.ppt were looked at beside LibreOffice's.
- **Checks:** `tests/ppt-fields.test.ts`; eight of its nine cases fail without the change.
- **Not confirmed in PowerPoint:** no print of a .ppt from it has been looked at.

### A Word text box: what it shows of its text, and how large it is — 2026-12-22, reamkit 1.39.0 (v1 after where a table stands)

- **Change, measured in Word for Mac** (22.12, our probes tbx, tby, tbz, tch, tci,
  tcj, tct, tcu, tcv, rrs, lcv, wrn, wrl and wrc, modes 14 and 15 alike; LibreOffice's PDFs of
  the same):
  - **Text with no room is cut**: down between the top and bottom insets, across at
    the box's sides or its preset's text rectangle, outward to whole points; in
    vertical text and in a turned box likewise. Tall text begins at the top
    whatever the anchor. A picture wider than the text ends at the right inset.
  - **The words stay in the PDF behind the clip**, as Word's own PDF keeps them, so
    a search and a reader's text layer still have them. `.md`, `.html` and `.docx`
    hold the whole text. A line that cannot be read, its letters' feet or the
    middle of a word past the cut, is a `dropped` loss, one a page (feature "text
    box", with the first line quoted), so a strict conversion stops. Lines that
    lose their tails are not counted.
  - **In a font no face is had for the text is not cut.** Only a metric twin
    (Calibri, Cambria, Arial, Times New Roman, Courier New) or the document's or
    caller's own face is as wide and as tall as the font; another stand-in may
    take a line more than Word does, and that line must not vanish. A choice, not
    Word's rule.
  - **The first paragraph's space before** is kept, at any anchor and in a box that
    grows; an automatic one is none.
  - **A word wider than the box is broken by letters**, as on the page. It was only
    with six letters on either side. Text the drawing engine sets keeps that floor.
  - **A box that does not wrap its text** (`wrap="none"`, VML
    `mso-wrap-style:none`) is as wide as its longest line with the indents and the
    insets, narrower or wider than it states, and is placed and turned by that
    width; its height stays. A line is broken where the column or the cell it is
    anchored in ends, and vertical text, whose height goes by the text, where the
    page's text does. It takes no share of the page. Such a box holds the page
    number of many a footer, centred: it stood at the left of the stated width
    (tdf131594.docx).
  - **A share of the page** (`wp14:sizeRelH/V`, `mso-width-percent`): each side is
    taken on its own, and the other stays as stated, where it was scaled along. No
    picture takes one. A box of vertical text takes none of its width.
  - **A locked canvas** (§20.3) is one picture: its words, insets, indents and rules
    shrink with it. fdo76249.docx's logo reads "Proyecto ATHENA" at 11 pt beside
    its statue, where 66 pt letters ran across the page. Its text takes nothing of
    the document's styles: ten canvases print alike to the pixel under a Normal of
    bold red italic, set right, with space around it and double lines (lcv14s). The
    labels of fdo78658.docx stood over the middle of their boxes by the space after
    its paragraphs. A text box of Word's is cut and narrowed where a canvas's is not,
    so a .docx copy, which has text boxes for it, leaves out `wrap="none"` and the
    insets that give the text no place.
- **VML boxes**: `inset` side by side with its defaults, `v-text-anchor`,
  `mso-fit-shape-to-text` shrinking and growing, the last of a property stated
  twice, and vertical text: `layout-flow:vertical` runs down from the right, with
  `mso-layout-flow-alt:bottom-to-top` up from the left. Its insets are the box's
  physical sides, its anchor goes across the width, and a fit sets the width. In a
  box turned the way its text runs the copy says neither `vert` nor `upright`,
  which is the same line to DrawingML.
- **`'libreoffice'`** takes no share of a VML box's size, reads no
  `v-text-anchor` and no VML wrap style, keeps a box's width and lets text that does
  not wrap run on past it, widening the box only where it is fitted to its text, only
  grows a VML box, turns a vertical text's insets with it,
  and shares the width of a DrawingML box of vertical text.
- **Skills:** `convert-documents`' strict conversion has one more reason to stop; the
  loss says what it is. `scope.md` says what is cut and what is left whole.
- **Checks:** `tests/text-box-cut.test.ts`, 17 cases, `tests/text-box-unwrapped.test.ts`,
  8, `tests/vml-text-box.test.ts`, 11, and `tests/word-drawing-scale.test.ts`, 6. Word's
  PDFs: nothing off in tbx, tch, tci, tcj, tct, tcu, tcv, rrs, wrn, wrl and wrc, but
  for a box of one space. Of the copies of the 145 files that change with this commit
  or the one before it, laid out against their originals, 142 stand within half a
  point and the furthest 1.3 points off (fdo78658.docx, a locked canvas).
- **Corpus:** of 1156 files 78 change under `'word'` (21 nearer to LibreOffice's pages, 5
  further), 79 under `'ream'`, 73 under `'libreoffice'` (25 nearer, 4 further). Text
  is newly cut, and `strict` refuses the file, in date_field_in_shape.docx,
  fdo74605.docx and groupshape-child-rotation.docx, and under `'libreoffice'` in
  groupshape-sdt.docx, whose box is off the page.
- **Open:** a box that does not wrap keeps its stated width in a chain of boxes. Word
  fits a canvas's shapes, and the words that spill out of them, to the frame; Ream fits the canvas's stated space. A canvas scaled unevenly
  stretches its letters in Word. LibreOffice keeps a canvas's letters at their
  size, cuts nothing in a VML group and turns no box of vertical text;
  `'libreoffice'` follows Word there. `layout-flow:vertical` with
  `mso-layout-flow-alt:top-to-bottom` is set as vertical and Word sets it level
  (tbz 20). A VML share of the size is 0.6 to 1.4 pt too much.

### A stated row height is without the cells' margins — 2026-12-23, reamkit 1.40.0 (v1 after a09e8cf)

- **Change:** in a Word document a row's least height (`w:hRule="atLeast"`, or none) has the top and the bottom margin of
  its cells on top of it, an exact one the bottom margin alone (`layoutTableRow`, `src/layout/styled-layout.ts`). Both
  are the widest any cell of the row has, a cell merged into the one above not counted, as for the row's text. The rules
  come on top, as before. In HTML the row's `height` has the margins in it, for a browser counts the padding there.
- **Measured** (our probes trh15, trm15 and trp15, trp14, trp12; Word for Mac, modes 15, 14 and 12, all alike; ours is
  within 0.3 pt of each table):
  - Under margins of 8 and 4 pt a row of at least 50 pt stands 62 pt high, whether both cells state them, one of them, or
    one states the upper and the other the lower; one of exactly 50 pt stands 54. Text has the stated height to itself:
    four lines of 11.5 pt leave it.
  - The margins of the table, of its style (`w:tblCellMar`) and of the cell (`w:tcMar`) count alike.
  - `w:vAlign` places the text in the higher row.
  - A row broken over two pages needs its least height with the margins on the first: one of at least 60 pt goes to the
    next page whole where 58 or 66 pt are left, and is broken where 76 are. LibreOffice breaks it at 58 and 66 too.
  - LibreOffice stands the rows as high, the 11 tables of trn (no rules, spans, tables in cells) as well.
- **Counted:** 4 of the 1156 Word files of the corpus change, in every layout profile alike, and none has more pages.
  tdf123104 and 60329.docx come nearer LibreOffice's page, tdf102466 and tdf105688 move by less than 2 pt.
- **Not touched:** slides, sheets and PDFs, whose rows have their margins in their height. The rule holds for a Word
  document in every layout profile.
- **Inferred:** a drawing that stands by its cell's bottom goes by the stated height.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/stated-row-heights.test.ts`.

### Text on its side in a table's cell — 2026-12-23, reamkit 1.40.0 (v1 after a09e8cf)

- **Change:** in a Word document a cell whose text stands on its side (`w:textDirection` `btLr`, `tbRl` and their kin) asks
  its row for no height. The row is as high as its level cells and its stated height ask, and the text is broken at that
  height (`setSidewaysCells`, `src/layout/styled-layout.ts`). Before, the row grew until the longest paragraph stood in
  one line. PowerPoint's and Excel's turned cells keep their own rules.
- **Measured in Word** (Word for Mac, mode 15, our probes trc15, trd0 without a mode, tre15, trg15, trh15, trk15; ours is
  within 0.3 pt of each table):
  - `w:vAlign` places the lines across the cell, from the side their tops face. Lines that need more than the cell's width
    begin at that side and are cut at the other. `w:jc` and the indents work along the lines, the spaces between
    paragraphs across them.
  - A cell merged over several rows is as long as they are together, less the table's last rule. So is a level one: its
    text stands clear of the rule under the table (tre 17 and 18).
  - A row broken over two pages keeps the whole text in its first part, broken at that part's height. LibreOffice takes
    such a row to the next page whole.
  - A row with nothing but such cells, and no stated height, is one line high: the line of the last paragraph mark in its
    first cell, in that paragraph's line spacing and with its space after, not the one before; and the row's margins. A
    level cell beside them, even an empty one, makes it a common row. LibreOffice gives it no height.
- **Counted:** 6 of the 1156 Word files of the corpus change, none its page count. cell-btlr and tblr-height come right
  against LibreOffice, bnc865381, tdf127814 and tdf48658 move by less than a point. In table-btlr-center the cell
  is merged over rows whose marks are hidden (`w:hideMark`): Word makes them hairlines as we do, and breaks the word there
  as we do (our probe trv15, each table within 0.1 pt); LibreOffice gives them a line each. The copy of table_test2.pptx,
  whose merged turned cell put it on two pages, has one.
- **Drawings:** one on a line of such a cell is a letter of that line, turned with it, and asks for no height either, as
  in LibreOffice (our probe trs15, both within 0.1 pt).
- **Inferred:** the automatic space after (`w:afterAutospacing`); the space between two paragraphs in a slide's turned
  cell, which counts now too (no deck of the corpus has any).
- **Not done:** the borders and the shading of a paragraph on its side.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/sideways-cells.test.ts`, `tests/table-parser.test.ts`.

### Cells that hide their end-of-cell mark — 2026-12-24, reamkit 1.40.1 (v1 after 85150a4)

- **Change:** `w:hideMark` (§17.4.20) hides the line of the end-of-cell mark alone, that is of a cell's last paragraph where
  nothing is in it.
  - An empty paragraph over it counts like any other. We left out every empty one, so words under an empty line hung out of
    their row, 24 pt and more over what came after the table (trz15, sixteen places within 0.3 pt of Word's).
  - A last paragraph that holds a picture counts. Its height was left out.
  - A document that opens with a table whose first cell holds nothing but its mark has the first row as high as that mark's
    line, hidden or not. The marks beside it do not count, nor does one under text, one of a later table, section or
    page, of a nested table, a header or a footer (trv15, trw15, trx15, trb16, and try15 with a cell on its side, each
    within 0.3 pt).
- **LibreOffice** leaves the marks out of a row only where each of its cells is one empty paragraph that hides its mark and none is merged with
  a cell of another row; else it counts them all (trb16 and tra16, 0.5 pt of rules apart). The profile does so now.
  It has no rule for the first row.
- **Counted:** 20 of 1156 corpus files have such cells. Four change to the eye (fdo76316.docx, lvlPicBulletId.docx,
  table-btlr-center.docx, tdf123104.docx), one in its bytes alone (bug59058.docx); under `'libreoffice'` bnc865381.docx too. No page
  count does. There each comes nearer to LibreOffice's page: table-btlr-center from 56.6 to 1.5 pt, tdf123104 25.7 to 0.4,
  lvlPicBulletId 15.2 to 10.0, bnc865381 1.7 to 0.5.
- **Not done:** a `.doc` says it too (`sprmTCellFHideMark`); we don't read that. A row of bare marks is 1 pt higher than LibreOffice's.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/hidden-cell-marks.test.ts`.

### The direction of a `.doc`'s cells, frames and sections — 2026-12-24, reamkit 1.40.1 (v1 after 783c516)

- **Was:** a `.doc`'s turned cells, frames and sections were drawn level, with no loss told.
- **Now read** (`TEXT_FLOWS` of `doc-text.ts`): the text flow of a cell (`tcgrf` bits 2 to 4, and `sprmTTextFlow` 0x7629 over
  it, the last range that names the cell), of a frame (`sprmPFrameTextFlow` 0x443A) and of a section (`sprmSTextFlow` 0x5033).
  1 is `tbRl`, 3 `btLr`, 5 `tbRlV`; 0, 4 and any other are level. They are drawn, written and told of as a `.docx`'s.
- **By [MS-DOC]** (TextFlow, CellRangeTextFlow, FrameTextFlowOperand). The bits of `tcgrf` are DEDUCED: the three left
  between the horizontal and the vertical merge.
- **Sections, INFERRED from the numbers:** `sprmSTextFlow` holds an MSOTXFL, in which 1 and 3 are both down, 3 with every
  letter turned. That is what Word makes of a `.docx` section's `tbRl` and `btLr` (our ea3), so it has one number for each
  name in cells and sections alike.
- **A section whose lines run from the left** (`tbRlV`, `tbLrV`, a `.doc`'s 5) is still drawn level, now with a loss told,
  and a written `.docx` keeps its direction (`SectionProperties.undrawnTextDirection`).
- **Not done:** a level flow whose East Asian letters alone are turned (4, `lrTbV`): neither drawn nor told.
- **Counted:** none of the corpus's `.doc` files states a direction, and no `.docx` section a `V` form.
- **Skills, docs:** `guides/scope.md`; no option changes.

### Which lines have East Asian letters upright in Word, measured — 2026-12-24, reamkit 1.40.1 (v1 after 783c516)

- **Corrects** "The loss of East Asian letters in lines that run down" below, which had cells, frames and `btLr` sections wrong.
- **Measured in Word for Mac, mode 15** (our ea2: six cells and three frames; ea3: five sections; 縦書き beside Latin letters):

  | | `tbRl` | `tbRlV` | `btLr` | `tbLrV` | `lrTbV` |
  | --- | --- | --- | --- | --- | --- |
  | cell (§17.4.71) | down, all turned | down, upright | up, all turned | down, upright, lines from the left | level, those letters alone turned |
  | frame (§17.3.1.41) | down, all turned | down, upright | up, all turned | – | – |
  | section (§17.6.20) | down, upright | down, upright, lines from the LEFT | down, all turned | as `tbRlV` | level, those letters alone turned |

- **Change:** a cell with `tbRlV` or `tbLrV` and a frame with `tbRlV` were drawn level, with no loss told; their lines run
  down now, and the loss tells of East Asian letters in them (`CellProperties.uprightEastAsian`; a frame's paragraph keeps
  `tbRlV`). `tbRl` cells and frames and `btLr` sections are drawn as Word has them, and no loss is told of them any more. A
  written `.docx` keeps `tbRlV`, and a slide's cell with `eaVert` or `mongolianVert` goes back so.
- **Not done:** drawing the letters upright; the lines of `tbLrV`, which run from the left; `tbRlV` and `tbLrV` sections, which
  are drawn level (told of since, in the entry above); `lrTbV`; a frame with `tbLrV` (not measured).
- **Counted:** no `.docx` of the corpus states any of the `V` forms, and no page changes.
- **Skills, docs:** none; no option changes.

### Upright East Asian letters in a written .docx — 2026-12-24, reamkit 1.40.1 (v1 after the entry below)

- **Change:** `eaVert` and `mongolianVert` (§20.1.10.83) were written as `vert`, and Word laid Han, kana and Hangul on
  their side in the copy. The slide reader now keeps `uprightEastAsian` as the Word readers do since a79ca20, and the
  writer states `eaVert` for both: the model does not tell in which order a Mongolian text's columns run.
- **Measured in Word (our ea1, Word for Mac):** in a box with `eaVert` 縦書き stands upright under the turned Latin letters; in
  one with `vert` and one with `vert270` it lies with them.
- **Counted:** the copies of two decks change (tdf169825_vertical_layouts, sample_pptx_grouping_issues), and one `.docx` has
  such a box. Their words are Latin, and stand as before.
- **Skills, docs:** none; no option changes.

### A bullet wider than its indent in a written .docx — 2026-12-24, reamkit 1.40.1 (v1 after the entry below)

- **Change:** on a slide the words begin right behind a bullet wider than the room its indent leaves it. In Word the tab
  between the two goes on to the next stop, up to half an inch away. The writer left the tab out for a picture only,
  whose width it knows; now it does for characters too, by the widths of the standard faces (`bulletWide`): the face's own
  for Arial, Times New Roman and Courier New, Helvetica's for others, Zapf Dingbats' for what those lack. Calibri's • is
  0.498 of the size, a face of text has ● ■ and their like at 0.604 and ▪ ▫ at 0.354 (Arimo, Tinos and Carlito alike). A
  character of no known width keeps its tab.
- **Counted by the layout itself:** 62 such points in 9 of 496 decks (12 of them ➥ at 27.9 pt in an indent of 18, in
  2cade576….ppt; 187 more have no indent, which had no tab before). None is within a point of its indent, so an
  estimate tells them apart. The copies of 8 decks change by it, none its page count.
- **Skills, docs:** none; no option changes.

### A diagram's words in a written .docx at the size that fits — 2026-12-24, reamkit 1.40.1 (v1 after a79ca20)

- **Change:** the words of a SmartArt our engine laid out ask for up to 65 pt and leave the shrinking to who draws the box
  (`shrinkToFit: true`). The layout shrinks them; the written copy kept the size asked for, and Word cut them. The writer
  now states the largest size that fits (`withWordsFitted`): by the widths and heights it estimates boxes with already
  (`atMostHigh`), in half points (§17.3.2.38), with no word broken. The writer has no fonts, by its contract, so a word may
  come out a little smaller than on the slide. Words that state no size are given one where they are fitted.
- **One figure of its own:** Calibri's letters are counted 1.07 times Helvetica's here; 99 of 100 English words stay within
  that in Carlito, the open face of its widths. A face not known stays at 1.25.
- **Not changed:** a slide's own `a:normAutofit`. With a `fontScale` the copy has the scaled size; without one PowerPoint
  found the words to fit (see "A slide's text at the size PowerPoint settled on"), and the copy keeps the size stated.
- **Measured in Word (our nfit15, Word for Mac, mode 15):** 40 pt words that do not fit stay 40 pt and are cut, with
  `a:normAutofit` and with `fontScale="50000"` alike: Word shrinks nothing, and reads no scale.
- **Counted:** 11 of the 39 corpus files with such a diagram change to the eye in their copy, none its page count. In 94 words compared
  the size is 0.976 of the slide's on average, 0.78 at the least, 1.04 at the most; none is cut or broken, where words were
  in ten of them. The pages of the 39 files, and of 13 other decks with `a:normAutofit`, are the same to the byte.
- **Skills, docs:** none; no option changes.

### The loss of East Asian letters in lines that run down, in Word files — 2026-12-24, reamkit 1.40.1 (v1 after ee6774d)

- **Change:** in lines that run down Word stands Han, kana and Hangul upright and turns only the other letters; ours turn
  them all. Decks told of that since 3843d4a; a `.docx` and a `.doc` do now, once a document, in the same words
  (`tellOfVerticalWords`): for a cell (§17.4.71), a frame (§17.3.1.41) and a section (§17.6.20) of the directions measured
  since (the entry above), a box with `eaVert` or `mongolianVert` (§20.1.10.83), a VML one with
  `layout-flow:vertical-ideographic`, and a `.doc`'s box with text flow 1. The model keeps the last three as
  `uprightEastAsian`, which nothing draws by yet.
- **Which is which:** LibreOffice saves `eaVert` as text flow 1 in a `.doc`, and `vert` as none (our ea1.docx);
  fdo74605.docx has `eaVert` with `vertical-ideographic` in its fallback. **INFERRED:** the letters of `vert`, of VML
  `vertical` and of text flows 3 and 5 are all turned.
- **Counted:** no `.docx` or `.doc` of the corpus holds such letters in such lines (one box and one cell, both with Latin words).
- **Not done:** drawing them upright; a cell's and a section's direction in a `.doc`, which are not read (none of the 21 `.doc`
  files states one); `w:eastAsianLayout` `w:vert` and `w:combine` (0 `.docx`).
- **Skills, docs:** guides/scope.md says it; no skill speaks of it.

### The words of a turned box of a SmartArt upright — 2026-12-24, reamkit 1.40.1 (v1 after 780177d)

- **Change:** a SmartArt whose drawing the file does not hold is laid out by our engine, and a box its layout turns
  (§21.4.3.5 `dgm:shape@rot`) had its words turned with it: upside down at 180°. The engine now writes the frame of a box's
  words (`dsp:txXfrm`) as PowerPoint stores it: the preset's text area (§20.1.9.22) of the shape as it is turned, its turn
  undone. A box turned a quarter has its own frame's sides exchanged, so that it fills its room when it is turned. The box of
  a cell that the engine divides itself is turned as well (the panel of a Vertical Block List: round corners at the right).
  A layout's `autoTxRot` `none` (`ST_AutoTextRotation`) leaves the words turned with the box.
- **Evidence:** the drawings PowerPoint stored in the corpus. Of 317 boxes with words, 273 have their words' frame on our
  text area within 0.1 pt, turned or not (roundRect 197 of 207, round2SameRect turned a quarter 9 of 9, gears, ellipses);
  the rest are of layouts that give the words a node of their own. A home plate turned by 180° keeps its whole box (4 of 4,
  one deck): not followed, no layout run here has one.
- **Counted:** our engine lays out a diagram in 37 of 496 decks and 2 of 1156 Word files. 17 decks change, none its page
  count: in four the words or the boxes were turned wrongly (smartart-missing-bullet, smartart-autofit-sync,
  smartart-cycle-matrix, smartart-vertical-block-list), in the others the words move into the area of their shape, as in
  LibreOffice (smartart-maxdepth: "second" was cut by the notch of its arrow). The written `.docx` have the same; Markdown
  is as it was.
- **Not done:** the words of such a diagram stand in a written `.docx` at the size the layout states, not at the one that fits.
- **Skills, docs:** none speaks of it.

### Lines spaced under 100 % — 2026-12-24, reamkit 1.40.1 (v1 after 301c1c5)

- **Change:** a line of a Word document whose `w:spacing` asks for less than single (§17.3.1.33, `w:lineRule="auto"` under 240)
  is scaled whole, what is under its words too. We kept that part full and cut all of it over the words, which stood too
  high by the descent times what is cut: 0.7 pt at 90 % in 28 pt type, 2.1 at 70 %.
- **Measured** in Word for Mac: probe ltu15, Calibri, Arial, Times New Roman and Cambria of 28 pt at 40, 50, 60, 70, 80, 90 and 95 %, two sizes in
  one line, a table's cell. All 76 baselines stand within 0.27 pt of the rule; before, up to 4.4 off. The heights were right.
- **LibreOffice** stands the baseline of such a line four fifths of its height down, scales the pictures in it too, and
  scales no line to less than half (ltu15, ltp15 through LibreOffice itself, 0.1 pt). The profile does so now.
- **INFERRED:** a picture in a tight line in Word: its foot is lowered with the words.
- **Counted:** 18 of 1156 corpus files state such a spacing in a paragraph or a style, besides the 21 `.doc`. Eight change, words
  move in four of them, by 1.9 pt at most, and no page count does (drawing.docx, n820504, tdf105688, tdf121045, tdf123435, tdf123636, tdf125936, tdf134902). None moves
  away from LibreOffice's page under its profile, four come nearer by 0.04 to 0.27 pt a word.
- **Not done:** LibreOffice sets a face's own line gap under the line, where our profile for it has it over the words.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/word-line-heights.test.ts`, "a line spaced under 100 %".

### Where a Word table stands and how wide it is — 2026-12-22, reamkit 1.39.0 (v1 after the drawings lifted out of their lines)

- **Change, measured in Word for Mac** (22.12, our probes nst, nsb, nsc, nsd,
  tbw, tbz, tca to tcg and tck to tcn, modes 14 and 15; LibreOffice's PDFs of the
  same). In mode 15 a table's edges are its rules' outer sides, up to mode 14 its
  cells' text:
  - **Up to mode 14 a table hangs out of the column by its first cell's margin
    only where it, or the style that applies to it, states an indent**, 0
    included, as Word's own "Normal Table" does. It was wherever a default style
    was. A `w:tblStyle` that names no style of the file is the default one.
  - **Alignment.** A centred or right-aligned table has no indent. One wider than
    its room spills on both sides, a right-aligned one to the left. In a cell, a
    text box and a header the same as on the page; nothing hangs out there.
  - **`w:bidiVisual`** begins at the right and counts its indent from there.
    LibreOffice does not turn the table round.
  - **Room of an automatic width:** from where the table begins to the column's
    right edge, up to mode 14 a last cell's margin past it, both margins where it
    is centred, right-aligned or floats. The saved grid gives way to that.
  - **100 %** is the column in mode 15 and the column and both margins up to 14,
    whatever the alignment; an indent moves the table and takes nothing off it.
    In a cell it is the cell's inner width.
  - **A table in a cell takes the outer one's layout:** in a fixed one its cells'
    widths, else its grid, past the cell if they are wider; in an autofit one its
    text decides within the cell, even where it says it is fixed. Only a stated
    width or a long word makes the outer cell wider.
  - **A floating table (`w:tblpPr`):** up to mode 14 its cells' text stands in the
    box it is placed by and an indent adds to `tblpX`; in 15 its rules do and the
    indent is not read. Its own `w:jc` centre or right goes before `tblpX` and
    `tblpXSpec`. `inside` and `outside` go by the page's parity. In a cell it is
    placed within the cell's text. Text fills both sides of it, and a word wider
    than the room goes below.
  - **The empty paragraph that ends a cell after a table** has no height; a space,
    a break, a hidden run or an anchored drawing in it keeps it. A
    `w:pageBreakBefore` on the first paragraph of a table that opens a cell breaks
    before the row.
- **`'libreoffice'`**: the saved grid stays, percentages are of the column alone, a
  floating table's own alignment and indent are not read, `inside` and `outside`
  are the left, and the text's distance stands between a floating table and the
  edge it is placed by.
- **Written:** a `.docx` copy keeps `w:bidiVisual`, and states the margins and the
  indent of a table whose style states none (`TableApart`, `TableInset`,
  `TableInsetApart`). HTML gives such a table `dir="rtl"`.
- **Skills:** none. `scope.md` says where a table stands and what holds its width.
- **Checks:** `tests/word-table-stand.test.ts`, 16 cases, and
  `tests/word-table-room.test.ts`, 11, on Word's own numbers. Against Word's PDFs
  nothing is off in those probes but nsd 10, 11 and 21 and tbz 20.
- **Corpus:** of 1156 files 72 change under `'word'` (41 nearer to LibreOffice's pages, 11
  further) and `'ream'`, 124 under `'libreoffice'` (82 nearer, 12 further). The
  further ones of `'word'` were looked at: Word's rule there is another than
  LibreOffice's. None is newly refused by `strict`.
- **Open:** a float's `tblpXSpec="right"` stands 0.7 pt short in a cell, and a
  right-to-left table in a text box 0.7 pt too far right. LibreOffice cuts a
  nested table at its cell; `'libreoffice'` does not. `w:gridBefore` and
  `w:gridAfter` of a right-to-left table are not swapped. A `.doc`'s table
  alignment (sprmTJc) and direction (sprmTFBiDi) are not read.

### Turned, mirrored and bent shapes of .ppt, .doc and VML — 2026-12-22, reamkit 1.39.0 (v1 after 14329fa)

- **Change, the turn:** a shape of a .ppt or a .doc that is mirrored on one axis turns the
  other way than its number says, as one of VML does (the watermark entry below); mirrored on
  both or on none it turns as stated. The orbits of 23884_defense_FINAL_OOimport_edit.ppt lay
  across each other. One helper has the rule for the three, `turnAfterFlips` of `office-art.ts`.
- **What shows the rule:** for VML, Word's prints (wash15, wmk15), and files that hold one shape
  twice, in DrawingML and in VML: 90° with
  `flipH` is `rotation:-90;flip:x` in rot90-fliph.docx, 270° with `flipV` is `rotation:90;flip:y`
  in rot270-flipv.docx, and 90° with both flips stays 90 in fdo74605.docx. [MS-ODRAW] §2.3.18.5
  says only that a positive value is clockwise. Of a .doc one case is printed from Word (probe
  wmk15d.doc page 9, written by LibreOffice): WordArt with rotation 30 and `fFlipH` alone stands
  30° counter-clockwise. No corpus .doc has such a shape. That a .ppt counts as VML does is borne
  out by LibreOffice's pages of 23884 alone.
- **Change, the bends:** an elbow or curved connector (types 34 to 36, 38 to 40) bends where the
  shape says: `adjustValue`, `adjust2Value`, `adjust3Value` (§2.3.6.10 to §2.3.6.12), in VML
  `adj` (§14.1.2.19), in 21600ths of its box. All bent in the middle: the square waves of 23884
  slide 29 were not square. The adjust values of other types are still not read.
- **Change, flat lines of VML:** a line, an arc or a connector keeps the box it states. Each side
  was made a point at least, so a level line slanted by a point (tdf129888vml.docx,
  groupshape-line.docx, form_footnotes.docx), and a connector a twentieth of a point wide in
  dml-textshape.docx, which bends 360 widths out, would now go off the page. A level arrow
  written as a `v:shape` of no height was not drawn at all (n751117.docx). A flat shape that is
  no line keeps the point.
- **Counted:** of 1133 Word files 8 change, all .docx and by the bends and the flat lines, and of
  12 .ppt 4. Eight of the 12 look different; each of their changed pages was looked at, and each
  is as LibreOffice has it.
- **Checks:** `tests/turned-shapes.test.ts`: 8 of its 22 cases fail without the change. A case
  of `tests/doc-reader.test.ts` and one of `tests/ppt-reader.test.ts` held the old turn of a
  mirrored shape; they hold the new one. The shading of a mirrored and turned bar in the second
  runs the same way on the slide as before.
- **Not confirmed in Office:** the turn of a .ppt's shapes, and of a .doc's but for the case
  above: a vertical flip, both flips, other angles, and shapes that are not WordArt. Nor the
  bends and the flat lines.
- **Not done:** the words of a turned shape mirrored top to bottom are not turned over in a .ppt;
  a picture inside a .doc's group and a floating picture of a .doc ignore their turn; a .ppt
  group's own turn is not checked.

### A drawing lifted out of its line keeps the paragraph's side and page — 2026-12-22, reamkit 1.39.0 (v1 after the wash)

- **Change:** a shape or a chart in a line that holds something else too stands above that line,
  as before, but now where the paragraph sends the line, centred or right, and on the page the
  paragraph opens (`w:pageBreakBefore`). It stood at the left margin (fdo77727.docx,
  fdo74110.docx), and at the foot of the page before (wart14 6).
- **Written .docx:** the drawing goes back into its line, and the paragraph states the break.
- **Overtaken** on 2026-12-23: such a drawing stands in its line (see *Drawings in a line*).
- **Counted:** 2 of 1156 corpus files change (fdo77727.docx, fdo74110.docx), the same under each profile,
  both nearer to LibreOffice's pages. The page break changes none.
- **Checks:** `tests/vml-word-art.test.ts`; Word's print of wart14.

### A picture's brightness and contrast — 2026-12-22, reamkit 1.39.0 (v1 after the WordArt)

- **Change:** a picture's `@gain` and `@blacklevel`, and DrawingML's `a:lum`, change each colour
  as Word prints it: `out = (in - 0.5 + black) * gain + 0.5 + black`, `black` being half the
  brightness. They were a white or black veil over the picture, right for Word's own washout
  only on average: a picture watermark was too dark, its shadows grey instead of nearly white.
- **Measured** in Word for Mac with 25 pairs of brightness and contrast on patches of known
  colour, VML and DrawingML alike.
- **How it is written:** in a PDF the picture's colour space is a `/DeviceN` with a calculator
  function, since Apple's Quartz inverts a `/Decode` that runs beyond 0 to 1. The picture is
  held once, however often it is drawn. An SVG has a filter.
- **Not changed:** JPEG pictures in PDF/A and JPEG 2000 pictures keep the veil, and HTML shows the picture plain
  (overtaken on 2026-12-23: see *A picture in HTML has the colours the file gives it*).
- **LibreOffice** draws a VML picture plain at any pair but the exact one of Word's washout.
- **Counted:** 2 of 1156 corpus files change (msobrightnesscontrast.docx, pictureWatermark.docx),
  the same under each profile, and both look like LibreOffice's pages now.
- **Checks:** `tests/picture-wash.test.ts`. Quartz and poppler show such a picture right,
  `mutool draw` only with `-M 0`.

### WordArt of the old kind, and text watermarks — 2026-12-22, reamkit 1.39.0 (v1 after 1ef08e0)

- **Change:** a VML text path (`v:textpath`), which is what Word's Design > Watermark writes, is
  a drawing. It stands where its shape says, behind the text or in front, turned and mirrored,
  takes no room, and its letters fill the shape. It was read as words of the line it is
  anchored in, in black at the font's size: tdf114308.docx's DRAFT stood over the page's first
  line, and fdo78659.docx's was missing, as it is beside a picture.
- **The letters** (measured in Word for Mac, probes wart14, wars14, wmk15 and wag15):
  - With `trim="t"` the ink fills the box, across and down. Without it the box is less a text
    box's insets, 7.2 pt at the sides and 3.6 above and below; `fitpath` changes nothing.
    LibreOffice has no such insets.
  - Several lines have one scale, each centred. An empty line takes no room.
  - What the shape does not state is a white fill and a black line of 0.75 pt. A gradient runs
    through the letters in Word; here they have its mean colour. A picture fill with a type
    prints black; one without a type counts for nothing.
  - `visibility:hidden` draws nothing. `flip:x` or `flip:y` alone turns the shape the other way.
  - Only a `v:shape` is WordArt: a `v:rect` with a text path is a box with its own words
    (wrp15; drawinglayer-pic-pos.docx).
- **In documents without VML too:**
  - `textPlain` WordArt of a .docx is stretched both ways inside its insets. A line too long for
    its box is broken first, at the size it states.
  - `textDeflateInflate` and `textDeflateInflateDeflate` deal their lines out to two and three
    bands, the tallest band's scale for all.
  - WordArt in a turned shape is turned with it, on a slide as well.
- **Written .docx:** the watermark goes out as DrawingML WordArt, with its place, turn, fill,
  opacity (`w14:textFill`) and outline (`w14:textOutline`). Word prints the copies as it prints
  the originals (wmkd15, wartd14, warsd14).
- **INFERRED:** the curve of an old shape type (`o:spt` 137 to 143 and 152 to 175) is that of the
  DrawingML preset of its name. Word for Mac draws no letters for these: it prints the shape's
  bare path.
- **Not done:**
  - The `Pour` forms of the arches, circle and button, which are the old types 148 to 151, are
    set straight. (The plain ones are done: the entry on text along a path.)
  - A type's `adj` is read for the types 144 to 147 only.
  - WordArt in a line of words stands above them, as every shape in a line does.
- **Counted:** 25 of 1156 corpus files change, the same under each profile. 15 look different,
  each looked at beside LibreOffice's page; no file is refused by `strict` that was not before.
  LibreOffice sets untrimmed letters 9 to 12 % taller. Of the 8 decks with bent text none
  changes to the eye.
- **Checks:** `tests/vml-word-art.test.ts`, `tests/text-warp.test.ts`.
- **Found on the way:** Word hides the words under a filled box in front of them (wrp15 3, 4);
  the entry of 23 December has it. A picture that fills a VML shape is not drawn.

### Lines, arrows and outlines of a .ppt — 2026-12-22, reamkit 1.39.0 (v1 after f0b5585)

- **Change, what was missing:** an upright or a level line outside a group (its anchor has no
  width or no height, and was refused), the lines of a group that has no width, and every
  line, arrow, outline and white or black part whose colour the file leaves out. In
  42474-2.ppt all arrows of a wiring diagram were missing, and three of four on the next slide.
- **Change, how they look:** the width, dashes, cap and arrowheads the shape states
  ([MS-ODRAW] §2.3.8.14, §2.3.8.17, §2.3.8.20 to §2.3.8.27). A .ppt had each line thin and
  plain; a .doc had all but the cap. Both formats read them by the same code now,
  `readOfficeArtLine` of `office-art.ts`, and `fillOpacity` (§2.3.7.3) too.
- **What a shape leaves out is the format's:** a white fill (§2.3.7.2) and a black line
  (§2.3.8.1) 9525 EMU wide (§2.3.8.14), both drawn. It is not the drawing group's:
  `drawingPrimaryOptions` (§2.2.12) reads as if it were ("the default properties for all
  drawing objects"), but the nine decks that name PowerPoint as their program show the
  reverse. Of the 1603 line colours their shapes state, placeholders apart, none is black and
  of 430 widths none is 9525, as those are left out; the group's own line colour is stated
  1366 times. Placeholders do state black, 46 times in 41246-1.ppt: they would else have the
  master's. Read by the group, all thin lines of 23884_defense_FINAL_OOimport_edit.ppt, whose
  program is not named, were 2.25 pt wide.
- **A placeholder** that names a master's shape (`hspMaster`, §2.3.2.1) takes from it what it
  leaves out. That is not read: such a fill or line stays undrawn, as it was.
- **Unfilled by their type:** lines, arcs, connectors (as Word's own VML shape types have it,
  `filled="f"`), and brackets and braces, which is LibreOffice's reading and not confirmed in
  PowerPoint or Word.
- **Order:** a slide's drawing is painted in the file's order, whatever kind each part is, as a
  .pptx's is. Pictures came after everything else and hid the arrows into them.
- **WordArt** keeps to a colour it states: its outline is not drawn, so white by default would
  be lost on a white slide.
- **Counted:** 8 of 12 .ppt change, two of them with no visible difference; every changed page
  looked at, nearly all beside LibreOffice's. None of 12 .doc changes.
- **Checks:** `tests/ppt-lines.test.ts`; nine of its eleven cases fail without the change, the
  other two hold what stays undrawn. One case in `tests/doc-reader.test.ts`. Two cases of
  `tests/ppt-reader.test.ts` held that a shape without a colour is not drawn, and a third that
  one with no property is not; they hold the format's colours now.
- **Not confirmed in PowerPoint:** no print of a .ppt from it has been looked at.
- **Found on the way, not done:** a turned shape mirrored on one axis turned the wrong way, in
  .ppt, .doc and VML (done, the entry above); a see-through fill fades its outline in PDF;
  heads of thick lines are
  larger than LibreOffice's and an open arrow is drawn filled; braces are drawn with straight
  corners, and flowchart and other presets we do not know are rectangles (done, *Preset shapes*); a patterned line
  (`lineType`) is drawn solid; the two pie charts of 37625.ppt slide 16 are missing.

### Symbol characters and raised text of a slide — 2026-12-22, reamkit 1.39.0 (v1 after 2b073cf)

- **Change, symbols:** a character U+F020 to U+F0FF of a run is read through the symbol font
  the run names for it: `symbolFontRef` of a .ppt run ([MS-PPT] §2.9.14), `a:sym` in a .pptx and
  in a shape on a sheet (§21.1.2.3.10). A run whose own font is a symbol font has its letters
  read so too: Symbol `a` is α, Wingdings `ü` a tick. The field was skipped and each letter was
  an empty box: "ε8 = 4.0" of 42474-2.ppt said "□8 = 4.0".
- **Change, raised text:** a .ppt run's `position` and DrawingML's `a:rPr@baseline` (§21.1.2.3.9)
  raise or lower a run by that share of its size. Neither was read, so a deck's CO₂ said CO2.
  A `baseline="0"` puts a run back on the line, and a bullet stays on it before a raised word.
- **Assumed:** PowerPoint draws such text at two thirds of its size, as Excel does. PowerPoint's
  own pages have not been looked at; it waits for the next probe.
- **Fonts:** the tables of `symbol-fonts.ts` (Symbol, Wingdings, Wingdings 2 and 3, Webdings,
  Monotype Sorts, Zapf Dingbats). A code of any other font, or with no font named, stays as it
  was. In Symbol, characters past Latin-1 are left alone: Word reads them by code page, and
  what PowerPoint does is not measured.
- **Other targets:** HTML and Markdown have the character and `<sub>`/`<sup>`. A .docx gets
  `w:sym` with the font and its own code, and `w:vertAlign` (without the exact distance).
- **Counted:** 14 of 496 decks change, all looked at beside LibreOffice's pages, none of 1133
  Word files and 654 workbooks.
- **Checks:** `tests/drawing-symbols.test.ts`; nine of its ten cases fail without the change, the
  tenth holds that a code with no known font stays.
- **Found on the way, not done:** a cell set in Wingdings shows the letter (`ü`) and not the tick.

### The previews of a sheet's embedded objects — 2026-12-22, reamkit 1.39.0 (v1 after 81fc5a8)

- **Change:** a file embedded in a sheet or linked to it (§18.3.1.59 `oleObject`) shows the
  picture its program left of it. Nothing was drawn, and in WithEmbeded.xlsx a table of
  numbers was missing from the page. The picture is the VML shape's own (§14.1.2.11
  `v:imagedata`), else the part §18.3.1.56 `objectPr` names.
- **Place:** the cells `objectPr`'s own `anchor` names, else the VML shape's `x:Anchor`.
  Its offsets are pixels of the screen the file was saved on. That of bug64512_embed.xlsx had
  240 to the inch, so read at 96 they come out 2.5 times too large; `anchor` has them right.
- **Order:** with the hidden stand-in the drawing part keeps for the object (`xdr:sp` with
  `a14:compatExt`), mostly inside an `mc:AlternateContent` round the whole anchor.
- **Ground and line:** only as the VML shape states them. All nine objects of the corpus
  state white and a black line of 0.75 pt. LibreOffice draws neither. This is the file's own
  word, not confirmed in Excel.
- **Losses:** an object without a picture, or with one that cannot be read, is still reported
  as dropped, so `strict` refuses it. A hidden one is left out and not reported, as other hidden
  drawings are. One that does not print (`print="0"`, `x:PrintObject` False) shows in HTML and
  SVG only.
- **Counted:** 4 of 654 workbooks change: WithEmbeded.xlsx, 58325_db.xlsx, 58325_lt.xlsx and
  bug64512_embed.xlsx, all pages looked at. `strict` refused these four for their objects
  alone and now takes them. It newly refuses none.
- **Checks:** `tests/embedded-objects.test.ts`; seven of its eight cases fail without the change.
- **Not checked:** .xls. No file of the corpus holds an embedded object there.
- **Found on the way, not done:** form controls and shown notes still take `x:Anchor`'s offsets
  as pixels at 96 to the inch, so a file saved on a finer screen has them in the wrong place.
  A metafile that draws past its box is not cut there: the caption of 58325_db.xlsx's third
  object runs on below it.

### Several pictures in one paragraph, and words beside one in a run — 2026-12-22, reamkit 1.39.0 (v1 after 20e98b0)

- **Change:** a paragraph of a .docx that holds nothing but several pictures, one of them an
  old-style one (`w:pict`, `w:object`), keeps them all, each in the line or hung off the
  paragraph as it says. It was read as its first alone: tdf119200.docx showed one of the
  seven formulas of its line, and nothing said so.
- **Also:** a picture is a run of its own. A `w:r` that holds words and a picture, or two
  pictures, gave the last picture and lost the rest, in the output and without a word. No
  corpus file has such a run; the schema allows it.
- **Not touched:** WordArt (`v:textpath`) beside a picture is still left out. It is read
  without its place, and Word's own text watermark is such a one (fdo78659.docx).
- **Counted:** 2 of 1133 corpus files change, both looked at beside LibreOffice's pages:
  tdf119200.docx has its seven formulas and activex_option_button_group.docx its second button.
- **Checks:** `tests/pictures-in-a-line.test.ts`; four of its five cases fail without the
  change, the fifth holds what a lone picture was read as before.
- **Found on the way, not done:** a picture in the line does not follow its run's
  `w:position`. Equation Editor lowers its formulas with it to stand on the line's baseline.

### What a metafile is the picture of, and its words — 2026-12-22, reamkit 1.39.0 (v1 after 8de60da)

- **Change:** six faults of one player (`src/core/metafile`), in every format that holds an
  EMF or a WMF.
  - **The box.** An EMF fills the box its drawing gives it with its header's Frame
    (MS-EMF §2.2.9), not with the Bounds of what is drawn. An icon with a line of text under
    it reaches neither side of its frame, so it came out larger than it is: in fdo80522.docx
    16 times as wide and twice as tall. The Bounds are read where the header has no frame, or no size of
    the device.
  - **The face.** Words are set in the font the metafile names, or its substitute, and that
    font and any script face they need are asked for. They were set in the base face, and
    a Chinese caption was boxes (tika-3388.docx).
  - **The spacing.** A record says how far each character stands from the next, by the
    original face's widths. Ours is spaced so that the last character begins where the
    record has it. The distance after the last one is not counted: MathType writes a filler.
  - **The width.** A picture stretched by its document takes its letters with it:
    ole-anchor.docx squeezes a formula to a third of its width.
  - **The pen.** Under TA_UPDATECP a text stands at the current position and moves it. The
    formula of tdf169088.pptx names (0, 0) in every record, and was one heap.
  - **Inline.** Every face of an inline metafile's words is drawn, not only the first, at
    its own spacing and turn, and in the metafile's own order.
- **Also:** the line a document puts round a metafile picture is drawn, as round a raster.
- **From the specification**, not from a print: PlayEnhMetaFile maps "the picture frame" onto
  the rectangle. LibreOffice draws all these pictures so too, the ones included whose frame
  is far larger than what is drawn (fdo80410, fdo80522, fdo80898, ole.pptx).
- **Counted:** the 162 corpus files that hold a metafile, or may (the old formats): 62
  change, on 92 pages. 69 of them, at least one from every file with such a page, were looked
  at beside LibreOffice's, and each is nearer to it or as near.
- **Checks:** `tests/metafile-text.test.ts`, all but the fallback to the Bounds, and the case
  of a squeezed picture in `tests/text-state-after-graphics.test.ts` fail without the change.
- **Found on the way, not done:** a picture on a slide has
  neither its own ground nor its own line (`p:pic` `p:spPr`: 6 decks have a ground);
  a metafile picture's crop is not read, so the table on slide 2 of
  23884_defense_FINAL_OOimport_edit.ppt fills three quarters of its place (3 newer files crop one);
  the brackets a formula builds of Symbol and MT Extra pieces do not join
  (23884_defense_FINAL_OOimport_edit.ppt, in LibreOffice neither).

### The later lines of a formula — 2026-12-22, reamkit 1.38.0 (v1 after 58dbb78)

- **Change:** a formula on a line of its own that is broken has its later lines an inch in,
  or, where one of them has no room for it, none of them. In a narrow text they began
  whatever was left beside the widest.
- **Measured** in Word for Mac, our probe fml3: 26 formulas at 24 pt in cells of 60 to 260 pt.
  - The inch is on every later line or on none. "abcd+efgh+kmnp+abcd" has it at 160 pt,
    where "+kmnp" ends 3 pt short of the edge, and not at 150, where "+abcd" would still fit.
  - Without it a line ends before a relation in it: at 130 and 150 pt "abc=efgh+kmnp" is
    "abc", "=efgh", "+kmnp", though "abc=efgh" fits. With it a line takes what fits: at 170
    "abc=efgh", "+kmnp". Which of several relations it is was not asked; ours is the last.
  - A formula that states no side is centred as one. One that states `left`, `center` or
    `right` has its first line there, and its later ones count from the left of the text.
- **In PowerPoint:** tdf131553.pptx holds PowerPoint's own picture of its formula
  (`ppt/media/image1.png`), the only one of a broken formula in the corpus. "A = πr²" at
  60 pt has no room for the inch there either, and both lines begin at the left of the text;
  Word's would stand in the middle. So a slide's do now. What PowerPoint does where the inch
  fits is not known, and is taken from Word; so is all of it in a shape on a sheet.
- **Counted:** 1 of the 30 corpus files with a formula changes, tdf131553.pptx, looked at
  beside that picture. The words of fml1 and fml2 stay where they were.
- **Checks:** three cases in `tests/math-setting.test.ts` and one in
  `tests/drawing-formula.test.ts`; all four fail without the change.

### When a level of a list starts again — 2026-12-22, reamkit 1.38.0 (v1 after 34742f5)

- **Change:** a list level that says after which levels it starts again (`w:lvlRestart`,
  §17.9.11) is counted so. It was not read, in any version: such a level started again after
  every item further out. A `.doc` says the same in its `LVLF` (`fNoRestart`,
  `ilvlRestartLim`), and that is read too.
- **Measured** in Word for Mac, our probe num2 (124 items in 11 lists):
  - 0: the level never starts again. 1 on the third level: it starts again after an item of
    the first level, and not of the second.
  - The definition's own word holds. What the level of a `w:lvlOverride` says, or leaves
    out, changes nothing; MS-OI29500 has it so too. `w:startOverride` still sets the count
    once, which then goes on from there.
  - **A deliberate difference:** a level that names the level just before it, itself or a
    deeper one gets no number in Word. Its items stand at the margin, and a deeper level that
    prints the number has nothing in its place ("d1..1"). Our probe num3 says the same with
    that value alone in a plain list of two levels, and in one of nine. Yet the first of
    these is what holds when nothing is stated, and the standard has a level past the item's
    own say nothing. Ream numbers such a level as if it said nothing, in every
    `layoutProfile`: a lost number is worse than one Word does not print.
- **By the specification, not measured:** the `.doc` fields ([MS-DOC] LVLF). For a level an
  LFO redefines we go by the list's own word there too, as in a `.docx`; [MS-DOC] would have
  the redefined level's.
- **Written:** a `.docx` copy states the value, of a `.docx` and of a `.doc`.
- **Counted:** 0 of 1133 corpus files change. 8 `.docx` say 0 somewhere, and
  NumberingWOverrides.docx and tdf124604.docx name a level, but in none does an item stand
  where it would show. None has a value Word drops the number for.
- **Checks:** `tests/list-restart.test.ts`, 9 cases, of which 7 fail without the change.

### A style without an id, or without a type — 2026-12-23, reamkit 1.40.0 (v1 after a09e8cf)

- **Change:** a style that states no `w:styleId` is found by its name, and one that states no `w:type` is a paragraph's
  (`parseStyles`, `src/word/styles-parser.ts`). Both were passed over, and their paragraphs set as if unstyled.
- **Measured** in Word for Mac, our probe styb15 (`w:pStyle` that names each): no id 20 pt, neither id nor type 25 pt, an
  id and no type 30 pt, each as the style says. A style that has an id is not found by its name: Word leaves such a
  paragraph 10 pt, where LibreOffice takes the style (35 pt).
- **Counted:** one of the 1156 Word files of the corpus has such a style, 60329.docx. Its spacer rows are 9 pt high again.
- **Skills, docs:** none speaks of it.
- **Checks:** `tests/styles-parser.test.ts`.

### A list that links to a list style — 2026-12-22, reamkit 1.38.0 (v1 after 2ff6bcf)

- **Change:** a list of a list style has its numbers, its bullets and its indents. Word
  writes it as a `w:abstractNum` with no levels, only the style's name
  (`w:numStyleLink`, §17.9.22); the levels are with the definition that says it is the
  style's (`w:styleLink`, §17.9.28). Neither was read, in any version, so its items came out
  as plain paragraphs at the margin, and nothing reported it.
- **Measured** in Word for Mac, our probe num1 (54 items in 12 lists; every one as Word has it):
  - Word goes by `w:styleLink` alone. The numbering style need not be in the document, and
    the `w:num` it names counts for nothing: neither another definition that one names, nor
    a level it redefines or a start it states.
  - Two `w:num` of one linked definition count on together. Two definitions linked to the
    same style count apart, and apart from the style's own.
  - `w:startOverride` and `w:lvlOverride` of a `w:num` on a linked definition hold as on any
    other. Levels a linked definition states beside its link give way to the style's.
  - A link that finds no definition of the style numbers nothing, though the style names a
    list.
- **Not measured:** a definition with levels of its own whose link finds nothing, or leads
  back to itself, keeps them. No `.doc` of the corpus has a list style of its own, so
  whether Word fills the levels of such a list there is open; Ream reads the levels the file
  has.
- **Written:** a `.docx` copy has the levels in each definition, and so the same numbers; it
  does not keep the link to the style.
- **Counted:** 3 of 1133 corpus files change. tdf120394.docx and tdf128245.docx now have the
  numbers and indents of LibreOffice's pages, looked at side by side. 2120112713.docx looks
  as before: its level is hidden text (`w:vanish`), and LibreOffice prints its "(1)".
- **Checks:** `tests/list-style.test.ts`, 10 cases, of which 9 fail without the change.

### A formula in the text of a drawing — 2026-12-22, reamkit 1.38.0 (v1 after how a formula is set)

- **Change:** a formula among the runs of a drawing's text (`a14:m`) is read and set as a
  document's is: on a slide, in a shape on a sheet, in the drawing PowerPoint caches of a
  SmartArt and in one we lay out. It was left out, and reported.
  - Its runs state size, colour and face in an `a:rPr`; what they do not state is the
    text's own. A node we lay out gives it the node's size and colour. It shrinks with the
    text of its box.
  - One on a line of its own stands where its `m:jc` says, centred by default, unless the
    paragraph states a side.
  - Where the file offers a picture in its place (`mc:Fallback`), that is still what is
    drawn: PowerPoint made it. Its words are then in no HTML and no Markdown.
  - How it is broken in a narrow box is in the entry on the later lines of a formula.
- **Not measured:** all of this is Word's setting and the reading of the files. No formula
  was printed from PowerPoint or Excel by us; tdf131553.pptx holds a picture PowerPoint made
  of one.
- **Losses:** the reader's "formula(s) in the text of a drawing left out" is gone. HTML and
  Markdown still report a formula they cannot write; a `.docx` keeps it, valid against
  shared-math.xsd.
- **Counted:** 1 of 1735 corpus files changes, tdf131553.pptx: "A = πr²" in white, on two
  lines, in a hexagon that was empty; looked at beside LibreOffice's page, which has it in
  black and squeezed into one line. The other deck with a formula, tdf129372.pptx, has a
  picture in its place.
- **Checks:** `tests/drawing-formula.test.ts`, 10 cases, of which 9 fail without the change. `tests/chart-losses.test.ts` no
  longer expects the loss.

### How a formula is set — 2026-12-22, reamkit 1.38.0 (v1 after the table's style)

- **Change:** an OfficeMath formula is set as Word sets it, and not with proportions of our
  own. What a file says and we did not read changed what a formula said: every bracket but
  `(`, `[` and `{` was drawn as a bar, so ⌊x⌋ and ⟨x⟩ read as |x|; integrals but ∫ and ∮,
  and the letters of a named alphabet, as an empty box or a plain letter.
  - **Characters:** a typed hyphen is a minus, an apostrophe a prime, an asterisk ∗
    (Unicode Technical Note 28, 3.12 and 4.1), but not in `m:nor` text. `m:sty` and `m:scr`
    say which letters slant, are bold or of another alphabet (`m:rPr`, §22.1.2.91).
  - **Signs:** each pair of brackets has its own path, and so has each accent, arrow, brace
    and integral. One with no path is its own glyph, and never a bar.
  - **Read for the first time:** `m:borderBox`, `m:phant`, a fraction's `lin` and `skw`, a
    group character on the line (`m:vertJc`), `&` in an equation array, `m:oMathPara` and
    its `m:jc`, the formula's colour, size and face from its runs.
  - **A long formula** is broken into lines; it ran off the page.
- **Measured** in Word for Mac, Cambria Math at 24 pt, probes fml1 and fml2 (180 and 109
  formulas); in ems of the formula. All sizes scale with it, which was not tested at another.
  - Room is Note 28's: 4/18 about an operator, 5/18 about a relation, 3/18 after a comma and
    between a function and its argument, none in scripts and in a fraction within a line.
    Beside the note: × has an operator's room, `/ | ¬` none, `!` 3/18 before a letter, a
    fraction and dots 3/18 beside a letter.
  - Scripts are 0.73 of the size, theirs 0.58. In a line of text so are a fraction's parts,
    and limits stand beside ∑ whatever `m:limLoc` says; on a line of its own ∑ and ∫ are
    twice as tall, and a fraction's parts are full size with ordinary signs in them.
  - The axis is 0.287, a rule 0.06. A superscript stands 0.37 up (0.30 under a root), a
    subscript 0.20 down; at a tall base 0.217 within its top and 0.157 past its foot. A
    fraction's parts +0.59/−0.50, and +0.76/−0.67 on a line of its own.
  - Brackets are as tall as nine tenths of the text, or all of it but half an em: 0.925,
    1.21 or 1.645 where a twelfth more would do, and then as asked; angles 1.15 of that.
    Roots 0.96, 1.245, 2.23 and 3.335.
  - Lines of a matrix and an array are 1.1724 apart, columns an em. A part left empty keeps
    0.918 and prints nothing.
  - A line is as tall as the ink and 0.1465 over it, where that is more than the face's own;
    a spacing of more lines adds lines of the face alone.
  - In a text a line ends after an operator. On a line of its own the next begins with it,
    an inch in, and the whole is centred as one.
- **Not measured, and so marked in the code:** a stack without a rule, ∏ and the other
  operators on a line of their own; less rise in a denominator (The TeXbook's); a root
  taller than 3.335; other sizes and faces than Cambria Math 24.
- **As drawn:** letters come from the family that stands in for Cambria Math and signs from
  our paths, so a formula is some percent narrower than Word's, and a long one may take a
  line less. No widths of Cambria Math's glyphs are kept. Of the 81 lines of both probes 80
  stand within 2.2 pt of Word's down the page, on the same pages; the last comes after two
  long formulas that are a line shorter here each.
- **LibreOffice's profile:** it sets every formula as on a line of its own, and so do we.
- **Written `.docx`:** `m:sPre` had its base before the scripts, which the schema does not
  allow (all versions so far); alphabets, `m:nor`, slanted fractions, frames, phantoms,
  `m:oMathPara`, face and colour are kept. The 369 formulas of the corpus and of both probes,
  written back, are valid against shared-math.xsd.
- **Checks:** `tests/math-setting.test.ts`, 107 cases, one a pair of brackets; the reading,
  the writing and what is measured above.
- **Corpus:** of 1735 files the 28 `.docx` with a formula change, all looked at beside
  LibreOffice's pages; pages and errors stay.
- **Open:** the document's `m:mathPr` (`m:brkBin`, `m:wrapIndent`, `m:naryLim`, `m:intLim`),
  a matrix's own gaps and alignment, `m:argSz` and `m:grow` off are not read; `lim` without
  `m:sty` slants, as the file has it, where LibreOffice sets it upright by its name; several
  `m:oMath` of one `m:oMathPara` are written each in its own.

### A table's style against the default paragraph style — 2026-12-22, reamkit 1.38.0 (v1 after the rooms beside a drawing)

- **Change, measured in Word for Mac** (22.12, our probes tjs, 30 documents, and
  tjt, 4; no mode, 12, 14 and 15): [MS-DOCX]
  `overrideTableStyleFontSizeAndJustification` is read. Where it is off, and it is
  off up to mode 14 unless stated, the default paragraph style's **left alignment
  and its 12 pt** give way in a table's cells to what the table's style states
  and, where that states neither, to the document defaults'.
  - Any other alignment or size of that style stands (both, centred; 10, 11 pt),
    and so does what another paragraph style states, 12 pt left or not.
  - A table style of borders and cell shading alone, or of nothing, changes
    nothing. Any paragraph or run property makes it one that does: spacing, a
    font, italic, a property of the style it is based on, or a bold first row,
    for every row.
  - Where neither the table style nor the defaults state a size, 12 pt stand.
- **Skills:** none. No skill ranks a table's style.
- **Checks:** `tests/table-styles.test.ts`, 17 cases. Word's PDFs: nothing off in
  the 34 files.
- **Corpus:** 2 of 1156 documents change, alike under all three profiles.
  tdf118812_tableStyles-comprehensive.docx goes from 23.3 to 3.1 pt a word off
  LibreOffice's; its last row stays off the page, as the widow rule has it. In
  tdf118947_tableStyle.docx the 25 words that stood on another page than
  LibreOffice's are 0.6 pt off them, and the document has one page and not two.
- **Open:** LibreOffice does it for a paragraph that names no style only, not for
  one in a style based on the default one; `'libreoffice'` follows Word. A region
  that states cell properties alone is taken to state nothing (INFERRED). A
  `.doc`'s table styles are not measured.

### Rooms beside a drawing: which a line takes, and its indents there — 2026-12-22, reamkit 1.38.0 (v1 after the line break that clears drawings)

- **Change, measured in Word for Mac** (22.12, our probes sqk, sqj, sqi and sqh
  in modes 14 and 15; LibreOffice's PDFs of the same). It replaces the rule of
  36 and 20 pt of "Lines beside the drawings they meet", below:
  - **A room counts when it is wider than 18 pt**, whatever the paragraph's
    indents. Beside a drawing the text hugs (tight, through) one of 10 pt counts
    too, up to mode 14, and one of 8 does not. LibreOffice takes one of 8 pt.
  - **A line takes a room if its own first word fits**, else the room on the
    drawing's other side, on the same baseline, else it goes below: to the foot
    of a square drawing, past a hugged one by whole lines, and by whole lines up
    to mode 14 where there were two rooms.
  - **Up to mode 14 a word too wide for the one room beside a square drawing is
    cut there by letters**, and goes on in full lines below. `'ream'` cuts none.
  - **Indents.** Text beside a drawing begins at the room's start or its indent,
    whichever is further in, and a first line's indent is added to that; it was
    the sum of all. A hanging line in mode 15 begins at the indent less the hang
    or at the room, with its tabs counted from the column; up to mode 14 at the
    room and that sum, with its tabs counted from the room. LibreOffice moves the
    whole paragraph by the room's start if it would begin before the room.
- **tdf123243.docx is settled** (our probe tdh, its own geometry; nothing off in
  141 words a mode): Word leaves its first line alone on page one in mode 15 and
  sends both boxes to page two, as `'word'` does. Up to mode 14 they hang below
  the margin. LibreOffice's one page is its own.
- **How:** the breaker asks of a line whether it takes the width it is offered
  (`passes`), and begins again from the line's first word at the next.
- **Skills:** none. No skill speaks of these places.
- **Checks:** `tests/wrap-top-and-bottom.test.ts`. Word's PDFs, word by word:
  nothing off in sqk, sqj, sqi and sqh (up to 951 words a file), nor in sqr and
  sqs, which had 166 and 170 in mode 14; sqa, sqg, sqp, sqt, tac and tad as
  before. LibreOffice's: 183 of 197 cases under `'libreoffice'`; the rest have a
  word more or less in a line.
- **Corpus:** 3 of 1156 documents change under `'word'`, 4 under `'ream'` and 8
  under `'libreoffice'`; no page count does. floatingtbl_with_formula.docx goes
  from 30.8 to 14.2 pt a word off LibreOffice's, fdo65718.docx (`'ream'`) from
  28.4 to 3.9 and no document further. The indents alone change none: one document
  has an indented line beside a drawing, and there it was right.
- **Open, INFERRED:** the right indent in a room between two drawings (the nearer
  edge of the two), right-to-left paragraphs, and a paragraph's own tab stops
  beside a drawing. A text frame's lines keep the old sum. A paragraph beside
  three rooms or more has all of them since 2026-12-23.

### A line break that clears drawings — 2026-12-22, reamkit 1.38.0 (v1 after createConverter laid out as Ream does)

- **Change:** `w:br w:clear` (§17.3.3.1) is read, laid out and written. It was a
  line break as any other. Measured in Word for Mac (22.12, our probes clr and cls,
  modes 14 and 15; LibreOffice's PDFs of the same):
  - `all` goes on where no drawing stands beside the line. `left` goes on in the
    next stretch that begins at the column's left edge and `right` in the next
    that ends at its right edge; from such a stretch each is a break as any.
  - Past a drawing the text hugs it goes down line by line, after mode 14.
  - LibreOffice begins a line at every break, below the drawings to the left of
    the stretch, to its right, or all of them; `'libreoffice'` does so.
- **Skills:** none names it. `scope.md` does.
- **Checks:** `tests/wrap-top-and-bottom.test.ts`, 5 cases. Word's PDFs, word by
  word: clr14 has nothing off, clr15 1, cls14 8 and cls15 9.
- **Corpus:** 2 of 1156 documents change, nearer to LibreOffice's: FDO76248.docx
  from 25.1 to 1.8 pt a word (`'word'`), clearing-break.docx from 48.8 to 0.6.
- **Open:** a paragraph of a text frame that states `w:pageBreakBefore` opens no
  page here, and does in Word (the 8 and 9 of cls); a justified line before a
  break is spread otherwise in mode 15 (clr15 23, cls15 8).

### createConverter lays out as Ream does — 2026-12-22, reamkit 1.38.0 (v1 after the losses of charts and formulas)

- **Change:** `createConverter().convert` to PDF and to SVG goes through
  `Ream.parse(bytes, { readers }).convertWithReport`, for every source. The facade had a
  way of its own to PDF: a workbook went to `convertXlsxToPdf` or to its own renderer, and
  all else to `convertDocxToPdf`, which read a deck, a .doc, a .ppt and a PDF as a .docx.
  - A deck came out as one blank page, and nothing was said. A .doc, a .ppt and a PDF threw.
  - The reader's losses were told for no source, so `strict` stopped at none of them.
  - Without fonts given, a workbook was set in one family whatever its cells named, and
    text of a script the family lacks (Han, Hangul, Arabic) was drawn as boxes.
  - Without fonts given, `to: 'svg'` threw. It fetches them now, as the PDF does.
- **Moved:** the reader registry, `toFlowDoc` and `SourceDoc` stand in
  `src/core/converter/readers.ts`, which `Ream` and the facade share, so that no import but
  a type's runs in a circle. `facade.ts` exports them as before.
- **Left as they are:** `convertDocxToPdf` and `convertXlsxToPdf`, internal since 1.0, which
  the tests drive. The flowed targets and `xlsx` still go from reader to writer in the
  facade.
- **Seen:** the two give the same bytes and the same losses for files of all seven formats,
  to PDF and to SVG, with fonts given, under `'word'`, and with fonts fetched. Of 1133 Word
  files and 654 workbooks converted to PDF by the facade without fonts, 43 .docx, 387 .xlsx
  and 12 .xls change, 12 .doc convert that threw, and none throws that did not. Pages of
  twelve were looked at beside LibreOffice's: the families and the scripts are the change.
- **Skills:** `convert-documents` counted `createConverter` among the exports that keep
  formats out of a bundle. It never did: it holds every reader and writer.
- **Closed since:** the facade takes a `password` ("The converter takes a password").
- **Checks:** `tests/facade.test.ts` (one case a format, the losses, `strict`, the caller's
  sink and readers, an SVG without fonts), `tests/chart-losses.test.ts` (each target tells a
  loss once, PDF and SVG too) and `tests/font-provider.test.ts` (kana no face holds are told
  of); 10 cases fail without the change.

### Tests of linear time, and an axis of many days — 2026-12-23, reamkit 1.40.0 (v1 after 8520343)

- **Change:** 25 tests in 15 files held a stretch of work under a second, or one timing under thirty times
  another, on the wall clock. Beside other jobs they failed with nothing wrong. None does now:
  - The overrides of a chart's points are counted: how often each entry of the list is asked which point it is for. A
    map asks at most eight times, a search through the list a hundred times at 200 points.
  - The rest go through `expectLinear` (`tests/fixtures/cost-growth.ts`): the same work at two sizes, one sixteen times
    the other, in the processor's time and not the clock's, the least of four rounds or more. Linear is 16 or less,
    the square 256, the limit 64. On 8 cores under a load of 137 the steepest was 22.
  - `tests/cost-growth.test.ts` holds the judge itself: it passes a map, and fails a list searched through and an
    expression that tries every blank of a run.
- **Found by it:** a chart with an axis of dates took time by the days it spans, not by its points, 17 times as long for
  16 times the days, which five seconds of allowance hid: a minor unit was placed at every day whether drawn or not. No
  axis has more than 2500 minor units now, as a value axis had not; more lie one over another.
- **Skills:** none. No page of the corpus changes: its three axes of dates have few enough.
- **Checks:** the tests named; `tests/chart-date-axis.test.ts` fails without the change to the axis.

### Bubble charts — 2026-12-23, reamkit 1.40.0 (v1 after 81d2710)

- **Change:** `c:bubbleChart` (§21.2.2.20) left its frame empty, and an .xls scatter of bubbles was drawn as marked
  points. Both are drawn now, and written again: `Chart.bubbles` on a chart of type `scatter`, as `doughnut` is on a
  pie, with each series' `bubbleSizes`, read from the cells of the workbook as its values are.
  - Sizes go by area, or by width (`c:sizeRepresents`, §21.2.2.193), against the largest of all the chart's series, times
    `c:bubbleScale` (§21.2.2.21). A size of 0 or none draws no bubble, nor does a negative one but under
    `c:showNegBubbles` (§21.2.2.185); `c:invertIfNegative` leaves that white.
  - A label has the size after its other parts (`c:showBubbleSize`), and stands clear of the bubble. A legend's key is
    a disc.
  - .xls: [MS-XLS] §2.4.243 Scatter (pcBubbleSizeRatio, wBubbleSize, fBubbles, fShowNegBubbles), the sizes through the
    BRAI (§2.4.29) of id 3, or SIIndex 3 of the cache where no cell is to be had.
  - A bubble with an effect of depth (`c:bubble3D`, §2.4.251 SerFmt's f3DBubbles) is drawn as a flat disc, a loss.
- **Measured in LibreOffice 26.8** (24 charts of a probe): the largest bubble is 0.250 of the plot's shorter side wide,
  sizes go by area, a negative one is left out. It reads neither the scale, nor the width, nor `showNegBubbles`, nor
  `invertIfNegative`; for the value of a label it prints the size, for its x the number of the point; its axes do not
  start at 0.
- **Inferred, not seen in Excel:** that quarter; that the scale is of the width; that a series of no sizes has bubbles
  all of one; that labels stand to the right; that a bubble is not cut at the edge of the plot; that its size makes the
  axes no longer. The probe is `ch1-bubble.xlsx`, not printed yet.
- **No file of the corpus has a bubble chart**, so no page of it changes.
- **Skills:** none. `scope.md` names the kind among those drawn.
- **Checks:** `tests/chart-bubbles.test.ts`; `tests/chart-losses.test.ts` no longer expects the loss.

### Pie of pie and bar of pie — 2026-12-23, reamkit 1.40.0 (v1 after the bubbles)

- **Change:** `c:ofPieChart` (§21.2.2.126) and [MS-XLS] §2.4.25 BopPop left their frame empty. They are drawn and
  written again: a chart of type `pie` with `ofPie`.
  - The second plot's points: the last ones, those under a value or a percentage, or those the file names
    (`c:splitType` §21.2.2.196, `c:splitPos` §21.2.2.195, `c:custSplit`, §2.4.26 BopPopCustom). Where they come to
    nothing the chart is a plain pie.
  - They are one slice of the first pie, turned to face the second plot. It is the point after the last, so that an
    override of that number is its own, and its label reads `Other` and the sum of their shares. The legend has no
    entry for it. Shares are of the whole in both plots.
- **Measured on Excel for Mac's print of `ch2-ofpie.xlsx` (24 charts), and drawn so to 0.02 pt:**
  - The plots stand 11 pt off the frame. `c:gapWidth` is in percent of the first pie's radius ([MS-XLS] pcGap says of half the
    plots' mean width, which it is not), and half as wide before a bar; unsaid it is 100, and `c:secondPieSize` is 75.
  - The slice of the others is turned to face the second plot, and the second pie begins where the first does. A bar is as high
    as the second pie, half as wide, and is stacked from its top down.
  - `c:serLines` (§21.2.2.176) are the tangents from the slice's corners to the second pie, or both pies' own tangents where the slice
    is wider than those; to a bar they run to its corners. Unsaid they are as wide as the theme's first line.
  - The split left to the application puts the last third of the points, rounded up, in the second plot.
  - Labels that may stand outside take a sixteenth of the chart's width from each side. The name of the others stands in the gap.
  - A label of a slice that shows its name and its share alone has them on two lines where no separator is stated.
  - **A slice whose file states no line has none, in every pie:** a white one of 1 pt was drawn.
- **LibreOffice 26.8** reads the kind and `splitPos`, but neither the other splits nor the sizes: it always draws the second pie
  half as large, the last two points in it unless a position is stated.
- **Open:** a label left to the application that does not fit into its slice, which Excel sets outside.
- **Counted:** no file of the corpus has the kind. Four of 71 files with charts change by the rule round a slice, WithThreeCharts.xlsx,
  orderOfCNumFmtElements.xlsx, pie-chart.pptx and chart_pt_color_bg1.pptx, and look as LibreOffice has them.
- **Skills:** none. `scope.md` names both kinds.
- **Checks:** `tests/chart-of-pie.test.ts`, whose numbers are Excel's; `tests/chart-losses.test.ts` no longer expects the loss.

### Surface charts — 2026-12-23, reamkit 1.40.0 (v1 after the pies of pie)

- **Change:** `c:surfaceChart` (§21.2.2.204), `c:surface3DChart` (§21.2.2.203) and [MS-XLS] §2.4.272 Surf left their frame
  empty. They are drawn and written again: a chart of type `surface` with `Chart.surface`.
  - **Seen from above** (a contour): the plot filled with the bands of the value axis, one for each major unit, the categories
    along the foot, the series up the right, the first at the foot. The legend names the bands. Each band is one outline with
    all that lies over it, painted from the lowest, so that no seam shows between two cells.
  - **Seen from the side:** the same sheet cut into pieces and painted from the far cells to the near, in the view of
    `c:view3D` (§21.2.2.228: its angles, `c:hPercent`, `c:depthPercent`, right angles, perspective), with walls, floor,
    gridlines and the three axes along the edges nearest the eye.
  - **As a wireframe** (§21.2.2.230): the contours in the colours of their bands, and in the 3-D form the grid's lines too.
  - A band takes its colour from `c:bandFmts` (§21.2.2.14, from the lowest up), or its turn of the series colours. `c:serAx`
    (§21.2.2.175) is read: title, order, labels and their step, line, marks, gridlines.
  - An .xls surface is a map where it has no Chart3d (§2.4.46) or one seen from 90° without a turn. Its bands take the
    palette's fill colours and are ruled in black.
- **A loss still:** a 3-D surface has no light and shade (degraded, `unlitSurface`), and `strict` refuses it. A surface beside
  another kind of chart in one plot is left out (dropped, `surfacePart`); no schema or application puts it there. Written to an
  .xlsx the first is no loss: Excel lights the chart itself.
- **Inferred, not seen in Excel:** between four values the sheet is four triangles that meet at their mean; the legend runs from
  the highest band down where it stands at a side and from the lowest up where it lies in a row; at a depth of 100% a cell is as
  deep as it is wide; without `c:hPercent` the box takes the shape of its room; `c:perspective` is twice the angle; a wireframe seen
  from above has no grid lines; seen from below no axis stands on the floor (as measured for 3-D bars). The probe is
  `ch3-surface.xlsx`, not printed yet.
- **LibreOffice 26.8** draws every surface chart as 3-D columns, so it says nothing of any of this.
- **Bounds:** a grid past 150 rows or columns, or past 30 000 pieces from the side and 200 000 from above, is drawn coarser. 150 by
  150 values were cut and outlined in 0.3 s. The writer writes the first fifteen bands and those the file names, whatever their numbers.
- **Found on the way:** the outline of a band lost a part of its area where a value lay exactly on a major unit and its
  neighbours on the other side: such a piece runs along one edge both ways. 25 793 regions of random grids were compared with
  the sum of their pieces.
- **Open:** band formats that Excel 2007 and later keep beside an .xls surface (in a ShapePropsStream) are not read; a gradient on
  a band is one flat colour.
- **Counted:** one of 71 corpus files with charts changes, tdf128207.docx, whose fourth chart is no longer an empty frame: seen
  from behind (170°), its third series in front, no category axis, as the file asks.
- **Skills:** none. `scope.md` says what a 3-D surface is without.
- **Checks:** `tests/chart-surface.test.ts` (36 cases); `tests/chart-losses.test.ts` and `tests/chart.test.ts` no longer take a
  surface for a chart nothing draws. The written chart parts of both probe workbooks are valid by dml-chart.xsd.

### Fills of chart parts — 2026-12-23, reamkit 1.40.0 (v1 after the surface charts)

- **Change:** a part of a chart was filled with one opaque colour, a gradient with the mean of its stops, and only the frame
  could hold a picture. Now the frame, the plot, the walls and the floor, the bars, areas, slices, bubbles, markers and up and
  down bars, and their keys in the legend, are filled as shapes are, by the same code (`fill-parser.ts`, moved out of the .docx
  reader, and `laidFill` in the page layout): §20.1.8.33 `a:gradFill`, §20.1.8.14 `a:blipFill` stretched or tiled, a colour
  one sees through (§20.1.2.3.1 `a:alpha`), and `a:noFill`, which left a series in its automatic colour.
  - The model keeps such a fill beside the colour that stands in for it: `Chart.frameFill`, `Chart.plotFill` and `fill` on a
    series, a point, a marker and a surface. `Chart.frameFillImage` is deprecated and still filled.
  - A 3-D part's other faces are the gradient darkened as its colour is; a picture is on its front alone.
  - An .xls takes it from the ShapePropsStream where that holds, or a shade of two colours from its GelFrame ([MS-XLS]
    §2.4.131), and nothing from an AreaFormat of `fls` 0.
  - In HTML each is defined beside the part it fills, under an id no other chart of the page has.
  - Gradients, see-through colours and `a:noFill` are written again.
- **A loss still:** a pattern (`a:pattFill`) is its even tone, as in a shape; so are a gradient along a line and one on a band of a
  surface (degraded, `evenTone`); a picture stacked up a bar or on the sides of a 3-D one is stretched over the front
  (degraded, `stretchedPicture`); a picture the file does not hold, and the picture or texture of an .xls GelFrame, are left out
  (dropped, `pictureFill`), and so are all pictures of a chart written back, which has no parts of its own to keep them in.
- **Inferred, not seen in Excel:** a tiled picture starts at the top left corner of each part, in a legend's key too, where only that corner
  shows; a radial gradient without `a:fillToRect` runs from the middle, as in shapes. The probe is `ch4-fills.xlsx`, not printed yet.
- **LibreOffice 26.8** draws the same gradients, pictures and see-through colours. It differs in three ways: it draws a pattern line by line,
  puts a bar's picture on all sides, and stretches a tiled picture over a bar. A marker's own fill it does not read.
- **Counted:** four of 71 corpus files with charts change. 123233_charts.xlsx and tdf128207.docx show their gradients as
  LibreOffice does; chart-texture-bg.pptx repeats its cloth at the 75 dpi its JPEG states, no longer at 96, as LibreOffice does;
  chart-picture-bg.pptx looks the same.
- **Skills:** none. `scope.md` says what is filled and what is not.
- **Checks:** `tests/chart-fills.test.ts` (18 cases, 16 of which fail on the code before). The probe's chart parts are valid by dml-chart.xsd.

### Points that vary their colours, and a chart cut at its frame — 2026-12-23, reamkit 1.40.0 (v1 after the fills)

- **Change:** §21.2.2.227 `c:varyColors` was not read. Where the only series of a bar or a bubble chart says so, each point that
  names no colour takes its turn of them and a key in the legend, named as its category or its x value; an .xls does so for
  bubbles too ([MS-XLS] §2.4.48 fVaried). A pie that says 0 has all its slices in the first colour. The model says it as
  `ChartSeries.varyColors`, and it is written again.
  - A slice that names no colour takes the one its series states: Excel wrote 45544.xlsx so, `9999FF` on the series and six
    `c:dPt` for slices two to seven. We drew the first slice in the theme's accent, and LibreOffice does too.
  - A file of Office 2007 leaves the element out of a chart that does not vary (WithChartSheet.xlsx), so an absent one is 0 there, in a pie as well; elsewhere it is 1 (see the entry on absent elements).
- **Change:** a bubble that runs past the chart's frame is cut there, in the PDF, in SVG and in HTML. A shape that a text box, a table row or a
  sheet's page cuts too keeps what both show (`box-cut.ts`).
- **A loss still:** the points of a varied line, scatter or radar are in one colour (degraded, `oneColorLine`).
- **Inferred, not seen in Excel:** the legend of a varied bubble chart lists the x values (LibreOffice numbers them). `ch1-bubble.xlsx` holds one.
- **Counted:** three of 71 corpus files with charts change, 45544.xlsx, 45540_classic_Header.xlsx and 45540_classic_Footer.xlsx, each by the
  first slice of two pies. No corpus file has a varied chart of one series, nor a bubble past its frame.
- **Open:** a doughnut of several series draws its first ring alone, and does not say so.
- **Skills:** none, no guide names either.
- **Checks:** `tests/chart-varied.test.ts` (17 cases, 15 of which fail on the code before).

### A chart's colours past the sixth, and by its style — 2026-12-23, reamkit 1.40.0 (v1 after the varied points)

- **Change:** the seventh series or slice that names no colour had the first one's again. Where a chart takes more turns than the
  theme has accents, each round of them is now a shade darker or a tint lighter than the next, from dark to light (`turnColor`).
- **Change:** a series takes the turn its `c:idx` (§21.2.2.84) names, for its colour and its marker, not its place in the file: 47813.xlsx's
  two are the second and the third, the first being deleted. The model says so as `ChartSeries.turn`.
- **Change:** `c:style` (§21.2.2.202) picks the turns of a chart with no colour part: of each eight styles the first is grey, the second all
  accents, and the third to the eighth one accent in shades. The styles 9 to 16 rule filled parts in the paper's colour where the file states no line.
- **Measured in Excel's prints of `ch2-ofpie`, `ch5-autocolor` and `ch15b`:** the accents are plain up to five turns. A chart of n turns has floor(n / 6) + 1 rounds: six are at a shade of 76.7% already, seven have
  the seventh at a tint of it, twelve are six at a shade of 65% and the six plain accents, thirteen have a tint of it after them. Round r of R is (r + 1) / (R + 1) × 1.4 − 0.7. Six and twelve were believed to be plain, and in
  two rounds, until `ch5` and `ch15b` were read. A style of one accent has as many rounds as turns. LibreOffice begins a round with its first turn (six plain, twelve in two), and its profile does so.
- **…and of the styles:** the turn by `c:idx`, the colours of the styles 1, 3, 8 and 12 and the white rule of 9 to 16 are as drawn here; Excel's greys of style 1 are 616161 and 505050 where ours, LibreOffice's, are 5F5F5F and 4D4D4D.
- **Inferred:** that a cycle of another length, which only a chart's own colour part (`colorsN.xml`) has, takes no round more than it needs.
- **Counted:** no corpus file has more than six automatic turns; one has six, the pie of WithThreeCharts.xlsx, a shade darker now. Four of 71 files with charts change: 47813.xlsx, WithTwoCharts.xlsx and
  WithThreeCharts.xlsx by their `c:idx`, and aascu.org_hbcu_leadershipsummit_cooper_.pptx by its style 12, whose columns were orange, red, white and
  black and are four reds now, as LibreOffice has them.
- **Open:** the variations a `colorsN.xml` lists for later rounds; the themed colours of an .xls past the sixth; the styles 17 to 48 past their colours. Excel's print of `ch5` shows them: 17 to 24 fill their parts with the theme's second
  fill (a gradient), 25 to 32 with a shadow round them, 33 to 40 rule them in half their own shade on a plot of E7E7E7 (33, 34) or of the accent (35), 41 to 48 set white words on a black frame with a plot of 3F3F3F. Style 18 stands in
  47813.xlsx, WithTwoCharts.xlsx, WithThreeCharts.xlsx, 5864.pptx and chart_pt_color_bg1.pptx.
- **Skills:** none, no guide names a chart's automatic colours.
- **Checks:** `tests/chart-turns.test.ts` (12 cases).

### Shapes drawn over a chart — 2026-12-23, reamkit 1.40.0 (v1 after the pie of pie as Excel prints it)

- **Change:** what an author draws over a chart (`c:userShapes`, a `cdr:` part of its own) is drawn, on top of all the chart draws and in its
  frame: shapes, lines, pictures and the members of groups, with their words. `Chart.shapesOver` holds them; `chartShapesAt` places them.
- **Placed** by shares of the frame (`cdr:relSizeAnchor`), or by the corner alone at a size of their own (`cdr:absSizeAnchor`). A shape turned
  nearer to a quarter is held lying by its anchor, as on a sheet (probe xr1, taken over from there).
- **One reader for the three formats** (`src/excel/chart-shape-parser.ts`), over the sheet's `buildShape`. The chart's own `a:themeOverride` gives
  them its colours, fonts, lines, fills and effects. `parseXml` moved to `src/core/opc/part-xml.ts`.
- **A shape hides the words of the chart under it**, as a member of a group does, so chart and shapes are one picture then.
- **HTML** stands them in the chart's figure; **Markdown** keeps their words.
- **Lost, and said:** a diagram or another chart over a chart; in a `.docx` or an `.xlsx` that is written, all of them.
- **Counted:** two of 71 corpus files with charts hold any, and only those change: tdf149985.pptx has its see-through ellipse with "$1.4B", and
  slide 9 of aascu.org_workarea_downloadasset.aspx_id=5864.pptx the red dashed line its arrow points at. Both stand where LibreOffice has them.
- **Inferred:** where the frame's proportions matter (a turned shape, a group), they are taken from the size the shapes state, as no file says them.
- **.xls:** drawn since 2026-12-24, see "Shapes over a chart of an .xls".
- **Skills:** none, no guide names them.
- **Checks:** `tests/chart-shapes.test.ts` (12 cases) and one in `tests/chart-losses.test.ts`; none passes on the code before.

### Shadows of a chart's parts — 2026-12-23, reamkit 1.40.0 (v1 after the shapes drawn over a chart)

- **Change:** the shadow (§20.1.8.45 `a:outerShdw`) that the `c:spPr` of a chart's frame, plot, series, point or marker states is drawn, by
  the code that draws a shape's: its softness, distance, slant and size, in PDF, SVG and HTML. `ChartSeries.shadow` and `pointShadows`,
  `ChartMarker.shadow`, `Chart.frameShadow` and `plotShadow` hold it, and a written chart keeps it.
- **Each part casts its own**, in the order the parts are drawn: a bar, a slice, a bubble, an area, a line, a marker, and the key in the legend.
  A part that nothing fills casts its line's; one seen through, a fainter one.
- **Lost, and said (`effects`):** a glow, a soft edge, a bevel and the like (`shape-effects.ts` names them) on any part, and the shadow of
  words, axes, grid lines, a legend, up-down bars and the parts of a 3-D chart. A contour (`a:sp3d contourW`) alone is no loss: Excel writes it
  beside a line of the same look round every 3-D part. In an .xls every shadow is lost, since its records only say that there is one: a
  Frame's `frt` 4, a SerFmt's fArShadow, the fHasShadow of a group ([MS-XLS] §2.4.15 Bar, §2.4.155 Line, §2.4.194 Pie, §2.4.2 Area,
  §2.4.213 RadarArea, §2.4.243 Scatter, §2.4.25 BopPop).
- **LibreOffice draws none**, so the 'libreoffice' profile draws none.
- **Counted:** three of 71 corpus files with charts change: the bars of dataValidationTableRange.xlsx, the line and markers of
  StructuredRefs-lots-with-lookups.xlsx, the lowest bars of tdf149985.pptx. The charts of poi-xls/12843-1.xls now say that shadows are lost.
- **Inferred, until Excel prints `.git/wip-charts/probes/ch8-shadow.xlsx`:** a point whose `c:spPr` states no effects casts its series'
  shadow; a slice's or a bar's shadow falls on the one drawn before it; a legend's key casts one at full size.
- **Open:** the shadow inside a doughnut's hole is hidden by the white disc that makes the hole; the fixed shadow of an .xls.
- **Skills:** none, no guide names them.
- **Checks:** `tests/chart-shadows.test.ts` (11 cases) and one in `tests/chart-losses.test.ts`; none passes on the code before.

### Charts on a sheet printed at a scale — 2026-12-23, reamkit 1.40.0 (v1 after the shadows of a chart's parts)

- **Fault:** on a sheet that states a scale (§18.3.1.63 `pageSetup@scale`) or fits its pages, a chart's frame shrank and nothing in it did: at
  53 % the words of the chart in dataValidationTableRange.xlsx were nearly twice as large as LibreOffice's, and two of every three labels of
  its axis were left out for want of room.
- **Change:** `ChartBlock.scale` says how large a chart is drawn against its own size. It is laid out at its own size, so that its lines break and
  its labels are skipped as at 100 %, and the scene is then drawn at the scale (`sceneAtScale`, chart-scale.ts): places, rules, markers,
  shadows, tiles and words alike, and the shapes over the chart with them (`scaledShape`). A `.docx` made from such a sheet has no scale to
  draw a chart at and says each length at it (`chartAtScale`).
- **Moved:** the scaling of a shape, from sheet-to-flow.ts to `core/document-model/scaled-shape.ts`, which a chart framed in a group goes by too.
- **HTML of a sheet** is drawn at 100 %, as a window shows it, and does not change.
- **Counted:** 9 sheets with charts in 6 corpus workbooks: the four sheets at 90 % of 45540_classic_Footer.xlsx and 45540_classic_Header.xlsx, two of
  45544.xlsx, and the fitted ones of StructuredRefs-lots-with-lookups.xlsx, dataValidationTableRange.xlsx and simple-monthly-budget.xlsx.
- **Evidence:** Excel prints a text box so (probe x8h, `tests/sheet-overlay.test.ts`), and LibreOffice prints these charts so. **Inferred** for
  Excel's charts until it prints `.git/wip-charts/probes/ch9-scale.xlsx`.
- **Skills:** none, no guide names them.
- **Checks:** `tests/chart-scale.test.ts` (4 cases); none passes on the code before.

### Boxes, overlays and entries of a chart's legend and titles — 2026-12-23, reamkit 1.40.0 (v1 after the charts at a print scale)

- **Change:** the `c:spPr` of a legend, a chart's title and its axes' titles was not read, nor were `c:overlay`
  (§21.2.2.132) and `c:legendEntry` (§21.2.2.94). A title and a legend now stand on the box they state, with its fill of any
  kind, its rule and its shadow; one that lies over the plot takes no room from it and is drawn after its data; an entry its
  author deleted is not listed and takes no room, and one with a `c:txPr` is set in that. `.xls` says the boxes in the Frame
  of its Legend and Text records, an automatic one white under a hairline, and the deleted entries in LegendException
  (§2.4.153). All of it is written back.
- **Where:** `Chart.boxes`, `overlaid` and `legendEntries`; `boxPaint`, `grounded` and `layoutLegend` in `chart-geometry.ts`.
  What lies under a label and over the plot hangs on the label (`ChartLabel.ground`), so a chart without any of these is
  drawn as before, byte for byte.
- **An entry's `c:idx`** counts the series in their order, or the points where those have the keys, whatever way round the
  legend lists them: LibreOffice reads it so, and leaves out the same entries of our probe `ch10-legend2.xlsx`.
- **From Excel:** the box is 6 pt wider than the entries: see the entry on the room of a legend, next but one.
- **Inferred, not seen in Office:** that the rows of a legend are as high as
  its largest entry asks, and its keys as large; that a legend at the top stands below a title that lies over the plot, as in
  LibreOffice. `ch10-legend2.xlsx` (24 charts) asks Excel. LibreOffice leaves room for a title whatever its `c:overlay`
  says, and sets no entry in a face of its own.
- **Counted:** 71 corpus files hold a chart, three change, none for the worse: the legends of WithChartSheet.xlsx and
  clone_sheet.xlsx get their black rule, as in LibreOffice, and that of the pie in tdf128207.docx its half-clear white. None
  states an overlay, a deleted entry or a box round a title.
- **Not read:** an overlay in an `.xls` (CrtMlFrt), the size, weight and colour of an `.xls` chart's text, the `vert` of a
  title, a box round data labels.
- **Skills:** none speaks of a chart's legend. `scope.md` does, and says so now.
- **Checks:** `tests/chart-boxes.test.ts` (16) and two cases of `tests/xls-chart-format.test.ts`; 16 of the 18 fail without it.

### Bars below zero in a fill of their own — 2026-12-23, reamkit 1.40.0 (v1 after the boxes of legends and titles)

- **Change:** `c:invertIfNegative` (§21.2.2.86) was read for bubbles alone, and a bar below zero was filled as the others. It
  is turned round now where its series, or its `c:dPt`, says so: white for a colour, or the colour of
  `c14:invertSolidFillFmt` ([MS-ODRAWXML]), which Office 2010 and after keep beside it; a gradient from its other end. The
  outline and the key in the legend stay. `.xls` says it in AreaFormat's fInvertNeg, which swaps the fill's two colours
  ([MS-XLS] §2.4.3). Written back the same.
- **Bubbles** below zero are white whatever the element says: Office always turns them round ([MS-OI29500] on §21.2.2.86). An
  earlier entry had it follow the element.
- **Unsaid:** Excel's print of `ch7a-rest.xlsx` settled it: a series without the element does turn round, but in a file of Office
  2007 (47813.xlsx and 5864.pptx hold bars below zero and none). See the entry on absent elements. Inferred, not seen: that a picture stays.
- **Counted:** 36 corpus charts write the element, each as 0, and none asks for it: no page of
  the 71 files with charts changes.
- **Skills:** none. `scope.md` says so now.
- **Checks:** `tests/chart-negative-bars.test.ts` (8), one case each of `tests/xls-chart-format.test.ts` and
  `tests/chart-bubbles.test.ts`.

### The room a legend, a title and a pie take — 2026-12-23, reamkit 1.40.0 (v1 after the bars below zero)

- **Change:** an automatic legend stood by numbers of our own: its rows 1.4 of the type size apart, its names never broken,
  one row at the foot however long. It stands now where Excel for Mac prints it, and leaves the plot what Excel leaves it.
  So do a title and a pie.
- **Checked against the print** of our probe `ch6-legend.xlsx`, 56 charts, 45 of them with a legend: the keys of 40 lie within
  0.02 pt of Excel's and so do the lines of the two with line keys, whose markers lie up to 0.5 pt off; the names in Calibri
  within 0.04 pt across and 0.7 down (Excel prints on a grid of 0.24). The other three have a title in another face than Excel's (see Open), and
  stand 0.7 to 1.5 pt off by that.
- **Measured** (charts of 250 x 220 pt and three other sizes, type of 6 to 18 pt, Calibri, Arial, Times New Roman). A *line* is
  the face's own, ascent and descent (`faceLine`):
  - An entry is a cell for its key and then its name. A filled key is a square of 0.45 of a line in the middle of a cell twice as
    wide; a line's is 19.2 pt in a cell of 24, and then every key is. The name begins 0.4 pt before its cell ends, its
    baseline 0.3 of its size under the middle of the key.
  - A row is 0.99 of a line and 6 pt high, all rows as high as the one with the most lines. A name goes on to another line where key
    and name would take more than a third of the chart (beside the plot) or nine tenths of it (over or under).
  - **At the side** it is one column, 6 pt from the edge, in the middle of the height the title leaves, and the plot gives way to it
    by its width and 12 pt. **It lists as many entries as it is high for and drops the others.** fdo78474.docx holds a screenshot of
    itself in Word 2007, and Word drops the fourth of four there, the rows 18 pt apart.
  - **At the foot and the top** one row where nine tenths of the chart hold it: a fifth wider than the entries, but no more than
    that, and what is free stands before each entry and after the last. Otherwise columns as wide as the widest entry, in no more
    rows than they need, filled row by row.
  - **In the corner** (`tr`, read as the right side before, in an `.xls` too) as at the right, but from the top, and
    the plot stands under it as well.
  - **In a box of the author's** the rows and columns spread over it: one row where one holds the names at the foot, else as many
    columns as fit. The plot keeps clear of where the automatic legend would have stood.
  - Over the plot (`c:overlay`) it stands where it would have, and takes nothing.
- **A title** of the chart takes 6 pt, its lines and 1.73 pt over and under them, and the plot begins 11 pt under that.
- **A pie and a ring** fill what is left but for 11 pt at each side: we drew them 4 pt from it and then a twentieth smaller.
- **Inferred, not seen in Office:** that PowerPoint does as Excel and Word do, though the author's own shapes over the plot of tdf149985.pptx stand on the plot's column now.
- A line's key is 19.2 pt long at 6, 8, 14 and 18 pt too (`ch11-title`).
- **An axis' title** (measured 23.12 in Excel's prints `ch10a-legend2` and `ch11-title16` and in Word's `chw-12`; until then ours began 4 pt from the edge and took 1.5 of its size):
  its box begins 11 pt from the chart's edge, past the legend; it is one line of the title's face and 1.5 pt over and under it, 3 pt longer than the text at each end; the labels stand 1.5 pt after it. The line has the
  face's own gap over it, which the chart's title does not have in ours: Arial .0327 of the size, Times New Roman .0425, Calibri none (`titleLine`; the gaps are the installed fonts' own `hhea`, one value a face). Its baseline is where that
  puts it, its middle the axis' middle; a title that stands level beside an upright axis is the same box, as wide as the text. Checked: Calibri 10, Arial 14 and 18 in Excel, Arial 18 upright and lying in Word, each
  within 0.2 pt. The second value axis' title is the same on the right, a surface's too: inferred. A title its author moved keeps the band it had (`ch17-layout`; so do a chart's title and a legend).
- **Counted:** 8 of the 71 corpus files with charts change by it (123233_charts, 57362, 64450, DataTableCities, clone_sheet and shape-macro-ext-ref, all .xlsx, tdf124398_groupshapeChart.docx, 12843-1.xls), the plots of the last 8.7 pt to the right.
  `libreoffice` keeps the numbers it had.
- The face and the size of a title that states none have an entry of their own.
- **LibreOffice 26.8** sets the rows closer and lists every entry.
- **Under layoutProfile `'libreoffice'`** all of this is as it was before: the legend in one column or one row with every entry, the
  title's band and the plot's room (`layoutPlainLegend`, `marginOf`, `Chart` with `byLibreOffice` inside `chart-geometry.ts`). It is
  what we drew, not measured in LibreOffice again. HTML has no profile and follows Excel. Rendered under that profile, all 71
  corpus files with charts are what they were before the change (8197a9c), and by default what they were after it.
- **Counted:** 57 of the 71 corpus files with charts change, 96 pages. All were looked at beside the state before, 12 of them beside
  LibreOffice's. The nine names at the foot of 12843-1.xls's charts ran out of both sides and stand in two rows now. fdo78474.docx
  loses an entry, as in Word. No other page is the worse for it.
- **Skills:** none speaks of a chart's legend.
- **Checks:** `tests/chart-legend-place.test.ts` (17, its numbers Excel's) and one case of `tests/xls-chart-format.test.ts`; all 18
  fail without it. Eight more cases there hold the other profile.

### What a chart leaves unsaid, in its copy — 2026-12-23, after reamkit 1.40.0

A chart part says little of what is drawn: its colours, rules, faces and often its title are the application's, by the theme of the file, by the chart's style and by its data. Ream carries what they come to, and used to write all of that as said.

- `Chart.automatic` holds what the application would draw by itself: the style (`c:style`, §21.2.2.202), whether automatic rules are grey, the title made up of the series' name, the frame, the axes' and gridlines' rules, the outline of styles 9 to 16, the text of the whole chart and what stands under it, and the number formats of axes linked to their cells (§21.2.2.121). A part that is equal to it was left unsaid. A value changed after reading is no longer equal, and is written.
- A workbook that keeps its theme part keeps all of it unsaid: no `c:spPr` where the chart had none, a series its own `c:idx` (whose turn of the colours it takes), points no colours of their own. The style is written with it, as `c14:style` in an `mc:AlternateContent` where the automatic rules are grey: Excel prints them grey for that element, and for a book of Office 2007 (probes x9h to x9t, ch12), and a written workbook does not say that Office 2007 wrote it.
- A file without that theme (every .docx Ream writes, a workbook made from .xls or from another format, a chart with a theme or a colour map of its own) is told the colours, rules and faces, its text once, in `c:chartSpace/c:txPr`.
- In both: a title made up stays without words; a part says of its text only what the chart's does not; an axis linked to its cells stays linked; a plot that says nothing says nothing, and one that says `a:noFill` says it.
- Counted over the 100 chart parts of 64 corpus files that have a copy to compare (`.git/wip-charts/census-copy.mts`), charts whose copy states what the source does not, before and after: text of labels 59 and 0, text of a legend 35 and 0, of axes 26 and 0, a frame's fill 37 and 23, the plot's 35 and 3, a title's words 30 and 0, gridlines 27 and 17, axes 26 and 16, series 19 and 12, markers 8 and 5. What is left are the .docx copies. Rounded corners stay stated (36), as they were read.
- Checked: a chart read from its copy is the chart read from its source, field by field, but for defaults written out and the theme's own values in a .docx (`copy-same.mts`, 121 charts of 71 files); LibreOffice prints 60509, WithThreeCharts, clone_sheet, 45544 and 47813 as it prints their copies, except where Ream read a chart of Office 2007 by today's defaults, as it no longer does (see the entry on absent elements).
- Not looked at in Office. Open: a title that is a formula (`c:tx/c:strRef`) is written as its words; `c:lang` and `c:showDLblsOverMax` are not kept; the automatic lines of drop lines, high-low lines and up-down bars are written out.

### A bubble chart written for Excel — 2026-12-23, after reamkit 1.40.0

Excel for Mac crashed on 23 December at a probe of ours, 21 bubble charts by hand (`ch1a-bubble.xlsx`), so what Ream's writer makes of a bubble chart was held against the standard and Microsoft's documents.

- [MS-OI29500] on §21.2.2.20: Office does not take the `c:bubble3D` that the standard allows in a `c:bubbleChart`, and no more than 255 series. The last chart of the probe has the first. Ream has never written it: only in a series and a point, always 0. The schema check of the tests (`chart-schema.ts`) now refuses it in the group. That it is what crashed Excel is not shown.
- A series whose file names no sizes had no `c:bubbleSize` in its copy; it has a list of ones now, one for each point, as Excel gives such a series (from memory, not measured here), and as Ream draws it.
- A size of 0 is written as 0 and a blank one is left out of the points that are counted, the usual form of a cache; `c:bubbleScale` 0 stays, for Microsoft's `ChartGroup.BubbleScale` takes 0 to 300. `c:sizeRepresents` is written only for widths, `area` being its default (§21.2.2.193).
- Not opened in Excel. `.git/wip-charts/probes/ch14-ream-bubble.xlsx` is one chart by Ream's own writer, for the user to decide on.

### What an absent element of a chart means, by the Office that wrote it — 2026-12-23, after reamkit 1.40.0

The standard gives most of a chart's switches the default `true`. Office 2007 leaves out a switch that is off all the same, and today's Office reads its files so.
Excel for Mac 16.118 printed the same charts from a book whose `docProps/app.xml` says `AppVersion` 12 and from one that says 16.03 (our probes `ch12-app12` and
`ch12-app16`): what they leave out is off in the first and on in the second. A book that names no version is read as the second (`ch7a-rest`).

- **Where:** `isOfOffice2007` in `chart-parser.ts` asks the file, `ChartHost.office2007` carries it, and each reader of an element asks for its own default.
- **Bars below zero** (`c:invertIfNegative`, §21.2.2.86) are turned round where nothing is said. Measured on `ch7a-rest`: absent, without a `val` and with 1 alike, white
  with a black rule of 0.75 pt, whatever the theme's rules are; a gradient runs the other way and has no such rule. Inferred: that a bar whose series states a rule keeps it, and
  that a colour of `c14:invertSolidFillFmt` has none. LibreOffice 26.8 never turns a bar, not even for 1, so under its profile none is. No page of the 71 corpus files with charts changes.
- **The angles of a 3-D view** (`c:rotX`, `c:rotY`, §21.2.2.228) that a view leaves out are 15 up and 20 round in a file of 2007, a pie's 15 and 0; elsewhere 0, as measured before. Inferred for 2007 from LibreOffice at first, measured in `ch13`
  since (a pie, columns). Five corpus files changed: the flat strips of 45544.xlsx and of
  45540_classic_Header.xlsx and _Footer.xlsx are tilted discs now, and the columns of chart-prop.docx and of slide 5 of 5864.pptx boxes seen from the side, all as in LibreOffice.
- **A chart without a `c:view3D`** is seen from 15 up and 20 round (a pie from 15 and 0) in every file, in perspective. It was seen square on in a later file, as if the view were there and said nothing. Measured in `ch13` on a pie, columns and
  a surface; LibreOffice 26.8 has the pie and the columns so too.
- **`c:rAngAx`** that a stated view leaves out is a yes in a later file and a no in one of 2007. A surface was believed to be in perspective in both. Measured in `ch13` on a surface and on columns (the columns of a view that is not at right angles are
  drawn at right angles still, see the entry on 3-D bars).
- **LibreOffice** takes 15 and 20 for the angles a view leaves out in later files as well; its profile keeps them (`ChartAutomatic.viewByLibreOffice`), and had them at 0 before.
- **Counted:** no corpus file has a 3-D chart without a view, or a later file's view without an angle or without `c:rAngAx`: none of the 71 changes.
- **Tick marks** (`c:majorTickMark`, `c:minorTickMark`): the major ones outside and no minor ones in a file of 2007, both across the axis elsewhere. Measured in `ch12`. Ten corpus files change, all
  of 2007, each to what LibreOffice draws: 47813, 60255_extra_drawingparts, WithChart, WithChartSheet, WithThreeCharts, WithTwoCharts, chart_sheet (.xlsx), 5864 and the cooper deck (.pptx), chart-prop.docx.
- **A legend** (`c:overlay`, §21.2.2.132) lies over the plot where it does not say, and beside it in a file of 2007. Measured in `ch12`. LibreOffice has it beside in both, and so has its profile. One corpus
  file changes, clone_sheet.xlsx, which names no version: its two legends cover the right end of the plot now.
- **A title** without the element lies over the plot too in a workbook, and above it in a file of 2007. Until `ch13` was printed it was believed to be above it in every file. Measured in `ch13`: the plot begins where it does
  without a title, and the title is where it was. LibreOffice has it above in both, and so has its profile. In a document and a deck it stays above until Word has printed a probe (`ChartHost.isWorkbook`): fdo78474.docx,
  which names no version, holds a screenshot of itself in Word 2007 with the title above the pie. One corpus file changes, clone_sheet.xlsx, which names no version. The titles of axes have the element too, not asked yet and not read.
- **A title made up** (`c:autoTitleDeleted`, §21.2.2.10): a chart without a `c:title` is called by its one series, where the series has a name and the element says 0, and in a file of 2007 also where it is absent; elsewhere
  absent is a 1. Until `ch13` was printed no such chart was believed to have a title. Measured in `ch13`: "S1" in both books with 0, in that of 2007 alone without the element, bold, 18 pt there and 10 in the later one, the plot under it.
  LibreOffice 26.8 has the same rule. It and Ream call a pie of several series by the first, which it shows alone: inferred for Excel, as is that a series without a name gives none. Open: a `c:title` without words in a
  file of today that lacks the element, which is made up as before. No corpus file changes: the only chart of the 71 files with one series, no title and a 0 (orderOfCNumFmtElements.xlsx) has no name on its series.
- **Points of a colour each** (`c:varyColors`, §21.2.2.227): a group that does not say varies them, a pie of 2007 has all its slices in one. Measured in `ch12`. LibreOffice has one colour in both. The points of
  a line, a scatter and a radar stay in one colour, a loss (`oneColorLine`), told now for a silent group too. A stock chart and a surface have no such element. No corpus file changes.
- **The parts of a data label** (`c:showVal`, `c:showCatName`, `c:showSerName`, `c:showPercent`, `c:showLegendKey`) are shown where the labels do not name them, and are not in a file of 2007. Measured in `ch12`: "S1; a; 3; 15%"
  beside the key. The key is not drawn, a loss of its own (`labelKeys`). No corpus file changes.
- **Blank cells** (`c:dispBlanksAs`, §21.2.2.42): a line that does not say breaks there in a file of 2007 and falls to zero elsewhere. Measured in `ch13` for both, and in Word for a file of today (`chw-16`). No corpus file changes.
- **An axis** (`c:delete`, §21.2.2.40) that does not say it is there is deleted, line, labels and the room for them, its gridlines alone left; in a file of 2007 it is there. Until `ch13` was printed the axis was believed to be
  there in every file. Measured in `ch13`. LibreOffice 26.8 draws it in both, and so does its profile (`ChartAutomatic.axes` keeps what it draws). `<c:delete/>` without a value is a yes, which was read as a no.
  One corpus file changes, clone_sheet.xlsx, which names no version: its two charts lose their axes, as Excel deletes them. A title's c:overlay on an axis is not asked yet.
- **Which files are of today:** all but those that state 12. A book whose `docProps/app.xml` names Excel and no version is printed as one of 16 (`ch15b`, its first two charts: the legends lie over the plot). LibreOffice's own
  exports state every element of these but `c:dispBlanksAs` (one of three), and the two corpus books without an app.xml (64450, 65016) state their axes. No chart written by Google or Apache POI is in the corpus: not checked.
- **Not changed:** `c:plotVisOnly`, which no print has settled yet.
- **Rounded corners** (`c:roundedCorners`, §21.2.2.159): the frame of a chart that does not say has them, its fill with them, and that of a file of 2007 has none. Measured in `ch12`: quarters of a circle of 10 pt on a
  chart 250 by 220 pt. Inferred: that it is 10 pt at every size. LibreOffice draws none, and its profile neither. Three corpus files change, 64450, 65016 and clone_sheet (.xlsx). The element was not read, and was always written as 0.
- **Skills:** none speaks of what a chart leaves unsaid.
- **Checks:** `tests/chart-unsaid.test.ts`, a case for each element, the same chart read as a file of 2007 and as one of today.

### The points of a reversed category axis — 2026-12-23, after reamkit 1.40.0

- **Change:** an axis that runs backwards (`c:orientation`, §21.2.2.130) is laid out by turning its categories round, and what a point has by its own index did not turn with them: the colours of a varied chart, the
  order of its keys in the legend, a point's shadow and whether it turns white below zero. They do now (`turnOfPoint`, `withReversedCategories`).
- **Inferred, not seen in Excel:** that the legend lists the points in the order of the file whichever way the axis runs.
- **Counted:** one of the 71 corpus files with charts has such an axis, dataValidationTableRange.xlsx, and says nothing of single points: no page changes.
- **Skills:** none names it. **Checks:** `tests/chart-reversed-points.test.ts` (2), both of which fail on the code before.

### Smoothed lines — 2026-12-23, after reamkit 1.40.0

- **Change:** `c:smooth` (§21.2.2.194) was not read and every line ran straight from point to point. A line, a scatter's and a stock chart's, that says so runs in a curve now, in PDF, SVG and HTML, and is written back; `.xls` says it in
  SerFmt's fSmoothedLine ([MS-XLS] §2.4.251). One that does not say is smoothed, but in a file of Office 2007 (`ch12`). It is the series that says it: `c:scatterStyle` was what our writer went by.
- **Excel's curve,** measured on 22 lines of `ch7a-rest` and `ch12` to 0.004 pt: between P1 and P2 a cubic whose arms are a sixth of P2 - P0 and of P3 - P1, a third of the way itself at an end of the line. Where an arm is longer than half the way
  from P1 to P2, both are cut by the factor that leaves the longer one at that half. Not measured: a way both of whose arms are too long.
- **LibreOffice's,** under its profile: a natural cubic spline over an even step from point to point (`smooth-look.xlsx`, to 0.05 pt), and one smoothed series smooths all of its kind.
- **Where:** `chart-curves.ts`; `ChartPolyline.curves` holds the arms, so that a line cut at a gap or at a point with a rule of its own bends as the whole does.
- **Counted:** two of 71 corpus files change, tdf124398_groupshapeChart.docx, whose blue line says so and whose orange one does not, and clone_sheet.xlsx, which does not say.
- **Skills:** none names it. **Checks:** `tests/chart-curves.test.ts` (10), a case each in `tests/xls-chart-format.test.ts` and `tests/html-writer.test.ts`.

### The size of a title — 2026-12-23, after reamkit 1.40.0

A title that states no size was set at the chart's text size. Excel for Mac 16.118 printed our probe `ch11-title`, the same 22 charts from a book of Office 2007
(`AppVersion` 12) and from one of today's.

- **Where the chart states a size** (`c:chartSpace/c:txPr`), its title is 1.2 times that: 8 pt gives 9.6 and 18 gives 21.6, typed or made up of the series' name, in both books. The PDF
  has whole points there, 10 and 22, so the tenths are taken from LibreOffice, which has 9.6 and 21.5, and not seen in Excel.
- **Where it states none**, the title is 18 pt in a book of 2007 and in a chart with `c14:style`, and 10 elsewhere. fdo78474.docx shows its own title at 18 in a screenshot of Word 2007, but
  names no version and has no `c14:style`: by default it stays at 10, and so does fdo76098.docx.
- **A title whose words have no paragraph properties** (no `a:pPr/a:defRPr` in the first paragraph) takes nothing from the chart: Arial, 18 pt, not bold, but for what its run says. So does an axis' title.
  With an empty `a:defRPr` an axis' title is in the chart's face and size, bold. The words of a data label are in the chart's text either way.
- **LibreOffice 26.8**: 18 pt where nothing is said, in any book, 1.2 times a stated size, and titles without paragraph properties like any other (`titlesByLibreOffice` in `chart-text.ts`). Its profile
  follows it, HTML follows Excel.
- **Copies:** a size the file leaves to the application stays unsaid (`Chart.automatic.titlePt`), and the chart's own size is written even where it is the usual 10 pt, because the title goes by it.
- **Counted** in the 71 corpus files with charts: seven change by default, the bar, line, pie, radar and scatter chart decks (.pptx, 18 to 21.6 pt), 60509 and WithThreeCharts (.xlsx, 10 to 18), and nine under
  LibreOffice's profile, the same and fdo76098 and fdo78474 (.docx). Looked at beside LibreOffice's pages: each title is as large as there. No corpus title is without paragraph properties.
- **Inferred:** that PowerPoint and Word do as Excel does.
- **Skills:** none. `scope.md` says it now.
- **Checks:** `tests/chart-text.test.ts` (3 and one corrected) and `tests/chart-copy-unsaid.test.ts` (5).

### The labels of a pie — 2026-12-23, after reamkit 1.40.0

Excel for Mac 16.118 printed our probe `ch6-legend`, among it twelve pies of 250 by 220 pt with labels: 40, 25, 15, 10, 6 and 4, Alpha to Zeta, name and share. Ours are measured against its PDF
(`.git/wip-charts/words.sh ch6-legend`, the largest difference of a chart's words).

- **The pie gives way by an eighth** to labels that may stand outside it, `outEnd`, `bestFit` or no `c:dLblPos` (§21.2.2.48), whatever their size and number: a radius of 85.25 for 99 and 74.38 for 86.57, both as
  printed. Labels in the middle or at the inner end leave it whole. It was as small as the labels asked.
- **A line of a label** is at most a fifth of the chart's width less 6.5 pt wide: "The fourth" (43.0) stands on one, "The first of" (44.1) does not. A longer word is broken, "Epsilo / n".
- **`ctr`** is the middle of the radius, **`inEnd`** has the text's farthest corner 1.2 pt within the edge, on the slice's ray: 0.6 and 1.1 pt off across; "Epsilon" alone is 2.4 off down, unexplained.
- **`outEnd`** stands 4 pt past the slice, beside it or over it. One may lie over the next, as "Delta" and "Epsilon" do in 18 pt, and none has a line: within 1.1 pt.
- **`bestFit`** is inside where the slice holds the text's four corners, broken at more of its spaces if that helps ("The / fifth"), and outside where it does not, touching the pie. Those that would run into each other go
  round it in their order.
- **Leader lines** (§21.2.2.183) are drawn to labels moved away from their slices though `c:showLeaderLines` is unsaid, black and half a point; a copy leaves it unsaid. Where they are touching there is none.
- **Open:** where Excel puts the labels that run into each other. Ours have its order, its sides and its lines, and are up to 28 pt off in `pieFit`, 35 in `pieFit18`, 73 in `pieFitMany`. It also moves a label within a large slice
  by a few points off the ray (3 pt of a number, 8 of three lines).
- **Inferred:** that 3-D pies follow the same rules, which no print has with labels; that the fifth holds in a chart of any width; that a file of Office 2007 has no lines where it says nothing; that a label its author moved counts
  from the place of one line. A pie of pie keeps the rules it had.
- **LibreOffice's profile** draws as it did.
- **Counted** in the 71 corpus files with charts: five change, all of 3-D pies, 45540_classic_Footer, 45540_classic_Header, 45544 and orderOfCNumFmtElements (.xlsx) and LIBRE_OFFICE-100610-0.pptx. Looked at beside LibreOffice's pages:
  the pies of the deck are smaller, as there, their labels at the edge rather than in the middle; "Financial Services - Diversified" is off its pie. In orderOfCNumFmtElements.xlsx "0,4кВ" lies half over a slice, where it lay over
  two and a label.
- **Skills:** none. `scope.md` says it now.
- **Checks:** `tests/chart-pie-labels.test.ts` (24, five of which fail on the rules before) and one in `tests/chart.test.ts`.

### Logarithmic axes — 2026-12-23, after reamkit 1.40.0

- **Change:** a value axis with §21.2.2.98 `c:logBase` is logarithmic, either axis of a scatter and the second one of a combination among them, in PDF, SVG and HTML, and from .xls; it was drawn linear and reported. The base
  is kept (`Chart.valAxisLogBase`, `secondaryValAxisLogBase`, `xAxisLogBase`) and written back. The loss `logScale` is gone.
- **Measured** in Excel for Mac 16.118's print of our probe `ch7b`, words within 0.4 pt: the ends are whole powers of the base, 1…50000 on 1…100000, 1…90 on 1…128 by twos, 0.01…90 on 0.01…100, without the room Excel leaves
  over a linear axis. The category axis crosses at 1 though the file says `autoZero`, and columns under 1 hang from there, white with the black rule of bars below zero.
- **Published:** 8…12 runs 1…100, a major unit of 100 is two powers, minor marks stand at 2 to 9 times each power whatever the minor unit, fixed ends need be no powers (8 is labelled 8 and 80), zeros "do not show up"
  ([Peltier](https://peltiertech.com/logarithmic-axes-in-excel-charts/)); data all over 10 begin at 1 all the same (a newsgroup's report of 2001).
- **Inferred:** hence the ends go by the rule of linear axes put to the powers: from 1, or to 1 for data under it, unless the data lie closer together than a sixth of the farther. That a value not over zero breaks a line; that too many
  powers for the axis are labelled every second, fifth or tenth; that the shares of a whole stand on the foot of theirs. `ch15-log` (22 charts) asks Excel.
- **LibreOffice 26.8** takes every base for 10, begins at the power below the data, one lower where they begin on a power over 1, crosses at the foot, turns no bar white and joins a line over a zero. Its profile follows it, but for a chart of
  shares, which LibreOffice leaves empty, and a value under zero, which it draws as if over it.
- **.xls** (§2.4.341 ValueRange's fLog): the ends, the major unit and the crossing are powers of 10. The standard does not say so; LibreOffice writes and reads them so. Another base stands in a CrtMlFrt (XmlTkLogBaseFrt), which is
  not read: open.
- **Counted** in the 71 corpus files with charts: tdf124398_groupshapeChart.docx changes, in both profiles: its frequencies, 10 kHz to 10 MHz, are spread by decades instead of crowding at the left. LibreOffice draws no chart in that group.
- **Skills:** none. `scope.md` says it now.
- **Checks:** `tests/chart-log-axis.test.ts` (13), one in `tests/xls-chart-format.test.ts`, two of `tests/chart-losses.test.ts` turned round.

### The shapes of 3-D bars, and 3-D charts from .xls — 2026-12-23, after reamkit 1.40.0

- **Change:** the bars of a 3-D chart are cylinders, cones and pyramids where the group's §21.2.2.177 `c:shape` or a series' own says so (`Chart.bar3D.shape`, `ChartSeries.barShape`; `chart-bar-shapes.ts`), and are written back so. They
  were boxes, and the loss `barShape` said it; it is gone.
- **Measured** in Excel for Mac 16.118's print of our probe `ch7b` (eight charts): a round bar is seen as wide as the hypotenuse of its box's width and depth on the page (12.5 pt for 11.6 and 4.2), brightest in the middle (1.06 of its colour) and
  falling with the square of the way to its sides (0.66); one that lies is brightest a third of the way down (1.12 to 0.66). Tops are 0.76, right ends 0.635, as a box's. A cone or a pyramid runs to a point at its value, a stack of them is one, and
  what leans back catches more light: a pyramid's front 0.45 of the tangent of its lean, a cone's highlight 2.4 times as fast. One `ToMax` is cut off where the greatest bar's would go on, as [MS-OI29500] says of §21.2.3.42 ST_Shape.
- **Inferred:** bars below zero hang with their base up; lying cones have no light from leaning; a series' rule goes round the outline and the cap.
- **LibreOffice 26.8** draws the same shapes but none cut off (`coneToMax` is a cone); its profile follows it.
- **.xls:** a bar or pie group with §2.4.46 Chart3d is drawn in space: its turn, height of the eye, depth and gap; its walls and floor from §2.4.12 AxisLine's id 3, its shapes from §2.4.47 Chart3DBarShape. Both were drawn flat, and nothing said so.
  No .xls, .doc or .ppt of the corpus holds a Chart3d record; checked on LibreOffice's .xls of `ch7b`. An automatic wall is left unfilled: inferred.
- **Open:** a chart seen in perspective (`c:rAngAx` 0) is drawn with right angles; the front plane of the box stands up to 4 pt off Excel's.
- **Counted** in the 71 corpus files with charts: chart-prop.docx changes, in both profiles: its boxes are cylinders, as in LibreOffice's.
- **Skills:** none. `scope.md` says it now.
- **Checks:** `tests/chart-bar-shapes.test.ts` (10), two in `tests/xls-chart-format.test.ts`, two of `tests/chart-losses.test.ts` turned round.

### The rings of a doughnut — 2026-12-23, after reamkit 1.40.0

- **Change:** a §21.2.2.50 `c:doughnutChart` draws a ring a series, the first inside, as wide as each other between the hole and the rim, and the hole is as large as §21.2.2.82 `c:holeSize` says (`Chart.holePercent`; an .xls' Pie.pcDonut).
  Only the first series was drawn, nothing said so, and every hole was half: a white disc over what lay behind it. A slice is its part of the ring now (`ChartWedge.innerR`).
- **Measured** in Excel for Mac 16.118's print of our probe `ch7b` (two and three series; holes of 10, 50 and 75 %): rims at the hole plus even shares of the rest, each series by its own values in the colours of the categories.
- **A hole that is not stated is none:** Excel prints a pie for `ch13`, with an AppVersion of 12 and of 16, and Word one for `chw-16` (`Chart.holePercent` 0). We drew half. The copy leaves the element out again; a chart made without a file still states half, as Office wants the element ([MS-OI29500] on §21.2.2.50). PowerPoint is taken for the same.
- **LibreOffice 26.8** leaves the hole a ring's width (a half, a third, a quarter) whatever the file states; its profile follows it.
- **Inferred:** only the outer ring's slices stand out by their explosion; a ring's labels stand in its middle. 1 to 90 %
  is what Office takes ([MS-OI29500] 2.1.1586).
- **Counted** in the 71 corpus files with charts: chart_pt_color_bg1.pptx changes in both profiles: its moved slice keeps its inner rim. None has two rings.
- **Skills:** none. `scope.md` says it now.
- **Checks:** `tests/chart-rings.test.ts` (7).

### The data table under a chart — 2026-12-23, after reamkit 1.40.1

- **Change:** §21.2.2.54 `c:dTable` and [MS-XLS] §2.4.73 Dat are read (`Chart.dataTable`), drawn (`chart-data-table.ts`) and written back: the categories in its head, a row a series, each value in the format of its cell, a blank one empty, and by its four switches the rules between rows and columns, the outline and the legend keys.
  It was a loss, and the series of an .xls chart with keys in its table stood in a legend made up for them; that legend is gone.
- **Measured** in Excel for Mac 16.118's print of our probe `ch7b` (five charts of 250 by 220 pt, text of 10 pt; every word within half a point of it):
  - Under columns and lines the table hangs from the plot, in the place of the axis' labels and marks: a head of a line and 3.2 pt, rows of a line and 3.4, five points over the foot of the chart or its legend, from 17 pt off the left edge to the plot's right one. Each column is as wide as a category.
  - Under lying bars it stands apart, 7.6 pt under the labels of the values, to 11 pt from the edges, and the axis keeps its names.
  - Names begin 1.9 pt into their column, or after a key .45 of a line square, or a line's of 18.5 pt with its marker. No cell stands over them. Rules are the chart's automatic grey.
  - Standing stacks are listed from the top one down, lying clusters from the last series, all others in order.
- **LibreOffice 26.8** has rows 15.7 pt high in 10 pt, lists the series in order always, and reads no table from an .xls: its profile has none there either.
- **Not under a pie, doughnut, radar, scatter or bubble chart** ([MS-XLS] §2.2.3.14). Under a surface it stays a loss.
- **Its characters** go to the font's subset (`forEachChartText`): a name of a series that stood in the table alone was drawn with gaps, as were the words of a number format, until the print of `ch16-table` was laid beside ours. A test asks that every character of the scene is among them.
- **Measured** in Excel's prints of our probes `ch15b` and `ch16-table` (17 charts): each of the first three switches governs its own rules alone, and categories stand between the axis' marks whatever `c:crossBetween` says, as inferred before. In columns too narrow for their text:
  - **A value** has as many characters as digits fit into its column, whole column over widest digit, and stays on one line. General is rounded to them, or takes its shortest form where none is so short; the rest of any value is cut: in 15.9 pt 98,765 stands as "98", 1234567 as "1E+", 98765 as "987"; in 26.2 pt 1 234 567 as "1 234"; in 18.8 pt 12.35% as "12,". Digits are lost so, and no sign says it: that is Excel's. We had such numbers go on in other lines, their rows as high.
  - **A heading** goes on in another line, broken in a word where it must, and the head is as high. All 32 of the two probes, at 10 and 18 pt, stand or break as if each letter took whole points, rounded up, and 1.06 to 1.67 pt of the column stayed free (1.37 is taken). No share of the column fits them ("icccann" fills .899 of one and stands, "Oceania" .889 and breaks), nor a distance off the text's own width.
  - **A series' name** has a third of the chart's width with its key, less 1.5 pt, and goes on in other lines, each in the middle of the longest; its key stands beside the first. The row is as high.
  - **A key** stands in the middle of a cell twice as wide as itself, .75 pt into the table, and the name .42 pt behind that cell: at 10 and at 18 pt the column of names is the longest, two keys and 3.0 pt. Distances fixed at 10 pt had been taken.
  - **`#N/A`** leaves its cell empty, in LibreOffice too. It was written.
  - **The value axis** has the steps it would have without the table: ten on 120.7 and on 133.2 pt in text of 10 pt, where a chart without one refuses them on 133.3. The steps are chosen before the table takes its room (see "The plot in a box its author sized"); so all 17 charts of `ch16-table` have Excel's steps.
- **Inferred:** an axis of dates by its columns; the room round the key of a line at sizes other than 10 pt.
- **Counted** in the 71 corpus files with charts: 12843-1.xls changes, its 17 charts. Under `libreoffice` it loses the legend made up for it, as LibreOffice has none.
- **Skills:** none. `scope.md` says it now.
- **Checks:** `tests/chart-data-table.test.ts` (19); `tests/xls-chart-format.test.ts` and `tests/chart-losses.test.ts` say the new rule.

### What the text of an .xls chart is set in — 2026-12-23, after reamkit 1.40.1

- **Change:** the title, the axes and their titles, the legend and the data table of an .xls chart are set in the face, size, weight and slant of the Font their FontX names ([MS-XLS] §2.4.123), in the colour of their Text (§2.4.324) or, on an axis, their Tick (§2.4.327): black where that says automatic, or there is no such record.
  A part without a FontX takes the chart's default text's, else the workbook's first font, as its East Asian face did before. Every text was 9 pt in our grey, a title 14, and only its East Asian face was read.
- **Seen** in 12843-1.xls: titles of 18 pt bold, axes of 10 pt, tables of 8 and 6. LibreOffice 26.8 sets its axes in 10 pt black as well.
- **Not read:** a chart's data labels and the runs of a text in fonts of their own; the scale of a font in a chart whose size changed since (Fbi), the Font record being taken as it stands.
- **Counted** in the 71 corpus files with charts: 12843-1.xls changes, in both profiles; no other .xls of the corpus holds a chart.
- **Skills:** none speaks of it.
- **Checks:** `tests/xls-chart-format.test.ts`, one case more.

### A bar whose outline alone is stated — 2026-12-23, after reamkit 1.40.1

- **Change:** a bar, a slice, an area and a filled radar whose `c:spPr` states an `a:ln` and no fill keep their automatic fill. The outline's colour was taken for the whole of them: right for a line, whose colour it is, and
  a pie with a white outline came out blank (Excel's print of `ch15b`, charts keyWhite4, keyRed2 and cylinderRuled). A point's own `c:spPr` (`c:dPt`) likewise. `isDrawnInLines` in `chart-parser.ts` says which series are lines.
- **Counted:** no page of the 71 corpus files with charts changes; tdf169781.pptx states such a series, and its outline is of the very colour of its bars.
- **Skills:** none, no guide speaks of the fill of a series.
- **Checks:** `tests/chart-fills.test.ts`, a case over the four kinds, a point and a line.

### The plot in a box its author sized — 2026-12-24, after reamkit 1.40.1

- **Change:** the `c:manualLayout` of a plot (§21.2.2.104) was followed where it is the plot alone (`inner`), and passed over where it holds the axes' labels too (`outer`, what a file means that says no `c:layoutTarget`), but for pies and radars. It is followed in charts of bars, lines, areas and points now. The titles of the axes stand beside the labels of a sized plot, no longer at the chart's edge.
- **Measured** in Excel for Mac's print of our probe `ch17-layout.xlsx` (28 charts, 250 x 220 pt, text of 10 pt, box .2/.15/.6/.6):
  - A plot of Excel's own is one in an outer box 5 pt inside the chart: labels begin 1.5 pt inside the box, half a line of them and 1 pt is free over the plot, the names' line under it, half of the last value and 6 pt right of it where the values lie. What has no labels reaches to the box; a plot of Excel's own keeps 11 pt from the chart there, 6 more.
  - The titles of the axes take nothing of the box. They stand outside it, as far from the labels as they do in any chart, and so they do beside an inner box. The table is in the box, and its foot is the box's.
  - A title and a legend moved elsewhere leave their room free all the same: the plot's edges are what they were (42.05 on the left, 37.19 over it, 206.35 on the right).
  - **The steps of an upright axis are chosen for the plot as it would be with labels on both axes, its names in one line:** 128 pt of plot have steps of two under deleted axes in a chart 150 pt high, where 128.85 have steps of one with labels in one of 165; names that turn and leave 65 pt do not make them longer; nor does a table. In an inner box the steps go by the box.
- **Checked:** every word of 20 of the 28 charts lies within 0.4 pt of Excel's. The others: a title and an axis' title moved by hand (1.7 and 1.9 pt, their boxes being 3 pt longer than the text at each end and not 1.35), names turned to 45° (the plot begins 3 pt further in), two of a table's headings, two of line keys at 7 and 14 pt, and the chart whose axis titles do not say whether they lie over the plot.
- **LibreOffice 26.8** fills the same box, the labels at its very edge, and sets the titles a fiftieth of the chart outside them; measured on the same probe and done so under `layoutProfile: 'libreoffice'`. Its steps are its own.
- **Inferred:** that the steps of points go by the same rule; that names in two lines, level, count as two. A surface in a sized box is not followed yet, nor is an inner box of a 3-D chart checked.
- **Counted:** one of the 71 corpus files with charts changes, tdf124398_groupshapeChart.docx, whose lying title stood 48 pt under its labels and stands beside them. 23 plots of the corpus' .xlsx, .docx and .pptx state an inner box, none that is seen an outer one.
- **An `.xls` chart's plot** says the same in three records of [MS-XLS], none of which was read:
  - Pos (§2.4.201) in the AxisParent of its primary axes: a place and a size in 4000ths of the chart, its labels in it. Of 12843-1.xls's 17 charts it is read now. The AxisParent itself holds the plot alone as Excel 97 drew it; ours comes within 54 of those 4000 across (9 pt) and 153 at its foot (18 pt), where the rows of our table are another height.
  - ShtProps (§2.4.261): fManPlotArea says that the Pos holds. The note at Pos says that the numbers mean nothing there; in all 17 charts they lie round the AxisParent's plot with the room its labels take, so ShtProps was followed.
  - CrtLayout12A (§2.4.67), which goes before them where its checksum holds, 1 where fManPlotArea and fAlwaysAutoPlotArea are equal. It is needed: Excel for Mac writes both flags and a Pos for a chart nobody touched, and only here that the plot is its own to place (six files it saved, `.git/wip-fn-band/patched-xls`).
  - Counted: 12843-1.xls's 17 pages with a chart, the plots some 24 pt lower at the top, so that the titles of both value axes stand under the chart's title and no longer beside it. LibreOffice has them there.
- **Skills:** none speaks of it. `scope.md` said already that a plot its author sized fills that box.
- **Checks:** `tests/chart-plot-box.test.ts` (14, Excel's numbers), 11 of which fail without it; three cases of `tests/xls-chart-format.test.ts`.

### Shapes over a chart of an .xls — 2026-12-24, after reamkit 1.40.1

- **Change:** what an author draws over a chart of an .xls (its substream has MSODrawing, Obj and TxO records of its own) is drawn over it, in
  a sheet and on a chart sheet: shapes with their words, pictures, the members of groups. It was reported as lost.
- **Placed** by shares: [MS-XLS] OfficeArtClientAnchorChart holds, past its flags, left, top, right and bottom as four-byte numbers in 4000ths
  of the chart. Its page could not be read, so no section is cited; the layout is what 12843-1.xls holds.
- **How:** `parseChartShapes` (`src/excel/xls/escher.ts`) reads the drawing as a sheet's, only the anchor differs; `shapesOver`
  (`src/excel/xls/biff-reader.ts`) puts them into `Chart.shapesOver`, so the page, HTML, SVG and Markdown have them as they have an .xlsx's.
- **Counted:** one of 71 corpus files with charts holds any: 12843-1.xls, two callouts in each chart that has them. Their boxes stand where
  LibreOffice has them, and their tips touch the last points of the lines they comment on, which also bears out the plot's rectangle.
- **Markers of 12843-1:** its x and plus markers stand on a filled square in ours and not in LibreOffice: MarkerFormat states a ground and
  neither fNotShowInt nor fNotShowBrd, so the ground is drawn as Excel draws one. Not printed by Excel: inferred.
- **Lost, and said:** a picture whose image cannot be read, form controls, a ground with a pattern (drawn in one colour), as on a sheet.
- **Docs:** `scope.md`: Excel, .xls. **Skills:** none.
- **Checks:** four cases in `tests/xls-drawing-places.test.ts`; all fail on the code before.

### Losses of charts and formulas — 2026-12-22, reamkit 1.38.0 (v1 after the pictures in SmartArt)

- **Change:** what a chart holds and no page shows is a loss, and stops a `strict`
  conversion. `Chart.undrawn` lists it, filled by the reader of a DrawingML chart and by
  the reader of an .xls one; `chartLosses` words it.
  - **Dropped:** §21.2.2.204 `c:surfaceChart` and §21.2.2.203 `c:surface3DChart`, §21.2.2.20
    `c:bubbleChart`, §21.2.2.126 `c:ofPieChart` ([MS-XLS] §2.4.272 Surf and §2.4.25 BopPop),
    alone in the plot or beside a kind that is drawn; trend lines (§21.2.2.211, §2.4.250
    SerAuxTrend) and error bars (§21.2.2.55, §2.4.249 SerAuxErrBar); a data table (§2.4.73
    Dat); a stacked chart's series lines and an area chart's drop lines (§2.4.68 CrtLine);
    the shapes drawn over a chart, where their part anchors any (drawn since 1.40.0).
  - **Degraded:** an .xls bubble chart drawn as a scatter (§2.4.243 Scatter's fBubbles), a
    3-D line or area chart drawn flat, bars that are cylinders, cones or pyramids drawn as
    boxes (drawn since 1.40.0; §2.4.47 Chart3DBarShape), a logarithmic axis drawn linear (drawn since 1.40.0; §2.4.341 ValueRange's
    fLog).
  - **A frame whose part holds no chart we can read**, in a document, a deck or a sheet; on
    a sheet a chart of a kind Office 2016 brought too, and a diagram without a cached
    drawing.
  - **A formula in the text of a drawing** (`a14:m`) that no fallback stands for.
- **`Ream` tells what a workbook's pages leave out.** `readXlsx` did; `Ream` and
  `createConverter` projected the workbook without asking. Each target tells of its own
  projection, once.
- **A metafile picture on a sheet is no loss** where it can be played: `readXlsx` still said
  that three pictures of WithDrawing.xlsx were not rendered, and all five are drawn.
- **Corrected:** the entry on pictures in SmartArt nodes, below, says that tdf129372.pptx's formula is not drawn. It is,
  from the picture its shape falls back to.
- **Counted:** no page of 1735 corpus files changes. Of all 2283 Office files, 48 that had no
  loss have one under `strict` now: 36 for cell notes that are not printed, 4 for embedded
  objects, 3 for a cap of the projection, and tdf128207.docx (surface), tdf131553.pptx
  (formula in a node), tdf149985.pptx (shapes over a chart), chart-prop.docx (bar shapes)
  and tdf124398_groupshapeChart.docx (logarithmic axis).
- **Found on the way:** `createConverter().convert` to PDF handed every source that is no
  workbook to the .docx converter; done since, see the entry above. Not done: an embedded
  object on a sheet has a preview that is not drawn. SmartArt in a header or a note is not drawn, and nothing says so.
- **Skills:** `convert-documents` says what a workbook's report holds.
- **Checks:** `tests/chart-losses.test.ts`, 19 cases, of which 14 fail without the change.

### Copies nearer their originals in LibreOffice — 2026-12-22, reamkit 1.38.0 (v1 after the lines beside drawings)

Six copies stood further off in LibreOffice since the document's own size was
written on Normal (see "The rest of a converted `.docx`, and its losses", below). Why, and
what was done:

- **tdf104061_tableSectionColumns.docx** (31.9 pt a word off, then 81.4, three
  pages for two): 0.02 now, and two pages. Three causes:
  - Two `w:tbl` one right after the other are one table to Word and LibreOffice
    unless their styles differ ([MS-DOC] 2.4.3), and a copy names none. The second
    of two that stood apart names an empty style now, "Table Apart".
  - `w:gridAfter` and `w:wAfter` (§17.4.15, §17.4.85) were not written: the
    columns a row leaves empty after its last cell. Its rows ran to the grid's end.
    They are written where the row states them, and not of a row that merely
    stops short: LibreOffice sets the two apart (gridbefore.docx).
  - A row's own `w:jc` (§17.4.27) was not read. LibreOffice sets a row's
    `w:gridBefore` otherwise where the row is centred. It is read and written; the
    layout sets a row by its table's, as before.
- **fdo68787.docx, fdo77725.docx, tdf123262_textFootnoteSeparators.docx** (2.2,
  1.8 and 3.0 pt): 0.09, 0.02 and 0.00. LibreOffice sets a note's number in the
  size of the note's paragraph style and raises it by the character style of its
  mark, whatever the number's own run says. A copy named neither, so the number
  stood on the line in Normal's 12 pt. A Word document's notes name their
  paragraph style now, with its face and size, and a raised number "footnote
  reference" or "endnote reference".
- **tdf108350_noFontdefaults.docx**: exact since the faces no layer names.
- **fdo78886.docx** (2.8, then 4.6): LibreOffice's own reading, and the copy is
  right. The package's defaults centre every paragraph and its Normal says left;
  in a table LibreOffice centres them all the same. Word for Mac sets them at the
  left in modes 12, 14 and 15 (our probe tjc).
- **Skills:** none. No skill speaks of what a copy holds beside its text.
- **Checks:** `tests/docx-writer.test.ts`, 2 cases more, and
  `tests/docx-footnotes-roundtrip.test.ts`, 2.
- **Found on the way:** LibreOffice sets the text of a table at the margin, in a
  document of Word 2010 and earlier, where the table states an indent of 0 or
  names a style, whichever, that has it or inherits it (tdf123757.docx, and five
  variants of its copy). Ours counted a style's own 0 and not one it took from
  "Normal Table", so the text of such a copy stood 5.15 pt to the right. "Table
  Apart" is not based on "Normal Table" for the same reason: it repeats its
  margins instead.
- **Corpus:** of 1113 documents copied, 99 copies change. In LibreOffice 31 of
  them stand nearer their originals, 19 of these exactly where the originals'
  words are, 65 as they stood, and 3 further off: tdf115557.docx (0.6 to 1.6 pt),
  whose notes' numbers name a style of LibreOffice's own, "Footnote Characters";
  tdf121441.docx (by 0.07); and tdf129912.docx, where one of several like symbols
  is taken for another in the comparison: over the words found on both pages it
  is nearer, 3.2 to 2.65 pt. In our
  own layout the same three copies as before differ from their originals, by
  under 0.8 pt, and no page count does.
- Up to mode 14 the alignment a table style states goes before one that Normal
  states (tjc). Done since: see "A table's style against the default paragraph
  style", above.

### Pictures in SmartArt nodes — 2026-12-22, reamkit 1.38.0 (v1 after the drawings in a table's cells)

- **Change:** a picture put into a node of a diagram, which the entry on a diagram's words
  left open, is drawn:
  - **On a slide**, from the cached drawing (`dsp:spTree`): its `r:embed` is a
    relationship of the drawing's own part, which nobody asked. A document's was drawn.
  - **In a diagram we lay out ourselves**, on a slide or in a document: the model keeps it
    (§21.4.2), on the point of the one box it was put into (`type="pres"`, by its
    `presAssocID` and `presName`) or on the node's own point; then it goes into the box
    the layout has for one (§21.4.3.5 `dgm:shape@blipPhldr`). The relationship is the
    data part's.
  - **What else the author set on one box**, its fill and its outline, comes from the same
    point and beats the node's: fdo79822.docx's four coloured marks were blue, and
    smartart-missing-bullet.pptx's dark frame pale green.
  - **A shape of a sheet**, and a node of a sheet's cached drawing, filled with a picture
    was an empty shape. No workbook of the corpus has one.
- **Counted:** 5 of 1735 corpus files change, one page each: the two above,
  tdf93830.pptx, smartart-simple.pptx and smartart-picture-strip.pptx. Each page was
  looked at beside LibreOffice's, which has the same pictures and colours. LibreOffice's
  is the only reference asked.
- **Found on the way, not done:** a formula in a slide's text (`a14:m`) is not drawn and
  nothing says so (tdf129372.pptx, and tdf131553.pptx in a node); a second diagram laid out
  on the same slide takes the first one's layout; a sheet's diagram without a cached
  drawing is not laid out, though `scope.md` said it was.
- **Skills:** none speaks of diagrams. `scope.md` does, and says so now.
- **Checks:** `tests/diagram-pictures.test.ts`, 10 cases, of which 8 fail without the
  change.

### Drawings in a table's cells — 2026-12-22, reamkit 1.38.0 (v1 after the hidden group in the line)

- **Change:** content that vanished from a table cell, found while drawing a chart there:
  - **A chart in a cell** was not drawn, in the line or anchored (§20.4.2.8, §20.4.2.3).
    It was read, and written to `.docx` and HTML.
  - **A drawing anchored in a cell** past the line a page break cuts the row at was on no
    page: all of a cell's anchored drawings went to the row's first piece, by the line
    numbers of the whole cell. Each goes with its paragraph now.
  - **One anchored in a turned or a stacked cell** was on no page unless it came after the
    cell's last line.
  - **A shape or a group alone in its paragraph** is a line of the cell now, as a chart is,
    where it hung beside the lines: its height counts where the row breaks, and it goes
    whole to the next page with the lines after it.
- **Tagged PDF:** a chart, a shape or a group in a cell is a Figure under the cell's TD or
  TH, with its alternative text; the words around it keep their P.
- **Counted:** none of 1735 corpus files changes. None of its 1133 Word documents has a
  chart or a diagram in a cell; 21 have a picture there and 7 a shape or a group.
- **Not measured:** our probe cell1 asks Word how a cell takes a chart, a picture and a
  group, one wider than the cell among them, and has not been printed. A chart and a
  shape wider than their cell are scaled to it as before, a picture is not. In a turned
  cell a chart and a shape stand upright at the cell's top.
- **Skills:** none speaks of these. `scope.md` says where a cell's drawings stand.
- **Checks:** `tests/cell-drawings.test.ts`, 27 cases, of which 15 fail without the change.

### A hidden group in the line — 2026-12-22, reamkit 1.38.0 (v1 after the radar charts as Excel sets them out)

- **Change, measured in Word for Mac** from our probe hid2, which the entry on words
  under a later drawing left open:
  - **A hidden group that stands in the line** (§20.4.2.8 `wp:inline`, `docPr` hidden)
    is not drawn and keeps its room, among words and alone in its paragraph: 75.36 pt
    from the words over a 40 pt group to those under it, as for one that is shown. Ream
    drew it.
  - A hidden chart in the line is printed at its size, as was taken from the picture.
- **Not measured:** a lone hidden shape and a canvas in the line are taken to follow the
  group, a diagram the chart.
- **Skills:** none speaks of these. `scope.md` says what a hidden drawing in the line
  leaves.
- **Checks:** a changed case in `tests/hidden-shapes.test.ts`, which fails without it.

### Radar charts, as Excel sets them out — 2026-12-22, reamkit 1.38.0 (v1 after the lines beside the drawings they meet)

- **Change, measured in Excel for Mac** from our probes rad1, rad2 and rad3: 133
  radar charts of 120 to 480 pt, their text in 7, 10 and 14 pt Calibri.
  - **Spokes** are ruled in the value axis' line, and only where the category axis
    has major gridlines, whatever line those state, or the value axis states a colour;
    a width alone rules none, nor does an axis hidden or deleted. Ours ruled them all.
  - **Tick marks** cross every spoke, 0.3175 of the values' size to a side; `out` is
    the side the values are written on, and there is none in the middle.
  - **The value axis** ends at the first step at its largest value or past it, with no
    twentieth over that, and has the steps a circle with no names round it would fit.
  - **A name** stands with its near edge at 1.04 of the radius, its lines centred on
    the widest of them; over and under the circle 0.9 pt from it. It takes a quarter
    of the chart's width less 22 pt, a word wider than that broken in it, and as many
    lines as four radii over the number of names hold, "…" ending the last where more
    are cut.
  - **The circle** gives way to the widest name beside it, or to the lines of the names
    within some 55° of the upright, over it and under it. Names too long for the
    circle that one line leaves are cut first, and it stays where their width sets it.
  - **A data label** stands a fifth of the radius out from its point.
  - **A value past a stated end** has the line run on, cut at the square round the
    circle; one under the least stands in the middle.
  - **Reversed values** have the largest in the middle.
- **Agreement:** all 129 without a legend stand within 1.1 pt of Excel's print, the
  names in its lines and cut where it cuts them. The 4 with a legend stand up to 13 pt
  off by the room the legend takes, which is next.
- **Also:** the "…" of a cut name was not among the letters its font is cut down to, in
  any kind of chart, and was printed blank.
- **Written back:** a radar whose value axis states no colour is written without one,
  or Excel would rule its spokes. An `.xls` is read by the same rules (`AxisLine` 1 of
  its category axis, the value axis' `LineFormat`, `ValueRange` fReversed).
- **Counted:** both of the corpus' radars change: radar-chart.pptx has five steps for
  two and its marks, chartex.docx its names closer in. LibreOffice scales both
  otherwise. No other of the 82 files with a chart changes in pixels.
- **Not measured:** minor tick marks on a radar; a filled area past a stated end, held
  at the circle here; names of more than 24 categories, thinned here where they would
  run into each other. Word and PowerPoint are taken to draw as Excel does. The
  reversed value axis of any other chart is still read as if it were not.
- **Skills:** none speaks of radars. `scope.md` says what rules their spokes.
- **Checks:** `tests/chart-radar.test.ts`, 46 cases with Excel's own figures, and one in
  `tests/xls-chart-format.test.ts`.

### Lines beside the drawings they meet — 2026-12-22, reamkit 1.38.0 (v1 after the untyped VML wrap)

- **Change, measured in Word for Mac** (22.12, our probes sqa, sqp, sqr, sqs and
  sqt in modes 14 and 15, sqm and sqn in 14; LibreOffice's PDFs of the same):
  - **A drawing with text at its sides** (§20.4.2.17–19: square, tight, through)
    that reaches lines set before its paragraph has those lines beside it, and
    stays where it stood. They ran through it. The lines are broken anew, so its
    paragraph may move down and not the drawing. Its stand-off reaches too.
  - Up to mode 14 the space after a paragraph's last line is of that line, and
    the drawing's top is rounded to a twip, as for one wrapped top and bottom;
    but for a tight one neither that space nor its stand-off above and below
    counts.
  - **At a page's foot, in mode 15:** one placed from its paragraph that would
    pass the bottom margin is moved up to it, as before; where it would rise over
    lines set before it for that, its paragraph goes to the next page with it,
    and the headings kept with that. A text box counts by the height it has
    grown to (sqt). LibreOffice moves it up over those lines unless they have no
    room beside it, or the paragraph has four drawings and more, one behind the
    text; `'libreoffice'` does so.
  - **Up to mode 14** it hangs below the margin, but never off the paper: its
    foot stops on the edge (tae 18, sqs 1 and 2), wrapped top and bottom too.
  - **Several drawings beside one line** leave it the room all of them leave.
    Only the first counted, and a line between two ran over the second.
  - A room under 36 pt was used by a paragraph whose every word fitted in it, down
    to 20 pt. Replaced since: see "Rooms beside a drawing", above.
  - A paragraph that begins beside a drawing and goes on overleaf has full lines
    there, and a line moved below one drawing is as wide as the next one lets it.
- **How:** the passes that pin a text frame (`FramePins`) pin such a drawing too,
  the first of each page at a time. They pinned one in the whole document, eight
  at most. A pin holds only while its page begins as it did when it was measured.
- **Skills:** none. No skill speaks of these places.
- **Checks:**
  - `tests/wrap-top-and-bottom.test.ts`, 13 cases more.
  - Word's PDFs, word by word: sqa, sqg, sqp, sqm, sqn, sqt, sqr15 and
    sqs15 have nothing off.
  - The corpus' 1156 Word documents, before and after: 8 change under `'word'`, 7
    under `'ream'` and 6 under `'libreoffice'`. There all six stand as
    LibreOffice's or nearer: tdf115719.docx and both tdf115719b.docx have its two
    pages, and had one. They have two under `'word'` as well, by the rule for a
    page's foot; tdf115719.docx holds the break Word itself saved in the
    paragraph of the two boxes (`w:lastRenderedPageBreak`).
  - tdf123243.docx has two pages under `'word'` and `'ream'`, by the same rule,
    and one in LibreOffice, whose own test asks for one. Word does as `'word'`
    (our probe tdh; see "Rooms beside a drawing", above).
- **Open:**
  - In a table's cell, a header or a footer the lines before a drawing were not set
    around it. They are now, as measured (probes cwc to cwj, the entries of 23.12).

### A VML shape whose wrap names no type — 2026-12-22, reamkit 1.38.0 (v1 after 0729e8b)

- **Change:** a `w10:wrap` with no `@type` wraps nothing. It was read as square.
  Word writes one for a shape in front of the text, or behind it, to say what the
  shape is placed from. Measured in Word for Mac (22.12, our probe sqv): the text
  runs through it as through `type="none"`, and beside `type="square"`.
- **Skills:** none.
- **Checks:** `tests/floats.test.ts`, 1 case. 23 of the corpus' `.docx` have such
  an element.
  - The corpus' 1156 Word documents: n820504.docx changes in every profile,
    n780563.docx too, TextFrameRotation.docx in two and n751077.docx in one. No
    page count moves and no word does.

### Words under a later drawing, drawings on a line of their own, and hidden ones in the line — 2026-12-22, reamkit 1.38.0 (v1 after the diagrams' words)

- **Change, measured in Word for Mac** from our probes grp1 and hid1 (Aptos 12 pt,
  line 278/240, 8 pt after):
  - **A hidden picture that stands in the line** (§20.4.2.8 `wp:inline`, `docPr`
    hidden) is printed at its full size (hid1, cases 2, 4 and 5). It was left out
    since the hidden objects' entry, below. An anchored one is not printed and takes
    no room, as there. LibreOffice has both the same.
  - **A group paints its members in order, words included** (grp1, case 4): the box
    over a chart covers the chart's category. The words of every shape came last on a
    page. A line that something later covers, by a filled shape, a picture or a
    shading, is now painted in its place, in every format; the rest still come last,
    where nothing is left to cover them.
  - **A picture, a chart or a group on a line of its own** has under it the space
    after and what the line spacing adds of the mark's line: 95.28 pt from the words
    over a 60 pt picture to those under it, 155.28 for a 120 pt chart, in a text box
    of a group (grp1, cases 6 and 7) as in the body (cases 1 to 4). In a text box a
    picture's height was multiplied by the spacing and a chart had no space after; in
    the body a chart and a group lacked the line's share, 2.32 pt.
- **Agreement:** every line of grp1 is within 0.2 pt of Word's print relative to its
  neighbours, but where Aptos' substitute breaks a line elsewhere.
- **Tagged PDF:** the words of such a group belong to its figure, not to an artifact.
- **Counted:** 95 of 1735 corpus files change (1133 Word documents, 496 decks, 106
  workbooks), 59 pages in pixels, all looked at. No page count changes.
  dml-picture-in-textframe.docx's box ends under its picture and fdo76591.docx's
  footer stands inside the page's frame, as in LibreOffice; backgrounds.pptx,
  ole.pptx, tdf125551.pptx and tdf123622.docx no longer show words that a later
  shape covers.
- **Not measured:** a hidden chart or group in the line is taken to follow the
  picture; our probe hid2 asks, and has not been printed. PowerPoint and Excel are
  taken to paint a group as Word does. A VML shape hidden in the line, and a `.doc`
  picture's `fHidden` there, are left out as before.
- **Found on the way, not done:** a chart alone in a table's cell is not drawn; a
  chart or a group among the words of a line stands over its paragraph, not in the
  line.
- **Skills:** none speaks of these. `scope.md` says which hidden drawings print and
  in what order a drawing's words are painted.
- **Checks:** `tests/covered-words.test.ts`, and new cases in `hidden-shapes` and
  `chart-in-group`; eight fail without the change.

### A diagram's words in their own rectangles and face — 2026-12-22, reamkit 1.38.0 (v1 after the drawings, notes, lists and line numbers)

- **Change:** the words of a SmartArt node on a slide or in a document stand in the
  frame its drawing states for them, `dsp:txXfrm`, where a sheet's already did. They
  were set in the middle of the node, but for a turned one. A target list's rings and
  a pool's boxes hold others, and their words stood under them or across them
  (60810.pptx slide 12, bnc880763.pptx, smartart-tdf134221.pptx).
- **The frame's turn** (`rot`) is counted from the node's own: most undo it, and
  tdf135953\_SmartArt\_textposition.pptx stands its words on end in a level node, as
  LibreOffice does. Where the frame is the node's own box and has no turn, the words
  stay on the node.
- **A diagram we lay out ourselves** takes two things its layout states:
  - `dgm:shape@zOrderOff`, the places a box is moved in the drawing order. The accent
    process lays out its words before the shape behind them and moves them up by one.
  - A side margin that is a share of the box (`lMarg` or `rMarg` with `refType` `w` or
    `h`), counted in millimetres and read as points: six tenths of the picture strip's
    box, which clears the picture on its corner. That unit is inferred from the
    layouts, not measured. A margin stated against the font size stays the default.
- **The face** of a diagram on a slide is the theme's that its style names
  (`dsp:style/a:fontRef`, major or minor), where a run names none. No placeholder
  stands behind a diagram, and its words were in the default face: customGeo.pptx's
  boxes are sized for Calibri and broke words in a wider one.
- **Counted:** 84 files of the corpus have a diagram; 63 change, 74 pages, 25 files of
  them by the rectangles alone. 60 of the pages were looked at beside LibreOffice's:
  the words of the cached drawings stand and break as they do there, but for one box
  in tdf145528\_SmartArt\_Matrix.pptx's middle. LibreOffice's is the only reference
  asked: PowerPoint's is not measured.
- **Found on the way, not done:** a picture that fills a node on a slide is not drawn
  (tdf93830.pptx, smartart-simple.pptx), and nothing says so; a sheet's label is not
  turned; a composite whose text states its left edge alone starts at the box's
  (smartart-composite-infer-right.pptx).
- **Skills:** none speaks of diagrams. `scope.md` does, and says so now.
- **Checks:** new cases in `smartart-docx`, `smartart-layout` and `pptx-slide`; four
  fail without the change.

### Drawings, notes, lists and line numbers as Word prints them — 2026-12-22, reamkit 1.38.0 (v1 after the charts held by their cells)

- **Change, measured in Word for Mac** where the rule was LibreOffice's or a
  guess; `'libreoffice'` keeps its own:
  - **A drawing wrapped top and bottom, up to mode 14** (probes tac14, tad14,
    sqa14, sqg14, sqm and sqn):
    - The space after a paragraph's last line is of that line: a drawing that
      reaches into it moves the line below itself.
    - Widow control does not see the push of a drawing, and may leave one line
      over it at a page's foot. A paragraph that keeps its lines together does.
    - A table goes past it row by row; in mode 15 whole. Beside one with text at its sides, see "A table
      beside a drawing" of 2026-12-23.
    - The drawing's top is rounded to the nearest twip and the lines' feet are
      not, so one whose top only meets a line reaches into it about every other
      time: 48 line heights and 20 stacks of lines, all as computed.
  - **In mode 15** a paragraph at the top of a page keeps its space before under
    such a drawing (tab15 c14), and a heading kept with a paragraph that goes to
    the next page for its drawing goes with it (sqg15 c9).
  - **A heading kept with the next paragraph** (§17.3.1.14) is kept with one a
    drawing is anchored in, however it is wrapped and in every profile. The count
    stopped at the drawing, and the heading stayed at the page's foot.
  - **Footnotes and endnotes:** between two footnotes of a page stands the larger
    of the space after and the space before, not both (two, au). The last keeps
    its space after. A note that holds no `w:footnoteRef` or `w:endnoteRef`
    prints no number (au, csa).
  - **An automatic space** goes from between two items of one list on each side
    alone: under a plain item too (at 4).
  - **Line numbers** (pgb): 9 pt from the text in a section of several columns,
    18 in one; and a section that counts on (`w:restart="continuous"`) goes on
    from the page before, where the count began again at a new page.
- **Skills:** none. No skill speaks of these places.
- **Checks:**
  - 13 cases more in `tests/wrap-top-and-bottom.test.ts`,
    `tests/footnote-band.test.ts`, `tests/auto-spacing.test.ts` and
    `tests/line-numbers.test.ts`.
  - Word's PDFs, word by word: tab, tac, tad, as, at, sqg (modes 14 and 15) and
    pgb have nothing off, two 22 of 22 cases.
  - Copies `convert('docx')` makes of our probes flt, lst and pgb open in Word
    and print as their sources do, all 950 words of them.
  - Corpus (1156 Word documents): 3 change under 'word' and 'ream', none under
    `'libreoffice'`. bug59058.docx is 52 pages under 'word', as in LibreOffice,
    and was 53, and tdf104354_firstParaInSection.docx has its two notes 14 pt
    closer, both by the space between notes; shape-theme-preservation.docx has a
    line under a drawing that stood over it.
- **Open:**
  - A drawing as tall as the page: Word keeps the line on the page, over it (tae
    17). One far below the page (tae 18) is held on the paper in mode 14, its
    foot on the edge: see the entry above.

### Charts in a written workbook, held by their cells — 2026-12-22, reamkit 1.38.0 (v1 after the hidden objects)

- **Change:** a written `.xlsx` holds a chart by the cells it was held by:
  `xdr:twoCellAnchor` with its offsets and `editAs`, `xdr:oneCellAnchor`, or
  `xdr:absoluteAnchor` where the file itself set it in points. Every one was written
  as an absolute anchor. `SheetChartRef.anchor` carries it, from an `.xls` too. A
  chart known by its place alone, a group's member or one a caller made, is held by
  the cells under it, counted in the columns and rows the sheet is written with.
- **Seen in Excel for Mac:** our probe x9y, written and opened there, had its charts a
  quarter too narrow and off their cells. A sheet that states no column width has
  wider columns there than the 64 pixels they are taken for here, and points do not
  follow them. The new copy has not been opened yet.
- **Found on the way:** §18.3.1.81 `sheetFormatPr` was not written at all, so every
  column and row without a size of its own went back to 64 pixels by 15 pt. Its
  widths, its height and `customHeight` are kept now.
- **Counted:** in 45 corpus workbooks all 46 chart anchors come back as they were. Of
  106 workbooks printed by us from the file and from its copy, 25 copies change, and
  17 of those have every word where the original has it, which had none to two thirds;
  none is further off. 10 copies still have another number of pages, for 14.
- **Not written, and not reported either:** pictures, shapes, comments, hyperlinks,
  headers and footers, printed headings, and the formats of whole columns and rows:
  43 of 93 `.xlsx` lose one of them with an empty list of losses. `scope.md` says so.
- **Skills:** none speaks of a workbook's anchors.
- **Checks:** `tests/sheet-chart-anchor.test.ts`, 5 cases: 4 fail without the change.

### Hidden objects, and lines on a sheet — 2026-12-22, reamkit 1.38.0 (v1 after the radar charts)

- **Change:** an object its author hid is left out, a group with all it holds, in
  all six Office formats: §20.1.2.2.8 `cNvPr@hidden` of a shape, a picture, a frame,
  a connector or a group, on a slide, its layout and its master too; §20.4.2.5
  `wp:docPr@hidden` of a whole drawing; VML's `visibility:hidden` (§14.1.2.19), a
  sheet's control among them; and `fHidden` of a `.doc`, an `.xls` and a `.ppt`
  ([MS-ODRAW] Group Shape Boolean Properties), where `fUsefHidden` states it. Only a
  sheet's own shapes and pictures were asked before.
- **An `.xls` cell note** is a hidden text box, and was printed over the cells:
  15228.xls, pages 26, 31, 34 and 36. Its words still count among the sheet's texts,
  or the box after it would have them.
- **A break before a page's first words** (§17.3.3.1) leaves the page it ends, with
  nothing else on it. The page was dropped, but for a drawing on it: tdf130814.docx
  has a break after two hidden boxes and lost its first page with them.
  fdo78907.docx and tdf123636_newlinePageBreak.docx have two pages now, as
  LibreOffice has; Word's own `w:lastRenderedPageBreak` in tdf130814.docx stands
  after its break. `w:pageBreakBefore` still makes no page at the head.
- **Lines and arrows on a sheet** (§20.5.2.13 `xdr:cxnSp`), alone or in a group, were
  not read. They are shapes without text: often of no height or no width, which an
  anchor and a group allow now. A shape's own `a:ln` goes over the line its style
  names a part at a time, since an arrow states its head there and no colour.
- **Elbow and curved connectors** (§20.1.10.55 `bentConnector4`, `5` and
  `curvedConnector2` to `5`) were drawn as rectangles, in every format. They take the
  standard's paths, and one that goes round a shape leaves its box, where the
  upright was held inside.
- **Counted**, hidden: 3 documents by `docPr` and 5 by VML; 8 decks; 1 workbook with a
  group, and 5 notes in one `.xls`; no `.doc` or `.ppt`. Of the 506 files compared 17
  change by all of this: the ones named; hidden_group_shape.pptx, tdf147586.pptx,
  tdf169496_hidden_graphic.pptx, tdf110440.xlsx, fdo79591.docx and tdf119201.docx,
  which lose what is hidden; fdo77727.docx in its bytes alone; tdf114848, tdf149124,
  tdf89449, cooper\_ and 5864.pptx, whose connectors were boxes or stopped at their
  box's edge; and ConditionalFormattingSamples.xlsx, whose buttons' outlines are the
  2 pt of their style, as LibreOffice has them, for 0.75. No corpus sheet has a
  connector: the tests and one workbook of our own are all there is.
- **Since** (22.12, our probe hid1): Word prints a hidden picture that stands in the
  line, and so do we; see the entry on words under a later drawing.
- **Not measured:** no Office program has been asked. A hidden drawing gives up the
  room it takes in the text (the corpus' take none); a member that says it is shown
  is hidden with its group; a sheet's lines have not been seen in Excel. An adjust of
  a VML connector is not read. A document converted to `.docx` does not keep what
  was hidden.
- **SmartArt in a group:** no `.docx` or `.xlsx` of the corpus has one, and there it is
  still not read. The three decks that have one draw it: customGeo.pptx slide 14,
  tdf148921.pptx, and 60810.pptx slide 22, which is itself hidden and was looked at
  in a copy that shows it. LibreOffice scales tdf148921.pptx's by its group twice:
  the diagram's own drawing is already in the size it has on the slide.
- **Skills:** none speaks of shapes. `scope.md` does, and names these now.
- **Checks:** `tests/hidden-shapes.test.ts`, `tests/sheet-connector.test.ts`, and new
  cases in `page-break-paragraph` and `preset-geometry`: 20 fail without the change.

### Radar charts — 2026-12-22, reamkit 1.38.0 (v1 after the grouped charts)

- **Change:** a radar chart (§21.2.2.153 `c:radarChart`) was an empty box. It is
  read in all three formats, and from an `.xls` (`Radar`, `RadarArea`), drawn and
  written back: each series a line round the spokes, marked where
  §21.2.2.154 `c:radarStyle` says `marker`, or the area inside it for `filled`.
- **Measured** in Excel for Mac's prints of our probes x9l, x9m and x9n, four
  categories in 10 pt: the first category at the top and the rest clockwise; the
  gridlines rings from spoke to spoke; every spoke ruled as the value axis is, over
  the areas and under the lines, and no tick marks on any, though the probe asks for
  them; the values up the first spoke, 10.5 pt to its left; the names 3.6 pt over and
  under a spoke's end and 2.75 pt beside it, the farthest 5.3 pt from the chart's
  edge. Ours stand within 0.3 pt of that, and the middle 1.5 pt to the right of
  Excel's, by the width we give a legend.
- **A deliberate difference:** those prints have no markers on the radar's points,
  though its legend has them. The line charts beside it lost theirs in the same way,
  so it is taken for a fault of the print, and the markers are drawn.
- **Counted:** 2 of the corpus' 82 files with a chart have a radar: chartex.docx (five
  dates) and radar-chart.pptx (four quarters). No `.xls` has one: the two records are
  tested on our probes and our own tests alone.
- **Not measured:** more categories than four, where a name begins at its spoke's end
  as LibreOffice has it; other sizes, the shares above being taken as shares of the
  size; where a point's data label stands (away from the middle here); a name that
  has no room, which wraps at its spaces here; categories in reverse, which run
  anticlockwise here; whether a point without a value cuts an area to the middle.
  Word and PowerPoint are taken to draw as Excel does. LibreOffice sets the values to
  the right of the spoke and marks the axes.
- **Skills:** none lists the kinds of chart. `scope.md` does, and names it now.
- **Checks:** `tests/chart-radar.test.ts`, 11 cases, and one in
  `tests/xls-chart-format.test.ts`; none can pass without it.

### A chart among the shapes of a group — 2026-12-22, reamkit 1.38.0 (v1 after the theme overrides)

- **Change:** a group holds graphic frames beside its shapes (§20.5.2.17), and a
  chart stands in one. In a `.docx` (`wpg:graphicFrame`, and a canvas's) and an
  `.xlsx` (`xdr:graphicFrame`) it was passed over; in a `.pptx` it was read
  already. It is a member at its place in the group now, and a `.docx` is written
  with it as one. A sheet's group gives its pictures too, and what it holds is
  painted in the order it is written, charts, pictures and shapes alike.
- **In a text box:** a chart, a drawing or a table that stands for a line there is
  as tall as itself. The line was 1.2 times as tall, and by the paragraph's
  spacing more, with the chart at its foot: over a fifth of its height too low.
- **A canvas of shapes** (§20.3 `lc:lockedCanvas`) is brought from the space it was
  copied with to the size of its frame once, at every depth. The space's corner
  was taken off twice, and the members of a group in it kept their old size.
- **Counted:** one document has a chart in a group, twice over
  (tdf124398_groupshapeChart.docx, tdf124398.docx); no deck or workbook has. Of 1156
  Word documents 20 have a table, a chart or a drawing in a text box and 10 a
  canvas; 10 of them change. chart-size.docx and fdo78474.docx have their charts in
  their boxes, and the five canvases stand where LibreOffice sets them:
  fdo78658.docx's in its frame, and tdf143476_lockedCanvas_image_line.docx's
  picture and line on the page, which was blank.
- **Not measured:** LibreOffice draws no chart for tdf124398_groupshapeChart.docx,
  and Word has not been asked, so its chart stands where the file's offsets put it
  and nothing more is known. A chart or a picture in a sheet's group has no file:
  the tests are all there is. A picture turned in a sheet's group is turned in its
  own `a:xfrm`, as the standard has it, not swapped as an anchor's is.
- **Not read:** a SmartArt diagram in a group of a `.docx` or an `.xlsx`; a group
  that says it is hidden; a connector (`xdr:cxnSp`) on a sheet, grouped or not.
- **Skills:** none speaks of groups. `scope.md` does, and says so now.
- **Checks:** `tests/chart-in-group.test.ts`, 10 cases, 8 of which fail without it;
  the deck's and the hidden chart's hold already.

### A chart in the theme it brought along — 2026-12-22, reamkit 1.38.0 (v1 after the data labels)

- **Change:** a chart pasted with its source formatting keeps the theme it was
  made in in a part of its own (§20.1.6.12 `a:themeOverride`), and what its text
  and background colours stand for in `c:clrMapOvr`. Neither was read, and the
  chart took the colours, the faces and the line widths of the file it stands in.
  Each of the three schemes an override states is the chart's now, in a `.docx`,
  a `.pptx` and an `.xlsx`, whose readers read a chart through one function; one it
  does not state is the file's.
- **Counted:** 3 of the 82 files with a chart have such a part. tdf149985.pptx's
  columns are the greens of its source and 5864.pptx's fourth chart is in the
  Office 2007 accents and Calibri; StructuredRefs-lots-with-lookups.xlsx's repeats
  its workbook's colours. chart_pt_color_bg1.pptx has a map alone: its slice,
  black by the slide's turned map, is grey, as in LibreOffice.
- **Inferred:** an override without `c:clrMapOvr` beside it is read by the
  standard's plain map; the automatic greys of an `.xlsx` chart still go by the
  workbook's theme version. Office always writes the map, so neither has a file.
- **Not read:** the theme override of a slide or a layout. 60810.pptx's 18th slide
  has the corpus' one, which repeats its deck's colours. A written chart has its
  colours and faces resolved, and no override.
- **Skills:** none speaks of a chart's theme. `scope.md` does, and says so now.
- **Checks:** `tests/chart-theme.test.ts`, whose 5 cases all fail without it.

### Data labels as their author has them — 2026-12-22, reamkit 1.38.0 (v1 after the placed titles and legends)

- **Change:** outside a pie, a data label was its point's value and nothing else,
  over every series or none, in the text of the first series' labels, close over
  its bar or its point; a scatter, an area and a line drawn over bars had none.
  One path now sets every chart's labels, a pie's words among them:
  - **What it says:** series, category, value and share as its switches ask,
    joined by its separator; the words its author typed, its fields filled in
    (`a:fld` VALUE, CATEGORYNAME, SERIESNAME, PERCENTAGE, XVALUE, YVALUE) or read
    from the cells the series names for them (CELLRANGE, `c15:datalabelsRange`);
    nothing, where it was deleted. Each series' switches are its own, and so are
    a single point's (`c:dLbl`), which is how one point of a line is named.
  - **Where it stands:** `c:dLblPos`, and its `c:manualLayout` from there, with
    the line `c15:showLeaderLines` and `c15:leaderLines` ask for.
  - **Its text:** its series' `c:txPr` and its own.
  - All of it is written back. A field is written as the words it prints, and
    loses its link. A typed label whose switches are all off is written with its
    value on: with none it might not be drawn, which has not been tried.
- **From Excel,** its prints of our probes x9v and x9w, labels in 10 pt: the text
  begins 9.6 pt to the right of a line's or a scatter's point, its baseline
  3.87 pt under it; a line's box ends 4.3 pt over a column and begins as far under
  one below zero; in a stack and on an area it is centred, over the category and
  halfway up.
- **Counted:** 6 of the 82 files with a chart look different: tdf114821.pptx
  ("90.0", "70B" and two moved labels), tdf149985.pptx (growth over three years,
  which was missing), tdf134553.xlsx (names beside values, three moved and tied
  back), 5864.pptx (two moved), and with it two more whose labels stand higher
  over their columns, 4.8 pt in 10 pt.
- **Not measured,** Excel, Word and PowerPoint not being free: other sizes than
  10 pt, the other sides of a point, the inside of a bar's end and its base, a
  lying bar's end (3 pt, as in 3-D), how far a label must be moved before its line
  is drawn, a label wider than its room (Ream does not wrap one outside a pie).
- **Not read:** CELLREF fields' cells (their cached words are printed), a legend
  key in a label, a label's own fill and outline, runs of several styles in one
  label (the first run's is taken), an `.xls` chart's data labels.
- **Schema:** the written charts are valid but for `c15:leaderLines` beside
  `c15:showLeaderLines` in one `c:ext`: the standard's schema has room for one
  element there, and Office writes two (tdf114821.pptx, tdf134553.xlsx). Not opened
  in Excel.
- **Skills:** none speaks of a chart's labels. `scope.md` does, and says so now.
- **Checks:** `tests/chart-labels.test.ts`, whose 15 cases all fail without it.

### Titles and legends where their author put them — 2026-12-22, reamkit 1.38.0 (v1 after the automatic spacing)

- **Change:** the `c:manualLayout` of a chart's title, its axes' titles and its
  legend was not read, and each stood at its default place. They stand where it
  says now, edge or offset, a legend in the box it states, and an axis title is
  level or turned as its `a:bodyPr` has it. An `.xls` says the same in Pos, Text
  and Legend, and in CrtLayout12, which goes before them where its checksum holds.
  All of it is written back.
- **Counted:** 3 legends (chart-dupe.docx, 5864.pptx twice), the titles of 5
  files, and 12843-1.xls, whose 17 charts have both value axes' titles level over
  the axes' upper ends. Those 7 of the 82 files with a chart change, no other.
  tdf124398_groupshapeChart.docx states one too, but its chart, in a group of
  shapes, is not drawn at all.
- **From Excel:** a title's box is 1.35 pt wider than its text on each side
  (45544.xlsx writes two centred titles out as edges). The checksum of a
  CrtLayout12 is worked out from what Excel for Mac saved of our probe x9l: the
  Pos' numbers, and three flags, exclusive-or'd.
- **Not measured,** Excel and Word not being free: how a legend fills a box
  larger than its entries (evenly spread, as many columns as fit across, as
  LibreOffice has them); that a title's box is as much higher than its text as
  it is wider; that what would run out of the chart is held inside it; one mode
  of edge and one of factor in a layout, taken as two offsets.
- **Not read:** the `vert` of a title. (`c:overlay`, a legend's own frame, an `.xls`
  chart's plot area and its data table were not either; they are now, see their entries.)
- **Skills:** none speaks of a chart's layout. `scope.md` does, and says so now.
- **Checks:** `tests/chart-placement.test.ts` and four cases of
  `tests/xls-chart-format.test.ts`, 13 of whose cases fail without it; the
  written charts of the 82 files valid against the schema, not opened in Excel.

### Automatic spacing a style asks for — 2026-12-22, reamkit 1.38.0 (v1 after the drawings wrapped top and bottom)

- **Change:** `w:beforeAutospacing` and `w:afterAutospacing` stated by a style,
  the defaults, a table style or a list level are 14 pt, as those stated by the
  paragraph are. They were read as 0, so every paragraph in Word's own "Normal
  (Web)" stood against the next.
  - The flag and the length beside it are inherited apart (§17.3.1.33): a length
    stated over an inherited flag is ignored, and "0" turns the flag off and
    leaves the paragraph's length, or its style's. A `.docx` Ream writes states
    both.
  - Between two items of one list none stands, nor over a table cell's first
    paragraph, nor under its last unless that is a list's item. Before, a list
    and a cell that asked for it on the paragraph kept it there.
- **Measured in Word** (22.12, our probes as and at, 22 cases in modes 14 and 15):
  all as here but one, corrected in "Drawings, notes, lists and line numbers as
  Word prints them". Two cases go by the standard's words and not by LibreOffice, which
  leaves nothing in either: a length on the paragraph over its style's flag (as
  5), and the style's own length where a paragraph turns the flag off (at 13).
- **Not changed:** two footnotes, each automatic, stood 28 pt apart where
  LibreOffice has 14, the larger of the two (tdf104354_firstParaInSection.docx
  took a second page): done since, see "LibreOffice's line over the notes".
  fdo74357.docx has nothing in LibreOffice between such a paragraph and the
  table after it, 14 pt here; our probe of the same has 14 in both.
- **Skills:** none.
- **Checks:**
  - `tests/auto-spacing.test.ts`, 3 cases more, each failing before.
  - The 98 corpus documents that state either flag: 22 change. Against
    LibreOffice, by the place of every word: 11 closer, 8 as far as before, one
    of them 1 page as there where it was 3 (fdo76316), drawing.docx 20 pages as
    there where it was 18, and the two above further off.

### Stock charts — 2026-12-22, reamkit 1.38.0 (v1 after the value axis' step)

- **Change:** `c:stockChart` was a kind of chart Ream did not know, and a reader
  saw an empty box without so much as its title. It is a line chart whose series
  have no lines, and is drawn as one, with what its series draw together:
  `c:hiLowLines`, `c:upDownBars` and `c:dropLines`, which a line chart may have
  too. An `.xls` says the same by CrtLine (ids 0 and 1) and DropBar. All are
  written back, a stock chart as one where it has three series or four.
- **Counted:** one file of the corpus has any of them, chartex.docx, a chart of
  high, low and close on an axis of dates with its lines stated; it is the one
  file that changes. No `.xls` here has either record.
- **Not measured,** Excel and Word not being free (probe stk1, 20 charts, passes
  its checks and waits): where nothing is stated, the lines black and as wide as
  the theme's first, an up bar F9F9F9 and a down one 3F3F3F (LibreOffice's
  reading of the standard's chart style 2, whatever style the chart names); a
  bar where opening and close are equal, drawn as an up one of no height; none
  where either is missing; lines under filled bars; a drop line from below the
  axis as well as from above.
- **Not read:** an area chart's drop lines, a stacked bar chart's series lines.
- **Skills:** none names the kinds of chart. `scope.md` does, and says so now.
- **Checks:** `tests/chart-stock.test.ts` and a case of
  `tests/xls-chart-format.test.ts`, which fail without it; written charts of the
  82 files and of stk1 valid against the schema, not opened in Excel.

### The step of a value axis goes by its labels — 2026-12-22, reamkit 1.38.0 (v1 after the tick marks)

- **Change:** how finely an automatic value axis is cut went by the chart's own
  height or width, and by labels of 9 pt whatever their size. It now goes by the
  axis' length and its labels' size, on a scatter's axes and a second one too.
- **Measured** in Excel for Mac (our probe workbooks x9f to x9z): never over ten
  intervals; an upright one takes 1.1 lines of its labels, as Excel takes 1.345
  of their size and refuses 1.333. Every upright axis of the `.xlsx` ones has
  Excel's ends and step now, but for chart 12 of x9l and chart 15 of x9y: their
  legends lie over and under the plot, where Excel keeps more room than Ream.
  The `.xls` ones differ where their labels are not 9 pt, a size Ream does not
  read yet.
- **Not measured closer:** a lying axis takes between 3 and 3.6 of its labels'
  size, whatever they say; 3.3 is drawn. No probe's lying axis has long labels.
- **Skills:** none says how a chart's axis is laid out. No change.
- **Checks:** three cases of `tests/chart-geometry.test.ts`, which fail without
  it. Corpus' 82 files with a chart: bar-chart.pptx, scatter-chart.pptx and
  StructuredRefs-lots-with-lookups.xlsx, each cut half as finely.

### Tick marks and minor gridlines — 2026-12-22, reamkit 1.38.0 (v1 after the date axes)

- **Change:** `c:majorTickMark`, `c:minorTickMark`, `c:minorUnit`,
  `c:minorGridlines` and `c:tickMarkSkip`, and an `.xls`'s Tick, CatSerRange,
  ValueRange and AxisLine, are read, drawn and written back. None was read, and
  every axis was a bare line. With them:
  - `c:tickLblPos` of a value axis, and of both of a scatter's, is kept;
  - a scatter's axes cross at zero or where the file states, as its marks stand
    on them there; they stood at the plot's edges;
  - an axis' own line goes by its role, not by where it lies: a chart of lying
    bars ruled its categories in the value axis' line and the other way about.
- **Measured** in Excel for Mac (our probes x9s, x9t, x9u and x9i, 325 x 195 pt
  a chart, each `.xls` beside its `.xlsx`):
  - a major mark is 0.3175 of the labels' size long (6 to 24 pt), a minor one
    three quarters of that; `out` is the labels' side;
  - both are in the axis' own colour, width and dash, and gone with its line;
  - they stand on the axis where it crosses, wherever its labels are;
  - an axis that names no marks has both, across it, the schema's default, but in a file of Office 2007;
  - a minor unit left automatic is a fifth of the major one; between categories,
    and between months where each is named, the minor mark is halfway.
    `c:tickMarkSkip` counts categories;
  - marks are never thinned: 700 categories have 701 (47813.xlsx's strip);
  - automatic minor gridlines are BCBCBC, or B7B7B7 with a theme of Office 2010
    or older, and none lies under a major one.
  Of the 36 charts of x9s, x9t and x9u, all but three have every one of Excel's
  marks within 0.6 pt: two are in 3-D, and one's plot, over names turned to 45°,
  is 3.4 pt wider than Excel's.
- **Not measured:**
  - Word and PowerPoint, which are taken to do as Excel does;
  - an axis in dates that names one unit in several: minor marks at each unit;
  - a value axis' labels at `low` and `high`; the marks of categories on several
    levels; the end of the plot where `c:tickMarkSkip` does not divide the
    categories, which is marked here.
- **Skills:** none says how a chart's axis is drawn. No change.
- **Checks:**
  - `tests/chart-tick-marks.test.ts`, 19 cases, all of which fail on 9e64fd0,
    and one of `tests/xls-chart-format.test.ts`. Seven cases of
    `tests/chart.test.ts` now state that their axes have no marks.
  - The corpus' 82 files with a chart, written and validated against the ISO
    29500-4 schema: 123 parts, all valid. None opened in Excel.
  - Corpus (some 380 files): 26 look different, all by their marks, most of
    them written by programs that leave the elements out. 64450.xlsx states its
    minor gridlines in a colour of no opacity: a chart's line in one is none.
- **Open:** a scatter's reversed axes are not modelled; a secondary axis'
  `c:tickLblPos` is not read; the front plane of a 3-D chart, and so its marks,
  stands up to 8 pt from Excel's.

### Date axes, and categories that stand on the ticks — 2026-12-22, reamkit 1.38.0 (v1 after the sections in the next column)

- **Change:** a chart's dates stood one slot apart, however far apart they
  were, and `c:crossBetween` `midCat` moved nothing. An axis in dates
  (§21.2.2.39 `c:dateAx`, an `.xls`'s AxcExt, [MS-XLS] 2.4.9) is now laid out
  by its base unit (§21.2.2.18), one slot for each day, month or year from the
  first to the last, and named as far apart as `c:majorUnit` and
  `c:majorTimeUnit` say. Ream writes it back as a `c:dateAx`.
- **Measured** in Excel for Mac (our probe x9u): under `midCat` category c of n
  stands at c / max(1, n - 1) of the axis, columns too, whose outer halves are
  cut off at the plot's edges.
- **Not measured.** Word and Excel were not free, and our probe dat1 (52
  charts) has not been opened in either. Until it has, these are ours, from the
  standard's text and what files state:
  - the base unit where the file states none: the largest that keeps every
    date in a unit of its own. It gives tdf165503.xlsx's months and
    tdf82824.docx's days, which Office wrote; x9u does not settle it;
  - how far apart the names stand, and how they are turned, where the file
    states no step; which day a month or a year is named by (its first);
  - a `c:catAx` with `c:auto` 1 over cells in a date format is an axis in
    dates; `c:auto` 0 on a `c:catAx`, or none, is text;
  - points in one unit share its slot, and a line joins points by date;
  - a value that has no date makes the axis text (tdf165503.xlsx, unchanged);
  - a column is never thinner than 0.5pt;
  - an `.xls`'s date axis (no corpus file has one), gridlines at the named
    dates, and `midCat` for bars that lie.
- **Skills:** none says how a chart's axis is laid out. No change.
- **Checks:**
  - `tests/chart-date-axis.test.ts`, 25 cases, of a module the old code lacks.
    `tests/xls-chart-format.test.ts` and `tests/chart.test.ts`: one each fails
    on 710fd77.
  - Every chart of the corpus' 82 files and of dat1, written and validated
    against the ISO 29500-4 schema: 227 parts, 95 with a `c:dateAx`, all valid.
    None opened in Excel.
  - Corpus (some 380 files, 143 of them charts and workbooks): four look different,
    all by `midCat`: tdf82824.docx, StructuredRefs-lots-with-lookups.xlsx,
    WithTwoCharts.xlsx and WithThreeCharts.xlsx. No page shows a date axis with
    uneven dates; that is seen in dat1 alone.
- **Open:** a stock chart was not drawn then (it is since, see its entry);
  minor time units are read by nothing and not written.

### A chart whose one category cell is empty draws all its points — 2026-12-22

- **Decision:** deliberately unlike Excel. Where a chart's categories are one
  empty cell, Ream draws every value the file holds. chart4 of clone_sheet.xlsx
  is one: a line of 17 values. Excel for Mac draws one slot with the first
  value, and piles the labels of the rest in the plot's corner: our probe x9aa,
  chart 2, four columns over one empty cell. Hiding 16 values the file holds
  would be worse for a reader than differing from Excel, so this is not a bug
  to fix.
- **Evidence:** the same probe's chart 1 (four empty cells) and chart 3 (one
  cell, "one") show all four columns in Excel, as in Ream. chart4's own shape,
  a line with an empty cached category, has not been opened in Excel.
- **Checks:** `tests/chart-cells.test.ts`, "draws every value over one empty
  category".

### Sections in the next column, and a `.doc`'s columns — 2026-12-22, reamkit 1.38.0 (v1 after the hidden text)

- **Change:**
  - **The section type `nextColumn`** (§17.6.22; a `.doc`'s `sprmSBkc` 1) is
    held, written back and laid out. It was read as `nextPage`, and written as
    that. After a section of as many columns, two or more, on the same paper it
    begins in the next column, in every mode, and on a new page after the last
    one; where the number of columns or the paper differs, on a new page. The
    page stays the section's before: its margins, header and footer, columns
    and their rule, borders and numerals.
  - **Under `'libreoffice'`** such a section up to mode 14 is a page of its own
    in one column, on the page style before it (margins, header, numbers, no
    rule), and the columns before it are evened: our probe csx14. So
    n652364.docx loses the rule LibreOffice does not draw.
  - **A `.doc`'s section columns** are read (`sprmSCcolumns` and its kin, uneven
    ones and the rule too); each such section stood in one column.
  - **A `.doc`'s note separators** are read from their header stories, each a
    paragraph of its own style. Word's own `.doc` of our probe fn2 has its first
    endnote 24.9 pt under the text, where the built-in separator took 12.5.
  - **`fFtnLayoutLikeWW8`** of a `.doc`'s Copts is read as the `.docx` element.
  - **Fixed:** the columns of a section on a new page all begin at its own top
    margin. Past the first, they began at that of the section before, and so
    did the rule between them. 1.38.0 has the fault.
- **Measured in Word for Mac** (22.12, our probes csx, ncg, ncp, ncq and ncr,
  modes 14 and 15): csx 25 of 25 cases in mode 15 and all of mode 14's, ncg 14
  of 14 in both. The first rule here, a page break always in Word 2013 and
  later, was LibreOffice's (`PropertyMap.cxx`, `CloseSectionGroup`) and wrong:
  Word breaks the column in every mode. A page break that ends the section
  before is dropped in mode 14, and there the section still takes the next
  column. The Copts bit is by [MS-DOC] alone: the two files here that state it
  show no effect.
- **Skills:** none. No skill says where a section starts or how a `.doc` keeps
  its columns.
- **Checks:**
  - `tests/continuous-sections.test.ts`, 6 cases more; `tests/doc-reader.test.ts`,
    2; `tests/doc-word-files.test.ts`, 2; and the round trip in
    `tests/section.test.ts` over three types.
  - Six `.doc` copies of the section probes, saved by Word, 114 cases: 4
    differ, where 24 did. Two are `beneathText`, two are under "Open" below.
  - LibreOffice, csx14 and csx15, 50 cases: 47 as its own.
  - Corpus (1156 Word documents): n652364.docx alone
    changes in each profile. Under `'libreoffice'` its two pages are
    LibreOffice's; under `'word'` and `'ream'` its two sections share one
    page, 2 to 1, as our probes of the same shape are in Word.
- **Open:**
  - Such a section's later pages have its own columns, as wide as it states
    them, at the margins of the section before in Word (ncq 0–3 and 9, ncr
    0–3); Ream keeps that section's columns. Its line numbers begin on its
    second page there, at 0 (ncq 7).
  - Under `'libreoffice'` a footnote of a section evened before a `nextColumn`
    one stands under its column, not across the page (csx14 c15), and a table
    row is not split between the even columns (csx14 c19).

### What a converted `.docx` keeps of its paragraphs and runs — 2026-12-22, reamkit 1.38.0 (v1 after the next column)

- **Change:** `convert('docx')` writes what the model held and the writer left
  out. Every corpus `.docx` was read, written and read again, and each property
  of each paragraph, run and list level compared.
  - **`w:contextualSpacing`** (56 documents). It goes by whether the paragraph
    beside it is in the same style, so a document with such a paragraph names
    its paragraphs' styles: bare ones, an id and a name, the formatting still on
    the paragraphs. Without the names the last item of a list lost its space
    from the text under it. A document with none names no style, as before.
  - **`w:bCs`, `w:iCs`, `w:szCs`** (217 documents). They were written as copies
    of the Latin bold, slant and size. A document of no Word origin has one of
    each, and both are still written from it.
  - **`w:snapToGrid`** with the section's `w:docGrid` (19 documents), **`w:textDirection`** of a
    paragraph, **`w:hint="cs"`**, and a line spacing below zero.
  - **`w:ptab`:** a tab to the middle or the far edge of the column was written
    as a stop at 0. In a header or a footer the stops are stated beside it,
    because LibreOffice takes the element for a plain tab. The headers of Excel
    and PDF files converted to Word gain the same way.
  - **A list level's** (82 documents) tab stops, complex-script forms, capitals, spacing,
    kerning, East Asian face, hint, automatic colour and language; and its
    `w:jc` stands after its `w:ind`, the schema's order.
  - **`w:sym`** by font and code, **a form checkbox** as its field, and **a page
    number whose field holds no result**, which was dropped.
  - **The defaults** (§17.7.5): their languages are stated (154 documents). A half the source
    leaves to Word's template is left out of the copy too, with the spacing a
    paragraph does state written on it (66 documents). A source that has
    `w:rPrDefault` and no size in it gets an empty one: with none, Word sets
    12pt, not 10 (39 documents; our probe dn).
- **Read and not written then:** the next entry writes them, or reports them as
  losses. The `.doc` reader's `sprmPFContextualSpacing` is read there too.
- **Skills:** none. No skill lists what a `.docx` copy keeps.
- **Checks:**
  - `tests/docx-writer.test.ts`, 8 cases more; `tests/contextual-spacing.test.ts`,
    1. Each fails on the writer before.
  - 1113 corpus `.docx` laid out under `'word'` beside their copies: 122 copies
    differ from their originals, where 222 did; no copy is further off.
    tdf131203.docx keeps its three pages, and the one still of another length is
    tdf104061_tableSectionColumns.docx (2 to 5, `w:gridBefore`).
  - LibreOffice, the 222 documents whose copy was off, original beside copy: 140
    copies differ, where 180 did; 7 in pages, where 10 did. One is further off,
    math-rad.docx by 1 pt: LibreOffice sets a formula's line by the font and
    size of its paragraph's style, and the copy's Normal had none (fixed in the
    next entry).
  - All 1113 copies are well formed, with every `w:pPr`, `w:rPr`, `w:tcPr`,
    `w:tblPr` and `w:sectPr` in the schema's order.
  - Not opened in Word: Word takes no file until its alert is cleared.

### The rest of a converted `.docx`, and its losses — 2026-12-22, reamkit 1.38.0 (v1 after a chart's marked axes)

- **Change:** `convert('docx')` writes the rest of what the readers keep, and
  reports what it cannot. `loss.ts` promises that nothing is dropped silently;
  a dozen things were.
  - **Tables:** a floating table's place (40 documents, `w:tblpPr`),
    `w:gridBefore` (5), strokes from corner to corner, and an indent of 0 where the table or a style it names states it, but not where
    only the default table style does. A table with no row is not written.
  - **Sections:** page borders (17), line numbers (6), the gutter (4), the rule
    between columns (3). `w:pgMar` has all seven attributes the schema requires:
    a gutter of none is `0`, a header or footer with no place stated stands at
    720, where the layout puts it.
  - **The document:** its background (16), picture bullets (4), the defaults'
    faces and size, Normal's own, the font table, the theme part where the source
    has one, and `docProps/core.xml` (title, subject, author, keywords, dates).
  - **Runs:** the colour of an underline that is not drawn, ligatures, a text's
    outline (`w14:textOutline`), an equation's own size.
  - **Drawings:** each keeps its anchor or its place in the line, its share of
    the page, picture or gradient fill, shadow, line ends, WordArt curve and
    linked text boxes; charts float.
- **Losses.** What Word has nothing for, or the writer cannot write, is
  `'degraded'` or `'dropped'` with a line saying so: a data bar, a conditional
  icon, a sparkline, letters stacked in a cell, a picture fill repeated at a
  stated size, an embedded font named and not embedded, a picture whose bytes
  are missing. What changes nothing to be seen is listed in `scope.md` alone:
  the names of a table's style and of its look. **For the changelog:** under
  `strict` 14 corpus documents now throw that did not: tcPr-vert-roundtrip.pptx;
  Sparklines, cond_format_theme_color2, cond_format_theme_color3,
  condformat_theme_color, databar, tdf105272, tdf162948,
  ConditionalFormattingSamples, NewStyleConditionalFormattings and
  simple-monthly-budget `.xlsx`; saut_page.docx;
  23884_defense_FINAL_OOimport_edit.ppt and 37625.ppt. tdf115557.docx no longer
  does.
- **The empty theme face** (105 documents with `w:eastAsiaTheme` naming a font
  the theme leaves empty) needs nothing: none has East Asian text in such a run.
- **The readers, found by reading the copies back:**
  - Line numbers: `w:start` is how many lines are passed over before the first
    number (MS-OI29500 2.1.215), so the first line is `start + 1`; a `w:countBy`
    of 0, or none, numbers nothing; and a number stands beside each line whose
    number the interval divides, not every so many from the first. Two documents
    change, fdo66543.docx and tdf131594.docx, both to LibreOffice's.
  - A chart in a note or a comment is read; a picture's `a:lum`; the curves
    `a:prstTxWarp` names in Word; which side of a VML shape its text wraps
    (n592908-frame.docx 105 pt off, now 1.3; n757890.docx 173, now 5.7);
    `w:tblpYSpec`; a drawing in a line keeps its paragraph's space.
  - A `.doc`'s contextual spacing (`sprmPFContextualSpacing`) and automatic
    spacing (`sprmPFDyaBeforeAuto`, `sprmPFDyaAfterAuto`), with its paragraphs'
    styles by name, which the first goes by. LibreOffice's own `.doc`, eight
    cases, and the 33 gaps of two files of automatic spacing: Ream stands each
    where it does. No corpus `.doc` states any of the three.
- **LibreOffice takes some sizes from the paragraph's style**, which a copy
  does not name: a formula's line, a note's number, the paragraph after a style
  separator. Stating the source's Normal on the copy's puts most of them right,
  math-rad.docx among them; a note's own style still has none (fdo77725,
  fdo68787, fdo78886 and tdf123262, 0.5 to 2 pt further off than before).
- **Known:** tdf104061_tableSectionColumns.docx has three tables one right after
  another, and LibreOffice sets the copy's first in 12 pt where it states 10,
  though not once the other two are cut off: 3 pages where the original has 2.
  (Both are put right in "Copies nearer their originals in LibreOffice", above.)
- **Found and left:** `w:br w:clear` (§17.3.3.1), a break that goes on below what
  the text stands beside, is neither read nor written (FDO76248.docx,
  clearing-break.docx, drawing.docx: in LibreOffice the text after
  FDO76248's floating table stands under the original's and beside the copy's);
  a `.doc`'s line numbers (`sprmSNLnnMod`), `w:doNotUseHTMLParagraphAutoSpacing`
  (read since, see "Fixed paragraph spacing in place of HTML's") and `w14:textOutline` are not read.
- **Not measured:** Word. Its alert is not cleared, and no copy has been opened
  in it: floating tables, page borders, line numbers at a `w:start`, and
  `w14:textOutline` first.
- **Skills:** none. No skill lists what a `.docx` copy keeps.
- **Checks:**
  - `tests/docx-writer.test.ts`, `line-numbers`, `floats`, `doc-reader`,
    `shape`, `docx-shape-group` and `footnote-band`.
  - 1113 corpus `.docx` laid out under `'word'` beside their copies: 4 differ, none in
    pages (122 before): fdo78658.docx and header-border.docx by under 1 pt, and
    the SmartArt of fdo79822.docx and fdo87488.docx, whose text is not shrunk
    to its shape.
  - LibreOffice, original beside copy, 1108 documents: 288 are more than 0.3 pt
    off, where 380 were.
  - All copies well formed and in the schema's order.

### LibreOffice's line over the notes, and the space after a page break — 2026-12-22, reamkit 1.38.0 (v1 after the entry above)

- **Change, under `'libreoffice'` alone:**
  - The line over the footnotes and over the endnotes is LibreOffice's own,
    whatever separator the document states: a line of the default paragraph
    style's font with none of its spacing, the rule half a point thick, three
    fifths of the way down. The document's separator paragraph was laid out, up
    to 26 pt too tall.
  - Between two footnotes stands the larger of the space after the one and the
    space before the next, stated or automatic, not both; after the last of a
    page none, and the body has that room.
  - A page break a paragraph begins with is that paragraph's own: in
    compatibility mode 14 and earlier it keeps its space before on the new
    page. Word drops it there (measured, `tests/paragraph-spacing-collapse.test.ts`).
- **Settled:** in mode 15 no paragraph keeps its space before after a page break,
  by `w:pageBreakBefore` or `w:br`, alone or joined to the paragraph before by a
  hidden mark: 13 cases, Ream and LibreOffice alike (our probe pbs).
- **Measured in Word since** (our probes two and au): the larger of the two
  spaces between notes, as here, and the last note's own, unlike here.
- **Known:** a page the endnotes fill has LibreOffice's leftover room above its
  line, up to 4.6 pt; and a document with no fonts stated at all is in Carlito
  there, whose line is 0.8 pt taller than Ream's.
- **Skills:** none. `supply-fonts` names the profile, and none of its steps.
- **Checks:** `tests/footnote-band.test.ts`, 4 cases, and
  `tests/paragraph-spacing-collapse.test.ts`, 1. Our probes ensep (24 files:
  separator and Normal spaced five ways, 8 to 24 pt), two (22 cases) and pbs (26
  cases), each against LibreOffice. Of the corpus' 1156 Word documents 29 change
  for it, none further from LibreOffice; tdf104354_firstParaInSection.docx is
  one page, as there, and was two.

### Drawings wrapped top and bottom at their anchor — 2026-12-22, reamkit 1.38.0 (v1 after a `.doc`'s pictures in their lines)

- **Change:** a drawing no text may stand beside (§20.4.2.20
  `wp:wrapTopAndBottom`, VML's `topAndBottom`, a `.doc`'s wrap 1) stands where
  its anchor says. It was a block of the text's flow, at the column's left, its
  offsets and alignment read and unused. Picture, shape and chart alike:
  - The lines above it stay. A line that would touch it, or its stand-off
    above or below, goes under it with its paragraph's space before; a table
    goes under it whole if any of its rows would touch it. Wholly off the
    column it moves nothing.
  - One that reaches up over lines, or a table, already set moves those below
    it and stays (the passes that pin a text frame, `FramePins`).
  - With no room for a line under it at the page's foot, it goes to the next
    page with its paragraph, and so it does where widow control leaves none of
    that paragraph's lines above it. Under lines that stay it stays too, in the
    bottom margin if it reaches so far, and the text goes on overleaf.
  - In compatibility mode 15 a drawing placed from its paragraph or its line
    stays between the page's top and bottom margins, however far its offset
    reaches, and so does one the text wraps around at its sides; one the text
    runs through, or placed from the page or a margin, stands where it says.
  - In a table's cell it is as tall as before in the cell's flow, and as far
    across it as its anchor says. In a header or footer, where it stood at its
    anchor already, the text goes below it.
  - `w:pageBreakBefore` of a cell's first paragraph counts under a drawing
    anchored in that paragraph, which hid it.
- **Measured in Word** (22.12, tab, tac, tad and tae, 56 cases in modes 14 and
  15): LibreOffice's rules are Word's in mode 15 but for the space before at a
  page's top; up to mode 14 four differ. See "Drawings, notes, lists and line
  numbers as Word prints them".
- **Not changed:** LibreOffice leaves a paragraph beside such a drawing where
  its indent starts it past the drawing's right edge (tad 9); here it goes
  below. In mode 15 it moves one placed from the top margin's own box into the
  text area (tae 14), which is not done here. A line pushed under a frame or a side-wrapped drawing may still stand
  in the bottom margin, as LibreOffice has tdf104394_lostTextbox.docx.
- **Skills:** none.
- **Found on the way:** `tests/fixtures/build-docx.ts` never named the styles,
  numbering, settings, notes and comments it writes in the document's
  relationships. Ream reads them at their fixed paths; Word and LibreOffice do
  not see them at all. The first run of these probes, and the probe ip of the
  entry below, were measured in LibreOffice that way, without their styles or
  modes. The parts are named now, and every probe was measured again: widow
  control and mode 15's margins came of it.
- **Checks:**
  - `tests/wrap-top-and-bottom.test.ts`, 12 cases, each failing before.
  - The four probes against LibreOffice, by the place of every word and
    picture: all agree but tad 9, tae 14 and tae 18, and cell text, which
    stands 5.4 pt further left here and did before.
  - The 1156 corpus documents in the three profiles: 11 change, all towards
    LibreOffice. Six by the anchor (shape-theme-preservation, strict, tdf123873,
    fdo78658, tdf105875_VmlShapeRotationWithFlip, tdf124398_groupshapeChart,
    the last 1 page as there, where it was 2); five by mode 15's margins, their
    drawings wrapped at the sides (tdf115719, tdf115719b in both folders,
    tdf123243, tdf60351).

### A `.doc`'s pictures in their lines — 2026-12-22, reamkit 1.38.0 (v1 after what a converted `.docx` keeps)

- **Change:** an inline picture of a `.doc` stands in the line its character is
  in, as a `.docx` one's does. The reader gave every picture as a block after
  its paragraph's text, so a picture between two words stood under them, and
  two in one paragraph stood one under the other. A picture alone in its
  paragraph is a block still. Beside text, in a list item, or two or more
  together, each is a run of the line, hidden with its character.
- **Not changed:** an inline shape, which no line can hold here, still follows
  its paragraph's text. (A picture raised or lowered is, since 2026-12-23: see
  *Drawings in a line*.)
- **Skills:** none.
- **Checks:**
  - `tests/doc-reader.test.ts`, 1 case more. `tests/hidden-text.test.ts` had
    the old placement written down, and now has the new.
  - Our probe ip saved as `.doc` by LibreOffice, 14 cases (text on either side,
    a wrapped line, three pictures together, tabs, a centred one, cells): every
    picture is in the line and at the place LibreOffice gives it.
  - The 25 `.doc` files here: 53446.doc alone has pictures beside text, 4 of
    them. Its two footer logos share a line, within 0.2 pt of LibreOffice on
    every page, and it is 9 pages as LibreOffice's, where it was 10.

### Hidden text — 2026-12-22, reamkit 1.38.0 (v1 after the shared pages)

- **Change:** hidden text (§17.3.2.41 `w:vanish`, a `.doc`'s sprmCFVanish) was
  printed. It is read, stated by a run, a mark or a style, and left out of the
  PDF and its text, SVG, HTML and Markdown. A `.docx` that Ream writes keeps
  it, hidden as it was: it is the author's, and Word shows it on request.
  Measured in Word for Mac in modes 14 and 15 alike unless stated (our probes
  va to vd, 91 cases in each):
  - **Runs** draw nothing and take no room, with their tabs, breaks, page
    breaks, pictures, fields and `w:sym`.
  - **A paragraph hidden with its mark** goes whole, with its spacing, page
    break, borders and shading, but counts in its list. Under a mark that shows
    its text leaves an empty line.
  - **A hidden mark under shown text** runs the paragraph on into the next. In
    mode 15 the two are set as the last, with the first's space before; up to
    mode 14 each line as its own paragraph. The number is the first's, in mode
    15 only where the last has one too. No mark is hidden before a table or at
    the end of a cell.
  - **Rows** go where they state `w:hidden` (§17.4.20) and all their text and
    marks are hidden; either alone leaves the row.
  - **Styles** hide too. A paragraph's and a character's that both do cancel
    out, and `w:vanish w:val="0"` shows. A list number goes by its level.
  - **A note** whose reference is hidden is counted and still printed, in Word;
    LibreOffice counts it and prints none.
  - **`w:webHidden`** alone is printed, and left out of HTML and Markdown.
    `w:specVanish` alone does nothing.
  - **A section's break under a hidden mark** (measured 22.12, probes vf, vg
    and hsb) breaks nothing: the two sections are one, with the first's page,
    columns and type and the second's end. In an empty paragraph it stays.
  - **A paragraph with `w:pageBreakBefore`** is not joined to a hidden mark
    before it.
  - **A style separator** (`w:vanish` with `w:specVanish`) sets both paragraphs
    in one line, with the heading's properties and, in mode 15, the text's
    space after.
- **Not measured in Word:** a `.doc`'s rows, hidden by their own mark.
- **Skills:** documents-to-markdown says that hidden text is left out, and how
  to keep it. No other says what becomes of it.
- **Checks:**
  - `tests/hidden-text.test.ts`.
  - Word, 182 cases of va to vd: 174 as its own; vg15 13 of 13, vf14 and vf15
    27 of 29 each, hsb14 13 and hsb15 14 of 16. See "Open" for the rest.
  - LibreOffice, 133 cases: 117 as its own, but for offsets there before.
  - The hidden words of the ten probe documents are in no PDF's text, but for
    the notes Word prints and the numbers and equations LibreOffice does.
  - Corpus (1156 Word documents): 10 change under each profile, 11 in all, and
    nothing in the others. cell-grid-span.docx goes from two pages to one, and
    53379.doc from 30 to 28 under `'libreoffice'`, both LibreOffice's counts.
    53379.doc loses the red notes to its author, bug59058.docx its form
    markers, and tdf131728.docx has its headings run in as LibreOffice has.
- **Open:**
  - Up to mode 14 a joined paragraph's first line has its own alignment (vf 0,
    hsb14 15), and the first paragraph its own border and shading; Ream gives
    it the last's.
  - An equation joined to text is centred in Word (vf 16); a paragraph between
    two hidden marks leaves one space of two (vf15 11); and columns are evened
    before a continuous section whose break before it is hidden (hsb 2, 9).
  - A note whose last mark is hidden runs on into the next note in Word. Ream
    keeps them apart.
  - LibreOffice, where Ream does otherwise under its profile: a mark only its
    style hides does not join (tdf154370.docx); a drawing that shows goes with
    a paragraph that has no other text shown (tdf119800.docx), which would lose
    it; `w:webHidden` hides outside a table of contents; `w:specVanish` on text
    joins; the numbers in a separator's heading are counted apart.

### Pages that sections share — 2026-12-22, reamkit 1.38.0 (v1 after the continuous sections)

- **Change:** a page that a continuous section shares with the one before it
  has the header and footer, title page, page number and its numerals, top and
  bottom margins and borders of the section it began in, as Word for Mac prints
  it in modes 14 and 15 alike. Ream gave it the last one's, whose first page's
  header then stood on a page it did not open. A section with nothing on the
  page it follows on has the next page as its first: its title page, numbered
  from its `w:pgNumType w:start`. A page break its first paragraph begins with
  counts as something on the page; `w:pageBreakBefore` does not.
  - Under `'libreoffice'` a page is of a style: a section on a new page brings
    one, a continuous one takes over at the first page break before or in it,
    without a title page, and never where the text only runs over.
- **Rechecked:** that Word drops the page break that ends a section before a
  continuous one, up to mode 14. 090716_Studentische_Arbeit_VWS.docx, the one
  corpus document with the pattern, was laid out by Word 2007 with the break
  kept. Word for Mac drops it in 28 documents of that structure, our probes
  brk, with one thing changed in each: `w:compat` empty, missing, as Word 2007
  writes it, and modes 11, 12 and 14; with and without title pages, headers,
  grid, chapter numbers, saved breaks and text before the break. It is kept in mode 15, under `w:splitPgBreakAndParaMark`
  and before a section on a new page. So the rule stands, under `'word'` alone.
- **Skills:** none. No skill says whose header a page has.
- **Checks:**
  - `tests/shared-pages.test.ts`, 5 cases, all of which fail on d723ce7.
  - Six probe documents in two modes, 110 cases, all as Word's; 55 in
    LibreOffice, 54 as its own, the last a footnote's text read otherwise.
  - Of the 28 documents 26 break as Word's; two have a heading 0.1 pt too low
    for the foot of the page.
- **Open:** nothing new.

### Continuous sections, their columns and breaks — 2026-12-22, reamkit 1.38.0 (v1 after the table rows)

- **Change:** where one section ends and the next begins on the same page
  (§17.6.22 `continuous`) follows Word by compatibility mode, and LibreOffice
  under `'libreoffice'`. Measured with sections of numbered one-line paragraphs
  in modes 14, 15 and none stated (our probes csa to cst, css, csl and csw):
  - **After a footnote.** Up to mode 14 and with none stated, a continuous
    section begins on a new page when the page holds a footnote or a part of
    one, whatever its columns, margins or numbering; the columns that end
    there are not evened. Not after an endnote, nor for a footnote on an earlier page.
    Mode 15 and LibreOffice stay on the page. Under
    `w:footnoteLayoutLikeWW8` only a section of several columns with a
    footnote of its own ends it.
  - **Columns** are evened only where a continuous break ends them. A space
    before the first paragraph is added after evening up to mode 14, counted
    as the first column's text in mode 15, and set over all columns by
    LibreOffice. A band no line of which fits the page's foot moves on whole.
  - **The rule between columns** (`w:sep`) stands beside its own band alone.
    A section's first page was ruled by the columns of the section before it.
    Word rules a gutter only beside a column with text.
  - **Footnotes on a page two sections share** stand at the margins and in the
    columns of the section the page began in, in mode 15; up to mode 14 at
    their own section's.
  - **A page break ending a section** leaves no blank page before a section on
    a new page. Before a continuous one Word for Mac drops it up to mode 14;
    Word 2007 honoured it (the saved breaks of
    090716_Studentische_Arbeit_VWS.docx), so only `'word'` drops it.
  - **The paragraph of the break alone** is no line under text, and up to mode
    14 and in LibreOffice none under a table; in mode 15 it is one there. As
    the whole of its section it is one in all. Word never moves that line to
    another page nor rules it, and mode 15 drops its space before.
    LibreOffice shares the spacing over and under it, Word adds the two. A
    `.doc`'s section mark is read alike. One that holds an equation, a picture,
    a check box or a note's mark is a paragraph like any other.
  - **`w:splitPgBreakAndParaMark`** is read and written: up to mode 14 the mark
    of a paragraph that ends in a page break is a line on the next page;
    unread in mode 15.
- **Skills:** none. No skill says where a section starts.
- **Checks:**
  - `tests/continuous-sections.test.ts`, 25 cases, 21 of which fail on
    56b4781, and one more in `tests/doc-reader.test.ts`. One case of `tests/section.test.ts` is
    restated: its columns had no continuous break after them.
  - 42 probe documents, 653 cases: 627 as Word's. Of the 26 others, two in
    each csa are a note with no `w:footnoteRef`, which Ream numbers, and one
    each in csc15, csj15 and csjs15 is text Word prints twice; the rest are
    under "Open". Five `.doc` copies saved by Word differ in the same and in
    their columns.
  - LibreOffice, 19 documents, 275 cases: 201 agree. 39 of the 74 others are
    in the sets with tables, which it stands 5.4 pt further right.
  - Corpus (1156 Word documents, with the table rows above): 41 change under
    `'word'` and `'ream'`, 40 under `'libreoffice'`. Page counts:
    fdo74605.docx 3 to 2 and n780843b.docx 5 to 4, both LibreOffice's; and
    090716 6 to 3 under `'word'` alone. No other moves with the sections.
- **Open:**
  - `w:pos beneathText` and `w:noColumnBalance` are not read. (The section
    type `nextColumn`, a `.doc`'s section columns, its footnote-layout bit and
    its note separators, listed here first, are read since: the entry above.)
  - A table row is not split between even columns, as mode 15 splits it.
  - A column break alone in a section's last paragraph up to mode 14, a line
    break alone in the break's paragraph, and two notes' places under
    `w:footnoteLayoutLikeWW8` (csw14 c3 and c21), stand a line or a page off.

### What stays open of the right-to-left work, and why — 2026-12-22, reamkit 1.38.0 (v1 after the Thai and Hindi numbers)

- **Change:** none to what Ream draws. An item measured in Word, and the rest
  of the list with the reason each is left. A page field's format and a page
  field in the text, listed here first, are built since (the entry above):
  - **FORMCHECKBOX with `w:position` (measured, not built).** The box's side
    and its advance grow by a raise and shrink by a lowering: at 12 pt the
    cell is 13.80, at a raise of 3, 6, 12 and 24 pt 16.80, 19.80, 25.80 and
    37.80, at a lowering of 3 and 6 pt 10.80 and 7.80, and at one of 12,
    1.80 with nothing drawn. It stands on its raised or lowered baseline; a
    raise makes the line taller by the raise, a lowering no deeper (our
    probe opc). No corpus document has one.
  - **`w:bdo` and `w:dir` around `w:rtl` runs.** No one rule fits the rows
    of emb2 and emb4; one corpus page has the element (tdf119143). An LRO's
    remaining difference (emb1) is the blank Word's text layer writes and
    the stand-in face's Hebrew widths, not the order.
  - **FORMCHECKBOX in a `.doc`.** No corpus `.doc` has one to check against.
  - **Isolates in Times New Roman and Tahoma.** Word draws those faces' own
    dashed boxes; Ream's stand-ins have no such glyph and draw a blank of
    Word's width.
  - **A lone skin tone.** Word draws U+FFFD, Ream Noto Emoji's swatch. No
    corpus page has one.
  - **Right-to-left scripts outside the BMP** (Adlam, Phoenician,
    Kharoshthi). They open no bidi path in a paragraph that states no
    direction. No corpus page has one.
  - **`.ppt` `newEAFontRef` and `csFontRef`.** LibreOffice reads neither, so
    there is nothing to check a reading against.
  - **A Traditional Chinese face.** Noto Sans TC would be a download, which
    is the maintainer's to allow.
- **Skills:** none.
- **Checks:** opf and opc read from Word's PDFs (`read-op.py`,
  `read-cb.py`); the page fields counted by `fld-scan.py`, which finds opf's
  six rows that differ.

### A Thai or Hindi level's number set as a `thaiLetters` one's — 2026-12-22, reamkit 1.38.0 (v1 after the solidus by language)

- **Change:** Word for Mac sets the number of a level written in
  `thaiNumbers`, `thaiCounting`, `hindiNumbers`, `hindiVowels`,
  `hindiConsonants` or `hindiCounting` as it sets a `thaiLetters` one: in a
  left-to-right paragraph whole by its complex-script properties, "3.๓."
  regular at 20 where a decimal level's "3.3." is bold italic at 7, and in a
  right-to-left one its European digits in the ascii face under any
  language, he-IL too (our probe opn, 32 rows, 22.12). Ream left them to the
  language and the Latin properties. `LETTERS_OF_FORMAT` names them, the
  Hindi ones `'devanagari'` in `Run.listMarkerLetters`, which is set as
  `'thai'` is.
- **Skills:** none. `supply-fonts` says a number is set by the script its
  level writes, for every format.
- **Checks:**
  - `tests/word-list-markers.test.ts`, one case more, failing on 3500d58:
    the six formats in a left-to-right paragraph and in a right-to-left one
    under he-IL.
  - opn's 32 rows under `'word'`: the order, sizes and digits' faces are
    Word's.
  - The corpus, 1156 Word documents under `'word'`: no page changes.
- **Open:** Word draws the number's signs in Angsana New (Thai) and Mangal
  (Hindi), its stand-ins for a complex-script face without the script; Ream
  draws them in that face's own stand-in.

### A solidus splits a number under some languages only, as Word reads it — 2026-12-22, reamkit 1.38.0 (v1 after the runs behind a note's mark)

- **Change:** Word for Mac splits a number at a solidus in a `w:rtl` run
  only where the run's `w:lang w:bidi` is a language written in Arabic,
  Syriac or Thaana letters, or none is stated: "17/12/2026" is drawn
  "2026/12/17" under no language, ar-SA, ar-EG, fa-IR, ur-PK, ps-AF,
  sd-Arab-PK, pa-Arab-PK, ks-Arab, ug-CN, dv-MV and syr-SY, and whole under
  he-IL, yi, en-US, fr-FR, de-DE, ru-RU, tr-TR, kk-KZ, th-TH, hi-IN, ja-JP
  and ckb-IQ, whichever letter stands before it. 4d49521 had split it under
  every language from a probe (armix2) under ar-SA alone, so a Hebrew
  document's dates read backwards under `'word'`; it is in no release. Kept
  whole, the solidus is drawn in the digits' face. A no-break space splits a
  number under every language, and a fraction slash (U+2044) or a fullwidth
  solidus (U+FF0F) under none, as Ream had them (our probes ops, ops2, ops3
  and ops4, 110 rows, 22.12). `wordRtlStretch` reads the solidus as a
  neutral only there (`wordSplitsAtSolidus`). A list's number keeps its
  solidus whole, as before.
- **Skills:** none. No skill describes bidi.
- **Checks:**
  - `tests/bidi-run-direction.test.ts`, one case more, failing on 3500d58:
    the 23 languages, the letter before under he-IL and fa-IR, a no-break
    space and a fraction slash.
  - The 110 rows under `'word'` stand in Word's order and faces, the
    fullwidth solidus in Ream's stand-in for MS Gothic.
  - lv1, lv2, lvq1, lvq2, lnb1 to lnb3, cd1 to cd4, ml1, ml2 and nf1 to nf4
    are drawn as before.
  - The corpus, 1156 Word documents under `'word'`: no page changes.
- **Open:** pa-IN, sd-Deva-IN and a tag without its script (sd, pa) are not
  measured: sd splits, pa does not.

### The runs after a note's mark that ends a right-to-left stretch stand in it — 2026-12-22, reamkit 1.38.0 (v1 after the `.pptx` East Asian face)

- **Change:** in a left-to-right paragraph where a note's mark ends a
  right-to-left stretch and no run marked `w:rtl` follows, Word for Mac sets
  the runs after the mark inside that stretch, to the mark's left: " ab"
  after "نص " and a footnote's "12" is "ab 12 صن", and
  " ab cd" so too, whether or not the mark's own run is marked `w:rtl`, in
  Arabic and in Hebrew. They stand apart from the mark, the stretch's level
  between them: "ab" straight after the "13" is "ab13 صن", where
  one stretch would join them, "13ab". Where a run marked `w:rtl` follows
  later, or digits stand where the mark does, the Latin stays outside, to
  the right, as Ream had it everywhere (our probes nf3 row 1 and nf4 rows
  1–4 and 8, against nf4 rows 5–7, 20.12). Under `'word'`
  `wordMarkTail` (core/bidi) finds where those runs start; the levels read
  them as the stretch's, `wordSegmentStretches` gives them a stretch of
  their own, and its `BidiStretch.apartLevel` is the level `lineVisualOrder`
  puts between the two. The other profiles are as they were.
- **Skills:** none.
- **Checks:**
  - `tests/word-rtl-numbers.test.ts`, one case more, failing on 5b7d7b4 in
    its three rows inside the stretch: a mark before " ab", before "ab", and
    one not marked `w:rtl`; its rows outside, a run marked `w:rtl` after the
    Latin and digits in the mark's place, hold in both.
  - nf1 to nf4 under `'word'` against Word (`cmp-spans.py`, digits as one):
    7 of the 72 lines off on 5b7d7b4, 1 now, nf1 row 4 (below).
  - The corpus, 1156 Word documents under `'word'`: no page changes. Its two
    right-to-left documents with notes (tdf129659, tdf118361) each have a
    run marked `w:rtl` after the mark.
- **Open:** a right-to-left paragraph is not measured, and is left as it
  was.

### A `.pptx` run's East Asian face, each face inherited on its own — 2026-12-22, reamkit 1.38.0 (v1 after the `.ppt` East Asian face)

- **Change:** a DrawingML run's `a:ea` (§21.1.2.3.3) is read as the face
  of its East Asian text, the run's `eastAsia` slot, in a `.pptx` and in the
  shapes and canvases of `.xlsx` and `.docx` that share its reader (a
  chart's text has a reader of its own, which reads `a:latin` alone);
  and the slot inherits on its own through the deck's default, the master's
  family style, the prototypes, a shape's own list, its style and the run.
  PowerPoint for Mac reads our probe pea so (22.12, `east asian name` of
  each run's font): a run naming only `a:latin` Arial keeps the master
  level's MS Mincho; its own SimSun wins; a text box naming only Malgun
  Gothic takes its Latin face, Calibri, from the deck default's `+mn-lt`;
  `+mn-ea` and `+mj-ea` are the theme's; and an EMPTY `a:ea` reads back
  empty, over the level's MS Mincho. The levels had merged their run
  properties whole, so a run naming a Latin face would have dropped the
  level's East Asian one: they now lay the faces slot by slot
  (`layerRunProps`), and an empty `a:ea` clears the slot until the run is
  settled (`settleRunProps`). A `.pptx` run's East Asian face name now picks
  the face its Han is drawn in, ahead of its language, as its `.ppt` and
  `.docx` twins' do.
- **Skills:** supply-fonts (the Han paragraph names the run's East Asian
  font for every format already; nothing to change).
- **Checks:**
  - `tests/font-scripts.test.ts`: pea's six runs read as PowerPoint reads
    them; SimSun tagged ja-JP and MS Mincho tagged zh-CN drawn in SC and JP.
    Both fail without the change.
  - The corpus: 481 files name a non-empty `a:ea` outside their theme
    (439 `.pptx`, 25 `.xlsx`, 17 `.docx`); in 66 a run gets an East Asian
    face, East Asian text in two (bug64693, with_japanese). The 66 under
    `'word'`, `'ream'` and `'libreoffice'`: with_japanese's PDF changes in
    all three and draws the same pixels at 150 dpi;
    under `'word'` bug64693's 公司辅助色, a label of its third master
    standing past the slide's right edge, moves 1.4 pt down, its line now
    Microsoft YaHei's.
- **Open:**
  - A table style's or a shape style's face is laid over the level's slot by
    slot too, by analogy: what PowerPoint keeps of a level's East Asian face
    under one is not measured.
  - An `a:ea` token whose theme slot is empty is read as an empty face, as
    the empty name is. Which face PowerPoint then draws the text in is not
    measured; Ream does not read the theme's `a:font script` entries.
  - `a:cs` is not read.

### A `.ppt` run's East Asian face, and the deck's languages — 2026-12-21, reamkit 1.38.0 (v1 after the era codes and formatCode16)

- **Change:** the `.ppt` reader reads a run's `oldEAFontRef` (MS-PPT
  TextCFException, mask 0x00200000, after its `fontRef`) as the face of its
  East Asian text, the run's `eastAsia` slot, inherited from its master's
  level as its face is; and the deck's TextSpecialInfoDefaultAtom (0x0FA9,
  in its DocumentTextInfoContainer) as the language and alternate language
  of text that states none: a TextSIException without `lang` or `altLang`,
  text past its atom's last run, and text with no atom of its own.
  LibreOffice 26.8 saves a pptx run's `a:ea` as that reference and reads it
  back as the run's `ea` face alone, not its `cs` (our probe pptea, 21.12:
  MS Mincho, SimSun, 바탕 and PMingLiU beside Arial or Times New Roman, each
  back as its run's `ea`). So a `.ppt` run's East Asian face name picks the
  face its Han is drawn in, ahead of its language, as a `.docx` run's does.
- **Skills:** supply-fonts (the Han paragraph already names the run's East
  Asian font and the legacy readers' languages; nothing to change).
- **Checks:** `tests/font-scripts.test.ts` (the deck's languages for text
  that states none; the run's East Asian face; SimSun tagged ja-JP and MS
  Mincho tagged zh-CN drawn in SC and JP); the 12 corpus `.ppt` decks render
  byte for byte as before under `'word'`, `'ream'` and `'libreoffice'`:
  none holds Han, and every deck's default atom says en-US or en-GB with no
  alternate language.
- **Open:**
  - A `.pptx` run's `a:ea` is not read (`sp-helpers.ts` reads `a:latin`
    alone), so a `.pptx` run's East Asian face name says nothing, where its
    `.ppt` twin's now does. Closed by the entry above (2026-12-22).
  - `newEAFontRef` (0x01000000) and `csFontRef` (0x02000000), which follow
    the run's `pp10ext` word, are not read, nor are `ansiFontRef` and
    `symbolFontRef`; LibreOffice 26.8 reads none of them. Ten of the 12
    corpus decks state them.

### Han by the run's East Asian face, and the legacy readers' languages — 2026-12-21, reamkit 1.38.0 (v1 after the isolate widths and the RLO)

- **Change:** which of Noto Sans JP, SC and KR draws a run's unified Han
  is first the run's East Asian font, where it is a Japanese, Chinese or
  Korean face (`hanFaceOfName`: a name holding Kana or Hangul, or one of a
  list of Office, macOS, Adobe and Noto faces by Latin name or their own,
  `MS Mincho`, `ＭＳ 明朝`, `SimSun`, `宋体`, `PMingLiU`, `Batang`,
  `HGPGothicE`), then its East Asian language, then the document's; both
  the fetch (`scriptsInFlow`) and the layout (`fallbackFaceKey`) read it.
  Word draws a run's Han in the face named, whatever its `w:lang`, so the
  name says more than the language. The `.xls` reader reads the Font
  record's bCharSet as the xlsx's `<charset>` (so as the cells' language),
  and the `.ppt` reader a text's TextSpecialInfoAtom (0x0FAA), its runs'
  `lang` and `altLang` LCIDs, as a pptx run's `@lang` and `@altLang`. The
  `.doc` reader already read `sprmCRgLid1` (8765f4d) and the `.docx` writer
  already wrote `w:lang @w:eastAsia` (a3aec54), so those two tails of the
  Han-by-language work were closed.
- **Skills:** `supply-fonts` — the Han face is chosen by the run's East
  Asian face, else its language (from each format, the legacy ones
  included), else the document.
- **Checks:**
  - `tests/font-scripts.test.ts`, 5 cases: names read (Japanese, Chinese,
    Korean, and Latin or look-alike names read as none); the name ahead of
    the language in the fetch; a docx drawn with SimSun tagged ja-JP all in
    SC and MS Mincho tagged zh-CN all in JP; a `.xls` font's bCharSet 134
    and 128 as zh-CN and ja-JP; a `.ppt` TextSpecialInfoAtom's zh-CN, an
    altLang ja-JP behind an en-US lang, and en-US. All 4 behaviour cases
    fail without the change.
  - A deck of four runs (zh-CN, ja-JP, ko-KR, en-US) LibreOffice saved as
    `.ppt`: its TextSpecialInfoAtom holds 0x0804, 0x0411 and 0x0412 over
    each text's characters, and the reader gives each run its language.
  - Every corpus file of the six formats (2283), each run of Han and the
    face its Han is drawn in, before and after: 5 files change. 12561-1/2
    .xls (charset 128) and 12843-1/2 .xls (136) now carry ja-JP and zh-TW
    and draw as before, byte for byte; tdf133647_unicode.docx draws its two
    runs of 預期結果 in MS Gothic, tagged en-US, in JP where they were SC
    (the one page differs in every profile, in those four glyphs' forms
    alone).
  - The 5.5 pt of the RLO entry's Open: Word's PDF writes the paragraph
    mark as a blank, at the logical end of each line, 5.44 pt before a
    right-to-left line's first glyph; measured from the first glyph with
    ink, emb3's rows are all as Word's and its glyphs within 0.25 pt, so
    nothing was built for it.
- **Open:** no Traditional Chinese face (Noto Sans TC would be a
  download). A `.ppt` run's East Asian face and the deck's
  TextSpecialInfoDefaultAtom were not read: answered in "A `.ppt` run's
  East Asian face, and the deck's languages".

### An RLO that overrides nothing in Word's right-to-left paragraph — 2026-12-21, reamkit 1.38.0 (v1 after the isolate widths)

- **Change:** under `'word'`, in a `w:bidi` paragraph, an RLO in a stretch
  of runs without `w:rtl` is read as nothing, and its PDF with it, where
  what it overrides, up to that PDF or the stretch's end, holds no
  right-to-left letter (R or AL; `wordIdleOverrides`, in `stretchLevels`):
  Word for Mac sets "ab RLO cde PDF fg" there as written, where UAX #9
  reverses "cde", and so digits, a blank, an RLO at the run's start, one
  with no PDF, one inside an LRE, one in a run of its own and one after
  Hebrew, typed or a `w:bdo` around runs without `w:rtl`. Where the
  override holds a Hebrew letter, or stands in a `w:rtl` run, and in a
  left-to-right paragraph, it reverses what it holds, as before; an RLE in
  such a stretch is read too. `'ream'` and `'libreoffice'` keep UAX #9.
- **Skills:** `supply-fonts` — under `'word'` an RLO in a `w:bidi`
  paragraph's run without `w:rtl` orders nothing where what it holds has no
  right-to-left letter.
- **Checks:**
  - `tests/bidi-embeddings.test.ts`, 3 cases: the RLO over Latin, without
    its PDF and inside an LRE at the stretch's level under `'word'`
    (failing before); over "c גד e" and in a `w:rtl` run reversing; under
    `'ream'` and `'libreoffice'` reversing.
  - Our probe emb4 (36 rows in Arial 12 pt, a `w:bidi` and a left-to-right
    paragraph: an RLO over digits, a blank, Hebrew, at the start, without a
    PDF, inside an LRE, in a `w:rtl` run, in a run of its own, after Hebrew,
    an RLE over Latin; an LRO typed or a `w:bdo` and a `w:dir` around runs
    with and without `w:rtl`), with emb1 to emb3, Word for Mac's PDFs: every
    row with an RLO in it ordered as Word's under `'word'` (emb1 rows 10 and
    30, emb2 10, 13, 26 and 29, emb3 30 and 31, emb4 0, 1, 3, 4, 5, 7 and
    9, the 15 that were not).
  - The corpus, as for the isolate widths, against them: no page changed in
    any profile; no document of it holds an RLO.
- **Open:** a `w:bdo` or `w:dir` around runs with `w:rtl` is not set as its
  characters typed are, and no one rule fits the rows: followed by a
  `w:rtl` run, its override or embedding runs on to the line's end (emb2
  rows 7, 15, 23 and 31, emb4 32 and 34); a letter without `w:rtl` after
  one is set with the right-to-left runs before it (emb4 30); an LRO around
  a lone `w:rtl` run of Hebrew and an RLO around a `w:rtl` run of Latin, in
  a `w:bidi` paragraph, override nothing (emb4 13 and 17), where an RLO
  typed in a `w:rtl` run reverses (emb4 6). Every `w:bidi` row of emb1 to
  emb4 measured about 5.5 pt wider in Word's PDF than in Ream's: that is
  the blank Word's text layer writes for the paragraph mark, at the line's
  logical end, 5.44 pt left of a right-to-left line's first glyph (right
  after a left-to-right line's last); its glyphs stand where Ream's do,
  within 0.25 pt in emb3 (see the next entry).

### An isolate as wide as Word's face draws it — 2026-12-21, reamkit 1.38.0 (v1 after the emoji sequences)

- **Change:** under `'word'` an isolate's opening or closing character (LRI,
  RLI, FSI, PDI, U+2066–2069), which Word does not know as one, is as wide as
  the face its slot names draws it (`wordDrawsIsolate`, in `runFaces`):
  Times New Roman's and Tahoma's own glyph an em wide, the only faces of
  Word's or the system's whose cmap maps them; any other face of Word's its
  missing glyph, at the width Word draws that glyph at for any character the
  face lacks (`wordTextMissingGlyphEm`, now with Verdana's, an em); and a
  face Word does not have the face in hand's own glyph, else its missing
  glyph. Ream draws it blank, in whichever face has a glyph for it. Before,
  each was Arimo's bar, 0.8 em, whatever the face: Arial lacks it and Tinos
  has none where Times New Roman does, so the stand-ins could not answer for
  Word's faces.
- **Skills:** `supply-fonts` — an isolate under `'word'` is drawn blank as
  wide as Word's face draws it, and reads back as itself.
- **Checks:**
  - `tests/bidi-embeddings.test.ts`, 3 cases, all failing before: an
    isolate an em wide in Times New Roman and Tahoma; Arial's, Calibri's and
    Verdana's missing glyph in theirs; Cambria's in a name Word reads as
    Cambria; Arimo's 0.8 em under `'ream'`.
  - Our probe iso1 (LRI, RLI, FSI and PDI between letters in Arial, Times
    New Roman, Tahoma, Calibri, Courier New, Georgia, Cambria, Verdana,
    Helvetica and a name Word has no font of, regular, bold and italic, 12
    pt), Word for Mac's PDF: Times New Roman and Tahoma 12.0 pt, read back
    as the code; Arial 9.0, Calibri 6.1, Courier New 7.2, Georgia and
    Verdana 12.0, Cambria and the unknown name, set in Cambria, 7.9,
    Helvetica 7.6 and 8.7 bold, read back as U+FFFD. Under `'word'` every
    isolate of the 60 rows as wide as Word's, where none was; and of emb1's
    40 rows (embeddings, overrides and isolates in Arial and Times New
    Roman, left to right and `w:bidi`), every one, where 20 were.
  - The corpus (1156 documents under `'word'`, `'ream'` and
    `'libreoffice'`, 139 decks and sheets under `'word'` and `'ream'`)
    against v1: no page changed in any profile; no document of it holds an
    isolate.
- **Open:** Word's PDF reads an isolate drawn as a missing glyph as U+FFFD,
  as it reads every missing glyph; Ream reads it as the character, which it
  is. Times New Roman's and Tahoma's own glyphs for them are boxes with a
  dashed outline; Ream draws them blank. An isolate in a symbol face is
  unmeasured.

### Emoji sequences drawn whole, and Word's emoji an em wide — 2026-12-21, reamkit 1.38.0 (v1 after the .pptx bullet face)

- **Change:** an emoji written as several characters is found in the text
  (`emojiSequences`, `src/core/font/emoji-sequences.ts`): a pair of
  regional indicators, paired from the first of a row; a keycap, `0`–`9`,
  `#` or `*` with U+FE0F and U+20E3; an emoji with U+FE0F or U+FE0E, with
  a skin tone after an `Emoji_Modifier_Base`, or with tags and the tag that
  cancels them; and a chain of them joined by U+200D. Each is one picture,
  drawn whole in one face (`withSequences` in `runFaces`, carried to both
  tokenizers by `RunPlan.faceForSequence` and to the subset by
  `faceSpans`): in Noto Emoji where it draws the sequence as one glyph (its
  `ccmp` makes 🇰🇿, 👍🏽, 👨‍👩‍👧‍👦, 🏳️‍🌈 and England's flag one glyph each,
  and ❤️ is its ❤); else part by part in the face its first character is
  drawn in, where that has every part (👍‍👍, two thumbs, as Word draws
  them), else in Noto Emoji; and a symbol with U+FE0E in the face that draws
  the symbol alone. The shaper (`shapeEmoji`, for `shapeGlyphs` and the
  measure) makes each sequence one cluster, leaves its variation selectors
  out, as HarfBuzz skips a default-ignorable character in a match (Noto
  Emoji's keycap ligature is `1 U+20E3`, with no U+FE0F), and runs the
  face's `ccmp`, `liga` and `clig` over as many glyphs as a ligature joins;
  a right-to-left word draws its glyphs from the last, where its reversed
  text is no sequence. A word cut for a line too narrow for it is never cut
  inside one. A document that holds a sequence, but for a symbol with
  U+FE0E, fetches Noto Emoji. Under `'word'` each sequence is an em wide,
  on Apple Color Emoji's line, and so is a pictograph past U+1F000 or a
  lone regional indicator the run's face lacks, whichever face draws it
  (`isWordSupplementaryEmoji`): Word for Mac draws every one in Apple Color
  Emoji an em wide, in Arial, Calibri and Times New Roman alike. Before, 👍🏽
  was Noto Sans Symbols 2's thumb beside Noto Emoji's swatch of brown,
  🇰🇿 two letters in boxes, the family four people, 1️⃣ Arimo's 1 beside a
  keycap frame, and 😀 1.27 em wide under `'word'`.
- **Skills:** `supply-fonts` — an emoji written as several characters is
  one picture, in Noto Emoji where it draws it as one, else in one face,
  never two; a document holding one fetches Noto Emoji; `❤︎` stays in the
  heart's face; under `'word'` each is an em wide.
- **Checks:**
  - `tests/emoji-sequences.test.ts`, 17 cases on built faces (a symbol face
    with 👍 and ❤, an emoji face with the parts and the ligatures), 10 of
    them failing before: the sequences of a text, and what is none (a
    keycap without U+FE0F, a lone tone, a joiner in क्‍ष or after a beh, a
    tone after ❤); each of 👍🏽, 🇰🇿, 1️⃣ and the family one token, one glyph
    of the emoji face at the ligature's width, under `'ream'`, and an em
    wide under `'word'`; a thumb alone in the symbol face beside a toned one
    in the emoji face; a plain 1 beside a keycap in Arimo; ❤️ in the emoji
    face and ❤︎ in the symbol face; 👍‍👍 one token in the symbol face; a lone
    regional indicator an em wide under `'word'` and a lone tone not; 👍🏽 one
    glyph in a `w:bidi` paragraph; the keycap ligature met through U+FE0F;
    clusters and sources; the fetch for a keycap and ❤️ and not for ❤︎.
    `tests/emoji-face.test.ts`: 😀 and 👍 an em wide under `'word'`.
  - Our probe emoseq1 (23 rows between `a` and `b` in Arial 12 pt: flags,
    a lone and a third indicator, the family, 👩‍💻, 🏳️‍🌈, 🏴‍☠️, 👍‍👍, 👍🏽, 👋🏿, a
    lone tone, 👍, keycaps with and without U+FE0F, ❤️ ❤︎ ☺️ ✔️, England,
    `1 1️⃣`, 🏃🏽‍♀️), Word for Mac's PDF: every sequence one glyph of Apple
    Color Emoji, 12.0 pt; under `'word'` 22 rows of 23 as wide as Word's,
    where 7 were (summed error 265.4 pt to 10.3), the one left the lone
    tone, which Word draws as U+FFFD; under `'ream'` each sequence one Noto
    Emoji glyph, 15.24 pt. Read back by poppler and MuPDF as written:
    each sequence's glyph is named by its characters in the font's
    /ToUnicode where Noto Emoji has no character for it (the flags, the
    family, England), and every word holding one is bracketed with the text
    it was written as.
  - Our probe emo2 (42 rows of emoji in Arial, Calibri and Times New Roman),
    Word's PDF: every emoji, alone or a sequence, 12.0 pt at 12 pt; under
    `'word'` the nine rows with a letter after the emoji 12.01, where they
    were 15.24.
  - LibreOffice 26.8 is no oracle here: on this machine it has no emoji
    face it can embed, and its PDF of emoseq1 draws nothing for any of it.
  - The corpus (1156 documents under `'word'`, `'ream'` and
    `'libreoffice'`, 139 decks and sheets under `'word'` and `'ream'`), the
    sequences alone and then with the widths under `'word'`, against v1:
    no page changed in any profile. No document of it holds a sequence; the
    one pictograph past U+1F000 among them, Cool15788's 😐, is read out of
    Wingdings' encoding, which Word draws in Wingdings, and stays.
- **Open:** a lone skin tone, which Word draws as U+FFFD, is drawn as Noto
  Emoji's swatch. A ligature of the face may still join the last character
  of one sequence to the next (🇦🇰🇿 with a KZ flag and no AK), as HarfBuzz
  joins them. Under `'libreoffice'` the sequences are drawn as under
  `'ream'`, unmeasured against LibreOffice. A glyph Noto Emoji shares
  between an emoji and its toned forms (the thumb, the runner) is named in
  the /ToUnicode by the plain emoji; the bracket around its word reads the
  tone.

### w:dir and w:bdo read as the characters they stand for — 2026-12-21, reamkit 1.38.0 (v1 after the bidi embeddings and isolates)

- **Change:** `w:dir` and `w:bdo`, the embedding and the override a .docx
  writes as elements around runs (`@w:val` `rtl` or `ltr`), are read. Their
  runs never reached the page: tdf119143.docx, the corpus's only document
  with either, lost everything after "أن" of its one paragraph, three lines
  of four, in every profile. Now `withBidiElement` puts their runs between
  the characters they stand for, RLE or LRE, RLO or LRO, and a PDF, each in
  the properties of the run it stands next to and marked
  `Run.bidiElement`; and a paragraph with one keeps its text where a lone
  picture would collapse it.
  - Our probe emb3 (21.12): six texts an embedding or an override reorders,
    each with the character typed, the element and neither, in a
    left-to-right and a `w:bidi` paragraph. Word for Mac sets the element as
    the character typed in all twelve; LibreOffice 26.8 reads the runs and
    sets them as if neither were there, in all twelve. So `'ream'` and
    `'word'` set them as the characters, and `'libreoffice'` leaves the
    marked characters out before the text is ordered (`displayCapsRuns`).
- **Skills:** none: the reader's reach, no API.
- **Checks:**
  - `tests/bidi-embeddings.test.ts`, five more cases, all failing before:
    the runs and their characters for each element and direction, the text
    of one with no `@w:val` it knows, an override's Latin at level 1 under
    `'ream'` and `'word'` and at 0 under `'libreoffice'`.
  - emb3: `'word'` in Word's order on 34 rows of 36, the other two the open
    point of the entry before (an RLO's Latin in an unmarked run of a
    `w:bidi` paragraph, typed or element alike); `'libreoffice'` in
    LibreOffice's on all 36. emb2 (the elements over two runs, nested, and
    around `w:rtl` runs, in Arial and Times New Roman): `'libreoffice'` 32 of
    32, `'word'` 24 of 32.
  - tdf119143.docx: its paragraph whole, four lines, under `'ream'`,
    `'word'` and `'libreoffice'`, where LibreOffice sets it in five in its
    own Arabic face.
  - The .doc side: Word saves emb3 as a .doc with each element written as
    the characters it stands for, in runs of their own, and draws the .doc
    as it draws the .docx, letter for letter on all 36 rows. LibreOffice
    sets those characters of a .doc as typed (its .doc of emb3 has the
    element rows as the typed ones), so the .doc reader, which reads them as
    text, needs nothing: `'libreoffice'` on the .doc is in LibreOffice's
    order on all 36 rows, `'word'` in Word's on 34, the two of the open
    point before.
  - Corpus (1156 documents under `'word'`, `'ream'` and `'libreoffice'`, 139
    decks under `'word'` and `'ream'`): tdf119143.docx alone changes, in each
    profile, as above; no deck.
- **Open:**
  - Word's override around a `w:rtl` run, between `w:rtl` runs, runs on past
    its end to the line's end (emb2 rows 7, 15, 23 and 31: "גדהו |בא", the
    run after it and the label's bar set left to right with it); Ream ends it
    at its end.
  - The .docx writer writes the characters back as text, which Word sets as
    it sets the elements, and LibreOffice, reading them typed, then follows.

### Bidi embeddings, overrides and isolates as Word and LibreOffice set them — 2026-12-21, reamkit 1.38.0 (v1 after the footnote marked by a blank)

- **Change:** measured on our probe emb1 (21.12): LRE, RLE, LRO and RLO with
  their PDF, and LRI, RLI and FSI with their PDI, around Latin letters,
  digits and Hebrew, in Arial and Times New Roman, in a left-to-right and a
  `w:bidi` paragraph, and a PDF and a PDI that close nothing; Word for Mac's
  PDF and LibreOffice 26.8's.
  - In every profile an embedding's or override's opening and closing
    character stands at the level of the character before it, as UAX #9
    §5.2 retains them (`computeBidi`, as it already kept a BN): kept at the
    level X2–X5 gave it, the LRO in "אב LRO גדה PDF ו" stood at 0 between
    Hebrew at 1, and the run turned over in two halves where Word and
    LibreOffice draw "וגדהבא". And any of these characters brings a
    paragraph to the algorithm (`hasBidiCharacters`): Latin between an RLO
    and its PDF was left as written, where both draw it right to left.
  - Under `'word'` an isolate isolates nothing: Word does not know them,
    and reckons each as a character with no direction that stands with the
    one before it (`wordReadsIsolate`: a ZWSP in its place), so that "אב LRI
    גד 12 PDI הו" reads "וה12 PDI דג LRI בא" and "ab FSI גד ef PDI gh" turns
    "גד" on its own, as Word draws them.
  - What is drawn: `BidiMarkGlyphs` becomes `'drawn'`, `'word'` and
    `'libreoffice'`. Under `'word'` the embeddings join the marks Word's PDF
    has none of, neither drawn nor measured; under `'libreoffice'` the
    embeddings join RLM and LRM, left out, and the isolates join ALM, drawn
    at no width and kept in the text layer, as LibreOffice's PDF has them.
- **Skills:** `supply-fonts` — the bidi formatting characters per profile.
- **Checks:**
  - `tests/bidi-embeddings.test.ts`, eleven cases, nine failing before:
    the LRO's level and the Hebrew run's order, every one of the characters
    taking a Latin paragraph to the algorithm, an FSI under `'word'` and
    under LibreOffice's UAX #9, an RLO's Latin at level 1 in every profile,
    the measure's embeddings and isolates under `'word'` and
    `'libreoffice'`, and the text layer of each profile.
    `tests/bidi-marks-undrawn.test.ts` takes the modes' new names.
  - emb1 under `'libreoffice'` against LibreOffice's PDF: every row's
    letters in LibreOffice's order (40 of 40, where 0 were), its controls at
    no width, and the text layer's controls those of LibreOffice's PDF to
    the one (8 FSI, 4 LRI, 20 PDI, 4 RLI, no embedding). The Hebrew letters
    stand 3–4 pt off LibreOffice's in every row with Hebrew, controls or
    none: its Hebrew face's widths, not this.
  - emb1 under `'word'` against Word's PDF: 38 rows of 40 in Word's order,
    and no embedding in the text layer, as in Word's; `'ream'` in
    LibreOffice's order on every row.
  - Corpus (1156 documents under `'word'`, `'ream'` and `'libreoffice'`, 139
    decks under `'word'` and `'ream'`): no PDF changes. The one document that
    holds such a character, tdf119143.docx, has it (a lone PDF) inside a
    `w:dir`, whose runs the reader does not take in: see Open.
- **Open:**
  - Word draws an isolate as its face does: Times New Roman's own glyph, a
    dashed box with its name, 1 em wide, and in Arial, which has none, the
    face's missing glyph, 0.75 em (read back as U+FFFD); Ream draws the
    stand-in's, a blank 0.8 em wide, read back as the code.
  - Word sets an RLO's Latin in a run without `w:rtl` of a `w:bidi`
    paragraph as written (emb1 rows 10 and 30, "abcdefg"), where it turns it
    in a left-to-right one; Ream turns it in both. Closed (491adb6).
  - `w:dir` and `w:bdo`, the embedding and the override as a .docx writes
    them around runs, are not read: their runs never reach the page.
    tdf119143.docx loses its paragraph after "أن" in every profile.
    Answered in "w:dir and w:bdo read as the characters they stand for".

### A footnote marked by a blank keeps its note — 2026-12-21, reamkit 1.38.0 (v1 after the bidi marks under 'libreoffice')

- **Change:** a note goes on the page with the line that holds its reference,
  and a line drops the blanks at its end, the blank it breaks at and those a
  continuation line opens with. A custom mark (`w:customMarkFollows`) that is
  only a blank was dropped with them, and its note was set nowhere, in every
  profile: tdf129912.docx marks its footnote 4 with Symbol's F020 after
  "nolabel" at the end of a paragraph, and its "nolabel" note was on no
  page. A line now keeps the footnotes its dropped blanks referred to
  (`Line.noteRefs`, read by `PageAssembler.lineFootnotes` after its tokens'):
  those at its end and at its break with it, those a continuation line
  opens with with the line before, where Word leaves blanks after a wrap;
  and a reference no line holds, as in a paragraph of nothing but a blank
  mark, goes with the paragraph's last line. Nothing drawn moves.
- **Skills:** none: the skills say what to call, not where a note is set.
- **Checks:**
  - `tests/footnotes.test.ts`, five cases, all failing before: a Symbol
    F020 `w:sym` and a typed blank as the mark at a paragraph's end keep
    their note under `'ream'`, `'word'` and `'libreoffice'`; so does a
    paragraph of nothing but the mark; and where the line breaks at the
    mark, the note goes with the line before the break.
  - tdf129912 under each profile: the "nolabel" note now stands in the note
    area between "inc2" and "∇12PR sym2", where LibreOffice 26.8's PDF has
    it.
  - The corpus (1156 documents in each profile, 139 decks and sheets under
    `'word'` and `'ream'`): 2 documents changed in each document profile,
    no deck or sheet. tdf129912 as above. tdf105035_framePrB marks the empty
    note under its IEEE title with a Symbol F020 blank, and its footnote
    separator is an empty paragraph: the note now takes its two empty lines
    at the foot of page 1, where LibreOffice's PDF sets a separator for it;
    under `'ream'` and `'libreoffice'` the page's last line ("Donec blandit
    … consequat.") goes to page 2 to make room, under `'word'` the page
    had room to spare and is the same to the pixel.
- **Open:** LibreOffice sets a custom mark before its note's text as well
  (tdf129912's note reads " nolabel"), where the note holds no
  `w:footnoteRef`; Word's way is unmeasured.

### Bidi marks as LibreOffice draws them, under 'libreoffice' — 2026-12-21, reamkit 1.38.0 (v1 after the symbol codes)

- **Change:** under `'libreoffice'` RLM and LRM order the text and are then
  left out, neither drawn nor measured, and ALM is drawn at no width, its
  glyph in the text layer and the pen moved back by its width, as
  LibreOffice 26.8's PDF has them (our probe rlm1, 21.12: no RLM or LRM in
  pdftotext or MuPDF, four ALMs, each where the letter after it starts).
  Ream drew RLM and LRM in Arimo's and Tinos's zero-width glyphs, read back,
  and ALM in Noto Sans Arabic's, 0.6 em wide. `createFontMeasure`'s
  `drawsBidiMarks` becomes `bidiMarks` (`BidiMarkGlyphs`: `'drawn'`,
  `'none'` under `'word'`, `'alm'` under `'libreoffice'`): an ALM kept is
  measured at no width where its glyph is one only format controls reach,
  and `showShaped`'s `TJ` takes back its own width. `FontResource.bidiMarks`
  replaces `undrawnBidiMarks`, for the `/ActualText` path.
- **Skills:** `supply-fonts` — the bidi marks per profile.
- **Checks:**
  - `tests/bidi-marks-undrawn.test.ts`, two cases more, both failing
    before: under `'alm'` RLM and LRM leave the glyphs and slots of `abcd`,
    and ALM's glyph (a 0.6 em one only it reaches) is drawn with a `TJ` of
    600.1 after it and adds no width; under `'libreoffice'` the text layer
    reads `abcd efgh`. Under `'ream'` both marks still read back.
  - rlm1 against LibreOffice's PDF: 0 RLM, 0 LRM and 4 ALM in pdftotext's
    text, as LibreOffice's; the ALM rows' lines read as LibreOffice's do, ALM
    where c starts and c and d where they stand without it.
  - lvq2 under `'word'`: 36 of 36 rows as Word draws them, as before.
  - The corpus under `'libreoffice'` (1156 documents, 139 decks and
    sheets): 2 documents changed, the text layer only, every page the same
    to the pixel: tdf118361_RTLfootnoteSeparator (its 3 LRM and 3 RLM gone)
    and F13-word-number-formats.doc (4 RLM), none of either in LibreOffice's
    own PDF of them; no deck or sheet. No document in the corpus draws an
    ALM.

### A symbol font's code read back as the code under 'libreoffice' — 2026-12-21, reamkit 1.38.0 (v1 after the bidi marks)

- **Change:** under `'libreoffice'` a symbol font's code drawn as what its
  font draws there, typed (U+F020–F0FF in a Wingdings, Symbol or Webdings
  run) or a `w:sym` (or a .doc's sprmCSymbol), reads back in the text layer
  as the code itself, as LibreOffice 26.8's PDF names it (our probe sym1,
  21.12, in the .docx and in Word's .doc of it: every code, Symbol's and
  Wingdings' blank F020 among them, read back as its code by pdftotext and
  MuPDF). Ream named each by the character it is drawn as (Wingdings' F0E0
  as U+1F86A, Symbol's F061 as α), as it still does under `'word'` and
  `'ream'`. The run keeps the codes it was read from (`Run.writtenAs`, set
  where the .docx reader reads a `w:sym`, where the .doc reader reads a
  sprmCSymbol and where the code-reading filler reads typed codes, a code
  point for each of the text's); under `'libreoffice'` each token takes its
  share (`TextToken.writtenAs`, cut with the token) and the emitter writes
  it as an `/ActualText`, a read blank too.
- **Skills:** `supply-fonts` — a symbol font's code reads back as the code
  under `'libreoffice'`.
- **Checks:**
  - `tests/symbol-code-text.test.ts`, four cases, two failing before: a
    typed Wingdings check, a `w:sym` Wingdings arrow and a `w:sym` Symbol
    blank between letters read back as U+F0FC, U+F0E0 and U+F020 under
    `'libreoffice'` and as no private-use code under `'ream'` and `'word'`;
    a .doc's sprmCSymbol Wingdings check as U+F0FC under `'libreoffice'` and
    as ✓ under `'ream'`.
  - sym1 against LibreOffice's PDF, both readers: 24 rows of 24 in the
    .docx and 24 of 24 in Word's .doc, where 4 (Arial's own private-use
    codes) were; `'ream'` and `'word'` as before.
  - The corpus under `'libreoffice'` (1156 documents, 139 decks and
    sheets): 11 documents changed, the text layer only, every page the same
    to the pixel (MuPDF, 50 dpi): 2129393649, Cool15788_symbolContentControl,
    fdo78384, tdf103651, tdf121441, tdf123705, tdf126723, tdf103664,
    tdf129912 and tdf171762 (.docx) and 53379 (.doc); no deck or sheet.
    Against LibreOffice's own PDF: 53379's 27 codes (F061, F06D, F0B0),
    tdf103664's 4 (F020, F081, F0DC, F0FC), tdf121441's 2 and tdf126723's 2
    (F020, F02A) as LibreOffice names them, where Ream named none; tdf129912
    9 of LibreOffice's 13 (below).
- **Open:**
  - A run the layout cuts in other ways after reading (small capitals)
    keeps its codes only where they still match its text code point for
    code point; elsewhere it reads as before.
  - tdf129912's footnote 4, whose custom mark is a `w:sym` Symbol blank
    (F020) and whose text is "nolabel", is not on our page under
    `'libreoffice'` (before this change too), and its mark after "nolabel"
    in the body ends its line, where a blank is not drawn: LibreOffice's PDF
    names both F020, and sets footnote 5's mark twice (`∇12b12PR`) where we
    set it once.

### Bidi marks neither drawn nor measured under 'word' — 2026-12-21, reamkit 1.38.0 (v1 after 33b52da)

- **Change:** under `'word'` LRM, RLM and ALM (U+200E, U+200F, U+061C)
  order the text and are then left out: neither drawn nor measured, nor read
  back from an `/ActualText`. Word's PDF has none of them and gives none of
  them room (our probe rlm1, 21.12: each mark between Latin letters, between
  digits and between Hebrew letters, in Arial and Times New Roman, in a
  left-to-right and a `w:bidi` paragraph, 24 rows; pdftotext and MuPDF read
  none of them, and the letters after an ALM stand where they stand after an
  RLM). Ream drew RLM and LRM in Arimo's and Tinos's zero-width glyphs, read
  back in the text layer, and ALM in Noto Sans Arabic's, blank and 0.6 em
  wide. `createFontMeasure`'s `drawsBidiMarks`, which the layout turns off
  under `'word'`, leaves them out before shaping (they join nothing:
  Joining_Type T) and puts the Indic shaper's indices back into the text as
  written; `FontResource.undrawnBidiMarks` tells the emitter's
  `/ActualText` path. The other profiles keep them.
- **Skills:** `supply-fonts` — under `'word'` the bidi marks are neither
  drawn nor measured.
- **Checks:**
  - `tests/bidi-marks-undrawn.test.ts`, six cases, three failing before:
    under `'word'` a face's measure gives `ab`, a mark and `cd` the width
    and glyphs of `abcd` (its ALM given a glyph 0.6 em wide), set either
    way, and four letter-spacing slots; U+0915, an RLM and U+093F the glyphs
    of the two letters, the vowel sign's source 2; the text layer reads
    `abcd efgh`. The default measure, `'ream'` and `'libreoffice'` keep
    them.
  - Probe lvq2 (36 list-number rows, `hebrew2` among them) against Word's
    PDF: 36 of 36 rows as Word draws them, where 8 held an RLM Word's has
    not.
  - Probe rlm1 against Word's PDF: no mark in any row, and the letters after
    each ALM where Word puts them; the 8 Hebrew rows stay 0.3–0.4 pt off, by
    the Hebrew letters' own widths, as before.
  - The corpus under `'word'`, 1156 documents and 139 decks and sheets,
    before and after: two documents change, in their text layer alone,
    every page drawn as before (MuPDF at 50 dpi). tdf118361's three LRMs
    and three RLMs and F13-word-number-formats.doc's four RLMs are gone;
    without them pdftotext reads two doubled blanks of tdf118361's
    footnote as one, and its heading's note number on a line of its own.
    `'ream'` and `'libreoffice'` build their measures as before.
- **Open:**
  - LibreOffice 26.8's PDF has no RLM or LRM either, and its ALM is in the
    text layer at no width (rlm1): followed under `'libreoffice'` since (see
    the bidi marks as LibreOffice draws them).
  - The embeddings, overrides and isolates (U+202A–202E, U+2066–2069) are
    not measured in Word.

### A missing glyph reads back as its character, but under 'word' — 2026-12-21, reamkit 1.38.0 (v1 after LibreOffice's order)

- **Change:** a character no face on hand draws is the face's missing glyph
  on the page, and in the text layer, under `'ream'` and `'libreoffice'`,
  the character itself: the word that holds it is wrapped in an
  `/ActualText` of its text (ISO 32000-1 §14.9.4), as LibreOffice 26.8's
  PDF names it (our probe miss1: U+0378, U+E000, U+F0000, U+1D11E and 😀
  between letters in Arial, Calibri and Times New Roman, each read back as
  itself by pdftotext from LibreOffice's PDF; LibreOffice names the first
  use in each font by `/ToUnicode` and the others by `/ActualText`). Ream's
  read back as a blank in pdftotext and as U+FFFD in MuPDF in every
  profile. Under `'word'` it still reads as U+FFFD, as Word's PDF does.
  `FontResource.missingAsText`, which the layout sets but under `'word'`,
  read by the emitter's `/ActualText` path for shaped words and boxes. A
  lone surrogate in any PDF text string is written as U+FFFD
  (`unicodeString`): tika-3388.docx's EMF draws the two halves of 🖖 in two
  records, and each half alone was written as malformed UTF-16.
- **Skills:** `supply-fonts` — the text layer reads a missing glyph as
  U+FFFD under `'word'`, as its character under `'ream'` and
  `'libreoffice'`.
- **Checks:**
  - `tests/missing-glyph-text.test.ts`, three cases, two failing before:
    U+0378, U+E000 and U+1D11E between letters in an Arial run set in
    Arimo, read back whole under `'ream'` and `'libreoffice'`, and with
    none of the three under `'word'`.
  - `tests/pdf-text-strings.test.ts`, one case more, failing before: a
    lone high or low surrogate written as U+FFFD, a pair as the pair.
  - miss1 under the three profiles, Noto Emoji not on hand, read back by
    pdftotext and MuPDF: all fifteen characters themselves under `'ream'`
    and `'libreoffice'`; under `'word'` a blank in pdftotext and U+FFFD in
    MuPDF, as before.
  - The corpus, 1156 documents and 139 decks and sheets, before and
    after: under `'word'` no PDF changes; under `'ream'` and
    `'libreoffice'` five documents and five decks change in their text
    layer alone, every page drawn as before (MuPDF at 50 dpi):
    nonbmpchar.docx's U+24B62, tdf119200.docx's ∈, bug59058.docx's × ∑ −
    and math private-use codes, tika-3388.docx's 約翰的測試文件 and the
    halves of its 🖖 (U+FFFD each), the decks' ∗ ⎯ and symbol codes, each
    word that holds one read back whole.
- **Open:** a symbol font's code (U+F020–F0FF) Ream draws in a symbol face
  reads back as the character it is drawn as (Wingdings' F0E0 as U+1F86A,
  Symbol's F061 as α) in every profile, where LibreOffice 26.8's PDF names
  every such code by the code itself, typed or a `w:sym`, in Wingdings,
  Symbol, Webdings and Arial alike (our probe sym1, 21.12). One the
  stand-in lacks reads back as its code under `'ream'` and `'libreoffice'`,
  as LibreOffice's does.

### Order by the paragraph's direction alone, as LibreOffice orders it — 2026-12-21, reamkit 1.38.0 (v1 after the hairline)

- **Change:** under `'libreoffice'` a paragraph's characters are ordered by
  UAX #9 from the paragraph's own direction alone, as LibreOffice 26.8
  orders them: no run's `w:rtl` is read for order. `!?` marked right to left
  between "ab" and "cd" runs left to right with them, in a paragraph either
  way, and Hebrew marked right to left with `!?` after it in a
  left-to-right paragraph ends its line with the `!?` (our probe bidi1 as
  LibreOffice prints it, 21.12). Ream opened an embedding for every run
  marked right to left, as it still does under `'ream'`. A third run
  direction model, `'plain'`, beside `'embedding'` and `'word'`, which the
  layout takes under `'libreoffice'`.
- **Skills:** `supply-fonts` — under `'libreoffice'` a paragraph is ordered
  by its own direction alone.
- **Checks:**
  - `tests/bidi-run-direction.test.ts`, three cases more, two failing
    before: the levels of bidi1 O and X under `'plain'`; bidi1 O, P, X and
    Y laid out under `'libreoffice'` in LibreOffice's order; bidi1 A as
    before.
  - Against LibreOffice's PDFs, each line's characters left to right
    (`line-texts.py`): bidi1 28 of 32 lines in LibreOffice's order before,
    32 now; of seventeen probes more with right-to-left runs (armix1–2,
    cd1–4, csm1–2, dirdoc1, iso1–2, l4a, loscript1–4, shy6), 52 lines off
    LibreOffice's order before, outside shy6, 7 now, each a text-layer
    difference only (LibreOffice names some Arabic digits and the lam-alef
    otherwise, and sets a combining acute and Devanagari's vowel signs apart
    in its text); shy6 breaks into lines otherwise for its soft hyphens.
  - The corpus, 1156 documents under `'libreoffice'`, before and after:
    two change. WordWithAttachments.docx's "–" marked right to left in a
    left-to-right Russian line stands before its blank, at 12pt, as
    LibreOffice prints it, where Ream set the blank first and the dash
    after it; in indentation.docx, whose "." after "1955" is marked right to
    left, a few glyphs of that line move by at most 0.04pt. Under `'word'`
    and `'ream'`, and the 139 decks and sheets, no page changes.
- **Open:** under `'libreoffice'` a run's `w:rtl` now sets neither its
  characters' properties (f994d84) nor their order; a note's reference mark
  and a field's result are ordered as before, unmeasured against
  LibreOffice.

### A hairline with no advance is no glyph — 2026-12-21, reamkit 1.38.0 (v1 after the emoji face)

- **Change:** a character that takes room of its own (no mark, separator,
  control, format or private-use character) that a face maps to a glyph
  with no advance and less than a hundredth of an em of ink is one the face
  lacks, and is looked for in the next face. Carlito's ♩ is a bar 4 units of
  2048 wide with no advance: Ream drew it so, in Carlito and, by the
  fallback walk, in every Arial and Times New Roman run, and the page showed
  nothing; ♩ is now Noto Sans Symbols', 3.7pt wide at 12pt (our probe
  note1). Of the faces Ream fetches, no other glyph is touched: Noto
  Serif's ties ‿ ⁀ ⁔, Arimo's, Tinos' and Cousine's tone letters
  U+A717–A721, Cousine's Greek numeral signs and every other glyph with no
  advance that stands for such a character draw at least 0.1 em of ink
  over their neighbours, and stay. `withoutHairlines` in the TrueType
  parser, so the walk, the measure and the subset agree.
- **Skills:** `supply-fonts` — a character a face maps to a hairline with
  no advance is one it lacks.
- **Checks:**
  - `tests/hairline-glyph.test.ts`, both cases failing before: a built face
    with a hairline ♩, a tie, a mark, a separator and a letter, its cmap; ♩
    of a Calibri run drawn from the symbol face under `'ream'` and
    `'word'`, 6pt wide.
  - note1: ♩ in Calibri, Arial and Times New Roman drawn in Carlito's
    hairline, 0pt wide, before; in Noto Sans Symbols now; ♪ ♫ ♬ ♭ ♮ ♯ as
    before.
  - The corpus, 1156 documents under `'word'`, `'ream'` and
    `'libreoffice'` and 139 decks and sheets under `'word'` and `'ream'`,
    before and after: no page changes.
- **Open:** where Word for Mac draws ♩ is not measured.

### Noto Emoji for the emoji no other face draws — 2026-12-21, reamkit 1.38.0 (v1 after the ignorables)

- **Change:** an emoji none of the faces Ream fetches for other text draws
  (😀 🎉 🧡 🫠, the skin tones, a flag's letters, ✅ ❌ ✨) is set in Noto
  Emoji, Google's black-and-white emoji face (OFL-1.1), where it was the
  missing glyph of the run's face. The face is a new script key, `'emoji'`,
  fetched only for a document whose text holds one of 2425 such
  characters in 115 ranges (`src/core/fonts/emoji-gap.ts`, generated by
  `scripts/build-emoji-gap.ts` from the faces the remote provider serves:
  every `Extended_Pictographic`, `Emoji_Modifier` and `Regional_Indicator`
  character none of Noto Sans Symbols, Symbols 2 and Math, Arimo, Tinos,
  Cousine, Carlito, Caladea, Noto Serif and Noto Sans JP, SC and KR maps),
  and tried after every other face, so that 👍 and 🀄 stay Noto Sans Symbols
  2's. Wired against `@expo-google-fonts/noto-emoji` 0.4.8, whose
  `NotoEmoji_400Regular.ttf` is 886,572 bytes, sha256
  `24aaa2a20c9c06ffe9bf04284bfd1f14376a329d10122f902abe2770817eb504` by
  jsDelivr's listing.
- **Skills:** `supply-fonts` — an emoji none of the fetched faces draws is
  set in Noto Emoji, fetched only then and tried last.
- **Checks:**
  - `tests/emoji-face.test.ts`, four cases, each on a fetch that answers
    with Roboto or on built faces: which characters are in the table; the
    face asked for, its regular cut alone, by a sheet that holds 🎉 and not
    by one that holds ❤ and 👍; 😀 drawn from the emoji face and 👍 from the
    symbol face under `'ream'` and `'word'`, the emoji face first in the
    map.
  - The corpus lists, every part of each file, parsed: none of the 1295
    files holds a character of the table, so none fetches the face.
  - No test can download it: every test runs behind
    `tests/setup/no-emoji-download.ts`, which answers a request for the
    face through the global `fetch` with a 403 and fails the test that
    made it; the tests that render a 😀 pass their own fonts.
  - The corpus, 1156 documents under `'word'`, `'ream'` and
    `'libreoffice'` and 139 decks and sheets under `'word'` and `'ream'`,
    before and after: no page changes, and no face fetched.
- **Open:** the face itself is not yet on hand here, so no page has been
  drawn with it: a flag's two letters, a skin tone after an emoji the face
  draws and a family joined by U+200D may be joined by its ligatures or
  drawn part by part (the shaper applies `liga` and `clig` up to four
  glyphs, of one face); a skin tone after 👍, Noto Sans Symbols 2's, is
  drawn apart. How Word for Mac draws 😀 is not measured.

### A default-ignorable character no face has is not drawn — 2026-12-21, reamkit 1.38.0 (v1 after ce78df8)

- **Change:** a default-ignorable character (Unicode §5.21), the soft
  hyphen aside, that the face it falls to has no glyph for is neither drawn
  nor measured: the U+FE0F after ❤ ✔ ⚠ ☀, the tags of a subdivision flag,
  a word joiner, a Mongolian free variation selector. Each was drawn as the
  face's missing glyph, as wide as it: ❤️ in an Arial run was Noto Sans
  Symbols 2's heart and a 9pt box after it (our probe emo2, 42 rows of
  emoji in Arial, Calibri and Times New Roman: 42 boxes before, 36 now,
  every one an emoji no face Ream fetches has). In `shapeText`, so the
  layout, the measure and the PDF agree.
- **Skills:** `supply-fonts` — a default-ignorable character no face on hand
  draws takes no room.
- **Checks:**
  - `tests/opentype-layout.test.ts`, three cases more, two failing before:
    a variation selector, a tag pair, a word joiner and a Mongolian
    selector Roboto lacks leave "ab" as it was; the joiner and the soft
    hyphen it has, and an emoji it lacks, as before; ❤️ as wide as ❤.
  - The corpus, 1156 documents under `'word'`, `'ream'` and
    `'libreoffice'` and 139 decks and sheets under `'word'` and `'ream'`,
    before and after: no page changes.
- **Open:** the emoji themselves (😀 🎉 🧡, flags, skin tones, ZWJ
  families) and 𝄞 have no face among those Ream fetches, and are still
  missing glyphs; Noto Emoji for the emoji is next.

### A list's number set by the script its level writes — 2026-12-21, reamkit 1.38.0 (v1 after f3d5e5b)

- **Change:** Word for Mac sets a list's number by the script whose letters
  its level's `w:numFmt` writes, not by the letters its text shows. In a
  right-to-left paragraph the digits of an `arabicAlpha`, `arabicAbjad` or
  `thaiLetters` level's number are drawn in the ascii face whatever the
  mark's `w:lang w:bidi`, and of a `hebrew1` or `hebrew2` level's in the
  complex-script face whatever it: "3." and "3.س." of an Arabic level draw
  their "3" in Courier New under he-IL, where "3.س.45" of a decimal level
  draws "3" and "45" in Arial, and "3.ג." of a Hebrew level its "3" in Arial
  under no language. In a left-to-right paragraph an Arabic or Hebrew
  level's digits, signs and Latin letters are regular at the `w:sz`, under
  any mark: "3.س." a "3." and a "." in Courier New at 7pt, its "س" in Arial
  at 20, where "3.س.45" and "3.ب.12" of a decimal level are bold italic at
  20 under a mark marked `w:rtl`, at 7 under an unmarked one; a Thai level's
  number is set by its complex-script properties whole, "3.ค." in the
  complex-script face, regular at 20 (our probes lvq1, 60 rows, and lvq2,
  36, after lv1, 21.12). Ream set the digits' face by the language, and a
  number's signs regular at the Latin size wherever it held an Arabic or
  Hebrew letter. `Run.listMarkerLetters`, which numbering sets from the
  level's format, carries the script; `withWordListMarkers` sets the pieces
  by it and `withWordRtlNumbers` the digits' face.
- **Skills:** `supply-fonts` — a number is set by the script its level
  writes.
- **Checks:**
  - `tests/word-list-markers.test.ts`, four cases more, three failing on
    f3d5e5b: the digits' face of an Arabic level under he-IL and of a Hebrew
    level under no language, against a decimal level's; the cut and size of
    an Arabic and a Hebrew level's number in a left-to-right paragraph
    under a mark marked `w:rtl`, against a decimal level's holding an Arabic
    letter; a Thai level's number a run marked complex script; the same read
    again, and `'ream'` as before.
  - Against Word, each glyph's face, size and cut (`cmp-lnb2.py`): lv1 3 of
    69 rows off on f3d5e5b, none now; lvq1 21 of 60, none; lvq2 24 of 36,
    8, and those only by the zero-width U+200F Ream writes before a
    `hebrew2` number, which Word keeps out of its PDF's text. lnb1, lnb2,
    lnb3 and lv2 unchanged.
  - The corpus, 1156 documents under `'word'`, `'ream'` and
    `'libreoffice'` and 139 decks and sheets under `'word'` and `'ream'`,
    before and after: no page changes; none numbers with these formats in
    a right-to-left paragraph or under a mark marked `w:rtl`.
- **Open:** measured on these five formats; `thaiNumbers`, `thaiCounting`
  and the Hindi ones are left to the language (closed 2026-12-22, a Thai or
  Hindi level's number, above). Word draws a Thai level's
  digits and signs in Angsana New, which it puts in the place of a
  complex-script face that has no Thai; Ream draws them in that face's own
  stand-in.

### An empty paragraph's mark in its Latin form, as LibreOffice sets it — 2026-12-21, reamkit 1.38.0 (v1 after f994d84)

- **Change:** LibreOffice sets a paragraph mark by the script of its text,
  as it sets every character, and an empty paragraph has none: it takes the
  script of LibreOffice's own language, Latin for an English one, and the
  mark its `w:b`, `w:i`, `w:sz` and ascii face, marked `w:rtl` or `w:cs`
  or not, in a `w:bidi` paragraph or not. csm1's four empty paragraphs of a
  mark at 7pt with `w:szCs` 24 take 46.00pt in LibreOffice 26.8 in each of
  those, as unmarked (21.12); Word stands them at the `w:szCs`, 124.08 to
  124.32. Ream stood them at the `w:szCs` under every profile.
  `resolveMarkProperties` takes `byScript`, which the layout's empty line
  and mark line pass under `'libreoffice'`, and sets the mark in its Latin
  form (`withScriptType`).
- **Skills:** none.
- **Checks:**
  - `tests/libreoffice-script-type.test.ts`, two cases more, both failing on
    f994d84: the mark's size and cut marked `w:rtl`, `w:cs`, in a `w:bidi`
    paragraph and unmarked, under LibreOffice's rule and Word's; the line
    after it no lower than after an unmarked one under `'libreoffice'`.
  - csm1 under `'libreoffice'`: its six groups of empty paragraphs 46.00pt
    each, as in LibreOffice, where four stood 68.99 or 124.19. csm2 unchanged.
  - Corpus, f994d84 against the change: nothing changes under `'word'` or
    `'ream'`. Under `'libreoffice'` 3 of 1156 change, none in page count:
    fdo69649 and style-inheritance, whose four empty paragraphs of a mark
    marked `w:rtl` at 7pt between "Heading 9" and "Heading 10" stand
    Heading 10 13.6pt higher, 2.3pt from where LibreOffice sets it, 11.3
    before; tdf129659's empty `w:bidi` footnote separator 1.3pt shorter.
- **Open:** under a LibreOffice of another language an empty paragraph takes
  that language's script; Latin is taken.

### Each character in its own script, as LibreOffice sets it — 2026-12-21, reamkit 1.38.0 (v1 f8a36e5)

- **Change:** LibreOffice 26.8 sets each character of a Word document by the
  script it gives the character, not by its run's `w:rtl` or `w:cs`: a Latin
  letter in the ascii face (`w:hAnsi` unread) by `w:b`, `w:i` and `w:sz`, an
  East Asian one in the eastAsia face by the same, an Arabic, Hebrew, Thai or
  Devanagari one in the cs face by `w:bCs`, `w:iCs` and `w:szCs`. The class
  of a character comes from i18nutil's block table, then its Unicode
  script; a blank, a sign, a digit of no script, a combining mark is weak. A
  weak character takes the run's `w:hint` (eastAsia, cs), else is complex
  where it stands at a right-to-left level of the paragraph, else takes the
  type before it; a paragraph opens with its first strong one. `w:rtl` is
  read for neither: the levels come of the paragraph's direction alone. So
  "عربي 123" sets its blank and digits at `w:szCs` and "123 عربي" at `w:sz`,
  the ". " of "عربي. abc" is Latin, the "." of a `w:bidi` paragraph's
  "abc." complex, a `w:rtl` run's "ab" bold by `w:b` at `w:sz`, Courier
  New's "ЖЗИ é ü" with `w:hAnsi` Verdana Courier New (our probes cs1 and
  loscript1 to loscript4, and LibreOffice's scriptclass.cxx and
  scriptchangescanner.cxx, 21.12). Ream set every character of a run marked
  `w:rtl` or `w:cs` by its complex-script properties, and the others by the
  Latin ones, under `'libreoffice'` as under `'word'`.
  `libreOfficeScriptClass` (fonts/scripts.ts) holds the classes;
  `fontSlotOf` takes the profile and answers by them under `'libreoffice'`.
  `withLibreOfficeScriptTypes` (style-cascade/libreoffice-scripts.ts) cuts
  each run of a paragraph where the type changes, in the fill
  `flowAsTypeset` runs under `'libreoffice'`, and sets each piece's
  `scriptType`; the reader keeps the Latin cut and size of a run it sets by
  its complex-script ones as `latinForm`, which `withScriptType` gives back.
  The layout picks a typed piece's slot by its type.
- **Skills:** `supply-fonts` — a run marked `w:rtl` or `w:cs` is set by its
  complex-script properties in `'ream'` and `'word'`; `'libreoffice'` sets
  each character by its own script.
- **Checks:**
  - `tests/libreoffice-script-type.test.ts`, nine cases, eight failing on
    fee7401: the classes; the slot without `w:hAnsi`; the blank and digits
    after Arabic at `w:szCs`, before it at `w:sz`; the full stop after Arabic
    and in a `w:bidi` paragraph; a `w:rtl` run's Latin bold by `w:b`; an
    unmarked run's Arabic by `w:bCs`; a paragraph's leading blank; the
    weak characters of a run hinted eastAsia, cs and default; `'ream'` and
    `'word'` as before.
  - Against LibreOffice's PDFs, the class each character is set in (size,
    and face where the eastAsia face is Arial): loscript1b to loscript4b, 38
    of 57 lines off on fee7401, 5 now, and those in the characters
    LibreOffice's PDF maps its glyphs to (漢 for 字, 。 and １, U+FFFD for a
    vowel sign or a combining acute), not in class or size. cs1, each
    script's cut and size per paragraph: 40 of 60 off, none now. csm1's
    `w:rtl` "x" at `w:sz` 24 stands 41.40pt as in LibreOffice, 21.84 before.
  - Corpus, fee7401 against the change: nothing changes under `'word'` or
    `'ream'` (1156 Word documents, 139 decks and sheets). Under
    `'libreoffice'` 7 of 1156 change, none in page count: fdo43093b's "$" in
    Arial's stand-in and indentation's "." in Calibri's, as LibreOffice
    draws them; WordWithAttachments' "–" at 12pt where it was 10, as in
    LibreOffice; the blanks of tableCurrupt and fdo68787 that run hinted
    eastAsia in the eastAsia face, SimSun's half-width blank, where
    LibreOffice, lacking SimSun, draws its stand-in's; tdf103651 and
    tdf114734_commentFormating in comment text LibreOffice does not print.
- **Open:** Ream's levels under `'libreoffice'` still read `w:rtl`, as an
  embedding, where LibreOffice reads the paragraph's direction alone. A
  note's mark, a field's result and an object take the type of their first
  character, unmeasured; a list's number is set by `fontSlotOf` per
  character, not by the scanner. LibreOffice opens a paragraph of weak
  characters alone in the script of its own language: Latin is taken.

### Every emoji Word sets as one, an em wide — 2026-12-21, reamkit 1.38.0 (v1 3a975e5)

- **Change:** Word for Mac decides every emoji the way it decides the emoji
  arrows, by the stretch of emoji it stands in: the whole stretch goes to
  Apple Color Emoji where the run's face lacks any emoji of it or the
  character right after it, and stays in the face otherwise. That holds for
  the emoji a face has: Arial's ♥ ▪ ☺ ♀ ♠ ♣ ♦, Calibri's ▪ ▫, ™ and ‼.
  `♥☿`, `♥⌟`, `♥♥☿` and `☹♥` draw the ♥ as an emoji; `☿♥`, `⌟♥`, `♥ ☿`,
  `♥a☿` and a lone ♥ draw Arial's. © and ® stay in the face before anything
  (our probes pull1 and pull5, Arial, Calibri and Times New Roman, 20.12).
  What Word draws in Apple Color Emoji is an em wide, the emoji a face lacks
  (☹ ♨ ▶ ✔) as much as those it has. Ream kept a face's emoji in the face
  at its own width on its own line (Arimo's ♥ 7.13pt at 12pt, on Arial's
  13.80pt line), and drew a lacked one at its stand-in's width (Noto Sans
  Symbols' ☹ 9.55pt). `isWordEmoji` names the emoji: the arrows, ‼, and the
  characters `FALLBACK_RANGES` sends to Apple Color Emoji, which from U+2300
  to U+2BFF are Unicode's emoji. `wordEmojiStretches`, formerly
  `wordEmojiArrows`, takes every stretch of them and judges a character the
  face lacks by Word's listed holdings where they are listed; under
  `'word'` the run draws each emoji it returns an em wide on Apple Color
  Emoji's line. A run read out of a symbol face keeps its arrows-only rule.
- **Measured, not modelled:** once Word has drawn an emoji in a paragraph's
  stretch of one formatting, a character the face has, right after one Word
  drew in Segoe UI Symbol or Cambria Math, is drawn in that face too, where
  every code point between the two falls back to it: `♨♩♪♫` all Segoe UI
  Symbol after the ♨, `⌚⌜⌠⌡` and `♨∬∫` all Cambria Math, where `♩♪♫` and
  `⌜⌠⌡` draw Arial's ♪ ♫ ⌠ ⌡. It carries forward only, not over the emoji
  itself, a space or a letter, and not into a character of another range (♪
  after ⌜, ☻ after ♩ but after ☽; pull2 to pull5, 1545 pairs in pull4).
  Ream keeps such a character in the run's face: no stand-in it has comes
  nearer Word's width (Cambria Math's ⌠ is 14.73pt, Arimo's 7.25, Noto
  Sans Math's 5.66), and its line is the neighbour's already.
- **Skills:** none.
- **Checks:**
  - `tests/word-emoji-stretch.test.ts`, five cases, four failing on
    ccbf09f: the stretch rule over ♥ ▪ ☿ ⌟ ☹ a space and a letter; ™ and ‼
    among the emoji, © not; an Arial ♥ before ⌟ an em wide on the emoji line,
    after it at Arimo's width on Cambria Math's; a lacked ☹ an em wide; the
    ♥ kept under `'ream'`. `tests/emoji-arrows.test.ts` and
    `tests/symbol-line.test.ts` unchanged but for the name.
  - Against Word, the step between rows: pull1 (73 rows) 18 off by more than
    0.3pt to none, summed 22.62 to 8.44pt; pull5 5 to 2 (😀, which Ream has
    no face for, and `♨∬∫`, both off before); symfall1 3 to 2 (Calibri's
    `▪▫` before ▬); pull3 1 to 0; arrowctx1, arrows1, emoji1, zapf2,
    symfall2, formbox1 unchanged. Every emoji's advance in pull1 within
    0.03pt of Word's 12.00. The same on 3a975e5, where the change sits.
  - Corpus, ccbf09f against the change: nothing changes in either profile,
    and none of the 1128 .docx holds ™, ♥, ✔, ☑ or any other of these
    emoji in its text; the probes are the evidence.
- **Open:** Word reckons the stretch over the runs of one formatting, Ream
  over its run; an emoji beyond U+FFFF (😀) Ream draws as the face's
  missing glyph, which Word draws an em wide on Apple Color Emoji's line.
  Carlito maps ♩ (U+2669) to an empty glyph of no advance, so an Arial
  run's ♩, which falls back to it, is drawn as nothing.

### Stretches Word keeps apart — 2026-12-21, reamkit 1.38.0 (v1 e88a9ac)

- **Change:** Word for Mac lays out each stretch of a paragraph on its own
  and sets the stretches in the paragraph's order, as if the paragraph's own
  level stood between two of them. A stretch ends where the direction its
  runs state changes (`w:rtl`, a note's mark running as `wordNoteMarkRtl`
  says) and where a list's marker ends; a change of the language of `w:rtl`
  runs alone keeps them together. "אב 12" marked `w:rtl` and "ab" in a
  `w:bidi` paragraph are "ab 12 בא", where UAX #9 joins the number and the
  Latin at level 2, "12ab בא"; "ab אב" and "גד" marked `w:rtl` in a
  left-to-right paragraph are "ab באדג", not "ab דגבא"; "12" not marked
  between "גד" and "34" marked is "34 12 דג"; a list's "3.12.45", or a
  bullet that is a Latin letter, stands at a `w:bidi` line's start with its
  Latin label to its left, and a label not marked stays at the start before
  German text in a run marked `w:rtl`; "אב 12" under he-IL and "34 نص"
  under ar-SA are still read as one number, "1234" (our probes iso1 and
  iso2, 21 rows, 20–21.12, and lv1, lv2, lnb2, lnb3, shy12). Ream gave
  Word's stretches their levels but reordered a line by its levels alone,
  as UAX #9 does.
  `wordSegmentStretches` (core/bidi) gives each segment its stretch; under
  `'word'` the bidi tokenizer puts one shared `BidiStretch` (its index and
  the paragraph's level) on every token of a paragraph with more than one, a
  hyphenated word's pieces keep it, and `lineVisualOrder` sets the
  paragraph's level between two stretches. `lineReorders` sends a line of
  left-to-right stretches in a right-to-left paragraph down the per-token
  path of the PDF and SVG writers, and off the one-matrix one. LibreOffice
  and `'ream'` stay with UAX #9.
- **Skills:** none.
- **Checks:**
  - `tests/word-bidi-stretch-isolation.test.ts`, 21 cases, 16 failing on
    e88a9ac, each on Word's order under `'word'`: the iso1 and iso2 rows
    under `'word'` and `'ream'`, and a three-level number and an "o" bullet
    in a `w:bidi` list item.
  - Every probe with a Word PDF (192), each line's glyphs left to right
    against Word's: 100 lines off before, 16 after, none worse. iso1 6 to 0,
    iso2 9 to 0, lv1 16 to 0, lv2 10 to 0, lnb2 12 to 0, shy12 29 to 0,
    nf3 11 to 10, shy8 7 to 6, lnb3's four bullets as Word's. Left: nf3's
    mark before a run not marked (below), its yeh forms, shy8's breaks.
  - Corpus, e88a9ac against the change: nothing changes in either profile,
    in the 1156 Word documents (1135 `.docx`, 21 `.doc`) or the 139
    right-to-left decks and sheets. 25 lines of 6 documents (tdf87533_bidi,
    tdf118361_RTLfootnoteSeparator, tdf129659, indentation,
    WordWithAttachments, F13-word-number-formats.doc) hold more than one
    stretch, and keeping them apart moves nothing on any of them.
- **Closed by it:** a mark marked `w:rtl` alone between two runs not marked,
  in a right-to-left paragraph, splits them in Word (nf3 row 6, open in the
  entry on notes' marks): it is a stretch of its own.
- **Open:**
  - Where a mark ends a right-to-left stretch and a run not marked `w:rtl`
    follows it to the paragraph's end, Word sets that run inside the stretch
    (nf3 row 1, nf4 rows 1–4 and 8), as before. Closed 2026-12-22 (the
    runs after a note's mark, above).
  - Footnotes numbered again on each page (`w:numRestart w:val="eachPage"`,
    sprmSRncFtn 2) are read but count on through the document from 1. None
    of the corpus's 1114 readable `.docx` and 34 `.doc` (21 of the corpus,
    13 fixtures) sets it, in a section or in settings; 21 `.docx` are broken
    zips Ream cannot read either. Left open.

### A form checkbox drawn as Word draws it, at its own size — 2026-12-20, reamkit 1.38.0 (v1 aa4b13a)

- **Change:** Word for Mac draws a FORMCHECKBOX itself, not as a glyph: a
  square stroked 0.72pt in the run's colour, 1.08pt inside a cell as wide as
  the line of the run's face at the box's size is tall, standing on that
  line, and a ticked box crossed corner to corner, 0.48pt. The size is the
  `w:checkBox`'s `w:size`, else (`w:sizeAuto`, or neither) the run's: cells
  of 13.80pt for Times New Roman and Arial at 12pt, 14.65pt for Calibri,
  13.59pt for Courier New, 9.20pt at a `w:size` of 8pt and 34.50pt at 30pt,
  each line as tall as the face's at that size. It is underlined and
  highlighted with its run; its bold, italic and character spacing change
  nothing (our probes cb1 to cb3, 20.12). Ream drew a ☐ or ☒ of Noto Sans
  Symbols 2 at the run's size, 9.85pt wide at 12pt whatever `w:size` said.
  The parser reads `w:size` into `Run.formCheckBox` (`checked`, `sizePt`);
  under `'word'` the run plan measures the cell with the face's Word line
  and makes one text token of it that shows no text
  (`TextToken.formCheckBox`), which the PDF and SVG writers stroke
  (`formCheckBoxShapes`). The other profiles draw the ☐ as before.
- **Skills:** none.
- **Checks:**
  - `tests/word-form-checkbox.test.ts`, five cases, four failing on
    aa4b13a: `w:size` read in points; the cell's width and reach at the run's
    size and at `w:size`; a line holding a 20pt box as tall as one of 20pt
    text; the ☐ kept under `'ream'`; the SVG's square and diagonals in the
    run's red at 0.72 and 0.48pt, with no ☒.
  - cb1 (12 rows), cb2 (8) and cb3 (9) against Word (`read-cb.py`): every
    advance, square and baseline within Word's 0.24pt grid, a superscript
    box's full size and rise among them, but cb3's box raised by
    `w:position`. formbox1, the step between its 39 rows against Word's:
    summed error 40.67 to 3.92pt, 6 rows off by more than 0.3pt to none.
  - Corpus, aa4b13a against the change: the 5 of 1156 .docx and 139 .doc
    that hold a checkbox change under `'word'`, none under `'ream'`, no page
    count; their boxes drawn at Word's size and upright in italic runs,
    checkboxes.docx's text box as wide as its wider line.
- **Open:** Word makes a box raised by `w:position` taller by the raise
  (19.80pt for a 6pt raise at 12pt), which Ream does not (the rule: what
  stays open, above); .doc checkboxes are not read as fields.

### Small capitals as Word sets them — 2026-12-20, reamkit 1.38.0 (v1 d2bf31c)

- **Change:** Word for Mac sets a `w:smallCaps` run's letters that were lower
  case at four fifths of the run's size rounded to the nearest half point:
  7 at 9 pt, 9 at 11, 9.5 at 12, 10.5 at 13, 11 at 14 (Courier New's
  advances name the size; the PDF draws it on Word's grid of 0.24 pt, 9.6 for
  9.5). Every space of the run, U+0020 and the ideographic U+3000, is set
  small too, between two capitals as between small letters; a no-break, en
  or thin space keeps the run's size, as digits, punctuation and capitals
  do. A "ß" stays a "ß", small, where it was set "SS". The line the small
  letters stand on is as tall as the run's own size makes it: three lines of
  20 pt small capitals stand 22.66 pt apart, as plain capitals do (our probes
  sc1 to sc3, 20.12). Ream set them at four fifths exactly, its spaces at the
  run's size and its lines by the small size, as LibreOffice does, which the
  other profiles keep. Under `'word'` `displayCapsRuns` sets them so, and its
  small runs carry the run's size as their line's (`LaidRun.lineSizePt`).
- **Skills:** none.
- **Checks:**
  - `tests/word-small-caps.test.ts`, three cases, two failing on d2bf31c:
    "ab CD 1x" at 12 pt and "ab" at 11, "ß" beside a no-break space, under
    `'word'` and `'ream'`; the steps between lines of small capitals and of
    capitals.
  - sc1 (15 rows) and sc3 (5) against Word (`cmp-sc.py`, the advance of every
    glyph but the last): 0 and 1 rows differ, where 13 and 5 did; the one
    left is Cousine's thin space, wider than Courier New's.
  - Corpus, d2bf31c against the change: 8 of 1156 .docx and 139 .doc change
    under `'word'`, none under `'ream'`, no page count; their small capitals
    are set at the new size with small spaces, the lines of
    dml-groupshape-capitalization's and tdf75573_page1frame's as tall as the
    run, one line of the latter's frame breaking a word later, FDO77715's
    contents keeping their pages with fewer leader dots.
- **Open:** a soft hyphen in small capitals, which Word keeps optional, is
  read as before; `w:caps` and its "ß" were not measured.

### A right-to-left paragraph's "•" by its complex-script cut, and its number whole at a solidus — 2026-12-20, reamkit 1.38.0 (v1 9d0a55d)

- **Change:** in a right-to-left paragraph Word for Mac sets a bullet it
  draws as a run marked right to left, a "•", bold and leaning as `w:bCs`
  and `w:iCs` of the paragraph's style, its mark and its level say, the
  level's last, as it sets a number: Arial Bold leaning under a style or a
  mark stating both, upright and regular where the level or the mark turns
  them off (our probes lv1 and lv2, 20.12). Symbol's bullet and Courier New's
  "o" keep the Latin side and stay regular, and a left-to-right paragraph's
  bullets stay as their level alone says, a style's `w:b` reaching none of
  them. Ream set every bullet by its level alone (8c3fbb2), so a "•" under
  such a style or mark stood regular. A right-to-left paragraph's number
  keeps "/" a common separator, as UAX #9 has it: "%1/%2/%3" is drawn
  "3/12/45" whole, its "/" in Courier New with the digits, where a run's
  "17/12/2026" is split at it; Ream split the number "45/12/3". Multi-level
  numbers otherwise read as one-level ones do: "%1.%2.%3" is "3.12.45" whole,
  "%1-%2)" under ar-SA "(12-3", under he-IL "(3-12".
- **Skills:** none.
- **Checks:**
  - `tests/word-list-markers.test.ts`, two cases more, failing on 9d0a55d:
    a "•" under a mark stating `w:bCs` and `w:iCs`, and under a level turning
    them off; an "o", and a left-to-right paragraph's "•" under a mark marked
    `w:rtl`, regular; a three-level "%1/%2/%3" drawn "3/12/45" in the ascii
    face.
  - lv1 (69 rows) and lv2 (24) under `'word'` against Word (`cmp-lnb2.py`,
    the number's glyphs in drawn order): 3 rows of lv1 differ and none of
    lv2, where 8 and 2 did.
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`:
    no page changes.
- **Open:**
  - A right-to-left paragraph's number ending in a digit stands to the
    left of left-to-right text after it ("3.12.45" before "R|"), where Word
    sets it at the line's right: the stretches meet at level 2, and Ream's
    levels join them. Closed by the stretches set apart (113fa96): the 195
    lines of lv1, lv2, lnb1 and lnb2 stand in Word's order (22.12).
  - A number of a level of Arabic letters, "%1.%2." of arabicAlpha 12
    ("3.س."), draws its "3" in the ascii face under he-IL, and in a
    left-to-right paragraph under a mark marked `w:rtl` "3.س.45" is bold and
    italic at the complex-script size where "3.س." is regular at the Latin
    one: Word seems to read the number by what ends it. Not modelled.
    Closed: it reads it by the script its level writes (43becf8).

### A section's note numbering: its start and its restart — 2026-12-20, reamkit 1.38.0 (v1 494f9ea)

- **Change:** each section states the number its notes start at and where
  their count starts again: `w:numStart` and `w:numRestart` of its
  `w:footnotePr` and `w:endnotePr`, in a .doc sprmSNFtn (0x503F) and
  sprmSRncFtn (0x303C), sprmSNEdn (0x5041) and sprmSRncEdn (0x303E), as Word
  writes them. Word for Mac numbers a section that starts its count again at
  each section from its start, and gives a note in a section that runs on its
  start plus the numbered notes of its kind before it in the whole document,
  whatever sections between started again: a third section starting at 20
  after four footnotes, the second of them starting again at 10, prints 24
  and 25, its endnotes from 30 "xxxiv" and "xxxv". A start of 0 in Roman
  numerals prints nothing. It reads them from the section alone: the
  settings' `w:footnotePr` and `w:endnotePr` number nothing, their start,
  restart and numerals alike, nor a .doc's Dop nFtn and rncFtn, which Word
  writes as the first section's (our probes nst a–k, 11 documents, and Word's
  .doc of nstd with two copies patched by script, 20.12). Ream read neither
  start nor restart, and printed the notes in the settings' numerals where
  the last section named none: 12 of the 14 probes differed, 1 does now.
  `NoteCount` takes each section's `NoteNumbering`
  (`SectionProperties.footnoteNumberStart`, `footnoteNumberRestart`, the
  endnotes' likewise); the layout and the HTML writer number a note by the
  section its reference is in; the .docx writer writes them back.
- **Skills:** none.
- **Checks:**
  - `tests/footnotes.test.ts`, `tests/html-writer.test.ts` and
    `tests/doc-word-files.test.ts`, five cases failing on 494f9ea: nstd's
    three sections under settings that start at 7 each section, laid out and
    read and written; numerals named by the settings alone printed as Word's
    own; the HTML writer's notes after a section of none; a .doc's three
    SEPs of sprmSNFtn, sprmSRncFtn, sprmSNEdn and sprmSRncEdn.
  - nst a–k and the .docs against Word (`pdftotext`, body and notes in
    order).
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`:
    no page changes. Its one section starting its notes again,
    fdo77725's, has one footnote.
- **Open:**
  - A count started again on each page (`eachPage`, Rnc 2) starts at 1 on
    every page in Word, whatever the start (nste); Ream numbers the notes
    before laying the pages and runs the count on from 1. A second pass of
    the layout would number them by the page they land on.

### A note's mark and a page number in a right-to-left run — 2026-12-20, reamkit 1.38.0 (v1 ff9ecb3)

- **Change:** Word for Mac draws a note's mark in a run marked `w:rtl` or
  `w:cs` in the run's ascii face, in any language, at its complex-script
  size and cut: a footnote's "12" in Courier New where the run's cs font is
  Arial, under ar-SA and he-IL alike, in the text and in the note, a 13 pt
  superscript of `w:szCs` 40 and regular where `w:b` is on and `w:bCs` off.
  A `PAGE` or `NUMPAGES` field's digits are faced as the run's own: "56" in
  Courier New under ar-SA and none, in Arial under he-IL, in the text and in
  a footer. A mark's direction is what stands before it: right to left after
  a right-to-left stretch, whether or not its own run is marked `w:rtl`;
  elsewhere right to left only where its run is marked so in a right-to-left
  paragraph. So a mark marked `w:rtl` at the start of a left-to-right
  paragraph, or after "ab ", stands to the left of the right-to-left text
  after it, a mark not marked between "نص " and " نص" inside them, and in a
  right-to-left paragraph one not marked joins "ab " and " cd" (our probes
  nf1 to nf4, 72 lines, 20.12). Ream drew every such mark and page number in
  the cs face and set a mark as its own run said: 54 of the 72 lines differed,
  8 do now. Under `'word'` the fill marks a note's mark (`isWordNoteMark`) and
  a page number of European digits `europeanNumber` whole, and the layout's
  levels set a mark as `wordNoteMarkRtl` says (`BidiSegment.noteMark`).
- **Skills:** none.
- **Checks:**
  - `tests/word-rtl-numbers.test.ts`, two cases more, failing on ff9ecb3:
    a footnote's mark under he-IL in the text and in the note, and a `PAGE`
    field under ar-SA and he-IL, in their faces under `'word'` and `'ream'`;
    a mark at the start of a left-to-right paragraph, between two
    right-to-left runs, and in a right-to-left paragraph between "ab " and
    " cd", against plain digits there.
  - nf1 to nf4 under `'word'` against Word (`cmp-spans.py`, digits as one).
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`:
    two pages change under `'word'`, each a note's own mark in the note's
    text moved to its ascii face, where it stood: tdf118361's "1" from Tinos
    to Carlito (Calibri), tdf129659's endnote "1" from Arimo to the
    half-width Latin of the Mincho face Liberation Serif's Shift-JIS entry is
    set in, its "2" from Arimo to Tinos (David CLM).
- **Open:**
  - Where a mark ends a right-to-left stretch and a run not marked
    `w:rtl` follows it to the paragraph's end, Word sets that run inside the
    stretch too ("ab" of "نص " + mark + " ab" to the left of the mark); where
    a right-to-left run follows it, outside. Not modelled (nf4 rows 1–4, 8).
    Closed 2026-12-22 (the runs after a note's mark, above).
  - In a right-to-left paragraph a mark marked `w:rtl` alone between two
    runs not marked splits them in Word; Ream's levels join it to them, as
    before (nf3 row 6). Closed by the stretches set apart (113fa96).
  - A `w:fldSimple` `PAGE` result Word updates in the document's default
    font, not its run's; Ream keeps the run's (nf1 row 4). Measured
    2026-12-22: the paragraph style's (what stays open, above).
  - `w:numStart` of `w:footnotePr` and `w:endnotePr` is not read: Word
    numbers nf1's notes from 12 and 34, Ream from 1. Closed: a section's is
    read (9d0a55d), and nf1's notes are numbered as Word's.
  - Marks of the author's own (`w:customMarkFollows`) and marks in other
    numerals than decimal are not measured.

### A right-to-left stretch read anew where its runs' language changes — 2026-12-20, reamkit 1.38.0 (v1 85038f7)

- **Change:** Word for Mac reads a stretch of runs marked `w:rtl` anew
  where the complex-script language of its runs (`w:lang w:bidi`) changes,
  opening as the new language says and forgetting what came before (our
  probes ml1 and ml2, 33 rows, 20.12): "12-34" under ar-SA is drawn "34-12",
  as after an Arabic letter, after a run "ש " under he-IL, ar-EG or yi, and
  "12-34" after one under ar-SA or none; under he-IL "12-34" after a run
  "ع " under ar-SA or yi, "34-12" after one under he-IL. A change of tag
  alone counts (ar-SA to ar-EG, he-IL to yi), no language stated reads as
  ar-SA, and a number after a Latin letter of a run in another language is
  no longer the letter's (rule W7): "a" under ar-SA then "12-34" under ar-EG
  is drawn "34-a12", its digits in the ascii face. Ream read a stretch by
  its first run's language whole: 16 of ml1's 18 rows were drawn otherwise.
  Under `'word'` a right-to-left stretch now ends where the language changes
  (`wordSameRtlStretch`), in the layout's levels (`segmentLevels`) and in the
  Word fill's split of its numbers (`withWordRtlNumbers`).
- **Skills:** none.
- **Checks:**
  - `tests/word-rtl-numbers.test.ts`, one case more, failing on 85038f7: the
    order of "ש " and "12-34" under he-IL and ar-SA, ar-EG and ar-SA, ar-SA
    twice, none and ar-SA, of "ع " and "12-34" under yi and he-IL, he-IL
    twice; under `'embedding'` as before; and "a" under ar-SA then "12" under
    ar-EG in the ascii face.
  - ml1 and ml2 under `'word'` against Word (`cmp-cd.py`): 33 rows, none
    differ now; cd1 to cd4 as before.
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`:
    no page changes; none changes language inside a stretch of runs marked
    `w:rtl`.
- **Open:** a language change inside a stretch of runs marked `w:cs` but
  not `w:rtl`, and between a right-to-left paragraph's runs not marked, are
  not measured.

### A right-to-left run's fullwidth digits, in its East Asian face — 2026-12-20, reamkit 1.38.0 (v1 after dc0a102)

- **Change:** Word for Mac draws the fullwidth digits of a number of a run
  marked `w:rtl`, "１２３", in the run's East Asian face, where the rest of the
  run is in its complex-script one: MS Gothic in our probe cd2 (20.12), whose
  run names Courier New, Verdana and Arial and no East Asian font, at the
  complex-script size. Ream drew them in the complex-script face: the slot of
  a run marked `w:rtl` was `cs` for every character (`fontSlotOf`). Under
  `'word'` the Word fill now splits such digits off as it splits a European
  number (`withWordRtlNumbers`), into a run of their own marked
  `eastAsianNumber`, which the layout draws and stands on the line of its
  eastAsia slot (`wordSlotOf`, `wordFamilyOf`), as for a run not marked; the
  same conditions hold: a number as the bidi rules read the stretch, in a
  language whose European digits Word sets apart, in a run that may be split.
- **Skills:** none: `supply-fonts` names the European digits' face, not
  this.
- **Checks:**
  - `tests/word-rtl-numbers.test.ts`, one case more, failing on dc0a102:
    "ب １２３ 45" in a run marked `w:rtl` in Arabic, cut into the fullwidth
    number marked for the East Asian face and the European one for the
    ascii face, unsplit under `'ream'`, typeset twice the same.
  - cd2 under `'word'`: "１２３" drawn in Ream's East Asian face at 12 pt,
    Word's MS Gothic at 12; the other 32 rows as before.
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`:
    no page changes; none holds fullwidth digits in a run marked `w:rtl`.
- **Open:**
  - The rest of a run marked `w:rtl` that Word may set in its East Asian
    face — Han, Kana, Hangul, fullwidth letters and signs — is not measured,
    nor fullwidth digits under Hebrew or Yiddish, after a Latin letter, or in
    a run marked `w:cs` alone.

### A left-to-right paragraph's list number under a mark or level marked right to left — 2026-12-20, reamkit 1.38.0 (v1 after 8c3fbb2)

- **Change:** under `'word'` a left-to-right paragraph's list number is set
  as Word for Mac sets it where its mark or its level is marked right to left
  or complex script, or where it holds an Arabic or Hebrew letter (our probes
  lnb1 and lnb2, 49 rows of a left-to-right paragraph, 20.12). Word takes the
  number's size by the paragraph mark's `w:rtl` or `w:cs`, its bold and
  italic by the level's:
  - Under a mark marked `w:rtl` or `w:cs`, "1." is set left to right in the
    ascii face, bold and italic by `w:b` and `w:i`, at the `w:szCs` size: in
    Courier New bold italic at 20 pt under a mark of 7 pt with a `w:szCs` of
    20; so are "A.", "i.", "1)", "1-" and "(1)". Ream set it as a run marked
    right to left, regular, in the complex-script face, drawn ".1".
  - Under a level marked `w:rtl`, regular at 7 pt, in Courier New.
  - An Arabic or Hebrew letter of it, of `arabicAlpha` or `hebrew1`, is set
    by its complex-script properties, as a run marked right to left, under
    any mark, regular at 20 pt in Arial; the signs beside it, "." and ")",
    regular at the Latin size in the ascii face, Courier New at 7 pt, 7 under
    a mark marked `w:rtl` too. Ream set the letter bold and italic at 7.
  - A bullet in a symbol face or of a Latin letter stands at the Latin size
    under a mark marked `w:rtl`, Symbol's and Courier New's "o" at 7 pt;
    another at the mark's, a "•" in Verdana at 20. Ream set them at 20, in
    the complex-script face.
  The numbering keeps on the marker's run which of the mark and the level is
  marked (`Run.listMarkerLatin.mark` and `.level`), and `withWordListMarkers`
  cuts and sets the pieces; in a right-to-left paragraph a Latin letter of a
  number takes the same rule, unchanged where the probes measured it.
- **Skills:** `supply-fonts`: a left-to-right paragraph's number under a mark
  marked right to left is set left to right, bold and italic by `w:b` and
  `w:i`, at the `w:szCs` size.
- **Checks:**
  - `tests/word-list-markers.test.ts`, one case more, failing on 8c3fbb2:
    the number under a mark marked `w:rtl` and one marked `w:cs`, its face as
    laid out, under a level marked `w:rtl`, an Arabic letter's under a plain
    mark and one marked `w:rtl`, a Hebrew letter's between brackets, and the
    bullets under a mark marked `w:rtl`; four more typeset twice the same.
  - lnb1, lnb2 and lnb3 under `'word'` against Word (`cmp-lnb.py`): of the 49
    rows of a left-to-right paragraph 24 differed on 8c3fbb2, none now, but
    for Symbol's italic, drawn in Arimo's italic where Word leans Symbol; lnb2
    matches Word in all its 66 rows. The zero-width non-joiner Ream sets after
    an Arabic letter of a number goes with the letter.
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`,
    against 8c3fbb2's Word code: no page drawn otherwise. One `.doc`,
    F13-word-number-formats, changes on page 9 only where it draws the
    zero-width non-joiner after an Arabic letter of a number, now with the
    letter, its pixels the same; five `.docx` change their bytes, not their
    pages, under `'ream'` as under `'word'`, by v1's slide commits.
- **Open:**
  - A level marked `w:cs`, and one marked `w:rtl` under a mark marked so,
    follow the rule unmeasured; so does a level marked `w:rtl` with a bullet,
    and a number of a right-to-left paragraph under a level marked `w:rtl`.
  - The signs beside an Arabic or Hebrew letter take `w:bCs` and `w:iCs`
    unmeasured: regular in every probe.

### A right-to-left paragraph's mark and list number, and a bullet's bold — 2026-12-20, reamkit 1.38.0 (v1 after 327c36f)

- **Change:** Word for Mac sets a list's marker and a right-to-left
  paragraph's mark otherwise than Ream did (our probes csm1 and lnb1 to lnb3,
  122 rows of numbers and bullets, 20.12):
  - **The mark.** An empty paragraph that is right to left (§17.3.1.6
    `w:bidi`) stands at its mark's `w:szCs`, as one whose mark is marked
    `w:rtl` or `w:cs`, whether or not the mark is: four of a mark of 7 pt and
    `w:szCs` 24 take 124.08 pt in Word, 46.00 in Ream before, 124.19 now. Its
    runs keep their `w:sz` (csm2). `resolveMarkProperties` resolves a mark so,
    and the layout stands an empty paragraph on it, in every profile, as it
    stands a mark marked `w:rtl`; LibreOffice stands every empty mark at its
    `w:sz`, however marked (46.00 in all six groups of csm1).
  - **The number.** Under `'word'`, a right-to-left paragraph's number is a
    run marked right to left of its own, at the line's start: set by its
    complex-script properties, bold, italic and at the size `w:bCs`, `w:iCs`
    and `w:szCs` give (the mark's, the level's over them), italic leaning as
    such a run's, drawn right to left, "1." as ".1" before a Latin label, its
    European digits in the ascii face as a right-to-left run's (unless its
    `w:lang w:bidi` is Hebrew or Yiddish) and the rest in the complex-script
    face. A Latin letter of it, of a roman numeral or an alphabet's number,
    keeps the Latin side: "A." under a mark bold and italic at 7 pt with
    `w:szCs` 20 is an "A" in Courier New bold italic at 7 pt and a "." in
    Arial at 20; under a mark marked `w:rtl` or `w:cs`, which the cascade
    sets by its complex-script properties, the "A" is bold italic at 20 pt,
    by the Latin bold and italic at the complex-script size. The numbering
    keeps the marker's Latin form on its run (`Run.listMarkerLatin`) for it.
    Ream set the number by the mark's Latin properties in the
    face of its slot, and ordered it with the text after it, so it stood
    after a Latin label: "1.R9|" where Word draws "R9|.1". `withWordListMarkers`
    in the Word fill cuts a right-to-left paragraph's marker so, the numbers'
    split (`withWordRtlNumbers`) now reaches a list's number, and the layout
    reads a marker as a stretch of its own (`BidiSegment.marker`).
  - **Bullets.** Word sets a bullet bold and italic as its level's own `w:rPr`
    states, and never as the paragraph mark: a mark bold and italic leaves
    Symbol's, Verdana's and Courier New's bullets upright and regular, a level
    that states both sets them bold italic (lnb3). A number keeps the mark's.
    Ream set a bullet in the mark's. The numbering now writes what the level
    states on the bullet's run (`Run.listMarkerForm`), and under `'word'` a
    bullet is set by that alone; LibreOffice sets it in the mark's, as Ream
    still does under the other profiles. In a right-to-left paragraph a bullet
    in a symbol face or of a Latin letter keeps the Latin side, at `w:sz`
    under any mark (Symbol's bullet, Courier New's "o"), another is set as
    the number is ("•" in the complex-script face at `w:szCs`).
- **Skills:** `supply-fonts`: under `'word'` a right-to-left paragraph's list
  number is set as a run marked right to left, and a bullet is bold and
  italic only as its level states.
- **Checks:**
  - `tests/word-list-markers.test.ts`, 7 cases, 6 failing on 327c36f, all
    but each typeset twice the same: the number of a right-to-left paragraph
    as typeset, by the mark
    and by the level's `w:bCs` and `w:iCs`, and not under `'ream'` nor in a
    left-to-right paragraph; its order and faces as laid out, under an Arabic
    or no language and under Hebrew; a Latin letter of it under a plain
    mark, a `w:rtl` one and a `w:cs` one; a bullet's bold and italic by its level and not its
    mark, the mark's under `'ream'`; a right-to-left paragraph's bullets by
    their code; each typeset twice the same; an empty right-to-left
    paragraph's mark at its `w:szCs`, the paragraph after it lower.
  - lnb1, lnb2 and lnb3 under `'word'`, the face, size, cut, lean and order
    of every glyph of each number and bullet against Word's
    (`.git/wip-wsym/rd/cmp-lnb.py`): of the 73 rows of a right-to-left
    paragraph, 57 differed on 327c36f and none now, but for how the
    stand-ins fake a cut (Noto Sans Arabic's bold, drawn twice, and Symbol's
    italic, drawn in Arimo's italic where Word leans Symbol). Of the 49 rows
    of a left-to-right paragraph 30 differed and 24 do now, every one a
    number or bullet under a mark marked `w:rtl` or `w:cs`, or an Arabic or
    Hebrew letter of a number (see Open). csm1: the right-to-left
    paragraph's four empty marks 124.19 pt to Word's 124.08, the rest as
    before.
  - The corpus, 1156 `.docx` and 139 `.doc` under `'word'` and `'ream'`,
    every changed page looked at: under `'word'` 9 files changed, none of
    the `.doc`. Bullets that took the mark's bold or italic are regular
    (fdo76098, fdo78420, lvlPicBulletId, rhbz988516, tdf102466,
    tdf123636_newlinePageBreak2, form_footnotes), as Word sets them;
    tdf87533_bidi's Symbol bullets, in a right-to-left paragraph, are drawn
    in Symbol, not the complex-script face, their lines lower by Symbol's
    taller line; tdf129659's footnote separator, in a right-to-left Normal,
    stands on its mark at the `w:szCs` of 12 pt, not the 10 of its `w:sz`,
    the notes 1.2 pt lower, under `'ream'` too, its only change.
- **Open:**
  - A left-to-right paragraph's number under a mark marked `w:rtl` or
    `w:cs`: Word sets it left to right in the ascii face, bold and italic by
    `w:b` and `w:i` at the `w:szCs` size ("1." bold italic Courier New at
    20 pt), Ream as a right-to-left run. An Arabic or Hebrew letter of a
    left-to-right paragraph's number is at its `w:szCs` and regular in
    Word, and a "." after it regular at `w:sz` in the ascii face.
  - LibreOffice stands every empty mark at its `w:sz`: under `'libreoffice'`
    with its per-letter rule.

### A right-to-left run's European numbers, read and drawn as Word does — 2026-12-20, reamkit 1.38.0 (v1 after 4aec547)

- **Change:** Word for Mac reads and draws the European numbers of a run
  marked `w:rtl` by the run's complex-script language (§17.3.2.20
  `w:lang @w:bidi`, a .doc's `sprmCLidBi`), which Ream did not read (our
  probes cd1 to cd4, 113 rows, 20.12). Under `'word'`:

  - **Order.** A stretch of right-to-left runs whose first run's language is
    Arabic, or not stated, opens as after an Arabic letter, so a European
    number before any letter of it is an Arabic one (rule W2 of UAX #9),
    which neither a sign beside it nor a plus or minus between keeps whole:
    Word draws "4-5" "5-4", "50%" "%50" and "$50" "50$" under ar-SA, ar-EG
    and no language. Under he-IL, yi, fa-IR, ur-PK, ps-AF, syr-SY, dv-MV,
    ug-CN, ckb-IQ, en-US and fr-FR it draws them whole, as it does after a
    Hebrew letter under any. A no-break space is a plain neutral in such a
    stretch, as the solidus already was: "1 2" is drawn "2 1". Ream read
    every stretch as opening after a Hebrew letter, and kept them all whole.
    `wordRtlStretch` in `segments.ts` reads a stretch so for
    `segmentLevels`, and the layout hands each segment its run's language.
  - **Face.** Word draws such a number in the run's ascii face, where the
    rest of the run is in its complex-script one: its digits, and the signs
    the bidi rules keep whole with them (a colon, a full stop or a comma
    between two digits, ٫ and ٬; after a Hebrew letter a plus between, and a
    $, #, %, ‰ or ° beside), all but a hyphen-minus, which Word keeps whole
    in "ש 1-2" and draws in the complex-script face. Not under Hebrew or
    Yiddish; not after a Latin letter of the stretch, whose such a number is
    (rule W7: "a 123" and "a1b2c3" are Arial's whole); not Arabic-Indic or
    superscript digits, nor the blanks between numbers. A run marked `w:cs`
    alone keeps its digits in the complex-script face, fullwidth ones go to
    the East Asian one. Ream set them all in the complex-script face. The
    Word fill now splits a run marked `w:rtl` where its numbers stand
    (`withWordRtlNumbers`), each number a run of its own marked
    `europeanNumber`, which the layout sets in its ascii slot (`wordSlotOf`)
    and on that face's line (`wordFamilyOf`). A run that is more than its
    text (a note's mark, a field, a list marker, a picture, a comment's
    anchor) is not split.

  The language is read in every profile (`RunProperties.bidiLang`) and
  written back; the .doc's language table gains Yiddish, Syriac, Dhivehi,
  Uyghur and Kurdish, which would read as unstated, and so as Arabic.
- **Skills:** `supply-fonts`: under `'word'` the European numbers of a run
  marked `w:rtl` are drawn in its ascii face, unless its `w:lang w:bidi` is
  Hebrew or Yiddish.
- **Checks:**
  - `tests/word-rtl-numbers.test.ts`, 8 cases, all failing on 4aec547 but the
    one that guards what keeps: the language read from a .docx and a .doc;
    the order under Arabic, no, Hebrew and Persian languages, after a Hebrew
    letter, through a separator, under `'embedding'`; a no-break space; the
    layout's levels by the run's language; the face of digits, of a number
    whole, and of the signs it keeps; the complex-script face under Hebrew
    and Yiddish, after a Latin letter, and under `'ream'`; a .doc's, by
    `sprmCLidBi`; the split, under `'word'` alone, read again unchanged.
  - cd1 to cd4 under `'word'`, the face (the ascii slot's or another) and
    the order of every glyph against Word's: 74 rows differed, two now,
    "1٫2" and "3٬4", whose separators Ream sets in the ascii slot as Word
    does but Cousine, Courier New's stand-in, lacks, so Noto Sans Arabic
    draws them.
  - The related test files (bidi, fonts, Word and .doc readers, cascade):
    65 files, 998 tests, pass.
  - Corpus (1156 `.docx` and `.doc`, 139 sheets and decks) against 4aec547,
    both profiles: no page count moved, nothing under `'ream'`, no sheet or
    deck. Two documents changed under `'word'`, each page looked at:
    - FDO76312: the subtitle "2013", a run marked `w:rtl` under the defaults'
      ar-SA, in the ascii slot's Cambria (Caladea) where it stood in the
      complex-script slot's Arial;
    - tdf87533_bidi: the numbers of "1-" and "2-", bold runs marked `w:rtl`
      under ar-IQ, in the ascii slot's Calibri; their lines stand on that
      face's too, and the page's baselines move down 0.3 to 2.4 pt.
- **Open:**
  - East Asian text in a run marked `w:rtl`: Word sets fullwidth digits in
    the East Asian slot (MS Gothic in cd2), Ream in the complex-script one
    (`fontSlotOf` sets such a run in `cs` whole); the rest of it is not
    measured.
  - A stretch whose runs are in different languages: its first run's
    decides how it opens, measured only on stretches of one language.
  - A note's mark or a field's number in a run marked `w:rtl` is not split,
    and how Word draws its digits is not measured.

### A right-to-left run set by its complex-script properties — 2026-12-20, reamkit 1.38.0 (v1 after 7762caf)

- **Change:** Word sets a run marked right to left or complex script
  (`w:rtl`, `w:cs`) bold, italic and at the size its complex-script
  properties give (§17.3.2.2 `w:bCs`, §17.3.2.17 `w:iCs`, §17.3.2.39
  `w:szCs`), every character of it, its Latin and its digits as well as its
  Arabic and Hebrew, and its `w:b`, `w:i` and `w:sz` play no part. A run
  marked neither is set by `w:b`, `w:i` and `w:sz`, its Arabic and Hebrew
  too (our probe cs1, 60 rows, Word for Mac, 20.12). An unstated `w:bCs` or
  `w:iCs` is off at every layer: a paragraph style's `w:b` leaves such a run
  regular, its `w:bCs` sets it bold, and `w:b` with `w:bCs="0"` is regular.
  An unstated `w:szCs` is 10 pt whatever `w:sz` says, the run's, a style's
  or the defaults', and 12 pt in a package that writes no `w:rPrDefault`
  (cs2a, cs2b, cs2c). Ream read none of the three: a right-to-left run took
  `w:b`, `w:i` and `w:sz`, so a document that states `w:sz` alone set its
  Arabic at that size, and one that sizes it by `w:szCs` set it at the Latin
  size. The cascade now carries `boldCs`, `italicCs` and `fontSizeCsPt`;
  `withComplexScriptForm` in `resolver.ts` sets a run marked `rtl` or
  `complexScript` in them; the .docx reader reads the three elements, the
  .doc reader `sprmCFBoldBi`, `sprmCFItalicBi` and `sprmCHpsBi` (20
  half-points unstated, as `sprmCHps`). The Word readers state the
  unstated size at the root of their cascade, so a run of any other source,
  which states none, keeps its own; it holds in every profile, as
  LibreOffice sets the three packages' Arabic alike. LibreOffice goes by
  the letters instead of the run: an Arabic or Hebrew letter takes the
  complex-script properties whatever its run says, a Latin one `w:b`, `w:i`
  and `w:sz` in a `w:rtl` run too (cs1). That rule is not followed under
  `'libreoffice'`; the two agree on the Arabic of a right-to-left run.

  Under `'word'`, Word draws the italic of a run marked `w:rtl` in the run's
  upright faces, leaning by 0.34 (0.3398 in every slanted span of cs1, the
  Arabic, which no italic cut of Arial, Times New Roman or Courier New has,
  and the Latin and the digits, which they have), where Ream set the
  italic face, or slanted a face without one by its faked italic's 0.2126.
  A run marked `w:cs` alone is set in its italic faces, as one marked
  neither. `withWordDefaultFont` sets such a run upright with
  `italicShear` 0.34, the tokenizer leans each face that draws it
  (`SyntheticFace.shear`), and the PDF and the SVG draw that shear
  (`italicShear` in `line-paint.ts`).
- **Skills:** `supply-fonts`: a run marked `w:rtl` or `w:cs` is set by its
  complex-script properties, 10 pt unstated, and under `'word'` its italic
  is its upright faces leaning.
- **Checks:**
  - `tests/complex-script-properties.test.ts`, 9 cases, all failing on
    3cfdb05 but the two that guard what keeps:
    `w:bCs`, `w:iCs` and `w:szCs` at every layer (run, character style,
    paragraph style, defaults) over `w:b`, `w:i` and `w:sz` in a run marked
    `w:rtl` or `w:cs`, none of them in a run marked neither; the unstated
    size under an empty, a stated and no `w:rPrDefault`, and with no styles
    part; under `'word'`, which fills only an unstated `w:sz`; a resolved run
    resolving to itself and written back as it is set; a right-to-left run
    of another source keeping its own bold and size; the .doc's
    `sprmCFBoldBi`, `sprmCFItalicBi` and `sprmCHpsBi`; the lean, as run
    properties under `'word'` and `'ream'` and as the PDF's and the SVG's
    text matrix. Two older tests set Arabic and Devanagari in runs marked
    `w:rtl` and `w:cs` at `w:sz` 22 with no `w:szCs`, in a package with no
    `w:rPrDefault`: they now state `w:szCs` 22, as the size they measure
    the faces at is now 12 pt otherwise; the parsed defaults now carry the
    10 pt.
  - cs1 (60 rows: `w:b`, `w:bCs`, `w:i`, `w:iCs` and `w:sz` 10 with
    `w:szCs` 18, over Arabic, Latin, Hebrew, digits and a mixed run, in runs
    marked `w:rtl`, `w:cs` and neither) under `'word'`, bold, italic and size
    against Word's: 41 rows differed, none now. Two rows still differ in
    what is drawn, an italic Arabic in a run marked neither or `w:cs`
    alone, which Word draws as boxes in the italic face: a difference kept
    on purpose, Ream drawing the letters, as the boxes are Word's want of
    glyphs, not its layout. The 15 leaning
    spans lean as Word's, 0.34 to its 0.3398. cs2a, cs2b and cs2c (14 rows
    each: the unstated `w:szCs` under `w:sz` in the run, a character style
    and the defaults, and `w:bCs` in a paragraph style): every row as Word's,
    10, 10 and 12 pt. The same probes saved by Word as .doc and read by Ream:
    every row as Word's.
  - csm1, empty paragraphs between reference lines: four marks of 7 pt
    marked `w:rtl` take 68.88 pt in Word, 68.99 now, 46.00 before; with
    `w:szCs` 48, 124.32 in Word, 124.19 now; marked `w:cs` the same; a mark
    marked neither keeps its `w:sz`. A paragraph of text is not raised by its
    mark's size.
  - Corpus (1156 `.docx` and `.doc`, 139 sheets and decks) against 3cfdb05,
    both profiles: no page count moved, no sheet or deck changed. Five
    documents changed under `'word'`, four under `'ream'`, each page looked
    at:
    - FDO76312: the subtitle "2013", a run marked `w:rtl` of `w:sz` 32 and
      `w:szCs` 40, at 20 pt, not 16;
    - fdo69649 and style-inheritance, page 12: four empty paragraphs under
      Headings 9 and 10, their marks `w:rtl` at 7 pt with no `w:szCs`,
      stand at 10 pt, so the headings below them move down about 14 pt;
    - WordWithAttachments: "– придут и уйдут." of a Russian line, runs
      marked `w:rtl` with `w:szCs` 20, at 10 pt beside its 12 pt words;
    - table-ltr, under `'word'` only: its italic cells marked `w:rtl` drawn
      in the upright bold face, leaning.
- **Open:**
  - LibreOffice's rule under `'libreoffice'`: it goes by the letter for the
    face as well as for these properties (a Latin letter of a `w:rtl` run in
    the ASCII slot's face, an Arabic one of an unmarked run in the
    complex-script slot's), and a digit with no strong letter before it takes
    the Latin side; following it moves `fontSlotOf`, which every profile
    shares.
  - The mark of a `w:bidi` paragraph that is not marked `w:rtl` takes the
    complex-script size in Word too (csm1: 124.08 pt where Ream keeps
    46.00), its runs do not (csm2); a list number takes its properties from
    the mark, which has not been measured.
  - Word draws the digits of a run marked `w:rtl` in the ASCII slot's face
    (Courier New in cs1), at the complex-script size; Ream draws them in the
    complex-script face.

### A run's Arabic at the width of the face it names — 2026-12-20, reamkit 1.38.0 (v1 after 8a4ae07)

- **Change:** Word draws a run's Arabic in the face the run names, joined, at
  that face's own widths. Each line of our probe arw1 (one sentence in
  Arial, Times New Roman and Courier New, at every cut) stands within
  0.07 pt of those faces' shaped advances (Word for Mac's `DFonts` and the
  system's Courier New, 20.12). Word lays the line out at 14 pt, though its
  PDF draws the glyphs at 13.92, its 1/300 inch grid. The metric twins
  have no Arabic, so Ream draws it in Noto Sans Arabic, whose one cut ran
  about a fifth wider than Arial's letters and narrower than Courier New's:
  Arial's line of arw1 was 19 % too long and Courier New's 10 % short. Where a run's slot names Arial,
  Times New Roman or Courier New and the Arabic face draws the character,
  the Arabic blocks (U+0600–06FF, 0750–077F, 08A0–08FF, FB50–FDFF,
  FE70–FEFF) are now scaled by one factor per cut, by the cut the run is
  drawn in (`scriptFaceWidthScale` in `remote-fonts.ts`). It applies in
  every profile, as the Hebrew factors do.

  Each factor is the face's width over Noto's, each word shaped by Ream's
  own shaper in both and summed over running Arabic: the strings of the
  system's and Word's Arabic localisations, 632 249 letters, each half
  within 0.4 % of the whole (`.git/wip-wsym/ratio-ar.mts`). Arial 0.790
  upright and 0.807 bold; Times New Roman draws Arial's Arabic letters, so
  the same; Courier New 1.283 in every cut. Word draws an italic run's
  Arabic in the upright face, slanted, at its widths: the italic cuts have
  no Arabic. The corpus's own Arabic (675 letters in three documents) gives
  0.798, 0.814 and 1.299. No per-glyph table.
- **Skills:** `supply-fonts`: its list of stand-ins set at their faces' own
  widths now names the Arabic of Times New Roman, Arial and Courier New.
- **Checks:**
  - `tests/arabic-width-scale.test.ts`, 11 cases, every one failing on
    dacffc6: the factors; Arial, Times New Roman and Courier New Arabic at
    them, in 3 profiles; bold at the bold factor and italic at the upright's;
    a joined word scaled as joined; Latin beside it and Calibri's Arabic
    left alone; under `'word'`, a run without `w:rtl` takes its Latin slot's
    face (Courier New), as Word does.
  - arw1 under `'word'`, line widths against Word's, before then now: Arial
    251.17 then 204.96 to Word's 210.55, bold 251.17 then 208.70 to 208.32,
    Times New Roman 248.05 then 201.84 to 207.39; Courier New 287.26 then
    349.54 to 319.18. The sentence is heavier in wide letters (ص ط ع س) than
    running Arabic: its own ratios are 0.816 and 1.145, where six ordinary
    sentences give Arial 0.767 to 0.828 and Courier New 1.266 to 1.363, which
    one factor per cut cannot follow line by line. The PDF and the SVG
    draw the Arabic at the factor (`Tz`, the glyph matrix). Baselines as
    Word's within 0.1 pt on Arial's rows.
  - arw2, six ordinary sentences of our own in each face, upright and
    bold, through Word: the mean error of Ream's line against Word's, before
    then now (mean of the absolute errors after it): Arial +23.2 % then
    0.0 % (1.6 %), bold +20.4 % then -0.4 % (1.9 %); Times New Roman +23.5 %
    then 0.0 % (1.6 %), bold +20.7 % then -0.4 % (1.9 %); Courier New
    -20.7 % then -2.8 % (3.2 %). Over both probes every face is nearer
    Word, Courier New's absolute error 15.4 % then 6.4 %, so each keeps its
    factor (`.git/wip-wsym/rd/arw-cmp.py`).
  - Corpus (1156 `.docx` and `.doc`, 139 sheets and decks) against dacffc6,
    both profiles: no page count moved, no sheet or deck changed. Four
    documents changed, each page looked at:
    - tdf87533_bidi: under `'word'` every Arabic paragraph is narrower (its
      Arial items, and the rest in Times New Roman, Word's complex-script
      default), the first heading's "تشغيله" back on its first line and the
      last item on two lines, not three; under `'ream'` only the Arial items;
    - tdf119143 and tdf118361: the Arial Arabic line, and the footnote,
      narrower;
    - F13-word-number-formats.doc, page 9: the Arabic list numbers in Times
      New Roman narrower, the items at their tabs.
- **Open:**
  - A `w:rtl` run takes `w:bCs`, `w:iCs` and `w:szCs`, and Word ignores
    `w:b`, `w:i` and `w:sz` for it (arw1: `w:b` alone draws regular, `w:bCs`
    alone bold, `w:szCs` 40 with `w:sz` 28 draws 20 pt). Ream reads only
    `w:b`, `w:i` and `w:sz`. Reported as its own item. Closed (4aec547).
  - Word's slant for an italic run's Arabic is 0.34 of the size, Ream's
    synthetic italic 0.213. Closed (4aec547).
  - Other faces Word draws Arabic in (Tahoma, Segoe UI, Simplified Arabic,
    Traditional Arabic, Arabic Typesetting) are not scaled: the corpus has
    no Arabic in them.
  - Times New Roman's and Courier New's Arabic rows stand up to 1.3 pt from
    Word's baselines: Word sets them on the named face's line.

### On a line set right to left, a run's shading and its rules lie under its own glyphs — 2026-12-20, reamkit 1.38.0 (v1 after ba4ddd7)

- **Change:** the PDF emitter and the SVG writer laid out a run's shading
  (§17.3.2.32), a comment's highlight and a run's underline or strike
  (§17.3.2.40, §17.3.2.9) in the order the runs were written, and drew the
  glyphs in the order they are seen (UAX #9 L2). On a line with a token set
  right to left, they fell under the neighbouring tokens: in "שלום abc",
  drawn "abc םולש", the rule and the shading of "abc" lay under the Hebrew
  word and the space. GeomLec1.pptx's underlined "The Parallel Postulate
  (John Playfair 1795)", read right to left once its master's `rtl` was
  read, left "Th" bare and ran a space past ")". Both writers now walk the
  tokens in the order they are drawn. A line with no token set right to left
  is drawn as before, byte for byte. The HTML writer leaves decoration to CSS
  on the run's own element, which the browser lays under its glyphs.
- **Skills:** none. No skill describes decoration or direction
  (convert-documents, documents-to-markdown, supply-fonts, pdf-compliance
  read).
- **Checks:**
  - `tests/rtl-decoration.test.ts`, 3 profiles, failing on ff52db0: a
    `w:bidi` paragraph of a `w:rtl` Hebrew word and an underlined, shaded
    "abc"; the shading and the rule start where "abc" is drawn, in the PDF
    and in the SVG.
  - Corpus (1156 `.docx` and `.doc`, 139 sheets and decks) against ae70106,
    both profiles: GeomLec1.pptx page 11, its rule now under the
    underlined words alone; WordWithAttachments.docx lays one shaded line's
    rectangles token by token in the drawn order, two neighbours of one
    colour trading widths over the same span, and no pixel changed.
- **Open:** nothing known.

### A `.ppt` text box takes the document's text style, not its master's "other" level — 2026-12-20, reamkit 1.38.0 (v1 after ba4ddd7)

- **Change:** a slide took its text styles from its masters, nearest first,
  with the document's own (§2.9.3) behind them. A main master states an
  "other" level too (`Tx_TYPE_OTHER`, 4), and it stood in front of the
  document's, so a text box drawn on a slide took the master's: 41246-1.ppt's
  code box came out flush right, and right to left once `textDirection` was
  read, where its document style sets it flush left and left to right.
  PowerPoint gives a `.pptx` slide's text box `p:defaultTextStyle` and none
  of the master's `p:otherStyle`, even what the default leaves unstated:
  with the default `algn="ctr"`, 14 pt and no direction and the other style
  `algn="r" rtl="1"`, 28 pt, a text box and a plain rectangle both read back
  centred, 14 pt, direction unset (probe rd4); saved by PowerPoint as `.ppt`
  and opened again, centred, 14 pt, left to right. LibreOffice draws
  41246-1's code box in the document's style. A text box on a slide now
  takes the document's "other" style alone; the master's own text keeps its
  master's, as a `.pptx` master's text keeps `p:otherStyle`, and a
  placeholder still takes the whole chain. The text box is read once the
  shape's client data has said whether it is a placeholder, whatever order
  the two records come in.
- **Skills:** none. No skill describes slide text styles
  (convert-documents, documents-to-markdown read).
- **Checks:**
  - `tests/ppt-reader.test.ts`, 1 new case, failing on ae70106: a master
    whose "other" level is 40 pt and right to left, a document style of
    24 pt; the master's own text box keeps 40 pt and right to left, the
    slide's is 24 pt and left to right.
  - Of the corpus's 12 `.ppt`, every one states a document "other" style
    and three a master's (23884, 41246-1, 119877). Against ae70106,
    both profiles: 41246-1.ppt pages 8, 9, 17 and 18, its code boxes left to
    right and flush left, as LibreOffice draws them (before the reading
    order, left to right but flush right); no other page changed.
- **Open:** PowerPoint's `.ppt` was not decoded: its sandbox writes only to
  its own container, which other processes cannot read. That PowerPoint
  writes `p:defaultTextStyle` as the document's TextMasterStyleAtom and
  `p:otherStyle` as the master's is the format's own mapping, not read off
  its file.

### A spreadsheet cell and a slide paragraph run in the direction they state — 2026-12-20, reamkit 1.38.0 (v1 after ba4ddd7)

- **Change:** a cell or a slide paragraph took its direction from its first
  strong letter wherever its file stated one, and a slide paragraph ignored
  `rtl` altogether. Now:
  - `.xlsx` §18.8.1 `readingOrder` 1 sets a cell left to right and 2 right to
    left, whatever letter comes first; 0 or none is context, the first strong
    letter's. The `.xls` XF says the same in `iReadOrder`, the top two bits
    of its indent byte ([MS-XLS] 2.4.353), now read. A General cell keeps its
    first strong letter's side under any reading order: Excel sets
    "שלום abc" read left to right at the right of the cell, and "abc שלום"
    read right to left at the left (probe rd1, Excel's PDF, and the BIFF8
    Excel saved from it). Ream had moved both to the reading order's side.
  - `.pptx` §21.1.2.2.7 `rtl`: a paragraph reads right to left only when its
    `a:pPr`, or the level it inherits from (deck default, master, layout),
    says so. PowerPoint never guesses: Hebrew without `rtl="1"` runs left to
    right, flush left (probe rd2, read back through PowerPoint's own
    `text direction`, `alignment` and word bounds). `algn` names a side of
    the box whatever the direction: an rtl paragraph set `l` stands at the
    left, `r` at the right, and one that names no side at the right.
  - `.ppt` §2.9.20 `textDirection` (mask 0x00200000), until now stepped
    over, is read: 1 right to left, 0 or none left to right, from the
    paragraph or its master's level; its alignment is a side, as in `.pptx`.
  - The model: a paragraph that states `bidi: false` runs left to right in a
    flow that does not state every paragraph's direction
    (`FlowDoc.directionStated`); print-model states it for a cell read left
    to right, the deck readers for every paragraph.
- **Skills:** none. No skill describes direction (supply-fonts names Hebrew
  and Arabic faces only; convert-documents, documents-to-markdown,
  pdf-compliance read).
- **Checks:**
  - `tests/paragraph-direction.test.ts`, 4 new blocks × 3 profiles, failing
    on 4d49521: rd1's ten cells in `.xlsx`, seven in `.xls` (`iReadOrder`
    0/1/2 and a side), rd2's eight `.pptx` paragraphs and a deck-default
    `rtl`, six `.ppt` paragraphs and a master level's `textDirection`. The
    unstated-flow case now strips `bidi` too, since the `.docx` reader
    writes `bidi: false` out.
  - Probes: rd1 (`.xlsx`) 10/10 cells and its Excel-written `.xls` 10/10 as
    Excel draws them (Ream before: 7/10); rd2 box 1 8/8 paragraphs as
    PowerPoint draws them (before: 2/8); rd3, `marL` and `indent` in rtl
    paragraphs: the margin and the first line's indent count from the right,
    as in PowerPoint, 8 of 9 paragraphs within a glyph's width (the ninth is
    `marR`, below).
  - Corpus (1156 `.docx` and `.doc`; 139 sheets and decks: every `.xls` and
    `.ppt`, the `.xlsx` and `.pptx` that state a reading order or `rtl` or
    hold Hebrew or Arabic, and the 91 decks) against 4d49521, both profiles:
    no `.docx` or `.doc` page changed. Six files changed, the same pages in
    each profile, no page count moved: rightToLeftParagraph.pptx and
    tdf134862.pptx (`rtl="1" algn="r"`, now right to left with `marL` at the
    right, as rd3 sets it); tdf98603.pptx (Hebrew under a master that states
    `rtl="0"` at every level, now left to right, its quotation marks where a
    left-to-right line puts them); writingMode.xlsx (a Latin cell read right
    to left, kept at the left as General sets it); GeomLec1.pptx (a master
    whose levels state `rtl="1"`: its English titles and bullets right to
    left, the full stops at the left end); 41246-1.ppt (its title right to
    left from its master's level, as LibreOffice draws it, and its code box
    too, which the entry above puts back).
- **Open:**
  - A slide shape's own `a:lstStyle` is not applied at all, for any
    property; its levels' `rtl` is lost with the rest (rd2 box 2, 1/3).
    Closed (235f78c).
  - `.ppt`: the `textDirection` values and the alignment as a side come from
    the `.pptx` model and from LibreOffice's writer (rtl="1" → 1, rtl="0" →
    0); PowerPoint for Mac would not open a LibreOffice `.ppt` headless, so
    PowerPoint's own reading of those bytes is not measured. A `.ppt` it
    wrote itself (rd4) it reads back left to right where the `.pptx` left the
    direction unset.
  - `marR` is not read from a slide paragraph in either direction; in an rtl
    paragraph PowerPoint puts it at the left (rd3). Closed (1e354e6).
  - SmartArt text and chart text still take their first strong letter's
    direction.

### Under `'word'`, a solidus in a `w:rtl` run splits a number — 2026-12-20, reamkit 1.38.0 (v1 after 3a87858)

- **Change:** UAX #9 classes a solidus as a common separator (CS): between
  two numbers it takes their class (W4), and "17/12/2026" is one number,
  drawn left to right wherever it stands. Word for Mac reads a solidus in a
  `w:rtl` run as a plain neutral: "17/12/2026" set right to left is drawn
  "2026/12/17", after Arabic or Hebrew, in European or Arabic-Indic digits,
  with no letters at all, in a paragraph with or without `w:bidi` (probe
  armix2, 17.12, 16 one-line cases in Arial 14 pt). A colon, a full stop or a
  comma keeps a number whole there, as in UAX #9; a hyphen, a plus or a
  number sign splits a number after Arabic letters, as UAX #9 does once
  W2 has made its digits Arabic numbers; and a number in a run without
  `w:rtl` stays whole. Under `'word'`, Word's stretch model (`segments.ts`)
  now resolves each right-to-left stretch with a solidus as a neutral.
  `'ream'` and `'libreoffice'` keep UAX #9, as LibreOffice does.
- **Skills:** none. No skill describes bidi (supply-fonts, convert-documents,
  documents-to-markdown, pdf-compliance read).
- **Checks:**
  - `tests/bidi-run-direction.test.ts`, 2 new cases, failing on f31cae5: the
    levels of a w:rtl stretch's numbers under each model (European and
    Arabic-Indic digits, no letters, a paragraph either way, colon, full stop
    and comma whole, a run without `w:rtl` whole); and six armix2 lines in
    Hebrew, drawn as Word draws them under `'word'` and whole under `'ream'`.
  - Probe armix2: under `'word'`, the 16 lines in Word's order (7 of them
    differed: a, e, g, h, i, k, l); under `'ream'`, as before.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against f31cae5, both
    profiles: no page changed. No `.docx` of it has a number with a solidus
    in a `w:rtl` run.
- **Open:** only the ASCII solidus is measured; the fraction slash (U+2044)
  and the fullwidth solidus (U+FF0F), common separators too, are left to
  UAX #9. Measured 2026-12-22: Word leaves both to it too, and splits at the
  ASCII one under some languages only (the solidus by language, above).

### A character Unicode mirrors, set right to left, is drawn as its mirror, and every code point's bidi class is Unicode's — 2026-12-20, reamkit 1.38.0 (v1 after 130f2e2)

- **Change:** two commits.

  Bidi classes. `char-types.ts` held a hand table of the Latin, Hebrew and
  Arabic blocks and their punctuation, and every other code point was L:
  17,110 code points take another class now, 4,631 of them in the BMP and
  2,222 in U+2190–2BFF. The mathematical operators, arrows, technical
  signs, box drawing, shapes and dingbats there were strong left-to-right
  letters, so "≤ט≥ ⊂י" in a Hebrew paragraph ran left to right inside it
  ("י≥ ⊂ט≤"), where Word sets the signs right to left between the letters
  (probe l4a, case c). The currency signs from U+20A0 were L, not ET; the
  spaces of General Punctuation L, not WS; the soft hyphen L, not BN; the
  combining marks outside the Latin and Arabic blocks L, not NSM; Samaritan
  and Mandaic L, not R. The table is now generated:
  `scripts/bidi-table/icu-dump.c` dumps every code point's class and
  Bidi_Mirroring_Glyph from ICU 79.1 (Unicode 18.0, the source of
  `indic-table.ts`), and `scripts/build-bidi-table.ts` writes
  `src/core/bidi/bidi-table.ts` from it (766 ranges, 438 mirror
  pairs, 6.6 KB, decoded on first use). An unassigned code point takes its
  block's default, as DerivedBidiClass gives it (R in the Hebrew blocks, AL
  in the Arabic ones, BN for a noncharacter); private use is L. macOS's own
  libicucore was not used: it gives U+F7F0–F8FF classes of its own.
  `mirroredCharacter(cp)` gives a character's Bidi_Mirroring_Glyph.

  L4. No character was mirrored: "אב (גד) הו" in a right-to-left paragraph
  was drawn "וה )דג( בא", each bracket facing away from the text it
  encloses. Word for Mac draws every character with a Bidi_Mirroring_Glyph
  as its mirror at an odd level: `( ) [ ] { } < > « » ≤ ≥ ⊂ ∈`, in Times
  New Roman and in Arial, Hebrew and Arabic alike; `∑`, which Unicode
  mirrors with no counterpart, it draws as it is (probe l4a, 20.12, ten
  lines). A run without `w:rtl` in a `w:bidi` paragraph is a left-to-right
  embedding in Word (cases g, h): its brackets stand at an even level and
  are not mirrored, while UAX #9 sets them at the paragraph's level, so
  under `'ream'` and `'libreoffice'` they are. `shapeRtl` (`measure.ts`)
  now draws each such character as its mirror where the face has the
  mirror's glyph, in every profile, and the SVG draws the mirror's outline.
  A token set right to left is measured as drawn (`textWidthPt`'s `rtl`).

  The text layer reads as written. Word names a mirrored glyph after its
  shape: poppler reads Word's "(גד)" as ")גד(". Ream shows each mirrored
  glyph under a code of its own past the font's glyphs: a `/CIDToGIDMap`
  stream maps it to the mirror's glyph (the map stays `/Identity` in a font
  with none), `/W` gives it that glyph's width, `/ToUnicode` names it after
  the character written, and a PDF/A-1 `/CIDSet` lists it. PDFKit and
  poppler read l4a's lines as they did before (case c's signs now in
  Unicode's order).
- **Skills:** none. No skill describes bidi or how a PDF's fonts are encoded
  (supply-fonts, convert-documents, documents-to-markdown, pdf-compliance
  read).
- **Checks:**
  - `tests/bidi-classes.test.ts`, 5 cases, all failing on b7b44dc: the
    symbols, spaces, marks, currency and scripts above; unassigned and
    private-use code points; "אב ≤ט≥ ⊂י ∈כ" all at level 1; the mirror
    pairs both ways, and none for `∑ ∛` and the unpaired. Every code point,
    U+0000–10FFFF, against the ICU dump by script: no class or mirror differs.
  - `tests/bidi-mirroring.test.ts`, 6 cases, all failing on b7b44dc: under
    `'word'` and `'ream'`, "(גד)" shown as the ")" glyph first, both brackets
    under codes past the font's glyphs, named ")" and "("; the SVG's glyphs;
    `[ ] « » ≤ ≥` mirrored and `∑` not; a run without `w:rtl` unmirrored
    under `'word'` and mirrored under `'ream'`, with no code past the
    glyphs under `'word'`; the codes in a PDF/A-1 `/CIDSet`.
  - veraPDF: PDF/A-1a, 1b, 2b and 2u pages with mirrored brackets pass.
  - Probe l4a under `'word'`: every line's glyphs in Word's shapes and order,
    cases g and h included; under `'ream'`, g and h mirrored as UAX #9 sets
    them. A page, its SVG and its PDF looked at.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against b7b44dc, both
    profiles: the classes alone change no page. L4 changes two documents
    under `'word'` and three under `'ream'`; no page count moves and no deck
    changes. tdf87533_bidi: the parenthesis around يستعمل … كرنل faces the
    text in both profiles, and so does "(Reboot)" where its brackets stand in
    the right-to-left runs (the third paragraph; the first, a run without
    `w:rtl`, mirrors under `'ream'` only). tdf129659: the ")" after each
    footnote number and "[פי]". tdf114734_commentFormating, under `'ream'`
    only: its comment's "]1[" reads "[1]".
- **Open:**
  - A character Unicode mirrors with no counterpart (`∑ ∛ ∜ ∫`) would need
    the face's `rtlm` feature; Word for Mac draws `∑` as it is in Times New
    Roman, and Ream does too.
  - A character whose face lacks its mirror's glyph is drawn as it is.
  - Text on a WordArt curve is drawn character by character, unmirrored.
  - The right-to-left scripts outside the BMP (Adlam, Phoenician,
    Kharoshthi, now R) and RLE, RLO, RLI do not open the bidi path in a
    paragraph without `w:bidi` or a `w:rtl` run (`hasBidiCharacters`).
  - Ream's own PDF reader gives l4a's "אב (גד) הו" as "הו )גד( אב", the
    words in the order they stand on the page, before this change as after.

### A .docx or .doc paragraph that does not say it runs right to left runs left to right — 2026-12-17, reamkit 1.38.0 (v1 after a7e44f2)

- **Change:** Ream took a paragraph without `w:bidi` for right to left when
  its first strong letter was Hebrew or Arabic, in every format and profile:
  such a paragraph stood at the right margin, its Latin words ordered as a
  right-to-left paragraph's. WordprocessingML states a paragraph's direction,
  `w:bidi` being off unless set (§17.3.1.6), and Word sets such a paragraph at
  the left margin, its right-to-left words an embedding in it (probes bidi1,
  dirdoc1); LibreOffice too. A `FlowDoc` now says whether its paragraphs
  state their direction (`directionStated`). The .docx and .doc readers say
  so, and there a paragraph without `bidi` runs left to right, flush left, in
  every profile. A flow that does not (a sheet's, a PDF's read back, one built
  by hand) keeps the guess, UAX #9 P2 and P3. Ream reads no plain-text,
  Markdown, CSV or HTML documents, so those formats take no part.

  The .doc reader read neither sprmPFBiDi nor sprmPJc: a right-to-left .doc
  paragraph was right to left only by the guess, its alignment from
  sprmPJc80 alone. Word for Mac, saving dirdoc1 as .doc, writes sprmPJc80,
  the side of the page, for every alignment it sets, and sprmPJc, the start
  or the end of the line as the docx `w:jc`, for every one but the start: a
  right-to-left paragraph's start is sprmPJc80 2, its end sprmPJc80 0 and
  sprmPJc 2. Both are read now: sprmPJc where it stands, else sprmPJc80 with
  left and right swapped in a paragraph whose own properties set sprmPFBiDi.

  Bidi classes: U+200F RLM was L, U+FEFF (the byte order mark) AL, and
  U+2060–2064 (the word joiner and the invisible operators) L. They are R,
  BN and BN now, as UnicodeData gives them, and an RLM opens the bidi path
  (`hasBidiCharacters`), so it sets a paragraph that states no direction
  right to left. U+200E LRM is listed L, which it was by default.

  A right-to-left token took the width scale of its first character's face
  (3d12405): the bidi path's tokenizer cut a token where the font changed but
  not where one font's width did, as `splitByFace` does on the left-to-right
  path. A Hebrew word led by a quotation mark in a `w:bidi` paragraph, or by
  an RLM, was set at Tinos's width, 13 % too wide. F13's hebrew2 list markers
  showed it once RLM was R. It cuts there now.
- **Skills:** none. No skill describes a paragraph's direction (supply-fonts,
  convert-documents, documents-to-markdown, pdf-compliance read), nor do the
  docs' scope pages.
- **Checks:** `tests/paragraph-direction.test.ts`, 12 cases, all failing on
  b14b89f: a .docx paragraph without `w:bidi` flush left (Hebrew-first and
  mixed) and one with it at the right, in each profile; the same for .doc,
  with Word's own sprmPFBiDi/sprmPJc80/sprmPJc bytes (start, end, centre);
  `bidi` read from sprmPFBiDi; a flow that states no direction taking its
  first strong character's (Hebrew, Latin before Hebrew, RLM, BOM, word
  joiner) in each profile; the classes. The alpha-era case in
  `tests/bidi-render.test.ts` ("auto-detects RTL base for an untagged
  Hebrew-first paragraph") is restated: flush left. In
  `tests/hebrew-width-scale.test.ts`, a Hebrew word led by an RLM or a quote
  keeps the scale in each profile (failing in each profile before the
  tokenizer cut, and the quote case on b14b89f under `'ream'` and
  `'libreoffice'`).
  - Probe dirdoc1 (nine Hebrew paragraphs, with and without `w:bidi`, at each
    `w:jc`), through Word for Mac as a PDF and as a .doc: Ream puts each line
    on Word's side, from the .docx and from Word's .doc, under `'word'` and
    `'ream'`. Word's right-to-left line ending at the left margin starts 5.4 pt
    left of it, as in bidi1: item 4.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against b14b89f, both profiles:
    four documents change, alike in both profiles; no page count moves and no
    deck changes. tdf133647_unicode: its Arabic paragraph under the table,
    without `w:bidi`, stands at the left margin, as Word and LibreOffice set
    it. tdf129659: the comma after a Hebrew word is drawn at its own width
    (0.4 pt), its line otherwise as before. tdf118361 and F13: pixels
    identical, only the order of the invisible RLM and LRM in the text layer
    moved. F17-word-complex-script.doc (not in the list): its Arabic and
    Hebrew paragraphs, no sprmPFBiDi, stand at the left margin.
- **Open:**
  - Within one .doc paragraph a sprmPJc80 without sprmPJc is swapped only
    when its own properties set sprmPFBiDi: a paragraph right to left by its
    style, with a start alignment of its own, would stand at the left.
  - RLE, RLO and RLI (U+202B, 202E, 2067) do not open the bidi path: a
    paragraph of Latin under an RLO is drawn as typed.
  - .pptx and .ppt state a paragraph's direction too (`a:pPr@rtl`), and keep
    the guess: PowerPoint is not measured.
  - A sheet cell whose reading order is stated left to right (`readingOrder`
    1) but which starts with Hebrew is still guessed right to left.
  - Word sets a left-to-right right-aligned Hebrew line 3 pt past the right
    margin (dirdoc1 h, 528.2–579.0): with item 4.

### Arabic letters join, and a right-to-left word is drawn as it is shaped — 2026-12-17, reamkit 1.38.0 (v1 after c1007c8)

- **Change:** every Arabic letter was drawn isolated in Noto Sans Arabic, the
  face Ream draws Arabic in when a run's face has none. Its joined forms are
  GSUB multiple substitutions (a dotless skeleton and its dots, placed by
  GPOS), and the shaper read only single ones: 0 of the 42 base letters
  joined. `shapeText` now gives each letter the form its neighbours give it,
  by ArabicShaping (marks transparent, tatweel and ZWJ join-causing, ZWNJ and
  the hamza non-joining). The form comes from the face's own single
  substitutions (`init`, `medi`, `fina`, and now `isol`). Where those give
  none, it comes from the presentation form the face's `cmap` reaches:
  Forms-B (U+FE70–FEFC), and Forms-A (U+FB50–FDFF) for the Persian and Urdu
  letters past U+064A. A lam and the next letter that joins, if it is an alef
  (ا أ إ آ), are one ligature before either takes a form: the face's own where
  its `liga` or `clig` makes one, else Forms-B's U+FEF5–FEFC. A vowel mark
  between them rides on the ligature. Over the 1000 commonest words of the
  Arabic localisation strings (`.git/wip-wsym/ar-vs-hb.mts`), the shaped
  widths are within 0.08 % of `hb-shape` 15.0.0's on the same face, most
  words exactly.

  The PDF and SVG writers shaped a right-to-left word from its end, its text
  reversed. Joining would have run backwards (the first letter final, the
  lam-alef never met), and the word drawn was not the one measured. A
  right-to-left token is now shaped as written and its glyphs shown from the
  last, each pair's kerning on the glyph to its left (`showTextRtl`,
  `glyphRunRtl`). Text the Indic shaper sets keeps its path.

  ZWSP, ZWNJ and ZWJ were classed L. In a right-to-left paragraph a ZWJ after
  a letter stood at level 2 and cut the word in two. They are BN now, shown
  at the level of the character before them (UAX #9 §5.2, retaining BNs), and
  a ZWNJ or ZWJ among Arabic letters is drawn by those letters' face.

  The text layer: a presentation-form glyph is named after its letters in
  /ToUnicode (U+FE97 ت, the lam-alef لا). A glyph two letters share in their
  joined forms (Noto's medial yeh is ي's U+FEF4 and ی's U+FBFF) is named after
  the letter the document draws it for most, counted by the form each letter
  takes, as other shared glyphs are; the upward scan had named it ی. Ream's
  PDF reader, reversing a right-to-left show, keeps the letters of one glyph
  in order (لا read ال).

  The SVG writer drew a face's glyph for a format control (Noto's ZWNJ is a
  bar, its ZWJ a crossed one), which the PDF's subset leaves blank. It draws
  nothing for it now. A word too long for its line is cut into its letters,
  each shaped alone: the subset reserves every form each joining letter can
  take, so none of them is drawn blank.
- **Skills:** `supply-fonts`: a new mistake, "Supplying an Arabic face Ream
  cannot join": what a face needs for its letters to join, and that marks are
  not moved by GPOS anchors.
- **Checks:** the 13 cases of `tests/arabic-shaping.test.ts` all fail on
  3d12405. They set text in Noto Sans Arabic itself, cut with `hb-subset`
  (`tests/fixtures/fonts/NOTICE.md`): forms, lam-alef, Persian Forms-A,
  tatweel, ZWJ and ZWNJ, widths equal to `hb-shape`'s, the face's own
  substitutions first (synthetic), the BN levels, the PDF's drawn order and
  /ToUnicode, the shared yeh, the read-back, the SVG, and the cut word's
  glyphs in the subset. That last one fails on 3d12405 because only the six
  isolated letters are drawn, and failed on this change before the subset
  reserved every form, four glyphs missing: tdf87533's cut bullet had shown
  gaps. In `tests/arabic-joining.test.ts` the no-op case is
  restated: its `cmap` reached every code, presentation forms included.
  - Probe arjoin (Ream only, never through Word): harakat, tatweel, ZWNJ,
    ZWJ, Persian, Urdu, every lam-alef, a fatha inside one, the hamza, Latin
    inside, punctuation. Drawn joined in the PDF and the SVG, each looked at.
    Copy-paste: Apple's PDFKit (macOS 27.3) gives all 11 rows as typed.
    Poppler 26.10 and MuPDF 1.28.5 give all but the lam-alef, which they read
    back to front (ال), as they do in LibreOffice's PDF of the same document.
    Ream's reader gives each word as typed. /ActualText around Arabic words
    was tried and dropped: poppler and MuPDF read it reversed, and PDFKit does
    not read it.
  - Probe armix1 through Word (16 lines of Arabic with Latin words and
    numbers, in right-to-left and left-to-right paragraphs, Arial 14 pt): Ream
    draws 15 in Word's order and joins every word as Word does, in the PDF and
    in the SVG alike (each looked at; the SVG's text gives every word as
    typed). The 16th is a date (armix2 below). Word draws its Arabic in its
    Arial, smaller than Noto: item 5. PDFKit copies 14 of Ream's 16 lines as
    typed and none of Word's. The two others are left-to-right lines ending
    in an Arabic number, whose drawn order has more than one reading.
  - Probe armix2 (16 numbers with separators): inside a `w:rtl` run Word
    splits a number at `/`, as at a neutral: 17/12/2026 is drawn 2026/12/17,
    after Arabic or Hebrew, with Arabic-Indic digits, and alone. `:`, `.` and
    `,` keep it whole, `-`, `+` and `#` split it, as in Ream. Outside a
    `w:rtl` run Word keeps it whole. Ream keeps it whole everywhere, by
    UAX #9 (`/` is CS): see Open.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against 3d12405, both
    profiles: no page count moved, no deck changed. Five documents changed,
    the same under `'word'` and `'ream'`, each page looked at:
    - tdf118361_RTLfootnoteSeparator, tdf119143, tdf133647_unicode: their
      Arabic was drawn letter by letter from the word's end (امدنع for
      عندما); it reads as written now, joined. tdf133647's autofit table has
      a narrower first column, its Arabic being narrower.
    - tdf87533_bidi: every line reads as written. The bullet whose letters
      run on without a space for longer than the line is cut into letters and
      drawn isolated, as every word of it was before; the first cut of this
      change showed gaps there (glyphs missing from the subset), hence the
      reservation.
    - F13-word-number-formats.doc: a ZWNJ is drawn by its Arabic face rather
      than the Latin one, blank either way; every page is pixel-identical.
- **Open:**
  - Marks are not placed by GPOS: a fatha on a shadda overlaps it rather than
    standing over it, and a mark sits at the face's default offset, not
    centred over a narrow letter (the harakat row against `hb-view`).
  - Noto's `rlig` chain draws a heh after a letter that does not join (هذه,
    اه) in a round form 405 units wide; Ream keeps the default heh, 672.
  - Kerning Noto sets on its dotless skeletons is lost on the precomposed
    forms: 30 units on some words (عربي).
  - A vowel mark between lam and alef reads after the pair (لاَ), the
    ligature being one glyph.
  - A word too long for its line is cut into its letters, each drawn
    isolated, as before. Joined, its pieces would have to be measured within
    their word.
  - A word whose letters are split across runs (one coloured or bold apart)
    breaks its joining at the run boundary. WordArt's warp draws letter by
    letter, unjoined.
  - Ream's PDF reader gives the words of a right-to-left line in visual
    order (before this change too).
  - U+200F RLM is classed L, U+FEFF AL, U+2060–2064 L: for the
    Hebrew-first paragraph item.
  - Under `'word'`, `/` inside a `w:rtl` run should split a number as Word
    splits it (armix2): with the bidi items.
  - Noto draws ١ and ۱ (and ٠ and ۰) with one glyph. A document with both
    reads back the digit it has more of.
  - Arabic widths against Word's Arial and Times New Roman: item 5.

### A Times New Roman or Arial run's Hebrew at that face's widths — 2026-12-17, reamkit 1.38.0 (v1 after 19513d3)

- **Change:** Word draws a run's Hebrew in the face the run names, at that
  face's widths. Its lines of Times New Roman and Arial Hebrew in our probe
  shy6 stand within 0.02 pt of those faces' advances (Word for Mac's own
  `DFonts`, 17.12). Tinos and Arimo, metric-compatible with them in Latin,
  set their Hebrew 13 % and 8 % wider, so a line of Hebrew held fewer words
  than Word's, in every profile. Where a run's slot names Times New Roman or
  Arial and Ream draws the character in that face's twin, the Hebrew blocks
  (U+0590–05FF, U+FB1D–FB4F) are now squeezed by one factor per cut
  (`scriptWidthScale` in `remote-fonts.ts`). It applies in every profile, as
  the existing per-face width scales do.

  Each factor is Word's face over the twin, summed over running Hebrew: the
  strings of the system's and Word's Hebrew localisations, 559 715 letters,
  each half within 0.2 % of the whole (`.git/wip-wsym/ratio-he.mts`). Kept to
  the tenth of a percent the PDF writer scales by: Times New Roman 0.883,
  0.939, 0.851, 0.923; Arial 0.918 upright and 0.895 bold, its italics the
  uprights' Hebrew as in Arimo. Courier New's Hebrew is Cousine's, 1229 of
  2048 units a letter, so it has none. No per-glyph table.

  Under `'word'` a face Word lacks is read as Word's substitute for it, so a
  Liberation Sans run's Hebrew is set at Arial's width there and nowhere
  else.
- **Skills:** `supply-fonts`: its list of stand-ins set at their faces' own
  widths now names Times New Roman's and Arial's Hebrew.
- **Checks:** five of the seven cases of `tests/hebrew-width-scale.test.ts`
  fail on 19513d3.
  - `tests/soft-hyphen.test.ts`: an Arial Hebrew word too long for its line,
    with U+00AD typed in it, was checked to end no line in "-". That held
    only at Arimo's widths; at Arial's the cut of the over-long word falls
    just after one. It now says what was meant: the word is cut where the
    same word with non-breaking hyphens, as wide, is cut.
  - shy6, shy7 and shy8 (Hebrew in Times New Roman and Arial, with and
    without `w:rtl`, in `w:bidi` paragraphs and not, Latin beside it): Ream's
    lines break where Word's do in 108 of the 115 Hebrew rows, 31 before. The
    seven left are within 1 % of a line: the probe's filler is not the
    average mix of letters, which one factor per face cannot follow.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against 19513d3,
    both profiles; no page count moved, no deck changed. Three documents
    changed, the same way under `'word'` and `'ream'`, each looked at:
    - FDO74106: the Hebrew list numbers א. ב. ג. narrower, the item text
      still at its tab;
    - tdf129659: the Times New Roman Hebrew narrower, so "רחוב-" now fits
      on the first line, which breaks after its hyphen;
    - F13-word-number-formats.doc, page 9: the Hebrew list numbers in
      Times New Roman narrower, "תתנ" no longer touching its item.
- **Open:**
  - Arabic in a Times New Roman or Arial run is drawn in Noto Sans Arabic,
    which neither twin has, and every letter in its isolated form: Noto Sans
    Arabic builds its joined forms with GSUB multiple substitutions and
    contextual lookups, and the shaper reads only single ones (0 of the 42
    base letters joined). Reported as its own item. Its width against Word's
    faces can only be measured once its letters join. (Joined since: see the
    Arabic joining entry above.)

### A `w:rtl` run in a right-to-left paragraph stays at its level, and under `'word'` runs are ordered as Word orders them — 2026-12-17, reamkit 1.38.0 (v1 after 5c9539b)

- **Change:** a run that states `w:rtl` was wrapped in RLE…PDF, which in a
  `w:bidi` paragraph raised it to level 3 while Latin without `w:rtl` stood at
  2. A line of Hebrew with an English word after it then came out in
  left-to-right order, the English word beside the line's start; Word for Mac
  and LibreOffice both set it at the line's end (our probes shy6 B8 and bidi1
  A and E, 17.12). In every profile such a run now stays at the paragraph's
  level, its neutral and weak characters still resolved within it as right to
  left. In a left-to-right paragraph it is an embedding at level 1, as before.

  Under `'word'` the line is ordered as Word orders it. Consecutive runs that
  agree in `w:rtl` form a stretch, and each stretch is resolved on its own,
  its ends taking its direction: at the paragraph's level where it runs the
  paragraph's way, one level up where it runs against it. A stretch without
  `w:rtl` in a `w:bidi` paragraph is a left-to-right embedding, whatever
  letters it holds. So "12 34" without `w:rtl` between Hebrew runs reads left
  to right, a `$` or `!?` that ends Latin without `w:rtl` stays beside it, and
  " !? " in a `w:rtl` run between Latin runs reads right to left between them.
  Probe bidi1 is 32 one-line cases of Hebrew, Latin, digits and neutrals in
  runs with and without `w:rtl`, in paragraphs with and without `w:bidi`. Ream
  now sets 31 of them in Word's order (19 before); the last differs only by
  the base direction (see Open).

  Under `'ream'` and `'libreoffice'` a run without `w:rtl` is left to UAX #9,
  as LibreOffice leaves every run: 26 of the 32 in LibreOffice's order (23
  before). The six left are runs that state `w:rtl`, which LibreOffice
  ignores in ordering, and the base direction.
- **Skills:** none. No skill speaks of right-to-left ordering.
- **Checks:** eight cases of `tests/bidi-run-direction.test.ts` fail on 5c9539b.
  - bidi2 and bidi2d: fdo43093b's four paragraphs rebuilt by script, with
    `w:bidi` from the Normal style and on the paragraph. Word keeps the
    trailing `$` of "in M$" beside the M; LibreOffice carries it to the line's
    far side. The comment in `segments.ts` said Word did that too; it now says
    which does what.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against 5c9539b, both
    profiles; no page count moved, no deck changed. Under `'word'` five
    documents, each looked at:
    - fdo43093b: the `$` of "in M$" beside the M, as Word sets bidi2;
    - tdf118361_RTLfootnoteSeparator: the footnote's number first, at the
      right, and its two halves in logical order (they stood swapped, the
      number at the far left);
    - tdf87533_bidi: "(Reboot)." without `w:rtl` set left to right at the
      line's end, and the last bullet's "Reboot" after its Arabic;
    - tdf129659: "…Lemberg." keeps its period;
    - tdf114734_commentFormating: the comment's "[1]" and final period on
      their own sides of its Latin text.

    Under `'ream'` two: tdf118361 and tdf87533's last bullet, in the same
    order as under `'word'`.
- **Open:**
  - A paragraph without `w:bidi` whose first strong letter is Hebrew or
    Arabic is set right to left (`paragraphBaseDirection`, since the first
    alpha, with a test). Word and LibreOffice set it left to right, flush left
    (bidi1 S, X, Y, a, c and f); in f the order differs as well.
  - Word's right-to-left lines stand 2.6 to 5.5 pt left of where Ream and
    LibreOffice set them, flush right and flush left alike (bidi1, bidi2: 3.1
    pt in Calibri 11, 5.4 pt for Latin in Arial 12). Not measured further.
  - Ream mirrors no glyph at an odd level (UAX #9 rule L4): a bracket in
    right-to-left text is drawn as typed, so tdf87533's "(Reboot.)" in Arabic
    reads ")Reboot(". This predates the change, in every profile.

### A word's soft hyphens break it in right-to-left text, and a .doc's optional hyphen is one — 2026-12-17, reamkit 1.38.0 (v1 after f95f797)

- **Change:** a paragraph with Hebrew or Arabic in it, a `w:rtl` run or
  `w:bidi` is tokenized on the bidi path, which never recorded where a word's
  soft hyphens stood. A Hebrew word with them went down a line whole, and one
  wider than the line was cut between its letters. It now breaks there as a
  Latin word does, at the last that fits, in every profile, with the hyphen at
  the word's end (on its left in Hebrew and Arabic). Word for Mac and
  LibreOffice break there too (our probes shy6–shy8, 17.12).

  Under `'word'` the hyphen follows Word's rule. Word leaves the line room for
  it only in a word that runs its paragraph's way: Latin without `w:rtl` in a
  left-to-right paragraph, Hebrew with it in a `w:bidi` one. A word against
  its paragraph (Hebrew with `w:rtl` in a left-to-right one; Latin with
  `w:rtl` or Hebrew without it in a `w:bidi` one) breaks at the last soft
  hyphen whose part fits without the hyphen. The hyphen is then drawn only
  where the line still has room for it. Latin without `w:rtl` in a `w:bidi`
  paragraph gets none, even with 55 pt to spare. Neither the run's language
  nor whether the word is a run of its own changes this (probes shy9–shy12:
  the measure narrowed half a point at a time, one property changed at a
  time).

  The .doc reader dropped 0x1F (optional hyphen) and 0x1E (non-breaking
  hyphen) with the other control characters. 0x1F is now read as the soft
  hyphen a `w:softHyphen` is, and 0x1E as the U+2011 of a `w:noBreakHyphen`.
  A U+00AD typed in a .doc's text is read as typed (`Run.literalSoftHyphen`),
  as in a .docx. Word for Mac writes the three so, and sets its own .doc of
  probe shydoc1 line for line as the .docx.
- **Skills:** none. No skill speaks of soft hyphens, right-to-left line
  breaking or a .doc's control characters.
- **Checks:** seven cases of `tests/soft-hyphen.test.ts` fail on bd116b9 (v1
  then moved to f95f797 with table changes only).
  - shy12, Latin `w:rtl` words in both directions (58 rows; Tinos is Times
    New Roman's width): every row as Word sets it, including the eight per
    case where Word keeps a part and drops its hyphen.
  - shy7 a, shy8 g and shy10 L1s, Aj and As (107 Latin rows): every row as
    Word sets it.
  - shydoc1, Word's own .doc: all 15 rows as Word sets them under `'word'`.
    Under `'ream'` the typed U+00AD breaks as a soft hyphen, as LibreOffice's
    does.
  - Hebrew rows cannot be compared line for line: Tinos's Hebrew is wider
    than Times New Roman's (א 7.20 pt at 12 pt against 5.77), and Arimo's
    than Arial's. Where the lines agree (shy6 B6), break, hyphen and its
    place match Word's.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against f95f797, both
    profiles: one file moved, no page count. 53379.doc's two 0x1E print
    "¹³C-NMR" where v1 printed "¹³CNMR", beside the "¹H-NMR" it always had,
    the lines unchanged. No document in the corpus has a soft hyphen in
    right-to-left text.
- **Open:**
  - Corrected after the fact (17.12): LibreOffice does draw the hyphen in a
    `w:bidi` paragraph and in a `w:rtl` run. Its PDF's text layer gives the
    drawn hyphen as U+00AD, which a reader counting `-` missed; the images of
    shy6 and loshy1 show it. `'libreoffice'` is left as it is. Two differences
    from LibreOffice are kept by decision: it draws the hyphen of Latin
    without `w:rtl` in a `w:bidi` paragraph at the word's left
    ("-Donaudampfschifffahrts"), and it breaks a Hebrew word longer than the
    line between letters, past its soft hyphens. LibreOffice 25 also hangs
    converting a Hebrew `w:rtl` run with a long soft-hyphenated word in a
    left-to-right paragraph (loshy1 LHr), not something to follow.
  - The `w:rtl` run at level 3 is fixed (see the entry on `w:rtl` runs).
  - Corrected after the fact: shy8 f was misread. Its Hebrew words run right
    to left in Word; only the row's Latin label joins the left-to-right
    embedding, which the `'word'` model of the `w:rtl` entry sets.
  - Ream's PDF gives a non-breaking hyphen's text as U+2011, Word's as `-`.

### What a Latin face lacks of the punctuation and letterlike blocks stands on the face Word draws it in — 2026-12-17, reamkit 1.38.0 (v1 after a876710)

- **Change:** what Word's Arial, Calibri and Times New Roman lack of
  U+2000–218F (General Punctuation, Superscripts and Subscripts, Currency
  Symbols, Letterlike Symbols, Number Forms) Word for Mac draws in one face a
  character, whatever the run's face, as symfall1 found for U+2300–2BFF:
  - Cambria Math (90: ⁱ ₀ ℂ ⅕);
  - Segoe UI Symbol (47: ‣ ⁂ ₕ);
  - the East Asian face, MS Gothic after Arial and Calibri (42: ※ ‥ Ⅻ);
  - Apple Color Emoji (⁉ ™ ℹ);
  - Tahoma (₻ ₼ ₾ ₿ after Arial);
  - Microsoft YaHei (Ↄ ↅ–ↈ);
  - Malgun Gothic (⁇ ⁈);
  - Segoe UI (⃀ ⃁);
  - Arial (₶ ₷ after Calibri);
  - Yu Gothic (↉).

  Such a character now stands on that face's line, whichever face Ream draws
  it in. Whether the run's face lacks it is read from Word's own faces
  (`LATIN_HOLDS` in `word-symbol-fallback.ts`, Arial 200 of 282, Calibri 165,
  Times New Roman 2), not from the stand-in. Arimo holds superscripts,
  subscripts, ※ and fractions that Word's Arial lacks, so their lines stood
  on Arial's.

  An East Asian face Word falls back to sets the character in its own cells,
  as a run naming it does: ※ and the Roman numerals an em wide in MS Gothic
  after Arial (Ream drew ※ at 7.20 pt, Ⅰ at 4.07, Ⅻ at 15.17). Box drawing
  after Arial (symfall1) gets its cells too.

  Segoe UI, which Word ships and draws in, stands at 2210 over 514 of 2048,
  as Segoe UI Symbol does, named or as a fallback (probe fallline1: 15.96 pt
  at 12 pt where Ream had 13.80).

  U+2190–22FF Word draws as Ream already did. Read from Word for Mac's PDFs
  of our probes symfall2 (655 characters in Arial, Calibri and Times New
  Roman runs) and fallline1 (17.12).
- **Skills:** `supply-fonts` says which faces Word draws what a run's face
  lacks in, and on whose line it stands: it now names the punctuation,
  currency, letterlike and number-form characters, the faces they fall to
  and the cells of an East Asian one.
- **Checks:** two cases of `tests/word-face-lines.test.ts` and
  `tests/word-hint-cells.test.ts` fail on 0b99453.
  - symfall2, line steps against Word's: 26 of 84 rows off by more than
    0.3 pt (74.63 pt summed) → 2 (9.92). The two are R9, whose ⅐ ⅑ ⅒ Word
    drew in Roboto, and R30, 0.32 pt (Word's grid).
  - symfall2, MS Gothic fallback advances: 80 off by more than 0.05 pt
    (276.74 pt summed) → 14 (31.58).
  - symfall1: line steps as they were (3 rows, 27.89); MS Gothic and MS
    Mincho fallback advances 9 off → 2.
  - fallline1: every fallback face's ten-line step within 0.07 pt of Word's
    but Roboto's.
  - Corpus (1156 `.docx` and `.doc`, 91 decks) against 0b99453, both
    profiles; no page count moved:
    - five `.docx` that name Segoe UI stand on its line in both profiles
      (fdo73550, fdo77129, fdo83057, lvlPicBulletId, tdf115883);
    - deck KEY02, whose theme is Segoe UI, under `'word'`;
    - F13's ⒈ ⒉ ⑴ ⑵ list markers, which Word draws in MS Mincho after Times
      New Roman, take its em cells under `'word'`, as typed ones already
      did (symfall1: 12.00 pt in Word, v1 and now).
- **Open:**
  - ⅐ ⅑ ⅒ ⅟: Word drew them in a Roboto installed on our Mac, which neither
    Word nor macOS ships; they stay on the run's line.
  - ‐ ‑ ‖ ′ ″ ↊ ↋: Word's PDF names no character for them in some faces, so
    they are not judged.
  - Calibri Light, Cambria and the other Latin faces are judged by their
    stand-in, as before.
  - Some MS Gothic fallbacks outside Shift_JIS are set at Word's width only
    per glyph (․ ‵ ‶ ‷ at half an em, ↀ ↁ ↂ at an em), so Ream keeps the
    stand-in's.
  - Ream's faces have no glyph for ₿ ⃀ ⃁ ⅐ ⅑ ⅒ and draw boxes.
  - ⁉ and ℹ are drawn plain, not as Apple Color Emoji's pictures.

### A U+00AD typed in the text is drawn, and written back typed — 2026-12-17, reamkit 1.38.0 (v1 after 10c4544)

- **Change:** the reader reads a U+00AD typed in `w:t` as a run of its own,
  marked `Run.literalSoftHyphen`, where a `w:softHyphen` reads as the same
  character in the run it stands in. Under 'word' Ream draws the typed one as
  Word for Mac does, wherever it stands: a Latin face's hyphen, which the
  page's text says U+002D, or, where the face Word sets it in is an East
  Asian one, that face's own U+00AD at the width the face sets it (half an em
  in MS Gothic, MS Mincho and SimSun, an em in BatangChe); `w:hint="eastAsia"`
  moves it to the eastAsia face. A line never breaks after it: a word of them
  wider than the line is cut between its letters. Under 'ream' and
  'libreoffice' it is a soft hyphen (see the entry before). The .docx writer
  writes the typed one back in `w:t` and every other U+00AD as
  `w:softHyphen`; it had written both in `w:t`, so a document read and
  written again had every optional hyphen drawn by Word. A word cut between
  its letters is cut at the widths its face is drawn at, its face's width
  scale (a face of cells' stand-in), `w:w` and character spacing included,
  as its hyphenation fragments are. A U+00AD an East Asian face draws shares
  its stand-in's hyphen with the Latin faces' `-`; it is left out of the
  count that names a shared glyph in `/ToUnicode`, so that hyphen still
  reads U+002D. Read from Word for Mac's PDF of our probe shy1 (17.12).
- **Skills:** none says how a hyphen is read or drawn; `convert-documents`,
  `documents-to-markdown`, `pdf-compliance` and `supply-fonts` are unchanged.
- **Checks:** six cases of `tests/soft-hyphen.test.ts` fail on 10c4544, a right-to-left paragraph's among them.
  shy1 under 'word', 10c4544 then now: the three paragraphs of twenty
  `abcdefgh` joined by typed U+00AD broke at each as at a soft hyphen (81
  characters and a hyphen) and are cut between letters as Word cuts them,
  Arial 88 and 90, MS Gothic 88 and 90 (it was cut at 74 with the stand-in's
  own width), BatangChe 80 and 81; the typed one in `x U+00AD x`, invisible in every
  face, is drawn in each, as wide as Word's in Arial, Times New Roman,
  Calibri, Courier New, MS Gothic, MS Mincho, SimSun and BatangChe and under
  the hint. shy1 read and written by Ream, opened in Word and saved as PDF,
  sets every row and paragraph as the probe itself does; 10c4544 wrote its
  69 `w:softHyphen` as typed U+00AD. Corpus (1156 `.docx` and `.doc`, 91
  decks) against 10c4544, both profiles: nothing changed; no `.docx` of
  it types a U+00AD, and no word in it is cut in a face Ream scales.
- **Open:** MS PGothic's and Malgun Gothic's U+00AD are their stand-in
  Arimo's hyphen, 4.00 pt at 12 pt, where Word's are 6.05 and 4.92 (their
  letters are the stand-in's too). MS Gothic draws its U+00AD as a dash as
  wide as its half em and SimSun at the start of its cell, where Ream draws
  the stand-in's hyphen in the middle. The `.doc` reader has no case for Word's
  optional hyphen (character 31) and reads a U+00AD as a soft hyphen, typed
  or not; a field's result keeps a typed one in its run, unmarked. A `w:softHyphen` in a right-to-left paragraph is still dropped
  without a break.

### A line breaks at a soft hyphen and draws a hyphen there — 2026-12-17, reamkit 1.38.0 (v1 after d980676)

- **Change:** a `w:softHyphen` (§17.3.3.29) is a place a line may break. The
  breaker is offered it as a flagged hyphenation point, at the cost of one,
  and a line that breaks there ends in `-` set in the face of the word before
  it; anywhere else it draws nothing. Ream had dropped it and cut a word wider
  than the line between two letters, with no hyphen. Under 'word' and
  'libreoffice' the line breaks at the last soft hyphen that fits, as Word for
  Mac and LibreOffice break; under 'ream' the total-fit breaker weighs it as
  it weighs a hyphenation point. It may stand inside a run, end one, or be a
  run of its own. Under 'word', a stretch of `w:caps` text, across runs and
  whatever their colour, that holds a letter the capitals change draws every
  soft hyphen in it as `-`, between digits as between letters, and breaks
  after it as after a typed one; a stretch already in capitals or of digits,
  a soft hyphen in capitals among letters that are not, and small capitals
  keep theirs optional. The pieces a word is cut into at its hyphens are
  measured as the word is, with the face's width scale, the run's `w:w` and
  its character spacing. Read from Word for Mac's PDFs of our probes shy1 to
  shy5 (17.12): where each line ends and what it ends in.
- **Skills:** none says how lines break; `convert-documents`,
  `documents-to-markdown`, `pdf-compliance` and `supply-fonts` are unchanged.
- **Checks:** four of six cases of `tests/soft-hyphen.test.ts` fail on
  d980676. Lines against Word's, d980676 then now: shy1's three paragraphs
  of twenty `abcdefgh` joined by `w:softHyphen` (Arial, MS Gothic,
  BatangChe) broke at 85 and 73 characters with no hyphen and break at 80
  and a hyphen, as Word's; shy2's 30 German paragraphs (one run, the soft
  hyphen a run of its own, ending runs, capitals, justified, Times New Roman)
  broke as Word's in 1 of 30 and break so in 30; shy3 1 and 14 of 16; shy4 0 and 8 of 8;
  shy5 0 and 7 of 7. The text of the page holds the hyphen a line ends
  in as U+002D, as Word's does, and no other. Corpus (1156 `.docx` and
  `.doc`, 91 decks) against d980676, both profiles: of the four documents
  with a `w:softHyphen`, bug65649 (both profiles) and drawing (under 'word')
  now break at one, as LibreOffice breaks them: "Техни-" and "ческому" in a
  60 pt cell, where Ream had cut "Техническо" and "му", and "долго-" and
  "срочный"; FDO77715 and floatingtbl_with_formula are as they were, their
  soft hyphens nowhere near a line's end, as in LibreOffice's. Decks: slide
  14 of aascu.org_workarea_downloadasset.aspx_id=5864.pptx sets its title
  "KEY RESEARCH-BASED ROLES" in Lucida Sans Unicode, whose stand-in Arimo is
  widened: measured unwidened at its hyphen, it ran from 43.2 to 713.1 pt
  in a box whose text ends at 700.8, and it now wraps before "ROLES"; the
  cooper deck's U+00AD keeps a hyphen in its subset and draws as it did.
- **Open:** small capitals (§17.3.2.33): Word sets the spaces of a
  small-capitals run small too, and advances its small letters as at 9.5 pt
  under a 12 pt run while drawing them at 9.6, where Ream sets the spaces at
  the run's size and the letters at 9.6 (shy3's two small-capitals
  sentences break one part early). PowerPoint's own reading of a U+00AD in
  `a:t` is not measured. A U+00AD typed in `w:t` is read as a soft hyphen
  still; Word draws it (see the next entry).

### A face of cells draws its glyphs in the middle of the cell — 2026-12-17, reamkit 1.38.0 (v1 after aba5a5a)

- **Change:** under `layoutProfile: 'word'`, a face of cells (MS Gothic,
  MS Mincho, SimSun, NSimSun, SimHei, BatangChe, GulimChe, MS PGothic,
  MS PMincho, MS UI Gothic) draws each glyph its stand-in has narrower than
  the cell in the middle of the cell, as those faces draw theirs, where Ream
  had drawn it at the cell's start with the rest of the cell blank after it.
  The degree, the primes and the raised and lowered figures (`° ′ ″ ¹ ² ³ ⁴
  ⁿ ₁ ₂ ₃ ₄`), which those faces draw at the start of the cell, after the
  figure they belong to, stay at the start. The face's program carries the
  outlines moved (`ParsedTtf.glyphShifts`): `subsetTtf` moves a simple
  glyph's first point, a composite's offsets less what its components move
  already, the bounding box and the left side bearing, so the PDF's `/W` and
  the program still agree (ISO 19005-2 §6.2.11.5); the SVG writer moves the
  path it defines, apart from the same glyph unmoved. Read from Word for
  Mac's PDFs of our probes cells1, cells2 and pcells1 (16.–17.12): where
  the ink of each character stands in its cell.
- **Skills:** `supply-fonts` step 2 says the glyphs stand in the middle of
  their cells, `° ′ ″` and the raised and lowered figures at the start.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged.
- **Checks:** two cases of `tests/ttf-subset.test.ts` and one each of
  `tests/word-hint-cells.test.ts` and `tests/svg-writer.test.ts` fail on
  aba5a5a. The middle of each character's ink against Word's, summed over
  the characters whose cells agree, aba5a5a then now: cells2 MS Gothic
  51.08 to 13.24 em (278 off by more than 0.05 em to 24), SimSun 36.02 to
  16.22 (184 to 66), BatangChe 32.86 to 11.07 (151 to 30); cells1 MS Gothic
  37.65 to 8.25 (196 to 21), MS Mincho 36.12 to 8.52 (193 to 20), SimSun
  28.55 to 8.78 (147 to 37), NSimSun 30.01 to 10.26 (147 to 37), SimHei
  29.50 to 8.83 (143 to 27), BatangChe 29.42 to 7.18 (151 to 22), GulimChe
  30.16 to 6.53 (141 to 9), MingLiU and HGGothicE as they were; pcells1
  MS PGothic 51.27 to 13.35 (283 to 27), MS PMincho 49.27 to 12.68 (277 to
  22), MS UI Gothic 50.12 to 12.74 (281 to 27). In cells2, 496 characters
  come within 0.05 em of Word and three go out of it (MS Gothic's `✆ ✌ ❏`,
  by 0.05 to 0.19 em); a form checkbox's `☐` and `☒` in MS Gothic or
  MS Mincho, whose ink Word centres at 0.49 to 0.51 em, stood at 0.38 to
  0.41 and stand at 0.48 to 0.50. Corpus
  (1156 `.docx` and `.doc`, 91 decks) against aba5a5a, both profiles: under
  'word' two pages changed, FDO78292 and checkbox-control of LibreOffice's
  export tests, whose form checkboxes in MS Gothic now stand in the middle
  of their cells; nothing else changed, and no page count.
- **Open:** what is left is each face's own drawing, per glyph, which Ream
  does not keep: MS Gothic's and SimSun's box-drawing lines off the middle,
  their quotation marks to one side, SimSun's vertical forms, BatangChe's
  `°` (Noto Sans draws it an em wide, its ink in the middle). A U+00AD in a
  BatangChe run's `w:t` Word draws as a visible mark a cell wide, and Ream
  as a soft hyphen; found by the reader of cells2, not examined.

### Emoji arrows by their stretch, white arrows on Cambria Math's line — 2026-12-16, reamkit 1.37.1 (v1 after 0717493)

- **Change:** Word for Mac draws the emoji arrows (↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪) in
  Apple Color Emoji by the stretch they stand in: an unbroken stretch of
  them goes there whole where the run's face lacks an arrow of it, or lacks
  the character right after it, and stays in the face otherwise. What comes
  before the stretch, a space, a letter or ← after it change nothing; a lone
  ↔ in Arial is Arial's, `↔↖`, `↔↚` and `↔∈` in Arial are emoji, Calibri
  draws `↔↕↖↗↘↙` itself and sends it to Apple Color Emoji before ↚ (probe
  arrowctx1, 30 cases in Arial, Calibri and Courier New). Ream sent every
  emoji arrow to Apple Color Emoji where the face had not all eight, so a
  lone ↔ or ↕ in Arial stood 1.95 pt too tall. Which arrows each cut of
  Word's faces maps is a table of masks (`WORD_MAC_ARROW_COVER`, coverage
  only, one value a cut), with a bit for the faces that map the whole block
  U+2190–21FF, as regular Cambria does: its ↚ counts as the face's, whatever
  Caladea lacks. The white arrows ⇦ to ⇰ and ⇳, and ↯, which Ream draws in
  Noto Sans Symbols 2 or Noto Sans Math where the face lacks them, now
  stand on Cambria Math's line under `'word'`, where Word draws them; they
  stood on the run face's line, 0.5 to 1.2 pt off in Courier New and Calibri
  (probes arrows1, arrowline1).
- **Skills:** supply-fonts step 3 states the stretch rule and the white
  arrows on Cambria Math's line.
- **Checks:** `tests/emoji-arrows.test.ts` (Arial's lone ↕ half an em wide
  on Arial's line, ↕ before ↚ an emoji, ⇳ on Cambria Math's line: each
  fails on 30fdd86) and `tests/symbol-line.test.ts`. Probe arrows1: summed
  step error 15.12 pt on 30fdd86, 9.63 now, every row within 0.3 pt of
  Word's. Probe arrowline1 (⇳ ⇦ ↔ ↩ ↚ ← between x rows, Arial, Courier New
  and Calibri, regular and bold): every row within 0.3 pt; Arial's lone ↔
  steps 13.80 (Word 13.76 and 13.84, Ream had 14.54 and 15.00). Probe
  arrowctx1, 88 steps: summed error 66.51 pt on 30fdd86, 10.21 now. Probe
  emojiline1 (Arial rows of ↩↩↩, 9 to 26 pt, 180 steps): Apple Color
  Emoji's line splits 2044 over 644 of 2048, as the table's 2048 over 640.
  Corpus against 30fdd86, docs and decks under `'word'` and `'ream'`: no
  page changed.
- **Open:** ♥ and the other emoji characters outside the eight are not
  read as the stretch's (arrowctx1's `♥↔` and `↔♥` in Calibri). Word draws
  Apple Color Emoji and Cambria Math bold 0.35 and 0.18 pt above the
  baseline at 12 pt in its PDF, the line unmoved; Ream does not. Calibri's
  line, which seemed to split 1988 over 512 beside an emoji row (arrowctx1
  rows 30, 34 and 35), splits 1950 over 550 measured on its own (probe
  calsplit1, Calibri beside Arial at six sizes, Word 1957 over 542): its
  hhea line, as Ream has it; the three rows were Word's 1/300-inch grid.

### Font names in other scripts than Latin — 2026-12-16, reamkit 1.37.1 (v1 after d17433c)

- **Change:** Word for Mac finds Office's faces by their names in their
  languages (メイリオ, 宋体, 바탕, ＭＳ 明朝, HG明朝E, 新細明體-ExtB), not the
  system's faces by theirs: ヒラギノ角ゴシック, 冬青黑體簡體中文, 宋體-簡,
  Apple SD 산돌고딕 Neo, بغداد and गुरुमुखी एमटी are names it lacks, and so
  are 微软雅黑 Light and 맑은 고딕 Semilight (probes named1 and nonascii1). It
  reads 宋体-简 and 宋体-繁 by the name before the hyphen, as SimSun's 宋体. A
  name it lacks with no font table entry is set in Yu Gothic, Latin and Han
  alike, where it holds Han, Kana, Hangul or full-width letters
  (存在しない書体, 없는글꼴, Ｚｚｑｘ, `Zzqx 漢`), and in Cambria where it is in
  Cyrillic, Greek, Arabic or Thai letters (namedline1, namedline2). With an
  entry Word goes by its character set, alternative and family, as for any
  name (namedline3: 未知字体三 of GB2312 SimSun, テスト書体 of Shift-JIS Yu
  Gothic, Неизвестный of a swiss family Calibri). Ream substituted no name
  outside ASCII. Its lists of names Word has held every name each face gives,
  and its East Asian lines put all four of Songti's Chinese names on
  Songti's line and 微软雅黑 Light on Yu Gothic UI's. Under `'word'` such a
  name is now substituted as Word does, in the eastAsia slot too, where Word
  draws the run's Han in the substitute. The names Word lacks are out of the
  lists, and the names in other scripts Word has are a list of their own
  (`WORD_MAC_LOCAL_NAMES`).
- **Skills:** supply-fonts step 2 says which names in other scripts Word has,
  and that one it lacks is set in Yu Gothic or Cambria.
- **Checks:** `tests/word-font-substitute.test.ts` and
  `tests/songti-line.test.ts` (each new case fails on d17433c). Probes
  namedline1 to 3, 99 rows: every row's line within 0.3 pt of Word's. Probe
  named1, 596 rows: summed step error 86.3 pt on d17433c, 71.6 now, no row
  worse; 宋体-简 and 宋体-繁 step 15.61 (Word 15.60, Ream had 18.74 and
  21.84), 宋體-簡 and 宋體-繁 18.96 and 20.75 (Word 19.20 and 20.64, Ream had
  22.06).
  Corpus against d17433c, docs and decks under `'word'` and `'ream'`: no
  page changed. The only names in other scripts the corpus gives are 宋体
  and 新細明體-ExtB, which Word has, and ヒラギノ角ゴ Pro W3 (bug65649,
  fdo69649, style-inheritance), which it lacks but whose documents hold no
  East Asian text to set in it.
- **Open:** Word sets Yu Gothic's Latin at its own widths (x 0.489 em); Ream
  draws it in Arimo (0.5). An ASCII name Word lacks keeps its own eastAsia
  slot: whether Word sets Han in, say, a Shift-JIS `Liberation Serif` by the
  entry is not measured. A lower-case full-width name (ｍｓ 明朝) is one Word
  lacks; Ream reads names regardless of case.

### w:hint="eastAsia" and the faces of cells — 2026-12-16, reamkit 1.37.1 (v1 after 9093707)

- **Change:** Word sets the characters Western and East Asian text share in
  a run's eastAsia face where the run says `w:hint="eastAsia"`: ¡ § ° × ÷,
  the spacing modifiers, Greek to U+03CF, Cyrillic, U+2000 to U+27BF
  (punctuation and its blanks, arrows, mathematical signs, shapes, symbols,
  dingbats), the private use area and the Latin ligatures. Where the run's
  East Asian language is Chinese the letters of pinyin go too (à ā ǎ ɑ ḿ);
  under ja-JP and ko-KR they do not. ASCII, combining marks and the no-break
  space never go (probes hint1 to hint6, some 600 characters each by the face
  Word's PDF names). Where the slot names a face Word has with Han, the face
  is that one (MS Gothic, SimSun, Batang, Arial Unicode MS). Where it names a
  Latin face (Arial, Georgia, Calibri, Symbol), or points at an empty theme
  font, the face is MS Mincho. Where it is unset or names Times New Roman,
  nothing moves. `w:hint="cs"` changes nothing. A `w:sym` in a hinted run
  stays its own font's character, Wingdings' smiley in Wingdings and Arial's
  arrow in Arial, on their lines, where the arrow typed beside them goes to
  MS Mincho (probe hintline1). MS Gothic's line is the same, hint or no hint
  (15.60 pt at 12 pt). Ream read no hint. It now parses it, carries it
  through the cascade and the .docx writer, and routes by it (`fontSlotOf`'s
  hint); a run read from a `w:sym` says `default`.
  MS Gothic, MS Mincho, SimSun, NSimSun, SimHei, BatangChe and GulimChe set
  each character at half an em or a whole one, by their code page. Every
  character Shift_JIS writes in two bytes that is not Han or Kana is an em
  wide in MS Gothic (310 of 310 in probe cells2), and every one of EUC-KR's
  in BatangChe (606 of 606). SimSun sets 565 of GBK's 597 at an em; the
  letters of pinyin are half an em, and ḿ is drawn in Cambria Math. MS Gothic
  sets more at an em that Shift_JIS lacks: Ǎ to ǜ, the Roman numerals, the
  enclosed alphanumerics, the symbols and dingbats it has. Its suits and ☹ to
  ☼ are half an em. Ream's stand-in, Cousine squeezed to half an em, set
  α → “ ① at half, or drew them in a symbol face at its own width.
  Under `'word'` they are now drawn in the Noto Sans face of the run's Han
  where it has them, at their own width in a cell of Word's. That face is a
  font of its own whose subset carries the cells as its advances (`hmtx`
  rewritten). Moved on by the show operators instead, the rest of each cell
  read as a space to mutool. The double-byte sets come from the platform's
  WHATWG decoders, with no table in the repo.
  MS Gothic's three-, four- and six-per-em spaces are a sixth, an eighth and
  a twelfth of an em, its figure and punctuation spaces half; MS PGothic's
  are a third, a quarter and a sixth of its dash, a digit and a full stop
  (probe hint4).
- **Skills:** supply-fonts says that under `'word'` the faces of cells set
  their code page's double-byte characters an em wide, that the hint sets
  the shared characters in the eastAsia face or MS Mincho, and that a
  document with it asks for MS Mincho.
- **Checks:** `tests/word-hint-cells.test.ts`; nine of its ten tests fail on
  0700447 (the tenth checks that nothing moves). Sum of each character's
  advance error against Word, in ems: hint1 124.9 → 38.2, hint2 18.1 → 5.7,
  hint4 52.2 → 12.5, hint6 19.3 → 1.2, cells1 1888 → 1086, cells2 428 →
  27.2; hint5 (slot unset or Times New Roman) unchanged at 34.9.
  `tests/symbol-line.test.ts`: a hinted run's `w:sym` of Wingdings and of
  Arial stands on that face's line (fails without the cascade's `default`;
  probe hintline1 matches Word on every hinted row). Corpus against 68c1579:
  decks unchanged; three documents change under `'word'`, two under
  `'ream'`. FDO78292's ☐ in MS Gothic is an em wide, nothing after it on the
  line. checkbox-control's hinted ☒ moves from Calibri, which lacks it, to MS
  Gothic, and its line 0.62 pt down, as Word's in hintline1. tdf103651's
  Wingdings smiley had gone to MS Mincho; with the `w:sym` rule it is back.
- **Open:** Word centres a narrow glyph in its cell; Ream sets it at the
  cell's start. Next to a character the face lacks, Word may draw one it has
  in its fallback (SimSun's ∈ and √ beside ∆ and ∊ go to Cambria Math in
  cells1, alone they are SimSun's in cells2); not followed. MingLiU fits
  neither Big5 nor HKSCS. MS PGothic's α and ° are an em in Word, Arial
  Unicode MS's → 0.716; neither face is in the rule. A list marker's hint is
  not measured. What Word draws in Segoe UI Symbol or Apple Color Emoji
  keeps Ream's fallback widths. A majorEastAsia pointer at MS Gothic drew MS
  Mincho in probe hint6 without settings.xml; not followed. A ☒ an Arial run
  draws in Segoe UI Symbol stands in Word on 15.84 pt at 12 pt, in Ream on
  Arimo's 13.80 (hintline1); untouched here.

### An eastAsia slot pointed at an empty theme font — 2026-12-16, reamkit 1.37.1 (v1 after 999ef90)

- **Change:** A run whose eastAsia slot points at a theme font the document
  leaves empty, as in Word's own Office theme, has Word set its Hangul in
  Malgun Gothic and its Han and Kana in MS Mincho, as for a face without
  them. Times New Roman's and Georgia's Hangul stand at Malgun Gothic's line,
  18.90 and 20.88 apart from the rows above (probe eaunset1, part C), not by
  the Latin face's class as where no layer states the slot (Batang's 15.6).
  `wordEastAsianFace` had the rule, but the cascade dropped the empty slot,
  and the layout read the run as one with the slot unset. The resolved run now
  carries `eastAsiaEmpty`, kept through each merge until a layer names the
  slot. The layout reads the slot as `''` for Word's East Asian face: its
  line, its Hangul width and its bold widening.
- **Skills:** none; the skills' guidance does not reach a theme's empty East
  Asian font.
- **Checks:** `tests/east-asian-unset.test.ts`; its new test fails on
  999ef90. eaunset1 now matches Word on every row within the grid but two:
  rows 46 and 58, where bold Batang Hangul gives way to MS Mincho Han, are
  0.42 pt longer in Word. The same step after Times New Roman is 0.18 pt
  longer, all within two grid steps. Corpus against 999ef90: none of 1156
  documents and 91 decks changes, under either profile.
- **Open:** Hangul in a slot that names Times New Roman goes to Batang, as
  does STSong's; no class rule explains the two. (Since read by name, in
  `WORD_MAC_HANGUL_FROM`, from probe named1.)

### The line of the face Word draws East Asian text and pictures in — 2026-12-16, reamkit 1.37.1 (v1 after a511092)

- **Change:** Word draws Hangul in Apple SD Gothic Neo, AppleMyungjo and
  AppleGothic, and sets the line at that face's: Apple SD Gothic Neo's Hangul
  stands at 2215 of 2048 above and 980 below (probe lines5). Ream looked East
  Asian text's face up only among `WORD_EAST_ASIAN_LINES`, so it stood the
  others at Malgun Gothic's 2638 and 904. Where Ream drew the text in a face
  it falls back to, it also kept the face-line table from answering. Now the
  face Word's rule picks stands whatever face Ream draws in. That face is the
  one for East Asian text, for a blank, or for the pictures of Monotype
  Sorts, which Word reads by byte and draws in the face itself (its ❘, the
  `x`, 1648 above and 407 below, where Ream stood it 1290 below).
  Word draws a bold Microsoft YaHei in its bold face, whose line is the
  regular's, but sets it at its Light face's line: 2618 to 2624 above and 919
  below on five rows of lines5 and lines6. The table gains that cut, as
  measured. The bold cuts of 24 other East Asian names stand at their
  regular's line, as the table gives.
- **Skills:** supply-fonts says that under `'word'` Monotype Sorts' pictures,
  and Hangul in a face Word has with it, stand on that face's line, whatever
  face draws them.
- **Checks:** `tests/word-face-lines.test.ts`; its three new tests fail on
  a511092. Probes hangul1 to hangul4 now match Word step for step within the
  grid but one: AppleMyungjo to AppleGothic is 0.36 to 0.54 pt short at
  12 pt, though both faces match at 72 pt and AppleGothic to AppleGothic
  matches. lines5 matches on all 51 rows. Corpus against a511092: none of
  1156 documents and 91 decks changes, under either profile.
- **Open:** the AppleMyungjo-to-AppleGothic step at 12 pt. Zapf Dingbats,
  whose pictures Word draws in Segoe UI Symbol and other faces at their lines
  (2215 and 509 for ❘). A cloud font Word has not downloaded ("Microsoft
  JhengHei Light"), which Word sets in Cambria.

### The line of every face Word has, cut by cut — 2026-12-16, reamkit 1.37.1 (v1 after dffae29)

- **Change:** Word for Mac sets a face at its own line: its hhea line (the
  typo line where the face sets USE_TYPO_METRICS) or, for an East Asian face,
  Word's rule for one. It sets each cut at its own face's line: a bold
  Helvetica Neue stands at its bold face's 2056 of 2048 above the baseline,
  not the regular's 2007; a bold Calisto MT at 1766, not 1894; a bold italic
  Didot, which has no such face, at Didot Bold's. A face whose code pages name
  a Chinese, Japanese or Korean one is East Asian to Word, Brush Script MT's
  among them, and so is a face with no OS/2 table that has Hangul, Han or
  kana: AppleMyungjo stands at 2146 above, not its hhea 1780 (probes lines1
  to lines4: 161 names and the cuts of 16 families, each within Word's
  1/300-inch grid). Ream knew the line of 70 families. Every other face it
  drew with a stand-in stood at the stand-in's line (Zapfino 1918/2048 of its
  size short, Gabriola 915), and every cut at its regular's. A generated table
  of the 288 names Word finds a face by, read by that rule from Office's faces
  and the system's, now answers by family and cut (`wordFaceLine`,
  `wordFaceCutLine`). A character the layout draws in a face it falls back to
  (a Palatino run's U+1F799 bullet) keeps that face's line.
- **Skills:** none; a line's height is not part of a skill's guidance.
- **Checks:** `tests/word-face-lines.test.ts`; its four tests fail on
  f35572a. The fallback test also fails on the table without the fallback
  rule. Corpus against f35572a, documents under 'word': 13 change, none by a
  page. Six take the line of Hiragino Mincho ProN, which Word sets their
  charset-80 Latin fonts in. The rest take Lucida Sans Typewriter, Segoe
  Script, Engravers MT, Helvetica Neue, David, Monotype Corsiva or Rockwell
  Extra Bold. Under 'ream', eight of the same documents change. Decks under
  'word': 37625.ppt (Palatino, six slides) and 41246-2.ppt (Monotype Corsiva);
  none under 'ream'.
- **Open:** faces with no Latin letters (Al Bayan, Kailasa, Noto Sans
  Armenian), whose Latin text Word sets in Cambria or Calibri. MT Extra and
  Marlett, whose lines Word splits otherwise than their hhea. "Aptos Italic",
  "Aptos Bold Italic" and "Aptos Narrow Italic", which `WORD_MAC_FACES` lists
  and Word set in Calibri on lines3. East Asian text in a family
  `WORD_EAST_ASIAN_LINES` lacks still takes the East Asian fallback's line.

### The blanks Word stands on a line — 2026-12-16, reamkit 1.37.1 (v1 after 4a6bdb8)

- **Change:** Word for Mac sets a line's height without five blanks: the
  space, the en, em and four-per-em spaces of its own list, and the
  ideographic space. Every other blank stands on the line as a character
  does, at its own size and in the face Word draws it in. A 72 pt no-break
  space lifts a line of 12 pt Arial to Arial's own 72 pt line, 82.80 pt after
  a 12 pt line, where a space or an em space leaves 13.92 (probes
  blankline1, blanks2). Where Word draws a face's en and em spaces in another
  face, it draws its quads and its thin, hair, figure, punctuation and narrow
  no-break spaces there too (Franklin Gothic Book's in Arial, Bauhaus 93's in
  Times New Roman, Courier New's, Lucida Console's and Andale Mono's in
  Cambria Math), so a thin space in Courier New stands on Cambria Math's line
  (1949 of 2048 above at 72 pt). The no-break space stays in the face
  (blanks3). The Ogham space mark is drawn in Segoe UI Historic, whose line is
  Segoe UI Symbol's, whatever the face. The medium mathematical space is
  drawn in Cambria Math wherever the face has none: 13 of 24 faces, Arial,
  Aptos and Georgia among them (blanks4). Ream set every blank as Word's space.
  It now counts these blanks (`WORD_LINE_BLANKS`, `wordBlankLineFace`), in
  documents Word typesets only: PowerPoint's lines are not measured.
- **Skills:** none; a line's height is not part of a skill's guidance.
- **Checks:** `tests/word-line-blanks.test.ts`; two of its four tests fail on
  76755f0, the one for Word's spaces holds on both. The probe nbsp1 (10 pt
  text around a 14 pt no-break space, in the body and in a table cell) steps
  15.23 and 12.37 against Word's 15.12 and 12.48 (Ream before: 11.50).
  Corpus against 76755f0: under each profile one document changes,
  bug65649.docx. Two of its table rows hold that construct ("3,42 %",
  "метилацетат 75 %"), and each grows 1.9 to 2.3 pt on pages 150 and 157,
  with no page moves. Decks: no change.
- **Open:** the line values of Word's faces that Ream's table lacks: Andale
  Mono, Bauhaus 93, Lucida Sans Typewriter and PT Mono rows still differ on
  the probes by their own lines, not by their blanks.

### The step between lines of two faces — 2026-12-16, reamkit 1.37.1 (v1 after a47bf51)

- **Finding, no change:** Word for Mac steps from one line to the next by
  the upper line's part below its baseline and the lower line's part above,
  each face's own split of its line, the rule Ream already follows. At 72 pt
  (probes split1, split2) every pair lands within Word's grid of 1/300 inch
  (seven 2048ths): MS Gothic into Segoe UI Symbol 2806 against 2802, back
  2574 against 2578; STIX Two Math into Segoe UI Symbol 2697 and back 2587,
  both exact; Arial into and out of STIX Two Math, Segoe UI Symbol, Apple
  Symbols, Menlo, Arial Unicode MS, Cambria Math, MS Gothic, Meiryo, Yu
  Gothic, Calibri and Times New Roman likewise. From 9 to 30 pt (sweep1,
  sweep2), with MS Gothic regular and in Word's own bold, every step falls
  within 0.31 pt of the rule; over 55 rows the baselines never drift more
  than 0.26 pt from it, and the nearest 1/300 inch of the rule's position is
  Word's in three rows of four. The open item named "STIX Two Math into
  Segoe UI Symbol, Ream 16.42, Word 16.08" was bold MS Gothic into Segoe UI
  Symbol (a misread row of emoji1): Word's grid, which sets the same step
  16.32 in sweep2.
- **Skills:** none.
- **Checks:** `tests/line-steps.test.ts` holds the 72 pt pairs and Word's own
  bold of MS Gothic; it passes on the parent, as a finding with no change
  should.
- **Open:** Word's grid itself (each baseline on the nearest 1/300 inch, one
  step off in a row of four) is not modelled: within 0.12 pt a line, no
  drift.

### A face's own emoji arrows at the one width it draws them at — 2026-12-16, reamkit 1.37.1 (v1 after a47bf51)

- **Change:** Word for Mac draws every emoji arrow of Menlo at 7.22 pt at 12
  pt, regular and bold (its cell, 1233 of 2048 units), of Arial Unicode MS
  at 8.55 (1460, as the face's program has it), of MS Gothic and MS Mincho
  at half an em, with Word's own bold of those a fiftieth more (probe
  arrows2). Ream drew them at its stand-ins' widths: Cousine's 0.6 em for
  two, the math face's 0.75 or Noto Sans Symbols' 1.05 for the rest. Under
  `'word'` an arrow such a face draws itself is now set at that width
  (`wordOwnArrowEm`): one value a face.
- **Not changed:** the faces whose eight arrows differ in width keep the
  stand-ins' (Word, regular, 12 pt: Cambria and Cambria Math 11.05, 5.62,
  7.83 ×4, 9.88 ×2; Segoe UI Symbol 10.34, 5.67, 8.79 ×4, 10.35 ×2; Apple
  Symbols 5.88 to 8.96; Lucida Sans Unicode 6.36 to 14.46; Meiryo and
  Meiryo UI 5.67 to 12.0; MS PGothic, MS PMincho and MS UI Gothic 4.31 to
  8.02; STIX Two Math 11.38 but ↕ 6.28). One scale over the stand-ins'
  widths would make the eight's total Word's but leave single arrows a
  tenth to a quarter off, and for Lucida Sans Unicode, Meiryo and STIX Two
  Math it does no better than now. STIXGeneral Word sets in Cambria, as
  Ream does.
- **Skills:** none; the arrows' widths are not part of a skill's guidance.
- **Checks:** `tests/emoji-arrows.test.ts` (the width test fails on 93d2637).
  Probe arrows2 now gives Menlo 7.22, Arial Unicode MS 8.56, MS Gothic 6.0
  and bold 6.23. Corpus against v1 (93d2637): nothing changes under either
  profile, decks included.
- **Open:** the widths of the faces above whose arrows differ.

### A `w:sym` in a symbol face on that face's line — 2026-12-16, reamkit 1.37.1 (v1 after 3434bb3)

- **Change:** Word for Mac draws a `w:sym` of Wingdings, Webdings or Symbol
  in that face, on its line: three rows of Wingdings' ● in a Calibri run
  step 13.20 to 13.44 pt at 12 pt, as rows of the same characters typed in
  Wingdings do (probe symline1). Ream read the character as Unicode in the
  run's own faces and stood it on Calibri's line (14.65). The readers
  (`document-parser.ts`, and `doc-text.ts` for `sprmCSymbol`) keep the run's
  faces, which the document states and the writers use, and note the face
  on the run as `Run.symbolFont`; `withWordDefaultFont` sets the run in it
  under either profile, where it is a symbol face Word has. The table of
  lines held the right values: typed rows matched already. A symbol face's
  arrow is the glyph at its byte: Symbol's ↔ at AB is no longer drawn as
  Apple Color Emoji's.
- **Skills:** supply-fonts — a `w:sym` of a symbol face is set in that
  face under either profile, and `fontProviders` is asked for it.
- **Checks:** `tests/symbol-line.test.ts` (all three fail on the parent:
  the step, the face noted on the run, and the emoji rule). Corpus against
  the parent: eight documents under 'word', six under 'ream', every change
  a `w:sym` now drawn as the same character typed in its face — fdo78384's
  72 pt arrow 3.9 pt higher on Wingdings' line, Symbol's `1`, `2` and ♣ in
  its stand-in (tdf129912, tdf121441), Wingdings' □ and space in its
  stand-in (tdf123705, tdf103664), 🗷 with Word's own bold, which Wingdings
  has none of (2129393649), a Symbol ° on Symbol's line (53379.doc, 0.2 pt
  lower on later lines). No page count changes; decks unchanged.
- **Open:** the widths of Wingdings' and Symbol's own glyphs (a space, □, the
  digits) are the stand-in's; Word's are per-glyph metrics, not taken.

### U+FFFD read as Word reads it, and a symbol face's box in the text layer — 2026-12-16, reamkit 1.37.1 (v1 after 3434bb3)

- **Change:** Word for Mac draws U+FFFD in the run's face alone: its own
  glyph where the face has one (Verdana, Tahoma, Lucida Grande, Menlo, Arial
  Unicode MS, Malgun Gothic, Apple Symbols), else the face's missing glyph,
  blank (Arial 0.75 em, Calibri, Times New Roman, Courier New, Georgia an em,
  Cambria 1348 of 2048, Aptos, Helvetica, Segoe UI Symbol); never another
  face's (probes wsym3, symline1). Ream drew Arimo's visible glyph, 10.08 pt
  at 12 where Word leaves Arial's 9.0 blank. Under 'word' it is now the
  face's missing glyph at the width Word gives it (`wordTextMissingGlyphEm`,
  one width per face). In Symbol, Word reads a typed U+FFFD as byte FD, the
  brace's middle (`wordSymbolChar`); a `w:sym` read as U+FFFD stays the
  missing glyph. In the text layer, every box of a symbol face's code is
  U+FFFD, as Word's PDF reads it, where Ream wrote the character code page
  1252 has at the byte (” for 94, € for Symbol's 80).
- **Skills:** supply-fonts — U+FFFD in a text face and in Symbol, and the
  text layer of every missing glyph (the sentence that said the text layer
  keeps code page 1252's character is replaced).
- **Checks:** `tests/word-font-substitute.test.ts` (the U+FFFD widths, Symbol's
  FD and the two text-layer tests fail on their parents). Corpus: U+FFFD in a
  text face changes nothing; the text layer changes form_footnotes.docx
  alone (” → U+FFFD twice), its pixels identical. Decks unchanged.
- **Open:** none known.

### A face's own emoji arrows on its line — 2026-12-16, reamkit 1.37.1 (v1 after cdf6e61)

- **Change:** Word for Mac draws the emoji arrows (↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪) of a
  face that has all eight in that face, on its line. Ream drew them in Noto
  Sans Symbols or the math face and stood them on that face's line (Menlo's
  at 21.2 to 24.6 pt at 12 pt) or on Cambria Math's. An arrow the named face
  draws itself is no longer set on the math face's line, and Word's table
  of lines has Menlo (1901 + 483 of 2048), Apple Symbols (1365, 171, 512),
  STIX Two Math (its typo line, 1561, 512, 487) and Segoe UI Symbol (2210 +
  514): per-face values read from the faces, not per-glyph metrics.
- **Not changed:** a face Word lacks is judged in the face Word sets it in,
  as it was: Ream sets Hiragino Sans GB in Cambria first, whose regular
  draws them and whose bold does not. Hiragino Sans is a name Word has: on
  15.12 its run stood in HiraginoSans-W3 (probe has2), which has none of
  the eight. Today's Word set it in Cambria (emoji1, hira1), but that
  process met the name first in lowercase (named1, 11:18) and kept that
  choice; of 600 names only Hiragino Sans and Hiragino Mincho ProN differ
  between the two days, both first met in lowercase today.
- **Skills:** none; the faces' lines are not part of a skill's guidance.
- **Checks:** `tests/emoji-arrows.test.ts` (the line test fails on cdf6e61:
  14.40 against Menlo's 13.97). Probe emoji1 now steps Menlo 13.97 (Word
  13.92 to 14.16), Apple Symbols 12.0 (12.0), STIX Two Math 15.0 (14.88 to
  15.12), Segoe UI Symbol 15.96 (15.84 to 16.08). Corpus against cdf6e61:
  nothing changes under either profile.
- **Open:** the arrows' widths (Word draws Menlo's at Menlo's 0.6 em, Ream
  at its stand-in's 0.75); the step from STIX Two Math's line into Segoe UI
  Symbol's (Ream 16.42, Word 16.08); whether Word looks up Hiragino Sans
  and Hiragino Mincho ProN by case, to settle in a fresh Word.

### Songti's line — 2026-12-16, reamkit 1.37.1 (v1 after 959f5ec)

- **Change:** Songti SC and Songti TC, the system's, are East Asian faces
  Word for Mac sets on its rule for one: 1.3 times their hhea line (1060 +
  340 of 1000), the gap left out, 21.84 pt at 12 pt. Ream had no line for
  them and set their Han on MS Mincho's, 15.56 pt. They are in Word's table
  of East Asian lines now by the names their files give (Songti SC, 宋体-简,
  宋體-簡, Songti TC, 宋体-繁, 宋體-繁), as AppleGothic is; the line is
  per face, not per glyph. A Word document stands on these lines under
  either profile.
- **Skills:** none; the faces' lines are not part of a skill's guidance.
- **Checks:** `tests/songti-line.test.ts` (fails on 959f5ec). Word's PDF
  of our probe named1 steps 20.64 into a row of Songti SC after a row of
  Malgun Gothic, 21.84 into Songti TC's after it and 22.08 into the Malgun
  row after that; Ream now steps 20.54, 21.84 and 22.06. Corpus against
  959f5ec: nothing changes under either profile (no document names Songti).
- **Open:** Songti SC Black, Songti SC Light and Songti TC Light are face
  names Word knows, not families it draws Han in; left out.

### A symbol font's own code read under 'ream' too — 2026-12-16, reamkit 1.37.1 (v1 after 9d59f50)

- **Change:** Word draws a symbol font's own code typed into its text
  (U+F0A7 in Symbol, as tdf129912's footnote holds) as the glyph at its
  byte, ♣, as it draws a `w:sym` of it. Ream read it so under `'word'`
  only; under `'ream'` it drew Arimo's missing glyph, a box. A Word
  document's text is now read for those codes under any profile
  (`withSymbolCodesRead`), in the body, the bands, the notes and the
  comments, and in the flow the font fetch reads (`flowAsTypeset`); the
  rest of its text in a symbol font is drawn as written under `'ream'`, and
  a code at a byte the font has no glyph at stays its missing glyph.
- **Skills:** `supply-fonts` says what `'ream'` reads.
- **Checks:** `tests/word-font-substitute.test.ts` (fails on the commit
  before). Corpus against 9d59f50: under `'ream'` four documents draw what
  `'word'` draws where they drew a box, each a dropped character fewer:
  tdf129912's ♣, tdf171762's ☑ and ☒, tdf126723's note mark (Symbol's
  space and `*`) and Cool15788_symbolContentControl's Wingdings face.
  Nothing changes under `'word'`, nor in the decks.
- **Open:** under `'ream'` a symbol font's text as written (Symbol's `a`)
  is still drawn as itself, by decision.

### Missing glyphs blank, as Word draws them — 2026-12-16, reamkit 1.37.1 (v1 after f49175d)

- **Change:** Word for Mac's PDFs draw every missing glyph blank, though
  Arial's and SymbolMT's are boxes in the fonts (our probes symbox1, sym4,
  wsym1 to wsym3), each as wide as its face's: a symbol font's code
  (U+F0xx) in an ordinary face, typed or a `w:sym`, is that face's (Arial
  0.75 em, Calibri 0.507, looked for nowhere else); a byte Wingdings 2 or 3
  has no glyph at (FA–FF, F1–FF, 7F) and Wingdings' and Webdings' 7F are
  half an em; a `w:sym` a picture face cannot draw (Wingdings `2192`) is
  that face's, read as U+FFFD. Ream drew the stand-in's box, or the code in
  the run's face (an arrow where Word draws nothing). A `w:sym` a picture
  face cannot draw is now U+FFFD set in that face, in `.docx` and `.doc`
  (`symbolFontChar`, `symbolFaceLacks`); under `'word'` each of these is a
  face of boxes at Word's width (`wordSymbolBox`, `wordMissingGlyphEm`),
  and a face of boxes is embedded with its missing glyph left without an
  outline (`subsetTtf`'s `blankNotdef`), so Symbol's boxes and the boxes
  of a charset-02 face Word lacks are blank too. Under `'ream'` a symbol
  font's missing glyph is blank at its stand-in's width (Arimo's, a box,
  stood in for Symbol). In the text layer an ordinary face's code reads as
  U+FFFD. A `w:sym` of Symbol outside its bytes is read through the Windows
  code pages, as Symbol's text: `03B1` is ⟨ (byte E1 of 1253), `2022` byte
  95 (Symbol's missing glyph), `2192` in no code page Symbol's missing
  glyph (wsym2); Ream drew α, • and → as themselves.
- **Skills:** `supply-fonts` gives the missing glyphs, their widths and
  the blank, and Symbol's `w:sym` outside its bytes.
- **Checks:** `tests/symbol-fonts.test.ts`, `tests/ttf-subset.test.ts`,
  `tests/word-font-substitute.test.ts` (each new check fails on the commit
  before it). On wsym2 and wsym3 every box is blank and as wide as Word's,
  Symbol's row draws Α β ⎝, two blanks, ⟨ Α ⎝ • α as Word does, and the
  line of a `w:sym` Symbol at empty bytes steps 14.59 pt against Word's
  14.4 (14.65 before). Corpus against fbfe044: form_footnotes.docx alone
  changes; its seven `w:sym` Symbol F094 (an empty byte) are set in Symbol,
  0.6 em, on Symbol's line, and the last row of the official-use table moves
  to page 2 under `'word'`; under `'ream'` they are blank (they were blank
  only because Tinos's missing glyph is). tdf105035_framePrC's private-use
  spaces (U+F020 in Times New Roman) are drawn in a face of boxes, pixel for
  pixel as before. The decks do not change.
- **Open:** a literal U+FFFD in an ordinary face is its missing glyph in
  Word (Arial 9.0 pt at 12 pt, blank), where Ream draws Arimo's �; Symbol's
  literal U+FFFD is the glyph at byte FD in Word; the text layer of a
  Symbol box reads code page 1252's character (Word's PDF U+FFFD); Georgia's
  missing glyph is 1 em, Tinos's 0.778; Webdings' and Wingdings' lines in
  Ream run 0.8 to 1.7 pt taller than Word's.

### Emoji arrows an em wide — 2026-12-16, reamkit 1.37.1 (v1 after 9bf4635)

- **Change:** Word for Mac draws the emoji arrows `↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪` in
  Apple Color Emoji, an em wide (Word's own bold a fiftieth wider) and on
  that face's line, 1.3125 of the size, wherever the run's face has not all
  eight: Arial's, Calibri's and Times New Roman's `↔ ↕` too, and Cambria
  Bold's (probes arrows1 and emoji1, 15 faces). Regular Cambria, Cambria
  Math, Menlo, MS Gothic, Segoe UI Symbol, Apple Symbols, STIX and the
  other faces that map all eight draw them themselves. Ream set them at its
  stand-ins' widths (Arimo's `↕` half an em) on the run's line. Under
  `'word'` they now take the em, the glyph on hand scaled to it, and Apple
  Color Emoji's line (`WORD_EMOJI_FACE`, `wordDrawsEmoji`); the faces that
  draw them are a list by cut (`WORD_MAC_ARROW_FACES`), read from the cmaps
  of the faces Word ships and the system's. No new face.
- **Skills:** `supply-fonts` names the emoji arrows and their em.
- **Checks:** `tests/emoji-arrows.test.ts` (the width and line checks fail
  on 9bf4635). On emoji1, every row Word draws in Apple Color Emoji is 12.0
  pt a glyph (12.24 bold) as in Word, the step 15.75 against Word's 15.6 to
  15.84. Corpus against 9bf4635: nothing changes under either profile (no
  document of it holds an emoji arrow).
- **Open:** a face Word lacks is judged by its name, not by the face Word
  sets in its place (Hiragino Sans is Cambria in Word, which draws them);
  the faces that draw them themselves keep Ream's stand-ins and their lines
  (Menlo's arrows in Noto, 24.6 pt a line where Word's is 13.9).

### White arrows in the math face — 2026-12-16, reamkit 1.37.1 (v1 after 444cfc7)

- **Change:** Word for Mac draws `↯` and the white arrows `⇫` to `⇰`, which
  no symbol font has a byte of, in Cambria Math; Ream drew them in Noto Sans
  Symbols 2. They are now the math face's (`scripts.ts`). The white arrows a
  Wingdings byte is read as (`⇦ ⇧ ⇨ ⇩ ⇪ ⇳`) keep the second symbol face.
- **Skills:** `supply-fonts` names the white arrows among Cambria Math's.
- **Checks:** `tests/arrows-face.test.ts` (fails on cca535e); probe arrows1
  draws them in Noto Sans Math, bold widened as Word widens Cambria Math's.
  Corpus against cca535e: nothing changes under either profile.
- **Open:** Noto Sans Math's arrows are wider than Cambria Math's (7.94
  against 7.32 pt for `⇫`); not matched, by decision (no per-glyph metrics).

### Symbol characters in .docx and .doc — 2026-12-16, reamkit 1.37.1 (v1 after 65f6775)

- **Change:** a `w:sym` was read through the reader's own table of 25
  Wingdings bytes, 20 of them as other signs than the face draws, with
  Wingdings 2 and 3 and Webdings read as Wingdings: every other byte of the
  four was a private-use code no font draws, and the character was lost. It
  now reads through the symbol fonts' tables (`symbolFontChar`), by the
  family's name or its PostScript one, and a bare byte (`00E8`) as its
  private-use spelling, as Word draws it (probe wsym1). A `.doc` holds the
  character as `(` under `sprmCSymbol` (the font, then the code), which the
  reader did not read: every symbol of a `.doc` was set as `(` (1136 on
  wsym1 as Word saved it); it is now read the same way. In an ordinary face
  Word draws the code as the character it is, in that face, and keeps the
  sprm so in a `.doc` (probe wsym2): such a character is a run of its own in
  the face. Every `w:sym` is a run of its own, but one after a note's
  reference stays the reference's own mark (`w:customMarkFollows`).
- **Skills:** `supply-fonts` says a `w:sym` and `sprmCSymbol` read through
  the symbol tables.
- **Checks:** `tests/symbol-fonts.test.ts` (6 of the new checks fail on
  65f6775). Corpus against 65f6775: 9 documents change under each profile,
  no page moves; the characters that were lost come back (`160(C` is
  `160°C` in poi-doc/53379.doc, the check boxes of tdf123705, the custom
  footnote marks of tdf129912 and tdf121441), 6 report one loss fewer.
- **Open:** a code above 0xFF in a symbol face, and F0xx in an ordinary
  one, are drawn by Word as the face's missing glyph (a blank), and by Ream
  as the character or a box; α in Symbol through `w:sym` is ⟨ in Word (the
  code page's byte); the empty bytes of Wingdings 2 and 3 are boxes; under
  the `'ream'` profile, text set in a symbol font (a `w:t` of U+F0A7 in
  Symbol, tdf129912) is not read through its table.

### AppleGothic's and STSong's Latin at their own widths — 2026-12-16, reamkit 1.37.1 (v1 after e0b02cc)

- **Change:** Word for Mac sets the Latin of AppleGothic and STSong in the
  face itself, as it does AppleMyungjo's. Over the prose of the guides
  (92 675 characters) AppleGothic is 4 % wider than Arimo, which drew it, and
  STSong 2 % wider than Tinos. Word has no bold or italic of either: its PDF
  of the probes agothic2 and stsong2 sets the italic at the upright's width
  and the bold a fiftieth of an em wider a glyph. Each cut of the stand-in is
  scaled to the face's own widths in `OWN_WIDTH_SCALES` (per-cut factors, no
  glyph metrics).
- **Skills:** `supply-fonts` names both beside AppleMyungjo.
- **Checks:** `tests/ea-latin-width.test.ts` fails on 8401fec. On the
  probes' prose sentence Ream ran 3.4 % short in AppleGothic and 1.1 % in
  STSong; now 0.6 % and 0.7 % long. Corpus (1156 .docx/.doc, 91 decks)
  against e0b02cc: nothing changes under either profile.
- **Open:** figures differ from the prose: AppleGothic's are wider than its
  scale says (Ream 5 % short on a line of them), STSong's narrower (3 %
  long).

### Hangul after a named East Asian face — 2026-12-16, reamkit 1.37.1 (v1 after 8401fec)

- **Change:** where a run's eastAsia slot names a face without Hangul, Word
  for Mac draws it in Malgun Gothic, but in Batang after Times New Roman and
  the proportional Mincho, Song and Ming faces (MS PMincho, SimSun,
  PMingLiU, Yu Mincho, Hiragino Mincho, Songti, STSong), and in Malgun
  Gothic Semilight after the light Gothics (Hiragino Sans W0 to W3, Yu
  Gothic Light). Their monospaced siblings (MS Mincho, NSimSun, MingLiU,
  KaiTi) go to Malgun Gothic, and so do Georgia, Cambria and Garamond. No
  class of the face says it, so the names are a measured list
  (`WORD_MAC_HANGUL_FROM`, 59 names; `WORD_MAC_HAN_FROM`: Noto Sans Yi's
  Han in MS Gothic). The line is the drawing face's too: Hangul in a run that
  names MS Mincho stands on Malgun Gothic's 20.75 pt at 12 pt, not on MS
  Mincho's 15.6, which Ream took for every script of a face it has a line
  for (`wordEastAsianDrawingFace`).
- **Skills:** `supply-fonts` step 3 says so.
- **Checks:** `tests/east-asian-named.test.ts` fails on 8401fec. On the
  `named1` probe (614 names, every one Word has), Ream's row steps were
  within 0.3 pt of Word's in 453 of 579 rows, and now in 538. Corpus (1156
  .docx/.doc, 91 decks) against 8401fec: nothing changes under either
  profile.
- **Open:** system faces that draw their own Han or Hangul have no line here
  (Songti SC and TC: Word 20.6 and 21.8 pt, Ream 15.6), so they keep the
  fallback's line.

### Arrows in Word's math face — 2026-12-16, reamkit 1.37.1 (v1 after 30fec8c)

- **Change:** Word for Mac draws the arrows (U+2190–21FF) a run's face lacks
  in Cambria Math, all 112 of which Noto Sans Math stands in for. Ream sent
  them to the two symbol faces, which hold ← to ↙ and the white arrows and no
  more, so ↚ ↦ ⇒ ⇄ and 87 others came out as boxes in an Arial, Calibri or
  Times New Roman run, and so did the arrows of the Symbol font (↵ ⇐ ⇔). The
  block is now split by the face that holds each: ← to ↙ to the first symbol
  face, ↯ and the white arrows the Wingdings bytes are read as (⇦ ⇧ ⇨ ⇩ ⇪ ⇳)
  to the second, which drew them before, and the rest to the math face, on
  Cambria Math's line and widened as its own bold under `'word'`. ↨, which
  every Latin stand-in has, fetches no face.
- **Skills:** `supply-fonts` step 3 names ⇒ and ↦ among what Word draws in
  Cambria Math.
- **Checks:** `tests/arrows-face.test.ts` fails on 30fec8c. On the `arrows1`
  probe (six faces, plain and bold) no arrow is a box. Rows Word draws only
  in Cambria Math step 14.1 pt at 12 pt in Ream, as in Word; Ream drew boxes
  on a 13.8 pt line before. Wingdings and Wingdings 3 bytes keep Noto Sans
  Symbols 2's shapes, pixel for pixel. Corpus (1156 .docx/.doc, 91 decks)
  against 30fec8c: nothing changes under either profile.
- **Open:** Word draws the emoji-property arrows (↔ to ↙, ↩ ↪) in Apple
  Color Emoji at 1 em, on a line of about 15.6 pt. Noto Sans Math's arrows
  are about 13 % wider than Cambria Math's. Text ⇦ to ⇰ are drawn in Noto
  Sans Symbols 2, not the math face. A `w:sym` byte of Wingdings outside the
  reader's own small table (⇦ at F0EF, for one) is read as its private-use
  code point and drawn as nothing.

### AppleGothic's own Hangul and Han — 2026-12-16, reamkit 1.37.1 (v1 after fb158d8)

- **Change:** AppleGothic, the system's, has Hangul, Han and Kana of its
  own, and Word for Mac draws them in it, making its bold itself (each glyph
  a fiftieth of its 1000-unit em wider). Its family is named only in the Mac
  platform's records, which kept it out of the faces Word draws Hangul and
  Han in. A bold AppleGothic run's Hangul fell to Malgun Gothic's own bold,
  no wider, and stood on Malgun Gothic's 20.75 pt line at 12 pt, where Word
  sets AppleGothic's 18.96. AppleGothic is now among Word's Hangul and Han
  faces, with its line in the East Asian line table. STSong's Han and Kana,
  left out the same way, are now widened as STSong's bold (41/2048 em)
  rather than as MS Mincho's (40/2048).
- **Skills:** `supply-fonts` step 2 lists AppleGothic among the faces Word
  bolds itself, and Batang's Hangul with MS Mincho's Han.
- **Checks:** `tests/applegothic-bold.test.ts` fails on fb158d8. On the
  `agothic1` probe, AppleGothic's Hangul, Han and Kana match Word to a unit,
  plain and bold, and its line step is 18.9 pt, as in Word. Corpus (1156
  .docx/.doc, 91 decks) against fb158d8: nothing changes under either
  profile.
- **Open:** Word draws a named STSong's Hangul in Batang, as it does Times
  New Roman's; 22 other named Latin faces go to Malgun Gothic. Not modelled.
  AppleGothic's and STSong's Latin widths differ from their stand-ins'.

### Han and Hangul with no eastAsia face — 2026-12-16, reamkit 1.37.1 (v1 after 85ef786)

- **Change:** where no layer of a run's cascade names the eastAsia slot,
  Word draws the Han, Kana and Hangul its Latin face lacks by that face's
  class, from the PANOSE of its regular cut: after a roman face (Times New
  Roman, Georgia, Helvetica, and any face Word does not have) Batang and MS
  Mincho; after a sans face Malgun Gothic and MS Gothic; after a monospaced
  face Malgun Gothic and MS Mincho. A slot that names a face, or points at
  the empty theme font of Word's own Office theme, keeps Malgun Gothic and
  MS Mincho, except that Times New Roman's Hangul is Batang's. Under
  `'word'` Ream set all of these lines on Noto's 17.4 pt at 12 pt; Word sets
  Batang's and MS Mincho's at 15.6 and Malgun Gothic's at 20.75. Ream also
  left a bold run's Hangul unwidened where Word's own bold of Batang adds
  40/2048 em. `WORD_MAC_LATIN_CLASS` holds the class of each face Word has;
  `wordEastAsianFace` picks the face.
- **Skills:** `supply-fonts` step 3 says so.
- **Checks:** `tests/east-asian-unset.test.ts` fails on 85ef786. On the
  `eaunset1` probe (52 Latin faces) every line step matches Word to 0.1 pt
  and every width to a unit, plain and bold. On `hangul3` the bold Times New
  Roman row now matches Word's 2088. Corpus (1156 .docx/.doc, 91 decks)
  against 85ef786: one document changes, with no page moves, and it changes
  under both profiles because a .doc is typeset by Word.
  F13-word-number-formats.doc's Korean list markers name Times New Roman in
  eastAsia, so they now stand on Batang's line; its pages after them pull
  back by one to three lines, and it is still 12 pages.

### Consolas at its own width — 2026-12-16, reamkit 1.37.1 (v1 after 496fa41)

- **Change:** Consolas is fixed-pitch at 1126 of 2048 units in every cut, and
  Cousine, which stands in for it, at 1229. So every line of Consolas ran 9 %
  longer than Word's under both profiles: a listing's long lines wrapped
  where Word's fit, and its text crossed tab stops Word's did not reach.
  Cousine is now narrowed to Consolas's cell in every cut
  (`OWN_WIDTH_SCALES`), as it is widened to Lucida Console's. The source is
  Word for Mac's own Consola, Consolab, Consolai and Consolaz.
- **Skills:** `supply-fonts` step 2 says so.
- **Checks:** `tests/consolas-width.test.ts` fails on 496fa41. The `enem3`
  probe's Consolas rows match Word to a unit, letters, dashes and blanks.
  Corpus (1156 .docx/.doc, 91 decks) against 496fa41: two documents change
  under both profiles, with no page moves. tdf120344_FontTypes's list text
  and tdf131841_HighlightColorGroupedShape's "lightGray" and "darkMagenta"
  labels are narrower, each still centred in its shape with its highlight.
- **Remaining work:** none known.

### AppleMyungjo's Latin at the face's width — 2026-12-16, reamkit 1.37.1 (v1 after 65a4975)

- **Change:** Word sets AppleMyungjo's Latin in the face itself, proportionally
  in a roman, and Ream draws it in Tinos. AppleMyungjo's letters are wider:
  its space is 819 of 2048 units where Tinos has 512, and its figures 1309
  where Tinos has 1024. So a line of English came out 14 to 16 % short of
  Word's under both profiles. Word has no bold of the face and slants the
  upright for its italic. Each Tinos cut is now widened to the face's own
  widths, summed over the prose of the guides (105 000 characters): regular
  1.1711, bold 1.1011, italic 1.1658, bold italic 1.1383. This is the
  table of the Lucida faces, renamed `OWN_WIDTH_SCALES`. Under `'word'` a bold
  run keeps Word's own widening, 21/1025 em a glyph, on top.
- **Skills:** `supply-fonts` step 2 says so.
- **Checks:** all of `tests/applemyungjo-width.test.ts` fails on 65a4975.
  The probe (`myungjo1`, two English lines, every cut, 12 and 16 pt, Word for
  Mac's PDF) is now within 0.4 % of Word for running text and within 1.5 %
  for a line of figures. Before, it was 13.6 to 15.5 % short. Corpus (1156
  .docx/.doc, 91 decks) against 65a4975: no change under either profile,
  because no document names the face.
- **Remaining work:** a scale per cut cannot follow AppleMyungjo's wide
  figures and punctuation, so a line heavy in them stays up to 1.5 % short.
  Word's italic is the upright slanted, while Ream draws Tinos Italic's
  shapes at the face's width.

### The blanks of Courier New and Consolas at Word's widths — 2026-12-16, reamkit 1.37.1 (v1 after 1dc0218)

- **Change:** Courier New has neither an en nor an em space, and Word draws
  them in Cambria Math by the rule for a monospaced face without them, though
  Courier New has a bold of its own: Cambria Math has none, so a bold run's
  are 41/2048 em wider (2089 and 1065 of 2048), where Ream drew Arimo Bold's,
  no wider. Lucida Sans Typewriter and PT Mono do the same: they are the only
  other faces of Word's with a bold, neither blank and PANOSE monospaced
  (`WORD_MAC_BOLD_FACE_BLANKS_FROM`). Consolas has all four blanks at its
  cell, 1126 of 2048 units, bold or not, where Ream drew Arimo's whole em,
  half an em, a fifth and a twelfth (`wordBlankWidth`). Measured in Word for
  Mac's PDF of probes enem3 and enem4, 12 and 20 pt, plain and bold.
- **Skills:** `supply-fonts` step 2 says so.
- **Checks:** `tests/word-mono-blanks.test.ts` fails on 1dc0218. Corpus (1156
  .docx/.doc, 91 decks) against 1dc0218: no change under either profile. On
  the probes the en and em spaces of the three faces and the four blanks of
  Consolas match Word to a unit.
- **Remaining work:** Cambria Math's thin and hair spaces (341 and 114 of
  2048), which Word draws for these faces, stay Arimo's: matching them would
  store Cambria Math's metrics. Consolas's stand-in is Cousine unscaled, 1229
  of 2048 units a glyph where Consolas has 1126, so every Consolas line runs
  9 % long under both profiles.

### The blanks of the Japanese faces at Word's widths — 2026-12-16, reamkit 1.37.1 (v1 after da4acef)

- **Change:** Under `'word'` a blank of MS Gothic or MS Mincho was drawn in
  whatever face had one: Arimo's thin and hair spaces, a fifth and a twelfth
  of an em, where Word sets MS Gothic's at its half-em cell; a bold em space a
  whole em widened, where Word sets it at half an em widened (1064/2048). MS
  PGothic, MS PMincho and MS UI Gothic: Word sets the en and em spaces at the
  face's en and em dashes, 129 and 171 of 256 units, not its own 128 and 256,
  and the thin, hair and ideographic spaces at its own 32, 16 and 170, which
  Arimo and Noto do not share. Measured in Word for Mac's PDF (probes
  enem1–4: 8 to 48 pt, plain and bold, with and without Japanese in the
  document, the Japanese name ＭＳ ゴシック too): no context but the bold
  changes a width. `wordBlankWidth` gives them; `runFaces` draws each such
  blank at it whichever face draws it (`atWidth`), and `facesForRun` keeps a
  run's own face at a width of its own. The hair space joins the blanks Word's
  own bold leaves unwidened, as the thin space is.
- **Skills:** `supply-fonts` step 2 says so.
- **Checks:** `tests/word-blanks.test.ts` fails on da4acef, but the
  default-profile case. Corpus (1156 .docx/.doc, 91 decks) against da4acef:
  no change under either profile. On the probes every blank of the five faces
  matches Word to a unit (the hair space 6 units short in the PDF, its /W
  rounded under a sixfold squeeze; the layout is exact).
- **Remaining work:** MS PGothic's dashes and every other glyph are Arimo's,
  not its own; Word sets them at its proportional widths.

### Hangul at the width of the face Word draws it in — 2026-12-16, reamkit 1.37.1 (v1 after 1bbdd2b)

- **Change:** Noto Sans KR, which stands in for every face of Hangul, sets a
  syllable and a jamo at 920 of 1000 units. Word sets them at one em in
  Malgun Gothic, the face it draws Hangul in for a run whose face has none,
  and in Batang, Gulim, Dotum, Gungsuh and Arial Unicode MS; at 865/1000 in
  Apple SD Gothic Neo and 1024/1025 in AppleMyungjo, the system's; a
  halfwidth jamo at half an em (Word for Mac's PDF of our probe, 16 faces
  plain and bold, and each face's `hmtx`). Under `'word'` the stand-in is
  drawn at that width (`wordHangulWidth`, `WORD_MAC_HANGUL_EM`), Word's own
  bold widening from it, and a run is cut where one face is drawn at two
  widths. The default profile keeps Noto Sans KR's width.
- **Skills:** `supply-fonts` step 3 says so.
- **Checks:** `tests/hangul-width.test.ts` (Malgun's em, Gulim's, Apple SD
  Gothic Neo's, the halfwidth jamo, Gulim's own bold) fails on 1bbdd2b, but
  the default-profile case. Corpus (1156 .docx/.doc, 91 decks) against
  1bbdd2b: default and decks unchanged; under `'word'` one document,
  F13-word-number-formats.doc, its Korean list markers as wide as the Han
  ones, no page moves. The probe's 32 rows match Word's widths but two.
- **Remaining work:** Word draws a Times New Roman run's Hangul in Batang,
  not Malgun Gothic, and with the eastAsia slot unset a serif face's in
  Batang and a sans face's Han in MS Gothic (our probe): the bold of it is
  40/2048 em wider and its line Batang's, which Ream does not model.
  AppleGothic, the system's, has no bold, and Word widens it by 41/2048.

### Monotype Sorts and Zapf Dingbats from the one Dingbats table — 2026-12-16, reamkit 1.37.1 (v1 after 9f3360b)

- **Change:** Monotype Sorts (Word's) and ZapfDingbats are ITC Zapf
  Dingbats' 201 pictures at the same bytes: Monotype Sorts' glyph names,
  byte by byte, are the same `aNN` at the same codes. The PDF reader read
  ZapfDingbats whole; metafiles, list markers and slides read both through
  nineteen bytes shared with every symbol face, most of them wrong (`o` □
  for ❏, `s` ▪ for ▲, `ü` ✔ for ➼), and drew `o`, `r`, `s` and `w` as
  squares and diamonds they are not. The table moved from
  `src/pdf-reader/dingbats.ts` to `src/core/fonts/dingbats.ts`, which both
  sides import; core reads every byte through it, and draws as a shape only
  `l`, `n` and `u`, the outlines that are one. Under `'word'` a run's text is
  read as Word for Mac reads it (our probe): Monotype Sorts at the byte or at
  U+F0xx as its glyph; Zapf Dingbats, which Word has no face of, at the byte
  as the picture drawn in a face that has it, but no U+F0xx code (U+FFFD in
  Word's PDF), and Word reads the name `ZapfDingbats` as Zapf Dingbats
  (`WORD_ALIASES`); `ITC Zapf Dingbats` is a name Word does not know, set as
  letters.
- **Skills:** `supply-fonts` step 2 says Monotype Sorts and Zapf Dingbats
  are read through ITC Zapf Dingbats' encoding.
- **Checks:** `tests/dingbats.test.ts` (every byte in both spellings and three
  names, the shapes, Word's reading, a document's runs under `'word'`) fails
  on 9f3360b. Corpus (1156 .docx/.doc, 91 decks, ZapfDingbats.pdf) against
  9f3360b: no change under either profile; the one corpus file naming such a
  face names `ITC Zapf Dingbats`. On our probe Ream reads the four names as
  Word does, but for U+008A.
- **Remaining work:** Word reads U+0080–009F in these faces too (U+008A is
  ❲), as Ream reads no face; a font-table entry naming Monotype Sorts as a
  symbol font's alternative is unmeasured.

### Mathematics in Noto Sans Math, on Cambria Math's line — 2026-12-16, reamkit 1.37.1 (v1 after 01d1a89)

- **Change:** the mathematical characters the Latin substitutes lack (`∈ ∀ ⟨
  ⨁ ⦃`) were a box in every one of them. Word for Mac draws them in Cambria
  Math, at its widths, on its line (1946 over 455 of 2048: an Arial or Times
  New Roman line holding one grows to it, a Calibri or Verdana one does not)
  and, in a bold run, as its own bold of Cambria Math, 41/2048 em wider (our
  probes). The remote provider now fetches Noto Sans Math from the same CDN
  as the other Noto faces, no new dependency, for the mathematical operators,
  Miscellaneous Mathematical Symbols A and B, the supplemental arrows and the
  supplemental operators, but not for the sixteen operators every Latin
  substitute draws (− ≤ ≥ ≠ ≈ ∑ √ ∞ …). Under `'word'` what it draws stands
  on Cambria Math's line, not its own 1.49 em, and a bold run widens it as
  Word does. Mathematical Symbols B moves from Noto Sans Symbols 2, which has
  3 of its 128 characters, to the math face, Wingdings `t` with it; a
  mathematical letter (𝑥) is drawn from it too once the document has fetched it.
- **Skills:** `supply-fonts` step 3 names the mathematical characters among
  what a writing-system face is fetched for.
- **Checks:** `tests/math-face.test.ts` (block routing, no fetch for what the
  Latin faces draw, one fetch of Noto Sans Math, Cambria Math's line under
  `'word'`, Word's own bold of it) fails on 01d1a89; `tests/symbol-fonts.test.ts`
  routes Wingdings `t` to the math face. Corpus (1156 .docx/.doc, 91 decks)
  against 01d1a89: decks unchanged under both profiles; four documents under
  `'word'`, three under the default, no page moves. tdf126723's `∗` is drawn
  (a loss less); bug59058 and bug57031 draw `⋯` and `⎷` where boxes stood and
  set OMML variables (𝑘 𝑃 α) as the math face's italic, read back in the
  text layer, where they were U+FFFD; `⎷`, a stacking piece, reaches into the
  line above, as Cambria Math's does.
- **Remaining work:** Noto Sans Math's advances differ from Cambria Math's by
  −23 % to +33 % (`⋅ ≤` narrower, `∅ ⦃ ⨁ ∧` wider), so a line of
  mathematics ends elsewhere than Word's; the arrows U+2190–21FF stay with the
  symbol faces, which lack 90 of 112; the mathematical alphanumerics (𝑥) are
  still set as the letters they stand for; ⤴ is Apple Color Emoji in Word.

### Word's own bold by its face's em, the system's faces and the en and em spaces — 2026-12-16, reamkit 1.37.1 (v1 after 8f72257)

- **Change:** Word's own bold of a face it has no bold of was 40/2048 em a
  glyph in every face. Measured against each face's own advances (47 faces,
  units per em 256 to 4096, our probes), it is a fiftieth of the face's em,
  to the nearest unit, half a unit up: 41/2048 in a face of 2048 units
  (Century, Lucida Console, Symbol, Arial Unicode MS) and of 4096, 40/2048 in
  one of 256 or 1024 (MS Gothic, Gulim), 20/1000, 21/1025 (AppleMyungjo),
  18/905 (Chalkduster); a plain run is set at the face's own advances. The
  faces of the system Word has with no bold get it too (AppleMyungjo, Arial
  Unicode MS, Impact, Andale Mono, the Noto faces of scripts; not Helvetica
  Neue nor STIX Two Text, whose bold is a variable font's, nor Hiragino Maru
  Gothic ProN, which Word does not have). The en and em spaces are widened by
  the face Word draws them in: a face with neither has them drawn by its
  PANOSE in Cambria Math (monospaced), Arial (sans) or Times New Roman, and
  only Cambria Math has no bold (`WORD_MAC_BLANKS_FROM`). The widened face's
  key names the widening and whether the en and em spaces are left, so two
  faces Word widens differently can share a substitute.
- **Skills:** `supply-fonts` step 2 says a fiftieth of the face's em (41/2048
  in most faces, 40/2048 in MS Gothic or Gulim), names the system's faces,
  and leaves the en and em spaces Word sets in Times New Roman or Arial.
- **Checks:** in `tests/word-font-substitute.test.ts`, the widening by units
  per em, the system's faces, the en and em spaces by the face drawing them,
  a laid-out em space of Century (left) and Lucida Console (widened), and
  Symbol's bold box at (1229 + 41)/2048 em fail on 8f72257 (five cases).
  Corpus (1156 .docx/.doc): the default profile unchanged; under `'word'`
  nine documents change, no page or loss moves, six only in their streams;
  a TOC's leaders (fdo69649, style-inheritance) now stop short of two-digit
  page numbers as they do of one-digit ones, and one line of bug59058 moves
  0.23 pt.
- **Remaining work:** MS Gothic and MS Mincho set U+2003 half or whole an em
  by context, and MS PGothic's at 171/256 em, which no table here explains;
  a monospaced face with a bold of its own (Courier New, Consolas) may draw
  its em space in Cambria Math and widen it, unmeasured; Cambria Math's
  41/2048 is taken at the face's own widening for a monospaced face of 256 or
  1024 units (1/2048 em short).

### Wingdings and Webdings read glyph by glyph — 2026-12-16, reamkit 1.37.1 (v1 after 1db8bce)

- **Change:** a run in Wingdings, Wingdings 2 or 3 or Webdings, and a list
  or slide bullet in one, was read through a table of 19 bytes shared by all
  of them and Monotype Sorts, so most of their pictures came out as the
  byte's Latin letter or a box, and some as the wrong shape (Wingdings `q`
  ❒ where it is ❑, `w` ◇ where it is a black diamond, `ü` the heavy check
  mark Webdings has). Each face now has its own table of all 224 bytes, the
  characters Unicode encoded for their pictures (as Wikipedia's Wingdings and
  Webdings articles tabulate them), each checked against the glyph names of
  Word's own fonts (`Microsoft Word.app/Contents/Resources/DFonts`): all 870
  agree. The plain circle and squares (Wingdings `l`, `n`, `o`, Webdings `g`,
  `c`) are read as ●, ■ and □ rather than the published MEDIUM BLACK CIRCLE,
  BLACK MEDIUM SQUARE and the white and black large squares: a page paints
  those as emoji, and Noto Sans Symbols 2's line is half as tall again as a
  Latin face's. Wingdings `ÿ`, the Windows logo, has no character. The shapes
  drawn as geometry are cut to those whose outlines are the shape (Wingdings
  `o`, `r`, `s` and Webdings `l` were not). Control pictures, Miscellaneous
  Mathematical Symbols-B and the planes' pictures from U+1F100 are sent to
  Noto Sans Symbols and Symbols 2. The `/ToUnicode` map of a subset now
  names the glyphs only planes 1 to 3 reach, so a picture beyond the BMP
  (the spider, U+1F577) reads back as itself where it read U+FFFD.
- **Skills:** `supply-fonts` step 2 says the four faces are read glyph by
  glyph and drawn in Noto Sans Symbols and Symbols 2, the logo having none;
  step 3 adds the pictures of the symbol fonts to what the symbol faces
  serve.
- **Checks:** `tests/symbol-fonts.test.ts` reads every byte of the four faces
  in both spellings, spot-checks each face, keeps the plain shapes plain,
  limits geometry to real shapes, sends the code points to the symbol faces,
  fetches Noto Sans Symbols 2 for a Webdings `!` under `'word'` and reads
  U+1F577 back from the page; `tests/numbering.test.ts` reads Word's gallery
  bullets (⮚ ❖ ✓ ▪ ❑ •). Eight fail on 1db8bce, and the `/ToUnicode` case
  fails with the new tables alone. Corpus: 1156 .docx/.doc under `'word'`,
  three change (two notdef boxes become ☺ and ☑/⮽, one ✔ becomes ✓), under
  the default profile one; the 91 decks and workbooks that name the faces,
  eight change under both profiles (arrowheads for Ø, triangles for dots, a
  black diamond for ◇, mailboxes and arrows in a .ppt), no page moves.
- **Remaining work:** Monotype Sorts and ZapfDingbats keep the old handful
  (their ITC encoding is in `pdf-reader/dingbats.ts`, which core does not
  import); a picture is drawn at Noto's advance, not the Wingdings glyph's;
  six code points (U+203B, U+203D, U+2042, U+2296, U+29B8, U+2E3F) have no
  glyph in Noto Sans Symbols or Symbols 2 and are left to the other faces.

### Word's own bold from its face's own program — 2026-12-16, reamkit 1.37.1 (v1 after 8a191ec)

- **Change:** Word's own bold of a face (bf3d660) was a font resource of its
  own: a document with plain and bold text in such a face embedded the face's
  subset twice, the bold one under a `/W` 40/2048 em wider than the program's
  `hmtx` (ISO 19005-2 §6.2.11.5 wants them to agree), each width rounded to a
  thousandth, so a glyph came out +39 or +41. It is now drawn from the face's
  own resource: its glyphs go into that subset, the PDF declares the face's
  widths, and the character spacing (`Tc`) adds the widening to each glyph
  exactly; a blank or a mark, which Word does not widen, is moved back in the
  `TJ` (`createFontMeasure`'s `drawn` face and `spacingUnits`). An equation's
  glyphs and a picture's words now clear the character spacing a run left.
  The SVG writer keys glyph outlines by the font's bytes, so Word's bold and
  a face of boxes define each glyph once.
- **Skills:** none change: no option, target or loss changes, and no skill
  tracks the measure, the layout's resources or the SVG writer.
- **Checks:** in `tests/word-font-substitute.test.ts`, a PDF with plain and
  bold Century under `'word'` embeds Arimo Regular once, and a widened face
  drawn from its own program shows `Tc` plus the blanks moved back (a whole
  and a fractional widening); both fail on 8a191ec. Bold probes: half the font
  objects, 45 % smaller, every bold glyph exactly +40/2048 em where it was
  +39 or +41; in SVG half the glyph definitions, every `<use>` unchanged.
  Corpus (1156 .docx/.doc), both profiles: the default profile unchanged;
  under `'word'` ten documents change, all smaller (3 % together), no page
  or loss moves; glyphs within 0.02 pt, a TOC leader's dots ending up to
  0.69 pt earlier, where the layout counted them.
- **Remaining work:** none.

### Symbol's empty bytes as Word's box — 2026-12-16, reamkit 1.37.1 (v1 after 21f7a65)

- **Change:** under `'word'`, a character Word reads into a byte SymbolMT has
  no glyph at (7F, 80 to A0, F0, FF: `€`, `‚`, `’`, `–`, `™`, `Ÿ` of code
  page 1252, `Ђ` of 1251, the no-break space, `ð`, `ÿ`, and Symbol's own codes
  U+F080 to U+F0FF written as they are) is read as Symbol's own code at the
  byte (`wordSymbolChar`) and drawn as a box (`wordSymbolBox`): the missing
  glyph of the face Symbol's text is set in, squeezed to SymbolMT's 1229/2048
  em; a bold one is Word's own bold of it, 40/2048 em wider. Measured in Word
  for Mac's PDF of a probe, one row per character: every one is SymbolMT's
  glyph 0, 1229 units, bold 1270; Word's PDF gives it no text. The text layer
  keeps the character code page 1252 has at the byte (`€` for 80), the
  document's own in a Western document. Word's own bold now widens a face's
  missing glyph too: a face without a space counted it among the blanks.
- **Skills:** supply-fonts: step 2 says how Symbol's empty bytes are drawn.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option, target or loss changes.
- **Checks:** in `tests/word-font-substitute.test.ts`, the box case (`€`, `–`,
  the no-break space, `ÿ` and U+F0F0 in Symbol are boxes 0.6 em wide, a bold
  one 40/2048 em wider, none under the default profile) and the reading case
  (`€` is U+F080) fail on 21f7a65; the text-layer case (a PDF of `a€a–aÿ` in
  Symbol reads back as `α€α–αÿ`) guards the characters. On the probe Ream's
  boxes are 1229 units where Word's are 1229, bold 1268 where Word's are 1270;
  macOS's renderer draws Word's boxes as Ream draws its own (poppler and MuPDF
  paint no glyph 0). Corpus (1156 .docx/.doc), both profiles: no page changes;
  under `'word'` ten documents change only in the width of glyph 0 in a
  widened face's `/W`.
- **Remaining work:** Symbol's Greek is drawn in the substitute's, Arimo's
  α 1184 units against SymbolMT's 1290.

### The Lucida faces as wide as they are — 2026-12-16, reamkit 1.37.1 (v1 after bf3d660)

- **Change:** Lucida Sans Unicode, Lucida Sans and Lucida Grande, which no
  open face matches, are set in Arimo widened to their own width, cut by cut
  (`LUCIDA_WIDTH_SCALES` in `remote-fonts.ts`, a family style's
  `widthScales`): over a line of English their regulars are 9.8 to 10 % wider
  than Arimo, their bolds and italics 8.5 to 9.3 % (Word for Mac's own files
  and the system's Lucida Grande; Lucida Sans Unicode has one face, which Word
  draws every style in). Lucida Console and Lucida Sans Typewriter,
  fixed-pitch at 1234 of 2048 units, scale Cousine's 1229. A tab's dot leader
  is now counted as its face draws it, at the face's and the run's scale and
  with the run's letter spacing; counted at the bare width, a stretched
  face's dots ran on past the page number.
- **Skills:** supply-fonts: step 2 says how the Lucida faces are set.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option, target or loss changes.
- **Checks:** in `tests/font-families.test.ts`, each Lucida family resolves to
  its substitute at its cut's scale; in `tests/word-font-substitute.test.ts`,
  a bold Lucida Sans Unicode TOC entry ("Headin 2:", hanging indent, right dot
  stop) ends past the indent's stop under `'word'` and the default profile,
  and its leader fills the way to the stop and no further. Both fail on
  bf3d660. Corpus (1156 .docx/.doc), both profiles: four documents change, no
  page count moves; fdo69649.docx and style-inheritance.docx draw the
  "Headin 2:" leader again, and every TOC line's dots end at its page number;
  fdo66781.docx's Lucida Grande list and bug59058.docx's Lucida Sans Unicode
  captions are a tenth wider, one caption wrapping onto a second line.
- **Remaining work:** none for these faces. Other faces with no metric twin
  are still drawn at the substitute's width.

### Word's own bold of a face it has no bold of — 2026-12-16, reamkit 1.37.1 (v1 after 184e20d)

- **Change:** under `'word'`, a bold run in a face Word for Mac has no bold
  cut of (102 families of its own fonts: MS PGothic, Gulim, MS Gothic, SimSun,
  KaiTi, Century, Lucida Sans Unicode, Franklin Gothic, Stencil, Symbol, the
  Wingdings…, by every name, `WORD_MAC_NO_BOLD`) is set as Word makes that
  bold: the substitute's regular, stroked, each glyph 40/2048 em wider, but
  the space, the no-break space, the thin space and the ideographic space.
  What counts is the face Word draws a character in: Han and Kana in a face
  without them fall to MS Mincho, so a bold Arial or Times New Roman run's
  Han is wider too, and Hangul to Malgun Gothic, which has a bold
  (`wordBoldWidening`; the faces holding Han and Hangul are read from the
  fonts' own tables). Measured in Word for Mac's PDFs of probes, one line per
  face plain and bold, 19 faces, units per em 256 to 2048; Yu Gothic's,
  Arial's and Calibri's own bolds keep their widths. The widening is a face
  of its own (`:wordBold`), so the measure, the PDF's widths and the SVG's
  advances agree. It replaces fc76226's wider squeeze of a half-width face's
  bold, which widened its spaces too. An embedded or supplied face of such a
  family is drawn in its regular the same way, and so is exact.
- **Skills:** supply-fonts: step 2 says how a bold run in such a face is set.
  `convert-documents`, `documents-to-markdown` and `pdf-compliance` are
  unchanged: no option, target or loss changes.
- **Checks:** in `tests/word-font-substitute.test.ts`, the bold MS PGothic
  and Gulim case (their regular, each letter wider, the space not) and the
  Han case (a half-width Gothic's, a bold Arial run's, not Yu Gothic's) fail
  on 184e20d's layout, and the half-width Gothic case now states the
  widening per letter; the rule's own case covers names, Han, Kana, Hangul
  and the blanks. On the bold probe Ream's PDF now gives each letter of MS
  Gothic, MS PGothic, Gulim and SimHei +41/2048 em where Word gives +40, the
  spaces +0, and a bold Arial run's Han +41. Corpus (1156 .docx/.doc): the
  default profile is unchanged; under `'word'` ten documents change, no page
  count moves. Bold Lucida Sans Unicode, Franklin Gothic Medium, Monotype
  Corsiva and bold Symbol or Wingdings bullets and checks are drawn in the
  regular, stroked and widened.
- **Remaining work:** the substitute's own width still differs from the face
  where no metric twin exists, and the bold no longer hides it: Arimo is 9 %
  narrower than Lucida Sans Unicode, so in fdo69649.docx (and
  style-inheritance.docx) the TOC line "Headin 2:" now ends at 197.2 pt
  before a hanging-indent stop at 198 pt and its tab stops there, where
  Word's face ends it at 201.7 pt and Word draws the dotted leader (Arimo
  Bold ended it at 198.01 pt); done in the entry above. Over Word's 59 bold-less Latin faces the
  regular widened is nearer Word than the substitute's bold in 38. Faces
  the system has with no bold (Hiragino Maru Gothic, AppleMyungjo, Arial
  Unicode MS) and the em space are unmeasured.

### Release 1.37.0 — 2026-11-30

- **Change:** `metadata.library_version` of all four skills, and the library
  version in `domain_map.yaml` and `skill_tree.yaml`, go from 1.36.1 to
  1.37.0, the release that first ships the skills and the family-aware chain.
  The `fixed-but-legacy-risk` entry names 1.37.0 as the fix. No guidance
  changes.
- **Checks:** the gate on the release commit, `tests/skills` among it.

### Repository distribution — 2026-11-30, after 1.37.0

- **Decision:** the maintainer asked for the skills page to work like
  mapforge.dev's (expo-arcgis): installable from the repository, not only
  from `node_modules`. `distribution: { mode: repo }` in `skill_tree.yaml`
  selects all four skills; `intent maintainer sync` generates
  `.claude-plugin/plugin.json` and `marketplace.json` (one plugin, `reamkit`,
  repository root as its source, the four skill paths), the same for
  `.cursor-plugin/`, and `.intent/skill-distribution.json`. Description,
  homepage (the site's AI agents guide), licence, keywords and author were
  added by hand; sync preserves them.
- **Consumer routes, as the site's "AI agents" guide gives them:** Claude
  Code `/plugin marketplace add alex-krassavin/reamkit` and
  `/plugin install reamkit@reamkit` (`--scope project` for a team);
  `npx skills add alex-krassavin/reamkit` or `./node_modules/reamkit` for
  Codex, Cursor, Gemini CLI and Copilot; copying the folders; TanStack Intent;
  the docs as `llms.txt`.
- **Not verified:** installing the plugin with the `claude` CLI and listing
  the skills with `npx skills` were both refused by this session's permission
  classifier. The layout matches Intent's generator and the working
  expo-arcgis marketplace; check `/plugin install reamkit@reamkit` once it is
  on main.

### Release 1.37.1 — 2026-12-07

- **Change:** `metadata.library_version` of all four skills, and the library
  version in `domain_map.yaml` and `skill_tree.yaml`, go from 1.37.0 to
  1.37.1, a patch that only moves fast-xml-parser from 5.12.0 to 5.12.1. No
  source a skill lists changes, and no guidance changes.
- **Checks:** the gate on the release commit, `tests/skills` among it.

### Release 1.38.0 — 2026-12-16

- **Change:** `metadata.library_version` of all four skills, and the library
  version in `domain_map.yaml` and `skill_tree.yaml`, go from 1.37.1 to
  1.38.0. The guidance the release changes was reviewed and recorded commit
  by commit in the entries above (`supply-fonts` for the Word profile's
  fonts, sizes, symbols, arrows, mathematics and lines; the notes' and
  `.doc` entries with no skill change). `ScriptKey` gains `'math'`, the
  face `supply-fonts` step 3 already gives the mathematics Word draws in
  Cambria Math. No further guidance changes with the bump.
- **Checks:** the gate on the release commit, `tests/skills` among it, and
  `intent maintainer check`.

### Release 1.39.0 — 2026-12-22

- **Change:** `metadata.library_version` of all four skills, and the library
  version in `domain_map.yaml` and `skill_tree.yaml`, go from 1.38.0 to
  1.39.0. The guidance the release changes was reviewed and recorded commit
  by commit in the entries above. The scope guide now says of a `nextColumn`
  section what b224134 measured: the next column in every mode. No skill says
  otherwise, so none changes with the bump.
- **Checks:** the gate on the release commit, `tests/skills` among it, and
  `intent maintainer check`.

### Release 1.40.0 — 2026-12-23

- **Change:** `metadata.library_version` of all four skills, and the library
  version in `domain_map.yaml` and `skill_tree.yaml`, go from 1.39.0 to
  1.40.0. The guidance the release changes was reviewed and recorded commit
  by commit in the entries above. No skill changes with the bump.
- **Checks:** the gate on the release commit, `tests/skills` among it, and
  `intent maintainer check`.

### Release 1.40.1 — 2026-12-23

- **Change:** `metadata.library_version` of all four skills, and the library
  version in `domain_map.yaml` and `skill_tree.yaml`, go from 1.40.0 to
  1.40.1. The guidance the release changes was reviewed and recorded commit
  by commit on its own branch, where five fixes of this one were carried to 1.40.0 by hand (a847656, 8b0f470,
  69643dd, 20bd62c and the link filter). No skill changes with the bump.
- **Checks:** the gate on the release commit, `tests/skills` among it, and
  `intent maintainer check`.
