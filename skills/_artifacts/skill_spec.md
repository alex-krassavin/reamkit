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
asked the chain once, with no family) is fixed in `Ream.convert` on v1 after
1.36.1; `domain_map.yaml` keeps it as `fixed-but-legacy-risk` for 1.36.1 and
earlier and for `createConverter`, which still asks once.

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
  resolution (it would need per-family registries passed through
  `convertDocxToPdf` and `convertXlsxToPdf`). Bump `library_version` at
  release. Add a CHANGELOG entry when the release is written.
