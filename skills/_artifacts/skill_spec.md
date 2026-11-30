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
| supply-fonts          | core | fonts           | automatic substitutes, fontFetch mirror, own fonts, providers, font losses     | 4             |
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
| 3   | fontProviders expected to pick per family            | MEDIUM   | facade.ts resolveFontsViaChain   | —              |
| 4   | Missing variant or script face expected to throw     | MEDIUM   | ream.ts addScriptFonts           | —              |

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
| supply-fonts          | `localFontProvider` never answers inside `Ream.convert` (the chain is asked without a family). Fix, or stop advertising it in the README? | open |
| pdf-compliance        | README and examples guide mention PAdES and RFC 3161 timestamps; `SignatureOptions` has neither. | open |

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
