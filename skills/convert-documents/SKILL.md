---
name: convert-documents
description: >
  Use when converting Word, Excel, PowerPoint or PDF files (.docx, .xlsx, .pptx,
  .pdf and legacy .doc, .xls, .ppt) to PDF, SVG, HTML, Markdown, DOCX or XLSX
  with reamkit (Ream) in a browser, Node.js, serverless or edge runtime: reading
  the bytes, choosing a target, opening a password-protected file, reading a PDF
  back as an editable document, and checking what the conversion lost.
metadata:
  purpose: >
    The entry point for reamkit: parse a document once with Ream.parse, convert
    it to any of the six targets, wire the bytes to files, uploads or downloads,
    handle encrypted input, and read the loss report or refuse lossy output.
  type: core
  library: reamkit
  library_version: '1.40.1'
sources:
  - src/index.ts
  - src/core/converter/ream.ts
  - src/core/crypto/offcrypto.ts
  - src/core/ir/loss.ts
  - README.md
  - docs/src/content/docs/guides/getting-started.md
  - docs/src/content/docs/guides/examples.md
---

# Convert documents with Ream

`reamkit` reads `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.doc`, `.xls` and `.ppt`, and
writes PDF, SVG, HTML, Markdown, DOCX and XLSX. It is pure TypeScript over
`Uint8Array`: it never touches the file system, and it touches the network only
to fetch fonts for PDF and SVG output. Getting bytes in and out is the caller's
job.

## Setup

```sh
npm install reamkit
```

The package is ESM-only (Node.js 20 or later, any modern browser, workers and
edge runtimes). From CommonJS, load it with `await import('reamkit')`.

```ts
import { Ream } from 'reamkit';

declare const bytes: Uint8Array; // the document, however you obtained it

const doc = Ream.parse(bytes); // synchronous; the format is sniffed from the bytes
const pdf = await doc.convert('pdf'); // asynchronous; resolves to a Uint8Array
```

`doc.format` names the source (`'docx' | 'xlsx' | 'pptx' | 'pdf' | 'doc' | 'xls' | 'ppt'`),
`doc.flow` is the parsed format-neutral tree and `doc.losses` lists what the
reader could not take in.

## Choose the target

| Target   | Fonts and network | Source             | What comes out                                                             |
| -------- | ----------------- | ------------------ | -------------------------------------------------------------------------- |
| `'pdf'`  | yes, see below    | any                | Paginated PDF; for PDF/A, PDF/UA, signing or encryption load `pdf-compliance` |
| `'svg'`  | yes, see below    | any                | One SVG of the pages; a workbook as one picture per sheet                  |
| `'html'` | none              | any                | Flowed HTML; a workbook as Excel's window shows it, one section per tab    |
| `'md'`   | none              | any                | GitHub-Flavored Markdown; load `documents-to-markdown` for LLM input       |
| `'docx'` | none              | any                | A fresh, valid `.docx` with the formatting written as direct properties    |
| `'xlsx'` | none              | `.xlsx` or `.xls`  | The workbook's grid written back; any other source throws                  |

PDF and SVG need font bytes. Given none, Ream downloads open substitutes from
`cdn.jsdelivr.net`. When the runtime has no network access, a Content-Security-Policy
blocks that host, or the output must use particular typefaces, load the
`supply-fonts` skill before writing the call.

## Core patterns

### Convert a file the user picks in the browser

```ts
import { Ream } from 'reamkit';

const input = document.querySelector<HTMLInputElement>('input[type=file]')!;

input.addEventListener('change', async () => {
  const file = input.files?.[0];
  if (!file) return;
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pdf = await Ream.parse(bytes).convert('pdf');
  const url = URL.createObjectURL(new Blob([pdf], { type: 'application/pdf' }));
  window.open(url);
});
```

### Convert files on disk in Node.js

```ts
import { readFile, writeFile } from 'node:fs/promises';
import { Ream } from 'reamkit';

const doc = Ream.parse(new Uint8Array(await readFile('report.docx')));
await writeFile('report.pdf', await doc.convert('pdf'));
await writeFile('report.html', await doc.convert('html'));
```

### Parse once, convert many times

`Ream.parse` does the expensive reading. Keep the `Ream` instance and call
`convert` for every target instead of parsing again:

```ts
const doc = Ream.parse(bytes);
const [pdf, html, docx] = await Promise.all([
  doc.convert('pdf'),
  doc.convert('html'),
  doc.convert('docx'),
]);
```

### Decode the text targets

Every target resolves to bytes, HTML and Markdown included:

```ts
const html = new TextDecoder().decode(await doc.convert('html'));
```

### Open a password-protected document

The same `password` option opens an encrypted Office document (`.docx`, `.xlsx`,
`.pptx`, `.doc`, `.xls`, `.ppt`) and a PDF (its user or owner password). A wrong
password, or none where one is needed, throws `WrongPasswordError`.
`isEncryptedPackage` answers from the bytes for an Office document only; a PDF has to
be tried. What Excel or PowerPoint opens without asking (each locks some files with a
password of its own) opens here without one too.

```ts
import { Ream, WrongPasswordError, isEncryptedPackage } from 'reamkit';

declare function askForPassword(): Promise<string>;

async function open(bytes: Uint8Array): Promise<Ream> {
  // '' is the default: it opens a PDF that only restricts permissions.
  let password = isEncryptedPackage(bytes) ? await askForPassword() : '';
  for (;;) {
    try {
      return Ream.parse(bytes, { password });
    } catch (error) {
      if (!(error instanceof WrongPasswordError)) throw error; // corrupt or unsupported, not a password problem
      password = await askForPassword();
    }
  }
}
```

`createConverter().convert(bytes, { to, password })` takes the password as well and
throws the same class. The output of `convert` is never encrypted, whatever the source was. To keep a
PDF protected, encrypt it on the way out with `encrypt` (see `pdf-compliance`).

### Read the loss report, or refuse lossy output

Nothing is dropped silently. `convertWithReport` returns the bytes with every
`Loss` (`{ severity: 'dropped' | 'degraded' | 'substituted', feature, detail, where? }`),
the reader's losses first. `strict: true` throws `ConversionLossError` on the
first loss instead.

```ts
import { ConversionLossError, Ream, formatLoss } from 'reamkit';

const { bytes: pdf, losses } = await Ream.parse(bytes).convertWithReport('pdf');
for (const loss of losses) console.warn(formatLoss(loss)); // "[dropped] text: …"

try {
  await Ream.parse(bytes).convert('pdf', { strict: true });
} catch (error) {
  if (error instanceof ConversionLossError) console.error(error.loss.detail);
  else throw error;
}
```

A workbook's report also says what its pages leave out: cell notes the page setup
does not print, embedded objects the file holds no picture of, the parts of charts
that are not drawn. So `strict` refuses a workbook with a single cell note, though
Excel prints none either.

What a page prints that its bytes do not hold is yours to give. Ream never reads the
clock. `now` is the day of `TODAY()` and of the rules about days, the date and the
time (UTC) in a sheet's header or footer, and the date a `.ppt` sets to the day it is
opened. `fileName` is the workbook's name in a header or footer. What is not given is
left out and reported, and `strict` refuses it:

```ts
const printed = await Ream.parse(bytes).convert('pdf', { now: new Date(), fileName: 'report.xlsx' });
```

Use `strict` where any loss must stop the flow (legal, archival). Markdown
reports everything it has no syntax for (a centred paragraph is enough), so
`strict` rejects many ordinary documents there; read the report instead.

### Read a PDF back as a document

`Ream.parse` accepts a PDF, rebuilds paragraphs, headings, lists, tables and
columns (from the structure tree when the PDF is tagged, from glyph positions
when not) and converts onward like any other source:

```ts
const doc = Ream.parse(pdfBytes);
const docx = await doc.convert('docx'); // editable Word document
const reading = doc.losses.find((l) => /read as a/u.test(l.detail)); // which reading the reader chose
```

The file decides how it is read: prose re-flows, while a form or a drawing is
kept as a page with every line where it stands, which gives DOCX, HTML and
Markdown no reading order or tables to work with. There is no OCR: a scanned
PDF gives text only where OCR software left a text layer. A PDF whose streams use
a filter Ream does not carry (such as `BrotliDecode`) needs a decoder passed as
`Ream.parse(bytes, { filters: { BrotliDecode: (b) => decode(b) } })`; without
one the loss report names the filter.

## Common mistakes

### CRITICAL: Assuming the output of a protected document stays protected

A password only decrypts the source; `convert` always writes in the clear. Do
not store or serve converted output where the encrypted original was the only
access control. Encrypt the PDF output with `encrypt` (`pdf-compliance`) or keep
it behind the same authorization. Source: `docs/src/content/docs/guides/examples.md`
("Decryption only").

### HIGH: Passing something other than a `Uint8Array`

`Ream.parse` takes a `Uint8Array`. Wrap an `ArrayBuffer`
(`new Uint8Array(await file.arrayBuffer())`, `new Uint8Array(await response.arrayBuffer())`);
a `Blob`, `File`, `Response`, string or base64 text must be read into bytes
first. A Node.js `Buffer` is a `Uint8Array` and works as it is. A bare
`ArrayBuffer` fails with `TypeError: bytes.subarray is not a function`; bytes no
reader recognizes throw `Unrecognized document format`. Source:
`Ream.parse` in `src/core/converter/ream.ts`.

### HIGH: Forgetting that `convert` is asynchronous

`Ream.parse` is synchronous, `convert` and `convertWithReport` return promises,
for every target. Writing `doc.convert('html')` straight into a file or a
`Blob` without `await` stores a pending promise, not the document.

### HIGH: Asking for XLSX from a document that has no grid

`convert('xlsx')` writes a spreadsheet's native grid and throws
`convert('xlsx') requires a spreadsheet source; this document has no grid` for a
`.docx`, `.pptx`, `.pdf`, `.doc` or `.ppt`. Check `doc.format === 'xlsx' || doc.format === 'xls'`
first. Source: `Ream.convertWithReport` in `src/core/converter/ream.ts`.

### HIGH: Converting to PDF or SVG where the network is unreachable

With no font option, PDF and SVG download substitute fonts and reject with
`Failed to download font from https://cdn.jsdelivr.net/…` when they cannot.
HTML, Markdown, DOCX and XLSX never fetch. Supply fonts as `supply-fonts`
describes for offline servers, sandboxes and strict CSPs.

### MEDIUM: Expecting DOCX → DOCX to preserve the original markup

The DOCX writer re-serializes the parsed document: valid and complete in
content, but with resolved formatting as direct properties instead of the
source's named styles. Use it to normalize or sanitize a document, not to edit
its XML in place. XLSX → XLSX, by contrast, keeps the grid surface (cells,
styles, merges, print model, conditional formats, tables, charts).

### MEDIUM: Expecting OCR from a scanned PDF

Ream reads the text a PDF carries. A page that is only a picture comes back as
a picture with no words. Run OCR before Ream when scans are expected.

### MEDIUM: Importing `Ream` where bundle size matters

`Ream` pulls in every reader and writer, and so does `createConverter`. The
per-format exports (`readDocx`, `readXlsx`, `writeHtml`, `writeMarkdown`,
`writeDocx`, `writeSvg`) keep unused formats out of a bundle, but they are
`@experimental` and may change in a minor release; prefer `Ream` unless the
bundle budget forces otherwise.

## Completion

- `doc.format` is the format you expected for the input.
- The output is non-empty and has the target's signature: a PDF starts with
  `%PDF-`, a DOCX or XLSX with `PK` (a ZIP), SVG and HTML decode to markup.
- `losses` has been read or logged, or `strict: true` was used and passed.
- On failure, tell the error classes apart: `WrongPasswordError` (ask for a
  password), `ConversionLossError` (strict mode refused a loss; read `.loss`),
  and a plain `Error` (unrecognized bytes, `xlsx` from a non-spreadsheet, or a
  font download that failed).
