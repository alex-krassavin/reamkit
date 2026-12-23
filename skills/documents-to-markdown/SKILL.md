---
name: documents-to-markdown
description: >
  Use when extracting the text of user-uploaded documents (Word, Excel,
  PowerPoint, PDF or legacy .doc, .xls, .ppt files) as Markdown with reamkit
  (Ream) for a language-model prompt, a chat attachment, retrieval/RAG or search
  indexing, or a docs site, including what to do with pictures, slides, sheets
  and scanned PDFs.
metadata:
  purpose: >
    Turn any document Ream reads into GitHub-Flavored Markdown that keeps what
    the document says (headings, lists, tables, links, footnotes) without its
    geometry, choose the picture, slide and sheet options for the consumer, and
    know what the Markdown cannot carry.
  type: core
  library: reamkit
  library_version: '1.40.1'
sources:
  - src/core/converter/ream.ts
  - src/markdown/markdown-writer.ts
  - docs/src/content/docs/guides/examples.md
---

# Documents to Markdown

`convert('md')` writes GitHub-Flavored Markdown from any of the seven input
formats. It needs no fonts and no layout, so it does no network or file I/O and
runs equally in the page (before anything is uploaded), a worker, or a server.

## Setup

```sh
npm install reamkit
```

```ts
import { Ream } from 'reamkit';

/** An attached document as Markdown a model can read, whatever its format. */
export async function attachmentToMarkdown(bytes: Uint8Array): Promise<string> {
  const doc = Ream.parse(bytes); // .docx .xlsx .pptx .pdf .doc .xls .ppt, sniffed
  const deck = doc.format === 'pptx' || doc.format === 'ppt';
  const md = await doc.convert('md', {
    images: 'drop', // no base64 pictures in the prompt
    pageBreaks: deck ? 'rule' : 'drop', // a deck's slides apart by ---
  });
  return new TextDecoder().decode(md);
}
```

`bytes` must be a `Uint8Array` (`new Uint8Array(await file.arrayBuffer())`).
For encrypted input, pass `{ password }` to `Ream.parse` and catch
`WrongPasswordError`; the `convert-documents` skill covers that flow.

## What each source becomes

- **Word (`.docx`, `.doc`)**: headings, paragraphs, lists with their real
  numbers and nesting, GFM tables, links, footnotes and the text inside shapes.
- **Excel (`.xlsx`, `.xls`)**: one `# <tab name>` heading per sheet, then its
  grid as a table, each cell's text in its own column.
  `{ sheetNames: false }` leaves out the headings.
- **PowerPoint (`.pptx`, `.ppt`)**: each slide's text in order, its lists with
  their numbers and nesting. Slides are
  separated only when `pageBreaks: 'rule'` asks for a `---` between them; by
  default the breaks are dropped and the slides run together.
- **PDF**: a tagged PDF is read from its structure tree, an untagged one from
  where its glyphs stand (paragraphs, headings, lists, columns, tables). A form
  or a drawing comes back line by line. There is no OCR.

## Core patterns

### Choose how pictures reach the Markdown

| `images`              | Output                                                   | Use for                              |
| --------------------- | -------------------------------------------------------- | ------------------------------------ |
| `'dataUri'` (default) | Each picture inlined as a base64 `data:` URI             | One self-contained file for a viewer |
| `'drop'`              | No pictures                                              | Model prompts, embeddings, search    |
| `'link'`              | Image references to `media/image1.png`, `media/image2.jpg`, … under `./`, numbered in order of first use | A caller that writes the image files itself |

With `'link'` the writer does not write the image bytes anywhere and records a
`degraded` `images` loss saying so; `convert` returns only the Markdown.

### Chunk a deck per slide, a workbook per sheet

```ts
const doc = Ream.parse(bytes);
const text = new TextDecoder().decode(
  await doc.convert('md', { images: 'drop', pageBreaks: 'rule' }),
);

const chunks =
  doc.format === 'pptx' || doc.format === 'ppt'
    ? text.split(/^---$/mu) // one chunk per slide
    : doc.format === 'xlsx' || doc.format === 'xls'
      ? text.split(/^(?=# )/mu) // one chunk per sheet heading
      : [text];
```

### Know what was left out

Markdown has no syntax for alignment, merged cells, charts, math, headers and
footers. Each kind of omission is reported once, however often it occurs:

```ts
const { bytes: md, losses } = await Ream.parse(bytes).convertWithReport('md', { images: 'drop' });
for (const loss of losses) console.log(loss.severity, loss.feature, loss.detail);
```

Pass the report to whoever needs to know (for example "the document's charts
were not included"); do not use `strict: true` here, which throws on the first
of these ordinary omissions.

Text that a Word document hides (the Hidden font effect) is not in the Markdown,
as it is not on the printed page, and is not reported as a loss. Converting to
`docx` keeps it, still hidden.

### Detect a document with no text

A scanned PDF without a text layer, or a deck of pictures, converts without an
error to Markdown with no words in it. Check before sending it on:

```ts
const markdown = await attachmentToMarkdown(bytes);
if (!/\p{L}|\p{N}/u.test(markdown)) {
  // nothing to read: ask for a text version, or run OCR before Ream
}
```

## Common mistakes

### HIGH: Leaving pictures inlined in a prompt

The default `images: 'dataUri'` embeds every picture as base64. One photo can
outweigh the whole text in tokens and tells a text model nothing. Pass
`images: 'drop'` for model input and indexing. Source: `MarkdownWriteOptions`
in `src/markdown/markdown-writer.ts`.

### HIGH: Losing slide boundaries in a deck

Without `pageBreaks: 'rule'`, the slides of a `.pptx` or `.ppt` run together
with nothing between them, and the page-break loss is all that remains of the
boundaries. Ask for the rule when the slide structure matters. Source:
`docs/src/content/docs/guides/examples.md`.

### MEDIUM: Expecting a scanned PDF to yield text

Ream reads a PDF's text, not its pictures; a scan gives text only where OCR
software left a text layer under the image. Detect the empty result (above)
rather than handing the model an empty document.

### MEDIUM: Using HTML or PDF output to get text

PDF and SVG need fonts and may download them; HTML carries markup and inline
styles. For text, `md` is the narrowest target and the one that never needs the
network.

## Completion

- The decoded Markdown contains the document's words, with headings as `#`
  lines and tables as `|` rows where the source had them.
- For a deck with `pageBreaks: 'rule'`, the number of `---` separators is the
  number of slides minus one.
- The loss report was read; pictures are absent from the output when
  `images: 'drop'` was passed.
