---
title: Agent skills
description: 'Ream ships Agent Skills for Claude Code, Cursor, Copilot and Codex, versioned with the package: how to let your coding agent find and load them.'
---

`reamkit` carries [Agent Skills](https://agentskills.io): short instructions that
a coding agent loads to use the library correctly. They are for Claude Code,
Cursor, GitHub Copilot, Codex and any other agent that reads skills. They live in
the package, in `skills/`, and come with every install, so they always match the
version your project uses. They are shipped with
[TanStack Intent](https://github.com/TanStack/intent), from Ream 1.37.0 on.

## The skills

| Skill                   | Loaded when an agent…                                                                                                   |
| ----------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| `convert-documents`     | converts Word, Excel, PowerPoint or PDF to PDF, SVG, HTML, Markdown, DOCX or XLSX, opens a protected file, or reads a PDF back |
| `supply-fonts`          | needs PDF or SVG without network, in your own typefaces or the fonts installed on the machine, or finds boxes in place of letters |
| `documents-to-markdown` | turns uploaded documents into Markdown for a language model, a search index or a docs site                              |
| `pdf-compliance`        | writes PDF/A, PDF/UA, signed, encrypted or bookmarked PDF, or matches Word's or LibreOffice's pagination              |

Each gives the calls to make, the mistakes agents tend to make, and what goes
wrong with each. Ream's test suite runs every recipe in them against the
package, so a change that breaks one fails the build.

## Let your agent find them

In a project that depends on `reamkit`, add Intent and run its installer:

```sh
npm install -D @tanstack/intent
npx intent install
```

The installer asks which packages' skills to allow, then writes a short block
to `AGENTS.md` that tells the agent to list the installed skills and load the
one a task needs. Outside an interactive terminal (in CI, or when an agent runs
it), name the packages in `package.json` first:

```json
{
  "intent": { "skills": ["reamkit"] }
}
```

Claude Code reads `CLAUDE.md` rather than `AGENTS.md`; add this line to your
`CLAUDE.md` to include it:

```text
@AGENTS.md
```

## Use them by hand

```sh
npx intent list                              # the skills your installed packages ship
npx intent load reamkit#convert-documents    # print one, to read or paste into a prompt
```

Updating `reamkit` updates its skills, so no separate update step is needed.
