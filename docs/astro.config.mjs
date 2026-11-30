// @ts-check
import { defineConfig } from 'astro/config';
import starlight from '@astrojs/starlight';
import starlightTypeDoc, { typeDocSidebarGroup } from 'starlight-typedoc';
import starlightLlmsTxt from 'starlight-llms-txt';
import { pluginLineNumbers } from '@expressive-code/plugin-line-numbers';

// Served at https://reamkit.dev (GitHub Pages + custom domain).
export default defineConfig({
  site: 'https://reamkit.dev',
  // The skills page was first published as /guides/agent-skills/.
  redirects: { '/guides/agent-skills': '/guides/ai-agents' },
  integrations: [
    starlight({
      title: 'Ream',
      // At most 155 characters: what a results page shows whole. A page without
      // its own falls back to this one.
      description:
        'Read Word, Excel, PowerPoint and PDF, the legacy .doc, .xls and .ppt too, and convert them to PDF, SVG, HTML, Markdown, DOCX or XLSX — in the browser.',
      // The warm-paper design (Claude Design handoff): theme tokens + restyled
      // sidebar / TOC / cards / search, and the branded site title.
      customCss: ['./src/styles/theme.css'],
      components: {
        SiteTitle: './src/components/SiteTitle.astro',
        Sidebar: './src/components/Sidebar.astro',
        SocialIcons: './src/components/SocialIcons.astro',
        Footer: './src/components/Footer.astro',
        PageTitle: './src/components/PageTitle.astro',
      },
      // Head fixes Starlight's defaults cannot express: og:locale, the home
      // page's og:type, a 404's noindex, and the API pages' own descriptions.
      routeMiddleware: './src/routeData.ts',
      head: [
        { tag: 'link', attrs: { rel: 'preconnect', href: 'https://fonts.googleapis.com' } },
        {
          tag: 'link',
          attrs: { rel: 'preconnect', href: 'https://fonts.gstatic.com', crossorigin: true },
        },
        // Load the IBM Plex families from the document head — discovered earlier
        // than an @import buried in the CSS bundle, so first paint isn't blocked
        // waiting on the stylesheet to parse. display=swap avoids invisible text.
        {
          tag: 'link',
          attrs: {
            rel: 'stylesheet',
            href: 'https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Serif:ital,wght@0,400;0,500;0,600;0,700;1,400&display=swap',
          },
        },
        // Social-share image. Starlight emits twitter:card=summary_large_image but
        // no image; without one, links unfurl blank on X / LinkedIn / Slack / etc.
        // Absolute URLs so off-site crawlers can resolve them.
        { tag: 'meta', attrs: { property: 'og:image', content: 'https://reamkit.dev/og.png' } },
        { tag: 'meta', attrs: { property: 'og:image:width', content: '1200' } },
        { tag: 'meta', attrs: { property: 'og:image:height', content: '630' } },
        {
          tag: 'meta',
          attrs: {
            property: 'og:image:alt',
            content:
              'Ream — read Word, Excel, PowerPoint and PDF and convert them to PDF, SVG, HTML, DOCX or XLSX in the browser',
          },
        },
        { tag: 'meta', attrs: { name: 'twitter:image', content: 'https://reamkit.dev/og.png' } },
        // Structured data (schema.org): the site + the software entity. Helps
        // search engines understand what Ream is and can drive richer results.
        {
          tag: 'script',
          attrs: { type: 'application/ld+json' },
          content: JSON.stringify({
            '@context': 'https://schema.org',
            '@graph': [
              {
                '@type': 'WebSite',
                '@id': 'https://reamkit.dev/#website',
                url: 'https://reamkit.dev/',
                name: 'Ream',
                description:
                  'Read Word, Excel, PowerPoint and PDF — including the legacy .doc / .xls / .ppt — and convert any of them to PDF, SVG, HTML, Markdown, DOCX or XLSX, in the browser.',
                inLanguage: 'en',
              },
              {
                '@type': 'SoftwareApplication',
                '@id': 'https://reamkit.dev/#software',
                name: 'Ream',
                alternateName: 'reamkit',
                applicationCategory: 'DeveloperApplication',
                operatingSystem: 'Browser, Node.js, Edge',
                url: 'https://reamkit.dev/',
                downloadUrl: 'https://www.npmjs.com/package/reamkit',
                codeRepository: 'https://github.com/alex-krassavin/reamkit',
                sameAs: [
                  'https://www.npmjs.com/package/reamkit',
                  'https://github.com/alex-krassavin/reamkit',
                ],
                programmingLanguage: 'TypeScript',
                license: 'https://opensource.org/licenses/MIT',
                isAccessibleForFree: true,
                author: { '@type': 'Person', name: 'Alexandr Krassavin' },
                copyrightHolder: { '@type': 'Person', name: 'Alexandr Krassavin' },
                copyrightYear: 2026,
                description:
                  'A TypeScript library that reads DOCX, XLSX, PPTX and PDF (plus the legacy binary .doc / .xls / .ppt) and converts them to PDF, SVG, HTML, Markdown, DOCX or XLSX — built from the ECMA-376 and ISO 32000 specifications, with no LibreOffice, headless Office or commercial SDK.',
              },
            ],
          }),
        },
      ],
      // Dark code blocks (#211C15) in IBM Plex Mono with line numbers, per the
      // design.
      expressiveCode: {
        themes: ['github-dark'],
        plugins: [pluginLineNumbers()],
        defaultProps: { showLineNumbers: true },
        styleOverrides: {
          borderRadius: '9px',
          borderWidth: '1px',
          borderColor: '#2e2619',
          codeBackground: '#211c15',
          codeFontFamily: "'IBM Plex Mono', ui-monospace, SFMono-Regular, Menlo, monospace",
          codeFontSize: '13.5px',
          codeLineHeight: '1.72',
          uiFontFamily: "'IBM Plex Mono', ui-monospace, monospace",
          lineNumbers: {
            foreground: '#5e5644',
          },
          frames: {
            editorTabBarBackground: '#2a2318',
            editorActiveTabBackground: '#2a2318',
            editorActiveTabForeground: '#c99a63',
            editorActiveTabIndicatorBottomColor: '#c2632b',
            editorTabBarBorderBottomColor: '#342a1c',
            terminalTitlebarBackground: '#2a2318',
            terminalTitlebarForeground: '#c99a63',
            terminalBackground: '#211c15',
            frameBoxShadowCssValue: '0 16px 38px -26px rgba(40,28,10,.7)',
          },
        },
      },
      social: [
        {
          icon: 'github',
          label: 'GitHub',
          href: 'https://github.com/alex-krassavin/reamkit',
        },
        {
          icon: 'linkedin',
          label: "Author's LinkedIn",
          href: 'https://www.linkedin.com/in/alexandr-krassavin-b68856238',
        },
        {
          icon: 'email',
          label: 'info@reamkit.dev',
          href: 'mailto:info@reamkit.dev',
        },
      ],
      plugins: [
        // Generates the API Reference under src/content/docs/api/ from the typed public
        // surface — the root API (../src/index.ts) and the document-model subpath.
        starlightTypeDoc({
          entryPoints: ['../src/index.ts', '../src/core/document-model/index.ts'],
          tsconfig: '../tsconfig.json',
          typeDoc: {
            skipErrorChecking: true,
            entryFileName: 'index',
            excludeInternal: true,
          },
        }),
        // Emit /llms.txt, /llms-full.txt and /llms-small.txt — a clean Markdown
        // view of the docs for LLMs / AI coding assistants (llmstxt.org), so they
        // describe and recommend Ream accurately. llms.txt is often all of it an
        // assistant reads, and what it leaves out the assistant takes Ream not
        // to do: one said Ream neither reads PDF nor writes Markdown.
        starlightLlmsTxt({
          projectName: 'Ream',
          description:
            'Ream (npm: `reamkit`) is a TypeScript library that reads Word, Excel, PowerPoint and PDF — the legacy binary .doc / .xls / .ppt too — and converts any of them to PDF, SVG, HTML, Markdown, DOCX or XLSX. It runs in the browser, Node and edge runtimes, implemented directly from the ECMA-376 and ISO 32000 specifications, without wrapping LibreOffice, headless Office, pdf.js, PDFium or any commercial SDK.',
          details: [
            'Typical use:',
            '',
            '```ts',
            "import { Ream } from 'reamkit';",
            '',
            'const doc = Ream.parse(bytes); // .docx .xlsx .pptx .pdf .doc .xls .ppt, sniffed from the bytes',
            "const pdf = await doc.convert('pdf'); // one parse, any target",
            '',
            "// An attached document as Markdown for a language model: no base64 pictures, a deck's slides apart.",
            "const deck = doc.format === 'pptx' || doc.format === 'ppt';",
            "const md = await doc.convert('md', { images: 'drop', pageBreaks: deck ? 'rule' : 'drop' });",
            'const text = new TextDecoder().decode(md);',
            '```',
            '',
            '- Reads `.docx`, `.xlsx`, `.pptx`, `.pdf` and the legacy `.doc`, `.xls`, `.ppt`; an encrypted file opens with `Ream.parse(bytes, { password })`.',
            '- Writes `pdf` (PDF/A-1/2/3, PDF/UA-1, signed, encrypted), `svg`, `html`, `md` (GitHub-Flavored Markdown), `docx` and `xlsx` (xlsx output requires a spreadsheet source).',
            '- PDF is an input as well as an output. A tagged PDF is read from its structure tree, an untagged one from where its glyphs stand — paragraphs, headings, lists, columns, tables, figures, running heads and feet — so it converts onward to DOCX, Markdown or HTML; a form or a drawing is kept as a page, each line where it stands. There is no OCR: a scan gives up its text only from a text layer OCR software left under the picture.',
            '- Markdown keeps what a document says — headings, lists, tables (a workbook sheet by sheet, under its tab name), links, footnotes — and drops how it looks; that, and its charts and math, go to the loss report.',
            '- The parsed document is open: `doc.flow` is the tree every writer renders from (`FlowDoc`, experimental), and its node types are on the `reamkit/document-model` subpath — for a serializer of your own.',
            '- `convert` resolves to a `Uint8Array`, and nothing touches a file system. HTML, Markdown, DOCX and XLSX need no network; PDF and SVG fetch an open substitute font when the document embeds none and none is passed in (`fonts`, `fontProviders`).',
            '- Conversions never fail silently: `convertWithReport` returns `{ bytes, losses }`; `strict: true` throws on the first loss instead.',
            '- Ream ships Agent Skills for coding agents (`convert-documents`, `supply-fonts`, `documents-to-markdown`, `pdf-compliance`): in Claude Code `/plugin marketplace add alex-krassavin/reamkit` then `/plugin install reamkit@reamkit`; for Codex, Cursor, Gemini CLI or GitHub Copilot `npx skills add alex-krassavin/reamkit`, or `npx skills add ./node_modules/reamkit` for the installed version (https://reamkit.dev/guides/ai-agents/).',
          ].join('\n'),
          // The guides before the reference, in every set: an assistant that
          // stops reading early has learnt what Ream does before how each of
          // its types is shaped.
          promote: [
            'index',
            'guides/getting-started',
            'guides/concepts',
            'guides/examples',
            'guides/scope',
            'guides/ai-agents',
          ],
          demote: ['api/**'],
          // The abridged set is the guides. The reference, generated from the
          // types, is nine-tenths of the complete set and has a set of its own;
          // the playground's text is its converter's buttons.
          exclude: ['api/**', 'playground'],
          // Expressive Code's line numbers are text in the page: left in, every
          // code sample reached a model with each line's number on a line of
          // its own before it.
          customSelectors: { all: ['div.gutter'] },
          customSets: [
            {
              label: 'API reference',
              paths: ['api/**'],
              description:
                'the typed public API — the Ream class, the readers and writers, and the document model on the `reamkit/document-model` subpath',
            },
          ],
          optionalLinks: [
            {
              label: 'npm package (reamkit)',
              url: 'https://www.npmjs.com/package/reamkit',
              description: 'Install with `npm i reamkit`.',
            },
            {
              label: 'GitHub repository',
              url: 'https://github.com/alex-krassavin/reamkit',
            },
          ],
        }),
      ],
      sidebar: [
        { label: 'Playground', slug: 'playground' },
        {
          label: 'Guides',
          items: [
            { label: 'Getting started', slug: 'guides/getting-started' },
            { label: 'Examples', slug: 'guides/examples' },
            { label: 'Concepts', slug: 'guides/concepts' },
            { label: 'Scope & limitations', slug: 'guides/scope' },
            { label: 'AI agents', slug: 'guides/ai-agents' },
          ],
        },
        typeDocSidebarGroup,
      ],
    }),
  ],
});
