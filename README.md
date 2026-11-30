# PaperMD

**PaperMD** is an open-source **Markdown → DOCX** converter built in TypeScript for Node.js, browsers, and the CLI. It produces native Microsoft Word OOXML documents with semantic styles, editable OMML equations, syntax-highlighted code blocks, native Table of Contents fields, headers/footers, RTL & complex script support, and a 100% client-side live browser playground.

## Quick Start

### Node.js / TypeScript

```ts
import fs from 'node:fs/promises';
import markdownDocx, { Packer } from 'papermd';

const doc = await markdownDocx('# Quarterly Report\n\nReady for **Word** and $E = mc^2$.', {
  preset: 'report',
  toc: { maxDepth: 3, updateOnOpen: true },
  page: { size: 'A4', footer: { pageNumbers: 'x-of-y' } },
});

const buffer = await Packer.toBuffer(doc);
await fs.writeFile('report.docx', buffer);
```

### Browser (100% Client-Side)

```ts
import markdownDocx, { Packer } from 'papermd/browser';

const doc = await markdownDocx(markdownSource, { preset: 'academic' });
const blob = await Packer.toBlob(doc);
```

### CLI

```bash
# Single file (outputs document.docx)
npx papermd -i document.md

# Built-in preset + Table of Contents + Letter page
npx papermd -i paper.md -o paper.docx --preset academic --toc --page-size Letter

# Inline theme override (hex without #)
npx papermd -i notes.md -t '{"heading1":"2F5597","bodySize":14,"margin":"1in"}'

# JSON or YAML config file
npx papermd -i spec.md -c examples/sample-config.json

# Batch / glob conversion
npx papermd -i "docs/**/*.md" -o exports/

# Stdin / stdout piping
cat README.md | npx papermd -i - -o - > readme.docx

# Inspect all theme and config options
npx papermd help theme
npx papermd help config
```

## Key Features

- **Native Word Styles & Structure**: Semantic `Heading 1–6`, `Title`, `Subtitle`, `Quote`, `Code`, `Caption`, `Hyperlink`, and `FootnoteText` styles with heading bookmarks and internal `#slug` links.
- **Native Math (OMML)**: Inline `$...$`, display `$$...$$`, and fenced `math`/`latex`/`katex` blocks compiled via KaTeX → MathML → native editable Word OMML (plus a lightweight Unicode fallback and LibreOffice compatibility mode).
- **Syntax Highlighting**: Fenced code blocks highlighted via `highlight.js` with optional line numbers and automatic line wrapping.
- **Tables & Layout**: Proportional percentage widths, column alignment, repeating header rows, banded rows, page setup (`A4`, `Letter`, `Legal`, `A5`, custom), portrait/landscape sections, headers/footers with "Page X of Y", and explicit page breaks.
- **Rich Markdown Extensions**: YAML frontmatter, GFM tables & task lists, GitHub alerts (`[!NOTE]`–`[!CAUTION]`), safe HTML subset (`<sub>`, `<sup>`, `<u>`, `<mark>`, `<kbd>`, `<details>`, `<table>`), definition lists, footnotes/endnotes, figure/table auto-numbering, emoji shortcodes, and smart typography.
- **Multilingual & RTL**: Automatic `cs`/`eastAsia` font slots and `w:bidi` directionality for Arabic, Hebrew, Devanagari, and CJK scripts.
- **Security & Reproducibility**: SSRF/private-IP blocking and local `baseDir` confinement for images, `--reference-doc` style template inheritance, and `--deterministic` byte-identical DOCX output.
- **Live Browser Playground**: Local client-side editor and live `.docx` preview with theme presets, typography/color controls, page setup, and JSON config import/export.

## Development

```bash
npm run dev        # Start web playground (http://localhost:3000)
npm run build      # Build web playground
npm run build:lib  # Build ESM/CJS library & CLI
npm test           # Run test suite
npm run lint       # TypeScript typecheck
```

## License

MIT — see [LICENSE](./LICENSE).
