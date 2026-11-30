---
title: PaperMD Kitchen Sink Reference
subtitle: Every Markdown, GFM, Math, Code, Table & Document Feature
author: PaperMD Contributors
date: 2026-11-30
toc: true
page:
  size: A4
  orientation: portrait
  footer:
    center: PaperMD Reference Document
    pageNumbers: x-of-y
---

# 1. Headings & Navigation

PaperMD emits real Word `Heading 1` through `Heading 6` styles with automatic heading bookmarks. Jump directly to [Tables](#4-tables) or [Mathematics](#5-mathematics).

## 1.1 Inline Formatting

Standard formatting includes **bold**, *italic*, ~~strikethrough~~, `inline code`, [external hyperlinks](https://example.com), <u>underline</u>, <mark>highlight</mark>, H<sub>2</sub>O, x<sup>2</sup>, and <kbd>Ctrl</kbd>+<kbd>P</kbd>.

# 2. Lists & Checkboxes

- Unordered item A
  - Nested item A.1
    - Deeply nested item A.1.1
- Unordered item B

1. Ordered step one
2. Ordered step two

- [x] Real OOXML checkbox (checked)
- [ ] Real OOXML checkbox (unchecked)

# 3. Callouts & Blockquotes

> Standard blockquote rendered with Word's `Quote` / `MdBlockquote` style.

> [!NOTE]
> GitHub-style alerts render as clean shaded callout boxes.

> [!WARNING]
> Always use `--strict` in automated CI pipelines.

# 4. Tables

| Feature | Engine | Word Native Support | Alignment |
| :--- | :--- | :---: | ---: |
| Headings | `Heading1–6` | Navigation Pane & TOC | 100% |
| Tables | Proportional DXA | Repeating Header Row | 100% |
| Math | KaTeX → OMML | Native Editable Equation | 100% |

# 5. Mathematics

Inline formula: $E = mc^2$ and $\alpha + \beta = \gamma$.

$$
\int_{-\infty}^{\infty} e^{-x^2}\,dx = \sqrt{\pi}
$$

```math
A = \begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}
```

# 6. Syntax-Highlighted Code

```typescript lineNumbers
import markdownDocx, { Packer } from 'papermd';

const doc = await markdownDocx('# Hello PaperMD', { preset: 'report' });
const buffer = await Packer.toBuffer(doc);
```

# 7. Definition Lists & Footnotes

PaperMD
: Open-source Markdown to DOCX converter for Node.js, browsers, and the CLI[^1].

[^1]: Verified via OOXML structural checks and `mammoth` round-trip tests.
