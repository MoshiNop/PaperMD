import type { MarkdownDocxOptions, ThemePresetName } from '../core/types';

export interface PlaygroundSample {
  id: string;
  label: string;
  description: string;
  preset: ThemePresetName;
  options?: Partial<MarkdownDocxOptions>;
  markdown: string;
}

const SAMPLE_PIPELINE_SVG =
  'data:image/svg+xml;utf8,' +
  encodeURIComponent(
    `<svg xmlns="http://www.w3.org/2000/svg" width="560" height="140" viewBox="0 0 560 140">
      <rect width="560" height="140" rx="12" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1.5"/>
      <rect x="24" y="38" width="140" height="64" rx="8" fill="#EFF6FF" stroke="#2563EB" stroke-width="1.5"/>
      <text x="94" y="66" text-anchor="middle" font-family="Arial, sans-serif" font-size="13" font-weight="700" fill="#1E3A8A">Markdown</text>
      <text x="94" y="85" text-anchor="middle" font-family="Arial, sans-serif" font-size="10" fill="#475569">GFM · Math · YAML</text>
      <path d="M168 70 L204 70" stroke="#64748B" stroke-width="2" stroke-linecap="round"/>
      <polygon points="204,65 214,70 204,75" fill="#64748B"/>
      <rect x="218" y="38" width="136" height="64" rx="8" fill="#F0FDF4" stroke="#16A34A" stroke-width="1.5"/>
      <text x="286" y="66" text-anchor="middle" font-family="Arial, sans-serif" font-size="13" font-weight="700" fill="#14532D">Typed IR</text>
      <text x="286" y="85" text-anchor="middle" font-family="Arial, sans-serif" font-size="10" fill="#475569">Styles · Images · OMML</text>
      <path d="M358 70 L394 70" stroke="#64748B" stroke-width="2" stroke-linecap="round"/>
      <polygon points="394,65 404,70 394,75" fill="#64748B"/>
      <rect x="408" y="38" width="128" height="64" rx="8" fill="#1E3A8A"/>
      <text x="472" y="66" text-anchor="middle" font-family="Arial, sans-serif" font-size="13" font-weight="700" fill="#FFFFFF">OOXML .docx</text>
      <text x="472" y="85" text-anchor="middle" font-family="Arial, sans-serif" font-size="10" fill="#BFDBFE">Word &amp; LibreOffice</text>
    </svg>`,
  );

export const PLAYGROUND_SAMPLES: PlaygroundSample[] = [
  {
    id: 'kitchen-sink',
    label: 'Kitchen Sink',
    description: 'Full feature showcase: frontmatter, alerts, OMML math, tables, syntax-highlighted code, task lists, footnotes',
    preset: 'report',
    options: {
      toc: false,
      codeHighlight: { enabled: true, lineNumbers: true, wrapLines: true },
      smartTypography: true,
      emojiShortcodes: true,
      numberFiguresAndTables: true,
      page: {
        size: 'A4',
        orientation: 'portrait',
      },
    },
    markdown: `---
title: PaperMD Architecture & Capabilities
subtitle: Markdown to Microsoft Word Conversion
author: PaperMD Engineering Team
date: 2026-11-30
---

# Executive Overview

PaperMD converts Markdown into **native OOXML Word documents** with real Word styles (\`Heading 1–6\`, \`Quote\`, \`Code\`, \`Caption\`, \`FootnoteText\`), native OMML math, and full theming control[^1]. Jump directly to [Technical Benchmarks](#technical-benchmarks) or inspect [Mathematical Expressions](#mathematical-expressions).

> [!NOTE]
> Drag and drop or paste local PNG, JPEG, GIF, WebP, or SVG images directly into the editor, or reference remote \`https://\` image URLs—PaperMD embeds them right into the \`.docx\`.

## Formatting & Safe HTML

Combine **bold**, *italic*, ~~strikethrough~~, \`inline code\`, <u>underlined terms</u>, <mark>highlighted phrases</mark>, H<sub>2</sub>O, E = mc<sup>2</sup>, and keyboard shortcuts like <kbd>Ctrl</kbd> + <kbd>S</kbd>.

### Task Checklist & Nested Lists

- [x] Native Word semantic styles, bookmarks, and TOC fields
- [x] Native Word OMML equations via KaTeX → MathML → OMML
- [x] Syntax-highlighted code blocks with line numbers
- [ ] Review exported \`.docx\` in Microsoft Word or LibreOffice Writer

1. Parse Markdown into a typed AST with \`unified\` + \`remark\`
   1. Extract YAML frontmatter and heading bookmark slugs
   2. Normalize GitHub alerts, footnotes, and safe HTML subset
2. Emit semantic OOXML structures with isolated per-instance styles
3. Pack deterministically with fixed ZIP timestamps when enabled

## Mathematical Expressions

Inline physics: Einstein's mass-energy equivalence $E = mc^2$ and Euler's identity $e^{i\\pi} + 1 = 0$.

Display integral and Gaussian distribution:

$$
\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}
$$

Matrix transformation (toggle **LibreOffice Compat** in Settings to compare OMML matrix vs bracketed form):

$$
A = \\begin{pmatrix} \\cos\\theta & -\\sin\\theta \\\\ \\sin\\theta & \\cos\\theta \\end{pmatrix}
$$

## Technical Benchmarks

| Pipeline Stage | PaperMD Strategy | Word Native Feature | Status |
| :--- | :--- | :---: | ---: |
| Headings | Real \`Heading1–6\` + Bookmarks | Navigation Pane & TOC | 100% |
| Tables | Proportional DXA widths | Repeating Header Row | 100% |
| Equations | KaTeX → MathML → OMML | Editable Word Equation | 100% |
| Scripts | \`cs\` & \`eastAsia\` slots | Arabic, Hebrew, CJK | 100% |

## Syntax Highlighting

\`\`\`typescript lineNumbers
import markdownDocx, { Packer } from 'papermd';

export async function exportReport(source: string): Promise<Uint8Array> {
  const doc = await markdownDocx(source, {
    preset: 'report',
    toc: { maxDepth: 3, updateOnOpen: true },
    math: { engine: 'katex', libreOfficeCompat: false },
  });
  return new Uint8Array(await Packer.toBuffer(doc));
}
\`\`\`

> [!TIP]
> Use \`<!-- pagebreak -->\` or \`\\newpage\` anywhere in your document to insert an explicit Word page break.

## Definition List & Embedded Visual

OOXML
: Office Open XML (ECMA-376), the native zipped XML format used by Microsoft Word.

OMML
: Office Math Markup Language, enabling natively editable equations in Word and LibreOffice.

![PaperMD conversion pipeline diagram](${SAMPLE_PIPELINE_SVG} "520x130")

[^1]: PaperMD supports customizable theme colors, font sizes, CSS-shorthand page margins, JSON/YAML config files, and isolated per-document styling.
`,
  },
  {
    id: 'academic-math',
    label: 'Academic Paper',
    description: 'Serif academic preset with TOC, Cauchy-Schwarz inequality, sums, fractions, and citations',
    preset: 'academic',
    options: {
      toc: { enabled: true, title: 'Contents', maxDepth: 3, updateOnOpen: true },
      page: {
        size: 'Letter',
        orientation: 'portrait',
      },
    },
    markdown: `---
title: Spectral Convergence of Orthogonal Polynomials
subtitle: Working Paper No. 2026-14
author: Dr. A. Rahman & Prof. M. Lin
date: November 2026
---

# Abstract

We analyze convergence rates for weighted orthogonal polynomial expansions on bounded domains and derive explicit error bounds for inner-product spaces[^1].

## 1. The Cauchy–Schwarz Inequality

For any vectors $u, v$ in an inner product space $V$:

$$
\\left| \\sum_{i=1}^{n} u_i \\bar{v}_i \\right|^2 \\leq \\left( \\sum_{i=1}^{n} |u_i|^2 \\right) \\left( \\sum_{i=1}^{n} |v_i|^2 \\right)
$$

## 2. Fractional & Radical Operators

The quadratic roots and generalized $n$-th root satisfy:

$$
x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}, \\qquad y = \\sqrt[3]{\\alpha^2 + \\beta^2}
$$

## 3. Summary of Bounds

| Norm | Order | Asymptotic Constant | Convergence |
| :--- | :---: | :---: | ---: |
| $L^2$ | $O(N^{-k})$ | $C_1 = 1.42$ | Exponential |
| $L^\\infty$ | $O(N^{1/2-k})$ | $C_2 = 2.08$ | Geometric |

> [!IMPORTANT]
> Enable **LibreOffice Compat** when sharing manuscripts with collaborators running LibreOffice Writer on Linux.

[^1]: Supported by Open Research Grant #4092. All equations compile to native OOXML OMML.
`,
  },
  {
    id: 'multilingual-rtl',
    label: 'Multilingual & RTL',
    description: 'Complex scripts and right-to-left typography: Arabic, Hebrew, CJK, and Devanagari font slots',
    preset: 'default',
    options: {
      dir: 'ltr',
      theme: {
        bodyFont: 'Segoe UI',
        csFont: 'Tahoma',
        eastAsiaFont: 'Microsoft YaHei',
        lineSpacing: 1.3,
      },
    },
    markdown: `---
title: PaperMD Multilingual & RTL Guide
subtitle: Right-to-Left, Complex Script, and East-Asian Font Slot Support
author: PaperMD Internationalization
date: 2026-11-30
---

# Multilingual Typography

**PaperMD** automatically assigns OOXML \`w:cs\` and \`w:eastAsia\` font slots alongside \`w:bidi\` paragraph directionality so multilingual documents render accurately in Microsoft Word and LibreOffice.

- Automatic script detection and BCP-47 language tagging
- Per-paragraph right-to-left (\`w:bidi\`) support for Arabic and Hebrew
- Clean tables, lists, and inline math: $a^2 + b^2 = c^2$ and $\\pi \\approx 3.14159$

## العربية (Arabic — Right-to-Left)

يدعم PaperMD الكتابة من اليمين إلى اليسار تلقائياً مع تعيين خاصية الاتجاه \`w:bidi\` لكل فقرة وعنوان باللغة العربية.

## עברית (Hebrew — Right-to-Left)

תמיכה מלאה בכיווניות מימין לשמאל עבור מסמכים מקצועיים ודו-לשוניים.

## 中文 & देवनागरी (CJK & Devanagari)

| Language | Script Slot | Direction | Sample |
| :--- | :--- | :---: | :--- |
| العربية (Arabic) | \`cs\` + \`bidi\` | RTL | توثيق تقني احترافي |
| עברית (Hebrew) | \`cs\` + \`bidi\` | RTL | מסמכים מקצועיים |
| 中文 (Chinese) | \`eastAsia\` | LTR | 现代化文档排版引擎 |
| हिन्दी (Devanagari) | \`cs\` | LTR | देवनागरी लिपि समर्थन |
`,
  },
  {
    id: 'minimal-memo',
    label: 'Minimal Memo',
    description: 'Clean monochrome memo using the Minimal preset with custom margins',
    preset: 'minimal',
    options: {
      page: {
        size: 'A4',
        orientation: 'portrait',
      },
    },
    markdown: `---
title: Q4 Release Readiness Memo
author: Platform Architecture
date: 2026-11-30
---

# Summary

All release criteria for PaperMD v1.0 have been verified against the OOXML schema and round-trip parser suite.

## Key Milestones

1. **Zero shared mutable state** across concurrent Node.js conversions.
2. **Host & path validation** enabled by default for remote and local images.
3. **Byte-identical output** verified under \`--deterministic\` mode.

> [!WARNING]
> Always pass \`--strict\` in CI pipelines so missing image references or disallowed HTML blocks fail the build with exit code 2.

---

### Next Steps

- Publish \`papermd@1.0.0\` with dual ESM/CJS exports
- Verify \`papermd\` CLI flags and batch glob conversions
`,
  },
];
