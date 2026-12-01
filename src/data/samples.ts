import type { MarkdownDocxOptions, ThemePresetName } from '../core/types';

export interface PlaygroundSample {
  id: string;
  label: string;
  description: string;
  preset: ThemePresetName;
  options?: Partial<MarkdownDocxOptions>;
  markdown: string;
}

export const PLAYGROUND_SAMPLES: PlaygroundSample[] = [
  {
    id: 'kitchen-sink',
    label: 'Full Showcase',
    description:
      'Complete onboarding showcase: images, charts, Mermaid & Graphviz diagrams, inline SVG, OMML math, tables, callouts, code blocks, page breaks, and footnotes',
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
title: PaperMD Complete Feature Guide
subtitle: Documents, Diagrams, Charts, Equations & Native Word Styling
author: PaperMD Editorial Studio
date: 2026-12-01
---

# Welcome to PaperMD :sparkles:

**PaperMD** converts Markdown into native Microsoft Word (\`.docx\`) files with real Word styles (\`Heading 1–6\`, \`Quote\`, \`Code\`, \`Caption\`, \`FootnoteText\`), editable equations, embedded images, and crisp diagrams[^1]. Jump straight to [Charts & Graphs](#charts-and-graphs), [Technical Diagrams](#technical-diagrams), or [Mathematical Equations](#mathematical-equations).

![Editorial document layout studio](/samples/editorial-workspace.jpg "540xauto")

> [!NOTE]
> Edit anything on the left to watch the live Word preview update instantly. Drag, paste, or click **Image** in the toolbar to embed local PNG, JPEG, WebP, GIF, or SVG files directly into your document.

## Rich Formatting, Callouts & Lists

Combine **bold**, *italic*, ~~strikethrough~~, \`inline code\`, <u>underlined terms</u>, <mark>highlighted phrases</mark>, chemical formulas like H<sub>2</sub>O, superscripts like 10<sup>6</sup>, smart typography ("curly quotes" and em-dashes --- handled automatically), and shortcuts such as <kbd>Ctrl</kbd> + <kbd>S</kbd> to download.

> "Good typography makes complex technical ideas effortless to read, whether on screen or printed on paper."

### Interactive Checklist & Nested Steps

- [x] Native Word semantic styles, internal bookmarks, and optional Table of Contents
- [x] Real raster images with exact pixel (\`"540xauto"\`) or percentage (\`"50%x50%"\`) sizing
- [x] Mermaid diagrams, XY & Pie charts, Gantt schedules, Graphviz DOT, and inline SVG
- [x] Editable Word OMML equations from \`$...$\`, \`$$...$$\`, \`\\(...\\)\`, and \`\\[...\\]\`
- [ ] Customize presets, typography, headers/footers, and margins in **Settings** :rocket:

1. Write structured Markdown with YAML frontmatter
   1. Organize sections using headings, tables, callouts, and task lists
   2. Add charts, architectural diagrams, images, and equations inline
2. Fine-tune page size, margins, and visual theme in **Settings**
3. Click **Download .docx** to export a clean Word document

<details>
<summary>Quick Tip: Keyboard Shortcuts & Document Controls</summary>
Press <strong>Ctrl/Cmd + S</strong> anywhere to export the <code>.docx</code> immediately. Drag the center divider to resize the editor and preview panes, or open <strong>Config JSON</strong> to import and export reusable theme settings.
</details>

<!-- pagebreak -->

## Charts & Graphs

PaperMD renders charts locally into crisp high-DPI visuals embedded straight inside the exported Word document.

### Throughput Benchmark (XY Bar & Line Chart)

\`\`\`mermaid
xychart-beta
    title "Conversion Throughput by Document Size"
    x-axis ["10 pg", "50 pg", "100 pg", "250 pg", "500 pg"]
    y-axis "Time (ms)" 0 --> 600
    bar [42, 108, 190, 335, 510]
    line [38, 96, 175, 315, 490]
\`\`\`

### Content Composition (Pie Chart)

\`\`\`mermaid
pie title Typical Technical Report Breakdown
    "Prose & Headings" : 42
    "Diagrams & Charts" : 24
    "Tables & Data" : 18
    "Equations & Code" : 16
\`\`\`

### Publishing Schedule (Gantt Chart)

\`\`\`mermaid
gantt
    title Quarterly Report Production Timeline
    dateFormat YYYY-MM-DD
    section Research
    Data Collection       :a1, 2026-01-05, 10d
    Statistical Modeling  :after a1, 8d
    section Writing & Review
    Draft & Diagrams      :2026-01-16, 10d
    Final Word Export     :2026-01-24, 5d
\`\`\`

<!-- pagebreak -->

## Technical Diagrams

Support spans **Mermaid** (flowcharts, sequence, class, state, ER, mindmaps, timelines, quadrants, git graphs), **Graphviz DOT**, and **inline SVG**.

### Conversion Pipeline (Mermaid Flowchart)

\`\`\`mermaid
flowchart LR
    A[Markdown + YAML] --> B[AST & Typed IR]
    B --> C{Rich Elements}
    C --> D[OMML Equations]
    C --> E[Mermaid & DOT Diagrams]
    C --> F[Scaled Images]
    D & E & F --> G((Native .docx))
\`\`\`

### Live Preview & Export Flow (Sequence Diagram)

\`\`\`mermaid
sequenceDiagram
    participant Author as Writer
    participant Engine as PaperMD Core
    participant Renderer as Diagram & Math Engine
    participant Word as Exported .docx
    Author->>Engine: Edit Markdown & Theme
    Engine->>Renderer: Compile LaTeX OMML + Diagrams
    Renderer-->>Engine: Native Math + High-DPI PNGs
    Engine-->>Word: Pack Validated OOXML Archive
\`\`\`

### Review Lifecycle (State Diagram)

\`\`\`mermaid
stateDiagram-v2
    [*] --> Draft
    Draft --> InReview : submit()
    InReview --> Revisions : requestChanges()
    Revisions --> InReview : update()
    InReview --> Published : approve()
    Published --> [*]
\`\`\`

### Module Architecture (Graphviz DOT)

\`\`\`dot
digraph PaperMD {
  rankdir=LR;
  node [shape=box, style="rounded,filled", fontname="Helvetica", fontsize=11];
  Parser [label="Markdown Parser", fillcolor="#EFF6FF", color="#2563EB"];
  Math [label="OMML Math", fillcolor="#F0FDF4", color="#16A34A"];
  Diagrams [label="Diagram Engine", fillcolor="#FEF3C7", color="#D97706"];
  Packer [label="OOXML Packer", fillcolor="#1E3A8A", fontcolor="#FFFFFF", color="#1E3A8A"];
  Parser -> Math -> Packer;
  Parser -> Diagrams -> Packer;
}
\`\`\`

### Inline Vector Graphic (SVG Block)

\`\`\`svg
<svg viewBox="0 0 540 100" width="540" height="100" xmlns="http://www.w3.org/2000/svg">
  <rect x="2" y="2" width="536" height="96" rx="10" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1.5"/>
  <rect x="18" y="20" width="156" height="60" rx="8" fill="#EFF6FF" stroke="#2563EB"/>
  <text x="96" y="46" text-anchor="middle" font-family="Arial, sans-serif" font-size="16" font-weight="700" fill="#1E3A8A">100% Native</text>
  <text x="96" y="66" text-anchor="middle" font-family="Arial, sans-serif" font-size="11" fill="#475569">Word Styles &amp; OMML</text>
  <rect x="192" y="20" width="156" height="60" rx="8" fill="#F0FDF4" stroke="#16A34A"/>
  <text x="270" y="46" text-anchor="middle" font-family="Arial, sans-serif" font-size="16" font-weight="700" fill="#14532D">15+ Diagrams</text>
  <text x="270" y="66" text-anchor="middle" font-family="Arial, sans-serif" font-size="11" fill="#475569">Mermaid · DOT · SVG</text>
  <rect x="366" y="20" width="156" height="60" rx="8" fill="#FEF3C7" stroke="#D97706"/>
  <text x="444" y="46" text-anchor="middle" font-family="Arial, sans-serif" font-size="16" font-weight="700" fill="#92400E">Hi-DPI Visuals</text>
  <text x="444" y="66" text-anchor="middle" font-family="Arial, sans-serif" font-size="11" fill="#475569">Auto-Scaled to Page</text>
</svg>
\`\`\`

<!-- pagebreak -->

## Mathematical Equations

Both dollar delimiters ($E = mc^2$) and LaTeX inline delimiters \\( e^{i\\pi} + 1 = 0 \\) compile into editable Word equations[^2].

Gaussian integral:

$$
\\int_{-\\infty}^{\\infty} e^{-x^2}\\,dx = \\sqrt{\\pi}
$$

Recurrence relation with stretchy delimiters and 2D rotation matrix:

\\[
T(n) = 2T\\left(\\frac{n}{2}\\right) + O(n), \\qquad
R(\\theta) = \\begin{bmatrix} \\cos\\theta & -\\sin\\theta \\\\ \\sin\\theta & \\cos\\theta \\end{bmatrix}
\\]

Multi-line aligned derivation and piecewise definition:

\\begin{align}
f(x) &= x^2 + 2x + 1 \\\\
f'(x) &= 2x + 2
\\end{align}

$$
g(x) = \\begin{cases}
x^2 & x \\ge 0 \\\\
-x & x < 0
\\end{cases}
$$

## Structured Tables, Code & Scaled Images

| Capability | Markdown Input | Word Output | Alignment |
| :--- | :--- | :---: | ---: |
| Headings & Links | \`# Heading\` + \`[Jump](#id)\` | Native Styles & Bookmarks | 100% |
| Equations | \`$...$\`, \`$$...$$\`, \`\\[...\\]\` | Editable OMML Math | 100% |
| Charts & Graphs | \`mermaid\`, \`dot\`, \`svg\` | Crisp Embedded PNG | 100% |
| Images | \`![alt](url "50%x50%")\` | Scaled Figure + Caption | 100% |

### Syntax-Highlighted Code Block

\`\`\`typescript lineNumbers
import markdownDocx, { Packer } from 'papermd';

export async function exportReport(source: string): Promise<Uint8Array> {
  const doc = await markdownDocx(source, {
    preset: 'report',
    numberFiguresAndTables: true,
    math: { engine: 'katex', libreOfficeCompat: false },
  });
  return new Uint8Array(await Packer.toBuffer(doc));
}
\`\`\`

### Percentage-Scaled Figure & Definition List

![Layered archival paper architecture](/samples/paper-geometry.jpg "50%x50%")

OOXML
: Office Open XML (ECMA-376), the native zipped XML document format used by Microsoft Word and LibreOffice Writer.

OMML
: Office Math Markup Language, storing mathematical formulas as natively editable equation objects instead of static bitmaps.

> [!TIP]
> Open **Settings → Page** to toggle custom headers, footers, page numbers, paper size, and margins, or switch diagram themes under **Settings → Options**.

[^1]: PaperMD supports customizable theme presets, font families, CSS-shorthand page margins, JSON/YAML config files, and isolated per-document styling.
[^2]: Toggle **LibreOffice Compat** under Settings → Options when exporting equations targeting older LibreOffice Writer versions.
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
