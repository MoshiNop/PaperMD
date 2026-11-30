import mammoth from 'mammoth';
import { describe, expect, it } from 'vitest';
import {
  createFallbackPngBytes,
  MarkdownDocx,
  PaperMdError,
  validateDocxBuffer,
} from '../src/core/entry-node';

describe('Phase 2 P0 & P1 Features', () => {
  it('generates native Word TOC field with updateFields, page setup, headers/footers, and page breaks', async () => {
    const md = `---
title: Architecture Spec
subtitle: Release 1.0
author: Jane Doe
date: 2026-11-30
---

# Section One

Jump to [Section Two](#section-two).

<!-- pagebreak -->

# Section Two

After explicit HTML pagebreak.

\\newpage

## Subsection 2.1

After LaTeX newpage.
`;

    const buf = await new MarkdownDocx(md, {
      toc: { enabled: true, title: 'Contents', maxDepth: 3, updateOnOpen: true },
      page: {
        size: 'Letter',
        orientation: 'portrait',
        differentFirstPage: true,
        header: { right: 'Architecture Spec', firstPage: '' },
        footer: { center: 'Confidential', pageNumbers: 'x-of-y' },
      },
    }).toBuffer();

    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.hasTocField).toBe(true);
    expect(val.hasBookmarks).toBe(true);
    expect(val.documentXml).toContain('w:anchor="section-two"');
    expect(val.documentXml).toContain('w:br w:type="page"');
    expect(val.documentXml).toContain('w:titlePg');
    expect(val.parts.some((p) => p.startsWith('word/header'))).toBe(true);
    expect(val.parts.some((p) => p.startsWith('word/footer'))).toBe(true);

    const text = (await mammoth.extractRawText({ buffer: buf })).value;
    expect(text).toContain('Architecture Spec');
    expect(text).toContain('Release 1.0');
    expect(text).toContain('Jane Doe');
  });

  it('omits header and footer XML parts completely by default when not enabled', async () => {
    const buf = await new MarkdownDocx('# Clean Document\n\nNo headers or footers by default.').toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.parts.some((p) => p.startsWith('word/header'))).toBe(false);
    expect(val.parts.some((p) => p.startsWith('word/footer'))).toBe(false);
  });

  it('syntax-highlights code blocks with colored runs and line numbers', async () => {
    const md = `\`\`\`typescript lineNumbers
export function greet(name: string): string {
  return "Hello, " + name;
}
\`\`\``;

    const buf = await new MarkdownDocx(md, {
      codeHighlight: { enabled: true, lineNumbers: true, wrapLines: true },
    }).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    // Keyword red (CF222E) and line number gutter
    expect(val.documentXml).toContain('CF222E');
    expect(val.documentXml).toContain('1 │ ');
  });

  it('supports Arabic RTL, Hebrew RTL, Devanagari, and CJK scripts with proper font slots & bidi', async () => {
    const md = `---
lang: ar-SA
---

# العربية

هذا نص عربي من اليمين إلى اليسار.

## עברית

טקסט בעברית מימין לשמאל.

## हिन्दी

यह देवनागरी लिपि परीक्षण है।

## 中文

这是一段中文测试文本。
`;

    const buf = await new MarkdownDocx(md).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.stylesXml).toContain('Tahoma');
    expect(val.stylesXml).toContain('ar-SA');
    expect(val.documentXml).toContain('w:bidi');
  });

  it('renders GitHub alerts, safe HTML subset, definition lists, emoji shortcodes, smart typography, figure/table numbers, endnotes, and landscape sections', async () => {
    const md = `> [!NOTE]
> Important architectural note.

> [!WARNING]
> Check limits before deploying.

Chemistry: H<sub>2</sub>O, Power: x<sup>2</sup>, <u>underlined</u>, <mark>marked</mark>, <kbd>Ctrl</kbd>, :rocket: "smart quotes" --- em dash...

<details>
<summary>Expandable Details</summary>

Hidden body text rendered cleanly in DOCX.

</details>

Term One
: First definition body.

<!-- landscape-start -->

| C1 | C2 | C3 | C4 | C5 | C6 |
|---|---|---|---|---|---|
| 1 | 2 | 3 | 4 | 5 | 6 |

<!-- landscape-end -->

Claim with endnote[^e1].

[^e1]: Endnote explanation text.
`;

    const buf = await new MarkdownDocx(md, {
      emojiShortcodes: true,
      smartTypography: true,
      numberFiguresAndTables: true,
      footnoteMode: 'endnotes',
    }).toBuffer();

    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.documentXml).toContain('w:orient="landscape"');
    expect(val.documentXml).toContain('FEF08A'); // <mark> highlight

    const text = (await mammoth.extractRawText({ buffer: buf })).value;
    expect(text).toContain('Important architectural note.');
    expect(text).toContain('🚀');
    expect(text).toContain('“smart quotes”');
    expect(text).toContain('—');
    expect(text).toContain('Expandable Details');
    expect(text).toContain('Term One');
    expect(text).toContain('Table 1');
    expect(text).toContain('Endnotes');
    expect(text).toContain('Endnote explanation text.');
  });

  it('produces byte-identical output in deterministic mode and inherits styles via referenceDoc', async () => {
    const md = `# Determinism Check\n\nSame input yields identical bytes.`;
    const b1 = await new MarkdownDocx(md, {
      deterministic: true,
      fixedTimestamp: '2026-01-01T00:00:00.000Z',
    }).toBuffer();
    const b2 = await new MarkdownDocx(md, {
      deterministic: true,
      fixedTimestamp: '2026-01-01T00:00:00.000Z',
    }).toBuffer();
    expect(Buffer.compare(b1, b2)).toBe(0);

    // Use a custom themed docx as a --reference-doc template
    const templateDoc = await new MarkdownDocx('# Template', {
      theme: { heading1: 'AB12CD' },
    }).toBuffer();

    const inherited = await new MarkdownDocx('# Inherited Doc', {
      referenceDoc: templateDoc,
    }).toBuffer();
    const val = await validateDocxBuffer(inherited);
    expect(val.valid).toBe(true);
    expect(val.stylesXml).toContain('AB12CD');
  });

  it('enforces strict mode and executes custom IR plugins', async () => {
    const strictConv = new MarkdownDocx('Hello <script>bad()</script>', { strict: true });
    await expect(strictConv.toBuffer()).rejects.toBeInstanceOf(PaperMdError);

    const pluginBuf = await new MarkdownDocx('# Plugin Test', {
      plugins: [
        {
          name: 'append-notice',
          transformIr(doc) {
            doc.blocks.push({
              type: 'paragraph',
              children: [{ type: 'text', value: 'Injected by PaperMD plugin' }],
            });
          },
        },
      ],
    }).toBuffer();

    const text = (await mammoth.extractRawText({ buffer: pluginBuf })).value;
    expect(text).toContain('Injected by PaperMD plugin');
  });

  it('benchmarks a 500-page document cleanly without quadratic slowdown', async () => {
    // ~500 pages (~2500 paragraphs + 100 headings + 50 tables)
    const section = (i: number) =>
      `## Chapter ${i}\n\n` +
      Array.from(
        { length: 25 },
        (_, p) =>
          `Paragraph ${i}.${p} verifying linear scaling and memory efficiency across long technical publications with **bold**, *italic*, and \`inlineCode\`.`,
      ).join('\n\n') +
      `\n\n| Metric | Value |\n|---|---|\n| Chapter | ${i} |\n| Status | OK |\n\n`;

    const hugeMd = `# 500-Page Performance Benchmark\n\n${Array.from({ length: 100 }, (_, i) => section(i + 1)).join('')}`;

    const start = performance.now();
    const buf = await new MarkdownDocx(hugeMd, { codeHighlight: false }).toBuffer();
    const elapsedMs = performance.now() - start;

    expect(buf.length).toBeGreaterThan(20_000);
    expect(elapsedMs).toBeLessThan(15_000); // Well under 15s budget
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.documentXml.length).toBeGreaterThan(1_000_000); // >1MB uncompressed OOXML
  });

  it('embeds Mermaid, Graphviz DOT, and SVG diagrams via diagramRenderer and preserves source gracefully on fallback', async () => {
    const md = `# Diagrams

\`\`\`mermaid
flowchart TD
  A[Start] --> B[End]
\`\`\`

\`\`\`dot
digraph G { A -> B; }
\`\`\`

\`\`\`svg
<svg width="100" height="40"></svg>
\`\`\`

Table with inline HTML:

| Col | Content |
|---|---|
| A | <span>Inline span</span> and <em>emphasis</em> |

<dl>
  <dt>Definition list</dt>
  <dd>Is rendered cleanly without warnings.</dd>
</dl>
`;

    const renderedFormats: string[] = [];
    const conv = new MarkdownDocx(md, {
      diagramRenderer: {
        async render(_code, format) {
          renderedFormats.push(format);
          return {
            type: 'png',
            data: createFallbackPngBytes(),
            width: 400,
            height: 200,
          };
        },
      },
    });
    const buf = await conv.toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(renderedFormats).toEqual(['mermaid', 'graphviz', 'svg']);
    expect(val.parts.some((p) => p.startsWith('word/media/'))).toBe(true);
    expect(val.documentXml.match(/<w:drawing>/g)?.length).toBe(3);
    expect(conv.warnings.filter((w) => w.code === 'UNSUPPORTED_HTML')).toHaveLength(0);

    // Fallback when no renderer is provided: preserves code blocks cleanly with warning
    const fallbackConv = new MarkdownDocx(md);
    const fallbackBuf = await fallbackConv.toBuffer();
    const fallbackVal = await validateDocxBuffer(fallbackBuf);
    expect(fallbackVal.valid).toBe(true);
    expect(fallbackConv.warnings.some((w) => w.code === 'DIAGRAM_FALLBACK')).toBe(true);
    const fallbackText = (await mammoth.extractRawText({ buffer: fallbackBuf })).value;
    expect(fallbackText).toContain('flowchart TD');
    expect(fallbackText).toContain('Inline span');
    expect(fallbackText).toContain('Definition list');
  });
});
