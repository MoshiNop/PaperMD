import mammoth from 'mammoth';
import { describe, expect, it } from 'vitest';
import markdownDocx, {
  classes,
  colors,
  MarkdownDocx,
  markdownToDocx,
  numbering,
  Packer,
  styles,
  validateDocxBuffer,
} from '../src/core/entry-node';

describe('Core API & Markdown Conversion', () => {
  it('exports default markdownDocx, markdownToDocx alias, MarkdownDocx class, Packer, styles, colors, classes, numbering', () => {
    expect(typeof markdownDocx).toBe('function');
    expect(markdownToDocx).toBe(markdownDocx);
    expect(typeof MarkdownDocx).toBe('function');
    expect(typeof MarkdownDocx.convert).toBe('function');
    expect(typeof MarkdownDocx.covert).toBe('function');
    expect(typeof Packer.toBuffer).toBe('function');
    expect(typeof Packer.toBlob).toBe('function');
    expect(styles.classes).toBe(classes);
    expect(styles.colors.heading1).toBe('2F5597');
    expect(colors.heading1).toBe('2F5597');
    expect(numbering.config.length).toBeGreaterThanOrEqual(2);
  });

  it('converts all core Markdown & GFM constructs cleanly and passes OOXML validation + mammoth round-trip', async () => {
    const md = `# Heading One

## Heading Two

### Heading Three

#### Heading Four

##### Heading Five

###### Heading Six

Paragraph with **bold**, *italic*, ~~strikethrough~~, \`inline code\`, and a [hyperlink](https://example.com).

Line one  
Line two after hard break.

> A blockquote paragraph with *emphasis*.

- Bullet item one
  - Nested bullet item
- Bullet item two

1. First ordered item
2. Second ordered item

1. Restarted ordered list item one
2. Restarted ordered list item two

- [x] Completed task
- [ ] Pending task

\`\`\`js
const answer = 42;
\`\`\`

| Column A | Column B | Column C |
| :--- | :---: | ---: |
| Left | Center | Right |
| **Bold** | \`code\` | *Italic* |

---

Reference footnote[^1].

[^1]: Footnote body text explaining the claim.
`;

    const converter = new MarkdownDocx(md);
    const doc = await converter.toDocument({
      title: 'Core Conversion Verification',
      creator: 'PaperMD Tests',
      description: 'Verifies full Markdown to DOCX conversion',
    });
    const buffer = await Packer.toBuffer(doc);
    expect(buffer).toBeInstanceOf(Buffer);
    expect(buffer.length).toBeGreaterThan(2000);

    // Structural OOXML validation
    const validation = await validateDocxBuffer(buffer);
    expect(validation.valid).toBe(true);
    expect(validation.errors).toEqual([]);
    expect(validation.hasStyles).toBe(true);
    expect(validation.hasNumbering).toBe(true);
    expect(validation.hasFootnotes).toBe(true);
    expect(validation.hasBookmarks).toBe(true);

    // Check native Word checkboxes (w14:checkbox), table header repeat, hyperlink, headings
    expect(validation.documentXml).toContain('w14:checkbox');
    expect(validation.documentXml).toContain('w:tblHeader');
    expect(validation.documentXml).toContain('w:hyperlink');
    expect(validation.documentXml).toContain('MdHeading1');
    expect(validation.documentXml).toContain('MdHeading6');

    // Independent round-trip reader (mammoth)
    const extracted = await mammoth.extractRawText({ buffer });
    expect(extracted.value).toContain('Heading One');
    expect(extracted.value).toContain('Heading Six');
    expect(extracted.value).toContain('Paragraph with bold, italic, strikethrough, inline code');
    expect(extracted.value).toContain('Completed task');
    expect(extracted.value).toContain('Pending task');
    expect(extracted.value).toContain('Column A');
    expect(extracted.value).toContain('Left');
    expect(extracted.value).toContain('const answer = 42;');
  });

  it('respects ignoreFootnote, ignoreHtml, gfm: false, and breaks: true', async () => {
    const mdWithFnAndHtml = `Text[^1] and <span>raw</span>.\nLine after single newline.\n\n[^1]: Note text.`;

    const ignored = new MarkdownDocx(mdWithFnAndHtml, {
      ignoreFootnote: true,
      ignoreHtml: true,
      breaks: true,
    });
    const bufIgnored = await ignored.toBuffer();
    const valIgnored = await validateDocxBuffer(bufIgnored);
    expect(valIgnored.valid).toBe(true);
    expect(valIgnored.hasFootnotes).toBe(false);
    expect(valIgnored.documentXml).not.toContain('<span>');
    expect(valIgnored.documentXml).toContain('<w:br');

    // gfm: false disables GFM tables
    const tableMd = `| A | B |\n|---|---|\n| 1 | 2 |`;
    const noGfm = await new MarkdownDocx(tableMd, { gfm: false }).toBuffer();
    const valNoGfm = await validateDocxBuffer(noGfm);
    expect(valNoGfm.documentXml).not.toContain('<w:tbl>');
  });

  it('does not leak theme or style mutations between converter instances', async () => {
    const first = new MarkdownDocx('# First', {
      theme: { heading1: '12AB34', bodySize: 16 },
    });
    const second = new MarkdownDocx('# Second');

    const buf1 = await first.toBuffer();
    const buf2 = await second.toBuffer();

    const val1 = await validateDocxBuffer(buf1);
    const val2 = await validateDocxBuffer(buf2);

    expect(val1.stylesXml).toContain('12AB34');
    expect(val2.stylesXml).not.toContain('12AB34');
    expect(val2.stylesXml).toContain('2F5597');
  });

  it('supports MarkdownDocx.covert() alias and Packer.toBlob()', async () => {
    const doc = await MarkdownDocx.covert('# Alias Check');
    const blob = await Packer.toBlob(doc);
    expect(blob).toBeInstanceOf(Blob);
    expect(blob.size).toBeGreaterThan(1000);
  });

  it('keeps nested ordered lists on the same numbering instance (no 0.a. reset) and uses percentage table widths', async () => {
    const md = `1. Parent item one
   1. Nested item 1.1
   2. Nested item 1.2
2. Parent item two

| Col 1 | Col 2 | Col 3 |
| --- | --- | --- |
| Alpha | Beta | Gamma |
`;
    const buf = await new MarkdownDocx(md).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);

    // Every ordered list item in the nested list shares the exact same w:numId
    const numIdMatches = [...val.documentXml.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map(
      (m) => m[1],
    );
    expect(numIdMatches.length).toBe(4);
    expect(new Set(numIdMatches).size).toBe(1);

    // Level 0 and level 1 are both present
    expect(val.documentXml).toContain('<w:ilvl w:val="0"/>');
    expect(val.documentXml).toContain('<w:ilvl w:val="1"/>');

    // Table uses 100% percentage width so columns never clip outside margins
    expect(val.documentXml).toContain('w:type="pct"');
  });
});
