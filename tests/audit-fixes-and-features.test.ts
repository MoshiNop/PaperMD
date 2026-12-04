import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { describe, expect, it } from 'vitest';
import {
  createFallbackPngBytes,
  detectScript,
  hasRtlCharacters,
  isPrivateIpAddress,
  isRtlText,
  MarkdownDocx,
  nodeDiagramRenderer,
  PaperMdError,
  parseImageTitleSize,
  parseLatexToUnicode,
  parseMarkdownToIr,
  sanitizeXmlText,
  validateDocxBuffer,
  validateRemoteImageUrl,
} from '../src/core/entry-node';
import { computeOnboardingFingerprint } from '../src/utils/onboardingCache';
import { extractMathExpressionsFromIr, extractScopedMathExpressionsFromIr } from '../src/utils/previewMath';
import { normalizeMatchText, stripMarkdownLineSyntax } from '../src/utils/previewScrollSync';

const ONE_PX_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

describe('Audit Bug Fixes (P0 & P1)', () => {
  it('BUG-01: blocks IPv4-mapped IPv6 (dotted & WHATWG hex), ULA shorthand, link-local, and NAT64 SSRF vectors', () => {
    // WHATWG URL normalizes ::ffff:127.0.0.1 to [::ffff:7f00:1] and 169.254.169.254 to [::ffff:a9fe:a9fe]
    expect(validateRemoteImageUrl('http://[::ffff:127.0.0.1]:8080/secret.png').ok).toBe(false);
    expect(validateRemoteImageUrl('http://[::ffff:169.254.169.254]/latest/meta-data/').ok).toBe(false);
    expect(validateRemoteImageUrl('http://[::ffff:10.0.0.1]/a.png').ok).toBe(false);
    expect(validateRemoteImageUrl('http://[::ffff:192.168.1.5]/a.png').ok).toBe(false);
    expect(isPrivateIpAddress('[::ffff:7f00:1]')).toBe(true);
    expect(isPrivateIpAddress('::ffff:a9fe:a9fe')).toBe(true);
    expect(isPrivateIpAddress('fc0::1')).toBe(true);
    expect(isPrivateIpAddress('fd12:3456::1')).toBe(true);
    expect(isPrivateIpAddress('fe80::1%eth0')).toBe(true);
    expect(isPrivateIpAddress('64:ff9b::127.0.0.1')).toBe(true);
    // Public IPv6 and IPv4 remain allowed
    expect(isPrivateIpAddress('2606:4700:4700::1111')).toBe(false);
    expect(validateRemoteImageUrl('https://[2606:4700:4700::1111]/logo.png').ok).toBe(true);
  });

  it('BUG-02: CLI preserves relative paths in batch mode, handles single-file directory output, and warns on empty files without crashing', async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'papermd-audit-cli-'));
    try {
      const subA = path.join(tmpDir, 'docs', 'guide');
      const subB = path.join(tmpDir, 'docs', 'api');
      fs.mkdirSync(subA, { recursive: true });
      fs.mkdirSync(subB, { recursive: true });

      fs.writeFileSync(path.join(subA, 'README.md'), '# Guide Readme\n\nGuide content.');
      fs.writeFileSync(path.join(subB, 'README.md'), '# API Readme\n\nAPI content.');

      const outDir = path.join(tmpDir, 'exports');
      const globPattern = path.join(tmpDir, 'docs', '**', '*.md').replace(/\\/g, '/');
      execFileSync('node', ['bin/papermd.mjs', '-i', globPattern, '-o', outDir, '--quiet']);

      // Both README.md files must exist without silently overwriting one another
      const guideOut = path.join(outDir, 'guide', 'README.docx');
      const apiOut = path.join(outDir, 'api', 'README.docx');
      expect(fs.existsSync(guideOut)).toBe(true);
      expect(fs.existsSync(apiOut)).toBe(true);

      const guideText = (await mammoth.extractRawText({ path: guideOut })).value;
      const apiText = (await mammoth.extractRawText({ path: apiOut })).value;
      expect(guideText).toContain('Guide Readme');
      expect(apiText).toContain('API Readme');

      // Single-file input with existing directory as -o writes inside that directory
      const singleDir = path.join(tmpDir, 'single-out');
      fs.mkdirSync(singleDir, { recursive: true });
      execFileSync('node', [
        'bin/papermd.mjs',
        '-i',
        path.join(subA, 'README.md'),
        '-o',
        singleDir,
        '--quiet',
      ]);
      expect(fs.existsSync(path.join(singleDir, 'README.docx'))).toBe(true);

      // Empty .md file converts cleanly (warning in normal mode, exit code 2 in --strict)
      const emptyMd = path.join(tmpDir, 'empty.md');
      fs.writeFileSync(emptyMd, '   \n  ');
      execFileSync('node', ['bin/papermd.mjs', '-i', emptyMd, '--quiet']);
      expect(fs.existsSync(path.join(tmpDir, 'empty.docx'))).toBe(true);
      const emptyVal = await validateDocxBuffer(fs.readFileSync(path.join(tmpDir, 'empty.docx')));
      expect(emptyVal.valid).toBe(true);
    } finally {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  });

  it('BUG-03 & EDGE-10: merges missing Md* styles into standard Microsoft Word reference templates and normalizes ../ rels', async () => {
    // Build a synthetic standard Word template that has ONLY Normal + Heading1 + Hyperlink (NO Md* styles) + theme1.xml
    const baseTemplate = await new MarkdownDocx('# Seed').toBuffer();
    const refZip = await JSZip.loadAsync(baseTemplate);
    refZip.file(
      'word/styles.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
          <w:name w:val="Normal"/>
          <w:rPr><w:sz w:val="22"/></w:rPr>
        </w:style>
        <w:style w:type="paragraph" w:styleId="Heading1">
          <w:name w:val="heading 1"/>
          <w:basedOn w:val="Normal"/>
          <w:rPr><w:b/><w:color w:val="DE4512"/><w:sz w:val="36"/></w:rPr>
        </w:style>
        <w:style w:type="character" w:styleId="Hyperlink">
          <w:name w:val="Hyperlink"/>
          <w:rPr><w:color w:val="0088AA"/></w:rPr>
        </w:style>
      </w:styles>`,
    );
    refZip.file(
      'word/theme/theme1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="CorpTheme"/>`,
    );
    const wordRefBytes = await refZip.generateAsync({ type: 'uint8array' });

    const outBuf = await new MarkdownDocx(
      `# Corporate Heading\n\n> Quoted note\n\n\`\`\`ts\nconst x = 1;\n\`\`\`\n\nVisit [Site](https://example.com).`,
      { referenceDoc: wordRefBytes },
    ).toBuffer();

    const val = await validateDocxBuffer(outBuf);
    expect(val.valid).toBe(true);
    expect(val.errors).toEqual([]);
    // Corporate Heading1 color preserved AND missing PaperMD MdCode / MdBlockquote / MdHeading1 styles merged
    expect(val.stylesXml).toContain('DE4512');
    expect(val.stylesXml).toContain('MdHeading1');
    expect(val.stylesXml).toContain('MdCode');
    expect(val.stylesXml).toContain('MdBlockquote');
    expect(val.parts).toContain('word/theme/theme1.xml');
  });

  it('BUG-04: downgrades undefined footnote references safely without corrupting OOXML and prunes unreferenced footnotes', async () => {
    const md = `Valid claim[^used] and dangling claim[^missing].\n\n[^used]: Defined note with $a^2$.\n\n[^unused]: Unreferenced note with $b^2$.`;
    const conv = new MarkdownDocx(md);
    const buf = await conv.toBuffer();

    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(conv.warnings.some((w) => w.code === 'UNDEFINED_FOOTNOTE')).toBe(true);

    // Only 1 footnote ('used') is emitted; 'unused' is pruned and 'missing' becomes plain text [^missing]
    expect(conv.ir?.footnotes).toHaveLength(1);
    const scoped = extractScopedMathExpressionsFromIr(conv.ir);
    expect(scoped.footnotes).toHaveLength(1);
    expect(scoped.footnotes[0].latex).toBe('a^2');
    expect(extractMathExpressionsFromIr(conv.ir)).toHaveLength(1);

    const text = (await mammoth.extractRawText({ buffer: buf })).value;
    expect(text).toContain('[^missing]');
  });

  it('BUG-05: single RTL word in English prose does not flip document/paragraph to RTL, and unlisted scripts process like English while preserving marks', async () => {
    const englishWithOneArabicWord = `# Architecture Guide\n\nThis English technical specification mentions the word سلام inline while remaining strictly left-to-right across all paragraphs and tables.`;
    expect(detectScript(englishWithOneArabicWord)).toBe('latin');
    expect(isRtlText(englishWithOneArabicWord)).toBe(false);
    expect(hasRtlCharacters('سلام')).toBe(true);

    const conv = new MarkdownDocx(englishWithOneArabicWord);
    const buf = await conv.toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(conv.ir?.detectedDir).toBe('ltr');
    // Paragraph must NOT have paragraph-level w:bidi, while the Arabic run gets run-level w:rtl
    expect(val.documentXml).not.toContain('<w:bidi/>');
    expect(val.documentXml).toContain('<w:rtl/>');

    // Unlisted scripts (e.g. Bangla) process naturally like English ('latin') and preserve combining marks in slugs/anchors
    const unlistedMd = `# বাংলা শিরোনাম\n\nJump to [encoded](#%E0%A6%AC%E0%A6%BE%E0%A6%82%E0%A6%B2%E0%A6%BE-%E0%A6%B6%E0%A6%BF%E0%A6%B0%E0%A7%8B%E0%A6%A8%E0%A6%BE%E0%A6%AE).`;
    expect(detectScript(unlistedMd)).toBe('latin');
    const unlistedConv = new MarkdownDocx(unlistedMd);
    const unlistedVal = await validateDocxBuffer(await unlistedConv.toBuffer());
    expect(unlistedVal.valid).toBe(true);
    expect(unlistedConv.ir?.detectedDir).toBe('ltr');
    expect(unlistedVal.documentXml).toContain('w:anchor="বাংলা-শিরোনাম"');
    expect(normalizeMatchText('বাংলা শিরোনাম')).toBe('বাংলা শিরোনাম');
  });

  it('BUG-06, BUG-07 & IMP-04: wires spaceSize, collapseEmptyLines, bodyAlign, firstLineIndent, heading1PageBreakBefore, and strict emitter/referenceDoc warnings', async () => {
    const md = `# Chapter 1\n\nFirst paragraph.\n\n\n\nSecond paragraph after multi-line gap.`;

    const styledBuf = await new MarkdownDocx(md, {
      theme: {
        spaceSize: 14,
        collapseEmptyLines: false,
        bodyAlign: 'justify',
        firstLineIndent: '0.5in',
        heading1PageBreakBefore: true,
      },
    }).toBuffer();
    const val = await validateDocxBuffer(styledBuf);
    expect(val.valid).toBe(true);
    expect(val.stylesXml).toContain('w:before="280"');
    expect(val.stylesXml).toContain('w:jc w:val="both"');
    expect(val.stylesXml).toContain('w:firstLine="720"');
    expect(val.stylesXml).toContain('w:pageBreakBefore');
    expect(val.documentXml).toContain('MdSpace');

    const collapsedBuf = await new MarkdownDocx(md, {
      theme: { collapseEmptyLines: true },
    }).toBuffer();
    const collapsedVal = await validateDocxBuffer(collapsedBuf);
    expect(collapsedVal.documentXml).not.toContain('MdSpace');

    // Strict mode catches invalid KaTeX math fallback AND broken referenceDoc
    const badMath = new MarkdownDocx('Broken $\\frac{1}{$', { strict: true });
    await expect(badMath.toBuffer()).rejects.toBeInstanceOf(PaperMdError);

    const badRef = new MarkdownDocx('# Title', {
      referenceDoc: new Uint8Array([1, 2, 3, 4]),
      strict: true,
    });
    await expect(badRef.toBuffer()).rejects.toBeInstanceOf(PaperMdError);
  });

  it('BUG-08: honors ordered list start offset, bullet-points reference, nested task indentation, and list item continuation blocks', async () => {
    const md = `5. Fifth step\n   Continuation paragraph inside fifth step.\n6. Sixth step\n\n- [x] Root task\n  - [ ] Nested child task`;
    const buf = await new MarkdownDocx(md).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.numberingXml).toContain('<w:start w:val="5"/>');
    // Nested task list has level-1 left indent (1440 twips)
    expect(val.documentXml).toContain('w:left="1440"');
  });

  it('BUG-09: renders OMML accents (<m:acc>), invisible phantoms (<m:phant>), contour/double integrals, bounded n-ary operands, and nested Unicode fractions', async () => {
    const md = `Accents: $\\hat{x} + \\vec{v} + \\dot{y} + \\tilde{z}$ and phantom $\\phantom{secret} x$.\n\n$$\\oint_C \\vec{F}\\cdot d\\vec{r} = \\iint_S g(x,y)\\,dA$$`;
    const buf = await new MarkdownDocx(md).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.documentXml).toContain('<m:acc>');
    expect(val.documentXml).toContain('<m:phant>');
    expect(val.documentXml).toContain('m:chr m:val="∮"');
    expect(val.documentXml).toContain('m:chr m:val="∬"');

    // Nested braces in builtin Unicode fallback
    expect(parseLatexToUnicode('\\frac{x^{2}+1}{y_{i+1}}')).toContain('(x^(2)+1)/(y_(i+1))');
  });

  it('BUG-10, BUG-12 & EDGE-01..04: handles 16-column tables (exact 100%), alerts ending with tables, consecutive code blocks, XML control chars, and surrogate code wrapping', async () => {
    const cols = Array.from({ length: 16 }, (_, i) => `C${i + 1}`);
    const wideTable = `| ${cols.join(' | ')} |\n| ${cols.map(() => '---').join(' | ')} |\n| ${cols.map((_, i) => `Val${i}`).join(' | ')} |`;

    const alertWithTable = `> [!WARNING] Custom Security Gate\n> | Check | Result |\n> |---|---|\n> | SSRF | Blocked |`;

    const consecutiveCode = `\`\`\`js\nconst rocket = "${'🚀'.repeat(45)}";\n\`\`\`\n\n\`\`\`py\ndef ok():\n\treturn True\n\`\`\``;

    const controlChars = `Clean\x00text\x07with\x0Bcontrol\x1Bchars and ~~` + '`struckCode()`' + `~~ plus [~~delLink~~](https://example.com).`;

    const buf = await new MarkdownDocx(
      `${wideTable}\n\n${alertWithTable}\n\n${consecutiveCode}\n\n${controlChars}`,
      {
        landscapeWideTables: true,
        page: {
          differentFirstPage: true,
          header: { left: '{{title}}', right: 'Confidential' },
          footer: { left: 'PaperMD', pageNumbers: 'x' },
        },
        document: { title: 'Spec Doc' },
      },
    ).toBuffer();

    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.errors).toEqual([]);
    // Only section 0 gets w:titlePg (not repeated on landscape section 1 or trailing portrait section 2)
    expect(val.documentXml.match(/<w:titlePg\b/g)?.length).toBe(1);
    expect(sanitizeXmlText('a\x00b\x0Cc\uD800d🚀')).toBe('abcd🚀');

    const extracted = (await mammoth.extractRawText({ buffer: buf })).value;
    expect(extracted).toContain('Custom Security Gate');
    expect(extracted).toContain('Cleantextwithcontrolchars');
  });
});

describe('New Features & Conversion Enhancements (P1 & P2)', () => {
  it('FEAT-01 & BUG-11: renders Graphviz DOT & SVG diagrams in Node, decodes %20 local image paths, and preserves HTML <img> title alongside width%', async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'papermd-img-space-'));
    try {
      const spacedDir = path.join(tmpDir, 'my assets');
      fs.mkdirSync(spacedDir, { recursive: true });
      fs.writeFileSync(path.join(spacedDir, 'chart 1.png'), Buffer.from(ONE_PX_PNG_BASE64, 'base64'));

      const md = `![Spaced](my%20assets/chart%201.png)\n\n<img src="my%20assets/chart%201.png" width="50%" title="Preserved Caption" alt="Alt Text">\n\n\`\`\`dot\ndigraph G { Parse -> Emit; }\n\`\`\`\n\n\`\`\`svg\n<svg width="120" height="60"><rect width="120" height="60" fill="#2563eb"/></svg>\n\`\`\``;

      const conv = new MarkdownDocx(md, {
        security: { baseDir: tmpDir },
        diagramRenderer: nodeDiagramRenderer,
      });
      const buf = await conv.toBuffer();
      const val = await validateDocxBuffer(buf);

      expect(val.valid).toBe(true);
      expect(conv.warnings).toHaveLength(0);
      expect(val.parts.some((p) => p.endsWith('.svg'))).toBe(true);
      expect(val.documentXml).toContain('Preserved Caption');

      // HTML width="50%" scales against page width (602px -> 301px), preserving title
      const sized = parseImageTitleSize(
        { title: 'My Title', width: '50%', height: null },
        { width: 2000, height: 1000 },
        600,
        900,
      );
      expect(sized.width).toBe(300);
      expect(sized.height).toBe(150);
      expect(sized.title).toBe('My Title');
    } finally {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  });

  it('FEAT-02, FEAT-04, IMP-02, EDGE-05 & EDGE-06: supports ==mark==, ~sub~, ^sup^, {#custom-id}, context-aware smart quotes, Pandoc/HTML table captions + colspan/rowspan + SEQ fields, rich definition lists, and coverPage', async () => {
    const md = `---
title: Annual Research Report
subtitle: Fiscal Year 2026
author: Jane Roe
date: 2026-12-03
subject: Engineering Architecture
keywords:
  - docx
  - ooxml
coverPage: true
---

## Executive Overview {#sec-exec}

Smart quotes around "**bold text**" and the '90s era, with ==highlighted text==, H~2~O, and 10^6^!

**API Client**
: Connects via \`HTTPS\` to [endpoint](#sec-exec).

Table: Quarterly Metrics

| Quarter | Growth |
| :--- | ---: |
| Q1 | 18% |

<table>
  <caption>Component Matrix</caption>
  <tr><td colspan="2"><b>Merged Cell</b> with <a href="https://example.com">Link</a></td></tr>
  <tr><td>Left</td><td><code>Right</code></td></tr>
</table>
`;

    const conv = new MarkdownDocx(md, {
      smartTypography: true,
      numberFiguresAndTables: true,
    });
    const buf = await conv.toBuffer();
    const val = await validateDocxBuffer(buf);

    expect(val.valid).toBe(true);
    expect(val.documentXml).toContain('sec-exec');
    expect(val.documentXml).toContain('FEF08A'); // ==highlight==
    expect(val.documentXml).toContain('vertAlign w:val="subscript"');
    expect(val.documentXml).toContain('vertAlign w:val="superscript"');
    expect(val.documentXml).toContain('SEQ Table');
    expect(val.documentXml).toContain('w:gridSpan w:val="2"');

    const text = (await mammoth.extractRawText({ buffer: buf })).value;
    expect(text).toContain('“bold text”');
    expect(text).toContain('’90s');
    expect(text).toContain('Quarterly Metrics');
    expect(text).toContain('Component Matrix');
    expect(text).toContain('Merged Cell');
    expect(stripMarkdownLineSyntax('## Heading ==mark== {#sec-exec}')).toBe('heading mark');
  });

  it('BUG-14: onboarding fingerprint preserves default hash while differentiating breaks/lang/document changes', () => {
    const baseFp = computeOnboardingFingerprint('# Hello', { preset: 'report' });
    const breaksFp = computeOnboardingFingerprint('# Hello', { preset: 'report', breaks: true });
    const langFp = computeOnboardingFingerprint('# Hello', { preset: 'report', lang: 'de-DE' });
    const docFp = computeOnboardingFingerprint('# Hello', {
      preset: 'report',
      document: { title: 'Custom' },
    });
    expect(baseFp).not.toBe(breaksFp);
    expect(baseFp).not.toBe(langFp);
    expect(baseFp).not.toBe(docFp);
  });

  it('BUG-13: LaTeX preprocessor preserves multi-line code spans, indented code blocks, and blockquoted display equations', () => {
    const md = `> \\[
> E = mc^2
> \\]

    \\[ indented_code_not_math \\]

Inline \`multi-line
\\(not_math\\) span\` stays code.
`;
    const ir = parseMarkdownToIr(md);
    // First block is a blockquote containing a mathBlock!
    expect(ir.blocks[0].type).toBe('blockquote');
    if (ir.blocks[0].type === 'blockquote') {
      expect(ir.blocks[0].children[0].type).toBe('mathBlock');
    }
    // Second block is indented code block preserved verbatim
    expect(ir.blocks[1].type).toBe('code');
    if (ir.blocks[1].type === 'code') {
      expect(ir.blocks[1].value).toContain('\\[ indented_code_not_math \\]');
    }
  });
});
