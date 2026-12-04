import remarkFrontmatter from 'remark-frontmatter';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import remarkParse from 'remark-parse';
import { unified } from 'unified';
import YAML from 'yaml';
import { getScriptProfile, isRtlText } from './scripts';
import type {
  AlertType,
  DiagramFormat,
  HtmlHandlingMode,
  ImageTokenLike,
  IrBlock,
  IrDiagramSource,
  IrDocument,
  IrFootnoteDef,
  IrFrontmatter,
  IrHeadingBookmark,
  IrImageInline,
  IrInline,
  IrListItem,
  IrTableCell,
  MarkdownDocxOptions,
  PaperMdWarning,
} from './types';

// ============================================================
// XML 1.0 Input Sanitization & HTML Entity Decoding
// ============================================================

function sanitizeXmlInput(markdown: string): string {
  if (!markdown) return '';
  // Convert standalone form-feed (\f / \x0C) lines to pagebreak comments (preserving line count),
  // strip illegal XML 1.0 control chars, and replace unpaired UTF-16 surrogates.
  return markdown
    .replace(/^[ \t]*\x0C[ \t]*$/gm, '<!-- pagebreak -->')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '\uFFFD');
}

function decodeHtmlEntities(str: string): string {
  return str
    .replace(/&nbsp;/gi, ' ')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&#(\d+);/g, (_m, dec: string) => {
      const cp = Number(dec);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : _m;
    })
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex: string) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : _m;
    })
    .replace(/&amp;/gi, '&');
}

// ============================================================
// LaTeX Math Delimiter Preprocessor (\(...\), \[...\], \begin{equation}, $$)
// ============================================================

function parseBlockquoteLine(line: string): {
  bqRaw: string;
  bqPrefix: string;
  blankLine: string;
  bqDepth: number;
  content: string;
} {
  const bqMatch = line.match(/^(\s*(?:>[ \t]?)+)(.*)$/);
  if (!bqMatch) {
    return { bqRaw: '', bqPrefix: '', blankLine: '', bqDepth: 0, content: line };
  }
  const bqRaw = bqMatch[1];
  const bqPrefix = /[ \t]$/.test(bqRaw) ? bqRaw : `${bqRaw} `;
  const blankLine = bqRaw.replace(/[ \t]+$/, '');
  const bqDepth = (bqRaw.match(/>/g) ?? []).length;
  return { bqRaw, bqPrefix, blankLine, bqDepth, content: bqMatch[2] };
}

function isEffectiveBlankLine(line: string): boolean {
  const { content } = parseBlockquoteLine(line);
  return content.trim() === '';
}

function findExactBacktickRun(str: string, startPos: number, targetTicks: number): number {
  let pos = startPos;
  while (pos < str.length) {
    if (str[pos] === '`') {
      let count = 0;
      while (pos + count < str.length && str[pos + count] === '`') count++;
      if (count === targetTicks) return pos;
      pos += count;
    } else {
      pos++;
    }
  }
  return -1;
}

function hasClosingBackticksInParagraph(
  lines: string[],
  startLineIdx: number,
  startOffsetInContent: number,
  ticks: number,
  bqDepth: number,
): boolean {
  for (let k = startLineIdx; k < lines.length; k++) {
    const parsed = parseBlockquoteLine(lines[k]);
    if (k > startLineIdx) {
      if (parsed.bqDepth < bqDepth) return false;
      const trimmed = parsed.content.trim();
      if (
        trimmed === '' ||
        /^\s{0,3}(`{3,}|~{3,})/.test(parsed.content) ||
        /^\s{0,3}#{1,6}(?:\s|$)/.test(parsed.content) ||
        /^\s{0,3}(?:[-*_]\s*){3,}$/.test(parsed.content)
      ) {
        return false;
      }
    }
    const offset = k === startLineIdx ? startOffsetInContent : 0;
    if (findExactBacktickRun(parsed.content, offset, ticks) !== -1) {
      return true;
    }
  }
  return false;
}

function transformInlineLatexSegment(
  seg: string,
  bqPrefix: string,
  blankLine: string,
): string {
  // Inline \( ... \) -> $...$ (trimmed inside so remark-math always parses cleanly)
  let out = seg.replace(/(?<!\\)\\\((.+?)(?<!\\)\\\)/g, (_m, inner: string) => {
    const trimmed = inner.trim();
    return trimmed ? `$${trimmed}$` : _m;
  });
  // Single-line \[ ... \] -> blockquote-safe display math block
  out = out.replace(/(?<!\\)\\\[(.+?)(?<!\\)\\\]/g, (_m, inner: string) => {
    const trimmed = inner.trim();
    if (!trimmed) return _m;
    return `\n${blankLine}\n${bqPrefix}$$\n${bqPrefix}${trimmed}\n${bqPrefix}$$\n${blankLine}\n${bqPrefix}`;
  });
  return out;
}

function pushDisplayMathBlock(
  out: string[],
  mathLines: string[],
  bqPrefix: string,
  blankLine: string,
  nextLine: string | undefined,
): void {
  if (out.length > 0 && !isEffectiveBlankLine(out[out.length - 1])) {
    out.push(blankLine);
  }
  out.push(`${bqPrefix}$$`);
  for (const ml of mathLines) {
    out.push(ml.trim() === '' ? blankLine : `${bqPrefix}${ml}`);
  }
  out.push(`${bqPrefix}$$`);
  if (nextLine !== undefined && !isEffectiveBlankLine(nextLine)) {
    const nextBq = parseBlockquoteLine(nextLine);
    if (nextBq.bqDepth > 0 || bqPrefix === '') {
      out.push(nextBq.bqDepth > 0 && bqPrefix !== '' ? blankLine : '');
    }
  }
}

export function normalizeLatexMathDelimiters(markdown: string): string {
  const lines = markdown.split(/\r?\n/);
  const out: string[] = [];

  // Preserve leading YAML frontmatter untouched
  let startIdx = 0;
  if (lines.length > 0 && /^---\s*$/.test(lines[0])) {
    let closeYaml = -1;
    for (let j = 1; j < lines.length; j++) {
      if (/^(?:---|\.\.\.)\s*$/.test(lines[j])) {
        closeYaml = j;
        break;
      }
    }
    if (closeYaml !== -1) {
      for (let j = 0; j <= closeYaml; j++) {
        out.push(lines[j]);
      }
      startIdx = closeYaml + 1;
    }
  }

  let inFence = false;
  let fenceChar = '';
  let fenceLen = 0;
  let fenceBqDepth = 0;

  let inIndentedCode = false;
  let inListContext = false;
  let prevTopLevelBlank = true;

  let inDollarBlock = false;
  let dollarBqPrefix = '';
  let dollarBqDepth = 0;

  let inBracketMath = false;
  let bracketLines: string[] = [];
  let bracketBqPrefix = '';
  let bracketBlankLine = '';
  let bracketBqDepth = 0;
  let bracketRawOpenLine = '';

  let inLatexEnv: string | null = null;
  let latexEnvLines: string[] = [];
  let envBqPrefix = '';
  let envBlankLine = '';
  let envBqDepth = 0;
  let envRawLines: string[] = [];

  let openCodeSpan: { ticks: number; bqDepth: number } | null = null;

  for (let i = startIdx; i < lines.length; i++) {
    const line = lines[i];
    const { bqPrefix, blankLine, bqDepth, content } = parseBlockquoteLine(line);
    const contentBlank = content.trim() === '';

    // Reset fenced block inside blockquote if blockquote ended lazily
    if (inFence && fenceBqDepth > 0 && bqDepth < fenceBqDepth) {
      inFence = false;
    }

    // Track fenced code blocks (``` or ~~~) and leave them completely untouched
    if (!inBracketMath && !inLatexEnv && !inDollarBlock && !openCodeSpan && !inIndentedCode) {
      const fenceRe = inListContext ? /^\s{0,7}(`{3,}|~{3,})/ : /^\s{0,3}(`{3,}|~{3,})/;
      const fenceMatch = content.match(fenceRe);
      if (fenceMatch) {
        const marker = fenceMatch[1];
        if (!inFence) {
          inFence = true;
          fenceChar = marker[0];
          fenceLen = marker.length;
          fenceBqDepth = bqDepth;
          out.push(line);
          prevTopLevelBlank = false;
          continue;
        }
      }
    }

    if (inFence) {
      const fenceCloseMatch = content.match(/^\s*(`{3,}|~{3,})(.*)$/);
      if (
        fenceCloseMatch &&
        fenceCloseMatch[1][0] === fenceChar &&
        fenceCloseMatch[1].length >= fenceLen &&
        /^\s*$/.test(fenceCloseMatch[2])
      ) {
        inFence = false;
      }
      out.push(line);
      prevTopLevelBlank = false;
      continue;
    }

    // Track 4-space / tab indented code blocks at top-level (preceded by blank line, outside lists/quotes)
    if (!inBracketMath && !inLatexEnv && !inDollarBlock && !openCodeSpan) {
      if (inIndentedCode) {
        if (bqDepth === 0 && (/^\s*$/.test(line) || /^(?: {4}|\t| {1,3}\t)/.test(line))) {
          out.push(line);
          continue;
        }
        inIndentedCode = false;
      } else if (
        bqDepth === 0 &&
        !inListContext &&
        prevTopLevelBlank &&
        !contentBlank &&
        /^(?: {4}|\t| {1,3}\t)/.test(line)
      ) {
        inIndentedCode = true;
        out.push(line);
        continue;
      }
    }

    // Update top-level list & blank-line tracking
    if (bqDepth === 0) {
      if (contentBlank) {
        prevTopLevelBlank = true;
      } else {
        if (/^\s{0,3}(?:[-+*]|\d{1,9}[.)])\s+/.test(line)) {
          inListContext = true;
        } else if (!/^(?: {2,}|\t)/.test(line)) {
          inListContext = false;
        }
        prevTopLevelBlank = false;
      }
    } else {
      inListContext = false;
      prevTopLevelBlank = false;
    }

    // Paragraph break resets any multi-line backtick inline code span
    if (openCodeSpan && (contentBlank || bqDepth < openCodeSpan.bqDepth)) {
      openCodeSpan = null;
    }

    // Active multi-line backtick inline code span continuation
    if (openCodeSpan) {
      const closePos = findExactBacktickRun(content, 0, openCodeSpan.ticks);
      if (closePos === -1) {
        // Entire line is inside the multi-line inline code span
        out.push(line);
        continue;
      }
      const codePrefix = content.slice(0, closePos + openCodeSpan.ticks);
      const afterCode = content.slice(closePos + openCodeSpan.ticks);
      const afterRes = processLineInlineCodeAndMath(
        afterCode,
        lines,
        i,
        bqPrefix,
        blankLine,
        bqDepth,
      );
      openCodeSpan = afterRes.openSpan;
      emitExpandedInlineLines(out, `${bqPrefix}${codePrefix}${afterRes.text}`, lines[i + 1]);
      continue;
    }

    // Active $$ ... $$ display math block
    if (inDollarBlock) {
      if (dollarBqDepth > 0 && bqDepth < dollarBqDepth) {
        inDollarBlock = false;
      } else {
        const closeDollarMatch = content.match(/^(.*?)\$\$\s*$/);
        if (closeDollarMatch && !/\$\$/.test(closeDollarMatch[1])) {
          const beforeClose = closeDollarMatch[1].trimEnd();
          if (beforeClose.trim()) {
            out.push(`${dollarBqPrefix}${beforeClose.trimStart()}`);
          }
          out.push(`${dollarBqPrefix}$$`);
          inDollarBlock = false;
          continue;
        }
        out.push(line);
        continue;
      }
    }

    // Active multi-line \[ ... \] display math block
    if (inBracketMath) {
      if (bracketBqDepth > 0 && bqDepth < bracketBqDepth) {
        // Blockquote ended without closing \]; restore raw lines safely
        out.push(bracketRawOpenLine, ...bracketLines.map((bl) => `${bracketBqPrefix}${bl}`));
        bracketLines = [];
        inBracketMath = false;
      } else {
        const closeMatch = content.match(/^(.*)(?<!\\)\\\]\s*$/);
        if (closeMatch) {
          if (closeMatch[1].trim()) bracketLines.push(closeMatch[1]);
          pushDisplayMathBlock(out, bracketLines, bracketBqPrefix, bracketBlankLine, lines[i + 1]);
          bracketLines = [];
          inBracketMath = false;
        } else {
          bracketLines.push(content);
        }
        continue;
      }
    }

    // Active multi-line \begin{equation|align|...}...\end{...} block
    if (inLatexEnv) {
      if (envBqDepth > 0 && bqDepth < envBqDepth) {
        out.push(...envRawLines);
        latexEnvLines = [];
        envRawLines = [];
        inLatexEnv = null;
      } else {
        latexEnvLines.push(content);
        envRawLines.push(line);
        const endRe = new RegExp(`\\\\end\\{${inLatexEnv.replace('*', '\\*')}\\}\\s*$`);
        if (endRe.test(content)) {
          pushDisplayMathBlock(out, latexEnvLines, envBqPrefix, envBlankLine, lines[i + 1]);
          latexEnvLines = [];
          envRawLines = [];
          inLatexEnv = null;
        }
        continue;
      }
    }

    // Detect $$ ... $$ (both single-line `$$ x = 1 $$` and multi-line `$$ \begin{aligned}` ... `$$`)
    const dollarOpenMatch = content.match(/^\s*\$\$(?!\$)(.*)$/);
    if (dollarOpenMatch) {
      const rest = dollarOpenMatch[1];
      if (rest.trim() === '') {
        inDollarBlock = true;
        dollarBqPrefix = bqPrefix;
        dollarBqDepth = bqDepth;
        out.push(`${bqPrefix}$$`);
        continue;
      }
      const sameLineDollarClose = rest.match(/^(.*?)\$\$\s*$/);
      if (sameLineDollarClose && !/\$\$/.test(sameLineDollarClose[1])) {
        const expr = sameLineDollarClose[1].trim();
        if (expr) {
          pushDisplayMathBlock(out, [expr], bqPrefix, blankLine, lines[i + 1]);
        } else {
          out.push(line);
        }
        continue;
      }
      if (!/\$\$/.test(rest)) {
        // Multi-line $$ with content on opening line (e.g. `$$ \begin{aligned}`)
        if (out.length > 0 && !isEffectiveBlankLine(out[out.length - 1])) {
          out.push(blankLine);
        }
        inDollarBlock = true;
        dollarBqPrefix = bqPrefix;
        dollarBqDepth = bqDepth;
        out.push(`${bqPrefix}$$`, `${bqPrefix}${rest.trim()}`);
        continue;
      }
    }

    // Detect opening \[ on its own line (or with expression on same line)
    const openBracket = content.match(/^\s*\\\[(.*)$/);
    if (openBracket) {
      const rest = openBracket[1];
      const sameLineClose = rest.match(/^(.*?)(?<!\\)\\\]\s*$/);
      if (sameLineClose && !/\\\[/.test(sameLineClose[1])) {
        const expr = sameLineClose[1].trim();
        if (expr) {
          pushDisplayMathBlock(out, [expr], bqPrefix, blankLine, lines[i + 1]);
        } else {
          out.push(line);
        }
      } else if (!/\\\]/.test(rest)) {
        inBracketMath = true;
        bracketBqPrefix = bqPrefix;
        bracketBlankLine = blankLine;
        bracketBqDepth = bqDepth;
        bracketRawOpenLine = line;
        bracketLines = rest.trim() ? [rest] : [];
      } else {
        // Multiple \[...\] inline on the same line
        const inlineRes = processLineInlineCodeAndMath(
          content,
          lines,
          i,
          bqPrefix,
          blankLine,
          bqDepth,
        );
        openCodeSpan = inlineRes.openSpan;
        emitExpandedInlineLines(out, `${bqPrefix}${inlineRes.text}`, lines[i + 1]);
      }
      continue;
    }

    // Detect standalone \begin{equation|align|gather|aligned|gathered|multline|flalign|eqnarray} block
    const envMatch = content.match(
      /^\s*\\begin\{(equation\*?|align\*?|aligned|gather\*?|gathered|multline\*?|flalign\*?|eqnarray\*?)\}/,
    );
    if (envMatch) {
      const envName = envMatch[1];
      const endRe = new RegExp(`\\\\end\\{${envName.replace('*', '\\*')}\\}\\s*$`);
      if (endRe.test(content)) {
        pushDisplayMathBlock(out, [content.trim()], bqPrefix, blankLine, lines[i + 1]);
      } else {
        inLatexEnv = envName;
        envBqPrefix = bqPrefix;
        envBlankLine = blankLine;
        envBqDepth = bqDepth;
        latexEnvLines = [content];
        envRawLines = [line];
      }
      continue;
    }

    // Standard line: process inline \(...\) and \[...\] outside inline code spans
    const lineRes = processLineInlineCodeAndMath(
      content,
      lines,
      i,
      bqPrefix,
      blankLine,
      bqDepth,
    );
    openCodeSpan = lineRes.openSpan;
    emitExpandedInlineLines(
      out,
      bqPrefix ? `${bqPrefix}${lineRes.text}` : lineRes.text,
      lines[i + 1],
    );
  }

  // Unclosed blocks fall back gracefully without dropping content
  if (inBracketMath) {
    out.push(bracketRawOpenLine, ...bracketLines.map((bl) => `${bracketBqPrefix}${bl}`));
  }
  if (inLatexEnv) {
    out.push(...envRawLines);
  }

  return out.join('\n');
}

function processLineInlineCodeAndMath(
  segment: string,
  allLines: string[],
  lineIdx: number,
  bqPrefix: string,
  blankLine: string,
  bqDepth: number,
): { text: string; openSpan: { ticks: number; bqDepth: number } | null } {
  const parts: string[] = [];
  let i = 0;
  let textStart = 0;

  while (i < segment.length) {
    if (segment[i] === '`') {
      let tickCount = 0;
      while (i + tickCount < segment.length && segment[i + tickCount] === '`') tickCount++;
      const closeIdx = findExactBacktickRun(segment, i + tickCount, tickCount);
      if (closeIdx !== -1) {
        if (i > textStart) {
          parts.push(transformInlineLatexSegment(segment.slice(textStart, i), bqPrefix, blankLine));
        }
        parts.push(segment.slice(i, closeIdx + tickCount));
        i = closeIdx + tickCount;
        textStart = i;
        continue;
      }
      // Check if this backtick span closes on a subsequent line within the same paragraph
      if (
        hasClosingBackticksInParagraph(
          allLines,
          lineIdx + 1,
          0,
          tickCount,
          bqDepth,
        )
      ) {
        if (i > textStart) {
          parts.push(transformInlineLatexSegment(segment.slice(textStart, i), bqPrefix, blankLine));
        }
        parts.push(segment.slice(i));
        return { text: parts.join(''), openSpan: { ticks: tickCount, bqDepth } };
      }
      // Stray unclosed backticks — treat as literal text
      i += tickCount;
    } else {
      i++;
    }
  }

  if (textStart < segment.length) {
    parts.push(transformInlineLatexSegment(segment.slice(textStart), bqPrefix, blankLine));
  }

  return { text: parts.join(''), openSpan: null };
}

function emitExpandedInlineLines(
  out: string[],
  expanded: string,
  nextLine: string | undefined,
): void {
  if (!expanded.includes('\n')) {
    out.push(expanded);
    return;
  }
  const subLines = expanded.split('\n');
  // Trim redundant leading/trailing blank lines caused by inline \[...\] at start/end of line
  let start = 0;
  let end = subLines.length - 1;
  while (start <= end && isEffectiveBlankLine(subLines[start])) {
    if (out.length === 0 || isEffectiveBlankLine(out[out.length - 1])) {
      start++;
    } else {
      break;
    }
  }
  while (end >= start && isEffectiveBlankLine(subLines[end])) {
    if (nextLine === undefined || isEffectiveBlankLine(nextLine)) {
      end--;
    } else if (end > start && isEffectiveBlankLine(subLines[end - 1])) {
      end--;
    } else {
      break;
    }
  }
  for (let k = start; k <= end; k++) {
    out.push(subLines[k]);
  }
}

// ============================================================
// Emoji Shortcodes & Context-Aware Smart Typography
// ============================================================

const EMOJI_MAP: Record<string, string> = {
  ':rocket:': '🚀',
  ':check:': '✅',
  ':white_check_mark:': '✅',
  ':x:': '❌',
  ':warning:': '⚠️',
  ':bulb:': '💡',
  ':memo:': '📝',
  ':book:': '📖',
  ':books:': '📚',
  ':fire:': '🔥',
  ':star:': '⭐',
  ':sparkles:': '✨',
  ':zap:': '⚡',
  ':bug:': '🐛',
  ':wrench:': '🔧',
  ':lock:': '🔒',
  ':key:': '🔑',
  ':tada:': '🎉',
  ':thumbsup:': '👍',
  ':+1:': '👍',
  ':thumbsdown:': '👎',
  ':-1:': '👎',
  ':heart:': '❤️',
  ':info:': 'ℹ️',
  ':gear:': '⚙️',
  ':package:': '📦',
  ':chart_with_upwards_trend:': '📈',
  ':calendar:': '📅',
  ':clock:': '🕒',
  ':globe:': '🌐',
};

export function replaceEmojiShortcodes(text: string): string {
  return text.replace(/:[a-z0-9_+-]+:/gi, (match) => EMOJI_MAP[match.toLowerCase()] ?? match);
}

export function applySmartTypography(text: string, prevChar = '', nextChar = ''): string {
  if (!text) return text;
  const out = text
    .replace(/\.\.\./g, '…')
    .replace(/---/g, '—')
    .replace(/--/g, '–')
    .replace(/'(\d{2}s\b)/g, '’$1');

  if (!out.includes('"') && !out.includes("'")) {
    return out;
  }

  const prefix = prevChar ? Array.from(prevChar).pop() ?? '' : '';
  const suffix = nextChar ? Array.from(nextChar)[0] ?? '' : '';
  const pLen = prefix.length;
  const sLen = suffix.length;

  const combined = `${prefix}${out}${suffix}`
    .replace(/'(?=\d{2}s\b)/g, '’')
    .replace(/(^|[\s(\[{–—‘'])"(?=\S)/g, '$1“')
    .replace(/"/g, '”')
    .replace(/(^|[\s(\[{–—“"])'(?=\S)/g, '$1‘')
    .replace(/'/g, '’');

  return combined.slice(pLen, combined.length - sLen);
}

// ============================================================
// Heading Slug Generation (GitHub-style, Unicode-safe, unique per document)
// ============================================================

function uniquifySlug(base: string, used: Set<string>): string {
  const cleanBase = base || 'section';
  let candidate = cleanBase;
  let counter = 1;
  while (used.has(candidate)) {
    candidate = `${cleanBase}-${counter++}`;
  }
  used.add(candidate);
  return candidate;
}

export function slugifyHeading(text: string, used: Set<string>): string {
  const base =
    text
      .toLowerCase()
      .trim()
      .replace(/[^\p{L}\p{M}\p{N}\s_-]/gu, '')
      .replace(/\s+/g, '-')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '') || 'section';

  return uniquifySlug(base, used);
}

function extractPlainTextFromInlines(inlines: IrInline[]): string {
  let out = '';
  for (const node of inlines) {
    switch (node.type) {
      case 'text':
      case 'codespan':
      case 'kbd':
      case 'mathInline':
        out += node.value;
        break;
      case 'br':
        out += '\n';
        break;
      case 'image':
        out += node.alt;
        break;
      case 'strong':
      case 'em':
      case 'del':
      case 'underline':
      case 'mark':
      case 'sub':
      case 'sup':
      case 'link':
        out += extractPlainTextFromInlines(node.children);
        break;
      default:
        break;
    }
  }
  return out;
}

// ============================================================
// Safe HTML Subset Parsing
// ============================================================

const SAFE_INLINE_TAG_RE =
  /^<(\/?)(a|br|sub|sup|u|mark|kbd|img|span|em|i|strong|b|s|del|code)\b([\s\S]*?)(\/?)>$/i;
const ALERT_HEADER_RE =
  /^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\](?:[ \t]+([^\r\n]+))?[ \t]*(?:\r?\n|$)/i;
const ALERT_TITLES: Record<AlertType, string> = {
  NOTE: 'Note',
  TIP: 'Tip',
  IMPORTANT: 'Important',
  WARNING: 'Warning',
  CAUTION: 'Caution',
};

function parseHtmlImgTag(raw: string): IrImageInline | null {
  const srcMatch = raw.match(/\bsrc\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s/>]+))/i);
  const src = srcMatch?.[1] ?? srcMatch?.[2] ?? srcMatch?.[3];
  if (!src) return null;

  const altMatch = raw.match(/\balt\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s/>]+))/i);
  const widthMatch = raw.match(
    /\bwidth\s*=\s*(?:"(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?"|'(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?'|(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?(?=\s|\/|>|$))/i,
  );
  const heightMatch = raw.match(
    /\bheight\s*=\s*(?:"(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?"|'(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?'|(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?(?=\s|\/|>|$))/i,
  );
  const styleMatch = raw.match(/\bstyle\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
  const styleStr = styleMatch?.[1] ?? styleMatch?.[2] ?? '';
  const styleWidthMatch = styleStr.match(/(?:^|;)\s*width\s*:\s*(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?\b/i);
  const styleHeightMatch = styleStr.match(/(?:^|;)\s*height\s*:\s*(\d+(?:\.\d+)?(?:%|in|cm|mm|pt)?)(?:px)?\b/i);
  const titleMatch = raw.match(/\btitle\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s/>]+))/i);

  const w = widthMatch?.[1] ?? widthMatch?.[2] ?? widthMatch?.[3] ?? styleWidthMatch?.[1] ?? null;
  const h = heightMatch?.[1] ?? heightMatch?.[2] ?? heightMatch?.[3] ?? styleHeightMatch?.[1] ?? null;
  const rawTitle = titleMatch ? (titleMatch[1] ?? titleMatch[2] ?? titleMatch[3] ?? null) : null;
  const title = rawTitle != null ? decodeHtmlEntities(rawTitle) : null;
  const rawAlt = altMatch ? (altMatch[1] ?? altMatch[2] ?? altMatch[3] ?? '') : '';

  return {
    type: 'image',
    href: decodeHtmlEntities(src),
    alt: decodeHtmlEntities(rawAlt),
    title,
    width: w ?? null,
    height: h ?? null,
  };
}

function parseHtmlAnchorAttrs(attrs: string): {
  href: string | null;
  title?: string | null;
  id?: string | null;
} {
  const hrefMatch = attrs.match(/\bhref\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s/>]+))/i);
  const titleMatch = attrs.match(/\btitle\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s/>]+))/i);
  const idMatch = attrs.match(/\b(?:id|name)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s/>]+))/i);

  const rawHref = hrefMatch ? (hrefMatch[1] ?? hrefMatch[2] ?? hrefMatch[3] ?? '') : null;
  const rawTitle = titleMatch ? (titleMatch[1] ?? titleMatch[2] ?? titleMatch[3] ?? null) : undefined;
  const rawId = idMatch ? (idMatch[1] ?? idMatch[2] ?? idMatch[3] ?? null) : null;

  return {
    href: rawHref != null ? decodeHtmlEntities(rawHref) : null,
    title: rawTitle != null ? decodeHtmlEntities(rawTitle) : undefined,
    id: rawId != null ? decodeHtmlEntities(rawId) : null,
  };
}

function parseCellAlignment(attrs: string): 'left' | 'center' | 'right' | null {
  const styleAlign = attrs.match(/\btext-align\s*:\s*(left|center|right)\b/i);
  if (styleAlign) {
    return styleAlign[1].toLowerCase() as 'left' | 'center' | 'right';
  }
  const attrAlign = attrs.match(
    /\balign\s*=\s*(?:"(left|center|right)"|'(left|center|right)'|(left|center|right)(?=\s|\/|>|$))/i,
  );
  if (attrAlign) {
    const val = attrAlign[1] ?? attrAlign[2] ?? attrAlign[3];
    return val ? (val.toLowerCase() as 'left' | 'center' | 'right') : null;
  }
  return null;
}

function parseSimpleHtmlTable(html: string, ctx: ParseContext): IrBlock | null {
  const captionMatch = html.match(/<caption\b[^>]*>([\s\S]*?)<\/caption>/i);
  const rawCaption = captionMatch
    ? decodeHtmlEntities(captionMatch[1].replace(/<[^>]+>/g, '')).replace(/\s+/g, ' ').trim()
    : '';
  const caption = rawCaption || undefined;

  // Locate <thead>...</thead> regions so row 0 inside <thead> is treated as header even with <td>
  const theadRanges: Array<[number, number]> = [];
  for (const tm of html.matchAll(/<thead\b[^>]*>[\s\S]*?<\/thead>/gi)) {
    if (tm.index != null) {
      theadRanges.push([tm.index, tm.index + tm[0].length]);
    }
  }

  const rowMatches = [...html.matchAll(/<tr\b([^>]*)>([\s\S]*?)<\/tr>/gi)];
  if (rowMatches.length === 0) return null;

  const parsedRows: Array<{ cells: IrTableCell[]; inThead: boolean; allTh: boolean }> = [];

  for (const rm of rowMatches) {
    const trAttrs = rm[1] ?? '';
    const rowHtml = rm[2] ?? '';
    const rowIdx = rm.index ?? -1;
    const trAlign = parseCellAlignment(trAttrs);

    const cellMatches = [...rowHtml.matchAll(/<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/gi)];
    if (cellMatches.length === 0) continue;

    const inThead = theadRanges.some(([s, e]) => rowIdx >= s && rowIdx < e);
    const allTh = cellMatches.every((m) => m[1].toLowerCase() === 'th');

    const cells: IrTableCell[] = cellMatches.map((m) => {
      const cellAttrs = m[2] ?? '';
      const innerHtml = m[3] ?? '';

      const colSpanMatch = cellAttrs.match(/\bcolspan\s*=\s*(?:"(\d+)"|'(\d+)'|(\d+))/i);
      const rowSpanMatch = cellAttrs.match(/\browspan\s*=\s*(?:"(\d+)"|'(\d+)'|(\d+))/i);
      const colSpanVal = colSpanMatch
        ? parseInt(colSpanMatch[1] ?? colSpanMatch[2] ?? colSpanMatch[3], 10)
        : undefined;
      const rowSpanVal = rowSpanMatch
        ? parseInt(rowSpanMatch[1] ?? rowSpanMatch[2] ?? rowSpanMatch[3], 10)
        : undefined;

      const align = parseCellAlignment(cellAttrs) ?? trAlign;
      const children = parseFragmentInlines(innerHtml, ctx);

      const cell: IrTableCell = {
        children,
        align,
      };
      if (colSpanVal && colSpanVal > 1) cell.colSpan = colSpanVal;
      if (rowSpanVal && rowSpanVal > 1) cell.rowSpan = rowSpanVal;
      return cell;
    });

    parsedRows.push({ cells, inThead, allTh });
  }

  if (parsedRows.length === 0) return null;

  const hasHeader = parsedRows[0].inThead || parsedRows[0].allTh;
  const header: IrTableCell[] = hasHeader ? parsedRows[0].cells : [];
  const rows: IrTableCell[][] = hasHeader
    ? parsedRows.slice(1).map((r) => r.cells)
    : parsedRows.map((r) => r.cells);
  const firstRowCells = hasHeader ? header : rows[0];
  const align = firstRowCells.map((c) => c.align ?? null);
  const colCount = firstRowCells.reduce((sum, c) => sum + (c.colSpan ?? 1), 0);

  let tableNumber: number | undefined;
  if (ctx.options.numberFiguresAndTables) {
    ctx.tableCounter++;
    tableNumber = ctx.tableCounter;
  }

  const wideThreshold =
    typeof ctx.options.landscapeWideTables === 'number'
      ? ctx.options.landscapeWideTables
      : ctx.options.landscapeWideTables === true
        ? 6
        : Infinity;

  return {
    type: 'table',
    align,
    header,
    rows,
    hasHeader,
    caption,
    tableNumber,
    landscape: colCount >= wideThreshold,
  };
}

function parseHtmlDetails(html: string): { summary: string; bodyMd: string } | null {
  const m = html.match(/^<details\b[^>]*>([\s\S]*)<\/details>\s*$/i);
  if (!m) return null;
  const inner = m[1];
  const sumMatch = inner.match(/<summary\b[^>]*>([\s\S]*?)<\/summary>/i);
  const summary = sumMatch
    ? decodeHtmlEntities(sumMatch[1].replace(/<[^>]+>/g, '')).trim() || 'Details'
    : 'Details';
  const bodyMd = (sumMatch ? inner.replace(sumMatch[0], '') : inner).trim();
  return { summary, bodyMd };
}

function parseHtmlDefinitionList(
  html: string,
  ctx: ParseContext,
): Extract<IrBlock, { type: 'definitionList' }> | null {
  const entryMatches = [...html.matchAll(/<(dt|dd)\b[^>]*>([\s\S]*?)<\/\1>/gi)];
  if (entryMatches.length === 0) return null;

  const items: Array<{ term: IrInline[]; definitions: IrInline[][] }> = [];
  let current: { term: IrInline[]; definitions: IrInline[][] } | null = null;

  for (const m of entryMatches) {
    const tag = m[1].toLowerCase();
    const content = m[2];
    if (tag === 'dt') {
      current = { term: parseFragmentInlines(content, ctx), definitions: [] };
      items.push(current);
    } else if (tag === 'dd') {
      if (!current) {
        current = { term: [], definitions: [] };
        items.push(current);
      }
      current.definitions.push(parseFragmentInlines(content, ctx));
    }
  }

  return items.length > 0 ? { type: 'definitionList', items } : null;
}

// ============================================================
// Remark mdast → PaperMD IR Transformation
// ============================================================

interface MdastPoint {
  line?: number;
  column?: number;
  offset?: number;
}

interface MdastNode {
  type: string;
  value?: string;
  depth?: number;
  lang?: string | null;
  meta?: string | null;
  ordered?: boolean;
  start?: number | null;
  checked?: boolean | null;
  url?: string;
  title?: string | null;
  alt?: string | null;
  identifier?: string;
  label?: string;
  align?: Array<'left' | 'center' | 'right' | null>;
  children?: MdastNode[];
  position?: {
    start?: MdastPoint;
    end?: MdastPoint;
  };
}

interface RemarkFragmentProcessor {
  parse: (file: string) => unknown;
}

interface ParseContext {
  options: MarkdownDocxOptions;
  gfmEnabled: boolean;
  htmlMode: HtmlHandlingMode;
  source: string;
  fragmentProcessor: RemarkFragmentProcessor;
  warnings: PaperMdWarning[];
  bookmarks: Map<string, IrHeadingBookmark>;
  usedSlugs: Set<string>;
  definitions: Map<string, { url: string; title?: string | null }>;
  imageSources: ImageTokenLike[];
  diagrams: IrDiagramSource[];
  footnoteOrder: Map<string, number>;
  footnoteDefs: Map<string, IrFootnoteDef>;
  nextFootnoteId: number;
  figureCounter: number;
  tableCounter: number;
  diagramCounter: number;
}

function collectDefinitions(
  nodes: MdastNode[] | undefined,
  defs: Map<string, { url: string; title?: string | null }>,
): void {
  if (!nodes) return;
  for (const node of nodes) {
    if (node.type === 'definition' && node.identifier && node.url) {
      defs.set(node.identifier.toLowerCase(), {
        url: node.url,
        title: node.title ?? null,
      });
    }
    if (node.children?.length) {
      collectDefinitions(node.children, defs);
    }
  }
}

function getFootnoteId(ctx: ParseContext, label: string): number {
  const key = label.toLowerCase();
  const existing = ctx.footnoteOrder.get(key);
  if (existing != null) return existing;
  const id = ctx.nextFootnoteId++;
  ctx.footnoteOrder.set(key, id);
  return id;
}

function parseFragmentBlocks(markdownFragment: string, ctx: ParseContext): IrBlock[] {
  const trimmed = markdownFragment.trim();
  if (!trimmed) return [];
  const normalized = ctx.options.pedantic
    ? markdownFragment
    : normalizeLatexMathDelimiters(markdownFragment);
  const prevSource = ctx.source;
  ctx.source = normalized;
  try {
    const tree = ctx.fragmentProcessor.parse(normalized) as MdastNode;
    const children = tree.children ?? [];
    collectDefinitions(children, ctx.definitions);
    return convertBlocks(children, ctx);
  } finally {
    ctx.source = prevSource;
  }
}

function flattenBlockToInlines(block: IrBlock): IrInline[] {
  switch (block.type) {
    case 'paragraph':
    case 'heading':
      return block.children;
    case 'code':
      return [{ type: 'codespan', value: block.value }];
    case 'mathBlock':
      return [{ type: 'mathInline', value: block.value }];
    case 'figure':
      return [block.image];
    case 'blockquote':
    case 'alert':
    case 'details': {
      const out: IrInline[] = [];
      block.children.forEach((ch, idx) => {
        if (idx > 0) out.push({ type: 'br' });
        out.push(...flattenBlockToInlines(ch));
      });
      return out;
    }
    case 'list': {
      const out: IrInline[] = [];
      block.items.forEach((item, idx) => {
        if (idx > 0) out.push({ type: 'br' });
        const prefix = block.ordered ? `${block.start + idx}. ` : '• ';
        out.push({ type: 'text', value: prefix });
        item.children.forEach((ch, cIdx) => {
          if (cIdx > 0) out.push({ type: 'br' });
          out.push(...flattenBlockToInlines(ch));
        });
      });
      return out;
    }
    default:
      return [];
  }
}

function parseFragmentInlines(htmlOrMdFragment: string, ctx: ParseContext): IrInline[] {
  if (!htmlOrMdFragment || !htmlOrMdFragment.trim()) return [];

  // Normalize block-level <p>/<div>/<br> wrappers inside HTML cells/definitions into inline <br>
  // and trim line indentation so HTML indentation never triggers 4-space CommonMark code blocks.
  const normalized = htmlOrMdFragment
    .replace(/<\/(?:p|div)\s*>\s*<(?:p|div)\b[^>]*>/gi, '<br>')
    .replace(/<\/?(?:p|div)\b[^>]*>/gi, '')
    .replace(/<br\b[^>]*\/?>/gi, '<br>')
    .split(/\r?\n/)
    .map((line) => line.trim())
    .join('\n')
    .trim();

  if (!normalized) return [];

  const subBlocks = parseFragmentBlocks(normalized, ctx);
  if (subBlocks.length === 0) return [];

  const inlines: IrInline[] = [];
  for (const block of subBlocks) {
    const part = flattenBlockToInlines(block);
    if (part.length > 0) {
      if (inlines.length > 0) inlines.push({ type: 'br' });
      inlines.push(...part);
    }
  }
  return inlines;
}

// ============================================================
// Extended Inline Syntax (==mark==, ^sup^, ~sub~, [^fn]) & Context-Aware Typography
// ============================================================

const PUA_EQ = '\uE010';
const PUA_TILDE = '\uE011';
const PUA_CARET = '\uE012';
const PUA_LBRACK = '\uE013';

function restoreEscapedPua(text: string): string {
  if (
    !text.includes(PUA_EQ) &&
    !text.includes(PUA_TILDE) &&
    !text.includes(PUA_CARET) &&
    !text.includes(PUA_LBRACK)
  ) {
    return text;
  }
  return text
    .replace(/\uE010/g, '=')
    .replace(/\uE011/g, '~')
    .replace(/\uE012/g, '^')
    .replace(/\uE013/g, '[');
}

function extractProtectedTextValue(node: MdastNode, ctx: ParseContext): string {
  const val = node.value ?? '';
  const startOff = node.position?.start?.offset;
  const endOff = node.position?.end?.offset;
  if (startOff == null || endOff == null || endOff <= startOff || endOff > ctx.source.length) {
    return val;
  }
  const rawSlice = ctx.source.slice(startOff, endOff);
  if (!/\\[=~^\[]/.test(rawSlice) || /&(?:#\d+|#x[0-9a-f]+|[a-z0-9]+);/i.test(rawSlice)) {
    return val;
  }
  // Protect backslash-escaped extended syntax delimiters before CommonMark unescaping
  return rawSlice
    .replace(/\\\\/g, '\uE014')
    .replace(/\\=/g, PUA_EQ)
    .replace(/\\~/g, PUA_TILDE)
    .replace(/\\\^/g, PUA_CARET)
    .replace(/\\\[/g, PUA_LBRACK)
    .replace(/\\([!"#$%&'()*+,\-./:;<=>?@[\\\]^_`{|}~])/g, '$1')
    .replace(/\uE014/g, '\\');
}

function tokenizeExtendedText(
  text: string,
  ctx: ParseContext,
  allowFootnoteRef: boolean,
): IrInline[] {
  if (!text) return [];
  if (ctx.options.pedantic) {
    return [{ type: 'text', value: restoreEscapedPua(text) }];
  }

  // Fast path if none of the extended inline characters are present
  if (!text.includes('==') && !text.includes('^') && !text.includes('~')) {
    return [{ type: 'text', value: restoreEscapedPua(text) }];
  }

  // Build combined non-overlapping matcher in priority order:
  // 1) Bare URL protection (`https?://\S+`) so `~` or `^` in URLs are never turned into sub/sup
  // 2) Undefined / fragment GFM footnote reference `[^label]` (not followed by `:`, `(`, `[`)
  // 3) Highlight `==...==` (non-whitespace after opening `==` and before closing `==`, not `===`)
  // 4) Superscript `^...^` (no unescaped spaces inside)
  // 5) Subscript `~...~` (single `~`, not `~~`, no unescaped spaces inside)
  const tokenRe =
    /(https?:\/\/[^\s<>]+)|(\[\^([^\s\[\]\^]+)\](?!\s*[:(\[]))|((?<!=)==(?=\S)(.+?(?<=\S))==(?!=))|((?<!\^|\[\s*)\^((?:\\ |[^\s^])+)\^(?!\^))|((?<!~)~((?:\\ |[^\s~])+?)~(?!~))/g;

  const out: IrInline[] = [];
  let lastIdx = 0;
  let match: RegExpExecArray | null;

  const pushText = (seg: string): void => {
    if (!seg) return;
    const clean = restoreEscapedPua(seg);
    if (out.length > 0 && out[out.length - 1].type === 'text') {
      (out[out.length - 1] as { type: 'text'; value: string }).value += clean;
    } else {
      out.push({ type: 'text', value: clean });
    }
  };

  while ((match = tokenRe.exec(text)) !== null) {
    if (match.index > lastIdx) {
      pushText(text.slice(lastIdx, match.index));
    }

    if (match[1]) {
      // Bare URL — preserve verbatim
      pushText(match[1]);
    } else if (match[2]) {
      // Footnote reference candidate `[^label]`
      if (allowFootnoteRef && ctx.gfmEnabled && !ctx.options.ignoreFootnote) {
        const label = restoreEscapedPua(match[3]);
        const id = getFootnoteId(ctx, label);
        out.push({ type: 'footnoteRef', id, label });
      } else {
        pushText(match[2]);
      }
    } else if (match[4]) {
      // ==mark==
      const inner = match[5];
      out.push({
        type: 'mark',
        children: tokenizeExtendedText(inner, ctx, allowFootnoteRef),
      });
    } else if (match[6]) {
      // ^sup^
      const inner = match[7].replace(/\\ /g, ' ');
      out.push({
        type: 'sup',
        children: [{ type: 'text', value: restoreEscapedPua(inner) }],
      });
    } else if (match[8]) {
      // ~sub~
      const inner = match[9].replace(/\\ /g, ' ');
      out.push({
        type: 'sub',
        children: [{ type: 'text', value: restoreEscapedPua(inner) }],
      });
    }

    lastIdx = match.index + match[0].length;
  }

  if (lastIdx < text.length) {
    pushText(text.slice(lastIdx));
  }

  return out;
}

function getFirstPlainChar(node: IrInline): string {
  switch (node.type) {
    case 'text':
    case 'codespan':
    case 'kbd':
    case 'mathInline':
      return node.value ? Array.from(node.value)[0] ?? '' : '';
    case 'br':
      return '\n';
    case 'image':
      return node.alt ? Array.from(node.alt)[0] ?? '' : '\uFFFC';
    case 'footnoteRef':
      return '[';
    case 'strong':
    case 'em':
    case 'del':
    case 'underline':
    case 'mark':
    case 'sub':
    case 'sup':
    case 'link':
      for (const ch of node.children) {
        const c = getFirstPlainChar(ch);
        if (c) return c;
      }
      return '';
    default:
      return '';
  }
}

function getLastPlainChar(node: IrInline): string {
  switch (node.type) {
    case 'text':
    case 'codespan':
    case 'kbd':
    case 'mathInline':
      return node.value ? Array.from(node.value).pop() ?? '' : '';
    case 'br':
      return '\n';
    case 'image':
      return node.alt ? Array.from(node.alt).pop() ?? '' : '\uFFFC';
    case 'footnoteRef':
      return ']';
    case 'strong':
    case 'em':
    case 'del':
    case 'underline':
    case 'mark':
    case 'sub':
    case 'sup':
    case 'link':
      for (let i = node.children.length - 1; i >= 0; i--) {
        const c = getLastPlainChar(node.children[i]);
        if (c) return c;
      }
      return '';
    default:
      return '';
  }
}

function pairCrossSiblingMarks(items: IrInline[]): IrInline[] {
  // Pair `==` ... `==` when formatting spans across sibling nodes (e.g. `==**bold** text==`)
  const openRe = /(?<!=)==(?!=)/g;
  const result = [...items];
  let idx = 0;

  while (idx < result.length) {
    const cur = result[idx];
    if (cur.type !== 'text' || !cur.value.includes('==')) {
      idx++;
      continue;
    }

    openRe.lastIndex = 0;
    let openMatch: RegExpExecArray | null = null;
    let m: RegExpExecArray | null;
    while ((m = openRe.exec(cur.value)) !== null) {
      const afterPos = m.index + 2;
      const nextCh =
        afterPos < cur.value.length
          ? cur.value[afterPos]
          : idx + 1 < result.length
            ? getFirstPlainChar(result[idx + 1])
            : '';
      if (nextCh && /\S/.test(nextCh)) {
        openMatch = m;
        break;
      }
    }

    if (!openMatch) {
      idx++;
      continue;
    }

    // Look for closing `==` in a subsequent text node
    let closeNodeIdx = -1;
    let closePosInNode = -1;
    for (let j = idx + 1; j < result.length; j++) {
      const cand = result[j];
      if (cand.type !== 'text' || !cand.value.includes('==')) continue;
      openRe.lastIndex = 0;
      let cm: RegExpExecArray | null;
      while ((cm = openRe.exec(cand.value)) !== null) {
        const prevCh =
          cm.index > 0
            ? cand.value[cm.index - 1]
            : getLastPlainChar(result[j - 1]);
        if (prevCh && /\S/.test(prevCh)) {
          closeNodeIdx = j;
          closePosInNode = cm.index;
          break;
        }
      }
      if (closeNodeIdx !== -1) break;
    }

    if (closeNodeIdx === -1) {
      idx++;
      continue;
    }

    const closeNode = result[closeNodeIdx] as { type: 'text'; value: string };
    const beforeOpen = cur.value.slice(0, openMatch.index);
    const afterOpen = cur.value.slice(openMatch.index + 2);
    const beforeClose = closeNode.value.slice(0, closePosInNode);
    const afterClose = closeNode.value.slice(closePosInNode + 2);

    const markChildren: IrInline[] = [];
    if (afterOpen) markChildren.push({ type: 'text', value: afterOpen });
    markChildren.push(...result.slice(idx + 1, closeNodeIdx));
    if (beforeClose) markChildren.push({ type: 'text', value: beforeClose });

    const replacement: IrInline[] = [];
    if (beforeOpen) replacement.push({ type: 'text', value: beforeOpen });
    replacement.push({ type: 'mark', children: markChildren });
    if (afterClose) replacement.push({ type: 'text', value: afterClose });

    result.splice(idx, closeNodeIdx - idx + 1, ...replacement);
    idx += beforeOpen ? 2 : 1;
  }

  return result;
}

function findNextSiblingChar(nodes: IrInline[], fromIdx: number, fallbackNext: string): string {
  for (let k = fromIdx; k < nodes.length; k++) {
    const ch = getFirstPlainChar(nodes[k]);
    if (ch) return ch;
  }
  return fallbackNext;
}

function applyInlineTypographyAndBreaks(
  nodes: IrInline[],
  ctx: ParseContext,
  outerPrevChar = '',
  outerNextChar = '',
  skipAutolinkUrls?: WeakSet<IrInline>,
): IrInline[] {
  const out: IrInline[] = [];
  let runningPrev = outerPrevChar;

  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];
    const nextChar = findNextSiblingChar(nodes, i + 1, outerNextChar);

    if (node.type === 'text') {
      let val = node.value;
      if (!skipAutolinkUrls?.has(node)) {
        if (ctx.options.emojiShortcodes) {
          val = replaceEmojiShortcodes(val);
        }
        if (ctx.options.smartTypography) {
          val = applySmartTypography(val, runningPrev, nextChar);
        }
      }

      if (ctx.options.breaks && val.includes('\n')) {
        const parts = val.split('\n');
        parts.forEach((part, pIdx) => {
          if (pIdx > 0) out.push({ type: 'br' });
          if (part) out.push({ type: 'text', value: part });
        });
      } else {
        out.push({ type: 'text', value: val });
      }

      if (val) {
        runningPrev = Array.from(val).pop() ?? runningPrev;
      }
      continue;
    }

    if (
      node.type === 'strong' ||
      node.type === 'em' ||
      node.type === 'del' ||
      node.type === 'underline' ||
      node.type === 'mark' ||
      node.type === 'sub' ||
      node.type === 'sup' ||
      node.type === 'link'
    ) {
      const transformedChildren = applyInlineTypographyAndBreaks(
        node.children,
        ctx,
        runningPrev,
        nextChar,
        skipAutolinkUrls,
      );
      const updated = { ...node, children: transformedChildren };
      out.push(updated);
      const lastCh = getLastPlainChar(updated);
      if (lastCh) runningPrev = lastCh;
      continue;
    }

    out.push(node);
    const lastCh = getLastPlainChar(node);
    if (lastCh) runningPrev = lastCh;
  }

  return out;
}

function convertInlinesRaw(
  nodes: MdastNode[] | undefined,
  ctx: ParseContext,
  autolinkTextNodes: WeakSet<IrInline>,
): IrInline[] {
  if (!nodes || nodes.length === 0) return [];
  const result: IrInline[] = [];

  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];

    switch (node.type) {
      case 'text': {
        const protectedVal = extractProtectedTextValue(node, ctx);
        result.push(...tokenizeExtendedText(protectedVal, ctx, true));
        break;
      }

      case 'strong':
        result.push({
          type: 'strong',
          children: convertInlinesRaw(node.children, ctx, autolinkTextNodes),
        });
        break;

      case 'emphasis':
        result.push({
          type: 'em',
          children: convertInlinesRaw(node.children, ctx, autolinkTextNodes),
        });
        break;

      case 'delete':
        result.push({
          type: 'del',
          children: convertInlinesRaw(node.children, ctx, autolinkTextNodes),
        });
        break;

      case 'inlineCode':
        result.push({ type: 'codespan', value: node.value ?? '' });
        break;

      case 'break':
        result.push({ type: 'br' });
        break;

      case 'link': {
        const href = node.url ?? '';
        const isInternal = href.startsWith('#') && href.length > 1;
        const isAutolink =
          node.children?.length === 1 &&
          node.children[0].type === 'text' &&
          (node.children[0].value === href || `mailto:${node.children[0].value ?? ''}` === href);

        let children: IrInline[];
        if (isAutolink) {
          const litText: IrInline = { type: 'text', value: node.children?.[0]?.value ?? href };
          autolinkTextNodes.add(litText);
          children = [litText];
        } else {
          children = convertInlinesRaw(node.children, ctx, autolinkTextNodes);
        }

        result.push({
          type: 'link',
          href,
          title: node.title,
          isInternal,
          children,
        });
        break;
      }

      case 'linkReference': {
        const key = (node.identifier || node.label || '').toLowerCase();
        const def = ctx.definitions.get(key);
        const children = convertInlinesRaw(node.children, ctx, autolinkTextNodes);
        if (def) {
          const isInternal = def.url.startsWith('#') && def.url.length > 1;
          result.push({
            type: 'link',
            href: def.url,
            title: def.title,
            isInternal,
            children,
          });
        } else {
          result.push(...children);
        }
        break;
      }

      case 'image': {
        const href = node.url ?? '';
        const alt = node.alt ?? '';
        const title = node.title ?? null;
        if (!ctx.options.ignoreImage) {
          ctx.imageSources.push({ type: 'image', href, text: alt, title });
        }
        result.push({ type: 'image', href, alt, title });
        break;
      }

      case 'imageReference': {
        const key = (node.identifier || node.label || '').toLowerCase();
        const def = ctx.definitions.get(key);
        const alt = node.alt ?? '';
        if (def) {
          const href = def.url;
          const title = def.title ?? null;
          if (!ctx.options.ignoreImage) {
            ctx.imageSources.push({ type: 'image', href, text: alt, title });
          }
          result.push({ type: 'image', href, alt, title });
        } else if (alt) {
          result.push({ type: 'text', value: alt });
        }
        break;
      }

      case 'inlineMath':
        result.push({ type: 'mathInline', value: node.value ?? '' });
        break;

      case 'footnoteReference': {
        if (ctx.options.ignoreFootnote) break;
        const label = node.label || node.identifier || '1';
        const id = getFootnoteId(ctx, label);
        result.push({ type: 'footnoteRef', id, label });
        break;
      }

      case 'html': {
        const raw = (node.value ?? '').trim();
        if (ctx.htmlMode === 'ignore') break;
        if (ctx.htmlMode === 'literal') {
          result.push({ type: 'htmlInline', value: node.value ?? '' });
          break;
        }
        if (/^<!--[\s\S]*-->$/.test(raw)) {
          break;
        }

        // Safe HTML inline subset
        const m = raw.match(SAFE_INLINE_TAG_RE);
        if (m) {
          const isClosing = m[1] === '/';
          const tag = m[2].toLowerCase();
          const attrs = m[3] ?? '';
          const isSelfClosing = m[4] === '/' || /\/\s*$/.test(attrs);

          if (tag === 'br') {
            if (!isClosing) result.push({ type: 'br' });
            break;
          }
          if (tag === 'img' && !isClosing) {
            const img = parseHtmlImgTag(raw);
            if (img) {
              if (!ctx.options.ignoreImage) {
                ctx.imageSources.push({
                  type: 'image',
                  href: img.href,
                  text: img.alt,
                  title: img.title,
                });
              }
              result.push(img);
            }
            break;
          }

          // Self-closing inline tags (e.g. <span/>, <a id="anchor"/>) produce no warning
          if (!isClosing && isSelfClosing) {
            if (tag === 'a') {
              const { id } = parseHtmlAnchorAttrs(attrs);
              if (id && !ctx.bookmarks.has(id)) {
                ctx.usedSlugs.add(id);
                ctx.bookmarks.set(id, { slug: id, text: id, depth: 6 });
              }
            }
            break;
          }

          // Paired safe inline tags with nesting depth counter
          if (
            !isClosing &&
            [
              'a',
              'sub',
              'sup',
              'u',
              'mark',
              'kbd',
              'span',
              'em',
              'i',
              'strong',
              'b',
              's',
              'del',
              'code',
            ].includes(tag)
          ) {
            const openTagRe = new RegExp(`^<${tag}\\b([\\s\\S]*?)(\\/?)>$`, 'i');
            const closeRe = new RegExp(`^</${tag}\\s*>$`, 'i');
            let depth = 1;
            let closeIdx = -1;
            for (let j = i + 1; j < nodes.length; j++) {
              if (nodes[j].type === 'html') {
                const candidate = (nodes[j].value ?? '').trim();
                if (closeRe.test(candidate)) {
                  depth--;
                  if (depth === 0) {
                    closeIdx = j;
                    break;
                  }
                } else {
                  const om = candidate.match(openTagRe);
                  if (om && om[2] !== '/' && !/\/\s*$/.test(om[1] ?? '')) {
                    depth++;
                  }
                }
              }
            }
            if (closeIdx > i) {
              const inner = convertInlinesRaw(nodes.slice(i + 1, closeIdx), ctx, autolinkTextNodes);
              i = closeIdx;
              if (tag === 'a') {
                const { href, title, id } = parseHtmlAnchorAttrs(attrs);
                if (id && !ctx.bookmarks.has(id)) {
                  ctx.usedSlugs.add(id);
                  ctx.bookmarks.set(id, {
                    slug: id,
                    text: extractPlainTextFromInlines(inner) || id,
                    depth: 6,
                  });
                }
                if (href !== null) {
                  result.push({
                    type: 'link',
                    href,
                    title,
                    isInternal: href.startsWith('#') && href.length > 1,
                    children: inner,
                  });
                } else {
                  result.push(...inner);
                }
              } else if (tag === 'u') result.push({ type: 'underline', children: inner });
              else if (tag === 'mark') result.push({ type: 'mark', children: inner });
              else if (tag === 'sub') result.push({ type: 'sub', children: inner });
              else if (tag === 'sup') result.push({ type: 'sup', children: inner });
              else if (tag === 'em' || tag === 'i') result.push({ type: 'em', children: inner });
              else if (tag === 'strong' || tag === 'b') result.push({ type: 'strong', children: inner });
              else if (tag === 's' || tag === 'del') result.push({ type: 'del', children: inner });
              else if (tag === 'span') result.push(...inner);
              else if (tag === 'code') {
                result.push({ type: 'codespan', value: extractPlainTextFromInlines(inner) });
              } else if (tag === 'kbd') {
                result.push({ type: 'kbd', value: extractPlainTextFromInlines(inner) });
              }
              break;
            }
          }
        }

        // Unsupported HTML tag in safe mode: emit warning & drop (never execute)
        ctx.warnings.push({
          code: 'UNSUPPORTED_HTML',
          message: `Dropped unsupported inline HTML: ${raw.slice(0, 60)}`,
          detail: raw,
        });
        break;
      }

      default: {
        if (node.children?.length) {
          result.push(...convertInlinesRaw(node.children, ctx, autolinkTextNodes));
        } else if (typeof node.value === 'string') {
          result.push({ type: 'text', value: node.value });
        }
        break;
      }
    }
  }

  return ctx.options.pedantic ? result : pairCrossSiblingMarks(result);
}

function convertInlines(nodes: MdastNode[] | undefined, ctx: ParseContext): IrInline[] {
  const autolinkTextNodes = new WeakSet<IrInline>();
  const rawInlines = convertInlinesRaw(nodes, ctx, autolinkTextNodes);
  if (rawInlines.length === 0) return [];
  if (!ctx.options.emojiShortcodes && !ctx.options.smartTypography && !ctx.options.breaks) {
    return rawInlines;
  }
  return applyInlineTypographyAndBreaks(rawInlines, ctx, '', '', autolinkTextNodes);
}

// ============================================================
// Rich Definition Lists, GitHub Alerts & Pandoc Table Captions
// ============================================================

function trimMdastLineNodes(lineNodes: MdastNode[]): MdastNode[] {
  if (lineNodes.length === 0) return [];
  const cloned = lineNodes.slice();
  if (cloned[0].type === 'text' && typeof cloned[0].value === 'string') {
    const trimmedStart = cloned[0].value.replace(/^[ \t]+/, '');
    if (trimmedStart.length === 0) {
      cloned.shift();
    } else if (trimmedStart !== cloned[0].value) {
      cloned[0] = { type: 'text', value: trimmedStart };
    }
  }
  if (cloned.length > 0) {
    const lastIdx = cloned.length - 1;
    if (cloned[lastIdx].type === 'text' && typeof cloned[lastIdx].value === 'string') {
      const trimmedEnd = cloned[lastIdx].value.replace(/[ \t]+$/, '');
      if (trimmedEnd.length === 0) {
        cloned.pop();
      } else if (trimmedEnd !== cloned[lastIdx].value) {
        cloned[lastIdx] = { type: 'text', value: trimmedEnd };
      }
    }
  }
  return cloned;
}

function isMdastLineEmpty(lineNodes: MdastNode[]): boolean {
  return lineNodes.every(
    (n) => n.type === 'text' && (n.value ?? '').trim().length === 0,
  );
}

function tryConvertDefinitionList(node: MdastNode, ctx: ParseContext): IrBlock | null {
  if (ctx.options.pedantic || node.type !== 'paragraph' || !node.children?.length) return null;

  // Quick check: at least one text node must contain `\n:` (or start a line after break with `: `)
  const hasColonLine = node.children.some(
    (ch, idx) =>
      ch.type === 'text' &&
      (/(?:^|\n)[ \t]*:[ \t]+/.test(ch.value ?? '') &&
        (idx > 0 || /\n[ \t]*:[ \t]+/.test(ch.value ?? ''))),
  );
  if (!hasColonLine) return null;

  // Split paragraph's inline AST nodes into lines on `\n` (and `break` nodes)
  const lines: MdastNode[][] = [[]];
  for (const child of node.children) {
    if (child.type === 'text' && typeof child.value === 'string' && child.value.includes('\n')) {
      const parts = child.value.split(/\r?\n/);
      for (let p = 0; p < parts.length; p++) {
        if (p > 0) lines.push([]);
        if (parts[p].length > 0) {
          lines[lines.length - 1].push({ type: 'text', value: parts[p] });
        }
      }
    } else if (child.type === 'break') {
      lines.push([]);
    } else {
      lines[lines.length - 1].push(child);
    }
  }

  if (lines.length < 2) return null;

  const rawItems: Array<{ termNodes: MdastNode[]; defNodesList: MdastNode[][] }> = [];
  let current: { termNodes: MdastNode[]; defNodesList: MdastNode[][] } | null = null;

  for (const lineNodes of lines) {
    if (isMdastLineEmpty(lineNodes)) continue;

    const firstNode = lineNodes[0];
    const defMatch =
      firstNode.type === 'text' ? (firstNode.value ?? '').match(/^[ \t]*:[ \t]+(.*)$/) : null;

    if (defMatch) {
      if (!current) return null;
      const restFirst = defMatch[1];
      const strippedLine: MdastNode[] =
        restFirst.length > 0
          ? [{ type: 'text', value: restFirst }, ...lineNodes.slice(1)]
          : lineNodes.slice(1);
      const trimmedDef = trimMdastLineNodes(strippedLine);
      if (trimmedDef.length === 0) return null;
      current.defNodesList.push(trimmedDef);
    } else {
      const trimmedTerm = trimMdastLineNodes(lineNodes);
      if (trimmedTerm.length === 0) continue;
      current = { termNodes: trimmedTerm, defNodesList: [] };
      rawItems.push(current);
    }
  }

  if (rawItems.length === 0 || rawItems.some((it) => it.defNodesList.length === 0)) {
    return null;
  }

  const items = rawItems.map((it) => ({
    term: convertInlines(it.termNodes, ctx),
    definitions: it.defNodesList.map((defNodes) => convertInlines(defNodes, ctx)),
  }));

  return { type: 'definitionList', items };
}

function extractMdastPlainText(nodes: MdastNode[]): string {
  let out = '';
  for (const n of nodes) {
    if (typeof n.value === 'string') out += n.value;
    else if (n.children?.length) out += extractMdastPlainText(n.children);
  }
  return out;
}

function tryConvertGitHubAlert(node: MdastNode, ctx: ParseContext): IrBlock | null {
  if (ctx.options.pedantic || node.type !== 'blockquote' || !node.children?.length) return null;
  const first = node.children[0];
  if (first.type !== 'paragraph' || !first.children?.length) return null;
  const firstInline = first.children[0];
  if (firstInline.type !== 'text' || !firstInline.value) return null;

  if (firstInline.value.includes('\n') || first.children.length === 1) {
    const match = firstInline.value.match(ALERT_HEADER_RE);
    if (!match) return null;

    const alertType = match[1].toUpperCase() as AlertType;
    const customTitle = match[2]?.trim();
    const title = customTitle || ALERT_TITLES[alertType];
    const remainingFirstText = firstInline.value.slice(match[0].length);

    const clonedChildren: MdastNode[] = [];
    const restFirstInlines: MdastNode[] = [];
    if (remainingFirstText.trim()) {
      restFirstInlines.push({ type: 'text', value: remainingFirstText.replace(/^\r?\n+/, '') });
    }
    restFirstInlines.push(...first.children.slice(1));
    if (restFirstInlines.length > 0) {
      clonedChildren.push({ ...first, children: restFirstInlines });
    }
    clonedChildren.push(...node.children.slice(1));

    return {
      type: 'alert',
      alertType,
      title,
      children: convertBlocks(clonedChildren, ctx),
    };
  }

  // Handle custom alert title containing inline formatting (e.g. `> [!TIP] Use \`pnpm\`\n> Body`)
  const prefixMatch = firstInline.value.match(
    /^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\](?:[ \t]+([^\r\n]*))?$/i,
  );
  if (!prefixMatch) return null;

  const alertType = prefixMatch[1].toUpperCase() as AlertType;
  const titleParts: string[] = [];
  if (prefixMatch[2]) titleParts.push(prefixMatch[2]);

  const restFirstInlines: MdastNode[] = [];
  let foundNewline = false;

  for (let k = 1; k < first.children.length; k++) {
    const ch = first.children[k];
    if (foundNewline) {
      restFirstInlines.push(ch);
      continue;
    }
    if (ch.type === 'break') {
      foundNewline = true;
      continue;
    }
    if (ch.type === 'text' && typeof ch.value === 'string' && ch.value.includes('\n')) {
      const nlIdx = ch.value.indexOf('\n');
      titleParts.push(ch.value.slice(0, nlIdx).replace(/\r$/, ''));
      const afterNl = ch.value.slice(nlIdx + 1).replace(/^\r?\n+/, '');
      if (afterNl.trim()) {
        restFirstInlines.push({ type: 'text', value: afterNl });
      }
      foundNewline = true;
      continue;
    }
    titleParts.push(extractMdastPlainText([ch]));
  }

  const customTitle = titleParts.join('').trim();
  const title = customTitle || ALERT_TITLES[alertType];

  const clonedChildren: MdastNode[] = [];
  if (restFirstInlines.length > 0) {
    clonedChildren.push({ ...first, children: restFirstInlines });
  }
  clonedChildren.push(...node.children.slice(1));

  return {
    type: 'alert',
    alertType,
    title,
    children: convertBlocks(clonedChildren, ctx),
  };
}

function extractHeadingCustomId(
  children: MdastNode[] | undefined,
  pedantic?: boolean,
): { mdastChildren: MdastNode[]; customId: string | null } {
  if (!children || children.length === 0 || pedantic) {
    return { mdastChildren: children ?? [], customId: null };
  }
  const last = children[children.length - 1];
  if (last.type !== 'text' || typeof last.value !== 'string') {
    return { mdastChildren: children, customId: null };
  }
  const m = last.value.match(/^(.*?)[ \t]*\{#([^\s{}]+)\}[ \t]*$/s);
  if (!m) {
    return { mdastChildren: children, customId: null };
  }
  const before = m[1];
  const customId = m[2];
  const cloned = children.slice(0, -1);
  if (before.length > 0) {
    cloned.push({ type: 'text', value: before });
  } else if (cloned.length > 0) {
    const prev = cloned[cloned.length - 1];
    if (prev.type === 'text' && typeof prev.value === 'string') {
      const trimmed = prev.value.replace(/[ \t]+$/, '');
      if (trimmed) {
        cloned[cloned.length - 1] = { type: 'text', value: trimmed };
      } else {
        cloned.pop();
      }
    }
  }
  return { mdastChildren: cloned, customId };
}

function extractPandocTableCaptionFromBlock(block: IrBlock): string | null {
  if (block.type !== 'paragraph') return null;
  if (block.children.some((ch) => ch.type === 'br')) return null;
  const plain = extractPlainTextFromInlines(block.children);
  if (plain.includes('\n')) return null;
  const trimmed = plain.trim();
  const m = trimmed.match(/^(?:Table:[ \t]*|:[ \t]+)(.+)$/i);
  return m && m[1].trim() ? m[1].trim() : null;
}

function extractPandocTableCaptionFromNextNode(
  nextNode: MdastNode | undefined,
  ctx: ParseContext,
): string | null {
  if (!nextNode || nextNode.type !== 'paragraph' || !nextNode.children?.length) return null;
  for (const ch of nextNode.children) {
    if (ch.type === 'break') return null;
    if (ch.type === 'text' && (ch.value ?? '').includes('\n')) return null;
  }
  const first = nextNode.children[0];
  if (first.type !== 'text' || !/^[ \t]*(?:Table:[ \t]*|:[ \t]+)/i.test(first.value ?? '')) {
    return null;
  }
  const inlines = convertInlines(nextNode.children, ctx);
  const plain = extractPlainTextFromInlines(inlines).trim();
  const m = plain.match(/^(?:Table:[ \t]*|:[ \t]+)(.+)$/i);
  return m && m[1].trim() ? m[1].trim() : null;
}

function reconstructRawFromNodes(nodes: MdastNode[], startIdx: number, endIdx: number, ctx: ParseContext): string {
  const startOff = nodes[startIdx].position?.start?.offset;
  const endOff = nodes[endIdx].position?.end?.offset;
  if (startOff != null && endOff != null && endOff > startOff && endOff <= ctx.source.length) {
    return ctx.source.slice(startOff, endOff);
  }
  return nodes
    .slice(startIdx, endIdx + 1)
    .map((n) => n.value ?? extractMdastPlainText(n.children ?? []))
    .join('\n\n');
}

// ============================================================
// Block Conversion
// ============================================================

function convertBlocks(nodes: MdastNode[] | undefined, ctx: ParseContext): IrBlock[] {
  if (!nodes || nodes.length === 0) return [];
  const blocks: IrBlock[] = [];
  let lastRenderedEndLine: number | null = null;

  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];

    // Non-rendering metadata / definition nodes do not emit blocks or affect vertical gap tracking
    if (node.type === 'yaml' || node.type === 'definition') {
      continue;
    }
    if (node.type === 'footnoteDefinition') {
      if (!ctx.options.ignoreFootnote) {
        const label = node.label || node.identifier || '1';
        const id = getFootnoteId(ctx, label);
        const fnBlocks = convertBlocks(node.children, ctx);
        ctx.footnoteDefs.set(label.toLowerCase(), {
          id,
          label,
          blocks: fnBlocks,
        });
      }
      continue;
    }

    // Emit `{ type: 'space' }` blocks when 2+ consecutive blank lines were intentionally placed between blocks
    const startLine = node.position?.start?.line;
    if (blocks.length > 0 && lastRenderedEndLine != null && startLine != null) {
      const gap = startLine - lastRenderedEndLine;
      if (gap >= 3) {
        const spaceCount = Math.min(3, gap - 2);
        for (let s = 0; s < spaceCount; s++) {
          blocks.push({ type: 'space' });
        }
      }
    }

    const prevBlockCount = blocks.length;

    switch (node.type) {
      case 'heading': {
        const depth = Math.min(6, Math.max(1, node.depth ?? 1)) as 1 | 2 | 3 | 4 | 5 | 6;
        const { mdastChildren, customId } = extractHeadingCustomId(
          node.children,
          ctx.options.pedantic,
        );
        const children = convertInlines(mdastChildren, ctx);
        const plain = extractPlainTextFromInlines(children);
        const slug = customId
          ? uniquifySlug(customId, ctx.usedSlugs)
          : slugifyHeading(plain, ctx.usedSlugs);
        ctx.bookmarks.set(slug, { slug, text: plain, depth });
        blocks.push({
          type: 'heading',
          depth,
          slug,
          children,
          dir: isRtlText(plain) ? 'rtl' : undefined,
        });
        break;
      }

      case 'paragraph': {
        // Check for standalone \newpage marker
        if (
          node.children?.length === 1 &&
          node.children[0].type === 'text' &&
          node.children[0].value?.trim() === '\\newpage'
        ) {
          blocks.push({ type: 'pagebreak' });
          break;
        }

        // Check for definition list
        const defList = tryConvertDefinitionList(node, ctx);
        if (defList) {
          blocks.push(defList);
          break;
        }

        const inlines = convertInlines(node.children, ctx);

        // If standalone image + figure numbering enabled and alt text is present → Figure block
        if (
          ctx.options.numberFiguresAndTables &&
          inlines.length === 1 &&
          inlines[0].type === 'image' &&
          inlines[0].alt.trim().length > 0
        ) {
          ctx.figureCounter++;
          blocks.push({
            type: 'figure',
            image: inlines[0],
            caption: inlines[0].alt.trim(),
            figureNumber: ctx.figureCounter,
          });
          break;
        }

        const plain = extractPlainTextFromInlines(inlines);
        blocks.push({
          type: 'paragraph',
          children: inlines,
          dir: isRtlText(plain) ? 'rtl' : undefined,
        });
        break;
      }

      case 'code': {
        const lang = node.lang?.trim() || undefined;
        const meta = node.meta?.trim() || undefined;
        const diagramsEnabled =
          ctx.options.diagrams === false
            ? false
            : typeof ctx.options.diagrams === 'object'
              ? ctx.options.diagrams.enabled !== false
              : true;

        if (lang && /^(math|latex|tex|katex)$/i.test(lang)) {
          blocks.push({ type: 'mathBlock', value: (node.value ?? '').trim() });
        } else if (
          diagramsEnabled &&
          lang &&
          /^(mermaid|mmd|dot|graphviz|gv|svg|diagram)$/i.test(lang)
        ) {
          const lowerLang = lang.toLowerCase();
          const value = (node.value ?? '').trim();
          let format: DiagramFormat | null =
            lowerLang === 'mermaid' || lowerLang === 'mmd'
              ? 'mermaid'
              : lowerLang === 'svg'
                ? 'svg'
                : lowerLang === 'dot' || lowerLang === 'graphviz' || lowerLang === 'gv'
                  ? 'graphviz'
                  : null;

          // Auto-detect format for generic ```diagram fences
          if (!format && lowerLang === 'diagram') {
            if (/^<svg\b/i.test(value)) {
              format = 'svg';
            } else if (/^\s*(?:strict\s+)?(?:di)?graph\b/i.test(value)) {
              format = 'graphviz';
            } else if (
              /^\s*(?:flowchart|graph|sequenceDiagram|classDiagram|stateDiagram|erDiagram|gantt|pie|xychart-beta|mindmap|timeline|gitGraph|journey|quadrantChart|requirementDiagram|C4Context|C4Container|C4Component|C4Dynamic|C4Deployment|sankey-beta|block-beta|packet-beta|kanban|architecture-beta|radar-beta|treemap-beta)\b/i.test(
                value,
              )
            ) {
              format = 'mermaid';
            }
          }

          if (format) {
            const id = `diagram-${++ctx.diagramCounter}`;
            ctx.diagrams.push({ id, format, value });
            blocks.push({ type: 'diagram', id, format, value });
          } else {
            const lineNumbers = meta
              ? /\b(lineNumbers|showLineNumbers|linenos)\b/i.test(meta)
              : undefined;
            blocks.push({
              type: 'code',
              lang,
              meta,
              value: node.value ?? '',
              lineNumbers,
            });
          }
        } else {
          const lineNumbers = meta
            ? /\b(lineNumbers|showLineNumbers|linenos)\b/i.test(meta)
            : undefined;
          blocks.push({
            type: 'code',
            lang,
            meta,
            value: node.value ?? '',
            lineNumbers,
          });
        }
        break;
      }

      case 'math':
        blocks.push({ type: 'mathBlock', value: (node.value ?? '').trim() });
        break;

      case 'blockquote': {
        const alert = tryConvertGitHubAlert(node, ctx);
        if (alert) {
          blocks.push(alert);
        } else {
          const children = convertBlocks(node.children, ctx);
          blocks.push({ type: 'blockquote', children });
        }
        break;
      }

      case 'list': {
        const items: IrListItem[] = (node.children ?? []).map((li) => ({
          checked: li.checked,
          children: convertBlocks(li.children, ctx),
        }));
        blocks.push({
          type: 'list',
          ordered: !!node.ordered,
          start: node.start ?? 1,
          items,
        });
        break;
      }

      case 'table': {
        const align = node.align ?? [];
        const tableRows = node.children ?? [];
        if (tableRows.length === 0) break;

        let caption: string | undefined;
        if (!ctx.options.pedantic) {
          const prevBlock = blocks.length > 0 ? blocks[blocks.length - 1] : undefined;
          if (prevBlock) {
            const prevCaption = extractPandocTableCaptionFromBlock(prevBlock);
            if (prevCaption) {
              blocks.pop();
              caption = prevCaption;
            }
          }
        }

        const mapRow = (row: MdastNode): IrTableCell[] =>
          (row.children ?? []).map((cell, ci) => ({
            children: convertInlines(cell.children, ctx),
            align: align[ci] ?? null,
          }));

        const header = mapRow(tableRows[0]);
        const rows = tableRows.slice(1).map(mapRow);

        if (!caption && !ctx.options.pedantic) {
          const nextCaption = extractPandocTableCaptionFromNextNode(nodes[i + 1], ctx);
          if (nextCaption) {
            caption = nextCaption;
            i++;
          }
        }

        let tableNumber: number | undefined;
        if (ctx.options.numberFiguresAndTables) {
          ctx.tableCounter++;
          tableNumber = ctx.tableCounter;
        }

        const wideThreshold =
          typeof ctx.options.landscapeWideTables === 'number'
            ? ctx.options.landscapeWideTables
            : ctx.options.landscapeWideTables === true
              ? 6
              : Infinity;

        blocks.push({
          type: 'table',
          align,
          header,
          rows,
          caption,
          tableNumber,
          landscape: header.length >= wideThreshold,
        });
        break;
      }

      case 'thematicBreak':
        blocks.push({ type: 'hr' });
        break;

      case 'html': {
        const raw = (node.value ?? '').trim();

        // Page break comment: <!-- pagebreak -->
        if (/^<!--\s*pagebreak\s*-->$/i.test(raw)) {
          blocks.push({ type: 'pagebreak' });
          break;
        }

        // Landscape section markers: <!-- landscape-start --> ... <!-- landscape-end -->
        if (/^<!--\s*landscape-start\s*-->$/i.test(raw)) {
          let endIdx = -1;
          for (let j = i + 1; j < nodes.length; j++) {
            if (
              nodes[j].type === 'html' &&
              /^<!--\s*landscape-end\s*-->$/i.test((nodes[j].value ?? '').trim())
            ) {
              endIdx = j;
              break;
            }
          }
          if (endIdx > i) {
            const innerBlocks = convertBlocks(nodes.slice(i + 1, endIdx), ctx);
            blocks.push({ type: 'landscapeSection', blocks: innerBlocks });
            i = endIdx;
          }
          break;
        }

        if (/^<!--[\s\S]*-->$/.test(raw)) {
          // Regular HTML comments are ignored cleanly
          break;
        }

        if (ctx.htmlMode === 'ignore') break;
        if (ctx.htmlMode === 'literal') {
          blocks.push({ type: 'htmlBlock', value: node.value ?? '' });
          break;
        }

        // Safe HTML block subset
        if (/^<br\s*\/?>$/i.test(raw)) {
          blocks.push({ type: 'paragraph', children: [{ type: 'br' }] });
          break;
        }

        if (/^<img\b[\s\S]*>$/i.test(raw) && !/<img\b[\s\S]*<img\b/i.test(raw)) {
          const img = parseHtmlImgTag(raw);
          if (img) {
            if (!ctx.options.ignoreImage) {
              ctx.imageSources.push({
                type: 'image',
                href: img.href,
                text: img.alt,
                title: img.title,
              });
            }
            if (ctx.options.numberFiguresAndTables && img.alt.trim().length > 0) {
              blocks.push({
                type: 'figure',
                image: img,
                caption: img.alt.trim(),
                figureNumber: ++ctx.figureCounter,
              });
            } else {
              blocks.push({ type: 'paragraph', children: [img] });
            }
            break;
          }
        }

        if (/<details\b/i.test(raw)) {
          const det = parseHtmlDetails(raw);
          if (det) {
            const childBlocks = parseFragmentBlocks(det.bodyMd, ctx);
            blocks.push({
              type: 'details',
              summary: det.summary,
              children: childBlocks,
            });
            break;
          }
          // CommonMark splits <details> across multiple sibling AST nodes when blank lines are present
          let depth = (raw.match(/<details\b/gi) ?? []).length - (raw.match(/<\/details\s*>/gi) ?? []).length;
          if (depth < 1) depth = 1;
          let closeIdx = -1;
          for (let j = i + 1; j < nodes.length; j++) {
            if (nodes[j].type === 'html') {
              const v = nodes[j].value ?? '';
              depth += (v.match(/<details\b/gi) ?? []).length;
              depth -= (v.match(/<\/details\s*>/gi) ?? []).length;
              if (depth <= 0) {
                closeIdx = j;
                break;
              }
            }
          }
          if (closeIdx > i) {
            const sumMatch = raw.match(/<summary\b[^>]*>([\s\S]*?)<\/summary>/i);
            const summary = sumMatch
              ? decodeHtmlEntities(sumMatch[1].replace(/<[^>]+>/g, '')).trim() || 'Details'
              : 'Details';
            const leadingBody = (
              sumMatch
                ? raw.slice(raw.indexOf(sumMatch[0]) + sumMatch[0].length)
                : raw.replace(/^<details\b[^>]*>/i, '')
            ).trim();
            const children: IrBlock[] = [];
            if (leadingBody) {
              children.push(...parseFragmentBlocks(leadingBody, ctx));
            }
            children.push(...convertBlocks(nodes.slice(i + 1, closeIdx), ctx));
            blocks.push({
              type: 'details',
              summary,
              children,
            });
            i = closeIdx;
            break;
          }
        }

        if (/<table\b/i.test(raw)) {
          let tableHtml = raw;
          if (!/<\/table\s*>/i.test(raw)) {
            let closeIdx = -1;
            for (let j = i + 1; j < nodes.length; j++) {
              if (nodes[j].type === 'html' && /<\/table\s*>/i.test(nodes[j].value ?? '')) {
                closeIdx = j;
                break;
              }
            }
            if (closeIdx > i) {
              tableHtml = reconstructRawFromNodes(nodes, i, closeIdx, ctx);
              i = closeIdx;
            }
          }
          const tbl = parseSimpleHtmlTable(tableHtml, ctx);
          if (tbl) {
            if (tbl.type === 'table' && !tbl.caption && !ctx.options.pedantic) {
              const prevBlock = blocks.length > 0 ? blocks[blocks.length - 1] : undefined;
              if (prevBlock) {
                const prevCaption = extractPandocTableCaptionFromBlock(prevBlock);
                if (prevCaption) {
                  blocks.pop();
                  tbl.caption = prevCaption;
                }
              }
              if (!tbl.caption) {
                const nextCaption = extractPandocTableCaptionFromNextNode(nodes[i + 1], ctx);
                if (nextCaption) {
                  tbl.caption = nextCaption;
                  i++;
                }
              }
            }
            blocks.push(tbl);
            break;
          }
        }

        if (/<(dl|dt|dd)\b/i.test(raw) || /^<\/dl\s*>$/i.test(raw)) {
          if (/^<\/dl\s*>$/i.test(raw)) break;
          let dlHtml = raw;
          if (/<dl\b/i.test(raw) && !/<\/dl\s*>/i.test(raw)) {
            let closeIdx = -1;
            for (let j = i + 1; j < nodes.length; j++) {
              if (nodes[j].type === 'html' && /<\/dl\s*>/i.test(nodes[j].value ?? '')) {
                closeIdx = j;
                break;
              }
            }
            if (closeIdx > i) {
              dlHtml = reconstructRawFromNodes(nodes, i, closeIdx, ctx);
              i = closeIdx;
            }
          }
          const dl = parseHtmlDefinitionList(dlHtml, ctx);
          if (dl) {
            blocks.push(dl);
            break;
          }
        }

        ctx.warnings.push({
          code: 'UNSUPPORTED_HTML',
          message: `Dropped unsupported HTML block: ${raw.slice(0, 60)}`,
          detail: raw,
        });
        break;
      }

      default:
        ctx.warnings.push({
          code: 'UNKNOWN_NODE',
          message: `Unsupported Markdown node type "${node.type}"`,
        });
        break;
    }

    if (blocks.length > prevBlockCount || node.type !== 'html') {
      const endLine = nodes[i]?.position?.end?.line;
      if (endLine != null) {
        lastRenderedEndLine = endLine;
      }
    }
  }

  return blocks;
}

// ============================================================
// Footnote Validation & Filtering (Undefined & Unreferenced)
// ============================================================

function validateAndFilterFootnotes(blocks: IrBlock[], ctx: ParseContext): IrFootnoteDef[] {
  const assignedIds = new Map<string, number>();
  const visitedDefs = new Set<string>();
  let nextValidId = 1;

  const walkInlines = (inlines: IrInline[]): void => {
    for (let i = 0; i < inlines.length; i++) {
      const node = inlines[i];
      if (node.type === 'footnoteRef') {
        const key = node.label.toLowerCase();
        const def = ctx.footnoteDefs.get(key);
        if (!def) {
          // Mutate in-place from footnoteRef to plain text and emit warning
          const origLabel = node.label;
          const fallbackText = `[^${origLabel}]`;
          const mutable = node as unknown as Record<string, unknown>;
          delete mutable.id;
          delete mutable.label;
          mutable.type = 'text';
          mutable.value = fallbackText;
          ctx.warnings.push({
            code: 'UNDEFINED_FOOTNOTE',
            message: `Footnote definition "[^${origLabel}]" was not found`,
          });
        } else {
          let finalId = assignedIds.get(key);
          if (finalId == null) {
            finalId = nextValidId++;
            assignedIds.set(key, finalId);
            def.id = finalId;
          }
          node.id = finalId;
          if (!visitedDefs.has(key)) {
            visitedDefs.add(key);
            walkBlocks(def.blocks);
          }
        }
      } else if (
        node.type === 'strong' ||
        node.type === 'em' ||
        node.type === 'del' ||
        node.type === 'underline' ||
        node.type === 'mark' ||
        node.type === 'sub' ||
        node.type === 'sup' ||
        node.type === 'link'
      ) {
        walkInlines(node.children);
      }
    }
  };

  const walkBlocks = (blockList: IrBlock[]): void => {
    for (const block of blockList) {
      switch (block.type) {
        case 'heading':
        case 'paragraph':
          walkInlines(block.children);
          break;
        case 'blockquote':
        case 'alert':
        case 'details':
          walkBlocks(block.children);
          break;
        case 'landscapeSection':
          walkBlocks(block.blocks);
          break;
        case 'list':
          for (const item of block.items) {
            walkBlocks(item.children);
          }
          break;
        case 'table':
          for (const cell of block.header) {
            walkInlines(cell.children);
          }
          for (const row of block.rows) {
            for (const cell of row) {
              walkInlines(cell.children);
            }
          }
          break;
        case 'definitionList':
          for (const item of block.items) {
            walkInlines(item.term);
            for (const def of item.definitions) {
              walkInlines(def);
            }
          }
          break;
        default:
          break;
      }
    }
  };

  walkBlocks(blocks);

  const referencedFootnotes: IrFootnoteDef[] = [];
  for (const [key, def] of ctx.footnoteDefs.entries()) {
    if (assignedIds.has(key)) {
      referencedFootnotes.push(def);
    }
  }
  referencedFootnotes.sort((a, b) => a.id - b.id);
  return referencedFootnotes;
}

// ============================================================
// Frontmatter Parsing
// ============================================================

function parseFrontmatterYaml(yamlStr: string, warnings: PaperMdWarning[]): IrFrontmatter {
  try {
    const data = YAML.parse(yamlStr);
    if (!data || typeof data !== 'object') return {};
    const record = data as Record<string, unknown>;
    return {
      title: typeof record.title === 'string' ? record.title : undefined,
      subtitle: typeof record.subtitle === 'string' ? record.subtitle : undefined,
      author:
        typeof record.author === 'string'
          ? record.author
          : Array.isArray(record.author)
            ? record.author.map(String).join(', ')
            : undefined,
      date:
        record.date instanceof Date
          ? record.date.toISOString().slice(0, 10)
          : record.date != null
            ? String(record.date)
            : undefined,
      description: typeof record.description === 'string' ? record.description : undefined,
      subject: typeof record.subject === 'string' ? record.subject : undefined,
      keywords: Array.isArray(record.keywords)
        ? record.keywords.map(String).join(', ')
        : typeof record.keywords === 'string'
          ? record.keywords
          : undefined,
      coverPage: typeof record.coverPage === 'boolean' ? record.coverPage : undefined,
      lang: typeof record.lang === 'string' ? record.lang : undefined,
      dir:
        record.dir === 'ltr' || record.dir === 'rtl' || record.dir === 'auto'
          ? record.dir
          : undefined,
      preset:
        record.preset === 'default' ||
        record.preset === 'academic' ||
        record.preset === 'report' ||
        record.preset === 'minimal'
          ? record.preset
          : undefined,
      theme:
        record.theme && typeof record.theme === 'object'
          ? (record.theme as IrFrontmatter['theme'])
          : undefined,
      page:
        record.page && typeof record.page === 'object'
          ? (record.page as IrFrontmatter['page'])
          : undefined,
      toc:
        typeof record.toc === 'boolean' || (record.toc && typeof record.toc === 'object')
          ? (record.toc as IrFrontmatter['toc'])
          : undefined,
      raw: record,
    };
  } catch (err) {
    warnings.push({
      code: 'FRONTMATTER_ERROR',
      message: 'Failed to parse YAML frontmatter',
      detail: err instanceof Error ? err.message : String(err),
    });
    return {};
  }
}

// ============================================================
// Main Parser Entry Point
// ============================================================

export function parseMarkdownToIr(
  markdown: string,
  options: MarkdownDocxOptions = {},
): IrDocument {
  const sanitizedMarkdown = sanitizeXmlInput(markdown);
  const warnings: PaperMdWarning[] = [];
  const gfmEnabled =
    options.gfm !== undefined ? options.gfm : options.pedantic ? false : true;

  const htmlMode: HtmlHandlingMode = options.ignoreHtml
    ? 'ignore'
    : options.htmlMode ?? 'safe';

  const processor = unified()
    .use(remarkParse)
    .use(remarkFrontmatter, ['yaml']);

  const fragmentProcessor = unified().use(remarkParse);

  if (gfmEnabled) {
    processor.use(remarkGfm, { singleTilde: false });
    fragmentProcessor.use(remarkGfm, { singleTilde: false });
  }
  if (!options.pedantic) {
    processor.use(remarkMath);
    fragmentProcessor.use(remarkMath);
  }

  const normalizedMarkdown = options.pedantic
    ? sanitizedMarkdown
    : normalizeLatexMathDelimiters(sanitizedMarkdown);
  const tree = processor.parse(normalizedMarkdown) as unknown as MdastNode;

  let frontmatter: IrFrontmatter = {};
  const rootChildren = tree.children ?? [];
  if (rootChildren.length > 0 && rootChildren[0].type === 'yaml' && rootChildren[0].value) {
    frontmatter = parseFrontmatterYaml(rootChildren[0].value, warnings);
  }

  const definitions = new Map<string, { url: string; title?: string | null }>();
  collectDefinitions(rootChildren, definitions);

  const ctx: ParseContext = {
    options,
    gfmEnabled,
    htmlMode,
    source: normalizedMarkdown,
    fragmentProcessor,
    warnings,
    bookmarks: new Map(),
    usedSlugs: new Set(),
    definitions,
    imageSources: [],
    diagrams: [],
    footnoteOrder: new Map(),
    footnoteDefs: new Map(),
    nextFootnoteId: 1,
    figureCounter: 0,
    tableCounter: 0,
    diagramCounter: 0,
  };

  const blocks = convertBlocks(rootChildren, ctx);

  // Validate footnote references & filter out unreferenced definitions
  const footnotes = validateAndFilterFootnotes(blocks, ctx);

  // Detect document script / direction
  const explicitLang = options.lang ?? frontmatter.lang;
  const profile = getScriptProfile(sanitizedMarkdown, explicitLang);
  const explicitDir = options.dir ?? frontmatter.dir;
  const detectedDir: 'ltr' | 'rtl' =
    explicitDir === 'rtl' ? 'rtl' : explicitDir === 'ltr' ? 'ltr' : profile.dir;

  let doc: IrDocument = {
    frontmatter,
    blocks,
    footnotes,
    bookmarks: ctx.bookmarks,
    imageSources: ctx.imageSources,
    diagrams: ctx.diagrams,
    warnings,
    detectedLang: profile.langTag,
    detectedDir,
  };

  // Run user plugin IR transforms
  if (options.plugins?.length) {
    for (const plugin of options.plugins) {
      if (plugin.transformIr) {
        const transformed = plugin.transformIr(doc);
        if (transformed) doc = transformed;
      }
    }
  }

  return doc;
}
