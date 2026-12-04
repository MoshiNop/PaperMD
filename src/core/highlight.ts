import hljs from 'highlight.js';
import { TextRun } from 'docx';
import { buildFontObject, sanitizeXmlText, type ScriptProfile } from './scripts';
import type { CodeHighlightOptions, IMarkdownTheme } from './types';

export interface HighlightToken {
  text: string;
  color?: string;
  bold?: boolean;
  italics?: boolean;
}

/**
 * Clean light-theme syntax color palette (GitHub / PaperMD editorial contrast).
 * Hex strings without #.
 */
const SCOPE_STYLES: Record<string, { color: string; bold?: boolean; italics?: boolean }> = {
  keyword: { color: 'CF222E', bold: true },
  'keyword.control': { color: 'CF222E', bold: true },
  built_in: { color: '953800' },
  type: { color: '953800' },
  literal: { color: '0550AE' },
  number: { color: '0550AE' },
  operator: { color: '0550AE' },
  string: { color: '0A3069' },
  regexp: { color: '0A3069' },
  symbol: { color: '0550AE' },
  title: { color: '8250DF', bold: true },
  'title.function': { color: '8250DF', bold: true },
  'title.class': { color: '953800', bold: true },
  params: { color: '24292F' },
  comment: { color: '6E7781', italics: true },
  doctag: { color: '6E7781', bold: true },
  meta: { color: '0550AE' },
  attr: { color: '0550AE' },
  attribute: { color: '0550AE' },
  variable: { color: '953800' },
  'template-variable': { color: '953800' },
  tag: { color: '116329' },
  name: { color: '116329', bold: true },
  selector: { color: '116329' },
  'selector-tag': { color: '116329' },
  'selector-class': { color: '8250DF' },
  'selector-id': { color: '0550AE' },
  property: { color: '0550AE' },
  punctuation: { color: '57606A' },
  addition: { color: '116329' },
  deletion: { color: '82071E' },
  section: { color: '0550AE', bold: true },
};

function decodeHtmlEntities(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#x27;/g, "'")
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, '&');
}

function resolveScopeStyle(classAttr: string): { color?: string; bold?: boolean; italics?: boolean } {
  const classes = classAttr
    .split(/\s+/)
    .map((c) => c.replace(/^hljs-/, '').trim())
    .filter(Boolean);

  // Check most specific dot-joined scope first
  if (classes.length >= 2) {
    const joined = `${classes[0]}.${classes[1].replace(/_$/, '')}`;
    if (SCOPE_STYLES[joined]) return SCOPE_STYLES[joined];
  }
  for (const cls of classes) {
    const clean = cls.replace(/_$/, '');
    if (SCOPE_STYLES[clean]) return SCOPE_STYLES[clean];
  }
  return {};
}

/**
 * Parse highlight.js HTML output into flat colored token segments.
 */
export function parseHighlightedHtml(html: string, defaultColor: string): HighlightToken[] {
  const tokens: HighlightToken[] = [];
  const styleStack: Array<{ color?: string; bold?: boolean; italics?: boolean }> = [
    { color: defaultColor },
  ];

  const regex = /(<span\s+class="([^"]+)">|<\/span>|[^<]+)/g;
  let match: RegExpExecArray | null;

  while ((match = regex.exec(html)) !== null) {
    const part = match[0];
    if (part.startsWith('<span')) {
      const style = resolveScopeStyle(match[2] || '');
      const parent = styleStack[styleStack.length - 1];
      styleStack.push({
        color: style.color ?? parent.color,
        bold: style.bold ?? parent.bold,
        italics: style.italics ?? parent.italics,
      });
    } else if (part === '</span>') {
      if (styleStack.length > 1) styleStack.pop();
    } else {
      const text = decodeHtmlEntities(part);
      if (text) {
        const current = styleStack[styleStack.length - 1];
        tokens.push({
          text,
          color: current.color,
          bold: current.bold,
          italics: current.italics,
        });
      }
    }
  }

  return tokens;
}

const MAX_HIGHLIGHT_CACHE = 250;
const highlightCache = new Map<string, HighlightToken[][]>();

function cloneTokenLines(lines: HighlightToken[][]): HighlightToken[][] {
  return lines.map((line) => line.map((tok) => ({ ...tok })));
}

function expandTabs(line: string, tabWidth = 4): string {
  if (!line.includes('\t')) return line;
  let out = '';
  let col = 0;
  for (const ch of line) {
    if (ch === '\t') {
      const spaces = tabWidth - (col % tabWidth);
      out += ' '.repeat(spaces);
      col += spaces;
    } else {
      out += ch;
      col += 1;
    }
  }
  return out;
}

function sanitizeAndExpandCode(code: string): string {
  const sanitized = sanitizeXmlText(code).replace(/\r\n?/g, '\n');
  if (!sanitized.includes('\t')) return sanitized;
  return sanitized
    .split('\n')
    .map((line) => expandTabs(line, 4))
    .join('\n');
}

/**
 * Highlight source code into per-line arrays of colored HighlightToken objects.
 */
export function highlightCodeToLines(
  code: string,
  lang: string | undefined,
  defaultColor: string,
  enabled: boolean,
): HighlightToken[][] {
  const sanitizedCode = sanitizeAndExpandCode(code);
  const normalizedLang = lang?.trim().toLowerCase() ?? '';
  const cacheKey = `${enabled}:${normalizedLang}:${defaultColor}:${sanitizedCode}`;

  const cached = highlightCache.get(cacheKey);
  if (cached !== undefined) {
    highlightCache.delete(cacheKey);
    highlightCache.set(cacheKey, cached);
    return cloneTokenLines(cached);
  }

  let html: string | null = null;

  if (enabled && normalizedLang) {
    try {
      if (hljs.getLanguage(normalizedLang)) {
        html = hljs.highlight(sanitizedCode, {
          language: normalizedLang,
          ignoreIllegals: true,
        }).value;
      }
    } catch {
      html = null;
    }
  }

  const rawTokens: HighlightToken[] = html
    ? parseHighlightedHtml(html, defaultColor)
    : [{ text: sanitizedCode, color: defaultColor }];

  const lines: HighlightToken[][] = [[]];
  for (const tok of rawTokens) {
    const parts = tok.text.split('\n');
    for (let i = 0; i < parts.length; i++) {
      if (i > 0) lines.push([]);
      if (parts[i].length > 0) {
        lines[lines.length - 1].push({
          ...tok,
          text: parts[i],
        });
      }
    }
  }

  if (highlightCache.size >= MAX_HIGHLIGHT_CACHE) {
    const oldestKey = highlightCache.keys().next().value;
    if (oldestKey !== undefined) {
      highlightCache.delete(oldestKey);
    }
  }
  highlightCache.set(cacheKey, lines);

  return cloneTokenLines(lines);
}

/**
 * Wrap long code lines at maxLen Unicode code points while preserving token colors
 * and never splitting UTF-16 emoji/CJK surrogate pairs.
 */
function wrapCodeLine(tokens: HighlightToken[], maxLen: number): HighlightToken[][] {
  if (maxLen <= 0) return [tokens];
  const totalLen = tokens.reduce((sum, t) => sum + Array.from(t.text).length, 0);
  if (totalLen <= maxLen) return [tokens];

  const wrapped: HighlightToken[][] = [[]];
  let currentLen = 0;

  for (const tok of tokens) {
    let chars = Array.from(tok.text);
    while (chars.length > 0) {
      const space = maxLen - currentLen;
      if (chars.length <= space) {
        wrapped[wrapped.length - 1].push({ ...tok, text: chars.join('') });
        currentLen += chars.length;
        chars = [];
      } else {
        const take = Math.max(1, space);
        const slice = chars.slice(0, take).join('');
        wrapped[wrapped.length - 1].push({ ...tok, text: slice });
        chars = chars.slice(take);
        wrapped.push([]);
        currentLen = 0;
      }
    }
  }

  return wrapped;
}

/**
 * Build docx TextRun[] for a fenced code block with optional syntax highlighting,
 * line numbers, surrogate-safe long-line wrapping, and complex-script font slots.
 */
export function buildCodeRuns(
  code: string,
  lang: string | undefined,
  theme: IMarkdownTheme,
  opts?: boolean | CodeHighlightOptions,
  forceLineNumbers?: boolean,
  scriptProfile?: ScriptProfile,
): TextRun[] {
  const normalized: CodeHighlightOptions =
    typeof opts === 'boolean'
      ? { enabled: opts, wrapLines: true }
      : {
          enabled: opts?.enabled ?? true,
          lineNumbers: opts?.lineNumbers ?? false,
          wrapLines: opts?.wrapLines ?? true,
          maxLineLength: opts?.maxLineLength,
        };

  const showLineNumbers = forceLineNumbers ?? !!normalized.lineNumbers;
  const effectiveMaxLen = normalized.maxLineLength ?? (showLineNumbers ? 64 : 72);
  const codeFont = theme.codeFont || 'Courier New';
  const fontObj =
    buildFontObject(
      codeFont,
      theme.csFont ?? scriptProfile?.csFont,
      theme.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
    ) ?? codeFont;
  const codeSizeHalfPt = (theme.codeSize ?? 11) * 2;
  const lines = highlightCodeToLines(code, lang, theme.code, normalized.enabled ?? true);
  const gutterWidth = String(lines.length).length;

  const runs: TextRun[] = [];
  let isFirstPhysicalLine = true;

  lines.forEach((lineTokens, lineIdx) => {
    const physicalLines = normalized.wrapLines
      ? wrapCodeLine(lineTokens, effectiveMaxLen)
      : [lineTokens];

    physicalLines.forEach((physTokens, wrapIdx) => {
      const needsBreak = !isFirstPhysicalLine;
      isFirstPhysicalLine = false;

      if (showLineNumbers) {
        const label =
          wrapIdx === 0
            ? `${String(lineIdx + 1).padStart(gutterWidth, ' ')} │ `
            : `${' '.repeat(gutterWidth)} │ `;
        runs.push(
          new TextRun({
            text: label,
            font: fontObj,
            size: codeSizeHalfPt,
            color: '8C959F',
            break: needsBreak ? 1 : undefined,
          }),
        );
      } else if (needsBreak) {
        if (physTokens.length === 0) {
          runs.push(
            new TextRun({
              text: '',
              font: fontObj,
              size: codeSizeHalfPt,
              break: 1,
            }),
          );
          return;
        }
      }

      if (physTokens.length === 0) {
        if (!showLineNumbers && !needsBreak) {
          runs.push(
            new TextRun({
              text: '',
              font: fontObj,
              size: codeSizeHalfPt,
            }),
          );
        }
        return;
      }

      physTokens.forEach((tok, tokIdx) => {
        runs.push(
          new TextRun({
            text: tok.text,
            font: fontObj,
            size: codeSizeHalfPt,
            color: tok.color ?? theme.code,
            bold: tok.bold,
            italics: tok.italics,
            break: !showLineNumbers && needsBreak && tokIdx === 0 ? 1 : undefined,
          }),
        );
      });
    });
  });

  if (runs.length === 0) {
    runs.push(
      new TextRun({
        text: '',
        font: fontObj,
        size: codeSizeHalfPt,
        color: theme.code,
      }),
    );
  }

  return runs;
}
