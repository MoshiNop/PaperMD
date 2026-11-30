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
// LaTeX Math Delimiter Preprocessor (\(...\), \[...\], \begin{equation})
// ============================================================

function replaceInlineLatexOutsideCodeSpans(line: string): string {
  // Split by inline code spans (`...`, ``...``, etc.) so code examples are never modified
  const parts: string[] = [];
  let i = 0;
  let textStart = 0;

  const transformSegment = (seg: string): string => {
    // Inline \( ... \) -> $...$ (trimmed inside so remark-math always parses cleanly)
    let out = seg.replace(/\\\((.+?)\\\)/g, (_m, inner: string) => {
      const trimmed = inner.trim();
      return trimmed ? `$${trimmed}$` : _m;
    });
    // Single-line \[ ... \] -> display math block
    out = out.replace(/\\\[(.+?)\\\]/g, (_m, inner: string) => {
      const trimmed = inner.trim();
      return trimmed ? `\n\n$$\n${trimmed}\n$$\n\n` : _m;
    });
    return out;
  };

  while (i < line.length) {
    if (line[i] === '`') {
      let tickCount = 0;
      while (i + tickCount < line.length && line[i + tickCount] === '`') tickCount++;
      const delimiter = '`'.repeat(tickCount);
      const closeIdx = line.indexOf(delimiter, i + tickCount);
      if (closeIdx !== -1) {
        if (i > textStart) {
          parts.push(transformSegment(line.slice(textStart, i)));
        }
        parts.push(line.slice(i, closeIdx + tickCount));
        i = closeIdx + tickCount;
        textStart = i;
        continue;
      }
      i += tickCount;
    } else {
      i++;
    }
  }

  if (textStart < line.length) {
    parts.push(transformSegment(line.slice(textStart)));
  }

  return parts.join('');
}

export function normalizeLatexMathDelimiters(markdown: string): string {
  const lines = markdown.split(/\r?\n/);
  const out: string[] = [];

  let inFence = false;
  let fenceChar = '';
  let fenceLen = 0;
  let inDollarBlock = false;
  let inBracketMath = false;
  let bracketLines: string[] = [];
  let inLatexEnv: string | null = null;
  let latexEnvLines: string[] = [];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // Track fenced code blocks (``` or ~~~) and leave them completely untouched
    if (!inBracketMath && !inLatexEnv && !inDollarBlock) {
      const fenceMatch = line.match(/^\s{0,3}(`{3,}|~{3,})/);
      if (fenceMatch) {
        const marker = fenceMatch[1];
        if (!inFence) {
          inFence = true;
          fenceChar = marker[0];
          fenceLen = marker.length;
          out.push(line);
          continue;
        }
        if (
          marker[0] === fenceChar &&
          marker.length >= fenceLen &&
          /^\s*$/.test(line.slice(fenceMatch[0].length))
        ) {
          inFence = false;
          out.push(line);
          continue;
        }
      }
    }

    if (inFence) {
      out.push(line);
      continue;
    }

    // Track existing $$ ... $$ display math blocks so we don't double-wrap inner \begin{...}
    if (!inBracketMath && !inLatexEnv && /^\s*\$\$\s*$/.test(line)) {
      inDollarBlock = !inDollarBlock;
      out.push(line);
      continue;
    }
    if (inDollarBlock) {
      out.push(line);
      continue;
    }

    // Multi-line \[ ... \] display math block
    if (inBracketMath) {
      const closeMatch = line.match(/^(.*)\\\]\s*$/);
      if (closeMatch) {
        if (closeMatch[1].trim()) bracketLines.push(closeMatch[1]);
        out.push('', '$$', ...bracketLines, '$$', '');
        bracketLines = [];
        inBracketMath = false;
      } else {
        bracketLines.push(line);
      }
      continue;
    }

    // Multi-line \begin{equation|align|gather}...\end{...} standalone block
    if (inLatexEnv) {
      latexEnvLines.push(line);
      const endRe = new RegExp(`\\\\end\\{${inLatexEnv.replace('*', '\\*')}\\}\\s*$`);
      if (endRe.test(line)) {
        out.push('', '$$', ...latexEnvLines, '$$', '');
        latexEnvLines = [];
        inLatexEnv = null;
      }
      continue;
    }

    // Detect opening \[ on its own line (or with trailing expression on same line)
    const openBracket = line.match(/^\s*\\\[(.*)$/);
    if (openBracket) {
      const rest = openBracket[1];
      const sameLineClose = rest.match(/^(.*)\\\]\s*$/);
      if (sameLineClose) {
        out.push('', '$$', sameLineClose[1].trim(), '$$', '');
      } else {
        inBracketMath = true;
        bracketLines = rest.trim() ? [rest] : [];
      }
      continue;
    }

    // Detect standalone \begin{equation|align|gather|aligned|gathered|multline|flalign|eqnarray} block
    const envMatch = line.match(
      /^\s*\\begin\{(equation\*?|align\*?|aligned|gather\*?|gathered|multline\*?|flalign\*?|eqnarray\*?)\}/,
    );
    if (envMatch) {
      const envName = envMatch[1];
      const endRe = new RegExp(`\\\\end\\{${envName.replace('*', '\\*')}\\}\\s*$`);
      if (endRe.test(line)) {
        out.push('', '$$', line.trim(), '$$', '');
      } else {
        inLatexEnv = envName;
        latexEnvLines = [line];
      }
      continue;
    }

    out.push(replaceInlineLatexOutsideCodeSpans(line));
  }

  // Unclosed blocks fall back gracefully without dropping content
  if (inBracketMath) {
    out.push('\\[', ...bracketLines);
  }
  if (inLatexEnv) {
    out.push(...latexEnvLines);
  }

  return out.join('\n');
}

// ============================================================
// Emoji Shortcodes & Smart Typography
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

export function applySmartTypography(text: string): string {
  return text
    .replace(/\.\.\./g, '…')
    .replace(/---/g, '—')
    .replace(/--/g, '–')
    .replace(/(^|[\s(\[{])"(\S)/g, '$1“$2')
    .replace(/"/g, '”')
    .replace(/(^|[\s(\[{])'(\S)/g, '$1‘$2')
    .replace(/'/g, '’');
}

// ============================================================
// Heading Slug Generation (GitHub-style, unique per document)
// ============================================================

export function slugifyHeading(text: string, used: Set<string>): string {
  const base =
    text
      .toLowerCase()
      .trim()
      .replace(/[^\p{L}\p{N}\s-]/gu, '')
      .replace(/\s+/g, '-')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '') || 'section';

  let candidate = base;
  let counter = 1;
  while (used.has(candidate)) {
    candidate = `${base}-${counter++}`;
  }
  used.add(candidate);
  return candidate;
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

const SAFE_INLINE_TAG_RE = /^<(\/?)(br|sub|sup|u|mark|kbd|img|span|em|i|strong|b|s|del|code)\b([^>]*)(\/?)>$/i;
const ALERT_HEADER_RE = /^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*/i;
const ALERT_TITLES: Record<AlertType, string> = {
  NOTE: 'Note',
  TIP: 'Tip',
  IMPORTANT: 'Important',
  WARNING: 'Warning',
  CAUTION: 'Caution',
};

function parseHtmlImgTag(raw: string): IrImageInline | null {
  const srcMatch = raw.match(/\bsrc\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s>]+))/i);
  const src = srcMatch?.[1] ?? srcMatch?.[2] ?? srcMatch?.[3];
  if (!src) return null;
  const altMatch = raw.match(/\balt\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
  const widthMatch = raw.match(/\bwidth\s*=\s*(?:"(\d+%?)(?:px)?"|'(\d+%?)(?:px)?'|(\d+%?)(?:px)?\b)/i);
  const heightMatch = raw.match(/\bheight\s*=\s*(?:"(\d+%?)(?:px)?"|'(\d+%?)(?:px)?'|(\d+%?)(?:px)?\b)/i);
  const titleMatch = raw.match(/\btitle\s*=\s*(?:"([^"]*)"|'([^']*)')/i);

  const w = widthMatch?.[1] ?? widthMatch?.[2] ?? widthMatch?.[3];
  const h = heightMatch?.[1] ?? heightMatch?.[2] ?? heightMatch?.[3];
  let title = titleMatch?.[1] ?? titleMatch?.[2] ?? null;

  if (w && h) {
    title = `${w}x${h}`;
  } else if (w) {
    title = `${w}xauto`;
  } else if (h) {
    title = `autox${h}`;
  }

  return {
    type: 'image',
    href: src,
    alt: altMatch?.[1] ?? altMatch?.[2] ?? '',
    title,
  };
}

function parseSimpleHtmlTable(html: string): IrBlock | null {
  const rowMatches = [...html.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)];
  if (rowMatches.length === 0) return null;

  const header: IrTableCell[] = [];
  const rows: IrTableCell[][] = [];

  for (let i = 0; i < rowMatches.length; i++) {
    const rowHtml = rowMatches[i][1];
    const cellMatches = [...rowHtml.matchAll(/<(th|td)\b[^>]*>([\s\S]*?)<\/\1>/gi)];
    if (cellMatches.length === 0) continue;

    const isHeaderRow = i === 0 && cellMatches.every((m) => m[1].toLowerCase() === 'th');
    const cells: IrTableCell[] = cellMatches.map((m) => ({
      children: [{ type: 'text', value: m[2].replace(/<[^>]+>/g, '').trim() }],
      align: null,
    }));

    if (isHeaderRow && header.length === 0) {
      header.push(...cells);
    } else if (header.length === 0 && i === 0) {
      header.push(...cells);
    } else {
      rows.push(cells);
    }
  }

  if (header.length === 0) return null;
  return {
    type: 'table',
    align: header.map(() => null),
    header,
    rows,
  };
}

function parseHtmlDetails(html: string): { summary: string; bodyMd: string } | null {
  const m = html.match(/<details\b[^>]*>([\s\S]*?)<\/details>/i);
  if (!m) return null;
  const inner = m[1];
  const sumMatch = inner.match(/<summary\b[^>]*>([\s\S]*?)<\/summary>/i);
  const summary = sumMatch ? sumMatch[1].replace(/<[^>]+>/g, '').trim() : 'Details';
  const bodyMd = (sumMatch ? inner.replace(sumMatch[0], '') : inner).trim();
  return { summary, bodyMd };
}

function parseHtmlDefinitionList(
  html: string,
  options: MarkdownDocxOptions,
): Extract<IrBlock, { type: 'definitionList' }> | null {
  const entryMatches = [...html.matchAll(/<(dt|dd)\b[^>]*>([\s\S]*?)<\/\1>/gi)];
  if (entryMatches.length === 0) return null;

  const items: Array<{ term: IrInline[]; definitions: IrInline[][] }> = [];
  let current: { term: IrInline[]; definitions: IrInline[][] } | null = null;

  const parseFragment = (frag: string): IrInline[] => {
    const cleaned = frag.trim();
    if (!cleaned) return [];
    const sub = parseMarkdownToIr(cleaned, options);
    const firstBlock = sub.blocks[0];
    if (firstBlock && firstBlock.type === 'paragraph') {
      return firstBlock.children;
    }
    return [{ type: 'text', value: cleaned.replace(/<[^>]+>/g, '').trim() }];
  };

  for (const m of entryMatches) {
    const tag = m[1].toLowerCase();
    const content = m[2];
    if (tag === 'dt') {
      current = { term: parseFragment(content), definitions: [] };
      items.push(current);
    } else if (tag === 'dd') {
      if (!current) {
        current = { term: [], definitions: [] };
        items.push(current);
      }
      current.definitions.push(parseFragment(content));
    }
  }

  return items.length > 0 ? { type: 'definitionList', items } : null;
}

// ============================================================
// Remark mdast → PaperMD IR Transformation
// ============================================================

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
}

interface ParseContext {
  options: MarkdownDocxOptions;
  htmlMode: HtmlHandlingMode;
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

function transformText(value: string, ctx: ParseContext): string {
  let out = value;
  if (ctx.options.emojiShortcodes) {
    out = replaceEmojiShortcodes(out);
  }
  if (ctx.options.smartTypography) {
    out = applySmartTypography(out);
  }
  return out;
}

function convertInlines(nodes: MdastNode[] | undefined, ctx: ParseContext): IrInline[] {
  if (!nodes || nodes.length === 0) return [];
  const result: IrInline[] = [];

  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];

    switch (node.type) {
      case 'text': {
        const raw = transformText(node.value ?? '', ctx);
        if (ctx.options.breaks && raw.includes('\n')) {
          const lines = raw.split('\n');
          lines.forEach((line, idx) => {
            if (idx > 0) result.push({ type: 'br' });
            if (line) result.push({ type: 'text', value: line });
          });
        } else {
          result.push({ type: 'text', value: raw });
        }
        break;
      }

      case 'strong':
        result.push({ type: 'strong', children: convertInlines(node.children, ctx) });
        break;

      case 'emphasis':
        result.push({ type: 'em', children: convertInlines(node.children, ctx) });
        break;

      case 'delete':
        result.push({ type: 'del', children: convertInlines(node.children, ctx) });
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
        result.push({
          type: 'link',
          href,
          title: node.title,
          isInternal,
          children: convertInlines(node.children, ctx),
        });
        break;
      }

      case 'linkReference': {
        const key = (node.identifier || node.label || '').toLowerCase();
        const def = ctx.definitions.get(key);
        const children = convertInlines(node.children, ctx);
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

        // Safe HTML inline subset
        const m = raw.match(SAFE_INLINE_TAG_RE);
        if (m) {
          const isClosing = m[1] === '/';
          const tag = m[2].toLowerCase();

          if (tag === 'br') {
            result.push({ type: 'br' });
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

          // Paired safe inline tags
          if (
            !isClosing &&
            ['sub', 'sup', 'u', 'mark', 'kbd', 'span', 'em', 'i', 'strong', 'b', 's', 'del', 'code'].includes(tag)
          ) {
            const closeRe = new RegExp(`^</${tag}\\s*>$`, 'i');
            let closeIdx = -1;
            for (let j = i + 1; j < nodes.length; j++) {
              if (nodes[j].type === 'html' && closeRe.test((nodes[j].value ?? '').trim())) {
                closeIdx = j;
                break;
              }
            }
            if (closeIdx > i) {
              const inner = convertInlines(nodes.slice(i + 1, closeIdx), ctx);
              i = closeIdx;
              if (tag === 'u') result.push({ type: 'underline', children: inner });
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
          result.push(...convertInlines(node.children, ctx));
        } else if (typeof node.value === 'string') {
          result.push({ type: 'text', value: node.value });
        }
        break;
      }
    }
  }

  return result;
}

function tryConvertDefinitionList(node: MdastNode, ctx: ParseContext): IrBlock | null {
  if (node.type !== 'paragraph' || !node.children?.length) return null;
  // Detect "Term\n: Definition" pattern inside a paragraph
  const rawParts: string[] = [];
  let onlySimple = true;
  for (const ch of node.children) {
    if (ch.type === 'text') rawParts.push(ch.value ?? '');
    else {
      onlySimple = false;
      break;
    }
  }
  if (!onlySimple) return null;
  const full = rawParts.join('');
  if (!/\n:\s+/.test(full)) return null;

  const lines = full.split('\n');
  const items: Array<{ term: IrInline[]; definitions: IrInline[][] }> = [];
  let current: { term: IrInline[]; definitions: IrInline[][] } | null = null;

  for (const line of lines) {
    const defMatch = line.match(/^:\s+(.*)$/);
    if (defMatch) {
      if (!current) return null;
      current.definitions.push([{ type: 'text', value: transformText(defMatch[1].trim(), ctx) }]);
    } else if (line.trim()) {
      current = {
        term: [{ type: 'text', value: transformText(line.trim(), ctx) }],
        definitions: [],
      };
      items.push(current);
    }
  }

  if (items.length === 0 || items.some((it) => it.definitions.length === 0)) return null;
  return { type: 'definitionList', items };
}

function tryConvertGitHubAlert(node: MdastNode, ctx: ParseContext): IrBlock | null {
  if (node.type !== 'blockquote' || !node.children?.length) return null;
  const first = node.children[0];
  if (first.type !== 'paragraph' || !first.children?.length) return null;
  const firstInline = first.children[0];
  if (firstInline.type !== 'text' || !firstInline.value) return null;

  const match = firstInline.value.match(ALERT_HEADER_RE);
  if (!match) return null;

  const alertType = match[1].toUpperCase() as AlertType;
  const remainingFirstText = firstInline.value.slice(match[0].length);

  const clonedChildren: MdastNode[] = [];
  const restFirstInlines: MdastNode[] = [];
  if (remainingFirstText.trim()) {
    restFirstInlines.push({ ...firstInline, value: remainingFirstText.replace(/^\n+/, '') });
  }
  restFirstInlines.push(...first.children.slice(1));
  if (restFirstInlines.length > 0) {
    clonedChildren.push({ ...first, children: restFirstInlines });
  }
  clonedChildren.push(...node.children.slice(1));

  return {
    type: 'alert',
    alertType,
    title: ALERT_TITLES[alertType],
    children: convertBlocks(clonedChildren, ctx),
  };
}

function convertBlocks(nodes: MdastNode[] | undefined, ctx: ParseContext): IrBlock[] {
  if (!nodes || nodes.length === 0) return [];
  const blocks: IrBlock[] = [];

  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];

    switch (node.type) {
      case 'yaml':
      case 'definition':
        // Frontmatter handled separately; link definitions never render as body paragraphs
        break;

      case 'footnoteDefinition': {
        if (ctx.options.ignoreFootnote) break;
        const label = node.label || node.identifier || '1';
        const id = getFootnoteId(ctx, label);
        const fnBlocks = convertBlocks(node.children, ctx);
        ctx.footnoteDefs.set(label.toLowerCase(), {
          id,
          label,
          blocks: fnBlocks,
        });
        break;
      }

      case 'heading': {
        const depth = Math.min(6, Math.max(1, node.depth ?? 1)) as 1 | 2 | 3 | 4 | 5 | 6;
        const children = convertInlines(node.children, ctx);
        const plain = extractPlainTextFromInlines(children);
        const slug = slugifyHeading(plain, ctx.usedSlugs);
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
            const lineNumbers = meta ? /\b(lineNumbers|showLineNumbers|linenos)\b/i.test(meta) : undefined;
            blocks.push({
              type: 'code',
              lang,
              meta,
              value: node.value ?? '',
              lineNumbers,
            });
          }
        } else {
          const lineNumbers = meta ? /\b(lineNumbers|showLineNumbers|linenos)\b/i.test(meta) : undefined;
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

        const mapRow = (row: MdastNode): IrTableCell[] =>
          (row.children ?? []).map((cell, ci) => ({
            children: convertInlines(cell.children, ctx),
            align: align[ci] ?? null,
          }));

        const header = mapRow(tableRows[0]);
        const rows = tableRows.slice(1).map(mapRow);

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

        if (/^<img\b/i.test(raw)) {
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
            blocks.push({ type: 'paragraph', children: [img] });
            break;
          }
        }

        if (/<details\b/i.test(raw)) {
          const det = parseHtmlDetails(raw);
          if (det) {
            const subDoc = parseMarkdownToIr(det.bodyMd, ctx.options);
            blocks.push({
              type: 'details',
              summary: det.summary,
              children: subDoc.blocks,
            });
            break;
          }
          // CommonMark splits <details> across multiple sibling AST nodes when blank lines are present
          let closeIdx = -1;
          for (let j = i + 1; j < nodes.length; j++) {
            if (nodes[j].type === 'html' && /<\/details\s*>/i.test(nodes[j].value ?? '')) {
              closeIdx = j;
              break;
            }
          }
          if (closeIdx > i) {
            const sumMatch = raw.match(/<summary\b[^>]*>([\s\S]*?)<\/summary>/i);
            const summary = sumMatch ? sumMatch[1].replace(/<[^>]+>/g, '').trim() : 'Details';
            const innerNodes = nodes.slice(i + 1, closeIdx);
            blocks.push({
              type: 'details',
              summary,
              children: convertBlocks(innerNodes, ctx),
            });
            i = closeIdx;
            break;
          }
        }

        if (/<table\b/i.test(raw)) {
          const tbl = parseSimpleHtmlTable(raw);
          if (tbl) {
            blocks.push(tbl);
            break;
          }
        }

        if (/<(dl|dt|dd)\b/i.test(raw) || /^<\/dl\s*>$/i.test(raw)) {
          if (/^<\/dl\s*>$/i.test(raw)) break;
          const dl = parseHtmlDefinitionList(raw, ctx.options);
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
  }

  return blocks;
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
      author: typeof record.author === 'string' ? record.author : undefined,
      date:
        record.date instanceof Date
          ? record.date.toISOString().slice(0, 10)
          : record.date != null
            ? String(record.date)
            : undefined,
      description: typeof record.description === 'string' ? record.description : undefined,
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
  const warnings: PaperMdWarning[] = [];
  const gfmEnabled = options.gfm !== false;

  const htmlMode: HtmlHandlingMode = options.ignoreHtml
    ? 'ignore'
    : options.htmlMode ?? 'safe';

  const processor = unified()
    .use(remarkParse)
    .use(remarkFrontmatter, ['yaml']);

  if (gfmEnabled) {
    processor.use(remarkGfm);
  }
  processor.use(remarkMath);

  const normalizedMarkdown = normalizeLatexMathDelimiters(markdown);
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
    htmlMode,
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

  // Order footnotes by their assigned numeric ID
  const footnotes: IrFootnoteDef[] = Array.from(ctx.footnoteDefs.values()).sort(
    (a, b) => a.id - b.id,
  );

  // Detect document script / direction
  const explicitLang = options.lang ?? frontmatter.lang;
  const profile = getScriptProfile(markdown, explicitLang);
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
