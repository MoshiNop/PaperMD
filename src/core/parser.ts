import remarkFrontmatter from 'remark-frontmatter';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import remarkParse from 'remark-parse';
import { unified } from 'unified';
import YAML from 'yaml';
import { getScriptProfile, isRtlText } from './scripts';
import type {
  AlertType,
  HtmlHandlingMode,
  ImageTokenLike,
  IrBlock,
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

const SAFE_INLINE_TAG_RE = /^<(\/?)(br|sub|sup|u|mark|kbd|img)\b([^>]*)(\/?)>$/i;
const ALERT_HEADER_RE = /^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*/i;
const ALERT_TITLES: Record<AlertType, string> = {
  NOTE: 'Note',
  TIP: 'Tip',
  IMPORTANT: 'Important',
  WARNING: 'Warning',
  CAUTION: 'Caution',
};

function parseHtmlImgTag(raw: string): IrImageInline | null {
  const srcMatch = raw.match(/\bsrc\s*=\s*["']([^"']+)["']/i);
  if (!srcMatch) return null;
  const altMatch = raw.match(/\balt\s*=\s*["']([^"']*)["']/i);
  const widthMatch = raw.match(/\bwidth\s*=\s*["'](\d+%?)["']/i);
  const heightMatch = raw.match(/\bheight\s*=\s*["'](\d+%?)["']/i);
  const titleMatch = raw.match(/\btitle\s*=\s*["']([^"']*)["']/i);

  let title = titleMatch?.[1] ?? null;
  if (widthMatch && heightMatch) {
    title = `${widthMatch[1]}x${heightMatch[1]}`;
  }

  return {
    type: 'image',
    href: srcMatch[1],
    alt: altMatch?.[1] ?? '',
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
  imageSources: ImageTokenLike[];
  footnoteOrder: Map<string, number>;
  footnoteDefs: Map<string, IrFootnoteDef>;
  nextFootnoteId: number;
  figureCounter: number;
  tableCounter: number;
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

          // Paired inline tag: <sub>, <sup>, <u>, <mark>, <kbd>
          if (!isClosing && ['sub', 'sup', 'u', 'mark', 'kbd'].includes(tag)) {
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
              else if (tag === 'kbd') {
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
        if (lang && /^(math|latex|katex)$/i.test(lang)) {
          blocks.push({ type: 'mathBlock', value: (node.value ?? '').trim() });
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

  const tree = processor.parse(markdown) as unknown as MdastNode;

  let frontmatter: IrFrontmatter = {};
  const rootChildren = tree.children ?? [];
  if (rootChildren.length > 0 && rootChildren[0].type === 'yaml' && rootChildren[0].value) {
    frontmatter = parseFrontmatterYaml(rootChildren[0].value, warnings);
  }

  const ctx: ParseContext = {
    options,
    htmlMode,
    warnings,
    bookmarks: new Map(),
    usedSlugs: new Set(),
    imageSources: [],
    footnoteOrder: new Map(),
    footnoteDefs: new Map(),
    nextFootnoteId: 1,
    figureCounter: 0,
    tableCounter: 0,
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
