import {
  AlignmentType,
  Bookmark,
  BorderStyle,
  CheckBox,
  Document,
  ExternalHyperlink,
  type FileChild,
  Footer,
  FootnoteReferenceRun,
  Header,
  HeadingLevel,
  ImageRun,
  InternalHyperlink,
  type IParagraphOptions,
  type IPropertiesOptions,
  type ISectionOptions,
  PageBreak,
  PageNumber,
  PageOrientation,
  Paragraph,
  type ParagraphChild,
  ShadingType,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TextRun,
  UnderlineType,
  VerticalAlign,
  WidthType,
} from 'docx';
import { buildCodeRuns } from './highlight';
import { parseImageTitleSize, scaleImageToFit } from './images';
import { renderMathToDocx } from './math';
import { getScriptProfile, isRtlText } from './scripts';
import { classes, createDocumentStyle, createNumberingConfig } from './styles';
import {
  getUsablePageDimensions,
  resolvePageDimensionsTwips,
  resolvePageMargins,
  resolveTheme,
} from './themes';
import type {
  AlertType,
  EmitterContextLike,
  IMarkdownTheme,
  IrBlock,
  IrDocument,
  IrImageInline,
  IrInline,
  MarkdownDocxOptions,
  MarkdownImageItem,
  PageSetupOptions,
  PaperMdWarning,
  TocOptions,
} from './types';

const HEADING_LEVELS: Record<number, (typeof HeadingLevel)[keyof typeof HeadingLevel]> = {
  1: HeadingLevel.HEADING_1,
  2: HeadingLevel.HEADING_2,
  3: HeadingLevel.HEADING_3,
  4: HeadingLevel.HEADING_4,
  5: HeadingLevel.HEADING_5,
  6: HeadingLevel.HEADING_6,
};

const HEADING_CLASSES: Record<number, string> = {
  1: classes.Heading1,
  2: classes.Heading2,
  3: classes.Heading3,
  4: classes.Heading4,
  5: classes.Heading5,
  6: classes.Heading6,
};

const ALERT_COLORS: Record<AlertType, { border: string; fill: string; title: string }> = {
  NOTE: { border: '0969DA', fill: 'EEF6FF', title: '0969DA' },
  TIP: { border: '1A7F37', fill: 'EDFBF0', title: '1A7F37' },
  IMPORTANT: { border: '8250DF', fill: 'F5F0FF', title: '8250DF' },
  WARNING: { border: '9A6700', fill: 'FFF8E5', title: '9A6700' },
  CAUTION: { border: 'CF222E', fill: 'FFF0F1', title: 'CF222E' },
};

function mapAlignment(align?: 'left' | 'center' | 'right' | 'justify' | null) {
  switch (align) {
    case 'left':
      return AlignmentType.LEFT;
    case 'center':
      return AlignmentType.CENTER;
    case 'right':
      return AlignmentType.RIGHT;
    case 'justify':
      return AlignmentType.JUSTIFIED;
    default:
      return undefined;
  }
}

interface InlineFormatState {
  bold?: boolean;
  italics?: boolean;
  strike?: boolean;
  underline?: boolean;
  highlight?: boolean;
  subScript?: boolean;
  superScript?: boolean;
  style?: string;
  color?: string;
  rtl?: boolean;
}

interface BlockEmitState {
  listLevel?: number;
  listType?: 'number' | 'bullet';
  listInstance?: number;
  task?: boolean;
  checked?: boolean;
  blockquote?: boolean;
  styleOverride?: string;
  footnote?: boolean;
}

export interface InternalEmitContext extends EmitterContextLike {
  ir: IrDocument;
  page?: PageSetupOptions;
  imageStore: Map<string, MarkdownImageItem | null>;
  diagramStore: Map<string, MarkdownImageItem | null>;
  listCounter: number;
  customBlockRenderers: Map<
    string,
    (block: IrBlock, ctx: EmitterContextLike) => FileChild | FileChild[] | false | null
  >;
  customInlineRenderers: Map<
    string,
    (inline: IrInline, ctx: EmitterContextLike) => ParagraphChild | ParagraphChild[] | false | null
  >;
  endnoteRefs: Map<number, number>;
  useEndnotes: boolean;
  docRtl: boolean;
}

function renderCheckbox(checked: boolean): CheckBox {
  return new CheckBox({
    checked,
    checkedState: { value: '2611', font: 'MS Gothic' },
    uncheckedState: { value: '2610', font: 'MS Gothic' },
  });
}

function renderImageInline(
  img: IrImageInline,
  ctx: InternalEmitContext,
): ParagraphChild | null {
  if (ctx.options.ignoreImage) return null;

  const resolved = ctx.imageStore.get(img.href);
  if (!resolved || !resolved.type) {
    return new TextRun({
      text: `[!${img.alt || 'image'}](${img.href})`,
      color: ctx.theme.link,
    });
  }

  const { width, height, title, isExplicitSize } = parseImageTitleSize(
    { title: img.title },
    resolved,
  );
  const imageDefaultSize = ctx.theme.imageDefaultSize ?? 'actual';
  const { maxWidthPx, maxHeightPx } = getUsablePageDimensions(ctx.theme, ctx.page);
  const finalSize = scaleImageToFit(
    width,
    height,
    imageDefaultSize,
    isExplicitSize,
    maxWidthPx,
    maxHeightPx,
  );

  return new ImageRun({
    type: resolved.type,
    data: resolved.data,
    transformation: {
      width: Math.max(1, finalSize.width),
      height: Math.max(1, finalSize.height),
    },
    altText: {
      title: title || img.alt || 'Image',
      description: img.alt || title || 'Embedded image',
      name: img.alt || 'Image',
    },
  });
}

function emitInlines(
  inlines: IrInline[],
  ctx: InternalEmitContext,
  fmt: InlineFormatState = {},
): ParagraphChild[] {
  const out: ParagraphChild[] = [];

  for (const node of inlines) {
    // Check custom inline renderer first
    const customFn = ctx.customInlineRenderers.get(
      node.type === 'customInline' ? node.customType : node.type,
    );
    if (customFn) {
      const rendered = customFn(node, ctx);
      if (rendered === false) continue;
      if (Array.isArray(rendered)) {
        out.push(...rendered);
        continue;
      }
      if (rendered) {
        out.push(rendered);
        continue;
      }
    }

    switch (node.type) {
      case 'text': {
        const lines = node.value.split('\n');
        lines.forEach((line, idx) => {
          out.push(
            new TextRun({
              text: line,
              style: fmt.style,
              bold: fmt.bold,
              italics: fmt.italics,
              strike: fmt.strike,
              underline: fmt.underline ? { type: UnderlineType.SINGLE } : undefined,
              shading: fmt.highlight ? { fill: 'FEF08A', type: ShadingType.CLEAR } : undefined,
              subScript: fmt.subScript,
              superScript: fmt.superScript,
              color: fmt.color,
              rightToLeft: fmt.rtl || isRtlText(line) || undefined,
              break: idx > 0 ? 1 : undefined,
            }),
          );
        });
        break;
      }

      case 'strong':
        out.push(
          ...emitInlines(node.children, ctx, {
            ...fmt,
            bold: true,
            style: fmt.style ?? classes.Strong,
          }),
        );
        break;

      case 'em':
        out.push(
          ...emitInlines(node.children, ctx, {
            ...fmt,
            italics: true,
            style: fmt.style ?? classes.Em,
          }),
        );
        break;

      case 'del':
        out.push(
          ...emitInlines(node.children, ctx, {
            ...fmt,
            strike: true,
            style: classes.Del,
            color: ctx.theme.del,
          }),
        );
        break;

      case 'underline':
        out.push(...emitInlines(node.children, ctx, { ...fmt, underline: true }));
        break;

      case 'mark':
        out.push(...emitInlines(node.children, ctx, { ...fmt, highlight: true }));
        break;

      case 'sub':
        out.push(...emitInlines(node.children, ctx, { ...fmt, subScript: true }));
        break;

      case 'sup':
        out.push(...emitInlines(node.children, ctx, { ...fmt, superScript: true }));
        break;

      case 'kbd':
        out.push(
          new TextRun({
            text: ` ${node.value} `,
            font: ctx.theme.codeFont || 'Courier New',
            size: Math.max(16, ((ctx.theme.bodySize ?? 12) - 1) * 2),
            bold: true,
            shading: { fill: 'E2E8F0', type: ShadingType.CLEAR },
          }),
        );
        break;

      case 'codespan':
        out.push(
          new TextRun({
            text: node.value,
            style: classes.Codespan,
            font: ctx.theme.codeFont || 'Courier New',
            color: ctx.theme.codespan,
            bold: fmt.bold,
            italics: fmt.italics,
          }),
        );
        break;

      case 'br':
        out.push(new TextRun({ text: '', break: 1 }));
        break;

      case 'link': {
        const linkChildren = emitInlines(node.children, ctx, {
          ...fmt,
          style: classes.Link,
          color: ctx.theme.link,
          underline: ctx.theme.linkUnderline,
        });
        if (node.isInternal && node.href.startsWith('#')) {
          const anchor = node.href.slice(1);
          out.push(
            new InternalHyperlink({
              anchor,
              children: linkChildren,
            }),
          );
        } else {
          out.push(
            new ExternalHyperlink({
              link: node.href,
              children: linkChildren,
            }),
          );
        }
        break;
      }

      case 'image': {
        const imgRun = renderImageInline(node, ctx);
        if (imgRun) out.push(imgRun);
        break;
      }

      case 'footnoteRef': {
        if (ctx.options.ignoreFootnote) break;
        if (ctx.useEndnotes) {
          out.push(
            new InternalHyperlink({
              anchor: `endnote-${node.id}`,
              children: [
                new TextRun({
                  text: `[${node.id}]`,
                  superScript: true,
                  color: ctx.theme.link,
                }),
              ],
            }),
          );
        } else {
          out.push(new FootnoteReferenceRun(node.id));
        }
        break;
      }

      case 'mathInline':
        out.push(renderMathToDocx(node.value, false, ctx.options.math, ctx.warn));
        break;

      case 'htmlInline':
        if (!ctx.options.ignoreHtml) {
          out.push(
            new TextRun({
              text: node.value,
              style: classes.Tag,
              font: ctx.theme.codeFont || 'Courier New',
              color: ctx.theme.tag,
            }),
          );
        }
        break;

      default:
        break;
    }
  }

  return out;
}

function estimateInlineWidth(inlines: IrInline[]): number {
  let len = 0;
  for (const n of inlines) {
    if (n.type === 'text' || n.type === 'codespan' || n.type === 'kbd' || n.type === 'mathInline') {
      len += n.value.length;
    } else if ('children' in n && Array.isArray(n.children)) {
      len += estimateInlineWidth(n.children);
    } else if (n.type === 'image') {
      len += 12;
    }
  }
  return len;
}

function computeTableColumnWidths(
  header: { children: IrInline[] }[],
  rows: { children: IrInline[] }[][],
  usableWidthTwips: number,
): number[] {
  const colCount = Math.max(1, header.length);
  const weights = new Array<number>(colCount).fill(6);

  header.forEach((cell, i) => {
    weights[i] = Math.max(weights[i], Math.min(48, estimateInlineWidth(cell.children) + 4));
  });
  for (const row of rows) {
    row.forEach((cell, i) => {
      if (i < colCount) {
        weights[i] = Math.max(weights[i], Math.min(48, estimateInlineWidth(cell.children) + 3));
      }
    });
  }

  const totalWeight = weights.reduce((a, b) => a + b, 0) || colCount;
  const minCol = Math.floor(usableWidthTwips / (colCount * 2.5));
  const rawWidths = weights.map((w) =>
    Math.max(minCol, Math.round((w / totalWeight) * usableWidthTwips)),
  );
  const sum = rawWidths.reduce((a, b) => a + b, 0);
  if (sum !== usableWidthTwips && rawWidths.length > 0) {
    rawWidths[rawWidths.length - 1] += usableWidthTwips - sum;
  }
  return rawWidths;
}

function emitTable(
  block: Extract<IrBlock, { type: 'table' }>,
  ctx: InternalEmitContext,
): FileChild[] {
  const out: FileChild[] = [];
  const { usableWidthTwips } = getUsablePageDimensions(
    ctx.theme,
    block.landscape ? { ...ctx.page, orientation: 'landscape' } : ctx.page,
  );

  const colWidths = computeTableColumnWidths(block.header, block.rows, usableWidthTwips);
  const borderSpec = {
    style: BorderStyle.SINGLE,
    size: 4,
    color: ctx.theme.border,
  };

  if (block.tableNumber != null || block.caption) {
    const label = block.tableNumber != null
      ? `Table ${block.tableNumber}${block.caption ? `: ${block.caption}` : ''}`
      : block.caption!;
    out.push(
      new Paragraph({
        style: classes.Caption,
        keepNext: true,
        children: [new TextRun({ text: label })],
      }),
    );
  }

  const totalColWidth = colWidths.reduce((a, b) => a + b, 0) || 1;
  const colPcts = colWidths.map((w) => Math.max(8, Math.round((w / totalColWidth) * 100)));
  const pctSum = colPcts.reduce((a, b) => a + b, 0);
  if (pctSum !== 100 && colPcts.length > 0) {
    colPcts[colPcts.length - 1] = Math.max(8, colPcts[colPcts.length - 1] + (100 - pctSum));
  }

  const table = new Table({
    style: classes.Table,
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: borderSpec,
      bottom: borderSpec,
      left: borderSpec,
      right: borderSpec,
      insideHorizontal: borderSpec,
      insideVertical: borderSpec,
    },
    rows: [
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: block.header.map((cell, ci) => {
          const cellAlign = mapAlignment(cell.align ?? block.align[ci]);
          return new TableCell({
            width: { size: colPcts[ci] ?? colPcts[0], type: WidthType.PERCENTAGE },
            verticalAlign: VerticalAlign.CENTER,
            shading: { fill: ctx.theme.tableHeaderBackground, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 100, right: 100 },
            children: [
              new Paragraph({
                style: classes.TableHeader,
                alignment: cellAlign,
                bidirectional: ctx.docRtl || undefined,
                children: emitInlines(cell.children, ctx, { bold: true }),
              }),
            ],
          });
        }),
      }),
      ...block.rows.map((row, rowIdx) => {
        const bandedFill =
          rowIdx % 2 === 1 && ctx.theme.tableBandedRowBackground
            ? ctx.theme.tableBandedRowBackground
            : undefined;
        return new TableRow({
          cantSplit: true,
          children: block.header.map((_, ci) => {
            const cell = row[ci] ?? { children: [], align: block.align[ci] ?? null };
            const cellAlign = mapAlignment(cell.align ?? block.align[ci]);
            return new TableCell({
              width: { size: colPcts[ci] ?? colPcts[0], type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.CENTER,
              shading: bandedFill ? { fill: bandedFill, type: ShadingType.CLEAR } : undefined,
              margins: { top: 70, bottom: 70, left: 100, right: 100 },
              children: [
                new Paragraph({
                  style: classes.TableCell,
                  alignment: cellAlign,
                  bidirectional: ctx.docRtl || undefined,
                  children: emitInlines(cell.children, ctx, {}),
                }),
              ],
            });
          }),
        });
      }),
    ],
  });

  out.push(table);
  return out;
}

function emitAlert(
  block: Extract<IrBlock, { type: 'alert' }>,
  ctx: InternalEmitContext,
): FileChild {
  const palette = ALERT_COLORS[block.alertType] ?? ALERT_COLORS.NOTE;
  const innerParagraphs = emitBlocks(block.children, ctx, {});

  const titleParagraph = new Paragraph({
    spacing: { before: 40, after: 80 },
    children: [
      new TextRun({
        text: block.title,
        bold: true,
        color: palette.title,
      }),
    ],
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: palette.border },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: palette.border },
      right: { style: BorderStyle.SINGLE, size: 4, color: palette.border },
      left: { style: BorderStyle.SINGLE, size: 18, color: palette.border },
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'auto' },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'auto' },
    },
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            shading: { fill: palette.fill, type: ShadingType.CLEAR },
            margins: { top: 120, bottom: 120, left: 180, right: 160 },
            children: [
              titleParagraph,
              ...innerParagraphs.filter(
                (c): c is Paragraph | Table => c instanceof Paragraph || c instanceof Table,
              ),
            ],
          }),
        ],
      }),
    ],
  });
}

function emitBlocks(
  blocks: IrBlock[],
  ctx: InternalEmitContext,
  state: BlockEmitState = {},
): FileChild[] {
  const out: FileChild[] = [];

  for (const block of blocks) {
    // Check custom block renderer first
    const customFn = ctx.customBlockRenderers.get(
      block.type === 'custom' ? block.customType : block.type,
    );
    if (customFn) {
      const rendered = customFn(block, ctx);
      if (rendered === false) continue;
      if (Array.isArray(rendered)) {
        out.push(...rendered);
        continue;
      }
      if (rendered) {
        out.push(rendered);
        continue;
      }
    }

    switch (block.type) {
      case 'space':
        if (!ctx.theme.collapseEmptyLines) {
          out.push(new Paragraph({ text: '', style: classes.Space }));
        }
        break;

      case 'heading': {
        const inlineChildren = emitInlines(block.children, ctx, {
          rtl: block.dir === 'rtl' || ctx.docRtl,
        });
        out.push(
          new Paragraph({
            heading: HEADING_LEVELS[block.depth] ?? HeadingLevel.HEADING_6,
            style: HEADING_CLASSES[block.depth] ?? classes.Heading6,
            bidirectional: block.dir === 'rtl' || ctx.docRtl || undefined,
            children: [
              new Bookmark({
                id: block.slug,
                children: inlineChildren,
              }),
            ],
          }),
        );
        break;
      }

      case 'paragraph': {
        let alignment = mapAlignment(block.align);
        // Standalone image honors theme.imageHorizontalAlign
        if (!alignment && block.children.length === 1 && block.children[0].type === 'image') {
          alignment = mapAlignment(ctx.theme.imageHorizontalAlign);
        }

        const isList = state.listLevel != null;
        const rtl = block.dir === 'rtl' || ctx.docRtl;
        const children = emitInlines(block.children, ctx, { rtl });

        if (state.task) {
          children.unshift(renderCheckbox(!!state.checked), new TextRun({ text: ' ' }));
        }

        const paraOpts: IParagraphOptions = {
          style: state.styleOverride ?? (isList ? classes.ListItem : classes.Paragraph),
          alignment,
          bidirectional: rtl || undefined,
          bullet:
            isList && state.listType === 'bullet' && !state.task
              ? { level: Math.min(state.listLevel!, 8) }
              : undefined,
          numbering:
            isList && state.listType === 'number'
              ? {
                  level: Math.min(state.listLevel!, 8),
                  reference: 'numbering-points',
                  instance: state.listInstance,
                }
              : undefined,
          children,
        };

        out.push(new Paragraph(paraOpts));
        break;
      }

      case 'code': {
        const runs = buildCodeRuns(
          block.value,
          block.lang,
          ctx.theme,
          ctx.options.codeHighlight,
          block.lineNumbers,
        );
        out.push(
          new Paragraph({
            style: classes.Code,
            children: runs,
          }),
        );
        break;
      }

      case 'diagram': {
        const rendered = ctx.diagramStore.get(block.id);
        if (rendered && rendered.type) {
          const { maxWidthPx, maxHeightPx } = getUsablePageDimensions(ctx.theme, ctx.page);
          const finalSize = scaleImageToFit(
            rendered.width,
            rendered.height,
            'auto',
            false,
            maxWidthPx,
            Math.round(maxHeightPx * 0.85),
          );
          out.push(
            new Paragraph({
              alignment: mapAlignment(ctx.theme.imageHorizontalAlign) ?? AlignmentType.CENTER,
              spacing: { before: 120, after: 160 },
              children: [
                new ImageRun({
                  type: rendered.type,
                  data: rendered.data,
                  transformation: {
                    width: Math.max(1, finalSize.width),
                    height: Math.max(1, finalSize.height),
                  },
                  altText: {
                    title: `${block.format} diagram`,
                    description: `Rendered ${block.format} diagram`,
                    name: block.id,
                  },
                }),
              ],
            }),
          );
        } else {
          // Graceful fallback: preserve diagram source in a styled monospaced code block
          const runs = buildCodeRuns(
            block.value,
            block.format === 'graphviz' ? 'dot' : block.format,
            ctx.theme,
            ctx.options.codeHighlight,
            false,
          );
          out.push(
            new Paragraph({
              style: classes.Code,
              children: runs,
            }),
          );
        }
        break;
      }

      case 'mathBlock': {
        const mathNode = renderMathToDocx(block.value, true, ctx.options.math, ctx.warn);
        out.push(
          new Paragraph({
            style: classes.Paragraph,
            alignment: AlignmentType.CENTER,
            children: [mathNode],
          }),
        );
        break;
      }

      case 'blockquote': {
        out.push(
          ...emitBlocks(block.children, ctx, {
            blockquote: true,
            styleOverride: classes.Blockquote,
          }),
        );
        break;
      }

      case 'alert': {
        out.push(emitAlert(block, ctx));
        break;
      }

      case 'list': {
        const level = state.listLevel != null ? state.listLevel + 1 : 0;
        let instance: number | undefined;
        if (block.ordered) {
          if (state.listInstance != null) {
            instance = state.listInstance;
          } else {
            ctx.listCounter += 1;
            instance = ctx.listCounter;
          }
        }
        for (const item of block.items) {
          const isTask = typeof item.checked === 'boolean';
          let firstParaConsumed = false;
          for (const child of item.children) {
            if (!firstParaConsumed && child.type === 'paragraph') {
              firstParaConsumed = true;
              out.push(
                ...emitBlocks([child], ctx, {
                  listLevel: level,
                  listType: block.ordered ? 'number' : 'bullet',
                  listInstance: instance,
                  task: isTask,
                  checked: !!item.checked,
                  styleOverride: classes.ListItem,
                }),
              );
            } else if (child.type === 'list') {
              out.push(
                ...emitBlocks([child], ctx, {
                  listLevel: level,
                  listInstance: instance,
                }),
              );
            } else {
              out.push(...emitBlocks([child], ctx, {}));
            }
          }
        }
        break;
      }

      case 'table': {
        out.push(...emitTable(block, ctx));
        break;
      }

      case 'hr': {
        out.push(
          new Paragraph({
            text: '',
            thematicBreak: true,
            style: classes.Hr,
          }),
        );
        break;
      }

      case 'pagebreak': {
        out.push(new Paragraph({ children: [new PageBreak()] }));
        break;
      }

      case 'htmlBlock': {
        if (!ctx.options.ignoreHtml) {
          out.push(
            new Paragraph({
              style: classes.Html,
              children: [
                new TextRun({
                  text: block.value,
                  font: ctx.theme.codeFont || 'Courier New',
                  color: ctx.theme.html,
                }),
              ],
            }),
          );
        }
        break;
      }

      case 'details': {
        out.push(
          new Paragraph({
            style: classes.Paragraph,
            keepNext: true,
            children: [
              new TextRun({ text: '▸ ', bold: true, color: ctx.theme.heading2 }),
              new TextRun({ text: block.summary, bold: true }),
            ],
          }),
        );
        out.push(
          ...emitBlocks(block.children, ctx, {
            styleOverride: classes.Blockquote,
          }),
        );
        break;
      }

      case 'definitionList': {
        for (const item of block.items) {
          out.push(
            new Paragraph({
              style: classes.DefinitionTerm,
              children: emitInlines(item.term, ctx, { bold: true }),
            }),
          );
          for (const def of item.definitions) {
            out.push(
              new Paragraph({
                style: classes.DefinitionDesc,
                children: emitInlines(def, ctx, {}),
              }),
            );
          }
        }
        break;
      }

      case 'figure': {
        const imgRun = renderImageInline(block.image, ctx);
        if (imgRun) {
          out.push(
            new Paragraph({
              alignment: mapAlignment(ctx.theme.imageHorizontalAlign) ?? AlignmentType.CENTER,
              keepNext: true,
              children: [imgRun],
            }),
          );
        }
        const label =
          block.figureNumber != null
            ? `Figure ${block.figureNumber}: ${block.caption}`
            : block.caption;
        out.push(
          new Paragraph({
            style: classes.Caption,
            children: [new TextRun({ text: label })],
          }),
        );
        break;
      }

      case 'landscapeSection': {
        // Handled at section splitting level; fallback emits inline if nested
        out.push(...emitBlocks(block.blocks, ctx, state));
        break;
      }

      default:
        break;
    }
  }

  return out;
}

// ============================================================
// Headers, Footers, TOC, Frontmatter Cover Block, Multi-Section
// ============================================================

function buildHeaderFooterParagraph(
  cfg: { left?: string; center?: string; right?: string; pageNumbers?: boolean | 'x-of-y' | 'x' },
  theme: IMarkdownTheme,
): Paragraph {
  const children: ParagraphChild[] = [];
  const mutedColor = theme.blockquote || '666666';
  const size = Math.max(16, ((theme.bodySize ?? 12) - 2) * 2);

  const parts: string[] = [];
  if (cfg.left) parts.push(cfg.left);
  if (cfg.center) parts.push(cfg.center);
  if (cfg.right) parts.push(cfg.right);

  if (parts.length > 0) {
    children.push(
      new TextRun({
        text: parts.join('   ·   '),
        size,
        color: mutedColor,
      }),
    );
  }

  if (cfg.pageNumbers) {
    if (children.length > 0) {
      children.push(new TextRun({ text: '   ·   ', size, color: mutedColor }));
    }
    if (cfg.pageNumbers === 'x') {
      children.push(
        new TextRun({ text: 'Page ', size, color: mutedColor }),
        new TextRun({ children: [PageNumber.CURRENT], size, color: mutedColor }),
      );
    } else {
      children.push(
        new TextRun({ text: 'Page ', size, color: mutedColor }),
        new TextRun({ children: [PageNumber.CURRENT], size, color: mutedColor }),
        new TextRun({ text: ' of ', size, color: mutedColor }),
        new TextRun({ children: [PageNumber.TOTAL_PAGES], size, color: mutedColor }),
      );
    }
  }

  const alignment =
    cfg.right && !cfg.left && !cfg.center
      ? AlignmentType.RIGHT
      : cfg.left && !cfg.center && !cfg.right && !cfg.pageNumbers
        ? AlignmentType.LEFT
        : AlignmentType.CENTER;

  return new Paragraph({ alignment, children });
}

function buildSectionProperties(
  theme: IMarkdownTheme,
  page?: PageSetupOptions,
  forceLandscape = false,
): ISectionOptions['properties'] {
  const effectivePage: PageSetupOptions | undefined = forceLandscape
    ? { ...page, orientation: 'landscape' }
    : page;

  const margins = resolvePageMargins(theme);
  const hasExplicitPage =
    !!effectivePage &&
    (effectivePage.size != null ||
      effectivePage.orientation != null ||
      effectivePage.width != null ||
      effectivePage.height != null);

  const dims = hasExplicitPage ? resolvePageDimensionsTwips(effectivePage) : null;
  const hasPageObj = !!margins || !!dims;

  if (!hasPageObj && !page?.differentFirstPage) {
    return undefined;
  }

  return {
    ...(hasPageObj
      ? {
          page: {
            ...(margins ? { margin: margins } : {}),
            ...(dims
              ? {
                  size: {
                    width: dims.width,
                    height: dims.height,
                    orientation:
                      dims.orientation === 'landscape'
                        ? PageOrientation.LANDSCAPE
                        : PageOrientation.PORTRAIT,
                  },
                }
              : {}),
          },
        }
      : {}),
    ...(page?.differentFirstPage ? { titlePage: true } : {}),
  };
}

function buildHeadersAndFooters(theme: IMarkdownTheme, page?: PageSetupOptions) {
  const defaultHeader = page?.header
    ? new Header({
        children: [
          buildHeaderFooterParagraph(
            {
              left: page.header.left,
              center: page.header.center,
              right: page.header.right,
              pageNumbers: page.header.showPageNumbers ? 'x-of-y' : false,
            },
            theme,
          ),
        ],
      })
    : undefined;

  const firstHeader =
    page?.header && page.differentFirstPage && page.header.firstPage !== undefined
      ? new Header({
          children: [buildHeaderFooterParagraph({ center: page.header.firstPage }, theme)],
        })
      : undefined;

  const defaultFooter = page?.footer
    ? new Footer({
        children: [buildHeaderFooterParagraph(page.footer, theme)],
      })
    : undefined;

  const firstFooter =
    page?.footer && page.differentFirstPage && page.footer.firstPage !== undefined
      ? new Footer({
          children: [buildHeaderFooterParagraph({ center: page.footer.firstPage }, theme)],
        })
      : undefined;

  const headers: ISectionOptions['headers'] =
    defaultHeader || firstHeader
      ? {
          ...(defaultHeader ? { default: defaultHeader } : {}),
          ...(firstHeader ? { first: firstHeader } : {}),
        }
      : undefined;

  const footers: ISectionOptions['footers'] =
    defaultFooter || firstFooter
      ? {
          ...(defaultFooter ? { default: defaultFooter } : {}),
          ...(firstFooter ? { first: firstFooter } : {}),
        }
      : undefined;

  return { headers, footers };
}

/**
 * Emit a complete docx `Document` from an `IrDocument` + resolved images.
 */
export function emitDocumentFromIr(
  ir: IrDocument,
  options: MarkdownDocxOptions,
  imageStore: Map<string, MarkdownImageItem | null>,
  customBlockRenderers: InternalEmitContext['customBlockRenderers'],
  customInlineRenderers: InternalEmitContext['customInlineRenderers'],
  docOverrides?: Omit<IPropertiesOptions, 'sections'>,
  diagramStore: Map<string, MarkdownImageItem | null> = new Map(),
): Document {
  // Merge frontmatter overrides with explicit options (explicit options take precedence)
  const effectivePreset = options.preset ?? ir.frontmatter.preset ?? 'default';
  const effectiveTheme = resolveTheme(
    { ...(ir.frontmatter.theme ?? {}), ...(options.theme ?? {}) },
    effectivePreset,
  );
  const effectivePage: PageSetupOptions | undefined =
    ir.frontmatter.page || options.page
      ? { ...(ir.frontmatter.page ?? {}), ...(options.page ?? {}) }
      : undefined;

  const tocRaw = options.toc ?? ir.frontmatter.toc;
  const tocOpts: TocOptions | null =
    tocRaw === true
      ? { enabled: true, title: 'Table of Contents', maxDepth: 3, updateOnOpen: true }
      : tocRaw && typeof tocRaw === 'object' && tocRaw.enabled !== false
        ? {
            enabled: true,
            title: tocRaw.title ?? 'Table of Contents',
            maxDepth: tocRaw.maxDepth ?? 3,
            updateOnOpen: tocRaw.updateOnOpen ?? true,
            pageBreakAfter: tocRaw.pageBreakAfter ?? false,
          }
        : null;

  const scriptProfile = getScriptProfile(
    '',
    options.lang ?? ir.frontmatter.lang ?? ir.detectedLang,
  );
  const useEndnotes = options.footnoteMode === 'endnotes';

  const warn = (w: PaperMdWarning) => {
    ir.warnings.push(w);
    options.onWarning?.(w);
  };

  const ctx: InternalEmitContext = {
    ir,
    options,
    theme: effectiveTheme,
    page: effectivePage,
    imageStore,
    diagramStore,
    listCounter: 0,
    customBlockRenderers,
    customInlineRenderers,
    endnoteRefs: new Map(),
    useEndnotes,
    docRtl: ir.detectedDir === 'rtl',
    warn,
  };

  // Leading frontmatter title/subtitle/author/date header block
  const leadingBlocks: FileChild[] = [];
  if (ir.frontmatter.title) {
    leadingBlocks.push(
      new Paragraph({
        heading: HeadingLevel.TITLE,
        style: classes.Title,
        bidirectional: ctx.docRtl || undefined,
        children: [new TextRun({ text: ir.frontmatter.title })],
      }),
    );
  }
  if (ir.frontmatter.subtitle) {
    leadingBlocks.push(
      new Paragraph({
        style: classes.Subtitle,
        bidirectional: ctx.docRtl || undefined,
        children: [new TextRun({ text: ir.frontmatter.subtitle })],
      }),
    );
  }
  if (ir.frontmatter.author || ir.frontmatter.date) {
    const metaLine = [ir.frontmatter.author, ir.frontmatter.date].filter(Boolean).join('  ·  ');
    leadingBlocks.push(
      new Paragraph({
        style: classes.Paragraph,
        spacing: { before: 40, after: 200 },
        children: [
          new TextRun({
            text: metaLine,
            color: effectiveTheme.blockquote,
            size: Math.max(18, ((effectiveTheme.bodySize ?? 12) - 1) * 2),
          }),
        ],
      }),
    );
  }

  // Native Word TOC field
  if (tocOpts?.enabled) {
    const depth = Math.min(6, Math.max(1, tocOpts.maxDepth ?? 3));
    leadingBlocks.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        style: classes.Heading1,
        children: [new TextRun({ text: tocOpts.title ?? 'Table of Contents' })],
      }),
      new TableOfContents(tocOpts.title ?? 'Table of Contents', {
        hyperlink: true,
        headingStyleRange: `1-${depth}`,
      }),
    );
    if (tocOpts.pageBreakAfter) {
      leadingBlocks.push(new Paragraph({ children: [new PageBreak()] }));
    }
  }

  // Partition IR blocks into normal vs landscape sections (wide tables or <!-- landscape-start -->)
  const segments: Array<{ landscape: boolean; blocks: IrBlock[] }> = [];
  for (const b of ir.blocks) {
    if (b.type === 'landscapeSection') {
      segments.push({ landscape: true, blocks: b.blocks });
    } else if (b.type === 'table' && b.landscape) {
      segments.push({ landscape: true, blocks: [b] });
    } else {
      const last = segments[segments.length - 1];
      if (last && !last.landscape) {
        last.blocks.push(b);
      } else {
        segments.push({ landscape: false, blocks: [b] });
      }
    }
  }

  if (segments.length === 0) {
    segments.push({ landscape: false, blocks: [] });
  }

  // Build native footnotes map OR append endnotes section
  const footnotesMap: Record<string, { children: Paragraph[] }> = {};
  const trailingEndnotes: FileChild[] = [];

  if (!options.ignoreFootnote && ir.footnotes.length > 0) {
    if (useEndnotes) {
      trailingEndnotes.push(
        new Paragraph({
          text: '',
          thematicBreak: true,
          style: classes.Hr,
        }),
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          style: classes.Heading2,
          children: [new TextRun({ text: 'Endnotes' })],
        }),
      );
      for (const fn of ir.footnotes) {
        const fnChildren = emitBlocks(fn.blocks, ctx, { styleOverride: classes.Footnote });
        trailingEndnotes.push(
          new Paragraph({
            style: classes.Footnote,
            children: [
              new Bookmark({
                id: `endnote-${fn.id}`,
                children: [new TextRun({ text: `[${fn.id}] `, bold: true })],
              }),
            ],
          }),
          ...fnChildren,
        );
      }
    } else {
      for (const fn of ir.footnotes) {
        const rendered = emitBlocks(fn.blocks, ctx, {
          footnote: true,
          styleOverride: classes.Footnote,
        });
        const paras = rendered.filter((c): c is Paragraph => c instanceof Paragraph);
        footnotesMap[String(fn.id)] = {
          children: paras.length > 0 ? paras : [new Paragraph({ text: '' })],
        };
      }
    }
  }

  const { headers, footers } = buildHeadersAndFooters(effectiveTheme, effectivePage);

  const sections: ISectionOptions[] = segments.map((seg, idx) => {
    const children: FileChild[] = [];
    if (idx === 0 && leadingBlocks.length > 0) {
      children.push(...leadingBlocks);
    }
    children.push(...emitBlocks(seg.blocks, ctx, {}));
    if (idx === segments.length - 1 && trailingEndnotes.length > 0) {
      children.push(...trailingEndnotes);
    }
    return {
      properties: buildSectionProperties(effectiveTheme, effectivePage, seg.landscape),
      headers,
      footers,
      children,
    };
  });

  const mergedDocProps: Omit<IPropertiesOptions, 'sections'> = {
    title: ir.frontmatter.title,
    creator: ir.frontmatter.author,
    description: ir.frontmatter.description,
    ...options.document,
    ...docOverrides,
  };

  return new Document({
    numbering: createNumberingConfig(),
    styles: createDocumentStyle({
      theme: effectiveTheme,
      preset: effectivePreset,
      scriptProfile,
    }),
    features: tocOpts?.updateOnOpen ? { updateFields: true } : undefined,
    ...mergedDocProps,
    footnotes: Object.keys(footnotesMap).length > 0 ? footnotesMap : undefined,
    sections,
  });
}
