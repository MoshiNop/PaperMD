import {
  AlignmentType,
  Bookmark,
  BorderStyle,
  BuilderElement,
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
  Run,
  ShadingType,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TabStopType,
  TextRun,
  UnderlineType,
  VerticalAlign,
  WidthType,
  XmlAttributeComponent,
  XmlComponent,
} from 'docx';
import { buildCodeRuns } from './highlight';
import { createFallbackPngBytes, parseImageTitleSize, scaleImageToFit } from './images';
import { renderMathToDocx } from './math';
import {
  buildFontObject,
  getScriptProfile,
  hasRtlCharacters,
  sanitizeXmlText,
  type ScriptProfile,
} from './scripts';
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
  IrFrontmatter,
  IrImageInline,
  IrInline,
  IrTableCell,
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
  listNumberingRef?: string;
  forceNewListInstance?: boolean;
  task?: boolean;
  checked?: boolean;
  indentLeft?: number;
  keepNext?: boolean;
  blockquote?: boolean;
  styleOverride?: string;
  footnote?: boolean;
}

export interface InternalEmitContext extends EmitterContextLike {
  ir: IrDocument;
  page?: PageSetupOptions;
  scriptProfile: ScriptProfile;
  codeFont: NonNullable<ReturnType<typeof buildFontObject>> | string;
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

class FieldCharRun extends Run {
  public constructor(fieldCharType: 'begin' | 'separate' | 'end') {
    super({});
    this.root.push(
      new BuilderElement({
        name: 'w:fldChar',
        attributes: {
          type: { key: 'w:fldCharType', value: fieldCharType },
        },
      }),
    );
  }
}

class InstrTextAttributes extends XmlAttributeComponent<{ readonly space: string }> {
  protected readonly xmlKeys = { space: 'xml:space' };
}

class InstrTextElement extends XmlComponent {
  public constructor(instruction: string) {
    super('w:instrText');
    this.root.push(new InstrTextAttributes({ space: 'preserve' }));
    this.root.push(instruction);
  }
}

class FieldInstructionRun extends Run {
  public constructor(instruction: string) {
    super({});
    this.root.push(new InstrTextElement(instruction));
  }
}

function buildSeqFieldRuns(identifier: 'Table' | 'Figure', value: number): ParagraphChild[] {
  return [
    new FieldCharRun('begin'),
    new FieldInstructionRun(`SEQ ${identifier} \\* ARABIC`),
    new FieldCharRun('separate'),
    new TextRun({ text: String(value) }),
    new FieldCharRun('end'),
  ];
}

function renderCheckbox(checked: boolean): CheckBox {
  return new CheckBox({
    checked,
    checkedState: { value: '2611', font: 'MS Gothic' },
    uncheckedState: { value: '2610', font: 'MS Gothic' },
  });
}

function normalizeSvgData(data: Uint8Array | ArrayBuffer | string): Uint8Array | ArrayBuffer | string {
  if (typeof data === 'string' && data.trimStart().startsWith('<')) {
    return new TextEncoder().encode(data);
  }
  return data;
}

function renderImageInline(
  img: IrImageInline,
  ctx: InternalEmitContext,
): ParagraphChild | null {
  if (ctx.options.ignoreImage) return null;

  const resolved = ctx.imageStore.get(img.href);
  if (!resolved || !resolved.type) {
    return new TextRun({
      text: sanitizeXmlText(`[!${img.alt || 'image'}](${img.href})`),
      color: ctx.theme.link,
    });
  }

  const { maxWidthPx, maxHeightPx } = getUsablePageDimensions(ctx.theme, ctx.page);
  const { width, height, title, isExplicitSize } = parseImageTitleSize(
    { title: img.title, width: img.width, height: img.height },
    resolved,
    maxWidthPx,
    maxHeightPx,
  );
  const imageDefaultSize = ctx.theme.imageDefaultSize ?? 'auto';
  const finalSize = scaleImageToFit(
    width,
    height,
    imageDefaultSize,
    isExplicitSize,
    maxWidthPx,
    maxHeightPx,
  );

  const altText = {
    title: sanitizeXmlText(title || img.alt || 'Image'),
    description: sanitizeXmlText(img.alt || title || 'Embedded image'),
    name: sanitizeXmlText(img.alt || 'Image'),
  };
  const transformation = {
    width: Math.max(1, finalSize.width),
    height: Math.max(1, finalSize.height),
  };

  if (resolved.type === 'svg') {
    return new ImageRun({
      type: 'svg',
      data: normalizeSvgData(resolved.data),
      fallback: {
        type: 'png',
        data: resolved.fallbackPng ?? createFallbackPngBytes(),
      },
      transformation,
      altText,
    });
  }

  return new ImageRun({
    type: resolved.type,
    data: resolved.data,
    transformation,
    altText,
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
        const cleanVal = sanitizeXmlText(node.value);
        const lines = cleanVal.split('\n');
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
              rightToLeft: fmt.rtl || hasRtlCharacters(line) || undefined,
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
            style: fmt.style ?? classes.Del,
            color: fmt.color ?? ctx.theme.del,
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

      case 'kbd': {
        const cleanKbd = sanitizeXmlText(node.value);
        out.push(
          new TextRun({
            text: ` ${cleanKbd} `,
            font: ctx.codeFont,
            size: Math.max(16, ((ctx.theme.bodySize ?? 12) - 1) * 2),
            bold: true,
            italics: fmt.italics,
            strike: fmt.strike,
            underline: fmt.underline ? { type: UnderlineType.SINGLE } : undefined,
            subScript: fmt.subScript,
            superScript: fmt.superScript,
            color: fmt.color,
            rightToLeft: fmt.rtl || hasRtlCharacters(cleanKbd) || undefined,
            shading: { fill: fmt.highlight ? 'FEF08A' : 'E2E8F0', type: ShadingType.CLEAR },
          }),
        );
        break;
      }

      case 'codespan': {
        const cleanCode = sanitizeXmlText(node.value);
        out.push(
          new TextRun({
            text: cleanCode,
            style: fmt.style ?? classes.Codespan,
            font: ctx.codeFont,
            color: fmt.color ?? ctx.theme.codespan,
            bold: fmt.bold,
            italics: fmt.italics,
            strike: fmt.strike,
            underline: fmt.underline ? { type: UnderlineType.SINGLE } : undefined,
            subScript: fmt.subScript,
            superScript: fmt.superScript,
            rightToLeft: fmt.rtl || hasRtlCharacters(cleanCode) || undefined,
            shading: fmt.highlight ? { fill: 'FEF08A', type: ShadingType.CLEAR } : undefined,
          }),
        );
        break;
      }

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
          let anchor = node.href.slice(1);
          try {
            anchor = decodeURIComponent(anchor);
          } catch {
            // Keep raw anchor if percent-encoding is malformed
          }
          out.push(
            new InternalHyperlink({
              anchor: sanitizeXmlText(anchor),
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

      case 'htmlInline': {
        if (!ctx.options.ignoreHtml) {
          const cleanHtml = sanitizeXmlText(node.value);
          out.push(
            new TextRun({
              text: cleanHtml,
              style: classes.Tag,
              font: ctx.codeFont,
              color: ctx.theme.tag,
              rightToLeft: fmt.rtl || hasRtlCharacters(cleanHtml) || undefined,
            }),
          );
        }
        break;
      }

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

function measureInlineTextLength(inlines: IrInline[]): number {
  let len = 0;
  for (const n of inlines) {
    if (
      n.type === 'text' ||
      n.type === 'codespan' ||
      n.type === 'kbd' ||
      n.type === 'mathInline' ||
      n.type === 'htmlInline'
    ) {
      len += n.value.length;
    } else if ('children' in n && Array.isArray(n.children)) {
      len += measureInlineTextLength(n.children);
    }
  }
  return len;
}

function sumColSpan(cells: IrTableCell[]): number {
  let total = 0;
  for (const cell of cells) {
    total += Math.max(1, cell.colSpan ?? 1);
  }
  return total;
}

function computeTableColumnWidths(
  header: IrTableCell[],
  rows: IrTableCell[][],
  colCount: number,
  usableWidthTwips: number,
): number[] {
  const weights = new Array<number>(colCount).fill(6);

  const applyRowWeights = (cells: IrTableCell[], pad: number) => {
    let colIdx = 0;
    for (const cell of cells) {
      if (colIdx >= colCount) break;
      const span = Math.max(1, Math.min(colCount - colIdx, cell.colSpan ?? 1));
      const perColWeight = Math.min(48, Math.ceil((estimateInlineWidth(cell.children) + pad) / span));
      for (let s = 0; s < span; s++) {
        weights[colIdx + s] = Math.max(weights[colIdx + s], perColWeight);
      }
      colIdx += span;
    }
  };

  if (header.length > 0) {
    applyRowWeights(header, 4);
  }
  for (const row of rows) {
    applyRowWeights(row, 3);
  }

  const totalWeight = weights.reduce((a, b) => a + b, 0) || colCount;
  const minCol = Math.max(1, Math.floor(usableWidthTwips / (colCount * 2.5)));
  const rawWidths = weights.map((w) =>
    Math.max(minCol, Math.round((w / totalWeight) * usableWidthTwips)),
  );
  const sum = rawWidths.reduce((a, b) => a + b, 0);
  if (sum !== usableWidthTwips && rawWidths.length > 0) {
    rawWidths[rawWidths.length - 1] = Math.max(1, rawWidths[rawWidths.length - 1] + (usableWidthTwips - sum));
  }
  return rawWidths;
}

/**
 * Constrained Hamilton / largest-remainder allocation so `colPcts` ALWAYS sums to exact `100`
 * and every column has at least `minPct = Math.max(1, Math.min(8, Math.floor(100 / colCount)))`.
 */
function computeColumnPercentages(colWidths: number[]): number[] {
  const colCount = colWidths.length;
  if (colCount === 0) return [];
  if (colCount === 1) return [100];

  const minPct = colCount > 100 ? 0 : Math.max(1, Math.min(8, Math.floor(100 / colCount)));
  const quotas = new Array<number>(colCount).fill(0);
  const fixed = new Array<boolean>(colCount).fill(false);

  let remainingBudget = 100;
  let unfixedIndices = colWidths.map((_, i) => i);

  while (unfixedIndices.length > 0) {
    const unfixedTotalWidth =
      unfixedIndices.reduce((acc, i) => acc + Math.max(1, colWidths[i]), 0) ||
      unfixedIndices.length;

    let clampedAny = false;
    for (const i of unfixedIndices) {
      const share = (Math.max(1, colWidths[i]) / unfixedTotalWidth) * remainingBudget;
      if (share < minPct) {
        quotas[i] = minPct;
        fixed[i] = true;
        remainingBudget -= minPct;
        clampedAny = true;
      } else {
        quotas[i] = share;
      }
    }

    if (!clampedAny) break;
    unfixedIndices = unfixedIndices.filter((i) => !fixed[i]);
  }

  const floors = quotas.map((q) => Math.max(minPct, Math.floor(q + 1e-9)));
  let remainder = 100 - floors.reduce((a, b) => a + b, 0);

  if (remainder > 0) {
    const order = quotas
      .map((q, i) => ({ i, frac: q - floors[i] }))
      .sort((a, b) => b.frac - a.frac || a.i - b.i);
    for (let k = 0; k < remainder && k < order.length; k++) {
      floors[order[k].i] += 1;
    }
  } else if (remainder < 0) {
    // Defensive guard against floating-point drift
    const order = quotas
      .map((_, i) => i)
      .filter((i) => floors[i] > minPct)
      .sort((a, b) => floors[b] - floors[a] || b - a);
    let idx = 0;
    while (remainder < 0 && order.length > 0) {
      const col = order[idx % order.length];
      if (floors[col] > minPct) {
        floors[col] -= 1;
        remainder += 1;
      }
      idx += 1;
      if (idx > colCount * 4) break;
    }
  }

  return floors;
}

function emitTable(
  block: Extract<IrBlock, { type: 'table' }>,
  ctx: InternalEmitContext,
  indentLeft?: number,
): FileChild[] {
  const out: FileChild[] = [];
  const { usableWidthTwips } = getUsablePageDimensions(
    ctx.theme,
    block.landscape ? { ...ctx.page, orientation: 'landscape' } : ctx.page,
  );

  const hasHeader = block.hasHeader !== false && block.header.length > 0;
  const colCount = Math.max(
    1,
    hasHeader ? sumColSpan(block.header) : 0,
    ...block.rows.map(sumColSpan),
  );
  const colWidths = computeTableColumnWidths(
    hasHeader ? block.header : [],
    block.rows,
    colCount,
    usableWidthTwips,
  );
  const colPcts = computeColumnPercentages(colWidths);

  const borderSpec = {
    style: BorderStyle.SINGLE,
    size: 4,
    color: ctx.theme.border,
  };

  if (block.tableNumber != null || block.caption) {
    const captionChildren: ParagraphChild[] = [];
    if (block.tableNumber != null) {
      captionChildren.push(
        new TextRun({ text: 'Table ' }),
        ...buildSeqFieldRuns('Table', block.tableNumber),
      );
      if (block.caption) {
        captionChildren.push(new TextRun({ text: `: ${sanitizeXmlText(block.caption)}` }));
      }
    } else if (block.caption) {
      captionChildren.push(new TextRun({ text: sanitizeXmlText(block.caption) }));
    }

    out.push(
      new Paragraph({
        style: classes.Caption,
        keepNext: true,
        bidirectional: ctx.docRtl || undefined,
        indent: indentLeft != null ? { left: indentLeft } : undefined,
        children: captionChildren,
      }),
    );
  }

  const activeRowSpans = new Array<number>(colCount).fill(0);

  const buildRowCells = (
    cells: IrTableCell[],
    isHeaderRow: boolean,
    bandedFill?: string,
  ): TableCell[] => {
    const outCells: TableCell[] = [];
    let colCursor = 0;

    const advanceCoveredCols = () => {
      while (colCursor < colCount && activeRowSpans[colCursor] > 0) {
        activeRowSpans[colCursor] -= 1;
        colCursor += 1;
      }
    };

    for (const cell of cells) {
      advanceCoveredCols();
      const startCol = Math.min(colCursor, colCount - 1);
      const colSpan = Math.max(1, Math.min(colCount - startCol, cell.colSpan ?? 1));
      const rowSpan = Math.max(1, cell.rowSpan ?? 1);

      let widthPct = 0;
      for (let s = 0; s < colSpan; s++) {
        widthPct += colPcts[startCol + s] ?? colPcts[0] ?? 100;
      }
      if (widthPct <= 0) widthPct = colPcts[0] ?? 100;

      if (rowSpan > 1) {
        for (let s = 0; s < colSpan && startCol + s < colCount; s++) {
          activeRowSpans[startCol + s] = rowSpan - 1;
        }
      }

      const cellAlign = mapAlignment(cell.align ?? block.align[startCol]);
      const fill = isHeaderRow ? ctx.theme.tableHeaderBackground : bandedFill;

      outCells.push(
        new TableCell({
          width: { size: widthPct, type: WidthType.PERCENTAGE },
          columnSpan: colSpan > 1 ? colSpan : undefined,
          rowSpan: rowSpan > 1 ? rowSpan : undefined,
          verticalAlign: VerticalAlign.CENTER,
          shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
          margins: isHeaderRow
            ? { top: 80, bottom: 80, left: 100, right: 100 }
            : { top: 70, bottom: 70, left: 100, right: 100 },
          children: [
            new Paragraph({
              style: isHeaderRow ? classes.TableHeader : classes.TableCell,
              alignment: cellAlign,
              bidirectional: ctx.docRtl || undefined,
              children: emitInlines(cell.children, ctx, isHeaderRow ? { bold: true } : {}),
            }),
          ],
        }),
      );

      colCursor = startCol + colSpan;
    }

    // Consume remaining active rowSpans and pad genuinely missing trailing cells
    while (colCursor < colCount) {
      if (activeRowSpans[colCursor] > 0) {
        activeRowSpans[colCursor] -= 1;
        colCursor += 1;
      } else {
        const cellAlign = mapAlignment(block.align[colCursor]);
        const fill = isHeaderRow ? ctx.theme.tableHeaderBackground : bandedFill;
        outCells.push(
          new TableCell({
            width: { size: colPcts[colCursor] ?? colPcts[0] ?? 100, type: WidthType.PERCENTAGE },
            verticalAlign: VerticalAlign.CENTER,
            shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
            margins: isHeaderRow
              ? { top: 80, bottom: 80, left: 100, right: 100 }
              : { top: 70, bottom: 70, left: 100, right: 100 },
            children: [
              new Paragraph({
                style: isHeaderRow ? classes.TableHeader : classes.TableCell,
                alignment: cellAlign,
                bidirectional: ctx.docRtl || undefined,
                children: [],
              }),
            ],
          }),
        );
        colCursor += 1;
      }
    }

    return outCells;
  };

  const tableRows: TableRow[] = [];
  if (hasHeader) {
    tableRows.push(
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: buildRowCells(block.header, true),
      }),
    );
  }

  block.rows.forEach((row, rowIdx) => {
    const bandedFill =
      rowIdx % 2 === 1 && ctx.theme.tableBandedRowBackground
        ? ctx.theme.tableBandedRowBackground
        : undefined;
    const totalRowChars = row.reduce(
      (sum, cell) => sum + measureInlineTextLength(cell.children),
      0,
    );
    tableRows.push(
      new TableRow({
        cantSplit: totalRowChars < 400 ? true : undefined,
        children: buildRowCells(row, false, bandedFill),
      }),
    );
  });

  if (tableRows.length === 0) {
    tableRows.push(
      new TableRow({
        children: buildRowCells([], false),
      }),
    );
  }

  const table = new Table({
    style: classes.Table,
    width: { size: 100, type: WidthType.PERCENTAGE },
    visuallyRightToLeft: ctx.docRtl || undefined,
    indent: indentLeft != null ? { size: indentLeft, type: WidthType.DXA } : undefined,
    borders: {
      top: borderSpec,
      bottom: borderSpec,
      left: borderSpec,
      right: borderSpec,
      insideHorizontal: borderSpec,
      insideVertical: borderSpec,
    },
    rows: tableRows,
  });

  out.push(table);
  return out;
}

function emitAlert(
  block: Extract<IrBlock, { type: 'alert' }>,
  ctx: InternalEmitContext,
  indentLeft?: number,
): FileChild {
  const palette = ALERT_COLORS[block.alertType] ?? ALERT_COLORS.NOTE;
  const innerParagraphs = emitBlocks(block.children, ctx, {});
  const cleanTitle = sanitizeXmlText(block.title);

  const titleParagraph = new Paragraph({
    spacing: { before: 40, after: 80 },
    bidirectional: ctx.docRtl || undefined,
    children: [
      new TextRun({
        text: cleanTitle,
        bold: true,
        color: palette.title,
        rightToLeft: ctx.docRtl || hasRtlCharacters(cleanTitle) || undefined,
      }),
    ],
  });

  const cellChildren: Array<Paragraph | Table> = [
    titleParagraph,
    ...innerParagraphs.filter(
      (c): c is Paragraph | Table => c instanceof Paragraph || c instanceof Table,
    ),
  ];

  // EC-376 CT_Tc rule: the final block-level child of <w:tc> MUST be <w:p>
  if (cellChildren.length === 0 || cellChildren[cellChildren.length - 1] instanceof Table) {
    cellChildren.push(new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }));
  }

  const hasInnerTable = cellChildren.some((c) => c instanceof Table);

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    visuallyRightToLeft: ctx.docRtl || undefined,
    indent: indentLeft != null ? { size: indentLeft, type: WidthType.DXA } : undefined,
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
        cantSplit: !hasInnerTable && cellChildren.length <= 6 ? true : undefined,
        children: [
          new TableCell({
            shading: { fill: palette.fill, type: ShadingType.CLEAR },
            margins: { top: 120, bottom: 120, left: 180, right: 160 },
            children: cellChildren,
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
  let lastWasCodeBox = false;

  const pushSeparatorBeforeAdjacentCodeBox = () => {
    if (lastWasCodeBox) {
      out.push(
        new Paragraph({
          spacing: { before: 40, after: 40, line: 20 },
          children: [],
        }),
      );
    }
  };

  for (const block of blocks) {
    // Check custom block renderer first
    const customFn = ctx.customBlockRenderers.get(
      block.type === 'custom' ? block.customType : block.type,
    );
    if (customFn) {
      const rendered = customFn(block, ctx);
      if (rendered === false) continue;
      if (Array.isArray(rendered)) {
        if (rendered.length > 0) lastWasCodeBox = false;
        out.push(...rendered);
        continue;
      }
      if (rendered) {
        lastWasCodeBox = false;
        out.push(rendered);
        continue;
      }
    }

    switch (block.type) {
      case 'space':
        if (!ctx.theme.collapseEmptyLines) {
          out.push(new Paragraph({ text: '', style: classes.Space }));
          lastWasCodeBox = false;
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
            indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
            children: [
              new Bookmark({
                id: sanitizeXmlText(block.slug),
                children: inlineChildren,
              }),
            ],
          }),
        );
        lastWasCodeBox = false;
        break;
      }

      case 'paragraph': {
        let alignment = mapAlignment(block.align);
        // Standalone image honors theme.imageHorizontalAlign
        if (!alignment && block.children.length === 1 && block.children[0].type === 'image') {
          alignment = mapAlignment(ctx.theme.imageHorizontalAlign);
        }

        const isList = state.listLevel != null;
        const clampedLevel = isList ? Math.min(state.listLevel!, 8) : 0;
        const rtl = block.dir === 'rtl' || ctx.docRtl;
        const children = emitInlines(block.children, ctx, { rtl });

        if (state.task) {
          children.unshift(renderCheckbox(!!state.checked), new TextRun({ text: ' ' }));
        }

        const paraOpts: IParagraphOptions = {
          style: state.styleOverride ?? (isList ? classes.ListItem : classes.Paragraph),
          alignment,
          bidirectional: rtl || undefined,
          keepNext: state.keepNext || undefined,
          indent:
            isList && state.task
              ? { left: 720 * (clampedLevel + 1), hanging: 360 }
              : !isList && state.indentLeft != null
                ? { left: state.indentLeft }
                : undefined,
          numbering:
            isList && !state.task
              ? state.listType === 'bullet'
                ? {
                    reference: 'bullet-points',
                    level: clampedLevel,
                  }
                : state.listType === 'number'
                  ? {
                      reference: state.listNumberingRef ?? 'numbering-points',
                      level: clampedLevel,
                      instance: state.listInstance,
                    }
                  : undefined
              : undefined,
          children,
        };

        out.push(new Paragraph(paraOpts));
        lastWasCodeBox = false;
        break;
      }

      case 'code': {
        pushSeparatorBeforeAdjacentCodeBox();
        const runs = buildCodeRuns(
          block.value,
          block.lang,
          ctx.theme,
          ctx.options.codeHighlight,
          block.lineNumbers,
          ctx.scriptProfile,
        );
        out.push(
          new Paragraph({
            style: classes.Code,
            indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
            children: runs,
          }),
        );
        lastWasCodeBox = true;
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
          const transformation = {
            width: Math.max(1, finalSize.width),
            height: Math.max(1, finalSize.height),
          };
          const altText = {
            title: sanitizeXmlText(`${block.format} diagram`),
            description: sanitizeXmlText(`Rendered ${block.format} diagram`),
            name: sanitizeXmlText(block.id),
          };
          const diagramImageRun =
            rendered.type === 'svg'
              ? new ImageRun({
                  type: 'svg',
                  data: normalizeSvgData(rendered.data),
                  fallback: {
                    type: 'png',
                    data: rendered.fallbackPng ?? createFallbackPngBytes(),
                  },
                  transformation,
                  altText,
                })
              : new ImageRun({
                  type: rendered.type,
                  data: rendered.data,
                  transformation,
                  altText,
                });

          out.push(
            new Paragraph({
              alignment: mapAlignment(ctx.theme.imageHorizontalAlign) ?? AlignmentType.CENTER,
              spacing: { before: 120, after: 160 },
              indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
              children: [diagramImageRun],
            }),
          );
          lastWasCodeBox = false;
        } else {
          // Graceful fallback: preserve diagram source in a styled monospaced code block
          pushSeparatorBeforeAdjacentCodeBox();
          const runs = buildCodeRuns(
            block.value,
            block.format === 'graphviz' ? 'dot' : block.format,
            ctx.theme,
            ctx.options.codeHighlight,
            false,
            ctx.scriptProfile,
          );
          out.push(
            new Paragraph({
              style: classes.Code,
              indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
              children: runs,
            }),
          );
          lastWasCodeBox = true;
        }
        break;
      }

      case 'mathBlock': {
        const mathNode = renderMathToDocx(block.value, true, ctx.options.math, ctx.warn);
        out.push(
          new Paragraph({
            style: classes.Paragraph,
            alignment: AlignmentType.CENTER,
            indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
            children: [mathNode],
          }),
        );
        lastWasCodeBox = false;
        break;
      }

      case 'blockquote': {
        const isSimpleQuote =
          !state.blockquote &&
          block.children.length > 0 &&
          block.children.every((c) => c.type === 'paragraph' || c.type === 'space');

        if (isSimpleQuote) {
          const emitted = emitBlocks(block.children, ctx, {
            blockquote: true,
            styleOverride: classes.Blockquote,
            indentLeft: state.indentLeft != null ? state.indentLeft + 360 : undefined,
          });
          out.push(...emitted);
        } else {
          const innerChildren = emitBlocks(block.children, ctx, {
            blockquote: true,
          }).filter((c): c is Paragraph | Table => c instanceof Paragraph || c instanceof Table);

          // EC-376 CT_Tc rule: ensure trailing child of TableCell is a Paragraph
          if (innerChildren.length === 0 || innerChildren[innerChildren.length - 1] instanceof Table) {
            innerChildren.push(new Paragraph({ spacing: { before: 0, after: 0 }, children: [] }));
          }

          const noneBorder = { style: BorderStyle.NONE, size: 0, color: 'auto' };
          const quoteBorder = {
            style: BorderStyle.SINGLE,
            size: 20,
            color: ctx.theme.blockquote,
          };

          out.push(
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              visuallyRightToLeft: block.dir === 'rtl' || ctx.docRtl || undefined,
              indent:
                state.indentLeft != null
                  ? { size: state.indentLeft, type: WidthType.DXA }
                  : undefined,
              borders: {
                top: noneBorder,
                bottom: noneBorder,
                left: quoteBorder,
                right: noneBorder,
                insideHorizontal: noneBorder,
                insideVertical: noneBorder,
              },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({
                      shading: ctx.theme.blockquoteBackground
                        ? { fill: ctx.theme.blockquoteBackground, type: ShadingType.CLEAR }
                        : undefined,
                      margins: { top: 100, bottom: 100, left: 200, right: 120 },
                      children: innerChildren,
                    }),
                  ],
                }),
              ],
            }),
          );
        }
        lastWasCodeBox = false;
        break;
      }

      case 'alert': {
        out.push(emitAlert(block, ctx, state.indentLeft));
        lastWasCodeBox = false;
        break;
      }

      case 'list': {
        const level = state.listLevel != null ? state.listLevel + 1 : 0;
        const clampedLevel = Math.min(level, 8);
        const continuationIndent = 720 * (clampedLevel + 1);

        let numberingRef = 'numbering-points';
        let instance: number | undefined;
        if (block.ordered) {
          numberingRef =
            level === 0 && block.start > 1
              ? `numbering-start-${Math.floor(block.start)}`
              : 'numbering-points';

          const shouldShareParentInstance =
            level > 0 &&
            numberingRef === 'numbering-points' &&
            block.start <= 1 &&
            state.listType === 'number' &&
            state.listNumberingRef === 'numbering-points' &&
            state.listInstance != null &&
            !state.forceNewListInstance;

          if (shouldShareParentInstance) {
            instance = state.listInstance;
          } else {
            ctx.listCounter += 1;
            instance = ctx.listCounter;
          }
        }

        for (const item of block.items) {
          const isTask = typeof item.checked === 'boolean';
          const markerState: BlockEmitState = {
            listLevel: level,
            listType: block.ordered ? 'number' : 'bullet',
            listInstance: instance,
            listNumberingRef: numberingRef,
            task: isTask,
            checked: !!item.checked,
            styleOverride: classes.ListItem,
          };

          let startIdx = 0;
          if (item.children.length === 0 || item.children[0].type !== 'paragraph') {
            // Prepend an empty list-marker paragraph so the bullet/number/checkbox is never lost
            out.push(
              ...emitBlocks([{ type: 'paragraph', children: [] }], ctx, {
                ...markerState,
                keepNext: item.children.length > 0,
              }),
            );
          } else {
            out.push(...emitBlocks([item.children[0]], ctx, markerState));
            startIdx = 1;
          }

          let seenOrderedSublist = false;
          for (let i = startIdx; i < item.children.length; i++) {
            const child = item.children[i];
            if (child.type === 'list') {
              const isSecondOrderedSublist = child.ordered && seenOrderedSublist;
              if (child.ordered) {
                seenOrderedSublist = true;
              }
              out.push(
                ...emitBlocks([child], ctx, {
                  listLevel: level,
                  listType: isTask ? 'bullet' : block.ordered ? 'number' : 'bullet',
                  listInstance: isTask ? undefined : instance,
                  listNumberingRef: isTask ? undefined : numberingRef,
                  forceNewListInstance: isSecondOrderedSublist,
                }),
              );
            } else {
              out.push(
                ...emitBlocks([child], ctx, {
                  indentLeft: continuationIndent,
                  blockquote: state.blockquote,
                  footnote: state.footnote,
                }),
              );
            }
          }
        }
        lastWasCodeBox = false;
        break;
      }

      case 'table': {
        out.push(...emitTable(block, ctx, state.indentLeft));
        lastWasCodeBox = false;
        break;
      }

      case 'hr': {
        out.push(
          new Paragraph({
            text: '',
            thematicBreak: true,
            style: classes.Hr,
            indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
          }),
        );
        lastWasCodeBox = false;
        break;
      }

      case 'pagebreak': {
        out.push(new Paragraph({ children: [new PageBreak()] }));
        lastWasCodeBox = false;
        break;
      }

      case 'htmlBlock': {
        if (!ctx.options.ignoreHtml) {
          const cleanHtml = sanitizeXmlText(block.value);
          out.push(
            new Paragraph({
              style: classes.Html,
              indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
              children: [
                new TextRun({
                  text: cleanHtml,
                  font: ctx.codeFont,
                  color: ctx.theme.html,
                  rightToLeft: ctx.docRtl || hasRtlCharacters(cleanHtml) || undefined,
                }),
              ],
            }),
          );
          lastWasCodeBox = false;
        }
        break;
      }

      case 'details': {
        const cleanSummary = sanitizeXmlText(block.summary);
        out.push(
          new Paragraph({
            style: classes.Paragraph,
            keepNext: true,
            bidirectional: ctx.docRtl || undefined,
            indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
            children: [
              new TextRun({ text: '▸ ', bold: true, color: ctx.theme.heading2 }),
              new TextRun({
                text: cleanSummary,
                bold: true,
                rightToLeft: ctx.docRtl || hasRtlCharacters(cleanSummary) || undefined,
              }),
            ],
          }),
        );
        out.push(
          ...emitBlocks(block.children, ctx, {
            styleOverride: classes.Blockquote,
            indentLeft: state.indentLeft != null ? state.indentLeft + 360 : undefined,
          }),
        );
        lastWasCodeBox = false;
        break;
      }

      case 'definitionList': {
        for (const item of block.items) {
          out.push(
            new Paragraph({
              style: classes.DefinitionTerm,
              bidirectional: ctx.docRtl || undefined,
              indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
              children: emitInlines(item.term, ctx, { bold: true, rtl: ctx.docRtl }),
            }),
          );
          for (const def of item.definitions) {
            out.push(
              new Paragraph({
                style: classes.DefinitionDesc,
                bidirectional: ctx.docRtl || undefined,
                indent: state.indentLeft != null ? { left: state.indentLeft + 360 } : undefined,
                children: emitInlines(def, ctx, { rtl: ctx.docRtl }),
              }),
            );
          }
        }
        lastWasCodeBox = false;
        break;
      }

      case 'figure': {
        const imgRun = renderImageInline(block.image, ctx);
        if (imgRun) {
          out.push(
            new Paragraph({
              alignment: mapAlignment(ctx.theme.imageHorizontalAlign) ?? AlignmentType.CENTER,
              keepNext: true,
              indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
              children: [imgRun],
            }),
          );
        }
        const captionChildren: ParagraphChild[] = [];
        if (block.figureNumber != null) {
          captionChildren.push(
            new TextRun({ text: 'Figure ' }),
            ...buildSeqFieldRuns('Figure', block.figureNumber),
          );
          if (block.caption) {
            captionChildren.push(new TextRun({ text: `: ${sanitizeXmlText(block.caption)}` }));
          }
        } else {
          captionChildren.push(new TextRun({ text: sanitizeXmlText(block.caption) }));
        }
        out.push(
          new Paragraph({
            style: classes.Caption,
            bidirectional: ctx.docRtl || undefined,
            indent: state.indentLeft != null ? { left: state.indentLeft } : undefined,
            children: captionChildren,
          }),
        );
        lastWasCodeBox = false;
        break;
      }

      case 'landscapeSection': {
        // Handled at section splitting level; fallback emits inline if nested
        out.push(...emitBlocks(block.blocks, ctx, state));
        lastWasCodeBox = false;
        break;
      }

      default:
        break;
    }
  }

  return out;
}

// ============================================================
// Helpers: Custom List Starts, Placeholders, Headers/Footers, Sections
// ============================================================

function collectCustomListStartsFromBlocks(blocks: IrBlock[], out: Set<number>): void {
  for (const b of blocks) {
    if (b.type === 'list') {
      if (b.ordered && typeof b.start === 'number' && b.start > 1) {
        out.add(Math.floor(b.start));
      }
      for (const item of b.items) {
        collectCustomListStartsFromBlocks(item.children, out);
      }
    } else if (b.type === 'blockquote' || b.type === 'alert' || b.type === 'details') {
      collectCustomListStartsFromBlocks(b.children, out);
    } else if (b.type === 'landscapeSection') {
      collectCustomListStartsFromBlocks(b.blocks, out);
    }
  }
}

function collectCustomListStarts(ir: IrDocument): number[] {
  const starts = new Set<number>();
  collectCustomListStartsFromBlocks(ir.blocks, starts);
  for (const fn of ir.footnotes) {
    collectCustomListStartsFromBlocks(fn.blocks, starts);
  }
  return [...starts].sort((a, b) => a - b);
}

function renderHeaderFooterZone(
  template: string,
  frontmatter: IrFrontmatter,
  size: number,
  color: string,
): ParagraphChild[] {
  if (!template) return [];
  const runs: ParagraphChild[] = [];
  const parts = template.split(/(\{\{\s*(?:title|author|date|page|pages)\s*\}\})/gi);

  for (const part of parts) {
    if (!part) continue;
    const match = part.match(/^\{\{\s*(title|author|date|page|pages)\s*\}\}$/i);
    if (match) {
      const key = match[1].toLowerCase();
      if (key === 'page') {
        runs.push(new TextRun({ children: [PageNumber.CURRENT], size, color }));
      } else if (key === 'pages') {
        runs.push(new TextRun({ children: [PageNumber.TOTAL_PAGES], size, color }));
      } else {
        const val =
          key === 'title'
            ? frontmatter.title
            : key === 'author'
              ? frontmatter.author
              : frontmatter.date;
        if (val) {
          const clean = sanitizeXmlText(val);
          runs.push(
            new TextRun({
              text: clean,
              size,
              color,
              rightToLeft: hasRtlCharacters(clean) || undefined,
            }),
          );
        }
      }
    } else {
      const clean = sanitizeXmlText(part);
      if (clean) {
        runs.push(
          new TextRun({
            text: clean,
            size,
            color,
            rightToLeft: hasRtlCharacters(clean) || undefined,
          }),
        );
      }
    }
  }

  return runs;
}

function buildPageNumberRuns(
  mode: boolean | 'x-of-y' | 'x',
  size: number,
  color: string,
): ParagraphChild[] {
  if (!mode) return [];
  if (mode === 'x') {
    return [
      new TextRun({ text: 'Page ', size, color }),
      new TextRun({ children: [PageNumber.CURRENT], size, color }),
    ];
  }
  return [
    new TextRun({ text: 'Page ', size, color }),
    new TextRun({ children: [PageNumber.CURRENT], size, color }),
    new TextRun({ text: ' of ', size, color }),
    new TextRun({ children: [PageNumber.TOTAL_PAGES], size, color }),
  ];
}

function buildHeaderFooterParagraph(
  cfg: { left?: string; center?: string; right?: string; pageNumbers?: boolean | 'x-of-y' | 'x' },
  theme: IMarkdownTheme,
  frontmatter: IrFrontmatter,
  usableWidthTwips: number,
): Paragraph {
  const mutedColor = theme.blockquote || '666666';
  const size = Math.max(16, ((theme.bodySize ?? 12) - 2) * 2);

  const leftRuns = cfg.left ? renderHeaderFooterZone(cfg.left, frontmatter, size, mutedColor) : [];
  let centerRuns = cfg.center
    ? renderHeaderFooterZone(cfg.center, frontmatter, size, mutedColor)
    : [];
  let rightRuns = cfg.right
    ? renderHeaderFooterZone(cfg.right, frontmatter, size, mutedColor)
    : [];

  if (cfg.pageNumbers) {
    const pnRuns = buildPageNumberRuns(cfg.pageNumbers, size, mutedColor);
    if (leftRuns.length === 0 && centerRuns.length === 0 && rightRuns.length === 0) {
      centerRuns = pnRuns;
    } else if (rightRuns.length === 0) {
      rightRuns = pnRuns;
    } else {
      rightRuns = [...rightRuns, new TextRun({ text: '  ·  ', size, color: mutedColor }), ...pnRuns];
    }
  }

  const activeZones =
    (leftRuns.length > 0 ? 1 : 0) +
    (centerRuns.length > 0 ? 1 : 0) +
    (rightRuns.length > 0 ? 1 : 0);

  if (activeZones === 0) {
    return new Paragraph({ children: [] });
  }

  if (activeZones === 1) {
    if (leftRuns.length > 0) {
      return new Paragraph({ alignment: AlignmentType.LEFT, children: leftRuns });
    }
    if (rightRuns.length > 0) {
      return new Paragraph({ alignment: AlignmentType.RIGHT, children: rightRuns });
    }
    return new Paragraph({ alignment: AlignmentType.CENTER, children: centerRuns });
  }

  // Multi-zone header/footer using native OOXML CENTER & RIGHT tab stops
  const tabStops: NonNullable<IParagraphOptions['tabStops']> = [
    ...(centerRuns.length > 0
      ? [{ type: TabStopType.CENTER, position: Math.round(usableWidthTwips / 2) }]
      : []),
    ...(rightRuns.length > 0
      ? [{ type: TabStopType.RIGHT, position: usableWidthTwips }]
      : []),
  ];

  const children: ParagraphChild[] = [...leftRuns];
  if (centerRuns.length > 0) {
    children.push(new TextRun({ text: '\t' }), ...centerRuns);
  }
  if (rightRuns.length > 0) {
    children.push(new TextRun({ text: '\t' }), ...rightRuns);
  }

  return new Paragraph({
    alignment: AlignmentType.LEFT,
    tabStops,
    children,
  });
}

function buildSectionProperties(
  theme: IMarkdownTheme,
  page?: PageSetupOptions,
  forceLandscape = false,
  isFirstSection = true,
  isMultiSection = false,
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

  const shouldEmitSize = hasExplicitPage || isMultiSection || forceLandscape;
  const dims = shouldEmitSize ? resolvePageDimensionsTwips(effectivePage) : null;
  const hasPageObj = !!margins || !!dims;
  const emitTitlePage = isFirstSection && !!(page?.differentFirstPage || page?.coverPage);

  if (!hasPageObj && !emitTitlePage) {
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
    ...(emitTitlePage ? { titlePage: true } : {}),
  };
}

function buildHeadersAndFooters(
  theme: IMarkdownTheme,
  frontmatter: IrFrontmatter,
  page?: PageSetupOptions,
  forceLandscape = false,
  isFirstSection = true,
) {
  const sectionPage = forceLandscape ? { ...page, orientation: 'landscape' as const } : page;
  const { usableWidthTwips } = getUsablePageDimensions(theme, sectionPage);
  const hasFirstPageMode = isFirstSection && !!(page?.differentFirstPage || page?.coverPage);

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
            frontmatter,
            usableWidthTwips,
          ),
        ],
      })
    : undefined;

  const firstHeader =
    page?.header && hasFirstPageMode && (page.header.firstPage !== undefined || page.coverPage)
      ? new Header({
          children: [
            buildHeaderFooterParagraph(
              { center: page.header.firstPage ?? '' },
              theme,
              frontmatter,
              usableWidthTwips,
            ),
          ],
        })
      : undefined;

  const defaultFooter = page?.footer
    ? new Footer({
        children: [buildHeaderFooterParagraph(page.footer, theme, frontmatter, usableWidthTwips)],
      })
    : undefined;

  const firstFooter =
    page?.footer && hasFirstPageMode && (page.footer.firstPage !== undefined || page.coverPage)
      ? new Footer({
          children: [
            buildHeaderFooterParagraph(
              { center: page.footer.firstPage ?? '' },
              theme,
              frontmatter,
              usableWidthTwips,
            ),
          ],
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
  onEmitWarning?: (warning: PaperMdWarning) => void,
): Document {
  // Merge frontmatter overrides with explicit options (explicit options take precedence)
  const effectivePreset = options.preset ?? ir.frontmatter.preset ?? 'default';
  const effectiveTheme = resolveTheme(
    { ...(ir.frontmatter.theme ?? {}), ...(options.theme ?? {}) },
    effectivePreset,
  );
  const rawPage: PageSetupOptions | undefined =
    ir.frontmatter.page || options.page
      ? { ...(ir.frontmatter.page ?? {}), ...(options.page ?? {}) }
      : undefined;

  const hasCoverMeta = Boolean(
    ir.frontmatter.title ||
      ir.frontmatter.subtitle ||
      ir.frontmatter.author ||
      ir.frontmatter.date,
  );
  const renderCoverPage = Boolean(
    (rawPage?.coverPage ?? ir.frontmatter.coverPage) && hasCoverMeta,
  );
  const effectivePage: PageSetupOptions | undefined = renderCoverPage
    ? { ...(rawPage ?? {}), coverPage: true, differentFirstPage: true }
    : rawPage;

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
  const codeFont =
    buildFontObject(
      effectiveTheme.codeFont || 'Courier New',
      effectiveTheme.csFont ?? scriptProfile.csFont,
      effectiveTheme.eastAsiaFont ?? scriptProfile.eastAsiaFont,
    ) || 'Courier New';

  const useEndnotes = options.footnoteMode === 'endnotes';

  const warn = (w: PaperMdWarning) => {
    ir.warnings.push(w);
    if (onEmitWarning) {
      onEmitWarning(w);
    } else {
      options.onWarning?.(w);
    }
  };

  const ctx: InternalEmitContext = {
    ir,
    options,
    theme: effectiveTheme,
    page: effectivePage,
    scriptProfile,
    codeFont,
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

  // Leading frontmatter cover page OR inline title/subtitle/author/date header block
  const leadingBlocks: FileChild[] = [];
  if (renderCoverPage) {
    let appliedTopSpace = false;
    if (ir.frontmatter.title) {
      const cleanTitle = sanitizeXmlText(ir.frontmatter.title);
      appliedTopSpace = true;
      leadingBlocks.push(
        new Paragraph({
          heading: HeadingLevel.TITLE,
          style: classes.Title,
          spacing: { before: 2400, after: 240 },
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanTitle,
              size: Math.max(52, (effectiveTheme.heading1Size ?? 24) * 2 + 8),
              bold: true,
              color: effectiveTheme.heading1,
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanTitle) || undefined,
            }),
          ],
        }),
      );
    }
    if (ir.frontmatter.subtitle) {
      const cleanSubtitle = sanitizeXmlText(ir.frontmatter.subtitle);
      leadingBlocks.push(
        new Paragraph({
          style: classes.Subtitle,
          spacing: { before: appliedTopSpace ? 80 : 2400, after: 320 },
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanSubtitle,
              size: Math.max(28, (effectiveTheme.heading3Size ?? 14) * 2),
              color: effectiveTheme.blockquote,
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanSubtitle) || undefined,
            }),
          ],
        }),
      );
      appliedTopSpace = true;
    }
    leadingBlocks.push(
      new Paragraph({
        text: '',
        thematicBreak: true,
        style: classes.Hr,
        spacing: { before: appliedTopSpace ? 240 : 2400, after: 360 },
      }),
    );
    if (ir.frontmatter.author) {
      const cleanAuthor = sanitizeXmlText(ir.frontmatter.author);
      leadingBlocks.push(
        new Paragraph({
          style: classes.Paragraph,
          spacing: { before: 120, after: 80 },
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanAuthor,
              bold: true,
              size: Math.max(22, (effectiveTheme.bodySize ?? 12) * 2),
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanAuthor) || undefined,
            }),
          ],
        }),
      );
    }
    if (ir.frontmatter.date) {
      const cleanDate = sanitizeXmlText(ir.frontmatter.date);
      leadingBlocks.push(
        new Paragraph({
          style: classes.Paragraph,
          spacing: { before: 40, after: 160 },
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanDate,
              color: effectiveTheme.blockquote,
              size: Math.max(20, ((effectiveTheme.bodySize ?? 12) - 1) * 2),
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanDate) || undefined,
            }),
          ],
        }),
      );
    }
    if (ir.frontmatter.description) {
      const cleanDesc = sanitizeXmlText(ir.frontmatter.description);
      leadingBlocks.push(
        new Paragraph({
          style: classes.Paragraph,
          spacing: { before: 240, after: 240 },
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanDesc,
              italics: true,
              color: effectiveTheme.blockquote,
              size: Math.max(20, ((effectiveTheme.bodySize ?? 12) - 1) * 2),
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanDesc) || undefined,
            }),
          ],
        }),
      );
    }
    leadingBlocks.push(new Paragraph({ children: [new PageBreak()] }));
  } else {
    if (ir.frontmatter.title) {
      const cleanTitle = sanitizeXmlText(ir.frontmatter.title);
      leadingBlocks.push(
        new Paragraph({
          heading: HeadingLevel.TITLE,
          style: classes.Title,
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanTitle,
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanTitle) || undefined,
            }),
          ],
        }),
      );
    }
    if (ir.frontmatter.subtitle) {
      const cleanSubtitle = sanitizeXmlText(ir.frontmatter.subtitle);
      leadingBlocks.push(
        new Paragraph({
          style: classes.Subtitle,
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: cleanSubtitle,
              rightToLeft: ctx.docRtl || hasRtlCharacters(cleanSubtitle) || undefined,
            }),
          ],
        }),
      );
    }
    if (ir.frontmatter.author || ir.frontmatter.date) {
      const metaLine = sanitizeXmlText(
        [ir.frontmatter.author, ir.frontmatter.date].filter(Boolean).join('  ·  '),
      );
      leadingBlocks.push(
        new Paragraph({
          style: classes.Paragraph,
          spacing: { before: 40, after: 200 },
          bidirectional: ctx.docRtl || undefined,
          children: [
            new TextRun({
              text: metaLine,
              color: effectiveTheme.blockquote,
              size: Math.max(18, ((effectiveTheme.bodySize ?? 12) - 1) * 2),
              rightToLeft: ctx.docRtl || hasRtlCharacters(metaLine) || undefined,
            }),
          ],
        }),
      );
    }
  }

  // Native Word TOC field
  if (tocOpts?.enabled) {
    const depth = Math.min(6, Math.max(1, tocOpts.maxDepth ?? 3));
    const tocTitle = sanitizeXmlText(tocOpts.title ?? 'Table of Contents');
    leadingBlocks.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        style: classes.Heading1,
        bidirectional: ctx.docRtl || undefined,
        children: [
          new TextRun({
            text: tocTitle,
            rightToLeft: ctx.docRtl || hasRtlCharacters(tocTitle) || undefined,
          }),
        ],
      }),
      new TableOfContents(tocTitle, {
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
        const fnNodes = rendered.filter(
          (c): c is Paragraph | Table => c instanceof Paragraph || c instanceof Table,
        );
        // Ensure every footnote has at least one Paragraph and ends with a Paragraph
        if (fnNodes.length === 0 || fnNodes[fnNodes.length - 1] instanceof Table) {
          fnNodes.push(new Paragraph({ style: classes.Footnote, text: '' }));
        }
        footnotesMap[String(fn.id)] = {
          children: fnNodes as Paragraph[],
        };
      }
    }
  }

  const isMultiSection = segments.length > 1;

  const sections: ISectionOptions[] = segments.map((seg, idx) => {
    const isFirstSection = idx === 0;
    const children: FileChild[] = [];
    if (isFirstSection && leadingBlocks.length > 0) {
      children.push(...leadingBlocks);
    }
    children.push(...emitBlocks(seg.blocks, ctx, {}));
    if (idx === segments.length - 1 && trailingEndnotes.length > 0) {
      children.push(...trailingEndnotes);
    }
    const { headers, footers } = buildHeadersAndFooters(
      effectiveTheme,
      ir.frontmatter,
      effectivePage,
      seg.landscape,
      isFirstSection,
    );
    return {
      properties: buildSectionProperties(
        effectiveTheme,
        effectivePage,
        seg.landscape,
        isFirstSection,
        isMultiSection,
      ),
      headers,
      footers,
      children,
    };
  });

  const mergedDocProps: Omit<IPropertiesOptions, 'sections'> = {
    title: ir.frontmatter.title ? sanitizeXmlText(ir.frontmatter.title) : undefined,
    creator: ir.frontmatter.author ? sanitizeXmlText(ir.frontmatter.author) : undefined,
    description: ir.frontmatter.description
      ? sanitizeXmlText(ir.frontmatter.description)
      : undefined,
    subject: ir.frontmatter.subject ? sanitizeXmlText(ir.frontmatter.subject) : undefined,
    keywords: ir.frontmatter.keywords ? sanitizeXmlText(ir.frontmatter.keywords) : undefined,
    ...options.document,
    ...docOverrides,
  };

  const customStarts = collectCustomListStarts(ir);

  return new Document({
    numbering: createNumberingConfig(customStarts),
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
