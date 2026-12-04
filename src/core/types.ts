import type {
  FileChild,
  IParagraphStylePropertiesOptions,
  IPropertiesOptions,
  IRunStylePropertiesOptions,
  ParagraphChild,
} from 'docx';

export type Writeable<T> = {
  -readonly [P in keyof T]: T[P];
};

export type MarkdownImageType = 'jpg' | 'png' | 'gif' | 'bmp' | 'svg';

export interface ImageTokenLike {
  type?: 'image';
  href: string;
  text: string;
  title?: string | null;
}

export interface MarkdownImageItem {
  type: MarkdownImageType;
  data: Uint8Array | ArrayBuffer | string;
  width: number;
  height: number;
  alt?: string;
  /** PNG fallback bytes when type === 'svg' for Word backward compatibility */
  fallbackPng?: Uint8Array;
}

export type MarkdownImageAdapter = (
  token: ImageTokenLike,
) => Promise<null | MarkdownImageItem>;

export interface ImageResolverContext {
  baseDir?: string;
  security?: SecurityOptions;
  cache?: Map<string, MarkdownImageItem | null>;
  warn?: (warning: PaperMdWarning) => void;
}

export interface ImageResolver {
  resolve(
    src: string,
    alt: string,
    title: string | null | undefined,
    ctx: ImageResolverContext,
  ): Promise<MarkdownImageItem | null>;
}

export type DiagramFormat = 'mermaid' | 'graphviz' | 'svg';

export interface DiagramOptions {
  /** Enable rendering fenced diagram blocks (Mermaid, Graphviz DOT, SVG) into images (default: true) */
  enabled?: boolean;
  /** Mermaid color theme */
  theme?: 'default' | 'neutral' | 'forest' | 'dark' | 'base';
  /** Rasterization scale factor for crisp high-DPI diagrams (default: 2) */
  scale?: number;
}

export interface DiagramRenderer {
  render(
    code: string,
    format: DiagramFormat,
    options?: DiagramOptions,
  ): Promise<MarkdownImageItem | null>;
}

export type ThemePresetName = 'default' | 'academic' | 'report' | 'minimal';

export interface IMarkdownTheme {
  heading1: string;
  heading2: string;
  heading3: string;
  heading4: string;
  heading5: string;
  heading6: string;
  link: string;
  code: string;
  tag: string;
  border: string;
  codespan: string;
  codeBackground: string;
  blockquote: string;
  blockquoteBackground: string;
  del: string;
  hr: string;
  html: string;
  tableHeaderBackground: string;

  heading1Size: number;
  heading2Size: number;
  heading3Size: number;
  heading4Size: number;
  heading5Size: number;
  heading6Size: number;
  spaceSize: number;
  codeSize: number;
  linkUnderline: boolean;

  bodySize?: number;
  lineSpacing?: number;

  margin?: string | number;
  marginTop?: number | string;
  marginRight?: number | string;
  marginBottom?: number | string;
  marginLeft?: number | string;

  collapseEmptyLines?: boolean;

  bodyFont?: string;
  headingFont?: string;
  codeFont?: string;
  blockquoteFont?: string;

  /** Optional complex-script / east-Asian font overrides */
  csFont?: string;
  eastAsiaFont?: string;

  /** Banded table row shading (hex without #) */
  tableBandedRowBackground?: string;
  /** Body text default color (hex without #) */
  bodyColor?: string;
  /** Body paragraph alignment ('left' | 'center' | 'right' | 'justify') */
  bodyAlign?: 'left' | 'center' | 'right' | 'justify';
  /** First-line indent for body paragraphs (pt number or CSS unit like '0.5in', '1.25cm') */
  firstLineIndent?: number | string;
  /** Start every Heading 1 on a new page */
  heading1PageBreakBefore?: boolean;

  imageHorizontalAlign?: 'left' | 'center' | 'right';
  imageDefaultSize?: 'actual' | 'auto' | 'fit';
}

export type IMarkdownToken =
  | 'space'
  | 'code'
  | 'hr'
  | 'blockquote'
  | 'html'
  | 'def'
  | 'paragraph'
  | 'text'
  | 'footnote'
  | 'listItem'
  | 'table'
  | 'tableHeader'
  | 'tableCell'
  | 'heading1'
  | 'heading2'
  | 'heading3'
  | 'heading4'
  | 'heading5'
  | 'heading6'
  | 'tag'
  | 'link'
  | 'strong'
  | 'em'
  | 'codespan'
  | 'del'
  | 'br';

export interface IMarkdownStyle {
  inline?: boolean;
  className: string;
  name?: string;
  basedOn?: string;
  next?: string;
  run?: IRunStylePropertiesOptions;
  paragraph?: IParagraphStylePropertiesOptions;
  quickFormat?: boolean;
  properties?: Record<string, unknown>;
}

export type PageSizePreset = 'A4' | 'Letter' | 'Legal' | 'A5' | 'Custom';

export interface PageSetupOptions {
  size?: PageSizePreset;
  /** Custom width in pt, cm, in, or plain pt number */
  width?: number | string;
  /** Custom height in pt, cm, in, or plain pt number */
  height?: number | string;
  orientation?: 'portrait' | 'landscape';
  differentFirstPage?: boolean;
  /** Render frontmatter title/subtitle/author/date on a dedicated standalone cover page */
  coverPage?: boolean;
  header?: {
    left?: string;
    center?: string;
    right?: string;
    firstPage?: string;
    showPageNumbers?: boolean;
  };
  footer?: {
    left?: string;
    center?: string;
    right?: string;
    firstPage?: string;
    /** Renders "Page X of Y" when true */
    pageNumbers?: boolean | 'x-of-y' | 'x';
  };
}

export interface TocOptions {
  enabled?: boolean;
  title?: string;
  maxDepth?: 1 | 2 | 3 | 4 | 5 | 6;
  /** Sets w:updateFields=true in settings.xml so Word/LibreOffice refreshes page numbers on open */
  updateOnOpen?: boolean;
  pageBreakAfter?: boolean;
}

export interface CodeHighlightOptions {
  enabled?: boolean;
  lineNumbers?: boolean;
  wrapLines?: boolean;
  maxLineLength?: number;
}

export interface SecurityOptions {
  /** Block private/loopback/link-local IPs and file:// URLs (default true) */
  blockPrivateIps?: boolean;
  /** Allowlist of permitted hostnames (if non-empty, only these are allowed) */
  allowHosts?: string[];
  /** Denylist of forbidden hostnames */
  denyHosts?: string[];
  /** Timeout in ms for remote image fetches (default 10000) */
  timeoutMs?: number;
  /** Maximum image size in bytes (default 10MB) */
  maxImageBytes?: number;
  /** Maximum HTTP redirects (default 5) */
  maxRedirects?: number;
  /** Base directory confining local image reads; blocks path traversal outside it */
  baseDir?: string;
  /** Allow reading local relative/absolute files in Node (default true when baseDir is set or local CLI) */
  allowLocalFiles?: boolean;
}

export interface MathOptions {
  engine?: 'builtin' | 'katex';
  katexOptions?: Record<string, unknown>;
  libreOfficeCompat?: boolean;
}

export type HtmlHandlingMode = 'safe' | 'literal' | 'ignore';

export interface PaperMdWarning {
  code:
    | 'UNSUPPORTED_HTML'
    | 'MISSING_IMAGE'
    | 'BLOCKED_IMAGE_URL'
    | 'PATH_TRAVERSAL_BLOCKED'
    | 'MATH_FALLBACK'
    | 'UNKNOWN_NODE'
    | 'FRONTMATTER_ERROR'
    | 'REFERENCE_DOC_ERROR'
    | 'SVG_FALLBACK'
    | 'DIAGRAM_RENDER_ERROR'
    | 'DIAGRAM_FALLBACK'
    | 'UNDEFINED_FOOTNOTE'
    | 'EMPTY_INPUT';
  message: string;
  detail?: string;
}

export class PaperMdError extends Error {
  public readonly code: string;
  public readonly warnings?: PaperMdWarning[];

  constructor(code: string, message: string, warnings?: PaperMdWarning[]) {
    super(message);
    this.name = 'PaperMdError';
    this.code = code;
    this.warnings = warnings;
  }
}

export interface PaperMdPlugin {
  name: string;
  transformIr?: (doc: IrDocument) => IrDocument | void;
  blockRenderers?: Record<
    string,
    (block: IrBlock, ctx: EmitterContextLike) => FileChild | FileChild[] | false | null
  >;
  inlineRenderers?: Record<
    string,
    (inline: IrInline, ctx: EmitterContextLike) => ParagraphChild | ParagraphChild[] | false | null
  >;
}

export interface EmitterContextLike {
  options: MarkdownDocxOptions;
  theme: IMarkdownTheme;
  warn: (warning: PaperMdWarning) => void;
}

export interface MarkdownDocxOptions {
  /** Enable GitHub Flavored Markdown (default: true) */
  gfm?: boolean;
  /** Single newlines produce <br> (marked compatibility) */
  breaks?: boolean;
  /** Pedantic CommonMark mode (marked compatibility) */
  pedantic?: boolean;
  /** Pass-through options for the underlying parser */
  parserOptions?: Record<string, unknown>;

  /** Custom image adapter */
  imageAdapter?: MarkdownImageAdapter;
  /** PaperMD native ImageResolver */
  imageResolver?: ImageResolver;

  /** Math rendering options */
  math?: MathOptions;

  /** Diagram rendering options (Mermaid, Graphviz DOT, SVG) */
  diagrams?: boolean | DiagramOptions;
  /** Custom diagram renderer (defaults to built-in browser renderer in browser environments) */
  diagramRenderer?: DiagramRenderer;

  /** Skip all image processing */
  ignoreImage?: boolean;
  /** Skip footnote parsing */
  ignoreFootnote?: boolean;
  /** Skip inline/block HTML parsing */
  ignoreHtml?: boolean;
  /** Fine-grained HTML mode: 'safe' maps safe tags, 'literal' keeps raw text, 'ignore' drops */
  htmlMode?: HtmlHandlingMode;

  /** Document core properties (title, creator, description, etc.) */
  document?: Omit<IPropertiesOptions, 'sections'>;

  /** Built-in theme preset ('default' | 'academic' | 'report' | 'minimal') */
  preset?: ThemePresetName;
  /** Theme property overrides */
  theme?: Partial<IMarkdownTheme>;

  /** Page setup (size, orientation, headers, footers) */
  page?: PageSetupOptions;
  /** Table of Contents field options */
  toc?: boolean | TocOptions;
  /** Syntax highlighting & code block options */
  codeHighlight?: boolean | CodeHighlightOptions;
  /** Complex script & language settings */
  lang?: string;
  dir?: 'ltr' | 'rtl' | 'auto';

  /** Footnote placement: native footnotes (default) or endnotes section */
  footnoteMode?: 'footnotes' | 'endnotes';
  /** Auto-number figures and tables with captions */
  numberFiguresAndTables?: boolean;
  /** Enable emoji shortcodes like :rocket:, :check: */
  emojiShortcodes?: boolean;
  /** Enable smart typography (curly quotes, em/en dashes, ellipsis) */
  smartTypography?: boolean;
  /** Auto-place wide tables (cols >= threshold) in landscape sections */
  landscapeWideTables?: boolean | number;

  /** Reference .docx/.dotx buffer to inherit styles from */
  referenceDoc?: Uint8Array | ArrayBuffer;

  /** Deterministic output: fixes metadata & ZIP timestamps */
  deterministic?: boolean;
  fixedTimestamp?: Date | string;

  /** Fail on any PaperMdWarning */
  strict?: boolean;
  /** Security controls for images & local files */
  security?: SecurityOptions;

  /** Custom plugins */
  plugins?: PaperMdPlugin[];

  /** Optional warning callback */
  onWarning?: (warning: PaperMdWarning) => void;
}

export type PaperMdOptions = MarkdownDocxOptions;

// ============================================================
// Intermediate Representation (IR)
// ============================================================

export interface IrFrontmatter {
  title?: string;
  subtitle?: string;
  author?: string;
  date?: string;
  description?: string;
  subject?: string;
  keywords?: string;
  coverPage?: boolean;
  lang?: string;
  dir?: 'ltr' | 'rtl' | 'auto';
  preset?: ThemePresetName;
  theme?: Partial<IMarkdownTheme>;
  page?: PageSetupOptions;
  toc?: boolean | TocOptions;
  raw?: Record<string, unknown>;
}

export interface IrHeadingBookmark {
  slug: string;
  text: string;
  depth: number;
}

export interface IrFootnoteDef {
  id: number;
  label: string;
  blocks: IrBlock[];
}

export interface IrDiagramSource {
  id: string;
  format: DiagramFormat;
  value: string;
}

export interface IrDocument {
  frontmatter: IrFrontmatter;
  blocks: IrBlock[];
  footnotes: IrFootnoteDef[];
  bookmarks: Map<string, IrHeadingBookmark>;
  imageSources: ImageTokenLike[];
  diagrams: IrDiagramSource[];
  warnings: PaperMdWarning[];
  detectedLang?: string;
  detectedDir: 'ltr' | 'rtl';
}

export type AlertType = 'NOTE' | 'TIP' | 'IMPORTANT' | 'WARNING' | 'CAUTION';

export type IrBlock =
  | { type: 'space' }
  | { type: 'heading'; depth: 1 | 2 | 3 | 4 | 5 | 6; slug: string; children: IrInline[]; dir?: 'ltr' | 'rtl' }
  | { type: 'paragraph'; children: IrInline[]; align?: 'left' | 'center' | 'right' | 'justify'; dir?: 'ltr' | 'rtl' }
  | { type: 'code'; lang?: string; meta?: string; value: string; lineNumbers?: boolean }
  | { type: 'diagram'; id: string; format: DiagramFormat; value: string }
  | { type: 'mathBlock'; value: string }
  | { type: 'blockquote'; children: IrBlock[]; dir?: 'ltr' | 'rtl' }
  | { type: 'alert'; alertType: AlertType; title: string; children: IrBlock[] }
  | { type: 'list'; ordered: boolean; start: number; items: IrListItem[] }
  | {
      type: 'table';
      align: Array<'left' | 'center' | 'right' | null>;
      header: IrTableCell[];
      rows: IrTableCell[][];
      hasHeader?: boolean;
      caption?: string;
      tableNumber?: number;
      landscape?: boolean;
    }
  | { type: 'hr' }
  | { type: 'pagebreak' }
  | { type: 'landscapeSection'; blocks: IrBlock[] }
  | { type: 'htmlBlock'; value: string }
  | { type: 'details'; summary: string; children: IrBlock[] }
  | { type: 'definitionList'; items: Array<{ term: IrInline[]; definitions: IrInline[][] }> }
  | { type: 'figure'; image: IrImageInline; caption: string; figureNumber?: number }
  | { type: 'custom'; customType: string; data: unknown };

export interface IrListItem {
  checked?: boolean | null;
  children: IrBlock[];
}

export interface IrTableCell {
  children: IrInline[];
  align?: 'left' | 'center' | 'right' | null;
  colSpan?: number;
  rowSpan?: number;
}

export interface IrImageInline {
  type: 'image';
  href: string;
  alt: string;
  title?: string | null;
  width?: string | null;
  height?: string | null;
}

export type IrInline =
  | { type: 'text'; value: string }
  | { type: 'strong'; children: IrInline[] }
  | { type: 'em'; children: IrInline[] }
  | { type: 'del'; children: IrInline[] }
  | { type: 'underline'; children: IrInline[] }
  | { type: 'mark'; children: IrInline[] }
  | { type: 'sub'; children: IrInline[] }
  | { type: 'sup'; children: IrInline[] }
  | { type: 'kbd'; value: string }
  | { type: 'codespan'; value: string }
  | { type: 'br' }
  | { type: 'link'; href: string; title?: string | null; isInternal?: boolean; children: IrInline[] }
  | IrImageInline
  | { type: 'footnoteRef'; id: number; label: string }
  | { type: 'mathInline'; value: string }
  | { type: 'htmlInline'; value: string }
  | { type: 'customInline'; customType: string; data: unknown };
