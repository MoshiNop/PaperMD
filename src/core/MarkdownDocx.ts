import { type Document, type FileChild, type IPropertiesOptions, type ParagraphChild } from 'docx';
import { emitDocumentFromIr } from './emitter';
import { adaptImageAdapter, browserImageResolver } from './images';
import { packDocumentToUint8Array } from './ooxml';
import { parseMarkdownToIr } from './parser';
import { createDocumentStyle, createNumberingConfig, styles as defaultStyles } from './styles';
import { resolveTheme } from './themes';
import {
  type DiagramOptions,
  type DiagramRenderer,
  type EmitterContextLike,
  type ImageResolver,
  type ImageTokenLike,
  type IrBlock,
  type IrDiagramSource,
  type IrDocument,
  type IrInline,
  type MarkdownDocxOptions,
  type MarkdownImageItem,
  PaperMdError,
  type PaperMdWarning,
} from './types';

export class MarkdownDocx {
  public static defaultOptions: MarkdownDocxOptions = {
    gfm: true,
    math: {
      engine: 'katex',
      libreOfficeCompat: false,
    },
    codeHighlight: true,
  };

  public static defaultImageResolver: ImageResolver = browserImageResolver;
  public static defaultDiagramRenderer: DiagramRenderer | null = null;

  /**
   * Standard convert helper.
   */
  public static convert(markdown: string, options: MarkdownDocxOptions = {}): Promise<Document> {
    return new MarkdownDocx(markdown, options).toDocument();
  }

  /**
   * Legacy alias for `MarkdownDocx.convert`.
   */
  public static covert(markdown: string, options: MarkdownDocxOptions = {}): Promise<Document> {
    return MarkdownDocx.convert(markdown, options);
  }

  public readonly markdown: string;
  public readonly options: MarkdownDocxOptions;
  public readonly warnings: PaperMdWarning[] = [];
  public readonly store: Map<unknown, unknown> = new Map();

  /** Per-instance cloned styles (never mutates global singleton) */
  public readonly styles: ReturnType<typeof createDocumentStyle>;
  public readonly numbering = createNumberingConfig();

  protected _imageStore = new Map<string, MarkdownImageItem | null>();
  protected _diagramStore = new Map<string, MarkdownImageItem | null>();
  protected _ir: IrDocument | null = null;
  protected _blockRender = new Map<
    string,
    (block: IrBlock, ctx: EmitterContextLike) => FileChild | FileChild[] | false | null
  >();
  protected _inlineRender = new Map<
    string,
    (inline: IrInline, ctx: EmitterContextLike) => ParagraphChild | ParagraphChild[] | false | null
  >();

  public constructor(markdown: string, options: MarkdownDocxOptions = {}) {
    this.markdown = markdown;
    // Deep-clone relevant option branches so no instance ever shares mutable state
    this.options = {
      ...MarkdownDocx.defaultOptions,
      ...options,
      math: {
        ...(MarkdownDocx.defaultOptions.math ?? {}),
        ...(options.math ?? {}),
      },
      theme: options.theme ? { ...options.theme } : undefined,
      security: options.security ? { ...options.security } : undefined,
    };

    const resolvedTheme = resolveTheme(this.options.theme, this.options.preset ?? 'default');
    this.styles = createDocumentStyle({
      theme: resolvedTheme,
      preset: this.options.preset ?? 'default',
    });

    // Register plugin renderers on this isolated instance
    if (this.options.plugins?.length) {
      for (const plugin of this.options.plugins) {
        if (plugin.blockRenderers) {
          for (const [k, fn] of Object.entries(plugin.blockRenderers)) {
            this._blockRender.set(k, fn);
          }
        }
        if (plugin.inlineRenderers) {
          for (const [k, fn] of Object.entries(plugin.inlineRenderers)) {
            this._inlineRender.set(k, fn);
          }
        }
      }
    }
  }

  get ignoreImage(): boolean {
    return !!this.options.ignoreImage;
  }

  get ignoreFootnote(): boolean {
    return !!this.options.ignoreFootnote;
  }

  get ignoreHtml(): boolean {
    return !!this.options.ignoreHtml;
  }

  get ir(): IrDocument | null {
    return this._ir;
  }

  public addBlockRender(
    blockType: string,
    renderFn: (block: IrBlock, ctx: EmitterContextLike) => FileChild | FileChild[] | false | null,
  ): void {
    this._blockRender.set(blockType, renderFn);
  }

  public addInlineRender(
    inlineType: string,
    renderFn: (
      inline: IrInline,
      ctx: EmitterContextLike,
    ) => ParagraphChild | ParagraphChild[] | false | null,
  ): void {
    this._inlineRender.set(inlineType, renderFn);
  }

  public findImage(token: Pick<ImageTokenLike, 'href'>): MarkdownImageItem | null {
    return this._imageStore.get(token.href) ?? null;
  }

  protected getImageResolver(): ImageResolver {
    if (this.options.imageResolver) return this.options.imageResolver;
    if (this.options.imageAdapter) return adaptImageAdapter(this.options.imageAdapter);
    return MarkdownDocx.defaultImageResolver;
  }

  protected async resolveAllImages(tokens: ImageTokenLike[]): Promise<void> {
    if (this.ignoreImage || tokens.length === 0) return;
    const resolver = this.getImageResolver();
    const seen = new Set<string>();
    const uniqueTokens = tokens.filter((t) => {
      if (!t.href || seen.has(t.href)) return false;
      seen.add(t.href);
      return true;
    });

    const CONCURRENCY = 6;
    let cursor = 0;
    const workerCount = Math.min(CONCURRENCY, uniqueTokens.length);
    const workers = Array.from({ length: workerCount }, async () => {
      while (cursor < uniqueTokens.length) {
        const idx = cursor++;
        const tok = uniqueTokens[idx];
        const item = await resolver.resolve(tok.href, tok.text, tok.title, {
          baseDir: this.options.security?.baseDir,
          security: this.options.security,
          cache: this._imageStore,
          warn: (w) => {
            this.warnings.push(w);
            this.options.onWarning?.(w);
          },
        });
        this._imageStore.set(tok.href, item);
      }
    });

    await Promise.all(workers);
  }

  protected getDiagramRenderer(): DiagramRenderer | null {
    if (this.options.diagramRenderer) return this.options.diagramRenderer;
    return MarkdownDocx.defaultDiagramRenderer;
  }

  protected async resolveAllDiagrams(diagrams: IrDiagramSource[]): Promise<void> {
    this._diagramStore.clear();
    if (diagrams.length === 0) return;

    const diagramsEnabled =
      this.options.diagrams === false
        ? false
        : typeof this.options.diagrams === 'object'
          ? this.options.diagrams.enabled !== false
          : true;

    if (!diagramsEnabled) return;

    const renderer = this.getDiagramRenderer();
    if (!renderer) {
      for (const d of diagrams) {
        const w: PaperMdWarning = {
          code: 'DIAGRAM_FALLBACK',
          message: `No diagram renderer available for ${d.format} block; preserved source code`,
        };
        this.warnings.push(w);
        this.options.onWarning?.(w);
      }
      return;
    }

    const diagramOpts: DiagramOptions =
      typeof this.options.diagrams === 'object' ? this.options.diagrams : { enabled: true };

    await Promise.all(
      diagrams.map(async (d) => {
        try {
          const rendered = await renderer.render(d.value, d.format, diagramOpts);
          this._diagramStore.set(d.id, rendered);
          if (!rendered) {
            const w: PaperMdWarning = {
              code: 'DIAGRAM_FALLBACK',
              message: `Diagram renderer returned empty image for ${d.format} block; preserved source code`,
            };
            this.warnings.push(w);
            this.options.onWarning?.(w);
          }
        } catch (err) {
          this._diagramStore.set(d.id, null);
          const w: PaperMdWarning = {
            code: 'DIAGRAM_RENDER_ERROR',
            message: `Could not render ${d.format} diagram; preserved source code`,
            detail: err instanceof Error ? err.message : String(err),
          };
          this.warnings.push(w);
          this.options.onWarning?.(w);
        }
      }),
    );
  }

  public async toDocument(docOverrides?: Omit<IPropertiesOptions, 'sections'>): Promise<Document> {
    this.warnings.length = 0;
    const ir = parseMarkdownToIr(this.markdown, this.options);
    this._ir = ir;

    for (const w of ir.warnings) {
      this.warnings.push(w);
      this.options.onWarning?.(w);
    }

    await Promise.all([
      this.resolveAllImages(ir.imageSources),
      this.resolveAllDiagrams(ir.diagrams),
    ]);

    const doc = emitDocumentFromIr(
      ir,
      this.options,
      this._imageStore,
      this._blockRender,
      this._inlineRender,
      docOverrides,
      this._diagramStore,
      (w) => {
        this.warnings.push(w);
        this.options.onWarning?.(w);
      },
    );

    if (this.options.strict && this.warnings.length > 0) {
      throw new PaperMdError(
        'STRICT_WARNINGS',
        `Strict mode failed with ${this.warnings.length} warning(s): ${this.warnings[0].message}`,
        [...this.warnings],
      );
    }

    return doc;
  }

  /**
   * Convert directly to a Uint8Array (respects referenceDoc & deterministic options).
   */
  public async toUint8Array(
    docOverrides?: Omit<IPropertiesOptions, 'sections'>,
  ): Promise<Uint8Array> {
    const doc = await this.toDocument(docOverrides);
    const bytes = await packDocumentToUint8Array(doc, {
      referenceDoc: this.options.referenceDoc,
      deterministic: this.options.deterministic,
      fixedTimestamp: this.options.fixedTimestamp,
      warn: (w) => {
        this.warnings.push(w);
        this.options.onWarning?.(w);
      },
    });

    if (this.options.strict && this.warnings.length > 0) {
      throw new PaperMdError(
        'STRICT_WARNINGS',
        `Strict mode failed with ${this.warnings.length} warning(s): ${this.warnings[0].message}`,
        [...this.warnings],
      );
    }

    return bytes;
  }

  /**
   * Convert directly to a Blob (browser & Node 20+ compatible).
   */
  public async toBlob(docOverrides?: Omit<IPropertiesOptions, 'sections'>): Promise<Blob> {
    const bytes = await this.toUint8Array(docOverrides);
    return new Blob([bytes as BlobPart], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
  }

  /**
   * Convert directly to a Node Buffer (when running in Node.js).
   */
  public async toBuffer(docOverrides?: Omit<IPropertiesOptions, 'sections'>): Promise<Buffer> {
    const bytes = await this.toUint8Array(docOverrides);
    return Buffer.from(bytes);
  }
}

export { defaultStyles as styles };
