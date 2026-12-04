import { renderAsync } from 'docx-preview';
import 'katex/dist/katex.min.css';
import { AlertTriangle, FileText, Loader2, Maximize2 } from 'lucide-react';
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { enhancePreviewMath, type PreviewMathExpression } from '../utils/previewMath';
import {
  computePreviewScale,
  computeScaledBoxSize,
  DEFAULT_PAGE_WIDTH_PX,
  DEFAULT_PREVIEW_ZOOM,
  MAX_PREVIEW_ZOOM,
  MIN_PREVIEW_ZOOM,
} from '../utils/previewScale';
import {
  computePreviewScrollTarget,
  extractEditorCursorTarget,
  normalizeMatchText,
  type PreviewBlockDescriptor,
} from '../utils/previewScrollSync';

export interface EditorCursorSignal {
  offset: number;
  seq: number;
  smooth: boolean;
}

interface DocxPreviewPaneProps {
  docxBytes: Uint8Array | null;
  documentKey?: string;
  markdown?: string;
  editorCursorSignal?: EditorCursorSignal | null;
  mathExpressions?: PreviewMathExpression[];
  bodyMathExpressions?: PreviewMathExpression[];
  footnoteMathExpressions?: PreviewMathExpression[];
  mathEngine?: 'katex' | 'builtin';
  libreOfficeCompat?: boolean;
  katexOptions?: Record<string, unknown>;
  isRendering: boolean;
  error: string | null;
  zoom: number;
  onZoomChange: (zoom: number) => void;
  isResizing?: boolean;
}

/**
 * Wait briefly for decoded bitmap readiness on embedded images inside an
 * off-screen staging subtree so the atomic DOM swap never flashes blank image boxes.
 */
async function predecodeStagingImages(root: HTMLElement): Promise<void> {
  const imgs = Array.from(root.querySelectorAll('img'));
  if (imgs.length === 0) return;

  const decodeAll = Promise.all(
    imgs.map((img) => {
      if (img.complete && img.naturalWidth > 0) return Promise.resolve();
      if (typeof img.decode === 'function') {
        return img.decode().catch(() => undefined);
      }
      return Promise.resolve();
    }),
  );

  await Promise.race([
    decodeAll,
    new Promise<void>((resolve) => {
      setTimeout(resolve, 90);
    }),
  ]);
}

function collectPreviewBlocks(
  stage: HTMLElement,
  container: HTMLElement,
): PreviewBlockDescriptor[] {
  const stageRect = stage.getBoundingClientRect();
  const scrollTop = stage.scrollTop;
  const nodes = container.querySelectorAll<HTMLElement>(
    'section.docx p, section.docx h1, section.docx h2, section.docx h3, section.docx h4, section.docx h5, section.docx h6, section.docx tr, section.docx li',
  );

  const blocks: PreviewBlockDescriptor[] = [];
  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];
    const text = normalizeMatchText(node.textContent || '');
    if (text.length < 2) continue;
    const rect = node.getBoundingClientRect();
    if (rect.height <= 0) continue;
    blocks.push({
      text,
      top: rect.top - stageRect.top + scrollTop,
      height: rect.height,
    });
  }
  return blocks;
}

export function DocxPreviewPane({
  docxBytes,
  documentKey = 'default',
  markdown = '',
  editorCursorSignal = null,
  mathExpressions = [],
  bodyMathExpressions,
  footnoteMathExpressions,
  mathEngine = 'katex',
  libreOfficeCompat = false,
  katexOptions,
  isRendering,
  error,
  zoom,
  onZoomChange,
  isResizing = false,
}: DocxPreviewPaneProps) {
  const stageRef = useRef<HTMLDivElement>(null);
  const sizerRef = useRef<HTMLDivElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const renderIdRef = useRef(0);

  // Persistent scroll position across DOM swaps, settings changes, and mobile tab switches
  const savedScrollRef = useRef<{ top: number; left: number }>({ top: 0, left: 0 });
  const isRestoringScrollRef = useRef(false);
  const restoreRafRef = useRef<number | null>(null);
  const smoothUnlockTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const wasVisibleRef = useRef(false);
  const prevDocKeyRef = useRef(documentKey);

  // Latest editor state refs so async swap callbacks can sync to the exact edited spot
  const markdownRef = useRef(markdown);
  markdownRef.current = markdown;
  const cursorSignalRef = useRef<EditorCursorSignal | null>(editorCursorSignal);
  cursorSignalRef.current = editorCursorSignal;
  const pendingCursorSyncRef = useRef(false);

  const [pageCount, setPageCount] = useState(0);
  const [stageWidth, setStageWidth] = useState(0);
  const [naturalSize, setNaturalSize] = useState<{
    pageWidth: number;
    contentWidth: number;
    contentHeight: number;
  }>({
    pageWidth: DEFAULT_PAGE_WIDTH_PX,
    contentWidth: 0,
    contentHeight: 0,
  });

  const cancelPendingRestore = useCallback(() => {
    if (restoreRafRef.current !== null) {
      cancelAnimationFrame(restoreRafRef.current);
      restoreRafRef.current = null;
    }
    if (smoothUnlockTimerRef.current !== null) {
      clearTimeout(smoothUnlockTimerRef.current);
      smoothUnlockTimerRef.current = null;
    }
  }, []);

  const restoreScrollPosition = useCallback(
    (targetTop: number, targetLeft: number) => {
      const stage = stageRef.current;
      if (!stage || stage.clientHeight <= 0) return;

      isRestoringScrollRef.current = true;

      const apply = () => {
        const currentStage = stageRef.current;
        if (!currentStage || currentStage.clientHeight <= 0) return;
        const maxTop = Math.max(0, currentStage.scrollHeight - currentStage.clientHeight);
        const maxLeft = Math.max(0, currentStage.scrollWidth - currentStage.clientWidth);
        currentStage.scrollTop = Math.min(targetTop, maxTop);
        currentStage.scrollLeft = Math.min(targetLeft, maxLeft);
      };

      apply();
      cancelPendingRestore();

      // Re-apply across two frames so React height updates and browser paint never reset scroll
      restoreRafRef.current = requestAnimationFrame(() => {
        apply();
        restoreRafRef.current = requestAnimationFrame(() => {
          apply();
          isRestoringScrollRef.current = false;
          restoreRafRef.current = null;
        });
      });
    },
    [cancelPendingRestore],
  );

  // Navigate the preview viewport to the exact section/paragraph matching the editor caret
  const navigateToEditorCursor = useCallback(
    (smooth: boolean) => {
      const signal = cursorSignalRef.current;
      const stage = stageRef.current;
      const container = containerRef.current;
      if (!signal || !stage || !container || stage.clientHeight <= 0) return false;
      if (container.querySelectorAll('section.docx').length === 0) return false;

      const blocks = collectPreviewBlocks(stage, container);
      const target = extractEditorCursorTarget(markdownRef.current, signal.offset);
      const result = computePreviewScrollTarget({
        blocks,
        target,
        currentScrollTop: stage.scrollTop,
        viewportHeight: stage.clientHeight,
        totalScrollHeight: stage.scrollHeight,
      });

      if (result.alreadyVisible) {
        return true;
      }

      savedScrollRef.current = {
        top: result.scrollTop,
        left: stage.scrollLeft,
      };

      if (smooth) {
        cancelPendingRestore();
        isRestoringScrollRef.current = true;
        stage.scrollTo({ top: result.scrollTop, behavior: 'smooth' });
        smoothUnlockTimerRef.current = setTimeout(() => {
          isRestoringScrollRef.current = false;
          smoothUnlockTimerRef.current = null;
        }, 380);
      } else {
        restoreScrollPosition(result.scrollTop, stage.scrollLeft);
      }
      return true;
    },
    [cancelPendingRestore, restoreScrollPosition],
  );

  // Clean up any pending rAF/timers on unmount
  useEffect(() => cancelPendingRestore, [cancelPendingRestore]);

  // Reset scroll to top ONLY when switching to a different sample or opening a new file
  useEffect(() => {
    if (prevDocKeyRef.current !== documentKey) {
      prevDocKeyRef.current = documentKey;
      pendingCursorSyncRef.current = false;
      savedScrollRef.current = { top: 0, left: 0 };
      const stage = stageRef.current;
      if (stage) {
        stage.scrollTop = 0;
        stage.scrollLeft = 0;
      }
    }
  }, [documentKey]);

  // Respond immediately when the user moves the caret or edits in the Markdown editor
  useEffect(() => {
    if (!editorCursorSignal) return;
    pendingCursorSyncRef.current = true;
    const synced = navigateToEditorCursor(editorCursorSignal.smooth);
    // If this was a pure caret navigation (smooth: true) and preview is visible, no post-swap retry needed
    if (synced && editorCursorSignal.smooth) {
      pendingCursorSyncRef.current = false;
    }
  }, [editorCursorSignal, navigateToEditorCursor]);

  const handleStageScroll = useCallback(() => {
    if (isRestoringScrollRef.current) return;
    const stage = stageRef.current;
    if (!stage) return;
    // Ignore collapsed/hidden states (e.g. display: none while editing on mobile)
    if (stage.clientHeight <= 0 || stage.scrollHeight <= stage.clientHeight) return;
    savedScrollRef.current = {
      top: stage.scrollTop,
      left: stage.scrollLeft,
    };
  }, []);

  const measureContent = useCallback(() => {
    const el = containerRef.current;
    if (!el) return;
    const firstPage = el.querySelector<HTMLElement>('section.docx');
    const wrapper = el.querySelector<HTMLElement>('.docx-wrapper');
    if (!firstPage && !wrapper) return;

    const rawPageWidth = firstPage?.offsetWidth || 0;
    const rawWrapperWidth = wrapper?.offsetWidth || 0;
    const rawContentHeight = wrapper?.offsetHeight || el.scrollHeight || 0;

    // Do not overwrite cached natural dimensions with zeros when hidden on mobile tabs
    if (rawPageWidth <= 0 && rawWrapperWidth <= 0 && rawContentHeight <= 0) {
      return;
    }

    const pageWidth = rawPageWidth || DEFAULT_PAGE_WIDTH_PX;
    const contentWidth = Math.max(pageWidth, rawWrapperWidth);
    const contentHeight = rawContentHeight;

    setNaturalSize((prev) =>
      prev.pageWidth === pageWidth &&
      prev.contentWidth === contentWidth &&
      prev.contentHeight === contentHeight
        ? prev
        : { pageWidth, contentWidth, contentHeight },
    );
  }, []);

  // Track preview stage visibility & width across window resizes, mobile tab switches, and divider drags
  useLayoutEffect(() => {
    const stage = stageRef.current;
    if (!stage) return;

    const handleStageResize = () => {
      const nextWidth = stage.clientWidth;
      const nextHeight = stage.clientHeight;
      const isVisible = nextWidth > 0 && nextHeight > 0;

      if (nextWidth > 0) {
        setStageWidth((prev) => (prev === nextWidth ? prev : nextWidth));
      }

      if (isVisible && !wasVisibleRef.current) {
        wasVisibleRef.current = true;
        measureContent();
        if (pendingCursorSyncRef.current && cursorSignalRef.current) {
          requestAnimationFrame(() => {
            if (navigateToEditorCursor(false)) {
              pendingCursorSyncRef.current = false;
            }
          });
        } else {
          const { top, left } = savedScrollRef.current;
          if (top > 0 || left > 0) {
            restoreScrollPosition(top, left);
          }
        }
      } else if (!isVisible) {
        wasVisibleRef.current = false;
      }
    };

    handleStageResize();

    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(handleStageResize);
    ro.observe(stage);
    return () => ro.disconnect();
  }, [measureContent, navigateToEditorCursor, restoreScrollPosition]);

  // Keep natural content height synced when fonts/diagrams finish laying out
  useEffect(() => {
    const el = containerRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => {
      measureContent();
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [measureContent, docxBytes]);

  // Double-buffered atomic DOCX rendering: renders entirely off-screen into a detached
  // staging node, applies KaTeX math and pre-decodes images, then swaps children in one
  // synchronous frame while keeping the edited area or saved scroll position locked in view.
  useEffect(() => {
    const el = containerRef.current;
    if (!el || !docxBytes) return;

    const currentRenderId = ++renderIdRef.current;
    const staging = document.createElement('div');

    renderAsync(
      docxBytes.buffer.slice(docxBytes.byteOffset, docxBytes.byteOffset + docxBytes.byteLength),
      staging,
      undefined,
      {
        className: 'docx',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        useBase64URL: true,
      },
    )
      .then(async () => {
        if (currentRenderId !== renderIdRef.current) return;

        enhancePreviewMath(staging, mathExpressions, {
          engine: mathEngine,
          libreOfficeCompat,
          katexOptions,
          bodyExpressions: bodyMathExpressions,
          footnoteExpressions: footnoteMathExpressions,
        });

        await predecodeStagingImages(staging);
        if (currentRenderId !== renderIdRef.current) return;

        const target = containerRef.current;
        if (!target) return;

        const stage = stageRef.current;
        const sizer = sizerRef.current;
        const isStageVisible = !!(stage && stage.clientHeight > 0);

        // Capture live scroll position only if stage is visible and not already mid-restore
        if (
          isStageVisible &&
          !isRestoringScrollRef.current &&
          stage.scrollHeight > stage.clientHeight
        ) {
          savedScrollRef.current = {
            top: stage.scrollTop,
            left: stage.scrollLeft,
          };
        }

        const { top: preserveTop, left: preserveLeft } = savedScrollRef.current;

        // Guard against transient scroll events fired while DOM children are replaced
        isRestoringScrollRef.current = true;

        // Keep outer sizer box tall enough during swap so the browser never clamps scrollTop
        const prevSizerHeight = sizer?.offsetHeight ?? 0;
        if (sizer && prevSizerHeight > 0) {
          sizer.style.minHeight = `${prevSizerHeight}px`;
        }

        // Atomic swap: replaces old rendered pages with new pages without ever clearing to blank
        target.replaceChildren(...Array.from(staging.childNodes));

        const pages = target.querySelectorAll('section.docx').length;
        setPageCount(pages);
        measureContent();

        if (isStageVisible) {
          // Restore previous scroll first so there is zero flash frame, then sync to edited section if needed
          stage.scrollTop = preserveTop;
          stage.scrollLeft = preserveLeft;

          if (pendingCursorSyncRef.current && cursorSignalRef.current) {
            pendingCursorSyncRef.current = false;
            const synced = navigateToEditorCursor(false);
            if (!synced) {
              restoreScrollPosition(preserveTop, preserveLeft);
            }
          } else {
            restoreScrollPosition(preserveTop, preserveLeft);
          }

          requestAnimationFrame(() => {
            if (sizer) sizer.style.minHeight = '';
          });
        } else {
          if (sizer) sizer.style.minHeight = '';
          isRestoringScrollRef.current = false;
        }
      })
      .catch((err) => {
        if (currentRenderId !== renderIdRef.current) return;
        isRestoringScrollRef.current = false;
        const target = containerRef.current;
        if (target) {
          setPageCount(0);
          const errBox = document.createElement('div');
          errBox.style.cssText = 'padding:24px;color:#b91c1c;font-size:13px;';
          errBox.textContent = `Preview renderer error: ${
            err instanceof Error ? err.message : String(err)
          }`;
          target.replaceChildren(errBox);
        }
      });
  }, [
    docxBytes,
    mathExpressions,
    bodyMathExpressions,
    footnoteMathExpressions,
    mathEngine,
    libreOfficeCompat,
    katexOptions,
    measureContent,
    navigateToEditorCursor,
    restoreScrollPosition,
  ]);

  const effectiveScale = computePreviewScale({
    stageWidth,
    pageWidth: naturalSize.pageWidth,
    zoomPercent: zoom,
  });

  const scaledBox = computeScaledBoxSize({
    contentWidth: naturalSize.contentWidth,
    contentHeight: naturalSize.contentHeight,
    scale: effectiveScale,
  });

  const handleFitWidth = () => {
    onZoomChange(DEFAULT_PREVIEW_ZOOM);
  };

  return (
    <div className="flex flex-col h-full bg-slate-100/80 dark:bg-slate-900/60">
      {/* Preview Toolbar */}
      <div className="flex items-center justify-between gap-2 px-3 sm:px-4 h-11 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0">
        <div className="flex items-center gap-2 text-xs text-slate-600 dark:text-slate-300 min-w-0 truncate">
          <FileText className="w-3.5 h-3.5 text-slate-400 shrink-0" aria-hidden="true" />
          <span className="font-medium text-slate-900 dark:text-slate-100 whitespace-nowrap">
            <span className="sm:hidden">Preview</span>
            <span className="hidden sm:inline">DOCX Preview</span>
          </span>
          {pageCount > 0 && !error && (
            <>
              <span aria-hidden="true" className="text-slate-300 dark:text-slate-700">
                ·
              </span>
              <span className="text-slate-500 dark:text-slate-400 tabular-nums whitespace-nowrap">
                {pageCount} {pageCount === 1 ? 'page' : 'pages'}
              </span>
            </>
          )}
          {isRendering && (
            <span className="inline-flex items-center gap-1 text-slate-500 dark:text-slate-400 whitespace-nowrap">
              <Loader2 className="w-3 h-3 animate-spin" aria-hidden="true" />
              <span className="hidden sm:inline">Updating</span>
            </span>
          )}
        </div>

        <div className="flex items-center gap-0.5 sm:gap-1 shrink-0">
          <button
            type="button"
            onClick={handleFitWidth}
            aria-label={`Fit preview to ${DEFAULT_PREVIEW_ZOOM}% of pane width`}
            title={`Fit to pane width (${DEFAULT_PREVIEW_ZOOM}%)`}
            className={`inline-flex items-center justify-center gap-1 min-h-[36px] sm:min-h-0 px-2 py-1 text-xs font-medium rounded transition-colors cursor-pointer whitespace-nowrap ${
              zoom === DEFAULT_PREVIEW_ZOOM
                ? 'text-blue-700 dark:text-blue-400 bg-blue-50/70 dark:bg-blue-950/40'
                : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
            }`}
          >
            <Maximize2 className="w-3 h-3" aria-hidden="true" />
            <span>Fit</span>
          </button>
          <span className="h-3.5 w-px bg-slate-200 dark:bg-slate-800 mx-0.5" aria-hidden="true" />
          <button
            type="button"
            onClick={() => onZoomChange(Math.max(MIN_PREVIEW_ZOOM, zoom - 10))}
            aria-label="Zoom out preview"
            className="min-w-[32px] min-h-[36px] sm:min-w-0 sm:min-h-0 px-2 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded transition-colors cursor-pointer"
          >
            −
          </button>
          <button
            type="button"
            onClick={() =>
              onZoomChange(zoom === DEFAULT_PREVIEW_ZOOM ? 100 : DEFAULT_PREVIEW_ZOOM)
            }
            title={`Click to reset zoom to ${DEFAULT_PREVIEW_ZOOM}%`}
            aria-label={`Current zoom ${zoom}%, click to reset`}
            className="min-h-[36px] sm:min-h-0 text-xs font-mono tabular-nums text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white w-10 text-center cursor-pointer"
          >
            {zoom}%
          </button>
          <button
            type="button"
            onClick={() => onZoomChange(Math.min(MAX_PREVIEW_ZOOM, zoom + 10))}
            aria-label="Zoom in preview"
            className="min-w-[32px] min-h-[36px] sm:min-w-0 sm:min-h-0 px-2 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded transition-colors cursor-pointer"
          >
            +
          </button>
        </div>
      </div>

      {/* Preview Stage */}
      <div
        ref={stageRef}
        onScroll={handleStageScroll}
        className={`flex-1 overflow-auto relative papermd-docx-stage ${
          isResizing ? 'pointer-events-none select-none' : ''
        }`}
        data-testid="docx-preview-stage"
      >
        {error ? (
          <div className="m-4 sm:m-6 p-4 rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 text-red-800 dark:text-red-200 text-sm flex items-start gap-3">
            <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" aria-hidden="true" />
            <div>
              <p className="font-semibold">Conversion error</p>
              <p className="mt-1 text-xs opacity-90">{error}</p>
            </div>
          </div>
        ) : !docxBytes ? (
          <div className="h-full flex flex-col items-center justify-center p-8 text-center text-slate-500 dark:text-slate-400">
            <FileText className="w-8 h-8 mb-3 opacity-40" aria-hidden="true" />
            <p className="text-sm font-medium text-slate-700 dark:text-slate-200">
              Your Word document preview will appear here
            </p>
            <p className="text-xs mt-1 max-w-xs">
              Start typing Markdown or open a .md file to generate a native .docx preview.
            </p>
          </div>
        ) : (
          <div
            ref={sizerRef}
            className="relative mx-auto"
            style={{
              width: scaledBox.width > 0 ? `${scaledBox.width}px` : '100%',
              height: scaledBox.height > 0 ? `${scaledBox.height}px` : undefined,
            }}
          >
            <div
              ref={containerRef}
              data-testid="docx-preview-content"
              style={{
                width: naturalSize.contentWidth > 0 ? `${naturalSize.contentWidth}px` : undefined,
                transform: `scale(${effectiveScale})`,
                transformOrigin: 'top left',
              }}
            />
          </div>
        )}
      </div>
    </div>
  );
}
