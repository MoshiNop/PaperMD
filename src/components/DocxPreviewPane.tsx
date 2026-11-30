import { renderAsync } from 'docx-preview';
import 'katex/dist/katex.min.css';
import { AlertTriangle, FileText, Loader2, Maximize2 } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import { enhancePreviewMath, type PreviewMathExpression } from '../utils/previewMath';

interface DocxPreviewPaneProps {
  docxBytes: Uint8Array | null;
  mathExpressions?: PreviewMathExpression[];
  mathEngine?: 'katex' | 'builtin';
  libreOfficeCompat?: boolean;
  katexOptions?: Record<string, unknown>;
  isRendering: boolean;
  error: string | null;
  zoom: number;
  onZoomChange: (zoom: number) => void;
  isResizing?: boolean;
}

export function DocxPreviewPane({
  docxBytes,
  mathExpressions = [],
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
  const containerRef = useRef<HTMLDivElement>(null);
  const [pageCount, setPageCount] = useState(0);

  useEffect(() => {
    const el = containerRef.current;
    if (!el || !docxBytes) return;

    let cancelled = false;
    el.innerHTML = '';

    renderAsync(
      docxBytes.buffer.slice(docxBytes.byteOffset, docxBytes.byteOffset + docxBytes.byteLength),
      el,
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
      .then(() => {
        if (cancelled || !el) return;
        enhancePreviewMath(el, mathExpressions, {
          engine: mathEngine,
          libreOfficeCompat,
          katexOptions,
        });
        const pages = el.querySelectorAll('section.docx').length;
        setPageCount(pages);
      })
      .catch((err) => {
        if (!cancelled && el) {
          setPageCount(0);
          el.innerHTML = `<div style="padding:24px;color:#b91c1c;font-size:13px;">Preview renderer error: ${
            err instanceof Error ? err.message : String(err)
          }</div>`;
        }
      });

    return () => {
      cancelled = true;
    };
  }, [docxBytes, mathExpressions, mathEngine, libreOfficeCompat, katexOptions]);

  const handleFitWidth = () => {
    const stage = stageRef.current;
    const firstPage = containerRef.current?.querySelector<HTMLElement>('section.docx');
    if (!stage || !firstPage) {
      onZoomChange(85);
      return;
    }
    const availableWidth = Math.max(300, stage.clientWidth - 48);
    const pageWidth = firstPage.offsetWidth || 794;
    const fitPct = Math.round(Math.min(130, Math.max(50, (availableWidth / pageWidth) * 100)));
    onZoomChange(fitPct);
  };

  return (
    <div className="flex flex-col h-full bg-slate-100/80 dark:bg-slate-900/60">
      {/* Preview Toolbar */}
      <div className="flex items-center justify-between gap-3 px-4 h-11 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0">
        <div className="flex items-center gap-2 text-xs text-slate-600 dark:text-slate-300 min-w-0 truncate">
          <FileText className="w-3.5 h-3.5 text-slate-400 shrink-0" aria-hidden="true" />
          <span className="font-medium text-slate-900 dark:text-slate-100 whitespace-nowrap">
            DOCX Preview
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
              Updating
            </span>
          )}
        </div>

        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={handleFitWidth}
            aria-label="Fit preview to pane width"
            title="Fit to pane width"
            className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded transition-colors cursor-pointer"
          >
            <Maximize2 className="w-3 h-3" aria-hidden="true" />
            <span className="hidden sm:inline">Fit</span>
          </button>
          <span className="h-3.5 w-px bg-slate-200 dark:bg-slate-800 mx-0.5" aria-hidden="true" />
          <button
            type="button"
            onClick={() => onZoomChange(Math.max(50, zoom - 10))}
            aria-label="Zoom out preview"
            className="px-2 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded transition-colors cursor-pointer"
          >
            −
          </button>
          <button
            type="button"
            onClick={() => onZoomChange(100)}
            title="Reset zoom to 100%"
            aria-label={`Current zoom ${zoom}%, click to reset to 100%`}
            className="text-xs font-mono tabular-nums text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white w-10 text-center cursor-pointer"
          >
            {zoom}%
          </button>
          <button
            type="button"
            onClick={() => onZoomChange(Math.min(130, zoom + 10))}
            aria-label="Zoom in preview"
            className="px-2 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded transition-colors cursor-pointer"
          >
            +
          </button>
        </div>
      </div>

      {/* Preview Stage */}
      <div
        ref={stageRef}
        className={`flex-1 overflow-auto relative papermd-docx-stage ${
          isResizing ? 'pointer-events-none select-none' : ''
        }`}
        data-testid="docx-preview-stage"
      >
        {error ? (
          <div className="m-6 p-4 rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 text-red-800 dark:text-red-200 text-sm flex items-start gap-3">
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
              Start typing Markdown on the left or drop a .md file to generate a native .docx preview.
            </p>
          </div>
        ) : (
          <div
            style={{
              transform: `scale(${zoom / 100})`,
              transformOrigin: 'top center',
            }}
            className="min-h-full transition-transform duration-150"
          >
            <div ref={containerRef} />
          </div>
        )}
      </div>
    </div>
  );
}
