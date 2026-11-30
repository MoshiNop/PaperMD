import {
  Download,
  FileCode2,
  Moon,
  SlidersHorizontal,
  Sun,
  Upload,
} from 'lucide-react';
import { type ChangeEvent, type DragEvent, useEffect, useMemo, useRef, useState } from 'react';
import { ConfigModal } from './components/ConfigModal';
import { DocxPreviewPane } from './components/DocxPreviewPane';
import { InspectorSidebar } from './components/InspectorSidebar';
import { MarkdownDocx } from './core/entry-browser';
import type { MarkdownDocxOptions, PaperMdWarning } from './core/types';
import { PLAYGROUND_SAMPLES } from './data/samples';

type MobileView = 'editor' | 'preview' | 'settings';

function PaperMdLogo() {
  return (
    <svg
      width="24"
      height="24"
      viewBox="0 0 24 24"
      fill="none"
      aria-hidden="true"
      className="shrink-0"
    >
      <path
        d="M5 3.5A1.5 1.5 0 0 1 6.5 2h7.879a1.5 1.5 0 0 1 1.06.44l3.121 3.12a1.5 1.5 0 0 1 .44 1.061V20.5a1.5 1.5 0 0 1-1.5 1.5h-11A1.5 1.5 0 0 1 5 20.5v-17Z"
        className="fill-blue-700 dark:fill-blue-600"
      />
      <path d="M14 2v4a1 1 0 0 0 1 1h4" className="fill-blue-400/50 dark:fill-blue-300/40" />
      <path
        d="M8.5 11.5h7M8.5 14.5h7M8.5 17.5h4.5"
        stroke="#FFFFFF"
        strokeWidth="1.6"
        strokeLinecap="round"
      />
    </svg>
  );
}

export default function App() {
  const initialSample = PLAYGROUND_SAMPLES[0];

  const [selectedSampleId, setSelectedSampleId] = useState(initialSample.id);
  const [markdown, setMarkdown] = useState(initialSample.markdown);
  const [fileName, setFileName] = useState('papermd-document');
  const [options, setOptions] = useState<MarkdownDocxOptions>({
    preset: initialSample.preset,
    gfm: true,
    math: { engine: 'katex', libreOfficeCompat: false },
    ...(initialSample.options ?? {}),
  });

  const [docxBytes, setDocxBytes] = useState<Uint8Array | null>(null);
  const [warnings, setWarnings] = useState<PaperMdWarning[]>([]);
  const [convertError, setConvertError] = useState<string | null>(null);
  const [isRendering, setIsRendering] = useState(false);

  const [zoom, setZoom] = useState(85);
  const [showInspector, setShowInspector] = useState(true);
  const [showConfigModal, setShowConfigModal] = useState(false);
  const [mobileView, setMobileView] = useState<MobileView>('editor');
  const [isDragOver, setIsDragOver] = useState(false);
  const [darkMode, setDarkMode] = useState(false);

  const renderSeqRef = useRef(0);

  // Sync Tailwind v4 dark class on <html>
  useEffect(() => {
    const root = document.documentElement;
    if (darkMode) root.classList.add('dark');
    else root.classList.remove('dark');
  }, [darkMode]);

  // Debounced client-side Markdown → DOCX compilation
  useEffect(() => {
    const seq = ++renderSeqRef.current;
    setIsRendering(true);

    const timer = setTimeout(async () => {
      try {
        const converter = new MarkdownDocx(markdown, {
          ...options,
          deterministic: false,
        });
        const bytes = await converter.toUint8Array();
        if (seq !== renderSeqRef.current) return;
        setDocxBytes(bytes);
        setWarnings([...converter.warnings]);
        setConvertError(null);
      } catch (err) {
        if (seq !== renderSeqRef.current) return;
        setConvertError(err instanceof Error ? err.message : String(err));
      } finally {
        if (seq === renderSeqRef.current) {
          setIsRendering(false);
        }
      }
    }, 180);

    return () => clearTimeout(timer);
  }, [markdown, options]);

  const stats = useMemo(() => {
    const trimmed = markdown.trim();
    const words = trimmed ? trimmed.split(/\s+/).length : 0;
    const lines = markdown ? markdown.split('\n').length : 0;
    return { words, lines };
  }, [markdown]);

  const handleSampleSelect = (sampleId: string) => {
    const sample = PLAYGROUND_SAMPLES.find((s) => s.id === sampleId);
    if (!sample) return;
    setSelectedSampleId(sample.id);
    setMarkdown(sample.markdown);
    setFileName(sample.id);
    setOptions({
      preset: sample.preset,
      gfm: true,
      math: { engine: 'katex', libreOfficeCompat: false },
      ...(sample.options ?? {}),
    });
  };

  const handleDownloadDocx = async () => {
    let bytes = docxBytes;
    if (!bytes) {
      const converter = new MarkdownDocx(markdown, options);
      bytes = await converter.toUint8Array();
    }
    const blob = new Blob([bytes as BlobPart], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${fileName.replace(/\.docx$/i, '') || 'document'}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const loadMarkdownFile = async (file: File) => {
    const text = await file.text();
    setMarkdown(text);
    setFileName(file.name.replace(/\.(md|markdown|txt)$/i, '') || 'document');
    setSelectedSampleId('custom');
  };

  const handleFileInputChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) await loadMarkdownFile(file);
    e.target.value = '';
  };

  const handleDrop = async (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragOver(false);
    const file = e.dataTransfer.files?.[0];
    if (file && /\.(md|markdown|txt)$/i.test(file.name)) {
      await loadMarkdownFile(file);
    }
  };

  return (
    <div className="h-screen flex flex-col overflow-hidden bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      {/* Top Bar — Clean 3-Zone Contract */}
      <header className="h-14 px-4 lg:px-6 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-between gap-6 shrink-0">
        {/* Zone 1: Brand wordmark + simple logo */}
        <div className="flex items-center gap-2.5 shrink-0">
          <PaperMdLogo />
          <span className="font-display text-lg font-bold tracking-tight text-slate-900 dark:text-white whitespace-nowrap">
            PaperMD
          </span>
        </div>

        {/* Zone 2: Sample switcher (single-line text links on desktop) */}
        <nav
          aria-label="Sample documents"
          className="hidden md:flex items-center gap-5 text-sm font-medium"
        >
          {PLAYGROUND_SAMPLES.map((sample) => (
            <button
              key={sample.id}
              type="button"
              onClick={() => handleSampleSelect(sample.id)}
              className={`py-1 whitespace-nowrap shrink-0 transition-colors border-b-2 ${
                selectedSampleId === sample.id
                  ? 'border-blue-700 dark:border-blue-500 text-slate-950 dark:text-white'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
              }`}
            >
              {sample.label}
            </button>
          ))}
        </nav>

        {/* Zone 3: Primary Export Action + quiet utility triggers */}
        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setShowConfigModal(true)}
            aria-label="Open Config JSON"
            title="Config JSON"
            className="hidden sm:inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
          >
            <FileCode2 className="w-3.5 h-3.5" aria-hidden="true" />
            Config JSON
          </button>

          <button
            type="button"
            onClick={() => setShowInspector((v) => !v)}
            aria-label={showInspector ? 'Hide formatting panel' : 'Show formatting panel'}
            aria-pressed={showInspector}
            title="Toggle formatting panel"
            className="hidden lg:inline-flex items-center justify-center w-9 h-9 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors"
          >
            <SlidersHorizontal className="w-4 h-4" aria-hidden="true" />
          </button>

          <button
            type="button"
            onClick={() => setDarkMode((d) => !d)}
            aria-label={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
            title={darkMode ? 'Light mode' : 'Dark mode'}
            className="inline-flex items-center justify-center w-9 h-9 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors"
          >
            {darkMode ? (
              <Sun className="w-4 h-4" aria-hidden="true" />
            ) : (
              <Moon className="w-4 h-4" aria-hidden="true" />
            )}
          </button>

          <button
            type="button"
            onClick={handleDownloadDocx}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg bg-blue-700 hover:bg-blue-800 text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            Download .docx
          </button>
        </div>
      </header>

      {/* Mobile View Switcher (< lg) */}
      <div className="flex lg:hidden items-center justify-between gap-2 px-3 py-2 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0">
        <div
          role="tablist"
          aria-label="Workspace view"
          className="grid grid-cols-3 gap-1 p-1 bg-slate-100 dark:bg-slate-800 rounded-lg flex-1"
        >
          {(
            [
              { id: 'editor', label: 'Markdown' },
              { id: 'preview', label: 'Preview' },
              { id: 'settings', label: 'Settings' },
            ] as const
          ).map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={mobileView === tab.id}
              onClick={() => setMobileView(tab.id)}
              className={`px-1.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                mobileView === tab.id
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-xs'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <select
          aria-label="Choose sample document"
          value={selectedSampleId}
          onChange={(e) => handleSampleSelect(e.target.value)}
          className="md:hidden max-w-[116px] truncate px-2 py-1.5 text-xs rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
        >
          {PLAYGROUND_SAMPLES.map((s) => (
            <option key={s.id} value={s.id}>
              {s.label}
            </option>
          ))}
          {selectedSampleId === 'custom' && <option value="custom">Uploaded File</option>}
        </select>
      </div>

      {/* Main Split Workspace */}
      <main className="flex-1 min-h-0 flex overflow-hidden">
        {/* Left Pane: Markdown Editor */}
        <section
          aria-label="Markdown editor"
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragOver(true);
          }}
          onDragLeave={() => setIsDragOver(false)}
          onDrop={handleDrop}
          className={`flex-col min-w-0 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 relative ${
            mobileView === 'editor' ? 'flex flex-1' : 'hidden lg:flex lg:flex-1'
          }`}
        >
          {/* Editor Toolbar */}
          <div className="flex items-center justify-between gap-3 px-4 h-11 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0">
            <div className="flex items-center gap-2 text-xs text-slate-500 dark:text-slate-400 truncate">
              <span className="font-medium text-slate-900 dark:text-slate-100">Markdown</span>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">{stats.words.toLocaleString()} words</span>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">{stats.lines.toLocaleString()} lines</span>
              {warnings.length > 0 && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-amber-700 dark:text-amber-400 font-medium tabular-nums">
                    {warnings.length} warning{warnings.length > 1 ? 's' : ''}
                  </span>
                </>
              )}
            </div>

            <div className="flex items-center gap-2 shrink-0">
              <label className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium rounded-md text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer transition-colors whitespace-nowrap">
                <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                Open .md
                <input
                  type="file"
                  accept=".md,.markdown,.txt"
                  onChange={handleFileInputChange}
                  className="sr-only"
                />
              </label>
            </div>
          </div>

          <textarea
            aria-label="Markdown source input"
            value={markdown}
            onChange={(e) => setMarkdown(e.target.value)}
            spellCheck={false}
            placeholder="Write or paste Markdown here, or drop a .md file..."
            className="editor-mono flex-1 w-full p-5 bg-white dark:bg-slate-950 text-[13px] leading-6 text-slate-800 dark:text-slate-200 focus:outline-none resize-none"
          />

          {isDragOver && (
            <div className="absolute inset-0 z-10 bg-blue-50/90 dark:bg-blue-950/85 border-2 border-dashed border-blue-600 flex items-center justify-center pointer-events-none">
              <p className="text-sm font-semibold text-blue-800 dark:text-blue-200">
                Drop Markdown file to load into PaperMD
              </p>
            </div>
          )}
        </section>

        {/* Center/Right Pane: Live DOCX Preview */}
        <section
          aria-label="Live DOCX preview"
          className={`flex-col min-w-0 ${
            mobileView === 'preview' ? 'flex flex-1' : 'hidden lg:flex lg:flex-1'
          }`}
        >
          <DocxPreviewPane
            docxBytes={docxBytes}
            isRendering={isRendering}
            error={convertError}
            zoom={zoom}
            onZoomChange={setZoom}
          />
        </section>

        {/* Right Inspector Sidebar */}
        <div
          className={`${
            mobileView === 'settings'
              ? 'block w-full lg:w-[300px] shrink-0'
              : showInspector
                ? 'hidden lg:block lg:w-[300px] shrink-0'
                : 'hidden'
          }`}
        >
          <InspectorSidebar
            options={options}
            onChange={setOptions}
            onResetTheme={() =>
              setOptions({
                ...options,
                preset: 'default',
                theme: {},
              })
            }
          />
        </div>
      </main>

      {/* Config JSON Modal */}
      <ConfigModal
        open={showConfigModal}
        options={options}
        onClose={() => setShowConfigModal(false)}
        onApply={(next) => setOptions(next)}
      />
    </div>
  );
}
