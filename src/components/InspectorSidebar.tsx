import { BookmarkPlus, FileCode2, RotateCcw, Trash2 } from 'lucide-react';
import { useEffect, useState } from 'react';
import { defaultTheme, resolveTheme } from '../core/themes';
import type {
  IMarkdownTheme,
  MarkdownDocxOptions,
  PageSizePreset,
  ThemePresetName,
  TocOptions,
} from '../core/types';

interface InspectorSidebarProps {
  options: MarkdownDocxOptions;
  onChange: (next: MarkdownDocxOptions) => void;
  onResetTheme: () => void;
  fileName?: string;
  onFileNameChange?: (name: string) => void;
  onOpenConfigJson?: () => void;
}

type TabId = 'theme' | 'page' | 'engine';

const COLOR_FIELDS: Array<{ key: keyof IMarkdownTheme; label: string; fallback?: string }> = [
  { key: 'bodyColor', label: 'Body text', fallback: '1F2328' },
  { key: 'heading1', label: 'Heading 1' },
  { key: 'heading2', label: 'Heading 2' },
  { key: 'heading3', label: 'Heading 3' },
  { key: 'heading4', label: 'Heading 4' },
  { key: 'heading5', label: 'Heading 5' },
  { key: 'heading6', label: 'Heading 6' },
  { key: 'link', label: 'Hyperlink' },
  { key: 'code', label: 'Code text' },
  { key: 'codespan', label: 'Inline code' },
  { key: 'codeBackground', label: 'Code fill' },
  { key: 'blockquote', label: 'Quote text' },
  { key: 'blockquoteBackground', label: 'Quote fill' },
  { key: 'del', label: 'Strikethrough' },
  { key: 'hr', label: 'Rule (HR)' },
  { key: 'html', label: 'HTML block' },
  { key: 'tag', label: 'HTML tag' },
  { key: 'border', label: 'Borders' },
  { key: 'tableHeaderBackground', label: 'Table header' },
  { key: 'tableBandedRowBackground', label: 'Table banded row', fallback: 'F8FAFC' },
];

const SIZE_FIELDS: Array<{ key: keyof IMarkdownTheme; label: string; min: number; max: number; step?: number }> = [
  { key: 'bodySize', label: 'Body (pt)', min: 8, max: 24 },
  { key: 'heading1Size', label: 'H1 (pt)', min: 10, max: 36 },
  { key: 'heading2Size', label: 'H2 (pt)', min: 10, max: 32 },
  { key: 'heading3Size', label: 'H3 (pt)', min: 9, max: 28 },
  { key: 'heading4Size', label: 'H4 (pt)', min: 9, max: 24 },
  { key: 'heading5Size', label: 'H5 (pt)', min: 8, max: 22 },
  { key: 'heading6Size', label: 'H6 (pt)', min: 8, max: 22 },
  { key: 'codeSize', label: 'Code (pt)', min: 7, max: 18 },
  { key: 'spaceSize', label: 'Space (pt)', min: 0, max: 24 },
  { key: 'lineSpacing', label: 'Line spacing', min: 1.0, max: 2.5, step: 0.05 },
];

const PRESETS: Array<{ id: ThemePresetName; label: string }> = [
  { id: 'default', label: 'Default' },
  { id: 'academic', label: 'Academic' },
  { id: 'report', label: 'Report' },
  { id: 'minimal', label: 'Minimal' },
];

const CUSTOM_PRESETS_STORAGE_KEY = 'papermd:custom-presets:v1';

interface SavedCustomPreset {
  id: string;
  name: string;
  options: MarkdownDocxOptions;
}

function sanitizeOptionsForStorage(opts: MarkdownDocxOptions): MarkdownDocxOptions {
  const {
    imageAdapter: _ia,
    imageResolver: _ir,
    diagramRenderer: _dr,
    referenceDoc: _rd,
    plugins: _pl,
    onWarning: _ow,
    ...serializable
  } = opts;
  return serializable;
}

function loadCustomPresets(): SavedCustomPreset[] {
  if (typeof window === 'undefined') return [];
  try {
    const raw = window.localStorage.getItem(CUSTOM_PRESETS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is SavedCustomPreset =>
        Boolean(item && typeof item.id === 'string' && typeof item.name === 'string' && item.options),
    );
  } catch {
    return [];
  }
}

function persistCustomPresets(list: SavedCustomPreset[]): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(CUSTOM_PRESETS_STORAGE_KEY, JSON.stringify(list));
  } catch {
    // Ignore storage quota / privacy mode errors
  }
}

interface HexColorInputProps {
  label: string;
  effectiveHex: string;
  onCommit: (hex: string | undefined) => void;
}

function HexColorInput({ label, effectiveHex, onCommit }: HexColorInputProps) {
  const normalizedProp = effectiveHex.replace(/^#/, '').slice(0, 6).toUpperCase();
  const [draftHex, setDraftHex] = useState(normalizedProp);
  const [isFocused, setIsFocused] = useState(false);

  useEffect(() => {
    if (!isFocused) {
      setDraftHex(normalizedProp);
    }
  }, [normalizedProp, isFocused]);

  const pickerHex = /^[0-9a-f]{6}$/i.test(draftHex)
    ? draftHex
    : /^[0-9a-f]{6}$/i.test(normalizedProp)
      ? normalizedProp
      : '000000';

  return (
    <label className="block space-y-1">
      <span className="text-slate-600 dark:text-slate-400 truncate block">{label}</span>
      <div className="flex items-center gap-1.5">
        <input
          type="color"
          aria-label={`${label} color picker`}
          value={`#${pickerHex}`}
          onChange={(e) => {
            const picked = e.target.value.replace(/^#/, '').toUpperCase();
            setDraftHex(picked);
            onCommit(picked);
          }}
          className="w-6 h-6 rounded border border-slate-200 dark:border-slate-700 cursor-pointer bg-transparent shrink-0"
        />
        <input
          type="text"
          aria-label={`${label} hex value`}
          value={draftHex}
          placeholder={normalizedProp}
          maxLength={6}
          onFocus={() => setIsFocused(true)}
          onChange={(e) => {
            const cleaned = e.target.value.replace(/[^0-9a-f]/gi, '').slice(0, 6).toUpperCase();
            setDraftHex(cleaned);
            if (/^[0-9a-f]{6}$/i.test(cleaned)) {
              onCommit(cleaned);
            }
          }}
          onBlur={() => {
            setIsFocused(false);
            if (draftHex.length === 0) {
              onCommit(undefined);
              setDraftHex(normalizedProp);
            } else if (/^[0-9a-f]{6}$/i.test(draftHex)) {
              onCommit(draftHex.toUpperCase());
            } else {
              setDraftHex(normalizedProp);
            }
          }}
          className="w-full px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-[11px] uppercase tabular-nums text-slate-900 dark:text-slate-100"
        />
      </div>
    </label>
  );
}

export function InspectorSidebar({
  options,
  onChange,
  onResetTheme,
  fileName,
  onFileNameChange,
  onOpenConfigJson,
}: InspectorSidebarProps) {
  const [activeTab, setActiveTab] = useState<TabId>('theme');
  const [customPresets, setCustomPresets] = useState<SavedCustomPreset[]>(() =>
    loadCustomPresets(),
  );
  const [activeCustomPresetId, setActiveCustomPresetId] = useState<string | null>(null);
  const [newPresetName, setNewPresetName] = useState('');

  const preset = options.preset ?? 'default';
  const effectiveTheme = resolveTheme(options.theme, preset);

  const updateTheme = <K extends keyof IMarkdownTheme>(
    key: K,
    value: IMarkdownTheme[K] | undefined,
  ) => {
    setActiveCustomPresetId(null);
    const nextTheme = { ...(options.theme ?? {}) };
    if (value === undefined) {
      delete nextTheme[key];
    } else {
      nextTheme[key] = value;
    }
    onChange({
      ...options,
      theme: nextTheme,
    });
  };

  const selectPreset = (nextPreset: ThemePresetName) => {
    setActiveCustomPresetId(null);
    onChange({
      ...options,
      preset: nextPreset,
      theme: {},
    });
  };

  const handleSaveCustomPreset = () => {
    const trimmed = newPresetName.trim();
    if (!trimmed) return;
    const item: SavedCustomPreset = {
      id: `custom-${Date.now().toString(36)}`,
      name: trimmed,
      options: sanitizeOptionsForStorage(options),
    };
    const nextList = [...customPresets, item];
    setCustomPresets(nextList);
    persistCustomPresets(nextList);
    setActiveCustomPresetId(item.id);
    setNewPresetName('');
  };

  const handleApplyCustomPreset = (item: SavedCustomPreset) => {
    setActiveCustomPresetId(item.id);
    onChange({
      ...sanitizeOptionsForStorage(item.options),
    });
  };

  const handleDeleteCustomPreset = (id: string) => {
    const nextList = customPresets.filter((p) => p.id !== id);
    setCustomPresets(nextList);
    persistCustomPresets(nextList);
    if (activeCustomPresetId === id) {
      setActiveCustomPresetId(null);
    }
  };

  const updatePage = (patch: Partial<NonNullable<MarkdownDocxOptions['page']>>) => {
    onChange({
      ...options,
      page: {
        ...(options.page ?? {}),
        ...patch,
      },
    });
  };

  const updateMath = (patch: Partial<NonNullable<MarkdownDocxOptions['math']>>) => {
    onChange({
      ...options,
      math: {
        ...(options.math ?? { engine: 'katex' }),
        ...patch,
      },
    });
  };

  const codeHighlightObj =
    typeof options.codeHighlight === 'object'
      ? options.codeHighlight
      : { enabled: options.codeHighlight !== false, lineNumbers: false, wrapLines: true };

  const tocEnabled =
    typeof options.toc === 'boolean'
      ? options.toc
      : !!(options.toc && options.toc.enabled !== false);

  const tocObj: TocOptions =
    typeof options.toc === 'object' && options.toc
      ? options.toc
      : {
          enabled: tocEnabled,
          title: 'Table of Contents',
          maxDepth: 3,
          updateOnOpen: true,
        };

  return (
    <aside
      aria-label="Document formatting and options"
      className="flex flex-col h-full bg-white dark:bg-slate-900 lg:border-l border-slate-200 dark:border-slate-800 text-slate-900 dark:text-slate-100"
    >
      {/* Segmented Tabs */}
      <div className="p-2.5 border-b border-slate-200 dark:border-slate-800 shrink-0">
        <div
          role="tablist"
          aria-label="Inspector sections"
          className="grid grid-cols-3 gap-1 p-1 bg-slate-100 dark:bg-slate-800/80 rounded-lg"
        >
          {(
            [
              { id: 'theme', label: 'Theme' },
              { id: 'page', label: 'Page' },
              { id: 'engine', label: 'Options' },
            ] as const
          ).map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={activeTab === tab.id}
              onClick={() => setActiveTab(tab.id)}
              className={`min-h-[38px] sm:min-h-0 px-2.5 py-2 sm:py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                activeTab === tab.id
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-xs'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>
      </div>

      {/* Scrollable Inspector Content */}
      <div className="flex-1 overflow-y-auto p-4 pb-6 space-y-6 text-xs">
        {/* Compact Export Filename & Config JSON bar on mobile/tablet where top bar hides them */}
        {(onFileNameChange || onOpenConfigJson) && (
          <div className="xl:hidden flex flex-col sm:flex-row sm:items-end gap-2.5 pb-4 border-b border-slate-200 dark:border-slate-800">
            {onFileNameChange && (
              <label className="block flex-1 space-y-1">
                <span className="text-slate-600 dark:text-slate-400">Export filename</span>
                <div className="flex items-center rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 px-2.5 py-2 sm:py-1.5">
                  <input
                    type="text"
                    aria-label="Mobile export filename"
                    value={fileName ?? ''}
                    onChange={(e) => onFileNameChange(e.target.value)}
                    className="w-full bg-transparent text-sm sm:text-xs text-slate-900 dark:text-slate-100 focus:outline-none truncate"
                  />
                  <span className="text-slate-400 dark:text-slate-500 select-none text-xs">
                    .docx
                  </span>
                </div>
              </label>
            )}
            {onOpenConfigJson && (
              <button
                type="button"
                onClick={onOpenConfigJson}
                className="sm:hidden inline-flex items-center justify-center gap-1.5 min-h-[40px] px-3 py-2 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap cursor-pointer"
              >
                <FileCode2 className="w-3.5 h-3.5" aria-hidden="true" />
                Config JSON
              </button>
            )}
          </div>
        )}
        {activeTab === 'theme' && (
          <>
            {/* Theme Preset */}
            <section className="space-y-2.5">
              <div className="flex items-center justify-between">
                <h2 className="font-semibold text-slate-900 dark:text-slate-100">Theme Preset</h2>
                <button
                  type="button"
                  onClick={() => {
                    setActiveCustomPresetId(null);
                    onResetTheme();
                  }}
                  className="inline-flex items-center gap-1 text-[11px] text-slate-500 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100 transition-colors cursor-pointer"
                >
                  <RotateCcw className="w-3 h-3" aria-hidden="true" />
                  Reset
                </button>
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                {PRESETS.map((p) => (
                  <button
                    key={p.id}
                    type="button"
                    onClick={() => selectPreset(p.id)}
                    aria-pressed={!activeCustomPresetId && preset === p.id}
                    className={`px-3 py-2 rounded-md border text-left font-medium transition-colors cursor-pointer ${
                      !activeCustomPresetId && preset === p.id
                        ? 'border-blue-600 bg-blue-50/70 text-blue-800 dark:border-blue-500 dark:bg-blue-950/50 dark:text-blue-200'
                        : 'border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800'
                    }`}
                  >
                    {p.label}
                  </button>
                ))}
              </div>

              {/* Saved Custom Presets */}
              {customPresets.length > 0 && (
                <div className="space-y-1 pt-1">
                  <span className="text-[11px] text-slate-500 dark:text-slate-400 block">
                    Saved presets
                  </span>
                  <div className="space-y-1">
                    {customPresets.map((cp) => (
                      <div
                        key={cp.id}
                        className={`flex items-center justify-between gap-1 rounded-md border px-2.5 py-1.5 transition-colors ${
                          activeCustomPresetId === cp.id
                            ? 'border-blue-600 bg-blue-50/70 text-blue-800 dark:border-blue-500 dark:bg-blue-950/50 dark:text-blue-200'
                            : 'border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800'
                        }`}
                      >
                        <button
                          type="button"
                          onClick={() => handleApplyCustomPreset(cp)}
                          className="flex-1 text-left font-medium truncate cursor-pointer"
                        >
                          {cp.name}
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteCustomPreset(cp.id)}
                          aria-label={`Delete custom preset ${cp.name}`}
                          title="Delete preset"
                          className="p-0.5 rounded text-slate-400 hover:text-red-600 dark:hover:text-red-400 transition-colors cursor-pointer shrink-0"
                        >
                          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              <div className="flex items-center gap-1.5 pt-0.5">
                <input
                  type="text"
                  aria-label="Custom preset name"
                  placeholder="Save current as preset…"
                  value={newPresetName}
                  onChange={(e) => setNewPresetName(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      handleSaveCustomPreset();
                    }
                  }}
                  className="flex-1 min-w-0 px-2.5 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-500/40"
                />
                <button
                  type="button"
                  onClick={handleSaveCustomPreset}
                  disabled={!newPresetName.trim()}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-45 disabled:pointer-events-none font-medium transition-colors cursor-pointer shrink-0"
                >
                  <BookmarkPlus className="w-3.5 h-3.5" aria-hidden="true" />
                  Save
                </button>
              </div>
            </section>

            {/* Fonts & Paragraph Layout */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Typography &amp; Fonts</h2>
              {(
                [
                  { key: 'bodyFont', label: 'Body font', placeholder: 'Times New Roman' },
                  { key: 'headingFont', label: 'Heading font', placeholder: 'Arial' },
                  { key: 'codeFont', label: 'Code font', placeholder: 'Courier New' },
                  { key: 'blockquoteFont', label: 'Quote font', placeholder: 'Georgia' },
                  { key: 'csFont', label: 'Complex script font', placeholder: 'Tahoma' },
                ] as const
              ).map((f) => (
                <label key={f.key} className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">{f.label}</span>
                  <input
                    type="text"
                    value={(effectiveTheme[f.key] as string | undefined) ?? ''}
                    placeholder={f.placeholder}
                    onChange={(e) => updateTheme(f.key, e.target.value || undefined)}
                    className="w-full px-2.5 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-500/40"
                  />
                </label>
              ))}

              <div className="grid grid-cols-2 gap-2.5 pt-1">
                <label className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">Body alignment</span>
                  <select
                    value={effectiveTheme.bodyAlign ?? 'left'}
                    onChange={(e) =>
                      updateTheme(
                        'bodyAlign',
                        e.target.value as 'left' | 'justify' | 'center' | 'right',
                      )
                    }
                    className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                  >
                    <option value="left">Left</option>
                    <option value="justify">Justify</option>
                    <option value="center">Center</option>
                    <option value="right">Right</option>
                  </select>
                </label>

                <label className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">First-line indent</span>
                  <input
                    type="text"
                    placeholder="e.g. 0.5in"
                    value={
                      effectiveTheme.firstLineIndent != null
                        ? String(effectiveTheme.firstLineIndent)
                        : ''
                    }
                    onChange={(e) => updateTheme('firstLineIndent', e.target.value || undefined)}
                    className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-500/40"
                  />
                </label>
              </div>

              <label className="flex items-center justify-between gap-2 cursor-pointer pt-1">
                <span className="text-slate-700 dark:text-slate-300">Page break before H1</span>
                <input
                  type="checkbox"
                  checked={!!effectiveTheme.heading1PageBreakBefore}
                  onChange={(e) => updateTheme('heading1PageBreakBefore', e.target.checked)}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
            </section>

            {/* Sizes & Spacing */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Sizes &amp; Spacing</h2>
              <div className="grid grid-cols-2 gap-2.5">
                {SIZE_FIELDS.map((sf) => (
                  <label key={sf.key} className="block space-y-1">
                    <span className="text-slate-600 dark:text-slate-400">{sf.label}</span>
                    <input
                      type="number"
                      min={sf.min}
                      max={sf.max}
                      step={sf.step ?? 1}
                      value={Number(effectiveTheme[sf.key] ?? defaultTheme[sf.key] ?? 12)}
                      onChange={(e) => {
                        const v = parseFloat(e.target.value);
                        if (!Number.isNaN(v)) updateTheme(sf.key, v as never);
                      }}
                      className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono tabular-nums text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-500/40"
                    />
                  </label>
                ))}
              </div>
              <div className="space-y-2 pt-1">
                <label className="flex items-center justify-between gap-2 cursor-pointer">
                  <span className="text-slate-700 dark:text-slate-300">Underline links</span>
                  <input
                    type="checkbox"
                    checked={effectiveTheme.linkUnderline !== false}
                    onChange={(e) => updateTheme('linkUnderline', e.target.checked)}
                    className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                  />
                </label>
                <label className="flex items-center justify-between gap-2 cursor-pointer">
                  <span className="text-slate-700 dark:text-slate-300">Collapse empty lines</span>
                  <input
                    type="checkbox"
                    checked={!!effectiveTheme.collapseEmptyLines}
                    onChange={(e) => updateTheme('collapseEmptyLines', e.target.checked)}
                    className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                  />
                </label>
              </div>
            </section>

            {/* Colors */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Colors (hex)</h2>
              <div className="grid grid-cols-2 gap-2">
                {COLOR_FIELDS.map((cf) => {
                  const hexVal = String(
                    effectiveTheme[cf.key] ?? defaultTheme[cf.key] ?? cf.fallback ?? '000000',
                  )
                    .replace(/^#/, '')
                    .slice(0, 6);
                  return (
                    <HexColorInput
                      key={cf.key}
                      label={cf.label}
                      effectiveHex={hexVal}
                      onCommit={(nextHex) => updateTheme(cf.key, nextHex as never)}
                    />
                  );
                })}
              </div>
            </section>
          </>
        )}

        {activeTab === 'page' && (
          <>
            {/* Page Size & Orientation */}
            <section className="space-y-3">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Page Geometry</h2>
              <div className="grid grid-cols-2 gap-2.5">
                <label className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">Page size</span>
                  <select
                    value={options.page?.size ?? 'A4'}
                    onChange={(e) => {
                      const nextSize = e.target.value as PageSizePreset;
                      if (nextSize === 'Custom') {
                        updatePage({
                          size: 'Custom',
                          width: options.page?.width ?? '21cm',
                          height: options.page?.height ?? '29.7cm',
                        });
                      } else {
                        updatePage({ size: nextSize });
                      }
                    }}
                    className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                  >
                    <option value="A4">A4 (210×297 mm)</option>
                    <option value="Letter">Letter (8.5×11 in)</option>
                    <option value="Legal">Legal (8.5×14 in)</option>
                    <option value="A5">A5 (148×210 mm)</option>
                    <option value="Custom">Custom size</option>
                  </select>
                </label>

                <label className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">Orientation</span>
                  <select
                    value={options.page?.orientation ?? 'portrait'}
                    onChange={(e) =>
                      updatePage({ orientation: e.target.value as 'portrait' | 'landscape' })
                    }
                    className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                  >
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </label>
              </div>

              {options.page?.size === 'Custom' && (
                <div className="grid grid-cols-2 gap-2.5">
                  <label className="block space-y-1">
                    <span className="text-slate-600 dark:text-slate-400">Width</span>
                    <input
                      type="text"
                      placeholder="e.g. 21cm"
                      value={options.page?.width != null ? String(options.page.width) : ''}
                      onChange={(e) => updatePage({ width: e.target.value || undefined })}
                      className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-slate-900 dark:text-slate-100"
                    />
                  </label>
                  <label className="block space-y-1">
                    <span className="text-slate-600 dark:text-slate-400">Height</span>
                    <input
                      type="text"
                      placeholder="e.g. 29.7cm"
                      value={options.page?.height != null ? String(options.page.height) : ''}
                      onChange={(e) => updatePage({ height: e.target.value || undefined })}
                      className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-slate-900 dark:text-slate-100"
                    />
                  </label>
                </div>
              )}

              <label className="flex items-center justify-between gap-2 cursor-pointer pt-0.5">
                <span className="text-slate-700 dark:text-slate-300">Standalone cover page</span>
                <input
                  type="checkbox"
                  checked={!!options.page?.coverPage}
                  onChange={(e) => updatePage({ coverPage: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
            </section>

            {/* Margins */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Margins</h2>
              <label className="block space-y-1">
                <span className="text-slate-600 dark:text-slate-400">
                  Shorthand (pt, cm, in)
                </span>
                <input
                  type="text"
                  placeholder="e.g. 2cm or 1in 0.75in"
                  value={effectiveTheme.margin != null ? String(effectiveTheme.margin) : ''}
                  onChange={(e) => updateTheme('margin', e.target.value || undefined)}
                  className="w-full px-2.5 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-slate-900 dark:text-slate-100"
                />
              </label>
              <div className="grid grid-cols-2 gap-2">
                {(
                  [
                    { key: 'marginTop', label: 'Top' },
                    { key: 'marginRight', label: 'Right' },
                    { key: 'marginBottom', label: 'Bottom' },
                    { key: 'marginLeft', label: 'Left' },
                  ] as const
                ).map((m) => (
                  <label key={m.key} className="block space-y-1">
                    <span className="text-slate-600 dark:text-slate-400">{m.label}</span>
                    <input
                      type="text"
                      placeholder="1in"
                      value={effectiveTheme[m.key] != null ? String(effectiveTheme[m.key]) : ''}
                      onChange={(e) => updateTheme(m.key, e.target.value || undefined)}
                      className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono text-slate-900 dark:text-slate-100"
                    />
                  </label>
                ))}
              </div>
            </section>

            {/* Headers & Footers */}
            <section className="space-y-3 pt-4 border-t border-slate-200 dark:border-slate-800">
              <div className="space-y-0.5">
                <h2 className="font-semibold text-slate-900 dark:text-slate-100">
                  Headers &amp; Footers
                </h2>
                <p className="text-[11px] text-slate-500 dark:text-slate-400">
                  Supports {'{{title}}'}, {'{{author}}'}, {'{{date}}'}, {'{{page}}'}, {'{{pages}}'}
                </p>
              </div>

              {/* Header toggle */}
              <div className="space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-slate-700 dark:text-slate-300 font-medium">
                    Document header
                  </span>
                  <button
                    type="button"
                    role="switch"
                    aria-label="Enable document header"
                    aria-checked={!!options.page?.header}
                    onClick={() =>
                      updatePage({
                        header: options.page?.header
                          ? undefined
                          : { center: 'Document Header' },
                      })
                    }
                    className={`relative inline-flex h-5 w-9 shrink-0 cursor-pointer rounded-full border-2 border-transparent transition-colors ${
                      options.page?.header
                        ? 'bg-blue-700 dark:bg-blue-600'
                        : 'bg-slate-200 dark:bg-slate-700'
                    }`}
                  >
                    <span
                      className={`pointer-events-none inline-block h-4 w-4 rounded-full bg-white shadow-xs transition-transform ${
                        options.page?.header ? 'translate-x-4' : 'translate-x-0'
                      }`}
                    />
                  </button>
                </div>

                {options.page?.header && (
                  <div className="pl-2.5 border-l-2 border-slate-200 dark:border-slate-700 space-y-2">
                    <div className="grid grid-cols-2 gap-2">
                      <label className="block space-y-1">
                        <span className="text-slate-500 dark:text-slate-400">Left</span>
                        <input
                          type="text"
                          placeholder="Optional"
                          value={options.page.header.left ?? ''}
                          onChange={(e) =>
                            updatePage({
                              header: {
                                ...options.page?.header,
                                left: e.target.value || undefined,
                              },
                            })
                          }
                          className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                        />
                      </label>
                      <label className="block space-y-1">
                        <span className="text-slate-500 dark:text-slate-400">Right</span>
                        <input
                          type="text"
                          placeholder="Optional"
                          value={options.page.header.right ?? ''}
                          onChange={(e) =>
                            updatePage({
                              header: {
                                ...options.page?.header,
                                right: e.target.value || undefined,
                              },
                            })
                          }
                          className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                        />
                      </label>
                    </div>
                    <label className="block space-y-1">
                      <span className="text-slate-500 dark:text-slate-400">Center</span>
                      <input
                        type="text"
                        placeholder="Header text"
                        value={options.page.header.center ?? ''}
                        onChange={(e) =>
                          updatePage({
                            header: {
                              ...options.page?.header,
                              center: e.target.value || undefined,
                            },
                          })
                        }
                        className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                      />
                    </label>
                  </div>
                )}
              </div>

              {/* Footer toggle */}
              <div className="space-y-2 pt-1">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-slate-700 dark:text-slate-300 font-medium">
                    Document footer
                  </span>
                  <button
                    type="button"
                    role="switch"
                    aria-label="Enable document footer"
                    aria-checked={!!options.page?.footer}
                    onClick={() =>
                      updatePage({
                        footer: options.page?.footer
                          ? undefined
                          : { pageNumbers: 'x-of-y' },
                      })
                    }
                    className={`relative inline-flex h-5 w-9 shrink-0 cursor-pointer rounded-full border-2 border-transparent transition-colors ${
                      options.page?.footer
                        ? 'bg-blue-700 dark:bg-blue-600'
                        : 'bg-slate-200 dark:bg-slate-700'
                    }`}
                  >
                    <span
                      className={`pointer-events-none inline-block h-4 w-4 rounded-full bg-white shadow-xs transition-transform ${
                        options.page?.footer ? 'translate-x-4' : 'translate-x-0'
                      }`}
                    />
                  </button>
                </div>

                {options.page?.footer && (
                  <div className="pl-2.5 border-l-2 border-slate-200 dark:border-slate-700 space-y-2">
                    <div className="grid grid-cols-2 gap-2">
                      <label className="block space-y-1">
                        <span className="text-slate-500 dark:text-slate-400">Left</span>
                        <input
                          type="text"
                          placeholder="Optional"
                          value={options.page.footer.left ?? ''}
                          onChange={(e) =>
                            updatePage({
                              footer: {
                                ...options.page?.footer,
                                left: e.target.value || undefined,
                              },
                            })
                          }
                          className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                        />
                      </label>
                      <label className="block space-y-1">
                        <span className="text-slate-500 dark:text-slate-400">Right</span>
                        <input
                          type="text"
                          placeholder="Optional"
                          value={options.page.footer.right ?? ''}
                          onChange={(e) =>
                            updatePage({
                              footer: {
                                ...options.page?.footer,
                                right: e.target.value || undefined,
                              },
                            })
                          }
                          className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                        />
                      </label>
                    </div>
                    <label className="block space-y-1">
                      <span className="text-slate-500 dark:text-slate-400">Center</span>
                      <input
                        type="text"
                        placeholder="e.g. Confidential"
                        value={options.page.footer.center ?? ''}
                        onChange={(e) =>
                          updatePage({
                            footer: {
                              ...options.page?.footer,
                              center: e.target.value || undefined,
                            },
                          })
                        }
                        className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                      />
                    </label>
                    <label className="block space-y-1">
                      <span className="text-slate-500 dark:text-slate-400">Page numbers</span>
                      <select
                        value={
                          options.page.footer.pageNumbers === 'x'
                            ? 'x'
                            : options.page.footer.pageNumbers === 'x-of-y' ||
                                options.page.footer.pageNumbers === true
                              ? 'x-of-y'
                              : 'off'
                        }
                        onChange={(e) => {
                          const v = e.target.value;
                          updatePage({
                            footer: {
                              ...options.page?.footer,
                              pageNumbers:
                                v === 'x' ? 'x' : v === 'x-of-y' ? 'x-of-y' : false,
                            },
                          });
                        }}
                        className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                      >
                        <option value="x-of-y">Page X of Y</option>
                        <option value="x">Page X</option>
                        <option value="off">None</option>
                      </select>
                    </label>
                  </div>
                )}
              </div>

              {(options.page?.header || options.page?.footer) && (
                <label className="flex items-center justify-between gap-2 cursor-pointer pt-1">
                  <span className="text-slate-700 dark:text-slate-300">Different first page</span>
                  <input
                    type="checkbox"
                    checked={!!options.page?.differentFirstPage}
                    onChange={(e) => updatePage({ differentFirstPage: e.target.checked })}
                    className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                  />
                </label>
              )}
            </section>

            {/* Table of Contents */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">
                Table of Contents
              </h2>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Insert Table of Contents</span>
                <input
                  type="checkbox"
                  checked={tocEnabled}
                  onChange={(e) =>
                    onChange({
                      ...options,
                      toc: e.target.checked
                        ? {
                            enabled: true,
                            title: tocObj.title ?? 'Table of Contents',
                            maxDepth: tocObj.maxDepth ?? 3,
                            updateOnOpen: true,
                            pageBreakAfter: tocObj.pageBreakAfter ?? false,
                          }
                        : false,
                    })
                  }
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>

              {tocEnabled && (
                <div className="pl-2.5 border-l-2 border-slate-200 dark:border-slate-700 space-y-2">
                  <label className="block space-y-1">
                    <span className="text-slate-500 dark:text-slate-400">TOC title</span>
                    <input
                      type="text"
                      placeholder="Table of Contents"
                      value={tocObj.title ?? ''}
                      onChange={(e) =>
                        onChange({
                          ...options,
                          toc: {
                            ...tocObj,
                            enabled: true,
                            title: e.target.value || undefined,
                          },
                        })
                      }
                      className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                    />
                  </label>
                  <label className="block space-y-1">
                    <span className="text-slate-500 dark:text-slate-400">Max heading depth</span>
                    <select
                      value={tocObj.maxDepth ?? 3}
                      onChange={(e) =>
                        onChange({
                          ...options,
                          toc: {
                            ...tocObj,
                            enabled: true,
                            maxDepth: Number(e.target.value) as 1 | 2 | 3 | 4 | 5 | 6,
                          },
                        })
                      }
                      className="w-full px-2 py-1 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                    >
                      <option value={1}>H1</option>
                      <option value={2}>H1 – H2</option>
                      <option value={3}>H1 – H3</option>
                      <option value={4}>H1 – H4</option>
                      <option value={5}>H1 – H5</option>
                      <option value={6}>H1 – H6</option>
                    </select>
                  </label>
                  <label className="flex items-center justify-between gap-2 cursor-pointer pt-0.5">
                    <span className="text-slate-700 dark:text-slate-300">Page break after TOC</span>
                    <input
                      type="checkbox"
                      checked={!!tocObj.pageBreakAfter}
                      onChange={(e) =>
                        onChange({
                          ...options,
                          toc: {
                            ...tocObj,
                            enabled: true,
                            pageBreakAfter: e.target.checked,
                          },
                        })
                      }
                      className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                    />
                  </label>
                </div>
              )}
            </section>

            {/* Images Layout */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Image Layout</h2>
              <div className="grid grid-cols-2 gap-2.5">
                <label className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">Default sizing</span>
                  <select
                    value={effectiveTheme.imageDefaultSize ?? 'actual'}
                    onChange={(e) =>
                      updateTheme('imageDefaultSize', e.target.value as 'actual' | 'auto' | 'fit')
                    }
                    className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                  >
                    <option value="actual">Actual</option>
                    <option value="auto">Auto (fit max)</option>
                    <option value="fit">Fit to page</option>
                  </select>
                </label>
                <label className="block space-y-1">
                  <span className="text-slate-600 dark:text-slate-400">Alignment</span>
                  <select
                    value={effectiveTheme.imageHorizontalAlign ?? 'left'}
                    onChange={(e) =>
                      updateTheme('imageHorizontalAlign', e.target.value as 'left' | 'center' | 'right')
                    }
                    className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                  >
                    <option value="left">Left</option>
                    <option value="center">Center</option>
                    <option value="right">Right</option>
                  </select>
                </label>
              </div>
            </section>
          </>
        )}

        {activeTab === 'engine' && (
          <>
            {/* Math Engine */}
            <section className="space-y-2.5">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Math Engine</h2>
              <label className="block space-y-1">
                <span className="text-slate-600 dark:text-slate-400">LaTeX renderer</span>
                <select
                  value={options.math?.engine ?? 'katex'}
                  onChange={(e) =>
                    updateMath({ engine: e.target.value as 'katex' | 'builtin' })
                  }
                  className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                >
                  <option value="katex">KaTeX → Native Word OMML</option>
                  <option value="builtin">Builtin → Unicode</option>
                </select>
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer pt-1">
                <span className="text-slate-700 dark:text-slate-300">LibreOffice compatibility</span>
                <input
                  type="checkbox"
                  checked={!!options.math?.libreOfficeCompat}
                  onChange={(e) => updateMath({ libreOfficeCompat: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
            </section>

            {/* Diagrams (Mermaid, Graphviz, SVG) */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">
                Diagrams &amp; Graphs
              </h2>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">
                  Render Mermaid, Graphviz &amp; SVG
                </span>
                <input
                  type="checkbox"
                  checked={
                    options.diagrams === false
                      ? false
                      : typeof options.diagrams === 'object'
                        ? options.diagrams.enabled !== false
                        : true
                  }
                  onChange={(e) =>
                    onChange({
                      ...options,
                      diagrams: {
                        ...(typeof options.diagrams === 'object' ? options.diagrams : {}),
                        enabled: e.target.checked,
                      },
                    })
                  }
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="block space-y-1">
                <span className="text-slate-600 dark:text-slate-400">Mermaid theme</span>
                <select
                  value={
                    typeof options.diagrams === 'object' && options.diagrams.theme
                      ? options.diagrams.theme
                      : 'default'
                  }
                  onChange={(e) =>
                    onChange({
                      ...options,
                      diagrams: {
                        ...(typeof options.diagrams === 'object' ? options.diagrams : {}),
                        enabled: true,
                        theme: e.target.value as 'default' | 'neutral' | 'forest' | 'dark' | 'base',
                      },
                    })
                  }
                  className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                >
                  <option value="default">Default</option>
                  <option value="neutral">Neutral (Print)</option>
                  <option value="forest">Forest</option>
                  <option value="base">Base</option>
                  <option value="dark">Dark</option>
                </select>
              </label>
            </section>

            {/* Conversion Toggles */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">Parsing &amp; Content</h2>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Ignore images</span>
                <input
                  type="checkbox"
                  checked={!!options.ignoreImage}
                  onChange={(e) => onChange({ ...options, ignoreImage: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Ignore footnotes</span>
                <input
                  type="checkbox"
                  checked={!!options.ignoreFootnote}
                  onChange={(e) => onChange({ ...options, ignoreFootnote: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Ignore HTML</span>
                <input
                  type="checkbox"
                  checked={!!options.ignoreHtml}
                  onChange={(e) => onChange({ ...options, ignoreHtml: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">GitHub Flavored Markdown</span>
                <input
                  type="checkbox"
                  checked={options.gfm !== false}
                  onChange={(e) => onChange({ ...options, gfm: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
            </section>

            {/* Phase 2 Enhancements */}
            <section className="space-y-2.5 pt-4 border-t border-slate-200 dark:border-slate-800">
              <h2 className="font-semibold text-slate-900 dark:text-slate-100">PaperMD Enhancements</h2>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Syntax highlighting</span>
                <input
                  type="checkbox"
                  checked={codeHighlightObj.enabled !== false}
                  onChange={(e) =>
                    onChange({
                      ...options,
                      codeHighlight: { ...codeHighlightObj, enabled: e.target.checked },
                    })
                  }
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Code line numbers</span>
                <input
                  type="checkbox"
                  checked={!!codeHighlightObj.lineNumbers}
                  onChange={(e) =>
                    onChange({
                      ...options,
                      codeHighlight: { ...codeHighlightObj, lineNumbers: e.target.checked },
                    })
                  }
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Number figures &amp; tables</span>
                <input
                  type="checkbox"
                  checked={!!options.numberFiguresAndTables}
                  onChange={(e) =>
                    onChange({ ...options, numberFiguresAndTables: e.target.checked })
                  }
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Smart typography</span>
                <input
                  type="checkbox"
                  checked={!!options.smartTypography}
                  onChange={(e) => onChange({ ...options, smartTypography: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Emoji shortcodes</span>
                <input
                  type="checkbox"
                  checked={!!options.emojiShortcodes}
                  onChange={(e) => onChange({ ...options, emojiShortcodes: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="flex items-center justify-between gap-2 cursor-pointer">
                <span className="text-slate-700 dark:text-slate-300">Landscape wide tables</span>
                <input
                  type="checkbox"
                  checked={!!options.landscapeWideTables}
                  onChange={(e) => onChange({ ...options, landscapeWideTables: e.target.checked })}
                  className="rounded border-slate-300 dark:border-slate-600 accent-blue-600"
                />
              </label>
              <label className="block space-y-1 pt-1">
                <span className="text-slate-600 dark:text-slate-400">Footnotes placement</span>
                <select
                  value={options.footnoteMode ?? 'footnotes'}
                  onChange={(e) =>
                    onChange({
                      ...options,
                      footnoteMode: e.target.value as 'footnotes' | 'endnotes',
                    })
                  }
                  className="w-full px-2 py-1.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                >
                  <option value="footnotes">Native Word Footnotes</option>
                  <option value="endnotes">Endnotes Section</option>
                </select>
              </label>
            </section>
          </>
        )}
      </div>
    </aside>
  );
}
