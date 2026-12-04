import JSZip from 'jszip';
import {
  AlertTriangle,
  Bold,
  Code,
  Download,
  Eye,
  FileCode2,
  FilePenLine,
  Heading2,
  ImagePlus,
  Italic,
  Link2,
  Loader2,
  Moon,
  RotateCcw,
  SeparatorHorizontal,
  Sigma,
  SlidersHorizontal,
  Sun,
  Table2,
  Upload,
  Workflow,
  X,
} from 'lucide-react';
import {
  type ChangeEvent,
  type ClipboardEvent,
  type DragEvent,
  type KeyboardEvent,
  type PointerEvent as ReactPointerEvent,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { ConfigModal } from './components/ConfigModal';
import { DocxPreviewPane, type EditorCursorSignal } from './components/DocxPreviewPane';
import { InspectorSidebar } from './components/InspectorSidebar';
import {
  browserImageResolver,
  decodeBlobToImageItem,
  MarkdownDocx,
  parseMarkdownToIr,
} from './core/entry-browser';
import type {
  ImageResolver,
  MarkdownDocxOptions,
  MarkdownImageItem,
  PaperMdWarning,
} from './core/types';
import { PLAYGROUND_SAMPLES } from './data/samples';
import {
  computeOnboardingFingerprint,
  hydrateCachesFromOnboardingDocx,
  preloadOnboardingBundle,
} from './utils/onboardingCache';
import {
  extractScopedMathExpressionsFromIr,
  type ScopedPreviewMathExpressions,
} from './utils/previewMath';
import { DEFAULT_PREVIEW_ZOOM } from './utils/previewScale';

// Start fetching the pre-baked onboarding DOCX bundle immediately before React mounts
if (typeof window !== 'undefined') {
  void preloadOnboardingBundle();
}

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

function slugifyAssetName(name: string): string {
  const base = name.replace(/\.[^.]+$/, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  return base || 'image';
}

const WORKSPACE_STORAGE_KEY = 'papermd:workspace:v2';
const LEGACY_DRAFT_STORAGE_KEY = 'papermd:draft:v1';

interface SavedTabState {
  markdown: string;
  fileName: string;
  options: MarkdownDocxOptions;
}

interface SavedWorkspace {
  activeTabId: string;
  tabs: Record<string, SavedTabState>;
}

function stripNonSerializableOptions(opts: MarkdownDocxOptions): MarkdownDocxOptions {
  const {
    imageAdapter: _ia,
    imageResolver: _ir,
    diagramRenderer: _dr,
    referenceDoc: _rd,
    plugins: _pl,
    onWarning: _ow,
    ...rest
  } = opts;
  return rest;
}

function buildDefaultTabState(tabId: string): SavedTabState {
  const sample = PLAYGROUND_SAMPLES.find((s) => s.id === tabId) ?? PLAYGROUND_SAMPLES[0];
  return {
    markdown: sample.markdown,
    fileName: sample.id === PLAYGROUND_SAMPLES[0].id ? 'papermd-document' : sample.id,
    options: {
      preset: sample.preset,
      gfm: true,
      math: { engine: 'katex', libreOfficeCompat: false },
      ...(sample.options ?? {}),
    },
  };
}

function sanitizeTabState(raw: unknown, fallbackId: string): SavedTabState | null {
  if (!raw || typeof raw !== 'object') return null;
  const candidate = raw as Partial<SavedTabState>;
  if (typeof candidate.markdown !== 'string') return null;
  const fallback = buildDefaultTabState(fallbackId);
  return {
    markdown: candidate.markdown,
    fileName:
      typeof candidate.fileName === 'string' && candidate.fileName.trim()
        ? candidate.fileName
        : fallback.fileName,
    options:
      candidate.options && typeof candidate.options === 'object'
        ? (candidate.options as MarkdownDocxOptions)
        : fallback.options,
  };
}

function loadSavedWorkspace(): SavedWorkspace {
  const defaultId = PLAYGROUND_SAMPLES[0].id;
  if (typeof window === 'undefined') {
    return { activeTabId: defaultId, tabs: {} };
  }
  try {
    const raw = window.localStorage.getItem(WORKSPACE_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<SavedWorkspace>;
      if (parsed && typeof parsed === 'object' && parsed.tabs && typeof parsed.tabs === 'object') {
        const tabs: Record<string, SavedTabState> = {};
        for (const [id, entry] of Object.entries(parsed.tabs)) {
          const clean = sanitizeTabState(entry, id);
          if (clean) tabs[id] = clean;
        }
        const validSampleIds = new Set(PLAYGROUND_SAMPLES.map((s) => s.id));
        const requestedActive = typeof parsed.activeTabId === 'string' ? parsed.activeTabId : defaultId;
        const activeTabId =
          validSampleIds.has(requestedActive) || (requestedActive === 'custom' && tabs.custom)
            ? requestedActive
            : defaultId;
        return { activeTabId, tabs };
      }
    }

    // Migrate legacy single-draft storage if present
    const legacyRaw = window.localStorage.getItem(LEGACY_DRAFT_STORAGE_KEY);
    if (legacyRaw) {
      const legacyClean = sanitizeTabState(JSON.parse(legacyRaw), 'custom');
      if (legacyClean && legacyClean.markdown.trim()) {
        return {
          activeTabId: 'custom',
          tabs: { custom: legacyClean },
        };
      }
    }
  } catch {
    // Ignore malformed storage or privacy mode errors
  }
  return { activeTabId: defaultId, tabs: {} };
}

function saveWorkspaceToStorage(activeTabId: string, tabs: Record<string, SavedTabState>): void {
  if (typeof window === 'undefined') return;
  try {
    const serializedTabs: Record<string, SavedTabState> = {};
    for (const [id, tab] of Object.entries(tabs)) {
      serializedTabs[id] = {
        markdown: tab.markdown,
        fileName: tab.fileName,
        options: stripNonSerializableOptions(tab.options),
      };
    }
    const payload: SavedWorkspace = { activeTabId, tabs: serializedTabs };
    window.localStorage.setItem(WORKSPACE_STORAGE_KEY, JSON.stringify(payload));
  } catch {
    // Ignore storage quota / privacy mode errors
  }
}

export default function App() {
  const initialWorkspace = useMemo(() => loadSavedWorkspace(), []);
  const initialTabState = useMemo(
    () =>
      initialWorkspace.tabs[initialWorkspace.activeTabId] ??
      buildDefaultTabState(initialWorkspace.activeTabId),
    [initialWorkspace],
  );

  const tabsRef = useRef<Record<string, SavedTabState>>({ ...initialWorkspace.tabs });
  const [hasCustomTab, setHasCustomTab] = useState(() => Boolean(initialWorkspace.tabs.custom));
  const [selectedSampleId, setSelectedSampleId] = useState(initialWorkspace.activeTabId);
  const [documentSwitchSeq, setDocumentSwitchSeq] = useState(0);
  const [markdown, setMarkdown] = useState(initialTabState.markdown);
  const [fileName, setFileName] = useState(initialTabState.fileName);
  const [options, setOptions] = useState<MarkdownDocxOptions>(initialTabState.options);

  const [docxBytes, setDocxBytes] = useState<Uint8Array | null>(null);
  const [scopedMath, setScopedMath] = useState<ScopedPreviewMathExpressions>({
    all: [],
    body: [],
    footnotes: [],
  });
  const [warnings, setWarnings] = useState<PaperMdWarning[]>([]);
  const [showWarnings, setShowWarnings] = useState(false);
  const [convertError, setConvertError] = useState<string | null>(null);
  const [isRendering, setIsRendering] = useState(false);
  const [batchStatus, setBatchStatus] = useState<{ label: string; busy: boolean } | null>(null);

  const [zoom, setZoom] = useState(DEFAULT_PREVIEW_ZOOM);
  // Minimized by default on full window for maximum editor + preview room
  const [showInspector, setShowInspector] = useState(false);
  const [showConfigModal, setShowConfigModal] = useState(false);
  const [mobileView, setMobileView] = useState<MobileView>('editor');
  const [isDragOver, setIsDragOver] = useState(false);
  const [darkMode, setDarkMode] = useState(false);

  // Adjustable split pane ratio (percentage for Markdown editor on lg+)
  const [splitRatio, setSplitRatio] = useState(50);
  const [isDraggingSplit, setIsDraggingSplit] = useState(false);
  const [isDesktop, setIsDesktop] = useState(() =>
    typeof window !== 'undefined' ? window.innerWidth >= 1024 : true,
  );

  // Local uploaded/pasted/dropped image assets (asset:// URI → decoded MarkdownImageItem)
  const imageAssetsRef = useRef<Map<string, MarkdownImageItem>>(new Map());
  // Persistent in-memory image cache so repeated edits never re-fetch or re-decode images
  const imageCacheRef = useRef<Map<string, MarkdownImageItem>>(new Map());
  // Deduplicate concurrent fetches for the same URL and negatively cache recent 404/network failures (30s TTL)
  const inFlightRef = useRef<Map<string, Promise<MarkdownImageItem | null>>>(new Map());
  const failedImageTimestampsRef = useRef<Map<string, number>>(new Map());
  const assetCounterRef = useRef(0);
  const [assetVersion, setAssetVersion] = useState(0);

  const activeStateRef = useRef<{ tabId: string; markdown: string; fileName: string; options: MarkdownDocxOptions }>({
    tabId: initialWorkspace.activeTabId,
    markdown: initialTabState.markdown,
    fileName: initialTabState.fileName,
    options: initialTabState.options,
  });
  activeStateRef.current = { tabId: selectedSampleId, markdown, fileName, options };
  const batchClearTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const renderSeqRef = useRef(0);
  const immediateRenderRef = useRef(true);
  const hydratedOnboardingRef = useRef(false);
  const lastCaretOffsetRef = useRef<number | null>(null);
  const [editorCursorSignal, setEditorCursorSignal] = useState<EditorCursorSignal | null>(null);
  const splitContainerRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);

  const emitEditorCursor = useCallback((offset: number, smooth: boolean, force = false) => {
    if (!force && lastCaretOffsetRef.current === offset) return;
    lastCaretOffsetRef.current = offset;
    setEditorCursorSignal((prev) => ({
      offset,
      seq: (prev?.seq ?? 0) + 1,
      smooth,
    }));
  }, []);

  // Track desktop breakpoint so inline flexBasis only applies on lg+ split view
  useEffect(() => {
    const mq = window.matchMedia('(min-width: 1024px)');
    const onChange = (e: MediaQueryListEvent) => setIsDesktop(e.matches);
    setIsDesktop(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  // Sync Tailwind v4 dark class on <html>
  useEffect(() => {
    const root = document.documentElement;
    if (darkMode) root.classList.add('dark');
    else root.classList.remove('dark');
  }, [darkMode]);

  // Clean up batch status timer on unmount
  useEffect(() => {
    return () => {
      if (batchClearTimerRef.current !== null) {
        clearTimeout(batchClearTimerRef.current);
      }
    };
  }, []);

  // Persist per-tab content, filename, and options to localStorage so switching tabs or refreshing never loses edits
  useEffect(() => {
    tabsRef.current[selectedSampleId] = {
      markdown,
      fileName,
      options: stripNonSerializableOptions(options),
    };
    const timer = setTimeout(() => {
      saveWorkspaceToStorage(selectedSampleId, tabsRef.current);
    }, 250);
    return () => clearTimeout(timer);
  }, [selectedSampleId, markdown, fileName, options]);

  // Flush active tab synchronously on page hide / unload so edits made right before refresh are never lost
  useEffect(() => {
    const flushNow = () => {
      const cur = activeStateRef.current;
      tabsRef.current[cur.tabId] = {
        markdown: cur.markdown,
        fileName: cur.fileName,
        options: stripNonSerializableOptions(cur.options),
      };
      saveWorkspaceToStorage(cur.tabId, tabsRef.current);
    };
    const onVisibilityChange = () => {
      if (document.visibilityState === 'hidden') flushNow();
    };
    window.addEventListener('beforeunload', flushNow);
    window.addEventListener('pagehide', flushNow);
    document.addEventListener('visibilitychange', onVisibilityChange);
    return () => {
      window.removeEventListener('beforeunload', flushNow);
      window.removeEventListener('pagehide', flushNow);
      document.removeEventListener('visibilitychange', onVisibilityChange);
    };
  }, []);

  // Combined image resolver: resolves local asset:// attachments first, then cached/deduped remote images
  const playgroundImageResolver = useMemo<ImageResolver>(
    () => ({
      async resolve(src, alt, title, ctx) {
        if (src.startsWith('asset://')) {
          const local = imageAssetsRef.current.get(src);
          if (local) return local;
          ctx.warn?.({
            code: 'MISSING_IMAGE',
            message: `Local image attachment "${src}" was not found`,
          });
          return null;
        }
        const cached = imageCacheRef.current.get(src);
        if (cached) return cached;

        const failedAt = failedImageTimestampsRef.current.get(src);
        if (failedAt !== undefined) {
          if (Date.now() - failedAt < 30_000) {
            ctx.warn?.({
              code: 'MISSING_IMAGE',
              message: `Image unavailable (cached failure): "${src}"`,
            });
            return null;
          }
          failedImageTimestampsRef.current.delete(src);
        }

        const existingPromise = inFlightRef.current.get(src);
        if (existingPromise) {
          return existingPromise;
        }

        const fetchPromise = browserImageResolver
          .resolve(src, alt, title, ctx)
          .then((resolved) => {
            if (resolved) {
              failedImageTimestampsRef.current.delete(src);
              if (imageCacheRef.current.size >= 60) {
                const oldestKey = imageCacheRef.current.keys().next().value;
                if (oldestKey !== undefined) imageCacheRef.current.delete(oldestKey);
              }
              imageCacheRef.current.set(src, resolved);
            } else {
              failedImageTimestampsRef.current.set(src, Date.now());
            }
            return resolved;
          })
          .catch((err) => {
            failedImageTimestampsRef.current.set(src, Date.now());
            throw err;
          })
          .finally(() => {
            inFlightRef.current.delete(src);
          });

        inFlightRef.current.set(src, fetchPromise);
        return fetchPromise;
      },
    }),
    [],
  );

  // Client-side Markdown → DOCX compilation (instant on initial load & sample switch, snappy debounce while typing)
  useEffect(() => {
    const seq = ++renderSeqRef.current;
    const isImmediate = immediateRenderRef.current;
    immediateRenderRef.current = false;

    let spinnerTimer: ReturnType<typeof setTimeout> | null = null;

    const clearSpinnerTimer = () => {
      if (spinnerTimer !== null) {
        clearTimeout(spinnerTimer);
        spinnerTimer = null;
      }
    };

    const runConversion = async () => {
      // Only show subtle "Updating" indicator if conversion takes longer than 260ms
      spinnerTimer = setTimeout(() => {
        if (seq === renderSeqRef.current) {
          setIsRendering(true);
        }
      }, 260);

      try {
        // Fast path: serve pre-baked onboarding .docx when Markdown + options match its fingerprint
        if (assetVersion === 0) {
          const prebaked = await preloadOnboardingBundle();
          if (seq !== renderSeqRef.current) return;
          if (
            prebaked &&
            prebaked.manifest.fingerprint === computeOnboardingFingerprint(markdown, options)
          ) {
            const ir = parseMarkdownToIr(markdown, options);
            setScopedMath(extractScopedMathExpressionsFromIr(ir, options.ignoreFootnote));
            setDocxBytes(prebaked.bytes);
            setWarnings([]);
            setShowWarnings(false);
            setConvertError(null);
            clearSpinnerTimer();
            setIsRendering(false);

            // Hydrate diagram & image caches during idle time from the already-downloaded .docx
            if (!hydratedOnboardingRef.current) {
              hydratedOnboardingRef.current = true;
              const hydrate = () => {
                void hydrateCachesFromOnboardingDocx(
                  prebaked.bytes,
                  prebaked.manifest,
                  markdown,
                  options,
                  imageCacheRef.current,
                ).catch(() => {
                  hydratedOnboardingRef.current = false;
                });
              };
              const ric = (
                window as Window & {
                  requestIdleCallback?: (cb: () => void, opts?: { timeout: number }) => number;
                }
              ).requestIdleCallback;
              if (ric) ric(hydrate, { timeout: 600 });
              else setTimeout(hydrate, 80);
            }
            return;
          }
        }

        const converter = new MarkdownDocx(markdown, {
          ...options,
          deterministic: false,
          imageResolver: playgroundImageResolver,
        });
        const bytes = await converter.toUint8Array();
        if (seq !== renderSeqRef.current) return;
        setScopedMath(extractScopedMathExpressionsFromIr(converter.ir, options.ignoreFootnote));
        setDocxBytes(bytes);
        setWarnings([...converter.warnings]);
        if (converter.warnings.length === 0) {
          setShowWarnings(false);
        }
        setConvertError(null);
      } catch (err) {
        if (seq !== renderSeqRef.current) return;
        setConvertError(err instanceof Error ? err.message : String(err));
      } finally {
        clearSpinnerTimer();
        if (seq === renderSeqRef.current) {
          setIsRendering(false);
        }
      }
    };

    if (isImmediate) {
      void runConversion();
      return () => {
        clearSpinnerTimer();
      };
    }

    const debounceMs =
      markdown.length < 15_000 ? 110 : markdown.length < 60_000 ? 260 : 480;
    const timer = setTimeout(() => {
      void runConversion();
    }, debounceMs);

    return () => {
      clearTimeout(timer);
      clearSpinnerTimer();
    };
  }, [markdown, options, assetVersion, playgroundImageResolver]);

  // Split divider pointer drag handling
  useEffect(() => {
    if (!isDraggingSplit) return;

    const handlePointerMove = (e: PointerEvent) => {
      const container = splitContainerRef.current;
      if (!container) return;
      const rect = container.getBoundingClientRect();
      if (rect.width <= 0) return;
      const pct = ((e.clientX - rect.left) / rect.width) * 100;
      setSplitRatio(Math.min(75, Math.max(25, pct)));
    };

    const handlePointerUp = () => {
      setIsDraggingSplit(false);
    };

    window.addEventListener('pointermove', handlePointerMove);
    window.addEventListener('pointerup', handlePointerUp);
    window.addEventListener('pointercancel', handlePointerUp);
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';

    return () => {
      window.removeEventListener('pointermove', handlePointerMove);
      window.removeEventListener('pointerup', handlePointerUp);
      window.removeEventListener('pointercancel', handlePointerUp);
      document.body.style.cursor = '';
      document.body.style.userSelect = '';
    };
  }, [isDraggingSplit]);

  const handleDownloadDocx = useCallback(async () => {
    let bytes = docxBytes;
    if (!bytes || options.deterministic || options.fixedTimestamp) {
      const converter = new MarkdownDocx(markdown, {
        ...options,
        imageResolver: playgroundImageResolver,
      });
      bytes = await converter.toUint8Array();
    }
    const blob = new Blob([bytes as BlobPart], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${fileName.replace(/\.docx$/i, '').trim() || 'papermd-document'}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  }, [docxBytes, fileName, markdown, options, playgroundImageResolver]);

  // Ctrl/Cmd + S shortcut downloads the .docx
  useEffect(() => {
    const onKeyDown = (e: globalThis.KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        void handleDownloadDocx();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleDownloadDocx]);

  const stats = useMemo(() => {
    const trimmed = markdown.trim();
    const words = trimmed ? trimmed.split(/\s+/).length : 0;
    const lines = markdown ? markdown.split('\n').length : 0;
    return { words, lines };
  }, [markdown]);

  const handleSampleSelect = (sampleId: string) => {
    if (sampleId === selectedSampleId) return;
    if (sampleId !== 'custom' && !PLAYGROUND_SAMPLES.some((s) => s.id === sampleId)) {
      return;
    }

    // Save current tab state immediately before navigating away
    tabsRef.current[selectedSampleId] = {
      markdown,
      fileName,
      options: stripNonSerializableOptions(options),
    };

    const nextTab = tabsRef.current[sampleId] ?? buildDefaultTabState(sampleId);
    saveWorkspaceToStorage(sampleId, tabsRef.current);

    immediateRenderRef.current = true;
    setSelectedSampleId(sampleId);
    setDocumentSwitchSeq((n) => n + 1);
    lastCaretOffsetRef.current = null;
    setEditorCursorSignal(null);
    setMarkdown(nextTab.markdown);
    setFileName(nextTab.fileName);
    setOptions(nextTab.options);
  };

  const currentSampleDefault = useMemo(
    () => PLAYGROUND_SAMPLES.find((s) => s.id === selectedSampleId) ?? null,
    [selectedSampleId],
  );
  const isCurrentSampleModified = Boolean(
    currentSampleDefault && markdown !== currentSampleDefault.markdown,
  );

  const handleResetCurrentSample = () => {
    if (!currentSampleDefault) return;
    const fresh = buildDefaultTabState(currentSampleDefault.id);
    tabsRef.current[currentSampleDefault.id] = fresh;
    saveWorkspaceToStorage(currentSampleDefault.id, tabsRef.current);
    immediateRenderRef.current = true;
    setMarkdown(fresh.markdown);
    setFileName(fresh.fileName);
    setOptions(fresh.options);
    setDocumentSwitchSeq((n) => n + 1);
    lastCaretOffsetRef.current = null;
    setEditorCursorSignal(null);
  };

  // Insert or wrap text at the current textarea selection/caret while preserving native Ctrl+Z undo stack
  const insertAtCursor = useCallback(
    (prefix: string, suffix = '', placeholder = '') => {
      const el = textareaRef.current;
      if (!el) {
        const nextOffset = markdown.length + prefix.length + placeholder.length;
        setMarkdown((prev) => `${prev}${prefix}${placeholder}${suffix}`);
        emitEditorCursor(nextOffset, true, true);
        return;
      }
      const start = el.selectionStart ?? markdown.length;
      const end = el.selectionEnd ?? markdown.length;
      const selected = markdown.slice(start, end) || placeholder;
      const replacement = `${prefix}${selected}${suffix}`;
      const nextValue = `${markdown.slice(0, start)}${replacement}${markdown.slice(end)}`;
      const selStart = start + prefix.length;
      const caretEnd = selStart + selected.length;

      el.focus();
      el.setSelectionRange(start, end);
      let insertedViaExec = false;
      try {
        if (typeof document.execCommand === 'function') {
          insertedViaExec = document.execCommand('insertText', false, replacement);
        }
      } catch {
        insertedViaExec = false;
      }

      if (!insertedViaExec || el.value !== nextValue) {
        setMarkdown(nextValue);
      } else {
        setMarkdown(el.value);
      }
      emitEditorCursor(caretEnd, false, true);

      requestAnimationFrame(() => {
        el.focus();
        el.setSelectionRange(selStart, caretEnd);
      });
    },
    [markdown, emitEditorCursor],
  );

  // Convert 2+ Markdown files with current options and bundle into a single papermd-batch.zip download
  const runBatchZipExport = useCallback(
    async (files: File[]) => {
      if (files.length === 0) return;
      if (batchClearTimerRef.current !== null) {
        clearTimeout(batchClearTimerRef.current);
        batchClearTimerRef.current = null;
      }

      setBatchStatus({ label: `Batch 0/${files.length}…`, busy: true });
      try {
        const zip = new JSZip();
        const usedNames = new Map<string, number>();

        for (let i = 0; i < files.length; i++) {
          setBatchStatus({ label: `Batch ${i + 1}/${files.length}…`, busy: true });
          const text = await files[i].text();
          const rawBase =
            files[i].name.replace(/\.(md|markdown|txt)$/i, '').trim() || `document-${i + 1}`;
          const lowerKey = rawBase.toLowerCase();
          const seen = usedNames.get(lowerKey) ?? 0;
          usedNames.set(lowerKey, seen + 1);
          const docxName = seen === 0 ? `${rawBase}.docx` : `${rawBase}-${seen + 1}.docx`;

          const converter = new MarkdownDocx(text, {
            ...options,
            imageResolver: playgroundImageResolver,
          });
          const bytes = await converter.toUint8Array();
          zip.file(docxName, bytes);
        }

        const zipBlob = await zip.generateAsync({ type: 'blob' });
        const url = URL.createObjectURL(zipBlob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'papermd-batch.zip';
        a.click();
        URL.revokeObjectURL(url);

        setBatchStatus({ label: `Exported ${files.length} files (.zip)`, busy: false });
        batchClearTimerRef.current = setTimeout(() => {
          setBatchStatus(null);
          batchClearTimerRef.current = null;
        }, 2800);
      } catch (err) {
        setBatchStatus(null);
        setConvertError(
          `Batch export error: ${err instanceof Error ? err.message : String(err)}`,
        );
      }
    },
    [options, playgroundImageResolver],
  );

  // Decode a local image File/Blob, store it as asset://, and insert Markdown image syntax at caret
  const embedLocalImageFile = useCallback(
    async (file: File) => {
      const decoded = await decodeBlobToImageItem(file, file.name, file.type);
      if (!decoded) return;
      const id = ++assetCounterRef.current;
      const slug = slugifyAssetName(file.name);
      const uri = `asset://${slug}-${id}.${decoded.type}`;
      imageAssetsRef.current.set(uri, decoded);
      setAssetVersion((v) => v + 1);
      const altText = file.name.replace(/\.[^.]+$/, '') || `Image ${id}`;
      insertAtCursor(`\n![${altText}](${uri})\n`);
    },
    [insertAtCursor],
  );

  const loadMarkdownFile = async (file: File) => {
    const text = await file.text();
    const nextFileName = file.name.replace(/\.(md|markdown|txt)$/i, '') || 'document';
    // Preserve current tab before switching to the uploaded file tab
    tabsRef.current[selectedSampleId] = {
      markdown,
      fileName,
      options: stripNonSerializableOptions(options),
    };
    tabsRef.current.custom = {
      markdown: text,
      fileName: nextFileName,
      options: stripNonSerializableOptions(options),
    };
    saveWorkspaceToStorage('custom', tabsRef.current);
    setHasCustomTab(true);
    setMarkdown(text);
    setFileName(nextFileName);
    setSelectedSampleId('custom');
    setDocumentSwitchSeq((n) => n + 1);
    lastCaretOffsetRef.current = null;
    setEditorCursorSignal(null);
  };

  const handleFileInputChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    if (files.length >= 2) {
      void runBatchZipExport(files);
    } else if (files.length === 1) {
      await loadMarkdownFile(files[0]);
    }
    e.target.value = '';
  };

  const handleImageInputChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    for (const file of files) {
      await embedLocalImageFile(file);
    }
    e.target.value = '';
  };

  const handleDrop = async (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragOver(false);
    const files = Array.from(e.dataTransfer.files ?? []);
    if (files.length === 0) return;

    const mdFiles = files.filter((f) => /\.(md|markdown|txt)$/i.test(f.name));
    if (mdFiles.length >= 2) {
      await runBatchZipExport(mdFiles);
      return;
    }
    if (mdFiles.length === 1) {
      await loadMarkdownFile(mdFiles[0]);
      return;
    }

    const imageFiles = files.filter(
      (f) => f.type.startsWith('image/') || /\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(f.name),
    );
    for (const imgFile of imageFiles) {
      await embedLocalImageFile(imgFile);
    }
  };

  const handlePaste = async (e: ClipboardEvent<HTMLTextAreaElement>) => {
    const items = Array.from(e.clipboardData?.items ?? []);
    const imageItems = items.filter((it) => it.kind === 'file' && it.type.startsWith('image/'));
    if (imageItems.length === 0) return;

    e.preventDefault();
    for (const item of imageItems) {
      const file = item.getAsFile();
      if (file) {
        await embedLocalImageFile(file);
      }
    }
  };

  const handleEditorKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Escape' && !showConfigModal && !showWarnings) {
      e.currentTarget.blur();
      return;
    }
    if ((e.metaKey || e.ctrlKey) && !e.altKey) {
      const lower = e.key.toLowerCase();
      if (lower === 'b') {
        e.preventDefault();
        insertAtCursor('**', '**', 'bold text');
        return;
      }
      if (lower === 'i') {
        e.preventDefault();
        insertAtCursor('*', '*', 'italic text');
        return;
      }
      if (lower === 'k') {
        e.preventDefault();
        insertAtCursor('[', '](https://example.com)', 'link text');
        return;
      }
    }
    if (e.key === 'Tab' && !e.metaKey && !e.ctrlKey && !e.altKey && !e.shiftKey) {
      e.preventDefault();
      insertAtCursor('  ');
    }
  };
  const handleDividerPointerDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDraggingSplit(true);
  };

  const handleDividerKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    if (e.key === 'ArrowLeft') {
      e.preventDefault();
      setSplitRatio((r) => Math.max(25, r - 2));
    } else if (e.key === 'ArrowRight') {
      e.preventDefault();
      setSplitRatio((r) => Math.min(75, r + 2));
    } else if (e.key === 'Home') {
      e.preventDefault();
      setSplitRatio(50);
    }
  };

  return (
    <div className="h-[100dvh] flex flex-col overflow-hidden bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      {/* Top Bar — Clean 3-Zone Contract */}
      <header className="h-12 sm:h-14 px-3 sm:px-4 lg:px-6 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-between gap-3 sm:gap-6 shrink-0">
        {/* Zone 1: Brand wordmark + simple logo */}
        <div className="flex items-center gap-2 sm:gap-2.5 shrink-0">
          <PaperMdLogo />
          <span className="font-display text-base sm:text-lg font-bold tracking-tight text-slate-900 dark:text-white whitespace-nowrap">
            PaperMD
          </span>
        </div>

        {/* Zone 2: Sample switcher (single-line text links on tablet & desktop) */}
        <nav
          aria-label="Sample documents"
          className="hidden md:flex items-center gap-4 lg:gap-5 text-sm font-medium overflow-x-auto no-scrollbar"
        >
          {PLAYGROUND_SAMPLES.map((sample) => (
            <button
              key={sample.id}
              type="button"
              onClick={() => handleSampleSelect(sample.id)}
              className={`py-1 whitespace-nowrap shrink-0 transition-colors border-b-2 cursor-pointer ${
                selectedSampleId === sample.id
                  ? 'border-blue-700 dark:border-blue-500 text-slate-950 dark:text-white'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
              }`}
            >
              {sample.label}
            </button>
          ))}
          {(hasCustomTab || selectedSampleId === 'custom') && (
            <button
              type="button"
              onClick={() => handleSampleSelect('custom')}
              className={`py-1 whitespace-nowrap shrink-0 transition-colors border-b-2 cursor-pointer ${
                selectedSampleId === 'custom'
                  ? 'border-blue-700 dark:border-blue-500 text-slate-950 dark:text-white'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
              }`}
            >
              {tabsRef.current.custom?.fileName || 'Custom File'}
            </button>
          )}
        </nav>

        {/* Zone 3: Primary Export Action + quiet utility triggers */}
        <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setShowConfigModal(true)}
            aria-label="Open Config JSON"
            title="Config JSON"
            className="hidden sm:inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileCode2 className="w-3.5 h-3.5" aria-hidden="true" />
            Config JSON
          </button>

          <button
            type="button"
            onClick={() => setShowInspector((v) => !v)}
            aria-label={showInspector ? 'Hide settings panel' : 'Show settings panel'}
            aria-pressed={showInspector}
            title="Toggle settings panel"
            className={`hidden lg:inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-lg border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              showInspector
                ? 'border-blue-600 bg-blue-50 text-blue-800 dark:border-blue-500 dark:bg-blue-950/60 dark:text-blue-200'
                : 'border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800'
            }`}
          >
            <SlidersHorizontal className="w-3.5 h-3.5" aria-hidden="true" />
            Settings
          </button>

          <button
            type="button"
            onClick={() => setDarkMode((d) => !d)}
            aria-label={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
            title={darkMode ? 'Light mode' : 'Dark mode'}
            className="inline-flex items-center justify-center w-9 h-9 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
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
            title="Download .docx (Ctrl/Cmd + S)"
            className="inline-flex items-center gap-1.5 sm:gap-2 px-3 sm:px-4 h-9 text-xs font-semibold rounded-lg bg-blue-700 hover:bg-blue-800 text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            <span className="sm:hidden">Export</span>
            <span className="hidden sm:inline">Download .docx</span>
          </button>
        </div>
      </header>

      {/* Main Workspace: Adjustable Split Panes + Collapsible Right Inspector */}
      <main className="flex-1 min-h-0 flex overflow-hidden">
        {/* Adjustable Split Container for Markdown Editor & DOCX Preview */}
        <div
          ref={splitContainerRef}
          className={`flex-1 min-w-0 min-h-0 flex overflow-hidden ${
            mobileView === 'settings' ? 'hidden lg:flex' : 'flex'
          }`}
        >
          {/* Left Pane: Markdown Editor */}
          <section
            aria-label="Markdown editor"
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragOver(true);
            }}
            onDragLeave={() => setIsDragOver(false)}
            onDrop={handleDrop}
            style={
              isDesktop
                ? { flexBasis: `${splitRatio}%`, flexGrow: 0, flexShrink: 0 }
                : undefined
            }
            className={`flex-col min-w-0 bg-white dark:bg-slate-950 relative ${
              mobileView === 'editor' ? 'flex flex-1 lg:flex-none' : 'hidden lg:flex'
            }`}
          >
            {/* Editor Header Bar */}
            <div className="flex items-center justify-between gap-2 px-3 sm:px-4 h-11 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shrink-0 relative">
              <div className="flex items-center gap-2 text-xs text-slate-500 dark:text-slate-400 min-w-0">
                <select
                  aria-label="Choose sample document"
                  value={selectedSampleId}
                  onChange={(e) => handleSampleSelect(e.target.value)}
                  className="md:hidden max-w-[138px] truncate px-2 py-1 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
                >
                  {PLAYGROUND_SAMPLES.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.label}
                    </option>
                  ))}
                  {(hasCustomTab || selectedSampleId === 'custom') && (
                    <option value="custom">
                      {tabsRef.current.custom?.fileName || 'Uploaded File'}
                    </option>
                  )}
                </select>
                <span className="hidden md:inline font-medium text-slate-900 dark:text-slate-100 whitespace-nowrap">
                  Markdown
                </span>
                <span
                  aria-hidden="true"
                  className="hidden md:inline text-slate-300 dark:text-slate-700"
                >
                  ·
                </span>
                <span className="tabular-nums whitespace-nowrap">
                  {stats.words.toLocaleString()} words
                </span>
                <span
                  aria-hidden="true"
                  className="hidden sm:inline text-slate-300 dark:text-slate-700"
                >
                  ·
                </span>
                <span className="hidden sm:inline tabular-nums whitespace-nowrap">
                  {stats.lines.toLocaleString()} lines
                </span>
                {warnings.length > 0 && (
                  <>
                    <span aria-hidden="true" className="text-slate-300 dark:text-slate-700">
                      ·
                    </span>
                    <button
                      type="button"
                      onClick={() => setShowWarnings((w) => !w)}
                      aria-expanded={showWarnings}
                      className="inline-flex items-center gap-1 text-amber-700 dark:text-amber-400 hover:underline font-medium tabular-nums whitespace-nowrap cursor-pointer"
                    >
                      <AlertTriangle className="w-3 h-3" aria-hidden="true" />
                      {warnings.length} warning{warnings.length > 1 ? 's' : ''}
                    </button>
                  </>
                )}
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                {batchStatus && (
                  <span
                    role="status"
                    aria-live="polite"
                    className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full text-[11px] font-medium bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300 border border-blue-200 dark:border-blue-800 whitespace-nowrap"
                  >
                    {batchStatus.busy && (
                      <Loader2 className="w-3 h-3 animate-spin" aria-hidden="true" />
                    )}
                    <span>{batchStatus.label}</span>
                  </span>
                )}

                {isCurrentSampleModified && !batchStatus && (
                  <button
                    type="button"
                    onClick={handleResetCurrentSample}
                    title="Reset this tab back to its default sample text"
                    className="hidden sm:inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-medium text-slate-500 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <RotateCcw className="w-3 h-3" aria-hidden="true" />
                    Reset sample
                  </button>
                )}

                <div className="hidden xl:flex items-center rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 px-2 py-0.5 text-xs">
                  <input
                    type="text"
                    aria-label="Export filename"
                    value={fileName}
                    onChange={(e) => setFileName(e.target.value)}
                    className="w-36 bg-transparent text-slate-700 dark:text-slate-200 focus:outline-none truncate"
                  />
                  <span className="text-slate-400 dark:text-slate-500 select-none">.docx</span>
                </div>

                <label
                  title="Open a .md file, or select 2+ .md files to batch export as .zip"
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 sm:py-1 text-xs font-medium rounded-md text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer transition-colors whitespace-nowrap"
                >
                  <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                  Open .md
                  <input
                    type="file"
                    accept=".md,.markdown,.txt"
                    multiple
                    onChange={handleFileInputChange}
                    className="sr-only"
                  />
                </label>
              </div>

              {/* Expandable Warnings Popover */}
              {showWarnings && warnings.length > 0 && (
                <div
                  role="region"
                  aria-label="Conversion warnings"
                  className="absolute left-3 right-3 top-12 z-20 rounded-lg border border-amber-200 dark:border-amber-900/60 bg-white dark:bg-slate-900 shadow-lg p-3 text-xs"
                >
                  <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-100 dark:border-slate-800">
                    <span className="font-semibold text-amber-800 dark:text-amber-300">
                      Conversion Warnings ({warnings.length})
                    </span>
                    <button
                      type="button"
                      onClick={() => setShowWarnings(false)}
                      aria-label="Close warnings"
                      className="p-0.5 rounded text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 cursor-pointer"
                    >
                      <X className="w-3.5 h-3.5" aria-hidden="true" />
                    </button>
                  </div>
                  <ul className="space-y-1.5 max-h-44 overflow-y-auto">
                    {warnings.map((w, idx) => (
                      <li
                        key={`${w.code}-${idx}`}
                        className="text-slate-700 dark:text-slate-300 leading-relaxed"
                      >
                        <span className="font-mono text-[11px] text-amber-700 dark:text-amber-400 mr-1.5">
                          [{w.code}]
                        </span>
                        <span>{w.message}</span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </div>

            {/* Compact Formatting & Insert Toolbar */}
            <div
              role="toolbar"
              aria-label="Markdown formatting tools"
              className="flex items-center gap-0.5 px-2.5 sm:px-3 py-1 sm:py-1.5 border-b border-slate-100 dark:border-slate-800/80 bg-slate-50/70 dark:bg-slate-900/50 overflow-x-auto no-scrollbar shrink-0"
            >
              <button
                type="button"
                onClick={() => insertAtCursor('\n## ', '\n', 'Heading')}
                title="Insert Heading"
                aria-label="Insert Heading"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Heading2 className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => insertAtCursor('**', '**', 'bold text')}
                title="Bold"
                aria-label="Bold"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Bold className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => insertAtCursor('*', '*', 'italic text')}
                title="Italic"
                aria-label="Italic"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Italic className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => insertAtCursor('`', '`', 'code')}
                title="Inline Code"
                aria-label="Inline Code"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Code className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <span className="h-3.5 w-px bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" aria-hidden="true" />
              <button
                type="button"
                onClick={() => insertAtCursor('[', '](https://example.com)', 'link text')}
                title="Insert Link"
                aria-label="Insert Link"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Link2 className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => imageInputRef.current?.click()}
                title="Embed local image (PNG, JPG, WebP, GIF, SVG)"
                aria-label="Embed local image"
                className="min-h-[36px] sm:min-h-0 inline-flex items-center gap-1 px-2 py-1 rounded text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer whitespace-nowrap shrink-0"
              >
                <ImagePlus className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Image</span>
              </button>
              <input
                ref={imageInputRef}
                type="file"
                accept="image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml"
                multiple
                tabIndex={-1}
                aria-hidden="true"
                onChange={handleImageInputChange}
                className="sr-only"
              />
              <button
                type="button"
                onClick={() =>
                  insertAtCursor(
                    '\n| Column A | Column B |\n| :--- | :--- |\n| Value 1 | Value 2 |\n',
                  )
                }
                title="Insert Table"
                aria-label="Insert Table"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Table2 className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => insertAtCursor('\n$$\n', '\n$$\n', 'E = mc^2')}
                title="Insert Math Equation"
                aria-label="Insert Math Equation"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Sigma className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() =>
                  insertAtCursor(
                    '\n```mermaid\nflowchart LR\n  A[Markdown] --> B[Diagram Engine]\n  B --> C[DOCX Image]\n```\n',
                  )
                }
                title="Insert Mermaid Diagram"
                aria-label="Insert Mermaid Diagram"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <Workflow className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => insertAtCursor('\n<!-- pagebreak -->\n')}
                title="Insert Page Break"
                aria-label="Insert Page Break"
                className="min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-1.5 rounded text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors cursor-pointer shrink-0"
              >
                <SeparatorHorizontal className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>

            <textarea
              ref={textareaRef}
              aria-label="Markdown source input"
              value={markdown}
              onKeyDown={handleEditorKeyDown}
              onChange={(e) => {
                const nextValue = e.target.value;
                const nextOffset = e.target.selectionStart ?? nextValue.length;
                setMarkdown(nextValue);
                emitEditorCursor(nextOffset, false, true);
              }}
              onClick={(e) => {
                emitEditorCursor(e.currentTarget.selectionStart ?? 0, true);
              }}
              onKeyUp={(e) => {
                if (
                  e.key === 'ArrowUp' ||
                  e.key === 'ArrowDown' ||
                  e.key === 'ArrowLeft' ||
                  e.key === 'ArrowRight' ||
                  e.key === 'PageUp' ||
                  e.key === 'PageDown' ||
                  e.key === 'Home' ||
                  e.key === 'End'
                ) {
                  emitEditorCursor(e.currentTarget.selectionStart ?? 0, true);
                }
              }}
              onPaste={handlePaste}
              spellCheck={false}
              placeholder="Write or paste Markdown here, drop a .md file, or paste/drop images..."
              className="editor-mono flex-1 w-full p-3.5 sm:p-5 bg-white dark:bg-slate-950 text-[15px] sm:text-[13px] leading-6 text-slate-800 dark:text-slate-200 focus:outline-none resize-none"
            />

            {isDragOver && (
              <div className="absolute inset-0 z-10 bg-blue-50/90 dark:bg-blue-950/85 border-2 border-dashed border-blue-600 flex items-center justify-center pointer-events-none">
                <p className="text-sm font-semibold text-blue-800 dark:text-blue-200">
                  Drop Markdown (.md) or Image files here
                </p>
              </div>
            )}
          </section>

          {/* Draggable Vertical Split Divider (Desktop lg+) */}
          <div
            role="separator"
            aria-orientation="vertical"
            aria-label="Resize Markdown and DOCX panes"
            aria-valuemin={25}
            aria-valuemax={75}
            aria-valuenow={Math.round(splitRatio)}
            tabIndex={0}
            title="Drag to resize panes · Double-click to reset 50/50"
            onPointerDown={handleDividerPointerDown}
            onDoubleClick={() => setSplitRatio(50)}
            onKeyDown={handleDividerKeyDown}
            className={`hidden lg:flex w-1.5 shrink-0 cursor-col-resize items-center justify-center group transition-colors select-none focus:outline-none focus-visible:bg-blue-600 ${
              isDraggingSplit
                ? 'bg-blue-600'
                : 'bg-slate-200 dark:bg-slate-800 hover:bg-blue-500/80 dark:hover:bg-blue-500/80'
            }`}
          >
            <div
              className={`h-8 w-0.5 rounded-full transition-colors ${
                isDraggingSplit
                  ? 'bg-white'
                  : 'bg-slate-400 dark:bg-slate-600 group-hover:bg-white'
              }`}
            />
          </div>

          {/* Center/Right Pane: Live DOCX Preview */}
          <section
            aria-label="Live DOCX preview"
            className={`flex-col min-w-0 flex-1 ${
              mobileView === 'preview' ? 'flex' : 'hidden lg:flex'
            }`}
          >
            <DocxPreviewPane
              docxBytes={docxBytes}
              documentKey={`${selectedSampleId}:${documentSwitchSeq}`}
              markdown={markdown}
              editorCursorSignal={editorCursorSignal}
              mathExpressions={scopedMath.all}
              bodyMathExpressions={scopedMath.body}
              footnoteMathExpressions={scopedMath.footnotes}
              mathEngine={options.math?.engine ?? 'katex'}
              libreOfficeCompat={!!options.math?.libreOfficeCompat}
              katexOptions={options.math?.katexOptions}
              isRendering={isRendering}
              error={convertError}
              zoom={zoom}
              onZoomChange={setZoom}
              isResizing={isDraggingSplit}
            />
          </section>
        </div>

        {/* Collapsible Right Inspector Sidebar */}
        <div
          className={`${
            mobileView === 'settings'
              ? 'block w-full lg:w-[304px] shrink-0 min-h-0'
              : showInspector
                ? 'hidden lg:block lg:w-[304px] shrink-0 min-h-0'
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
            fileName={fileName}
            onFileNameChange={setFileName}
            onOpenConfigJson={() => setShowConfigModal(true)}
          />
        </div>
      </main>

      {/* Mobile & Tablet Thumb-Zone Bottom Navigation (< lg) */}
      <nav
        aria-label="Workspace views"
        role="tablist"
        className="grid lg:hidden grid-cols-3 h-14 border-t border-slate-200 dark:border-slate-800 bg-white/95 dark:bg-slate-900/95 backdrop-blur-sm shrink-0"
      >
        {(
          [
            { id: 'editor', label: 'Markdown', Icon: FilePenLine },
            { id: 'preview', label: 'Preview', Icon: Eye },
            { id: 'settings', label: 'Settings', Icon: SlidersHorizontal },
          ] as const
        ).map(({ id, label, Icon }) => {
          const active = mobileView === id;
          return (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => setMobileView(id)}
              className={`min-h-[44px] flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium transition-colors cursor-pointer ${
                active
                  ? 'text-blue-700 dark:text-blue-400'
                  : 'text-slate-500 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
              }`}
            >
              <Icon className="w-[18px] h-[18px]" aria-hidden="true" />
              <span className="leading-none whitespace-nowrap">{label}</span>
            </button>
          );
        })}
      </nav>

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
