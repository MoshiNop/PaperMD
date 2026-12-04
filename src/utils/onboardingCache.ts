import JSZip from 'jszip';
import { getDiagramCacheKey, seedDiagramCache } from '../core/diagrams-browser';
import { parseMarkdownToIr } from '../core/parser';
import type {
  DiagramOptions,
  MarkdownDocxOptions,
  MarkdownImageItem,
} from '../core/types';

export interface OnboardingManifest {
  fingerprint: string;
  diagrams: Array<{
    index: number;
    mediaPath: string;
    width: number;
    height: number;
  }>;
  images: Array<{
    src: string;
    mediaPath: string;
    type: MarkdownImageItem['type'];
    width: number;
    height: number;
  }>;
}

/**
 * Deterministic fast FNV-1a 32-bit fingerprint of onboarding Markdown + options.
 * Prevents ever serving a stale pre-baked .docx if the default sample changes.
 */
export function computeOnboardingFingerprint(
  markdown: string,
  options: MarkdownDocxOptions,
): string {
  const payloadObj: Record<string, unknown> = {
    markdown,
    preset: options.preset ?? 'default',
    gfm: options.gfm ?? true,
    toc: options.toc ?? false,
    codeHighlight: options.codeHighlight ?? true,
    smartTypography: options.smartTypography ?? false,
    emojiShortcodes: options.emojiShortcodes ?? false,
    numberFiguresAndTables: options.numberFiguresAndTables ?? false,
    page: options.page ?? null,
    theme: options.theme ?? null,
    math: options.math ?? null,
    diagrams: options.diagrams ?? null,
    ignoreImage: !!options.ignoreImage,
    ignoreFootnote: !!options.ignoreFootnote,
    ignoreHtml: !!options.ignoreHtml,
    htmlMode: options.htmlMode ?? 'safe',
    footnoteMode: options.footnoteMode ?? 'footnotes',
    dir: options.dir ?? 'ltr',
  };

  // Append extra option fields ONLY when non-empty/truthy so default options
  // preserve the exact FNV-1a fingerprint in public/samples/onboarding-manifest.json.
  if (options.breaks) payloadObj.breaks = true;
  if (options.pedantic) payloadObj.pedantic = true;
  if (options.lang) payloadObj.lang = options.lang;
  if (options.landscapeWideTables) {
    payloadObj.landscapeWideTables = options.landscapeWideTables;
  }
  if (options.document && Object.keys(options.document).length > 0) {
    payloadObj.document = options.document;
  }
  if (options.referenceDoc) {
    payloadObj.referenceDoc = options.referenceDoc.byteLength;
  }

  const payload = JSON.stringify(payloadObj);

  let hash = 0x811c9dc5;
  for (let i = 0; i < payload.length; i++) {
    hash ^= payload.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0).toString(16).padStart(8, '0');
}

// Kick off pre-baked onboarding fetches immediately when this module loads
// so they overlap with React hydration and initial layout.
let prebakedPromise: Promise<{ bytes: Uint8Array; manifest: OnboardingManifest } | null> | null =
  null;

export function preloadOnboardingBundle(): Promise<{
  bytes: Uint8Array;
  manifest: OnboardingManifest;
} | null> {
  if (typeof window === 'undefined') return Promise.resolve(null);
  if (!prebakedPromise) {
    prebakedPromise = Promise.all([
      fetch('/samples/onboarding.docx'),
      fetch('/samples/onboarding-manifest.json'),
    ])
      .then(async ([docxRes, manifestRes]) => {
        if (!docxRes.ok || !manifestRes.ok) return null;
        const [ab, manifest] = await Promise.all([
          docxRes.arrayBuffer(),
          manifestRes.json() as Promise<OnboardingManifest>,
        ]);
        const bytes = new Uint8Array(ab);
        // Basic ZIP magic check (PK\x03\x04) so SPA HTML fallbacks are never treated as DOCX
        if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
          return null;
        }
        return { bytes, manifest };
      })
      .catch(() => null);
  }
  return prebakedPromise;
}

/**
 * Hydrate the in-memory diagram and image caches directly from the already-downloaded
 * onboarding .docx archive so subsequent edits skip re-rendering unchanged diagrams
 * and skip downloading Mermaid/Graphviz until a diagram is actually edited or added.
 */
export async function hydrateCachesFromOnboardingDocx(
  docxBytes: Uint8Array,
  manifest: OnboardingManifest,
  markdown: string,
  options: MarkdownDocxOptions,
  imageCache: Map<string, MarkdownImageItem>,
): Promise<void> {
  const zip = await JSZip.loadAsync(docxBytes);
  const ir = parseMarkdownToIr(markdown, options);
  const diagramOpts: DiagramOptions =
    typeof options.diagrams === 'object' ? options.diagrams : { enabled: true };

  const diagramEntries: Array<{ key: string; item: MarkdownImageItem }> = [];

  await Promise.all([
    ...manifest.diagrams.map(async (entry) => {
      const srcDiagram = ir.diagrams[entry.index];
      if (!srcDiagram) return;
      const file = zip.file(entry.mediaPath);
      if (!file) return;
      const data = await file.async('uint8array');
      const key = getDiagramCacheKey(srcDiagram.value, srcDiagram.format, diagramOpts);
      diagramEntries.push({
        key,
        item: {
          type: 'png',
          data,
          width: entry.width,
          height: entry.height,
        },
      });
    }),
    ...manifest.images.map(async (entry) => {
      if (imageCache.has(entry.src)) return;
      const file = zip.file(entry.mediaPath);
      if (!file) return;
      const data = await file.async('uint8array');
      imageCache.set(entry.src, {
        type: entry.type,
        data,
        width: entry.width,
        height: entry.height,
      });
    }),
  ]);

  if (diagramEntries.length > 0) {
    seedDiagramCache(diagramEntries);
  }
}
