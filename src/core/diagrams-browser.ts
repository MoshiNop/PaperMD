import type { DiagramFormat, DiagramOptions, DiagramRenderer, MarkdownImageItem } from './types';

const MAX_CACHE_ENTRIES = 80;
const diagramCache = new Map<string, MarkdownImageItem>();

// Serialize only Mermaid's own DOM-touching render() calls; Graphviz, SVG, and PNG encoding run concurrently
let mermaidQueue: Promise<unknown> = Promise.resolve();
let mermaidRenderSeq = 0;
let lastInitializedMermaidTheme: string | null = null;
let sharedMermaidHost: HTMLDivElement | null = null;

function enqueueMermaid<T>(fn: () => Promise<T>): Promise<T> {
  const next = mermaidQueue.then(fn, fn);
  mermaidQueue = next.then(
    () => undefined,
    () => undefined,
  );
  return next;
}

export function getDiagramCacheKey(
  code: string,
  format: DiagramFormat,
  options?: DiagramOptions,
): string {
  const theme = options?.theme ?? 'default';
  const scale = options?.scale ?? 2;
  return `${format}:${theme}:${scale}:${code.trim()}`;
}

export function seedDiagramCache(
  entries: ReadonlyArray<{ key: string; item: MarkdownImageItem }>,
): void {
  for (const { key, item } of entries) {
    if (!diagramCache.has(key)) {
      cacheSet(key, item);
    }
  }
}

function cacheSet(key: string, value: MarkdownImageItem): void {
  if (diagramCache.size >= MAX_CACHE_ENTRIES) {
    const firstKey = diagramCache.keys().next().value;
    if (firstKey !== undefined) diagramCache.delete(firstKey);
  }
  diagramCache.set(key, value);
}

/**
 * Normalize an SVG string so it has explicit numeric width/height from its viewBox,
 * valid XML namespaces, self-closing <br/> tags, and clean whitespace for Canvas rasterization.
 */
function normalizeSvgForRasterization(rawSvg: string): {
  svg: string;
  width: number;
  height: number;
} {
  let svg = rawSvg.trim();

  // Strip XML declaration or DOCTYPE that can break inline SVG image loading
  svg = svg.replace(/^<\?xml[^>]*\?>\s*/i, '').replace(/<!DOCTYPE[^>]*>\s*/i, '');

  // Ensure valid XML for <br>, <hr>, and &nbsp; inside SVG/foreignObject
  svg = svg
    .replace(/<br\s*(?!\/)>/gi, '<br/>')
    .replace(/<hr\s*(?!\/)>/gi, '<hr/>')
    .replace(/&nbsp;/g, '&#160;');

  const openTagMatch = svg.match(/<svg\b[^>]*>/i);
  if (!openTagMatch) {
    return { svg, width: 600, height: 300 };
  }

  let openTag = openTagMatch[0];
  let width = 0;
  let height = 0;

  // Prefer viewBox dimensions (Mermaid sets width="100%" with exact coordinates in viewBox)
  const vbMatch = openTag.match(
    /\bviewBox\s*=\s*["']\s*([-\d.]+)\s+([-\d.]+)\s+([\d.]+)\s+([\d.]+)\s*["']/i,
  );
  if (vbMatch) {
    width = Math.ceil(parseFloat(vbMatch[3]));
    height = Math.ceil(parseFloat(vbMatch[4]));
  }

  if (!width || !height) {
    const wMatch = openTag.match(/\bwidth\s*=\s*["']([\d.]+)(?:px|pt)?["']/i);
    const hMatch = openTag.match(/\bheight\s*=\s*["']([\d.]+)(?:px|pt)?["']/i);
    if (wMatch) width = Math.ceil(parseFloat(wMatch[1]));
    if (hMatch) height = Math.ceil(parseFloat(hMatch[1]));
  }

  if (!width || !height) {
    const maxWMatch = openTag.match(/max-width\s*:\s*([\d.]+)px/i);
    width = maxWMatch ? Math.ceil(parseFloat(maxWMatch[1])) : 640;
    height = height || Math.round(width * 0.55);
  }

  width = Math.max(48, Math.min(2400, width));
  height = Math.max(32, Math.min(2400, height));

  // Ensure xmlns attributes
  if (!/\bxmlns\s*=/i.test(openTag)) {
    openTag = openTag.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"');
  }
  if (svg.includes('xlink:') && !/\bxmlns:xlink\s*=/i.test(openTag)) {
    openTag = openTag.replace(/<svg\b/i, '<svg xmlns:xlink="http://www.w3.org/1999/xlink"');
  }

  // Replace percentage/missing width & height with explicit pixel values
  if (/\bwidth\s*=\s*["'][^"']*["']/i.test(openTag)) {
    openTag = openTag.replace(/\bwidth\s*=\s*["'][^"']*["']/i, `width="${width}"`);
  } else {
    openTag = openTag.replace(/<svg\b/i, `<svg width="${width}"`);
  }

  if (/\bheight\s*=\s*["'][^"']*["']/i.test(openTag)) {
    openTag = openTag.replace(/\bheight\s*=\s*["'][^"']*["']/i, `height="${height}"`);
  } else {
    openTag = openTag.replace(/<svg\b/i, `<svg height="${height}"`);
  }

  // Ensure explicit viewBox exists so scaling onto canvas never crops
  if (!/\bviewBox\s*=/i.test(openTag)) {
    openTag = openTag.replace(/<svg\b/i, `<svg viewBox="0 0 ${width} ${height}"`);
  }

  // Strip restrictive max-width CSS inline style so the image renders at exact viewBox size
  openTag = openTag.replace(/max-width\s*:\s*[^;"']+;?/gi, '');

  svg = svg.replace(openTagMatch[0], openTag);
  return { svg, width, height };
}

/**
 * Convert any foreignObject HTML labels to plain SVG <text> as a last-resort fallback
 * if a browser blocks canvas export due to SVG foreignObject tainting.
 */
function stripForeignObjectsToSvgText(svg: string): string {
  return svg.replace(
    /<foreignObject\b([^>]*)>([\s\S]*?)<\/foreignObject>/gi,
    (_full, attrs: string, inner: string) => {
      const wMatch = attrs.match(/\bwidth\s*=\s*["']([\d.]+)/i);
      const hMatch = attrs.match(/\bheight\s*=\s*["']([\d.]+)/i);
      const x = wMatch ? parseFloat(wMatch[1]) / 2 : 0;
      const y = hMatch ? parseFloat(hMatch[1]) / 2 + 4 : 14;
      const plain = inner
        .replace(/<[^>]+>/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
      return `<text x="${x}" y="${y}" text-anchor="middle" font-family="Arial, sans-serif" font-size="13" fill="#1e293b">${plain}</text>`;
    },
  );
}

async function drawSvgToPngBytes(
  svgString: string,
  logicalW: number,
  logicalH: number,
  scale: number,
  bgColor = '#FFFFFF',
): Promise<Uint8Array> {
  const pad = 12;
  const outW = logicalW + pad * 2;
  const outH = logicalH + pad * 2;
  const dataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgString)}`;

  return new Promise<Uint8Array>((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(outW * scale);
        canvas.height = Math.round(outH * scale);
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          reject(new Error('2D canvas context unavailable'));
          return;
        }
        ctx.scale(scale, scale);
        ctx.fillStyle = bgColor;
        ctx.fillRect(0, 0, outW, outH);
        ctx.drawImage(img, pad, pad, logicalW, logicalH);

        canvas.toBlob((blob) => {
          if (!blob) {
            reject(new Error('Canvas PNG export returned null'));
            return;
          }
          blob.arrayBuffer().then(
            (ab) => resolve(new Uint8Array(ab)),
            reject,
          );
        }, 'image/png');
      } catch (err) {
        reject(err);
      }
    };
    img.onerror = () => reject(new Error('Failed to decode SVG diagram image'));
    img.src = dataUrl;
  });
}

export async function svgStringToPngItem(
  rawSvg: string,
  options?: DiagramOptions,
): Promise<MarkdownImageItem | null> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') return null;

  const scale = Math.min(3, Math.max(1, options?.scale ?? 2));
  const bgColor = options?.theme === 'dark' ? '#0f172a' : '#FFFFFF';
  const { svg, width, height } = normalizeSvgForRasterization(rawSvg);

  try {
    const data = await drawSvgToPngBytes(svg, width, height, scale, bgColor);
    return {
      type: 'png',
      data,
      width: width + 24,
      height: height + 24,
    };
  } catch {
    // Fallback: strip foreignObject if canvas was tainted, then retry
    if (/<foreignObject\b/i.test(svg)) {
      const safeSvg = stripForeignObjectsToSvgText(svg);
      const data = await drawSvgToPngBytes(safeSvg, width, height, scale, bgColor);
      return {
        type: 'png',
        data,
        width: width + 24,
        height: height + 24,
      };
    }
    throw new Error('Could not rasterize SVG diagram to PNG');
  }
}

function getSharedMermaidHost(): HTMLDivElement {
  if (sharedMermaidHost && document.body.contains(sharedMermaidHost)) {
    return sharedMermaidHost;
  }
  const host = document.createElement('div');
  host.style.position = 'fixed';
  host.style.left = '-100000px';
  host.style.top = '0';
  host.style.width = '760px';
  host.style.opacity = '0';
  host.style.pointerEvents = 'none';
  host.setAttribute('aria-hidden', 'true');
  document.body.appendChild(host);
  sharedMermaidHost = host;
  return host;
}

async function renderMermaidToSvg(code: string, options?: DiagramOptions): Promise<string> {
  const mermaidMod = await import('mermaid');
  const mermaid = mermaidMod.default;
  const theme = options?.theme ?? 'default';

  if (lastInitializedMermaidTheme !== theme) {
    mermaid.initialize({
      startOnLoad: false,
      securityLevel: 'strict',
      suppressErrorRendering: true,
      theme,
      fontFamily: 'Arial, Helvetica, sans-serif',
      htmlLabels: false,
      flowchart: {
        htmlLabels: false,
        useMaxWidth: false,
        curve: 'basis',
      },
      class: {
        htmlLabels: false,
        useMaxWidth: false,
      },
      state: {
        useMaxWidth: false,
      },
      sequence: {
        useMaxWidth: false,
      },
      gantt: {
        useMaxWidth: false,
        barHeight: 24,
        barGap: 6,
        fontSize: 13,
        sectionFontSize: 13,
        topPadding: 44,
        leftPadding: 110,
        rightPadding: 36,
      },
      er: {
        useMaxWidth: false,
      },
      pie: {
        useMaxWidth: false,
      },
      gitGraph: {
        useMaxWidth: false,
      },
      xyChart: {
        useMaxWidth: false,
        width: 680,
        height: 360,
      },
      timeline: {
        useMaxWidth: false,
      },
      journey: {
        useMaxWidth: false,
      },
      quadrantChart: {
        useMaxWidth: false,
        chartWidth: 560,
        chartHeight: 460,
      },
      requirement: {
        useMaxWidth: false,
      },
      c4: {
        useMaxWidth: false,
      },
      sankey: {
        useMaxWidth: false,
        width: 640,
        height: 360,
      },
      block: {
        useMaxWidth: false,
      },
      packet: {
        useMaxWidth: false,
      },
      kanban: {
        useMaxWidth: false,
      },
      architecture: {
        useMaxWidth: false,
      },
    } as Parameters<typeof mermaid.initialize>[0]);
    lastInitializedMermaidTheme = theme;
  }

  const id = `papermd-mmd-${++mermaidRenderSeq}`;
  const host = getSharedMermaidHost();

  try {
    const result = await mermaid.render(id, code, host);
    return result.svg;
  } finally {
    host.innerHTML = '';
    document.getElementById(`d${id}`)?.remove();
    document.getElementById(id)?.remove();
  }
}

let vizPromise: Promise<{ renderString: (src: string, opts?: { format?: string }) => string }> | null = null;

async function renderGraphvizToSvg(code: string): Promise<string> {
  if (!vizPromise) {
    vizPromise = import('@viz-js/viz').then((mod) => mod.instance());
  }
  const viz = await vizPromise;
  return viz.renderString(code, { format: 'svg' });
}

export const browserDiagramRenderer: DiagramRenderer = {
  async render(
    code: string,
    format: DiagramFormat,
    options?: DiagramOptions,
  ): Promise<MarkdownImageItem | null> {
    if (typeof document === 'undefined') return null;

    const trimmed = code.trim();
    if (!trimmed) return null;

    const cacheKey = getDiagramCacheKey(trimmed, format, options);
    const cached = diagramCache.get(cacheKey);
    if (cached) return cached;

    let svg: string;
    if (format === 'mermaid') {
      // Only serialize Mermaid's DOM render step; PNG rasterization runs concurrently outside the lock
      svg = await enqueueMermaid(async () => {
        const again = diagramCache.get(cacheKey);
        if (again) return '';
        return renderMermaidToSvg(trimmed, options);
      });
      const again = diagramCache.get(cacheKey);
      if (again) return again;
    } else if (format === 'graphviz') {
      svg = await renderGraphvizToSvg(trimmed);
    } else {
      svg = trimmed;
    }

    const item = await svgStringToPngItem(svg, options);
    if (item) {
      cacheSet(cacheKey, item);
    }
    return item;
  },
};
