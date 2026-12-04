import { XMLValidator } from 'fast-xml-parser';
import { createFallbackPngBytes, parseSvgDimensions } from '../images';
import type { DiagramFormat, DiagramOptions, DiagramRenderer, MarkdownImageItem } from '../types';

interface VizInstanceLike {
  renderString(src: string, options?: { format?: 'svg' }): string;
}

let vizInstancePromise: Promise<VizInstanceLike> | null = null;

function getVizInstance(): Promise<VizInstanceLike> {
  if (!vizInstancePromise) {
    vizInstancePromise = import('@viz-js/viz')
      .then((mod) => mod.instance())
      .catch((err) => {
        vizInstancePromise = null;
        throw err;
      });
  }
  return vizInstancePromise;
}

function buildSvgImageItem(rawSvg: string): MarkdownImageItem | null {
  const trimmed = rawSvg.trim();
  if (!trimmed || !/<svg\b/i.test(trimmed)) {
    return null;
  }

  const normalizedSvg = /<svg\b[^>]*\bxmlns=/i.test(trimmed)
    ? trimmed
    : trimmed.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"');

  if (XMLValidator.validate(normalizedSvg) !== true) {
    return null;
  }

  const dims = parseSvgDimensions(normalizedSvg);
  return {
    type: 'svg',
    data: new TextEncoder().encode(normalizedSvg),
    fallbackPng: createFallbackPngBytes(),
    width: dims.width,
    height: dims.height,
  };
}

/**
 * Node.js diagram renderer supporting Graphviz DOT (via @viz-js/viz WASM) and inline SVG.
 * Pure Node has no DOM, so Mermaid blocks return `null` to gracefully preserve source code.
 */
export const nodeDiagramRenderer: DiagramRenderer = {
  async render(
    code: string,
    format: DiagramFormat,
    _options?: DiagramOptions,
  ): Promise<MarkdownImageItem | null> {
    const trimmed = code.trim();
    if (!trimmed) return null;

    if (format === 'mermaid') {
      return null;
    }

    if (format === 'svg') {
      return buildSvgImageItem(trimmed);
    }

    if (format === 'graphviz') {
      const viz = await getVizInstance();
      const svg = viz.renderString(trimmed, { format: 'svg' });
      return buildSvgImageItem(svg);
    }

    return null;
  },
};
