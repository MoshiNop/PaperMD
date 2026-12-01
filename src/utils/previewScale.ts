export const DEFAULT_PREVIEW_ZOOM = 98;
export const MIN_PREVIEW_ZOOM = 50;
export const MAX_PREVIEW_ZOOM = 150;
export const DEFAULT_PAGE_WIDTH_PX = 794; // A4 width at 96 DPI

export interface PreviewScaleInput {
  stageWidth: number;
  pageWidth: number;
  zoomPercent: number;
}

/**
 * Computes the proportional CSS transform scale so that at `zoomPercent = 98`
 * the natural Word page fits 98% of the preview pane width across desktop,
 * tablet, and mobile viewports without squishing page margins or tables.
 */
export function computePreviewScale({
  stageWidth,
  pageWidth,
  zoomPercent,
}: PreviewScaleInput): number {
  const safePageWidth =
    Number.isFinite(pageWidth) && pageWidth > 100 ? pageWidth : DEFAULT_PAGE_WIDTH_PX;
  const safeZoom = Math.min(
    MAX_PREVIEW_ZOOM,
    Math.max(MIN_PREVIEW_ZOOM, Number.isFinite(zoomPercent) ? zoomPercent : DEFAULT_PREVIEW_ZOOM),
  );

  if (!Number.isFinite(stageWidth) || stageWidth <= 40) {
    return safeZoom / 100;
  }

  // Fit the page cleanly to the target percentage of the available stage width.
  // Cap maximum magnification on ultra-wide panes so pages remain crisp and readable.
  const rawScale = (stageWidth / safePageWidth) * (safeZoom / 100);
  return Math.min(1.6, Math.max(0.25, Math.round(rawScale * 10000) / 10000));
}

export interface ScaledBoxInput {
  contentWidth: number;
  contentHeight: number;
  scale: number;
}

/**
 * Computes the layout dimensions for the outer sizing box wrapping a CSS-scaled
 * docx-preview container so scrolling matches the exact visual height with zero
 * empty trailing whitespace.
 */
export function computeScaledBoxSize({
  contentWidth,
  contentHeight,
  scale,
}: ScaledBoxInput): { width: number; height: number } {
  const safeScale = Number.isFinite(scale) && scale > 0 ? scale : 1;
  const width =
    Number.isFinite(contentWidth) && contentWidth > 0 ? Math.ceil(contentWidth * safeScale) : 0;
  const height =
    Number.isFinite(contentHeight) && contentHeight > 0 ? Math.ceil(contentHeight * safeScale) : 0;
  return { width, height };
}
