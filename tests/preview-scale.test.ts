import { describe, expect, it } from 'vitest';
import {
  computePreviewScale,
  computeScaledBoxSize,
  DEFAULT_PREVIEW_ZOOM,
} from '../src/utils/previewScale';

describe('previewScale helpers', () => {
  it('fits desktop half-pane width to 98% by default', () => {
    const scale = computePreviewScale({
      stageWidth: 716,
      pageWidth: 794,
      zoomPercent: DEFAULT_PREVIEW_ZOOM,
    });
    const renderedWidth = 794 * scale;
    expect(renderedWidth / 716).toBeCloseTo(0.98, 2);
  });

  it('fits mobile 390px viewport width to 98% with zero horizontal overflow', () => {
    const scale = computePreviewScale({
      stageWidth: 390,
      pageWidth: 794,
      zoomPercent: DEFAULT_PREVIEW_ZOOM,
    });
    const renderedWidth = 794 * scale;
    expect(renderedWidth).toBeLessThanOrEqual(390);
    expect(renderedWidth / 390).toBeCloseTo(0.98, 2);
  });

  it('scales proportionally when zooming in or out and handles hidden stage gracefully', () => {
    const at98 = computePreviewScale({ stageWidth: 700, pageWidth: 794, zoomPercent: 98 });
    const at50 = computePreviewScale({ stageWidth: 700, pageWidth: 794, zoomPercent: 50 });
    const at130 = computePreviewScale({ stageWidth: 700, pageWidth: 794, zoomPercent: 130 });
    expect(at50).toBeLessThan(at98);
    expect(at130).toBeGreaterThan(at98);

    const hidden = computePreviewScale({ stageWidth: 0, pageWidth: 794, zoomPercent: 98 });
    expect(hidden).toBe(0.98);
  });

  it('computes exact scaled wrapper dimensions to eliminate dead scroll space', () => {
    const box = computeScaledBoxSize({
      contentWidth: 794,
      contentHeight: 4000,
      scale: 0.4814,
    });
    expect(box.width).toBe(383);
    expect(box.height).toBe(1926);
  });
});
