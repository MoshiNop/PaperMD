import type { IMarkdownTheme, PageSetupOptions, PageSizePreset, ThemePresetName } from './types';

/**
 * Default PaperMD theme colors, sizes, spacing, and layout options.
 */
export const defaultTheme: IMarkdownTheme = {
  // Colors (hex without #)
  tag: 'ED7D31',
  border: 'A5A5A5',
  heading1: '2F5597',
  heading2: '5B9BD5',
  heading3: '44546A',
  heading4: '44546A',
  heading5: '44546A',
  heading6: '44546A',
  link: '0563C1',
  code: '032F62',
  codespan: '70AD47',
  codeBackground: 'f6f6f7',
  blockquote: '666666',
  blockquoteBackground: 'F9F9F9',
  del: 'FF0000',
  hr: 'D9D9D9',
  html: '4472C4',
  tableHeaderBackground: 'F2F2F2',

  // Sizes (pt) & Spacing
  heading1Size: 18,
  heading2Size: 16,
  heading3Size: 14,
  heading4Size: 13,
  heading5Size: 12,
  heading6Size: 12,
  bodySize: 12,
  lineSpacing: 1.0,
  spaceSize: 6,
  codeSize: 11,
  linkUnderline: true,
};

/**
 * Academic preset: classical serif body, generous line spacing, deep navy headings,
 * crisp academic margins (1in), subdued monochrome tables.
 */
export const academicTheme: IMarkdownTheme = {
  ...defaultTheme,
  heading1: '1B2A4A',
  heading2: '243B6B',
  heading3: '2C3E50',
  heading4: '34495E',
  heading5: '4A5568',
  heading6: '4A5568',
  link: '1A4B8C',
  code: '1E293B',
  codespan: '7C2D12',
  codeBackground: 'F8FAFC',
  blockquote: '374151',
  blockquoteBackground: 'F8FAFC',
  del: 'B91C1C',
  hr: 'CBD5E1',
  html: '334155',
  tag: '9A3412',
  border: '94A3B8',
  tableHeaderBackground: 'EDF2F7',
  tableBandedRowBackground: 'F8FAFC',
  bodyColor: '111827',
  heading1Size: 16,
  heading2Size: 14,
  heading3Size: 12.5,
  heading4Size: 11.5,
  heading5Size: 11,
  heading6Size: 11,
  bodySize: 11,
  codeSize: 9.5,
  spaceSize: 6,
  lineSpacing: 1.35,
  linkUnderline: false,
  bodyFont: 'Georgia',
  headingFont: 'Georgia',
  codeFont: 'Consolas',
  blockquoteFont: 'Georgia',
  margin: '1in',
  collapseEmptyLines: true,
  imageHorizontalAlign: 'center',
  imageDefaultSize: 'auto',
};

/**
 * Executive Report preset: clean geometric sans-serif headings, slate accents,
 * high-readability spacing, banded tables, balanced 2.2cm margins.
 */
export const reportTheme: IMarkdownTheme = {
  ...defaultTheme,
  heading1: '0F172A',
  heading2: '1D4ED8',
  heading3: '1E3A8A',
  heading4: '334155',
  heading5: '475569',
  heading6: '64748B',
  link: '1D4ED8',
  code: '0F172A',
  codespan: '0F766E',
  codeBackground: 'F1F5F9',
  blockquote: '334155',
  blockquoteBackground: 'F8FAFC',
  del: 'DC2626',
  hr: 'E2E8F0',
  html: '1D4ED8',
  tag: 'C2410C',
  border: 'CBD5E1',
  tableHeaderBackground: 'E2E8F0',
  tableBandedRowBackground: 'F8FAFC',
  bodyColor: '1E293B',
  heading1Size: 22,
  heading2Size: 16,
  heading3Size: 13.5,
  heading4Size: 12,
  heading5Size: 11,
  heading6Size: 10.5,
  bodySize: 11,
  codeSize: 10,
  spaceSize: 6,
  lineSpacing: 1.25,
  linkUnderline: false,
  bodyFont: 'Calibri',
  headingFont: 'Segoe UI',
  codeFont: 'Consolas',
  blockquoteFont: 'Calibri',
  margin: '2.2cm 2.2cm 2.2cm 2.2cm',
  collapseEmptyLines: true,
  imageHorizontalAlign: 'center',
  imageDefaultSize: 'auto',
};

/**
 * Minimal preset: understated editorial monochrome with crisp ink hierarchy
 * and quiet borders.
 */
export const minimalTheme: IMarkdownTheme = {
  ...defaultTheme,
  heading1: '111111',
  heading2: '222222',
  heading3: '333333',
  heading4: '444444',
  heading5: '555555',
  heading6: '666666',
  link: '111111',
  code: '1F2937',
  codespan: '374151',
  codeBackground: 'F5F5F5',
  blockquote: '525252',
  blockquoteBackground: 'FAFAFA',
  del: '737373',
  hr: 'E5E5E5',
  html: '404040',
  tag: '525252',
  border: 'D4D4D4',
  tableHeaderBackground: 'F5F5F5',
  tableBandedRowBackground: 'FAFAFA',
  bodyColor: '171717',
  heading1Size: 20,
  heading2Size: 15,
  heading3Size: 13,
  heading4Size: 11.5,
  heading5Size: 11,
  heading6Size: 10.5,
  bodySize: 10.5,
  codeSize: 9.5,
  spaceSize: 5,
  lineSpacing: 1.2,
  linkUnderline: true,
  bodyFont: 'Helvetica',
  headingFont: 'Helvetica',
  codeFont: 'Courier New',
  blockquoteFont: 'Helvetica',
  margin: '2.5cm',
  collapseEmptyLines: true,
  imageHorizontalAlign: 'left',
  imageDefaultSize: 'auto',
};

export const themePresets: Record<ThemePresetName, IMarkdownTheme> = {
  default: defaultTheme,
  academic: academicTheme,
  report: reportTheme,
  minimal: minimalTheme,
};

/**
 * Resolve a complete, cloned IMarkdownTheme from optional preset + user overrides.
 * Never returns a shared mutable reference.
 */
export function resolveTheme(
  overrides?: Partial<IMarkdownTheme>,
  preset: ThemePresetName = 'default',
): IMarkdownTheme {
  const base = themePresets[preset] ?? defaultTheme;
  const merged: IMarkdownTheme = { ...base };
  if (overrides) {
    for (const [k, v] of Object.entries(overrides)) {
      if (v !== undefined && v !== null) {
        (merged as unknown as Record<string, unknown>)[k] = v;
      }
    }
  }
  return merged;
}

// ============================================================
// Page Dimensions & Margin Math (twips: 1pt = 20, 1in = 1440)
// ============================================================

export const PT_TO_TWIPS = 20;
export const IN_TO_TWIPS = 1440;
export const CM_TO_TWIPS = 1440 / 2.54;
export const MM_TO_TWIPS = 1440 / 25.4;

export const PAGE_SIZES: Record<Exclude<PageSizePreset, 'Custom'>, { width: number; height: number }> = {
  A4: { width: 11906, height: 16838 }, // 210mm x 297mm
  Letter: { width: 12240, height: 15840 }, // 8.5in x 11in
  Legal: { width: 12240, height: 20160 }, // 8.5in x 14in
  A5: { width: 8391, height: 11906 }, // 148mm x 210mm
};

export const DEFAULT_MARGIN_TWIPS = 1440; // 1 inch

export function parseLengthToTwips(val: string | number): number {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? Math.round(val * PT_TO_TWIPS) : 0;
  }
  const s = String(val).trim();
  if (!s) return 0;

  const cmMatch = s.match(/^(-?[\d.]+)\s*cm$/i);
  if (cmMatch) return Math.round(parseFloat(cmMatch[1]) * CM_TO_TWIPS);

  const mmMatch = s.match(/^(-?[\d.]+)\s*mm$/i);
  if (mmMatch) return Math.round(parseFloat(mmMatch[1]) * MM_TO_TWIPS);

  const inMatch = s.match(/^(-?[\d.]+)\s*(?:in|inch|inches)$/i);
  if (inMatch) return Math.round(parseFloat(inMatch[1]) * IN_TO_TWIPS);

  const pxMatch = s.match(/^(-?[\d.]+)\s*px$/i);
  if (pxMatch) return Math.round(parseFloat(pxMatch[1]) * (IN_TO_TWIPS / 96));

  const pcMatch = s.match(/^(-?[\d.]+)\s*pc$/i);
  if (pcMatch) return Math.round(parseFloat(pcMatch[1]) * 240);

  const num = parseFloat(s.replace(/pt$/i, '').trim());
  return Number.isNaN(num) ? 0 : Math.round(num * PT_TO_TWIPS);
}

export interface ResolvedPageMargins {
  top?: number;
  right?: number;
  bottom?: number;
  left?: number;
}

/**
 * Resolve page margins in twips from CSS-shorthand `margin` + verbose overrides.
 * Returns null when no margin properties are configured.
 */
export function resolvePageMargins(
  theme: Partial<IMarkdownTheme>,
): ResolvedPageMargins | null {
  const hasShorthand = theme.margin != null && theme.margin !== '';
  const hasVerbose =
    theme.marginTop != null ||
    theme.marginRight != null ||
    theme.marginBottom != null ||
    theme.marginLeft != null;

  if (!hasShorthand && !hasVerbose) return null;

  const margins: ResolvedPageMargins = {};

  if (hasShorthand) {
    const m = theme.margin!;
    const parts = typeof m === 'number' ? [m] : String(m).trim().split(/\s+/);
    const values = parts.map((p) => parseLengthToTwips(p));

    if (values.length === 1) {
      margins.top = margins.right = margins.bottom = margins.left = values[0];
    } else if (values.length === 2) {
      margins.top = margins.bottom = values[0];
      margins.right = margins.left = values[1];
    } else if (values.length === 3) {
      margins.top = values[0];
      margins.right = margins.left = values[1];
      margins.bottom = values[2];
    } else {
      margins.top = values[0];
      margins.right = values[1];
      margins.bottom = values[2];
      margins.left = values[3];
    }
  }

  if (theme.marginTop != null) margins.top = parseLengthToTwips(theme.marginTop);
  if (theme.marginRight != null) margins.right = parseLengthToTwips(theme.marginRight);
  if (theme.marginBottom != null) margins.bottom = parseLengthToTwips(theme.marginBottom);
  if (theme.marginLeft != null) margins.left = parseLengthToTwips(theme.marginLeft);

  return margins;
}

export function resolvePageDimensionsTwips(page?: PageSetupOptions): {
  width: number;
  height: number;
  orientation: 'portrait' | 'landscape';
} {
  const preset = page?.size ?? 'A4';
  let baseWidth = PAGE_SIZES.A4.width;
  let baseHeight = PAGE_SIZES.A4.height;

  if (preset === 'Custom') {
    baseWidth = page?.width != null ? parseLengthToTwips(page.width) : PAGE_SIZES.A4.width;
    baseHeight = page?.height != null ? parseLengthToTwips(page.height) : PAGE_SIZES.A4.height;
  } else if (preset in PAGE_SIZES) {
    baseWidth = PAGE_SIZES[preset].width;
    baseHeight = PAGE_SIZES[preset].height;
  }

  const orientation = page?.orientation ?? 'portrait';
  if (orientation === 'landscape' && baseWidth < baseHeight) {
    return { width: baseHeight, height: baseWidth, orientation };
  }
  return { width: baseWidth, height: baseHeight, orientation };
}

/**
 * Compute usable page width/height in pixels at 96 DPI respecting page size & margins.
 */
export function getUsablePageDimensions(
  theme?: Partial<IMarkdownTheme>,
  page?: PageSetupOptions,
): { maxWidthPx: number; maxHeightPx: number; usableWidthTwips: number } {
  const margins = theme ? resolvePageMargins(theme) : null;
  const { width, height } = resolvePageDimensionsTwips(page);

  const marginLeft = margins?.left ?? DEFAULT_MARGIN_TWIPS;
  const marginRight = margins?.right ?? DEFAULT_MARGIN_TWIPS;
  const marginTop = margins?.top ?? DEFAULT_MARGIN_TWIPS;
  const marginBottom = margins?.bottom ?? DEFAULT_MARGIN_TWIPS;

  const usableWidthTwips = Math.max(1440, width - marginLeft - marginRight);
  const usableHeightTwips = Math.max(1440, height - marginTop - marginBottom);

  const maxWidthPx = Math.round((usableWidthTwips / IN_TO_TWIPS) * 96);
  const maxHeightPx = Math.round((usableHeightTwips / IN_TO_TWIPS) * 96);

  return { maxWidthPx, maxHeightPx, usableWidthTwips };
}
