import { describe, expect, it } from 'vitest';
import {
  createDefaultStyle,
  createDocumentStyle,
  createMarkdownStyle,
  defaultTheme,
  getUsablePageDimensions,
  MarkdownDocx,
  resolvePageMargins,
  resolveTheme,
  themePresets,
  validateDocxBuffer,
} from '../src/core/entry-node';

describe('Default Theme & Built-in Presets', () => {
  it('defines all defaultTheme colors, sizes, spacing, and booleans accurately', () => {
    expect(defaultTheme).toEqual({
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
    });
  });

  it('applies fonts and falls back codeFont to Courier New', () => {
    const defaultStyles = createMarkdownStyle({});
    expect(defaultStyles.code.run?.font).toBe('Courier New');
    expect(defaultStyles.codespan.run?.font).toBe('Courier New');
    expect(defaultStyles.html.run?.font).toBe('Courier New');
    expect(defaultStyles.tag.run?.font).toBe('Courier New');
    expect(defaultStyles.heading1.run?.font).toBeUndefined();
    expect(defaultStyles.blockquote.run?.font).toBeUndefined();

    const custom = createMarkdownStyle({
      codeFont: 'JetBrains Mono',
      headingFont: 'Georgia',
      blockquoteFont: 'Palatino',
      linkUnderline: false,
    });
    expect(custom.code.run?.font).toBe('JetBrains Mono');
    expect(custom.codespan.run?.font).toBe('JetBrains Mono');
    expect(custom.heading1.run?.font).toBe('Georgia');
    expect(custom.heading6.run?.font).toBe('Georgia');
    expect(custom.blockquote.run?.font).toBe('Palatino');
    expect(custom.link.run?.underline).toBeUndefined();

    const docDef = createDefaultStyle({ bodySize: 14, lineSpacing: 1.5, bodyFont: 'Times New Roman' });
    expect(docDef.document?.run?.size).toBe(28);
    expect(docDef.document?.run?.font).toBe('Times New Roman');
    expect(docDef.document?.paragraph?.spacing?.line).toBe(360);
  });

  it('ships four distinct valid built-in theme presets (default, academic, report, minimal)', async () => {
    for (const preset of ['default', 'academic', 'report', 'minimal'] as const) {
      expect(themePresets[preset]).toBeDefined();
      const resolved = resolveTheme(undefined, preset);
      expect(resolved.heading1).toMatch(/^[0-9A-Fa-f]{6}$/);

      const docStyle = createDocumentStyle({ preset });
      expect(docStyle.paragraphStyles?.length).toBeGreaterThan(10);

      const buf = await new MarkdownDocx(`# Preset ${preset}\n\nBody paragraph.`, { preset }).toBuffer();
      const val = await validateDocxBuffer(buf);
      expect(val.valid).toBe(true);
    }
  });
});

describe('Page Margins CSS-Shorthand & Overrides', () => {
  it('returns null when no margin properties are set', () => {
    expect(resolvePageMargins({})).toBeNull();
  });

  it('parses 1, 2, 3, and 4 value shorthands with pt, cm, mm, and in/inch units', () => {
    expect(resolvePageMargins({ margin: 72 })).toEqual({
      top: 1440,
      right: 1440,
      bottom: 1440,
      left: 1440,
    });

    expect(resolvePageMargins({ margin: '1in 0.5inch' })).toEqual({
      top: 1440,
      bottom: 1440,
      right: 720,
      left: 720,
    });

    expect(resolvePageMargins({ margin: '2cm 1.5cm 1cm' })).toEqual({
      top: Math.round(2 * (1440 / 2.54)),
      right: Math.round(1.5 * (1440 / 2.54)),
      left: Math.round(1.5 * (1440 / 2.54)),
      bottom: Math.round(1 * (1440 / 2.54)),
    });

    expect(resolvePageMargins({ margin: '10pt 20pt 30pt 40pt' })).toEqual({
      top: 200,
      right: 400,
      bottom: 600,
      left: 800,
    });
  });

  it('allows verbose marginTop/Right/Bottom/Left to override shorthand', () => {
    expect(
      resolvePageMargins({
        margin: '1in',
        marginTop: '2in',
        marginLeft: 36,
      }),
    ).toEqual({
      top: 2880,
      right: 1440,
      bottom: 1440,
      left: 720,
    });
  });

  it('computes usable page dimensions respecting margins and page size', () => {
    const defDims = getUsablePageDimensions();
    expect(defDims.maxWidthPx).toBe(602);
    expect(defDims.maxHeightPx).toBe(931);

    const wideMargins = getUsablePageDimensions({ margin: '2in' });
    expect(wideMargins.maxWidthPx).toBeLessThan(defDims.maxWidthPx);
  });
});
