import { describe, expect, it } from 'vitest';
import { PLAYGROUND_SAMPLES } from '../src/data/samples';
import {
  computePreviewScrollTarget,
  extractEditorCursorTarget,
  findBestBlockIndex,
  stripMarkdownLineSyntax,
} from '../src/utils/previewScrollSync';

describe('previewScrollSync', () => {
  const showcase = PLAYGROUND_SAMPLES[0].markdown;

  it('strips Markdown formatting into clean comparable plain text', () => {
    expect(
      stripMarkdownLineSyntax('## **Charts** & [Graphs](https://example.com) :sparkles:'),
    ).toBe('charts graphs');
    expect(stripMarkdownLineSyntax('- [x] Native Word `styles` and **captions**')).toBe(
      'native word styles and captions',
    );
    expect(stripMarkdownLineSyntax('![Editorial document layout](/samples/a.jpg "540xauto")')).toBe(
      'editorial document layout',
    );
    expect(stripMarkdownLineSyntax('| Headings | `Markdown` | 100% |')).toBe(
      'headings markdown 100',
    );
  });

  it('detects YAML frontmatter cursors and navigates to top', () => {
    const titleIdx = showcase.indexOf('title: PaperMD');
    const target = extractEditorCursorTarget(showcase, titleIdx + 5);
    expect(target.isInFrontmatter).toBe(true);
    expect(target.documentProgress).toBe(0);

    const scroll = computePreviewScrollTarget({
      blocks: [{ text: 'papermd complete feature guide', top: 40, height: 48 }],
      target,
      currentScrollTop: 1500,
      viewportHeight: 800,
      totalScrollHeight: 4000,
    });
    expect(scroll.scrollTop).toBe(0);
    expect(scroll.alreadyVisible).toBe(false);
  });

  it('targets enclosing heading when editing inside a fenced Mermaid diagram', () => {
    const mermaidIdx = showcase.indexOf('xychart-beta');
    expect(mermaidIdx).toBeGreaterThan(0);

    const target = extractEditorCursorTarget(showcase, mermaidIdx + 4);
    expect(target.isInFrontmatter).toBe(false);
    expect(target.lineText).toBe('');
    expect(target.nearestHeading).toContain('throughput benchmark');
    expect(target.nextHeading).toContain('content composition');
  });

  it('disambiguates duplicate blocks using document progress', () => {
    const blocks = [
      { text: 'summary', top: 100, height: 30 },
      { text: 'body content one', top: 500, height: 40 },
      { text: 'summary', top: 3200, height: 30 },
    ];
    expect(findBestBlockIndex(blocks, 'summary', 0.05, 3600)).toBe(0);
    expect(findBestBlockIndex(blocks, 'summary', 0.9, 3600)).toBe(2);
  });

  it('scrolls to edited block when outside comfort band and stays steady when already visible', () => {
    const blocks = [
      { text: 'welcome to papermd', top: 120, height: 40 },
      { text: 'charts graphs', top: 1400, height: 40 },
      { text: 'mathematical equations', top: 2900, height: 40 },
      { text: 'structured tables code scaled images', top: 3400, height: 40 },
    ];

    const mathIdx = showcase.indexOf('## Mathematical Equations');
    const target = extractEditorCursorTarget(showcase, mathIdx + 8);

    // Currently at top (0): should scroll straight to Mathematical Equations (~26% from top)
    const scrolled = computePreviewScrollTarget({
      blocks,
      target,
      currentScrollTop: 0,
      viewportHeight: 800,
      totalScrollHeight: 4200,
    });
    expect(scrolled.matchedIndex).toBe(2);
    expect(scrolled.alreadyVisible).toBe(false);
    expect(scrolled.scrollTop).toBe(Math.round(2900 - 800 * 0.26));

    // Already viewing Mathematical Equations: should stay rock-steady without jitter
    const steady = computePreviewScrollTarget({
      blocks,
      target,
      currentScrollTop: scrolled.scrollTop,
      viewportHeight: 800,
      totalScrollHeight: 4200,
    });
    expect(steady.alreadyVisible).toBe(true);
    expect(steady.scrollTop).toBe(scrolled.scrollTop);
  });
});
