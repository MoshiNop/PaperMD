export interface EditorCursorTarget {
  /** Normalized plain text of the active line (empty if on blank/code/syntax-only line) */
  lineText: string;
  /** Normalized plain text of the nearest non-empty prose line above cursor */
  nearbyProseText: string;
  /** Normalized plain text of the nearest preceding heading */
  nearestHeading: string;
  /** Normalized plain text of the next heading after cursor (for section interpolation) */
  nextHeading: string;
  /** True when the cursor is on a heading line */
  isHeading: boolean;
  /** True when the cursor is inside YAML frontmatter at the top of the document */
  isInFrontmatter: boolean;
  /** 0..1 progress between nearestHeading and nextHeading */
  sectionProgress: number;
  /** 0..1 overall body line progress */
  documentProgress: number;
}

export interface PreviewBlockDescriptor {
  text: string;
  top: number;
  height: number;
}

export interface ScrollTargetComputation {
  /** Target scrollTop inside the preview stage */
  scrollTop: number;
  /** Matched block index if a DOM block was matched, or -1 if proportional */
  matchedIndex: number;
  /** True when the target is already comfortably visible and scrolling can be skipped */
  alreadyVisible: boolean;
}

/**
 * Normalize text from either Markdown source or rendered docx-preview DOM
 * so punctuation, smart quotes, ligatures, and whitespace compare cleanly.
 */
export function normalizeMatchText(input: string): string {
  return input
    .normalize('NFKC')
    .replace(/[\u2018\u2019\u201A\u201B]/g, "'")
    .replace(/[\u201C\u201D\u201E\u201F]/g, '"')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/[^\p{L}\p{M}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/**
 * Strip common Markdown syntax from a single line to produce the plain text
 * that appears in the rendered Word document.
 */
export function stripMarkdownLineSyntax(rawLine: string): string {
  let s = rawLine.trim();
  if (!s) return '';

  // Ignore HTML comments, horizontal rules, fence delimiters, pure math delimiters, table separator rows
  if (/^<!--.*-->$/.test(s)) return '';
  if (/^([-*_])\1{2,}$/.test(s)) return '';
  if (/^```|^~~~/.test(s)) return '';
  if (/^\$\$$/.test(s)) return '';
  if (/^\|?[\s:-]+(?:\|[\s:-]+)+\|?$/.test(s)) return '';
  // GitHub alert markers like > [!NOTE]
  if (/^>\s*\[![A-Z]+\]\s*$/i.test(s)) return '';

  // Leading blockquote, heading, list, task list, definition list markers
  s = s.replace(/^(?:>\s*)+/, '');
  s = s.replace(/^#{1,6}\s+/, '');
  // Trailing explicit heading custom IDs {#custom-id}
  s = s.replace(/\s*\{#[A-Za-z0-9_.:-]+\}\s*$/, '');
  s = s.replace(/^[-*+]\s+\[[ xX]\]\s+/, '');
  s = s.replace(/^[-*+]\s+/, '');
  s = s.replace(/^\d+[.)]\s+/, '');
  s = s.replace(/^:\s+/, '');

  // Footnote definition prefix [^1]:
  s = s.replace(/^\[\^[^\]]+\]:\s*/, '');
  // Inline footnote refs [^1]
  s = s.replace(/\[\^[^\]]+\]/g, '');

  // Images ![alt](url "title") -> alt text (appears as figure caption!)
  s = s.replace(/!\[([^\]]*)\]\([^)]*\)/g, '$1');
  // Links [label](url "title") -> label
  s = s.replace(/\[([^\]]+)\]\([^)]*\)/g, '$1');
  // Inline code `foo` -> foo
  s = s.replace(/`([^`]+)`/g, '$1');
  // Inline math $...$ or \(...\) -> strip delimiters (math renders via KaTeX/OMML)
  s = s.replace(/\$[^$]+\$/g, ' ');
  s = s.replace(/\\\([^)]+\\\)/g, ' ');
  // Emoji shortcodes :sparkles:
  s = s.replace(/:[a-z0-9_+-]+:/gi, ' ');
  // HTML tags
  s = s.replace(/<[^>]+>/g, ' ');
  // Table pipes
  s = s.replace(/\|/g, ' ');
  // Emphasis / strikethrough / highlight markers
  s = s.replace(/(\*\*|__|~~|==|\*|_)/g, '');

  return normalizeMatchText(s);
}

/**
 * Inspect Markdown text and caret offset (`selectionStart`) to extract a rich
 * search target for syncing the live DOCX preview pane.
 */
export function extractEditorCursorTarget(
  markdown: string,
  cursorOffset: number,
): EditorCursorTarget {
  const safeOffset = Math.max(0, Math.min(cursorOffset, markdown.length));
  const lines = markdown.split('\n');

  // Determine 0-based line index for cursorOffset
  let cursorLine = 0;
  let acc = 0;
  for (let i = 0; i < lines.length; i++) {
    const lineEnd = acc + lines[i].length;
    if (safeOffset <= lineEnd) {
      cursorLine = i;
      break;
    }
    acc = lineEnd + 1;
    cursorLine = i;
  }

  // Detect YAML frontmatter range (lines 0..fmEnd inclusive)
  let fmEnd = -1;
  if (lines[0]?.trim() === '---') {
    for (let i = 1; i < lines.length; i++) {
      if (lines[i].trim() === '---' || lines[i].trim() === '...') {
        fmEnd = i;
        break;
      }
    }
  }

  if (fmEnd >= 0 && cursorLine <= fmEnd) {
    return {
      lineText: '',
      nearbyProseText: '',
      nearestHeading: '',
      nextHeading: '',
      isHeading: false,
      isInFrontmatter: true,
      sectionProgress: 0,
      documentProgress: 0,
    };
  }

  const bodyStart = fmEnd >= 0 ? fmEnd + 1 : 0;
  const bodyLength = Math.max(1, lines.length - bodyStart - 1);
  const documentProgress = Math.max(0, Math.min(1, (cursorLine - bodyStart) / bodyLength));

  // Track fenced code/diagram/math blocks so we don't try to match raw Mermaid/DOT syntax against prose
  const inFencedBlock: boolean[] = new Array(lines.length).fill(false);
  const headings: Array<{ line: number; text: string }> = [];
  let fenceChar: string | null = null;
  let inMathBlock = false;

  for (let i = bodyStart; i < lines.length; i++) {
    const trimmed = lines[i].trim();
    const fenceMatch = trimmed.match(/^(`{3,}|~{3,})/);
    if (fenceMatch) {
      if (!fenceChar) {
        fenceChar = fenceMatch[1][0];
        inFencedBlock[i] = true;
      } else if (trimmed.startsWith(fenceChar.repeat(3))) {
        inFencedBlock[i] = true;
        fenceChar = null;
      } else {
        inFencedBlock[i] = true;
      }
      continue;
    }
    if (fenceChar) {
      inFencedBlock[i] = true;
      continue;
    }
    if (trimmed === '$$') {
      inMathBlock = !inMathBlock;
      inFencedBlock[i] = true;
      continue;
    }
    if (inMathBlock) {
      inFencedBlock[i] = true;
      continue;
    }

    if (/^#{1,6}\s+/.test(trimmed)) {
      const cleaned = stripMarkdownLineSyntax(trimmed);
      if (cleaned) {
        headings.push({ line: i, text: cleaned });
      }
    }
  }

  const isHeading =
    !inFencedBlock[cursorLine] && /^#{1,6}\s+/.test(lines[cursorLine]?.trim() ?? '');

  // Extract active line text (only if outside fenced diagram/code/math block)
  let lineText = '';
  if (!inFencedBlock[cursorLine]) {
    lineText = stripMarkdownLineSyntax(lines[cursorLine] ?? '');
  }

  // Find nearest preceding prose line outside fenced blocks (within 12 lines above)
  let nearbyProseText = '';
  for (let i = cursorLine - 1; i >= Math.max(bodyStart, cursorLine - 14); i--) {
    if (inFencedBlock[i]) continue;
    const candidate = stripMarkdownLineSyntax(lines[i] ?? '');
    if (candidate.length >= 4) {
      nearbyProseText = candidate;
      break;
    }
  }

  // Find nearest preceding heading and next heading
  let prevHeadingObj: { line: number; text: string } | null = null;
  let nextHeadingObj: { line: number; text: string } | null = null;
  for (const h of headings) {
    if (h.line <= cursorLine) {
      prevHeadingObj = h;
    } else if (!nextHeadingObj) {
      nextHeadingObj = h;
      break;
    }
  }

  const sectionStart = prevHeadingObj ? prevHeadingObj.line : bodyStart;
  const sectionEnd = nextHeadingObj ? nextHeadingObj.line : Math.max(sectionStart + 1, lines.length - 1);
  const sectionSpan = Math.max(1, sectionEnd - sectionStart);
  const sectionProgress = Math.max(0, Math.min(1, (cursorLine - sectionStart) / sectionSpan));

  return {
    lineText,
    nearbyProseText,
    nearestHeading: prevHeadingObj?.text ?? '',
    nextHeading: nextHeadingObj?.text ?? '',
    isHeading,
    isInFrontmatter: false,
    sectionProgress,
    documentProgress,
  };
}

function tokenOverlapScore(query: string, blockText: string): number {
  if (!query || !blockText) return 0;
  if (blockText === query) return 1;
  if (blockText.includes(query)) {
    // Prefer tighter matches (e.g. exact heading over giant paragraph containing that word)
    const lengthRatio = query.length / Math.max(query.length, blockText.length);
    return 0.78 + 0.2 * lengthRatio;
  }
  if (query.length >= 16 && query.includes(blockText) && blockText.length >= 8) {
    return 0.72 + 0.15 * (blockText.length / query.length);
  }

  const qTokens = query.split(' ').filter((t) => t.length >= 2);
  if (qTokens.length < 2) return 0;
  const bSet = new Set(blockText.split(' ').filter((t) => t.length >= 2));
  let hits = 0;
  for (const t of qTokens) {
    if (bSet.has(t)) hits++;
  }
  const ratio = hits / qTokens.length;
  return ratio >= 0.72 ? ratio * 0.75 : 0;
}

/**
 * Find the best matching block index for a normalized query string, using
 * documentProgress as a gentle tie-breaker when identical text appears multiple times.
 */
export function findBestBlockIndex(
  blocks: ReadonlyArray<PreviewBlockDescriptor>,
  query: string,
  documentProgress: number,
  totalHeight: number,
): number {
  if (!query || query.length < 3 || blocks.length === 0) return -1;

  const safeTotal = Math.max(1, totalHeight);
  let bestIdx = -1;
  let bestScore = 0;

  for (let i = 0; i < blocks.length; i++) {
    const matchScore = tokenOverlapScore(query, blocks[i].text);
    if (matchScore <= 0) continue;

    const blockRatio = blocks[i].top / safeTotal;
    const distancePenalty = Math.abs(blockRatio - documentProgress) * 0.18;
    const combined = matchScore - distancePenalty;

    if (combined > bestScore) {
      bestScore = combined;
      bestIdx = i;
    }
  }

  return bestScore >= 0.55 ? bestIdx : -1;
}

/**
 * Compute the ideal target `scrollTop` inside the DOCX preview stage so the
 * section or paragraph being edited stays comfortably in view.
 */
export function computePreviewScrollTarget(params: {
  blocks: ReadonlyArray<PreviewBlockDescriptor>;
  target: EditorCursorTarget;
  currentScrollTop: number;
  viewportHeight: number;
  totalScrollHeight: number;
}): ScrollTargetComputation {
  const { blocks, target, currentScrollTop, viewportHeight, totalScrollHeight } = params;
  const maxScrollTop = Math.max(0, totalScrollHeight - viewportHeight);

  if (maxScrollTop <= 0 || target.isInFrontmatter) {
    return {
      scrollTop: 0,
      matchedIndex: -1,
      alreadyVisible: currentScrollTop <= 24,
    };
  }

  let targetY: number | null = null;
  let matchedIndex = -1;

  // Pass 1: Direct match against the exact line being edited
  if (target.lineText.length >= 4) {
    const idx = findBestBlockIndex(
      blocks,
      target.lineText,
      target.documentProgress,
      totalScrollHeight,
    );
    if (idx >= 0) {
      matchedIndex = idx;
      targetY = blocks[idx].top;
    }
  }

  // Pass 2: Match enclosing heading + interpolate inside section (ideal for diagrams, math, images, blank lines)
  if (targetY === null && target.nearestHeading) {
    const headingIdx = findBestBlockIndex(
      blocks,
      target.nearestHeading,
      target.documentProgress,
      totalScrollHeight,
    );
    if (headingIdx >= 0) {
      matchedIndex = headingIdx;
      const headingTop = blocks[headingIdx].top;

      // Also check if nearbyProseText matches a block AFTER the heading for tighter precision
      let proseIdx = -1;
      if (target.nearbyProseText && target.nearbyProseText !== target.nearestHeading) {
        const subBlocks = blocks.slice(headingIdx);
        const relIdx = findBestBlockIndex(
          subBlocks,
          target.nearbyProseText,
          target.documentProgress,
          totalScrollHeight,
        );
        if (relIdx >= 0) proseIdx = headingIdx + relIdx;
      }

      if (proseIdx > headingIdx) {
        matchedIndex = proseIdx;
        targetY = blocks[proseIdx].top;
      } else if (target.isHeading) {
        targetY = headingTop;
      } else {
        let nextHeadingTop = totalScrollHeight;
        if (target.nextHeading) {
          const nextSub = blocks.slice(headingIdx + 1);
          const relNext = findBestBlockIndex(
            nextSub,
            target.nextHeading,
            Math.min(1, target.documentProgress + 0.15),
            totalScrollHeight,
          );
          if (relNext >= 0) {
            nextHeadingTop = blocks[headingIdx + 1 + relNext].top;
          }
        }
        const span = Math.max(0, nextHeadingTop - headingTop);
        targetY = headingTop + span * Math.min(0.85, target.sectionProgress);
      }
    }
  }

  // Pass 3: Match nearest prose line above cursor
  if (targetY === null && target.nearbyProseText.length >= 4) {
    const idx = findBestBlockIndex(
      blocks,
      target.nearbyProseText,
      target.documentProgress,
      totalScrollHeight,
    );
    if (idx >= 0) {
      matchedIndex = idx;
      targetY = blocks[idx].top;
    }
  }

  // Pass 4: Smooth proportional fallback
  if (targetY === null) {
    targetY = target.documentProgress * totalScrollHeight;
  }

  // Comfort band check: if the edited line/section is already comfortably visible,
  // don't jitter scrollTop on every keystroke.
  const comfortTop = currentScrollTop + viewportHeight * 0.12;
  const comfortBottom = currentScrollTop + viewportHeight * 0.78;
  const alreadyVisible = targetY >= comfortTop && targetY <= comfortBottom;

  // Place target ~26% from top of viewport so there's context above and room below
  const desiredScrollTop = Math.max(
    0,
    Math.min(maxScrollTop, Math.round(targetY - viewportHeight * 0.26)),
  );

  return {
    scrollTop: alreadyVisible ? currentScrollTop : desiredScrollTop,
    matchedIndex,
    alreadyVisible,
  };
}
