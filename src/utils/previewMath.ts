import katex from 'katex';
import type { IrBlock, IrDocument, IrInline } from '../core/types';

export interface PreviewMathExpression {
  latex: string;
  display: boolean;
  inFootnote?: boolean;
}

export interface ScopedPreviewMathExpressions {
  all: PreviewMathExpression[];
  body: PreviewMathExpression[];
  footnotes: PreviewMathExpression[];
}

function collectFromInlines(inlines: IrInline[], out: PreviewMathExpression[]): void {
  for (const node of inlines) {
    switch (node.type) {
      case 'mathInline':
        out.push({ latex: node.value, display: false });
        break;
      case 'strong':
      case 'em':
      case 'del':
      case 'underline':
      case 'mark':
      case 'sub':
      case 'sup':
      case 'link':
        collectFromInlines(node.children, out);
        break;
      default:
        break;
    }
  }
}

function collectFromBlocks(blocks: IrBlock[], out: PreviewMathExpression[]): void {
  for (const block of blocks) {
    switch (block.type) {
      case 'mathBlock':
        out.push({ latex: block.value, display: true });
        break;
      case 'heading':
      case 'paragraph':
        collectFromInlines(block.children, out);
        break;
      case 'blockquote':
      case 'alert':
      case 'details':
        collectFromBlocks(block.children, out);
        break;
      case 'landscapeSection':
        collectFromBlocks(block.blocks, out);
        break;
      case 'list':
        for (const item of block.items) {
          collectFromBlocks(item.children, out);
        }
        break;
      case 'table':
        for (const cell of block.header) {
          collectFromInlines(cell.children, out);
        }
        for (const row of block.rows) {
          for (const cell of row) {
            collectFromInlines(cell.children, out);
          }
        }
        break;
      case 'definitionList':
        for (const item of block.items) {
          collectFromInlines(item.term, out);
          for (const def of item.definitions) {
            collectFromInlines(def, out);
          }
        }
        break;
      default:
        break;
    }
  }
}

/**
 * Extract all math expressions from the parsed IR in the exact order
 * emitted into word/document.xml (body blocks first, then footnotes).
 */
export function extractMathExpressionsFromIr(
  ir: IrDocument | null | undefined,
  ignoreFootnote = false,
): PreviewMathExpression[] {
  if (!ir) return [];
  const out: PreviewMathExpression[] = [];
  collectFromBlocks(ir.blocks, out);
  if (!ignoreFootnote && ir.footnotes.length > 0) {
    for (const fn of ir.footnotes) {
      collectFromBlocks(fn.blocks, out);
    }
  }
  return out;
}

/**
 * Extract body and footnote math expressions separately so live KaTeX preview
 * stays active in the document body even when footnote DOM nodes differ in count.
 */
export function extractScopedMathExpressionsFromIr(
  ir: IrDocument | null | undefined,
  ignoreFootnote = false,
): ScopedPreviewMathExpressions {
  if (!ir) {
    return { all: [], body: [], footnotes: [] };
  }
  const body: PreviewMathExpression[] = [];
  collectFromBlocks(ir.blocks, body);

  const footnotes: PreviewMathExpression[] = [];
  if (!ignoreFootnote && ir.footnotes.length > 0) {
    for (const fn of ir.footnotes) {
      collectFromBlocks(fn.blocks, footnotes);
    }
  }

  return {
    all: [...body, ...footnotes],
    body,
    footnotes,
  };
}

const MATHML_NS = 'http://www.w3.org/1998/Math/MathML';
const OP_RE = /^[=+\-−±×÷≤≥≠≈≡∼∝∣|→←⇒⇐↔⇔∈∉⊂⊆∪∩]$/;

/**
 * Repair invalid MathML structures emitted by docx-preview's OMML renderer
 * (e.g., <mn> or <mo> wrapping multiple child elements inside <msup>/<msub>/<munderover>,
 * which causes browsers to stack multi-token exponents like e^{i\pi} or e^{-x^2} vertically).
 */
export function sanitizeFallbackMathMl(math: Element): void {
  // Replace multi-child <mn>/<mo> containers (emitted by docx-preview for m:sup/m:sub/m:deg) with <mrow>
  const badContainers = Array.from(math.querySelectorAll('mn, mo'));
  for (const el of badContainers) {
    if (el.children.length > 0) {
      const mrow = document.createElementNS(MATHML_NS, 'mrow');
      while (el.firstChild) {
        mrow.appendChild(el.firstChild);
      }
      el.replaceWith(mrow);
    }
  }

  // Promote standalone display-paragraph equations to MathML display="block"
  const p = math.closest('p');
  if (p) {
    const pText = (p.textContent ?? '').trim();
    const mText = (math.textContent ?? '').trim();
    if (mText.length > 0 && pText === mText) {
      math.setAttribute('display', 'block');
    }
  }

  // Balanced spacing around binary/relational operators emitted as <ms>
  math.querySelectorAll('ms').forEach((ms) => {
    const txt = (ms.textContent ?? '').trim();
    if (OP_RE.test(txt)) {
      ms.classList.add('papermd-math-op');
    }
  });
}

/**
 * Upgrade rendered <math> nodes inside the live DOCX preview pane.
 *
 * The exported .docx always embeds native Word OMML (<m:oMath>) which renders
 * natively in Microsoft Word and LibreOffice. In the browser preview, docx-preview's
 * OMML->MathML converter drops multi-token script grouping and matrix baselines,
 * so for standard KaTeX mode we swap preview <math> nodes in-place with crisp KaTeX HTML
 * while keeping the fallback MathML sanitizer for LibreOffice Compat / Builtin modes.
 */
function isFootnoteMathNode(mathEl: Element): boolean {
  return Boolean(
    mathEl.closest(
      '[class*="footnote"], [class*="endnote"], [id*="footnote"], [id*="endnote"], [data-footnote]',
    ),
  );
}

function renderKatexOnNodes(
  nodes: Element[],
  exprs: PreviewMathExpression[],
  katexOptions?: Record<string, unknown>,
): void {
  nodes.forEach((mathEl, idx) => {
    const expr = exprs[idx];
    if (!expr) {
      sanitizeFallbackMathMl(mathEl);
      return;
    }
    try {
      const html = katex.renderToString(expr.latex.trim(), {
        displayMode: expr.display,
        throwOnError: false,
        output: 'html',
        ...(katexOptions ?? {}),
      });
      const wrapper = document.createElement('span');
      wrapper.className = expr.display
        ? 'papermd-katex-preview papermd-katex-block'
        : 'papermd-katex-preview papermd-katex-inline';
      wrapper.setAttribute('data-math-preview', 'katex');
      wrapper.innerHTML = html;
      mathEl.replaceWith(wrapper);
    } catch {
      sanitizeFallbackMathMl(mathEl);
    }
  });
}

export function enhancePreviewMath(
  root: HTMLElement,
  expressions: PreviewMathExpression[],
  opts: {
    engine?: 'katex' | 'builtin';
    libreOfficeCompat?: boolean;
    katexOptions?: Record<string, unknown>;
    bodyExpressions?: PreviewMathExpression[];
    footnoteExpressions?: PreviewMathExpression[];
  } = {},
): void {
  const mathNodes = Array.from(root.querySelectorAll('math'));
  if (mathNodes.length === 0) return;

  const canUseKatex =
    opts.engine !== 'builtin' && !opts.libreOfficeCompat && expressions.length > 0;

  // Fast path: 1-to-1 match across the entire rendered document
  if (canUseKatex && mathNodes.length === expressions.length) {
    renderKatexOnNodes(mathNodes, expressions, opts.katexOptions);
    return;
  }

  // Scoped fallback: separate body <math> nodes from footnote/endnote <math> nodes
  // so footnote duplication or unreferenced footnotes never disable body KaTeX rendering.
  if (canUseKatex) {
    const hasTaggedFootnotes = expressions.some((e) => e.inFootnote !== undefined);
    const bodyExprs =
      opts.bodyExpressions ??
      (hasTaggedFootnotes ? expressions.filter((e) => !e.inFootnote) : []);
    const footnoteExprs =
      opts.footnoteExpressions ??
      (hasTaggedFootnotes ? expressions.filter((e) => e.inFootnote) : []);

    const bodyNodes: Element[] = [];
    const footnoteNodes: Element[] = [];
    for (const node of mathNodes) {
      if (isFootnoteMathNode(node)) {
        footnoteNodes.push(node);
      } else {
        bodyNodes.push(node);
      }
    }

    if (bodyExprs.length > 0 && bodyNodes.length === bodyExprs.length) {
      renderKatexOnNodes(bodyNodes, bodyExprs, opts.katexOptions);
      if (footnoteExprs.length > 0 && footnoteNodes.length === footnoteExprs.length) {
        renderKatexOnNodes(footnoteNodes, footnoteExprs, opts.katexOptions);
      } else {
        for (const fnNode of footnoteNodes) {
          sanitizeFallbackMathMl(fnNode);
        }
      }
      return;
    }
  }

  for (const mathEl of mathNodes) {
    sanitizeFallbackMathMl(mathEl);
  }
}
