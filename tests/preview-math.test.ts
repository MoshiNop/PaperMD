import { describe, expect, it } from 'vitest';
import { parseMarkdownToIr } from '../src/core/parser';
import { extractMathExpressionsFromIr } from '../src/utils/previewMath';

describe('Preview Math Expression Extraction', () => {
  it('extracts inline, display, nested, table, and footnote math in exact emission order', () => {
    const md = `# Heading with $x_0$

Inline $E = mc^2$ and **bold $e^{i\\pi} + 1 = 0$**[^1].

$$
\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}
$$

- Item with \\( a^2 + b^2 = c^2 \\)

| Col | Formula |
| --- | --- |
| Area | $\\pi r^2$ |

\\[
A = \\begin{pmatrix} \\cos\\theta & -\\sin\\theta \\\\ \\sin\\theta & \\cos\\theta \\end{pmatrix}
\\]

[^1]: Footnote math $\\alpha + \\beta$.
`;

    const ir = parseMarkdownToIr(md, { gfm: true });
    const all = extractMathExpressionsFromIr(ir, false);

    expect(all).toEqual([
      { latex: 'x_0', display: false },
      { latex: 'E = mc^2', display: false },
      { latex: 'e^{i\\pi} + 1 = 0', display: false },
      { latex: '\\int_{-\\infty}^{\\infty} e^{-x^2} dx = \\sqrt{\\pi}', display: true },
      { latex: 'a^2 + b^2 = c^2', display: false },
      { latex: '\\pi r^2', display: false },
      {
        latex:
          'A = \\begin{pmatrix} \\cos\\theta & -\\sin\\theta \\\\ \\sin\\theta & \\cos\\theta \\end{pmatrix}',
        display: true,
      },
      { latex: '\\alpha + \\beta', display: false },
    ]);

    const withoutFootnotes = extractMathExpressionsFromIr(ir, true);
    expect(withoutFootnotes).toHaveLength(7);
  });
});
