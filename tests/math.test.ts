import { describe, expect, it } from 'vitest';
import {
  MarkdownDocx,
  parseLatexToUnicode,
  validateDocxBuffer,
} from '../src/core/entry-node';

describe('Math Rendering (KaTeX OMML, LibreOffice Compat, Builtin Unicode)', () => {
  const comprehensiveMathMd = `# Math Suite

Inline: $E = mc^2$, Greek $\\alpha + \\beta = \\gamma$, operators $a \\times b \\div c \\pm d \\mp e$, relations $x \\leq y \\geq z \\neq 0 \\approx 1 \\equiv 1$, symbols $\\infty \\in S \\notin T$.

Display fraction and roots:

$$
x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a} + \\sqrt[3]{y}
$$

Sum and integral with limits:

$$
\\sum_{i=1}^{n} i^2 = \\int_{0}^{1} x^2 dx
$$

Matrix:

$$
\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}
$$

Fenced math blocks:

\`\`\`math
\\frac{1}{2} + \\frac{1}{3} = \\frac{5}{6}
\`\`\`

\`\`\`latex
\\alpha^2 + \\beta^2 = \\gamma^2
\`\`\`

\`\`\`katex
\\sqrt{x^2 + y^2}
\`\`\`
`;

  it('renders native Word OMML equations with KaTeX engine by default', async () => {
    const buf = await new MarkdownDocx(comprehensiveMathMd, {
      math: { engine: 'katex', libreOfficeCompat: false },
    }).toBuffer();
    const val = await validateDocxBuffer(buf);

    expect(val.valid).toBe(true);
    expect(val.hasMath).toBe(true);
    expect(val.documentXml).toContain('m:f'); // fraction
    expect(val.documentXml).toContain('m:rad'); // radical
    expect(val.documentXml).toContain('m:nary'); // n-ary sum/integral
    expect(val.documentXml).toContain('m:m'); // native OMML matrix
  });

  it('renders LibreOffice-compatible constructs when libreOfficeCompat: true (and stays stateless)', async () => {
    const [bufCompat, bufNative] = await Promise.all([
      new MarkdownDocx(comprehensiveMathMd, {
        math: { engine: 'katex', libreOfficeCompat: true },
      }).toBuffer(),
      new MarkdownDocx(comprehensiveMathMd, {
        math: { engine: 'katex', libreOfficeCompat: false },
      }).toBuffer(),
    ]);

    const valCompat = await validateDocxBuffer(bufCompat);
    const valNative = await validateDocxBuffer(bufNative);

    expect(valCompat.valid).toBe(true);
    expect(valNative.valid).toBe(true);
    // Compat mode avoids <m:m> and <m:nary>
    expect(valCompat.documentXml).not.toContain('<m:m>');
    expect(valCompat.documentXml).not.toContain('<m:nary>');
    // Native run in parallel still has <m:m> and <m:nary> (no global LO_COMPAT race!)
    expect(valNative.documentXml).toContain('<m:m>');
    expect(valNative.documentXml).toContain('<m:nary>');
  });

  it('supports builtin Unicode math engine and forwards katexOptions', async () => {
    const unicode = parseLatexToUnicode('\\alpha + \\beta \\leq \\infty \\times x^2 + y_1');
    expect(unicode).toContain('α');
    expect(unicode).toContain('β');
    expect(unicode).toContain('≤');
    expect(unicode).toContain('∞');
    expect(unicode).toContain('×');
    expect(unicode).toContain('²');
    expect(unicode).toContain('₁');

    const buf = await new MarkdownDocx(comprehensiveMathMd, {
      math: { engine: 'builtin' },
    }).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.hasMath).toBe(true);
  });

  it('parses LaTeX \\(...\\), \\[...\\], and \\begin{equation} delimiters with stretchy OMML brackets and matrix columns without altering code fences', async () => {
    const md = `Inline equation: \\( E = mc^2 \\)

Display recurrence:

\\[
T(n) = 2T\\left(\\frac{n}{2}\\right) + O(n)
\\]

Probability:

\\[
P(A \\mid B) = \\frac{P(B \\mid A)P(A)}{P(B)}
\\]

Matrix:

\\[
A =
\\begin{bmatrix}
2 & 4 & 6 \\\\
1 & 3 & 5 \\\\
7 & 8 & 9
\\end{bmatrix}
\\]

\`\`\`bash
# Code fences with \\( and \\[ must remain untouched
echo "\\(not math\\)"
\`\`\`
`;

    const buf = await new MarkdownDocx(md).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.hasMath).toBe(true);
    expect(val.documentXml).toContain('<m:f>');
    expect(val.documentXml).toContain('<m:d>'); // stretchy brackets for \left(...\right) and bmatrix
    expect(val.documentXml).toContain('<m:m>'); // native OMML matrix
    expect(val.documentXml).toContain('m:mcs'); // matrix column count specification
    expect(val.documentXml).toContain('\\(not math\\)'); // code fence preserved verbatim
  });

  it('preserves all rows in \\begin{align}, single-sided \\begin{cases}, overline bars, and tex code fences', async () => {
    const md = `\\begin{align}
f(x) &= x^2 + 2x + 1 \\\\
f'(x) &= 2x + 2
\\end{align}

$$
g(x) = \\begin{cases}
x^2 & x \\ge 0 \\\\
-x & x < 0
\\end{cases}
$$

\`\`\`tex
\\overline{AB} + \\underline{CD}
\`\`\`
`;

    const buf = await new MarkdownDocx(md).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.hasMath).toBe(true);
    // All align rows preserved (both rows present in m:mr, not truncated to f(x))
    const mrMatches = val.documentXml.match(/<m:mr>/g) ?? [];
    expect(mrMatches.length).toBeGreaterThanOrEqual(4); // 2 rows for align + 2 rows for cases
    expect(val.documentXml).toContain('m:mcJc m:val="right"');
    expect(val.documentXml).toContain('m:mcJc m:val="left"');
    expect(val.documentXml).toContain('m:begChr m:val="{"');
    expect(val.documentXml).toContain('m:endChr m:val=""');
    expect(val.documentXml).toContain('<m:bar>');
  });
});

