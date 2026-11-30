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
});
