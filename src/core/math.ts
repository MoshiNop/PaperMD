import {
  Math as DocxMath,
  type MathComponent,
  MathFraction,
  MathIntegral,
  MathRadical,
  MathRun,
  MathSubScript,
  MathSubSuperScript,
  MathSum,
  MathSuperScript,
  XmlAttributeComponent,
  XmlComponent,
} from 'docx';
import { XMLParser } from 'fast-xml-parser';
import katex from 'katex';
import type { MathOptions, PaperMdWarning } from './types';

// ============================================================
// Native OOXML OMML Matrix (m:m) & Stretchy Delimiter (m:d)
// ============================================================

class MathValAttr extends XmlAttributeComponent<{ val: string | number }> {
  protected readonly xmlKeys = { val: 'm:val' };
}

class MathValElement extends XmlComponent {
  constructor(tag: string, val: string | number) {
    super(tag);
    this.root.push(new MathValAttr({ val }));
  }
}

class MathMatrixColProps extends XmlComponent {
  constructor(colCount: number, jc: 'left' | 'center' | 'right' = 'center') {
    super('m:mcPr');
    this.root.push(new MathValElement('m:count', colCount));
    this.root.push(new MathValElement('m:mcJc', jc));
  }
}

class MathMatrixCol extends XmlComponent {
  constructor(colCount: number, jc: 'left' | 'center' | 'right' = 'center') {
    super('m:mc');
    this.root.push(new MathMatrixColProps(colCount, jc));
  }
}

class MathMatrixCols extends XmlComponent {
  constructor(colAligns: Array<'left' | 'center' | 'right'>) {
    super('m:mcs');
    for (const align of colAligns) {
      this.root.push(new MathMatrixCol(1, align));
    }
  }
}

class MathMatrixProps extends XmlComponent {
  constructor(colAligns: Array<'left' | 'center' | 'right'>) {
    super('m:mPr');
    this.root.push(new MathMatrixCols(colAligns));
  }
}

class MathMatrixElement extends XmlComponent {
  constructor(children: MathComponent[]) {
    super('m:e');
    for (const child of children) {
      this.root.push(child as unknown as XmlComponent);
    }
  }
}

class MathMatrixRow extends XmlComponent {
  constructor(cells: MathComponent[][]) {
    super('m:mr');
    for (const cell of cells) {
      this.root.push(new MathMatrixElement(cell));
    }
  }
}

class MathMatrix extends XmlComponent {
  constructor(rows: MathComponent[][][], colAligns?: Array<'left' | 'center' | 'right'>) {
    super('m:m');
    const colCount = Math.max(1, ...rows.map((r) => r.length));
    const normalizedAligns: Array<'left' | 'center' | 'right'> = Array.from(
      { length: colCount },
      (_, i) => colAligns?.[i] ?? 'center',
    );
    this.root.push(new MathMatrixProps(normalizedAligns));
    for (const row of rows) {
      const padded =
        row.length < colCount
          ? [...row, ...Array.from({ length: colCount - row.length }, () => [new MathRun(' ')])]
          : row;
      this.root.push(new MathMatrixRow(padded));
    }
  }
}

class MathDelimiterProps extends XmlComponent {
  constructor(begChr: string, endChr: string) {
    super('m:dPr');
    this.root.push(new MathValElement('m:begChr', begChr));
    this.root.push(new MathValElement('m:endChr', endChr));
  }
}

class MathDelimiter extends XmlComponent {
  constructor(begChr: string, endChr: string, children: MathComponent[]) {
    super('m:d');
    this.root.push(new MathDelimiterProps(begChr, endChr));
    this.root.push(new MathMatrixElement(children.length ? children : [new MathRun(' ')]));
  }
}

class MathBarProps extends XmlComponent {
  constructor(pos: 'top' | 'bot') {
    super('m:barPr');
    this.root.push(new MathValElement('m:pos', pos));
  }
}

class MathBar extends XmlComponent {
  constructor(pos: 'top' | 'bot', children: MathComponent[]) {
    super('m:bar');
    this.root.push(new MathBarProps(pos));
    this.root.push(new MathMatrixElement(children.length ? children : [new MathRun(' ')]));
  }
}

interface MathMlNode {
  [key: string]: unknown;
  ':@'?: Record<string, string>;
  text?: string | number;
}

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '',
  textNodeName: 'text',
  preserveOrder: true,
  trimValues: false,
});

const OPEN_TO_CLOSE_DELIM: Record<string, Set<string>> = {
  '(': new Set([')', ']', '}']),
  '[': new Set([']', ')', '}']),
  '{': new Set(['}', ']', ')', '']),
  '|': new Set(['|', '']),
  '∣': new Set(['∣', '|', '']),
  '∥': new Set(['∥', '']),
  '‖': new Set(['‖', '']),
  '⟨': new Set(['⟩', '']),
  '⌈': new Set(['⌉', '']),
  '⌊': new Set(['⌋', '']),
};

function tagName(node: MathMlNode | undefined): string {
  if (!node || typeof node !== 'object') return '';
  for (const k of Object.keys(node)) {
    if (k !== ':@' && k !== 'text') return k;
  }
  return '';
}

function childrenOf(node: MathMlNode | undefined): MathMlNode[] {
  const tag = tagName(node);
  if (!tag || !node) return [];
  const val = node[tag];
  return Array.isArray(val) ? (val as MathMlNode[]) : [];
}

function findFirst(nodes: MathMlNode[], name: string): MathMlNode | undefined {
  for (const n of nodes) {
    if (tagName(n) === name) return n;
    const found = findFirst(childrenOf(n), name);
    if (found) return found;
  }
  return undefined;
}

function hasTallMathStructure(nodes: MathMlNode[]): boolean {
  for (const n of nodes) {
    const t = tagName(n);
    if (
      t === 'mfrac' ||
      t === 'mtable' ||
      t === 'msqrt' ||
      t === 'mroot' ||
      t === 'munderover' ||
      t === 'msubsup'
    ) {
      return true;
    }
    if (hasTallMathStructure(childrenOf(n))) return true;
  }
  return false;
}

function directText(nodes: MathMlNode[]): string {
  let s = '';
  for (const n of nodes) {
    if (typeof n.text === 'string' || typeof n.text === 'number') {
      s += String(n.text);
    } else {
      s += directText(childrenOf(n));
    }
  }
  return s;
}

function textFrom(nodes: MathMlNode[]): MathComponent[] {
  const txt = directText(nodes);
  return txt ? [new MathRun(txt)] : [];
}

function naryAsSubSup(
  opChar: string,
  lower: MathComponent[],
  upper: MathComponent[],
  body: MathComponent[],
): MathComponent[] {
  const out: MathComponent[] = [];
  const opRun = [new MathRun(opChar)];
  if (lower.length && upper.length) {
    out.push(
      new MathSubSuperScript({
        children: opRun,
        subScript: lower,
        superScript: upper,
      }),
    );
  } else if (lower.length) {
    out.push(new MathSubScript({ children: opRun, subScript: lower }));
  } else if (upper.length) {
    out.push(new MathSuperScript({ children: opRun, superScript: upper }));
  } else {
    out.push(new MathRun(opChar));
  }
  if (body.length) out.push(...body);
  return out;
}

function isStretchyOrMatrixDelim(node: MathMlNode | undefined): { char: string; stretchy: boolean } | null {
  if (!node || tagName(node) !== 'mo') return null;
  const txt = directText(childrenOf(node)).trim();
  const attrs = node[':@'] || {};
  const stretchy = attrs.stretchy === 'true' || attrs.fence === 'true';
  return { char: txt, stretchy };
}

function walkChildren(nodes: MathMlNode[], loCompat: boolean): MathComponent[] {
  // Detect KaTeX delimited mrow: <mo stretchy="true">(</mo> ... <mo stretchy="true">)</mo>
  // or <mo>[</mo><mtable>...</mtable><mo>]</mo>
  if (nodes.length >= 2) {
    const firstMo = isStretchyOrMatrixDelim(nodes[0]);
    const lastMo = isStretchyOrMatrixDelim(nodes[nodes.length - 1]);
    if (firstMo && lastMo && firstMo.char in OPEN_TO_CLOSE_DELIM) {
      const allowedClose = OPEN_TO_CLOSE_DELIM[firstMo.char];
      if (allowedClose.has(lastMo.char)) {
        const innerNodes = nodes.slice(1, -1);
        const containsTable = innerNodes.some((n) => tagName(n) === 'mtable' || !!findFirst(childrenOf(n), 'mtable'));
        if (firstMo.stretchy || lastMo.stretchy || containsTable || hasTallMathStructure(innerNodes)) {
          // In LibreOffice compat mode, bracketed tables emit their own [ ... ] inline
          if (loCompat && containsTable) {
            return walkChildren(innerNodes, loCompat);
          }
          const inner = walkChildren(innerNodes, loCompat);
          return [
            new MathDelimiter(firstMo.char, lastMo.char, inner) as unknown as MathComponent,
          ];
        }
      }
    } else if (firstMo && firstMo.char in OPEN_TO_CLOSE_DELIM && firstMo.stretchy) {
      // Single-sided opening fence such as \begin{cases} ... \end{cases}
      const restNodes = nodes.slice(1);
      const containsTable = restNodes.some((n) => tagName(n) === 'mtable' || !!findFirst(childrenOf(n), 'mtable'));
      if (containsTable) {
        if (loCompat) {
          return [new MathRun(firstMo.char), ...walkChildren(restNodes, loCompat)];
        }
        const inner = walkChildren(restNodes, loCompat);
        return [new MathDelimiter(firstMo.char, '', inner) as unknown as MathComponent];
      }
    }
  }

  let out: MathComponent[] = [];

  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    const tag = tagName(n);

    // Handle n-ary operators (∑, ∫, ∏) with limits in munderover/munder/mover
    if (tag === 'munderover' || tag === 'munder' || tag === 'mover') {
      const kids = childrenOf(n);
      const moNode = findFirst(kids, 'mo');
      const opText = moNode ? directText(childrenOf(moNode)) : '';
      const lower = tag !== 'mover' && kids[1] ? walkNode(kids[1], loCompat) : [];
      const upper =
        tag === 'mover'
          ? kids[1]
            ? walkNode(kids[1], loCompat)
            : []
          : tag === 'munderover' && kids[2]
            ? walkNode(kids[2], loCompat)
            : [];

      if (opText.includes('∑') || opText.includes('∫') || opText.includes('∏')) {
        const body = walkChildren(nodes.slice(i + 1), loCompat);
        const safeBody = body.length ? body : [new MathRun(' ')];
        if (opText.includes('∑')) {
          out.push(
            ...(loCompat
              ? naryAsSubSup('∑', lower, upper, body)
              : [
                  new MathSum({
                    children: safeBody,
                    subScript: lower.length ? lower : undefined,
                    superScript: upper.length ? upper : undefined,
                  }),
                ]),
          );
          break;
        }
        if (opText.includes('∫')) {
          out.push(
            ...(loCompat
              ? naryAsSubSup('∫', lower, upper, body)
              : [
                  new MathIntegral({
                    children: safeBody,
                    subScript: lower.length ? lower : undefined,
                    superScript: upper.length ? upper : undefined,
                  }),
                ]),
          );
          break;
        }
        // Product or other n-ary operator
        out.push(...naryAsSubSup(opText.trim() || '∏', lower, upper, body));
        break;
      }
    }

    // KaTeX frequently emits msubsup around ∑ / ∫
    if (tag === 'msubsup') {
      const ks = childrenOf(n);
      const base = ks[0];
      if (tagName(base) === 'mo') {
        const op = directText(childrenOf(base));
        if (op.includes('∑') || op.includes('∫') || op.includes('∏')) {
          const lower = ks[1] ? walkNode(ks[1], loCompat) : [];
          const upper = ks[2] ? walkNode(ks[2], loCompat) : [];
          const body = walkChildren(nodes.slice(i + 1), loCompat);
          const safeBody = body.length ? body : [new MathRun(' ')];
          if (op.includes('∑')) {
            out.push(
              ...(loCompat
                ? naryAsSubSup('∑', lower, upper, body)
                : [
                    new MathSum({
                      children: safeBody,
                      subScript: lower.length ? lower : undefined,
                      superScript: upper.length ? upper : undefined,
                    }),
                  ]),
            );
            break;
          }
          if (op.includes('∫')) {
            out.push(
              ...(loCompat
                ? naryAsSubSup('∫', lower, upper, body)
                : [
                    new MathIntegral({
                      children: safeBody,
                      subScript: lower.length ? lower : undefined,
                      superScript: upper.length ? upper : undefined,
                    }),
                  ]),
            );
            break;
          }
          out.push(...naryAsSubSup(op.trim() || '∏', lower, upper, body));
          break;
        }
      }
    }

    out = out.concat(walkNode(n, loCompat));
  }

  return out;
}

function walkNode(node: MathMlNode | undefined, loCompat: boolean): MathComponent[] {
  if (!node) return [];
  const tag = tagName(node);
  if (!tag) {
    const t = node.text != null ? String(node.text) : '';
    return t ? [new MathRun(t)] : [];
  }

  const kids = childrenOf(node);

  switch (tag) {
    case 'mrow':
    case 'mstyle':
    case 'mpadded':
    case 'mphantom':
    case 'semantics':
      return walkChildren(kids, loCompat);

    case 'annotation':
    case 'annotation-xml':
      return [];

    case 'mi':
    case 'mn':
    case 'mo':
    case 'mtext':
    case 'ms':
      return textFrom(kids);

    case 'mspace':
      return [new MathRun(' ')];

    case 'msup': {
      const base = walkNode(kids[0], loCompat);
      const sup = walkNode(kids[1], loCompat);
      return [
        new MathSuperScript({
          children: base.length ? base : [new MathRun('')],
          superScript: sup.length ? sup : [new MathRun('')],
        }),
      ];
    }

    case 'msub': {
      const base = walkNode(kids[0], loCompat);
      const sub = walkNode(kids[1], loCompat);
      return [
        new MathSubScript({
          children: base.length ? base : [new MathRun('')],
          subScript: sub.length ? sub : [new MathRun('')],
        }),
      ];
    }

    case 'msubsup': {
      const base = walkNode(kids[0], loCompat);
      const sub = walkNode(kids[1], loCompat);
      const sup = walkNode(kids[2], loCompat);
      return [
        new MathSubSuperScript({
          children: base.length ? base : [new MathRun('')],
          subScript: sub.length ? sub : [new MathRun('')],
          superScript: sup.length ? sup : [new MathRun('')],
        }),
      ];
    }

    case 'mfrac': {
      const num = walkNode(kids[0], loCompat);
      const den = walkNode(kids[1], loCompat);
      return [
        new MathFraction({
          numerator: num.length ? num : [new MathRun('')],
          denominator: den.length ? den : [new MathRun('')],
        }),
      ];
    }

    case 'msqrt': {
      const body = walkChildren(kids, loCompat);
      return [new MathRadical({ children: body.length ? body : [new MathRun('')] })];
    }

    case 'mroot': {
      const body = walkNode(kids[0], loCompat);
      const degree = walkNode(kids[1], loCompat);
      return [
        new MathRadical({
          children: body.length ? body : [new MathRun('')],
          degree: degree.length ? degree : undefined,
        }),
      ];
    }

    case 'mover': {
      const base = walkNode(kids[0], loCompat);
      const overText = kids[1] ? directText(childrenOf(kids[1])).trim() : '';
      if (overText === '¯' || overText === '‾' || overText === 'ˉ' || overText === '―' || overText === '─') {
        return [new MathBar('top', base) as unknown as MathComponent];
      }
      const over = walkNode(kids[1], loCompat);
      return [
        new MathSuperScript({
          children: base.length ? base : [new MathRun('')],
          superScript: over.length ? over : [new MathRun('')],
        }),
      ];
    }

    case 'munder': {
      const base = walkNode(kids[0], loCompat);
      const underText = kids[1] ? directText(childrenOf(kids[1])).trim() : '';
      if (underText === '_' || underText === '―' || underText === '─' || underText === '‾') {
        return [new MathBar('bot', base) as unknown as MathComponent];
      }
      const under = walkNode(kids[1], loCompat);
      return [
        new MathSubScript({
          children: base.length ? base : [new MathRun('')],
          subScript: under.length ? under : [new MathRun('')],
        }),
      ];
    }

    case 'munderover': {
      const base = walkNode(kids[0], loCompat);
      const under = walkNode(kids[1], loCompat);
      const over = walkNode(kids[2], loCompat);
      return [
        new MathSubSuperScript({
          children: base.length ? base : [new MathRun('')],
          subScript: under.length ? under : [new MathRun('')],
          superScript: over.length ? over : [new MathRun('')],
        }),
      ];
    }

    case 'mtable': {
      const rows = kids.filter((k) => tagName(k) === 'mtr');
      const filterCells = (row: MathMlNode): MathMlNode[] =>
        childrenOf(row).filter((c) => {
          if (tagName(c) !== 'mtd') return false;
          const cls = c[':@']?.class ?? '';
          if (cls.includes('mtr-glue')) return false;
          if (cls.includes('mml-eqn-num') && !directText(childrenOf(c)).trim()) return false;
          return true;
        });

      if (loCompat) {
        const parts: MathComponent[] = [new MathRun('[')];
        rows.forEach((row, ri) => {
          if (ri > 0) parts.push(new MathRun('; '));
          const cells = filterCells(row);
          cells.forEach((cell, ci) => {
            if (ci > 0) parts.push(new MathRun(', '));
            parts.push(...walkChildren(childrenOf(cell), loCompat));
          });
        });
        parts.push(new MathRun(']'));
        return parts;
      }

      const rowsCells: MathComponent[][][] = rows.map((row) => {
        const cells = filterCells(row);
        return cells.map((cell) => {
          const rendered = walkChildren(childrenOf(cell), loCompat);
          return rendered.length ? rendered : [new MathRun(' ')];
        });
      });

      if (!rowsCells.length) return [];

      const rawColAlign = (node[':@']?.columnalign ?? '').trim();
      const colAligns = rawColAlign
        ? rawColAlign
            .split(/\s+/)
            .map((a): 'left' | 'center' | 'right' =>
              a === 'left' || a === 'right' ? a : 'center',
            )
        : undefined;

      return [new MathMatrix(rowsCells, colAligns) as unknown as MathComponent];
    }

    case 'mfenced': {
      const attrs = node[':@'] || {};
      const open = attrs.open ?? '(';
      const close = attrs.close ?? ')';
      const inner = walkChildren(kids, loCompat);
      return [new MathDelimiter(open, close, inner) as unknown as MathComponent];
    }

    default:
      return walkChildren(kids, loCompat);
  }
}

/**
 * Pure, stateless MathML → docx OMML converter.
 * Never touches module-level mutable flags.
 */
export function mathmlToDocxChildren(
  mathml: string,
  opts?: { libreOfficeCompat?: boolean },
): MathComponent[] {
  const loCompat = !!opts?.libreOfficeCompat;
  const parsed = xmlParser.parse(mathml) as MathMlNode[];
  const mathNode = findFirst(parsed, 'math');
  if (!mathNode) return [];

  // Walk direct children of <semantics> (or <math>) so top-level <mtable> from
  // \begin{align}/\begin{gather} is never bypassed by recursing for an inner <mrow>.
  const semantics = findFirst(childrenOf(mathNode), 'semantics');
  const root = semantics || mathNode;

  return walkChildren(childrenOf(root), loCompat);
}

// ============================================================
// Builtin Lightweight LaTeX → Unicode Engine
// ============================================================

const MACRO_MAP: ReadonlyArray<[string, string]> = [
  // Greek lowercase
  ['alpha', 'α'],
  ['beta', 'β'],
  ['gamma', 'γ'],
  ['delta', 'δ'],
  ['varepsilon', 'ε'],
  ['epsilon', 'ϵ'],
  ['zeta', 'ζ'],
  ['eta', 'η'],
  ['theta', 'θ'],
  ['vartheta', 'ϑ'],
  ['iota', 'ι'],
  ['kappa', 'κ'],
  ['lambda', 'λ'],
  ['mu', 'μ'],
  ['nu', 'ν'],
  ['xi', 'ξ'],
  ['omicron', 'ο'],
  ['pi', 'π'],
  ['varpi', 'ϖ'],
  ['rho', 'ρ'],
  ['sigma', 'σ'],
  ['tau', 'τ'],
  ['upsilon', 'υ'],
  ['phi', 'ϕ'],
  ['varphi', 'φ'],
  ['chi', 'χ'],
  ['psi', 'ψ'],
  ['omega', 'ω'],
  // Greek uppercase
  ['Gamma', 'Γ'],
  ['Delta', 'Δ'],
  ['Theta', 'Θ'],
  ['Lambda', 'Λ'],
  ['Xi', 'Ξ'],
  ['Pi', 'Π'],
  ['Sigma', 'Σ'],
  ['Upsilon', 'Υ'],
  ['Phi', 'Φ'],
  ['Psi', 'Ψ'],
  ['Omega', 'Ω'],
  // Operators & relations
  ['times', '×'],
  ['div', '÷'],
  ['pm', '±'],
  ['mp', '∓'],
  ['cdot', '⋅'],
  ['circ', '∘'],
  ['bullet', '•'],
  ['oplus', '⊕'],
  ['otimes', '⊗'],
  ['ominus', '⊖'],
  ['oslash', '⊘'],
  ['odot', '⊙'],
  ['leq', '≤'],
  ['le', '≤'],
  ['leqq', '≦'],
  ['geq', '≥'],
  ['ge', '≥'],
  ['geqq', '≧'],
  ['neq', '≠'],
  ['ne', '≠'],
  ['approx', '≈'],
  ['equiv', '≡'],
  ['sim', '∼'],
  ['simeq', '≃'],
  ['cong', '≅'],
  ['propto', '∝'],
  ['ll', '≪'],
  ['gg', '≫'],
  ['mid', '∣'],
  ['parallel', '∥'],
  ['perp', '⊥'],
  // Special symbols & set theory
  ['infty', '∞'],
  ['hbar', 'ℏ'],
  ['in', '∈'],
  ['notin', '∉'],
  ['ni', '∋'],
  ['notni', '∌'],
  ['subset', '⊂'],
  ['subseteq', '⊆'],
  ['supset', '⊃'],
  ['supseteq', '⊇'],
  ['cup', '∪'],
  ['cap', '∩'],
  ['emptyset', '∅'],
  ['forall', '∀'],
  ['exists', '∃'],
  ['nabla', '∇'],
  ['partial', '∂'],
  ['sum', '∑'],
  ['prod', '∏'],
  ['int', '∫'],
  ['oint', '∮'],
  ['sqrt', '√'],
  ['rightarrow', '→'],
  ['to', '→'],
  ['leftarrow', '←'],
  ['Rightarrow', '⇒'],
  ['Leftarrow', '⇐'],
  ['leftrightarrow', '↔'],
  ['Leftrightarrow', '⇔'],
  ['dots', '…'],
  ['cdots', '⋯'],
  ['ldots', '…'],
  ['qquad', '  '],
  ['quad', ' '],
  ['langle', '⟨'],
  ['rangle', '⟩'],
  ['lfloor', '⌊'],
  ['rfloor', '⌋'],
  ['lceil', '⌈'],
  ['rceil', '⌉'],
  ['textasciitilde', '~'],
  ['textbackslash', '\\'],
  ['textasciicircum', '^'],
  ['textbar', '|'],
  ['textless', '<'],
  ['textgreater', '>'],
  ['textunderscore', '_'],
];

const SUPERSCRIPTS: Record<string, string> = {
  '0': '⁰',
  '1': '¹',
  '2': '²',
  '3': '³',
  '4': '⁴',
  '5': '⁵',
  '6': '⁶',
  '7': '⁷',
  '8': '⁸',
  '9': '⁹',
  '+': '⁺',
  '-': '⁻',
  '=': '⁼',
  '(': '⁽',
  ')': '⁾',
  n: 'ⁿ',
  i: 'ⁱ',
};

const SUBSCRIPTS: Record<string, string> = {
  '0': '₀',
  '1': '₁',
  '2': '₂',
  '3': '₃',
  '4': '₄',
  '5': '₅',
  '6': '₆',
  '7': '₇',
  '8': '₈',
  '9': '₉',
  '+': '₊',
  '-': '₋',
  '=': '₌',
  '(': '₍',
  ')': '₎',
};

export function parseLatexToUnicode(latex: string): string {
  let text = latex.trim();

  // Simple fractions: \frac{a}{b} -> (a)/(b)
  text = text.replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g, '($1)/($2)');
  // Simple roots: \sqrt[n]{x} -> ⁿ√(x), \sqrt{x} -> √(x)
  text = text.replace(/\\sqrt\[([^\]]+)\]\{([^{}]+)\}/g, '$1√($2)');
  text = text.replace(/\\sqrt\{([^{}]+)\}/g, '√($1)');

  for (const [macro, symbol] of MACRO_MAP) {
    const re = new RegExp(`\\\\${macro}(?![a-zA-Z])`, 'g');
    text = text.replace(re, symbol);
  }

  text = text.replace(/\^([0-9+\-=()ni])/g, (_, ch: string) => SUPERSCRIPTS[ch] ?? `^${ch}`);
  text = text.replace(/_([0-9+\-=()])/g, (_, ch: string) => SUBSCRIPTS[ch] ?? `_${ch}`);
  text = text.replace(/\^\{([^}]+)\}/g, '^($1)');
  text = text.replace(/_\{([^}]+)\}/g, '_($1)');
  text = text.replace(/\\(?:left|right|big|Big|bigg|Bigg)\s*/g, '');
  text = text.replace(/\\([a-zA-Z]+)/g, '$1');
  text = text.replace(/[{}]/g, '');

  return text.trim();
}

export function renderMathToDocx(
  latex: string,
  displayMode: boolean,
  mathOptions?: MathOptions,
  warn?: (w: PaperMdWarning) => void,
): DocxMath {
  const engine = mathOptions?.engine ?? 'katex';
  const trimmed = latex.trim();

  if (engine === 'katex') {
    try {
      const mml = katex.renderToString(trimmed, {
        output: 'mathml',
        throwOnError: false,
        displayMode,
        ...(mathOptions?.katexOptions ?? {}),
      });
      const children = mathmlToDocxChildren(mml, {
        libreOfficeCompat: !!mathOptions?.libreOfficeCompat,
      });
      if (children.length > 0) {
        return new DocxMath({ children });
      }
    } catch (err) {
      warn?.({
        code: 'MATH_FALLBACK',
        message: `KaTeX math rendering fell back to Unicode for expression`,
        detail: err instanceof Error ? err.message : String(err),
      });
    }
  }

  const unicode = parseLatexToUnicode(trimmed) || trimmed || ' ';
  return new DocxMath({ children: [new MathRun(unicode)] });
}
