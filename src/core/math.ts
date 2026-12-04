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
import { sanitizeXmlText } from './scripts';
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

class MathAccentProps extends XmlComponent {
  constructor(chr: string) {
    super('m:accPr');
    this.root.push(new MathValElement('m:chr', chr));
  }
}

class MathAccent extends XmlComponent {
  constructor(chr: string, children: MathComponent[]) {
    super('m:acc');
    this.root.push(new MathAccentProps(chr));
    this.root.push(new MathMatrixElement(children.length ? children : [new MathRun(' ')]));
  }
}

class MathPhantomProps extends XmlComponent {
  constructor() {
    super('m:phantPr');
    this.root.push(new MathValElement('m:show', 0));
  }
}

class MathPhantom extends XmlComponent {
  constructor(children: MathComponent[]) {
    super('m:phant');
    this.root.push(new MathPhantomProps());
    this.root.push(new MathMatrixElement(children.length ? children : [new MathRun(' ')]));
  }
}

class MathArgElement extends XmlComponent {
  constructor(tag: 'm:sub' | 'm:sup' | 'm:e', children: MathComponent[]) {
    super(tag);
    for (const child of children) {
      this.root.push(child as unknown as XmlComponent);
    }
  }
}

class MathNaryProps extends XmlComponent {
  constructor(chr: string, hideSub: boolean, hideSup: boolean) {
    super('m:naryPr');
    this.root.push(new MathValElement('m:chr', chr));
    if (hideSub) this.root.push(new MathValElement('m:subHide', 1));
    if (hideSup) this.root.push(new MathValElement('m:supHide', 1));
  }
}

class MathNary extends XmlComponent {
  constructor(
    chr: string,
    lower: MathComponent[],
    upper: MathComponent[],
    body: MathComponent[],
  ) {
    super('m:nary');
    this.root.push(new MathNaryProps(chr, lower.length === 0, upper.length === 0));
    this.root.push(new MathArgElement('m:sub', lower));
    this.root.push(new MathArgElement('m:sup', upper));
    this.root.push(new MathArgElement('m:e', body.length ? body : [new MathRun(' ')]));
  }
}

const ACCENT_MAP: Record<string, string> = {
  '^': '\u0302',
  'ˆ': '\u0302',
  '\u0302': '\u0302',
  '~': '\u0303',
  '∼': '\u0303',
  '˜': '\u0303',
  '\u0303': '\u0303',
  '→': '\u20D7',
  '⟶': '\u20D7',
  '\u20D7': '\u20D7',
  '˙': '\u0307',
  '.': '\u0307',
  '\u0307': '\u0307',
  '¨': '\u0308',
  '..': '\u0308',
  '\u0308': '\u0308',
  'ˇ': '\u030C',
  '\u030C': '\u030C',
  '˘': '\u0306',
  '\u0306': '\u0306',
  '˚': '\u030A',
  '\u030A': '\u030A',
  '´': '\u0301',
  'ˊ': '\u0301',
  '\u0301': '\u0301',
  '`': '\u0300',
  'ˋ': '\u0300',
  '\u0300': '\u0300',
};

const NARY_OPERATORS = new Set([
  '∑',
  '∫',
  '∮',
  '∬',
  '∭',
  '∯',
  '∰',
  '∏',
  '∐',
  '⋃',
  '⋂',
]);

const RELATIONAL_OPERATORS = new Set([
  '=',
  '≠',
  '<',
  '>',
  '≤',
  '≥',
  '≦',
  '≧',
  '≪',
  '≫',
  '≈',
  '≡',
  '∼',
  '≃',
  '≅',
  '∝',
  '∈',
  '∉',
  '⊂',
  '⊆',
  '⊃',
  '⊇',
  '→',
  '←',
  '⇒',
  '⇐',
  '⇔',
  '↔',
  '↦',
  '⟹',
  '⟺',
]);

const ADDITIVE_OPERATORS = new Set(['+', '-', '−', '±', '∓']);
const OPEN_GROUP_MO = new Set(['(', '[', '{', '⟨', '⌈', '⌊']);
const CLOSE_GROUP_MO = new Set([')', ']', '}', '⟩', '⌉', '⌋']);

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
  const txt = sanitizeXmlText(directText(nodes));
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

function extractNaryInfo(
  node: MathMlNode | undefined,
  loCompat: boolean,
): { opChar: string; lower: MathComponent[]; upper: MathComponent[] } | null {
  if (!node) return null;
  const tag = tagName(node);
  if (
    tag !== 'munderover' &&
    tag !== 'munder' &&
    tag !== 'mover' &&
    tag !== 'msubsup' &&
    tag !== 'msub' &&
    tag !== 'msup'
  ) {
    return null;
  }

  const kids = childrenOf(node);
  const base = kids[0];
  if (!base) return null;
  const baseTag = tagName(base);
  if (baseTag !== 'mo' && !findFirst(childrenOf(base), 'mo')) return null;

  const opChar = directText(childrenOf(base)).trim();
  if (!NARY_OPERATORS.has(opChar)) return null;

  const lower =
    tag === 'mover' || tag === 'msup'
      ? []
      : kids[1]
        ? walkNode(kids[1], loCompat)
        : [];
  const upper =
    tag === 'mover' || tag === 'msup'
      ? kids[1]
        ? walkNode(kids[1], loCompat)
        : []
      : (tag === 'munderover' || tag === 'msubsup') && kids[2]
        ? walkNode(kids[2], loCompat)
        : [];

  return { opChar, lower, upper };
}

function isNaryCandidateNode(node: MathMlNode | undefined): boolean {
  if (!node) return false;
  const tag = tagName(node);
  if (tag === 'mo') {
    return NARY_OPERATORS.has(directText(childrenOf(node)).trim());
  }
  if (
    tag === 'munderover' ||
    tag === 'munder' ||
    tag === 'mover' ||
    tag === 'msubsup' ||
    tag === 'msub' ||
    tag === 'msup'
  ) {
    const kids = childrenOf(node);
    if (!kids[0]) return false;
    return NARY_OPERATORS.has(directText(childrenOf(kids[0])).trim());
  }
  return false;
}

function consumeNaryBodyNodes(nodes: MathMlNode[], startIdx: number): {
  bodyNodes: MathMlNode[];
  nextIndex: number;
} {
  let parenDepth = 0;
  let hasOperand = false;
  let j = startIdx;

  for (; j < nodes.length; j++) {
    const cand = nodes[j];
    const cTag = tagName(cand);

    if (cTag === 'mo') {
      const moText = directText(childrenOf(cand)).trim();
      if (OPEN_GROUP_MO.has(moText)) {
        parenDepth++;
        hasOperand = true;
        continue;
      }
      if (CLOSE_GROUP_MO.has(moText)) {
        if (parenDepth === 0) break;
        parenDepth--;
        hasOperand = true;
        continue;
      }
      if (parenDepth === 0) {
        if (RELATIONAL_OPERATORS.has(moText)) break;
        if (hasOperand && ADDITIVE_OPERATORS.has(moText)) break;
        if (hasOperand && NARY_OPERATORS.has(moText)) break;
      }
      continue;
    }

    if (parenDepth === 0 && hasOperand && isNaryCandidateNode(cand)) {
      break;
    }

    if (cTag !== 'mspace' && cTag !== 'annotation' && cTag !== 'annotation-xml') {
      hasOperand = true;
    }
  }

  return {
    bodyNodes: nodes.slice(startIdx, j),
    nextIndex: j - 1,
  };
}

function emitNaryComponents(
  opChar: string,
  lower: MathComponent[],
  upper: MathComponent[],
  body: MathComponent[],
  loCompat: boolean,
): MathComponent[] {
  if (loCompat) {
    return naryAsSubSup(opChar, lower, upper, body);
  }
  const safeBody = body.length ? body : [new MathRun(' ')];
  if (opChar === '∑') {
    return [
      new MathSum({
        children: safeBody,
        subScript: lower.length ? lower : undefined,
        superScript: upper.length ? upper : undefined,
      }),
    ];
  }
  if (opChar === '∫') {
    return [
      new MathIntegral({
        children: safeBody,
        subScript: lower.length ? lower : undefined,
        superScript: upper.length ? upper : undefined,
      }),
    ];
  }
  return [new MathNary(opChar, lower, upper, safeBody) as unknown as MathComponent];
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

    // Handle n-ary operators (∑, ∫, ∮, ∬, ∭, ∯, ∰, ∏, ⋃, ⋂) with bounded body consumption
    const nary = extractNaryInfo(n, loCompat);
    if (nary) {
      const { bodyNodes, nextIndex } = consumeNaryBodyNodes(nodes, i + 1);
      const body = walkChildren(bodyNodes, loCompat);
      out.push(...emitNaryComponents(nary.opChar, nary.lower, nary.upper, body, loCompat));
      i = nextIndex;
      continue;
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
    case 'semantics':
      return walkChildren(kids, loCompat);

    case 'mphantom': {
      if (loCompat) {
        return [new MathRun(' ')];
      }
      const hidden = walkChildren(kids, loCompat);
      return [new MathPhantom(hidden) as unknown as MathComponent];
    }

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
      if (
        overText === '¯' ||
        overText === '‾' ||
        overText === 'ˉ' ||
        overText === '―' ||
        overText === '─' ||
        overText === '\u0304' ||
        overText === '\u0305'
      ) {
        return [new MathBar('top', base) as unknown as MathComponent];
      }
      const accentChr = ACCENT_MAP[overText];
      if (accentChr && !loCompat) {
        return [new MathAccent(accentChr, base) as unknown as MathComponent];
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
  ['coprod', '∐'],
  ['iiint', '∭'],
  ['iint', '∬'],
  ['oiiint', '∰'],
  ['oiint', '∯'],
  ['int', '∫'],
  ['oint', '∮'],
  ['bigcup', '⋃'],
  ['bigcap', '⋂'],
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

function skipWhitespace(str: string, idx: number): number {
  let i = idx;
  while (i < str.length && /\s/.test(str[i])) i++;
  return i;
}

function extractBalancedBraceGroup(
  str: string,
  openIdx: number,
): { content: string; endIdx: number } | null {
  if (openIdx >= str.length || str[openIdx] !== '{') return null;
  let depth = 0;
  for (let i = openIdx; i < str.length; i++) {
    const ch = str[i];
    if (ch === '\\' && i + 1 < str.length && (str[i + 1] === '{' || str[i + 1] === '}')) {
      i++;
      continue;
    }
    if (ch === '{') {
      depth++;
    } else if (ch === '}') {
      depth--;
      if (depth === 0) {
        return { content: str.slice(openIdx + 1, i), endIdx: i + 1 };
      }
    }
  }
  return null;
}

function expandNestedLatexConstructs(input: string, depth = 0): string {
  if (depth > 16 || !input.includes('\\')) return input;
  let out = '';
  let i = 0;

  while (i < input.length) {
    if (input[i] === '\\') {
      // \frac{num}{den}
      if (input.startsWith('\\frac', i) && !/[a-zA-Z]/.test(input[i + 5] ?? '')) {
        const numStart = skipWhitespace(input, i + 5);
        const numGrp = extractBalancedBraceGroup(input, numStart);
        if (numGrp) {
          const denStart = skipWhitespace(input, numGrp.endIdx);
          const denGrp = extractBalancedBraceGroup(input, denStart);
          if (denGrp) {
            const numStr = expandNestedLatexConstructs(numGrp.content, depth + 1);
            const denStr = expandNestedLatexConstructs(denGrp.content, depth + 1);
            out += `(${numStr})/(${denStr})`;
            i = denGrp.endIdx;
            continue;
          }
        }
      }

      // \sqrt[deg]{rad} or \sqrt{rad}
      if (input.startsWith('\\sqrt', i) && !/[a-zA-Z]/.test(input[i + 5] ?? '')) {
        let pos = skipWhitespace(input, i + 5);
        let degStr = '';
        if (input[pos] === '[') {
          const closeBracket = input.indexOf(']', pos + 1);
          if (closeBracket !== -1) {
            degStr = expandNestedLatexConstructs(input.slice(pos + 1, closeBracket), depth + 1);
            pos = skipWhitespace(input, closeBracket + 1);
          }
        }
        const radGrp = extractBalancedBraceGroup(input, pos);
        if (radGrp) {
          const radStr = expandNestedLatexConstructs(radGrp.content, depth + 1);
          out += `${degStr}√(${radStr})`;
          i = radGrp.endIdx;
          continue;
        }
      }

      // \phantom{...}, \hphantom{...}, \vphantom{...}
      const phantomMatch = input.slice(i).match(/^\\(?:h|v)?phantom(?![a-zA-Z])/);
      if (phantomMatch) {
        const grpStart = skipWhitespace(input, i + phantomMatch[0].length);
        const grp = extractBalancedBraceGroup(input, grpStart);
        if (grp) {
          i = grp.endIdx;
          continue;
        }
      }
    }

    out += input[i];
    i++;
  }

  return out;
}

export function parseLatexToUnicode(latex: string): string {
  let text = sanitizeXmlText(latex).trim();
  if (!text) return '';

  // Balanced-brace expansion for nested \frac{...}{...}, \sqrt[...]{...}, and \phantom{...}
  text = expandNestedLatexConstructs(text);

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

  return sanitizeXmlText(text.trim());
}

const MAX_MATHML_CACHE = 400;
const mathmlCache = new Map<string, string>();

function getCachedMathml(key: string): string | undefined {
  const hit = mathmlCache.get(key);
  if (hit !== undefined) {
    mathmlCache.delete(key);
    mathmlCache.set(key, hit);
  }
  return hit;
}

function setCachedMathml(key: string, value: string): void {
  if (mathmlCache.has(key)) {
    mathmlCache.delete(key);
  } else if (mathmlCache.size >= MAX_MATHML_CACHE) {
    const oldestKey = mathmlCache.keys().next().value;
    if (oldestKey !== undefined) {
      mathmlCache.delete(oldestKey);
    }
  }
  mathmlCache.set(key, value);
}

export function renderMathToDocx(
  latex: string,
  displayMode: boolean,
  mathOptions?: MathOptions,
  warn?: (w: PaperMdWarning) => void,
): DocxMath {
  const engine = mathOptions?.engine ?? 'katex';
  const trimmed = sanitizeXmlText(latex).trim();

  if (!trimmed) {
    return new DocxMath({ children: [new MathRun(' ')] });
  }

  if (engine === 'katex') {
    const cacheKey = `${displayMode}:${JSON.stringify(mathOptions?.katexOptions ?? null)}:${trimmed}`;
    try {
      let mml = getCachedMathml(cacheKey);
      if (mml === undefined) {
        mml = katex.renderToString(trimmed, {
          throwOnError: true,
          ...(mathOptions?.katexOptions ?? {}),
          output: 'mathml',
          displayMode,
        });
        if (mml.includes('mathcolor="#cc0000"')) {
          throw new Error(`KaTeX rendered error node for expression: ${trimmed}`);
        }
        setCachedMathml(cacheKey, mml);
      }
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
