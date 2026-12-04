import { type Document, Packer } from 'docx';
import { XMLBuilder, XMLParser, XMLValidator } from 'fast-xml-parser';
import JSZip from 'jszip';
import type { PaperMdWarning } from './types';

export const DEFAULT_FIXED_DATE = new Date('2026-01-01T00:00:00.000Z');

/**
 * Re-pack a DOCX archive with deterministic file ordering, fixed ZIP entry
 * timestamps, and normalized core.xml created/modified timestamps so identical
 * inputs always yield byte-identical output.
 */
export async function normalizeDocxDeterminism(
  inputBytes: Uint8Array,
  fixedDate: Date = DEFAULT_FIXED_DATE,
): Promise<Uint8Array> {
  const iso = fixedDate.toISOString();
  const srcZip = await JSZip.loadAsync(inputBytes);
  const outZip = new JSZip();

  const fileNames = Object.keys(srcZip.files)
    .filter((name) => !srcZip.files[name].dir)
    .sort();

  for (const name of fileNames) {
    const file = srcZip.files[name];
    if (name === 'docProps/core.xml') {
      let xml = await file.async('string');
      xml = xml.replace(
        /(<dcterms:created\b[^>]*>)[^<]*(<\/dcterms:created>)/g,
        `$1${iso}$2`,
      );
      xml = xml.replace(
        /(<dcterms:modified\b[^>]*>)[^<]*(<\/dcterms:modified>)/g,
        `$1${iso}$2`,
      );
      outZip.file(name, xml, { date: fixedDate, compression: 'DEFLATE' });
    } else if (name === 'word/document.xml') {
      let xml = await file.async('string');
      // Re-index bookmark IDs sequentially (docx uses a process-wide counter/random id)
      const bookmarkIdMap = new Map<string, string>();
      let nextBookmarkId = 0;
      xml = xml.replace(
        /(<w:bookmark(?:Start|End)\b[^>]*\bw:id=")([^"]+)(")/g,
        (_m, prefix: string, oldId: string, suffix: string) => {
          let mapped = bookmarkIdMap.get(oldId);
          if (!mapped) {
            mapped = String(++nextBookmarkId);
            bookmarkIdMap.set(oldId, mapped);
          }
          return `${prefix}${mapped}${suffix}`;
        },
      );
      outZip.file(name, xml, { date: fixedDate, compression: 'DEFLATE' });
    } else {
      const content = await file.async('uint8array');
      outZip.file(name, content, { date: fixedDate, compression: 'DEFLATE' });
    }
  }

  return outZip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

type OrderedXmlNode = Record<string, unknown> & {
  ':@'?: Record<string, string>;
};

const orderedXmlParser = new XMLParser({
  ignoreAttributes: false,
  preserveOrder: true,
  attributeNamePrefix: '@_',
  ignoreDeclaration: true,
  ignorePiTags: true,
});

const orderedXmlBuilder = new XMLBuilder({
  ignoreAttributes: false,
  preserveOrder: true,
  attributeNamePrefix: '@_',
  suppressEmptyNode: true,
});

const SEMANTIC_STYLE_RPR_KEEP = new Set([
  'MdCode',
  'MdCodespan',
  'MdDel',
  'MdTag',
  'MdHtml',
]);

function mergeReferenceStylesXml(targetStylesXml: string, refStylesXml: string): string {
  const targetTree = orderedXmlParser.parse(targetStylesXml) as OrderedXmlNode[];
  const refTree = orderedXmlParser.parse(refStylesXml) as OrderedXmlNode[];

  const targetStylesNode = targetTree.find((n) => n && Array.isArray(n['w:styles']));
  const refStylesNode = refTree.find((n) => n && Array.isArray(n['w:styles']));

  if (!targetStylesNode || !refStylesNode) {
    return refStylesXml;
  }

  // Copy any missing xmlns declarations from target w:styles onto ref w:styles
  if (targetStylesNode[':@']) {
    refStylesNode[':@'] ??= {};
    for (const [attrKey, attrVal] of Object.entries(targetStylesNode[':@'])) {
      if (attrKey.startsWith('@_xmlns') && !(attrKey in refStylesNode[':@'])) {
        refStylesNode[':@'][attrKey] = attrVal;
      }
    }
  }

  const refChildren = refStylesNode['w:styles'] as OrderedXmlNode[];
  const targetChildren = targetStylesNode['w:styles'] as OrderedXmlNode[];

  const refStyleIds = new Set<string>();
  for (const child of refChildren) {
    if (child && 'w:style' in child) {
      const styleId = child[':@']?.['@_w:styleId'];
      if (styleId) refStyleIds.add(styleId);
    }
  }

  for (const child of targetChildren) {
    if (!child || !('w:style' in child)) continue;
    const styleId = child[':@']?.['@_w:styleId'];
    if (!styleId || refStyleIds.has(styleId)) continue;

    const styleBody = Array.isArray(child['w:style'])
      ? (child['w:style'] as OrderedXmlNode[])
      : [];
    const basedOnNode = styleBody.find((c) => c && 'w:basedOn' in c);
    const basedOnVal = basedOnNode?.[':@']?.['@_w:val'];

    const shouldStripRPr =
      Boolean(basedOnVal && refStyleIds.has(basedOnVal)) &&
      !SEMANTIC_STYLE_RPR_KEEP.has(styleId) &&
      !(styleId === 'MdBlockquote' && basedOnVal === 'Normal');

    const nextBody = shouldStripRPr
      ? styleBody.filter((c) => !(c && 'w:rPr' in c))
      : styleBody;

    refChildren.push({
      ...child,
      'w:style': nextBody,
    });
    refStyleIds.add(styleId);
  }

  const built = orderedXmlBuilder.build(refTree);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${built}`;
}

const OPC_PART_METADATA: Record<
  string,
  { partName: string; contentType: string; relType: string; relTarget: string }
> = {
  'word/styles.xml': {
    partName: '/word/styles.xml',
    contentType:
      'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
    relType:
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
    relTarget: 'styles.xml',
  },
  'word/theme/theme1.xml': {
    partName: '/word/theme/theme1.xml',
    contentType: 'application/vnd.openxmlformats-officedocument.theme+xml',
    relType:
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
    relTarget: 'theme/theme1.xml',
  },
  'word/fontTable.xml': {
    partName: '/word/fontTable.xml',
    contentType:
      'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
    relType:
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable',
    relTarget: 'fontTable.xml',
  },
};

async function ensureOpcPartRegistrations(
  targetZip: JSZip,
  transferredParts: Set<string>,
): Promise<void> {
  if (transferredParts.size === 0) return;

  const ctFile = targetZip.files['[Content_Types].xml'];
  if (ctFile && !ctFile.dir) {
    let ctXml = await ctFile.async('string');
    let ctModified = false;
    for (const part of transferredParts) {
      const meta = OPC_PART_METADATA[part];
      if (!meta) continue;
      const hasOverride = new RegExp(
        `PartName\\s*=\\s*["']${meta.partName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}["']`,
        'i',
      ).test(ctXml);
      if (!hasOverride && /<\/Types>/i.test(ctXml)) {
        ctXml = ctXml.replace(
          /<\/Types>/i,
          `<Override PartName="${meta.partName}" ContentType="${meta.contentType}"/></Types>`,
        );
        ctModified = true;
      }
    }
    if (ctModified) {
      targetZip.file('[Content_Types].xml', ctXml);
    }
  }

  const docRelsPath = 'word/_rels/document.xml.rels';
  const docRelsFile = targetZip.files[docRelsPath];
  if (docRelsFile && !docRelsFile.dir) {
    let relsXml = await docRelsFile.async('string');
    let maxId = 0;
    for (const m of relsXml.matchAll(/\bId\s*=\s*["']rId(\d+)["']/g)) {
      const num = parseInt(m[1], 10);
      if (num > maxId) maxId = num;
    }

    let relsModified = false;
    for (const part of transferredParts) {
      const meta = OPC_PART_METADATA[part];
      if (!meta) continue;
      const hasRel =
        relsXml.includes(meta.relType) ||
        new RegExp(
          `Target\\s*=\\s*["']/?(?:word/)?${meta.relTarget.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}["']`,
          'i',
        ).test(relsXml);

      if (!hasRel) {
        const newRelTag = `<Relationship Id="rId${++maxId}" Type="${meta.relType}" Target="${meta.relTarget}"/>`;
        if (/<\/Relationships>/i.test(relsXml)) {
          relsXml = relsXml.replace(/<\/Relationships>/i, `${newRelTag}</Relationships>`);
          relsModified = true;
        } else if (/<Relationships\b[^>]*\/>/i.test(relsXml)) {
          relsXml = relsXml.replace(
            /<Relationships\b([^>]*)\/>/i,
            `<Relationships$1>${newRelTag}</Relationships>`,
          );
          relsModified = true;
        }
      }
    }
    if (relsModified) {
      targetZip.file(docRelsPath, relsXml);
    }
  }
}

/**
 * Inherit styles (styles.xml, theme/theme1.xml, fontTable.xml) from a user's
 * custom .docx / .dotx template while preserving missing PaperMD semantic styles.
 */
export async function applyReferenceDoc(
  targetBytes: Uint8Array,
  referenceBytes: Uint8Array | ArrayBuffer,
  warn?: (w: PaperMdWarning) => void,
): Promise<Uint8Array> {
  try {
    const targetZip = await JSZip.loadAsync(targetBytes);
    const refZip = await JSZip.loadAsync(referenceBytes);

    const transferableParts = [
      'word/styles.xml',
      'word/theme/theme1.xml',
      'word/fontTable.xml',
    ];

    const transferredParts = new Set<string>();
    for (const part of transferableParts) {
      const refFile = refZip.files[part];
      if (refFile && !refFile.dir) {
        if (part === 'word/styles.xml') {
          const refStylesXml = await refFile.async('string');
          const targetStylesFile = targetZip.files['word/styles.xml'];
          if (targetStylesFile && !targetStylesFile.dir) {
            const targetStylesXml = await targetStylesFile.async('string');
            const mergedStylesXml = mergeReferenceStylesXml(targetStylesXml, refStylesXml);
            targetZip.file(part, mergedStylesXml);
          } else {
            targetZip.file(part, refStylesXml);
          }
        } else {
          const xmlBytes = await refFile.async('uint8array');
          targetZip.file(part, xmlBytes);
        }
        transferredParts.add(part);
      }
    }

    if (transferredParts.size === 0) {
      warn?.({
        code: 'REFERENCE_DOC_ERROR',
        message: 'Reference document contained no transferable style parts (styles.xml)',
      });
    } else {
      await ensureOpcPartRegistrations(targetZip, transferredParts);
    }

    return targetZip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  } catch (err) {
    warn?.({
      code: 'REFERENCE_DOC_ERROR',
      message: 'Failed to merge styles from reference document',
      detail: err instanceof Error ? err.message : String(err),
    });
    return targetBytes;
  }
}

/**
 * Pack a docx Document to Uint8Array with optional reference-doc merge & determinism.
 */
export async function packDocumentToUint8Array(
  doc: Document,
  opts?: {
    referenceDoc?: Uint8Array | ArrayBuffer;
    deterministic?: boolean;
    fixedTimestamp?: Date | string;
    warn?: (w: PaperMdWarning) => void;
  },
): Promise<Uint8Array> {
  let bytes: Uint8Array;
  if (typeof Buffer !== 'undefined' && typeof Packer.toBuffer === 'function') {
    const buf = await Packer.toBuffer(doc);
    bytes = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
  } else {
    const blob = await Packer.toBlob(doc);
    bytes = new Uint8Array(await blob.arrayBuffer());
  }

  if (opts?.referenceDoc) {
    bytes = await applyReferenceDoc(bytes, opts.referenceDoc, opts.warn);
  }

  if (opts?.deterministic || opts?.fixedTimestamp) {
    const date = opts.fixedTimestamp ? new Date(opts.fixedTimestamp) : DEFAULT_FIXED_DATE;
    bytes = await normalizeDocxDeterminism(
      bytes,
      Number.isNaN(date.getTime()) ? DEFAULT_FIXED_DATE : date,
    );
  }

  return bytes;
}

// ============================================================
// OOXML Structural & Integrity Validator
// ============================================================

export interface DocxValidationResult {
  valid: boolean;
  errors: string[];
  parts: string[];
  xmlCount: number;
  hasStyles: boolean;
  hasNumbering: boolean;
  hasFootnotes: boolean;
  hasMath: boolean;
  hasBookmarks: boolean;
  hasTocField: boolean;
  documentXml: string;
  stylesXml: string;
  numberingXml: string;
}

export function normalizeOpcPath(baseDir: string, rawTarget: string): string {
  const withoutHash = rawTarget.split('#')[0];
  const combined = withoutHash.startsWith('/')
    ? withoutHash.slice(1)
    : `${baseDir}${withoutHash}`;
  const segments = combined.replace(/\\/g, '/').split('/');
  const resolved: string[] = [];
  for (const seg of segments) {
    if (!seg || seg === '.') continue;
    if (seg === '..') {
      resolved.pop();
    } else {
      resolved.push(seg);
    }
  }
  return resolved.join('/');
}

const relParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '',
});

/**
 * Unzip a DOCX archive and validate:
 * 1. ZIP signature & archive readability
 * 2. Required OPC package parts ([Content_Types].xml, _rels/.rels, word/document.xml, word/styles.xml)
 * 3. Every .xml / .rels part parses as strictly well-formed XML
 * 4. Every internal Relationship target resolves to an existing archive member
 */
export async function validateDocxBuffer(
  input: Uint8Array | ArrayBuffer,
): Promise<DocxValidationResult> {
  const errors: string[] = [];
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);

  // Check PK zip header
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    return {
      valid: false,
      errors: ['Not a valid ZIP/DOCX archive (missing PK magic bytes)'],
      parts: [],
      xmlCount: 0,
      hasStyles: false,
      hasNumbering: false,
      hasFootnotes: false,
      hasMath: false,
      hasBookmarks: false,
      hasTocField: false,
      documentXml: '',
      stylesXml: '',
      numberingXml: '',
    };
  }

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch (err) {
    return {
      valid: false,
      errors: [`Failed to unzip DOCX: ${err instanceof Error ? err.message : String(err)}`],
      parts: [],
      xmlCount: 0,
      hasStyles: false,
      hasNumbering: false,
      hasFootnotes: false,
      hasMath: false,
      hasBookmarks: false,
      hasTocField: false,
      documentXml: '',
      stylesXml: '',
      numberingXml: '',
    };
  }

  const parts = Object.keys(zip.files)
    .filter((k) => !zip.files[k].dir)
    .sort();
  const partSet = new Set(parts);

  const requiredParts = [
    '[Content_Types].xml',
    '_rels/.rels',
    'word/document.xml',
    'word/styles.xml',
  ];
  for (const req of requiredParts) {
    if (!partSet.has(req)) {
      errors.push(`Missing required OOXML part: ${req}`);
    }
  }

  let xmlCount = 0;
  let documentXml = '';
  let stylesXml = '';
  let numberingXml = '';

  for (const part of parts) {
    if (part.endsWith('.xml') || part.endsWith('.rels')) {
      xmlCount++;
      const text = await zip.files[part].async('string');
      const check = XMLValidator.validate(text);
      if (check !== true) {
        errors.push(`Malformed XML in ${part}: ${check.err.msg} (line ${check.err.line})`);
      }
      if (part === 'word/document.xml') documentXml = text;
      if (part === 'word/styles.xml') stylesXml = text;
      if (part === 'word/numbering.xml') numberingXml = text;

      // Verify internal relationships resolve
      if (part.endsWith('.rels')) {
        try {
          const parsed = relParser.parse(text);
          const relsRaw = parsed?.Relationships?.Relationship;
          const rels = Array.isArray(relsRaw) ? relsRaw : relsRaw ? [relsRaw] : [];
          const baseDir = part.replace(/(?:^|\/)_rels\/[^/]*\.rels$/, (m) =>
            m.startsWith('/') ? '/' : '',
          );
          for (const rel of rels) {
            if (!rel || rel.TargetMode === 'External' || !rel.Target) continue;
            const rawTarget = String(rel.Target);
            if (rawTarget.startsWith('#')) continue;
            const target = normalizeOpcPath(baseDir, rawTarget);
            if (!partSet.has(target)) {
              errors.push(`Broken internal relationship in ${part} -> "${target}"`);
            }
          }
        } catch {
          // XML validation error already captured
        }
      }
    }
  }

  return {
    valid: errors.length === 0,
    errors,
    parts,
    xmlCount,
    hasStyles: partSet.has('word/styles.xml'),
    hasNumbering: partSet.has('word/numbering.xml'),
    hasFootnotes:
      partSet.has('word/footnotes.xml') && documentXml.includes('w:footnoteReference'),
    hasMath: documentXml.includes('m:oMath'),
    hasBookmarks: documentXml.includes('w:bookmarkStart'),
    hasTocField: documentXml.includes('TOC ') || documentXml.includes('w:fldSimple'),
    documentXml,
    stylesXml,
    numberingXml,
  };
}
