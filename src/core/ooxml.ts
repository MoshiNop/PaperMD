import { type Document, Packer } from 'docx';
import { XMLParser, XMLValidator } from 'fast-xml-parser';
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

/**
 * Inherit styles (styles.xml, theme/theme1.xml, fontTable.xml) from a user's
 * custom .docx / .dotx template.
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

    let transferred = 0;
    for (const part of transferableParts) {
      const refFile = refZip.files[part];
      if (refFile && !refFile.dir) {
        const xml = await refFile.async('uint8array');
        targetZip.file(part, xml);
        transferred++;
      }
    }

    if (transferred === 0) {
      warn?.({
        code: 'REFERENCE_DOC_ERROR',
        message: 'Reference document contained no transferable style parts (styles.xml)',
      });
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
          const baseDir = part === '_rels/.rels' ? '' : part.replace(/\/_rels\/[^/]+\.rels$/, '/');
          for (const rel of rels) {
            if (!rel || rel.TargetMode === 'External' || !rel.Target) continue;
            const target = String(rel.Target).startsWith('/')
              ? String(rel.Target).slice(1)
              : `${baseDir}${String(rel.Target)}`.replace(/\/\.\//g, '/');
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
