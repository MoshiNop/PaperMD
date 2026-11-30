import type {
  ImageResolver,
  ImageResolverContext,
  ImageTokenLike,
  MarkdownImageAdapter,
  MarkdownImageItem,
  MarkdownImageType,
  PaperMdWarning,
  SecurityOptions,
} from './types';

export const DEFAULT_MAX_IMAGE_WIDTH_PX = 602;
export const DEFAULT_MAX_IMAGE_HEIGHT_PX = 931;
export const DEFAULT_IMAGE_TIMEOUT_MS = 10_000;
export const DEFAULT_MAX_IMAGE_BYTES = 10 * 1024 * 1024; // 10 MB
export const DEFAULT_MAX_REDIRECTS = 5;

const IMAGE_TYPE_WHITELIST = new Set(['jpg', 'jpeg', 'png', 'gif', 'bmp', 'webp', 'svg']);

export function getImageExtension(
  filename = '',
  mime?: string | null,
): MarkdownImageType | 'webp' | 'svg' | null {
  let ext = '';
  const cleanMime = (mime || '').split(';')[0].trim().toLowerCase();

  switch (cleanMime) {
    case 'image/jpeg':
    case 'image/jpg':
    case 'jpg':
    case 'jpeg':
      ext = 'jpg';
      break;
    case 'image/png':
    case 'png':
      ext = 'png';
      break;
    case 'image/gif':
    case 'gif':
      ext = 'gif';
      break;
    case 'image/bmp':
    case 'bmp':
      ext = 'bmp';
      break;
    case 'image/webp':
    case 'webp':
      ext = 'webp';
      break;
    case 'image/svg+xml':
    case 'svg':
      ext = 'svg';
      break;
    default: {
      const stripped = filename.split('#')[0].split('?')[0];
      const idx = stripped.lastIndexOf('.');
      if (idx > -1) {
        ext = stripped.substring(idx + 1).toLowerCase();
      }
      break;
    }
  }

  if (ext === 'jpeg') ext = 'jpg';
  if (!ext || !IMAGE_TYPE_WHITELIST.has(ext)) {
    return null;
  }
  return ext as MarkdownImageType | 'webp' | 'svg';
}

export function isHttpUrl(src: string): boolean {
  return /^https?:\/\//i.test(src.trim());
}

export function isDataUri(src: string): boolean {
  return /^data:/i.test(src.trim());
}

// ============================================================
// SSRF & Host Validation Security Guards
// ============================================================

export function isPrivateIpAddress(host: string): boolean {
  const cleaned = host.replace(/^\[|\]$/g, '').toLowerCase().trim();

  if (
    cleaned === 'localhost' ||
    cleaned.endsWith('.localhost') ||
    cleaned.endsWith('.local') ||
    cleaned.endsWith('.internal') ||
    cleaned === '0.0.0.0' ||
    cleaned === '::' ||
    cleaned === '::1' ||
    cleaned === '0:0:0:0:0:0:0:1'
  ) {
    return true;
  }

  // IPv4-mapped IPv6 (e.g. ::ffff:127.0.0.1)
  const v4Mapped = cleaned.match(/^::ffff:(\d+\.\d+\.\d+\.\d+)$/);
  const ipv4Target = v4Mapped ? v4Mapped[1] : cleaned;

  const v4 = ipv4Target.match(/^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/);
  if (v4) {
    const a = Number(v4[1]);
    const b = Number(v4[2]);
    const c = Number(v4[3]);
    const d = Number(v4[4]);
    if ([a, b, c, d].some((n) => n > 255)) return true;
    if (a === 0) return true; // 0.0.0.0/8
    if (a === 10) return true; // 10.0.0.0/8
    if (a === 127) return true; // 127.0.0.0/8 loopback
    if (a === 169 && b === 254) return true; // 169.254.0.0/16 link-local / cloud metadata
    if (a === 172 && b >= 16 && b <= 31) return true; // 172.16.0.0/12
    if (a === 192 && b === 168) return true; // 192.168.0.0/16
    if (a === 100 && b >= 64 && b <= 127) return true; // 100.64.0.0/10 CGNAT
    if (a >= 224) return true; // Multicast & reserved
    return false;
  }

  // IPv6 ULA (fc00::/7) and link-local (fe80::/10)
  if (cleaned.includes(':')) {
    if (/^(fc|fd)[0-9a-f]{2}:/i.test(cleaned)) return true;
    if (/^fe[89ab][0-9a-f]:/i.test(cleaned)) return true;
  }

  return false;
}

export function validateRemoteImageUrl(
  rawUrl: string,
  security?: SecurityOptions,
): { ok: true; url: URL } | { ok: false; reason: string } {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
  } catch {
    return { ok: false, reason: `Malformed URL: ${rawUrl}` };
  }

  const protocol = parsed.protocol.toLowerCase();
  if (protocol !== 'http:' && protocol !== 'https:') {
    return { ok: false, reason: `Blocked disallowed protocol "${protocol}"` };
  }

  const host = parsed.hostname.toLowerCase();
  const blockPrivate = security?.blockPrivateIps ?? true;

  if (blockPrivate && isPrivateIpAddress(host)) {
    return { ok: false, reason: `Blocked private/loopback host "${host}" (SSRF protection)` };
  }

  if (security?.denyHosts?.length) {
    for (const denied of security.denyHosts) {
      const d = denied.toLowerCase();
      if (host === d || host.endsWith(`.${d}`)) {
        return { ok: false, reason: `Host "${host}" matches denyHosts entry "${denied}"` };
      }
    }
  }

  if (security?.allowHosts?.length) {
    const allowed = security.allowHosts.some((a) => {
      const al = a.toLowerCase();
      return host === al || host.endsWith(`.${al}`);
    });
    if (!allowed) {
      return { ok: false, reason: `Host "${host}" is not in allowHosts` };
    }
  }

  return { ok: true, url: parsed };
}

// ============================================================
// Image Title Size Parsing & Scaling
// ============================================================

export function parseImageTitleSize(
  token: Pick<ImageTokenLike, 'title'>,
  image: Pick<MarkdownImageItem, 'width' | 'height'>,
): {
  width: number;
  height: number;
  title: string | null | undefined;
  isExplicitSize: boolean;
} {
  const title = token.title?.trim();
  const match = title ? title.match(/^(\d+%?|auto)x(\d+%?|auto)$/i) : null;
  if (!match || (match[1].toLowerCase() === 'auto' && match[2].toLowerCase() === 'auto')) {
    return {
      width: image.width,
      height: image.height,
      title: token.title,
      isExplicitSize: false,
    };
  }

  const rawW = match[1].toLowerCase();
  const rawH = match[2].toLowerCase();

  let width: number;
  let height: number;

  if (rawW === 'auto') {
    height = rawH.endsWith('%')
      ? Math.round((parseInt(rawH, 10) / 100) * image.height)
      : parseInt(rawH, 10);
    width = image.height > 0 ? Math.round((height / image.height) * image.width) : height;
  } else if (rawH === 'auto') {
    width = rawW.endsWith('%')
      ? Math.round((parseInt(rawW, 10) / 100) * image.width)
      : parseInt(rawW, 10);
    height = image.width > 0 ? Math.round((width / image.width) * image.height) : width;
  } else {
    width = rawW.endsWith('%')
      ? Math.round((parseInt(rawW, 10) / 100) * image.width)
      : parseInt(rawW, 10);
    height = rawH.endsWith('%')
      ? Math.round((parseInt(rawH, 10) / 100) * image.height)
      : parseInt(rawH, 10);
  }

  return {
    width: Math.max(1, width),
    height: Math.max(1, height),
    title: '',
    isExplicitSize: true,
  };
}

export function scaleImageToFit(
  width: number,
  height: number,
  imageDefaultSize: 'actual' | 'auto' | 'fit',
  isExplicitSize = false,
  maxWidthPx = DEFAULT_MAX_IMAGE_WIDTH_PX,
  maxHeightPx = DEFAULT_MAX_IMAGE_HEIGHT_PX,
): { width: number; height: number } {
  if (imageDefaultSize === 'actual' || isExplicitSize || width <= 0 || height <= 0) {
    return { width, height };
  }

  if (imageDefaultSize === 'auto') {
    if (width <= maxWidthPx && height <= maxHeightPx) {
      return { width, height };
    }
    const ratio = Math.min(maxWidthPx / width, maxHeightPx / height);
    return {
      width: Math.round(width * ratio),
      height: Math.round(height * ratio),
    };
  }

  // 'fit': scale so one axis touches the page bound (may upscale)
  const ratio = Math.min(maxWidthPx / width, maxHeightPx / height);
  return {
    width: Math.round(width * ratio),
    height: Math.round(height * ratio),
  };
}

// ============================================================
// Data URI & Minimal Image Dimension Sniffing (Browser + Node)
// ============================================================

export function decodeBase64ToUint8Array(b64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') {
    const buf = Buffer.from(b64, 'base64');
    return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
  }
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

/**
 * Sniff actual image format directly from file magic bytes so extensionless URLs
 * and CDN content-negotiation mismatches (e.g. WebP served on a .jpg URL) never break DOCX embedding.
 */
export function sniffImageFormat(bytes: Uint8Array): MarkdownImageType | 'webp' | 'svg' | null {
  if (!bytes || bytes.length < 4) return null;

  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    return 'png';
  }

  // JPEG: FF D8 FF
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return 'jpg';
  }

  // GIF: GIF87a / GIF89a
  if (
    bytes.length >= 6 &&
    bytes[0] === 0x47 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x38
  ) {
    return 'gif';
  }

  // BMP: BM
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
    return 'bmp';
  }

  // WebP: RIFF....WEBP
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return 'webp';
  }

  // SVG: XML or <svg tag within first 512 bytes
  try {
    const head = new TextDecoder().decode(bytes.subarray(0, Math.min(bytes.length, 512))).trimStart();
    if (/^(<\?xml[\s\S]*?)?<svg\b/i.test(head)) {
      return 'svg';
    }
  } catch {
    // Ignore decode errors on binary payloads
  }

  return null;
}

export function sniffImageDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 24) return null;
  // PNG: 89 50 4E 47 0D 0A 1A 0A, IHDR width@16, height@20 (big-endian)
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return { width: view.getUint32(16, false), height: view.getUint32(20, false) };
  }
  // GIF: GIF87a / GIF89a, width@6, height@8 (little-endian)
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return { width: view.getUint16(6, true), height: view.getUint16(8, true) };
  }
  // BMP: BM, width@18, height@22 (little-endian int32)
  if (bytes[0] === 0x42 && bytes[1] === 0x4d && bytes.length >= 26) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return {
      width: Math.abs(view.getInt32(18, true)),
      height: Math.abs(view.getInt32(22, true)),
    };
  }
  // JPEG: scan SOF0–SOF15 markers (handles 0xFF padding & standalone markers)
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2;
    while (i + 3 < bytes.length) {
      while (i < bytes.length && bytes[i] !== 0xff) i++;
      while (i < bytes.length && bytes[i] === 0xff) i++;
      if (i >= bytes.length) break;
      const marker = bytes[i++];
      // Standalone markers without length field (TEM, RST0-RST7, SOI, EOI)
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd9)) {
        if (marker === 0xd9) break;
        continue;
      }
      if (i + 1 >= bytes.length) break;
      const len = (bytes[i] << 8) | bytes[i + 1];
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        if (i + 6 < bytes.length) {
          const height = (bytes[i + 3] << 8) | bytes[i + 4];
          const width = (bytes[i + 5] << 8) | bytes[i + 6];
          if (width > 0 && height > 0) return { width, height };
        }
        break;
      }
      if (len < 2) break;
      i += len;
    }
  }
  return null;
}

/**
 * Create a tiny clean 1x1 PNG fallback (or SVG rasterized placeholder in environments without Canvas).
 */
export function createFallbackPngBytes(): Uint8Array {
  // Valid 1x1 transparent PNG
  return decodeBase64ToUint8Array(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  );
}

export function parseSvgDimensions(svgText: string): { width: number; height: number } {
  const widthMatch = svgText.match(/\bwidth\s*=\s*["']([\d.]+)/i);
  const heightMatch = svgText.match(/\bheight\s*=\s*["']([\d.]+)/i);
  if (widthMatch && heightMatch) {
    return {
      width: Math.max(16, Math.round(parseFloat(widthMatch[1]))),
      height: Math.max(16, Math.round(parseFloat(heightMatch[1]))),
    };
  }
  const viewBox = svgText.match(/\bviewBox\s*=\s*["']\s*[\d.-]+\s+[\d.-]+\s+([\d.]+)\s+([\d.]+)/i);
  if (viewBox) {
    return {
      width: Math.max(16, Math.round(parseFloat(viewBox[1]))),
      height: Math.max(16, Math.round(parseFloat(viewBox[2]))),
    };
  }
  return { width: 320, height: 180 };
}

export function parseDataUriImage(
  src: string,
  warn?: (w: PaperMdWarning) => void,
): MarkdownImageItem | null {
  const match = src.match(/^data:([^;,]+)?((?:;[^;,]+)*),(.*)$/is);
  if (!match) return null;
  const mime = (match[1] || '').toLowerCase();
  const params = (match[2] || '').toLowerCase();
  const isBase64 = params.includes(';base64');
  const payload = match[3] || '';

  const ext = getImageExtension('', mime);
  if (!ext) return null;

  if (ext === 'svg') {
    const svgText = isBase64
      ? new TextDecoder().decode(decodeBase64ToUint8Array(payload))
      : decodeURIComponent(payload);
    const dims = parseSvgDimensions(svgText);
    warn?.({
      code: 'SVG_FALLBACK',
      message: 'SVG data URI rasterized via fallback placeholder in non-canvas environment',
    });
    return {
      type: 'png',
      data: createFallbackPngBytes(),
      width: dims.width,
      height: dims.height,
    };
  }

  if (ext === 'webp') {
    return null; // Handled by browser canvas converter when in browser
  }

  const data = isBase64
    ? decodeBase64ToUint8Array(payload)
    : new TextEncoder().encode(decodeURIComponent(payload));
  const dims = sniffImageDimensions(data) ?? { width: 300, height: 200 };
  return {
    type: ext,
    data,
    width: dims.width,
    height: dims.height,
  };
}

// ============================================================
// Custom Image Adapter Wrapper
// ============================================================

export function adaptImageAdapter(adapter: MarkdownImageAdapter): ImageResolver {
  return {
    async resolve(src, alt, title, ctx) {
      if (ctx.cache?.has(src)) {
        return ctx.cache.get(src) ?? null;
      }
      try {
        const result = await adapter({ type: 'image', href: src, text: alt, title });
        ctx.cache?.set(src, result);
        return result;
      } catch (err) {
        ctx.warn?.({
          code: 'MISSING_IMAGE',
          message: `Image adapter failed for "${src}"`,
          detail: err instanceof Error ? err.message : String(err),
        });
        ctx.cache?.set(src, null);
        return null;
      }
    },
  };
}

// ============================================================
// Browser Default ImageResolver (Fetch + Canvas WebP/SVG → PNG)
// ============================================================

export async function rasterizeBlobToPngInBrowser(
  blob: Blob,
): Promise<{ data: Uint8Array; width: number; height: number } | null> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') return null;

  return new Promise((resolve) => {
    const url = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = () => {
      try {
        const width = img.naturalWidth || img.width || 320;
        const height = img.naturalHeight || img.height || 180;
        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          URL.revokeObjectURL(url);
          resolve(null);
          return;
        }
        ctx.drawImage(img, 0, 0, width, height);
        canvas.toBlob(async (pngBlob) => {
          URL.revokeObjectURL(url);
          if (!pngBlob) {
            resolve(null);
            return;
          }
          const buf = await pngBlob.arrayBuffer();
          resolve({ data: new Uint8Array(buf), width, height });
        }, 'image/png');
      } catch {
        URL.revokeObjectURL(url);
        resolve(null);
      }
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      resolve(null);
    };
    img.src = url;
  });
}

async function decodeImageDimensionsInBrowser(
  blob: Blob,
): Promise<{ width: number; height: number } | null> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') return null;
  return new Promise((resolve) => {
    const url = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = () => {
      const width = img.naturalWidth || img.width;
      const height = img.naturalHeight || img.height;
      URL.revokeObjectURL(url);
      resolve(width > 0 && height > 0 ? { width, height } : null);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      resolve(null);
    };
    img.src = url;
  });
}

/**
 * Decode any browser Blob into a DOCX-ready MarkdownImageItem, sniffing magic bytes
 * so WebP/SVG and mismatched CDN extensions are always converted cleanly.
 */
export async function decodeBlobToImageItem(
  blob: Blob,
  srcHint: string,
  mimeHint?: string | null,
): Promise<MarkdownImageItem | null> {
  const arrayBuf = await blob.arrayBuffer();
  const bytes = new Uint8Array(arrayBuf);
  const sniffedExt = sniffImageFormat(bytes);
  const headerExt = getImageExtension(srcHint, mimeHint || blob.type);
  const ext = sniffedExt ?? headerExt;

  if (!ext) {
    // Handle modern browser-decodable formats like AVIF or ICO by rasterizing via Canvas → PNG
    const candidateMime = (mimeHint || blob.type || '').toLowerCase();
    if (candidateMime.startsWith('image/')) {
      const rasterized = await rasterizeBlobToPngInBrowser(blob);
      if (rasterized) {
        return {
          type: 'png',
          data: rasterized.data,
          width: rasterized.width,
          height: rasterized.height,
        };
      }
    }
    return null;
  }

  if (ext === 'webp' || ext === 'svg') {
    const typedBlob =
      blob.type && blob.type !== 'application/octet-stream'
        ? blob
        : new Blob([bytes], { type: ext === 'svg' ? 'image/svg+xml' : 'image/webp' });
    const rasterized = await rasterizeBlobToPngInBrowser(typedBlob);
    if (rasterized) {
      return {
        type: 'png',
        data: rasterized.data,
        width: rasterized.width,
        height: rasterized.height,
      };
    }
    return null;
  }

  const dims =
    sniffImageDimensions(bytes) ??
    (await decodeImageDimensionsInBrowser(blob)) ?? { width: 300, height: 200 };

  return {
    type: ext,
    data: bytes,
    width: dims.width,
    height: dims.height,
  };
}

async function fetchWithCorsProxyFallback(
  src: string,
  signal: AbortSignal,
): Promise<Response> {
  try {
    const direct = await fetch(src, { signal, mode: 'cors' });
    if (direct.ok) return direct;
    // Retry via same-origin proxy on HTTP errors that may be referer/hotlink gated
    if (typeof window !== 'undefined' && /^https?:/i.test(window.location.protocol)) {
      const proxied = await fetch(`/api/image-proxy?url=${encodeURIComponent(src)}`, { signal });
      if (proxied.ok) return proxied;
    }
    return direct;
  } catch (err) {
    // Most external image URLs block browser fetch() via CORS — transparently fall back to /api/image-proxy
    if (typeof window !== 'undefined' && /^https?:/i.test(window.location.protocol)) {
      const proxied = await fetch(`/api/image-proxy?url=${encodeURIComponent(src)}`, { signal });
      return proxied;
    }
    throw err;
  }
}

export const browserImageResolver: ImageResolver = {
  async resolve(src, _alt, _title, ctx): Promise<MarkdownImageItem | null> {
    if (!src) return null;
    if (ctx.cache?.has(src)) return ctx.cache.get(src) ?? null;

    // Data URI (including SVG & WebP rasterization in browser)
    if (isDataUri(src)) {
      try {
        const res = await fetch(src);
        const blob = await res.blob();
        const item = await decodeBlobToImageItem(blob, '', blob.type);
        if (item) {
          ctx.cache?.set(src, item);
          return item;
        }
        const fallback = parseDataUriImage(src, ctx.warn);
        ctx.cache?.set(src, fallback);
        return fallback;
      } catch {
        const fallback = parseDataUriImage(src, ctx.warn);
        ctx.cache?.set(src, fallback);
        return fallback;
      }
    }

    if (isHttpUrl(src)) {
      const check = validateRemoteImageUrl(src, ctx.security);
      if (!check.ok) {
        ctx.warn?.({ code: 'BLOCKED_IMAGE_URL', message: check.reason, detail: src });
        ctx.cache?.set(src, null);
        return null;
      }
    } else if (src.startsWith('file:')) {
      ctx.warn?.({
        code: 'BLOCKED_IMAGE_URL',
        message: 'Blocked file:// URL',
        detail: src,
      });
      ctx.cache?.set(src, null);
      return null;
    }

    const controller = new AbortController();
    const timeoutMs = ctx.security?.timeoutMs ?? DEFAULT_IMAGE_TIMEOUT_MS;
    const timer = setTimeout(() => controller.abort(), timeoutMs);

    try {
      const response = isHttpUrl(src)
        ? await fetchWithCorsProxyFallback(src, controller.signal)
        : await fetch(src, { signal: controller.signal });

      if (!response.ok) {
        ctx.warn?.({
          code: 'MISSING_IMAGE',
          message: `Failed to fetch image (${response.status}): ${src}`,
        });
        ctx.cache?.set(src, null);
        return null;
      }

      const blob = await response.blob();
      const maxBytes = ctx.security?.maxImageBytes ?? DEFAULT_MAX_IMAGE_BYTES;
      if (blob.size > maxBytes) {
        ctx.warn?.({
          code: 'BLOCKED_IMAGE_URL',
          message: `Image exceeds maxImageBytes (${blob.size} > ${maxBytes})`,
          detail: src,
        });
        ctx.cache?.set(src, null);
        return null;
      }

      const mime = response.headers.get('content-type') || blob.type;
      const item = await decodeBlobToImageItem(blob, src, mime);
      if (!item) {
        ctx.warn?.({
          code: 'MISSING_IMAGE',
          message: `Unsupported image format for "${src}" (${mime || 'unknown'})`,
        });
        ctx.cache?.set(src, null);
        return null;
      }

      ctx.cache?.set(src, item);
      return item;
    } catch (err) {
      ctx.warn?.({
        code: 'MISSING_IMAGE',
        message: `Could not load image "${src}"`,
        detail: err instanceof Error ? err.message : String(err),
      });
      ctx.cache?.set(src, null);
      return null;
    } finally {
      clearTimeout(timer);
    }
  },
};
