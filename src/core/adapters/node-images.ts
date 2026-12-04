import { lookup as dnsLookupCallback, type LookupOptions } from 'node:dns';
import dns from 'node:dns/promises';
import fs from 'node:fs/promises';
import http from 'node:http';
import https from 'node:https';
import net from 'node:net';
import path from 'node:path';
import { imageSize } from 'image-size';
import {
  createFallbackPngBytes,
  DEFAULT_IMAGE_TIMEOUT_MS,
  DEFAULT_MAX_IMAGE_BYTES,
  DEFAULT_MAX_REDIRECTS,
  getImageExtension,
  isDataUri,
  isHttpUrl,
  isPrivateIpAddress,
  parseDataUriImage,
  parseSvgDimensions,
  sniffImageDimensions,
  sniffImageFormat,
  validateRemoteImageUrl,
} from '../images';
import type {
  ImageResolver,
  ImageResolverContext,
  MarkdownImageItem,
  SecurityOptions,
} from '../types';

/**
 * Resolve a local path confined inside `baseDir`, preventing `../` path traversal.
 */
export function resolveSafeLocalPath(
  src: string,
  baseDir?: string,
): { ok: true; fullPath: string } | { ok: false; reason: string } {
  if (!baseDir) {
    return { ok: true, fullPath: path.resolve(src) };
  }
  const resolvedBase = path.resolve(baseDir);
  const resolvedTarget = path.resolve(resolvedBase, src);
  const relative = path.relative(resolvedBase, resolvedTarget);
  if (relative.startsWith('..') || path.isAbsolute(relative)) {
    return {
      ok: false,
      reason: `Blocked path traversal outside baseDir "${resolvedBase}": ${src}`,
    };
  }
  return { ok: true, fullPath: resolvedTarget };
}

async function assertResolvedHostSafe(
  hostname: string,
  security?: SecurityOptions,
): Promise<{ ok: true } | { ok: false; reason: string }> {
  const blockPrivate = security?.blockPrivateIps ?? true;
  if (!blockPrivate) return { ok: true };

  const cleanHost = hostname.replace(/^\[|\]$/g, '');
  if (isPrivateIpAddress(cleanHost)) {
    return { ok: false, reason: `Blocked private IP/host "${hostname}" (SSRF protection)` };
  }

  if (net.isIP(cleanHost) !== 0) {
    return { ok: true };
  }

  try {
    const records = await dns.lookup(cleanHost, { all: true });
    if (!records || records.length === 0) {
      return {
        ok: false,
        reason: `DNS lookup returned no addresses for "${hostname}"`,
      };
    }
    for (const rec of records) {
      if (isPrivateIpAddress(rec.address)) {
        return {
          ok: false,
          reason: `Host "${hostname}" resolved to private IP "${rec.address}" (SSRF protection)`,
        };
      }
    }
  } catch (err) {
    return {
      ok: false,
      reason: `DNS lookup failed for "${hostname}": ${err instanceof Error ? err.message : String(err)}`,
    };
  }
  return { ok: true };
}

function createSafeLookup(): http.RequestOptions['lookup'] {
  return (hostname, options, callback) => {
    const optsObj: LookupOptions =
      typeof options === 'number' ? { family: options } : (options ?? {});
    dnsLookupCallback(hostname, { ...optsObj, all: true }, (err, addresses) => {
      if (err) {
        callback(err, '' as never);
        return;
      }
      const list = Array.isArray(addresses) ? addresses : [];
      if (list.length === 0) {
        callback(new Error(`DNS lookup returned no addresses for "${hostname}"`), '' as never);
        return;
      }
      for (const entry of list) {
        if (isPrivateIpAddress(entry.address)) {
          callback(
            new Error(
              `Host "${hostname}" resolved to private IP "${entry.address}" (SSRF protection)`,
            ),
            '' as never,
          );
          return;
        }
      }
      if (optsObj.all) {
        callback(null, list as never);
      } else {
        callback(null, list[0].address, list[0].family);
      }
    });
  };
}

export async function fetchRemoteBufferSecure(
  rawUrl: string,
  security?: SecurityOptions,
  redirectCount = 0,
): Promise<{ buffer: Buffer; contentType?: string }> {
  const maxRedirects = security?.maxRedirects ?? DEFAULT_MAX_REDIRECTS;
  if (redirectCount > maxRedirects) {
    throw new Error(`Exceeded maximum redirects (${maxRedirects})`);
  }

  const check = validateRemoteImageUrl(rawUrl, security);
  if (!check.ok) {
    throw new Error(check.reason);
  }

  const dnsCheck = await assertResolvedHostSafe(check.url.hostname, security);
  if (!dnsCheck.ok) {
    throw new Error(dnsCheck.reason);
  }

  const blockPrivate = security?.blockPrivateIps ?? true;
  const cleanHost = check.url.hostname.replace(/^\[|\]$/g, '');
  const timeoutMs = security?.timeoutMs ?? DEFAULT_IMAGE_TIMEOUT_MS;
  const maxBytes = security?.maxImageBytes ?? DEFAULT_MAX_IMAGE_BYTES;

  return new Promise((resolve, reject) => {
    const client = check.url.protocol === 'https:' ? https : http;
    const req = client.get(
      check.url.toString(),
      {
        timeout: timeoutMs,
        lookup: blockPrivate && net.isIP(cleanHost) === 0 ? createSafeLookup() : undefined,
        headers: {
          'User-Agent': 'PaperMD/1.0',
          Accept: 'image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml,*/*;q=0.5',
        },
      },
      (res) => {
        const status = res.statusCode ?? 0;

        if (status >= 300 && status < 400 && res.headers.location) {
          res.resume();
          const nextUrl = new URL(res.headers.location, check.url).toString();
          fetchRemoteBufferSecure(nextUrl, security, redirectCount + 1).then(resolve, reject);
          return;
        }

        if (status < 200 || status >= 300) {
          res.resume();
          reject(new Error(`HTTP ${status} fetching ${rawUrl}`));
          return;
        }

        const chunks: Buffer[] = [];
        let totalBytes = 0;

        res.on('data', (chunk: Buffer) => {
          totalBytes += chunk.length;
          if (totalBytes > maxBytes) {
            req.destroy();
            reject(new Error(`Image exceeds maxImageBytes (${maxBytes})`));
            return;
          }
          chunks.push(chunk);
        });

        res.on('end', () => {
          resolve({
            buffer: Buffer.concat(chunks),
            contentType: res.headers['content-type'],
          });
        });

        res.on('error', reject);
      },
    );

    req.on('timeout', () => {
      req.destroy();
      reject(new Error(`Image fetch timed out after ${timeoutMs}ms`));
    });
    req.on('error', reject);
  });
}

export const nodeImageResolver: ImageResolver = {
  async resolve(
    src: string,
    _alt: string,
    _title: string | null | undefined,
    ctx: ImageResolverContext,
  ): Promise<MarkdownImageItem | null> {
    if (!src) return null;
    if (ctx.cache?.has(src)) return ctx.cache.get(src) ?? null;

    // Data URI
    if (isDataUri(src)) {
      const item = parseDataUriImage(src, ctx.warn);
      ctx.cache?.set(src, item);
      return item;
    }

    // Block file:// explicitly
    if (/^file:/i.test(src.trim())) {
      ctx.warn?.({
        code: 'BLOCKED_IMAGE_URL',
        message: `Blocked file:// URL: ${src}`,
      });
      ctx.cache?.set(src, null);
      return null;
    }

    try {
      let buffer: Buffer;
      let contentType: string | undefined;

      let extHintSrc = src;

      if (isHttpUrl(src)) {
        const fetched = await fetchRemoteBufferSecure(src, ctx.security);
        buffer = fetched.buffer;
        contentType = fetched.contentType;
      } else {
        if (ctx.security?.allowLocalFiles === false) {
          ctx.warn?.({
            code: 'BLOCKED_IMAGE_URL',
            message: `Local image loading disabled: ${src}`,
          });
          ctx.cache?.set(src, null);
          return null;
        }
        const strippedLocalSrc = src.split('#')[0].split('?')[0];
        let decodedLocalSrc = strippedLocalSrc;
        try {
          decodedLocalSrc = decodeURIComponent(strippedLocalSrc);
        } catch {
          decodedLocalSrc = strippedLocalSrc;
        }
        extHintSrc = decodedLocalSrc;
        const safe = resolveSafeLocalPath(decodedLocalSrc, ctx.security?.baseDir ?? ctx.baseDir);
        if (!safe.ok) {
          ctx.warn?.({
            code: 'PATH_TRAVERSAL_BLOCKED',
            message: safe.reason,
            detail: src,
          });
          ctx.cache?.set(src, null);
          return null;
        }
        const stat = await fs.stat(safe.fullPath);
        const maxBytes = ctx.security?.maxImageBytes ?? DEFAULT_MAX_IMAGE_BYTES;
        if (stat.size > maxBytes) {
          ctx.warn?.({
            code: 'BLOCKED_IMAGE_URL',
            message: `Local image exceeds maxImageBytes (${stat.size} > ${maxBytes})`,
            detail: src,
          });
          ctx.cache?.set(src, null);
          return null;
        }
        buffer = await fs.readFile(safe.fullPath);
      }

      const rawBytes = new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
      const sniffedExt = sniffImageFormat(rawBytes);
      const ext = sniffedExt ?? getImageExtension(extHintSrc, contentType);

      if (ext === 'svg') {
        const svgText = buffer.toString('utf8');
        const dims = parseSvgDimensions(svgText);
        const svgBytes = /<svg\b[^>]*\bxmlns=/i.test(svgText)
          ? rawBytes
          : new TextEncoder().encode(
              svgText.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"'),
            );
        const item: MarkdownImageItem = {
          type: 'svg',
          data: svgBytes,
          fallbackPng: createFallbackPngBytes(),
          width: dims.width,
          height: dims.height,
        };
        ctx.cache?.set(src, item);
        return item;
      }

      let width = 0;
      let height = 0;
      let detectedType: string | undefined = ext ?? undefined;

      try {
        const info = imageSize(buffer);
        width = info.width ?? 0;
        height = info.height ?? 0;
        if (info.type) detectedType = info.type;
      } catch {
        const sniffed = sniffImageDimensions(rawBytes);
        if (sniffed) {
          width = sniffed.width;
          height = sniffed.height;
        }
      }

      const finalExt = sniffedExt ?? getImageExtension(extHintSrc, detectedType || contentType);
      if (!finalExt || finalExt === 'webp' || finalExt === 'svg') {
        ctx.warn?.({
          code: 'MISSING_IMAGE',
          message: `Unsupported image type "${finalExt || 'unknown'}" for "${src}"`,
        });
        ctx.cache?.set(src, null);
        return null;
      }

      const item: MarkdownImageItem = {
        type: finalExt,
        data: new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength),
        width: width || 300,
        height: height || 200,
      };
      ctx.cache?.set(src, item);
      return item;
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      const isSecurityBlock =
        msg.includes('Blocked') ||
        msg.includes('SSRF') ||
        msg.includes('maxImageBytes') ||
        msg.includes('allowHosts') ||
        msg.includes('denyHosts');
      ctx.warn?.({
        code: isSecurityBlock ? 'BLOCKED_IMAGE_URL' : 'MISSING_IMAGE',
        message: msg,
        detail: src,
      });
      ctx.cache?.set(src, null);
      return null;
    }
  },
};
