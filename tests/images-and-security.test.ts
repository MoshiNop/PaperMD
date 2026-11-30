import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  createFallbackPngBytes,
  isPrivateIpAddress,
  MarkdownDocx,
  parseImageTitleSize,
  resolveSafeLocalPath,
  scaleImageToFit,
  sniffImageFormat,
  validateDocxBuffer,
  validateRemoteImageUrl,
} from '../src/core/entry-node';

const ONE_PX_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

describe('Image Sizing, Alignment, Adapter & SVG Fallback', () => {
  it('parses explicit pixel and percentage sizes from title attribute', () => {
    const img = { width: 1000, height: 500 };
    expect(parseImageTitleSize({ title: '600x400' }, img)).toEqual({
      width: 600,
      height: 400,
      title: '',
      isExplicitSize: true,
    });
    expect(parseImageTitleSize({ title: '30%x50%' }, img)).toEqual({
      width: 300,
      height: 250,
      title: '',
      isExplicitSize: true,
    });
    expect(parseImageTitleSize({ title: '400xauto' }, img)).toEqual({
      width: 400,
      height: 200,
      title: '',
      isExplicitSize: true,
    });
    expect(parseImageTitleSize({ title: 'autox250' }, img)).toEqual({
      width: 500,
      height: 250,
      title: '',
      isExplicitSize: true,
    });
    expect(parseImageTitleSize({ title: 'A normal caption' }, img)).toEqual({
      width: 1000,
      height: 500,
      title: 'A normal caption',
      isExplicitSize: false,
    });
  });

  it('sniffs image formats from raw magic bytes and embeds reference-style & HTML img tags', async () => {
    expect(sniffImageFormat(createFallbackPngBytes())).toBe('png');
    expect(sniffImageFormat(new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10]))).toBe('jpg');
    expect(sniffImageFormat(new TextEncoder().encode('GIF89a'))).toBe('gif');
    expect(sniffImageFormat(new Uint8Array([0x42, 0x4d, 0x00, 0x00]))).toBe('bmp');
    expect(
      sniffImageFormat(new TextEncoder().encode('RIFF\x00\x00\x00\x00WEBP')),
    ).toBe('webp');
    expect(sniffImageFormat(new TextEncoder().encode('<svg width="10" height="10"></svg>'))).toBe('svg');
    expect(sniffImageFormat(new TextEncoder().encode('<!DOCTYPE html><html></html>'))).toBeNull();

    const dataUri = `data:image/png;base64,${ONE_PX_PNG_BASE64}`;
    const md = `![Ref Banner][banner]\n\n<img src="${dataUri}" alt="Html Img" width="240">\n\n[banner]: ${dataUri} "180xauto"`;
    const conv = new MarkdownDocx(md);
    const buf = await conv.toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.parts.filter((p) => p.startsWith('word/media/')).length).toBeGreaterThanOrEqual(1);
    expect(conv.warnings.filter((w) => w.code === 'MISSING_IMAGE')).toHaveLength(0);
  });

  it('scales images accurately in actual, auto, and fit modes', () => {
    expect(scaleImageToFit(1200, 600, 'actual', false, 600, 900)).toEqual({
      width: 1200,
      height: 600,
    });
    expect(scaleImageToFit(1200, 600, 'auto', false, 600, 900)).toEqual({
      width: 600,
      height: 300,
    });
    // auto never upscales small images
    expect(scaleImageToFit(200, 100, 'auto', false, 600, 900)).toEqual({
      width: 200,
      height: 100,
    });
    // fit scales up small images to reach page bound
    expect(scaleImageToFit(200, 100, 'fit', false, 600, 900)).toEqual({
      width: 600,
      height: 300,
    });
  });

  it('embeds images via custom imageAdapter, respects ignoreImage, alignment, and SVG data URI fallback', async () => {
    const pngBytes = createFallbackPngBytes();
    const md = `![Custom Logo](custom://logo.png "120x80")`;

    const withImg = new MarkdownDocx(md, {
      theme: { imageHorizontalAlign: 'center', imageDefaultSize: 'auto' },
      imageAdapter: async () => ({
        type: 'png',
        data: pngBytes,
        width: 400,
        height: 400,
      }),
    });
    const buf = await withImg.toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.parts.some((p) => p.startsWith('word/media/'))).toBe(true);
    expect(val.documentXml).toContain('w:jc w:val="center"');

    const ignored = new MarkdownDocx(md, { ignoreImage: true });
    const bufIgnored = await ignored.toBuffer();
    const valIgnored = await validateDocxBuffer(bufIgnored);
    expect(valIgnored.parts.some((p) => p.startsWith('word/media/'))).toBe(false);

    // SVG data URI fallback emits warning and still embeds valid PNG
    const svgUri = `data:image/svg+xml;utf8,${encodeURIComponent('<svg width="200" height="100"></svg>')}`;
    const svgConv = new MarkdownDocx(`![Diagram](${svgUri})`);
    const svgBuf = await svgConv.toBuffer();
    const svgVal = await validateDocxBuffer(svgBuf);
    expect(svgVal.valid).toBe(true);
    expect(svgConv.warnings.some((w) => w.code === 'SVG_FALLBACK')).toBe(true);
  });

  it('loads local images within baseDir and blocks path traversal outside baseDir', async () => {
    const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'papermd-img-'));
    const imgPath = path.join(tmpDir, 'dot.png');
    await fs.writeFile(imgPath, Buffer.from(ONE_PX_PNG_BASE64, 'base64'));

    const okConv = new MarkdownDocx(`![Local](dot.png)`, {
      security: { baseDir: tmpDir },
    });
    const okBuf = await okConv.toBuffer();
    const okVal = await validateDocxBuffer(okBuf);
    expect(okVal.valid).toBe(true);
    expect(okVal.parts.some((p) => p.startsWith('word/media/'))).toBe(true);

    const traversalCheck = resolveSafeLocalPath('../../etc/passwd', tmpDir);
    expect(traversalCheck.ok).toBe(false);

    const blockedConv = new MarkdownDocx(`![Escape](../secret.png)`, {
      security: { baseDir: tmpDir },
    });
    await blockedConv.toBuffer();
    expect(blockedConv.warnings.some((w) => w.code === 'PATH_TRAVERSAL_BLOCKED')).toBe(true);

    await fs.rm(tmpDir, { recursive: true, force: true });
  });
});

describe('Security Controls & Fuzz Resilience', () => {
  it('blocks private IP ranges, loopback, cloud metadata, and file:// URLs by default', () => {
    expect(isPrivateIpAddress('127.0.0.1')).toBe(true);
    expect(isPrivateIpAddress('10.0.0.5')).toBe(true);
    expect(isPrivateIpAddress('172.16.4.1')).toBe(true);
    expect(isPrivateIpAddress('192.168.1.1')).toBe(true);
    expect(isPrivateIpAddress('169.254.169.254')).toBe(true);
    expect(isPrivateIpAddress('localhost')).toBe(true);
    expect(isPrivateIpAddress('::1')).toBe(true);
    expect(isPrivateIpAddress('fe80::1')).toBe(true);
    expect(isPrivateIpAddress('93.184.216.34')).toBe(false);

    expect(validateRemoteImageUrl('http://169.254.169.254/latest/meta-data/').ok).toBe(false);
    expect(validateRemoteImageUrl('file:///etc/passwd').ok).toBe(false);
    expect(validateRemoteImageUrl('https://evil.example/a.png', { denyHosts: ['evil.example'] }).ok).toBe(false);
    expect(validateRemoteImageUrl('https://other.example/a.png', { allowHosts: ['cdn.example.com'] }).ok).toBe(false);
    expect(validateRemoteImageUrl('https://cdn.example.com/a.png', { allowHosts: ['cdn.example.com'] }).ok).toBe(true);
  });

  it('sanitizes dangerous raw HTML (<script>, <iframe>) with warnings and never executes', async () => {
    const conv = new MarkdownDocx(
      `Safe text <script>alert(1)</script> and <iframe src="http://evil"></iframe> done.`,
    );
    const buf = await conv.toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
    expect(val.documentXml).not.toContain('<script>');
    expect(val.documentXml).not.toContain('<iframe');
    expect(conv.warnings.some((w) => w.code === 'UNSUPPORTED_HTML')).toBe(true);
  });

  it('survives fuzz inputs: deeply nested lists/quotes, malformed syntax, and pathological tables', async () => {
    const deepQuotes = `${'> '.repeat(40)}Deep quote\n\n`;
    const deepLists = Array.from({ length: 15 }, (_, i) => `${'  '.repeat(i)}- Level ${i}`).join('\n');
    const weirdTable = `| A | B |\n|---|---|\n| 1 | 2 | 3 | 4 |\n| only one |\n`;
    const unclosed = `**unclosed bold _and italic \`and code\n\n$$ \\frac{1}{ $$\n`;

    const buf = await new MarkdownDocx(
      `${deepQuotes}\n${deepLists}\n\n${weirdTable}\n\n${unclosed}`,
    ).toBuffer();
    const val = await validateDocxBuffer(buf);
    expect(val.valid).toBe(true);
  });
});
