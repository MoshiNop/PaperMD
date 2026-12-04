import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getDiagramCacheKey } from '../src/core/diagrams-browser';
import type { MarkdownDocxOptions } from '../src/core/types';
import { PLAYGROUND_SAMPLES } from '../src/data/samples';
import {
  computeOnboardingFingerprint,
  type OnboardingManifest,
} from '../src/utils/onboardingCache';

describe('onboarding pre-baked DOCX & cache helpers', () => {
  const sample = PLAYGROUND_SAMPLES[0];
  const defaultOptions: MarkdownDocxOptions = {
    preset: sample.preset,
    gfm: true,
    math: { engine: 'katex', libreOfficeCompat: false },
    ...(sample.options ?? {}),
  };

  it('produces a stable fingerprint that changes when markdown or options change', () => {
    const fp1 = computeOnboardingFingerprint(sample.markdown, defaultOptions);
    const fp2 = computeOnboardingFingerprint(sample.markdown, { ...defaultOptions });
    expect(fp1).toBe(fp2);
    expect(fp1).toMatch(/^[0-9a-f]{8}$/);

    const fpDiffMd = computeOnboardingFingerprint(`${sample.markdown}\n`, defaultOptions);
    expect(fp1).not.toBe(fpDiffMd);

    const fpDiffOpt = computeOnboardingFingerprint(sample.markdown, {
      ...defaultOptions,
      preset: 'academic',
    });
    expect(fp1).not.toBe(fpDiffOpt);
  });

  it('keeps public/samples/onboarding.docx and manifest in sync with default showcase', async () => {
    const manifestPath = path.resolve(process.cwd(), 'public/samples/onboarding-manifest.json');
    const docxPath = path.resolve(process.cwd(), 'public/samples/onboarding.docx');

    expect(fs.existsSync(manifestPath)).toBe(true);

    const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8')) as OnboardingManifest;
    const expectedFp = computeOnboardingFingerprint(sample.markdown, defaultOptions);
    expect(manifest.fingerprint).toBe(expectedFp);
    expect(manifest.diagrams).toHaveLength(8);
    expect(manifest.images).toHaveLength(2);

    if (fs.existsSync(docxPath)) {
      const docxBytes = fs.readFileSync(docxPath);
      expect(docxBytes[0]).toBe(0x50);
      expect(docxBytes[1]).toBe(0x4b);

      const zip = await JSZip.loadAsync(docxBytes);
      for (const d of manifest.diagrams) {
        expect(zip.file(d.mediaPath)).toBeTruthy();
      }
      for (const img of manifest.images) {
        expect(zip.file(img.mediaPath)).toBeTruthy();
      }
    }
  });

  it('computes deterministic diagram cache keys', () => {
    const k1 = getDiagramCacheKey('graph LR\n A-->B', 'mermaid', { theme: 'default', scale: 2 });
    const k2 = getDiagramCacheKey('  graph LR\n A-->B  ', 'mermaid', {
      theme: 'default',
      scale: 2,
    });
    const k3 = getDiagramCacheKey('graph LR\n A-->B', 'mermaid', { theme: 'dark', scale: 2 });
    expect(k1).toBe(k2);
    expect(k1).not.toBe(k3);
  });
});
