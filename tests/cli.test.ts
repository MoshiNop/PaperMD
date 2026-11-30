import { execFileSync, execSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { validateDocxBuffer } from '../src/core/entry-node';

describe('PaperMD CLI', () => {
  let tmpDir: string;
  let inputFile: string;
  let outputFile: string;

  beforeEach(() => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'papermd-cli-'));
    inputFile = path.join(tmpDir, 'sample.md');
    outputFile = path.join(tmpDir, 'sample.docx');
    fs.writeFileSync(inputFile, '# CLI Test Heading\n\nBody text for CLI verification.');
  });

  afterEach(() => {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('converts markdown via papermd CLI with default and explicit output naming', async () => {
    execFileSync('node', ['bin/papermd.mjs', '-i', inputFile]);
    expect(fs.existsSync(outputFile)).toBe(true);
    const val = await validateDocxBuffer(fs.readFileSync(outputFile));
    expect(val.valid).toBe(true);

    const customOut = path.join(tmpDir, 'custom.docx');
    execFileSync('node', ['bin/papermd.mjs', '-i', inputFile, '-o', customOut]);
    expect(fs.existsSync(customOut)).toBe(true);
  });

  it('supports --theme inline JSON, --config JSON & YAML, and --theme overriding --config', async () => {
    const jsonCfg = path.join(tmpDir, 'cfg.json');
    fs.writeFileSync(
      jsonCfg,
      JSON.stringify({ theme: { heading1: '112233', bodySize: 14 } }),
    );
    execFileSync('node', [
      'bin/papermd.mjs',
      '-i',
      inputFile,
      '-o',
      outputFile,
      '-c',
      jsonCfg,
      '-t',
      '{"heading1":"AABBCC"}',
    ]);
    const val = await validateDocxBuffer(fs.readFileSync(outputFile));
    expect(val.valid).toBe(true);
    expect(val.stylesXml).toContain('AABBCC');
    expect(val.stylesXml).not.toContain('112233');

    // YAML config support
    const yamlCfg = path.join(tmpDir, 'cfg.yaml');
    fs.writeFileSync(yamlCfg, 'preset: academic\ntoc: true\ntheme:\n  heading1: "334455"\n');
    const yamlOut = path.join(tmpDir, 'yaml.docx');
    execFileSync('node', ['bin/papermd.mjs', '-i', inputFile, '-o', yamlOut, '-c', yamlCfg]);
    const yamlVal = await validateDocxBuffer(fs.readFileSync(yamlOut));
    expect(yamlVal.valid).toBe(true);
    expect(yamlVal.hasTocField).toBe(true);
    expect(yamlVal.stylesXml).toContain('334455');
  });

  it('prints help theme, help config, and exits non-zero on unknown help topic', () => {
    const themeHelp = execFileSync('node', ['bin/papermd.mjs', 'help', 'theme'], {
      encoding: 'utf8',
    });
    expect(themeHelp).toContain('heading1');
    expect(themeHelp).toContain('2F5597');
    expect(themeHelp).toContain('bodySize');
    expect(themeHelp).toContain('linkUnderline');
    expect(themeHelp).toContain('bodyFont');
    expect(themeHelp).toContain('sample-config.json');

    const configHelp = execFileSync('node', ['bin/papermd.mjs', 'help', 'config'], {
      encoding: 'utf8',
    });
    expect(configHelp).toContain('ignoreImage');
    expect(configHelp).toContain('ignoreFootnote');
    expect(configHelp).toContain('math.engine');
    expect(configHelp).toContain('libreOfficeCompat');

    expect(() =>
      execFileSync('node', ['bin/papermd.mjs', 'help', 'nope'], { stdio: 'pipe' }),
    ).toThrow();
  });

  it('supports stdin/stdout piping, batch conversion, --deterministic, and --strict exit code 2', async () => {
    // Stdin -> stdout
    const stdoutBuf = execSync('node bin/papermd.mjs -i - -o - --deterministic', {
      input: '# Piped Heading\n\nPiped paragraph.',
    });
    const valPipe = await validateDocxBuffer(stdoutBuf);
    expect(valPipe.valid).toBe(true);

    // Batch multiple files to output dir
    const file2 = path.join(tmpDir, 'second.md');
    fs.writeFileSync(file2, '# Second Doc\n\nContent.');
    const batchDir = path.join(tmpDir, 'out-batch');
    execFileSync('node', ['bin/papermd.mjs', '-i', inputFile, file2, '-o', batchDir, '--quiet']);
    expect(fs.existsSync(path.join(batchDir, 'sample.docx'))).toBe(true);
    expect(fs.existsSync(path.join(batchDir, 'second.docx'))).toBe(true);

    // Strict mode fails with exit code 2 on warning
    const warnFile = path.join(tmpDir, 'warn.md');
    fs.writeFileSync(warnFile, 'Bad html <script>alert(1)</script>');
    let exitCode = 0;
    try {
      execFileSync('node', ['bin/papermd.mjs', '-i', warnFile, '-o', outputFile, '--strict'], {
        stdio: 'pipe',
      });
    } catch (err: unknown) {
      exitCode = (err as { status?: number }).status ?? 1;
    }
    expect(exitCode).toBe(2);
  });
});
