import { watch as fsWatch } from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { Command } from 'commander';
import YAML from 'yaml';
import {
  MarkdownDocx,
  type MarkdownDocxOptions,
  nodeDiagramRenderer,
  PaperMdError,
  type PaperMdWarning,
  type ThemePresetName,
} from '../core/entry-node';
import { CONFIG_HELP, HELP_FOOTER, THEME_HELP } from './help-texts';

export const EXIT_OK = 0;
export const EXIT_ERROR = 1;
export const EXIT_STRICT_WARNING = 2;
export const EXIT_USAGE = 3;

interface CliFlags {
  input?: string[];
  output?: string;
  theme?: string;
  config?: string;
  preset?: ThemePresetName;
  toc?: boolean;
  pageSize?: 'A4' | 'Letter' | 'Legal' | 'A5';
  orientation?: 'portrait' | 'landscape';
  referenceDoc?: string;
  diagrams?: boolean;
  watch?: boolean;
  strict?: boolean;
  quiet?: boolean;
  deterministic?: boolean;
}

async function readStdin(): Promise<string> {
  const chunks: Buffer[] = [];
  for await (const chunk of process.stdin) {
    chunks.push(typeof chunk === 'string' ? Buffer.from(chunk) : chunk);
  }
  return Buffer.concat(chunks).toString('utf8');
}

/**
 * Simple glob matcher supporting *, **, and ? without external dependencies.
 */
function globToRegExp(pattern: string): RegExp {
  const normalized = pattern.replace(/\\/g, '/');
  let regexStr = '^';
  for (let i = 0; i < normalized.length; i++) {
    const ch = normalized[i];
    if (ch === '*') {
      if (normalized[i + 1] === '*') {
        regexStr += '.*';
        i++;
        if (normalized[i + 1] === '/') i++;
      } else {
        regexStr += '[^/]*';
      }
    } else if (ch === '?') {
      regexStr += '[^/]';
    } else if ('+.^$|()[]{}\\'.includes(ch)) {
      regexStr += `\\${ch}`;
    } else {
      regexStr += ch;
    }
  }
  regexStr += '$';
  return new RegExp(regexStr, process.platform === 'win32' ? 'i' : undefined);
}

async function walkFiles(dir: string, out: string[] = []): Promise<string[]> {
  let entries;
  try {
    entries = await fs.readdir(dir, { withFileTypes: true });
  } catch {
    return out;
  }
  for (const entry of entries) {
    if (entry.name === 'node_modules' || entry.name === '.git') continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      await walkFiles(full, out);
    } else if (entry.isFile()) {
      out.push(full);
    }
  }
  return out;
}

async function expandInputPatterns(patterns: string[]): Promise<string[]> {
  const expanded: string[] = [];
  for (const pat of patterns) {
    if (pat === '-') {
      expanded.push('-');
      continue;
    }
    if (!/[*?]/.test(pat)) {
      expanded.push(pat);
      continue;
    }
    const baseParts = pat.split(/[*?]/)[0];
    const searchRoot = baseParts.includes('/') || baseParts.includes(path.sep)
      ? path.dirname(baseParts.endsWith('/') || baseParts.endsWith('\\') ? `${baseParts}x` : baseParts)
      : '.';
    const re = globToRegExp(path.resolve(pat));
    const candidates = await walkFiles(path.resolve(searchRoot));
    const matched: string[] = [];
    for (const file of candidates) {
      if (re.test(file.replace(/\\/g, '/'))) {
        matched.push(file);
      }
    }
    matched.sort();
    expanded.push(...matched);
  }
  return expanded;
}

const AUTO_CONFIG_FILES = ['.papermd.json', '.papermd.yaml', '.papermd.yml'];

async function discoverConfigFile(cwd: string = process.cwd()): Promise<string | null> {
  for (const name of AUTO_CONFIG_FILES) {
    const candidate = path.join(cwd, name);
    try {
      const stat = await fs.stat(candidate);
      if (stat.isFile()) {
        return candidate;
      }
    } catch {
      // File does not exist; try next candidate
    }
  }
  return null;
}

async function loadConfigFile(configPath: string): Promise<MarkdownDocxOptions> {
  const content = await fs.readFile(configPath, 'utf8');
  const ext = path.extname(configPath).toLowerCase();
  if (ext === '.yaml' || ext === '.yml') {
    const parsed = YAML.parse(content);
    if (!parsed || typeof parsed !== 'object') {
      throw new Error(`YAML config file "${configPath}" did not contain an object`);
    }
    return parsed as MarkdownDocxOptions;
  }
  return JSON.parse(content) as MarkdownDocxOptions;
}

async function buildOptions(flags: CliFlags): Promise<MarkdownDocxOptions> {
  const opts: MarkdownDocxOptions = {};

  const configPath = flags.config ?? (await discoverConfigFile());
  if (configPath) {
    try {
      const loaded = await loadConfigFile(configPath);
      Object.assign(opts, loaded);
    } catch (err) {
      throw new Error(
        `Failed to load config file "${configPath}": ${err instanceof Error ? err.message : String(err)}`,
      );
    }
  }

  if (!opts.theme) opts.theme = {};

  if (flags.theme) {
    try {
      const override = JSON.parse(flags.theme);
      Object.assign(opts.theme, override);
    } catch (err) {
      throw new Error(
        `Failed to parse --theme JSON: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
  }

  if (flags.preset) opts.preset = flags.preset;
  if (flags.toc) opts.toc = true;
  if (flags.pageSize || flags.orientation) {
    opts.page = {
      ...(opts.page ?? {}),
      ...(flags.pageSize ? { size: flags.pageSize } : {}),
      ...(flags.orientation ? { orientation: flags.orientation } : {}),
    };
  }
  if (flags.diagrams === false) {
    opts.diagrams = false;
  }
  const diagramsDisabled =
    opts.diagrams === false ||
    (typeof opts.diagrams === 'object' && opts.diagrams !== null && opts.diagrams.enabled === false);
  if (!diagramsDisabled) {
    opts.diagramRenderer ??= nodeDiagramRenderer;
  }

  if (flags.strict) opts.strict = true;
  if (flags.deterministic) opts.deterministic = true;

  if (flags.referenceDoc) {
    const refBuf = await fs.readFile(flags.referenceDoc);
    opts.referenceDoc = new Uint8Array(refBuf.buffer, refBuf.byteOffset, refBuf.byteLength);
  }

  return opts;
}

function defaultOutputFor(inputPath: string): string {
  const replaced = inputPath.replace(/\.(md|markdown|mdx)$/i, '.docx');
  return replaced === inputPath ? `${inputPath}.docx` : replaced;
}

function normalizePathKey(p: string): string {
  const resolved = path.resolve(p);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function computeCommonParentDir(filePaths: string[]): string {
  if (filePaths.length === 0) return process.cwd();
  const splitDirs = filePaths.map((f) => {
    const dir = path.dirname(path.resolve(f));
    const norm = process.platform === 'win32' ? dir.toLowerCase() : dir;
    return { rawParts: dir.split(path.sep), normParts: norm.split(path.sep) };
  });

  const first = splitDirs[0];
  let commonLen = first.normParts.length;
  for (let i = 1; i < splitDirs.length; i++) {
    const cur = splitDirs[i].normParts;
    let j = 0;
    while (j < commonLen && j < cur.length && first.normParts[j] === cur[j]) {
      j++;
    }
    commonLen = j;
  }

  if (commonLen === 0) return '';
  const joined = first.rawParts.slice(0, commonLen).join(path.sep);
  if (!joined && first.rawParts[0] === '') return path.sep;
  if (/^[a-zA-Z]:$/.test(joined)) return `${joined}${path.sep}`;
  return joined;
}

function disambiguateOutputPath(candidate: string, usedKeys: Set<string>): string {
  let finalCandidate = candidate;
  let key = normalizePathKey(finalCandidate);
  if (!usedKeys.has(key)) {
    usedKeys.add(key);
    return finalCandidate;
  }
  const parsed = path.parse(candidate);
  const ext = parsed.ext || '.docx';
  let suffix = 2;
  while (usedKeys.has(key)) {
    finalCandidate = path.join(parsed.dir, `${parsed.name}-${suffix}${ext}`);
    key = normalizePathKey(finalCandidate);
    suffix++;
  }
  usedKeys.add(key);
  return finalCandidate;
}

async function isOutputDirectoryTarget(outputFlag: string | undefined, isBatch: boolean): Promise<boolean> {
  if (!outputFlag || outputFlag === '-') return false;
  if (isBatch) return true;
  if (outputFlag.endsWith('/') || outputFlag.endsWith('\\')) return true;
  try {
    const stat = await fs.stat(outputFlag);
    return stat.isDirectory();
  } catch {
    return false;
  }
}

async function buildOutputMap(inputs: string[], outputFlag: string | undefined): Promise<Map<string, string>> {
  const outMap = new Map<string, string>();
  const isBatch = inputs.length > 1;
  const outputIsDir = await isOutputDirectoryTarget(outputFlag, isBatch);
  const fileInputs = inputs.filter((f) => f !== '-');
  const commonRoot = computeCommonParentDir(fileInputs);
  const usedKeys = new Set<string>();

  for (const inFile of inputs) {
    if (inFile === '-') {
      outMap.set(inFile, outputFlag ?? '-');
      continue;
    }

    if (!outputFlag) {
      outMap.set(inFile, disambiguateOutputPath(defaultOutputFor(inFile), usedKeys));
      continue;
    }

    if (outputIsDir) {
      const resolvedDefault = defaultOutputFor(path.resolve(inFile));
      let relPath = commonRoot ? path.relative(commonRoot, resolvedDefault) : path.basename(resolvedDefault);
      if (!relPath || relPath.startsWith('..') || path.isAbsolute(relPath)) {
        relPath = path.basename(resolvedDefault);
      }
      const candidate = path.join(outputFlag, relPath);
      outMap.set(inFile, disambiguateOutputPath(candidate, usedKeys));
      continue;
    }

    outMap.set(inFile, outputFlag);
  }

  return outMap;
}

async function convertSingleFile(
  inputPath: string,
  outputPath: string,
  baseOptions: MarkdownDocxOptions,
  quiet: boolean,
  binName: string,
): Promise<void> {
  const isStdin = inputPath === '-';
  const isStdout = outputPath === '-';

  const content = isStdin ? await readStdin() : await fs.readFile(inputPath, 'utf8');
  const isEmptyInput = !content.trim();

  const fileOptions: MarkdownDocxOptions = {
    ...baseOptions,
    security: {
      ...(baseOptions.security ?? {}),
      baseDir: baseOptions.security?.baseDir ?? (isStdin ? process.cwd() : path.dirname(path.resolve(inputPath))),
    },
  };

  const converter = new MarkdownDocx(content, fileOptions);
  const buffer = await converter.toBuffer();

  const warnings: PaperMdWarning[] = [...converter.warnings];
  if (isEmptyInput && !warnings.some((w) => w.code === 'EMPTY_INPUT')) {
    warnings.push({
      code: 'EMPTY_INPUT',
      message: `Input ${isStdin ? 'stdin' : inputPath} is empty`,
    });
  }

  if (fileOptions.strict && warnings.length > 0) {
    throw new PaperMdError(
      'STRICT_WARNINGS',
      `Strict mode failed with ${warnings.length} warning(s): ${warnings.map((w) => `[${w.code}] ${w.message}`).join('; ')}`,
      warnings,
    );
  }

  if (isStdout) {
    process.stdout.write(buffer);
    return;
  }

  const ext = path.extname(outputPath);
  const finalOut = !ext ? `${outputPath}.docx` : outputPath;
  if (path.extname(finalOut).toLowerCase() !== '.docx') {
    throw new Error(
      `[${binName}] Output file must be a .docx file, but got ${path.extname(finalOut)}`,
    );
  }

  await fs.mkdir(path.dirname(path.resolve(finalOut)), { recursive: true });
  await fs.writeFile(finalOut, buffer);

  if (!quiet) {
    console.log(`[${binName}] File ${finalOut} created successfully`);
    for (const w of warnings) {
      console.warn(`[${binName}] Warning (${w.code}): ${w.message}`);
    }
  }
}

export async function runCli(argv: string[] = process.argv): Promise<void> {
  const binName = 'papermd';

  const program = new Command();
  program
    .name(binName)
    .description('PaperMD — Convert Markdown to Microsoft Word (.docx) documents')
    .version('1.0.0', '-v, --version', 'output the version number')
    .addHelpText('after', HELP_FOOTER)
    .option('-i, --input <files...>', 'input markdown file(s), glob pattern(s), or "-" for stdin')
    .option('-o, --output <path>', 'output .docx file, output directory (for batch), or "-" for stdout')
    .option('-t, --theme <json>', 'theme overrides as inline JSON (run: papermd help theme)')
    .option('-c, --config <file>', 'JSON or YAML config file (run: papermd help config)')
    .option('--preset <name>', 'built-in theme preset: default, academic, report, minimal')
    .option('--toc', 'insert native Word Table of Contents field')
    .option('--page-size <size>', 'page size: A4, Letter, Legal, A5')
    .option('--orientation <dir>', 'page orientation: portrait, landscape')
    .option('--reference-doc <file>', 'inherit styles from a .docx or .dotx reference template')
    .option('--no-diagrams', 'disable rendering fenced diagram blocks (Graphviz DOT, SVG)')
    .option('-w, --watch', 'watch input file(s) and reconvert on change')
    .option('--strict', 'fail with exit code 2 if any conversion warnings occur')
    .option('-q, --quiet', 'suppress non-error console output')
    .option('--deterministic', 'emit byte-identical output with fixed timestamps');

  program
    .command('help [topic]')
    .description('Show detailed help for theme or config options (topics: theme, config)')
    .action((topic?: string) => {
      if (!topic) {
        console.log('Available help topics:');
        console.log(`  ${binName} help theme    Theme color/size properties and defaults`);
        console.log(`  ${binName} help config   Config file structure and all option defaults`);
      } else if (topic === 'theme') {
        console.log(THEME_HELP);
      } else if (topic === 'config') {
        console.log(CONFIG_HELP);
      } else {
        process.stderr.write(`Unknown help topic: ${topic}\nAvailable topics: theme, config\n`);
        process.exit(EXIT_USAGE);
      }
    });

  program.action(async (flags: CliFlags) => {
    const rawInputs = flags.input;
    const isStdinMode = !rawInputs && !process.stdin.isTTY;
    const inputs = rawInputs ? await expandInputPatterns(rawInputs) : isStdinMode ? ['-'] : [];

    if (inputs.length === 0) {
      if (rawInputs && rawInputs.length > 0) {
        process.stderr.write(
          `Error: No files matched input pattern(s): ${rawInputs.join(', ')}\n`,
        );
        process.exit(EXIT_ERROR);
        return;
      }
      process.stderr.write('Error: Input file is required\n');
      program.help();
      process.exit(EXIT_USAGE);
      return;
    }

    const opts = await buildOptions(flags);
    const outputMap = await buildOutputMap(inputs, flags.output);

    const resolveOut = (inFile: string): string => {
      return outputMap.get(inFile) ?? defaultOutputFor(inFile);
    };

    const runAll = async () => {
      for (const inFile of inputs) {
        await convertSingleFile(inFile, resolveOut(inFile), opts, !!flags.quiet, binName);
      }
    };

    await runAll();

    if (flags.watch && !inputs.includes('-')) {
      if (!flags.quiet) {
        console.log(`[${binName}] Watching ${inputs.length} file(s) for changes...`);
      }
      const timers = new Map<string, ReturnType<typeof setTimeout>>();
      const watchedDirs = new Map<string, Map<string, string>>();

      for (const inFile of inputs) {
        const resolved = path.resolve(inFile);
        const dir = path.dirname(resolved);
        const base = path.basename(resolved);
        const baseKey = process.platform === 'win32' ? base.toLowerCase() : base;
        let dirEntries = watchedDirs.get(dir);
        if (!dirEntries) {
          dirEntries = new Map<string, string>();
          watchedDirs.set(dir, dirEntries);
        }
        dirEntries.set(baseKey, inFile);
      }

      const scheduleRebuild = (inFile: string) => {
        const prev = timers.get(inFile);
        if (prev) clearTimeout(prev);
        timers.set(
          inFile,
          setTimeout(async () => {
            try {
              await fs.access(inFile);
            } catch {
              // Transient rename/unlink step during atomic save; next event will rebuild
              return;
            }
            convertSingleFile(inFile, resolveOut(inFile), opts, !!flags.quiet, binName).catch(
              (err) => {
                process.stderr.write(
                  `[${binName}] Watch rebuild error: ${err instanceof Error ? err.message : String(err)}\n`,
                );
              },
            );
          }, 150),
        );
      };

      for (const [dir, fileMap] of watchedDirs) {
        try {
          const watcher = fsWatch(dir, (_eventType, filename) => {
            if (!filename) {
              for (const targetFile of fileMap.values()) {
                scheduleRebuild(targetFile);
              }
              return;
            }
            const nameKey =
              process.platform === 'win32' ? String(filename).toLowerCase() : String(filename);
            const matchedInFile = fileMap.get(nameKey);
            if (matchedInFile) {
              scheduleRebuild(matchedInFile);
            }
          });
          watcher.on('error', (err) => {
            process.stderr.write(
              `[${binName}] Watcher error on "${dir}": ${err instanceof Error ? err.message : String(err)}\n`,
            );
          });
        } catch (err) {
          process.stderr.write(
            `[${binName}] Failed to watch directory "${dir}": ${err instanceof Error ? err.message : String(err)}\n`,
          );
        }
      }
    }
  });

  try {
    await program.parseAsync(argv);
  } catch (err) {
    if (err instanceof PaperMdError && err.code === 'STRICT_WARNINGS') {
      process.stderr.write(`Error: ${err.message}\n`);
      process.exit(EXIT_STRICT_WARNING);
    }
    process.stderr.write(`Error: ${err instanceof Error ? err.message : String(err)}\n`);
    process.exit(EXIT_ERROR);
  }
}
