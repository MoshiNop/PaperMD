import { defineConfig } from 'tsup';

export default defineConfig([
  {
    entry: {
      'entry-node': 'src/core/entry-node.ts',
      'entry-browser': 'src/core/entry-browser.ts',
      index: 'src/core/index.ts',
    },
    outDir: 'dist-lib',
    format: ['esm', 'cjs'],
    outExtension({ format }) {
      return { js: format === 'esm' ? '.mjs' : '.cjs' };
    },
    dts: false,
    clean: true,
    sourcemap: true,
    splitting: false,
    treeshake: true,
    external: ['mermaid', '@viz-js/viz'],
    target: 'es2022',
  },
  {
    entry: {
      cli: 'src/cli/index.ts',
    },
    outDir: 'dist-lib',
    format: ['esm'],
    outExtension() {
      return { js: '.mjs' };
    },
    dts: false,
    clean: false,
    sourcemap: false,
    splitting: false,
    target: 'node20',
    platform: 'node',
  },
]);
