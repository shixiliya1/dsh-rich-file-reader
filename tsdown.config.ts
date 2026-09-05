import { defineConfig } from 'tsdown'

/**
 * DSH loads browser plugins through its CommonJS-style module table, not an
 * ESM import map. Keep the shared React instance external and wrap this
 * package's client entry in the loader's factory protocol.
 */
export default defineConfig({
  entry: { client: 'src/client/index.ts' },
  outDir: 'lib',
  format: 'cjs',
  platform: 'browser',
  target: 'es2022',
  dts: false,
  sourcemap: true,
  clean: false,
  deps: {
    neverBundle: ['react'],
    alwaysBundle: (id) => (id === 'react' || id.startsWith('@deepseek-ai/')) ? undefined : true,
  },
  outputOptions: {
    entryFileNames: 'client.js',
    banner: 'window.__ModuleLoader__.load({ id: "dsh-rich-file-reader", factory: (require) => {',
    footer: 'return module.exports; } });',
    intro: 'var module = { exports: {} }; var exports = module.exports;',
  },
})
