/**
 * Build script for dsh-plugin-win11-explorer.
 *
 * Compiles the TypeScript sources with esbuild:
 *  - src/host.ts  -> index.js  (ESM, Node platform; cordis function plugin)
 *  - src/client.ts -> client.js (IIFE, browser platform; registers the
 *    window.__ModuleLoader__ factory; mammoth/xlsx/jszip are bundled in,
 *    React is only type-imported and resolved at runtime by the module loader)
 */
import { build } from 'esbuild'

await build({
  entryPoints: ['src/host.ts'],
  outfile: 'index.js',
  bundle: true,
  platform: 'node',
  target: 'node20',
  format: 'esm',
  legalComments: 'none',
  logLevel: 'info',
})

await build({
  entryPoints: ['src/client.ts'],
  outfile: 'client.js',
  bundle: true,
  platform: 'browser',
  target: 'es2020',
  format: 'iife',
  legalComments: 'none',
  define: { 'process.env.NODE_ENV': '"production"' },
  logLevel: 'info',
})
