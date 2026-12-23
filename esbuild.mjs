import { build, context } from 'esbuild';

const production = process.argv.includes('--production');
const watch = process.argv.includes('--watch');

/** @type {import('esbuild').BuildOptions} */
const extensionOptions = {
  entryPoints: ['src/extension.ts'],
  outfile: 'dist/extension.js',
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node18',
  external: ['vscode'],
  sourcemap: production ? false : 'inline',
  minify: production,
  logLevel: 'info',
};

/** @type {import('esbuild').BuildOptions} */
const webviewOptions = {
  entryPoints: ['webview/main.ts'],
  outdir: 'dist',
  entryNames: 'webview',
  bundle: true,
  platform: 'browser',
  format: 'iife',
  target: 'chrome108',
  sourcemap: production ? false : 'inline',
  minify: production,
  logLevel: 'info',
};

if (watch) {
  const extensionCtx = await context(extensionOptions);
  const webviewCtx = await context(webviewOptions);
  await Promise.all([extensionCtx.watch(), webviewCtx.watch()]);
  console.log('[watch] watching extension + webview...');
} else {
  await Promise.all([build(extensionOptions), build(webviewOptions)]);
  if (production) {
    console.log('[build] production bundles written to dist/');
  }
}
