import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');
const DIST_DIR = path.join(ROOT, 'dist');

fs.mkdirSync(DIST_DIR, { recursive: true });

// 1. Bundle frontend JS + CSS
const jsResult = await esbuild.build({
  entryPoints: [path.join(ROOT, 'src', 'app', 'main.js')],
  bundle: true,
  write: false,
  format: 'iife',
  platform: 'browser',
  target: ['es2022'],
  minify: true,
});

const cssResult = await esbuild.build({
  entryPoints: [path.join(ROOT, 'src', 'app', 'styles.css')],
  bundle: true,
  write: false,
  minify: true,
});

const jsCode = jsResult.outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
const cssCode = cssResult.outputFiles[0].text.replace(/<\/style/gi, '<\\/style');

const templateHtml = fs.readFileSync(path.join(ROOT, 'src', 'app', 'index.html'), 'utf-8');
const finalHtml = templateHtml
  .replace('/*__INLINE_CSS__*/', () => cssCode)
  .replace('/*__INLINE_JS__*/', () => jsCode);

const appHtmlOut = path.join(DIST_DIR, 'app.html');
fs.writeFileSync(appHtmlOut, finalHtml, 'utf-8');

// 2. Bundle / copy server to dist/server.mjs with external node_modules
await esbuild.build({
  entryPoints: [path.join(ROOT, 'src', 'server.mjs')],
  outfile: path.join(DIST_DIR, 'server.mjs'),
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: ['node20'],
  packages: 'external',
  minify: false,
});

// 3. Sanity assertions
const sizeBytes = fs.statSync(appHtmlOut).size;
if (sizeBytes === 0 || sizeBytes > 5 * 1024 * 1024) {
  throw new Error(`Unexpected dist/app.html size: ${sizeBytes} bytes`);
}
if (/<script[^>]+src\s*=|<link[^>]+href\s*=/i.test(finalHtml)) {
  throw new Error('CSP violation: external <script src> or <link href> detected in dist/app.html');
}

console.log(`Built dist/app.html (${(sizeBytes / 1024).toFixed(1)} KB) and dist/server.mjs`);
