import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync, spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

// 1. Build dist/app.html and dist/server.mjs and check CSP assertions
execFileSync(process.execPath, [path.join(ROOT, 'scripts', 'build.mjs')], {
  cwd: ROOT,
  stdio: 'inherit',
});

const appHtml = fs.readFileSync(path.join(ROOT, 'dist', 'app.html'), 'utf-8');
assert.ok(appHtml.length > 10000, 'dist/app.html should be non-empty');
assert.equal(
  /<script[^>]+src\s*=|<link[^>]+href\s*=/i.test(appHtml),
  false,
  'dist/app.html must not contain external script/link tags',
);
assert.ok(fs.existsSync(path.join(ROOT, 'dist', 'server.mjs')), 'dist/server.mjs should exist');

// 2. Smoke-test MCP server over stdio JSON-RPC
const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'doc-preview-smoke-'));
const docsDir = path.join(tmpDir, 'docs');
const dataDir = path.join(tmpDir, 'data');
fs.mkdirSync(docsDir, { recursive: true });
fs.mkdirSync(dataDir, { recursive: true });

const docxPath = path.join(docsDir, 'report.docx');
const mdPath = path.join(docsDir, 'report.md');
const txtPath = path.join(docsDir, 'notes.txt');
const lockPath = path.join(docsDir, '~$report.docx');

fs.writeFileSync(docxPath, Buffer.from('PK\x03\x04minimal-docx-fixture-bytes'));
fs.writeFileSync(mdPath, '# Report\n\nSmoke test companion fixture.\n', 'utf-8');
fs.writeFileSync(txtPath, 'Additional folder file\n', 'utf-8');
fs.writeFileSync(lockPath, 'office-lock', 'utf-8');

const serverProc = spawn(
  process.execPath,
  [path.join(ROOT, 'dist', 'server.mjs'), `--data-dir=${dataDir}`],
  { stdio: ['pipe', 'pipe', 'pipe'] },
);

let buffer = '';
const lineWaiters = [];
let stderrLog = '';

serverProc.stderr.on('data', (chunk) => {
  stderrLog += chunk.toString('utf-8');
});

serverProc.stdout.on('data', (chunk) => {
  buffer += chunk.toString('utf-8');
  while (true) {
    const idx = buffer.indexOf('\n');
    if (idx === -1) break;
    const line = buffer.slice(0, idx).trim();
    buffer = buffer.slice(idx + 1);
    if (!line) continue;
    const resolve = lineWaiters.shift();
    if (resolve) resolve(JSON.parse(line));
  }
});

function send(msg) {
  serverProc.stdin.write(`${JSON.stringify(msg)}\n`);
}

function nextMessage() {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      reject(new Error(`Timed out waiting for MCP server response. stderr=${stderrLog}`));
    }, 10000);
    lineWaiters.push((parsed) => {
      clearTimeout(timer);
      resolve(parsed);
    });
  });
}

try {
  send({
    jsonrpc: '2.0',
    id: 1,
    method: 'initialize',
    params: {
      protocolVersion: '2024-11-05',
      capabilities: {},
      clientInfo: { name: 'ci-smoke-test', version: '1.0.0' },
    },
  });
  const initRes = await nextMessage();
  assert.equal(initRes.result?.serverInfo?.version, '1.2.0');

  send({ jsonrpc: '2.0', method: 'notifications/initialized', params: {} });

  // Preview ONLY report.md and assert report.docx is auto-discovered
  send({
    jsonrpc: '2.0',
    id: 2,
    method: 'tools/call',
    params: { name: 'preview_document', arguments: { path: mdPath } },
  });
  const previewRes = await nextMessage();
  const previewSc = previewRes.result?.structuredContent;
  assert.ok(previewSc, 'preview_document must return structuredContent');
  assert.ok(
    previewSc.companions.some((c) => c.path === docxPath),
    'companions must auto-discover report.docx',
  );
  assert.ok(
    previewSc.tabs.some((t) => t.path === mdPath) &&
      previewSc.tabs.some((t) => t.path === docxPath),
    'tabs must include both report.md and auto-discovered report.docx',
  );
  assert.equal(
    previewSc.folderDocs.some((f) => f.name.startsWith('~$')),
    false,
    'folderDocs must exclude Office ~$ lock files',
  );

  // Load report.docx via app_load_document
  send({
    jsonrpc: '2.0',
    id: 3,
    method: 'tools/call',
    params: { name: 'app_load_document', arguments: { path: docxPath } },
  });
  const loadRes = await nextMessage();
  const loadSc = loadRes.result?.structuredContent;
  assert.equal(loadSc.docType, 'docx');
  assert.ok(loadSc.base64 && loadSc.base64.length > 10, 'docx base64 payload should be present');
  assert.ok(
    loadSc.companions.some((c) => c.path === mdPath),
    'loading docx must discover report.md companion',
  );
  assert.ok(loadSc.folderDocs.length >= 3, 'folderDocs should contain all 3 regular files');

  // Verify app_list_directory hides ~$ lock files
  send({
    jsonrpc: '2.0',
    id: 4,
    method: 'tools/call',
    params: { name: 'app_list_directory', arguments: { dirPath: docsDir } },
  });
  const dirRes = await nextMessage();
  const dirSc = dirRes.result?.structuredContent;
  assert.equal(
    dirSc.entries.some((e) => e.name.startsWith('~$')),
    false,
    'app_list_directory must exclude Office ~$ lock files',
  );

  console.log('All doc-preview MCP smoke tests passed!');
} finally {
  serverProc.stdin.end();
  serverProc.kill();
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
