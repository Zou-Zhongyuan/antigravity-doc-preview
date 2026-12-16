import * as XLSX from 'xlsx';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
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
const largeDocxPath = path.join(docsDir, 'large.docx');
const mdPath = path.join(docsDir, 'report.md');
const txtPath = path.join(docsDir, 'notes.txt');
const lockPath = path.join(docsDir, '~$report.docx');

const largeBuf = Buffer.alloc(2 * 1024 * 1024);
Buffer.from('PK\x03\x04').copy(largeBuf, 0);
for (let i = 4; i < largeBuf.length; i += 4096) {
  largeBuf[i] = (i >> 8) & 0xff;
}

fs.writeFileSync(docxPath, Buffer.from('PK\x03\x04minimal-docx-fixture-bytes'));
fs.writeFileSync(largeDocxPath, largeBuf);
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
  assert.equal(initRes.result?.serverInfo?.version, '1.3.0');

  send({ jsonrpc: '2.0', method: 'notifications/initialized', params: {} });

  send({
    jsonrpc: '2.0',
    id: 2,
    method: 'tools/list',
    params: {},
  });
  const toolsRes = await nextMessage();
  const toolNames = (toolsRes.result?.tools || []).map((t) => t.name);
  for (const requiredTool of [
    'preview_document',
    'app_load_document',
    'app_load_binary_chunk',
    'app_docx_fallback_html',
    'app_docx_to_pdf_info',
  ]) {
    assert.ok(toolNames.includes(requiredTool), `tools/list must include ${requiredTool}`);
  }

  // Preview ONLY report.md and assert report.docx is auto-discovered
  send({
    jsonrpc: '2.0',
    id: 3,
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

  // Load small report.docx via app_load_document (inline mode)
  send({
    jsonrpc: '2.0',
    id: 4,
    method: 'tools/call',
    params: { name: 'app_load_document', arguments: { path: docxPath } },
  });
  const loadRes = await nextMessage();
  const loadSc = loadRes.result?.structuredContent;
  assert.equal(loadSc.docType, 'docx');
  assert.equal(loadSc.chunked, false, 'small docx should load inline');
  assert.ok(loadSc.base64 && loadSc.base64.length > 10, 'docx base64 payload should be present');
  assert.ok(
    loadSc.companions.some((c) => c.path === mdPath),
    'loading docx must discover report.md companion',
  );
  assert.ok(loadSc.folderDocs.length >= 4, 'folderDocs should contain all 4 regular files');

  // Verify app_list_directory hides ~$ lock files
  send({
    jsonrpc: '2.0',
    id: 5,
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

  // Load 2 MiB large.docx via chunked transfer and verify byte-for-byte SHA-256
  send({
    jsonrpc: '2.0',
    id: 6,
    method: 'tools/call',
    params: { name: 'app_load_document', arguments: { path: largeDocxPath } },
  });
  const largeMetaRes = await nextMessage();
  const largeMeta = largeMetaRes.result?.structuredContent;
  assert.equal(largeMeta.docType, 'docx');
  assert.equal(largeMeta.chunked, true, '2 MiB docx must use chunked transfer');
  assert.equal(largeMeta.totalBytes, 2 * 1024 * 1024);
  assert.equal(largeMeta.totalChunks, 4);

  const reassembled = Buffer.alloc(largeMeta.totalBytes);
  for (let i = 0; i < largeMeta.totalChunks; i++) {
    const offset = i * largeMeta.chunkSize;
    send({
      jsonrpc: '2.0',
      id: 7 + i,
      method: 'tools/call',
      params: {
        name: 'app_load_binary_chunk',
        arguments: { path: largeDocxPath, offset, length: largeMeta.chunkSize },
      },
    });
    const chunkRes = await nextMessage();
    const chunkSc = chunkRes.result?.structuredContent;
    assert.ok(chunkSc?.base64, `chunk ${i} must return base64`);
    Buffer.from(chunkSc.base64, 'base64').copy(reassembled, offset);
  }
  const expectedHash = crypto.createHash('sha256').update(largeBuf).digest('hex');
  const actualHash = crypto.createHash('sha256').update(reassembled).digest('hex');
  assert.equal(actualHash, expectedHash, 'reassembled chunked docx SHA-256 must match source');

  const bookPath = path.join(docsDir, 'table.xlsx');
  const book = XLSX.utils.book_new();
  const table = XLSX.utils.aoa_to_sheet([]);
  XLSX.utils.sheet_add_aoa(table, [['姓名', 'Score'], ['A', 0], ['B', 92]], { origin: 'C4' });
  XLSX.utils.sheet_add_aoa(table, [['最后一列'], ['✓']], { origin: 'BO4' });
  table['!ref'] = 'C4:BO6';
  XLSX.utils.book_append_sheet(book, table, '成绩');
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([]), 'Empty');
  fs.writeFileSync(bookPath, XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }));

  let id = 11;
  async function loadSheet(args = {}) {
    send({
      jsonrpc: '2.0', id: id++, method: 'tools/call',
      params: { name: 'app_load_document', arguments: { path: bookPath, ...args } },
    });
    const { result } = await nextMessage();
    assert.ok(result?.structuredContent, JSON.stringify(result));
    return result.structuredContent;
  }
  const first = await loadSheet({ rowLimit: 2 });
  assert.deepEqual(first.sheetNames, ['成绩', 'Empty']);
  assert.deepEqual([first.firstRow, first.firstCol, first.totalRows, first.totalCols], [3, 2, 3, 65]);
  assert.equal(first.rows.length, 2);
  assert.equal(first.rows[0].length, 64);
  assert.equal(first.rows[1][1], '0');
  const last = await loadSheet({ rowOffset: 2 });
  assert.deepEqual(last.headers, first.rows[0]);
  assert.deepEqual(last.rows[0].slice(0, 2), ['B', '92']);
  const wide = await loadSheet({ colOffset: 64 });
  assert.deepEqual(wide.rows, [['最后一列'], ['✓'], ['']]);
  const empty = await loadSheet({ sheet: 'Empty' });
  assert.deepEqual(empty.rows, []);
  assert.equal(empty.totalCols, 0);
  const csvPath = path.join(docsDir, 'table.csv');
  fs.writeFileSync(csvPath, '\uFEFFlabel,value\n"a,b",7\n');
  const csv = await loadSheet({ path: csvPath });
  assert.deepEqual(csv.rows, [['label', 'value'], ['a,b', '7']]);
  for (const [ext, separator] of [['csv', ','], ['tsv', '\t']]) {
    const filename = path.join(docsDir, '中文.' + ext);
    fs.writeFileSync(filename, ['名称', '数量'].join(separator) + '\n' + ['图书', 2].join(separator));
    const data = await loadSheet({ path: filename });
    assert.deepEqual(data.rows, [['名称', '数量'], ['图书', '2']]);
  }

  console.log('All doc-preview MCP smoke tests passed!');
} finally {
  serverProc.stdin.end();
  serverProc.kill();
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
