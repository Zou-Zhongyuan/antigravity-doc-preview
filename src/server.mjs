import { isUtf8 } from 'node:buffer';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFile, spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  registerAppResource,
  registerAppTool,
  RESOURCE_MIME_TYPE,
} from '@modelcontextprotocol/ext-apps/server';
import * as XLSX from 'xlsx';
import { z } from 'zod';

const execFileAsync = promisify(execFile);

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
// Works whether running from src/server.mjs or dist/server.mjs
const PLUGIN_ROOT = path.resolve(__dirname, '..');
const APP_URI = 'ui://doc-preview/app.html';
const MAX_HISTORY = 40;
const MAX_TABS = 16;
const MAX_DOCX_BYTES = 32 * 1024 * 1024; // 32 MiB raw limit via chunked loading
const MAX_IMAGE_BYTES = 16 * 1024 * 1024; // 16 MiB raw limit via chunked loading
const BINARY_CHUNK_BYTES = 512 * 1024; // 512 KiB raw -> ~683 KiB base64 per chunk
const INLINE_BINARY_THRESHOLD = 1536 * 1024; // 1.5 MiB raw -> ~2 MiB base64 inline threshold
const MAX_TEXT_BYTES = 2 * 1024 * 1024; // 2 MiB text limit
const MAX_CODE_BYTES = 1024 * 1024; // 1 MiB code limit

function parseDataDir() {
  const arg = process.argv.find((a) => a.startsWith('--data-dir='));
  if (arg) {
    const val = arg.slice('--data-dir='.length).trim();
    if (val && !val.includes('${PLUGIN_DATA}')) {
      return expandHome(val);
    }
  }
  return path.join(PLUGIN_ROOT, 'data');
}

function expandHome(inputPath) {
  if (!inputPath) return inputPath;
  if (inputPath === '~') return os.homedir();
  if (inputPath.startsWith('~/')) {
    return path.join(os.homedir(), inputPath.slice(2));
  }
  return inputPath;
}

function resolvePythonBin() {
  const candidates = [
    process.env.DOC_PREVIEW_PYTHON,
    '/Library/Frameworks/Python.framework/Versions/3.14/bin/python3',
    '/opt/homebrew/bin/python3',
    '/usr/local/bin/python3',
    '/usr/bin/python3',
    'python3',
  ].filter(Boolean);

  for (const candidate of candidates) {
    if (!candidate.includes('/')) {
      return candidate;
    }
    if (fs.existsSync(candidate)) {
      return candidate;
    }
  }
  return 'python3';
}

function resolveLibreOfficeBin() {
  const candidates = [
    process.env.DOC_PREVIEW_SOFFICE,
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/opt/homebrew/bin/soffice',
    '/usr/local/bin/soffice',
    '/usr/bin/soffice',
  ].filter(Boolean);

  for (const candidate of candidates) {
    if (fs.existsSync(candidate)) {
      return candidate;
    }
  }
  return null;
}

const DATA_DIR = parseDataDir();
const HISTORY_PATH = path.join(DATA_DIR, 'history.json');
const PYTHON_BIN = resolvePythonBin();
const PYTHON_HELPER = path.join(PLUGIN_ROOT, 'scripts', 'doc_helper.py');

const IMAGE_MIMES = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
};

function detectDocType(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.docx') return 'docx';
  if (ext === '.doc') return 'doc';
  if (ext === '.pdf') return 'pdf';
  if (['.xlsx', '.xls', '.csv', '.tsv'].includes(ext)) return 'spreadsheet';
  if (ext === '.pptx') return 'pptx';
  if (['.md', '.markdown', '.mdx'].includes(ext)) return 'markdown';
  if (['.html', '.htm'].includes(ext)) return 'html';
  if (ext === '.rtf') return 'rtf';
  if (ext === '.svg') return 'svg';
  if (IMAGE_MIMES[ext]) return 'image';
  return 'code';
}

const COMPANION_EXTS = new Set([
  '.docx',
  '.doc',
  '.pdf',
  '.pptx',
  '.xlsx',
  '.xls',
  '.csv',
  '.tsv',
  '.md',
  '.markdown',
  '.html',
  '.htm',
  '.rtf',
]);

const COMPANION_PRIORITY = [
  '.docx',
  '.doc',
  '.pdf',
  '.pptx',
  '.xlsx',
  '.xls',
  '.csv',
  '.md',
  '.html',
  '.rtf',
];

function isIgnoredFileName(name) {
  return !name || name.startsWith('.') || name.startsWith('~$');
}

function findSiblingDocuments(resolvedPath) {
  const dir = path.dirname(resolvedPath);
  try {
    const baseStem = path
      .basename(resolvedPath, path.extname(resolvedPath))
      .toLowerCase();
    const dirents = fs.readdirSync(dir, { withFileTypes: true });
    const folderDocs = [];
    const companions = [];

    for (const d of dirents) {
      if (isIgnoredFileName(d.name)) continue;
      const fullPath = path.join(dir, d.name);
      try {
        const stat = fs.statSync(fullPath);
        if (!stat.isFile()) continue;
        const ext = path.extname(d.name).toLowerCase();
        const item = {
          path: fullPath,
          name: d.name,
          ext,
          docType: detectDocType(fullPath),
          size: stat.size,
          mtimeMs: stat.mtimeMs,
        };
        folderDocs.push(item);

        if (
          fullPath !== resolvedPath &&
          path.basename(d.name, ext).toLowerCase() === baseStem &&
          COMPANION_EXTS.has(ext)
        ) {
          companions.push(item);
        }
      } catch {
        // Ignore unreadable entries
      }
    }

    folderDocs.sort((a, b) => b.mtimeMs - a.mtimeMs);
    companions.sort((a, b) => {
      const pa = COMPANION_PRIORITY.indexOf(a.ext);
      const pb = COMPANION_PRIORITY.indexOf(b.ext);
      const ra = pa === -1 ? 999 : pa;
      const rb = pb === -1 ? 999 : pb;
      if (ra !== rb) return ra - rb;
      return a.name.localeCompare(b.name);
    });

    return {
      companions,
      folderDocs: folderDocs.slice(0, 60),
      currentDir: dir,
    };
  } catch {
    return {
      companions: [],
      folderDocs: [],
      currentDir: dir,
    };
  }
}

function getQuickDirs() {
  const home = os.homedir();
  return [
    { label: 'Documents', path: path.join(home, 'Documents') },
    { label: 'Desktop', path: path.join(home, 'Desktop') },
    { label: 'Downloads', path: path.join(home, 'Downloads') },
  ].filter((d) => fs.existsSync(d.path));
}

function loadHistory() {
  try {
    if (!fs.existsSync(HISTORY_PATH)) return [];
    const raw = fs.readFileSync(HISTORY_PATH, 'utf-8');
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function saveHistoryEntry(entry) {
  try {
    fs.mkdirSync(DATA_DIR, { recursive: true });
    const existing = loadHistory().filter((item) => item.path !== entry.path);
    const updated = [entry, ...existing].slice(0, MAX_HISTORY);
    fs.writeFileSync(HISTORY_PATH, JSON.stringify(updated, null, 2), 'utf-8');
    return updated;
  } catch {
    return loadHistory();
  }
}

function enrichHistory(items) {
  return items.map((item) => {
    let exists = false;
    let size = item.size ?? 0;
    let mtimeMs = item.mtimeMs ?? 0;
    try {
      const stat = fs.statSync(item.path);
      if (stat.isFile()) {
        exists = true;
        size = stat.size;
        mtimeMs = stat.mtimeMs;
      }
    } catch {
      exists = false;
    }
    return {
      ...item,
      exists,
      size,
      mtimeMs,
    };
  });
}

function validateFilePath(rawPath) {
  const resolved = path.resolve(expandHome(rawPath));
  if (!fs.existsSync(resolved)) {
    throw new Error(`File not found: ${resolved}`);
  }
  const stat = fs.statSync(resolved);
  if (stat.isDirectory()) {
    throw new Error(`Path is a directory, not a file: ${resolved}`);
  }
  return { resolved, stat };
}

async function runPythonHelper(args) {
  const { stdout } = await execFileAsync(PYTHON_BIN, [PYTHON_HELPER, ...args], {
    shell: false,
    maxBuffer: 25 * 1024 * 1024,
  });
  const parsed = JSON.parse(stdout);
  if (parsed && parsed.error) {
    throw new Error(parsed.error);
  }
  return parsed;
}

function getAppHtmlPath() {
  if (process.env.DOC_PREVIEW_APP_HTML) {
    return expandHome(process.env.DOC_PREVIEW_APP_HTML);
  }
  return path.join(PLUGIN_ROOT, 'dist', 'app.html');
}

function jsonResult(data, textSummary) {
  return {
    content: [
      {
        type: 'text',
        text: textSummary || JSON.stringify(data),
      },
    ],
    structuredContent: data,
  };
}

function errorResult(message) {
  return {
    isError: true,
    content: [{ type: 'text', text: message }],
    structuredContent: { error: message },
  };
}

const server = new McpServer({
  name: 'doc-preview',
  version: '1.4.0',
});

function getRecentTabs(limit = MAX_TABS) {
  return enrichHistory(loadHistory())
    .filter((item) => item.exists !== false)
    .slice(0, limit)
    .map(({ path: p, name, ext, docType, size }) => ({
      path: p,
      name,
      ext,
      docType,
      size,
    }));
}

function recordDocumentHistory(resolved, stat) {
  const ext = path.extname(resolved).toLowerCase();
  const docType = detectDocType(resolved);
  const name = path.basename(resolved);
  saveHistoryEntry({
    path: resolved,
    name,
    ext,
    docType,
    size: stat.size,
    mtimeMs: stat.mtimeMs,
    lastOpenedAt: new Date().toISOString(),
  });
  return { ext, docType, name };
}

registerAppResource(
  server,
  'Document Preview UI',
  APP_URI,
  {
    description: 'Interactive multi-format document preview interface',
    mimeType: RESOURCE_MIME_TYPE,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const htmlPath = getAppHtmlPath();
    const html = fs.readFileSync(htmlPath, 'utf-8');
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  },
);

registerAppTool(
  server,
  'preview_document',
  {
    title: 'Preview Document',
    description:
      'Open and interactively preview a local document (.docx, .doc, .pdf, .xlsx, .csv, .pptx, .md, .html, .rtf, .svg, images, code/json) inside the Antigravity side pane. Call without path to open the recent documents browser.',
    inputSchema: {
      path: z
        .string()
        .optional()
        .describe('Absolute or ~/ path to the document to preview. Omit to open the recent documents home view.'),
      paths: z
        .array(z.string())
        .optional()
        .describe('Optional list of additional document paths to keep in the preview tab bar alongside path.'),
      page: z
        .number()
        .int()
        .min(1)
        .optional()
        .describe('Optional 1-based page or slide number to jump to (for PDF / PPTX).'),
      sheet: z
        .string()
        .optional()
        .describe('Optional worksheet name to select (for Excel workbooks).'),
      title: z
        .string()
        .optional()
        .describe('Optional display title shown in the preview header.'),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: '文档预览' },
          { type: 'global', title: '文档预览' },
        ],
      },
    },
  },
  async ({ path: inputPath, paths, page, sheet, title }) => {
    try {
      const validExtra = [];
      if (Array.isArray(paths) && paths.length > 0) {
        for (const extra of paths) {
          if (typeof extra !== 'string' || !extra.trim()) continue;
          try {
            const { resolved, stat } = validateFilePath(extra.trim());
            validExtra.push({ resolved, stat });
          } catch {
            // Skip invalid extra paths while still handling primary path
          }
        }
      }

      const primaryInput = inputPath && inputPath.trim()
        ? inputPath.trim()
        : validExtra[0]?.resolved || '';

      if (!primaryInput) {
        const recent = enrichHistory(loadHistory());
        return jsonResult(
          {
            mode: 'home',
            recent,
            tabs: getRecentTabs(MAX_TABS),
            quickDirs: getQuickDirs(),
          },
          `Opened Document Preview home (${recent.length} recent documents).`,
        );
      }

      const { resolved, stat } = validateFilePath(primaryInput);
      const explicitPaths = [resolved, ...validExtra.map((x) => x.resolved)];
      const explicitSet = new Set(explicitPaths);
      const discoveredCompanions = [];
      const seenCompanions = new Set();

      for (const expPath of explicitPaths) {
        const { companions } = findSiblingDocuments(expPath);
        for (const comp of companions) {
          if (!explicitSet.has(comp.path) && !seenCompanions.has(comp.path)) {
            seenCompanions.add(comp.path);
            discoveredCompanions.push(comp);
          }
        }
      }

      // Record auto-discovered companions first, then extra paths (reversed), then primary last
      for (const comp of [...discoveredCompanions].reverse()) {
        try {
          const { resolved: compResolved, stat: compStat } = validateFilePath(comp.path);
          recordDocumentHistory(compResolved, compStat);
        } catch {
          // Ignore invalid companion
        }
      }
      for (const extra of [...validExtra].reverse()) {
        if (extra.resolved !== resolved) {
          recordDocumentHistory(extra.resolved, extra.stat);
        }
      }
      const { ext, docType, name } = recordDocumentHistory(resolved, stat);
      const siblings = findSiblingDocuments(resolved);

      return jsonResult(
        {
          mode: 'preview',
          path: resolved,
          name,
          ext,
          docType,
          size: stat.size,
          mtimeMs: stat.mtimeMs,
          initialPage: page ?? 1,
          initialSheet: sheet ?? null,
          title: title || name,
          companions: siblings.companions,
          folderDocs: siblings.folderDocs,
          currentDir: siblings.currentDir,
          tabs: getRecentTabs(MAX_TABS),
        },
        `Previewing ${name} (${docType}, ${stat.size} bytes) at ${resolved}`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_load_document',
  {
    title: 'Load Document Payload',
    description: 'Internal app-only tool that loads document content or metadata for rendering.',
    inputSchema: {
      path: z.string().describe('Document path to load'),
      sheet: z.string().optional().describe('Worksheet name for spreadsheets'),
      rowOffset: z.number().int().min(0).optional().describe('Row offset for spreadsheet pagination'),
      colOffset: z.number().int().min(0).optional().describe('Column offset for wide worksheets'),
      rowLimit: z.number().int().min(1).max(500).optional().describe('Row limit for spreadsheet pagination'),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath, sheet, rowOffset = 0, colOffset = 0, rowLimit = 200 }) => {
    try {
      const { resolved, stat } = validateFilePath(inputPath);
      const ext = path.extname(resolved).toLowerCase();
      const docType = detectDocType(resolved);
      const name = path.basename(resolved);

      saveHistoryEntry({
        path: resolved,
        name,
        ext,
        docType,
        size: stat.size,
        mtimeMs: stat.mtimeMs,
        lastOpenedAt: new Date().toISOString(),
      });

      const siblings = findSiblingDocuments(resolved);
      const baseMeta = {
        path: resolved,
        name,
        ext,
        docType,
        size: stat.size,
        mtimeMs: stat.mtimeMs,
        companions: siblings.companions,
        folderDocs: siblings.folderDocs,
        currentDir: siblings.currentDir,
      };

      const summary = `Loaded ${name} (${docType}, ${stat.size} bytes)`;

      if (docType === 'docx') {
        if (stat.size > MAX_DOCX_BYTES) {
          return jsonResult(
            {
              ...baseMeta,
              docType: 'too_large',
              limitBytes: MAX_DOCX_BYTES,
              message: `该 DOCX 文件体积为 ${(stat.size / (1024 * 1024)).toFixed(2)} MB，超过预览上限（32 MB），请使用 Quick Look 或默认应用打开。`,
            },
            `File too large: ${name} (${stat.size} bytes)`,
          );
        }
        const hasLibreOffice = Boolean(resolveLibreOfficeBin());
        if (stat.size <= INLINE_BINARY_THRESHOLD) {
          const buf = fs.readFileSync(resolved);
          return jsonResult(
            {
              ...baseMeta,
              hasLibreOffice,
              chunked: false,
              base64: buf.toString('base64'),
            },
            summary,
          );
        }
        return jsonResult(
          {
            ...baseMeta,
            hasLibreOffice,
            chunked: true,
            totalBytes: stat.size,
            chunkSize: BINARY_CHUNK_BYTES,
            totalChunks: Math.ceil(stat.size / BINARY_CHUNK_BYTES),
          },
          summary,
        );
      }

      if (docType === 'doc') {
        const { stdout } = await execFileAsync(
          '/usr/bin/textutil',
          ['-convert', 'html', '-stdout', resolved],
          { shell: false, maxBuffer: 15 * 1024 * 1024 },
        );
        return jsonResult(
          {
            ...baseMeta,
            html: stdout,
            renderNote: '旧版 .doc 已通过 macOS textutil 转换预览',
          },
          summary,
        );
      }

      if (docType === 'pdf') {
        const info = await runPythonHelper(['pdf-info', resolved]);
        return jsonResult(
          {
            ...baseMeta,
            ...info,
          },
          summary,
        );
      }

      if (docType === 'spreadsheet') {
        const buf = fs.readFileSync(resolved);
        // SheetJS interprets a byte buffer without a BOM as a legacy encoding.
        const utf8 = (ext === '.csv' || ext === '.tsv') && isUtf8(buf);
        const workbook = utf8
          ? XLSX.read(new TextDecoder().decode(buf), { type: 'string', cellDates: true })
          : XLSX.read(buf, { type: 'buffer', cellDates: true });
        const sheetNames = workbook.SheetNames || [];
        const activeSheet =
          sheet && sheetNames.includes(sheet) ? sheet : sheetNames[0] || '';
        const ws = activeSheet ? workbook.Sheets[activeSheet] : null;
        // Convert only the visible rectangle. Sparse sheets can span millions
        // of rows even if the workbook contains just a few populated cells.
        const range = ws?.['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null;
        const totalRows = range ? range.e.r - range.s.r + 1 : 0;
        const totalCols = range ? range.e.c - range.s.c + 1 : 0;
        const colLimit = 64;
        const safeOffset = Math.min(rowOffset, Math.max(0, totalRows - 1));
        const safeCol = Math.min(colOffset, Math.max(0, totalCols - 1));
        const page = (offset, count) => {
          if (!range) return [];
          const r = range.s.r + offset;
          const c = range.s.c + safeCol;
          return XLSX.utils.sheet_to_json(ws, {
            header: 1, defval: '', raw: false, blankrows: true,
            range: {
              s: { r, c },
              e: { r: Math.min(range.e.r, r + count - 1), c: Math.min(range.e.c, c + colLimit - 1) },
            },
          });
        };
        const rows = page(safeOffset, rowLimit);
        return jsonResult(
          {
            ...baseMeta,
            sheetNames,
            activeSheet,
            totalRows,
            totalCols,
            rowOffset: safeOffset,
            rowLimit,
            colOffset: safeCol,
            colLimit,
            firstRow: range?.s.r ?? 0,
            firstCol: range?.s.c ?? 0,
            headers: (safeOffset ? page(0, 1)[0] : rows[0]) ?? [],
            rows,
          },
          summary,
        );
      }

      if (docType === 'pptx') {
        const info = await runPythonHelper(['pptx-info', resolved]);
        return jsonResult(
          {
            ...baseMeta,
            ...info,
          },
          summary,
        );
      }

      if (docType === 'rtf') {
        const { stdout } = await execFileAsync(
          '/usr/bin/textutil',
          ['-convert', 'html', '-stdout', resolved],
          { shell: false, maxBuffer: 10 * 1024 * 1024 },
        );
        return jsonResult(
          {
            ...baseMeta,
            html: stdout,
          },
          summary,
        );
      }

      if (docType === 'markdown' || docType === 'html' || docType === 'svg') {
        if (stat.size > MAX_TEXT_BYTES) {
          return jsonResult(
            {
              ...baseMeta,
              docType: 'too_large',
              limitBytes: MAX_TEXT_BYTES,
              message: `文件体积为 ${(stat.size / (1024 * 1024)).toFixed(2)} MB，超过文本内联渲染上限（2 MB）。`,
            },
            `File too large: ${name} (${stat.size} bytes)`,
          );
        }
        const text = fs.readFileSync(resolved, 'utf-8');
        return jsonResult(
          {
            ...baseMeta,
            text,
          },
          summary,
        );
      }

      if (docType === 'image') {
        if (stat.size > MAX_IMAGE_BYTES) {
          return jsonResult(
            {
              ...baseMeta,
              docType: 'too_large',
              limitBytes: MAX_IMAGE_BYTES,
              message: `图片体积为 ${(stat.size / (1024 * 1024)).toFixed(2)} MB，超过预览上限（16 MB）。`,
            },
            `File too large: ${name} (${stat.size} bytes)`,
          );
        }
        const mimeType = IMAGE_MIMES[ext] || 'application/octet-stream';
        if (stat.size <= INLINE_BINARY_THRESHOLD) {
          const buf = fs.readFileSync(resolved);
          return jsonResult(
            {
              ...baseMeta,
              mimeType,
              chunked: false,
              dataUrl: `data:${mimeType};base64,${buf.toString('base64')}`,
            },
            summary,
          );
        }
        return jsonResult(
          {
            ...baseMeta,
            mimeType,
            chunked: true,
            totalBytes: stat.size,
            chunkSize: BINARY_CHUNK_BYTES,
            totalChunks: Math.ceil(stat.size / BINARY_CHUNK_BYTES),
          },
          summary,
        );
      }

      // code / json / txt / logs
      const fd = fs.openSync(resolved, 'r');
      let truncated = false;
      let text = '';
      try {
        const readLen = Math.min(stat.size, MAX_CODE_BYTES);
        const buf = Buffer.alloc(readLen);
        fs.readSync(fd, buf, 0, readLen, 0);
        text = buf.toString('utf-8');
        truncated = stat.size > MAX_CODE_BYTES;
      } finally {
        fs.closeSync(fd);
      }
      return jsonResult(
        {
          ...baseMeta,
          text,
          truncated,
        },
        summary,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_render_pdf_page',
  {
    title: 'Render PDF Page',
    description: 'Internal app-only tool to render a single PDF page to PNG.',
    inputSchema: {
      path: z.string(),
      page: z.number().int().min(1),
      scale: z.number().min(0.5).max(3.0).optional(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath, page, scale = 1.75 }) => {
    try {
      const { resolved } = validateFilePath(inputPath);
      const clamped = Math.max(0.5, Math.min(3.0, Number(scale) || 1.75));
      const rendered = await runPythonHelper([
        'pdf-page',
        resolved,
        String(page),
        String(clamped),
      ]);
      return jsonResult(
        rendered,
        `Rendered page ${page} of ${path.basename(resolved)}`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_search_pdf',
  {
    title: 'Search PDF Text',
    description: 'Internal app-only tool to search text inside a PDF file.',
    inputSchema: {
      path: z.string(),
      query: z.string(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath, query }) => {
    try {
      const { resolved } = validateFilePath(inputPath);
      const result = await runPythonHelper(['pdf-search', resolved, query]);
      return jsonResult(
        result,
        `Found ${result.matches?.length || 0} PDF matches`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_get_history',
  {
    title: 'Get Recent Documents',
    description: 'Internal app-only tool returning recently previewed documents.',
    inputSchema: {},
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async () => {
    const recent = enrichHistory(loadHistory());
    return jsonResult(
      {
        recent,
        tabs: recent.filter((x) => x.exists !== false).slice(0, MAX_TABS),
        quickDirs: getQuickDirs(),
      },
      `Loaded ${recent.length} recent documents`,
    );
  },
);

registerAppTool(
  server,
  'app_list_directory',
  {
    title: 'List Directory',
    description: 'Internal app-only tool to browse folders and previewable documents.',
    inputSchema: {
      dirPath: z.string().optional(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ dirPath }) => {
    try {
      const target = dirPath && dirPath.trim()
        ? path.resolve(expandHome(dirPath.trim()))
        : path.join(os.homedir(), 'Documents');

      if (!fs.existsSync(target) || !fs.statSync(target).isDirectory()) {
        throw new Error(`Directory not found: ${target}`);
      }

      const dirents = fs.readdirSync(target, { withFileTypes: true });
      const entries = [];
      for (const d of dirents) {
        if (isIgnoredFileName(d.name)) continue;
        const fullPath = path.join(target, d.name);
        try {
          const stat = fs.statSync(fullPath);
          const isDir = stat.isDirectory();
          const ext = isDir ? '' : path.extname(d.name).toLowerCase();
          entries.push({
            name: d.name,
            path: fullPath,
            isDir,
            ext,
            docType: isDir ? 'folder' : detectDocType(fullPath),
            size: isDir ? 0 : stat.size,
            mtimeMs: stat.mtimeMs,
          });
        } catch {
          // Ignore unreadable entries
        }
      }

      entries.sort((a, b) => {
        if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
        return b.mtimeMs - a.mtimeMs;
      });

      const parentDir = path.dirname(target);
      return jsonResult(
        {
          currentDir: target,
          parentDir: parentDir !== target ? parentDir : null,
          quickDirs: getQuickDirs(),
          entries: entries.slice(0, 300),
        },
        `Listed ${entries.length} entries in ${target}`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_open_external',
  {
    title: 'Open Externally on macOS',
    description: 'Internal app-only tool to open a file via Quick Look, default macOS app, or Finder.',
    inputSchema: {
      path: z.string(),
      action: z.enum(['default', 'finder', 'quicklook']),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath, action }) => {
    try {
      const { resolved } = validateFilePath(inputPath);
      if (action === 'default') {
        await execFileAsync('/usr/bin/open', [resolved], { shell: false });
      } else if (action === 'finder') {
        await execFileAsync('/usr/bin/open', ['-R', resolved], { shell: false });
      } else if (action === 'quicklook') {
        const child = spawn('/usr/bin/qlmanage', ['-p', resolved], {
          detached: true,
          stdio: 'ignore',
        });
        child.unref();
      }
      return jsonResult({ ok: true, action, path: resolved });
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_load_binary_chunk',
  {
    title: 'Load Binary Chunk',
    description: 'Internal app-only tool to stream a binary file chunk in base64.',
    inputSchema: {
      path: z.string(),
      offset: z.number().int().min(0),
      length: z.number().int().min(1).max(1024 * 1024).optional(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath, offset, length }) => {
    try {
      const { resolved, stat } = validateFilePath(inputPath);
      const maxLen = length || BINARY_CHUNK_BYTES;
      const toRead = Math.max(0, Math.min(maxLen, stat.size - offset));
      const buf = Buffer.alloc(toRead);
      if (toRead > 0) {
        const fd = fs.openSync(resolved, 'r');
        try {
          let totalRead = 0;
          while (totalRead < toRead) {
            const n = fs.readSync(fd, buf, totalRead, toRead - totalRead, offset + totalRead);
            if (n <= 0) break;
            totalRead += n;
          }
          if (totalRead !== toRead) {
            const sliced = buf.subarray(0, totalRead);
            return jsonResult(
              {
                path: resolved,
                offset,
                bytesRead: totalRead,
                totalBytes: stat.size,
                base64: sliced.toString('base64'),
              },
              `Loaded chunk offset=${offset} (${totalRead} bytes)`,
            );
          }
        } finally {
          fs.closeSync(fd);
        }
      }
      return jsonResult(
        {
          path: resolved,
          offset,
          bytesRead: toRead,
          totalBytes: stat.size,
          base64: buf.toString('base64'),
        },
        `Loaded chunk offset=${offset} (${toRead} bytes)`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_docx_fallback_html',
  {
    title: 'Convert DOCX Fallback HTML',
    description: 'Internal app-only tool converting DOCX to HTML via macOS textutil when client rendering fails.',
    inputSchema: {
      path: z.string(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath }) => {
    try {
      const { resolved } = validateFilePath(inputPath);
      const { stdout } = await execFileAsync(
        '/usr/bin/textutil',
        ['-convert', 'html', '-stdout', resolved],
        { shell: false, maxBuffer: 15 * 1024 * 1024 },
      );
      return jsonResult(
        { path: resolved, html: stdout },
        `Converted ${path.basename(resolved)} via textutil`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    }
  },
);

registerAppTool(
  server,
  'app_docx_to_pdf_info',
  {
    title: 'Convert DOCX to Cached PDF',
    description: 'Internal app-only tool converting DOCX to a cached PDF via LibreOffice when installed.',
    inputSchema: {
      path: z.string(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath }) => {
    let tmpOutDir = null;
    try {
      const soffice = resolveLibreOfficeBin();
      if (!soffice) {
        return errorResult('本机未检测到 LibreOffice (soffice)，无法启用高保真 PDF 排版模式。');
      }
      const { resolved, stat } = validateFilePath(inputPath);
      const cacheKey = crypto
        .createHash('sha256')
        .update(`${resolved}|${stat.mtimeMs}|${stat.size}`)
        .digest('hex')
        .slice(0, 24);
      const cacheDir = path.join(DATA_DIR, 'cache', 'docx-pdf');
      fs.mkdirSync(cacheDir, { recursive: true });
      const cachedPdfPath = path.join(cacheDir, `${cacheKey}.pdf`);

      if (!fs.existsSync(cachedPdfPath)) {
        tmpOutDir = fs.mkdtempSync(path.join(cacheDir, 'tmp-'));
        await execFileAsync(
          soffice,
          ['--headless', '--convert-to', 'pdf', '--outdir', tmpOutDir, resolved],
          { shell: false, timeout: 120000 },
        );
        const files = fs.readdirSync(tmpOutDir).filter((f) => f.toLowerCase().endsWith('.pdf'));
        if (files.length === 0) {
          throw new Error('LibreOffice 未生成 PDF 输出文件');
        }
        const generated = path.join(tmpOutDir, files[0]);
        fs.renameSync(generated, cachedPdfPath);
      }

      const info = await runPythonHelper(['pdf-info', cachedPdfPath]);
      return jsonResult(
        {
          ...info,
          pdfPath: cachedPdfPath,
          sourcePath: resolved,
        },
        `Converted ${path.basename(resolved)} to PDF (${info.pageCount || 0} pages)`,
      );
    } catch (err) {
      return errorResult(err instanceof Error ? err.message : String(err));
    } finally {
      if (tmpOutDir) {
        try {
          fs.rmSync(tmpOutDir, { recursive: true, force: true });
        } catch {
          // Ignore cleanup errors
        }
      }
    }
  },
);

const transport = new StdioServerTransport();
await server.connect(transport);
