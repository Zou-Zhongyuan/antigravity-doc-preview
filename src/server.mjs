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
const MAX_BINARY_BYTES = 6 * 1024 * 1024; // 6 MiB raw limit before base64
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
  version: '1.2.0',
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
      'Open and interactively preview a local document (.docx, .pdf, .xlsx, .csv, .pptx, .md, .html, .rtf, .svg, images, code/json) inside the Antigravity side pane. Call without path to open the recent documents browser.',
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
      rowLimit: z.number().int().min(1).max(500).optional().describe('Row limit for spreadsheet pagination'),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ['app'],
      },
    },
  },
  async ({ path: inputPath, sheet, rowOffset = 0, rowLimit = 200 }) => {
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
        if (stat.size > MAX_BINARY_BYTES) {
          return jsonResult(
            {
              ...baseMeta,
              docType: 'too_large',
              limitBytes: MAX_BINARY_BYTES,
              message: `该 DOCX 文件体积为 ${(stat.size / (1024 * 1024)).toFixed(2)} MB，超过内联预览上限（6 MB），请使用 Quick Look 或默认应用打开。`,
            },
            `File too large: ${name} (${stat.size} bytes)`,
          );
        }
        const buf = fs.readFileSync(resolved);
        return jsonResult(
          {
            ...baseMeta,
            base64: buf.toString('base64'),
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
        const workbook = XLSX.read(buf, { type: 'buffer', cellDates: true });
        const sheetNames = workbook.SheetNames || [];
        const activeSheet =
          sheet && sheetNames.includes(sheet) ? sheet : sheetNames[0] || '';
        const ws = activeSheet ? workbook.Sheets[activeSheet] : null;
        const allRows = ws
          ? XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false })
          : [];
        const totalRows = allRows.length;
        const totalCols = allRows.reduce(
          (max, r) => (Array.isArray(r) && r.length > max ? r.length : max),
          0,
        );
        const safeOffset = Math.min(rowOffset, Math.max(0, totalRows - 1));
        const sliced = allRows.slice(safeOffset, safeOffset + rowLimit);
        return jsonResult(
          {
            ...baseMeta,
            sheetNames,
            activeSheet,
            totalRows,
            totalCols,
            rowOffset: safeOffset,
            rowLimit,
            rows: sliced,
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
        if (stat.size > MAX_BINARY_BYTES) {
          return jsonResult(
            {
              ...baseMeta,
              docType: 'too_large',
              limitBytes: MAX_BINARY_BYTES,
              message: `图片体积为 ${(stat.size / (1024 * 1024)).toFixed(2)} MB，超过预览上限（6 MB）。`,
            },
            `File too large: ${name} (${stat.size} bytes)`,
          );
        }
        const buf = fs.readFileSync(resolved);
        const mimeType = IMAGE_MIMES[ext] || 'application/octet-stream';
        return jsonResult(
          {
            ...baseMeta,
            mimeType,
            dataUrl: `data:${mimeType};base64,${buf.toString('base64')}`,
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

const transport = new StdioServerTransport();
await server.connect(transport);
