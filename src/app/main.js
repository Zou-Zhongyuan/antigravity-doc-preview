import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import JSZip from 'jszip';
import { renderAsync } from 'docx-preview';
import { marked } from 'marked';
import hljs from 'highlight.js/lib/core';
import javascript from 'highlight.js/lib/languages/javascript';
import typescript from 'highlight.js/lib/languages/typescript';
import python from 'highlight.js/lib/languages/python';
import jsonLang from 'highlight.js/lib/languages/json';
import bash from 'highlight.js/lib/languages/bash';
import xml from 'highlight.js/lib/languages/xml';
import css from 'highlight.js/lib/languages/css';
import sql from 'highlight.js/lib/languages/sql';
import yaml from 'highlight.js/lib/languages/yaml';
import markdownLang from 'highlight.js/lib/languages/markdown';
import cLang from 'highlight.js/lib/languages/c';
import cppLang from 'highlight.js/lib/languages/cpp';
import javaLang from 'highlight.js/lib/languages/java';
import goLang from 'highlight.js/lib/languages/go';
import rustLang from 'highlight.js/lib/languages/rust';

globalThis.JSZip = JSZip;

hljs.registerLanguage('javascript', javascript);
hljs.registerLanguage('js', javascript);
hljs.registerLanguage('typescript', typescript);
hljs.registerLanguage('ts', typescript);
hljs.registerLanguage('python', python);
hljs.registerLanguage('py', python);
hljs.registerLanguage('json', jsonLang);
hljs.registerLanguage('bash', bash);
hljs.registerLanguage('sh', bash);
hljs.registerLanguage('zsh', bash);
hljs.registerLanguage('xml', xml);
hljs.registerLanguage('html', xml);
hljs.registerLanguage('svg', xml);
hljs.registerLanguage('css', css);
hljs.registerLanguage('sql', sql);
hljs.registerLanguage('yaml', yaml);
hljs.registerLanguage('yml', yaml);
hljs.registerLanguage('markdown', markdownLang);
hljs.registerLanguage('md', markdownLang);
hljs.registerLanguage('c', cLang);
hljs.registerLanguage('cpp', cppLang);
hljs.registerLanguage('java', javaLang);
hljs.registerLanguage('go', goLang);
hljs.registerLanguage('rust', rustLang);

marked.setOptions({
  gfm: true,
  breaks: false,
});

const el = {
  docBadge: document.getElementById('doc-badge'),
  docTitle: document.getElementById('doc-title'),
  docMeta: document.getElementById('doc-meta'),
  btnHome: document.getElementById('btn-home'),
  zoomGroup: document.getElementById('zoom-group'),
  btnZoomOut: document.getElementById('btn-zoom-out'),
  btnZoomIn: document.getElementById('btn-zoom-in'),
  btnZoomFit: document.getElementById('btn-zoom-fit'),
  zoomLabel: document.getElementById('zoom-label'),
  btnToc: document.getElementById('btn-toc'),
  btnFolderFiles: document.getElementById('btn-folder-files'),
  btnRaw: document.getElementById('btn-raw'),
  btnChecker: document.getElementById('btn-checker'),
  btnReload: document.getElementById('btn-reload'),
  btnQuicklook: document.getElementById('btn-quicklook'),
  btnOpenDefault: document.getElementById('btn-open-default'),
  btnFinder: document.getElementById('btn-finder'),
  btnAttach: document.getElementById('btn-attach'),
  docTabs: document.getElementById('doc-tabs'),
  companionBar: document.getElementById('companion-bar'),
  subbar: document.getElementById('subbar'),
  sidebar: document.getElementById('sidebar'),
  viewport: document.getElementById('viewport'),
  toast: document.getElementById('toast'),
};

const MAX_TABS = 16;

const state = {
  mode: 'loading',
  currentPath: null,
  docType: null,
  docPayload: null,
  zoom: 1.0,
  sidebarMode: 'none',
  showSidebar: false,
  showRaw: false,
  checkerboard: false,
  currentPage: 1,
  currentSlide: 1,
  sheetOffset: 0,
  sheetFilter: '',
  currentDir: null,
  currentDocDir: null,
  companions: [],
  folderDocs: [],
  folderFilter: '',
  pdfObserver: null,
  pdfScaleTimer: null,
  loadToken: 0,
  canUpdateContext: false,
  tabs: [],
  docxOutline: [],
  docxPdfMode: false,
  docxPdfPayload: null,
  imageObjectUrl: null,
};

// Concurrency queue: max 2 simultaneous app tool calls (Antigravity limit is 4)
const callQueue = [];
let activeCalls = 0;
const MAX_CONCURRENT_CALLS = 2;

function pumpQueue() {
  while (activeCalls < MAX_CONCURRENT_CALLS && callQueue.length > 0) {
    const job = callQueue.shift();
    activeCalls++;
    app
      .callServerTool({ name: job.name, arguments: job.args || {} })
      .then(job.resolve, job.reject)
      .finally(() => {
        activeCalls--;
        pumpQueue();
      });
  }
}

function callServer(name, args = {}) {
  return new Promise((resolve, reject) => {
    callQueue.push({ name, args, resolve, reject });
    pumpQueue();
  });
}

let toastTimer = null;
function showToast(msg) {
  el.toast.textContent = msg;
  el.toast.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.toast.classList.add('hidden'), 2400);
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes)) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function base64ToUint8Array(base64) {
  const bin = atob(base64);
  const len = bin.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes;
}

function revokeImageObjectUrl() {
  if (state.imageObjectUrl) {
    URL.revokeObjectURL(state.imageObjectUrl);
    state.imageObjectUrl = null;
  }
}

async function loadChunkedBinary(payload, token, label, onProgress) {
  const totalBytes = payload.totalBytes || payload.size || 0;
  const chunkSize = payload.chunkSize || 512 * 1024;
  const out = new Uint8Array(totalBytes);
  const chunks = [];
  for (let offset = 0; offset < totalBytes; offset += chunkSize) {
    chunks.push({ offset, length: Math.min(chunkSize, totalBytes - offset) });
  }

  let completed = 0;
  let loadedBytes = 0;
  const totalChunks = chunks.length;

  for (let i = 0; i < chunks.length; i += MAX_CONCURRENT_CALLS) {
    if (token !== state.loadToken) return null;
    const batch = chunks.slice(i, i + MAX_CONCURRENT_CALLS);
    const results = await Promise.all(
      batch.map((c) =>
        callServer('app_load_binary_chunk', {
          path: payload.path,
          offset: c.offset,
          length: c.length,
        }),
      ),
    );
    if (token !== state.loadToken) return null;

    for (let j = 0; j < results.length; j++) {
      const res = results[j];
      if (res.isError) {
        throw new Error(res.content?.[0]?.text || `分片加载 ${label} 失败`);
      }
      const data = res.structuredContent;
      if (!data?.base64) {
        throw new Error(`分片返回数据为空（offset=${batch[j].offset}）`);
      }
      const bytes = base64ToUint8Array(data.base64);
      out.set(bytes, batch[j].offset);
      completed++;
      loadedBytes += bytes.length;
    }
    onProgress?.(completed, totalChunks, loadedBytes, totalBytes);
  }
  return out;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function sanitizeHtml(rawHtml) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawHtml || '', 'text/html');
  const blockedTags = ['script', 'iframe', 'object', 'embed', 'form', 'base', 'meta', 'link'];
  for (const tag of blockedTags) {
    doc.querySelectorAll(tag).forEach((n) => n.remove());
  }
  doc.querySelectorAll('*').forEach((node) => {
    for (const attr of Array.from(node.attributes)) {
      const name = attr.name.toLowerCase();
      const val = (attr.value || '').trim().toLowerCase();
      if (name.startsWith('on')) {
        node.removeAttribute(attr.name);
      } else if ((name === 'href' || name === 'src' || name === 'xlink:href') && val.startsWith('javascript:')) {
        node.removeAttribute(attr.name);
      }
    }
  });
  return doc.body ? doc.body.innerHTML : '';
}

function sanitizeSvg(rawSvg) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawSvg || '', 'image/svg+xml');
  doc.querySelectorAll('script, foreignObject').forEach((n) => n.remove());
  doc.querySelectorAll('*').forEach((node) => {
    for (const attr of Array.from(node.attributes)) {
      const name = attr.name.toLowerCase();
      const val = (attr.value || '').trim().toLowerCase();
      if (name.startsWith('on') || ((name === 'href' || name === 'xlink:href') && val.startsWith('javascript:'))) {
        node.removeAttribute(attr.name);
      }
    }
  });
  const svg = doc.querySelector('svg');
  return svg ? svg.outerHTML : escapeHtml(rawSvg);
}

function cleanupPdfObserver() {
  if (state.pdfObserver) {
    state.pdfObserver.disconnect();
    state.pdfObserver = null;
  }
}

function hideTocSidebarIfNotFolder() {
  if (state.sidebarMode !== 'folder') {
    el.sidebar.classList.add('hidden');
  }
}

function updateToolbarVisibility() {
  const isDoc = state.mode === 'preview' && Boolean(state.currentPath);
  const dt = state.docType;

  el.btnReload.classList.toggle('hidden', !isDoc);
  el.btnQuicklook.classList.toggle('hidden', !isDoc);
  el.btnOpenDefault.classList.toggle('hidden', !isDoc);
  el.btnFinder.classList.toggle('hidden', !isDoc);
  el.btnAttach.classList.toggle('hidden', !isDoc || !state.canUpdateContext);

  const zoomable = isDoc && ['docx', 'pdf', 'image', 'svg'].includes(dt);
  el.zoomGroup.classList.toggle('hidden', !zoomable);
  el.zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;

  const hasToc = isDoc && ['pdf', 'markdown', 'pptx', 'docx'].includes(dt);
  el.btnToc.classList.toggle('hidden', !hasToc);
  el.btnToc.classList.toggle('btn-active', hasToc && state.sidebarMode === 'toc');

  const hasFolderDocs = isDoc && state.folderDocs.length > 1;
  el.btnFolderFiles.classList.toggle('hidden', !hasFolderDocs);
  if (hasFolderDocs) {
    el.btnFolderFiles.textContent = `同目录 (${state.folderDocs.length})`;
  }
  el.btnFolderFiles.classList.toggle('btn-active', hasFolderDocs && state.sidebarMode === 'folder');

  const hasRaw = isDoc && ['markdown', 'html', 'svg', 'code'].includes(dt);
  el.btnRaw.classList.toggle('hidden', !hasRaw);
  el.btnRaw.textContent = dt === 'code' ? '格式化' : state.showRaw ? '预览' : '源码';
  el.btnRaw.classList.toggle('btn-active', hasRaw && state.showRaw);

  const hasChecker = isDoc && ['image', 'svg'].includes(dt);
  el.btnChecker.classList.toggle('hidden', !hasChecker);
  el.btnChecker.classList.toggle('btn-active', hasChecker && state.checkerboard);
}

function upsertDocTab(entry) {
  if (!entry || !entry.path) return;
  const name = entry.name || entry.path.split('/').pop() || entry.path;
  const ext = entry.ext || (name.includes('.') ? `.${name.split('.').pop().toLowerCase()}` : '');
  const docType = entry.docType || ext.replace(/^\./, '') || 'doc';
  const next = {
    path: entry.path,
    name,
    ext,
    docType,
    size: entry.size ?? 0,
  };
  state.tabs = [next, ...state.tabs.filter((t) => t.path !== next.path)].slice(0, MAX_TABS);
  renderDocTabs();
}

function renderDocTabs() {
  if (!el.docTabs) return;
  const tabs = Array.isArray(state.tabs) ? state.tabs : [];
  if (tabs.length === 0) {
    el.docTabs.classList.add('hidden');
    el.docTabs.innerHTML = '';
    return;
  }
  el.docTabs.classList.remove('hidden');
  el.docTabs.innerHTML = '';
  let activeBtn = null;
  for (const tab of tabs) {
    const btn = document.createElement('button');
    const isActive = state.mode === 'preview' && state.currentPath === tab.path;
    btn.className = `doc-tab ${isActive ? 'active' : ''}`;
    btn.title = tab.path;
    btn.innerHTML = `
      <span class="doc-tab-type">${escapeHtml(tab.docType || 'doc')}</span>
      <span class="doc-tab-name">${escapeHtml(tab.name || tab.path)}</span>
    `;
    btn.onclick = () => openDocument(tab.path);
    el.docTabs.appendChild(btn);
    if (isActive) activeBtn = btn;
  }
  activeBtn?.scrollIntoView({ inline: 'nearest', block: 'nearest' });
}

function formatCompanionLabel(item) {
  const ext = (item?.ext || '').toLowerCase();
  if (ext === '.docx') return 'Word (.docx)';
  if (ext === '.doc') return 'Word 97-2003 (.doc)';
  if (ext === '.pdf') return 'PDF (.pdf)';
  if (ext === '.pptx') return 'PPT (.pptx)';
  if (ext === '.xlsx' || ext === '.xls') return `Excel (${ext})`;
  if (ext === '.csv' || ext === '.tsv') return `表格 (${ext})`;
  if (ext === '.md' || ext === '.markdown') return 'Markdown (.md)';
  if (ext === '.html' || ext === '.htm') return 'HTML (.html)';
  if (ext === '.rtf') return 'RTF (.rtf)';
  return item?.ext || item?.docType || '其他格式';
}

function renderCompanionBar() {
  if (!el.companionBar) return;
  const companions = Array.isArray(state.companions) ? state.companions : [];
  if (state.mode !== 'preview' || companions.length === 0) {
    el.companionBar.classList.add('hidden');
    el.companionBar.innerHTML = '';
    return;
  }
  el.companionBar.classList.remove('hidden');
  el.companionBar.innerHTML = `<span class="companion-label">同名格式一键切换：</span>`;
  for (const comp of companions) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'companion-chip';
    btn.title = comp.path;
    btn.textContent = `切换到 ${formatCompanionLabel(comp)}`;
    btn.onclick = () => openDocument(comp.path, { keepFolderSidebar: state.sidebarMode === 'folder' });
    el.companionBar.appendChild(btn);
  }
}

function renderFolderSidebar() {
  if (state.sidebarMode !== 'folder') return;
  const docs = Array.isArray(state.folderDocs) ? state.folderDocs : [];
  el.sidebar.classList.remove('hidden');
  el.sidebar.innerHTML = '';

  const title = document.createElement('div');
  title.className = 'sidebar-title';
  title.textContent = `同目录文档 (${docs.length})`;
  el.sidebar.appendChild(title);

  const filterInput = document.createElement('input');
  filterInput.id = 'folder-filter-input';
  filterInput.type = 'text';
  filterInput.className = 'input-sm folder-filter-input';
  filterInput.placeholder = '筛选同目录文件...';
  filterInput.value = state.folderFilter || '';
  el.sidebar.appendChild(filterInput);

  const listWrap = document.createElement('div');
  el.sidebar.appendChild(listWrap);

  const drawList = () => {
    const needle = (state.folderFilter || '').trim().toLowerCase();
    const filtered = needle
      ? docs.filter((d) => (d.name || '').toLowerCase().includes(needle) || (d.docType || '').toLowerCase().includes(needle))
      : docs;

    listWrap.innerHTML = '';
    if (filtered.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'doc-meta';
      empty.textContent = '无匹配文件';
      listWrap.appendChild(empty);
      return;
    }

    for (const item of filtered) {
      const btn = document.createElement('button');
      btn.type = 'button';
      const isActive = item.path === state.currentPath;
      btn.className = `folder-item ${isActive ? 'active' : ''}`;
      btn.title = `${item.name} (${formatBytes(item.size)})`;
      btn.innerHTML = `
        <div class="folder-item-main">
          <div class="folder-item-name">${escapeHtml(item.name)}</div>
        </div>
        <span class="folder-item-badge">${escapeHtml(item.docType || item.ext || 'doc')}</span>
      `;
      btn.onclick = () => openDocument(item.path, { keepFolderSidebar: true });
      listWrap.appendChild(btn);
    }
  };

  drawList();
  filterInput.addEventListener('input', (e) => {
    state.folderFilter = e.target.value;
    drawList();
  });
}

async function openHomeView(initialPayload = null) {
  cleanupPdfObserver();
  revokeImageObjectUrl();
  state.mode = 'home';
  state.currentPath = null;
  state.docType = null;
  state.docPayload = null;
  state.sidebarMode = 'none';
  state.showSidebar = false;
  state.companions = [];
  state.folderDocs = [];
  state.currentDocDir = null;
  state.folderFilter = '';
  el.sidebar.classList.add('hidden');
  el.companionBar.classList.add('hidden');
  el.companionBar.innerHTML = '';
  el.subbar.classList.add('hidden');
  el.viewport.classList.add('plain-bg');
  el.docBadge.textContent = 'HOME';
  el.docTitle.textContent = '文档预览';
  el.docMeta.textContent = '选择最近打开的文档，或浏览本地目录';
  updateToolbarVisibility();

  let data = initialPayload;
  if (!data || !data.recent) {
    try {
      const res = await callServer('app_get_history', {});
      data = res.structuredContent || { recent: [], quickDirs: [] };
    } catch (err) {
      el.viewport.innerHTML = `<div class="error-state">加载历史记录失败：${escapeHtml(err.message)}</div>`;
      return;
    }
  }

  let dirData = null;
  try {
    const dirRes = await callServer('app_list_directory', {
      dirPath: state.currentDir || undefined,
    });
    dirData = dirRes.structuredContent;
    if (dirData?.currentDir) state.currentDir = dirData.currentDir;
  } catch {
    dirData = null;
  }

  const recentList = data.recent || [];
  state.tabs = Array.isArray(data.tabs) && data.tabs.length > 0
    ? data.tabs
    : recentList.filter((item) => item.exists !== false).slice(0, MAX_TABS);
  renderDocTabs();
  renderHomeDom(recentList, data.quickDirs || dirData?.quickDirs || [], dirData);
}

function renderHomeDom(recent, quickDirs, dirData) {
  const container = document.createElement('div');
  container.className = 'home-container';

  const latestValid = recent.find((item) => item.exists !== false);
  if (latestValid) {
    const banner = document.createElement('div');
    banner.className = 'resume-banner';
    banner.innerHTML = `
      <div class="resume-banner-info">
        <div class="resume-banner-title">继续预览：${escapeHtml(latestValid.name || latestValid.path)}</div>
        <div class="resume-banner-sub">${escapeHtml(latestValid.path)}</div>
      </div>
      <button type="button" class="btn btn-sm btn-primary" id="btn-resume-latest">立即打开</button>
    `;
    banner.querySelector('#btn-resume-latest')?.addEventListener('click', () => {
      openDocument(latestValid.path);
    });
    container.appendChild(banner);
  }

  // Quick open path card
  const openCard = document.createElement('div');
  openCard.className = 'home-card';
  openCard.innerHTML = `
    <h3>打开本地文档</h3>
    <form class="path-form" id="path-open-form">
      <input id="path-open-input" type="text" placeholder="输入绝对路径或 ~/Documents/report.docx ..." />
      <button type="submit" class="btn btn-sm btn-primary">预览</button>
    </form>
  `;
  const pillRow = document.createElement('div');
  pillRow.className = 'pill-row';
  for (const q of quickDirs) {
    const btn = document.createElement('button');
    btn.className = 'btn btn-sm';
    btn.textContent = `📁 ${q.label}`;
    btn.onclick = () => browseDirectory(q.path);
    pillRow.appendChild(btn);
  }
  openCard.appendChild(pillRow);
  container.appendChild(openCard);

  // Recent docs card
  const recentCard = document.createElement('div');
  recentCard.className = 'home-card';
  recentCard.innerHTML = `<h3>最近预览 (${recent.length})</h3>`;
  if (recent.length === 0) {
    recentCard.innerHTML += `<div class="doc-meta">暂无记录。让 AI 生成文档或从下方目录中选择文件即可开始预览。</div>`;
  } else {
    const list = document.createElement('div');
    list.className = 'file-list';
    for (const item of recent) {
      const btn = document.createElement('button');
      btn.className = 'file-row';
      btn.disabled = item.exists === false;
      btn.innerHTML = `
        <div class="file-row-main">
          <span class="doc-badge">${escapeHtml(item.docType || 'doc')}</span>
          <div style="min-width:0">
            <div class="file-row-name">${escapeHtml(item.name || item.path)}</div>
            <div class="file-row-path">${escapeHtml(item.path)}</div>
          </div>
        </div>
        <div class="file-row-meta">${item.exists === false ? '已移动/不存在' : formatBytes(item.size)}</div>
      `;
      btn.onclick = () => openDocument(item.path);
      list.appendChild(btn);
    }
    recentCard.appendChild(list);
  }
  container.appendChild(recentCard);

  // Directory browser card
  if (dirData && Array.isArray(dirData.entries)) {
    const dirCard = document.createElement('div');
    dirCard.className = 'home-card';
    const headerRow = document.createElement('div');
    headerRow.style.cssText = 'display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:10px;';
    headerRow.innerHTML = `
      <h3 style="margin:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">目录：${escapeHtml(dirData.currentDir)}</h3>
    `;
    if (dirData.parentDir) {
      const upBtn = document.createElement('button');
      upBtn.className = 'btn btn-sm';
      upBtn.textContent = '⬆ 上一级';
      upBtn.onclick = () => browseDirectory(dirData.parentDir);
      headerRow.appendChild(upBtn);
    }
    dirCard.appendChild(headerRow);

    const list = document.createElement('div');
    list.className = 'file-list';
    if (dirData.entries.length === 0) {
      list.innerHTML = `<div class="doc-meta">该目录为空</div>`;
    } else {
      for (const entry of dirData.entries) {
        const btn = document.createElement('button');
        btn.className = 'file-row';
        btn.innerHTML = `
          <div class="file-row-main">
            <span>${entry.isDir ? '📁' : '📄'}</span>
            <span class="file-row-name">${escapeHtml(entry.name)}</span>
          </div>
          <div class="file-row-meta">${entry.isDir ? '文件夹' : `${entry.docType} · ${formatBytes(entry.size)}`}</div>
        `;
        btn.onclick = () => {
          if (entry.isDir) browseDirectory(entry.path);
          else openDocument(entry.path);
        };
        list.appendChild(btn);
      }
    }
    dirCard.appendChild(list);
    container.appendChild(dirCard);
  }

  el.viewport.innerHTML = '';
  el.viewport.appendChild(container);

  const form = document.getElementById('path-open-form');
  const input = document.getElementById('path-open-input');
  form?.addEventListener('submit', (e) => {
    e.preventDefault();
    const val = (input?.value || '').trim();
    if (val) openDocument(val);
  });
}

async function browseDirectory(dirPath) {
  try {
    state.currentDir = dirPath;
    const [histRes, dirRes] = await Promise.all([
      callServer('app_get_history', {}),
      callServer('app_list_directory', { dirPath }),
    ]);
    const hist = histRes.structuredContent || { recent: [], quickDirs: [] };
    const dir = dirRes.structuredContent;
    if (state.mode === 'home') {
      renderHomeDom(hist.recent || [], hist.quickDirs || dir?.quickDirs || [], dir);
    }
  } catch (err) {
    showToast(`打开目录失败：${err.message}`);
  }
}

async function openDocument(docPath, opts = {}) {
  const token = ++state.loadToken;
  cleanupPdfObserver();
  revokeImageObjectUrl();
  state.mode = 'preview';
  state.currentPath = docPath;
  state.showRaw = false;
  state.sidebarMode = opts.keepFolderSidebar ? 'folder' : 'none';
  state.showSidebar = false;
  state.companions = [];
  state.docxOutline = [];
  state.docxPdfMode = false;
  state.docxPdfPayload = null;
  state.zoom = 1.0;
  state.currentPage = opts.page || 1;
  state.currentSlide = opts.page || 1;
  state.sheetOffset = 0;
  state.sheetFilter = opts.sheetFilter ?? '';

  if (state.sidebarMode !== 'folder') {
    el.sidebar.classList.add('hidden');
  }
  renderCompanionBar();
  el.subbar.classList.add('hidden');
  el.viewport.classList.remove('plain-bg');
  el.docTitle.textContent = opts.title || docPath.split('/').pop() || '加载中...';
  el.docMeta.textContent = docPath;
  el.docBadge.textContent = '...';
  el.viewport.innerHTML = `<div class="empty-state">正在解析并加载文档...</div>`;
  updateToolbarVisibility();

  try {
    const res = await callServer('app_load_document', {
      path: docPath,
      sheet: opts.sheet || undefined,
      rowOffset: opts.rowOffset ?? 0,
      colOffset: opts.colOffset ?? 0,
      rowLimit: 200,
    });
    if (token !== state.loadToken) return;
    if (res.isError) {
      throw new Error(res.content?.[0]?.text || '加载失败');
    }
    const payload = res.structuredContent;
    if (!payload) throw new Error('服务器未返回文档数据');

    state.docPayload = payload;
    state.docType = payload.docType;
    state.currentPath = payload.path;
    state.companions = Array.isArray(payload.companions) ? payload.companions : [];
    state.folderDocs = Array.isArray(payload.folderDocs) ? payload.folderDocs : [];
    state.currentDocDir = payload.currentDir || null;
    el.docBadge.textContent = payload.docType || 'DOC';
    el.docTitle.textContent = opts.title || payload.name || '文档';
    el.docMeta.textContent = `${formatBytes(payload.size)} · ${payload.path}`;
    upsertDocTab({
      path: payload.path,
      name: payload.name,
      ext: payload.ext,
      docType: payload.docType,
      size: payload.size,
    });
    renderCompanionBar();

    if (opts.keepFolderSidebar && state.folderDocs.length > 0) {
      state.sidebarMode = 'folder';
      state.showSidebar = false;
    } else if ((payload.docType === 'pdf' && payload.toc?.length > 0) || (payload.docType === 'pptx' && payload.slides?.length > 1)) {
      state.sidebarMode = 'toc';
      state.showSidebar = true;
    } else {
      state.sidebarMode = 'none';
      state.showSidebar = false;
    }

    updateToolbarVisibility();
    await renderCurrentDocument(token);
    if (token === state.loadToken && state.sidebarMode === 'folder') {
      renderFolderSidebar();
    }
  } catch (err) {
    if (token !== state.loadToken) return;
    el.viewport.innerHTML = `<div class="error-state">无法预览文档：${escapeHtml(err.message)}</div>`;
    updateToolbarVisibility();
  }
}

async function renderCurrentDocument(token) {
  const payload = state.docPayload;
  if (!payload) return;

  cleanupPdfObserver();
  el.subbar.classList.add('hidden');
  el.subbar.innerHTML = '';

  if (payload.docType === 'too_large') {
    el.viewport.classList.add('plain-bg');
    el.viewport.innerHTML = `
      <div class="empty-state">
        <p>${escapeHtml(payload.message || '文件过大，无法在内联窗口加载。')}</p>
        <p>请点击右上角 <strong>Quick Look</strong> 或 <strong>打开</strong> 直接在原生应用中查看。</p>
      </div>`;
    return;
  }

  switch (payload.docType) {
    case 'docx':
      if (state.docxPdfMode && state.docxPdfPayload) {
        await renderDocxHiFiPdf(payload, token);
      } else {
        await renderDocx(payload, token);
      }
      break;
    case 'doc':
      renderHtmlOrRtf(payload);
      break;
    case 'pdf':
      await renderPdf(payload, token);
      break;
    case 'spreadsheet':
      renderSpreadsheet(payload);
      break;
    case 'pptx':
      renderPptx(payload);
      break;
    case 'markdown':
      renderMarkdown(payload);
      break;
    case 'html':
    case 'rtf':
      renderHtmlOrRtf(payload);
      break;
    case 'svg':
      renderSvg(payload);
      break;
    case 'image':
      await renderImage(payload, token);
      break;
    default:
      renderCode(payload);
      break;
  }
}

function extractDocxOutline(bodyHost) {
  const outline = [];
  const seenNodes = new Set();
  const pushHeading = (node, level) => {
    if (!node || seenNodes.has(node)) return;
    const text = (node.textContent || '').replace(/\s+/g, ' ').trim();
    if (!text || text.length > 120) return;
    seenNodes.add(node);
    outline.push({ level: Math.max(1, Math.min(4, level)), text, el: node });
  };

  bodyHost
    .querySelectorAll('h1, h2, h3, h4, p[class*="heading" i], p[class*="title" i]')
    .forEach((node) => {
      const tag = node.tagName.toLowerCase();
      let level = 1;
      if (tag.startsWith('h')) {
        level = Number(tag.slice(1)) || 1;
      } else {
        const m = String(node.className || '').match(/heading[_-]?([1-4])/i);
        level = m ? Number(m[1]) : 1;
      }
      pushHeading(node, level);
    });

  if (outline.length < 2) {
    const headingRegex = /^(第[一二三四五六七八九十百0-9]+[章部分节]|([0-9]+(?:\.[0-9]+){0,2})[\s、.．]\S|([一二三四五六七八九十]+)[、.．]\S)/;
    bodyHost.querySelectorAll('section.docx p').forEach((p) => {
      if (outline.length >= 200) return;
      const text = (p.textContent || '').replace(/\s+/g, ' ').trim();
      if (text.length < 2 || text.length > 70) return;
      if (headingRegex.test(text)) {
        const dotCount = (text.match(/\./g) || []).length;
        const level = text.startsWith('第') ? 1 : Math.min(3, dotCount + 1);
        pushHeading(p, level);
      }
    });
  }

  return outline.slice(0, 200);
}

function renderDocxSidebar() {
  if (state.sidebarMode === 'folder') return;
  if (!state.showSidebar || state.sidebarMode !== 'toc') {
    el.sidebar.classList.add('hidden');
    return;
  }
  el.sidebar.classList.remove('hidden');
  el.sidebar.innerHTML = '';

  const title = document.createElement('div');
  title.className = 'sidebar-title';
  title.textContent = `文档大纲 (${state.docxOutline.length})`;
  el.sidebar.appendChild(title);

  if (state.docxOutline.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'doc-meta';
    empty.textContent = '未识别到标题层级';
    el.sidebar.appendChild(empty);
    return;
  }

  for (const item of state.docxOutline) {
    const btn = document.createElement('button');
    btn.className = 'toc-item';
    btn.style.paddingLeft = `${8 + Math.max(0, (item.level - 1) * 12)}px`;
    btn.textContent = item.text;
    btn.title = item.text;
    btn.onclick = () => item.el?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    el.sidebar.appendChild(btn);
  }
}

function attachDocxSearchToolbar(payload, bodyHost, token) {
  el.subbar.classList.remove('hidden');
  el.subbar.innerHTML = `
    <form class="subbar-group" id="docx-search-form">
      <input id="docx-search-input" class="input-sm" type="text" placeholder="搜索 Word 正文..." style="width:190px" />
      <button type="submit" class="btn btn-sm">搜索</button>
      <button type="button" id="docx-search-prev" class="btn btn-sm hidden">▲</button>
      <button type="button" id="docx-search-next" class="btn btn-sm hidden">▼</button>
      <span id="docx-search-count" class="doc-meta"></span>
    </form>
    <div class="subbar-group" id="docx-mode-group"></div>
  `;

  if (payload.hasLibreOffice) {
    const modeGroup = document.getElementById('docx-mode-group');
    const hifiBtn = document.createElement('button');
    hifiBtn.type = 'button';
    hifiBtn.id = 'docx-hifi-btn';
    hifiBtn.className = 'btn btn-sm btn-primary';
    hifiBtn.textContent = '高保真排版 (PDF)';
    hifiBtn.onclick = async () => {
      hifiBtn.disabled = true;
      hifiBtn.textContent = '正在调用 LibreOffice 转换...';
      try {
        if (!state.docxPdfPayload) {
          const res = await callServer('app_docx_to_pdf_info', { path: payload.path });
          if (token !== state.loadToken) return;
          if (res.isError) throw new Error(res.content?.[0]?.text || '转换失败');
          const info = res.structuredContent;
          if (!info?.pdfPath) throw new Error('未返回转换后的 PDF 路径');
          state.docxPdfPayload = {
            ...info,
            path: info.pdfPath,
            size: payload.size,
            isDocxHifi: true,
          };
        }
        state.docxPdfMode = true;
        state.zoom = 1.0;
        updateToolbarVisibility();
        await renderDocxHiFiPdf(payload, token);
      } catch (err) {
        hifiBtn.disabled = false;
        hifiBtn.textContent = '高保真排版 (PDF)';
        showToast(`LibreOffice 转换失败：${err.message}`);
      }
    };
    modeGroup?.appendChild(hifiBtn);
  }

  let hits = [];
  let activeIdx = -1;

  const clearHighlights = () => {
    bodyHost.querySelectorAll('mark.docx-search-hit').forEach((mark) => {
      mark.replaceWith(document.createTextNode(mark.textContent || ''));
    });
    bodyHost.normalize();
    hits = [];
    activeIdx = -1;
  };

  const updateActiveHit = (idx) => {
    const countEl = document.getElementById('docx-search-count');
    const prevBtn = document.getElementById('docx-search-prev');
    const nextBtn = document.getElementById('docx-search-next');
    if (hits.length === 0) {
      prevBtn?.classList.add('hidden');
      nextBtn?.classList.add('hidden');
      if (countEl) countEl.textContent = '';
      return;
    }
    hits.forEach((m) => m.classList.remove('active'));
    activeIdx = ((idx % hits.length) + hits.length) % hits.length;
    const cur = hits[activeIdx];
    cur.classList.add('active');
    cur.scrollIntoView({ behavior: 'smooth', block: 'center' });
    prevBtn?.classList.remove('hidden');
    nextBtn?.classList.remove('hidden');
    if (countEl) countEl.textContent = `${activeIdx + 1} / ${hits.length}`;
  };

  const runSearch = (query) => {
    clearHighlights();
    const needle = (query || '').trim();
    if (!needle) {
      updateActiveHit(0);
      return;
    }
    const lowerNeedle = needle.toLowerCase();
    const walker = document.createTreeWalker(bodyHost, NodeFilter.SHOW_TEXT, {
      acceptNode(node) {
        if (!node.nodeValue || !node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
        if (node.parentElement?.closest('style, script, mark, svg')) {
          return NodeFilter.FILTER_REJECT;
        }
        return node.nodeValue.toLowerCase().includes(lowerNeedle)
          ? NodeFilter.FILTER_ACCEPT
          : NodeFilter.FILTER_REJECT;
      },
    });
    const textNodes = [];
    let n;
    while ((n = walker.nextNode())) {
      textNodes.push(n);
    }

    for (const node of textNodes) {
      if (hits.length >= 200) break;
      const val = node.nodeValue || '';
      const lowerVal = val.toLowerCase();
      let pos = 0;
      let matchIdx = lowerVal.indexOf(lowerNeedle, pos);
      if (matchIdx === -1) continue;

      const frag = document.createDocumentFragment();
      while (matchIdx !== -1 && hits.length < 200) {
        if (matchIdx > pos) {
          frag.appendChild(document.createTextNode(val.slice(pos, matchIdx)));
        }
        const mark = document.createElement('mark');
        mark.className = 'docx-search-hit';
        mark.textContent = val.slice(matchIdx, matchIdx + needle.length);
        frag.appendChild(mark);
        hits.push(mark);
        pos = matchIdx + needle.length;
        matchIdx = lowerVal.indexOf(lowerNeedle, pos);
      }
      if (pos < val.length) {
        frag.appendChild(document.createTextNode(val.slice(pos)));
      }
      node.parentNode?.replaceChild(frag, node);
    }

    if (hits.length === 0) {
      const countEl = document.getElementById('docx-search-count');
      if (countEl) countEl.textContent = '0 处匹配';
      document.getElementById('docx-search-prev')?.classList.add('hidden');
      document.getElementById('docx-search-next')?.classList.add('hidden');
      showToast('未找到匹配文本');
    } else {
      updateActiveHit(0);
    }
  };

  document.getElementById('docx-search-form')?.addEventListener('submit', (e) => {
    e.preventDefault();
    const q = document.getElementById('docx-search-input')?.value || '';
    runSearch(q);
  });
  document.getElementById('docx-search-prev')?.addEventListener('click', () => updateActiveHit(activeIdx - 1));
  document.getElementById('docx-search-next')?.addEventListener('click', () => updateActiveHit(activeIdx + 1));
}

async function renderDocxHiFiPdf(docxPayload, token) {
  if (!state.docxPdfPayload) return;
  await renderPdf(state.docxPdfPayload, token);
  if (token !== state.loadToken) return;
  el.docMeta.textContent = `Word 高保真排版 (PDF) · 共 ${state.docxPdfPayload.pageCount || 0} 页 · ${formatBytes(docxPayload.size)} · ${docxPayload.path}`;
  const backBtn = document.createElement('button');
  backBtn.type = 'button';
  backBtn.className = 'btn btn-sm btn-primary';
  backBtn.textContent = '返回极速 Word 视图';
  backBtn.onclick = async () => {
    state.docxPdfMode = false;
    state.zoom = 1.0;
    updateToolbarVisibility();
    await renderDocx(docxPayload, token);
  };
  el.subbar.appendChild(backBtn);
}

async function renderDocx(payload, token) {
  el.viewport.classList.remove('plain-bg');
  hideTocSidebarIfNotFolder();

  let bytes = payload._cachedBytes;
  if (!bytes) {
    if (payload.chunked) {
      el.viewport.classList.add('plain-bg');
      el.viewport.innerHTML = `
        <div class="empty-state">
          <div id="docx-load-text">正在分片加载 Word 文档（${formatBytes(payload.size)}）... 0%</div>
          <div class="progress-bar-track"><div id="docx-load-fill" class="progress-bar-fill" style="width:0%"></div></div>
        </div>
      `;
      bytes = await loadChunkedBinary(payload, token, 'Word 文档', (done, total, loaded, all) => {
        const pct = Math.min(100, Math.round((loaded / Math.max(1, all)) * 100));
        const txt = document.getElementById('docx-load-text');
        const fill = document.getElementById('docx-load-fill');
        if (txt) txt.textContent = `正在分片加载 Word 文档（${done}/${total} 片 · ${formatBytes(loaded)} / ${formatBytes(all)}）... ${pct}%`;
        if (fill) fill.style.width = `${pct}%`;
      });
      if (!bytes || token !== state.loadToken) return;
      payload._cachedBytes = bytes;
    } else if (payload.base64) {
      bytes = base64ToUint8Array(payload.base64);
      payload._cachedBytes = bytes;
    } else {
      throw new Error('缺少 Word 文档内容');
    }
  }

  el.viewport.classList.remove('plain-bg');
  const vw = el.viewport.clientWidth || 720;
  if (vw < 860 && state.zoom === 1.0) {
    state.zoom = Math.max(0.55, Math.min(1.0, Math.round(((vw - 40) / 810) * 100) / 100));
    updateToolbarVisibility();
  }

  el.viewport.innerHTML = `
    <div class="paper-desk">
      <div id="docx-zoom-host" class="docx-zoom-host" style="zoom:${state.zoom}">
        <div id="docx-style-host"></div>
        <div id="docx-body-host"></div>
      </div>
    </div>
  `;
  const bodyHost = document.getElementById('docx-body-host');
  const styleHost = document.getElementById('docx-style-host');
  try {
    await renderAsync(bytes.slice().buffer, bodyHost, styleHost, {
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      useBase64URL: true,
    });
    if (token !== state.loadToken) return;
    const pageCount = bodyHost.querySelectorAll('section.docx').length;
    if (pageCount > 0) {
      el.docMeta.textContent = `Word 文档 · ${pageCount} 页 · ${formatBytes(payload.size)} · ${payload.path}`;
    }
    state.docxOutline = extractDocxOutline(bodyHost);
    attachDocxSearchToolbar(payload, bodyHost, token);
    if (state.sidebarMode === 'toc' && state.showSidebar) {
      renderDocxSidebar();
    }
  } catch (err) {
    if (token !== state.loadToken) return;
    try {
      const fbRes = await callServer('app_docx_fallback_html', { path: payload.path });
      if (token !== state.loadToken) return;
      const fbHtml = fbRes.structuredContent?.html;
      if (!fbRes.isError && fbHtml) {
        el.viewport.innerHTML = `
          <div class="fallback-banner">
            <span>Word 完整排版渲染失败（${escapeHtml(err?.message || String(err))}），已自动切换为 macOS textutil 兼容预览</span>
            <div class="subbar-group">
              <button type="button" class="btn btn-sm btn-primary" id="docx-fb-ql">Quick Look</button>
              <button type="button" class="btn btn-sm" id="docx-fb-open">默认应用打开</button>
            </div>
          </div>
          <div class="paper-desk">
            <div class="paper-sheet markdown-body">${sanitizeHtml(fbHtml)}</div>
          </div>
        `;
        document.getElementById('docx-fb-ql')?.addEventListener('click', () => openExternally('quicklook'));
        document.getElementById('docx-fb-open')?.addEventListener('click', () => openExternally('default'));
        return;
      }
    } catch {
      // Fall through to full error card
    }
    el.viewport.classList.add('plain-bg');
    el.viewport.innerHTML = `
      <div class="error-state">
        <p>Word 渲染失败：${escapeHtml(err?.message || String(err))}</p>
        <div style="display:inline-flex;gap:8px;margin-top:8px;">
          <button type="button" class="btn btn-sm btn-primary" id="docx-fallback-ql">使用 Quick Look 预览</button>
          <button type="button" class="btn btn-sm" id="docx-fallback-open">使用默认应用打开</button>
        </div>
      </div>
    `;
    document.getElementById('docx-fallback-ql')?.addEventListener('click', () => openExternally('quicklook'));
    document.getElementById('docx-fallback-open')?.addEventListener('click', () => openExternally('default'));
  }
}

async function renderPdf(payload, token) {
  const pageCount = payload.pageCount || 0;
  const pageSizes = payload.pageSizes || [];
  el.viewport.classList.remove('plain-bg');
  el.docMeta.textContent = `PDF · 共 ${pageCount} 页 · ${formatBytes(payload.size)} · ${payload.path}`;

  // Subbar: pagination + search
  el.subbar.classList.remove('hidden');
  el.subbar.innerHTML = `
    <div class="subbar-group">
      <button id="pdf-prev" class="btn btn-sm">上一页</button>
      <span class="doc-meta">第 <input id="pdf-page-input" class="input-sm" type="number" min="1" max="${pageCount}" value="${state.currentPage}" style="width:58px" /> / ${pageCount} 页</span>
      <button id="pdf-next" class="btn btn-sm">下一页</button>
    </div>
    <form class="subbar-group" id="pdf-search-form">
      <input id="pdf-search-input" class="input-sm" type="text" placeholder="搜索 PDF 正文..." style="width:180px" />
      <button type="submit" class="btn btn-sm">搜索</button>
    </form>
  `;

  renderPdfSidebar(payload.toc || [], []);

  const desk = document.createElement('div');
  desk.className = 'pdf-desk';
  const baseWidth = Math.max(360, Math.min(820, (el.viewport.clientWidth || 720) - 48)) * state.zoom;

  const cards = [];
  for (let i = 1; i <= pageCount; i++) {
    const sz = pageSizes[i - 1] || { width: 595, height: 842 };
    const ratio = sz.height / (sz.width || 595);
    const card = document.createElement('div');
    card.className = 'pdf-page-card';
    card.dataset.page = String(i);
    card.style.width = `${Math.round(baseWidth)}px`;
    card.style.height = `${Math.round(baseWidth * ratio)}px`;
    card.innerHTML = `<div class="pdf-page-placeholder">第 ${i} 页加载中...</div><span class="pdf-page-num">${i} / ${pageCount}</span>`;
    desk.appendChild(card);
    cards.push(card);
  }

  el.viewport.innerHTML = '';
  el.viewport.appendChild(desk);

  const renderedPages = new Set();
  const renderScale = Math.max(1.0, Math.min(2.6, 1.5 * state.zoom));

  async function loadPageCard(card) {
    const pageNum = Number(card.dataset.page);
    if (renderedPages.has(pageNum) || token !== state.loadToken) return;
    renderedPages.add(pageNum);
    try {
      const res = await callServer('app_render_pdf_page', {
        path: payload.path,
        page: pageNum,
        scale: renderScale,
      });
      if (token !== state.loadToken) return;
      const data = res.structuredContent;
      if (!data?.base64) throw new Error('空页面数据');
      card.innerHTML = `
        <img src="data:${data.mimeType};base64,${data.base64}" alt="Page ${pageNum}" />
        <span class="pdf-page-num">${pageNum} / ${pageCount}</span>
      `;
    } catch (err) {
      renderedPages.delete(pageNum);
      card.innerHTML = `<div class="pdf-page-placeholder">第 ${pageNum} 页渲染失败：${escapeHtml(err.message)}</div>`;
    }
  }

  state.pdfObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (entry.isIntersecting) {
          const card = entry.target;
          const p = Number(card.dataset.page);
          state.currentPage = p;
          const pageInput = document.getElementById('pdf-page-input');
          if (pageInput && document.activeElement !== pageInput) {
            pageInput.value = String(p);
          }
          loadPageCard(card);
        }
      }
    },
    { root: el.viewport, rootMargin: '320px 0px' },
  );

  for (const card of cards) {
    state.pdfObserver.observe(card);
  }

  const jumpTo = (p) => {
    const targetPage = Math.max(1, Math.min(pageCount, Number(p) || 1));
    state.currentPage = targetPage;
    const card = cards[targetPage - 1];
    if (card) {
      card.scrollIntoView({ behavior: 'smooth', block: 'start' });
      loadPageCard(card);
    }
    const pageInput = document.getElementById('pdf-page-input');
    if (pageInput) pageInput.value = String(targetPage);
  };

  document.getElementById('pdf-prev')?.addEventListener('click', () => jumpTo(state.currentPage - 1));
  document.getElementById('pdf-next')?.addEventListener('click', () => jumpTo(state.currentPage + 1));
  document.getElementById('pdf-page-input')?.addEventListener('change', (e) => jumpTo(e.target.value));

  document.getElementById('pdf-search-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const q = (document.getElementById('pdf-search-input')?.value || '').trim();
    if (!q) {
      renderPdfSidebar(payload.toc || [], [], jumpTo);
      return;
    }
    try {
      const sRes = await callServer('app_search_pdf', { path: payload.path, query: q });
      const matches = sRes.structuredContent?.matches || [];
      state.sidebarMode = 'toc';
      state.showSidebar = true;
      updateToolbarVisibility();
      renderPdfSidebar(payload.toc || [], matches, jumpTo, q);
      if (matches.length > 0) jumpTo(matches[0].page);
      else showToast('未找到匹配文本');
    } catch (err) {
      showToast(`搜索失败：${err.message}`);
    }
  });

  if (state.currentPage > 1) {
    setTimeout(() => jumpTo(state.currentPage), 40);
  }
}

function renderPdfSidebar(toc, matches, onJump = null, query = '') {
  if (state.sidebarMode === 'folder') {
    return;
  }
  if (!state.showSidebar || state.sidebarMode !== 'toc') {
    el.sidebar.classList.add('hidden');
    return;
  }
  el.sidebar.classList.remove('hidden');
  el.sidebar.innerHTML = '';

  const jump = onJump || ((p) => {
    const card = el.viewport.querySelector(`.pdf-page-card[data-page="${p}"]`);
    if (card) card.scrollIntoView({ behavior: 'smooth', block: 'start' });
  });

  if (query) {
    const title = document.createElement('div');
    title.className = 'sidebar-title';
    title.textContent = `搜索结果 (${matches.length})`;
    el.sidebar.appendChild(title);
    for (const m of matches) {
      const btn = document.createElement('button');
      btn.className = 'search-match-item';
      btn.innerHTML = `<strong>第 ${m.page} 页</strong><div class="doc-meta" style="white-space:normal">${escapeHtml(m.snippet)}</div>`;
      btn.onclick = () => jump(m.page);
      el.sidebar.appendChild(btn);
    }
  }

  const tocTitle = document.createElement('div');
  tocTitle.className = 'sidebar-title';
  tocTitle.style.marginTop = query ? '12px' : '0';
  tocTitle.textContent = '文档目录';
  el.sidebar.appendChild(tocTitle);

  if (!toc || toc.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'doc-meta';
    empty.textContent = '此 PDF 未嵌入目录书签';
    el.sidebar.appendChild(empty);
  } else {
    for (const item of toc) {
      const btn = document.createElement('button');
      btn.className = 'toc-item';
      btn.style.paddingLeft = `${8 + Math.max(0, (item.level - 1) * 12)}px`;
      btn.textContent = `${item.title} (${item.page})`;
      btn.onclick = () => jump(item.page);
      el.sidebar.appendChild(btn);
    }
  }
}

function renderSpreadsheet(payload) {
  hideTocSidebarIfNotFolder();
  el.viewport.classList.add('plain-bg');
  const sheets = payload.sheetNames || [];
  const rows = payload.rows || [];
  const totalRows = payload.totalRows || 0;
  const rowOffset = payload.rowOffset || 0;
  const rowLimit = payload.rowLimit || 200;
  const { colOffset = 0, colLimit = 64, firstRow = 0, firstCol = 0 } = payload;
  const turnPage = (row, col) => openDocument(payload.path, {
    sheet: payload.activeSheet, rowOffset: row, colOffset: col, sheetFilter: state.sheetFilter,
  });

  el.docMeta.textContent = `表格 · ${payload.activeSheet || 'Sheet1'} · 共 ${totalRows} 行 × ${payload.totalCols} 列 · ${formatBytes(payload.size)}`;

  el.subbar.classList.remove('hidden');
  el.subbar.innerHTML = '';

  const tabGroup = document.createElement('div');
  tabGroup.className = 'sheet-tabs';
  for (const sName of sheets) {
    const btn = document.createElement('button');
    btn.className = `btn btn-sm ${sName === payload.activeSheet ? 'btn-active' : ''}`;
    btn.textContent = sName;
    btn.onclick = () => openDocument(payload.path, { sheet: sName });
    tabGroup.appendChild(btn);
  }

  const rightGroup = document.createElement('div');
  rightGroup.className = 'subbar-group';
  rightGroup.innerHTML = `
    <input id="sheet-filter" class="input-sm" type="text" placeholder="筛选当前页行..." value="${escapeHtml(state.sheetFilter)}" style="width:150px" />
    <button id="sheet-prev" class="btn btn-sm" ${rowOffset <= 0 ? 'disabled' : ''}>上一页</button>
    <span class="doc-meta">${totalRows === 0 ? 0 : rowOffset + 1}–${Math.min(totalRows, rowOffset + rows.length)} / ${totalRows}</span>
    <button id="sheet-next" class="btn btn-sm" ${rowOffset + rows.length >= totalRows ? 'disabled' : ''}>下一页</button>
  `;

  if (payload.totalCols > colLimit) {
    const columns = document.createElement('div');
    columns.className = 'subbar-group';
    for (const [label, delta] of [['前一组列', -colLimit], ['后一组列', colLimit]]) {
      const button = document.createElement('button');
      button.className = 'btn btn-sm';
      button.textContent = label;
      button.disabled = delta < 0 ? colOffset === 0 : colOffset + colLimit >= payload.totalCols;
      button.onclick = () => turnPage(rowOffset, Math.max(0, colOffset + delta));
      columns.appendChild(button);
    }
    rightGroup.prepend(columns);
  }

  el.subbar.appendChild(tabGroup);
  el.subbar.appendChild(rightGroup);

  const drawTable = (filterText) => {
    const needle = (filterText || '').trim().toLowerCase();
    const wrap = document.createElement('div');
    wrap.className = 'sheet-wrap';
    if (rows.length === 0) {
      wrap.innerHTML = `<div class="empty-state">工作表为空</div>`;
      el.viewport.innerHTML = '';
      el.viewport.appendChild(wrap);
      return;
    }

    const colCount = Math.max(...rows.map((r) => r.length));
    const colLabel = (idx) => {
      let s = '';
      let n = idx;
      while (n >= 0) {
        s = String.fromCharCode((n % 26) + 65) + s;
        n = Math.floor(n / 26) - 1;
      }
      return s;
    };

    const table = document.createElement('table');
    table.className = 'sheet-table';
    const thead = document.createElement('thead');
    const headTr = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'sheet-row-idx';
    corner.textContent = '#';
    headTr.appendChild(corner);

    const headers = payload.headers ?? rows[0];
    for (let c = 0; c < colCount; c++) {
      const th = document.createElement('th');
      const headerVal = headers[c] !== undefined && String(headers[c]).trim() !== ''
        ? `${colLabel(firstCol + colOffset + c)}: ${headers[c]}`
        : colLabel(firstCol + colOffset + c);
      th.textContent = headerVal;
      th.title = headerVal;
      headTr.appendChild(th);
    }
    thead.appendChild(headTr);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    const startIdx = rowOffset === 0 ? 1 : 0;
    for (let i = startIdx; i < rows.length; i++) {
      const r = rows[i] || [];
      if (needle && !r.some((cell) => String(cell ?? '').toLowerCase().includes(needle))) {
        continue;
      }
      const tr = document.createElement('tr');
      const idxTd = document.createElement('td');
      idxTd.className = 'sheet-row-idx';
      idxTd.textContent = String(firstRow + rowOffset + i + 1);
      tr.appendChild(idxTd);
      for (let c = 0; c < colCount; c++) {
        const td = document.createElement('td');
        const text = r[c] == null ? '' : String(r[c]);
        td.textContent = text;
        td.title = text;
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    wrap.innerHTML = '';
    wrap.appendChild(table);
    el.viewport.innerHTML = '';
    el.viewport.appendChild(wrap);
  };

  drawTable(state.sheetFilter);

  document.getElementById('sheet-filter')?.addEventListener('input', (e) => {
    state.sheetFilter = e.target.value;
    drawTable(state.sheetFilter);
  });
  document.getElementById('sheet-prev')?.addEventListener('click', () => {
    turnPage(Math.max(0, rowOffset - rowLimit), colOffset);
  });
  document.getElementById('sheet-next')?.addEventListener('click', () => {
    turnPage(rowOffset + rowLimit, colOffset);
  });
}

function renderPptx(payload) {
  const slides = payload.slides || [];
  const total = slides.length;
  el.viewport.classList.remove('plain-bg');
  el.docMeta.textContent = `PPTX · 共 ${total} 页幻灯片 · ${formatBytes(payload.size)} · ${payload.path}`;

  if (total === 0) {
    el.viewport.innerHTML = `<div class="empty-state">此演示文稿不包含幻灯片</div>`;
    return;
  }

  state.currentSlide = Math.max(1, Math.min(total, state.currentSlide));

  el.subbar.classList.remove('hidden');
  el.subbar.innerHTML = `
    <div class="subbar-group">
      <button id="pptx-prev" class="btn btn-sm">◀ 上一页</button>
      <span class="doc-meta" id="pptx-counter">第 ${state.currentSlide} / ${total} 页</span>
      <button id="pptx-next" class="btn btn-sm">下一页 ▶</button>
    </div>
  `;

  const renderSlide = (idx) => {
    state.currentSlide = Math.max(1, Math.min(total, idx));
    const slide = slides[state.currentSlide - 1];
    const counter = document.getElementById('pptx-counter');
    if (counter) counter.textContent = `第 ${state.currentSlide} / ${total} 页`;

    if (state.sidebarMode === 'toc' && state.showSidebar) {
      el.sidebar.classList.remove('hidden');
      el.sidebar.innerHTML = `<div class="sidebar-title">幻灯片列表 (${total})</div>`;
      slides.forEach((s) => {
        const btn = document.createElement('button');
        btn.className = `toc-item ${s.index === state.currentSlide ? 'active' : ''}`;
        btn.textContent = `${s.index}. ${s.title || '无标题幻灯片'}`;
        btn.onclick = () => renderSlide(s.index);
        el.sidebar.appendChild(btn);
      });
    } else {
      hideTocSidebarIfNotFolder();
    }

    const wrap = document.createElement('div');
    wrap.className = 'pptx-stage-wrap';

    const stage = document.createElement('div');
    stage.className = 'pptx-slide';
    if (slide.title) {
      const h = document.createElement('h2');
      h.className = 'pptx-slide-title';
      h.textContent = slide.title;
      stage.appendChild(h);
    }

    for (const shape of slide.shapes || []) {
      if (shape.type === 'text') {
        for (const p of shape.paragraphs || []) {
          const div = document.createElement('div');
          div.className = 'pptx-bullet';
          div.style.paddingLeft = `${(p.level || 0) * 18}px`;
          div.textContent = `${p.level > 0 ? '◦ ' : '• '}${p.text}`;
          stage.appendChild(div);
        }
      } else if (shape.type === 'table') {
        const tbl = document.createElement('table');
        tbl.className = 'pptx-table';
        (shape.rows || []).forEach((row, rIdx) => {
          const tr = document.createElement('tr');
          row.forEach((cell) => {
            const td = document.createElement(rIdx === 0 ? 'th' : 'td');
            td.textContent = cell;
            tr.appendChild(td);
          });
          tbl.appendChild(tr);
        });
        stage.appendChild(tbl);
      } else if (shape.type === 'image') {
        const img = document.createElement('img');
        img.className = 'pptx-img';
        img.src = shape.dataUrl;
        img.alt = shape.name || 'Slide image';
        stage.appendChild(img);
      }
    }

    if (!slide.title && (!slide.shapes || slide.shapes.length === 0)) {
      stage.innerHTML = `<div class="empty-state">空白幻灯片</div>`;
    }

    wrap.appendChild(stage);

    if (slide.notes) {
      const notes = document.createElement('div');
      notes.className = 'pptx-notes';
      notes.innerHTML = `<strong>演讲者备注：</strong>${escapeHtml(slide.notes)}`;
      wrap.appendChild(notes);
    }

    el.viewport.innerHTML = '';
    el.viewport.appendChild(wrap);
  };

  renderSlide(state.currentSlide);
  document.getElementById('pptx-prev')?.addEventListener('click', () => renderSlide(state.currentSlide - 1));
  document.getElementById('pptx-next')?.addEventListener('click', () => renderSlide(state.currentSlide + 1));
}

function renderMarkdown(payload) {
  const raw = payload.text || '';
  if (state.showRaw) {
    hideTocSidebarIfNotFolder();
    el.viewport.classList.add('plain-bg');
    el.viewport.innerHTML = `<pre class="code-view"><code class="hljs">${hljs.highlight(raw, { language: 'markdown' }).value}</code></pre>`;
    return;
  }

  el.viewport.classList.remove('plain-bg');
  const renderedHtml = sanitizeHtml(marked.parse(raw));
  const desk = document.createElement('div');
  desk.className = 'paper-desk';
  const paper = document.createElement('article');
  paper.className = 'paper-sheet markdown-body';
  paper.innerHTML = renderedHtml;

  // Highlight fenced code blocks
  paper.querySelectorAll('pre code').forEach((block) => {
    const langClass = Array.from(block.classList).find((c) => c.startsWith('language-'));
    const lang = langClass ? langClass.slice('language-'.length) : '';
    if (lang && hljs.getLanguage(lang)) {
      block.innerHTML = hljs.highlight(block.textContent || '', { language: lang }).value;
    } else {
      block.innerHTML = hljs.highlightAuto(block.textContent || '').value;
    }
    block.classList.add('hljs');
  });

  // Extract headings for TOC
  const headings = Array.from(paper.querySelectorAll('h1, h2, h3, h4'));
  headings.forEach((h, i) => {
    h.id = `md-heading-${i}`;
  });

  if (state.sidebarMode === 'toc' && state.showSidebar) {
    el.sidebar.classList.remove('hidden');
    el.sidebar.innerHTML = `<div class="sidebar-title">大纲 (${headings.length})</div>`;
    if (headings.length === 0) {
      el.sidebar.innerHTML += `<div class="doc-meta">无标题层级</div>`;
    } else {
      headings.forEach((h) => {
        const level = Number(h.tagName.slice(1)) || 1;
        const btn = document.createElement('button');
        btn.className = 'toc-item';
        btn.style.paddingLeft = `${8 + (level - 1) * 12}px`;
        btn.textContent = h.textContent || '';
        btn.onclick = () => h.scrollIntoView({ behavior: 'smooth', block: 'start' });
        el.sidebar.appendChild(btn);
      });
    }
  } else {
    hideTocSidebarIfNotFolder();
  }

  desk.appendChild(paper);
  el.viewport.innerHTML = '';
  el.viewport.appendChild(desk);
}

function renderHtmlOrRtf(payload) {
  hideTocSidebarIfNotFolder();
  const raw = payload.html || payload.text || '';
  if (state.showRaw && payload.docType === 'html') {
    el.viewport.classList.add('plain-bg');
    el.viewport.innerHTML = `<pre class="code-view"><code class="hljs">${hljs.highlight(raw, { language: 'xml' }).value}</code></pre>`;
    return;
  }
  el.viewport.classList.remove('plain-bg');
  const noteBanner = payload.renderNote
    ? `<div class="fallback-banner"><span>${escapeHtml(payload.renderNote)}</span></div>`
    : '';
  el.viewport.innerHTML = `
    ${noteBanner}
    <div class="paper-desk">
      <div class="paper-sheet markdown-body">${sanitizeHtml(raw)}</div>
    </div>
  `;
}

function renderSvg(payload) {
  hideTocSidebarIfNotFolder();
  const raw = payload.text || '';
  if (state.showRaw) {
    el.viewport.classList.add('plain-bg');
    el.viewport.innerHTML = `<pre class="code-view"><code class="hljs">${hljs.highlight(raw, { language: 'xml' }).value}</code></pre>`;
    return;
  }
  el.viewport.classList.remove('plain-bg');
  const stage = document.createElement('div');
  stage.className = `media-stage ${state.checkerboard ? 'checkerboard' : ''}`;
  const box = document.createElement('div');
  box.className = 'svg-preview-box';
  box.style.transform = `scale(${state.zoom})`;
  box.style.transformOrigin = 'center center';
  box.innerHTML = sanitizeSvg(raw);
  stage.appendChild(box);
  el.viewport.innerHTML = '';
  el.viewport.appendChild(stage);
}

async function renderImage(payload, token) {
  hideTocSidebarIfNotFolder();
  let src = payload._cachedBlobUrl || payload.dataUrl;
  if (!src && payload.chunked) {
    el.viewport.classList.add('plain-bg');
    el.viewport.innerHTML = `
      <div class="empty-state">
        <div id="img-load-text">正在分片加载图片（${formatBytes(payload.size)}）... 0%</div>
        <div class="progress-bar-track"><div id="img-load-fill" class="progress-bar-fill" style="width:0%"></div></div>
      </div>
    `;
    const bytes = await loadChunkedBinary(payload, token, '图片', (done, total, loaded, all) => {
      const pct = Math.min(100, Math.round((loaded / Math.max(1, all)) * 100));
      const txt = document.getElementById('img-load-text');
      const fill = document.getElementById('img-load-fill');
      if (txt) txt.textContent = `正在分片加载图片（${done}/${total} 片）... ${pct}%`;
      if (fill) fill.style.width = `${pct}%`;
    });
    if (!bytes || token !== state.loadToken) return;
    revokeImageObjectUrl();
    src = URL.createObjectURL(new Blob([bytes], { type: payload.mimeType || 'image/png' }));
    state.imageObjectUrl = src;
    payload._cachedBlobUrl = src;
  }

  el.viewport.classList.remove('plain-bg');
  const stage = document.createElement('div');
  stage.className = `media-stage ${state.checkerboard ? 'checkerboard' : ''}`;
  const img = document.createElement('img');
  img.src = src;
  img.alt = payload.name || 'Image';
  img.style.transform = `scale(${state.zoom})`;
  img.style.transformOrigin = 'center center';
  stage.appendChild(img);
  el.viewport.innerHTML = '';
  el.viewport.appendChild(stage);
}

function renderCode(payload) {
  hideTocSidebarIfNotFolder();
  el.viewport.classList.add('plain-bg');
  let text = payload.text || '';
  const ext = (payload.ext || '').replace(/^\./, '').toLowerCase();

  if (ext === 'json' && state.showRaw) {
    try {
      text = JSON.stringify(JSON.parse(text), null, 2);
    } catch {
      // Keep original text if invalid JSON
    }
  }

  let highlighted = '';
  if (ext && hljs.getLanguage(ext)) {
    highlighted = hljs.highlight(text, { language: ext }).value;
  } else {
    highlighted = escapeHtml(text);
  }
  const notice = payload.truncated
    ? `<div class="subbar" style="display:block">⚠️ 文件超过 1 MB，仅展示前 1 MB 内容。</div>`
    : '';
  el.viewport.innerHTML = `${notice}<pre class="code-view"><code class="hljs">${highlighted}</code></pre>`;
}

// Toolbar event listeners
el.btnHome.addEventListener('click', () => openHomeView());
el.btnReload.addEventListener('click', () => {
  if (state.currentPath) {
    openDocument(state.currentPath, {
      page: state.currentPage,
      sheet: state.docPayload?.activeSheet,
      keepFolderSidebar: state.sidebarMode === 'folder',
    });
  }
});

function setZoom(next) {
  state.zoom = Math.max(0.5, Math.min(2.5, Math.round(next * 100) / 100));
  updateToolbarVisibility();
  if (state.docType === 'docx' && !state.docxPdfMode) {
    const host = document.getElementById('docx-zoom-host');
    if (host) host.style.zoom = String(state.zoom);
  } else if (state.docType === 'pdf' || (state.docType === 'docx' && state.docxPdfMode)) {
    clearTimeout(state.pdfScaleTimer);
    state.pdfScaleTimer = setTimeout(() => {
      renderCurrentDocument(state.loadToken);
    }, 180);
  } else if (state.docType === 'image' || state.docType === 'svg') {
    renderCurrentDocument(state.loadToken);
  }
}

el.btnZoomOut.addEventListener('click', () => setZoom(state.zoom - 0.15));
el.btnZoomIn.addEventListener('click', () => setZoom(state.zoom + 0.15));
el.btnZoomFit.addEventListener('click', () => {
  if (state.docType === 'docx' && !state.docxPdfMode) {
    const vw = el.viewport.clientWidth || 720;
    const target = Math.max(0.5, Math.min(1.5, (vw - 48) / 810));
    setZoom(target);
  } else {
    setZoom(1.0);
  }
});

el.btnToc.addEventListener('click', () => {
  state.sidebarMode = state.sidebarMode === 'toc' ? 'none' : 'toc';
  state.showSidebar = state.sidebarMode === 'toc';
  updateToolbarVisibility();
  if (state.sidebarMode !== 'toc') {
    el.sidebar.classList.add('hidden');
    return;
  }
  if (state.docType === 'pdf') {
    renderPdfSidebar(state.docPayload?.toc || [], []);
  } else if (state.docType === 'docx') {
    if (state.docxPdfMode && state.docxPdfPayload) {
      renderPdfSidebar(state.docxPdfPayload.toc || [], []);
    } else {
      renderDocxSidebar();
    }
  } else if (state.docType === 'markdown' || state.docType === 'pptx') {
    renderCurrentDocument(state.loadToken);
  }
});

el.btnFolderFiles.addEventListener('click', () => {
  state.sidebarMode = state.sidebarMode === 'folder' ? 'none' : 'folder';
  state.showSidebar = false;
  updateToolbarVisibility();
  if (state.sidebarMode === 'folder') {
    renderFolderSidebar();
  } else {
    el.sidebar.classList.add('hidden');
  }
});

el.btnRaw.addEventListener('click', () => {
  state.showRaw = !state.showRaw;
  updateToolbarVisibility();
  renderCurrentDocument(state.loadToken);
});

el.btnChecker.addEventListener('click', () => {
  state.checkerboard = !state.checkerboard;
  updateToolbarVisibility();
  renderCurrentDocument(state.loadToken);
});

async function openExternally(action) {
  if (!state.currentPath) return;
  try {
    await callServer('app_open_external', { path: state.currentPath, action });
    const labels = {
      quicklook: '已唤起 Quick Look',
      default: '已使用默认应用打开',
      finder: '已在 Finder 中定位',
    };
    showToast(labels[action] || '操作成功');
  } catch (err) {
    showToast(`操作失败：${err.message}`);
  }
}

el.btnQuicklook.addEventListener('click', () => openExternally('quicklook'));
el.btnOpenDefault.addEventListener('click', () => openExternally('default'));
el.btnFinder.addEventListener('click', () => openExternally('finder'));

el.btnAttach.addEventListener('click', async () => {
  if (!state.currentPath || !state.canUpdateContext) return;
  try {
    await app.updateModelContext({
      content: [
        {
          type: 'text',
          text: `当前正在预览文档：${state.currentPath}（类型：${state.docType}）`,
        },
      ],
    });
    showToast('已将文档路径附带到下次对话');
  } catch (err) {
    showToast(`附带上下文失败：${err.message}`);
  }
});

// Connect to Antigravity MCP App host
const app = new App({ name: 'Document Preview', version: '1.4.0' }, {});

function applyHostContext(ctx) {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.setAttribute('data-theme', ctx.theme);
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

app.onhostcontextchanged = (ctx) => {
  applyHostContext(ctx);
};

app.ontoolinput = ({ arguments: args }) => {
  if (args?.path) {
    el.docTitle.textContent = args.title || args.path.split('/').pop() || '文档预览';
    el.docMeta.textContent = `准备打开：${args.path}`;
    el.viewport.innerHTML = `<div class="empty-state">正在加载文档...</div>`;
  }
};

app.ontoolresult = (result) => {
  const sc = result?.structuredContent;
  if (!sc) {
    if (result?.isError) {
      el.viewport.innerHTML = `<div class="error-state">${escapeHtml(result.content?.[0]?.text || '调用出错')}</div>`;
      return;
    }
    openHomeView();
    return;
  }
  if (sc.error) {
    el.viewport.innerHTML = `<div class="error-state">${escapeHtml(sc.error)}</div>`;
    return;
  }
  if (Array.isArray(sc.tabs)) {
    state.tabs = sc.tabs;
    renderDocTabs();
  }
  if (sc.mode === 'preview' && sc.path) {
    if (Array.isArray(sc.companions)) state.companions = sc.companions;
    if (Array.isArray(sc.folderDocs)) state.folderDocs = sc.folderDocs;
    renderCompanionBar();
    openDocument(sc.path, {
      page: sc.initialPage,
      sheet: sc.initialSheet,
      title: sc.title,
    });
  } else {
    openHomeView(sc);
  }
};

async function init() {
  try {
    await app.connect();
    applyHostContext(app.getHostContext());
    const caps = app.getHostCapabilities();
    state.canUpdateContext = Boolean(caps?.updateModelContext);
    updateToolbarVisibility();
  } catch (err) {
    el.viewport.innerHTML = `<div class="error-state">连接预览宿主失败：${escapeHtml(err?.message || String(err))}</div>`;
  }
}

init();
