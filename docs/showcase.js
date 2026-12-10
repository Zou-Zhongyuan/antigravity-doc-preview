const DOCS = [
  {
    id: 'docx',
    name: 'Test_Estimation_Report.docx',
    ext: '.docx',
    docType: 'docx',
    size: '42.8 KB',
    stem: 'Test_Estimation_Report',
    html: `
      <h3>Word (.docx) 分页渲染视图</h3>
      <p>通过 <code>docx-preview</code> + <code>jszip</code> 直接在侧边栏还原纸张边距、标题层级、页眉页脚与表格边框（即使在深色主题下也保持高对比度白纸纸面）。</p>
      <table>
        <thead><tr><th>模块</th><th>估算工时</th><th>责任人</th></tr></thead>
        <tbody>
          <tr><td>测试计划编制</td><td>6h</td><td>QA Lead</td></tr>
          <tr><td>自动化回归脚本</td><td>12h</td><td>Automation</td></tr>
          <tr><td>边界与压力验证</td><td>8h</td><td>QA Engineer</td></tr>
        </tbody>
      </table>
    `,
  },
  {
    id: 'pdf',
    name: 'Test_Estimation_Report.pdf',
    ext: '.pdf',
    docType: 'pdf',
    size: '279.3 KB',
    stem: 'Test_Estimation_Report',
    html: `
      <h3>PDF 页面懒加载渲染</h3>
      <p>由 <code>scripts/doc_helper.py</code> 调用 <code>pymupdf</code> 按可视区域懒加载输出高分辨率 PNG，并支持大纲目录跳转与全文关键词检索。</p>
      <p><strong>v1.2.0 亮点：</strong>即使对话仅传入了本 <code>.pdf</code>，服务端也会自动检出同目录同名的 <code>.docx</code> 并挂入顶部标签与切换胶囊。</p>
    `,
  },
  {
    id: 'md',
    name: 'Test_Estimation_Report.md',
    ext: '.md',
    docType: 'markdown',
    size: '4.1 KB',
    stem: 'Test_Estimation_Report',
    html: `
      <h3>Markdown 源稿阅读视图</h3>
      <p>使用 <code>marked</code> + <code>highlight.js</code> 渲染代码块、表格与大纲，并支持右上角一键切换“源码 / 预览”。</p>
      <p>点击上方绿色/蓝色胶囊可立即在 <code>.docx</code>、<code>.pdf</code> 与 <code>.md</code> 之间来回切换。</p>
    `,
  },
  {
    id: 'xlsx',
    name: 'Test_Case_Matrix.xlsx',
    ext: '.xlsx',
    docType: 'spreadsheet',
    size: '18.4 KB',
    stem: 'Test_Case_Matrix',
    html: `
      <h3>Excel 多工作表交互视图</h3>
      <p>通过 SheetJS 在浏览器内直接解析工作表，支持多 Sheet 切换、表头吸顶、即时筛选与 200 行分页浏览。</p>
      <table>
        <thead><tr><th>ID</th><th>场景</th><th>结果</th></tr></thead>
        <tbody>
          <tr><td>TC-01</td><td>同名伴生格式自动发现</td><td>PASS</td></tr>
          <tr><td>TC-02</td><td>过滤 ~$ 临时锁文件</td><td>PASS</td></tr>
        </tbody>
      </table>
    `,
  },
];

let activeId = 'docx';
let zoom = 1.0;
let showFolder = true;
let filterText = '';

const elTabs = document.getElementById('demo-tabs');
const elCompBar = document.getElementById('demo-companion-bar');
const elFolderList = document.getElementById('demo-folder-list');
const elPaper = document.getElementById('demo-paper');
const elJson = document.getElementById('demo-json');
const elBadge = document.getElementById('demo-badge');
const elTitle = document.getElementById('demo-title');
const elMeta = document.getElementById('demo-meta');
const elSidebar = document.getElementById('demo-sidebar');
const elFolderToggle = document.getElementById('demo-folder-toggle');
const elZoomLabel = document.getElementById('demo-zoom-label');

function render() {
  const current = DOCS.find((d) => d.id === activeId) || DOCS[0];
  const companions = DOCS.filter((d) => d.stem === current.stem && d.id !== current.id);

  elBadge.textContent = current.docType.toUpperCase();
  elTitle.textContent = current.name;
  elMeta.textContent = `${current.size} · 同目录已扫描 ${DOCS.length} 份文档`;
  elZoomLabel.textContent = `${Math.round(zoom * 100)}%`;
  elPaper.style.transform = `scale(${zoom})`;
  elPaper.innerHTML = current.html;

  elTabs.innerHTML = '';
  for (const d of DOCS) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `demo-tab ${d.id === current.id ? 'active' : ''}`;
    btn.textContent = `${d.docType.toUpperCase()} · ${d.name}`;
    btn.onclick = () => {
      activeId = d.id;
      render();
    };
    elTabs.appendChild(btn);
  }

  if (companions.length > 0) {
    elCompBar.style.display = 'flex';
    elCompBar.innerHTML = '<span>同名格式一键切换：</span>';
    for (const c of companions) {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.className = 'demo-chip';
      chip.textContent = `切换到 ${c.ext}`;
      chip.onclick = () => {
        activeId = c.id;
        render();
      };
      elCompBar.appendChild(chip);
    }
  } else {
    elCompBar.style.display = 'none';
  }

  elSidebar.classList.toggle('hidden', !showFolder);
  elFolderToggle.classList.toggle('btn-active', showFolder);

  const needle = filterText.trim().toLowerCase();
  const filtered = needle
    ? DOCS.filter((d) => d.name.toLowerCase().includes(needle) || d.docType.toLowerCase().includes(needle))
    : DOCS;

  elFolderList.innerHTML = '';
  for (const d of filtered) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `demo-folder-item ${d.id === current.id ? 'active' : ''}`;
    btn.innerHTML = `<span class="demo-folder-name">${d.name}</span><span>${d.ext}</span>`;
    btn.onclick = () => {
      activeId = d.id;
      render();
    };
    elFolderList.appendChild(btn);
  }

  elJson.textContent = JSON.stringify(
    {
      mode: 'preview',
      name: current.name,
      docType: current.docType,
      companions: companions.map((c) => ({ name: c.name, ext: c.ext })),
      folderDocsCount: DOCS.length,
      tabsCount: DOCS.length,
    },
    null,
    2,
  );
}

document.getElementById('demo-folder-filter')?.addEventListener('input', (e) => {
  filterText = e.target.value;
  render();
});
elFolderToggle?.addEventListener('click', () => {
  showFolder = !showFolder;
  render();
});
document.getElementById('demo-zoom-out')?.addEventListener('click', () => {
  zoom = Math.max(0.7, Math.round((zoom - 0.1) * 100) / 100);
  render();
});
document.getElementById('demo-zoom-in')?.addEventListener('click', () => {
  zoom = Math.min(1.2, Math.round((zoom + 0.1) * 100) / 100);
  render();
});

const themeToggle = document.getElementById('theme-toggle');
themeToggle?.addEventListener('click', () => {
  const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
  document.documentElement.setAttribute('data-theme', isDark ? 'light' : 'dark');
  themeToggle.textContent = isDark ? '切换深色' : '切换浅色';
});

render();
