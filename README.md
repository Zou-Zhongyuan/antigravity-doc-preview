<div align="center">
  <img src="assets/logo.svg" alt="antigravity-doc-preview logo" width="96" height="96" />
  <h1>antigravity-doc-preview</h1>
  <p><strong>让 Antigravity 在侧边栏直接交互式渲染 Word (<code>.docx</code>)、PDF、Excel、PPTX、Markdown 与代码</strong></p>
  <p><em>An interactive multi-format document preview MCP App for Antigravity — zero external CDN, companion format auto-discovery, and same-folder drawer.</em></p>

  <p>
    <a href="https://zou-zhongyuan.github.io/antigravity-doc-preview/">🌐 在线演示与技术博客</a> ·
    <a href="https://github.com/Zou-Zhongyuan/antigravity-doc-preview/releases/latest">📦 下载最新版本 (v1.4.0)</a> ·
    <a href="docs/blog-post.md">📝 独立技术文章 (Markdown)</a>
  </p>

  <p>
    <img src="https://github.com/Zou-Zhongyuan/antigravity-doc-preview/actions/workflows/ci.yml/badge.svg" alt="CI Status" />
    <img src="https://img.shields.io/badge/MCP%20Apps-Node%2020%2B-2563eb" alt="MCP Apps" />
    <img src="https://img.shields.io/badge/version-v1.4.0-16a34a" alt="Version v1.4.0" />
    <img src="https://img.shields.io/badge/license-MIT-slate" alt="MIT License" />
  </p>
</div>

<p align="center">
  <a href="https://zou-zhongyuan.github.io/antigravity-doc-preview/film/">
    <picture>
      <source media="(prefers-reduced-motion: reduce)" srcset="./docs/film/poster.jpg">
      <img src="./docs/film/preview.webp" alt="Antigravity Doc Preview · 侧栏切换同名文件，打开目录核对表格。 点击观看有声版。" width="800">
    </picture>
  </a>
  <br>
  <a href="https://zou-zhongyuan.github.io/antigravity-doc-preview/film/"><strong>▶ 播放 Antigravity Doc Preview 宣传片 · 00:23</strong></a> &nbsp;·&nbsp; <a href="https://zou-zhongyuan.github.io/antigravity-doc-preview/film/antigravity-doc-preview.mp4">高清 MP4</a>
</p>

---

## 为什么做这个插件？

在 Antigravity 中让 AI 生成作业、实验报告或项目文档时，常见两个断层体验：
1. **点击 `.docx` / `.pptx` / `.xlsx` 链接直接报错**：聊天或文件树默认进入 IDE 内置文件标签页，只显示 *"Preview is not available for this file type"*。
2. **成对导出时漏掉 Office 源文件**：当一次同时生成 `.docx` + `.pdf` 时，如果只打开了其中一个，往往需要切到 Finder 再打开另一个格式核对排版。

**`antigravity-doc-preview`** 通过 **MCP Apps (`@modelcontextprotocol/ext-apps`)** 在 Antigravity 右侧栏（`aux_pane`）和左侧栏（`global`）直接挂载交互式预览器：所有文档在本地打包、CSP-safe 单文件内联 UI 中直接渲染，同时具备 **同名格式自动发现 + 一键切换栏 + 同目录侧边抽屉**。

| 对比维度 | Antigravity 内置文件标签页 | macOS Quick Look | `antigravity-doc-preview` (`v1.4.0`) |
| --- | --- | --- | --- |
| Word (`.docx` / `.doc`) 排版渲染 | 不支持（提示无法预览） | 只读弹窗，遮挡工作区 | 侧边栏分片分页渲染（最高 32 MB）、大纲搜索与自动兜底 |
| PDF / PPTX / Excel | 无内置 PDF/PPTX 交互 | 无法在对话流中联动切换 | PDF 目录检索、PPTX 备注、Excel 多表筛选分页 |
| 同名多格式联动 | 需手动再找文件 | 需分别打开 | **自动发现同目录同名格式并一键切换** |
| 对话协同 | 无上下文回传 | 无上下文回传 | AI 生成即自动推送侧边栏，支持回传当前文档路径 |

---

## v1.4.0 更新

CSV 和 TSV 可直接读取无 BOM 的 UTF-8 中文。宽表可按列翻页，行号和列标沿用工作表中的实际坐标。仅当前页的单元格参与筛选。服务端仍需解析工作簿，但仅把当前页和表头转为二维数组。表格引擎改用 [SheetJS 官方分发包](https://docs.sheetjs.com/docs/getting-started/installation/nodejs/)，首次安装需要能访问 cdn.sheetjs.com。

## 核心亮点与支持格式

- **512 KiB 分片流式加载（突破 4 MiB 单包上限）**：超过 1.5 MB 的 `.docx`（上限提升至 **32 MB**）与图片（上限 **16 MB**）自动通过 `app_load_binary_chunk` 分片拉取并展示进度条，彻底解决大体积带图 Word 文档触发 MCP 响应体上限而加载失败的问题；≤ 1.5 MB 小文件继续保持单次极速直出。
- **Word 大纲目录与页内搜索**：自动提取 `.docx` 标题层级生成侧边目录，支持正文关键词搜索、高亮定位与上下条跳转。
- **旧版 `.doc` 支持与渲染异常自动兜底**：新增旧版 Word 97–2003 (`.doc`) 预览；当客户端 `docx-preview` 遇到特殊文档渲染失败时，自动降级至 macOS `textutil` HTML 兼容视图，避免白屏报错。
- **可选 LibreOffice 高保真 PDF 排版模式**：检测到本机已安装 LibreOffice (`soffice`) 时自动展示「高保真排版 (PDF)」切换按钮，后台无头转 PDF 并按文件哈希本地缓存。
- **同名格式自动发现与一键切换栏（v1.2.0+）**：哪怕只传入 `report.pdf`（或 `report.docx`），服务端自动扫描同目录同主文件名文件（`.docx` / `.doc` / `.pdf` / `.pptx` / `.xlsx` / `.md` / `.html` 等），自动写入顶部标签栏（最多 **16** 个标签）并在顶部显示 **`切换到 Word (.docx)`** / **`切换到 PDF (.pdf)`** 快捷胶囊按钮。
- **`同目录 (N)` 侧边抽屉**：预览任意文件时点击工具栏 `同目录 (N)`，即可在侧边展开当前目录的全部可预览文件（支持关键词实时筛选、自动过滤 `~$` Office 锁文件），点哪份看哪份。
- **单文件 CSP-safe 内联前端**：`esbuild` 将 `docx-preview`、`jszip`、`marked`、`highlight.js` 与样式打包为零外链的单个 `dist/app.html`，彻底离线可用。
- **防漏传常驻规则 (`rules/AGENTS.md`)**：明确约束 AI 在导出成对文件（如 `.docx` + `.pdf`）时禁止省略 Office 源文件，必须单次批量注册进 `paths`。

| 格式 | 渲染引擎 | 交互特性 |
| --- | --- | --- |
| `.docx` / `.doc` | `docx-preview` + `jszip`（+ `textutil` 兜底 / 可选 LibreOffice PDF） | 最高 32 MB 分片加载、分页排版、页眉页脚、大纲目录、页内搜索与缩放 |
| `.pdf` | Python `pymupdf`（按需） | 懒加载页面渲染、缩略目录 TOC、全文关键词搜索跳转 |
| `.xlsx`, `.xls`, `.csv`, `.tsv` | SheetJS (`xlsx`) | 多工作表、跨页保留表头与筛选词、每页 200 行 × 64 列 |
| `.pptx` | `python-pptx` + `Pillow`（按需） | 16:9 幻灯片卡片、列表、表格、图片、演讲者备注 |
| `.md`, `.html`, `.rtf` | `marked` / macOS `textutil` | 纸张阅读视图、代码语法高亮、大纲目录、源码切换 |
| `.svg`, 图片, 代码/JSON | 原生渲染 + `highlight.js` | 透明棋盘格切换、JSON 一键格式化、大文件截断保护 |

---

## 安装与运行

### 方式一：直接下载 Release 安装包（推荐）

1. 前往 [Releases 页面](https://github.com/Zou-Zhongyuan/antigravity-doc-preview/releases/latest) 下载 `antigravity-doc-preview-v1.4.0.zip` 并解压。
2. 在解压目录运行安装脚本（会自动安装到 `~/.gemini/config/plugins/doc-preview` 并安装生产依赖）：
   ```bash
   bash ./install.sh
   ```
3. 在 Antigravity 的 **Customizations / Plugins** 中开启 `doc-preview`（如已开启，先关闭再打开即可重载后台）。
4. （可选）如需预览 `.pdf` 与 `.pptx`：
   ```bash
   pip install pymupdf python-pptx pillow
   ```

### 方式二：从源码构建与测试

```bash
git clone https://github.com/Zou-Zhongyuan/antigravity-doc-preview.git
cd antigravity-doc-preview
npm ci
npm run build
npm test
```

- `npm run build`：通过 `scripts/build.mjs` 生成单文件 `dist/app.html` 与 `dist/server.mjs`，并断言不含任何外部 `<script src>` / `<link href>`。
- `npm test`：运行 `tests/smoke.test.mjs`，通过 stdio JSON-RPC 启动真实 `dist/server.mjs`，验证 `preview_document` 同名伴生文件自动发现、`app_load_document` 加载 `.docx` 以及 `~$` 锁文件过滤。

---

## 系统架构

```mermaid
flowchart LR
    U["用户 / Antigravity 对话"] -->|"preview_document(path, paths)"| MCP["MCP Server (dist/server.mjs)"]
    MCP -->|"扫描同目录同名文件 & 历史"| FS["本地文档 / history.json"]
    MCP -->|"PDF / PPTX 按需调用"| PY["scripts/doc_helper.py (pymupdf / python-pptx)"]
    MCP -->|"MCP App Resource (ui://doc-preview/app.html)"| UI["侧边栏交互视图 (dist/app.html)"]
    UI -->|"app_load_document / app_list_directory"| MCP
    UI -->|"docx-preview / SheetJS / marked / hljs"| R["侧边栏实时渲染 + 同名切换 + 同目录抽屉"]
```

---

## 关联仓库

- **配套原创工具集**：[Zou-Zhongyuan/antigravity-toolkit](https://github.com/Zou-Zhongyuan/antigravity-toolkit) — 收录 `docx-builder`（1,343 行 Word 生成/模板回填 CLI，与本插件构成“生成 + 预览”闭环）、`weixin-clawbot`（官方微信 ClawBot + Mac 微信本地文件只读检索）、`agy-plugin-autoupdate` 与 `visual-progress`。

---

## License

[MIT License](LICENSE) © 2026 Zhongyuan Zou
