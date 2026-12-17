# 用 MCP Apps 给 Antigravity 加上侧边栏多格式文档预览（Word / PDF / Excel / PPTX）

> 项目仓库：[github.com/Zou-Zhongyuan/antigravity-doc-preview](https://github.com/Zou-Zhongyuan/antigravity-doc-preview)  
> 在线演示：[zou-zhongyuan.github.io/antigravity-doc-preview](https://zou-zhongyuan.github.io/antigravity-doc-preview/)  
> [下载 v1.4.0](https://github.com/Zou-Zhongyuan/antigravity-doc-preview/releases/download/v1.4.0/antigravity-doc-preview-v1.4.0.zip) · [版本说明](https://github.com/Zou-Zhongyuan/antigravity-doc-preview/releases/tag/v1.4.0)

---

## 一、为什么在 IDE 里看一份 `.docx` 这么折腾？

让 AI 帮忙写作业、项目周报或测试计划时，最常见的交付物往往是一份 `.docx` 或一对 `.docx` + `.pdf`。但回到 IDE 里，通常只有两条路：

1. 直接点聊天里的 `.docx` 链接，内置标签页直接弹出 *"Preview is not available for this file type"*；
2. 切去 Finder / Word / 预览窗口再找文件，工作流瞬间被打断。

于是我基于 **MCP Apps (`@modelcontextprotocol/ext-apps`)** 写了 `antigravity-doc-preview`：把 Word、PDF、Excel、PPTX、Markdown、SVG 与代码视图全部直接挂进 Antigravity 右侧边栏（`aux_pane`）。

---

## 二、几个关键的工程取舍

### 1. 零外链 CSP-safe 单文件前端

MCP App 宿主 WebView 对外部脚本和样式限制很严格。我用 `esbuild`（`scripts/build.mjs`）把 `docx-preview`、`jszip`、`marked`、`highlight.js` 和全部 CSS 打包内联成单个 `dist/app.html`，并在构建脚本末尾加上正则断言——只要出现任何 `<script src=` 或 `<link href=` 就直接构建失败。这样既能离线秒开，也不会被 CSP 拦截。

### 2. 为什么之前明明装了插件，还是会遇到“Word 看不了”？

在真实使用中我踩到了两个很典型的坑，这也是 `v1.2.0` 重点解决的问题：

1. **平台权限边界**：Antigravity 的 Agent 插件不能接管主编辑区文件标签页，所以点聊天区里的 `file://` `.docx` 链接依然会由内置编辑器打开；只有通过侧边栏 `文档预览` 面板才能渲染。
2. **成对导出漏传**：AI 一次性导出 `.docx` 和 `.pdf` 时，如果只把 `.pdf` 传给了 `preview_document`，侧边栏标签里就看不到 `.docx`。

为了从产品机制上彻底兜底，`v1.2.0` 在服务端和前端同时加了三道保险：

- **同名格式自动发现（`findSiblingDocuments`）**：哪怕只传入 `report.pdf`，Node MCP 服务端也会自动扫描同目录同主文件名的 `.docx` / `.md` / `.pptx` / `.xlsx`（同时过滤 `~$` Office 锁文件），自动注册到顶部标签栏（容量扩大到 **16** 个），并在标签栏下方渲染 **“同名格式一键切换”** 胶囊。
- **`同目录 (N)` 侧边抽屉**：在侧边栏增加与大纲互斥的 `sidebarMode` 状态（`none` / `toc` / `folder`），保证切换文件时同目录列表不会被各个格式渲染器意外隐藏。
- **防漏传常驻规则（`rules/AGENTS.md`）**：明确要求成对导出时禁止省略 `.docx` / `.pptx` / `.xlsx` 原文件。

### 3. Stdio JSON-RPC 冒烟测试

为了确保每次修改都能在无 GUI 的 CI 环境里验证，仓库新增了 `tests/smoke.test.mjs`：直接以子进程方式启动 `dist/server.mjs`，依次发送 `initialize`、`preview_document`（故意只传 `.md` 验证 `.docx` 是否自动被检出）、`app_load_document` 与 `app_list_directory` 请求，用真实协议流验证所有返回值。

---

## 三、本地安装与配套工具

解压 [v1.4.0 压缩包](https://github.com/Zou-Zhongyuan/antigravity-doc-preview/releases/download/v1.4.0/antigravity-doc-preview-v1.4.0.zip) 后，在终端中运行以下命令。

```bash
cd antigravity-doc-preview
bash ./install.sh
```

如果需要一键生成高质量 `.docx` 文档的配套工具，还可以配合我整理的另一个工具集仓库：[Zou-Zhongyuan/antigravity-toolkit](https://github.com/Zou-Zhongyuan/antigravity-toolkit)。
