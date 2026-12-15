---
name: doc-preview
description: >-
  Interactively preview local documents (.docx, .pdf, .xlsx, .csv, .pptx, .md,
  .html, .rtf, .svg, images, and code/JSON) directly inside Antigravity's side
  pane via the doc-preview MCP App. Use whenever generating a deliverable
  document or when the user asks to preview, view, or inspect a file.
---

# Document Preview (`doc-preview`)

Use the `preview_document` tool provided by the `doc-preview_viewer` MCP server to open an interactive document viewer directly in Antigravity's side pane (`aux_pane`).

## Supported Formats

| Format | Rendering Engine | Interactive Features |
| :--- | :--- | :--- |
| `.docx` | `docx-preview` + `jszip` (+ `textutil` fallback / optional LibreOffice PDF) | Up to 32 MB chunked loading, page layout, headers/footers, tables, embedded images, outline, in-doc search, zoom |
| `.doc` | macOS `textutil` | Automatic HTML conversion preview for legacy Word 97–2003 documents |
| `.pdf` | Python `pymupdf` | Lazy-loaded page rendering, zoom, PDF outline/TOC, full-text search |
| `.xlsx`, `.xls`, `.csv`, `.tsv` | SheetJS (`xlsx`) | Multi-sheet tabs, sticky headers, row filter, pagination |
| `.pptx` | `python-pptx` + `Pillow` | 16:9 slide cards, bullet points, tables, images, speaker notes |
| `.md`, `.markdown` | `marked` + `highlight.js` | Styled typography, code highlighting, heading outline, raw source toggle |
| `.html`, `.htm`, `.rtf` | Sanitized HTML / macOS `textutil` | Safe rich document preview + raw source toggle |
| `.svg`, `.png`, `.jpg`, `.webp`, `.gif` | Native browser renderer | Zoom + checkerboard background toggle |
| `.json`, `.yaml`, `.txt`, code | `highlight.js` | Syntax highlighting + JSON pretty-print toggle |

## Usage

- **Preview a generated or existing file:**
  Call `preview_document` with `path` set to the file's absolute path (and optionally `page` for PDF/PPTX or `sheet` for Excel, or `title` for a custom header label).
- **Preview a batch of deliverables without overwriting:**
  Pass `path` for the primary document and `paths` as an array of all generated/related document paths (`.docx`, `.pptx`, `.pdf`, `.md`, etc.) in a **single** `preview_document` call. Never omit `.docx`/`.pptx`/`.xlsx` when also exporting a `.pdf`. Up to 16 recent/batch tabs are kept in the built-in top tab bar of `文档预览` so the user can switch between them in one click.
- **Large Word & resilience features (`v1.3.0`):**
  `.docx` files over 1.5 MB stream in 512 KB chunks (supporting up to 32 MB, bypassing MCP single-response limits), include heading outline + in-document search, automatically fall back to macOS `textutil` HTML if client-side Word rendering fails, support legacy `.doc` files, and expose an optional LibreOffice high-fidelity PDF toggle when `soffice` is installed.
- **Automatic companion & same-folder switching (`v1.2.0`):**
  When previewing a file that has same-stem companion formats in the same folder (such as `.docx` ↔ `.pdf`), `doc-preview` automatically registers them in the top tab bar and surfaces a one-click companion switch bar (`切换到 Word (.docx)` / `切换到 PDF (.pdf)`). Users can also toggle the `同目录 (N)` drawer from the toolbar to browse and click through any previewable file in the same folder.
- **Open the Document Browser / Recent History:**
  Call `preview_document` with `{}` (no `path`) to show recently previewed documents (plus the quick-resume banner and tab bar) and browse `~/Documents`, `~/Desktop`, and `~/Downloads`.
- **Pair with `docx-builder`:**
  Immediately after generating or filling a `.docx` file with `docx-builder`, call `preview_document(path=output_path)` (including any exported `.pdf` in `paths`) so the user sees the formatted Word pages right in the side pane without leaving Antigravity.
