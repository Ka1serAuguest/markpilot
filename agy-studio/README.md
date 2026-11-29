# MarkPilot Studio for Google Antigravity (`agy-studio`)

> **All-in-One Human + AI Collaborative Studio Plugin for Google Antigravity**
>
> Built on the untouched [MarkPilot CM6 Markdown / LaTeX / Mermaid kernel (`ltmroberthk915/markpilot`, MIT License)](https://github.com/ltmroberthk915/markpilot), extended into a unified multi-modal co-editing workbench with **Multi-Language Code & Merge Diff**, **Univer Excel Spreadsheets (`.xlsx`/`.csv`)**, **Paginated A4 Word Documents (`.docx`)**, **Interactive Visual PowerPoint Slides (`.pptx`)**, and **HTTP 206 Pro Streaming Video/Audio Studio (`.mp4`/`.webm`/`.mp3`)**.

---

## Key Capabilities

1. **Zero-Modification MarkPilot CM6 Markdown / LaTeX / Mermaid Engine**
   - Embeds `dsh-markdown-editor-typora/renderer-cm6/` with **0 bytes modified** across all 124 kernel files (verified via `core.json` SHA-256).
   - Preserves click-on-rendered-math-symbol-jumps-to-LaTeX-source (`math-source-map.js`), smart math preview avoidance, independent formula editing inside table cells (`cell-math-projection.js`), transparent background mode, 10 paper themes, Typora CSS import, WeChat/Zhihu preview, offline Mermaid diagrams, and headless Chromium A4 PDF export.
   - Real-time SQLite collaborative room (`LiveDocuments`) so AI edits (`studio_edit_markdown`) stream directly into the active editor without losing cursor position or undo history.

2. **Multi-Language Code & Side-by-Side Diff Workbench**
   - CodeMirror 6 syntax highlighting across Python, TypeScript/JavaScript, Rust, Go, C/C++, Java, SQL, JSON, YAML, HTML/CSS, XML, and LaTeX.
   - Floating selection bar (`＋ 引用` / `修改此处`) + built-in `@codemirror/merge` side-by-side Diff view.

3. **Built-in Heavyweight Office Suite (Direct OpenXML Round-Trip)**
   - **Excel (`.xlsx`, `.csv`, `.tsv`)**: `@univerjs/presets` multi-sheet interactive grid + live formula calculation + `exceljs` lossless `.xlsx` read/write (formulas, styles, merges, column widths, row heights).
   - **Word (`.docx`)**: `@hufe921/canvas-editor` physical A4 paginated document canvas (headers, footers, margins, outline navigation, tables, inline LaTeX, responsive side-pane zoom) + surgical OpenXML (`jszip` + `fast-xml-parser` `preserveOrder: true`) `<w:body>` writer preserving original `<w:sectPr>`, headers, footers, and styles.
   - **PowerPoint (`.pptx`)**: Interactive 16:9 / 4:3 visual slide stage (thumbnail rail, 8-direction resize handles, rotation handle, smart center/edge alignment snap guides, double-click inline text & table editing, shapes/images, speaker notes drawer, fullscreen player) + OpenXML reader & `pptxgenjs` writer.

4. **Pro Streaming Video & Audio Studio**
   - RFC 7233 HTTP `206 Partial Content` instant scrubbing, `0.25x–4.0x` playback rate, `,` / `.` frame-stepping, `[` / `]` A-B loop, automatic `.srt`/`.vtt` sidecar subtitles.
   - **📸 1-Click Frame Capture into Markdown**: Captures crisp PNG stills via FFmpeg straight into `<docDir>/assets/` and inserts `![timestamp](assets/...)` at the active Markdown cursor.
   - **🤖 1-Click Multimodal AI Video Clipping**: Slices `[A, B]` H.264/AAC MP4 segments via FFmpeg and sends them directly to Antigravity's multimodal AI conversation.

5. **Unified Multi-Round SQLite Diff Ledger & 1-Click Rollback**
   - Every AI tool edit across Markdown, Code, Excel, Word, and PowerPoint records exact before/after snapshots in `studio-ledger.sqlite` for side-by-side inspection and 1-click rollback (`🕓 Diff 台账`).

---

## Quick Start & Installation

Requirements: **Node.js >= 22.5** (uses built-in `node:sqlite`) and **FFmpeg** (optional, for video frame capture & clipping).

```bash
cd agy-studio
npm install

# 1. Sync & SHA-256 verify untouched MarkPilot CM6 kernel from ../dsh-markdown-editor-typora
npm run sync:core

# 2. Bundle MCP App shell (mcp-shell.html) & Studio Workbench
npm run build

# 3. (Optional) Generate showcase files in ../demo-workspace
npm run demo

# 4. Run full automated E2E verification suite (Kernel + 15 MCP tools + OpenXML round-trip + Playwright)
npm test

# 5. Install globally into ~/.gemini/config/plugins/markpilot-studio
npm run install:agy
```

Once installed, **MarkPilot Studio** appears automatically in:
- Antigravity's conversation side-pane **`+`** menu (`aux_pane` entrypoint)
- Antigravity's left navigation bar (`global` full-screen entrypoint)
- Automatic side-pane opening whenever the AI calls `studio_open`

---

## MCP Tools Provided (`markpilot-studio_studio`)

| Tool | Visibility | Description |
| :--- | :--- | :--- |
| `studio_open` | Model + App (`aux_pane`, `global`) | Open workbench or jump directly to file / line / Excel sheet+range / PPT slide / video timestamp |
| `studio_inspect_workspace` | Model | Index Markdown, Office, Code, and Media files + recent Diff history |
| `studio_read_markdown` / `studio_edit_markdown` | Model | Live-room-aware Markdown outline/line reader & version-guarded collaborative editor |
| `studio_read_code` / `studio_edit_code` | Model | Line-numbered code reader & version-guarded editor with Diff ledger snapshot |
| `studio_read_xlsx` / `studio_edit_xlsx` | Model | Multi-sheet Excel/CSV reader & batch cell/formula/table/style writer |
| `studio_read_docx` / `studio_edit_docx` | Model | Word outline/block ID reader & surgical OpenXML paragraph/table editor |
| `studio_read_pptx` / `studio_edit_pptx` | Model | Slide deck element/notes reader & slide generator/editor |
| `studio_video_clip` | Model + App | FFmpeg high-res PNG frame capture or H.264/AAC MP4 multimodal clip slicer |
| `studio_app_status` / `studio_app_rollback` | App Only | Workbench status & 1-click Diff rollback |

---

## Credits & License

- **Upstream Markdown / Math Kernel**: [ltmroberthk915/markpilot](https://github.com/ltmroberthk915/markpilot) (`dsh-markdown-editor-typora`), Copyright (c) MarkPilot contributors, licensed under the **MIT License**. All upstream directories (`dsh-markdown-editor-typora/`, `dsh-markpilot/`, `MarkPilot-CM6/`, `Typora-Editor-App/`) remain 100% unmodified.
- **MarkPilot Studio for Antigravity (`agy-studio/`)**: MIT License.
