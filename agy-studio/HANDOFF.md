# MarkPilot Studio for Antigravity — Engineering Handoff Document (for Claude)

## 1. Project Goal & Background
Build, polish, end-to-end verify, globally mount into Google Antigravity, and push to the user's GitHub fork **MarkPilot Studio for Antigravity** — an all-in-one Human + AI co-editing workbench plugin inspired by and surpassing [Bilibili BV1Pi1xzCEJJ](https://www.bilibili.com/video/BV1Pi1xzCEJJ/) (`dsh-markdown-editor-typora` / `ltmroberthk915/markpilot`, MIT licensed).

### Core Capabilities
1. **Zero-Modification MarkPilot CM6 Markdown / LaTeX / Mermaid Kernel**:
   - Embeds `dsh-markdown-editor-typora/renderer-cm6/` **without modifying a single byte** of `cm6/*` (`app.js`, `app.css`, `markdown-worker.js`, `mermaid.min.js`, KaTeX fonts — verified via `core.json` SHA-256).
   - Preserves click-on-rendered-math-symbol-jumps-to-LaTeX-source (`math-source-map.js`), smart math preview avoidance (`overlay-layout.js`), independent formula editing inside table cells (`cell-math-projection.js`), transparent background mode, 10 paper themes, Typora CSS import, WeChat/Zhihu preview, A4 PDF export (`lib/pdf-export.cjs`), and floating selection buttons (`＋ 引用` / `修改此处`).
2. **Multi-Language Code & Text Workbench**:
   - CodeMirror 6 editor (`.py`, `.ts`, `.tsx`, `.js`, `.json`, `.yaml`, `.html`, `.css`, `.cpp`, `.rs`, `.go`, `.java`, `.sql`, `.xml`, `.tex`, `.txt`, etc.) + floating `＋ 引用` / `修改此处` selection bar + `@codemirror/merge` side-by-side Diff view.
3. **Built-in Heavyweight Office Suite (Direct Human + AI Co-Editing)**:
   - **Excel (`.xlsx`, `.csv`, `.tsv`)**: `@univerjs/presets` + `@univerjs/preset-sheets-core` interactive multi-sheet canvas + `exceljs` lossless `.xlsx` read/write (formulas, styles, merges, column widths, row heights).
   - **Word (`.docx`)**: `@hufe921/canvas-editor` physical A4 paginated document canvas (headers/footers, margins, outline, tables, LaTeX, page breaks) + surgical OpenXML (`jszip` + `fast-xml-parser` with `preserveOrder: true`) `<w:body>` round-trip writer + `docx` generator for fresh files.
   - **PowerPoint (`.pptx`)**: Interactive visual slide canvas (`slide-canvas.ts` — left slide thumbnail rail, 16:9 & 4:3 scalable stage, 8-direction resize handles, rotation handle, cyan center/edge snap guides, double-click inline rich text/table editing, shapes/images, speaker notes drawer, fullscreen player) + OpenXML `.pptx` reader + `pptxgenjs` 4.0.1 writer.
4. **Pro Streaming Video/Audio Studio (`.mp4`, `.webm`, `.mkv`, `.mov`, `.mp3`, `.wav`)**:
   - HTTP `206 Partial Content` Range streaming, `0.25x–4.0x` playback rate, `,`/`.` frame-stepping, `[`/`]` A-B loop, `.srt`/`.vtt` subtitles, **📸 1-click FFmpeg frame capture straight into Markdown `assets/`**, timestamped bookmarks, and **🤖 FFmpeg `[A, B]` video clipping for Antigravity multimodal AI**.
5. **Unified Multi-Round Diff Ledger (SQLite)**:
   - Every AI tool edit (`studio_edit_markdown`, `studio_edit_code`, `studio_edit_xlsx`, `studio_edit_docx`, `studio_edit_pptx`) stores exact before/after binary blobs + text previews in `studio-ledger.sqlite` and supports 1-click rollback (`diff/rollback`).

---

## 2. Critical Local Environment Facts (Windows Machine)

> **READ THIS FIRST BEFORE RUNNING SHELL COMMANDS**
> 1. **Node.js & npm are NOT in the default PowerShell `PATH`!**
>    - `node.exe` (v22.23.5, includes built-in `node:sqlite`!) is at: **`D:\tool\nodejs\node.exe`**
>    - `npm.cmd` (10.9.9) is at: **`D:\tool\nodejs\npm.cmd`**
>    - Always prepend in PowerShell: `$env:PATH = "D:\tool\nodejs;$env:PATH"`
> 2. **`ffmpeg` & `ffprobe` paths**:
>    - `C:\Users\Administrator\AppData\Local\Microsoft\WinGet\Links\ffmpeg.exe`
>    - `C:\Users\Administrator\AppData\Local\Microsoft\WinGet\Links\ffprobe.exe`
>    - (`server/media-tools.mjs` already auto-discovers this path.)
> 3. **PowerShell stderr gotcha**:
>    - Tools like `npm`, `git`, and `ffmpeg` write progress/warnings to `stderr`. Under `$ErrorActionPreference = 'Stop'`, PowerShell turns native stderr into terminating `NativeCommandError`s. Always set `$ErrorActionPreference = 'Continue'` at the top of PowerShell scripts/commands.
> 4. **Git Repository & Remotes**:
>    - Repo path: `e:\agy\markpilot-studio`
>    - `upstream` -> `https://github.com/ltmroberthk915/markpilot.git`
>    - `origin` -> `https://github.com/Ka1serAuguest/markpilot.git` (User's GitHub fork — already created; user is also signed into GitHub in the built-in browser if HTTPS push needs auth).
>    - **Strict Repo Rule**: Keep all upstream directories (`dsh-markdown-editor-typora/`, `dsh-markpilot/`, `MarkPilot-CM6/`, `Typora-Editor-App/`, root `README.md`, `LICENSE`) **100% untouched** (`git status -s` currently shows only `?? agy-studio/`). All new Antigravity code lives inside `e:\agy\markpilot-studio\agy-studio\`.

---

## 3. Current Completion Status (100% Built Through Initial UI Compilation)

Everything from plugin manifests, core sync, npm dependencies (`621 packages` installed), backend servers, Office OpenXML engines, MCP tools, to the initial 6-editor frontend Workbench UI has been authored and **compiled with zero errors** (`npm run build` -> `web/dist/mcp-shell.html` 304.6 KB, `web/dist/app.js` 12.00 MB, `web/dist/app.css` 159.6 KB).

### File Inventory (`e:\agy\markpilot-studio\agy-studio\`)

| File | Status | Responsibility |
| :--- | :--- | :--- |
| `plugin.json` | Done | Antigravity plugin manifest (`name: "markpilot-studio"`, `logo: "assets/logo.svg"`, `suggestedPrompts`). |
| `mcp_config.json` | Done | Registers stdio MCP server (`studio` -> `markpilot-studio_studio`). Note: during global install to `~/.gemini/config/plugins/markpilot-studio`, rewrite `"command"` to `"D:\\tool\\nodejs\\node.exe"` with `"--no-warnings"` so Antigravity's Language Server can spawn Node even without `D:\tool\nodejs` in system `PATH`! |
| `assets/logo.svg` | Done | 256x256 square SVG icon with >10% margin for dark & light themes. |
| `rules/AGENTS.md` | Done | Always-on rule instructing AI to auto-open `studio_open` and honor `[MarkPilot Studio · 修改此处]` requests. |
| `skills/omnistudio/SKILL.md` | Done | Skill teaching AI structured co-editing across MD, Code, Excel, Word, PPT, and Video. |
| `scripts/sync-upstream-core.mjs` | Done & Run | Copies untouched `renderer-cm6/`, `host/`, `lib/pdf-export.cjs`, `lib/documents-service.js`, `core.json`, `LICENSE` into `vendor/markpilot/` and SHA-256 verifies all 124 kernel files (`coreHash = 54723a8fc729c948…`). |
| `scripts/build.mjs` | Done & Verified | `esbuild` bundler producing single-file inline `web/dist/mcp-shell.html` + workbench `web/dist/{app.js,app.css,index.html}`. |
| `server/live-hub.mjs` | Done | Wraps MarkPilot `host/live-documents.js` (`LiveDocuments` SQLite collaborative rooms) + `studio-ledger.sqlite` (`diff_ledger`, `recent_files`, `workspace_state`, 1-click `rollbackDiff`). |
| `server/office-xlsx.mjs` | Done | `exceljs` 4.4 <-> Univer `IWorkbookData` lossless converter (sheets, values, `=`-normalized formulas, styles, merges, col widths, row heights, CSV/TSV) + `applyAiSpreadsheetEdits`. |
| `server/office-docx.mjs` | Done | OpenXML (`jszip` + `fast-xml-parser` `preserveOrder: true`) surgical `<w:body>` paragraph/table round-trip engine (preserves `<w:sectPr>`, headers, footers, styles, embedded images) + `@hufe921/canvas-editor` data mapper + `docx` 9.16 generator. |
| `server/office-pptx.mjs` | Done | OpenXML `.pptx` reader (slides, theme colors, EMU<->960x540 px coords, shapes, text boxes, tables, `ppt/media/*` images, `notesSlide*.xml`) + `pptxgenjs` 4.0.1 writer + `applyAiPptxEdits`. |
| `server/media-tools.mjs` | Done | `ffprobe` metadata, RFC 7233 HTTP `206 Partial Content` Range streaming, FFmpeg PNG frame capture -> Markdown `assets/`, FFmpeg MP4 clip slicing, `.srt`->`.vtt` sidecar loader. |
| `server/studio-daemon.mjs` | Done | Loopback `127.0.0.1` HTTP + WebSocket server guarded by 256-bit capability URL prefix `/s/<token>/...` + `fs.watch` live reload. |
| `server/mcp-server.mjs` | Done | `@modelcontextprotocol/sdk` stdio server exposing `ui://markpilot-studio/app.html` (`text/html;profile=mcp-app` + `_meta.ui.csp`) and 14 tools (`studio_open` with `aux_pane` & `global` entrypoints, `studio_inspect_workspace`, `studio_read/edit_markdown`, `studio_read/edit_code`, `studio_read/edit_xlsx`, `studio_read/edit_docx`, `studio_read/edit_pptx`, `studio_video_clip`, `studio_app_*`). |
| `web/mcp-shell.ts` | Done | Outer `@modelcontextprotocol/ext-apps` (`App`) bridge hosting `<iframe id="studio-frame">` and relaying `sendMessage`, `updateModelContext`, `openLink`, theme, and capabilities. |
| `web/adapters/md-markpilot.ts` | Done | Full `__dshmd` v2 parent host for untouched `renderer-cm6/index.html` (`open`, `live-bind`, `live-exchange`, `manual-save`, `insert-quote`, `edit-target`, `insert-to-chat`, `read-file-base64`, `export-pdf`, `theme`, `appearance`). |
| `web/adapters/code-cm6.ts` | Done | Multi-language CodeMirror 6 editor + floating selection bar + `@codemirror/merge` side-by-side Diff view. |
| `web/adapters/sheet-univer.ts` | Done | `@univerjs/presets` + `@univerjs/preset-sheets-core` spreadsheet UI + active A1 range tracker + quote/AI formula toolbar. |
| `web/adapters/word-canvas.ts` | Done | `@hufe921/canvas-editor` paginated A4 Word editor + ribbon + outline + responsive narrow-pane zoom + quote/AI polish. |
| `web/adapters/slide-canvas.ts` | Done | Interactive PPT visual canvas (thumbnails, add/dup/reorder/delete slide, drag + snap guides, 8 resize handles + rotate handle, double-click inline text/table edit, shapes/images, speaker notes, fullscreen slideshow). |
| `web/adapters/video-pro.ts` | Done | HTTP 206 player + `0.25x–4x` rate + `,`/`.` frame step + `[`/`]` A-B loop + subtitles + frame capture into Markdown + FFmpeg clip to AI. |
| `web/workbench/{app.ts,styles.css,index.html}` | Done | Unified Studio shell: collapsible file explorer, category pills, search, quick file creator, multi-tab bar, transparent mode, dark/light toggle, AI 「修改此处」 Modal, and Multi-Round Diff & Rollback Drawer. |

---

## 4. Non-Negotiable Architecture Invariants (Do NOT Break!)

1. **MarkPilot Relative Image Route Probe (`dsh-bridge.js` lines 262–370)**:
   - When `renderer-cm6/index.html` is mounted at `/s/<token>/markpilot/renderer-cm6/index.html`, `dsh-bridge.js` computes `IMG_ROUTE = "/s/<token>/markpilot/img/"` from `location.pathname` and probes `GET /s/<token>/markpilot/img/C%3A/__dshmd_probe__/probe.png`.
   - It **ONLY** enables relative Markdown `<base href>` if that probe returns **HTTP `404` with `Content-Type: text/plain`**! If a server returns `404 application/json`, `dsh-bridge.js` permanently disables relative images for that iframe! (`studio-daemon.mjs` `serveMarkpilotImage` already implements this exact `404 text/plain` behavior — keep it intact!)
2. **Why Capability Path Token `/s/<token>/...` Is Used Instead of Cookies**:
   - Antigravity renders `ui://markpilot-studio/app.html` inside an isolated iframe on a unique/opaque origin where Chromium blocks third-party cookies and `localStorage`. Embedding `/s/<token>/workbench/index.html` via `_meta.ui.csp.frameDomains: ["http://127.0.0.1:<port>"]` gives the workbench a real `http://127.0.0.1:<port>` origin (so Web Workers like `markdown-worker.js`, `localStorage` themes, `<video>` Range requests, and relative `<img>` URLs all work natively while remaining 100% 256-bit token-authenticated).
3. **Antigravity Plugin & MCP App Constraints**:
   - `studio_open` MUST keep all parameters optional (`{}` launch from `+` menu or left sidebar).
   - Keep `CallToolResult` well under `1 MiB` (fetch heavy payloads over daemon HTTP or `APP_ONLY` tools).
   - **NEVER** hand-edit `C:\Users\Administrator\.gemini\config\config.json` or call restricted LS RPCs (`JetboxWriteState`, `DeletePlugin`, `InstallCustomization`). Installing a folder with `plugin.json` into `C:\Users\Administrator\.gemini\config\plugins\markpilot-studio` auto-discovers it live; reload its MCP server via `RefreshMcpServers` (`{"serverName": "markpilot-studio_studio"}`).

---

## 5. Remaining Tasks for Claude (Ordered Execution Plan)

### Task 1: Runtime Smoke-Test & UI Polish
1. Start `StudioDaemon` / `mcp-server.mjs` against real files and inspect the live UI in headless/headed Edge or Playwright (`playwright-core` is already installed in `agy-studio/node_modules`, and Edge is at `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe` or `C:\Program Files\Microsoft\Edge\Application\msedge.exe`).
2. Verify and polish any runtime UI/CSS edge cases across all 6 tabs:
   - **Markdown (`md-markpilot.ts`)**: Verify `open` -> `apply-result` -> `live-bind` -> `live-exchange` round-trip, KaTeX math click-to-source, Mermaid diagram rendering, transparent toggle (`[data-mp-transparent="on"]`), selection floating `引用` & `修改此处` buttons, and A4 PDF export.
   - **Excel (`sheet-univer.ts`)**: Verify `@univerjs/preset-sheets-core` mounts cleanly without missing worker/CSS warnings, renders multi-sheet formulas/merges/colors, tracks selection ranges, and saves back via `univerAPI.getActiveWorkbook().save()`.
   - **Word (`word-canvas.ts`)**: Verify `@hufe921/canvas-editor` renders paginated A4 canvas, ribbon formatting commands, outline jump, and saves cleanly back to `.docx` without losing `<w:sectPr>` / headers / footers.
   - **PPT (`slide-canvas.ts`)**: Verify slide thumbnail scaling, drag/resize/rotate handles, alignment snap guides, double-click text/table editing, speaker notes persistence, and fullscreen presentation mode.
   - **Code (`code-cm6.ts`) & Diff Drawer**: Verify syntax highlighting, floating selection pill, `@codemirror/merge` side-by-side Diff view, and 1-click Diff rollback.
   - **Video (`video-pro.ts`)**: Verify `HTTP 206` Range seeking, `,`/`.` frame-stepping, `[`/`]` A-B loop, `📸 截帧入笔记` auto-insertion into an open `.md` tab, and `🤖 切片发给 AI 看片`.

### Task 2: Populate Rich Demo Workspace (`e:\agy\markpilot-studio\demo-workspace\`)
Create a ready-to-inspect showcase folder for user acceptance containing:
- `01-stochastic-control-notes.md` — Rich Markdown with multi-line aligned HJB PDEs, matrices, tables containing inline formulas, Mermaid architecture diagram, and code blocks.
- `02-quant-backtest.py` — Clean Python quantitative simulation script.
- `03-financial-model.xlsx` — Multi-sheet Excel workbook with real `=SUM(...)` / `=AVERAGE(...)` formulas, currency formatting, styled headers, and merged title banner.
- `04-product-architecture.docx` — Styled Word proposal with Heading 1–3, comparison table, custom header & footer.
- `05-launch-deck.pptx` — 4–5 slide visual presentation (dark cover slide, architecture shapes slide, metrics table slide, roadmap slide + speaker notes).
- `06-demo-clip.mp4` + `06-demo-clip.vtt` — Short clean test video (generated via `ffmpeg` `testsrc2` + `sine` or copied sample) with WebVTT subtitles for instant streaming/frame-capture/clip testing.

### Task 3: Automated E2E Verification Suite (`agy-studio/tests/run-all.mjs`)
Write and run automated tests covering:
1. **Kernel Integrity Check**: Verify all 124 files in `vendor/markpilot/renderer-cm6/cm6/` match `core.json` SHA-256 100%.
2. **MCP JSON-RPC Protocol Test**: Spawn `server/mcp-server.mjs` over stdio, test `initialize`, `resources/list`, `resources/read` (`ui://markpilot-studio/app.html`), `tools/list`, and `tools/call` across `studio_open` (`{}` and with file paths), `studio_read/edit_markdown`, `studio_read/edit_code`, `studio_read/edit_xlsx`, `studio_read/edit_docx`, `studio_read/edit_pptx`, and `studio_video_clip`. Assert all `CallToolResult` payloads are `< 1 MiB`.
3. **Office OpenXML Round-Trip & Rollback Probes**: Verify edited `.xlsx`, `.docx`, and `.pptx` re-open cleanly with formulas/headers/slides/notes intact, and verify `diff/rollback` restores exact pre-edit state.
4. **Real Browser Playwright E2E + Visual Screenshots**: Open the live Studio Workbench in headless Edge via `playwright-core`, click through all 6 file types + Diff Drawer, assert zero uncaught page errors, and capture verification screenshots.

### Task 4: Global Antigravity Plugin Installation (`scripts/install-plugin.mjs`)
1. Write `agy-studio/scripts/install-plugin.mjs` (`npm run install:agy`) to install/sync the plugin to:
   `C:\Users\Administrator\.gemini\config\plugins\markpilot-studio`
   - Copy `plugin.json`, `assets/`, `rules/`, `skills/`, `server/`, `web/dist/`, `vendor/markpilot/`, `package.json`, and `node_modules/` (or junction `node_modules` & `vendor` on Windows for instant zero-copy sync!).
   - In the installed `C:\Users\Administrator\.gemini\config\plugins\markpilot-studio\mcp_config.json`, set:
     ```json
     {
       "mcpServers": {
         "studio": {
           "command": "D:\\tool\\nodejs\\node.exe",
           "args": [
             "--no-warnings",
             "${PLUGIN_ROOT}/server/mcp-server.mjs",
             "--plugin-root=${PLUGIN_ROOT}",
             "--data-dir=${PLUGIN_DATA}"
           ]
         }
       }
     }
     ```
     (Keep `"command": "node"` in the Git repo's `agy-studio/mcp_config.json` for cross-platform portability!)
2. Verify Antigravity Language Server discovery (if running inside Antigravity with `ANTIGRAVITY_LS_ADDRESS` & `ANTIGRAVITY_CSRF_TOKEN`):
   - Call `GetAllPlugins` (piped through `jq` — never unfiltered!) to confirm `dir: "markpilot-studio"` is discovered and enabled.
   - Call `RefreshMcpServers` with `{"serverName": "markpilot-studio_studio"}`.

### Task 5: Documentation & GitHub Fork Push
1. Write a clean user-facing `e:\agy\markpilot-studio\agy-studio\README.md` (with MIT attribution to `ltmroberthk915/markpilot`, setup instructions, and feature overview; keep upstream root `README.md` intact).
2. Check `git status` to ensure `node_modules/`, `vendor/`, and `.studio-data/` are ignored (`agy-studio/.gitignore` already ignores them while keeping `agy-studio/web/dist/` tracked for out-of-the-box usage).
3. Commit cleanly and push to `origin` (`https://github.com/Ka1serAuguest/markpilot.git`).
