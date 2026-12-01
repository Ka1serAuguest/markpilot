# MarkPilot Studio frontend handoff for Claude

Wave 3 completes the backend. Use the documented HTTP routes, WebSocket events, editor payloads, and MCP tools as the contract for rebuilding the workbench in `web/`. [BACKEND_API.md](BACKEND_API.md)

The Wave 3 workspace kept the frontend source and bundles, the vendored MarkPilot kernel, and installed Antigravity plugins untouched.

## Baseline verification

```sh
npm run test:backend
```

The Wave 3 run passed all 30 checks with zero failures in about five seconds. The suite covers file locks and text encoding, Office round-trips, media, filesystem and socket events, and real stdio JSON-RPC calls to all 20 tools. It uses local FFmpeg/ffprobe and temporary workspaces and loads the existing shell HTML directly. `FFMPEG_PATH` and `FFPROBE_PATH` can point to local binaries.

## Start here

- **Outer shell**. Keep the `ui://markpilot-studio/app.html` MCP resource, the `<!--__STUDIO_BOOTSTRAP__-->` marker in the built shell, and the `@modelcontextprotocol/ext-apps` bridge. `studio_open` must still accept `{}` for the Antigravity `aux_pane` and `global` entrypoints. It also supplies file and jump coordinates in `structuredContent`.
- **Workbench connection**. Mount the workbench iframe on the loopback origin supplied by bootstrap. Use `baseUrl` for every API and asset request and `wsUrl` for notifications. The 48-hex-character capability is part of the URL path. Use the current bootstrap after restarting the daemon.
- **Markdown**. Embed the original same-origin `markpilot/renderer-cm6/index.html`. Verify the `__dshmd` protocol v2 handshake and room lifecycle from `md/open` through `md/live` and `md/save`. The relative image probe at `/s/<token>/markpilot/img/C%3A/__dshmd_probe__/probe.png` must return `404 text/plain`. Relay `live-refresh` into the renderer so agent edits arrive through LiveDocuments with the existing editor history.
- **Editor saves**. Retain the open revision for each tab and pass it as `baseRevision`. On `409`, keep the local draft and inspect the current server version. Preserve sheet `readWindow` on partial workbook saves and Word `canvasData` extensions on round-trip. Use the native `deck.slides[].elements[].paragraphs` model for rich slide text.
- **Agent actions**. The outer shell relays quoted material through `updateModelContext` and requests through `sendMessage`. Give the agent the absolute file path, revision, selection coordinates, and selected content. The matching `studio_edit_*` tool writes the edit, records a Diff, and notifies the workbench.

## Features ready to wire

| Workbench area | Backend surface |
| --- | --- |
| Explorer and search | Workspace tree and state, filesystem create/move/duplicate/delete/download, and cross-format search with line/column, A1 cell, Word block, slide, and subtitle time jumps. |
| Markdown and code | Lossless text saves, Markdown heading spans with frontmatter/math/Mermaid structure, live section edits, and atomic batches. |
| Excel, Word, and PowerPoint | Univer workbook windows, Word blocks and Canvas Editor data, and the PowerPoint deck model with rich paragraphs, connectors, presets, notes, and duplicate slides. |
| Diff drawer | `diff/list`, `diff/detail` with unified hunks, guarded `diff/rollback` and `diff/redo`, and app-only MCP equivalents. |
| Bookmarks and reviews | Persistent annotation list/upsert/delete and the `annotation-updated` event. Use file-specific anchors for comments, bookmarks, or video pins. |
| Media | Range streaming, frame capture into Markdown, multimodal clips, waveform buckets, thumbnail URLs, and SRT/VTT cue reading and editing. |
| Converters | Markdown to Word, Word to Markdown with extracted assets, and XLSX/CSV/TSV to Markdown tables. |

## Code map

- `server/mcp-server.mjs` is the stdio entrypoint and App resource provider. `server/studio-daemon.mjs` serves the loopback HTTP and WebSocket contracts.
- `server/live-hub.mjs` handles revisions, file locks, LiveDocuments, the Diff Ledger, and persistent annotations. `server/workspace-index.mjs` handles tree traversal and cross-format search.
- `server/office-xlsx.mjs`, `server/office-docx.mjs`, `server/office-pptx.mjs`, `server/doc-convert.mjs`, and `server/media-tools.mjs` own format parsing and writing. PowerPoint saves regenerate the package from the supported deck model.
- `web/mcp-shell.ts`, `web/shared/`, `web/workbench/`, and `web/adapters/` contain the current frontend reference implementation. The backend looks for the shell and workbench bundles in `web/dist/`.
- `tests/backend-suite.mjs` runs all three backend waves. `tests/run-all.mjs` is the browser and host-facing regression suite for the frontend work.

For frontend acceptance, exercise one open, edit, save, and reopen per file type. Include a live Markdown edit with unsaved user text, an external-change conflict, a guarded rollback/redo, a search jump, and a media seek with subtitles. The backend and protected-path verification for Wave 3 is complete.
