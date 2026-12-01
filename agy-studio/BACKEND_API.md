# MarkPilot Studio backend API

This is the wire contract for the workbench rebuild. HTTP carries document data and saves. WebSocket carries notifications. MCP exposes the editor to Antigravity and applies the agent's changes through the same hub.

## Bootstrap and capability URLs

`server/mcp-server.mjs` runs over stdio and starts one `StudioDaemon` on `127.0.0.1`, normally on an ephemeral port. Launch options are `--plugin-root=...`, `--data-dir=...`, `--workspace=...`, and `--port=...`. The path options also accept `STUDIO_PLUGIN_ROOT`, `STUDIO_DATA_DIR`, and `STUDIO_WORKSPACE`. State defaults to `~/.gemini/antigravity-markpilot-studio`.

`StudioHub` keeps the Diff Ledger, recent files, workspace state, and annotations in `studio-ledger.sqlite`. The vendored LiveDocuments host keeps collaborative Markdown rooms in `markpilot-live-v1/rooms.sqlite`. Custom theme CSS and cached media previews live under `themes/` and `media-cache/` in the data directory.

The daemon generates a fresh 192-bit token encoded as 48 hex characters. Use the injected `baseUrl` for every HTTP call and `wsUrl` for WebSocket. The token grants the holder access to local paths the daemon process can read or write. `workspaceRoot` selects what to browse and search. Keep capability URLs within the trusted Studio frames and refresh the bootstrap after a restart.

`resources/list` advertises `ui://markpilot-studio/app.html` with MIME type `text/html;profile=mcp-app`. `resources/read` serves `web/dist/mcp-shell.html` with `<!--__STUDIO_BOOTSTRAP__-->` replaced by a script assigning `window.__STUDIO_BOOTSTRAP__` before the shell starts.

```ts
interface StudioBootstrap {
  daemonOrigin: string       // http://127.0.0.1:<port>
  baseUrl: string            // daemonOrigin + /s/<token>
  wsUrl: string              // ws://127.0.0.1:<port>/s/<token>/ws
  workbenchUrl: string       // baseUrl + /workbench/index.html
  defaultWorkspace: string   // canonical absolute path
}
```

Resource metadata sets `_meta.ui.prefersBorder` to `false` and `_meta.ui.csp` to the following domain lists. These are origins.

| CSP field | Entries |
| --- | --- |
| `resourceDomains` | `[daemonOrigin]` |
| `frameDomains` | `[daemonOrigin]` |
| `baseUriDomains` | `[daemonOrigin]` |
| `connectDomains` | `[daemonOrigin, "ws://127.0.0.1:<port>"]` |

Mount the workbench iframe on the daemon origin. Keeping the workbench and MarkPilot renderer same-origin gives the renderer its worker, relative images, and local theme storage. The outer MCP App frame can run on an isolated origin because requests carry the capability in the path.

### Public and static routes

| Method and path | Response |
| --- | --- |
| `GET /healthz` | `200` JSON `{ "ok": true, "service": "markpilot-studio-daemon" }` |
| `GET /favicon.ico` | `204` |
| `OPTIONS <path>` | `204` CORS preflight. The advertised methods are `GET, POST, PUT, OPTIONS`. The JSON routes below use GET and POST. |
| `GET /s/<token>/workbench[/...]` | Workbench HTML, JavaScript, CSS, and other assets from `web/dist/`. The default entry is `index.html`. |
| `GET /s/<token>/markpilot/renderer-cm6/<asset>` | Vendored renderer files. Mount at `renderer-cm6/index.html`. |
| `GET /s/<token>/markpilot/core.json` | Vendored kernel manifest. |
| `GET /s/<token>/markpilot/img/<encoded-path>` | Image bytes with the probe and path behavior described below. |

The workbench entry accepts `workspace` and `file` absolute paths, `line` (1-based), `sheet`, `range` (A1), `slide` (1-based), and `t` (seconds). The current shell also sets `theme` and a per-frame bridge `nonce`.

## HTTP conventions and errors

In the endpoint tables a route such as `md/open` means `POST /s/<token>/api/md/open` when paired with POST. Encode GET parameters with `URLSearchParams`. POST accepts a JSON object with `Content-Type: application/json` and a body limit of 64 MiB. The TypeScript shapes below describe the exact JSON fields. `?` means the field may be omitted. Paths in the examples are absolute on the machine running Studio.

```ts
type JsonValue = null | boolean | number | string | JsonValue[] | { [key: string]: JsonValue }
type JsonObject = { [key: string]: JsonValue }
type Ok = { ok: true }
type FileKind = 'markdown' | 'code' | 'xlsx' | 'docx' | 'pptx' | 'media'
type Revision = string
type FilePathRequest = { filePath: string }
type AlternatePathRequest = FilePathRequest | { path: string }
type FileRevision = Ok & { filePath: string, revision: Revision }

interface ApiError {
  ok: false
  error: string
  code?: string
  currentRevision?: Revision | null
  expectedRevision?: Revision
}
```

JSON replies use `application/json; charset=utf-8`, `Cache-Control: no-store`, and `Access-Control-Allow-Origin: *`. Branch on the HTTP status and `code` where present. Errors emitted directly by individual routes can omit `code`.

| Status | Cases and codes |
| --- | --- |
| `200` | JSON success or full file download or stream. `fs/stat` also returns `200` for an absent path with `exists: false`. |
| `206` | Media response for one satisfiable byte range. |
| `400` | `STUDIO_BAD_REQUEST` for invalid JSON, oversized bodies, validation failures, invalid A1 selections, invalid search regex, or malformed targets. Unknown `md/live` actions also return `400`. |
| `403` | Invalid capability prefix or WebSocket upgrade path. HTTP prefix failures use `text/plain`. Protected thumbnail cache reads use `STUDIO_FORBIDDEN`. Image routes also reject unsupported extensions. |
| `404` | `ENOENT`, `STUDIO_FILE_NOT_FOUND`, `MP_FILE_MISSING`, unknown APIs, or an unavailable Diff detail. Static assets, image probes, and missing media streams have plain-text variants. |
| `409` | `STUDIO_STALE_REVISION`, `STUDIO_ROLLBACK_CONFLICT`, `EEXIST`, `ENOTEMPTY`, `MP_FILE_CONFLICT`, `MP_LIVE_STALE`, `MP_SAVE_BUSY`, or `fs/create` with an existing target and no overwrite. |
| `416` | Media Range is invalid or unsatisfiable. Includes `Content-Range: bytes */<length>`. |
| `422` | `MP_BINARY` or `MP_ENCODING` on a text operation. |
| `500` | Other exceptions. `code` is the original error code when available or `STUDIO_INTERNAL_ERROR`. PDF render failures use their own `MP_PDF_*` codes. |

Keep `revision` opaque. Send the last open/read/save revision as `baseRevision` on edits and saves. On `409`, preserve the local buffer, read the current authority, and reconcile before resubmitting. Conflicts that compare revisions include `currentRevision` and `expectedRevision`. The hub serializes in-process writers by canonical path and uses atomic file replacement. Text tools keep the existing encoding, BOM, and dominant line endings.

## WebSocket

Connect to `bootstrap.wsUrl`. The client can send the JSON message `{ "type": "ping" }`. Events are JSON objects broadcast to current connections. Refresh state from HTTP on reconnect. Updates carry identifiers and revisions, while document contents come from HTTP or the Markdown exchange.

```ts
interface OpenJump {
  line: number | null
  sheet: string | null
  range: string | null
  slideIndex: number | null
  timeSeconds: number | null
}

type FsChanged =
  | { type: 'fs-changed', action: 'mkdir', dirPath: string }
  | { type: 'fs-changed', action: 'create', filePath: string }
  | { type: 'fs-changed', action: 'rename', fromPath: string, toPath: string }
  | { type: 'fs-changed', action: 'delete', targetPath: string }
  | { type: 'fs-changed', action: 'duplicate', filePath: string, copyPath: string }

type StudioEvent =
  | { type: 'connected', defaultWorkspace: string }
  | { type: 'pong', at: number }
  | ({ type: 'open-file', filePath: string, category: FileKind, workspaceRoot: string } & OpenJump)
  | {
      type: 'file-updated', filePath: string, fileKind: FileKind, actor: string
      revision: Revision, diffId: string, liveEpoch?: string, liveVersion?: number
    }
  | {
      type: 'live-refresh', filePath: string, epoch: string, version: number
      revision: Revision, forceSave?: true
    }
  | { type: 'diff-recorded', entry: DiffRecordedEntry }
  | { type: 'disk-changed', filePath: string, fileKind: FileKind, at: number }
  | { type: 'workspace-changed', workspaceRoot: string, at: number }
  | FsChanged
  | { type: 'annotation-updated', action: 'upsert' | 'delete', annotation: Annotation }
```

| Event | Trigger and workbench action |
| --- | --- |
| `connected` | Sent once on socket connect with the daemon's current workspace. |
| `pong` | Reply to `ping`. `at` is Unix milliseconds. |
| `open-file` | `studio_open` with an existing target. Select the workspace, open the tab, then apply the jump. An app that just mounted can recover the same target from the tool result. |
| `file-updated` | Agent or HTTP structured edits and Diff restoration. Refresh clean tabs. With a live Markdown room, relay `live-refresh` through the renderer and pull the changes via exchange. |
| `live-refresh` | Agent append or rollback/redo in an active Markdown room. `forceSave: true` marks a restoration. Synchronize before saving. |
| `diff-recorded` | A new ledger entry. Refresh the drawer. Rollback and redo use `file-updated` and change the existing entry's `undoneAt`. |
| `disk-changed` | A debounced watcher notification for an opened file. Reload a clean tab or reconcile a dirty one. |
| `workspace-changed` | A debounced directory-entry change under a watched root. Refresh the workspace tree. |
| `fs-changed` | A successful filesystem action. Update tabs, paths, and tree using the action-specific fields. |
| `annotation-updated` | A successful upsert or deletion. The annotation contains the saved or removed row. |

## Workspace, search, and filesystem

| Method | Route | Request | 200 response |
| --- | --- | --- | --- |
| GET | `workspace/tree` | `WorkspaceTreeQuery` | `WorkspaceTreeResponse` |
| POST | `workspace/state` | `WorkspaceStateRequest` | `Ok` |
| GET | `workspace/search` | `WorkspaceSearchQuery` as query parameters | `WorkspaceSearchResponse` |
| POST | `workspace/search` | `WorkspaceSearchRequest` | `WorkspaceSearchResponse` |
| GET | `fs/stat` | `?path=<absolute file or directory>` | `FsStatResponse` |
| GET | `fs/download` | `?path=<absolute file>` | File bytes, MIME type, length, and `Content-Disposition: attachment` with encoded filename |
| POST | `fs/create` | `FsCreateRequest` | `Ok & { filePath: string, category: FileKind }` |
| POST | `fs/mkdir` | `{ "dirPath": "/project/folder" }` | `Ok & { dirPath: string }` |
| POST | `fs/rename` | `FsRenameRequest` | `Ok & { fromPath: string, toPath: string }` |
| POST | `fs/delete` | `FsDeleteRequest` | `Ok & { targetPath: string }` |
| POST | `fs/duplicate` | `FsDuplicateRequest` | `Ok & { filePath: string, copyPath: string }` |

```ts
interface WorkspaceTreeQuery {
  root?: string                 // defaults to the daemon workspace
  category?: string             // comma-separated categories or extensions
  query?: string                // case-insensitive relative-path substring
  includeHidden?: boolean       // default false
  maxFiles?: number             // default 600
}
interface WorkspaceFile {
  name: string
  filePath: string
  relativePath: string          // forward slashes
  category: FileKind
  bytes: number
  mtimeMs: number
}
interface WorkspaceDirectory {
  name: string
  directoryPath: string
  relativePath: string
  fileCount: number
  children: WorkspaceDirectory[]
}
interface RecentFile {
  filePath: string
  fileName: string
  fileKind: FileKind
  workspacePath: string
  position: Partial<{ line: number, sheet: string, range: string, slideIndex: number, timeSeconds: number }> | null
  openedAt: number
}
interface WorkspaceTreeResponse extends Ok {
  workspaceRoot: string
  files: WorkspaceFile[]
  directories: WorkspaceDirectory[]
  recent: RecentFile[]
  savedState: JsonValue
}
interface WorkspaceStateRequest {
  workspaceRoot?: string
  state?: JsonValue             // falls back to {} when omitted
}

interface WorkspaceSearchRequest {
  query: string
  root?: string
  workspaceRoot?: string        // alias of root
  category?: string | string[] // alias of categories
  categories?: string | string[]
  caseSensitive?: boolean
  regex?: boolean
  maxResults?: number           // non-negative integer, defaults to 100
}
type WorkspaceSearchQuery = Omit<WorkspaceSearchRequest, 'category' | 'categories'> & {
  category?: string
  categories?: string
}
type SearchJump =
  | { line: number, column: number, timeSeconds?: number } // Markdown, code, SRT/VTT
  | { sheet: string, address: string }                     // XLSX
  | { blockId: string }                                    // Word paragraph or table block
  | { slideIndex: number }                                 // PowerPoint element or speaker notes
interface SearchHit {
  filePath: string
  relativePath: string
  category: FileKind
  snippet: string
  jump: SearchJump
}
interface WorkspaceSearchResponse extends Ok { workspaceRoot: string, hits: SearchHit[] }

interface FsStatResponse extends Ok {
  filePath: string
  exists: boolean
  size: number | null
  mtimeMs: number | null
  category: FileKind | 'directory'
  revision: Revision | null
  isFile: boolean
  isDirectory: boolean
}
interface FsCreateRequest extends FilePathRequest { content?: string, overwrite?: boolean }
interface FsRenameRequest { fromPath: string, toPath: string, overwrite?: boolean }
interface FsDeleteRequest { targetPath: string, recursive?: boolean }
interface FsDuplicateRequest extends FilePathRequest { targetPath?: string }
```

For GET, serialize booleans as `true`/`false` and numbers as decimal strings. `1` also enables a flag. POST search accepts a literal string by default and uses the `regex` and `caseSensitive` flags when true. It searches saved disk data. Markdown and code line/column and slides are 1-based. Subtitle hits have category `code` and can be filtered with `subtitles`, `srt`, or `vtt`. A hit within a cue can carry `timeSeconds`. Spreadsheet jumps use `address` as the editor's A1 range. Word uses the block ID from the current open response.

`workspace/tree` returns up to 20 recent files from the Studio ledger and the saved state for the requested root. `fs/create` uses the built-in Markdown and Office templates for those file types and accepts `content` for code/text. Rename updates recent paths and annotation paths. Recursive deletion is opt-in. `fs/duplicate` chooses `-copy`, `-copy-2`, and so on when the target is omitted.

```json
{"query":"Revenue","workspaceRoot":"/project","categories":["markdown","xlsx","subtitles"],"maxResults":50}
```

## MarkPilot CM6 integration

Keep `vendor/markpilot/` intact. Use `baseUrl + '/markpilot/renderer-cm6/index.html'` as the iframe source with same-origin access from the workbench. The renderer loads `dsh-bridge.js` before CM6. It owns the editor buffer, selection, undo history, math, Mermaid, and the document-relative `<base>`.

**Image probe invariant.** The bridge derives the capability-relative prefix from the renderer URL and requests `GET /s/<token>/markpilot/img/C%3A/__dshmd_probe__/probe.png`. The success signal for this capability check is HTTP `404` with a `Content-Type` starting with `text/plain`. A JSON `404` makes the bridge cache that the route is unavailable in this iframe. For real images, encode each path segment and keep the slash separators. `md/open` supplies a Windows-style root path such as `E:/project` or `Z:/project` on POSIX. The image route removes the synthetic `Z:` on POSIX.

### Parent and renderer messages

The envelope is `{ __dshmd: true, dir: 'up' | 'down', type: string, content: ... }`. Accept renderer messages from the mounted iframe window and its daemon origin. Use a distinct `docToken` for each mounted document. The renderer's document session/epoch used by `apply-result` and `setValue` is separate from the LiveDocuments ticket `epoch`.

| Direction and type | Contract |
| --- | --- |
| Up `bridge-ready`, `init` | Renderer readiness. Use `init` to send the initial open after bridge handlers are installed. |
| Down `open` | `{ protocol: 2, docToken, applyId, serial, content, rootPath, expected: null, kind: 'open' }`. Use a unique `applyId` and increasing `serial`. |
| Up `apply-result` | `{ protocol: 2, docToken, applyId, applied, reason, session, composing }`. Bind the room after a matching successful receipt. |
| Down `live-bind` | `{ protocol: 2, docToken, text, live }` with the body and ticket from `md/open`. |
| Up `live-exchange` | `{ protocol: 2, docToken, id, client, request }`. Relay to HTTP `md/live` `exchange`. |
| Down `live-exchange-result` | `{ protocol: 2, docToken, id, response }` with the matching id and full JSON HTTP receipt, including a structured failure if the call fails. |
| Down `live-refresh` | `{ protocol: 2, docToken }` prompts the facade to exchange. Forward the daemon WebSocket event using this message. |
| Down `live-flush` / up `live-flush-result` | Flush outstanding renderer edits with `{ protocol: 2, docToken, id }` and correlate the result by `id` before obtaining a save snapshot. |
| Down `live-unbind` / up `live-leave` | Unbind the renderer and relay `{ action: 'leave', client }` to HTTP. Release its ticket when the tab closes. |
| Up `document-delta` and `composition` | Drive dirty state and respect composition before taking a save snapshot. The renderer owns the text and edit sequence. |
| Down `requestText` / up `text` | Request `{ protocol: 2, docToken, id }`. The reply carries the same id and `text`, plus `session`, `lastApply`, and `composing`. |
| Up `manual-save` | Use the same save flow as the workbench toolbar. |
| Down `setValue` | Reserved for intentional reload. Its v2 envelope uses the last renderer `session` as `expected`. Agent changes to a bound room arrive via exchange. |
| Up `insert-quote`, `edit-target`, `insert-to-chat` | Relay selection or chat text to the outer MCP App bridge. Carry the file path, revision, and 1-based selected lines with co-editing requests. |
| Up `host-invoke` / down `host-result` | Correlate `{ id, cmd, args }` with `{ id, result }` or `{ id, error }`. Map `read-file-base64` to `md/read-image-base64`, `export-pdf` to `pdf/export`, and `export-pdf-cancel` to `pdf/cancel`. The PDF reply uses `path: outputPath`. |
| Down `theme`, `appearance`, `toast` | Theme accepts `{ dark, mode }`, appearance accepts `{ transparent, workbenchCollapsed }`, and toast accepts a string. |
| Up `openLink` | Forward external navigation to the outer MCP App. |

### Room lifecycle and Markdown HTTP

1. Call `md/open`. It reads disk identity and joins LiveDocuments. If the join fails, `live` is `null` and the response carries disk content. Mount the renderer and send `open`, then `live-bind` after the apply receipt when a ticket is present.
2. Relay `md/live` exchanges and track the acknowledged room version. Use `live-refresh` to pull an external update. An active room is the authority for structured Markdown reads and edits, including unsaved changes. The hub appends the agent's grouped splice to the SQLite room and broadcasts a refresh.
3. Flush the renderer, get its text snapshot, and send `md/save` with the ticket and matching version. Capture `baseRevision` for guarded writes and handle disk drift before retrying. Use `md/live` `refresh` for disk reconciliation. Use `discard: true` only for an explicit reload of a dirty room. Send `leave` when closing or replacing the editor.

| Method | Route | Request | 200 response |
| --- | --- | --- | --- |
| POST | `md/open` | `FilePathRequest` | `MarkdownOpenResponse` |
| POST | `md/live` | `MarkdownLiveRequest` | `MarkdownLiveResponse` for the matching action |
| POST | `md/save` | `MarkdownSaveRequest` | `MarkdownSaveResponse` |
| POST | `md/structure` | `AlternatePathRequest` | `MarkdownStructureResponse` |
| POST | `md/edit` | `MarkdownEditRequest` | `MarkdownEditResponse` |
| GET | `md/themes` | No parameters | `Ok & { themes: MarkdownTheme[] }` |
| POST | `md/themes` | `ThemeSaveRequest` | `Ok & { theme: MarkdownTheme }` |
| POST | `md/read-image-base64` | `{ "path": "/project/assets/logo.png" }`. Accepts a local `file:` URL or the renderer's `Z:` prefix on POSIX. | `ImageBase64Response` |
| POST | `md/paste-image` | `PasteImageRequest` | `PasteImageResponse` |
| POST | `pdf/export` | `PdfExportRequest` | `PdfExportResponse` |
| POST | `pdf/cancel` | `{ "jobId": "print-5" }` | `Ok & { canceled: boolean }` |

```ts
interface LiveHead {
  epoch: string
  version: number
  savedVersion: number
  diskHash: string
}
interface LiveTicket extends LiveHead { client: string }
interface MarkdownOpenResponse extends FileRevision {
  rootPath: string
  content: string
  diskHash: string
  live: LiveTicket | null
}
interface TextSplice {
  from: number                  // UTF-16 offset, inclusive
  to: number                    // UTF-16 offset, exclusive
  insert: string
}
interface LiveExchangeRequest {
  epoch: string
  version: number
  seq?: number                  // begins at 1, required when changes is present
  changes?: TextSplice[]
}
interface LiveUpdate {
  version: number
  client: string
  seq: number
  changes: TextSplice[]
  groupId: string | null
  undoOf?: string[]
}
interface LiveExchangeValue extends LiveHead { updates: LiveUpdate[] }
interface LiveRefreshValue extends LiveHead { changed: boolean, unsavedDraft?: true }
type MarkdownLiveRequest =
  | { action: 'exchange', client: string, request: LiveExchangeRequest }
  | { action: 'refresh', client: string, epoch: string, options?: { discard?: boolean } }
  | { action: 'leave', client: string }
type MarkdownLiveResponse = (Ok & { value: LiveExchangeValue | LiveRefreshValue }) | Ok

interface SaveOptions extends FilePathRequest {
  baseRevision?: Revision
  recordDiff?: boolean
  summary?: string
}
interface TextSaveRequest extends SaveOptions { content?: string }
interface TextSaveResponse extends FileRevision { diffId?: string }
interface MarkdownSaveRequest extends TextSaveRequest {
  client?: string
  epoch?: string
  version?: number
}
interface MarkdownSaveResponse extends TextSaveResponse {
  savedVersion?: number
  diskHash?: string
}

interface Heading {
  level: number
  title: string
  slug: string
  line: number
  endLine: number
}
interface LineSpan { startLine: number, endLine: number }
interface MarkdownStructure {
  frontmatter: (LineSpan & { raw: string }) | null
  headings: Heading[]
  mathBlocks: (LineSpan & { latex: string })[]
  mermaidBlocks: (LineSpan & { code: string })[]
}
interface MarkdownStructureResponse extends FileRevision {
  authority: 'live' | 'disk'
  structure: MarkdownStructure
}
interface MarkdownMutation {
  fromLine?: number
  toLine?: number
  oldString?: string
  newString?: string
  appendString?: string
  heading?: string
  headingLevel?: number
  sectionMode?: 'replace' | 'append' | 'prepend' | 'insertAfter'
  replaceAll?: boolean
}
type MarkdownMutationSpec = MarkdownMutation & { edits?: MarkdownMutation[] }
type MarkdownEditRequest = AlternatePathRequest & MarkdownMutationSpec & {
  baseRevision?: Revision
  summary?: string
  actor?: string
  spec?: MarkdownMutationSpec
  mutation?: MarkdownMutationSpec  // alias of spec
}
type MarkdownEditResponse =
  | (FileRevision & { unchanged: true })
  | (FileRevision & {
      authority: 'live' | 'disk', baseRevision: Revision, diffId: string
      linesBefore: number, linesAfter: number
    })

interface MarkdownTheme {
  name: string
  fileName: string
  filePath: string
  css: string
  source: 'upstream' | 'custom'
}
type ThemeSaveRequest = ({ name: string } | { fileName: string }) &
  ({ css: string } | { content: string })
interface ImageBase64Response extends Ok { base64: string, mime: string, bytes: number }
interface PasteImageRequest { markdownPath: string, base64: string, mime?: string }
interface PasteImageResponse extends Ok { outputPath: string, relativePath: string, markdownSnippet: string }
interface PdfExportRequest {
  html: string
  name?: string
  title?: string
  jobId?: string
  markdownPath?: string
  outputPath?: string
}
interface PdfExportResponse extends Ok { outputPath: string, name: string, bytes: number, pages: number, ms: number }
type PdfExportError = ApiError & { canceled?: boolean, stderr?: string }
```

`md/structure` reports 1-based inclusive heading spans from each ATX heading through its last section line, including nested headings. Frontmatter `raw` excludes the delimiters. Fenced headings are excluded from the outline. `md/edit` accepts flattened mutation fields, `spec`, or `mutation`. Batch coordinates refer to the original document and overlapping edits fail with `400`. A heading can be a title, slug, or ATX heading. `replace` replaces the body and includes the heading when the replacement starts with `#`. `prepend` inserts after the heading line, `append` appends to its section body before trailing blank lines, and `insertAfter` inserts after the whole section. Exact `oldString` replacement affects the first match unless `replaceAll` is true.

```json
{"filePath":"/project/spec.md","baseRevision":"<revision>","spec":{"edits":[{"heading":"Design","sectionMode":"prepend","newString":"Decision pending."},{"oldString":"TBD","newString":"Open","replaceAll":true}]}}
```

Theme save writes custom CSS using the basename in `name` or `fileName`. Image paste writes an asset next to the Markdown document (PNG by default, with MIME routing for JPEG and WebP). PDF export writes to `outputPath` when supplied, to the Markdown file's directory if `markdownPath` is supplied, or to the default workspace. It uses a local Chromium-family browser and returns `500` with `PdfExportError` on renderer failure.

## Code and Office documents

| Method | Route | Request | 200 response |
| --- | --- | --- | --- |
| POST | `code/open` | `FilePathRequest` | `CodeOpenResponse` |
| POST | `code/save` | `TextSaveRequest` | `TextSaveResponse` |
| POST | `xlsx/open` | `SpreadsheetOpenRequest` | `SpreadsheetOpenResponse` |
| POST | `xlsx/save` | `SpreadsheetSaveRequest` | `OfficeSaveResponse` |
| POST | `docx/open` | `FilePathRequest` | `WordOpenResponse` |
| POST | `docx/save` | `WordSaveRequest` | `WordSaveResponse` |
| POST | `pptx/open` | `FilePathRequest` | `SlideOpenResponse` |
| POST | `pptx/save` | `SlideSaveRequest` | `OfficeSaveResponse` |

```ts
interface CodeOpenResponse extends FileRevision {
  ext: string                  // lower-case with the leading dot, or ""
  content: string              // LF-normalized
  encoding: 'utf8' | 'utf16le' | 'utf16be'
  eol: '\n' | '\r\n' | '\r'
  bom: boolean
}
interface OfficeSaveResponse extends FileRevision { bytes: number, diffId?: string }
```

`recordDiff: true` on a save records a user-authored ledger entry. Agent edit tools automatically record snapshots. For Office editors, render the structured model and keep the returned revision alongside the local snapshot. The `preview` strings are intended for review and Diff display.

### Spreadsheet and Univer

```ts
type SheetSelection = { sheet?: string | number, range?: string }
type SpreadsheetOpenRequest = FilePathRequest & SheetSelection & { maxRows?: number }
interface SpreadsheetOpenResponse extends FileRevision {
  format: 'xlsx' | 'csv' | 'tsv'
  univerData: UniverData
  preview: string
}
interface SpreadsheetSaveRequest extends SaveOptions { univerData: UniverData }

type CellValue = string | number | boolean | null
interface A1Bounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}
interface UniverColor { rgb: string }
interface UniverBorder { s: 0 | 1 | 2 | 3, cl?: UniverColor }
interface UniverStyle {
  ff?: string | null            // font family
  fs?: number | null            // font size
  bl?: 0 | 1 | boolean
  it?: 0 | 1 | boolean
  ul?: { s: 0 | 1 }
  st?: { s: 0 | 1 }
  cl?: UniverColor | null
  bg?: UniverColor | null
  ht?: 0 | 1 | 2 | 3            // default / left / center / right
  vt?: 0 | 1 | 2 | 3            // default / top / middle / bottom
  tb?: number                   // 3 enables wrap
  n?: { pattern: string } | null
  bd?: Partial<Record<'t' | 'b' | 'l' | 'r', UniverBorder | null>>
}
interface UniverCell {
  v?: CellValue
  f?: string                    // formula with a leading =
  s?: string | UniverStyle | null
}
interface UniverSheet {
  id: string
  name: string
  rowCount: number
  columnCount: number
  cellData: Record<number, Record<number, UniverCell>>
  mergeData: A1Bounds[]
  columnData: Record<number, { w: number | null }>
  rowData: Record<number, { h: number | null }>
}
interface UniverData {
  id: string
  name: string
  appVersion: string            // currently "0.6.10"
  sheetOrder: string[]
  styles: Record<string, UniverStyle>
  sheets: Record<string, UniverSheet>
  readWindow?: { range: A1Bounds | null }
}
```

`cellData`, dimension-map keys, and `A1Bounds` use zero-based coordinates. Bounds are inclusive. Indexed object keys are strings in JSON. `w` and `h` are pixels in the Univer model. `v` on a formula cell is its cached result when available. Colors are returned as hex RGB. Workbook sheet IDs are `sheet_<id>` for XLSX and `sheet-1` for CSV/TSV.

`sheet` accepts a worksheet name, ID, or 1-based position. A sheet-qualified `range` takes precedence. `maxRows` limits the Markdown preview per sheet, with a default of 40. The `range` determines the cell window in `univerData`, with absolute grid indices retained. On XLSX a sheet-only open can set `readWindow.range` to `null`. Preserve the returned `readWindow` when saving a partial workbook. Saves with a window reconcile represented sheets and cells in that window. Full workbook saves reconcile sheet order and remove omitted sheets. Omitted cells within the write scope clear their values.

```json
{"filePath":"/project/budget.xlsx","sheet":"Summary","range":"B2:F15","maxRows":10}
```

### Word blocks and canvas data

```ts
type WordAlign = 'left' | 'center' | 'right' | 'alignment'
type WordSection = { 'w:sectPr': JsonObject[], ':@'?: Record<string, string> }
interface WordTextRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikeout?: boolean
  fontFamily?: string
  color?: string
  highlight?: string
  shading?: string
  size?: number                 // points
  style?: string                // Word run style ID
  href?: string
}
interface WordImage {
  rId: string
  zipPath: string
  dataUrl: string
  width?: number                // pixels
  height?: number
  alt?: string
  href?: string
}
type WordRun = WordTextRun | ({ kind: 'image' } & WordImage) | { kind: 'pageBreak' }
interface WordParagraph {
  id?: string                   // omitted for paragraphs inside table cells
  kind: 'paragraph'
  style: string
  headingLevel: number | null
  align: WordAlign
  text: string
  runs: WordRun[]
  images: WordImage[]
  isList: boolean
  listType?: 'ul' | 'ol'
  listLevel?: number
  listId?: string
  listStart?: number
  backgroundColor?: string
  section?: WordSection
}
interface WordPageBreak { id?: string, kind: 'pageBreak' }
interface WordCell {
  text: string
  colspan: number
  rowspan: number
  paragraphs: (WordParagraph | WordPageBreak)[]
  align: WordAlign
  verticalAlign?: string
  backgroundColor?: string
}
interface WordTable { id: string, kind: 'table', rows: WordCell[][] }
type WordBlock = ((WordParagraph | WordPageBreak) & { id: string }) | WordTable
interface WordOutlineItem { id: string, level: number, text: string }

type WordImageInput = Partial<WordImage> & { src?: string, value?: string, path?: string }
type WordRunInput = WordTextRun | ({ kind: 'image' } & WordImageInput) | { kind: 'pageBreak' }
type WordParagraphInput = Omit<Partial<WordParagraph>, 'runs' | 'images'> & {
  runs?: WordRunInput[]
  images?: WordImageInput[]
}
type WordCellInput = string | (Omit<Partial<WordCell>, 'paragraphs'> & {
  runs?: WordRunInput[]
  paragraphs?: (WordParagraphInput | WordPageBreak)[]
})
type WordBlockInput =
  | WordParagraphInput
  | (WordPageBreak & { id?: string })
  | ({ kind: 'image', id?: string } & WordImageInput)
  | { kind: 'table', id?: string, rows: WordCellInput[][] }

interface WordCanvasExtension {
  wordRunStyle?: string
  wordShading?: string
  wordSoftBreak?: boolean
  wordImageAlt?: string
  wordParagraphStyle?: string
  wordParagraphShade?: string
  wordSection?: WordSection
  wordEmptyParagraph?: boolean
  wordListId?: string
  wordListLevel?: number
  wordListStart?: number
}
interface WordCanvasCell {
  colspan: number
  rowspan: number
  value: WordCanvasElement[]
  backgroundColor?: string
  verticalAlign?: string
}
interface WordCanvasElement {
  type?: 'text' | 'title' | 'list' | 'table' | 'image' | 'hyperlink' | 'pageBreak' | 'latex' | 'separator'
  value: string
  valueList?: WordCanvasElement[]
  trList?: { tdList: WordCanvasCell[] }[]
  level?: 'first' | 'second' | 'third' | 'fourth' | 'fifth' | 'sixth'
  listType?: 'ul' | 'ol'
  listStyle?: 'disc' | 'decimal'
  listLevel?: number
  rowFlex?: WordAlign
  url?: string
  width?: number
  height?: number
  size?: number
  color?: string
  font?: string
  highlight?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikeout?: boolean
  extension?: WordCanvasExtension
}
interface WordCanvasData {
  header: WordCanvasElement[]
  main: WordCanvasElement[]
  footer: WordCanvasElement[]
}

interface WordOpenResponse extends FileRevision {
  headerText: string
  footerText: string
  blocks: WordBlock[]
  outline: WordOutlineItem[]
  canvasData: WordCanvasData
  preview: string
}
type WordSaveRequest = SaveOptions & { headerText?: string, footerText?: string } &
  ({ blocks: WordBlockInput[] } | { canvasData: Pick<WordCanvasData, 'main'> & Partial<WordCanvasData> })
interface WordSaveResponse extends FileRevision {
  blocks: WordBlock[]
  outline: WordOutlineItem[]
  diffId?: string
}
```

The parser assigns `p-N`, `tbl-N`, and `pb-N` IDs in current body order. Refresh them after a structural change. Word saves use `blocks` when present and otherwise map `canvasData.main`. Keep `extension` fields on round-trip for Word formatting, soft breaks, lists, sections, and images. A merged cell is represented at its origin with its span. Supply `headerText` or `footerText` to update that text. Omit them to retain the corresponding OpenXML parts.

The writer retains existing package parts such as styles, media, and section setup and serializes the supported body model. The body model covers headings, paragraphs, tables, lists, images, hyperlinks, and page breaks.

### PowerPoint deck

```ts
type SlideAlign = 'left' | 'center' | 'right' | 'justify'
type ShapeType =
  | 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'line' | 'arrow' | 'rightArrow'
  | 'diamond' | 'chevron' | 'callout' | 'star'
interface SlideTextRun {
  text: string
  fontSize?: number              // points in rich runs
  fontFamily?: string
  color?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikeout?: boolean
}
interface SlideParagraph {
  text: string
  runs: SlideTextRun[]
  bullet: boolean
  level: number                  // zero-based indent level
  align: SlideAlign
  bulletChar?: string
  bulletType?: string            // DrawingML numbering pattern
  bulletStart?: number
}
interface SlideStyle {
  fill?: string                  // hex or "transparent"
  stroke?: string
  strokeWidth?: number
  color?: string
  fontSize?: number
  fontFamily?: string
  bold?: boolean
  italic?: boolean
  align?: SlideAlign
  borderRadius?: number
  borderColor?: string
  beginArrowType?: string
  endArrowType?: string
}
interface SlideTableCell { text: string, bold?: boolean, color?: string, fill?: string }
interface SlideElementBase {
  id: string
  x: number
  y: number
  w: number
  h: number
  rotate: number                 // degrees
  style: SlideStyle
}
type SlideElement = SlideElementBase & (
  | { type: 'text' | 'shape', shapeType: ShapeType, text: string, paragraphs: SlideParagraph[],
      geometry?: string, connector?: never }
  | { type: 'shape', shapeType: 'line', connector: true, geometry: string, flipH: boolean, flipV: boolean,
      text: '', paragraphs: [] }
  | { type: 'image', src: string }
  | { type: 'table', rows: SlideTableCell[][] }
)
interface Slide {
  id: string
  index: number
  background: string
  elements: SlideElement[]
  notes: string
}
interface SlideDeck {
  title: string
  layout: '16:9' | '4:3'
  stageWidth: number
  stageHeight: number
  slides: Slide[]
}
interface SlideOpenResponse extends FileRevision { deck: SlideDeck, preview: string }

type SlideParagraphInput = Partial<Omit<SlideParagraph, 'runs'>> & { runs?: SlideTextRun[] }
type SlideElementInput = Partial<SlideElementBase> & {
  type?: 'text' | 'shape' | 'connector' | 'image' | 'table'
  shapeType?: ShapeType
  geometry?: string
  connector?: boolean
  flipH?: boolean
  flipV?: boolean
  text?: string
  paragraphs?: SlideParagraphInput[]
  src?: string
  rows?: (SlideTableCell | string)[][]
}
type SlideDeckInput = Omit<SlideDeck, 'slides'> & {
  slides: (Omit<Slide, 'elements'> & { elements: SlideElementInput[] })[]
}
interface SlideSaveRequest extends SaveOptions { deck: SlideDeckInput }
```

The stage is 960×540 or 960×720 pixels. Slides are 1-based. IDs are assigned from the current deck and element order. Use `geometry` to carry a more specific DrawingML preset such as `hexagon`, `star8`, or `wedgeRoundRectCallout`. A read connector has `type: 'shape'` and `connector: true`. Keep rich `paragraphs` and their `runs` on save. When changing rich text, update the legacy `text` mirror or omit it so the writer uses the paragraph content. Images are returned as data URLs. The PowerPoint writer regenerates the OpenXML package from the modeled deck.

## Conversions

| Method | Route | Request | 200 response |
| --- | --- | --- | --- |
| POST | `convert/md-to-docx` | `MarkdownToWordRequest` | `MarkdownToWordResponse` |
| POST | `convert/docx-to-md` | `WordToMarkdownRequest` | `WordToMarkdownResponse` |
| POST | `convert/xlsx-to-md` | `SpreadsheetToMarkdownRequest` | `SpreadsheetToMarkdownResponse` |

```ts
type MarkdownToWordRequest = {
  outputPath: string
  title?: string
  headerText?: string
  footerText?: string
} & ({ markdownPath: string, markdownText?: string } | { markdownPath?: string, markdownText: string })
interface MarkdownToWordResponse extends Ok { outputPath: string, bytes: number, revision: Revision }
interface WordToMarkdownRequest { docxPath: string, outputPath?: string, includeHtml?: boolean }
interface ConvertedAsset { filePath: string, relativePath: string, bytes: number }
interface WordToMarkdownResponse extends Ok {
  docxPath: string
  outputPath?: string
  markdown: string
  assets: ConvertedAsset[]
  html?: string
  messages?: { type: 'warning' | 'error', message: string, error?: JsonObject }[]
}
type SpreadsheetToMarkdownRequest = FilePathRequest & SheetSelection
interface ConvertedSheet {
  name: string
  headers: string[]
  rows: CellValue[][]
  rowNumbers: number[]
}
interface SpreadsheetToMarkdownResponse extends Ok {
  filePath: string
  markdown: string
  rows: CellValue[][]
  sheets: ConvertedSheet[]
}
```

For HTTP Markdown to Word, `markdownText` takes precedence over the UTF-8 source on disk. Relative image paths resolve against the source or output directory. Word to Markdown optionally writes the output and extracts embedded media into a sibling `assets/` directory, using the source directory for an inline conversion. `includeHtml` adds Mammoth HTML and converter messages. Spreadsheet conversion returns GitHub-flavored Markdown tables. `rows` mirrors the first returned sheet, the first nonempty row becomes the header, and `rowNumbers` uses the source's 1-based row numbers.

## Diff Ledger and annotations

| Method | Route | Request | 200 response |
| --- | --- | --- | --- |
| GET | `diff/list` | Optional `?path=<absolute file>` | `Ok & { diffs: DiffEntry[] }` |
| GET | `diff/detail` | `?id=<diff id>` | `Ok & { detail: DiffDetail }` |
| POST | `diff/rollback` | `RestoreDiffRequest` | `RollbackResponse` |
| POST | `diff/redo` | `RestoreDiffRequest` | `RedoResponse` |
| GET | `annotations/list` | Optional `path` and optional `workspacePath` or `root` query parameters | `Ok & { annotations: Annotation[] }` |
| POST | `annotations/upsert` | `AnnotationUpsertRequest` | `Ok & { annotation: Annotation }` |
| POST | `annotations/delete` | `{ "id": "<annotation id>" }` | `AnnotationDeleteResponse` |

```ts
interface DiffRecordedEntry {
  id: string
  filePath: string
  fileKind: FileKind
  actor: string
  summary: string
  baseRevision: Revision
  resultRevision: Revision
  createdAt: number
  undoneAt: number | null
}
interface DiffEntry extends DiffRecordedEntry { fileName: string, meta: JsonValue }
interface DiffStats { additions: number, deletions: number, truncated?: true }
type DiffLine =
  | { type: 'context', text: string, oldLine: number, newLine: number }
  | { type: 'add', text: string, oldLine: null, newLine: number }
  | { type: 'del', text: string, oldLine: number, newLine: null }
interface DiffHunk {
  oldStart: number
  oldLines: number
  newStart: number
  newLines: number
  header: string                 // unified diff, e.g. "@@ -8,3 +8,4 @@"
  lines: DiffLine[]
}
interface DiffDetail extends DiffEntry {
  beforePreview: string
  afterPreview: string
  stats: DiffStats
  hunks: DiffHunk[]
}
interface RestoreDiffRequest { id: string, force?: boolean }
type RestoreMode = 'live-room' | 'disk-external' | 'disk-atomic'
interface RollbackResponse extends FileRevision { rolledBackId: string, mode: RestoreMode }
interface RedoResponse extends FileRevision { redoneId: string, mode: RestoreMode }

interface Annotation {
  id: string
  filePath: string
  fileKind: string
  kind: string
  anchor: JsonObject
  content: string
  color: string | null
  author: string
  resolved: boolean
  createdAt: number
  updatedAt: number
}
interface AnnotationUpsertRequest {
  id?: string
  filePath?: string
  fileKind?: string
  kind?: string
  anchor?: JsonObject
  content?: string
  color?: string | null
  author?: string
  resolved?: boolean
}
type AnnotationDeleteResponse = Ok & (
  | { deleted: true, annotation: Annotation }
  | { deleted: false, annotation: null }
)
```

`diff/list` returns up to 40 entries, newest first. The hub retains 60 entries per file. Hunk line numbers are 1-based, with an empty side using its insertion/deletion position. `text` excludes the line terminator. If the previews differ and either exceeds 400 KiB, `stats.truncated` is true and the hunk list is empty. The ledger stores the raw restoration snapshots separately from previews.

Rollback checks that the current authority still matches the entry's result. Redo requires a rolled-back entry and checks that the current authority still matches its before snapshot. The default guard returns `409 STUDIO_ROLLBACK_CONFLICT` on divergence. HTTP accepts `force: true` for a deliberate guarded-conflict override. An active Markdown room uses `live-room`. Closed Markdown uses `disk-external` and ordinary disk writes use `disk-atomic`. A successful redo clears `undoneAt`. Reopen or refresh the editor with the current revision.

Create an annotation with `filePath` and optional metadata. Omitting `id` generates a UUID. Updating by ID preserves omitted fields, including `createdAt` and the anchor. Supply `anchor` to replace that object and `color: null` to clear the color. Defaults are inferred file kind, `kind: "bookmark"`, `anchor: {}`, `content: ""`, `color: null`, `author: "user"`, and `resolved: false`. Listing can filter by both file and workspace. Creation and update times are Unix milliseconds. Deleting a missing ID is idempotent.

Use a stable coordinate for each file type when constructing `anchor`. Common fields are `line` or `lineStart`/`lineEnd` for text, `sheet` and `range` for spreadsheets, `blockId` for Word, `slideIndex` for PowerPoint, and `timeSeconds` for media. The ledger stores the JSON anchor supplied by the caller.

```json
{"filePath":"/project/demo.mp4","kind":"pin","anchor":{"timeSeconds":7.25},"content":"Review this transition","color":"#0EA5E9"}
```

## Media

| Method | Route | Request | 200 response |
| --- | --- | --- | --- |
| POST | `media/info` | `FilePathRequest` | `MediaInfoResponse` |
| GET, HEAD | `media/stream` | `?path=<absolute media file>`, optional `Range: bytes=<start>-<end>` | File stream or headers. `206` for partial content. |
| POST | `media/capture-frame` | `CaptureFrameRequest` | `CapturedFrame` |
| POST | `media/clip` | `ClipMediaRequest` | `MediaClip` |
| POST | `media/waveform` | `WaveformRequest` | `Ok & Waveform` |
| POST | `media/thumbnails` | `ThumbnailsRequest` | `ThumbnailsResponse` |
| GET, HEAD | `media/thumb-file` | `?file=<cached JPEG filename>` | JPEG bytes or headers |
| GET | `media/subtitles` | `?path=<absolute .srt or .vtt file>` | `SubtitlesResponse` |
| POST | `media/subtitles` | `WriteSubtitlesRequest` | `SubtitlesResponse & { bytes: number }` |

```ts
interface MediaInfo {
  filePath: string
  fileName: string
  bytes: number
  duration: number               // seconds
  width: number
  height: number
  fps: number
  videoCodec: string | null
  audioCodec: string | null
  hasVideo: boolean
  hasAudio: boolean
}
interface MediaSidecar { name: string, filePath: string, vtt: string }
interface MediaInfoResponse extends Ok, MediaInfo {
  streamUrl: string
  subtitles: MediaSidecar[]
}
interface CaptureFrameRequest {
  videoPath: string
  timeSeconds?: number
  targetMarkdownPath?: string
  outputDir?: string
}
interface CapturedFrame extends Ok {
  outputPath: string
  relativePath: string
  bytes: number
  timeSeconds: number
  timestampLabel: string
  markdownSnippet: string
}
interface ClipMediaRequest {
  videoPath: string
  startSeconds?: number
  endSeconds?: number
  outputDir?: string
}
interface MediaClip extends Ok {
  outputPath: string
  bytes: number
  startSeconds: number
  endSeconds: number
  duration: number
  rangeLabel: string
}

type WaveformRequest = AlternatePathRequest & { buckets?: number }
interface Waveform {
  filePath: string
  buckets: number
  sampleRate: number
  hasAudio: boolean
  duration: number
  peaks: number[]
  rms: number[]
}
type ThumbnailsRequest = (AlternatePathRequest | { videoPath: string }) & { count?: number, width?: number }
interface MediaThumbnail {
  index: number
  timeSeconds: number
  filePath: string
  url: string
}
interface ThumbnailsResponse extends Ok { frames: MediaThumbnail[] }

type SubtitleFormat = 'srt' | 'vtt'
interface SubtitleCue {
  id: string
  index: number                  // 1-based
  startSeconds: number
  endSeconds: number
  startLabel: string
  endLabel: string
  text: string
  settings?: string
}
type SubtitleCueInput = {
  id?: string
  text?: string
  settings?: string
} & ({ startSeconds: number, startLabel?: string } | { startLabel: string, startSeconds?: number })
  & ({ endSeconds: number, endLabel?: string } | { endLabel: string, endSeconds?: number })
type WriteSubtitlesRequest = AlternatePathRequest & {
  format?: SubtitleFormat
  baseRevision?: Revision
  cues: SubtitleCueInput[]
}
interface SubtitlesResponse extends FileRevision { format: SubtitleFormat, cues: SubtitleCue[] }
```

Media metadata summarizes the first video and audio streams from ffprobe. Probe failures for an existing file fall back to zero duration and dimensions, 30 fps, null codecs, and stream-presence guesses. `media/info` discovers same-directory SRT/VTT sidecars by media basename prefix and renders them as VTT text. Use `media/subtitles` for structured cues and revision-guarded writes.

Use `streamUrl` directly for an audio/video element. The stream accepts a single byte range, including open-ended and suffix ranges. `206` includes `Content-Range`, `Content-Length`, `Accept-Ranges: bytes`, and the MIME type. Cues use seconds on the wire. `media/subtitles` takes its default output format from the path extension and preserves VTT cue settings.

Frame capture uses the Markdown directory's `assets/` if `targetMarkdownPath` is supplied, or the media directory's `assets/`. `outputDir` takes precedence. Clip defaults are 0–15 seconds and output under `.studio-clips/` next to the media. FFmpeg clips are H.264/AAC MP4 with a duration cap of 180 seconds. Returned labels and times describe the requested window after clamping.

Waveforms default to 240 buckets and accept 1–10,000. They use 2 kHz mono audio and `peaks` and `rms` values normalized to 0–1. Each array has `buckets` entries. A source without audio yields zero-filled arrays. Thumbnails default to 8 frames at width 240, with limits of 1–120 frames and 1–1920 pixels. Their indices begin at zero and audio-only sources yield an empty list. Render their capability-prefixed `url`. The thumbnail route serves only cache JPEG names of the form `thumb-<sha256>-<index>.jpg`.

```json
{"filePath":"/project/demo.en.srt","baseRevision":"<revision>","cues":[{"id":"1","startSeconds":0.25,"endSeconds":1.75,"text":"Opening scene"}]}
```

## MCP tools

Use standard stdio JSON-RPC `initialize`, `tools/list`, and `tools/call`. `studio_open` advertises the App resource and Antigravity `aux_pane` and `global` entrypoints and accepts `{}`. The three `studio_app_*` tools advertise `_meta.ui.visibility: ["app"]`. The rest are available to the model.

Tools retain their text content for legacy clients. Machine-readable results use `structuredContent` where listed. Serialized tool results stay below 1 MiB with room for the JSON-RPC envelope. Oversized preview text is clipped with a marker. An oversized structured field can be omitted and named in `structuredContent.truncatedFields`. Use an explicit read range, fewer search results, individual files, or an output path for large data. Fetch full editor models from the HTTP open routes.

Tool failures use `isError: true` on the MCP result and carry this structured payload.

```ts
interface StudioToolError extends ApiError { code: string, status: number }
```

| Tool | Arguments | Result |
| --- | --- | --- |
| `studio_open` | Optional `filePath`, `workspaceRoot`, `line`, `sheet`, `range`, `slideIndex`, `timeSeconds` | `StudioOpenResult` plus status text. Emits `open-file` for an existing target. |
| `studio_inspect_workspace` | Optional `workspaceRoot` | Text file/category summary and recent diffs. |
| `studio_search_workspace` | `query`, optional `workspaceRoot`, `categories`, `caseSensitive`, `regex`, `maxResults` | `WorkspaceSearchResponse`. Limit is 0–500, default 100. |
| `studio_read_markdown` | `filePath`, optional `fromLine` and `toLine` | Text with a numbered window and outline. `MarkdownReadToolResult` carries revision and structure summary. |
| `studio_edit_markdown` | `FilePathRequest` + `MarkdownMutationSpec` + `baseRevision?`, `createIfMissing?`, `summary?` | Status text, plus `MarkdownEditResponse` or `MarkdownCreateResult`. |
| `studio_read_code` | `filePath`, optional `fromLine` and `toLine` | Text with revision and numbered lines. |
| `studio_edit_code` | `filePath`, optional `baseRevision`, `createIfMissing`, `fromLine`, `toLine`, `oldString`, `newString`, `appendString`, `summary` | Status text containing revision and Diff ID. |
| `studio_read_xlsx` | `SpreadsheetOpenRequest` | Text with revision, selected sheets, and Markdown preview. |
| `studio_edit_xlsx` | `SpreadsheetToolEdit` | Status text with revision, Diff ID, and preview. |
| `studio_read_docx` | `filePath` | Text with revision, block count, outline, and document preview. |
| `studio_edit_docx` | `WordToolEdit` | Status text with revision, Diff ID, and block count. |
| `studio_read_pptx` | `filePath` | Text with revision, slide count, elements, and notes. |
| `studio_edit_pptx` | `SlideToolEdit` | Status text with revision, Diff ID, and preview. |
| `studio_video_clip` | `videoPath`, optional `mode: "frame" \| "clip"`, `startSeconds`, `endSeconds`, `targetMarkdownPath` | `CapturedFrame` or `MediaClip` with a local path. Omitted mode selects clip when `endSeconds` is supplied, frame otherwise. |
| `studio_convert_document` | `ConvertToolRequest` | One of the conversion results plus `direction`. Markdown outputs can include `outputPath`. |
| `studio_annotations` | `AnnotationsToolRequest` | The list, upsert, or delete response from the same ledger as HTTP. |
| `studio_media_inspect` | `MediaInspectRequest` | `MediaInspectResult` with stream metadata, structured sidecars, and optional waveform. |
| `studio_app_status` | Optional `workspaceRoot` | `StudioStatusResult` with bootstrap URLs, up to 20 diffs, and up to 15 recent files. |
| `studio_app_rollback` | `{ "diffId": "<diff id>" }` | `RollbackResponse` with the default conflict guard. |
| `studio_app_redo` | `{ "diffId": "<diff id>" }` | `RedoResponse` with the default conflict guard. |

```ts
interface StudioOpenResult {
  daemonOrigin: string
  baseUrl: string
  wsUrl: string
  workbenchUrl: string
  workspaceRoot: string
  filePath: string | null
  category: FileKind | null
  jump: OpenJump
}
interface StudioStatusResult extends Ok {
  daemonOrigin: string
  baseUrl: string
  wsUrl: string
  workspaceRoot: string
  diffs: DiffEntry[]
  recent: RecentFile[]
}
interface MarkdownReadToolResult {
  filePath: string
  authority: 'live' | 'disk'
  dirty: boolean
  revision: Revision
  structure: {
    frontmatter: MarkdownStructure['frontmatter']
    headings: (Heading & { span: string })[]  // e.g. "L4-L12"
    mathBlockCount: number
    mermaidBlockCount: number
  }
}
interface MarkdownCreateResult extends FileRevision {
  created: true
  authority: 'disk'
  baseRevision: Revision
  diffId: string
}

interface EditToolBase extends FilePathRequest {
  baseRevision?: Revision
  createIfMissing?: boolean
  summary?: string
}
interface SpreadsheetCellEdit {
  sheet?: string
  address: string
  value?: JsonValue
  formula?: string
  result?: JsonValue
  style?: {
    bold?: boolean, italic?: boolean, color?: string, fill?: string, numFmt?: string
    fontName?: string, fontSize?: number, align?: string, valign?: string, wrapText?: boolean
  }
}
interface SpreadsheetToolEdit extends EditToolBase {
  sheetName?: string
  addSheets?: string[]
  deleteSheets?: string[]
  renameSheets?: { from: string, to: string }[]
  cells?: SpreadsheetCellEdit[]
  table?: { sheet?: string, startCell?: string, headers?: string[], rows: JsonValue[][] }
  merges?: string[]
  columnWidths?: Record<string, number>
  rowHeights?: Record<number, number>
  clearRanges?: string[]
  freezePane?: { sheet?: string, row?: number, column?: number }
  autoFilter?: string | null | { sheet?: string, range?: string | null }
}
interface WordFindReplace { find: string, replace?: string, matchCase?: boolean }
type WordOperation =
  | ({ action: 'findReplace' } & WordFindReplace)
  | ({
      action?: 'replace' | 'insertAfter' | 'insertBefore' | 'delete' | 'append' | 'replaceSection' | 'insertAfterHeading'
      targetId?: string
      targetHeading?: string
      blocks?: WordBlockInput[]
    } & Partial<WordBlockInput>)
interface WordToolEdit extends EditToolBase {
  headerText?: string
  footerText?: string
  targetHeading?: string
  findReplace?: WordFindReplace | WordFindReplace[]
  operations?: WordOperation[]
  replaceAllBlocks?: WordBlockInput[]
}
interface SlideSpec {
  template?: 'cover' | 'content'
  title?: string
  subtitle?: string
  background?: string
  bullets?: string[]
  table?: (string | SlideTableCell)[][]
  notes?: string
  elements?: SlideElementInput[]
}
interface SlideToolEdit extends EditToolBase {
  layout?: SlideDeck['layout']
  replaceAllSlides?: SlideSpec[]
  addSlides?: (SlideSpec & { insertAt?: number })[]
  updateSlides?: (SlideSpec & { slideIndex: number, patchElements?: SlideElementInput[] })[]
  duplicateSlideIndices?: number[]
  deleteSlideIndices?: number[]
  reorderSlides?: number[]
}

type ConvertToolRequest =
  | ({ direction: 'md-to-docx', filePath?: string } & Partial<MarkdownToWordRequest> & { outputPath: string })
  | ({ direction: 'docx-to-md', filePath?: string } & Partial<WordToMarkdownRequest>)
  | ({ direction: 'xlsx-to-md', outputPath?: string } & SpreadsheetToMarkdownRequest)
type AnnotationsToolRequest =
  | { action: 'list', filePath?: string, workspaceRoot?: string }
  | ({ action: 'upsert' } & AnnotationUpsertRequest)
  | { action: 'delete', id: string }
interface MediaInspectRequest extends FilePathRequest {
  includeWaveform?: boolean
  buckets?: number
  maxCues?: number
}
interface MediaInspectResult extends Ok, MediaInfo {
  subtitles: { name: string, filePath: string, format: SubtitleFormat, totalCues: number, cues: SubtitleCue[] }[]
  waveform?: Waveform
}
```

- Markdown and code tools default to lines 1–250. Pass both bounds for a later window. Markdown appends to the active room when available. Use a batch to commit several non-overlapping changes with one Diff ID.
- XLSX rename rewrites sheet references. Freeze counts start at zero, and passing zero for both clears the freeze. `autoFilter: null` clears the filter on the target sheet. `clearRanges` removes values and formulas before applying table/cell writes while preserving styles. `rowHeights` uses 1-based row keys and points.
- Word `replaceSection` preserves the heading and replaces its body up to the next heading of equal or higher rank. `insertAfterHeading` inserts directly under the heading. Provide `targetHeading` in the operation or as the top-level default. `findReplace` actions work in request order across runs and cells. The top-level `findReplace` runs after `operations` or a full body replacement with `replaceAllBlocks`.
- Slide duplication uses the source positions before inserts or deletes and copies the updated elements and notes. A copy follows its source when the source still exists. Reordering applies to the final 1-based positions. `patchElements` targets an element ID or adds an element if the ID is absent. Use `geometry` to specify a preset, or replace `shapeType` to select the corresponding default.
- The MCP converter reads active Markdown room text when a source path is supplied, with `markdownText` taking precedence. `filePath` is the common source argument. `markdownPath` and `docxPath` are aliases for their directions. Word and spreadsheet conversions can write Markdown to `outputPath` or return it inline.
- MCP annotation listing defaults to the active workspace when no file or workspace filter is supplied. An annotation can be updated by ID and remains available after restart.
- Media inspection returns up to `maxCues` cues per sidecar (default 100), with the full cue count in `totalCues`. Use `includeWaveform: true` for the cached waveform. `studio_video_clip` returns a file path for the multimodal reader.

## Antigravity UI and agent bridge

The outer shell in `web/mcp-shell.ts` uses `@modelcontextprotocol/ext-apps` `App`. Register `ontoolinput`, `ontoolresult`, and `onhostcontextchanged` before `app.connect()`. Mount immediately from `window.__STUDIO_BOOTSTRAP__`. The `studio_open` result carries the target and jump coordinates, while subsequent opens also reach an already-connected workbench through WebSocket.

The workbench and shell use a separate `{ __agyStudio: true, dir: 'up' | 'down', type, ... }` envelope. The shell gives the iframe a `nonce` query parameter. Bind both directions to the intended frame and origin and require the matching nonce on workbench messages. After `workbench-ready`, relay host theme and capabilities to the workbench, including `message`, `updateModelContext`, `openLinks`, and `serverTools`. The current shell sends `open-target`, `tool-input`, `theme`, and `capabilities` downward.

| Workbench message | Shell action |
| --- | --- |
| `update-context` with `text` | `app.updateModelContext({ content: [{ type: 'text', text }] })` adds quoted context to the host. |
| `send-message` with `text` and optional `newConversation` | `app.sendMessage({ role: 'user', content: [{ type: 'text', text }] })`. New conversation uses `_meta['com.google.antigravity/message'] = { target: 'new' }`. |
| `open-link` with `url` | `app.openLink({ url })` forwards external navigation. |

For an AI edit, send the canonical file path, current `baseRevision`, selected text, and its line range, sheet/cells, block ID, or slide index. The model calls the appropriate `studio_edit_*` tool, the hub records a Diff, and notifications update the workbench. Keep previews and unsaved editor state in the workbench. The Diff drawer can call the guarded HTTP routes directly. If the shell uses the app-only tools, call `App.callServerTool` when the host advertises `serverTools` and relay the result to the workbench.

## Verification

Run `npm run test:backend` to run the Wave 1 core, Wave 2 Office/media, and Wave 3 stdio suites. The tests use temporary data and workspace directories, Node with `node:sqlite`, and local FFmpeg/ffprobe. Set `FFMPEG_PATH` and `FFPROBE_PATH` if necessary. The MCP resource test loads the checked-in shell HTML. The backend suite starts without a browser or frontend build.
