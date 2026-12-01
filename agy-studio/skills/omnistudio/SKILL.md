---
name: omnistudio
description: Open, search, review, convert, and co-edit Markdown/LaTeX/Mermaid, code, spreadsheets, Word, PowerPoint, and audio/video in MarkPilot Studio. Use the Studio MCP tools for structured edits, bookmarks, review comments, and timestamp pins.
---

# MarkPilot Studio co-editing

## Open and find the target

- Call `studio_open` with the absolute `filePath` to open or focus a file in Antigravity. The side-pane and global launchers also accept `{}`. Use `workspaceRoot` to select the workspace.
- Send `line` for Markdown/code, `sheet` and `range` for spreadsheets, `slideIndex` for PowerPoint, or `timeSeconds` for media. Lines and slides are 1-based.
- Use `studio_inspect_workspace` for a file/category overview and recent edits. Use `studio_search_workspace` to find text across saved Markdown, code, XLSX, DOCX, PPTX, and SRT/VTT. It accepts `query` and optional `workspaceRoot`, `categories`, `caseSensitive`, `regex`, and `maxResults`. The returned `hits` include snippets and jump coordinates. Map an Excel hit's `jump.address` to `studio_open.range`. A Word hit's `blockId` identifies the target in `studio_read_docx`. A subtitle hit can also carry its cue's start time.

## Review and edit Markdown or code

- Read with `studio_read_markdown` or `studio_read_code` before editing. For a selection request labeled `[MarkPilot Studio · 修改此处]`, use its path, revision, and target. Supply the current revision as `baseRevision` and read again if the edit returns a `409` conflict.
- `studio_read_markdown` returns numbered lines, frontmatter, heading spans in `Lstart-Lend` form, and math and Mermaid block counts. Open Markdown uses the active LiveDocuments room, including unsaved user changes.
- `studio_edit_markdown` accepts an inclusive `fromLine`/`toLine` range, `oldString` plus `newString`, `appendString`, or a heading title, slug, or ATX heading. With `heading`, `sectionMode: "replace"` replaces the body by default. Start `newString` with `#` to replace the heading too. `prepend` inserts after the heading line, `append` adds to the section body, and `insertAfter` places content after the whole section.
- Use `replaceAll: true` to replace every match of `oldString`. Use `edits` to atomically apply several non-overlapping mutations against original coordinates. Each changed document gets one Diff ID for review and rollback. In an open room, MarkPilot receives the grouped change through its normal live exchange. Keep LaTeX formulas and Mermaid source in their original syntax.
- Use `studio_edit_code` for a targeted line range, exact snippet, or append at EOF. Keep the workspace file path and revision from the matching read.

```json
{
  "filePath": "/project/spec.md",
  "baseRevision": "<revision>",
  "edits": [
    { "heading": "Design", "sectionMode": "prepend", "newString": "Decision pending." },
    { "oldString": "TBD", "newString": "Open", "replaceAll": true }
  ]
}
```

## Edit Office documents

- **Excel and CSV/TSV**. Use `studio_read_xlsx` with optional `sheet`, `range`, and `maxRows` to read the cells and formulas relevant to the selection. Use `studio_edit_xlsx` with `cells`, `table`, `sheetName`, `addSheets`, `deleteSheets`, `renameSheets`, `merges`, `columnWidths`, or `rowHeights`. `freezePane: { row: 1, column: 1 }` freezes the first row and column. `autoFilter: "A1:F20"` sets the filter range and `null` clears it. `clearRanges` clears values and formulas while retaining formatting. Prefer real formulas such as `=SUM(B2:B12)`. XLSX edits preserve workbook parts and update affected references.
- **Word**. Use `studio_read_docx` for paragraph/table blocks and heading IDs. Use `studio_edit_docx` operations `replace`, `insertBefore`, `insertAfter`, `delete`, and `append` for blocks. Use `replaceSection` or `insertAfterHeading` with `targetHeading` for heading-based edits. Put `findReplace` in `operations` as an action or supply `findReplace: { find, replace, matchCase? }` as a top-level edit. Search and replacement cover paragraph runs and table cells. Pass `headerText` or `footerText` to update those parts. Omit those fields to retain the original parts.
- **PowerPoint**. Use `studio_read_pptx` to locate slides, element IDs, and speaker notes. In `studio_edit_pptx` use `updateSlides` with `patchElements` or `elements`, and `addSlides`, `duplicateSlideIndices`, `deleteSlideIndices`, or `reorderSlides`. Slide specs support rich `paragraphs` with styled `runs`, tables, images, connector lines and arrows, and shape presets such as diamond, chevron, star, callout, and custom DrawingML `geometry`. Duplicates retain the source's elements and notes. Saves serialize the supported deck model.
- For a new file, pass `createIfMissing: true`. For an existing file, use its current `baseRevision` and keep the edit as narrow as the user's request.

## Convert documents

Call `studio_convert_document` with `direction` and `filePath`. Use `md-to-docx` with a destination `outputPath`. It can use the active Markdown draft or inline `markdownText`. Use `docx-to-md` to get Markdown and extracted image assets, with optional `outputPath` and `includeHtml`. Use `xlsx-to-md` with optional `sheet` and A1 `range` to get Markdown tables or write them to `outputPath`.

## Persist annotations

Use `studio_annotations` with `action: "list"` and a `filePath` or `workspaceRoot`, `action: "upsert"` to create or update, and `action: "delete"` with an `id`. The SQLite ledger persists annotations across sessions. Common anchors include `{ line: 18 }` for a bookmark, `{ blockId: "p-3" }` for a Word review comment, and `{ timeSeconds: 12.4 }` for a media pin. Provide the saved `id` to update a review comment or mark it `resolved`.

## Inspect media and hand off frames or clips

Use `studio_media_inspect` with `filePath` to get duration, codecs, frame rate, dimensions, and SRT/VTT sidecar cues. Set `includeWaveform: true` for peak and RMS buckets. `maxCues` limits the cues returned per sidecar.

Use `studio_video_clip` with `videoPath`, `mode: "frame"`, and `startSeconds` to capture a PNG. Pass `targetMarkdownPath` to place it in the note's `assets/` directory and get a Markdown snippet. Use `mode: "clip"` with both timestamps for a playable MP4 excerpt. Inspect the returned local file with `read_file` when visual or audio analysis is needed.

## Diff controls

The workbench's app-only `studio_app_status`, `studio_app_rollback`, and `studio_app_redo` tools load recent history, restore an edit's before snapshot, and reapply a rolled-back edit. Treat conflicts as a signal to inspect the latest file or live room before making further changes.
