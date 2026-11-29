---
name: omnistudio
description: Co-edit Markdown/LaTeX/Mermaid documents, multi-language code, Excel spreadsheets (.xlsx/.csv), Word documents (.docx), PowerPoint presentations (.pptx), and streaming video/audio with the user inside MarkPilot Studio. Use whenever creating, reading, editing, or reviewing Office files, math-heavy Markdown notes, or video clips in the Studio side pane.
---

# MarkPilot Studio (`omnistudio`) Workflow Guide

MarkPilot Studio provides a live, bidirectional Human + AI workbench in Antigravity's side pane (`aux_pane`) and left navigation bar (`global`).

## 1. Opening & Navigating Files (`studio_open`)
- Always pass an absolute path in `filePath` (e.g., `e:/project/docs/spec.md` or `e:/project/report.xlsx`).
- Optional jump targets:
  - `line`: Jump to a 1-based line in Markdown or Code.
  - `sheet` & `range`: Focus a specific worksheet and A1 range (e.g., `sheet: "Summary"`, `range: "B2:F10"`).
  - `slideIndex`: Jump to a 1-based slide in `.pptx`.
  - `timeSeconds`: Seek video/audio to a timestamp in seconds.

## 2. Markdown, Math & Code Co-Editing
- Call `studio_read_markdown` first to get `revision`, `outline` (headings with line spans), and windowed `lines`.
- Call `studio_edit_markdown` with `baseRevision` and line-addressed (`fromLine`, `toLine`, `newString`) or heading-section edits.
  - If the user currently has the `.md` open in MarkPilot CM6, `studio_edit_markdown` appends directly into the live collaborative SQLite room so the user's cursor and undo stack are preserved!
  - Every AI edit records a `groupId` in the Studio Diff Ledger so the user can inspect side-by-side diffs or click **一键撤回** at any time.
- For `.py`, `.ts`, `.js`, `.json`, `.tex`, `.yaml`, etc., use `studio_edit_code` with `baseRevision`, `fromLine`, `toLine`, and `newString`.

## 3. Built-in Office Suite (`xlsx` / `docx` / `pptx`)
- **Excel (`studio_read_xlsx` / `studio_edit_xlsx`)**:
  - Read sheet names, dimensions, cell values, and formulas.
  - Write batch `cells` (`{ address: "C5", value: 120, formula: "=B5*1.2", style: { bold: true, fill: "#E0F2FE", numFmt: "$#,##0.00" } }`), add sheets, or set column widths. Creates the `.xlsx` file automatically if `createIfMissing: true`.
- **Word (`studio_read_docx` / `studio_edit_docx`)**:
  - Read document paragraphs (each with stable `id`, `style`, `headingLevel`, `text`) and tables.
  - Surgically `replace`, `insertAfter`, `insertBefore`, `delete`, or `append` paragraphs/tables while preserving existing `.docx` headers, footers, margins, and custom styles; or create a fresh styled `.docx` with `createIfMissing: true`.
- **PowerPoint (`studio_read_pptx` / `studio_edit_pptx`)**:
  - Read slide count, slide dimensions, per-slide elements (`id`, `type`, `x`, `y`, `w`, `h`, `text`, `rows`, `style`), and speaker `notes`.
  - Update existing slide elements/notes in place (OpenXML surgical write), add/duplicate/delete/reorder slides, or generate a complete multi-slide deck with `createIfMissing: true` and structured `slides` specs.

## 4. Video Frame Capture & Multimodal Clipping (`studio_video_clip`)
- Extract either a high-res PNG frame (`mode: "frame"`, `startSeconds`) or a compact H.264/AAC `.mp4` segment (`mode: "clip"`, `startSeconds`, `endSeconds`) via local `ffmpeg`, then inspect the returned file path directly with `read_file`.
