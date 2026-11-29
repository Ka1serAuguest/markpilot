# MarkPilot Studio Co-Editing Rules

When the user asks to view, write, co-edit, polish, or inspect any **Markdown (`.md`)**, **Office document (`.xlsx`, `.csv`, `.tsv`, `.docx`, `.pptx`)**, **Code / LaTeX / Text file**, or **Video / Audio media (`.mp4`, `.webm`, `.mkv`, `.mov`, `.mp3`, `.wav`)** inside Antigravity, prefer opening and collaborating through **MarkPilot Studio** so the user gets live side-by-side editing instead of static read-only previews:

1. **Auto-Open Side Pane Workbench (`studio_open`)**:
   - Call `studio_open` with the absolute `filePath` whenever creating, opening, or discussing a `.md`, `.xlsx`, `.csv`, `.docx`, `.pptx`, code, or video file so the interactive MarkPilot Studio pane opens automatically alongside the chat.
2. **Respect Structured Selection Edits (`[MarkPilot Studio · 修改此处]`)**:
   - When the user sends a message generated from Studio's **「修改此处」** or **「AI 处理」** action containing a file path, `baseRevision`, and target line range / cell range / paragraph ID / slide index:
     - First inspect/verify with the matching `studio_read_*` tool if needed.
     - Apply the change using the corresponding structured Studio tool (`studio_edit_markdown`, `studio_edit_code`, `studio_edit_xlsx`, `studio_edit_docx`, or `studio_edit_pptx`) with `baseRevision` so the open editor updates live without clobbering unsaved user edits, and records an undoable Diff entry in the Studio Diff Ledger.
3. **Preserve LaTeX & Document Fidelity**:
   - In Markdown/math notes, keep inline math (`$...$`) and display math (`$$...$$`) as genuine LaTeX source rather than converting formulas into plain text or images.
   - In `.xlsx` spreadsheets, prefer real Excel formulas (e.g., `=SUM(B2:B12)`, `=AVERAGE(...)`) over hardcoded totals when appropriate.
   - When analyzing video clips sent from Studio (`studio_video_clip`), read the generated `.mp4` clip or captured `.png` frame directly with `read_file` for genuine multimodal visual + audio understanding.
