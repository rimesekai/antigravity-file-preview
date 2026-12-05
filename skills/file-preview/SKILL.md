---
name: file-preview
description: Preview local Office (.pptx, .docx, .xlsx/.xls/.csv/.tsv), PDF (.pdf), HTML (.html/.htm), video (.mp4/.webm), audio (.mp3/.wav/.m4a/.ogg/.flac), and image (.jpg/.jpeg/.png/.webp/.gif/.svg/.bmp/.ico/.avif) files in the Antigravity desktop sidebar. Trigger when the user asks to preview/view/open these files or when task outputs include them.
---

# File Preview

## Usage Guidelines

1. Include `[File Preview](sidecar://file-preview/viewer/?auto_open=false)` in your reply whenever a supported file is created, edited, or inspected. Always keep `auto_open=false` so the sidebar does not pop open automatically.
2. To open a specific file, tell the user to click the link and pick the file from the sidebar list (or paste its path / drag & drop it), or click the file directly in the workspace.
3. Supported extensions: `.pptx`, `.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, `.pdf`, `.html`, `.htm`, `.mp4`, `.webm`, `.mp3`, `.wav`, `.m4a`, `.ogg`, `.flac`, `.jpg`, `.jpeg`, `.png`, `.webp`, `.gif`, `.svg`, `.bmp`, `.ico`, `.avif` (large >20MB PDF/video/audio stream via local HTTP Range).
4. Legacy binary `.doc` and `.ppt` files are unsupported; advise the user to re-save them as `.docx` or `.pptx` in Word / PowerPoint / WPS.
