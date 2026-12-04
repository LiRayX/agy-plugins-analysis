---
name: pptx-preview
description: Open and preview local PowerPoint (.pptx) files inside Antigravity 2.0's built-in PPTX Preview file viewer. Use whenever the user asks to preview, view, or inspect a .pptx file, or right after generating/updating a .pptx presentation.
---

# PPTX Preview

This plugin registers an MCP App with:
- A **default custom `.pptx` file viewer** (`type: "file"`, `extensions: [".pptx"]`): clicking any `.pptx` link or file in Antigravity 2.0 opens it directly in a single `<filename>.pptx` tab.
- A **full-page sidebar browser** (`preview_pptx` tool with `global` entrypoint): accessible from **Plugins → PPTX Preview** in the left sidebar.

## Workflow

1. When you create or update a `.pptx` file, always include a clickable `[filename.pptx](file:///abs/path/to/filename.pptx)` link in your reply. Clicking it opens the presentation directly in the single PPTX Preview file tab.
2. Only call `preview_pptx` if you need to inspect its slide outline in text, or if the file is larger than 10 MiB and cannot be opened via the `file` viewer.
