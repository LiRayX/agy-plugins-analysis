# PPTX Preview for Antigravity 2.0

An Antigravity 2.0 **MCP App** plugin that registers as the **default `.pptx` file viewer** and provides a side panel / full-page PowerPoint previewer.

## How It Works

- **Default `.pptx` File Viewer (`file` entrypoint)**: Clicking any `.pptx` file in a conversation (`file://` link, Overview → Documents, Files tree, or `Ctrl/Cmd+P`) automatically opens it in the PPTX Preview tab with the plugin icon.
- **Auto-Opening Side Panel (`aux_pane` entrypoint)**: Asking the agent to preview a `.pptx` (or generating one) invokes `preview_pptx`, which automatically opens or updates the side panel beside the conversation.
- **Full-Page View (`global` entrypoint)**: Accessible anytime from **Plugins → PPTX Preview** in the left sidebar.

## Features

- Native zero-dependency OOXML rendering (shapes, gradients, arrows/connectors, text styles, tables, embedded images, charts, speaker notes).
- Optional LibreOffice (`soffice` + `pdftoppm`) 150 DPI PNG render switch when installed.
- Thumbnails, Grid Overview (`G`), Speaker Notes (`N`), In-deck Search (`Ctrl+F`), Zoom (`+`/`-`/`0`), Fullscreen Presentation Mode (`F`), Drag-and-drop import, and Live Auto-Reload for path-opened files.
