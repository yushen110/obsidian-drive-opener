# Drive Opener

English | [简体中文](README.zh-CN.md)

A file explorer right inside your Obsidian sidebar.

Browse all your drives and folders, open and preview files, compress archives, batch rename, and manage WPS Office tasks — without ever leaving Obsidian.

![Drive Opener — This PC view](screenshots/this-pc.png)

![Drive Opener — File list and context menu](screenshots/file-list-context-menu.png)

## Features

**📂 File Browsing**
- macOS-style toolbar with breadcrumb path, sidebar and status bar
- List view (name / date / size / type, sortable) and icon grid view
- Graphical drive selector with free-space meters; supports manual path input and UNC paths
- Recursive search, preview panel, and quick look
- Multi-select with Ctrl+click, Shift range or rubber-band drag
- Inline rename (F2), full keyboard navigation
- Pinned folders, drag & drop files between folders or out to external windows
- Progress card when copying/moving large folders (percentage, bytes done, time left) with a clear success/failure result

**🗜️ Compression & Extraction**
- Compress files/folders to ZIP or 7z
- Extract ZIP / 7z / RAR / TAR / GZ / BZ2 / XZ and more
- Uses 7-Zip when available (better compatibility & compression), falls back to Windows tar / PowerShell

**🖨️ WPS Office Integration** (requires WPS Office; some features require WPS Pro)
- One-click Word / Excel / PPT to PDF conversion
- Merge multiple PDFs into one
- Batch print Office & PDF files
- Format conversion per app capability: DOCX ⇄ PDF / TXT, XLSX ⇄ PDF / CSV, PPTX ⇄ PDF

**✏️ Batch Rename**
- Find & replace (supports regular expressions)
- Presets: numbered prefix, remove spaces, lowercase, date prefix
- Preview changes before executing

**📋 Multi-Clipboard**
- Store multiple copy/cut operations, paste selectively
- Writes real `CF_HDROP` files to the system clipboard — paste into Explorer, WeChat, Word, etc.
- Paste files copied in Explorer (copy or cut semantics preserved)

**📎 More**
- Create new folder / text file / Word / Excel
- Insert file link or folder index into your current note
- Move to Recycle Bin (with a warning for drives without a reliable Recycle Bin)
- Batch rename with regex and presets

### Prerequisites (optional)

- **7-Zip** — enables 7z compression and broader extraction support (RAR, XZ, etc.)
- **WPS Office** — enables document conversion, PDF merge/split, batch printing

## Installation

### Manual install

1. Download `main.js` and `manifest.json` from the [latest release](https://github.com/yushen110/obsidian-drive-opener/releases).
2. Create the folder `.obsidian/plugins/drive-opener/` in your vault and put both files inside.
3. Reload Obsidian and enable **Drive Opener** in Settings → Community plugins.

## Requirements

- Obsidian ≥ 0.15.0
- Windows only

## License

MIT
