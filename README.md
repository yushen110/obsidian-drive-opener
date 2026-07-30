# Drive Opener

A file explorer right inside your Obsidian sidebar.

Browse all your drives and folders, open and preview files, compress archives, batch rename, and manage WPS Office tasks — without ever leaving Obsidian.

## Features

**📂 File Browsing**
- Graphical drive selector, also supports manual path input
- Search & filter files recursively
- Inline preview for images, PDFs, and text files
- Multi-select with Ctrl+click or rubber-band drag
- Drag & drop files between folders or out to external windows

**🗜️ Compression & Extraction**
- Compress files/folders to ZIP / 7z / RAR
- Extract ZIP / 7z / RAR / TAR / GZ / BZ2 and more
- Uses 7-Zip when available (better compatibility & compression), falls back to PowerShell / Windows tar

**🖨️ WPS Office Integration**
- One-click Word / Excel / PPT to PDF conversion
- Merge multiple PDFs into one
- Split PDF by pages
- Batch print Office & PDF files
- Format conversion: DOCX ⇄ PDF ⇄ TXT, XLSX ⇄ CSV

**✏️ Batch Rename**
- Find & replace (supports regular expressions)
- Presets: numbered prefix, remove spaces, lowercase, date prefix
- Preview changes before executing

**📋 Multi-Clipboard**
- Store multiple copy/cut operations, paste selectively
- Also writes to the system clipboard — paste into Windows Explorer directly

**📎 More**
- Create new folder / text file / Word / Excel
- Insert file link or folder index into your current note
- Move to Recycle Bin (with external drive safety warning)
- Rename with F2 shortcut

### Prerequisites (optional)

- **7-Zip** — enables 7z/RAR compression and broader format support
- **WPS Office** — enables document conversion, PDF merge/split, batch printing

## Installation

### From Obsidian Community Plugin Marketplace
Search for **"Drive Opener"** in Obsidian → Settings → Community plugins → Browse.

### Manual install
Download `main.js` and `manifest.json` from the [latest release](https://github.com/yushen110/obsidian-drive-opener/releases), place them in `.obsidian/plugins/drive-opener/`, and enable the plugin in Obsidian settings.

## Requirements

- Obsidian ≥ 0.15.0
- Windows only

## License

MIT
