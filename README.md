# SheetPic v1.0

**Batch Image Extract & Embed Tool for Spreadsheets**
**表格图片批量提取 & 嵌入工具**

[![GitHub](https://img.shields.io/badge/GitHub-SheetPic-181717?logo=github)](https://github.com/youngoris/SheetPic)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/Built%20with-Python%203.10%2B-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows-lightgrey.svg)]()
[![Build by Andre](https://img.shields.io/badge/Build%20by-Andre-blue.svg)](https://github.com/youngoris)

---

## Features

Two modes in one app, switch via tabs (or run headlessly via CLI):

### Extract (提取图片)

Download or export images from spreadsheets into a local folder.

- **Single-pass `.xlsx` parsing**: Reads cell values, embedded images, and cell hyperlinks (`cell.hyperlink.target`) in one pass
- **Smart header detection**: Auto-locates the header row even if data starts at row 5
- **Multi-column merge**: When multiple columns contain images, auto-selects the richest column
- **Signed URL protection & fallback**: Preserves signed CDN URLs (`OSS`, `S3`, `GCS`, `COS`, `token`) and retries the original URL when thumbnail-stripped URLs fail
- **Background & shape options**: Keep original or render onto a white background / square canvas
- **Fast same-name skip**: Pre-scans output folder once to skip existing non-empty files in O(1)
- **Retry failed downloads & CSV export**: Retry only failed downloads or export failed items to CSV
- **Clipboard & drag-and-drop**: Drop spreadsheet files directly or paste table data from clipboard

### Embed (嵌入图片)

Download images from URLs and embed them directly into Excel cells.

- **URL & hyperlink column detection**: Auto-detects columns containing image URLs or HTTP hyperlinks
- **SQLite-backed URL library**: Import SKU/barcode tables with image URLs and optional product fields (automatically migrated from legacy JSON config)
- **Thumbnail parameter stripping & URL fallback**: Removes CDN resize params (`!200x200`, `?width=300`, `?x-oss-process=...`) while preserving signed URLs and retrying the table's original URL if needed
- **Disk-backed URL deduplication cache**: Avoids duplicate downloads and keeps memory flat on large sheets
- **Background handling**: Choose white-background JPG or preserve source alpha as transparent PNG. JPG sources cannot be made transparent.
- **Aspect ratio preservation & configurable sizing**: Set max dimension (default 500px or original resolution) and Excel row height (default 40pt); column width scales monotonically to fit the widest embedded image
- **Multi-sheet write-original**: Preserves formatting on the actually selected worksheet
- **Retry failed embeds**: Re-download failed rows and patch the generated `.xlsx` in place

### Shared

- **1-click in-app auto-update**: Downloads platform installers inside the app (with domestic proxy fallback and `SHA256SUMS.txt` verification) and replaces/restarts automatically
- **Live bilingual UI**: Auto-detects system language (Chinese / English) and switches in place without restarting
- **Stop button**: Cooperative cancellation that halts workers quickly
- **Transparent logs & failure export**: Read-only log viewer with clear status, Clear Log, and UTF-8 CSV failure export
- **Embed diagnostics**: Failed images report their Excel row, SKU/ID, and download or embed error; all-failed runs show a failure status
- **Pooled HTTP downloads**: `requests.Session` connection pooling, streaming size guard (50MB), magic-byte image validation, and transient status retry with backoff

---

## Screenshots

<img width="499" height="607" alt="image" src="https://github.com/user-attachments/assets/5f64aa56-1e2b-4b26-a95e-d1370af364f6" />

---

## Download

Go to [Releases](../../releases) and download:

| Platform | File | Notes |
|---|---|---|
| macOS (Apple Silicon) | `SheetPic-macOS-ARM64.dmg` | Open DMG, drag SheetPic to Applications |
| Windows x64 | `SheetPic-Windows-x64.exe` | Double-click to run |

---

## Usage

### GUI

```bash
python sheetpic.py
```

#### Extract mode (提取)

1. Drag-and-drop or select an Excel/CSV/HTML file, or click **Clipboard** to paste data
2. Choose the **Image Source** column (auto-detected) and **Filename** column (e.g., SKU/Code)
3. Optionally choose **White** background / **Square** shape
4. Click **Start** — images are saved to a folder

#### Embed mode (嵌入)

1. Select an Excel/CSV/HTML file containing image URLs, or import a reusable URL library first
2. Choose the **URL column** or **URL Library**, plus the **SKU/ID column** and optional **URL Library Fields**
3. Set **max dimension**, **row height (pt)**, and choose **White JPG** or **Preserve PNG alpha**
4. Click **Start** — a new Excel file is created with images embedded in cells

### Headless CLI

```bash
# Extract images
python sheetpic.py --extract products.xlsx -o ./output --extract-bg white --extract-shape square

# Embed images
python sheetpic.py --embed products.xlsx -o ./output --max-dim 500 --row-height 48 --embed-bg transparent
```

---

## Development

```bash
git clone https://github.com/youngoris/SheetPic.git
cd SheetPic

pip install -r requirements.txt pytest

# Run tests
pytest -v

# Launch GUI
python sheetpic.py
```

### Build locally

`build.py` is the single packaging source of truth shared by macOS, Windows, and GitHub Actions:

```bash
# macOS (produces dist/SheetPic.dmg)
python3 build.py

# Windows (produces dist/SheetPic.exe)
python build.py
```

### CI/CD

- **CI (`.github/workflows/ci.yml`)**: Runs `pytest` on all feature branches and pull requests (Python 3.12 & 3.13).
- **Release (`.github/workflows/release.yml`)**: Runs on pushes to `main` (or manual dispatch), verifies `pytest` passes, auto-bumps patch version, builds macOS ARM64 DMG and Windows x64 EXE via `build.py --ci`, and publishes a GitHub Release.

---

## Architecture

```text
sheetpic.py                  # Thin GUI/CLI entrypoint & backward-compatible facade
sheetpic_core/
├── version.py               # APP_VERSION & prerelease-safe SemVer comparison
├── lazy.py                  # Lazy module proxies for fast startup
├── i18n.py                  # Bilingual translations & OS language detection
├── storage.py               # Atomic JSON settings + SQLite URL library store
├── table_loader.py          # Single-pass XLSX loader, hyperlink extraction, header scoring
├── image_ops.py             # Pillow transforms & magic-byte image detection
├── downloader.py            # Pooled Session downloader, URL cleaning/fallback, disk cache
├── export.py                # UTF-8-SIG failure report CSV exporter
├── cli.py                   # Headless CLI runner
├── engines/
│   ├── extract.py           # Pure headless Extract engine
│   └── embed.py             # Pure headless Embed engine (with in-place retry)
└── ui/
    ├── theme.py             # Cross-platform fonts & ttk styling
    ├── extract_tab.py       # Extract tab widgets
    ├── embed_tab.py         # Embed tab widgets
    └── app.py               # Main Tkinter controller & UI queue
```

---

## Author

**Andre** - [GitHub](https://github.com/youngoris)

## License

MIT
