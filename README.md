# Pixso IO

> Export Pixso frames to editable PowerPoint (`.pptx`). Import PowerPoint & PDF into Pixso. 100% client-side.

<p align="center">
  <img src="assets/cover-16x9.png" alt="Pixso IO Cover" width="760" />
</p>

![License](https://img.shields.io/badge/license-MIT-blue)
![Version](https://img.shields.io/badge/version-0.4.0-green)
![Pixso](https://img.shields.io/badge/Pixso-plugin-2563EB)
![Privacy](https://img.shields.io/badge/processing-100%25%20local-0F172A)

Open-source plugin for **Pixso** that provides bidirectional conversion between Pixso frames and **PowerPoint (`.pptx`)** / **PDF (`.pdf`)** — 100% client-side, with no external servers or file uploads.

## Screenshots

| Export (Dark Theme) | Import (Dark Theme) | Export (Light Theme) |
|:---:|:---:|:---:|
| ![Export Dark](assets/screenshots/01-export-dark.png) | ![Import Dark](assets/screenshots/02-import-dark.png) | ![Export Light](assets/screenshots/03-export-light.png) |

## Features (`v0.4.0`)

### Export (Pixso → `.pptx`)
- **Multi-page export**: switch between **Current Page** and **All Pages** with page grouping headers in the frame selector.
- **Pre-flight Check & Font Policy**: automatically detects non-system fonts, masks, blurs, `#notes`, and `#ignore` layers before export, with one-click **Keep Editable**, **Outline Headings (≥24px)**, **Outline All Custom**, or **Substitute System Font** (`Arial` / `Calibri` / `Helvetica`).
- **Designer Layer Conventions**: text layers named `#notes` (or frame `description`) export into PowerPoint **Speaker Notes**; layers prefixed with `#ignore` are skipped automatically.
- **Three export modes**:
  - **Hybrid (Recommended)** — keeps text (including mixed rich-text runs), shapes, rotations, and bitmap images editable while rasterizing complex vectors, cropped photos, masks, and gradients cleanly.
  - **Editable** — converts shapes, multi-segment rich text, fills, strokes, shadows, and vector SVG paths (`customGeometry`) into native PowerPoint elements.
  - **Visual** — renders each frame as a pixel-perfect `2x`/`3x` PNG slide.
- **Flexible slide layout**: preserves original frame dimensions or scales proportionally into `16:9` Widescreen or `4:3` Standard decks.
- **Slide ordering**: Reading order (row → column), Canvas tree order, or Alphabetical (`A → Z`).

### Import (`.pptx` / `.pdf` → Pixso)
- **Editable PowerPoint (`.pptx`) import**: parses OOXML slides, master/layout backgrounds, themes, gradients, shadows, glows, native text boxes with mixed rich-text runs (`setRange*`), shapes, connectors, groups, tables, images, and EMF/WMF metafiles (converted to SVG).
- **Pre-import Font Check**: probes parsed `.pptx` fonts against Pixso before import and flags missing fonts in advance.
- **Encrypted file support**: decrypts password-protected `.pptx` (Standard & Agile Office encryption via `cfb` + WebCrypto) and password-protected `.pdf` files locally, with password visibility toggle.
- **PDF (`.pdf`) import**:
  - **Raster (`2x`)** — crisp `2x` page render with optional **Overlay editable text layers** toggle.
  - **Vector Curves** — extracts native editable Bezier SVG paths + standalone raster XObjects + grouped editable native text layers with exact PDF colors (plus optional raster background layer).
- **Flexible canvas layout**: arranges slides in **Horizontal Row**, **Grid (3 Cols)**, or **Vertical Column**, with custom gap, scale (`1x`/`1.5x`/`2x`), target frame size (`Original` / `1920×1080` / `1280×720`), cancel button, and post-import substituted font report.

### Native Pixso Experience
- **Native Inspector UI & Light / Dark theme sync**: inherits Pixso's injected `--color-*` tokens (`--color-bg-popover`, `--color-bg-input`, `--color-bg-brand-normal`) via `MutationObserver` and adapts immediately when the editor theme changes.
- **Store publishing assets**: includes `assets/icon-128.png` and `assets/cover-16x9.png`.

## Installation

### From Release ZIP

1. Download `pixso-io-v0.4.0.zip` from Releases (or build locally with `npm run pack`).
2. Extract the archive containing `manifest.json`, `code.js`, and `ui.html`.
3. In Pixso Desktop: **Plugins → Development → Import plugin from manifest…** and select `manifest.json`.
4. In Pixso Enterprise: upload `pixso-io-v0.4.0.zip` in **Plugin Center → Plugin Management → Publish**, approve, and enable **Install by default**.

### Build From Source

```bash
npm install
npm run typecheck
npm run pack
```

Build outputs in `dist/`:

- `dist/manifest.json` — Pixso plugin manifest
- `dist/code.js` — QuickJS sandbox bundle (IIFE)
- `dist/ui.html` — self-contained single-file UI bundle
- `dist/pixso-io-v0.4.0.zip` — ready-to-distribute plugin package

## Architecture

See [doc/architecture.md](doc/architecture.md) for the QuickJS sandbox ↔ UI iframe message protocol and coordinate conversion details.

## License

MIT © Roman Kuligin
