# Pixso IO

Open-source plugin for **Pixso** that provides bidirectional conversion between Pixso frames and **PowerPoint (`.pptx`)** / **PDF (`.pdf`)** — 100% client-side, with no external servers or file uploads.

## Features (`v0.2.0`)

### Export (Pixso → `.pptx`)
- **Three export modes**:
  - **Hybrid (Recommended)** — keeps text, rectangles, ellipses, lines, and bitmap images natively editable in PowerPoint while rasterizing complex vector illustrations, masks, boolean groups, and gradients at `2x`/`3x` PNG for high visual fidelity.
  - **Editable** — converts all shapes, multi-segment rich text (`getStyledTextSegments`), fills, strokes, shadows, and vector SVG paths (`customGeometry`) into native PowerPoint elements.
  - **Visual** — renders each frame as a pixel-perfect `2x`/`3x` PNG slide.
- **Smart frame selection**: automatically picks up selected frames on the canvas or lists all top-level frames, sections, components, and instances on the current page.
- **Flexible slide layout**: preserves original frame dimensions or scales proportionally into `16:9` Widescreen or `4:3` Standard decks.
- **Slide ordering**: Reading order (row → column), Canvas tree order, or Alphabetical (`A → Z`).

### Import (`.pptx` / `.pdf` → Pixso)
- **Editable PowerPoint (`.pptx`) import**: parses OOXML slides, master/layout backgrounds, themes, gradients, shadows, glows, native text boxes, shapes, connectors, groups, tables, images, and EMF/WMF metafiles (converted to SVG).
- **Encrypted file support**: decrypts password-protected `.pptx` (Standard & Agile Office encryption via `cfb` + WebCrypto) and password-protected `.pdf` files locally.
- **PDF (`.pdf`) import**:
  - **Raster + Editable Text** — `2x` crisp page render + positioned editable text layers.
  - **Vector Curves** — extracts pure vector SVG paths + standalone raster XObjects with optional raster background layer.
- **Progressive canvas layout**: streams slides one by one into Pixso frames (`Horizontal`, `Vertical`, or `3-Column Grid` with custom gap and scale), automatically placing imported slides clear of existing canvas content.

## Installation

### From Release ZIP

1. Download `pixso-io-v0.2.0.zip` from Releases (or build locally with `npm run pack`).
2. Extract the archive containing `manifest.json`, `code.js`, and `ui.html`.
3. In Pixso, open **Plugins → Development → Import plugin from manifest…** and select `manifest.json`.

### Build From Source

```bash
npm install
npm run typecheck
npm run pack
```

Build outputs are placed in `dist/`:

- `dist/manifest.json` — Pixso plugin manifest
- `dist/code.js` — QuickJS sandbox bundle (IIFE)
- `dist/ui.html` — self-contained single-file UI bundle (CSS + JS + `PptxGenJS` + `pdfjs-dist` + OOXML/EMF parsers)
- `dist/pixso-io-v0.2.0.zip` — ready-to-distribute plugin package

## Roadmap

- **`v0.1.0`** — Export Pixso frames to editable `.pptx` (Hybrid / Editable / Visual modes).
- **`v0.2.0`** — Import `.pptx` and `.pdf` presentations into Pixso as editable frames, native text, shapes, SVG vectors, and images.
- **`v0.3.0`** — Multi-page batch export, speaker notes, custom font mapping table, and public release.

## Architecture

See [doc/architecture.md](doc/architecture.md) for the QuickJS sandbox ↔ UI iframe message protocol and coordinate conversion details.

## License

MIT © Roman Kuligin
