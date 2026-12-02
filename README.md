# Pixso IO

Open-source plugin for **Pixso** that exports design frames directly into editable **PowerPoint (`.pptx`)** presentations — 100% client-side, with no external servers or uploads.

## Features (`v0.1.0`)

- **Three export modes**:
  - **Hybrid (Recommended)** — keeps text, rectangles, ellipses, lines, and bitmap images natively editable in PowerPoint while rasterizing complex vector illustrations, masks, boolean groups, and gradients at `2x`/`3x` PNG for high visual fidelity.
  - **Editable** — converts all shapes, multi-segment rich text (`getStyledTextSegments`), fills, strokes, shadows, and vector SVG paths (`customGeometry`) into native PowerPoint elements.
  - **Visual** — renders each frame as a pixel-perfect `2x`/`3x` PNG slide.
- **Smart frame selection**: automatically picks up selected frames on the canvas or lists all top-level frames, sections, components, and instances on the current page.
- **Flexible slide layout**: preserves original frame dimensions or scales proportionally into `16:9` Widescreen or `4:3` Standard decks.
- **Slide ordering**: Reading order (row → column), Canvas tree order, or Alphabetical (`A → Z`).
- **Privacy-first**: all extraction and OOXML `.pptx` generation run locally inside the Pixso desktop/browser client using `PptxGenJS`.

## Installation

### From Release ZIP

1. Download `pixso-io-v0.1.0.zip` from Releases (or build locally with `npm run pack`).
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
- `dist/ui.html` — self-contained single-file UI bundle (CSS + JS + `PptxGenJS`)
- `dist/pixso-io-v0.1.0.zip` — ready-to-distribute plugin package

## Roadmap

- **`v0.1.0`** — Export Pixso frames to editable `.pptx` (Hybrid / Editable / Visual modes).
- **`v0.2.0`** — Import `.pptx` and `.pdf` presentations into Pixso as editable frames, native text, shapes, and embedded images.
- **`v0.3.0`** — Multi-page batch export, speaker notes, custom font mapping table, and community release.

## Architecture

See [doc/architecture.md](doc/architecture.md) for the QuickJS sandbox ↔ UI iframe message protocol and coordinate conversion details.

## License

MIT © Roman Kuligin
