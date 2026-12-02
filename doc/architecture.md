# Pixso IO Architecture

## 1. Dual-Context Runtime

Pixso plugins run across two isolated execution contexts that communicate asynchronously via `postMessage`:

1. **QuickJS Sandbox (`src/plugin.ts` + `src/pixso-importer.ts` → `dist/code.js`)**
   - Direct read/write access to the document tree via the global `pixso` Plugin API.
   - No DOM, no `Blob`, no `URL.createObjectURL`, and no `btoa`/`atob` — binary encoding/decoding uses pure-JS Base64 and UTF-8 codecs (`uint8ToBase64`, `base64ToUint8`, `decodeUtf8`).
   - **Export extraction (`src/plugin.ts`)**:
     - Scans either the active page (`currentPage`) or every page in `pixso.root.children` (`allPages`), grouping candidates by page and reacting to `selectionchange` and `currentpagechange`.
     - Runs a non-destructive **Pre-flight scan** (`scanNodesForPreflight`) detecting non-system vs PowerPoint-safe system fonts (including mixed-font text nodes via `getRangeFontName`), masks (`isMask`), blur/inner-shadow effects, `#notes`/`frame.description` Speaker Notes, and `#ignore` layers.
     - Resolves exact unrotated placement (`getNodePlacement`) from `absoluteTransform` when `rotation ≠ 0`, while using `absoluteBoundingBox` for already-rotated raster exports.
     - Extracts multi-segment rich text via `getStyledTextSegments` with a character-range fallback (`extractRunsViaRangeApi` using `getRangeFills`, `getRangeFontName`, `getRangeFontSize`, `getRangeTextDecoration`, `getRangeLetterSpacing`, `getRangeTextCase`) for runtimes where `getStyledTextSegments` omits fields or throws.
     - Applies export `fontPolicy` (`keep`, `curves_headings`, `curves_custom`, `substitute`). When outlining text to PNG via `exportAsync`, reads exact glyph dimensions from the PNG `IHDR` header (`parsePngDimensions`) and preserves horizontal/vertical text alignment so outlined headings are never stretched or clipped.
     - Extracts linear gradient angles from Pixso's `gradientTransform` 2×3 matrix (`extractGradientAngle`), keeps child text editable inside gradient container frames, and exports cropped (`FILL`/`CROP`/`TILE`), rounded, or masked (`isMask`) images/groups via `exportAsync`.
     - Routes `#notes` / `[notes]` text layers and `frame.description` to `SlideData.notes` (omitted from visual slide canvas) and skips `#ignore` / `[ignore]` layers.
   - **Progressive import (`src/pixso-importer.ts`)**:
     - Probes font availability ahead of import (`checkFonts`) using cached `pixso.loadFontAsync` resolution (`Inter` fallback + generic CSS font mapping).
     - Creates frames slide-by-slide on `pixso.currentPage` clear of existing canvas bounds (`horizontal` / `vertical` / `grid`), supporting target frame resizing (`original`, `1920x1080`, `1280x720`) and mid-import cancellation.
     - Reconstructs solid and linear/radial gradient fills, drop shadows, SVG paths (`createNodeFromSvg`), connectors, groups, bitmap images (`createImage`), and mixed rich-text runs via `setRangeFontName`, `setRangeFontSize`, `setRangeFills`, and `setRangeTextDecoration`.

2. **UI Iframe (`ui.html` + `src/main.ts` + `src/ui.css` + parsers/exporter → `dist/ui.html`)**
   - Bundled into a single self-contained HTML artifact via `vite-plugin-singlefile` (100% client-side, zero network requests).
   - **Native Pixso Theme Sync**: launched with `themeColors: true`; inherits Pixso's injected `#__pixso_theme_token__` CSS custom properties (`--color-bg-popover`, `--color-bg-input`, `--color-border-input`, `--color-bg-brand-normal`, `--color-text-primary`, `--color-text-secondary`) and detects Dark/Light mode via `parseColorLuminance` + `MutationObserver`.
   - **PPTX Export (`src/pptx-exporter.ts`)**:
     - Builds OOXML `.pptx` packages via `PptxGenJS` and downloads locally through `Blob` + `URL.createObjectURL`.
     - Renders linear and radial gradients onto an offscreen HTML5 Canvas (`renderGradientToPngDataUrl`) for universal PowerPoint/Keynote/LibreOffice parity: opaque sharp-cornered backgrounds encode as compact JPEG (`0.92`, ~10–30 KB), while rounded/elliptical/semi-transparent shapes encode as transparent PNG.
     - Emits `slide.addNotes(...)` for Speaker Notes, multi-run `<a:r>` text boxes, native shapes, `customGeometry` SVG paths, and proportional slide-size scaling (`original`, `16x9`, `4x3`).
   - **PPTX / PDF Import**:
     - `src/pptx-parser.ts` — OOXML parser via `JSZip` (master/layout inheritance, theme colors, per-run rich text, gradients, shadows/glows, tables, connectors, groups, media).
     - `src/office-crypto.ts` — local Standard & Agile Office password decryption via `cfb` + WebCrypto.
     - `src/emf-parser.ts` — converts embedded EMF/WMF metafiles to SVG via `emf-converter` (`convertMetafileToSvgDataUrl` with raster fallback).
     - `src/pdf-parser.ts` — parses `.pdf` via `pdfjs-dist` with an inline Blob Web Worker for single-file sandboxed iframes:
       - **Raster (`2x`)**: crisp `2x` JPEG page render with optional editable text overlay toggle (off by default to prevent text doubling).
       - **Vector Curves**: intercepts PDF drawing operators through `canvas2svg` (with safe font parsing and `CanvasRenderingContext2D` `MockPath2D` unwrapping), suppresses tiny per-glyph `<text>` nodes in SVG while recording exact CTM-transformed fill colors, and overlays clean grouped native text layers plus standalone raster XObjects.

## 2. Message Protocol (`src/types.ts`)

| Direction | Message `kind` | Purpose |
|-----------|----------------|---------|
| UI → Sandbox | `ready` / `refreshFrames` | Request frame list (`currentPage` or `allPages`) and `ExportPreflight` summary |
| UI → Sandbox | `startExport` | Extract selected frames with `ExportOptions` (`mode`, `slideSize`, `sortOrder`, `rasterScale`, `fontPolicy`, `fallbackFont`) |
| UI → Sandbox | `checkFonts` | Probe font families parsed from `.pptx` against Pixso before import |
| UI → Sandbox | `startImport` | Initialize canvas origin and progressive import session (`ImportOptions`) |
| UI → Sandbox | `importSlide` | Create one frame + all elements on the Pixso canvas |
| UI → Sandbox | `finishImport` | Select imported frames, zoom viewport, return substituted fonts, refresh frame list |
| UI → Sandbox | `notify` / `close` | Native Pixso toast notification / close plugin window |
| Sandbox → UI | `framesList` | Page metadata, page count, scope, candidate frames, selection IDs, `ExportPreflight` |
| Sandbox → UI | `exportProgress` / `exportData` / `exportError` | Export progress and extracted `SlideData[]` (including `notes` and `backgroundGradient`) |
| Sandbox → UI | `fontsChecked` | Pre-import missing/substituted font report (`FontSubstitution[]`) |
| Sandbox → UI | `importReady` / `slideImported` / `importDone` / `importError` | Progressive per-slide import acknowledgements and completion summary |

## 3. Coordinate, Aspect-Ratio & Layer Order Notes

- **Units & Rotation**: Pixso uses CSS pixels (`96 px = 1 inch`, `1 px = 0.75 pt`) and counter-clockwise rotation degrees (negated relative to OOXML clockwise degrees). Rotated nodes compute their unrotated `(width, height)` and center-aligned `(x, y)` directly from `absoluteTransform`.
- **Layer Order**: Pixso uses standard **painter's order** (`first appended = bottommost`, `last appended = topmost`), matching OOXML `spTree` order natively.
- **Slide Size Caps**: PowerPoint caps custom slide dimensions at `56 in`; original-size exports cap the longest edge at `50 in` while scaling all child coordinates and font sizes proportionally.
- **Outlined Text Bounds**: `node.exportAsync({ format: "PNG", constraint: { type: "SCALE", value } })` trims output to rendered glyph bounds rather than the full text box; reading `IHDR` dimensions prevents aspect-ratio distortion in PowerPoint and round-trip imports.
