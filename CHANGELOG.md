# Changelog

All notable changes to **Pixso IO** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.4.0] - 2026-12-03

### Added
- **Export Pre-flight Check & Font Policy**: scans slides before export for non-system fonts, masks, blurs, `#notes`, and `#ignore` layers; offers **Keep Editable**, **Outline Headings (≥24px)**, **Outline All Custom**, or **Substitute System Font** (`Arial` / `Calibri` / `Helvetica`).
- **Pre-import Font Availability Check**: probes parsed `.pptx` fonts against Pixso via `checkFonts` before clicking Import and warns about missing fonts that will fall back to `Inter`.
- **Speaker Notes & Ignored Layers**: automatically exports `frame.description` and `#notes` / `[notes]` text layers into PowerPoint Speaker Notes (`slide.addNotes`), and skips helper layers prefixed with `#ignore` / `[ignore]`.
- **Mixed Rich-Text Runs on Export & `.pptx` Import**: extracts multi-style runs via `getStyledTextSegments` with a character-range API fallback (`getRangeFills`/`getRangeFontName`/`getRangeFontSize`), and restores per-run bold, italic, underline, font size, font family, and color on `.pptx` import via `setRange*`.

### Changed
- **Native Pixso Inspector UI**: removed redundant double header in favor of a single `38px` tab bar (`Export` | `Import`), bound surfaces/inputs/brand accent directly to Pixso's injected `--color-*` theme tokens with luminance-based Light/Dark detection, adopted `28px` inspector control heights with custom SVG select chevrons, moved `Pre-flight` into a sticky footer strip above the primary CTA, and added mode & `#notes`/`#ignore` tooltips.

### Fixed
- **Gradients across Slide Backgrounds, Cards, Rectangles, and Ellipses**: extracts exact linear gradient angles from `gradientTransform`, preserves editable child text inside gradient container frames (no longer flattening card text into PNG), uses compact JPEG (`0.92`) for opaque sharp-cornered gradient backgrounds (~80×–170× smaller than PNG), and transparent PNG for rounded/elliptical gradient shapes.
- **Outlined Text Aspect Ratio (`Outline Headings` / `Outline All Custom`)**: reads actual rendered PNG dimensions from the `IHDR` header so outlined headings match exact glyph proportions without horizontal stretching or clipping.
- **Rotated Shapes & Text (`rotation ≠ 0`)**: computes exact unrotated dimensions and center-pivot placement from `absoluteTransform` instead of inflated AABB coordinates.
- **Cropped Photos & Masked Groups**: preserves `FILL`/`CROP`/`TILE` aspect-ratio cropping, rounded-corner image masks, and `isMask` container groups via Pixso `exportAsync`.

## [0.3.0] - 2026-12-03

### Added
- Native **Light / Dark theme synchronization** with Pixso editor tokens (`#__pixso_theme_token__` / `--color-bg-canvas` + `MutationObserver`).
- **Multi-page Export (`Current Page` / `All Pages`)**: export slides across all pages of a Pixso document in a single `.pptx`, with page grouping headers in the frame selector and automatic `currentpagechange` sync.
- **PDF Raster text-overlay toggle**: clean `2x` raster import by default without text doubling, plus optional `Overlay editable text layers` toggle and full `Vector Curves (SVG)` mode.
- **Import target frame size** (`Original` / `1920×1080` / `1280×720`), **Cancel** button for long multi-slide imports, password visibility toggle, and post-import **substituted fonts summary**.
- Store publishing assets (`assets/icon-128.png` and `assets/cover-16x9.png`).

## [0.2.0] - 2026-12-02

### Added
- Full client-side **Import** tab supporting `.pptx` and `.pdf` files directly into editable Pixso frames.
- Ported OOXML `.pptx` parser (`src/pptx-parser.ts`), PDF parser (`src/pdf-parser.ts` with inline Blob Web Worker for single-file UI), Office Standard/Agile encryption decryptor (`src/office-crypto.ts`), and EMF/WMF-to-SVG metafile converter (`src/emf-parser.ts`).
- Pixso QuickJS slide importer (`src/pixso-importer.ts`) with pure-JS Base64/UTF-8 decoding, cached font resolution with graceful `Inter` fallback, solid & linear/radial gradients, shadows/glows, native text, rectangles, ellipses, SVG shapes, connectors, groups, and bitmap images.
- Progressive slide-by-slide import pipeline (`startImport` → `importSlide` → `slideImported` → `finishImport`) with non-overlapping canvas placement (`horizontal` / `vertical` / `grid`) and automatic viewport focus.
- Dual-tab UI (`Export (.pptx)` | `Import (.pptx / .pdf)`) with drag-and-drop file picker, password prompt for encrypted documents, and PDF Raster/Vector mode selector.

## [0.1.0] - 2026-12-02

### Added
- Initial Pixso plugin implementation (`manifest.json`, QuickJS sandbox `src/plugin.ts`, single-file UI `ui.html` + `src/main.ts` + `src/ui.css`).
- Client-side `.pptx` generator (`src/pptx-exporter.ts`) built on `PptxGenJS 4.0.1` and `svg-path-parser`.
- Three export modes: **Hybrid** (native text/shapes + rasterized complex vectors/gradients), **Editable** (native shapes + SVG `customGeometry`), and **Visual** (pixel-perfect PNG slides).
- Rich text run extraction via `getStyledTextSegments`, image fill decoding via `getImageByHash().getBytesAsync()`, pure-JS Base64 encoder for QuickJS sandbox, shadows, corner radii, opacity/transparency, and rotation.
- Frame list synced with Pixso canvas selection (`selectionchange`), slide ordering (`reading` / `canvas` / `name`), slide size presets (`original` / `16x9` / `4x3`), and configurable raster scale (`1x` / `2x` / `3x`).
- Dual Vite build pipeline (`dist/ui.html` singlefile + `dist/code.js` IIFE) and automated ZIP packager (`npm run pack`).
