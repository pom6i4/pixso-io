# Changelog

All notable changes to **Pixso IO** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
