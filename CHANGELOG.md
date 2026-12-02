# Changelog

All notable changes to **Pixso IO** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.0] - 2026-12-02

### Added
- Initial Pixso plugin implementation (`manifest.json`, QuickJS sandbox `src/plugin.ts`, single-file UI `ui.html` + `src/main.ts` + `src/ui.css`).
- Client-side `.pptx` generator (`src/pptx-exporter.ts`) built on `PptxGenJS 4.0.1` and `svg-path-parser`.
- Three export modes: **Hybrid** (native text/shapes + rasterized complex vectors/gradients), **Editable** (native shapes + SVG `customGeometry`), and **Visual** (pixel-perfect PNG slides).
- Rich text run extraction via `getStyledTextSegments`, image fill decoding via `getImageByHash().getBytesAsync()`, pure-JS Base64 encoder for QuickJS sandbox, shadows, corner radii, opacity/transparency, and rotation.
- Frame list synced with Pixso canvas selection (`selectionchange`), slide ordering (`reading` / `canvas` / `name`), slide size presets (`original` / `16x9` / `4x3`), and configurable raster scale (`1x` / `2x` / `3x`).
- Dual Vite build pipeline (`dist/ui.html` singlefile + `dist/code.js` IIFE) and automated ZIP packager (`npm run pack`).
