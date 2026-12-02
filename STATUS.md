# Pixso IO — Project Status

## Current State

- **Latest Release**: `v0.4.0` (2026-12-03)
- **Status**: Production-ready, QA verified (Pixso QuickJS sandbox, LibreOffice Impress OOXML render, round-trip `.pptx` import, Dark & Light Pixso themes)
- **Distribution Bundle**: `dist/pixso-io-v0.4.0.zip` (`manifest.json`, `code.js`, `ui.html`) + store assets (`assets/icon-128.png`, `assets/cover-16x9.png`)

## Completed Milestones

- `v0.1.0` — Initial Pixso → `.pptx` exporter (`Hybrid` / `Editable` / `Visual` modes, `PptxGenJS`, QuickJS pure-JS Base64 codec)
- `v0.2.0` — Full client-side `.pptx` & `.pdf` importer (OOXML parser, Office Standard/Agile decryption, EMF/WMF-to-SVG, progressive slide streaming)
- `v0.3.0` — Multi-page export (`Current Page` / `All Pages`), native Light/Dark theme sync, PDF `Vector Curves` SVG + grouped text colors, `Raster 2x` clean mode, store publishing assets
- `v0.4.0` — Native Pixso inspector UI (`38px` tab bar, `28px` controls, sticky `Pre-flight` footer), font policy (`Keep Editable` / `Outline Headings (≥24px)` / `Outline All Custom` / `Substitute System Font`), pre-import `checkFonts`, `#notes` Speaker Notes & `#ignore` layers, mixed rich-text runs on export and import, exact gradient angles & compact JPEG backgrounds, `IHDR` exact aspect ratio for outlined text, rotated placement via `absoluteTransform`, cropped photos & `isMask` groups

## Backlog / Next Ideas

- Optional `.pptx` table export from Pixso auto-layout grids
- Optional custom speaker notes preview/editor in Pre-flight
- Selective page range input for large `.pdf` imports (e.g., `1-5, 10`)
- Automated unit tests for OOXML run parsing and gradient angle extraction
