# Pixso IO Architecture

## Dual-Context Runtime

Pixso plugins run in two isolated environments that communicate asynchronously via `postMessage`:

1. **QuickJS Sandbox (`src/plugin.ts` + `src/pixso-importer.ts` → `dist/code.js`)**
   - Direct read/write access to the document tree via the global `pixso` Plugin API.
   - No DOM, no `Blob`, no `URL.createObjectURL`, and no `btoa`/`atob` — binary encoding/decoding uses pure-JS Base64 and UTF-8 codecs.
   - **Export path**: extracts top-level frames, resolves `absoluteBoundingBox`/`absoluteTransform`, reads rich styled text runs (`getStyledTextSegments`), decodes image fills (`getImageByHash().getBytesAsync()`), and invokes `exportAsync` (`PNG` or `SVG_STRING`).
   - **Import path**: progressively creates frames on `pixso.currentPage` clear of existing canvas content, maps generic CSS font families (`sans-serif`/`serif`/`monospace`) with cached `pixso.loadFontAsync` fallback to `Inter`, builds native rectangles, ellipses, text nodes, gradients, shadows, SVG shapes (`createNodeFromSvg`), connectors, groups, and bitmap image fills (`createImage`).

2. **UI Iframe (`ui.html` + `src/main.ts` + parsers/exporter → `dist/ui.html`)**
   - Full browser environment bundled into a single standalone HTML file via `vite-plugin-singlefile`.
   - **Export**: builds OOXML `.pptx` archives locally via `PptxGenJS` and triggers browser download via `Blob` + `URL.createObjectURL`.
   - **Import**: parses `.pptx` via `JSZip` (`src/pptx-parser.ts`), decrypts Standard/Agile password-protected Office files via `cfb` + WebCrypto (`src/office-crypto.ts`), converts EMF/WMF metafiles to SVG via `emf-converter` (`src/emf-parser.ts`), and parses `.pdf` via `pdfjs-dist` (`src/pdf-parser.ts`, with inline worker support for single-file sandboxed iframes).

## Message Protocol (`src/types.ts`)

| Direction | Message `kind` | Purpose |
|-----------|----------------|---------|
| UI → Sandbox | `ready` / `refreshFrames` | Request top-level frame list on the active page |
| UI → Sandbox | `startExport` | Extract selected frames with `ExportOptions` |
| UI → Sandbox | `startImport` | Initialize canvas origin and progressive import session |
| UI → Sandbox | `importSlide` | Create one frame + all elements on the Pixso canvas |
| UI → Sandbox | `finishImport` | Select imported frames, zoom viewport, refresh frame list |
| UI → Sandbox | `notify` / `close` | Native Pixso toast notification / close plugin |
| Sandbox → UI | `framesList` | Page name, file name, candidate frames, active selection IDs |
| Sandbox → UI | `exportProgress` / `exportData` / `exportError` | Export progress and extracted `SlideData[]` |
| Sandbox → UI | `importReady` / `slideImported` | Progressive per-slide import acknowledgements |

## Coordinate & Layer Order Notes

- Pixso uses CSS pixels (`96 px = 1 inch`, `1 px = 0.75 pt`) and counter-clockwise rotation degrees (inverted relative to CSS/OOXML clockwise degrees).
- Pixso uses standard **painter's order** (`first appended = bottommost`, `last appended = topmost`), matching OOXML `spTree` order natively.
- PowerPoint limits custom slide dimensions to `56 in`; original-size exports cap the longest edge at `50 in` while scaling all elements proportionally.
