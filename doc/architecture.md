# Pixso IO Architecture

## Dual-Context Runtime

Pixso plugins run in two isolated environments that communicate asynchronously via `postMessage`:

1. **QuickJS Sandbox (`src/plugin.ts` → `dist/code.js`)**
   - Has direct read/write access to the document tree via the global `pixso` Plugin API.
   - Has no DOM, no `Blob`, no `URL.createObjectURL`, and no `btoa`/`atob`.
   - Extracts frame metadata, computes absolute coordinates relative to each slide frame (`absoluteBoundingBox` / `absoluteTransform`), reads styled text runs (`getStyledTextSegments`), decodes image fills (`getImageByHash().getBytesAsync()`), and invokes `exportAsync` (`PNG` or `SVG_STRING`) when rasterization or SVG geometry is needed.
   - Encodes binary buffers to Base64 using a pure-JS encoder (`uint8ToBase64`).

2. **UI Iframe (`ui.html` + `src/main.ts` + `src/pptx-exporter.ts` → `dist/ui.html`)**
   - Full browser environment bundled into a single standalone HTML file via `vite-plugin-singlefile`.
   - Renders the Light/Dark adaptive plugin UI and manages frame selection, export mode, layout presets, and progress reporting.
   - Receives serialized `SlideData[]` from the sandbox and builds the OOXML `.pptx` archive locally via `PptxGenJS`.
   - Triggers a local file download using `Blob` + `URL.createObjectURL`.

## Message Protocol (`src/types.ts`)

| Direction | Message `kind` | Purpose |
|-----------|----------------|---------|
| UI → Sandbox | `ready` | Request initial page/frame list |
| UI → Sandbox | `refreshFrames` | Re-scan top-level frames on the active page |
| UI → Sandbox | `startExport` | Start extracting selected frames with `ExportOptions` |
| UI → Sandbox | `notify` | Show native Pixso toast notification |
| UI → Sandbox | `close` | Close plugin |
| Sandbox → UI | `framesList` | Page name, file name, candidate frames, active selection IDs |
| Sandbox → UI | `exportProgress` | Per-frame extraction progress (`current`, `total`, `message`) |
| Sandbox → UI | `exportData` | Extracted `SlideData[]` ready for `PptxGenJS` packaging |
| Sandbox → UI | `exportError` | Error string when extraction fails |

## Coordinate & Unit Conversion

- Pixso uses CSS pixels (`96 px = 1 inch`, `1 px = 0.75 pt`).
- PowerPoint limits custom slide dimensions to `56 in`; original-size exports cap the longest edge cleanly at `50 in` while scaling all elements proportionally.
- For `16:9` (`13.33 × 7.5 in`) and `4:3` (`10 × 7.5 in`) presets, each frame is fitted proportionally and centered inside the slide area.
