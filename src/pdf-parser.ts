/**
 * pdf-parser.ts — Client-side PDF parser using pdf.js.
 *
 * Renders each page to a canvas and extracts text with positions.
 * Each PDF page becomes a SlideData with image + text elements.
 */

import * as pdfjsLib from "pdfjs-dist";
// Inline pdf.js worker into a Blob URL so the single-file plugin UI works
// offline inside sandboxed iframes without external script requests.
import pdfWorkerRaw from "pdfjs-dist/build/pdf.worker.min.mjs?raw";
import type { SlideData, SlideElement, TextElement, ImageElement } from "./types";
import C2S from "canvas2svg";

// --- Mock environment for C2S to support Path2D which modern pdf.js uses heavily ---
class MockPath2D {
    __ops: any[] = [];
    constructor(arg?: any) {
        if (arg instanceof MockPath2D) {
            this.__ops = [...arg.__ops];
        }
    }
    moveTo(...args: any[]) { this.__ops.push(['moveTo', args]); }
    lineTo(...args: any[]) { this.__ops.push(['lineTo', args]); }
    quadraticCurveTo(...args: any[]) { this.__ops.push(['quadraticCurveTo', args]); }
    bezierCurveTo(...args: any[]) { this.__ops.push(['bezierCurveTo', args]); }
    arc(...args: any[]) { this.__ops.push(['arc', args]); }
    arcTo(...args: any[]) { this.__ops.push(['arcTo', args]); }
    ellipse(...args: any[]) { this.__ops.push(['ellipse', args]); }
    rect(...args: any[]) { this.__ops.push(['rect', args]); }
    closePath(...args: any[]) { this.__ops.push(['closePath', args]); }
    addPath(path: MockPath2D, transform?: DOMMatrix2DInit) {
        if (!path || !path.__ops) return;
        if (!transform) {
            this.__ops.push(...path.__ops);
            return;
        }
        const m = transform;
        const tx = (x: number, y: number) => x * (m.a||1) + y * (m.c||0) + (m.e||0);
        const ty = (x: number, y: number) => x * (m.b||0) + y * (m.d||1) + (m.f||0);
        for (const op of path.__ops) {
            const cmd = op[0];
            const args = op[1];
            switch (cmd) {
                case 'moveTo': case 'lineTo':
                    this.__ops.push([cmd, [tx(args[0], args[1]), ty(args[0], args[1])]]);
                    break;
                case 'quadraticCurveTo':
                    this.__ops.push([cmd, [tx(args[0], args[1]), ty(args[0], args[1]), tx(args[2], args[3]), ty(args[2], args[3])]]);
                    break;
                case 'bezierCurveTo':
                    this.__ops.push([cmd, [tx(args[0], args[1]), ty(args[0], args[1]), tx(args[2], args[3]), ty(args[2], args[3]), tx(args[4], args[5]), ty(args[4], args[5])]]);
                    break;
                case 'rect': {
                    const [x, y, w, h] = args;
                    this.__ops.push(['moveTo', [tx(x, y), ty(x, y)]]);
                    this.__ops.push(['lineTo', [tx(x+w, y), ty(x+w, y)]]);
                    this.__ops.push(['lineTo', [tx(x+w, y+h), ty(x+w, y+h)]]);
                    this.__ops.push(['lineTo', [tx(x, y+h), ty(x, y+h)]]);
                    this.__ops.push(['closePath', []]);
                    break;
                }
                default:
                    this.__ops.push(op);
                    break;
            }
        }
    }
}

function patchContext(ctx: any) {
    const origFill = ctx.fill;
    const origStroke = ctx.stroke;
    const origClip = ctx.clip;

    const replay = (path: any) => {
        ctx.beginPath();
        for (const op of path.__ops) {
            if (typeof ctx[op[0]] === 'function') {
                ctx[op[0]].apply(ctx, op[1]);
            }
        }
    };

    ctx.fill = function(pathOrRule?: any, rule?: any) {
        if (pathOrRule instanceof MockPath2D) {
            replay(pathOrRule);
            return origFill.call(ctx, rule);
        }
        return origFill.apply(ctx, arguments as any);
    };
    ctx.stroke = function(path?: any) {
        if (path instanceof MockPath2D) {
            replay(path);
            return origStroke.call(ctx);
        }
        return origStroke.apply(ctx, arguments as any);
    };
    ctx.clip = function(pathOrRule?: any, rule?: any) {
        if (pathOrRule instanceof MockPath2D) {
            replay(pathOrRule);
            return origClip.call(ctx, rule);
        }
        return origClip.apply(ctx, arguments as any);
    };
}

// Initialize pdf.js worker via inline Blob URL (works inside single-file plugin UI)
let workerInitialized = false;
function ensurePdfWorker(): void {
    if (workerInitialized) return;
    workerInitialized = true;
    try {
        const blob = new Blob([pdfWorkerRaw], { type: "text/javascript" });
        pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(blob);
    } catch {
        // Fallback if Blob URLs are unavailable
    }
}

/**
 * Parses a raw PDF font name (e.g. "AAAAAC+Arial-BoldMT") into a clean
 * CSS font-family string and a numeric font-weight string.
 * Handles subset prefixes, PostScript name conventions, camelCase compound names.
 */
function parseFontInfo(raw: string): { family: string; weight: string; style: string } {
    // Strip subset prefix: AAAAAC+Arial-BoldMT → Arial-BoldMT
    if (raw.includes('+')) raw = raw.split('+').slice(1).join('+');

    let weight = '400';
    let style = 'normal';

    // Detect weight from name token
    if (/Black|Heavy/i.test(raw))                weight = '900';
    else if (/ExtraBold|UltraBold/i.test(raw))   weight = '800';
    else if (/Bold/i.test(raw))                  weight = '700';
    else if (/SemiBold|DemiBold/i.test(raw))     weight = '600';
    else if (/Medium/i.test(raw))                weight = '500';
    else if (/Light/i.test(raw))                 weight = '300';
    else if (/Thin|UltraLight/i.test(raw))       weight = '100';

    if (/Italic|Oblique/i.test(raw)) style = 'italic';

    // Build clean family name
    let family = raw
        // Remove PostScript suffix: MT / PSMT at end
        .replace(/PSMT$/i, '').replace(/MT$/i, '')
        // Remove style tokens separated by dash
        .replace(/-(BoldItalic|Bold|Italic|Regular|Oblique|Black|Heavy|Medium|SemiBold|DemiBold|Light|Thin|UltraLight)/gi, ' ')
        // Remove trailing style words not separated by dash (e.g. "CalibriLight" → "Calibri")
        .replace(/(Bold|Italic|Regular|Oblique|Black|Heavy|Medium|SemiBold|Light|Thin)$/gi, '')
        // CamelCase split: ArialNarrow → Arial Narrow
        .replace(/([a-z])([A-Z])/g, '$1 $2')
        .replace(/\s+/g, ' ')
        .trim();

    return { family: family || raw, weight, style };
}


/** Main parser: ArrayBuffer → SlideData[] */
export async function parsePdf(
    buffer: ArrayBuffer,
    onProgress?: (msg: string) => void,
    password?: string,
    textAsCurves?: boolean,
    withBackground?: boolean,
): Promise<SlideData[]> {
    const log = onProgress || (() => {});
    ensurePdfWorker();

    log("Loading PDF…");
    // IMPORTANT: pdf.js transfers the ArrayBuffer to its Web Worker, which detaches
    // original reference. We pass a *copy* so the caller (main.ts) can safely
    // re-parse the same fileBuffer when the user toggles options (e.g. textAsCurves).
    const docParams: any = {
        data: buffer.slice(0),
        disableFontFace: false
    };
    if (password) docParams.password = password;

    const pdf = await pdfjsLib.getDocument(docParams).promise;
    const numPages = pdf.numPages;

    log(`Found ${numPages} pages`);

    const slides: SlideData[] = [];

    for (let i = 1; i <= numPages; i++) {
        log(`Rendering page ${i}/${numPages}…`);
        const page = await pdf.getPage(i);
        const viewport = page.getViewport({ scale: 1 });

        // Page dimensions in CSS px
        const pageW = Math.round(viewport.width);
        const pageH = Math.round(viewport.height);

        const elements: SlideElement[] = [];

        // ─── Extract Editable Text (Raster mode) or Vector Curves (Experimental) ────────────

        if (!textAsCurves) {
            // ─── Raster Mode ────────────────────
            // Render at 2× for sharpness. We use JPEG export (see below) which keeps base64
            // payload manageable even at 1920×1080. Hard cap at 4096 px on longest side.
            const RASTER_SCALE = Math.min(2, 4096 / Math.max(pageW, pageH, 1));
            const renderViewport = page.getViewport({ scale: RASTER_SCALE });
            const canvas = document.createElement("canvas");
            canvas.width = renderViewport.width;
            canvas.height = renderViewport.height;
            const ctx = canvas.getContext("2d")!;

            // WORKAROUND: Some PDFs rely on white viewer background and have transparent bases.
            // explicitly fill to prevent black/transparent holes blending incorrectly in Pixso.
            ctx.fillStyle = "#FFFFFF";
            ctx.fillRect(0, 0, canvas.width, canvas.height);

            await page.render({
                canvasContext: ctx,
                canvas: canvas,
                viewport: renderViewport,
            }).promise;

            // JPEG at 93% quality drastically reduces base64 payload vs PNG
            // (typical slide: 1–2 MB JPEG vs 5–10 MB PNG) while staying visually lossless.
            const dataUrl = canvas.toDataURL("image/jpeg", 0.93);

            elements.push({
                type: "image",
                name: `Page ${i} render`,
                x: 0,
                y: 0,
                width: pageW,
                height: pageH,
                dataUrl,
                mimeType: "image/jpeg",
            } as ImageElement);

            try {
                const textContent = await page.getTextContent();
                const rawItems: any[] = [];

                for (const item of textContent.items) {
                    if (!("str" in item)) continue;

                    const str = item.str;
                    const tx = item.transform;
                    const fontSize = Math.round(Math.abs(tx[3]) || 12);
                    const x = Math.round(tx[4]);
                    const y = Math.round(pageH - tx[5] - fontSize);
                    const w = Math.round(item.width || str.length * fontSize * 0.6);
                    const h = Math.round(fontSize * 1.4);

                    if (w < 2 || h < 2) continue;

                    // Extract native text color from pdf.js TextItem.color [R, G, B] (0-255)
                    const colorArr = (item as any).color as [number, number, number] | undefined;
                    const color = colorArr
                        ? `#${colorArr[0].toString(16).padStart(2, "0")}${colorArr[1].toString(16).padStart(2, "0")}${colorArr[2].toString(16).padStart(2, "0")}`
                        : "#000000";

                    let fontFamily: string | undefined = undefined;
                    let fontWeight = '400';
                    let fontStyle = 'normal';
                    try {
                        const fontObj = await new Promise<any>(resolve => {
                            try {
                                if (page.commonObjs.has(item.fontName)) page.commonObjs.get(item.fontName, resolve);
                                else resolve(null);
                            } catch (_) { resolve(null); }
                        });
                        if (fontObj) {
                            const rawName: string = fontObj.name || fontObj.fallbackName || fontObj.loadedName || '';
                            if (rawName) {
                                const parsed = parseFontInfo(rawName);
                                fontFamily = parsed.family;
                                fontWeight = parsed.weight;
                                fontStyle  = parsed.style;
                            }
                        }
                    } catch (_) {}

                    rawItems.push({ str, x, y, right: x + w, w, h, fontSize, fontFamily, fontWeight, fontStyle, color });
                }

                // Sorting to group lines together safely
                rawItems.sort((a, b) => {
                    // Lines separated by at least half font size are distinct
                    if (Math.abs(a.y - b.y) > Math.min(a.fontSize, b.fontSize) * 0.5) {
                        return a.y - b.y;
                    }
                    return a.x - b.x;
                });

                const mergedItems: typeof rawItems = [];
                let current: any = null;

                for (const item of rawItems) {
                    if (!item.str.trim() && !current) continue;

                    // Group items on the same line if styling matches and they are reasonably close
                    if (current && 
                        Math.abs(current.y - item.y) <= current.fontSize * 0.5 && 
                        // FIX: reduced from 2.5x to 0.8x to avoid merging text from separate columns
                        // 0.8x = ~1 typical character width, sufficient for word gaps, rejects column gaps
                        (item.x - current.right) < current.fontSize * 0.8 &&
                        current.fontFamily === item.fontFamily &&
                        current.fontWeight === item.fontWeight &&
                        current.color === item.color
                    ) {
                        const dx = item.x - current.right;
                        // FIX 2: inject space for ANY positive gap between adjacent text runs.
                        // Previous threshold (>0.25 fontSize) was too high — small inter-word
                        // gaps (e.g. 1–3 px) were silently dropped, producing run-together words.
                        if (dx > 0 && !current.str.endsWith(" ") && !item.str.startsWith(" ")) {
                            current.str += " ";
                        }
                        current.str += item.str;
                        current.right = Math.max(current.right, item.right);
                        current.w = current.right - current.x;
                    } else {
                        if (current && current.str.trim()) {
                            mergedItems.push(current);
                        }
                        current = { ...item };
                    }
                }
                if (current && current.str.trim()) mergedItems.push(current);

                let textIdx = 0;
                for (const m of mergedItems) {
                    textIdx++;
                    elements.push({
                        type: "text",
                        name: `Text ${textIdx}`,
                        x: m.x,
                        y: m.y,
                        width: m.w,
                        height: m.h,
                        text: m.str,
                        fontSize: m.fontSize,
                        fontWeight: m.fontWeight ?? '400',
                        fontFamily: m.fontFamily,
                        color: m.color,
                        align: "left",
                    } as TextElement);
                }
            } catch (err) {
                console.warn(`[pixso-io] Editable text extraction failed for page ${i}:`, err);
            }
            
            canvas.width = 0;
            canvas.height = 0;
        } else {
            // ─── Vector Curves Mode ─────────────────────────────────────────────────
            //
            // Analysis of Коллегия_мастер_v.6.pdf, page 1:
            //   - 6680 l (lineto) + 5303 c (curveto) operators → Russia map is VECTOR
            //   - 24 Do (image XObject calls) → region emblems are raster (Im1–Im20)
            //   - Vector content: country outlines, shapes, text, ТЕХНОДИНАМИКА glyphs
            //
            // Strategy: single SVG that contains all vector + embedded raster images.
            //   If withBackground=true, prepend a JPEG layer underneath the SVG for
            //   100% visual fidelity fallback (e.g. transparency groups, soft masks).
            //
            // Result: 1 element (SVG only) -or- 2 elements (JPEG base + SVG curves).


            const VECTOR_SCALE = Math.min(2, 4096 / Math.max(pageW, pageH, 1));
            try {
                const renderViewport = page.getViewport({ scale: VECTOR_SCALE });
                const svgW = renderViewport.width;
                const svgH = renderViewport.height;
                const ctx = new C2S(svgW, svgH);

                // WORKAROUND: canvas2svg v1.x doesn't implement the full CanvasRenderingContext2D
                // interface that pdf.js expects. We attach a synthetic canvas descriptor so pdf.js
                // doesn't throw when accessing ctx.canvas. No native API exists for this in C2S v1.
                // Track: https://github.com/gliffy/canvas2svg/issues
                (ctx as any).canvas = { width: svgW, height: svgH };

                // ── pdf.js compatibility stubs ────────────────────────────────────────
                // Missing methods cause page.render() to throw → render aborts → empty SVG.
                // FIX 1: resetTransform is the most common missing method in C2S v1.x.
                if (typeof (ctx as any).resetTransform !== 'function') {
                    (ctx as any).resetTransform = () => (ctx as any).setTransform(1, 0, 0, 1, 0, 0);
                }
                if (typeof (ctx as any).isContextLost !== 'function') {
                    (ctx as any).isContextLost = () => false;
                }
                if (typeof (ctx as any).isPointInPath !== 'function') {
                    (ctx as any).isPointInPath = () => false;
                }
                if (typeof (ctx as any).isPointInStroke !== 'function') {
                    (ctx as any).isPointInStroke = () => false;
                }
                // setLineDash / getLineDash are used by pdf.js for dashed borders
                if (typeof (ctx as any).setLineDash !== 'function') {
                    (ctx as any).setLineDash = () => {};
                }
                if (typeof (ctx as any).getLineDash !== 'function') {
                    (ctx as any).getLineDash = () => [];
                }
                // roundRect — used by pdf.js in modern Chromium-based renderers
                if (typeof (ctx as any).roundRect !== 'function') {
                    (ctx as any).roundRect = function(x: number, y: number, w: number, h: number) {
                        (ctx as any).rect(x, y, w, h);
                    };
                }
                // createConicGradient — pdf.js may call this for certain shading types
                if (typeof (ctx as any).createConicGradient !== 'function') {
                    (ctx as any).createConicGradient = () => ({
                        addColorStop: () => {},
                    });
                }
                // drawFocusIfNeeded — accessibility API no-op
                if (typeof (ctx as any).drawFocusIfNeeded !== 'function') {
                    (ctx as any).drawFocusIfNeeded = () => {};
                }
                // getContextAttributes — returns config descriptor
                if (typeof (ctx as any).getContextAttributes !== 'function') {
                    (ctx as any).getContextAttributes = () => ({ alpha: true, desynchronized: false });
                }
                // strokeText / fillText fallbacks — pdf.js Type3 font rendering
                if (typeof (ctx as any).strokeText !== 'function') {
                    (ctx as any).strokeText = () => {};
                }
                // `filter` is a settable CSS property on CanvasRenderingContext2D
                try {
                    if (!Object.getOwnPropertyDescriptor(ctx, 'filter')) {
                        Object.defineProperty(ctx as any, 'filter', {
                            get: () => 'none', set: () => {}, configurable: true, enumerable: true,
                        });
                    }
                } catch (_) {}
                // globalCompositeOperation — used for transparency groups; we accept the set but keep it a no-op in SVG
                try {
                    if (!Object.getOwnPropertyDescriptor(ctx, 'globalCompositeOperation')) {
                        let _gco = 'source-over';
                        Object.defineProperty(ctx as any, 'globalCompositeOperation', {
                            get: () => _gco, set: (v: string) => { _gco = v; }, configurable: true, enumerable: true,
                        });
                    }
                } catch (_) {}

                // ── Manual CTM tracking for drawImage placement ───────────────────────
                // C2S.getTransform() is missing in v1.x. We shadow save/restore/transform/
                // setTransform to maintain our own CTM stack.
                // WORKAROUND: no public getTransform API in canvas2svg v1.x.
                let _ctmStack: number[][] = [];
                let _ctm = [1, 0, 0, 1, 0, 0]; // [a, b, c, d, e, f]
                const _C2S_save    = (ctx as any).save.bind(ctx);
                const _C2S_restore = (ctx as any).restore.bind(ctx);
                const _C2S_xform   = (ctx as any).transform.bind(ctx);
                const _C2S_setxform = (ctx as any).setTransform.bind(ctx);
                function _multiplyCtm(a:number,b:number,c:number,d:number,e:number,f:number) {
                    const [pa,pb,pc,pd,pe,pf] = _ctm;
                    _ctm = [
                        pa*a + pc*b, pb*a + pd*b,
                        pa*c + pc*d, pb*c + pd*d,
                        pa*e + pc*f + pe, pb*e + pd*f + pf,
                    ];
                }
                (ctx as any).save    = function() { _ctmStack.push([..._ctm]); return _C2S_save(); };
                (ctx as any).restore = function() { if (_ctmStack.length) _ctm = _ctmStack.pop()!; return _C2S_restore(); };
                (ctx as any).transform = function(a:number,b:number,c:number,d:number,e:number,f:number) {
                    _multiplyCtm(a,b,c,d,e,f);
                    return _C2S_xform(a,b,c,d,e,f);
                };
                (ctx as any).setTransform = function(a:number,b:number,c:number,d:number,e:number,f:number) {
                    _ctm = [a,b,c,d,e,f];
                    return _C2S_setxform(a,b,c,d,e,f);
                };
                (ctx as any).getTransform = () => ({ a:_ctm[0], b:_ctm[1], c:_ctm[2], d:_ctm[3], e:_ctm[4], f:_ctm[5] });

                // ── Raster XObject extraction ────────────────────────────────────────
                // pdf.js renders embedded images by calling ctx.drawImage(HTMLCanvasElement, ...)
                // where each canvas contains one XObject at a specific CTM position.
                //
                // CRITICAL FIX: Previously we injected <image href="data:..."> nodes directly
                // into the C2S SVG DOM. Pixso's createShapeFromSvg() sandbox silently drops
                // data-URL images inside SVG (CSP / security policy), so the shapes appeared
                // to render but were visually empty (no raster content shown).
                //
                // NEW approach: extract each XObject as a standalone SlideElement of type
                // "image" (placed in elements[] above the vector shape). This routes images
                // through the proven pixso.uploadMediaData() path used by PPTX images.
                //
                // WORKAROUND: we still override C2S.drawImage (which is unimplemented in
                // canvas2svg v1.x) to prevent null-dereference errors from pdf.js calls.
                // Track: https://github.com/gliffy/canvas2svg/issues
                interface ExtractedImage { dataUrl: string; x: number; y: number; w: number; h: number; }
                const extractedImages: ExtractedImage[] = [];

                const mockImageData = new ImageData(1, 1);
                (ctx as any).getImageData    = () => mockImageData;
                (ctx as any).createImageData = () => mockImageData;
                (ctx as any).putImageData    = () => {};
                (ctx as any).createPattern   = () => ({ setTransform: () => {} });

                (ctx as any).drawImage = function(src: any, ...args: any[]) {
                    try {
                        // src is an HTMLCanvasElement from pdf.js rasterizer
                        if (!src || typeof src.toDataURL !== 'function') return;
                        const dataUrl = src.toDataURL('image/png');

                        // Use our manually-tracked CTM to compute the render-space bounding box.
                        // The CTM encodes: translate(e,f) + scale(a,d) for XObjects without rotation.
                        const t = (ctx as any).getTransform();
                        const imgW = src.width  || 1;
                        const imgH = src.height || 1;

                        // Transform the four corners of the image rect through the CTM
                        // and compute an axis-aligned bounding box in render space.
                        // For typical PDF image XObjects (scale + translate only, no rotation)
                        // the result is: x=e, y=f, w=a*imgW, h=d*imgH.
                        const pts = [
                            [0,    0   ], [imgW, 0   ],
                            [imgW, imgH], [0,    imgH],
                        ].map(([px, py]) => ([
                            t.a * px + t.c * py + t.e,
                            t.b * px + t.d * py + t.f,
                        ]));
                        const xs = pts.map(p => p[0]);
                        const ys = pts.map(p => p[1]);
                        const bx = Math.min(...xs);
                        const by = Math.min(...ys);
                        const bw = Math.max(...xs) - bx;
                        const bh = Math.max(...ys) - by;

                        // Store as separate image element — uploaded via pixso.uploadMediaData()
                        // during import, bypassing SVG data-URL embedding entirely.
                        if (bw > 0 && bh > 0) {
                            extractedImages.push({ dataUrl, x: bx, y: by, w: bw, h: bh });
                        }
                    } catch (_) {}
                };

                // Build font-code → clean CSS family name map for SVG post-processing.
                const fontMap = new Map<string, string>();
                try {
                    const textContent = await page.getTextContent();
                    for (const item of textContent.items) {
                        if (!('fontName' in item)) continue; // skip TextMarkedContent
                        const ti = item as any; // TextItem
                        if (ti.fontName && !fontMap.has(ti.fontName)) {
                            const fontObj = await new Promise<any>(resolve => {
                                try {
                                    if (page.commonObjs.has(ti.fontName)) page.commonObjs.get(ti.fontName, resolve);
                                    else resolve(null);
                                } catch (_) { resolve(null); }
                            });
                            if (fontObj) {
                                const rawName: string = fontObj.name || fontObj.fallbackName || fontObj.loadedName || '';
                                if (rawName) {
                                    const { family } = parseFontInfo(rawName);
                                    fontMap.set(ti.fontName, family);
                                }
                            }
                        }
                    }
                } catch (_) {}

                patchContext(ctx);
                const originalPath2D = (window as any).Path2D;
                (window as any).Path2D = MockPath2D;

                try {
                    await page.render({
                        // WORKAROUND: same C2S interface mismatch — cast to any required
                        canvasContext: ctx as any,
                        canvas: (ctx as any).canvas,
                        viewport: renderViewport,
                    }).promise;
                } finally {
                    (window as any).Path2D = originalPath2D;
                }

                let svgString = ctx.getSerializedSvg(true);

                // Fix SVG dimensions: keep C2S render dimensions as viewBox (VECTOR_SCALE space)
                // so all path/text coordinates are correct. Pixso's createShapeFromSvg scales
                // the shape to match width/height attributes (logical page dimensions).
                svgString = svgString
                    .replace(/(<svg\b[^>]+\bwidth=)"[\d.]+"/, `$1"${pageW}"`)
                    .replace(/(<svg\b[^>]+\bheight=)"[\d.]+"/, `$1"${pageH}"`);
                // Preserve viewBox in render-space (svgW × svgH) so path coordinates are valid.
                if (!svgString.includes('viewBox')) {
                    svgString = svgString.replace(/(<svg\b[^>]*)>/, `$1 viewBox="0 0 ${svgW} ${svgH}">`);
                }

                // Replace internal pdf.js font codes with clean CSS font-family strings
                if (fontMap.size > 0) {
                    svgString = svgString.replace(/font-family="([^"]+)"/g, (match, p1) => {
                        const key = p1.split(',')[0].trim().replace(/['"]/g, '');
                        return fontMap.has(key) ? `font-family="${fontMap.get(key)}"` : match;
                    });
                }

                console.log(`[pixso-io] Page ${i} SVG: ${Math.round(svgString.length / 1024)}KB, ${extractedImages.length} raster XObjects extracted as separate elements`);

                // LAYER ORDER in Pixso: painter's order (first appended = bottommost, last = topmost).
                // Push pure vector SVG first, then extracted raster XObjects on top.
                elements.push({
                    type: "shape",
                    name: `Page ${i} vectors`,
                    x: 0, y: 0,
                    width: pageW,
                    height: pageH,
                    svg: svgString,
                } as any);

                for (let ii = 0; ii < extractedImages.length; ii++) {
                    const ei = extractedImages[ii];
                    elements.push({
                        type: "image",
                        name: `Page ${i} image ${ii + 1}`,
                        x: ei.x / VECTOR_SCALE,
                        y: ei.y / VECTOR_SCALE,
                        width:  ei.w / VECTOR_SCALE,
                        height: ei.h / VECTOR_SCALE,
                        dataUrl: ei.dataUrl,
                        mimeType: "image/png",
                    } as any);
                }

            } catch (err) {
                console.warn(`[pixso-io] Vector curves extraction failed for page ${i}:`, err);
            }

            // ── Optional JPEG background (unshift so it sits at bottommost z-order in Pixso) ──
            if (withBackground) {
                const BG_SCALE = Math.min(2, 4096 / Math.max(pageW, pageH, 1));
                const bgViewport = page.getViewport({ scale: BG_SCALE });
                const bgCanvas = document.createElement("canvas");
                bgCanvas.width  = bgViewport.width;
                bgCanvas.height = bgViewport.height;
                const bgCtx = bgCanvas.getContext("2d")!;
                bgCtx.fillStyle = "#FFFFFF";
                bgCtx.fillRect(0, 0, bgCanvas.width, bgCanvas.height);
                await page.render({ canvasContext: bgCtx, canvas: bgCanvas, viewport: bgViewport }).promise;
                const bgDataUrl = bgCanvas.toDataURL("image/jpeg", 0.93);
                bgCanvas.width = 0; bgCanvas.height = 0;
                elements.unshift({
                    type: "image",
                    name: `Page ${i} background`,
                    x: 0, y: 0,
                    width: pageW,
                    height: pageH,
                    dataUrl: bgDataUrl,
                    mimeType: "image/jpeg",
                } as ImageElement);
            }
        }

        slides.push({
            index: i - 1,
            name: `Page ${i}`,
            width: pageW,
            height: pageH,
            elements,
            background: "#FFFFFF",
        });
    }

    log(`Done: ${slides.length} pages, ${slides.reduce((s, sl) => s + sl.elements.length, 0)} elements`);
    return slides;
}
