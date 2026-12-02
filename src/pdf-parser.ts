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

// Guard CanvasRenderingContext2D once so cached MockPath2D instances inside pdf.js
// never break subsequent native 2D canvas renders (e.g. raster background or mode switch).
let nativeCanvasPatched = false;
const NativePath2D = typeof window !== "undefined" ? (window as any).Path2D : undefined;

function ensureNativeCanvasMockPathCompat(): void {
    if (nativeCanvasPatched || typeof CanvasRenderingContext2D === "undefined" || !NativePath2D) return;
    nativeCanvasPatched = true;
    const toNativePath = (p: any) => {
        if (!p || !Array.isArray(p.__ops)) return p;
        const np = new NativePath2D();
        for (const [op, args] of p.__ops) {
            if (typeof np[op] === "function") {
                try { np[op](...args); } catch { /* ignore */ }
            }
        }
        return np;
    };
    for (const fn of ["fill", "stroke", "clip"] as const) {
        const orig = (CanvasRenderingContext2D.prototype as any)[fn];
        if (typeof orig !== "function") continue;
        (CanvasRenderingContext2D.prototype as any)[fn] = function (...args: any[]) {
            if (args[0] && Array.isArray(args[0].__ops)) {
                args[0] = toNativePath(args[0]);
            }
            return orig.apply(this, args);
        };
    }
}

interface CapturedTextColor {
    x: number;
    y: number;
    color: string;
}

function cssColorToHex(raw: any): string | null {
    if (!raw || typeof raw !== "string") return null;
    const s = raw.trim();
    if (s.startsWith("#")) {
        if (s.length === 4) {
            return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toUpperCase();
        }
        return s.slice(0, 7).toUpperCase();
    }
    const m = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (m) {
        const r = Math.min(255, parseInt(m[1], 10)).toString(16).padStart(2, "0");
        const g = Math.min(255, parseInt(m[2], 10)).toString(16).padStart(2, "0");
        const b = Math.min(255, parseInt(m[3], 10)).toString(16).padStart(2, "0");
        return `#${r}${g}${b}`.toUpperCase();
    }
    return null;
}

function lookupCapturedColor(
    x: number,
    y: number,
    fontSize: number,
    captured: CapturedTextColor[]
): string | null {
    if (!captured.length) return null;
    let bestColor: string | null = null;
    let bestDist = Infinity;
    const maxDist = Math.max(28, fontSize * 2.5);
    for (const c of captured) {
        const dx = c.x - x;
        const dy = c.y - (y + fontSize * 0.8);
        const dist = Math.hypot(dx, dy);
        if (dist < bestDist && dist <= maxDist) {
            bestDist = dist;
            bestColor = c.color;
        }
    }
    return bestColor;
}

async function extractEditableTextElements(
    page: any,
    pageH: number,
    capturedColors: CapturedTextColor[] = []
): Promise<TextElement[]> {
    const textContent = await page.getTextContent();
    const rawItems: any[] = [];

    for (const item of textContent.items) {
        if (!("str" in item)) continue;

        const str = item.str;
        const tx = item.transform;
        const fontSize = Math.round(Math.abs(tx[3]) || Math.abs(tx[0]) || 12);
        const x = Math.round(tx[4]);
        const y = Math.round(pageH - tx[5] - fontSize);
        const w = Math.round(item.width || str.length * fontSize * 0.6);
        const h = Math.round(fontSize * 1.4);

        if (w < 2 || h < 2) continue;

        const colorArr = (item as any).color as [number, number, number] | undefined;
        let color = colorArr
            ? `#${colorArr[0].toString(16).padStart(2, "0")}${colorArr[1].toString(16).padStart(2, "0")}${colorArr[2].toString(16).padStart(2, "0")}`
            : "";
        if (!color) {
            color = lookupCapturedColor(x, y, fontSize, capturedColors) || "#000000";
        }

        let fontFamily: string | undefined = undefined;
        let fontWeight = "400";
        let fontStyle = "normal";
        try {
            const fontObj = await new Promise<any>(resolve => {
                try {
                    if (page.commonObjs.has(item.fontName)) page.commonObjs.get(item.fontName, resolve);
                    else resolve(null);
                } catch (_) { resolve(null); }
            });
            if (fontObj) {
                const rawName: string = fontObj.name || fontObj.fallbackName || fontObj.loadedName || "";
                if (rawName) {
                    const parsed = parseFontInfo(rawName);
                    fontFamily = parsed.family;
                    fontWeight = parsed.weight;
                    fontStyle = parsed.style;
                }
            }
        } catch (_) {}

        rawItems.push({ str, x, y, right: x + w, w, h, fontSize, fontFamily, fontWeight, fontStyle, color });
    }

    rawItems.sort((a, b) => {
        if (Math.abs(a.y - b.y) > Math.min(a.fontSize, b.fontSize) * 0.5) {
            return a.y - b.y;
        }
        return a.x - b.x;
    });

    const mergedItems: typeof rawItems = [];
    let current: any = null;

    for (const item of rawItems) {
        if (!item.str.trim() && !current) continue;

        if (
            current &&
            Math.abs(current.y - item.y) <= current.fontSize * 0.5 &&
            (item.x - current.right) < current.fontSize * 0.8 &&
            current.fontFamily === item.fontFamily &&
            current.fontWeight === item.fontWeight &&
            current.color === item.color
        ) {
            const dx = item.x - current.right;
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

    const out: TextElement[] = [];
    let textIdx = 0;
    for (const m of mergedItems) {
        textIdx++;
        out.push({
            type: "text",
            name: `Text ${textIdx}`,
            x: m.x,
            y: m.y,
            width: Math.max(m.w + 4, 12),
            height: m.h,
            text: m.str,
            fontSize: m.fontSize,
            fontWeight: m.fontWeight ?? "400",
            fontFamily: m.fontFamily,
            bold: parseInt(m.fontWeight || "400", 10) >= 600,
            italic: m.fontStyle === "italic",
            color: m.color,
            align: "left",
        });
    }
    return out;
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
    overlayText: boolean = false,
): Promise<SlideData[]> {
    const log = onProgress || (() => {});
    ensurePdfWorker();
    ensureNativeCanvasMockPathCompat();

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

            if (overlayText) {
                try {
                    const textEls = await extractEditableTextElements(page, pageH);
                    elements.push(...textEls);
                } catch (err) {
                    console.warn(`[pixso-io] Editable text extraction failed for page ${i}:`, err);
                }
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

                // Safe __parseFont override: canvas2svg's built-in regex fails on pdf.js
                // internal font names containing digits/underscores (e.g. '1px "g_d0_f1"').
                (ctx as any).__parseFont = function () {
                    const raw = String(this.font || "12px sans-serif").trim();
                    const m = raw.match(
                        /^(?:(italic|oblique)\s+)?(?:(small-caps)\s+)?(?:(bold|bolder|lighter|[1-9]00)\s+)?([.\d]+(?:px|pt|em|rem|%))(?:\s*\/[^\s]+)?\s+(.+)$/i
                    );
                    return {
                        style: (m && m[1]) || "normal",
                        decoration: this.__fontUnderline === "underline" ? "underline" : ((m && m[2]) || "normal"),
                        weight: (m && m[3]) || "normal",
                        size: (m && m[4]) || "12px",
                        family: m && m[5] ? m[5].replace(/^['"]+|['"]+$/g, "") : "sans-serif",
                        href: this.__fontHref || null,
                    };
                };

                // ── Manual CTM tracking for drawImage & fillText color capture ───────
                let _ctmStack: number[][] = [];
                let _ctm = [1, 0, 0, 1, 0, 0]; // [a, b, c, d, e, f]
                const _C2S_save     = (ctx as any).save.bind(ctx);
                const _C2S_restore  = (ctx as any).restore.bind(ctx);
                const _C2S_xform    = (ctx as any).transform.bind(ctx);
                const _C2S_setxform = (ctx as any).setTransform.bind(ctx);
                const _C2S_translate = (ctx as any).translate.bind(ctx);
                const _C2S_scale     = (ctx as any).scale.bind(ctx);
                const _C2S_rotate    = (ctx as any).rotate.bind(ctx);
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
                (ctx as any).translate = function(tx: number, ty: number) {
                    _multiplyCtm(1, 0, 0, 1, tx, ty);
                    return _C2S_translate(tx, ty);
                };
                (ctx as any).scale = function(sx: number, sy: number) {
                    _multiplyCtm(sx, 0, 0, sy, 0, 0);
                    return _C2S_scale(sx, sy);
                };
                (ctx as any).rotate = function(rad: number) {
                    const cos = Math.cos(rad);
                    const sin = Math.sin(rad);
                    _multiplyCtm(cos, sin, -sin, cos, 0, 0);
                    return _C2S_rotate(rad);
                };
                (ctx as any).getTransform = () => ({ a:_ctm[0], b:_ctm[1], c:_ctm[2], d:_ctm[3], e:_ctm[4], f:_ctm[5] });

                // Suppress per-glyph 1px SVG <text> nodes (which collapse in SVG importers)
                // and instead capture exact fillStyle colors so we overlay clean editable text.
                const capturedTextColors: CapturedTextColor[] = [];
                (ctx as any).fillText = function (_text: string, x = 0, y = 0) {
                    const hex = cssColorToHex((ctx as any).fillStyle);
                    if (hex) {
                        const t = (ctx as any).getTransform();
                        const px = (t.a * x + t.c * y + t.e) / VECTOR_SCALE;
                        const py = (t.b * x + t.d * y + t.f) / VECTOR_SCALE;
                        capturedTextColors.push({ x: px, y: py, color: hex });
                    }
                };
                (ctx as any).strokeText = () => {};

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
                if (!(ctx as any).canvas) {
                    (ctx as any).canvas = { width: svgW, height: svgH, style: {} };
                }
                if (typeof (ctx as any).canvas.getContext !== 'function') {
                    (ctx as any).canvas.getContext = () => ctx;
                }
                const originalPath2D = (window as any).Path2D;
                (window as any).Path2D = MockPath2D;

                try {
                    await page.render({
                        // WORKAROUND: same C2S interface mismatch — cast to any required
                        canvasContext: ctx as any,
                        canvas: (ctx as any).canvas,
                        viewport: renderViewport,
                        background: "rgba(0,0,0,0)",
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

                // Overlay clean grouped editable text layers with exact PDF colors
                try {
                    const textEls = await extractEditableTextElements(page, pageH, capturedTextColors);
                    elements.push(...textEls);
                } catch (textErr) {
                    console.warn(`[pixso-io] Vector mode text extraction failed for page ${i}:`, textErr);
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
