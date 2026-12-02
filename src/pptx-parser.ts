/**
 * pptx-parser.ts — Client-side PPTX parser.
 *
 * Parses .pptx files (OpenXML ZIP) in the browser using JSZip.
 * Extracts slides with shapes, text, images, gradients, shadows, and backgrounds.
 */

import JSZip from "jszip";
import type {
    SlideData, SlideElement, TextElement, TextRun, RectElement, EllipseElement,
    ImageElement, GroupElement, GradientFill, GradientStop, ShadowEffect, GlowEffect
} from "./types";
import { convertMetafileToSvgDataUrl } from "./emf-parser";

// EMU (English Metric Units) → pixels conversion
// 1 inch = 914400 EMU, 1 inch = 96 px (screen)
const EMU_PER_PX = 914400 / 96;

function emuToPx(emu: number): number {
    return Math.round(emu / EMU_PER_PX);
}

// ─── Color Parsing ────────────────────────────────────────

// Default scheme — overwritten by parseThemeColors() from theme1.xml
let SCHEME_COLORS: Record<string, string> = {
    "tx1": "#000000", "tx2": "#333333",
    "bg1": "#FFFFFF", "bg2": "#F2F2F2",
    "dk1": "#000000", "dk2": "#1F1F1F",
    "lt1": "#FFFFFF", "lt2": "#E7E7E7",
    "accent1": "#4472C4", "accent2": "#ED7D31",
    "accent3": "#A5A5A5", "accent4": "#FFC000",
    "accent5": "#5B9BD5", "accent6": "#70AD47",
    "hlink": "#0563C1", "folHlink": "#954F72",
};

/** Parse theme colors from ppt/theme/theme*.xml */
function parseThemeColors(themeXml: Document): Record<string, string> {
    const colors: Record<string, string> = { ...SCHEME_COLORS };
    const clrScheme = themeXml.querySelector("themeElements clrScheme, clrScheme");
    if (!clrScheme) return colors;

    // Map theme element tag names to scheme color keys
    const tagMap: Record<string, string[]> = {
        "dk1": ["dk1", "tx1"],   // dark1 is also text1
        "dk2": ["dk2", "tx2"],   // dark2 is also text2
        "lt1": ["lt1", "bg1"],   // light1 is also bg1
        "lt2": ["lt2", "bg2"],   // light2 is also bg2
        "accent1": ["accent1"],
        "accent2": ["accent2"],
        "accent3": ["accent3"],
        "accent4": ["accent4"],
        "accent5": ["accent5"],
        "accent6": ["accent6"],
        "hlink": ["hlink"],
        "folHlink": ["folHlink"],
    };

    for (const [tag, keys] of Object.entries(tagMap)) {
        const el = clrScheme.querySelector(tag);
        if (!el) continue;
        const srgb = el.querySelector("srgbClr");
        if (srgb) {
            const val = srgb.getAttribute("val");
            if (val) {
                for (const k of keys) colors[k] = `#${val}`;
            }
            continue;
        }
        const sys = el.querySelector("sysClr");
        if (sys) {
            const lastClr = sys.getAttribute("lastClr");
            if (lastClr) {
                for (const k of keys) colors[k] = `#${lastClr}`;
            }
        }
    }
    return colors;
}

/** Convert hex color string to RGB components */
function hexToRgb(hex: string): { r: number; g: number; b: number } {
    const h = hex.replace("#", "");
    return {
        r: parseInt(h.substring(0, 2), 16),
        g: parseInt(h.substring(2, 4), 16),
        b: parseInt(h.substring(4, 6), 16),
    };
}

/** Convert RGB to hex */
function rgbToHex(r: number, g: number, b: number): string {
    const clamp = (v: number) => Math.max(0, Math.min(255, Math.round(v)));
    return `#${clamp(r).toString(16).padStart(2, "0")}${clamp(g).toString(16).padStart(2, "0")}${clamp(b).toString(16).padStart(2, "0")}`;
}

/** Convert RGB to HSL */
function rgbToHsl(r: number, g: number, b: number): { h: number; s: number; l: number } {
    r /= 255; g /= 255; b /= 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b);
    let h = 0, s = 0;
    const l = (max + min) / 2;
    if (max !== min) {
        const d = max - min;
        s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
        else if (max === g) h = ((b - r) / d + 2) / 6;
        else h = ((r - g) / d + 4) / 6;
    }
    return { h, s, l };
}

/** Convert HSL to RGB */
function hslToRgb(h: number, s: number, l: number): { r: number; g: number; b: number } {
    if (s === 0) {
        const v = Math.round(l * 255);
        return { r: v, g: v, b: v };
    }
    const hue2rgb = (p: number, q: number, t: number) => {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        if (t < 1 / 6) return p + (q - p) * 6 * t;
        if (t < 1 / 2) return q;
        if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
        return p;
    };
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    return {
        r: Math.round(hue2rgb(p, q, h + 1 / 3) * 255),
        g: Math.round(hue2rgb(p, q, h) * 255),
        b: Math.round(hue2rgb(p, q, h - 1 / 3) * 255),
    };
}

/** Apply OOXML color modifiers (lumMod, lumOff, tint, shade, satMod) to a color */
function applyColorModifiers(baseHex: string, node: Element): string {
    let { r, g, b } = hexToRgb(baseHex);

    // Tint: blend toward white
    const tintEl = node.querySelector("tint");
    if (tintEl) {
        const tintVal = parseInt(tintEl.getAttribute("val") || "100000", 10) / 100000;
        r = Math.round(r * tintVal + 255 * (1 - tintVal));
        g = Math.round(g * tintVal + 255 * (1 - tintVal));
        b = Math.round(b * tintVal + 255 * (1 - tintVal));
    }

    // Shade: blend toward black
    const shadeEl = node.querySelector("shade");
    if (shadeEl) {
        const shadeVal = parseInt(shadeEl.getAttribute("val") || "100000", 10) / 100000;
        r = Math.round(r * shadeVal);
        g = Math.round(g * shadeVal);
        b = Math.round(b * shadeVal);
    }

    // LumMod/LumOff: luminance modification
    const lumModEl = node.querySelector("lumMod");
    const lumOffEl = node.querySelector("lumOff");
    if (lumModEl || lumOffEl) {
        const lumMod = lumModEl ? parseInt(lumModEl.getAttribute("val") || "100000", 10) / 100000 : 1;
        const lumOff = lumOffEl ? parseInt(lumOffEl.getAttribute("val") || "0", 10) / 100000 : 0;
        let { h, s, l } = rgbToHsl(r, g, b);
        l = Math.min(1, Math.max(0, l * lumMod + lumOff));
        const rgb = hslToRgb(h, s, l);
        r = rgb.r; g = rgb.g; b = rgb.b;
    }

    // SatMod: saturation modification
    const satModEl = node.querySelector("satMod");
    if (satModEl) {
        const satMod = parseInt(satModEl.getAttribute("val") || "100000", 10) / 100000;
        let { h, s, l } = rgbToHsl(r, g, b);
        s = Math.min(1, Math.max(0, s * satMod));
        const rgb = hslToRgb(h, s, l);
        r = rgb.r; g = rgb.g; b = rgb.b;
    }

    return rgbToHex(r, g, b);
}

function parseColor(node: Element | null, currentColors: Record<string, string>, defaultColor = "#333333"): string {
    if (!node) return defaultColor;

    const prst = node.querySelector("prstClr");
    if (prst) {
        const val = prst.getAttribute("val");
        if (val === "white") return "#FFFFFF";
        if (val === "black") return "#000000";
        // Can add more preset colors if needed, but white and black are the most common
    }

    const srgb = node.querySelector("srgbClr");
    if (srgb) {
        const val = srgb.getAttribute("val");
        if (!val) return defaultColor;
        const baseColor = `#${val}`;
        if (srgb.children.length > 0) return applyColorModifiers(baseColor, srgb);
        return baseColor;
    }

    const scheme = node.querySelector("schemeClr");
    if (scheme) {
        const val = scheme.getAttribute("val") || "";
        const baseColor = currentColors[val] || defaultColor;
        if (scheme.children.length > 0) return applyColorModifiers(baseColor, scheme);
        return baseColor;
    }

    return defaultColor;
}

/** Parse alpha from color node (0-1) */
function parseAlpha(node: Element | null): number {
    if (!node) return 1;
    const clr = node.querySelector("srgbClr, schemeClr, prstClr");
    if (!clr) return 1;
    const alpha = clr.querySelector("alpha");
    if (!alpha) return 1;
    const val = alpha.getAttribute("val");
    if (!val) return 1;
    return parseInt(val, 10) / 100000; // val is in 100000ths
}

// ─── Gradient Parsing ─────────────────────────────────────

function parseGradientFill(gradFill: Element, currentColors: Record<string, string>): GradientFill | undefined {
    const gsLst = gradFill.querySelector("gsLst");
    if (!gsLst) return undefined;

    const stops: GradientStop[] = [];
    const gsEls = gsLst.querySelectorAll("gs");
    for (const gs of gsEls) {
        const pos = parseInt(gs.getAttribute("pos") || "0", 10) / 1000; // pos is in 1000ths of percent
        const color = parseColor(gs, currentColors);
        const opacity = parseAlpha(gs);
        stops.push({ color, position: pos, opacity });
    }

    if (stops.length < 2) return undefined;

    // Determine type
    const lin = gradFill.querySelector("lin");
    if (lin) {
        const ang = parseInt(lin.getAttribute("ang") || "0", 10) / 60000; // 60000ths of degree
        return { type: "linear", angle: ang, stops };
    }

    // Path (radial)
    const path = gradFill.querySelector("path");
    if (path) {
        return { type: "radial", stops };
    }

    return { type: "linear", angle: 0, stops };
}

// ─── Custom Geometry → SVG ────────────────────────────────

function custGeomToSvgPath(custGeom: Element, widthPx: number, heightPx: number, offsetX: number = 0, offsetY: number = 0): string | null {
    const pathLst = custGeom.querySelector("pathLst");
    if (!pathLst) return null;

    const paths: string[] = [];
    for (const pathEl of pathLst.querySelectorAll("path")) {
        const pw = parseInt(pathEl.getAttribute("w") || "1", 10) || 1;
        const ph = parseInt(pathEl.getAttribute("h") || "1", 10) || 1;
        const sx = widthPx / pw;
        const sy = heightPx / ph;

        const cmds: string[] = [];
        for (const cmd of pathEl.children) {
            const tag = cmd.localName || cmd.tagName.replace(/.*:/, "");
            const pts = cmd.querySelectorAll("pt");

            switch (tag) {
                case "moveTo":
                    if (pts.length >= 1) {
                        const px = parseFloat(pts[0].getAttribute("x") || "0") * sx + offsetX;
                        const py = parseFloat(pts[0].getAttribute("y") || "0") * sy + offsetY;
                        cmds.push(`M${px.toFixed(1)},${py.toFixed(1)}`);
                    }
                    break;
                case "lnTo":
                    if (pts.length >= 1) {
                        const px = parseFloat(pts[0].getAttribute("x") || "0") * sx + offsetX;
                        const py = parseFloat(pts[0].getAttribute("y") || "0") * sy + offsetY;
                        cmds.push(`L${px.toFixed(1)},${py.toFixed(1)}`);
                    }
                    break;
                case "cubicBezTo":
                    if (pts.length >= 3) {
                        const p1x = parseFloat(pts[0].getAttribute("x") || "0") * sx + offsetX;
                        const p1y = parseFloat(pts[0].getAttribute("y") || "0") * sy + offsetY;
                        const p2x = parseFloat(pts[1].getAttribute("x") || "0") * sx + offsetX;
                        const p2y = parseFloat(pts[1].getAttribute("y") || "0") * sy + offsetY;
                        const p3x = parseFloat(pts[2].getAttribute("x") || "0") * sx + offsetX;
                        const p3y = parseFloat(pts[2].getAttribute("y") || "0") * sy + offsetY;
                        cmds.push(`C${p1x.toFixed(1)},${p1y.toFixed(1)} ${p2x.toFixed(1)},${p2y.toFixed(1)} ${p3x.toFixed(1)},${p3y.toFixed(1)}`);
                    }
                    break;
                case "quadBezTo":
                    if (pts.length >= 2) {
                        const qx1 = parseFloat(pts[0].getAttribute("x") || "0") * sx + offsetX;
                        const qy1 = parseFloat(pts[0].getAttribute("y") || "0") * sy + offsetY;
                        const qx2 = parseFloat(pts[1].getAttribute("x") || "0") * sx + offsetX;
                        const qy2 = parseFloat(pts[1].getAttribute("y") || "0") * sy + offsetY;
                        cmds.push(`Q${qx1.toFixed(1)},${qy1.toFixed(1)} ${qx2.toFixed(1)},${qy2.toFixed(1)}`);
                    }
                    break;
                case "arcTo":
                    // Simplified: treat as line to the end point
                    break;
                case "close":
                    cmds.push("Z");
                    break;
            }
        }
        if (cmds.length > 0) paths.push(cmds.join(" "));
    }

    return paths.length > 0 ? paths.join(" ") : null;
}

// ─── Shadow Parsing ───────────────────────────────────────

function parseShadow(effectLst: Element | null, currentColors: Record<string, string>): ShadowEffect | undefined {
    if (!effectLst) return undefined;

    const outerShdw = effectLst.querySelector("outerShdw");
    if (!outerShdw) return undefined;

    const blurRad = parseInt(outerShdw.getAttribute("blurRad") || "0", 10);
    const dist = parseInt(outerShdw.getAttribute("dist") || "0", 10);
    const dir = parseInt(outerShdw.getAttribute("dir") || "0", 10);

    const color = parseColor(outerShdw, currentColors, "#000000");
    const opacity = parseAlpha(outerShdw);

    // dir is in 60000ths of degree; convert to radians for offset calculation
    const angleDeg = dir / 60000;
    const angleRad = (angleDeg * Math.PI) / 180;
    const distPx = emuToPx(dist);

    return {
        color,
        opacity,
        blurRadius: emuToPx(blurRad),
        offsetX: Math.round(distPx * Math.cos(angleRad)),
        offsetY: Math.round(distPx * Math.sin(angleRad)),
    };
}

function parseGlow(effectLst: Element | null, currentColors: Record<string, string>): GlowEffect | undefined {
    if (!effectLst) return undefined;

    const glow = effectLst.querySelector("glow");
    if (!glow) return undefined;

    const rad = parseInt(glow.getAttribute("rad") || "0", 10);
    const color = parseColor(glow, currentColors, "#FFFFFF");
    const opacity = parseAlpha(glow);

    return {
        color,
        opacity,
        radius: emuToPx(rad),
    };
}

// ─── Text Parsing ─────────────────────────────────────────

function parseFontSize(val: string | null): number {
    if (!val) return 14;
    const hundredths = parseInt(val, 10);
    if (isNaN(hundredths)) return 14;
    return Math.round((hundredths / 100) * 1.333);
}

function extractText(txBody: Element, currentColors: Record<string, string>, usedFonts?: Set<string>): {
    text: string; runs: TextRun[]; fontSize: number; fontWeight: string;
    fontFamily?: string; color: string; italic: boolean;
    align: "left" | "center" | "right"
} {
    const paragraphs: string[] = [];
    const richRuns: TextRun[] = [];
    let fontSize = 14;
    let fontWeight = "400";
    let fontFamily: string | undefined;
    let color = "#333333";
    let italic = false;
    let align: "left" | "center" | "right" = "left";
    let styleSet = false; // Use first run's style as dominant

    const pEls = txBody.querySelectorAll("p");
    for (const p of pEls) {
        let paraDefFontSize = fontSize;
        const pPr = p.querySelector("pPr");
        if (pPr) {
            const algn = pPr.getAttribute("algn");
            if (algn === "ctr") align = "center";
            else if (algn === "r") align = "right";

            // Default font size from paragraph properties
            const defRPr = pPr.querySelector("defRPr");
            if (defRPr) {
                const sz = defRPr.getAttribute("sz");
                if (sz) {
                    paraDefFontSize = parseFontSize(sz);
                    if (!styleSet) fontSize = paraDefFontSize;
                }
            }
        }

        const runs = p.querySelectorAll("r");
        const parts: string[] = [];
        const paraRuns: TextRun[] = [];
        for (const r of runs) {
            const t = r.querySelector("t");
            const rText = t?.textContent ?? "";
            if (rText) parts.push(rText);

            let runSize = paraDefFontSize;
            let runBold = false;
            let runItalic = false;
            let runUnderline = false;
            let runFamily = fontFamily;
            let runColor = color;

            const rPr = r.querySelector("rPr");
            if (rPr) {
                const sz = rPr.getAttribute("sz");
                if (sz) {
                    runSize = parseFontSize(sz);
                    if (!styleSet) fontSize = runSize;
                }

                const b = rPr.getAttribute("b");
                if (b === "1" || b === "true") {
                    runBold = true;
                    if (!styleSet) fontWeight = "700";
                }

                const i = rPr.getAttribute("i");
                if (i === "1" || i === "true") {
                    runItalic = true;
                    if (!styleSet) italic = true;
                }

                const u = rPr.getAttribute("u");
                if (u && u !== "none") {
                    runUnderline = true;
                }

                // Font family
                const latin = rPr.querySelector("latin");
                if (latin) {
                    const typeface = latin.getAttribute("typeface");
                    if (typeface && typeface !== "+mj-lt" && typeface !== "+mn-lt") {
                        runFamily = typeface;
                        if (!styleSet) fontFamily = typeface;
                        if (usedFonts) usedFonts.add(typeface);
                    }
                }

                const solidFill = rPr.querySelector("solidFill");
                if (solidFill) {
                    runColor = parseColor(solidFill, currentColors);
                    if (!styleSet) color = runColor;
                }

                if (rText.trim()) styleSet = true;
            }

            if (rText) {
                paraRuns.push({
                    text: rText,
                    fontSize: runSize,
                    fontFamily: runFamily,
                    bold: runBold,
                    italic: runItalic,
                    underline: runUnderline,
                    color: runColor,
                });
            }
        }
        if (parts.length > 0) {
            if (paragraphs.length > 0 && richRuns.length > 0) {
                richRuns.push({ text: "\n" });
            }
            paragraphs.push(parts.join(""));
            richRuns.push(...paraRuns);
        }
    }

    return { text: paragraphs.join("\n"), runs: richRuns, fontSize, fontWeight, fontFamily, color, italic, align };
}

// ─── Transform Parsing ────────────────────────────────────

function parseTransform(spPr: Element): { x: number; y: number; w: number; h: number; rotation: number } {
    let x = 0, y = 0, w = 100, h = 100, rotation = 0;

    const xfrm = spPr.querySelector("xfrm");
    if (xfrm) {
        const rot = xfrm.getAttribute("rot");
        if (rot) rotation = parseInt(rot, 10) / 60000;

        const off = xfrm.querySelector("off");
        if (off) {
            x = emuToPx(parseInt(off.getAttribute("x") || "0", 10));
            y = emuToPx(parseInt(off.getAttribute("y") || "0", 10));
        }

        const ext = xfrm.querySelector("ext");
        if (ext) {
            w = emuToPx(parseInt(ext.getAttribute("cx") || "0", 10));
            h = emuToPx(parseInt(ext.getAttribute("cy") || "0", 10));
        }
    }

    return { x, y, w, h, rotation };
}

// ─── Background Parsing ───────────────────────────────────

function parseBackground(
    slideXml: Document,
    currentColors: Record<string, string>,
    slideRelMap?: Map<string, string>,
    mediaCache?: Map<string, string>
): { color?: string; gradient?: GradientFill; image?: string } {
    const bg = slideXml.querySelector("bg");
    if (!bg) return {};

    const bgPr = bg.querySelector("bgPr");
    if (bgPr) {
        // solidFill
        const solid = bgPr.querySelector("solidFill");
        if (solid) return { color: parseColor(solid, currentColors) };

        // gradFill
        const gradFill = bgPr.querySelector("gradFill");
        if (gradFill) {
            const gradient = parseGradientFill(gradFill, currentColors);
            if (gradient) return { gradient };
        }

        // blipFill — image background
        const blip = bgPr.querySelector("blipFill blip");
        if (blip && slideRelMap && mediaCache) {
            const rEmbed = blip.getAttributeNS(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed"
            ) || blip.getAttribute("r:embed") || "";
            const mediaRef = slideRelMap.get(rEmbed);
            if (mediaRef) {
                const dataUrl = mediaCache.get(mediaRef);
                if (dataUrl) return { image: dataUrl };
            }
        }
    }

    // bgRef — may contain srgbClr OR schemeClr
    const bgRef = bg.querySelector("bgRef");
    if (bgRef) {
        const color = parseColor(bgRef, currentColors);
        if (color && color !== "#333333") return { color };
    }

    return {};
}

// ─── Shape Type Detection ─────────────────────────────────

function getShapeType(spPr: Element): "rect" | "ellipse" | "custom" {
    const prstGeom = spPr.querySelector("prstGeom");
    if (prstGeom) {
        const prst = prstGeom.getAttribute("prst") || "";
        if (prst === "ellipse" || prst === "oval") return "ellipse";
        if (prst === "rect" || prst === "roundRect" || prst === "snip1Rect" || prst === "snip2SameRect") return "rect";
    }
    // Custom geometry → treat as rect
    const custGeom = spPr.querySelector("custGeom");
    if (custGeom) return "custom";
    return "rect";
}

function getCornerRadius(spPr: Element): number | undefined {
    const prstGeom = spPr.querySelector("prstGeom");
    if (!prstGeom) return undefined;
    const prst = prstGeom.getAttribute("prst");
    if (prst !== "roundRect") return undefined;
    // OOXML doesn't store roundRect radius in prstGeom avLst consistently;
    // default is ~1/6 of smallest side
    const avLst = prstGeom.querySelector("avLst gd");
    if (avLst) {
        const fmla = avLst.getAttribute("fmla");
        if (fmla) {
            const match = fmla.match(/val\s+(\d+)/);
            if (match) return emuToPx(parseInt(match[1], 10));
        }
    }
    return 8; // reasonable default
}

// ─── Fill Parsing ─────────────────────────────────────────

interface FillResult {
    fill?: string;
    gradient?: GradientFill;
    opacity?: number;
    noFill?: boolean;
    grpFill?: boolean;
}

function parseFill(spPr: Element, currentColors: Record<string, string>): FillResult {
    // Check direct children of spPr only (not nested in ln)
    for (const child of spPr.children) {
        const tag = child.localName || child.tagName.replace(/.*:/, "");

        if (tag === "noFill") {
            return { noFill: true };
        }
        if (tag === "grpFill") {
            return { grpFill: true };
        }
        if (tag === "solidFill") {
            const fill = parseColor(child as Element, currentColors);
            const opacity = parseAlpha(child as Element);
            return { fill, opacity: opacity < 1 ? opacity : undefined };
        }
        if (tag === "gradFill") {
            const gradient = parseGradientFill(child as Element, currentColors);
            if (gradient) return { gradient };
        }
    }

    return {};
}

// ─── Stroke Parsing ───────────────────────────────────────

function parseStroke(spPr: Element, currentColors: Record<string, string>): { stroke?: string; strokeWidth?: number } {
    const ln = spPr.querySelector("ln");
    if (!ln) return {};

    const width = parseInt(ln.getAttribute("w") || "0", 10);
    if (width === 0) return {};

    const solidFill = ln.querySelector("solidFill");
    const color = solidFill ? parseColor(solidFill, currentColors) : "#000000";

    return { stroke: color, strokeWidth: emuToPx(width) || 1 };
}

// ─── Main Parser ──────────────────────────────────────────

export async function parsePptx(buffer: ArrayBuffer, onProgress?: (msg: string) => void): Promise<{ slides: SlideData[]; fonts: string[] }> {
    const log = onProgress || (() => {});

    log("Unpacking PPTX…");
    const data = new Uint8Array(buffer);

    if (data.length < 4 || data[0] !== 0x50 || data[1] !== 0x4B) {
        if (data[0] === 0xD0 && data[1] === 0xCF && data[2] === 0x11 && data[3] === 0xE0) {
            throw new Error("File is password-protected. Remove the password in PowerPoint first, then re-export.");
        }
        throw new Error("File is not a valid ZIP/PPTX (wrong magic bytes)");
    }

    const zip = await JSZip.loadAsync(data);

    // Load theme colors from theme1.xml
    let currentColors = { ...SCHEME_COLORS };
    try {
        const themeFile = zip.file("ppt/theme/theme1.xml");
        if (themeFile) {
            const themeXml = new DOMParser().parseFromString(await themeFile.async("string"), "application/xml");
            currentColors = parseThemeColors(themeXml);
            log("Theme colors loaded");
        }
    } catch (_) { log("Theme colors: using defaults"); }

    // Track used fonts for reporting
    const usedFonts = new Set<string>();

    const presFile = zip.file("ppt/presentation.xml");
    if (!presFile) throw new Error("Invalid PPTX: no presentation.xml");
    const presXml = new DOMParser().parseFromString(await presFile.async("string"), "application/xml");

    const slideSize = presXml.querySelector("sldSz");
    const defaultW = slideSize ? emuToPx(parseInt(slideSize.getAttribute("cx") || "9144000", 10)) : 960;
    const defaultH = slideSize ? emuToPx(parseInt(slideSize.getAttribute("cy") || "6858000", 10)) : 540;

    // Build relationship map
    const relsFile = zip.file("ppt/_rels/presentation.xml.rels");
    const relMap = new Map<string, string>();
    if (relsFile) {
        const relsXml = new DOMParser().parseFromString(await relsFile.async("string"), "application/xml");
        for (const rel of relsXml.querySelectorAll("Relationship")) {
            relMap.set(rel.getAttribute("Id") || "", rel.getAttribute("Target") || "");
        }
    }

    // Get slide order
    const slideIds = presXml.querySelectorAll("sldIdLst sldId");
    const slideTargets: string[] = [];
    for (const sid of slideIds) {
        const rId = sid.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")
            || sid.getAttribute("r:id") || "";
        const target = relMap.get(rId);
        if (target) slideTargets.push(target.replace(/^\.\//, ""));
    }

    if (slideTargets.length === 0) {
        const slideFiles = Object.keys(zip.files)
            .filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f))
            .sort((a, b) => {
                const na = parseInt(a.match(/slide(\d+)/)?.[1] || "0");
                const nb = parseInt(b.match(/slide(\d+)/)?.[1] || "0");
                return na - nb;
            });
        slideTargets.push(...slideFiles.map(f => f.replace("ppt/", "")));
    }

    log(`Found ${slideTargets.length} slides`);

    // Preload media — support all raster formats browsers can handle + TIFF/WDP as best-effort
    const mediaCache = new Map<string, string>();
    const supportedExts = new Set(["png", "jpg", "jpeg", "gif", "svg", "webp", "bmp", "tiff", "tif", "wdp", "emf", "wmf"]);
    const skippedFormats: Record<string, number> = {};
    const mediaFiles = Object.keys(zip.files).filter(f => f.startsWith("ppt/media/"));
    for (const mf of mediaFiles) {
        try {
            const ext = mf.split(".").pop()?.toLowerCase() || "";
            if (!supportedExts.has(ext)) {
                skippedFormats[ext] = (skippedFormats[ext] || 0) + 1;
                continue;
            }

            if (ext === "emf" || ext === "wmf") {
                const buffer = await zip.file(mf)!.async("arraybuffer");
                const svgDataUrl = await convertMetafileToSvgDataUrl(buffer, ext as "emf"|"wmf");
                if (svgDataUrl) {
                    mediaCache.set(mf.replace("ppt/", ""), svgDataUrl);
                } else {
                    skippedFormats[ext] = (skippedFormats[ext] || 0) + 1;
                }
            } else {
                const data = await zip.file(mf)!.async("base64");
                const mimeMap: Record<string, string> = {
                    png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg",
                    gif: "image/gif", svg: "image/svg+xml", bmp: "image/bmp",
                    webp: "image/webp", tiff: "image/tiff", tif: "image/tiff",
                    wdp: "image/vnd.ms-photo",
                };
                mediaCache.set(mf.replace("ppt/", ""), `data:${mimeMap[ext] || "image/png"};base64,${data}`);
            }
        } catch (_) { }
    }
    // Log skipped formats summary
    for (const [ext, count] of Object.entries(skippedFormats)) {
        log(`⚠ Skipped ${count} .${ext} files (unsupported format)`);
    }

    const slides: SlideData[] = [];

    for (let i = 0; i < slideTargets.length; i++) {
        const target = slideTargets[i];
        const slidePath = target.startsWith("ppt/") ? target : `ppt/${target}`;
        const file = zip.file(slidePath);
        if (!file) { log(`Skip: ${slidePath} not found`); continue; }

        log(`Parsing slide ${i + 1}/${slideTargets.length}…`);
        const xml = new DOMParser().parseFromString(await file.async("string"), "application/xml");

        // Slide relationships (must be built BEFORE parseBackground for blipFill)
        const slideRelsPath = slidePath.replace("slides/", "slides/_rels/") + ".rels";
        const slideRelsFile = zip.file(slideRelsPath);
        const slideRelMap = new Map<string, string>();
        let layoutPath = "";
        if (slideRelsFile) {
            const srXml = new DOMParser().parseFromString(await slideRelsFile.async("string"), "application/xml");
            for (const rel of srXml.querySelectorAll("Relationship")) {
                const rId = rel.getAttribute("Id") || "";
                const target = (rel.getAttribute("Target") || "").replace(/^\.\.\//, "");
                slideRelMap.set(rId, target);
                // Find slideLayout relationship
                const rType = rel.getAttribute("Type") || "";
                if (rType.includes("slideLayout")) {
                    layoutPath = target.startsWith("ppt/") ? target : `ppt/${target}`;
                }
            }
        }

        // 1. Build color resolution chain and background inheritance
        let slideColors = { ...currentColors };
        let layoutXml: Document | null = null;
        let masterXml: Document | null = null;
        let layoutRelMap = new Map<string, string>();
        let masterRelMap = new Map<string, string>();
        let masterPath = "";

        if (layoutPath) {
            try {
                const layoutFile = zip.file(layoutPath);
                if (layoutFile) {
                    layoutXml = new DOMParser().parseFromString(await layoutFile.async("string"), "application/xml");
                    const layoutRelsPath = layoutPath.replace("slideLayouts/", "slideLayouts/_rels/") + ".rels";
                    const layoutRelsFile = zip.file(layoutRelsPath);
                    if (layoutRelsFile) {
                        const lrXml = new DOMParser().parseFromString(await layoutRelsFile.async("string"), "application/xml");
                        for (const rel of lrXml.querySelectorAll("Relationship")) {
                            const rId = rel.getAttribute("Id") || "";
                            const tgt = (rel.getAttribute("Target") || "").replace(/^\.\.\//, "");
                            layoutRelMap.set(rId, tgt);
                            if ((rel.getAttribute("Type") || "").includes("slideMaster")) {
                                masterPath = tgt.startsWith("ppt/") ? tgt : `ppt/${tgt}`;
                            }
                        }
                    }
                }
            } catch (e) { log(`Layout parsing failed for slide ${i + 1}: ${e}`); }
        }

        if (masterPath) {
            try {
                const masterFile = zip.file(masterPath);
                if (masterFile) {
                    masterXml = new DOMParser().parseFromString(await masterFile.async("string"), "application/xml");
                    const masterRelsPath = masterPath.replace("slideMasters/", "slideMasters/_rels/") + ".rels";
                    const masterRelsFile = zip.file(masterRelsPath);
                    if (masterRelsFile) {
                        const mrXml = new DOMParser().parseFromString(await masterRelsFile.async("string"), "application/xml");
                        for (const rel of mrXml.querySelectorAll("Relationship")) {
                            const rId = rel.getAttribute("Id") || "";
                            const tgt = (rel.getAttribute("Target") || "").replace(/^\.\.\//, "");
                            masterRelMap.set(rId, tgt);
                            if ((rel.getAttribute("Type") || "").includes("theme")) {
                                const themePath = tgt.startsWith("ppt/") ? tgt : `ppt/theme/${tgt.split("/").pop()}`;
                                const themeFile = zip.file(themePath);
                                if (themeFile) {
                                    const themeXml = new DOMParser().parseFromString(await themeFile.async("string"), "application/xml");
                                    slideColors = parseThemeColors(themeXml);
                                }
                            }
                        }
                    }

                    // Parse master clrMap
                    const clrMap = masterXml.querySelector("clrMap");
                    if (clrMap) {
                        const resolvedColors = { ...slideColors };
                        for (const attr of Array.from(clrMap.attributes)) {
                            if (slideColors[attr.value]) {
                                resolvedColors[attr.name] = slideColors[attr.value];
                            }
                        }
                        slideColors = resolvedColors;
                    }
                }
            } catch (e) { log(`Master parsing failed for slide ${i + 1}: ${e}`); }
        }

        if (layoutXml) {
            // Parse layout clrMapOvr
            const clrMapOvr = layoutXml.querySelector("clrMapOvr overrideClrMapping");
            if (clrMapOvr) {
                const resolvedColors = { ...slideColors };
                for (const attr of Array.from(clrMapOvr.attributes)) {
                    if (slideColors[attr.value]) {
                        resolvedColors[attr.name] = slideColors[attr.value];
                    }
                }
                slideColors = resolvedColors;
            }
        }

        let bg = parseBackground(xml, slideColors, slideRelMap, mediaCache);

        // Inherit background from slideLayout → slideMaster if slide has none
        if (!bg.color && !bg.gradient && !bg.image && layoutXml) {
            bg = parseBackground(layoutXml, slideColors, layoutRelMap, mediaCache);
            if (!bg.color && !bg.gradient && !bg.image && masterXml) {
                bg = parseBackground(masterXml, slideColors, masterRelMap, mediaCache);
            }
        }

        const elements: SlideElement[] = [];

        // ─── Helper: parse a single sp element ──────────────
        function parseShapeElement(sp: Element, parentGroupFill?: string): SlideElement[] {
            const result: SlideElement[] = [];
            const spPr = sp.querySelector("spPr");
            if (!spPr) return result;

            const { x, y, w, h, rotation } = parseTransform(spPr);
            const shapeType = getShapeType(spPr);
            let fillResult = parseFill(spPr, slideColors);
            let strokeProps = parseStroke(spPr, slideColors);
            
            // P5: Fallback to theme format <style> if no explicit fill or stroke is defined
            const styleOuter = sp.querySelector("style");
            if (styleOuter) {
                if (!fillResult.fill && !fillResult.gradient && !fillResult.noFill && !fillResult.grpFill) {
                    const fillRef = styleOuter.querySelector("fillRef");
                    if (fillRef) {
                        const idx = fillRef.getAttribute("idx");
                        if (idx === "0" || idx === "000") {
                            fillResult.noFill = true;
                        } else {
                            const sc = fillRef.querySelector("schemeClr, srgbClr");
                            if (sc) {
                                fillResult.fill = parseColor(sc, slideColors);
                            }
                        }
                    }
                }
                
                if (!strokeProps.stroke) {
                    const lnRef = styleOuter.querySelector("lnRef");
                    if (lnRef) {
                        const sc = lnRef.querySelector("schemeClr, srgbClr");
                        if (sc) {
                            strokeProps.stroke = parseColor(sc, slideColors);
                            strokeProps.strokeWidth = strokeProps.strokeWidth || 1;
                        }
                    }
                }
            }
            
            const { stroke, strokeWidth } = strokeProps;
            const shadow = parseShadow(spPr.querySelector("effectLst"), slideColors);
            const glow = parseGlow(spPr.querySelector("effectLst"), slideColors);
            const cornerRadius = getCornerRadius(spPr);
            const nvSpPr = sp.querySelector("nvSpPr cNvPr");
            const shapeName = nvSpPr?.getAttribute("name") || "Shape";

            // Resolve grpFill → use parent group's fill
            let fill = fillResult.fill;
            let gradient = fillResult.gradient;
            let opacity = fillResult.opacity;
            if (fillResult.grpFill && parentGroupFill) {
                fill = parentGroupFill;
            }

            // noFill → skip shape creation (but NOT text)
            const isNoFill = fillResult.noFill === true && !fillResult.grpFill;
            const hasFill = !!fill || !!gradient;
            const hasStroke = !!stroke && !!strokeWidth;
            const custGeom = spPr.querySelector("custGeom");

            // Custom geometry → SVG shape
            if (custGeom && w > 2 && h > 2 && !isNoFill) {
                const pathD = custGeomToSvgPath(custGeom, w, h);
                if (pathD) {
                    const fillAttr = fill ? `fill="${fill}"` : (gradient ? 'fill="#888888"' : 'fill="none"');
                    const strokeAttr = stroke && strokeWidth ? `stroke="${stroke}" stroke-width="${strokeWidth}"` : 'stroke="none"';
                    const opAttr = opacity !== undefined && opacity < 1 ? `opacity="${opacity}"` : '';
                    const svgStr = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><path d="${pathD}" ${fillAttr} ${strokeAttr} ${opAttr}/></svg>`;
                    result.push({
                        type: "shape",
                        name: shapeName,
                        x, y, width: w, height: h,
                        svg: svgStr,
                        fill, gradient, stroke, strokeWidth,
                        opacity, glow,
                        rotation: rotation || undefined,
                        shadow,
                    } as any);
                }
            } else if (custGeom && w > 2 && h > 2 && isNoFill && hasStroke) {
                // noFill but HAS stroke → create stroke-only SVG (with optional glow)
                const pathD = custGeomToSvgPath(custGeom, w, h);
                if (pathD) {
                    // Add extra padding for glow effect to avoid clipping
                    const glowPad = glow ? glow.radius * 2 : 0;
                    const svgW = w + glowPad * 2;
                    const svgH = h + glowPad * 2;
                    let filterDef = '';
                    let filterAttr = '';
                    if (glow) {
                        const hexClr = glow.color.replace('#', '');
                        const r = parseInt(hexClr.substring(0,2), 16) / 255;
                        const g = parseInt(hexClr.substring(2,4), 16) / 255;
                        const b = parseInt(hexClr.substring(4,6), 16) / 255;
                        filterDef = `<defs><filter id="glow" x="-50%" y="-50%" width="200%" height="200%">` +
                            `<feGaussianBlur in="SourceGraphic" stdDeviation="${glow.radius * 0.5}" result="blur"/>` +
                            `<feColorMatrix in="blur" type="matrix" values="${r} 0 0 0 0  0 ${g} 0 0 0  0 0 ${b} 0 0  0 0 0 ${glow.opacity} 0" result="glowColor"/>` +
                            `<feMerge><feMergeNode in="glowColor"/><feMergeNode in="SourceGraphic"/></feMerge>` +
                            `</filter></defs>`;
                        filterAttr = ' filter="url(#glow)"';
                    }
                    const transform = glowPad > 0 ? ` transform="translate(${glowPad},${glowPad})"` : '';
                    const svgStr = `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}">${filterDef}<path d="${pathD}" fill="none" stroke="${stroke}" stroke-width="${strokeWidth}"${filterAttr}${transform} /></svg>`;
                    result.push({
                        type: "shape",
                        name: shapeName,
                        x: x - glowPad, y: y - glowPad, width: svgW, height: svgH,
                        svg: svgStr,
                        noFill: true, stroke, strokeWidth,
                        glow,
                        rotation: rotation || undefined,
                        shadow,
                    } as any);
                }
            } else if (!isNoFill && (hasFill || hasStroke) && w > 2 && h > 2) {
                // Preset geometry shapes
                if (shapeType === "ellipse") {
                    result.push({
                        type: "ellipse",
                        name: shapeName,
                        x, y, width: w, height: h,
                        fill, gradient, stroke, strokeWidth,
                        rotation: rotation || undefined, opacity, shadow,
                    } as EllipseElement);
                } else {
                    result.push({
                        type: "rect",
                        name: shapeName,
                        x, y, width: w, height: h,
                        fill, gradient, cornerRadius, stroke, strokeWidth,
                        rotation: rotation || undefined, opacity, shadow,
                    } as RectElement);
                }
            }
            // If isNoFill && !hasStroke → skip shape entirely (no visual output)

            // Text content — always parse regardless of noFill
            const txBody = sp.querySelector("txBody");
            if (txBody && txBody.querySelector("r")) {
                const textData = extractText(txBody, slideColors, usedFonts);
                if (textData.text.trim()) {
                    // Apply bodyPr padding
                    const bodyPr = txBody.querySelector("bodyPr");
                    let textX = x, textY = y, textW = w, textH = h;
                    if (bodyPr) {
                        const lIns = parseInt(bodyPr.getAttribute("lIns") || "91440", 10);
                        const tIns = parseInt(bodyPr.getAttribute("tIns") || "45720", 10);
                        const rIns = parseInt(bodyPr.getAttribute("rIns") || "91440", 10);
                        const bIns = parseInt(bodyPr.getAttribute("bIns") || "45720", 10);
                        const pl = emuToPx(lIns);
                        const pt = emuToPx(tIns);
                        const pr = emuToPx(rIns);
                        const pb = emuToPx(bIns);
                        textX = x + pl;
                        textY = y + pt;
                        textW = Math.max(10, w - pl - pr);
                        textH = Math.max(10, h - pt - pb);
                    }

                        let finalTxt = textData.text;
                        const phType = sp.querySelector("nvSpPr ph")?.getAttribute("type");
                        if (phType === "sldNum" || finalTxt.includes("‹#›") || finalTxt.includes("<#>")) {
                            finalTxt = finalTxt.replace(/‹#›/g, (i + 1).toString())
                                               .replace(/<#>/g, (i + 1).toString());
                            // If it's a slide number placeholder but the text extracted is empty or missing the literal, we force it.
                            if (phType === "sldNum" && (finalTxt.trim() === "" || finalTxt === "‹#›" || finalTxt === "<#>")) {
                                finalTxt = (i + 1).toString();
                            }
                        }

                        result.push({
                            type: "text",
                            name: `Text: ${shapeName}`,
                            x: textX, y: textY, width: textW, height: textH,
                            text: finalTxt,
                            runs: finalTxt === textData.text && textData.runs.length > 1 ? textData.runs : undefined,
                            fontSize: textData.fontSize,
                            fontWeight: textData.fontWeight,
                            fontFamily: textData.fontFamily,
                            color: textData.color,
                            align: textData.align,
                            italic: textData.italic,
                            rotation: rotation || undefined, shadow,
                        } as TextElement);
                }
            }

            return result;
        }

        // ─── Helper: transform child coords from group child-space to slide-space ─
        function transformChildCoords(
            child: SlideElement,
            grpX: number, grpY: number, grpW: number, grpH: number,
            chOffX: number, chOffY: number, chW: number, chH: number
        ): SlideElement {
            const scaleX = chW > 0 ? grpW / chW : 1;
            const scaleY = chH > 0 ? grpH / chH : 1;
            return {
                ...child,
                x: grpX + (child.x - chOffX) * scaleX,
                y: grpY + (child.y - chOffY) * scaleY,
                width: child.width * scaleX,
                height: child.height * scaleY,
            };
        }

        // ─── Helper: extract group fill color from grpSpPr ──────
        function getGroupFillColor(grpSpPr: Element): string | undefined {
            for (const child of grpSpPr.children) {
                const tag = child.localName || child.tagName.replace(/.*:/, "");
                if (tag === "solidFill") {
                    return parseColor(child as Element, slideColors);
                }
            }
            return undefined;
        }

        // ─── Helper: recursively parse group children ─────────
        function parseGroupChildren(
            grp: Element,
            grpX: number, grpY: number, grpW: number, grpH: number,
            chOffX: number, chOffY: number, chW: number, chH: number,
            parentGroupFill?: string
        ): SlideElement[] {
            const children: SlideElement[] = [];

            for (const csp of grp.children) {
                const tag = csp.localName || csp.tagName.replace(/.*:/, "");
                if (tag === "sp") {
                    for (const el of parseShapeElement(csp, parentGroupFill)) {
                        children.push(transformChildCoords(el, grpX, grpY, grpW, grpH, chOffX, chOffY, chW, chH));
                    }
                } else if (tag === "grpSp") {
                    // Nested group — read its transform, recurse
                    const ngSpPr = csp.querySelector("grpSpPr");
                    const nxfrm = ngSpPr?.querySelector("xfrm");
                    if (!nxfrm) continue;
                    const noff = nxfrm.querySelector("off");
                    const next = nxfrm.querySelector("ext");
                    const nchOff = nxfrm.querySelector("chOff");
                    const nchExt = nxfrm.querySelector("chExt");
                    // Raw child-space coords of this nested group
                    let ngx = noff ? emuToPx(parseInt(noff.getAttribute("x") || "0", 10)) : 0;
                    let ngy = noff ? emuToPx(parseInt(noff.getAttribute("y") || "0", 10)) : 0;
                    let ngw = next ? emuToPx(parseInt(next.getAttribute("cx") || "0", 10)) : 0;
                    let ngh = next ? emuToPx(parseInt(next.getAttribute("cy") || "0", 10)) : 0;
                    // Transform nested group's position from parent's child-space to slide-space
                    const scX = chW > 0 ? grpW / chW : 1;
                    const scY = chH > 0 ? grpH / chH : 1;
                    const slideNgx = grpX + (ngx - chOffX) * scX;
                    const slideNgy = grpY + (ngy - chOffY) * scY;
                    const slideNgw = ngw * scX;
                    const slideNgh = ngh * scY;
                    // Child-space of nested group
                    const ncox = nchOff ? emuToPx(parseInt(nchOff.getAttribute("x") || "0", 10)) : 0;
                    const ncoy = nchOff ? emuToPx(parseInt(nchOff.getAttribute("y") || "0", 10)) : 0;
                    const ncw = nchExt ? emuToPx(parseInt(nchExt.getAttribute("cx") || "0", 10)) : ngw;
                    const nch = nchExt ? emuToPx(parseInt(nchExt.getAttribute("cy") || "0", 10)) : ngh;

                    // Extract this nested group's own fill (for grpFill inheritance)
                    const nestedGrpFill = ngSpPr ? getGroupFillColor(ngSpPr) : undefined;
                    // Effective fill: own fill > parent's fill
                    const effectiveFill = nestedGrpFill || parentGroupFill;

                    // --- P6: Compound vector letter check ---
                    let isCompound = false;
                    let combinedD = "";
                    let commonStroke = "";
                    let commonStrokeWidth = 0;
                    let commonGlow: any = null;
                    let numCustomGeoms = 0;
                    let validCompound = true;
                    
                    for (const nestedSp of Array.from(csp.children)) {
                        const nt = nestedSp.localName || nestedSp.tagName.replace(/.*:/, "");
                        if (nt === "grpSpPr" || nt === "nvGrpSpPr") continue;
                        if (nt !== "sp") { validCompound = false; break; }
                        
                        const spPr = nestedSp.querySelector("spPr");
                        if (!spPr) { validCompound = false; break; }
                        
                        const fillProps = parseFill(spPr, slideColors);
                        if (!fillProps.noFill) { validCompound = false; break; }
                        
                        const strokeProps = parseStroke(spPr, slideColors);
                        if (!strokeProps.stroke || !strokeProps.strokeWidth) { validCompound = false; break; }
                        
                        const cG = spPr.querySelector("custGeom");
                        if (!cG) { validCompound = false; break; }
                        
                        numCustomGeoms++;
                    }
                    
                    if (validCompound && numCustomGeoms >= 2) {
                        isCompound = true;
                        for (const nestedSp of Array.from(csp.children)) {
                            const nt = nestedSp.localName || nestedSp.tagName.replace(/.*:/, "");
                            if (nt !== "sp") continue;
                            const spPr = nestedSp.querySelector("spPr");
                            if (!spPr) continue;
                            const tr = parseTransform(spPr);
                            const cG = spPr.querySelector("custGeom");
                            const strokeProps = parseStroke(spPr, slideColors);
                            const glowProps = parseGlow(spPr.querySelector("effectLst"), slideColors);
                            if (commonStroke === "") {
                                commonStroke = strokeProps.stroke || "";
                                commonStrokeWidth = strokeProps.strokeWidth || 1;
                                commonGlow = glowProps;
                            }
                            
                            const scX = ncw > 0 ? slideNgw / ncw : 1;
                            const scY = nch > 0 ? slideNgh / nch : 1;
                            
                            const scaledW = tr.w * scX;
                            const scaledH = tr.h * scY;
                            const offsetX = (tr.x - ncox) * scX;
                            const offsetY = (tr.y - ncoy) * scY;
                            
                            const d = custGeomToSvgPath(cG!, scaledW, scaledH, offsetX, offsetY);
                            if (d) combinedD += (combinedD ? " " : "") + d;
                        }
                    }

                    if (isCompound && combinedD) {
                        const glowPad = commonGlow ? commonGlow.radius * 2 : 0;
                        const svgW = slideNgw + glowPad * 2;
                        const svgH = slideNgh + glowPad * 2;
                        let filterDef = "";
                        let filterAttr = "";
                        if (commonGlow) {
                            const hexClr = commonGlow.color.replace('#', '');
                            const r = parseInt(hexClr.substring(0,2), 16) / 255;
                            const g = parseInt(hexClr.substring(2,4), 16) / 255;
                            const b = parseInt(hexClr.substring(4,6), 16) / 255;
                            const filterId = `glow_${Math.random().toString(36).substring(2,7)}`;
                            filterDef = `<defs><filter id="${filterId}" x="-50%" y="-50%" width="200%" height="200%">` +
                                `<feGaussianBlur in="SourceGraphic" stdDeviation="${commonGlow.radius * 0.5}" result="blur"/>` +
                                `<feColorMatrix in="blur" type="matrix" values="${r} 0 0 0 0  0 ${g} 0 0 0  0 0 ${b} 0 0  0 0 0 ${commonGlow.opacity} 0" result="glowColor"/>` +
                                `<feMerge><feMergeNode in="glowColor"/><feMergeNode in="SourceGraphic"/></feMerge>` +
                                `</filter></defs>`;
                            filterAttr = ` filter="url(#${filterId})"`;
                        }
                        
                        const tfAttr = glowPad > 0 ? ` transform="translate(${glowPad},${glowPad})"` : '';
                        const svgStr = `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}">${filterDef}<path d="${combinedD}" fill-rule="evenodd" fill="none" stroke="${commonStroke}" stroke-width="${commonStrokeWidth}"${filterAttr}${tfAttr}/></svg>`;
                        
                        children.push({
                            type: "shape",
                            name: csp.querySelector("nvGrpSpPr cNvPr")?.getAttribute("name") || "CompoundLetter",
                            x: slideNgx - glowPad,
                            y: slideNgy - glowPad,
                            width: svgW,
                            height: svgH,
                            svg: svgStr,
                            noFill: true,
                            stroke: commonStroke,
                            strokeWidth: commonStrokeWidth,
                            glow: commonGlow,
                        } as any);
                        
                        continue;
                    }

                    const nestedChildren = parseGroupChildren(csp, slideNgx, slideNgy, slideNgw, slideNgh, ncox, ncoy, ncw, nch, effectiveFill);
                    if (nestedChildren.length > 0) {
                        children.push({
                            type: "group",
                            name: csp.querySelector("nvGrpSpPr cNvPr")?.getAttribute("name") || "SubGroup",
                            x: slideNgx, y: slideNgy, width: slideNgw, height: slideNgh,
                            children: nestedChildren,
                        } as GroupElement);
                    }
                } else if (tag === "pic") {
                    try {
                        const picSpPr = csp.querySelector("spPr");
                        if (!picSpPr) continue;
                        const pt = parseTransform(picSpPr);
                        const blipFill = csp.querySelector("blipFill blip");
                        if (!blipFill) continue;
                        const rEmbed = blipFill.getAttributeNS(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed"
                        ) || blipFill.getAttribute("r:embed") || "";
                        const mediaRef = slideRelMap.get(rEmbed);
                        if (!mediaRef) continue;
                        const dataUrl = mediaCache.get(mediaRef);
                        if (!dataUrl) continue;
                        const picNvPr = csp.querySelector("nvPicPr cNvPr");
                        const rawEl: SlideElement = {
                            type: "image",
                            name: picNvPr?.getAttribute("name") || "Image",
                            x: pt.x, y: pt.y, width: pt.w, height: pt.h,
                            dataUrl,
                            mimeType: dataUrl.split(";")[0].split(":")[1] || "image/png",
                            rotation: pt.rotation || undefined,
                        } as ImageElement;
                        children.push(transformChildCoords(rawEl, grpX, grpY, grpW, grpH, chOffX, chOffY, chW, chH));
                    } catch (_) { }
                }
            }
            return children;
        }

        // ─── Helper: parse table from graphicFrame ──────────────
        function parseTable(gf: Element): SlideElement[] {
            const result: SlideElement[] = [];
            const gfSpPr = gf.querySelector("xfrm");
            if (!gfSpPr) return result;
            const off = gfSpPr.querySelector("off");
            const ext = gfSpPr.querySelector("ext");
            const tableX = off ? emuToPx(parseInt(off.getAttribute("x") || "0", 10)) : 0;
            const tableY = off ? emuToPx(parseInt(off.getAttribute("y") || "0", 10)) : 0;
            const tableW = ext ? emuToPx(parseInt(ext.getAttribute("cx") || "0", 10)) : 0;
            const tableH = ext ? emuToPx(parseInt(ext.getAttribute("cy") || "0", 10)) : 0;
            if (tableW < 2 || tableH < 2) return result;

            // Find tbl element
            let tbl: Element | null = null;
            for (const el of gf.querySelectorAll("*")) {
                if (el.localName === "tbl" || el.tagName.endsWith(":tbl") || el.tagName === "tbl") {
                    tbl = el;
                    break;
                }
            }
            if (!tbl) return result;

            // Get grid column widths
            const colWidths: number[] = [];
            for (const gc of tbl.querySelectorAll("*")) {
                if (gc.localName === "gridCol" || gc.tagName.endsWith(":gridCol")) {
                    colWidths.push(emuToPx(parseInt(gc.getAttribute("w") || "0", 10)));
                }
            }
            // Scale columns to fit table width
            const totalColW = colWidths.reduce((s, w) => s + w, 0);
            const colScale = totalColW > 0 ? tableW / totalColW : 1;
            const scaledCols = colWidths.map(w => w * colScale);

            // Parse rows
            let curY = tableY;
            for (const tr of tbl.children) {
                const trTag = tr.localName || tr.tagName.replace(/.*:/, "");
                if (trTag !== "tr") continue;
                const rowH = emuToPx(parseInt(tr.getAttribute("h") || "0", 10)) * (tableH > 0 && totalColW > 0 ? 1 : 1);

                let curX = tableX;
                let colIdx = 0;
                for (const tc of tr.children) {
                    const tcTag = tc.localName || tc.tagName.replace(/.*:/, "");
                    if (tcTag !== "tc") continue;

                    const cellW = scaledCols[colIdx] || 50;
                    const gridSpan = parseInt(tc.getAttribute("gridSpan") || "1", 10);
                    const spanW = scaledCols.slice(colIdx, colIdx + gridSpan).reduce((s, w) => s + w, 0) || cellW;

                    // Cell background
                    const tcPr = tc.querySelector("tcPr");
                    let cellFill: string | undefined;
                    if (tcPr) {
                        for (const ch of tcPr.children) {
                            const ct = ch.localName || ch.tagName.replace(/.*:/, "");
                            if (ct === "solidFill") {
                                cellFill = parseColor(ch as Element, slideColors);
                            } else if (ct === "noFill") {
                                cellFill = undefined;
                            }
                        }
                    }

                    // Cell background rect
                    if (cellFill) {
                        result.push({
                            type: "rect",
                            name: `Cell`,
                            x: curX, y: curY, width: spanW, height: rowH,
                            fill: cellFill,
                            stroke: "#cccccc", strokeWidth: 0.5,
                        } as RectElement);
                    }

                    // Cell text
                    const txBody = tc.querySelector("txBody");
                    if (txBody) {
                        const textData = extractText(txBody, slideColors, usedFonts);
                        if (textData.text.trim()) {
                            const pad = 4; // 4px padding
                            result.push({
                                type: "text",
                                name: `CellText`,
                                x: curX + pad, y: curY + pad,
                                width: Math.max(10, spanW - pad * 2),
                                height: Math.max(10, rowH - pad * 2),
                                text: textData.text,
                                fontSize: textData.fontSize,
                                fontWeight: textData.fontWeight,
                                fontFamily: textData.fontFamily,
                                color: textData.color,
                                align: textData.align,
                                italic: textData.italic,
                            } as TextElement);
                        }
                    }

                    curX += spanW;
                    colIdx += gridSpan;
                }
                curY += rowH;
            }
            return result;
        }

        // ─── Helper: parse shapes from an spTree (used for layout/master) ──
        function parseSpTreeElements(spTree: Element, relMap: Map<string, string>): SlideElement[] {
            const els: SlideElement[] = [];
            for (const child of spTree.children) {
                const tag = child.localName || child.tagName.replace(/.*:/, "");

                // Skip placeholders (they are filled by slide content)
                const hasPlaceholder = !!child.querySelector("nvSpPr ph, nvPicPr ph, nvGrpSpPr ph");
                if (hasPlaceholder) continue;

                // Skip hidden elements (cNvPr hidden="1")
                const nvCNvPr = child.querySelector("nvSpPr cNvPr, nvPicPr cNvPr, nvGrpSpPr cNvPr");
                const elName = nvCNvPr?.getAttribute("name") || "";
                const isHidden = nvCNvPr?.getAttribute("hidden") === "1";
                if (isHidden) continue;

                // Skip think-cell data
                if (elName.includes("think-cell")) continue;

                // Skip common template/layout placeholder patterns
                // These are non-ph shapes in layouts that serve as template hints
                const TEMPLATE_NAME_PATTERNS = [
                    "Footnote", "Source", "On-page tracker", "Unit of measure",
                    "Slide Title", "Subtitle", "Date Placeholder", "Footer Placeholder",
                    "Сноска", "Источник", "Трекер"
                ];
                const isTemplateName = TEMPLATE_NAME_PATTERNS.some(p =>
                    elName.toLowerCase().includes(p.toLowerCase())
                );
                if (isTemplateName) continue;

                // Skip shapes with template text content ("Click to edit", "Образец", etc.)
                const allText = Array.from(child.querySelectorAll("t"))
                    .map(t => t.textContent || "").join("");
                const TEMPLATE_TEXT_PATTERNS = [
                    "Click to edit", "Образец заголовка", "Образец текста",
                    "‹#›", "<#>", "Сноска", "Источник:", "Источник"
                ];
                const isTemplateText = TEMPLATE_TEXT_PATTERNS.some(p => allText.includes(p));
                if (isTemplateText) continue;

                if (tag === "sp") {
                    els.push(...parseShapeElement(child));
                } else if (tag === "grpSp") {
                    try {
                        const grpSpPr = child.querySelector("grpSpPr");
                        if (!grpSpPr) continue;
                        const xfrm = grpSpPr.querySelector("xfrm");
                        if (!xfrm) continue;
                        const off = xfrm.querySelector("off");
                        const ext = xfrm.querySelector("ext");
                        const chOff = xfrm.querySelector("chOff");
                        const chExt = xfrm.querySelector("chExt");
                        const gx = off ? emuToPx(parseInt(off.getAttribute("x") || "0", 10)) : 0;
                        const gy = off ? emuToPx(parseInt(off.getAttribute("y") || "0", 10)) : 0;
                        const gw = ext ? emuToPx(parseInt(ext.getAttribute("cx") || "0", 10)) : 0;
                        const gh = ext ? emuToPx(parseInt(ext.getAttribute("cy") || "0", 10)) : 0;
                        const cox = chOff ? emuToPx(parseInt(chOff.getAttribute("x") || "0", 10)) : 0;
                        const coy = chOff ? emuToPx(parseInt(chOff.getAttribute("y") || "0", 10)) : 0;
                        const cw = chExt ? emuToPx(parseInt(chExt.getAttribute("cx") || "0", 10)) : gw;
                        const ch = chExt ? emuToPx(parseInt(chExt.getAttribute("cy") || "0", 10)) : gh;
                        const topGrpFill = getGroupFillColor(grpSpPr);
                        const grpChildren = parseGroupChildren(child, gx, gy, gw, gh, cox, coy, cw, ch, topGrpFill);
                        if (grpChildren.length > 0) {
                            els.push({
                                type: "group",
                                name: child.querySelector("nvGrpSpPr cNvPr")?.getAttribute("name") || "Group",
                                x: gx, y: gy, width: gw, height: gh,
                                children: grpChildren,
                            } as GroupElement);
                        }
                    } catch (err) { console.warn('[pixso-io] Layout Group parse error:', err); }
                } else if (tag === "pic") {
                    try {
                        const picSpPr = child.querySelector("spPr");
                        if (!picSpPr) continue;
                        const pt = parseTransform(picSpPr);
                        const blipFill = child.querySelector("blipFill blip");
                        if (!blipFill) continue;
                        const rEmbed = blipFill.getAttributeNS(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed"
                        ) || blipFill.getAttribute("r:embed") || "";
                        const mediaRef = relMap.get(rEmbed);
                        if (!mediaRef) continue;
                        const dataUrl = mediaCache.get(mediaRef);
                        if (!dataUrl) continue;
                        const picNvPr = child.querySelector("nvPicPr cNvPr");
                        els.push({
                            type: "image",
                            name: picNvPr?.getAttribute("name") || "Image",
                            x: pt.x, y: pt.y, width: pt.w, height: pt.h,
                            dataUrl,
                            mimeType: dataUrl.split(";")[0].split(":")[1] || "image/png",
                            rotation: pt.rotation || undefined,
                        } as ImageElement);
                    } catch (_) { }
                }
            }
            return els;
        }

        // ─── Parse Layout & Master shapes (decorative, non-placeholder) ──
        const layoutElements: SlideElement[] = [];
        if (layoutPath) {
            try {
                const layoutFile = zip.file(layoutPath);
                if (layoutFile) {
                    const layoutXml = new DOMParser().parseFromString(await layoutFile.async("string"), "application/xml");
                    const layoutRelsPath = layoutPath.replace("slideLayouts/", "slideLayouts/_rels/") + ".rels";
                    const layoutRelsFile = zip.file(layoutRelsPath);
                    const layoutRelMap2 = new Map<string, string>();
                    let masterPath2 = "";
                    if (layoutRelsFile) {
                        const lrXml2 = new DOMParser().parseFromString(await layoutRelsFile.async("string"), "application/xml");
                        for (const rel of lrXml2.querySelectorAll("Relationship")) {
                            const rId = rel.getAttribute("Id") || "";
                            const tgt = (rel.getAttribute("Target") || "").replace(/^\.\.\//, "");
                            layoutRelMap2.set(rId, tgt);
                            if ((rel.getAttribute("Type") || "").includes("slideMaster")) {
                                masterPath2 = tgt.startsWith("ppt/") ? tgt : `ppt/${tgt}`;
                            }
                        }
                    }

                    // Master shapes first (behind layout)
                    if (masterPath2) {
                        try {
                            const masterFile = zip.file(masterPath2);
                            if (masterFile) {
                                const masterXml = new DOMParser().parseFromString(await masterFile.async("string"), "application/xml");
                                const masterRelsPath = masterPath2.replace("slideMasters/", "slideMasters/_rels/") + ".rels";
                                const masterRelsFile = zip.file(masterRelsPath);
                                const masterRelMap2 = new Map<string, string>();
                                if (masterRelsFile) {
                                    const mrXml2 = new DOMParser().parseFromString(await masterRelsFile.async("string"), "application/xml");
                                    for (const rel of mrXml2.querySelectorAll("Relationship")) {
                                        masterRelMap2.set(
                                            rel.getAttribute("Id") || "",
                                            (rel.getAttribute("Target") || "").replace(/^\.\.\//, "")
                                        );
                                    }
                                }
                                const masterSpTree = masterXml.querySelector("spTree");
                                if (masterSpTree) {
                                    layoutElements.push(...parseSpTreeElements(masterSpTree, masterRelMap2));
                                }
                            }
                        } catch (_) { }
                    }

                    // Layout shapes (on top of master, behind slide)
                    const layoutSpTree = layoutXml.querySelector("spTree");
                    if (layoutSpTree) {
                        layoutElements.push(...parseSpTreeElements(layoutSpTree, layoutRelMap2));
                    }
                }
            } catch (e) {
                log(`Layout/master shapes failed for slide ${i + 1}: ${e}`);
            }
        }

        // ─── SINGLE PASS: parse spTree children in order (z-order) ──
        const spTree = xml.querySelector("spTree");
        if (spTree) {
            let picIdx = 0;
            for (const child of spTree.children) {
                const tag = child.localName || child.tagName.replace(/.*:/, "");
                
                // Skip hidden elements on the slide
                const nvCNvPr = child.querySelector("nvSpPr cNvPr, nvPicPr cNvPr, nvGrpSpPr cNvPr, nvGraphicFramePr cNvPr");
                if (nvCNvPr?.getAttribute("hidden") === "1") continue;

                if (tag === "sp") {
                    elements.push(...parseShapeElement(child));

                } else if (tag === "grpSp") {
                    try {
                        const grpSpPr = child.querySelector("grpSpPr");
                        if (!grpSpPr) continue;
                        const xfrm = grpSpPr.querySelector("xfrm");
                        if (!xfrm) continue;
                        const off = xfrm.querySelector("off");
                        const ext = xfrm.querySelector("ext");
                        const chOff = xfrm.querySelector("chOff");
                        const chExt = xfrm.querySelector("chExt");
                        const gx = off ? emuToPx(parseInt(off.getAttribute("x") || "0", 10)) : 0;
                        const gy = off ? emuToPx(parseInt(off.getAttribute("y") || "0", 10)) : 0;
                        const gw = ext ? emuToPx(parseInt(ext.getAttribute("cx") || "0", 10)) : 0;
                        const gh = ext ? emuToPx(parseInt(ext.getAttribute("cy") || "0", 10)) : 0;
                        const cox = chOff ? emuToPx(parseInt(chOff.getAttribute("x") || "0", 10)) : 0;
                        const coy = chOff ? emuToPx(parseInt(chOff.getAttribute("y") || "0", 10)) : 0;
                        const cw = chExt ? emuToPx(parseInt(chExt.getAttribute("cx") || "0", 10)) : gw;
                        const ch = chExt ? emuToPx(parseInt(chExt.getAttribute("cy") || "0", 10)) : gh;

                        // Extract group fill for grpFill inheritance
                        const topGrpFill = getGroupFillColor(grpSpPr);

                        const grpChildren = parseGroupChildren(child, gx, gy, gw, gh, cox, coy, cw, ch, topGrpFill);
                        if (grpChildren.length > 0) {
                            elements.push({
                                type: "group",
                                name: child.querySelector("nvGrpSpPr cNvPr")?.getAttribute("name") || "Group",
                                x: gx, y: gy, width: gw, height: gh,
                                children: grpChildren,
                            } as GroupElement);
                        }
                    } catch (err) {
                        console.warn(`[pixso-io] Group parse error:`, err);
                    }

                } else if (tag === "pic") {
                    picIdx++;
                    try {
                        const spPr = child.querySelector("spPr");
                        if (!spPr) continue;
                        const { x, y, w, h, rotation } = parseTransform(spPr);
                        const shadow = parseShadow(spPr.querySelector("effectLst"), slideColors);
                        const blipFill = child.querySelector("blipFill blip");
                        if (!blipFill) continue;
                        const rEmbed = blipFill.getAttributeNS(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed"
                        ) || blipFill.getAttribute("r:embed") || "";
                        const mediaRef = slideRelMap.get(rEmbed);
                        if (!mediaRef) continue;
                        const dataUrl = mediaCache.get(mediaRef);
                        if (!dataUrl) continue;
                        const nvPicPr = child.querySelector("nvPicPr cNvPr");
                        elements.push({
                            type: "image",
                            name: nvPicPr?.getAttribute("name") || `Image ${picIdx}`,
                            x, y, width: w, height: h,
                            dataUrl,
                            mimeType: dataUrl.split(";")[0].split(":")[1] || "image/png",
                            rotation: rotation || undefined,
                            shadow,
                        } as ImageElement);
                    } catch (err) {
                        console.warn(`[pixso-io] Picture parse error:`, err);
                    }

                } else if (tag === "graphicFrame") {
                    // Parse tables from graphicFrame
                    try {
                        const gfName = child.querySelector("nvGraphicFramePr cNvPr, cNvPr")?.getAttribute("name") || "";
                        if (gfName.includes("think-cell")) continue; // Skip think-cell metadata
                        const tableEls = parseTable(child);
                        if (tableEls.length > 0) {
                            elements.push(...tableEls);
                        }
                    } catch (_) { }
                }
            }
        }

        // Prepend layout/master elements (behind slide content)
        if (layoutElements.length > 0) {
            elements.unshift(...layoutElements);
        }

        slides.push({
            index: i,
            name: `Slide ${i + 1}`,
            width: defaultW,
            height: defaultH,
            elements,
            background: bg.color,
            backgroundGradient: bg.gradient,
            backgroundImage: bg.image,
        });
    }

    const fontList = Array.from(usedFonts).sort();
    if (fontList.length > 0) {
        log(`Fonts used: ${fontList.join(", ")}`);
    }
    log(`Done: ${slides.length} slides, ${slides.reduce((s, sl) => s + sl.elements.length, 0)} elements`);
    return { slides, fonts: fontList };
}
