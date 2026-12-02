/**
 * pixso-importer.ts — Creates native editable Pixso nodes from SlideData.
 *
 * Runs inside the Pixso QuickJS sandbox (no DOM, no atob, no TextDecoder).
 */

import type {
  ConnectorElement,
  EllipseElement,
  FontSubstitution,
  GlowEffect,
  GradientFill,
  GroupElement,
  ImageElement,
  ImportOptions,
  LineElement,
  RectElement,
  ShadowEffect,
  ShapeElement,
  SlideData,
  SlideElement,
  TextElement,
} from "./types";

// ─── Pure-JS Base64 & UTF-8 Decoders (QuickJS-safe) ─────────────────────────

const B64_LOOKUP = new Uint8Array(256);
B64_LOOKUP.fill(255);
const B64_ALPHA =
  "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
for (let i = 0; i < B64_ALPHA.length; i++) {
  B64_LOOKUP[B64_ALPHA.charCodeAt(i)] = i;
}

function base64ToUint8(b64: string): Uint8Array {
  const clean = b64.replace(/[^A-Za-z0-9+/=]/g, "");
  const len = clean.length;
  let pad = 0;
  if (len >= 2 && clean[len - 1] === "=") pad++;
  if (len >= 2 && clean[len - 2] === "=") pad++;
  const outLen = Math.max(0, ((len * 3) >> 2) - pad);
  const out = new Uint8Array(outLen);

  let o = 0;
  for (let i = 0; i < len; i += 4) {
    const a = B64_LOOKUP[clean.charCodeAt(i)] ?? 0;
    const b = B64_LOOKUP[clean.charCodeAt(i + 1)] ?? 0;
    const c = B64_LOOKUP[clean.charCodeAt(i + 2)] ?? 0;
    const d = B64_LOOKUP[clean.charCodeAt(i + 3)] ?? 0;
    const triple = (a << 18) | (b << 12) | (c << 6) | d;
    if (o < outLen) out[o++] = (triple >> 16) & 255;
    if (o < outLen) out[o++] = (triple >> 8) & 255;
    if (o < outLen) out[o++] = triple & 255;
  }
  return out;
}

function utf8BytesToString(bytes: Uint8Array): string {
  let out = "";
  let i = 0;
  const len = bytes.length;
  while (i < len) {
    const c = bytes[i++];
    if (c < 0x80) {
      out += String.fromCharCode(c);
    } else if ((c & 0xe0) === 0xc0 && i < len) {
      const c2 = bytes[i++];
      out += String.fromCharCode(((c & 0x1f) << 6) | (c2 & 0x3f));
    } else if ((c & 0xf0) === 0xe0 && i + 1 < len) {
      const c2 = bytes[i++];
      const c3 = bytes[i++];
      out += String.fromCharCode(
        ((c & 0x0f) << 12) | ((c2 & 0x3f) << 6) | (c3 & 0x3f)
      );
    } else if ((c & 0xf8) === 0xf0 && i + 2 < len) {
      const c2 = bytes[i++];
      const c3 = bytes[i++];
      const c4 = bytes[i++];
      const cp =
        (((c & 0x07) << 18) |
          ((c2 & 0x3f) << 12) |
          ((c3 & 0x3f) << 6) |
          (c4 & 0x3f)) -
        0x10000;
      out += String.fromCharCode(0xd800 + (cp >> 10), 0xdc00 + (cp & 0x3ff));
    }
  }
  return out;
}

function decodeDataUrl(dataUrl: string): {
  mime: string;
  bytes?: Uint8Array;
  svgText?: string;
} | null {
  if (!dataUrl || !dataUrl.startsWith("data:")) return null;
  const commaIdx = dataUrl.indexOf(",");
  if (commaIdx < 0) return null;
  const header = dataUrl.slice(5, commaIdx);
  const payload = dataUrl.slice(commaIdx + 1);
  const isBase64 = /;base64/i.test(header);
  const mime = header.split(";")[0].trim().toLowerCase() || "image/png";

  if (mime === "image/svg+xml") {
    const svgText = isBase64
      ? utf8BytesToString(base64ToUint8(payload))
      : decodeURIComponent(payload);
    return { mime, svgText };
  }

  if (isBase64) {
    return { mime, bytes: base64ToUint8(payload) };
  }
  return null;
}

// ─── Color, Gradient & Effect Helpers ───────────────────────────────────────

function hexToRgb01(hex?: string): { r: number; g: number; b: number } | null {
  if (!hex || typeof hex !== "string") return null;
  let clean = hex.trim().replace(/^#/, "");
  if (clean.length === 3) {
    clean = clean
      .split("")
      .map((c) => c + c)
      .join("");
  }
  if (clean.length < 6) return null;
  const n = parseInt(clean.slice(0, 6), 16);
  if (Number.isNaN(n)) return null;
  return {
    r: ((n >> 16) & 255) / 255,
    g: ((n >> 8) & 255) / 255,
    b: (n & 255) / 255,
  };
}

function solidPaint(hex?: string, opacity = 1): any[] {
  const rgb = hexToRgb01(hex);
  if (!rgb) return [];
  return [
    {
      type: "SOLID",
      color: rgb,
      opacity: Math.max(0, Math.min(1, opacity)),
    },
  ];
}

function gradientPaint(grad: GradientFill): any[] {
  if (!grad.stops || grad.stops.length === 0) return [];
  const stops = grad.stops.map((s) => {
    const rgb = hexToRgb01(s.color) || { r: 0, g: 0, b: 0 };
    return {
      position: Math.max(0, Math.min(1, s.position / 100)),
      color: {
        r: rgb.r,
        g: rgb.g,
        b: rgb.b,
        a: s.opacity !== undefined ? Math.max(0, Math.min(1, s.opacity)) : 1,
      },
    };
  });

  if (grad.type === "radial") {
    return [
      {
        type: "GRADIENT_RADIAL",
        gradientTransform: [
          [1, 0, 0],
          [0, 1, 0],
        ],
        gradientStops: stops,
      },
    ];
  }

  const rad = ((grad.angle ?? 90) * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  // Standard 2x3 linear gradient transform centered at (0.5, 0.5)
  const tx = 0.5 - 0.5 * cos + 0.5 * sin;
  const ty = 0.5 - 0.5 * sin - 0.5 * cos;
  return [
    {
      type: "GRADIENT_LINEAR",
      gradientTransform: [
        [cos, -sin, tx],
        [sin, cos, ty],
      ],
      gradientStops: stops,
    },
  ];
}

function buildEffects(shadow?: ShadowEffect, glow?: GlowEffect): any[] {
  const effects: any[] = [];
  if (shadow) {
    const rgb = hexToRgb01(shadow.color) || { r: 0, g: 0, b: 0 };
    effects.push({
      type: "DROP_SHADOW",
      color: {
        r: rgb.r,
        g: rgb.g,
        b: rgb.b,
        a: Math.max(0, Math.min(1, shadow.opacity ?? 0.3)),
      },
      offset: { x: shadow.offsetX || 0, y: shadow.offsetY || 0 },
      radius: Math.max(0, shadow.blurRadius || 0),
      spread: 0,
      visible: true,
      blendMode: "NORMAL",
    });
  }
  if (glow) {
    const rgb = hexToRgb01(glow.color) || { r: 1, g: 1, b: 1 };
    effects.push({
      type: "DROP_SHADOW",
      color: {
        r: rgb.r,
        g: rgb.g,
        b: rgb.b,
        a: Math.max(0, Math.min(1, glow.opacity ?? 0.5)),
      },
      offset: { x: 0, y: 0 },
      radius: Math.max(1, glow.radius || 4),
      spread: 0,
      visible: true,
      blendMode: "NORMAL",
    });
  }
  return effects;
}

// ─── Font Loading with Cache & Safe Fallback ────────────────────────────────

const fontCache = new Map<string, { family: string; style: string }>();

function desiredStyles(
  bold?: boolean,
  italic?: boolean,
  fontWeight?: string
): string[] {
  const numWeight = parseInt(fontWeight || "", 10);
  const isBold = Boolean(bold) || (!Number.isNaN(numWeight) && numWeight >= 600);
  const isMedium = !Number.isNaN(numWeight) && numWeight >= 500 && numWeight < 600;
  const isSemiBold = !Number.isNaN(numWeight) && numWeight >= 600 && numWeight < 700;

  if (isBold && italic) return ["Bold Italic", "Bold", "SemiBold", "Regular"];
  if (isSemiBold) return ["SemiBold", "Semi Bold", "Bold", "Medium", "Regular"];
  if (isBold) return ["Bold", "SemiBold", "Medium", "Regular"];
  if (isMedium) return ["Medium", "Regular"];
  if (italic) return ["Italic", "Regular"];
  return ["Regular"];
}

const GENERIC_FONT_MAP: Record<string, string> = {
  "sans-serif": "Inter",
  "system-ui": "Inter",
  "-apple-system": "Inter",
  "helvetica": "Inter",
  "helvetica neue": "Inter",
  "serif": "Georgia",
  "times": "Georgia",
  "times new roman": "Georgia",
  "monospace": "JetBrains Mono",
  "courier": "JetBrains Mono",
  "courier new": "JetBrains Mono",
};

function recordFontSubstitution(requested: string, used: string): void {
  if (!activeSession) return;
  const reqLower = requested.trim().toLowerCase();
  const usedLower = used.trim().toLowerCase();
  if (!reqLower || reqLower === usedLower) return;
  if (GENERIC_FONT_MAP[reqLower]) return;
  activeSession.substitutedFonts.set(requested.trim(), used.trim());
}

async function resolvePixsoFont(
  requestedFamily?: string,
  bold?: boolean,
  italic?: boolean,
  fontWeight?: string
): Promise<{ family: string; style: string }> {
  const rawFamily = (requestedFamily || "Inter")
    .split(",")[0]
    .replace(/['"]/g, "")
    .trim();
  const cleanFamily = GENERIC_FONT_MAP[rawFamily.toLowerCase()] || rawFamily || "Inter";
  const styles = desiredStyles(bold, italic, fontWeight);
  const cacheKey = `${cleanFamily}|${styles[0]}`;
  const cached = fontCache.get(cacheKey);
  if (cached) {
    recordFontSubstitution(rawFamily, cached.family);
    return cached;
  }

  const familiesToTry = [cleanFamily];
  if (cleanFamily.toLowerCase() !== "inter") {
    familiesToTry.push("Inter");
  }
  familiesToTry.push("Roboto", "Arial");

  for (const fam of familiesToTry) {
    for (const style of styles) {
      try {
        await pixso.loadFontAsync({ family: fam, style });
        const resolved = { family: fam, style };
        fontCache.set(cacheKey, resolved);
        recordFontSubstitution(rawFamily, resolved.family);
        return resolved;
      } catch {
        // Try next style/family
      }
    }
  }

  // Last-resort Inter Regular
  const fallback = { family: "Inter", style: "Regular" };
  try {
    await pixso.loadFontAsync(fallback);
  } catch {
    // Ignore
  }
  fontCache.set(cacheKey, fallback);
  recordFontSubstitution(rawFamily, fallback.family);
  return fallback;
}

// ─── Progressive Import Session State ───────────────────────────────────────

interface ImportSession {
  startX: number;
  startY: number;
  slideWidth: number;
  slideHeight: number;
  sourceName: string;
  createdFrames: any[];
  substitutedFonts: Map<string, string>;
}

let activeSession: ImportSession | null = null;

function computeCanvasStartOrigin(): { x: number; y: number } {
  const children = pixso.currentPage?.children || [];
  if (children.length === 0) return { x: 0, y: 0 };

  let maxRight = -Infinity;
  let minY = Infinity;
  for (const ch of children) {
    const bx = ch.absoluteBoundingBox?.x ?? ch.x ?? 0;
    const by = ch.absoluteBoundingBox?.y ?? ch.y ?? 0;
    const bw = ch.absoluteBoundingBox?.width ?? ch.width ?? 0;
    if (bx + bw > maxRight) maxRight = bx + bw;
    if (by < minY) minY = by;
  }
  if (!Number.isFinite(maxRight)) return { x: 0, y: 0 };
  return { x: Math.round(maxRight + 160), y: Math.round(Number.isFinite(minY) ? minY : 0) };
}

export function beginImportSession(
  slideWidth: number,
  slideHeight: number,
  sourceName: string
): void {
  const origin = computeCanvasStartOrigin();
  activeSession = {
    startX: origin.x,
    startY: origin.y,
    slideWidth: Math.max(100, slideWidth || 1280),
    slideHeight: Math.max(100, slideHeight || 720),
    sourceName: sourceName || "Imported",
    createdFrames: [],
    substitutedFonts: new Map(),
  };
}

export function finishImportSession(): FontSubstitution[] {
  if (!activeSession) return [];
  const frames = activeSession.createdFrames;
  const subs: FontSubstitution[] = Array.from(
    activeSession.substitutedFonts.entries()
  ).map(([requested, used]) => ({ requested, used }));
  if (frames.length > 0) {
    try {
      pixso.currentPage.selection = frames;
      pixso.viewport.scrollAndZoomIntoView(frames);
    } catch {
      // Ignore viewport errors
    }
  }
  activeSession = null;
  return subs;
}

// ─── Element Builders ───────────────────────────────────────────────────────

function applyCommonProps(
  node: any,
  el: SlideElement,
  scale: number
): void {
  if (el.name) node.name = el.name;
  if (el.opacity !== undefined && el.opacity < 1) {
    node.opacity = Math.max(0, Math.min(1, el.opacity));
  }
  if (el.rotation && Math.abs(el.rotation) > 0.01) {
    // Pixso rotation is counter-clockwise (opposite of CSS/PPTX clockwise degrees)
    try {
      node.rotation = -el.rotation;
    } catch {
      // Ignore
    }
  }
  const effects = buildEffects(el.shadow, el.glow);
  if (effects.length > 0) {
    try {
      node.effects = effects;
    } catch {
      // Ignore
    }
  }
  void scale;
}

async function createImageNode(
  el: ImageElement,
  scale: number
): Promise<any | null> {
  const decoded = decodeDataUrl(el.dataUrl);
  if (!decoded) return null;

  const w = Math.max(1, Math.round(el.width * scale));
  const h = Math.max(1, Math.round(el.height * scale));
  const x = Math.round(el.x * scale);
  const y = Math.round(el.y * scale);

  if (decoded.svgText) {
    try {
      const svgNode = pixso.createNodeFromSvg(decoded.svgText);
      if (!svgNode) return null;
      svgNode.x = x;
      svgNode.y = y;
      try {
        svgNode.resize(w, h);
      } catch {
        // Ignore if SVG node cannot be resized directly
      }
      applyCommonProps(svgNode, el, scale);
      return svgNode;
    } catch (err) {
      console.warn("[pixso-io] SVG image import failed:", el.name, err);
      return null;
    }
  }

  if (!decoded.bytes || decoded.bytes.length === 0) return null;
  try {
    const img = pixso.createImage(decoded.bytes);
    const rect = pixso.createRectangle();
    rect.x = x;
    rect.y = y;
    rect.resize(w, h);
    rect.fills = [
      {
        type: "IMAGE",
        imageHash: img.hash,
        scaleMode: "FILL",
      },
    ];
    applyCommonProps(rect, el, scale);
    return rect;
  } catch (err) {
    console.warn("[pixso-io] Bitmap image import failed:", el.name, err);
    return null;
  }
}

function createRectNode(el: RectElement, scale: number): any {
  const rect = pixso.createRectangle();
  rect.x = Math.round(el.x * scale);
  rect.y = Math.round(el.y * scale);
  rect.resize(
    Math.max(1, Math.round(el.width * scale)),
    Math.max(1, Math.round(el.height * scale))
  );

  if (el.gradient) {
    rect.fills = gradientPaint(el.gradient);
  } else if (el.fill) {
    rect.fills = solidPaint(el.fill, el.fillOpacity ?? 1);
  } else {
    rect.fills = [];
  }

  if (el.stroke) {
    rect.strokes = solidPaint(el.stroke, el.strokeOpacity ?? 1);
    rect.strokeWeight = Math.max(0.5, (el.strokeWidth ?? 1) * scale);
  }
  if (el.cornerRadius && el.cornerRadius > 0) {
    rect.cornerRadius = Math.round(el.cornerRadius * scale);
  }
  applyCommonProps(rect, el, scale);
  return rect;
}

function createEllipseNode(el: EllipseElement, scale: number): any {
  const ell = pixso.createEllipse();
  ell.x = Math.round(el.x * scale);
  ell.y = Math.round(el.y * scale);
  ell.resize(
    Math.max(1, Math.round(el.width * scale)),
    Math.max(1, Math.round(el.height * scale))
  );

  if (el.gradient) {
    ell.fills = gradientPaint(el.gradient);
  } else if (el.fill) {
    ell.fills = solidPaint(el.fill, el.fillOpacity ?? 1);
  } else {
    ell.fills = [];
  }

  if (el.stroke) {
    ell.strokes = solidPaint(el.stroke, el.strokeOpacity ?? 1);
    ell.strokeWeight = Math.max(0.5, (el.strokeWidth ?? 1) * scale);
  }
  applyCommonProps(ell, el, scale);
  return ell;
}

function createLineOrConnectorNode(
  el: LineElement | ConnectorElement,
  scale: number
): any | null {
  const x1 = el.x * scale;
  const y1 = el.y * scale;
  const x2 = el.x2 * scale;
  const y2 = el.y2 * scale;
  const dx = x2 - x1;
  const dy = y2 - y1;
  const len = Math.sqrt(dx * dx + dy * dy);
  if (len < 0.5) return null;

  const strokeW = Math.max(1, (el.strokeWidth || 1) * scale);
  const strokeHex = el.stroke || "#000000";

  // Build lightweight SVG for exact segment (+ optional arrowhead for connectors)
  const pad = Math.ceil(strokeW * 3 + 8);
  const minX = Math.min(x1, x2) - pad;
  const minY = Math.min(y1, y2) - pad;
  const svgW = Math.max(2, Math.ceil(Math.abs(dx) + pad * 2));
  const svgH = Math.max(2, Math.ceil(Math.abs(dy) + pad * 2));
  const lx1 = (x1 - minX).toFixed(2);
  const ly1 = (y1 - minY).toFixed(2);
  const lx2 = (x2 - minX).toFixed(2);
  const ly2 = (y2 - minY).toFixed(2);

  let arrowPath = "";
  if (el.type === "connector") {
    const ux = dx / len;
    const uy = dy / len;
    const headLen = Math.max(8, strokeW * 4);
    const headW = Math.max(4, strokeW * 2);

    if (el.tailEnd === "arrow") {
      const bx = x2 - minX - ux * headLen;
      const by = y2 - minY - uy * headLen;
      const p1x = (bx - uy * headW).toFixed(2);
      const p1y = (by + ux * headW).toFixed(2);
      const p2x = (bx + uy * headW).toFixed(2);
      const p2y = (by - ux * headW).toFixed(2);
      arrowPath += `<polygon points="${lx2},${ly2} ${p1x},${p1y} ${p2x},${p2y}" fill="${strokeHex}"/>`;
    }
    if (el.headEnd === "arrow") {
      const bx = x1 - minX + ux * headLen;
      const by = y1 - minY + uy * headLen;
      const p1x = (bx - uy * headW).toFixed(2);
      const p1y = (by + ux * headW).toFixed(2);
      const p2x = (bx + uy * headW).toFixed(2);
      const p2y = (by - ux * headW).toFixed(2);
      arrowPath += `<polygon points="${lx1},${ly1} ${p1x},${p1y} ${p2x},${p2y}" fill="${strokeHex}"/>`;
    }
  }

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}"><line x1="${lx1}" y1="${ly1}" x2="${lx2}" y2="${ly2}" stroke="${strokeHex}" stroke-width="${strokeW.toFixed(2)}" stroke-linecap="round"/>${arrowPath}</svg>`;

  try {
    const node = pixso.createNodeFromSvg(svg);
    node.x = Math.round(minX);
    node.y = Math.round(minY);
    applyCommonProps(node, el, scale);
    return node;
  } catch {
    const line = pixso.createLine();
    line.x = Math.round(x1);
    line.y = Math.round(y1);
    line.resize(len, 0);
    line.rotation = -((Math.atan2(dy, dx) * 180) / Math.PI);
    line.strokes = solidPaint(strokeHex, 1);
    line.strokeWeight = strokeW;
    applyCommonProps(line, el, scale);
    return line;
  }
}

async function createTextNode(
  el: TextElement,
  scale: number
): Promise<any | null> {
  if (!el.text || !el.text.trim()) return null;

  const font = await resolvePixsoFont(
    el.fontFamily,
    el.bold,
    el.italic,
    el.fontWeight
  );

  const textNode = pixso.createText();
  textNode.fontName = font;
  textNode.characters = el.text;
  textNode.fontSize = Math.max(6, Math.round((el.fontSize || 14) * scale * 10) / 10);
  textNode.fills = solidPaint(el.color || "#000000", 1);

  // Apply per-run rich formatting (mixed bold/italic/color/size inside one text block)
  if (el.runs && el.runs.length > 1) {
    let cursor = 0;
    const totalLen = el.text.length;
    for (const run of el.runs) {
      const rLen = run.text?.length || 0;
      const start = cursor;
      const end = Math.min(totalLen, cursor + rLen);
      cursor = end;
      if (rLen === 0 || run.text === "\n" || start >= end) continue;
      try {
        const rFont = await resolvePixsoFont(
          run.fontFamily || el.fontFamily,
          run.bold ?? el.bold,
          run.italic ?? el.italic,
          run.bold ? "700" : el.fontWeight
        );
        if (typeof textNode.setRangeFontName === "function") {
          textNode.setRangeFontName(start, end, rFont);
        }
        if (run.fontSize && typeof textNode.setRangeFontSize === "function") {
          textNode.setRangeFontSize(
            start,
            end,
            Math.max(6, Math.round(run.fontSize * scale * 10) / 10)
          );
        }
        if (run.color && typeof textNode.setRangeFills === "function") {
          textNode.setRangeFills(start, end, solidPaint(run.color, run.opacity ?? 1));
        }
        if (run.underline && typeof textNode.setRangeTextDecoration === "function") {
          textNode.setRangeTextDecoration(start, end, "UNDERLINE");
        }
      } catch {
        // Ignore partial range styling failure
      }
    }
  }

  const hMap: Record<string, string> = {
    left: "LEFT",
    center: "CENTER",
    right: "RIGHT",
    justify: "JUSTIFIED",
  };
  const vMap: Record<string, string> = {
    top: "TOP",
    middle: "CENTER",
    bottom: "BOTTOM",
  };
  if (el.align && hMap[el.align]) {
    textNode.textAlignHorizontal = hMap[el.align];
  }
  if (el.verticalAlign && vMap[el.verticalAlign]) {
    textNode.textAlignVertical = vMap[el.verticalAlign];
  }

  if (el.lineHeight && el.lineHeight > 0) {
    try {
      if (el.lineHeight <= 4) {
        textNode.lineHeight = {
          value: Math.round(el.lineHeight * 100),
          unit: "PERCENT",
        };
      } else {
        textNode.lineHeight = {
          value: Math.round(el.lineHeight * scale),
          unit: "PIXELS",
        };
      }
    } catch {
      // Ignore unsupported lineHeight
    }
  }

  const padL = (el.paddingLeft || 0) * scale;
  const padR = (el.paddingRight || 0) * scale;
  const padT = (el.paddingTop || 0) * scale;
  const padB = (el.paddingBottom || 0) * scale;

  const boxW = Math.max(12, Math.round(el.width * scale - padL - padR));
  const boxH = Math.max(12, Math.round(el.height * scale - padT - padB));

  textNode.x = Math.round(el.x * scale + padL);
  textNode.y = Math.round(el.y * scale + padT);

  try {
    textNode.textAutoResize = "HEIGHT";
    textNode.resize(boxW, boxH);
  } catch {
    // Fallback if resize fails
  }

  applyCommonProps(textNode, el, scale);
  return textNode;
}

function createShapeNode(el: ShapeElement, scale: number): any | null {
  if (!el.svg) return null;
  try {
    const node = pixso.createNodeFromSvg(el.svg);
    if (!node) return null;
    const w = Math.max(1, Math.round(el.width * scale));
    const h = Math.max(1, Math.round(el.height * scale));
    node.x = Math.round(el.x * scale);
    node.y = Math.round(el.y * scale);
    try {
      node.resize(w, h);
    } catch {
      // Some SVG containers have locked aspect or zero child bounds
    }
    applyCommonProps(node, el, scale);
    return node;
  } catch (err) {
    console.warn("[pixso-io] SVG shape import failed:", el.name, err);
    return null;
  }
}

async function appendElementToParent(
  parent: any,
  el: SlideElement,
  scale: number
): Promise<number> {
  if (el.type === "group") {
    const grp = el as GroupElement;
    const createdChildren: any[] = [];
    let count = 0;
    for (const child of grp.children || []) {
      const beforeLen = parent.children?.length || 0;
      count += await appendElementToParent(parent, child, scale);
      const afterLen = parent.children?.length || 0;
      for (let k = beforeLen; k < afterLen; k++) {
        createdChildren.push(parent.children[k]);
      }
    }
    if (createdChildren.length >= 2) {
      try {
        const gNode = pixso.group(createdChildren, parent);
        if (grp.name) gNode.name = grp.name;
      } catch {
        // Leave children flat in parent if grouping fails
      }
    }
    return count;
  }

  let node: any = null;
  try {
    switch (el.type) {
      case "rect":
        node = createRectNode(el, scale);
        break;
      case "ellipse":
        node = createEllipseNode(el, scale);
        break;
      case "line":
      case "connector":
        node = createLineOrConnectorNode(el, scale);
        break;
      case "text":
        node = await createTextNode(el, scale);
        break;
      case "image":
        node = await createImageNode(el, scale);
        break;
      case "shape":
        node = createShapeNode(el, scale);
        break;
    }
  } catch (err) {
    console.warn("[pixso-io] Failed to create element:", el.type, el.name, err);
    return 0;
  }

  if (!node) return 0;
  try {
    parent.appendChild(node);
    return 1;
  } catch (err) {
    console.warn("[pixso-io] Failed to append node:", el.name, err);
    return 0;
  }
}

// ─── Slide Importer ─────────────────────────────────────────────────────────

export async function importSingleSlide(
  slide: SlideData,
  slideNum: number,
  options: ImportOptions
): Promise<number> {
  if (!activeSession) {
    beginImportSession(slide.width, slide.height, "Imported");
  }
  const session = activeSession!;
  const baseScale = options.scale || 1;
  const spacing = options.slideSpacing ?? 80;

  let frameW = Math.max(10, Math.round(slide.width * baseScale));
  let frameH = Math.max(10, Math.round(slide.height * baseScale));
  let scale = baseScale;
  let offsetX = 0;
  let offsetY = 0;

  if (options.boardSize && options.boardSize !== "original") {
    const m = options.boardSize.match(/^(\d+)x(\d+)$/i);
    if (m) {
      const targetW = parseInt(m[1], 10);
      const targetH = parseInt(m[2], 10);
      if (targetW >= 100 && targetH >= 100) {
        frameW = targetW;
        frameH = targetH;
        scale = Math.min(
          targetW / Math.max(1, slide.width),
          targetH / Math.max(1, slide.height)
        );
        offsetX = Math.round((targetW - slide.width * scale) / 2);
        offsetY = Math.round((targetH - slide.height * scale) / 2);
      }
    }
  }

  // Compute grid/row/column position
  let fx = session.startX;
  let fy = session.startY;
  const idx = slideNum - 1;
  if (options.layout === "vertical") {
    fy = session.startY + idx * (frameH + spacing);
  } else if (options.layout === "grid") {
    const cols = 3;
    const col = idx % cols;
    const row = Math.floor(idx / cols);
    fx = session.startX + col * (frameW + spacing);
    fy = session.startY + row * (frameH + spacing);
  } else {
    fx = session.startX + idx * (frameW + spacing);
  }

  const frame = pixso.createFrame();
  frame.name = slide.name || `${session.sourceName} · Slide ${slideNum}`;
  frame.x = Math.round(fx);
  frame.y = Math.round(fy);
  frame.resize(frameW, frameH);
  frame.clipsContent = true;

  // Slide background fill (image / gradient / solid / white default)
  if (slide.backgroundGradient) {
    frame.fills = gradientPaint(slide.backgroundGradient);
  } else if (slide.background) {
    frame.fills = solidPaint(slide.background, 1);
  } else {
    frame.fills = solidPaint("#FFFFFF", 1);
  }

  pixso.currentPage.appendChild(frame);
  session.createdFrames.push(frame);

  let elementCount = 0;

  // Optional slide background image sits at bottommost layer inside the frame
  if (slide.backgroundImage) {
    const bgNode = await createImageNode(
      {
        type: "image",
        name: "Slide Background",
        x: 0,
        y: 0,
        width: slide.width,
        height: slide.height,
        dataUrl: slide.backgroundImage,
        mimeType: "image/png",
      },
      scale
    );
    if (bgNode) {
      if (offsetX || offsetY) {
        bgNode.x += offsetX;
        bgNode.y += offsetY;
      }
      frame.appendChild(bgNode);
      elementCount++;
    }
  }

  for (const el of slide.elements || []) {
    const beforeLen = frame.children?.length || 0;
    elementCount += await appendElementToParent(frame, el, scale);
    if (offsetX || offsetY) {
      const afterLen = frame.children?.length || 0;
      for (let k = beforeLen; k < afterLen; k++) {
        frame.children[k].x += offsetX;
        frame.children[k].y += offsetY;
      }
    }
  }

  return elementCount;
}
