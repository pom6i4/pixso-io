/**
 * plugin.ts — Pixso QuickJS sandbox controller for Pixso IO.
 *
 * Reads frames, shapes, multi-segment rich text, images, and vector graphics
 * from the active Pixso document and streams SlideData[] to the UI iframe for
 * client-side .pptx generation.
 */

import {
  beginImportSession,
  finishImportSession,
  importSingleSlide,
} from "./pixso-importer";
import type {
  ExportFontPolicy,
  ExportMode,
  ExportOptions,
  ExportPreflight,
  ExportScope,
  FrameCandidate,
  GradientFill,
  PluginMessage,
  ShadowEffect,
  SlideData,
  SlideElement,
  SortOrder,
  TextRun,
  UIMessage,
} from "./types";

const SAFE_SYSTEM_FONTS = new Set([
  "arial",
  "calibri",
  "cambria",
  "consolas",
  "courier new",
  "georgia",
  "helvetica",
  "segoe ui",
  "tahoma",
  "times new roman",
  "trebuchet ms",
  "verdana",
]);

function isSystemFont(family?: string): boolean {
  if (!family) return true;
  return SAFE_SYSTEM_FONTS.has(family.trim().toLowerCase());
}

function isIgnoredLayerName(name?: string): boolean {
  return /^\s*(#ignore|\[ignore\])/i.test(name || "");
}

function isNotesLayerName(name?: string): boolean {
  return /^\s*(#notes|\[notes\])/i.test(name || "");
}

function hasTextDescendant(node: any): boolean {
  if (!node || node.visible === false) return false;
  if (node.type === "TEXT" && !isNotesLayerName(node.name) && !isIgnoredLayerName(node.name)) {
    return true;
  }
  const ch: any[] = Array.isArray(node.children) ? node.children : [];
  for (const c of ch) {
    if (hasTextDescendant(c)) return true;
  }
  return false;
}

// ── Binary / Color Helpers (QuickJS has no btoa/atob) ────────────────────────

const B64_CHARS =
  "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

function uint8ToBase64(bytes: Uint8Array): string {
  const len = bytes.length;
  let out = "";
  for (let i = 0; i < len; i += 3) {
    const b1 = bytes[i];
    const b2 = i + 1 < len ? bytes[i + 1] : 0;
    const b3 = i + 2 < len ? bytes[i + 2] : 0;
    const triplet = (b1 << 16) | (b2 << 8) | b3;
    out += B64_CHARS[(triplet >> 18) & 63];
    out += B64_CHARS[(triplet >> 12) & 63];
    out += i + 1 < len ? B64_CHARS[(triplet >> 6) & 63] : "=";
    out += i + 2 < len ? B64_CHARS[triplet & 63] : "=";
  }
  return out;
}

function detectImageMime(bytes: Uint8Array): string {
  if (bytes.length >= 4) {
    if (
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47
    ) {
      return "image/png";
    }
    if (bytes[0] === 0xff && bytes[1] === 0xd8) {
      return "image/jpeg";
    }
    if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
      return "image/gif";
    }
    if (
      bytes[0] === 0x52 &&
      bytes[1] === 0x49 &&
      bytes[2] === 0x46 &&
      bytes[3] === 0x46
    ) {
      return "image/webp";
    }
  }
  return "image/png";
}

function rgbToHex(color: { r: number; g: number; b: number } | undefined): string {
  if (!color) return "#000000";
  const toByte = (v: number) =>
    Math.max(0, Math.min(255, Math.round((v || 0) * 255)))
      .toString(16)
      .padStart(2, "0");
  return `#${toByte(color.r)}${toByte(color.g)}${toByte(color.b)}`.toUpperCase();
}

function post(msg: PluginMessage): void {
  pixso.ui.postMessage(msg);
}

// ── Geometry & Paint Extraction ──────────────────────────────────────────────

function getNodeBounds(node: any): { x: number; y: number; width: number; height: number } {
  if (node.absoluteBoundingBox) {
    const b = node.absoluteBoundingBox;
    return {
      x: b.x ?? 0,
      y: b.y ?? 0,
      width: b.width ?? node.width ?? 0,
      height: b.height ?? node.height ?? 0,
    };
  }
  if (node.absoluteTransform && Array.isArray(node.absoluteTransform)) {
    const m = node.absoluteTransform;
    return {
      x: m[0]?.[2] ?? node.x ?? 0,
      y: m[1]?.[2] ?? node.y ?? 0,
      width: node.width ?? 0,
      height: node.height ?? 0,
    };
  }
  return {
    x: node.x ?? 0,
    y: node.y ?? 0,
    width: node.width ?? 0,
    height: node.height ?? 0,
  };
}

/**
 * Computes exact unrotated box + clockwise rotation (degrees) for PowerPoint center-pivot placement.
 * Avoids AABB inflation/drift on rotated shapes.
 */
function getNodePlacement(node: any): {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number;
} {
  const m = node.absoluteTransform;
  if (
    Array.isArray(m) &&
    Array.isArray(m[0]) &&
    Array.isArray(m[1]) &&
    typeof node.width === "number" &&
    typeof node.height === "number"
  ) {
    const a = m[0][0] ?? 1;
    const c = m[0][1] ?? 0;
    const tx = m[0][2] ?? 0;
    const b = m[1][0] ?? 0;
    const d = m[1][1] ?? 1;
    const ty = m[1][2] ?? 0;

    const rotDeg = (Math.atan2(b, a) * 180) / Math.PI;
    if (Math.abs(rotDeg) >= 0.05) {
      const w = node.width;
      const h = node.height;
      const cx = tx + a * (w / 2) + c * (h / 2);
      const cy = ty + b * (w / 2) + d * (h / 2);
      return {
        x: cx - w / 2,
        y: cy - h / 2,
        width: w,
        height: h,
        rotation: Math.round(rotDeg * 100) / 100,
      };
    }
  }
  const b = getNodeBounds(node);
  return { x: b.x, y: b.y, width: b.width, height: b.height, rotation: 0 };
}

function getVisiblePaints(paints: any): any[] {
  if (!Array.isArray(paints)) return [];
  return paints.filter((p) => p && p.visible !== false);
}

function extractSolidPaint(paints: any): { color: string; opacity: number } | null {
  const visible = getVisiblePaints(paints);
  for (let i = visible.length - 1; i >= 0; i--) {
    const p = visible[i];
    if (p.type === "SOLID" && p.color) {
      return {
        color: rgbToHex(p.color),
        opacity: p.opacity ?? 1,
      };
    }
  }
  return null;
}

function extractGradientAngle(transform: any): number {
  if (!Array.isArray(transform) || !Array.isArray(transform[0]) || !Array.isArray(transform[1])) {
    return 0;
  }
  // Pixso/Figma gradientTransform maps UV [0..1] -> gradient space (stop 0 at x=0, stop 1 at x=1).
  // Invert 2x2 linear part [[a, c], [b, d]] to get UV direction vector of gradient axis (1, 0):
  const a = transform[0][0] ?? 1;
  const c = transform[0][1] ?? 0;
  const b = transform[1][0] ?? 0;
  const d = transform[1][1] ?? 1;
  const det = a * d - b * c;
  if (Math.abs(det) < 1e-6) return 0;
  const ux = d / det;
  const uy = -b / det;
  let deg = (Math.atan2(uy, ux) * 180) / Math.PI;
  if (deg < 0) deg += 360;
  return Math.round(deg * 10) / 10;
}

function extractGradientPaint(paints: any): GradientFill | null {
  const visible = getVisiblePaints(paints);
  for (let i = visible.length - 1; i >= 0; i--) {
    const p = visible[i];
    if (
      (p.type === "GRADIENT_LINEAR" || p.type === "GRADIENT_RADIAL") &&
      Array.isArray(p.gradientStops) &&
      p.gradientStops.length >= 2
    ) {
      return {
        type: p.type === "GRADIENT_RADIAL" ? "radial" : "linear",
        angle:
          p.type === "GRADIENT_LINEAR"
            ? extractGradientAngle(p.gradientTransform)
            : undefined,
        stops: p.gradientStops.map((s: any) => ({
          color: rgbToHex(s.color),
          position: Math.round((s.position ?? 0) * 100),
          opacity: (s.color?.a ?? 1) * (p.opacity ?? 1),
        })),
      };
    }
  }
  return null;
}

function extractImagePaint(paints: any): any | null {
  const visible = getVisiblePaints(paints);
  for (let i = visible.length - 1; i >= 0; i--) {
    if (visible[i].type === "IMAGE" && visible[i].imageHash) {
      return visible[i];
    }
  }
  return null;
}

function extractDropShadow(node: any): ShadowEffect | undefined {
  if (!Array.isArray(node.effects)) return undefined;
  const eff = node.effects.find(
    (e: any) => e && e.visible !== false && e.type === "DROP_SHADOW"
  );
  if (!eff) return undefined;
  return {
    color: rgbToHex(eff.color),
    opacity: eff.color?.a ?? 0.25,
    blurRadius: eff.radius ?? 4,
    offsetX: eff.offset?.x ?? 0,
    offsetY: eff.offset?.y ?? 2,
  };
}

function hasComplexVisualEffects(node: any): boolean {
  if (!Array.isArray(node.effects)) return false;
  return node.effects.some(
    (e: any) =>
      e &&
      e.visible !== false &&
      (e.type === "LAYER_BLUR" ||
        e.type === "BACKGROUND_BLUR" ||
        e.type === "INNER_SHADOW")
  );
}

function getCornerRadius(node: any): number | undefined {
  if (typeof node.cornerRadius === "number" && node.cornerRadius > 0) {
    return node.cornerRadius;
  }
  const corners = [
    node.topLeftRadius,
    node.topRightRadius,
    node.bottomRightRadius,
    node.bottomLeftRadius,
  ].filter((v) => typeof v === "number" && v > 0);
  if (corners.length > 0) {
    return Math.round(corners.reduce((a, b) => a + b, 0) / corners.length);
  }
  return undefined;
}

function isBoldStyle(styleName: string): boolean {
  return /bold|black|heavy|semibold|semi bold|demibold|extrabold|medium/i.test(
    styleName || ""
  );
}

function isItalicStyle(styleName: string): boolean {
  return /italic|oblique/i.test(styleName || "");
}

function applyTextCase(text: string, textCase: string | undefined): string {
  if (textCase === "UPPER") return text.toUpperCase();
  if (textCase === "LOWER") return text.toLowerCase();
  return text;
}

function parsePngDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (
    bytes.length < 24 ||
    bytes[0] !== 0x89 ||
    bytes[1] !== 0x50 ||
    bytes[2] !== 0x4e ||
    bytes[3] !== 0x47
  ) {
    return null;
  }
  const width =
    ((bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19]) >>> 0;
  const height =
    ((bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23]) >>> 0;
  if (width <= 0 || height <= 0) return null;
  return { width, height };
}

async function exportNodeAsPngWithDims(
  node: any,
  scale: number
): Promise<{ dataUrl: string; logicalWidth?: number; logicalHeight?: number } | null> {
  try {
    const bytes: Uint8Array = await node.exportAsync({
      format: "PNG",
      constraint: { type: "SCALE", value: scale },
    });
    if (!bytes || bytes.length === 0) return null;
    const dims = parsePngDimensions(bytes);
    return {
      dataUrl: `data:image/png;base64,${uint8ToBase64(bytes)}`,
      logicalWidth: dims ? dims.width / scale : undefined,
      logicalHeight: dims ? dims.height / scale : undefined,
    };
  } catch (err) {
    console.warn("[pixso-io] exportAsync PNG failed for", node.name, err);
    return null;
  }
}

async function exportNodeAsPngDataUrl(
  node: any,
  scale: number
): Promise<string | null> {
  const res = await exportNodeAsPngWithDims(node, scale);
  return res ? res.dataUrl : null;
}

async function exportImageHashToDataUrl(
  imageHash: string
): Promise<{ dataUrl: string; mimeType: string } | null> {
  try {
    const img = pixso.getImageByHash(imageHash);
    if (!img) return null;
    const bytes: Uint8Array = await img.getBytesAsync();
    if (!bytes || bytes.length === 0) return null;
    const mimeType = detectImageMime(bytes);
    return {
      dataUrl: `data:${mimeType};base64,${uint8ToBase64(bytes)}`,
      mimeType,
    };
  } catch (err) {
    console.warn("[pixso-io] getImageByHash failed:", err);
    return null;
  }
}

// ── Frame Discovery ──────────────────────────────────────────────────────────

const SLIDE_CONTAINER_TYPES = new Set([
  "FRAME",
  "COMPONENT",
  "COMPONENT_SET",
  "INSTANCE",
  "SECTION",
]);

function sortFrameList(frames: FrameCandidate[], order: SortOrder): FrameCandidate[] {
  const copy = [...frames];
  if (order === "name") {
    return copy.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
  }
  if (order === "reading") {
    // Sort top-to-bottom by rows (with 120px row tolerance), then left-to-right
    return copy.sort((a, b) => {
      if (Math.abs(a.y - b.y) > 120) return a.y - b.y;
      return a.x - b.x;
    });
  }
  return copy;
}

function collectPageFrames(page: any, selSet: Set<string>): FrameCandidate[] {
  const pageFrames: FrameCandidate[] = [];
  for (const child of page.children || []) {
    if (child.visible === false) continue;
    if (!SLIDE_CONTAINER_TYPES.has(child.type)) continue;
    const bounds = getNodeBounds(child);
    if (bounds.width < 10 || bounds.height < 10) continue;
    pageFrames.push({
      id: child.id,
      name: child.name || "Untitled Frame",
      type: child.type,
      width: Math.round(bounds.width),
      height: Math.round(bounds.height),
      x: Math.round(bounds.x),
      y: Math.round(bounds.y),
      selected: selSet.has(child.id),
      pageId: page.id,
      pageName: page.name || "Page",
    });
  }
  return sortFrameList(pageFrames, "reading");
}

function scanNodesForPreflight(nodes: any[]): ExportPreflight {
  const customFonts = new Set<string>();
  const systemFonts = new Set<string>();
  let maskCount = 0;
  let blurCount = 0;
  let notesCount = 0;
  let ignoredCount = 0;

  const walk = (n: any) => {
    if (!n || n.visible === false) return;
    if (isIgnoredLayerName(n.name)) {
      ignoredCount++;
      return;
    }
    if (n.type === "TEXT" && isNotesLayerName(n.name)) {
      notesCount++;
      return;
    }
    if (n.isMask === true) maskCount++;
    if (hasComplexVisualEffects(n)) blurCount++;

    if (n.type === "TEXT") {
      try {
        const segs =
          typeof n.getStyledTextSegments === "function"
            ? n.getStyledTextSegments(["fontName"])
            : null;
        if (Array.isArray(segs) && segs.length > 0) {
          for (const s of segs) {
            const fam = s.fontName?.family;
            if (fam) {
              if (isSystemFont(fam)) systemFonts.add(fam);
              else customFonts.add(fam);
            }
          }
        } else if (n.fontName && typeof n.fontName === "object" && n.fontName.family) {
          const fam = n.fontName.family;
          if (isSystemFont(fam)) systemFonts.add(fam);
          else customFonts.add(fam);
        } else if (typeof n.getRangeFontName === "function" && typeof n.characters === "string") {
          const len = Math.min(n.characters.length, 400);
          for (let i = 0; i < len; i++) {
            const fn = n.getRangeFontName(i, i + 1);
            if (fn && typeof fn === "object" && fn.family) {
              if (isSystemFont(fn.family)) systemFonts.add(fn.family);
              else customFonts.add(fn.family);
            }
          }
        }
      } catch {
        // Ignore font read error
      }
      return;
    }

    if (Array.isArray(n.children)) {
      for (const ch of n.children) walk(ch);
    }
  };

  for (const root of nodes) {
    if (typeof root?.description === "string" && root.description.trim()) {
      notesCount++;
    }
    walk(root);
  }

  return {
    customFonts: Array.from(customFonts).sort(),
    systemFonts: Array.from(systemFonts).sort(),
    maskCount,
    blurCount,
    notesCount,
    ignoredCount,
  };
}

function collectFrameCandidates(scope: ExportScope = "currentPage"): {
  pageName: string;
  pageCount: number;
  scope: ExportScope;
  fileName: string;
  frames: FrameCandidate[];
  selectionIds: string[];
  preflight: ExportPreflight;
} {
  const currentPage = pixso.currentPage;
  const allPages: any[] = Array.isArray(pixso.root?.children)
    ? pixso.root.children
    : [currentPage];
  const selSet = new Set<string>(
    (currentPage.selection || []).map((n: any) => n.id)
  );

  let frames: FrameCandidate[] = [];
  const rawFrameNodes: any[] = [];
  if (scope === "allPages") {
    for (const pg of allPages) {
      const pgSel = pg.id === currentPage.id ? selSet : new Set<string>();
      frames.push(...collectPageFrames(pg, pgSel));
      for (const ch of pg.children || []) {
        if (ch.visible !== false && SLIDE_CONTAINER_TYPES.has(ch.type)) {
          rawFrameNodes.push(ch);
        }
      }
    }
  } else {
    frames = collectPageFrames(currentPage, selSet);
    for (const ch of currentPage.children || []) {
      if (ch.visible !== false && SLIDE_CONTAINER_TYPES.has(ch.type)) {
        rawFrameNodes.push(ch);
      }
    }
  }

  return {
    pageName: currentPage.name || "Page 1",
    pageCount: allPages.length,
    scope,
    fileName: (pixso.root && pixso.root.name) || currentPage.name || "Presentation",
    frames,
    selectionIds: Array.from(selSet),
    preflight: scanNodesForPreflight(rawFrameNodes),
  };
}

// ── Node -> SlideElement Conversion ──────────────────────────────────────────

function extractRunsViaRangeApi(node: any, rawText: string): TextRun[] | undefined {
  const len = rawText.length;
  if (len === 0 || len > 5000) return undefined;
  const hasRangeFills = typeof node.getRangeFills === "function";
  const hasRangeFont = typeof node.getRangeFontName === "function";
  const hasRangeSize = typeof node.getRangeFontSize === "function";
  if (!hasRangeFills && !hasRangeFont && !hasRangeSize) return undefined;

  const hasRangeDeco = typeof node.getRangeTextDecoration === "function";
  const hasRangeLs = typeof node.getRangeLetterSpacing === "function";
  const hasRangeCase = typeof node.getRangeTextCase === "function";

  const nodeFill = extractSolidPaint(node.fills);
  const nodeFont =
    node.fontName && typeof node.fontName === "object" ? node.fontName : null;
  const nodeSize = typeof node.fontSize === "number" ? node.fontSize : 14;
  const nodeDeco =
    typeof node.textDecoration === "string" ? node.textDecoration : "NONE";
  const nodeCase = typeof node.textCase === "string" ? node.textCase : undefined;

  const runs: TextRun[] = [];
  let prevKey = "";

  for (let i = 0; i < len; i++) {
    let fn = nodeFont;
    if (!fn && hasRangeFont) {
      try {
        const r = node.getRangeFontName(i, i + 1);
        if (r && typeof r === "object") fn = r;
      } catch {
        // ignore
      }
    }

    let fontSize = nodeSize;
    if (typeof node.fontSize !== "number" && hasRangeSize) {
      try {
        const r = node.getRangeFontSize(i, i + 1);
        if (typeof r === "number") fontSize = r;
      } catch {
        // ignore
      }
    }

    let fill = nodeFill;
    if (!fill && hasRangeFills) {
      try {
        fill = extractSolidPaint(node.getRangeFills(i, i + 1));
      } catch {
        // ignore
      }
    }

    let deco = nodeDeco;
    if (typeof node.textDecoration !== "string" && hasRangeDeco) {
      try {
        const r = node.getRangeTextDecoration(i, i + 1);
        if (typeof r === "string") deco = r;
      } catch {
        // ignore
      }
    }

    let tc = nodeCase;
    if (typeof node.textCase !== "string" && hasRangeCase) {
      try {
        const r = node.getRangeTextCase(i, i + 1);
        if (typeof r === "string") tc = r;
      } catch {
        // ignore
      }
    }

    let charSpacingPx: number | undefined;
    if (hasRangeLs) {
      try {
        const ls =
          node.letterSpacing && typeof node.letterSpacing === "object"
            ? node.letterSpacing
            : node.getRangeLetterSpacing(i, i + 1);
        if (ls && typeof ls.value === "number" && ls.value !== 0) {
          charSpacingPx =
            ls.unit === "PERCENT" ? (ls.value / 100) * fontSize : ls.value;
        }
      } catch {
        // ignore
      }
    }

    const family = fn?.family || "Inter";
    const style = fn?.style || "";
    const bold = isBoldStyle(style);
    const italic = isItalicStyle(style);
    const underline = deco === "UNDERLINE";
    const strike = deco === "STRIKETHROUGH";
    const color = fill?.color || "#000000";
    const opacity = fill?.opacity ?? 1;
    const ch = applyTextCase(rawText[i], tc);

    const key = `${family}|${fontSize}|${bold}|${italic}|${underline}|${strike}|${color}|${opacity}|${charSpacingPx ?? ""}`;
    if (runs.length > 0 && key === prevKey) {
      runs[runs.length - 1].text += ch;
    } else {
      runs.push({
        text: ch,
        fontSize,
        fontFamily: family,
        bold,
        italic,
        underline,
        strike,
        color,
        opacity,
        charSpacing: charSpacingPx,
      });
      prevKey = key;
    }
  }

  return runs.length > 0 ? runs : undefined;
}

function extractTextElement(
  node: any,
  relX: number,
  relY: number,
  width: number,
  height: number,
  inheritedOpacity: number
): SlideElement | null {
  const rawText: string = node.characters ?? "";
  if (!rawText.trim()) return null;

  const hAlignMap: Record<string, "left" | "center" | "right" | "justify"> = {
    LEFT: "left",
    CENTER: "center",
    RIGHT: "right",
    JUSTIFIED: "justify",
  };
  const vAlignMap: Record<string, "top" | "middle" | "bottom"> = {
    TOP: "top",
    CENTER: "middle",
    BOTTOM: "bottom",
  };

  let runs: TextRun[] | undefined;
  try {
    if (typeof node.getStyledTextSegments === "function") {
      const segs = node.getStyledTextSegments([
        "fontName",
        "fontSize",
        "fills",
        "textDecoration",
        "letterSpacing",
        "textCase",
      ]);
      if (Array.isArray(segs) && segs.length > 0) {
        runs = segs.map((seg: any) => {
          const fill = extractSolidPaint(seg.fills);
          const fontSize = typeof seg.fontSize === "number" ? seg.fontSize : 14;
          let charSpacingPx: number | undefined;
          if (seg.letterSpacing && typeof seg.letterSpacing.value === "number") {
            charSpacingPx =
              seg.letterSpacing.unit === "PERCENT"
                ? (seg.letterSpacing.value / 100) * fontSize
                : seg.letterSpacing.value;
          }
          return {
            text: applyTextCase(seg.characters ?? "", seg.textCase),
            fontSize,
            fontFamily: seg.fontName?.family || "Inter",
            bold: isBoldStyle(seg.fontName?.style),
            italic: isItalicStyle(seg.fontName?.style),
            underline: seg.textDecoration === "UNDERLINE",
            strike: seg.textDecoration === "STRIKETHROUGH",
            color: fill?.color || "#000000",
            opacity: fill?.opacity ?? 1,
            charSpacing: charSpacingPx,
          };
        });
      }
    }
  } catch {
    runs = undefined;
  }

  // Fallback for Pixso runtimes where getStyledTextSegments is absent or throws on some fields
  if (!runs || runs.length === 0) {
    const isMixed =
      !Array.isArray(node.fills) ||
      typeof node.fontSize !== "number" ||
      !node.fontName ||
      typeof node.fontName !== "object" ||
      typeof node.textDecoration !== "string";
    if (isMixed) {
      runs = extractRunsViaRangeApi(node, rawText);
    }
  }

  const fallbackFill = extractSolidPaint(node.fills);
  const baseFontSize = typeof node.fontSize === "number" ? node.fontSize : 14;
  const baseFamily =
    node.fontName && typeof node.fontName === "object"
      ? node.fontName.family
      : runs?.[0]?.fontFamily || "Inter";
  const baseStyle =
    node.fontName && typeof node.fontName === "object" ? node.fontName.style : "";

  let lineHeightPx: number | undefined;
  if (node.lineHeight && typeof node.lineHeight === "object") {
    if (node.lineHeight.unit === "PIXELS") {
      lineHeightPx = node.lineHeight.value;
    } else if (node.lineHeight.unit === "PERCENT") {
      lineHeightPx = (node.lineHeight.value / 100) * baseFontSize;
    }
  }

  const finalText =
    typeof node.textCase === "string"
      ? applyTextCase(rawText, node.textCase)
      : rawText;

  return {
    type: "text",
    name: node.name || "Text",
    x: relX,
    y: relY,
    width,
    height,
    rotation: node.rotation ? -node.rotation : 0,
    opacity: inheritedOpacity,
    shadow: extractDropShadow(node),
    text: finalText,
    runs,
    fontSize: runs?.[0]?.fontSize || baseFontSize,
    fontFamily: baseFamily,
    color: fallbackFill?.color || runs?.[0]?.color || "#000000",
    bold: runs?.[0]?.bold ?? isBoldStyle(baseStyle),
    italic: runs?.[0]?.italic ?? isItalicStyle(baseStyle),
    underline: node.textDecoration === "UNDERLINE",
    align: hAlignMap[node.textAlignHorizontal] || "left",
    verticalAlign: vAlignMap[node.textAlignVertical] || "top",
    lineHeight: lineHeightPx,
  };
}

function shouldOutlineTextNode(
  node: any,
  txt: SlideElement,
  fontPolicy: ExportFontPolicy
): boolean {
  if (fontPolicy !== "curves_custom" && fontPolicy !== "curves_headings") {
    return false;
  }
  if (txt.type !== "text") return false;
  const families: string[] = [];
  if (txt.runs && txt.runs.length > 0) {
    for (const r of txt.runs) {
      if (r.fontFamily) families.push(r.fontFamily);
    }
  } else if (txt.fontFamily) {
    families.push(txt.fontFamily);
  }
  const hasCustomFont = families.some((f) => !isSystemFont(f));
  if (!hasCustomFont) return false;
  if (fontPolicy === "curves_custom") return true;
  // curves_headings: outline custom-font headings >= 24px
  const maxSize =
    txt.runs && txt.runs.length > 0
      ? Math.max(...txt.runs.map((r) => r.fontSize || txt.fontSize))
      : txt.fontSize;
  return maxSize >= 24;
}

async function collectNodeElements(
  node: any,
  slideOrigin: { x: number; y: number },
  inheritedOpacity: number,
  mode: ExportMode,
  rasterScale: number,
  fontPolicy: ExportFontPolicy,
  out: SlideElement[],
  notesOut: string[]
): Promise<void> {
  if (!node || node.visible === false) return;
  if (isIgnoredLayerName(node.name)) return;
  const opacity = inheritedOpacity * (node.opacity ?? 1);
  if (opacity <= 0.001) return;

  const placement = getNodePlacement(node);
  const aabb = getNodeBounds(node);
  const relX = placement.x - slideOrigin.x;
  const relY = placement.y - slideOrigin.y;
  const w = placement.width;
  const h = placement.height;
  const rot = placement.rotation;

  // Skip degenerate invisible nodes (except lines where one axis may be 0)
  if (node.type !== "LINE" && (w < 0.5 || h < 0.5)) return;

  // 1. Text nodes — Speaker Notes (#notes), outlined curves, or native editable text
  if (node.type === "TEXT") {
    if (isNotesLayerName(node.name)) {
      const noteText = String(node.characters || "").trim();
      if (noteText) notesOut.push(noteText);
      return;
    }
    const txt = extractTextElement(node, relX, relY, w, h, opacity);
    if (!txt) return;
    if (shouldOutlineTextNode(node, txt, fontPolicy)) {
      const effScale = Math.max(2, rasterScale);
      const pngRes = await exportNodeAsPngWithDims(node, effScale);
      if (pngRes) {
        const outW =
          pngRes.logicalWidth && pngRes.logicalWidth > 1
            ? pngRes.logicalWidth
            : aabb.width;
        const outH =
          pngRes.logicalHeight && pngRes.logicalHeight > 1
            ? pngRes.logicalHeight
            : aabb.height;
        let outX = aabb.x - slideOrigin.x;
        let outY = aabb.y - slideOrigin.y;
        if (node.textAlignHorizontal === "CENTER") {
          outX += (aabb.width - outW) / 2;
        } else if (node.textAlignHorizontal === "RIGHT") {
          outX += aabb.width - outW;
        }
        if (node.textAlignVertical === "CENTER") {
          outY += (aabb.height - outH) / 2;
        } else if (node.textAlignVertical === "BOTTOM") {
          outY += aabb.height - outH;
        }
        out.push({
          type: "image",
          name: `${node.name || "Text"} (Outlined)`,
          x: outX,
          y: outY,
          width: outW,
          height: outH,
          opacity,
          dataUrl: pngRes.dataUrl,
          mimeType: "image/png",
        });
        return;
      }
    }
    if (rot) txt.rotation = rot;
    out.push(txt);
    return;
  }

  // 2. Lines
  if (node.type === "LINE") {
    const stroke = extractSolidPaint(node.strokes);
    if (stroke) {
      out.push({
        type: "line",
        name: node.name || "Line",
        x: aabb.x - slideOrigin.x,
        y: aabb.y - slideOrigin.y,
        x2: aabb.x - slideOrigin.x + aabb.width,
        y2: aabb.y - slideOrigin.y + aabb.height,
        width: Math.max(aabb.width, 1),
        height: Math.max(aabb.height, 1),
        opacity,
        stroke: stroke.color,
        strokeOpacity: stroke.opacity,
        strokeWidth: typeof node.strokeWeight === "number" ? node.strokeWeight : 1,
      });
    }
    return;
  }

  // 3. Containers (FRAME / GROUP / COMPONENT / INSTANCE / SECTION)
  if (
    node.type === "FRAME" ||
    node.type === "GROUP" ||
    node.type === "COMPONENT" ||
    node.type === "INSTANCE" ||
    node.type === "SECTION"
  ) {
    const children: any[] = Array.isArray(node.children) ? node.children : [];

    // Masked group / frame without editable text -> export as crisp masked PNG
    const hasMaskChild = children.some((ch) => ch && ch.visible !== false && ch.isMask === true);
    if (hasMaskChild && !hasTextDescendant(node)) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Masked Graphic",
          x: aabb.x - slideOrigin.x,
          y: aabb.y - slideOrigin.y,
          width: aabb.width,
          height: aabb.height,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
        return;
      }
    }

    // Detect pure vector icon/logo container (only vector primitives inside, no text/images)
    const hasOnlyVectors =
      mode === "hybrid" &&
      children.length > 0 &&
      children.every((ch) =>
        ["VECTOR", "BOOLEAN_OPERATION", "STAR", "POLYGON", "LINE"].includes(ch.type)
      ) &&
      !extractSolidPaint(node.fills) &&
      !extractGradientPaint(node.fills) &&
      !extractSolidPaint(node.strokes);

    if (hasOnlyVectors) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Vector Graphic",
          x: aabb.x - slideOrigin.x,
          y: aabb.y - slideOrigin.y,
          width: aabb.width,
          height: aabb.height,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
        return;
      }
    }

    // If this container itself has visible fill/stroke/image/shadow, emit its background rect first
    // NOTE: Even if container has a gradient, we emit the gradient rect background and STILL recurse
    // into child text/layers so text inside gradient cards remains 100% editable in PowerPoint!
    if (node.type !== "GROUP") {
      const imgPaint = extractImagePaint(node.fills);
      const solidFill = extractSolidPaint(node.fills);
      const gradFill = extractGradientPaint(node.fills);
      const stroke = extractSolidPaint(node.strokes);
      const shadow = extractDropShadow(node);
      const radius = getCornerRadius(node);

      if (imgPaint) {
        const needsCropRender =
          !hasTextDescendant(node) &&
          (imgPaint.scaleMode === "FILL" ||
            imgPaint.scaleMode === "CROP" ||
            imgPaint.scaleMode === "TILE" ||
            Boolean(radius && radius > 0));
        if (needsCropRender) {
          const png = await exportNodeAsPngDataUrl(node, rasterScale);
          if (png) {
            out.push({
              type: "image",
              name: node.name || "Frame Image",
              x: aabb.x - slideOrigin.x,
              y: aabb.y - slideOrigin.y,
              width: aabb.width,
              height: aabb.height,
              opacity,
              dataUrl: png,
              mimeType: "image/png",
            });
            return;
          }
        }
        const imgData = await exportImageHashToDataUrl(imgPaint.imageHash);
        if (imgData) {
          out.push({
            type: "image",
            name: node.name || "Frame Image",
            x: relX,
            y: relY,
            width: w,
            height: h,
            rotation: rot,
            opacity,
            dataUrl: imgData.dataUrl,
            mimeType: imgData.mimeType,
          });
        }
      } else if (solidFill || gradFill || stroke || shadow) {
        // Only rasterize entire frame when it has blur effects AND no text children
        if (mode === "hybrid" && hasComplexVisualEffects(node) && !hasTextDescendant(node)) {
          const png = await exportNodeAsPngDataUrl(node, rasterScale);
          if (png) {
            out.push({
              type: "image",
              name: node.name || "Styled Frame",
              x: aabb.x - slideOrigin.x,
              y: aabb.y - slideOrigin.y,
              width: aabb.width,
              height: aabb.height,
              opacity,
              dataUrl: png,
              mimeType: "image/png",
            });
            return;
          }
        }
        out.push({
          type: "rect",
          name: node.name || "Frame",
          x: relX,
          y: relY,
          width: w,
          height: h,
          rotation: rot,
          opacity,
          fill: solidFill?.color,
          fillOpacity: solidFill?.opacity,
          gradient: gradFill || undefined,
          cornerRadius: radius,
          stroke: stroke?.color,
          strokeOpacity: stroke?.opacity,
          strokeWidth: typeof node.strokeWeight === "number" ? node.strokeWeight : 1,
          shadow,
        });
      }
    }

    // Recurse through children in Z-order
    for (const child of children) {
      await collectNodeElements(
        child,
        slideOrigin,
        opacity,
        mode,
        rasterScale,
        fontPolicy,
        out,
        notesOut
      );
    }
    return;
  }

  // 4. Rectangles
  if (node.type === "RECTANGLE") {
    const imgPaint = extractImagePaint(node.fills);
    if (imgPaint) {
      // Preserve exact aspect-ratio cropping (FILL/CROP/TILE) and rounded corners via Pixso PNG render
      const radius = getCornerRadius(node);
      const needsRenderedCrop =
        imgPaint.scaleMode === "FILL" ||
        imgPaint.scaleMode === "CROP" ||
        imgPaint.scaleMode === "TILE" ||
        Boolean(radius && radius > 0) ||
        Math.abs(rot) >= 0.05;
      if (needsRenderedCrop) {
        const png = await exportNodeAsPngDataUrl(node, rasterScale);
        if (png) {
          out.push({
            type: "image",
            name: node.name || "Image",
            x: aabb.x - slideOrigin.x,
            y: aabb.y - slideOrigin.y,
            width: aabb.width,
            height: aabb.height,
            opacity,
            dataUrl: png,
            mimeType: "image/png",
          });
          return;
        }
      }
      const imgData = await exportImageHashToDataUrl(imgPaint.imageHash);
      if (imgData) {
        out.push({
          type: "image",
          name: node.name || "Image",
          x: relX,
          y: relY,
          width: w,
          height: h,
          rotation: rot,
          opacity,
          dataUrl: imgData.dataUrl,
          mimeType: imgData.mimeType,
        });
        return;
      }
    }

    const solidFill = extractSolidPaint(node.fills);
    const gradFill = extractGradientPaint(node.fills);
    const stroke = extractSolidPaint(node.strokes);

    if (mode === "hybrid" && (gradFill || hasComplexVisualEffects(node))) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Rectangle",
          x: aabb.x - slideOrigin.x,
          y: aabb.y - slideOrigin.y,
          width: aabb.width,
          height: aabb.height,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
        return;
      }
    }

    out.push({
      type: "rect",
      name: node.name || "Rectangle",
      x: relX,
      y: relY,
      width: w,
      height: h,
      rotation: rot,
      opacity,
      fill: solidFill?.color,
      fillOpacity: solidFill?.opacity,
      gradient: gradFill || undefined,
      cornerRadius: getCornerRadius(node),
      stroke: stroke?.color,
      strokeOpacity: stroke?.opacity,
      strokeWidth: typeof node.strokeWeight === "number" ? node.strokeWeight : 1,
      shadow: extractDropShadow(node),
    });
    return;
  }

  // 5. Ellipses
  if (node.type === "ELLIPSE") {
    const imgPaint = extractImagePaint(node.fills);
    if (imgPaint) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Ellipse Image",
          x: aabb.x - slideOrigin.x,
          y: aabb.y - slideOrigin.y,
          width: aabb.width,
          height: aabb.height,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
        return;
      }
    }

    const solidFill = extractSolidPaint(node.fills);
    const gradFill = extractGradientPaint(node.fills);
    const stroke = extractSolidPaint(node.strokes);

    if (mode === "hybrid" && (gradFill || hasComplexVisualEffects(node))) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Ellipse",
          x: aabb.x - slideOrigin.x,
          y: aabb.y - slideOrigin.y,
          width: aabb.width,
          height: aabb.height,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
        return;
      }
    }

    out.push({
      type: "ellipse",
      name: node.name || "Ellipse",
      x: relX,
      y: relY,
      width: w,
      height: h,
      rotation: rot,
      opacity,
      fill: solidFill?.color,
      fillOpacity: solidFill?.opacity,
      gradient: gradFill || undefined,
      stroke: stroke?.color,
      strokeOpacity: stroke?.opacity,
      strokeWidth: typeof node.strokeWeight === "number" ? node.strokeWeight : 1,
      shadow: extractDropShadow(node),
    });
    return;
  }

  // 6. Vectors, Stars, Polygons, Boolean Operations
  if (
    node.type === "VECTOR" ||
    node.type === "STAR" ||
    node.type === "POLYGON" ||
    node.type === "BOOLEAN_OPERATION"
  ) {
    if (mode === "hybrid") {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || node.type,
          x: relX,
          y: relY,
          width: w,
          height: h,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
        return;
      }
    }

    // Editable mode: try native SVG export for customGeometry conversion
    try {
      const svg: string = await node.exportAsync({ format: "SVG_STRING" });
      const solidFill = extractSolidPaint(node.fills);
      const stroke = extractSolidPaint(node.strokes);
      if (svg && typeof svg === "string") {
        out.push({
          type: "shape",
          name: node.name || node.type,
          x: relX,
          y: relY,
          width: w,
          height: h,
          rotation: node.rotation ? -node.rotation : 0,
          opacity,
          svg,
          fill: solidFill?.color,
          fillOpacity: solidFill?.opacity,
          noFill: !solidFill,
          stroke: stroke?.color,
          strokeWidth: typeof node.strokeWeight === "number" ? node.strokeWeight : 1,
          shadow: extractDropShadow(node),
        });
        return;
      }
    } catch {
      // Fallback to PNG if SVG export fails
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || node.type,
          x: relX,
          y: relY,
          width: w,
          height: h,
          opacity,
          dataUrl: png,
          mimeType: "image/png",
        });
      }
    }
  }
}

async function extractSlideFromFrame(
  frame: any,
  index: number,
  options: ExportOptions
): Promise<SlideData> {
  const bounds = getNodeBounds(frame);
  const solidBg = extractSolidPaint(frame.fills);
  const gradBg = extractGradientPaint(frame.fills);
  const notesParts: string[] = [];
  if (typeof frame.description === "string" && frame.description.trim()) {
    notesParts.push(frame.description.trim());
  }

  // Visual (pixel-perfect) mode: render entire frame as a single high-DPI PNG
  if (options.mode === "visual") {
    const png = await exportNodeAsPngDataUrl(frame, options.rasterScale);
    const elements: SlideElement[] = png
      ? [
          {
            type: "image",
            name: frame.name || `Slide ${index + 1}`,
            x: 0,
            y: 0,
            width: bounds.width,
            height: bounds.height,
            dataUrl: png,
            mimeType: "image/png",
          },
        ]
      : [];
    return {
      id: frame.id,
      name: frame.name || `Slide ${index + 1}`,
      index,
      width: bounds.width,
      height: bounds.height,
      background: solidBg?.color || "#FFFFFF",
      notes: notesParts.length ? notesParts.join("\n\n") : undefined,
      elements,
    };
  }

  const elements: SlideElement[] = [];

  // Handle image background on the root frame itself
  const bgImg = extractImagePaint(frame.fills);
  if (bgImg) {
    const imgData = await exportImageHashToDataUrl(bgImg.imageHash);
    if (imgData) {
      elements.push({
        type: "image",
        name: "Slide Background",
        x: 0,
        y: 0,
        width: bounds.width,
        height: bounds.height,
        dataUrl: imgData.dataUrl,
        mimeType: imgData.mimeType,
      });
    }
  }

  const fontPolicy: ExportFontPolicy = options.fontPolicy || "keep";
  const children: any[] = Array.isArray(frame.children) ? frame.children : [];
  for (const child of children) {
    await collectNodeElements(
      child,
      { x: bounds.x, y: bounds.y },
      1,
      options.mode,
      options.rasterScale,
      fontPolicy,
      elements,
      notesParts
    );
  }

  return {
    id: frame.id,
    name: frame.name || `Slide ${index + 1}`,
    index,
    width: bounds.width,
    height: bounds.height,
    background: solidBg?.color || "#FFFFFF",
    backgroundGradient: gradBg || undefined,
    notes: notesParts.length ? notesParts.join("\n\n") : undefined,
    elements,
  };
}

// ── Plugin Entrypoint ────────────────────────────────────────────────────────

let activeExportScope: ExportScope = "currentPage";
let suppressPageChangeEvents = false;

pixso.showUI(__html__, {
  width: 396,
  height: 604,
  title: "Pixso IO — PPTX & PDF",
  themeColors: true,
});

function sendFrames(scope?: ExportScope): void {
  if (scope) activeExportScope = scope;
  const payload = collectFrameCandidates(activeExportScope);
  post({ kind: "framesList", ...payload });
}

// Fallback push in case UI loads before ready listener connects
setTimeout(() => {
  try {
    sendFrames();
  } catch {
    // Ignore if UI not yet mounted
  }
}, 250);

try {
  pixso.on("selectionchange", () => {
    sendFrames();
  });
} catch {
  // Some runtime versions do not emit selectionchange
}

try {
  pixso.on("currentpagechange", () => {
    if (!suppressPageChangeEvents) sendFrames();
  });
} catch {
  // Some runtime versions do not emit currentpagechange
}

pixso.ui.onmessage = async (msg: UIMessage) => {
  if (!msg || !msg.kind) return;

  if (msg.kind === "ready" || msg.kind === "refreshFrames") {
    sendFrames(msg.scope);
    return;
  }

  if (msg.kind === "checkFonts") {
    const available: string[] = [];
    const missing: string[] = [];
    for (const raw of msg.fonts || []) {
      const fam = raw.split(",")[0].replace(/['"]/g, "").trim();
      if (!fam) continue;
      let ok = false;
      for (const style of ["Regular", "Medium", "Bold"]) {
        try {
          await pixso.loadFontAsync({ family: fam, style });
          ok = true;
          break;
        } catch {
          // Try next style
        }
      }
      if (ok) available.push(fam);
      else missing.push(fam);
    }
    post({ kind: "fontsChecked", available, missing });
    return;
  }

  if (msg.kind === "notify") {
    try {
      pixso.notify(msg.message, { error: Boolean(msg.error) });
    } catch {
      // Ignore notify errors
    }
    return;
  }

  if (msg.kind === "close") {
    pixso.closePlugin();
    return;
  }

  if (msg.kind === "startImport") {
    try {
      beginImportSession(msg.slideWidth, msg.slideHeight, msg.sourceName);
      post({ kind: "importReady" });
    } catch (err: any) {
      post({
        kind: "slideImported",
        slideNum: 0,
        totalSlides: msg.totalSlides,
        elementCount: 0,
        success: false,
        error: err?.message || String(err),
      });
    }
    return;
  }

  if (msg.kind === "importSlide") {
    try {
      const count = await importSingleSlide(msg.slide, msg.slideNum, msg.options);
      post({
        kind: "slideImported",
        slideNum: msg.slideNum,
        totalSlides: msg.totalSlides,
        elementCount: count,
        success: true,
      });
    } catch (err: any) {
      console.error("[pixso-io] Slide import failed:", err);
      post({
        kind: "slideImported",
        slideNum: msg.slideNum,
        totalSlides: msg.totalSlides,
        elementCount: 0,
        success: false,
        error: err?.message || String(err),
      });
    }
    return;
  }

  if (msg.kind === "finishImport") {
    const substitutedFonts = finishImportSession();
    sendFrames();
    post({
      kind: "importSummary",
      slideCount: msg.slideCount,
      elementCount: msg.elementCount,
      cancelled: msg.cancelled,
      substitutedFonts,
    });
    try {
      const prefix = msg.cancelled ? "Stopped — imported" : "Imported";
      pixso.notify(
        `${prefix} ${msg.slideCount} slide(s) (${msg.elementCount} elements)`
      );
    } catch {
      // Ignore notify errors
    }
    return;
  }

  if (msg.kind === "startExport") {
    const originalPage = pixso.currentPage;
    suppressPageChangeEvents = true;
    try {
      const opts = msg.options;
      const scope: ExportScope = opts.scope || activeExportScope;
      const idSet = new Set(opts.frameIds);

      const pagesToScan: any[] =
        scope === "allPages" && Array.isArray(pixso.root?.children)
          ? pixso.root.children
          : [originalPage];

      // Build ordered (page, frame) pairs preserving page order & per-page sortOrder
      const orderedJobs: Array<{ page: any; frame: any }> = [];
      for (const pg of pagesToScan) {
        const pgNodes: any[] = [];
        for (const ch of pg.children || []) {
          if (idSet.has(ch.id)) pgNodes.push(ch);
        }
        if (pgNodes.length === 0) continue;

        const candidates: FrameCandidate[] = pgNodes.map((n) => {
          const b = getNodeBounds(n);
          return {
            id: n.id,
            name: n.name || "Slide",
            type: n.type,
            width: b.width,
            height: b.height,
            x: b.x,
            y: b.y,
            selected: true,
            pageId: pg.id,
            pageName: pg.name,
          };
        });
        const sorted = sortFrameList(candidates, opts.sortOrder);
        const nodeMap = new Map(pgNodes.map((n) => [n.id, n]));
        for (const cand of sorted) {
          const f = nodeMap.get(cand.id);
          if (f) orderedJobs.push({ page: pg, frame: f });
        }
      }

      if (orderedJobs.length === 0) {
        post({
          kind: "exportError",
          error: "Select at least one frame to export.",
        });
        return;
      }

      const slides: SlideData[] = [];
      for (let i = 0; i < orderedJobs.length; i++) {
        const { page: jobPage, frame } = orderedJobs[i];
        if (pixso.currentPage?.id !== jobPage.id) {
          try {
            pixso.currentPage = jobPage;
          } catch {
            // Continue if runtime supports off-page export directly
          }
        }
        post({
          kind: "exportProgress",
          current: i + 1,
          total: orderedJobs.length,
          message: `Reading slide ${i + 1}/${orderedJobs.length}: ${frame.name}`,
        });
        const slide = await extractSlideFromFrame(frame, i, opts);
        slides.push(slide);
      }

      post({
        kind: "exportData",
        slides,
        options: opts,
      });
    } catch (err: any) {
      console.error("[pixso-io] Export failed:", err);
      post({
        kind: "exportError",
        error: err?.message || String(err),
      });
    } finally {
      if (pixso.currentPage?.id !== originalPage?.id) {
        try {
          pixso.currentPage = originalPage;
        } catch {
          // Ignore restore error
        }
      }
      suppressPageChangeEvents = false;
    }
  }
};
