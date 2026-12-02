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
  ExportMode,
  ExportOptions,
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

async function exportNodeAsPngDataUrl(
  node: any,
  scale: number
): Promise<string | null> {
  try {
    const bytes: Uint8Array = await node.exportAsync({
      format: "PNG",
      constraint: { type: "SCALE", value: scale },
    });
    if (!bytes || bytes.length === 0) return null;
    return `data:image/png;base64,${uint8ToBase64(bytes)}`;
  } catch (err) {
    console.warn("[pixso-io] exportAsync PNG failed for", node.name, err);
    return null;
  }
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

function collectFrameCandidates(scope: ExportScope = "currentPage"): {
  pageName: string;
  pageCount: number;
  scope: ExportScope;
  fileName: string;
  frames: FrameCandidate[];
  selectionIds: string[];
} {
  const currentPage = pixso.currentPage;
  const allPages: any[] = Array.isArray(pixso.root?.children)
    ? pixso.root.children
    : [currentPage];
  const selSet = new Set<string>(
    (currentPage.selection || []).map((n: any) => n.id)
  );

  let frames: FrameCandidate[] = [];
  if (scope === "allPages") {
    for (const pg of allPages) {
      const pgSel = pg.id === currentPage.id ? selSet : new Set<string>();
      frames.push(...collectPageFrames(pg, pgSel));
    }
  } else {
    frames = collectPageFrames(currentPage, selSet);
  }

  return {
    pageName: currentPage.name || "Page 1",
    pageCount: allPages.length,
    scope,
    fileName: (pixso.root && pixso.root.name) || currentPage.name || "Presentation",
    frames,
    selectionIds: Array.from(selSet),
  };
}

// ── Node -> SlideElement Conversion ──────────────────────────────────────────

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

async function collectNodeElements(
  node: any,
  slideOrigin: { x: number; y: number },
  inheritedOpacity: number,
  mode: ExportMode,
  rasterScale: number,
  out: SlideElement[]
): Promise<void> {
  if (!node || node.visible === false) return;
  const opacity = inheritedOpacity * (node.opacity ?? 1);
  if (opacity <= 0.001) return;

  const bounds = getNodeBounds(node);
  const relX = bounds.x - slideOrigin.x;
  const relY = bounds.y - slideOrigin.y;
  const w = bounds.width;
  const h = bounds.height;

  // Skip degenerate invisible nodes (except lines where one axis may be 0)
  if (node.type !== "LINE" && (w < 0.5 || h < 0.5)) return;

  // 1. Text nodes — always native editable text
  if (node.type === "TEXT") {
    const txt = extractTextElement(node, relX, relY, w, h, opacity);
    if (txt) out.push(txt);
    return;
  }

  // 2. Lines
  if (node.type === "LINE") {
    const stroke = extractSolidPaint(node.strokes);
    if (stroke) {
      out.push({
        type: "line",
        name: node.name || "Line",
        x: relX,
        y: relY,
        x2: relX + w,
        y2: relY + h,
        width: Math.max(w, 1),
        height: Math.max(h, 1),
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
    // Detect pure vector icon/logo container (only vector primitives inside, no text/images)
    const children: any[] = Array.isArray(node.children) ? node.children : [];
    const hasOnlyVectors =
      mode === "hybrid" &&
      children.length > 0 &&
      children.every((ch) =>
        ["VECTOR", "BOOLEAN_OPERATION", "STAR", "POLYGON", "LINE"].includes(ch.type)
      ) &&
      !extractSolidPaint(node.fills) &&
      !extractSolidPaint(node.strokes);

    if (hasOnlyVectors) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Vector Graphic",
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

    // If this container itself has visible fill/stroke/image/shadow, emit its background rect first
    if (node.type !== "GROUP") {
      const imgPaint = extractImagePaint(node.fills);
      const solidFill = extractSolidPaint(node.fills);
      const gradFill = extractGradientPaint(node.fills);
      const stroke = extractSolidPaint(node.strokes);
      const shadow = extractDropShadow(node);

      if (imgPaint) {
        const imgData = await exportImageHashToDataUrl(imgPaint.imageHash);
        if (imgData) {
          out.push({
            type: "image",
            name: node.name || "Frame Image",
            x: relX,
            y: relY,
            width: w,
            height: h,
            opacity,
            dataUrl: imgData.dataUrl,
            mimeType: imgData.mimeType,
          });
        }
      } else if (solidFill || gradFill || stroke || shadow) {
        if (mode === "hybrid" && (gradFill || hasComplexVisualEffects(node))) {
          const png = await exportNodeAsPngDataUrl(node, rasterScale);
          if (png) {
            out.push({
              type: "image",
              name: node.name || "Styled Frame",
              x: relX,
              y: relY,
              width: w,
              height: h,
              opacity,
              dataUrl: png,
              mimeType: "image/png",
            });
            return; // PNG already contains children
          }
        }
        out.push({
          type: "rect",
          name: node.name || "Frame",
          x: relX,
          y: relY,
          width: w,
          height: h,
          rotation: node.rotation ? -node.rotation : 0,
          opacity,
          fill: solidFill?.color,
          fillOpacity: solidFill?.opacity,
          gradient: gradFill || undefined,
          cornerRadius: getCornerRadius(node),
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
        out
      );
    }
    return;
  }

  // 4. Rectangles
  if (node.type === "RECTANGLE") {
    const imgPaint = extractImagePaint(node.fills);
    if (imgPaint) {
      // If rounded corners or crop/masking exist in hybrid mode, export rendered PNG to preserve corner mask
      const radius = getCornerRadius(node);
      if (mode === "hybrid" && radius && radius > 0) {
        const png = await exportNodeAsPngDataUrl(node, rasterScale);
        if (png) {
          out.push({
            type: "image",
            name: node.name || "Image",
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
      const imgData = await exportImageHashToDataUrl(imgPaint.imageHash);
      if (imgData) {
        out.push({
          type: "image",
          name: node.name || "Image",
          x: relX,
          y: relY,
          width: w,
          height: h,
          rotation: node.rotation ? -node.rotation : 0,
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

    out.push({
      type: "rect",
      name: node.name || "Rectangle",
      x: relX,
      y: relY,
      width: w,
      height: h,
      rotation: node.rotation ? -node.rotation : 0,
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

    const solidFill = extractSolidPaint(node.fills);
    const gradFill = extractGradientPaint(node.fills);
    const stroke = extractSolidPaint(node.strokes);

    if (mode === "hybrid" && (gradFill || hasComplexVisualEffects(node))) {
      const png = await exportNodeAsPngDataUrl(node, rasterScale);
      if (png) {
        out.push({
          type: "image",
          name: node.name || "Ellipse",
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

    out.push({
      type: "ellipse",
      name: node.name || "Ellipse",
      x: relX,
      y: relY,
      width: w,
      height: h,
      rotation: node.rotation ? -node.rotation : 0,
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

  const children: any[] = Array.isArray(frame.children) ? frame.children : [];
  for (const child of children) {
    await collectNodeElements(
      child,
      { x: bounds.x, y: bounds.y },
      1,
      options.mode,
      options.rasterScale,
      elements
    );
  }

  return {
    id: frame.id,
    name: frame.name || `Slide ${index + 1}`,
    index,
    width: bounds.width,
    height: bounds.height,
    background: solidBg?.color || "#FFFFFF",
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
