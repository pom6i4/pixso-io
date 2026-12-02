/**
 * pptx-exporter.ts — Client-side editable PPTX generator powered by PptxGenJS.
 *
 * Converts editor-agnostic SlideData[] into a downloadable .pptx presentation
 * with support for multi-segment rich text, native shapes, shadows, images,
 * custom SVG vector geometry, and proportional slide-size presets.
 */

import PptxGenJS from "pptxgenjs";
import { parseSVG, makeAbsolute } from "svg-path-parser";
import type {
  ExportOptions,
  GradientFill,
  ShadowEffect,
  SlideData,
  SlideElement,
  SlideSizePreset,
} from "./types";

const PX_PER_INCH = 96;

const SAFE_PPTX_FONTS = new Set([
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

function resolveExportFont(
  family: string | undefined,
  options: ExportOptions
): string {
  const clean = (family || "Arial").trim();
  if (options.fontPolicy === "substitute") {
    if (!SAFE_PPTX_FONTS.has(clean.toLowerCase())) {
      return options.fallbackFont || "Arial";
    }
  }
  return clean;
}

function hexToRgbaCss(hex: string, alpha = 1): string {
  const rgb = hexToRGB(hex);
  const r = parseInt(rgb.slice(0, 2), 16) || 0;
  const g = parseInt(rgb.slice(2, 4), 16) || 0;
  const b = parseInt(rgb.slice(4, 6), 16) || 0;
  return `rgba(${r},${g},${b},${Math.max(0, Math.min(1, alpha))})`;
}

/**
 * Renders a linear or radial gradient rectangle/ellipse onto a Canvas data URL.
 * Uses compact JPEG for opaque sharp-cornered backgrounds (~80x smaller than PNG)
 * and transparent PNG for rounded/elliptical/semi-transparent gradient shapes.
 * Universally supported across PowerPoint (Windows/macOS), Keynote, Google Slides, and LibreOffice.
 */
function renderGradientToPngDataUrl(params: {
  shape: "rect" | "ellipse";
  width: number;
  height: number;
  gradient: GradientFill;
  cornerRadius?: number;
  stroke?: string;
  strokeOpacity?: number;
  strokeWidth?: number;
  opacity?: number;
  rasterScale?: number;
}): string | null {
  try {
    const needsAlpha =
      params.shape === "ellipse" ||
      (params.cornerRadius !== undefined && params.cornerRadius > 0) ||
      (params.opacity ?? 1) < 0.999 ||
      params.gradient.stops.some((s) => (s.opacity ?? 1) < 0.999) ||
      Boolean(params.stroke && (params.strokeOpacity ?? 1) < 0.999);

    const scale = Math.min(2, Math.max(1, params.rasterScale || 2));
    const maxPx = needsAlpha ? 1024 : 1280;
    const rawW = Math.max(2, params.width);
    const rawH = Math.max(2, params.height);
    const effScale = Math.min(scale, maxPx / Math.max(rawW, rawH));
    const cw = Math.max(2, Math.round(rawW * effScale));
    const ch = Math.max(2, Math.round(rawH * effScale));

    const canvas = document.createElement("canvas");
    canvas.width = cw;
    canvas.height = ch;
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;

    ctx.globalAlpha = Math.max(0, Math.min(1, params.opacity ?? 1));

    const pad = params.stroke && params.strokeWidth ? (params.strokeWidth * effScale) / 2 : 0;
    const x = pad;
    const y = pad;
    const w = Math.max(1, cw - pad * 2);
    const h = Math.max(1, ch - pad * 2);

    ctx.beginPath();
    if (params.shape === "ellipse") {
      ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
    } else if (params.cornerRadius && params.cornerRadius > 0) {
      const r = Math.min(params.cornerRadius * effScale, w / 2, h / 2);
      ctx.moveTo(x + r, y);
      ctx.lineTo(x + w - r, y);
      ctx.quadraticCurveTo(x + w, y, x + w, y + r);
      ctx.lineTo(x + w, y + h - r);
      ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
      ctx.lineTo(x + r, y + h);
      ctx.quadraticCurveTo(x, y + h, x, y + h - r);
      ctx.lineTo(x, y + r);
      ctx.quadraticCurveTo(x, y, x + r, y);
      ctx.closePath();
    } else {
      ctx.rect(x, y, w, h);
    }

    let grad: CanvasGradient;
    if (params.gradient.type === "radial") {
      grad = ctx.createRadialGradient(
        cw / 2,
        ch / 2,
        0,
        cw / 2,
        ch / 2,
        Math.max(cw, ch) / 2
      );
    } else {
      // angle: degrees clockwise from left-to-right (0 = L->R, 90 = T->B, 45 = TL->BR)
      const rad = ((params.gradient.angle ?? 0) * Math.PI) / 180;
      const dx = Math.cos(rad);
      const dy = Math.sin(rad);
      const halfLen = (Math.abs(cw * dx) + Math.abs(ch * dy)) / 2;
      grad = ctx.createLinearGradient(
        cw / 2 - dx * halfLen,
        ch / 2 - dy * halfLen,
        cw / 2 + dx * halfLen,
        ch / 2 + dy * halfLen
      );
    }

    for (const s of params.gradient.stops) {
      const stopPos = Math.max(0, Math.min(1, (s.position ?? 0) / 100));
      grad.addColorStop(stopPos, hexToRgbaCss(s.color, s.opacity ?? 1));
    }

    ctx.fillStyle = grad;
    ctx.fill();

    if (params.stroke && params.strokeWidth) {
      ctx.strokeStyle = hexToRgbaCss(params.stroke, params.strokeOpacity ?? 1);
      ctx.lineWidth = Math.max(1, params.strokeWidth * effScale);
      ctx.stroke();
    }

    return needsAlpha
      ? canvas.toDataURL("image/png")
      : canvas.toDataURL("image/jpeg", 0.92);
  } catch {
    return null;
  }
}

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

function pxToIn(px: number, scale = 1): number {
  return round2((px * scale) / PX_PER_INCH);
}

function hexToRGB(hex: string): string {
  const clean = hex.replace(/^#/, "").trim().toUpperCase();
  if (clean.length === 3) {
    return clean
      .split("")
      .map((c) => c + c)
      .join("");
  }
  return clean.slice(0, 6) || "000000";
}

function opacityToTransparency(opacity?: number): number {
  if (opacity === undefined || opacity >= 1) return 0;
  if (opacity <= 0) return 100;
  return Math.round((1 - opacity) * 100);
}

function svgToDataUrl(svgString: string): string {
  const encoded = encodeURIComponent(svgString).replace(
    /%([0-9A-F]{2})/g,
    (_m, p1) => String.fromCharCode(parseInt(p1, 16))
  );
  return `data:image/svg+xml;base64,${btoa(encoded)}`;
}

function arcToCubicBeziers(
  x0: number,
  y0: number,
  rx: number,
  ry: number,
  angle: number,
  largeArcFlag: number,
  sweepFlag: number,
  x: number,
  y: number
) {
  const rad = (angle * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);

  const x1p = (cos * (x0 - x)) / 2 + (sin * (y0 - y)) / 2;
  const y1p = (-sin * (x0 - x)) / 2 + (cos * (y0 - y)) / 2;

  rx = Math.abs(rx);
  ry = Math.abs(ry);
  if (rx === 0 || ry === 0) {
    return [{ c1x: x, c1y: y, c2x: x, c2y: y, ex: x, ey: y }];
  }

  let prx = rx * rx;
  let pry = ry * ry;
  const px1 = x1p * x1p;
  const py1 = y1p * y1p;

  const radiiCheck = px1 / prx + py1 / pry;
  if (radiiCheck > 1) {
    rx = Math.sqrt(radiiCheck) * rx;
    ry = Math.sqrt(radiiCheck) * ry;
    prx = rx * rx;
    pry = ry * ry;
  }

  const sign = largeArcFlag === sweepFlag ? -1 : 1;
  const num = Math.max(0, prx * pry - prx * py1 - pry * px1);
  const den = prx * py1 + pry * px1 || 1;
  const coef = sign * Math.sqrt(num / den);

  const cx1 = coef * ((rx * y1p) / ry);
  const cy1 = coef * -((ry * x1p) / rx);

  const cx = cos * cx1 - sin * cy1 + (x0 + x) / 2;
  const cy = sin * cx1 + cos * cy1 + (y0 + y) / 2;

  const vx1 = (x1p - cx1) / rx;
  const vy1 = (y1p - cy1) / ry;
  const vx2 = (-x1p - cx1) / rx;
  const vy2 = (-y1p - cy1) / ry;

  const ang1 = Math.atan2(vy1, vx1);
  let ang2 = Math.atan2(vy2, vx2);

  if (sweepFlag === 0 && ang2 > ang1) ang2 -= 2 * Math.PI;
  else if (sweepFlag === 1 && ang2 < ang1) ang2 += 2 * Math.PI;

  const segments = Math.max(Math.ceil(Math.abs(ang2 - ang1) / (Math.PI / 2)), 1);
  const segmentAngle = (ang2 - ang1) / segments;
  const alpha =
    (Math.sin(segmentAngle) *
      (Math.sqrt(4 + 3 * Math.pow(Math.tan(segmentAngle / 2), 2)) - 1)) /
    3;

  const curvePoints = [];
  for (let i = 0; i < segments; i++) {
    const startRad = ang1 + i * segmentAngle;
    const endRad = startRad + segmentAngle;

    const p1x = rx * Math.cos(startRad);
    const p1y = ry * Math.sin(startRad);
    const e1x = -rx * Math.sin(startRad);
    const e1y = ry * Math.cos(startRad);

    const p2x = rx * Math.cos(endRad);
    const p2y = ry * Math.sin(endRad);
    const e2x = -rx * Math.sin(endRad);
    const e2y = ry * Math.cos(endRad);

    const q1x = p1x + alpha * e1x;
    const q1y = p1y + alpha * e1y;
    const q2x = p2x - alpha * e2x;
    const q2y = p2y - alpha * e2y;

    curvePoints.push({
      c1x: cx + cos * q1x - sin * q1y,
      c1y: cy + sin * q1x + cos * q1y,
      c2x: cx + cos * q2x - sin * q2y,
      c2y: cy + sin * q2x + cos * q2y,
      ex: cx + cos * p2x - sin * p2y,
      ey: cy + sin * p2x + cos * p2y,
    });
  }

  return curvePoints;
}

function extractAllPaths(svgStr: string): string | null {
  if (!svgStr.includes("<svg")) return null;
  try {
    const parser = new DOMParser();
    const doc = parser.parseFromString(svgStr, "image/svg+xml");
    const elements = doc.querySelectorAll(
      "path, rect, circle, ellipse, polygon, polyline, line"
    );
    if (elements.length === 0) return null;

    const paths: string[] = [];
    for (const el of Array.from(elements)) {
      const tag = el.tagName.toLowerCase();
      let d = "";
      if (tag === "path") {
        d = el.getAttribute("d") || "";
      } else if (tag === "rect") {
        const x = parseFloat(el.getAttribute("x") || "0");
        const y = parseFloat(el.getAttribute("y") || "0");
        const w = parseFloat(el.getAttribute("width") || "0");
        const h = parseFloat(el.getAttribute("height") || "0");
        d = `M ${x} ${y} H ${x + w} V ${y + h} H ${x} Z`;
      } else if (tag === "circle") {
        const cx = parseFloat(el.getAttribute("cx") || "0");
        const cy = parseFloat(el.getAttribute("cy") || "0");
        const r = parseFloat(el.getAttribute("r") || "0");
        const k = r * 0.552284749831;
        d = `M ${cx} ${cy - r} C ${cx + k} ${cy - r} ${cx + r} ${cy - k} ${cx + r} ${cy} C ${cx + r} ${cy + k} ${cx + k} ${cy + r} ${cx} ${cy + r} C ${cx - k} ${cy + r} ${cx - r} ${cy + k} ${cx - r} ${cy} C ${cx - r} ${cy - k} ${cx - k} ${cy - r} ${cx} ${cy - r} Z`;
      } else if (tag === "ellipse") {
        const cx = parseFloat(el.getAttribute("cx") || "0");
        const cy = parseFloat(el.getAttribute("cy") || "0");
        const rx = parseFloat(el.getAttribute("rx") || "0");
        const ry = parseFloat(el.getAttribute("ry") || "0");
        const kx = rx * 0.552284749831;
        const ky = ry * 0.552284749831;
        d = `M ${cx} ${cy - ry} C ${cx + kx} ${cy - ry} ${cx + rx} ${cy - ky} ${cx + rx} ${cy} C ${cx + rx} ${cy + ky} ${cx + kx} ${cy + ry} ${cx} ${cy + ry} C ${cx - kx} ${cy + ry} ${cx - rx} ${cy + ky} ${cx - rx} ${cy} C ${cx - rx} ${cy - ky} ${cx - kx} ${cy - ry} ${cx} ${cy - ry} Z`;
      } else if (tag === "line") {
        const x1 = parseFloat(el.getAttribute("x1") || "0");
        const y1 = parseFloat(el.getAttribute("y1") || "0");
        const x2 = parseFloat(el.getAttribute("x2") || "0");
        const y2 = parseFloat(el.getAttribute("y2") || "0");
        d = `M ${x1} ${y1} L ${x2} ${y2}`;
      } else if (tag === "polyline" || tag === "polygon") {
        const coords = (el.getAttribute("points") || "")
          .trim()
          .split(/[\s,]+/)
          .map((p) => parseFloat(p))
          .filter((v) => !isNaN(v));
        if (coords.length >= 2) {
          d = `M ${coords[0]} ${coords[1]}`;
          for (let i = 2; i < coords.length; i += 2) {
            d += ` L ${coords[i]} ${coords[i + 1]}`;
          }
          if (tag === "polygon") d += " Z";
        }
      }
      if (d.trim()) paths.push(d);
    }
    return paths.length ? paths.join(" ") : null;
  } catch {
    return null;
  }
}

function svgPathToPptxPoints(d: string, scale: number): any[] {
  const commands = makeAbsolute(parseSVG(d));
  const points: any[] = [];
  let currentX = 0;
  let currentY = 0;

  for (const cmd of commands as any[]) {
    switch (cmd.code) {
      case "M":
        points.push({ x: pxToIn(cmd.x, scale), y: pxToIn(cmd.y, scale), moveTo: true });
        currentX = cmd.x;
        currentY = cmd.y;
        break;
      case "L":
      case "H":
      case "V":
        points.push({ x: pxToIn(cmd.x, scale), y: pxToIn(cmd.y, scale) });
        currentX = cmd.x;
        currentY = cmd.y;
        break;
      case "C":
        points.push({
          x: pxToIn(cmd.x, scale),
          y: pxToIn(cmd.y, scale),
          curve: {
            type: "cubic",
            x1: pxToIn(cmd.x1, scale),
            y1: pxToIn(cmd.y1, scale),
            x2: pxToIn(cmd.x2, scale),
            y2: pxToIn(cmd.y2, scale),
          },
        });
        currentX = cmd.x;
        currentY = cmd.y;
        break;
      case "Q":
        points.push({
          x: pxToIn(cmd.x, scale),
          y: pxToIn(cmd.y, scale),
          curve: {
            type: "quadratic",
            x1: pxToIn(cmd.x1, scale),
            y1: pxToIn(cmd.y1, scale),
          },
        });
        currentX = cmd.x;
        currentY = cmd.y;
        break;
      case "A": {
        const curves = arcToCubicBeziers(
          currentX,
          currentY,
          cmd.rx,
          cmd.ry,
          cmd.xAxisRotation,
          cmd.largeArc ? 1 : 0,
          cmd.sweep ? 1 : 0,
          cmd.x,
          cmd.y
        );
        for (const bez of curves) {
          points.push({
            x: pxToIn(bez.ex, scale),
            y: pxToIn(bez.ey, scale),
            curve: {
              type: "cubic",
              x1: pxToIn(bez.c1x, scale),
              y1: pxToIn(bez.c1y, scale),
              x2: pxToIn(bez.c2x, scale),
              y2: pxToIn(bez.c2y, scale),
            },
          });
        }
        currentX = cmd.x;
        currentY = cmd.y;
        break;
      }
      case "Z":
        points.push({ close: true });
        break;
      default:
        throw new Error(`Unsupported SVG command: ${cmd.code}`);
    }
  }
  return points;
}

function toPptxShadow(shadow: ShadowEffect, scale: number): PptxGenJS.ShadowProps {
  const angleDeg = Math.round(
    (Math.atan2(shadow.offsetY, shadow.offsetX) * 180) / Math.PI
  );
  return {
    type: "outer",
    color: hexToRGB(shadow.color),
    opacity: shadow.opacity,
    blur: Math.max(1, Math.round(shadow.blurRadius * scale * 0.75)),
    offset: Math.max(
      0,
      Math.round(Math.hypot(shadow.offsetX, shadow.offsetY) * scale * 0.75)
    ),
    angle: (angleDeg + 360) % 360,
  };
}

function resolveSlideLayout(
  firstSlide: SlideData,
  preset: SlideSizePreset
): { widthIn: number; heightIn: number } {
  if (preset === "16x9") {
    return { widthIn: 13.33, heightIn: 7.5 };
  }
  if (preset === "4x3") {
    return { widthIn: 10, heightIn: 7.5 };
  }
  // Original frame dimensions capped cleanly to PowerPoint's 56-inch limit
  let widthIn = round2(firstSlide.width / PX_PER_INCH);
  let heightIn = round2(firstSlide.height / PX_PER_INCH);
  const maxDim = Math.max(widthIn, heightIn);
  if (maxDim > 50) {
    const k = 50 / maxDim;
    widthIn = round2(widthIn * k);
    heightIn = round2(heightIn * k);
  }
  return { widthIn: Math.max(1, widthIn), heightIn: Math.max(1, heightIn) };
}

/**
 * Generates a downloadable .pptx file from extracted Pixso slides.
 */
export async function exportSlidesToPptx(
  slides: SlideData[],
  options: ExportOptions,
  onProgress?: (msg: string) => void
): Promise<{ blob: Blob; fileName: string; elementCount: number }> {
  const log = onProgress || (() => {});
  if (!slides.length) {
    throw new Error("No slides to export");
  }

  log("Initializing presentation…");
  const pptx = new PptxGenJS();

  const layout = resolveSlideLayout(slides[0], options.slideSize);
  pptx.defineLayout({
    name: "PIXSO_IO_CUSTOM",
    width: layout.widthIn,
    height: layout.heightIn,
  });
  pptx.layout = "PIXSO_IO_CUSTOM";
  pptx.author = "Pixso IO";

  const cleanName = (options.fileName || "presentation")
    .trim()
    .replace(/\.pptx$/i, "");
  const finalFileName = `${cleanName || "presentation"}.pptx`;
  pptx.title = cleanName || "Presentation";

  let totalElements = 0;

  for (let i = 0; i < slides.length; i++) {
    const slideData = slides[i];
    log(`Building slide ${i + 1} of ${slides.length} (${slideData.name || `Slide ${i + 1}`})…`);

    const slide = pptx.addSlide();
    if (slideData.background) {
      slide.background = { color: hexToRGB(slideData.background) };
    }
    if (slideData.notes && slideData.notes.trim()) {
      try {
        slide.addNotes(slideData.notes.trim());
      } catch {
        // Ignore notes error
      }
    }

    // Fit this slide's coordinate space proportionally into the presentation layout
    const targetPxW = layout.widthIn * PX_PER_INCH;
    const targetPxH = layout.heightIn * PX_PER_INCH;
    const scale = Math.min(
      targetPxW / Math.max(1, slideData.width),
      targetPxH / Math.max(1, slideData.height)
    );
    const offsetX = (targetPxW - slideData.width * scale) / 2;
    const offsetY = (targetPxH - slideData.height * scale) / 2;

    if (slideData.backgroundGradient) {
      const bgPng = renderGradientToPngDataUrl({
        shape: "rect",
        width: slideData.width,
        height: slideData.height,
        gradient: slideData.backgroundGradient,
        rasterScale: options.rasterScale,
      });
      if (bgPng) {
        slide.addImage({
          data: bgPng,
          x: pxToIn(offsetX / scale, scale),
          y: pxToIn(offsetY / scale, scale),
          w: pxToIn(slideData.width, scale),
          h: pxToIn(slideData.height, scale),
        });
      }
    }

    for (const el of slideData.elements) {
      try {
        addElementToSlide(slide, el, pptx, scale, offsetX, offsetY, options);
        totalElements++;
      } catch (err) {
        console.warn("[pixso-io] Skipped element:", el.name, err);
      }
    }
  }

  log("Packaging .pptx archive…");
  const blob = (await pptx.write({ outputType: "blob" })) as Blob;

  // Trigger browser download
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = finalFileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  log(`Exported ${slides.length} slide(s) (${totalElements} elements)`);
  return { blob, fileName: finalFileName, elementCount: totalElements };
}

function addElementToSlide(
  slide: PptxGenJS.Slide,
  el: SlideElement,
  pptx: PptxGenJS,
  scale: number,
  offsetX: number,
  offsetY: number,
  options: ExportOptions
): void {
  const x = pxToIn(el.x + offsetX / scale, scale);
  const y = pxToIn(el.y + offsetY / scale, scale);
  const w = Math.max(0.02, pxToIn(el.width, scale));
  const h = Math.max(0.02, pxToIn(el.height, scale));

  switch (el.type) {
    case "rect": {
      if (el.gradient) {
        const png = renderGradientToPngDataUrl({
          shape: "rect",
          width: el.width,
          height: el.height,
          gradient: el.gradient,
          cornerRadius: el.cornerRadius,
          stroke: el.stroke,
          strokeOpacity: el.strokeOpacity,
          strokeWidth: el.strokeWidth,
          opacity: el.opacity,
          rasterScale: options.rasterScale,
        });
        if (png) {
          slide.addImage({
            data: png,
            x,
            y,
            w,
            h,
            rotate: el.rotation || 0,
          });
          break;
        }
      }

      const opts: PptxGenJS.ShapeProps = {
        x,
        y,
        w,
        h,
        rotate: el.rotation || 0,
      };
      if (el.fill) {
        const combinedOpacity = (el.fillOpacity ?? 1) * (el.opacity ?? 1);
        opts.fill = {
          color: hexToRGB(el.fill),
          transparency: opacityToTransparency(combinedOpacity),
        };
      }
      if (el.stroke && el.strokeWidth) {
        const strokeOpacity = (el.strokeOpacity ?? 1) * (el.opacity ?? 1);
        opts.line = {
          color: hexToRGB(el.stroke),
          width: Math.max(0.5, round2(el.strokeWidth * scale * 0.75)),
          transparency: opacityToTransparency(strokeOpacity),
        };
      }
      if (el.cornerRadius && el.cornerRadius > 0) {
        const minSide = Math.min(el.width, el.height);
        const clampedRadius = Math.min(el.cornerRadius, minSide / 2);
        opts.rectRadius = pxToIn(clampedRadius, scale);
      }
      if (el.shadow) {
        opts.shadow = toPptxShadow(el.shadow, scale);
      }

      const shapeType =
        el.cornerRadius && el.cornerRadius > 0
          ? pptx.ShapeType.roundRect
          : pptx.ShapeType.rect;
      slide.addShape(shapeType, opts);
      break;
    }

    case "ellipse": {
      if (el.gradient) {
        const png = renderGradientToPngDataUrl({
          shape: "ellipse",
          width: el.width,
          height: el.height,
          gradient: el.gradient,
          stroke: el.stroke,
          strokeOpacity: el.strokeOpacity,
          strokeWidth: el.strokeWidth,
          opacity: el.opacity,
          rasterScale: options.rasterScale,
        });
        if (png) {
          slide.addImage({
            data: png,
            x,
            y,
            w,
            h,
            rotate: el.rotation || 0,
          });
          break;
        }
      }
      const opts: PptxGenJS.ShapeProps = {
        x,
        y,
        w,
        h,
        rotate: el.rotation || 0,
      };
      if (el.fill) {
        const combinedOpacity = (el.fillOpacity ?? 1) * (el.opacity ?? 1);
        opts.fill = {
          color: hexToRGB(el.fill),
          transparency: opacityToTransparency(combinedOpacity),
        };
      }
      if (el.stroke && el.strokeWidth) {
        const strokeOpacity = (el.strokeOpacity ?? 1) * (el.opacity ?? 1);
        opts.line = {
          color: hexToRGB(el.stroke),
          width: Math.max(0.5, round2(el.strokeWidth * scale * 0.75)),
          transparency: opacityToTransparency(strokeOpacity),
        };
      }
      if (el.shadow) {
        opts.shadow = toPptxShadow(el.shadow, scale);
      }
      slide.addShape(pptx.ShapeType.ellipse, opts);
      break;
    }

    case "line": {
      const lw = pxToIn(Math.abs(el.x2 - el.x), scale);
      const lh = pxToIn(Math.abs(el.y2 - el.y), scale);
      slide.addShape(pptx.ShapeType.line, {
        x,
        y,
        w: lw || 0.01,
        h: lh || 0.01,
        line: {
          color: hexToRGB(el.stroke),
          width: Math.max(0.5, round2(el.strokeWidth * scale * 0.75)),
          transparency: opacityToTransparency(
            (el.strokeOpacity ?? 1) * (el.opacity ?? 1)
          ),
        },
      });
      break;
    }

    case "text": {
      // Slight horizontal breathing room (+3%) avoids unwanted PowerPoint line wrapping
      const textW = round2(w * 1.03);
      const basePt = Math.max(6, Math.round(el.fontSize * scale * 0.75 * 10) / 10);

      const textOpts: PptxGenJS.TextPropsOptions = {
        x,
        y,
        w: textW,
        h: round2(h * 1.08),
        margin: 0,
        align: el.align || "left",
        valign: el.verticalAlign || "top",
        rotate: el.rotation || 0,
        wrap: true,
        isTextBox: true,
      };

      if (el.lineHeight && el.lineHeight > 0) {
        textOpts.lineSpacing = Math.max(
          8,
          Math.round(el.lineHeight * scale * 0.75 * 10) / 10
        );
      }
      if (el.shadow) {
        textOpts.shadow = toPptxShadow(el.shadow, scale);
      }

      if (el.runs && el.runs.length > 0) {
        const pptxRuns: PptxGenJS.TextProps[] = el.runs.map((r) => {
          const runPt = r.fontSize
            ? Math.max(6, Math.round(r.fontSize * scale * 0.75 * 10) / 10)
            : basePt;
          const runOpacity = (r.opacity ?? 1) * (el.opacity ?? 1);
          const runOpts: PptxGenJS.TextPropsOptions = {
            fontSize: runPt,
            fontFace: resolveExportFont(r.fontFamily || el.fontFamily, options),
            color: hexToRGB(r.color || el.color),
            bold: r.bold ?? el.bold ?? false,
            italic: r.italic ?? el.italic ?? false,
            underline: r.underline ? { style: "sng" } : undefined,
            strike: r.strike || undefined,
            transparency: opacityToTransparency(runOpacity),
          };
          if (r.charSpacing) {
            runOpts.charSpacing = round2(r.charSpacing * scale * 0.75);
          }
          return { text: r.text, options: runOpts };
        });
        slide.addText(pptxRuns, textOpts);
      } else {
        textOpts.fontSize = basePt;
        textOpts.fontFace = resolveExportFont(el.fontFamily, options);
        textOpts.color = hexToRGB(el.color);
        textOpts.bold = el.bold || false;
        textOpts.italic = el.italic || false;
        textOpts.underline = el.underline ? { style: "sng" } : undefined;
        textOpts.transparency = opacityToTransparency(el.opacity);
        if (el.charSpacing) {
          textOpts.charSpacing = round2(el.charSpacing * scale * 0.75);
        }
        slide.addText(el.text, textOpts);
      }
      break;
    }

    case "image": {
      slide.addImage({
        data: el.dataUrl,
        x,
        y,
        w,
        h,
        rotate: el.rotation || 0,
      });
      break;
    }

    case "shape": {
      let drawnNative = false;
      const complexPath = extractAllPaths(el.svg);
      if (complexPath) {
        try {
          const pts = svgPathToPptxPoints(complexPath, scale);
          if (pts.length >= 2) {
            const opts: PptxGenJS.ShapeProps = {
              x,
              y,
              w,
              h,
              rotate: el.rotation || 0,
              points: pts,
            };
            if (el.fill && !el.noFill) {
              opts.fill = {
                color: hexToRGB(el.fill),
                transparency: opacityToTransparency(
                  (el.fillOpacity ?? 1) * (el.opacity ?? 1)
                ),
              };
            }
            if (el.stroke && el.strokeWidth) {
              opts.line = {
                color: hexToRGB(el.stroke),
                width: Math.max(0.5, round2(el.strokeWidth * scale * 0.75)),
              };
            }
            if (el.shadow) {
              opts.shadow = toPptxShadow(el.shadow, scale);
            }
            slide.addShape("customGeometry" as any, opts);
            drawnNative = true;
          }
        } catch {
          drawnNative = false;
        }
      }

      if (!drawnNative) {
        slide.addImage({
          data: svgToDataUrl(el.svg),
          x,
          y,
          w,
          h,
          rotate: el.rotation || 0,
        });
      }
      break;
    }
  }
}
