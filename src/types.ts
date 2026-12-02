/**
 * types.ts — Shared data model and UI <-> Sandbox message contract for Pixso IO.
 */

export type ExportMode = "editable" | "hybrid" | "visual";
export type SortOrder = "reading" | "canvas" | "name";
export type SlideSizePreset = "original" | "16x9" | "4x3";

export interface ExportOptions {
  /** Frame IDs selected by the user (in desired order or sorted by sortOrder) */
  frameIds: string[];
  /** Output .pptx filename (without or with .pptx) */
  fileName: string;
  /**
   * - "editable": native shapes, text, images, SVG paths (best editability)
   * - "hybrid": native text & basic shapes + 2x PNG for complex vectors/gradients/effects (best visual fidelity + editable text)
   * - "visual": full slide rendered as 2x PNG (pixel-perfect, non-editable)
   */
  mode: ExportMode;
  /** Rasterization scale multiplier (1, 2, or 3) */
  rasterScale: number;
  /** Target slide layout dimensions */
  slideSize: SlideSizePreset;
  /** Ordering strategy when exporting multiple frames */
  sortOrder: SortOrder;
}

export interface FrameCandidate {
  id: string;
  name: string;
  type: string;
  width: number;
  height: number;
  x: number;
  y: number;
  selected: boolean;
}

export interface ShadowEffect {
  color: string;
  opacity: number; // 0..1
  blurRadius: number; // px
  offsetX: number; // px
  offsetY: number; // px
}

export interface GradientStop {
  color: string;
  position: number; // 0..100
  opacity?: number;
}

export interface GradientFill {
  type: "linear" | "radial";
  angle?: number;
  stops: GradientStop[];
}

export interface TextRun {
  text: string;
  fontSize?: number; // px
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string; // #RRGGBB
  opacity?: number; // 0..1
  charSpacing?: number; // px
}

interface BaseElement {
  name: string;
  x: number;
  y: number;
  width: number;
  height: number;
  rotation?: number; // degrees
  opacity?: number; // 0..1
  shadow?: ShadowEffect;
}

export interface RectElement extends BaseElement {
  type: "rect";
  fill?: string;
  fillOpacity?: number;
  gradient?: GradientFill;
  cornerRadius?: number;
  stroke?: string;
  strokeOpacity?: number;
  strokeWidth?: number;
}

export interface EllipseElement extends BaseElement {
  type: "ellipse";
  fill?: string;
  fillOpacity?: number;
  gradient?: GradientFill;
  stroke?: string;
  strokeOpacity?: number;
  strokeWidth?: number;
}

export interface LineElement extends BaseElement {
  type: "line";
  x2: number;
  y2: number;
  stroke: string;
  strokeOpacity?: number;
  strokeWidth: number;
}

export interface TextElement extends BaseElement {
  type: "text";
  text: string;
  runs?: TextRun[];
  fontSize: number; // px
  fontFamily?: string;
  color: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: "left" | "center" | "right" | "justify";
  verticalAlign?: "top" | "middle" | "bottom";
  lineHeight?: number; // px
  charSpacing?: number; // px
}

export interface ImageElement extends BaseElement {
  type: "image";
  dataUrl: string;
  mimeType: string;
}

export interface ShapeElement extends BaseElement {
  type: "shape";
  svg: string;
  fill?: string;
  fillOpacity?: number;
  stroke?: string;
  strokeWidth?: number;
  noFill?: boolean;
}

export type SlideElement =
  | RectElement
  | EllipseElement
  | LineElement
  | TextElement
  | ImageElement
  | ShapeElement;

export interface SlideData {
  id: string;
  name: string;
  index: number;
  width: number; // px
  height: number; // px
  background?: string; // #RRGGBB
  elements: SlideElement[];
}

/** Messages sent from UI iframe -> QuickJS sandbox */
export type UIMessage =
  | { kind: "ready" }
  | { kind: "refreshFrames" }
  | { kind: "startExport"; options: ExportOptions }
  | { kind: "notify"; message: string; error?: boolean }
  | { kind: "close" };

/** Messages sent from QuickJS sandbox -> UI iframe */
export type PluginMessage =
  | {
      kind: "framesList";
      pageName: string;
      fileName: string;
      frames: FrameCandidate[];
      selectionIds: string[];
    }
  | {
      kind: "exportProgress";
      current: number;
      total: number;
      message: string;
    }
  | {
      kind: "exportData";
      slides: SlideData[];
      options: ExportOptions;
    }
  | {
      kind: "exportError";
      error: string;
    };
