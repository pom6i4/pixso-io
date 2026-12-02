/**
 * types.ts — Shared data model and UI <-> Sandbox message contract for Pixso IO.
 */

export type ExportMode = "editable" | "hybrid" | "visual";
export type ExportScope = "currentPage" | "allPages";
export type SortOrder = "reading" | "canvas" | "name";
export type SlideSizePreset = "original" | "16x9" | "4x3";
export type ExportFontPolicy =
  | "keep"
  | "curves_headings"
  | "curves_custom"
  | "substitute";

export interface ExportOptions {
  /** Frame IDs selected by the user */
  frameIds: string[];
  /** Export scope: active page or all pages in document */
  scope?: ExportScope;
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
  /** How to handle non-system fonts on export */
  fontPolicy?: ExportFontPolicy;
  /** Target system font when fontPolicy === "substitute" */
  fallbackFont?: string;
}

export interface ExportPreflight {
  customFonts: string[];
  systemFonts: string[];
  maskCount: number;
  blurCount: number;
  notesCount: number;
  ignoredCount: number;
}

export interface ImportOptions {
  slideSpacing: number; // px between imported frames
  layout: "horizontal" | "vertical" | "grid";
  createFrames: boolean; // wrap each slide in a Pixso Frame
  scale: number; // 1.0 = original size
  textAsCurves?: boolean; // PDF vector curves mode
  overlayText?: boolean; // PDF raster mode: overlay editable text layers on top of raster
  withBackground?: boolean; // PDF vector mode: include raster background layer
  boardSize?: string; // "original" | "1920x1080" | "1280x720"
}

export interface FontSubstitution {
  requested: string;
  used: string;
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
  pageId?: string;
  pageName?: string;
}

export interface ShadowEffect {
  color: string;
  opacity: number; // 0..1
  blurRadius: number; // px
  offsetX: number; // px
  offsetY: number; // px
}

export interface GlowEffect {
  color: string;
  opacity: number; // 0..1
  radius: number; // px
}

export interface GradientStop {
  color: string;
  position: number; // 0..100
  opacity?: number;
}

export interface GradientFill {
  type: "linear" | "radial";
  /** Angle in degrees (clockwise from left-to-right: 0 = L->R, 90 = T->B, 45 = TL->BR) */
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
  rotation?: number; // degrees clockwise
  opacity?: number; // 0..1
  shadow?: ShadowEffect;
  glow?: GlowEffect;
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

export interface ConnectorElement extends BaseElement {
  type: "connector";
  x2: number;
  y2: number;
  stroke: string;
  strokeWidth: number;
  headEnd?: "arrow" | "diamond" | "oval" | "none";
  tailEnd?: "arrow" | "diamond" | "oval" | "none";
}

export interface TextElement extends BaseElement {
  type: "text";
  text: string;
  runs?: TextRun[];
  fontSize: number; // px
  fontWeight?: string;
  fontFamily?: string;
  color: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: "left" | "center" | "right" | "justify";
  verticalAlign?: "top" | "middle" | "bottom";
  lineHeight?: number; // px (export) or multiplier <= 4 (import)
  charSpacing?: number; // px
  paddingTop?: number;
  paddingRight?: number;
  paddingBottom?: number;
  paddingLeft?: number;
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
  gradient?: GradientFill;
  stroke?: string;
  strokeWidth?: number;
  noFill?: boolean;
}

export interface GroupElement extends BaseElement {
  type: "group";
  children: SlideElement[];
}

export type SlideElement =
  | RectElement
  | EllipseElement
  | LineElement
  | ConnectorElement
  | TextElement
  | ImageElement
  | ShapeElement
  | GroupElement;

export interface SlideData {
  id?: string;
  name?: string;
  index: number;
  width: number; // px
  height: number; // px
  background?: string; // #RRGGBB
  backgroundGradient?: GradientFill;
  backgroundImage?: string; // data URL
  notes?: string; // PowerPoint Speaker Notes
  elements: SlideElement[];
}

/** Messages sent from UI iframe -> QuickJS sandbox */
export type UIMessage =
  | { kind: "ready"; scope?: ExportScope }
  | { kind: "refreshFrames"; scope?: ExportScope }
  | { kind: "checkFonts"; fonts: string[] }
  | { kind: "startExport"; options: ExportOptions }
  | {
      kind: "startImport";
      totalSlides: number;
      slideWidth: number;
      slideHeight: number;
      sourceName: string;
      options: ImportOptions;
    }
  | {
      kind: "importSlide";
      slide: SlideData;
      slideNum: number;
      totalSlides: number;
      options: ImportOptions;
    }
  | { kind: "finishImport"; slideCount: number; elementCount: number; cancelled?: boolean }
  | { kind: "notify"; message: string; error?: boolean }
  | { kind: "close" };

/** Messages sent from QuickJS sandbox -> UI iframe */
export type PluginMessage =
  | {
      kind: "framesList";
      pageName: string;
      pageCount: number;
      scope: ExportScope;
      fileName: string;
      frames: FrameCandidate[];
      selectionIds: string[];
      preflight: ExportPreflight;
    }
  | {
      kind: "fontsChecked";
      available: string[];
      missing: string[];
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
    }
  | { kind: "importReady" }
  | {
      kind: "slideImported";
      slideNum: number;
      totalSlides: number;
      elementCount: number;
      success: boolean;
      error?: string;
    }
  | {
      kind: "importSummary";
      slideCount: number;
      elementCount: number;
      cancelled?: boolean;
      substitutedFonts: FontSubstitution[];
    };
