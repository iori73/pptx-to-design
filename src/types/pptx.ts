// PowerPoint element types

export interface PPTXSlide {
  index: number;
  width: number;
  height: number;
  elements: PPTXElement[];
  background?: PPTXBackground;
}

export interface PPTXBackground {
  type: 'solid' | 'gradient' | 'image';
  color?: string;
  gradientStops?: Array<{ color: string; position: number }>;
  imageData?: Uint8Array;
}

export type PPTXElement = 
  | PPTXTextElement 
  | PPTXShapeElement 
  | PPTXImageElement 
  | PPTXTableElement 
  | PPTXChartElement
  | PPTXGroupElement
  | PPTXContainerElement;

export interface PPTXBaseElement {
  type: string;
  x: number;
  y: number;
  width: number;
  height: number;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  name?: string;
}

export interface PPTXTextElement extends PPTXBaseElement {
  type: 'text';
  paragraphs: PPTXParagraph[];
  backgroundColor?: string;
  borderColor?: string;
  borderWidth?: number;
}

export interface PPTXParagraph {
  runs: PPTXTextRun[];
  alignment?: 'left' | 'center' | 'right' | 'justify';
  lineSpacing?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  bulletType?: 'none' | 'bullet' | 'number';
  bulletChar?: string;
  indentLevel?: number;
}

export interface PPTXTextRun {
  text: string;
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  fontStyle?: 'normal' | 'italic';
  textDecoration?: 'none' | 'underline' | 'strikethrough';
  color?: string;
  highlight?: string;
}

export interface PPTXShapeElement extends PPTXBaseElement {
  type: 'shape';
  shapeType: PPTXShapeType;
  fill?: PPTXFill;
  stroke?: PPTXStroke;
  text?: PPTXParagraph[];
  cornerRadius?: number;
  points?: Array<{ x: number; y: number }>;
}

export type PPTXShapeType = 
  | 'rect' 
  | 'roundRect' 
  | 'ellipse' 
  | 'triangle' 
  | 'diamond'
  | 'pentagon'
  | 'hexagon'
  | 'star'
  | 'arrow'
  | 'line'
  | 'connector'
  | 'custom';

export interface PPTXFill {
  type: 'solid' | 'gradient' | 'none';
  color?: string;
  opacity?: number;
  gradientStops?: Array<{ color: string; position: number; opacity?: number }>;
  gradientAngle?: number;
}

export interface PPTXStroke {
  color: string;
  width: number;
  opacity?: number;
  dashPattern?: 'solid' | 'dash' | 'dot' | 'dashDot';
}

export interface PPTXImageElement extends PPTXBaseElement {
  type: 'image';
  imageData: Uint8Array;
  mimeType: string;
  cropRect?: { x: number; y: number; width: number; height: number };
}

export interface PPTXTableElement extends PPTXBaseElement {
  type: 'table';
  rows: PPTXTableRow[];
  columnWidths: number[];
}

export interface PPTXTableRow {
  height: number;
  cells: PPTXTableCell[];
}

export interface PPTXTableCell {
  content: PPTXParagraph[];
  rowSpan?: number;
  colSpan?: number;
  /** Covered by a horizontal merge (hMerge) — occupies a grid column but renders nothing. */
  hMerge?: boolean;
  /** Covered by a vertical merge (vMerge) — occupies a grid column but renders nothing. */
  vMerge?: boolean;
  backgroundColor?: string;
  borderTop?: PPTXStroke;
  borderRight?: PPTXStroke;
  borderBottom?: PPTXStroke;
  borderLeft?: PPTXStroke;
  padding?: { top: number; right: number; bottom: number; left: number };
  verticalAlign?: 'top' | 'middle' | 'bottom';
}

export interface PPTXChartSeries {
  /** Series display name (legend label). */
  name?: string;
  /** Resolved series color (hex). Falls back to a palette color when absent. */
  color?: string;
  /** Numeric values, one per category. */
  values: number[];
}

export interface PPTXChartElement extends PPTXBaseElement {
  type: 'chart';
  /**
   * 'column'/'bar'/'line'/'pie'/'doughnut'/'area' are rendered natively.
   * 'unsupported' falls back to a labelled placeholder box.
   */
  chartType: 'column' | 'bar' | 'line' | 'pie' | 'doughnut' | 'area' | 'unsupported';
  title?: string;
  /** Category (x-axis / slice) labels. */
  categories: string[];
  /** One entry per data series. Pie/doughnut use series[0]. */
  series: PPTXChartSeries[];
  /** True for stacked / percentStacked groupings. */
  stacked?: boolean;
  /** Doughnut hole size as a percentage (0-100). */
  holeSize?: number;
  /** For unsupported charts, a human label (e.g. "Scatter", "Funnel"). */
  unsupportedLabel?: string;
  /** Legacy fallback path: render a pre-rendered image if present. */
  imageData?: Uint8Array;
}

export interface PPTXGroupElement extends PPTXBaseElement {
  type: 'group';
  children: PPTXElement[];
}

/**
 * Inferred (not from the PPTX): a rectangle that visually encloses other
 * elements. Produced by `organizeElements` and converted to a Figma Frame whose
 * look comes from `frame` and which holds `children` (absolute slide coords).
 * x/y/width/height equal the frame shape's bounds.
 */
export interface PPTXContainerElement extends PPTXBaseElement {
  type: 'container';
  frame: PPTXShapeElement;
  children: PPTXElement[];
  /** Try to turn this container into a vertical Auto Layout frame. */
  autoLayout?: boolean;
}

// Conversion context
export interface ConversionContext {
  slideWidth: number;
  slideHeight: number;
  theme?: PPTXTheme;
  mediaFiles: Map<string, Uint8Array>;
  relationships: Map<string, string>;
  /** Chart part XML strings, keyed by slide-relative path (e.g. "../charts/chart1.xml"). */
  chartFiles?: Map<string, string>;
  layout?: SlideLayoutInfo;
  master?: SlideMasterInfo;
}

export interface PPTXTheme {
  name: string;
  colors: Map<string, string>;
  fonts: {
    majorFont?: string;
    minorFont?: string;
    majorFontEA?: string;
    minorFontEA?: string;
  };
}

// Default text style definition (inherited from layout/master)
export interface TextStyleDef {
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  fontStyle?: 'normal' | 'italic';
  fontFamily?: string;
  color?: string;
}

// Placeholder definition from slide layout
export interface PlaceholderDef {
  type?: string;   // "title", "body", "sldNum", etc.
  idx?: number;
  x: number;
  y: number;
  width: number;
  height: number;
  defaultTextStyle?: TextStyleDef;
}

// Slide layout information
export interface SlideLayoutInfo {
  name: string;
  background?: PPTXBackground;
  elements: PPTXElement[];
  placeholders: PlaceholderDef[];
  relationships: Map<string, string>;
  mediaFiles: Map<string, Uint8Array>;
}

// Master text styles (titleStyle, bodyStyle)
export interface MasterTextStyles {
  titleStyle?: TextStyleDef[];
  bodyStyle?: TextStyleDef[];
}

// Slide master information
export interface SlideMasterInfo {
  background?: PPTXBackground;
  textStyles: MasterTextStyles;
  colors: Map<string, string>;
}

// EMU to pixel conversion constants
export const EMU_PER_INCH = 914400;
export const PIXELS_PER_INCH = 72;
export const EMU_TO_PIXEL = PIXELS_PER_INCH / EMU_PER_INCH;

// Helper function to convert EMU to pixels
export function emuToPixels(emu: number): number {
  return emu * EMU_TO_PIXEL;
}

// Helper function to convert points to pixels
export function pointsToPixels(points: number): number {
  return points * (PIXELS_PER_INCH / 72);
}

// Helper function to convert hundredths of a point to pixels
export function hundredthsToPixels(hundredths: number): number {
  return (hundredths / 100) * (PIXELS_PER_INCH / 72);
}

