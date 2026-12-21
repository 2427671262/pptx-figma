import type { CustomPath } from '../parser/customGeometry';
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
  /** <p:cNvPr hidden="1">: not drawn by PowerPoint; imported as a hidden layer. */
  hidden?: boolean;
  /** Visual effects (shadows, glow) from spPr/effectLst or the theme effectRef. */
  effects?: PPTXEffect[];
}

/**
 * Corner radii as fractions of min(width, height), in Figma corner order.
 * Kept relative (like OOXML adj values) so group scaling stays exact: the
 * converter multiplies by the final min(width, height).
 */
export interface PPTXCornerAdj {
  topLeft: number;
  topRight: number;
  bottomRight: number;
  bottomLeft: number;
}

/** Outer/inner shadow. Lengths in px, direction in degrees (clockwise from +x, y down). */
export interface PPTXShadowEffect {
  type: 'outerShadow' | 'innerShadow';
  color: string;
  opacity: number;
  blurRadius: number;
  distance: number;
  direction: number;
  /** Shadow scale (1 = 100%). Outer shadows only. */
  scaleX?: number;
  scaleY?: number;
  /** Anchor the scale is applied about (OOXML algn: tl, t, tr, l, ctr, r, bl, b, br). */
  align?: string;
}

export interface PPTXGlowEffect {
  type: 'glow';
  color: string;
  opacity: number;
  radius: number;
}

export type PPTXEffect = PPTXShadowEffect | PPTXGlowEffect;

/**
 * <a:bodyPr>: how text sits in its box. Insets are in points; PowerPoint's
 * defaults are 7.2pt left/right and 3.6pt top/bottom.
 */
export interface PPTXBodyProps {
  /** false for wrap="none": each paragraph stays on one line. */
  wrap: boolean;
  insets: { l: number; t: number; r: number; b: number };
  anchor: 'top' | 'middle' | 'bottom';
  /** normAutofit: PowerPoint shrank the text to fit by this factor (0–1). */
  fontScale?: number;
  /** normAutofit lnSpcReduction (0–1), subtracted from line spacing. */
  lineSpacingReduction?: number;
}

export interface PPTXTextElement extends PPTXBaseElement {
  type: 'text';
  paragraphs: PPTXParagraph[];
  bodyProps?: PPTXBodyProps;
  backgroundColor?: string;
  /** Alpha of backgroundColor (0-1). */
  backgroundOpacity?: number;
  borderColor?: string;
  borderWidth?: number;
}

export interface PPTXParagraph {
  runs: PPTXTextRun[];
  alignment?: 'left' | 'center' | 'right' | 'justify';
  /** Line spacing as a multiple of single spacing (lnSpc/spcPct), e.g. 0.9. */
  lineSpacing?: number;
  /** Exact line spacing in points (lnSpc/spcPts). */
  lineSpacingPts?: number;
  /** Space before / after the paragraph, in points (spcPts only). */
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
  /** Alpha of color (0-1). */
  opacity?: number;
  /** Run-level text effects (rPr/effectLst), e.g. text shadow. */
  effects?: PPTXEffect[];
  highlight?: string;
  /** Gradient text fill (rPr/gradFill); takes the place of color. */
  gradient?: PPTXFill;  /** Character spacing in points (rPr/@spc, hundredths of a point). */
  letterSpacing?: number;
  /** Baseline offset in percent of the font size (rPr/@baseline): >0 superscript, <0 subscript. */
  baseline?: number;
  /** Capitalisation (rPr/@cap). */
  cap?: 'all' | 'small';
}

export interface PPTXShapeElement extends PPTXBaseElement {
  type: 'shape';
  shapeType: PPTXShapeType;
  fill?: PPTXFill;
  stroke?: PPTXStroke;
  text?: PPTXParagraph[];
  bodyProps?: PPTXBodyProps;
  /** Absolute radius in px (legacy / inferred shapes). cornerAdj wins when set. */
  cornerRadius?: number;
  cornerAdj?: PPTXCornerAdj;
  points?: Array<{ x: number; y: number }>;
  /** Preset geometry this importer has no outline for (drawn as a rectangle, and reported). */
  unknownPreset?: string;
  /** Outline of custom geometry (shapeType 'custom'), in fractions of the box. */
  customPaths?: CustomPath[];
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
  /** Linear gradient angle in degrees (OOXML lin/@ang: clockwise from +x). */
  gradientAngle?: number;
  /** OOXML lin/@scaled: the angle is defined in a unit square stretched to the shape. */
  gradientScaled?: boolean;
  /** 'radial' for path="circle"/"shape"/"rect" gradients. */
  gradientKind?: 'linear' | 'radial';
  /** Radial gradient center as fractions of the box (from fillToRect). */
  gradientCenter?: { x: number; y: number };
}

export interface PPTXStroke {
  color: string;
  width: number;
  opacity?: number;
  dashPattern?: 'solid' | 'dash' | 'dot' | 'dashDot';
  /** Dash/gap lengths in multiples of the line width (from <a:prstDash>). */
  dash?: number[];
  /** Line cap (<a:ln cap="rnd|sq">); flat when absent. Shapes every dash, so "dot" + round = round dots. */
  cap?: 'round' | 'square';
  /** Gradient line fill (<a:ln><a:gradFill>); `color` then holds the first stop as a fallback. */
  gradient?: PPTXFill;
  /** End marker at the start of the line / path (<a:headEnd type>). */
  headEnd?: PPTXLineEnd;
  /** End marker at the end of the line / path (<a:tailEnd type>). */
  tailEnd?: PPTXLineEnd;
}

export type PPTXLineEnd = 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';

export interface PPTXImageElement extends PPTXBaseElement {
  type: 'image';
  imageData: Uint8Array;
  mimeType: string;
  /** Picture transparency from blip/alphaModFix (0-1). */
  opacity?: number;
  /** Rounded picture frame (prstGeom roundRect & co.). */
  cornerAdj?: PPTXCornerAdj;
  /** Picture clipped to an ellipse (prstGeom ellipse). */
  ellipse?: boolean;
  cropRect?: { x: number; y: number; width: number; height: number };
  /** Set when the picture is a video's poster frame; data only when the file was kept for import. */
  video?: { fileName?: string; data?: Uint8Array };
  /** <a:srcRect> edge insets as fractions of the image (negative = padding). */
  crop?: { l: number; t: number; r: number; b: number };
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
  /** Undefined = no fill (PowerPoint shows what is behind the table). */
  backgroundColor?: string;
  backgroundOpacity?: number;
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
  /** ser/spPr fill (solid or gradient); takes the place of color when set. */
  fill?: PPTXFill;
  /** Per-point fills (c:dPt), keyed by category index. */
  pointFills?: Record<number, PPTXFill>;
  /** Number format of the values (numCache formatCode). */
  formatCode?: string;
  /** Data labels (c:dLbls) for this series. */
  dataLabels?: PPTXChartDataLabels;
}

/** Text look of chart labels (from a txPr defRPr). */
export interface PPTXChartTextStyle {
  fontSize?: number;
  color?: string;
  bold?: boolean;
  fontFamily?: string;
}

export interface PPTXChartDataLabels {
  showValue: boolean;
  style?: PPTXChartTextStyle;
  numFmt?: string;
  position?: string;
  /** Per-point overrides (c:dLbl): visibility, style, manual offset as fractions of the chart. */
  points?: Record<number, { show?: boolean; style?: PPTXChartTextStyle; dx?: number; dy?: number }>;
}

export interface PPTXChartAxis {
  deleted: boolean;
  min?: number;
  max?: number;
  /** Major gridline stroke; undefined = no gridlines. */
  gridlines?: { color: string; width: number; opacity?: number };
  /** Axis line; undefined = none drawn. */
  line?: { color: string; width: number; opacity?: number };
  numFmt?: string;
  style?: PPTXChartTextStyle;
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
  /** chartSpace/spPr fill: undefined = PowerPoint default (white), type 'none' = transparent. */
  chartFill?: PPTXFill;
  /** plotArea/spPr fill. */
  plotFill?: PPTXFill;
  /** Plot area inner box as fractions of the chart (c:manualLayout). */
  plotLayout?: { x: number; y: number; w: number; h: number };
  /** Bar charts: gap between categories as % of bar width (default 150) and series overlap %. */
  gapWidth?: number;
  overlap?: number;
  catAxis?: PPTXChartAxis;
  valAxis?: PPTXChartAxis;
  /** Default text look (chartSpace txPr). */
  textStyle?: PPTXChartTextStyle;
  /** Whether a legend element is present. */
  legend?: boolean;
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
  /**
   * SmartArt parts by slide-relative path ("../diagrams/drawing1.xml"): the
   * XML, and for drawings their own relationships (pictures inside the diagram).
   */
  diagrams?: Map<string, { xml: string; rels?: Map<string, string> }>;
  /** ppt/tableStyles.xml: style id → <a:tblStyle>. */
  tableStyles?: Map<string, any>;
  /** presentation.xml <p:defaultTextStyle> per level: the base of every text box's inheritance. */
  presentationTextStyle?: TextStyleDef[];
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
  /** Raw <a:effectStyle> elements from the format scheme (effectRef idx is 1-based). */
  effectStyles?: any[];
}

// Default text style definition (inherited from layout/master)
export interface TextStyleDef {
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  fontStyle?: 'normal' | 'italic';
  fontFamily?: string;
  color?: string;
  /** Gradient text fill from a list-style level (defRPr/gradFill). */
  gradient?: PPTXFill;
  /** Paragraph alignment from a list-style level (lvlNpPr algn). */
  alignment?: 'left' | 'center' | 'right' | 'justify';
  /** Line spacing from a list-style level (lvlNpPr lnSpc), see PPTXParagraph. */
  lineSpacing?: number;
  lineSpacingPts?: number;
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
  /** False when the layout hides the master's graphics (showMasterSp="0"). */
  showMasterSp?: boolean;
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
  /** Non-placeholder decoration elements drawn behind every slide. */
  elements?: PPTXElement[];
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

