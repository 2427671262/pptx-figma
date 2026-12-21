/**
 * Serialize the mock Figma page into a plain scene-graph (absolute coords,
 * resolved text runs) for rendering and per-element diffing.
 */
import { MockNode, TextNode } from './figma-mock';

export interface SceneFill {
  type: string;
  color?: { r: number; g: number; b: number; a?: number };
  opacity?: number;
  imageHash?: string;
  scaleMode?: string;
  imageTransform?: number[][];
  gradientStops?: Array<{ color: { r: number; g: number; b: number; a?: number }; position: number }>;
  gradientTransform?: number[][];
}

export interface SceneRun {
  start: number;
  end: number;
  text: string;
  fontFamily: string;
  fontStyle: string;
  fontSize: number;
  color: { r: number; g: number; b: number; a?: number };
  /** Paint opacity of the run's fill. */
  opacity?: number;
  decoration: string;
  /** Extra space after each character, px. */
  letterSpacing?: number;
  lineHeight?: { unit: string; value?: number };
  /** Non-solid fill of the run (e.g. a gradient), drawn instead of color. */
  paint?: SceneFill;
}

export interface SceneNode {
  id: string;
  type: string;
  name: string;
  x: number; // absolute
  y: number;
  width: number;
  height: number;
  rotation: number;
  opacity: number;
  /** false for a hidden layer (PowerPoint cNvPr hidden="1"). */
  visible?: boolean;
  fills: SceneFill[];
  strokes: SceneFill[];
  strokeWeight: number;
  /** Per-side stroke weights [top, right, bottom, left] when a frame sets them. */
  strokeSides?: number[];
  dashPattern: number[];
  strokeCap?: string;
  cornerRadius: number;
  /** [topLeft, topRight, bottomRight, bottomLeft] when set individually. */
  cornerRadii?: [number, number, number, number];
  effects?: any[];
  pointCount?: number;
  innerRadius?: number;
  arcData?: any;
  vectorPaths?: Array<{ windingRule: string; data: string }>;
  /** Mirrored transform's linear part [a, b, c, d] (Figma relativeTransform). */
  matrix?: [number, number, number, number];
  /** Source of an imported SVG (createNodeFromSvg). */
  svgSource?: string;
  vertexCaps?: string[];
  // text
  characters?: string;
  textAlignHorizontal?: string;
  textAlignVertical?: string;
  textAutoResize?: string;
  paragraphSpacing?: number;
  runs?: SceneRun[];
  children: SceneNode[];
}

function normFills(fills: any): SceneFill[] {
  if (!Array.isArray(fills)) return [];
  return fills.map((f) => ({
    type: f.type,
    color: f.color,
    opacity: f.opacity,
    imageHash: f.imageHash,
    scaleMode: f.scaleMode,
    imageTransform: f.imageTransform,
    gradientStops: f.gradientStops,
    gradientTransform: f.gradientTransform,
  }));
}

function pick<T>(ranges: Array<{ start: number; end: number; value: T }>, pos: number): T | undefined {
  // Last matching range wins (later setRange calls override).
  for (let i = ranges.length - 1; i >= 0; i--) {
    if (pos >= ranges[i].start && pos < ranges[i].end) return ranges[i].value;
  }
  return undefined;
}

function buildRuns(t: TextNode): SceneRun[] {
  const chars = [...t.characters];
  const runs: SceneRun[] = [];
  let cur: SceneRun | null = null;
  for (let i = 0; i < chars.length; i++) {
    const font = pick(t.rangeFont, i) ?? t.fontName;
    const size = pick(t.rangeSize, i) ?? t.fontSize;
    const fill = pick(t.rangeFill, i);
    const deco = pick(t.rangeDeco, i) ?? 'NONE';
    const color = (fill && fill[0] && fill[0].color) || (t.fills[0] && t.fills[0].color) || { r: 0, g: 0, b: 0 };
    const opacity = (fill && fill[0] && fill[0].opacity) ?? 1;
    const lh = pick(t.rangeLineHeight, i) ?? t.lineHeight;
    const ls = pick((t as any).rangeLetterSpacing, i);
    const spacing = ls && ls.unit === 'PIXELS' ? ls.value : 0;
    const paint = fill && fill[0] && fill[0].type !== 'SOLID' ? normFills([fill[0]])[0] : undefined;
    const sig = `${font.family}|${font.style}|${size}|${color.r},${color.g},${color.b},${opacity}|${deco}|${spacing}|${JSON.stringify(lh)}|${paint ? JSON.stringify(paint) : ''}`;
    if (cur && (cur as any)._sig === sig) {
      cur.text += chars[i];
      cur.end = i + 1;
    } else {
      cur = {
        start: i,
        end: i + 1,
        text: chars[i],
        fontFamily: font.family,
        fontStyle: font.style,
        fontSize: size,
        color,
        opacity,
        decoration: deco,
        letterSpacing: spacing || undefined,
        lineHeight: lh,
        paint,
      };
      (cur as any)._sig = sig;
      runs.push(cur);
    }
  }
  for (const r of runs) delete (r as any)._sig;
  return runs;
}

export function serializeNode(node: MockNode): SceneNode {
  const isText = node.type === 'TEXT';
  const t = node as unknown as TextNode;
  const height = isText ? t.computedHeight : node.height;
  const out: SceneNode = {
    id: node.id,
    type: node.type,
    name: node.name,
    x: node.absoluteX,
    y: node.absoluteY,
    width: node.width,
    height,
    rotation: node.rotation || 0,
    opacity: node.opacity ?? 1,
    ...(node.visible === false ? { visible: false } : {}),
    fills: normFills(node.fills),
    strokes: normFills(node.strokes),
    strokeWeight: node.strokeWeight || 0,
    strokeSides: (node as any).strokeTopWeight !== undefined
      ? [(node as any).strokeTopWeight, (node as any).strokeRightWeight, (node as any).strokeBottomWeight, (node as any).strokeLeftWeight].map((v) => v || 0)
      : undefined,
    dashPattern: node.dashPattern || [],
    ...((node as any).strokeCap && (node as any).strokeCap !== 'NONE' ? { strokeCap: (node as any).strokeCap } : {}),
    cornerRadius: typeof node.cornerRadius === 'number' ? node.cornerRadius : 0,
    children: node.children.map(serializeNode),
  };
  const anyNode = node as any;
  if ([anyNode.topLeftRadius, anyNode.topRightRadius, anyNode.bottomRightRadius, anyNode.bottomLeftRadius].some((v) => typeof v === 'number')) {
    out.cornerRadii = [anyNode.topLeftRadius ?? 0, anyNode.topRightRadius ?? 0, anyNode.bottomRightRadius ?? 0, anyNode.bottomLeftRadius ?? 0];
  }
  if (Array.isArray(anyNode.effects) && anyNode.effects.length) out.effects = anyNode.effects;
  if (node.type === 'POLYGON') out.pointCount = (node as any).pointCount;
  if (node.type === 'STAR') { out.pointCount = (node as any).pointCount; out.innerRadius = (node as any).innerRadius; }
  if (node.type === 'ELLIPSE') out.arcData = (node as any).arcData;
  if (node.type === 'VECTOR') { out.vectorPaths = (node as any).vectorPaths; if (anyNode.vertexCaps) out.vertexCaps = anyNode.vertexCaps; }
  if (anyNode.matrix) out.matrix = anyNode.matrix;
  if (anyNode.svgSource) out.svgSource = anyNode.svgSource;
  if (isText) {
    out.characters = t.characters;
    out.textAlignHorizontal = t.textAlignHorizontal;
    out.textAlignVertical = t.textAlignVertical;
    out.textAutoResize = t.textAutoResize;
    out.paragraphSpacing = t.paragraphSpacing || 0;
    out.runs = buildRuns(t);
  }
  return out;
}

export interface SlideScene {
  index: number;
  width: number;
  height: number;
  root: SceneNode;
}
