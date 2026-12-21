/**
 * Headless mock of the Figma plugin API.
 *
 * Importing this module installs `globalThis.figma` (and `__html__`) so the REAL
 * converter code in src/converters/* and src/code.ts can run unchanged in Node.
 *
 * The coordinate semantics deliberately mirror Figma where the known bugs live:
 *  - appendChild() PRESERVES a node's absolute position (recomputing local x/y),
 *  - figma.group() builds a bounding-box group and reparents children,
 *  - resize() updates read-back width/height,
 *  - TextNode with textAutoResize='HEIGHT' grows height via a measurement shim.
 *
 * After conversion, call serialize() (see serialize.ts) on figma.currentPage.
 */
import { layoutStyled, CharStyle, TextLayout } from './text-measure';
import { readImageSize, FIGMA_MAX_IMAGE_SIZE } from '../../src/parser/imageSize';

export interface ImageRecord {
  bytes: Uint8Array;
  mime?: string;
}

export const imageRegistry = new Map<string, ImageRecord>();
export const fontRequests: Array<{ family: string; style: string }> = [];
export const warnings: string[] = [];

let idCounter = 0;
function nextId(): string {
  idCounter += 1;
  return `n${idCounter}`;
}

function hashBytes(bytes: Uint8Array): string {
  // Cheap deterministic content hash (FNV-1a over a sample + length).
  let h = 0x811c9dc5;
  const step = Math.max(1, Math.floor(bytes.length / 512));
  for (let i = 0; i < bytes.length; i += step) {
    h ^= bytes[i];
    h = Math.imul(h, 0x01000193);
  }
  return `img_${(h >>> 0).toString(16)}_${bytes.length}`;
}

type Paint = any;

class MockNode {
  id = nextId();
  type = 'NODE';
  name = '';
  // Local coordinates (relative to parent), Figma-style.
  x = 0;
  y = 0;
  width = 0;
  height = 0;
  rotation = 0;
  visible = true;
  opacity = 1;
  fills: Paint[] = [];
  strokes: Paint[] = [];
  strokeWeight = 0;
  strokeAlign = 'CENTER';
  dashPattern: number[] = [];
  cornerRadius = 0;
  // Per-corner radii (Figma sets these individually; undefined = use cornerRadius).
  topLeftRadius?: number;
  topRightRadius?: number;
  bottomRightRadius?: number;
  bottomLeftRadius?: number;
  effects: any[] = [];
  clipsContent = false;
  // Auto Layout (frames) and Auto Layout child properties.
  layoutMode: 'NONE' | 'VERTICAL' | 'HORIZONTAL' = 'NONE';
  primaryAxisSizingMode = 'FIXED';
  counterAxisSizingMode = 'FIXED';
  primaryAxisAlignItems = 'MIN';
  counterAxisAlignItems = 'MIN';
  itemSpacing = 0;
  paddingTop = 0;
  paddingBottom = 0;
  paddingLeft = 0;
  paddingRight = 0;
  layoutAlign = 'INHERIT';
  layoutGrow = 0;
  layoutPositioning = 'AUTO';
  minHeight: number | null = null;
  parent: MockNode | null = null;
  children: MockNode[] = [];

  /** Linear part of a mirrored transform (set through relativeTransform). */
  matrix?: [number, number, number, number];

  get relativeTransform(): number[][] {
    if (this.matrix) {
      const [a, b, c, d] = this.matrix;
      return [[a, b, this.x], [c, d, this.y]];
    }
    const r = (this.rotation * Math.PI) / 180;
    return [[Math.cos(r), Math.sin(r), this.x], [-Math.sin(r), Math.cos(r), this.y]];
  }
  /** Like Figma: origin moves to (tx, ty); rotation follows; mirrors are kept. */
  set relativeTransform(m: number[][]) {
    const [[a, b, tx], [c, d, ty]] = m;
    this.x = tx;
    this.y = ty;
    // Mirrors and skews (synthetic italic) keep the full linear part.
    const skewed = Math.abs(a * b + c * d) > 1e-9;
    if (a * d - b * c < 0 || skewed) {
      this.matrix = [a, b, c, d];
      this.rotation = 0;
    } else {
      this.matrix = undefined;
      this.rotation = (Math.atan2(b, a) * 180) / Math.PI;
    }
  }

  /** Like Figma: this node's transform composed with every ancestor's. */
  get absoluteTransform(): number[][] {
    const m = this.relativeTransform;
    if (!this.parent) return m;
    const p = this.parent.absoluteTransform;
    return [
      [p[0][0] * m[0][0] + p[0][1] * m[1][0], p[0][0] * m[0][1] + p[0][1] * m[1][1], p[0][0] * m[0][2] + p[0][1] * m[1][2] + p[0][2]],
      [p[1][0] * m[0][0] + p[1][1] * m[1][0], p[1][0] * m[0][1] + p[1][1] * m[1][1], p[1][0] * m[0][2] + p[1][1] * m[1][2] + p[1][2]],
    ];
  }

  get absoluteX(): number {
    return this.parent ? this.parent.absoluteX + this.x : this.x;
  }
  get absoluteY(): number {
    return this.parent ? this.parent.absoluteY + this.y : this.y;
  }

  resize(w: number, h: number): void {
    this.width = w;
    this.height = h;
  }
  resizeWithoutConstraints(w: number, h: number): void {
    this.resize(w, h);
  }

  appendChild(child: MockNode): void {
    // Figma preserves the child's absolute position on reparent.
    const ax = child.absoluteX;
    const ay = child.absoluteY;
    if (child.parent) {
      const idx = child.parent.children.indexOf(child);
      if (idx >= 0) child.parent.children.splice(idx, 1);
    }
    child.parent = this;
    this.children.push(child);
    child.x = ax - this.absoluteX;
    child.y = ay - this.absoluteY;
  }

  insertChild(index: number, child: MockNode): void {
    this.appendChild(child);
    this.children.pop();
    this.children.splice(index, 0, child);
  }

  remove(): void {
    if (this.parent) {
      const idx = this.parent.children.indexOf(this);
      if (idx >= 0) this.parent.children.splice(idx, 1);
      this.parent = null;
    }
  }
}

class FrameNode extends MockNode {
  type = 'FRAME';
}
class RectangleNode extends MockNode {
  type = 'RECTANGLE';
}
class EllipseNode extends MockNode {
  type = 'ELLIPSE';
  arcData: any = { startingAngle: 0, endingAngle: Math.PI * 2, innerRadius: 0 };
}
class PolygonNode extends MockNode {
  type = 'POLYGON';
  pointCount = 3;
}
class StarNode extends MockNode {
  type = 'STAR';
  pointCount = 5;
  innerRadius = 0.5;
}
class LineNode extends MockNode {
  type = 'LINE';
  strokeCap = 'NONE';
}
class VectorNode extends MockNode {
  type = 'VECTOR';
  private _paths: Array<{ windingRule: string; data: string }> = [];
  /**
   * Like Figma: setting paths re-bases them so their bounds start at (0,0),
   * moves the node by the removed offset and sizes it to the bounds.
   * (Bounds here include control points; close enough for tests.)
   */
  get vectorPaths() { return this._paths; }
  set vectorPaths(paths: Array<{ windingRule: string; data: string }>) {
    const nums = (d: string) => (d.match(/-?\d*\.?\d+(?:e-?\d+)?/gi) || []).map(Number);
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (const p of paths) {
      const n = nums(p.data);
      for (let i = 0; i + 1 < n.length; i += 2) {
        minX = Math.min(minX, n[i]); maxX = Math.max(maxX, n[i]);
        minY = Math.min(minY, n[i + 1]); maxY = Math.max(maxY, n[i + 1]);
      }
    }
    if (!Number.isFinite(minX)) { this._paths = paths; return; }
    this._paths = paths.map((p) => {
      let k = 0;
      const data = p.data.replace(/-?\d*\.?\d+(?:e-?\d+)?/gi, (m) => String(Number(m) - (k++ % 2 === 0 ? minX : minY)));
      return { ...p, data };
    });
    this.x += minX;
    this.y += minY;
    this.width = maxX - minX;
    this.height = maxY - minY;
  }
  strokeCap = 'NONE';
  /** The path as a network: one vertex per on-curve point, joined in order (enough for open strokes). */
  get vectorNetwork() {
    const vertices: Array<{ x: number; y: number; strokeCap: string }> = [];
    const segments: Array<{ start: number; end: number }> = [];
    for (const p of this._paths) {
      let prev = -1, first = -1;
      for (const m of p.data.matchAll(/([MLCQZ])([^MLCQZ]*)/gi)) {
        const n = (m[2].match(/-?\d*\.?\d+(?:e-?\d+)?/gi) || []).map(Number);
        const cmd = m[1].toUpperCase();
        if (cmd === 'Z') { if (prev >= 0 && first >= 0 && prev !== first) segments.push({ start: prev, end: first }); continue; }
        if (n.length < 2) continue;
        vertices.push({ x: n[n.length - 2], y: n[n.length - 1], strokeCap: 'NONE' });
        const at = vertices.length - 1;
        if (cmd === 'M') first = at; else if (prev >= 0) segments.push({ start: prev, end: at });
        prev = at;
      }
    }
    if (this.vertexCaps && this.vertexCaps.length === vertices.length) vertices.forEach((v, i) => { v.strokeCap = this.vertexCaps![i]; });
    return { vertices, segments, regions: [] };
  }
  /** Per-vertex caps from setVectorNetworkAsync (start, end). */
  vertexCaps?: string[];
  async setVectorNetworkAsync(net: { vertices: Array<{ x: number; y: number; strokeCap?: string }>; segments: Array<{ start: number; end: number }> }) {
    // Caps added to a path that is already there (a connector): keep its curves.
    if (!this._paths.length) {
      const ox = this.x, oy = this.y;
      const data = net.segments.map((sg) => {
        const a = net.vertices[sg.start], b = net.vertices[sg.end];
        return `M ${a.x} ${a.y} L ${b.x} ${b.y}`;
      }).join(' ');
      this.vectorPaths = [{ windingRule: 'NONE', data }];
      this.x = ox; this.y = oy; // network coordinates are kept as given here
    }
    this.vertexCaps = net.vertices.map((v) => v.strokeCap || 'NONE');
  }
  strokeJoin = 'MITER';
}
class GroupNode extends MockNode {
  type = 'GROUP';
}

interface RangeStyle<T> {
  start: number;
  end: number;
  value: T;
}

class TextNode extends MockNode {
  constructor() {
    super();
    // Like Figma: with auto-height, `height` reads back the measured text
    // height, not the box it was resized to.
    let boxHeight = 0;
    let boxWidth = 0;
    // WIDTH_AND_HEIGHT: width reads back the widest line.
    Object.defineProperty(this, 'width', {
      get: () => (this.textAutoResize === 'WIDTH_AND_HEIGHT' ? this.layout().width : boxWidth),
      set: (v: number) => { boxWidth = v; },
      configurable: true,
      enumerable: true,
    });
    Object.defineProperty(this, 'height', {
      get: () => (this.textAutoResize === 'HEIGHT' || this.textAutoResize === 'WIDTH_AND_HEIGHT'
        ? this.computedHeight
        : boxHeight),
      set: (v: number) => { boxHeight = v; },
      configurable: true,
      enumerable: true,
    });
  }
  type = 'TEXT';
  characters = '';
  fontSize = 12;
  fontName: { family: string; style: string } = { family: 'Inter', style: 'Regular' };
  textAlignHorizontal = 'LEFT';
  textAlignVertical = 'TOP';
  textAutoResize = 'NONE';
  lineHeight: any = { unit: 'AUTO' };
  paragraphSpacing = 0;
  private _width = 0;

  rangeFont: RangeStyle<{ family: string; style: string }>[] = [];
  rangeSize: RangeStyle<number>[] = [];
  rangeFill: RangeStyle<Paint[]>[] = [];
  rangeDeco: RangeStyle<string>[] = [];
  rangeLineHeight: RangeStyle<any>[] = [];

  resize(w: number, h: number): void {
    this._width = w;
    this.width = w;
    this.height = h;
  }

  // Auto-height: recompute when read if enabled.
  get computedHeight(): number {
    if (this.textAutoResize === 'HEIGHT' || this.textAutoResize === 'WIDTH_AND_HEIGHT') {
      return this.layout().height;
    }
    return this.height;
  }

  styleAt(i: number): CharStyle {
    const last = <T,>(rs: RangeStyle<T>[]): T | undefined => {
      for (let k = rs.length - 1; k >= 0; k--) if (i >= rs[k].start && i < rs[k].end) return rs[k].value;
      return undefined;
    };
    const font = last(this.rangeFont) ?? this.fontName;
    return {
      size: last(this.rangeSize) ?? this.fontSize,
      family: font.family,
      bold: /bold|black|heavy|semi/i.test(font.style),
      lineHeight: last(this.rangeLineHeight) ?? this.lineHeight,
    };
  }

  /** Layout as Figma would: wrapped to the box unless the node auto-sizes its width. */
  layout(): TextLayout {
    const wrapW = this.textAutoResize === 'WIDTH_AND_HEIGHT' ? null : (this._width || 1);
    return layoutStyled(this.characters, (i) => this.styleAt(i), wrapW, this.paragraphSpacing || 0);
  }

  dominantFontSize(): number {
    if (this.rangeSize.length > 0) {
      // Pick the most common size weighted by char count.
      const counts = new Map<number, number>();
      for (const r of this.rangeSize) counts.set(r.value, (counts.get(r.value) ?? 0) + (r.end - r.start));
      let best = this.fontSize;
      let bestN = -1;
      for (const [sz, n] of counts) if (n > bestN) { bestN = n; best = sz; }
      return best;
    }
    return this.fontSize;
  }

  setRangeFontName(start: number, end: number, value: { family: string; style: string }): void {
    this.rangeFont.push({ start, end, value });
  }
  setRangeFontSize(start: number, end: number, value: number): void {
    this.rangeSize.push({ start, end, value });
  }
  setRangeFills(start: number, end: number, value: Paint[]): void {
    this.rangeFill.push({ start, end, value });
  }
  setRangeTextDecoration(start: number, end: number, value: string): void {
    this.rangeDeco.push({ start, end, value });
  }
  setRangeLineHeight(start: number, end: number, value: any): void {
    this.rangeLineHeight.push({ start, end, value });
  }
  rangeLetterSpacing: Array<{ start: number; end: number; value: any }> = [];
  rangeTextCase: Array<{ start: number; end: number; value: string }> = [];
  setRangeLetterSpacing(start: number, end: number, value: any): void {
    this.rangeLetterSpacing.push({ start, end, value });
  }
  setRangeTextCase(start: number, end: number, value: string): void {
    this.rangeTextCase.push({ start, end, value });
  }
  setRangeFontSizeAll(): void { /* noop */ }
}

const currentPage = new (class Page extends MockNode {
  type = 'PAGE';
  selection: MockNode[] = [];
})();

function track<T extends MockNode>(node: T): T {
  // Newly created nodes are parented to the current page by default (Figma behavior).
  currentPage.appendChild(node);
  return node;
}

export const figma = {
  currentPage,
  showUI: (_html?: string, _opts?: any) => {},
  ui: {
    postMessage: (_msg: any) => {},
    onmessage: null as any,
  },
  viewport: {
    scrollAndZoomIntoView: (_nodes: any[]) => {},
    center: { x: 0, y: 0 },
    zoom: 1,
  },
  notify: (_msg: string) => {},
  closePlugin: () => {},

  loadFontAsync: async (font: { family: string; style: string }): Promise<void> => {
    fontRequests.push(font);
  },
  listAvailableFontsAsync: async () => [],

  createFrame: () => track(new FrameNode()),
  createRectangle: () => track(new RectangleNode()),
  createEllipse: () => track(new EllipseNode()),
  createPolygon: () => track(new PolygonNode()),
  createStar: () => track(new StarNode()),
  createLine: () => track(new LineNode()),
  createVector: () => track(new VectorNode()),
  createText: () => track(new TextNode()),
  /** SVG import: a frame of the SVG's size; the harness renders the SVG itself. */
  createNodeFromSvg: (svg: string) => {
    const f = track(new FrameNode());
    const tag = svg.match(/<svg\b[^>]*>/i)?.[0] || '';
    const num = (n: string) => parseFloat(tag.match(new RegExp(`\\s${n}\\s*=\\s*["']([^"']*)["']`, 'i'))?.[1] || '0');
    f.width = num('width') || 100;
    f.height = num('height') || 100;
    (f as any).svgSource = svg;
    return f;
  },

  createImage: (bytes: Uint8Array) => {
    // Real Figma throws for images over 4096 px on either side.
    const size = readImageSize(bytes);
    if (size && (size.width > FIGMA_MAX_IMAGE_SIZE || size.height > FIGMA_MAX_IMAGE_SIZE)) {
      throw new Error('Image is too large');
    }
    const hash = hashBytes(bytes);
    if (!imageRegistry.has(hash)) imageRegistry.set(hash, { bytes });
    return { hash, getBytesAsync: async () => bytes };
  },

  group: (nodes: MockNode[], parent: MockNode, _index?: number): GroupNode => {
    const g = new GroupNode();
    parent.appendChild(g);
    // Bounding box from current absolute positions.
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (const n of nodes) {
      const ax = n.absoluteX, ay = n.absoluteY;
      minX = Math.min(minX, ax);
      minY = Math.min(minY, ay);
      maxX = Math.max(maxX, ax + n.width);
      maxY = Math.max(maxY, ay + n.height);
    }
    if (!isFinite(minX)) { minX = minY = maxX = maxY = 0; }
    g.x = minX - parent.absoluteX;
    g.y = minY - parent.absoluteY;
    g.width = maxX - minX;
    g.height = maxY - minY;
    for (const n of nodes) g.appendChild(n);
    return g;
  },
};

export function resetFigma(): void {
  currentPage.children = [];
  currentPage.selection = [];
  // Images persist like real Figma image hashes (figmaImage caches them across slides).
  fontRequests.length = 0;
  warnings.length = 0;
  idCounter = 0;
}

// Install globals so the real converter code can run.
(globalThis as any).figma = figma;
(globalThis as any).__html__ = '<html></html>';

// Capture console warnings/errors emitted by converters for the report.
const origWarn = console.warn.bind(console);
const origError = console.error.bind(console);
console.warn = (...args: any[]) => { warnings.push(args.map(String).join(' ')); origWarn(...args); };
console.error = (...args: any[]) => { warnings.push(args.map(String).join(' ')); origError(...args); };

export {
  MockNode, FrameNode, RectangleNode, EllipseNode,
  PolygonNode, StarNode, LineNode, GroupNode, TextNode,
};
export { currentPage };


// ---------------------------------------------------------------------------
// Auto Layout simulation (subset used by src/structure/autoLayout.ts):
// VERTICAL/HORIZONTAL flow, padding, itemSpacing, primary/counter alignment,
// STRETCH children, minHeight, hug (AUTO) counter axis, ABSOLUTE children.
// Call applyAutoLayouts(root) before serializing.
// ---------------------------------------------------------------------------

function layoutHeight(n: MockNode): number {
  const h = n.type === 'TEXT' ? (n as any).computedHeight : n.height;
  return Math.max(h, n.minHeight ?? 0);
}

function layoutFrame(f: MockNode): void {
  if (f.layoutMode === 'NONE') return;
  const flow = f.children.filter((c) => c.layoutPositioning !== 'ABSOLUTE' && c.visible);
  const innerW = f.width - f.paddingLeft - f.paddingRight;
  if (f.layoutMode === 'VERTICAL') {
    for (const c of flow) {
      if (c.layoutAlign === 'STRETCH') c.resize(innerW, c.height);
      layoutFrame(c);
    }
    let y = f.paddingTop;
    for (const c of flow) {
      let x = f.paddingLeft;
      if (c.layoutAlign !== 'STRETCH') {
        if (f.counterAxisAlignItems === 'CENTER') x = f.paddingLeft + (innerW - c.width) / 2;
        else if (f.counterAxisAlignItems === 'MAX') x = f.paddingLeft + innerW - c.width;
      }
      c.x = x;
      c.y = y;
      y += layoutHeight(c) + f.itemSpacing;
    }
    if (f.primaryAxisSizingMode === 'AUTO') f.height = y - (flow.length ? f.itemSpacing : 0) + f.paddingBottom;
  } else {
    for (const c of flow) layoutFrame(c);
    const total = flow.reduce((s, c) => s + c.width, 0) + f.itemSpacing * Math.max(0, flow.length - 1);
    let x = f.paddingLeft;
    if (f.primaryAxisAlignItems === 'CENTER') x = f.paddingLeft + (innerW - total) / 2;
    else if (f.primaryAxisAlignItems === 'MAX') x = f.paddingLeft + innerW - total;
    let maxH = 0;
    for (const c of flow) {
      c.x = x;
      c.y = f.paddingTop;
      x += c.width + f.itemSpacing;
      maxH = Math.max(maxH, layoutHeight(c));
    }
    if (f.counterAxisSizingMode === 'AUTO') f.height = f.paddingTop + maxH + f.paddingBottom;
  }
}

/** Run Auto Layout on every auto-layout frame under `root` (outermost first). */
export function applyAutoLayouts(root: any): void {
  const visit = (n: MockNode) => {
    if (n.layoutMode !== 'NONE') {
      layoutFrame(n);
      return; // layoutFrame recurses into nested auto-layout children
    }
    for (const c of n.children) visit(c);
  };
  visit(root as MockNode);
}
