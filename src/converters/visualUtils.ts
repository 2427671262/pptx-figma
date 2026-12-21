/**
 * PPTX → Figma mapping of the "visual detail" properties: paint alpha,
 * gradients, corner radii and effects (shadows / glow). Every formula here has
 * an inverse that a future Figma → PPTX exporter must use, so keep them exact
 * and documented.
 */
import { PPTXCornerAdj, PPTXEffect, PPTXFill } from '../types/pptx';

export function hexToRgb(hex: string): RGB {
  const clean = hex.replace('#', '');
  return {
    r: parseInt(clean.substring(0, 2), 16) / 255,
    g: parseInt(clean.substring(2, 4), 16) / 255,
    b: parseInt(clean.substring(4, 6), 16) / 255,
  };
}

const clamp01 = (v: number | undefined, def = 1) =>
  v === undefined || isNaN(v) ? def : Math.max(0, Math.min(1, v));

// ---------------------------------------------------------------------------
// Paints
// ---------------------------------------------------------------------------

type Affine = [[number, number, number], [number, number, number]];

function invertAffine(m: Affine): Affine {
  const [[a, b, c], [d, e, f]] = m;
  const det = a * e - b * d;
  if (Math.abs(det) < 1e-12) return [[1, 0, 0], [0, 1, 0]];
  return [
    [e / det, -b / det, (b * f - c * e) / det],
    [-d / det, a / det, (c * d - a * f) / det],
  ];
}

/**
 * Figma's gradientTransform maps the node's normalized box (0..1) into
 * gradient space, where a linear gradient runs from (0, 0.5) to (1, 0.5).
 * We build the inverse (gradient space → box) from the start/end handles and
 * the iso-line direction, then invert it.
 */
export function linearGradientTransform(angleDeg: number, w: number, h: number, scaled: boolean): Transform {
  const t = (angleDeg * Math.PI) / 180;
  const cos = Math.cos(t);
  const sin = Math.sin(t);
  let dx: number, dy: number, px: number, py: number;
  if (scaled || w <= 0 || h <= 0) {
    // Angle defined in the unit square that is stretched to the shape.
    const half = (Math.abs(cos) + Math.abs(sin)) / 2;
    dx = cos * half; dy = sin * half;
    px = -sin; py = cos;
  } else {
    // Angle in real (pixel) space; the gradient spans the box's projection.
    const half = (w * Math.abs(cos) + h * Math.abs(sin)) / 2;
    dx = (cos * half) / w; dy = (sin * half) / h;
    px = -sin / w; py = cos / h;
    const n = Math.hypot(px, py) || 1;
    px /= n; py /= n;
  }
  const sx = 0.5 - dx, sy = 0.5 - dy; // start handle (normalized)
  const ex = 0.5 + dx, ey = 0.5 + dy; // end handle
  const m: Affine = [
    [ex - sx, px, sx - 0.5 * px],
    [ey - sy, py, sy - 0.5 * py],
  ];
  return invertAffine(m) as Transform;
}

/**
 * Radial gradient centered at `center` (fractions of the box) whose stop 1
 * reaches the farthest corner — PowerPoint's path="circle" behaviour.
 */
export function radialGradientTransform(center: { x: number; y: number }, w: number, h: number): Transform {
  const W = Math.max(w, 1e-6), H = Math.max(h, 1e-6);
  const cx = center.x * W, cy = center.y * H;
  const R = Math.max(
    Math.hypot(cx, cy), Math.hypot(W - cx, cy), Math.hypot(cx, H - cy), Math.hypot(W - cx, H - cy),
  );
  const m: Affine = [
    [(2 * R) / W, 0, center.x - R / W],
    [0, (2 * R) / H, center.y - R / H],
  ];
  return invertAffine(m) as Transform;
}

/** Figma paints for a PPTX fill on a box of size w×h. */
export function fillToPaints(fill: PPTXFill | undefined, w: number, h: number): Paint[] {
  if (!fill || fill.type === 'none') return [];
  if (fill.type === 'gradient' && fill.gradientStops && fill.gradientStops.length) {
    const stops: ColorStop[] = fill.gradientStops.map((s) => ({
      color: { ...hexToRgb(s.color), a: clamp01(s.opacity) },
      position: clamp01(s.position, 0),
    }));
    if (stops.length === 1) stops.push({ ...stops[0], position: 1 });
    if (fill.gradientKind === 'radial') {
      return [{
        type: 'GRADIENT_RADIAL',
        gradientTransform: radialGradientTransform(fill.gradientCenter || { x: 0.5, y: 0.5 }, w, h),
        gradientStops: stops,
      }];
    }
    return [{
      type: 'GRADIENT_LINEAR',
      gradientTransform: linearGradientTransform(fill.gradientAngle || 0, w, h, !!fill.gradientScaled),
      gradientStops: stops,
    }];
  }
  if (fill.color) {
    return [{ type: 'SOLID', color: hexToRgb(fill.color), opacity: clamp01(fill.opacity) }];
  }
  return [];
}

export function solidPaint(color: string, opacity?: number): SolidPaint {
  return { type: 'SOLID', color: hexToRgb(color), opacity: clamp01(opacity) };
}

// ---------------------------------------------------------------------------
// Corners
// ---------------------------------------------------------------------------

/**
 * OOXML: radius = adj / 100000 × min(w, h)  (adj stored here as a fraction).
 * Inverse for export: adj = round(r / min(w, h) × 100000), capped at 50000.
 */
export function cornerRadiiPx(adj: PPTXCornerAdj, w: number, h: number) {
  const ss = Math.max(0, Math.min(w, h));
  return {
    topLeft: adj.topLeft * ss,
    topRight: adj.topRight * ss,
    bottomRight: adj.bottomRight * ss,
    bottomLeft: adj.bottomLeft * ss,
  };
}

export function applyCorners(
  node: SceneNode,
  w: number,
  h: number,
  adj?: PPTXCornerAdj,
  legacyRadius?: number,
): void {
  const n = node as any;
  if (adj) {
    const r = cornerRadiiPx(adj, w, h);
    if (r.topLeft === r.topRight && r.topLeft === r.bottomRight && r.topLeft === r.bottomLeft) {
      n.cornerRadius = r.topLeft;
    } else {
      n.topLeftRadius = r.topLeft;
      n.topRightRadius = r.topRight;
      n.bottomRightRadius = r.bottomRight;
      n.bottomLeftRadius = r.bottomLeft;
    }
  } else if (legacyRadius) {
    n.cornerRadius = legacyRadius;
  }
}

// ---------------------------------------------------------------------------
// Effects
// ---------------------------------------------------------------------------

/**
 * Calibrated against PowerPoint's own renders (test/harness/make-p0-fixture.ps1,
 * measured edge profiles at 2x):
 *  - PowerPoint shadow edges are Gaussian with σ ≈ blurRad / 3
 *    (blurRad 10pt → σ 3.25pt, 20pt → σ 7pt), centered on the offset edge.
 *    Figma (like CSS box-shadow) uses σ = radius / 2, so radius = blurRad × 2/3.
 *  - A glow of radius rad looks like the shape grown by rad/2 and blurred with
 *    σ ≈ rad/6  →  Figma spread = rad/2, radius = rad/3.
 * Inverse for export: blurRad = radius × 3/2; glow rad = 2 × spread.
 */
export const SHADOW_BLUR_SCALE = 2 / 3;
export const GLOW_RADIUS_SCALE = 1 / 3;
export const GLOW_SPREAD_SCALE = 1 / 2;

function anchorOf(algn: string | undefined): { ax: number; ay: number } {
  const a = algn || 'b';
  const ax = a === 'l' || a === 'tl' || a === 'bl' ? 0 : a === 'r' || a === 'tr' || a === 'br' ? 1 : 0.5;
  const ay = a === 't' || a === 'tl' || a === 'tr' ? 0 : a === 'b' || a === 'bl' || a === 'br' ? 1 : 0.5;
  return { ax, ay };
}

/**
 * Convert PPTX effects to Figma effects for a node of size w×h.
 *
 *  outerShdw → DROP_SHADOW: offset = dist·(cos dir, sin dir); radius = blurRad·2/3.
 *              sx/sy ≠ 100% become spread (average growth of the half extents)
 *              plus the center shift of scaling about the algn anchor.
 *  innerShdw → INNER_SHADOW, offset negated (opposite edge convention).
 *  glow      → DROP_SHADOW with zero offset, spread rad/2, radius rad/3.
 */
export function effectsToFigma(effects: PPTXEffect[] | undefined, w: number, h: number): Effect[] {
  if (!effects || effects.length === 0) return [];
  const out: Effect[] = [];
  for (const e of effects) {
    if (e.type === 'glow') {
      if (e.radius <= 0) continue;
      out.push({
        type: 'DROP_SHADOW',
        color: { ...hexToRgb(e.color), a: clamp01(e.opacity) },
        offset: { x: 0, y: 0 },
        radius: e.radius * GLOW_RADIUS_SCALE,
        spread: e.radius * GLOW_SPREAD_SCALE,
        visible: true,
        blendMode: 'NORMAL',
      } as DropShadowEffect);
      continue;
    }
    const rad = (e.direction * Math.PI) / 180;
    // PowerPoint draws an inner shadow on the edges its direction points to;
    // Figma (like CSS inset) draws it on the opposite edges, so flip the offset.
    const sign = e.type === 'innerShadow' ? -1 : 1;
    let ox = sign * e.distance * Math.cos(rad);
    let oy = sign * e.distance * Math.sin(rad);
    let spread = 0;
    if (e.type === 'outerShadow') {
      const sx = e.scaleX ?? 1;
      const sy = e.scaleY ?? 1;
      if (Math.abs(sx - 1) > 1e-3 || Math.abs(sy - 1) > 1e-3) {
        const { ax, ay } = anchorOf(e.align);
        // Scaling about the anchor moves the shadow's center by (anchor - center)(1 - s).
        ox += (ax - 0.5) * w * (1 - sx);
        oy += (ay - 0.5) * h * (1 - sy);
        spread = ((sx - 1) * w + (sy - 1) * h) / 4;
      }
    }
    const base = {
      color: { ...hexToRgb(e.color), a: clamp01(e.opacity) },
      offset: { x: round3(ox), y: round3(oy) },
      radius: Math.max(0, e.blurRadius * SHADOW_BLUR_SCALE),
      spread: round3(spread),
      visible: true,
      blendMode: 'NORMAL' as BlendMode,
    };
    out.push(
      e.type === 'outerShadow'
        // PowerPoint shows the shadow through semi-transparent fills.
        ? ({ type: 'DROP_SHADOW', ...base, showShadowBehindNode: true } as DropShadowEffect)
        : ({ type: 'INNER_SHADOW', ...base } as InnerShadowEffect),
    );
  }
  return out;
}

function round3(v: number): number {
  return Math.round(v * 1000) / 1000;
}

export function applyEffects(node: SceneNode, effects: PPTXEffect[] | undefined, w: number, h: number): void {
  const figmaEffects = effectsToFigma(effects, w, h);
  if (figmaEffects.length && 'effects' in node) {
    (node as BlendMixin).effects = figmaEffects;
  }
}

// ---------------------------------------------------------------------------
// Rotation
// ---------------------------------------------------------------------------

/**
 * Rotate a node that is already placed unrotated, the way PowerPoint does:
 * about the centre of its box (default: the node's own bounds). Figma's
 * rotation setter pivots on the node's origin (top-left), so the origin is
 * moved to keep the centre in place. `pptDegrees` is PowerPoint's clockwise angle.
 */
export function rotateAboutCenter(
  node: SceneNode,
  pptDegrees: number | undefined,
  center?: { x: number; y: number },
): void {
  if (!pptDegrees || !('rotation' in node)) return;
  if (slanted.has(node)) {
    // Keep the slant: compose the turn with the node's full transform.
    const c0 = center || { x: node.x + node.width / 2, y: node.y + node.height / 2 };
    const rr = (pptDegrees * Math.PI) / 180, co = Math.cos(rr), si = Math.sin(rr);
    const [[a, b, tx], [c, d, ty]] = (node as any).relativeTransform as number[][];
    const R = [[co, -si], [si, co]];
    const mul = (r: number[]) => [r[0] * a + r[1] * c, r[0] * b + r[1] * d];
    const [na, nb] = mul(R[0]), [nc, nd] = mul(R[1]);
    const ntx = co * (tx - c0.x) - si * (ty - c0.y) + c0.x;
    const nty = si * (tx - c0.x) + co * (ty - c0.y) + c0.y;
    (node as any).relativeTransform = [[na, nb, ntx], [nc, nd, nty]];
    return;
  }
  const c = center || { x: node.x + node.width / 2, y: node.y + node.height / 2 };
  const dx = node.x - c.x;
  const dy = node.y - c.y;
  const deg = -pptDegrees; // Figma: counter-clockwise
  const r = (deg * Math.PI) / 180;
  const cos = Math.cos(r), sin = Math.sin(r);
  (node as SceneNode & { rotation: number }).rotation = deg;
  // Figma's transform maps local (u, v) to (cos·u + sin·v, −sin·u + cos·v) + origin.
  node.x = c.x + cos * dx + sin * dy;
  node.y = c.y - sin * dx + cos * dy;
}

// ---------------------------------------------------------------------------
// Synthetic italic
// ---------------------------------------------------------------------------

/** Slant of a synthetic italic (Poppins Italic leans about 10°). */
export const SYNTHETIC_ITALIC_DEG = 10;
const slanted = new WeakSet<SceneNode>();

/**
 * Lean a node to the right about its own centre (top moves right, bottom
 * left), in its local coordinates, so it works on rotated nodes too. Used when
 * the deck asks for italic and the installed font has no italic style.
 */
export function slantNode(node: SceneNode, degrees = SYNTHETIC_ITALIC_DEG): void {
  if (!('relativeTransform' in node)) return;
  const k = Math.tan((degrees * Math.PI) / 180);
  const h = node.height;
  const [[a, b, tx], [c, d, ty]] = (node as any).relativeTransform as number[][];
  // M · S with S = [[1, -k, k·h/2], [0, 1, 0]]
  (node as any).relativeTransform = [[a, b - a * k, tx + (a * k * h) / 2], [c, d - c * k, ty + (c * k * h) / 2]];
  slanted.add(node);
}

export function isSlanted(node: SceneNode): boolean {
  return slanted.has(node);
}

/** Centre of a PowerPoint element's box. */
export function boxCenter(e: { x: number; y: number; width: number; height: number }): { x: number; y: number } {
  return { x: e.x + e.width / 2, y: e.y + e.height / 2 };
}

/**
 * Place a node exactly as PowerPoint draws an element: its local box (0,0)–(w,h)
 * is mirrored by flipH / flipV, turned clockwise by `pptDegrees` about the box
 * centre, and lands on the element's box. Figma accepts mirrored transforms
 * (negative determinant), which is how its own "Flip" works.
 */
export function applyPptTransform(
  node: SceneNode,
  box: { x: number; y: number; width: number; height: number },
  pptDegrees: number | undefined,
  flipH: boolean | undefined,
  flipV: boolean | undefined,
): void {
  if (!('relativeTransform' in node)) return;
  const r = ((pptDegrees || 0) * Math.PI) / 180;
  const cos = Math.cos(r), sin = Math.sin(r);
  const fx = flipH ? -1 : 1, fy = flipV ? -1 : 1;
  // Screen space is y-down, so a clockwise turn is [[cos, −sin], [sin, cos]].
  const a = cos * fx, b = -sin * fy, c = sin * fx, d = cos * fy;
  const hw = node.width / 2, hh = node.height / 2;
  const cx = box.x + box.width / 2, cy = box.y + box.height / 2;
  (node as SceneNode & { relativeTransform: Transform }).relativeTransform = [
    [a, b, cx - (a * hw + b * hh)],
    [c, d, cy - (c * hw + d * hh)],
  ];
}

// One Figma image per distinct media buffer: the parser hands every use of a
// media file the same Uint8Array, so a logo on 27 slides is hashed and sent
// to Figma once instead of 27 times.
const imageCache = new WeakMap<Uint8Array, Image>();

/** figma.createImage with a per-buffer cache. */
export function figmaImage(data: Uint8Array): Image {
  let image = imageCache.get(data);
  if (!image) {
    image = figma.createImage(data);
    imageCache.set(data, image);
  }
  return image;
}
