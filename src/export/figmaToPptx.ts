/**
 * Figma → PPTX exporter. Each selected top-level frame becomes one slide;
 * everything stays editable where PowerPoint has an equivalent:
 *
 *   FRAME / GROUP / COMPONENT / INSTANCE → group (frame fill/stroke/shadow → a rect behind)
 *   RECTANGLE → rect / roundRect, or a picture when it holds an image
 *   ELLIPSE → ellipse;  LINE → connector line (with arrowheads)
 *   VECTOR / STAR / POLYGON / BOOLEAN_OPERATION / odd corners → freeform (custGeom)
 *   TEXT → text box with per-run font, size, colour, weight, spacing
 *
 * What PowerPoint cannot express is degraded and reported:
 *   masks, and clipping frames whose content overflows → one picture
 *   (SVG with a PNG fallback, so PowerPoint can still "Convert to Shape");
 *   layer/background blur → dropped.
 */
import {
  Matrix, Box, EMU_PER_PX, esc, srgb, multiply, invert, decompose, xfrmXml, pathXml,
  linearGradXml, radialGradXml, slideXml, buildPptx, SlidePart, REL, MAX_SLIDE_EMU, Stop,
} from './ooxml';
import { autoLineRatio } from '../converters/textConverter';

export interface ExportReport {
  slides: number;
  shapes: number;
  pictures: number;
  rasterized: Array<{ name: string; reason: string }>;
  dropped: Array<{ name: string; reason: string }>;
  warnings: string[];
}

interface Ctx {
  k: number;
  media: Map<string, Uint8Array>;
  mediaByHash: Map<string, string>;
  rels: SlidePart['rels'];
  relByMedia: Map<string, string>;
  nextId: number;
  report: ExportReport;
  onProgress?: (text: string, fraction?: number) => void;
}

const isContainer = (n: SceneNode): n is FrameNode | GroupNode | ComponentNode | InstanceNode =>
  n.type === 'FRAME' || n.type === 'GROUP' || n.type === 'COMPONENT' || n.type === 'INSTANCE' || n.type === 'COMPONENT_SET';

const abs = (n: SceneNode): Matrix => (n as any).absoluteTransform as Matrix;

export async function exportFramesToPptx(
  frames: FrameNode[],
  opts: { onProgress?: (text: string, fraction?: number) => void; title?: string } = {},
): Promise<{ data: Uint8Array; report: ExportReport }> {
  const report: ExportReport = { slides: frames.length, shapes: 0, pictures: 0, rasterized: [], dropped: [], warnings: [] };
  const W = frames[0].width, H = frames[0].height;
  // PowerPoint caps a slide at 56 inches; scale everything down to fit if needed.
  const k = Math.min(1, MAX_SLIDE_EMU / (W * EMU_PER_PX), MAX_SLIDE_EMU / (H * EMU_PER_PX));
  if (k < 1) report.warnings.push(`Frames are larger than PowerPoint allows; everything is scaled by ${(k * 100).toFixed(1)}%.`);
  if (frames.some((f) => Math.abs(f.width - W) > 0.5 || Math.abs(f.height - H) > 0.5)) {
    report.warnings.push('Frames have different sizes; the slide size follows the first frame.');
  }

  const media = new Map<string, Uint8Array>();
  const mediaByHash = new Map<string, string>();
  const slides: SlidePart[] = [];
  for (let i = 0; i < frames.length; i++) {
    const frame = frames[i];
    opts.onProgress?.(`Exporting slide ${i + 1}/${frames.length}: ${frame.name}`, i / frames.length);
    const ctx: Ctx = { k, media, mediaByHash, rels: [], relByMedia: new Map(), nextId: 2, report, onProgress: opts.onProgress };
    const origin = abs(frame);
    let tree = '';
    let bg: string | undefined;
    // The frame's own look: a single solid fill becomes the slide background,
    // anything richer a full-slide shape at the back.
    const fills = visiblePaints(frame.fills);
    if (fills.length === 1 && fills[0].type === 'SOLID') {
      bg = solidFillXml(fills[0] as SolidPaint, 1);
    } else if (fills.length || visiblePaints(frame.strokes).length || visibleEffects(frame).length) {
      tree += await frameBackground(frame, origin, ctx);
    }
    for (const child of frame.children) tree += await nodeXml(child, origin, ctx, 1);
    slides.push({ xml: slideXml(tree, bg), rels: ctx.rels });
  }
  opts.onProgress?.('Packaging .pptx...', 1);
  const data = await buildPptx({ widthPx: W, heightPx: H, k, slides, media, title: opts.title });
  return { data, report };
}

// ---------------------------------------------------------------------------
// Nodes
// ---------------------------------------------------------------------------

async function nodeXml(node: SceneNode, container: Matrix, ctx: Ctx, alpha: number): Promise<string> {
  if (node.visible) return visibleNodeXml(node, container, ctx, alpha);
  // A hidden layer stays in the deck, hidden in PowerPoint's Selection Pane
  // (round-trips <p:cNvPr hidden="1">). Never rendered to a picture.
  const xml = await visibleNodeXml(node, container, ctx, alpha, true);
  return xml.replace(/<p:cNvPr id="\d+" name="[^"]*"/, (m) => `${m} hidden="1"`);
}

async function visibleNodeXml(node: SceneNode, container: Matrix, ctx: Ctx, alpha: number, hidden = false): Promise<string> {
  const rasterize = (n: SceneNode, c: Matrix, x: Ctx, reason: string) => (hidden ? Promise.resolve('') : rasterizeNode(n, c, x, reason));
  const opacity = alpha * ('opacity' in node ? (node as any).opacity ?? 1 : 1);
  if (opacity <= 0.001) return '';
  const local = multiply(invert(container), abs(node));

  try {
    if (isContainer(node)) {
      const kids = (node as ChildrenMixin).children as readonly SceneNode[];
      if (kids.some((c) => (c as any).isMask && c.visible)) return rasterize(node, container, ctx, 'mask');
      if ((node as FrameNode).clipsContent && overflows(node)) return rasterize(node, container, ctx, 'clipped content');
      return groupXml(node, local, ctx, opacity);
    }
    // PowerPoint cannot take a video from Figma (plugins cannot read video bytes): keep the still frame.
    if ('fills' in node && Array.isArray(node.fills) && node.fills.some((f) => f.type === 'VIDEO' && f.visible !== false)) {
      return rasterize(node, container, ctx, 'video (exported as a still picture)');
    }
    switch (node.type) {
      case 'TEXT': return textXml(node, local, ctx, opacity);
      case 'LINE': return lineXml(node, local, ctx, opacity);
      case 'RECTANGLE': return shapeXml(node, local, ctx, opacity);
      case 'VECTOR': {
        const ends = straightSegment(node);
        if (ends) return straightLineXml(node, local, ends[0], ends[1], ctx, opacity);
        return shapeXml(node as any, local, ctx, opacity);
      }
      case 'ELLIPSE': case 'STAR': case 'POLYGON': case 'BOOLEAN_OPERATION':
        return shapeXml(node as any, local, ctx, opacity);
      case 'SECTION': case 'SLICE': return '';
      default:
        return rasterize(node, container, ctx, `unsupported ${node.type}`);
    }
  } catch (error) {
    ctx.report.warnings.push(`${node.name}: ${String(error)}`);
    return rasterize(node, container, ctx, 'export error').catch(() => '');
  }
}

async function groupXml(node: SceneNode, local: Matrix, ctx: Ctx, opacity: number): Promise<string> {
  const w = Math.max(node.width, 0.01), h = Math.max(node.height, 0.01);
  const box = decompose(local, w, h);
  const own = abs(node);
  let inner = '';
  if (node.type !== 'GROUP') {
    const f = node as FrameNode;
    if (visiblePaints(f.fills).length || visiblePaints(f.strokes).length || visibleEffects(f).length) {
      inner += await frameBackground(f, own, ctx, opacity);
    }
  }
  for (const child of (node as ChildrenMixin).children as readonly SceneNode[]) inner += await nodeXml(child, own, ctx, opacity);
  if (!inner) return '';
  const id = ctx.nextId++;
  return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${esc(node.name)}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr>${xfrmXml(box, ctx.k, 'a:xfrm', { w, h })}</p:grpSpPr>${inner}</p:grpSp>`;
}

/** A frame's fill / stroke / shadow / corners as a shape behind its children (in the frame's own space). */
async function frameBackground(f: FrameNode, frameAbs: Matrix, ctx: Ctx, opacity = 1): Promise<string> {
  const local = multiply(invert(frameAbs), abs(f)); // identity: drawn in the frame's own space
  return shapeXml(f as any, local, ctx, opacity, `${f.name} (background)`);
}

function overflows(node: SceneNode): boolean {
  const b = (node as any).absoluteBoundingBox as Rect | null;
  if (!b) return false;
  const tol = 0.5;
  for (const c of (node as ChildrenMixin).children as readonly SceneNode[]) {
    if (!c.visible) continue;
    const r = (c as any).absoluteBoundingBox as Rect | null;
    if (!r) continue;
    if (r.x < b.x - tol || r.y < b.y - tol || r.x + r.width > b.x + b.width + tol || r.y + r.height > b.y + b.height + tol) return true;
  }
  return false;
}

// ---------------------------------------------------------------------------
// Shapes
// ---------------------------------------------------------------------------

type ShapeLike = RectangleNode | EllipseNode | VectorNode | StarNode | PolygonNode | BooleanOperationNode | FrameNode;

async function shapeXml(node: ShapeLike, local: Matrix, ctx: Ctx, opacity: number, name = node.name): Promise<string> {
  const w = node.width, h = node.height;
  const box = decompose(local, w, h);
  const fills = visiblePaints((node as any).fills);
  const top = fills[fills.length - 1];
  if (fills.length > 1) ctx.report.warnings.push(`${name}: ${fills.length} stacked fills, kept the top one`);

  // An image in a plain rectangle is a picture (keeps crop, stays a "Picture" in PowerPoint).
  if (top && top.type === 'IMAGE' && (node.type === 'RECTANGLE' || node.type === 'FRAME')) {
    return pictureXml(node, box, top as ImagePaint, ctx, opacity, name);
  }

  const geom = geometryXml(node, w, h, ctx);
  const fill = top ? await paintXml(top, w, h, ctx, opacity) : '<a:noFill/>';
  const ln = strokeXml(node, w, h, ctx, opacity);
  const fx = effectsXml(node, w, h, ctx);
  const id = ctx.nextId++;
  ctx.report.shapes++;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrmXml(box, ctx.k)}${geom}${fill}${ln}${fx}</p:spPr></p:sp>`;
}

function geometryXml(node: ShapeLike, w: number, h: number, ctx: Ctx): string {
  const ss = Math.min(w, h);
  if (node.type === 'RECTANGLE' || node.type === 'FRAME') {
    const n = node as RectangleNode;
    const r = n.cornerRadius;
    if (typeof r === 'number') {
      if (r <= 0.01 || ss <= 0) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
      const adj = Math.min(50000, Math.round((r / ss) * 100000));
      return `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
    }
    const tl = n.topLeftRadius, tr = n.topRightRadius, br = n.bottomRightRadius, bl = n.bottomLeftRadius;
    if (tl === tr && bl === br && ss > 0) {
      const a1 = Math.min(50000, Math.round((tl / ss) * 100000)), a2 = Math.min(50000, Math.round((br / ss) * 100000));
      return `<a:prstGeom prst="round2SameRect"><a:avLst><a:gd name="adj1" fmla="val ${a1}"/><a:gd name="adj2" fmla="val ${a2}"/></a:avLst></a:prstGeom>`;
    }
  }
  if (node.type === 'ELLIPSE') {
    const arc = (node as EllipseNode).arcData;
    const full = !arc || (Math.abs(arc.endingAngle - arc.startingAngle - 2 * Math.PI) < 1e-3 && !arc.innerRadius);
    if (full) return '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
  }
  const hasFill = visiblePaints((node as any).fills).length > 0;
  const hasStroke = visiblePaints((node as any).strokes).length > 0;
  // Vectors keep their own (possibly open) paths; everything else uses the filled outline.
  const datas = node.type === 'VECTOR'
    ? (node as VectorNode).vectorPaths.map((p) => p.data)
    : ((node as any).fillGeometry as VectorPaths || []).map((p) => p.data);
  if (!datas.length) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  return pathXml(datas, w, h, ctx.k, { fill: hasFill || node.type !== 'VECTOR', stroke: hasStroke });
}

async function pictureXml(node: ShapeLike, box: Box, paint: ImagePaint, ctx: Ctx, opacity: number, name: string): Promise<string> {
  const rId = await imageRel(paint.imageHash!, ctx);
  if (!rId) return '';
  const src = await srcRect(paint, node.width, node.height);
  const a = opacity * (paint.opacity ?? 1);
  const alphaMod = a < 0.999 ? `<a:alphaModFix amt="${Math.round(a * 100000)}"/>` : '';
  const geom = geometryXml(node, node.width, node.height, ctx);
  const ln = strokeXml(node, node.width, node.height, ctx, opacity);
  const fx = effectsXml(node, node.width, node.height, ctx);
  const id = ctx.nextId++;
  ctx.report.pictures++;
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${rId}">${alphaMod}</a:blip>${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${xfrmXml(box, ctx.k)}${geom}${ln}${fx}</p:spPr></p:pic>`;
}

/** Which part of the image shows, as PowerPoint's srcRect (negative = padding). */
async function srcRect(paint: ImagePaint, w: number, h: number): Promise<string> {
  const f = (v: number) => Math.round(v * 100000);
  const rect = (l: number, t: number, r: number, b: number) =>
    Math.abs(l) + Math.abs(t) + Math.abs(r) + Math.abs(b) < 1e-4 ? '' : `<a:srcRect l="${f(l)}" t="${f(t)}" r="${f(r)}" b="${f(b)}"/>`;
  if (paint.scaleMode === 'CROP' && paint.imageTransform) {
    const [[sw, , l], [, sh, t]] = paint.imageTransform;
    return rect(l, t, 1 - l - sw, 1 - t - sh);
  }
  if (paint.scaleMode === 'FILL' || paint.scaleMode === 'FIT') {
    const img = figma.getImageByHash(paint.imageHash!);
    const size = img ? await img.getSizeAsync().catch(() => null) : null;
    if (!size || !w || !h) return '';
    const ia = size.width / size.height, ba = w / h;
    if (paint.scaleMode === 'FILL') {
      return ia > ba ? rect((1 - ba / ia) / 2, 0, (1 - ba / ia) / 2, 0) : rect(0, (1 - ia / ba) / 2, 0, (1 - ia / ba) / 2);
    }
    return ia > ba ? rect(0, -(ia / ba - 1) / 2, 0, -(ia / ba - 1) / 2) : rect(-(ba / ia - 1) / 2, 0, -(ba / ia - 1) / 2, 0);
  }
  return '';
}

async function imageRel(hash: string, ctx: Ctx): Promise<string | null> {
  let name = ctx.mediaByHash.get(hash);
  if (!name) {
    const img = figma.getImageByHash(hash);
    const bytes = img ? await img.getBytesAsync() : null;
    if (!bytes) return null;
    name = `image${ctx.media.size + 1}.${sniffExt(bytes)}`;
    ctx.media.set(name, bytes);
    ctx.mediaByHash.set(hash, name);
  }
  return mediaRel(name, ctx);
}

function mediaRel(name: string, ctx: Ctx): string {
  let rId = ctx.relByMedia.get(name);
  if (!rId) {
    rId = `rId${ctx.rels.length + 2}`;
    ctx.rels.push({ id: rId, type: REL.image, target: `../media/${name}` });
    ctx.relByMedia.set(name, rId);
  }
  return rId;
}

function sniffExt(b: Uint8Array): string {
  if (b[0] === 0x89 && b[1] === 0x50) return 'png';
  if (b[0] === 0xff && b[1] === 0xd8) return 'jpeg';
  if (b[0] === 0x47 && b[1] === 0x49) return 'gif';
  if (b[0] === 0x52 && b[1] === 0x49 && b[8] === 0x57) return 'webp';
  return 'png';
}

// ---------------------------------------------------------------------------
// Lines
// ---------------------------------------------------------------------------

function lineXml(node: LineNode, local: Matrix, ctx: Ctx, opacity: number): string {
  // A line node's stroke lies on its local -y side: the visible line runs half
  // a stroke weight above the node's own geometry.
  const weight = visiblePaints(node.strokes).length && typeof node.strokeWeight === 'number' ? node.strokeWeight : 0;
  return straightLineXml(node, local, { x: 0, y: -weight / 2 }, { x: node.width, y: -weight / 2 }, ctx, opacity);
}

/**
 * A straight line the way PowerPoint writes one: an unrotated box whose
 * diagonal is the line, flipped so that it starts at `from`. Its ends can be
 * dragged in PowerPoint and connectors can attach to it.
 */
function straightLineXml(node: SceneNode, local: Matrix, from: { x: number; y: number }, to: { x: number; y: number }, ctx: Ctx, opacity: number): string {
  const at = (p: { x: number; y: number }) => ({
    x: local[0][0] * p.x + local[0][1] * p.y + local[0][2],
    y: local[1][0] * p.x + local[1][1] * p.y + local[1][2],
  });
  const a = at(from), b = at(to);
  const box = { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), w: Math.abs(b.x - a.x), h: Math.abs(b.y - a.y), rot: 0, flipH: b.x < a.x - 1e-6, flipV: b.y < a.y - 1e-6 };
  const length = Math.hypot(b.x - a.x, b.y - a.y);
  const ln = strokeXml(node, length, 1, ctx, opacity);
  const id = ctx.nextId++;
  ctx.report.shapes++;
  return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${esc(node.name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>` +
    `<p:spPr>${xfrmXml(box, ctx.k)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${ln}${effectsXml(node as any, length, 1, ctx)}</p:spPr></p:cxnSp>`;
}

/** The two ends of a vector that is one straight segment (a line with arrowheads), else null. */
function straightSegment(node: SceneNode): [{ x: number; y: number }, { x: number; y: number }] | null {
  if (node.type !== 'VECTOR') return null;
  try {
    const net = (node as VectorNode).vectorNetwork;
    if (net.vertices.length !== 2 || net.segments.length !== 1 || net.regions?.length) return null;
    const seg = net.segments[0];
    const bent = (t?: { x: number; y: number }) => !!t && (Math.abs(t.x) > 1e-6 || Math.abs(t.y) > 1e-6);
    if (bent(seg.tangentStart) || bent(seg.tangentEnd)) return null;
    if (visiblePaints((node as any).fills).length) return null;
    // In vertex order: lineEnds() reads the head from vertex 0 and the tail from the last one.
    return [net.vertices[0], net.vertices[1]];
  } catch { return null; }
}

const CAP_END: Record<string, string> = {
  ARROW_EQUILATERAL: 'triangle', TRIANGLE_FILLED: 'triangle', ARROW_LINES: 'arrow',
  CIRCLE_FILLED: 'oval', DIAMOND_FILLED: 'diamond',
};

function lineEnds(node: SceneNode): { head?: string; tail?: string; cap?: string } {
  let first: string | undefined, last: string | undefined;
  if (node.type === 'VECTOR') {
    try {
      const v = (node as VectorNode).vectorNetwork.vertices;
      if (v.length >= 2) { first = v[0].strokeCap as string; last = v[v.length - 1].strokeCap as string; }
    } catch { /* mixed / unavailable */ }
  }
  const nodeCap = (node as any).strokeCap;
  if (typeof nodeCap === 'string') { first = first || nodeCap; last = last || nodeCap; }
  const cap = nodeCap === 'ROUND' ? 'rnd' : nodeCap === 'SQUARE' ? 'sq' : undefined;
  return { head: first && CAP_END[first], tail: last && CAP_END[last], cap };
}

// ---------------------------------------------------------------------------
// Paints, strokes, effects
// ---------------------------------------------------------------------------

function visiblePaints(p: readonly Paint[] | PluginAPI['mixed'] | undefined): Paint[] {
  if (!p || typeof p === 'symbol') return [];
  return (p as readonly Paint[]).filter((x) => x.visible !== false && (x.opacity ?? 1) > 0.001);
}

function visibleEffects(n: SceneNode): Effect[] {
  return ('effects' in n ? (n as BlendMixin).effects : []).filter((e) => e.visible !== false);
}

function solidFillXml(p: SolidPaint, alpha: number): string {
  return `<a:solidFill>${srgb(p.color, (p.opacity ?? 1) * alpha)}</a:solidFill>`;
}

async function paintXml(p: Paint, w: number, h: number, ctx: Ctx, alpha: number): Promise<string> {
  const a = alpha * (p.opacity ?? 1);
  if (p.type === 'SOLID') return solidFillXml(p, alpha);
  if (p.type === 'GRADIENT_LINEAR' || p.type === 'GRADIENT_RADIAL' || p.type === 'GRADIENT_ANGULAR' || p.type === 'GRADIENT_DIAMOND') {
    const stops: Stop[] = p.gradientStops.map((s) => ({ position: s.position, color: s.color }));
    if (p.type !== 'GRADIENT_LINEAR' && p.type !== 'GRADIENT_RADIAL') ctx.report.warnings.push(`${p.type} gradient approximated as radial`);
    return p.type === 'GRADIENT_LINEAR'
      ? linearGradXml(p.gradientTransform as Matrix, stops, w, h, a)
      : radialGradXml(p.gradientTransform as Matrix, stops, w, h, a);
  }
  if (p.type === 'IMAGE' && p.imageHash) {
    const rId = await imageRel(p.imageHash, ctx);
    if (!rId) return '<a:noFill/>';
    const amt = a < 0.999 ? `<a:alphaModFix amt="${Math.round(a * 100000)}"/>` : '';
    return `<a:blipFill rotWithShape="1"><a:blip r:embed="${rId}">${amt}</a:blip>${await srcRect(p, w, h)}<a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
  }
  return '<a:noFill/>';
}

function strokeXml(node: SceneNode, w: number, h: number, ctx: Ctx, alpha: number): string {
  const strokes = visiblePaints((node as any).strokes);
  if (!strokes.length) return '<a:ln><a:noFill/></a:ln>';
  const p = strokes[strokes.length - 1];
  const sw = (node as any).strokeWeight;
  const weight = typeof sw === 'number' ? sw : Math.max((node as any).strokeTopWeight || 0, (node as any).strokeRightWeight || 0, (node as any).strokeBottomWeight || 0, (node as any).strokeLeftWeight || 0, 1);
  const wEmu = Math.round(weight * EMU_PER_PX * ctx.k);
  let fill: string;
  if (p.type === 'SOLID') fill = solidFillXml(p, alpha);
  else if (p.type === 'GRADIENT_LINEAR') fill = linearGradXml(p.gradientTransform as Matrix, p.gradientStops.map((s) => ({ position: s.position, color: s.color })), Math.max(w, 1), Math.max(h, 1), alpha * (p.opacity ?? 1));
  else if (p.type === 'GRADIENT_RADIAL') fill = radialGradXml(p.gradientTransform as Matrix, p.gradientStops.map((s) => ({ position: s.position, color: s.color })), Math.max(w, 1), Math.max(h, 1), alpha * (p.opacity ?? 1));
  else fill = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
  const dashes: number[] = (node as any).dashPattern || [];
  const ends = lineEnds(node);
  // Figma adds a round / square cap to both ends of every dash; PowerPoint's
  // dash lengths include the caps.
  const capped = ends.cap ? 1 : 0;
  const dash = dashes.length >= 2 && weight > 0
    ? `<a:custDash>${pairs(dashes).map(([d, s]) => `<a:ds d="${Math.round((d / weight + capped) * 100000)}" sp="${Math.round(Math.max(s / weight - capped, 0) * 100000)}"/>`).join('')}</a:custDash>`
    : '';
  const capAttr = ends.cap ? ` cap="${ends.cap}"` : '';
  const head = ends.head ? `<a:headEnd type="${ends.head}"/>` : '';
  const tail = ends.tail ? `<a:tailEnd type="${ends.tail}"/>` : '';
  if (node.type !== 'LINE' && node.type !== 'VECTOR' && (node as any).strokeAlign && (node as any).strokeAlign !== 'CENTER') {
    ctx.report.warnings.push(`${node.name}: ${(node as any).strokeAlign} stroke drawn centred (PowerPoint has no inside/outside strokes)`);
  }
  return `<a:ln w="${wEmu}"${capAttr}>${fill}${dash}${head}${tail}</a:ln>`;
}

function pairs(a: number[]): Array<[number, number]> {
  const src = a.length % 2 ? a.concat(a) : a;
  const out: Array<[number, number]> = [];
  for (let i = 0; i < src.length; i += 2) out.push([src[i], src[i + 1]]);
  return out;
}

/** Inverse of effectsToFigma (src/converters/visualUtils.ts). */
function effectsXml(node: SceneNode, w: number, h: number, ctx: Ctx): string {
  const effects = visibleEffects(node);
  if (!effects.length) return '';
  let glow = '', inner = '', outer = '';
  const emu = (v: number) => Math.max(0, Math.round(v * EMU_PER_PX * ctx.k));
  for (const e of effects) {
    if (e.type === 'DROP_SHADOW' || e.type === 'INNER_SHADOW') {
      const s = e as DropShadowEffect;
      const color = srgb(s.color, s.color.a);
      const spread = s.spread || 0;
      if (e.type === 'DROP_SHADOW' && Math.hypot(s.offset.x, s.offset.y) < 0.01 && spread > 0) {
        glow = `<a:glow rad="${emu(spread * 2)}">${color}</a:glow>`;
        continue;
      }
      const sign = e.type === 'INNER_SHADOW' ? -1 : 1;
      const ox = sign * s.offset.x, oy = sign * s.offset.y;
      const dist = emu(Math.hypot(ox, oy));
      const dir = Math.round(((((Math.atan2(oy, ox) * 180) / Math.PI) + 360) % 360) * 60000) % 21600000;
      const blur = emu(s.radius * 1.5);
      if (e.type === 'INNER_SHADOW') {
        inner = `<a:innerShdw blurRad="${blur}" dist="${dist}" dir="${dir}">${color}</a:innerShdw>`;
      } else {
        const sc = spread && w + h > 0 ? Math.round((1 + (4 * spread) / (w + h)) * 100000) : 100000;
        const scale = sc !== 100000 ? ` sx="${sc}" sy="${sc}"` : '';
        outer = `<a:outerShdw blurRad="${blur}" dist="${dist}" dir="${dir}"${scale} algn="ctr" rotWithShape="0">${color}</a:outerShdw>`;
      }
    } else {
      ctx.report.dropped.push({ name: node.name, reason: `${e.type.toLowerCase().replace('_', ' ')} has no PowerPoint equivalent` });
    }
  }
  // Schema order inside effectLst: glow, innerShdw, outerShdw.
  return glow || inner || outer ? `<a:effectLst>${glow}${inner}${outer}</a:effectLst>` : '';
}

// ---------------------------------------------------------------------------
// Text
// ---------------------------------------------------------------------------

const PLAIN_STYLES = new Set(['regular', 'normal', 'book', 'roman', 'bold', 'italic', 'bold italic', 'oblique', 'bold oblique']);

/** Figma family + style → PowerPoint typeface + b/i ("Poppins SemiBold" stays a typeface, like in the source decks). */
export function pptFont(fontName: FontName): { typeface: string; bold: boolean; italic: boolean } {
  const style = fontName.style.trim();
  const s = style.toLowerCase();
  const italic = /italic|oblique/.test(s);
  if (PLAIN_STYLES.has(s)) return { typeface: fontName.family, bold: s.startsWith('bold'), italic };
  const weight = style.replace(/\s*(italic|oblique)\s*/i, '').trim();
  return { typeface: weight ? `${fontName.family} ${weight}` : fontName.family, bold: false, italic };
}

function textXml(node: TextNode, local: Matrix, ctx: Ctx, opacity: number): string {
  const box = decompose(local, node.width, node.height);
  // A slanted text box is a synthetic italic (the italic face was missing on import): write real italic.
  const [[a, b], [c, d]] = [[local[0][0], local[0][1]], [local[1][0], local[1][1]]];
  const slanted = Math.abs(a * b + c * d) > 1e-3;
  const segs = node.getStyledTextSegments(['fontName', 'fontSize', 'fills', 'textDecoration', 'letterSpacing', 'lineHeight', 'textCase']);
  const algn = ({ LEFT: 'l', CENTER: 'ctr', RIGHT: 'r', JUSTIFIED: 'just' } as Record<string, string>)[node.textAlignHorizontal] || 'l';
  const anchor = ({ TOP: 't', CENTER: 'ctr', BOTTOM: 'b' } as Record<string, string>)[node.textAlignVertical] || 't';
  const wrap = node.textAutoResize === 'WIDTH_AND_HEIGHT' ? 'none' : 'square';
  const spcAft = node.paragraphSpacing ? `<a:spcAft><a:spcPts val="${Math.round(node.paragraphSpacing * ctx.k * 100)}"/></a:spcAft>` : '';
  const fx = textEffects(node, ctx);

  type Run = { xml: string; size: number; family: string; lh: LineHeight };
  const paragraphs: Run[][] = [[]];
  for (const seg of segs) {
    const parts = seg.characters.split('\n');
    parts.forEach((part, i) => {
      if (i > 0) paragraphs.push([]);
      if (!part) return;
      const lines = part.split('\u2028');
      lines.forEach((line, j) => {
        const cur = paragraphs[paragraphs.length - 1];
        if (j > 0) cur.push({ xml: '<a:br/>', size: seg.fontSize, family: seg.fontName.family, lh: seg.lineHeight });
        if (line) cur.push({ xml: runXml(line, seg, ctx, opacity, fx, slanted), size: seg.fontSize, family: seg.fontName.family, lh: seg.lineHeight });
      });
    });
  }
  const pXml = paragraphs.map((runs) => {
    const first = runs[0] || { size: segs[0]?.fontSize ?? 12, family: segs[0]?.fontName.family ?? '', lh: segs[0]?.lineHeight ?? { unit: 'AUTO' } };
    let lnSpc = '';
    const lh = first.lh as LineHeight;
    if (lh.unit === 'PIXELS') lnSpc = `<a:lnSpc><a:spcPts val="${Math.round(lh.value * ctx.k * 100)}"/></a:lnSpc>`;
    // Figma % is of the font size; PowerPoint % is of single spacing (≈1.2× size, font dependent).
    else if (lh.unit === 'PERCENT') lnSpc = `<a:lnSpc><a:spcPct val="${Math.round((lh.value / autoLineRatio(first.family)) * 1000)}"/></a:lnSpc>`;
    const end = `<a:endParaRPr lang="en-US" sz="${sz(first.size, ctx)}" dirty="0"/>`;
    return `<a:p><a:pPr algn="${algn}">${lnSpc}${spcAft}<a:buNone/></a:pPr>${runs.map((r) => r.xml).join('')}${end}</a:p>`;
  }).join('');

  const id = ctx.nextId++;
  ctx.report.shapes++;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(node.name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrmXml(box, ctx.k)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="${wrap}" lIns="0" tIns="0" rIns="0" bIns="0" anchor="${anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>${pXml}</p:txBody></p:sp>`;
}

const sz = (size: number, ctx: Ctx) => Math.max(100, Math.min(400000, Math.round(size * ctx.k * 100)));

function runXml(text: string, seg: any, ctx: Ctx, opacity: number, fx: string, forceItalic = false): string {
  const f = pptFont(seg.fontName as FontName);
  if (forceItalic) f.italic = true;
  const fills = visiblePaints(seg.fills);
  const top = fills[fills.length - 1];
  let fill = '';
  if (top?.type === 'SOLID') fill = solidFillXml(top, opacity);
  else if (top?.type === 'GRADIENT_LINEAR') fill = linearGradXml(top.gradientTransform as Matrix, top.gradientStops.map((s) => ({ position: s.position, color: s.color })), 100, 100, opacity * (top.opacity ?? 1));
  const deco = seg.textDecoration === 'UNDERLINE' ? ' u="sng"' : seg.textDecoration === 'STRIKETHROUGH' ? ' strike="sngStrike"' : '';
  const ls = seg.letterSpacing as LetterSpacing;
  const spcPx = ls.unit === 'PIXELS' ? ls.value : (ls.value / 100) * seg.fontSize;
  const spc = Math.abs(spcPx) > 0.01 ? ` spc="${Math.round(spcPx * ctx.k * 100)}"` : '';
  const cap = seg.textCase === 'UPPER' ? ' cap="all"' : seg.textCase === 'SMALL_CAPS' || seg.textCase === 'SMALL_CAPS_FORCED' ? ' cap="small"' : '';
  const tf = esc(f.typeface);
  return `<a:r><a:rPr lang="en-US" sz="${sz(seg.fontSize, ctx)}"${f.bold ? ' b="1"' : ' b="0"'}${f.italic ? ' i="1"' : ''}${deco}${spc}${cap} dirty="0">` +
    `${fill}${fx}<a:latin typeface="${tf}"/><a:ea typeface="${tf}"/><a:cs typeface="${tf}"/></a:rPr><a:t>${esc(text)}</a:t></a:r>`;
}

function textEffects(node: TextNode, ctx: Ctx): string {
  const shadow = visibleEffects(node).find((e) => e.type === 'DROP_SHADOW') as DropShadowEffect | undefined;
  if (!shadow) return '';
  const emu = (v: number) => Math.max(0, Math.round(v * EMU_PER_PX * ctx.k));
  const dist = emu(Math.hypot(shadow.offset.x, shadow.offset.y));
  const dir = Math.round(((((Math.atan2(shadow.offset.y, shadow.offset.x) * 180) / Math.PI) + 360) % 360) * 60000) % 21600000;
  return `<a:effectLst><a:outerShdw blurRad="${emu(shadow.radius * 1.5)}" dist="${dist}" dir="${dir}" algn="ctr" rotWithShape="0">${srgb(shadow.color, shadow.color.a)}</a:outerShdw></a:effectLst>`;
}

// ---------------------------------------------------------------------------
// Degradation: one picture (SVG + PNG fallback)
// ---------------------------------------------------------------------------

async function rasterizeNode(node: SceneNode, container: Matrix, ctx: Ctx, reason: string): Promise<string> {
  const bounds = (node as any).absoluteRenderBounds as Rect | null;
  if (!bounds || bounds.width <= 0 || bounds.height <= 0) return '';
  ctx.report.rasterized.push({ name: node.name, reason });
  const scale = Math.max(0.1, Math.min(2, 4096 / Math.max(bounds.width, bounds.height)));
  const [png, svg] = await Promise.all([
    node.exportAsync({ format: 'PNG', constraint: { type: 'SCALE', value: scale } }),
    node.exportAsync({ format: 'SVG' }).catch(() => null),
  ]);
  const base = `render${ctx.media.size + 1}`;
  ctx.media.set(`${base}.png`, png);
  const pngRel = mediaRel(`${base}.png`, ctx);
  let svgExt = '';
  if (svg && svg.length < 8 * 1024 * 1024) {
    ctx.media.set(`${base}.svg`, svg);
    const svgRel = mediaRel(`${base}.svg`, ctx);
    svgExt = `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${svgRel}"/></a:ext></a:extLst>`;
  }
  // Render bounds are axis-aligned on the canvas: undo the container's own turn.
  const inv = invert(container);
  const cx = bounds.x + bounds.width / 2, cy = bounds.y + bounds.height / 2;
  const lx = inv[0][0] * cx + inv[0][1] * cy + inv[0][2], ly = inv[1][0] * cx + inv[1][1] * cy + inv[1][2];
  const cBox = decompose(inv, 1, 1);
  const box: Box = { x: lx - bounds.width / 2, y: ly - bounds.height / 2, w: bounds.width, h: bounds.height, rot: cBox.rot, flipH: cBox.flipH, flipV: false };
  const id = ctx.nextId++;
  ctx.report.pictures++;
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(node.name)}" descr="${esc(`Rendered from Figma (${reason})`)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${pngRel}">${svgExt}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${xfrmXml(box, ctx.k)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}
