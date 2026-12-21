import { reportIssue } from './issues';
import { PPTXShapeElement, PPTXShapeType, PPTXFill, PPTXStroke, PPTXParagraph, PPTXLineEnd } from '../types/pptx';
import { paragraphsToPlainText, createBoxTexts } from './textConverter';
import { fillToPaints, applyCorners, applyEffects, hexToRgb, rotateAboutCenter, boxCenter } from './visualUtils';
import { pathsToData } from '../parser/customGeometry';

// Default text color (black)
const DEFAULT_TEXT_COLOR = '#000000';
// Default font size in points
const DEFAULT_FONT_SIZE = 12;

/**
 * Convert PPTX shape element to Figma node
 */
export async function convertShapeElement(
  element: PPTXShapeElement,
  parent: FrameNode | GroupNode
): Promise<SceneNode> {
  let shapeNode: SceneNode;

  switch (element.shapeType) {
    case 'rect':
    case 'roundRect':
      shapeNode = createRectangle(element);
      break;
    case 'ellipse':
      shapeNode = createEllipse(element);
      break;
    case 'triangle':
      shapeNode = createTriangle(element);
      break;
    case 'diamond':
      shapeNode = createDiamond(element);
      break;
    case 'pentagon':
      shapeNode = createPentagon(element);
      break;
    case 'hexagon':
      shapeNode = createHexagon(element);
      break;
    case 'star':
      shapeNode = createStar(element);
      break;
    case 'arrow':
      shapeNode = createArrow(element);
      break;
    case 'line':
    case 'connector':
      shapeNode = await createLine(element);
      break;
    case 'custom':
      shapeNode = element.customPaths?.length ? createCustomShape(element, parent) : createRectangle(element);
      if (shapeNode.type === 'VECTOR') await applyPathEnds(shapeNode, element);
      break;
    default:
      shapeNode = createRectangle(element);
  }
  if (element.unknownPreset) {
    reportIssue({ name: element.name || element.unknownPreset, type: 'shape', error: `preset shape "${element.unknownPreset}" has no outline here`, fallback: 'drawn as a rectangle' });
  }

  const isLine = element.shapeType === 'line' || element.shapeType === 'connector';
  const hasText = !!element.text && element.text.length > 0 && paragraphsToPlainText(element.text).trim().length > 0;
  const hasVisibleGeometry = (!!element.fill && element.fill.type !== 'none') || !!element.stroke;

  // Effects belong to the shape's geometry. PowerPoint draws the effect of a
  // shape with neither fill nor outline on its text instead (see createShapeWithText).
  if (!hasText || hasVisibleGeometry) {
    applyEffects(shapeNode, element.effects, element.width, element.height);
  }

  // Apply position. Lines compute their own position/rotation from the diagonal.
  if (!isLine) {
    shapeNode.x = element.x;
    shapeNode.y = element.y;
    placeVectorOrigin(shapeNode);
    // PowerPoint turns the shape about its box centre.
    rotateAboutCenter(shapeNode, element.rotation, boxCenter(element));
  }

  // If shape has text, create a group with shape and text
  if (element.text && element.text.length > 0) {
    const text = paragraphsToPlainText(element.text);
    if (text.trim()) {
      const group = await createShapeWithText(shapeNode, element, text, parent);
      const above = outlineAbove.get(shapeNode);
      if (above) parent.appendChild(above);
      return group;
    }
  }

  parent.appendChild(shapeNode);
  const above = outlineAbove.get(shapeNode);
  if (above) parent.appendChild(above);
  return shapeNode;
}

/**
 * Give a Frame the same fill and corner radius a rectangle made from this
 * shape would have (used by "Organize layers" containers). Strokes are not
 * applied: Figma draws a frame's stroke above its children, so bordered
 * containers keep the border on a separate background rectangle instead.
 */
export function styleFrameLikeRectangle(frame: FrameNode, element: PPTXShapeElement): void {
  applyFill(frame, element.fill, element.width, element.height);
  frame.strokes = [];
  applyCorners(frame, element.width, element.height, element.cornerAdj,
    element.shapeType === 'roundRect' ? element.cornerRadius : undefined);
}

/** Offset Figma applied when it re-based a vector's paths (node-local axes). */
const vectorOrigin = new WeakMap<SceneNode, { dx: number; dy: number }>();

/**
 * After a vector has been placed at the PowerPoint box origin (x/y/rotation),
 * shift it by the offset Figma removed from its paths, along the node's own
 * (possibly rotated) axes. No-op for other nodes.
 */
function placeVectorOrigin(node: SceneNode): void {
  const o = vectorOrigin.get(node);
  if (!o || (o.dx === 0 && o.dy === 0)) return;
  const r = (('rotation' in node ? node.rotation : 0) * Math.PI) / 180;
  // Figma rotation is counter-clockwise on a y-down canvas.
  node.x += o.dx * Math.cos(r) + o.dy * Math.sin(r);
  node.y += -o.dx * Math.sin(r) + o.dy * Math.cos(r);
}

/**
 * Custom geometry as a Figma vector. Paths with fill="none" (open strokes
 * mixed into a filled freeform) cannot share the filled vector's paint, so they
 * go into a separate, unfilled vector placed right behind it.
 */
function createCustomShape(element: PPTXShapeElement, parent: FrameNode | GroupNode): VectorNode {
  const paths = element.customPaths!;
  const w = element.width;
  const h = element.height;
  const filled = paths.filter((p) => p.filled);
  const outlineOnly = paths.filter((p) => !p.filled);

  const makeVector = (subset: typeof paths, withFill: boolean): VectorNode => {
    const v = figma.createVector();
    v.name = element.name || 'Freeform';
    // Figma re-bases vector paths to start at (0,0) and moves the node by the
    // amount it removed (verified in Figma). Measure that shift so the outline
    // can be put back where PowerPoint draws it.
    v.x = 0;
    v.y = 0;
    v.vectorPaths = [{ windingRule: 'NONZERO', data: pathsToData(subset, w, h) }];
    vectorOrigin.set(v, { dx: v.x, dy: v.y });
    if (withFill) applyFill(v, element.fill, w, h);
    else v.fills = [];
    if (subset.some((p) => p.stroked)) applyStroke(v, element.stroke);
    else v.strokes = [];
    return v;
  };

  let lines: VectorNode | null = null;
  if (filled.length && outlineOnly.length && element.stroke) {
    lines = makeVector(outlineOnly, false);
    lines.name = `${element.name || 'Freeform'} outline`;
    lines.x = element.x;
    lines.y = element.y;
    placeVectorOrigin(lines);
    rotateAboutCenter(lines, element.rotation, boxCenter(element));
    // PowerPoint paints a shape's paths in order: lines listed before the
    // filled path sit behind it, lines listed after it (a cylinder's rim, an
    // arc's curve) sit on top.
    const onTop = paths.indexOf(outlineOnly[0]) > paths.indexOf(filled[0]);
    if (!onTop) { parent.appendChild(lines); lines = null; }
  }
  const main = makeVector(filled.length ? filled : paths, filled.length > 0);
  if (lines) outlineAbove.set(main, lines);
  return main;
}

/**
 * Arrowheads / end dots of an open path (an elbow or curved connector, an open
 * freeform). They live on the two end vertices of the vector's network.
 */
async function applyPathEnds(v: VectorNode, element: PPTXShapeElement): Promise<void> {
  const head = element.stroke?.headEnd;
  const tail = element.stroke?.tailEnd;
  if (!head && !tail) return;
  try {
    const net = v.vectorNetwork;
    if (!net?.vertices?.length) return;
    const degree = net.vertices.map(() => 0);
    for (const s of net.segments) { degree[s.start]++; degree[s.end]++; }
    // The path's vertices keep their order: the first loose end is its start.
    const ends = degree.map((d, i) => (d === 1 ? i : -1)).filter((i) => i >= 0);
    if (ends.length !== 2) return; // closed, or several strokes: no single start and end
    const vertices = net.vertices.map((p, i) =>
      i === ends[0] ? { ...p, strokeCap: capFor(head) } : i === ends[1] ? { ...p, strokeCap: capFor(tail) } : p);
    const next: VectorNetwork = { vertices, segments: net.segments, regions: net.regions };
    if (typeof (v as any).setVectorNetworkAsync === 'function') await v.setVectorNetworkAsync(next);
    else v.vectorNetwork = next;
  } catch (error) {
    reportIssue({ name: element.name || 'Connector', type: 'line', error: `end caps: ${error instanceof Error ? error.message : String(error)}`, fallback: 'drawn without arrowheads' });
  }
}

/** Outline-only part of a custom shape that goes above the filled part once that is placed. */
const outlineAbove = new WeakMap<SceneNode, VectorNode>();

/**
 * Create a rectangle shape
 */
function createRectangle(element: PPTXShapeElement): RectangleNode {
  const rect = figma.createRectangle();
  rect.name = element.name || 'Rectangle';
  rect.resize(element.width, element.height);

  // Corner radii: relative OOXML adjust values resolved against the final size.
  applyCorners(rect, element.width, element.height, element.cornerAdj,
    element.shapeType === 'roundRect' ? element.cornerRadius : undefined);

  // Apply fill
  applyFill(rect, element.fill, element.width, element.height);

  // Apply stroke
  applyStroke(rect, element.stroke);

  return rect;
}

/**
 * Create an ellipse shape
 */
function createEllipse(element: PPTXShapeElement): EllipseNode {
  const ellipse = figma.createEllipse();
  ellipse.name = element.name || 'Ellipse';
  ellipse.resize(element.width, element.height);

  applyFill(ellipse, element.fill, element.width, element.height);
  applyStroke(ellipse, element.stroke);

  return ellipse;
}

/**
 * Create a triangle shape using polygon
 */
function createTriangle(element: PPTXShapeElement): PolygonNode {
  const polygon = figma.createPolygon();
  polygon.name = element.name || 'Triangle';
  polygon.pointCount = 3;
  polygon.resize(element.width, element.height);

  applyFill(polygon, element.fill, element.width, element.height);
  applyStroke(polygon, element.stroke);

  return polygon;
}

/**
 * Create a diamond shape
 */
function createDiamond(element: PPTXShapeElement): PolygonNode {
  const polygon = figma.createPolygon();
  polygon.name = element.name || 'Diamond';
  polygon.pointCount = 4;
  polygon.resize(element.width, element.height);
  polygon.rotation = 45;

  applyFill(polygon, element.fill, element.width, element.height);
  applyStroke(polygon, element.stroke);

  return polygon;
}

/**
 * Create a pentagon shape
 */
function createPentagon(element: PPTXShapeElement): PolygonNode {
  const polygon = figma.createPolygon();
  polygon.name = element.name || 'Pentagon';
  polygon.pointCount = 5;
  polygon.resize(element.width, element.height);

  applyFill(polygon, element.fill, element.width, element.height);
  applyStroke(polygon, element.stroke);

  return polygon;
}

/**
 * Create a hexagon shape
 */
function createHexagon(element: PPTXShapeElement): PolygonNode {
  const polygon = figma.createPolygon();
  polygon.name = element.name || 'Hexagon';
  polygon.pointCount = 6;
  polygon.resize(element.width, element.height);

  applyFill(polygon, element.fill, element.width, element.height);
  applyStroke(polygon, element.stroke);

  return polygon;
}

/**
 * Create a star shape
 */
function createStar(element: PPTXShapeElement): StarNode {
  const star = figma.createStar();
  star.name = element.name || 'Star';
  star.pointCount = 5;
  star.innerRadius = 0.4;
  star.resize(element.width, element.height);

  applyFill(star, element.fill, element.width, element.height);
  applyStroke(star, element.stroke);

  return star;
}

/**
 * Create an arrow shape using vector
 */
function createArrow(element: PPTXShapeElement): FrameNode {
  // Create a frame to contain the arrow
  const frame = figma.createFrame();
  frame.name = element.name || 'Arrow';
  frame.resize(element.width, element.height);
  frame.fills = [];
  frame.clipsContent = false;

  // Create arrow body
  const body = figma.createRectangle();
  body.resize(element.width * 0.7, element.height * 0.4);
  body.x = 0;
  body.y = element.height * 0.3;

  // Create arrow head
  const head = figma.createPolygon();
  head.pointCount = 3;
  head.resize(element.width * 0.4, element.height);
  head.x = element.width * 0.6;
  head.y = 0;
  head.rotation = 90;

  applyFill(body, element.fill, element.width * 0.7, element.height * 0.4);
  applyFill(head, element.fill, element.width * 0.4, element.height);
  applyStroke(body, element.stroke);
  applyStroke(head, element.stroke);

  frame.appendChild(body);
  frame.appendChild(head);

  return frame;
}

/** Figma stroke cap for a PowerPoint line end marker. */
function capFor(end: PPTXLineEnd | undefined): StrokeCap {
  switch (end) {
    case 'triangle': case 'stealth': return 'ARROW_EQUILATERAL';
    case 'arrow': return 'ARROW_LINES';
    case 'oval': return 'CIRCLE_FILLED';
    case 'diamond': return 'DIAMOND_FILLED';
    default: return 'NONE';
  }
}

/**
 * Create a line shape.
 *
 * PowerPoint draws a line from the top-left to the bottom-right of its box,
 * mirrored by flipH / flipV and turned about the box centre. Compute both end
 * points that way, then lay a horizontal segment from the start point toward
 * the end point (Figma turns a node about its origin, so the start stays put).
 * Lines with end markers become a two-point vector so each end gets its cap.
 */
async function createLine(element: PPTXShapeElement): Promise<SceneNode> {
  const w = element.width;
  const h = element.height;
  const c = boxCenter(element);
  const sx = element.flipH ? w : 0;
  const sy = element.flipV ? h : 0;
  let p0 = { x: element.x + sx, y: element.y + sy };
  let p1 = { x: element.x + w - sx, y: element.y + h - sy };
  if (element.rotation) {
    const r = (element.rotation * Math.PI) / 180;
    const cos = Math.cos(r), sin = Math.sin(r);
    const turn = (p: { x: number; y: number }) => ({
      x: c.x + cos * (p.x - c.x) - sin * (p.y - c.y),
      y: c.y + sin * (p.x - c.x) + cos * (p.y - c.y),
    });
    p0 = turn(p0);
    p1 = turn(p1);
  }
  const dx = p1.x - p0.x;
  const dy = p1.y - p0.y;
  const length = Math.max(Math.hypot(dx, dy), 0.01);
  const theta = Math.atan2(dy, dx);

  const head = element.stroke?.headEnd;
  const tail = element.stroke?.tailEnd;
  let node: LineNode | VectorNode;
  let capped: VectorNode | null = null;
  if (head || tail) {
    // Arrowheads / end dots live on the vertices of a vector network.
    const v = figma.createVector();
    const network: VectorNetwork = {
      vertices: [
        { x: 0, y: 0, strokeCap: capFor(head) },
        { x: length, y: 0, strokeCap: capFor(tail) },
      ],
      segments: [{ start: 0, end: 1 }],
      regions: [],
    };
    try {
      if (typeof (v as any).setVectorNetworkAsync === 'function') await v.setVectorNetworkAsync(network);
      else v.vectorNetwork = network;
      v.fills = [];
      capped = v;
    } catch (error) {
      // Never lose the line itself because its end caps were refused.
      v.remove();
      reportIssue({ name: element.name || 'Line', type: 'line', error: `end caps: ${error instanceof Error ? error.message : String(error)}`, fallback: 'drawn without arrowheads' });
    }
  }
  if (capped) {
    node = capped;
  } else {
    const line = figma.createLine();
    line.resize(length, 0);
    node = line;
  }
  node.name = element.name || 'Line';
  // Figma paints a line node's stroke entirely on one side of the line (its
  // local -y side, whatever strokeAlign says; measured in Figma), while a
  // vector's stroke is centred. Move a line node half its weight the other way
  // so the stroke is centred where PowerPoint draws it.
  const half = capped ? 0 : (element.stroke ? element.stroke.width : 1) / 2;
  node.relativeTransform = [
    [Math.cos(theta), -Math.sin(theta), p0.x - Math.sin(theta) * half],
    [Math.sin(theta), Math.cos(theta), p0.y + Math.cos(theta) * half],
  ];

  // Apply stroke
  if (element.stroke) {
    node.strokes = [{
      type: 'SOLID',
      color: hexToRgb(element.stroke.color),
      opacity: element.stroke.opacity ?? 1,
    }];
    node.strokeWeight = element.stroke.width;
    const dash = strokeDash(element.stroke);
    if (dash) node.dashPattern = dash;
    // A cap on the node would replace the arrowheads set on its ends.
    if (!capped) applyCap(node, element.stroke);
  } else {
    node.strokes = [{ type: 'SOLID', color: { r: 0, g: 0, b: 0 } }];
    node.strokeWeight = 1;
  }

  return node;
}

/**
 * Create a shape with text inside - IMPROVED VERSION
 */
async function createShapeWithText(
  shapeNode: SceneNode,
  element: PPTXShapeElement,
  text: string,
  parent: FrameNode | GroupNode
): Promise<GroupNode> {
  // Same layout as a text box: the shape's bounds minus its bodyPr insets,
  // with its wrap mode and vertical anchor.
  const texts = await createBoxTexts(element.text || [], element, element.bodyProps, {
    name: 'Text',
    defaultAlign: 'CENTER',
  });
  // A shape with no fill and no outline casts its effects (e.g. shadow) from the text.
  const hasVisibleGeometry = (!!element.fill && element.fill.type !== 'none') || !!element.stroke;

  // Group shape and text under the real parent (NOT the page root).
  parent.appendChild(shapeNode);
  for (const textNode of texts) {
    // The text turns with its shape.
    rotateAboutCenter(textNode, element.rotation, boxCenter(element));
    if (!hasVisibleGeometry && element.effects?.length) {
      applyEffects(textNode, element.effects, textNode.width, textNode.height);
    }
    parent.appendChild(textNode);
  }
  const group = figma.group([shapeNode, ...texts], parent);
  group.name = element.name || 'Shape with Text';

  return group;
}

/**
 * Map alignment to Figma format
 */
function mapAlignment(alignment: 'left' | 'center' | 'right' | 'justify'): 'LEFT' | 'CENTER' | 'RIGHT' | 'JUSTIFIED' {
  switch (alignment) {
    case 'left': return 'LEFT';
    case 'center': return 'CENTER';
    case 'right': return 'RIGHT';
    case 'justify': return 'JUSTIFIED';
  }
}

/**
 * Apply fill to a shape (solid with alpha, or linear/radial gradient with
 * per-stop alpha). w/h are needed to orient non-scaled gradients.
 */
function applyFill(
  node: GeometryMixin & MinimalFillsMixin,
  fill: PPTXFill | undefined,
  w: number,
  h: number,
): void {
  node.fills = fillToPaints(fill, w, h);
}

/**
 * Apply stroke to a shape
 */
function applyStroke(
  node: GeometryMixin & MinimalStrokesMixin,
  stroke?: PPTXStroke
): void {
  if (!stroke) {
    node.strokes = [];
    return;
  }

  node.strokes = strokePaints(stroke, (node as any).width ?? 0, (node as any).height ?? 0);
  node.strokeWeight = stroke.width;
  // PowerPoint centres every outline on the shape edge.
  if ('strokeAlign' in node) (node as any).strokeAlign = 'CENTER';
  const dash = strokeDash(stroke);
  if (dash) node.dashPattern = dash;
  applyCap(node, stroke);
}

/** Round / square line caps (they also shape every dash). */
function applyCap(node: object, stroke: PPTXStroke): void {
  if (stroke.cap && 'strokeCap' in node) (node as any).strokeCap = stroke.cap === 'round' ? 'ROUND' : 'SQUARE';
}

/** Figma paints for a PPTX outline: gradient lines keep their gradient. */
function strokePaints(stroke: PPTXStroke, w: number, h: number): Paint[] {
  if (stroke.gradient && w > 0 && h > 0) {
    const paints = fillToPaints(stroke.gradient, w, h);
    if (paints.length) return paints;
  }
  return [{ type: 'SOLID', color: hexToRgb(stroke.color), opacity: stroke.opacity ?? 1 }];
}

/** Dash pattern in px: PowerPoint's ratios scale with the line width. */
function strokeDash(stroke: PPTXStroke): number[] | undefined {
  if (stroke.dash) {
    const w = Math.max(stroke.width, 0.75);
    // PowerPoint's dash lengths include the caps; Figma adds half a line width
    // of cap to each end of a dash. A round "dot" (1 on, 3 off) is a circle.
    if (stroke.cap) return stroke.dash.map((k, i) => (i % 2 === 0 ? Math.max(k - 1, 0.01) : k + 1) * w);
    return stroke.dash.map((k) => k * w);
  }
  if (stroke.dashPattern === 'dash') return [10, 5];
  if (stroke.dashPattern === 'dot') return [2, 2];
  if (stroke.dashPattern === 'dashDot') return [10, 5, 2, 5];
  return undefined;
}
