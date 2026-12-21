import {
  PPTXElement,
  PPTXShapeElement,
  PPTXContainerElement,
  PPTXParagraph,
} from '../types/pptx';

/**
 * "Organize layers": infer structure for slides that have none.
 *
 * Many decks (especially script-generated ones) put every element flat on the
 * slide, so a visual card (background rectangle + avatar + texts) lands in
 * Figma as unrelated "TextBox 33", "Oval 28", "Rectangle 12" layers. This pass
 * runs on parsed data, before conversion, and:
 *   1. turns a rectangle that encloses later elements into a container
 *      (converted to a Figma Frame) holding them, and
 *   2. replaces generic layer names with names taken from the text.
 *
 * It never moves anything: children keep absolute slide coordinates, and an
 * element is only lifted into a container when that cannot change what draws
 * on top of what (see `canAdopt`). Pure function, no Figma API.
 */

/** Containment tolerance in px (PPTX EMU rounding). */
const EPS = 1;
/** Rectangles covering more of the slide than this are backgrounds, not cards. */
const MAX_CONTAINER_SLIDE_FRACTION = 0.9;
const MAX_NAME_LENGTH = 40;

interface Box { x: number; y: number; w: number; h: number }

export function organizeElements(
  elements: PPTXElement[],
  slideWidth: number,
  slideHeight: number,
  opts: { autoLayout?: boolean } = {}
): PPTXElement[] {
  const organized = organizeLevel(elements, slideWidth * slideHeight).map(renameDeep);
  return opts.autoLayout ? organized.map(markAutoLayout) : organized;
}

function markAutoLayout(el: PPTXElement): PPTXElement {
  if (el.type === 'container') return { ...el, autoLayout: true, children: el.children.map(markAutoLayout) };
  if (el.type === 'group') return { ...el, children: el.children.map(markAutoLayout) };
  return el;
}

// ---------------------------------------------------------------------------
// Hierarchy
// ---------------------------------------------------------------------------

function organizeLevel(elements: PPTXElement[], slideArea: number): PPTXElement[] {
  // Recurse into real PPTX groups first; their children share the same
  // absolute coordinate space.
  const items = elements.map((el) =>
    el.type === 'group' ? { ...el, children: organizeLevel(el.children, slideArea) } : el
  );

  const n = items.length;
  const boxes = items.map(boundsOf);
  const canContain = items.map((el) => isContainerCandidate(el, slideArea));
  const parent: number[] = new Array(n).fill(-1);

  const isDescendant = (k: number, ancestor: number): boolean => {
    for (let p = parent[k]; p !== -1; p = parent[p]) if (p === ancestor) return true;
    return false;
  };

  // Elements are in z-order (back → front); a container must be behind its
  // children, so only earlier elements can adopt a later one.
  for (let j = 0; j < n; j++) {
    const candidates: number[] = [];
    for (let i = 0; i < j; i++) {
      if (canContain[i] && contains(boxes[i], boxes[j])) candidates.push(i);
    }
    candidates.sort((a, b) => area(boxes[a]) - area(boxes[b])); // smallest first
    for (const i of candidates) {
      // Z-order safety: lifting j down to sit just above i must not pass any
      // element that overlaps j and is not itself inside i.
      let safe = true;
      for (let k = i + 1; k < j; k++) {
        if (!isDescendant(k, i) && overlaps(boxes[k], boxes[j])) { safe = false; break; }
      }
      if (safe) { parent[j] = i; break; }
    }
  }

  // Build the tree, preserving z-order among siblings.
  const childrenOf: number[][] = items.map(() => []);
  const roots: number[] = [];
  for (let j = 0; j < n; j++) (parent[j] === -1 ? roots : childrenOf[parent[j]]).push(j);

  const build = (idx: number): PPTXElement => {
    const el = items[idx];
    if (childrenOf[idx].length === 0) return el;
    const shape = el as PPTXShapeElement;
    const container: PPTXContainerElement = {
      type: 'container',
      x: shape.x,
      y: shape.y,
      width: shape.width,
      height: shape.height,
      name: shape.name,
      frame: shape,
      children: childrenOf[idx].map(build),
    };
    return container;
  };
  return roots.map(build);
}

function isContainerCandidate(el: PPTXElement, slideArea: number): boolean {
  if (el.type !== 'shape') return false;
  if (el.hidden) return false; // a hidden box must not swallow visible content
  if (el.shapeType !== 'rect' && el.shapeType !== 'roundRect') return false;
  if (el.rotation || el.flipH || el.flipV) return false;
  if (el.width <= 0 || el.height <= 0) return false;
  if (el.width * el.height >= slideArea * MAX_CONTAINER_SLIDE_FRACTION) return false;
  const hasFill = !!el.fill && el.fill.type !== 'none' &&
    !!(el.fill.color || (el.fill.gradientStops && el.fill.gradientStops.length));
  const hasStroke = !!el.stroke && el.stroke.width > 0;
  return hasFill || hasStroke;
}

/** Axis-aligned bounds, accounting for rotation. */
function boundsOf(el: PPTXElement): Box {
  const w = Math.abs(el.width);
  const h = Math.abs(el.height);
  if (!el.rotation) return { x: el.x, y: el.y, w, h };
  const r = (el.rotation * Math.PI) / 180;
  const bw = Math.abs(w * Math.cos(r)) + Math.abs(h * Math.sin(r));
  const bh = Math.abs(w * Math.sin(r)) + Math.abs(h * Math.cos(r));
  const cx = el.x + w / 2;
  const cy = el.y + h / 2;
  return { x: cx - bw / 2, y: cy - bh / 2, w: bw, h: bh };
}

function contains(outer: Box, inner: Box): boolean {
  return inner.x >= outer.x - EPS &&
    inner.y >= outer.y - EPS &&
    inner.x + inner.w <= outer.x + outer.w + EPS &&
    inner.y + inner.h <= outer.y + outer.h + EPS;
}

/** True when the boxes share more than a hairline (touching edges don't count). */
function overlaps(a: Box, b: Box): boolean {
  const ix = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
  const iy = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  return ix > EPS && iy > EPS;
}

function area(b: Box): number {
  return b.w * b.h;
}

// ---------------------------------------------------------------------------
// Naming
// ---------------------------------------------------------------------------

/**
 * Auto-generated names from PowerPoint, Keynote, Google Slides and python-pptx
 * (EN/JA). Anything else is an author's name and is kept.
 */
const GENERIC_NAME = new RegExp(
  '^(' + [
    'TextBox', 'Text Box', 'Text Placeholder', 'Rectangle', 'Rounded Rectangle', 'Oval',
    'Picture', 'Google Shape', 'Shape', 'Freeform', 'Group', 'Content Placeholder',
    'テキスト ?ボックス', '正方形/長方形', '角丸四角形', '楕円', '図', 'フリーフォーム',
    'グループ化', 'テキスト プレースホルダー', 'コンテンツ プレースホルダー',
  ].join('|') + ')[\\s_:;\\d]*(;.*)?$',
  'i'
);

export function isGenericName(name: string | undefined): boolean {
  return !name || !name.trim() || GENERIC_NAME.test(name.trim());
}

function renameDeep(el: PPTXElement): PPTXElement {
  switch (el.type) {
    case 'container': {
      const children = el.children.map(renameDeep);
      const own = el.frame.text ? firstLine(el.frame.text) : '';
      const name = isGenericName(el.name) ? (own || firstTextOf(children) || 'Card') : el.name;
      return { ...el, name, children, frame: renameDeep(el.frame) as PPTXShapeElement };
    }
    case 'group': {
      const children = el.children.map(renameDeep);
      const name = isGenericName(el.name) ? (firstTextOf(children) || el.name) : el.name;
      return { ...el, name, children };
    }
    case 'text':
    case 'shape': {
      if (!isGenericName(el.name)) return el;
      const line = el.type === 'text' ? firstLine(el.paragraphs) : el.text ? firstLine(el.text) : '';
      return line ? { ...el, name: line } : el;
    }
    default:
      return el;
  }
}

/** Text of the top-most (then left-most) text-bearing descendant. */
function firstTextOf(elements: PPTXElement[]): string {
  let best: { y: number; x: number; text: string } | null = null;
  const visit = (el: PPTXElement) => {
    let text = '';
    if (el.type === 'text') text = firstLine(el.paragraphs);
    else if (el.type === 'shape' && el.text) text = firstLine(el.text);
    else if (el.type === 'group' || el.type === 'container') el.children.forEach(visit);
    if (el.type === 'container' && el.frame.text) text = firstLine(el.frame.text);
    if (text && (!best || el.y < best.y - EPS || (Math.abs(el.y - best.y) <= EPS && el.x < best.x))) {
      best = { y: el.y, x: el.x, text };
    }
  };
  elements.forEach(visit);
  return best ? (best as { text: string }).text : '';
}

function firstLine(paragraphs: PPTXParagraph[]): string {
  for (const p of paragraphs) {
    const line = p.runs.map((r) => r.text).join('').replace(/\s+/g, ' ').trim();
    if (line) {
      return line.length > MAX_NAME_LENGTH ? line.slice(0, MAX_NAME_LENGTH - 1) + '…' : line;
    }
  }
  return '';
}
