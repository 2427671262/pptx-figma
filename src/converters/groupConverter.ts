import { PPTXGroupElement, PPTXElement, PPTXContainerElement } from '../types/pptx';
import { convertTextElement, paragraphsToPlainText } from './textConverter';
import { convertShapeElement, styleFrameLikeRectangle } from './shapeConverter';
import { planVerticalStack, applyVerticalStack, StackEntry, lastRejectReason } from '../structure/autoLayout';
import { convertImageElement } from './imageConverter';
import { convertTableElement } from './tableConverter';
import { convertChartElement } from './chartConverter';
import { applyEffects, rotateAboutCenter, boxCenter } from './visualUtils';
import { reportIssue } from './issues';

/**
 * Convert PPTX group element to Figma group
 */
export async function convertGroupElement(
  element: PPTXGroupElement,
  parent: FrameNode | GroupNode,
  progressCallback?: (message: string) => void
): Promise<GroupNode | FrameNode | null> {
  // Children already carry absolute slide coordinates (the parser maps group
  // child-coordinate space chOff/chExt → parent space). Convert them directly
  // into the parent, then group — Figma's group fits its own bounding box, so we
  // must NOT reassign group.x/y afterwards (that was the offset bug).
  const children: SceneNode[] = [];
  for (const child of element.children) {
    const childNode = await convertElement(child, parent, progressCallback);
    if (childNode) {
      children.push(childNode);
    }
  }

  if (children.length === 0) {
    return null;
  }

  const group = figma.group(children, parent);
  group.name = element.name || 'Group';

  // Group rotation rotates all children about the group center (matches PPTX).
  // PowerPoint turns a group about the centre of its own box, which can be
  // larger than the union of its children (Figma's group bounds).
  rotateAboutCenter(group, element.rotation, boxCenter(element));

  // Group-level effects (grpSpPr/effectLst) apply to the union of the children.
  applyEffects(group, element.effects, element.width, element.height);

  return group;
}

/**
 * Convert an inferred container ("Organize layers") to a Frame that holds its
 * children. Nothing moves: the frame sits exactly on the container shape, and
 * each child is converted at its absolute slide position, then reparented with
 * its offset corrected by the frame's position.
 */
export async function convertContainerElement(
  element: PPTXContainerElement,
  parent: FrameNode | GroupNode,
  progressCallback?: (message: string) => void
): Promise<FrameNode> {
  const shape = element.frame;
  const frame = figma.createFrame();
  frame.name = element.name || 'Card';
  frame.resize(Math.max(1, shape.width), Math.max(1, shape.height));
  frame.clipsContent = false;
  frame.fills = [];
  frame.x = shape.x;
  frame.y = shape.y;
  parent.appendChild(frame);

  const adopt = (node: SceneNode) => {
    const cx = node.x;
    const cy = node.y;
    frame.appendChild(node);
    node.x = cx - frame.x;
    node.y = cy - frame.y;
  };

  // A plain filled box becomes the frame's own fill. A border (drawn above
  // children if put on a frame) or text inside the box keeps the shape as a
  // background layer instead, so the look is unchanged.
  const hasText = !!shape.text && paragraphsToPlainText(shape.text).trim().length > 0;
  const hasStroke = !!shape.stroke && shape.stroke.width > 0;
  // A frame's shadow would also be cast by its children, so a box with effects
  // stays a separate background layer, like bordered boxes.
  const hasEffects = !!shape.effects && shape.effects.length > 0;
  let background: SceneNode | null = null;
  if (!hasText && !hasStroke && !hasEffects) {
    styleFrameLikeRectangle(frame, shape);
  } else {
    background = await convertShapeElement(
      hasText ? shape : { ...shape, name: 'Background' },
      parent
    );
    adopt(background);
  }

  const entries: StackEntry[] = [];
  for (const child of element.children) {
    const node = await convertElement(child, parent, progressCallback);
    if (node) {
      adopt(node);
      entries.push({
        node,
        box: { x: child.x - shape.x, y: child.y - shape.y, w: child.width, h: child.height },
      });
    }
  }

  // Optional Auto Layout. A container whose own shape has text keeps exact
  // positions (its text overlays the stack). The plan is only applied when
  // every item stays within a few px of where PowerPoint put it.
  if (element.autoLayout && !hasText) {
    const plan = planVerticalStack(frame.width, frame.height, entries);
    if (plan) applyVerticalStack(frame, plan, background);
    else (globalThis as any).__pptxAutoLayoutDebug?.(frame.name, lastRejectReason);
  }

  return frame;
}

/**
 * Convert a single element (used for recursive group conversion)
 */
export async function convertElement(
  element: PPTXElement,
  parent: FrameNode | GroupNode,
  progressCallback?: (message: string) => void
): Promise<SceneNode | null> {
  try {
    const node = await convertByType(element, parent, progressCallback);
    // Hidden in PowerPoint (Selection Pane): keep the layer, but hidden.
    if (node && element.hidden) node.visible = false;
    return node;
  } catch (error) {
    console.error('Error converting element:', error);
    reportIssue({ name: element.name || '(unnamed)', type: element.type, error: error instanceof Error ? error.message : String(error) });
    return null;
  }
}

async function convertByType(
  element: PPTXElement,
  parent: FrameNode | GroupNode,
  progressCallback?: (message: string) => void
): Promise<SceneNode | null> {
  switch (element.type) {
    case 'text':
      return await convertTextElement(element, parent);
    case 'shape':
      return await convertShapeElement(element, parent);
    case 'image':
      return await convertImageElement(element, parent);
    case 'table':
      return await convertTableElement(element, parent);
    case 'chart':
      return await convertChartElement(element, parent);
    case 'group':
      return await convertGroupElement(element, parent, progressCallback);
    case 'container':
      return await convertContainerElement(element, parent, progressCallback);
    default:
      console.warn('Unknown element type:', (element as any).type);
      return null;
  }
}

/**
 * Convert all elements on a slide
 */
export async function convertSlideElements(
  elements: PPTXElement[],
  parent: FrameNode,
  progressCallback?: (current: number, total: number, message: string) => void
): Promise<void> {
  const total = elements.length;
  
  for (let i = 0; i < elements.length; i++) {
    const element = elements[i];
    
    if (progressCallback) {
      progressCallback(i + 1, total, `Converting element ${i + 1}/${total}`);
    }
    
    await convertElement(element, parent);
  }
}

