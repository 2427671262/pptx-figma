import { reportIssue, noteVideo } from './issues';
import { PPTXImageElement } from '../types/pptx';
import { extractEmfBitmap } from '../parser/emf';
import { applyCorners, applyEffects, rotateAboutCenter, boxCenter, applyPptTransform, figmaImage } from './visualUtils';

/**
 * Convert PPTX image element to Figma image node
 */
export async function convertImageElement(
  element: PPTXImageElement,
  parent: FrameNode | GroupNode
): Promise<SceneNode> {
  // SVG pictures become editable vectors.
  if (element.mimeType === 'image/svg+xml') {
    const svgNode = createSvgNode(element);
    if (svgNode) {
      parent.appendChild(svgNode);
      return svgNode;
    }
  }

  // A rectangle (or an ellipse for ellipse-cropped pictures) holds the image.
  const imageNode = element.ellipse ? figma.createEllipse() : figma.createRectangle();
  imageNode.name = element.video ? `▶ ${element.name || element.video.fileName || 'Video'}` : element.name || 'Image';
  imageNode.x = element.x;
  imageNode.y = element.y;
  imageNode.resize(element.width, element.height);

  // PowerPoint turns the picture about its centre; flipped pictures are
  // mirrored as a whole (crop included).
  if (element.flipH || element.flipV) applyPptTransform(imageNode, element, element.rotation, element.flipH, element.flipV);
  else rotateAboutCenter(imageNode, element.rotation, boxCenter(element));

  // A video kept for import becomes a real video fill (paid Figma plans);
  // otherwise, or when Figma refuses it, the poster frame below stands in.
  let videoPlaced = false;
  if (element.video?.data && typeof (figma as any).createVideoAsync === 'function') {
    try {
      const video = await figma.createVideoAsync(element.video.data);
      imageNode.fills = [{ type: 'VIDEO', videoHash: video.hash, scaleMode: 'FILL', opacity: element.opacity ?? 1 }];
      videoPlaced = true;
    } catch (error) {
      reportIssue({ name: element.name || element.video.fileName || 'Video', type: 'video', error: error instanceof Error ? error.message : String(error), fallback: 'poster frame only' });
    }
  }
  if (element.video) noteVideo(videoPlaced);

  if (!videoPlaced) try {
    // Create image from data
    const imageHash = await createImageFromData(element.imageData, element.mimeType);
    
    if (imageHash) {
      imageNode.fills = [{
        type: 'IMAGE',
        imageHash,
        // PowerPoint stretches the (cropped) picture to its frame, ignoring the
        // aspect ratio. CROP with an explicit transform reproduces exactly that;
        // FILL would keep the ratio and cut the picture instead.
        scaleMode: 'CROP',
        imageTransform: cropTransform(element.crop),
        // Picture transparency (blip/alphaModFix) maps to the image paint's opacity.
        opacity: element.opacity ?? 1,
      }];
    } else {
      // Fallback to placeholder
      imageNode.fills = [{
        type: 'SOLID',
        color: { r: 0.9, g: 0.9, b: 0.9 },
      }];
    }
  } catch (error) {
    console.error('Error creating image:', error);
    // Fallback to placeholder
    imageNode.fills = [{
      type: 'SOLID',
      color: { r: 0.9, g: 0.9, b: 0.9 },
    }];
  }

  if (!element.ellipse) applyCorners(imageNode, element.width, element.height, element.cornerAdj);
  applyEffects(imageNode, element.effects, element.width, element.height);

  parent.appendChild(imageNode);
  return imageNode;
}

/**
 * Import an SVG picture as vectors, stretched to the picture box like
 * PowerPoint does (viewBox mapped onto the box, no aspect preservation).
 * Returns null when Figma cannot read the SVG.
 */
function createSvgNode(element: PPTXImageElement): FrameNode | null {
  try {
    const svg = fitSvgToBox(utf8Decode(element.imageData), element.width, element.height);
    const node = figma.createNodeFromSvg(svg);
    node.name = element.name || 'Graphic';
    node.fills = [];
    node.clipsContent = false;
    if (node.width !== element.width || node.height !== element.height) {
      node.resize(Math.max(element.width, 0.01), Math.max(element.height, 0.01));
    }
    applyPptTransform(node, element, element.rotation, element.flipH, element.flipV);
    if (element.opacity !== undefined) node.opacity = element.opacity;
    applyEffects(node, element.effects, element.width, element.height);
    return node;
  } catch (error) {
    console.warn('SVG picture could not be imported:', error);
    return null;
  }
}

/** UTF-8 bytes → string (the plugin sandbox has no TextDecoder). */
export function utf8Decode(bytes: Uint8Array): string {
  let out = '';
  let i = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
  while (i < bytes.length) {
    const b = bytes[i++];
    let cp: number;
    if (b < 0x80) cp = b;
    else if (b >= 0xf0) { cp = ((b & 0x07) << 18) | ((bytes[i++] & 0x3f) << 12) | ((bytes[i++] & 0x3f) << 6) | (bytes[i++] & 0x3f); }
    else if (b >= 0xe0) { cp = ((b & 0x0f) << 12) | ((bytes[i++] & 0x3f) << 6) | (bytes[i++] & 0x3f); }
    else if (b >= 0xc0) { cp = ((b & 0x1f) << 6) | (bytes[i++] & 0x3f); }
    else cp = 0xfffd;
    out += String.fromCodePoint(cp);
  }
  return out;
}

/** Give the root <svg> the box size, keeping its drawing in a viewBox. */
export function fitSvgToBox(svg: string, w: number, h: number): string {
  const m = svg.match(/<svg\b[^>]*>/i);
  if (!m) return svg;
  let tag = m[0];
  const attr = (name: string) => {
    const a = tag.match(new RegExp(`\\s${name}\\s*=\\s*["']([^"']*)["']`, 'i'));
    return a ? a[1] : null;
  };
  const num = (v: string | null) => (v ? parseFloat(v) : NaN);
  if (!attr('viewBox')) {
    const ow = num(attr('width')), oh = num(attr('height'));
    if (ow > 0 && oh > 0) tag = tag.replace(/<svg\b/i, `<svg viewBox="0 0 ${ow} ${oh}"`);
  }
  const drop = (name: string) => { tag = tag.replace(new RegExp(`\\s${name}\\s*=\\s*["'][^"']*["']`, 'i'), ''); };
  drop('width'); drop('height'); drop('preserveAspectRatio');
  tag = tag.replace(/<svg\b/i, `<svg width="${w}" height="${h}" preserveAspectRatio="none"`);
  return svg.replace(m[0], tag);
}

/**
 * imageTransform for a CROP image paint: maps the node's unit square onto the
 * visible image region [l, 1-r] × [t, 1-b]. No crop → identity (full image,
 * stretched to the node).
 */
export function cropTransform(crop?: { l: number; t: number; r: number; b: number }): Transform {
  if (!crop) return [[1, 0, 0], [0, 1, 0]];
  const sw = 1 - crop.l - crop.r;
  const sh = 1 - crop.t - crop.b;
  // Degenerate crops (≥100%) would make an invalid transform; show the whole image.
  if (sw <= 0.0001 || sh <= 0.0001) return [[1, 0, 0], [0, 1, 0]];
  return [[sw, 0, crop.l], [0, sh, crop.t]];
}

/**
 * Create a Figma image from raw data
 */
async function createImageFromData(
  data: Uint8Array,
  mimeType: string
): Promise<string | null> {
  try {
    // Handle different image formats
    if (mimeType === 'image/emf') {
      // Figma can't read EMF; most EMFs in decks just wrap a bitmap, so use it.
      const bitmap = extractEmfBitmap(data);
      if (!bitmap) {
        console.warn('EMF image has no embedded bitmap (vector EMF), using placeholder');
        return null;
      }
      data = bitmap;
    } else if (mimeType === 'image/wmf') {
      console.warn('WMF images are not supported, using placeholder');
      return null;
    }

    // Create image from bytes
    const image = figmaImage(data);
    return image.hash;
  } catch (error) {
    console.error('Error creating image from data:', error);
    return null;
  }
}

/**
 * Create a placeholder image node with text
 */
export function createImagePlaceholder(
  element: PPTXImageElement,
  parent: FrameNode | GroupNode,
  message: string = 'Image'
): FrameNode {
  const frame = figma.createFrame();
  frame.name = element.name || 'Image Placeholder';
  frame.x = element.x;
  frame.y = element.y;
  frame.resize(element.width, element.height);
  frame.fills = [{
    type: 'SOLID',
    color: { r: 0.95, g: 0.95, b: 0.95 },
  }];
  frame.strokes = [{
    type: 'SOLID',
    color: { r: 0.8, g: 0.8, b: 0.8 },
  }];
  frame.strokeWeight = 1;

  // Add placeholder icon/text
  const iconFrame = figma.createFrame();
  iconFrame.name = 'Icon';
  iconFrame.resize(48, 48);
  iconFrame.x = (element.width - 48) / 2;
  iconFrame.y = (element.height - 48) / 2 - 16;
  iconFrame.fills = [];

  // Create simple image icon using rectangles
  const iconBg = figma.createRectangle();
  iconBg.resize(48, 40);
  iconBg.y = 4;
  iconBg.fills = [{
    type: 'SOLID',
    color: { r: 0.7, g: 0.7, b: 0.7 },
  }];
  iconBg.cornerRadius = 4;

  const iconCircle = figma.createEllipse();
  iconCircle.resize(12, 12);
  iconCircle.x = 8;
  iconCircle.y = 12;
  iconCircle.fills = [{
    type: 'SOLID',
    color: { r: 1, g: 0.85, b: 0.3 },
  }];

  iconFrame.appendChild(iconBg);
  iconFrame.appendChild(iconCircle);

  frame.appendChild(iconFrame);

  parent.appendChild(frame);
  return frame;
}

