import { PPTXSlide } from '../types/pptx';
import { figmaImage } from './visualUtils';
import { convertSlideElements } from './groupConverter';
import { organizeElements } from '../structure/organize';

export interface ImportOptions {
  separateFrames: boolean;
  preserveNames: boolean;
  /** Infer cards/containers as Frames and name layers from their text. */
  organizeLayers?: boolean;
  /** With organizeLayers: make cards vertical Auto Layout frames when safe. */
  autoLayout?: boolean;
}

/**
 * Create a Figma frame for a slide (background + all elements).
 * Extracted from code.ts so the verification harness can exercise the real
 * slide-assembly logic in Node.
 */
export async function createSlideFrame(
  slide: PPTXSlide,
  width: number,
  height: number,
  options: ImportOptions,
  slideIndex: number
): Promise<FrameNode> {
  const frame = figma.createFrame();
  frame.name = options.preserveNames ? `Slide ${slide.index}` : `Slide ${slideIndex + 1}`;
  frame.resize(width, height);

  // Set background (resolved via inheritance: slide → layout → master)
  if (slide.background) {
    if (slide.background.type === 'image' && slide.background.imageData) {
      try {
        const image = figmaImage(slide.background.imageData);
        frame.fills = [{
          type: 'IMAGE',
          imageHash: image.hash,
          scaleMode: 'FILL',
        }];
      } catch {
        frame.fills = [{ type: 'SOLID', color: { r: 1, g: 1, b: 1 } }];
      }
    } else if (slide.background.type === 'solid' && slide.background.color) {
      frame.fills = [{
        type: 'SOLID',
        color: hexToRgb(slide.background.color),
      }];
    } else if (slide.background.type === 'gradient' && slide.background.gradientStops) {
      const stops: ColorStop[] = slide.background.gradientStops.map((stop) => ({
        color: { ...hexToRgb(stop.color), a: 1 },
        position: stop.position,
      }));
      frame.fills = [{
        type: 'GRADIENT_LINEAR',
        gradientTransform: [[1, 0, 0], [0, 1, 0]],
        gradientStops: stops,
      }];
    }
  } else {
    frame.fills = [{
      type: 'SOLID',
      color: { r: 1, g: 1, b: 1 },
    }];
  }

  // Convert all elements
  const elements = options.organizeLayers
    ? organizeElements(slide.elements, width, height, { autoLayout: !!options.autoLayout })
    : slide.elements;
  await convertSlideElements(elements, frame, () => {
    // Optional: more granular progress updates
  });

  return frame;
}

/**
 * Create a Figma Slides `SlideNode` for a slide (Figma Slides editor only).
 *
 * Figma Slides decks have a fixed slide size, which usually differs from the
 * PPTX aspect ratio. We build the slide content as a normal Frame (reusing
 * `createSlideFrame`) and then letterbox it into the slide: scale to fit while
 * preserving aspect ratio, then center. The slide background stays white so
 * any letterbox margins read as intentional padding.
 */
export async function createSlideNode(
  slide: PPTXSlide,
  width: number,
  height: number,
  options: ImportOptions,
  slideIndex: number
): Promise<SlideNode> {
  const slideNode = figma.createSlide();
  slideNode.name = options.preserveNames ? `Slide ${slide.index}` : `Slide ${slideIndex + 1}`;
  slideNode.fills = [{ type: 'SOLID', color: { r: 1, g: 1, b: 1 } }];

  // Build the content (background + elements) as a frame, reusing the exact
  // same assembly logic as the Design-editor path.
  const content = await createSlideFrame(slide, width, height, options, slideIndex);
  content.name = 'Content';
  slideNode.appendChild(content);

  // Letterbox: scale to fit the fixed slide size, preserving aspect ratio.
  const scale = Math.min(slideNode.width / width, slideNode.height / height);
  if (scale > 0 && scale !== 1) {
    content.rescale(scale);
  }
  content.x = (slideNode.width - content.width) / 2;
  content.y = (slideNode.height - content.height) / 2;

  return slideNode;
}

/**
 * Convert hex color to RGB
 */
export function hexToRgb(hex: string): RGB {
  const cleanHex = hex.replace('#', '');
  const r = parseInt(cleanHex.substring(0, 2), 16) / 255;
  const g = parseInt(cleanHex.substring(2, 4), 16) / 255;
  const b = parseInt(cleanHex.substring(4, 6), 16) / 255;
  return { r, g, b };
}
