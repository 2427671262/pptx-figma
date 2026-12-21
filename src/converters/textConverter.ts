import { PPTXTextElement, PPTXParagraph, PPTXTextRun, PPTXEffect, PPTXBodyProps, PPTXFill } from '../types/pptx';
import { applyEffects, solidPaint, fillToPaints, rotateAboutCenter, boxCenter, slantNode } from './visualUtils';
import { resolveAndLoadFont, isItalicLost } from './fontResolver';

// Default text color (black)
const DEFAULT_TEXT_COLOR = '#000000';
// Default font size in points
const DEFAULT_FONT_SIZE = 12;
/** Rendered size of superscript / subscript runs relative to their font size. */
const SCRIPT_SIZE = 2 / 3;

/**
 * Convert PPTX text element to Figma text node
 */
export async function convertTextElement(
  element: PPTXTextElement,
  parent: FrameNode | GroupNode
): Promise<TextNode | FrameNode | GroupNode> {
  const body = element.bodyProps;
  // If there's a background color, create a frame with text inside
  if (element.backgroundColor) {
    const frame = figma.createFrame();
    frame.name = element.name || 'Text Box';
    frame.x = element.x;
    frame.y = element.y;
    frame.resize(Math.max(1, element.width), Math.max(1, element.height));
    frame.fills = [solidPaint(element.backgroundColor, element.backgroundOpacity)];
    frame.clipsContent = false;
    // Shape-level effects of a filled text box belong to its box.
    applyEffects(frame, element.effects, element.width, element.height);

    const inner = await createBoxTexts(element.paragraphs, { x: 0, y: 0, width: element.width, height: element.height }, body,
      { name: element.name || 'Text' });
    for (const node of inner) {
      const { x, y } = node;
      frame.appendChild(node);
      node.x = x;
      node.y = y;
    }

    rotateAboutCenter(frame, element.rotation, boxCenter(element));
    parent.appendChild(frame);
    return frame;
  }

  // A Figma text layer has one alignment: a box whose paragraphs are aligned
  // differently becomes one layer per run of equally aligned paragraphs.
  const layers = await createBoxTexts(element.paragraphs, element, body, { name: element.name || 'Text' });
  if (layers.length > 1) {
    for (const node of layers) parent.appendChild(node);
    const group = figma.group(layers, parent);
    group.name = element.name || 'Text';
    rotateAboutCenter(group, element.rotation, boxCenter(element));
    if (element.effects?.length) applyEffects(group, element.effects, element.width, element.height);
    return group;
  }
  const textNode = layers[0];
  // Simple text node. An unfilled text box draws its shape effects on the text.
  // PowerPoint turns the text box (and its text) about the box centre.
  rotateAboutCenter(textNode, element.rotation, boxCenter(element));
  if (element.effects?.length) {
    applyEffects(textNode, element.effects, textNode.width, textNode.height);
  }

  parent.appendChild(textNode);
  return textNode;
}

/**
 * createBoxText for a box whose paragraphs may be aligned differently: Figma
 * gives a text layer one alignment, so each run of equally aligned paragraphs
 * becomes its own layer, stacked as PowerPoint lays them out. Usually returns
 * a single layer.
 */
export async function createBoxTexts(
  paragraphs: PPTXParagraph[],
  box: { x: number; y: number; width: number; height: number },
  body: PPTXBodyProps | undefined,
  opts: StyledTextOptions = {},
): Promise<TextNode[]> {
  const b = body || DEFAULT_BODY;
  const blocks = b.wrap ? alignmentBlocks(paragraphs) : [];
  if (blocks.length < 2) return [await createBoxText(paragraphs, box, body, opts)];
  const nodes: TextNode[] = [];
  let y = box.y + b.insets.t;
  for (const block of blocks) {
    const node = await createBoxText(block, { x: box.x, y, width: box.width, height: 1 },
      { ...b, anchor: 'top', insets: { l: b.insets.l, r: b.insets.r, t: 0, b: 0 } }, opts);
    y += node.height;
    nodes.push(node);
  }
  const free = box.height - b.insets.t - b.insets.b - (y - box.y - b.insets.t);
  const shift = b.anchor === 'middle' ? free / 2 : b.anchor === 'bottom' ? free : 0;
  for (const node of nodes) node.y += shift;
  return nodes;
}

/** Consecutive paragraphs that share an alignment (empty paragraphs join their neighbours). */
function alignmentBlocks(paragraphs: PPTXParagraph[]): PPTXParagraph[][] {
  const blocks: PPTXParagraph[][] = [];
  let current: string | null = null;
  for (const p of paragraphs) {
    const hasText = p.runs.some((r) => r.text.trim().length > 0);
    const align = p.alignment || '(default)';
    if (!blocks.length || (hasText && current !== null && align !== current)) blocks.push([p]);
    else blocks[blocks.length - 1].push(p);
    if (hasText) current = align;
  }
  return blocks;
}

const DEFAULT_BODY: PPTXBodyProps = { wrap: true, insets: { l: 7.2, t: 3.6, r: 7.2, b: 3.6 }, anchor: 'top' };

/**
 * Lay text out the way PowerPoint does inside a box: the text area is the box
 * minus its insets; wrap="none" keeps each paragraph on one line (the text can
 * overflow the box, centred on it for centred text); the anchor places the text
 * block vertically. Position is set in the coordinate space of `box`.
 */
export async function createBoxText(
  paragraphs: PPTXParagraph[],
  box: { x: number; y: number; width: number; height: number },
  body: PPTXBodyProps | undefined,
  opts: StyledTextOptions = {},
): Promise<TextNode> {
  const b = body || DEFAULT_BODY;
  const { l, t, r, b: bt } = b.insets;
  const innerW = Math.max(1, box.width - l - r);
  const innerH = box.height - t - bt;
  const textNode = await createStyledTextNode(paragraphs, innerW, Math.max(1, innerH), {
    ...opts,
    wrap: b.wrap,
    fontScale: b.fontScale,
    lineSpacingReduction: b.lineSpacingReduction,
  });

  let x = box.x + l;
  if (b.wrap && textNode.width > innerW + 0.01) {
    // Widened to avoid a one-word wrap: keep the text's alignment in the box.
    const extra = textNode.width - innerW;
    const align = textNode.textAlignHorizontal;
    if (align === 'CENTER') x -= extra / 2;
    else if (align === 'RIGHT') x -= extra;
  } else if (!b.wrap) {
    const tw = textNode.width;
    const align = textNode.textAlignHorizontal;
    if (align === 'CENTER') x = box.x + l + (innerW - tw) / 2;
    else if (align === 'RIGHT') x = box.x + box.width - r - tw;
  }
  const th = textNode.height;
  let y = box.y + t;
  if (b.anchor === 'middle') y += (innerH - th) / 2;
  else if (b.anchor === 'bottom') y += innerH - th;
  textNode.x = x;
  textNode.y = y;
  if (needsSlant.has(textNode)) slantNode(textNode);
  return textNode;
}

/** Text nodes whose italic must be synthesized (no italic style installed). */
const needsSlant = new WeakSet<TextNode>();

/**
 * Create a text node from PPTX text element
 */
async function createTextNode(element: PPTXTextElement): Promise<TextNode> {
  return createStyledTextNode(element.paragraphs, element.width, element.height, {
    name: element.name || 'Text',
  });
}

export interface StyledTextOptions {
  name?: string;
  /** Fallback color for runs that have none. */
  defaultColor?: string;
  /** Fallback alignment when no paragraph specifies one. */
  defaultAlign?: 'LEFT' | 'CENTER' | 'RIGHT' | 'JUSTIFIED';
  verticalAlign?: 'TOP' | 'CENTER' | 'BOTTOM';
  /** When true, height grows to content (default). When false, fixed height. */
  autoHeight?: boolean;
  /** false: no wrapping, the node grows to its widest line (bodyPr wrap="none"). */
  wrap?: boolean;
  /** normAutofit fontScale: PowerPoint shrank every font by this factor. */
  fontScale?: number;
  /** normAutofit lnSpcReduction, taken off percentage line spacing. */
  lineSpacingReduction?: number;
}

/**
 * Create a fully styled Figma text node from PPTX paragraphs. Shared by text
 * boxes, shapes-with-text, and table cells so they all preserve real fonts,
 * per-run colors, sizes, and decorations (instead of falling back to Inter).
 */
export async function createStyledTextNode(
  paragraphs: PPTXParagraph[],
  width: number,
  height: number,
  opts: StyledTextOptions = {}
): Promise<TextNode> {
  const textNode = figma.createText();
  textNode.name = opts.name || 'Text';

  const { fullText, styleRanges } = buildTextContent(paragraphs);

  if (!fullText.trim()) {
    await figma.loadFontAsync({ family: 'Inter', style: 'Regular' });
    textNode.characters = ' ';
    textNode.resize(Math.max(1, width), Math.max(1, height));
    return textNode;
  }

  // Resolve every run's font to one Figma actually has (handles typefaces that
  // carry the weight in their name, e.g. "Poppins SemiBold"), and load it.
  await figma.loadFontAsync({ family: 'Inter', style: 'Regular' });
  const rangeFonts = await Promise.all(styleRanges.map((r) =>
    resolveAndLoadFont(r.fontFamily, r.fontWeight === 'bold', r.fontStyle === 'italic')));

  textNode.characters = fullText;

  // Every visible run asks for italic but the installed font has no italic
  // style: lean the whole text box instead (createBoxText applies it once placed).
  const visible = styleRanges.filter((r) => r.end > r.start && fullText.slice(r.start, r.end).trim());
  if (visible.length && visible.every((r) => r.fontStyle === 'italic' && isItalicLost(rangeFonts[styleRanges.indexOf(r)], true))) {
    needsSlant.add(textNode);
  }

  const defaultColor = opts.defaultColor || DEFAULT_TEXT_COLOR;
  const fontScale = opts.fontScale && opts.fontScale > 0 ? opts.fontScale : 1;

  for (const range of styleRanges) {
    const { start, end, fontSize, color, textDecoration } = range;
    if (start >= end) continue;

    const font = rangeFonts[styleRanges.indexOf(range)];
    try {
      textNode.setRangeFontName(start, end, font);
    } catch {
      textNode.setRangeFontName(start, end, { family: 'Inter', style: 'Regular' });
    }

    // Super/subscript: Figma cannot shift a range's baseline, so keep PowerPoint's
    // reduced size (2/3) at least, which is what makes "1st" read as an ordinal.
    const scriptScale = range.baseline ? SCRIPT_SIZE : 1;
    textNode.setRangeFontSize(start, end, (fontSize || DEFAULT_FONT_SIZE) * fontScale * scriptScale);
    if (range.letterSpacing) textNode.setRangeLetterSpacing(start, end, { unit: 'PIXELS', value: range.letterSpacing * fontScale });
    if (range.cap === 'all') textNode.setRangeTextCase(start, end, 'UPPER');
    else if (range.cap === 'small') textNode.setRangeTextCase(start, end, 'SMALL_CAPS');
    if (!range.gradient) textNode.setRangeFills(start, end, [solidPaint(color || defaultColor, range.opacity)]);

    if (textDecoration === 'underline') {
      textNode.setRangeTextDecoration(start, end, 'UNDERLINE');
    } else if (textDecoration === 'strikethrough') {
      textNode.setRangeTextDecoration(start, end, 'STRIKETHROUGH');
    }
  }

  applyParagraphSpacing(textNode, paragraphs, styleRanges, fontScale, opts.lineSpacingReduction || 0);

  if (opts.wrap === false) {
    textNode.textAutoResize = 'WIDTH_AND_HEIGHT';
  } else {
    // Text that is only a hair wider than its box (font metrics differ a
    // little between PowerPoint and Figma) would wrap one word onto a new line
    // and run into whatever sits below. PowerPoint kept it on one line, so
    // widen the node to the text instead.
    textNode.textAutoResize = 'WIDTH_AND_HEIGHT';
    const natural = textNode.width;
    const w = natural > width && natural <= width * WRAP_TOLERANCE ? Math.ceil(natural + 0.5) : width;
    textNode.resize(Math.max(1, w), Math.max(1, height));
    textNode.textAutoResize = opts.autoHeight === false ? 'NONE' : 'HEIGHT';
  }

  // Gradient text: Figma places a text gradient over the whole node's box, so
  // apply it once the node has its final size.
  for (const range of styleRanges) {
    if (range.gradient && range.start < range.end) {
      textNode.setRangeFills(range.start, range.end, fillToPaints(range.gradient, textNode.width, textNode.height));
    }
  }

  // Horizontal alignment: prefer the first paragraph that declares one.
  const aligned = paragraphs.find((p) => p.alignment);
  if (aligned?.alignment) {
    textNode.textAlignHorizontal = mapAlignment(aligned.alignment);
  } else if (opts.defaultAlign) {
    textNode.textAlignHorizontal = opts.defaultAlign;
  }
  if (opts.verticalAlign) {
    textNode.textAlignVertical = opts.verticalAlign;
  }

  // Run-level text effects (rPr/effectLst). Figma effects are per node, so the
  // first run that declares any applies to the whole text (exact when, as is
  // typical, all runs share the same text shadow).
  const runEffects = firstRunEffects(paragraphs);
  if (runEffects) applyEffects(textNode, runEffects, textNode.width, textNode.height);

  return textNode;
}

function firstRunEffects(paragraphs: PPTXParagraph[]): PPTXEffect[] | undefined {
  for (const p of paragraphs) {
    for (const r of p.runs) {
      if (r.effects && r.effects.length && r.text.trim()) return r.effects;
    }
  }
  return undefined;
}

interface StyleRange {
  start: number;
  end: number;
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  fontStyle?: 'normal' | 'italic';
  color?: string;
  opacity?: number;
  textDecoration?: 'none' | 'underline' | 'strikethrough';
  gradient?: PPTXFill;
  letterSpacing?: number;
  baseline?: number;
  cap?: 'all' | 'small';
  /** Index of the paragraph this range belongs to. */
  paragraph?: number;
}

/**
 * Build full text content and style ranges from paragraphs
 */
function buildTextContent(paragraphs: PPTXParagraph[]): {
  fullText: string;
  styleRanges: StyleRange[];
} {
  let fullText = '';
  const styleRanges: StyleRange[] = [];
  let currentPosition = 0;

  for (let pIndex = 0; pIndex < paragraphs.length; pIndex++) {
    const paragraph = paragraphs[pIndex];

    // Add bullet if needed
    if (paragraph.bulletType === 'bullet') {
      const indent = '  '.repeat(paragraph.indentLevel || 0);
      const bulletText = `${indent}• `;
      fullText += bulletText;
      
      // Add style range for bullet (use first run's style if available)
      const bulletStyle = paragraph.runs[0] || {};
      styleRanges.push({
        start: currentPosition,
        end: currentPosition + bulletText.length,
        fontFamily: bulletStyle.fontFamily,
        fontSize: bulletStyle.fontSize,
        fontWeight: bulletStyle.fontWeight,
        fontStyle: bulletStyle.fontStyle,
        color: bulletStyle.color,
        opacity: (bulletStyle as PPTXTextRun).opacity,
        paragraph: pIndex,
      });
      
      currentPosition += bulletText.length;
    } else if (paragraph.bulletType === 'number') {
      const indent = '  '.repeat(paragraph.indentLevel || 0);
      const bulletText = `${indent}${pIndex + 1}. `;
      fullText += bulletText;
      
      // Add style range for number (use first run's style if available)
      const bulletStyle = paragraph.runs[0] || {};
      styleRanges.push({
        start: currentPosition,
        end: currentPosition + bulletText.length,
        fontFamily: bulletStyle.fontFamily,
        fontSize: bulletStyle.fontSize,
        fontWeight: bulletStyle.fontWeight,
        fontStyle: bulletStyle.fontStyle,
        color: bulletStyle.color,
        opacity: (bulletStyle as PPTXTextRun).opacity,
        paragraph: pIndex,
      });
      
      currentPosition += bulletText.length;
    }

    // Process runs
    for (const run of paragraph.runs) {
      const start = currentPosition;
      const text = run.text;
      fullText += text;
      currentPosition += text.length;

      styleRanges.push({
        start,
        end: currentPosition,
        fontFamily: run.fontFamily,
        fontSize: run.fontSize,
        fontWeight: run.fontWeight,
        fontStyle: run.fontStyle,
        color: run.color,
        opacity: run.opacity,
        textDecoration: run.textDecoration,
        gradient: run.gradient,
        letterSpacing: run.letterSpacing,
        baseline: run.baseline,
        cap: run.cap,
        paragraph: pIndex,
      });
    }

    // Add newline between paragraphs (except for last)
    if (pIndex < paragraphs.length - 1) {
      fullText += '\n';
      currentPosition += 1;
    }
  }

  return { fullText, styleRanges };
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
 * Convert hex color to RGB
 */
function hexToRgb(hex: string): RGB {
  const cleanHex = hex.replace('#', '');
  const r = parseInt(cleanHex.substring(0, 2), 16) / 255;
  const g = parseInt(cleanHex.substring(2, 4), 16) / 255;
  const b = parseInt(cleanHex.substring(4, 6), 16) / 255;
  return { r, g, b };
}

/**
 * Convert paragraphs to plain text (for shapes with text)
 */
export function paragraphsToPlainText(paragraphs: PPTXParagraph[]): string {
  return paragraphs
    .map((p) => p.runs.map((r) => r.text).join(''))
    .join('\n');
}

/**
 * Get first text style from paragraphs (for shapes with text)
 */
export function getFirstTextStyle(paragraphs: PPTXParagraph[]): {
  fontSize?: number;
  color?: string;
  fontWeight?: 'normal' | 'bold';
  alignment?: 'left' | 'center' | 'right' | 'justify';
} {
  if (paragraphs.length === 0) return {};
  
  const firstParagraph = paragraphs[0];
  const firstRun = firstParagraph.runs[0];
  
  return {
    fontSize: firstRun?.fontSize,
    color: firstRun?.color || DEFAULT_TEXT_COLOR,
    fontWeight: firstRun?.fontWeight,
    alignment: firstParagraph.alignment,
  };
}

/**
 * PowerPoint's single line spacing for a family, as a multiple of the font size.
 * It often differs from Figma's AUTO (Poppins: 1.2× vs 1.5×), so every
 * paragraph gets an explicit line height: lnSpc percentages scale this value.
 */
/** Allowed overshoot (×) before a box's text is left to wrap. */
const WRAP_TOLERANCE = 1.08;

export function autoLineRatio(family: string | undefined): number {
  const f = (family || '').toLowerCase();
  // Measured on PowerPoint's own export: a 58 pt Poppins title has a 71 pt
  // line pitch (1.22×), not Figma's AUTO for Poppins (1.5×).
  if (f.startsWith('poppins')) return 1.2;
  if (f.startsWith('montserrat')) return 1.22;
  if (f.includes('yahei') || f.includes('pingfang') || f.includes('hei')) return 1.32;
  return 1.2;
}

/** Per-paragraph line spacing (lnSpc) and space before/after (spcBef/spcAft). */
function applyParagraphSpacing(
  node: TextNode,
  paragraphs: PPTXParagraph[],
  ranges: StyleRange[],
  fontScale: number,
  reduction: number,
): void {
  let paragraphGap: number | undefined;
  for (let p = 0; p < paragraphs.length; p++) {
    const para = paragraphs[p];
    const own = ranges.filter((r) => r.paragraph === p && r.end > r.start);
    if (!own.length) continue;
    const start = own[0].start;
    // Include the paragraph's trailing newline so empty-ish lines follow too.
    const end = Math.min(node.characters.length, own[own.length - 1].end + (p < paragraphs.length - 1 ? 1 : 0));
    let lh: LineHeight | null = null;
    if (para.lineSpacingPts !== undefined && para.lineSpacingPts > 0) {
      lh = { unit: 'PIXELS', value: para.lineSpacingPts * fontScale };
    } else if (para.lineSpacing !== undefined) {
      const pct = Math.max(0.1, para.lineSpacing - reduction);
      const fam = own.find((r) => r.fontFamily)?.fontFamily;
      lh = { unit: 'PERCENT', value: pct * autoLineRatio(fam) * 100 };
    } else {
      // No lnSpc: single spacing (less any autofit reduction).
      const fam = own.find((r) => r.fontFamily)?.fontFamily;
      lh = { unit: 'PERCENT', value: Math.max(0.1, 1 - reduction) * autoLineRatio(fam) * 100 };
    }
    if (lh) {
      try { node.setRangeLineHeight(start, end, lh); } catch { /* font not loaded: keep AUTO */ }
    }
    const gap = (para.spaceAfter || 0) + (paragraphs[p + 1]?.spaceBefore || 0);
    if (p < paragraphs.length - 1 && gap > 0) paragraphGap = Math.max(paragraphGap || 0, gap);
  }
  // Figma's paragraph spacing is per node: use the largest gap between paragraphs.
  if (paragraphGap) node.paragraphSpacing = paragraphGap;
}
