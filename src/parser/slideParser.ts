import { parseTableFlags, styleCell, fillOf, strokeOf, CellLook } from './tableStyle';
import {
  PPTXSlide,
  PPTXElement,
  PPTXTextElement,
  PPTXShapeElement,
  PPTXImageElement,
  PPTXTableElement,
  PPTXGroupElement,
  PPTXParagraph,
  PPTXTextRun,
  PPTXTableRow,
  PPTXTableCell,
  PPTXShapeType,
  PPTXFill,
  PPTXBodyProps,
  PPTXStroke,
  PPTXLineEnd,
  PPTXBackground,
  PlaceholderDef,
  TextStyleDef,
  emuToPixels,
  ConversionContext,
} from '../types/pptx';
import { parseCornerAdj, parseShapeEffects, parseRunEffects, ROUNDED_RECT_PRESETS } from './visuals';
import {
  parseXML,
  ParsedElement,
  getElementsByLocalName,
  getElementByLocalName,
  getChildByLocalName,
  getChildrenByLocalName,
  getChildren,
  getAttribute,
  getAttributeAsNumber,
  getTextContent,
  parseColor,
  parseColorAlpha,
  parseGradientFill,
  parseLineProperties,
  parseFillProperties,
  resolveThemeFont,
} from './xmlUtils';
import { parseBackground, readShowMasterSp, parseListStyleLevels, mergeTextStyles, parseLineSpacing, parseParagraphSpace } from './layoutParser';
import { parseChart } from './chartParser';
import { parseCustomGeometry, CustomPath } from './customGeometry';
import { presetPaths } from './presetGeometry';

/**
 * Parse a slide XML content.
 * Merges layout decoration elements and resolves background via inheritance chain.
 */
export function parseSlide(
  slideXml: string,
  slideIndex: number,
  context: ConversionContext
): PPTXSlide {
  const doc = parseXML(slideXml);
  const elements: PPTXElement[] = [];

  // 1. Decorations behind the slide content: master graphics, then layout
  //    graphics. "Hide background graphics" on the slide hides both; a layout
  //    with showMasterSp="0" hides only the master's.
  if (readShowMasterSp(doc)) {
    if (context.layout?.showMasterSp !== false && context.master?.elements) {
      elements.push(...context.master.elements);
    }
    if (context.layout?.elements) {
      elements.push(...context.layout.elements);
    }
  }

  // 2. Parse slide-specific elements (on top of layout elements)
  const spTree = getElementByLocalName(doc, 'spTree');
  if (spTree) {
    parseShapeTree(spTree, elements, context);
  }

  // 3. Resolve background via inheritance: slide → layout → master
  const slideBackground = parseBackground(
    doc, context.relationships, context.mediaFiles, context.theme
  );
  const background = slideBackground
    || context.layout?.background
    || context.master?.background;

  return {
    index: slideIndex,
    width: context.slideWidth,
    height: context.slideHeight,
    elements,
    background,
  };
}

/**
 * Parse shape tree and extract all elements
 */
function parseShapeTree(
  spTree: ParsedElement,
  elements: PPTXElement[],
  context: ConversionContext
): void {
  const children = getChildren(spTree);
  for (const { name, element } of children) {
    const parsed = parseElement(name, element, context);
    if (parsed) {
      elements.push(parsed);
    }
  }
}

/**
 * Parse the non-placeholder elements of a layout or master shape tree.
 * Placeholders there only define position/style for slides and are never drawn.
 */
export function parseDecorationTree(spTree: ParsedElement, context: ConversionContext): PPTXElement[] {
  const out: PPTXElement[] = [];
  for (const { name, element } of getChildren(spTree)) {
    if (isPlaceholderElement(element)) continue;
    const parsed = parseElement(name, element, context);
    if (parsed) out.push(parsed);
  }
  return out;
}

function isPlaceholderElement(element: ParsedElement): boolean {
  for (const nvName of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr', 'nvCxnSpPr']) {
    const nv = getChildByLocalName(element, nvName);
    if (!nv) continue;
    const nvPr = getChildByLocalName(nv, 'nvPr');
    return !!(nvPr && getChildByLocalName(nvPr, 'ph'));
  }
  return false;
}

/**
 * Visible image region of a <p:blipFill>: <a:srcRect> crops (positive) or pads
 * (negative) each edge, in 1/1000 %. PowerPoint stretches that region to the
 * frame without keeping the aspect ratio. A flipped frame mirrors the region.
 */
function parseBlipCrop(
  blipFill: ParsedElement,
): { l: number; t: number; r: number; b: number } | undefined {
  // In image space: the converter mirrors the whole (cropped) picture for flips.
  const srcRect = getChildByLocalName(blipFill, 'srcRect');
  const f = (k: string) => (srcRect ? getAttributeAsNumber(srcRect, k, 0) / 100000 : 0);
  const l = f('l'), t = f('t'), r = f('r'), b = f('b');
  if (l === 0 && t === 0 && r === 0 && b === 0) return undefined;
  return { l, t, r, b };
}

/**
 * Parse a single element
 */
function parseElement(
  elementName: string,
  element: ParsedElement,
  context: ConversionContext
): PPTXElement | null {
  // Get local name (remove namespace prefix)
  const localName = elementName.includes(':') ? elementName.split(':')[1] : elementName;

  const parsed = parseElementByType(localName, element, context);
  // <p:cNvPr hidden="1">: hidden in PowerPoint's Selection Pane. Keep it (it
  // stays editable) but hide the layer, or it covers what PowerPoint shows.
  if (parsed && isHiddenElement(element)) parsed.hidden = true;
  return parsed;
}

function isHiddenElement(element: ParsedElement): boolean {
  for (const nvName of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr', 'nvCxnSpPr']) {
    const nv = getChildByLocalName(element, nvName);
    const cNvPr = nv ? getChildByLocalName(nv, 'cNvPr') : null;
    if (cNvPr) {
      const h = getAttribute(cNvPr, 'hidden');
      return h === '1' || h === 'true';
    }
  }
  return false;
}

function parseElementByType(
  localName: string,
  element: ParsedElement,
  context: ConversionContext
): PPTXElement | null {
  switch (localName) {
    case 'sp': // Shape
      return parseShape(element, context);
    case 'pic': // Picture
      return parsePicture(element, context);
    case 'graphicFrame': // Table, Chart, etc.
      return parseGraphicFrame(element, context);
    case 'grpSp': // Group
      return parseGroup(element, context);
    case 'cxnSp': // Connector
      return parseConnector(element, context);
    default:
      return null;
  }
}

/**
 * Parse shape element with placeholder resolution.
 * If the shape is a placeholder (has <p:ph>), falls back to the layout for position/style.
 */
function parseShape(
  shapeElement: ParsedElement,
  context: ConversionContext
): PPTXTextElement | PPTXShapeElement | null {
  const spPr = getChildByLocalName(shapeElement, 'spPr');

  // Check for placeholder
  const nvSpPr = getChildByLocalName(shapeElement, 'nvSpPr');
  const nvPr = nvSpPr ? getChildByLocalName(nvSpPr, 'nvPr') : null;
  const ph = nvPr ? getChildByLocalName(nvPr, 'ph') : null;

  // Try to get position from slide's spPr
  let position: { x: number; y: number; width: number; height: number; rotation?: number; flipH?: boolean; flipV?: boolean } | null = null;
  let defaultTextStyle: TextStyleDef | undefined;

  const xfrm = spPr ? getChildByLocalName(spPr, 'xfrm') : null;
  if (xfrm) {
    position = parseTransform(xfrm);
  }

  // Resolve the matching layout placeholder (used for position fallback AND for
  // default text style — even when the slide supplies its own position, the
  // text styling is still inherited from the layout/master placeholder chain).
  let layoutPhStyle: TextStyleDef | undefined;
  if (ph) {
    const phType = getAttribute(ph, 'type') || undefined;
    const phIdx = getAttributeAsNumber(ph, 'idx', -1);

    if (context.layout) {
      const layoutPh = findPlaceholder(context.layout.placeholders, phType, phIdx >= 0 ? phIdx : undefined);
      if (layoutPh) {
        if (!position) {
          position = { x: layoutPh.x, y: layoutPh.y, width: layoutPh.width, height: layoutPh.height };
        }
        layoutPhStyle = layoutPh.defaultTextStyle;
      }
    }

    // Build the inherited default text style: master placeholder style as the
    // base, layout placeholder style overriding it.
    const masterStyle = resolveMasterPlaceholderStyle(phType, phIdx, context.master);
    defaultTextStyle = mergeTextStyles(masterStyle, layoutPhStyle);
  }

  // If still no position, skip this element
  if (!position) return null;
  // Also skip if spPr is completely missing (not just empty)
  if (!spPr && !ph) return null;

  const cNvPr = nvSpPr ? getChildByLocalName(nvSpPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  const txBody = getChildByLocalName(shapeElement, 'txBody');
  const prstGeom = spPr ? getChildByLocalName(spPr, 'prstGeom') : null;
  const prst = prstGeom ? getAttribute(prstGeom, 'prst') : null;

  // Custom geometry (freeforms, traced maps, icons): keep the real outline.
  const custGeom = spPr ? getChildByLocalName(spPr, 'custGeom') : null;
  const ext = xfrm ? getChildByLocalName(xfrm, 'ext') : null;
  const customPaths = custGeom
    ? parseCustomGeometry(custGeom,
        ext ? getAttributeAsNumber(ext, 'cx') : position.width * 12700,
        ext ? getAttributeAsNumber(ext, 'cy') : position.height * 12700,
        position.flipH, position.flipV)
    : presetPaths(prst, prstGeom,
        ext ? getAttributeAsNumber(ext, 'cx') : position.width * 12700,
        ext ? getAttributeAsNumber(ext, 'cy') : position.height * 12700,
        position.flipH, position.flipV);

  // Parse fill and stroke from slide's spPr (may be empty for placeholders)
  let fill = spPr ? parseFillFromSpPr(spPr, context) : undefined;
  let stroke = spPr ? parseStrokeFromSpPr(spPr, context) : undefined;

  // Resolve theme style references (<p:style> fillRef / lnRef). Very common:
  // PowerPoint shapes often carry no explicit fill in spPr and instead reference
  // a theme fill/line style. Without this, such shapes render invisible.
  const styleRefs = parseStyleRefs(shapeElement, context);
  if (!fill && styleRefs.fill) fill = styleRefs.fill;
  // An explicit <a:ln><a:noFill/></a:ln> ("No line") overrides the theme lnRef.
  if (!stroke && styleRefs.stroke && !hasExplicitNoLine(spPr)) stroke = styleRefs.stroke;
  if (stroke && spPr) stroke = withLineEnds(stroke, spPr);
  // A flipped shape's gradient flips with it (outlines are mirrored above).
  if (fill && (position.flipH || position.flipV)) fill = mirrorFill(fill, !!position.flipH, !!position.flipV);
  if (stroke?.gradient && (position.flipH || position.flipV)) stroke = { ...stroke, gradient: mirrorFill(stroke.gradient, !!position.flipH, !!position.flipV) };

  // A shape's <p:style> fontRef sets the default text color (e.g. white text on
  // a colored shape). Apply it when the runs don't specify their own color.
  if (styleRefs.fontColor && !defaultTextStyle?.color) {
    defaultTextStyle = { ...(defaultTextStyle || {}), color: styleRefs.fontColor };
  }

  const effects = parseShapeEffects(spPr, shapeElement, context.theme);
  const cornerAdj = parseCornerAdj(prstGeom, position.flipH, position.flipV);

  if (txBody) {
    const paragraphs = parseTxBody(txBody, context, defaultTextStyle);
    const hasVisibleShape = fill?.type !== 'none' || stroke !== undefined;
    const isTextBox = prst === 'rect' && !hasVisibleShape;

    const bodyProps = parseBodyProps(getChildByLocalName(txBody, 'bodyPr'));

    if (isTextBox || (prst === null && !customPaths?.length)) {
      const textElement: PPTXTextElement = {
        type: 'text',
        ...position,
        name,
        paragraphs,
        bodyProps,
        backgroundColor: fill?.type === 'solid' ? fill.color : undefined,
        backgroundOpacity: fill?.type === 'solid' ? fill.opacity : undefined,
        effects,
      };
      return textElement;
    } else {
      const shapeType = customPaths?.length ? 'custom' : mapPresetGeometry(prst || 'rect');
      const shapeResult: PPTXShapeElement = {
        type: 'shape',
        ...position,
        name,
        shapeType,
        unknownPreset: !customPaths?.length && prst && !isKnownPreset(prst) ? prst : undefined,
        fill,
        stroke,
        text: paragraphs,
        bodyProps,
        cornerAdj,
        effects,
        customPaths: customPaths?.length ? customPaths : undefined,
      };
      return shapeResult;
    }
  }

  const shapeType = customPaths?.length ? 'custom' : mapPresetGeometry(prst || 'rect');
  return {
    type: 'shape',
    ...position,
    name,
    shapeType,
    unknownPreset: !customPaths?.length && prst && !isKnownPreset(prst) ? prst : undefined,
    fill,
    stroke,
    cornerAdj,
    effects,
    customPaths: customPaths?.length ? customPaths : undefined,
  };
}

/**
 * Resolve the master text style for a placeholder type/idx (title vs body level).
 */
function resolveMasterPlaceholderStyle(
  phType: string | undefined,
  phIdx: number,
  master?: ConversionContext['master'],
): TextStyleDef | undefined {
  if (!master?.textStyles) return undefined;
  if (phType === 'title' || phType === 'ctrTitle') {
    return master.textStyles.titleStyle?.[0];
  }
  // body, subTitle, or any other placeholder falls back to the body styles.
  const level = phIdx >= 0 ? phIdx : 0;
  const body = master.textStyles.bodyStyle;
  if (body && body.length > 0) {
    return body[Math.min(level, body.length - 1)];
  }
  return undefined;
}


/**
 * Find a matching placeholder definition from the layout.
 * Matches by type first, then by idx if type doesn't match.
 */
function findPlaceholder(
  placeholders: PlaceholderDef[],
  phType?: string,
  phIdx?: number,
): PlaceholderDef | undefined {
  // First try exact match on type + idx
  if (phType && phIdx !== undefined) {
    const exact = placeholders.find(p => p.type === phType && p.idx === phIdx);
    if (exact) return exact;
  }

  // Then try matching by type only
  if (phType) {
    const byType = placeholders.find(p => p.type === phType);
    if (byType) return byType;
  }

  // Then try matching by idx only
  if (phIdx !== undefined) {
    const byIdx = placeholders.find(p => p.idx === phIdx);
    if (byIdx) return byIdx;
  }

  return undefined;
}

/**
 * Parse transform element to get position and size
 */
function parseTransform(
  xfrm: ParsedElement
): { x: number; y: number; width: number; height: number; rotation?: number; flipH?: boolean; flipV?: boolean } | null {
  const off = getChildByLocalName(xfrm, 'off');
  const ext = getChildByLocalName(xfrm, 'ext');

  if (!off || !ext) return null;

  const x = emuToPixels(getAttributeAsNumber(off, 'x'));
  const y = emuToPixels(getAttributeAsNumber(off, 'y'));
  const width = emuToPixels(getAttributeAsNumber(ext, 'cx'));
  const height = emuToPixels(getAttributeAsNumber(ext, 'cy'));

  // Get rotation (in 60000ths of a degree)
  const rot = getAttributeAsNumber(xfrm, 'rot', 0);
  const rotation = rot !== 0 ? rot / 60000 : undefined;

  const flipH = getAttribute(xfrm, 'flipH') === '1' || getAttribute(xfrm, 'flipH') === 'true';
  const flipV = getAttribute(xfrm, 'flipV') === '1' || getAttribute(xfrm, 'flipV') === 'true';

  return { x, y, width, height, rotation, flipH: flipH || undefined, flipV: flipV || undefined };
}

/**
 * Parse fill from shape properties
 */
function parseFillFromSpPr(spPr: ParsedElement, context: ConversionContext): PPTXFill | undefined {
  const fillResult = parseFillProperties(spPr, context.theme?.colors);
  if (!fillResult) return undefined;

  return { ...fillResult };
}

/**
 * Resolve theme style references from a shape's <p:style> element.
 * fillRef/lnRef carry an idx into the theme format scheme plus a color override;
 * we approximate the effective fill/stroke using that color.
 */
function parseStyleRefs(
  shapeElement: ParsedElement,
  context: ConversionContext,
): { fill?: PPTXFill; stroke?: PPTXStroke; fontColor?: string } {
  const style = getChildByLocalName(shapeElement, 'style');
  if (!style) return {};

  const result: { fill?: PPTXFill; stroke?: PPTXStroke; fontColor?: string } = {};

  const fontRef = getChildByLocalName(style, 'fontRef');
  if (fontRef) {
    const color = parseColor(fontRef, context.theme?.colors);
    if (color) result.fontColor = color;
  }
  // NOTE: fillRef/lnRef colors carry their own alpha modifiers (rare, but
  // e.g. <a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr>).

  const fillRef = getChildByLocalName(style, 'fillRef');
  if (fillRef) {
    const idx = getAttribute(fillRef, 'idx');
    if (idx === '0') {
      result.fill = { type: 'none' };
    } else {
      const color = parseColor(fillRef, context.theme?.colors);
      if (color) result.fill = { type: 'solid', color, opacity: parseColorAlpha(fillRef) };
    }
  }

  const lnRef = getChildByLocalName(style, 'lnRef');
  if (lnRef) {
    const idx = getAttribute(lnRef, 'idx');
    // lnRef/@idx="0" means "no outline" in OOXML (mirrors the fillRef idx="0"
    // case above). Treating it as a stroke produces phantom borders on shapes
    // that the source deck intends to have no border.
    if (idx !== '0') {
      const color = parseColor(lnRef, context.theme?.colors);
      if (color) {
        const idxNum = parseInt(idx ?? '', 10) || 1;
        // Theme line widths grow with idx (~0.5/1/1.5pt). Approximate.
        result.stroke = { color, width: Math.max(0.75, idxNum * 0.75), opacity: parseColorAlpha(lnRef), dashPattern: 'solid' };
      }
    }
  }

  return result;
}

/** True when spPr says "no outline" explicitly (<a:ln><a:noFill/></a:ln>). */
function hasExplicitNoLine(spPr: ParsedElement | null): boolean {
  if (!spPr || typeof spPr !== 'object') return false;
  const ln = getChildByLocalName(spPr, 'ln');
  return !!ln && typeof ln === 'object' && getChildByLocalName(ln, 'noFill') !== null;
}

/**
 * Parse stroke from shape properties
 */
function parseStrokeFromSpPr(spPr: ParsedElement, context: ConversionContext): PPTXStroke | undefined {
  const ln = getChildByLocalName(spPr, 'ln');
  const lineProps = parseLineProperties(ln, context.theme?.colors);
  if (!lineProps) return undefined;

  return {
    color: lineProps.color,
    width: lineProps.width,
    opacity: lineProps.opacity,
    dashPattern: lineProps.dash ? 'dash' : 'solid',
    cap: lineProps.cap,
    dash: lineProps.dash,
    gradient: lineProps.gradient as PPTXFill | undefined,
  };
}

/**
 * Parse text body, applying inherited default text style for placeholders.
 */
function parseTxBody(
  txBody: ParsedElement,
  context: ConversionContext,
  defaultTextStyle?: TextStyleDef,
): PPTXParagraph[] {
  const paragraphs: PPTXParagraph[] = [];
  const pElements = getChildrenByLocalName(txBody, 'p');

  // The shape's own <a:lstStyle> overrides the inherited (placeholder / fontRef)
  // defaults per paragraph level. Text boxes from Keynote, Google Slides and many
  // templates carry their alignment, size, weight, color and font only here.
  const lstStyle = getChildByLocalName(txBody, 'lstStyle');
  const levels = lstStyle ? parseListStyleLevels(lstStyle, context.theme) : [];

  for (const pElement of pElements) {
    const pPr = getChildByLocalName(pElement, 'pPr');
    const lvl = pPr ? Math.min(8, Math.max(0, getAttributeAsNumber(pPr, 'lvl', 0))) : 0;
    const style = mergeTextStyles(
      context.presentationTextStyle?.[lvl],
      mergeTextStyles(defaultTextStyle, levels[lvl]),
    );
    const paragraph = parseParagraph(pElement, context, style);
    if (paragraph.runs.length > 0 || paragraphs.length === 0) {
      paragraphs.push(paragraph);
    }
  }

  return paragraphs;
}

/**
 * Parse a paragraph, applying inherited default text style for placeholders.
 */
function parseParagraph(
  pElement: ParsedElement,
  context: ConversionContext,
  defaultTextStyle?: TextStyleDef,
): PPTXParagraph {
  const runs: PPTXTextRun[] = [];

  const pPr = getChildByLocalName(pElement, 'pPr');
  let alignment: 'left' | 'center' | 'right' | 'justify' = 'left';
  let bulletType: 'none' | 'bullet' | 'number' = 'none';
  let indentLevel = 0;

  if (defaultTextStyle?.alignment) alignment = defaultTextStyle.alignment;
  if (pPr) {
    const algn = getAttribute(pPr, 'algn');
    if (algn) {
      alignment = mapAlignment(algn);
    }

    indentLevel = getAttributeAsNumber(pPr, 'lvl', 0);

    const buNone = getChildByLocalName(pPr, 'buNone');
    const buChar = getChildByLocalName(pPr, 'buChar');
    const buAutoNum = getChildByLocalName(pPr, 'buAutoNum');

    if (buChar) {
      bulletType = 'bullet';
    } else if (buAutoNum) {
      bulletType = 'number';
    }
  }

  const children = getChildren(pElement);
  for (const { name, element } of children) {
    const localName = name.includes(':') ? name.split(':')[1] : name;
    
    if (localName === 'r') {
      const run = parseTextRun(element, context, defaultTextStyle);
      if (run) {
        runs.push(run);
      }
    } else if (localName === 'br') {
      if (runs.length > 0) {
        runs[runs.length - 1].text += '\n';
      }
    } else if (localName === 'fld') {
      const run = parseTextRun(element, context, defaultTextStyle);
      if (run) {
        runs.push(run);
      }
    }
  }

  // Line spacing: the paragraph's own lnSpc, else the list-style level's.
  let { lineSpacing, lineSpacingPts } = pPr ? parseLineSpacing(pPr) : ({} as { lineSpacing?: number; lineSpacingPts?: number });
  if (lineSpacing === undefined && lineSpacingPts === undefined) {
    lineSpacing = defaultTextStyle?.lineSpacing;
    lineSpacingPts = defaultTextStyle?.lineSpacingPts;
  }
  const firstSize = runs.find((r) => r.fontSize)?.fontSize;
  const spaceBefore = pPr ? parseParagraphSpace(pPr, 'spcBef', firstSize) : undefined;
  const spaceAfter = pPr ? parseParagraphSpace(pPr, 'spcAft', firstSize) : undefined;

  return {
    runs,
    alignment,
    bulletType,
    indentLevel,
    lineSpacing,
    lineSpacingPts,
    spaceBefore,
    spaceAfter,
  };
}

/**
 * Parse a text run with optional inherited style from layout/master.
 */
function parseTextRun(
  rElement: ParsedElement,
  context: ConversionContext,
  defaultTextStyle?: TextStyleDef,
): PPTXTextRun | null {
  let text = '';
  
  const tElement = getChildByLocalName(rElement, 't');
  if (tElement) {
    text = getTextContent(tElement);
  }
  
  if (!text && rElement['#text'] !== undefined) {
    text = String(rElement['#text']);
  }
  if (!text && typeof rElement['t'] === 'string') {
    text = rElement['t'];
  }
  if (!text && typeof rElement['t'] === 'number') {
    text = String(rElement['t']);
  }
  if (!text && typeof rElement === 'string') {
    text = rElement;
  }
  if (!text && typeof rElement === 'number') {
    text = String(rElement);
  }
  
  if (text === '') return null;

  const rPr = getChildByLocalName(rElement, 'rPr');

  let fontFamily: string | undefined;
  let fontSize: number | undefined;
  let fontWeight: 'normal' | 'bold' | undefined;
  let fontStyle: 'normal' | 'italic' | undefined;
  let textDecoration: 'none' | 'underline' | 'strikethrough' = 'none';
  let color: string | undefined;
  let opacity: number | undefined;
  let effects: PPTXTextRun['effects'];
  let gradient: PPTXFill | undefined;
  let letterSpacing: number | undefined;
  let baseline: number | undefined;
  let cap: 'all' | 'small' | undefined;

  if (rPr) {
    const spc = getAttributeAsNumber(rPr, 'spc', 0);
    if (spc) letterSpacing = spc / 100;
    const bl = getAttributeAsNumber(rPr, 'baseline', 0);
    if (bl) baseline = bl / 1000;
    const capAttr = getAttribute(rPr, 'cap');
    if (capAttr === 'all' || capAttr === 'small') cap = capAttr;
    const sz = getAttributeAsNumber(rPr, 'sz', 0);
    if (sz > 0) {
      fontSize = sz / 100;
    }

    // Tri-state: absent inherits from the list style, "0" explicitly turns it off.
    const b = getAttribute(rPr, 'b');
    if (b === '1' || b === 'true') fontWeight = 'bold';
    else if (b === '0' || b === 'false') fontWeight = 'normal';

    const i = getAttribute(rPr, 'i');
    if (i === '1' || i === 'true') fontStyle = 'italic';
    else if (i === '0' || i === 'false') fontStyle = 'normal';

    const u = getAttribute(rPr, 'u');
    if (u && u !== 'none') {
      textDecoration = 'underline';
    }

    const strike = getAttribute(rPr, 'strike');
    if (strike && strike !== 'noStrike') {
      textDecoration = 'strikethrough';
    }

    const latin = getChildByLocalName(rPr, 'latin');
    if (latin) {
      fontFamily = resolveThemeFont(getAttribute(latin, 'typeface'), context.theme?.fonts);
    }
    if (!fontFamily) {
      const ea = getChildByLocalName(rPr, 'ea');
      if (ea) {
        fontFamily = resolveThemeFont(getAttribute(ea, 'typeface'), context.theme?.fonts);
      }
    }

    const solidFill = getChildByLocalName(rPr, 'solidFill');
    if (solidFill) {
      color = parseColor(solidFill, context.theme?.colors);
      const a = parseColorAlpha(solidFill);
      if (a < 1) opacity = a;
    } else {
      const gradFill = getChildByLocalName(rPr, 'gradFill');
      const g = gradFill ? parseGradientFill(gradFill, context.theme?.colors) : undefined;
      if (g) gradient = g as PPTXFill;
    }
    effects = parseRunEffects(rPr, context.theme);
  }

  // Apply inherited defaults from layout/master for properties not set on the run
  if (defaultTextStyle) {
    if (!fontSize && defaultTextStyle.fontSize) fontSize = defaultTextStyle.fontSize;
    if (!fontWeight && defaultTextStyle.fontWeight) fontWeight = defaultTextStyle.fontWeight;
    if (!fontStyle && defaultTextStyle.fontStyle) fontStyle = defaultTextStyle.fontStyle;
    if (!fontFamily && defaultTextStyle.fontFamily) fontFamily = defaultTextStyle.fontFamily;
    if (!color && !gradient) {
      if (defaultTextStyle.gradient) gradient = defaultTextStyle.gradient;
      else if (defaultTextStyle.color) color = defaultTextStyle.color;
    }
  }
  // Nothing in the chain named a font: PowerPoint falls back to the theme's body font.
  if (!fontFamily && context.theme?.fonts?.minorFont) fontFamily = context.theme.fonts.minorFont;

  return {
    text,
    fontFamily,
    fontSize,
    fontWeight: fontWeight ?? 'normal',
    fontStyle: fontStyle ?? 'normal',
    textDecoration,
    color,
    opacity,
    effects,
    gradient,
    letterSpacing,
    baseline,
    cap,
  };
}

/**
 * <a:bodyPr>: wrap mode, insets, vertical anchor and normAutofit shrink.
 * Absent attributes take PowerPoint's defaults (square wrap, 0.1"/0.05" insets, top).
 */
export function parseBodyProps(bodyPr: ParsedElement | null | undefined): PPTXBodyProps {
  const ins = (name: string, def: number) => {
    const v = bodyPr ? getAttribute(bodyPr, name) : null;
    return emuToPixels(v !== null && v !== undefined && v !== '' ? Number(v) : def);
  };
  const props: PPTXBodyProps = {
    wrap: !bodyPr || getAttribute(bodyPr, 'wrap') !== 'none',
    insets: { l: ins('lIns', 91440), t: ins('tIns', 45720), r: ins('rIns', 91440), b: ins('bIns', 45720) },
    anchor: 'top',
  };
  const anchor = bodyPr ? getAttribute(bodyPr, 'anchor') : null;
  if (anchor === 'ctr') props.anchor = 'middle';
  else if (anchor === 'b') props.anchor = 'bottom';
  const norm = bodyPr ? getChildByLocalName(bodyPr, 'normAutofit') : null;
  if (norm) {
    const fs = getAttributeAsNumber(norm, 'fontScale', 100000) / 100000;
    const red = getAttributeAsNumber(norm, 'lnSpcReduction', 0) / 100000;
    if (fs > 0 && fs < 1) props.fontScale = fs;
    if (red > 0) props.lineSpacingReduction = red;
  }
  return props;
}

/**
 * Map PowerPoint alignment to standard values
 */
function mapAlignment(algn: string): 'left' | 'center' | 'right' | 'justify' {
  switch (algn) {
    case 'l':
      return 'left';
    case 'ctr':
      return 'center';
    case 'r':
      return 'right';
    case 'just':
      return 'justify';
    default:
      return 'left';
  }
}

/**
 * Parse picture element
 */
function parsePicture(
  picElement: ParsedElement,
  context: ConversionContext
): PPTXImageElement | null {
  // Get shape properties
  const spPr = getChildByLocalName(picElement, 'spPr');
  if (!spPr) return null;

  // Get transform
  const xfrm = getChildByLocalName(spPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  // Get non-visual properties
  const nvPicPr = getChildByLocalName(picElement, 'nvPicPr');
  const cNvPr = nvPicPr ? getChildByLocalName(nvPicPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  // Get image reference
  const blipFill = getChildByLocalName(picElement, 'blipFill');
  if (!blipFill) return null;

  const blip = getChildByLocalName(blipFill, 'blip');
  if (!blip) return null;

  // Get relationship ID. SVG pictures may carry only an <asvg:svgBlip> (no
  // PNG fallback): use the SVG then.
  const rEmbed = getAttribute(blip, 'embed', 'r') || svgBlipEmbed(blip);
  if (!rEmbed) return null;

  // Get image data from context
  const imagePath = context.relationships.get(rEmbed);
  if (!imagePath) return null;

  const imageData = context.mediaFiles.get(imagePath);
  if (!imageData) return null;

  // Determine MIME type from extension
  const ext = imagePath.split('.').pop()?.toLowerCase() || 'png';
  const mimeType = getMimeType(ext);

  // Picture transparency: <a:blip><a:alphaModFix amt="60000"/></a:blip>
  const alphaModFix = getChildByLocalName(blip, 'alphaModFix');
  const opacity = alphaModFix !== null ? getAttributeAsNumber(alphaModFix, 'amt', 100000) / 100000 : undefined;

  // Picture frame geometry (rounded corners / ellipse crop) and effects.
  const prstGeom = getChildByLocalName(spPr, 'prstGeom');
  const prst = prstGeom ? getAttribute(prstGeom, 'prst') : null;

  // A video is a picture (its poster frame) that also points at a media file:
  // <p:nvPr><a:videoFile r:link/> … <p14:media r:embed/></p:nvPr>.
  const nvPr = nvPicPr ? getChildByLocalName(nvPicPr, 'nvPr') : null;
  const videoFile = nvPr ? getChildByLocalName(nvPr, 'videoFile') : null;
  let video: PPTXImageElement['video'];
  if (nvPr && videoFile) {
    const media = getElementByLocalName(nvPr, 'media');
    const rid = (media && getAttribute(media, 'embed', 'r')) || getAttribute(videoFile, 'link', 'r');
    const videoPath = rid ? context.relationships.get(rid) : undefined;
    video = { fileName: videoPath?.split('/').pop(), data: videoPath ? context.mediaFiles.get(videoPath) : undefined };
  }

  return {
    type: 'image',
    ...position,
    name,
    imageData,
    mimeType,
    video,
    crop: parseBlipCrop(blipFill),
    opacity: opacity !== undefined && opacity < 1 ? Math.max(0, opacity) : undefined,
    cornerAdj: prst && ROUNDED_RECT_PRESETS.has(prst) ? parseCornerAdj(prstGeom) : undefined,
    ellipse: prst === 'ellipse' || undefined,
    effects: parseShapeEffects(spPr, picElement, context.theme),
  };
}

/**
 * Get MIME type from extension
 */
function getMimeType(ext: string): string {
  const mimeTypes: Record<string, string> = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    bmp: 'image/bmp',
    svg: 'image/svg+xml',
    webp: 'image/webp',
    emf: 'image/emf',
    wmf: 'image/wmf',
  };
  return mimeTypes[ext] || 'image/png';
}

/**
 * Parse graphic frame (table, chart, etc.)
 */
function parseGraphicFrame(
  frameElement: ParsedElement,
  context: ConversionContext
): PPTXTableElement | PPTXElement | null {
  // Get transform
  const xfrm = getElementByLocalName(frameElement, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  // Check for table
  const tbl = getElementByLocalName(frameElement, 'tbl');
  if (tbl) {
    const table = parseTable(tbl, position, context);
    const nv = getChildByLocalName(frameElement, 'nvGraphicFramePr');
    const nvName = nv ? getChildByLocalName(nv, 'cNvPr') : null;
    table.name = (nvName && getAttribute(nvName, 'name')) || undefined;
    return table;
  }

  // Check for chart
  const chart = getElementByLocalName(frameElement, 'chart');
  if (chart) {
    const rId = getAttribute(chart, 'id', 'r');
    const chartXml = rId ? context.chartFiles?.get(context.relationships.get(rId) ?? '') : undefined;
    if (chartXml) {
      // Pull the frame name for the chart element.
      const nvGraphicFramePr = getChildByLocalName(frameElement, 'nvGraphicFramePr');
      const cNvPr = nvGraphicFramePr ? getChildByLocalName(nvGraphicFramePr, 'cNvPr') : null;
      const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;
      return parseChart(chartXml, position, context, name);
    }
    // No resolvable chart data — fall back to a simple placeholder.
    return {
      type: 'shape',
      ...position,
      shapeType: 'rect',
      fill: { type: 'solid', color: '#E0E0E0' },
      text: [{ runs: [{ text: '[Chart]' }], alignment: 'center' }],
    } as PPTXShapeElement;
  }

  // SmartArt: <dgm:relIds> names the diagram's parts.
  const relIds = getElementByLocalName(frameElement, 'relIds');
  if (relIds) {
    const nv = getChildByLocalName(frameElement, 'nvGraphicFramePr');
    const cNvPr = nv ? getChildByLocalName(nv, 'cNvPr') : null;
    return parseSmartArt(relIds, position, context, (cNvPr && getAttribute(cNvPr, 'name')) || undefined);
  }

  return null;
}

/**
 * SmartArt. A diagram is stored as data plus layout rules, which only
 * PowerPoint can run; but PowerPoint also saves what it drew, as ordinary
 * shapes in the frame's own coordinates (ppt/diagrams/drawingN.xml). Import
 * that drawing as a group of editable shapes.
 */
function parseSmartArt(
  relIds: ParsedElement,
  position: { x: number; y: number; width: number; height: number },
  context: ConversionContext,
  name: string | undefined,
): PPTXGroupElement | PPTXShapeElement {
  const placeholder = (): PPTXShapeElement => ({
    type: 'shape',
    ...position,
    name,
    shapeType: 'rect',
    unknownPreset: 'SmartArt without a saved drawing',
    fill: { type: 'solid', color: '#E0E0E0' },
    text: [{ runs: [{ text: '[SmartArt]' }], alignment: 'center' }],
  } as PPTXShapeElement);

  const dataRel = getAttribute(relIds, 'dm', 'r');
  const dataPath = dataRel ? context.relationships.get(dataRel) : undefined;
  if (!dataPath || !context.diagrams) return placeholder();
  // The data part names its drawing: <dsp:dataModelExt relId="rId6">, a relationship of the slide.
  const dataXml = context.diagrams.get(dataPath)?.xml || '';
  const ext = /dataModelExt\b[^>]*\brelId="([^"]+)"/.exec(dataXml);
  const drawingPath = (ext && context.relationships.get(ext[1])) || dataPath.replace(/data(\d+\.xml)$/, 'drawing$1');
  const drawing = context.diagrams.get(drawingPath);
  const spTree = drawing ? getElementByLocalName(parseXML(drawing.xml), 'spTree') : null;
  if (!drawing || !spTree) return placeholder();

  // Shapes of the drawing are ordinary shapes with no slide layout behind them.
  const inner: ConversionContext = { ...context, relationships: drawing.rels || new Map(), layout: undefined, master: undefined };
  const children: PPTXElement[] = [];
  for (const { name: childName, element } of getChildren(spTree)) {
    const parsed = parseElement(childName, element, inner);
    if (parsed) children.push(parsed);
  }
  if (!children.length) return placeholder();
  for (const child of children) applyAffineToElement(child, { ox: position.x, oy: position.y, cx: 0, cy: 0, sx: 1, sy: 1 });
  return { type: 'group', ...position, name: name || 'SmartArt', children } as PPTXGroupElement;
}

/**
 * Parse table element
 */
function parseTable(
  tblElement: ParsedElement,
  position: { x: number; y: number; width: number; height: number },
  context: ConversionContext
): PPTXTableElement {
  const rows: PPTXTableRow[] = [];
  const columnWidths: number[] = [];

  // Parse grid columns
  const tblGrid = getChildByLocalName(tblElement, 'tblGrid');
  if (tblGrid) {
    const gridCols = getChildrenByLocalName(tblGrid, 'gridCol');
    for (const gridCol of gridCols) {
      const w = getAttributeAsNumber(gridCol, 'w', 0);
      columnWidths.push(emuToPixels(w));
    }
  }

  // The table style paints most of a table: header fill, bands, borders, header text.
  const tblPr = getChildByLocalName(tblElement, 'tblPr');
  const flags = parseTableFlags(tblPr);
  const styleIdEl = tblPr ? getChildByLocalName(tblPr, 'tableStyleId') : null;
  const styleId = styleIdEl !== null ? getTextContent(styleIdEl).trim() : '';
  const style = styleId ? context.tableStyles?.get(styleId) : undefined;

  const trElements = getChildrenByLocalName(tblElement, 'tr');
  const colCount = columnWidths.length || getChildrenByLocalName(trElements[0] || {}, 'tc').length;
  trElements.forEach((tr, rowIndex) => {
    const cells: PPTXTableCell[] = [];
    const height = emuToPixels(getAttributeAsNumber(tr, 'h', 0));
    let col = 0;
    for (const tc of getChildrenByLocalName(tr, 'tc')) {
      const look = styleCell(style, flags, rowIndex, col, trElements.length, colCount, context.theme?.colors);
      const cell = parseTableCell(tc, context, look);
      // A merged cell ends where its last column / row ends: take that edge's style.
      const spanC = cell.colSpan || 1, spanR = cell.rowSpan || 1;
      if (spanC > 1 || spanR > 1) {
        const far = styleCell(style, flags, rowIndex + spanR - 1, col + spanC - 1, trElements.length, colCount, context.theme?.colors);
        if (spanC > 1 && cell.borderRight === undefined && far.right) cell.borderRight = far.right;
        if (spanR > 1 && cell.borderBottom === undefined && far.bottom) cell.borderBottom = far.bottom;
      }
      cells.push(cell);
      col += 1;
    }
    rows.push({ height, cells });
  });

  return {
    type: 'table',
    ...position,
    rows,
    columnWidths,
  };
}

/**
 * Parse table cell: the table style's look for this cell, overridden by what
 * the cell's own <a:tcPr> sets.
 */
function parseTableCell(tcElement: ParsedElement, context: ConversionContext, look: CellLook): PPTXTableCell {
  const content: PPTXParagraph[] = [];
  const colors = context.theme?.colors;

  const txBody = getChildByLocalName(tcElement, 'txBody');
  if (txBody) content.push(...parseTxBody(txBody, context, look.text));

  const tcPr = getChildByLocalName(tcElement, 'tcPr');
  let fill = look.fill;
  let top = look.top, right = look.right, bottom = look.bottom, left = look.left;
  let verticalAlign: 'top' | 'middle' | 'bottom' = 'top';
  // PowerPoint's default cell margins: 0.1" left/right, 0.05" top/bottom.
  const padding = { top: 3.6, right: 7.2, bottom: 3.6, left: 7.2 };

  if (tcPr) {
    const own = fillOf(tcPr, colors);
    if (own !== undefined) fill = own;
    const side = (name: string, current: PPTXStroke | null | undefined) => {
      const ln = getChildByLocalName(tcPr, name);
      if (ln === null) return current;
      const stroke = strokeOf(ln, colors);
      return stroke === undefined ? current : stroke;
    };
    left = side('lnL', left); right = side('lnR', right); top = side('lnT', top); bottom = side('lnB', bottom);

    const anchor = getAttribute(tcPr, 'anchor');
    if (anchor === 'ctr') verticalAlign = 'middle';
    else if (anchor === 'b') verticalAlign = 'bottom';

    padding.left = emuToPixels(getAttributeAsNumber(tcPr, 'marL', 91440));
    padding.right = emuToPixels(getAttributeAsNumber(tcPr, 'marR', 91440));
    padding.top = emuToPixels(getAttributeAsNumber(tcPr, 'marT', 45720));
    padding.bottom = emuToPixels(getAttributeAsNumber(tcPr, 'marB', 45720));
  }

  // Get span / merge info
  const rowSpan = getAttributeAsNumber(tcElement, 'rowSpan', 1);
  const gridSpan = getAttributeAsNumber(tcElement, 'gridSpan', 1);
  const hMerge = getAttribute(tcElement, 'hMerge') === '1' || getAttribute(tcElement, 'hMerge') === 'true';
  const vMerge = getAttribute(tcElement, 'vMerge') === '1' || getAttribute(tcElement, 'vMerge') === 'true';

  return {
    content,
    rowSpan: rowSpan > 1 ? rowSpan : undefined,
    colSpan: gridSpan > 1 ? gridSpan : undefined,
    hMerge: hMerge || undefined,
    vMerge: vMerge || undefined,
    backgroundColor: fill ? fill.color : undefined,
    backgroundOpacity: fill && fill.opacity < 1 ? fill.opacity : undefined,
    borderTop: top || undefined,
    borderRight: right || undefined,
    borderBottom: bottom || undefined,
    borderLeft: left || undefined,
    padding,
    verticalAlign,
  };
}

/**
 * Parse group element
 */
function parseGroup(
  grpElement: ParsedElement,
  context: ConversionContext
): PPTXGroupElement | null {
  // Get group shape properties
  const grpSpPr = getChildByLocalName(grpElement, 'grpSpPr');
  if (!grpSpPr) return null;

  // Get transform
  const xfrm = getChildByLocalName(grpSpPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  // Get non-visual properties
  const nvGrpSpPr = getChildByLocalName(grpElement, 'nvGrpSpPr');
  const cNvPr = nvGrpSpPr ? getChildByLocalName(nvGrpSpPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  // Parse children
  const children: PPTXElement[] = [];
  const childElements = getChildren(grpElement);

  for (const { name: childName, element } of childElements) {
    const localName = childName.includes(':') ? childName.split(':')[1] : childName;
    // Skip property elements
    if (localName === 'nvGrpSpPr' || localName === 'grpSpPr') {
      continue;
    }
    const parsed = parseElement(childName, element, context);
    if (parsed) {
      children.push(parsed);
    }
  }

  // Map child coordinate space (chOff/chExt) into the group's parent space.
  // Children are parsed in the group's CHILD coordinate system; PowerPoint maps
  // a child point P to parent space as: off + (P - chOff) * (ext / chExt).
  const affine = computeGroupAffine(xfrm, position);
  for (const child of children) {
    applyAffineToElement(child, affine);
  }
  // A flipped group mirrors its whole content inside its box (before the
  // group's own rotation, which the converter applies about the box centre).
  if (position.flipH || position.flipV) {
    for (const child of children) mirrorElement(child, position, !!position.flipH, !!position.flipV);
  }

  return {
    type: 'group',
    ...position,
    name,
    children,
    effects: parseShapeEffects(grpSpPr, null, context.theme),
  };
}

interface GroupAffine {
  ox: number; oy: number; // parent-space origin (off, px)
  cx: number; cy: number; // child-space origin (chOff, px)
  sx: number; sy: number; // scale (ext / chExt)
}

/** Build the child-space → parent-space affine for a group's xfrm. */
function computeGroupAffine(
  xfrm: ParsedElement,
  position: { x: number; y: number; width: number; height: number },
): GroupAffine {
  const chOff = getChildByLocalName(xfrm, 'chOff');
  const chExt = getChildByLocalName(xfrm, 'chExt');
  const cx = chOff ? emuToPixels(getAttributeAsNumber(chOff, 'x')) : 0;
  const cy = chOff ? emuToPixels(getAttributeAsNumber(chOff, 'y')) : 0;
  const chW = chExt ? emuToPixels(getAttributeAsNumber(chExt, 'cx')) : 0;
  const chH = chExt ? emuToPixels(getAttributeAsNumber(chExt, 'cy')) : 0;
  const sx = chW > 0 ? position.width / chW : 1;
  const sy = chH > 0 ? position.height / chH : 1;
  return { ox: position.x, oy: position.y, cx, cy, sx, sy };
}

/** Apply a group affine to an element (and its descendants) in place. */
function applyAffineToElement(el: PPTXElement, a: GroupAffine): void {
  const e = el as any;
  e.x = a.ox + (e.x - a.cx) * a.sx;
  e.y = a.oy + (e.y - a.cy) * a.sy;
  e.width = e.width * a.sx;
  e.height = e.height * a.sy;

  // PowerPoint scales a group's geometry, not its type: font sizes, line widths
  // and shadow sizes stay as written (checked against PowerPoint's own export —
  // e.g. a 50pt title inside a group scaled to 0.7 still renders at 50pt).
  // Corner radii are geometry (a fraction of the shape's size), so they follow.
  const geomScale = Math.sqrt(Math.abs(a.sx * a.sy)) || 1;
  if (Math.abs(geomScale - 1) > 0.001 && typeof e.cornerRadius === 'number') e.cornerRadius *= geomScale;

  // Recurse: descendants are expressed in this same child space and already had
  // their own (inner) group transform applied, so the outer affine composes.
  if (Array.isArray(e.children)) {
    for (const child of e.children) applyAffineToElement(child, a);
  }
}

/**
 * Parse connector shape
 */
function parseConnector(
  cxnElement: ParsedElement,
  context: ConversionContext
): PPTXShapeElement | null {
  const spPr = getChildByLocalName(cxnElement, 'spPr');
  if (!spPr) return null;

  const xfrm = getChildByLocalName(spPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  const parsedStroke = parseStrokeFromSpPr(spPr, context);
  const stroke = withLineEnds(parsedStroke || { color: '#000000', width: 1 }, spPr);

  // Elbow connectors keep their bends; straight ones stay a line.
  const prstGeom = getChildByLocalName(spPr, 'prstGeom');
  const prst = prstGeom ? getAttribute(prstGeom, 'prst') : null;
  const ext = getChildByLocalName(xfrm, 'ext');
  const bent = prst && (prst.startsWith('bentConnector') || prst.startsWith('curvedConnector'))
    ? presetPaths(prst, prstGeom,
        ext ? getAttributeAsNumber(ext, 'cx') : position.width * 12700,
        ext ? getAttributeAsNumber(ext, 'cy') : position.height * 12700,
        position.flipH, position.flipV)
    : undefined;

  const nv = getChildByLocalName(cxnElement, 'nvCxnSpPr');
  const cNvPr = nv ? getChildByLocalName(nv, 'cNvPr') : null;

  return {
    type: 'shape',
    ...position,
    name: (cNvPr && getAttribute(cNvPr, 'name')) || undefined,
    shapeType: bent ? 'custom' : 'line',
    fill: { type: 'none' },
    stroke,
    customPaths: bent,
    effects: parseShapeEffects(spPr, cxnElement, context.theme),
  };
}

/** r:embed of an <asvg:svgBlip> inside a blip's extension list. */
function svgBlipEmbed(blip: ParsedElement): string | null {
  const extLst = getChildByLocalName(blip, 'extLst');
  if (!extLst) return null;
  for (const ext of getChildrenByLocalName(extLst, 'ext')) {
    const svg = getChildByLocalName(ext, 'svgBlip');
    if (svg) return getAttribute(svg, 'embed', 'r');
  }
  return null;
}

/** Arrowheads / end markers of a line (<a:ln><a:headEnd/><a:tailEnd/>). */
function withLineEnds(stroke: PPTXStroke, spPr: ParsedElement): PPTXStroke {
  const ln = getChildByLocalName(spPr, 'ln');
  if (!ln) return stroke;
  const end = (tag: string) => {
    const el = getChildByLocalName(ln, tag);
    const type = el ? getAttribute(el, 'type') : null;
    return type && type !== 'none' ? (type as PPTXLineEnd) : undefined;
  };
  const headEnd = end('headEnd');
  const tailEnd = end('tailEnd');
  return headEnd || tailEnd ? { ...stroke, headEnd, tailEnd } : stroke;
}

/** Mirror a gradient fill (linear angle, radial centre) with its shape. */
function mirrorFill(fill: PPTXFill, fh: boolean, fv: boolean): PPTXFill {
  if (fill.type !== 'gradient') return fill;
  const out = { ...fill };
  if (out.gradientAngle !== undefined) {
    let a = out.gradientAngle;
    if (fh) a = 180 - a;
    if (fv) a = -a;
    out.gradientAngle = ((a % 360) + 360) % 360;
  }
  if (out.gradientCenter) {
    out.gradientCenter = {
      x: fh ? 1 - out.gradientCenter.x : out.gradientCenter.x,
      y: fv ? 1 - out.gradientCenter.y : out.gradientCenter.y,
    };
  }
  return out;
}

/** Mirror box-fraction paths in place. */
function mirrorPaths(paths: CustomPath[], fh: boolean, fv: boolean): void {
  for (const p of paths) {
    for (const o of p.ops) {
      for (let i = 0; i < o.pts.length; i += 2) {
        if (fh) o.pts[i] = 1 - o.pts[i];
        if (fv) o.pts[i + 1] = 1 - o.pts[i + 1];
      }
    }
  }
}

/**
 * Mirror an element (and its descendants) inside a flipped group's box.
 * Positions mirror; rotations change sign once per mirrored axis; geometry
 * mirrors (baked outlines directly, lines and pictures through their flip
 * flags, rounded corners by swapping). Text stays readable, as in PowerPoint.
 */
function mirrorElement(
  el: PPTXElement,
  box: { x: number; y: number; width: number; height: number },
  fh: boolean,
  fv: boolean,
): void {
  const e = el as any;
  if (fh) e.x = 2 * box.x + box.width - e.x - e.width;
  if (fv) e.y = 2 * box.y + box.height - e.y - e.height;
  if (e.rotation) {
    if (fh) e.rotation = -e.rotation;
    if (fv) e.rotation = -e.rotation;
  }
  if (e.type === 'group') {
    for (const child of e.children || []) mirrorElement(child, box, fh, fv);
    return;
  }
  if (e.type === 'shape' && e.fill) e.fill = mirrorFill(e.fill, fh, fv);
  if (e.type === 'shape' && e.stroke?.gradient) e.stroke = { ...e.stroke, gradient: mirrorFill(e.stroke.gradient, fh, fv) };
  if (e.customPaths) mirrorPaths(e.customPaths, fh, fv);
  else if (e.type === 'image' || (e.type === 'shape' && (e.shapeType === 'line' || e.shapeType === 'connector'))) {
    if (fh) e.flipH = !e.flipH || undefined;
    if (fv) e.flipV = !e.flipV || undefined;
  }
  // Pictures mirror as a whole in the converter; other shapes swap corners.
  if (e.cornerAdj && e.type !== 'image') {
    let c = e.cornerAdj;
    if (fh) c = { ...c, topLeft: c.topRight, topRight: c.topLeft, bottomRight: c.bottomLeft, bottomLeft: c.bottomRight };
    if (fv) c = { ...c, topLeft: c.bottomLeft, topRight: c.bottomRight, bottomRight: c.topRight, bottomLeft: c.topLeft };
    e.cornerAdj = c;
  }
}

/**
 * Map PowerPoint preset geometry to shape type
 */
const PRESET_TYPES: Record<string, PPTXShapeType> = {
    rect: 'rect',
    roundRect: 'roundRect',
    round1Rect: 'roundRect',
    round2SameRect: 'roundRect',
    round2DiagRect: 'roundRect',
    ellipse: 'ellipse',
    flowChartConnector: 'ellipse',
    flowChartProcess: 'rect',
    triangle: 'triangle',
    rtTriangle: 'triangle',
    diamond: 'diamond',
    pentagon: 'pentagon',
    hexagon: 'hexagon',
    star4: 'star',
    star5: 'star',
    star6: 'star',
    star8: 'star',
    star10: 'star',
    star12: 'star',
    star16: 'star',
    star24: 'star',
    star32: 'star',
    rightArrow: 'arrow',
    leftArrow: 'arrow',
    upArrow: 'arrow',
    downArrow: 'arrow',
    line: 'line',
    straightConnector1: 'connector',
    bentConnector2: 'connector',
    bentConnector3: 'connector',
    bentConnector4: 'connector',
    bentConnector5: 'connector',
    curvedConnector2: 'connector',
    curvedConnector3: 'connector',
    curvedConnector4: 'connector',
    curvedConnector5: 'connector',
};

function mapPresetGeometry(prst: string): PPTXShapeType {
  return PRESET_TYPES[prst] || 'rect';
}

/** Presets drawn as themselves; anything else falls back to a rectangle. */
function isKnownPreset(prst: string): boolean {
  return Object.prototype.hasOwnProperty.call(PRESET_TYPES, prst);
}
