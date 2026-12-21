import { parseDecorationTree } from './slideParser';
import {
  PPTXBackground,
  PPTXElement,
  PPTXTheme,
  SlideLayoutInfo,
  SlideMasterInfo,
  MasterTextStyles,
  PlaceholderDef,
  TextStyleDef,
  ConversionContext,
  PPTXFill,
  emuToPixels,
} from '../types/pptx';
import {
  parseXML,
  ParsedElement,
  getElementByLocalName,
  getChildByLocalName,
  getChildrenByLocalName,
  getChildren,
  getAttribute,
  getAttributeAsNumber,
  parseColor,
  parseFillProperties,
  parseGradientFill,
  parseLineProperties,
  resolveThemeFont,
} from './xmlUtils';

/**
 * Parse a slide layout XML into SlideLayoutInfo.
 * Extracts background, placeholder definitions, and userDrawn decoration elements.
 */
export function parseSlideLayout(
  xml: string,
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): SlideLayoutInfo {
  const doc = parseXML(xml);
  const cSld = getElementByLocalName(doc, 'cSld');
  const layoutName = cSld ? (getAttribute(cSld, 'name') || 'Layout') : 'Layout';

  // Parse background
  const background = parseBackground(doc, relationships, mediaFiles, theme);

  // Placeholders define position/style for slides; every other element in the
  // layout's tree (shapes, pictures, groups, connectors, graphic frames) is a
  // decoration drawn behind the slide content. Decorations go through the same
  // element parser as slides, so groups, custom geometry, crops, effects etc.
  // behave identically.
  const placeholders: PlaceholderDef[] = [];
  let userDrawnElements: PPTXElement[] = [];

  const spTree = getElementByLocalName(doc, 'spTree');
  if (spTree) {
    for (const { name, element } of getChildren(spTree)) {
      const localName = name.includes(':') ? name.split(':')[1] : name;
      if (localName !== 'sp') continue;
      const nvSpPr = getChildByLocalName(element, 'nvSpPr');
      const nvPr = nvSpPr ? getChildByLocalName(nvSpPr, 'nvPr') : null;
      const ph = nvPr ? getChildByLocalName(nvPr, 'ph') : null;
      const spPr = getChildByLocalName(element, 'spPr');
      const xfrm = spPr ? getChildByLocalName(spPr, 'xfrm') : null;
      if (ph && xfrm) {
        const phDef = extractPlaceholderDef(ph, xfrm, element, theme);
        if (phDef) placeholders.push(phDef);
      }
    }
    userDrawnElements = parseDecorationTree(spTree, createTempContext(relationships, mediaFiles, theme));
  }

  return {
    name: layoutName,
    background,
    elements: userDrawnElements,
    showMasterSp: readShowMasterSp(doc),
    placeholders,
    relationships,
    mediaFiles,
  };
}

/**
 * Extract a placeholder definition from a layout shape.
 */
function extractPlaceholderDef(
  ph: ParsedElement,
  xfrm: ParsedElement,
  shapeElement: ParsedElement,
  theme?: PPTXTheme,
): PlaceholderDef | null {
  const position = parseTransformBasic(xfrm);
  if (!position) return null;

  const phType = getAttribute(ph, 'type') || undefined;
  const phIdx = getAttributeAsNumber(ph, 'idx', -1);

  // Extract default text style from layout's lstStyle or txBody defaults
  const defaultTextStyle = extractDefaultTextStyle(shapeElement, theme);

  return {
    type: phType,
    idx: phIdx >= 0 ? phIdx : undefined,
    ...position,
    defaultTextStyle,
  };
}

/**
 * Extract default text style from a layout shape element.
 */
function extractDefaultTextStyle(shapeElement: ParsedElement, theme?: PPTXTheme): TextStyleDef | undefined {
  const txBody = getChildByLocalName(shapeElement, 'txBody');
  const lstStyle = txBody ? getChildByLocalName(txBody, 'lstStyle') : null;
  if (!lstStyle) return undefined;
  const lvl1 = parseListStyleLevels(lstStyle, theme)[0];
  return lvl1 && Object.keys(lvl1).length ? lvl1 : undefined;
}

/**
 * Parse text style from a run properties element (defRPr or rPr).
 */
export function parseTextStyleFromRPr(rPr: ParsedElement, theme?: PPTXTheme): TextStyleDef {
  const style: TextStyleDef = {};

  const sz = getAttributeAsNumber(rPr, 'sz', 0);
  if (sz > 0) {
    style.fontSize = sz / 100;
  }

  // b / i are tri-state: absent inherits, "0" explicitly turns the style off.
  const b = getAttribute(rPr, 'b');
  if (b === '1' || b === 'true') style.fontWeight = 'bold';
  else if (b === '0' || b === 'false') style.fontWeight = 'normal';

  const i = getAttribute(rPr, 'i');
  if (i === '1' || i === 'true') style.fontStyle = 'italic';
  else if (i === '0' || i === 'false') style.fontStyle = 'normal';

  const latin = getChildByLocalName(rPr, 'latin');
  if (latin) {
    style.fontFamily = resolveThemeFont(getAttribute(latin, 'typeface'), theme?.fonts);
  }
  if (!style.fontFamily) {
    const ea = getChildByLocalName(rPr, 'ea');
    if (ea) {
      style.fontFamily = resolveThemeFont(getAttribute(ea, 'typeface'), theme?.fonts);
    }
  }

  const solidFill = getChildByLocalName(rPr, 'solidFill');
  if (solidFill) {
    style.color = parseColor(solidFill, theme?.colors);
  }
  const gradFill = getChildByLocalName(rPr, 'gradFill');
  if (gradFill && !solidFill) {
    const g = parseGradientFill(gradFill, theme?.colors);
    if (g) style.gradient = g as PPTXFill;
  }

  return style;
}

const ALIGNMENTS: Record<string, TextStyleDef['alignment']> = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' };

/** Style of one list-style level (<a:lvlNpPr> / <a:defPPr>): its algn plus its defRPr. */
export function parseParagraphLevelStyle(pPr: ParsedElement, theme?: PPTXTheme): TextStyleDef {
  const defRPr = getChildByLocalName(pPr, 'defRPr');
  const style: TextStyleDef = defRPr ? parseTextStyleFromRPr(defRPr, theme) : {};
  Object.assign(style, parseLineSpacing(pPr));
  const algn = getAttribute(pPr, 'algn');
  if (algn && ALIGNMENTS[algn]) style.alignment = ALIGNMENTS[algn];
  return style;
}

/**
 * Parse a list style (<a:lstStyle>, <p:titleStyle>, <p:bodyStyle>, ...) into nine
 * level styles. defPPr, when present, is the base every level builds on.
 */
export function parseListStyleLevels(styleElement: ParsedElement, theme?: PPTXTheme): TextStyleDef[] {
  const defPPr = getChildByLocalName(styleElement, 'defPPr');
  const base = defPPr ? parseParagraphLevelStyle(defPPr, theme) : undefined;
  const levels: TextStyleDef[] = [];
  for (let level = 1; level <= 9; level++) {
    const lvlPPr = getChildByLocalName(styleElement, `lvl${level}pPr`);
    levels.push(mergeTextStyles(base, lvlPPr ? parseParagraphLevelStyle(lvlPPr, theme) : undefined) || {});
  }
  return levels;
}

/** Merge two text styles; keys defined in `over` win over `base`. */
export function mergeTextStyles(base?: TextStyleDef, over?: TextStyleDef): TextStyleDef | undefined {
  if (!base) return over;
  if (!over) return base;
  const merged: TextStyleDef = { ...base };
  for (const [k, v] of Object.entries(over)) {
    if (v !== undefined) (merged as any)[k] = v;
  }
  // A text fill is either a color or a gradient: the more specific level wins.
  if (over.gradient && !over.color) delete merged.color;
  if (over.color && !over.gradient) delete merged.gradient;
  if (over.lineSpacingPts !== undefined && over.lineSpacing === undefined) delete merged.lineSpacing;
  if (over.lineSpacing !== undefined && over.lineSpacingPts === undefined) delete merged.lineSpacingPts;
  return merged;
}

/**
 * Read the root element's showMasterSp flag (sld / sldLayout). Absent means true.
 * On a layout, "0" hides the master's graphics; on a slide ("Hide background
 * graphics"), "0" hides both master and layout graphics.
 */
export function readShowMasterSp(doc: ParsedElement): boolean {
  const root = getElementByLocalName(doc, 'sldLayout') || getElementByLocalName(doc, 'sld');
  return !root || getAttribute(root, 'showMasterSp') !== '0';
}

/**
 * Parse a slide master XML into SlideMasterInfo.
 */
export function parseSlideMaster(
  xml: string,
  theme?: PPTXTheme,
  relationships: Map<string, string> = new Map(),
  mediaFiles: Map<string, Uint8Array> = new Map(),
): SlideMasterInfo {
  const doc = parseXML(xml);

  // Non-placeholder shapes on the master (logos, bands, backgrounds drawn as
  // shapes) appear on every slide unless a layout/slide hides master graphics.
  const spTree = getElementByLocalName(doc, 'spTree');
  const elements = spTree ? parseDecorationTree(spTree, createTempContext(relationships, mediaFiles, theme)) : [];

  // Parse background
  const bgElement = getElementByLocalName(doc, 'bg');
  let background: PPTXBackground | undefined;
  if (bgElement) {
    const bgPr = getChildByLocalName(bgElement, 'bgPr');
    if (bgPr) {
      background = parseBgPrAsBackground(bgPr, new Map(), new Map(), theme);
    }
  }

  // Parse text styles
  const textStyles = parseMasterTextStyles(doc, theme);

  return {
    background,
    textStyles,
    colors: theme?.colors || new Map(),
    elements,
  };
}

/**
 * Parse master text styles (titleStyle, bodyStyle) from slideMaster XML.
 */
function parseMasterTextStyles(doc: ParsedElement, theme?: PPTXTheme): MasterTextStyles {
  const txStyles = getElementByLocalName(doc, 'txStyles');
  if (!txStyles) return {};

  const result: MasterTextStyles = {};

  const titleStyle = getChildByLocalName(txStyles, 'titleStyle');
  if (titleStyle) {
    result.titleStyle = parseLevelStyles(titleStyle, theme);
  }

  const bodyStyle = getChildByLocalName(txStyles, 'bodyStyle');
  if (bodyStyle) {
    result.bodyStyle = parseLevelStyles(bodyStyle, theme);
  }

  return result;
}

/**
 * Parse level-based text styles (lvl1pPr through lvl9pPr).
 */
function parseLevelStyles(styleElement: ParsedElement, theme?: PPTXTheme): TextStyleDef[] {
  return parseListStyleLevels(styleElement, theme);
}

/**
 * Parse background from a document (slide, layout, or master).
 */
export function parseBackground(
  doc: ParsedElement,
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): PPTXBackground | undefined {
  const bg = getElementByLocalName(doc, 'bg');
  if (!bg) return undefined;

  // Check for bgPr (background properties with explicit fill)
  const bgPr = getChildByLocalName(bg, 'bgPr');
  if (bgPr) {
    return parseBgPrAsBackground(bgPr, relationships, mediaFiles, theme);
  }

  // Check for bgRef (reference to theme background fill)
  const bgRef = getChildByLocalName(bg, 'bgRef');
  if (bgRef) {
    const color = parseColor(bgRef, theme?.colors);
    if (color) {
      return { type: 'solid', color };
    }
  }

  return undefined;
}

/**
 * Parse background properties element into PPTXBackground.
 * Supports solidFill, gradFill, and blipFill (image background).
 */
function parseBgPrAsBackground(
  bgPr: ParsedElement,
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): PPTXBackground | undefined {
  // Image background (blipFill)
  const blipFill = getChildByLocalName(bgPr, 'blipFill');
  if (blipFill) {
    const blip = getChildByLocalName(blipFill, 'blip');
    if (blip) {
      const rEmbed = getAttribute(blip, 'embed', 'r');
      if (rEmbed) {
        const imagePath = relationships.get(rEmbed);
        if (imagePath) {
          const imageData = mediaFiles.get(imagePath);
          if (imageData) {
            return { type: 'image', imageData };
          }
        }
      }
    }
  }

  // Solid fill
  const solidFill = getChildByLocalName(bgPr, 'solidFill');
  if (solidFill) {
    const color = parseColor(solidFill, theme?.colors);
    if (color) {
      return { type: 'solid', color };
    }
  }

  // Gradient fill
  const gradFill = getChildByLocalName(bgPr, 'gradFill');
  if (gradFill) {
    const gsLst = getChildByLocalName(gradFill, 'gsLst');
    if (gsLst) {
      const gsElements = getChildrenByLocalName(gsLst, 'gs');
      const stops = gsElements.map((gs) => {
        const pos = getAttributeAsNumber(gs, 'pos', 0) / 1000;
        const color = parseColor(gs, theme?.colors) || '#000000';
        return { color, position: pos / 100 };
      });
      if (stops.length > 0) {
        return { type: 'gradient', gradientStops: stops };
      }
    }
  }

  return undefined;
}

/**
 * Parse basic transform (position and size) from xfrm element.
 */
function parseTransformBasic(
  xfrm: ParsedElement,
): { x: number; y: number; width: number; height: number } | null {
  const off = getChildByLocalName(xfrm, 'off');
  const ext = getChildByLocalName(xfrm, 'ext');
  if (!off || !ext) return null;

  return {
    x: emuToPixels(getAttributeAsNumber(off, 'x')),
    y: emuToPixels(getAttributeAsNumber(off, 'y')),
    width: emuToPixels(getAttributeAsNumber(ext, 'cx')),
    height: emuToPixels(getAttributeAsNumber(ext, 'cy')),
  };
}

/**
 * Create a temporary ConversionContext for parsing layout elements
 * using the existing slideParser infrastructure.
 */
function createTempContext(
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): ConversionContext {
  return {
    slideWidth: 0,
    slideHeight: 0,
    theme,
    mediaFiles,
    relationships,
  };
}

/** lnSpc of a paragraph-properties element: a multiple of single spacing, or exact points. */
export function parseLineSpacing(pPr: ParsedElement): { lineSpacing?: number; lineSpacingPts?: number } {
  const lnSpc = getChildByLocalName(pPr, 'lnSpc');
  if (!lnSpc) return {};
  const pct = getChildByLocalName(lnSpc, 'spcPct');
  if (pct) return { lineSpacing: getAttributeAsNumber(pct, 'val', 100000) / 100000 };
  const pts = getChildByLocalName(lnSpc, 'spcPts');
  if (pts) return { lineSpacingPts: getAttributeAsNumber(pts, 'val', 0) / 100 };
  return {};
}

/** spcBef / spcAft in points (percent-of-line forms are converted with the given font size). */
export function parseParagraphSpace(pPr: ParsedElement, tag: 'spcBef' | 'spcAft', fontSize = 18): number | undefined {
  const el = getChildByLocalName(pPr, tag);
  if (!el) return undefined;
  const pts = getChildByLocalName(el, 'spcPts');
  if (pts) return getAttributeAsNumber(pts, 'val', 0) / 100;
  const pct = getChildByLocalName(el, 'spcPct');
  if (pct) return (getAttributeAsNumber(pct, 'val', 0) / 100000) * fontSize * 1.2;
  return undefined;
}
