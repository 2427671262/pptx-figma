/**
 * Shape visuals shared by slide and layout parsing: corner radii (preset
 * geometry adjust values) and effects (shadows / glow, explicit or via the
 * theme's effect style).
 */
import {
  ParsedElement,
  getAttribute,
  getAttributeAsNumber,
  getChildByLocalName,
  getChildrenByLocalName,
  getChildren,
  parseColor,
  parseColorAlpha,
  withPlaceholderColor,
} from './xmlUtils';
import { emuToPixels, PPTXCornerAdj, PPTXEffect, PPTXTheme } from '../types/pptx';

// ---------------------------------------------------------------------------
// Corner radii
// ---------------------------------------------------------------------------

/** Read the adjust values (<a:avLst><a:gd name="adj1" fmla="val 16667"/>) of a preset geometry. */
function readAdjustValues(prstGeom: ParsedElement): Map<string, number> {
  const out = new Map<string, number>();
  const avLst = getChildByLocalName(prstGeom, 'avLst');
  if (!avLst || typeof avLst !== 'object') return out;
  for (const gd of getChildrenByLocalName(avLst, 'gd')) {
    const name = getAttribute(gd, 'name');
    const fmla = getAttribute(gd, 'fmla');
    const m = fmla ? fmla.match(/^\s*val\s+(-?\d+)/) : null;
    if (name && m) out.set(name, parseInt(m[1], 10));
  }
  return out;
}

const pin = (lo: number, v: number, hi: number) => Math.max(lo, Math.min(hi, v));

/**
 * Corner radii of the rounded-rectangle family, as fractions of
 * min(width, height) — exactly how OOXML defines them (ss * adj / 100000),
 * defaults included (adj 16667 when <a:avLst/> is empty).
 *
 *  roundRect       all corners          adj  (default 16667, max 50000)
 *  round1Rect      top-right            adj  (default 16667)
 *  round2SameRect  top pair / bottom pair adj1 (16667) / adj2 (0)
 *  round2DiagRect  tl+br / tr+bl        adj1 (16667) / adj2 (0)
 *
 * flipH/flipV mirror which corners are rounded.
 */
export function parseCornerAdj(
  prstGeom: ParsedElement | null,
  flipH?: boolean,
  flipV?: boolean,
): PPTXCornerAdj | undefined {
  if (!prstGeom) return undefined;
  const prst = getAttribute(prstGeom, 'prst');
  const av = readAdjustValues(prstGeom);
  const get = (name: string, def: number) =>
    av.has(name) ? av.get(name)! : name === 'adj1' && av.has('adj') ? av.get('adj')! : def;

  let c: PPTXCornerAdj;
  switch (prst) {
    case 'roundRect': {
      const a = pin(0, get('adj', 16667), 50000) / 100000;
      c = { topLeft: a, topRight: a, bottomRight: a, bottomLeft: a };
      break;
    }
    case 'round1Rect': {
      const a = pin(0, get('adj', 16667), 50000) / 100000;
      c = { topLeft: 0, topRight: a, bottomRight: 0, bottomLeft: 0 };
      break;
    }
    case 'round2SameRect': {
      const a1 = pin(0, get('adj1', 16667), 50000);
      const a2 = pin(0, get('adj2', 0), 50000);
      c = { topLeft: a1 / 100000, topRight: a1 / 100000, bottomRight: a2 / 100000, bottomLeft: a2 / 100000 };
      break;
    }
    case 'round2DiagRect': {
      const a1 = pin(0, get('adj1', 16667), 50000);
      const a2 = pin(0, get('adj2', 0), 50000);
      c = { topLeft: a1 / 100000, topRight: a2 / 100000, bottomRight: a1 / 100000, bottomLeft: a2 / 100000 };
      break;
    }
    default:
      return undefined;
  }

  if (flipH) c = { topLeft: c.topRight, topRight: c.topLeft, bottomRight: c.bottomLeft, bottomLeft: c.bottomRight };
  if (flipV) c = { topLeft: c.bottomLeft, topRight: c.bottomRight, bottomRight: c.topRight, bottomLeft: c.topLeft };
  return c;
}

/** Preset geometries whose shape is a (partially) rounded rectangle. */
export const ROUNDED_RECT_PRESETS = new Set(['roundRect', 'round1Rect', 'round2SameRect', 'round2DiagRect']);

// ---------------------------------------------------------------------------
// Effects
// ---------------------------------------------------------------------------

function localName(name: string): string {
  return name.includes(':') ? name.split(':')[1] : name;
}

/** Parse the children of an <a:effectLst> into effects. Unsupported ones are skipped. */
export function parseEffectList(
  effectLst: ParsedElement | null,
  themeColors?: Map<string, string>,
): PPTXEffect[] {
  if (!effectLst || typeof effectLst !== 'object') return [];
  const effects: PPTXEffect[] = [];
  for (const { name, element } of getChildren(effectLst)) {
    const ln = localName(name);
    if (ln === 'outerShdw' || ln === 'innerShdw') {
      const color = parseColor(element, themeColors) || '#000000';
      const sx = getAttributeAsNumber(element, 'sx', 100000) / 100000;
      const sy = getAttributeAsNumber(element, 'sy', 100000) / 100000;
      effects.push({
        type: ln === 'outerShdw' ? 'outerShadow' : 'innerShadow',
        color,
        opacity: parseColorAlpha(element),
        blurRadius: emuToPixels(getAttributeAsNumber(element, 'blurRad', 0)),
        distance: emuToPixels(getAttributeAsNumber(element, 'dist', 0)),
        direction: getAttributeAsNumber(element, 'dir', 0) / 60000,
        ...(ln === 'outerShdw'
          ? { scaleX: sx, scaleY: sy, align: getAttribute(element, 'algn') || 'b' }
          : {}),
      });
    } else if (ln === 'glow') {
      effects.push({
        type: 'glow',
        color: parseColor(element, themeColors) || '#000000',
        opacity: parseColorAlpha(element),
        radius: emuToPixels(getAttributeAsNumber(element, 'rad', 0)),
      });
    }
    // softEdge, reflection, blur, prstShdw: no Figma equivalent yet.
  }
  return effects;
}

/**
 * Effects of a shape: an explicit <a:effectLst> in spPr wins (an empty one
 * means "no effects"); otherwise the shape's <p:style><a:effectRef idx>
 * selects the theme effect style (1-based; 0 = none), with phClr bound to the
 * effectRef's color.
 */
export function parseShapeEffects(
  spPr: ParsedElement | null,
  shapeElement: ParsedElement | null,
  theme?: PPTXTheme,
): PPTXEffect[] | undefined {
  const explicit = spPr && typeof spPr === 'object' ? getChildByLocalName(spPr, 'effectLst') : null;
  if (explicit !== null) {
    const effects = parseEffectList(explicit, theme?.colors);
    return effects.length ? effects : undefined;
  }

  const style = shapeElement ? getChildByLocalName(shapeElement, 'style') : null;
  const effectRef = style ? getChildByLocalName(style, 'effectRef') : null;
  if (!effectRef) return undefined;
  const idx = getAttributeAsNumber(effectRef, 'idx', 0);
  const styleEl = idx > 0 ? theme?.effectStyles?.[idx - 1] : undefined;
  if (!styleEl) return undefined;

  const phClr = parseColor(effectRef, theme?.colors);
  const colors = withPlaceholderColor(theme?.colors, phClr);
  const effects = parseEffectList(getChildByLocalName(styleEl, 'effectLst'), colors);
  return effects.length ? effects : undefined;
}

/** Run-level text effects from <a:rPr><a:effectLst>. */
export function parseRunEffects(rPr: ParsedElement | null, theme?: PPTXTheme): PPTXEffect[] | undefined {
  if (!rPr || typeof rPr !== 'object') return undefined;
  const lst = getChildByLocalName(rPr, 'effectLst');
  const effects = parseEffectList(lst, theme?.colors);
  return effects.length ? effects : undefined;
}

/** Scale effect lengths (used when a group maps child space to parent space). */
export function scaleEffects(effects: PPTXEffect[] | undefined, k: number): void {
  if (!effects) return;
  for (const e of effects) {
    if (e.type === 'glow') e.radius *= k;
    else {
      e.blurRadius *= k;
      e.distance *= k;
    }
  }
}
