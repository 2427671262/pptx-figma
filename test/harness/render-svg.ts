import { parseStyleName } from '../../src/converters/fontResolver';
/**
 * Render a serialized slide scene-graph to SVG. Approximation of Figma display
 * (see trust-boundary note in the plan). Shares text wrapping with the mock.
 */
import { SceneNode, SceneFill, SceneRun } from './serialize';
import { imageRegistry } from './figma-mock';
import { wrapText, layoutStyled, CharStyle } from './text-measure';

function clamp255(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}
function rgbCss(c?: { r: number; g: number; b: number }): string {
  if (!c) return '#000000';
  return `rgb(${clamp255(c.r * 255)},${clamp255(c.g * 255)},${clamp255(c.b * 255)})`;
}
function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function sniffMime(bytes: Uint8Array): string {
  if (bytes.length >= 4 && bytes[0] === 0x89 && bytes[1] === 0x50) return 'image/png';
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8) return 'image/jpeg';
  if (bytes.length >= 4 && bytes[0] === 0x47 && bytes[1] === 0x49) return 'image/gif';
  if (bytes.length >= 12 && bytes[8] === 0x57 && bytes[9] === 0x45) return 'image/webp';
  return 'image/png';
}

let gradId = 0;

function fillToSvg(fill: SceneFill | undefined, defs: string[], box: { x: number; y: number; w: number; h: number }): { attr: string; extraOpacity: number } {
  if (!fill) return { attr: 'none', extraOpacity: 1 };
  if (fill.type === 'SOLID') {
    return { attr: rgbCss(fill.color), extraOpacity: fill.opacity ?? 1 };
  }
  if (fill.type === 'IMAGE' && fill.imageHash) {
    const rec = imageRegistry.get(fill.imageHash);
    if (rec) {
      const mime = rec.mime || sniffMime(rec.bytes);
      const b64 = Buffer.from(rec.bytes).toString('base64');
      const id = `img${gradId++}`;
      if (fill.scaleMode === 'CROP' && fill.imageTransform) {
        // CROP: imageTransform maps the node's unit square into image space
        // ([[sw,0,l],[0,sh,t]] shows image region l..l+sw × t..t+sh, stretched).
        const [[sw, , l], [, sh, t]] = fill.imageTransform;
        const iw = box.w / (sw || 1);
        const ih = box.h / (sh || 1);
        defs.push(
          `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${box.x}" y="${box.y}" width="${box.w}" height="${box.h}">` +
          `<image href="data:${mime};base64,${b64}" x="${-l * iw}" y="${-t * ih}" width="${iw}" height="${ih}" preserveAspectRatio="none"/></pattern>`
        );
      } else {
        // preserveAspectRatio: FILL=slice, FIT=meet.
        const par = fill.scaleMode === 'FIT' ? 'xMidYMid meet' : 'xMidYMid slice';
        defs.push(
          `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${box.x}" y="${box.y}" width="${box.w}" height="${box.h}">` +
          `<image href="data:${mime};base64,${b64}" x="0" y="0" width="${box.w}" height="${box.h}" preserveAspectRatio="${par}"/></pattern>`
        );
      }
      return { attr: `url(#${id})`, extraOpacity: fill.opacity ?? 1 };
    }
    return { attr: 'rgb(230,230,230)', extraOpacity: 1 };
  }
  if ((fill.type === 'GRADIENT_LINEAR' || fill.type === 'GRADIENT_RADIAL') && fill.gradientStops) {
    const id = `grad${gradId++}`;
    const stops = fill.gradientStops
      .map((s) => `<stop offset="${Math.max(0, Math.min(1, s.position)) * 100}%" stop-color="${rgbCss(s.color)}" stop-opacity="${s.color.a ?? 1}"/>`)
      .join('');
    // Figma's gradientTransform maps the normalized box into gradient space;
    // SVG's gradientTransform maps gradient space into the box, i.e. its inverse.
    const m = invert2x3(fill.gradientTransform as any);
    const mat = `matrix(${m[0][0]} ${m[1][0]} ${m[0][1]} ${m[1][1]} ${m[0][2]} ${m[1][2]})`;
    if (fill.type === 'GRADIENT_RADIAL') {
      defs.push(`<radialGradient id="${id}" gradientUnits="objectBoundingBox" cx="0.5" cy="0.5" r="0.5" gradientTransform="${mat}">${stops}</radialGradient>`);
    } else {
      defs.push(`<linearGradient id="${id}" gradientUnits="objectBoundingBox" x1="0" y1="0.5" x2="1" y2="0.5" gradientTransform="${mat}">${stops}</linearGradient>`);
    }
    return { attr: `url(#${id})`, extraOpacity: 1 };
  }
  return { attr: 'none', extraOpacity: 1 };
}

function invert2x3(t?: number[][]): number[][] {
  if (!t || !t[0] || !t[1]) return [[1, 0, 0], [0, 1, 0]];
  const [[a, b, c], [d, e, f]] = t;
  const det = a * e - b * d;
  if (Math.abs(det) < 1e-12) return [[1, 0, 0], [0, 1, 0]];
  return [[e / det, -b / det, (b * f - c * e) / det], [-d / det, a / det, (c * d - a * f) / det]];
}

/** Rounded rectangle path with individual corner radii (clamped like Figma). */
function roundedRectPath(x: number, y: number, w: number, h: number, r: number[]): string {
  const max = Math.min(w, h) / 2;
  const [tl, tr, br, bl] = r.map((v) => Math.max(0, Math.min(v, max)));
  return [
    `M ${x + tl} ${y}`, `H ${x + w - tr}`, tr ? `A ${tr} ${tr} 0 0 1 ${x + w} ${y + tr}` : '',
    `V ${y + h - br}`, br ? `A ${br} ${br} 0 0 1 ${x + w - br} ${y + h}` : '',
    `H ${x + bl}`, bl ? `A ${bl} ${bl} 0 0 1 ${x} ${y + h - bl}` : '',
    `V ${y + tl}`, tl ? `A ${tl} ${tl} 0 0 1 ${x + tl} ${y}` : '', 'Z',
  ].join(' ');
}

let filterId = 0;
let viewport = { w: Infinity, h: Infinity };

/**
 * SVG filter for Figma effects (σ = radius / 2, like CSS). Drop shadows are
 * merged under the source, inner shadows over it.
 */
function effectsFilter(effects: any[], defs: string[], box: { x: number; y: number; w: number; h: number }, scale: number): string | null {
  const visible = effects.filter((e) => e && e.visible !== false && (e.type === 'DROP_SHADOW' || e.type === 'INNER_SHADOW'));
  if (!visible.length) return null;
  const id = `fx${filterId++}`;
  let pad = 20;
  const prims: string[] = [];
  const under: string[] = [];
  const over: string[] = [];
  visible.forEach((e, k) => {
    const blur = (e.radius || 0) * scale / 2;
    const spread = (e.spread || 0) * scale;
    const dx = (e.offset?.x || 0) * scale;
    const dy = (e.offset?.y || 0) * scale;
    pad = Math.max(pad, blur * 3 + Math.abs(spread) + Math.abs(dx) + Math.abs(dy) + 10);
    const col = rgbCss(e.color);
    const a = e.color?.a ?? 1;
    if (e.type === 'DROP_SHADOW') {
      let src = 'SourceAlpha';
      if (spread) { prims.push(`<feMorphology in="SourceAlpha" operator="${spread > 0 ? 'dilate' : 'erode'}" radius="${Math.abs(spread)}" result="m${k}"/>`); src = `m${k}`; }
      prims.push(`<feGaussianBlur in="${src}" stdDeviation="${blur}" result="b${k}"/>`);
      prims.push(`<feOffset in="b${k}" dx="${dx}" dy="${dy}" result="o${k}"/>`);
      prims.push(`<feFlood flood-color="${col}" flood-opacity="${a}" result="f${k}"/>`);
      prims.push(`<feComposite in="f${k}" in2="o${k}" operator="in" result="s${k}"/>`);
      if (e.showShadowBehindNode === false) {
        prims.push(`<feComposite in="s${k}" in2="SourceAlpha" operator="out" result="s${k}x"/>`);
        under.push(`s${k}x`);
      } else under.push(`s${k}`);
    } else {
      prims.push(`<feComponentTransfer in="SourceAlpha" result="i${k}"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>`);
      let src = `i${k}`;
      if (spread) { prims.push(`<feMorphology in="i${k}" operator="dilate" radius="${Math.abs(spread)}" result="m${k}"/>`); src = `m${k}`; }
      prims.push(`<feGaussianBlur in="${src}" stdDeviation="${blur}" result="b${k}"/>`);
      prims.push(`<feOffset in="b${k}" dx="${dx}" dy="${dy}" result="o${k}"/>`);
      prims.push(`<feFlood flood-color="${col}" flood-opacity="${a}" result="f${k}"/>`);
      prims.push(`<feComposite in="f${k}" in2="o${k}" operator="in" result="c${k}"/>`);
      prims.push(`<feComposite in="c${k}" in2="SourceAlpha" operator="in" result="s${k}"/>`);
      over.push(`s${k}`);
    }
  });
  const merge = [...under.map((r) => `<feMergeNode in="${r}"/>`), '<feMergeNode in="SourceGraphic"/>', ...over.map((r) => `<feMergeNode in="${r}"/>`)].join('');
  defs.push(
    `<filter id="${id}" filterUnits="userSpaceOnUse" x="${box.x - pad}" y="${box.y - pad}" width="${box.w + 2 * pad}" height="${box.h + 2 * pad}" color-interpolation-filters="sRGB">` +
    prims.join('') + `<feMerge>${merge}</feMerge></filter>`
  );
  return id;
}

function polygonPoints(cx: number, cy: number, w: number, h: number, n: number): string {
  const pts: string[] = [];
  for (let i = 0; i < n; i++) {
    const a = -Math.PI / 2 + (i * 2 * Math.PI) / n;
    pts.push(`${cx + (w / 2) * Math.cos(a)},${cy + (h / 2) * Math.sin(a)}`);
  }
  return pts.join(' ');
}
function starPoints(cx: number, cy: number, w: number, h: number, n: number, inner: number): string {
  const pts: string[] = [];
  for (let i = 0; i < n * 2; i++) {
    const r = i % 2 === 0 ? 1 : inner;
    const a = -Math.PI / 2 + (i * Math.PI) / n;
    pts.push(`${cx + (w / 2) * r * Math.cos(a)},${cy + (h / 2) * r * Math.sin(a)}`);
  }
  return pts.join(' ');
}

/** Wrap text while tracking the original char index that starts each line. */
function layoutLines(characters: string, fontSize: number, boxWidth: number): Array<{ text: string; startIndex: number }> {
  const result: Array<{ text: string; startIndex: number }> = [];
  let globalIndex = 0;
  const paras = characters.split('\n');
  for (let p = 0; p < paras.length; p++) {
    const para = paras[p];
    const lines = wrapText(para, fontSize, boxWidth);
    let consumed = 0;
    for (const ln of lines) {
      result.push({ text: ln, startIndex: globalIndex + consumed });
      consumed += ln.length;
    }
    globalIndex += para.length + 1; // +1 for the '\n'
  }
  return result;
}

function runAt(runs: SceneRun[] | undefined, idx: number): SceneRun | undefined {
  if (!runs) return undefined;
  for (const r of runs) if (idx >= r.start && idx < r.end) return r;
  return runs[0];
}

function renderNode(node: SceneNode, defs: string[], scale: number): string {
  if ((node as any).visible === false) return '';
  const x = node.x * scale;
  const y = node.y * scale;
  const w = node.width * scale;
  const h = node.height * scale;
  const parts: string[] = [];

  // Rotation is applied to the whole node (and its children) below, about the
  // node's origin (x, y) like Figma's relativeTransform, not about its centre.
  const transform = '';

  if (node.svgSource) {
    const b64 = Buffer.from(node.svgSource, 'utf8').toString('base64');
    parts.push(`<image x="${x}" y="${y}" width="${w}" height="${h}" preserveAspectRatio="none" href="data:image/svg+xml;base64,${b64}"/>`);
  } else if (node.type === 'TEXT') {
    parts.push(renderText(node, scale, defs));
  } else if (node.type === 'LINE') {
    const stroke = node.strokes[0];
    const col = stroke ? rgbCss(stroke.color) : '#000000';
    const sop = stroke && (stroke.opacity ?? 1) < 1 ? ` stroke-opacity="${stroke.opacity}"` : '';
    const sw = (node.strokeWeight || 1) * scale;
    const dash = (node.dashPattern.length ? ` stroke-dasharray="${node.dashPattern.map((d) => d * scale).join(',')}"` : '') + ((node as any).strokeCap === 'ROUND' ? ' stroke-linecap="round"' : (node as any).strokeCap === 'SQUARE' ? ' stroke-linecap="square"' : '');
    // Like Figma: a line node's stroke lies wholly on its local -y side.
    const off = sw / 2;
    parts.push(`<line x1="${x}" y1="${y - off}" x2="${x + w}" y2="${y + h - off}" stroke="${col}" stroke-width="${sw}"${sop}${dash}${transform}/>`);
  } else {
    const fill = fillToSvg(node.fills[0], defs, { x, y, w, h });
    const stroke = node.strokes[0];
    // Gradient outlines reuse the fill gradient defs (userSpace on the node box).
    const strokePaint = stroke ? fillToSvg(stroke, defs, { x, y, w, h }) : undefined;
    const strokeAttr = stroke && strokePaint
      ? ` stroke="${strokePaint.attr}" stroke-width="${(node.strokeWeight || 1) * scale}"` +
        (strokePaint.extraOpacity < 1 ? ` stroke-opacity="${strokePaint.extraOpacity}"` : '')
      : '';
    const dash = (node.dashPattern.length ? ` stroke-dasharray="${node.dashPattern.map((d) => d * scale).join(',')}"` : '') + ((node as any).strokeCap === 'ROUND' ? ' stroke-linecap="round"' : (node as any).strokeCap === 'SQUARE' ? ' stroke-linecap="square"' : '');
    const op = (node.opacity ?? 1) * fill.extraOpacity;
    const opAttr = op < 1 ? ` fill-opacity="${op}"` : '';

    if (node.type === 'VECTOR') {
      const d = ((node as any).vectorPaths || []).map((p: any) => p.data).join(' ');
      const fillAttr = node.fills.length ? fill.attr : 'none';
      // Vector path coords are node-local; node origin sits at (x, y).
      parts.push(`<path d="${d}" fill="${fillAttr}"${opAttr}${strokeAttr}${dash} transform="translate(${x} ${y}) scale(${scale})"/>`);
    } else if (node.type === 'ELLIPSE') {
      const arc = (node as any).arcData;
      const full = !arc || (Math.abs((arc.endingAngle - arc.startingAngle)) >= Math.PI * 2 - 0.001 && (arc.innerRadius ?? 0) === 0);
      if (full) {
        parts.push(`<ellipse cx="${x + w / 2}" cy="${y + h / 2}" rx="${w / 2}" ry="${h / 2}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
      } else {
        parts.push(`<path d="${arcPath(x + w / 2, y + h / 2, w / 2, h / 2, arc.startingAngle, arc.endingAngle, arc.innerRadius ?? 0)}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
      }
    } else if (node.type === 'POLYGON') {
      parts.push(`<polygon points="${polygonPoints(x + w / 2, y + h / 2, w, h, node.pointCount || 3)}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
    } else if (node.type === 'STAR') {
      parts.push(`<polygon points="${starPoints(x + w / 2, y + h / 2, w, h, node.pointCount || 5, node.innerRadius ?? 0.5)}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
    } else if (node.type === 'GROUP' || node.type === 'PAGE') {
      // container: nothing of its own
    } else {
      // FRAME / RECTANGLE
      const fillAttr = node.fills.length ? fill.attr : 'none';
      if (node.strokeSides) {
        // One stroke paint, a weight per side (table cells).
        parts.push(`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fillAttr}"${opAttr}/>`);
        const [t, r, b, l] = node.strokeSides.map((v) => v * scale);
        const line = (x1: number, y1: number, x2: number, y2: number, sw: number) => {
          if (sw > 0 && strokePaint) parts.push(`<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${strokePaint.attr}" stroke-width="${sw}"${strokePaint.extraOpacity < 1 ? ` stroke-opacity="${strokePaint.extraOpacity}"` : ''}/>`);
        };
        line(x, y, x + w, y, t); line(x + w, y, x + w, y + h, r); line(x, y + h, x + w, y + h, b); line(x, y, x, y + h, l);
      } else if (node.cornerRadii) {
        const d = roundedRectPath(x, y, w, h, node.cornerRadii.map((r) => r * scale));
        parts.push(`<path d="${d}" fill="${fillAttr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
      } else {
        const r = Math.min(node.cornerRadius * scale, Math.min(w, h) / 2);
        const rx = r ? ` rx="${r}"` : '';
        parts.push(`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fillAttr}"${opAttr}${rx}${strokeAttr}${dash}${transform}/>`);
      }
    }
  }

  for (const child of node.children) parts.push(renderNode(child, defs, scale));
  let body = parts.join('\n');
  // Figma rotation is CCW-positive; SVG rotate() is CW-positive.
  if (node.matrix && body.trim()) {
    // Mirrored node: local (u, v) → M·(u, v) + origin, body is drawn at origin + (u, v).
    const [a, b, c, d] = node.matrix;
    body = `<g transform="matrix(${a} ${c} ${b} ${d} ${x - (a * x + b * y)} ${y - (c * x + d * y)})">${body}</g>`;
  } else if (node.rotation && body.trim()) body = `<g transform="rotate(${-node.rotation} ${x} ${y})">${body}</g>`;
  // resvg panics on a filter whose element has no area or lies wholly outside
  // the canvas (decks park objects off-slide), so leave those unfiltered.
  const onCanvas = x < viewport.w && y < viewport.h && x + w > 0 && y + h > 0;
  if (node.effects && node.effects.length && w > 0 && h > 0 && onCanvas && body.trim()) {
    const fid = effectsFilter(node.effects, defs, { x, y, w, h }, scale);
    if (fid) return `<g filter="url(#${fid})">${body}</g>`;
  }
  return body;
}

/** Build an SVG path for a (possibly doughnut) pie slice. Angles in radians. */
function arcPath(cx: number, cy: number, rx: number, ry: number, a0: number, a1: number, innerRatio: number): string {
  const large = (a1 - a0) % (Math.PI * 2) > Math.PI ? 1 : 0;
  const ox = (a: number, r: number) => cx + Math.cos(a) * rx * r;
  const oy = (a: number, r: number) => cy + Math.sin(a) * ry * r;
  if (innerRatio > 0) {
    return [
      `M ${ox(a0, 1)} ${oy(a0, 1)}`,
      `A ${rx} ${ry} 0 ${large} 1 ${ox(a1, 1)} ${oy(a1, 1)}`,
      `L ${ox(a1, innerRatio)} ${oy(a1, innerRatio)}`,
      `A ${rx * innerRatio} ${ry * innerRatio} 0 ${large} 0 ${ox(a0, innerRatio)} ${oy(a0, innerRatio)}`,
      'Z',
    ].join(' ');
  }
  return [
    `M ${cx} ${cy}`,
    `L ${ox(a0, 1)} ${oy(a0, 1)}`,
    `A ${rx} ${ry} 0 ${large} 1 ${ox(a1, 1)} ${oy(a1, 1)}`,
    'Z',
  ].join(' ');
}

function renderText(node: SceneNode, scale: number, defs: string[]): string {
  const chars = node.characters ?? '';
  if (!chars.trim()) return '';
  const runs = node.runs ?? [];
  const arr = [...chars];
  const styleAt = (i: number): CharStyle => {
    const r = runAt(runs, i);
    return {
      size: r?.fontSize ?? 12,
      family: r?.fontFamily,
      bold: /bold|black|heavy|semi/i.test(r?.fontStyle || ''),
      lineHeight: r?.lineHeight,
    };
  };
  const auto = node.textAutoResize === 'WIDTH_AND_HEIGHT';
  const lay = layoutStyled(chars, styleAt, auto ? null : node.width, node.paragraphSpacing || 0);
  const totalH = lay.height;
  const boxW = auto ? lay.width : node.width;

  let startY = node.y;
  if (node.textAlignVertical === 'CENTER') startY = node.y + (node.height - totalH) / 2;
  else if (node.textAlignVertical === 'BOTTOM') startY = node.y + (node.height - totalH);

  // Gradient runs: one gradient over the node's box, as in Figma.
  const paintIds = new Map<SceneRun, string>();
  for (const r of runs) {
    if (r.paint) {
      const f = fillToSvg(r.paint, defs, { x: node.x * scale, y: startY * scale, w: boxW * scale, h: totalH * scale });
      const m = /^url\(#(.+)\)$/.exec(f.attr);
      if (m) paintIds.set(r, m[1]);
    }
  }

  const out: string[] = [];
  for (const line of lay.lines) {
    let tx = node.x;
    let anchor = 'start';
    if (node.textAlignHorizontal === 'CENTER') { tx = node.x + boxW / 2; anchor = 'middle'; }
    else if (node.textAlignHorizontal === 'RIGHT') { tx = node.x + boxW; anchor = 'end'; }
    // Baseline: glyphs sit centred in the line box (Figma), cap-ish offset.
    const baseY = startY + line.top + line.height / 2 + line.maxSize * 0.35;
    const spans: string[] = [];
    let k = line.start;
    while (k < line.end) {
      const r = runAt(runs, k);
      let e = k + 1;
      while (e < line.end && runAt(runs, e) === r) e++;
      const text = arr.slice(k, e).join('');
      const ps = parseStyleName(r?.fontStyle || 'Regular');
      const paint = r ? paintIds.get(r) : undefined;
      const fill = paint ? `url(#${paint})` : rgbCss(r?.color);
      const fop = (r?.opacity ?? 1) < 1 ? ` fill-opacity="${r!.opacity}"` : '';
      const deco = r?.decoration === 'UNDERLINE' ? ' text-decoration="underline"' : r?.decoration === 'STRIKETHROUGH' ? ' text-decoration="line-through"' : '';
      spans.push(
        `<tspan font-family="${esc(r?.fontFamily || 'sans-serif')}, sans-serif" font-size="${(r?.fontSize ?? 12) * scale}" ` +
        `font-weight="${ps.weight}" font-style="${ps.italic ? 'italic' : 'normal'}" fill="${fill}"${fop}${deco}${r?.letterSpacing ? ` letter-spacing="${r.letterSpacing * scale}"` : ''}>${esc(text)}</tspan>`,
      );
      k = e;
    }
    if (spans.length) {
      out.push(`<text x="${tx * scale}" y="${baseY * scale}" text-anchor="${anchor}" xml:space="preserve">${spans.join('')}</text>`);
    }
  }
  return out.join('\n');
}

function mostCommonSize(runs: SceneRun[]): number {
  const counts = new Map<number, number>();
  for (const r of runs) counts.set(r.fontSize, (counts.get(r.fontSize) ?? 0) + (r.end - r.start));
  let best = 12, bestN = -1;
  for (const [sz, n] of counts) if (n > bestN) { bestN = n; best = sz; }
  return best;
}

export function renderSlideSVG(root: SceneNode, slideWidth: number, slideHeight: number, scale = 2): string {
  gradId = 0;
  filterId = 0;
  viewport = { w: slideWidth * scale, h: slideHeight * scale };
  const defs: string[] = [];
  const body = renderNode(root, defs, scale);
  const W = Math.round(slideWidth * scale);
  const H = Math.round(slideHeight * scale);
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">` +
    `<rect x="0" y="0" width="${W}" height="${H}" fill="#ffffff"/>` +
    `<defs>${defs.join('')}</defs>` +
    body +
    `</svg>`
  );
}
