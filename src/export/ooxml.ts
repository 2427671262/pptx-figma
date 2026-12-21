/**
 * Figma → PPTX: pure OOXML helpers (no `figma` global, testable in Node).
 *
 * Every mapping here is the inverse of the import side (src/converters/
 * visualUtils.ts) so that PPTX → Figma → PPTX lands where it started:
 *  - 1 Figma px = 1 pt = 12700 EMU (the importer maps pt → px 1:1).
 *  - Transforms: PowerPoint flips first, then turns clockwise about the box
 *    centre; a Figma 2×3 matrix is decomposed into exactly that.
 *  - Shadows: blurRad = radius × 3/2; glow rad = 2 × spread.
 *  - Corner radius: adj = r / min(w, h) × 100000 (≤ 50000).
 */
import { zipStore } from './zipStore';

export const EMU_PER_PX = 12700;

export type Matrix = [[number, number, number], [number, number, number]];

export function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c] as string))
    // XML 1.0 forbids most control characters.
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

export function hex(c: { r: number; g: number; b: number }): string {
  const h = (v: number) => Math.round(Math.max(0, Math.min(1, v)) * 255).toString(16).padStart(2, '0').toUpperCase();
  return h(c.r) + h(c.g) + h(c.b);
}

/** <a:srgbClr> with optional alpha (0–1). */
export function srgb(c: { r: number; g: number; b: number }, alpha = 1): string {
  const a = Math.round(Math.max(0, Math.min(1, alpha)) * 100000);
  return a >= 100000 ? `<a:srgbClr val="${hex(c)}"/>` : `<a:srgbClr val="${hex(c)}"><a:alpha val="${a}"/></a:srgbClr>`;
}

export function multiply(m: Matrix, n: Matrix): Matrix {
  return [
    [m[0][0] * n[0][0] + m[0][1] * n[1][0], m[0][0] * n[0][1] + m[0][1] * n[1][1], m[0][0] * n[0][2] + m[0][1] * n[1][2] + m[0][2]],
    [m[1][0] * n[0][0] + m[1][1] * n[1][0], m[1][0] * n[0][1] + m[1][1] * n[1][1], m[1][0] * n[0][2] + m[1][1] * n[1][2] + m[1][2]],
  ];
}

export function invert(m: Matrix): Matrix {
  const [[a, b, c], [d, e, f]] = m;
  const det = a * e - b * d;
  if (Math.abs(det) < 1e-12) return [[1, 0, -c], [0, 1, -f]];
  return [
    [e / det, -b / det, (b * f - c * e) / det],
    [-d / det, a / det, (c * d - a * f) / det],
  ];
}

export interface Box { x: number; y: number; w: number; h: number; rot: number; flipH: boolean; flipV: boolean }

/**
 * A node's local box (0,0)–(w,h) under matrix m, as PowerPoint describes it:
 * an unrotated box, a horizontal flip, and a clockwise turn about its centre.
 * (A mirrored matrix is always expressed as flipH; flipH + 180° = flipV.)
 */
export function decompose(m: Matrix, w: number, h: number): Box {
  let [[a, , ], [c, , ]] = m;
  const [[a0, b0, tx], [c0, d0, ty]] = m;
  const det = a0 * d0 - b0 * c0;
  const flipH = det < 0;
  if (flipH) { a = -a; c = -c; }
  let rot = (Math.atan2(c, a) * 180) / Math.PI;
  rot = ((rot % 360) + 360) % 360;
  if (rot > 359.995) rot = 0;
  const cx = a0 * (w / 2) + b0 * (h / 2) + tx;
  const cy = c0 * (w / 2) + d0 * (h / 2) + ty;
  return { x: cx - w / 2, y: cy - h / 2, w, h, rot, flipH, flipV: false };
}

export function xfrmXml(b: Box, k: number, tag = 'a:xfrm', child?: { w: number; h: number }): string {
  const emu = (v: number) => Math.round(v * EMU_PER_PX * k);
  const attrs = (b.rot ? ` rot="${Math.round(b.rot * 60000) % 21600000}"` : '') + (b.flipH ? ' flipH="1"' : '') + (b.flipV ? ' flipV="1"' : '');
  const childXml = child ? `<a:chOff x="0" y="0"/><a:chExt cx="${emu(child.w)}" cy="${emu(child.h)}"/>` : '';
  return `<${tag}${attrs}><a:off x="${emu(b.x)}" y="${emu(b.y)}"/><a:ext cx="${Math.max(0, emu(b.w))}" cy="${Math.max(0, emu(b.h))}"/>${childXml}</${tag}>`;
}

// ---------------------------------------------------------------------------
// SVG path data → <a:path>
// ---------------------------------------------------------------------------

type Seg = { op: 'M' | 'L' | 'C' | 'Q' | 'Z'; pts: number[] };

/**
 * SVG elliptical arc → cubic Béziers (endpoint to centre form, SVG 1.1 F.6),
 * one curve per quarter turn at most. DrawingML's arcTo needs start angles
 * relative to the current point; cubics say the same thing without the detour.
 */
export function arcToCubics(x1: number, y1: number, rx: number, ry: number, phiDeg: number, large: boolean, sweep: boolean, x2: number, y2: number): number[][] {
  rx = Math.abs(rx); ry = Math.abs(ry);
  if (!rx || !ry || (x1 === x2 && y1 === y2)) return [];
  const phi = (phiDeg * Math.PI) / 180, cos = Math.cos(phi), sin = Math.sin(phi);
  const dx = (x1 - x2) / 2, dy = (y1 - y2) / 2;
  const xp = cos * dx + sin * dy, yp = -sin * dx + cos * dy;
  const lambda = (xp * xp) / (rx * rx) + (yp * yp) / (ry * ry);
  if (lambda > 1) { const k = Math.sqrt(lambda); rx *= k; ry *= k; }
  const num = rx * rx * ry * ry - rx * rx * yp * yp - ry * ry * xp * xp;
  const den = rx * rx * yp * yp + ry * ry * xp * xp;
  const coef = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, num / den));
  const cxp = (coef * rx * yp) / ry, cyp = (-coef * ry * xp) / rx;
  const cx = cos * cxp - sin * cyp + (x1 + x2) / 2, cy = sin * cxp + cos * cyp + (y1 + y2) / 2;
  const angle = (ux: number, uy: number, vx: number, vy: number) => Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
  const t1 = angle(1, 0, (xp - cxp) / rx, (yp - cyp) / ry);
  let dt = angle((xp - cxp) / rx, (yp - cyp) / ry, (-xp - cxp) / rx, (-yp - cyp) / ry);
  if (!sweep && dt > 0) dt -= 2 * Math.PI;
  if (sweep && dt < 0) dt += 2 * Math.PI;
  const n = Math.max(1, Math.ceil(Math.abs(dt) / (Math.PI / 2) - 1e-9));
  const step = dt / n, k = (4 / 3) * Math.tan(step / 4);
  const point = (t: number): [number, number, number, number] => {
    const ct = Math.cos(t), st = Math.sin(t);
    // position, then derivative with respect to t
    return [cx + rx * cos * ct - ry * sin * st, cy + rx * sin * ct + ry * cos * st, -rx * cos * st - ry * sin * ct, -rx * sin * st + ry * cos * ct];
  };
  const out: number[][] = [];
  for (let i = 0; i < n; i++) {
    const a = point(t1 + i * step), b = point(t1 + (i + 1) * step);
    out.push([a[0] + k * a[2], a[1] + k * a[3], b[0] - k * b[2], b[1] - k * b[3], i === n - 1 ? x2 : b[0], i === n - 1 ? y2 : b[1]]);
  }
  return out;
}

export function parseSvgPath(d: string): Seg[] {
  const tokens = d.match(/[MmLlHhVvCcSsQqTtZzAa]|-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g) || [];
  const segs: Seg[] = [];
  let i = 0, cmd = '', x = 0, y = 0, sx = 0, sy = 0, lastCtrl: [number, number] | null = null, lastQ: [number, number] | null = null;
  const num = () => parseFloat(tokens[i++]);
  const isNum = () => i < tokens.length && !/^[A-Za-z]$/.test(tokens[i]);
  while (i < tokens.length) {
    if (/^[A-Za-z]$/.test(tokens[i])) cmd = tokens[i++];
    const rel = cmd === cmd.toLowerCase();
    const C = cmd.toUpperCase();
    const ox = rel ? x : 0, oy = rel ? y : 0;
    if (C === 'Z') { segs.push({ op: 'Z', pts: [] }); x = sx; y = sy; lastCtrl = lastQ = null; continue; }
    if (!isNum()) { i++; continue; }
    if (C === 'M') {
      x = ox + num(); y = oy + num(); sx = x; sy = y; segs.push({ op: 'M', pts: [x, y] });
      cmd = rel ? 'l' : 'L'; lastCtrl = lastQ = null;
    } else if (C === 'L') { x = ox + num(); y = oy + num(); segs.push({ op: 'L', pts: [x, y] }); lastCtrl = lastQ = null; }
    else if (C === 'H') { x = ox + num(); segs.push({ op: 'L', pts: [x, y] }); lastCtrl = lastQ = null; }
    else if (C === 'V') { y = oy + num(); segs.push({ op: 'L', pts: [x, y] }); lastCtrl = lastQ = null; }
    else if (C === 'C') {
      const p = [ox + num(), oy + num(), ox + num(), oy + num(), ox + num(), oy + num()];
      segs.push({ op: 'C', pts: p }); lastCtrl = [p[2], p[3]]; x = p[4]; y = p[5]; lastQ = null;
    } else if (C === 'S') {
      const c1: number[] = lastCtrl ? [2 * x - lastCtrl[0], 2 * y - lastCtrl[1]] : [x, y];
      const p: number[] = [c1[0], c1[1], ox + num(), oy + num(), ox + num(), oy + num()];
      segs.push({ op: 'C', pts: p }); lastCtrl = [p[2], p[3]]; x = p[4]; y = p[5]; lastQ = null;
    } else if (C === 'Q') {
      const p = [ox + num(), oy + num(), ox + num(), oy + num()];
      segs.push({ op: 'Q', pts: p }); lastQ = [p[0], p[1]]; x = p[2]; y = p[3]; lastCtrl = null;
    } else if (C === 'T') {
      const c1: number[] = lastQ ? [2 * x - lastQ[0], 2 * y - lastQ[1]] : [x, y];
      const p: number[] = [c1[0], c1[1], ox + num(), oy + num()];
      segs.push({ op: 'Q', pts: p }); lastQ = [p[0], p[1]]; x = p[2]; y = p[3]; lastCtrl = null;
    } else if (C === 'A') {
      const rx = num(), ry = num(), phi = num(), large = num() !== 0, sweep = num() !== 0;
      const ex = ox + num(), ey = oy + num();
      for (const c of arcToCubics(x, y, rx, ry, phi, large, sweep, ex, ey)) segs.push({ op: 'C', pts: c });
      if (rx === 0 || ry === 0 || (x === ex && y === ey)) segs.push({ op: 'L', pts: [ex, ey] });
      x = ex; y = ey; lastCtrl = lastQ = null;
    } else { i++; }
  }
  return segs;
}

/** One <a:path> (in EMU of a w×h box) for each SVG path string. */
export function pathXml(datas: string[], w: number, h: number, k: number, opts: { fill: boolean; stroke: boolean }): string {
  const emu = (v: number) => Math.round(v * EMU_PER_PX * k);
  const W = Math.max(1, emu(w)), H = Math.max(1, emu(h));
  const pt = (x: number, y: number) => `<a:pt x="${emu(x)}" y="${emu(y)}"/>`;
  const out: string[] = [];
  for (const d of datas) {
    const segs = parseSvgPath(d);
    if (!segs.length) continue;
    let body = '';
    for (const s of segs) {
      const p = s.pts;
      if (s.op === 'M') body += `<a:moveTo>${pt(p[0], p[1])}</a:moveTo>`;
      else if (s.op === 'L') body += `<a:lnTo>${pt(p[0], p[1])}</a:lnTo>`;
      else if (s.op === 'C') body += `<a:cubicBezTo>${pt(p[0], p[1])}${pt(p[2], p[3])}${pt(p[4], p[5])}</a:cubicBezTo>`;
      else if (s.op === 'Q') body += `<a:quadBezTo>${pt(p[0], p[1])}${pt(p[2], p[3])}</a:quadBezTo>`;
      else body += '<a:close/>';
    }
    out.push(`<a:path w="${W}" h="${H}"${opts.fill ? '' : ' fill="none"'}${opts.stroke ? '' : ' stroke="0"'}>${body}</a:path>`);
  }
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>${out.join('')}</a:pathLst></a:custGeom>`;
}

// ---------------------------------------------------------------------------
// Paints
// ---------------------------------------------------------------------------

export interface Stop { position: number; color: { r: number; g: number; b: number; a: number } }

/**
 * Figma linear gradient (gradientTransform maps the unit box into gradient
 * space, where the gradient runs (0,0.5)→(1,0.5)) → PowerPoint lin with
 * scaled="0": angle in real space, 0..1 spanning the box's projection.
 */
export function linearGradXml(gt: Matrix, stops: Stop[], w: number, h: number, alpha: number): string {
  const inv = invert(gt);
  const P = (u: number, v: number) => [(inv[0][0] * u + inv[0][1] * v + inv[0][2]) * w, (inv[1][0] * u + inv[1][1] * v + inv[1][2]) * h];
  const [x0, y0] = P(0, 0.5), [x1, y1] = P(1, 0.5);
  let dx = x1 - x0, dy = y1 - y0;
  const len = Math.hypot(dx, dy) || 1;
  dx /= len; dy /= len;
  const ang = ((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360;
  const proj = (x: number, y: number) => (x - w / 2) * dx + (y - h / 2) * dy;
  const corners = [proj(0, 0), proj(w, 0), proj(0, h), proj(w, h)];
  const lo = Math.min(...corners), hi = Math.max(...corners), span = hi - lo || 1;
  const gs = stops.map((s) => {
    const x = x0 + (x1 - x0) * s.position, y = y0 + (y1 - y0) * s.position;
    const pos = Math.max(0, Math.min(1, (proj(x, y) - lo) / span));
    return { pos, color: s.color };
  });
  return `<a:gradFill rotWithShape="1">${gsLst(gs, alpha)}<a:lin ang="${Math.round(ang * 60000) % 21600000}" scaled="0"/></a:gradFill>`;
}

/** Figma radial gradient → PowerPoint path="circle" (stop 1 at the farthest corner, as imported). */
export function radialGradXml(gt: Matrix, stops: Stop[], w: number, h: number, alpha: number): string {
  const inv = invert(gt);
  const P = (u: number, v: number) => [(inv[0][0] * u + inv[0][1] * v + inv[0][2]), (inv[1][0] * u + inv[1][1] * v + inv[1][2])];
  const [cxn, cyn] = P(0.5, 0.5);
  const [ex, ey] = P(1, 0.5);
  const rFigma = Math.hypot((ex - cxn) * w, (ey - cyn) * h);
  const cx = cxn * w, cy = cyn * h;
  const rPpt = Math.max(Math.hypot(cx, cy), Math.hypot(w - cx, cy), Math.hypot(cx, h - cy), Math.hypot(w - cx, h - cy)) || 1;
  const gs = stops.map((s) => ({ pos: Math.max(0, Math.min(1, (s.position * rFigma) / rPpt)), color: s.color }));
  const f = (v: number) => Math.round(Math.max(0, Math.min(1, v)) * 100000);
  return `<a:gradFill rotWithShape="1">${gsLst(gs, alpha)}<a:path path="circle"><a:fillToRect l="${f(cxn)}" t="${f(cyn)}" r="${f(1 - cxn)}" b="${f(1 - cyn)}"/></a:path></a:gradFill>`;
}

function gsLst(gs: Array<{ pos: number; color: Stop['color'] }>, alpha: number): string {
  const sorted = gs.slice().sort((a, b) => a.pos - b.pos);
  return `<a:gsLst>${sorted.map((g) => `<a:gs pos="${Math.round(g.pos * 100000)}">${srgb(g.color, g.color.a * alpha)}</a:gs>`).join('')}</a:gsLst>`;
}

// ---------------------------------------------------------------------------
// Package
// ---------------------------------------------------------------------------

export interface SlidePart { xml: string; rels: Array<{ id: string; type: string; target: string }> }

export const REL = {
  slide: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
  layout: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
  master: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
};

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export function slideXml(spTree: string, bg?: string): string {
  const bgXml = bg ? `<p:bg><p:bgPr>${bg}<a:effectLst/></p:bgPr></p:bg>` : '';
  return `${XML}<p:sld ${NS}><p:cSld>${bgXml}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${spTree}</p:spTree></p:cSld>` +
    `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

/** PowerPoint keeps the slide size within 1–56 inches. */
export const MAX_SLIDE_EMU = 51206400;
export const MIN_SLIDE_EMU = 914400;

export async function buildPptx(opts: {
  widthPx: number; heightPx: number; k: number;
  slides: SlidePart[]; media: Map<string, Uint8Array>; title?: string;
}): Promise<Uint8Array> {
  const parts: Array<{ name: string; data: Uint8Array | string }> = [];
  const zip = { file: (name: string, data: Uint8Array | string) => { parts.push({ name, data }); } };
  const cx = Math.max(MIN_SLIDE_EMU, Math.min(MAX_SLIDE_EMU, Math.round(opts.widthPx * EMU_PER_PX * opts.k)));
  const cy = Math.max(MIN_SLIDE_EMU, Math.min(MAX_SLIDE_EMU, Math.round(opts.heightPx * EMU_PER_PX * opts.k)));
  const n = opts.slides.length;
  const exts = new Set<string>();
  for (const name of opts.media.keys()) exts.add(name.split('.').pop()!.toLowerCase());
  const mime: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp' };

  zip.file('[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    [...exts].filter((e) => mime[e]).map((e) => `<Default Extension="${e}" ContentType="${mime[e]}"/>`).join('') +
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>` +
    `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>` +
    `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>` +
    `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
    `<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>` +
    `<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>` +
    `<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>` +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
    opts.slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('') +
    `</Types>`);

  zip.file('_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
  zip.file('docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(opts.title || 'Figma export')}</dc:title></cp:coreProperties>`);
  zip.file('docProps/app.xml', `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>PPTX ⇄ Figma</Application><Slides>${n}</Slides></Properties>`);

  zip.file('ppt/presentation.xml', `${XML}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    `<p:sldIdLst>${opts.slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 10}"/>`).join('')}</p:sldIdLst>` +
    `<p:sldSz cx="${cx}" cy="${cy}"/><p:notesSz cx="6858000" cy="9144000"/>` +
    `<p:defaultTextStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${REL.master}" Target="slideMasters/slideMaster1.xml"/>` +
    `<Relationship Id="rId2" Type="${REL.theme}" Target="theme/theme1.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>` +
    `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>` +
    `<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>` +
    opts.slides.map((_, i) => `<Relationship Id="rId${i + 10}" Type="${REL.slide}" Target="slides/slide${i + 1}.xml"/>`).join('') + `</Relationships>`);
  zip.file('ppt/presProps.xml', `${XML}<p:presentationPr ${NS}/>`);
  zip.file('ppt/viewProps.xml', `${XML}<p:viewPr ${NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`);
  zip.file('ppt/tableStyles.xml', `${XML}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`);
  zip.file('ppt/theme/theme1.xml', THEME);

  const emptyTree = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>`;
  zip.file('ppt/slideMasters/slideMaster1.xml', `${XML}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${emptyTree}</p:cSld>` +
    `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
    `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
    `<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
    `<p:bodyStyle><a:lvl1pPr><a:defRPr sz="2800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:bodyStyle>` +
    `<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${REL.layout}" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL.theme}" Target="../theme/theme1.xml"/></Relationships>`);
  zip.file('ppt/slideLayouts/slideLayout1.xml', `${XML}<p:sldLayout ${NS} type="blank" preserve="1"><p:cSld name="Blank">${emptyTree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL.master}" Target="../slideMasters/slideMaster1.xml"/></Relationships>`);

  opts.slides.forEach((s, i) => {
    zip.file(`ppt/slides/slide${i + 1}.xml`, s.xml);
    const rels = [{ id: 'rId1', type: REL.layout, target: '../slideLayouts/slideLayout1.xml' }, ...s.rels];
    zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"/>`).join('') + `</Relationships>`);
  });
  for (const [name, bytes] of opts.media) zip.file(`ppt/media/${name}`, bytes);

  return zipStore(parts);
}

const THEME = `${XML}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>` +
  `<a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>` +
  `<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>` +
  `<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>` +
  `<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
  `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
  `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>` +
  `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
