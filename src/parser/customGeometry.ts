/**
 * DrawingML custom geometry (<a:custGeom>) → normalized path commands.
 *
 * Output coordinates are fractions of the shape box (0..1), so group scaling,
 * which only rescales x/y/width/height, keeps the outline correct. The
 * converter multiplies by the final width/height when it builds the Figma vector.
 *
 * Supported: guide formulas (gdLst / avLst, all ECMA-376 operators), moveTo,
 * lnTo, cubicBezTo, quadBezTo, arcTo (converted to cubic Béziers), close, and
 * per-path fill="none" / stroke="0".
 */
import { ParsedElement, getChildByLocalName, getChildren, getAttribute } from './xmlUtils';

export type PathOp =
  | { op: 'M' | 'L'; pts: [number, number] }
  | { op: 'C'; pts: [number, number, number, number, number, number] }
  | { op: 'Q'; pts: [number, number, number, number] }
  | { op: 'Z'; pts: [] };

export interface CustomPath {
  ops: PathOp[];
  /** false when the path has fill="none". */
  filled: boolean;
  /** false when the path has stroke="0". */
  stroked: boolean;
}

const ANGLE_UNIT = 60000; // 1/60000 degree
const toRad = (a: number) => (a / ANGLE_UNIT) * Math.PI / 180;

function localName(name: string): string {
  return name.includes(':') ? name.split(':')[1] : name;
}

/** Built-in shape guide values for a shape of w × h (EMU). */
function builtInGuides(w: number, h: number): Map<string, number> {
  const ss = Math.min(w, h);
  const ls = Math.max(w, h);
  const g = new Map<string, number>([
    ['w', w], ['h', h], ['l', 0], ['t', 0], ['r', w], ['b', h],
    ['hc', w / 2], ['vc', h / 2], ['ss', ss], ['ls', ls],
    ['cd2', 10800000], ['cd4', 5400000], ['cd8', 2700000], ['3cd4', 16200000], ['3cd8', 8100000],
    ['5cd8', 13500000], ['7cd8', 18900000],
  ]);
  for (const n of [2, 3, 4, 5, 6, 8, 10, 12, 16, 24, 32]) {
    g.set(`wd${n}`, w / n);
    g.set(`hd${n}`, h / n);
    g.set(`ssd${n}`, ss / n);
  }
  g.set('ls', ls);
  return g;
}

function evalFormula(fmla: string, guides: Map<string, number>): number {
  const [op, ...args] = fmla.trim().split(/\s+/);
  const v = (i: number): number => {
    const a = args[i];
    if (a === undefined) return 0;
    if (guides.has(a)) return guides.get(a)!;
    const n = Number(a);
    return Number.isFinite(n) ? n : 0;
  };
  switch (op) {
    case 'val': return v(0);
    case '*/': return v(2) === 0 ? 0 : (v(0) * v(1)) / v(2);
    case '+-': return v(0) + v(1) - v(2);
    case '+/': return v(2) === 0 ? 0 : (v(0) + v(1)) / v(2);
    case '?:': return v(0) > 0 ? v(1) : v(2);
    case 'abs': return Math.abs(v(0));
    case 'at2': return (Math.atan2(v(1), v(0)) * 180 / Math.PI) * ANGLE_UNIT;
    case 'cat2': return v(0) * Math.cos(Math.atan2(v(2), v(1)));
    case 'sat2': return v(0) * Math.sin(Math.atan2(v(2), v(1)));
    case 'cos': return v(0) * Math.cos(toRad(v(1)));
    case 'sin': return v(0) * Math.sin(toRad(v(1)));
    case 'tan': return v(0) * Math.tan(toRad(v(1)));
    case 'max': return Math.max(v(0), v(1));
    case 'min': return Math.min(v(0), v(1));
    case 'mod': return Math.sqrt(v(0) * v(0) + v(1) * v(1) + v(2) * v(2));
    case 'pin': return Math.min(Math.max(v(1), v(0)), v(2));
    case 'sqrt': return Math.sqrt(Math.max(0, v(0)));
    default: return 0;
  }
}

function readGuides(list: ParsedElement | null, guides: Map<string, number>): void {
  if (!list) return;
  for (const { name, element } of getChildren(list)) {
    if (localName(name) !== 'gd') continue;
    const gdName = getAttribute(element, 'name');
    const fmla = getAttribute(element, 'fmla');
    if (gdName && fmla) guides.set(gdName, evalFormula(fmla, guides));
  }
}

function num(v: string | null | undefined, guides: Map<string, number>): number {
  if (v === null || v === undefined) return 0;
  if (guides.has(v)) return guides.get(v)!;
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
}

/** Convert a DrawingML visual angle on an ellipse to its parametric angle. */
function parametric(angle: number, wR: number, hR: number): number {
  return Math.atan2(wR * Math.sin(angle), hR * Math.cos(angle));
}

/**
 * Parse <a:custGeom>. `wEmu`/`hEmu` are the shape's own extents (guide space).
 * Returns paths in box fractions, with flips applied.
 */
export function parseCustomGeometry(
  custGeom: ParsedElement,
  wEmu: number,
  hEmu: number,
  flipH = false,
  flipV = false,
): CustomPath[] {
  const guides = builtInGuides(wEmu, hEmu);
  readGuides(getChildByLocalName(custGeom, 'avLst'), guides);
  readGuides(getChildByLocalName(custGeom, 'gdLst'), guides);

  const pathLst = getChildByLocalName(custGeom, 'pathLst');
  if (!pathLst) return [];

  const out: CustomPath[] = [];
  for (const { name, element: pathEl } of getChildren(pathLst)) {
    if (localName(name) !== 'path') continue;
    // Path coordinate space: its own w/h if given, else the shape's EMU extents.
    const pw = Number(getAttribute(pathEl, 'w')) || wEmu || 1;
    const ph = Number(getAttribute(pathEl, 'h')) || hEmu || 1;
    const nx = (x: number) => { const f = x / pw; return flipH ? 1 - f : f; };
    const ny = (y: number) => { const f = y / ph; return flipV ? 1 - f : f; };

    const ops: PathOp[] = [];
    let cx = 0; // current point in path units
    let cy = 0;
    let startX = 0;
    let startY = 0;

    const pt = (el: ParsedElement): [number, number] =>
      [num(getAttribute(el, 'x'), guides), num(getAttribute(el, 'y'), guides)];
    const ptsOf = (el: ParsedElement): Array<[number, number]> =>
      getChildren(el).filter((c) => localName(c.name) === 'pt').map((c) => pt(c.element));

    for (const { name: cmdName, element: cmd } of getChildren(pathEl)) {
      switch (localName(cmdName)) {
        case 'moveTo': {
          const [p] = ptsOf(cmd);
          if (!p) break;
          [cx, cy] = p; startX = cx; startY = cy;
          ops.push({ op: 'M', pts: [nx(cx), ny(cy)] });
          break;
        }
        case 'lnTo': {
          const [p] = ptsOf(cmd);
          if (!p) break;
          [cx, cy] = p;
          ops.push({ op: 'L', pts: [nx(cx), ny(cy)] });
          break;
        }
        case 'cubicBezTo': {
          const p = ptsOf(cmd);
          if (p.length < 3) break;
          ops.push({ op: 'C', pts: [nx(p[0][0]), ny(p[0][1]), nx(p[1][0]), ny(p[1][1]), nx(p[2][0]), ny(p[2][1])] });
          [cx, cy] = p[2];
          break;
        }
        case 'quadBezTo': {
          const p = ptsOf(cmd);
          if (p.length < 2) break;
          ops.push({ op: 'Q', pts: [nx(p[0][0]), ny(p[0][1]), nx(p[1][0]), ny(p[1][1])] });
          [cx, cy] = p[1];
          break;
        }
        case 'arcTo': {
          const wR = num(getAttribute(cmd, 'wR'), guides);
          const hR = num(getAttribute(cmd, 'hR'), guides);
          const stAng = toRad(num(getAttribute(cmd, 'stAng'), guides));
          const swAng = toRad(num(getAttribute(cmd, 'swAng'), guides));
          if (wR === 0 || hR === 0 || swAng === 0) break;
          // The current point lies on the ellipse at the start angle.
          const t0 = parametric(stAng, wR, hR);
          const ecx = cx - wR * Math.cos(t0);
          const ecy = cy - hR * Math.sin(t0);
          let t1 = parametric(stAng + swAng, wR, hR);
          // Keep the sweep direction and size of the visual sweep.
          const full = Math.abs(swAng) >= 2 * Math.PI - 1e-9;
          if (full) t1 = t0 + Math.sign(swAng) * 2 * Math.PI;
          else if (swAng > 0) { while (t1 <= t0) t1 += 2 * Math.PI; while (t1 - t0 > 2 * Math.PI) t1 -= 2 * Math.PI; }
          else { while (t1 >= t0) t1 -= 2 * Math.PI; while (t0 - t1 > 2 * Math.PI) t1 += 2 * Math.PI; }
          const segments = Math.max(1, Math.ceil(Math.abs(t1 - t0) / (Math.PI / 2)));
          const step = (t1 - t0) / segments;
          const k = (4 / 3) * Math.tan(step / 4);
          let a = t0;
          for (let s = 0; s < segments; s++) {
            const b = a + step;
            const x0 = ecx + wR * Math.cos(a), y0 = ecy + hR * Math.sin(a);
            const x3 = ecx + wR * Math.cos(b), y3 = ecy + hR * Math.sin(b);
            const x1 = x0 - k * wR * Math.sin(a), y1 = y0 + k * hR * Math.cos(a);
            const x2 = x3 + k * wR * Math.sin(b), y2 = y3 - k * hR * Math.cos(b);
            ops.push({ op: 'C', pts: [nx(x1), ny(y1), nx(x2), ny(y2), nx(x3), ny(y3)] });
            a = b;
          }
          cx = ecx + wR * Math.cos(t1);
          cy = ecy + hR * Math.sin(t1);
          break;
        }
        case 'close':
          ops.push({ op: 'Z', pts: [] });
          cx = startX; cy = startY;
          break;
        default:
          break;
      }
    }
    if (ops.length === 0) continue;
    // A path must start with a move.
    if (ops[0].op !== 'M') ops.unshift({ op: 'M', pts: [nx(0), ny(0)] });
    out.push({
      ops,
      filled: getAttribute(pathEl, 'fill') !== 'none',
      stroked: getAttribute(pathEl, 'stroke') !== '0' && getAttribute(pathEl, 'stroke') !== 'false',
    });
  }
  return out;
}

/** Build SVG/Figma path data for normalized paths scaled to w × h px. */
export function pathsToData(paths: CustomPath[], w: number, h: number): string {
  const r = (v: number) => Math.round(v * 1000) / 1000;
  const parts: string[] = [];
  for (const p of paths) {
    for (const o of p.ops) {
      if (o.op === 'Z') { parts.push('Z'); continue; }
      const coords: number[] = [];
      for (let i = 0; i < o.pts.length; i += 2) coords.push(r(o.pts[i] * w), r(o.pts[i + 1] * h));
      parts.push(`${o.op} ${coords.join(' ')}`);
    }
  }
  return parts.join(' ');
}
