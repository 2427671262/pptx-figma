/**
 * Figma → PPTX (pure part): every mapping must be the inverse of the import
 * side, and the package we write must read back through our own parser.
 */
import { writeFileSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';
import { decompose, xfrmXml, linearGradXml, radialGradXml, pathXml, slideXml, buildPptx, parseSvgPath, Matrix, EMU_PER_PX } from '../../src/export/ooxml';
import { linearGradientTransform, radialGradientTransform } from '../../src/converters/visualUtils';
import { parsePPTX } from '../../src/parser/pptxParser';

let failed = 0;
const ok = (cond: boolean, msg: string) => { console.log(`${cond ? '✓' : '✗'} ${msg}`); if (!cond) failed++; };
const near = (a: number, b: number, eps = 1e-3) => Math.abs(a - b) <= eps;

// Same matrix applyPptTransform builds for (box, rot, flipH, flipV).
function pptMatrix(x: number, y: number, w: number, h: number, rot: number, fh: boolean, fv: boolean): Matrix {
  const r = (rot * Math.PI) / 180, cos = Math.cos(r), sin = Math.sin(r);
  const fx = fh ? -1 : 1, fy = fv ? -1 : 1;
  const a = cos * fx, b = -sin * fy, c = sin * fx, d = cos * fy;
  const cx = x + w / 2, cy = y + h / 2;
  return [[a, b, cx - a * w / 2 - b * h / 2], [c, d, cy - c * w / 2 - d * h / 2]];
}
const same = (m: Matrix, n: Matrix) => m.every((row, i) => row.every((v, j) => near(v, n[i][j])));

// 1. Transform decomposition round-trips (flipV comes back as flipH + 180°, which is the same matrix).
for (const [rot, fh, fv] of [[0, false, false], [30, false, false], [270, false, false], [0, true, false], [45, true, false], [0, false, true], [120, true, true], [200, false, true]] as const) {
  const m = pptMatrix(100, 50, 80, 40, rot, fh, fv);
  const b = decompose(m, 80, 40);
  const back = pptMatrix(b.x, b.y, b.w, b.h, b.rot, b.flipH, b.flipV);
  ok(same(m, back), `transform rot=${rot} flipH=${fh} flipV=${fv} → rot=${b.rot.toFixed(1)} flipH=${b.flipH}, box (${b.x.toFixed(1)},${b.y.toFixed(1)})`);
}

// 2. Linear gradient: angle and stop positions survive PPT → Figma → PPT (scaled="0").
for (const [ang, w, h] of [[0, 200, 100], [90, 200, 100], [45, 300, 100], [135, 100, 250], [200, 120, 120]] as const) {
  const gt = linearGradientTransform(ang, w, h, false) as unknown as Matrix;
  const xml = linearGradXml(gt, [{ position: 0, color: { r: 1, g: 0, b: 0, a: 1 } }, { position: 0.4, color: { r: 0, g: 0, b: 1, a: 0.5 } }, { position: 1, color: { r: 0, g: 1, b: 0, a: 1 } }], w, h, 1);
  const outAng = +/ang="(\d+)"/.exec(xml)![1] / 60000;
  const pos = [...xml.matchAll(/pos="(\d+)"/g)].map((m) => +m[1] / 100000);
  ok(near(((outAng - ang) % 360 + 360) % 360, 0, 0.02) && near(pos[0], 0, 1e-3) && near(pos[1], 0.4, 2e-3) && near(pos[2], 1, 1e-3) && /<a:alpha val="50000"\/>/.test(xml),
    `linear gradient ${ang}° on ${w}×${h} → ${outAng.toFixed(2)}°, stops ${pos.map((p) => p.toFixed(3)).join('/')}`);
}

// 3. Radial gradient centre and farthest-corner radius survive.
{
  const gt = radialGradientTransform({ x: 0.3, y: 0.6 }, 200, 100) as unknown as Matrix;
  const xml = radialGradXml(gt, [{ position: 0, color: { r: 1, g: 1, b: 1, a: 1 } }, { position: 1, color: { r: 0, g: 0, b: 0, a: 1 } }], 200, 100, 1);
  const m = /l="(\d+)" t="(\d+)"/.exec(xml)!;
  const pos = [...xml.matchAll(/pos="(\d+)"/g)].map((x) => +x[1]);
  ok(near(+m[1], 30000, 2) && near(+m[2], 60000, 2) && pos[1] === 100000, `radial gradient centre (${m[1]}, ${m[2]}), last stop ${pos[1]}`);
}

// 3b. SVG arcs become cubic curves that stay on the ellipse.
{
  const segs = parseSvgPath('M 100 50 A 50 50 0 1 1 0 50 A 50 50 0 1 1 100 50 Z').filter((x) => x.op === 'C');
  const bez = (p0: number[], c: number[], t: number) => {
    const u = 1 - t;
    return [u ** 3 * p0[0] + 3 * u * u * t * c[0] + 3 * u * t * t * c[2] + t ** 3 * c[4], u ** 3 * p0[1] + 3 * u * u * t * c[1] + 3 * u * t * t * c[3] + t ** 3 * c[5]];
  };
  let worst = 0, cur = [100, 50];
  for (const sg of segs) {
    for (const t of [0.25, 0.5, 0.75, 1]) { const q = bez(cur, sg.pts, t); worst = Math.max(worst, Math.abs(Math.hypot(q[0] - 50, q[1] - 50) - 50)); }
    cur = [sg.pts[4], sg.pts[5]];
  }
  ok(segs.length === 4 && worst < 0.02 && near(cur[0], 100) && near(cur[1], 50), `two half-circle arcs → ${segs.length} cubics, off the circle by at most ${worst.toFixed(4)} px`);
  const sweep = parseSvgPath('M 0 0 A 10 20 0 0 1 10 20').filter((x) => x.op === 'C');
  ok(sweep.length === 1 && near(sweep[0].pts[4], 10) && near(sweep[0].pts[5], 20), 'quarter elliptical arc → one cubic ending on the target point');
}

// 4. A package built from these parts reads back through our own importer.
(async () => {
  const k = 1;
  const rect = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(decompose(pptMatrix(100, 80, 300, 160, 0, false, false), 300, 160), k)}` +
    `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 12500"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="FF8800"><a:alpha val="60000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln>` +
    `<a:effectLst><a:outerShdw blurRad="190500" dist="76200" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr></p:sp>`;
  const tri = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Arrow"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(decompose(pptMatrix(500, 100, 60, 40, 90, true, false), 60, 40), k)}` +
    `${pathXml(['M 0 0 L 60 20 L 0 40 Z'], 60, 40, k, { fill: true, stroke: false })}<a:solidFill><a:srgbClr val="0055FF"/></a:solidFill></p:spPr></p:sp>`;
  const text = `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml({ x: 100, y: 300, w: 400, h: 40, rot: 0, flipH: false, flipV: false }, k)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2400" b="0" spc="100" cap="all"><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:latin typeface="Poppins SemiBold"/></a:rPr><a:t>Hello &amp; welcome</a:t></a:r></a:p></p:txBody></p:sp>`;
  const data = await buildPptx({ widthPx: 960, heightPx: 540, k, slides: [{ xml: slideXml(rect + tri + text, '<a:solidFill><a:srgbClr val="F4F4F4"/></a:solidFill>'), rels: [] }], media: new Map() });
  writeFileSync(process.env.EXPORT_OUT || join(tmpdir(), 'pptx-figma-export-check.pptx'), data);
  const r = await parsePPTX(data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer);
  ok(r.slides.length === 1 && near(r.slideWidth ?? (r as any).width ?? 960, 960, 0.5), `package reads back: ${r.slides.length} slide, ${(r as any).slideWidth ?? (r as any).width}px wide`);
  const els = r.slides[0].elements as any[];
  const card = els.find((e) => e.name === 'Card'), arrow = els.find((e) => e.name === 'Arrow'), title = els.find((e) => e.name === 'Title');
  ok(!!card && near(card.x, 100, 0.01) && near(card.width, 300, 0.01) && near(card.fill?.opacity ?? 0, 0.6, 1e-3) && card.effects?.[0]?.type === 'outerShadow' && near(card.effects[0].blurRadius, 15, 0.01),
    `card: x=${card?.x} w=${card?.width} fill α=${card?.fill?.opacity} shadow blur=${card?.effects?.[0]?.blurRadius}pt`);
  ok(!!arrow && near(arrow.rotation ?? 0, 90, 0.01) && !!arrow.flipH, `freeform arrow keeps rot=${arrow?.rotation} flipH=${arrow?.flipH}`);
  const run = title?.paragraphs?.[0]?.runs?.[0];
  ok(run?.text === 'Hello & welcome' && run?.fontSize === 24 && run?.letterSpacing === 1 && run?.cap === 'all', `text run: "${run?.text}" ${run?.fontSize}pt spc=${run?.letterSpacing} cap=${run?.cap}`);
  ok(EMU_PER_PX === 12700, '1 px = 1 pt = 12700 EMU');
  if (failed) { console.error(`${failed} check(s) failed`); process.exit(1); }
  console.log('All export checks passed');
})();
