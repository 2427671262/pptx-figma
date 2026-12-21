/**
 * P0 fidelity assertions — transparency, corner radii, shadows/glow — on
 * synthetic OOXML (no fixture, runs anywhere). Usage: tsx test/harness/check-p0.ts
 *
 * The XML snippets are what PowerPoint itself writes (see make-p0-fixture.ps1,
 * which also produces PowerPoint ground-truth renders on Windows).
 */
import './figma-mock'; // installs globalThis.figma — MUST be first
import { parseXML, parseFillProperties, parseLineProperties, getElementByLocalName } from '../../src/parser/xmlUtils';
import { parseCornerAdj, parseShapeEffects } from '../../src/parser/visuals';
import { parseSlide } from '../../src/parser/slideParser';
import { effectsToFigma, linearGradientTransform, cornerRadiiPx } from '../../src/converters/visualUtils';
import { createSlideFrame } from '../../src/converters/slideConverter';
import { ConversionContext, PPTXShapeElement, PPTXTextElement, PPTXImageElement, PPTXTheme } from '../../src/types/pptx';
import { resetFigma } from './figma-mock';
import { serializeNode, SceneNode } from './serialize';

let failures = 0;
function check(cond: boolean, msg: string) {
  console.log(`${cond ? '✓' : '✗'} ${msg}`);
  if (!cond) failures++;
}
const near = (a: number | undefined, b: number, eps = 1e-3) => a !== undefined && Math.abs(a - b) <= eps;

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const el = (xml: string, name: string) => getElementByLocalName(parseXML(`<root ${NS}>${xml}</root>`), name)!;

// ---------------------------------------------------------------- transparency
{
  const f = parseFillProperties(el('<p:spPr><a:solidFill><a:srgbClr val="E61E1E"><a:alpha val="50000"/></a:srgbClr></a:solidFill></p:spPr>', 'spPr'));
  check(f?.type === 'solid' && f.color === '#E61E1E' && near(f.opacity, 0.5), 'solid fill alpha 50000 → opacity 0.5');

  const m = parseFillProperties(el('<p:spPr><a:solidFill><a:schemeClr val="accent1"><a:alpha val="80000"/><a:alphaMod val="50000"/></a:schemeClr></a:solidFill></p:spPr>', 'spPr'));
  check(near(m?.opacity, 0.4), 'scheme color alpha × alphaMod → 0.4');

  const g = parseFillProperties(el(
    '<p:spPr><a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="1E50E6"><a:alpha val="0"/></a:srgbClr></a:gs>' +
    '<a:gs pos="0"><a:srgbClr val="1E50E6"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill></p:spPr>', 'spPr'));
  check(g?.type === 'gradient' && g.gradientStops?.length === 2, 'gradient keeps every stop');
  check(near(g?.gradientStops?.[0].position, 0) && near(g?.gradientStops?.[1].opacity, 0), 'gradient stops sorted, per-stop alpha kept');
  check(near(g?.gradientAngle, 45) && g?.gradientScaled === true, 'lin ang 2700000 → 45°, scaled');

  const ln = parseLineProperties(el('<a:ln w="127000"><a:solidFill><a:srgbClr val="0078C8"><a:alpha val="40000"/></a:srgbClr></a:solidFill></a:ln>', 'ln'));
  check(near(ln?.width, 10) && near(ln?.opacity, 0.4), 'line width 127000 EMU → 10px, alpha → 0.4');

  const sc = parseFillProperties(el('<p:spPr><a:solidFill><a:scrgbClr r="0" g="0" b="0"><a:alpha val="60000"/></a:scrgbClr></a:solidFill></p:spPr>', 'spPr'));
  check(sc?.color === '#000000' && near(sc?.opacity, 0.6), 'scrgbClr parsed with alpha');

  // Linear gradient transform: angle 90° (top → bottom) handles at (0.5,0) → (0.5,1).
  const t = linearGradientTransform(90, 200, 100, true);
  const inv = (x: number, y: number) => {
    const [[a, b, c], [d, e, f]] = t as any; const det = a * e - b * d;
    const ia = e / det, ib = -b / det, ic = (b * f - c * e) / det, id = -d / det, ie = a / det, iff = (c * d - a * f) / det;
    return [ia * x + ib * y + ic, id * x + ie * y + iff];
  };
  const [sx, sy] = inv(0, 0.5); const [ex, ey] = inv(1, 0.5);
  check(near(sx, 0.5) && near(sy, 0) && near(ex, 0.5) && near(ey, 1), 'gradient 90° handles: (0.5,0) → (0.5,1)');
}

// ---------------------------------------------------------------- corners
{
  const geo = (prst: string, av = '') => el(`<a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom>`, 'prstGeom');
  const def = parseCornerAdj(geo('roundRect'));
  check(near(def?.topLeft, 0.16667) && near(cornerRadiiPx(def!, 220, 120).topLeft, 20), 'roundRect default adj 16667 → 20px on 220×120');
  const pill = parseCornerAdj(geo('roundRect', '<a:gd name="adj" fmla="val 50000"/>'));
  check(near(cornerRadiiPx(pill!, 260, 80).bottomRight, 40), 'roundRect adj 50000 → pill (r = h/2)');
  const one = parseCornerAdj(geo('round1Rect'));
  check(near(one?.topRight, 0.16667) && one?.topLeft === 0 && one?.bottomLeft === 0, 'round1Rect rounds top-right only');
  const oneFlip = parseCornerAdj(geo('round1Rect'), true, false);
  check(near(oneFlip?.topLeft, 0.16667) && oneFlip?.topRight === 0, 'round1Rect + flipH rounds top-left');
  const same = parseCornerAdj(geo('round2SameRect', '<a:gd name="adj1" fmla="val 30000"/><a:gd name="adj2" fmla="val 10000"/>'));
  check(near(same?.topLeft, 0.3) && near(same?.topRight, 0.3) && near(same?.bottomLeft, 0.1), 'round2SameRect: top 30%, bottom 10%');
  const diag = parseCornerAdj(geo('round2DiagRect', '<a:gd name="adj1" fmla="val 25000"/><a:gd name="adj2" fmla="val 0"/>'));
  check(near(diag?.topLeft, 0.25) && near(diag?.bottomRight, 0.25) && diag?.topRight === 0, 'round2DiagRect: tl + br');
  check(parseCornerAdj(geo('rect')) === undefined, 'rect has no radius');
}

// ---------------------------------------------------------------- effects
const theme: PPTXTheme = {
  name: 'T',
  colors: new Map([['accent1', '#4472C4'], ['dk1', '#000000'], ['lt1', '#FFFFFF']]),
  fonts: {},
  effectStyles: [
    el('<a:effectStyle><a:effectLst/></a:effectStyle>', 'effectStyle'),
    el('<a:effectStyle><a:effectLst/></a:effectStyle>', 'effectStyle'),
    el('<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0">' +
      '<a:schemeClr val="phClr"><a:alpha val="63000"/></a:schemeClr></a:outerShdw></a:effectLst></a:effectStyle>', 'effectStyle'),
  ],
};
{
  const sp = el('<p:sp><p:spPr><a:effectLst><a:outerShdw blurRad="127000" dist="101600" dir="5400000" rotWithShape="0">' +
    '<a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr></p:sp>', 'sp');
  const fx = parseShapeEffects(getElementByLocalName(sp, 'spPr'), sp, theme);
  const s0 = fx?.[0] as any;
  check(s0?.type === 'outerShadow' && near(s0.blurRadius, 10) && near(s0.distance, 8) && near(s0.direction, 90) && near(s0.opacity, 0.6),
    'outerShdw: blur 10, dist 8, dir 90°, alpha 0.6');
  const f = effectsToFigma(fx, 180, 120)[0] as any;
  check(f.type === 'DROP_SHADOW' && near(f.offset.x, 0) && near(f.offset.y, 8) && near(f.radius, 10 * 2 / 3) && near(f.color.a, 0.6),
    'DROP_SHADOW offset (0,8), radius = blurRad × 2/3 (PowerPoint σ ≈ blurRad/3)');
  check(f.showShadowBehindNode === true, 'shadow shows behind semi-transparent fills (as in PowerPoint)');

  const ref = el('<p:sp><p:spPr/><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>' +
    '<a:effectRef idx="3"><a:srgbClr val="FF0000"/></a:effectRef><a:fontRef idx="minor"/></p:style></p:sp>', 'sp');
  const rf = parseShapeEffects(getElementByLocalName(ref, 'spPr'), ref, theme)?.[0] as any;
  check(rf?.type === 'outerShadow' && rf.color === '#FF0000' && near(rf.opacity, 0.63) && near(rf.distance, 1.5),
    'effectRef idx 3 → theme effect style 3, phClr bound to the ref color');

  const explicitNone = el('<p:sp><p:spPr><a:effectLst/></p:spPr><p:style><a:effectRef idx="3"><a:srgbClr val="FF0000"/></a:effectRef></p:style></p:sp>', 'sp');
  check(parseShapeEffects(getElementByLocalName(explicitNone, 'spPr'), explicitNone, theme) === undefined,
    'explicit empty <a:effectLst/> overrides effectRef');

  const inner = effectsToFigma([{ type: 'innerShadow', color: '#000000', opacity: 0.6, blurRadius: 10, distance: 5.657, direction: 45 }], 100, 100)[0] as any;
  check(inner.type === 'INNER_SHADOW' && near(inner.offset.x, -4) && near(inner.offset.y, -4),
    'innerShdw dir 45° → INNER_SHADOW offset (-4,-4) (PowerPoint shades the edges it points to)');

  const glow = effectsToFigma([{ type: 'glow', color: '#FFDC00', opacity: 0.7, radius: 12 }], 100, 100)[0] as any;
  check(glow.type === 'DROP_SHADOW' && near(glow.spread, 6) && near(glow.radius, 4) && near(glow.offset.x, 0),
    'glow rad 12 → spread 6, radius 4, no offset');

  const sized = effectsToFigma([{ type: 'outerShadow', color: '#000000', opacity: 0.5, blurRadius: 6, distance: 0, direction: 0, scaleX: 1.1, scaleY: 1.1, align: 'b' }], 180, 120)[0] as any;
  check(near(sized.spread, 7.5) && near(sized.offset.y, -6), 'shadow size 110% anchored bottom → spread 7.5, shifted up 6');
}

// ---------------------------------------------------------------- end to end
async function e2e() {
  const slideXml = `<p:sld ${NS}><p:cSld><p:spTree>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="NoLine"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2794000" cy="1524000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
      <a:solidFill><a:srgbClr val="466EC8"><a:alpha val="50000"/></a:srgbClr></a:solidFill><a:ln w="19050"><a:noFill/></a:ln>
      <a:effectLst><a:outerShdw blurRad="127000" dist="101600" dir="5400000"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr>
      <p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>
      <a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="0" y="2540000"/><a:ext cx="5080000" cy="1016000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="4000"><a:solidFill><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>
      <a:effectLst><a:outerShdw blurRad="50800" dist="53881" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst></a:rPr>
      <a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld></p:sld>`;
  const ctx: ConversionContext = { slideWidth: 960, slideHeight: 540, theme, mediaFiles: new Map(), relationships: new Map() };
  const slide = parseSlide(slideXml, 0, ctx);
  const shape = slide.elements.find((e) => e.name === 'NoLine') as PPTXShapeElement;
  check(!!shape && shape.stroke === undefined, 'explicit <a:ln><a:noFill/> wins over the theme lnRef (no phantom border)');
  check(near(shape?.fill?.opacity, 0.5) && near(shape?.cornerAdj?.topLeft, 0.16667), 'shape keeps fill alpha and default radius');
  const txt = slide.elements.find((e) => e.name === 'Text') as PPTXTextElement;
  check(near(txt?.paragraphs[0].runs[0].opacity, 0.5) && txt?.paragraphs[0].runs[0].effects?.length === 1, 'text run alpha and text shadow parsed');

  resetFigma();
  const frame = await createSlideFrame({ ...slide, width: 960, height: 540 }, 960, 540,
    { separateFrames: false, preserveNames: true, organizeLayers: false, autoLayout: false } as any, 0);
  const root = serializeNode(frame as any);
  const find = (n: SceneNode, name: string): SceneNode | undefined =>
    n.name === name ? n : n.children.map((c) => find(c, name)).find(Boolean);
  const rect = find(root, 'NoLine');
  check(!!rect && near(rect.cornerRadius, 20) && rect.strokes.length === 0, 'Figma rect: radius 20, no stroke');
  check(near(rect?.fills[0]?.opacity, 0.5) && rect?.effects?.[0]?.type === 'DROP_SHADOW', 'Figma rect: fill opacity 0.5 + drop shadow');
  const t = find(root, 'Text');
  check(near(t?.runs?.[0]?.opacity, 0.5) && t?.effects?.[0]?.type === 'DROP_SHADOW', 'Figma text: run opacity 0.5 + text shadow');

  // Pictures: alphaModFix, rounded frame, ellipse crop
  const pic = { type: 'image', x: 0, y: 0, width: 200, height: 100, imageData: new Uint8Array([137, 80, 78, 71]), mimeType: 'image/png',
    opacity: 0.5, cornerAdj: { topLeft: 0.2, topRight: 0.2, bottomRight: 0.2, bottomLeft: 0.2 }, name: 'Pic' } as PPTXImageElement;
  resetFigma();
  const f2 = await createSlideFrame({ index: 0, width: 960, height: 540, elements: [pic] }, 960, 540,
    { separateFrames: false, preserveNames: true, organizeLayers: false, autoLayout: false } as any, 0);
  const p = find(serializeNode(f2 as any), 'Pic');
  check(near(p?.cornerRadius, 20) && p?.fills[0]?.type === 'IMAGE' && near(p?.fills[0]?.opacity, 0.5),
    'Figma picture: radius 20 (20% of 100px), image paint opacity 0.5');
}

e2e().then(() => {
  console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll P0 checks passed');
  process.exit(failures ? 1 : 0);
}).catch((e) => { console.error(e); process.exit(1); });
