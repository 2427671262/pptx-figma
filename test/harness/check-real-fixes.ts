/**
 * Regression checks for the fixes found on a real customer deck (2026-12-20):
 *  ① layout/master decorations (groups, pictures) and showMasterSp
 *  ② shape-level <a:lstStyle> (alignment, size, bold, color, font) + tri-state b/i
 *     + weight-in-name typefaces ("Poppins SemiBold") resolved to Figma fonts
 *  ③ custom geometry (custGeom) incl. arcTo, and document order of children
 *     (z-order, <a:br>, path commands)
 *  ④ picture srcRect crop → CROP image paint that stretches like PowerPoint
 * Synthetic OOXML only; runs anywhere. Usage: tsx test/harness/check-real-fixes.ts
 */
import './figma-mock'; // installs globalThis.figma — MUST be first
import { parseXML, getElementByLocalName, getChildren } from '../../src/parser/xmlUtils';
import { parseSlide } from '../../src/parser/slideParser';
import { parseSlideLayout, parseSlideMaster } from '../../src/parser/layoutParser';
import { parseCustomGeometry, pathsToData } from '../../src/parser/customGeometry';
import { splitTypeface, resolveWithIndex, parseStyleName, resetLoadedFonts, fontSubstitutions, requestedFont } from '../../src/converters/fontResolver';
import { resetIssues, issues } from '../../src/converters/issues';
import { cropTransform, convertImageElement, fitSvgToBox } from '../../src/converters/imageConverter';
import { readImageSize, downscaleTarget } from '../../src/parser/imageSize';
import { convertShapeElement } from '../../src/converters/shapeConverter';
import { convertTextElement } from '../../src/converters/textConverter';
import { extractEmfBitmap } from '../../src/parser/emf';
import { ConversionContext, PPTXShapeElement, PPTXTextElement, PPTXImageElement, PPTXTheme } from '../../src/types/pptx';

let failures = 0;
function check(cond: boolean, msg: string) {
  console.log(`${cond ? '✓' : '✗'} ${msg}`);
  if (!cond) failures++;
}
let vectorCheck: Promise<void> = Promise.resolve();
const near = (a: number | undefined, b: number, eps = 1e-3) => a !== undefined && Math.abs(a - b) <= eps;

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const theme: PPTXTheme = { name: 'T', colors: new Map([['tx1', '#000000'], ['lt1', '#FFFFFF']]), fonts: { minorFont: 'Calibri', majorFont: 'Calibri Light' } };
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
const rect = (id: number, name: string, color: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill></p:spPr></p:sp>`;
const pic = (id: number, name: string, extra = '') =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  `<p:blipFill><a:blip r:embed="rId1"/>${extra}<a:stretch/></p:blipFill>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

// ---------------------------------------------------------------- ① layout/master decorations
{
  const layoutXml = `<p:sldLayout ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="BgGroup"/><p:cNvGrpSpPr/><p:nvPr userDrawn="1"/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/></a:xfrm></p:grpSpPr>` +
    rect(4, 'Dark', '000024') + `</p:grpSp>` + pic(5, 'LayoutPic') +
    `<p:sp><p:nvSpPr><p:cNvPr id="6" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm></p:spPr></p:sp>` +
    `</p:spTree></p:cSld></p:sldLayout>`;
  const media = new Map([['../media/image1.png', PNG]]);
  const layout = parseSlideLayout(layoutXml, new Map([['rId1', '../media/image1.png']]), media, theme);
  check(layout.elements.some((e) => e.type === 'group' && e.name === 'BgGroup'), 'layout group decoration is kept (was dropped)');
  check(layout.elements.some((e) => e.type === 'image' && e.name === 'LayoutPic'), 'layout picture without userDrawn is kept');
  check(!layout.elements.some((e) => e.name === 'Title 1') && layout.placeholders.length === 1, 'layout placeholders are definitions, not drawn');

  const masterXml = `<p:sldMaster ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    rect(2, 'MasterBand', 'FF0000') + `</p:spTree></p:cSld></p:sldMaster>`;
  const master = parseSlideMaster(masterXml, theme);
  check(master.elements?.length === 1 && master.elements[0].name === 'MasterBand', 'master decorations parsed');

  const slideXml = (attr: string) => `<p:sld ${NS}${attr}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>`;
  const ctx: ConversionContext = { slideWidth: 100, slideHeight: 100, theme, mediaFiles: media, relationships: new Map(), layout, master };
  const shown = parseSlide(slideXml(''), 0, ctx).elements.map((e) => e.name);
  check(shown[0] === 'MasterBand' && shown.includes('BgGroup'), 'slide draws master graphics, then layout graphics');
  const hidden = parseSlide(slideXml(' showMasterSp="0"'), 0, ctx).elements;
  check(hidden.length === 0, 'slide "Hide background graphics" hides master and layout graphics');
  const noMaster = parseSlide(slideXml(''), 0, { ...ctx, layout: { ...layout, showMasterSp: false } }).elements.map((e) => e.name);
  check(!noMaster.includes('MasterBand') && noMaster.includes('BgGroup'), 'layout showMasterSp="0" hides only master graphics');
}

// ---------------------------------------------------------------- ② text box list style
{
  const slideXml = `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle><a:defPPr><a:defRPr sz="1800"/></a:defPPr>` +
    `<a:lvl1pPr algn="ctr"><a:defRPr sz="8000" b="1"><a:solidFill><a:srgbClr val="6EDCFB"/></a:solidFill><a:latin typeface="Poppins"/></a:defRPr></a:lvl1pPr></a:lstStyle>` +
    `<a:p><a:r><a:rPr lang="en-US" sz="5600"/><a:t>214mn</a:t></a:r><a:br><a:rPr/></a:br><a:r><a:rPr b="0"/><a:t>Population</a:t></a:r></a:p>` +
    `</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
  const ctx: ConversionContext = { slideWidth: 100, slideHeight: 100, theme, mediaFiles: new Map(), relationships: new Map() };
  // A box without <a:noFill/> parses as a shape carrying text; either way the paragraphs are the same.
  const box = parseSlide(slideXml, 0, ctx).elements[0] as PPTXTextElement & PPTXShapeElement;
  const paras = box.paragraphs ?? box.text!;
  const [r1, r2] = paras[0].runs;
  check(paras[0].alignment === 'center', 'lstStyle lvl1pPr algn="ctr" → centered');
  check(r1.fontSize === 56 && r1.fontWeight === 'bold' && r1.color === '#6EDCFB' && r1.fontFamily === 'Poppins', 'run inherits bold, color and font from lstStyle; own size wins');
  check(r2.fontWeight === 'normal' && r2.fontSize === 80, 'explicit b="0" overrides lstStyle bold; size inherited');
  check(r1.text === '214mn\n', '<a:br> lands between its runs (document order)');
}

// ---------------------------------------------------------------- fonts
{
  check(JSON.stringify(splitTypeface('Poppins SemiBold')) === JSON.stringify({ base: 'Poppins', weight: 600, italic: false }), 'split "Poppins SemiBold" → Poppins 600');
  check(splitTypeface('Poppins ExtraBold Italic').weight === 800 && splitTypeface('Poppins ExtraBold Italic').italic, 'split "Poppins ExtraBold Italic"');
  check(splitTypeface('Calibri').base === 'Calibri' && splitTypeface('Calibri').weight === undefined, 'plain family unchanged');
  const index = new Map([
    ['Poppins', ['Regular', 'Medium', 'SemiBold', 'Bold', 'ExtraBold', 'Italic', 'Bold Italic', 'ExtraBold Italic']],
    ['Inter', ['Regular', 'Semi Bold', 'Bold']],
    ['Calibri Light', ['Regular']],
  ]);
  const r = (f: string, b: boolean, i: boolean) => JSON.stringify(resolveWithIndex(f, b, i, index));
  check(r('Poppins SemiBold', false, false) === '{"family":"Poppins","style":"SemiBold"}', '"Poppins SemiBold" → Poppins / SemiBold');
  check(r('Poppins Medium', true, false) === '{"family":"Poppins","style":"Bold"}', '"Poppins Medium" + b=1 → Poppins / Bold');
  check(r('Poppins ExtraBold', false, true) === '{"family":"Poppins","style":"ExtraBold Italic"}', '"Poppins ExtraBold" + i=1 → ExtraBold Italic');
  check(r('Calibri Light', false, false) === '{"family":"Calibri Light","style":"Regular"}', 'existing family is used as written');
  check(r('Inter', true, false) === '{"family":"Inter","style":"Bold"}' && r('Nope Sans', false, false) === undefined, 'exact family; unknown family → no match (caller falls back)');
  check(parseStyleName('Semi Bold Italic').weight === 600 && parseStyleName('Semi Bold Italic').italic, 'style name "Semi Bold Italic" → 600 italic');
  // Figma lists Arial Narrow as styles of "Arial", ahead of "Regular" (seen in the real app).
  const arial = new Map([['Arial', ['Black', 'Bold', 'Bold Italic', 'Italic', 'Narrow', 'Narrow Bold', 'Narrow Bold Italic', 'Narrow Italic', 'Regular']]]);
  check(resolveWithIndex('Arial', false, false, arial)?.style === 'Regular', 'plain Arial is "Regular", not "Narrow"');
  check(resolveWithIndex('Arial', false, true, arial)?.style === 'Italic' && resolveWithIndex('Arial', true, true, arial)?.style === 'Bold Italic', 'Arial italic / bold italic keep the normal width');
  check(resolveWithIndex('Arial Narrow', true, false, arial)?.style === 'Narrow Bold', '"Arial Narrow" bold → Arial "Narrow Bold"');
  const noto = new Map([['Noto Sans', ['Black', 'Bold', 'Condensed', 'Condensed Bold', 'ExtraCondensed', 'ExtraCondensed Thin', 'Display Bold', 'Regular', 'SemiCondensed']]]);
  check(resolveWithIndex('Noto Sans', false, false, noto)?.style === 'Regular' && resolveWithIndex('Noto Sans', true, false, noto)?.style === 'Bold', 'condensed and display styles are not picked for plain text');
  check(resolveWithIndex('Noto Sans Condensed', false, false, noto)?.style === 'Condensed', '"Noto Sans Condensed" → style "Condensed"');
  check(parseStyleName('ExtraCondensed Thin').weight === 100, '"ExtraCondensed Thin" is weight 100');
}

// ---------------------------------------------------------------- ③ custom geometry + order
{
  const geom = (paths: string) => getElementByLocalName(parseXML(`<root ${NS}><a:custGeom><a:avLst/><a:gdLst/><a:pathLst>${paths}</a:pathLst></a:custGeom></root>`), 'custGeom')!;
  const tri = parseCustomGeometry(geom(
    '<a:path w="100" h="100"><a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:lnTo><a:pt x="50" y="0"/></a:lnTo>' +
    '<a:cubicBezTo><a:pt x="60" y="10"/><a:pt x="90" y="60"/><a:pt x="100" y="100"/></a:cubicBezTo><a:lnTo><a:pt x="0" y="100"/></a:lnTo><a:close/></a:path>'), 1, 1);
  check(pathsToData(tri, 200, 100) === 'M 0 100 L 100 0 C 120 10 180 60 200 100 L 0 100 Z', 'path commands keep document order and scale to the box');
  const circle = parseCustomGeometry(geom(
    '<a:path w="100" h="100"><a:moveTo><a:pt x="100" y="50"/></a:moveTo><a:arcTo wR="50" hR="50" stAng="0" swAng="21600000"/><a:close/></a:path>'), 1, 1);
  const cs = circle[0].ops.filter((o) => o.op === 'C');
  const last = cs[cs.length - 1].pts;
  check(cs.length === 4 && near(last[4], 1) && near(last[5], 0.5), 'full-circle arcTo → 4 cubic segments ending at the start point');
  const quarter = parseCustomGeometry(geom(
    '<a:path w="100" h="100"><a:moveTo><a:pt x="100" y="50"/></a:moveTo><a:arcTo wR="50" hR="50" stAng="0" swAng="5400000"/></a:path>'), 1, 1);
  const q = quarter[0].ops[1].pts as number[];
  check(near(q[4], 0.5) && near(q[5], 1), 'quarter arcTo clockwise from 0° ends at the bottom (y down)');
  const flipped = parseCustomGeometry(geom('<a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="0"/></a:lnTo></a:path>'), 1, 1, true);
  check(pathsToData(flipped, 10, 10) === 'M 10 0 L 0 0', 'flipH mirrors the outline');
  const guided = parseCustomGeometry(getElementByLocalName(parseXML(`<root ${NS}><a:custGeom><a:gdLst><a:gd name="half" fmla="*/ w 1 2"/></a:gdLst><a:pathLst>` +
    '<a:path><a:moveTo><a:pt x="half" y="0"/></a:moveTo><a:lnTo><a:pt x="w" y="h"/></a:lnTo></a:path></a:pathLst></a:custGeom></root>'), 'custGeom')!, 400, 200);
  check(pathsToData(guided, 4, 2) === 'M 2 0 L 4 2', 'guide formulas (*/ w 1 2) and built-ins (w, h) resolve');

  const slideXml = `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    pic(2, 'Bottom') + rect(3, 'Middle', '00FF00') + pic(4, 'Top') +
    `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Freeform"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>` +
    `<a:custGeom><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>` +
    `<a:solidFill><a:srgbClr val="123456"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>` +
    `</p:spTree></p:cSld></p:sld>`;
  const ctx: ConversionContext = { slideWidth: 100, slideHeight: 100, theme, mediaFiles: new Map([['../media/image1.png', PNG]]), relationships: new Map([['rId1', '../media/image1.png']]) };
  const els = parseSlide(slideXml, 0, ctx).elements;
  check(els.map((e) => e.name).join(',') === 'Bottom,Middle,Top,Freeform', 'z-order follows the document, not element type');
  const ff = els[3] as PPTXShapeElement;
  check(ff.type === 'shape' && ff.shapeType === 'custom' && ff.customPaths?.length === 1, 'freeform with an empty text body stays a custom shape (was turned into text)');

  // <p:cNvPr hidden="1"> (slides 23/27 "矩形 20": a 75% black overlay PowerPoint does not draw)
  const hiddenXml = slideXml.replace('<p:cNvPr id="3" name="Middle"/>', '<p:cNvPr id="3" name="Middle" hidden="1"/>');
  const hEls = parseSlide(hiddenXml, 0, ctx).elements;
  check(!!hEls.find((e) => e.name === 'Middle')?.hidden && !hEls.find((e) => e.name === 'Top')?.hidden, 'cNvPr hidden="1" marks the element hidden (kept, not drawn)');

  // getChildren order on a mixed container
  const mixed = getElementByLocalName(parseXML(`<root ${NS}><p:spTree><p:pic/><p:sp/><p:pic/></p:spTree></root>`), 'spTree')!;
  check(getChildren(mixed).map((c) => c.name).join(',') === 'pic,sp,pic', 'getChildren returns document order');
}

// Figma re-bases vector paths to (0,0) and moves the node (verified in Figma on
// 2026-12-20); the converter must put the outline back at the PowerPoint position.
vectorCheck = (async () => {
  const frame = figma.createFrame();
  const el: PPTXShapeElement = {
    type: 'shape', name: 'Offset', x: 100, y: 50, width: 100, height: 100, shapeType: 'custom',
    fill: { type: 'solid', color: '#FF0000' },
    customPaths: [{ filled: true, stroked: false, ops: [
      { op: 'M', pts: [0.2, 0.3] }, { op: 'L', pts: [1, 0.3] }, { op: 'L', pts: [1, 1] }, { op: 'Z', pts: [] }] }],
  };
  const node = (await convertShapeElement(el, frame)) as any;
  check(node.type === 'VECTOR' && near(node.x, 120) && near(node.y, 80) && node.vectorPaths[0].data.startsWith('M 0 0'),
    'vector outline lands at box + path offset after Figma re-bases the path');
})();

// ---------------------------------------------------------------- ④ crop
{
  const ctx: ConversionContext = { slideWidth: 100, slideHeight: 100, theme, mediaFiles: new Map([['../media/image1.png', PNG]]), relationships: new Map([['rId1', '../media/image1.png']]) };
  const slideXml = (extra: string) => `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${pic(2, 'P', extra)}</p:spTree></p:cSld></p:sld>`;
  const img = parseSlide(slideXml('<a:srcRect l="5482" r="68652"/>'), 0, ctx).elements[0] as PPTXImageElement;
  check(near(img.crop?.l, 0.05482) && near(img.crop?.r, 0.68652) && img.crop?.t === 0, 'srcRect parsed as edge fractions');
  const t = cropTransform(img.crop);
  check(near(t[0][0], 1 - 0.05482 - 0.68652) && near(t[0][2], 0.05482) && near(t[1][1], 1) && near(t[1][2], 0), 'crop → imageTransform showing l..1-r, full height');
  const none = parseSlide(slideXml(''), 0, ctx).elements[0] as PPTXImageElement;
  check(none.crop === undefined && JSON.stringify(cropTransform(undefined)) === '[[1,0,0],[0,1,0]]', 'no srcRect → identity (whole picture stretched like PowerPoint)');
}

// ---------------------------------------------------------------- images over 4096 px
// Figma refuses them (found importing the real deck: 8 backgrounds vanished).
{
  const png = new Uint8Array(24); png.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
  png.set([0, 0, 0x20, 0x00, 0, 0, 0x09, 0x3f], 16); // 8192 × 2367
  const s = readImageSize(png);
  check(s?.format === 'png' && s.width === 8192 && s.height === 2367, 'PNG size read from IHDR');
  const jpg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0xff, 0xc0, 0, 11, 8, 0x04, 0xc0, 0x1a, 0x0a, 3, 0, 0, 0, 0, 0, 0]);
  const j = readImageSize(jpg);
  check(j?.format === 'jpeg' && j.width === 6666 && j.height === 1216, 'JPEG size read from SOF0 after APP0');
  const t = downscaleTarget(8192, 2367);
  check(t?.width === 4096 && t.height === 1184 && downscaleTarget(4096, 100) === null, 'fit within 4096 keeping aspect; 4096 itself is left alone');
  let threw = false;
  try { figma.createImage(png); } catch { threw = true; }
  check(threw, 'mock refuses images over 4096 px, like Figma');
}

// ---------------------------------------------------------------- text box layout (real deck)
// Found comparing with PowerPoint's own export: group scale must not shrink type,
// wrap="none" boxes must not wrap ("12" broke into "1/2"), insets and anchor
// place the text, lnSpc sets line height, and lstStyle gradFill colours the text.
let textCheck: Promise<void> = Promise.resolve();
{
  const theme: PPTXTheme = { colors: new Map(), fonts: { majorFont: 'Arial', minorFont: 'Arial' } } as PPTXTheme;
  const ctx: ConversionContext = { slideWidth: 1000, slideHeight: 1000, theme, mediaFiles: new Map(), relationships: new Map() };
  const sp = (body: string, lst: string, runs: string, off = '0', ext = '1270000') =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${off}" y="0"/><a:ext cx="${ext}" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody>${body}<a:lstStyle>${lst}</a:lstStyle><a:p>${runs}</a:p></p:txBody></p:sp>`;
  const wrap = (inner: string) =>
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>${inner}</p:spTree></p:cSld></p:sld>`;

  // Group scaled to 0.5: geometry halves, the 40pt font stays 40pt.
  const grp = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="635000"/></a:xfrm></p:grpSpPr>` +
    sp('<a:bodyPr/>', '', '<a:r><a:rPr sz="4000"/><a:t>TREASURY</a:t></a:r>') + `</p:grpSp>`;
  const g = parseSlide(wrap(grp), 0, ctx).elements[0] as any;
  const inner = g.children[0] as PPTXTextElement;
  check(near(inner.width, 50) && inner.paragraphs[0].runs[0].fontSize === 40, 'group scale shrinks the box, not the font (PowerPoint keeps 40pt)');

  const t = parseSlide(wrap(sp('<a:bodyPr wrap="none" lIns="0" tIns="25400" rIns="0" bIns="25400" anchor="ctr"><a:spAutoFit/></a:bodyPr>',
    '<a:lvl1pPr algn="ctr"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:defRPr sz="5000" b="1"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="7370FF"/></a:gs><a:gs pos="100000"><a:srgbClr val="D551EC"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:latin typeface="Poppins"/></a:defRPr></a:lvl1pPr>',
    '<a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r>')), 0, ctx).elements[0] as PPTXTextElement;
  const b = t.bodyProps!;
  check(b.wrap === false && b.anchor === 'middle' && b.insets.l === 0 && near(b.insets.t, 2), 'bodyPr wrap="none", anchor="ctr" and insets (EMU → pt) parsed');
  const r = t.paragraphs[0].runs[0];
  check(r.gradient?.type === 'gradient' && r.gradient.gradientStops?.length === 2 && !r.color, 'lstStyle defRPr gradFill → gradient text, no solid colour');
  check(near(t.paragraphs[0].lineSpacing, 0.9), 'lstStyle lnSpc 90% carried to the paragraph');
  const def = parseSlide(wrap(sp('<a:bodyPr/>', '', '<a:r><a:rPr/><a:t>x</a:t></a:r>')), 0, ctx).elements[0] as PPTXTextElement;
  // Real deck, slide 16: "+1,000" was split into runs "+1" "," "000" and came out as "1,0".
  const nums = parseSlide(wrap(sp('<a:bodyPr/>', '', '<a:r><a:rPr/><a:t>+1</a:t></a:r><a:r><a:rPr/><a:t>,</a:t></a:r><a:r><a:rPr/><a:t>000</a:t></a:r><a:r><a:rPr/><a:t> 2.50</a:t></a:r>')), 0, ctx).elements[0] as PPTXTextElement;
  check(nums.paragraphs[0].runs.map((x) => x.text).join('|') === '+1|,|000| 2.50', 'number-like run text is kept as written ("+1", "000", "2.50")');
  check(def.bodyProps!.wrap && near(def.bodyProps!.insets.l, 7.2) && near(def.bodyProps!.insets.t, 3.6) && def.bodyProps!.anchor === 'top', 'absent bodyPr attributes → PowerPoint defaults (7.2/3.6pt, top, wrap)');

  textCheck = (async () => {
    const frame = figma.createFrame();
    const node = await convertTextElement(t, frame) as unknown as TextNode;
    check(node.textAutoResize === 'WIDTH_AND_HEIGHT', 'wrap="none" → Figma text grows in width instead of wrapping');
    check(near(node.x + node.width / 2, t.x + t.width / 2, 0.01), 'centred no-wrap text stays centred on its box');
    check(near(node.y + node.height / 2, t.y + t.height / 2, 0.01), 'anchor="ctr" centres the text block vertically');
    const fills = (node as any).rangeFill as Array<{ value: Paint[] }>;
    check(fills.some((f) => f.value[0]?.type === 'GRADIENT_LINEAR'), 'gradient text gets a GRADIENT_LINEAR range fill');
    const lh = (node as any).rangeLineHeight as Array<{ value: LineHeight }>;
    check(lh.length === 1 && lh[0].value.unit === 'PERCENT' && near((lh[0].value as any).value, 108, 0.01), 'lnSpc 90% → 90% of Poppins single spacing (1.2) = 108%');

    const w = await convertTextElement(def, frame) as unknown as TextNode;
    check(w.textAutoResize === 'HEIGHT' && near(w.x, def.x + 7.2) && near(w.width, def.width - 14.4), 'wrapping text sits inside the 7.2pt side insets');
  })();
}

// ---------------------------------------------------------------- EMF that wraps a bitmap
// Real deck, slide 26: the centre logo is an EMF holding one EMF+ 32bpp PARGB bitmap.
{
  const w = 2, h = 1, stride = 8;
  const img = new Uint8Array(28 + stride * h);
  const iv = new DataView(img.buffer);
  iv.setUint32(0, 0xdbc01002, true); iv.setUint32(4, 1, true); // version, bitmap
  iv.setInt32(8, w, true); iv.setInt32(12, h, true); iv.setInt32(16, stride, true);
  iv.setUint32(20, 0x000e200b, true); iv.setUint32(24, 0, true); // PARGB, raw pixels
  img.set([0, 0, 255, 255, /* red */ 0, 64, 0, 128 /* half-alpha green, premultiplied */], 28);
  const recSize = 12 + img.length;
  const plus = new Uint8Array(4 + recSize);
  const pv = new DataView(plus.buffer);
  pv.setUint32(0, 0x2b464d45, true);
  pv.setUint16(4, 0x4008, true); pv.setUint16(6, 0x0501, true); pv.setUint32(8, recSize, true); pv.setUint32(12, img.length, true);
  plus.set(img, 16);
  const cSize = 12 + plus.length + ((4 - (plus.length % 4)) % 4);
  const emf = new Uint8Array(88 + cSize);
  const ev = new DataView(emf.buffer);
  ev.setUint32(0, 1, true); ev.setUint32(4, 88, true); ev.setUint32(40, 0x464d4520, true);
  ev.setUint32(88, 70, true); ev.setUint32(92, cSize, true); ev.setUint32(96, plus.length, true);
  emf.set(plus, 100);
  const png = extractEmfBitmap(emf);
  const size = png ? readImageSize(png) : null;
  check(size?.format === 'png' && size.width === 2 && size.height === 1, 'EMF+ bitmap inside an EMF → PNG of the same size');
  check(extractEmfBitmap(emf.subarray(0, 88)) === null, 'EMF without a bitmap → null (keeps the placeholder)');
}

// ---------------------------------------------------------------- rotation pivot
// Measured in Figma: the rotation setter pivots on the node origin — a 100×50
// rect at (x, y) set to rotation 90 keeps x/y and its box becomes (x, y−100, 50, 100).
// PowerPoint turns about the centre, so the converter must move the origin.
let rotCheck: Promise<void> = Promise.resolve();
{
  rotCheck = (async () => {
    const frame = figma.createFrame();
    const el = { type: 'shape', shapeType: 'rect', x: 200, y: 100, width: 100, height: 50, rotation: 90,
      fill: { type: 'solid', color: '#FF0000' } } as unknown as PPTXShapeElement;
    const n = await convertShapeElement(el, frame) as unknown as RectangleNode;
    const r = (n.rotation * Math.PI) / 180, cos = Math.cos(r), sin = Math.sin(r);
    const cx = n.x + cos * 50 + sin * 25, cy = n.y - sin * 50 + cos * 25;
    check(near(n.rotation, -90) && near(cx, 250, 1e-6) && near(cy, 125, 1e-6), 'PowerPoint rot=90° → Figma −90° with the box centre kept (origin moved)');
  })();
}


// ---------------------------------------------------------------- flips & symbols (real deck)
// Reported in Figma: arrows pointing the wrong way (leftArrow + flipH), a
// flipped group's connector lines not mirrored, "+" signs drawn as squares,
// rotated lines shifted, SVG-only logos missing.
let flipCheck: Promise<void> = Promise.resolve();
{
  const theme: PPTXTheme = { colors: new Map(), fonts: { majorFont: 'Arial', minorFont: 'Arial' } } as PPTXTheme;
  const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="red"/></svg>');
  const ctx: ConversionContext = { slideWidth: 1000, slideHeight: 1000, theme,
    mediaFiles: new Map<string, Uint8Array>([['../media/image1.png', PNG], ['../media/logo.svg', svg]]),
    relationships: new Map([['rId1', '../media/image1.png'], ['rId2', '../media/logo.svg']]) };
  const E = 12700; // EMU per pt
  const xfrm = (x: number, y: number, w: number, h: number, attrs = '') =>
    `<a:xfrm${attrs}><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
  const shape = (name: string, prst: string, x: number, y: number, w: number, h: number, attrs = '', ln = '') =>
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, w, h, attrs)}` +
    `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>${ln}</p:spPr></p:sp>`;
  const cxn = (attrs: string, x: number, y: number, w: number, h: number, prst = 'line', ends = '') =>
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="L"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(x, y, w, h, attrs)}` +
    `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="00FFFF"/></a:solidFill>${ends}</a:ln></p:spPr></p:cxnSp>`;
  const wrapS = (inner: string) =>
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree>${inner}</p:spTree></p:cSld></p:sld>`;
  const parse = (inner: string) => parseSlide(wrapS(inner), 0, ctx).elements as any[];
  const tipX = (el: any) => { // x of the vertex at mid height (the arrow's point)
    const pts = el.customPaths[0].ops.filter((o: any) => o.op !== 'Z').map((o: any) => o.pts);
    return pts.find((p: number[]) => near(p[1], 0.5, 1e-6))?.[0];
  };

  const left = parse(shape('A', 'leftArrow', 0, 0, 100, 40))[0];
  const flipped = parse(shape('A', 'leftArrow', 0, 0, 100, 40, ' flipH="1"'))[0];
  check(left.shapeType === 'custom' && near(tipX(left), 0, 1e-6), 'leftArrow is drawn with its point on the left');
  check(near(tipX(flipped), 1, 1e-6), 'leftArrow + flipH points right (slide 20 "Data Structuring" arrow)');
  const rot = parse(shape('A', 'rightArrow', 0, 0, 100, 40, ' rot="10800000" flipH="1"'))[0];
  check(near(tipX(rot), 0, 1e-6) && rot.rotation === 180, 'rightArrow rot 180° + flipH: mirrored outline, turned 180° → points right');
  const gradArrow = parse(shape('A', 'rightArrow', 0, 0, 100, 40, ' rot="10800000" flipH="1"').replace(
    '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>'))[0];
  check(gradArrow.fill?.gradientAngle === 180, 'flipH mirrors a shape\'s gradient with it (slide 25 ">200 → 1" arrow head stays bright)');
  // Slide 18 "T+0" / "Instant": a text box with no size anywhere in its chain
  // uses presentation.xml's defaultTextStyle (18 pt), not our 12 pt fallback.
  const txBox = (sz: string) => `<p:sp><p:nvSpPr><p:cNvPr id="5" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(0, 0, 50, 30)}` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="none"/><a:lstStyle/>` +
    `<a:p><a:r><a:rPr lang="en-US"${sz}/><a:t>T+0</a:t></a:r></a:p></p:txBody></p:sp>`;
  const ctxDefaults: ConversionContext = { ...ctx, presentationTextStyle: [{ fontSize: 18 }] };
  const tb = parseSlide(wrapS(txBox('')), 0, ctxDefaults).elements[0] as any;
  const tbSized = parseSlide(wrapS(txBox(' sz="1200"')), 0, ctxDefaults).elements[0] as any;
  check(tb.paragraphs?.[0]?.runs?.[0]?.fontSize === 18, 'unsized text box inherits 18 pt from the presentation default (slide 18 "T+0")');
  check(tbSized.paragraphs?.[0]?.runs?.[0]?.fontSize === 12, 'an explicit run size still wins over the presentation default');

  // Slide 25 "World's 1st": superscript; letter spacing and caps are read too.
  const sup = parseSlide(wrapS(txBox(' baseline="30000" spc="150" cap="all"')), 0, ctxDefaults).elements[0] as any;
  const r0 = sup.paragraphs[0].runs[0];
  check(r0.baseline === 30 && r0.letterSpacing === 1.5 && r0.cap === 'all', 'superscript baseline, letter spacing and caps are parsed');

  // Slide 18 bars: white-to-transparent gradient outline, not a solid white one.
  const gradLn = parse(shape('B', 'roundRect', 0, 0, 50, 150, '',
    '<a:ln w="17780"><a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="0"><a:srgbClr val="040890"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill></a:ln>'))[0];
  check(gradLn.stroke?.gradient?.type === 'gradient' && gradLn.stroke.gradient.gradientStops?.length === 2, 'gradient outlines keep their gradient (slide 18 bars)');
  const dashed = parse(shape('D', 'rect', 0, 0, 50, 50, '', '<a:ln w="25400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="sysDot"/></a:ln>'))[0];
  check(JSON.stringify(dashed.stroke?.dash) === '[1,1]', 'preset dashes are read (sysDot = 1:1 of the line width)');
  const plus = parse(shape('P', 'plus', 0, 0, 40, 40))[0];
  check(plus.shapeType === 'custom' && plus.customPaths[0].ops.length === 13, '"plus" preset is a cross, not a square (slide 25)');

  const bent = parse(cxn('', 0, 0, 100, 50, 'bentConnector3'))[0];
  check(bent.shapeType === 'custom' && !bent.customPaths[0].filled && bent.customPaths[0].ops.length === 4, 'bentConnector3 keeps its elbow as an open path');

  // Group with flipH: content mirrors inside the group box (slide 18).
  const grp = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>` +
    `<a:xfrm flipH="1"><a:off x="0" y="0"/><a:ext cx="${100 * E}" cy="${100 * E}"/><a:chOff x="0" y="0"/><a:chExt cx="${100 * E}" cy="${100 * E}"/></a:xfrm></p:grpSpPr>` +
    shape('R', 'rect', 0, 0, 20, 10) + shape('A', 'leftArrow', 30, 50, 40, 20) + cxn('', 0, 0, 50, 50) + `</p:grpSp>`;
  const g = parse(grp)[0];
  const [r, a, l] = g.children;
  check(near(r.x, 80, 1e-6), 'flipped group mirrors a child box (x 0 → 80)');
  check(near(tipX(a), 1, 1e-6), 'flipped group mirrors a child arrow outline');
  check(l.flipH === true, 'flipped group flips a child line');

  // Picture whose only source is an SVG (Alipay+ wallet logos, slide 20).
  const pic = (blip: string, attrs = '') =>
    `<p:pic><p:nvPicPr><p:cNvPr id="5" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${xfrm(10, 10, 40, 20, attrs)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  const svgPic = parse(pic('<a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/></a:ext></a:extLst></a:blip>'))[0];
  check(svgPic?.type === 'image' && svgPic.mimeType === 'image/svg+xml', 'SVG-only picture is kept (was dropped)');
  const fitted = fitSvgToBox('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="5">', 40, 20);
  check(fitted.includes('viewBox="0 0 10 5"') && fitted.includes('width="40"') && fitted.includes('preserveAspectRatio="none"'), 'SVG is stretched onto the picture box');
  const flipPic = parse(pic('<a:blip r:embed="rId1"/>', ' flipH="1"'))[0];

  // Fonts: PowerPoint emboldens "Poppins Light" itself, far narrower than Bold.
  const idx = new Map([['Poppins', ['Light', 'Regular', 'Medium', 'SemiBold', 'Bold']]]);
  check(resolveWithIndex('Poppins Light', true, false, idx)?.style === 'Medium', 'bold "Poppins Light" → Poppins Medium (not Bold, which wraps)');
  check(resolveWithIndex('Poppins Medium', true, false, idx)?.style === 'Bold', 'bold "Poppins Medium" still → Poppins Bold');

  // Fonts: Office in Chinese stores localized family names; Figma lists English ones.
  const cjk = new Map([['DengXian', ['Bold', 'Light', 'Regular']], ['Microsoft YaHei', ['Bold', 'Light', 'Regular']], ['Noto Sans SC', ['Bold', 'Regular']]]);
  check(resolveWithIndex('等线', false, false, cjk)?.family === 'DengXian', '"等线" → DengXian');
  check(resolveWithIndex('等线 Light', false, false, cjk)?.style === 'Light', '"等线 Light" → DengXian Light');
  const yahei = resolveWithIndex('微软雅黑', true, false, cjk);
  check(yahei?.family === 'Microsoft YaHei' && yahei?.style === 'Bold', 'bold "微软雅黑" → Microsoft YaHei Bold');
  check(resolveWithIndex('思源黑体 CN', false, false, cjk)?.family === 'Noto Sans SC', '"思源黑体 CN" falls back to Noto Sans SC when Source Han Sans is missing');
  check(resolveWithIndex('没有的字体', false, false, cjk) === undefined, 'an unknown localized name is still reported as missing');
  check(requestedFont('等线', true, false, cjk).family === 'DengXian' && requestedFont('没有的字体', false, false, cjk).family === '没有的字体', 'a localized name found under its English name is not reported as a substitution');

  flipCheck = (async () => {
    const frame = figma.createFrame();
    // A horizontal 100 pt line turned 90° stands on the box centre (slide 24 timeline ticks).
    const tick = { type: 'shape', shapeType: 'line', x: 0, y: 50, width: 100, height: 0, rotation: 90,
      fill: { type: 'none' }, stroke: { color: '#FFFFFF', width: 1 } } as unknown as PPTXShapeElement;
    const t = await convertShapeElement(tick, frame) as any;
    const rt = t.relativeTransform;
    // Figma paints a line node's stroke on its local -y side (here: +x), so the 1 pt line sits at x 49.5 to cover 49.5–50.5.
    check(near(t.x, 49.5, 1e-6) && near(t.y, 0, 1e-6) && near(rt[1][0], 1, 1e-6) && near(t.width, 100, 1e-6), 'line rot 90° runs from (50,0) down to (50,100), its stroke centred on its box');
    // flipH line with an arrowhead at its end: starts top-right, cap on the end vertex.
    const arrow = { type: 'shape', shapeType: 'line', x: 0, y: 0, width: 100, height: 50, flipH: true,
      fill: { type: 'none' }, stroke: { color: '#FFFFFF', width: 1, tailEnd: 'triangle' } } as unknown as PPTXShapeElement;
    const v = await convertShapeElement(arrow, frame) as any;
    check(v.type === 'VECTOR' && v.vertexCaps?.[1] === 'ARROW_EQUILATERAL' && near(v.x, 100, 1e-6) && near(v.y, 0, 1e-6), 'flipH line starts at the top-right; tailEnd becomes an arrow cap');
    // Flipped picture is mirrored as a whole, still filling its box.
    const img = await convertImageElement(flipPic as PPTXImageElement, frame) as any;
    check(img.matrix && near(img.matrix[0], -1, 1e-6) && near(img.x, 50, 1e-6) && near(img.y, 10, 1e-6), 'flipH picture is mirrored (origin at its right edge)');
    const svgNode = await convertImageElement(svgPic as PPTXImageElement, frame) as any;
    check(svgNode.type === 'FRAME' && near(svgNode.x, 10, 1e-6) && near(svgNode.width, 40, 1e-6), 'SVG picture imported as vectors at its box');
  })();
}

// ---------------------------------------------------------------- missing fonts, refused line caps (run after the others: they patch the mock)
// Real deck, slide 18: "1/2/3" ask for Poppins ExtraBold Italic; this machine only has Poppins Regular/Medium/SemiBold.
// Slides 9/10/16/18: arrow-capped lines vanished from an import; a refused cap must not drop the line.
const fallbackCheck = Promise.all([rotCheck, vectorCheck, textCheck, flipCheck]).catch(() => undefined).then(async () => {
  const f = figma as any;
  const listFonts = f.listAvailableFontsAsync;
  f.listAvailableFontsAsync = async () => ['Regular', 'Medium', 'SemiBold'].map((style) => ({ fontName: { family: 'Poppins', style } }));
  resetLoadedFonts();
  try {
    const frame = figma.createFrame();
    const el = { type: 'text', x: 10, y: 20, width: 100, height: 120, name: 'Big number', bodyProps: { wrap: true, insets: { l: 0, t: 0, r: 0, b: 0 }, anchor: 'top' },
      paragraphs: [{ alignment: 'center', runs: [{ text: '1', fontFamily: 'Poppins ExtraBold', fontSize: 98, fontWeight: 'normal', fontStyle: 'italic', color: '#7370FF' }] }] } as unknown as PPTXTextElement;
    const node = await convertTextElement(el, frame) as any;
    const m = node.relativeTransform as number[][];
    check(Math.abs(m[0][1] + Math.tan(10 * Math.PI / 180)) < 1e-6 && near(m[1][0], 0, 1e-9), 'italic run without an installed italic face → text box slanted 10°');
    const subs = fontSubstitutions();
    check(subs.some((x) => x.requested === 'Poppins ExtraBold Italic' && x.used === 'Poppins SemiBold' && x.italicLost), 'missing "Poppins ExtraBold Italic" is reported as substituted by Poppins SemiBold');
    const rot = await convertTextElement({ ...el, rotation: 90 } as PPTXTextElement, frame) as any;
    const r = rot.relativeTransform as number[][];
    check(near(r[0][0], 0, 1e-9) && near(r[1][0], 1, 1e-9) && Math.abs(r[0][0] * r[0][1] + r[1][0] * r[1][1]) > 0.1, 'a rotated slanted text box keeps its slant');
  } finally {
    f.listAvailableFontsAsync = listFonts;
    resetLoadedFonts();
  }

  const proto = Object.getPrototypeOf(figma.createVector());
  const setNet = proto.setVectorNetworkAsync;
  proto.setVectorNetworkAsync = async () => { throw new Error('refused'); };
  resetIssues();
  try {
    const frame = figma.createFrame();
    const axis = { type: 'shape', shapeType: 'line', x: 0, y: 50, width: 100, height: 0, name: 'Axis', fill: { type: 'none' }, stroke: { color: '#6EDCFB', width: 1.4, headEnd: 'triangle' } } as unknown as PPTXShapeElement;
    const n = await convertShapeElement(axis, frame) as any;
    check(n?.type === 'LINE' && near(n.width, 100, 1e-6), 'refused arrowhead → the line is still drawn');
    check(issues().some((x) => x.name === 'Axis' && /end caps/.test(x.error)), 'refused arrowhead is reported to the user');
  } finally {
    proto.setVectorNetworkAsync = setNet;
  }
});

Promise.all([rotCheck.catch((e) => check(false, `rotation check threw: ${e}`)), vectorCheck.catch((e) => check(false, `vector check threw: ${e}`)), textCheck.catch((e) => check(false, `text check threw: ${e}`)), flipCheck.catch((e) => check(false, `flip check threw: ${e}`)), fallbackCheck.catch((e) => check(false, `fallback check threw: ${e}`))]).then(() => {
  if (failures) {
    console.error(`\n${failures} check(s) failed`);
    process.exit(1);
  }
  console.log('\nAll real-deck fix checks passed');
});
