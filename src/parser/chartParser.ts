import { ConversionContext, PPTXChartElement, PPTXChartSeries, PPTXChartTextStyle, PPTXChartDataLabels, PPTXChartAxis, PPTXFill, emuToPixels } from '../types/pptx';
import {
  ParsedElement,
  parseXML,
  getChildByLocalName,
  getChildrenByLocalName,
  getElementByLocalName,
  getAttribute,
  getAttributeAsNumber,
  getTextContent,
  parseColor,
  parseColorAlpha,
  parseFillProperties,
  resolveThemeFont,
} from './xmlUtils';

type Position = { x: number; y: number; width: number; height: number };

/** Maps a DrawingML chart element local name to our chartType. */
const NATIVE_CHART_TAGS: Record<string, PPTXChartElement['chartType']> = {
  lineChart: 'line',
  pieChart: 'pie',
  doughnutChart: 'doughnut',
  areaChart: 'area',
};

/**
 * Parse a chart part (chartN.xml / chartExN.xml) into a structured
 * PPTXChartElement. Supported types (column/bar/line/pie/doughnut/area) carry
 * full series data; everything else returns chartType 'unsupported' with a
 * label so the converter can render a clear placeholder.
 */
export function parseChart(
  chartXml: string,
  position: Position,
  context: ConversionContext,
  name?: string,
): PPTXChartElement {
  const base: PPTXChartElement = {
    type: 'chart',
    ...position,
    name,
    chartType: 'unsupported',
    categories: [],
    series: [],
  };

  let doc: ParsedElement;
  try {
    doc = parseXML(chartXml);
  } catch {
    return base;
  }

  // chartEx (funnel/treemap/waterfall/etc.) uses a different schema we don't
  // render natively — surface a labelled placeholder.
  const plotAreaRegion = getElementByLocalName(doc, 'plotAreaRegion');
  if (plotAreaRegion) {
    const series = getElementByLocalName(plotAreaRegion, 'series');
    const layoutId = series ? getAttribute(series, 'layoutId') : null;
    base.unsupportedLabel = layoutId || 'Chart';
    base.title = extractChartTitle(doc);
    return base;
  }

  const themeColors = context.theme?.colors;
  const plotArea = getElementByLocalName(doc, 'plotArea');
  if (!plotArea) return base;

  // Find the plotted chart node (first recognized type wins).
  let chartTypeTag: string | null = null;
  let chartNode: ParsedElement | null = null;
  for (const tag of ['barChart', 'lineChart', 'pieChart', 'doughnutChart', 'areaChart',
    'scatterChart', 'radarChart', 'bubbleChart', 'ofPieChart', 'stockChart']) {
    const node = getChildByLocalName(plotArea, tag);
    if (node) { chartTypeTag = tag; chartNode = node; break; }
  }
  if (!chartNode || !chartTypeTag) return base;

  base.title = extractChartTitle(doc);

  // Resolve chartType.
  if (chartTypeTag === 'barChart') {
    const barDir = getChildByLocalName(chartNode, 'barDir');
    const dir = barDir ? getAttribute(barDir, 'val') : 'col';
    base.chartType = dir === 'bar' ? 'bar' : 'column';
  } else if (NATIVE_CHART_TAGS[chartTypeTag]) {
    base.chartType = NATIVE_CHART_TAGS[chartTypeTag];
  } else {
    // Recognized container but not natively rendered (scatter/radar/bubble/...).
    base.chartType = 'unsupported';
    base.unsupportedLabel = chartTypeTag.replace(/Chart$/, '');
  }

  // Stacked grouping (bar/area/line).
  const grouping = getChildByLocalName(chartNode, 'grouping');
  const groupingVal = grouping ? getAttribute(grouping, 'val') : null;
  base.stacked = groupingVal === 'stacked' || groupingVal === 'percentStacked';

  // Doughnut hole size.
  if (base.chartType === 'doughnut') {
    const hole = getChildByLocalName(chartNode, 'holeSize');
    base.holeSize = hole ? getAttributeAsNumber(hole, 'val', 50) : 50;
  }

  // Parse series.
  const serElements = getChildrenByLocalName(chartNode, 'ser');
  let categories: string[] = [];
  for (const ser of serElements) {
    const series: PPTXChartSeries = { values: [] };

    // Series name: ser > tx > strRef > strCache > pt > v  (or ser > tx > v).
    const tx = getChildByLocalName(ser, 'tx');
    if (tx) {
      const txPts = parseCachePoints(tx);
      if (txPts.length) series.name = txPts[0];
      else series.name = getTextContent(getChildByLocalName(tx, 'v') || tx) || undefined;
    }

    // Series fill: ser > spPr (solid or gradient).
    const spPr = getChildByLocalName(ser, 'spPr');
    if (spPr) {
      const solidFill = getChildByLocalName(spPr, 'solidFill');
      if (solidFill) series.color = parseColor(solidFill, themeColors);
      const fill = parseFillProperties(spPr, themeColors);
      if (fill) series.fill = fill as PPTXFill;
    }
    // Per-point fills (c:dPt).
    for (const dPt of getChildrenByLocalName(ser, 'dPt')) {
      const idxEl = getChildByLocalName(dPt, 'idx');
      const pSpPr = getChildByLocalName(dPt, 'spPr');
      const fill = pSpPr ? parseFillProperties(pSpPr, themeColors) : undefined;
      if (idxEl && fill) (series.pointFills ||= {})[getAttributeAsNumber(idxEl, 'val', 0)] = fill as PPTXFill;
    }
    const dLbls = getChildByLocalName(ser, 'dLbls') || getChildByLocalName(chartNode, 'dLbls');
    if (dLbls) series.dataLabels = parseDataLabels(dLbls, context);

    // Values: ser > val > (numRef|numLit) > numCache > pt.
    const valEl = getChildByLocalName(ser, 'val');
    if (valEl) {
      const fc = getElementByLocalName(valEl, 'formatCode');
      if (fc) series.formatCode = getTextContent(fc) || undefined;
      series.values = parseCachePoints(valEl).map((v) => {
        const n = parseFloat(v);
        return isFinite(n) ? n : 0;
      });
    }

    // Categories come from the first series that defines them.
    if (categories.length === 0) {
      const catEl = getChildByLocalName(ser, 'cat');
      if (catEl) categories = parseCachePoints(catEl);
    }

    base.series.push(series);
  }

  // Default category labels when none are provided.
  if (categories.length === 0 && base.series.length > 0) {
    const n = Math.max(...base.series.map((s) => s.values.length), 0);
    categories = Array.from({ length: n }, (_, i) => String(i + 1));
  }
  base.categories = categories;

  // Look: backgrounds, plot layout, bar spacing, axes, default text.
  const chartSpPr = findChartSpaceSpPr(doc);
  if (chartSpPr) base.chartFill = parseFillProperties(chartSpPr, themeColors) as PPTXFill | undefined;
  const plotSpPr = getChildByLocalName(plotArea, 'spPr');
  if (plotSpPr) base.plotFill = parseFillProperties(plotSpPr, themeColors) as PPTXFill | undefined;
  const ml = getElementByLocalName(getChildByLocalName(plotArea, 'layout') || {}, 'manualLayout');
  if (ml) {
    const num = (n: string) => floatAttr(getChildByLocalName(ml, n));
    const box = { x: num('x'), y: num('y'), w: num('w'), h: num('h') };
    if ([box.x, box.y, box.w, box.h].every((v) => isFinite(v))) base.plotLayout = box;
  }
  const gap = getChildByLocalName(chartNode, 'gapWidth');
  if (gap) base.gapWidth = getAttributeAsNumber(gap, 'val', 150);
  const overlap = getChildByLocalName(chartNode, 'overlap');
  if (overlap) base.overlap = getAttributeAsNumber(overlap, 'val', 0);
  const catAx = getChildByLocalName(plotArea, 'catAx') || getChildByLocalName(plotArea, 'dateAx');
  if (catAx) base.catAxis = parseAxis(catAx, context);
  const valAx = getChildByLocalName(plotArea, 'valAx');
  if (valAx) base.valAxis = parseAxis(valAx, context);
  const chartSpaceTx = findChartSpaceTxPr(doc);
  if (chartSpaceTx) base.textStyle = parseTxPrStyle(chartSpaceTx, context);
  base.legend = !!getElementByLocalName(doc, 'legend');

  return base;
}

/** Float attribute (getAttributeAsNumber truncates "3.5E-4" / "0.3" style values). */
function floatAttr(el: ParsedElement | null, name = 'val', def = NaN): number {
  const v = el ? getAttribute(el, name) : null;
  const n = v === null || v === undefined ? NaN : parseFloat(v);
  return isFinite(n) ? n : def;
}

/** The chartSpace's own spPr (a direct child of c:chartSpace, not of the plot area). */
function findChartSpaceSpPr(doc: ParsedElement): ParsedElement | null {
  const cs = getElementByLocalName(doc, 'chartSpace');
  return cs ? getChildByLocalName(cs, 'spPr') : null;
}

function findChartSpaceTxPr(doc: ParsedElement): ParsedElement | null {
  const cs = getElementByLocalName(doc, 'chartSpace');
  return cs ? getChildByLocalName(cs, 'txPr') : null;
}

/** First paragraph's defRPr of a c:txPr. */
function parseTxPrStyle(txPr: ParsedElement, context: ConversionContext): PPTXChartTextStyle | undefined {
  const p = getChildByLocalName(txPr, 'p');
  const pPr = p ? getChildByLocalName(p, 'pPr') : null;
  const rPr = pPr ? getChildByLocalName(pPr, 'defRPr') : null;
  if (!rPr) return undefined;
  const style: PPTXChartTextStyle = {};
  const sz = getAttributeAsNumber(rPr, 'sz', 0);
  if (sz > 0) style.fontSize = sz / 100;
  const b = getAttribute(rPr, 'b');
  if (b === '1') style.bold = true; else if (b === '0') style.bold = false;
  const solid = getChildByLocalName(rPr, 'solidFill');
  if (solid) style.color = parseColor(solid, context.theme?.colors);
  const latin = getChildByLocalName(rPr, 'latin');
  if (latin) style.fontFamily = resolveThemeFont(getAttribute(latin, 'typeface'), context.theme?.fonts);
  return style;
}

function parseDataLabels(dLbls: ParsedElement, context: ConversionContext): PPTXChartDataLabels {
  const flag = (el: ParsedElement, n: string) => { const e = getChildByLocalName(el, n); return e ? getAttribute(e, 'val') === '1' : undefined; };
  const out: PPTXChartDataLabels = { showValue: !!flag(dLbls, 'showVal') };
  const tx = getChildByLocalName(dLbls, 'txPr');
  if (tx) out.style = parseTxPrStyle(tx, context);
  const nf = getChildByLocalName(dLbls, 'numFmt');
  if (nf && getAttribute(nf, 'sourceLinked') !== '1') out.numFmt = getAttribute(nf, 'formatCode') || undefined;
  const pos = getChildByLocalName(dLbls, 'dLblPos');
  if (pos) out.position = getAttribute(pos, 'val') || undefined;
  for (const d of getChildrenByLocalName(dLbls, 'dLbl')) {
    const idxEl = getChildByLocalName(d, 'idx');
    if (!idxEl) continue;
    const idx = getAttributeAsNumber(idxEl, 'val', 0);
    const pt: { show?: boolean; style?: PPTXChartTextStyle; dx?: number; dy?: number } = {};
    const del = getChildByLocalName(d, 'delete');
    if (del && getAttribute(del, 'val') === '1') pt.show = false;
    else { const sv = flag(d, 'showVal'); if (sv !== undefined) pt.show = sv; }
    const ptx = getChildByLocalName(d, 'txPr');
    if (ptx) pt.style = parseTxPrStyle(ptx, context);
    const ml = getElementByLocalName(getChildByLocalName(d, 'layout') || {}, 'manualLayout');
    if (ml) {
      const x = getChildByLocalName(ml, 'x'), y = getChildByLocalName(ml, 'y');
      if (x) pt.dx = floatAttr(x, 'val', 0);
      if (y) pt.dy = floatAttr(y, 'val', 0);
    }
    (out.points ||= {})[idx] = pt;
  }
  return out;
}

function parseAxis(ax: ParsedElement, context: ConversionContext): PPTXChartAxis {
  const themeColors = context.theme?.colors;
  const del = getChildByLocalName(ax, 'delete');
  const axis: PPTXChartAxis = { deleted: !!del && getAttribute(del, 'val') === '1' };
  const scaling = getChildByLocalName(ax, 'scaling');
  if (scaling) {
    const mn = getChildByLocalName(scaling, 'min');
    const mx = getChildByLocalName(scaling, 'max');
    if (mn) axis.min = floatAttr(mn, 'val', 0);
    if (mx) axis.max = floatAttr(mx, 'val', 0);
  }
  const lineOf = (spPr: ParsedElement | null, fallback?: { color: string; width: number }) => {
    if (!spPr) return fallback;
    const ln = getChildByLocalName(spPr, 'ln');
    if (!ln) return fallback;
    if (getChildByLocalName(ln, 'noFill') !== null) return undefined;
    const solid = getChildByLocalName(ln, 'solidFill');
    const color = solid ? parseColor(solid, themeColors) : undefined;
    const w = getAttributeAsNumber(ln, 'w', 9525);
    return color ? { color, width: emuToPixels(w), opacity: solid ? parseColorAlpha(solid) : 1 } : fallback;
  };
  const grid = getChildByLocalName(ax, 'majorGridlines');
  if (grid) axis.gridlines = lineOf(getChildByLocalName(grid, 'spPr'), { color: '#D9D9D9', width: 0.75 });
  axis.line = lineOf(getChildByLocalName(ax, 'spPr'), undefined);
  const nf = getChildByLocalName(ax, 'numFmt');
  if (nf) axis.numFmt = getAttribute(nf, 'formatCode') || undefined;
  const tx = getChildByLocalName(ax, 'txPr');
  if (tx) axis.style = parseTxPrStyle(tx, context);
  return axis;
}

/**
 * Extract ordered cache point values from a wrapper element that contains a
 * <c:strRef>/<c:numRef> (or literal) with a <c:strCache>/<c:numCache>. Points
 * are placed at their idx so gaps become empty strings.
 */
function parseCachePoints(wrapper: ParsedElement): string[] {
  // Look for a cache element anywhere beneath the wrapper.
  const cache =
    getElementByLocalName(wrapper, 'numCache') ||
    getElementByLocalName(wrapper, 'strCache') ||
    getElementByLocalName(wrapper, 'numLit') ||
    getElementByLocalName(wrapper, 'strLit');
  if (!cache) return [];

  const ptCountEl = getChildByLocalName(cache, 'ptCount');
  const ptCount = ptCountEl ? getAttributeAsNumber(ptCountEl, 'val', 0) : 0;
  const pts = getChildrenByLocalName(cache, 'pt');

  const out: string[] = new Array(ptCount).fill('');
  for (const pt of pts) {
    const idx = getAttributeAsNumber(pt, 'idx', -1);
    const vEl = getChildByLocalName(pt, 'v');
    const v = vEl ? getTextContent(vEl) : '';
    if (idx >= 0) {
      if (idx >= out.length) out.length = idx + 1;
      out[idx] = v;
    } else {
      out.push(v);
    }
  }
  return out;
}

/** Pull the chart title text from <c:chart><c:title> (rich text runs). */
function extractChartTitle(doc: ParsedElement): string | undefined {
  const title = getElementByLocalName(doc, 'title');
  if (!title) return undefined;
  const tx = getChildByLocalName(title, 'tx');
  const root = tx || title;
  const runs = collectLocalName(root, 't');
  const text = runs.map((r) => getTextContent(r)).join('').trim();
  return text || undefined;
}

/** Collect all descendant elements with the given local name (depth-first). */
function collectLocalName(element: ParsedElement, localName: string): ParsedElement[] {
  const result: ParsedElement[] = [];
  if (!element || typeof element !== 'object') return result;
  for (const key of Object.keys(element)) {
    if (key.startsWith('@_') || key === '#text') continue;
    const value = (element as Record<string, unknown>)[key];
    const items = Array.isArray(value) ? value : [value];
    for (const item of items) {
      if (item && typeof item === 'object') {
        if (key === localName || key.endsWith(`:${localName}`)) result.push(item as ParsedElement);
        result.push(...collectLocalName(item as ParsedElement, localName));
      } else if ((key === localName || key.endsWith(`:${localName}`)) && item !== undefined) {
        // Leaf text node stored directly (e.g. <a:t>text</a:t> parsed to string).
        result.push({ '#text': item } as ParsedElement);
      }
    }
  }
  return result;
}
