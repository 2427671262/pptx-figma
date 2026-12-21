/**
 * Table styles (ppt/tableStyles.xml). PowerPoint paints a table mostly from
 * its style: header fill, banded rows, border colour, bold/white header text.
 * A cell's own <a:tcPr> only holds what the user changed by hand.
 */
import { ParsedElement, parseXML, getElementByLocalName, getChildByLocalName, getChildrenByLocalName, getAttribute, parseColor, parseColorAlpha, parseLineProperties } from './xmlUtils';
import { PPTXStroke, TextStyleDef } from '../types/pptx';

export type TableStyles = Map<string, ParsedElement>;

export interface TableFlags {
  firstRow: boolean; lastRow: boolean; firstCol: boolean; lastCol: boolean; bandRow: boolean; bandCol: boolean;
}

/** null = explicitly none; undefined = nothing said. */
export interface CellLook {
  fill?: { color: string; opacity: number } | null;
  top?: PPTXStroke | null;
  right?: PPTXStroke | null;
  bottom?: PPTXStroke | null;
  left?: PPTXStroke | null;
  text: TextStyleDef;
}

export function parseTableStyles(xml: string | undefined): TableStyles {
  const styles: TableStyles = new Map();
  if (!xml) return styles;
  const list = getElementByLocalName(parseXML(xml), 'tblStyleLst');
  if (!list) return styles;
  for (const style of getChildrenByLocalName(list, 'tblStyle')) {
    const id = getAttribute(style, 'styleId');
    if (id) styles.set(id, style);
  }
  return styles;
}

export function parseTableFlags(tblPr: ParsedElement | null): TableFlags {
  const on = (name: string) => !!tblPr && ['1', 'true'].includes(getAttribute(tblPr, name) || '');
  return { firstRow: on('firstRow'), lastRow: on('lastRow'), firstCol: on('firstCol'), lastCol: on('lastCol'), bandRow: on('bandRow'), bandCol: on('bandCol') };
}

function lineOf(holder: ParsedElement | null, colors?: Map<string, string>): PPTXStroke | null | undefined {
  if (holder === null) return undefined;
  const ln = getChildByLocalName(holder, 'ln');
  if (ln === null) return undefined;
  return strokeOf(ln, colors);
}

/** <a:ln> → stroke; null when it says "no line". */
export function strokeOf(ln: ParsedElement, colors?: Map<string, string>): PPTXStroke | null | undefined {
  if (getChildByLocalName(ln, 'noFill') !== null) return null;
  const parsed = parseLineProperties(ln, colors);
  if (!parsed) return undefined;
  if (parsed.width <= 0) return null;
  return { color: parsed.color, width: parsed.width, opacity: parsed.opacity, dash: parsed.dash };
}

/** Fill of a <a:tcPr> or of a style part's <a:fill>. */
export function fillOf(holder: ParsedElement | null, colors?: Map<string, string>): CellLook['fill'] {
  if (holder === null) return undefined;
  if (getChildByLocalName(holder, 'noFill') !== null) return null;
  const solid = getChildByLocalName(holder, 'solidFill');
  if (solid !== null) {
    const color = parseColor(solid, colors);
    return color ? { color, opacity: parseColorAlpha(solid) } : undefined;
  }
  // A gradient cell is approximated by its first stop.
  const grad = getChildByLocalName(holder, 'gradFill');
  const gs = grad ? getChildrenByLocalName(getChildByLocalName(grad, 'gsLst') || {}, 'gs')[0] : null;
  if (gs) {
    const color = parseColor(gs, colors);
    return color ? { color, opacity: parseColorAlpha(gs) } : undefined;
  }
  return undefined;
}

/**
 * What the table style gives the cell at (row, col). Parts are applied in
 * PowerPoint's order: whole table, bands, last/first column, last/first row.
 */
export function styleCell(
  style: ParsedElement | undefined, flags: TableFlags,
  row: number, col: number, rowCount: number, colCount: number,
  colors?: Map<string, string>,
): CellLook {
  const look: CellLook = { text: {} };
  if (!style) return look;

  // [part name, rows r0..r1, cols c0..c1] for the parts this cell belongs to
  const parts: Array<[string, number, number, number, number]> = [['wholeTbl', 0, rowCount - 1, 0, colCount - 1]];
  const inHeader = flags.firstRow && row === 0;
  const inFooter = flags.lastRow && row === rowCount - 1;
  const inFirstCol = flags.firstCol && col === 0;
  const inLastCol = flags.lastCol && col === colCount - 1;
  if (flags.bandRow && !inHeader && !inFooter) {
    const band = (row - (flags.firstRow ? 1 : 0)) % 2 === 0 ? 'band1H' : 'band2H';
    parts.push([band, row, row, 0, colCount - 1]);
  }
  if (flags.bandCol && !inFirstCol && !inLastCol) {
    const band = (col - (flags.firstCol ? 1 : 0)) % 2 === 0 ? 'band1V' : 'band2V';
    parts.push([band, 0, rowCount - 1, col, col]);
  }
  if (inLastCol) parts.push(['lastCol', 0, rowCount - 1, col, col]);
  if (inFirstCol) parts.push(['firstCol', 0, rowCount - 1, col, col]);
  if (inFooter) parts.push(['lastRow', row, row, 0, colCount - 1]);
  if (inHeader) parts.push(['firstRow', row, row, 0, colCount - 1]);

  for (const [name, r0, r1, c0, c1] of parts) {
    const part = getChildByLocalName(style, name);
    if (!part) continue;

    const tx = getChildByLocalName(part, 'tcTxStyle');
    if (tx) {
      const b = getAttribute(tx, 'b'), i = getAttribute(tx, 'i');
      if (b === 'on') look.text.fontWeight = 'bold'; else if (b === 'off') look.text.fontWeight = 'normal';
      if (i === 'on') look.text.fontStyle = 'italic'; else if (i === 'off') look.text.fontStyle = 'normal';
      // The colour is a direct child; <a:fontRef> has one of its own that only names a fallback.
      const color = parseColor(tx, colors);
      if (color) look.text.color = color;
    }

    const tc = getChildByLocalName(part, 'tcStyle');
    if (!tc) continue;
    const fill = fillOf(getChildByLocalName(tc, 'fill'), colors);
    if (fill !== undefined) look.fill = fill;
    const bdr = getChildByLocalName(tc, 'tcBdr');
    if (bdr) {
      const edge = (outer: string, inner: string, atEdge: boolean) => lineOf(getChildByLocalName(bdr, atEdge ? outer : inner), colors);
      const top = edge('top', 'insideH', row === r0), bottom = edge('bottom', 'insideH', row === r1);
      const left = edge('left', 'insideV', col === c0), right = edge('right', 'insideV', col === c1);
      if (top !== undefined) look.top = top;
      if (bottom !== undefined) look.bottom = bottom;
      if (left !== undefined) look.left = left;
      if (right !== undefined) look.right = right;
    }
  }
  return look;
}
