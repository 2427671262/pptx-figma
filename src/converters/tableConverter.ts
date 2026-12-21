import { PPTXTableElement, PPTXTableRow, PPTXTableCell, PPTXParagraph, PPTXStroke } from '../types/pptx';
import { rotateAboutCenter } from './visualUtils';
import { paragraphsToPlainText, createStyledTextNode } from './textConverter';

// Default text color (black)
const DEFAULT_TEXT_COLOR = '#000000';
// Default font size in points
const DEFAULT_FONT_SIZE = 10;

/**
 * Convert PPTX table element to Figma frame structure
 */
export async function convertTableElement(
  element: PPTXTableElement,
  parent: FrameNode | GroupNode
): Promise<FrameNode> {
  // Create main table frame
  const tableFrame = figma.createFrame();
  tableFrame.name = element.name || 'Table';
  tableFrame.x = element.x;
  tableFrame.y = element.y;
  tableFrame.resize(element.width, element.height);
  tableFrame.fills = [];
  tableFrame.clipsContent = false;

  // Calculate cell positions
  const columnWidths = element.columnWidths.length > 0
    ? element.columnWidths
    : calculateEvenColumnWidths(element.width, element.rows[0]?.cells.length || 1);

  let currentY = 0;

  for (let rowIndex = 0; rowIndex < element.rows.length; rowIndex++) {
    const row = element.rows[rowIndex];
    const rowHeight = row.height || element.height / element.rows.length;
    let colIndex = 0; // grid-column pointer (advances by 1 per cell slot)

    for (let cellIndex = 0; cellIndex < row.cells.length; cellIndex++) {
      const cell = row.cells[cellIndex];
      const span = cell.colSpan || 1;

      // Cells covered by a horizontal/vertical merge occupy a grid column but
      // render nothing — the originating spanning cell already covers them.
      if (cell.hMerge || cell.vMerge) {
        colIndex += 1;
        continue;
      }

      const currentX = sumWidths(columnWidths, 0, colIndex);
      const cellWidth = getCellWidth(columnWidths, colIndex, span);
      const cellHeight = getCellHeight(element.rows, rowIndex, rowHeight, cell.rowSpan || 1);

      const cellFrame = await createCellFrame(cell, cellWidth, cellHeight);
      tableFrame.appendChild(cellFrame);
      cellFrame.x = currentX;
      cellFrame.y = currentY;

      colIndex += span;
    }

    currentY += rowHeight;
  }

  // Apply rotation if present
  rotateAboutCenter(tableFrame, element.rotation, { x: tableFrame.x + tableFrame.width / 2, y: tableFrame.y + tableFrame.height / 2 });

  parent.appendChild(tableFrame);
  return tableFrame;
}

/**
 * Create a table cell frame - IMPROVED VERSION
 */
async function createCellFrame(
  cell: PPTXTableCell,
  width: number,
  height: number
): Promise<FrameNode> {
  const cellFrame = figma.createFrame();
  cellFrame.name = 'Cell';
  cellFrame.resize(width, height);

  // Fill: the table style's or the cell's own; none means see-through, as in PowerPoint.
  cellFrame.fills = cell.backgroundColor
    ? [{ type: 'SOLID', color: hexToRgb(cell.backgroundColor), opacity: cell.backgroundOpacity ?? 1 }]
    : [];
  cellFrame.clipsContent = false;
  applyCellBorders(cellFrame, cell, width, height);

  // Add cell content
  if (cell.content && cell.content.length > 0) {
    const text = paragraphsToPlainText(cell.content);
    if (text.trim()) {
      const padding = cell.padding || { top: 3.6, right: 7.2, bottom: 3.6, left: 7.2 };
      const contentWidth = Math.max(1, width - padding.left - padding.right);
      const contentHeight = Math.max(1, height - padding.top - padding.bottom);

      const textNode = await createStyledTextNode(cell.content, contentWidth, contentHeight, {
        name: 'Cell Text',
        defaultColor: DEFAULT_TEXT_COLOR,
        verticalAlign: mapVerticalAlign(cell.verticalAlign),
      });
      cellFrame.appendChild(textNode);
      textNode.x = padding.left;
      textNode.y = padding.top;
    }
  }

  return cellFrame;
}

/**
 * Cell borders. A frame has one stroke paint with a weight per side, which
 * covers the usual case (all borders one colour) and keeps the cell a single
 * editable layer. Sides in another colour are drawn as thin bars on top.
 */
function applyCellBorders(cellFrame: FrameNode, cell: PPTXTableCell, width: number, height: number): void {
  const sides = [
    { key: 'Top', stroke: cell.borderTop },
    { key: 'Right', stroke: cell.borderRight },
    { key: 'Bottom', stroke: cell.borderBottom },
    { key: 'Left', stroke: cell.borderLeft },
  ] as const;
  const paintKey = (s: PPTXStroke) => `${s.color.toLowerCase()}/${s.opacity ?? 1}`;
  const counts = new Map<string, number>();
  for (const s of sides) if (s.stroke) counts.set(paintKey(s.stroke), (counts.get(paintKey(s.stroke)) || 0) + 1);
  if (!counts.size) { cellFrame.strokes = []; return; }
  const main = [...counts.entries()].sort((a, b) => b[1] - a[1])[0][0];

  const first = sides.find((s) => s.stroke && paintKey(s.stroke) === main)!.stroke!;
  cellFrame.strokes = [{ type: 'SOLID', color: hexToRgb(first.color), opacity: first.opacity ?? 1 }];
  cellFrame.strokeAlign = 'CENTER';
  for (const s of sides) {
    const weight = s.stroke && paintKey(s.stroke) === main ? s.stroke.width : 0;
    (cellFrame as any)[`stroke${s.key}Weight`] = weight;
  }

  for (const s of sides) {
    if (!s.stroke || paintKey(s.stroke) === main) continue;
    const w = s.stroke.width;
    const bar = figma.createRectangle();
    bar.name = `Border ${s.key.toLowerCase()}`;
    bar.fills = [{ type: 'SOLID', color: hexToRgb(s.stroke.color), opacity: s.stroke.opacity ?? 1 }];
    const horizontal = s.key === 'Top' || s.key === 'Bottom';
    bar.resize(horizontal ? width : w, horizontal ? w : height);
    cellFrame.appendChild(bar);
    bar.x = s.key === 'Right' ? width - w / 2 : s.key === 'Left' ? -w / 2 : 0;
    bar.y = s.key === 'Bottom' ? height - w / 2 : s.key === 'Top' ? -w / 2 : 0;
  }
}

/**
 * Map alignment to Figma format
 */
function mapAlignment(alignment: 'left' | 'center' | 'right' | 'justify'): 'LEFT' | 'CENTER' | 'RIGHT' | 'JUSTIFIED' {
  switch (alignment) {
    case 'left': return 'LEFT';
    case 'center': return 'CENTER';
    case 'right': return 'RIGHT';
    case 'justify': return 'JUSTIFIED';
  }
}

/**
 * Calculate even column widths
 */
function calculateEvenColumnWidths(tableWidth: number, columnCount: number): number[] {
  const width = tableWidth / columnCount;
  return Array(columnCount).fill(width);
}

/**
 * Sum column widths in [start, end).
 */
function sumWidths(columnWidths: number[], start: number, end: number): number {
  let w = 0;
  for (let i = start; i < end && i < columnWidths.length; i++) w += columnWidths[i];
  return w;
}

/**
 * Get cell width considering column span
 */
function getCellWidth(columnWidths: number[], startCol: number, colSpan: number): number {
  let width = 0;
  for (let i = startCol; i < startCol + colSpan && i < columnWidths.length; i++) {
    width += columnWidths[i];
  }
  return width;
}

/**
 * Get cell height considering row span
 */
function getCellHeight(
  rows: PPTXTableRow[],
  startRow: number,
  defaultHeight: number,
  rowSpan: number
): number {
  let height = 0;
  for (let i = startRow; i < startRow + rowSpan && i < rows.length; i++) {
    height += rows[i].height || defaultHeight;
  }
  return height;
}

/**
 * Map vertical alignment
 */
function mapVerticalAlign(align?: 'top' | 'middle' | 'bottom'): 'TOP' | 'CENTER' | 'BOTTOM' {
  switch (align) {
    case 'middle': return 'CENTER';
    case 'bottom': return 'BOTTOM';
    default: return 'TOP';
  }
}

/**
 * Convert hex color to RGB
 */
function hexToRgb(hex: string): RGB {
  const cleanHex = hex.replace('#', '');
  const r = parseInt(cleanHex.substring(0, 2), 16) / 255;
  const g = parseInt(cleanHex.substring(2, 4), 16) / 255;
  const b = parseInt(cleanHex.substring(4, 6), 16) / 255;
  return { r, g, b };
}
