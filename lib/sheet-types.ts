export interface CellData {
  value: string;
  formula?: string;
  computedValue?: string | number;
}

export interface CellPosition {
  row: number;
  col: number;
}

export interface Selection {
  start: CellPosition;
  end: CellPosition;
}

export interface SelectionBounds {
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
}

export interface SheetState {
  cells: Map<string, CellData>;
  selection: Selection | null;
  activeCell: CellPosition | null;
  scrollOffset: { x: number; y: number };
}

export const CELL_WIDTH = 100;
export const CELL_HEIGHT = 21;
export const HEADER_WIDTH = 50;
export const HEADER_HEIGHT = 28;
export const DEFAULT_ROWS = 100;
export const DEFAULT_COLS = 26;

export function getCellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function getSelectionBounds(selection: Selection): SelectionBounds {
  return {
    startRow: Math.min(selection.start.row, selection.end.row),
    endRow: Math.max(selection.start.row, selection.end.row),
    startCol: Math.min(selection.start.col, selection.end.col),
    endCol: Math.max(selection.start.col, selection.end.col),
  };
}

export function getColumnLabel(col: number): string {
  let label = '';
  let c = col;
  while (c >= 0) {
    label = String.fromCharCode(65 + (c % 26)) + label;
    c = Math.floor(c / 26) - 1;
  }
  return label;
}

export function parseCellReference(ref: string): CellPosition | null {
  const match = ref.match(/^([A-Z]+)(\d+)$/i);
  if (!match) return null;

  const colStr = match[1].toUpperCase();
  const row = parseInt(match[2], 10) - 1;

  let col = 0;
  for (let i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64);
  }
  col -= 1;

  return { row, col };
}
