import {
  CellData,
  CellPosition,
  DEFAULT_COLS,
  Selection,
  getCellKey,
  getSelectionBounds,
} from './sheet-types';

export interface ClipboardPastePlan {
  pasteStart: CellPosition;
  pastedEnd: CellPosition;
  nextRowCount: number;
  targetRowCount: number;
  targetColCount: number;
  clipboardRowCount: number;
  clipboardColCount: number;
}

function formatClipboardCell(value: string) {
  return /["\t\r\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

export function buildClipboardText(
  selection: Selection,
  cells: Map<string, CellData>
) {
  const bounds = getSelectionBounds(selection);
  const rows: string[] = [];

  for (let row = bounds.startRow; row <= bounds.endRow; row++) {
    const values: string[] = [];

    for (let col = bounds.startCol; col <= bounds.endCol; col++) {
      const cell = cells.get(getCellKey(row, col));
      values.push(formatClipboardCell(cell?.formula ?? cell?.value ?? ''));
    }

    rows.push(values.join('\t'));
  }

  return rows.join('\r\n');
}

export function clearSelectionCells(
  cells: Map<string, CellData>,
  selection: Selection
) {
  const next = new Map(cells);
  const bounds = getSelectionBounds(selection);

  for (let row = bounds.startRow; row <= bounds.endRow; row++) {
    for (let col = bounds.startCol; col <= bounds.endCol; col++) {
      next.delete(getCellKey(row, col));
    }
  }

  return next;
}

function getClipboardDelimiter(text: string) {
  if (text.includes('\t')) return '\t';
  if (text.includes(',')) return ',';
  return '\t';
}

export function parseClipboardText(text: string) {
  const delimiter = getClipboardDelimiter(text);
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let index = 0; index < text.length; index++) {
    const character = text[index];

    if (inQuotes) {
      if (character === '"') {
        if (text[index + 1] === '"') {
          field += '"';
          index += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += character;
      }
      continue;
    }

    if (character === '"' && field === '') {
      inQuotes = true;
      continue;
    }

    if (character === delimiter) {
      row.push(field);
      field = '';
      continue;
    }

    if (character === '\n' || character === '\r') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';

      if (character === '\r' && text[index + 1] === '\n') {
        index += 1;
      }
      continue;
    }

    field += character;
  }

  row.push(field);
  rows.push(row);

  if (
    rows.length > 1 &&
    rows[rows.length - 1].length === 1 &&
    rows[rows.length - 1][0] === '' &&
    /[\r\n]$/.test(text)
  ) {
    rows.pop();
  }

  return rows;
}

export function createClipboardPastePlan({
  activeCell,
  selection,
  pastedRows,
  rowCount,
  maxCols = DEFAULT_COLS,
}: {
  activeCell: CellPosition;
  selection: Selection | null;
  pastedRows: string[][];
  rowCount: number;
  maxCols?: number;
}): ClipboardPastePlan | null {
  const clipboardRowCount = pastedRows.length;
  const clipboardColCount = pastedRows.reduce(
    (max, row) => Math.max(max, row.length),
    0
  );

  if (clipboardRowCount === 0 || clipboardColCount === 0) return null;

  const selectionBounds = selection ? getSelectionBounds(selection) : null;
  const selectedRowCount = selectionBounds
    ? selectionBounds.endRow - selectionBounds.startRow + 1
    : 1;
  const selectedColCount = selectionBounds
    ? selectionBounds.endCol - selectionBounds.startCol + 1
    : 1;
  const hasMultiCellSelection = selectedRowCount > 1 || selectedColCount > 1;
  const pasteStart =
    selectionBounds && hasMultiCellSelection
      ? { row: selectionBounds.startRow, col: selectionBounds.startCol }
      : activeCell;
  const shouldFillSelection =
    hasMultiCellSelection &&
    selectedRowCount >= clipboardRowCount &&
    selectedColCount >= clipboardColCount &&
    selectedRowCount % clipboardRowCount === 0 &&
    selectedColCount % clipboardColCount === 0;
  const targetRowCount = shouldFillSelection
    ? selectedRowCount
    : clipboardRowCount;
  const targetColCount = shouldFillSelection
    ? selectedColCount
    : clipboardColCount;
  const nextRowCount = Math.max(rowCount, pasteStart.row + targetRowCount);
  const pastedEnd = {
    row: Math.min(nextRowCount - 1, pasteStart.row + targetRowCount - 1),
    col: Math.min(maxCols - 1, pasteStart.col + targetColCount - 1),
  };

  return {
    pasteStart,
    pastedEnd,
    nextRowCount,
    targetRowCount,
    targetColCount,
    clipboardRowCount,
    clipboardColCount,
  };
}

export function applyClipboardPaste(
  cells: Map<string, CellData>,
  pastedRows: string[][],
  pastePlan: ClipboardPastePlan,
  maxCols = DEFAULT_COLS
) {
  const next = new Map(cells);

  for (let row = 0; row < pastePlan.targetRowCount; row++) {
    const targetRow = pastePlan.pasteStart.row + row;

    for (let col = 0; col < pastePlan.targetColCount; col++) {
      const targetCol = pastePlan.pasteStart.col + col;
      if (targetCol >= maxCols) continue;

      const value =
        pastedRows[row % pastePlan.clipboardRowCount][
          col % pastePlan.clipboardColCount
        ] ?? '';
      const key = getCellKey(targetRow, targetCol);

      if (value === '') {
        next.delete(key);
      } else {
        const isFormula = value.startsWith('=');
        next.set(key, {
          value: isFormula ? '' : value,
          formula: isFormula ? value : undefined,
        });
      }
    }
  }

  return next;
}
