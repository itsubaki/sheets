import { getComputedCells } from './sheet-cells';
import { FormulaWorkbookContext } from './formula-parser';
import {
  CellData,
  CellPosition,
  DEFAULT_COLS,
  getCellKey,
} from './sheet-types';

function escapeCsvValue(value: string | number | undefined) {
  const text = value === undefined ? '' : String(value);
  return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

export function getExportCells(
  cells: Map<string, CellData>,
  activeCell: CellPosition | null,
  isEditing: boolean,
  editValue: string
) {
  const exportCells = new Map(cells);
  if (!activeCell || !isEditing) return exportCells;

  const key = getCellKey(activeCell.row, activeCell.col);
  if (editValue.trim() === '') {
    exportCells.delete(key);
    return exportCells;
  }

  const isFormula = editValue.startsWith('=');
  exportCells.set(key, {
    value: isFormula ? '' : editValue,
    formula: isFormula ? editValue : undefined,
  });
  return exportCells;
}

export function buildCsv(
  cells: Map<string, CellData>,
  rowCount: number,
  context?: FormulaWorkbookContext
) {
  const computedCells = getComputedCells(cells, context);
  let maxRow = -1;
  let maxCol = -1;

  computedCells.forEach((cell, key) => {
    const [rowText, colText] = key.split(':');
    const row = Number.parseInt(rowText, 10);
    const col = Number.parseInt(colText, 10);
    const value =
      cell.computedValue !== undefined ? String(cell.computedValue) : cell.value;

    if (
      !Number.isFinite(row) ||
      !Number.isFinite(col) ||
      row < 0 ||
      row >= rowCount ||
      col < 0 ||
      col >= DEFAULT_COLS ||
      value === ''
    ) {
      return;
    }

    maxRow = Math.max(maxRow, row);
    maxCol = Math.max(maxCol, col);
  });

  if (maxRow < 0 || maxCol < 0) return '';

  const rows: string[] = [];
  for (let row = 0; row <= maxRow; row++) {
    const values: string[] = [];
    for (let col = 0; col <= maxCol; col++) {
      const cell = computedCells.get(getCellKey(row, col));
      values.push(
        escapeCsvValue(
          cell?.computedValue !== undefined ? cell.computedValue : cell?.value
        )
      );
    }
    rows.push(values.join(','));
  }

  return rows.join('\r\n');
}
