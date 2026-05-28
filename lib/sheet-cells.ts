import { evaluateFormula, FormulaWorkbookContext } from './formula-parser';
import { CellData } from './sheet-types';

function getVisitedKey(sheetId: string, key: string) {
  return sheetId ? `${sheetId}:${key}` : key;
}

export function getComputedCells(
  cells: Map<string, CellData>,
  context?: FormulaWorkbookContext
) {
  const computed = new Map<string, CellData>();
  const activeSheetId = context?.activeSheetId ?? '';

  cells.forEach((cell, key) => {
    const newCell = { ...cell };
    if (cell.formula) {
      newCell.computedValue = evaluateFormula(
        cell.formula,
        cells,
        new Set([getVisitedKey(activeSheetId, key)]),
        context,
        activeSheetId
      );
    } else {
      newCell.computedValue = cell.value;
    }
    computed.set(key, newCell);
  });
  return computed;
}
