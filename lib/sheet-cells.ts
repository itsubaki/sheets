import { evaluateFormula } from './formula-parser';
import { CellData } from './sheet-types';

export function getComputedCells(cells: Map<string, CellData>) {
  const computed = new Map<string, CellData>();
  cells.forEach((cell, key) => {
    const newCell = { ...cell };
    if (cell.formula) {
      newCell.computedValue = evaluateFormula(cell.formula, cells, new Set([key]));
    } else {
      newCell.computedValue = cell.value;
    }
    computed.set(key, newCell);
  });
  return computed;
}
