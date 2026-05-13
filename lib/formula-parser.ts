import { CellData, CellPosition, parseCellReference, getCellKey } from './sheet-types';

export const FORMULA_FUNCTIONS = [
  {
    name: 'SUM',
    description: 'Add all numbers in a range',
    example: 'SUM(A1:A10)',
    operation: 'sum',
  },
  {
    name: 'AVERAGE',
    description: 'Calculate the average of a range',
    example: 'AVERAGE(A1:A10)',
    operation: 'average',
  },
  {
    name: 'MIN',
    description: 'Return the smallest value in a range',
    example: 'MIN(A1:A10)',
    operation: 'min',
  },
  {
    name: 'MAX',
    description: 'Return the largest value in a range',
    example: 'MAX(A1:A10)',
    operation: 'max',
  },
  {
    name: 'COUNT',
    description: 'Count numeric values in a range',
    example: 'COUNT(A1:A10)',
    operation: 'count',
  },
] as const;

type FormulaOperation = (typeof FORMULA_FUNCTIONS)[number]['operation'];
type FormulaReference =
  | { type: 'cellRange'; start: CellPosition; end: CellPosition }
  | { type: 'columnRange'; startCol: number; endCol: number }
  | { type: 'rowRange'; startRow: number; endRow: number };

function parseColumnReference(ref: string): number | null {
  if (!/^[A-Z]+$/i.test(ref)) return null;

  const colStr = ref.toUpperCase();
  let col = 0;

  for (let i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64);
  }

  return col - 1;
}

function parseCellKey(key: string): CellPosition | null {
  const [rowText, colText] = key.split(':');
  const row = Number.parseInt(rowText, 10);
  const col = Number.parseInt(colText, 10);

  return Number.isFinite(row) && Number.isFinite(col) ? { row, col } : null;
}

function parseFormulaReference(ref: string): FormulaReference | null {
  const trimmed = ref.trim();
  const cellRangeMatch = trimmed.match(/^([A-Z]+\d+)(?:\s*:\s*([A-Z]+\d+))?$/i);

  if (cellRangeMatch) {
    const start = parseCellReference(cellRangeMatch[1]);
    const end = parseCellReference(cellRangeMatch[2] ?? cellRangeMatch[1]);
    return start && end ? { type: 'cellRange', start, end } : null;
  }

  const columnRangeMatch = trimmed.match(/^([A-Z]+)\s*:\s*([A-Z]+)$/i);
  if (columnRangeMatch) {
    const startCol = parseColumnReference(columnRangeMatch[1]);
    const endCol = parseColumnReference(columnRangeMatch[2]);
    return startCol !== null && endCol !== null
      ? { type: 'columnRange', startCol, endCol }
      : null;
  }

  const rowRangeMatch = trimmed.match(/^(\d+)\s*:\s*(\d+)$/);
  if (rowRangeMatch) {
    const startRow = Number.parseInt(rowRangeMatch[1], 10) - 1;
    const endRow = Number.parseInt(rowRangeMatch[2], 10) - 1;
    return startRow >= 0 && endRow >= 0
      ? { type: 'rowRange', startRow, endRow }
      : null;
  }

  return null;
}

export function evaluateFormula(
  formula: string,
  cells: Map<string, CellData>,
  visited: Set<string> = new Set()
): string | number {
  if (!formula.startsWith('=')) {
    return formula;
  }

  const expression = formula.slice(1).trim();

  try {
    for (const formulaFunction of FORMULA_FUNCTIONS) {
      const match = expression.match(
        new RegExp(`^${formulaFunction.name}\\((.*)\\)$`, 'i')
      );
      if (match) {
        const reference = parseFormulaReference(match[1]);
        if (!reference) return '#ERROR!';

        return evaluateReference(reference, cells, visited, formulaFunction.operation);
      }
    }

    // Handle cell references and basic arithmetic
    const processed = expression.replace(/([A-Z]+\d+)/gi, (match) => {
      const pos = parseCellReference(match);
      if (!pos) return '0';

      const key = getCellKey(pos.row, pos.col);
      const value = evaluateCellValue(key, cells, visited);
      if (value === '#CIRCULAR!') return value;

      const num = typeof value === 'number' ? value : parseFloat(value);
      return isNaN(num) ? '0' : String(num);
    });

    if (processed.includes('#CIRCULAR!')) {
      return '#CIRCULAR!';
    }

    // Evaluate arithmetic expression safely
    const result = evaluateArithmetic(processed);
    return typeof result === 'number' && !isNaN(result) ? result : '#ERROR!';
  } catch {
    return '#ERROR!';
  }
}

function evaluateCellValue(
  key: string,
  cells: Map<string, CellData>,
  visited: Set<string>
): string | number {
  if (visited.has(key)) return '#CIRCULAR!';

  const cell = cells.get(key);
  if (!cell) return '0';

  if (cell.formula) {
    return evaluateFormula(cell.formula, cells, new Set([...visited, key]));
  }

  return cell.value;
}

function addNumericCellValue(
  key: string,
  cells: Map<string, CellData>,
  visited: Set<string>,
  values: number[]
) {
  const value = evaluateCellValue(key, cells, visited);
  if (value === '#CIRCULAR!') return value;

  const num = typeof value === 'number' ? value : parseFloat(value);
  if (!isNaN(num)) {
    values.push(num);
  }

  return null;
}

function evaluateReference(
  reference: FormulaReference,
  cells: Map<string, CellData>,
  visited: Set<string>,
  operation: FormulaOperation
): number | string {
  const values: number[] = [];

  if (reference.type === 'cellRange') {
    for (let row = Math.min(reference.start.row, reference.end.row); row <= Math.max(reference.start.row, reference.end.row); row++) {
      for (let col = Math.min(reference.start.col, reference.end.col); col <= Math.max(reference.start.col, reference.end.col); col++) {
        const circular = addNumericCellValue(getCellKey(row, col), cells, visited, values);
        if (circular) return circular;
      }
    }
  } else {
    const isColumnRange = reference.type === 'columnRange';
    const start = isColumnRange
      ? Math.min(reference.startCol, reference.endCol)
      : Math.min(reference.startRow, reference.endRow);
    const end = isColumnRange
      ? Math.max(reference.startCol, reference.endCol)
      : Math.max(reference.startRow, reference.endRow);

    for (const [key] of cells) {
      const position = parseCellKey(key);
      if (!position) continue;

      const target = isColumnRange ? position.col : position.row;
      if (target < start || target > end) continue;

      const circular = addNumericCellValue(key, cells, visited, values);
      if (circular) return circular;
    }
  }

  switch (operation) {
    case 'sum':
      return values.reduce((a, b) => a + b, 0);
    case 'average':
      return values.length > 0 ? values.reduce((a, b) => a + b, 0) / values.length : 0;
    case 'min':
      return values.length > 0 ? Math.min(...values) : 0;
    case 'max':
      return values.length > 0 ? Math.max(...values) : 0;
    case 'count':
      return values.length;
  }
}

function evaluateArithmetic(expression: string): number {
  // Only allow numbers, operators, parentheses, and spaces
  const sanitized = expression.replace(/[^0-9+\-*/().e\s]/gi, '');

  // Use Function constructor for safe evaluation
  try {
    const fn = new Function(`return ${sanitized}`);
    return fn();
  } catch {
    return NaN;
  }
}
