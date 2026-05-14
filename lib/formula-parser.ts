import {
  CellData,
  CellPosition,
  DEFAULT_COLS,
  parseCellReference,
  getCellKey,
} from './sheet-types';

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
  {
    name: 'VLOOKUP',
    description: 'Search the first column of a range and return a matching value',
    example: 'VLOOKUP(A1,B:D,2,FALSE)',
    operation: 'vlookup',
  },
] as const;

type FormulaOperation = Exclude<
  (typeof FORMULA_FUNCTIONS)[number]['operation'],
  'vlookup'
>;
type FormulaReference =
  | { type: 'cellRange'; start: CellPosition; end: CellPosition }
  | { type: 'columnRange'; startCol: number; endCol: number }
  | { type: 'rowRange'; startRow: number; endRow: number };
type FormulaReferenceBounds = {
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
};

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

function splitFormulaArguments(args: string): string[] {
  const values: string[] = [];
  let current = '';
  let depth = 0;
  let inQuotes = false;

  for (let index = 0; index < args.length; index++) {
    const character = args[index];

    if (character === '"') {
      current += character;

      if (inQuotes && args[index + 1] === '"') {
        current += args[index + 1];
        index += 1;
      } else {
        inQuotes = !inQuotes;
      }

      continue;
    }

    if (!inQuotes) {
      if (character === '(') depth += 1;
      if (character === ')') depth -= 1;

      if (character === ',' && depth === 0) {
        values.push(current.trim());
        current = '';
        continue;
      }
    }

    current += character;
  }

  values.push(current.trim());
  return values;
}

function parseLookupBoolean(value: string | undefined) {
  if (value === undefined || value === '') return false;

  const normalized = value.trim().toUpperCase();
  return normalized === 'TRUE' || normalized === '1';
}

function getReferenceBounds(
  reference: FormulaReference,
  cells: Map<string, CellData>
): FormulaReferenceBounds | null {
  if (reference.type === 'cellRange') {
    return {
      startRow: Math.min(reference.start.row, reference.end.row),
      endRow: Math.max(reference.start.row, reference.end.row),
      startCol: Math.min(reference.start.col, reference.end.col),
      endCol: Math.max(reference.start.col, reference.end.col),
    };
  }

  if (reference.type === 'rowRange') {
    return {
      startRow: Math.min(reference.startRow, reference.endRow),
      endRow: Math.max(reference.startRow, reference.endRow),
      startCol: 0,
      endCol: DEFAULT_COLS - 1,
    };
  }

  const startCol = Math.min(reference.startCol, reference.endCol);
  const endCol = Math.max(reference.startCol, reference.endCol);
  let startRow = Number.POSITIVE_INFINITY;
  let endRow = -1;

  for (const [key] of cells) {
    const position = parseCellKey(key);
    if (!position || position.col < startCol || position.col > endCol) continue;

    startRow = Math.min(startRow, position.row);
    endRow = Math.max(endRow, position.row);
  }

  return endRow >= 0
    ? { startRow, endRow, startCol, endCol }
    : null;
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
    const vlookupMatch = expression.match(/^VLOOKUP\((.*)\)$/i);
    if (vlookupMatch) {
      return evaluateVLookup(vlookupMatch[1], cells, visited);
    }

    for (const formulaFunction of FORMULA_FUNCTIONS) {
      if (formulaFunction.operation === 'vlookup') continue;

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

function evaluateLookupArgument(
  value: string,
  cells: Map<string, CellData>,
  visited: Set<string>
) {
  const trimmed = value.trim();

  if (/^".*"$/.test(trimmed)) {
    return trimmed.slice(1, -1).replace(/""/g, '"');
  }

  const position = parseCellReference(trimmed);
  if (position) {
    return evaluateCellValue(getCellKey(position.row, position.col), cells, visited);
  }

  const numericValue = Number(trimmed);
  if (trimmed !== '' && Number.isFinite(numericValue)) {
    return numericValue;
  }

  return trimmed;
}

function normalizeLookupValue(value: string | number) {
  const numericValue =
    typeof value === 'number' ? value : Number(String(value).trim());

  if (String(value).trim() !== '' && Number.isFinite(numericValue)) {
    return { type: 'number' as const, value: numericValue };
  }

  return { type: 'text' as const, value: String(value).toLowerCase() };
}

function compareLookupValues(left: string | number, right: string | number) {
  const normalizedLeft = normalizeLookupValue(left);
  const normalizedRight = normalizeLookupValue(right);

  if (normalizedLeft.type === 'number' && normalizedRight.type === 'number') {
    return normalizedLeft.value - normalizedRight.value;
  }

  return String(left)
    .toLowerCase()
    .localeCompare(String(right).toLowerCase());
}

function lookupValuesEqual(left: string | number, right: string | number) {
  return compareLookupValues(left, right) === 0;
}

function evaluateVLookup(
  args: string,
  cells: Map<string, CellData>,
  visited: Set<string>
): string | number {
  const [lookupArg, tableArg, columnIndexArg, rangeLookupArg] =
    splitFormulaArguments(args);

  if (!lookupArg || !tableArg || !columnIndexArg) return '#ERROR!';

  const lookupValue = evaluateLookupArgument(lookupArg, cells, visited);
  if (lookupValue === '#CIRCULAR!') return lookupValue;

  const reference = parseFormulaReference(tableArg);
  if (!reference) return '#ERROR!';

  const bounds = getReferenceBounds(reference, cells);
  if (!bounds) return '#N/A';

  const columnIndex = Number.parseInt(columnIndexArg, 10);
  const targetCol = bounds.startCol + columnIndex - 1;
  if (
    !Number.isFinite(columnIndex) ||
    columnIndex < 1 ||
    targetCol > bounds.endCol
  ) {
    return '#REF!';
  }

  const approximate = parseLookupBoolean(rangeLookupArg);
  let bestRow: number | null = null;

  for (let row = bounds.startRow; row <= bounds.endRow; row++) {
    const candidate = evaluateCellValue(
      getCellKey(row, bounds.startCol),
      cells,
      visited
    );
    if (candidate === '#CIRCULAR!') return candidate;

    if (lookupValuesEqual(candidate, lookupValue)) {
      return evaluateCellValue(getCellKey(row, targetCol), cells, visited);
    }

    if (approximate && compareLookupValues(candidate, lookupValue) <= 0) {
      bestRow = row;
    }
  }

  return bestRow !== null
    ? evaluateCellValue(getCellKey(bestRow, targetCol), cells, visited)
    : '#N/A';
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
