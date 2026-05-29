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

export interface FormulaSheetContext {
  id: string;
  name: string;
  cells: Map<string, CellData>;
}

export interface FormulaWorkbookContext {
  sheets: FormulaSheetContext[];
  activeSheetId: string;
}

type FormulaReference =
  | {
    type: 'cellRange';
    sheetName?: string;
    start: CellPosition;
    end: CellPosition;
  }
  | {
    type: 'columnRange';
    sheetName?: string;
    startCol: number;
    endCol: number;
  }
  | {
    type: 'rowRange';
    sheetName?: string;
    startRow: number;
    endRow: number;
  };
type FormulaReferenceBounds = {
  sheet: FormulaSheetContext;
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
};

type ParsedFormulaCellReference = {
  sheetName?: string;
  position: CellPosition;
};

const CELL_REFERENCE_TOKEN_REGEX =
  /(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_]*)!)?[A-Z]+\d+/gi;

function getVisitedKey(sheetId: string, key: string) {
  return sheetId ? `${sheetId}:${key}` : key;
}

function unescapeSheetName(sheetName: string) {
  return sheetName.replace(/''/g, "'");
}

function parseSheetPrefix(ref: string):
  | { sheetName?: string; reference: string }
  | null {
  const trimmed = ref.trim();
  const separatorIndex = trimmed.indexOf('!');

  if (separatorIndex === -1) {
    return { reference: trimmed };
  }

  if (trimmed.startsWith("'")) {
    const match = trimmed.match(/^'((?:[^']|'')+)'!(.+)$/);
    if (!match) return null;

    return {
      sheetName: unescapeSheetName(match[1]),
      reference: match[2].trim(),
    };
  }

  const sheetName = trimmed.slice(0, separatorIndex).trim();
  if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(sheetName)) return null;

  return {
    sheetName,
    reference: trimmed.slice(separatorIndex + 1).trim(),
  };
}

function parseFormulaCellReference(
  ref: string
): ParsedFormulaCellReference | null {
  const parsed = parseSheetPrefix(ref);
  if (!parsed) return null;

  const position = parseCellReference(parsed.reference);
  return position ? { sheetName: parsed.sheetName, position } : null;
}

function resolveFormulaSheet(
  cells: Map<string, CellData>,
  context: FormulaWorkbookContext | undefined,
  currentSheetId: string | undefined,
  sheetName?: string
): FormulaSheetContext | null {
  if (!sheetName) {
    const fallbackId = currentSheetId ?? context?.activeSheetId ?? '';
    const contextSheet = context?.sheets.find((sheet) => sheet.id === fallbackId);

    return contextSheet ?? { id: fallbackId, name: '', cells };
  }

  if (!context) return null;

  const exactMatch = context.sheets.find((sheet) => sheet.name === sheetName);
  if (exactMatch) return exactMatch;

  const normalized = sheetName.toLowerCase();
  return (
    context.sheets.find((sheet) => sheet.name.toLowerCase() === normalized) ??
    null
  );
}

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
  const parsed = parseSheetPrefix(ref);
  if (!parsed) return null;

  const { sheetName, reference } = parsed;
  const cellRangeMatch = reference.match(
    /^([A-Z]+\d+)(?:\s*:\s*([A-Z]+\d+))?$/i
  );

  if (cellRangeMatch) {
    const start = parseCellReference(cellRangeMatch[1]);
    const end = parseCellReference(cellRangeMatch[2] ?? cellRangeMatch[1]);
    return start && end
      ? { type: 'cellRange', sheetName, start, end }
      : null;
  }

  const columnRangeMatch = reference.match(/^([A-Z]+)\s*:\s*([A-Z]+)$/i);
  if (columnRangeMatch) {
    const startCol = parseColumnReference(columnRangeMatch[1]);
    const endCol = parseColumnReference(columnRangeMatch[2]);
    return startCol !== null && endCol !== null
      ? { type: 'columnRange', sheetName, startCol, endCol }
      : null;
  }

  const rowRangeMatch = reference.match(/^(\d+)\s*:\s*(\d+)$/);
  if (rowRangeMatch) {
    const startRow = Number.parseInt(rowRangeMatch[1], 10) - 1;
    const endRow = Number.parseInt(rowRangeMatch[2], 10) - 1;
    return startRow >= 0 && endRow >= 0
      ? { type: 'rowRange', sheetName, startRow, endRow }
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
  cells: Map<string, CellData>,
  context: FormulaWorkbookContext | undefined,
  currentSheetId: string | undefined
): FormulaReferenceBounds | '#REF!' | null {
  const sheet = resolveFormulaSheet(
    cells,
    context,
    currentSheetId,
    reference.sheetName
  );
  if (!sheet) return '#REF!';

  if (reference.type === 'cellRange') {
    return {
      sheet,
      startRow: Math.min(reference.start.row, reference.end.row),
      endRow: Math.max(reference.start.row, reference.end.row),
      startCol: Math.min(reference.start.col, reference.end.col),
      endCol: Math.max(reference.start.col, reference.end.col),
    };
  }

  if (reference.type === 'rowRange') {
    return {
      sheet,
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

  for (const [key] of sheet.cells) {
    const position = parseCellKey(key);
    if (!position || position.col < startCol || position.col > endCol) continue;

    startRow = Math.min(startRow, position.row);
    endRow = Math.max(endRow, position.row);
  }

  return endRow >= 0
    ? { sheet, startRow, endRow, startCol, endCol }
    : null;
}

export function evaluateFormula(
  formula: string,
  cells: Map<string, CellData>,
  visited: Set<string> = new Set(),
  context?: FormulaWorkbookContext,
  currentSheetId?: string
): string | number {
  if (!formula.startsWith('=')) {
    return formula;
  }

  const expression = formula.slice(1).trim();

  try {
    const vlookupMatch = expression.match(/^VLOOKUP\((.*)\)$/i);
    if (vlookupMatch) {
      return evaluateVLookup(
        vlookupMatch[1],
        cells,
        visited,
        context,
        currentSheetId
      );
    }

    for (const formulaFunction of FORMULA_FUNCTIONS) {
      if (formulaFunction.operation === 'vlookup') continue;

      const match = expression.match(
        new RegExp(`^${formulaFunction.name}\\((.*)\\)$`, 'i')
      );
      if (match) {
        const reference = parseFormulaReference(match[1]);
        if (!reference) return '#ERROR!';

        return evaluateReference(
          reference,
          cells,
          visited,
          formulaFunction.operation,
          context,
          currentSheetId
        );
      }
    }


    // Handle cell references and basic arithmetic
    const processed = expression.replace(CELL_REFERENCE_TOKEN_REGEX, (match) => {
      const reference = parseFormulaCellReference(match);
      if (!reference) return '';

      const value = evaluateCellValue(
        reference.position,
        cells,
        visited,
        context,
        currentSheetId,
        reference.sheetName
      );

      if (value === '#CIRCULAR!' || value === '#REF!') return value;

      if (value === '') return '';

      const num = typeof value === 'number' ? value : parseFloat(value);
      return isNaN(num) ? '' : String(num);
    });

    if (processed.includes('#CIRCULAR!')) {
      return '#CIRCULAR!';
    }
    if (processed.includes('#REF!')) {
      return '#REF!';
    }

    if (processed.trim() === '') {
      return '';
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
  visited: Set<string>,
  context: FormulaWorkbookContext | undefined,
  currentSheetId: string | undefined
) {
  const trimmed = value.trim();

  if (/^".*"$/.test(trimmed)) {
    return trimmed.slice(1, -1).replace(/""/g, '"');
  }

  const reference = parseFormulaCellReference(trimmed);
  if (reference) {
    return evaluateCellValue(
      reference.position,
      cells,
      visited,
      context,
      currentSheetId,
      reference.sheetName
    );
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
  visited: Set<string>,
  context: FormulaWorkbookContext | undefined,
  currentSheetId: string | undefined
): string | number {
  const [lookupArg, tableArg, columnIndexArg, rangeLookupArg] =
    splitFormulaArguments(args);

  if (!lookupArg || !tableArg || !columnIndexArg) return '#ERROR!';

  const lookupValue = evaluateLookupArgument(
    lookupArg,
    cells,
    visited,
    context,
    currentSheetId
  );
  if (lookupValue === '#CIRCULAR!') return lookupValue;
  if (lookupValue === '#REF!') return lookupValue;

  const reference = parseFormulaReference(tableArg);
  if (!reference) return '#ERROR!';

  const bounds = getReferenceBounds(reference, cells, context, currentSheetId);
  if (bounds === '#REF!') return bounds;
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
      { row, col: bounds.startCol },
      cells,
      visited,
      context,
      bounds.sheet.id
    );
    if (candidate === '#CIRCULAR!') return candidate;
    if (candidate === '#REF!') return candidate;

    if (lookupValuesEqual(candidate, lookupValue)) {
      return evaluateCellValue(
        { row, col: targetCol },
        cells,
        visited,
        context,
        bounds.sheet.id
      );
    }

    if (approximate && compareLookupValues(candidate, lookupValue) <= 0) {
      bestRow = row;
    }
  }

  return bestRow !== null
    ? evaluateCellValue(
      { row: bestRow, col: targetCol },
      cells,
      visited,
      context,
      bounds.sheet.id
    )
    : '#N/A';
}

function evaluateCellValue(
  position: CellPosition,
  cells: Map<string, CellData>,
  visited: Set<string>,
  context?: FormulaWorkbookContext,
  currentSheetId?: string,
  sheetName?: string
): string | number {
  const sheet = resolveFormulaSheet(cells, context, currentSheetId, sheetName);
  if (!sheet) return '#REF!';

  const key = getCellKey(position.row, position.col);
  const visitedKey = getVisitedKey(sheet.id, key);
  if (visited.has(visitedKey)) return '#CIRCULAR!';

  const cell = sheet.cells.get(key);
  if (!cell) return '';

  if (cell.formula) {
    return evaluateFormula(
      cell.formula,
      sheet.cells,
      new Set([...visited, visitedKey]),
      context,
      sheet.id
    );
  }

  return cell.value;
}

function addNumericCellValue(
  position: CellPosition,
  cells: Map<string, CellData>,
  visited: Set<string>,
  values: number[],
  context: FormulaWorkbookContext | undefined,
  currentSheetId: string | undefined,
  sheetName?: string
) {
  const value = evaluateCellValue(
    position,
    cells,
    visited,
    context,
    currentSheetId,
    sheetName
  );
  if (value === '#CIRCULAR!') return value;
  if (value === '#REF!') return value;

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
  operation: FormulaOperation,
  context: FormulaWorkbookContext | undefined,
  currentSheetId: string | undefined
): number | string {
  const sheet = resolveFormulaSheet(
    cells,
    context,
    currentSheetId,
    reference.sheetName
  );
  if (!sheet) return '#REF!';

  const values: number[] = [];

  if (reference.type === 'cellRange') {
    for (let row = Math.min(reference.start.row, reference.end.row); row <= Math.max(reference.start.row, reference.end.row); row++) {
      for (let col = Math.min(reference.start.col, reference.end.col); col <= Math.max(reference.start.col, reference.end.col); col++) {
        const circular = addNumericCellValue(
          { row, col },
          cells,
          visited,
          values,
          context,
          sheet.id
        );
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

    for (const [key] of sheet.cells) {
      const position = parseCellKey(key);
      if (!position) continue;

      const target = isColumnRange ? position.col : position.row;
      if (target < start || target > end) continue;

      const circular = addNumericCellValue(
        position,
        cells,
        visited,
        values,
        context,
        sheet.id
      );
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
