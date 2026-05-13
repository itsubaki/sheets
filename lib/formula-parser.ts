import { CellData, parseCellReference, getCellKey } from './sheet-types';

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
        new RegExp(
          `^${formulaFunction.name}\\(\\s*([A-Z]+\\d+)\\s*(?::\\s*([A-Z]+\\d+)\\s*)?\\)$`,
          'i'
        )
      );
      if (match) {
        return evaluateRange(
          match[1],
          match[2] ?? match[1],
          cells,
          visited,
          formulaFunction.operation
        );
      }
    }

    // Handle cell references and basic arithmetic
    const processed = expression.replace(/([A-Z]+\d+)/gi, (match) => {
      const pos = parseCellReference(match);
      if (!pos) return '0';

      const key = getCellKey(pos.row, pos.col);
      if (visited.has(key)) {
        return '#CIRCULAR!';
      }

      visited.add(key);
      const cell = cells.get(key);
      if (!cell) return '0';

      if (cell.formula) {
        const result = evaluateFormula(cell.formula, cells, new Set(visited));
        return String(result);
      }

      const num = parseFloat(cell.value);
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

function evaluateRange(
  start: string,
  end: string,
  cells: Map<string, CellData>,
  visited: Set<string>,
  operation: FormulaOperation
): number | string {
  const startPos = parseCellReference(start);
  const endPos = parseCellReference(end);

  if (!startPos || !endPos) return '#ERROR!';

  const values: number[] = [];

  for (let row = Math.min(startPos.row, endPos.row); row <= Math.max(startPos.row, endPos.row); row++) {
    for (let col = Math.min(startPos.col, endPos.col); col <= Math.max(startPos.col, endPos.col); col++) {
      const key = getCellKey(row, col);
      const cell = cells.get(key);

      if (cell) {
        let value: string | number;
        if (cell.formula) {
          value = evaluateFormula(cell.formula, cells, new Set(visited));
        } else {
          value = cell.value;
        }

        const num = typeof value === 'number' ? value : parseFloat(value);
        if (!isNaN(num)) {
          values.push(num);
        }
      }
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
