import { CellData, parseCellReference, getCellKey } from './spreadsheet-types';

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
    // Handle SUM function
    const sumMatch = expression.match(/^SUM\(([A-Z]+\d+):([A-Z]+\d+)\)$/i);
    if (sumMatch) {
      return evaluateRange(sumMatch[1], sumMatch[2], cells, visited, 'sum');
    }

    // Handle AVERAGE function
    const avgMatch = expression.match(/^AVERAGE\(([A-Z]+\d+):([A-Z]+\d+)\)$/i);
    if (avgMatch) {
      return evaluateRange(avgMatch[1], avgMatch[2], cells, visited, 'average');
    }

    // Handle MIN function
    const minMatch = expression.match(/^MIN\(([A-Z]+\d+):([A-Z]+\d+)\)$/i);
    if (minMatch) {
      return evaluateRange(minMatch[1], minMatch[2], cells, visited, 'min');
    }

    // Handle MAX function
    const maxMatch = expression.match(/^MAX\(([A-Z]+\d+):([A-Z]+\d+)\)$/i);
    if (maxMatch) {
      return evaluateRange(maxMatch[1], maxMatch[2], cells, visited, 'max');
    }

    // Handle COUNT function
    const countMatch = expression.match(/^COUNT\(([A-Z]+\d+):([A-Z]+\d+)\)$/i);
    if (countMatch) {
      return evaluateRange(countMatch[1], countMatch[2], cells, visited, 'count');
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
  operation: 'sum' | 'average' | 'min' | 'max' | 'count'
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
