'use client';

import React, {
  useCallback,
  useEffect,
  useRef,
  useState,
  useMemo,
} from 'react';
import { Download, Plus } from 'lucide-react';
import {
  CellData,
  CellPosition,
  Selection,
  CELL_WIDTH,
  CELL_HEIGHT,
  HEADER_WIDTH,
  HEADER_HEIGHT,
  DEFAULT_ROWS,
  DEFAULT_COLS,
  getCellKey,
  getColumnLabel,
  getSelectionBounds,
} from '@/lib/sheet-types';
import {
  FORMULA_FUNCTIONS,
  FormulaWorkbookContext,
} from '@/lib/formula-parser';
import {
  applyClipboardPaste,
  buildClipboardText,
  clearSelectionCells,
  createClipboardPastePlan,
  parseClipboardText,
} from '@/lib/clipboard';
import { buildCsv, getExportCells } from '@/lib/csv';
import { getComputedCells } from '@/lib/sheet-cells';
import { useSheetRenderer } from '@/hooks/use-sheet-renderer';

const VERTICAL_SCROLLBAR_WIDTH = 16;
const UNDO_HISTORY_LIMIT = 100;

type HeaderTarget =
  | { type: 'column'; col: number }
  | { type: 'row'; row: number }
  | { type: 'corner' };

type SelectionMode = 'cell' | 'column' | 'row' | null;
type EditorSurface = 'toolbar' | 'inline';
type FormulaFunction = (typeof FORMULA_FUNCTIONS)[number];
type FormulaReferenceRange = { start: number; end: number };
type EditingCell = { sheetId: string; cell: CellPosition };
type FormulaSelectionState = { sheetId: string; selection: Selection };
type CutClipboardState = { selection: Selection; text: string };
type SheetHistorySnapshot = {
  cells: Map<string, CellData>;
  rowCount: number;
  selection: Selection | null;
  activeCell: CellPosition | null;
};
type SheetTabState = SheetHistorySnapshot & {
  id: string;
  name: string;
  scrollOffset: { x: number; y: number };
  undoStack: SheetHistorySnapshot[];
};

function clamp(value: number, min: number, max: number) {
  return Math.max(min, Math.min(max, value));
}

function getNavigationTarget(
  key: string,
  current: CellPosition,
  rowCount: number,
  options: { shiftKey?: boolean; enterMoves?: boolean } = {}
): CellPosition | null {
  switch (key) {
    case 'ArrowUp':
      return { row: Math.max(0, current.row - 1), col: current.col };
    case 'ArrowDown':
      return { row: Math.min(rowCount - 1, current.row + 1), col: current.col };
    case 'ArrowLeft':
      return { row: current.row, col: Math.max(0, current.col - 1) };
    case 'ArrowRight':
      return { row: current.row, col: Math.min(DEFAULT_COLS - 1, current.col + 1) };
    case 'Tab':
      return options.shiftKey
        ? { row: current.row, col: Math.max(0, current.col - 1) }
        : { row: current.row, col: Math.min(DEFAULT_COLS - 1, current.col + 1) };
    case 'Enter':
      return options.enterMoves
        ? { row: Math.min(rowCount - 1, current.row + 1), col: current.col }
        : null;
    default:
      return null;
  }
}

function getCellReference(position: CellPosition) {
  return `${getColumnLabel(position.col)}${position.row + 1}`;
}

function cloneSelection(selection: Selection): Selection {
  return {
    start: { ...selection.start },
    end: { ...selection.end },
  };
}

function getInitialSelection(): Selection {
  return {
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  };
}

function getInitialActiveCell(): CellPosition {
  return { row: 0, col: 0 };
}

function cloneCells(cells: Map<string, CellData>) {
  const next = new Map<string, CellData>();

  cells.forEach((cell, key) => {
    next.set(key, { ...cell });
  });

  return next;
}

function cloneSheetSnapshot(snapshot: SheetHistorySnapshot): SheetHistorySnapshot {
  return {
    cells: cloneCells(snapshot.cells),
    rowCount: snapshot.rowCount,
    selection: snapshot.selection ? cloneSelection(snapshot.selection) : null,
    activeCell: snapshot.activeCell ? { ...snapshot.activeCell } : null,
  };
}

function cloneUndoStack(stack: SheetHistorySnapshot[]) {
  return stack.map(cloneSheetSnapshot);
}


function getDefaultSheetCells(): Map<string, CellData> {
  const data = [
    ["Apple", "100", ""],
    ["Banana", "200", ""],
    ["Cherry", "300", ""],
    ["Orange", "400", ""],
    ["Lemon", "500", ""],
    ["Peach", "600", ""],
    ["Strawberry", "700", ""],
    ["", "", ""],
    ["", "", ""],
    ["", "", ""],
    ["", "", ""],
    ["VLOOKUP", "Orange", "=VLOOKUP(B12,A1:B10,2,FALSE)"],
    ["SUM", "", "=SUM(B1:B10)"],
    ["AVERAGE", "", "=AVERAGE(B1:B10)"],
    ["MIN", "", "=MIN(B1:B10)"],
    ["MAX", "", "=MAX(B1:B10)"],
    ["COUNT", "", "=COUNT(B1:B10)"],
    ["1+2+3+4*5", "", "=1+2+3+4*5"],
    ["'Sheet1'!A1", "", "='Sheet1'!A1"],
  ];

  const map = new Map<string, CellData>();
  for (let row = 0; row < data.length; row++) {
    for (let col = 0; col < data[row].length; col++) {
      const value = data[row][col];
      if (value && value !== "") {
        if (value.startsWith("=")) {
          map.set(`${row}:${col}`, { value: '', formula: value });
        } else {
          map.set(`${row}:${col}`, { value });
        }
      }
    }
  }

  return map;
}

function createSheetTabState(index: number): SheetTabState {
  return {
    id: index === 0 ? `example` : `sheet-${index}`,
    name: index === 0 ? `Example` : `Sheet${index}`,
    cells: new Map(),
    rowCount: DEFAULT_ROWS,
    selection: getInitialSelection(),
    activeCell: getInitialActiveCell(),
    scrollOffset: { x: 0, y: 0 },
    undoStack: [],
  };
}

function areCellDataEqual(left: CellData | undefined, right: CellData | undefined) {
  if (!left || !right) return left === right;

  return left.value === right.value && left.formula === right.formula;
}

function areCellMapsEqual(
  left: Map<string, CellData>,
  right: Map<string, CellData>
) {
  if (left.size !== right.size) return false;

  for (const [key, leftCell] of left) {
    if (!areCellDataEqual(leftCell, right.get(key))) {
      return false;
    }
  }

  return true;
}

function hasSheetContentChanged(
  previous: SheetHistorySnapshot,
  next: SheetHistorySnapshot
) {
  return (
    previous.rowCount !== next.rowCount ||
    !areCellMapsEqual(previous.cells, next.cells)
  );
}

function isUndoShortcut(e: React.KeyboardEvent) {
  return (
    (e.metaKey || e.ctrlKey) &&
    !e.shiftKey &&
    e.key.toLowerCase() === 'z'
  );
}

function escapeFormulaSheetName(sheetName: string) {
  return `'${sheetName.replace(/'/g, "''")}'`;
}

function getSelectionReference(
  selection: Selection,
  rowCount: number,
  sheetName?: string
) {
  const { startRow, endRow, startCol, endCol } = getSelectionBounds(selection);
  let reference: string;

  if (startRow === 0 && endRow === rowCount - 1) {
    const startColumn = getColumnLabel(startCol);
    const endColumn = getColumnLabel(endCol);
    reference = startColumn === endColumn
      ? `${startColumn}:${startColumn}`
      : `${startColumn}:${endColumn}`;
  } else if (startCol === 0 && endCol === DEFAULT_COLS - 1) {
    const startRowReference = String(startRow + 1);
    const endRowReference = String(endRow + 1);
    reference = startRowReference === endRowReference
      ? `${startRowReference}:${startRowReference}`
      : `${startRowReference}:${endRowReference}`;
  } else {
    const startReference = getCellReference({ row: startRow, col: startCol });
    const endReference = getCellReference({ row: endRow, col: endCol });

    reference = startReference === endReference
      ? startReference
      : `${startReference}:${endReference}`;
  }

  return sheetName ? `${escapeFormulaSheetName(sheetName)}!${reference}` : reference;
}

function isReferenceTokenCharacter(character: string) {
  return /^[A-Za-z0-9:$'! ]$/.test(character);
}

function getGeneralFormulaReferenceEditRange(
  value: string,
  start: number,
  end: number
): FormulaReferenceRange | null {
  if (start !== end) return { start, end };

  const beforeCursor = value.slice(1, start);
  const afterCursor = value.slice(start);
  const isFunctionAutocompleteText =
    /^[\sA-Za-z]*$/.test(beforeCursor) &&
    afterCursor.trim() === '' &&
    value.trim() !== '=';

  if (isFunctionAutocompleteText) return null;

  let replacementStart = start;
  let replacementEnd = end;

  while (
    replacementStart > 1 &&
    isReferenceTokenCharacter(value[replacementStart - 1])
  ) {
    replacementStart -= 1;
  }

  while (
    replacementEnd < value.length &&
    isReferenceTokenCharacter(value[replacementEnd])
  ) {
    replacementEnd += 1;
  }

  return { start: replacementStart, end: replacementEnd };
}

function getFormulaArgumentEditRange(
  value: string,
  selectionStart: number,
  selectionEnd: number
): FormulaReferenceRange | null {
  if (!value.startsWith('=')) return null;

  const start = clamp(selectionStart, 0, value.length);
  const end = clamp(selectionEnd, 0, value.length);
  let nestedCloseCount = 0;
  let openIndex = -1;

  for (let index = start - 1; index >= 0; index--) {
    const character = value[index];

    if (character === ')') {
      nestedCloseCount += 1;
    } else if (character === '(') {
      if (nestedCloseCount === 0) {
        openIndex = index;
        break;
      }

      nestedCloseCount -= 1;
    }
  }

  if (openIndex === -1) {
    return getGeneralFormulaReferenceEditRange(value, start, end);
  }

  const functionMatch = value.slice(0, openIndex).match(/([A-Za-z]+)\s*$/);
  const functionName = functionMatch?.[1]?.toUpperCase();
  const isKnownFunction = FORMULA_FUNCTIONS.some(
    (formulaFunction) => formulaFunction.name === functionName
  );

  if (!isKnownFunction) {
    return getGeneralFormulaReferenceEditRange(value, start, end);
  }

  let depth = 0;
  let closeIndex = value.length;

  for (let index = openIndex; index < value.length; index++) {
    const character = value[index];

    if (character === '(') {
      depth += 1;
    } else if (character === ')') {
      depth -= 1;

      if (depth === 0) {
        closeIndex = index;
        break;
      }
    }
  }

  const argumentStart = openIndex + 1;
  const argumentEnd = closeIndex;

  if (start < argumentStart || end > argumentEnd) return null;
  if (start !== end) return { start, end };

  let replacementStart = start;
  let replacementEnd = end;

  while (
    replacementStart > argumentStart &&
    isReferenceTokenCharacter(value[replacementStart - 1])
  ) {
    replacementStart -= 1;
  }

  while (
    replacementEnd < argumentEnd &&
    isReferenceTokenCharacter(value[replacementEnd])
  ) {
    replacementEnd += 1;
  }

  return { start: replacementStart, end: replacementEnd };
}

function completeFormulaFunctionParens(value: string) {
  if (!value.startsWith('=')) return value;

  const openFunctionParens: boolean[] = [];

  for (let index = 0; index < value.length; index++) {
    const character = value[index];

    if (character === '(') {
      const functionMatch = value.slice(0, index).match(/([A-Za-z]+)\s*$/);
      const functionName = functionMatch?.[1]?.toUpperCase();
      openFunctionParens.push(
        FORMULA_FUNCTIONS.some(
          (formulaFunction) => formulaFunction.name === functionName
        )
      );
    } else if (character === ')' && openFunctionParens.length > 0) {
      openFunctionParens.pop();
    }
  }

  const missingFunctionParens = openFunctionParens.filter(Boolean).length;
  return missingFunctionParens > 0
    ? `${value}${')'.repeat(missingFunctionParens)}`
    : value;
}

function applyCommittedValueToSnapshot(
  snapshot: SheetHistorySnapshot,
  cell: CellPosition,
  committedValue: string
) {
  const next = cloneSheetSnapshot(snapshot);
  const key = getCellKey(cell.row, cell.col);

  if (committedValue.trim() === '') {
    next.cells.delete(key);
    return next;
  }

  const isFormula = committedValue.startsWith('=');
  next.cells.set(key, {
    value: isFormula ? '' : committedValue,
    formula: isFormula ? committedValue : undefined,
  });

  return next;
}

function applyCommittedValueToSheetTab(
  sheet: SheetTabState,
  cell: CellPosition,
  committedValue: string
) {
  const previous = cloneSheetSnapshot(sheet);
  const next = applyCommittedValueToSnapshot(previous, cell, committedValue);

  if (!hasSheetContentChanged(previous, next)) {
    return sheet;
  }

  return {
    ...sheet,
    ...next,
    undoStack: [...sheet.undoStack, previous].slice(-UNDO_HISTORY_LIMIT),
  };
}

export function Sheet() {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const formulaBarRef = useRef<HTMLInputElement>(null);
  const verticalScrollbarRef = useRef<HTMLDivElement>(null);

  const [cells, setCells] = useState<Map<string, CellData>>(getDefaultSheetCells());
  const [selection, setSelection] = useState<Selection | null>(getInitialSelection());
  const [activeCell, setActiveCell] = useState<CellPosition | null>(getInitialActiveCell());
  const [scrollOffset, setScrollOffset] = useState({ x: 0, y: 0 });
  const [isEditing, setIsEditing] = useState(false);
  const [editValue, setEditValue] = useState('');
  const [canvasSize, setCanvasSize] = useState({ width: 0, height: 0 });
  const [hoveredCell, setHoveredCell] = useState<CellPosition | null>(null);
  const [isSelecting, setIsSelecting] = useState(false);
  const [selectionMode, setSelectionMode] = useState<SelectionMode>(null);
  const [rowCount, setRowCount] = useState(DEFAULT_ROWS);
  const [rowsToAdd, setRowsToAdd] = useState('1000');
  const [editorSurface, setEditorSurface] = useState<EditorSurface>('inline');
  const [selectedSuggestionIndex, setSelectedSuggestionIndex] = useState(0);
  const [editingSheetId, setEditingSheetId] = useState<string | null>(null);
  const [editingSheetName, setEditingSheetName] = useState('');
  const [editingCell, setEditingCell] = useState<EditingCell | null>(null);
  const editingInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (editingSheetId && editingInputRef.current) {
      editingInputRef.current.focus();
      editingInputRef.current.select();
    }
  }, [editingSheetId]);

  const handleSheetNameEditCommit = useCallback(() => {
    if (!editingSheetId) return;
    setSheets((currentSheets) =>
      currentSheets.map((sheet) =>
        sheet.id === editingSheetId
          ? { ...sheet, name: editingSheetName.trim() || sheet.name }
          : sheet
      )
    );
    setEditingSheetId(null);
    setEditingSheetName('');
  }, [editingSheetId, editingSheetName]);

  const handleSheetNameEditStart = useCallback((sheetId: string, currentName: string) => {
    setEditingSheetId(sheetId);
    setEditingSheetName(currentName);
  }, []);
  const [formulaSelection, setFormulaSelection] =
    useState<FormulaSelectionState | null>(null);
  const [formulaReferenceRange, setFormulaReferenceRange] = useState<FormulaReferenceRange | null>(null);
  const [cutClipboard, setCutClipboard] = useState<CutClipboardState | null>(null);
  const [sheets, setSheets] = useState<SheetTabState[]>(() => [
    createSheetTabState(0),
    createSheetTabState(1),
    createSheetTabState(2),
  ]);
  const [activeSheetId, setActiveSheetId] = useState('example');
  const sheetSequenceRef = useRef(2);
  const undoStackRef = useRef<SheetHistorySnapshot[]>([]);
  const sheetStateRef = useRef<SheetHistorySnapshot>({
    cells: new Map(),
    rowCount: DEFAULT_ROWS,
    selection: getInitialSelection(),
    activeCell: getInitialActiveCell(),
  });

  const { render } = useSheetRenderer(canvasRef.current);

  // Calculate visible rows/cols
  const visibleRows = Math.ceil((canvasSize.height - HEADER_HEIGHT) / CELL_HEIGHT) + 1;
  const visibleCols = Math.ceil((canvasSize.width - HEADER_WIDTH) / CELL_WIDTH) + 1;

  const formulaWorkbookContext = useMemo<FormulaWorkbookContext>(() => ({
    activeSheetId,
    sheets: sheets.map((sheet) => ({
      id: sheet.id,
      name: sheet.name,
      cells: sheet.id === activeSheetId ? cells : sheet.cells,
    })),
  }), [activeSheetId, cells, sheets]);

  // Evaluate all formulas
  const computedCells = useMemo(() => {
    return getComputedCells(cells, formulaWorkbookContext);
  }, [cells, formulaWorkbookContext]);

  const formulaAutocomplete = useMemo(() => {
    if (!isEditing || !editValue.startsWith('=')) {
      return { query: '', suggestions: [] as FormulaFunction[] };
    }

    const match = editValue.match(/^=\s*([A-Za-z]*)$/);
    if (!match) {
      return { query: '', suggestions: [] as FormulaFunction[] };
    }

    const query = match[1].toUpperCase();
    const suggestions = FORMULA_FUNCTIONS.filter((formulaFunction) =>
      query === '' || formulaFunction.name.startsWith(query)
    );

    return { query, suggestions };
  }, [editValue, isEditing]);

  const showFormulaAutocomplete = formulaAutocomplete.suggestions.length > 0;
  const activeFormulaSelection =
    formulaSelection?.sheetId === activeSheetId
      ? formulaSelection.selection
      : null;
  const isEditingOnActiveSheet =
    isEditing && (!editingCell || editingCell.sheetId === activeSheetId);

  const getCellsWithPendingEdit = useCallback(() => {
    const nextCells = cloneCells(cells);

    if (isEditing && editingCell?.sheetId === activeSheetId) {
      const key = getCellKey(editingCell.cell.row, editingCell.cell.col);
      const committedValue = completeFormulaFunctionParens(editValue);

      if (committedValue.trim() === '') {
        nextCells.delete(key);
      } else {
        const isFormula = committedValue.startsWith('=');
        nextCells.set(key, {
          value: isFormula ? '' : committedValue,
          formula: isFormula ? committedValue : undefined,
        });
      }
    }

    return nextCells;
  }, [activeSheetId, cells, editValue, editingCell, isEditing]);

  const syncActiveSheet = useCallback(
    (currentSheets: SheetTabState[]) =>
      currentSheets.map((sheet) => {
        if (sheet.id !== activeSheetId) {
          return sheet;
        }

        return {
          ...sheet,
          cells: getCellsWithPendingEdit(),
          rowCount,
          selection: selection ? cloneSelection(selection) : null,
          activeCell: activeCell ? { ...activeCell } : null,
          scrollOffset: { ...scrollOffset },
          undoStack: cloneUndoStack(undoStackRef.current),
        };
      }),
    [
      activeCell,
      activeSheetId,
      getCellsWithPendingEdit,
      rowCount,
      scrollOffset,
      selection,
    ]
  );

  useEffect(() => {
    sheetStateRef.current = {
      cells,
      rowCount,
      selection: selection ? cloneSelection(selection) : null,
      activeCell: activeCell ? { ...activeCell } : null,
    };
  }, [activeCell, cells, rowCount, selection]);

  useEffect(() => {
    setSheets(syncActiveSheet);
  }, [syncActiveSheet]);

  const loadSheet = useCallback((sheet: SheetTabState) => {
    const nextSnapshot = cloneSheetSnapshot(sheet);

    sheetStateRef.current = nextSnapshot;
    undoStackRef.current = cloneUndoStack(sheet.undoStack);

    setActiveSheetId(sheet.id);
    setCells(nextSnapshot.cells);
    setRowCount(nextSnapshot.rowCount);
    setSelection(nextSnapshot.selection ? cloneSelection(nextSnapshot.selection) : null);
    setActiveCell(nextSnapshot.activeCell ? { ...nextSnapshot.activeCell } : null);
    setScrollOffset({ ...sheet.scrollOffset });
    setIsEditing(false);
    setEditValue('');
    setEditingCell(null);
    setSelectedSuggestionIndex(0);
    setFormulaSelection(null);
    setFormulaReferenceRange(null);
    setCutClipboard(null);
  }, []);

  const loadSheetForFormulaReference = useCallback((sheet: SheetTabState) => {
    const nextSnapshot = cloneSheetSnapshot(sheet);

    sheetStateRef.current = nextSnapshot;
    undoStackRef.current = cloneUndoStack(sheet.undoStack);

    setActiveSheetId(sheet.id);
    setCells(nextSnapshot.cells);
    setRowCount(nextSnapshot.rowCount);
    setSelection(nextSnapshot.selection ? cloneSelection(nextSnapshot.selection) : null);
    setActiveCell(nextSnapshot.activeCell ? { ...nextSnapshot.activeCell } : null);
    setScrollOffset({ ...sheet.scrollOffset });
    setEditorSurface('toolbar');
    setSelectedSuggestionIndex(0);
    setFormulaSelection(null);
    setCutClipboard(null);
  }, []);

  const applySheetChange = useCallback(
    (getNextSnapshot: (current: SheetHistorySnapshot) => SheetHistorySnapshot) => {
      const previous = cloneSheetSnapshot(sheetStateRef.current);
      const next = cloneSheetSnapshot(getNextSnapshot(cloneSheetSnapshot(previous)));

      if (!hasSheetContentChanged(previous, next)) {
        return false;
      }

      undoStackRef.current = [...undoStackRef.current, previous].slice(
        -UNDO_HISTORY_LIMIT
      );
      sheetStateRef.current = next;

      setCells(next.cells);
      setRowCount(next.rowCount);
      setSelection(next.selection ? cloneSelection(next.selection) : null);
      setActiveCell(next.activeCell ? { ...next.activeCell } : null);

      return true;
    },
    []
  );

  const undoLastChange = useCallback(() => {
    const previous = undoStackRef.current.pop();
    if (!previous) return false;

    const restored = cloneSheetSnapshot(previous);
    sheetStateRef.current = restored;

    setCells(restored.cells);
    setRowCount(restored.rowCount);
    setSelection(restored.selection ? cloneSelection(restored.selection) : null);
    setActiveCell(restored.activeCell ? { ...restored.activeCell } : null);
    setIsEditing(false);
    setEditValue('');
    setEditingCell(null);
    setSelectedSuggestionIndex(0);
    setFormulaSelection(null);
    setFormulaReferenceRange(null);
    setCutClipboard(null);
    containerRef.current?.focus();

    return true;
  }, []);

  // Resize canvas
  useEffect(() => {
    const container = containerRef.current;
    if (!container) return;

    const handleResize = () => {
      const rect = container.getBoundingClientRect();
      setCanvasSize({
        width: Math.max(0, rect.width - VERTICAL_SCROLLBAR_WIDTH),
        height: rect.height,
      });
    };

    const resizeObserver = new ResizeObserver(handleResize);
    resizeObserver.observe(container);
    handleResize();

    return () => resizeObserver.disconnect();
  }, []);

  // Update canvas dimensions
  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const dpr = window.devicePixelRatio || 1;
    canvas.width = canvasSize.width * dpr;
    canvas.height = canvasSize.height * dpr;
    canvas.style.width = `${canvasSize.width}px`;
    canvas.style.height = `${canvasSize.height}px`;

    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.scale(dpr, dpr);
    }
  }, [canvasSize]);

  useEffect(() => {
    setSelectedSuggestionIndex(0);
  }, [formulaAutocomplete.query]);

  // Render loop
  useEffect(() => {
    render({
      cells: computedCells,
      selection,
      activeCell,
      scrollOffset,
      rowCount,
      visibleRows,
      visibleCols,
      hoveredCell,
      isEditing: isEditingOnActiveSheet,
      formulaSelection: activeFormulaSelection,
      cutSelection: cutClipboard?.selection ?? null,
    });
  }, [
    render,
    computedCells,
    selection,
    activeCell,
    scrollOffset,
    rowCount,
    visibleRows,
    visibleCols,
    hoveredCell,
    isEditingOnActiveSheet,
    activeFormulaSelection,
    cutClipboard,
    canvasSize,
  ]);

  const getCanvasPoint = useCallback((clientX: number, clientY: number) => {
    const canvas = canvasRef.current;
    if (!canvas) return null;

    const rect = canvas.getBoundingClientRect();
    return {
      x: clientX - rect.left,
      y: clientY - rect.top,
    };
  }, []);

  // Commit edit
  const commitEdit = useCallback(() => {
    const target = editingCell ?? (
      activeCell ? { sheetId: activeSheetId, cell: activeCell } : null
    );
    if (!target) return;

    const committedValue = completeFormulaFunctionParens(editValue);

    if (target.sheetId === activeSheetId) {
      applySheetChange((current) =>
        applyCommittedValueToSnapshot(current, target.cell, committedValue)
      );
    } else {
      const syncedSheets = syncActiveSheet(sheets);
      let committedSheet: SheetTabState | null = null;
      const nextSheets = syncedSheets.map((sheet) => {
        if (sheet.id !== target.sheetId) return sheet;

        committedSheet = applyCommittedValueToSheetTab(
          sheet,
          target.cell,
          committedValue
        );
        return committedSheet;
      });

      setSheets(nextSheets);
      if (committedSheet) {
        loadSheet(committedSheet);
      }
    }

    setIsEditing(false);
    setEditValue('');
    setEditingCell(null);
    setSelectedSuggestionIndex(0);
    setFormulaSelection(null);
    setFormulaReferenceRange(null);
    setCutClipboard(null);
  }, [
    activeCell,
    activeSheetId,
    applySheetChange,
    editValue,
    editingCell,
    loadSheet,
    sheets,
    syncActiveSheet,
  ]);

  const getActiveEditor = useCallback(() => {
    if (document.activeElement === formulaBarRef.current) {
      return formulaBarRef.current;
    }

    if (document.activeElement === inputRef.current) {
      return inputRef.current;
    }

    return editorSurface === 'toolbar'
      ? formulaBarRef.current
      : inputRef.current;
  }, [editorSurface]);

  const focusActiveEditor = useCallback((cursorPosition?: number) => {
    const target =
      editorSurface === 'toolbar' ||
        (editingCell && editingCell.sheetId !== activeSheetId)
        ? formulaBarRef.current
        : inputRef.current;
    if (!target) return;

    target.focus();

    if (cursorPosition !== undefined) {
      requestAnimationFrame(() => {
        target.setSelectionRange(cursorPosition, cursorPosition);
      });
    }
  }, [activeSheetId, editingCell, editorSurface]);

  const resetFormulaReferenceSelection = useCallback(() => {
    setFormulaSelection(null);
    setFormulaReferenceRange(null);
  }, []);

  const updateEditValue = useCallback((value: string) => {
    setEditValue(value);
    setFormulaSelection(null);
    setFormulaReferenceRange(null);
  }, []);

  const getCurrentFormulaArgumentRange = useCallback(() => {
    const target = getActiveEditor();
    const selectionStart = target?.selectionStart ?? editValue.length;
    const selectionEnd = target?.selectionEnd ?? selectionStart;

    return getFormulaArgumentEditRange(
      editValue,
      selectionStart,
      selectionEnd
    );
  }, [editValue, getActiveEditor]);

  const applyFormulaReferenceSelection = useCallback(
    (
      nextSelection: Selection,
      replacementRange?: FormulaReferenceRange | null
    ) => {
      const target = getActiveEditor();
      const selectionStart = target?.selectionStart ?? editValue.length;
      const selectionEnd = target?.selectionEnd ?? selectionStart;
      const range =
        replacementRange ??
        getFormulaArgumentEditRange(editValue, selectionStart, selectionEnd) ??
        formulaReferenceRange;

      if (!range) return false;

      const originSheetId = editingCell?.sheetId ?? activeSheetId;
      const referenceSheet = sheets.find((sheet) => sheet.id === activeSheetId);
      const referenceSheetName =
        activeSheetId !== originSheetId ? referenceSheet?.name : undefined;
      const reference = getSelectionReference(
        nextSelection,
        rowCount,
        referenceSheetName
      );
      const nextValue =
        editValue.slice(0, range.start) +
        reference +
        editValue.slice(range.end);
      const cursorPosition = range.start + reference.length;

      setEditValue(nextValue);
      if (!editingCell && activeCell) {
        setEditingCell({ sheetId: activeSheetId, cell: { ...activeCell } });
      }
      setFormulaSelection({
        sheetId: activeSheetId,
        selection: cloneSelection(nextSelection),
      });
      setFormulaReferenceRange({ start: range.start, end: cursorPosition });
      setSelectedSuggestionIndex(0);
      setIsEditing(true);
      focusActiveEditor(cursorPosition);
      return true;
    },
    [
      editValue,
      activeCell,
      activeSheetId,
      editingCell,
      focusActiveEditor,
      formulaReferenceRange,
      getActiveEditor,
      rowCount,
      sheets,
    ]
  );

  const applyFormulaSuggestion = useCallback((name: string) => {
    const nextValue = `=${name}()`;
    if (!editingCell && activeCell) {
      setEditingCell({ sheetId: activeSheetId, cell: { ...activeCell } });
    }
    setEditValue(nextValue);
    setIsEditing(true);
    setSelectedSuggestionIndex(0);
    setFormulaSelection(null);
    setFormulaReferenceRange({
      start: nextValue.length - 1,
      end: nextValue.length - 1,
    });
    focusActiveEditor(nextValue.length - 1);
  }, [activeCell, activeSheetId, editingCell, focusActiveEditor]);

  // Get cell position from mouse coordinates
  const getCellFromMouse = useCallback(
    (clientX: number, clientY: number): CellPosition | null => {
      const point = getCanvasPoint(clientX, clientY);
      if (!point) return null;

      const { x, y } = point;

      if (x < HEADER_WIDTH || y < HEADER_HEIGHT) return null;

      const col = Math.floor((x - HEADER_WIDTH + scrollOffset.x) / CELL_WIDTH);
      const row = Math.floor((y - HEADER_HEIGHT + scrollOffset.y) / CELL_HEIGHT);

      if (col < 0 || col >= DEFAULT_COLS || row < 0 || row >= rowCount) {
        return null;
      }

      return { row, col };
    },
    [getCanvasPoint, scrollOffset, rowCount]
  );

  const getColumnFromMouse = useCallback(
    (clientX: number): number | null => {
      const point = getCanvasPoint(clientX, 0);
      if (!point) return null;

      const col = Math.floor((point.x - HEADER_WIDTH + scrollOffset.x) / CELL_WIDTH);
      return clamp(col, 0, DEFAULT_COLS - 1);
    },
    [getCanvasPoint, scrollOffset.x]
  );

  const getRowFromMouse = useCallback(
    (clientY: number): number | null => {
      const point = getCanvasPoint(0, clientY);
      if (!point) return null;

      const row = Math.floor((point.y - HEADER_HEIGHT + scrollOffset.y) / CELL_HEIGHT);
      return clamp(row, 0, rowCount - 1);
    },
    [getCanvasPoint, scrollOffset.y, rowCount]
  );

  const selectColumns = useCallback(
    (startCol: number, endCol: number) => {
      const active = { row: 0, col: startCol };
      setActiveCell(active);
      setSelection({
        start: active,
        end: { row: rowCount - 1, col: endCol },
      });
    },
    [rowCount]
  );

  const selectRows = useCallback((startRow: number, endRow: number) => {
    const active = { row: startRow, col: 0 };
    setActiveCell(active);
    setSelection({
      start: active,
      end: { row: endRow, col: DEFAULT_COLS - 1 },
    });
  }, []);

  const getHeaderFromMouse = useCallback(
    (clientX: number, clientY: number): HeaderTarget | null => {
      const point = getCanvasPoint(clientX, clientY);
      if (!point) return null;

      const { x, y } = point;

      if (x < 0 || y < 0) return null;

      if (x < HEADER_WIDTH && y < HEADER_HEIGHT) {
        return { type: 'corner' };
      }

      if (y < HEADER_HEIGHT) {
        const col = Math.floor((x - HEADER_WIDTH + scrollOffset.x) / CELL_WIDTH);
        if (col >= 0 && col < DEFAULT_COLS) {
          return { type: 'column', col };
        }
      }

      if (x < HEADER_WIDTH) {
        const row = Math.floor((y - HEADER_HEIGHT + scrollOffset.y) / CELL_HEIGHT);
        if (row >= 0 && row < rowCount) {
          return { type: 'row', row };
        }
      }

      return null;
    },
    [getCanvasPoint, scrollOffset, rowCount]
  );

  // Handle mouse down
  const handleMouseDown = useCallback(
    (e: React.MouseEvent) => {
      const formulaArgumentRange = isEditing
        ? getCurrentFormulaArgumentRange()
        : null;
      const pos = getCellFromMouse(e.clientX, e.clientY);
      const header = getHeaderFromMouse(e.clientX, e.clientY);

      if (formulaArgumentRange && header) {
        e.preventDefault();
        e.stopPropagation();

        if (header.type === 'column') {
          const nextSelection = {
            start: { row: 0, col: header.col },
            end: { row: rowCount - 1, col: header.col },
          };

          setSelectionMode('column');
          setIsSelecting(true);
          setHoveredCell(null);
          applyFormulaReferenceSelection(nextSelection, formulaArgumentRange);
        } else if (header.type === 'row') {
          const nextSelection = {
            start: { row: header.row, col: 0 },
            end: { row: header.row, col: DEFAULT_COLS - 1 },
          };

          setSelectionMode('row');
          setIsSelecting(true);
          setHoveredCell(null);
          applyFormulaReferenceSelection(nextSelection, formulaArgumentRange);
        }

        return;
      }

      if (formulaArgumentRange && pos) {
        e.preventDefault();
        e.stopPropagation();
        const nextSelection = { start: pos, end: pos };
        setSelectionMode('cell');
        setIsSelecting(true);
        setHoveredCell(null);
        applyFormulaReferenceSelection(nextSelection, formulaArgumentRange);
        return;
      }

      containerRef.current?.focus();

      if (header) {
        if (isEditing) {
          commitEdit();
        }

        if (header.type === 'column') {
          const startCol = e.shiftKey && activeCell ? activeCell.col : header.col;
          selectColumns(startCol, header.col);
          setSelectionMode('column');
          setIsSelecting(true);
        } else if (header.type === 'row') {
          const startRow = e.shiftKey && activeCell ? activeCell.row : header.row;
          selectRows(startRow, header.row);
          setSelectionMode('row');
          setIsSelecting(true);
        } else {
          const active = { row: 0, col: 0 };
          setActiveCell(active);
          setSelection({
            start: active,
            end: { row: rowCount - 1, col: DEFAULT_COLS - 1 },
          });
          setSelectionMode(null);
          setIsSelecting(false);
        }

        setIsEditing(false);
        setEditingCell(null);
        setHoveredCell(null);
        return;
      }

      if (!pos) return;

      // Commit any pending edit
      if (isEditing) {
        commitEdit();
      }

      setActiveCell(pos);
      setSelection({ start: pos, end: pos });
      setSelectionMode('cell');
      setIsSelecting(true);
      setIsEditing(false);
      setEditingCell(null);
    },
    [
      getHeaderFromMouse,
      getCellFromMouse,
      isEditing,
      getCurrentFormulaArgumentRange,
      applyFormulaReferenceSelection,
      commitEdit,
      activeCell,
      rowCount,
      selectColumns,
      selectRows,
    ]
  );

  // Handle mouse move
  const handleMouseMove = useCallback(
    (e: React.MouseEvent) => {
      const pos = getCellFromMouse(e.clientX, e.clientY);

      if (isEditing && activeFormulaSelection && selectionMode === 'column') {
        const col = getColumnFromMouse(e.clientX);
        setHoveredCell(null);

        if (isSelecting && col !== null) {
          applyFormulaReferenceSelection(
            {
              start: activeFormulaSelection.start,
              end: { row: rowCount - 1, col },
            },
            formulaReferenceRange
          );
        }

        return;
      }

      if (isEditing && activeFormulaSelection && selectionMode === 'row') {
        const row = getRowFromMouse(e.clientY);
        setHoveredCell(null);

        if (isSelecting && row !== null) {
          applyFormulaReferenceSelection(
            {
              start: activeFormulaSelection.start,
              end: { row, col: DEFAULT_COLS - 1 },
            },
            formulaReferenceRange
          );
        }

        return;
      }

      if (isEditing && activeFormulaSelection && selectionMode === 'cell') {
        setHoveredCell(pos);

        if (isSelecting && pos) {
          applyFormulaReferenceSelection(
            { start: activeFormulaSelection.start, end: pos },
            formulaReferenceRange
          );
        }

        return;
      }

      if (!isSelecting || !selection) {
        setHoveredCell(pos);
        return;
      }

      if (selectionMode === 'column') {
        const col = getColumnFromMouse(e.clientX);
        if (col !== null) {
          setHoveredCell(null);
          setSelection({
            start: selection.start,
            end: { row: rowCount - 1, col },
          });
        }
        return;
      }

      if (selectionMode === 'row') {
        const row = getRowFromMouse(e.clientY);
        if (row !== null) {
          setHoveredCell(null);
          setSelection({
            start: selection.start,
            end: { row, col: DEFAULT_COLS - 1 },
          });
        }
        return;
      }

      setHoveredCell(pos);
      if (pos) {
        setSelection({
          start: selection.start,
          end: pos,
        });
      }
    },
    [
      getCellFromMouse,
      getColumnFromMouse,
      getRowFromMouse,
      activeFormulaSelection,
      applyFormulaReferenceSelection,
      formulaReferenceRange,
      isEditing,
      isSelecting,
      selection,
      selectionMode,
      rowCount,
    ]
  );

  // Handle mouse up
  const handleMouseUp = useCallback(() => {
    setIsSelecting(false);
    setSelectionMode(null);
  }, []);

  // Handle double click to edit
  const handleDoubleClick = useCallback(
    (e: React.MouseEvent) => {
      if (isEditing && getCurrentFormulaArgumentRange()) {
        e.preventDefault();
        e.stopPropagation();
        return;
      }

      const pos = getCellFromMouse(e.clientX, e.clientY);
      if (!pos) return;

      setActiveCell(pos);
      setSelection({ start: pos, end: pos });
      setIsEditing(true);
      setEditingCell({ sheetId: activeSheetId, cell: { ...pos } });
      setEditorSurface('inline');
      resetFormulaReferenceSelection();

      const key = getCellKey(pos.row, pos.col);
      const cell = cells.get(key);
      setEditValue(cell?.formula || cell?.value || '');
    },
    [
      getCellFromMouse,
      activeSheetId,
      cells,
      getCurrentFormulaArgumentRange,
      isEditing,
      resetFormulaReferenceSelection,
    ]
  );

  const moveActiveCell = useCallback(
    (position: CellPosition, extendSelection = false) => {
      const newRow = clamp(position.row, 0, rowCount - 1);
      const newCol = clamp(position.col, 0, DEFAULT_COLS - 1);
      const newPos = { row: newRow, col: newCol };

      setActiveCell(newPos);
      setSelection((current) => {
        if (extendSelection && current) {
          return { start: current.start, end: newPos };
        }

        return { start: newPos, end: newPos };
      });

      const cellX = newCol * CELL_WIDTH;
      const cellY = newRow * CELL_HEIGHT;
      const viewWidth = Math.max(0, canvasSize.width - HEADER_WIDTH);
      const viewHeight = Math.max(0, canvasSize.height - HEADER_HEIGHT);
      const maxX = Math.max(0, DEFAULT_COLS * CELL_WIDTH - viewWidth);
      const maxY = Math.max(0, rowCount * CELL_HEIGHT - viewHeight);

      setScrollOffset((prev) => {
        let newX = prev.x;
        let newY = prev.y;

        if (cellX < prev.x) {
          newX = cellX;
        } else if (cellX + CELL_WIDTH > prev.x + viewWidth) {
          newX = cellX + CELL_WIDTH - viewWidth;
        }

        if (cellY < prev.y) {
          newY = cellY;
        } else if (cellY + CELL_HEIGHT > prev.y + viewHeight) {
          newY = cellY + CELL_HEIGHT - viewHeight;
        }

        return {
          x: clamp(newX, 0, maxX),
          y: clamp(newY, 0, maxY),
        };
      });
    },
    [canvasSize, rowCount]
  );

  const handleFormulaReferenceKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      if (
        !isEditing ||
        showFormulaAutocomplete ||
        !e.key.startsWith('Arrow')
      ) {
        return false;
      }

      const formulaArgumentRange = getCurrentFormulaArgumentRange();
      if (!formulaArgumentRange) return false;

      const currentSelection =
        activeFormulaSelection ??
        (activeCell ? { start: activeCell, end: activeCell } : null);
      if (!currentSelection) return false;

      const nextPosition = getNavigationTarget(
        e.key,
        currentSelection.end,
        rowCount
      );
      if (!nextPosition) return false;

      e.preventDefault();
      e.stopPropagation();

      const nextSelection = e.shiftKey
        ? { start: currentSelection.start, end: nextPosition }
        : { start: nextPosition, end: nextPosition };

      applyFormulaReferenceSelection(
        nextSelection,
        formulaArgumentRange
      );
      setSelectionMode('cell');
      return true;
    },
    [
      activeCell,
      activeFormulaSelection,
      applyFormulaReferenceSelection,
      getCurrentFormulaArgumentRange,
      isEditing,
      rowCount,
      showFormulaAutocomplete,
    ]
  );

  const commitEditAndNavigate = useCallback(
    (e: React.KeyboardEvent) => {
      const navigationCell = editingCell?.cell ?? activeCell;
      if (!navigationCell) return false;

      if (showFormulaAutocomplete) {
        return false;
      }

      const navigationSheet =
        editingCell && editingCell.sheetId !== activeSheetId
          ? sheets.find((sheet) => sheet.id === editingCell.sheetId)
          : null;
      const navigationRowCount = navigationSheet?.rowCount ?? rowCount;
      const nextPosition = getNavigationTarget(e.key, navigationCell, navigationRowCount, {
        shiftKey: e.shiftKey,
        enterMoves: true,
      });

      if (!nextPosition) return false;

      e.preventDefault();
      commitEdit();
      if (editingCell && editingCell.sheetId !== activeSheetId) {
        containerRef.current?.focus();
        return true;
      }
      moveActiveCell(nextPosition);
      containerRef.current?.focus();
      return true;
    },
    [
      activeCell,
      activeSheetId,
      commitEdit,
      editingCell,
      moveActiveCell,
      rowCount,
      sheets,
      showFormulaAutocomplete,
    ]
  );

  const handleSuggestionNavigation = useCallback((e: React.KeyboardEvent) => {
    if (!showFormulaAutocomplete) {
      return false;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      e.stopPropagation();
      setSelectedSuggestionIndex((current) =>
        (current + 1) % formulaAutocomplete.suggestions.length
      );
      return true;
    }

    if (e.key === 'ArrowUp') {
      e.preventDefault();
      e.stopPropagation();
      setSelectedSuggestionIndex((current) =>
        (current - 1 + formulaAutocomplete.suggestions.length) %
        formulaAutocomplete.suggestions.length
      );
      return true;
    }

    if (e.key === 'Tab' || e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      const suggestion = formulaAutocomplete.suggestions[selectedSuggestionIndex];
      if (suggestion) {
        applyFormulaSuggestion(suggestion.name);
      }
      return true;
    }

    return false;
  }, [applyFormulaSuggestion, formulaAutocomplete.suggestions, selectedSuggestionIndex, showFormulaAutocomplete]);

  // Handle keyboard navigation
  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      if (isUndoShortcut(e) && !isEditing) {
        e.preventDefault();
        undoLastChange();
        return;
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'a' && !isEditing) {
        e.preventDefault();
        const start = { row: 0, col: 0 };
        const end = { row: rowCount - 1, col: DEFAULT_COLS - 1 };
        setActiveCell(start);
        setSelection({ start, end });
        return;
      }

      if (!activeCell) return;

      const { row, col } = activeCell;

      if (isEditing) {
        if (handleFormulaReferenceKeyDown(e)) {
          return;
        }

        if (handleSuggestionNavigation(e)) {
          return;
        }

        if (commitEditAndNavigate(e)) {
          return;
        }

        if (e.key === 'Escape') {
          setIsEditing(false);
          setEditValue('');
          setEditingCell(null);
          resetFormulaReferenceSelection();
          containerRef.current?.focus();
        }
        return;
      }

      const nextPosition = getNavigationTarget(e.key, activeCell, rowCount, {
        shiftKey: e.shiftKey,
      });

      if (nextPosition) {
        e.preventDefault();
        if (e.key === 'Tab') {
          moveActiveCell(nextPosition, false);
        } else {
          moveActiveCell(nextPosition, e.shiftKey);
        }
        return;
      }

      switch (e.key) {
        case 'Escape':
          setCutClipboard(null);
          return;
        case 'Enter': {
          e.preventDefault();
          setIsEditing(true);
          setEditingCell({ sheetId: activeSheetId, cell: { row, col } });
          setEditorSurface('inline');
          resetFormulaReferenceSelection();
          const key = getCellKey(row, col);
          const cell = cells.get(key);
          setEditValue(cell?.formula || cell?.value || '');
          return;
        }
        case 'Delete':
        case 'Backspace':
          if (!isEditing) {
            e.preventDefault();
            // Delete selected cells
            if (selection) {
              applySheetChange((current) => {
                const next = cloneSheetSnapshot(current);
                const startRow = Math.min(selection.start.row, selection.end.row);
                const endRow = Math.max(selection.start.row, selection.end.row);
                const startCol = Math.min(selection.start.col, selection.end.col);
                const endCol = Math.max(selection.start.col, selection.end.col);

                for (let r = startRow; r <= endRow; r++) {
                  for (let c = startCol; c <= endCol; c++) {
                    next.cells.delete(getCellKey(r, c));
                  }
                }
                return next;
              });
              setCutClipboard(null);
            }
          }
          return;
        default:
          // Start editing on any printable character
          if (e.key.length === 1 && !e.ctrlKey && !e.metaKey) {
            e.preventDefault();
            setIsEditing(true);
            setEditingCell({ sheetId: activeSheetId, cell: { row, col } });
            setEditorSurface('inline');
            updateEditValue(e.key);
            return;
          }
          return;
      }
    },
    [
      activeCell,
      activeSheetId,
      undoLastChange,
      isEditing,
      selection,
      cells,
      applySheetChange,
      commitEditAndNavigate,
      moveActiveCell,
      rowCount,
      handleSuggestionNavigation,
      handleFormulaReferenceKeyDown,
      resetFormulaReferenceSelection,
      updateEditValue,
      setCutClipboard,
    ]
  );

  const handleCopy = useCallback(
    (e: React.ClipboardEvent<HTMLDivElement>) => {
      if (isEditing || !selection) return;

      e.preventDefault();
      e.clipboardData.setData('text/plain', buildClipboardText(selection, cells));
      setCutClipboard(null);
    },
    [cells, isEditing, selection]
  );

  const handleCut = useCallback(
    (e: React.ClipboardEvent<HTMLDivElement>) => {
      if (isEditing || !selection) return;

      e.preventDefault();
      const clipboardText = buildClipboardText(selection, cells);
      e.clipboardData.setData('text/plain', clipboardText);
      setCutClipboard({
        selection: cloneSelection(selection),
        text: clipboardText,
      });
    },
    [cells, isEditing, selection]
  );

  const handlePaste = useCallback(
    (e: React.ClipboardEvent<HTMLDivElement>) => {
      if (isEditing || !activeCell) return;

      const clipboardText = e.clipboardData.getData('text/plain');
      if (clipboardText === '') return;

      const pastedRows = parseClipboardText(clipboardText);
      const pastePlan = createClipboardPastePlan({
        activeCell,
        selection,
        pastedRows,
        rowCount,
      });

      if (!pastePlan) return;

      e.preventDefault();
      resetFormulaReferenceSelection();
      const cutClipboardForPaste =
        cutClipboard?.text === clipboardText ? cutClipboard : null;
      const nextSelection = {
        start: { ...pastePlan.pasteStart },
        end: { ...pastePlan.pastedEnd },
      };

      applySheetChange((current) => {
        const nextCells = cutClipboardForPaste
          ? clearSelectionCells(current.cells, cutClipboardForPaste.selection)
          : current.cells;

        return {
          ...current,
          cells: applyClipboardPaste(nextCells, pastedRows, pastePlan),
          rowCount: pastePlan.nextRowCount,
          activeCell: { ...pastePlan.pasteStart },
          selection: nextSelection,
        };
      });

      setActiveCell(pastePlan.pasteStart);
      setSelection(nextSelection);
      sheetStateRef.current = {
        ...sheetStateRef.current,
        activeCell: { ...pastePlan.pasteStart },
        selection: cloneSelection(nextSelection),
      };
      setCutClipboard(null);
      containerRef.current?.focus();
    },
    [
      activeCell,
      applySheetChange,
      cutClipboard,
      isEditing,
      resetFormulaReferenceSelection,
      rowCount,
      selection,
    ]
  );

  const handleAddRows = useCallback(() => {
    const amount = Number.parseInt(rowsToAdd, 10);
    if (!Number.isFinite(amount) || amount < 1) return;

    applySheetChange((current) => ({
      ...current,
      rowCount: current.rowCount + amount,
    }));
  }, [applySheetChange, rowsToAdd]);

  const handleSelectSheet = useCallback(
    (sheetId: string) => {
      if (sheetId === activeSheetId) {
        if (isEditing && getCurrentFormulaArgumentRange()) {
          focusActiveEditor();
        } else {
          containerRef.current?.focus();
        }
        return;
      }

      const syncedSheets = syncActiveSheet(sheets);
      const targetSheet = syncedSheets.find((sheet) => sheet.id === sheetId);
      if (!targetSheet) return;

      setSheets(syncedSheets);

      if (isEditing && getCurrentFormulaArgumentRange()) {
        loadSheetForFormulaReference(targetSheet);
        requestAnimationFrame(() => formulaBarRef.current?.focus());
        return;
      }

      loadSheet(targetSheet);
      requestAnimationFrame(() => containerRef.current?.focus());
    },
    [
      activeSheetId,
      focusActiveEditor,
      getCurrentFormulaArgumentRange,
      isEditing,
      loadSheet,
      loadSheetForFormulaReference,
      sheets,
      syncActiveSheet,
    ]
  );

  const handleAddSheet = useCallback(() => {
    const nextIndex = sheetSequenceRef.current + 1;
    const nextSheet = createSheetTabState(nextIndex);

    sheetSequenceRef.current = nextIndex;
    setSheets((currentSheets) => [...syncActiveSheet(currentSheets), nextSheet]);
    loadSheet(nextSheet);
    requestAnimationFrame(() => containerRef.current?.focus());
  }, [loadSheet, syncActiveSheet]);

  const handleExportCsv = useCallback(() => {
    const exportCells = getExportCells(cells, activeCell, isEditing, editValue);
    const exportContext = {
      activeSheetId,
      sheets: formulaWorkbookContext.sheets.map((sheet) => ({
        ...sheet,
        cells: sheet.id === activeSheetId ? exportCells : sheet.cells,
      })),
    };
    const csv = buildCsv(exportCells, rowCount, exportContext);
    const blob = new Blob([`\uFEFF${csv}`], {
      type: 'text/csv;charset=utf-8;',
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `sheets-${new Date().toISOString().slice(0, 10)}.csv`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);

    if (isEditing) {
      commitEdit();
      containerRef.current?.focus();
    }
  }, [
    activeCell,
    activeSheetId,
    cells,
    commitEdit,
    editValue,
    formulaWorkbookContext,
    isEditing,
    rowCount,
  ]);

  const maxScrollX = Math.max(
    0,
    DEFAULT_COLS * CELL_WIDTH - (canvasSize.width - HEADER_WIDTH)
  );
  const maxScrollY = Math.max(
    0,
    rowCount * CELL_HEIGHT - (canvasSize.height - HEADER_HEIGHT)
  );

  useEffect(() => {
    setScrollOffset((prev) => {
      const next = {
        x: clamp(prev.x, 0, maxScrollX),
        y: clamp(prev.y, 0, maxScrollY),
      };

      return next.x === prev.x && next.y === prev.y ? prev : next;
    });
  }, [maxScrollX, maxScrollY]);

  // Handle scroll (wheel) with passive: false
  useEffect(() => {
    const container = containerRef.current;
    if (!container) return;

    const handleWheel = (e: WheelEvent) => {
      e.preventDefault();
      setScrollOffset((prev) => ({
        x: Math.max(0, Math.min(maxScrollX, prev.x + e.deltaX)),
        y: Math.max(0, Math.min(maxScrollY, prev.y + e.deltaY)),
      }));
    };
    container.addEventListener('wheel', handleWheel, { passive: false });
    return () => container.removeEventListener('wheel', handleWheel);
  }, [maxScrollX, maxScrollY]);

  useEffect(() => {
    const scrollbar = verticalScrollbarRef.current;
    if (!scrollbar || Math.abs(scrollbar.scrollTop - scrollOffset.y) < 1) return;

    scrollbar.scrollTop = scrollOffset.y;
  }, [scrollOffset.y]);

  // Focus input when editing
  useEffect(() => {
    if (!isEditing) {
      return;
    }

    if (
      (editorSurface === 'toolbar' || !isEditingOnActiveSheet) &&
      formulaBarRef.current
    ) {
      formulaBarRef.current.focus();
      return;
    }

    if (editorSurface === 'inline' && inputRef.current) {
      inputRef.current.focus();
    }
  }, [editorSurface, isEditing, isEditingOnActiveSheet]);

  // Calculate edit input position
  const editInputStyle = useMemo(() => {
    const editingPosition =
      editingCell?.sheetId === activeSheetId ? editingCell.cell : activeCell;
    if (!editingPosition || !isEditingOnActiveSheet) return { display: 'none' };

    const x =
      HEADER_WIDTH +
      editingPosition.col * CELL_WIDTH -
      scrollOffset.x;
    const y =
      HEADER_HEIGHT +
      editingPosition.row * CELL_HEIGHT -
      scrollOffset.y;

    if (x < HEADER_WIDTH || y < HEADER_HEIGHT) {
      return { display: 'none' };
    }

    return {
      display: 'block',
      left: x,
      top: y - 2,
      width: CELL_WIDTH + 1,
      height: CELL_HEIGHT + 1,
    };
  }, [activeCell, activeSheetId, editingCell, isEditingOnActiveSheet, scrollOffset]);

  // Get display value for active cell
  const activeCellDisplay = useMemo(() => {
    if (!activeCell) return '';
    const key = getCellKey(activeCell.row, activeCell.col);
    const cell = computedCells.get(key);
    if (!cell) return '';
    return cell.formula || cell.value;
  }, [activeCell, computedCells]);

  // Get computed value for active cell
  const activeCellValue = useMemo(() => {
    if (!activeCell) return '';
    const key = getCellKey(activeCell.row, activeCell.col);
    const cell = computedCells.get(key);
    if (!cell) return '';
    return cell.computedValue !== undefined ? String(cell.computedValue) : cell.value;
  }, [activeCell, computedCells]);

  const autocompleteMenu = showFormulaAutocomplete ? (
    <div className="absolute left-0 top-full z-20 mt-1 max-h-128 min-w-[200px] overflow-auto rounded-md border border-border bg-card shadow-lg">
      {formulaAutocomplete.suggestions.map((suggestion, index) => {
        const isSelected = index === selectedSuggestionIndex;

        return (
          <button
            key={suggestion.name}
            type="button"
            onMouseDown={(e) => {
              e.preventDefault();
              applyFormulaSuggestion(suggestion.name);
            }}
            className={`flex w-full flex-col items-start gap-0.5 px-3 py-2 text-left ${isSelected ? 'bg-muted' : 'hover:bg-muted/70'
              }`}
          >
            <div className="w-full">
              <div className="flex flex-row items-center">
                <span className="text-sm font-medium text-foreground min-w-[90px]">
                  {suggestion.name}
                </span>
                <span className="text-xs font-mono text-muted-foreground ml-2">
                  {suggestion.example}
                </span>
              </div>
              <div className="block text-xs text-muted-foreground mt-0.5 pl-0">
                {suggestion.description}
              </div>
            </div>
          </button>
        );
      })}
    </div>
  ) : null;

  return (
    <div className="flex h-full min-h-0 flex-col bg-card">
      {/* Toolbar */}
      <div className="flex items-center gap-1 bg-secondary/50 px-3 py-1">
        <div className="flex items-center gap-1 h-8 rounded border border-border bg-card px-2 text-xs font-mono font-medium min-w-[92px]">
          {(() => {
            if (selection && (selection.start.row !== selection.end.row || selection.start.col !== selection.end.col)) {
              const startRow = Math.min(selection.start.row, selection.end.row);
              const endRow = Math.max(selection.start.row, selection.end.row);
              const startCol = Math.min(selection.start.col, selection.end.col);
              const endCol = Math.max(selection.start.col, selection.end.col);
              return `${getColumnLabel(startCol)}${startRow + 1}:${getColumnLabel(endCol)}${endRow + 1}`;
            } else if (activeCell) {
              return `${getColumnLabel(activeCell.col)}${activeCell.row + 1}`;
            } else {
              return '';
            }
          })()}
        </div>
        <div className="relative flex-1">
          <input
            ref={formulaBarRef}
            type="text"
            value={isEditing ? editValue : activeCellDisplay}
            onFocus={() => setEditorSurface('toolbar')}
            onChange={(e) => {
              setEditorSurface('toolbar');
              if (isEditing) {
                updateEditValue(e.target.value);
              } else if (activeCell) {
                setIsEditing(true);
                setEditingCell({
                  sheetId: activeSheetId,
                  cell: { ...activeCell },
                });
                updateEditValue(e.target.value);
              }
            }}
            onKeyDown={(e) => {
              if (isUndoShortcut(e) && !isEditing) {
                e.preventDefault();
                undoLastChange();
                return;
              }

              if (handleFormulaReferenceKeyDown(e)) {
                return;
              }

              if (handleSuggestionNavigation(e)) {
                return;
              }

              if (isEditing && e.key.startsWith('Arrow') && commitEditAndNavigate(e)) {
                return;
              }

              if (e.key === 'Enter') {
                e.preventDefault();
                commitEdit();
                containerRef.current?.focus();
              } else if (e.key === 'Escape') {
                setIsEditing(false);
                setEditValue('');
                setEditingCell(null);
                resetFormulaReferenceSelection();
                containerRef.current?.focus();
              }
            }}
            className="w-full h-8 rounded border border-border bg-card px-2 text-xs focus:border-primary focus:outline-none focus:ring-1 focus:ring-primary"
            style={{ minHeight: 0, boxSizing: 'border-box' }}
          />
          {editorSurface === 'toolbar' && autocompleteMenu}
        </div>
        {activeCell && (
          <div className="text-xs text-muted-foreground">
            {activeCellValue !== activeCellDisplay && (
              <span className="rounded bg-muted px-2 py-1">
                = {activeCellValue}
              </span>
            )}
          </div>
        )}
        <button
          type="button"
          onClick={handleExportCsv}
          className="inline-flex flex-shrink-0 items-center gap-2 h-8 rounded border border-border bg-card px-3 text-xs font-medium text-foreground hover:bg-muted focus:outline-none focus:ring-1 focus:ring-primary"
          aria-label="Export CSV"
        >
          <Download className="h-4 w-4" aria-hidden="true" />
          Export
        </button>
      </div>

      {/* Canvas Container */}
      <div
        ref={containerRef}
        className="relative min-h-0 flex-1 overflow-hidden outline-none"
        tabIndex={0}
        onKeyDown={handleKeyDown}
        onCopy={handleCopy}
        onCut={handleCut}
        onPaste={handlePaste}
      >
        <canvas
          ref={canvasRef}
          className="cursor-cell"
          onMouseDown={handleMouseDown}
          onMouseMove={handleMouseMove}
          onMouseUp={handleMouseUp}
          onMouseLeave={() => {
            setHoveredCell(null);
            setIsSelecting(false);
            setSelectionMode(null);
          }}
          onDoubleClick={handleDoubleClick}
        />

        <div
          className="absolute right-0 top-0 border-b border-l border-border bg-[#f8fafc] border-t-1"
          style={{
            width: VERTICAL_SCROLLBAR_WIDTH,
            height: HEADER_HEIGHT + 1,
          }}
        />
        <div
          ref={verticalScrollbarRef}
          className="absolute bottom-0 right-0 overflow-y-scroll border-l border-border bg-secondary/50"
          style={{
            top: HEADER_HEIGHT,
            width: VERTICAL_SCROLLBAR_WIDTH,
          }}
          onScroll={(e) => {
            const nextY = Math.max(0, Math.min(maxScrollY, e.currentTarget.scrollTop));
            setScrollOffset((prev) => (
              prev.y === nextY ? prev : { ...prev, y: nextY }
            ));
          }}
        >
          <div style={{ height: rowCount * CELL_HEIGHT }} />
        </div>

        {/* Inline Editor */}
        {isEditingOnActiveSheet && (
          <div
            className="absolute"
            style={editInputStyle as React.CSSProperties}
          >
            <input
              ref={inputRef}
              type="text"
              value={editValue}
              onFocus={() => setEditorSurface('inline')}
              onChange={(e) => updateEditValue(e.target.value)}
              onKeyDown={(e) => {
                if (handleFormulaReferenceKeyDown(e)) {
                  return;
                }

                if (handleSuggestionNavigation(e)) {
                  return;
                }

                if (commitEditAndNavigate(e)) {
                  e.stopPropagation();
                  return;
                }

                if (e.key === 'Escape') {
                  e.stopPropagation();
                  setIsEditing(false);
                  setEditValue('');
                  setEditingCell(null);
                  resetFormulaReferenceSelection();
                  containerRef.current?.focus();
                }
              }}
              onBlur={() => {
                commitEdit();
              }}
              className="h-full w-full border-2 border-transparent bg-card px-1 text-sm outline-none focus:ring-2 focus:ring-blue-400/40 focus:border-blue-400"
            />
            {editorSurface === 'inline' && autocompleteMenu}
          </div>
        )}
      </div>

      {/* Status Bar */}
      <div className="sticky bottom-0 z-10 flex items-center border-t border-border bg-secondary/50 px-3 py-2 text-xs text-muted-foreground">
        <div className="flex min-w-0 items-center gap-2">
          <div className="flex shrink-0 items-center gap-2">
            <button
              type="button"
              onClick={handleAddRows}
              className="rounded bg-card px-2 py-1 text-xs font-medium text-foreground hover:bg-primary hover:text-white focus:outline-none focus:ring-1 focus:ring-blue-500 text-left transition-colors"
            >
              Add
            </button>

            <input
              type="number"
              min="1"
              step="1"
              value={rowsToAdd}
              onChange={(e) => setRowsToAdd(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  handleAddRows();
                }
              }}
              aria-label="Add Lines"
              className="no-spinner h-6 w-14 rounded border border-border bg-card px-2 text-xs text-foreground focus:border-primary focus:outline-none focus:ring-1 focus:ring-primary"
            />

            <span>rows</span>
          </div>

          <div className="h-5 w-px shrink-0 bg-border" aria-hidden="true" />

          <button
            type="button"
            onClick={handleAddSheet}
            className="inline-flex h-6 w-6 shrink-0 items-center justify-center rounded border border-border bg-card text-foreground hover:bg-muted focus:outline-none focus:ring-1 focus:ring-primary"
            aria-label="Add Sheet"
            title="Add Sheet"
          >
            <Plus className="h-4 w-4" aria-hidden="true" />
          </button>

          <div
            role="tablist"
            aria-label="Sheets"
            className="flex min-w-0 items-center gap-1 overflow-x-auto"
          >
            {sheets.map((sheet) => {
              const isActive = sheet.id === activeSheetId;
              const isRenamingSheet = editingSheetId === sheet.id;
              return (
                <button
                  key={sheet.id}
                  type="button"
                  role="tab"
                  aria-selected={isActive}
                  onMouseDown={(e) => {
                    if (isEditing && getCurrentFormulaArgumentRange()) {
                      e.preventDefault();
                    }
                  }}
                  onClick={() => handleSelectSheet(sheet.id)}
                  onDoubleClick={(e) => {
                    if (isEditing && getCurrentFormulaArgumentRange()) {
                      e.preventDefault();
                      return;
                    }
                    e.stopPropagation();
                    handleSheetNameEditStart(sheet.id, sheet.name);
                  }}
                  className={`h-6 max-w-36 shrink-0 rounded px-3 text-xs font-medium ${isActive
                    ? 'bg-card text-primary shadow-sm'
                    : 'text-muted-foreground hover:bg-muted hover:text-foreground'
                    }`}
                  style={{ position: 'relative' }}
                >
                  {isRenamingSheet ? (
                    <input
                      ref={editingInputRef}
                      type="text"
                      value={editingSheetName}
                      onChange={e => setEditingSheetName(e.target.value)}
                      onBlur={handleSheetNameEditCommit}
                      onKeyDown={e => {
                        if (e.key === 'Enter') handleSheetNameEditCommit();
                        if (e.key === 'Escape') { setEditingSheetId(null); setEditingSheetName(''); }
                      }}
                      className="block w-full h-5 px-1 text-xs rounded border border-border focus:outline-none focus:ring-1 focus:ring-primary"
                      style={{ minWidth: 40, maxWidth: 120 }}
                    />
                  ) : (
                    <span className="block truncate">{sheet.name}</span>
                  )}
                </button>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
}
