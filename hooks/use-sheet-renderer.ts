import { useCallback, useRef } from 'react';
import {
  CellData,
  CellPosition,
  Selection,
  CELL_WIDTH,
  CELL_HEIGHT,
  HEADER_WIDTH,
  HEADER_HEIGHT,
  DEFAULT_COLS,
  getCellKey,
  getColumnLabel,
  getSelectionBounds,
} from '@/lib/sheet-types';

interface RendererOptions {
  cells: Map<string, CellData>;
  selection: Selection | null;
  activeCell: CellPosition | null;
  scrollOffset: { x: number; y: number };
  rowCount: number;
  visibleRows: number;
  visibleCols: number;
  hoveredCell: CellPosition | null;
  isEditing: boolean;
  formulaSelection: Selection | null;
  cutSelection: Selection | null;
}

export function useSheetRenderer(canvas: HTMLCanvasElement | null) {
  const dprRef = useRef(1);

  const render = useCallback(
    (options: RendererOptions) => {
      if (!canvas) return;

      const ctx = canvas.getContext('2d');
      if (!ctx) return;

      const dpr = window.devicePixelRatio || 1;
      dprRef.current = dpr;

      const { cells, selection, activeCell, scrollOffset, rowCount, visibleRows, visibleCols, hoveredCell, isEditing, formulaSelection, cutSelection } =
        options;

      const width = canvas.width / dpr;
      const height = canvas.height / dpr;

      // Clear canvas
      ctx.clearRect(0, 0, width, height);

      // Calculate visible range
      const startRow = Math.floor(scrollOffset.y / CELL_HEIGHT);
      const startCol = Math.floor(scrollOffset.x / CELL_WIDTH);
      const endRow = Math.min(startRow + visibleRows + 1, rowCount - 1);
      const endCol = Math.min(startCol + visibleCols + 1, DEFAULT_COLS - 1);

      const offsetX = -(scrollOffset.x % CELL_WIDTH);
      const offsetY = -(scrollOffset.y % CELL_HEIGHT);

      const selectionBounds = selection ? getSelectionBounds(selection) : null;
      const formulaSelectionBounds = formulaSelection
        ? getSelectionBounds(formulaSelection)
        : null;
      const cutSelectionBounds = cutSelection
        ? getSelectionBounds(cutSelection)
        : null;
      const selectionCoversAllRows =
        selectionBounds?.startRow === 0 && selectionBounds.endRow === rowCount - 1;
      const selectionCoversAllCols =
        selectionBounds?.startCol === 0 && selectionBounds.endCol === DEFAULT_COLS - 1;

      // Draw cell backgrounds and content
      ctx.save();
      ctx.beginPath();
      ctx.rect(HEADER_WIDTH, HEADER_HEIGHT, width - HEADER_WIDTH, height - HEADER_HEIGHT);
      ctx.clip();

      for (let row = startRow; row <= endRow; row++) {
        for (let col = startCol; col <= endCol; col++) {
          const x = HEADER_WIDTH + offsetX + (col - startCol) * CELL_WIDTH;
          const y = HEADER_HEIGHT + offsetY + (row - startRow) * CELL_HEIGHT;

          // Cell background
          const isSelected =
            selectionBounds &&
            row >= selectionBounds.startRow &&
            row <= selectionBounds.endRow &&
            col >= selectionBounds.startCol &&
            col <= selectionBounds.endCol;
          const isFormulaSelected =
            formulaSelectionBounds &&
            row >= formulaSelectionBounds.startRow &&
            row <= formulaSelectionBounds.endRow &&
            col >= formulaSelectionBounds.startCol &&
            col <= formulaSelectionBounds.endCol;

          const isActive = activeCell && activeCell.row === row && activeCell.col === col;
          const isHovered = hoveredCell && hoveredCell.row === row && hoveredCell.col === col;

          if (isActive) {
            ctx.fillStyle = '#ffffff';
          } else if (isFormulaSelected) {
            ctx.fillStyle = 'rgba(249, 115, 22, 0.12)';
          } else if (isSelected) {
            ctx.fillStyle = 'rgba(26, 115, 232, 0.1)';
          } else if (isHovered) {
            ctx.fillStyle = 'rgba(0, 0, 0, 0.02)';
          } else {
            ctx.fillStyle = '#ffffff';
          }
          ctx.fillRect(x, y, CELL_WIDTH, CELL_HEIGHT);

          // Cell border
          ctx.strokeStyle = '#e2e8f0';
          ctx.lineWidth = 1;
          ctx.strokeRect(x + 0.5, y + 0.5, CELL_WIDTH, CELL_HEIGHT);

          // Cell content (skip only when editing the active cell)
          const key = getCellKey(row, col);
          const cell = cells.get(key);
          if (cell && !(isActive && isEditing)) {
            ctx.fillStyle = '#1a1a1a';
            ctx.font = '13px system-ui, -apple-system, sans-serif';
            ctx.textBaseline = 'middle';
            ctx.textAlign = 'left';

            const displayValue = cell.computedValue !== undefined
              ? String(cell.computedValue)
              : cell.value;

            // Truncate text if too long
            const maxWidth = CELL_WIDTH - 8;
            let text = displayValue;
            if (ctx.measureText(text).width > maxWidth) {
              while (ctx.measureText(text + '…').width > maxWidth && text.length > 0) {
                text = text.slice(0, -1);
              }
              text += '…';
            }

            ctx.fillText(text, x + 4, y + CELL_HEIGHT / 2);
          }
        }
      }

      // Draw selection border (not during editing)
      if (selectionBounds && !isEditing) {
        const x = HEADER_WIDTH + offsetX + (selectionBounds.startCol - startCol) * CELL_WIDTH;
        const y = HEADER_HEIGHT + offsetY + (selectionBounds.startRow - startRow) * CELL_HEIGHT;
        const w = (selectionBounds.endCol - selectionBounds.startCol + 1) * CELL_WIDTH;
        const h = (selectionBounds.endRow - selectionBounds.startRow + 1) * CELL_HEIGHT;

        ctx.strokeStyle = '#1a73e8';
        ctx.lineWidth = 2;
        ctx.strokeRect(x + 1, y + 1, w - 1, h - 1);
      }

      if (formulaSelectionBounds) {
        const x = HEADER_WIDTH + offsetX + (formulaSelectionBounds.startCol - startCol) * CELL_WIDTH;
        const y = HEADER_HEIGHT + offsetY + (formulaSelectionBounds.startRow - startRow) * CELL_HEIGHT;
        const w = (formulaSelectionBounds.endCol - formulaSelectionBounds.startCol + 1) * CELL_WIDTH;
        const h = (formulaSelectionBounds.endRow - formulaSelectionBounds.startRow + 1) * CELL_HEIGHT;

        ctx.strokeStyle = '#f97316';
        ctx.lineWidth = 2;
        ctx.strokeRect(x + 1, y + 1, w - 1, h - 1);
      }

      // Draw active cell border (only when not editing)
      if (activeCell && !isEditing) {
        const x = HEADER_WIDTH + offsetX + (activeCell.col - startCol) * CELL_WIDTH;
        const y = HEADER_HEIGHT + offsetY + (activeCell.row - startRow) * CELL_HEIGHT;

        ctx.strokeStyle = '#1a73e8';
        ctx.lineWidth = 2;
        ctx.strokeRect(x + 1, y + 1, CELL_WIDTH - 1, CELL_HEIGHT - 1);

        // Draw resize handle
        ctx.fillStyle = '#1a73e8';
        ctx.fillRect(x + CELL_WIDTH - 4, y + CELL_HEIGHT - 4, 6, 6);
      }

      if (cutSelectionBounds) {
        const x = HEADER_WIDTH + offsetX + (cutSelectionBounds.startCol - startCol) * CELL_WIDTH;
        const y = HEADER_HEIGHT + offsetY + (cutSelectionBounds.startRow - startRow) * CELL_HEIGHT;
        const w = (cutSelectionBounds.endCol - cutSelectionBounds.startCol + 1) * CELL_WIDTH;
        const h = (cutSelectionBounds.endRow - cutSelectionBounds.startRow + 1) * CELL_HEIGHT;

        ctx.save();
        ctx.setLineDash([4, 3]);
        ctx.strokeStyle = '#334155';
        ctx.lineWidth = 1.5;
        ctx.strokeRect(x + 2, y + 2, w - 4, h - 4);
        ctx.restore();
      }

      ctx.restore();

      // Draw row headers
      ctx.fillStyle = '#f8fafc';
      ctx.fillRect(0, HEADER_HEIGHT, HEADER_WIDTH, height - HEADER_HEIGHT);

      for (let row = startRow; row <= endRow; row++) {
        const y = HEADER_HEIGHT + offsetY + (row - startRow) * CELL_HEIGHT;

        const isRowSelected =
          selectionBounds &&
          row >= selectionBounds.startRow &&
          row <= selectionBounds.endRow &&
          (!selectionCoversAllRows || selectionCoversAllCols);

        if (isRowSelected) {
          ctx.fillStyle = '#e3f2fd';
          ctx.fillRect(0, y, HEADER_WIDTH, CELL_HEIGHT);
        }

        ctx.strokeStyle = '#d1d5db';
        ctx.lineWidth = 1;
        ctx.strokeRect(0.5, y + 0.5, HEADER_WIDTH, CELL_HEIGHT);

        ctx.fillStyle = isRowSelected ? '#1a73e8' : '#64748b';
        ctx.font = isRowSelected ? 'bold 10px system-ui' : '10px system-ui';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(String(row + 1), HEADER_WIDTH / 2, y + CELL_HEIGHT / 2);
      }

      // Draw column headers
      ctx.fillStyle = '#f8fafc';
      ctx.fillRect(HEADER_WIDTH, 0, width - HEADER_WIDTH, HEADER_HEIGHT);

      for (let col = startCol; col <= endCol; col++) {
        const x = HEADER_WIDTH + offsetX + (col - startCol) * CELL_WIDTH;

        const isColSelected =
          selectionBounds &&
          col >= selectionBounds.startCol &&
          col <= selectionBounds.endCol &&
          (!selectionCoversAllCols || selectionCoversAllRows);

        if (isColSelected) {
          ctx.fillStyle = '#e3f2fd';
          ctx.fillRect(x, 0, CELL_WIDTH, HEADER_HEIGHT);
        }

        ctx.strokeStyle = '#d1d5db';
        ctx.lineWidth = 1;
        ctx.strokeRect(x + 0.5, 0.5, CELL_WIDTH, HEADER_HEIGHT);

        ctx.fillStyle = isColSelected ? '#1a73e8' : '#64748b';
        ctx.font = isColSelected ? 'bold 12px system-ui' : '12px system-ui';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(getColumnLabel(col), x + CELL_WIDTH / 2, HEADER_HEIGHT / 2);
      }

      // Draw corner cell
      ctx.fillStyle = '#f1f5f9';
      ctx.fillRect(0, 0, HEADER_WIDTH, HEADER_HEIGHT);
      ctx.strokeStyle = '#d1d5db';
      ctx.lineWidth = 1;
      ctx.strokeRect(0.5, 0.5, HEADER_WIDTH, HEADER_HEIGHT);
    },
    [canvas]
  );

  return { render };
}
