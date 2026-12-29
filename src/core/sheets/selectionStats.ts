/**
 * Pure TypeScript live selection aggregate calculator for the Spreadsheet StatusBar.
 * Uses sparse iteration on large selections so Select-All / full-column selections stay instant.
 * Zero React / DOM dependencies.
 */

import type { SRangeRef, SWorksheet } from '../../types/sheets';
import { cellKey, normalizeRange, parseCellKey } from './cellAddress';

export interface SelectionStats {
  cellCount: number;
  nonEmptyCount: number;
  numericCount: number;
  sum: number | null;
  average: number | null;
  min: number | null;
  max: number | null;
}

const SPARSE_THRESHOLD = 2000;

function isCellNonEmpty(
  value: unknown,
  type: string,
  formula: string | undefined,
): boolean {
  if (formula !== undefined) return true;
  if (type === 'empty') return false;
  if (value === null || value === undefined || value === '') return false;
  return true;
}

export function computeSelectionStats(ws: SWorksheet, selection: SRangeRef): SelectionStats {
  const norm = normalizeRange(selection);
  const rows = Math.max(0, norm.endRow - norm.startRow + 1);
  const cols = Math.max(0, norm.endCol - norm.startCol + 1);
  const cellCount = rows * cols;

  let nonEmptyCount = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  const accumulate = (r: number, value: unknown, type: string, formula: string | undefined) => {
    if (ws.rowMeta[r]?.hidden) return;
    if (!isCellNonEmpty(value, type, formula)) return;
    nonEmptyCount += 1;
    if (type === 'number' && typeof value === 'number' && Number.isFinite(value)) {
      numericCount += 1;
      sum += value;
      if (value < min) min = value;
      if (value > max) max = value;
    }
  };

  if (cellCount <= SPARSE_THRESHOLD) {
    for (let r = norm.startRow; r <= norm.endRow; r += 1) {
      if (ws.rowMeta[r]?.hidden) continue;
      for (let c = norm.startCol; c <= norm.endCol; c += 1) {
        const cell = ws.cells[cellKey(r, c)];
        if (!cell) continue;
        accumulate(r, cell.value, cell.type, cell.formula);
      }
    }
  } else {
    for (const [k, cell] of Object.entries(ws.cells)) {
      const ref = parseCellKey(k);
      if (!ref) continue;
      if (
        ref.row < norm.startRow ||
        ref.row > norm.endRow ||
        ref.col < norm.startCol ||
        ref.col > norm.endCol
      ) {
        continue;
      }
      accumulate(ref.row, cell.value, cell.type, cell.formula);
    }
  }

  return {
    cellCount,
    nonEmptyCount,
    numericCount,
    sum: numericCount > 0 ? sum : null,
    average: numericCount > 0 ? sum / numericCount : null,
    min: numericCount > 0 ? min : null,
    max: numericCount > 0 ? max : null,
  };
}
