/**
 * Pure TypeScript smart drag-fill series engine, auto-fill-down detection,
 * and Ctrl+Arrow jump navigation.
 * Zero React / DOM dependencies.
 */

import type { SCell, SCellRef, SRangeRef, SWorksheet } from '../../types/sheets';
import { cellKey, normalizeRange, shiftFormulaRefs } from './cellAddress';
import type { CellPatch } from './commandStack';

type FillDirection = 'down' | 'up' | 'right' | 'left';

const DAYS_SHORT = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'];
const DAYS_LONG = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
const MONTHS_SHORT = [
  'jan', 'feb', 'mar', 'apr', 'may', 'jun',
  'jul', 'aug', 'sep', 'oct', 'nov', 'dec',
];
const MONTHS_LONG = [
  'january', 'february', 'march', 'april', 'may', 'june',
  'july', 'august', 'september', 'october', 'november', 'december',
];

const CYCLES: ReadonlyArray<readonly string[]> = [
  DAYS_SHORT,
  DAYS_LONG,
  MONTHS_SHORT,
  MONTHS_LONG,
];

function applyCasePattern(template: string, value: string): string {
  if (template.toUpperCase() === template && template.toLowerCase() !== template) {
    return value.toUpperCase();
  }
  if (template.toLowerCase() === template) {
    return value.toLowerCase();
  }
  return value.charAt(0).toUpperCase() + value.slice(1).toLowerCase();
}

function modPos(n: number, m: number): number {
  return ((n % m) + m) % m;
}

function detectDirection(source: SRangeRef, target: SRangeRef): FillDirection | null {
  const s = normalizeRange(source);
  const t = normalizeRange(target);
  const down = t.endRow > s.endRow ? t.endRow - s.endRow : 0;
  const up = s.startRow > t.startRow ? s.startRow - t.startRow : 0;
  const right = t.endCol > s.endCol ? t.endCol - s.endCol : 0;
  const left = s.startCol > t.startCol ? s.startCol - t.startCol : 0;
  const max = Math.max(down, up, right, left);
  if (max === 0) return null;
  if (down === max) return 'down';
  if (up === max) return 'up';
  if (right === max) return 'right';
  return 'left';
}

interface LaneCycleMatch {
  cycle: readonly string[];
  firstIdx: number;
  step: number;
  template: string;
}

function matchCycleSequence(values: Array<string>): LaneCycleMatch | null {
  if (values.length === 0) return null;
  const firstLower = values[0].trim().toLowerCase();
  for (const cycle of CYCLES) {
    const firstIdx = cycle.indexOf(firstLower);
    if (firstIdx < 0) continue;
    if (values.length === 1) {
      return { cycle, firstIdx, step: 1, template: values[0] };
    }
    const secondIdx = cycle.indexOf(values[1].trim().toLowerCase());
    if (secondIdx < 0) continue;
    let step = modPos(secondIdx - firstIdx, cycle.length);
    if (step === 0) step = 0;
    let allMatch = true;
    for (let i = 2; i < values.length; i += 1) {
      const idx = cycle.indexOf(values[i].trim().toLowerCase());
      if (idx !== modPos(firstIdx + step * i, cycle.length)) {
        allMatch = false;
        break;
      }
    }
    if (allMatch) {
      return { cycle, firstIdx, step, template: values[0] };
    }
  }
  return null;
}

const TRAILING_NUM_RE = /^(.*?)(\d+)$/;

interface TrailingNumberMatch {
  prefix: string;
  startNum: number;
  padLen: number;
  step: number;
}

function matchTrailingNumberSequence(values: Array<string>): TrailingNumberMatch | null {
  if (values.length === 0) return null;
  const matches = values.map((v) => TRAILING_NUM_RE.exec(v));
  if (matches.some((m) => !m)) return null;
  const first = matches[0]!;
  const prefix = first[1];
  const digits0 = first[2];
  const padLen = digits0.length > 1 && digits0.startsWith('0') ? digits0.length : 0;
  const nums = matches.map((m) => Number(m![2]));
  if (matches.some((m) => m![1] !== prefix)) return null;
  if (values.length === 1) {
    return { prefix, startNum: nums[0], padLen, step: 1 };
  }
  const step = nums[1] - nums[0];
  for (let i = 2; i < nums.length; i += 1) {
    if (nums[i] - nums[i - 1] !== step) return null;
  }
  return { prefix, startNum: nums[0], padLen, step };
}

function isLinearNumeric(nums: number[]): { start: number; step: number } | null {
  if (nums.length < 2) return null;
  const step = nums[1] - nums[0];
  for (let i = 2; i < nums.length; i += 1) {
    if (Math.abs((nums[i] - nums[i - 1]) - step) > 1e-9) {
      return null;
    }
  }
  return { start: nums[0], step };
}

function buildFilledCell(
  srcCells: Array<SCell | undefined>,
  stepOffset: number,
  direction: FillDirection,
  sourceLen: number,
): SCell | undefined {
  // Determine cyclic source index for repeating styles/values
  const cyclicIdx = modPos(stepOffset, sourceLen);
  const srcCell = srcCells[cyclicIdx];

  // If all cells in source lane are empty, keep target empty
  if (srcCells.every((c) => !c || (c.type === 'empty' && c.formula === undefined))) {
    return undefined;
  }

  // Formula-based fill: shift relative references from the corresponding cyclic source cell
  if (srcCell?.formula !== undefined) {
    let rowDelta = 0;
    let colDelta = 0;
    if (direction === 'down') {
      rowDelta = stepOffset - cyclicIdx;
    } else if (direction === 'up') {
      rowDelta = stepOffset - cyclicIdx;
    } else if (direction === 'right') {
      colDelta = stepOffset - cyclicIdx;
    } else {
      colDelta = stepOffset - cyclicIdx;
    }
    const shifted = shiftFormulaRefs(srcCell.formula, rowDelta, colDelta);
    return {
      value: null,
      type: 'string',
      formula: shifted,
      ...(srcCell.styleId ? { styleId: srcCell.styleId } : {}),
    };
  }

  // Linear numeric series (requires >= 2 numeric source cells and no formulas)
  if (
    srcCells.length >= 2 &&
    srcCells.every((c) => c && c.type === 'number' && c.formula === undefined && typeof c.value === 'number')
  ) {
    const nums = srcCells.map((c) => c!.value as number);
    const linear = isLinearNumeric(nums);
    if (linear) {
      const val = Number((linear.start + linear.step * stepOffset).toPrecision(12));
      return {
        value: val,
        type: 'number',
        ...(srcCell?.styleId ? { styleId: srcCell.styleId } : {}),
      };
    }
  }

  // Text cycles (weekdays / months) and trailing integer suffix ("Item 1", "Q1", "Week 01")
  if (
    srcCells.every((c) => c && c.type === 'string' && c.formula === undefined && typeof c.value === 'string')
  ) {
    const strs = srcCells.map((c) => c!.value as string);
    const cycle = matchCycleSequence(strs);
    if (cycle) {
      const nextWord = cycle.cycle[modPos(cycle.firstIdx + cycle.step * stepOffset, cycle.cycle.length)];
      return {
        value: applyCasePattern(cycle.template, nextWord),
        type: 'string',
        ...(srcCell?.styleId ? { styleId: srcCell.styleId } : {}),
      };
    }

    const trailing = matchTrailingNumberSequence(strs);
    if (trailing) {
      const nextNum = trailing.startNum + trailing.step * stepOffset;
      const numStr =
        trailing.padLen > 0 && nextNum >= 0
          ? String(nextNum).padStart(trailing.padLen, '0')
          : String(nextNum);
      return {
        value: `${trailing.prefix}${numStr}`,
        type: 'string',
        ...(srcCell?.styleId ? { styleId: srcCell.styleId } : {}),
      };
    }
  }

  // Default repeat copy
  if (!srcCell || (srcCell.type === 'empty' && srcCell.formula === undefined && !srcCell.styleId)) {
    return undefined;
  }
  const cloned: SCell = { ...srcCell };
  delete cloned.spilledFrom;
  return cloned;
}

/**
 * Computes cell patches for dragging the Excel fill handle from `sourceRange` to `targetRange`.
 */
export function computeDragFillPatches(
  ws: SWorksheet,
  sourceRange: SRangeRef,
  targetRange: SRangeRef,
): CellPatch[] {
  const s = normalizeRange(sourceRange);
  const t = normalizeRange(targetRange);
  const direction = detectDirection(s, t);
  if (!direction) return [];

  const patches: CellPatch[] = [];

  if (direction === 'down' || direction === 'up') {
    const sourceHeight = s.endRow - s.startRow + 1;
    for (let c = s.startCol; c <= s.endCol; c += 1) {
      const laneCells: Array<SCell | undefined> = [];
      for (let r = s.startRow; r <= s.endRow; r += 1) {
        laneCells.push(ws.cells[cellKey(r, c)]);
      }

      if (direction === 'down') {
        for (let r = s.endRow + 1; r <= t.endRow; r += 1) {
          const stepOffset = r - s.startRow;
          const next = buildFilledCell(laneCells, stepOffset, 'down', sourceHeight);
          patches.push({ row: r, col: c, cell: next });
        }
      } else {
        for (let r = s.startRow - 1; r >= t.startRow; r -= 1) {
          const stepOffset = r - s.startRow; // negative
          const next = buildFilledCell(laneCells, stepOffset, 'up', sourceHeight);
          patches.push({ row: r, col: c, cell: next });
        }
      }
    }
  } else {
    const sourceWidth = s.endCol - s.startCol + 1;
    for (let r = s.startRow; r <= s.endRow; r += 1) {
      const laneCells: Array<SCell | undefined> = [];
      for (let c = s.startCol; c <= s.endCol; c += 1) {
        laneCells.push(ws.cells[cellKey(r, c)]);
      }

      if (direction === 'right') {
        for (let c = s.endCol + 1; c <= t.endCol; c += 1) {
          const stepOffset = c - s.startCol;
          const next = buildFilledCell(laneCells, stepOffset, 'right', sourceWidth);
          patches.push({ row: r, col: c, cell: next });
        }
      } else {
        for (let c = s.startCol - 1; c >= t.startCol; c -= 1) {
          const stepOffset = c - s.startCol; // negative
          const next = buildFilledCell(laneCells, stepOffset, 'left', sourceWidth);
          patches.push({ row: r, col: c, cell: next });
        }
      }
    }
  }

  return patches;
}

function isCellPopulated(ws: SWorksheet, row: number, col: number): boolean {
  const cell = ws.cells[cellKey(row, col)];
  if (!cell) return false;
  return cell.type !== 'empty' || cell.formula !== undefined;
}

/**
 * Computes the double-click fill-down target range by inspecting the adjacent column
 * (`startCol - 1`, falling back to `endCol + 1`) down to its contiguous populated bottom row.
 */
export function computeAutoFillDownTarget(
  ws: SWorksheet,
  sourceRange: SRangeRef,
): SRangeRef | null {
  const s = normalizeRange(sourceRange);
  const candidates: number[] = [];
  if (s.startCol > 0) candidates.push(s.startCol - 1);
  candidates.push(s.endCol + 1);

  for (const adjCol of candidates) {
    if (!isCellPopulated(ws, s.endRow + 1, adjCol)) continue;
    let lastRow = s.endRow + 1;
    while (lastRow + 1 < ws.rowCount + 1000 && isCellPopulated(ws, lastRow + 1, adjCol)) {
      lastRow += 1;
    }
    return {
      startRow: s.startRow,
      startCol: s.startCol,
      endRow: lastRow,
      endCol: s.endCol,
    };
  }
  return null;
}

/**
 * Implements Excel `Ctrl/Cmd + Arrow` jump navigation to the next edge of populated data.
 */
export function computeJumpTarget(
  ws: SWorksheet,
  from: SCellRef,
  dRow: number,
  dCol: number,
  maxRow: number,
  maxCol: number,
): SCellRef {
  const clampR = (r: number) => Math.max(0, Math.min(maxRow, r));
  const clampC = (c: number) => Math.max(0, Math.min(maxCol, c));
  const inBounds = (r: number, c: number) => r >= 0 && r <= maxRow && c >= 0 && c <= maxCol;

  const isHidden = (r: number, c: number) =>
    Boolean(ws.rowMeta[r]?.hidden || ws.colMeta[c]?.hidden);

  let r = from.row;
  let c = from.col;
  const startPopulated = isCellPopulated(ws, r, c);

  // Find the first non-hidden neighbor in direction (dRow, dCol)
  let nr = r + dRow;
  let nc = c + dCol;
  while (inBounds(nr, nc) && isHidden(nr, nc)) {
    nr += dRow;
    nc += dCol;
  }
  if (!inBounds(nr, nc)) return { row: r, col: c };

  const neighborPopulated = isCellPopulated(ws, nr, nc);

  if (startPopulated && neighborPopulated) {
    // Advance until the last populated cell before a blank or edge
    r = nr;
    c = nc;
    while (true) {
      let tr = r + dRow;
      let tc = c + dCol;
      while (inBounds(tr, tc) && isHidden(tr, tc)) {
        tr += dRow;
        tc += dCol;
      }
      if (!inBounds(tr, tc) || !isCellPopulated(ws, tr, tc)) break;
      r = tr;
      c = tc;
    }
    return { row: clampR(r), col: clampC(c) };
  }

  // Otherwise advance until the first populated cell or edge
  r = nr;
  c = nc;
  while (inBounds(r, c) && !isCellPopulated(ws, r, c)) {
    let tr = r + dRow;
    let tc = c + dCol;
    while (inBounds(tr, tc) && isHidden(tr, tc)) {
      tr += dRow;
      tc += dCol;
    }
    if (!inBounds(tr, tc)) {
      return { row: clampR(r), col: clampC(c) };
    }
    r = tr;
    c = tc;
  }
  return { row: clampR(r), col: clampC(c) };
}
