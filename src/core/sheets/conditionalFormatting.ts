/**
 * Pure TypeScript Conditional Formatting evaluator & style presets.
 * Supports Highlight Cell Rules, Top/Bottom, Above/Below Average, Duplicate/Unique,
 * Data Bars, 2/3-Color Scales, and Custom Formula rules.
 * Zero React / DOM dependencies.
 */

import type {
  SCell,
  SConditionalFormatRule,
  SConditionalFormatStyle,
  SWorkbook,
  SWorksheet,
} from '../../types/sheets';
import { cellKey, normalizeRange, parseCellKey, shiftFormulaRefs } from './cellAddress';
import { evaluateWorkbook } from './formula/evaluator';

export interface SConditionalCellEffect {
  fillColor?: string;
  textColor?: string;
  bold?: boolean;
  italic?: boolean;
  dataBarPercent?: number; // 0..100
  dataBarColor?: string;
}

export interface ConditionalStylePreset {
  id: string;
  label: string;
  style: SConditionalFormatStyle;
}

export const CONDITIONAL_STYLE_PRESETS: readonly ConditionalStylePreset[] = [
  {
    id: 'lightRed',
    label: 'Light Red Fill / Dark Red Text',
    style: { fillColor: '#FFC7CE', textColor: '#9C0006' },
  },
  {
    id: 'yellow',
    label: 'Yellow Fill / Dark Yellow Text',
    style: { fillColor: '#FFEB9C', textColor: '#9C5700' },
  },
  {
    id: 'green',
    label: 'Green Fill / Dark Green Text',
    style: { fillColor: '#C6EFCE', textColor: '#006100' },
  },
  {
    id: 'redBorder',
    label: 'Soft Blue Fill / Navy Text',
    style: { fillColor: '#D9E1F2', textColor: '#1F4E79' },
  },
  {
    id: 'boldRed',
    label: 'Red Bold Text',
    style: { textColor: '#C00000', bold: true },
  },
];

function getNumeric(cell: SCell | undefined): number | null {
  if (!cell || cell.type !== 'number' || typeof cell.value !== 'number') return null;
  return Number.isFinite(cell.value) ? cell.value : null;
}

function getText(cell: SCell | undefined): string {
  if (!cell || cell.type === 'empty' || cell.value === null || cell.value === undefined) return '';
  return String(cell.value);
}

function isBlank(cell: SCell | undefined): boolean {
  if (!cell) return true;
  if (cell.type === 'empty') return true;
  return cell.value === null || cell.value === undefined || cell.value === '';
}

function parseHexColor(hex: string): [number, number, number] | null {
  const clean = hex.trim().replace(/^#/, '');
  if (clean.length === 3) {
    const r = parseInt(clean[0] + clean[0], 16);
    const g = parseInt(clean[1] + clean[1], 16);
    const b = parseInt(clean[2] + clean[2], 16);
    return Number.isFinite(r + g + b) ? [r, g, b] : null;
  }
  if (clean.length === 6) {
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    return Number.isFinite(r + g + b) ? [r, g, b] : null;
  }
  return null;
}

function interpolateColor(hexA: string, hexB: string, t: number): string {
  const a = parseHexColor(hexA) ?? [255, 255, 255];
  const b = parseHexColor(hexB) ?? [33, 115, 70];
  const clamped = Math.max(0, Math.min(1, t));
  const r = Math.round(a[0] + (b[0] - a[0]) * clamped);
  const g = Math.round(a[1] + (b[1] - a[1]) * clamped);
  const bl = Math.round(a[2] + (b[2] - a[2]) * clamped);
  const toHex = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
  return `#${toHex(r)}${toHex(g)}${toHex(bl)}`;
}

function mergeEffect(
  prev: SConditionalCellEffect | undefined,
  next: Partial<SConditionalCellEffect>,
): SConditionalCellEffect {
  return {
    fillColor: prev?.fillColor ?? next.fillColor,
    textColor: prev?.textColor ?? next.textColor,
    bold: prev?.bold ?? next.bold,
    italic: prev?.italic ?? next.italic,
    dataBarPercent: prev?.dataBarPercent ?? next.dataBarPercent,
    dataBarColor: prev?.dataBarColor ?? next.dataBarColor,
  };
}

function evaluateFormulaRuleMatches(
  ws: SWorksheet,
  wb: SWorkbook,
  rule: SConditionalFormatRule,
  coords: Array<{ row: number; col: number; key: string }>,
): Set<string> {
  const matched = new Set<string>();
  const rawFormula = (rule.value1 ?? '').trim().replace(/^=/, '');
  if (!rawFormula || coords.length === 0) return matched;

  const norm = normalizeRange(rule.range);
  // Find a safe row beyond all real cells to evaluate shifted formulas in a single DAG pass
  let maxRow = norm.endRow;
  for (const k of Object.keys(ws.cells)) {
    const pos = parseCellKey(k);
    if (pos && pos.row > maxRow) maxRow = pos.row;
  }
  const baseEvalRow = maxRow + 50;

  const scratchCells: Record<string, SCell> = { ...ws.cells };
  const probeKeyToTargetKey = new Map<string, string>();
  const maxProbes = Math.min(coords.length, 500);

  for (let i = 0; i < maxProbes; i += 1) {
    const target = coords[i];
    const dRow = target.row - norm.startRow;
    const dCol = target.col - norm.startCol;
    const shifted = shiftFormulaRefs(rawFormula, dRow, dCol);
    const probeKey = cellKey(baseEvalRow + i, 0);
    scratchCells[probeKey] = {
      value: null,
      type: 'empty',
      formula: shifted,
    };
    probeKeyToTargetKey.set(probeKey, target.key);
  }

  const scratchWs: SWorksheet = { ...ws, cells: scratchCells };
  const scratchWb: SWorkbook = {
    ...wb,
    sheets: wb.sheets.map((s) => (s.id === ws.id ? scratchWs : s)),
  };

  const { workbook: evaluated } = evaluateWorkbook(scratchWb);
  const evalWs = evaluated.sheets.find((s) => s.id === ws.id);
  if (!evalWs) return matched;

  for (const [probeKey, targetKey] of probeKeyToTargetKey.entries()) {
    const res = evalWs.cells[probeKey];
    if (!res || res.type === 'error' || res.type === 'empty') continue;
    const truthy =
      res.type === 'boolean'
        ? Boolean(res.value)
        : res.type === 'number'
          ? Number(res.value) !== 0
          : Boolean(res.value);
    if (truthy) matched.add(targetKey);
  }

  return matched;
}

/**
 * Evaluates all conditional formatting rules on a worksheet and returns a map from
 * `${row}:${col}` to the merged visual effect.
 */
export function evaluateWorksheetConditionalFormatting(
  ws: SWorksheet,
  wb: SWorkbook,
): Map<string, SConditionalCellEffect> {
  const effects = new Map<string, SConditionalCellEffect>();
  const rules = ws.conditionalFormats;
  if (!rules || rules.length === 0) return effects;

  const stoppedKeys = new Set<string>();

  for (const rule of rules) {
    const norm = normalizeRange(rule.range);
    const coords: Array<{ row: number; col: number; key: string }> = [];
    // Cap per-rule evaluation to avoid huge full-column scans freezing the UI
    const area = (norm.endRow - norm.startRow + 1) * (norm.endCol - norm.startCol + 1);
    if (area <= 5000) {
      for (let r = norm.startRow; r <= norm.endRow; r += 1) {
        for (let c = norm.startCol; c <= norm.endCol; c += 1) {
          coords.push({ row: r, col: c, key: cellKey(r, c) });
        }
      }
    } else {
      for (const k of Object.keys(ws.cells)) {
        const pos = parseCellKey(k);
        if (!pos) continue;
        if (
          pos.row >= norm.startRow &&
          pos.row <= norm.endRow &&
          pos.col >= norm.startCol &&
          pos.col <= norm.endCol
        ) {
          coords.push({ row: pos.row, col: pos.col, key: k });
        }
      }
    }

    if (coords.length === 0) continue;

    // Precompute aggregate stats when needed
    const numericVals: Array<{ key: string; value: number }> = [];
    const valueCounts = new Map<string, number>();
    let minVal = Infinity;
    let maxVal = -Infinity;
    let sumVal = 0;

    for (const item of coords) {
      const cell = ws.cells[item.key];
      const num = getNumeric(cell);
      if (num !== null) {
        numericVals.push({ key: item.key, value: num });
        if (num < minVal) minVal = num;
        if (num > maxVal) maxVal = num;
        sumVal += num;
      }
      if (!isBlank(cell)) {
        const token = getText(cell).toLowerCase();
        valueCounts.set(token, (valueCounts.get(token) ?? 0) + 1);
      }
    }

    const avg = numericVals.length > 0 ? sumVal / numericVals.length : 0;

    if (rule.operator === 'dataBar') {
      const span = maxVal - minVal;
      const barBase = minVal >= 0 ? 0 : minVal;
      const effectiveSpan = maxVal - barBase;
      const barColor = rule.style.barColor ?? '#638EC6';
      for (const item of numericVals) {
        if (stoppedKeys.has(item.key)) continue;
        const pct =
          effectiveSpan > 0
            ? Math.max(0, Math.min(100, ((item.value - barBase) / effectiveSpan) * 100))
            : span === 0 && item.value > 0
              ? 100
              : 0;
        effects.set(
          item.key,
          mergeEffect(effects.get(item.key), { dataBarPercent: pct, dataBarColor: barColor }),
        );
        if (rule.stopIfTrue) stoppedKeys.add(item.key);
      }
      continue;
    }

    if (rule.operator === 'colorScale') {
      const minColor = rule.style.minColor ?? '#F8696B';
      const midColor = rule.style.midColor;
      const maxColor = rule.style.maxColor ?? '#63BE7B';
      const span = maxVal - minVal;
      for (const item of numericVals) {
        if (stoppedKeys.has(item.key)) continue;
        const t = span > 0 ? (item.value - minVal) / span : 0.5;
        const fillColor = midColor
          ? t <= 0.5
            ? interpolateColor(minColor, midColor, t * 2)
            : interpolateColor(midColor, maxColor, (t - 0.5) * 2)
          : interpolateColor(minColor, maxColor, t);
        effects.set(item.key, mergeEffect(effects.get(item.key), { fillColor }));
        if (rule.stopIfTrue) stoppedKeys.add(item.key);
      }
      continue;
    }

    let topBottomSet: Set<string> | null = null;
    if (rule.operator === 'topN' || rule.operator === 'bottomN') {
      const n = Math.max(1, Math.floor(Number(rule.value1 ?? '10') || 10));
      const sorted = numericVals.slice().sort((a, b) =>
        rule.operator === 'topN' ? b.value - a.value : a.value - b.value,
      );
      topBottomSet = new Set(sorted.slice(0, n).map((x) => x.key));
    }

    let formulaMatchSet: Set<string> | null = null;
    if (rule.operator === 'formula') {
      formulaMatchSet = evaluateFormulaRuleMatches(ws, wb, rule, coords);
    }

    const v1Num = rule.value1 !== undefined && rule.value1.trim() !== '' ? Number(rule.value1) : NaN;
    const v2Num = rule.value2 !== undefined && rule.value2.trim() !== '' ? Number(rule.value2) : NaN;
    const v1Str = (rule.value1 ?? '').toLowerCase();

    for (const item of coords) {
      if (stoppedKeys.has(item.key)) continue;
      const cell = ws.cells[item.key];
      const num = getNumeric(cell);
      const text = getText(cell);
      const textLower = text.toLowerCase();
      let matched = false;

      switch (rule.operator) {
        case 'greaterThan':
          matched = num !== null && Number.isFinite(v1Num) && num > v1Num;
          break;
        case 'lessThan':
          matched = num !== null && Number.isFinite(v1Num) && num < v1Num;
          break;
        case 'between': {
          if (num !== null && Number.isFinite(v1Num) && Number.isFinite(v2Num)) {
            const lo = Math.min(v1Num, v2Num);
            const hi = Math.max(v1Num, v2Num);
            matched = num >= lo && num <= hi;
          }
          break;
        }
        case 'equalTo':
          if (num !== null && Number.isFinite(v1Num)) matched = num === v1Num;
          else matched = !isBlank(cell) && textLower === v1Str;
          break;
        case 'notEqualTo':
          if (num !== null && Number.isFinite(v1Num)) matched = num !== v1Num;
          else matched = !isBlank(cell) && textLower !== v1Str;
          break;
        case 'textContains':
          matched = v1Str.length > 0 && textLower.includes(v1Str);
          break;
        case 'blank':
          matched = isBlank(cell);
          break;
        case 'notBlank':
          matched = !isBlank(cell);
          break;
        case 'duplicateValues':
          matched = !isBlank(cell) && (valueCounts.get(textLower) ?? 0) > 1;
          break;
        case 'uniqueValues':
          matched = !isBlank(cell) && (valueCounts.get(textLower) ?? 0) === 1;
          break;
        case 'topN':
        case 'bottomN':
          matched = Boolean(topBottomSet?.has(item.key));
          break;
        case 'aboveAverage':
          matched = num !== null && numericVals.length > 0 && num > avg;
          break;
        case 'belowAverage':
          matched = num !== null && numericVals.length > 0 && num < avg;
          break;
        case 'formula':
          matched = Boolean(formulaMatchSet?.has(item.key));
          break;
      }

      if (matched) {
        effects.set(
          item.key,
          mergeEffect(effects.get(item.key), {
            fillColor: rule.style.fillColor,
            textColor: rule.style.textColor,
            bold: rule.style.bold,
            italic: rule.style.italic,
          }),
        );
        if (rule.stopIfTrue) stoppedKeys.add(item.key);
      }
    }
  }

  return effects;
}
