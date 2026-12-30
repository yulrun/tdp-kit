/**
 * Transactional Command Pattern Undo/Redo Engine for TDP Kit Spreadsheets.
 * Pure TypeScript module (zero React / DOM dependencies).
 */

import type {
  SAutoFilterState,
  SCell,
  SCellStyle,
  SColMeta,
  SConditionalFormatRule,
  SDrawingShape,
  SMergedRange,
  SNamedRange,
  SPrintSetup,
  SRowMeta,
  SWorkbook,
  SWorksheet,
} from '../../types/sheets';
import { cellKey, parseCellKey, shiftFormulaRefs } from './cellAddress';
import { cloneCellStyle, cloneDrawingShape } from './workbookFactory';

export interface SheetCommand<T = SWorkbook> {
  readonly label: string;
  execute(state: T): T;
  undo(state: T): T;
  timestamp?: number;
}

export interface SheetCommandStackOptions {
  /** Maximum number of undoable commands retained. Defaults to 100. */
  maxDepth?: number;
}

export interface SheetUndoRedoResult<T> {
  state: T;
  command: SheetCommand<T> | null;
}

interface TransactionFrame<T> {
  readonly label: string;
  commands: SheetCommand<T>[];
}

function createCompoundCommand<T>(label: string, commands: SheetCommand<T>[]): SheetCommand<T> {
  const snapshot = commands.slice();
  return {
    label,
    timestamp: Date.now(),
    execute(state: T): T {
      let current = state;
      for (let i = 0; i < snapshot.length; i += 1) {
        current = snapshot[i].execute(current);
      }
      return current;
    },
    undo(state: T): T {
      let current = state;
      for (let i = snapshot.length - 1; i >= 0; i -= 1) {
        current = snapshot[i].undo(current);
      }
      return current;
    },
  };
}

export class SheetCommandStack<T = SWorkbook> {
  private readonly maxDepth: number;
  private undoStack: SheetCommand<T>[] = [];
  private redoStack: SheetCommand<T>[] = [];
  private transactionStack: TransactionFrame<T>[] = [];

  constructor(options?: SheetCommandStackOptions) {
    const rawMaxDepth = options?.maxDepth ?? 100;
    this.maxDepth = Number.isFinite(rawMaxDepth) ? Math.max(0, Math.floor(rawMaxDepth)) : 100;
  }

  execute(command: SheetCommand<T>, state: T): T {
    const nextState = command.execute(state);

    if (this.transactionStack.length > 0) {
      this.transactionStack[this.transactionStack.length - 1].commands.push(command);
      return nextState;
    }

    this.redoStack.length = 0;
    if (this.maxDepth === 0) {
      return nextState;
    }

    this.undoStack.push(command);
    this.enforceMaxDepth();
    return nextState;
  }

  beginTransaction(label: string): void {
    this.transactionStack.push({ label, commands: [] });
  }

  commit(): void {
    if (this.transactionStack.length === 0) {
      throw new Error('Cannot commit: no active transaction.');
    }

    const frame = this.transactionStack.pop()!;
    if (frame.commands.length === 0) {
      return;
    }

    if (this.transactionStack.length > 0) {
      const parent = this.transactionStack[this.transactionStack.length - 1];
      parent.commands.push(...frame.commands);
      return;
    }

    this.redoStack.length = 0;
    if (this.maxDepth === 0) {
      return;
    }

    this.undoStack.push(createCompoundCommand(frame.label, frame.commands));
    this.enforceMaxDepth();
  }

  rollback(state: T): T {
    if (this.transactionStack.length === 0) {
      throw new Error('Cannot rollback: no active transaction.');
    }

    const frame = this.transactionStack.pop()!;
    let current = state;
    for (let i = frame.commands.length - 1; i >= 0; i -= 1) {
      current = frame.commands[i].undo(current);
    }
    return current;
  }

  isInTransaction(): boolean {
    return this.transactionStack.length > 0;
  }

  undo(state: T): SheetUndoRedoResult<T> {
    if (this.undoStack.length === 0) {
      return { state, command: null };
    }
    const command = this.undoStack.pop()!;
    const nextState = command.undo(state);
    this.redoStack.push(command);
    return { state: nextState, command };
  }

  redo(state: T): SheetUndoRedoResult<T> {
    if (this.redoStack.length === 0) {
      return { state, command: null };
    }
    const command = this.redoStack.pop()!;
    const nextState = command.execute(state);
    this.undoStack.push(command);
    return { state: nextState, command };
  }

  clear(): void {
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.transactionStack.length = 0;
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  get undoLabel(): string | null {
    return this.undoStack.length > 0 ? this.undoStack[this.undoStack.length - 1].label : null;
  }

  get redoLabel(): string | null {
    return this.redoStack.length > 0 ? this.redoStack[this.redoStack.length - 1].label : null;
  }

  private enforceMaxDepth(): void {
    while (this.undoStack.length > this.maxDepth) {
      this.undoStack.shift();
    }
  }
}

// ---------------------------------------------------------------------------
// Internal Immutable Helpers
// ---------------------------------------------------------------------------

function updateWorksheet(
  wb: SWorkbook,
  sheetId: string,
  updater: (ws: SWorksheet) => SWorksheet,
): SWorkbook {
  let changed = false;
  const sheets = wb.sheets.map((ws) => {
    if (ws.id !== sheetId) return ws;
    changed = true;
    return updater(ws);
  });
  if (!changed) return wb;
  return {
    ...wb,
    sheets,
    metadata: {
      ...wb.metadata,
      modifiedAt: new Date().toISOString(),
    },
  };
}

function shouldDeleteCell(cell: SCell | undefined): boolean {
  if (!cell) return true;
  return (
    cell.type === 'empty' &&
    cell.formula === undefined &&
    !cell.styleId &&
    !cell.comment &&
    !cell.hyperlink
  );
}

// ---------------------------------------------------------------------------
// Command Factories
// ---------------------------------------------------------------------------

export interface CellPatch {
  row: number;
  col: number;
  cell: SCell | undefined;
}

export function createSetCellCommand(
  sheetId: string,
  row: number,
  col: number,
  nextCell: SCell | undefined,
  label = 'Edit Cell',
): SheetCommand<SWorkbook> {
  return createSetCellsBatchCommand(sheetId, [{ row, col, cell: nextCell }], label);
}

export function createSetCellsBatchCommand(
  sheetId: string,
  patches: readonly CellPatch[],
  label = 'Edit Cells',
): SheetCommand<SWorkbook> {
  let previous: Array<{ key: string; cell: SCell | undefined }> | null = null;
  const nextEntries = patches.map((p) => ({
    key: cellKey(p.row, p.col),
    cell: p.cell ? { ...p.cell } : undefined,
    row: p.row,
    col: p.col,
  }));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (previous === null) {
        previous = nextEntries.map(({ key }) => ({
          key,
          cell: ws.cells[key] ? { ...ws.cells[key] } : undefined,
        }));
      }
      return updateWorksheet(wb, sheetId, (curr) => {
        const cells = { ...curr.cells };
        let rowCount = curr.rowCount;
        let colCount = curr.colCount;
        for (const entry of nextEntries) {
          if (shouldDeleteCell(entry.cell)) {
            delete cells[entry.key];
          } else if (entry.cell) {
            cells[entry.key] = { ...entry.cell };
            if (entry.row + 1 > rowCount) rowCount = entry.row + 1;
            if (entry.col + 1 > colCount) colCount = entry.col + 1;
          }
        }
        return { ...curr, cells, rowCount, colCount };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!previous) return wb;
      const prevSnap = previous;
      return updateWorksheet(wb, sheetId, (curr) => {
        const cells = { ...curr.cells };
        for (const entry of prevSnap) {
          if (entry.cell) {
            cells[entry.key] = { ...entry.cell };
          } else {
            delete cells[entry.key];
          }
        }
        return { ...curr, cells };
      });
    },
  };
}

export function createSetStyleCommand(
  style: SCellStyle,
  label = 'Update Cell Style',
): SheetCommand<SWorkbook> {
  let prevStyle: SCellStyle | undefined;
  let hadPrev = false;
  const nextStyle = cloneCellStyle(style);

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      if (!hadPrev) {
        hadPrev = style.id in wb.styles;
        prevStyle = wb.styles[style.id] ? cloneCellStyle(wb.styles[style.id]) : undefined;
      }
      return {
        ...wb,
        styles: {
          ...wb.styles,
          [nextStyle.id]: cloneCellStyle(nextStyle),
        },
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
    undo(wb: SWorkbook): SWorkbook {
      const styles = { ...wb.styles };
      if (hadPrev && prevStyle) {
        styles[nextStyle.id] = cloneCellStyle(prevStyle);
      } else {
        delete styles[nextStyle.id];
      }
      return {
        ...wb,
        styles,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
  };
}

export function createSetColMetaCommand(
  sheetId: string,
  col: number,
  meta: SColMeta | undefined,
  label = 'Resize Column',
): SheetCommand<SWorkbook> {
  let prevMeta: SColMeta | undefined;
  let captured = false;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!captured) {
        captured = true;
        prevMeta = ws.colMeta[col] ? { ...ws.colMeta[col] } : undefined;
      }
      return updateWorksheet(wb, sheetId, (curr) => {
        const colMeta = { ...curr.colMeta };
        if (meta) {
          colMeta[col] = { ...meta };
        } else {
          delete colMeta[col];
        }
        return { ...curr, colMeta };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!captured) return wb;
      return updateWorksheet(wb, sheetId, (curr) => {
        const colMeta = { ...curr.colMeta };
        if (prevMeta) {
          colMeta[col] = { ...prevMeta };
        } else {
          delete colMeta[col];
        }
        return { ...curr, colMeta };
      });
    },
  };
}

export function createSetRowMetaCommand(
  sheetId: string,
  row: number,
  meta: SRowMeta | undefined,
  label = 'Resize Row',
): SheetCommand<SWorkbook> {
  let prevMeta: SRowMeta | undefined;
  let captured = false;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!captured) {
        captured = true;
        prevMeta = ws.rowMeta[row] ? { ...ws.rowMeta[row] } : undefined;
      }
      return updateWorksheet(wb, sheetId, (curr) => {
        const rowMeta = { ...curr.rowMeta };
        if (meta) {
          rowMeta[row] = { ...meta };
        } else {
          delete rowMeta[row];
        }
        return { ...curr, rowMeta };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!captured) return wb;
      return updateWorksheet(wb, sheetId, (curr) => {
        const rowMeta = { ...curr.rowMeta };
        if (prevMeta) {
          rowMeta[row] = { ...prevMeta };
        } else {
          delete rowMeta[row];
        }
        return { ...curr, rowMeta };
      });
    },
  };
}

export function createSetMergesCommand(
  sheetId: string,
  merges: readonly SMergedRange[],
  label = 'Update Merged Cells',
): SheetCommand<SWorkbook> {
  let prevMerges: SMergedRange[] | null = null;
  const nextMerges = merges.map((m) => ({ ...m }));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (prevMerges === null) {
        prevMerges = ws.merges.map((m) => ({ ...m }));
      }
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        merges: nextMerges.map((m) => ({ ...m })),
      }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevMerges) return wb;
      const snap = prevMerges;
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        merges: snap.map((m) => ({ ...m })),
      }));
    },
  };
}

export function createAddSheetCommand(
  sheet: SWorksheet,
  index?: number,
  label = 'Add Worksheet',
  addedStyles?: Record<string, SCellStyle>,
): SheetCommand<SWorkbook> {
  let prevActiveSheetId = '';
  let prevStyles: Record<string, SCellStyle> | null = null;
  const hasAddedStyles = Boolean(addedStyles && Object.keys(addedStyles).length > 0);
  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      if (!prevActiveSheetId) {
        prevActiveSheetId = wb.activeSheetId;
      }
      if (hasAddedStyles && !prevStyles) {
        prevStyles = wb.styles;
      }
      const sheets = wb.sheets.slice();
      const insertAt =
        index === undefined ? sheets.length : Math.max(0, Math.min(sheets.length, index));
      sheets.splice(insertAt, 0, sheet);
      return {
        ...wb,
        sheets,
        styles: hasAddedStyles ? { ...wb.styles, ...addedStyles } : wb.styles,
        activeSheetId: sheet.id,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
    undo(wb: SWorkbook): SWorkbook {
      const sheets = wb.sheets.filter((s) => s.id !== sheet.id);
      const nextActive = sheets.some((s) => s.id === prevActiveSheetId)
        ? prevActiveSheetId
        : sheets[0]?.id ?? wb.activeSheetId;
      return {
        ...wb,
        sheets,
        styles: prevStyles ?? wb.styles,
        activeSheetId: nextActive,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
  };
}

export function createRenameSheetCommand(
  sheetId: string,
  nextName: string,
  label = 'Rename Worksheet',
): SheetCommand<SWorkbook> {
  let prevName: string | null = null;
  const trimmed = nextName.trim();

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws || !trimmed) return wb;
      if (prevName === null) prevName = ws.name;
      return updateWorksheet(wb, sheetId, (curr) => ({ ...curr, name: trimmed }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (prevName === null) return wb;
      const oldName = prevName;
      return updateWorksheet(wb, sheetId, (curr) => ({ ...curr, name: oldName }));
    },
  };
}

export function createDeleteSheetCommand(
  sheetId: string,
  label = 'Delete Worksheet',
): SheetCommand<SWorkbook> {
  let deletedSheet: SWorksheet | null = null;
  let deletedIndex = -1;
  let prevActiveSheetId = '';

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      if (wb.sheets.length <= 1) return wb;
      const idx = wb.sheets.findIndex((s) => s.id === sheetId);
      if (idx < 0) return wb;
      if (!deletedSheet) {
        deletedSheet = wb.sheets[idx];
        deletedIndex = idx;
        prevActiveSheetId = wb.activeSheetId;
      }
      const sheets = wb.sheets.filter((s) => s.id !== sheetId);
      const nextActive =
        wb.activeSheetId === sheetId
          ? sheets[Math.min(idx, sheets.length - 1)].id
          : wb.activeSheetId;
      return {
        ...wb,
        sheets,
        activeSheetId: nextActive,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!deletedSheet || deletedIndex < 0) return wb;
      const sheets = wb.sheets.slice();
      const insertAt = Math.max(0, Math.min(sheets.length, deletedIndex));
      sheets.splice(insertAt, 0, deletedSheet);
      return {
        ...wb,
        sheets,
        activeSheetId: prevActiveSheetId || deletedSheet.id,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
  };
}

export function createReorderSheetCommand(
  fromIndex: number,
  toIndex: number,
  label = 'Reorder Worksheet',
): SheetCommand<SWorkbook> {
  const move = (sheets: readonly SWorksheet[], from: number, to: number): SWorksheet[] => {
    if (
      from === to ||
      from < 0 ||
      to < 0 ||
      from >= sheets.length ||
      to >= sheets.length
    ) {
      return sheets.slice();
    }
    const copy = sheets.slice();
    const [moved] = copy.splice(from, 1);
    copy.splice(to, 0, moved);
    return copy;
  };

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      return {
        ...wb,
        sheets: move(wb.sheets, fromIndex, toIndex),
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
    undo(wb: SWorkbook): SWorkbook {
      return {
        ...wb,
        sheets: move(wb.sheets, toIndex, fromIndex),
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
  };
}

export function createBatchColMetaCommand(
  sheetId: string,
  entries: ReadonlyArray<{ col: number; meta: SColMeta | undefined }>,
  label = 'Resize Columns',
): SheetCommand<SWorkbook> {
  let prev: Array<{ col: number; meta: SColMeta | undefined }> | null = null;
  const nextSnap = entries.map((e) => ({ col: e.col, meta: e.meta ? { ...e.meta } : undefined }));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (prev === null) {
        prev = nextSnap.map((e) => ({
          col: e.col,
          meta: ws.colMeta[e.col] ? { ...ws.colMeta[e.col] } : undefined,
        }));
      }
      return updateWorksheet(wb, sheetId, (curr) => {
        const colMeta = { ...curr.colMeta };
        for (const e of nextSnap) {
          if (e.meta) colMeta[e.col] = { ...e.meta };
          else delete colMeta[e.col];
        }
        return { ...curr, colMeta };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prev) return wb;
      const snap = prev;
      return updateWorksheet(wb, sheetId, (curr) => {
        const colMeta = { ...curr.colMeta };
        for (const e of snap) {
          if (e.meta) colMeta[e.col] = { ...e.meta };
          else delete colMeta[e.col];
        }
        return { ...curr, colMeta };
      });
    },
  };
}

export function createBatchRowMetaCommand(
  sheetId: string,
  entries: ReadonlyArray<{ row: number; meta: SRowMeta | undefined }>,
  label = 'Resize Rows',
): SheetCommand<SWorkbook> {
  let prev: Array<{ row: number; meta: SRowMeta | undefined }> | null = null;
  const nextSnap = entries.map((e) => ({ row: e.row, meta: e.meta ? { ...e.meta } : undefined }));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (prev === null) {
        prev = nextSnap.map((e) => ({
          row: e.row,
          meta: ws.rowMeta[e.row] ? { ...ws.rowMeta[e.row] } : undefined,
        }));
      }
      return updateWorksheet(wb, sheetId, (curr) => {
        const rowMeta = { ...curr.rowMeta };
        for (const e of nextSnap) {
          if (e.meta) rowMeta[e.row] = { ...e.meta };
          else delete rowMeta[e.row];
        }
        return { ...curr, rowMeta };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prev) return wb;
      const snap = prev;
      return updateWorksheet(wb, sheetId, (curr) => {
        const rowMeta = { ...curr.rowMeta };
        for (const e of snap) {
          if (e.meta) rowMeta[e.row] = { ...e.meta };
          else delete rowMeta[e.row];
        }
        return { ...curr, rowMeta };
      });
    },
  };
}

export function createSetFreezePanesCommand(
  sheetId: string,
  frozenRows: number,
  frozenCols: number,
  label = 'Freeze Panes',
): SheetCommand<SWorkbook> {
  let prev: { frozenRows: number; frozenCols: number } | null = null;
  const nextRows = Math.max(0, Math.floor(frozenRows));
  const nextCols = Math.max(0, Math.floor(frozenCols));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (prev === null) {
        prev = { frozenRows: ws.frozenRows, frozenCols: ws.frozenCols };
      }
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        frozenRows: nextRows,
        frozenCols: nextCols,
      }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prev) return wb;
      const snap = prev;
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        frozenRows: snap.frozenRows,
        frozenCols: snap.frozenCols,
      }));
    },
  };
}

export function createSetSheetTabColorCommand(
  sheetId: string,
  tabColor: string | undefined,
  label = 'Set Tab Color',
): SheetCommand<SWorkbook> {
  let prevColor: string | undefined;
  let captured = false;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!captured) {
        captured = true;
        prevColor = ws.tabColor;
      }
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        tabColor,
      }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!captured) return wb;
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        tabColor: prevColor,
      }));
    },
  };
}

export function createDuplicateSheetCommand(
  sourceSheetId: string,
  newSheet: SWorksheet,
  label = 'Duplicate Worksheet',
): SheetCommand<SWorkbook> {
  let prevActiveSheetId = '';

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      if (!prevActiveSheetId) {
        prevActiveSheetId = wb.activeSheetId;
      }
      const srcIdx = wb.sheets.findIndex((s) => s.id === sourceSheetId);
      const insertAt = srcIdx >= 0 ? srcIdx + 1 : wb.sheets.length;
      const sheets = wb.sheets.slice();
      sheets.splice(insertAt, 0, newSheet);
      return {
        ...wb,
        sheets,
        activeSheetId: newSheet.id,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
    undo(wb: SWorkbook): SWorkbook {
      const sheets = wb.sheets.filter((s) => s.id !== newSheet.id);
      const nextActive = sheets.some((s) => s.id === prevActiveSheetId)
        ? prevActiveSheetId
        : sheets[0]?.id ?? wb.activeSheetId;
      return {
        ...wb,
        sheets,
        activeSheetId: nextActive,
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
  };
}

interface SheetStructuralSnapshot {
  cells: Record<string, SCell>;
  rowMeta: Record<number, SRowMeta>;
  colMeta: Record<number, SColMeta>;
  merges: SMergedRange[];
  rowCount: number;
  colCount: number;
  frozenRows: number;
  frozenCols: number;
}

function captureStructuralSnapshot(ws: SWorksheet): SheetStructuralSnapshot {
  const cells: Record<string, SCell> = {};
  for (const [k, v] of Object.entries(ws.cells)) cells[k] = { ...v };
  const rowMeta: Record<number, SRowMeta> = {};
  for (const [k, v] of Object.entries(ws.rowMeta)) rowMeta[Number(k)] = { ...v };
  const colMeta: Record<number, SColMeta> = {};
  for (const [k, v] of Object.entries(ws.colMeta)) colMeta[Number(k)] = { ...v };
  return {
    cells,
    rowMeta,
    colMeta,
    merges: ws.merges.map((m) => ({ ...m })),
    rowCount: ws.rowCount,
    colCount: ws.colCount,
    frozenRows: ws.frozenRows,
    frozenCols: ws.frozenCols,
  };
}

function restoreStructuralSnapshot(ws: SWorksheet, snap: SheetStructuralSnapshot): SWorksheet {
  const cells: Record<string, SCell> = {};
  for (const [k, v] of Object.entries(snap.cells)) cells[k] = { ...v };
  const rowMeta: Record<number, SRowMeta> = {};
  for (const [k, v] of Object.entries(snap.rowMeta)) rowMeta[Number(k)] = { ...v };
  const colMeta: Record<number, SColMeta> = {};
  for (const [k, v] of Object.entries(snap.colMeta)) colMeta[Number(k)] = { ...v };
  return {
    ...ws,
    cells,
    rowMeta,
    colMeta,
    merges: snap.merges.map((m) => ({ ...m })),
    rowCount: snap.rowCount,
    colCount: snap.colCount,
    frozenRows: snap.frozenRows,
    frozenCols: snap.frozenCols,
  };
}

function shiftFormulaIndex(
  formula: string,
  axis: 'row' | 'col',
  atIndex: number,
  delta: number,
): string {
  // Rewrite only references at or past `atIndex` along `axis` (skipping string literals & cross-sheet refs)
  let out = '';
  let i = 0;
  while (i < formula.length) {
    if (formula[i] === '"') {
      const start = i;
      i += 1;
      while (i < formula.length) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        i += 1;
      }
      out += formula.slice(start, i);
      continue;
    }
    const segStart = i;
    while (i < formula.length && formula[i] !== '"') i += 1;
    const seg = formula.slice(segStart, i);
    const refRe =
      /(?:'(?:[^']|'')*'!|[A-Za-z0-9_.\u0080-\uFFFF]+!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/g;
    out += seg.replace(
      refRe,
      (full, absCol: string, colLetters: string, absRow: string, rowDigits: string, offset: number) => {
        if (full.includes('!')) return full;
        if (offset > 0 && /[A-Za-z0-9_.]/.test(seg[offset - 1])) return full;
        const dummyRef = `${colLetters}${rowDigits}`;
        const parsed = parseCellKey(
          (() => {
            let col = 0;
            const upper = colLetters.toUpperCase();
            for (let k = 0; k < upper.length; k += 1) col = col * 26 + (upper.charCodeAt(k) - 64);
            return `${Number(rowDigits) - 1}:${col - 1}`;
          })(),
        );
        if (!parsed) return full;
        void dummyRef;
        if (axis === 'row') {
          if (delta > 0 && parsed.row >= atIndex) {
            return shiftFormulaRefs(`${absCol}${colLetters}${absRow}${rowDigits}`, delta, 0);
          }
          if (delta < 0) {
            const delCount = -delta;
            if (parsed.row >= atIndex && parsed.row < atIndex + delCount) return '#REF!';
            if (parsed.row >= atIndex + delCount) {
              return shiftFormulaRefs(`${absCol}${colLetters}${absRow}${rowDigits}`, delta, 0);
            }
          }
        } else {
          if (delta > 0 && parsed.col >= atIndex) {
            return shiftFormulaRefs(`${absCol}${colLetters}${absRow}${rowDigits}`, 0, delta);
          }
          if (delta < 0) {
            const delCount = -delta;
            if (parsed.col >= atIndex && parsed.col < atIndex + delCount) return '#REF!';
            if (parsed.col >= atIndex + delCount) {
              return shiftFormulaRefs(`${absCol}${colLetters}${absRow}${rowDigits}`, 0, delta);
            }
          }
        }
        return full;
      },
    );
  }
  return out;
}

export function createInsertRowsCommand(
  sheetId: string,
  atRow: number,
  count = 1,
  label = 'Insert Rows',
): SheetCommand<SWorkbook> {
  const n = Math.max(1, Math.floor(count));
  const at = Math.max(0, Math.floor(atRow));
  let prevSnap: SheetStructuralSnapshot | null = null;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!prevSnap) prevSnap = captureStructuralSnapshot(ws);

      return updateWorksheet(wb, sheetId, (curr) => {
        const nextCells: Record<string, SCell> = {};
        for (const [k, cell] of Object.entries(curr.cells)) {
          const ref = parseCellKey(k);
          if (!ref) continue;
          const nextRow = ref.row >= at ? ref.row + n : ref.row;
          const cloned: SCell = { ...cell };
          if (cloned.formula !== undefined) {
            cloned.formula = shiftFormulaIndex(cloned.formula, 'row', at, n);
          }
          delete cloned.spilledFrom;
          nextCells[cellKey(nextRow, ref.col)] = cloned;
        }
        const nextRowMeta: Record<number, SRowMeta> = {};
        for (const [k, meta] of Object.entries(curr.rowMeta)) {
          const r = Number(k);
          nextRowMeta[r >= at ? r + n : r] = { ...meta };
        }
        const nextMerges = curr.merges.map((m) => {
          if (m.endRow < at) return { ...m };
          if (m.startRow >= at) {
            return { ...m, startRow: m.startRow + n, endRow: m.endRow + n };
          }
          return { ...m, endRow: m.endRow + n };
        });
        return {
          ...curr,
          cells: nextCells,
          rowMeta: nextRowMeta,
          merges: nextMerges,
          rowCount: curr.rowCount + n,
          frozenRows: curr.frozenRows >= at && curr.frozenRows > 0 ? curr.frozenRows + n : curr.frozenRows,
        };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevSnap) return wb;
      const snap = prevSnap;
      return updateWorksheet(wb, sheetId, (curr) => restoreStructuralSnapshot(curr, snap));
    },
  };
}

export function createDeleteRowsCommand(
  sheetId: string,
  atRow: number,
  count = 1,
  label = 'Delete Rows',
): SheetCommand<SWorkbook> {
  const n = Math.max(1, Math.floor(count));
  const at = Math.max(0, Math.floor(atRow));
  let prevSnap: SheetStructuralSnapshot | null = null;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!prevSnap) prevSnap = captureStructuralSnapshot(ws);

      return updateWorksheet(wb, sheetId, (curr) => {
        const nextCells: Record<string, SCell> = {};
        for (const [k, cell] of Object.entries(curr.cells)) {
          const ref = parseCellKey(k);
          if (!ref) continue;
          if (ref.row >= at && ref.row < at + n) continue;
          const nextRow = ref.row >= at + n ? ref.row - n : ref.row;
          const cloned: SCell = { ...cell };
          if (cloned.formula !== undefined) {
            cloned.formula = shiftFormulaIndex(cloned.formula, 'row', at, -n);
          }
          delete cloned.spilledFrom;
          nextCells[cellKey(nextRow, ref.col)] = cloned;
        }
        const nextRowMeta: Record<number, SRowMeta> = {};
        for (const [k, meta] of Object.entries(curr.rowMeta)) {
          const r = Number(k);
          if (r >= at && r < at + n) continue;
          nextRowMeta[r >= at + n ? r - n : r] = { ...meta };
        }
        const nextMerges: SMergedRange[] = [];
        for (const m of curr.merges) {
          if (m.endRow < at) {
            nextMerges.push({ ...m });
            continue;
          }
          if (m.startRow >= at + n) {
            nextMerges.push({ ...m, startRow: m.startRow - n, endRow: m.endRow - n });
            continue;
          }
          const nextStart = Math.min(m.startRow, at);
          const removedOverlap = Math.min(m.endRow, at + n - 1) - Math.max(m.startRow, at) + 1;
          const nextEnd = m.endRow - removedOverlap;
          if (nextEnd > nextStart || m.endCol > m.startCol) {
            nextMerges.push({ ...m, startRow: nextStart, endRow: Math.max(nextStart, nextEnd) });
          }
        }
        const nextFrozenRows =
          curr.frozenRows > at ? Math.max(at, curr.frozenRows - n) : curr.frozenRows;
        return {
          ...curr,
          cells: nextCells,
          rowMeta: nextRowMeta,
          merges: nextMerges,
          rowCount: Math.max(1, curr.rowCount - n),
          frozenRows: nextFrozenRows,
        };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevSnap) return wb;
      const snap = prevSnap;
      return updateWorksheet(wb, sheetId, (curr) => restoreStructuralSnapshot(curr, snap));
    },
  };
}

export function createInsertColsCommand(
  sheetId: string,
  atCol: number,
  count = 1,
  label = 'Insert Columns',
): SheetCommand<SWorkbook> {
  const n = Math.max(1, Math.floor(count));
  const at = Math.max(0, Math.floor(atCol));
  let prevSnap: SheetStructuralSnapshot | null = null;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!prevSnap) prevSnap = captureStructuralSnapshot(ws);

      return updateWorksheet(wb, sheetId, (curr) => {
        const nextCells: Record<string, SCell> = {};
        for (const [k, cell] of Object.entries(curr.cells)) {
          const ref = parseCellKey(k);
          if (!ref) continue;
          const nextCol = ref.col >= at ? ref.col + n : ref.col;
          const cloned: SCell = { ...cell };
          if (cloned.formula !== undefined) {
            cloned.formula = shiftFormulaIndex(cloned.formula, 'col', at, n);
          }
          delete cloned.spilledFrom;
          nextCells[cellKey(ref.row, nextCol)] = cloned;
        }
        const nextColMeta: Record<number, SColMeta> = {};
        for (const [k, meta] of Object.entries(curr.colMeta)) {
          const c = Number(k);
          nextColMeta[c >= at ? c + n : c] = { ...meta };
        }
        const nextMerges = curr.merges.map((m) => {
          if (m.endCol < at) return { ...m };
          if (m.startCol >= at) {
            return { ...m, startCol: m.startCol + n, endCol: m.endCol + n };
          }
          return { ...m, endCol: m.endCol + n };
        });
        return {
          ...curr,
          cells: nextCells,
          colMeta: nextColMeta,
          merges: nextMerges,
          colCount: curr.colCount + n,
          frozenCols: curr.frozenCols >= at && curr.frozenCols > 0 ? curr.frozenCols + n : curr.frozenCols,
        };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevSnap) return wb;
      const snap = prevSnap;
      return updateWorksheet(wb, sheetId, (curr) => restoreStructuralSnapshot(curr, snap));
    },
  };
}

export function createDeleteColsCommand(
  sheetId: string,
  atCol: number,
  count = 1,
  label = 'Delete Columns',
): SheetCommand<SWorkbook> {
  const n = Math.max(1, Math.floor(count));
  const at = Math.max(0, Math.floor(atCol));
  let prevSnap: SheetStructuralSnapshot | null = null;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!prevSnap) prevSnap = captureStructuralSnapshot(ws);

      return updateWorksheet(wb, sheetId, (curr) => {
        const nextCells: Record<string, SCell> = {};
        for (const [k, cell] of Object.entries(curr.cells)) {
          const ref = parseCellKey(k);
          if (!ref) continue;
          if (ref.col >= at && ref.col < at + n) continue;
          const nextCol = ref.col >= at + n ? ref.col - n : ref.col;
          const cloned: SCell = { ...cell };
          if (cloned.formula !== undefined) {
            cloned.formula = shiftFormulaIndex(cloned.formula, 'col', at, -n);
          }
          delete cloned.spilledFrom;
          nextCells[cellKey(ref.row, nextCol)] = cloned;
        }
        const nextColMeta: Record<number, SColMeta> = {};
        for (const [k, meta] of Object.entries(curr.colMeta)) {
          const c = Number(k);
          if (c >= at && c < at + n) continue;
          nextColMeta[c >= at + n ? c - n : c] = { ...meta };
        }
        const nextMerges: SMergedRange[] = [];
        for (const m of curr.merges) {
          if (m.endCol < at) {
            nextMerges.push({ ...m });
            continue;
          }
          if (m.startCol >= at + n) {
            nextMerges.push({ ...m, startCol: m.startCol - n, endCol: m.endCol - n });
            continue;
          }
          const nextStart = Math.min(m.startCol, at);
          const removedOverlap = Math.min(m.endCol, at + n - 1) - Math.max(m.startCol, at) + 1;
          const nextEnd = m.endCol - removedOverlap;
          if (nextEnd > nextStart || m.endRow > m.startRow) {
            nextMerges.push({ ...m, startCol: nextStart, endCol: Math.max(nextStart, nextEnd) });
          }
        }
        const nextFrozenCols =
          curr.frozenCols > at ? Math.max(at, curr.frozenCols - n) : curr.frozenCols;
        return {
          ...curr,
          cells: nextCells,
          colMeta: nextColMeta,
          merges: nextMerges,
          colCount: Math.max(1, curr.colCount - n),
          frozenCols: nextFrozenCols,
        };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevSnap) return wb;
      const snap = prevSnap;
      return updateWorksheet(wb, sheetId, (curr) => restoreStructuralSnapshot(curr, snap));
    },
  };
}

export function createApplyStyleRangeCommand(
  sheetId: string,
  cellEntries: ReadonlyArray<{ row: number; col: number; cell: SCell | undefined }>,
  nextStyles: Record<string, SCellStyle>,
  label = 'Format Cells',
): SheetCommand<SWorkbook> {
  let prevEntries: Array<{ key: string; cell: SCell | undefined }> | null = null;
  let prevStyles: Record<string, SCellStyle> | null = null;
  const nextSnap = cellEntries.map((e) => ({
    key: cellKey(e.row, e.col),
    cell: e.cell ? { ...e.cell } : undefined,
  }));
  const nextStylesSnap: Record<string, SCellStyle> = {};
  for (const [id, st] of Object.entries(nextStyles)) {
    nextStylesSnap[id] = cloneCellStyle(st);
  }

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (prevEntries === null) {
        prevEntries = nextSnap.map((e) => ({
          key: e.key,
          cell: ws.cells[e.key] ? { ...ws.cells[e.key] } : undefined,
        }));
        prevStyles = {};
        for (const [id, st] of Object.entries(wb.styles)) {
          prevStyles[id] = cloneCellStyle(st);
        }
      }
      const stylesCopy: Record<string, SCellStyle> = {};
      for (const [id, st] of Object.entries(nextStylesSnap)) {
        stylesCopy[id] = cloneCellStyle(st);
      }
      const updated = updateWorksheet(wb, sheetId, (curr) => {
        const nextCells = { ...curr.cells };
        for (const e of nextSnap) {
          if (e.cell) nextCells[e.key] = { ...e.cell };
          else delete nextCells[e.key];
        }
        return { ...curr, cells: nextCells };
      });
      return { ...updated, styles: stylesCopy };
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevEntries || !prevStyles) return wb;
      const entriesSnap = prevEntries;
      const stylesCopy: Record<string, SCellStyle> = {};
      for (const [id, st] of Object.entries(prevStyles)) {
        stylesCopy[id] = cloneCellStyle(st);
      }
      const updated = updateWorksheet(wb, sheetId, (curr) => {
        const nextCells = { ...curr.cells };
        for (const e of entriesSnap) {
          if (e.cell) nextCells[e.key] = { ...e.cell };
          else delete nextCells[e.key];
        }
        return { ...curr, cells: nextCells };
      });
      return { ...updated, styles: stylesCopy };
    },
  };
}

function cloneConditionalRules(
  rules: readonly SConditionalFormatRule[] | undefined,
): SConditionalFormatRule[] | undefined {
  if (!rules) return undefined;
  return rules.map((r) => ({ ...r, range: { ...r.range }, style: { ...r.style } }));
}

export function createSetConditionalFormatsCommand(
  sheetId: string,
  nextRules: readonly SConditionalFormatRule[] | undefined,
  label = 'Conditional Formatting',
): SheetCommand<SWorkbook> {
  let prevRules: SConditionalFormatRule[] | undefined;
  let captured = false;
  const nextSnap = cloneConditionalRules(nextRules);

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!captured) {
        prevRules = cloneConditionalRules(ws.conditionalFormats);
        captured = true;
      }
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        conditionalFormats: cloneConditionalRules(nextSnap),
      }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!captured) return wb;
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        conditionalFormats: cloneConditionalRules(prevRules),
      }));
    },
  };
}

function cloneAutoFilter(filter: SAutoFilterState | undefined): SAutoFilterState | undefined {
  if (!filter) return undefined;
  return {
    range: { ...filter.range },
    columns: Object.fromEntries(
      Object.entries(filter.columns).map(([k, v]) => [
        Number(k),
        {
          ...v,
          allowedValues: v.allowedValues ? [...v.allowedValues] : undefined,
        },
      ]),
    ),
  };
}

export function createSetAutoFilterCommand(
  sheetId: string,
  nextFilter: SAutoFilterState | undefined,
  rowMetaEntries: ReadonlyArray<{ row: number; meta: SRowMeta | undefined }>,
  label = 'AutoFilter',
): SheetCommand<SWorkbook> {
  let prevFilter: SAutoFilterState | undefined;
  let prevRows: Array<{ row: number; meta: SRowMeta | undefined }> | null = null;
  const nextFilterSnap = cloneAutoFilter(nextFilter);
  const nextRowsSnap = rowMetaEntries.map((e) => ({
    row: e.row,
    meta: e.meta ? { ...e.meta } : undefined,
  }));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (prevRows === null) {
        prevFilter = cloneAutoFilter(ws.autoFilter);
        prevRows = nextRowsSnap.map((e) => ({
          row: e.row,
          meta: ws.rowMeta[e.row] ? { ...ws.rowMeta[e.row] } : undefined,
        }));
      }
      return updateWorksheet(wb, sheetId, (curr) => {
        const rowMeta = { ...curr.rowMeta };
        for (const e of nextRowsSnap) {
          if (e.meta) rowMeta[e.row] = { ...e.meta };
          else delete rowMeta[e.row];
        }
        return {
          ...curr,
          autoFilter: cloneAutoFilter(nextFilterSnap),
          rowMeta,
        };
      });
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prevRows) return wb;
      const rowsSnap = prevRows;
      return updateWorksheet(wb, sheetId, (curr) => {
        const rowMeta = { ...curr.rowMeta };
        for (const e of rowsSnap) {
          if (e.meta) rowMeta[e.row] = { ...e.meta };
          else delete rowMeta[e.row];
        }
        return {
          ...curr,
          autoFilter: cloneAutoFilter(prevFilter),
          rowMeta,
        };
      });
    },
  };
}

export function createSetNamedRangesCommand(
  nextNamedRanges: readonly SNamedRange[],
  label = 'Update Named Ranges',
): SheetCommand<SWorkbook> {
  let prev: SNamedRange[] | null = null;
  const nextSnap = nextNamedRanges.map((nr) => ({ ...nr }));

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      if (prev === null) {
        prev = wb.namedRanges.map((nr) => ({ ...nr }));
      }
      return {
        ...wb,
        namedRanges: nextSnap.map((nr) => ({ ...nr })),
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!prev) return wb;
      return {
        ...wb,
        namedRanges: prev.map((nr) => ({ ...nr })),
        metadata: { ...wb.metadata, modifiedAt: new Date().toISOString() },
      };
    },
  };
}

export function createSetPrintSetupCommand(
  sheetId: string,
  nextPrintSetup: SPrintSetup | undefined,
  label = 'Page Setup',
): SheetCommand<SWorkbook> {
  let prev: SPrintSetup | undefined;
  let captured = false;
  const nextSnap = nextPrintSetup ? { ...nextPrintSetup } : undefined;

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!captured) {
        prev = ws.printSetup ? { ...ws.printSetup } : undefined;
        captured = true;
      }
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        printSetup: nextSnap ? { ...nextSnap } : undefined,
      }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!captured) return wb;
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        printSetup: prev ? { ...prev } : undefined,
      }));
    },
  };
}

export function createSetDrawingsCommand(
  sheetId: string,
  nextDrawings: readonly SDrawingShape[],
  label = 'Edit Drawings',
): SheetCommand<SWorkbook> {
  let prev: SDrawingShape[] | undefined;
  let prevDirty: boolean | undefined;
  let captured = false;
  const nextSnap = nextDrawings.map(cloneDrawingShape);

  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      const ws = wb.sheets.find((s) => s.id === sheetId);
      if (!ws) return wb;
      if (!captured) {
        prev = ws.drawings ? ws.drawings.map(cloneDrawingShape) : undefined;
        prevDirty = ws.drawingsDirty;
        captured = true;
      }
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        drawings: nextSnap.map(cloneDrawingShape),
        drawingsDirty: true,
      }));
    },
    undo(wb: SWorkbook): SWorkbook {
      if (!captured) return wb;
      return updateWorksheet(wb, sheetId, (curr) => ({
        ...curr,
        drawings: prev ? prev.map(cloneDrawingShape) : undefined,
        drawingsDirty: prevDirty,
      }));
    },
  };
}
