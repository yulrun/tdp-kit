/**
 * Transactional Command Pattern Undo/Redo Engine for TDP Kit Spreadsheets.
 * Pure TypeScript module (zero React / DOM dependencies).
 */

import type {
  SCell,
  SCellStyle,
  SColMeta,
  SMergedRange,
  SRowMeta,
  SWorkbook,
  SWorksheet,
} from '../../types/sheets';
import { cellKey } from './cellAddress';
import { cloneCellStyle } from './workbookFactory';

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
): SheetCommand<SWorkbook> {
  let prevActiveSheetId = '';
  return {
    label,
    timestamp: Date.now(),
    execute(wb: SWorkbook): SWorkbook {
      if (!prevActiveSheetId) {
        prevActiveSheetId = wb.activeSheetId;
      }
      const sheets = wb.sheets.slice();
      const insertAt =
        index === undefined ? sheets.length : Math.max(0, Math.min(sheets.length, index));
      sheets.splice(insertAt, 0, sheet);
      return {
        ...wb,
        sheets,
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
