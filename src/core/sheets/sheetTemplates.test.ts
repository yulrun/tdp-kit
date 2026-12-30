import { beforeEach, describe, expect, it } from 'vitest';
import {
  BLANK_SHEET_TEMPLATE_ID,
  SHEET_TEMPLATE_OPTIONS,
  getUniqueTemplateSheetName,
  instantiateSheetFromTemplate,
} from './sheetTemplates';
import { createEmptyWorkbook } from './workbookFactory';
import { useSheetStore } from '../../store/useSheetStore';

describe('Sheet Templates (references/excel/templates.xlsx)', () => {
  it('exposes Blank Sheet plus all 4 cross-connect templates in order', () => {
    expect(SHEET_TEMPLATE_OPTIONS.map((o) => o.label)).toEqual([
      'Blank Sheet',
      '1A',
      '1A4 (25 Pair)',
      '1A4 (4 Pair)',
      '5A',
    ]);
    expect(SHEET_TEMPLATE_OPTIONS[0].id).toBe(BLANK_SHEET_TEMPLATE_ID);
    expect(SHEET_TEMPLATE_OPTIONS[0].dividerAfter).toBe(true);
  });

  it('instantiates all 4 templates visibly with remapped styles and preserved content', () => {
    const wb = createEmptyWorkbook('TestBook');
    const templateIds = ['1a', '1a4-25-pair', '1a4-4-pair', '5a'];

    for (let i = 0; i < templateIds.length; i += 1) {
      const id = templateIds[i];
      const result = instantiateSheetFromTemplate(wb, id, `ws-tpl-${i}`, i + 10);
      expect(result).not.toBeNull();
      const { sheet, addedStyles } = result!;

      expect(sheet.hidden).toBe(false);
      expect(Object.keys(sheet.cells).length).toBeGreaterThan(600);
      expect(sheet.merges.length).toBeGreaterThan(30);
      expect(Object.keys(addedStyles).length).toBeGreaterThan(0);

      // Every cell styleId must resolve either in wb.styles or addedStyles
      for (const cell of Object.values(sheet.cells)) {
        if (cell.styleId) {
          expect(wb.styles[cell.styleId] ?? addedStyles[cell.styleId]).toBeDefined();
        }
      }

      if (id === '5a') {
        expect(sheet.drawings?.length).toBe(66);
      }
    }
  });

  it('deduplicates template sheet names case-insensitively', () => {
    const wb = createEmptyWorkbook('TestBook');
    wb.sheets[0].name = '1a';
    expect(getUniqueTemplateSheetName(wb.sheets, '1A')).toBe('1A (2)');
    wb.sheets.push({ ...wb.sheets[0], id: 'ws-extra', name: '1A (2)' });
    expect(getUniqueTemplateSheetName(wb.sheets, '1A')).toBe('1A (3)');
  });

  describe('useSheetStore integration', () => {
    const getActiveWorkbook = () => {
      const s = useSheetStore.getState();
      return s.openWorkbooks.find((w) => w.id === s.activeWorkbookId)!.workbook;
    };

    beforeEach(() => {
      useSheetStore.getState().newWorkbook('TestBook');
    });

    it('adds a template worksheet via addWorksheet(undefined, templateId) and supports undo/redo', () => {
      const store = useSheetStore.getState();
      const initialCount = getActiveWorkbook().sheets.length;

      const addedId = store.addWorksheet(undefined, '1a4-25-pair');
      expect(addedId).toBeTruthy();

      const wbAfterAdd = getActiveWorkbook();
      expect(wbAfterAdd.sheets.length).toBe(initialCount + 1);
      const addedSheet = wbAfterAdd.sheets.find((s) => s.id === addedId);
      expect(addedSheet).toBeDefined();
      expect(addedSheet!.name).toBe('1A4 (25 Pair)');
      expect(addedSheet!.hidden).toBe(false);
      expect(wbAfterAdd.activeSheetId).toBe(addedId);
      expect(Object.keys(addedSheet!.cells).length).toBeGreaterThan(600);

      // Adding the same template a second time creates a unique name
      const secondId = useSheetStore.getState().addWorksheet(undefined, '1a4-25-pair');
      const wbAfterSecond = getActiveWorkbook();
      expect(wbAfterSecond.sheets.find((s) => s.id === secondId)?.name).toBe(
        '1A4 (25 Pair) (2)',
      );

      // Undo removes the second sheet cleanly
      useSheetStore.getState().undo();
      const wbAfterUndo = getActiveWorkbook();
      expect(wbAfterUndo.sheets.length).toBe(initialCount + 1);
      expect(wbAfterUndo.sheets.some((s) => s.id === secondId)).toBe(false);

      // Redo restores it cleanly
      useSheetStore.getState().redo();
      const wbAfterRedo = getActiveWorkbook();
      expect(wbAfterRedo.sheets.length).toBe(initialCount + 2);
      expect(wbAfterRedo.sheets.some((s) => s.id === secondId)).toBe(true);
    });
  });
});
