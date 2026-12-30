/**
 * Sheet template registry and pure-TS instantiation helpers.
 * Zero React / DOM dependencies.
 */

import type { SCellStyle, SWorkbook, SWorksheet } from '../../types/sheets';
import {
  GENERATED_SHEET_TEMPLATES,
  GENERATED_SHEET_TEMPLATE_STYLES,
} from './sheetTemplatesData';
import {
  cloneWorksheet,
  getNextWorksheetName,
  getOrCreateStyleId,
} from './workbookFactory';

export interface SheetTemplateOption {
  id: string;
  label: string;
  description: string;
  dividerAfter?: boolean;
}

export const BLANK_SHEET_TEMPLATE_ID = 'blank';

export const SHEET_TEMPLATE_OPTIONS: readonly SheetTemplateOption[] = [
  {
    id: BLANK_SHEET_TEMPLATE_ID,
    label: 'Blank Sheet',
    description: 'Empty worksheet',
    dividerAfter: GENERATED_SHEET_TEMPLATES.length > 0,
  },
  ...GENERATED_SHEET_TEMPLATES.map((tpl) => ({
    id: tpl.id,
    label: tpl.label,
    description: tpl.description,
  })),
];

/** Returns a unique worksheet name based on `baseName`, appending ` (N)` on collision. */
export function getUniqueTemplateSheetName(
  existingSheets: readonly SWorksheet[],
  baseName: string,
): string {
  const existing = new Set(existingSheets.map((s) => s.name.toLowerCase()));
  const trimmed = baseName.trim() || 'Sheet';
  if (!existing.has(trimmed.toLowerCase())) {
    return trimmed;
  }
  let suffix = 2;
  while (existing.has(`${trimmed} (${suffix})`.toLowerCase())) {
    suffix += 1;
  }
  return `${trimmed} (${suffix})`;
}

/**
 * Clones a built-in sheet template for insertion into `wb`, remapping all
 * referenced styles into `wb.styles` without ID collisions.
 */
export function instantiateSheetFromTemplate(
  wb: SWorkbook,
  templateId: string,
  newId: string,
  newSheetId: number,
  explicitName?: string,
): { sheet: SWorksheet; addedStyles: Record<string, SCellStyle> } | null {
  const entry = GENERATED_SHEET_TEMPLATES.find((t) => t.id === templateId);
  if (!entry) return null;

  const sheet = cloneWorksheet(entry.sheet);
  sheet.id = newId;
  sheet.sheetId = newSheetId;
  sheet.hidden = false;
  sheet.name =
    explicitName?.trim() || getNextWorksheetName(wb.sheets);

  // Remap template styleIds onto target workbook styles without mutating wb.styles
  const draftWb: SWorkbook = {
    ...wb,
    styles: { ...wb.styles },
  };
  const styleIdMap = new Map<string, string>();
  const addedStyles: Record<string, SCellStyle> = {};

  const resolveStyleId = (oldId: string | undefined): string | undefined => {
    if (!oldId) return undefined;
    const cached = styleIdMap.get(oldId);
    if (cached) return cached;
    const srcStyle = GENERATED_SHEET_TEMPLATE_STYLES[oldId];
    if (!srcStyle) return undefined;
    const { id: _ignored, ...styleInput } = srcStyle;
    const nextId = getOrCreateStyleId(draftWb, styleInput);
    if (!wb.styles[nextId] && draftWb.styles[nextId]) {
      addedStyles[nextId] = draftWb.styles[nextId];
    }
    styleIdMap.set(oldId, nextId);
    return nextId;
  };

  for (const cell of Object.values(sheet.cells)) {
    if (cell.styleId) {
      cell.styleId = resolveStyleId(cell.styleId);
    }
  }
  for (const rowMeta of Object.values(sheet.rowMeta)) {
    if (rowMeta.styleId) {
      rowMeta.styleId = resolveStyleId(rowMeta.styleId);
    }
  }
  for (const colMeta of Object.values(sheet.colMeta)) {
    if (colMeta.styleId) {
      colMeta.styleId = resolveStyleId(colMeta.styleId);
    }
  }

  return { sheet, addedStyles };
}
