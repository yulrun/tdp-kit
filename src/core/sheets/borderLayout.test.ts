import { describe, expect, it, beforeEach } from 'vitest';
import {
  computeQuadrantBorderLayout,
  getBorderSidePriority,
  getEffectiveCellStyleId,
  resolveSharedBorderSide,
} from './borderLayout';
import { formatBorderSideCss, getBorderSideWeight } from './styleUtils';
import {
  createEmptyWorkbook,
  getOrCreateStyleId,
  serializeStyleKey,
} from './workbookFactory';
import { useSheetStore } from '../../store/useSheetStore';
import type { SCellBorders, SCellStyle, SWorkbook } from '../../types/sheets';

function makeWorkbookWithBorders(
  cellBorders: Record<string, SCellBorders>,
  opts?: {
    merges?: SWorkbook['sheets'][number]['merges'];
    rowMeta?: SWorkbook['sheets'][number]['rowMeta'];
    colMeta?: SWorkbook['sheets'][number]['colMeta'];
  },
) {
  const wb = createEmptyWorkbook('Borders.xlsx', 'xlsx');
  const ws = wb.sheets[0];
  for (const [k, borders] of Object.entries(cellBorders)) {
    const sid = getOrCreateStyleId(wb, { borders });
    ws.cells[k] = { value: k, type: 'string', styleId: sid };
  }
  if (opts?.merges) ws.merges = opts.merges;
  if (opts?.rowMeta) ws.rowMeta = opts.rowMeta;
  if (opts?.colMeta) ws.colMeta = opts.colMeta;
  return { wb, ws };
}

function makeUniformOffsets(sizes: number[]): number[] {
  const out = [0];
  let acc = 0;
  for (const s of sizes) {
    acc += s;
    out.push(acc);
  }
  return out;
}

describe('borderLayout', () => {
  describe('priority and conflict resolution', () => {
    it('orders border priorities matching Excel precedence and breaks ties to bottom/right', () => {
      expect(getBorderSidePriority({ style: 'thick' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'double', weight: 'thick' }),
      );
      expect(getBorderSidePriority({ style: 'double', weight: 'thin' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'medium' }),
      );
      expect(getBorderSidePriority({ style: 'medium' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'dashed', weight: 'medium' }),
      );
      expect(getBorderSidePriority({ style: 'dashed', weight: 'medium' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'thin' }),
      );
      expect(getBorderSidePriority({ style: 'thin' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'dashed', weight: 'thin' }),
      );
      expect(getBorderSidePriority({ style: 'dashed', weight: 'thin' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'dotted', weight: 'thin' }),
      );
      expect(getBorderSidePriority({ style: 'dotted', weight: 'thin' })).toBeGreaterThan(
        getBorderSidePriority({ style: 'hair' }),
      );

      // Tie breaks to sideB (bottom/right cell)
      const winner = resolveSharedBorderSide(
        { style: 'thin', color: '#FF0000' },
        { style: 'thin', color: '#0000FF' },
      );
      expect(winner?.color).toBe('#0000FF');

      // Higher priority wins even if it is sideA
      const thickWins = resolveSharedBorderSide(
        { style: 'thick', color: '#FF0000' },
        { style: 'thin', color: '#0000FF' },
      );
      expect(thickWins).toEqual({ style: 'thick', color: '#FF0000' });
    });

    it('treats slantDashDot as medium default weight and formats CSS cleanly', () => {
      expect(getBorderSideWeight({ style: 'slantDashDot' })).toBe('medium');
      expect(formatBorderSideCss({ style: 'hair', color: '#112233' })).toBe('1px dotted #112233');
      expect(formatBorderSideCss({ style: 'dashDot', color: '#000000' })).toBe('1px dashed #000000');
      expect(formatBorderSideCss({ style: 'dashDotDot', color: '#000000', weight: 'medium' })).toBe(
        '2px dashed #000000',
      );
      expect(formatBorderSideCss({ style: 'slantDashDot', color: '#000000' })).toBe(
        '2px dashed #000000',
      );
    });
  });

  describe('shared-edge deduplication & pixel geometry', () => {
    it('deduplicates shared edges between adjacent cells instead of doubling', () => {
      const thin = { style: 'thin' as const, color: '#000000' };
      const { wb, ws } = makeWorkbookWithBorders({
        '0:0': { right: thin, bottom: thin },
        '0:1': { left: thin },
        '1:0': { top: thin },
      });
      const rowOffsets = makeUniformOffsets([20, 20, 20]);
      const colOffsets = makeUniformOffsets([80, 80, 80]);

      const layout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets,
        colOffsets,
        rowCount: 3,
        colCount: 3,
        startRow: 0,
        endRow: 2,
        startCol: 0,
        endCol: 2,
        zoom: 1,
      });

      // Exactly 1 vertical line at x=79.5 and 1 horizontal line at y=19.5
      const verticals = layout.lines.filter((l) => l.x1 === l.x2);
      const horizontals = layout.lines.filter((l) => l.y1 === l.y2);
      expect(verticals).toHaveLength(1);
      expect(horizontals).toHaveLength(1);
      expect(verticals[0].x1).toBe(79.5);
      expect(horizontals[0].y1).toBe(19.5);
      expect(layout.coveredRightEdges.has('0:0')).toBe(true);
      expect(layout.coveredBottomEdges.has('0:0')).toBe(true);
    });

    it('keeps row 0 / col 0 borders non-negative and aligns double borders without overlap', () => {
      const dbl = { style: 'double' as const, weight: 'thin' as const, color: '#000000' };
      const thick = { style: 'thick' as const, weight: 'thick' as const, color: '#111111' };
      const { wb, ws } = makeWorkbookWithBorders({
        '0:0': { top: thick, left: thick, bottom: dbl, right: dbl },
      });
      const rowOffsets = makeUniformOffsets([22, 22]);
      const colOffsets = makeUniformOffsets([100, 100]);

      for (const zoom of [1, 1.5]) {
        const layout = computeQuadrantBorderLayout({
          worksheet: ws,
          styles: wb.styles,
          rowOffsets: rowOffsets.map((v) => Math.round(v * zoom)),
          colOffsets: colOffsets.map((v) => Math.round(v * zoom)),
          rowCount: 2,
          colCount: 2,
          startRow: 0,
          endRow: 1,
          startCol: 0,
          endCol: 1,
          zoom,
        });

        for (const l of layout.lines) {
          expect(l.x1).toBeGreaterThanOrEqual(0);
          expect(l.y1).toBeGreaterThanOrEqual(0);
          expect(l.x2).toBeGreaterThanOrEqual(0);
          expect(l.y2).toBeGreaterThanOrEqual(0);
        }

        // Bottom double border yields 2 parallel horizontal lines separated by gap
        const dblH = layout.lines.filter((l) => l.y1 === l.y2 && l.stroke === '#000000');
        expect(dblH).toHaveLength(2);
        const sep = Math.abs(dblH[1].y1 - dblH[0].y1);
        expect(sep).toBeGreaterThan(dblH[0].strokeWidth);

        // Thick outer top and left edges at zoom=1 cover flush corner [0, 0]
        if (zoom === 1) {
          const topLine = layout.lines.find((l) => l.y1 === l.y2 && l.y1 === 1.5);
          const leftLine = layout.lines.find((l) => l.x1 === l.x2 && l.x1 === 1.5);
          expect(topLine?.x1).toBe(0);
          expect(topLine?.strokeWidth).toBe(3);
          expect(leftLine?.y1).toBe(0);
          expect(leftLine?.strokeWidth).toBe(3);
        }
      }
    });

    it('coalesces contiguous identical segments into a single line', () => {
      const med = { style: 'medium' as const, color: '#224466' };
      const { wb, ws } = makeWorkbookWithBorders({
        '0:0': { bottom: med },
        '0:1': { bottom: med },
        '0:2': { bottom: med },
        '0:3': { bottom: { style: 'medium', color: '#AA0000' } },
      });
      const rowOffsets = makeUniformOffsets([20, 20]);
      const colOffsets = makeUniformOffsets([50, 50, 50, 50]);

      const layout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets,
        colOffsets,
        rowCount: 2,
        colCount: 4,
        startRow: 0,
        endRow: 1,
        startCol: 0,
        endCol: 3,
        zoom: 1,
      });

      expect(layout.lines).toHaveLength(2);
      const blueLine = layout.lines.find((l) => l.stroke === '#224466')!;
      expect(blueLine.x1).toBe(0);
      expect(blueLine.x2).toBe(151); // medium flush end extension
      expect(layout.coveredBottomEdges.has('0:0')).toBe(true);
      expect(layout.coveredBottomEdges.has('0:1')).toBe(true);
      expect(layout.coveredBottomEdges.has('0:2')).toBe(true);
      expect(layout.coveredBottomEdges.has('0:3')).toBe(true);
    });
  });

  describe('merges, hidden rows/cols, and row/col default styles', () => {
    it('suppresses internal merged edges, respects covered-cell perimeter borders, and falls back to anchor', () => {
      const thin = { style: 'thin' as const, color: '#000000' };
      const thick = { style: 'thick' as const, color: '#FF0000' };
      const { wb, ws } = makeWorkbookWithBorders(
        {
          // Anchor has top, left, right, bottom thin; internal right/bottom must NOT render
          '0:0': { top: thin, left: thin, right: thin, bottom: thin },
          // Covered cell (1,1) explicitly overrides right border with thick red
          '1:1': { right: thick },
        },
        { merges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }] },
      );

      const layout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets: makeUniformOffsets([20, 20, 20]),
        colOffsets: makeUniformOffsets([60, 60, 60]),
        rowCount: 3,
        colCount: 3,
        startRow: 0,
        endRow: 2,
        startCol: 0,
        endCol: 2,
        zoom: 1,
      });

      // No internal vertical line at x=60 (59.5) and no internal horizontal line at y=20 (19.5)
      expect(layout.lines.some((l) => l.x1 === l.x2 && l.x1 === 59.5)).toBe(false);
      expect(layout.lines.some((l) => l.y1 === l.y2 && l.y1 === 19.5)).toBe(false);

      // Anchor fallback paints bottom across BOTH cols 0 and 1 (0..120)
      const bottomLine = layout.lines.find((l) => l.y1 === l.y2 && l.y1 === 39.5);
      expect(bottomLine).toBeDefined();
      expect(bottomLine?.x1).toBe(0);
      expect(bottomLine?.x2).toBe(120);

      // Right edge: row 0 inherits thin black from anchor; row 1 uses thick red override
      const rightThin = layout.lines.find((l) => l.x1 === l.x2 && l.stroke === '#000000' && l.x1 > 100);
      const rightThick = layout.lines.find((l) => l.x1 === l.x2 && l.stroke === '#FF0000');
      expect(rightThin).toBeDefined();
      expect(rightThick).toBeDefined();
      expect(rightThick?.strokeWidth).toBe(3);
    });

    it('skips hidden zero-height rows and resolves row/col default styleId', () => {
      const wb = createEmptyWorkbook('Hidden.xlsx', 'xlsx');
      const ws = wb.sheets[0];
      const rowSid = getOrCreateStyleId(wb, {
        borders: { bottom: { style: 'medium', color: '#00AA00' } },
      });
      const colSid = getOrCreateStyleId(wb, {
        borders: { right: { style: 'dashed', weight: 'thin', color: '#0000AA' } },
      });
      ws.rowMeta[0] = { styleId: rowSid };
      ws.rowMeta[1] = { hidden: true };
      ws.colMeta[0] = { styleId: colSid };

      expect(getEffectiveCellStyleId(ws, 0, 0)).toBe(rowSid); // row overrides col
      expect(getEffectiveCellStyleId(ws, 2, 0)).toBe(colSid);

      // Row 1 is hidden (height 0): offsets [0, 20, 20, 40]
      const layout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets: [0, 20, 20, 40],
        colOffsets: [0, 60, 120],
        rowCount: 3,
        colCount: 2,
        startRow: 0,
        endRow: 2,
        startCol: 0,
        endCol: 1,
        zoom: 1,
      });

      // Row 0 bottom border appears once at y=20 (not duplicated for hidden row 1)
      const hLines = layout.lines.filter((l) => l.y1 === l.y2);
      expect(hLines).toHaveLength(1);
      expect(hLines[0].stroke).toBe('#00AA00');
      expect(layout.coveredBottomEdges.has('0:0')).toBe(true);
      expect(layout.coveredBottomEdges.has('0:1')).toBe(true);
      expect(layout.coveredBottomEdges.has('1:0')).toBe(false);

      // Dashed vertical right border of col 0 spans only visible rows 0 and 2 (0..40)
      const vLines = layout.lines.filter((l) => l.x1 === l.x2);
      expect(vLines).toHaveLength(1);
      expect(vLines[0].stroke).toBe('#0000AA');
      expect(vLines[0].strokeDasharray).toBeDefined();
    });
  });

  describe('style deduplication', () => {
    it('distinguishes borders that differ only by weight in serializeStyleKey', () => {
      const thinDash: Omit<SCellStyle, 'id'> = {
        borders: { bottom: { style: 'dashed', weight: 'thin', color: '#000000' } },
      };
      const medDash: Omit<SCellStyle, 'id'> = {
        borders: { bottom: { style: 'dashed', weight: 'medium', color: '#000000' } },
      };
      expect(serializeStyleKey(thinDash)).not.toBe(serializeStyleKey(medDash));
    });
  });

  describe('useSheetStore.applyBorderPreset neighbor cleanup', () => {
    beforeEach(() => {
      useSheetStore.getState().newWorkbook('BorderStoreTest');
    });

    it('clears facing neighbor borders on none and when replacing thick shared edge with thin', () => {
      const store = useSheetStore.getState();
      // Apply thick outside border on A1 (0:0)
      store.setSelection({ row: 0, col: 0 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
      store.applyBorderPreset('all', { color: '#000000', lineStyle: 'solid', weight: 'thick' });

      // Now select B1 (0:1) and apply thin left border -> must clear A1.right so thin shows immediately
      store.setSelection({ row: 0, col: 1 }, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 });
      store.applyBorderPreset('left', { color: '#0000FF', lineStyle: 'solid', weight: 'thin' });

      let session = useSheetStore.getState().openWorkbooks.find(
        (s) => s.id === useSheetStore.getState().activeWorkbookId,
      )!;
      let ws = session.workbook.sheets[0];
      const a1Borders = session.workbook.styles[ws.cells['0:0'].styleId!].borders;
      const b1Borders = session.workbook.styles[ws.cells['0:1'].styleId!].borders;
      expect(a1Borders?.right).toBeUndefined();
      expect(a1Borders?.top?.style).toBe('thick');
      expect(b1Borders?.left).toEqual({ style: 'thin', weight: 'thin', color: '#0000FF' });

      // Apply 'none' on A1 -> must clear B1.left as well
      store.setSelection({ row: 0, col: 0 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
      store.applyBorderPreset('none');

      session = useSheetStore.getState().openWorkbooks.find(
        (s) => s.id === useSheetStore.getState().activeWorkbookId,
      )!;
      ws = session.workbook.sheets[0];
      expect(session.workbook.styles[ws.cells['0:0'].styleId!].borders).toBeUndefined();
      expect(session.workbook.styles[ws.cells['0:1'].styleId!].borders?.left).toBeUndefined();
    });

    it('applies thick bottom borders to all perimeter cells when a merged cell is selected', () => {
      const store = useSheetStore.getState();
      store.setSelection({ row: 1, col: 0 }, { startRow: 1, startCol: 0, endRow: 1, endCol: 3 });
      store.mergeSelection(false);
      // Selecting a covered sub-cell inside A2:D2 snaps back to the full merged range
      store.setSelection({ row: 1, col: 2 });
      expect(useSheetStore.getState().activeCell).toEqual({ row: 1, col: 0 });
      expect(useSheetStore.getState().selection).toEqual({
        startRow: 1,
        startCol: 0,
        endRow: 1,
        endCol: 3,
      });

      store.applyBorderPreset('bottom', { color: '#000000', lineStyle: 'solid', weight: 'thick' });
      const session = useSheetStore.getState().openWorkbooks.find(
        (s) => s.id === useSheetStore.getState().activeWorkbookId,
      )!;
      const ws = session.workbook.sheets[0];
      for (let c = 0; c <= 3; c += 1) {
        const sid = ws.cells[`1:${c}`]?.styleId;
        expect(sid).toBeDefined();
        expect(session.workbook.styles[sid!].borders?.bottom).toEqual({
          style: 'thick',
          weight: 'thick',
          color: '#000000',
        });
      }
    });
  });

  describe('merge anchor precedence and frozen row clamping', () => {
    it('prefers merge anchor explicit thick border over weaker colMeta default border', () => {
      const { wb, ws } = makeWorkbookWithBorders(
        { '0:0': { bottom: { style: 'thick', weight: 'thick', color: '#000000' } } },
        { merges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 3 }] },
      );
      const thinColSid = getOrCreateStyleId(wb, {
        borders: { bottom: { style: 'thin', weight: 'thin', color: '#999999' } },
      });
      ws.colMeta[1] = { styleId: thinColSid };

      const layout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets: makeUniformOffsets([24, 24]),
        colOffsets: makeUniformOffsets([60, 60, 60, 60]),
        rowCount: 2,
        colCount: 4,
        startRow: 0,
        endRow: 1,
        startCol: 0,
        endCol: 3,
        zoom: 1,
      });

      const bottomLines = layout.lines.filter((l) => l.y1 === l.y2 && l.y1 === 23.5);
      expect(bottomLines).toHaveLength(1);
      expect(bottomLines[0].strokeWidth).toBe(3);
      expect(bottomLines[0].stroke).toBe('#000000');
      expect(bottomLines[0].x2).toBeGreaterThanOrEqual(240);
    });

    it('clamps thick bottom border inward on frozen header rows and avoids duplicating in main quadrant', () => {
      const { wb, ws } = makeWorkbookWithBorders({
        '0:0': { bottom: { style: 'thick', weight: 'thick', color: '#111111' } },
        '0:1': { bottom: { style: 'thick', weight: 'thick', color: '#111111' } },
      });
      const rowOffsets = makeUniformOffsets([24, 24, 24]);
      const colOffsets = makeUniformOffsets([80, 80]);

      const topLayout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets,
        colOffsets,
        rowCount: 3,
        colCount: 2,
        startRow: 0,
        endRow: 0,
        startCol: 0,
        endCol: 1,
        zoom: 1,
        clampEndRow: true,
      });

      expect(topLayout.lines).toHaveLength(1);
      expect(topLayout.lines[0].strokeWidth).toBe(3);
      expect(topLayout.lines[0].y1).toBe(22.5); // [21, 24] strictly inside frozen band height 24

      const mainLayout = computeQuadrantBorderLayout({
        worksheet: ws,
        styles: wb.styles,
        rowOffsets,
        colOffsets,
        rowCount: 3,
        colCount: 2,
        startRow: 1,
        endRow: 2,
        startCol: 0,
        endCol: 1,
        zoom: 1,
        minRow: 1,
      });

      expect(mainLayout.lines).toHaveLength(0);
    });
  });
});
