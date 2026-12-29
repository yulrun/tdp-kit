/**
 * Pure TypeScript OOXML DrawingML layout engine for spreadsheet quadrants.
 * Resolves cell-anchored (`twoCell`, `oneCell`, `absolute`) and grouped shapes
 * against rendered row/column offset arrays, computes zoom-scaled SVG geometry,
 * arrowheads, dash patterns, transforms, and text layout.
 *
 * Zero React / DOM imports.
 */

import type {
  SDrawingAnchor,
  SDrawingArrowEnd,
  SDrawingDashStyle,
  SDrawingShape,
  SWorksheet,
} from '../../types/sheets';

/** Standard OpenXML EMU-to-CSS-pixel factor at 96 DPI (914400 / 96). */
export const EMU_PER_PX = 9525;

export interface DrawingSvgBox {
  top: number;
  left: number;
  width: number;
  height: number;
}

export interface DrawingMarkerDef {
  id: string;
  type: Exclude<SDrawingArrowEnd['type'], 'none'>;
  color: string;
  opacity?: number;
  widthPx: number;
  lengthPx: number;
  orient: 'auto-start-reverse' | 'auto';
}

export interface DrawingRenderText {
  content: string;
  lines: string[];
  x: number;
  y: number;
  width: number;
  height: number;
  color: string;
  fontSizePx: number;
  fontFamily: string;
  textAnchor: 'start' | 'middle' | 'end';
  verticalAlign: 'top' | 'middle' | 'bottom';
  lineHeightPx: number;
  transform?: string;
}

export interface DrawingRenderShape {
  id: string;
  name?: string;
  element: 'line' | 'rect' | 'ellipse' | 'path';
  x1?: number;
  y1?: number;
  x2?: number;
  y2?: number;
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  rx?: number;
  ry?: number;
  cx?: number;
  cy?: number;
  d?: string;
  stroke: string;
  strokeWidth: number;
  strokeOpacity?: number;
  strokeDasharray?: string;
  strokeLinecap: 'butt' | 'round' | 'square';
  strokeLinejoin: 'round' | 'bevel' | 'miter';
  fill: string;
  fillOpacity?: number;
  markerStart?: string;
  markerEnd?: string;
  transform?: string;
  text?: DrawingRenderText;
}

export interface QuadrantDrawingLayout {
  svgBox: DrawingSvgBox;
  markers: DrawingMarkerDef[];
  shapes: DrawingRenderShape[];
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
}

export interface ComputeQuadrantDrawingLayoutParams {
  worksheet: SWorksheet;
  rowOffsets: Float64Array | readonly number[];
  colOffsets: Float64Array | readonly number[];
  rowCount: number;
  colCount: number;
  defaultRowHeightPx: number;
  defaultColWidthPx: number;
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
  zoom: number;
  quadrantId: string;
  defaultStrokeColor?: string;
}

interface ResolvedBox {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

function resolveAxisPx(
  index: number,
  offsetEmu: number,
  offsets: Float64Array | readonly number[],
  count: number,
  defaultSizePx: number,
  zoom: number,
): number {
  if (index < 0) return 0;
  const offsetPx = (offsetEmu / EMU_PER_PX) * zoom;
  if (index >= count) {
    const base = count > 0 ? offsets[count] : 0;
    return base + (index - count) * defaultSizePx * zoom + offsetPx;
  }
  const start = offsets[index];
  const size = offsets[index + 1] - start;
  if (size <= 0) {
    // Hidden row or column collapses its internal offset to 0
    return start;
  }
  return start + offsetPx;
}

function resolveAnchorBox(
  anchor: SDrawingAnchor,
  rowOffsets: Float64Array | readonly number[],
  colOffsets: Float64Array | readonly number[],
  rowCount: number,
  colCount: number,
  defaultRowHeightPx: number,
  defaultColWidthPx: number,
  zoom: number,
): ResolvedBox {
  if (anchor.type === 'twoCell') {
    return {
      x1: resolveAxisPx(anchor.from.col, anchor.from.colOffEmu, colOffsets, colCount, defaultColWidthPx, zoom),
      y1: resolveAxisPx(anchor.from.row, anchor.from.rowOffEmu, rowOffsets, rowCount, defaultRowHeightPx, zoom),
      x2: resolveAxisPx(anchor.to.col, anchor.to.colOffEmu, colOffsets, colCount, defaultColWidthPx, zoom),
      y2: resolveAxisPx(anchor.to.row, anchor.to.rowOffEmu, rowOffsets, rowCount, defaultRowHeightPx, zoom),
    };
  }
  if (anchor.type === 'oneCell') {
    const x1 = resolveAxisPx(anchor.from.col, anchor.from.colOffEmu, colOffsets, colCount, defaultColWidthPx, zoom);
    const y1 = resolveAxisPx(anchor.from.row, anchor.from.rowOffEmu, rowOffsets, rowCount, defaultRowHeightPx, zoom);
    return {
      x1,
      y1,
      x2: x1 + (anchor.widthEmu / EMU_PER_PX) * zoom,
      y2: y1 + (anchor.heightEmu / EMU_PER_PX) * zoom,
    };
  }
  const x1 = (anchor.xEmu / EMU_PER_PX) * zoom;
  const y1 = (anchor.yEmu / EMU_PER_PX) * zoom;
  return {
    x1,
    y1,
    x2: x1 + (anchor.widthEmu / EMU_PER_PX) * zoom,
    y2: y1 + (anchor.heightEmu / EMU_PER_PX) * zoom,
  };
}

function getDashArray(dash: SDrawingDashStyle | undefined, strokeWidth: number): string | undefined {
  if (!dash || dash === 'solid') return undefined;
  const s = Math.max(1, strokeWidth);
  switch (dash) {
    case 'dot':
      return `${s} ${s * 2}`;
    case 'sysDot':
      return `${s} ${s}`;
    case 'sysDash':
      return `${s * 3} ${s}`;
    case 'dash':
      return `${s * 4} ${s * 3}`;
    case 'dashDot':
      return `${s * 4} ${s * 3} ${s} ${s * 3}`;
    case 'lgDash':
      return `${s * 8} ${s * 3}`;
    case 'lgDashDot':
      return `${s * 8} ${s * 3} ${s} ${s * 3}`;
    case 'lgDashDotDot':
      return `${s * 8} ${s * 3} ${s} ${s * 3} ${s} ${s * 3}`;
    default:
      return undefined;
  }
}

function arrowSizeMultiplier(size?: 'sm' | 'med' | 'lg'): number {
  switch (size) {
    case 'sm':
      return 2.2;
    case 'lg':
      return 4.5;
    case 'med':
    default:
      return 3.2;
  }
}

function normalizeAdjust(raw: number | undefined, fallback: number): number {
  if (raw === undefined || !Number.isFinite(raw)) return fallback;
  // OOXML preset adjust values are typically scaled by 100000 (0..100000 -> 0..1)
  if (Math.abs(raw) > 2) return Math.max(0, Math.min(1, raw / 100000));
  return Math.max(0, Math.min(1, raw));
}

function fmt(n: number): string {
  return Number.isInteger(n) ? String(n) : n.toFixed(2).replace(/\.?0+$/, '');
}

function isLineOrConnectorPreset(preset: string, kind: SDrawingShape['kind']): boolean {
  if (kind === 'connector') return true;
  return /^(?:line|lineInv|straightConnector\d*|bentConnector\d*|curvedConnector\d*)$/i.test(preset);
}

function buildBentConnectorPath(
  sx: number,
  sy: number,
  ex: number,
  ey: number,
  preset: string,
  adjustValues?: Record<string, number>,
): string {
  const adj1 = normalizeAdjust(adjustValues?.adj1, 0.5);
  const adj2 = normalizeAdjust(adjustValues?.adj2, 0.5);
  const adj3 = normalizeAdjust(adjustValues?.adj3, 0.5);
  const lower = preset.toLowerCase();

  if (lower === 'bentconnector2') {
    return `M ${fmt(sx)} ${fmt(sy)} L ${fmt(ex)} ${fmt(sy)} L ${fmt(ex)} ${fmt(ey)}`;
  }
  if (lower === 'bentconnector4') {
    const mx = sx + (ex - sx) * adj1;
    const my = sy + (ey - sy) * adj2;
    return `M ${fmt(sx)} ${fmt(sy)} L ${fmt(mx)} ${fmt(sy)} L ${fmt(mx)} ${fmt(my)} L ${fmt(ex)} ${fmt(my)} L ${fmt(ex)} ${fmt(ey)}`;
  }
  if (lower === 'bentconnector5') {
    const xA = sx + (ex - sx) * adj1;
    const yB = sy + (ey - sy) * adj2;
    const xC = sx + (ex - sx) * adj3;
    return (
      `M ${fmt(sx)} ${fmt(sy)} L ${fmt(xA)} ${fmt(sy)} L ${fmt(xA)} ${fmt(yB)} ` +
      `L ${fmt(xC)} ${fmt(yB)} L ${fmt(xC)} ${fmt(ey)} L ${fmt(ex)} ${fmt(ey)}`
    );
  }
  // Default: bentConnector3
  const mx = sx + (ex - sx) * adj1;
  return `M ${fmt(sx)} ${fmt(sy)} L ${fmt(mx)} ${fmt(sy)} L ${fmt(mx)} ${fmt(ey)} L ${fmt(ex)} ${fmt(ey)}`;
}

function buildCurvedConnectorPath(
  sx: number,
  sy: number,
  ex: number,
  ey: number,
  preset: string,
  adjustValues?: Record<string, number>,
): string {
  const adj1 = normalizeAdjust(adjustValues?.adj1, 0.5);
  const lower = preset.toLowerCase();

  if (lower === 'curvedconnector2') {
    return `M ${fmt(sx)} ${fmt(sy)} Q ${fmt(ex)} ${fmt(sy)} ${fmt(ex)} ${fmt(ey)}`;
  }
  const cx = sx + (ex - sx) * adj1;
  if (lower === 'curvedconnector4' || lower === 'curvedconnector5') {
    const cy = (sy + ey) / 2;
    return (
      `M ${fmt(sx)} ${fmt(sy)} C ${fmt(cx)} ${fmt(sy)} ${fmt(cx)} ${fmt(sy)} ${fmt(cx)} ${fmt(cy)} ` +
      `C ${fmt(cx)} ${fmt(ey)} ${fmt(cx)} ${fmt(ey)} ${fmt(ex)} ${fmt(ey)}`
    );
  }
  // Default: curvedConnector3
  return `M ${fmt(sx)} ${fmt(sy)} C ${fmt(cx)} ${fmt(sy)} ${fmt(cx)} ${fmt(ey)} ${fmt(ex)} ${fmt(ey)}`;
}

function buildArrowPath(x: number, y: number, w: number, h: number, dir: 'right' | 'left' | 'up' | 'down', adjustValues?: Record<string, number>): string {
  const adj1 = normalizeAdjust(adjustValues?.adj1, 0.5);
  const adj2 = normalizeAdjust(adjustValues?.adj2, 0.5);
  if (dir === 'right' || dir === 'left') {
    const headLen = Math.min(w, Math.max(4, h * adj2));
    const tailHalf = (h * (1 - adj1)) / 2;
    const cy = y + h / 2;
    if (dir === 'right') {
      const neckX = x + w - headLen;
      return (
        `M ${fmt(x)} ${fmt(cy - tailHalf)} L ${fmt(neckX)} ${fmt(cy - tailHalf)} ` +
        `L ${fmt(neckX)} ${fmt(y)} L ${fmt(x + w)} ${fmt(cy)} ` +
        `L ${fmt(neckX)} ${fmt(y + h)} L ${fmt(neckX)} ${fmt(cy + tailHalf)} ` +
        `L ${fmt(x)} ${fmt(cy + tailHalf)} Z`
      );
    }
    const neckX = x + headLen;
    return (
      `M ${fmt(x + w)} ${fmt(cy - tailHalf)} L ${fmt(neckX)} ${fmt(cy - tailHalf)} ` +
      `L ${fmt(neckX)} ${fmt(y)} L ${fmt(x)} ${fmt(cy)} ` +
      `L ${fmt(neckX)} ${fmt(y + h)} L ${fmt(neckX)} ${fmt(cy + tailHalf)} ` +
      `L ${fmt(x + w)} ${fmt(cy + tailHalf)} Z`
    );
  }
  const headLen = Math.min(h, Math.max(4, w * adj2));
  const tailHalf = (w * (1 - adj1)) / 2;
  const cx = x + w / 2;
  if (dir === 'down') {
    const neckY = y + h - headLen;
    return (
      `M ${fmt(cx - tailHalf)} ${fmt(y)} L ${fmt(cx - tailHalf)} ${fmt(neckY)} ` +
      `L ${fmt(x)} ${fmt(neckY)} L ${fmt(cx)} ${fmt(y + h)} ` +
      `L ${fmt(x + w)} ${fmt(neckY)} L ${fmt(cx + tailHalf)} ${fmt(neckY)} ` +
      `L ${fmt(cx + tailHalf)} ${fmt(y)} Z`
    );
  }
  const neckY = y + headLen;
  return (
    `M ${fmt(cx - tailHalf)} ${fmt(y + h)} L ${fmt(cx - tailHalf)} ${fmt(neckY)} ` +
    `L ${fmt(x)} ${fmt(neckY)} L ${fmt(cx)} ${fmt(y)} ` +
    `L ${fmt(x + w)} ${fmt(neckY)} L ${fmt(cx + tailHalf)} ${fmt(neckY)} ` +
    `L ${fmt(cx + tailHalf)} ${fmt(y + h)} Z`
  );
}

function buildShapeTransform(
  cx: number,
  cy: number,
  rotationDeg: number | undefined,
  flipH: boolean | undefined,
  flipV: boolean | undefined,
  applyFlips: boolean,
): string | undefined {
  const parts: string[] = [];
  if (rotationDeg !== undefined && rotationDeg !== 0) {
    parts.push(`rotate(${fmt(rotationDeg)} ${fmt(cx)} ${fmt(cy)})`);
  }
  if (applyFlips && (flipH || flipV)) {
    const sx = flipH ? -1 : 1;
    const sy = flipV ? -1 : 1;
    parts.push(`translate(${fmt(cx)} ${fmt(cy)}) scale(${sx} ${sy}) translate(${fmt(-cx)} ${fmt(-cy)})`);
  }
  return parts.length > 0 ? parts.join(' ') : undefined;
}

/**
 * Computes zoom-scaled, quadrant-filtered SVG drawing shapes and marker definitions
 * for a worksheet quadrant. Returns `null` when the worksheet has no visible shapes
 * intersecting the quadrant.
 */
export function computeQuadrantDrawingLayout(
  params: ComputeQuadrantDrawingLayoutParams,
): QuadrantDrawingLayout | null {
  const rawShapes = params.worksheet.drawings;
  if (!rawShapes || rawShapes.length === 0) return null;

  const {
    rowOffsets,
    colOffsets,
    rowCount,
    colCount,
    defaultRowHeightPx,
    defaultColWidthPx,
    zoom,
    defaultStrokeColor = '#000000',
  } = params;

  const startRow = Math.max(0, Math.floor(params.startRow));
  const endRow = Math.min(rowCount - 1, Math.floor(params.endRow));
  const startCol = Math.max(0, Math.floor(params.startCol));
  const endCol = Math.min(colCount - 1, Math.floor(params.endCol));
  if (endRow < startRow || endCol < startCol) return null;

  const clipLeft = colOffsets[startCol];
  const clipTop = rowOffsets[startRow];
  const clipRight = colOffsets[Math.min(colCount, endCol + 1)];
  const clipBottom = rowOffsets[Math.min(rowCount, endRow + 1)];
  const svgBox: DrawingSvgBox = {
    top: clipTop,
    left: clipLeft,
    width: Math.max(0, clipRight - clipLeft),
    height: Math.max(0, clipBottom - clipTop),
  };
  if (svgBox.width <= 0 || svgBox.height <= 0) return null;

  const safeQuadrantId = params.quadrantId.replace(/[^a-zA-Z0-9_-]/g, '');
  const markers: DrawingMarkerDef[] = [];
  const shapes: DrawingRenderShape[] = [];

  const registerMarker = (
    end: SDrawingArrowEnd | undefined,
    color: string,
    opacity: number | undefined,
    strokeWidth: number,
    orient: 'auto-start-reverse' | 'auto',
  ): string | undefined => {
    if (!end || end.type === 'none' || color === 'none') return undefined;
    const base = Math.max(1.5, strokeWidth);
    const widthPx = Math.max(4, base * arrowSizeMultiplier(end.width));
    const lengthPx = Math.max(4, base * arrowSizeMultiplier(end.length));
    const id = `drw-m-${safeQuadrantId}-${markers.length}`;
    markers.push({
      id,
      type: end.type,
      color,
      opacity,
      widthPx,
      lengthPx,
      orient,
    });
    return id;
  };

  for (const shape of rawShapes) {
    if (shape.hidden) continue;

    let box = resolveAnchorBox(
      shape.anchor,
      rowOffsets,
      colOffsets,
      rowCount,
      colCount,
      defaultRowHeightPx,
      defaultColWidthPx,
      zoom,
    );

    if (shape.groupSubBox) {
      const gx = Math.min(box.x1, box.x2);
      const gy = Math.min(box.y1, box.y2);
      const gw = Math.abs(box.x2 - box.x1);
      const gh = Math.abs(box.y2 - box.y1);
      box = {
        x1: gx + gw * shape.groupSubBox.u0,
        y1: gy + gh * shape.groupSubBox.v0,
        x2: gx + gw * shape.groupSubBox.u1,
        y2: gy + gh * shape.groupSubBox.v1,
      };
    }

    const strokeDef = shape.stroke;
    const hasNoLine = Boolean(strokeDef?.noLine) || strokeDef?.widthEmu === 0;
    const strokeColor = hasNoLine ? 'none' : (strokeDef?.color ?? defaultStrokeColor);
    const strokeWidth = hasNoLine
      ? 0
      : Math.max(0.5, ((strokeDef?.widthEmu ?? EMU_PER_PX) / EMU_PER_PX) * zoom);
    const strokeOpacity = hasNoLine ? undefined : strokeDef?.opacity;
    const strokeDasharray = hasNoLine ? undefined : getDashArray(strokeDef?.dash, strokeWidth);
    const strokeLinecap: 'butt' | 'round' | 'square' =
      strokeDef?.cap === 'rnd' ? 'round' : strokeDef?.cap === 'sq' ? 'square' : 'butt';
    const strokeLinejoin: 'round' | 'bevel' | 'miter' =
      strokeDef?.join === 'round' ? 'round' : strokeDef?.join === 'bevel' ? 'bevel' : 'miter';

    const fillDef = shape.fill;
    const isLine = isLineOrConnectorPreset(shape.preset, shape.kind);
    let fillColor = 'none';
    let fillOpacity: number | undefined;
    if (!isLine && fillDef?.type === 'solid' && fillDef.color) {
      fillColor = fillDef.color;
      fillOpacity = fillDef.opacity;
    }

    const hasArrow =
      Boolean(strokeDef?.headEnd && strokeDef.headEnd.type !== 'none') ||
      Boolean(strokeDef?.tailEnd && strokeDef.tailEnd.type !== 'none');
    const pad = Math.max(strokeWidth, hasArrow ? 12 * zoom : 4);
    const minX = Math.min(box.x1, box.x2);
    const minY = Math.min(box.y1, box.y2);
    const maxX = Math.max(box.x1, box.x2);
    const maxY = Math.max(box.y1, box.y2);

    if (maxX + pad < clipLeft || minX - pad > clipRight || maxY + pad < clipTop || minY - pad > clipBottom) {
      continue;
    }

    const cx = (minX + maxX) / 2;
    const cy = (minY + maxY) / 2;
    const bw = maxX - minX;
    const bh = maxY - minY;
    const presetLower = shape.preset.toLowerCase();

    const markerStart =
      isLine && strokeColor !== 'none'
        ? registerMarker(strokeDef?.headEnd, strokeColor, strokeOpacity, strokeWidth, 'auto-start-reverse')
        : undefined;
    const markerEnd =
      isLine && strokeColor !== 'none'
        ? registerMarker(strokeDef?.tailEnd, strokeColor, strokeOpacity, strokeWidth, 'auto')
        : undefined;

    let renderText: DrawingRenderText | undefined;
    if (shape.text !== undefined && shape.text !== '') {
      const fontSizePx = (shape.fontSizePt ?? 11) * (4 / 3) * zoom;
      const lineHeightPx = fontSizePx * 1.2;
      const lines = shape.text.split(/\r?\n/);
      const textAlign = shape.textAlign ?? 'center';
      const verticalAlign = shape.verticalAlign ?? 'middle';
      const padX = 4 * zoom;
      const padY = 2 * zoom;
      const textAnchor: 'start' | 'middle' | 'end' =
        textAlign === 'left' ? 'start' : textAlign === 'right' ? 'end' : 'middle';
      const tx = textAlign === 'left' ? minX + padX : textAlign === 'right' ? maxX - padX : cx;
      const blockHeight = lines.length * lineHeightPx;
      const ty =
        verticalAlign === 'top'
          ? minY + padY + fontSizePx * 0.85
          : verticalAlign === 'bottom'
            ? maxY - padY - blockHeight + fontSizePx * 0.85
            : cy - blockHeight / 2 + fontSizePx * 0.85;
      const textTransform =
        shape.rotationDeg !== undefined && shape.rotationDeg !== 0
          ? `rotate(${fmt(shape.rotationDeg)} ${fmt(cx)} ${fmt(cy)})`
          : undefined;
      renderText = {
        content: shape.text,
        lines,
        x: tx,
        y: ty,
        width: bw,
        height: bh,
        color: shape.textColor ?? '#000000',
        fontSizePx,
        fontFamily: shape.fontFamily ?? 'Calibri, sans-serif',
        textAnchor,
        verticalAlign,
        lineHeightPx,
        transform: textTransform,
      };
    }

    const baseRender: Omit<DrawingRenderShape, 'element'> = {
      id: shape.id,
      name: shape.name,
      stroke: strokeColor,
      strokeWidth,
      strokeOpacity,
      strokeDasharray,
      strokeLinecap,
      strokeLinejoin,
      fill: fillColor,
      fillOpacity,
      markerStart: markerStart ? `url(#${markerStart})` : undefined,
      markerEnd: markerEnd ? `url(#${markerEnd})` : undefined,
      text: renderText,
    };

    if (isLine) {
      let sx = shape.flipH ? box.x2 : box.x1;
      let ex = shape.flipH ? box.x1 : box.x2;
      let sy = shape.flipV ? box.y2 : box.y1;
      let ey = shape.flipV ? box.y1 : box.y2;
      if (presetLower === 'lineinv') {
        const tmp = sy;
        sy = ey;
        ey = tmp;
      }
      const transform = buildShapeTransform(cx, cy, shape.rotationDeg, shape.flipH, shape.flipV, false);

      if (presetLower.startsWith('bentconnector')) {
        shapes.push({
          ...baseRender,
          element: 'path',
          d: buildBentConnectorPath(sx, sy, ex, ey, shape.preset, shape.adjustValues),
          fill: 'none',
          transform,
        });
      } else if (presetLower.startsWith('curvedconnector')) {
        shapes.push({
          ...baseRender,
          element: 'path',
          d: buildCurvedConnectorPath(sx, sy, ex, ey, shape.preset, shape.adjustValues),
          fill: 'none',
          transform,
        });
      } else {
        // Crisp pixel-snapping for axis-aligned odd-pixel strokes
        if (strokeColor !== 'none' && Math.round(strokeWidth) % 2 === 1) {
          if (Math.abs(sy - ey) < 0.01) {
            const snappedY = Math.round(sy) + 0.5;
            sy = snappedY;
            ey = snappedY;
          } else if (Math.abs(sx - ex) < 0.01) {
            const snappedX = Math.round(sx) + 0.5;
            sx = snappedX;
            ex = snappedX;
          }
        }
        shapes.push({
          ...baseRender,
          element: 'line',
          x1: sx,
          y1: sy,
          x2: ex,
          y2: ey,
          fill: 'none',
          transform,
        });
      }
      continue;
    }

    const transform = buildShapeTransform(cx, cy, shape.rotationDeg, shape.flipH, shape.flipV, true);

    if (presetLower === 'ellipse') {
      shapes.push({
        ...baseRender,
        element: 'ellipse',
        cx,
        cy,
        rx: bw / 2,
        ry: bh / 2,
        transform,
      });
    } else if (presetLower === 'roundrect') {
      const adj = normalizeAdjust(shape.adjustValues?.adj, 0.16667);
      const r = Math.min(bw, bh) * adj;
      shapes.push({
        ...baseRender,
        element: 'rect',
        x: minX,
        y: minY,
        width: bw,
        height: bh,
        rx: r,
        ry: r,
        transform,
      });
    } else if (presetLower === 'triangle') {
      const adj = normalizeAdjust(shape.adjustValues?.adj, 0.5);
      const apexX = minX + bw * adj;
      shapes.push({
        ...baseRender,
        element: 'path',
        d: `M ${fmt(apexX)} ${fmt(minY)} L ${fmt(maxX)} ${fmt(maxY)} L ${fmt(minX)} ${fmt(maxY)} Z`,
        transform,
      });
    } else if (presetLower === 'rttriangle') {
      shapes.push({
        ...baseRender,
        element: 'path',
        d: `M ${fmt(minX)} ${fmt(minY)} L ${fmt(maxX)} ${fmt(maxY)} L ${fmt(minX)} ${fmt(maxY)} Z`,
        transform,
      });
    } else if (presetLower === 'diamond') {
      shapes.push({
        ...baseRender,
        element: 'path',
        d: `M ${fmt(cx)} ${fmt(minY)} L ${fmt(maxX)} ${fmt(cy)} L ${fmt(cx)} ${fmt(maxY)} L ${fmt(minX)} ${fmt(cy)} Z`,
        transform,
      });
    } else if (presetLower === 'rightarrow') {
      shapes.push({
        ...baseRender,
        element: 'path',
        d: buildArrowPath(minX, minY, bw, bh, 'right', shape.adjustValues),
        transform,
      });
    } else if (presetLower === 'leftarrow') {
      shapes.push({
        ...baseRender,
        element: 'path',
        d: buildArrowPath(minX, minY, bw, bh, 'left', shape.adjustValues),
        transform,
      });
    } else if (presetLower === 'uparrow') {
      shapes.push({
        ...baseRender,
        element: 'path',
        d: buildArrowPath(minX, minY, bw, bh, 'up', shape.adjustValues),
        transform,
      });
    } else if (presetLower === 'downarrow') {
      shapes.push({
        ...baseRender,
        element: 'path',
        d: buildArrowPath(minX, minY, bw, bh, 'down', shape.adjustValues),
        transform,
      });
    } else {
      // 'rect' and generic shape fallback
      shapes.push({
        ...baseRender,
        element: 'rect',
        x: minX,
        y: minY,
        width: bw,
        height: bh,
        transform,
      });
    }
  }

  if (shapes.length === 0) return null;

  return {
    svgBox,
    markers,
    shapes,
    startRow,
    endRow,
    startCol,
    endCol,
  };
}

/**
 * Inverse of `resolveAxisPx`: converts a pixel coordinate (already scaled by `zoom`)
 * into a 0-based row/column index and EMU offset.
 */
export function pxToDrawingAxisPoint(
  px: number,
  offsets: Float64Array | readonly number[],
  count: number,
  defaultSizePx: number,
  zoom: number,
): { index: number; offsetEmu: number } {
  const safeZoom = Math.max(0.05, zoom);
  const clampedPx = Math.max(0, px);
  const maxOffset = count > 0 ? offsets[count] : 0;

  if (clampedPx >= maxOffset && count > 0) {
    const extraPx = clampedPx - maxOffset;
    const stepPx = Math.max(1, defaultSizePx * safeZoom);
    const extraIdx = Math.floor(extraPx / stepPx);
    const remPx = extraPx - extraIdx * stepPx;
    return {
      index: count + extraIdx,
      offsetEmu: Math.max(0, Math.round((remPx / safeZoom) * EMU_PER_PX)),
    };
  }

  let lo = 0;
  let hi = Math.max(0, count - 1);
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (offsets[mid] <= clampedPx) {
      lo = mid;
    } else {
      hi = mid - 1;
    }
  }

  const startPx = offsets[lo] ?? 0;
  const remPx = Math.max(0, clampedPx - startPx);
  return {
    index: lo,
    offsetEmu: Math.max(0, Math.round((remPx / safeZoom) * EMU_PER_PX)),
  };
}

/**
 * Converts a page-space pixel point `(xPx, yPx)` into an `SDrawingCellPoint`.
 */
export function pxToDrawingCellPoint(
  xPx: number,
  yPx: number,
  rowOffsets: Float64Array | readonly number[],
  colOffsets: Float64Array | readonly number[],
  rowCount: number,
  colCount: number,
  defaultRowHeightPx: number,
  defaultColWidthPx: number,
  zoom: number,
): { col: number; colOffEmu: number; row: number; rowOffEmu: number } {
  const colPt = pxToDrawingAxisPoint(xPx, colOffsets, colCount, defaultColWidthPx, zoom);
  const rowPt = pxToDrawingAxisPoint(yPx, rowOffsets, rowCount, defaultRowHeightPx, zoom);
  return {
    col: colPt.index,
    colOffEmu: colPt.offsetEmu,
    row: rowPt.index,
    rowOffEmu: rowPt.offsetEmu,
  };
}

/**
 * Resolves a drawing shape's page-space bounding box and (for lines/connectors)
 * its actual start/end coordinates accounting for `flipH`/`flipV`.
 */
export function resolveDrawingShapeCoords(
  shape: SDrawingShape,
  rowOffsets: Float64Array | readonly number[],
  colOffsets: Float64Array | readonly number[],
  rowCount: number,
  colCount: number,
  defaultRowHeightPx: number,
  defaultColWidthPx: number,
  zoom: number,
): {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  sx: number;
  sy: number;
  ex: number;
  ey: number;
  isLine: boolean;
} {
  const box = resolveAnchorBox(
    shape.anchor,
    rowOffsets,
    colOffsets,
    rowCount,
    colCount,
    defaultRowHeightPx,
    defaultColWidthPx,
    zoom,
  );
  let x1 = box.x1;
  let y1 = box.y1;
  let x2 = box.x2;
  let y2 = box.y2;
  if (shape.groupSubBox) {
    const gw = box.x2 - box.x1;
    const gh = box.y2 - box.y1;
    x1 = box.x1 + gw * shape.groupSubBox.u0;
    y1 = box.y1 + gh * shape.groupSubBox.v0;
    x2 = box.x1 + gw * shape.groupSubBox.u1;
    y2 = box.y1 + gh * shape.groupSubBox.v1;
  }
  const minX = Math.min(x1, x2);
  const maxX = Math.max(x1, x2);
  const minY = Math.min(y1, y2);
  const maxY = Math.max(y1, y2);
  const sx = shape.flipH ? maxX : minX;
  const ex = shape.flipH ? minX : maxX;
  const sy = shape.flipV ? maxY : minY;
  const ey = shape.flipV ? minY : maxY;
  const isLine = isLineOrConnectorPreset(shape.preset, shape.kind);
  return { x1: minX, y1: minY, x2: maxX, y2: maxY, sx, sy, ex, ey, isLine };
}

/**
 * Builds a two-cell anchored `SDrawingShape` for a straight line/arrow between two page-space points.
 */
export function buildLineDrawingShapeFromPoints(params: {
  id: string;
  name?: string;
  sxPx: number;
  syPx: number;
  exPx: number;
  eyPx: number;
  rowOffsets: Float64Array | readonly number[];
  colOffsets: Float64Array | readonly number[];
  rowCount: number;
  colCount: number;
  defaultRowHeightPx: number;
  defaultColWidthPx: number;
  zoom: number;
  color?: string;
  widthPt?: number;
  dash?: SDrawingDashStyle;
  headEnd?: SDrawingArrowEnd;
  tailEnd?: SDrawingArrowEnd;
}): SDrawingShape {
  const minX = Math.min(params.sxPx, params.exPx);
  const maxX = Math.max(params.sxPx, params.exPx);
  const minY = Math.min(params.syPx, params.eyPx);
  const maxY = Math.max(params.syPx, params.eyPx);

  const from = pxToDrawingCellPoint(
    minX,
    minY,
    params.rowOffsets,
    params.colOffsets,
    params.rowCount,
    params.colCount,
    params.defaultRowHeightPx,
    params.defaultColWidthPx,
    params.zoom,
  );
  const to = pxToDrawingCellPoint(
    maxX,
    maxY,
    params.rowOffsets,
    params.colOffsets,
    params.rowCount,
    params.colCount,
    params.defaultRowHeightPx,
    params.defaultColWidthPx,
    params.zoom,
  );

  return {
    id: params.id,
    name: params.name ?? 'Straight Line',
    kind: 'connector',
    preset: 'line',
    anchor: {
      type: 'twoCell',
      editAs: 'twoCell',
      from,
      to,
    },
    flipH: params.exPx < params.sxPx,
    flipV: params.eyPx < params.syPx,
    stroke: {
      color: params.color ?? '#201F1E',
      widthEmu: Math.round((params.widthPt ?? 1.5) * 12700),
      dash: params.dash ?? 'solid',
      cap: 'rnd',
      headEnd: params.headEnd,
      tailEnd: params.tailEnd,
    },
    fill: { type: 'none' },
  };
}
