import type { ReactElement } from 'react';
import type { SBorderLineStyle, SBorderWeight } from '@/types/sheets';
import type { BorderPreset } from '@/core/sheets/styleUtils';

export const BORDER_COLOR_SWATCHES: readonly string[] = [
  '#000000',
  '#323130',
  '#605E5C',
  '#8A8886',
  '#C8C6C4',
  '#FFFFFF',
  '#C00000',
  '#FF0000',
  '#ED7D31',
  '#FFC000',
  '#217346',
  '#00B050',
  '#0070C0',
  '#2B579A',
  '#1F4E79',
  '#7030A0',
  '#9C0006',
  '#9C5700',
];

const PRESET_ITEMS: Array<{ preset: BorderPreset; label: string }> = [
  { preset: 'all', label: 'All Borders' },
  { preset: 'outside', label: 'Outside' },
  { preset: 'thickOutside', label: 'Thick Box' },
  { preset: 'inside', label: 'Inside' },
  { preset: 'bottom', label: 'Bottom' },
  { preset: 'top', label: 'Top' },
  { preset: 'left', label: 'Left' },
  { preset: 'right', label: 'Right' },
  { preset: 'topAndBottom', label: 'Top & Bottom' },
  { preset: 'none', label: 'No Border' },
];

const LINE_STYLE_ITEMS: Array<{ style: SBorderLineStyle; label: string }> = [
  { style: 'solid', label: 'Solid' },
  { style: 'dashed', label: 'Dashed' },
  { style: 'dotted', label: 'Dotted' },
  { style: 'double', label: 'Double' },
];

const WEIGHT_ITEMS: Array<{ weight: SBorderWeight; label: string; px: number }> = [
  { weight: 'thin', label: 'Thin 1px', px: 1 },
  { weight: 'medium', label: 'Med 2px', px: 2 },
  { weight: 'thick', label: 'Thick 3px', px: 3 },
];

function getStrokeWidth(weight: SBorderWeight): number {
  if (weight === 'thick') return 2.4;
  if (weight === 'medium') return 1.8;
  return 1.2;
}

function getDashArray(lineStyle: SBorderLineStyle): string | undefined {
  if (lineStyle === 'dashed') return '3 2';
  if (lineStyle === 'dotted') return '1 1.6';
  return undefined;
}

function renderEdge(
  key: string,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  color: string,
  lineStyle: SBorderLineStyle,
  weight: SBorderWeight,
) {
  const displayColor = color.toLowerCase() === '#ffffff' ? '#8A8886' : color;
  if (lineStyle === 'double') {
    const isHorizontal = y1 === y2;
    const offset = weight === 'thick' ? 1.4 : weight === 'medium' ? 1.15 : 0.9;
    return (
      <g key={key} stroke={displayColor} strokeWidth={0.8} strokeLinecap="square">
        <line
          x1={isHorizontal ? x1 : x1 - offset}
          y1={isHorizontal ? y1 - offset : y1}
          x2={isHorizontal ? x2 : x2 - offset}
          y2={isHorizontal ? y2 - offset : y2}
        />
        <line
          x1={isHorizontal ? x1 : x1 + offset}
          y1={isHorizontal ? y1 + offset : y1}
          x2={isHorizontal ? x2 : x2 + offset}
          y2={isHorizontal ? y2 + offset : y2}
        />
      </g>
    );
  }
  return (
    <line
      key={key}
      x1={x1}
      y1={y1}
      x2={x2}
      y2={y2}
      stroke={displayColor}
      strokeWidth={getStrokeWidth(weight)}
      strokeDasharray={getDashArray(lineStyle)}
      strokeLinecap="square"
    />
  );
}

export function BorderPresetIcon({
  preset,
  color = '#000000',
  lineStyle = 'solid',
  weight = 'thin',
}: {
  preset: BorderPreset;
  color?: string;
  lineStyle?: SBorderLineStyle;
  weight?: SBorderWeight;
}) {
  const effectiveWeight: SBorderWeight =
    preset === 'thickOutside' ? (weight === 'thick' ? 'thick' : 'medium') : weight;
  const edges: ReactElement[] = [];
  // Box spans (3,3) to (17,17) with center guides at x=10, y=10
  if (preset === 'all' || preset === 'outside' || preset === 'thickOutside' || preset === 'top' || preset === 'topAndBottom') {
    edges.push(renderEdge('top', 3, 3, 17, 3, color, lineStyle, effectiveWeight));
  }
  if (preset === 'all' || preset === 'outside' || preset === 'thickOutside' || preset === 'bottom' || preset === 'topAndBottom') {
    edges.push(renderEdge('bottom', 3, 17, 17, 17, color, lineStyle, effectiveWeight));
  }
  if (preset === 'all' || preset === 'outside' || preset === 'thickOutside' || preset === 'left') {
    edges.push(renderEdge('left', 3, 3, 3, 17, color, lineStyle, effectiveWeight));
  }
  if (preset === 'all' || preset === 'outside' || preset === 'thickOutside' || preset === 'right') {
    edges.push(renderEdge('right', 17, 3, 17, 17, color, lineStyle, effectiveWeight));
  }
  if (preset === 'all' || preset === 'inside') {
    edges.push(renderEdge('hmid', 3, 10, 17, 10, color, lineStyle, effectiveWeight));
    edges.push(renderEdge('vmid', 10, 3, 10, 17, color, lineStyle, effectiveWeight));
  }

  return (
    <svg width="20" height="20" viewBox="0 0 20 20" className="shrink-0" aria-hidden="true">
      {/* Subtle dotted 2x2 cell frame */}
      <rect
        x="3"
        y="3"
        width="14"
        height="14"
        fill="#FFFFFF"
        stroke="#D2D0CE"
        strokeWidth="0.9"
        strokeDasharray="1.5 1.5"
      />
      <line x1="10" y1="3" x2="10" y2="17" stroke="#D2D0CE" strokeWidth="0.8" strokeDasharray="1.5 1.5" />
      <line x1="3" y1="10" x2="17" y2="10" stroke="#D2D0CE" strokeWidth="0.8" strokeDasharray="1.5 1.5" />
      {edges}
    </svg>
  );
}

function LineStylePreview({
  style,
  color,
}: {
  style: SBorderLineStyle;
  color: string;
}) {
  const displayColor = color.toLowerCase() === '#ffffff' ? '#8A8886' : color;
  return (
    <svg width="36" height="10" viewBox="0 0 36 10" aria-hidden="true">
      {style === 'double' ? (
        <>
          <line x1="1" y1="3" x2="35" y2="3" stroke={displayColor} strokeWidth="1.1" />
          <line x1="1" y1="7" x2="35" y2="7" stroke={displayColor} strokeWidth="1.1" />
        </>
      ) : (
        <line
          x1="1"
          y1="5"
          x2="35"
          y2="5"
          stroke={displayColor}
          strokeWidth={style === 'dotted' ? 2 : 1.6}
          strokeDasharray={style === 'dashed' ? '5 3' : style === 'dotted' ? '1.5 2.5' : undefined}
          strokeLinecap={style === 'dotted' ? 'round' : 'butt'}
        />
      )}
    </svg>
  );
}

export interface BorderPickerPanelProps {
  color: string;
  lineStyle: SBorderLineStyle;
  weight: SBorderWeight;
  onChangeColor: (color: string) => void;
  onChangeLineStyle: (style: SBorderLineStyle) => void;
  onChangeWeight: (weight: SBorderWeight) => void;
  onApplyPreset: (preset: BorderPreset) => void;
  compact?: boolean;
}

export function BorderPickerPanel({
  color,
  lineStyle,
  weight,
  onChangeColor,
  onChangeLineStyle,
  onChangeWeight,
  onApplyPreset,
  compact = false,
}: BorderPickerPanelProps) {
  const displayColor = color.toLowerCase() === '#ffffff' ? '#8A8886' : color;
  const padX = compact ? 'px-0' : 'px-2';

  return (
    <div className={`space-y-2 text-[10.5px] text-[#323130] ${padX}`}>
      {/* 1. Presets */}
      <div>
        <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
          Presets
        </div>
        <div className="grid grid-cols-2 gap-1">
          {PRESET_ITEMS.map((item) => (
            <button
              key={item.preset}
              type="button"
              onClick={() => onApplyPreset(item.preset)}
              className="flex items-center gap-1.5 rounded border border-[#E1DFDD] bg-white px-1.5 py-1 text-left transition-colors hover:border-[#217346]/60 hover:bg-[#E7F2EB]"
            >
              <BorderPresetIcon
                preset={item.preset}
                color={color}
                lineStyle={lineStyle}
                weight={weight}
              />
              <span className="truncate leading-tight">{item.label}</span>
            </button>
          ))}
        </div>
      </div>

      {/* 2. Line Style */}
      <div className="border-t border-[#EDEBE9] pt-1.5">
        <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
          Line Style
        </div>
        <div className="grid grid-cols-4 gap-1">
          {LINE_STYLE_ITEMS.map((item) => {
            const active = lineStyle === item.style;
            return (
              <button
                key={item.style}
                type="button"
                title={item.label}
                onClick={() => onChangeLineStyle(item.style)}
                className={`flex flex-col items-center gap-0.5 rounded border px-1 py-1 text-[9.5px] transition-colors ${
                  active
                    ? 'border-[#217346] bg-[#D6EBDD] font-semibold text-[#185A36]'
                    : 'border-[#C8C6C4] bg-white hover:bg-[#E7F2EB]'
                }`}
              >
                <LineStylePreview style={item.style} color={color} />
                <span>{item.label}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* 3. Line Weight */}
      <div className="border-t border-[#EDEBE9] pt-1.5">
        <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
          Weight
        </div>
        <div className="grid grid-cols-3 gap-1">
          {WEIGHT_ITEMS.map((item) => {
            const active = weight === item.weight;
            return (
              <button
                key={item.weight}
                type="button"
                onClick={() => onChangeWeight(item.weight)}
                className={`flex flex-col items-center gap-1 rounded border px-1 py-1 text-[9.5px] transition-colors ${
                  active
                    ? 'border-[#217346] bg-[#D6EBDD] font-semibold text-[#185A36]'
                    : 'border-[#C8C6C4] bg-white hover:bg-[#E7F2EB]'
                }`}
              >
                <svg width="36" height="8" viewBox="0 0 36 8" aria-hidden="true">
                  <line
                    x1="1"
                    y1="4"
                    x2="35"
                    y2="4"
                    stroke={displayColor}
                    strokeWidth={item.px}
                  />
                </svg>
                <span>{item.label}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* 4. Border Color */}
      <div className="border-t border-[#EDEBE9] pt-1.5">
        <div className="mb-1 flex items-center justify-between">
          <span className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
            Color
          </span>
          <label className="flex cursor-pointer items-center gap-1 text-[10px] text-[#605E5C]">
            <input
              type="color"
              value={color}
              onChange={(e) => onChangeColor(e.target.value.toUpperCase())}
              title="Custom border color"
              className="h-4 w-5 cursor-pointer rounded border border-[#C8C6C4] bg-white p-0"
            />
            <span className="font-mono text-[9.5px]">{color.toUpperCase()}</span>
          </label>
        </div>
        <div className="grid grid-cols-9 gap-1">
          {BORDER_COLOR_SWATCHES.map((hex) => {
            const active = color.toUpperCase() === hex.toUpperCase();
            return (
              <button
                key={hex}
                type="button"
                title={hex}
                onClick={() => onChangeColor(hex)}
                className={`h-4 w-full rounded-[2px] border transition-transform hover:scale-110 ${
                  active
                    ? 'border-[#217346] ring-2 ring-[#217346] ring-offset-1'
                    : 'border-[#C8C6C4]'
                }`}
                style={{ backgroundColor: hex }}
              />
            );
          })}
        </div>
      </div>
    </div>
  );
}
