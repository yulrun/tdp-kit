import type { MouseEvent } from 'react';
import { SHAPE_STYLE_PRESETS } from '@/core/document/factory';

export const MAIN_COLOR_PALETTE: readonly string[] = [
  '#FFFFFF', '#F3F2F1', '#D9D9D9', '#8A8886', '#323130', '#000000',
  '#FFC7CE', '#F8CBAD', '#FFEB9C', '#C6EFCE', '#BDD7EE', '#D9E1F2',
  '#FF0000', '#ED7D31', '#FFC000', '#217346', '#2B579A', '#7030A0',
  '#9C0006', '#C55A11', '#9C5700', '#006100', '#1F4E79', '#4A1D70',
];

export const IMPORTANT_OUTLINE_COLORS: ReadonlyArray<{ label: string; hex: string }> =
  SHAPE_STYLE_PRESETS.map((preset) => ({
    label: preset.label,
    hex: preset.line,
  }));

export interface ColorPalettePickerProps {
  activeHex?: string;
  customValue?: string;
  accentColor?: string;
  showCustomColor?: boolean;
  onSelect: (hex: string) => void;
  onCustomColorChange?: (hex: string) => void;
  onSwatchMouseDown?: (e: MouseEvent<HTMLButtonElement>) => void;
}

/**
 * Shared colour dropdown body used by both Visio and Sheets ribbons.
 * Layout:
 * 1. Important Colours (the 7 Shape Style outline colours: Default, Installing, etc.)
 * 2. Main Colour Selection (Sheets 6x4 palette)
 * 3. Custom Color picker row
 */
export function ColorPalettePicker({
  activeHex = '',
  customValue,
  accentColor = '#2B579A',
  showCustomColor = true,
  onSelect,
  onCustomColorChange,
  onSwatchMouseDown,
}: ColorPalettePickerProps) {
  const normalizedActive = activeHex.toUpperCase();
  const resolvedCustom =
    customValue && /^#[0-9A-F]{6}$/i.test(customValue)
      ? customValue.toUpperCase()
      : normalizedActive && /^#[0-9A-F]{6}$/i.test(normalizedActive)
        ? normalizedActive
        : '#000000';

  const handleCustom = onCustomColorChange ?? onSelect;

  return (
    <div className="space-y-2">
      <div>
        <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
          Important Colours
        </div>
        <div className="grid grid-cols-7 gap-1">
          {IMPORTANT_OUTLINE_COLORS.map((item) => {
            const selected = normalizedActive === item.hex.toUpperCase();
            return (
              <button
                key={`imp-${item.label}`}
                type="button"
                title={`${item.label} (${item.hex})`}
                aria-label={`${item.label} (${item.hex})`}
                onMouseDown={onSwatchMouseDown}
                onClick={() => onSelect(item.hex)}
                className={`h-5 w-full rounded-[2px] border transition-transform hover:scale-110 ${
                  selected ? 'ring-2 ring-offset-1' : 'border-[#C8C6C4]'
                }`}
                style={{
                  backgroundColor: item.hex,
                  ...(selected ? { outlineColor: accentColor, borderColor: accentColor } : {}),
                }}
              />
            );
          })}
        </div>
      </div>

      <div className="border-t border-[#EDEBE9] pt-1.5">
        <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
          Colours
        </div>
        <div className="grid grid-cols-6 gap-1">
          {MAIN_COLOR_PALETTE.map((hex) => {
            const selected = normalizedActive === hex.toUpperCase();
            return (
              <button
                key={`main-${hex}`}
                type="button"
                title={hex}
                aria-label={hex}
                onMouseDown={onSwatchMouseDown}
                onClick={() => onSelect(hex)}
                className={`h-5 w-full rounded-[2px] border transition-transform hover:scale-110 ${
                  selected ? 'ring-2 ring-offset-1' : 'border-[#C8C6C4]'
                }`}
                style={{
                  backgroundColor: hex,
                  ...(selected ? { outlineColor: accentColor, borderColor: accentColor } : {}),
                }}
              />
            );
          })}
        </div>
      </div>

      {showCustomColor && (
        <label className="flex cursor-pointer items-center justify-between gap-2 rounded border border-[#D2D0CE] bg-[#FAF9F8] px-2 py-1 text-[10px] text-[#323130] hover:bg-[#EDEBE9]">
          <span>Custom Color</span>
          <span className="flex items-center gap-1.5">
            <span className="font-mono text-[10px] text-[#605E5C]">{resolvedCustom}</span>
            <input
              type="color"
              value={resolvedCustom}
              onChange={(e) => handleCustom(e.target.value.toUpperCase())}
              className="h-4 w-5 cursor-pointer border-0 bg-transparent p-0"
            />
          </span>
        </label>
      )}
    </div>
  );
}
