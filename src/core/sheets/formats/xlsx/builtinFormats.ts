/**
 * ECMA-376 built-in Excel number formats, indexed color palette,
 * default Office theme colors, and ARGB/tint color conversion utilities.
 * Zero React / DOM dependencies.
 */

export const BUILTIN_NUM_FMTS: Readonly<Record<number, string>> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);("$"#,##0)',
  6: '"$"#,##0_);[Red]("$"#,##0)',
  7: '"$"#,##0.00_);("$"#,##0.00)',
  8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

/** Standard 64-entry BIFF8 / OOXML indexed color palette (`#RRGGBB`). */
export const INDEXED_COLORS: readonly string[] = [
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
  '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
  '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
  '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
  '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
  '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
];

/** Default Office theme color slots (indices 0–11 match OOXML theme indexing). */
export const DEFAULT_THEME_COLORS: readonly string[] = [
  '#FFFFFF', // 0: lt1
  '#000000', // 1: dk1
  '#E7E6E6', // 2: lt2
  '#44546A', // 3: dk2
  '#4472C4', // 4: accent1
  '#ED7D31', // 5: accent2
  '#A5A5A5', // 6: accent3
  '#FFC000', // 7: accent4
  '#5B9BD5', // 8: accent5
  '#70AD47', // 9: accent6
  '#0563C1', // 10: hlink
  '#954F72', // 11: folHlink
];

/** Normalizes an OOXML ARGB (`FF112233`) or RGB (`112233`) hex string to `#RRGGBB`. */
export function normalizeArgbToHex(raw: string | null | undefined): string | undefined {
  if (!raw) return undefined;
  const clean = raw.trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{8}$/.test(clean)) {
    return `#${clean.slice(2)}`;
  }
  if (/^[0-9A-F]{6}$/.test(clean)) {
    return `#${clean}`;
  }
  if (/^[0-9A-F]{3}$/.test(clean)) {
    return `#${clean[0]}${clean[0]}${clean[1]}${clean[1]}${clean[2]}${clean[2]}`;
  }
  return undefined;
}

/** Converts `#RRGGBB` to OOXML `FFRRGGBB` ARGB format. */
export function hexToArgb(hex: string | undefined): string | undefined {
  const norm = normalizeArgbToHex(hex);
  if (!norm) return undefined;
  return `FF${norm.slice(1)}`;
}

/** Applies an OOXML tint factor (`-1..1`) to an `#RRGGBB` color string. */
export function applyColorTint(hex: string, tint: number): string {
  const norm = normalizeArgbToHex(hex);
  if (!norm || !Number.isFinite(tint) || tint === 0) {
    return norm ?? hex;
  }
  const r = parseInt(norm.slice(1, 3), 16);
  const g = parseInt(norm.slice(3, 5), 16);
  const b = parseInt(norm.slice(5, 7), 16);

  const clampByte = (v: number): number => Math.max(0, Math.min(255, Math.round(v)));
  const apply = (c: number): number =>
    tint < 0 ? clampByte(c * (1 + tint)) : clampByte(c + (255 - c) * tint);

  const toHex = (v: number): string => v.toString(16).padStart(2, '0').toUpperCase();
  return `#${toHex(apply(r))}${toHex(apply(g))}${toHex(apply(b))}`;
}

export function getBuiltinNumFmt(numFmtId: number): string | undefined {
  return BUILTIN_NUM_FMTS[numFmtId];
}
