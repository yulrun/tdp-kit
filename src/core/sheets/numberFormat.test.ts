import { describe, expect, it } from 'vitest';
import type { SCell, SCellStyle } from '../../types/sheets';
import {
  dateToSerial,
  isDateNumFmt,
  parseDateString,
  parseTimeString,
  serialToDateParts,
  timeToSerial,
} from './dateSerial';
import { formatCellValueWithStyle, formatExcelNumber } from './numberFormat';
import { formatCellDisplayValue } from './workbookFactory';

describe('dateSerial', () => {
  it('implements the Excel 1900 date system including the 1900-02-29 leap-year bug', () => {
    expect(dateToSerial(1900, 1, 1)).toBe(1);
    expect(dateToSerial(1900, 2, 28)).toBe(59);
    expect(dateToSerial(1900, 3, 1)).toBe(61);

    const feb28 = serialToDateParts(59);
    expect([feb28.year, feb28.month, feb28.day]).toEqual([1900, 2, 28]);

    const feb29 = serialToDateParts(60);
    expect([feb29.year, feb29.month, feb29.day]).toEqual([1900, 2, 29]);

    const mar1 = serialToDateParts(61);
    expect([mar1.year, mar1.month, mar1.day]).toEqual([1900, 3, 1]);

    const modern = dateToSerial(2024, 3, 15);
    const parts = serialToDateParts(modern);
    expect([parts.year, parts.month, parts.day]).toEqual([2024, 3, 15]);
  });

  it('supports the Mac 1904 date system', () => {
    expect(dateToSerial(1904, 1, 1, true)).toBe(0);
    const d1904 = dateToSerial(2024, 3, 15, true);
    const d1900 = dateToSerial(2024, 3, 15, false);
    expect(d1900 - d1904).toBe(1462);

    const parts = serialToDateParts(d1904, true);
    expect([parts.year, parts.month, parts.day]).toEqual([2024, 3, 15]);
  });

  it('converts and parses time and date strings in UTC', () => {
    expect(timeToSerial(12, 0, 0)).toBeCloseTo(0.5, 10);
    expect(timeToSerial(6, 30, 0)).toBeCloseTo(0.2708333333, 8);
    expect(parseTimeString('2:30 PM')).toBeCloseTo((14.5) / 24, 10);
    expect(parseTimeString('09:15:30')).toBeCloseTo((9 * 3600 + 15 * 60 + 30) / 86400, 10);
    expect(parseDateString('2024-07-04')).toBe(dateToSerial(2024, 7, 4));
    expect(parseDateString('07/04/2024')).toBe(dateToSerial(2024, 7, 4));
    expect(parseDateString('15-Mar-2024')).toBe(dateToSerial(2024, 3, 15));
  });

  it('detects date/time number formats accurately', () => {
    expect(isDateNumFmt('yyyy-mm-dd')).toBe(true);
    expect(isDateNumFmt('h:mm AM/PM')).toBe(true);
    expect(isDateNumFmt('[h]:mm:ss')).toBe(true);
    expect(isDateNumFmt('"date" #,##0.00')).toBe(false);
    expect(isDateNumFmt('General')).toBe(false);
    expect(isDateNumFmt('$#,##0.00')).toBe(false);
  });
});

describe('formatExcelNumber', () => {
  it('formats General numbers, float noise, negative zero, and scientific thresholds', () => {
    expect(formatExcelNumber(0.1 + 0.2, 'number', 'General').text).toBe('0.3');
    expect(formatExcelNumber(-0, 'number', 'General').text).toBe('0');
    expect(formatExcelNumber(42, 'number').text).toBe('42');
    expect(formatExcelNumber(12345.67, 'number', 'General').text).toBe('12345.67');
    expect(formatExcelNumber(1e12, 'number', 'General').text).toMatch(/E\+\d+/);
    expect(formatExcelNumber(1e-10, 'number', 'General').text).toMatch(/E-\d+/);
  });

  it('handles booleans, errors, empty, and text pass-through', () => {
    expect(formatExcelNumber(true, 'boolean', 'General').text).toBe('TRUE');
    expect(formatExcelNumber(false, 'boolean', 'General').text).toBe('FALSE');
    expect(formatExcelNumber('#DIV/0!', 'error', 'General').text).toBe('#DIV/0!');
    expect(formatExcelNumber(null, 'empty', 'General').text).toBe('');
    expect(formatExcelNumber('hello', 'string', '@').text).toBe('hello');
  });

  it('formats thousands commas, decimals, and trailing-comma scaling', () => {
    expect(formatExcelNumber(1234567.891, 'number', '#,##0.00').text).toBe('1,234,567.89');
    expect(formatExcelNumber(7, 'number', '0000').text).toBe('0007');
    expect(formatExcelNumber(1234000, 'number', '#,##0,"K"').text).toBe('1,234K');
    expect(formatExcelNumber(2500000, 'number', '#,##0.0,,"M"').text).toBe('2.5M');
    expect(formatExcelNumber(-42.5, 'number', '#,##0.00').text).toBe('-42.50');
  });

  it('formats percentages, scientific notation, and fractions', () => {
    expect(formatExcelNumber(0.256, 'number', '0.0%').text).toBe('25.6%');
    expect(formatExcelNumber(0.5, 'number', '0%').text).toBe('50%');
    expect(formatExcelNumber(1234.5, 'number', '0.00E+00').text).toBe('1.23E+03');
    expect(formatExcelNumber(0.0045, 'number', '0.0E+00').text).toBe('4.5E-03');
    expect(formatExcelNumber(1.5, 'number', '# ?/?').text).toContain('1');
    expect(formatExcelNumber(1.5, 'number', '# ?/?').text).toContain('1/2');
    expect(formatExcelNumber(0.75, 'number', '# ??/??').text).toContain('3/4');
  });

  it('formats currency, currency locale brackets, named colors, and 4-section patterns', () => {
    expect(formatExcelNumber(1250.5, 'number', '$#,##0.00').text).toBe('$1,250.50');
    expect(formatExcelNumber(99.9, 'number', '[$€-407]#,##0.00').text).toBe('€99.90');

    const fourSection = '$#,##0.00;[Red]($#,##0.00);"-";[Blue]"TXT:" @';
    const pos = formatExcelNumber(10, 'number', fourSection);
    expect(pos.text).toBe('$10.00');
    expect(pos.color).toBeUndefined();

    const neg = formatExcelNumber(-10, 'number', fourSection);
    expect(neg.text).toBe('($10.00)');
    expect(neg.color).toBe('#C00000');

    const zero = formatExcelNumber(0, 'number', fourSection);
    expect(zero.text).toBe('-');

    const txt = formatExcelNumber('abc', 'string', fourSection);
    expect(txt.text).toBe('TXT: abc');
    expect(txt.color).toBe('#0078D4');
  });

  it('applies conditional section selectors', () => {
    const condFmt = '[Green][>=100]#,##0" High";[Red][<0](#,##0);#,##0';
    const high = formatExcelNumber(250, 'number', condFmt);
    expect(high.text).toBe('250 High');
    expect(high.color).toBe('#107C10');

    const low = formatExcelNumber(-50, 'number', condFmt);
    expect(low.text).toBe('(50)');
    expect(low.color).toBe('#C00000');

    const mid = formatExcelNumber(42, 'number', condFmt);
    expect(mid.text).toBe('42');
    expect(mid.color).toBeUndefined();
  });

  it('formats dates, times, m/mm disambiguation, elapsed durations, and negative serials', () => {
    const serial = dateToSerial(2024, 3, 5) + (timeToSerial(14, 7, 9) ?? 0);
    expect(formatExcelNumber(serial, 'number', 'yyyy-mm-dd').text).toBe('2024-03-05');
    expect(formatExcelNumber(serial, 'number', 'mmm d, yyyy').text).toBe('Mar 5, 2024');
    expect(formatExcelNumber(serial, 'number', 'h:mm:ss AM/PM').text).toBe('2:07:09 PM');
    expect(formatExcelNumber(serial, 'number', 'yyyy-mm-dd hh:mm').text).toBe('2024-03-05 14:07');

    // Elapsed durations
    const elapsed = 1.5 + 15 / 1440; // 36h 15m
    expect(formatExcelNumber(elapsed, 'number', '[h]:mm').text).toBe('36:15');
    expect(formatExcelNumber(1 / 24 + 5 / 1440, 'number', '[m]:ss').text).toBe('65:00');
    expect(formatExcelNumber(90 / 86400, 'number', '[s]').text).toBe('90');

    // Negative date serial renders ###
    expect(formatExcelNumber(-5, 'number', 'yyyy-mm-dd').text).toBe('###');
  });

  it('integrates with formatCellValueWithStyle and formatCellDisplayValue', () => {
    const styles: Record<string, SCellStyle> = {
      s1: { id: 's1', numFmt: '$#,##0.00;[Red]($#,##0.00)' },
      sDate: { id: 'sDate', numFmt: 'yyyy-mm-dd' },
    };
    const negCell: SCell = { value: -123.45, type: 'number', styleId: 's1' };
    const formatted = formatCellValueWithStyle(negCell, styles);
    expect(formatted.text).toBe('($123.45)');
    expect(formatted.color).toBe('#C00000');
    expect(formatCellDisplayValue(negCell, styles.s1)).toBe('($123.45)');

    const dateCell: SCell = { value: dateToSerial(1904, 1, 1, true), type: 'number', styleId: 'sDate' };
    expect(formatCellValueWithStyle(dateCell, styles, { date1904: true }).text).toBe('1904-01-01');
    expect(formatCellDisplayValue(dateCell, styles.sDate, { date1904: true })).toBe('1904-01-01');
    const date2024: SCell = { value: dateToSerial(2024, 1, 1, true), type: 'number', styleId: 'sDate' };
    expect(formatCellValueWithStyle(date2024, styles, { date1904: true }).text).toBe('2024-01-01');
  });
});
