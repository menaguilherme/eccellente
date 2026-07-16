import { describe, expect, it } from 'vitest';
import { dateToSerial, serialToDate } from '../src/index.js';

describe('Excel date serials (1900 system)', () => {
  it('maps known anchor dates', () => {
    // Reference values verified against Excel.
    expect(dateToSerial(new Date(1900, 0, 1))).toBe(1);
    expect(dateToSerial(new Date(1900, 1, 28))).toBe(59);
    expect(dateToSerial(new Date(1900, 2, 1))).toBe(61); // after the phantom leap day
    expect(dateToSerial(new Date(2026, 6, 15))).toBe(46218);
  });

  it('encodes time of day as the fraction', () => {
    expect(dateToSerial(new Date(2026, 6, 15, 12, 0, 0))).toBe(46218.5);
    expect(dateToSerial(new Date(2026, 6, 15, 6, 0, 0))).toBe(46218.25);
  });

  it('round-trips dates and times', () => {
    const dates = [
      new Date(1900, 2, 1),
      new Date(1999, 11, 31, 23, 59, 59),
      new Date(2026, 6, 15, 10, 30, 15),
      new Date(2100, 0, 1),
    ];
    for (const d of dates) {
      expect(serialToDate(dateToSerial(d))).toEqual(d);
    }
  });

  it('maps the phantom 1900-02-29 (serial 60) to Feb 28', () => {
    expect(serialToDate(60)).toEqual(new Date(1900, 1, 28));
  });

  it('supports the 1904 epoch', () => {
    expect(dateToSerial(new Date(1904, 0, 1), true)).toBe(0);
    const d = new Date(2026, 6, 15, 12, 0, 0);
    expect(serialToDate(dateToSerial(d, true), true)).toEqual(d);
    // The same wall-clock date differs by 1462 days between the two systems.
    expect(dateToSerial(d) - dateToSerial(d, true)).toBe(1462);
  });
});
