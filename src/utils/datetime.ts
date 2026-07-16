/**
 * Excel stores dates/times as serial numbers: days since an epoch, with the
 * time of day as the fractional part. Serials are wall-clock values with no
 * timezone; we map them to/from the *local* components of a JS Date, like
 * openpyxl does with naive datetimes.
 *
 * The 1900 date system pretends 1900-02-29 existed (Lotus 1-2-3 bug that
 * Excel preserves forever): serial 60 is that phantom day, so serials ≥ 61
 * are offset by one relative to a naive day count from 1900-01-01.
 */
const MS_PER_DAY = 86_400_000;

const EPOCH_1900_BUGGED = Date.UTC(1899, 11, 30); // base for serials >= 61
const EPOCH_1900_EARLY = Date.UTC(1899, 11, 31); // base for serials 1..59
const EPOCH_1904 = Date.UTC(1904, 0, 1);
const MARCH_1_1900 = Date.UTC(1900, 2, 1);

export function dateToSerial(date: Date, epoch1904 = false): number {
  // Wall-clock components, deliberately ignoring the host timezone.
  const utc = Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate(),
    date.getHours(),
    date.getMinutes(),
    date.getSeconds(),
    date.getMilliseconds(),
  );
  if (epoch1904) return (utc - EPOCH_1904) / MS_PER_DAY;
  const base = utc < MARCH_1_1900 ? EPOCH_1900_EARLY : EPOCH_1900_BUGGED;
  return (utc - base) / MS_PER_DAY;
}

export function serialToDate(serial: number, epoch1904 = false): Date {
  let utc: number;
  if (epoch1904) {
    utc = EPOCH_1904 + serial * MS_PER_DAY;
  } else if (serial >= 61) {
    utc = EPOCH_1900_BUGGED + serial * MS_PER_DAY;
  } else if (serial >= 60) {
    // The phantom 1900-02-29 maps to 1900-02-28, keeping the time of day.
    utc = EPOCH_1900_EARLY + (serial - 1) * MS_PER_DAY;
  } else {
    utc = EPOCH_1900_EARLY + serial * MS_PER_DAY;
  }
  // Serial fractions are binary floats; snap to the nearest millisecond so
  // times like 13:30:15 don't come back as 13:30:14.999.
  const d = new Date(Math.round(utc));
  // Rebuild as a local Date carrying the same wall-clock components.
  return new Date(
    d.getUTCFullYear(),
    d.getUTCMonth(),
    d.getUTCDate(),
    d.getUTCHours(),
    d.getUTCMinutes(),
    d.getUTCSeconds(),
    d.getUTCMilliseconds(),
  );
}
