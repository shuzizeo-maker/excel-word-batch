const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

export interface ParsedDate {
  iso: string;
  timestamp: number;
  year: number;
  month: number;
  day: number;
}

function pad(n: number): string {
  return String(n).padStart(2, "0");
}

export function toIsoDate(year: number, month: number, day: number): string {
  return `${year}-${pad(month)}-${pad(day)}`;
}

export function isValidYmd(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) {
    return false;
  }
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const dt = new Date(Date.UTC(year, month - 1, day));
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() === month - 1 &&
    dt.getUTCDate() === day
  );
}

export function excelSerialToParts(serial: number): ParsedDate | null {
  if (!Number.isFinite(serial)) return null;
  // Excel's 1900 leap-year bug: serial 60 is the fictitious 1900-02-29.
  const whole = Math.floor(serial);
  if (whole < 1 || whole > 2_958_465 || whole === 60) return null;
  // Serials 1-59 use 1899-12-31 as day 0; serials >= 61 use 1899-12-30
  // because Excel incorrectly counts 1900-02-29.
  const epoch = whole < 60 ? Date.UTC(1899, 11, 31) : EXCEL_EPOCH_UTC;
  const utc = epoch + whole * MS_PER_DAY;
  const dt = new Date(utc);
  const year = dt.getUTCFullYear();
  const month = dt.getUTCMonth() + 1;
  const day = dt.getUTCDate();
  if (!isValidYmd(year, month, day)) return null;
  return {
    iso: toIsoDate(year, month, day),
    timestamp: Date.UTC(year, month - 1, day),
    year,
    month,
    day,
  };
}

export function dateToExcelSerial(year: number, month: number, day: number): number {
  const utc = Date.UTC(year, month - 1, day);
  if (utc < Date.UTC(1900, 2, 1)) {
    return Math.round((utc - Date.UTC(1899, 11, 31)) / MS_PER_DAY);
  }
  return Math.round((utc - EXCEL_EPOCH_UTC) / MS_PER_DAY);
}

function rocYearToGregorian(rocYear: number): number | null {
  if (rocYear < 1 || rocYear > 200) return null;
  return rocYear + 1911;
}

function fromParts(year: number, month: number, day: number): ParsedDate | null {
  if (!isValidYmd(year, month, day)) return null;
  return {
    iso: toIsoDate(year, month, day),
    timestamp: Date.UTC(year, month - 1, day),
    year,
    month,
    day,
  };
}

function resolveYear(year: number, preferRoc: boolean): number | null {
  if (year >= 1911 && year <= 2200) return year;
  if (preferRoc || (year >= 1 && year <= 200)) {
    return rocYearToGregorian(year);
  }
  return null;
}

export function parseFlexibleDate(value: unknown): ParsedDate | null {
  if (value == null || value === "") return null;

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return fromParts(value.getFullYear(), value.getMonth() + 1, value.getDate());
  }

  if (typeof value === "number") {
    if (value > 31 && value < 2_958_466) {
      return excelSerialToParts(value);
    }
    return null;
  }

  const text = String(value).trim();
  if (!text) return null;

  if (/^\d+(\.\d+)?$/.test(text)) {
    const num = Number(text);
    if (num > 31 && num < 2_958_466) {
      const serial = excelSerialToParts(num);
      if (serial) return serial;
    }
  }

  const rocLabeled = text.match(
    /^(?:民國)?\s*(\d{2,3})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?$/,
  );
  if (rocLabeled) {
    const year = rocYearToGregorian(Number(rocLabeled[1]));
    if (year) return fromParts(year, Number(rocLabeled[2]), Number(rocLabeled[3]));
  }

  const westernLabeled = text.match(
    /^(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?$/,
  );
  if (westernLabeled) {
    return fromParts(
      Number(westernLabeled[1]),
      Number(westernLabeled[2]),
      Number(westernLabeled[3]),
    );
  }

  const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?$/);
  if (iso) {
    return fromParts(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  }

  const dottedOrSlash = text.match(/^(\d{2,4})[/.](\d{1,2})[/.](\d{1,2})$/);
  if (dottedOrSlash) {
    const rawYear = Number(dottedOrSlash[1]);
    const preferRoc = dottedOrSlash[1].length <= 3;
    const year = resolveYear(rawYear, preferRoc);
    if (year) {
      return fromParts(year, Number(dottedOrSlash[2]), Number(dottedOrSlash[3]));
    }
  }

  const dashed = text.match(/^(\d{2,3})-(\d{1,2})-(\d{1,2})$/);
  if (dashed) {
    const year = rocYearToGregorian(Number(dashed[1]));
    if (year) return fromParts(year, Number(dashed[2]), Number(dashed[3]));
  }

  return null;
}

export function looksLikeDateColumn(header: string, samples: unknown[]): boolean {
  if (/日期|date|時間/i.test(header)) return true;
  const nonempty = samples.filter((v) => v != null && String(v).trim() !== "");
  if (nonempty.length === 0) return false;
  const parsed = nonempty.filter((v) => parseFlexibleDate(v)).length;
  return parsed / nonempty.length >= 0.5;
}

export function formatDateRange(dates: ParsedDate[]): string {
  if (dates.length === 0) return "（無可辨識日期）";
  const sorted = [...dates].sort((a, b) => a.timestamp - b.timestamp);
  const first = sorted[0].iso;
  const last = sorted[sorted.length - 1].iso;
  return first === last ? first : `${first} ～ ${last}`;
}

export function todayIso(now = new Date()): string {
  return toIsoDate(now.getFullYear(), now.getMonth() + 1, now.getDate());
}

export function compareForSort(
  aRaw: unknown,
  bRaw: unknown,
  aDisplay: string,
  bDisplay: string,
  dateMode: boolean,
  direction: "asc" | "desc",
): number {
  const factor = direction === "asc" ? 1 : -1;
  if (dateMode) {
    const aDate = parseFlexibleDate(aRaw) ?? parseFlexibleDate(aDisplay);
    const bDate = parseFlexibleDate(bRaw) ?? parseFlexibleDate(bDisplay);
    if (aDate && bDate) return (aDate.timestamp - bDate.timestamp) * factor;
    if (aDate && !bDate) return -1;
    if (!aDate && bDate) return 1;
  }

  const aNum = Number(String(aDisplay).replace(/,/g, ""));
  const bNum = Number(String(bDisplay).replace(/,/g, ""));
  if (
    aDisplay.trim() !== "" &&
    bDisplay.trim() !== "" &&
    Number.isFinite(aNum) &&
    Number.isFinite(bNum)
  ) {
    return (aNum - bNum) * factor;
  }

  return aDisplay.localeCompare(bDisplay, "zh-Hant-TW", { numeric: true }) * factor;
}
