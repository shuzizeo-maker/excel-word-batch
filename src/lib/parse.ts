import * as XLSX from "xlsx";
import { parseFlexibleDate } from "./dates";
import type { ParsedSheet, ParsedWorkbook, SourceRow } from "./types";

const ACCEPTED_EXTENSIONS = [".xlsx", ".xls", ".csv"];

export function isAcceptedSpreadsheet(fileName: string): boolean {
  const lower = fileName.toLowerCase();
  return ACCEPTED_EXTENSIONS.some((ext) => lower.endsWith(ext));
}

function isDateNumberFormat(format: string | number | undefined): boolean {
  if (format == null || format === "") return false;
  const normalized = String(format).toLowerCase();
  if (normalized === "general") return false;
  return /[ymdhs]/.test(normalized) && !/^0/.test(normalized);
}

function cellDisplay(cell: XLSX.CellObject | undefined): string {
  if (!cell) return "";
  if (typeof cell.v === "number" && (cell.t === "n" || cell.t === "d") && isDateNumberFormat(cell.z)) {
    const parsed = parseFlexibleDate(cell.v);
    if (parsed) return parsed.iso;
  }
  if (cell.v instanceof Date) {
    const parsed = parseFlexibleDate(cell.v);
    if (parsed) return parsed.iso;
  }
  if (cell.w != null && String(cell.w).trim() !== "") return String(cell.w);
  if (cell.v == null) return "";
  return String(cell.v);
}

function uniqueHeaders(rawHeaders: string[]): string[] {
  const seen = new Map<string, number>();
  return rawHeaders.map((header, index) => {
    const base = header.trim() || `欄位${index + 1}`;
    const count = seen.get(base) ?? 0;
    seen.set(base, count + 1);
    return count === 0 ? base : `${base}_${count + 1}`;
  });
}

function decodeCsvBuffer(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const utf8 = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
  const replacementCount = (utf8.match(/\uFFFD/g) ?? []).length;
  if (replacementCount === 0) return utf8.replace(/^\uFEFF/, "");
  try {
    const big5 = new TextDecoder("big5", { fatal: false }).decode(bytes);
    const big5Bad = (big5.match(/\uFFFD/g) ?? []).length;
    if (big5Bad < replacementCount) return big5.replace(/^\uFEFF/, "");
  } catch {
    // Browser may not support Big5; fall back to UTF-8.
  }
  return utf8.replace(/^\uFEFF/, "");
}

function sheetToParsed(name: string, sheet: XLSX.WorkSheet): ParsedSheet {
  const ref = sheet["!ref"];
  if (!ref) {
    return { name, headers: [], rows: [] };
  }

  const range = XLSX.utils.decode_range(ref);
  let headerRow = range.s.r;
  for (let r = range.s.r; r <= range.e.r; r += 1) {
    let nonempty = false;
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (cellDisplay(cell).trim() !== "") {
        nonempty = true;
        break;
      }
    }
    if (nonempty) {
      headerRow = r;
      break;
    }
  }

  const rawHeaders: string[] = [];
  for (let c = range.s.c; c <= range.e.c; c += 1) {
    const cell = sheet[XLSX.utils.encode_cell({ r: headerRow, c })];
    rawHeaders.push(cellDisplay(cell));
  }
  const headers = uniqueHeaders(rawHeaders);

  const rows: SourceRow[] = [];
  for (let r = headerRow + 1; r <= range.e.r; r += 1) {
    const values: Record<string, string> = {};
    const raw: Record<string, unknown> = {};
    let nonempty = false;
    headers.forEach((header, index) => {
      const c = range.s.c + index;
      const cell = sheet[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined;
      const display = cellDisplay(cell);
      values[header] = display;
      raw[header] = cell?.v ?? "";
      if (display.trim() !== "") nonempty = true;
    });
    if (!nonempty) continue;
    rows.push({
      excelRow: r + 1,
      values,
      raw,
    });
  }

  return { name, headers, rows };
}

export function parseWorkbookBuffer(
  buffer: ArrayBuffer,
  fileName: string,
): ParsedWorkbook {
  const lower = fileName.toLowerCase();
  let workbook: XLSX.WorkBook;

  if (lower.endsWith(".csv")) {
    const text = decodeCsvBuffer(buffer);
    workbook = XLSX.read(text, {
      type: "string",
      raw: true,
      cellDates: false,
      cellText: true,
    });
  } else {
    workbook = XLSX.read(buffer, {
      type: "array",
      raw: true,
      cellDates: false,
      cellText: true,
      dense: false,
    });
  }

  const sheets = workbook.SheetNames.map((name) =>
    sheetToParsed(name, workbook.Sheets[name]),
  );

  return { fileName, sheets };
}

export function pickDefaultSheet(workbook: ParsedWorkbook): ParsedSheet | null {
  const withData = workbook.sheets.find(
    (sheet) => sheet.headers.length > 0 && sheet.rows.length > 0,
  );
  return withData ?? workbook.sheets[0] ?? null;
}

export function workbookFromRows(
  headers: string[],
  rows: Array<Record<string, unknown>>,
  sheetName = "資料",
): ArrayBuffer {
  const worksheet = XLSX.utils.aoa_to_sheet([
    headers,
    ...rows.map((row) => headers.map((header) => row[header] ?? "")),
  ]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  const out = XLSX.write(workbook, { bookType: "xlsx", type: "array" });
  return out as ArrayBuffer;
}
