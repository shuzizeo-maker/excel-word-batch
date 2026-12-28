import { looksLikeDateColumn, parseFlexibleDate } from "./dates";
import type { Anomaly, SourceRow } from "./types";

function rowSignature(row: SourceRow, headers: string[]): string {
  return headers.map((header) => row.values[header] ?? "").join("\u0001");
}

export function detectAnomalies(options: {
  rows: SourceRow[];
  headers: string[];
  groupBy: string;
  sortBy: string;
  includeColumns: string[];
}): Anomaly[] {
  const { rows, headers, groupBy, sortBy, includeColumns } = options;
  const anomalies: Anomaly[] = [];
  const dateMode = looksLikeDateColumn(
    sortBy,
    rows.map((row) => row.raw[sortBy] ?? row.values[sortBy]),
  );

  const seen = new Map<string, number>();

  for (const row of rows) {
    const groupValue = (row.values[groupBy] ?? "").trim();
    if (!groupValue) {
      anomalies.push({
        kind: "missing_group",
        excelRow: row.excelRow,
        column: groupBy,
        message: `第 ${row.excelRow} 列缺少分組欄「${groupBy}」。`,
      });
    }

    if (dateMode) {
      const raw = row.raw[sortBy] ?? row.values[sortBy];
      const display = (row.values[sortBy] ?? "").trim();
      if (!display) {
        anomalies.push({
          kind: "bad_date",
          excelRow: row.excelRow,
          column: sortBy,
          groupKey: groupValue || undefined,
          message: `第 ${row.excelRow} 列的「${sortBy}」空白，無法依日期排序。`,
        });
      } else if (!parseFlexibleDate(raw) && !parseFlexibleDate(display)) {
        anomalies.push({
          kind: "bad_date",
          excelRow: row.excelRow,
          column: sortBy,
          groupKey: groupValue || undefined,
          message: `第 ${row.excelRow} 列的「${sortBy}」無法辨識為日期：${display}`,
        });
      }
    }

    for (const column of includeColumns) {
      if (column === groupBy) continue;
      // A blank sort date is already reported as bad_date; do not double-count it.
      if (dateMode && column === sortBy) continue;
      const value = (row.values[column] ?? "").trim();
      if (!value) {
        anomalies.push({
          kind: "blank_cell",
          excelRow: row.excelRow,
          column,
          groupKey: groupValue || undefined,
          message: `第 ${row.excelRow} 列的「${column}」空白。`,
        });
      }
    }

    const signature = rowSignature(row, headers);
    const firstRow = seen.get(signature);
    if (firstRow != null) {
      anomalies.push({
        kind: "duplicate",
        excelRow: row.excelRow,
        groupKey: groupValue || undefined,
        message: `第 ${row.excelRow} 列與第 ${firstRow} 列內容完全相同。`,
      });
    } else {
      seen.set(signature, row.excelRow);
    }
  }

  return anomalies;
}

export const ANOMALY_LABELS: Record<Anomaly["kind"], string> = {
  missing_group: "缺少分組值",
  bad_date: "日期缺漏或無法辨識",
  blank_cell: "內容欄位空白",
  duplicate: "完全重複的資料列",
};
