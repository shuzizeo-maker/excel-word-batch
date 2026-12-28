import { detectAnomalies } from "./anomalies";
import {
  compareForSort,
  formatDateRange,
  looksLikeDateColumn,
  parseFlexibleDate,
  todayIso,
} from "./dates";
import { applyFilenamePattern, uniqueFilenames } from "./filename";
import type {
  GroupBundle,
  ProcessResult,
  ProcessRules,
  SourceRow,
} from "./types";

export const UNGROUPED_KEY = "未分組";

function groupKeyOf(row: SourceRow, groupBy: string, missingMode: ProcessRules["missingGroupMode"]): string | null {
  const value = (row.values[groupBy] ?? "").trim();
  if (value) return value;
  if (missingMode === "ungrouped") return UNGROUPED_KEY;
  return null;
}

export function processRows(
  rows: SourceRow[],
  headers: string[],
  rules: ProcessRules,
  now = new Date(),
): ProcessResult {
  const anomalies = detectAnomalies({
    rows,
    headers,
    groupBy: rules.groupBy,
    sortBy: rules.sortBy,
    includeColumns: rules.includeColumns,
  });

  const skippedRows: SourceRow[] = [];
  const buckets = new Map<string, SourceRow[]>();

  for (const row of rows) {
    const key = groupKeyOf(row, rules.groupBy, rules.missingGroupMode);
    if (key == null) {
      skippedRows.push(row);
      continue;
    }
    const list = buckets.get(key) ?? [];
    list.push(row);
    buckets.set(key, list);
  }

  const dateMode = looksLikeDateColumn(
    rules.sortBy,
    rows.map((row) => row.raw[rules.sortBy] ?? row.values[rules.sortBy]),
  );

  const groupedKeys = [...buckets.keys()].sort((a, b) => {
    if (a === UNGROUPED_KEY) return 1;
    if (b === UNGROUPED_KEY) return -1;
    return a.localeCompare(b, "zh-Hant-TW", { numeric: true });
  });

  const unsortedGroups = groupedKeys.map((key) => {
    const groupRows = [...(buckets.get(key) ?? [])];
    groupRows.sort((a, b) => {
      const cmp = compareForSort(
        a.raw[rules.sortBy] ?? a.values[rules.sortBy],
        b.raw[rules.sortBy] ?? b.values[rules.sortBy],
        a.values[rules.sortBy] ?? "",
        b.values[rules.sortBy] ?? "",
        dateMode,
        rules.sortDir,
      );
      if (cmp !== 0) return cmp;
      return a.excelRow - b.excelRow;
    });
    return { key, rows: groupRows };
  });

  const filenames = uniqueFilenames(
    unsortedGroups.map((group) => applyFilenamePattern(rules.filenamePattern, group.key)),
  );

  const groups: GroupBundle[] = unsortedGroups.map((group, index) => {
    const parsedDates = group.rows
      .map((row) => parseFlexibleDate(row.raw[rules.sortBy] ?? row.values[rules.sortBy]))
      .filter((item): item is NonNullable<typeof item> => item != null);
    const sortedDates = [...parsedDates].sort((a, b) => a.timestamp - b.timestamp);
    return {
      key: group.key,
      rows: group.rows,
      filename: filenames[index],
      count: group.rows.length,
      dateRange: formatDateRange(parsedDates),
      firstDate: sortedDates[0]?.iso ?? "",
      lastDate: sortedDates[sortedDates.length - 1]?.iso ?? "",
    };
  });

  return {
    groups,
    anomalies,
    skippedRows,
    totalSourceRows: rows.length,
    generatedAt: todayIso(now),
  };
}

export function defaultRules(headers: string[], groupBy: string, sortBy: string): ProcessRules {
  return {
    groupBy,
    sortBy,
    sortDir: "asc",
    includeColumns: [...headers],
    filenamePattern: "{分組值}_輔導紀錄.docx",
    missingGroupMode: "skip",
  };
}
