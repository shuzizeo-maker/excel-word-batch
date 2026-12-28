import { ANOMALY_LABELS } from "./anomalies";
import type { ProcessResult, ProcessRules } from "./types";

export function buildReportText(options: {
  fileName: string;
  sheetName: string;
  rules: ProcessRules;
  result: ProcessResult;
}): string {
  const { fileName, sheetName, rules, result } = options;
  const lines: string[] = [
    "Excel 批次轉 Word 文件生成系統",
    "處理結果與異常報告",
    "原創：萬城多學",
    "",
    `產出日期：${result.generatedAt}`,
    `來源檔案：${fileName}`,
    `工作表：${sheetName}`,
    `原始資料列數：${result.totalSourceRows}`,
    `分組欄位：${rules.groupBy}`,
    `排序欄位：${rules.sortBy}（${rules.sortDir === "asc" ? "由早至晚／由小至大" : "由晚至早／由大至小"}）`,
    `缺漏分組處理：${rules.missingGroupMode === "skip" ? "略過未分組資料" : "歸入「未分組」"}`,
    `輸出文件數：${result.groups.length}`,
    `略過列數：${result.skippedRows.length}`,
    `異常筆數：${result.anomalies.length}`,
    "",
    "—— 分組摘要 ——",
  ];

  for (const group of result.groups) {
    lines.push(
      `${group.key}\t${group.count} 筆\t${group.dateRange}\t${group.filename}`,
    );
  }

  lines.push("", "—— 異常資料 ——");
  if (result.anomalies.length === 0) {
    lines.push("未發現異常。");
  } else {
    for (const anomaly of result.anomalies) {
      lines.push(
        `[${ANOMALY_LABELS[anomaly.kind]}] 第 ${anomaly.excelRow} 列：${anomaly.message}`,
      );
    }
  }

  if (result.skippedRows.length > 0) {
    lines.push("", "—— 略過列 ——");
    for (const row of result.skippedRows) {
      lines.push(`第 ${row.excelRow} 列因缺少分組值而未產出文件。`);
    }
  }

  lines.push(
    "",
    "說明：本報告由瀏覽器本機產生，原始 Excel／CSV 未被修改。",
  );
  return lines.join("\n");
}

export function buildReportCsv(options: {
  fileName: string;
  sheetName: string;
  rules: ProcessRules;
  result: ProcessResult;
}): string {
  const { result } = options;
  const rows = [
    ["類型", "Excel列號", "分組值", "欄位", "說明"],
    ...result.anomalies.map((anomaly) => [
      ANOMALY_LABELS[anomaly.kind],
      String(anomaly.excelRow),
      anomaly.groupKey ?? "",
      anomaly.column ?? "",
      anomaly.message,
    ]),
  ];
  const csv = rows
    .map((cols) =>
      cols
        .map((col) => `"${String(col).replaceAll('"', '""')}"`)
        .join(","),
    )
    .join("\r\n");
  return `\uFEFF${csv}`;
}

export function reportTextBlob(text: string): Blob {
  return new Blob([text], { type: "text/plain;charset=utf-8" });
}

export function reportCsvBlob(csv: string): Blob {
  return new Blob([csv], { type: "text/csv;charset=utf-8" });
}
