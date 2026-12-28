import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { detectAnomalies } from "../src/lib/anomalies";
import {
  dateToExcelSerial,
  excelSerialToParts,
  parseFlexibleDate,
} from "../src/lib/dates";
import { generateBuiltinDocx } from "../src/lib/docx-builtin";
import {
  generateStandardTemplateDocx,
  renderCustomTemplate,
  buildTemplateData,
} from "../src/lib/docx-template";
import { inspectDocxXml, packZip } from "../src/lib/export";
import { applyFilenamePattern, sanitizeFilenamePart } from "../src/lib/filename";
import { parseWorkbookBuffer, pickDefaultSheet } from "../src/lib/parse";
import { defaultRules, processRows } from "../src/lib/process";
import { buildReportText } from "../src/lib/report";
import { createSampleWorkbook, createSampleWorkbookBuffer } from "../src/lib/sample";
import type { DocumentSettings } from "../src/lib/types";

const settings: DocumentSettings = {
  title: "學生輔導紀錄",
  subtitle: "個別輔導彙整",
  schoolHeader: "示範國中輔導室",
  footerNote: "請核對後歸檔。",
  font: "微軟正黑體",
  layout: "table",
};

describe("date parsing", () => {
  it("parses ISO, slash, ROC, and labeled dates", () => {
    expect(parseFlexibleDate("2026-03-04")?.iso).toBe("2026-03-04");
    expect(parseFlexibleDate("2026/03/18")?.iso).toBe("2026-03-18");
    expect(parseFlexibleDate("115/04/09")?.iso).toBe("2026-04-09");
    expect(parseFlexibleDate("115.03.27")?.iso).toBe("2026-03-27");
    expect(parseFlexibleDate("115年4月8日")?.iso).toBe("2026-04-08");
    expect(parseFlexibleDate("民國115年4月22日")?.iso).toBe("2026-04-22");
  });

  it("parses Excel serial dates without timezone shift", () => {
    const serial = dateToExcelSerial(2026, 3, 6);
    expect(excelSerialToParts(serial)?.iso).toBe("2026-03-06");
    expect(parseFlexibleDate(serial)?.iso).toBe("2026-03-06");
  });

  it("rejects blank and nonsense dates", () => {
    expect(parseFlexibleDate("")).toBeNull();
    expect(parseFlexibleDate("待補")).toBeNull();
  });
});

describe("sample workbook pipeline", () => {
  const workbook = createSampleWorkbook();
  const sheet = pickDefaultSheet(workbook)!;
  const rules = defaultRules(sheet.headers, "學生代號", "輔導日期");

  it("loads two sheets and keeps original row numbers", () => {
    expect(workbook.sheets.map((item) => item.name)).toEqual(["輔導紀錄", "欄位說明"]);
    expect(sheet.headers).toEqual(["學生代號", "班級", "輔導日期", "輔導方式", "輔導內容"]);
    expect(sheet.rows.length).toBe(17);
    expect(sheet.rows[0].excelRow).toBe(2);
  });

  it("groups by student, sorts dates ascending, and counts records", () => {
    const result = processRows(sheet.rows, sheet.headers, rules, new Date("2026-12-25"));
    expect(result.groups.map((group) => group.key)).toEqual([
      "S01",
      "S02",
      "S03",
      "S04",
      "S05",
      "S06",
    ]);
    const s01 = result.groups.find((group) => group.key === "S01")!;
    expect(s01.count).toBe(3);
    expect(s01.rows.map((row) => parseFlexibleDate(row.raw["輔導日期"] ?? row.values["輔導日期"])?.iso)).toEqual([
      "2026-03-04",
      "2026-03-18",
      "2026-04-09",
    ]);
    const s02 = result.groups.find((group) => group.key === "S02")!;
    expect(s02.rows[0].values["輔導日期"]).toBe("2026-03-06");
    expect(s02.firstDate).toBe("2026-03-06");
    expect(dateToExcelSerial(2026, 3, 6)).toBe(46087);
  });

  it("detects the intentional missing date and blank content", () => {
    const anomalies = detectAnomalies({
      rows: sheet.rows,
      headers: sheet.headers,
      groupBy: "學生代號",
      sortBy: "輔導日期",
      includeColumns: sheet.headers,
    });
    expect(anomalies.some((item) => item.kind === "bad_date" && item.excelRow === 9)).toBe(true);
    expect(
      anomalies.some(
        (item) => item.kind === "blank_cell" && item.column === "輔導內容" && item.excelRow === 14,
      ),
    ).toBe(true);
    expect(anomalies.filter((item) => item.excelRow === 9)).toHaveLength(1);
    expect(anomalies).toHaveLength(2);
  });

  it("round-trips the downloaded sample xlsx", () => {
    const parsed = parseWorkbookBuffer(createSampleWorkbookBuffer(), "sample.xlsx");
    expect(pickDefaultSheet(parsed)?.rows.length).toBe(17);
  });

  it("parses CSV text and can park missing group keys under 未分組", () => {
    const csv = "學生代號,輔導日期,輔導內容\nS01,115/03/12,第一次晤談\n,2026-03-13,缺少代號\n";
    const parsed = parseWorkbookBuffer(new TextEncoder().encode(csv).buffer, "sample.csv");
    const csvSheet = pickDefaultSheet(parsed)!;
    const csvRules = defaultRules(csvSheet.headers, "學生代號", "輔導日期");
    const skipped = processRows(csvSheet.rows, csvSheet.headers, csvRules);
    expect(skipped.groups).toHaveLength(1);
    expect(skipped.skippedRows).toHaveLength(1);
    const kept = processRows(csvSheet.rows, csvSheet.headers, {
      ...csvRules,
      missingGroupMode: "ungrouped",
    });
    expect(kept.groups.map((group) => group.key)).toEqual(["S01", "未分組"]);
  });
});

describe("filenames", () => {
  it("sanitizes invalid characters and applies the pattern", () => {
    expect(sanitizeFilenamePart('S01:輔導/紀錄?*')).toBe("S01_輔導_紀錄__");
    expect(applyFilenamePattern("{分組值}_輔導紀錄.docx", "S01")).toBe("S01_輔導紀錄.docx");
    expect(applyFilenamePattern("{分組值}_輔導紀錄.docx", '7年1班/王小明')).toBe(
      "7年1班_王小明_輔導紀錄.docx",
    );
  });
});

describe("docx and zip generation", () => {
  const workbook = createSampleWorkbook();
  const sheet = pickDefaultSheet(workbook)!;
  const rules = defaultRules(sheet.headers, "學生代號", "輔導日期");
  const result = processRows(sheet.rows, sheet.headers, rules, new Date("2026-12-25"));
  const group = result.groups[0];

  it("builds a valid built-in docx with summary and records", async () => {
    const blob = await generateBuiltinDocx({
      group,
      columns: rules.includeColumns,
      settings,
      generatedAt: result.generatedAt,
    });
    const xml = await inspectDocxXml(await blob.arrayBuffer());
    expect(xml.hasContentTypes).toBe(true);
    expect(xml.hasDocument).toBe(true);
    expect(xml.documentXml).toContain("學生輔導紀錄");
    expect(xml.documentXml).toContain("S01");
    expect(xml.documentXml).toContain("紀錄總筆數");
    expect(xml.documentXml).toContain("討論近期課堂參與情形");
    expect(xml.documentXml).toContain("微軟正黑體");
  });

  it("builds a custom template and fills placeholders", async () => {
    const templateBlob = await generateStandardTemplateDocx({
      columns: sheet.headers,
      settings,
    });
    const templateBuffer = await templateBlob.arrayBuffer();
    const templateXml = await inspectDocxXml(templateBuffer);
    expect(templateXml.documentXml).toContain("{分組值}");
    expect(templateXml.documentXml).toContain("{#紀錄}");
    expect(templateXml.documentXml).toContain("{輔導內容}");

    const filled = renderCustomTemplate(
      templateBuffer,
      buildTemplateData({
        group,
        columns: sheet.headers,
        settings,
        generatedAt: result.generatedAt,
      }),
    );
    const filledXml = await inspectDocxXml(await filled.arrayBuffer());
    expect(filledXml.hasDocument).toBe(true);
    expect(filledXml.documentXml).toContain("S01");
    expect(filledXml.documentXml).toContain("討論近期課堂參與情形");
    expect(filledXml.documentXml).not.toContain("{#紀錄}");
    expect(filledXml.documentXml).not.toContain("{分組值}");
  });

  it("packs docx files and the report into a zip", async () => {
    const blob = await generateBuiltinDocx({
      group,
      columns: rules.includeColumns,
      settings,
      generatedAt: result.generatedAt,
    });
    const report = buildReportText({
      fileName: workbook.fileName,
      sheetName: sheet.name,
      rules,
      result,
    });
    const zipBlob = await packZip({
      files: [{ groupKey: group.key, filename: group.filename, blob, count: group.count }],
      reportText: report,
    });
    const zip = await JSZip.loadAsync(await zipBlob.arrayBuffer());
    expect(zip.file(group.filename)).toBeTruthy();
    expect(zip.file("處理結果與異常報告.txt")).toBeTruthy();
    const reportText = await zip.file("處理結果與異常報告.txt")!.async("string");
    expect(reportText).toContain("異常筆數");
    expect(reportText).toContain("原創：萬城多學");
  });
});
