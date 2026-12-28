import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import Docxtemplater from "docxtemplater";
import PizZip from "pizzip";
import type { DocumentSettings, GroupBundle } from "./types";

const PAGE_WIDTH = 11906;
const MARGIN = 851;
const CONTENT_WIDTH = PAGE_WIDTH - MARGIN * 2;

export const STANDARD_PLACEHOLDERS = [
  "{分組值}",
  "{總次數}",
  "{日期區間}",
  "{產出日期}",
  "{文件標題}",
  "{副標題}",
  "{學校單位}",
] as const;

function run(text: string, options: { bold?: boolean; size?: number } = {}): TextRun {
  return new TextRun({
    text,
    bold: options.bold,
    size: options.size ?? 22,
    font: {
      ascii: "Microsoft JhengHei",
      eastAsia: "微軟正黑體",
      hAnsi: "Microsoft JhengHei",
    },
  });
}

function p(text: string, options: { bold?: boolean; size?: number; after?: number } = {}): Paragraph {
  return new Paragraph({
    spacing: { after: options.after ?? 80, line: 360 },
    children: [run(text, options)],
  });
}

export async function generateStandardTemplateDocx(options: {
  columns: string[];
  settings: DocumentSettings;
}): Promise<Blob> {
  const { columns, settings } = options;
  const labelW = 2400;
  const valueW = CONTENT_WIDTH - labelW;
  const border = { style: BorderStyle.SINGLE, size: 4, color: "C4B8A5" };
  const borders = {
    top: border,
    bottom: border,
    left: border,
    right: border,
    insideHorizontal: border,
    insideVertical: border,
  };

  const summaryRows: Array<[string, string]> = [
    ["分組對象", "{分組值}"],
    ["紀錄總筆數", "{總次數}"],
    ["日期區間", "{日期區間}"],
    ["檔案產出日期", "{產出日期}"],
  ];

  const children: Array<Paragraph | Table> = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 80 },
      children: [run("{學校單位}", { size: 20 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [run("{文件標題}", { bold: true, size: 36 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [run("{副標題}", { size: 22 })],
    }),
    p("資料摘要", { bold: true, size: 24 }),
    new Table({
      width: { size: CONTENT_WIDTH, type: WidthType.DXA },
      columnWidths: [labelW, valueW],
      borders,
      rows: summaryRows.map(
        ([label, value]) =>
          new TableRow({
            children: [
              new TableCell({
                width: { size: labelW, type: WidthType.DXA },
                children: [p(label, { bold: true })],
              }),
              new TableCell({
                width: { size: valueW, type: WidthType.DXA },
                children: [p(value)],
              }),
            ],
          }),
      ),
    }),
    p("紀錄明細", { bold: true, size: 24, after: 120 }),
    p("{#紀錄}"),
    p("第 {序號} 筆", { bold: true }),
    ...columns.map((column) => p(`${column}：{${column}}`)),
    p("{/紀錄}"),
    p(""),
    p("使用說明：請在 Word 中調整字型、校徽與段落後另存，再上傳回本系統。請保留大括號標記，勿拆成多個文字方塊。"),
  ];

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: { top: 1134, bottom: 1134, left: MARGIN, right: MARGIN },
          },
        },
        children,
      },
    ],
  });

  void settings;
  return Packer.toBlob(doc);
}

export function buildTemplateData(options: {
  group: GroupBundle;
  columns: string[];
  settings: DocumentSettings;
  generatedAt: string;
}): Record<string, unknown> {
  const { group, columns, settings, generatedAt } = options;
  return {
    分組值: group.key,
    總次數: String(group.count),
    日期區間: group.dateRange,
    產出日期: generatedAt,
    文件標題: settings.title,
    副標題: settings.subtitle,
    學校單位: settings.schoolHeader,
    紀錄: group.rows.map((row, index) => {
      const item: Record<string, string> = {
        序號: String(index + 1),
        原始列號: String(row.excelRow),
      };
      for (const column of columns) {
        item[column] = row.values[column] ?? "";
      }
      return item;
    }),
  };
}

export function renderCustomTemplate(
  templateBuffer: ArrayBuffer,
  data: Record<string, unknown>,
): Blob {
  const zip = new PizZip(templateBuffer);
  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    nullGetter: () => "",
  });
  doc.render(data);
  const out = doc.getZip().generate({
    type: "uint8array",
    compression: "DEFLATE",
  });
  const bytes = new Uint8Array(out.byteLength);
  bytes.set(out);
  return new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}

export function placeholderCheatSheet(columns: string[]): string[] {
  return [
    ...STANDARD_PLACEHOLDERS,
    "{#紀錄}",
    "{序號}",
    "{原始列號}",
    ...columns.map((column) => `{${column}}`),
    "{/紀錄}",
  ];
}
