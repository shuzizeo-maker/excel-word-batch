import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  Packer,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from "docx";
import type { ChineseFont, DocumentSettings, GroupBundle, SourceRow } from "./types";

const PAGE_WIDTH = 11906;
const MARGIN = 851;
const CONTENT_WIDTH = PAGE_WIDTH - MARGIN * 2;

const thinBorder = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: "C4B8A5",
};

const tableBorders = {
  top: thinBorder,
  bottom: thinBorder,
  left: thinBorder,
  right: thinBorder,
  insideHorizontal: thinBorder,
  insideVertical: thinBorder,
};

function fontName(font: ChineseFont): { ascii: string; eastAsia: string; hAnsi: string } {
  if (font === "標楷體") {
    return { ascii: "DFKai-SB", eastAsia: "標楷體", hAnsi: "DFKai-SB" };
  }
  return {
    ascii: "Microsoft JhengHei",
    eastAsia: "微軟正黑體",
    hAnsi: "Microsoft JhengHei",
  };
}

function run(
  text: string,
  font: ChineseFont,
  options: { bold?: boolean; size?: number; color?: string } = {},
): TextRun {
  return new TextRun({
    text,
    bold: options.bold,
    size: options.size ?? 22,
    color: options.color ?? "1C2834",
    font: fontName(font),
  });
}

function para(
  text: string,
  font: ChineseFont,
  options: {
    bold?: boolean;
    size?: number;
    color?: string;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    spacingAfter?: number;
    spacingBefore?: number;
  } = {},
): Paragraph {
  return new Paragraph({
    alignment: options.align,
    spacing: {
      after: options.spacingAfter ?? 80,
      before: options.spacingBefore ?? 0,
      line: 360,
    },
    children: [run(text, font, options)],
  });
}

function cell(
  text: string,
  font: ChineseFont,
  options: {
    bold?: boolean;
    fill?: string;
    width: number;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    color?: string;
  },
): TableCell {
  return new TableCell({
    width: { size: options.width, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    shading: options.fill
      ? { type: ShadingType.CLEAR, fill: options.fill }
      : undefined,
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    children: [
      new Paragraph({
        alignment: options.align,
        spacing: { after: 0, line: 320 },
        children: [
          run(text || " ", font, {
            bold: options.bold,
            size: 20,
            color: options.color,
          }),
        ],
      }),
    ],
  });
}

function summaryTable(
  group: GroupBundle,
  settings: DocumentSettings,
  generatedAt: string,
): Table {
  const labelW = 2400;
  const valueW = CONTENT_WIDTH - labelW;
  const rows: Array<[string, string]> = [
    ["分組對象", group.key],
    ["紀錄總筆數", `${group.count} 筆`],
    ["日期區間", group.dateRange],
    ["檔案產出日期", generatedAt],
  ];

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [labelW, valueW],
    borders: tableBorders,
    rows: rows.map(
      ([label, value], index) =>
        new TableRow({
          children: [
            cell(label, settings.font, {
              bold: true,
              fill: index % 2 === 0 ? "E7F2F1" : "F4F7F6",
              width: labelW,
            }),
            cell(value, settings.font, {
              width: valueW,
              fill: "FFFcf7",
            }),
          ],
        }),
    ),
  });
}

function columnWidths(count: number): number[] {
  if (count <= 0) return [CONTENT_WIDTH];
  const indexW = 700;
  const rest = CONTENT_WIDTH - indexW;
  const each = Math.floor(rest / count);
  const widths = [indexW, ...Array.from({ length: count }, () => each)];
  const used = widths.reduce((sum, n) => sum + n, 0);
  widths[widths.length - 1] += CONTENT_WIDTH - used;
  return widths;
}

function recordsTable(
  group: GroupBundle,
  columns: string[],
  settings: DocumentSettings,
): Table {
  const widths = columnWidths(columns.length);
  const header = new TableRow({
    tableHeader: true,
    children: [
      cell("序", settings.font, {
        bold: true,
        fill: "0F6E6B",
        width: widths[0],
        align: AlignmentType.CENTER,
        color: "FFFFFF",
      }),
      ...columns.map((column, index) =>
        cell(column, settings.font, {
          bold: true,
          fill: "0F6E6B",
          width: widths[index + 1],
          color: "FFFFFF",
        }),
      ),
    ],
  });

  const body = group.rows.map((row, rowIndex) => {
    const fill = rowIndex % 2 === 0 ? "FFFcf7" : "F6F1E8";
    return new TableRow({
      children: [
        cell(String(rowIndex + 1), settings.font, {
          width: widths[0],
          align: AlignmentType.CENTER,
          fill,
        }),
        ...columns.map((column, index) =>
          cell(row.values[column] ?? "", settings.font, {
            width: widths[index + 1],
            fill,
          }),
        ),
      ],
    });
  });

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    borders: tableBorders,
    rows: [header, ...body],
  });
}

function recordCards(
  group: GroupBundle,
  columns: string[],
  settings: DocumentSettings,
): Array<Paragraph | Table> {
  const blocks: Array<Paragraph | Table> = [];
  group.rows.forEach((row, index) => {
    blocks.push(
      para(`第 ${index + 1} 筆`, settings.font, {
        bold: true,
        size: 24,
        color: "0F6E6B",
        spacingBefore: 200,
        spacingAfter: 80,
      }),
    );
    const labelW = 2200;
    const valueW = CONTENT_WIDTH - labelW;
    blocks.push(
      new Table({
        width: { size: CONTENT_WIDTH, type: WidthType.DXA },
        columnWidths: [labelW, valueW],
        borders: tableBorders,
        rows: columns.map(
          (column) =>
            new TableRow({
              children: [
                cell(column, settings.font, {
                  bold: true,
                  fill: "E7F2F1",
                  width: labelW,
                }),
                cell(displayValue(row, column), settings.font, {
                  width: valueW,
                  fill: "FFFcf7",
                }),
              ],
            }),
        ),
      }),
    );
  });
  return blocks;
}

function displayValue(row: SourceRow, column: string): string {
  const value = row.values[column] ?? "";
  return value.trim() === "" ? "（空白）" : value;
}

export function buildBuiltinDocument(options: {
  group: GroupBundle;
  columns: string[];
  settings: DocumentSettings;
  generatedAt: string;
}): Document {
  const { group, columns, settings, generatedAt } = options;
  const children: Array<Paragraph | Table> = [
    para(settings.schoolHeader || " ", settings.font, {
      size: 20,
      color: "5C6B73",
      align: AlignmentType.CENTER,
      spacingAfter: 60,
    }),
    para(settings.title || "個別文件", settings.font, {
      bold: true,
      size: 36,
      align: AlignmentType.CENTER,
      spacingAfter: 40,
    }),
    para(settings.subtitle || "", settings.font, {
      size: 22,
      color: "0F6E6B",
      align: AlignmentType.CENTER,
      spacingAfter: 240,
    }),
    para("資料摘要", settings.font, {
      bold: true,
      size: 24,
      spacingAfter: 80,
    }),
    summaryTable(group, settings, generatedAt),
    para("紀錄明細", settings.font, {
      bold: true,
      size: 24,
      spacingBefore: 280,
      spacingAfter: 80,
    }),
  ];

  if (settings.layout === "cards") {
    children.push(...recordCards(group, columns, settings));
  } else {
    children.push(recordsTable(group, columns, settings));
  }

  return new Document({
    styles: {
      default: {
        document: {
          run: {
            font: fontName(settings.font),
            size: 22,
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            margin: {
              top: 1134,
              bottom: 1134,
              left: MARGIN,
              right: MARGIN,
            },
          },
        },
        headers: {
          default: new Header({
            children: [
              para(settings.schoolHeader || settings.title, settings.font, {
                size: 18,
                color: "5C6B73",
                align: AlignmentType.RIGHT,
              }),
            ],
          }),
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  run(settings.footerNote || "請核對後使用。", settings.font, {
                    size: 16,
                    color: "5C6B73",
                  }),
                  run("　第 ", settings.font, { size: 16, color: "5C6B73" }),
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: fontName(settings.font),
                    size: 16,
                    color: "5C6B73",
                  }),
                  run(" 頁", settings.font, { size: 16, color: "5C6B73" }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });
}

export async function generateBuiltinDocx(options: {
  group: GroupBundle;
  columns: string[];
  settings: DocumentSettings;
  generatedAt: string;
}): Promise<Blob> {
  const doc = buildBuiltinDocument(options);
  return Packer.toBlob(doc);
}

export async function generateBuiltinDocxBuffer(options: {
  group: GroupBundle;
  columns: string[];
  settings: DocumentSettings;
  generatedAt: string;
}): Promise<Uint8Array> {
  const blob = await generateBuiltinDocx(options);
  return new Uint8Array(await blob.arrayBuffer());
}
