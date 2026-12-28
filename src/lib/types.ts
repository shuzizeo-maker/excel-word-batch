export type SortDirection = "asc" | "desc";
export type MissingGroupMode = "skip" | "ungrouped";
export type TemplateMode = "builtin" | "custom";
export type LayoutStyle = "table" | "cards";
export type ChineseFont = "微軟正黑體" | "標楷體";

export interface CellValue {
  display: string;
  raw: unknown;
}

export interface SourceRow {
  excelRow: number;
  values: Record<string, string>;
  raw: Record<string, unknown>;
}

export interface ParsedSheet {
  name: string;
  headers: string[];
  rows: SourceRow[];
}

export interface ParsedWorkbook {
  fileName: string;
  sheets: ParsedSheet[];
}

export interface ProcessRules {
  groupBy: string;
  sortBy: string;
  sortDir: SortDirection;
  includeColumns: string[];
  filenamePattern: string;
  missingGroupMode: MissingGroupMode;
}

export interface DocumentSettings {
  title: string;
  subtitle: string;
  schoolHeader: string;
  footerNote: string;
  font: ChineseFont;
  layout: LayoutStyle;
}

export interface GroupBundle {
  key: string;
  rows: SourceRow[];
  filename: string;
  count: number;
  dateRange: string;
  firstDate: string;
  lastDate: string;
}

export type AnomalyKind =
  | "missing_group"
  | "bad_date"
  | "blank_cell"
  | "duplicate";

export interface Anomaly {
  kind: AnomalyKind;
  excelRow: number;
  column?: string;
  groupKey?: string;
  message: string;
}

export interface ProcessResult {
  groups: GroupBundle[];
  anomalies: Anomaly[];
  skippedRows: SourceRow[];
  totalSourceRows: number;
  generatedAt: string;
}

export interface GeneratedFile {
  groupKey: string;
  filename: string;
  blob: Blob;
  count: number;
}

export interface TeacherPreset {
  id: string;
  label: string;
  title: string;
  subtitle: string;
  filenamePattern: string;
  footerNote: string;
}
