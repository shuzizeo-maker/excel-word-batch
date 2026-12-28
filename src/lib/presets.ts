import type { TeacherPreset } from "./types";

export const TEACHER_PRESETS: TeacherPreset[] = [
  {
    id: "counseling",
    label: "學生輔導紀錄",
    title: "學生輔導紀錄",
    subtitle: "個別輔導彙整",
    filenamePattern: "{分組值}_輔導紀錄.docx",
    footerNote: "本文件依原始輔導紀錄自動彙整，請承辦教師核對後歸檔。",
  },
  {
    id: "remedial",
    label: "學習扶助紀錄",
    title: "學習扶助紀錄",
    subtitle: "個別學習扶助彙整",
    filenamePattern: "{分組值}_學習扶助紀錄.docx",
    footerNote: "本文件依原始學習扶助紀錄自動彙整，請授課教師核對後使用。",
  },
  {
    id: "club",
    label: "社團學習成果",
    title: "社團學習成果",
    subtitle: "個別社團學習紀錄",
    filenamePattern: "{分組值}_社團學習成果.docx",
    footerNote: "本文件依原始社團學習成果自動彙整，請社團指導老師核對後使用。",
  },
  {
    id: "notice",
    label: "個別通知單／研習證明",
    title: "個別通知單",
    subtitle: "依名冊自動產生",
    filenamePattern: "{分組值}_個別文件.docx",
    footerNote: "本文件依原始名冊自動產生，請承辦人核對內容後發送。",
  },
];

const GROUP_HINTS = [
  "學生代號",
  "學號",
  "姓名",
  "學生姓名",
  "座號",
  "班級",
  "單位",
  "教師",
  "員工編號",
  "編號",
  "id",
];

const SORT_HINTS = ["輔導日期", "日期", "上課日期", "活動日期", "紀錄日期", "date"];

export function suggestGroupColumn(headers: string[]): string {
  const lowered = headers.map((h) => h.trim());
  for (const hint of GROUP_HINTS) {
    const found = lowered.find((h) => h === hint || h.includes(hint));
    if (found) return found;
  }
  return headers[0] ?? "";
}

export function suggestSortColumn(headers: string[]): string {
  for (const hint of SORT_HINTS) {
    const found = headers.find((h) => h === hint || h.includes(hint));
    if (found) return found;
  }
  return headers[0] ?? "";
}
