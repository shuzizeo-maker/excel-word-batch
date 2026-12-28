import * as XLSX from "xlsx";
import { dateToExcelSerial } from "./dates";
import type { ParsedWorkbook } from "./types";
import { parseWorkbookBuffer } from "./parse";

export const SAMPLE_HEADERS = ["學生代號", "班級", "輔導日期", "輔導方式", "輔導內容"];

export interface SampleRecord {
  學生代號: string;
  班級: string;
  輔導日期: string | number;
  輔導方式: string;
  輔導內容: string;
}

export const SAMPLE_RECORDS: SampleRecord[] = [
  {
    學生代號: "S01",
    班級: "701",
    輔導日期: "2026-03-04",
    輔導方式: "個別晤談",
    輔導內容: "討論近期課堂參與情形，並約定每週完成一件小目標。",
  },
  {
    學生代號: "S01",
    班級: "701",
    輔導日期: "2026/03/18",
    輔導方式: "電話聯繫",
    輔導內容: "與家長確認回家作業節奏，學生表示願意先從國文開始調整。",
  },
  {
    學生代號: "S01",
    班級: "701",
    輔導日期: "115/04/09",
    輔導方式: "個別晤談",
    輔導內容: "回顧三週目標達成率，學生能自行說明進步與仍需協助之處。",
  },
  {
    學生代號: "S02",
    班級: "701",
    輔導日期: dateToExcelSerial(2026, 3, 6),
    輔導方式: "個別晤談",
    輔導內容: "了解轉入後的適應狀況，並介紹班級小老師與社團資訊。",
  },
  {
    學生代號: "S02",
    班級: "701",
    輔導日期: "115.03.27",
    輔導方式: "團體輔導",
    輔導內容: "參與人際互動小組，練習以「我訊息」表達不同意見。",
  },
  {
    學生代號: "S02",
    班級: "701",
    輔導日期: "2026-04-15",
    輔導方式: "個別晤談",
    輔導內容: "追蹤同儕互動，學生已能主動邀請同學一起完成分組報告。",
  },
  {
    學生代號: "S03",
    班級: "702",
    輔導日期: "2026/03/11",
    輔導方式: "個別晤談",
    輔導內容: "因連續遲到進行關心，學生說明通勤路線調整中。",
  },
  {
    學生代號: "S03",
    班級: "702",
    輔導日期: "",
    輔導方式: "電話聯繫",
    輔導內容: "家長表示已協助調整出門時間，後續再觀察一週。",
  },
  {
    學生代號: "S03",
    班級: "702",
    輔導日期: "115年4月8日",
    輔導方式: "個別晤談",
    輔導內容: "遲到情形改善，共同訂定晨間準備清單。",
  },
  {
    學生代號: "S04",
    班級: "702",
    輔導日期: "2026-03-13",
    輔導方式: "個別晤談",
    輔導內容: "針對數學段考失利進行歸因，改以錯題本取代反覆抄寫。",
  },
  {
    學生代號: "S04",
    班級: "702",
    輔導日期: "2026/04/01",
    輔導方式: "個別晤談",
    輔導內容: "檢視錯題本使用情形，學生能指出兩類常錯題型。",
  },
  {
    學生代號: "S05",
    班級: "703",
    輔導日期: "2026-03-09",
    輔導方式: "個別晤談",
    輔導內容: "討論社團與課業時間分配，先暫停一項非必要練習。",
  },
  {
    學生代號: "S05",
    班級: "703",
    輔導日期: "2026/03/30",
    輔導方式: "個別晤談",
    輔導內容: "",
  },
  {
    學生代號: "S05",
    班級: "703",
    輔導日期: "115/04/20",
    輔導方式: "電話聯繫",
    輔導內容: "家長回報睡眠時間較穩定，晚自習注意力有提升。",
  },
  {
    學生代號: "S06",
    班級: "703",
    輔導日期: "2026-03-16",
    輔導方式: "個別晤談",
    輔導內容: "協助規劃升學資料蒐集時程，並提供校內說明會資訊。",
  },
  {
    學生代號: "S06",
    班級: "703",
    輔導日期: "2026/04/06",
    輔導方式: "個別晤談",
    輔導內容: "確認志願探索方向，學生選定兩個想深入了解的職群。",
  },
  {
    學生代號: "S06",
    班級: "703",
    輔導日期: "115.04.22",
    輔導方式: "團體輔導",
    輔導內容: "參與生涯卡片活動，能向同儕說明自己的興趣與能力。",
  },
];

function buildSampleWorkbook(): XLSX.WorkBook {
  const dataSheet = XLSX.utils.aoa_to_sheet([
    SAMPLE_HEADERS,
    ...SAMPLE_RECORDS.map((row) => [
      row.學生代號,
      row.班級,
      row.輔導日期,
      row.輔導方式,
      row.輔導內容,
    ]),
  ]);

  const serialRowIndex = SAMPLE_RECORDS.findIndex(
    (row) => typeof row.輔導日期 === "number",
  );
  if (serialRowIndex >= 0) {
    const cellAddress = XLSX.utils.encode_cell({ r: serialRowIndex + 1, c: 2 });
    dataSheet[cellAddress] = {
      t: "n",
      v: SAMPLE_RECORDS[serialRowIndex].輔導日期 as number,
      z: "yyyy-mm-dd",
    };
  }

  const noteSheet = XLSX.utils.aoa_to_sheet([
    ["項目", "說明"],
    ["資料性質", "全部為虛構資料，僅供練習批次轉檔，不含真實學生資訊。"],
    ["建議分組欄", "學生代號"],
    ["建議排序欄", "輔導日期"],
    ["刻意異常", "S03 有一筆缺少輔導日期；S05 有一筆輔導內容空白。"],
    ["日期格式", "範例混用西元、民國年與 Excel 日期序號，用來測試排序。"],
  ]);

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, dataSheet, "輔導紀錄");
  XLSX.utils.book_append_sheet(workbook, noteSheet, "欄位說明");
  return workbook;
}

export function createSampleWorkbookBuffer(): ArrayBuffer {
  const workbook = buildSampleWorkbook();
  return XLSX.write(workbook, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
}

export function createSampleWorkbook(): ParsedWorkbook {
  return parseWorkbookBuffer(createSampleWorkbookBuffer(), "虛構範例_學生輔導紀錄.xlsx");
}

export function createSampleXlsxBlob(): Blob {
  const buffer = createSampleWorkbookBuffer();
  return new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
