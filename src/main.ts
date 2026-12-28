import "./styles.css";
import { ANOMALY_LABELS } from "./lib/anomalies";
import {
  generateAllDocx,
  generateGroupDocx,
  packZip,
} from "./lib/export";
import { generateStandardTemplateDocx, placeholderCheatSheet } from "./lib/docx-template";
import { copyText, downloadBlob, escapeHtml } from "./lib/html";
import {
  isAcceptedSpreadsheet,
  parseWorkbookBuffer,
  pickDefaultSheet,
} from "./lib/parse";
import { TEACHER_PRESETS, suggestGroupColumn, suggestSortColumn } from "./lib/presets";
import { defaultRules, processRows } from "./lib/process";
import {
  buildReportCsv,
  buildReportText,
  reportCsvBlob,
  reportTextBlob,
} from "./lib/report";
import { createSampleWorkbook, createSampleXlsxBlob } from "./lib/sample";
import type {
  ChineseFont,
  DocumentSettings,
  GeneratedFile,
  LayoutStyle,
  MissingGroupMode,
  ParsedSheet,
  ParsedWorkbook,
  ProcessResult,
  ProcessRules,
  SortDirection,
  TemplateMode,
} from "./lib/types";
import { previewFilenames } from "./lib/filename";

interface AppState {
  step: number;
  workbook: ParsedWorkbook | null;
  sheetName: string;
  error: string;
  notice: string;
  rules: ProcessRules | null;
  settings: DocumentSettings;
  templateMode: TemplateMode;
  customTemplateName: string;
  customTemplateBuffer: ArrayBuffer | null;
  previewGroup: string;
  result: ProcessResult | null;
  generated: GeneratedFile[];
  generating: boolean;
  progressDone: number;
  progressTotal: number;
  progressLabel: string;
  checklist: Record<string, boolean>;
}

const CHECKLIST_ITEMS = [
  { id: "count", label: "輸出文件數量符合分組人數" },
  { id: "belong", label: "每位對象的紀錄歸屬正確" },
  { id: "sort", label: "日期排序與紀錄次數正確" },
  { id: "source", label: "原始資料未被修改或覆蓋" },
  { id: "format", label: "Word 文件格式符合實際需求" },
];

const state: AppState = {
  step: 1,
  workbook: null,
  sheetName: "",
  error: "",
  notice: "",
  rules: null,
  settings: {
    title: "學生輔導紀錄",
    subtitle: "個別輔導彙整",
    schoolHeader: "示範國中輔導室",
    footerNote: "本文件依原始輔導紀錄自動彙整，請承辦教師核對後歸檔。",
    font: "微軟正黑體",
    layout: "table",
  },
  templateMode: "builtin",
  customTemplateName: "",
  customTemplateBuffer: null,
  previewGroup: "",
  result: null,
  generated: [],
  generating: false,
  progressDone: 0,
  progressTotal: 0,
  progressLabel: "",
  checklist: {},
};

function currentSheet(): ParsedSheet | null {
  if (!state.workbook) return null;
  return (
    state.workbook.sheets.find((sheet) => sheet.name === state.sheetName) ??
    pickDefaultSheet(state.workbook)
  );
}

function recompute(): void {
  const sheet = currentSheet();
  if (!sheet || !state.rules) {
    state.result = null;
    return;
  }
  state.result = processRows(sheet.rows, sheet.headers, state.rules);
  if (
    state.previewGroup &&
    !state.result.groups.some((group) => group.key === state.previewGroup)
  ) {
    state.previewGroup = state.result.groups[0]?.key ?? "";
  }
  if (!state.previewGroup) {
    state.previewGroup = state.result.groups[0]?.key ?? "";
  }
}

function applySheet(sheet: ParsedSheet): void {
  state.sheetName = sheet.name;
  const groupBy = suggestGroupColumn(sheet.headers);
  const sortBy = suggestSortColumn(sheet.headers);
  state.rules = defaultRules(sheet.headers, groupBy, sortBy);
  state.generated = [];
  state.checklist = {};
  recompute();
}

async function loadFile(file: File): Promise<void> {
  state.error = "";
  state.notice = "";
  if (!isAcceptedSpreadsheet(file.name)) {
    state.error = "請上傳 .xlsx、.xls 或 .csv 檔案。";
    render();
    return;
  }
  try {
    const buffer = await file.arrayBuffer();
    const workbook = parseWorkbookBuffer(buffer, file.name);
    const sheet = pickDefaultSheet(workbook);
    if (!sheet || sheet.headers.length === 0) {
      throw new Error("找不到可讀取的欄位標題，請確認第一列為欄名。");
    }
    state.workbook = workbook;
    applySheet(sheet);
    state.notice = `已載入「${file.name}」，原始檔案僅在本機讀取，不會被修改。`;
    render();
  } catch (error) {
    state.error = error instanceof Error ? error.message : "檔案讀取失敗。";
    render();
  }
}

function loadSample(): void {
  const workbook = createSampleWorkbook();
  const sheet = pickDefaultSheet(workbook);
  if (!sheet) return;
  state.workbook = workbook;
  applySheet(sheet);
  state.error = "";
  state.notice =
    "已載入虛構範例資料。其中含缺少日期與空白內容，方便練習異常檢查；不含真實學生資訊。";
  render();
}

function setStep(step: number): void {
  if (step > 1 && !currentSheet()) {
    state.error = "請先上傳資料或載入虛構範例。";
    render();
    return;
  }
  if (step >= 3) recompute();
  if (step >= 3 && state.rules && state.rules.includeColumns.length === 0) {
    state.error = "請至少保留一個欄位，文件才會包含原始紀錄內容。";
    render();
    return;
  }
  state.step = step;
  state.error = "";
  render();
}

function reportText(): string {
  const sheet = currentSheet();
  if (!sheet || !state.rules || !state.result || !state.workbook) return "";
  return buildReportText({
    fileName: state.workbook.fileName,
    sheetName: sheet.name,
    rules: state.rules,
    result: state.result,
  });
}

async function exportAll(): Promise<void> {
  const sheet = currentSheet();
  if (!sheet || !state.rules || !state.result) return;
  if (state.templateMode === "custom" && !state.customTemplateBuffer) {
    state.error = "請先上傳自訂 Word 範本，或改用內建專業範本。";
    render();
    return;
  }
  state.generating = true;
  state.error = "";
  state.progressDone = 0;
  state.progressTotal = state.result.groups.length;
  render();
  try {
    const files = await generateAllDocx({
      groups: state.result.groups,
      columns: state.rules.includeColumns,
      settings: state.settings,
      generatedAt: state.result.generatedAt,
      mode: state.templateMode,
      customTemplate: state.customTemplateBuffer,
      onProgress: (done, total, current) => {
        state.progressDone = done;
        state.progressTotal = total;
        state.progressLabel = current;
        const bar = document.querySelector<HTMLElement>("[data-progress-bar]");
        const label = document.querySelector<HTMLElement>("[data-progress-label]");
        if (bar) bar.style.width = `${total ? Math.round((done / total) * 100) : 0}%`;
        if (label) label.textContent = `正在產出 ${done} / ${total}：${current}`;
      },
    });
    state.generated = files;
    const zip = await packZip({ files, reportText: reportText() });
    downloadBlob(zip, "批次文件產出.zip");
    state.notice = `已產出 ${files.length} 份 Word 文件，並下載 ZIP（含處理結果與異常報告）。`;
  } catch (error) {
    state.error =
      error instanceof Error
        ? `產出失敗：${error.message}`
        : "產出失敗，請檢查範本標記是否完整。";
  } finally {
    state.generating = false;
    render();
  }
}

async function downloadOne(groupKey: string): Promise<void> {
  if (!state.rules || !state.result) return;
  const existing = state.generated.find((file) => file.groupKey === groupKey);
  if (existing) {
    downloadBlob(existing.blob, existing.filename);
    return;
  }
  const group = state.result.groups.find((item) => item.key === groupKey);
  if (!group) return;
  try {
    const file = await generateGroupDocx({
      group,
      columns: state.rules.includeColumns,
      settings: state.settings,
      generatedAt: state.result.generatedAt,
      mode: state.templateMode,
      customTemplate: state.customTemplateBuffer,
    });
    downloadBlob(file.blob, file.filename);
  } catch (error) {
    state.error = error instanceof Error ? error.message : "單份文件產出失敗。";
    render();
  }
}

function renderStepper(): string {
  const labels = [
    ["1", "上傳資料", "讀取 Excel／CSV"],
    ["2", "設定規則", "分組、排序、檔名"],
    ["3", "範本預覽", "Word 版面與分組"],
    ["4", "檢查產出", "異常報告與下載"],
  ];
  return `<div class="stepper">${labels
    .map(([num, title, desc], index) => {
      const step = index + 1;
      const cls = [
        "step-pill",
        state.step === step ? "active" : "",
        state.step > step ? "done" : "",
      ]
        .filter(Boolean)
        .join(" ");
      return `<button class="${cls}" data-action="goto" data-step="${step}" type="button"><strong>${num}. ${title}</strong><span>${desc}</span></button>`;
    })
    .join("")}</div>`;
}

function renderPreviewTable(sheet: ParsedSheet): string {
  const rows = sheet.rows.slice(0, 80);
  return `<div class="table-wrap"><table class="data"><thead><tr><th>Excel 列</th>${sheet.headers
    .map((header) => `<th>${escapeHtml(header)}</th>`)
    .join("")}</tr></thead><tbody>${rows
    .map(
      (row) =>
        `<tr><td>${row.excelRow}</td>${sheet.headers
          .map((header) => `<td class="wrap">${escapeHtml(row.values[header] ?? "")}</td>`)
          .join("")}</tr>`,
    )
    .join("")}</tbody></table></div>${
    sheet.rows.length > 80
      ? `<p class="hint">預覽僅顯示前 80 列，實際處理會包含全部 ${sheet.rows.length} 列。</p>`
      : ""
  }`;
}

function renderStep1(): string {
  const sheet = currentSheet();
  const sheets = state.workbook?.sheets ?? [];
  return `
    <section class="panel">
      <h2>步驟一：上傳資料</h2>
      <p class="lead">請使用結構化的 Excel 或 CSV。系統只在瀏覽器讀取檔案，不會上傳，也不會改寫原始檔。</p>
      <div class="grid-2">
        <div>
          <div class="dropzone" data-dropzone>
            <p><strong>拖放檔案到這裡</strong></p>
            <p class="hint">支援 .xlsx、.xls、.csv</p>
            <div class="actions" style="justify-content:center;margin-top:12px;">
              <label class="btn primary">選擇檔案<input class="hidden" type="file" accept=".xlsx,.xls,.csv" data-file-input /></label>
              <button class="btn" type="button" data-action="sample">載入虛構範例資料</button>
              <button class="btn" type="button" data-action="download-sample">下載範例 Excel (.xlsx)</button>
            </div>
          </div>
          ${
            sheets.length > 1
              ? `<div class="field" style="margin-top:14px;"><label for="sheet-select">選擇工作表</label><select id="sheet-select" data-sheet-select>${sheets
                  .map(
                    (item) =>
                      `<option value="${escapeHtml(item.name)}" ${
                        item.name === state.sheetName ? "selected" : ""
                      }>${escapeHtml(item.name)}（${item.rows.length} 列）</option>`,
                  )
                  .join("")}</select></div>`
              : ""
          }
        </div>
        <div>
          <p class="section-label">隱私與練習建議</p>
          <p class="hint">輔導紀錄屬高度敏感資料。請先用虛構範例熟悉流程，正式資料請只在符合校方規範的本機環境處理。</p>
          <div class="alert ok">🔒 純本機處理・資料不上傳。關閉分頁後，記憶體中的資料即會清除。</div>
        </div>
      </div>
      ${
        sheet
          ? `<div class="stats">
              <span class="stat">檔案：${escapeHtml(state.workbook?.fileName ?? "")}</span>
              <span class="stat">工作表：${escapeHtml(sheet.name)}</span>
              <span class="stat">資料列：${sheet.rows.length}</span>
              <span class="stat">欄位數：${sheet.headers.length}</span>
            </div>
            <div class="chip-row">${sheet.headers
              .map((header) => `<span class="stat">${escapeHtml(header)}</span>`)
              .join("")}</div>
            ${renderPreviewTable(sheet)}`
          : `<p class="hint">尚未載入資料。可先按「載入虛構範例資料」走完整流程。</p>`
      }
    </section>
  `;
}

function renderStep2(): string {
  const sheet = currentSheet();
  const rules = state.rules;
  if (!sheet || !rules) return renderStep1();
  const previews = previewFilenames(
    rules.filenamePattern,
    state.result?.groups.map((group) => group.key) ?? [],
  );
  return `
    <section class="panel">
      <h2>步驟二：設定處理規則</h2>
      <p class="lead">先把平常腦中的整理方式寫成規則。之後只要 Excel 欄位相同，就能重複使用。</p>
      <p class="section-label">情境快速套用</p>
      <div class="preset-row" style="margin-bottom:16px;">
        ${TEACHER_PRESETS.map(
          (preset) =>
            `<button class="btn" type="button" data-action="preset" data-preset="${preset.id}">${escapeHtml(preset.label)}</button>`,
        ).join("")}
      </div>
      <div class="grid-2">
        <div>
          <div class="field">
            <label for="group-by">分組欄位</label>
            <select id="group-by" data-rule="groupBy">${sheet.headers
              .map(
                (header) =>
                  `<option value="${escapeHtml(header)}" ${header === rules.groupBy ? "selected" : ""}>${escapeHtml(header)}</option>`,
              )
              .join("")}</select>
          </div>
          <div class="field">
            <label for="sort-by">排序欄位</label>
            <select id="sort-by" data-rule="sortBy">${sheet.headers
              .map(
                (header) =>
                  `<option value="${escapeHtml(header)}" ${header === rules.sortBy ? "selected" : ""}>${escapeHtml(header)}</option>`,
              )
              .join("")}</select>
          </div>
          <div class="field">
            <label for="sort-dir">排序方向</label>
            <select id="sort-dir" data-rule="sortDir">
              <option value="asc" ${rules.sortDir === "asc" ? "selected" : ""}>由早至晚／由小至大</option>
              <option value="desc" ${rules.sortDir === "desc" ? "selected" : ""}>由晚至早／由大至小</option>
            </select>
            <p class="hint">可辨識西元日期、民國年（如 115/03/12、115.03.12）與 Excel 日期序號。</p>
          </div>
          <div class="field">
            <label for="filename-pattern">輸出檔名規則</label>
            <input id="filename-pattern" data-rule="filenamePattern" value="${escapeHtml(rules.filenamePattern)}" />
            <p class="hint">可用標記：{分組值}。系統會自動清除不合法的檔名字元。</p>
            <p class="hint" data-filename-preview>預覽：${
              previews.length
                ? previews.map((name) => escapeHtml(name)).join("、")
                : "載入資料後會顯示前三個檔名"
            }</p>
          </div>
        </div>
        <div>
          <p class="section-label">保留欄位（預設全選，完整保留原始內容）</p>
          <div class="check-grid">
            ${sheet.headers
              .map(
                (header) => `<label class="check-item"><input type="checkbox" data-column="${escapeHtml(header)}" ${
                  rules.includeColumns.includes(header) ? "checked" : ""
                } />${escapeHtml(header)}</label>`,
              )
              .join("")}
          </div>
        </div>
      </div>
    </section>
  `;
}

function renderDocPreview(): string {
  const group = state.result?.groups.find((item) => item.key === state.previewGroup);
  const rules = state.rules;
  if (!group || !rules) return `<p class="hint">尚無可預覽的分組。</p>`;
  const columns = rules.includeColumns;
  const records =
    state.settings.layout === "cards"
      ? group.rows
          .map(
            (row, index) => `<article class="record-card"><strong>第 ${index + 1} 筆</strong>${columns
              .map(
                (column) =>
                  `<div><span class="hint">${escapeHtml(column)}：</span>${escapeHtml(row.values[column] || "（空白）")}</div>`,
              )
              .join("")}</article>`,
          )
          .join("")
      : `<div class="table-wrap preview-records"><table class="data"><thead><tr><th>序</th>${columns
          .map((column) => `<th>${escapeHtml(column)}</th>`)
          .join("")}</tr></thead><tbody>${group.rows
          .map(
            (row, index) =>
              `<tr><td data-label="序">${index + 1}</td>${columns
                .map(
                  (column) =>
                    `<td class="wrap" data-label="${escapeHtml(column)}">${escapeHtml(row.values[column] ?? "")}</td>`,
                )
                .join("")}</tr>`,
          )
          .join("")}</tbody></table></div>`;

  return `
    <div class="doc-preview" style="font-family:${
      state.settings.font === "標楷體" ? '"DFKai-SB","BiauKai","KaiTi",serif' : "inherit"
    }">
      <p class="hint" style="text-align:center;">${escapeHtml(state.settings.schoolHeader)}</p>
      <h3>${escapeHtml(state.settings.title)}</h3>
      <h4>${escapeHtml(state.settings.subtitle)}</h4>
      <table class="summary-box">
        <tr><th>分組對象</th><td>${escapeHtml(group.key)}</td></tr>
        <tr><th>紀錄總筆數</th><td>${group.count} 筆</td></tr>
        <tr><th>日期區間</th><td>${escapeHtml(group.dateRange)}</td></tr>
        <tr><th>檔案產出日期</th><td>${escapeHtml(state.result?.generatedAt ?? "")}</td></tr>
      </table>
      <p class="section-label">紀錄明細</p>
      ${records}
      <p class="hint" style="text-align:center;margin-top:16px;">${escapeHtml(state.settings.footerNote)}</p>
    </div>
  `;
}

function renderStep3(): string {
  const sheet = currentSheet();
  if (!sheet || !state.rules || !state.result) return renderStep1();
  const placeholders = placeholderCheatSheet(sheet.headers);
  return `
    <section class="panel">
      <h2>步驟三：選擇 Word 範本與即時預覽</h2>
      <p class="lead">可使用內建專業範本，或上傳自己在 Word 調整過的 .docx 範本。</p>
      <div class="mode-toggle">
        <button class="btn ${state.templateMode === "builtin" ? "primary" : ""}" type="button" data-action="mode" data-mode="builtin">內建專業範本</button>
        <button class="btn ${state.templateMode === "custom" ? "primary" : ""}" type="button" data-action="mode" data-mode="custom">自訂 Word 範本</button>
      </div>
      ${
        state.templateMode === "builtin"
          ? `<div class="grid-2">
              <div class="field"><label>文件標題</label><input data-setting="title" value="${escapeHtml(state.settings.title)}" /></div>
              <div class="field"><label>副標題</label><input data-setting="subtitle" value="${escapeHtml(state.settings.subtitle)}" /></div>
              <div class="field"><label>學校／單位頁首</label><input data-setting="schoolHeader" value="${escapeHtml(state.settings.schoolHeader)}" /></div>
              <div class="field"><label>頁尾說明</label><input data-setting="footerNote" value="${escapeHtml(state.settings.footerNote)}" /></div>
              <div class="field"><label>中文字型</label><select data-setting="font">
                <option value="微軟正黑體" ${state.settings.font === "微軟正黑體" ? "selected" : ""}>微軟正黑體</option>
                <option value="標楷體" ${state.settings.font === "標楷體" ? "selected" : ""}>標楷體</option>
              </select></div>
              <div class="field"><label>版面樣式</label><select data-setting="layout">
                <option value="table" ${state.settings.layout === "table" ? "selected" : ""}>表格條列式</option>
                <option value="cards" ${state.settings.layout === "cards" ? "selected" : ""}>卡片詳述式</option>
              </select></div>
            </div>`
          : `<div class="grid-2">
              <div>
                <div class="field">
                  <label>上傳自訂 .docx 範本</label>
                  <input type="file" accept=".docx" data-template-input />
                  <p class="hint">${
                    state.customTemplateName
                      ? `已載入：${escapeHtml(state.customTemplateName)}`
                      : "範本需包含 {分組值}、{總次數}、{#紀錄}…{/紀錄} 等標記。"
                  }</p>
                </div>
                <button class="btn" type="button" data-action="download-template">下載標準自訂範本 (.docx)</button>
              </div>
              <div>
                <p class="section-label">標記速查（可一鍵複製）</p>
                <div class="placeholder-list">
                  ${placeholders
                    .map(
                      (item) =>
                        `<div class="placeholder-item"><span>${escapeHtml(item)}</span><button class="btn" type="button" data-action="copy" data-copy="${escapeHtml(item)}">複製</button></div>`,
                    )
                    .join("")}
                </div>
              </div>
            </div>`
      }
      <h3 style="margin-top:22px;">即時分組預覽</h3>
      <div class="preview-layout">
        <div class="group-list">
          ${state.result.groups
            .map(
              (group) =>
                `<button class="group-item ${group.key === state.previewGroup ? "active" : ""}" type="button" data-action="preview-group" data-group="${escapeHtml(group.key)}"><strong>${escapeHtml(group.key)}</strong><div class="hint">${group.count} 筆・${escapeHtml(group.dateRange)}</div></button>`,
            )
            .join("")}
        </div>
        <div>${renderDocPreview()}</div>
      </div>
    </section>
  `;
}

function renderStep4(): string {
  if (!state.rules || !state.result) return renderStep1();
  const result = state.result;
  const percent = state.progressTotal
    ? Math.round((state.progressDone / state.progressTotal) * 100)
    : 0;
  return `
    <section class="panel">
      <h2>步驟四：異常檢查與批次產出</h2>
      <p class="lead">批次處理能減少重複操作，但同樣的錯誤也可能被大量複製。請先看異常報告，再下載文件。</p>
      <div class="stats">
        <span class="stat">原始列數：${result.totalSourceRows}</span>
        <span class="stat">輸出文件：${result.groups.length}</span>
        <span class="stat">異常筆數：${result.anomalies.length}</span>
        <span class="stat">略過列數：${result.skippedRows.length}</span>
      </div>
      <div class="field">
        <label>缺少分組值的資料列</label>
        <select data-rule="missingGroupMode">
          <option value="skip" ${state.rules.missingGroupMode === "skip" ? "selected" : ""}>略過，不產出文件</option>
          <option value="ungrouped" ${state.rules.missingGroupMode === "ungrouped" ? "selected" : ""}>歸入「未分組」</option>
        </select>
      </div>
      ${
        result.anomalies.length
          ? `<div class="alert warn">發現 ${result.anomalies.length} 筆需留意的資料。系統仍會保留原始內容，請教師人工確認。</div>
             <div class="anomaly-list">${result.anomalies
               .map(
                 (anomaly) =>
                   `<div class="anomaly-item"><strong>${escapeHtml(ANOMALY_LABELS[anomaly.kind])}</strong>　第 ${anomaly.excelRow} 列<br />${escapeHtml(anomaly.message)}</div>`,
               )
               .join("")}</div>`
          : `<div class="alert ok">未發現缺漏分組、日期異常、空白內容或完全重複列。</div>`
      }
      <div class="row-actions" style="margin:14px 0;">
        <button class="btn" type="button" data-action="download-report-txt">下載處理報告 (.txt)</button>
        <button class="btn" type="button" data-action="download-report-csv">下載異常報告 (.csv)</button>
      </div>
      <div class="progress"><span data-progress-bar style="width:${percent}%"></span></div>
      <p class="hint" data-progress-label>${
        state.generating
          ? `正在產出 ${state.progressDone} / ${state.progressTotal}：${escapeHtml(state.progressLabel)}`
          : "準備完成後即可批次下載。"
      }</p>
      <div class="row-actions">
        <button class="btn primary" type="button" data-action="export-all" ${state.generating ? "disabled" : ""}>下載全部檔案 (.zip)</button>
      </div>
      <h3 style="margin-top:22px;">個別下載</h3>
      <div class="file-list">
        ${result.groups
          .map(
            (group) =>
              `<div class="file-row"><div><strong>${escapeHtml(group.filename)}</strong><div class="hint">${escapeHtml(group.key)}・${group.count} 筆・${escapeHtml(group.dateRange)}</div></div><button class="btn" type="button" data-action="download-one" data-group="${escapeHtml(group.key)}">下載 .docx</button></div>`,
          )
          .join("")}
      </div>
      <h3 style="margin-top:22px;">成果核對清單</h3>
      <div class="check-grid">
        ${CHECKLIST_ITEMS.map(
          (item) =>
            `<label class="verify-item"><input type="checkbox" data-check="${item.id}" ${
              state.checklist[item.id] ? "checked" : ""
            } />${escapeHtml(item.label)}</label>`,
        ).join("")}
      </div>
    </section>
  `;
}

function render(): void {
  const root = document.querySelector("#app");
  if (!root) return;
  const stepView =
    state.step === 1
      ? renderStep1()
      : state.step === 2
        ? renderStep2()
        : state.step === 3
          ? renderStep3()
          : renderStep4();

  root.innerHTML = `
    <div class="shell">
      <header class="topbar">
        <div class="brand">
          <h1>Excel 批次轉 Word 文件生成系統</h1>
          <p>一份結構化資料，產出每位對象獨立的 Word 文件。一次建立規則，多次重複使用。</p>
        </div>
        <div class="privacy">🔒 純本機處理・資料不上傳</div>
      </header>
      ${renderStepper()}
      ${state.error ? `<div class="alert error">${escapeHtml(state.error)}</div>` : ""}
      ${state.notice ? `<div class="alert ok">${escapeHtml(state.notice)}</div>` : ""}
      ${stepView}
      <div class="footer-nav">
        <button class="btn" type="button" data-action="prev" ${state.step === 1 ? "disabled" : ""}>上一步</button>
        <button class="btn primary" type="button" data-action="next" ${state.step === 4 ? "disabled" : ""}>下一步</button>
      </div>
      <footer class="site-footer">原創：萬城多學</footer>
    </div>
  `;
  bindEvents();
}

function bindEvents(): void {
  document.querySelectorAll<HTMLElement>("[data-action]").forEach((el) => {
    el.addEventListener("click", () => {
      void handleAction(el);
    });
  });

  const fileInput = document.querySelector<HTMLInputElement>("[data-file-input]");
  fileInput?.addEventListener("change", () => {
    const file = fileInput.files?.[0];
    if (file) void loadFile(file);
  });

  const dropzone = document.querySelector<HTMLElement>("[data-dropzone]");
  if (dropzone) {
    dropzone.addEventListener("dragover", (event) => {
      event.preventDefault();
      dropzone.classList.add("dragover");
    });
    dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
    dropzone.addEventListener("drop", (event) => {
      event.preventDefault();
      dropzone.classList.remove("dragover");
      const file = event.dataTransfer?.files?.[0];
      if (file) void loadFile(file);
    });
  }

  document.querySelector<HTMLSelectElement>("[data-sheet-select]")?.addEventListener("change", (event) => {
    const name = (event.target as HTMLSelectElement).value;
    const sheet = state.workbook?.sheets.find((item) => item.name === name);
    if (sheet) {
      applySheet(sheet);
      render();
    }
  });

  document.querySelectorAll<HTMLSelectElement | HTMLInputElement>("[data-rule]").forEach((el) => {
    el.addEventListener("change", () => updateRule(el));
    if (el instanceof HTMLInputElement) {
      el.addEventListener("input", () => updateRule(el, false));
    }
  });

  document.querySelectorAll<HTMLInputElement>("[data-column]").forEach((el) => {
    el.addEventListener("change", () => {
      if (!state.rules) return;
      const column = el.dataset.column ?? "";
      if (el.checked) {
        if (!state.rules.includeColumns.includes(column)) {
          state.rules.includeColumns.push(column);
        }
      } else {
        state.rules.includeColumns = state.rules.includeColumns.filter((item) => item !== column);
      }
      state.generated = [];
      recompute();
    });
  });

  document.querySelectorAll<HTMLInputElement | HTMLSelectElement>("[data-setting]").forEach((el) => {
    const apply = () => {
      const key = el.dataset.setting as keyof DocumentSettings;
      if (key === "font") state.settings.font = el.value as ChineseFont;
      else if (key === "layout") state.settings.layout = el.value as LayoutStyle;
      else state.settings[key] = el.value;
      state.generated = [];
      if (el.tagName === "SELECT") render();
    };
    el.addEventListener("change", apply);
    if (el instanceof HTMLInputElement) el.addEventListener("input", apply);
  });

  document.querySelector<HTMLInputElement>("[data-template-input]")?.addEventListener("change", async (event) => {
    const file = (event.target as HTMLInputElement).files?.[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".docx")) {
      state.error = "請上傳 .docx 範本。";
      render();
      return;
    }
    state.customTemplateBuffer = await file.arrayBuffer();
    state.customTemplateName = file.name;
    state.generated = [];
    state.notice = `已載入自訂範本「${file.name}」。`;
    render();
  });

  document.querySelectorAll<HTMLInputElement>("[data-check]").forEach((el) => {
    el.addEventListener("change", () => {
      state.checklist[el.dataset.check ?? ""] = el.checked;
    });
  });
}

function updateRule(
  el: HTMLSelectElement | HTMLInputElement,
  rerender = true,
): void {
  if (!state.rules) return;
  const key = el.dataset.rule as keyof ProcessRules;
  if (key === "sortDir") state.rules.sortDir = el.value as SortDirection;
  else if (key === "missingGroupMode") state.rules.missingGroupMode = el.value as MissingGroupMode;
  else if (key === "includeColumns") return;
  else state.rules[key] = el.value as never;
  state.generated = [];
  recompute();
  if (rerender) render();
  else if (key === "filenamePattern") {
    const hint = document.querySelector<HTMLElement>("[data-filename-preview]");
    if (hint) {
      const previews = previewFilenames(
        state.rules.filenamePattern,
        state.result?.groups.map((group) => group.key) ?? [],
      );
      hint.textContent = previews.length
        ? `預覽：${previews.join("、")}`
        : "載入資料後會顯示前三個檔名";
    }
  }
}

async function handleAction(el: HTMLElement): Promise<void> {
  const action = el.dataset.action;
  if (action === "goto") setStep(Number(el.dataset.step));
  if (action === "prev") setStep(Math.max(1, state.step - 1));
  if (action === "next") setStep(Math.min(4, state.step + 1));
  if (action === "sample") loadSample();
  if (action === "download-sample") {
    downloadBlob(createSampleXlsxBlob(), "虛構範例_學生輔導紀錄.xlsx");
  }
  if (action === "preset") {
    const preset = TEACHER_PRESETS.find((item) => item.id === el.dataset.preset);
    if (!preset || !state.rules) return;
    state.settings.title = preset.title;
    state.settings.subtitle = preset.subtitle;
    state.settings.footerNote = preset.footerNote;
    state.rules.filenamePattern = preset.filenamePattern;
    state.generated = [];
    recompute();
    render();
  }
  if (action === "mode") {
    state.templateMode = (el.dataset.mode as TemplateMode) ?? "builtin";
    state.generated = [];
    render();
  }
  if (action === "preview-group") {
    state.previewGroup = el.dataset.group ?? "";
    render();
  }
  if (action === "copy") {
    const ok = await copyText(el.dataset.copy ?? "");
    state.notice = ok ? `已複製 ${el.dataset.copy}` : "複製失敗，請手動選取標記。";
    render();
  }
  if (action === "download-template") {
    const sheet = currentSheet();
    if (!sheet) return;
    const blob = await generateStandardTemplateDocx({
      columns: sheet.headers,
      settings: state.settings,
    });
    downloadBlob(blob, "標準自訂範本.docx");
  }
  if (action === "download-report-txt") {
    downloadBlob(reportTextBlob(reportText()), "處理結果與異常報告.txt");
  }
  if (action === "download-report-csv" && state.result && state.rules && state.workbook) {
    const sheet = currentSheet();
    if (!sheet) return;
    downloadBlob(
      reportCsvBlob(
        buildReportCsv({
          fileName: state.workbook.fileName,
          sheetName: sheet.name,
          rules: state.rules,
          result: state.result,
        }),
      ),
      "異常資料報告.csv",
    );
  }
  if (action === "export-all") await exportAll();
  if (action === "download-one") await downloadOne(el.dataset.group ?? "");
}

render();
