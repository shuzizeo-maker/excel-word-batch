import JSZip from "jszip";
import { generateBuiltinDocx } from "./docx-builtin";
import { buildTemplateData, renderCustomTemplate } from "./docx-template";
import type {
  DocumentSettings,
  GeneratedFile,
  GroupBundle,
  TemplateMode,
} from "./types";

export async function generateGroupDocx(options: {
  group: GroupBundle;
  columns: string[];
  settings: DocumentSettings;
  generatedAt: string;
  mode: TemplateMode;
  customTemplate?: ArrayBuffer | null;
}): Promise<GeneratedFile> {
  const { group, columns, settings, generatedAt, mode, customTemplate } = options;
  let blob: Blob;
  if (mode === "custom") {
    if (!customTemplate) {
      throw new Error("尚未上傳自訂 Word 範本。");
    }
    blob = renderCustomTemplate(
      customTemplate,
      buildTemplateData({ group, columns, settings, generatedAt }),
    );
  } else {
    blob = await generateBuiltinDocx({ group, columns, settings, generatedAt });
  }
  return {
    groupKey: group.key,
    filename: group.filename,
    blob,
    count: group.count,
  };
}

export async function generateAllDocx(options: {
  groups: GroupBundle[];
  columns: string[];
  settings: DocumentSettings;
  generatedAt: string;
  mode: TemplateMode;
  customTemplate?: ArrayBuffer | null;
  onProgress?: (done: number, total: number, current: string) => void;
}): Promise<GeneratedFile[]> {
  const files: GeneratedFile[] = [];
  const total = options.groups.length;
  for (let i = 0; i < options.groups.length; i += 1) {
    const group = options.groups[i];
    options.onProgress?.(i, total, group.key);
    const file = await generateGroupDocx({
      group,
      columns: options.columns,
      settings: options.settings,
      generatedAt: options.generatedAt,
      mode: options.mode,
      customTemplate: options.customTemplate,
    });
    files.push(file);
    options.onProgress?.(i + 1, total, group.key);
    await new Promise((resolve) => setTimeout(resolve, 0));
  }
  return files;
}

export async function packZip(options: {
  files: GeneratedFile[];
  reportText: string;
}): Promise<Blob> {
  const zip = new JSZip();
  for (const file of options.files) {
    zip.file(file.filename, file.blob);
  }
  zip.file("處理結果與異常報告.txt", options.reportText);
  return zip.generateAsync({
    type: "blob",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

export async function inspectDocxXml(buffer: ArrayBuffer): Promise<{
  hasContentTypes: boolean;
  hasDocument: boolean;
  documentXml: string;
}> {
  const zip = await JSZip.loadAsync(buffer);
  const documentFile = zip.file("word/document.xml");
  const typesFile = zip.file("[Content_Types].xml");
  const documentXml = documentFile ? await documentFile.async("string") : "";
  return {
    hasContentTypes: Boolean(typesFile),
    hasDocument: Boolean(documentFile),
    documentXml,
  };
}
