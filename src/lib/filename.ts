const INVALID_FS_CHARS = /[<>:"/\\|?*\u0000-\u001f]/g;

export function sanitizeFilenamePart(value: string): string {
  const cleaned = value
    .replace(INVALID_FS_CHARS, "_")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "");
  return cleaned || "未命名";
}

export function ensureDocxExtension(name: string): string {
  return name.toLowerCase().endsWith(".docx") ? name : `${name}.docx`;
}

export function applyFilenamePattern(pattern: string, groupValue: string): string {
  const safeGroup = sanitizeFilenamePart(groupValue);
  const filled = (pattern || "{分組值}.docx")
    .replaceAll("{分組值}", safeGroup)
    .replaceAll("{group}", safeGroup);
  const sanitized = sanitizeFilenamePart(filled.replace(/\.docx$/i, ""));
  return ensureDocxExtension(sanitized);
}

export function uniqueFilenames(names: string[]): string[] {
  const used = new Map<string, number>();
  return names.map((name) => {
    const key = name.toLowerCase();
    const count = used.get(key) ?? 0;
    used.set(key, count + 1);
    if (count === 0) return name;
    const base = name.replace(/\.docx$/i, "");
    return `${base}_${count + 1}.docx`;
  });
}

export function previewFilenames(
  pattern: string,
  groupKeys: string[],
  limit = 3,
): string[] {
  return uniqueFilenames(groupKeys.map((key) => applyFilenamePattern(pattern, key))).slice(
    0,
    limit,
  );
}
