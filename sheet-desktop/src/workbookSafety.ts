export type SaveCompatibilitySheet = {
  name?: string;
  charts?: unknown[];
  images?: unknown[];
};

export type SaveCompatibilityWarningInput = {
  sourcePath?: string | null;
  targetPath: string;
  sourceWarnings?: unknown;
  sheets?: SaveCompatibilitySheet[];
  activeSheetName?: string | null;
};

function fileExtension(path: string | null | undefined): string {
  if (typeof path !== "string") return "";
  const trimmed = path.trim();
  const slash = Math.max(trimmed.lastIndexOf("/"), trimmed.lastIndexOf("\\"));
  const base = slash >= 0 ? trimmed.slice(slash + 1) : trimmed;
  const dot = base.lastIndexOf(".");
  if (dot <= 0 || dot === base.length - 1) return "";
  return base.slice(dot + 1).toLowerCase();
}

function sanitizeWarning(warning: string): string {
  const cleaned = warning
    .replace(/[\u0000-\u001f\u007f]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (cleaned.length <= 500) return cleaned;
  return `${cleaned.slice(0, 497)}...`;
}

/** Returns clean, de-duplicated, display-ready warnings from any untrusted value. */
export function normalizeCompatibilityWarnings(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const seen = new Set<string>();
  const warnings: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const cleaned = sanitizeWarning(item);
    if (!cleaned) continue;
    const key = cleaned.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    warnings.push(cleaned);
  }
  return warnings;
}

/**
 * Builds the warnings shown before writing a workbook. Backend warnings about
 * unsupported source-file parts are combined with warnings for the chosen
 * output format and for in-session visuals the writer cannot persist.
 */
export function getSaveCompatibilityWarnings(input: SaveCompatibilityWarningInput): string[] {
  const warnings = normalizeCompatibilityWarnings(input.sourceWarnings);
  const seen = new Set(warnings.map((warning) => warning.toLowerCase()));
  const add = (warning: string) => {
    const cleaned = sanitizeWarning(warning);
    if (!cleaned) return;
    const key = cleaned.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    warnings.push(cleaned);
  };
  const mentions = (pattern: RegExp) => warnings.some((warning) => pattern.test(warning));

  const sourceExt = fileExtension(input.sourcePath);
  const targetExt = fileExtension(input.targetPath);
  const sheets = Array.isArray(input.sheets) ? input.sheets : [];
  const sheetCount = sheets.length;
  const activeName = (input.activeSheetName || "").trim();

  if (targetExt !== "xlsx" && targetExt !== "csv") {
    add(`Saving to "${input.targetPath}" uses an unsupported workbook format; choose .xlsx or .csv.`);
    return warnings;
  }

  if (sourceExt === "xlsm") {
    if (targetExt === "xlsx") {
      if (!mentions(/without macros|\.xlsm.*\.xlsx/i)) {
        add("This macro-enabled workbook (.xlsm) will be saved as .xlsx without macros.");
      }
    } else if (!mentions(/macro/i)) {
      add("VBA macros from the .xlsm workbook will not be preserved.");
    }
  }

  if (targetExt === "csv") {
    const activeLabel = activeName ? ` ("${activeName}")` : "";
    let message = `CSV saves plain values only from the active sheet${activeLabel}; formulas, styles, merged cells, notes, validations, conditional formatting, charts, and images will be lost.`;
    if (sheetCount > 1) {
      message += ` The other ${sheetCount - 1} sheet${sheetCount - 1 === 1 ? "" : "s"} will be omitted.`;
    }
    add(message);
    return warnings;
  }

  if (sourceExt === "xls" && !mentions(/legacy \.xls|\.xls files/i)) {
    add("Legacy .xls content will be saved as .xlsx; some legacy formatting or features may not be preserved.");
  }
  if (sourceExt === "ods" && !mentions(/opendocument|\.ods/i)) {
    add("OpenDocument (.ods) content will be saved as .xlsx; ODF-specific formatting may not be preserved.");
  }

  const hasCharts = sheets.some((sheet) => Array.isArray(sheet?.charts) && sheet.charts.length > 0);
  const hasImages = sheets.some((sheet) => Array.isArray(sheet?.images) && sheet.images.length > 0);
  if (hasCharts && !mentions(/chart/i)) {
    add("Charts in the in-session workbook are not written to .xlsx and will be lost on save.");
  }
  if (hasImages && !mentions(/image|media/i)) {
    add("Images in the in-session workbook are not written to .xlsx and will be lost on save.");
  }

  return warnings;
}
