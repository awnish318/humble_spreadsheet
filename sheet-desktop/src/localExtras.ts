// Pure helpers for local-only Excel-like extras: sensitivity tags, AutoSave
// preference persistence, workbook-wide search, and current-region detection.
// Kept dependency-free so the React UI and Node tests can import it directly.

export const SENSITIVITY_STORAGE_KEY = "sheetdesk.sensitivity.v1";
export const AUTOSAVE_STORAGE_KEY = "sheetdesk.autoSave.v1";

export const SENSITIVITY_LEVELS = [
  "General",
  "Public",
  "Internal",
  "Confidential",
  "Restricted",
] as const;

export type SensitivityLevel = (typeof SENSITIVITY_LEVELS)[number];

export type SensitivityState = {
  level: SensitivityLevel;
  note: string;
};

export const DEFAULT_SENSITIVITY: SensitivityState = {
  level: "Internal",
  note: "",
};

export const MAX_SENSITIVITY_NOTE_LENGTH = 240;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function normalizeLevel(value: unknown): SensitivityLevel {
  if (typeof value !== "string") return DEFAULT_SENSITIVITY.level;
  const match = SENSITIVITY_LEVELS.find((level) => level.toLowerCase() === value.trim().toLowerCase());
  return match ?? DEFAULT_SENSITIVITY.level;
}

export function normalizeSensitivity(raw: unknown): SensitivityState {
  if (typeof raw === "string") {
    return { level: normalizeLevel(raw), note: "" };
  }
  if (!isRecord(raw)) return { ...DEFAULT_SENSITIVITY };
  return {
    level: normalizeLevel(raw.level),
    note: typeof raw.note === "string" ? raw.note.trim().slice(0, MAX_SENSITIVITY_NOTE_LENGTH) : "",
  };
}

export function parseSensitivity(raw: string | null | undefined): SensitivityState {
  if (!raw) return { ...DEFAULT_SENSITIVITY };
  try {
    return normalizeSensitivity(JSON.parse(raw));
  } catch {
    return normalizeSensitivity(raw);
  }
}

export function serializeSensitivity(state: SensitivityState): string {
  const normalized = normalizeSensitivity(state);
  return JSON.stringify(normalized);
}

export function parseAutoSave(raw: string | null | undefined): boolean {
  if (!raw) return false;
  const value = raw.trim().toLowerCase();
  if (value === "on" || value === "true" || value === "1") return true;
  try {
    const parsed = JSON.parse(raw);
    return parsed === true || parsed === "on" || (isRecord(parsed) && parsed.enabled === true);
  } catch {
    return false;
  }
}

export function serializeAutoSave(enabled: boolean): string {
  return enabled ? "on" : "off";
}

export type SimpleCellRect = { r1: number; c1: number; r2: number; c2: number };

export function cellIsNonEmpty(value: unknown): boolean {
  if (value === null || value === undefined) return false;
  if (typeof value === "string") return value.trim() !== "";
  return true;
}

export function cellValueAt(
  rows: unknown[][],
  edits: Record<string, unknown>,
  row: number,
  col: number,
): unknown {
  const key = `${row}_${col}`;
  return key in edits ? edits[key] : rows[row]?.[col];
}

/**
 * Returns Excel's "current region" around the given cell: the contiguous
 * rectangle of non-empty rows and columns containing it. A blank starting
 * cell yields a single-cell rectangle.
 */
export function detectCurrentRegion(
  rows: unknown[][],
  edits: Record<string, unknown>,
  row: number,
  col: number,
  maxRows?: number,
  maxCols?: number,
): SimpleCellRect {
  const editCoords = Object.keys(edits).map((key) => {
    const sep = key.indexOf("_");
    if (sep < 0) return { row: 0, col: 0 };
    return { row: Number(key.slice(0, sep)) || 0, col: Number(key.slice(sep + 1)) || 0 };
  });
  const editRows = editCoords.reduce((m, p) => Math.max(m, p.row + 1), 0);
  const editCols = editCoords.reduce((m, p) => Math.max(m, p.col + 1), 0);
  const rowLen = rows.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0);
  const boundRows = Math.max(1, maxRows ?? Math.max(rows.length, editRows, row + 1));
  const boundCols = Math.max(1, maxCols ?? Math.max(rowLen, editCols, col + 1));
  const startRow = Math.max(0, Math.min(boundRows - 1, row));
  const startCol = Math.max(0, Math.min(boundCols - 1, col));
  const rect: SimpleCellRect = { r1: startRow, c1: startCol, r2: startRow, c2: startCol };
  if (!cellIsNonEmpty(cellValueAt(rows, edits, startRow, startCol))) return rect;

  const rowHas = (r: number) => {
    for (let c = rect.c1; c <= rect.c2; c++) {
      if (cellIsNonEmpty(cellValueAt(rows, edits, r, c))) return true;
    }
    return false;
  };
  const colHas = (c: number) => {
    for (let r = rect.r1; r <= rect.r2; r++) {
      if (cellIsNonEmpty(cellValueAt(rows, edits, r, c))) return true;
    }
    return false;
  };

  let changed = true;
  let guard = 0;
  while (changed && guard++ < 64) {
    changed = false;
    while (rect.r1 > 0 && rowHas(rect.r1 - 1)) { rect.r1--; changed = true; }
    while (rect.r2 < boundRows - 1 && rowHas(rect.r2 + 1)) { rect.r2++; changed = true; }
    while (rect.c1 > 0 && colHas(rect.c1 - 1)) { rect.c1--; changed = true; }
    while (rect.c2 < boundCols - 1 && colHas(rect.c2 + 1)) { rect.c2++; changed = true; }
  }
  return rect;
}

export type SearchableSheet = {
  name: string;
  rows: unknown[][];
  columns?: Array<{ name?: string } | string>;
  edits: Record<string, unknown>;
  formulas?: Record<string, string>;
};

export type WorkbookSearchMatch = {
  sheetIdx: number;
  row: number;
  col: number;
};

function sheetBounds(sheet: SearchableSheet): { maxRow: number; maxCol: number } {
  let maxRow = Array.isArray(sheet.rows) ? sheet.rows.length : 0;
  let maxCol = 0;
  for (const row of sheet.rows || []) if (Array.isArray(row)) maxCol = Math.max(maxCol, row.length);
  maxCol = Math.max(maxCol, sheet.columns?.length ?? 0);
  for (const key of Object.keys(sheet.edits || {})) {
    const sep = key.indexOf("_");
    if (sep < 0) continue;
    const r = Number(key.slice(0, sep));
    const c = Number(key.slice(sep + 1));
    if (Number.isInteger(r) && r >= 0) maxRow = Math.max(maxRow, r + 1);
    if (Number.isInteger(c) && c >= 0) maxCol = Math.max(maxCol, c + 1);
  }
  return { maxRow, maxCol };
}

function cellSearchText(sheet: SearchableSheet, row: number, col: number): { text: string; formula: string } {
  const key = `${row}_${col}`;
  const raw = key in sheet.edits ? sheet.edits[key] : sheet.rows[row]?.[col];
  const formula = sheet.formulas?.[key];
  return {
    text: raw === null || raw === undefined ? "" : String(raw),
    formula: formula ? String(formula) : "",
  };
}

/**
 * Finds the next cell whose displayed value or formula contains the query,
 * scanning forward from just after (startRow, startCol) on the starting sheet
 * and wrapping around through the remaining sheets.
 */
export function findNextWorkbookMatch(
  sheets: SearchableSheet[],
  query: string,
  startSheetIdx = 0,
  startRow = 0,
  startCol = 0,
): WorkbookSearchMatch | null {
  const needle = query.trim().toLowerCase();
  if (!needle || sheets.length === 0) return null;
  const start = ((startSheetIdx % sheets.length) + sheets.length) % sheets.length;
  const startSheet = sheets[start];
  if (!startSheet) return null;
  const startBounds = sheetBounds(startSheet);
  const startTotal = startBounds.maxRow * startBounds.maxCol;
  const startPos = startBounds.maxRow <= 0 || startBounds.maxCol <= 0
    ? 0
    : startRow < 0 || startCol < 0
      ? 0
      : Math.max(0, Math.min(startTotal, startRow * startBounds.maxCol + startCol + 1));
  const scanRange = (sheet: SearchableSheet, sheetIdx: number, from: number, to: number): WorkbookSearchMatch | null => {
    const { maxCol } = sheetBounds(sheet);
    for (let idx = from; idx < to; idx++) {
      const row = Math.floor(idx / maxCol);
      const col = idx % maxCol;
      const { text, formula } = cellSearchText(sheet, row, col);
      if (text.toLowerCase().includes(needle) || formula.toLowerCase().includes(needle)) {
        return { sheetIdx, row, col };
      }
    }
    return null;
  };
  // Scan forward from the starting cell, through later sheets, then wrap to the
  // start sheet's beginning (including the starting cell only after a full pass).
  for (let offset = 0; offset < sheets.length; offset++) {
    const sheetIdx = (start + offset) % sheets.length;
    const sheet = sheets[sheetIdx];
    if (!sheet) continue;
    const { maxRow, maxCol } = sheetBounds(sheet);
    const total = maxRow * maxCol;
    if (total <= 0) continue;
    const from = offset === 0 ? startPos : 0;
    const hit = scanRange(sheet, sheetIdx, from, total);
    if (hit) return hit;
  }
  return scanRange(startSheet, start, 0, Math.min(startPos, startTotal));
}
