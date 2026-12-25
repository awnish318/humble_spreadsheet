export const RECOVERY_DRAFT_VERSION = 1 as const;

export type RecoveryNamedRange = {
  name: string;
  refersTo: string;
};

export type RecoveryDraft<Sheet = unknown> = {
  version: typeof RECOVERY_DRAFT_VERSION;
  savedAt: number;
  workbookPath: string | null;
  activeSheetIdx: number;
  sheets: Sheet[];
  namedRanges: RecoveryNamedRange[];
  sourceCompatibilityWarnings?: string[];
};

export type BuildRecoveryDraftInput<Sheet = unknown> = {
  sheets: Sheet[];
  activeSheetIdx: number;
  workbookPath: string | null;
  namedRanges?: RecoveryNamedRange[];
  sourceCompatibilityWarnings?: string[];
  savedAt?: number;
};

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

export function clampActiveSheetIndex(index: number, sheetCount: number): number {
  if (!Number.isFinite(index) || sheetCount <= 0) return 0;
  return Math.max(0, Math.min(sheetCount - 1, Math.trunc(index)));
}

function normalizeNamedRanges(raw: unknown): RecoveryNamedRange[] {
  if (!Array.isArray(raw)) return [];
  const ranges: RecoveryNamedRange[] = [];
  for (const item of raw) {
    if (!isRecord(item)) continue;
    if (typeof item.name !== "string" || typeof item.refersTo !== "string") continue;
    const name = item.name.trim();
    const refersTo = item.refersTo.trim();
    if (!name || !refersTo) continue;
    ranges.push({ name, refersTo });
  }
  return ranges;
}

function normalizeWarnings(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const seen = new Set<string>();
  const warnings: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const cleaned = item.replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/\s+/g, " ").trim();
    if (!cleaned) continue;
    const key = cleaned.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    warnings.push(cleaned);
  }
  return warnings;
}

export function buildRecoveryDraft<Sheet = unknown>(
  input: BuildRecoveryDraftInput<Sheet>,
): RecoveryDraft<Sheet> {
  const sheets = Array.isArray(input.sheets) ? input.sheets.slice() : [];
  const savedAt =
    typeof input.savedAt === "number" && Number.isFinite(input.savedAt) && input.savedAt >= 0
      ? input.savedAt
      : Date.now();
  const workbookPath =
    typeof input.workbookPath === "string" && input.workbookPath.trim() !== ""
      ? input.workbookPath
      : null;
  const draft: RecoveryDraft<Sheet> = {
    version: RECOVERY_DRAFT_VERSION,
    savedAt,
    workbookPath,
    activeSheetIdx: clampActiveSheetIndex(input.activeSheetIdx, sheets.length),
    sheets,
    namedRanges: normalizeNamedRanges(input.namedRanges),
  };
  const warnings = normalizeWarnings(input.sourceCompatibilityWarnings);
  if (warnings.length > 0) draft.sourceCompatibilityWarnings = warnings;
  return draft;
}

export function serializeRecoveryDraft<Sheet = unknown>(draft: RecoveryDraft<Sheet>): string {
  return JSON.stringify(draft);
}

/**
 * Parses a recovery draft, rejecting corrupt/incompatible payloads and
 * clamping the active sheet index to a valid sheet. Returns null when the
 * draft should not be offered for recovery.
 */
export function parseRecoveryDraft<Sheet = unknown>(
  raw: string | null | undefined,
): RecoveryDraft<Sheet> | null {
  if (typeof raw !== "string" || raw.trim() === "") return null;
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch {
    return null;
  }
  if (!isRecord(parsed)) return null;
  if (parsed.version !== RECOVERY_DRAFT_VERSION) return null;
  if (typeof parsed.savedAt !== "number" || !Number.isFinite(parsed.savedAt) || parsed.savedAt < 0) {
    return null;
  }
  if (parsed.workbookPath !== null && typeof parsed.workbookPath !== "string") return null;
  if (typeof parsed.activeSheetIdx !== "number" || !Number.isFinite(parsed.activeSheetIdx)) {
    return null;
  }
  if (!Array.isArray(parsed.sheets) || parsed.sheets.length === 0) return null;

  const sheets: Sheet[] = [];
  for (const item of parsed.sheets) {
    if (!isRecord(item)) return null;
    if (typeof item.name !== "string" || item.name.trim() === "") return null;
    if (!isRecord(item.data)) return null;
    sheets.push(item as Sheet);
  }

  const workbookPath =
    typeof parsed.workbookPath === "string" && parsed.workbookPath.trim() !== ""
      ? parsed.workbookPath
      : null;
  const draft: RecoveryDraft<Sheet> = {
    version: RECOVERY_DRAFT_VERSION,
    savedAt: parsed.savedAt,
    workbookPath,
    activeSheetIdx: clampActiveSheetIndex(parsed.activeSheetIdx, sheets.length),
    sheets,
    namedRanges: normalizeNamedRanges(parsed.namedRanges),
  };
  const warnings = normalizeWarnings(parsed.sourceCompatibilityWarnings);
  if (warnings.length > 0) draft.sourceCompatibilityWarnings = warnings;
  return draft;
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

export function formatRecoveryTime(savedAt: number): string {
  if (typeof savedAt !== "number" || !Number.isFinite(savedAt) || savedAt < 0) return "unknown time";
  const date = new Date(savedAt);
  if (Number.isNaN(date.getTime())) return "unknown time";
  const month = MONTHS[date.getMonth()] || "";
  const day = date.getDate();
  const year = date.getFullYear();
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  return `${month} ${day}, ${year} at ${hours}:${minutes}`;
}
