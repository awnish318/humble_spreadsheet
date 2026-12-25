export type FileMetadata = {
  exists: boolean;
  isFile: boolean;
  sizeBytes: number | null;
  modifiedMs: number | null;
};

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function optionalNonNegativeNumber(value: unknown): number | null {
  return typeof value === "number" && Number.isFinite(value) && value >= 0 ? Math.trunc(value) : null;
}

export function normalizeFileMetadata(raw: unknown): FileMetadata | null {
  if (!isRecord(raw)) return null;
  if (typeof raw.exists !== "boolean") return null;
  const isFile = typeof raw.isFile === "boolean" ? raw.isFile : false;
  return {
    exists: raw.exists,
    isFile,
    sizeBytes: raw.exists && isFile ? optionalNonNegativeNumber(raw.sizeBytes) : null,
    modifiedMs: raw.exists && isFile ? optionalNonNegativeNumber(raw.modifiedMs) : null,
  };
}

export function formatFileSize(bytes: number | null | undefined): string {
  if (typeof bytes !== "number" || !Number.isFinite(bytes) || bytes < 0) return "Unknown size";
  if (bytes < 1024) return `${Math.trunc(bytes)} B`;
  const units = ["KB", "MB", "GB", "TB"];
  let value = bytes / 1024;
  let unitIndex = 0;
  while (value >= 1024 && unitIndex < units.length - 1) {
    value /= 1024;
    unitIndex += 1;
  }
  const rounded = value >= 100 ? value.toFixed(0) : value >= 10 ? value.toFixed(1) : value.toFixed(2);
  const trimmed = rounded.replace(/\.0+$/, "").replace(/(\.\d*?)0+$/, "$1");
  return `${trimmed} ${units[unitIndex]}`;
}

export function formatFullTimestamp(timestamp: number | null | undefined): string {
  if (typeof timestamp !== "number" || !Number.isFinite(timestamp) || timestamp <= 0) {
    return "Unknown time";
  }
  const date = new Date(timestamp);
  if (Number.isNaN(date.getTime())) return "Unknown time";
  const month = MONTHS[date.getMonth()] || "";
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  return `${month} ${date.getDate()}, ${date.getFullYear()} at ${hours}:${minutes}`;
}

/**
 * Friendly relative timestamp used by Recent files and file info. Timestamps
 * of zero (legacy recent entries) render as "Earlier".
 */
export function formatFriendlyTimestamp(timestamp: number, now = Date.now()): string {
  if (typeof timestamp !== "number" || !Number.isFinite(timestamp) || timestamp <= 0) {
    return "Earlier";
  }
  const date = new Date(timestamp);
  if (Number.isNaN(date.getTime())) return "Earlier";
  const current = new Date(Number.isFinite(now) ? now : Date.now());
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  const time = `${hours}:${minutes}`;
  const sameDay = (a: Date, b: Date) =>
    a.getFullYear() === b.getFullYear() &&
    a.getMonth() === b.getMonth() &&
    a.getDate() === b.getDate();
  if (sameDay(date, current)) return `Today, ${time}`;
  const yesterday = new Date(current.getFullYear(), current.getMonth(), current.getDate() - 1);
  if (sameDay(date, yesterday)) return `Yesterday, ${time}`;
  const month = MONTHS[date.getMonth()] || "";
  if (date.getFullYear() === current.getFullYear()) {
    return `${month} ${date.getDate()}, ${time}`;
  }
  return `${month} ${date.getDate()}, ${date.getFullYear()}`;
}
