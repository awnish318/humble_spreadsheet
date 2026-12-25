import { formatFriendlyTimestamp } from "./fileDetails.ts";

export const RECENT_FILES_STORAGE_KEY = "sheetdesk.recentFiles";
export const MAX_RECENT_FILES = 12;

export type RecentFileKind = "workbook" | "dataset";

export type RecentFileEntry = {
  path: string;
  lastOpenedAt: number;
  kind: RecentFileKind;
  favorite?: boolean;
};

export type RecentStorage = {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
};

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function resolveStorage(storage?: RecentStorage | null): RecentStorage | null {
  if (storage !== undefined) return storage;
  try {
    return typeof localStorage !== "undefined" ? localStorage : null;
  } catch {
    return null;
  }
}

export function fileKindFromPath(path: string): RecentFileKind {
  const lower = path.trim().toLowerCase();
  if (/\.(parquet|arrow|feather)$/.test(lower)) return "dataset";
  return "workbook";
}

export function fileNameFromPath(path: string): string {
  const trimmed = path.trim();
  if (!trimmed) return "Untitled";
  const parts = trimmed.split(/[/\\]/);
  return parts[parts.length - 1] || trimmed;
}

export function normalizeRecentFileList(raw: unknown): RecentFileEntry[] {
  if (!Array.isArray(raw)) return [];
  const seen = new Set<string>();
  const entries: RecentFileEntry[] = [];
  for (const item of raw) {
    let path = "";
    let lastOpenedAt = 0;
    let kind: RecentFileKind | null = null;
    let favorite = false;
    if (typeof item === "string") {
      path = item.trim();
    } else if (isRecord(item)) {
      if (typeof item.path === "string") path = item.path.trim();
      if (typeof item.lastOpenedAt === "number" && Number.isFinite(item.lastOpenedAt) && item.lastOpenedAt > 0) {
        lastOpenedAt = Math.trunc(item.lastOpenedAt);
      }
      if (item.kind === "workbook" || item.kind === "dataset") kind = item.kind;
      if (item.favorite === true) favorite = true;
    }
    if (!path || seen.has(path)) continue;
    seen.add(path);
    const entry: RecentFileEntry = {
      path,
      lastOpenedAt,
      kind: kind ?? fileKindFromPath(path),
    };
    if (favorite) entry.favorite = true;
    entries.push(entry);
  }
  return entries
    .map((entry, index) => ({ entry, index }))
    .sort((a, b) => b.entry.lastOpenedAt - a.entry.lastOpenedAt || a.index - b.index)
    .slice(0, MAX_RECENT_FILES)
    .map((item) => item.entry);
}

export function parseRecentFiles(raw: string | null | undefined): RecentFileEntry[] {
  if (typeof raw !== "string" || raw.trim() === "") return [];
  try {
    return normalizeRecentFileList(JSON.parse(raw));
  } catch {
    return [];
  }
}

export function loadRecentFiles(storage?: RecentStorage | null): RecentFileEntry[] {
  const store = resolveStorage(storage);
  if (!store) return [];
  try {
    return parseRecentFiles(store.getItem(RECENT_FILES_STORAGE_KEY));
  } catch {
    return [];
  }
}

export function saveRecentFiles(entries: RecentFileEntry[], storage?: RecentStorage | null): boolean {
  const store = resolveStorage(storage);
  if (!store) return false;
  try {
    store.setItem(RECENT_FILES_STORAGE_KEY, JSON.stringify(normalizeRecentFileList(entries)));
    return true;
  } catch {
    return false;
  }
}

export function addRecentFile(
  entries: RecentFileEntry[],
  path: string,
  openedAt = Date.now(),
  kind?: RecentFileKind,
): RecentFileEntry[] {
  const trimmed = typeof path === "string" ? path.trim() : "";
  if (!trimmed) return entries.slice(0, MAX_RECENT_FILES);
  const timestamp =
    typeof openedAt === "number" && Number.isFinite(openedAt) && openedAt > 0 ? Math.trunc(openedAt) : Date.now();
  const entry: RecentFileEntry = {
    path: trimmed,
    lastOpenedAt: timestamp,
    kind: kind ?? fileKindFromPath(trimmed),
  };
  const existing = entries.find((item) => item.path === trimmed);
  if (existing?.favorite) entry.favorite = true;
  return [entry, ...entries.filter((item) => item.path !== trimmed)]
    .sort((a, b) => b.lastOpenedAt - a.lastOpenedAt)
    .slice(0, MAX_RECENT_FILES);
}

export function removeRecentFile(entries: RecentFileEntry[], path: string): RecentFileEntry[] {
  const trimmed = typeof path === "string" ? path.trim() : "";
  return entries.filter((entry) => entry.path !== trimmed);
}

export function setFavoriteRecentFile(
  entries: RecentFileEntry[],
  path: string,
  favorite: boolean,
): RecentFileEntry[] {
  const trimmed = typeof path === "string" ? path.trim() : "";
  return entries.map((entry) => {
    if (entry.path !== trimmed) return entry;
    if (favorite) return entry.favorite ? entry : { ...entry, favorite: true };
    if (!entry.favorite) return entry;
    return { path: entry.path, lastOpenedAt: entry.lastOpenedAt, kind: entry.kind };
  });
}

export function toggleFavoriteRecentFile(entries: RecentFileEntry[], path: string): RecentFileEntry[] {
  const trimmed = typeof path === "string" ? path.trim() : "";
  const current = entries.find((entry) => entry.path === trimmed);
  if (!current) return entries.slice();
  return setFavoriteRecentFile(entries, trimmed, !current.favorite);
}

export function filterFavoriteFiles(entries: RecentFileEntry[], query: string): RecentFileEntry[] {
  return filterRecentFiles(
    entries.filter((entry) => entry.favorite === true),
    query,
  );
}

export function filterRecentFiles(entries: RecentFileEntry[], query: string): RecentFileEntry[] {
  const needle = (query || "").trim().toLowerCase();
  if (!needle) return entries.slice();
  return entries.filter((entry) => {
    const path = entry.path.toLowerCase();
    const name = fileNameFromPath(entry.path).toLowerCase();
    return path.includes(needle) || name.includes(needle) || entry.kind.includes(needle);
  });
}

export function formatRecentFileOpened(entry: RecentFileEntry, now = Date.now()): string {
  if (!entry.lastOpenedAt) return "Earlier";
  return formatFriendlyTimestamp(entry.lastOpenedAt, now);
}
