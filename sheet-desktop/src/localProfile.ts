export const PROFILE_STORAGE_KEY = "sheetdesk.profile.v1";
export const MAX_DISPLAY_NAME_LENGTH = 60;

export type LocalProfile = {
  displayName: string;
};

export const DEFAULT_PROFILE: LocalProfile = {
  displayName: "",
};

export type ProfileStorage = {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
};

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function resolveStorage(storage?: ProfileStorage | null): ProfileStorage | null {
  if (storage !== undefined) return storage;
  try {
    return typeof localStorage !== "undefined" ? localStorage : null;
  } catch {
    return null;
  }
}

export function normalizeProfile(raw: unknown): LocalProfile {
  if (!isRecord(raw)) return { ...DEFAULT_PROFILE };
  const displayName =
    typeof raw.displayName === "string"
      ? raw.displayName.trim().slice(0, MAX_DISPLAY_NAME_LENGTH)
      : "";
  return { displayName };
}

export function loadProfile(storage?: ProfileStorage | null): LocalProfile {
  const store = resolveStorage(storage);
  if (!store) return { ...DEFAULT_PROFILE };
  try {
    const raw = store.getItem(PROFILE_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_PROFILE };
    return normalizeProfile(JSON.parse(raw));
  } catch {
    return { ...DEFAULT_PROFILE };
  }
}

export function saveProfile(profile: LocalProfile, storage?: ProfileStorage | null): boolean {
  const store = resolveStorage(storage);
  if (!store) return false;
  try {
    store.setItem(PROFILE_STORAGE_KEY, JSON.stringify(normalizeProfile(profile)));
    return true;
  } catch {
    return false;
  }
}

export function profileInitials(displayName: string): string {
  const parts = (displayName || "").trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return "SD";
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return `${parts[0][0]}${parts[parts.length - 1][0]}`.toUpperCase();
}

export function greetingForHour(hour: number, displayName = ""): string {
  const numericHour = Number.isFinite(hour) ? Math.trunc(hour) : 9;
  const normalizedHour = ((numericHour % 24) + 24) % 24;
  const salutation =
    normalizedHour >= 5 && normalizedHour < 12
      ? "Good morning"
      : normalizedHour >= 12 && normalizedHour < 18
        ? "Good afternoon"
        : "Good evening";
  const name = (displayName || "").trim();
  return name ? `${salutation}, ${name}` : salutation;
}

export function greetingForDate(date: Date, displayName = ""): string {
  const hour = date instanceof Date && !Number.isNaN(date.getTime()) ? date.getHours() : 9;
  return greetingForHour(hour, displayName);
}
