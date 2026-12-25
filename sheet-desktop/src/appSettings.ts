export const APP_SETTINGS_STORAGE_KEY = "sheetdesk.settings.v1";

export const THEME_NAMES = ["green", "blue", "slate", "rose", "dark"] as const;
export type ThemeName = (typeof THEME_NAMES)[number];

export type DefaultSaveFormat = "xlsx" | "csv";

export type AppSettings = {
  themeName: ThemeName;
  zoom: number;
  showGridlines: boolean;
  showLetters: boolean;
  bandedRows: boolean;
  showFormulas: boolean;
  defaultSaveFormat: DefaultSaveFormat;
};

export const DEFAULT_APP_SETTINGS: AppSettings = {
  themeName: "green",
  zoom: 100,
  showGridlines: true,
  showLetters: true,
  bandedRows: false,
  showFormulas: false,
  defaultSaveFormat: "xlsx",
};

export type SettingsStorage = {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
};

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function resolveStorage(storage?: SettingsStorage | null): SettingsStorage | null {
  if (storage !== undefined) return storage;
  try {
    return typeof localStorage !== "undefined" ? localStorage : null;
  } catch {
    return null;
  }
}

function applySettings(base: AppSettings, raw: unknown): AppSettings {
  const source = isRecord(raw) ? raw : {};
  const themeName =
    typeof source.themeName === "string" && (THEME_NAMES as readonly string[]).includes(source.themeName)
      ? (source.themeName as ThemeName)
      : base.themeName;
  const zoom =
    typeof source.zoom === "number" && Number.isFinite(source.zoom)
      ? Math.max(50, Math.min(200, Math.round(source.zoom)))
      : base.zoom;
  const defaultSaveFormat: DefaultSaveFormat =
    source.defaultSaveFormat === "csv" || source.defaultSaveFormat === "xlsx"
      ? source.defaultSaveFormat
      : base.defaultSaveFormat;
  return {
    themeName,
    zoom,
    showGridlines:
      typeof source.showGridlines === "boolean" ? source.showGridlines : base.showGridlines,
    showLetters:
      typeof source.showLetters === "boolean" ? source.showLetters : base.showLetters,
    bandedRows: typeof source.bandedRows === "boolean" ? source.bandedRows : base.bandedRows,
    showFormulas:
      typeof source.showFormulas === "boolean" ? source.showFormulas : base.showFormulas,
    defaultSaveFormat,
  };
}

export function normalizeAppSettings(raw: unknown): AppSettings {
  return applySettings(DEFAULT_APP_SETTINGS, raw);
}

export function loadAppSettings(storage?: SettingsStorage | null): AppSettings {
  const store = resolveStorage(storage);
  if (!store) return { ...DEFAULT_APP_SETTINGS };
  try {
    const raw = store.getItem(APP_SETTINGS_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_APP_SETTINGS };
    return normalizeAppSettings(JSON.parse(raw));
  } catch {
    return { ...DEFAULT_APP_SETTINGS };
  }
}

export function saveAppSettings(
  settings: Partial<AppSettings>,
  storage?: SettingsStorage | null,
): boolean {
  const store = resolveStorage(storage);
  if (!store) return false;
  try {
    const next = applySettings(loadAppSettings(store), settings);
    store.setItem(APP_SETTINGS_STORAGE_KEY, JSON.stringify(next));
    return true;
  } catch {
    return false;
  }
}
