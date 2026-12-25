import test from "node:test";
import assert from "node:assert/strict";
import {
  APP_SETTINGS_STORAGE_KEY,
  DEFAULT_APP_SETTINGS,
  loadAppSettings,
  normalizeAppSettings,
  saveAppSettings,
} from "../src/appSettings.ts";

function makeStorage(initial = {}) {
  const data = new Map(Object.entries(initial));
  return {
    data,
    getItem(key) {
      return data.has(key) ? data.get(key) : null;
    },
    setItem(key, value) {
      data.set(key, String(value));
    },
  };
}

test("defaults are portable and valid", () => {
  assert.deepEqual(DEFAULT_APP_SETTINGS, {
    themeName: "green",
    zoom: 100,
    showGridlines: true,
    showLetters: true,
    bandedRows: false,
    showFormulas: false,
    defaultSaveFormat: "xlsx",
  });
});

test("normalizeAppSettings rejects bad values and clamps zoom", () => {
  assert.deepEqual(normalizeAppSettings(null), DEFAULT_APP_SETTINGS);
  assert.deepEqual(
    normalizeAppSettings({
      themeName: "neon",
      zoom: 999,
      showGridlines: "yes",
      showLetters: false,
      bandedRows: 1,
      showFormulas: "yes",
      defaultSaveFormat: "pdf",
    }),
    {
      themeName: "green",
      zoom: 200,
      showGridlines: true,
      showLetters: false,
      bandedRows: false,
      showFormulas: false,
      defaultSaveFormat: "xlsx",
    },
  );
  assert.equal(normalizeAppSettings({ zoom: 12.4 }).zoom, 50);
  assert.equal(normalizeAppSettings({ zoom: 125.6 }).zoom, 126);
  assert.equal(normalizeAppSettings({ themeName: "dark" }).themeName, "dark");
  assert.equal(normalizeAppSettings({ showFormulas: true }).showFormulas, true);
  assert.equal(normalizeAppSettings({ defaultSaveFormat: "csv" }).defaultSaveFormat, "csv");
});

test("loadAppSettings tolerates missing, corrupt and failing storage", () => {
  const empty = makeStorage();
  assert.deepEqual(loadAppSettings(empty), DEFAULT_APP_SETTINGS);

  const corrupt = makeStorage({ [APP_SETTINGS_STORAGE_KEY]: "{bad json" });
  assert.deepEqual(loadAppSettings(corrupt), DEFAULT_APP_SETTINGS);

  const throwing = {
    getItem() {
      throw new Error("blocked");
    },
    setItem() {
      throw new Error("blocked");
    },
  };
  assert.deepEqual(loadAppSettings(throwing), DEFAULT_APP_SETTINGS);
  assert.equal(saveAppSettings({ themeName: "rose" }, throwing), false);
  assert.deepEqual(loadAppSettings(null), DEFAULT_APP_SETTINGS);
  assert.equal(saveAppSettings({ themeName: "rose" }, null), false);
});

test("saveAppSettings writes and merges with stored settings", () => {
  const storage = makeStorage();
  assert.equal(
    saveAppSettings(
      {
        themeName: "blue",
        zoom: 140,
        showGridlines: false,
        showLetters: false,
        bandedRows: true,
        showFormulas: true,
        defaultSaveFormat: "csv",
      },
      storage,
    ),
    true,
  );
  const stored = JSON.parse(storage.data.get(APP_SETTINGS_STORAGE_KEY));
  assert.deepEqual(stored, {
    themeName: "blue",
    zoom: 140,
    showGridlines: false,
    showLetters: false,
    bandedRows: true,
    showFormulas: true,
    defaultSaveFormat: "csv",
  });
  assert.deepEqual(loadAppSettings(storage), stored);

  saveAppSettings({ zoom: 80 }, storage);
  assert.equal(loadAppSettings(storage).zoom, 80);
  assert.equal(loadAppSettings(storage).themeName, "blue");
  assert.equal(loadAppSettings(storage).bandedRows, true);
  assert.equal(loadAppSettings(storage).defaultSaveFormat, "csv");
});
