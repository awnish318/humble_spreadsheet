import test from "node:test";
import assert from "node:assert/strict";
import {
  MAX_RECENT_FILES,
  RECENT_FILES_STORAGE_KEY,
  addRecentFile,
  fileNameFromPath,
  filterFavoriteFiles,
  fileKindFromPath,
  filterRecentFiles,
  formatRecentFileOpened,
  loadRecentFiles,
  normalizeRecentFileList,
  parseRecentFiles,
  removeRecentFile,
  saveRecentFiles,
  setFavoriteRecentFile,
  toggleFavoriteRecentFile,
} from "../src/recentFiles.ts";
import {
  formatFileSize,
  formatFriendlyTimestamp,
  formatFullTimestamp,
  normalizeFileMetadata,
} from "../src/fileDetails.ts";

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

test("file kind and display name helpers", () => {
  assert.equal(fileKindFromPath("/tmp/data.parquet"), "dataset");
  assert.equal(fileKindFromPath("C:\\data\\FILE.ARROW"), "dataset");
  assert.equal(fileKindFromPath("data.feather"), "dataset");
  assert.equal(fileKindFromPath("book.xlsx"), "workbook");
  assert.equal(fileKindFromPath("data.csv"), "workbook");
  assert.equal(fileNameFromPath("/a/b/report.xlsx"), "report.xlsx");
  assert.equal(fileNameFromPath("C:\\a\\b\\report.csv"), "report.csv");
  assert.equal(fileNameFromPath("   "), "Untitled");
});

test("legacy string arrays migrate, dedupe, and cap at max entries", () => {
  const raw = JSON.stringify([
    "/tmp/a.xlsx",
    "/tmp/b.parquet",
    "/tmp/a.xlsx",
    { path: " /tmp/c.csv ", lastOpenedAt: 1234, kind: "dataset" },
    { path: "", lastOpenedAt: 9999 },
    { path: "/tmp/bad.xlsx", lastOpenedAt: "bad", kind: "weird" },
  ]);
  const entries = parseRecentFiles(raw);
  assert.deepEqual(entries, [
    { path: "/tmp/c.csv", lastOpenedAt: 1234, kind: "dataset" },
    { path: "/tmp/a.xlsx", lastOpenedAt: 0, kind: "workbook" },
    { path: "/tmp/b.parquet", lastOpenedAt: 0, kind: "dataset" },
    { path: "/tmp/bad.xlsx", lastOpenedAt: 0, kind: "workbook" },
  ]);

  const many = Array.from({ length: 20 }, (_, i) => `/tmp/f${i}.xlsx`);
  assert.equal(normalizeRecentFileList(many).length, MAX_RECENT_FILES);
  assert.equal(parseRecentFiles("{bad").length, 0);
  assert.equal(parseRecentFiles(null).length, 0);
  assert.deepEqual(normalizeRecentFileList("not-an-array"), []);
});

test("recent add/reorder/remove/filter behavior", () => {
  let entries = [];
  entries = addRecentFile(entries, "/tmp/a.xlsx", 100, "workbook");
  entries = addRecentFile(entries, "/tmp/b.parquet", 200, "dataset");
  entries = addRecentFile(entries, "/tmp/a.xlsx", 300, "workbook");
  assert.deepEqual(entries.map((e) => e.path), ["/tmp/a.xlsx", "/tmp/b.parquet"]);
  assert.equal(entries[0].lastOpenedAt, 300);
  assert.equal(addRecentFile(entries, "  ").length, 2);

  assert.deepEqual(removeRecentFile(entries, "/tmp/b.parquet").map((e) => e.path), ["/tmp/a.xlsx"]);
  assert.deepEqual(filterRecentFiles(entries, "PARQUET").map((e) => e.path), ["/tmp/b.parquet"]);
  assert.deepEqual(filterRecentFiles(entries, "dataset").map((e) => e.path), ["/tmp/b.parquet"]);
  assert.deepEqual(filterRecentFiles(entries, "a.xlsx").map((e) => e.path), ["/tmp/a.xlsx"]);
  assert.equal(filterRecentFiles(entries, "").length, 2);
});

test("recent storage loads and saves safely", () => {
  const storage = makeStorage();
  assert.deepEqual(loadRecentFiles(storage), []);
  const entries = addRecentFile([], "/tmp/report.xlsx", 5000);
  assert.equal(saveRecentFiles(entries, storage), true);
  assert.deepEqual(loadRecentFiles(storage), entries);
  assert.ok(storage.data.get(RECENT_FILES_STORAGE_KEY).includes("report.xlsx"));

  const throwing = {
    getItem() {
      throw new Error("blocked");
    },
    setItem() {
      throw new Error("blocked");
    },
  };
  assert.deepEqual(loadRecentFiles(throwing), []);
  assert.equal(saveRecentFiles(entries, throwing), false);
  assert.deepEqual(loadRecentFiles(null), []);
  assert.equal(saveRecentFiles(entries, null), false);
});

test("favorites normalize, persist, preserve on reopen, and filter safely", () => {
  const parsed = parseRecentFiles(
    JSON.stringify([
      { path: "/tmp/fav.xlsx", lastOpenedAt: 500, kind: "workbook", favorite: true },
      { path: "/tmp/plain.csv", lastOpenedAt: 400, kind: "workbook", favorite: false },
      { path: "/tmp/weird.xlsx", lastOpenedAt: 300, favorite: "yes" },
    ]),
  );
  assert.deepEqual(parsed, [
    { path: "/tmp/fav.xlsx", lastOpenedAt: 500, kind: "workbook", favorite: true },
    { path: "/tmp/plain.csv", lastOpenedAt: 400, kind: "workbook" },
    { path: "/tmp/weird.xlsx", lastOpenedAt: 300, kind: "workbook" },
  ]);

  const storage = makeStorage();
  assert.equal(saveRecentFiles(parsed, storage), true);
  assert.deepEqual(loadRecentFiles(storage), parsed);

  let entries = parsed;
  entries = toggleFavoriteRecentFile(entries, "/tmp/plain.csv");
  assert.equal(entries.find((e) => e.path === "/tmp/plain.csv").favorite, true);
  assert.equal(toggleFavoriteRecentFile(entries, "missing").length, entries.length);

  entries = addRecentFile(entries, "/tmp/fav.xlsx", 900, "workbook");
  assert.equal(entries.find((e) => e.path === "/tmp/fav.xlsx").favorite, true);

  assert.deepEqual(
    filterFavoriteFiles(entries, "").map((e) => e.path),
    ["/tmp/fav.xlsx", "/tmp/plain.csv"],
  );
  assert.deepEqual(filterFavoriteFiles(entries, "plain").map((e) => e.path), ["/tmp/plain.csv"]);

  entries = toggleFavoriteRecentFile(entries, "/tmp/plain.csv");
  assert.equal(entries.find((e) => e.path === "/tmp/plain.csv").favorite, undefined);
  assert.deepEqual(
    setFavoriteRecentFile(entries, "/tmp/weird.xlsx", true).map((e) => [e.path, e.favorite === true]),
    [
      ["/tmp/fav.xlsx", true],
      ["/tmp/plain.csv", false],
      ["/tmp/weird.xlsx", true],
    ],
  );
});

test("timestamps and metadata format predictably", () => {
  const now = new Date(2026, 11, 24, 15, 30).getTime();
  const today = new Date(2026, 11, 24, 9, 5).getTime();
  const yesterday = new Date(2026, 11, 23, 20, 15).getTime();
  const earlierThisYear = new Date(2026, 0, 2, 8, 0).getTime();
  const lastYear = new Date(2025, 4, 6, 12, 0).getTime();

  assert.equal(formatFriendlyTimestamp(today, now), "Today, 09:05");
  assert.equal(formatFriendlyTimestamp(yesterday, now), "Yesterday, 20:15");
  assert.equal(formatFriendlyTimestamp(earlierThisYear, now), "Jan 2, 08:00");
  assert.equal(formatFriendlyTimestamp(lastYear, now), "May 6, 2025");
  assert.equal(formatFriendlyTimestamp(0, now), "Earlier");
  assert.equal(formatRecentFileOpened({ path: "/a", lastOpenedAt: today, kind: "workbook" }, now), "Today, 09:05");
  assert.equal(formatRecentFileOpened({ path: "/a", lastOpenedAt: 0, kind: "workbook" }, now), "Earlier");
  assert.equal(formatFullTimestamp(new Date(2026, 11, 24, 14, 5).getTime()), "Dec 24, 2026 at 14:05");
  assert.equal(formatFullTimestamp(0), "Unknown time");

  assert.equal(normalizeFileMetadata(null), null);
  assert.deepEqual(normalizeFileMetadata({ exists: false }), {
    exists: false,
    isFile: false,
    sizeBytes: null,
    modifiedMs: null,
  });
  assert.deepEqual(
    normalizeFileMetadata({ exists: true, isFile: true, sizeBytes: 2048.9, modifiedMs: 1234.9 }),
    { exists: true, isFile: true, sizeBytes: 2048, modifiedMs: 1234 },
  );
  assert.deepEqual(normalizeFileMetadata({ exists: true, isFile: false, sizeBytes: 50, modifiedMs: 60 }), {
    exists: true,
    isFile: false,
    sizeBytes: null,
    modifiedMs: null,
  });
  assert.equal(formatFileSize(0), "0 B");
  assert.equal(formatFileSize(512), "512 B");
  assert.equal(formatFileSize(2048), "2 KB");
  assert.equal(formatFileSize(1536), "1.5 KB");
  assert.equal(formatFileSize(5 * 1024 * 1024), "5 MB");
  assert.equal(formatFileSize(null), "Unknown size");
});
