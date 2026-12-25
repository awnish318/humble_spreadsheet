import test from "node:test";
import assert from "node:assert/strict";
import {
  RECOVERY_DRAFT_VERSION,
  buildRecoveryDraft,
  clampActiveSheetIndex,
  formatRecoveryTime,
  parseRecoveryDraft,
  serializeRecoveryDraft,
} from "../src/recovery.ts";

const sheetA = { name: "Sheet1", data: { columns: [], rows: [] }, edits: { "0_0": "1" } };
const sheetB = { name: "Sheet2", data: { columns: [], rows: [] }, edits: {} };

test("buildRecoveryDraft fills metadata and clamps the active sheet", () => {
  const draft = buildRecoveryDraft({
    sheets: [sheetA, sheetB],
    activeSheetIdx: 99,
    workbookPath: "/tmp/book.xlsx",
    namedRanges: [{ name: " Range ", refersTo: " A1 " }, { name: "", refersTo: "A1" }],
    sourceCompatibilityWarnings: [" warning ", "warning", 5],
    savedAt: 1234,
  });
  assert.equal(draft.version, RECOVERY_DRAFT_VERSION);
  assert.equal(draft.savedAt, 1234);
  assert.equal(draft.workbookPath, "/tmp/book.xlsx");
  assert.equal(draft.activeSheetIdx, 1);
  assert.deepEqual(draft.namedRanges, [{ name: "Range", refersTo: "A1" }]);
  assert.deepEqual(draft.sourceCompatibilityWarnings, ["warning"]);
  assert.equal(draft.sheets.length, 2);

  const blankPath = buildRecoveryDraft({
    sheets: [sheetA],
    activeSheetIdx: -4,
    workbookPath: "   ",
    savedAt: 10,
  });
  assert.equal(blankPath.activeSheetIdx, 0);
  assert.equal(blankPath.workbookPath, null);
  assert.equal("sourceCompatibilityWarnings" in blankPath, false);
});

test("serialize and parse roundtrip preserves workbook state", () => {
  const draft = buildRecoveryDraft({
    sheets: [sheetA, sheetB],
    activeSheetIdx: 1,
    workbookPath: "/tmp/book.xlsx",
    namedRanges: [{ name: "Total", refersTo: "Sheet1!A1:A5" }],
    sourceCompatibilityWarnings: ["Macros will be lost."],
    savedAt: 1700000000000,
  });
  const parsed = parseRecoveryDraft(serializeRecoveryDraft(draft));
  assert.deepEqual(parsed, draft);
});

test("parseRecoveryDraft rejects malformed or incompatible payloads", () => {
  assert.equal(parseRecoveryDraft(null), null);
  assert.equal(parseRecoveryDraft(""), null);
  assert.equal(parseRecoveryDraft("{not json"), null);
  assert.equal(parseRecoveryDraft("[]"), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ ...buildRecoveryDraft({ sheets: [sheetA], activeSheetIdx: 0, workbookPath: null , savedAt: 1}), version: 2 })), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ version: 1, savedAt: "today", workbookPath: null, activeSheetIdx: 0, sheets: [sheetA], namedRanges: [] })), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ version: 1, savedAt: 1, workbookPath: 4, activeSheetIdx: 0, sheets: [sheetA], namedRanges: [] })), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ version: 1, savedAt: 1, workbookPath: null, activeSheetIdx: "0", sheets: [sheetA], namedRanges: [] })), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ version: 1, savedAt: 1, workbookPath: null, activeSheetIdx: 0, sheets: [], namedRanges: [] })), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ version: 1, savedAt: 1, workbookPath: null, activeSheetIdx: 0, sheets: [{ name: "Sheet1" }], namedRanges: [] })), null);
  assert.equal(parseRecoveryDraft(JSON.stringify({ version: 1, savedAt: 1, workbookPath: null, activeSheetIdx: 0, sheets: [{ name: "", data: {} }], namedRanges: [] })), null);
});

test("parseRecoveryDraft clamps active index and filters loose metadata", () => {
  const parsed = parseRecoveryDraft(
    JSON.stringify({
      version: 1,
      savedAt: 42,
      workbookPath: "",
      activeSheetIdx: -7.8,
      sheets: [sheetA, sheetB],
      namedRanges: [{ name: "Good", refersTo: "A1" }, { name: 3, refersTo: "A1" }, "bad"],
      sourceCompatibilityWarnings: ["x", "", 5],
    }),
  );
  assert.ok(parsed);
  assert.equal(parsed.activeSheetIdx, 0);
  assert.equal(parsed.workbookPath, null);
  assert.deepEqual(parsed.namedRanges, [{ name: "Good", refersTo: "A1" }]);
  assert.deepEqual(parsed.sourceCompatibilityWarnings, ["x"]);

  const high = parseRecoveryDraft(
    JSON.stringify({
      version: 1,
      savedAt: 42,
      workbookPath: "/tmp/book.xlsx",
      activeSheetIdx: 55.9,
      sheets: [sheetA, sheetB],
      namedRanges: [],
    }),
  );
  assert.equal(high.activeSheetIdx, 1);
});

test("clampActiveSheetIndex handles edge cases", () => {
  assert.equal(clampActiveSheetIndex(0, 0), 0);
  assert.equal(clampActiveSheetIndex(Number.NaN, 3), 0);
  assert.equal(clampActiveSheetIndex(-1, 3), 0);
  assert.equal(clampActiveSheetIndex(2.9, 3), 2);
  assert.equal(clampActiveSheetIndex(8, 3), 2);
});

test("formatRecoveryTime formats valid timestamps and handles invalid input", () => {
  const local = new Date(2026, 11, 24, 9, 5, 0).getTime();
  assert.equal(formatRecoveryTime(local), "Dec 24, 2026 at 09:05");
  assert.equal(formatRecoveryTime(Number.NaN), "unknown time");
  assert.equal(formatRecoveryTime(-1), "unknown time");
});
