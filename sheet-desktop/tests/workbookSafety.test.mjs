import test from "node:test";
import assert from "node:assert/strict";
import {
  getSaveCompatibilityWarnings,
  normalizeCompatibilityWarnings,
} from "../src/workbookSafety.ts";

test("normalizeCompatibilityWarnings sanitizes, truncates and deduplicates", () => {
  const long = "x".repeat(600);
  const warnings = normalizeCompatibilityWarnings([
    "  First\u0000 warning\nwith   spacing  ",
    "first warning with spacing",
    "",
    "   ",
    42,
    null,
    long,
  ]);
  assert.equal(warnings.length, 2);
  assert.equal(warnings[0], "First warning with spacing");
  assert.equal(warnings[1].length, 500);
  assert.ok(warnings[1].endsWith("..."));
  assert.deepEqual(normalizeCompatibilityWarnings("not an array"), []);
});

test("clean xlsx save has no compatibility warnings", () => {
  const warnings = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.xlsx",
    sourceWarnings: [],
    sheets: [{ name: "Sheet1", charts: [], images: [] }],
    activeSheetName: "Sheet1",
  });
  assert.deepEqual(warnings, []);
});

test("source warnings are preserved, sanitized and deduplicated", () => {
  const warnings = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.xlsx",
    sourceWarnings: ["PivotTables are not supported.", " pivottables are not supported. ", 7],
    sheets: [{ name: "Sheet1" }],
  });
  assert.deepEqual(warnings, ["PivotTables are not supported."]);
});

test("xlsm, xls and ods conversion warnings are explicit", () => {
  const xlsm = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/Macros.XLSM",
    targetPath: "/tmp/Macros.xlsx",
    sourceWarnings: ["VBA macros are not preserved; saving removes the macro project."],
    sheets: [{ name: "Sheet1" }],
  });
  assert.ok(xlsm.some((warning) => warning.includes("saved as .xlsx without macros")));

  const xlsmAlreadyExplained = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/Macros.xlsm",
    targetPath: "/tmp/Macros.xlsx",
    sourceWarnings: ["Macro-enabled workbook (.xlsm): saving here converts it to .xlsx without macros."],
  });
  assert.equal(xlsmAlreadyExplained.length, 1);

  const legacy = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/old.xls",
    targetPath: "/tmp/old.xlsx",
  });
  assert.ok(legacy.some((warning) => warning.includes("Legacy .xls")));

  const ods = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/old.ods",
    targetPath: "/tmp/old.xlsx",
  });
  assert.ok(ods.some((warning) => warning.includes("OpenDocument")));
});

test("in-session charts and images warn unless source warnings already cover them", () => {
  const warnings = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.xlsx",
    sourceWarnings: [],
    sheets: [
      { name: "Sheet1", charts: [], images: [] },
      { name: "Sheet2", charts: [{ title: "Sales" }], images: [{ dataUrl: "data:image/png;base64,abc" }] },
    ],
  });
  assert.equal(warnings.length, 2);
  assert.ok(warnings.some((warning) => /Charts/i.test(warning)));
  assert.ok(warnings.some((warning) => /Images/i.test(warning)));

  const covered = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.xlsx",
    sourceWarnings: [
      "Embedded charts are read-only and will be lost on save.",
      "Embedded images and media are read-only and will be lost on save.",
    ],
    sheets: [{ name: "Sheet1", charts: [{ title: "Sales" }], images: [{ dataUrl: "data:image/png;base64,abc" }] }],
  });
  assert.equal(covered.length, 2);
});

test("CSV saves warn about active-sheet-only plain values and omitted sheets", () => {
  const single = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.csv",
    sheets: [{ name: "Sales" }],
    activeSheetName: "Sales",
  });
  assert.equal(single.length, 1);
  assert.match(single[0], /active sheet \("Sales"\)/);
  assert.match(single[0], /plain values only/);
  assert.doesNotMatch(single[0], /other .* sheet/);

  const multi = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.csv",
    sheets: [{ name: "Sales" }, { name: "Notes" }, { name: "Archive" }],
    activeSheetName: "Sales",
  });
  assert.match(multi[0], /The other 2 sheets will be omitted/);
});

test("CSV saving an xlsm workbook also warns about macros", () => {
  const warnings = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/Macros.xlsm",
    targetPath: "/tmp/Macros.csv",
    sheets: [{ name: "Sheet1" }],
    activeSheetName: "Sheet1",
  });
  assert.ok(warnings.some((warning) => /macro/i.test(warning)));
  assert.ok(warnings.some((warning) => /CSV saves plain values/.test(warning)));
});

test("unsupported save targets are flagged", () => {
  const warnings = getSaveCompatibilityWarnings({
    sourcePath: "/tmp/book.xlsx",
    targetPath: "/tmp/book.json",
  });
  assert.equal(warnings.length, 1);
  assert.match(warnings[0], /unsupported workbook format/);
});
