import test from "node:test";
import assert from "node:assert/strict";
import {
  buildFillSeriesValues,
  computeRangeStats,
  findSheetErrors,
  isCellErrorValue,
  multiLevelSortIndices,
  solveGoalSeek,
  transformCellText,
  transposeMatrix,
} from "../src/excelFeatures.ts";

test("isCellErrorValue matches standard Excel error tokens", () => {
  assert.equal(isCellErrorValue("#DIV/0!"), true);
  assert.equal(isCellErrorValue("#N/A"), true);
  assert.equal(isCellErrorValue("#SPILL!"), true);
  assert.equal(isCellErrorValue(" #REF! "), true);
  assert.equal(isCellErrorValue("OK"), false);
  assert.equal(isCellErrorValue(42), false);
});

test("findSheetErrors finds errors across base rows and edits in order", () => {
  const rows = [
    ["ok", "#DIV/0!", "hello"],
    ["#REF!", 10, 20],
  ];
  const edits = {
    "0_1": 100, // overrides base error
    "1_2": "#VALUE!",
    "2_0": "#NAME?",
  };
  assert.deepEqual(findSheetErrors(rows, edits), [
    { row: 1, col: 0, value: "#REF!" },
    { row: 1, col: 2, value: "#VALUE!" },
    { row: 2, col: 0, value: "#NAME?" },
  ]);
});

test("transformCellText handles upper, lower, proper and trim", () => {
  assert.equal(transformCellText("hello world", "upper"), "HELLO WORLD");
  assert.equal(transformCellText("HeLLo WoRLD", "lower"), "hello world");
  assert.equal(transformCellText("hello   new  world", "proper"), "Hello   New  World");
  assert.equal(transformCellText("   alpha   beta   gamma  ", "trim"), "alpha beta gamma");
});

test("computeRangeStats computes count, numericCount, sum, avg, min, max", () => {
  const stats = computeRangeStats(["10", "20", "label", "", null, "1,000", 5]);
  assert.deepEqual(stats, {
    count: 5,
    numericCount: 4,
    sum: 1035,
    avg: 258.75,
    min: 5,
    max: 1000,
  });
  assert.equal(computeRangeStats(["text", "", null]), null);
});

test("buildFillSeriesValues handles numbers, trailing-number labels, and plain text", () => {
  assert.deepEqual(buildFillSeriesValues(10, 4, 5), [10, 15, 20, 25]);
  assert.deepEqual(buildFillSeriesValues("Item 01", 3, 1), ["Item 01", "Item 02", "Item 03"]);
  assert.deepEqual(buildFillSeriesValues("Q", 3, 1), ["Q", "Q", "Q"]);
  assert.deepEqual(buildFillSeriesValues(1, 0, 1), []);
});

test("transposeMatrix swaps rows and columns cleanly", () => {
  assert.deepEqual(
    transposeMatrix([
      [1, 2, 3],
      [4, 5, 6],
    ]),
    [
      [1, 4],
      [2, 5],
      [3, 6],
    ],
  );
  assert.deepEqual(transposeMatrix([]), []);
});

test("multiLevelSortIndices sorts stably by multiple columns with blanks last", () => {
  const rows = [
    ["Dept", "Score"],
    ["Sales", "80"],
    ["Eng", "95"],
    ["Sales", "90"],
    ["Eng", ""],
    ["Eng", "90"],
  ];
  const order = multiLevelSortIndices(
    rows.length,
    1,
    [
      { col: 0, direction: "ASC" },
      { col: 1, direction: "DESC" },
    ],
    (r, c) => rows[r]?.[c] ?? "",
  );
  assert.deepEqual(order, [2, 5, 4, 3, 1]);
});

test("solveGoalSeek finds roots for linear and nonlinear formulas", () => {
  // Solve 3x + 7 = 22 -> x = 5
  const lin = solveGoalSeek((x) => 3 * x + 7, 22, 0);
  assert.equal(lin.converged, true);
  assert.ok(Math.abs(lin.x - 5) < 1e-4);

  // Solve x^2 = 49 starting at x = 3 -> x = 7
  const quad = solveGoalSeek((x) => x * x, 49, 3);
  assert.equal(quad.converged, true);
  assert.ok(Math.abs(quad.x - 7) < 1e-4);
});
