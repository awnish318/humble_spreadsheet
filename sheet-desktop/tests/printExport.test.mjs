import test from "node:test";
import assert from "node:assert/strict";
import { buildWorksheetPdf } from "../src/printExport.ts";

const baseSetup = {
  orientation: "portrait",
  paper: "A4",
  margins: "normal",
  header: "",
  footer: "",
  printGridlines: true,
  printHeadings: false,
  repeatHeaderRow: false,
  printArea: "",
  scale: 100,
};

function makePdf(overrides = {}) {
  return buildWorksheetPdf({
    rowIndices: overrides.rowIndices ?? [0],
    colIndices: overrides.colIndices ?? [0],
    values: overrides.values ?? { "0_0": "Hello" },
    styles: overrides.styles ?? {},
    merges: overrides.merges ?? [],
    pageSetup: { ...baseSetup, ...(overrides.pageSetup || {}) },
  });
}

function countPages(pdf) {
  return (pdf.match(/\/Type \/Page\b/g) || []).length;
}

test("buildWorksheetPdf emits a valid one-page PDF with text", () => {
  const pdf = makePdf({ values: { "0_0": "Hello world" } });
  assert.ok(pdf.startsWith("%PDF-1.4\n"));
  assert.ok(pdf.endsWith("%%EOF\n"));
  assert.ok(pdf.includes("/Type /Catalog"));
  assert.ok(pdf.includes("/Type /Pages /Kids [8 0 R] /Count 1"));
  assert.ok(pdf.includes("/MediaBox [0 0 595.28 841.89]"));
  assert.ok(pdf.includes("(Hello world)"));
  assert.ok(pdf.includes("(Page 1 of 1)"));
  assert.equal(countPages(pdf), 1);
  assert.ok(pdf.includes("xref\n"));
  assert.ok(pdf.includes("startxref\n"));
});

test("PDF strings escape parentheses, backslashes and non-ASCII text", () => {
  const pdf = makePdf({
    values: { "0_0": "A (B) \\ C café € — 中" },
  });
  assert.ok(pdf.includes("(A \\(B\\) \\\\ C caf\\351 \\200 \\227 ?)"));
  assert.ok(!pdf.includes("中"));
  // All emitted bytes must be ASCII so string length matches stream length.
  assert.equal(/[^\x00-\x7F]/.test(pdf), false);
});

test("landscape Letter page uses swapped MediaBox and custom header/footer", () => {
  const pdf = makePdf({
    values: { "0_0": "x" },
    pageSetup: {
      orientation: "landscape",
      paper: "Letter",
      header: "Quarterly Report",
      footer: "Confidential",
    },
  });
  assert.ok(pdf.includes("/MediaBox [0 0 792 612]"));
  assert.ok(pdf.includes("(Quarterly Report)"));
  assert.ok(pdf.includes("(Confidential)"));
});

test("long sheets paginate and repeat header row when requested", () => {
  const rowIndices = Array.from({ length: 90 }, (_, i) => i);
  const values = {};
  for (const r of rowIndices) values[`${r}_0`] = `Row ${r + 1}`;
  values["0_0"] = "Header Unique";
  const withoutRepeat = makePdf({
    rowIndices,
    values,
    pageSetup: { repeatHeaderRow: false },
  });
  const withRepeat = makePdf({
    rowIndices,
    values,
    pageSetup: { repeatHeaderRow: true },
  });
  assert.ok(countPages(withoutRepeat) > 1);
  assert.ok(countPages(withRepeat) > 1);
  assert.equal((withoutRepeat.match(/\(Header Unique\)/g) || []).length, 1);
  assert.equal(
    (withRepeat.match(/\(Header Unique\)/g) || []).length,
    countPages(withRepeat),
  );
  assert.ok(withRepeat.includes(`(Page 1 of ${countPages(withRepeat)})`));
});

test("print headings, gridlines, colors and borders affect output", () => {
  const plain = makePdf({
    rowIndices: [0],
    colIndices: [0],
    values: { "0_0": "" },
    pageSetup: { printGridlines: false, printHeadings: false },
  });
  assert.ok(!plain.includes(" re S"));

  const decorated = makePdf({
    rowIndices: [0, 1],
    colIndices: [0, 1],
    values: { "0_0": "A1", "0_1": "2" },
    styles: {
      "0_0": { bold: true, italic: true, bg: "#107c41", color: "#ffffff", border: true, align: "center" },
      "0_1": { bold: true },
    },
    pageSetup: { printGridlines: true, printHeadings: true },
  });
  assert.ok(decorated.includes("(A)"));
  assert.ok(decorated.includes("(B)"));
  assert.ok(decorated.includes("(1)"));
  assert.ok(decorated.includes("(2)"));
  assert.ok(decorated.includes("/F4 "));
  assert.ok(decorated.includes("/F2 "));
  assert.ok(decorated.includes(" re S"));
  assert.ok(decorated.includes(" re f"));
  assert.ok(decorated.includes("0.06 0.49 0.25 rg"));
});

test("merged cells render once and covered cells are skipped", () => {
  const pdf = makePdf({
    rowIndices: [0, 1],
    colIndices: [0, 1],
    values: { "0_0": "Merged", "0_1": "HiddenCovered", "1_0": "Below" },
    merges: [{ r1: 0, c1: 0, r2: 0, c2: 1 }],
  });
  assert.ok(pdf.includes("(Merged)"));
  assert.ok(pdf.includes("(Below)"));
  assert.ok(!pdf.includes("(HiddenCovered)"));
});

test("scale and narrow columns change pagination, and empty input is valid", () => {
  const rows = Array.from({ length: 20 }, (_, i) => i);
  const values = {};
  for (const r of rows) values[`${r}_0`] = `Row ${r + 1}`;
  const normal = makePdf({ rowIndices: rows, values, pageSetup: { scale: 100 } });
  const enlarged = makePdf({ rowIndices: rows, values, pageSetup: { scale: 400 } });
  assert.ok(countPages(enlarged) > countPages(normal));

  const cols = Array.from({ length: 14 }, (_, c) => c);
  const wideValues = {};
  for (const c of cols) wideValues[`0_${c}`] = `Column value ${c} with some text`;
  const wide = makePdf({
    rowIndices: [0],
    colIndices: cols,
    values: wideValues,
    pageSetup: { scale: 150 },
  });
  assert.ok(countPages(wide) > 1);

  const empty = buildWorksheetPdf({
    rowIndices: [],
    colIndices: [],
    values: {},
    pageSetup: baseSetup,
  });
  assert.ok(empty.startsWith("%PDF-1.4"));
  assert.equal(countPages(empty), 1);
});
