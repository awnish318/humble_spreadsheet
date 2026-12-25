import test from "node:test";
import assert from "node:assert/strict";
import {
  CELL_STYLE_GALLERY_IDS,
  CELL_STYLE_PRESETS,
  NUMBER_FORMAT_PRESETS,
  TABLE_STYLE_PRESETS,
  buildTableStyleMap,
  cellStyleHasBorder,
  cellStylePresetStyle,
  getCellStylePreset,
  getNumberFormatPreset,
  getTableStylePreset,
  numberFormatPresetStyle,
} from "../src/stylePresets.ts";

test("cell style presets have unique ids and valid keys", () => {
  const ids = new Set();
  const allowed = new Set([
    "bold",
    "italic",
    "underline",
    "align",
    "valign",
    "color",
    "bg",
    "numFmt",
    "decimals",
    "wrap",
    "border",
    "locked",
    "fontFamily",
    "fontSize",
    "indent",
    "rotation",
    "shrink",
    "borderTop",
    "borderRight",
    "borderBottom",
    "borderLeft",
  ]);
  for (const preset of CELL_STYLE_PRESETS) {
    assert.ok(preset.id && preset.label && preset.category && preset.description);
    assert.ok(!ids.has(preset.id), `duplicate id ${preset.id}`);
    ids.add(preset.id);
    for (const key of Object.keys(preset.style)) assert.ok(allowed.has(key), `unknown key ${key}`);
  }
  for (const id of CELL_STYLE_GALLERY_IDS) assert.ok(getCellStylePreset(id), `missing gallery preset ${id}`);
  for (const id of ["normal", "bad", "good", "neutral", "calculation", "check-cell", "explanatory", "input", "linked", "note", "output", "warning", "heading-1", "heading-2", "heading-3", "heading-4", "title", "total"]) {
    assert.ok(getCellStylePreset(id), `missing Excel preset ${id}`);
  }
});

test("cell style preset lookup returns independent copies", () => {
  assert.equal(getCellStylePreset("missing"), null);
  assert.deepEqual(cellStylePresetStyle("normal"), {});
  const bad = cellStylePresetStyle("bad");
  assert.equal(bad.bg, "#ffc7ce");
  assert.equal(bad.color, "#9c0006");
  bad.bg = "#000000";
  assert.equal(cellStylePresetStyle("bad").bg, "#ffc7ce");
  assert.equal(cellStylePresetStyle("check-cell").border, true);
  assert.equal(cellStylePresetStyle("title").fontSize, 18);
  assert.equal(cellStylePresetStyle("total").bold, true);
  assert.equal(cellStylePresetStyle("total").borderTop, true);
  assert.equal(cellStylePresetStyle("missing"), null);
});

test("number format presets cover Excel categories and map to style patches", () => {
  const ids = new Set();
  for (const preset of NUMBER_FORMAT_PRESETS) {
    assert.ok(preset.id && preset.label && preset.group && preset.example);
    assert.ok(!ids.has(preset.id), `duplicate number format ${preset.id}`);
    ids.add(preset.id);
  }
  for (const id of ["general", "number", "currency", "accounting", "shortDate", "longDate", "time", "percentage", "fraction", "scientific", "text", "custom"]) {
    assert.ok(getNumberFormatPreset(id), `missing number format ${id}`);
  }
  assert.equal(getNumberFormatPreset("missing"), null);
  assert.deepEqual(numberFormatPresetStyle("currency"), { numFmt: "currency", decimals: 2 });
  assert.deepEqual(numberFormatPresetStyle("shortDate"), { numFmt: "date", decimals: undefined });
  assert.equal(numberFormatPresetStyle("custom"), null);
  assert.equal(numberFormatPresetStyle("missing"), null);
  assert.equal(numberFormatPresetStyle("accounting").numFmt, "$#,##0.00_);[Red]($#,##0.00)");
  assert.equal(numberFormatPresetStyle("accounting").decimals, undefined);
});

test("table styles produce header, banding, and borders across a range", () => {
  assert.equal(TABLE_STYLE_PRESETS.length >= 5, true);
  assert.ok(getTableStylePreset("blue"));
  assert.equal(getTableStylePreset("missing"), null);
  for (const preset of TABLE_STYLE_PRESETS) {
    for (const key of ["headerBg", "headerColor", "bodyBg", "bandBg", "borderColor", "accent"]) {
      assert.match(preset[key], /^#[0-9a-f]{6}$/i, `${preset.id}.${key}`);
    }
  }

  const map = buildTableStyleMap({ r1: 2, c1: 1, r2: 6, c2: 3 }, "blue", true);
  assert.equal(Object.keys(map).length, 5 * 3);
  assert.equal(map["2_1"].bold, true);
  assert.equal(map["2_1"].bg, "#4472c4");
  assert.equal(map["2_1"].color, "#ffffff");
  assert.equal(map["2_1"].border, true);
  assert.equal(map["3_1"].bold, undefined);
  assert.equal(map["3_1"].bg, "#ffffff");
  assert.equal(map["4_1"].bg, "#d9e2f3");
  assert.equal(map["5_1"].bg, "#ffffff");
  assert.equal(map["6_3"].bg, "#d9e2f3");
  assert.equal(map["1_1"], undefined);
});

test("table style map supports no header, reversed coordinates, and unknown styles", () => {
  const noHeader = buildTableStyleMap({ r1: 0, c1: 0, r2: 2, c2: 1 }, "green", false);
  assert.equal(Object.keys(noHeader).length, 6);
  assert.equal(noHeader["0_0"].bold, undefined);
  assert.equal(noHeader["0_0"].bg, "#ffffff");
  assert.equal(noHeader["1_0"].bg, "#e2efda");
  assert.equal(noHeader["2_0"].bg, "#ffffff");

  const reversed = buildTableStyleMap({ r1: 4, c1: 2, r2: 2, c2: 0 }, "orange", true);
  assert.equal(Object.keys(reversed).length, 9);
  assert.equal(reversed["1_0"], undefined);
  assert.equal(reversed["2_0"].bg, "#ed7d31");
  assert.equal(reversed["4_2"].bg, "#fce4d6");

  assert.deepEqual(buildTableStyleMap({ r1: 0, c1: 0, r2: 1, c2: 1 }, "unknown"), {});
  assert.deepEqual(buildTableStyleMap({ r1: -1, c1: 0, r2: 1, c2: 1 }, "blue"), {});
});

test("border helper understands legacy border flag and per-side borders", () => {
  assert.equal(cellStyleHasBorder(undefined), false);
  assert.equal(cellStyleHasBorder({}), false);
  assert.equal(cellStyleHasBorder({ border: true }), true);
  assert.equal(cellStyleHasBorder({ borderTop: true }), true);
  assert.equal(cellStyleHasBorder({ borderLeft: true, borderRight: true }), true);
  assert.equal(cellStyleHasBorder({ border: false }), false);
});
