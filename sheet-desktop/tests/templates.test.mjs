import test from "node:test";
import assert from "node:assert/strict";
import { LOCAL_TEMPLATES, cloneTemplateSheet, getLocalTemplate } from "../src/templates.ts";

test("local templates have unique ids and valid grids", () => {
  const ids = new Set();
  for (const template of LOCAL_TEMPLATES) {
    assert.ok(template.id);
    assert.ok(!ids.has(template.id), `duplicate template id: ${template.id}`);
    ids.add(template.id);
    assert.ok(template.name);
    assert.ok(template.description);
    for (const sheet of template.sheets) {
      assert.ok(sheet.name);
      assert.ok(Array.isArray(sheet.columns));
      assert.ok(Array.isArray(sheet.rows));
      for (const row of sheet.rows) {
        assert.ok(Array.isArray(row));
        for (const cell of row) assert.equal(typeof cell, "string");
      }
      for (const key of Object.keys(sheet.styles || {})) {
        const [r, c] = key.split("_").map(Number);
        assert.ok(Number.isInteger(r) && r >= 0 && r < sheet.rows.length, `bad style row ${key}`);
        assert.ok(Number.isInteger(c) && c >= 0 && c < sheet.columns.length, `bad style col ${key}`);
      }
      for (const col of Object.keys(sheet.colWidths || {})) {
        assert.ok(sheet.columns.includes(col), `unknown width column ${col}`);
      }
    }
  }
});

test("getLocalTemplate and cloneTemplateSheet provide independent copies", () => {
  assert.equal(getLocalTemplate("missing"), null);
  const budget = getLocalTemplate("budget");
  assert.ok(budget);
  assert.equal(budget.sheets.length, 1);
  assert.equal(budget.sheets[0].rows[0][0], "Category");

  const clone = cloneTemplateSheet(budget.sheets[0]);
  assert.deepEqual(clone.columns, budget.sheets[0].columns);
  assert.deepEqual(clone.rows, budget.sheets[0].rows);
  clone.columns[0] = "Changed";
  clone.rows[0][0] = "Changed";
  clone.styles["0_0"].bold = false;
  clone.colWidths.Category = 1;
  assert.equal(budget.sheets[0].columns[0], "Category");
  assert.equal(budget.sheets[0].rows[0][0], "Category");
  assert.equal(budget.sheets[0].styles["0_0"].bold, true);
  assert.equal(budget.sheets[0].colWidths.Category, 160);
});

test("blank template is intentionally empty for the blank-workbook path", () => {
  const blank = getLocalTemplate("blank");
  assert.ok(blank);
  assert.equal(blank.sheets.length, 0);
});

test("additional local templates cover calendar, event budget, inventory, and project planning", () => {
  const ids = LOCAL_TEMPLATES.map((template) => template.id);
  for (const id of ["calendar", "event-budget", "inventory", "project-plan"]) {
    assert.ok(ids.includes(id), `missing template: ${id}`);
    const template = getLocalTemplate(id);
    assert.ok(template);
    assert.ok(template.sheets.length > 0);
  }
  assert.equal(getLocalTemplate("calendar").sheets[0].columns.length, 8);
  assert.equal(getLocalTemplate("event-budget").sheets[0].rows.length, 6);
  assert.equal(getLocalTemplate("inventory").sheets[0].rows.length, 6);
  assert.equal(getLocalTemplate("project-plan").sheets[0].columns[0], "Task");
});
