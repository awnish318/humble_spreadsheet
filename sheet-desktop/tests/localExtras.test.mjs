import test from 'node:test';
import assert from 'node:assert/strict';
import {
  AUTOSAVE_STORAGE_KEY,
  DEFAULT_SENSITIVITY,
  SENSITIVITY_LEVELS,
  SENSITIVITY_STORAGE_KEY,
  cellIsNonEmpty,
  cellValueAt,
  detectCurrentRegion,
  findNextWorkbookMatch,
  normalizeSensitivity,
  parseAutoSave,
  parseSensitivity,
  serializeAutoSave,
  serializeSensitivity,
} from '../src/localExtras.ts';

test('local storage keys are stable and distinct', () => {
  assert.equal(SENSITIVITY_STORAGE_KEY, 'sheetdesk.sensitivity.v1');
  assert.equal(AUTOSAVE_STORAGE_KEY, 'sheetdesk.autoSave.v1');
  assert.notEqual(SENSITIVITY_STORAGE_KEY, AUTOSAVE_STORAGE_KEY);
});

test('sensitivity normalizes strings, objects and invalid levels', () => {
  assert.deepEqual(normalizeSensitivity(null), { ...DEFAULT_SENSITIVITY });
  assert.deepEqual(normalizeSensitivity('confidential'), { level: 'Confidential', note: '' });
  assert.deepEqual(normalizeSensitivity({ level: 'PUBLIC', note: '  review me  ' }), { level: 'Public', note: 'review me' });
  assert.deepEqual(normalizeSensitivity({ level: 'Top Secret', note: 42 }), { level: 'Internal', note: '' });
  assert.equal(SENSITIVITY_LEVELS.length, 5);
});

test('sensitivity serializes and parses round-trip safely', () => {
  const raw = serializeSensitivity({ level: 'Restricted', note: 'Finance only' });
  assert.deepEqual(parseSensitivity(raw), { level: 'Restricted', note: 'Finance only' });
  assert.deepEqual(parseSensitivity('not-json'), { ...DEFAULT_SENSITIVITY });
  assert.deepEqual(parseSensitivity('Public'), { level: 'Public', note: '' });
  assert.deepEqual(parseSensitivity(null), { ...DEFAULT_SENSITIVITY });
  assert.equal(parseSensitivity(serializeSensitivity({ level: 'General', note: 'x'.repeat(999) })).note.length, 240);
});

test('AutoSave preference parses and serializes toggles', () => {
  assert.equal(parseAutoSave(null), false);
  assert.equal(parseAutoSave('off'), false);
  assert.equal(parseAutoSave('on'), true);
  assert.equal(parseAutoSave('true'), true);
  assert.equal(parseAutoSave('{"enabled":true}'), true);
  assert.equal(parseAutoSave('{"enabled":false}'), false);
  assert.equal(serializeAutoSave(true), 'on');
  assert.equal(serializeAutoSave(false), 'off');
  assert.equal(parseAutoSave(serializeAutoSave(true)), true);
});

test('cellIsNonEmpty and cellValueAt respect edits over base rows', () => {
  const rows = [[1, '  ', null], [undefined, 'x']];
  const edits = { '0_1': 'updated', '2_0': '' };
  assert.equal(cellIsNonEmpty(cellValueAt(rows, edits, 0, 0)), true);
  assert.equal(cellIsNonEmpty(cellValueAt(rows, edits, 0, 1)), true);
  assert.equal(cellValueAt(rows, edits, 0, 1), 'updated');
  assert.equal(cellIsNonEmpty(cellValueAt(rows, edits, 0, 2)), false);
  assert.equal(cellIsNonEmpty(cellValueAt(rows, edits, 2, 0)), false);
});

test('detectCurrentRegion expands across contiguous rows and columns', () => {
  const rows = [
    ['', '', '', '', ''],
    ['', 'A', 'B', '', ''],
    ['', 'C', 'D', '', ''],
    ['', '', '', '', ''],
    ['', '', 'E', '', ''],
  ];
  assert.deepEqual(detectCurrentRegion(rows, {}, 1, 1), { r1: 1, c1: 1, r2: 2, c2: 2 });
  assert.deepEqual(detectCurrentRegion(rows, {}, 2, 2), { r1: 1, c1: 1, r2: 2, c2: 2 });
  assert.deepEqual(detectCurrentRegion(rows, {}, 4, 2), { r1: 4, c1: 2, r2: 4, c2: 2 });
  assert.deepEqual(detectCurrentRegion(rows, {}, 0, 0), { r1: 0, c1: 0, r2: 0, c2: 0 });
});

test('detectCurrentRegion includes edits and respects bounding limits', () => {
  const rows = [['A', ''], ['', 'D']];
  const edits = { '0_1': 'B', '1_1': 'C', '2_0': 'X' };
  const region = detectCurrentRegion(rows, edits, 0, 0);
  assert.deepEqual(region, { r1: 0, c1: 0, r2: 2, c2: 1 });
  assert.deepEqual(detectCurrentRegion(rows, {}, 0, 0, 1, 1), { r1: 0, c1: 0, r2: 0, c2: 0 });
});

test('findNextWorkbookMatch finds values and formulas with wrap-around', () => {
  const sheets = [
    {
      name: 'Sheet1',
      rows: [['alpha', 'beta'], ['', 'gamma']],
      columns: [{ name: 'A' }, { name: 'B' }],
      edits: { '2_0': 'delta' },
      formulas: { '1_0': '=SUM(A1:B1)' },
    },
    {
      name: 'Sheet2',
      rows: [['omega', ''], ['', 'alpha']],
      columns: [{ name: 'A' }, { name: 'B' }],
      edits: {},
      formulas: {},
    },
  ];
  assert.deepEqual(findNextWorkbookMatch(sheets, 'ALPHA', 0, 0, 0), { sheetIdx: 1, row: 1, col: 1 });
  assert.deepEqual(findNextWorkbookMatch(sheets, 'alpha', 0, 2, 0), { sheetIdx: 1, row: 1, col: 1 });
  assert.deepEqual(findNextWorkbookMatch(sheets, '=SUM', 0, 0, 0), { sheetIdx: 0, row: 1, col: 0 });
  assert.deepEqual(findNextWorkbookMatch(sheets, 'gamma', 0, 1, 1), { sheetIdx: 0, row: 1, col: 1 });
  assert.deepEqual(findNextWorkbookMatch(sheets, 'omega', 0, 1, 1), { sheetIdx: 1, row: 0, col: 0 });
  // Starting at negative coordinates includes the first cell.
  assert.deepEqual(findNextWorkbookMatch(sheets, 'alpha', 0, -1, -1), { sheetIdx: 0, row: 0, col: 0 });
  assert.equal(findNextWorkbookMatch(sheets, 'missing', 0, 0, 0), null);
  assert.equal(findNextWorkbookMatch(sheets, '   ', 0, 0, 0), null);
  assert.equal(findNextWorkbookMatch([], 'x', 0, 0, 0), null);
});
