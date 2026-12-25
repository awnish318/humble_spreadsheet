import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildChartFromMatrix,
  buildChartFromRange,
  buildPivotRecommendations,
  buildPivotTable,
  cellValueAt,
  colName,
  getFieldNames,
  parseCellRef,
  parseRectRef,
  parseTimelineDate,
  readMatrix,
  recognizeInkMath,
  rectToRef,
  resolveSparklineCells,
  uniqueFieldValues,
  valueInTimelineRange,
} from '../src/sheetFeatures.ts';

const sales = {
  rows: [
    ['Category', 'Region', 'Amount', 'Date'],
    ['Books', 'East', '10', '2024-01-05'],
    ['Games', 'West', '25', '2024-02-10'],
    ['Books', 'West', '15', '2024-02-20'],
    ['Games', 'East', '30', '2024-03-01'],
    ['Books', 'East', '5', '2024-03-15'],
  ],
  edits: {},
};

test('colName and A1 reference parsing handle columns, sheets and reversed ranges', () => {
  assert.equal(colName(0), 'A');
  assert.equal(colName(25), 'Z');
  assert.equal(colName(26), 'AA');
  assert.equal(colName(701), 'ZZ');
  assert.equal(colName(702), 'AAA');

  assert.deepEqual(parseRectRef('A1:C3'), { r1: 0, c1: 0, r2: 2, c2: 2 });
  assert.deepEqual(parseRectRef('$C$3:$A$1'), { r1: 0, c1: 0, r2: 2, c2: 2 });
  assert.deepEqual(parseRectRef("'Sales Data'!B2:D4"), { r1: 1, c1: 1, r2: 3, c2: 3 });
  assert.deepEqual(parseRectRef('=Sheet1!B2'), { r1: 1, c1: 1, r2: 1, c2: 1 });
  assert.equal(parseRectRef('not a range'), null);
  assert.equal(parseRectRef(''), null);
  assert.deepEqual(parseCellRef('D7'), { row: 6, col: 3 });
  assert.equal(rectToRef({ r1: 1, c1: 1, r2: 3, c2: 4 }), 'B2:E4');
  assert.equal(rectToRef({ r1: 0, c1: 0, r2: 0, c2: 0 }, 'Sheet1'), 'Sheet1!A1');
});

test('cellValueAt and readMatrix prefer edits over source rows', () => {
  const source = { rows: [[1, 2], [3, 4]], edits: { '0_1': 99, '1_0': 'x' } };
  assert.equal(cellValueAt(source, 0, 1), 99);
  assert.equal(cellValueAt(source, 5, 5), undefined);
  assert.deepEqual(readMatrix(source, { r1: 0, c1: 0, r2: 1, c2: 1 }), [[1, 99], ['x', 4]]);
});

test('getFieldNames returns header labels and column names fallback', () => {
  assert.deepEqual(getFieldNames(sales, { r1: 0, c1: 0, r2: 5, c2: 2 }), ['Category', 'Region', 'Amount']);
  const singleRow = { rows: [[10, 20]], edits: {} };
  assert.deepEqual(getFieldNames(singleRow, { r1: 0, c1: 0, r2: 0, c2: 1 }), ['A', 'B']);
});

test('buildPivotTable sums numeric fields grouped by row with edits', () => {
  const result = buildPivotTable(sales, {
    sourceRef: 'A1:C6',
    locationRef: 'F2',
    rows: ['Category'],
    values: ['Sum of Amount'],
  });
  assert.equal(result.ok, true);
  if (!result.ok) return;
  assert.deepEqual(result.outputColumns, ['Category', 'Sum of Amount']);
  assert.deepEqual(result.output, [
    ['Category', 'Sum of Amount'],
    ['Books', 30],
    ['Games', 55],
  ]);
  assert.equal(result.startRow, 1);
  assert.equal(result.startCol, 5);
  assert.equal(result.edits['1_5'], 'Category');
  assert.equal(result.edits['2_6'], 30);
  assert.equal(result.edits['3_6'], 55);
});

test('buildPivotTable supports column fields, count/average and filters', () => {
  const result = buildPivotTable(sales, {
    sourceRef: 'A1:C6',
    locationRef: 'F2',
    rows: ['Category'],
    columns: ['Region'],
    values: ['Average of Amount', 'Count of Region'],
  });
  assert.equal(result.ok, true);
  if (!result.ok) return;
  assert.deepEqual(result.outputColumns, [
    'Category',
    'East — Average of Amount',
    'East — Count of Region',
    'West — Average of Amount',
    'West — Count of Region',
  ]);
  assert.deepEqual(result.output[0], result.outputColumns);
  const books = result.output.find((row) => row[0] === 'Books');
  assert.deepEqual(books, ['Books', 7.5, 2, 15, 1]);
  const games = result.output.find((row) => row[0] === 'Games');
  assert.deepEqual(games, ['Games', 30, 1, 25, 1]);

  const filtered = buildPivotTable(sales, {
    sourceRef: 'A1:C6',
    rows: ['Category'],
    values: ['Sum of Amount'],
    filters: ['Region=West'],
  });
  assert.equal(filtered.ok, true);
  if (filtered.ok) assert.deepEqual(filtered.output, [['Category', 'Sum of Amount'], ['Books', 15], ['Games', 25]]);
});

test('buildPivotTable returns errors for bad references and empty results', () => {
  const noRows = buildPivotTable(sales, { sourceRef: 'A1:C1', rows: ['Category'], values: ['Amount'] });
  assert.equal(noRows.ok, false);
  const badField = buildPivotTable(sales, { sourceRef: 'A1:C6', rows: ['Missing'], values: ['Amount'] });
  assert.equal(badField.ok, false);
  const badFilter = buildPivotTable(sales, { sourceRef: 'A1:C6', rows: ['Category'], values: ['Amount'], filters: ['Region=North'] });
  assert.equal(badFilter.ok, false);

  const outputNotInSource = buildPivotTable(sales, {
    sourceRef: 'A1:C6',
    locationRef: 'A10',
    rows: ['Region'],
    values: ['Count of Category'],
  });
  assert.equal(outputNotInSource.ok, true);
  if (outputNotInSource.ok) assert.equal(outputNotInSource.startRow, 9);
});

test('buildPivotRecommendations picks text and numeric fields', () => {
  const recs = buildPivotRecommendations(sales, { r1: 0, c1: 0, r2: 5, c2: 2 }, 0, 5);
  assert.ok(recs.length >= 2 && recs.length <= 3);
  assert.equal(recs[0].rows[0], 'Category');
  assert.match(recs[0].values[0], /^Sum of Amount$/);
  assert.equal(recs[0].sourceRef, 'A1:C6');
  assert.equal(recs[0].locationRef, 'F1');
  assert.ok(recs.some((r) => /^Count of/.test(r.values[0])));
  assert.deepEqual(buildPivotRecommendations({ rows: [], edits: {} }, { r1: 0, c1: 0, r2: 0, c2: 0 }), []);
});

test('buildChartFromMatrix extracts labelled series and chart-type limits', () => {
  const chart = buildChartFromMatrix([
    ['Month', 'Sales', 'Cost'],
    ['Jan', 10, 4],
    ['Feb', 15, 6],
  ]);
  assert.ok(!('error' in chart));
  if ('error' in chart) return;
  assert.equal(chart.series.length, 2);
  assert.deepEqual(chart.series[0].categories, ['Jan', 'Feb']);
  assert.deepEqual(chart.series[0].values, [10, 15]);
  assert.deepEqual(chart.series[1].values, [4, 6]);
  assert.equal(chart.series[1].name, 'Cost');

  const pie = buildChartFromMatrix([
    ['Month', 'Sales', 'Cost'],
    ['Jan', 10, 4],
    ['Feb', 15, 6],
  ], 'pie');
  assert.ok(!('error' in pie));
  if (!('error' in pie)) assert.equal(pie.series.length, 1);

  assert.ok('error' in buildChartFromMatrix([], 'column'));
  assert.ok('error' in buildChartFromMatrix([['A', 'B']], 'column'));
});

test('buildChartFromRange resolves A1 series references', () => {
  const source = { rows: [['Region', 'Q1', 'Q2'], ['East', 3, 5], ['West', 7, 2]], edits: {} };
  const chart = buildChartFromRange(source, 'A1:C3', 'line');
  assert.ok(!('error' in chart));
  if ('error' in chart) return;
  assert.equal(chart.series.length, 2);
  assert.equal(chart.series[0].categoryRef, 'A2:A3');
  assert.equal(chart.series[0].valueRef, 'B2:B3');
  assert.equal(chart.series[1].valueRef, 'C2:C3');
  const bad = buildChartFromRange(source, 'nope', 'line');
  assert.ok('error' in bad);
});

test('resolveSparklineCells maps row series into location cells', () => {
  const source = { rows: [[1, 2, 3], [4, 5, 6]], edits: {} };
  const multi = resolveSparklineCells(source, { dataRef: 'A1:C2', locationRef: 'E1:E2' });
  assert.deepEqual(multi, [
    { row: 0, col: 4, values: [1, 2, 3] },
    { row: 1, col: 4, values: [4, 5, 6] },
  ]);
  const flat = resolveSparklineCells(source, { dataRef: 'A1:A2', locationRef: 'B1:B2' });
  assert.deepEqual(flat, [{ row: 0, col: 1, values: [1, 4] }]);
  assert.deepEqual(resolveSparklineCells(source, { dataRef: 'bad', locationRef: 'B1' }), []);
});

test('uniqueFieldValues returns sorted distinct non-empty values', () => {
  const rect = { r1: 0, c1: 0, r2: 5, c2: 3 };
  assert.deepEqual(uniqueFieldValues(sales, rect, 'Category'), ['Books', 'Games']);
  assert.deepEqual(uniqueFieldValues(sales, rect, 'Region'), ['East', 'West']);
  assert.deepEqual(uniqueFieldValues(sales, rect, '10'), []);
  assert.deepEqual(uniqueFieldValues(sales, rect, 'Missing'), []);
});

test('timeline date helpers parse ISO strings and Excel serial dates', () => {
  const serial = parseTimelineDate(45296);
  assert.ok(serial !== null);
  assert.equal(new Date(serial).toISOString().slice(0, 10), '2024-01-05');
  assert.equal(parseTimelineDate('2024-01-05'), Date.parse('2024-01-05T00:00:00Z'));
  assert.equal(parseTimelineDate('2024-02'), Date.parse('2024-02-01T00:00:00Z'));
  assert.equal(parseTimelineDate(''), null);

  assert.equal(valueInTimelineRange('2024-01-10', '2024-01-01', '2024-01-31'), true);
  assert.equal(valueInTimelineRange('2024-02-01', '2024-01-01', '2024-01-31'), false);
  assert.equal(valueInTimelineRange(45296, '2024-01-01', '2024-01-31'), true);
  assert.equal(valueInTimelineRange('not a date', '2024-01-01', undefined), false);
  assert.equal(valueInTimelineRange('not a date', undefined, undefined), true);
});

test('recognizeInkMath recognizes simple strokes and symbols', () => {
  assert.equal(recognizeInkMath([]), '');
  const line = (x1, y1, x2, y2) => ({ points: [{ x: x1, y: y1 }, { x: x2, y: y2 }] });
  const plus = recognizeInkMath([line(0.1, 0.5, 0.3, 0.5), line(0.2, 0.3, 0.2, 0.7)]);
  assert.equal(plus, '+');
  const equals = recognizeInkMath([line(0.1, 0.4, 0.3, 0.4), line(0.1, 0.6, 0.3, 0.6)]);
  assert.equal(equals, '=');
  const minus = recognizeInkMath([line(0.1, 0.5, 0.4, 0.5)]);
  assert.equal(minus, '-');
  const oval = recognizeInkMath([{
    points: [
      { x: 0.5, y: 0.2 }, { x: 0.7, y: 0.5 }, { x: 0.5, y: 0.8 },
      { x: 0.3, y: 0.5 }, { x: 0.5, y: 0.2 },
    ],
  }]);
  assert.equal(oval, '0');
  const expression = recognizeInkMath([
    line(0.1, 0.5, 0.25, 0.5),
    line(0.3, 0.5, 0.45, 0.5),
  ]);
  assert.equal(expression, '--');
});
