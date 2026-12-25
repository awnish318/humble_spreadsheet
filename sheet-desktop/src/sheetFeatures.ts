// Pure local helpers that power the Excel-like Insert features: range parsing,
// PivotTable calculation, chart series extraction, sparkline placement and
// field-value lookup for slicers/timelines. Kept framework-free so both the
// React UI and Node tests can import it directly.

import { detectCurrentRegion, type SimpleCellRect } from "./localExtras.ts";

export type Rect = SimpleCellRect;

export type CellSource = {
  rows: unknown[][];
  edits: Record<string, unknown>;
};

function toFiniteNumber(raw: unknown): number | null {
  if (typeof raw === "number") return Number.isFinite(raw) ? raw : null;
  if (typeof raw === "boolean" || raw === null || raw === undefined) return null;
  const text = String(raw).trim();
  if (!text) return null;
  const cleaned = text.replace(/^[$€£¥]\s*/, "").replace(/,/g, "");
  const percent = cleaned.endsWith("%");
  const n = Number(percent ? cleaned.slice(0, -1) : cleaned);
  if (!Number.isFinite(n) || Number.isNaN(n)) return null;
  return percent ? n / 100 : n;
}

function cellText(raw: unknown): string {
  if (raw === null || raw === undefined) return "";
  return String(raw).trim();
}

export function colName(index: number): string {
  let n = Math.max(0, Math.floor(index));
  let out = "";
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

export function parseRectRef(ref?: string | null): Rect | null {
  if (!ref) return null;
  let raw = ref.trim().replace(/^=/, "");
  const sheetMatch = raw.match(/^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/);
  if (sheetMatch) raw = sheetMatch[3].trim();
  raw = raw.replace(/\$/g, "");
  const m = raw.match(/^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/);
  if (!m) return null;
  const colIndex = (letters: string) => {
    let n = 0;
    for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  };
  const c1 = colIndex(m[1]);
  const r1 = Number(m[2]) - 1;
  const c2 = m[3] ? colIndex(m[3]) : c1;
  const r2 = m[4] ? Number(m[4]) - 1 : r1;
  if (![r1, c1, r2, c2].every((n) => Number.isInteger(n) && n >= 0)) return null;
  return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
}

export function parseCellRef(ref?: string | null): { row: number; col: number } | null {
  const rect = parseRectRef(ref);
  return rect ? { row: rect.r1, col: rect.c1 } : null;
}

export function rectToRef(rect: Rect, withSheet?: string): string {
  const start = `${colName(rect.c1)}${rect.r1 + 1}`;
  const end = `${colName(rect.c2)}${rect.r2 + 1}`;
  const body = rect.r1 === rect.r2 && rect.c1 === rect.c2 ? start : `${start}:${end}`;
  return withSheet ? `${withSheet}!${body}` : body;
}

export function cellValueAt(source: CellSource, row: number, col: number): unknown {
  const key = `${row}_${col}`;
  return key in source.edits ? source.edits[key] : source.rows[row]?.[col];
}

export function usedBounds(rows: unknown[][], edits: Record<string, unknown>): Rect {
  let maxRow = Math.max(0, rows.length - 1);
  let maxCol = Math.max(0, rows.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0) - 1);
  for (const [key, value] of Object.entries(edits)) {
    if (cellText(value) === "") continue;
    const sep = key.indexOf("_");
    if (sep < 0) continue;
    const r = Number(key.slice(0, sep));
    const c = Number(key.slice(sep + 1));
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) continue;
    maxRow = Math.max(maxRow, r);
    maxCol = Math.max(maxCol, c);
  }
  return { r1: 0, c1: 0, r2: maxRow, c2: maxCol };
}

export function currentRegionRect(source: CellSource, row: number, col: number): Rect {
  return detectCurrentRegion(source.rows, source.edits, row, col);
}

export function readMatrix(source: CellSource, rect: Rect): unknown[][] {
  const maxCells = 20000;
  if ((rect.r2 - rect.r1 + 1) * (rect.c2 - rect.c1 + 1) > maxCells) {
    throw new Error("Range is too large for a local preview (limit 20,000 cells)");
  }
  const out: unknown[][] = [];
  for (let r = rect.r1; r <= rect.r2; r++) {
    const row: unknown[] = [];
    for (let c = rect.c1; c <= rect.c2; c++) row.push(cellValueAt(source, r, c));
    out.push(row);
  }
  return out;
}

function extractTable(source: CellSource, rect: Rect): { headers: string[]; dataRows: unknown[][]; hasHeader: boolean } {
  const matrix = readMatrix(source, rect);
  const width = rect.c2 - rect.c1 + 1;
  if (matrix.length === 0) return { headers: [], dataRows: [], hasHeader: false };
  if (matrix.every((row) => row.every((cell) => cellText(cell) === ""))) {
    return { headers: [], dataRows: [], hasHeader: false };
  }
  if (matrix.length === 1) {
    return {
      headers: Array.from({ length: width }, (_, i) => colName(rect.c1 + i)),
      dataRows: matrix,
      hasHeader: false,
    };
  }
  const headers = Array.from({ length: width }, (_, i) => cellText(matrix[0]?.[i]) || colName(rect.c1 + i));
  return { headers, dataRows: matrix.slice(1), hasHeader: true };
}

export function getFieldNames(source: CellSource, rect: Rect): string[] {
  try {
    return extractTable(source, rect).headers;
  } catch {
    return [];
  }
}

export function getFieldNamesForRef(source: CellSource, ref: string): string[] {
  const rect = parseRectRef(ref);
  if (!rect) return [];
  return getFieldNames(source, rect);
}

function resolveFieldIndex(field: string, headers: string[], rect: Rect): number {
  const clean = field.trim();
  const lower = clean.toLowerCase();
  let idx = headers.findIndex((h) => h.trim().toLowerCase() === lower);
  if (idx >= 0) return idx;
  idx = headers.findIndex((_, i) => colName(rect.c1 + i).toLowerCase() === lower);
  if (idx >= 0) return idx;
  return -1;
}

type AggKind = "sum" | "count" | "average" | "min" | "max";

const AGG_LABEL: Record<AggKind, string> = {
  sum: "Sum",
  count: "Count",
  average: "Average",
  min: "Min",
  max: "Max",
};

function parseValueSpec(rawSpec: string, headers: string[], rect: Rect, dataRows: unknown[][]): { fieldIdx: number; agg: AggKind; label: string } {
  let agg: AggKind | null = null;
  let field = rawSpec.trim();
  const m = field.match(/^(sum|count|average|avg|min|max)\s+of\s+(.+)$/i);
  if (m) {
    const word = m[1].toLowerCase();
    agg = word === "avg" ? "average" : (word as AggKind);
    field = m[2].trim();
  }
  const fieldIdx = resolveFieldIndex(field, headers, rect);
  if (fieldIdx < 0) throw new Error(`Unknown value field "${field}"`);
  if (!agg) {
    const nums = dataRows.map((row) => toFiniteNumber(row[fieldIdx])).filter((n): n is number => n !== null);
    agg = nums.length > 0 ? "sum" : "count";
  }
  return { fieldIdx, agg, label: `${AGG_LABEL[agg]} of ${headers[fieldIdx]}` };
}

function applyAgg(values: unknown[], agg: AggKind): number {
  if (agg === "count") return values.filter((v) => cellText(v) !== "").length;
  const nums = values.map(toFiniteNumber).filter((n): n is number => n !== null);
  if (nums.length === 0) return 0;
  if (agg === "sum") return normalizeNumber(nums.reduce((a, b) => a + b, 0));
  if (agg === "average") return normalizeNumber(nums.reduce((a, b) => a + b, 0) / nums.length);
  if (agg === "min") return Math.min(...nums);
  return Math.max(...nums);
}

function normalizeNumber(n: number): number {
  if (!Number.isFinite(n)) return 0;
  return Number.isInteger(n) ? n : Number(n.toFixed(6));
}

export type PivotBuildInput = {
  sourceRef?: string;
  locationRef?: string;
  rows: string[];
  columns?: string[];
  values: string[];
  filters?: string[];
  fallbackRect?: Rect;
  fallbackCell?: { row: number; col: number };
};

export type PivotBuildSuccess = {
  ok: true;
  output: unknown[][];
  outputColumns: string[];
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  edits: Record<string, unknown>;
  sourceRect: Rect;
};

export type PivotBuildResult = PivotBuildSuccess | { ok: false; error: string };

export function buildPivotTable(source: CellSource, input: PivotBuildInput): PivotBuildResult {
  try {
    const sourceRect = parseRectRef(input.sourceRef) ?? input.fallbackRect ?? currentRegionRect(source, input.fallbackCell?.row ?? 0, input.fallbackCell?.col ?? 0);
    const location = parseCellRef(input.locationRef) ?? input.fallbackCell ?? { row: 0, col: input.fallbackRect ? input.fallbackRect.c2 + 2 : 0 };
    const startRow = Math.max(0, location.row);
    const startCol = Math.max(0, location.col);
    const { headers, dataRows } = extractTable(source, sourceRect);
    if (headers.length === 0 || dataRows.length === 0) {
      return { ok: false, error: "Source range has no data rows to summarize" };
    }

    let rowFields = input.rows.map((f) => f.trim()).filter(Boolean);
    let colFields = (input.columns || []).map((f) => f.trim()).filter(Boolean);
    let valueSpecsRaw = input.values.map((f) => f.trim()).filter(Boolean);
    if (rowFields.length === 0 && colFields.length === 0 && valueSpecsRaw.length === 0) {
      rowFields = [headers[0]];
    }
    if (valueSpecsRaw.length === 0) {
      const used = new Set<number>();
      for (const f of [...rowFields, ...colFields]) {
        const idx = resolveFieldIndex(f, headers, sourceRect);
        if (idx >= 0) used.add(idx);
      }
      let pick = -1;
      for (let c = 0; c < headers.length && pick < 0; c++) {
        if (used.has(c)) continue;
        if (dataRows.some((row) => toFiniteNumber(row[c]) !== null)) pick = c;
      }
      if (pick < 0) {
        for (let c = 0; c < headers.length && pick < 0; c++) if (!used.has(c)) pick = c;
      }
      if (pick < 0) pick = 0;
      valueSpecsRaw = [`${headers[pick]}`];
    }

    const rowIdx = rowFields.map((f) => {
      const idx = resolveFieldIndex(f, headers, sourceRect);
      if (idx < 0) throw new Error(`Unknown row field "${f}"`);
      return idx;
    });
    const colIdx = colFields.map((f) => {
      const idx = resolveFieldIndex(f, headers, sourceRect);
      if (idx < 0) throw new Error(`Unknown column field "${f}"`);
      return idx;
    });
    const valueSpecs = valueSpecsRaw.map((spec) => parseValueSpec(spec, headers, sourceRect, dataRows));

    let rowsAfterFilter = dataRows;
    for (const filter of (input.filters || []).map((f) => f.trim()).filter(Boolean)) {
      const separator = filter.includes("=") ? "=" : filter.includes(":") ? ":" : null;
      if (!separator) continue;
      const idx = filter.indexOf(separator);
      const field = filter.slice(0, idx).trim();
      const wanted = filter.slice(idx + 1).trim().toLowerCase();
      const fieldIdx = resolveFieldIndex(field, headers, sourceRect);
      if (fieldIdx < 0) throw new Error(`Unknown filter field "${field}"`);
      rowsAfterFilter = rowsAfterFilter.filter((row) => cellText(row[fieldIdx]).toLowerCase() === wanted);
    }
    if (rowsAfterFilter.length === 0) {
      return { ok: false, error: "No data rows match the PivotTable filters" };
    }

    const rowKeys = new Map<string, { labels: string[]; rows: unknown[][] }>();
    const colGroups = new Map<string, string[]>();
    if (colIdx.length === 0) colGroups.set("", []);

    for (const row of rowsAfterFilter) {
      const labels = rowIdx.map((i) => cellText(row[i]) || "(blank)");
      const key = labels.join("\u0001");
      let entry = rowKeys.get(key);
      if (!entry) { entry = { labels, rows: [] }; rowKeys.set(key, entry); }
      entry.rows.push(row);
      if (colIdx.length > 0) {
        const colLabels = colIdx.map((i) => cellText(row[i]) || "(blank)");
        const colKey = colLabels.join("\u0001");
        if (!colGroups.has(colKey)) colGroups.set(colKey, colLabels);
      }
    }

    const sortLabels = (a: string[], b: string[]) => {
      for (let i = 0; i < Math.min(a.length, b.length); i++) {
        const cmp = a[i].localeCompare(b[i], undefined, { numeric: true, sensitivity: "base" });
        if (cmp !== 0) return cmp;
      }
      return a.length - b.length;
    };
    const sortedRowEntries = Array.from(rowKeys.values()).sort((a, b) => sortLabels(a.labels, b.labels));
    const sortedColGroups = Array.from(colGroups.values()).sort(sortLabels);

    const outputColumns: string[] = [
      ...rowFields.map((f) => {
        const idx = resolveFieldIndex(f, headers, sourceRect);
        return idx >= 0 ? headers[idx] : f;
      }),
      ...sortedColGroups.flatMap((cg) => valueSpecs.map((vs) => (cg.length ? `${cg.join(" / ")} — ${vs.label}` : vs.label))),
    ];

    const output: unknown[][] = [outputColumns];
    for (const entry of sortedRowEntries) {
      const outRow: unknown[] = [...entry.labels];
      for (const cg of sortedColGroups) {
        const colKey = cg.join("\u0001");
        const matching = entry.rows.filter((row) => {
          if (colIdx.length === 0) return true;
          return colIdx.map((i) => cellText(row[i]) || "(blank)").join("\u0001") === colKey;
        });
        for (const spec of valueSpecs) {
          outRow.push(applyAgg(matching.map((row) => row[spec.fieldIdx]), spec.agg));
        }
      }
      output.push(outRow);
    }

    const edits: Record<string, unknown> = {};
    for (let r = 0; r < output.length; r++) {
      for (let c = 0; c < output[r].length; c++) {
        const v = output[r][c];
        edits[`${startRow + r}_${startCol + c}`] = v === null || v === undefined ? "" : v;
      }
    }

    return {
      ok: true,
      output,
      outputColumns,
      startRow,
      startCol,
      endRow: startRow + output.length - 1,
      endCol: startCol + outputColumns.length - 1,
      edits,
      sourceRect,
    };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export type PivotRecommendation = {
  name: string;
  sourceRef: string;
  locationRef: string;
  rows: string[];
  values: string[];
};

export function buildPivotRecommendations(source: CellSource, sourceRect: Rect, startRow = 0, startCol = 0): PivotRecommendation[] {
  let table: { headers: string[]; dataRows: unknown[][] };
  try {
    table = extractTable(source, sourceRect);
  } catch {
    return [];
  }
  const { headers, dataRows } = table;
  if (headers.length === 0 || dataRows.length === 0) return [];
  const numericCols: number[] = [];
  const textCols: number[] = [];
  for (let c = 0; c < headers.length; c++) {
    const values = dataRows.map((row) => row[c]).filter((v) => cellText(v) !== "");
    if (values.length === 0) continue;
    const nums = values.filter((v) => toFiniteNumber(v) !== null).length;
    if (nums > 0 && nums >= values.length * 0.6) numericCols.push(c);
    else textCols.push(c);
  }
  const rowField = headers[textCols[0] ?? 0] ?? headers[0];
  const numericPick = numericCols.find((c) => headers[c] !== rowField) ?? numericCols[0];
  const numericField = numericPick !== undefined ? headers[numericPick] : null;
  const fallbackCountField = headers[textCols[0] ?? 0] ?? headers[0];
  const sourceRef = rectToRef(sourceRect);
  const locationRef = rectToRef({ r1: startRow, c1: startCol, r2: startRow, c2: startCol });
  const recs: PivotRecommendation[] = [];
  if (numericField) {
    recs.push({
      name: `Sum of ${numericField} by ${rowField}`,
      sourceRef,
      locationRef,
      rows: [rowField],
      values: [`Sum of ${numericField}`],
    });
  }
  recs.push({
    name: `Count by ${rowField}`,
    sourceRef,
    locationRef,
    rows: [rowField],
    values: [`Count of ${fallbackCountField}`],
  });
  if (numericField) {
    recs.push({
      name: `Average of ${numericField} by ${rowField}`,
      sourceRef,
      locationRef,
      rows: [rowField],
      values: [`Average of ${numericField}`],
    });
  }
  // De-duplicate names while keeping three entries.
  const seen = new Set<string>();
  return recs.filter((r) => (seen.has(r.name) ? false : (seen.add(r.name), true))).slice(0, 3);
}

export type BuiltChartSeries = {
  name: string;
  categories: string[];
  values: Array<number | null>;
  categoryRef?: string;
  valueRef?: string;
};

export type BuiltChart = {
  series: BuiltChartSeries[];
  title?: string;
};

function rowLooksLikeHeader(row: unknown[]): boolean {
  const nonEmpty = row.filter((v) => cellText(v) !== "");
  if (nonEmpty.length === 0) return false;
  return nonEmpty.some((v) => toFiniteNumber(v) === null);
}

export function buildChartFromMatrix(matrix: unknown[][], chartType?: string): BuiltChart | { error: string } {
  if (matrix.length === 0 || matrix[0].length === 0) return { error: "Data range is empty" };
  const width = Math.max(...matrix.map((r) => r.length));
  if (width === 0) return { error: "Data range is empty" };
  const hasHeader = matrix.length >= 2 && rowLooksLikeHeader(matrix[0] || []);
  const dataRows = hasHeader ? matrix.slice(1) : matrix;
  if (dataRows.length === 0) return { error: "Data range has no values" };
  const headerNames = Array.from({ length: width }, (_, i) =>
    hasHeader ? cellText(matrix[0]?.[i]) || `Series ${i + 1}` : `Series ${i + 1}`
  );

  const firstColHasText = width > 1 && dataRows.some((row) => cellText(row[0]) !== "" && toFiniteNumber(row[0]) === null);
  const series: BuiltChartSeries[] = [];

  if (firstColHasText) {
    const categories = dataRows.map((row) => cellText(row[0]));
    for (let c = 1; c < width; c++) {
      const values = dataRows.map((row) => toFiniteNumber(row[c]));
      if (!values.some((v) => v !== null)) continue;
      series.push({
        name: headerNames[c] || `Series ${series.length + 1}`,
        categories: [...categories],
        values,
      });
    }
  } else {
    for (let c = 0; c < width; c++) {
      const values = dataRows.map((row) => toFiniteNumber(row[c]));
      if (!values.some((v) => v !== null)) continue;
      series.push({
        name: headerNames[c] || `Series ${series.length + 1}`,
        categories: dataRows.map((_, i) => String(i + 1)),
        values,
      });
    }
  }

  if (series.length === 0) return { error: "No numeric values found in range" };
  if (chartType === "pie" || chartType === "map") {
    return { series: [series[0]] };
  }
  return { series };
}

export function buildChartFromRange(source: CellSource, ref: string, chartType?: string): BuiltChart | { error: string } {
  const rect = parseRectRef(ref);
  if (!rect) return { error: "Enter a valid data range such as A1:B10" };
  let matrix: unknown[][];
  try {
    matrix = readMatrix(source, rect);
  } catch (err) {
    return { error: err instanceof Error ? err.message : String(err) };
  }
  const built = buildChartFromMatrix(matrix, chartType);
  if ("error" in built) return built;
  const hasHeader = matrix.length >= 2 && rowLooksLikeHeader(matrix[0] || []);
  const dataStart = hasHeader ? rect.r1 + 1 : rect.r1;
  const width = rect.c2 - rect.c1 + 1;
  const firstColHasText = width > 1 && matrix.slice(hasHeader ? 1 : 0).some((row) => cellText(row[0]) !== "" && toFiniteNumber(row[0]) === null);
  if (firstColHasText) {
    const catRange = `${colName(rect.c1)}${dataStart + 1}:${colName(rect.c1)}${rect.r2 + 1}`;
    built.series.forEach((s, i) => {
      const c = rect.c1 + 1 + i;
      s.categoryRef = catRange;
      s.valueRef = `${colName(c)}${dataStart + 1}:${colName(c)}${rect.r2 + 1}`;
    });
  } else {
    built.series.forEach((s, i) => {
      const c = rect.c1 + i;
      s.valueRef = `${colName(c)}${dataStart + 1}:${colName(c)}${rect.r2 + 1}`;
    });
  }
  return built;
}

export type SparklinePlacement = {
  row: number;
  col: number;
  values: number[];
};

export function resolveSparklineCells(source: CellSource, def: { dataRef: string; locationRef: string }): SparklinePlacement[] {
  const dataRect = parseRectRef(def.dataRef);
  const locRect = parseRectRef(def.locationRef);
  if (!dataRect || !locRect) return [];
  let matrix: unknown[][];
  try {
    matrix = readMatrix(source, dataRect);
  } catch {
    return [];
  }
  const locRows = locRect.r2 - locRect.r1 + 1;
  const dataRows = dataRect.r2 - dataRect.r1 + 1;
  const dataCols = dataRect.c2 - dataRect.c1 + 1;
  if (locRows > 1 && dataCols >= 2 && dataRows === locRows) {
    const placements: SparklinePlacement[] = [];
    for (let i = 0; i < locRows; i++) {
      const values = (matrix[i] || []).map(toFiniteNumber).filter((n): n is number => n !== null);
      if (values.length > 0) placements.push({ row: locRect.r1 + i, col: locRect.c1, values });
    }
    return placements;
  }
  const values: number[] = [];
  for (const row of matrix) {
    for (const cell of row) {
      const n = toFiniteNumber(cell);
      if (n !== null) values.push(n);
    }
  }
  return values.length > 0 ? [{ row: locRect.r1, col: locRect.c1, values }] : [];
}

export function uniqueFieldValues(source: CellSource, rect: Rect, field: string): string[] {
  let table: { headers: string[]; dataRows: unknown[][] };
  try {
    table = extractTable(source, rect);
  } catch {
    return [];
  }
  const idx = resolveFieldIndex(field, table.headers, rect);
  if (idx < 0) return [];
  const seen = new Set<string>();
  const out: string[] = [];
  for (const row of table.dataRows) {
    const text = cellText(row[idx]);
    if (!text || seen.has(text)) continue;
    seen.add(text);
    out.push(text);
  }
  return out.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" }));
}

/** Normalize a date-like cell value into epoch milliseconds for timeline filters. */
export function parseTimelineDate(raw: unknown): number | null {
  if (typeof raw === "number") {
    if (!Number.isFinite(raw)) return null;
    // Treat plausible Excel serial numbers as dates (1900 date system).
    if (raw > 20000 && raw < 80000) return (raw - 25569) * 86400000;
    return raw;
  }
  if (raw instanceof Date) {
    const t = raw.getTime();
    return Number.isFinite(t) ? t : null;
  }
  const text = cellText(raw);
  if (!text) return null;
  if (/^\d{4}$/.test(text)) return Date.parse(`${text}-01-01T00:00:00Z`);
  if (/^\d{4}-\d{1,2}$/.test(text)) return Date.parse(`${text}-01T00:00:00Z`);
  const t = Date.parse(text);
  return Number.isFinite(t) ? t : null;
}

/** Check whether a cell date falls inside an optional inclusive timeline range. */
export function valueInTimelineRange(raw: unknown, start?: string, end?: string): boolean {
  const from = start?.trim() ? parseTimelineDate(start) : null;
  const to = end?.trim() ? parseTimelineDate(end) : null;
  if (from === null && to === null) return true;
  const value = parseTimelineDate(raw);
  if (value === null) return false;
  if (from !== null && value < from) return false;
  if (to !== null && value > to) return false;
  return true;
}

export function defaultVisualLocation(source: CellSource, rect: Rect, row: number, col: number): string {
  const targetCol = Math.min(Math.max(col + 6, rect.c2 + 2), Math.max(rect.c2 + 6, col + 6));
  void source;
  return rectToRef({ r1: row, c1: targetCol, r2: row, c2: targetCol });
}

export function recognizeInkMath(strokes: Array<{ points: Array<{ x: number; y: number }> }>): string {
  if (strokes.length === 0) return "";
  type Bounds = { minX: number; maxX: number; minY: number; maxY: number };
  const boundsOf = (pts: Array<{ x: number; y: number }>): Bounds => ({
    minX: Math.min(...pts.map((p) => p.x)),
    maxX: Math.max(...pts.map((p) => p.x)),
    minY: Math.min(...pts.map((p) => p.y)),
    maxY: Math.max(...pts.map((p) => p.y)),
  });
  const items = strokes
    .filter((s) => s.points.length > 0)
    .map((s) => ({ pts: s.points, box: boundsOf(s.points) }));
  if (items.length === 0) return "";

  // Cluster strokes horizontally by overlapping x-extents (a glyph may use
  // several strokes). Order glyphs left-to-right.
  const sorted = [...items].sort((a, b) => a.box.minX - b.box.minX);
  const clusters: typeof items[] = [];
  for (const item of sorted) {
    const last = clusters[clusters.length - 1];
    if (last) {
      const lastMaxX = Math.max(...last.map((s) => s.box.maxX));
      const overlap = Math.min(lastMaxX, item.box.maxX) - Math.max(Math.min(...last.map((s) => s.box.minX)), item.box.minX);
      const lastWidth = Math.max(0.001, lastMaxX - Math.min(...last.map((s) => s.box.minX)));
      if (overlap > -lastWidth * 0.15) {
        last.push(item);
        continue;
      }
    }
    clusters.push([item]);
  }

  const classifyCluster = (cluster: typeof items): string => {
    if (cluster.length === 1) {
      const { pts, box } = cluster[0];
      const w = Math.max(0.001, box.maxX - box.minX);
      const h = Math.max(0.001, box.maxY - box.minY);
      const start = pts[0], end = pts[pts.length - 1];
      const closed = Math.hypot(end.x - start.x, end.y - start.y) < Math.max(w, h) * 0.35;
      if (closed && Math.max(w, h) / Math.min(w, h) < 2.2) return "0";
      if (h > w * 1.7) {
        const xs = pts.map((p) => p.x);
        const spread = (Math.max(...xs) - Math.min(...xs)) / w;
        return spread < 0.75 ? "1" : "/";
      }
      if (w > h * 1.8) return "-";
      return "1";
    }
    if (cluster.length === 2) {
      const [a, b] = cluster;
      const aw = a.box.maxX - a.box.minX;
      const ah = a.box.maxY - a.box.minY;
      const bw = b.box.maxX - b.box.minX;
      const bh = b.box.maxY - b.box.minY;
      const aHorizontal = aw > ah * 1.6;
      const bHorizontal = bw > bh * 1.6;
      const aVertical = ah > aw * 1.4;
      const bVertical = bh > bw * 1.4;
      if (aHorizontal && bHorizontal) return "=";
      if ((aHorizontal && bVertical) || (bHorizontal && aVertical)) return "+";
      return "8";
    }
    if (cluster.length === 3) {
      const horizontal = cluster.filter((s) => s.box.maxX - s.box.minX > (s.box.maxY - s.box.minY) * 1.4);
      if (horizontal.length === 3) return "≡";
    }
    return "?";
  };
  return clusters.map(classifyCluster).join("");
}
