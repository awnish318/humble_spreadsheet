// Pure helpers for Excel-parity spreadsheet features: sheet error auditing,
// text case/trim transforms, enhanced range statistics, linear fill series,
// and matrix transpose. Kept dependency-free for both React UI and Node tests.

export type CellErrorMatch = {
  row: number;
  col: number;
  value: string;
};

export type TextTransformMode = "upper" | "lower" | "proper" | "trim";

export type EnhancedRangeStats = {
  count: number;
  numericCount: number;
  sum: number;
  avg: number;
  min: number;
  max: number;
};

const FORMULA_ERROR_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|ERROR!|SPILL!|CALC!|NULL!)$/;

/** Returns true if a cell value is a standard Excel formula error token. */
export function isCellErrorValue(value: unknown): boolean {
  if (typeof value !== "string") return false;
  return FORMULA_ERROR_RE.test(value.trim());
}

/**
 * Scans visible rows and pending edits for Excel formula error values,
 * returning matches sorted in row-major order.
 */
export function findSheetErrors(
  rows: unknown[][],
  edits: Record<string, unknown>,
  maxRows?: number,
  maxCols?: number,
): CellErrorMatch[] {
  const editCoords = Object.keys(edits).map((key) => {
    const sep = key.indexOf("_");
    if (sep < 0) return { r: -1, c: -1 };
    return {
      r: Number(key.slice(0, sep)),
      c: Number(key.slice(sep + 1)),
    };
  });
  const editMaxRow = editCoords.reduce((m, p) => (Number.isInteger(p.r) ? Math.max(m, p.r + 1) : m), 0);
  const editMaxCol = editCoords.reduce((m, p) => (Number.isInteger(p.c) ? Math.max(m, p.c + 1) : m), 0);
  const baseMaxCol = rows.reduce((m, row) => Math.max(m, Array.isArray(row) ? row.length : 0), 0);

  const boundRows = Math.max(0, maxRows ?? Math.max(rows.length, editMaxRow));
  const boundCols = Math.max(0, maxCols ?? Math.max(baseMaxCol, editMaxCol));

  const matches: CellErrorMatch[] = [];
  for (let r = 0; r < boundRows; r++) {
    for (let c = 0; c < boundCols; c++) {
      const key = `${r}_${c}`;
      const raw = key in edits ? edits[key] : rows[r]?.[c];
      if (isCellErrorValue(raw)) {
        matches.push({ row: r, col: c, value: String(raw).trim() });
      }
    }
  }
  return matches;
}

/** Applies Excel-like text transformations to a cell value. */
export function transformCellText(value: unknown, mode: TextTransformMode): string {
  const text = value === null || value === undefined ? "" : String(value);
  switch (mode) {
    case "upper":
      return text.toUpperCase();
    case "lower":
      return text.toLowerCase();
    case "proper":
      return text.toLowerCase().replace(/\b([a-z])/g, (ch) => ch.toUpperCase());
    case "trim":
      return text.trim().replace(/\s+/g, " ");
  }
}

/**
 * Computes Excel status bar statistics for a list of cell values:
 * non-empty count, numeric count, sum, average, min, and max.
 * Returns null if there are no numeric values (count is still tracked via non-empty check).
 */
export function computeRangeStats(values: unknown[]): EnhancedRangeStats | null {
  let count = 0;
  const nums: number[] = [];
  for (const raw of values) {
    if (raw === null || raw === undefined) continue;
    const text = String(raw).trim();
    if (text === "") continue;
    count++;
    const n = typeof raw === "number" ? raw : Number(text.replace(/,/g, ""));
    if (Number.isFinite(n)) nums.push(n);
  }
  if (nums.length === 0) return null;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;
  for (const n of nums) {
    sum += n;
    if (n < min) min = n;
    if (n > max) max = n;
  }
  return {
    count,
    numericCount: nums.length,
    sum,
    avg: sum / nums.length,
    min,
    max,
  };
}

/**
 * Builds a linear numeric fill series starting at `startValue`.
 * Non-finite inputs return an array repeating `startValue`.
 */
export function buildFillSeriesValues(
  startValue: unknown,
  count: number,
  step = 1,
): Array<number | string> {
  const len = Math.max(0, Math.floor(count));
  if (len === 0) return [];
  const startNum = typeof startValue === "number" ? startValue : Number(String(startValue ?? "").trim());
  const validStart = String(startValue ?? "").trim() !== "" && Number.isFinite(startNum);
  const validStep = Number.isFinite(step) ? step : 1;

  if (validStart) {
    const out: number[] = [];
    for (let i = 0; i < len; i++) {
      const next = startNum + i * validStep;
      out.push(Number.isInteger(next) ? next : Number(next.toFixed(10)));
    }
    return out;
  }

  // Handle text values with a trailing integer (e.g. "Item 1" -> "Item 2").
  const text = startValue === null || startValue === undefined ? "" : String(startValue);
  const trailingMatch = text.match(/^(.*?)(\d+)$/);
  if (trailingMatch) {
    const prefix = trailingMatch[1];
    const base = Number(trailingMatch[2]);
    const width = trailingMatch[2].length;
    const out: string[] = [];
    for (let i = 0; i < len; i++) {
      const next = Math.round(base + i * validStep);
      const formatted = next >= 0 && trailingMatch[2].startsWith("0")
        ? String(next).padStart(width, "0")
        : String(next);
      out.push(`${prefix}${formatted}`);
    }
    return out;
  }

  return Array.from({ length: len }, () => text);
}

/** Transposes a rectangular 2D matrix (swaps rows and columns). */
export function transposeMatrix<T>(matrix: T[][]): T[][] {
  if (matrix.length === 0) return [];
  const maxCols = matrix.reduce((m, row) => Math.max(m, row.length), 0);
  const out: T[][] = [];
  for (let c = 0; c < maxCols; c++) {
    const nextRow: T[] = [];
    for (let r = 0; r < matrix.length; r++) {
      nextRow.push(matrix[r][c]);
    }
    out.push(nextRow);
  }
  return out;
}

export type SortLevel = {
  col: number;
  direction: "ASC" | "DESC";
};

/**
 * Computes a stable sorted row-index permutation for rows `[startRow, rowCount)`
 * across multiple sort columns in priority order. Blank cells always sort last.
 */
export function multiLevelSortIndices(
  rowCount: number,
  startRow: number,
  levels: SortLevel[],
  getCellText: (row: number, col: number) => string,
): number[] {
  const start = Math.max(0, Math.min(rowCount, Math.floor(startRow)));
  const indices = Array.from({ length: Math.max(0, rowCount - start) }, (_, i) => start + i);
  if (levels.length === 0 || indices.length <= 1) return indices;

  indices.sort((a, b) => {
    for (const level of levels) {
      const sa = getCellText(a, level.col).trim();
      const sb = getCellText(b, level.col).trim();
      if (sa === "" && sb === "") continue;
      if (sa === "") return 1;
      if (sb === "") return -1;
      const na = Number(sa.replace(/,/g, ""));
      const nb = Number(sb.replace(/,/g, ""));
      const cmp = Number.isFinite(na) && Number.isFinite(nb)
        ? na - nb
        : sa.localeCompare(sb, undefined, { numeric: true, sensitivity: "base" });
      if (cmp !== 0) return level.direction === "ASC" ? cmp : -cmp;
    }
    return a - b;
  });
  return indices;
}

export type GoalSeekResult = {
  converged: boolean;
  x: number;
  fx: number;
  error: number;
  iterations: number;
};

/**
 * Numerically solves `evalAt(x) = target` using a damped secant/Newton solver
 * with finite-difference fallback. Returns the best value found even if max
 * iterations are hit.
 */
export function solveGoalSeek(
  evalAt: (x: number) => number,
  target: number,
  initialGuess = 0,
  options?: { tolerance?: number; maxIterations?: number },
): GoalSeekResult {
  const tol = options?.tolerance ?? 1e-6;
  const maxIter = options?.maxIterations ?? 120;
  let x = Number.isFinite(initialGuess) ? initialGuess : 0;
  let bestX = x;
  let bestFx = evalAt(x);
  let bestErr = Number.isFinite(bestFx) ? Math.abs(bestFx - target) : Infinity;

  if (bestErr <= tol) {
    return { converged: true, x: bestX, fx: bestFx, error: bestErr, iterations: 0 };
  }

  let prevX = x === 0 ? 1 : x * 1.05;
  let prevFx = evalAt(prevX);
  let iterations = 0;

  for (let i = 1; i <= maxIter; i++) {
    iterations = i;
    const fx = evalAt(x);
    if (!Number.isFinite(fx)) {
      // Nudge back toward best known point.
      x = (x + bestX) / 2;
      continue;
    }
    const err = Math.abs(fx - target);
    if (err < bestErr) {
      bestErr = err;
      bestX = x;
      bestFx = fx;
    }
    if (err <= tol) {
      return { converged: true, x, fx, error: err, iterations: i };
    }

    // Secant slope with finite-difference fallback if step collapsed.
    let slope = 0;
    if (Number.isFinite(prevFx) && Math.abs(x - prevX) > 1e-12) {
      slope = (fx - prevFx) / (x - prevX);
    }
    if (!Number.isFinite(slope) || Math.abs(slope) < 1e-12) {
      const h = Math.max(1e-5, Math.abs(x) * 1e-5);
      const fPlus = evalAt(x + h);
      const fMinus = evalAt(x - h);
      if (Number.isFinite(fPlus) && Number.isFinite(fMinus)) {
        slope = (fPlus - fMinus) / (2 * h);
      } else if (Number.isFinite(fPlus)) {
        slope = (fPlus - fx) / h;
      }
    }
    if (!Number.isFinite(slope) || Math.abs(slope) < 1e-12) {
      break;
    }

    let step = (fx - target) / slope;
    const maxStep = Math.max(100, Math.abs(x) * 10);
    if (Math.abs(step) > maxStep) step = Math.sign(step) * maxStep;

    let nextX = x - step;
    // Simple backtracking if step dramatically worsens error.
    let nextFx = evalAt(nextX);
    if (!Number.isFinite(nextFx) || Math.abs(nextFx - target) > err * 10 + 1) {
      for (let k = 0; k < 6; k++) {
        step *= 0.5;
        nextX = x - step;
        nextFx = evalAt(nextX);
        if (Number.isFinite(nextFx) && Math.abs(nextFx - target) <= err) break;
      }
    }

    prevX = x;
    prevFx = fx;
    x = nextX;
  }

  return {
    converged: bestErr <= tol,
    x: bestX,
    fx: bestFx,
    error: bestErr,
    iterations,
  };
}
