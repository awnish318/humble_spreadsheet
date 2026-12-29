import { formatExcelNumber } from "./numberFormat";
export { FORMULA_FUNCTIONS, FORMULA_FUNCTION_MAP } from "./formulaFunctions";
export type { FormulaFunctionInfo, FormulaFunctionCategory } from "./formulaFunctions";


export type ColumnMeta = {
  name: string;
  data_type?: string;
};

export type FormulaError = { __formulaError: string; message: string };
export type RangeValue = {
  __range: true;
  cells: FormulaValue[][];
  sheetName?: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
};
export type FormulaScalar = number | string | boolean | null;
export type FormulaValue = FormulaScalar | FormulaError | RangeValue;

export type EvalSheet = {
  name?: string;
  rows: unknown[][];
  columns?: ColumnMeta[];
  edits: Record<string, unknown>;
  unavailableReason?: string;
};

export type EvalContext = {
  rows: unknown[][];
  columns: ColumnMeta[];
  edits: Record<string, unknown>;
  sheetName?: string;
  resolveSheet?: (name: string) => EvalSheet | null;
  namedRanges?: Record<string, string>;
  currentRow?: number;
  currentCol?: number;
};

export type ParsedCellRef = {
  col: number;
  row: number;
  colAbs: boolean;
  rowAbs: boolean;
};

const MAX_COL = 16383; // XFD
const MAX_ROW = 1048575;

export function isFormulaError(v: unknown): v is FormulaError {
  return !!v && typeof v === "object" && "__formulaError" in (v as Record<string, unknown>);
}

export function isRangeValue(v: unknown): v is RangeValue {
  return !!v && typeof v === "object" && "__range" in (v as Record<string, unknown>);
}

export function formulaError(code: string, message?: string): FormulaError {
  return { __formulaError: code, message: message || code };
}

export function colIndexToLetter(index: number): string {
  let n = index;
  let letter = "";
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

export function letterToColIndex(letters: string): number {
  let result = 0;
  for (let i = 0; i < letters.length; i++) {
    result = result * 26 + (letters.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function parseCellRef(text: string): ParsedCellRef | null {
  const m = text.trim().match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/);
  if (!m) return null;
  const col = letterToColIndex(m[2].toUpperCase());
  const row = Number(m[4]) - 1;
  if (!Number.isFinite(row) || row < 0 || col < 0 || col > MAX_COL || row > MAX_ROW) return null;
  return { col, row, colAbs: m[1] === "$", rowAbs: m[3] === "$" };
}

export function cellKey(row: number, col: number): string {
  return `${row}_${col}`;
}

export function getCellRaw(sheet: { rows: unknown[][]; edits: Record<string, unknown> }, row: number, col: number): unknown {
  if (row < 0 || col < 0) return "";
  const key = cellKey(row, col);
  if (key in sheet.edits) return sheet.edits[key];
  return sheet.rows[row]?.[col];
}

type TokenKind = "num" | "str" | "ident" | "sheet" | "op" | "lparen" | "rparen" | "comma" | "colon" | "err";
type Token = { kind: TokenKind; value: string; start: number; end: number };

function tokenize(input: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < input.length) {
    const ch = input[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    const start = i;
    if (ch === '"') {
      let j = i + 1;
      let value = "";
      let closed = false;
      while (j < input.length) {
        if (input[j] === '"') {
          if (input[j + 1] === '"') {
            value += '"';
            j += 2;
            continue;
          }
          closed = true;
          j++;
          break;
        }
        value += input[j++];
      }
      if (!closed) {
        tokens.push({ kind: "err", value: "#VALUE!", start, end: input.length });
        break;
      }
      tokens.push({ kind: "str", value, start, end: j });
      i = j;
      continue;
    }
    // Quoted sheet name: 'My Sheet'!
    if (ch === "'") {
      let j = i + 1;
      let name = "";
      let closed = false;
      while (j < input.length) {
        if (input[j] === "'") {
          if (input[j + 1] === "'") {
            name += "'";
            j += 2;
            continue;
          }
          closed = true;
          j++;
          break;
        }
        name += input[j++];
      }
      if (closed && input[j] === "!") {
        tokens.push({ kind: "sheet", value: name, start, end: j + 1 });
        i = j + 1;
        continue;
      }
      tokens.push({ kind: "err", value: "#NAME?", start, end: j });
      i = j;
      continue;
    }
    // Unquoted sheet prefix: Sheet2!
    const sheetMatch = input.slice(i).match(/^([A-Za-z_][A-Za-z0-9_.]*)!/);
    if (sheetMatch) {
      tokens.push({ kind: "sheet", value: sheetMatch[1], start, end: i + sheetMatch[0].length });
      i += sheetMatch[0].length;
      continue;
    }
    const numMatch = input.slice(i).match(/^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/);
    if (numMatch) {
      tokens.push({ kind: "num", value: numMatch[0], start, end: i + numMatch[0].length });
      i += numMatch[0].length;
      continue;
    }
    const identMatch = input.slice(i).match(/^\$?[A-Za-z_][A-Za-z0-9_.$]*/);
    if (identMatch) {
      tokens.push({ kind: "ident", value: identMatch[0], start, end: i + identMatch[0].length });
      i += identMatch[0].length;
      continue;
    }
    const two = input.slice(i, i + 2);
    if (two === "<=" || two === ">=" || two === "<>" || two === "!=") {
      tokens.push({ kind: "op", value: two === "!=" ? "<>" : two, start, end: i + 2 });
      i += 2;
      continue;
    }
    if ("=<>+-*/^&%".includes(ch)) {
      tokens.push({ kind: "op", value: ch, start, end: i + 1 });
      i++;
      continue;
    }
    if (ch === "(") {
      tokens.push({ kind: "lparen", value: ch, start, end: i + 1 });
      i++;
      continue;
    }
    if (ch === ")") {
      tokens.push({ kind: "rparen", value: ch, start, end: i + 1 });
      i++;
      continue;
    }
    if (ch === "," || ch === ";") {
      tokens.push({ kind: "comma", value: ",", start, end: i + 1 });
      i++;
      continue;
    }
    if (ch === ":") {
      tokens.push({ kind: "colon", value: ch, start, end: i + 1 });
      i++;
      continue;
    }
    tokens.push({ kind: "err", value: `#VALUE!`, start, end: i + 1 });
    i++;
  }
  return tokens;
}

function toNumber(v: FormulaValue): number | FormulaError {
  if (isFormulaError(v)) return v;
  if (isRangeValue(v)) {
    const first = v.cells[0]?.[0] ?? null;
    return toNumber(first);
  }
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return Number.isFinite(v) ? v : formulaError("#NUM!");
  if (typeof v === "boolean") return v ? 1 : 0;
  const s = String(v).trim();
  if (s === "") return 0;
  const cleaned = s.replace(/,/g, "").replace(/%$/, "");
  const n = Number(cleaned);
  if (!Number.isFinite(n)) return formulaError("#VALUE!");
  return s.endsWith("%") ? n / 100 : n;
}

function toText(v: FormulaValue): string {
  if (isFormulaError(v)) return v.__formulaError;
  if (isRangeValue(v)) return toText(v.cells[0]?.[0] ?? null);
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") {
    if (Number.isInteger(v)) return String(v);
    return String(Number(v.toFixed(10)));
  }
  return String(v);
}

function toBool(v: FormulaValue): boolean | FormulaError {
  if (isFormulaError(v)) return v;
  if (isRangeValue(v)) return toBool(v.cells[0]?.[0] ?? null);
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (v === null || v === undefined) return false;
  const s = String(v).trim().toUpperCase();
  if (s === "TRUE") return true;
  if (s === "FALSE" || s === "") return false;
  const n = Number(s.replace(/,/g, ""));
  if (Number.isFinite(n)) return n !== 0;
  return true;
}

function scalarize(v: FormulaValue): FormulaValue {
  if (isRangeValue(v)) {
    if (v.cells.length === 0) return null;
    if (v.cells[0]?.length === 0) return null;
    return scalarize(v.cells[0][0]);
  }
  return v;
}

function isEmptyCell(v: FormulaValue): boolean {
  return v === null || v === undefined || v === "";
}

function flattenCells(v: FormulaValue): FormulaValue[] {
  if (isRangeValue(v)) {
    const out: FormulaValue[] = [];
    for (const row of v.cells) for (const cell of row) out.push(cell);
    return out;
  }
  return [v];
}

function numericValues(args: FormulaValue[]): number[] | FormulaError {
  const out: number[] = [];
  for (const arg of args) {
    if (isFormulaError(arg)) return arg;
    const values = isRangeValue(arg) ? flattenCells(arg) : [arg];
    for (const val of values) {
      if (isFormulaError(val)) return val;
      if (val === null || val === undefined || val === "") continue;
      if (typeof val === "number") {
        if (Number.isFinite(val)) out.push(val);
        continue;
      }
      if (typeof val === "boolean") continue;
      const s = String(val).trim();
      if (s === "") continue;
      const n = Number(s.replace(/,/g, ""));
      if (Number.isFinite(n)) out.push(s.endsWith("%") ? n / 100 : n);
    }
  }
  return out;
}

function roundTo(value: number, digits: number, mode: "round" | "up" | "down"): number {
  const factor = Math.pow(10, digits);
  const scaled = value * factor;
  if (mode === "up") return (Math.sign(scaled) * Math.ceil(Math.abs(scaled) - 1e-12)) / factor;
  if (mode === "down") return (Math.sign(scaled) * Math.floor(Math.abs(scaled) + 1e-12)) / factor;
  return (Math.sign(scaled) * Math.round(Math.abs(scaled) + 1e-12)) / factor;
}

function wildcardToRegExp(pattern: string): RegExp {
  let out = "^";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === "~" && i + 1 < pattern.length) {
      out += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    } else if (ch === "*") out += ".*";
    else if (ch === "?") out += ".";
    else out += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(out + "$", "i");
}

function makeCriteriaMatcher(criteriaRaw: FormulaValue): (v: FormulaValue) => boolean {
  if (isFormulaError(criteriaRaw)) return () => false;
  if (typeof criteriaRaw === "number") return (v) => {
    if (isFormulaError(v)) return false;
    const n = toNumber(v);
    return typeof n === "number" && n === criteriaRaw;
  };
  if (typeof criteriaRaw === "boolean") return (v) => {
    if (typeof v === "boolean") return v === criteriaRaw;
    return String(v).toUpperCase() === (criteriaRaw ? "TRUE" : "FALSE");
  };
  let criteria = criteriaRaw === null || criteriaRaw === undefined ? "" : String(criteriaRaw);
  let op = "=";
  const prefix = criteria.match(/^(>=|<=|<>|!=|>|<|=)/);
  if (prefix) {
    op = prefix[1] === "!=" ? "<>" : prefix[1];
    criteria = criteria.slice(prefix[0].length).trim();
  }
  const criteriaNum = criteria === "" ? NaN : Number(criteria.replace(/,/g, ""));
  const isNumeric = Number.isFinite(criteriaNum);
  const isWildcard = /[*?]/.test(criteria) && !isNumeric;
  const regex = isWildcard ? wildcardToRegExp(criteria) : null;
  const lower = criteria.toLowerCase();
  return (v: FormulaValue) => {
    if (isFormulaError(v)) return false;
    const blank = isEmptyCell(v);
    if (criteria === "") {
      return op === "=" ? blank || v === "" : op === "<>" ? !(blank || v === "") : false;
    }
    if (isNumeric && (op === "=" || op === "<>" || op === ">" || op === "<" || op === ">=" || op === "<=")) {
      const n = blank ? NaN : toNumber(v);
      if (typeof n !== "number") return op === "<>";
      switch (op) {
        case ">": return n > criteriaNum;
        case "<": return n < criteriaNum;
        case ">=": return n >= criteriaNum;
        case "<=": return n <= criteriaNum;
        case "<>": return n !== criteriaNum;
        default: return n === criteriaNum;
      }
    }
    const s = toText(v);
    if (regex) {
      const match = regex.test(s);
      return op === "<>" ? !match : match;
    }
    const eq = s.toLowerCase() === lower || (isNumeric && toNumber(v) === criteriaNum);
    if (op === "<>") return !eq;
    if (op === "=") return eq;
    if (op === ">") return s.toLowerCase() > lower;
    if (op === "<") return s.toLowerCase() < lower;
    if (op === ">=") return s.toLowerCase() >= lower;
    if (op === "<=") return s.toLowerCase() <= lower;
    return false;
  };
}

function parseDateParts(v: FormulaValue): { y: number; m: number; d: number } | null {
  const s = toText(v).trim();
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) return { y: Number(iso[1]), m: Number(iso[2]), d: Number(iso[3]) };
  const us = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (us) {
    const y = Number(us[3]) < 100 ? 2000 + Number(us[3]) : Number(us[3]);
    return { y, m: Number(us[1]), d: Number(us[2]) };
  }
  if (typeof v === "number" && Number.isFinite(v)) {
    // Excel serial date (1900 date system), matching numberFormat.ts.
    const days = Math.floor(v);
    let ms = Date.UTC(1899, 11, 30) + days * 86400000;
    if (days < 60) ms += 86400000;
    const dt = new Date(ms);
    return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
  }
  return null;
}

function formatTextNumber(v: number, fmt: string): string {
  return formatExcelNumber(v, fmt);
}

const DAY_MS = 86400000;

function utcDateMs(y: number, m: number, d: number): number {
  return Date.UTC(y, m - 1, d);
}

function excelSerialFromParts(y: number, m: number, d: number): number {
  const ms = Date.UTC(y, m - 1, d);
  let serial = Math.floor((ms - Date.UTC(1899, 11, 30)) / DAY_MS);
  if (ms < Date.UTC(1900, 2, 1)) serial -= 1;
  return serial;
}

function isoDateFromMs(ms: number): string {
  return new Date(ms).toISOString().slice(0, 10);
}

function parseTimeParts(v: FormulaValue): { h: number; m: number; s: number } | null {
  if (typeof v === "number" && Number.isFinite(v)) {
    let frac = v - Math.floor(v);
    if (frac < 0) frac += 1;
    let total = Math.round(frac * 86400);
    if (total >= 86400) total = 0;
    return { h: Math.floor(total / 3600), m: Math.floor((total % 3600) / 60), s: total % 60 };
  }
  if (typeof v === "string") {
    const timeMatch = v.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i);
    if (timeMatch) {
      let h = Number(timeMatch[1]);
      const m = Number(timeMatch[2]);
      const s = Number(timeMatch[3] || 0);
      const ap = timeMatch[4]?.toUpperCase();
      if (ap === "PM" && h < 12) h += 12;
      if (ap === "AM" && h === 12) h = 0;
      return { h, m, s };
    }
  }
  return null;
}

function rangeFromCells(cells: FormulaValue[][], sheetName?: string): RangeValue {
  const rows = cells.length;
  const cols = rows > 0 ? cells[0].length : 0;
  return { __range: true, cells, sheetName, r1: 0, c1: 0, r2: rows - 1, c2: cols - 1 };
}

function padMatrix(cells: FormulaValue[][], rows: number, cols: number, fill: FormulaValue = ""): FormulaValue[][] {
  const out: FormulaValue[][] = [];
  for (let r = 0; r < rows; r++) {
    const row: FormulaValue[] = [];
    for (let c = 0; c < cols; c++) {
      const val = cells[r]?.[c];
      row.push(val === undefined ? fill : val);
    }
    out.push(row);
  }
  return out;
}

function matrixDimensions(cells: FormulaValue[][]): { rows: number; cols: number } {
  return { rows: cells.length, cols: cells.reduce((m, r) => Math.max(m, r.length), 0) };
}

function transposeMatrix(cells: FormulaValue[][]): FormulaValue[][] {
  const { rows, cols } = matrixDimensions(cells);
  const out: FormulaValue[][] = [];
  for (let c = 0; c < cols; c++) {
    const row: FormulaValue[] = [];
    for (let r = 0; r < rows; r++) row.push(cells[r]?.[c] ?? "");
    out.push(row);
  }
  return out;
}

function compareFormulaValues(a: FormulaValue, b: FormulaValue): number {
  const aBlank = isEmptyCell(a);
  const bBlank = isEmptyCell(b);
  if (aBlank && bBlank) return 0;
  if (aBlank) return 1;
  if (bBlank) return -1;
  if (typeof a === "number" && typeof b === "number") return a < b ? -1 : a > b ? 1 : 0;
  if (typeof a === "boolean" && typeof b === "boolean") return a === b ? 0 : a ? 1 : -1;
  const an = toNumber(a);
  const bn = toNumber(b);
  if (typeof an === "number" && typeof bn === "number" && !isFormulaError(an) && !isFormulaError(bn)) return an < bn ? -1 : an > bn ? 1 : 0;
  return toText(a).toLowerCase().localeCompare(toText(b).toLowerCase());
}

function valueKey(v: FormulaValue): string {
  if (isFormulaError(v)) return `e:${v.__formulaError}`;
  if (v === null || v === undefined || v === "") return "b:";
  if (typeof v === "number") return `n:${v}`;
  if (typeof v === "boolean") return `l:${v}`;
  return `s:${String(v).toLowerCase()}`;
}

function pmtCalc(rate: number, nper: number, pv: number, fv = 0, type = 0): number {
  if (rate === 0) return nper === 0 ? 0 : -(pv + fv) / nper;
  const q = Math.pow(1 + rate, nper);
  const denom = (1 + rate * type) * (q - 1);
  if (denom === 0) return NaN;
  return -(pv * q + fv) * rate / denom;
}

function fvCalc(rate: number, nper: number, pmt: number, pv = 0, type = 0): number {
  if (rate === 0) return -(pv + pmt * nper);
  const q = Math.pow(1 + rate, nper);
  return -(pv * q + pmt * (1 + rate * type) * ((q - 1) / rate));
}

function pvCalc(rate: number, nper: number, pmt: number, fv = 0, type = 0): number {
  if (rate === 0) return -(fv + pmt * nper);
  const q = Math.pow(1 + rate, nper);
  return -(fv + pmt * (1 + rate * type) * ((q - 1) / rate)) / q;
}

function nperCalc(rate: number, pmt: number, pv: number, fv = 0, type = 0): number {
  if (rate === 0) {
    if (pmt === 0) return NaN;
    return -(pv + fv) / pmt;
  }
  const p = pmt * (1 + rate * type);
  const num = p - fv * rate;
  const den = pv * rate + p;
  if (num === 0 || den === 0 || num / den <= 0) return NaN;
  return Math.log(num / den) / Math.log(1 + rate);
}

function rateSolve(nper: number, pmt: number, pv: number, fv: number, type: number, guess: number): number {
  const f = (r: number) => {
    if (Math.abs(r) < 1e-12) return pv + pmt * nper + fv;
    const q = Math.pow(1 + r, nper);
    return pv * q + pmt * (1 + r * type) * ((q - 1) / r) + fv;
  };
  let r = Number.isFinite(guess) ? guess : 0.1;
  for (let i = 0; i < 100; i++) {
    const y = f(r);
    if (!Number.isFinite(y)) return NaN;
    if (Math.abs(y) < 1e-9) return r;
    const eps = Math.max(1e-7, Math.abs(r) * 1e-6);
    const dy = (f(r + eps) - f(r - eps)) / (2 * eps);
    if (!Number.isFinite(dy) || Math.abs(dy) < 1e-14) break;
    let next = r - y / dy;
    if (next <= -0.9999999) next = (r - 0.9999999) / 2;
    if (Math.abs(next - r) < 1e-10) return next;
    r = next;
  }
  // Bisection fallback across a wide positive/negative rate range.
  let lo = -0.9999;
  let hi = 10;
  let flo = f(lo);
  let fhi = f(hi);
  if (!Number.isFinite(flo) || !Number.isFinite(fhi) || flo * fhi > 0) return NaN;
  for (let i = 0; i < 200; i++) {
    const mid = (lo + hi) / 2;
    const fm = f(mid);
    if (Math.abs(fm) < 1e-9) return mid;
    if (flo * fm <= 0) { hi = mid; fhi = fm; } else { lo = mid; flo = fm; }
  }
  return (lo + hi) / 2;
}

function ipmtCalc(rate: number, per: number, nper: number, pv: number, fv: number, type: number): number {
  if (per < 1 || per > nper) return NaN;
  const pmt = pmtCalc(rate, nper, pv, fv, type);
  if (!Number.isFinite(pmt)) return NaN;
  if (rate === 0) return 0;
  if (type === 1 && per === 1) return 0;
  const periodsBefore = type === 1 ? per - 2 : per - 1;
  let balance: number;
  if (type === 1) {
    balance = fvCalc(rate, periodsBefore, pmt, pv, 1);
    balance = -(balance + pmt) / (1 + rate);
  } else {
    balance = -fvCalc(rate, periodsBefore, pmt, pv, 0);
  }
  return -balance * rate;
}

function pairedNumbers(a: FormulaValue, b: FormulaValue): { xs: number[]; ys: number[] } | FormulaError {
  if (isFormulaError(a)) return a;
  if (isFormulaError(b)) return b;
  const av = flattenCells(a);
  const bv = flattenCells(b);
  if (av.length !== bv.length) return formulaError("#N/A");
  const xs: number[] = [];
  const ys: number[] = [];
  for (let i = 0; i < av.length; i++) {
    const x = av[i];
    const y = bv[i];
    if (isFormulaError(x)) return x;
    if (isFormulaError(y)) return y;
    if (isEmptyCell(x) || isEmptyCell(y)) continue;
    if (typeof x === "number" && typeof y === "number") { xs.push(x); ys.push(y); continue; }
    if (typeof x === "boolean" || typeof y === "boolean") continue;
    const xn = Number(String(x).replace(/,/g, ""));
    const yn = Number(String(y).replace(/,/g, ""));
    if (Number.isFinite(xn) && Number.isFinite(yn)) { xs.push(xn); ys.push(yn); }
  }
  return { xs, ys };
}

function xmatchIndex(lookup: FormulaValue, lookupValues: FormulaValue[], matchMode: number, searchMode: number, allowWildcard = false): number {
  if (isFormulaError(lookup)) return -1;
  const ln = toNumber(lookup);
  const lookupIsNumber = typeof lookup === "number" || (typeof lookup === "string" && lookup.trim() !== "" && typeof ln === "number" && !isFormulaError(ln) && !lookup.trim().endsWith("%"));
  const numericLookup = typeof ln === "number" && !isFormulaError(ln);
  const textLookup = toText(lookup).toLowerCase();
  const wildcard = (matchMode === 2 || allowWildcard) && /[*?~]/.test(toText(lookup)) ? wildcardToRegExp(toText(lookup)) : null;
  const compare = (v: FormulaValue): number => {
    if (lookupIsNumber && numericLookup && typeof v !== "boolean") {
      const n = toNumber(v);
      if (typeof n === "number" && !isFormulaError(n)) return n < ln ? -1 : n > ln ? 1 : 0;
    }
    if (typeof lookup === "boolean") {
      if (typeof v !== "boolean") return 1;
      return v === lookup ? 0 : v ? -1 : 1;
    }
    const s = toText(v).toLowerCase();
    return s < textLookup ? -1 : s > textLookup ? 1 : 0;
  };
  const exact = (v: FormulaValue): boolean => {
    if (wildcard) return wildcard.test(toText(v));
    if (isFormulaError(v)) return false;
    if (lookupIsNumber && numericLookup && typeof v !== "boolean") {
      const n = toNumber(v);
      if (typeof n === "number" && !isFormulaError(n)) return n === ln;
    }
    return toText(v).toLowerCase() === textLookup;
  };
  const indices: number[] = [];
  for (let i = 0; i < lookupValues.length; i++) indices.push(i);
  if (searchMode === -1 || searchMode === -2) indices.reverse();
  if (matchMode === 0 || matchMode === 2) {
    for (const i of indices) if (exact(lookupValues[i])) return i;
    return -1;
  }
  if (matchMode === -1) {
    let best = -1;
    let bestV: FormulaValue = null;
    for (const i of indices) {
      const v = lookupValues[i];
      if (isFormulaError(v) || isEmptyCell(v)) continue;
      const c = compare(v);
      if (c === 0) return i;
      if (c < 0 && (best < 0 || compare(v) > compare(bestV))) { best = i; bestV = v; }
    }
    return best;
  }
  if (matchMode === 1) {
    let best = -1;
    let bestV: FormulaValue = null;
    for (const i of indices) {
      const v = lookupValues[i];
      if (isFormulaError(v) || isEmptyCell(v)) continue;
      const c = compare(v);
      if (c === 0) return i;
      if (c > 0 && (best < 0 || compare(v) < compare(bestV))) { best = i; bestV = v; }
    }
    return best;
  }
  return -1;
}

function lookupApprox(lookup: FormulaValue, values: FormulaValue[]): number {
  let best = -1;
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    if (isFormulaError(v) || isEmptyCell(v)) continue;
    if (compareFormulaValues(v, lookup) <= 0) best = i;
    else break;
  }
  return best;
}


function serialDayFrom(v: FormulaValue): number | null {
  if (typeof v === "number" && Number.isFinite(v)) return v;
  const p = parseDateParts(v);
  return p ? excelSerialFromParts(p.y, p.m, p.d) : null;
}

function daysInMonth(y: number, m: number): number {
  return new Date(Date.UTC(y, m, 0)).getUTCDate();
}

function addMonthsSerial(serial: number, months: number): number | null {
  const p = parseDateParts(serial);
  if (!p) return null;
  const total = p.y * 12 + (p.m - 1) + Math.trunc(months);
  const y = Math.floor(total / 12);
  const m = ((total % 12) + 12) % 12 + 1;
  const d = Math.min(p.d, daysInMonth(y, m));
  return excelSerialFromParts(y, m, d);
}

function endOfMonthSerial(serial: number, months: number): number | null {
  const p = parseDateParts(serial);
  if (!p) return null;
  const total = p.y * 12 + (p.m - 1) + Math.trunc(months) + 1;
  const y = Math.floor(total / 12);
  const m = ((total % 12) + 12) % 12 + 1;
  return excelSerialFromParts(y, m, 0);
}

function serialToUtcMs(serial: number): number | null {
  const p = parseDateParts(serial);
  if (!p) return null;
  return utcDateMs(p.y, p.m, p.d);
}

function weekdayOfSerial(serial: number): number {
  const ms = serialToUtcMs(serial);
  if (ms === null) return 1;
  return new Date(isoDateFromMs(ms)).getUTCDay();
}

function isWeekendSerial(serial: number): boolean {
  const wd = weekdayOfSerial(serial);
  return wd === 0 || wd === 6;
}

function holidaySet(arg: FormulaValue | undefined): Set<number> | FormulaError {
  const out = new Set<number>();
  if (arg === undefined || arg === null) return out;
  if (isFormulaError(arg)) return arg;
  for (const v of flattenCells(arg)) {
    if (isFormulaError(v)) return v;
    if (isEmptyCell(v)) continue;
    const d = serialDayFrom(v);
    if (d !== null) out.add(Math.floor(d));
  }
  return out;
}

function gcdNumber(a: number, b: number): number {
  let x = Math.abs(Math.trunc(a));
  let y = Math.abs(Math.trunc(b));
  while (y !== 0) { const t = x % y; x = y; y = t; }
  return x;
}

function factorialNum(n: number): number {
  const k = Math.trunc(n);
  if (k < 0 || k > 170) return NaN;
  let r = 1;
  for (let i = 2; i <= k; i++) r *= i;
  return r;
}

function combNum(n: number, k: number): number {
  const nn = Math.trunc(n);
  let kk = Math.trunc(k);
  if (nn < 0 || kk < 0 || kk > nn) return NaN;
  kk = Math.min(kk, nn - kk);
  let r = 1;
  for (let i = 1; i <= kk; i++) r = (r * (nn - kk + i)) / i;
  return r;
}

function averageValuesA(args: FormulaValue[]): number[] | FormulaError {
  const out: number[] = [];
  for (const arg of args) {
    if (isFormulaError(arg)) return arg;
    for (const v of flattenCells(arg)) {
      if (isFormulaError(v)) return v;
      if (isEmptyCell(v)) continue;
      if (typeof v === "number") { out.push(v); continue; }
      if (typeof v === "boolean") { out.push(v ? 1 : 0); continue; }
      const s = String(v).trim();
      if (s === "") continue;
      const n = Number(s.replace(/,/g, ""));
      out.push(Number.isFinite(n) ? (s.endsWith("%") ? n / 100 : n) : 0);
    }
  }
  return out;
}

function linearStats(xs: number[], ys: number[]): { slope: number; intercept: number; r2: number; steyx: number; n: number } | null {
  const n = xs.length;
  if (n < 2) return null;
  const mx = xs.reduce((a, b) => a + b, 0) / n;
  const my = ys.reduce((a, b) => a + b, 0) / n;
  let sxx = 0, syy = 0, sxy = 0;
  for (let i = 0; i < n; i++) {
    const dx = xs[i] - mx;
    const dy = ys[i] - my;
    sxx += dx * dx;
    syy += dy * dy;
    sxy += dx * dy;
  }
  if (sxx === 0) return null;
  const slope = sxy / sxx;
  const intercept = my - slope * mx;
  const r2 = syy === 0 ? 0 : (sxy * sxy) / (sxx * syy);
  let sse = 0;
  for (let i = 0; i < n; i++) {
    const pred = intercept + slope * xs[i];
    sse += (ys[i] - pred) ** 2;
  }
  return { slope, intercept, r2, steyx: n > 2 ? Math.sqrt(sse / (n - 2)) : 0, n };
}

function irrSolve(values: number[], guess: number): number {
  const f = (r: number) => {
    if (r <= -1) return NaN;
    let sum = 0;
    for (let i = 0; i < values.length; i++) sum += values[i] / Math.pow(1 + r, i);
    return sum;
  };
  let r = Number.isFinite(guess) ? guess : 0.1;
  for (let i = 0; i < 100; i++) {
    const y = f(r);
    if (!Number.isFinite(y)) break;
    if (Math.abs(y) < 1e-9) return r;
    const eps = Math.max(1e-7, Math.abs(r) * 1e-6);
    const dy = (f(r + eps) - f(r - eps)) / (2 * eps);
    if (!Number.isFinite(dy) || Math.abs(dy) < 1e-14) break;
    let next = r - y / dy;
    if (next <= -0.9999999) next = (r - 0.9999999) / 2;
    if (Math.abs(next - r) < 1e-10) return next;
    r = next;
  }
  let lo = -0.9999;
  let hi = 10;
  let flo = f(lo);
  let fhi = f(hi);
  if (!Number.isFinite(flo) || !Number.isFinite(fhi) || flo * fhi > 0) return NaN;
  for (let i = 0; i < 200; i++) {
    const mid = (lo + hi) / 2;
    const fm = f(mid);
    if (Math.abs(fm) < 1e-9) return mid;
    if (flo * fm <= 0) { hi = mid; fhi = fm; } else { lo = mid; flo = fm; }
  }
  return (lo + hi) / 2;
}

function xnpvCalc(rate: number, values: number[], dates: number[]): number {
  if (rate <= -1 || values.length === 0) return NaN;
  const d0 = dates[0];
  let sum = 0;
  for (let i = 0; i < values.length; i++) {
    sum += values[i] / Math.pow(1 + rate, (dates[i] - d0) / 365);
  }
  return sum;
}

function xirrSolve(values: number[], dates: number[], guess: number): number {
  const f = (r: number) => xnpvCalc(r, values, dates);
  let r = Number.isFinite(guess) ? guess : 0.1;
  for (let i = 0; i < 100; i++) {
    const y = f(r);
    if (!Number.isFinite(y)) break;
    if (Math.abs(y) < 1e-9) return r;
    const eps = Math.max(1e-7, Math.abs(r) * 1e-6);
    const dy = (f(r + eps) - f(r - eps)) / (2 * eps);
    if (!Number.isFinite(dy) || Math.abs(dy) < 1e-14) break;
    let next = r - y / dy;
    if (next <= -0.9999999) next = (r - 0.9999999) / 2;
    if (Math.abs(next - r) < 1e-10) return next;
    r = next;
  }
  let lo = -0.9999;
  let hi = 10;
  let flo = f(lo);
  let fhi = f(hi);
  if (!Number.isFinite(flo) || !Number.isFinite(fhi) || flo * fhi > 0) return NaN;
  for (let i = 0; i < 200; i++) {
    const mid = (lo + hi) / 2;
    const fm = f(mid);
    if (Math.abs(fm) < 1e-9) return mid;
    if (flo * fm <= 0) { hi = mid; fhi = fm; } else { lo = mid; flo = fm; }
  }
  return (lo + hi) / 2;
}

class FormulaParser {
  private tokens: Token[];
  private pos = 0;
  private ctx: EvalContext;
  private nameStack: string[] = [];
  private bindings = new Map<string, FormulaValue>();

  constructor(tokens: Token[], ctx: EvalContext) {
    this.tokens = tokens;
    this.ctx = ctx;
  }

  private contextForSheet(sheetName?: string): EvalContext {
    if (!sheetName || sheetName.toLowerCase() === (this.ctx.sheetName || "").toLowerCase()) return this.ctx;
    const sheet = this.resolveSheetByName(sheetName);
    if (!sheet) return this.ctx;
    return {
      rows: sheet.rows,
      columns: sheet.columns ?? [],
      edits: sheet.edits,
      sheetName: sheet.name ?? sheetName,
      resolveSheet: this.ctx.resolveSheet,
      namedRanges: this.ctx.namedRanges,
      currentRow: this.ctx.currentRow,
      currentCol: this.ctx.currentCol,
    };
  }

  private peek(offset = 0): Token | undefined {
    return this.tokens[this.pos + offset];
  }

  private next(): Token | undefined {
    return this.tokens[this.pos++];
  }

  parse(scalarizeResult = true): FormulaValue {
    if (this.tokens.length === 0) return "";
    const value = this.parseExpression(0);
    if (this.pos < this.tokens.length) return formulaError("#ERROR!");
    return scalarizeResult ? scalarize(value) : value;
  }

  private parseExpression(minPrec: number): FormulaValue {
    let left = this.parseUnary();
    while (true) {
      const tok = this.peek();
      if (!tok || tok.kind !== "op") break;
      const prec = this.precedence(tok.value);
      if (prec < minPrec) break;
      this.next();
      const rightAssoc = tok.value === "^";
      const right = this.parseExpression(rightAssoc ? prec : prec + 1);
      left = this.applyBinary(tok.value, left, right);
    }
    return left;
  }

  private precedence(op: string): number {
    switch (op) {
      case "=": case "<>": case "<": case ">": case "<=": case ">=": return 1;
      case "&": return 2;
      case "+": case "-": return 3;
      case "*": case "/": return 4;
      case "^": return 5;
      default: return -1;
    }
  }

  private parseUnary(): FormulaValue {
    const tok = this.peek();
    if (tok && tok.kind === "op" && (tok.value === "-" || tok.value === "+")) {
      this.next();
      const operand = this.parseExpression(6);
      return this.mapRange(operand, (v) => this.applyUnaryScalar(tok.value, v));
    }
    let value = this.parsePrimary();
    while (this.peek()?.kind === "op" && this.peek()?.value === "%") {
      this.next();
      value = this.mapRange(value, (v) => this.applyUnaryScalar("%", v));
    }
    return value;
  }

  private parsePrimary(): FormulaValue {
    const tok = this.next();
    if (!tok) return formulaError("#VALUE!");
    if (tok.kind === "num") return Number(tok.value);
    if (tok.kind === "str") return tok.value;
    if (tok.kind === "err") return formulaError(tok.value || "#VALUE!");
    if (tok.kind === "lparen") {
      const v = this.parseExpression(0);
      const close = this.next();
      if (!close || close.kind !== "rparen") return formulaError("#ERROR!");
      return v;
    }
    if (tok.kind === "sheet") {
      return this.parseSheetQualified(tok.value);
    }
    if (tok.kind === "ident") {
      const next = this.peek();
      if (next && next.kind === "lparen") {
        this.next();
        if (tok.value.toUpperCase() === "LET") {
          return this.parseLetBody();
        }
        const args: FormulaValue[] = [];
        if (this.peek()?.kind === "rparen") {
          this.next();
        } else {
          while (true) {
            if (this.peek()?.kind === "comma" || this.peek()?.kind === "rparen") {
              args.push(null);
            } else {
              args.push(this.parseExpression(0));
            }
            const sep = this.next();
            if (!sep || sep.kind === "rparen") break;
            if (sep.kind !== "comma") return formulaError("#ERROR!");
          }
        }
        return this.evaluateFunction(tok.value, args);
      }
      // LET bound variable names take precedence over cells/named ranges.
      const boundKey = tok.value.toLowerCase();
      if (this.bindings.has(boundKey)) return this.bindings.get(boundKey) as FormulaValue;
      // Cell ref / range / column range
      if (parseCellRef(tok.value)) {
        return this.finishReference(tok.value, this.ctx);
      }
      if (this.peek()?.kind === "colon") {
        // Column-only range like A:B or named column range
        const startCol = this.resolveColumnRef(tok.value, this.ctx);
        if (startCol !== null) {
          this.next();
          const endTok = this.next();
          if (!endTok || endTok.kind !== "ident") return formulaError("#REF!");
          const endCol = this.resolveColumnRef(endTok.value, this.ctx);
          if (endCol === null) return formulaError("#REF!");
          return this.makeColumnRange(Math.min(startCol, endCol), Math.max(startCol, endCol), this.ctx);
        }
      }
      const upper = tok.value.toUpperCase();
      if (upper === "TRUE") return true;
      if (upper === "FALSE") return false;
      const named = this.resolveNamedRange(tok.value);
      if (named !== undefined) return named;
      const colIdx = this.resolveColumnRef(tok.value, this.ctx);
      if (colIdx !== null) {
        return this.makeColumnRange(colIdx, colIdx, this.ctx);
      }
      return formulaError("#NAME?");
    }
    return formulaError("#VALUE!");
  }

  private parseLetBody(): FormulaValue {
    const saved: Array<[string, FormulaValue | undefined]> = [];
    try {
      while (true) {
        const nameTok = this.next();
        if (!nameTok || nameTok.kind !== "ident") return formulaError("#VALUE!");
        const sepName = this.next();
        if (!sepName || sepName.kind !== "comma") return formulaError("#VALUE!");
        const value = this.parseExpression(0);
        const key = nameTok.value.toLowerCase();
        saved.push([key, this.bindings.get(key)]);
        this.bindings.set(key, value);
        const sep = this.peek();
        if (!sep) return formulaError("#ERROR!");
        if (sep.kind === "rparen") return formulaError("#VALUE!");
        if (sep.kind !== "comma") return formulaError("#ERROR!");
        this.next();
        // Continue with another name/value pair only when the next two tokens are name + comma
        // and the name is not the calculation expression itself.
        const maybeName = this.peek();
        const afterName = this.peek(1);
        const isPair = !!maybeName && maybeName.kind === "ident" && !!afterName && afterName.kind === "comma" && !["TRUE", "FALSE"].includes(maybeName.value.toUpperCase());
        if (isPair) continue;
        const calculation = this.parseExpression(0);
        const close = this.next();
        if (!close || close.kind !== "rparen") return formulaError("#ERROR!");
        return calculation;
      }
    } finally {
      for (let i = saved.length - 1; i >= 0; i--) {
        const [key, prev] = saved[i];
        if (prev === undefined) this.bindings.delete(key);
        else this.bindings.set(key, prev);
      }
    }
  }

  private parseSheetQualified(sheetName: string): FormulaValue {
    const sheet = this.resolveSheetByName(sheetName);
    if (!sheet) return formulaError("#REF!");
    if (sheet.unavailableReason) return formulaError(sheet.unavailableReason);
    const tok = this.next();
    if (!tok) return formulaError("#REF!");
    if (tok.kind !== "ident") return formulaError("#REF!");
    const sheetCtx: EvalContext = {
      rows: sheet.rows,
      columns: sheet.columns ?? [],
      edits: sheet.edits,
      sheetName: sheet.name ?? sheetName,
      resolveSheet: this.ctx.resolveSheet,
      namedRanges: this.ctx.namedRanges,
    };
    if (parseCellRef(tok.value)) {
      return this.finishReference(tok.value, sheetCtx);
    }
    if (this.peek()?.kind === "colon") {
      const startCol = this.resolveColumnRef(tok.value, sheetCtx);
      if (startCol !== null) {
        this.next();
        const endTok = this.next();
        if (!endTok || endTok.kind !== "ident") return formulaError("#REF!");
        const endCol = this.resolveColumnRef(endTok.value, sheetCtx);
        if (endCol === null) return formulaError("#REF!");
        return this.makeColumnRange(Math.min(startCol, endCol), Math.max(startCol, endCol), sheetCtx);
      }
    }
    const colIdx = this.resolveColumnRef(tok.value, sheetCtx);
    if (colIdx !== null) return this.makeColumnRange(colIdx, colIdx, sheetCtx);
    return formulaError("#NAME?");
  }

  private finishReference(tokValue: string, ctx: EvalContext): FormulaValue {
    const start = parseCellRef(tokValue);
    if (!start) return formulaError("#REF!");
    const colon = this.peek();
    if (colon && colon.kind === "colon") {
      this.next();
      const endTok = this.next();
      if (!endTok) return formulaError("#REF!");
      if (endTok.kind === "sheet") {
        const sheetName = endTok.value;
        const target = this.next();
        if (!target || target.kind !== "ident") return formulaError("#REF!");
        const sheet = this.resolveSheetByName(sheetName);
        if (!sheet) return formulaError("#REF!");
        if (sheet.unavailableReason) return formulaError(sheet.unavailableReason);
        const sheetCtx: EvalContext = {
          rows: sheet.rows,
          columns: sheet.columns ?? [],
          edits: sheet.edits,
          sheetName: sheet.name ?? sheetName,
          resolveSheet: this.ctx.resolveSheet,
          namedRanges: this.ctx.namedRanges,
        };
        const end = parseCellRef(target.value);
        if (!end) return formulaError("#REF!");
        return this.buildRange(
          sheetCtx,
          Math.min(start.row, end.row),
          Math.min(start.col, end.col),
          Math.max(start.row, end.row),
          Math.max(start.col, end.col),
          sheet.name ?? sheetName
        );
      }
      if (endTok.kind !== "ident") return formulaError("#REF!");
      const end = parseCellRef(endTok.value);
      if (!end) {
        const endCol = this.resolveColumnRef(endTok.value, ctx);
        if (endCol === null) return formulaError("#REF!");
        return this.buildRange(ctx, 0, Math.min(start.col, endCol), Math.max(0, ctx.rows.length - 1), Math.max(start.col, endCol));
      }
      return this.buildRange(
        ctx,
        Math.min(start.row, end.row),
        Math.min(start.col, end.col),
        Math.max(start.row, end.row),
        Math.max(start.col, end.col),
        ctx.sheetName
      );
    }
    return this.buildRange(ctx, start.row, start.col, start.row, start.col, ctx.sheetName);
  }

  private resolveSheetByName(name: string): EvalSheet | null {
    if (this.ctx.sheetName && name.toLowerCase() === this.ctx.sheetName.toLowerCase()) {
      return { name: this.ctx.sheetName, rows: this.ctx.rows, columns: this.ctx.columns, edits: this.ctx.edits };
    }
    const resolved = this.ctx.resolveSheet?.(name) ?? null;
    if (resolved) return resolved;
    if (!this.ctx.sheetName && name.toLowerCase() === "sheet1") {
      return { name: "Sheet1", rows: this.ctx.rows, columns: this.ctx.columns, edits: this.ctx.edits };
    }
    return null;
  }

  private resolveColumnRef(ident: string, ctx: EvalContext): number | null {
    const clean = ident.replace(/\$/g, "");
    if (/^[A-Za-z]{1,3}$/.test(clean)) {
      return letterToColIndex(clean.toUpperCase());
    }
    const idx = (ctx.columns || []).findIndex((c) => c.name.toLowerCase() === ident.toLowerCase());
    if (idx >= 0) return idx;
    return null;
  }

  private makeColumnRange(c1: number, c2: number, ctx: EvalContext): RangeValue {
    return this.buildRange(ctx, 0, c1, Math.max(0, ctx.rows.length - 1), c2, ctx.sheetName);
  }

  private getScalarCell(ctx: EvalContext, row: number, col: number): FormulaValue {
    if (row < 0 || col < 0) return formulaError("#REF!");
    const raw = getCellRaw(ctx, row, col);
    if (raw === null || raw === undefined) return "";
    if (typeof raw === "number" || typeof raw === "boolean" || typeof raw === "string") return raw;
    return String(raw);
  }

  private buildRange(ctx: EvalContext, r1: number, c1: number, r2: number, c2: number, sheetName?: string): RangeValue {
    const cells: FormulaValue[][] = [];
    for (let r = r1; r <= r2; r++) {
      const row: FormulaValue[] = [];
      for (let c = c1; c <= c2; c++) row.push(this.getScalarCell(ctx, r, c));
      cells.push(row);
    }
    return { __range: true, cells, sheetName, r1, c1, r2, c2 };
  }

  private resolveNamedRange(name: string): FormulaValue | undefined {
    const namedRanges = this.ctx.namedRanges;
    if (!namedRanges) return undefined;
    const key = Object.keys(namedRanges).find((k) => k.toLowerCase() === name.toLowerCase());
    if (!key) return undefined;
    if (this.nameStack.length >= 8 || this.nameStack.includes(key.toLowerCase())) return formulaError("#REF!");
    const raw = namedRanges[key].trim().replace(/^=/, "");
    if (!raw) return formulaError("#REF!");
    this.nameStack.push(key.toLowerCase());
    try {
      const tokens = tokenize(raw);
      const parser = new FormulaParser(tokens, this.ctx);
      parser.nameStack = this.nameStack;
      return parser.parse(false);
    } catch {
      return formulaError("#NAME?");
    } finally {
      this.nameStack.pop();
    }
  }

  private evaluateFunction(rawName: string, args: FormulaValue[]): FormulaValue {
    let fn = rawName.toUpperCase();
    while (fn.startsWith("_XLFN.") || fn.startsWith("_XLWS.")) {
      fn = fn.startsWith("_XLFN.") ? fn.slice(6) : fn.slice(6);
    }
    const scalarArg = (idx: number): FormulaValue => scalarize(args[idx] ?? null);
    const numArg = (idx: number, fallback = 0): number | FormulaError => {
      if (idx >= args.length || args[idx] === undefined || args[idx] === null) return fallback;
      return toNumber(scalarArg(idx));
    };
    const textArg = (idx: number, fallback = ""): string | FormulaError => {
      if (idx >= args.length || args[idx] === undefined) return fallback;
      const v = scalarArg(idx);
      if (isFormulaError(v)) return v;
      return toText(v);
    };
    const rangeArg = (idx: number): RangeValue | null => {
      const v = args[idx];
      return isRangeValue(v) ? v : null;
    };
    const matrixArg = (idx: number): FormulaValue[][] | null => {
      const v = args[idx];
      if (isRangeValue(v)) return v.cells;
      return v === undefined ? null : [[scalarize(v)]];
    };
    const boolArg = (idx: number, fallback = false): boolean | FormulaError => {
      if (idx >= args.length || args[idx] === undefined || args[idx] === null) return fallback;
      return toBool(scalarArg(idx));
    };

    switch (fn) {
      case "SUM": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        return nums.reduce((a, b) => a + b, 0);
      }
      case "AVERAGE":
      case "AVG": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#DIV/0!");
        return nums.reduce((a, b) => a + b, 0) / nums.length;
      }
      case "MEDIAN": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#NUM!");
        const sorted = [...nums].sort((a, b) => a - b);
        const mid = Math.floor(sorted.length / 2);
        return sorted.length % 2 === 0 ? (sorted[mid - 1] + sorted[mid]) / 2 : sorted[mid];
      }
      case "LARGE":
      case "SMALL": {
        const nums = numericValues([args[0] ?? null]);
        if (isFormulaError(nums)) return nums;
        const k = numArg(1);
        if (isFormulaError(k)) return k;
        const ki = Math.trunc(k);
        if (ki < 1 || ki > nums.length || nums.length === 0) return formulaError("#NUM!");
        const sorted = [...nums].sort((a, b) => fn === "LARGE" ? b - a : a - b);
        return sorted[ki - 1];
      }
      case "RANK":
      case "RANK.EQ":
      case "RANK.AVG": {
        const value = numArg(0);
        if (isFormulaError(value)) return value;
        const nums = numericValues([args[1] ?? null]);
        if (isFormulaError(nums)) return nums;
        const order = numArg(2, 0);
        if (isFormulaError(order)) return order;
        const matches = nums.filter((n) => n === value).length;
        if (matches === 0) return formulaError("#N/A");
        const better = nums.filter((n) => order === 0 ? n > value : n < value).length;
        if (fn === "RANK.AVG") return better + 1 + (matches - 1) / 2;
        return better + 1;
      }
      case "PERCENTILE":
      case "PERCENTILE.INC":
      case "PERCENTILE.EXC": {
        const nums = numericValues([args[0] ?? null]);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#NUM!");
        const k = numArg(1);
        if (isFormulaError(k)) return k;
        if (k < 0 || k > 1) return formulaError("#NUM!");
        const sorted = [...nums].sort((a, b) => a - b);
        if (fn === "PERCENTILE.EXC") {
          const pos = k * (sorted.length + 1) - 1;
          if (pos < 0 || pos > sorted.length - 1) return formulaError("#NUM!");
          const lo = Math.floor(pos);
          const hi = Math.min(sorted.length - 1, lo + 1);
          return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
        }
        if (sorted.length === 1) return sorted[0];
        const pos = k * (sorted.length - 1);
        const lo = Math.floor(pos);
        const hi = Math.ceil(pos);
        return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
      }
      case "QUARTILE":
      case "QUARTILE.INC":
      case "QUARTILE.EXC": {
        const nums = numericValues([args[0] ?? null]);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#NUM!");
        const q = numArg(1);
        if (isFormulaError(q)) return q;
        const qi = Math.trunc(q);
        if (qi < 0 || qi > 4) return formulaError("#NUM!");
        const p = qi / 4;
        const sorted = [...nums].sort((a, b) => a - b);
        if (fn === "QUARTILE.EXC") {
          const pos = p * (sorted.length + 1) - 1;
          if (pos < 0 || pos > sorted.length - 1) return formulaError("#NUM!");
          const lo = Math.floor(pos);
          const hi = Math.min(sorted.length - 1, lo + 1);
          return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
        }
        if (sorted.length === 1) return sorted[0];
        const pos = p * (sorted.length - 1);
        const lo = Math.floor(pos);
        const hi = Math.ceil(pos);
        return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
      }
      case "MODE":
      case "MODE.SNGL": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        const counts = new Map<number, number>();
        for (const n of nums) counts.set(n, (counts.get(n) || 0) + 1);
        let bestN: number | null = null;
        let bestC = 1;
        for (const n of nums) {
          const c = counts.get(n) || 0;
          if (c > bestC) { bestC = c; bestN = n; }
        }
        return bestN === null ? formulaError("#N/A") : bestN;
      }
      case "COUNTUNIQUE": {
        const seen = new Set<string>();
        for (const arg of args) for (const v of flattenCells(arg)) {
          if (isFormulaError(v)) return v;
          if (isEmptyCell(v)) continue;
          seen.add(typeof v === "number" ? `n:${v}` : typeof v === "boolean" ? `b:${v}` : `s:${toText(v).toLowerCase()}`);
        }
        return seen.size;
      }
      case "ROWS": {
        const r = rangeArg(0);
        if (r) return r.cells.length;
        return 1;
      }
      case "COLUMNS": {
        const r = rangeArg(0);
        if (r) return r.cells[0]?.length ?? 0;
        return 1;
      }
      case "MIN": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        return nums.length ? Math.min(...nums) : 0;
      }
      case "MAX": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        return nums.length ? Math.max(...nums) : 0;
      }
      case "COUNT": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        return nums.length;
      }
      case "COUNTA": {
        for (const arg of args) if (isFormulaError(arg)) return arg;
        const all: FormulaValue[] = [];
        for (const arg of args) {
          const cells = flattenCells(arg);
          for (const v of cells) all.push(v);
        }
        return all.filter((v) => !isEmptyCell(v)).length;
      }
      case "COUNTBLANK": {
        return flattenCells(args[0] ?? null).filter((v) => isEmptyCell(v)).length;
      }
      case "PRODUCT": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
      }
      case "SUMSQ": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        return nums.reduce((a, b) => a + b * b, 0);
      }
      case "STDEV":
      case "STDEV.S": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length < 2) return formulaError("#DIV/0!");
        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
        return Math.sqrt(nums.reduce((a, b) => a + (b - avg) ** 2, 0) / (nums.length - 1));
      }
      case "STDEVP":
      case "STDEV.P": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#DIV/0!");
        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
        return Math.sqrt(nums.reduce((a, b) => a + (b - avg) ** 2, 0) / nums.length);
      }
      case "VAR":
      case "VAR.S": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length < 2) return formulaError("#DIV/0!");
        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
        return nums.reduce((a, b) => a + (b - avg) ** 2, 0) / (nums.length - 1);
      }
      case "VARP":
      case "VAR.P": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#DIV/0!");
        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
        return nums.reduce((a, b) => a + (b - avg) ** 2, 0) / nums.length;
      }
      case "IF": {
        const cond = toBool(scalarArg(0));
        if (isFormulaError(cond)) return cond;
        return cond ? scalarArg(1) : args.length >= 3 ? scalarArg(2) : false;
      }
      case "IFERROR": {
        const first = scalarArg(0);
        return isFormulaError(first) ? scalarArg(1) : first;
      }
      case "IFNA": {
        const first = scalarArg(0);
        return isFormulaError(first) && first.__formulaError === "#N/A" ? scalarArg(1) : first;
      }
      case "IFS": {
        if (args.length < 2 || args.length % 2 !== 0) return formulaError("#VALUE!");
        for (let i = 0; i + 1 < args.length; i += 2) {
          const cond = toBool(scalarArg(i));
          if (isFormulaError(cond)) return cond;
          if (cond) return scalarArg(i + 1);
        }
        return formulaError("#N/A");
      }
      case "SWITCH": {
        if (args.length < 3) return formulaError("#VALUE!");
        const expr = scalarArg(0);
        if (isFormulaError(expr)) return expr;
        const exprText = toText(expr).toLowerCase();
        const exprNum = toNumber(expr);
        let i = 1;
        for (; i + 1 < args.length; i += 2) {
          const candidate = scalarArg(i);
          if (isFormulaError(candidate)) continue;
          const match = toText(candidate).toLowerCase() === exprText || (typeof exprNum === "number" && toNumber(candidate) === exprNum);
          if (match) return scalarArg(i + 1);
        }
        if (i < args.length) return scalarArg(i);
        return formulaError("#N/A");
      }
      case "AND": {
        let result = true;
        for (const arg of args) {
          for (const v of flattenCells(arg)) {
            if (isEmptyCell(v)) continue;
            const b = toBool(v);
            if (isFormulaError(b)) return b;
            result = result && b;
          }
        }
        return result;
      }
      case "OR": {
        let result = false;
        for (const arg of args) {
          for (const v of flattenCells(arg)) {
            if (isEmptyCell(v)) continue;
            const b = toBool(v);
            if (isFormulaError(b)) return b;
            result = result || b;
          }
        }
        return result;
      }
      case "XOR": {
        let count = 0;
        for (const arg of args) for (const v of flattenCells(arg)) {
          if (isEmptyCell(v)) continue;
          const b = toBool(v);
          if (isFormulaError(b)) return b;
          if (b) count++;
        }
        return count % 2 === 1;
      }
      case "NOT": {
        const b = toBool(scalarArg(0));
        return isFormulaError(b) ? b : !b;
      }
      case "TRUE": return true;
      case "FALSE": return false;
      case "COUNTIF": {
        if (args.length < 2) return formulaError("#VALUE!");
        const values = flattenCells(args[0]);
        const matcher = makeCriteriaMatcher(scalarArg(1));
        return values.filter(matcher).length;
      }
      case "SUMIF":
      case "AVERAGEIF": {
        if (args.length < 2) return formulaError("#VALUE!");
        const criteriaValues = flattenCells(args[0]);
        const sumValues = flattenCells(args[2] ?? args[0]);
        const matcher = makeCriteriaMatcher(scalarArg(1));
        const matched: number[] = [];
        const len = Math.min(criteriaValues.length, sumValues.length);
        for (let i = 0; i < len; i++) {
          if (!matcher(criteriaValues[i])) continue;
          const n = toNumber(sumValues[i]);
          if (typeof n === "number") matched.push(n);
        }
        if (fn === "AVERAGEIF") return matched.length ? matched.reduce((a, b) => a + b, 0) / matched.length : formulaError("#DIV/0!");
        return matched.reduce((a, b) => a + b, 0);
      }
      case "COUNTIFS": {
        if (args.length < 2 || args.length % 2 !== 0) return formulaError("#VALUE!");
        const pairs: Array<{ values: FormulaValue[]; matcher: (v: FormulaValue) => boolean }> = [];
        for (let i = 0; i + 1 < args.length; i += 2) {
          pairs.push({ values: flattenCells(args[i]), matcher: makeCriteriaMatcher(scalarArg(i + 1)) });
        }
        const len = Math.min(...pairs.map((p) => p.values.length));
        let count = 0;
        for (let i = 0; i < len; i++) if (pairs.every((p) => p.matcher(p.values[i]))) count++;
        return count;
      }
      case "SUMIFS":
      case "AVERAGEIFS": {
        if (args.length < 3 || args.length % 2 === 0) return formulaError("#VALUE!");
        const sumValues = flattenCells(args[0]);
        const pairs: Array<{ values: FormulaValue[]; matcher: (v: FormulaValue) => boolean }> = [];
        for (let i = 1; i + 1 < args.length; i += 2) {
          pairs.push({ values: flattenCells(args[i]), matcher: makeCriteriaMatcher(scalarArg(i + 1)) });
        }
        const len = Math.min(sumValues.length, ...pairs.map((p) => p.values.length));
        const matched: number[] = [];
        for (let i = 0; i < len; i++) {
          if (!pairs.every((p) => p.matcher(p.values[i]))) continue;
          const n = toNumber(sumValues[i]);
          if (typeof n === "number") matched.push(n);
        }
        if (fn === "AVERAGEIFS") return matched.length ? matched.reduce((a, b) => a + b, 0) / matched.length : formulaError("#DIV/0!");
        return matched.reduce((a, b) => a + b, 0);
      }
      case "MAXIFS":
      case "MINIFS": {
        if (args.length < 3 || args.length % 2 === 0) return formulaError("#VALUE!");
        const valueCells = flattenCells(args[0]);
        const pairs: Array<{ values: FormulaValue[]; matcher: (v: FormulaValue) => boolean }> = [];
        for (let i = 1; i + 1 < args.length; i += 2) {
          pairs.push({ values: flattenCells(args[i]), matcher: makeCriteriaMatcher(scalarArg(i + 1)) });
        }
        const len = Math.min(valueCells.length, ...pairs.map((p) => p.values.length));
        const matched: number[] = [];
        for (let i = 0; i < len; i++) {
          if (!pairs.every((p) => p.matcher(p.values[i]))) continue;
          const n = toNumber(valueCells[i]);
          if (typeof n === "number") matched.push(n);
        }
        if (matched.length === 0) return 0;
        return fn === "MAXIFS" ? Math.max(...matched) : Math.min(...matched);
      }
      case "ROUND": {
        const n = numArg(0);
        const d = numArg(1);
        if (isFormulaError(n)) return n;
        if (isFormulaError(d)) return d;
        return roundTo(n, Math.trunc(d), "round");
      }
      case "ROUNDUP": {
        const n = numArg(0);
        const d = numArg(1);
        if (isFormulaError(n)) return n;
        if (isFormulaError(d)) return d;
        return roundTo(n, Math.trunc(d), "up");
      }
      case "ROUNDDOWN": {
        const n = numArg(0);
        const d = numArg(1);
        if (isFormulaError(n)) return n;
        if (isFormulaError(d)) return d;
        return roundTo(n, Math.trunc(d), "down");
      }
      case "INT": { const n = numArg(0); return isFormulaError(n) ? n : Math.floor(n); }
      case "TRUNC": {
        const n = numArg(0);
        const d = numArg(1, 0);
        if (isFormulaError(n)) return n;
        if (isFormulaError(d)) return d;
        return Math.trunc(n * 10 ** d) / 10 ** d;
      }
      case "ABS": { const n = numArg(0); return isFormulaError(n) ? n : Math.abs(n); }
      case "SIGN": { const n = numArg(0); return isFormulaError(n) ? n : Math.sign(n); }
      case "SQRT": { const n = numArg(0); if (isFormulaError(n)) return n; return n < 0 ? formulaError("#NUM!") : Math.sqrt(n); }
      case "POWER": {
        const a = numArg(0); const b = numArg(1);
        if (isFormulaError(a)) return a;
        if (isFormulaError(b)) return b;
        return Math.pow(a, b);
      }
      case "MOD": {
        const a = numArg(0); const b = numArg(1);
        if (isFormulaError(a)) return a;
        if (isFormulaError(b)) return b;
        if (b === 0) return formulaError("#DIV/0!");
        return a - b * Math.floor(a / b);
      }
      case "CEILING": {
        const a = numArg(0); const b = numArg(1, 1);
        if (isFormulaError(a)) return a;
        if (isFormulaError(b)) return b;
        if (b === 0) return 0;
        return Math.ceil(a / b) * b;
      }
      case "FLOOR": {
        const a = numArg(0); const b = numArg(1, 1);
        if (isFormulaError(a)) return a;
        if (isFormulaError(b)) return b;
        if (b === 0) return formulaError("#DIV/0!");
        return Math.floor(a / b) * b;
      }
      case "EXP": { const n = numArg(0); return isFormulaError(n) ? n : Math.exp(n); }
      case "LN": { const n = numArg(0); if (isFormulaError(n)) return n; return n <= 0 ? formulaError("#NUM!") : Math.log(n); }
      case "LOG": {
        const n = numArg(0); const base = numArg(1, 10);
        if (isFormulaError(n)) return n;
        if (isFormulaError(base)) return base;
        if (n <= 0 || base <= 0 || base === 1) return formulaError("#NUM!");
        return Math.log(n) / Math.log(base);
      }
      case "LOG10": { const n = numArg(0); if (isFormulaError(n)) return n; return n <= 0 ? formulaError("#NUM!") : Math.log10(n); }
      case "PI": return Math.PI;
      case "RAND": return Math.random();
      case "RANDBETWEEN": {
        const lo = numArg(0); const hi = numArg(1);
        if (isFormulaError(lo)) return lo;
        if (isFormulaError(hi)) return hi;
        return Math.floor(Math.random() * (Math.floor(hi) - Math.ceil(lo) + 1)) + Math.ceil(lo);
      }
      case "LEN": { const s = textArg(0); return isFormulaError(s) ? s : s.length; }
      case "LEFT": {
        const s = textArg(0); const n = numArg(1, 1);
        if (isFormulaError(s)) return s;
        if (isFormulaError(n)) return n;
        return s.slice(0, Math.max(0, Math.trunc(n)));
      }
      case "RIGHT": {
        const s = textArg(0); const n = numArg(1, 1);
        if (isFormulaError(s)) return s;
        if (isFormulaError(n)) return n;
        return n <= 0 ? "" : s.slice(-Math.trunc(n));
      }
      case "MID": {
        const s = textArg(0); const start = numArg(1, 1); const len = numArg(2, 0);
        if (isFormulaError(s)) return s;
        if (isFormulaError(start)) return start;
        if (isFormulaError(len)) return len;
        return s.slice(Math.max(0, Math.trunc(start) - 1), Math.max(0, Math.trunc(start) - 1 + Math.trunc(len)));
      }
      case "UPPER": { const s = textArg(0); return isFormulaError(s) ? s : s.toUpperCase(); }
      case "LOWER": { const s = textArg(0); return isFormulaError(s) ? s : s.toLowerCase(); }
      case "PROPER": { const s = textArg(0); return isFormulaError(s) ? s : s.replace(/\w\S*/g, (w) => w[0].toUpperCase() + w.slice(1).toLowerCase()); }
      case "TRIM": { const s = textArg(0); return isFormulaError(s) ? s : s.trim().replace(/\s+/g, " "); }
      case "CONCAT":
      case "CONCATENATE": {
        let out = "";
        for (const arg of args) {
          for (const v of flattenCells(arg)) {
            if (isFormulaError(v)) return v;
            out += toText(v);
          }
        }
        return out;
      }
      case "TEXTJOIN": {
        const delim = textArg(0);
        if (isFormulaError(delim)) return delim;
        const ignoreEmpty = toBool(scalarArg(1));
        if (isFormulaError(ignoreEmpty)) return ignoreEmpty;
        const parts: string[] = [];
        for (const arg of args.slice(2)) for (const v of flattenCells(arg)) {
          if (isFormulaError(v)) return v;
          if (ignoreEmpty && isEmptyCell(v)) continue;
          parts.push(toText(v));
        }
        return parts.join(delim);
      }
      case "FIND":
      case "SEARCH": {
        const needle = textArg(0); const hay = textArg(1); const start = numArg(2, 1);
        if (isFormulaError(needle)) return needle;
        if (isFormulaError(hay)) return hay;
        if (isFormulaError(start)) return start;
        const from = Math.max(0, Math.trunc(start) - 1);
        const idx = fn === "FIND" ? hay.indexOf(needle, from) : hay.toLowerCase().indexOf(needle.toLowerCase(), from);
        return idx < 0 ? formulaError("#VALUE!") : idx + 1;
      }
      case "SUBSTITUTE": {
        const s = textArg(0); const oldS = textArg(1); const newS = textArg(2);
        if (isFormulaError(s)) return s;
        if (isFormulaError(oldS)) return oldS;
        if (isFormulaError(newS)) return newS;
        if (oldS === "") return s;
        if (args.length >= 4) {
          const inst = numArg(3, 1);
          if (isFormulaError(inst)) return inst;
          let count = 0; let idx = -1; let pos = 0;
          while (true) {
            idx = s.indexOf(oldS, pos);
            if (idx < 0) break;
            count++;
            if (count === Math.trunc(inst)) return s.slice(0, idx) + newS + s.slice(idx + oldS.length);
            pos = idx + oldS.length;
          }
          return s;
        }
        return s.split(oldS).join(newS);
      }
      case "REPLACE": {
        const s = textArg(0); const start = numArg(1, 1); const len = numArg(2, 0); const rep = textArg(3);
        if (isFormulaError(s)) return s;
        if (isFormulaError(start)) return start;
        if (isFormulaError(len)) return len;
        if (isFormulaError(rep)) return rep;
        const st = Math.max(0, Math.trunc(start) - 1);
        return s.slice(0, st) + rep + s.slice(st + Math.max(0, Math.trunc(len)));
      }
      case "REPT": {
        const s = textArg(0); const n = numArg(1, 0);
        if (isFormulaError(s)) return s;
        if (isFormulaError(n)) return n;
        return n > 0 ? s.repeat(Math.min(10000, Math.trunc(n))) : "";
      }
      case "VALUE": {
        const s = textArg(0);
        if (isFormulaError(s)) return s;
        const cleaned = s.replace(/[$,%\s]/g, "");
        const n = Number(cleaned);
        if (!Number.isFinite(n)) return formulaError("#VALUE!");
        return s.trim().endsWith("%") ? n / 100 : n;
      }
      case "TEXT": {
        const v = scalarArg(0); const fmt = textArg(1);
        if (isFormulaError(v)) return v;
        if (isFormulaError(fmt)) return fmt;
        const n = toNumber(v);
        if (isFormulaError(n)) return fmt;
        return formatTextNumber(n, fmt);
      }
      case "CHAR": { const n = numArg(0); return isFormulaError(n) ? n : String.fromCharCode(Math.trunc(n)); }
      case "CODE": { const s = textArg(0); return isFormulaError(s) ? s : s.charCodeAt(0) || formulaError("#VALUE!"); }
      case "VLOOKUP": {
        const lookup = scalarArg(0);
        if (isFormulaError(lookup)) return lookup;
        const table = rangeArg(1);
        if (!table) return formulaError("#VALUE!");
        const colIdx = numArg(2, 1);
        if (isFormulaError(colIdx)) return colIdx;
        const approx = toBool(scalarArg(3));
        if (isFormulaError(approx)) return approx;
        const c = Math.trunc(colIdx) - 1;
        if (c < 0 || c >= (table.cells[0]?.length ?? 0)) return formulaError("#REF!");
        const lk = toText(lookup).toLowerCase();
        let found: FormulaValue | null = null;
        for (const row of table.cells) {
          const cell = row[0] ?? "";
          const text = toText(cell).toLowerCase();
          if (!approx) {
            if (text === lk || toNumber(cell) === toNumber(lookup)) { found = row[c] ?? ""; break; }
          } else {
            if (text <= lk) found = row[c] ?? ""; else break;
          }
        }
        return found === null ? formulaError("#N/A") : found;
      }
      case "HLOOKUP": {
        const lookup = scalarArg(0);
        if (isFormulaError(lookup)) return lookup;
        const table = rangeArg(1);
        if (!table) return formulaError("#VALUE!");
        const rowIdx = numArg(2, 1);
        if (isFormulaError(rowIdx)) return rowIdx;
        const c = Math.trunc(rowIdx) - 1;
        if (c < 0 || c >= table.cells.length) return formulaError("#REF!");
        const lk = toText(lookup).toLowerCase();
        const header = table.cells[0] ?? [];
        let idx = -1;
        for (let i = 0; i < header.length; i++) {
          if (toText(header[i]).toLowerCase() === lk) { idx = i; break; }
        }
        return idx < 0 ? formulaError("#N/A") : (table.cells[c]?.[idx] ?? "");
      }
      case "INDEX": {
        const table = rangeArg(0);
        if (!table) return scalarArg(0);
        const rowNum = numArg(1, 1);
        const colNum = numArg(2, 1);
        if (isFormulaError(rowNum)) return rowNum;
        if (isFormulaError(colNum)) return colNum;
        const r = Math.trunc(rowNum) - 1;
        const c = Math.trunc(colNum) - 1;
        if (r < 0 || c < 0) return formulaError("#REF!");
        if (r >= table.cells.length || c >= (table.cells[r]?.length ?? 0)) return formulaError("#REF!");
        return table.cells[r][c] ?? "";
      }
      case "MATCH": {
        const lookup = scalarArg(0);
        if (isFormulaError(lookup)) return lookup;
        const values = flattenCells(args[1] ?? null);
        const matchType = numArg(2, 1);
        if (isFormulaError(matchType)) return matchType;
        const lk = toText(lookup).toLowerCase();
        const ln = toNumber(lookup);
        if (matchType === 0) {
          const idx = values.findIndex((v) => toText(v).toLowerCase() === lk || (typeof ln === "number" && toNumber(v) === ln));
          return idx < 0 ? formulaError("#N/A") : idx + 1;
        }
        let best = -1;
        for (let i = 0; i < values.length; i++) {
          const a = toNumber(values[i]);
          const b = typeof ln === "number" ? ln : NaN;
          if (typeof a !== "number" || !Number.isFinite(b)) continue;
          if (matchType > 0 ? a <= b : a >= b) best = i;
        }
        return best < 0 ? formulaError("#N/A") : best + 1;
      }
      case "XLOOKUP": {
        const lookup = scalarArg(0);
        if (isFormulaError(lookup)) return lookup;
        const lookupValues = flattenCells(args[1] ?? null);
        const retRaw = args[2];
        const returnValues = flattenCells(retRaw ?? null);
        const matchMode = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        if (isFormulaError(matchMode)) return matchMode;
        const searchMode = args[5] !== undefined && args[5] !== null ? numArg(5, 1) : 1;
        if (isFormulaError(searchMode)) return searchMode;
        const idx = xmatchIndex(lookup, lookupValues, Math.trunc(matchMode), Math.trunc(searchMode));
        if (idx < 0) return args[3] !== undefined && args[3] !== null ? scalarize(args[3]) : formulaError("#N/A");
        if (isRangeValue(retRaw)) {
          const retRows = retRaw.cells.length;
          const retCols = retRaw.cells[0]?.length ?? 0;
          if (retRows === lookupValues.length && retCols > 1) {
            return rangeFromCells([retRaw.cells[idx].slice()]);
          }
        }
        return returnValues[idx] ?? formulaError("#N/A");
      }
      case "CHOOSE": {
        const index = numArg(0, 1);
        if (isFormulaError(index)) return index;
        const i = Math.trunc(index);
        if (i < 1 || i >= args.length) return formulaError("#VALUE!");
        return scalarArg(i);
      }
      case "ISBLANK": return isEmptyCell(scalarArg(0));
      case "ISNUMBER": { const v = scalarArg(0); return typeof v === "number" && Number.isFinite(v); }
      case "ISTEXT": { const v = scalarArg(0); return typeof v === "string" && v !== ""; }
      case "ISLOGICAL": return typeof scalarArg(0) === "boolean";
      case "ISERROR": return isFormulaError(scalarArg(0));
      case "ISNA": { const v = scalarArg(0); return isFormulaError(v) && v.__formulaError === "#N/A"; }
      case "NA": return formulaError("#N/A");
      case "N": {
        const v = scalarArg(0);
        if (isFormulaError(v)) return v;
        if (typeof v === "number") return v;
        if (typeof v === "boolean") return v ? 1 : 0;
        return 0;
      }
      case "T": {
        const v = scalarArg(0);
        return typeof v === "string" ? v : "";
      }
      case "DATE": {
        const y = numArg(0); const m = numArg(1); const d = numArg(2);
        if (isFormulaError(y)) return y;
        if (isFormulaError(m)) return m;
        if (isFormulaError(d)) return d;
        const dt = new Date(Date.UTC(Math.trunc(y), Math.trunc(m) - 1, Math.trunc(d)));
        if (!Number.isFinite(dt.getTime())) return formulaError("#NUM!");
        return excelSerialFromParts(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
      }
      case "TIME": {
        const h = numArg(0); const m = numArg(1); const s = numArg(2);
        if (isFormulaError(h)) return h;
        if (isFormulaError(m)) return m;
        if (isFormulaError(s)) return s;
        const total = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s);
        if (total < 0) return formulaError("#NUM!");
        return (total % 86400) / 86400;
      }
      case "DATEVALUE": {
        const raw = textArg(0);
        if (isFormulaError(raw)) return raw;
        const p = parseDateParts(raw);
        if (!p) return formulaError("#VALUE!");
        return excelSerialFromParts(p.y, p.m, p.d);
      }
      case "TIMEVALUE": {
        const raw = textArg(0);
        if (isFormulaError(raw)) return raw;
        const t = parseTimeParts(raw);
        if (!t) return formulaError("#VALUE!");
        return (t.h * 3600 + t.m * 60 + t.s) / 86400;
      }
      case "TODAY": {
        const now = new Date();
        return excelSerialFromParts(now.getFullYear(), now.getMonth() + 1, now.getDate());
      }
      case "NOW": {
        const now = new Date();
        const serial = excelSerialFromParts(now.getFullYear(), now.getMonth() + 1, now.getDate());
        return serial + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds() + now.getMilliseconds() / 1000) / 86400;
      }
      case "YEAR":
      case "MONTH":
      case "DAY": {
        const parts = parseDateParts(scalarArg(0));
        if (!parts) return formulaError("#VALUE!");
        return fn === "YEAR" ? parts.y : fn === "MONTH" ? parts.m : parts.d;
      }
      case "WEEKDAY": {
        const parts = parseDateParts(scalarArg(0));
        if (!parts) return formulaError("#VALUE!");
        const type = numArg(1, 1);
        if (isFormulaError(type)) return type;
        const dt = new Date(Date.UTC(parts.y, parts.m - 1, parts.d));
        const jsDay = dt.getUTCDay();
        return type === 2 ? (jsDay === 0 ? 7 : jsDay) : type === 3 ? (jsDay === 0 ? 6 : jsDay - 1) : jsDay + 1;
      }
      case "HOUR":
      case "MINUTE":
      case "SECOND": {
        const t = parseTimeParts(scalarArg(0));
        if (!t) return formulaError("#VALUE!");
        return fn === "HOUR" ? t.h : fn === "MINUTE" ? t.m : t.s;
      }
      case "EDATE":
      case "EOMONTH": {
        const start = serialDayFrom(scalarArg(0));
        const months = numArg(1);
        if (start === null) return formulaError("#VALUE!");
        if (isFormulaError(months)) return months;
        const out = fn === "EDATE" ? addMonthsSerial(start, months) : endOfMonthSerial(start, months);
        return out === null ? formulaError("#VALUE!") : out;
      }
      case "DAYS": {
        const end = serialDayFrom(scalarArg(0));
        const start = serialDayFrom(scalarArg(1));
        if (end === null || start === null) return formulaError("#VALUE!");
        return Math.floor(end) - Math.floor(start);
      }
      case "DATEDIF": {
        const start = serialDayFrom(scalarArg(0));
        const end = serialDayFrom(scalarArg(1));
        const unitRaw = textArg(2);
        if (start === null || end === null) return formulaError("#VALUE!");
        if (isFormulaError(unitRaw)) return unitRaw;
        if (end < start) return formulaError("#NUM!");
        const a = parseDateParts(start);
        const b = parseDateParts(end);
        if (!a || !b) return formulaError("#VALUE!");
        const unit = unitRaw.toUpperCase();
        const monthsBetween = (b.y - a.y) * 12 + (b.m - a.m) - (b.d < a.d ? 1 : 0);
        if (unit === "D") return Math.floor(end) - Math.floor(start);
        if (unit === "M") return monthsBetween;
        if (unit === "Y") return Math.floor(monthsBetween / 12);
        if (unit === "YM") return monthsBetween % 12;
        if (unit === "MD") {
          if (b.d >= a.d) return b.d - a.d;
          const prevMonth = b.m === 1 ? 12 : b.m - 1;
          const prevYear = b.m === 1 ? b.y - 1 : b.y;
          return daysInMonth(prevYear, prevMonth) - a.d + b.d;
        }
        if (unit === "YD") {
          const anniversary = excelSerialFromParts(b.y, a.m, Math.min(a.d, daysInMonth(b.y, a.m)));
          if (anniversary > Math.floor(end)) {
            const prev = excelSerialFromParts(b.y - 1, a.m, Math.min(a.d, daysInMonth(b.y - 1, a.m)));
            return Math.floor(end) - prev;
          }
          return Math.floor(end) - anniversary;
        }
        return formulaError("#NUM!");
      }
      case "NETWORKDAYS":
      case "WORKDAY": {
        const start = serialDayFrom(scalarArg(0));
        if (start === null) return formulaError("#VALUE!");
        const holidays = holidaySet(args[2]);
        if (isFormulaError(holidays)) return holidays;
        if (fn === "NETWORKDAYS") {
          const end = serialDayFrom(scalarArg(1));
          if (end === null) return formulaError("#VALUE!");
          const a = Math.floor(start);
          const b = Math.floor(end);
          const dir = b >= a ? 1 : -1;
          let count = 0;
          for (let d = a; dir > 0 ? d <= b : d >= b; d += dir) {
            if (!isWeekendSerial(d) && !holidays.has(d)) count += dir;
          }
          return count;
        }
        const days = numArg(1);
        if (isFormulaError(days)) return days;
        let remaining = Math.trunc(days);
        let cur = Math.floor(start);
        if (remaining === 0) return cur;
        const dir = remaining > 0 ? 1 : -1;
        remaining = Math.abs(remaining);
        let guard = 0;
        while (remaining > 0 && guard < 2_000_000) {
          cur += dir;
          guard++;
          if (!isWeekendSerial(cur) && !holidays.has(cur)) remaining--;
        }
        if (remaining > 0) return formulaError("#NUM!");
        return cur;
      }
      case "WEEKNUM":
      case "ISOWEEKNUM": {
        const serial = serialDayFrom(scalarArg(0));
        if (serial === null) return formulaError("#VALUE!");
        const p = parseDateParts(serial);
        if (!p) return formulaError("#VALUE!");
        const ms = utcDateMs(p.y, p.m, p.d);
        const dayOfYear = Math.floor((ms - Date.UTC(p.y, 0, 1)) / DAY_MS) + 1;
        const returnType = fn === "ISOWEEKNUM" ? 21 : (args[1] !== undefined && args[1] !== null ? Math.trunc(numArg(1, 1) as number) : 1);
        if (isFormulaError(returnType)) return returnType;
        if (returnType === 21) {
          const dt = new Date(isoDateFromMs(ms));
          const day = dt.getUTCDay() || 7;
          dt.setUTCDate(dt.getUTCDate() + 4 - day);
          const yearStart = Date.UTC(dt.getUTCFullYear(), 0, 1);
          return Math.ceil((((dt.getTime() - yearStart) / DAY_MS) + 1) / 7);
        }
        const jan1 = new Date(Date.UTC(p.y, 0, 1)).getUTCDay();
        const mondayStart = returnType === 2 || returnType === 11;
        const offset = mondayStart ? (jan1 === 0 ? 6 : jan1 - 1) : jan1;
        return Math.floor((dayOfYear - 1 + offset) / 7) + 1;
      }
      case "DAYS360": {
        const start = serialDayFrom(scalarArg(0));
        const end = serialDayFrom(scalarArg(1));
        if (start === null || end === null) return formulaError("#VALUE!");
        const euro = args[2] !== undefined && args[2] !== null ? toBool(scalarArg(2)) : false;
        if (isFormulaError(euro)) return euro;
        const a = parseDateParts(start);
        const b = parseDateParts(end);
        if (!a || !b) return formulaError("#VALUE!");
        let d1 = a.d;
        let d2 = b.d;
        if (euro) {
          d1 = Math.min(d1, 30);
          d2 = Math.min(d2, 30);
        } else {
          if (d1 === 31) d1 = 30;
          if (d2 === 31 && d1 >= 30) d2 = 30;
        }
        return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1);
      }
      case "YEARFRAC": {
        const start = serialDayFrom(scalarArg(0));
        const end = serialDayFrom(scalarArg(1));
        if (start === null || end === null) return formulaError("#VALUE!");
        const basis = args[2] !== undefined && args[2] !== null ? Math.trunc(numArg(2, 0) as number) : 0;
        if (isFormulaError(basis)) return basis;
        const actual = Math.abs(Math.floor(end) - Math.floor(start));
        if (basis === 1) {
          const a = parseDateParts(start);
          const b = parseDateParts(end);
          if (!a || !b) return formulaError("#VALUE!");
          const years = Math.abs(b.y - a.y) + 1;
          const totalDays = (Date.UTC(Math.max(a.y, b.y) + 1, 0, 1) - Date.UTC(Math.min(a.y, b.y), 0, 1)) / DAY_MS;
          return actual / (totalDays / years);
        }
        if (basis === 2) return actual / 360;
        if (basis === 3) return actual / 365;
        if (basis === 4) {
          const a = parseDateParts(start);
          const b = parseDateParts(end);
          if (!a || !b) return formulaError("#VALUE!");
          const d1 = Math.min(a.d, 30);
          const d2 = Math.min(b.d, 30);
          return ((b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1)) / 360;
        }
        if (basis === 0) {
          const a = parseDateParts(start);
          const b = parseDateParts(end);
          if (!a || !b) return formulaError("#VALUE!");
          let d1 = a.d;
          let d2 = b.d;
          if (d1 === 31) d1 = 30;
          if (d2 === 31 && d1 >= 30) d2 = 30;
          return ((b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1)) / 360;
        }
        return formulaError("#NUM!");
      }
      case "PMT": {
        const rate = numArg(0); const nper = numArg(1); const pv = numArg(2);
        if (isFormulaError(rate)) return rate;
        if (isFormulaError(nper)) return nper;
        if (isFormulaError(pv)) return pv;
        const fv = args[3] !== undefined && args[3] !== null ? numArg(3, 0) : 0;
        const type = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        if (isFormulaError(fv)) return fv;
        if (isFormulaError(type)) return type;
        const out = pmtCalc(rate, nper, pv, fv, Math.trunc(type) === 1 ? 1 : 0);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "FV": {
        const rate = numArg(0); const nper = numArg(1); const pmt = numArg(2);
        if (isFormulaError(rate)) return rate;
        if (isFormulaError(nper)) return nper;
        if (isFormulaError(pmt)) return pmt;
        const pv = args[3] !== undefined && args[3] !== null ? numArg(3, 0) : 0;
        const type = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        if (isFormulaError(pv)) return pv;
        if (isFormulaError(type)) return type;
        const out = fvCalc(rate, nper, pmt, pv, Math.trunc(type) === 1 ? 1 : 0);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "PV": {
        const rate = numArg(0); const nper = numArg(1); const pmt = numArg(2);
        if (isFormulaError(rate)) return rate;
        if (isFormulaError(nper)) return nper;
        if (isFormulaError(pmt)) return pmt;
        const fv = args[3] !== undefined && args[3] !== null ? numArg(3, 0) : 0;
        const type = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        if (isFormulaError(fv)) return fv;
        if (isFormulaError(type)) return type;
        const out = pvCalc(rate, nper, pmt, fv, Math.trunc(type) === 1 ? 1 : 0);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "NPER": {
        const rate = numArg(0); const pmt = numArg(1); const pv = numArg(2);
        if (isFormulaError(rate)) return rate;
        if (isFormulaError(pmt)) return pmt;
        if (isFormulaError(pv)) return pv;
        const fv = args[3] !== undefined && args[3] !== null ? numArg(3, 0) : 0;
        const type = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        if (isFormulaError(fv)) return fv;
        if (isFormulaError(type)) return type;
        const out = nperCalc(rate, pmt, pv, fv, Math.trunc(type) === 1 ? 1 : 0);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "RATE": {
        const nper = numArg(0); const pmt = numArg(1); const pv = numArg(2);
        if (isFormulaError(nper)) return nper;
        if (isFormulaError(pmt)) return pmt;
        if (isFormulaError(pv)) return pv;
        const fv = args[3] !== undefined && args[3] !== null ? numArg(3, 0) : 0;
        const type = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        const guess = args[5] !== undefined && args[5] !== null ? numArg(5, 0.1) : 0.1;
        if (isFormulaError(fv)) return fv;
        if (isFormulaError(type)) return type;
        if (isFormulaError(guess)) return guess;
        const out = rateSolve(nper, pmt, pv, fv, Math.trunc(type) === 1 ? 1 : 0, guess);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "IPMT":
      case "PPMT": {
        const rate = numArg(0); const per = numArg(1); const nper = numArg(2); const pv = numArg(3);
        if (isFormulaError(rate)) return rate;
        if (isFormulaError(per)) return per;
        if (isFormulaError(nper)) return nper;
        if (isFormulaError(pv)) return pv;
        const fv = args[4] !== undefined && args[4] !== null ? numArg(4, 0) : 0;
        const type = args[5] !== undefined && args[5] !== null ? numArg(5, 0) : 0;
        if (isFormulaError(fv)) return fv;
        if (isFormulaError(type)) return type;
        const t = Math.trunc(type) === 1 ? 1 : 0;
        const ip = ipmtCalc(rate, per, nper, pv, fv, t);
        if (!Number.isFinite(ip)) return formulaError("#NUM!");
        if (fn === "IPMT") return ip;
        const pmt = pmtCalc(rate, nper, pv, fv, t);
        return Number.isFinite(pmt) ? pmt - ip : formulaError("#NUM!");
      }
      case "CUMIPMT":
      case "CUMPRINC": {
        const rate = numArg(0); const nper = numArg(1); const pv = numArg(2);
        if (isFormulaError(rate)) return rate;
        if (isFormulaError(nper)) return nper;
        if (isFormulaError(pv)) return pv;
        const start = numArg(3); const end = numArg(4); const type = numArg(5);
        if (isFormulaError(start)) return start;
        if (isFormulaError(end)) return end;
        if (isFormulaError(type)) return type;
        if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start || end > nper || (type !== 0 && type !== 1)) return formulaError("#NUM!");
        let sum = 0;
        const pmt = pmtCalc(rate, nper, pv, 0, Math.trunc(type));
        for (let p = Math.trunc(start); p <= Math.trunc(end); p++) {
          const ip = ipmtCalc(rate, p, nper, pv, 0, Math.trunc(type));
          sum += fn === "CUMIPMT" ? ip : pmt - ip;
        }
        return sum;
      }
      case "NPV": {
        const rate = numArg(0);
        if (isFormulaError(rate)) return rate;
        if (rate === -1) return formulaError("#DIV/0!");
        const values = numericValues(args.slice(1));
        if (isFormulaError(values)) return values;
        let sum = 0;
        for (let i = 0; i < values.length; i++) sum += values[i] / Math.pow(1 + rate, i + 1);
        return sum;
      }
      case "IRR": {
        const values = numericValues([args[0] ?? null]);
        if (isFormulaError(values)) return values;
        if (values.length < 2) return formulaError("#NUM!");
        const guess = args[1] !== undefined && args[1] !== null ? numArg(1, 0.1) : 0.1;
        if (isFormulaError(guess)) return guess;
        const out = irrSolve(values, guess);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "XNPV": {
        const rate = numArg(0);
        if (isFormulaError(rate)) return rate;
        const values = numericValues([args[1] ?? null]);
        if (isFormulaError(values)) return values;
        const datesRaw = flattenCells(args[2] ?? null);
        const dates: number[] = [];
        for (const d of datesRaw) {
          if (isFormulaError(d)) return d;
          const sd = serialDayFrom(d);
          if (sd === null) return formulaError("#VALUE!");
          dates.push(Math.floor(sd));
        }
        if (values.length === 0 || values.length !== dates.length) return formulaError("#NUM!");
        const out = xnpvCalc(rate, values, dates);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "XIRR": {
        const values = numericValues([args[0] ?? null]);
        if (isFormulaError(values)) return values;
        const datesRaw = flattenCells(args[1] ?? null);
        const dates: number[] = [];
        for (const d of datesRaw) {
          if (isFormulaError(d)) return d;
          const sd = serialDayFrom(d);
          if (sd === null) return formulaError("#VALUE!");
          dates.push(Math.floor(sd));
        }
        if (values.length < 2 || values.length !== dates.length) return formulaError("#NUM!");
        const guess = args[2] !== undefined && args[2] !== null ? numArg(2, 0.1) : 0.1;
        if (isFormulaError(guess)) return guess;
        const out = xirrSolve(values, dates, guess);
        return Number.isFinite(out) ? out : formulaError("#NUM!");
      }
      case "EFFECT":
      case "NOMINAL": {
        const a = numArg(0); const b = numArg(1);
        if (isFormulaError(a)) return a;
        if (isFormulaError(b)) return b;
        if (a <= 0 || b <= 0 || Math.trunc(b) < 1) return formulaError("#NUM!");
        const n = Math.trunc(b);
        if (fn === "EFFECT") return Math.pow(1 + a / n, n) - 1;
        if (a <= -1) return formulaError("#NUM!");
        return n * (Math.pow(1 + a, 1 / n) - 1);
      }
      case "SLN": {
        const cost = numArg(0); const salvage = numArg(1); const life = numArg(2);
        if (isFormulaError(cost)) return cost;
        if (isFormulaError(salvage)) return salvage;
        if (isFormulaError(life)) return life;
        if (life === 0) return formulaError("#DIV/0!");
        return (cost - salvage) / life;
      }
      case "SYD": {
        const cost = numArg(0); const salvage = numArg(1); const life = numArg(2); const per = numArg(3);
        if (isFormulaError(cost)) return cost;
        if (isFormulaError(salvage)) return salvage;
        if (isFormulaError(life)) return life;
        if (isFormulaError(per)) return per;
        if (life <= 0 || per <= 0 || per > life) return formulaError("#NUM!");
        return (cost - salvage) * (life - per + 1) * 2 / (life * (life + 1));
      }
      case "DDB": {
        const cost = numArg(0); const salvage = numArg(1); const life = numArg(2); const period = numArg(3);
        if (isFormulaError(cost)) return cost;
        if (isFormulaError(salvage)) return salvage;
        if (isFormulaError(life)) return life;
        if (isFormulaError(period)) return period;
        const factor = args[4] !== undefined && args[4] !== null ? numArg(4, 2) : 2;
        if (isFormulaError(factor)) return factor;
        if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0) return formulaError("#NUM!");
        let book = cost;
        let dep = 0;
        for (let p = 1; p <= Math.trunc(period); p++) {
          dep = Math.min(book * factor / life, Math.max(0, book - salvage));
          book -= dep;
        }
        return dep;
      }
      case "SUMPRODUCT": {
        if (args.length === 0) return formulaError("#VALUE!");
        const arrays = args.map((a) => flattenCells(a));
        const len = arrays[0].length;
        if (arrays.some((a) => a.length !== len)) return formulaError("#VALUE!");
        let total = 0;
        for (let i = 0; i < len; i++) {
          let prod = 1;
          for (const arr of arrays) {
            const v = arr[i];
            if (isFormulaError(v)) return v;
            if (typeof v === "number") prod *= v;
            else if (typeof v === "boolean") prod *= v ? 1 : 0;
            else if (typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v))) prod *= Number(v);
            else prod = 0;
          }
          total += prod;
        }
        return total;
      }
      case "GCD":
      case "LCM": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return 0;
        if (nums.some((n) => n < 0)) return formulaError("#NUM!");
        let acc = Math.trunc(nums[0]);
        for (let i = 1; i < nums.length; i++) {
          const v = Math.trunc(nums[i]);
          if (fn === "GCD") acc = gcdNumber(acc, v);
          else acc = acc === 0 || v === 0 ? 0 : Math.abs(acc * v) / (gcdNumber(acc, v) || 1);
        }
        return acc;
      }
      case "FACT":
      case "FACTDOUBLE": {
        const n = numArg(0);
        if (isFormulaError(n)) return n;
        const k = Math.trunc(n);
        if (k < 0 || k > 170) return formulaError("#NUM!");
        if (fn === "FACT") return factorialNum(k);
        let r = 1;
        for (let i = k; i > 1; i -= 2) r *= i;
        return r;
      }
      case "COMBIN":
      case "COMBINA":
      case "PERMUT": {
        const n = numArg(0); const k = numArg(1);
        if (isFormulaError(n)) return n;
        if (isFormulaError(k)) return k;
        const nn = Math.trunc(n);
        const kk = Math.trunc(k);
        if (nn < 0 || kk < 0 || (fn !== "COMBINA" && kk > nn)) return formulaError("#NUM!");
        if (fn === "PERMUT") return kk > nn ? formulaError("#NUM!") : factorialNum(nn) / factorialNum(nn - kk);
        if (fn === "COMBINA") return combNum(nn + kk - 1, kk);
        return combNum(nn, kk);
      }
      case "MROUND": {
        const value = numArg(0); const multiple = numArg(1);
        if (isFormulaError(value)) return value;
        if (isFormulaError(multiple)) return multiple;
        if (multiple === 0) return 0;
        if (value === 0) return 0;
        if ((value > 0) !== (multiple > 0)) return formulaError("#NUM!");
        const q = value / multiple;
        const rounded = Math.sign(q) * Math.floor(Math.abs(q) + 0.5 + 1e-12);
        return rounded * multiple;
      }
      case "QUOTIENT": {
        const num = numArg(0); const den = numArg(1);
        if (isFormulaError(num)) return num;
        if (isFormulaError(den)) return den;
        if (den === 0) return formulaError("#DIV/0!");
        return Math.trunc(num / den);
      }
      case "EVEN":
      case "ODD": {
        const n = numArg(0);
        if (isFormulaError(n)) return n;
        const sign = n < 0 ? -1 : 1;
        let x = Math.ceil(Math.abs(n) - 1e-12);
        if (fn === "EVEN") {
          if (x % 2 !== 0) x += 1;
        } else if (x % 2 === 0) {
          x += 1;
        }
        return sign * x;
      }
      case "DEGREES":
      case "RADIANS":
      case "SIN":
      case "COS":
      case "TAN":
      case "ASIN":
      case "ACOS":
      case "ATAN":
      case "SINH":
      case "COSH":
      case "TANH":
      case "ASINH":
      case "ACOSH":
      case "ATANH":
      case "SEC":
      case "CSC":
      case "COT":
      case "SQRTPI": {
        const n = numArg(0);
        if (isFormulaError(n)) return n;
        switch (fn) {
          case "DEGREES": return n * 180 / Math.PI;
          case "RADIANS": return n * Math.PI / 180;
          case "SIN": return Math.sin(n);
          case "COS": return Math.cos(n);
          case "TAN": return Math.tan(n);
          case "ASIN": return n < -1 || n > 1 ? formulaError("#NUM!") : Math.asin(n);
          case "ACOS": return n < -1 || n > 1 ? formulaError("#NUM!") : Math.acos(n);
          case "ATAN": return Math.atan(n);
          case "SINH": return Math.sinh(n);
          case "COSH": return Math.cosh(n);
          case "TANH": return Math.tanh(n);
          case "ASINH": return Math.asinh(n);
          case "ACOSH": return n < 1 ? formulaError("#NUM!") : Math.acosh(n);
          case "ATANH": return Math.abs(n) >= 1 ? formulaError("#NUM!") : Math.atanh(n);
          case "SEC": return 1 / Math.cos(n);
          case "CSC": return 1 / Math.sin(n);
          case "COT": return 1 / Math.tan(n);
          default: return n < 0 ? formulaError("#NUM!") : Math.sqrt(n * Math.PI);
        }
      }
      case "ATAN2": {
        const x = numArg(0); const y = numArg(1);
        if (isFormulaError(x)) return x;
        if (isFormulaError(y)) return y;
        if (x === 0 && y === 0) return formulaError("#DIV/0!");
        return Math.atan2(y, x);
      }
      case "AVERAGEA":
      case "MAXA":
      case "MINA": {
        const vals = averageValuesA(args);
        if (isFormulaError(vals)) return vals;
        if (vals.length === 0) return fn === "AVERAGEA" ? formulaError("#DIV/0!") : 0;
        if (fn === "AVERAGEA") return vals.reduce((a, b) => a + b, 0) / vals.length;
        return fn === "MAXA" ? Math.max(...vals) : Math.min(...vals);
      }
      case "GEOMEAN":
      case "HARMEAN": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0 || nums.some((n) => n <= 0)) return formulaError("#NUM!");
        if (fn === "GEOMEAN") {
          const sumLogs = nums.reduce((a, b) => a + Math.log(b), 0);
          return Math.exp(sumLogs / nums.length);
        }
        return nums.length / nums.reduce((a, b) => a + 1 / b, 0);
      }
      case "AVEDEV":
      case "DEVSQ": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        if (nums.length === 0) return formulaError("#NUM!");
        const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
        if (fn === "AVEDEV") return nums.reduce((a, b) => a + Math.abs(b - mean), 0) / nums.length;
        return nums.reduce((a, b) => a + (b - mean) ** 2, 0);
      }
      case "CORREL":
      case "PEARSON":
      case "COVARIANCE.P":
      case "COVARIANCE.S":
      case "SLOPE":
      case "INTERCEPT":
      case "RSQ":
      case "STEYX": {
        const pairs = pairedNumbers(args[0] ?? null, args[1] ?? null);
        if (isFormulaError(pairs)) return pairs;
        const { xs, ys } = pairs;
        const n = xs.length;
        if (n < 2) return fn === "STEYX" ? formulaError("#DIV/0!") : formulaError("#DIV/0!");
        const mx = xs.reduce((a, b) => a + b, 0) / n;
        const my = ys.reduce((a, b) => a + b, 0) / n;
        let sxx = 0, syy = 0, sxy = 0;
        for (let i = 0; i < n; i++) {
          const dx = xs[i] - mx;
          const dy = ys[i] - my;
          sxx += dx * dx;
          syy += dy * dy;
          sxy += dx * dy;
        }
        if (fn === "COVARIANCE.P") return sxy / n;
        if (fn === "COVARIANCE.S") return n > 1 ? sxy / (n - 1) : formulaError("#DIV/0!");
        if (sxx === 0 || syy === 0) return formulaError("#DIV/0!");
        if (fn === "CORREL" || fn === "PEARSON") return sxy / Math.sqrt(sxx * syy);
        const stats = linearStats(xs, ys);
        if (!stats) return formulaError("#DIV/0!");
        if (fn === "SLOPE") return stats.slope;
        if (fn === "INTERCEPT") return stats.intercept;
        if (fn === "RSQ") return stats.r2;
        return stats.steyx;
      }
      case "FORECAST":
      case "FORECAST.LINEAR": {
        const x = numArg(0);
        if (isFormulaError(x)) return x;
        const pairs = pairedNumbers(args[1] ?? null, args[2] ?? null);
        if (isFormulaError(pairs)) return pairs;
        const stats = linearStats(pairs.xs, pairs.ys);
        if (!stats) return formulaError("#DIV/0!");
        return stats.intercept + stats.slope * x;
      }
      case "TRIMMEAN": {
        const nums = numericValues([args[0] ?? null]);
        if (isFormulaError(nums)) return nums;
        const percent = numArg(1);
        if (isFormulaError(percent)) return percent;
        if (nums.length === 0 || percent < 0 || percent >= 1) return formulaError("#NUM!");
        const sorted = [...nums].sort((a, b) => a - b);
        const trim = Math.floor(sorted.length * percent / 2);
        const kept = sorted.slice(trim, sorted.length - trim);
        if (kept.length === 0) return formulaError("#NUM!");
        return kept.reduce((a, b) => a + b, 0) / kept.length;
      }
      case "STANDARDIZE": {
        const x = numArg(0); const mean = numArg(1); const sd = numArg(2);
        if (isFormulaError(x)) return x;
        if (isFormulaError(mean)) return mean;
        if (isFormulaError(sd)) return sd;
        if (sd <= 0) return formulaError("#NUM!");
        return (x - mean) / sd;
      }
      case "PERCENTRANK":
      case "PERCENTRANK.INC":
      case "PERCENTRANK.EXC": {
        const nums = numericValues([args[0] ?? null]);
        if (isFormulaError(nums)) return nums;
        const x = numArg(1);
        if (isFormulaError(x)) return x;
        if (nums.length === 0) return formulaError("#NUM!");
        const sorted = [...nums].sort((a, b) => a - b);
        if (x < sorted[0] || x > sorted[sorted.length - 1]) return formulaError("#N/A");
        const sig = args[2] !== undefined && args[2] !== null ? Math.trunc(numArg(2, 3) as number) : 3;
        if (isFormulaError(sig)) return sig;
        let rank: number;
        if (fn === "PERCENTRANK.EXC") {
          const below = sorted.filter((v) => v < x).length;
          const exact = sorted.findIndex((v) => v === x);
          rank = exact >= 0 ? (exact + 1) / (sorted.length + 1) : (below + 1) / (sorted.length + 1);
        } else if (sorted.length === 1) {
          rank = 1;
        } else if (x <= sorted[0]) {
          rank = 0;
        } else if (x >= sorted[sorted.length - 1]) {
          rank = 1;
        } else {
          const exact = sorted.findIndex((v) => v === x);
          if (exact >= 0) {
            rank = exact / (sorted.length - 1);
          } else {
            let lo = 0;
            while (lo < sorted.length - 1 && sorted[lo + 1] < x) lo++;
            const frac = (x - sorted[lo]) / (sorted[lo + 1] - sorted[lo]);
            rank = (lo + frac) / (sorted.length - 1);
          }
        }
        const factor = Math.pow(10, Math.max(0, sig));
        return Math.trunc(rank * factor) / factor;
      }
      case "SKEW": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        const n = nums.length;
        if (n < 3) return formulaError("#DIV/0!");
        const mean = nums.reduce((a, b) => a + b, 0) / n;
        const s2 = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1);
        if (s2 === 0) return formulaError("#DIV/0!");
        const s = Math.sqrt(s2);
        const sum = nums.reduce((a, b) => a + ((b - mean) / s) ** 3, 0);
        return (n / ((n - 1) * (n - 2))) * sum;
      }
      case "KURT": {
        const nums = numericValues(args);
        if (isFormulaError(nums)) return nums;
        const n = nums.length;
        if (n < 4) return formulaError("#DIV/0!");
        const mean = nums.reduce((a, b) => a + b, 0) / n;
        const s2 = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1);
        if (s2 === 0) return formulaError("#DIV/0!");
        const s = Math.sqrt(s2);
        const sum4 = nums.reduce((a, b) => a + ((b - mean) / s) ** 4, 0);
        return (n * (n + 1) / ((n - 1) * (n - 2) * (n - 3))) * sum4 - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
      }
      case "FISHER":
      case "FISHERINV": {
        const x = numArg(0);
        if (isFormulaError(x)) return x;
        if (fn === "FISHERINV") return Math.tanh(x);
        if (Math.abs(x) >= 1) return formulaError("#NUM!");
        return 0.5 * Math.log((1 + x) / (1 - x));
      }
      case "EXACT": {
        const a = textArg(0); const b = textArg(1);
        if (isFormulaError(a)) return a;
        if (isFormulaError(b)) return b;
        return a === b;
      }
      case "TEXTBEFORE":
      case "TEXTAFTER": {
        const text = textArg(0);
        if (isFormulaError(text)) return text;
        const delims = flattenCells(args[1] ?? null).map((v) => toText(v));
        if (delims.length === 0 || delims.every((d) => d === "")) return formulaError("#N/A");
        const instance = args[2] !== undefined && args[2] !== null ? Math.trunc(numArg(2, 1) as number) : 1;
        if (isFormulaError(instance) || instance === 0) return isFormulaError(instance) ? instance : formulaError("#VALUE!");
        const matchMode = args[3] !== undefined && args[3] !== null ? (toBool(scalarArg(3)) ? 1 : 0) : 0;
        if (isFormulaError(matchMode)) return matchMode;
        const matchEnd = args[4] !== undefined && args[4] !== null ? toBool(scalarArg(4)) : false;
        if (isFormulaError(matchEnd)) return matchEnd;
        const notFound = args[5];
        const hay = (matchMode === 1 ? text.toLowerCase() : text);
        const hits: Array<{ index: number; length: number }> = [];
        for (const rawDelim of delims) {
          if (rawDelim === "") continue;
          const needle = matchMode === 1 ? rawDelim.toLowerCase() : rawDelim;
          let pos = 0;
          while (pos <= hay.length) {
            const at = hay.indexOf(needle, pos);
            if (at < 0) break;
            hits.push({ index: at, length: needle.length });
            pos = at + Math.max(1, needle.length);
          }
        }
        if (matchEnd) hits.push({ index: text.length, length: 0 });
        hits.sort((a, b) => a.index - b.index || b.length - a.length);
        // Deduplicate matches at the same position (keep longest delimiter).
        const uniqueHits: Array<{ index: number; length: number }> = [];
        for (const h of hits) {
          if (uniqueHits.length && uniqueHits[uniqueHits.length - 1].index === h.index) continue;
          uniqueHits.push(h);
        }
        const chosen = instance > 0 ? uniqueHits[instance - 1] : uniqueHits[uniqueHits.length + instance];
        if (!chosen) return notFound !== undefined ? scalarize(notFound) : formulaError("#N/A");
        if (fn === "TEXTBEFORE") return text.slice(0, chosen.index);
        return text.slice(chosen.index + chosen.length);
      }
      case "TEXTSPLIT": {
        const text = textArg(0);
        if (isFormulaError(text)) return text;
        const colDelims = args[1] !== undefined && args[1] !== null ? flattenCells(args[1]).map((v) => toText(v)).filter((d) => d !== "") : [];
        const rowDelims = args[2] !== undefined && args[2] !== null ? flattenCells(args[2]).map((v) => toText(v)).filter((d) => d !== "") : [];
        const ignoreEmpty = args[3] !== undefined && args[3] !== null ? toBool(scalarArg(3)) : false;
        if (isFormulaError(ignoreEmpty)) return ignoreEmpty;
        const matchMode = args[4] !== undefined && args[4] !== null ? (toBool(scalarArg(4)) ? 1 : 0) : 0;
        if (isFormulaError(matchMode)) return matchMode;
        const pad = args[5] !== undefined && args[5] !== null ? scalarize(args[5]) : formulaError("#N/A");
        const splitBy = (input: string, delimiters: string[]): string[] => {
          if (delimiters.length === 0) return [input];
          const work = matchMode === 1 ? input.toLowerCase() : input;
          const ds = matchMode === 1 ? delimiters.map((d) => d.toLowerCase()) : delimiters;
          const out: string[] = [];
          let pos = 0;
          while (pos <= input.length) {
            let best = -1;
            let bestLen = 0;
            for (const d of ds) {
              if (!d) continue;
              const at = work.indexOf(d, pos);
              if (at >= 0 && (best < 0 || at < best || (at === best && d.length > bestLen))) {
                best = at;
                bestLen = d.length;
              }
            }
            if (best < 0) { out.push(input.slice(pos)); break; }
            out.push(input.slice(pos, best));
            pos = best + bestLen;
          }
          return ignoreEmpty ? out.filter((x) => x !== "") : out;
        };
        const rowTexts = rowDelims.length > 0 ? splitBy(text, rowDelims) : [text];
        const grid: string[][] = rowTexts.map((r) => splitBy(r, colDelims));
        if (rowDelims.length === 0 && colDelims.length === 0) grid[0] = [text];
        const maxCols = Math.max(1, ...grid.map((r) => r.length));
        if (grid.length === 0 || maxCols === 0) return formulaError("#CALC!");
        const cells: FormulaValue[][] = grid.map((row) => {
          const out: FormulaValue[] = [];
          for (let c = 0; c < maxCols; c++) out.push(c < row.length ? row[c] : pad);
          return out;
        });
        return rangeFromCells(cells);
      }
      case "FIXED": {
        const value = numArg(0);
        if (isFormulaError(value)) return value;
        const decimals = args[1] !== undefined && args[1] !== null ? Math.trunc(numArg(1, 2) as number) : 2;
        if (isFormulaError(decimals)) return decimals;
        const noCommas = args[2] !== undefined && args[2] !== null ? toBool(scalarArg(2)) : false;
        if (isFormulaError(noCommas)) return noCommas;
        const rounded = decimals >= 0 ? roundTo(value, decimals, "round") : roundTo(value, decimals, "round");
        const dec = Math.max(0, Math.min(15, decimals));
        let text = rounded.toFixed(dec);
        if (!noCommas) {
          const neg = text.startsWith("-");
          if (neg) text = text.slice(1);
          const [ip, fp] = text.split(".");
          const grouped = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
          text = (neg ? "-" : "") + grouped + (fp !== undefined ? `.${fp}` : "");
        }
        return text;
      }
      case "DOLLAR": {
        const value = numArg(0);
        if (isFormulaError(value)) return value;
        const decimals = Math.max(0, Math.min(15, Math.trunc(args[1] !== undefined && args[1] !== null ? (numArg(1, 2) as number) : 2)));
        const suffix = decimals > 0 ? `.${"0".repeat(decimals)}` : "";
        return formatExcelNumber(value, `$#,##0${suffix};($#,##0${suffix})`);
      }
      case "NUMBERVALUE": {
        const raw = textArg(0);
        if (isFormulaError(raw)) return raw;
        const decSep = args[1] !== undefined && args[1] !== null ? (textArg(1) || ".") : ".";
        if (isFormulaError(decSep)) return decSep;
        const groupSep = args[2] !== undefined && args[2] !== null ? textArg(2) : ",";
        if (isFormulaError(groupSep)) return groupSep;
        let s = raw.replace(/\s+/g, "");
        let pctCount = 0;
        while (s.endsWith("%")) { pctCount++; s = s.slice(0, -1); }
        if (groupSep) s = s.split(groupSep).join("");
        if (decSep && decSep !== ".") {
          if (s.includes(".")) return formulaError("#VALUE!");
          s = s.split(decSep).join(".");
        }
        if (s !== "" && !/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(s)) return formulaError("#VALUE!");
        const n = Number(s);
        if (!Number.isFinite(n)) return formulaError("#VALUE!");
        return n / Math.pow(100, pctCount);
      }
      case "UNICHAR": {
        const n = numArg(0);
        if (isFormulaError(n)) return n;
        const code = Math.trunc(n);
        if (code < 1 || code > 0x10ffff) return formulaError("#VALUE!");
        try { return String.fromCodePoint(code); } catch { return formulaError("#VALUE!"); }
      }
      case "UNICODE": {
        const raw = textArg(0);
        if (isFormulaError(raw)) return raw;
        if (raw.length === 0) return formulaError("#VALUE!");
        return raw.codePointAt(0) ?? formulaError("#VALUE!");
      }
      case "CLEAN": {
        const raw = textArg(0);
        if (isFormulaError(raw)) return raw;
        return raw.replace(/[\u0000-\u001f]/g, "");
      }
      case "ISERR": {
        const v = scalarArg(0);
        return isFormulaError(v) && v.__formulaError !== "#N/A";
      }
      case "ISNONTEXT": {
        const v = scalarArg(0);
        return !(typeof v === "string");
      }
      case "ISEVEN":
      case "ISODD": {
        const n = numArg(0);
        if (isFormulaError(n)) return formulaError("#VALUE!");
        const even = Math.trunc(n) % 2 === 0;
        return fn === "ISEVEN" ? even : !even;
      }
      case "TYPE": {
        const raw = args[0];
        if (isRangeValue(raw) && (raw.cells.length > 1 || (raw.cells[0]?.length ?? 0) > 1)) return 64;
        const v = raw === undefined ? "" : scalarize(raw);
        if (isFormulaError(v)) return 16;
        if (typeof v === "number") return 1;
        if (typeof v === "string") return 2;
        if (typeof v === "boolean") return 4;
        return 1;
      }
      case "ERROR.TYPE": {
        const v = scalarArg(0);
        if (!isFormulaError(v)) return formulaError("#N/A");
        switch (v.__formulaError) {
          case "#NULL!": return 1;
          case "#DIV/0!": return 2;
          case "#VALUE!": return 3;
          case "#REF!": return 4;
          case "#NAME?": return 5;
          case "#NUM!": return 6;
          case "#N/A": return 7;
          case "#GETTING_DATA": return 8;
          case "#SPILL!": return 9;
          case "#CALC!": return 14;
          default: return formulaError("#N/A");
        }
      }
      case "XMATCH": {
        const lookup = scalarArg(0);
        if (isFormulaError(lookup)) return lookup;
        const values = flattenCells(args[1] ?? null);
        const matchMode = args[2] !== undefined && args[2] !== null ? numArg(2, 0) : 0;
        if (isFormulaError(matchMode)) return matchMode;
        const searchMode = args[3] !== undefined && args[3] !== null ? numArg(3, 1) : 1;
        if (isFormulaError(searchMode)) return searchMode;
        const idx = xmatchIndex(lookup, values, Math.trunc(matchMode), Math.trunc(searchMode));
        return idx < 0 ? formulaError("#N/A") : idx + 1;
      }
      case "LOOKUP": {
        const lookup = scalarArg(0);
        if (isFormulaError(lookup)) return lookup;
        const lookupValues = flattenCells(args[1] ?? null);
        const resultValues = args[2] !== undefined && args[2] !== null ? flattenCells(args[2]) : lookupValues;
        const idx = lookupApprox(lookup, lookupValues);
        return idx < 0 ? formulaError("#N/A") : (resultValues[idx] ?? formulaError("#N/A"));
      }
      case "FILTER": {
        const arr = matrixArg(0);
        const includeRaw = args[1];
        if (!arr || includeRaw === undefined) return formulaError("#VALUE!");
        const includeValues = flattenCells(includeRaw);
        const flags: boolean[] = [];
        for (const v of includeValues) {
          const b = toBool(v);
          if (isFormulaError(b)) return b;
          flags.push(b);
        }
        const { rows, cols } = matrixDimensions(arr);
        let out: FormulaValue[][] = [];
        const canFilterRows = flags.length === rows;
        const canFilterCols = flags.length === cols && cols > 1;
        if (canFilterCols && (!canFilterRows || cols < rows)) {
          const keep = flags;
          out = [];
          for (let r = 0; r < rows; r++) {
            const row: FormulaValue[] = [];
            for (let c = 0; c < cols; c++) if (keep[c]) row.push(arr[r][c] ?? "");
            if (row.length > 0) out.push(row);
          }
        } else if (canFilterRows) {
          for (let r = 0; r < rows; r++) if (flags[r]) out.push(arr[r].slice());
        } else {
          return formulaError("#VALUE!");
        }
        if (out.length === 0 || matrixDimensions(out).cols === 0) {
          if (args.length >= 3 && args[2] !== undefined) return args[2];
          return formulaError("#CALC!");
        }
        return rangeFromCells(out);
      }
      case "SORT": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const sortIndex = args[1] !== undefined && args[1] !== null ? numArg(1, 1) : 1;
        if (isFormulaError(sortIndex)) return sortIndex;
        const sortOrder = args[2] !== undefined && args[2] !== null ? numArg(2, 1) : 1;
        if (isFormulaError(sortOrder)) return sortOrder;
        const byCol = args[3] !== undefined && args[3] !== null ? boolArg(3) : false;
        if (isFormulaError(byCol)) return byCol;
        const order = Math.trunc(sortOrder) === -1 ? -1 : Math.trunc(sortOrder) === 1 ? 1 : 0;
        if (order === 0) return formulaError("#VALUE!");
        const idx = Math.trunc(sortIndex) - 1;
        const work = byCol ? transposeMatrix(arr) : arr.map((r) => r.slice());
        if (work.length === 0) return rangeFromCells(work);
        const cols = matrixDimensions(work).cols;
        if (idx < 0 || idx >= cols) return formulaError("#VALUE!");
        const indexed = work.map((row, i) => ({ row, i }));
        indexed.sort((a, b) => {
          const c = compareFormulaValues(a.row[idx] ?? "", b.row[idx] ?? "");
          if (c !== 0) return c * order;
          return a.i - b.i;
        });
        const sorted = indexed.map((x) => x.row);
        return rangeFromCells(byCol ? transposeMatrix(sorted) : sorted);
      }
      case "SORTBY": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const criteria: Array<{ values: FormulaValue[]; order: number }> = [];
        let i = 1;
        while (i < args.length) {
          const byArg = args[i];
          if (byArg === undefined || byArg === null) { i++; continue; }
          const values = flattenCells(byArg);
          let order = 1;
          if (i + 1 < args.length && !isRangeValue(args[i + 1])) {
            const o = numArg(i + 1, 1);
            if (isFormulaError(o)) return o;
            order = Math.trunc(o) === -1 ? -1 : Math.trunc(o) === 1 ? 1 : 0;
            if (order === 0) return formulaError("#VALUE!");
            i += 2;
          } else {
            i += 1;
          }
          criteria.push({ values, order });
          if (criteria.length >= 8) break;
        }
        if (criteria.length === 0) return rangeFromCells(arr);
        const indexed = arr.map((row, idx) => ({ row, i: idx }));
        indexed.sort((a, b) => {
          for (const crit of criteria) {
            const va = crit.values[a.i] ?? "";
            const vb = crit.values[b.i] ?? "";
            const c = compareFormulaValues(va, vb);
            if (c !== 0) return c * crit.order;
          }
          return a.i - b.i;
        });
        return rangeFromCells(indexed.map((x) => x.row));
      }
      case "UNIQUE": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const byCol = args[1] !== undefined && args[1] !== null ? boolArg(1) : false;
        if (isFormulaError(byCol)) return byCol;
        const exactlyOnce = args[2] !== undefined && args[2] !== null ? boolArg(2) : false;
        if (isFormulaError(exactlyOnce)) return exactlyOnce;
        const work = byCol ? transposeMatrix(arr) : arr.map((r) => r.slice());
        const keys = work.map((row) => row.map(valueKey).join("\u0001"));
        const counts = new Map<string, number>();
        for (const key of keys) counts.set(key, (counts.get(key) || 0) + 1);
        const seen = new Set<string>();
        const out: FormulaValue[][] = [];
        for (let r = 0; r < work.length; r++) {
          const key = keys[r];
          if (exactlyOnce) {
            if (counts.get(key) === 1) out.push(work[r]);
          } else if (!seen.has(key)) {
            seen.add(key);
            out.push(work[r]);
          }
        }
        if (out.length === 0) return formulaError("#CALC!");
        return rangeFromCells(byCol ? transposeMatrix(out) : out);
      }
      case "SEQUENCE": {
        const rows = args[0] !== undefined && args[0] !== null ? numArg(0, 1) : 1;
        const cols = args[1] !== undefined && args[1] !== null ? numArg(1, 1) : 1;
        const start = args[2] !== undefined && args[2] !== null ? numArg(2, 1) : 1;
        const step = args[3] !== undefined && args[3] !== null ? numArg(3, 1) : 1;
        if (isFormulaError(rows)) return rows;
        if (isFormulaError(cols)) return cols;
        if (isFormulaError(start)) return start;
        if (isFormulaError(step)) return step;
        const rCount = Math.trunc(rows);
        const cCount = Math.trunc(cols);
        if (rCount < 1 || cCount < 1 || rCount * cCount > 1_000_000) return formulaError("#VALUE!");
        const cells: FormulaValue[][] = [];
        let cur = start;
        for (let r = 0; r < rCount; r++) {
          const row: FormulaValue[] = [];
          for (let c = 0; c < cCount; c++) {
            row.push(cur);
            cur += step;
          }
          cells.push(row);
        }
        return rangeFromCells(cells);
      }
      case "RANDARRAY": {
        const rows = args[0] !== undefined && args[0] !== null ? numArg(0, 1) : 1;
        const cols = args[1] !== undefined && args[1] !== null ? numArg(1, 1) : 1;
        const min = args[2] !== undefined && args[2] !== null ? numArg(2, 0) : 0;
        const max = args[3] !== undefined && args[3] !== null ? numArg(3, 1) : 1;
        const integer = args[4] !== undefined && args[4] !== null ? boolArg(4) : false;
        if (isFormulaError(rows)) return rows;
        if (isFormulaError(cols)) return cols;
        if (isFormulaError(min)) return min;
        if (isFormulaError(max)) return max;
        if (isFormulaError(integer)) return integer;
        const rCount = Math.trunc(rows);
        const cCount = Math.trunc(cols);
        if (rCount < 1 || cCount < 1 || rCount * cCount > 1_000_000 || max < min) return formulaError("#VALUE!");
        const cells: FormulaValue[][] = [];
        for (let r = 0; r < rCount; r++) {
          const row: FormulaValue[] = [];
          for (let c = 0; c < cCount; c++) {
            const raw = min + Math.random() * (max - min);
            row.push(integer ? Math.floor(raw) : raw);
          }
          cells.push(row);
        }
        return rangeFromCells(cells);
      }
      case "TRANSPOSE": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        return rangeFromCells(transposeMatrix(arr));
      }
      case "TAKE": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const { rows, cols } = matrixDimensions(arr);
        const rArg = args[1] !== undefined && args[1] !== null ? numArg(1, rows) : rows;
        const cArg = args[2] !== undefined && args[2] !== null ? numArg(2, cols) : cols;
        if (isFormulaError(rArg)) return rArg;
        if (isFormulaError(cArg)) return cArg;
        const rn = Math.trunc(rArg);
        const cn = Math.trunc(cArg);
        if (rn === 0 || cn === 0) return formulaError("#CALC!");
        const r1 = rn > 0 ? 0 : Math.max(0, rows + rn);
        const r2 = rn > 0 ? Math.min(rows, rn) : rows;
        const c1 = cn > 0 ? 0 : Math.max(0, cols + cn);
        const c2 = cn > 0 ? Math.min(cols, cn) : cols;
        const out: FormulaValue[][] = [];
        for (let r = r1; r < r2; r++) {
          const row: FormulaValue[] = [];
          for (let c = c1; c < c2; c++) row.push(arr[r]?.[c] ?? "");
          out.push(row);
        }
        return out.length === 0 || (out[0]?.length ?? 0) === 0 ? formulaError("#CALC!") : rangeFromCells(out);
      }
      case "DROP": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const { rows, cols } = matrixDimensions(arr);
        const rArg = args[1] !== undefined && args[1] !== null ? numArg(1, 0) : 0;
        const cArg = args[2] !== undefined && args[2] !== null ? numArg(2, 0) : 0;
        if (isFormulaError(rArg)) return rArg;
        if (isFormulaError(cArg)) return cArg;
        const rn = Math.trunc(rArg);
        const cn = Math.trunc(cArg);
        const r1 = rn >= 0 ? rn : 0;
        const r2 = rn >= 0 ? rows : rows + rn;
        const c1 = cn >= 0 ? cn : 0;
        const c2 = cn >= 0 ? cols : cols + cn;
        if (r1 >= r2 || c1 >= c2) return formulaError("#CALC!");
        const out: FormulaValue[][] = [];
        for (let r = r1; r < r2; r++) {
          const row: FormulaValue[] = [];
          for (let c = c1; c < c2; c++) row.push(arr[r]?.[c] ?? "");
          out.push(row);
        }
        return rangeFromCells(out);
      }
      case "CHOOSEROWS":
      case "CHOOSECOLS": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const { rows, cols } = matrixDimensions(arr);
        const isRows = fn === "CHOOSEROWS";
        const length = isRows ? rows : cols;
        const indices: number[] = [];
        for (let i = 1; i < args.length; i++) {
          for (const v of flattenCells(args[i] ?? "")) {
            const n = toNumber(v);
            if (typeof n !== "number" || isFormulaError(n)) return formulaError("#VALUE!");
            let idx = Math.trunc(n);
            if (idx === 0) return formulaError("#VALUE!");
            idx = idx > 0 ? idx - 1 : length + idx;
            if (idx < 0 || idx >= length) return formulaError("#REF!");
            indices.push(idx);
          }
        }
        if (indices.length === 0) return formulaError("#VALUE!");
        if (isRows) {
          return rangeFromCells(indices.map((i) => (arr[i] || []).slice()));
        }
        const out = arr.map((row) => indices.map((i) => row[i] ?? ""));
        return rangeFromCells(out);
      }
      case "HSTACK":
      case "VSTACK": {
        const mats: FormulaValue[][][] = [];
        for (const arg of args) {
          if (arg === undefined || arg === null) continue;
          mats.push(isRangeValue(arg) ? arg.cells : [[scalarize(arg)]]);
        }
        if (mats.length === 0 || mats.some((m) => m.length === 0)) return formulaError("#VALUE!");
        if (fn === "VSTACK") {
          const maxCols = Math.max(...mats.map((m) => matrixDimensions(m).cols));
          const out: FormulaValue[][] = [];
          for (const m of mats) {
            const { rows } = matrixDimensions(m);
            const padded = padMatrix(m, rows, maxCols, formulaError("#N/A"));
            for (const row of padded) out.push(row);
          }
          return rangeFromCells(out);
        }
        const maxRows = Math.max(...mats.map((m) => matrixDimensions(m).rows));
        const out: FormulaValue[][] = Array.from({ length: maxRows }, () => []);
        for (const m of mats) {
          const padded = padMatrix(m, maxRows, matrixDimensions(m).cols, formulaError("#N/A"));
          for (let r = 0; r < maxRows; r++) out[r].push(...padded[r]);
        }
        return rangeFromCells(out);
      }
      case "TOCOL":
      case "TOROW": {
        const arr = matrixArg(0);
        if (!arr) return formulaError("#VALUE!");
        const ignore = args[1] !== undefined && args[1] !== null ? numArg(1, 0) : 0;
        if (isFormulaError(ignore)) return ignore;
        const byCol = args[2] !== undefined && args[2] !== null ? boolArg(2) : false;
        if (isFormulaError(byCol)) return byCol;
        const { rows, cols } = matrixDimensions(arr);
        const vals: FormulaValue[] = [];
        const visit = (r: number, c: number) => {
          const v = arr[r]?.[c] ?? "";
          const blank = isEmptyCell(v);
          const err = isFormulaError(v);
          if ((ignore === 1 || ignore === 3) && blank) return;
          if ((ignore === 2 || ignore === 3) && err) return;
          vals.push(v);
        };
        if (byCol) { for (let c = 0; c < cols; c++) for (let r = 0; r < rows; r++) visit(r, c); }
        else { for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) visit(r, c); }
        if (vals.length === 0) return formulaError("#CALC!");
        if (fn === "TOCOL") return rangeFromCells(vals.map((v) => [v]));
        return rangeFromCells([vals]);
      }
      case "OFFSET": {
        const base = rangeArg(0);
        if (!base) return formulaError("#VALUE!");
        const rowOff = numArg(1, 0);
        const colOff = numArg(2, 0);
        if (isFormulaError(rowOff)) return rowOff;
        if (isFormulaError(colOff)) return colOff;
        const baseH = base.r2 - base.r1 + 1;
        const baseW = base.c2 - base.c1 + 1;
        const h = args[3] !== undefined && args[3] !== null ? numArg(3, baseH) : baseH;
        const w = args[4] !== undefined && args[4] !== null ? numArg(4, baseW) : baseW;
        if (isFormulaError(h)) return h;
        if (isFormulaError(w)) return w;
        const hh = Math.trunc(h);
        const ww = Math.trunc(w);
        const r1 = base.r1 + Math.trunc(rowOff);
        const c1 = base.c1 + Math.trunc(colOff);
        const r2 = r1 + hh - 1;
        const c2 = c1 + ww - 1;
        if (hh <= 0 || ww <= 0) return formulaError("#REF!");
        if (r1 < 0 || c1 < 0 || r1 > MAX_ROW || c1 > MAX_COL) return formulaError("#REF!");
        const targetCtx = this.contextForSheet(base.sheetName);
        return this.buildRange(targetCtx, r1, c1, Math.min(MAX_ROW, r2), Math.min(MAX_COL, c2), base.sheetName);
      }
      case "INDIRECT": {
        const refText = textArg(0);
        if (isFormulaError(refText)) return refText;
        const a1 = args[1] !== undefined && args[1] !== null ? boolArg(1) : true;
        if (isFormulaError(a1)) return a1;
        if (!a1) return formulaError("#VALUE!");
        let ref = refText.trim();
        if (ref.startsWith("=")) ref = ref.slice(1).trim();
        if (!ref) return formulaError("#REF!");
        try {
          const parser = new FormulaParser(tokenize(ref), this.ctx);
          return parser.parse(false);
        } catch {
          return formulaError("#REF!");
        }
      }
      case "ROW":
      case "COLUMN": {
        const r = rangeArg(0);
        if (r) {
          if (fn === "ROW") {
            if (r.r2 > r.r1) {
              const out: FormulaValue[][] = [];
              for (let row = r.r1; row <= r.r2; row++) out.push([row + 1]);
              return rangeFromCells(out);
            }
            return r.r1 + 1;
          }
          if (r.c2 > r.c1) {
            const out: FormulaValue[] = [];
            for (let col = r.c1; col <= r.c2; col++) out.push(col + 1);
            return rangeFromCells([out]);
          }
          return r.c1 + 1;
        }
        if (args[0] === undefined) {
          if (fn === "ROW" && this.ctx.currentRow !== undefined) return this.ctx.currentRow + 1;
          if (fn === "COLUMN" && this.ctx.currentCol !== undefined) return this.ctx.currentCol + 1;
        }
        return formulaError("#VALUE!");
      }
      case "ISREF": return isRangeValue(args[0]);
      default:
        return formulaError("#NAME?");
    }
  }

  private mapRange(value: FormulaValue, fn: (cell: FormulaValue) => FormulaValue): FormulaValue {
    if (!isRangeValue(value)) return fn(value);
    const { rows, cols } = matrixDimensions(value.cells);
    if (rows === 0 || cols === 0) return formulaError("#VALUE!");
    const out: FormulaValue[][] = [];
    for (let r = 0; r < rows; r++) {
      const row: FormulaValue[] = [];
      for (let c = 0; c < cols; c++) row.push(fn(value.cells[r]?.[c] ?? ""));
      out.push(row);
    }
    return rows === 1 && cols === 1 ? out[0][0] : rangeFromCells(out);
  }

  private applyUnaryScalar(op: string, value: FormulaValue): FormulaValue {
    if (isFormulaError(value)) return value;
    if (op === "%") {
      const n = toNumber(value);
      return isFormulaError(n) ? n : n / 100;
    }
    const n = toNumber(value);
    if (isFormulaError(n)) return n;
    return op === "-" ? -n : n;
  }

  private applyBinary(op: string, leftRaw: FormulaValue, rightRaw: FormulaValue): FormulaValue {
    if (!isRangeValue(leftRaw) && !isRangeValue(rightRaw)) {
      return this.applyBinaryScalar(op, leftRaw, rightRaw);
    }
    const leftRange = isRangeValue(leftRaw) ? leftRaw.cells : null;
    const rightRange = isRangeValue(rightRaw) ? rightRaw.cells : null;
    const ld = leftRange ? matrixDimensions(leftRange) : { rows: 1, cols: 1 };
    const rd = rightRange ? matrixDimensions(rightRange) : { rows: 1, cols: 1 };
    if (
      (ld.rows > 1 && rd.rows > 1 && ld.rows !== rd.rows) ||
      (ld.cols > 1 && rd.cols > 1 && ld.cols !== rd.cols)
    ) {
      return formulaError("#VALUE!");
    }
    const rows = Math.max(1, ld.rows, rd.rows);
    const cols = Math.max(1, ld.cols, rd.cols);
    const out: FormulaValue[][] = [];
    for (let r = 0; r < rows; r++) {
      const row: FormulaValue[] = [];
      for (let c = 0; c < cols; c++) {
        const lv = leftRange
          ? leftRange[ld.rows === 1 ? 0 : r]?.[ld.cols === 1 ? 0 : c] ?? ""
          : leftRaw;
        const rv = rightRange
          ? rightRange[rd.rows === 1 ? 0 : r]?.[rd.cols === 1 ? 0 : c] ?? ""
          : rightRaw;
        row.push(this.applyBinaryScalar(op, lv, rv));
      }
      out.push(row);
    }
    return rows === 1 && cols === 1 ? out[0][0] : rangeFromCells(out);
  }

  private applyBinaryScalar(op: string, left: FormulaValue, right: FormulaValue): FormulaValue {
    if (op === "&") {
      if (isFormulaError(left)) return left;
      if (isFormulaError(right)) return right;
      return toText(left) + toText(right);
    }
    if (op === "=" || op === "<>" || op === "<" || op === ">" || op === "<=" || op === ">=") {
      if (isFormulaError(left)) return left;
      if (isFormulaError(right)) return right;
      let cmp: number;
      if (isEmptyCell(left) && isEmptyCell(right)) cmp = 0;
      else if (isEmptyCell(left)) cmp = typeof right === "number" ? (0 < right ? -1 : 0 > right ? 1 : 0) : toText(null).localeCompare(toText(right));
      else if (isEmptyCell(right)) cmp = typeof left === "number" ? (left < 0 ? -1 : left > 0 ? 1 : 0) : toText(left).localeCompare(toText(null));
      else if (typeof left === "number" && typeof right === "number") cmp = left < right ? -1 : left > right ? 1 : 0;
      else {
        const ln = toNumber(left);
        const rn = toNumber(right);
        if (typeof ln === "number" && typeof rn === "number" && !isFormulaError(ln) && !isFormulaError(rn)) {
          cmp = ln < rn ? -1 : ln > rn ? 1 : 0;
        } else {
          const a = toText(left).toLowerCase();
          const b = toText(right).toLowerCase();
          cmp = a < b ? -1 : a > b ? 1 : 0;
        }
      }
      switch (op) {
        case "=": return cmp === 0;
        case "<>": return cmp !== 0;
        case "<": return cmp < 0;
        case ">": return cmp > 0;
        case "<=": return cmp <= 0;
        default: return cmp >= 0;
      }
    }
    const a = toNumber(left);
    if (isFormulaError(a)) return a;
    const b = toNumber(right);
    if (isFormulaError(b)) return b;
    switch (op) {
      case "+": return a + b;
      case "-": return a - b;
      case "*": return a * b;
      case "/": return b === 0 ? formulaError("#DIV/0!") : a / b;
      case "^": return Math.pow(a, b);
      default: return formulaError("#VALUE!");
    }
  }
}

export function evaluateFormulaValueArray(formula: string, ctx: EvalContext): FormulaValue {
  const raw = formula.trim();
  if (raw === "") return "";
  if (!raw.startsWith("=")) return raw;
  const body = raw.slice(1).trim();
  if (body === "") return "";
  try {
    const tokens = tokenize(body);
    const parser = new FormulaParser(tokens, ctx);
    return parser.parse(false);
  } catch {
    return formulaError("#ERROR!");
  }
}

export function evaluateFormulaValue(formula: string, ctx: EvalContext): FormulaValue {
  return scalarize(evaluateFormulaValueArray(formula, ctx));
}

export function formulaValueToCellValue(v: FormulaValue): unknown {
  const scalar = scalarize(v);
  if (isFormulaError(scalar)) return scalar.__formulaError;
  if (scalar === null || scalar === undefined) return "";
  return scalar;
}

export function formatFormulaResult(v: FormulaValue): string {
  const scalar = scalarize(v);
  if (isFormulaError(scalar)) return scalar.__formulaError;
  if (scalar === null || scalar === undefined || scalar === "") return "";
  if (typeof scalar === "number") {
    if (!Number.isFinite(scalar)) return "#NUM!";
    if (Number.isInteger(scalar)) return scalar.toLocaleString(undefined, { maximumFractionDigits: 6 });
    return scalar.toLocaleString(undefined, { maximumFractionDigits: 6 });
  }
  if (typeof scalar === "boolean") return scalar ? "TRUE" : "FALSE";
  return String(scalar);
}

export function evaluateFormula(
  formula: string,
  rows: unknown[][],
  columns: ColumnMeta[],
  edits: Record<string, unknown> = {},
  options?: { sheetName?: string; resolveSheet?: (name: string) => EvalSheet | null; namedRanges?: Record<string, string> }
): string {
  const value = evaluateFormulaValue(formula, {
    rows,
    columns,
    edits,
    sheetName: options?.sheetName,
    resolveSheet: options?.resolveSheet,
    namedRanges: options?.namedRanges,
  });
  return formatFormulaResult(value);
}

export function translateFormula(formula: string, dRow: number, dCol: number): string {
  if (!formula.startsWith("=") || (dRow === 0 && dCol === 0)) return formula;
  const tokens = tokenize(formula);
  let out = "";
  let cursor = 0;
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind !== "ident") continue;
    const prev = tokens[i - 1];
    const next = tokens[i + 1];
    // Do not translate function names such as LOG10(.
    if (next && next.kind === "lparen") continue;
    const ref = parseCellRef(tok.value);
    if (ref) {
      const col = ref.col + (ref.colAbs ? 0 : dCol);
      const row = ref.row + (ref.rowAbs ? 0 : dRow);
      let replacement: string;
      if (col < 0 || row < 0 || col > MAX_COL || row > MAX_ROW) {
        replacement = "#REF!";
      } else {
        replacement = `${ref.colAbs ? "$" : ""}${colIndexToLetter(col)}${ref.rowAbs ? "$" : ""}${row + 1}`;
      }
      out += formula.slice(cursor, tok.start) + replacement;
      cursor = tok.end;
      continue;
    }
    // Column-only range references: A:A, B:D, $A:$B
    const colOnly = tok.value.match(/^(\$?)([A-Za-z]{1,3})$/);
    if (colOnly && ((prev && prev.kind === "colon") || (next && next.kind === "colon"))) {
      const abs = colOnly[1] === "$";
      const col = letterToColIndex(colOnly[2].toUpperCase()) + (abs ? 0 : dCol);
      const replacement = col < 0 || col > MAX_COL ? "#REF!" : `${abs ? "$" : ""}${colIndexToLetter(col)}`;
      out += formula.slice(cursor, tok.start) + replacement;
      cursor = tok.end;
    }
  }
  out += formula.slice(cursor);
  return out;
}

export function a1ToCell(ref: string): { row: number; col: number } | null {
  const parsed = parseCellRef(ref);
  return parsed ? { row: parsed.row, col: parsed.col } : null;
}
