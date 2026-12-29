import { useCallback, useEffect, useMemo, useRef, useState, type KeyboardEvent } from "react";
import { invoke } from "@tauri-apps/api/core";
import { open, save } from "@tauri-apps/plugin-dialog";
import { AgGridReact, useGridCellEditor, type CustomCellEditorProps } from "ag-grid-react";
import {
  AllCommunityModule,
  ModuleRegistry,
  themeQuartz,
  type CellClickedEvent,
  type CellEditingStartedEvent,
  type CellEditingStoppedEvent,
  type CellFocusedEvent,
  type CellValueChangedEvent,
  type ColDef,
} from "ag-grid-community";
import {
  colIndexToLetter,
  evaluateFormula,
  letterToColIndex,
  evaluateFormulaValue,
  evaluateFormulaValueArray,
  FORMULA_FUNCTIONS,
  formatFormulaResult,
  formulaValueToCellValue,
  isFormulaError,
  isRangeValue,
  translateFormula,
  type ColumnMeta,
  type EvalContext,
  type EvalSheet,
  type FormulaFunctionInfo,
} from "./formulaEngine";
import { formatExcelNumber, isBuiltInNumberFormat } from "./numberFormat";
import { Icon, type IconName } from "./icons";
import {
  AUTOSAVE_STORAGE_KEY,
  detectCurrentRegion,
  parseAutoSave,
  parseSensitivity,
  serializeAutoSave,
  serializeSensitivity,
  SENSITIVITY_LEVELS,
  SENSITIVITY_STORAGE_KEY,
  type SensitivityState,
} from "./localExtras";
import {
  addRecentFile,
  fileNameFromPath,
  filterFavoriteFiles,
  filterRecentFiles,
  formatRecentFileOpened,
  loadRecentFiles,
  removeRecentFile,
  saveRecentFiles,
  toggleFavoriteRecentFile,
  type RecentFileEntry,
} from "./recentFiles";
import {
  greetingForDate,
  loadProfile,
  profileInitials,
  saveProfile,
  type LocalProfile,
} from "./localProfile";
import {
  loadAppSettings,
  saveAppSettings,
  type DefaultSaveFormat,
} from "./appSettings";
import {
  formatFileSize,
  formatFullTimestamp,
  normalizeFileMetadata,
  type FileMetadata,
} from "./fileDetails";
import {
  buildRecoveryDraft,
  formatRecoveryTime,
  parseRecoveryDraft,
  serializeRecoveryDraft,
} from "./recovery";
import { buildWorksheetPdf } from "./printExport";
import {
  buildFillSeriesValues,
  computeRangeStats,
  findSheetErrors,
  multiLevelSortIndices,
  solveGoalSeek,
  transformCellText,
  transposeMatrix,
  type SortLevel,
  type TextTransformMode,
} from "./excelFeatures";
import {
  buildTableStyleMap,
  CELL_STYLE_PRESETS,
  cellStylePresetStyle,
  TABLE_STYLE_PRESETS,
} from "./stylePresets";
import {
  LOCAL_TEMPLATES,
  getLocalTemplate,
} from "./templates";
import {
  buildChartFromMatrix,
  buildChartFromRange,
  buildPivotRecommendations,
  buildPivotTable,
  cellValueAt,
  getFieldNames,
  parseCellRef,
  parseRectRef,
  readMatrix,
  recognizeInkMath,
  rectToRef,
  resolveSparklineCells,
  uniqueFieldValues,
  valueInTimelineRange,
  type Rect as FeatureRect,
} from "./sheetFeatures";

ModuleRegistry.registerModules([AllCommunityModule]);

const SHEET_FONT_FAMILY = '"Segoe UI", "Segoe UI Variable", -apple-system, BlinkMacSystemFont, "Helvetica Neue", Arial, sans-serif';
const SHEET_CELL_HORIZONTAL_PADDING = 4;

let measureCanvasCtx: CanvasRenderingContext2D | null = null;
function measureSheetTextWidth(text: string, font: string): number {
  if (typeof document === "undefined") return text.length * 7;
  if (!measureCanvasCtx) measureCanvasCtx = document.createElement("canvas").getContext("2d");
  if (!measureCanvasCtx) return text.length * 7;
  measureCanvasCtx.font = font;
  return measureCanvasCtx.measureText(text).width;
}

function wrappedTextLineCount(text: string, maxWidth: number, font: string): number {
  const width = Math.max(1, maxWidth);
  let lines = 0;
  for (const paragraph of text.split(/\r?\n/)) {
    lines += 1;
    if (!paragraph) continue;
    let line = "";
    const tokens = paragraph.match(/\S+\s*/g) ?? [];
    for (const token of tokens) {
      const candidate = line ? line + token : token;
      if (measureSheetTextWidth(candidate.trimEnd(), font) <= width) {
        line = candidate;
        continue;
      }
      if (line.trim()) lines += 1;
      line = token.trimStart();
      if (measureSheetTextWidth(line.trimEnd(), font) <= width) continue;
      // CSS overflow-wrap:anywhere lets an overlong word continue on the next line.
      let chunk = "";
      for (const ch of line) {
        if (chunk && measureSheetTextWidth(chunk + ch, font) > width) {
          lines += 1;
          chunk = ch;
        } else {
          chunk += ch;
        }
      }
      line = chunk;
    }
  }
  return Math.max(1, lines);
}

type SheetCellEditorProps = CustomCellEditorProps & {
  editorInitialText?: string;
  onEditorDraft?: (value: string) => void;
};

// Inline editor for double-click/F2 edits. Seeding it with the formula text (rather
// than AG Grid's cached display value) prevents editing a formula cell from silently
// replacing its formula, and keeps the formula bar in sync while typing.
function SheetCellEditor(props: SheetCellEditorProps) {
  const initialText = props.editorInitialText ?? (
    props.initialValue === null || props.initialValue === undefined ? "" : String(props.initialValue)
  );
  const [text, setText] = useState(initialText);
  const inputRef = useRef<HTMLInputElement | null>(null);
  const initializedRef = useRef(false);
  const onValueChangeRef = useRef(props.onValueChange);
  onValueChangeRef.current = props.onValueChange;
  const onEditorDraftRef = useRef(props.onEditorDraft);
  onEditorDraftRef.current = props.onEditorDraft;
  useGridCellEditor({
    focusIn: () => {
      inputRef.current?.focus();
      inputRef.current?.select();
    },
  });
  useEffect(() => {
    if (initializedRef.current) return;
    initializedRef.current = true;
    onValueChangeRef.current?.(initialText);
    onEditorDraftRef.current?.(initialText);
    inputRef.current?.focus();
    inputRef.current?.select();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  return (
    <input
      ref={inputRef}
      type="text"
      className="ag-input-field-input ag-text-field-input ag-input-frameless sheet-cell-editor-input"
      value={text}
      autoFocus
      autoComplete="off"
      spellCheck={false}
      onFocus={(e) => e.currentTarget.select()}
      onChange={(e) => {
        const next = e.target.value;
        setText(next);
        onValueChangeRef.current?.(next);
        onEditorDraftRef.current?.(next);
      }}
    />
  );
}

function gridRowIndex(node: any): number | undefined {
  if (!node) return undefined;
  const dataIdx = node.data?.__sheetRowIdx;
  if (typeof dataIdx === "number") return dataIdx;
  const siblingIdx = node.pinnedSibling?.data?.__sheetRowIdx;
  if (typeof siblingIdx === "number") return siblingIdx;
  if (node.rowPinned && node.pinnedSibling?.rowIndex != null) return node.pinnedSibling.rowIndex;
  if (node.rowIndex != null) return node.rowIndex;
  return undefined;
}

type QueryPageResult = {
  columns?: Array<ColumnMeta | string>;
  rows?: unknown[][];
  total_rows?: number;
  elapsed_ms?: number;
};

type SqlPreset = { label: string; sql: string };
type SortState = { column: string; direction: "ASC" | "DESC" } | null;
type DatasetSchemaInfo = { columns: ColumnMeta[]; rowCount: number | null; rawText: string | null };
type AiAssistantResponse = { reply: string; sql: string | null };
type ChatMessage = { id: number; role: "user" | "assistant"; text: string; sql?: string | null };
type RibbonTab = "File" | "Home" | "Insert" | "Draw" | "Page Layout" | "Formulas" | "Data" | "Review" | "View" | "Copilot";
type NumberFormat = "general" | "comma" | "currency" | "percent" | "scientific" | "date" | "time" | "text";
type AppMode = "dataset" | "workbook";

type CellStyleMeta = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  color?: string;
  bg?: string;
  numFmt?: string;
  decimals?: number;
  wrap?: boolean;
  border?: boolean;
  borderTop?: boolean;
  borderRight?: boolean;
  borderBottom?: boolean;
  borderLeft?: boolean;
  indent?: number;
  rotation?: number;
  shrink?: boolean;
  locked?: boolean;
  fontFamily?: string;
  fontSize?: number;
};

type CellValidation = { type: "list" | "number" | "text"; allowBlank?: boolean; values?: string[]; min?: number; max?: number; message?: string };
type ClipboardCell = {
  value: unknown;
  formula?: string;
  style?: CellStyleMeta;
  validation?: CellValidation;
  note?: string;
};
type InternalClipboard = {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  rows: number;
  cols: number;
  cells: ClipboardCell[][];
  plainText: string;
  cut: boolean;
  sourceSheetIdx: number;
};
type CfRuleOp =
  | "gt" | "lt" | "gte" | "lte" | "eq" | "neq" | "between" | "notBetween"
  | "contains" | "notContains" | "beginsWith" | "endsWith"
  | "blank" | "notBlank" | "error" | "notError";
type CfRule = {
  id: string;
  op: CfRuleOp;
  value: string;
  value2?: string;
  bg: string;
  color: string;
  scope?: string;
  bold?: boolean;
  italic?: boolean;
};
type MergeRange = { r1: number; c1: number; r2: number; c2: number };
type NamedRange = { name: string; refersTo: string };
type EmbeddedChartSeries = {
  name?: string;
  categories?: string[];
  values?: Array<number | null>;
  xValues?: Array<number | null>;
  color?: string;
  categoryRef?: string;
  valueRef?: string;
  xRef?: string;
};
type EmbeddedChart = {
  chartType: string;
  title?: string;
  grouping?: string;
  legend?: boolean;
  series?: EmbeddedChartSeries[];
  name?: string;
  fromCol?: number;
  fromRow?: number;
  toCol?: number;
  toRow?: number;
};
type EmbeddedImage = {
  name?: string;
  mime?: string;
  dataUrl: string;
  fromCol?: number;
  fromRow?: number;
  toCol?: number;
  toRow?: number;
};
type ChartType = "column" | "bar" | "line" | "area" | "pie";

type TableDefinition = {
  id: string;
  name: string;
  ref: string;
  styleId: string;
  hasHeader: boolean;
  columns: string[];
};
type PivotTableDefinition = {
  id: string;
  name: string;
  sourceRef: string;
  locationRef: string;
  rows: string[];
  columns: string[];
  values: string[];
  filters: string[];
  output: unknown[][];
  outputColumns: string[];
};
type SparklineDefinition = {
  id: string;
  type: "line" | "column" | "winloss";
  dataRef: string;
  locationRef: string;
};
type SlicerDefinition = {
  id: string;
  name: string;
  source: string;
  field: string;
  items: string[];
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
};
type TimelineDefinition = {
  id: string;
  name: string;
  source: string;
  field: string;
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
  start?: string;
  end?: string;
};
type TextBoxDefinition = {
  id: string;
  text: string;
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
  style: CellStyleMeta;
};
type ShapeDefinition = {
  id: string;
  kind: "rect" | "oval" | "line" | "arrow";
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
  style: CellStyleMeta;
};
type CheckboxDefinition = {
  id: string;
  checked: boolean;
  row: number;
  col: number;
  label?: string;
};
type FormControlDefinition = {
  id: string;
  kind: "button" | "dropdown" | "list";
  label: string;
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
};
type SymbolDefinition = {
  id: string;
  char: string;
  row: number;
  col: number;
};
type DrawingStroke = {
  id: string;
  tool: "pen" | "highlighter" | "eraser";
  color: string;
  width: number;
  points: Array<{ x: number; y: number }>;
  sheetIdx: number;
};
type PageSetup = {
  orientation: "portrait" | "landscape";
  paper: "A4" | "Letter";
  margins: "narrow" | "normal" | "wide";
  header: string;
  footer: string;
  printGridlines: boolean;
  printHeadings: boolean;
  repeatHeaderRow: boolean;
  printArea: string;
  scale: number;
};
type SheetState = {
  name: string;
  sql: string;
  sort: SortState;
  offset: number;
  edits: Record<string, unknown>;
  spillSources?: Record<string, string>;
  // Explicit edit underlay for each spilled cell (e.g. a cleared base cell
  // that would otherwise look occupied again when the spill is recomputed).
  // Internal only; never persisted to workbook data.
  spillUnderlays?: Record<string, unknown>;
  styles: Record<string, CellStyleMeta>;
  formulas: Record<string, string>;
  colWidths: Record<string, number>;
  rowHeights: Record<number, number>;
  hiddenCols: string[];
  hiddenRows: number[];
  validations: Record<string, CellValidation>;
  notes: Record<string, string>;
  cfRules: CfRule[];
  merges: MergeRange[];
  freezeCols: number;
  freezeRows: number;
  protected?: boolean;
  tabColor?: string;
  rowAligned?: boolean;
  pageSetup?: PageSetup;
  charts?: EmbeddedChart[];
  images?: EmbeddedImage[];
  tables?: TableDefinition[];
  pivotTables?: PivotTableDefinition[];
  sparklines?: SparklineDefinition[];
  slicers?: SlicerDefinition[];
  timelines?: TimelineDefinition[];
  textBoxes?: TextBoxDefinition[];
  shapes?: ShapeDefinition[];
  checkboxes?: CheckboxDefinition[];
  formControls?: FormControlDefinition[];
  symbols?: SymbolDefinition[];
  drawings?: DrawingStroke[];
  loaded?: boolean;
  loading?: boolean;
  loadError?: string;
  data: unknown;
};
type HistorySnapshot = {
  sheets: SheetState[];
  activeSheetIdx: number;
  namedRanges: NamedRange[];
};
const MAX_EAGER_FORMULA_RECOMPUTE = 8000;
const DEFAULT_PAGE_SETUP: PageSetup = {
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

function normalizePageSetup(raw?: Partial<PageSetup> | null): PageSetup {
  const pad = DEFAULT_PAGE_SETUP;
  const orientation = raw?.orientation === "landscape" ? "landscape" : "portrait";
  const paper = raw?.paper === "Letter" ? "Letter" : "A4";
  const margins = raw?.margins === "narrow" || raw?.margins === "wide" ? raw.margins : "normal";
  return {
    orientation,
    paper,
    margins,
    header: typeof raw?.header === "string" ? raw.header : "",
    footer: typeof raw?.footer === "string" ? raw.footer : "",
    printGridlines: typeof raw?.printGridlines === "boolean" ? raw.printGridlines : pad.printGridlines,
    printHeadings: typeof raw?.printHeadings === "boolean" ? raw.printHeadings : pad.printHeadings,
    repeatHeaderRow: typeof raw?.repeatHeaderRow === "boolean" ? raw.repeatHeaderRow : pad.repeatHeaderRow,
    printArea: typeof raw?.printArea === "string" ? raw.printArea : "",
    scale: Math.max(10, Math.min(400, Math.round(Number(raw?.scale) || pad.scale))),
  };
}

const DEFAULT_DATASET_PATH = "/home/awnish/spreadheet/sheet-engine-cli/big_20m.parquet";

const SQL_PRESETS: SqlPreset[] = [
  { label: "All Rows", sql: "SELECT * FROM data" },
  {
    label: "Category Summary",
    sql: "SELECT category, COUNT(*) AS rows, AVG(price) AS avg_price FROM data GROUP BY category ORDER BY category",
  },
  {
    label: "Filtered Slice",
    sql: "SELECT * FROM data WHERE price > 400 AND id > 5000000",
  },
];

type ThemeName = "green" | "blue" | "dark" | "slate" | "rose";
type AppTheme = {
  name: string;
  accent: string;
  accentDark: string;
  accentSoft: string;
  accentText: string;
  statusBg: string;
  panelBg: string;
  ribbonBg: string;
};

const THEMES: Record<ThemeName, AppTheme> = {
  green: { name: "Excel Green", accent: "#107c41", accentDark: "#0b5c2e", accentSoft: "#e6f2ea", accentText: "#0b5c2e", statusBg: "#107c41", panelBg: "#f3f2f1", ribbonBg: "#f8f8f8" },
  blue:  { name: "Office Blue", accent: "#185abd", accentDark: "#124a9a", accentSoft: "#e8f1fb", accentText: "#124a9a", statusBg: "#185abd", panelBg: "#f3f2f1", ribbonBg: "#f8f8f8" },
  slate: { name: "Slate",       accent: "#3b5b6e", accentDark: "#2d4654", accentSoft: "#edf2f5", accentText: "#2d4654", statusBg: "#3b5b6e", panelBg: "#f3f2f1", ribbonBg: "#f8f8f8" },
  rose:  { name: "Rose",        accent: "#a4373a", accentDark: "#7f2b2d", accentSoft: "#faeeee", accentText: "#7f2b2d", statusBg: "#a4373a", panelBg: "#f3f2f1", ribbonBg: "#f8f8f8" },
  dark:  { name: "Charcoal",    accent: "#444444", accentDark: "#2f2f2f", accentSoft: "#efefef", accentText: "#2f2f2f", statusBg: "#333333", panelBg: "#f3f2f1", ribbonBg: "#f8f8f8" },
};

const BORDER = "#e1dfdd";
const BORDER_STRONG = "#c8c6c4";

const RIBBON_TABS: Array<{ tab: RibbonTab; icon: IconName }> = [
  { tab: "File", icon: "folder-open" },
  { tab: "Home", icon: "home" },
  { tab: "Insert", icon: "insert" },
  { tab: "Draw", icon: "draw" },
  { tab: "Page Layout", icon: "page-layout" },
  { tab: "Formulas", icon: "function" },
  { tab: "Data", icon: "database" },
  { tab: "Review", icon: "check-square" },
  { tab: "View", icon: "eye" },
  { tab: "Copilot", icon: "sparkles" },
];

const ribbonBtnStyle: React.CSSProperties = {
  background: "#ffffff",
  border: `1px solid ${BORDER_STRONG}`,
  borderRadius: 2,
  padding: "4px 10px",
  fontSize: 12,
  lineHeight: 1.2,
  color: "#323130",
  cursor: "pointer",
  display: "inline-flex",
  alignItems: "center",
  gap: 5,
  whiteSpace: "nowrap",
  minHeight: 26,
};

function RibbonGroup({ label, children, className }: { label: string; children: React.ReactNode; className?: string }) {
  return (
    <div className={`ribbon-group${className ? ` ${className}` : ""}`}>
      <div className="ribbon-group-items">{children}</div>
      <div className="ribbon-group-label">{label}</div>
    </div>
  );
}

// active button style is derived from theme inside App()

function normalizeResult(raw: unknown) {
  if (!raw || typeof raw !== "object") {
    return { columns: [] as ColumnMeta[], rows: [] as unknown[][], totalRows: null as number | null, elapsedMs: null as number | null };
  }
  const res = raw as QueryPageResult;
  const rows = Array.isArray(res.rows) ? res.rows : [];
  const totalRows = typeof res.total_rows === "number" ? res.total_rows : null;
  const elapsedMs = typeof res.elapsed_ms === "number" ? res.elapsed_ms : null;
  const columns: ColumnMeta[] = Array.isArray(res.columns)
    ? res.columns.map((col, idx) =>
        typeof col === "string" ? { name: col } : { name: col?.name ?? `col_${idx}`, data_type: col?.data_type }
      )
    : Array.isArray(rows[0])
    ? rows[0].map((_, idx) => ({ name: `col_${idx}` }))
    : [];
  return { columns, rows, totalRows, elapsedMs };
}

function normalizeDatasetInfo(info: unknown): DatasetSchemaInfo {
  if (!info) return { columns: [], rowCount: null, rawText: null };
  if (typeof info === "string") return { columns: [], rowCount: null, rawText: info };
  if (typeof info !== "object") return { columns: [], rowCount: null, rawText: String(info) };
  const obj = info as Record<string, unknown>;
  const rawCols = Array.isArray(obj.columns) ? obj.columns : Array.isArray(obj.schema) ? obj.schema : Array.isArray(obj.fields) ? obj.fields : [];
  const columns: ColumnMeta[] = rawCols.map((col, idx) => {
    if (typeof col === "string") return { name: col };
    if (col && typeof col === "object") {
      const c = col as Record<string, unknown>;
      return {
        name: String(c.name ?? c.field_name ?? `col_${idx}`),
        data_type: typeof c.data_type === "string" ? c.data_type : typeof c.type === "string" ? c.type : undefined,
      };
    }
    return { name: `col_${idx}` };
  });
  const rowCount = typeof obj.row_count === "number" ? obj.row_count : typeof obj.total_rows === "number" ? obj.total_rows : typeof obj.num_rows === "number" ? obj.num_rows : null;
  const rawText = columns.length === 0 && rowCount === null ? JSON.stringify(info) : null;
  return { columns, rowCount, rawText };
}

function buildSortedSql(baseSql: string, sort: SortState): string {
  const cleaned = baseSql.trim().replace(/;+\s*$/, "");
  if (!sort) return cleaned;
  const escapedCol = sort.column.replace(/"/g, `""`);
  return `SELECT * FROM (${cleaned}) AS _sorted ORDER BY "${escapedCol}" ${sort.direction}`;
}

type WorkbookSheetData = {
  name: string;
  columns: string[];
  rows: string[][];
  formulas?: Record<string, string>;
  styles?: Record<string, CellStyleMeta>;
  merges?: MergeRange[];
  colWidths?: Record<string, number>;
  rowHeights?: Record<string | number, number>;
  hiddenCols?: string[];
  hiddenRows?: number[];
  notes?: Record<string, string>;
  validations?: Record<string, CellValidation>;
  cfRules?: CfRule[];
  freezeCols?: number;
  freezeRows?: number;
  protected?: boolean;
  rowAligned?: boolean;
  pageSetup?: PageSetup;
  charts?: EmbeddedChart[];
  images?: EmbeddedImage[];
  tables?: TableDefinition[];
  pivotTables?: PivotTableDefinition[];
  sparklines?: SparklineDefinition[];
  slicers?: SlicerDefinition[];
  timelines?: TimelineDefinition[];
  textBoxes?: TextBoxDefinition[];
  shapes?: ShapeDefinition[];
  checkboxes?: CheckboxDefinition[];
  formControls?: FormControlDefinition[];
  symbols?: SymbolDefinition[];
  drawings?: DrawingStroke[];
};

type WorkbookSummary = {
  sheets?: Array<string | { name?: string }>;
  namedRanges?: NamedRange[];
  activeSheetIndex?: number;
};

function sheetDataToRawResult(s: WorkbookSheetData) {
  return { columns: s.columns.map((name) => ({ name })), rows: s.rows, total_rows: s.rows.length, elapsed_ms: 0 };
}

function mapWorkbookSheetToState(s: WorkbookSheetData): SheetState {
  return {
    name: s.name || "Sheet1",
    sql: SQL_PRESETS[0].sql,
    sort: null,
    offset: 0,
    edits: {},
    spillSources: {},
    styles: { ...(s.styles || {}) },
    formulas: { ...(s.formulas || {}) },
    colWidths: { ...(s.colWidths || {}) },
    rowHeights: Object.fromEntries(
      Object.entries(s.rowHeights || {}).map(([k, v]) => [Number(k), Number(v)]).filter(([k, v]) => Number.isFinite(k) && Number.isFinite(v))
    ),
    hiddenCols: [...(s.hiddenCols || [])],
    hiddenRows: [...(s.hiddenRows || [])],
    validations: { ...(s.validations || {}) },
    notes: { ...(s.notes || {}) },
    cfRules: (s.cfRules || []).map((r) => ({ ...r })),
    merges: [...(s.merges || [])],
    freezeCols: Math.max(0, Math.round(Number(s.freezeCols) || 0)),
    freezeRows: Math.max(0, Math.round(Number(s.freezeRows) || 0)),
    protected: !!s.protected,
    rowAligned: s.rowAligned !== false,
    pageSetup: normalizePageSetup(s.pageSetup),
    charts: Array.isArray(s.charts) ? s.charts.map((c) => ({ ...c, series: (c.series || []).map((x) => ({ ...x })) })) : [],
    images: Array.isArray(s.images) ? s.images.map((i) => ({ ...i })) : [],
    tables: Array.isArray(s.tables) ? s.tables.map((t) => ({ ...t })) : [],
    pivotTables: Array.isArray(s.pivotTables) ? s.pivotTables.map((p) => ({ ...p, output: JSON.parse(JSON.stringify(p.output || [])) })) : [],
    sparklines: Array.isArray(s.sparklines) ? s.sparklines.map((s) => ({ ...s })) : [],
    slicers: Array.isArray(s.slicers) ? s.slicers.map((s) => ({ ...s })) : [],
    timelines: Array.isArray(s.timelines) ? s.timelines.map((t) => ({ ...t })) : [],
    textBoxes: Array.isArray(s.textBoxes) ? s.textBoxes.map((t) => ({ ...t, style: { ...(t.style || {}) } })) : [],
    shapes: Array.isArray(s.shapes) ? s.shapes.map((s) => ({ ...s, style: { ...(s.style || {}) } })) : [],
    checkboxes: Array.isArray(s.checkboxes) ? s.checkboxes.map((c) => ({ ...c })) : [],
    formControls: Array.isArray(s.formControls) ? s.formControls.map((f) => ({ ...f })) : [],
    symbols: Array.isArray(s.symbols) ? s.symbols.map((s) => ({ ...s })) : [],
    drawings: Array.isArray(s.drawings) ? s.drawings.map((d) => ({ ...d, points: [...(d.points || [])] })) : [],
    loaded: true,
    loading: false,
    data: sheetDataToRawResult(s),
  };
}

function makePlaceholderSheet(name: string): SheetState {
  return {
    name,
    sql: SQL_PRESETS[0].sql,
    sort: null,
    offset: 0,
    edits: {},
    spillSources: {},
    styles: {},
    formulas: {},
    colWidths: {},
    rowHeights: {},
    hiddenCols: [],
    hiddenRows: [],
    validations: {},
    notes: {},
    cfRules: [],
    merges: [],
    freezeCols: 0,
    freezeRows: 0,
    rowAligned: true,
    charts: [],
    images: [],
    tables: [],
    pivotTables: [],
    sparklines: [],
    slicers: [],
    timelines: [],
    textBoxes: [],
    shapes: [],
    checkboxes: [],
    formControls: [],
    symbols: [],
    drawings: [],
    loaded: false,
    loading: false,
    data: { columns: [], rows: [], total_rows: 0, elapsed_ms: 0 },
  };
}

function sheetStateToWorkbookData(s: SheetState): WorkbookSheetData {
  // Spilled cells are derived from their anchor formula; keep them out of the
  // persisted grid so reopening the workbook can recompute the same spill
  // instead of mistaking cached spill values for blocking user data.
  const spillKeys = Object.keys(s.spillSources || {});
  let persistEdits = s.edits;
  if (spillKeys.length > 0) {
    persistEdits = { ...s.edits };
    const underlays = s.spillUnderlays || {};
    for (const key of spillKeys) {
      // Preserve explicit edits underneath a spill (e.g. clearing a base cell
      // before allowing a spill to occupy it) while dropping derived spill values.
      if (key in underlays) persistEdits[key] = underlays[key];
      else delete persistEdits[key];
    }
  }
  const base = rawResultToSheetData(s.name, s.data, persistEdits);
  return {
    ...base,
    formulas: { ...(s.formulas || {}) },
    styles: { ...(s.styles || {}) },
    merges: [...(s.merges || [])],
    colWidths: { ...(s.colWidths || {}) },
    rowHeights: { ...(s.rowHeights || {}) },
    hiddenCols: [...(s.hiddenCols || [])],
    hiddenRows: [...(s.hiddenRows || [])],
    notes: { ...(s.notes || {}) },
    validations: { ...(s.validations || {}) },
    cfRules: (s.cfRules || []).map((r) => ({ ...r })),
    freezeCols: s.freezeCols || 0,
    freezeRows: s.freezeRows || 0,
    protected: !!s.protected,
    rowAligned: s.rowAligned !== false,
    pageSetup: normalizePageSetup(s.pageSetup),
    charts: (s.charts || []).map((c) => ({ ...c, series: (c.series || []).map((x) => ({ ...x })) })),
    images: (s.images || []).map((i) => ({ ...i })),
    tables: (s.tables || []).map((t) => ({ ...t })),
    pivotTables: (s.pivotTables || []).map((p) => ({ ...p, output: JSON.parse(JSON.stringify(p.output || [])) })),
    sparklines: (s.sparklines || []).map((s) => ({ ...s })),
    slicers: (s.slicers || []).map((s) => ({ ...s })),
    timelines: (s.timelines || []).map((t) => ({ ...t })),
    textBoxes: (s.textBoxes || []).map((t) => ({ ...t, style: { ...(t.style || {}) } })),
    shapes: (s.shapes || []).map((s) => ({ ...s, style: { ...(s.style || {}) } })),
    checkboxes: (s.checkboxes || []).map((c) => ({ ...c })),
    formControls: (s.formControls || []).map((f) => ({ ...f })),
    symbols: (s.symbols || []).map((s) => ({ ...s })),
    drawings: (s.drawings || []).map((d) => ({ ...d, points: [...(d.points || [])] })),
  };
}

function totalFormulaCount(list: SheetState[]): number {
  let count = 0;
  for (const s of list) count += Object.keys(s.formulas || {}).length;
  return count;
}

function trimSparseRow(row: string[]): string[] {
  while (row.length > 0 && row[row.length - 1] === "") row.pop();
  return row;
}

// Merge edits into base rows without padding every row to the sheet's full column count.
function applyEditsToSparseRows(rows: unknown[][], edits: Record<string, unknown>): string[][] {
  const out: string[][] = rows.map((row) => {
    if (!Array.isArray(row)) return [];
    const next = row.map((v) => (v === null || v === undefined ? "" : String(v)));
    return trimSparseRow(next);
  });
  const byRow = new Map<number, Array<[number, string]>>();
  for (const [key, value] of Object.entries(edits)) {
    const sep = key.indexOf("_");
    if (sep < 0) continue;
    const r = Number(key.slice(0, sep));
    const c = Number(key.slice(sep + 1));
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) continue;
    let list = byRow.get(r);
    if (!list) { list = []; byRow.set(r, list); }
    list.push([c, value === null || value === undefined ? "" : String(value)]);
  }
  for (const [r, entries] of byRow) {
    while (out.length <= r) out.push([]);
    const row = out[r];
    for (const [c, value] of entries) {
      if (c < row.length) {
        row[c] = value;
      } else if (value !== "") {
        while (row.length < c) row.push("");
        row[c] = value;
      }
    }
    trimSparseRow(row);
  }
  return out;
}

function recomputeLoadedWorkbookSheets(list: SheetState[], namedRanges: NamedRange[] = []): SheetState[] {
  if (totalFormulaCount(list) > MAX_EAGER_FORMULA_RECOMPUTE) return list;
  const recomputed = recomputeWorkbookFormulas(list, namedRanges);
  return recomputed.map((sheet, idx) => {
    const original = list[idx];
    if (!original || Object.keys(sheet.formulas || {}).length === 0) return sheet;
    const norm = normalizeResult(original.data);
    const edits = { ...sheet.edits };
    for (const key of Object.keys(sheet.formulas || {})) {
      const computed = edits[key];
      if (typeof computed === "string" && computed.startsWith("#")) {
        const [rStr, cStr] = key.split("_");
        const cached = norm.rows[Number(rStr)]?.[Number(cStr)];
        if (cached !== undefined && cached !== null && String(cached) !== "" && !String(cached).startsWith("#")) {
          edits[key] = cached;
        }
      }
    }
    return { ...sheet, edits };
  });
}

function rawResultToSheetData(name: string, data: unknown, edits: Record<string, unknown>): WorkbookSheetData {
  const norm = normalizeResult(data);
  const rows = applyEditsToSparseRows(norm.rows, edits);
  return { name, columns: norm.columns.map((c) => c.name), rows };
}

function formatResultPreview(columns: ColumnMeta[], rows: unknown[][], totalRows: number | null): string {
  if (columns.length === 0 && rows.length === 0) return "Query ran, but returned no rows.";
  if (rows.length === 0) return "Result: no matching rows.";
  // single value
  if (rows.length === 1 && columns.length === 1) {
    const v = rows[0][0];
    return `Answer: ${v === null || v === undefined || v === "" ? "(empty)" : String(v)}${totalRows !== null ? `\n(1 row, ${totalRows.toLocaleString()} total)` : ""}`;
  }
  // single row, multiple cols
  if (rows.length === 1) {
    const parts = columns.map((c, i) => `${c.name}: ${rows[0][i] ?? ""}`);
    return `Answer:\n${parts.join("\n")}${totalRows !== null ? `\n\n(${totalRows.toLocaleString()} row(s) total)` : ""}`;
  }
  // table preview
  const maxRows = Math.min(rows.length, 10);
  const header = columns.map((c) => c.name).join(" | ");
  const sep = columns.map(() => "---").join(" | ");
  const lines = rows.slice(0, maxRows).map((r) => r.map((v) => (v === null || v === undefined ? "" : String(v))).join(" | "));
  const more = totalRows && totalRows > maxRows ? `\n... showing ${maxRows} of ${totalRows.toLocaleString()} rows.` : rows.length > maxRows ? `\n... showing ${maxRows} of ${rows.length} rows.` : "";
  return `Result:\n${header}\n${sep}\n${lines.join("\n")}${more}`;
}

function toNumericCellValue(cell: unknown, hasNumberFormat = false): number | null {
  if (typeof cell === "number") return Number.isFinite(cell) ? cell : null;
  if (typeof cell === "string") {
    const trimmed = cell.trim();
    if (trimmed === "" || !/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(trimmed)) return null;
    // Preserve identifiers such as "00123" as text unless the cell explicitly carries a numeric format.
    if (!hasNumberFormat && /^[-+]?0\d/.test(trimmed)) return null;
    const n = Number(trimmed);
    if (Number.isFinite(n)) return n;
  }
  return null;
}

function excelSerialToDate(serial: number): Date | null {
  if (!Number.isFinite(serial)) return null;
  const days = Math.floor(serial);
  const ms = Date.UTC(1899, 11, 30) + days * 86400000;
  const d = new Date(ms);
  return Number.isFinite(d.getTime()) ? d : null;
}

function excelDateSerial(date: Date): number {
  const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
  return Math.floor((utc - Date.UTC(1899, 11, 30)) / 86400000);
}

function formatExcelTime(serial: number): string {
  let frac = serial - Math.floor(serial);
  if (frac < 0) frac += 1;
  let total = Math.round(frac * 86400);
  if (total >= 86400) total = 0;
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const sec = total % 60;
  return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}:${String(sec).padStart(2, "0")}`;
}

function formatExcelDate(serial: number): string {
  const d = excelSerialToDate(serial);
  if (!d) return String(serial);
  return `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${d.getUTCFullYear()}`;
}

function formatCellValue(cell: unknown, meta?: CellStyleMeta): string {
  if (cell === undefined) return "";
  if (cell === null) return "NULL";
  const fmt = meta?.numFmt;
  if (fmt === "text") return typeof cell === "boolean" ? (cell ? "TRUE" : "FALSE") : String(cell);
  const num = toNumericCellValue(cell, !!fmt);
  if (num !== null) {
    if (fmt && !isBuiltInNumberFormat(fmt)) {
      return formatExcelNumber(num, fmt);
    }
    const dec = meta?.decimals ?? (Number.isInteger(num) ? 0 : 2);
    switch (fmt) {
      case "currency":
        return `$${num.toLocaleString(undefined, { minimumFractionDigits: dec, maximumFractionDigits: dec })}`;
      case "percent":
        return `${(num * 100).toFixed(dec)}%`;
      case "comma":
        return num.toLocaleString(undefined, { minimumFractionDigits: dec, maximumFractionDigits: dec });
      case "scientific":
        return num.toExponential(meta?.decimals ?? 2);
      case "date":
        return formatExcelDate(num);
      case "time":
        return formatExcelTime(num);
      default:
        return num.toLocaleString(undefined, { maximumFractionDigits: 4, useGrouping: false });
    }
  }
  if (meta?.numFmt === "date" && typeof cell === "string") {
    const parsed = new Date(cell);
    if (!Number.isNaN(parsed.getTime())) return `${parsed.getMonth() + 1}/${parsed.getDate()}/${parsed.getFullYear()}`;
  }
  if (typeof cell === "boolean") return cell ? "true" : "false";
  return String(cell);
}

function cycleFormulaReference(value: string, cursor: number): { value: string; cursor: number; changed: boolean } {
  const re = /\$?[A-Za-z]{1,3}\$?\d+/g;
  const matches: RegExpExecArray[] = [];
  let m: RegExpExecArray | null;
  while ((m = re.exec(value)) !== null) matches.push(m);
  if (matches.length === 0) return { value, cursor, changed: false };
  let target = matches.find((mm) => cursor >= mm.index && cursor <= mm.index + mm[0].length);
  if (!target) target = matches.find((mm) => mm.index >= cursor) ?? matches[matches.length - 1];
  const raw = target[0];
  const colAbs = raw.startsWith("$");
  const rowAbs = raw.lastIndexOf("$") > 0;
  const body = raw.replace(/\$/g, "");
  const letters = body.match(/^[A-Za-z]+/)?.[0] ?? "";
  const digits = body.slice(letters.length);
  let next = body;
  if (!colAbs && !rowAbs) next = `$${letters}$${digits}`;
  else if (colAbs && rowAbs) next = `${letters}$${digits}`;
  else if (!colAbs && rowAbs) next = `$${letters}${digits}`;
  else next = body;
  const out = value.slice(0, target.index) + next + value.slice(target.index + raw.length);
  return { value: out, cursor: target.index + next.length, changed: true };
}

type FormulaTokenContext = { start: number; end: number; query: string };

function getFormulaFunctionToken(value: string, cursorRaw: number): FormulaTokenContext | null {
  const cursor = Math.max(0, Math.min(cursorRaw, value.length));
  const eq = value.indexOf("=");
  if (eq < 0 || value.slice(0, eq).trim() !== "") return null;
  let start = cursor;
  const floor = eq + 1;
  while (start > floor && /[A-Za-z0-9_.]/.test(value[start - 1])) start--;
  const query = value.slice(start, cursor);
  if (!query || !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(query)) return null;
  const prev = start > 0 ? value[start - 1] : "";
  if (start !== floor && prev && !/[\s(\[,;=+\-*/^&<>:]/.test(prev)) return null;
  return { start, end: cursor, query };
}

function findFunctionSuggestions(query: string): FormulaFunctionInfo[] {
  const q = query.toUpperCase();
  if (!q) return [];
  const matches = FORMULA_FUNCTIONS.filter((f) => f.name.toUpperCase().startsWith(q));
  matches.sort((a, b) => {
    const an = a.name.toUpperCase();
    const bn = b.name.toUpperCase();
    if (an === q && bn !== q) return -1;
    if (bn === q && an !== q) return 1;
    return an.length - bn.length || an.localeCompare(bn);
  });
  return matches.slice(0, 10);
}

function makeEvalContext(
  list: SheetState[],
  idx: number,
  cache?: Map<number, { rows: unknown[][]; columns: ColumnMeta[] }>,
  namedRanges?: NamedRange[],
  editsOverride?: Record<string, unknown>,
  editsByIndex?: Map<number, Record<string, unknown>>,
  currentRow?: number,
  currentCol?: number,
): EvalContext {
  const getBase = (i: number) => {
    if (cache?.has(i)) return cache.get(i)!;
    const norm = normalizeResult(list[i]?.data);
    const base = { rows: norm.rows, columns: norm.columns };
    cache?.set(i, base);
    return base;
  };
  const resolveSheet = (name: string): EvalSheet | null => {
    const target = list.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
    if (target < 0) return null;
    const sheet = list[target];
    if (sheet.loaded === false || sheet.loading === true) {
      return {
        name: sheet.name,
        rows: [],
        columns: [],
        edits: {},
        unavailableReason: sheet.loadError ? "#REF!" : "#LOADING!",
      };
    }
    const base = getBase(target);
    return {
      name: sheet.name,
      rows: base.rows,
      columns: base.columns,
      edits: editsByIndex?.get(target) ?? sheet.edits,
    };
  };
  const current = list[idx];
  const base = getBase(idx);
  const nr: Record<string, string> = {};
  for (const n of namedRanges || []) {
    const cleanName = n.name.trim();
    if (cleanName) nr[cleanName] = n.refersTo;
  }
  return {
    rows: base.rows,
    columns: base.columns,
    edits: editsOverride ?? editsByIndex?.get(idx) ?? current?.edits ?? {},
    sheetName: current?.name,
    resolveSheet,
    namedRanges: nr,
    currentRow,
    currentCol,
  };
}

function isNonEmptyCellValue(v: unknown): boolean {
  if (v === null || v === undefined) return false;
  if (typeof v === "string") return v !== "";
  return true;
}

function recomputeWorkbookFormulas(list: SheetState[], namedRanges: NamedRange[]): SheetState[] {
  if (list.every((s) => s.loaded === false)) return list;
  const hasFormulas = list.some((s) => Object.keys(s.formulas || {}).length > 0);
  const hasSpills = list.some((s) => Object.keys(s.spillSources || {}).length > 0);
  if (!hasFormulas && !hasSpills) return list;
  if (hasFormulas && totalFormulaCount(list) > MAX_EAGER_FORMULA_RECOMPUTE) return list;

  const next = list.map((s) => {
    const edits = { ...s.edits };
    const underlays = s.spillUnderlays || {};
    for (const key of Object.keys(s.spillSources || {})) {
      if (key in underlays) edits[key] = underlays[key];
      else delete edits[key];
    }
    return { ...s, edits, spillSources: {} as Record<string, string>, spillUnderlays: {} as Record<string, unknown> };
  });
  if (!hasFormulas) return next;

  const editsByIndex = new Map<number, Record<string, unknown>>();
  next.forEach((s, i) => editsByIndex.set(i, s.edits));
  const cache = new Map<number, { rows: unknown[][]; columns: ColumnMeta[] }>();
  const baseRowsFor = (i: number): unknown[][] => {
    if (cache.has(i)) return cache.get(i)!.rows;
    const norm = normalizeResult(next[i]?.data);
    cache.set(i, { rows: norm.rows, columns: norm.columns });
    return norm.rows;
  };

  const MAX_PASSES = 20;
  for (let pass = 0; pass < MAX_PASSES; pass++) {
    const beforeEdits = next.map((s) => ({ ...s.edits }));
    const beforeSpills = next.map((s) => ({ ...s.spillSources }));

    for (let si = 0; si < next.length; si++) {
      const s = next[si];
      const baseRows = baseRowsFor(si);
      const formulas = s.formulas || {};
      for (const [key, formula] of Object.entries(formulas)) {
        const sep = key.indexOf("_");
        if (sep < 0) continue;
        const anchorRow = Number(key.slice(0, sep));
        const anchorCol = Number(key.slice(sep + 1));
        if (!Number.isInteger(anchorRow) || !Number.isInteger(anchorCol) || anchorRow < 0 || anchorCol < 0) continue;

        // Remove only this formula's previous spill cells before re-evaluating
        // it. Keeping spills from the previous pass visible lets formulas that
        // appear earlier in iteration order read them during the next pass.
        if (s.spillSources) {
          for (const [spillKey, ownerKey] of Object.entries(s.spillSources)) {
            if (ownerKey !== key) continue;
            delete s.spillSources[spillKey];
            if (s.spillUnderlays && spillKey in s.spillUnderlays) {
              s.edits[spillKey] = s.spillUnderlays[spillKey];
              delete s.spillUnderlays[spillKey];
            } else {
              delete s.edits[spillKey];
            }
          }
        }

        const ctx = makeEvalContext(next, si, cache, namedRanges, undefined, editsByIndex, anchorRow, anchorCol);
        const result = evaluateFormulaValueArray(formula, ctx);

        if (isRangeValue(result)) {
          const rowCount = result.cells.length;
          let colCount = 0;
          for (const row of result.cells) colCount = Math.max(colCount, row.length);
          if (rowCount > 1 || colCount > 1) {
            let collision = false;
            const targetKeys: string[] = [];
            for (let dr = 0; dr < rowCount && !collision; dr++) {
              for (let dc = 0; dc < colCount; dc++) {
                if (dr === 0 && dc === 0) continue;
                const tr = anchorRow + dr;
                const tc = anchorCol + dc;
                if (tr < 0 || tc < 0 || tr > 1048575 || tc > 16383) { collision = true; break; }
                const tKey = `${tr}_${tc}`;
                if (formulas[tKey]) { collision = true; break; }
                if (s.spillSources?.[tKey]) { collision = true; break; }
                const effective = tKey in s.edits ? s.edits[tKey] : baseRows[tr]?.[tc];
                if (isNonEmptyCellValue(effective)) { collision = true; break; }
                targetKeys.push(tKey);
              }
            }
            if (collision) {
              s.edits[key] = "#SPILL!";
              continue;
            }
            s.edits[key] = formulaValueToCellValue(result.cells[0]?.[0] ?? "");
            for (let dr = 0; dr < rowCount; dr++) {
              for (let dc = 0; dc < colCount; dc++) {
                if (dr === 0 && dc === 0) continue;
                const tr = anchorRow + dr;
                const tc = anchorCol + dc;
                const tKey = `${tr}_${tc}`;
                if (!s.spillSources) s.spillSources = {};
                if (!s.spillUnderlays) s.spillUnderlays = {};
                if (tKey in s.edits) s.spillUnderlays[tKey] = s.edits[tKey];
                else delete s.spillUnderlays[tKey];
                s.edits[tKey] = formulaValueToCellValue(result.cells[dr]?.[dc] ?? "");
                s.spillSources[tKey] = key;
              }
            }
            continue;
          }
        }
        s.edits[key] = formulaValueToCellValue(result);
      }
    }

    let changed = false;
    for (let si = 0; si < next.length && !changed; si++) {
      const oldE = beforeEdits[si];
      const newE = next[si].edits;
      const eKeys = new Set([...Object.keys(oldE), ...Object.keys(newE)]);
      for (const k of eKeys) {
        if (!(k in oldE) || !(k in newE) || oldE[k] !== newE[k]) { changed = true; break; }
      }
      if (changed) break;
      const oldS = beforeSpills[si];
      const newS = next[si].spillSources || {};
      const sKeys = new Set([...Object.keys(oldS), ...Object.keys(newS)]);
      for (const k of sKeys) {
        if (oldS[k] !== newS[k]) { changed = true; break; }
      }
    }
    if (!changed) break;
  }
  return next;
}

function findMergeAt(merges: MergeRange[], row: number, col: number): MergeRange | undefined {
  return merges.find((m) => row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2);
}

function isMergeTopLeft(m: MergeRange | undefined, row: number, col: number): boolean {
  return !!m && m.r1 === row && m.c1 === col && (m.r2 > m.r1 || m.c2 > m.c1);
}

function isMergeCovered(merges: MergeRange[], row: number, col: number): boolean {
  const m = findMergeAt(merges, row, col);
  return !!m && !(m.r1 === row && m.c1 === col);
}

function shiftMergesInsertRow(merges: MergeRange[], at: number): MergeRange[] {
  return merges.map((m) => {
    if (at <= m.r1) return { ...m, r1: m.r1 + 1, r2: m.r2 + 1 };
    if (at <= m.r2) return { ...m, r2: m.r2 + 1 };
    return m;
  });
}

function shiftMergesDeleteRow(merges: MergeRange[], at: number): MergeRange[] {
  const out: MergeRange[] = [];
  for (const m of merges) {
    if (at < m.r1) { out.push({ ...m, r1: m.r1 - 1, r2: m.r2 - 1 }); continue; }
    if (at > m.r2) { out.push(m); continue; }
    const r1 = m.r1;
    const r2 = m.r2 - 1;
    if (r2 < r1) continue;
    if (r2 === r1 && m.c2 === m.c1) continue;
    out.push({ ...m, r1, r2 });
  }
  return out;
}

function shiftMergesInsertCol(merges: MergeRange[], at: number): MergeRange[] {
  return merges.map((m) => {
    if (at <= m.c1) return { ...m, c1: m.c1 + 1, c2: m.c2 + 1 };
    if (at <= m.c2) return { ...m, c2: m.c2 + 1 };
    return m;
  });
}

function shiftMergesDeleteCol(merges: MergeRange[], at: number): MergeRange[] {
  const out: MergeRange[] = [];
  for (const m of merges) {
    if (at < m.c1) { out.push({ ...m, c1: m.c1 - 1, c2: m.c2 - 1 }); continue; }
    if (at > m.c2) { out.push(m); continue; }
    const c1 = m.c1;
    const c2 = m.c2 - 1;
    if (c2 < c1) continue;
    if (c2 === c1 && m.r2 === m.r1) continue;
    out.push({ ...m, c1, c2 });
  }
  return out;
}

function parseA1ScopeRange(token: string): { r1: number; c1: number; r2: number; c2: number } | null {
  const t = token.trim().replace(/\$/g, "");
  if (!t) return null;
  const parseCell = (s: string) => {
    const m = s.match(/^([A-Za-z]{1,3})(\d+)$/);
    if (!m) return null;
    const c = letterToColIndex(m[1].toUpperCase());
    const r = Number(m[2]) - 1;
    if (!Number.isFinite(c) || !Number.isFinite(r) || c < 0 || c > 16383 || r < 0 || r > 1048575) return null;
    return { r, c };
  };
  const parseCol = (s: string) => {
    if (!/^[A-Za-z]{1,3}$/.test(s)) return NaN;
    const c = letterToColIndex(s.toUpperCase());
    return c >= 0 && c <= 16383 ? c : NaN;
  };
  const parseRow = (s: string) => {
    if (!/^\d+$/.test(s)) return NaN;
    const r = Number(s) - 1;
    return r >= 0 && r <= 1048575 ? r : NaN;
  };
  const parts = t.split(":");
  if (parts.length === 1) {
    const cell = parseCell(parts[0]);
    return cell ? { r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c } : null;
  }
  if (parts.length !== 2) return null;
  const [a, b] = parts;
  const ca = parseCell(a);
  const cb = parseCell(b);
  if (ca && cb) {
    return { r1: Math.min(ca.r, cb.r), c1: Math.min(ca.c, cb.c), r2: Math.max(ca.r, cb.r), c2: Math.max(ca.c, cb.c) };
  }
  const colA = parseCol(a);
  const colB = parseCol(b);
  if (Number.isFinite(colA) && Number.isFinite(colB)) {
    return { r1: 0, c1: Math.min(colA, colB), r2: 1048575, c2: Math.max(colA, colB) };
  }
  const rowA = parseRow(a);
  const rowB = parseRow(b);
  if (Number.isFinite(rowA) && Number.isFinite(rowB)) {
    return { r1: Math.min(rowA, rowB), c1: 0, r2: Math.max(rowA, rowB), c2: 16383 };
  }
  return null;
}

const FORMULA_ERROR_TEXT_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|ERROR!|SPILL!|CALC!|NULL!)$/i;

function cfRuleNeedsValue(op: CfRuleOp): boolean {
  return !["blank", "notBlank", "error", "notError"].includes(op);
}

function cfRuleOpLabel(op: CfRuleOp): string {
  switch (op) {
    case "gt": return "greater than";
    case "lt": return "less than";
    case "gte": return "greater than or equal to";
    case "lte": return "less than or equal to";
    case "eq": return "equal to";
    case "neq": return "not equal to";
    case "between": return "between";
    case "notBetween": return "not between";
    case "contains": return "contains";
    case "notContains": return "does not contain";
    case "beginsWith": return "begins with";
    case "endsWith": return "ends with";
    case "blank": return "is blank";
    case "notBlank": return "is not blank";
    case "error": return "is an error";
    case "notError": return "is not an error";
  }
}

function cfRuleMatches(rule: CfRule, raw: unknown): boolean {
  const sv = raw === null || raw === undefined ? "" : String(raw);
  const lower = sv.toLowerCase();
  const needle = String(rule.value ?? "").toLowerCase();
  const numeric = (text: string): number => {
    const t = text.trim().replace(/,/g, "");
    return t === "" ? Number.NaN : Number(t);
  };
  const nv = numeric(sv);
  const threshold = numeric(String(rule.value ?? ""));
  const threshold2 = numeric(String(rule.value2 ?? rule.value ?? ""));
  switch (rule.op) {
    case "blank": return sv === "";
    case "notBlank": return sv !== "";
    case "error": return FORMULA_ERROR_TEXT_RE.test(sv.trim());
    case "notError": return !FORMULA_ERROR_TEXT_RE.test(sv.trim());
    case "contains": return needle !== "" && lower.includes(needle);
    case "notContains": return needle !== "" && !lower.includes(needle);
    case "beginsWith": return needle !== "" && lower.startsWith(needle);
    case "endsWith": return needle !== "" && lower.endsWith(needle);
    case "gt": return Number.isFinite(nv) && Number.isFinite(threshold) && nv > threshold;
    case "lt": return Number.isFinite(nv) && Number.isFinite(threshold) && nv < threshold;
    case "gte": return Number.isFinite(nv) && Number.isFinite(threshold) && nv >= threshold;
    case "lte": return Number.isFinite(nv) && Number.isFinite(threshold) && nv <= threshold;
    case "between": return Number.isFinite(nv) && Number.isFinite(threshold) && Number.isFinite(threshold2) && nv >= Math.min(threshold, threshold2) && nv <= Math.max(threshold, threshold2);
    case "notBetween": return Number.isFinite(nv) && Number.isFinite(threshold) && Number.isFinite(threshold2) && (nv < Math.min(threshold, threshold2) || nv > Math.max(threshold, threshold2));
    case "eq": {
      if (Number.isFinite(nv) && Number.isFinite(threshold)) return nv === threshold;
      return lower === needle;
    }
    case "neq": {
      if (Number.isFinite(nv) && Number.isFinite(threshold)) return nv !== threshold;
      return lower !== needle;
    }
  }
}

function cellInA1Scope(scope: string | undefined, row: number, col: number): boolean {
  if (!scope || !scope.trim()) return true;
  const cleaned = scope.trim().replace(/^.*!/, "").replace(/\$/g, "");
  const tokens = cleaned.split(/[\s,]+/).filter(Boolean);
  if (tokens.length === 0) return true;
  let sawValid = false;
  for (const token of tokens) {
    const range = parseA1ScopeRange(token);
    if (!range) continue;
    sawValid = true;
    if (row >= range.r1 && row <= range.r2 && col >= range.c1 && col <= range.c2) return true;
  }
  return sawValid ? false : true;
}

function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

function ChartSvg({ type, bars, accent }: { type: ChartType; bars: Array<{ label: string; val: number; pct: number }>; accent: string }) {
  const width = 560;
  const height = 196;
  const padL = 48;
  const padR = 18;
  const padT = 14;
  const padB = 34;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const palette = [accent, "#2b7bba", "#f2a900", "#d9534f", "#7a5af8", "#00a8a8", "#e66c2c", "#5c8a3a"];
  if (bars.length === 0) return null;

  if (type === "pie") {
    const items = bars.filter((b) => Math.abs(b.val) > 0).slice(0, 12);
    const total = items.reduce((a, b) => a + Math.abs(b.val), 0) || 1;
    const cx = padL + plotW * 0.34;
    const cy = padT + plotH / 2;
    const r = Math.min(plotW * 0.3, plotH / 2) - 4;
    let angle = -Math.PI / 2;
    const slices = items.map((b, i) => {
      const frac = Math.abs(b.val) / total;
      const a2 = angle + frac * Math.PI * 2;
      const x1 = cx + r * Math.cos(angle);
      const y1 = cy + r * Math.sin(angle);
      const x2 = cx + r * Math.cos(a2);
      const y2 = cy + r * Math.sin(a2);
      const large = frac > 0.5 ? 1 : 0;
      const d = frac >= 0.9999
        ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
        : `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`;
      const slice = { d, color: palette[i % palette.length], b };
      angle = a2;
      return slice;
    });
    const legendX = padL + plotW * 0.62;
    return (
      <svg viewBox={`0 0 ${width} ${height}`} style={{ width: "100%", height: 200, display: "block" }} role="img" aria-label="Pie chart">
        {slices.map((s, i) => <path key={i} d={s.d} fill={s.color} stroke="#ffffff" strokeWidth={1.5}><title>{`${s.b.label}: ${s.b.val.toLocaleString()}`}</title></path>)}
        {slices.slice(0, 8).map((s, i) => (
          <g key={`l-${i}`} transform={`translate(${legendX}, ${padT + 4 + i * 20})`}>
            <rect width={10} height={10} rx={2} fill={s.color} />
            <text x={15} y={9} fontSize={10.5} fill="#323130">{`${s.b.label.slice(0, 10)} · ${s.b.val.toLocaleString()}`}</text>
          </g>
        ))}
      </svg>
    );
  }

  const minVal = Math.min(0, ...bars.map((b) => b.val));
  const maxVal = Math.max(0, ...bars.map((b) => b.val));
  const range = Math.max(maxVal - minVal, 1e-9);
  const yOf = (v: number) => padT + ((maxVal - v) / range) * plotH;
  const zeroY = Math.max(padT, Math.min(padT + plotH, yOf(0)));
  // gridlines / axis labels
  const ticks = [maxVal, (maxVal + minVal) / 2, minVal];
  const axis = (
    <g>
      {ticks.map((tv, i) => (
        <g key={`t-${i}`}>
          <line x1={padL} x2={width - padR} y1={yOf(tv)} y2={yOf(tv)} stroke="#e6e4e2" strokeWidth={1} />
          <text x={padL - 6} y={yOf(tv) + 3} textAnchor="end" fontSize={9.5} fill="#777">{Number(tv.toFixed(4)).toLocaleString()}</text>
        </g>
      ))}
      <line x1={padL} x2={padL} y1={padT} y2={padT + plotH} stroke="#c8c6c4" strokeWidth={1} />
    </g>
  );

  if (type === "bar") {
    const rowH = plotH / bars.length;
    const labelW = Math.min(86, Math.max(46, Math.max(...bars.map((b) => b.label.length)) * 5.5));
    const barPlotW = plotW - labelW;
    const zeroX = padL + labelW + ((0 - minVal) / range) * barPlotW;
    return (
      <svg viewBox={`0 0 ${width} ${height}`} style={{ width: "100%", height: 200, display: "block" }} role="img" aria-label="Bar chart">
        {bars.map((b, i) => {
          const xVal = padL + labelW + ((b.val - minVal) / range) * barPlotW;
          const x = Math.min(zeroX, xVal);
          const w = Math.max(2, Math.abs(xVal - zeroX));
          const y = padT + i * rowH + rowH * 0.16;
          const h = Math.max(4, rowH * 0.68);
          return (
            <g key={i}>
              <text x={padL + labelW - 6} y={y + h * 0.72} textAnchor="end" fontSize={9.5} fill="#555">{b.label.slice(0, 12)}</text>
              <rect x={x} y={y} width={w} height={h} rx={2} fill={palette[i % palette.length]}>
                <title>{`${b.label}: ${b.val.toLocaleString()}`}</title>
              </rect>
              <text x={x + w + 4} y={y + h * 0.72} fontSize={9.5} fill="#555">{Number(b.val.toFixed(2)).toLocaleString()}</text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (type === "line" || type === "area") {
    const pts = bars.map((b, i) => ({ x: padL + (bars.length === 1 ? plotW / 2 : (i / (bars.length - 1)) * plotW), y: yOf(b.val), b }));
    const poly = pts.map((p) => `${p.x},${p.y}`).join(" ");
    const areaPts = `${padL},${zeroY} ${poly} ${padL + plotW},${zeroY}`;
    return (
      <svg viewBox={`0 0 ${width} ${height}`} style={{ width: "100%", height: 200, display: "block" }} role="img" aria-label={type === "line" ? "Line chart" : "Area chart"}>
        {axis}
        {type === "area" && <polygon points={areaPts} fill={accent} fillOpacity={0.22} />}
        <polyline points={poly} fill="none" stroke={accent} strokeWidth={2.2} strokeLinejoin="round" strokeLinecap="round" />
        {pts.map((p, i) => (
          <g key={i}>
            <circle cx={p.x} cy={p.y} r={3.2} fill="#fff" stroke={accent} strokeWidth={2}>
              <title>{`${p.b.label}: ${p.b.val.toLocaleString()}`}</title>
            </circle>
            {(bars.length <= 12 || i % Math.ceil(bars.length / 12) === 0) && (
              <text x={p.x} y={padT + plotH + 14} textAnchor="middle" fontSize={9} fill="#666">{p.b.label.slice(0, 8)}</text>
            )}
          </g>
        ))}
      </svg>
    );
  }

  // column
  const slot = plotW / bars.length;
  const barW = Math.max(3, Math.min(34, slot * 0.62));
  const showLabels = bars.length <= 12;
  return (
    <svg viewBox={`0 0 ${width} ${height}`} style={{ width: "100%", height: 200, display: "block" }} role="img" aria-label="Column chart">
      {axis}
      {bars.map((b, i) => {
        const cx = padL + (i + 0.5) * slot;
        const yVal = yOf(b.val);
        const y = Math.min(zeroY, yVal);
        const h = Math.max(2, Math.abs(yVal - zeroY));
        return (
          <g key={i}>
            <rect x={cx - barW / 2} y={y} width={barW} height={h} rx={2} fill={palette[i % palette.length]}>
              <title>{`${b.label}: ${b.val.toLocaleString()}`}</title>
            </rect>
            {showLabels && <text x={cx} y={y - 4} textAnchor="middle" fontSize={9} fill="#555">{Number(b.val.toFixed(1)).toLocaleString()}</text>}
            {(showLabels || i % Math.ceil(bars.length / 12) === 0) && (
              <text x={cx} y={padT + plotH + 14} textAnchor="middle" fontSize={9} fill="#666">{b.label.slice(0, 8)}</text>
            )}
          </g>
        );
      })}
    </svg>
  );
}


const EMBEDDED_CHART_PALETTE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47", "#264478", "#9e480e", "#636363", "#997300", "#255e91", "#43682b", "#698ed0", "#f1975a", "#b7b7b7", "#ffcd33", "#7aadd9", "#8cc168"];

function parseChartRef(ref?: string): { sheetName?: string; r1: number; c1: number; r2: number; c2: number } | null {
  if (!ref) return null;
  let raw = ref.trim().replace(/^=/, "");
  let sheetName: string | undefined;
  const sheetMatch = raw.match(/^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/);
  if (sheetMatch) {
    sheetName = sheetMatch[1] ? sheetMatch[1].replace(/''/g, "'") : sheetMatch[2];
    raw = sheetMatch[3].trim();
  }
  raw = raw.replace(/\$/g, "");
  const m = raw.match(/^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/);
  if (!m) return null;
  const c1 = letterToColIndex(m[1].toUpperCase());
  const r1 = Number(m[2]) - 1;
  const c2 = m[3] ? letterToColIndex(m[3].toUpperCase()) : c1;
  const r2 = m[4] ? Number(m[4]) - 1 : r1;
  if (!Number.isFinite(r1) || !Number.isFinite(c1) || !Number.isFinite(r2) || !Number.isFinite(c2)) return null;
  return { sheetName, r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
}

function readChartRefValues(ref: string | undefined, defaultSheetName: string, sheets: SheetState[]): { texts: string[]; numbers: Array<number | null> } {
  const parsed = parseChartRef(ref);
  if (!parsed) return { texts: [], numbers: [] };
  const targetName = parsed.sheetName || defaultSheetName;
  const sheet = sheets.find((s) => s.name.toLowerCase() === targetName.toLowerCase()) || sheets.find((s) => s.name.toLowerCase() === defaultSheetName.toLowerCase());
  if (!sheet || sheet.loaded === false) return { texts: [], numbers: [] };
  const norm = normalizeResult(sheet.data);
  const cellCount = (parsed.r2 - parsed.r1 + 1) * (parsed.c2 - parsed.c1 + 1);
  if (cellCount <= 0 || cellCount > 12000) return { texts: [], numbers: [] };
  const texts: string[] = [];
  const numbers: Array<number | null> = [];
  for (let r = parsed.r1; r <= parsed.r2; r++) {
    for (let c = parsed.c1; c <= parsed.c2; c++) {
      const key = `${r}_${c}`;
      const raw = key in sheet.edits ? sheet.edits[key] : norm.rows[r]?.[c];
      if (raw === null || raw === undefined || raw === "") {
        texts.push("");
        numbers.push(null);
      } else if (typeof raw === "number") {
        texts.push(String(raw));
        numbers.push(Number.isFinite(raw) ? raw : null);
      } else {
        const str = String(raw);
        texts.push(str);
        const num = Number(str.replace(/,/g, "").trim());
        numbers.push(str.trim() !== "" && Number.isFinite(num) ? num : null);
      }
    }
  }
  return { texts, numbers };
}

function niceChartScale(minVal: number, maxVal: number, includeZero: boolean) {
  let min = includeZero ? Math.min(0, minVal) : minVal;
  let max = includeZero ? Math.max(0, maxVal) : maxVal;
  if (!Number.isFinite(min) || !Number.isFinite(max)) { min = 0; max = 1; }
  if (min === max) {
    if (min === 0) { min = 0; max = 1; }
    else { const pad = Math.abs(min) * 0.1; min -= pad; max += pad; }
  }
  const rough = (max - min) / 4;
  const mag = Math.pow(10, Math.floor(Math.log10(Math.max(rough, 1e-12))));
  const norm = rough / mag;
  const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
  const niceMin = Math.floor(min / step) * step;
  const niceMax = Math.ceil(max / step) * step;
  const ticks: number[] = [];
  const count = Math.max(1, Math.round((niceMax - niceMin) / step));
  for (let i = 0; i <= count; i++) ticks.push(Number((niceMin + i * step).toPrecision(12)));
  return { min: niceMin, max: niceMax, ticks };
}

function formatChartNumber(v: number): string {
  if (!Number.isFinite(v)) return "";
  const abs = Math.abs(v);
  if (abs >= 1_000_000_000) return `${Number((v / 1_000_000_000).toFixed(2))}B`;
  if (abs >= 1_000_000) return `${Number((v / 1_000_000).toFixed(2))}M`;
  if (abs >= 10_000) return `${Number((v / 1000).toFixed(1))}K`;
  return Number(v.toFixed(abs < 1 ? 3 : 2)).toLocaleString();
}

type ResolvedChartSeries = { name: string; categories: string[]; values: Array<number | null>; xValues: Array<number | null>; color: string };

function resolveChartSeries(chart: EmbeddedChart, sheets: SheetState[], activeSheetName: string): ResolvedChartSeries[] {
  const rawSeries = Array.isArray(chart.series) ? chart.series : [];
  const palette = EMBEDDED_CHART_PALETTE;
  return rawSeries.map((s, i) => {
    let categories = Array.isArray(s.categories) ? s.categories.map((c) => String(c ?? "")) : [];
    if (categories.length === 0 && s.categoryRef) {
      categories = readChartRefValues(s.categoryRef, activeSheetName, sheets).texts;
    }
    let values: Array<number | null> = Array.isArray(s.values)
      ? s.values.map((v) => (v === null || v === undefined ? null : Number.isFinite(Number(v)) ? Number(v) : null))
      : [];
    if ((values.length === 0 || values.every((v) => v === null)) && s.valueRef) {
      const fallback = readChartRefValues(s.valueRef, activeSheetName, sheets).numbers;
      if (fallback.length > 0) values = fallback;
    }
    let xValues: Array<number | null> = Array.isArray(s.xValues)
      ? s.xValues.map((v) => (v === null || v === undefined ? null : Number.isFinite(Number(v)) ? Number(v) : null))
      : [];
    if ((xValues.length === 0 || xValues.every((v) => v === null)) && s.xRef) {
      const fallback = readChartRefValues(s.xRef, activeSheetName, sheets).numbers;
      if (fallback.length > 0) xValues = fallback;
    }
    if (chart.chartType === "scatter" && xValues.length === 0 && categories.length > 0) {
      xValues = categories.map((c) => {
        const n = Number(String(c).replace(/,/g, "").trim());
        return Number.isFinite(n) ? n : null;
      });
    }
    const color = s.color && s.color.trim() ? s.color.trim() : palette[i % palette.length];
    return { name: s.name && s.name.trim() ? s.name.trim() : `Series ${i + 1}`, categories, values, xValues, color };
  });
}

function EmbeddedChartSvg({ chart, sheets, activeSheetName }: { chart: EmbeddedChart; sheets: SheetState[]; activeSheetName: string }) {
  const chartType = (chart.chartType || "column").toLowerCase();
  const series = resolveChartSeries(chart, sheets, activeSheetName);
  const width = 640;
  const height = 260;
  const allValues = series.flatMap((s) => s.values.filter((v): v is number => typeof v === "number" && Number.isFinite(v)));
  const hasData = allValues.length > 0;
  const categoryCount = Math.max(
    1,
    ...series.map((s) => Math.max(s.values.length, s.categories.length))
  );
  const firstCats = series.find((s) => s.categories.length > 0)?.categories || [];
  const categories = Array.from({ length: categoryCount }, (_, i) => firstCats[i] ?? `${i + 1}`);

  if (!hasData) {
    return (
      <div style={{ display: "flex", alignItems: "center", justifyContent: "center", minHeight: 132, color: "#777", fontSize: 12, background: "#fff" }}>
        Chart data is not available in the cached chart or loaded sheet values.
      </div>
    );
  }

  const legendItems: Array<{ label: string; color: string }> = [];
  let svg: React.ReactNode = null;

  if (chartType === "map") {
    const s0 = series[0];
    const count = Math.max(s0?.values.length || 0, s0?.categories.length || 0);
    const items = Array.from({ length: count }, (_, i) => ({
      label: s0?.categories[i] || categories[i] || `Region ${i + 1}`,
      value: typeof s0?.values[i] === "number" ? (s0?.values[i] as number) : 0,
    })).filter((it) => Number.isFinite(it.value));
    const maxAbs = Math.max(1, ...items.map((it) => Math.abs(it.value)));
    const mapCols = 4;
    const mapRows = Math.max(1, Math.ceil(items.length / mapCols));
    const mapPadX = 24;
    const mapPadTop = 16;
    const mapPadBottom = 26;
    const mapGap = 8;
    const tileW = (width - mapPadX * 2 - mapGap * (mapCols - 1)) / mapCols;
    const tileH = Math.max(26, (height - mapPadTop - mapPadBottom - mapGap * (mapRows - 1)) / mapRows);
    svg = (
      <svg className="embedded-chart-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label="Map chart schematic">
        <rect x={0} y={0} width={width} height={height} fill="#f7fbf8" />
        {items.map((it, i) => {
          const col = i % mapCols;
          const row = Math.floor(i / mapCols);
          const x = mapPadX + col * (tileW + mapGap);
          const y = mapPadTop + row * (tileH + mapGap);
          const ratio = Math.abs(it.value) / maxAbs;
          const color = EMBEDDED_CHART_PALETTE[i % EMBEDDED_CHART_PALETTE.length];
          return (
            <g key={`map-${i}`}>
              <rect x={x} y={y} width={tileW} height={tileH} rx={5} fill={color} fillOpacity={0.18 + ratio * 0.72} stroke="#ffffff" strokeWidth={1.5}>
                <title>{`${it.label}: ${formatChartNumber(it.value)}`}</title>
              </rect>
              <text x={x + tileW / 2} y={y + tileH / 2 - 2} textAnchor="middle" fontSize={it.label.length > 14 ? 8 : 10} fontWeight={600} fill="#ffffff" style={{ paintOrder: "stroke", stroke: "rgba(0,0,0,0.35)", strokeWidth: 2 }}>
                {it.label.length > 18 ? `${it.label.slice(0, 17)}…` : it.label}
              </text>
              <text x={x + tileW / 2} y={y + tileH / 2 + 12} textAnchor="middle" fontSize={9.5} fill="#ffffff" style={{ paintOrder: "stroke", stroke: "rgba(0,0,0,0.35)", strokeWidth: 2 }}>
                {formatChartNumber(it.value)}
              </text>
            </g>
          );
        })}
        {items.length === 0 && <text x={width / 2} y={height / 2} textAnchor="middle" fontSize={12} fill="#777">No map data in range</text>}
        <text x={width / 2} y={height - 8} textAnchor="middle" fontSize={9} fill="#777">Local schematic map · no online map service</text>
      </svg>
    );
  } else if (chartType === "pie" || chartType === "doughnut") {
    const s0 = series[0];
    const slices: Array<{ label: string; value: number; color: string }> = [];
    for (let i = 0; i < Math.max(s0?.values.length || 0, s0?.categories.length || 0); i++) {
      const raw = s0?.values[i];
      if (typeof raw !== "number" || !Number.isFinite(raw) || raw === 0) continue;
      slices.push({ label: s0?.categories[i] || categories[i] || `Item ${i + 1}`, value: raw, color: EMBEDDED_CHART_PALETTE[i % EMBEDDED_CHART_PALETTE.length] });
    }
    const total = slices.reduce((sum, sl) => sum + Math.abs(sl.value), 0) || 1;
    const cx = width / 2;
    const cy = height / 2;
    const r = Math.min(100, height * 0.38);
    let angle = -Math.PI / 2;
    const arcs = slices.map((sl, i) => {
      const frac = Math.abs(sl.value) / total;
      const a2 = angle + frac * Math.PI * 2;
      const x1 = cx + r * Math.cos(angle);
      const y1 = cy + r * Math.sin(angle);
      const x2 = cx + r * Math.cos(a2);
      const y2 = cy + r * Math.sin(a2);
      const large = frac > 0.5 ? 1 : 0;
      let path = "";
      if (frac >= 0.9999) {
        path = `M ${cx - r} ${cy} A ${r} ${r} 0 1 1 ${cx + r} ${cy} A ${r} ${r} 0 1 1 ${cx - r} ${cy} Z`;
      } else {
        path = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`;
      }
      const out = (
        <path key={`slice-${i}`} d={path} fill={sl.color} stroke="#ffffff" strokeWidth={1.2}>
          <title>{`${sl.label}: ${formatChartNumber(sl.value)} (${(frac * 100).toFixed(1)}%)`}</title>
        </path>
      );
      angle = a2;
      return out;
    });
    legendItems.push(...slices.map((sl) => ({ label: `${sl.label} (${((Math.abs(sl.value) / total) * 100).toFixed(1)}%)`, color: sl.color })));
    svg = (
      <svg className="embedded-chart-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label={`${chartType} chart`}>
        {arcs}
        {chartType === "doughnut" && <circle cx={cx} cy={cy} r={r * 0.55} fill="#ffffff" />}
      </svg>
    );
  } else if (chartType === "scatter") {
    const padL = 52, padR = 16, padT = 14, padB = 34;
    const plotW = width - padL - padR;
    const plotH = height - padT - padB;
    const xs: number[] = [];
    const ys: number[] = [];
    for (const s of series) {
      for (let i = 0; i < s.values.length; i++) {
        const y = s.values[i];
        const x = s.xValues[i];
        if (typeof x === "number" && Number.isFinite(x) && typeof y === "number" && Number.isFinite(y)) { xs.push(x); ys.push(y); }
      }
    }
    if (xs.length === 0) {
      for (const s of series) {
        for (let i = 0; i < s.values.length; i++) {
          const y = s.values[i];
          if (typeof y === "number" && Number.isFinite(y)) { xs.push(i + 1); ys.push(y); }
        }
      }
    }
    const xScale = niceChartScale(Math.min(...(xs.length ? xs : [0])), Math.max(...(xs.length ? xs : [1])), false);
    const yScale = niceChartScale(Math.min(...(ys.length ? ys : [0])), Math.max(...(ys.length ? ys : [1])), false);
    const xOf = (v: number) => padL + ((v - xScale.min) / (xScale.max - xScale.min || 1)) * plotW;
    const yOf = (v: number) => padT + plotH - ((v - yScale.min) / (yScale.max - yScale.min || 1)) * plotH;
    const dense = series.length > 12;
    const totalPoints = series.reduce((n, s) => n + s.values.length, 0);
    svg = (
      <svg className="embedded-chart-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label="Scatter chart">
        {xScale.ticks.map((tv) => (
          <g key={`xt-${tv}`}>
            <line x1={xOf(tv)} y1={padT} x2={xOf(tv)} y2={padT + plotH} stroke="#e7e6e6" strokeWidth={1} />
            <text x={xOf(tv)} y={padT + plotH + 17} textAnchor="middle" fontSize={9.5} fill="#666">{formatChartNumber(tv)}</text>
          </g>
        ))}
        {yScale.ticks.map((tv) => (
          <g key={`yt-${tv}`}>
            <line x1={padL} y1={yOf(tv)} x2={padL + plotW} y2={yOf(tv)} stroke="#e7e6e6" strokeWidth={1} />
            <text x={padL - 6} y={yOf(tv) + 3} textAnchor="end" fontSize={9.5} fill="#666">{formatChartNumber(tv)}</text>
          </g>
        ))}
        <line x1={padL} y1={padT + plotH} x2={padL + plotW} y2={padT + plotH} stroke="#9a9a9a" strokeWidth={1} />
        <line x1={padL} y1={padT} x2={padL} y2={padT + plotH} stroke="#9a9a9a" strokeWidth={1} />
        {series.map((s, si) => {
          const pts: Array<{ x: number; y: number; vx: number; vy: number }> = [];
          for (let i = 0; i < s.values.length; i++) {
            const y = s.values[i];
            const x = s.xValues[i] ?? (categories[i] !== undefined ? Number(categories[i]) : i + 1);
            if (typeof x === "number" && Number.isFinite(x) && typeof y === "number" && Number.isFinite(y)) {
              pts.push({ x: xOf(x), y: yOf(y), vx: x, vy: y });
            }
          }
          if (pts.length === 0) return null;
          return (
            <g key={`sc-${si}`}>
              {pts.length > 1 && (
                <polyline points={pts.map((p) => `${p.x},${p.y}`).join(" ")} fill="none" stroke={s.color} strokeWidth={dense ? 1 : 2} strokeOpacity={dense ? 0.82 : 1} strokeLinejoin="round" strokeLinecap="round" vectorEffect="non-scaling-stroke">
                  <title>{`${s.name}: ${pts.length} point(s)`}</title>
                </polyline>
              )}
              {(!dense || totalPoints <= 360) && pts.map((p, pi) => (
                <circle key={`pt-${pi}`} cx={p.x} cy={p.y} r={dense ? 1.4 : 2.6} fill={dense ? s.color : "#ffffff"} stroke={s.color} strokeWidth={1.2}>
                  <title>{`${s.name} · x ${formatChartNumber(p.vx)}, y ${formatChartNumber(p.vy)}`}</title>
                </circle>
              ))}
            </g>
          );
        })}
      </svg>
    );
    if (chart.legend) legendItems.push(...series.map((s) => ({ label: s.name, color: s.color })));
  } else if (chartType === "bar") {
    const padL = 76, padR = 16, padT = 14, padB = 30;
    const plotW = width - padL - padR;
    const plotH = height - padT - padB;
    const yScale = niceChartScale(Math.min(0, ...allValues), Math.max(0, ...allValues), true);
    const xOf = (v: number) => padL + ((v - yScale.min) / (yScale.max - yScale.min || 1)) * plotW;
    const zeroX = xOf(0);
    const stacked = chart.grouping === "stacked" || chart.grouping === "percentStacked";
    const slot = plotH / categoryCount;
    const groupH = Math.max(3, slot * 0.72);
    const barH = Math.max(1.5, groupH / Math.max(1, series.length));
    const labelEvery = Math.max(1, Math.ceil(categoryCount / 12));
    const stackPos = new Array(categoryCount).fill(0);
    const stackNeg = new Array(categoryCount).fill(0);
    svg = (
      <svg className="embedded-chart-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label="Bar chart">
        {yScale.ticks.map((tv) => (
          <g key={`bx-${tv}`}>
            <line x1={xOf(tv)} y1={padT} x2={xOf(tv)} y2={padT + plotH} stroke="#e7e6e6" strokeWidth={1} />
            <text x={xOf(tv)} y={padT + plotH + 17} textAnchor="middle" fontSize={9.5} fill="#666">{formatChartNumber(tv)}</text>
          </g>
        ))}
        <line x1={padL} y1={padT} x2={padL} y2={padT + plotH} stroke="#9a9a9a" strokeWidth={1} />
        <line x1={zeroX} y1={padT} x2={zeroX} y2={padT + plotH} stroke="#9a9a9a" strokeWidth={1} />
        {categories.map((cat, ci) => {
          const cy = padT + slot * ci + slot / 2;
          const label = cat.length > 12 ? `${cat.slice(0, 11)}…` : cat;
          return (
            <g key={`bcat-${ci}`}>
              {(categoryCount <= 12 || ci % labelEvery === 0) && (
                <text x={padL - 6} y={cy + 3} textAnchor="end" fontSize={9.5} fill="#555">{label}</text>
              )}
              {series.map((s, si) => {
                const val = s.values[ci];
                if (typeof val !== "number" || !Number.isFinite(val) || val === 0) return null;
                let start = 0;
                let end = val;
                if (stacked) {
                  if (val >= 0) { start = stackPos[ci]; end = start + val; stackPos[ci] = end; }
                  else { start = stackNeg[ci]; end = start + val; stackNeg[ci] = end; }
                }
                const x1 = xOf(Math.min(start, end));
                const x2 = xOf(Math.max(start, end));
                const y = stacked ? cy - groupH / 2 : cy - groupH / 2 + si * barH;
                const h = stacked ? groupH : Math.max(1, barH - 1);
                return (
                  <rect key={`bar-${ci}-${si}`} x={x1} y={y} width={Math.max(1, x2 - x1)} height={h} fill={s.color} rx={1}>
                    <title>{`${cat} · ${s.name}: ${formatChartNumber(val)}`}</title>
                  </rect>
                );
              })}
            </g>
          );
        })}
      </svg>
    );
    if (chart.legend) legendItems.push(...series.map((s) => ({ label: s.name, color: s.color })));
  } else {
    // column, line, area
    const padL = 52, padR = 16, padT = 14, padB = 40;
    const plotW = width - padL - padR;
    const plotH = height - padT - padB;
    const includeZero = chartType !== "line";
    const yScale = niceChartScale(Math.min(...allValues), Math.max(...allValues), includeZero);
    const yOf = (v: number) => padT + plotH - ((v - yScale.min) / (yScale.max - yScale.min || 1)) * plotH;
    const zeroY = Math.max(padT, Math.min(padT + plotH, yOf(0)));
    const xCenter = (i: number) => padL + (categoryCount <= 1 ? plotW / 2 : (i / (categoryCount - 1)) * plotW);
    const labelEvery = Math.max(1, Math.ceil(categoryCount / 12));
    const xLabels = categories.map((cat, ci) => {
      if (categoryCount > 12 && ci % labelEvery !== 0 && ci !== categoryCount - 1) return null;
      const x = chartType === "column" ? padL + ((ci + 0.5) / categoryCount) * plotW : xCenter(ci);
      const label = cat.length > 9 ? `${cat.slice(0, 8)}…` : cat;
      return <text key={`xl-${ci}`} x={x} y={padT + plotH + 16} textAnchor="middle" fontSize={9} fill="#666">{label}</text>;
    });
    const grid = (
      <>
        {yScale.ticks.map((tv) => (
          <g key={`gy-${tv}`}>
            <line x1={padL} y1={yOf(tv)} x2={padL + plotW} y2={yOf(tv)} stroke="#e7e6e6" strokeWidth={1} />
            <text x={padL - 6} y={yOf(tv) + 3} textAnchor="end" fontSize={9.5} fill="#666">{formatChartNumber(tv)}</text>
          </g>
        ))}
        <line x1={padL} y1={padT + plotH} x2={padL + plotW} y2={padT + plotH} stroke="#9a9a9a" strokeWidth={1} />
        <line x1={padL} y1={padT} x2={padL} y2={padT + plotH} stroke="#9a9a9a" strokeWidth={1} />
      </>
    );
    if (chartType === "column") {
      const slot = plotW / categoryCount;
      const groupW = Math.max(2, slot * 0.72);
      const stacked = chart.grouping === "stacked" || chart.grouping === "percentStacked";
      const barW = Math.max(1.2, groupW / Math.max(1, series.length));
      const stackPos = new Array(categoryCount).fill(0);
      const stackNeg = new Array(categoryCount).fill(0);
      svg = (
        <svg className="embedded-chart-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label="Column chart">
          {grid}
          {xLabels}
          {categories.map((cat, ci) => (
            <g key={`colcat-${ci}`}>
              {series.map((s, si) => {
                const val = s.values[ci];
                if (typeof val !== "number" || !Number.isFinite(val) || val === 0) return null;
                let start = 0;
                let end = val;
                if (stacked) {
                  if (val >= 0) { start = stackPos[ci]; end = start + val; stackPos[ci] = end; }
                  else { start = stackNeg[ci]; end = start + val; stackNeg[ci] = end; }
                }
                const y1 = yOf(Math.max(start, end));
                const y2 = yOf(Math.min(start, end));
                const x = stacked
                  ? padL + slot * ci + (slot - groupW) / 2
                  : padL + slot * ci + (slot - groupW) / 2 + si * barW;
                const w = stacked ? groupW : Math.max(1, barW - (series.length > 1 ? 0.6 : 0));
                return (
                  <rect key={`col-${ci}-${si}`} x={x} y={y1} width={w} height={Math.max(1, y2 - y1)} fill={s.color} rx={1}>
                    <title>{`${cat} · ${s.name}: ${formatChartNumber(val)}`}</title>
                  </rect>
                );
              })}
            </g>
          ))}
        </svg>
      );
    } else {
      const lines: React.ReactNode[] = [];
      series.forEach((s, si) => {
        type Pt = { x: number; y: number; val: number; cat: string };
        const segments: Pt[][] = [];
        let current: Pt[] = [];
        for (let i = 0; i < categoryCount; i++) {
          const val = s.values[i];
          if (typeof val === "number" && Number.isFinite(val)) {
            current.push({ x: xCenter(i), y: yOf(val), val, cat: categories[i] });
          } else if (current.length > 0) {
            segments.push(current);
            current = [];
          }
        }
        if (current.length > 0) segments.push(current);
        segments.forEach((seg, segIdx) => {
          const poly = seg.map((p) => `${p.x},${p.y}`).join(" ");
          if (chartType === "area") {
            const base = zeroY;
            const areaPts = `${seg[0].x},${base} ${poly} ${seg[seg.length - 1].x},${base}`;
            lines.push(<polygon key={`area-${si}-${segIdx}`} points={areaPts} fill={s.color} fillOpacity={0.22} stroke="none" />);
          }
          if (seg.length > 1) {
            lines.push(
              <polyline key={`line-${si}-${segIdx}`} points={poly} fill="none" stroke={s.color} strokeWidth={2.1} strokeLinejoin="round" strokeLinecap="round">
                <title>{s.name}</title>
              </polyline>
            );
          }
          if (categoryCount <= 32) {
            seg.forEach((p, pi) => {
              lines.push(
                <circle key={`pt-${si}-${segIdx}-${pi}`} cx={p.x} cy={p.y} r={3} fill="#ffffff" stroke={s.color} strokeWidth={1.8}>
                  <title>{`${p.cat} · ${s.name}: ${formatChartNumber(p.val)}`}</title>
                </circle>
              );
            });
          }
        });
      });
      svg = (
        <svg className="embedded-chart-svg" viewBox={`0 0 ${width} ${height}`} role="img" aria-label={`${chartType} chart`}>
          {grid}
          {xLabels}
          {chartType === "area" && <line x1={padL} y1={zeroY} x2={padL + plotW} y2={zeroY} stroke="#9a9a9a" strokeWidth={1} />}
          {lines}
        </svg>
      );
      if (chart.legend) legendItems.push(...series.map((s) => ({ label: s.name, color: s.color })));
    }
  }

  const showLegend = legendItems.length > 0 && (chart.legend || chartType === "pie" || chartType === "doughnut");
  return (
    <div className="embedded-chart-render">
      {svg}
      {showLegend && (
        <div className="embedded-chart-legend">
          {legendItems.map((item, i) => (
            <span key={`${item.label}-${i}`} className="embedded-chart-legend-item" title={item.label}>
              <span style={{ width: 8, height: 8, borderRadius: 2, background: item.color, display: "inline-block", flexShrink: 0 }} />
              <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{item.label}</span>
            </span>
          ))}
        </div>
      )}
    </div>
  );
}

type SheetHeaderRenderProps = {
  column?: { getColId?: () => string; getSort?: () => string | null };
  displayName?: string;
  onHeaderSelect?: (colId: string, shiftKey: boolean, event?: React.MouseEvent) => void;
};

function renderWrappedHeaderLabel(label: string) {
  const chunks = String(label || "").split(/(?<=[_·\-\s/])/g);
  const out: React.ReactNode[] = [];
  chunks.forEach((chunk, i) => {
    if (!chunk) return;
    out.push(<span key={`chunk-${i}`}>{chunk}</span>);
    if (i < chunks.length - 1) out.push(<wbr key={`wbr-${i}`} />);
  });
  return out;
}

function SheetHeaderComponent(props: SheetHeaderRenderProps) {
  const colId = props.column?.getColId?.() ?? "";
  const isCorner = colId === "__rowIndex";
  const colIndex = colId.startsWith("c_") ? colId.slice(2) : "";
  const sort = props.column?.getSort?.() ?? null;
  const label = props.displayName ?? "";
  return (
    <div
      className={`sheet-header-content${isCorner ? " sheet-header-corner" : ""}`}
      data-sheet-header-kind={isCorner ? "all" : "column"}
      data-sheet-col-index={colIndex}
      title={isCorner ? "Click to select entire sheet" : label}
      onMouseDown={(e) => {
        if (e.button !== 0) return;
        e.stopPropagation();
        props.onHeaderSelect?.(colId, e.shiftKey, e);
      }}
      onClick={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
    >
      <span className="sheet-header-label">{isCorner ? "#" : renderWrappedHeaderLabel(label)}</span>
      {sort && <span className="sheet-header-sort" aria-hidden="true">{sort === "asc" ? "▲" : "▼"}</span>}
    </div>
  );
}

type AutoFilterCellProps = {
  value?: unknown;
  valueFormatted?: string | null;
  onOpenFilter?: (anchor: HTMLElement) => void;
};

function AutoFilterHeaderCell(props: AutoFilterCellProps) {
  const text = props.valueFormatted ?? (props.value === null || props.value === undefined ? "" : String(props.value));
  return (
    <div className="sheet-autofilter-cell">
      <span className="sheet-autofilter-value">{text}</span>
      {props.onOpenFilter && (
        <button
          type="button"
          className="sheet-autofilter-filter-btn"
          aria-label="Open AutoFilter menu"
          title="AutoFilter"
          onMouseDown={(e) => { e.stopPropagation(); }}
          onClick={(e) => { e.stopPropagation(); props.onOpenFilter?.(e.currentTarget); }}
        >
          <Icon name="chevron-down" size={10} />
        </button>
      )}
    </div>
  );
}

function EmbeddedVisualsPanel({
  charts,
  images,
  sheets,
  activeSheetName,
  accent,
  collapsed,
  onToggleCollapsed,
  onHide,
}: {
  charts: EmbeddedChart[];
  images: EmbeddedImage[];
  sheets: SheetState[];
  activeSheetName: string;
  accent: string;
  collapsed: boolean;
  onToggleCollapsed: () => void;
  onHide: () => void;
}) {
  const total = charts.length + images.length;
  const panelRef = useRef<HTMLElement | null>(null);
  const [position, setPosition] = useState<{ left: number; top: number } | null>(null);
  const dragRef = useRef<{ startX: number; startY: number; left: number; top: number } | null>(null);

  const beginDrag = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;
    if ((e.target as HTMLElement).closest("button")) return;
    const el = panelRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    e.preventDefault();
    dragRef.current = { startX: e.clientX, startY: e.clientY, left: rect.left, top: rect.top };
    const onMove = (ev: MouseEvent) => {
      const drag = dragRef.current;
      if (!drag) return;
      const width = panelRef.current?.getBoundingClientRect().width ?? 360;
      const height = panelRef.current?.getBoundingClientRect().height ?? 120;
      const maxLeft = Math.max(8, window.innerWidth - width - 8);
      const maxTop = Math.max(8, window.innerHeight - height - 38);
      setPosition({
        left: Math.max(8, Math.min(maxLeft, drag.left + ev.clientX - drag.startX)),
        top: Math.max(8, Math.min(maxTop, drag.top + ev.clientY - drag.startY)),
      });
    };
    const onUp = () => {
      dragRef.current = null;
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  if (total === 0) return null;
  const style: React.CSSProperties = position
    ? { left: position.left, top: position.top, right: "auto", bottom: "auto" }
    : {};
  return (
    <section
      ref={panelRef}
      className={`embedded-visuals-panel${collapsed ? " is-collapsed" : ""}`}
      aria-label="Embedded charts and images"
      style={style}
    >
      <div className="embedded-visuals-header" onMouseDown={beginDrag} onDoubleClick={onToggleCollapsed} title="Drag to move · double-click to collapse">
        <div style={{ display: "flex", alignItems: "center", gap: 8, minWidth: 0 }}>
          <span className="embedded-visuals-grip" aria-hidden="true">⋮⋮</span>
          <span style={{ fontWeight: 600, fontSize: 12, color: "#323130" }}>Charts &amp; Images</span>
          <span style={{ fontSize: 11, color: "#605e5c" }}>
            {charts.length > 0 ? `${charts.length} chart${charts.length === 1 ? "" : "s"}` : ""}
            {charts.length > 0 && images.length > 0 ? " · " : ""}
            {images.length > 0 ? `${images.length} image${images.length === 1 ? "" : "s"}` : ""}
          </span>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 4, flexShrink: 0 }}>
          <button type="button" className="embedded-visuals-action" onClick={onToggleCollapsed} title={collapsed ? "Expand embedded visuals" : "Collapse embedded visuals"}>
            {collapsed ? "Show" : "Collapse"}
          </button>
          <button type="button" className="embedded-visuals-action" onClick={onHide} title="Hide embedded visuals (View tab or sheet switch shows them again)">
            Hide
          </button>
        </div>
      </div>
      {!collapsed && (
        <div className="embedded-visuals-body">
          {charts.map((chart, i) => {
            const title = chart.title || chart.name || `${chart.chartType || "Chart"} chart`;
            return (
              <div key={`chart-${i}-${chart.name || title}`} className="embedded-visual-card">
                <div className="embedded-visual-card-title">
                  <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={title}>{title}</span>
                  <span className="embedded-visual-badge" style={{ background: accent, color: "#fff" }}>{(chart.chartType || "chart").toString().toUpperCase()}</span>
                </div>
                <EmbeddedChartSvg chart={chart} sheets={sheets} activeSheetName={activeSheetName} />
              </div>
            );
          })}
          {images.map((image, i) => (
            <div key={`image-${i}-${image.name || i}`} className="embedded-visual-card">
              <div className="embedded-visual-card-title">
                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={image.name || `Image ${i + 1}`}>{image.name || `Image ${i + 1}`}</span>
                <span className="embedded-visual-badge" style={{ background: "#605e5c", color: "#fff" }}>IMAGE</span>
              </div>
              <div className="embedded-image-wrap">
                <img src={image.dataUrl} alt={image.name || `Embedded image ${i + 1}`} style={{ maxWidth: "100%", maxHeight: "100%", objectFit: "contain", display: "block" }} />
              </div>
            </div>
          ))}
        </div>
      )}
    </section>
  );
}

function SparklineSvg({ values, type }: { values: number[]; type: "line" | "column" | "winloss" }) {
  if (values.length === 0) return null;
  const width = 100;
  const height = 24;
  const min = Math.min(...values);
  const max = Math.max(...values);
  const range = max - min || 1;
  if (type === "winloss") {
    const maxAbs = Math.max(1, ...values.map((v) => Math.abs(v)));
    const zeroY = height / 2;
    const gap = 1;
    const barW = Math.max(1, (width - gap * (values.length - 1)) / values.length);
    return (
      <svg viewBox={`0 0 ${width} ${height}`} preserveAspectRatio="none" style={{ width: "100%", height: "100%", display: "block" }} role="img" aria-label="Win/loss sparkline">
        <line x1={0} y1={zeroY} x2={width} y2={zeroY} stroke="#c8c6c4" strokeWidth={0.6} />
        {values.map((v, i) => {
          const h = v === 0 ? 0.5 : Math.max(1, (Math.abs(v) / maxAbs) * (height / 2 - 2));
          const x = i * (barW + gap);
          const y = v >= 0 ? zeroY - h : zeroY;
          return <rect key={i} x={x} y={y} width={barW} height={h} fill={v >= 0 ? "#107c41" : "#a4262c"} />;
        })}
      </svg>
    );
  }
  if (type === "column") {
    const gap = 1;
    const barW = Math.max(0.8, (width - gap * (values.length - 1)) / values.length);
    const zeroY = max <= 0 ? 2 : min >= 0 ? height - 2 : ((max / range) * (height - 4) + 2);
    return (
      <svg viewBox={`0 0 ${width} ${height}`} preserveAspectRatio="none" style={{ width: "100%", height: "100%", display: "block" }} role="img" aria-label="Column sparkline">
        <line x1={0} y1={zeroY} x2={width} y2={zeroY} stroke="#d2d0ce" strokeWidth={0.6} />
        {values.map((v, i) => {
          const y = 2 + ((max - v) / range) * (height - 4);
          const h = Math.max(1, Math.abs(y - zeroY));
          const top = v >= 0 ? Math.min(y, zeroY) : zeroY;
          return <rect key={i} x={i * (barW + gap)} y={top} width={barW} height={h} fill="#4472c4" />;
        })}
      </svg>
    );
  }
  const step = values.length > 1 ? width / (values.length - 1) : 0;
  const points = values.map((v, i) => `${values.length > 1 ? i * step : width / 2},${height - 2 - ((v - min) / range) * (height - 4)}`).join(" ");
  return (
    <svg viewBox={`0 0 ${width} ${height}`} preserveAspectRatio="none" style={{ width: "100%", height: "100%", display: "block" }} role="img" aria-label="Line sparkline">
      <polyline points={points} fill="none" stroke="#107c41" strokeWidth={1.6} strokeLinejoin="round" strokeLinecap="round" vectorEffect="non-scaling-stroke" />
    </svg>
  );
}

const COPILOT_STATUS_PHRASES: Array<{ text: string; icon: string; anim: string }> = [
  { text: "Crunching the numbers", icon: "✨", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Bamboozling the numbers", icon: "🔮", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Cracking the formula", icon: "🧪", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Sifting through cells", icon: "⚡", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Connecting the dots", icon: "🧠", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Cooking up an answer", icon: "🫧", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Poking the spreadsheet", icon: "🔎", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Spinning up thoughts", icon: "🌀", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Wrangling the rows", icon: "🤠", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Decoding the grid", icon: "🧩", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Polishing the pixels", icon: "🪄", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Summoning the answer", icon: "🔧", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Tickling the data", icon: "📊", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Juggling the columns", icon: "🧮", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Brewing some logic", icon: "💡", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Chasing the pattern", icon: "🎯", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Untangling the sheet", icon: "🚀", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Wiring the neurons", icon: "🧲", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Dusting off the cells", icon: "🛰️", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Herding the numbers", icon: "🎲", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Shaking the calculator", icon: "🔭", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Reading the tea leaves", icon: "📡", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Consulting the oracle", icon: "🧭", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Stirring the pot", icon: "⚙️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Crunching the bits", icon: "🧬", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Taming the formulas", icon: "🪄", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Peeking at the rows", icon: "💫", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Mapping the maze", icon: "🌟", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Assembling the clues", icon: "🔬", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Sharpening the pencils", icon: "🧰", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Greasing the gears", icon: "📈", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Warming up the brain", icon: "🗂️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Loading the magic", icon: "🧵", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Fiddling with figures", icon: "🪙", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Hunting the answer", icon: "🎨", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Sketching a solution", icon: "🌈", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Piecing it together", icon: "☕", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Scanning the horizon", icon: "🍳", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Massaging the data", icon: "🥣", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Nudging the numbers", icon: "🔩", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Rummaging through rows", icon: "✨", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Whispering to cells", icon: "🔮", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Calibrating the vibes", icon: "🧪", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Brewing an insight", icon: "⚡", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Mining the spreadsheet", icon: "🧠", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Sparking some logic", icon: "🫧", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Weaving the threads", icon: "🔎", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Tuning the engine", icon: "🌀", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Cracking the code", icon: "🤠", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Puzzling it out", icon: "🧩", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Combing the columns", icon: "🪄", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Slicing the data", icon: "🔧", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Dicing the details", icon: "📊", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Percolating", icon: "🧮", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Marinating on it", icon: "💡", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Stewing on this", icon: "🎯", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Simmering nicely", icon: "🚀", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Baking a result", icon: "🧲", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Toasting the bits", icon: "🛰️", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Seasoning the answer", icon: "🎲", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Zooming through rows", icon: "🔭", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Surfing the grid", icon: "📡", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Gliding over cells", icon: "🧭", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Dodging the errors", icon: "⚙️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Leaping to conclusions", icon: "🧬", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Hopping between columns", icon: "🪄", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Sprint planning", icon: "💫", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Drumming up ideas", icon: "🌟", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Strumming the data", icon: "🔬", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Humming along", icon: "🧰", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Nibbling the edges", icon: "📈", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Chomping the numbers", icon: "🗂️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Munching the math", icon: "🧵", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Sipping some logic", icon: "🪙", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Slurping the dataset", icon: "🎨", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Guzzling the details", icon: "🌈", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Digesting the sheet", icon: "☕", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Chewing on it", icon: "🍳", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Tasting the numbers", icon: "🥣", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Sniffing out answers", icon: "🔩", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Detective mode on", icon: "✨", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Magnifying the clues", icon: "🔮", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Inspecting the evidence", icon: "🧪", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Investigating", icon: "⚡", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Interrogating the cells", icon: "🧠", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Cross-examining rows", icon: "🫧", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Following the trail", icon: "🔎", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Tracking the signal", icon: "🌀", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Spotting the pattern", icon: "🤠", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Catching the culprit", icon: "🧩", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Wizarding up", icon: "🪄", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Conjuring results", icon: "🔧", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Enchanting the grid", icon: "📊", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Casting a spell", icon: "🧮", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Mixing a potion", icon: "💡", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Alchemy in progress", icon: "🎯", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Transmuting data", icon: "🚀", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Summoning clarity", icon: "🧲", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Channeling focus", icon: "🛰️", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Manifesting answers", icon: "🎲", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Rocket science-ing", icon: "🔭", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Launching thoughts", icon: "📡", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Orbiting the data", icon: "🧭", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Navigating the grid", icon: "⚙️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Charting a course", icon: "🧬", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Plotting the points", icon: "🪄", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Triangulating", icon: "💫", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Calibrating sensors", icon: "🌟", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Scanning the matrix", icon: "🔬", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Computing vibes", icon: "🧰", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Brainstorming", icon: "📈", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Idea-wrangling", icon: "🗂️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Thought-bubbling", icon: "🧵", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Neuron-firing", icon: "🪙", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Synapse-sparking", icon: "🎨", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Cog-turning", icon: "🌈", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Mind-mapping", icon: "☕", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Logic-looping", icon: "🍳", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Reason-rumbling", icon: "🥣", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Sense-making", icon: "🔩", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Pixel-pushing", icon: "✨", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Bit-bending", icon: "🔮", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Byte-browsing", icon: "🧪", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Data-dancing", icon: "⚡", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Number-nudging", icon: "🧠", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Cell-surfing", icon: "🫧", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Row-rolling", icon: "🔎", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Column-cruising", icon: "🌀", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Grid-grooving", icon: "🤠", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Sheet-shuffling", icon: "🧩", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Fact-finding", icon: "🪄", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Truth-hunting", icon: "🔧", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Answer-seeking", icon: "📊", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Clue-collecting", icon: "🧮", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Info-gathering", icon: "💡", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Detail-digging", icon: "🎯", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Evidence-extracting", icon: "🚀", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Insight-incubating", icon: "🧲", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Wisdom-whittling", icon: "🛰️", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Knowledge-knitting", icon: "🎲", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Sprinkling magic", icon: "🔭", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Adding some sparkle", icon: "📡", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Buffing the answer", icon: "🧭", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Shining things up", icon: "⚙️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Ironing out wrinkles", icon: "🧬", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Smoothing the edges", icon: "🪄", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Tightening the bolts", icon: "💫", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Clicking into place", icon: "🌟", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Locking it in", icon: "🔬", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Nailing it down", icon: "🧰", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Double-checking", icon: "📈", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Triple-checking", icon: "🗂️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Sanity-checking", icon: "🧵", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Reality-checking", icon: "🪙", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Vibe-checking", icon: "🎨", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Cross-referencing", icon: "🌈", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Dotting the i's", icon: "☕", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Crossing the t's", icon: "🍳", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Reading the fine print", icon: "🥣", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Squinting at cells", icon: "🔩", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Doing the math", icon: "✨", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Carrying the one", icon: "🔮", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Balancing the books", icon: "🧪", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Totaling things up", icon: "⚡", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Crunching totals", icon: "🧠", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Adding it up", icon: "🫧", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Running the numbers", icon: "🔎", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Figuring it out", icon: "🌀", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Solving the puzzle", icon: "🤠", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Working it out", icon: "🧩", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Putting on glasses", icon: "🪄", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Rolling up sleeves", icon: "🔧", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Cracking knuckles", icon: "📊", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Taking a deep breath", icon: "🧮", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Focusing the lens", icon: "💡", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Tuning in", icon: "🎯", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Locking on target", icon: "🚀", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Getting in the zone", icon: "🧲", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Finding the groove", icon: "🛰️", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Hitting stride", icon: "🎲", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Unpacking the question", icon: "🔭", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Untying the knots", icon: "📡", anim: "copilot-pop 0.6s ease-out infinite" },
  { text: "Unraveling the mystery", icon: "🧭", anim: "copilot-float 1.1s ease-in-out infinite" },
  { text: "Unfolding the answer", icon: "⚙️", anim: "copilot-spark 1s ease-in-out infinite" },
  { text: "Unboxing insights", icon: "🧬", anim: "copilot-spark 0.9s ease-in-out infinite" },
  { text: "Peeling the layers", icon: "🪄", anim: "copilot-pop 0.7s ease-out infinite" },
  { text: "Digging deeper", icon: "💫", anim: "copilot-wiggle 0.8s ease-in-out infinite" },
  { text: "Drilling down", icon: "🌟", anim: "copilot-float 1.2s ease-in-out infinite" },
  { text: "Getting to the bottom", icon: "🔬", anim: "copilot-spin 1.4s linear infinite" },
  { text: "Zeroing in", icon: "🧰", anim: "copilot-pop 0.6s ease-out infinite" }
];

export default function App() {
  const [filePath, setFilePath] = useState<string>(DEFAULT_DATASET_PATH);
  const [datasetInfo, setDatasetInfo] = useState<DatasetSchemaInfo | null>(null);
  const makeInitialData = () => {
    const cols = Array.from({ length: 12 }, (_, i) => ({ name: colIndexToLetter(i) }));
    const rows = Array.from({ length: 60 }, () => Array.from({ length: 12 }, () => ""));
    return { columns: cols, rows, total_rows: 60, elapsed_ms: 0 } as unknown;
  };
  const [limit, setLimit] = useState<number>(100);
  const [status, setStatus] = useState<string>("New blank workbook — edit cells, or open a spreadsheet/dataset");
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState<boolean>(false);
  const [gridLoading, setGridLoading] = useState<boolean>(false);
  const [chatBusy, setChatBusy] = useState<boolean>(false);
  const [copilotStatusIdx, setCopilotStatusIdx] = useState<number>(0);

  useEffect(() => {
    if (!chatBusy) return;
    // Pick one playful status per prompt/response cycle.
    setCopilotStatusIdx(Math.floor(Math.random() * COPILOT_STATUS_PHRASES.length));
  }, [chatBusy]);

  const [sheets, setSheets] = useState<SheetState[]>([
    { name: "Sheet1", sql: SQL_PRESETS[0].sql, sort: null, offset: 0, edits: {}, spillSources: {}, styles: {}, formulas: {}, colWidths: {}, rowHeights: {}, hiddenCols: [], hiddenRows: [], validations: {}, notes: {}, cfRules: [], merges: [], freezeCols: 0, freezeRows: 0, rowAligned: true, charts: [], images: [], tables: [], pivotTables: [], sparklines: [], slicers: [], timelines: [], textBoxes: [], shapes: [], checkboxes: [], formControls: [], symbols: [], drawings: [], data: makeInitialData() },
  ]);
  const [activeSheetIdx, setActiveSheetIdx] = useState<number>(0);
  const activeSheet = sheets[activeSheetIdx] ?? sheets[0];
  const freezeCols = activeSheet.freezeCols || 0;
  const freezeRows = activeSheet.freezeRows || 0;
  const pageSetup = normalizePageSetup(activeSheet.pageSetup);
  const [gridEpoch, setGridEpoch] = useState(0);
  const freezeRowMetaRef = useRef({ freezeRows, hiddenRows: activeSheet.hiddenRows || [], rowHeights: activeSheet.rowHeights || {} });
  freezeRowMetaRef.current = { freezeRows, hiddenRows: activeSheet.hiddenRows || [], rowHeights: activeSheet.rowHeights || {} };
  const rowAutoHeightCtxRef = useRef<any>(null);
  const rowAutoHeightCacheRef = useRef<{ deps: unknown[]; map: Map<number, number> }>({ deps: [], map: new Map() });
  const rawResult = activeSheet.data;
  function setRawResult(data: unknown) {
    const idx0 = activeSheetIdxRef.current;
    setSheets((prev) => prev.map((s, idx) => (idx === idx0 ? { ...s, data } : s)));
  }

  const [history, setHistory] = useState<HistorySnapshot[]>([]);
  const [future, setFuture] = useState<HistorySnapshot[]>([]);

  const [showFindReplace, setShowFindReplace] = useState<boolean>(false);
  const [findText, setFindText] = useState<string>("");
  const [replaceText, setReplaceText] = useState<string>("");

  const [cfEnabled, setCfEnabled] = useState<boolean>(false);
  const [cfThreshold, setCfThreshold] = useState<number>(400);

  const [activeTab, setActiveTab] = useState<RibbonTab>("Home");
  const [themeName, setThemeName] = useState<ThemeName>("green");
  const t = THEMES[themeName];
  const ribbonVars = {
    "--ribbon-accent": t.accent,
    "--ribbon-accent-dark": t.accentDark,
    "--ribbon-accent-soft": t.accentSoft,
    "--ribbon-accent-text": t.accentText,
  } as React.CSSProperties;
  const activeBtnStyle: React.CSSProperties = { ...ribbonBtnStyle, background: t.accentSoft, borderColor: t.accent, color: t.accentText, fontWeight: 600 };
  const [appMode, setAppMode] = useState<AppMode>("workbook");
  const [workbookPath, setWorkbookPath] = useState<string | null>(null);
  const [workbookDirty, setWorkbookDirty] = useState<boolean>(false);
  const [recentFiles, setRecentFiles] = useState<RecentFileEntry[]>(() => loadRecentFiles());
  const [fileSection, setFileSection] = useState<"home" | "new" | "open" | "info" | "share" | "export" | "account" | "options">("home");
  const [fileListTab, setFileListTab] = useState<"recent" | "favorites" | "shared">("recent");
  const [fileSearchQuery, setFileSearchQuery] = useState<string>("");
  const [userProfile, setUserProfile] = useState<LocalProfile>(() => loadProfile());
  const [autoSaveEnabled, setAutoSaveEnabled] = useState<boolean>(() => {
    try { return parseAutoSave(localStorage.getItem(AUTOSAVE_STORAGE_KEY)); } catch { return false; }
  });
  const [defaultSaveFormat, setDefaultSaveFormat] = useState<DefaultSaveFormat>(() => loadAppSettings().defaultSaveFormat);
  const [sensitivityState, setSensitivityState] = useState<SensitivityState>(() => {
    try { return parseSensitivity(localStorage.getItem(SENSITIVITY_STORAGE_KEY)); } catch { return { level: "Internal", note: "" }; }
  });
  const [currentFileMeta, setCurrentFileMeta] = useState<FileMetadata | null>(null);
  const [recoveryInfo, setRecoveryInfo] = useState<{ savedAt: number; sheetCount: number; workbookPath: string | null } | null>(null);
  const [zoom, setZoom] = useState<number>(() => loadAppSettings().zoom);

  function pushRecentFile(p: string) {
    if (!p) return;
    setRecentFiles((prev) => {
      const next = addRecentFile(prev, p, Date.now());
      saveRecentFiles(next);
      return next;
    });
  }

  function updateRecentFiles(next: RecentFileEntry[]) {
    setRecentFiles(next);
    saveRecentFiles(next);
  }

  function openRecentEntry(entry: RecentFileEntry) {
    if (!confirmDiscardChanges()) return;
    const lower = entry.path.toLowerCase();
    setFilePath(entry.path);
    setActiveTab("Home");
    void (async () => {
      setBusy(true); setGridLoading(true);
      try {
        if (lower.endsWith(".csv") || lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls") || lower.endsWith(".ods")) {
          await openSpreadsheetPath(entry.path);
        } else {
          await applyOpenedDataset(entry.path);
        }
      } catch (err) {
        setError(String(err));
        setStatus("Failed to open file");
      } finally {
        setBusy(false);
        setGridLoading(false);
      }
    })();
  }

  function persistAppSettingPatch(patch: Parameters<typeof saveAppSettings>[0]) {
    saveAppSettings(patch);
  }

  async function onExportPdf() {
    try {
      const norm = normalizeResult(rawResult);
      const maxRows = Math.min(norm.rows.length || 40, 200);
      const maxCols = Math.min(norm.columns.length || 12, 26);
      const values: Record<string, string> = {};
      for (let r = 0; r < maxRows; r++) {
        for (let c = 0; c < maxCols; c++) {
          const k = `${r}_${c}`;
          const raw = k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[r]?.[c];
          if (raw !== null && raw !== undefined && String(raw) !== "") {
            values[k] = formatCellValue(raw, activeSheet.styles[k]);
          }
        }
      }
      const pdf = buildWorksheetPdf({
        rowIndices: Array.from({ length: maxRows }, (_, i) => i),
        colIndices: Array.from({ length: maxCols }, (_, i) => i),
        values,
        styles: activeSheet.styles,
        merges: activeSheet.merges,
        pageSetup: {
          orientation: pageSetup.orientation,
          paper: pageSetup.paper,
          margins: pageSetup.margins,
          header: pageSetup.header,
          footer: pageSetup.footer,
          printGridlines: pageSetup.printGridlines,
          printHeadings: pageSetup.printHeadings,
          repeatHeaderRow: pageSetup.repeatHeaderRow,
          printArea: pageSetup.printArea,
          scale: pageSetup.scale,
        },
      });
      const outPath = await save({
        defaultPath: `${fileName.replace(/\.[^.]+$/, "") || "workbook"}.pdf`,
        filters: [{ name: "PDF Document", extensions: ["pdf"] }],
      });
      if (!outPath) return;
      await invoke("save_pdf_export", { path: outPath, pdf });
      setStatus(`Saved PDF to ${outPath}`);
    } catch (err) {
      setError(String(err));
      setStatus("Failed to export PDF");
    }
  }

  async function saveRecoveryDraftNow() {
    try {
      const draft = buildRecoveryDraft({
        sheets,
        activeSheetIdx,
        workbookPath,
        namedRanges,
      });
      await invoke("save_recovery_draft", { draft: serializeRecoveryDraft(draft) });
      setRecoveryInfo({ savedAt: draft.savedAt, sheetCount: draft.sheets.length, workbookPath: draft.workbookPath });
      setStatus(`Saved recovery draft (${formatRecoveryTime(draft.savedAt)})`);
    } catch (err) {
      setStatus(`Could not save recovery draft: ${String(err)}`);
    }
  }

  async function checkAndRecoverDraft(restore: boolean) {
    try {
      const raw = await invoke<string | null>("load_recovery_draft");
      const draft = parseRecoveryDraft<SheetState>(raw);
      if (!draft) {
        setRecoveryInfo(null);
        setStatus("No unsaved recovery drafts found");
        return;
      }
      setRecoveryInfo({ savedAt: draft.savedAt, sheetCount: draft.sheets.length, workbookPath: draft.workbookPath });
      if (!restore) {
        setStatus(`Found recovery draft from ${formatRecoveryTime(draft.savedAt)} (${draft.sheets.length} sheet(s))`);
        return;
      }
      if (!window.confirm(`Restore unsaved draft from ${formatRecoveryTime(draft.savedAt)} (${draft.sheets.length} sheet(s))?`)) return;
      setSheets(draft.sheets);
      setActiveSheetIdx(draft.activeSheetIdx);
      activeSheetIdxRef.current = draft.activeSheetIdx;
      setNamedRanges(draft.namedRanges || []);
      setWorkbookPath(draft.workbookPath);
      setWorkbookDirty(true);
      setAppMode("workbook");
      setActiveTab("Home");
      setStatus(`Restored recovery draft from ${formatRecoveryTime(draft.savedAt)}`);
    } catch (err) {
      setStatus(`Could not load recovery draft: ${String(err)}`);
    }
  }

  async function clearRecoveryDraftNow() {
    try {
      await invoke("clear_recovery_draft");
      setRecoveryInfo(null);
      setStatus("Cleared recovery draft");
    } catch (err) {
      setStatus(`Could not clear recovery draft: ${String(err)}`);
    }
  }

  async function refreshCurrentFileInfo() {
    const target = appMode === "workbook" ? workbookPath : filePath;
    if (!target) {
      setCurrentFileMeta(null);
      return;
    }
    try {
      const meta = normalizeFileMetadata(await invoke("inspect_file", { path: target }));
      setCurrentFileMeta(meta);
    } catch {
      setCurrentFileMeta(null);
    }
  }
  function confirmDiscardChanges(): boolean {
    if (!workbookDirty) return true;
    return window.confirm("You have unsaved workbook changes. Continue and discard them?");
  }
  const [activeCellPos, setActiveCellPos] = useState<{ row: number; col: number }>({ row: 0, col: 0 });
  const [activeCellRef, setActiveCellRef] = useState<string>("A1");
  const [activeCellPreview, setActiveCellPreview] = useState<string>("");
  const [cellInput, setCellInput] = useState<string>("");
  const [formulaFocused, setFormulaFocused] = useState<boolean>(false);
  const [formulaResult, setFormulaResult] = useState<string | null>(null);
  const [functionSuggestions, setFunctionSuggestions] = useState<FormulaFunctionInfo[]>([]);
  const [suggestionIdx, setSuggestionIdx] = useState<number>(0);
  const [showFunctionSuggestions, setShowFunctionSuggestions] = useState<boolean>(false);
  const suggestionCtxRef = useRef<FormulaTokenContext | null>(null);
  const lastSuggestionQueryRef = useRef<string>("");
  const formulaInputRef = useRef<HTMLInputElement | null>(null);
  const [quickFilter, setQuickFilter] = useState<string>("");
  const [showSchemaBar, setShowSchemaBar] = useState<boolean>(false);
  const [showLetters, setShowLetters] = useState<boolean>(true);
  const [showGridlines, setShowGridlines] = useState<boolean>(true);
  const [showChart, setShowChart] = useState<boolean>(false);
  const [showFormulas, setShowFormulas] = useState<boolean>(false);
  const [showEmbeddedVisuals, setShowEmbeddedVisuals] = useState<boolean>(true);
  const [embeddedVisualsCollapsed, setEmbeddedVisualsCollapsed] = useState<boolean>(true);
  const [autoFilterEnabled, setAutoFilterEnabled] = useState<boolean>(false);
  const [autoFilterModel, setAutoFilterModel] = useState<Record<number, string[]>>({});
  const [autoFilterPopover, setAutoFilterPopover] = useState<{ col: number; left: number; top: number; draft: string[]; search: string; allValues: string[] } | null>(null);
  const [tabTooltip, setTabTooltip] = useState<{ left: number; top: number; text: string } | null>(null);
  const [formatPainter, setFormatPainter] = useState<CellStyleMeta | null>(null);
  const [selectionRange, setSelectionRange] = useState<{ r1: number; c1: number; r2: number; c2: number } | null>(null);
  const [selectionKind, setSelectionKind] = useState<"cells" | "columns" | "rows" | "all">("cells");
  const [anchorCell, setAnchorCell] = useState<{ row: number; col: number } | null>(null);
  const ctrlAArmedRef = useRef<{ sheetIdx: number; rectKey: string } | null>(null);
  const headerSelectionDragRef = useRef<{ kind: "columns" | "rows"; anchor: number } | null>(null);
  const [bandedRows, setBandedRows] = useState<boolean>(false);

  const [copilotOpen, setCopilotOpen] = useState<boolean>(() => {
    if (typeof window === "undefined") return true;
    return window.innerWidth >= 1050;
  });
  const [ollamaModel, setOllamaModel] = useState<string>("qwen2.5-coder:7b");
  const [aiInput, setAiInput] = useState<string>("");
  const [chat, setChat] = useState<ChatMessage[]>([
    { id: 0, role: "assistant", text: "Hi! Ask me anything about your sheet." },
  ]);
  const msgIdRef = useRef(1);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; row: number; col: number; kind: "cell" | "row" } | null>(null);
  const [namedRanges, setNamedRanges] = useState<NamedRange[]>([]);
  const [showNameManager, setShowNameManager] = useState<boolean>(false);
  const [showCfManager, setShowCfManager] = useState<boolean>(false);
  const [chartType, setChartType] = useState<ChartType>("column");
  const [showCommentsPane, setShowCommentsPane] = useState<boolean>(false);
  const [showFunctionPicker, setShowFunctionPicker] = useState<boolean>(false);
  const [fnPickerSearch, setFnPickerSearch] = useState<string>("");
  const [fnPickerCategory, setFnPickerCategory] = useState<string>("All");
  const [showCellStylesGallery, setShowCellStylesGallery] = useState<boolean>(false);
  const [showTableStylesGallery, setShowTableStylesGallery] = useState<boolean>(false);
  const [tableStyleHasHeader, setTableStyleHasHeader] = useState<boolean>(true);
  const [showMultiSortDialog, setShowMultiSortDialog] = useState<boolean>(false);
  const [multiSortHasHeader, setMultiSortHasHeader] = useState<boolean>(true);
  const [multiSortLevels, setMultiSortLevels] = useState<SortLevel[]>([
    { col: 0, direction: "ASC" },
    { col: 1, direction: "ASC" },
    { col: 2, direction: "ASC" },
  ]);
  const [multiSortEnabled, setMultiSortEnabled] = useState<boolean[]>([true, false, false]);
  const [showGoalSeekDialog, setShowGoalSeekDialog] = useState<boolean>(false);
  const [goalSeekSetRef, setGoalSeekSetRef] = useState<string>("");
  const [goalSeekTarget, setGoalSeekTarget] = useState<string>("0");
  const [goalSeekChangingRef, setGoalSeekChangingRef] = useState<string>("");
  const [sheetTabMenu, setSheetTabMenu] = useState<{ x: number; y: number; idx: number } | null>(null);
  const [openRibbonMenu, setOpenRibbonMenu] = useState<null | "paste" | "borders" | "cells" | "autosum" | "clear" | "fill" | "case">(null);
  const [errorCheckIndex, setErrorCheckIndex] = useState<number>(0);
  /* ---------- Insert feature state ---------- */
  const [showPivotDialog, setShowPivotDialog] = useState<boolean>(false);
  const [pivotDraft, setPivotDraft] = useState<{ sourceRef: string; locationRef: string; rows: string[]; columns: string[]; values: string[]; filters: string[] }>({
    sourceRef: "", locationRef: "", rows: [], columns: [], values: [], filters: [],
  });
  const [showRecommendedPivotDialog, setShowRecommendedPivotDialog] = useState<boolean>(false);
  const [showPivotChartDialog, setShowPivotChartDialog] = useState<boolean>(false);
  const [pivotChartDraft, setPivotChartDraft] = useState<{ sourceRef: string; chartType: string; locationRef: string }>({ sourceRef: "", chartType: "column", locationRef: "" });
  const [showChartInsertDialog, setShowChartInsertDialog] = useState<boolean>(false);
  const [chartInsertType, setChartInsertType] = useState<string>("column");
  const [showSparklineDialog, setShowSparklineDialog] = useState<boolean>(false);
  const [sparklineDraft, setSparklineDraft] = useState<{ type: "line" | "column" | "winloss"; dataRef: string; locationRef: string }>({ type: "line", dataRef: "", locationRef: "" });
  const [showTextBoxDialog, setShowTextBoxDialog] = useState<boolean>(false);
  const [textBoxDraft, setTextBoxDraft] = useState<{ text: string; style: Partial<CellStyleMeta> }>({ text: "", style: {} });
  const [showSymbolDialog, setShowSymbolDialog] = useState<boolean>(false);
  const [showSlicerDialog, setShowSlicerDialog] = useState<boolean>(false);
  const [slicerDraft, setSlicerDraft] = useState<{ source: string; field: string; items: string[] }>({ source: "", field: "", items: [] });
  const [showTimelineDialog, setShowTimelineDialog] = useState<boolean>(false);
  const [timelineDraft, setTimelineDraft] = useState<{ source: string; field: string }>({ source: "", field: "" });
  const [showCheckboxDialog, setShowCheckboxDialog] = useState<boolean>(false);
  const [checkboxDraft, setCheckboxDraft] = useState<{ checked: boolean; label: string }>({ checked: false, label: "" });
  const [showFormsDialog, setShowFormsDialog] = useState<boolean>(false);
  const [showShapeDialog, setShowShapeDialog] = useState<boolean>(false);
  /* ---------- Draw / ink state ---------- */
  const [showDrawingCanvas, setShowDrawingCanvas] = useState<boolean>(false);
  const [drawingTool, setDrawingTool] = useState<"pen" | "highlighter" | "eraser">("pen");
  const [drawingColor, setDrawingColor] = useState<string>("#107c41");
  const [drawingWidth, setDrawingWidth] = useState<number>(3);
  const [drawingPoints, setDrawingPoints] = useState<Array<{ x: number; y: number }>>([]);
  const [drawingInProgress, setDrawingInProgress] = useState<boolean>(false);
  const [replayProgress, setReplayProgress] = useState<number | null>(null);
  const [showInkHelp, setShowInkHelp] = useState<boolean>(false);
  const [inkMathOpen, setInkMathOpen] = useState<boolean>(false);
  const [inkMathText, setInkMathText] = useState<string>("");
  const [formValues, setFormValues] = useState<Record<string, string>>({});
  const [formClicks, setFormClicks] = useState<Record<string, number>>({});
  const [overlayTick, setOverlayTick] = useState<number>(0);
  const imageInputRef = useRef<HTMLInputElement | null>(null);
  const drawingCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const drawingPointsRef = useRef<Array<{ x: number; y: number }>>([]);
  const [printPreviewOpen, setPrintPreviewOpen] = useState<boolean>(false);
  const [showFormatCells, setShowFormatCells] = useState<boolean>(false);
  const [formatCategory, setFormatCategory] = useState<"number" | "font" | "alignment" | "fill" | "border">("number");
  const [formatDraft, setFormatDraft] = useState<Partial<CellStyleMeta>>({});
  const [customFormatInput, setCustomFormatInput] = useState<string>("");
  const [nameBoxValue, setNameBoxValue] = useState<string>("A1");
  const [nameBoxOpen, setNameBoxOpen] = useState<boolean>(false);
  const [newRangeName, setNewRangeName] = useState<string>("");
  const [newRangeRef, setNewRangeRef] = useState<string>("");
  const [cfDraft, setCfDraft] = useState<{ op: CfRuleOp; value: string; value2: string; scope: string; bg: string; color: string; bold: boolean; italic: boolean }>({
    op: "gt", value: "0", value2: "100", scope: "", bg: "#fff2cc", color: "#7a5a00", bold: false, italic: false,
  });
  const [fillHandlePos, setFillHandlePos] = useState<{ left: number; top: number } | null>(null);
  const [fillDrag, setFillDrag] = useState<{ targetRow: number; targetCol: number; preview: { r1: number; c1: number; r2: number; c2: number }; box: { left: number; top: number; width: number; height: number } | null } | null>(null);
  const gridWrapRef = useRef<HTMLDivElement | null>(null);
  const gridApiRef = useRef<any>(null);
  const clipboardRef = useRef<InternalClipboard | null>(null);
  const activeSheetIdxRef = useRef(activeSheetIdx);
  activeSheetIdxRef.current = activeSheetIdx;
  const sheetsRef = useRef(sheets);
  sheetsRef.current = sheets;
  const namedRangesRef = useRef(namedRanges);
  namedRangesRef.current = namedRanges;
  const historyRef = useRef(history);
  historyRef.current = history;
  const futureRef = useRef(future);
  futureRef.current = future;
  const loadSessionRef = useRef(0);
  const sheetLoadPromisesRef = useRef<Map<string, Promise<SheetState | null>>>(new Map());
  const sheetTabsRef = useRef<HTMLDivElement | null>(null);
  const [sheetTabScroll, setSheetTabScroll] = useState({ left: false, right: false });
  const activeCellPosRef = useRef(activeCellPos);
  activeCellPosRef.current = activeCellPos;
  const inlineDraftRef = useRef<{ row: number; col: number; value: string } | null>(null);
  const endModeRef = useRef(false);
  const endModeTimerRef = useRef<number | null>(null);
  const skipFormulaEnterRef = useRef(false);
  const shortcutHandlerRef = useRef<(e: globalThis.KeyboardEvent) => void>(() => {});

  useEffect(() => {
    if (!showDrawingCanvas) return;
    const canvas = drawingCanvasRef.current;
    const ctx = canvas?.getContext("2d");
    if (!canvas || !ctx) return;
    const W = canvas.width;
    const H = canvas.height;
    ctx.clearRect(0, 0, W, H);
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, W, H);
    const norm = (p: { x: number; y: number }) => {
      const legacy = Math.abs(p.x) > 1.5 || Math.abs(p.y) > 1.5;
      return {
        x: Math.min(1, Math.max(0, legacy ? p.x / 700 : p.x)),
        y: Math.min(1, Math.max(0, legacy ? p.y / 400 : p.y)),
      };
    };
    const drawPath = (pts: Array<{ x: number; y: number }>, tool: string, color: string, width: number, alpha: number) => {
      if (pts.length === 0) return;
      ctx.save();
      ctx.beginPath();
      ctx.lineJoin = "round";
      ctx.lineCap = "round";
      ctx.globalAlpha = alpha;
      ctx.strokeStyle = color;
      ctx.lineWidth = tool === "highlighter" ? width * 3.2 : width * 1.5;
      pts.forEach((raw, i) => {
        const p = norm(raw);
        const x = p.x * W;
        const y = p.y * H;
        if (i === 0) ctx.moveTo(x, y);
        else ctx.lineTo(x, y);
      });
      if (pts.length === 1) {
        const only = norm(pts[0]);
        ctx.lineTo(only.x * W + 0.01, only.y * H + 0.01);
      }
      ctx.stroke();
      ctx.restore();
    };
    const strokes = (activeSheet.drawings || []).filter((d) => d.sheetIdx === activeSheetIdx && d.tool !== "eraser");
    const total = strokes.length;
    const budget = replayProgress === null ? Number.POSITIVE_INFINITY : replayProgress * total;
    for (let i = 0; i < total; i++) {
      const fraction = budget - i;
      if (fraction <= 0) break;
      const stroke = strokes[i];
      const take = Math.max(1, Math.ceil(stroke.points.length * Math.min(1, fraction)));
      drawPath(stroke.points.slice(0, take), stroke.tool, stroke.color, stroke.width, stroke.tool === "highlighter" ? 0.35 : 1);
    }
    if (drawingInProgress && drawingPoints.length > 0) {
      if (drawingTool === "eraser") {
        ctx.save();
        ctx.setLineDash([8, 6]);
        drawPath(drawingPoints, "pen", "#888888", drawingWidth, 0.65);
        ctx.restore();
      } else {
        drawPath(drawingPoints, drawingTool, drawingColor, drawingWidth, drawingTool === "highlighter" ? 0.35 : 1);
      }
    }
  }, [showDrawingCanvas, activeSheet.drawings, activeSheetIdx, drawingPoints, drawingInProgress, drawingColor, drawingWidth, drawingTool, replayProgress]);

  useEffect(() => {
    if (!showDrawingCanvas || replayProgress === null) return;
    const id = window.setInterval(() => {
      setReplayProgress((p) => {
        if (p === null) return null;
        const next = p + 0.04;
        return next >= 1 ? null : next;
      });
    }, 80);
    return () => window.clearInterval(id);
  }, [showDrawingCanvas, replayProgress === null]);

  function autoFitRowHeightAt(rowIdx: number) {
    if (rowIdx < 0 || rowIdx >= rows.length) return;
    const font = `400 12px ${SHEET_FONT_FAMILY}`;
    let maxLines = 1;
    for (let c = 0; c < columns.length; c++) {
      const key = `${rowIdx}_${c}`;
      const meta = activeSheet.styles[key];
      const raw = key in activeSheet.edits ? activeSheet.edits[key] : rows[rowIdx]?.[c];
      if (raw === null || raw === undefined || raw === "") continue;
      if (!meta?.wrap) continue;
      const text = (activeSheet.formulas || {})[key] || formatCellValue(raw, meta);
      const colName = columns[c]?.name || `c_${c}`;
      const width = Number(activeSheet.colWidths?.[colName]) > 0 ? Number(activeSheet.colWidths[colName]) : 100;
      const lines = wrappedTextLineCount(String(text), Math.max(8, width - SHEET_CELL_HORIZONTAL_PADDING * 2 - 2), font);
      if (lines > maxLines) maxLines = lines;
    }
    const nextHeight = Math.max(24, Math.ceil(maxLines * 14.4 + 4));
    if (Math.round(nextHeight) === Math.round((activeSheet.rowHeights?.[rowIdx] ?? 24))) return;
    pushHistory();
    updateActiveSheet({ rowHeights: { ...(activeSheet.rowHeights || {}), [rowIdx]: nextHeight } });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Row ${rowIdx + activeSheet.offset + 1} auto-fit height: ${nextHeight}px`);
  }

  function handleGridDoubleClick(e: React.MouseEvent<HTMLDivElement>) {
    if (appMode !== "workbook") return;
    const target = e.target as HTMLElement | null;
    if (!target) return;
    // Column header resize handles are handled by AG Grid's own double-click auto-size.
    if (target.closest(".ag-header")) return;
    const rowEl = target.closest(".ag-row[row-index]") as HTMLElement | null;
    if (!rowEl) return;
    const rect = rowEl.getBoundingClientRect();
    if (e.clientY < rect.bottom - 6) return;
    const displayedIdx = Number(rowEl.getAttribute("row-index"));
    if (!Number.isFinite(displayedIdx)) return;
    const node = gridApiRef.current?.getDisplayedRowAtIndex?.(displayedIdx);
    const rowIdx = node ? gridRowIndex(node) : displayedIdx;
    if (rowIdx == null) return;
    e.preventDefault();
    e.stopPropagation();
    autoFitRowHeightAt(rowIdx);
  }

  async function loadSheetAtIndex(targetPath: string, idx: number, session: number): Promise<SheetState | null> {
    if (loadSessionRef.current !== session) return null;
    const key = `${session}:${idx}`;
    const inflight = sheetLoadPromisesRef.current.get(key);
    if (inflight) return inflight;
    const current = sheetsRef.current[idx];
    if (current?.loaded) return current;
    if (!targetPath) return null;
    setSheets((prev) => prev.map((s, i) => (i === idx ? { ...s, loading: true, loadError: undefined } : s)));
    const promise = (async (): Promise<SheetState | null> => {
      try {
        const data = await invoke<WorkbookSheetData>("read_workbook_sheet", { path: targetPath, index: idx });
        if (loadSessionRef.current !== session) return null;
        const mapped = mapWorkbookSheetToState(data);
        const latestName = sheetsRef.current[idx]?.name;
        if (latestName) mapped.name = latestName;
        setSheets((prev) => {
          if (loadSessionRef.current !== session || prev.length <= idx) return prev;
          const next = prev.map((s, i) => (i === idx ? { ...mapped, name: prev[idx]?.name || mapped.name, loaded: true, loading: false, loadError: undefined } : s));
          return recomputeLoadedWorkbookSheets(next, namedRangesRef.current);
        });
        if (activeSheetIdxRef.current === idx) {
          const pos = activeCellPosRef.current;
          const key = `${pos.row}_${pos.col}`;
          const norm = normalizeResult(mapped.data);
          const val = key in mapped.edits ? mapped.edits[key] : norm.rows[pos.row]?.[pos.col];
          const formula = (mapped.formulas || {})[key];
          const meta = mapped.styles?.[key];
          setCellInput(formula ? formula : (val === null || val === undefined ? "" : String(val)));
          setActiveCellPreview(formula ? formula : formatCellValue(val, meta));
          if (formula) setFormulaResult(`${formula}  ->  ${formatCellValue(val, meta)}`);
        }
        return mapped;
      } catch (err) {
        if (loadSessionRef.current === session) {
          setSheets((prev) => prev.map((s, i) => (i === idx ? { ...s, loading: false, loadError: String(err) } : s)));
          setError(`Failed to load sheet "${sheetsRef.current[idx]?.name ?? idx}": ${String(err)}`);
        }
        return null;
      } finally {
        sheetLoadPromisesRef.current.delete(key);
      }
    })();
    sheetLoadPromisesRef.current.set(key, promise);
    return promise;
  }

  async function ensureAllSheetsLoaded(): Promise<SheetState[]> {
    if (appMode !== "workbook" || !workbookPath) return sheetsRef.current;
    const session = loadSessionRef.current;
    const finalSheets = sheetsRef.current.slice();
    const pending: Array<Promise<void>> = [];
    for (let i = 0; i < finalSheets.length; i++) {
      if (finalSheets[i]?.loaded === false) {
        const key = `${session}:${i}`;
        const promise = sheetLoadPromisesRef.current.get(key) ?? loadSheetAtIndex(workbookPath, i, session);
        if (promise) {
          pending.push(promise.then((mapped) => { if (mapped) finalSheets[i] = mapped; }));
        }
      }
    }
    if (pending.length > 0) {
      setStatus(`Loading all sheets before saving (${pending.length} remaining)...`);
      await Promise.all(pending);
    }
    if (finalSheets.some((s) => s.loaded === false)) {
      throw new Error("Some sheets could not be loaded, so the workbook was not saved.");
    }
    return recomputeLoadedWorkbookSheets(finalSheets, namedRangesRef.current);
  }

  function selectSheet(idx: number) {
    if (idx < 0 || idx >= sheetsRef.current.length) return;
    setActiveSheetIdx(idx);
    activeSheetIdxRef.current = idx;
    setContextMenu(null);
    setFormatPainter(null);
    setFillHandlePos(null);
    setFillDrag(null);
    setSelectionRange(null);
    setSelectionKind("cells");
    setCtrlAArmed(null);
    setAnchorCell({ row: 0, col: 0 });
    setActiveCellPos({ row: 0, col: 0 });
    setActiveCellRef("A1");
    setFormulaResult(null);
    const target = sheetsRef.current[idx];
    if (target && target.loaded !== false) {
      const norm = normalizeResult(target.data);
      const key = "0_0";
      const val = key in target.edits ? target.edits[key] : norm.rows[0]?.[0];
      const formula = (target.formulas || {})[key];
      const meta = target.styles?.[key];
      setCellInput(formula ? formula : (val === null || val === undefined ? "" : String(val)));
      setActiveCellPreview(formula ? formula : formatCellValue(val, meta));
      if (formula) setFormulaResult(`${formula}  ->  ${formatCellValue(val, meta)}`);
    } else {
      setCellInput("");
      setActiveCellPreview("");
    }
    if (appMode === "workbook" && workbookPath && target?.loaded === false) {
      void loadSheetAtIndex(workbookPath, idx, loadSessionRef.current);
    }
  }

  function updateActiveSheet(patch: Partial<SheetState>) {
    const idx0 = activeSheetIdxRef.current;
    setSheets((prev) => {
      const updated = prev.map((s, idx) => (idx === idx0 ? { ...s, ...patch } : s));
      return "edits" in patch || "formulas" in patch ? recomputeWorkbookFormulas(updated, namedRanges) : updated;
    });
  }

  function syncCellBarFromPatch(patch: Partial<SheetState>, row: number, col: number) {
    const patchedSheets = sheets.map((sheet, idx) => (idx === activeSheetIdx ? { ...sheet, ...patch } : sheet));
    const recomputed = recomputeWorkbookFormulas(patchedSheets, namedRanges);
    const sheet = recomputed[activeSheetIdx] ?? { ...activeSheet, ...patch };
    const key = `${row}_${col}`;
    const formula = (sheet.formulas || {})[key];
    const norm = normalizeResult(sheet.data);
    const raw = key in sheet.edits ? sheet.edits[key] : norm.rows[row]?.[col];
    const meta = sheet.styles[key];
    setCellInput(formula ? formula : (raw === null || raw === undefined ? "" : String(raw)));
    setActiveCellPreview(formula ? formula : formatCellValue(raw, meta));
    if (formula) setFormulaResult(`${formula}  ->  ${formatCellValue(raw, meta)}`);
    else setFormulaResult(null);
  }

  function selectionCells(): Array<{ row: number; col: number }> {
    if (selectionRange) {
      const cells: Array<{ row: number; col: number }> = [];
      for (let r = selectionRange.r1; r <= selectionRange.r2; r++) {
        for (let c = selectionRange.c1; c <= selectionRange.c2; c++) cells.push({ row: r, col: c });
      }
      return cells;
    }
    return [{ row: activeCellPos.row, col: activeCellPos.col }];
  }

  function guardProtected(action: string): boolean {
    if (!activeSheet.protected) return false;
    setStatus(`Sheet is protected — unprotect to ${action}`);
    return true;
  }

  /* ---------- Local Insert / Draw feature helpers ---------- */
  function featureSource() {
    return { rows, edits: activeSheet.edits };
  }

  function selectedDataRect(): FeatureRect {
    return selectionRange ?? detectCurrentRegion(rows, activeSheet.edits, activeCellPos.row, activeCellPos.col);
  }

  function locationRightOf(rect: FeatureRect, gap = 2): string {
    const col = rect.c2 + gap;
    return rectToRef({ r1: rect.r1, c1: col, r2: rect.r1, c2: col });
  }

  function applyPivotInput(input: {
    sourceRef?: string;
    locationRef?: string;
    rows: string[];
    columns?: string[];
    values: string[];
    filters?: string[];
    fallbackRect?: FeatureRect;
    fallbackCell?: { row: number; col: number };
  }, nameOverride?: string): boolean {
    const result = buildPivotTable(featureSource(), {
      ...input,
      fallbackRect: input.fallbackRect ?? selectedDataRect(),
      fallbackCell: input.fallbackCell ?? activeCellPos,
    });
    if (!result.ok) {
      setStatus(`PivotTable: ${result.error}`);
      return false;
    }
    const name = nameOverride || `PivotTable${(activeSheet.pivotTables?.length || 0) + 1}`;
    const nextStyles = { ...activeSheet.styles };
    const headerCount = result.outputColumns.length;
    for (let c = 0; c < headerCount; c++) {
      const key = `${result.startRow}_${result.startCol + c}`;
      nextStyles[key] = { ...(nextStyles[key] || {}), bold: true, color: "#ffffff", bg: t.accent };
    }
    pushHistory();
    updateActiveSheet({
      edits: { ...activeSheet.edits, ...result.edits },
      styles: nextStyles,
      pivotTables: [
        ...(activeSheet.pivotTables || []),
        {
          id: String(Date.now()),
          name,
          sourceRef: input.sourceRef?.trim() || rectToRef(result.sourceRect),
          locationRef: input.locationRef?.trim() || `${colIndexToLetter(result.startCol)}${result.startRow + 1}`,
          rows: [...input.rows],
          columns: [...(input.columns || [])],
          values: [...input.values],
          filters: [...(input.filters || [])],
          output: result.output,
          outputColumns: result.outputColumns,
        },
      ],
    });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Created ${name} at ${colIndexToLetter(result.startCol)}${result.startRow + 1} (${result.output.length - 1} row${result.output.length === 2 ? "" : "s"})`);
    return true;
  }

  function openPivotDialog() {
    const rect = selectedDataRect();
    const fields = getFieldNames(featureSource(), rect);
    setPivotDraft({
      sourceRef: rectToRef(rect),
      locationRef: locationRightOf(rect),
      rows: fields[0] ? [fields[0]] : [],
      columns: [],
      values: fields[1] ? [fields[1]] : fields[0] ? [fields[0]] : [],
      filters: [],
    });
    setShowPivotDialog(true);
  }

  function openChartInsertDialog(ct: string) {
    const rect = selectedDataRect();
    setChartInsertType(ct);
    setPivotChartDraft({ sourceRef: rectToRef(rect), chartType: ct, locationRef: locationRightOf(rect, 2) });
    setShowChartInsertDialog(true);
  }

  function openPivotChartDialog() {
    const firstPivot = (activeSheet.pivotTables || [])[0];
    const rect = selectedDataRect();
    const sourceRef = firstPivot ? firstPivot.name : rectToRef(rect);
    let locationRef = locationRightOf(rect, 2);
    if (firstPivot) {
      const pivotRect = resolveSourceRect(firstPivot.name);
      if (pivotRect) locationRef = rectToRef({ r1: pivotRect.r2 + 2, c1: pivotRect.c1, r2: pivotRect.r2 + 2, c2: pivotRect.c1 });
    }
    setPivotChartDraft({ sourceRef, chartType: "column", locationRef });
    setShowPivotChartDialog(true);
  }

  function buildPivotMatrixForChart(pivotName: string): unknown[][] | null {
    const pivot = (activeSheet.pivotTables || []).find((p) => p.name.toLowerCase() === pivotName.toLowerCase());
    if (!pivot) return null;
    const rowsOut = Array.isArray(pivot.output) ? pivot.output : [];
    if (rowsOut.length === 0) return null;
    const cols = pivot.outputColumns && pivot.outputColumns.length > 0 ? pivot.outputColumns : (rowsOut[0] as unknown[]).map((_, i) => `Column ${i + 1}`);
    return [cols, ...rowsOut.map((r) => (Array.isArray(r) ? r : [r]))];
  }

  function applyChartInsert(kind: "chart" | "pivot") {
    const draft = pivotChartDraft;
    const chartTypeValue = kind === "pivot" ? draft.chartType : chartInsertType;
    const sourceRef = draft.sourceRef.trim();
    const fallbackRect = selectedDataRect();
    const effectiveRef = sourceRef || rectToRef(fallbackRect);
    let built;
    if (kind === "pivot") {
      const pivotMatrix = sourceRef ? buildPivotMatrixForChart(sourceRef) : null;
      built = pivotMatrix ? buildChartFromMatrix(pivotMatrix, chartTypeValue) : buildChartFromRange(featureSource(), effectiveRef, chartTypeValue);
    } else {
      built = buildChartFromRange(featureSource(), effectiveRef, chartTypeValue);
    }
    if ("error" in built) {
      setStatus(`${kind === "pivot" ? "PivotChart" : "Insert Chart"}: ${built.error}`);
      return;
    }
    const location = parseCellRef(draft.locationRef) ?? { row: activeCellPos.row, col: activeCellPos.col };
    const fromRow = Math.max(0, location.row);
    const fromCol = Math.max(0, location.col);
    const label = chartTypeValue.charAt(0).toUpperCase() + chartTypeValue.slice(1);
    const chart: EmbeddedChart = {
      chartType: chartTypeValue,
      title: kind === "pivot" ? "PivotChart" : `${label} Chart`,
      series: built.series.map((s) => ({
        name: s.name,
        categories: [...s.categories],
        values: [...s.values],
        categoryRef: s.categoryRef,
        valueRef: s.valueRef,
      })),
      name: kind === "pivot" ? `PivotChart${(activeSheet.charts || []).filter((c) => c.name?.startsWith("PivotChart")).length + 1}` : `Chart${(activeSheet.charts || []).length + 1}`,
      fromCol,
      fromRow,
      toCol: fromCol + 5,
      toRow: fromRow + 11,
    };
    pushHistory();
    updateActiveSheet({ charts: [...(activeSheet.charts || []), chart] });
    if (appMode === "workbook") setWorkbookDirty(true);
    if (kind === "pivot") setShowPivotChartDialog(false);
    else setShowChartInsertDialog(false);
    setShowEmbeddedVisuals(true);
    setEmbeddedVisualsCollapsed(true);
    setStatus(`Inserted ${kind === "pivot" ? "PivotChart" : `${label} chart`} at ${colIndexToLetter(fromCol)}${fromRow + 1} (${built.series.length} series)`);
  }

  function openSparklineDialog() {
    const rect = selectedDataRect();
    setSparklineDraft((d) => ({ ...d, dataRef: rectToRef(rect), locationRef: locationRightOf(rect, 1) }));
    setShowSparklineDialog(true);
  }

  function applySparklineInsert() {
    const dataRect = parseRectRef(sparklineDraft.dataRef);
    const locRect = parseRectRef(sparklineDraft.locationRef);
    if (!dataRect || !locRect) {
      setStatus("Sparklines: enter valid data and location ranges such as A1:F10 and G1");
      return;
    }
    const placements = resolveSparklineCells(featureSource(), sparklineDraft);
    if (placements.length === 0) {
      setStatus("Sparklines: no numeric data found in the data range");
      return;
    }
    pushHistory();
    updateActiveSheet({
      sparklines: [
        ...(activeSheet.sparklines || []),
        { id: String(Date.now()), type: sparklineDraft.type, dataRef: sparklineDraft.dataRef.trim(), locationRef: sparklineDraft.locationRef.trim() },
      ],
    });
    if (appMode === "workbook") setWorkbookDirty(true);
    setShowSparklineDialog(false);
    setStatus(`Inserted ${placements.length} ${sparklineDraft.type} sparkline${placements.length === 1 ? "" : "s"}`);
  }

  function applyTableStylePreset(styleId: string) {
    if (appMode !== "workbook") {
      setStatus("Format as Table is available in Workbook mode");
      return;
    }
    if (guardProtected("format table")) return;
    const rect = selectedDataRect();
    let matrix: unknown[][];
    try {
      matrix = readMatrix(featureSource(), rect);
    } catch (err) {
      setStatus(String(err));
      return;
    }
    const headers = getFieldNames(featureSource(), rect);
    const patchMap = buildTableStyleMap(rect, styleId, tableStyleHasHeader);
    const nextStyles = { ...activeSheet.styles };
    for (const [key, patch] of Object.entries(patchMap)) {
      nextStyles[key] = { ...(nextStyles[key] || {}), ...patch };
    }
    const preset = TABLE_STYLE_PRESETS.find((p) => p.id === styleId);
    const tableName = `Table${(activeSheet.tables?.length || 0) + 1}`;
    const columnsNames = matrix[0]?.map((v, i) => String(v ?? "").trim() || `Column${i + 1}`) || headers;
    pushHistory();
    updateActiveSheet({
      tables: [
        ...(activeSheet.tables || []),
        { id: String(Date.now()), name: tableName, ref: rectToRef(rect), styleId: preset?.label || styleId, hasHeader: tableStyleHasHeader, columns: columnsNames },
      ],
      styles: nextStyles,
    });
    setWorkbookDirty(true);
    setShowTableStylesGallery(false);
    setStatus(`Applied ${preset?.label || styleId} to ${rectToRef(rect)}`);
  }

  function formatSelectionAsTable() {
    if (appMode !== "workbook") {
      setStatus("Format as Table is available in Workbook mode");
      return;
    }
    setShowTableStylesGallery(true);
  }

  function resolveSourceRect(sourceRef: string): FeatureRect | null {
    const src = sourceRef.trim();
    if (!src) return selectedDataRect();
    const lower = src.toLowerCase();
    const table = (activeSheet.tables || []).find((t) => t.name.toLowerCase() === lower);
    if (table) return parseRectRef(table.ref);
    const pivot = (activeSheet.pivotTables || []).find((p) => p.name.toLowerCase() === lower);
    if (pivot) {
      const loc = parseCellRef(pivot.locationRef);
      const outRows = Array.isArray(pivot.output) ? pivot.output.length : 0;
      const first = Array.isArray(pivot.output?.[0]) ? (pivot.output[0] as unknown[]) : [];
      const outCols = pivot.outputColumns?.length || first.length;
      if (loc && outRows > 0 && outCols > 0) {
        return { r1: loc.row, c1: loc.col, r2: loc.row + outRows - 1, c2: loc.col + outCols - 1 };
      }
      if (pivot.sourceRef) return parseRectRef(pivot.sourceRef);
    }
    if (lower === activeSheet.name.toLowerCase()) {
      return { r1: 0, c1: 0, r2: Math.max(0, rows.length - 1), c2: Math.max(0, columns.length - 1) };
    }
    return parseRectRef(src);
  }

  function openSlicerDialog() {
    const rect = selectedDataRect();
    const fields = getFieldNames(featureSource(), rect);
    const table = (activeSheet.tables || [])[0];
    setSlicerDraft({
      source: table ? table.name : rectToRef(rect),
      field: fields[0] || "",
      items: [],
    });
    setShowSlicerDialog(true);
  }

  function openTimelineDialog() {
    const rect = selectedDataRect();
    const fields = getFieldNames(featureSource(), rect);
    const table = (activeSheet.tables || [])[0];
    setTimelineDraft({
      source: table ? table.name : rectToRef(rect),
      field: fields[0] || "",
    });
    setShowTimelineDialog(true);
  }

  function removeOverlay(kind: "textBoxes" | "shapes" | "charts" | "images" | "slicers" | "timelines" | "checkboxes" | "formControls", id: string, label: string) {
    pushHistory();
    const patch: Partial<SheetState> = {};
    const withoutId = <T extends { id?: string; name?: string }>(list: T[] | undefined, key: "id" | "name") =>
      (list || []).filter((item) => String(item[key] ?? "") !== id);
    if (kind === "textBoxes") patch.textBoxes = withoutId(activeSheet.textBoxes, "id");
    else if (kind === "shapes") patch.shapes = withoutId(activeSheet.shapes, "id");
    else if (kind === "charts") patch.charts = activeSheet.charts?.filter((c) => (c.name || c.title || "") !== id);
    else if (kind === "images") patch.images = activeSheet.images?.filter((img, idx) => `${img.name || `image-${idx}`}#${idx}` !== id);
    else if (kind === "slicers") patch.slicers = withoutId(activeSheet.slicers, "id");
    else if (kind === "timelines") patch.timelines = withoutId(activeSheet.timelines, "id");
    else if (kind === "checkboxes") patch.checkboxes = withoutId(activeSheet.checkboxes, "id");
    else if (kind === "formControls") patch.formControls = withoutId(activeSheet.formControls, "id");
    updateActiveSheet(patch);
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Removed ${label}`);
  }

  function toggleCheckboxOverlay(cb: CheckboxDefinition) {
    if (appMode === "workbook" && guardProtected("toggle checkboxes")) return;
    pushHistory();
    const checked = !cb.checked;
    const nextCheckboxes = (activeSheet.checkboxes || []).map((c) => (c.id === cb.id ? { ...c, checked } : c));
    const key = `${cb.row}_${cb.col}`;
    const nextEdits = { ...activeSheet.edits, [key]: checked ? "TRUE" : "FALSE" };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    delete nextFormulas[key];
    updateActiveSheet({ checkboxes: nextCheckboxes, edits: nextEdits, formulas: nextFormulas });
    if (activeCellPos.row === cb.row && activeCellPos.col === cb.col) {
      syncCellBarFromPatch({ checkboxes: nextCheckboxes, edits: nextEdits, formulas: nextFormulas }, cb.row, cb.col);
    }
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Checkbox ${checked ? "checked" : "unchecked"} at ${colIndexToLetter(cb.col)}${cb.row + 1}`);
  }

  function insertShape(kind: ShapeDefinition["kind"]) {
    const fromRow = activeCellPos.row;
    const fromCol = activeCellPos.col;
    const shape: ShapeDefinition = {
      id: String(Date.now()),
      kind,
      fromCol,
      fromRow,
      toCol: fromCol + (kind === "line" ? 3 : 2),
      toRow: fromRow + (kind === "line" ? 1 : 3),
      style: { color: t.accent, bg: t.accentSoft, border: true },
    };
    pushHistory();
    updateActiveSheet({ shapes: [...(activeSheet.shapes || []), shape] });
    if (appMode === "workbook") setWorkbookDirty(true);
    setShowShapeDialog(false);
    setStatus(`Inserted ${kind} shape at ${activeCellRef}`);
  }

  function insertImageFile(file: File) {
    if (!file.type.startsWith("image/")) {
      setStatus("Pictures: choose an image file (PNG, JPEG, GIF, SVG, WebP)");
      return;
    }
    if (file.size > 4 * 1024 * 1024) {
      setStatus("Pictures: image is larger than 4 MB");
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = String(reader.result || "");
      if (!dataUrl.startsWith("data:image/")) return;
      pushHistory();
      updateActiveSheet({
        images: [
          ...(activeSheet.images || []),
          {
            name: file.name || "Image",
            mime: file.type,
            dataUrl,
            fromCol: activeCellPos.col,
            fromRow: activeCellPos.row,
            toCol: activeCellPos.col + 4,
            toRow: activeCellPos.row + 8,
          },
        ],
      });
      setWorkbookDirty(true);
      setShowEmbeddedVisuals(true);
      setEmbeddedVisualsCollapsed(true);
      setStatus(`Inserted image "${file.name || "Image"}"`);
    };
    reader.readAsDataURL(file);
  }

  function normalizeInkPoint(p: { x: number; y: number }) {
    const legacy = Math.abs(p.x) > 1.5 || Math.abs(p.y) > 1.5;
    return {
      x: Math.min(1, Math.max(0, legacy ? p.x / 700 : p.x)),
      y: Math.min(1, Math.max(0, legacy ? p.y / 400 : p.y)),
    };
  }

  function activeInkStrokes() {
    return (activeSheet.drawings || []).filter((d) => d.sheetIdx === activeSheetIdx && d.tool !== "eraser");
  }

  function finishInkStroke() {
    const points = drawingPointsRef.current;
    drawingPointsRef.current = [];
    setDrawingInProgress(false);
    setDrawingPoints([]);
    if (points.length === 0) return;
    if (drawingTool === "eraser") {
      const threshold = 0.012 + drawingWidth * 0.004;
      const existing = activeSheet.drawings || [];
      const erasedIds = new Set<string>();
      for (const p of points) {
        for (const stroke of existing) {
          if (stroke.sheetIdx !== activeSheetIdx || stroke.tool === "eraser") continue;
          if (erasedIds.has(stroke.id)) continue;
          const hit = stroke.points.some((raw) => {
            const np = normalizeInkPoint(raw);
            return Math.hypot(np.x - p.x, np.y - p.y) <= threshold;
          });
          if (hit) erasedIds.add(stroke.id);
        }
      }
      if (erasedIds.size === 0) {
        setStatus("Eraser: no ink strokes crossed");
        return;
      }
      pushHistory();
      updateActiveSheet({ drawings: existing.filter((d) => !erasedIds.has(d.id)) });
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`Erased ${erasedIds.size} ink stroke${erasedIds.size === 1 ? "" : "s"}`);
      return;
    }
    const stroke: DrawingStroke = {
      id: String(Date.now()),
      tool: drawingTool,
      color: drawingColor,
      width: drawingWidth,
      points: [...points],
      sheetIdx: activeSheetIdx,
    };
    pushHistory();
    updateActiveSheet({ drawings: [...(activeSheet.drawings || []), stroke] });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Added ${drawingTool} stroke`);
  }

  function inkToShape() {
    const strokes = activeInkStrokes();
    if (strokes.length === 0) {
      setStatus("Ink to Shape: draw an ink stroke first");
      return;
    }
    const last = strokes[strokes.length - 1];
    const pts = last.points.map(normalizeInkPoint);
    const minX = Math.min(...pts.map((p) => p.x));
    const maxX = Math.max(...pts.map((p) => p.x));
    const minY = Math.min(...pts.map((p) => p.y));
    const maxY = Math.max(...pts.map((p) => p.y));
    const width = Math.max(0.001, maxX - minX);
    const height = Math.max(0.001, maxY - minY);
    const first = pts[0];
    const final = pts[pts.length - 1];
    const closed = Math.hypot(final.x - first.x, final.y - first.y) < Math.max(width, height) * 0.35;
    let kind: ShapeDefinition["kind"] = "rect";
    if (width > height * 2.4 || height > width * 2.4) {
      kind = Math.hypot(final.x - first.x, final.y - first.y) < Math.max(width, height) * 0.25 ? "line" : "arrow";
    } else if (closed && Math.max(width, height) / Math.min(width, height) < 1.8) {
      kind = "oval";
    }
    const colCount = Math.max(2, columns.length);
    const rowCount = Math.max(2, rows.length);
    const fromCol = Math.max(0, Math.min(colCount - 2, Math.floor(minX * colCount)));
    const toCol = Math.max(fromCol + 1, Math.min(colCount - 1, Math.ceil(maxX * colCount)));
    const fromRow = Math.max(0, Math.min(rowCount - 2, Math.floor(minY * rowCount)));
    const toRow = Math.max(fromRow + 1, Math.min(rowCount - 1, Math.ceil(maxY * rowCount)));
    const shape: ShapeDefinition = {
      id: String(Date.now()),
      kind,
      fromCol,
      fromRow,
      toCol,
      toRow,
      style: { color: last.color, bg: `${last.color}22`, border: true },
    };
    pushHistory();
    updateActiveSheet({
      shapes: [...(activeSheet.shapes || []), shape],
      drawings: (activeSheet.drawings || []).filter((d) => d.id !== last.id),
    });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Ink to Shape: converted stroke into a ${kind}`);
  }

  function inkToMath() {
    const strokes = activeInkStrokes();
    if (strokes.length === 0) {
      setStatus("Ink to Math: draw a symbol or equation first");
      return;
    }
    const recognized = recognizeInkMath(strokes);
    setInkMathText(recognized);
    setInkMathOpen(true);
  }

  function insertSymbolIntoCell(ch: string) {
    if (!writeActiveCellValue(ch, true)) return;
    setShowSymbolDialog(false);
    setStatus(`Inserted symbol "${ch}" into ${activeCellRef}`);
  }

  function insertInkMathResult() {
    const candidate = inkMathText.trim();
    if (!candidate) {
      setStatus("Ink to Math: enter an expression to insert");
      return;
    }
    const arithmeticOnly = /^[0-9+\-*/().\s]+$/.test(candidate) && /[+\-*/]/.test(candidate);
    const value = candidate.startsWith("=") ? candidate : arithmeticOnly ? `=${candidate}` : candidate;
    if (!writeActiveCellValue(value, false)) return;
    setInkMathOpen(false);
    setStatus(`Ink to Math: inserted "${value}" into ${activeCellRef}`);
  }

  function isCellLocked(row: number, col: number): boolean {
    if (!activeSheet.protected) return false;
    return activeSheet.styles[`${row}_${col}`]?.locked !== false;
  }

  function refFromRect(rect: { r1: number; c1: number; r2: number; c2: number }, withSheet = false): string {
    const start = `${colIndexToLetter(rect.c1)}${rect.r1 + 1}`;
    const end = `${colIndexToLetter(rect.c2)}${rect.r2 + 1}`;
    const body = rect.r1 === rect.r2 && rect.c1 === rect.c2 ? start : `${start}:${end}`;
    return withSheet ? `${quoteSheetName(activeSheet.name)}!${body}` : body;
  }

  useEffect(() => {
    if (appMode !== "workbook") return;
    const norm = normalizeResult(rawResult);
    setDatasetInfo((prev) => {
      const sameLen = prev?.columns?.length === norm.columns.length;
      const same = sameLen && prev?.columns?.every((c, i) => c.name === norm.columns[i]?.name);
      if (same && prev?.rowCount === norm.totalRows) return prev;
      return { columns: norm.columns, rowCount: norm.totalRows, rawText: null };
    });
  }, [appMode, activeSheetIdx, rawResult]);

  useEffect(() => {
    if (appMode !== "workbook" || !workbookPath) return;
    const sheet = sheets[activeSheetIdx];
    if (sheet && sheet.loaded === false && !sheet.loading && !sheet.loadError) {
      void loadSheetAtIndex(workbookPath, activeSheetIdx, loadSessionRef.current);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [appMode, workbookPath, activeSheetIdx, activeSheet?.loaded, activeSheet?.loading, activeSheet?.loadError]);

  useEffect(() => {
    if (appMode !== "workbook" || !workbookPath) return;
    const sheet = sheetsRef.current[activeSheetIdx];
    if (!sheet || sheet.loaded === false) return;
    const formulas = sheet.formulas || {};
    const refs = new Set<string>();
    for (const formula of Object.values(formulas)) {
      if (typeof formula !== "string" || !formula.includes("!")) continue;
      const re = /(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_. ]*))!/g;
      let m: RegExpExecArray | null;
      while ((m = re.exec(formula))) {
        const name = (m[1] ? m[1].replace(/''/g, "'") : m[2] || "").trim();
        if (name) refs.add(name.toLowerCase());
      }
    }
    if (refs.size === 0) return;
    const current = sheetsRef.current;
    refs.forEach((lower) => {
      const target = current.findIndex((s) => s.name.toLowerCase() === lower);
      if (target >= 0 && current[target]?.loaded === false && !current[target]?.loading && !current[target]?.loadError) {
        void loadSheetAtIndex(workbookPath, target, loadSessionRef.current);
      }
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [appMode, workbookPath, activeSheetIdx, activeSheet.loaded, sheets.length, sheets.filter((s) => s.loaded !== false).length]);

  function updateSheetTabScroll() {
    const el = sheetTabsRef.current;
    if (!el) return;
    const left = el.scrollLeft > 2;
    const right = el.scrollLeft + el.clientWidth < el.scrollWidth - 2;
    setSheetTabScroll((prev) => (prev.left === left && prev.right === right ? prev : { left, right }));
  }

  function scrollSheetTabs(delta: number) {
    const el = sheetTabsRef.current;
    if (!el) return;
    el.scrollBy({ left: delta, behavior: "smooth" });
  }

  useEffect(() => {
    const el = sheetTabsRef.current;
    if (el) {
      const active = el.querySelector<HTMLElement>(`[data-sheet-tab-index="${activeSheetIdx}"]`);
      if (active) {
        const box = el.getBoundingClientRect();
        const rect = active.getBoundingClientRect();
        if (rect.left < box.left) el.scrollLeft -= box.left - rect.left + 4;
        else if (rect.right > box.right) el.scrollLeft += rect.right - box.right + 4;
      }
    }
    updateSheetTabScroll();
  }, [activeSheetIdx, sheets.length, appMode]);

  useEffect(() => {
    const onResize = () => updateSheetTabScroll();
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);

  const activeSheetVisualCount = (activeSheet?.charts?.length || 0) + (activeSheet?.images?.length || 0);
  useEffect(() => {
    if (activeSheetVisualCount > 0) {
      setShowEmbeddedVisuals(true);
      setEmbeddedVisualsCollapsed(true);
    }
  }, [activeSheetIdx, activeSheetVisualCount]);

  function snapshot(): HistorySnapshot {
    return {
      sheets: sheetsRef.current,
      activeSheetIdx: activeSheetIdxRef.current,
      namedRanges: namedRangesRef.current,
    };
  }

  function applySnapshot(s: HistorySnapshot) {
    const maxIdx = Math.max(0, s.sheets.length - 1);
    const idx = Math.max(0, Math.min(s.activeSheetIdx, maxIdx));
    const targetSheet = s.sheets[idx];
    sheetsRef.current = s.sheets;
    namedRangesRef.current = s.namedRanges;
    activeSheetIdxRef.current = idx;
    setSheets(s.sheets);
    setActiveSheetIdx(idx);
    setNamedRanges(s.namedRanges);
    if (appMode === "workbook") setWorkbookDirty(true);
    if (targetSheet) {
      const key = `${activeCellPos.row}_${activeCellPos.col}`;
      const norm = normalizeResult(targetSheet.data);
      const val = key in targetSheet.edits ? targetSheet.edits[key] : norm.rows[activeCellPos.row]?.[activeCellPos.col];
      const formula = (targetSheet.formulas || {})[key];
      const meta = targetSheet.styles?.[key];
      setCellInput(formula ? formula : (val === null || val === undefined ? "" : String(val)));
      setActiveCellPreview(formula ? formula : formatCellValue(val, meta));
      setFormulaResult(formula ? `${formula}  ->  ${formatCellValue(val, meta)}` : null);
      setActiveCellRef(`${colIndexToLetter(activeCellPos.col)}${activeCellPos.row + 1}`);
    }
    setContextMenu(null);
    setSelectionRange(null);
    setSelectionKind("cells");
    setCtrlAArmed(null);
    setAnchorCell(null);
  }

  function pushHistory() {
    const next = [...historyRef.current.slice(-29), snapshot()];
    historyRef.current = next;
    setHistory(next);
    if (futureRef.current.length > 0) {
      futureRef.current = [];
      setFuture([]);
    }
  }

  function resetHistory() {
    historyRef.current = [];
    futureRef.current = [];
    setHistory([]);
    setFuture([]);
  }

  function handleUndo() {
    const h = historyRef.current;
    if (h.length === 0) return;
    const prev = h[h.length - 1];
    const nextHistory = h.slice(0, -1);
    historyRef.current = nextHistory;
    setHistory(nextHistory);
    const nextFuture = [snapshot(), ...futureRef.current].slice(0, 30);
    futureRef.current = nextFuture;
    setFuture(nextFuture);
    applySnapshot(prev);
    setStatus("Undid last change");
  }

  function handleRedo() {
    const f = futureRef.current;
    if (f.length === 0) return;
    const next = f[0];
    const nextFuture = f.slice(1);
    futureRef.current = nextFuture;
    setFuture(nextFuture);
    const nextHistory = [...historyRef.current.slice(-29), snapshot()];
    historyRef.current = nextHistory;
    setHistory(nextHistory);
    applySnapshot(next);
    setStatus("Redid change");
  }

  function spillAnchorRef(anchorKey: string): string {
    const sep = anchorKey.indexOf("_");
    const r = sep >= 0 ? Number(anchorKey.slice(0, sep)) : 0;
    const c = sep >= 0 ? Number(anchorKey.slice(sep + 1)) : 0;
    return Number.isFinite(r) && Number.isFinite(c) ? `${colIndexToLetter(c)}${r + 1}` : anchorKey;
  }

  function spillBlockedMessage(anchorKey: string): string {
    return `Cannot change part of a spilled array — edit anchor ${spillAnchorRef(anchorKey)} instead`;
  }

  function spillBannerForCell(key: string, rawVal: unknown, meta?: CellStyleMeta): string | null {
    const formula = (activeSheet.formulas || {})[key];
    if (formula) return `${formula}  ->  ${formatCellValue(rawVal, meta)}`;
    const anchor = activeSheet.spillSources?.[key];
    if (anchor) {
      const anchorFormula = (activeSheet.formulas || {})[anchor];
      if (anchorFormula) {
        return `${anchorFormula}  ->  ${formatCellValue(rawVal, meta)}  (spilled from ${spillAnchorRef(anchor)})`;
      }
    }
    return null;
  }

  function firstBlockedSpill(cells: Array<{ row: number; col: number }>, allowAnchorIfSelected = true): { key: string; anchor: string } | null {
    const selected = new Set(cells.map(({ row, col }) => `${row}_${col}`));
    for (const { row, col } of cells) {
      const key = `${row}_${col}`;
      const anchor = activeSheet.spillSources?.[key];
      if (!anchor) continue;
      if (allowAnchorIfSelected && selected.has(anchor)) continue;
      return { key, anchor };
    }
    return null;
  }

  function clearActiveCell() {
    const cells = selectionCells();
    if (appMode === "workbook" && activeSheet.protected) {
      const editable = cells.filter(({ row, col }) => !isCellLocked(row, col));
      if (editable.length === 0) { setStatus("Cells are locked (sheet protected)"); return; }
    }
    const target = activeSheet.protected ? cells.filter(({ row, col }) => !isCellLocked(row, col)) : cells;
    const blockedSpill = firstBlockedSpill(target, true);
    if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    for (const { row, col } of target) {
      const key = `${row}_${col}`;
      nextEdits[key] = "";
      delete nextFormulas[key];
    }
    // Clear contents keeps formatting (Excel-like).
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(selectionRange ? `Cleared ${refFromRect(selectionRange)}` : `Cleared ${activeCellRef}`);
  }

  function clearActiveCellAll() {
    if (appMode === "workbook" && guardProtected("clear formatting")) return;
    const cells = selectionCells();
    const blockedSpill = firstBlockedSpill(cells, true);
    if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    const nextStyles = { ...activeSheet.styles };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const nextNotes = { ...(activeSheet.notes || {}) };
    const nextValidations = { ...(activeSheet.validations || {}) };
    for (const { row, col } of cells) {
      const key = `${row}_${col}`;
      nextEdits[key] = "";
      delete nextStyles[key];
      delete nextFormulas[key];
      delete nextNotes[key];
      delete nextValidations[key];
    }
    updateActiveSheet({ edits: nextEdits, styles: nextStyles, formulas: nextFormulas, notes: nextNotes, validations: nextValidations });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(selectionRange ? `Cleared ${refFromRect(selectionRange)} (all)` : `Cleared ${activeCellRef} (all)`);
  }

  function clipboardRect(): MergeRange {
    if (selectionRange) return selectionRange;
    const api = gridApiRef.current;
    const ranges = api?.getCellRanges?.() || [];
    if (ranges.length > 0) {
      const range = ranges[0];
      const startRow = Math.min(gridRowIndex(range.startRow) ?? activeCellPos.row, gridRowIndex(range.endRow) ?? activeCellPos.row);
      const endRow = Math.max(gridRowIndex(range.startRow) ?? activeCellPos.row, gridRowIndex(range.endRow) ?? activeCellPos.row);
      const cols = (range.columns || []).map((c: any) => Number(String(c.getColId()).replace("c_", ""))).filter((n: number) => Number.isFinite(n));
      const colIdxs = (cols.length > 0 ? cols : [activeCellPos.col]).slice().sort((a: number, b: number) => a - b);
      const r1 = Math.min(startRow, endRow);
      const r2 = Math.max(startRow, endRow);
      return { r1, c1: colIdxs[0], r2, c2: colIdxs[colIdxs.length - 1] };
    }
    return { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
  }

  function ensureSheetSize(neededRows: number, neededCols: number) {
    const norm = normalizeResult(rawResult);
    if (neededRows <= norm.rows.length && neededCols <= norm.columns.length) return;
    const cols = [...norm.columns];
    while (cols.length < neededCols) cols.push({ name: colIndexToLetter(cols.length) });
    const rows = norm.rows.map((r) => (Array.isArray(r) ? [...r] : []));
    while (rows.length < neededRows) rows.push([]);
    setRawResult({ columns: cols, rows, total_rows: rows.length, elapsed_ms: 0 });
  }

  async function copyActiveCell(cut = false) {
    try {
      if (cut && appMode === "workbook") {
        const locked = selectionCells().some(({ row, col }) => isCellLocked(row, col));
        if (locked) { setStatus("Sheet is protected — unprotect to cut locked cells"); return; }
      }
      const rect = clipboardRect();
      if (cut && appMode === "workbook") {
        const cutCells: Array<{ row: number; col: number }> = [];
        for (let r = rect.r1; r <= rect.r2; r++) for (let c = rect.c1; c <= rect.c2; c++) cutCells.push({ row: r, col: c });
        const blockedSpill = firstBlockedSpill(cutCells, false);
        if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
      }
      const norm = normalizeResult(rawResult);
      const cells: ClipboardCell[][] = [];
      const lines: string[] = [];
      for (let r = rect.r1; r <= rect.r2; r++) {
        const rowCells: ClipboardCell[] = [];
        const vals: string[] = [];
        for (let c = rect.c1; c <= rect.c2; c++) {
          const key = `${r}_${c}`;
          const formula = (activeSheet.formulas || {})[key];
          const raw = key in activeSheet.edits ? activeSheet.edits[key] : norm.rows[r]?.[c];
          const value = raw === null || raw === undefined ? "" : raw;
          rowCells.push({
            value,
            formula: formula ? String(formula) : undefined,
            style: activeSheet.styles[key] ? { ...activeSheet.styles[key] } : undefined,
            validation: (activeSheet.validations || {})[key] ? { ...(activeSheet.validations || {})[key] } : undefined,
            note: (activeSheet.notes || {})[key] !== undefined ? (activeSheet.notes || {})[key] : undefined,
          });
          vals.push(value === null || value === undefined ? "" : String(value));
        }
        cells.push(rowCells);
        lines.push(vals.join("\t"));
      }
      const plainText = lines.join("\n");
      clipboardRef.current = {
        r1: rect.r1, c1: rect.c1, r2: rect.r2, c2: rect.c2,
        rows: rect.r2 - rect.r1 + 1,
        cols: rect.c2 - rect.c1 + 1,
        cells, plainText, cut, sourceSheetIdx: activeSheetIdx,
      };
      try { await navigator.clipboard.writeText(plainText); } catch { /* internal clipboard still works */ }
      const single = rect.r1 === rect.r2 && rect.c1 === rect.c2;
      setStatus(single
        ? `${cut ? "Cut" : "Copied"} ${refFromRect(rect)}`
        : `${cut ? "Cut" : "Copied"} ${lines.length} row(s), ${rect.c2 - rect.c1 + 1} column(s)`);
    } catch {
      setStatus(cut ? "Cut failed (clipboard unavailable)" : "Copy failed (clipboard unavailable)");
    }
  }

  function pasteInternalClipboard(clip: InternalClipboard) {
    const hasMultiSel = !!selectionRange && (selectionRange.r2 > selectionRange.r1 || selectionRange.c2 > selectionRange.c1);
    const anchorRow = selectionRange ? selectionRange.r1 : activeCellPos.row;
    const anchorCol = selectionRange ? selectionRange.c1 : activeCellPos.col;
    const selH = selectionRange ? selectionRange.r2 - selectionRange.r1 + 1 : 1;
    const selW = selectionRange ? selectionRange.c2 - selectionRange.c1 + 1 : 1;
    const outRows = hasMultiSel ? Math.max(selH, clip.rows) : clip.rows;
    const outCols = hasMultiSel ? Math.max(selW, clip.cols) : clip.cols;
    if (appMode === "workbook" && activeSheet.protected) {
      let anyUnlocked = false;
      for (let rr = 0; rr < outRows && !anyUnlocked; rr++) {
        for (let cc = 0; cc < outCols; cc++) {
          if (!isCellLocked(anchorRow + rr, anchorCol + cc)) { anyUnlocked = true; break; }
        }
      }
      if (!anyUnlocked) { setStatus("Cells are locked (sheet protected)"); return; }
    }
    {
      const destCells: Array<{ row: number; col: number }> = [];
      for (let rr = 0; rr < outRows; rr++) for (let cc = 0; cc < outCols; cc++) destCells.push({ row: anchorRow + rr, col: anchorCol + cc });
      const blockedSpill = firstBlockedSpill(destCells, false);
      if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
    }
    pushHistory();
    ensureSheetSize(anchorRow + outRows, anchorCol + outCols);
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const nextStyles = { ...activeSheet.styles };
    const nextValidations = { ...(activeSheet.validations || {}) };
    const nextNotes = { ...(activeSheet.notes || {}) };
    const mod = (n: number, m: number) => ((n % m) + m) % m;
    let skippedLocked = 0;
    for (let rr = 0; rr < outRows; rr++) {
      for (let cc = 0; cc < outCols; cc++) {
        const dr = anchorRow + rr;
        const dc = anchorCol + cc;
        if (appMode === "workbook" && activeSheet.protected && isCellLocked(dr, dc)) { skippedLocked++; continue; }
        const sr = mod(rr, clip.rows);
        const sc = mod(cc, clip.cols);
        const src = clip.cells[sr][sc];
        const dk = `${dr}_${dc}`;
        const rowDelta = dr - (clip.r1 + sr);
        const colDelta = dc - (clip.c1 + sc);
        if (src.formula) {
          nextFormulas[dk] = translateFormula(src.formula, rowDelta, colDelta);
          nextEdits[dk] = src.value;
        } else {
          delete nextFormulas[dk];
          nextEdits[dk] = src.value;
        }
        if (src.style) nextStyles[dk] = { ...src.style }; else delete nextStyles[dk];
        if (src.validation) nextValidations[dk] = { ...src.validation }; else delete nextValidations[dk];
        if (src.note !== undefined) nextNotes[dk] = src.note; else delete nextNotes[dk];
      }
    }
    // For Cut, clear the original source cells (except any overwritten by the pasted block).
    if (clip.cut) {
      const destRect = { r1: anchorRow, c1: anchorCol, r2: anchorRow + outRows - 1, c2: anchorCol + outCols - 1 };
      if (clip.sourceSheetIdx === activeSheetIdx) {
        for (let r = clip.r1; r <= clip.r2; r++) {
          for (let c = clip.c1; c <= clip.c2; c++) {
            if (r >= destRect.r1 && r <= destRect.r2 && c >= destRect.c1 && c <= destRect.c2) continue;
            const key = `${r}_${c}`;
            nextEdits[key] = "";
            delete nextFormulas[key];
            delete nextStyles[key];
            delete nextValidations[key];
            delete nextNotes[key];
          }
        }
      } else {
        const srcSheet = sheets[clip.sourceSheetIdx];
        if (srcSheet) {
          const srcEdits = { ...srcSheet.edits };
          const srcFormulas = { ...(srcSheet.formulas || {}) };
          const srcStyles = { ...srcSheet.styles };
          const srcValidations = { ...(srcSheet.validations || {}) };
          const srcNotes = { ...(srcSheet.notes || {}) };
          for (let r = clip.r1; r <= clip.r2; r++) {
            for (let c = clip.c1; c <= clip.c2; c++) {
              const key = `${r}_${c}`;
              srcEdits[key] = "";
              delete srcFormulas[key];
              delete srcStyles[key];
              delete srcValidations[key];
              delete srcNotes[key];
            }
          }
          setSheets((prev) => recomputeWorkbookFormulas(prev.map((sheet, idx) => idx === clip.sourceSheetIdx
            ? { ...sheet, edits: srcEdits, formulas: srcFormulas, styles: srcStyles, validations: srcValidations, notes: srcNotes }
            : sheet), namedRanges));
        }
      }
    }
    const patch = { edits: nextEdits, formulas: nextFormulas, styles: nextStyles, validations: nextValidations, notes: nextNotes };
    updateActiveSheet(patch);
    syncCellBarFromPatch(patch, activeCellPos.row, activeCellPos.col);
    if (appMode === "workbook") setWorkbookDirty(true);
    if (clip.cut) clipboardRef.current = null;
    const refLabel = `${colIndexToLetter(anchorCol)}${anchorRow + activeSheet.offset + 1}`;
    setStatus(`Pasted ${outRows} row(s), ${outCols} column(s) at ${refLabel}${skippedLocked > 0 ? ` (${skippedLocked} locked cell(s) skipped)` : ""}`);
  }

  async function pasteActiveCell() {
    try {
      if (appMode === "workbook" && activeSheet.protected && isCellLocked(activeCellPos.row, activeCellPos.col)) {
        setStatus("Cell is locked (sheet protected)");
        return;
      }
      let text = "";
      let readOk = false;
      try {
        text = await navigator.clipboard.readText();
        readOk = true;
      } catch {
        readOk = false;
      }
      const normalizedText = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
      const clip = clipboardRef.current;
      if (clip && (!readOk || normalizedText === "" || normalizedText === clip.plainText)) {
        pasteInternalClipboard(clip);
        return;
      }
      if (!readOk) {
        setStatus("Paste failed (clipboard unavailable)");
        return;
      }
      if (text === "") return;
      const lines = normalizedText.split("\n");
      // remove trailing empty line from spreadsheets
      if (lines.length > 1 && lines[lines.length - 1] === "") lines.pop();
      const startRow = activeCellPos.row;
      const startCol = activeCellPos.col;
      let maxCols = 0;
      for (const line of lines) maxCols = Math.max(maxCols, line.split("\t").length);
      {
        const destCells: Array<{ row: number; col: number }> = [];
        for (let r = 0; r < lines.length; r++) for (let c = 0; c < maxCols; c++) destCells.push({ row: startRow + r, col: startCol + c });
        const blockedSpill = firstBlockedSpill(destCells, false);
        if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
      }
      pushHistory();
      const nextEdits = { ...activeSheet.edits };
      const nextFormulas = { ...(activeSheet.formulas || {}) };
      ensureSheetSize(startRow + lines.length, startCol + maxCols);
      let skippedLocked = 0;
      lines.forEach((line, rOff) => {
        const cells = line.split("\t");
        cells.forEach((cell, cOff) => {
          const rr = startRow + rOff;
          const cc = startCol + cOff;
          if (appMode === "workbook" && activeSheet.protected && isCellLocked(rr, cc)) { skippedLocked++; return; }
          const key = `${rr}_${cc}`;
          if (cell.trim().startsWith("=")) {
            nextFormulas[key] = cell.trim();
            nextEdits[key] = "";
          } else {
            delete nextFormulas[key];
            nextEdits[key] = cell;
          }
        });
      });
      const patch = { edits: nextEdits, formulas: nextFormulas };
      updateActiveSheet(patch);
      syncCellBarFromPatch(patch, activeCellPos.row, activeCellPos.col);
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`Pasted ${lines.length} row(s) at ${activeCellRef}${skippedLocked > 0 ? ` (${skippedLocked} locked cell(s) skipped)` : ""}`);
    } catch {
      setStatus("Paste failed (clipboard unavailable)");
    }
  }

  function updateActiveCellStyle(patch: Partial<CellStyleMeta>) {
    if (appMode === "workbook" && guardProtected("format cells")) return;
    pushHistory();
    const nextStyles = { ...activeSheet.styles };
    for (const { row, col } of selectionCells()) {
      const key = `${row}_${col}`;
      const current = nextStyles[key] ?? {};
      nextStyles[key] = { ...current, ...patch };
    }
    updateActiveSheet({ styles: nextStyles });
    if (appMode === "workbook") setWorkbookDirty(true);
  }

  const activeCellStyle = activeSheet.styles[`${activeCellPos.row}_${activeCellPos.col}`] ?? {};

  function autoSum(fnName: "SUM" | "AVERAGE" | "COUNT" | "MAX" | "MIN" = "SUM") {
    if (appMode !== "workbook") { setStatus("AutoSum is available in workbook mode."); return; }
    const r = activeCellPos.row;
    const c = activeCellPos.col;
    if (activeSheet.protected && isCellLocked(r, c)) { setStatus("Cell is locked (sheet protected)"); return; }
    const sumSpillAnchor = activeSheet.spillSources?.[`${r}_${c}`];
    if (sumSpillAnchor) { setStatus(spillBlockedMessage(sumSpillAnchor)); return; }
    const norm = normalizeResult(rawResult);
    const valAt = (rr: number, cc: number) => {
      const k = `${rr}_${cc}`;
      return k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[rr]?.[cc];
    };
    const isNumericAt = (rr: number, cc: number) => {
      const v = valAt(rr, cc);
      return v !== null && v !== undefined && String(v).trim() !== "" && Number.isFinite(Number(v));
    };
    let formula: string | null = null;
    if (r > 0 && isNumericAt(r - 1, c)) {
      let start = r - 1;
      while (start > 0 && isNumericAt(start - 1, c)) start--;
      formula = `=${fnName}(${colIndexToLetter(c)}${start + 1}:${colIndexToLetter(c)}${r})`;
    } else if (c > 0 && isNumericAt(r, c - 1)) {
      let start = c - 1;
      while (start > 0 && isNumericAt(r, start - 1)) start--;
      formula = `=${fnName}(${colIndexToLetter(start)}${r + 1}:${colIndexToLetter(c)}${r + 1})`;
    }
    if (!formula) {
      setStatus(`Auto${fnName === "SUM" ? "Sum" : fnName}: no numeric cells directly above or left of the active cell`);
      return;
    }
    pushHistory();
    const key = `${r}_${c}`;
    const nextFormulas = { ...(activeSheet.formulas || {}), [key]: formula };
    const nextEdits = { ...activeSheet.edits };
    delete nextEdits[key];
    const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, nextEdits, undefined, r, c);
    const value = evaluateFormulaValue(formula, ctx);
    const cellValue = formulaValueToCellValue(value);
    nextEdits[key] = cellValue;
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    setCellInput(formula);
    setActiveCellPreview(formula);
    if (isFormulaError(value)) {
      setError(`${formula} → ${cellValue}`);
      setFormulaResult(`${formula}  ->  ${formatFormulaResult(value)}`);
    } else {
      setError(null);
      setFormulaResult(`${formula}  ->  ${formatFormulaResult(value)}`);
    }
    setWorkbookDirty(true);
    setStatus(`${fnName} ${colIndexToLetter(c)}${r + 1}: ${formula}`);
  }

  function applyLocalTemplate(templateId: string) {
    const tpl = getLocalTemplate(templateId);
    if (!tpl) return;
    if (!confirmDiscardChanges()) return;
    const loaded: SheetState[] = tpl.sheets.map((ts) => {
      const colCount = Math.max(12, ts.columns.length);
      const cols: ColumnMeta[] = Array.from({ length: colCount }, (_, i) => ({ name: colIndexToLetter(i) }));
      const rowCount = Math.max(60, ts.rows.length);
      const dataRows: unknown[][] = Array.from({ length: rowCount }, (_, r) =>
        Array.from({ length: colCount }, (_, c) => ts.rows[r]?.[c] ?? ""),
      );
      const colWidths: Record<string, number> = {};
      if (ts.colWidths) {
        ts.columns.forEach((name, idx) => {
          const w = ts.colWidths?.[name];
          if (typeof w === "number" && Number.isFinite(w)) {
            colWidths[colIndexToLetter(idx)] = w;
          }
        });
      }
      return {
        name: ts.name,
        sql: SQL_PRESETS[0].sql,
        sort: null,
        offset: 0,
        edits: {},
        spillSources: {},
        styles: ts.styles ? { ...ts.styles } : {},
        formulas: {},
        colWidths,
        rowHeights: {},
        hiddenCols: [],
        hiddenRows: [],
        validations: {},
        notes: {},
        cfRules: [],
        merges: [],
        freezeCols: 0,
        freezeRows: 0,
        rowAligned: true,
        loaded: true,
        charts: [],
        images: [],
        tables: [],
        pivotTables: [],
        sparklines: [],
        slicers: [],
        timelines: [],
        textBoxes: [],
        shapes: [],
        checkboxes: [],
        formControls: [],
        symbols: [],
        drawings: [],
        data: { columns: cols, rows: dataRows, total_rows: dataRows.length, elapsed_ms: 0 },
      };
    });
    setAppMode("workbook");
    setWorkbookPath("");
    setFilePath("");
    setNamedRanges([]);
    setSheets(loaded);
    setActiveSheetIdx(0);
    activeSheetIdxRef.current = 0;
    setHistory([]);
    setFuture([]);
    setError(null);
    setWorkbookDirty(true);
    setActiveTab("Home");
    setStatus(`Created workbook from template: ${tpl.name}`);
  }

  function applyBorderPreset(preset: "all" | "outside" | "top" | "bottom" | "top-bottom" | "none") {
    if (appMode === "workbook" && guardProtected("format borders")) return;
    const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    pushHistory();
    const nextStyles = { ...activeSheet.styles };
    for (let r = rect.r1; r <= rect.r2; r++) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        const key = `${r}_${c}`;
        const cur = nextStyles[key] ?? {};
        if (preset === "all") {
          nextStyles[key] = { ...cur, border: true, borderTop: undefined, borderRight: undefined, borderBottom: undefined, borderLeft: undefined };
        } else if (preset === "none") {
          nextStyles[key] = { ...cur, border: false, borderTop: false, borderRight: false, borderBottom: false, borderLeft: false };
        } else if (preset === "outside") {
          nextStyles[key] = {
            ...cur,
            border: false,
            borderTop: r === rect.r1 ? true : cur.borderTop,
            borderBottom: r === rect.r2 ? true : cur.borderBottom,
            borderLeft: c === rect.c1 ? true : cur.borderLeft,
            borderRight: c === rect.c2 ? true : cur.borderRight,
          };
        } else if (preset === "top") {
          nextStyles[key] = { ...cur, border: false, borderTop: true };
        } else if (preset === "bottom") {
          nextStyles[key] = { ...cur, border: false, borderBottom: true };
        } else if (preset === "top-bottom") {
          nextStyles[key] = { ...cur, border: false, borderTop: true, borderBottom: true };
        }
      }
    }
    updateActiveSheet({ styles: nextStyles });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Applied ${preset} border`);
  }

  function applyCellStylePresetById(id: string) {
    const patch = cellStylePresetStyle(id);
    if (!patch) return;
    if (appMode === "workbook" && guardProtected("apply cell style")) return;
    pushHistory();
    const nextStyles = { ...activeSheet.styles };
    for (const { row, col } of selectionCells()) {
      const key = `${row}_${col}`;
      nextStyles[key] = id === "normal" ? {} : { ...(nextStyles[key] ?? {}), ...patch };
    }
    updateActiveSheet({ styles: nextStyles });
    if (appMode === "workbook") setWorkbookDirty(true);
    setShowCellStylesGallery(false);
    setStatus(`Applied cell style: ${CELL_STYLE_PRESETS.find((p) => p.id === id)?.label || id}`);
  }

  function pasteFormatsOnly() {
    if (appMode !== "workbook") { setStatus("Paste formats is available in workbook mode"); return; }
    const clip = clipboardRef.current;
    if (!clip) { setStatus("Copy a cell first to paste formats"); return; }
    if (guardProtected("paste formats")) return;
    pushHistory();
    const anchorRow = selectionRange ? selectionRange.r1 : activeCellPos.row;
    const anchorCol = selectionRange ? selectionRange.c1 : activeCellPos.col;
    const nextStyles = { ...activeSheet.styles };
    ensureSheetSize(anchorRow + clip.rows, anchorCol + clip.cols);
    for (let rr = 0; rr < clip.rows; rr++) {
      for (let cc = 0; cc < clip.cols; cc++) {
        const src = clip.cells[rr]?.[cc];
        if (!src) continue;
        nextStyles[`${anchorRow + rr}_${anchorCol + cc}`] = src.style ? { ...src.style } : {};
      }
    }
    updateActiveSheet({ styles: nextStyles });
    setWorkbookDirty(true);
    setStatus("Pasted formatting only");
  }

  function transposeSelectionInPlace() {
    if (appMode !== "workbook") { setStatus("Transpose is available in workbook mode"); return; }
    if (guardProtected("transpose cells")) return;
    const rect = selectionRange;
    if (!rect || (rect.r1 === rect.r2 && rect.c1 === rect.c2)) {
      setStatus("Select a multi-cell range to transpose");
      return;
    }
    const norm = normalizeResult(rawResult);
    const matrix: Array<Array<{ value: unknown; formula?: string; style?: CellStyleMeta }>> = [];
    for (let r = rect.r1; r <= rect.r2; r++) {
      const rowItems: Array<{ value: unknown; formula?: string; style?: CellStyleMeta }> = [];
      for (let c = rect.c1; c <= rect.c2; c++) {
        const k = `${r}_${c}`;
        rowItems.push({
          value: k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[r]?.[c] ?? "",
          formula: activeSheet.formulas?.[k],
          style: activeSheet.styles[k],
        });
      }
      matrix.push(rowItems);
    }
    const transposed = transposeMatrix(matrix);
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const nextStyles = { ...activeSheet.styles };
    ensureSheetSize(rect.r1 + transposed.length, rect.c1 + (transposed[0]?.length || 0));
    // Clear original range before writing transposed shape.
    for (let r = rect.r1; r <= rect.r2; r++) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        const k = `${r}_${c}`;
        nextEdits[k] = "";
        delete nextFormulas[k];
      }
    }
    transposed.forEach((rowItems, rOff) => {
      rowItems.forEach((item, cOff) => {
        const dr = rect.r1 + rOff;
        const dc = rect.c1 + cOff;
        const dk = `${dr}_${dc}`;
        nextEdits[dk] = item.value;
        if (item.formula) nextFormulas[dk] = item.formula;
        if (item.style) nextStyles[dk] = { ...item.style };
      });
    });
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas, styles: nextStyles });
    setSelectionRange({ r1: rect.r1, c1: rect.c1, r2: rect.r1 + transposed.length - 1, c2: rect.c1 + (transposed[0]?.length || 1) - 1 });
    setWorkbookDirty(true);
    setStatus(`Transposed range (${transposed.length}×${transposed[0]?.length || 0})`);
  }

  function applyTextTransform(mode: TextTransformMode) {
    if (appMode !== "workbook") { setStatus("Text transform is available in workbook mode"); return; }
    if (guardProtected("transform text")) return;
    const norm = normalizeResult(rawResult);
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    let changed = 0;
    for (const { row, col } of selectionCells()) {
      const k = `${row}_${col}`;
      if (activeSheet.formulas?.[k]) continue;
      const raw = k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[row]?.[col];
      if (raw === null || raw === undefined || String(raw) === "") continue;
      const next = transformCellText(raw, mode);
      if (next !== String(raw)) {
        nextEdits[k] = next;
        changed++;
      }
    }
    updateActiveSheet({ edits: nextEdits });
    setWorkbookDirty(true);
    setStatus(`Text ${mode}: updated ${changed} cell(s)`);
  }

  function fillUp() {
    if (appMode !== "workbook") { setStatus("Fill is available in workbook mode."); return; }
    const baseRect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    if (baseRect.r2 <= baseRect.r1) { setStatus("Select multiple rows to Fill Up"); return; }
    applyFill(
      { r1: baseRect.r2, c1: baseRect.c1, r2: baseRect.r2, c2: baseRect.c2 },
      { r1: baseRect.r1, c1: baseRect.c1, r2: baseRect.r2, c2: baseRect.c2 },
      `Filled up (${baseRect.r2 - baseRect.r1} row(s))`,
    );
  }

  function fillLeft() {
    if (appMode !== "workbook") { setStatus("Fill is available in workbook mode."); return; }
    const baseRect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    if (baseRect.c2 <= baseRect.c1) { setStatus("Select multiple columns to Fill Left"); return; }
    applyFill(
      { r1: baseRect.r1, c1: baseRect.c2, r2: baseRect.r2, c2: baseRect.c2 },
      { r1: baseRect.r1, c1: baseRect.c1, r2: baseRect.r2, c2: baseRect.c2 },
      `Filled left (${baseRect.c2 - baseRect.c1} column(s))`,
    );
  }

  function fillSeriesLinear() {
    if (appMode !== "workbook") { setStatus("Fill Series is available in workbook mode"); return; }
    if (guardProtected("fill series")) return;
    const rect = selectionRange;
    if (!rect || (rect.r1 === rect.r2 && rect.c1 === rect.c2)) {
      setStatus("Select a range of cells starting with the first value to fill a series");
      return;
    }
    const stepRaw = window.prompt("Step value for linear series:", "1");
    if (stepRaw === null) return;
    const step = Number(stepRaw);
    if (!Number.isFinite(step)) { setStatus("Invalid step value"); return; }
    const norm = normalizeResult(rawResult);
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const vertical = (rect.r2 - rect.r1) >= (rect.c2 - rect.c1);
    if (vertical) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        const startKey = `${rect.r1}_${c}`;
        const startVal = startKey in activeSheet.edits ? activeSheet.edits[startKey] : norm.rows[rect.r1]?.[c] ?? "";
        const series = buildFillSeriesValues(startVal, rect.r2 - rect.r1 + 1, step);
        series.forEach((v, i) => {
          const dk = `${rect.r1 + i}_${c}`;
          delete nextFormulas[dk];
          nextEdits[dk] = v;
        });
      }
    } else {
      for (let r = rect.r1; r <= rect.r2; r++) {
        const startKey = `${r}_${rect.c1}`;
        const startVal = startKey in activeSheet.edits ? activeSheet.edits[startKey] : norm.rows[r]?.[rect.c1] ?? "";
        const series = buildFillSeriesValues(startVal, rect.c2 - rect.c1 + 1, step);
        series.forEach((v, i) => {
          const dk = `${r}_${rect.c1 + i}`;
          delete nextFormulas[dk];
          nextEdits[dk] = v;
        });
      }
    }
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    setWorkbookDirty(true);
    setStatus(`Filled linear series (step ${step})`);
  }

  function runErrorCheck() {
    const errors = findSheetErrors(rows, activeSheet.edits);
    if (errors.length === 0) {
      setErrorCheckIndex(0);
      setStatus("Error check complete: no formula errors found on this sheet");
      return;
    }
    const idx = errorCheckIndex % errors.length;
    const hit = errors[idx];
    setErrorCheckIndex((idx + 1) % errors.length);
    selectCell(hit.row, hit.col);
    setStatus(`Error ${idx + 1}/${errors.length}: ${hit.value} at ${colIndexToLetter(hit.col)}${hit.row + 1}`);
  }

  function recalculateWorkbookNow() {
    if (appMode !== "workbook") {
      void runPage(activeSheet.offset, limit, activeSheet.sql, activeSheet.sort);
      return;
    }
    pushHistory();
    setSheets((prev) => recomputeWorkbookFormulas(prev, namedRanges));
    setStatus("Workbook recalculated");
  }

  function deleteActiveCellNote() {
    if (appMode === "workbook" && guardProtected("delete notes")) return;
    const key = `${activeCellPos.row}_${activeCellPos.col}`;
    if (!(activeSheet.notes || {})[key]) {
      setStatus(`No note on ${activeCellRef}`);
      return;
    }
    const notes = { ...(activeSheet.notes || {}) };
    delete notes[key];
    pushHistory();
    updateActiveSheet({ notes });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Removed note from ${activeCellRef}`);
  }

  function clearSelectionFormats() {
    if (appMode === "workbook" && guardProtected("clear formats")) return;
    pushHistory();
    const nextStyles = { ...activeSheet.styles };
    for (const { row, col } of selectionCells()) {
      delete nextStyles[`${row}_${col}`];
    }
    updateActiveSheet({ styles: nextStyles });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus("Cleared formatting");
  }

  const schemaSummary = useMemo(() => {
    if (!datasetInfo || datasetInfo.columns.length === 0) return "";
    return datasetInfo.columns.map((c) => `${c.name}${c.data_type ? ` (${c.data_type})` : ""}`).join(", ");
  }, [datasetInfo]);

  const fileName = useMemo(() => {
    const base = appMode === "workbook" ? (workbookPath || "Untitled") : (filePath || "Workbook1");
    const parts = base.split(/[/\\]/);
    return parts[parts.length - 1] || "Workbook1";
  }, [filePath, workbookPath, appMode]);

  function makeBlankWorkbook() {
    const cols: ColumnMeta[] = Array.from({ length: 12 }, (_, i) => ({ name: colIndexToLetter(i) }));
    const rows: unknown[][] = Array.from({ length: 60 }, () => Array.from({ length: 12 }, () => ""));
    return { columns: cols, rows };
  }

  function getMergedWorkbookRows() {
    const { rows } = normalizeResult(rawResult);
    return applyEditsToSparseRows(rows, activeSheet.edits);
  }


  function insertRow(at: number) {
    if (appMode !== "workbook") { setStatus("Row insert is available in workbook mode."); return; }
    if (guardProtected("insert rows")) return;
    pushHistory();
    const norm = normalizeResult(rawResult);
    const newRows = norm.rows.map((r) => [...r]);
    newRows.splice(at, 0, []);
    // shift edits/styles down
    const shiftMap = (obj: Record<string, any>) => {
      const out: Record<string, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        let r = Number(rStr); const c = Number(cStr);
        if (r >= at) r += 1;
        out[`${r}_${c}`] = v;
      }
      return out;
    };
    const shiftRowNums = (obj: Record<number, any>) => {
      const out: Record<number, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        let r = Number(k);
        if (r >= at) r += 1;
        out[r] = v;
      }
      return out;
    };
    const shiftHiddenRows = (arr: number[]) => arr.map((r) => (r >= at ? r + 1 : r));
    setRawResult({ columns: norm.columns, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    updateActiveSheet({ edits: shiftMap(activeSheet.edits), styles: shiftMap(activeSheet.styles), formulas: shiftMap(activeSheet.formulas || {}), validations: shiftMap(activeSheet.validations || {}), notes: shiftMap(activeSheet.notes || {}), rowHeights: shiftRowNums(activeSheet.rowHeights || {}), hiddenRows: shiftHiddenRows(activeSheet.hiddenRows || []), merges: shiftMergesInsertRow(activeSheet.merges || [], at) });
    setWorkbookDirty(true);
    setStatus(`Inserted row at ${at + 1}`);
  }

  function deleteRow(at: number) {
    if (appMode !== "workbook") { setStatus("Row delete is available in workbook mode."); return; }
    if (guardProtected("delete rows")) return;
    const norm = normalizeResult(rawResult);
    if (norm.rows.length <= 1) return;
    pushHistory();
    const newRows = norm.rows.map((r) => [...r]);
    newRows.splice(at, 1);
    const shiftMap = (obj: Record<string, any>) => {
      const out: Record<string, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        let r = Number(rStr); const c = Number(cStr);
        if (r === at) continue;
        if (r > at) r -= 1;
        out[`${r}_${c}`] = v;
      }
      return out;
    };
    const shiftRowNums = (obj: Record<number, any>) => {
      const out: Record<number, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        let r = Number(k);
        if (r === at) continue;
        if (r > at) r -= 1;
        out[r] = v;
      }
      return out;
    };
    const shiftHiddenRows = (arr: number[]) => arr.filter((r) => r !== at).map((r) => (r > at ? r - 1 : r));
    setRawResult({ columns: norm.columns, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    updateActiveSheet({ edits: shiftMap(activeSheet.edits), styles: shiftMap(activeSheet.styles), formulas: shiftMap(activeSheet.formulas || {}), validations: shiftMap(activeSheet.validations || {}), notes: shiftMap(activeSheet.notes || {}), rowHeights: shiftRowNums(activeSheet.rowHeights || {}), hiddenRows: shiftHiddenRows(activeSheet.hiddenRows || []), merges: shiftMergesDeleteRow(activeSheet.merges || [], at) });
    setWorkbookDirty(true);
    setStatus(`Deleted row ${at + 1}`);
  }

  function insertColumn(at: number) {
    if (appMode !== "workbook") { setStatus("Column insert is available in workbook mode."); return; }
    if (guardProtected("insert columns")) return;
    pushHistory();
    const norm = normalizeResult(rawResult);
    const newCols = [...norm.columns];
    newCols.splice(at, 0, { name: colIndexToLetter(at) });
    // rename columns to keep letters simple? easier keep existing names but ensure uniqueness; simplest: regenerate names as letters
    const renamed = newCols.map((c, i) => ({ ...c, name: /^[A-Z]+$/.test(c.name) ? colIndexToLetter(i) : c.name }));
    const newRows = norm.rows.map((r) => {
      const nr = [...r];
      if (at < nr.length) nr.splice(at, 0, "");
      return nr;
    });
    const shiftMap = (obj: Record<string, any>) => {
      const out: Record<string, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        const r = Number(rStr); let c = Number(cStr);
        if (c >= at) c += 1;
        out[`${r}_${c}`] = v;
      }
      return out;
    };
    setRawResult({ columns: renamed, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    updateActiveSheet({ edits: shiftMap(activeSheet.edits), styles: shiftMap(activeSheet.styles), formulas: shiftMap(activeSheet.formulas || {}), validations: shiftMap(activeSheet.validations || {}), notes: shiftMap(activeSheet.notes || {}), merges: shiftMergesInsertCol(activeSheet.merges || [], at) });
    setWorkbookDirty(true);
    setStatus(`Inserted column at ${colIndexToLetter(at)}`);
  }

  function deleteColumn(at: number) {
    if (appMode !== "workbook") { setStatus("Column delete is available in workbook mode."); return; }
    if (guardProtected("delete columns")) return;
    const norm = normalizeResult(rawResult);
    if (norm.columns.length <= 1) return;
    pushHistory();
    const newCols = norm.columns.filter((_, i) => i !== at).map((c, i) => ({ ...c, name: /^[A-Z]+$/.test(c.name) ? colIndexToLetter(i) : c.name }));
    const newRows = norm.rows.map((r) => r.filter((_, i) => i !== at));
    const shiftMap = (obj: Record<string, any>) => {
      const out: Record<string, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        const r = Number(rStr); let c = Number(cStr);
        if (c === at) continue;
        if (c > at) c -= 1;
        out[`${r}_${c}`] = v;
      }
      return out;
    };
    setRawResult({ columns: newCols, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    updateActiveSheet({ edits: shiftMap(activeSheet.edits), styles: shiftMap(activeSheet.styles), formulas: shiftMap(activeSheet.formulas || {}), validations: shiftMap(activeSheet.validations || {}), notes: shiftMap(activeSheet.notes || {}), merges: shiftMergesDeleteCol(activeSheet.merges || [], at) });
    setWorkbookDirty(true);
    setStatus(`Deleted column ${colIndexToLetter(at)}`);
  }

  function hideColumn(at: number) {
    if (appMode === "workbook" && guardProtected("hide columns")) return;
    const col = normalizeResult(rawResult).columns[at];
    if (!col) return;
    pushHistory();
    const key = col.name || `c_${at}`;
    const hidden = new Set(activeSheet.hiddenCols || []);
    hidden.add(key);
    updateActiveSheet({ hiddenCols: Array.from(hidden) });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Hid column ${colIndexToLetter(at)}`);
  }
  function unhideColumns() {
    if (appMode === "workbook" && guardProtected("unhide columns")) return;
    pushHistory();
    updateActiveSheet({ hiddenCols: [] });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus("Unhid all columns");
  }
  function hideRow(at: number) {
    if (appMode === "workbook" && guardProtected("hide rows")) return;
    pushHistory();
    const hidden = new Set(activeSheet.hiddenRows || []);
    hidden.add(at);
    updateActiveSheet({ hiddenRows: Array.from(hidden) });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Hid row ${at + activeSheet.offset + 1}`);
  }
  function unhideRows() {
    if (appMode === "workbook" && guardProtected("unhide rows")) return;
    pushHistory();
    updateActiveSheet({ hiddenRows: [] });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus("Unhid all rows");
  }

  function applyFill(source: MergeRange, dest: MergeRange, label: string) {
    if (appMode !== "workbook") { setStatus("Fill is available in workbook mode."); return; }
    if (guardProtected("fill cells")) return;
    const norm = normalizeResult(rawResult);
    const srcRows = source.r2 - source.r1 + 1;
    const srcCols = source.c2 - source.c1 + 1;
    if (srcRows <= 0 || srcCols <= 0) return;
    if (dest.r1 === source.r1 && dest.c1 === source.c1 && dest.r2 === source.r2 && dest.c2 === source.c2) return;
    {
      const destCells: Array<{ row: number; col: number }> = [];
      for (let r = dest.r1; r <= dest.r2; r++) for (let c = dest.c1; c <= dest.c2; c++) destCells.push({ row: r, col: c });
      const blockedSpill = firstBlockedSpill(destCells, false);
      if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
    }
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const nextStyles = { ...activeSheet.styles };
    const nextValidations = { ...(activeSheet.validations || {}) };
    const mod = (n: number, m: number) => ((n % m) + m) % m;
    const valAt = (rr: number, cc: number) => {
      const k = `${rr}_${cc}`;
      return k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[rr]?.[cc];
    };
    const numericSeries = (cells: Array<[number, number]>): number[] | null => {
      if (cells.length < 2) return null;
      const vals: number[] = [];
      for (const [rr, cc] of cells) {
        if (activeSheet.formulas?.[`${rr}_${cc}`]) return null;
        const raw = valAt(rr, cc);
        if (raw === null || raw === undefined || String(raw).trim() === "") return null;
        const n = Number(raw);
        if (!Number.isFinite(n)) return null;
        vals.push(n);
      }
      return vals;
    };
    const vSeries = srcCols === 1 ? numericSeries(Array.from({ length: srcRows }, (_, i) => [source.r1 + i, source.c1] as [number, number])) : null;
    const hSeries = srcRows === 1 ? numericSeries(Array.from({ length: srcCols }, (_, i) => [source.r1, source.c1 + i] as [number, number])) : null;
    const seriesAt = (vals: number[], index: number) => {
      const first = vals[0];
      const last = vals[vals.length - 1];
      const step = (last - first) / (vals.length - 1);
      return Math.round((first + step * index) * 1e9) / 1e9;
    };
    for (let r = dest.r1; r <= dest.r2; r++) {
      for (let c = dest.c1; c <= dest.c2; c++) {
        if (r >= source.r1 && r <= source.r2 && c >= source.c1 && c <= source.c2) continue;
        const sr = source.r1 + mod(r - source.r1, srcRows);
        const sc = source.c1 + mod(c - source.c1, srcCols);
        const sk = `${sr}_${sc}`;
        const dk = `${r}_${c}`;
        const srcBase = norm.rows[sr]?.[sc];
        const srcVal = sk in activeSheet.edits ? activeSheet.edits[sk] : srcBase;
        let seriesVal: number | null = null;
        if (vSeries && c === source.c1) seriesVal = seriesAt(vSeries, r - source.r1);
        else if (hSeries && r === source.r1) seriesVal = seriesAt(hSeries, c - source.c1);
        nextEdits[dk] = seriesVal !== null ? seriesVal : (srcVal === undefined || srcVal === null ? "" : srcVal);
        const srcFormula = (activeSheet.formulas || {})[sk];
        if (srcFormula && seriesVal === null) nextFormulas[dk] = translateFormula(srcFormula, r - sr, c - sc);
        else delete nextFormulas[dk];
        if (activeSheet.styles[sk]) nextStyles[dk] = { ...activeSheet.styles[sk] };
        else delete nextStyles[dk];
        if ((activeSheet.validations || {})[sk]) nextValidations[dk] = { ...(activeSheet.validations || {})[sk] };
        else delete nextValidations[dk];
      }
    }
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas, styles: nextStyles, validations: nextValidations });
    setWorkbookDirty(true);
    setStatus(label);
  }

  function fillDown() {
    if (appMode !== "workbook") { setStatus("Fill is available in workbook mode."); return; }
    const norm = normalizeResult(rawResult);
    const baseRect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const r2 = selectionRange && baseRect.r2 > baseRect.r1 ? baseRect.r2 : norm.rows.length - 1;
    if (r2 <= baseRect.r1) return;
    applyFill(
      { r1: baseRect.r1, c1: baseRect.c1, r2: baseRect.r1, c2: baseRect.c2 },
      { r1: baseRect.r1, c1: baseRect.c1, r2, c2: baseRect.c2 },
      `Filled down (${r2 - baseRect.r1} row(s))`,
    );
  }
  function fillRight() {
    if (appMode !== "workbook") { setStatus("Fill is available in workbook mode."); return; }
    const norm = normalizeResult(rawResult);
    const baseRect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const c2 = selectionRange && baseRect.c2 > baseRect.c1 ? baseRect.c2 : norm.columns.length - 1;
    if (c2 <= baseRect.c1) return;
    applyFill(
      { r1: baseRect.r1, c1: baseRect.c1, r2: baseRect.r2, c2: baseRect.c1 },
      { r1: baseRect.r1, c1: baseRect.c1, r2: baseRect.r2, c2 },
      `Filled right (${c2 - baseRect.c1} column(s))`,
    );
  }

  function mergeSelection(center = true, across = false) {
    if (appMode !== "workbook") { setStatus("Merge is available in workbook mode."); return; }
    if (guardProtected("merge cells")) return;
    const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    if (rect.r1 === rect.r2 && rect.c1 === rect.c2) { unmergeSelection(); return; }
    pushHistory();
    const newEdits = { ...activeSheet.edits };
    const newFormulas = { ...(activeSheet.formulas || {}) };
    const newStyles = { ...activeSheet.styles };
    const clearCovered = (r1: number, c1: number, r2: number, c2: number) => {
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (r === r1 && c === c1) continue;
          const k = `${r}_${c}`;
          newEdits[k] = "";
          delete newFormulas[k];
        }
      }
    };
    let merges = (activeSheet.merges || []).filter((m) => m.r2 < rect.r1 || m.r1 > rect.r2 || m.c2 < rect.c1 || m.c1 > rect.c2);
    if (across) {
      for (let r = rect.r1; r <= rect.r2; r++) {
        if (rect.c2 > rect.c1) {
          merges = [...merges, { r1: r, c1: rect.c1, r2: r, c2: rect.c2 }];
          clearCovered(r, rect.c1, r, rect.c2);
        }
      }
    } else {
      merges = [...merges, { r1: rect.r1, c1: rect.c1, r2: rect.r2, c2: rect.c2 }];
      clearCovered(rect.r1, rect.c1, rect.r2, rect.c2);
      if (center) {
        const k = `${rect.r1}_${rect.c1}`;
        newStyles[k] = { ...(newStyles[k] || {}), align: "center" };
      }
    }
    updateActiveSheet({ merges, edits: newEdits, formulas: newFormulas, styles: newStyles });
    setWorkbookDirty(true);
    const anchorKey = `${rect.r1}_${rect.c1}`;
    const norm = normalizeResult(rawResult);
    const anchorVal = anchorKey in newEdits ? newEdits[anchorKey] : norm.rows[rect.r1]?.[rect.c1];
    const anchorFormula = newFormulas[anchorKey];
    setActiveCellPos({ row: rect.r1, col: rect.c1 });
    setAnchorCell({ row: rect.r1, col: rect.c1 });
    setActiveCellRef(`${colIndexToLetter(rect.c1)}${rect.r1 + activeSheet.offset + 1}`);
    setCellInput(anchorFormula ? anchorFormula : (anchorVal === null || anchorVal === undefined ? "" : String(anchorVal)));
    setActiveCellPreview(anchorFormula ? anchorFormula : formatCellValue(anchorVal, newStyles[anchorKey]));
    setStatus(`Merged ${refFromRect(rect)}`);
  }

  function unmergeSelection() {
    if (appMode !== "workbook") { setStatus("Unmerge is available in workbook mode."); return; }
    if (guardProtected("unmerge cells")) return;
    const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const merges = activeSheet.merges || [];
    const remaining = merges.filter((m) => m.r2 < rect.r1 || m.r1 > rect.r2 || m.c2 < rect.c1 || m.c1 > rect.c2);
    if (remaining.length === merges.length) { setStatus("No merged cells in selection"); return; }
    pushHistory();
    updateActiveSheet({ merges: remaining });
    setWorkbookDirty(true);
    setStatus(`Unmerged ${merges.length - remaining.length} range(s)`);
  }

  function toggleSheetProtection() {
    if (appMode !== "workbook") { setStatus("Protection is available in workbook mode."); return; }
    pushHistory();
    if (activeSheet.protected) {
      updateActiveSheet({ protected: false });
      setStatus("Sheet unprotected");
    } else {
      updateActiveSheet({ protected: true });
      setStatus("Sheet protected — locked cells are read-only (unlock cells before protecting)");
    }
    setWorkbookDirty(true);
  }

  function setSelectionLocked(locked: boolean) {
    if (appMode !== "workbook") { setStatus("Locking is available in workbook mode."); return; }
    if (guardProtected("change cell locking")) return;
    pushHistory();
    const nextStyles = { ...activeSheet.styles };
    const cells = selectionCells();
    for (const { row, col } of cells) {
      const k = `${row}_${col}`;
      nextStyles[k] = { ...(nextStyles[k] || {}), locked };
    }
    updateActiveSheet({ styles: nextStyles });
    setWorkbookDirty(true);
    setStatus(`${locked ? "Locked" : "Unlocked"} ${cells.length} cell(s)`);
  }

  function saveNamedRange(nameInput: string, refersToInput: string, oldName?: string): boolean {
    const name = nameInput.trim();
    const refersTo = refersToInput.trim();
    if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name)) {
      setError("Invalid range name. Use letters/numbers/underscore and don't use cell-like names (e.g. A1).");
      setStatus("Invalid range name");
      return false;
    }
    if (!refersTo) {
      setError("Enter a cell or range reference (e.g. Sheet1!A1:B10).");
      setStatus("Missing reference");
      return false;
    }
    const lookupOld = (oldName ?? name).toLowerCase();
    const next = [
      ...namedRanges.filter((n) => n.name.toLowerCase() !== lookupOld && n.name.toLowerCase() !== name.toLowerCase()),
      { name, refersTo },
    ];
    pushHistory();
    setNamedRanges(next);
    if (appMode === "workbook") {
      setSheets((prev) => recomputeWorkbookFormulas(prev, next));
      setWorkbookDirty(true);
    }
    setError(null);
    setStatus(`Defined name ${name}`);
    return true;
  }

  function defineNamedRange() {
    const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const defaultRef = refFromRect(rect, true);
    const name = window.prompt("Name for this range:", "MyRange");
    if (name == null) return;
    const refersTo = window.prompt("Refers to (cell/range):", defaultRef);
    if (refersTo == null) return;
    saveNamedRange(name, refersTo);
  }

  async function navigateToRef(input: string) {
    let raw = input.trim().replace(/^=/, "");
    if (!raw) return;
    const named = namedRanges.find((n) => n.name.toLowerCase() === raw.toLowerCase());
    if (named) raw = named.refersTo.trim().replace(/^=/, "");
    raw = raw.replace(/\$/g, "");
    let sheetName: string | undefined;
    const sheetMatch = raw.match(/^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!(.+)$/);
    if (sheetMatch) {
      sheetName = sheetMatch[1] ? sheetMatch[1].replace(/''/g, "'") : sheetMatch[2];
      raw = sheetMatch[3].trim();
    }
    const m = raw.match(/^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/);
    if (!m) { setStatus(`Invalid reference: ${input}`); setNameBoxValue(activeCellRef); return; }
    let c1 = letterToColIndex(m[1].toUpperCase());
    let r1 = Number(m[2]) - 1;
    let c2 = m[3] ? letterToColIndex(m[3].toUpperCase()) : c1;
    let r2 = m[4] ? Number(m[4]) - 1 : r1;
    if (c2 < c1) [c1, c2] = [c2, c1];
    if (r2 < r1) [r1, r2] = [r2, r1];
    let targetIdx = activeSheetIdxRef.current;
    if (sheetName) {
      const idx = sheetsRef.current.findIndex((s) => s.name.toLowerCase() === sheetName!.toLowerCase());
      if (idx < 0) { setStatus(`Sheet not found: ${sheetName}`); setNameBoxValue(activeCellRef); return; }
      targetIdx = idx;
    }
    let targetSheet = sheetsRef.current[targetIdx];
    if (!targetSheet) return;
    if (targetSheet.loaded === false) {
      if (!workbookPath) { setStatus(`Sheet "${targetSheet.name}" is not loaded`); return; }
      setStatus(`Loading sheet "${targetSheet.name}"...`);
      const loaded = await loadSheetAtIndex(workbookPath, targetIdx, loadSessionRef.current);
      if (!loaded) { setStatus(`Could not load sheet "${targetSheet.name}"`); return; }
      targetSheet = loaded;
    }
    const norm = normalizeResult(targetSheet.data);
    const maxRow = Math.max(0, norm.rows.length - 1);
    const maxCol = Math.max(0, norm.columns.length - 1);
    c1 = Math.max(0, Math.min(maxCol, c1)); c2 = Math.max(0, Math.min(maxCol, c2));
    r1 = Math.max(0, Math.min(maxRow, r1)); r2 = Math.max(0, Math.min(maxRow, r2));
    if (targetIdx !== activeSheetIdxRef.current) {
      setActiveSheetIdx(targetIdx);
      activeSheetIdxRef.current = targetIdx;
      setDatasetInfo({ columns: norm.columns, rowCount: norm.totalRows, rawText: null });
      setFormulaResult(null);
      setNameBoxValue(`${colIndexToLetter(c1)}${r1 + 1}`);
    }
    setActiveCellPos({ row: r1, col: c1 });
    setActiveCellRef(`${colIndexToLetter(c1)}${r1 + 1}`);
    setAnchorCell({ row: r1, col: c1 });
    if (r1 !== r2 || c1 !== c2) setSelectionRange({ r1, c1, r2, c2 });
    else setSelectionRange(null);
    const key = `${r1}_${c1}`;
    const val = key in targetSheet.edits ? targetSheet.edits[key] : norm.rows[r1]?.[c1];
    const formula = (targetSheet.formulas || {})[key];
    const meta = targetSheet.styles[key];
    setCellInput(formula ? formula : (val === null || val === undefined ? "" : String(val)));
    setActiveCellPreview(formula ? formula : formatCellValue(val, meta));
    setNameBoxOpen(false);
    window.setTimeout(() => {
      const gridRow = gridIndexForSheetRow(r1);
      gridApiRef.current?.ensureIndexVisible?.(gridRow);
      gridApiRef.current?.ensureColumnVisible?.(`c_${c1}`);
      gridApiRef.current?.setFocusedCell?.(gridRow, `c_${c1}`);
    }, 0);
    setStatus(sheetName ? `Moved to ${sheetName}!${colIndexToLetter(c1)}${r1 + 1}` : `Moved to ${colIndexToLetter(c1)}${r1 + 1}`);
  }
  function removeDuplicateRows() {
    if (appMode !== "workbook") { setStatus("Remove duplicates is available in workbook mode."); return; }
    if (guardProtected("modify rows")) return;
    pushHistory();
    const norm = normalizeResult(rawResult);
    const effectiveRows = applyEditsToSparseRows(norm.rows, activeSheet.edits);
    const seen = new Set<string>();
    const kept: string[][] = [];
    const oldToNew = new Map<number, number>();
    effectiveRows.forEach((merged, rIdx) => {
      const key = JSON.stringify(merged);
      if (!seen.has(key)) {
        seen.add(key);
        oldToNew.set(rIdx, kept.length);
        kept.push(merged);
      }
    });
    // rebuild edits/styles/formulas for kept rows
    const remap = (obj: Record<string, any>) => {
      const out: Record<string, any> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        const newR = oldToNew.get(Number(rStr));
        if (newR !== undefined) out[`${newR}_${cStr}`] = v;
      }
      return out;
    };
    const remappedMerges: MergeRange[] = [];
    for (const m of activeSheet.merges || []) {
      const keptRows: number[] = [];
      for (let r = m.r1; r <= m.r2; r++) {
        const newR = oldToNew.get(r);
        if (newR !== undefined) keptRows.push(newR);
      }
      if (keptRows.length === 0) continue;
      const r1 = Math.min(...keptRows);
      const r2 = Math.max(...keptRows);
      if (r1 === r2 && m.c1 === m.c2) continue;
      remappedMerges.push({ r1, c1: m.c1, r2, c2: m.c2 });
    }
    setRawResult({ columns: norm.columns, rows: kept, total_rows: kept.length, elapsed_ms: 0 });
    updateActiveSheet({ edits: {}, formulas: remap(activeSheet.formulas || {}), styles: remap(activeSheet.styles), validations: remap(activeSheet.validations || {}), notes: remap(activeSheet.notes || {}), merges: remappedMerges });
    setWorkbookDirty(true);
    setStatus(`Removed duplicates: ${norm.rows.length - kept.length} row(s) removed`);
  }
  function textToColumns() {
    if (appMode !== "workbook") { setStatus("Text to Columns is available in workbook mode."); return; }
    if (guardProtected("split columns")) return;
    const delim = window.prompt("Delimiter for Text to Columns (e.g. , or ; or | or \\t for tab):", ",");
    if (delim == null) return;
    const d = delim === "\\t" ? "\t" : delim;
    pushHistory();
    const norm = normalizeResult(rawResult);
    const c = activeCellPos.col;
    const effectiveRows = applyEditsToSparseRows(norm.rows, activeSheet.edits);
    const splitRows = effectiveRows.map((row) => String(row[c] ?? "").split(d));
    let maxParts = 1;
    for (const parts of splitRows) if (parts.length > maxParts) maxParts = parts.length;
    let newCols = [...norm.columns];
    // add extra columns if needed
    while (newCols.length < c + maxParts) newCols.push({ name: colIndexToLetter(newCols.length) });
    newCols = newCols.map((col, i) => ({ ...col, name: /^[A-Z]+$/.test(col.name) ? colIndexToLetter(i) : col.name }));
    const newRows = effectiveRows.map((row, rIdx) => {
      const nr = [...row];
      const parts = splitRows[rIdx] || [""];
      for (let i = 0; i < parts.length; i++) {
        const idx = c + i;
        const part = parts[i];
        if (idx < nr.length) nr[idx] = part;
        else if (part !== "") {
          while (nr.length < idx) nr.push("");
          nr[idx] = part;
        }
      }
      // Trim trailing empties (including any cells after the split segment).
      return trimSparseRow(nr);
    });
    setRawResult({ columns: newCols, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    // clear edits/merges for simplicity (values baked)
    updateActiveSheet({ edits: {}, formulas: {}, merges: [] });
    setWorkbookDirty(true);
    setStatus(`Split column ${colIndexToLetter(c)} into ${maxParts} column(s)`);
  }

  function sortWorkbookRows(direction: "ASC" | "DESC", colIdx = activeCellPos.col) {
    if (appMode !== "workbook") {
      const colName = normalizeResult(rawResult).columns[colIdx]?.name;
      if (colName) void runPage(0, limit, activeSheet.sql, { column: colName, direction });
      return;
    }
    if (guardProtected("sort rows")) return;
    const norm = normalizeResult(rawResult);
    if (norm.rows.length < 2 || colIdx < 0 || colIdx >= norm.columns.length) return;
    pushHistory();
    const valAt = (rr: number, cc: number) => {
      const k = `${rr}_${cc}`;
      return k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[rr]?.[cc];
    };
    const cellText = (rr: number, cc: number) => {
      const v = valAt(rr, cc);
      return v === null || v === undefined ? "" : String(v).trim();
    };
    const rowZeroTexts = Array.from({ length: norm.columns.length }, (_, c) => cellText(0, c));
    const rowZeroHasText = rowZeroTexts.some((t) => t !== "" && !Number.isFinite(Number(t)));
    const sortStart = norm.rows.length > 1 && rowZeroHasText ? 1 : 0;
    const indices = Array.from({ length: norm.rows.length - sortStart }, (_, i) => sortStart + i);
    indices.sort((a, b) => {
      const sa = cellText(a, colIdx);
      const sb = cellText(b, colIdx);
      if (sa === "" && sb === "") return a - b;
      if (sa === "") return 1;
      if (sb === "") return -1;
      const na = Number(sa);
      const nb = Number(sb);
      let cmp = Number.isFinite(na) && Number.isFinite(nb)
        ? na - nb
        : sa.localeCompare(sb, undefined, { numeric: true, sensitivity: "base" });
      if (cmp === 0) cmp = a - b;
      return direction === "ASC" ? cmp : -cmp;
    });
    const oldToNew = new Map<number, number>();
    for (let r = 0; r < sortStart; r++) oldToNew.set(r, r);
    indices.forEach((oldR, j) => oldToNew.set(oldR, sortStart + j));
    const newRows = norm.rows.map((row, r) => [...(r < sortStart ? row : norm.rows[indices[r - sortStart]])]);
    function remapEntries<T>(obj: Record<string, T>, translate = false): Record<string, T> {
      const out: Record<string, T> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        const oldR = Number(rStr);
        const newR = oldToNew.get(oldR);
        if (newR === undefined) continue;
        out[`${newR}_${cStr}`] = translate && typeof v === "string"
          ? (translateFormula(v, newR - oldR, 0) as unknown as T)
          : v;
      }
      return out;
    }
    const nextRowHeights: Record<number, number> = {};
    for (const [k, h] of Object.entries(activeSheet.rowHeights || {})) {
      const newR = oldToNew.get(Number(k));
      if (newR !== undefined) nextRowHeights[newR] = h;
    }
    const nextHiddenRows = (activeSheet.hiddenRows || [])
      .map((r) => oldToNew.get(r))
      .filter((r): r is number => r !== undefined);
    const nextMerges: MergeRange[] = [];
    for (const m of activeSheet.merges || []) {
      const rows: number[] = [];
      for (let rr = m.r1; rr <= m.r2; rr++) {
        const nr = oldToNew.get(rr);
        if (nr !== undefined) rows.push(nr);
      }
      if (rows.length === 0) continue;
      rows.sort((a, b) => a - b);
      const contiguous = rows.every((v, i) => i === 0 || v === rows[i - 1] + 1);
      if (!contiguous) continue;
      nextMerges.push({ ...m, r1: rows[0], r2: rows[rows.length - 1] });
    }
    setRawResult({ columns: norm.columns, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    updateActiveSheet({
      edits: remapEntries(activeSheet.edits),
      formulas: remapEntries(activeSheet.formulas || {}, true),
      styles: remapEntries(activeSheet.styles),
      validations: remapEntries(activeSheet.validations || {}),
      notes: remapEntries(activeSheet.notes || {}),
      rowHeights: nextRowHeights,
      hiddenRows: nextHiddenRows,
      merges: nextMerges,
    });
    setWorkbookDirty(true);
    setStatus(`Sorted ${direction === "ASC" ? "A→Z" : "Z→A"} by column ${colIndexToLetter(colIdx)}${sortStart === 1 ? " (header row kept)" : ""}`);
  }

  function applyMultiLevelSort() {
    if (appMode !== "workbook") {
      setStatus("Multi-level sort is available in workbook mode");
      return;
    }
    if (guardProtected("sort rows")) return;
    const levels = multiSortLevels.filter((_, idx) => multiSortEnabled[idx]);
    if (levels.length === 0) {
      setStatus("Enable at least one sort level");
      return;
    }
    const norm = normalizeResult(rawResult);
    if (norm.rows.length < 2) return;
    const startRow = multiSortHasHeader ? 1 : 0;
    const getCellText = (rr: number, cc: number) => {
      const k = `${rr}_${cc}`;
      const v = k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[rr]?.[cc];
      return v === null || v === undefined ? "" : String(v);
    };
    const indices = multiLevelSortIndices(norm.rows.length, startRow, levels, getCellText);
    const oldToNew = new Map<number, number>();
    for (let r = 0; r < startRow; r++) oldToNew.set(r, r);
    indices.forEach((oldR, j) => oldToNew.set(oldR, startRow + j));
    const newRows = norm.rows.map((row, r) => [...(r < startRow ? row : norm.rows[indices[r - startRow]])]);
    const remapEntries = <T,>(obj: Record<string, T>, translate = false): Record<string, T> => {
      const out: Record<string, T> = {};
      for (const [k, v] of Object.entries(obj)) {
        const [rStr, cStr] = k.split("_");
        const oldR = Number(rStr);
        const newR = oldToNew.get(oldR);
        if (newR === undefined) continue;
        out[`${newR}_${cStr}`] = translate && typeof v === "string"
          ? (translateFormula(v, newR - oldR, 0) as unknown as T)
          : v;
      }
      return out;
    };
    pushHistory();
    setRawResult({ columns: norm.columns, rows: newRows, total_rows: newRows.length, elapsed_ms: 0 });
    updateActiveSheet({
      edits: remapEntries(activeSheet.edits),
      formulas: remapEntries(activeSheet.formulas || {}, true),
      styles: remapEntries(activeSheet.styles),
      validations: remapEntries(activeSheet.validations || {}),
      notes: remapEntries(activeSheet.notes || {}),
    });
    setWorkbookDirty(true);
    setShowMultiSortDialog(false);
    const summary = levels.map((lv) => `${colIndexToLetter(lv.col)} ${lv.direction === "ASC" ? "A→Z" : "Z→A"}`).join(", ");
    setStatus(`Sorted by ${summary}${multiSortHasHeader ? " (header kept)" : ""}`);
  }

  function runGoalSeekSolver() {
    if (appMode !== "workbook") {
      setStatus("Goal Seek is available in workbook mode");
      return;
    }
    if (guardProtected("run Goal Seek")) return;
    const setPos = parseCellRef(goalSeekSetRef);
    const chgPos = parseCellRef(goalSeekChangingRef);
    const target = Number(goalSeekTarget);
    if (!setPos || !chgPos) {
      setStatus("Goal Seek: enter valid cell references (e.g. C5 and B2)");
      return;
    }
    if (!Number.isFinite(target)) {
      setStatus("Goal Seek: enter a valid numeric target value");
      return;
    }
    const setKey = `${setPos.row}_${setPos.col}`;
    const chgKey = `${chgPos.row}_${chgPos.col}`;
    const formula = activeSheet.formulas?.[setKey];
    if (!formula) {
      setStatus(`Goal Seek: target cell ${goalSeekSetRef.toUpperCase()} must contain a formula`);
      return;
    }
    const norm = normalizeResult(rawResult);
    const rawGuess = chgKey in activeSheet.edits ? activeSheet.edits[chgKey] : norm.rows[chgPos.row]?.[chgPos.col];
    const initialGuess = Number.isFinite(Number(rawGuess)) && String(rawGuess ?? "").trim() !== "" ? Number(rawGuess) : 0;

    const evalAt = (x: number): number => {
      const trialEdits = { ...activeSheet.edits, [chgKey]: x };
      delete trialEdits[setKey];
      const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, trialEdits, undefined, setPos.row, setPos.col);
      const val = evaluateFormulaValue(formula, ctx);
      if (isFormulaError(val)) return NaN;
      const n = Number(formulaValueToCellValue(val));
      return Number.isFinite(n) ? n : NaN;
    };

    const res = solveGoalSeek(evalAt, target, initialGuess);
    const roundedX = Number.isInteger(res.x) ? res.x : Number(res.x.toFixed(6));
    pushHistory();
    const nextEdits = { ...activeSheet.edits, [chgKey]: roundedX };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    delete nextFormulas[chgKey];
    const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, nextEdits, undefined, setPos.row, setPos.col);
    const outVal = evaluateFormulaValue(formula, ctx);
    nextEdits[setKey] = formulaValueToCellValue(outVal);
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    setSheets((prev) => recomputeWorkbookFormulas(prev.map((sh, i) => (i === activeSheetIdx ? { ...sh, edits: nextEdits, formulas: nextFormulas } : sh)), namedRanges));
    setWorkbookDirty(true);
    setShowGoalSeekDialog(false);
    if (res.converged) {
      setStatus(`Goal Seek converged: ${colIndexToLetter(chgPos.col)}${chgPos.row + 1} = ${roundedX} → ${colIndexToLetter(setPos.col)}${setPos.row + 1} = ${res.fx.toFixed(4)}`);
    } else {
      setStatus(`Goal Seek best estimate: ${colIndexToLetter(chgPos.col)}${chgPos.row + 1} = ${roundedX} (diff ${res.error.toExponential(2)})`);
    }
  }

  function resetWorkbookViewState() {
    setGridEpoch((n) => n + 1);
    setNamedRanges([]);
    setShowNameManager(false);
    setShowCfManager(false);
    setPrintPreviewOpen(false);
    setShowFormatCells(false);
    setShowChart(false);
    setShowFormulas(false);
    setShowEmbeddedVisuals(true);
    setEmbeddedVisualsCollapsed(true);
    setChartType("column");
    setNameBoxOpen(false);
    setNameBoxValue("A1");
    setNewRangeName("");
    setNewRangeRef("");
    setSelectionRange(null);
    setSelectionKind("cells");
    setCtrlAArmed(null);
    setAnchorCell(null);
    setContextMenu(null);
    setFillDrag(null);
    setFillHandlePos(null);
    setFormatPainter(null);
    setActiveCellPos({ row: 0, col: 0 });
    setActiveCellRef("A1");
    setActiveCellPreview("");
    setCellInput("");
    setFormulaResult(null);
    setFindText("");
    setReplaceText("");
    setShowFindReplace(false);
    setQuickFilter("");
    setShowSchemaBar(false);
    setError(null);
  }

  async function onNewWorkbook() {
    if (!confirmDiscardChanges()) return;
    loadSessionRef.current++;
    sheetLoadPromisesRef.current.clear();
    setError(null);
    const blank = makeBlankWorkbook();
    setAppMode("workbook");
    setWorkbookPath(null);
    setWorkbookDirty(false);
    setFilePath("");
    setDatasetInfo(null);
    const fresh: SheetState[] = [{ name: "Sheet1", sql: SQL_PRESETS[0].sql, sort: null, offset: 0, edits: {}, spillSources: {}, styles: {}, formulas: {}, colWidths: {}, rowHeights: {}, hiddenCols: [], hiddenRows: [], validations: {}, notes: {}, cfRules: [], merges: [], freezeCols: 0, freezeRows: 0, rowAligned: true, loaded: true, charts: [], images: [], tables: [], pivotTables: [], sparklines: [], slicers: [], timelines: [], textBoxes: [], shapes: [], checkboxes: [], formControls: [], symbols: [], drawings: [], data: { columns: blank.columns, rows: blank.rows, total_rows: blank.rows.length, elapsed_ms: 0 } }];
    sheetsRef.current = fresh;
    setSheets(fresh);
    setActiveSheetIdx(0);
    resetHistory();
    resetWorkbookViewState();
    setStatus("New blank workbook");
  }

  async function onOpenSpreadsheet() {
    if (!confirmDiscardChanges()) return;
    setError(null);
    setBusy(true);
    setGridLoading(true);
    try {
      const selected = await open({
        multiple: false,
        filters: [{ name: "Spreadsheets", extensions: ["csv", "xlsx", "xlsm", "xls", "ods"] }],
      });
      const chosen = Array.isArray(selected) ? selected[0] : selected;
      if (!chosen) {
        setStatus("No file selected");
        return;
      }
      await openSpreadsheetPath(String(chosen));
    } catch (err) {
      setError(String(err));
      setStatus("Failed to open spreadsheet");
    } finally {
      setBusy(false);
      setGridLoading(false);
    }
  }

  async function openSpreadsheetPath(targetPath: string) {
    const session = ++loadSessionRef.current;
    sheetLoadPromisesRef.current.clear();
    setStatus(`Opening spreadsheet: ${targetPath}...`);
    const lower = targetPath.toLowerCase();
    let loadedSheets: SheetState[];
    let loadedNamedRanges: NamedRange[] = [];
    let firstCols: ColumnMeta[] = [];
    let firstRowsCount: number | null = null;
    let initialSheetIdx = 0;
    let lazySheetCount = 0;

    if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls") || lower.endsWith(".ods")) {
      // One Rust call: parse workbook index once and return summary + active sheet.
      // This avoids a second zip/XML parse on open (important for large xlsm workbooks).
      let opened: { summary: WorkbookSummary; sheetIndex: number; sheet: WorkbookSheetData } | null = null;
      try {
        opened = await invoke<{ summary: WorkbookSummary; sheetIndex: number; sheet: WorkbookSheetData }>("read_workbook_open", { path: targetPath, sheetIndex: null });
      } catch {
        // Backward-compatible fallback for older desktop binaries.
        opened = null;
      }
      if (loadSessionRef.current !== session) return;
      if (opened) {
        const summary = opened.summary;
        const rawNames = Array.isArray(summary?.sheets) ? summary.sheets.map((s) => (typeof s === "string" ? s : String((s as any)?.name || ""))) : [];
        const names = rawNames.map((n) => n.trim()).filter(Boolean);
        const sheetNames = names.length > 0 ? names : ["Sheet1"];
        const rawActiveIdx = Number(opened?.sheetIndex ?? summary?.activeSheetIndex);
        initialSheetIdx = Number.isFinite(rawActiveIdx) ? Math.min(sheetNames.length - 1, Math.max(0, Math.floor(rawActiveIdx))) : 0;
        const rawNamed = Array.isArray(summary?.namedRanges) ? summary.namedRanges : [];
        loadedNamedRanges = rawNamed
          .map((n) => ({ name: String((n as any)?.name || "").trim(), refersTo: String((n as any)?.refersTo || "").trim().replace(/^=/, "") }))
          .filter((n) => n.name && n.refersTo);
        lazySheetCount = sheetNames.length;
        setStatus(`Opening spreadsheet: ${targetPath} — loading "${sheetNames[initialSheetIdx]}" (${sheetNames.length} sheet${sheetNames.length === 1 ? "" : "s"})...`);
        const firstSheet = mapWorkbookSheetToState(opened.sheet);
        firstSheet.name = sheetNames[initialSheetIdx] || firstSheet.name;
        const list: SheetState[] = sheetNames.map((name, idx) => (idx === initialSheetIdx ? firstSheet : makePlaceholderSheet(name)));
        loadedSheets = recomputeLoadedWorkbookSheets(list, loadedNamedRanges);
        const first = normalizeResult(loadedSheets[initialSheetIdx].data);
        firstCols = first.columns;
        firstRowsCount = first.totalRows;
      } else {
        const summary = await invoke<WorkbookSummary | WorkbookSheetData[]>("read_workbook_summary", { path: targetPath });
        if (loadSessionRef.current !== session) return;
        const rawNames = Array.isArray(summary)
          ? summary.map((s) => (typeof s === "string" ? s : String((s as any)?.name || "")))
          : Array.isArray(summary?.sheets)
          ? summary.sheets.map((s) => (typeof s === "string" ? s : String((s as any)?.name || "")))
          : [];
        const names = rawNames.map((n) => n.trim()).filter(Boolean);
        const sheetNames = names.length > 0 ? names : ["Sheet1"];
        const rawActiveIdx = Array.isArray(summary) ? 0 : Number(summary?.activeSheetIndex);
        initialSheetIdx = Number.isFinite(rawActiveIdx) ? Math.min(sheetNames.length - 1, Math.max(0, Math.floor(rawActiveIdx))) : 0;
        const rawNamed = Array.isArray(summary) ? [] : Array.isArray((summary as any)?.namedRanges) ? (summary as any).namedRanges : [];
        loadedNamedRanges = rawNamed
          .map((n: any) => ({ name: String(n?.name || "").trim(), refersTo: String(n?.refersTo || "").trim().replace(/^=/, "") }))
          .filter((n: any) => n.name && n.refersTo);
        lazySheetCount = sheetNames.length;
        setStatus(`Opening spreadsheet: ${targetPath} — loading "${sheetNames[initialSheetIdx]}" (${sheetNames.length} sheet${sheetNames.length === 1 ? "" : "s"})...`);
        const firstData = await invoke<WorkbookSheetData>("read_workbook_sheet", { path: targetPath, index: initialSheetIdx });
        if (loadSessionRef.current !== session) return;
        const firstSheet = mapWorkbookSheetToState(firstData);
        firstSheet.name = sheetNames[initialSheetIdx] || firstSheet.name;
        const list: SheetState[] = sheetNames.map((name, idx) => (idx === initialSheetIdx ? firstSheet : makePlaceholderSheet(name)));
        loadedSheets = recomputeLoadedWorkbookSheets(list, loadedNamedRanges);
        const first = normalizeResult(loadedSheets[initialSheetIdx].data);
        firstCols = first.columns;
        firstRowsCount = first.totalRows;
      }
    } else {
      const res = await invoke<QueryPageResult>("read_spreadsheet", { path: targetPath });
      if (loadSessionRef.current !== session) return;
      const normalized = normalizeResult(res);
      firstCols = normalized.columns;
      firstRowsCount = normalized.totalRows;
      loadedSheets = [{ name: "Sheet1", sql: SQL_PRESETS[0].sql, sort: null, offset: 0, edits: {}, spillSources: {}, styles: {}, formulas: {}, colWidths: {}, rowHeights: {}, hiddenCols: [], hiddenRows: [], validations: {}, notes: {}, cfRules: [], merges: [], freezeCols: 0, freezeRows: 0, rowAligned: false, loaded: true, data: res }];
    }

    sheetsRef.current = loadedSheets;
    activeSheetIdxRef.current = initialSheetIdx;
    namedRangesRef.current = loadedNamedRanges;
    setAppMode("workbook");
    setWorkbookPath(targetPath);
    setWorkbookDirty(false);
    setFilePath(targetPath);
    setDatasetInfo({ columns: firstCols, rowCount: firstRowsCount, rawText: null });
    setSheets(loadedSheets);
    setActiveSheetIdx(initialSheetIdx);
    resetHistory();
    resetWorkbookViewState();
    setNamedRanges(loadedNamedRanges);
    // Large workbooks can have dozens of heavy sheets (formulas/styles/validations).
    // Load sheets lazily when their tab is selected instead of eagerly prefetching
    // every sheet into the UI thread, which freezes the grid on files like .xlsm workbooks.
    // Also register in backend query context so AI/SQL features work on this file (non-blocking).
    void invoke("open_dataset", { path: targetPath }).catch(() => {
      // Non-fatal: spreadsheet is still open locally.
    });
    pushRecentFile(targetPath);
    setStatus(lazySheetCount > 1 ? `Opened ${targetPath} — ${lazySheetCount} sheets; other sheets load when selected` : `Opened spreadsheet: ${targetPath}`);
  }

  async function onSaveWorkbook(saveAs = false) {
    if (appMode !== "workbook") {
      setError("Save Workbook is available in workbook mode. Use Export Query for dataset mode.");
      return;
    }
    setError(null);
    setBusy(true);
    try {
      const originalPath = workbookPath;
      let forceSaveAs = saveAs;
      let target = workbookPath;
      if (target && /\.xlsm$/i.test(target)) {
        const ok = window.confirm("This is a macro-enabled workbook (.xlsm). Macros cannot be preserved here — save a copy as .xlsx instead?");
        if (!ok) {
          setStatus("Save cancelled");
          setBusy(false);
          return;
        }
        forceSaveAs = true;
        target = null;
      } else if (target && !/\.(xlsx|csv)$/i.test(target)) {
        forceSaveAs = true;
        target = null;
      }
      if (!target || forceSaveAs) {
        const suggested = originalPath
          ? (/\.(xlsx|csv)$/i.test(originalPath) && !forceSaveAs ? originalPath : originalPath.replace(/\.[^./\\]+$/, ".xlsx"))
          : "workbook.xlsx";
        const picked = await save({
          defaultPath: suggested,
          filters: [
            { name: "Excel Workbook", extensions: ["xlsx"] },
            { name: "CSV (active sheet)", extensions: ["csv"] },
          ],
        });
        if (!picked) {
          setStatus("Save cancelled");
          return;
        }
        let pickedPath = String(picked);
        if (/\.xlsm$/i.test(pickedPath)) pickedPath = pickedPath.replace(/\.xlsm$/i, ".xlsx");
        target = /\.(csv|xlsx)$/i.test(pickedPath) ? pickedPath : `${pickedPath}.xlsx`;
      }
      const lower = target.toLowerCase();
      setStatus(`Saving to ${target}...`);

      if (lower.endsWith(".xlsx")) {
        const latestSheets = await ensureAllSheetsLoaded();
        const allSheets = latestSheets.map((s) => sheetStateToWorkbookData(s));
        setStatus(`Saving to ${target}...`);
        await invoke("save_workbook", { path: target, sheets: allSheets, namedRanges: namedRangesRef.current });
        // Bake edits into each sheet's data and clear edits, keeping formulas and metadata.
        // Spilled cells are derived values: keep them out of the persisted base
        // rows and leave them in edits so the in-session grid stays valid until
        // the next formula recompute recalculates them from their anchor.
        const bakedSheets = latestSheets.map((s) => {
          const spillKeys = Object.keys(s.spillSources || {});
          let persistEdits = s.edits;
          const remainingEdits: Record<string, unknown> = {};
          if (spillKeys.length > 0) {
            persistEdits = { ...s.edits };
            const underlays = s.spillUnderlays || {};
            for (const key of spillKeys) {
              if (key in underlays) persistEdits[key] = underlays[key];
              else delete persistEdits[key];
              if (key in s.edits) remainingEdits[key] = s.edits[key];
            }
          }
          const baked = rawResultToSheetData(s.name, s.data, persistEdits);
          return { ...s, data: sheetDataToRawResult(baked), edits: remainingEdits, loaded: true, loading: false };
        });
        sheetsRef.current = bakedSheets;
        setSheets(bakedSheets);
      } else {
        // CSV: single-sheet path (active sheet)
        const mergedRows = getMergedWorkbookRows();
        const currentCols = normalizeResult(rawResult).columns;
        const colNames = currentCols.map((c) => c.name);
        await invoke("save_spreadsheet", { path: target, columns: colNames, rows: mergedRows });
        // bake edits into rawResult so state stays clean
        setRawResult({ columns: currentCols, rows: mergedRows, total_rows: mergedRows.length, elapsed_ms: 0 });
        updateActiveSheet({ edits: {} });
      }

      setWorkbookPath(target);
      setWorkbookDirty(false);
      pushRecentFile(target);
      setStatus(`Saved workbook: ${target}`);
    } catch (err) {
      setError(String(err));
      setStatus("Failed to save workbook");
    } finally {
      setBusy(false);
    }
  }

  async function applyOpenedDataset(targetPath: string) {
    loadSessionRef.current++;
    sheetLoadPromisesRef.current.clear();
    setFilePath(targetPath);
    resetHistory();
    setStatus("Registering dataset...");
    const info = await invoke("open_dataset", { path: targetPath });
    setDatasetInfo(normalizeDatasetInfo(info));
    setAppMode("dataset");
    setWorkbookPath(null);
    setWorkbookDirty(false);
    setShowSchemaBar(true);
    const defaultSql = SQL_PRESETS[0].sql;
    updateActiveSheet({ sql: defaultSql, sort: null, offset: 0, edits: {}, styles: {} });
    setStatus("Loading preview...");
    try {
      const res = await invoke("run_query_page", { sql: defaultSql, offset: 0, limit });
      setRawResult(res);
      pushRecentFile(targetPath);
      setStatus(`Loaded dataset: ${targetPath}`);
    } catch (err) {
      // Dataset is registered; show a clear status but keep UI usable.
      setError(String(err));
      setStatus(`Dataset opened (preview query failed): ${targetPath}`);
    }
  }

  async function onPickAndOpen() {
    if (!confirmDiscardChanges()) return;
    setError(null);
    setBusy(true);
    setGridLoading(true);
    try {
      const selected = await open({
        multiple: false,
        filters: [
          { name: "Spreadsheets & Datasets", extensions: ["csv", "xlsx", "xlsm", "xls", "ods", "parquet", "arrow", "json"] },
        ],
      });
      const chosen = Array.isArray(selected) ? selected[0] : selected;
      if (!chosen) {
        setStatus("No file selected");
        return;
      }
      const targetPath = String(chosen);
      const lower = targetPath.toLowerCase();
      if (lower.endsWith(".csv") || lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls") || lower.endsWith(".ods")) {
        await openSpreadsheetPath(targetPath);
      } else {
        await applyOpenedDataset(targetPath);
      }
    } catch (err) {
      setError(String(err));
      setStatus("Failed to open file");
    } finally {
      setBusy(false);
      setGridLoading(false);
    }
  }

  async function onOpenExistingPath() {
    const targetPath = filePath.trim();
    if (!targetPath) return;
    if (!confirmDiscardChanges()) return;
    setError(null);
    setBusy(true);
    setGridLoading(true);
    try {
      const lower = targetPath.toLowerCase();
      if (lower.endsWith(".csv") || lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls") || lower.endsWith(".ods")) {
        await openSpreadsheetPath(targetPath);
      } else {
        await applyOpenedDataset(targetPath);
      }
    } catch (err) {
      setError(String(err));
      setStatus("Failed to open file");
    } finally {
      setBusy(false);
      setGridLoading(false);
    }
  }

  async function runPage(nextOffset = activeSheet.offset, nextLimit = limit, sqlOverride = activeSheet.sql, sortOverride: SortState = activeSheet.sort) {
    const trimmed = sqlOverride.trim();
    if (!trimmed) {
      setError("Enter a formula like =SUM(A:A) or a SQL query.");
      setStatus("Skipped");
      return;
    }
    if (trimmed.startsWith("=")) {
      const { columns: cols, rows } = normalizeResult(rawResult);
      const result = evaluateFormula(trimmed, rows, cols, activeSheet.edits);
      setFormulaResult(`${trimmed}  ->  ${result}`);
      setStatus("Formula evaluated");
      return;
    }
    if (appMode === "workbook") {
      setStatus("Workbook mode: edit cells directly. Use =FORMULA(...) in the fx bar, or switch to Dataset mode for SQL queries.");
      return;
    }
    setFormulaResult(null);
    setError(null);
    setBusy(true);
    setGridLoading(true);
    const effectiveSql = buildSortedSql(trimmed, sortOverride);
    try {
      setStatus(`Querying offset=${nextOffset}, limit=${nextLimit}...`);
      const res = await invoke("run_query_page", { sql: effectiveSql, offset: nextOffset, limit: nextLimit });
      setRawResult(res);
      updateActiveSheet({ offset: nextOffset, sort: sortOverride });
      setLimit(nextLimit);
      setStatus("Query complete");
    } catch (err) {
      setError(String(err));
      setStatus("Query failed");
    } finally {
      setBusy(false);
      setGridLoading(false);
    }
  }

  async function onSendChat(_autoRun = false) {
    const prompt = aiInput.trim();
    if (!prompt) {
      setError("Enter a message or question for the assistant.");
      return;
    }
    setError(null);
    setAiInput("");
    const userMsg: ChatMessage = { id: msgIdRef.current++, role: "user", text: prompt };
    setChat((prev) => [...prev, userMsg]);

    const quick = prompt.toLowerCase().replace(/[^a-z\s]/g, " ").trim();
    const greetings = new Set(["hi", "hello", "hey", "yo", "hii", "hiii", "hola", "namaste"]);
    if (greetings.has(quick)) {
      setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: "Hi! Ask me anything about your sheet." }]);
      setStatus("Ready");
      return;
    }

    setBusy(true);
    setChatBusy(true);
    setStatus(`Asking Ollama (${ollamaModel})...`);
    try {
      const historyPayload = [...chat, userMsg].slice(-8).map((m) => ({ role: m.role, text: m.text }));
      const { columns: ctxCols, rows: ctxRows, totalRows: ctxTotal } = normalizeResult(rawResult);
      const sampleRows = ctxRows.slice(0, 4).map((r) => ctxCols.map((c, i) => `${c.name}=${r[i] ?? ""}`).join(", ")).join("\n");
      const context = [
        `Mode: ${appMode}`,
        `File: ${appMode === "workbook" ? (workbookPath || "Untitled workbook") : (filePath || "none")}`,
        `Rows loaded: ${ctxTotal ?? ctxRows.length}`,
        `Columns: ${ctxCols.map((c) => `${c.name}${c.data_type ? ` (${c.data_type})` : ""}`).join(", ") || "(none)"}`,
        `Active cell: ${activeCellRef} value=${activeCellPreview || "(empty)"}`,
        `Sample rows:\n${sampleRows || "(no rows)"}`,
      ].join("\n");

      const res = await invoke<AiAssistantResponse>("ask_ai_assistant", {
        prompt,
        schemaSummary,
        model: ollamaModel,
        history: historyPayload,
        context,
      });

      if (res.sql && res.sql.trim()) {
        const hasData = (datasetInfo?.columns?.length ?? 0) > 0 || (normalizeResult(rawResult).columns.length > 0 && normalizeResult(rawResult).rows.length > 0);
        if (!hasData) {
          setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: "I can answer that, but I don't see any loaded data yet. Open a file first, then ask again." }]);
          setStatus("AI replied (no data loaded)");
          return;
        }
        updateActiveSheet({ sql: res.sql, sort: null, offset: 0 });
        setStatus("Getting your answer...");
        try {
          const effectiveSql = buildSortedSql(res.sql, null);
          const qres = await invoke("run_query_page", { sql: effectiveSql, offset: 0, limit });
          setRawResult(qres);
          updateActiveSheet({ offset: 0, sort: null, sql: res.sql });
          const normalized = normalizeResult(qres);
          const preview = formatResultPreview(normalized.columns, normalized.rows, normalized.totalRows);

          // Use local formatted result for speed (avoids an extra LLM round trip).
          const answerText = preview;
          setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: answerText, sql: res.sql }]);
          setStatus("AI result ready");
        } catch (runErr) {
          const msg = String(runErr);
          // One automatic repair attempt for malformed SQL (common with spaced column names)
          try {
            const fix = await invoke<AiAssistantResponse>("ask_ai_assistant", {
              prompt: `Fix this DataFusion SQL. The user asked: "${prompt}". The SQL failed with error: ${msg}. Return ONLY a corrected SQL query in a \`\`\`sql fence. Use table \`data\` and double-quote every column identifier.`,
              schemaSummary,
              model: ollamaModel,
              history: historyPayload,
              context,
            });
            const fixedSql = (fix.sql || "").trim();
            if (fixedSql) {
              const qres2 = await invoke("run_query_page", { sql: buildSortedSql(fixedSql, null), offset: 0, limit });
              setRawResult(qres2);
              updateActiveSheet({ offset: 0, sort: null, sql: fixedSql });
              const normalized2 = normalizeResult(qres2);
              const preview2 = formatResultPreview(normalized2.columns, normalized2.rows, normalized2.totalRows);
              const answerText2 = preview2;
              setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: answerText2, sql: fixedSql }]);
              setStatus("AI result ready");
              return;
            }
          } catch {
            // fall through to error message
          }
          setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: `I couldn't get that answer: ${msg}`, sql: res.sql }]);
          setStatus("AI SQL failed");
        }
      } else {
        // General conversation / greeting - show natural reply
        setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: res.reply }]);
        setStatus("AI replied");
      }
    } catch (err) {
      setError(String(err));
      setChat((prev) => [...prev, { id: msgIdRef.current++, role: "assistant", text: `Error reaching Ollama: ${String(err)}` }]);
      setStatus("AI assistant failed");
    } finally {
      setBusy(false);
      setChatBusy(false);
    }
  }

  function validateCellValue(key: string, value: unknown): string | null {
    const rule = (activeSheet.validations || {})[key];
    if (!rule) return null;
    const s = value === null || value === undefined ? "" : String(value);
    if (rule.allowBlank && s === "") return null;
    if (rule.type === "list") {
      const vals = (rule.values || []).map((v) => v.trim()).filter(Boolean);
      if (vals.length && !vals.includes(s)) return rule.message || `Value must be one of: ${vals.join(", ")}`;
    } else if (rule.type === "number") {
      if (s === "") { if (rule.allowBlank) return null; return rule.message || "Number required"; }
      const n = Number(s.replace(/,/g, ""));
      if (!Number.isFinite(n)) return rule.message || "Must be a number";
      if (rule.min !== undefined && n < rule.min) return rule.message || `Must be >= ${rule.min}`;
      if (rule.max !== undefined && n > rule.max) return rule.message || `Must be <= ${rule.max}`;
    } else if (rule.type === "text") {
      if (rule.min !== undefined && s.length < rule.min) return rule.message || `Text length must be >= ${rule.min}`;
      if (rule.max !== undefined && s.length > rule.max) return rule.message || `Text length must be <= ${rule.max}`;
    }
    return null;
  }

  function editCellNote() {
    if (appMode === "workbook" && guardProtected("edit notes")) return;
    const key = `${activeCellPos.row}_${activeCellPos.col}`;
    const existing = (activeSheet.notes || {})[key] || "";
    const next = window.prompt(`Note for ${activeCellRef} (leave empty to remove):`, existing);
    if (next == null) return;
    const notes = { ...(activeSheet.notes || {}) };
    if (next.trim() === "") delete notes[key]; else notes[key] = next;
    pushHistory();
    updateActiveSheet({ notes });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(next.trim() ? `Note saved for ${activeCellRef}` : `Note removed for ${activeCellRef}`);
  }

  function addConditionalFormatRule() {
    if (appMode === "workbook" && guardProtected("edit conditional formatting")) return;
    const opHelp = "gt, lt, gte, lte, eq, neq, between, notBetween, contains, notContains, beginsWith, endsWith, blank, notBlank, error, notError";
    const opRaw = window.prompt(`Conditional format rule op (${opHelp}):`, "gt");
    if (!opRaw) return;
    const op = opRaw.trim() as CfRuleOp;
    const validOps: CfRuleOp[] = ["gt","lt","gte","lte","eq","neq","between","notBetween","contains","notContains","beginsWith","endsWith","blank","notBlank","error","notError"];
    if (!validOps.includes(op)) { setStatus("Invalid CF op"); return; }
    let value = "";
    let value2: string | undefined;
    if (cfRuleNeedsValue(op)) {
      const v = window.prompt(op === "between" || op === "notBetween" ? "First value:" : "Value to compare:", "0");
      if (v == null) return;
      value = v;
      if (op === "between" || op === "notBetween") {
        const v2 = window.prompt("Second value:", "100");
        if (v2 == null) return;
        value2 = v2;
      }
    }
    const scopeDefault = selectionRange ? refFromRect(selectionRange) : "";
    const scopeRaw = window.prompt("Apply to range (blank = whole sheet):", scopeDefault);
    if (scopeRaw == null) return;
    const bg = window.prompt("Background color:", "#fff2cc") || "#fff2cc";
    const color = window.prompt("Text color:", "#7a5a00") || "#7a5a00";
    const bold = window.confirm("Bold text?");
    const italic = window.confirm("Italic text?");
    const rule: CfRule = { id: String(Date.now()), op, value, value2, bg, color, scope: scopeRaw.trim() || undefined, bold: bold || undefined, italic: italic || undefined };
    pushHistory();
    updateActiveSheet({ cfRules: [...(activeSheet.cfRules || []), rule] });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus("Conditional format rule added");
  }
  function clearConditionalFormatRules() {
    if (appMode === "workbook" && guardProtected("edit conditional formatting")) return;
    pushHistory();
    updateActiveSheet({ cfRules: [] });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus("Cleared conditional format rules");
  }

  function setActiveCellValidation() {
    if (appMode === "workbook" && guardProtected("edit data validation")) return;
    const key = `${activeCellPos.row}_${activeCellPos.col}`;
    const existing = (activeSheet.validations || {})[key];
    const kind = window.prompt("Validation type for cell (list, number, text, clear):", existing?.type || "list");
    if (!kind) return;
    const t = kind.trim().toLowerCase();
    if (t === "clear") {
      const next = { ...(activeSheet.validations || {}) };
      delete next[key];
      pushHistory();
      updateActiveSheet({ validations: next });
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`Cleared validation for ${activeCellRef}`);
      return;
    }
    if (t === "list") {
      const values = window.prompt("Comma-separated allowed values:", (existing?.values || []).join(","));
      if (values == null) return;
      const list = values.split(",").map((v) => v.trim()).filter(Boolean);
      pushHistory();
      updateActiveSheet({ validations: { ...(activeSheet.validations || {}), [key]: { type: "list", allowBlank: true, values: list } } });
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`List validation set for ${activeCellRef}`);
      return;
    }
    if (t === "number") {
      const minS = window.prompt("Min (blank for none):", existing?.min !== undefined ? String(existing.min) : "");
      if (minS == null) return;
      const maxS = window.prompt("Max (blank for none):", existing?.max !== undefined ? String(existing.max) : "");
      if (maxS == null) return;
      const min = minS.trim() === "" ? undefined : Number(minS);
      const max = maxS.trim() === "" ? undefined : Number(maxS);
      pushHistory();
      updateActiveSheet({ validations: { ...(activeSheet.validations || {}), [key]: { type: "number", allowBlank: true, min: Number.isFinite(min as number) ? min : undefined, max: Number.isFinite(max as number) ? max : undefined } } });
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`Number validation set for ${activeCellRef}`);
      return;
    }
    if (t === "text") {
      const maxS = window.prompt("Max length (blank for none):", existing?.max !== undefined ? String(existing.max) : "");
      if (maxS == null) return;
      const max = maxS.trim() === "" ? undefined : Number(maxS);
      pushHistory();
      updateActiveSheet({ validations: { ...(activeSheet.validations || {}), [key]: { type: "text", allowBlank: true, max: Number.isFinite(max as number) ? max : undefined } } });
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`Text validation set for ${activeCellRef}`);
      return;
    }
    setStatus("Unknown validation type");
  }

  function commitCellInput() {
    if (appMode !== "workbook") { void runPage(0, limit, activeSheet.sql, activeSheet.sort); return; }
    const r = activeCellPos.row; const c = activeCellPos.col;
    const key = `${r}_${c}`;
    if (activeSheet.protected && isCellLocked(r, c)) { setStatus("Cell is locked (sheet protected)"); return; }
    const spillAnchor = activeSheet.spillSources?.[key];
    if (spillAnchor) { setStatus(spillBlockedMessage(spillAnchor)); return; }
    const rawInput = cellInput;
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    let nextEdits = { ...activeSheet.edits };
    const trimmed = rawInput;
    if (trimmed.trim().startsWith("=")) {
      const formula = trimmed.trim();
      nextFormulas[key] = formula;
      const evalEdits = { ...nextEdits };
      delete evalEdits[key];
      const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, evalEdits, undefined, r, c);
      const value = evaluateFormulaValue(formula, ctx);
      const cellValue = formulaValueToCellValue(value);
      nextEdits[key] = cellValue;
      if (isFormulaError(value)) {
        setStatus(`Formula error: ${cellValue}`);
        setError(`${formula} → ${cellValue}`);
      } else {
        setError(null);
        setFormulaResult(`${formula}  ->  ${formatFormulaResult(value)}`);
      }
    } else {
      if (key in nextFormulas) delete nextFormulas[key];
      const asNum = trimmed !== "" && /^-?\d+(\.\d+)?$/.test(trimmed.trim()) ? Number(trimmed.trim()) : trimmed;
      const validationError = validateCellValue(key, asNum);
      if (validationError) { setStatus(`Validation: ${validationError}`); setError(validationError); return; }
      nextEdits[key] = asNum;
      setFormulaResult(null);
      setError(null);
    }
    pushHistory();
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    setWorkbookDirty(true);
    setStatus(`Updated ${activeCellRef}`);
  }

  function writeActiveCellValue(rawInput: string, append = false): boolean {
    if (appMode !== "workbook") {
      setStatus("Editing cells is available in workbook mode");
      return false;
    }
    if (activeSheet.loaded === false) return false;
    const r = activeCellPos.row;
    const c = activeCellPos.col;
    if (activeSheet.protected && isCellLocked(r, c)) {
      setStatus("Cell is locked (sheet protected)");
      return false;
    }
    const key = `${r}_${c}`;
    const spillAnchor = activeSheet.spillSources?.[key];
    if (spillAnchor) {
      setStatus(spillBlockedMessage(spillAnchor));
      return false;
    }
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const nextEdits = { ...activeSheet.edits };
    let input = rawInput;
    if (append) {
      const existingRaw = key in nextEdits ? nextEdits[key] : rows[r]?.[c];
      const base = existingRaw === null || existingRaw === undefined ? "" : String(existingRaw);
      input = `${base}${rawInput}`;
    }
    if (input.trim().startsWith("=")) {
      const formula = input.trim();
      nextFormulas[key] = formula;
      const evalEdits = { ...nextEdits };
      delete evalEdits[key];
      const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, evalEdits, undefined, r, c);
      const value = evaluateFormulaValue(formula, ctx);
      const cellValue = formulaValueToCellValue(value);
      nextEdits[key] = cellValue;
      if (isFormulaError(value)) {
        setStatus(`Formula error: ${cellValue}`);
        setError(`${formula} → ${cellValue}`);
      } else {
        setError(null);
        setFormulaResult(`${formula}  ->  ${formatFormulaResult(value)}`);
      }
    } else {
      if (key in nextFormulas) delete nextFormulas[key];
      const asNum = input !== "" && /^-?\d+(\.\d+)?$/.test(input.trim()) ? Number(input.trim()) : input;
      const validationError = validateCellValue(key, asNum);
      if (validationError) {
        setStatus(`Validation: ${validationError}`);
        setError(validationError);
        return false;
      }
      nextEdits[key] = asNum;
      setFormulaResult(null);
      setError(null);
    }
    pushHistory();
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    syncCellBarFromPatch({ edits: nextEdits, formulas: nextFormulas }, r, c);
    setWorkbookDirty(true);
    return true;
  }

  function updateFunctionSuggestions(value: string, cursor: number) {
    const token = getFormulaFunctionToken(value, cursor);
    if (!token) {
      suggestionCtxRef.current = null;
      lastSuggestionQueryRef.current = "";
      setShowFunctionSuggestions(false);
      setFunctionSuggestions([]);
      return;
    }
    const matches = findFunctionSuggestions(token.query);
    suggestionCtxRef.current = token;
    const upperQuery = token.query.toUpperCase();
    if (upperQuery !== lastSuggestionQueryRef.current) {
      lastSuggestionQueryRef.current = upperQuery;
      setSuggestionIdx(0);
    }
    setFunctionSuggestions(matches);
    setShowFunctionSuggestions(matches.length > 0);
  }

  function acceptFunctionSuggestion(info?: FormulaFunctionInfo) {
    const pick = info ?? functionSuggestions[suggestionIdx] ?? functionSuggestions[0];
    if (!pick) return;
    const input = formulaInputRef.current;
    const value = input?.value ?? (appMode === "workbook" ? cellInput : activeSheet.sql);
    const cursor = input?.selectionStart ?? value.length;
    const ctx = getFormulaFunctionToken(value, cursor) ?? suggestionCtxRef.current;
    if (!ctx) return;
    const noArgs = /^[A-Z0-9_.]+\(\)$/.test(pick.signature);
    const insert = noArgs ? `${pick.name}()` : `${pick.name}(`;
    const nextValue = value.slice(0, ctx.start) + insert + value.slice(ctx.end);
    const caret = ctx.start + (noArgs ? pick.name.length + 1 : insert.length);
    if (appMode === "workbook") setCellInput(nextValue);
    else updateActiveSheet({ sql: nextValue });
    suggestionCtxRef.current = null;
    lastSuggestionQueryRef.current = "";
    setFunctionSuggestions([]);
    setShowFunctionSuggestions(false);
    window.setTimeout(() => {
      const el = formulaInputRef.current;
      if (!el) return;
      el.focus();
      try { el.setSelectionRange(caret, caret); } catch { /* ignore */ }
    }, 0);
    setStatus(`Inserted ${pick.name}`);
  }

  function handleFormulaKeyDown(e: KeyboardEvent<HTMLInputElement>) {
    if (showFunctionSuggestions && functionSuggestions.length > 0) {
      if (e.key === "ArrowDown") {
        e.preventDefault();
        setSuggestionIdx((idx) => (idx + 1) % functionSuggestions.length);
        return;
      }
      if (e.key === "ArrowUp") {
        e.preventDefault();
        setSuggestionIdx((idx) => (idx - 1 + functionSuggestions.length) % functionSuggestions.length);
        return;
      }
      if (e.key === "Enter" || e.key === "Tab") {
        e.preventDefault();
        acceptFunctionSuggestion();
        return;
      }
      if (e.key === "Escape") {
        e.preventDefault();
        suggestionCtxRef.current = null;
        lastSuggestionQueryRef.current = "";
        setFunctionSuggestions([]);
        setShowFunctionSuggestions(false);
        setStatus("Function suggestions dismissed");
        return;
      }
    }
    if (e.key === "Escape") {
      e.preventDefault();
      syncFormulaBarFromLatest(activeCellPosRef.current.row, activeCellPosRef.current.col);
      e.currentTarget.blur();
      setStatus("Edit cancelled");
      return;
    }
    if (e.key === "Enter" && !busy) {
      if (skipFormulaEnterRef.current) {
        skipFormulaEnterRef.current = false;
        return;
      }
      e.preventDefault();
      if (appMode === "workbook") {
        commitCellInput();
        e.currentTarget.blur();
        moveActiveCellBy(e.shiftKey ? -1 : 1, 0, false);
      } else {
        void runPage(0, limit, activeSheet.sql, activeSheet.sort);
      }
      return;
    }
    if (e.key === "Tab" && appMode === "workbook" && !busy) {
      e.preventDefault();
      commitCellInput();
      e.currentTarget.blur();
      moveActiveCellBy(0, e.shiftKey ? -1 : 1, false);
    }
  }

  function handleCellClicked(e: CellClickedEvent) {
    const colId = e.column.getColId();
    if (colId === "__rowIndex") {
      const rowIdx = gridRowIndex(e.node) ?? e.rowIndex;
      if (rowIdx != null) {
        const shift = (e.event as MouseEvent | undefined)?.shiftKey;
        const anchorRow = shift && selectionKind === "rows" && anchorCell ? anchorCell.row : (shift && selectionRange ? selectionRange.r1 : rowIdx);
        selectRowRange(anchorRow, rowIdx);
      }
      return;
    }
    if (colId.startsWith("c_")) {
      let colIdx = Number(colId.slice(2));
      let rowIdx = gridRowIndex(e.node) ?? e.rowIndex ?? 0;
      if (appMode === "workbook") {
        const merge = findMergeAt(activeSheet.merges || [], rowIdx, colIdx);
        if (merge) { rowIdx = merge.r1; colIdx = merge.c1; }
      }
      const key = `${rowIdx}_${colIdx}`;
      const meta = activeSheet.styles[key];
      const formula = (activeSheet.formulas || {})[key];
      const shift = (e.event as MouseEvent | undefined)?.shiftKey;
      setSelectionKind("cells");
      setCtrlAArmed(null);
      if (shift && anchorCell) {
        setSelectionRange({ r1: Math.min(anchorCell.row, rowIdx), c1: Math.min(anchorCell.col, colIdx), r2: Math.max(anchorCell.row, rowIdx), c2: Math.max(anchorCell.col, colIdx) });
      } else {
        setAnchorCell({ row: rowIdx, col: colIdx });
        setSelectionRange(null);
      }
      setActiveCellPos({ row: rowIdx, col: colIdx });
      setActiveCellRef(`${colIndexToLetter(colIdx)}${rowIdx + activeSheet.offset + 1}`);
      const norm = normalizeResult(rawResult);
      const rawVal = key in activeSheet.edits ? activeSheet.edits[key] : norm.rows[rowIdx]?.[colIdx];
      const spillAnchor = activeSheet.spillSources?.[key];
      const display = formula ? String(formula) : (rawVal === null || rawVal === undefined ? "" : String(rawVal));
      setActiveCellPreview(formula ? String(formula) : formatCellValue(rawVal, meta));
      setCellInput(display);
      const banner = spillBannerForCell(key, rawVal, meta);
      setFormulaResult(formula ? `${formula}  ->  ${evaluateFormulaPreview(String(formula), rowIdx, colIdx)}` : banner);
      if (spillAnchor) setStatus(`Spill cell ${colIndexToLetter(colIdx)}${rowIdx + activeSheet.offset + 1} — anchor ${spillAnchorRef(spillAnchor)}`);
      if (formatPainter) {
        if (appMode === "workbook" && activeSheet.protected) { setStatus("Sheet is protected — unprotect to apply formatting"); setFormatPainter(null); return; }
        pushHistory();
        updateActiveSheet({ styles: { ...activeSheet.styles, [key]: { ...formatPainter } } });
        if (appMode === "workbook") setWorkbookDirty(true);
        setFormatPainter(null);
        setStatus(`Applied format to ${colIndexToLetter(colIdx)}${rowIdx + activeSheet.offset + 1}`);
      }
    }
  }

  function isGridEditing(): boolean {
    const api = gridApiRef.current;
    if (!api) return false;
    try {
      return (api.getEditingCells?.().length ?? 0) > 0;
    } catch {
      return false;
    }
  }

  function cellEditorInitialText(row: number, col: number, fallback: unknown): string {
    const formula = (activeSheet.formulas || {})[`${row}_${col}`];
    if (formula) return String(formula);
    return fallback === null || fallback === undefined ? "" : String(fallback);
  }

  function syncFormulaBarFromLatest(row: number, col: number) {
    const sheet = sheetsRef.current[activeSheetIdxRef.current];
    if (!sheet || sheet.loaded === false) return;
    const key = `${row}_${col}`;
    const norm = normalizeResult(sheet.data);
    const raw = key in sheet.edits ? sheet.edits[key] : norm.rows[row]?.[col];
    const formula = (sheet.formulas || {})[key];
    const meta = sheet.styles?.[key];
    setCellInput(formula ? formula : (raw === null || raw === undefined ? "" : String(raw)));
    setActiveCellPreview(formula ? formula : formatCellValue(raw, meta));
    setFormulaResult(formula ? `${formula}  ->  ${evaluateFormulaPreview(formula, row, col, sheet.edits)}` : spillBannerForCell(key, raw, meta));
  }

  function handleGridCellFocused(e: CellFocusedEvent) {
    if (appMode !== "workbook" || activeSheet.loaded === false) return;
    if (e.rowIndex == null || !e.column) return;
    const colId = typeof e.column === "string" ? e.column : e.column.getColId?.();
    if (!colId || !colId.startsWith("c_")) return;
    const colIdx = Number(colId.slice(2));
    if (!Number.isFinite(colIdx)) return;
    const api = gridApiRef.current;
    const pinnedTop = (e as any).rowPinned === "top" || String((e as any).rowPinned || "").toLowerCase() === "top";
    const node = pinnedTop
      ? (api as any)?.getPinnedTopRow?.(e.rowIndex)
      : api?.getDisplayedRowAtIndex?.(e.rowIndex);
    let rowIdx: number | null = null;
    const mapped = gridRowIndex(node);
    if (mapped != null && Number.isFinite(mapped)) {
      rowIdx = mapped;
    } else {
      const rowObj = (!pinnedTop ? (rowData[e.rowIndex] as Record<string, unknown> | undefined) : undefined);
      const sr = Number(rowObj?.__sheetRowIdx);
      rowIdx = Number.isFinite(sr) ? sr : e.rowIndex;
    }
    let targetCol = colIdx;
    const merge = findMergeAt(activeSheet.merges || [], rowIdx, targetCol);
    if (merge) {
      rowIdx = merge.r1;
      targetCol = merge.c1;
    }
    const pos = activeCellPosRef.current;
    if (pos.row === rowIdx && pos.col === targetCol) return;
    setSelectionKind("cells");
    setCtrlAArmed(null);
    setAnchorCell({ row: rowIdx, col: targetCol });
    setSelectionRange(null);
    updateBarForCell(rowIdx, targetCol);
  }

  function handleCellEditingStarted(e: CellEditingStartedEvent) {
    if (appMode !== "workbook") return;
    const colId = e.column?.getColId?.();
    if (!colId || !colId.startsWith("c_")) return;
    const colIdx = Number(colId.slice(2));
    const rowIdx = gridRowIndex(e.node);
    if (rowIdx == null || !Number.isFinite(rowIdx) || !Number.isFinite(colIdx)) return;
    let r = rowIdx;
    let c = colIdx;
    const merge = findMergeAt(activeSheet.merges || [], r, c);
    if (merge) { r = merge.r1; c = merge.c1; }
    const initialText = cellEditorInitialText(r, c, e.value);
    inlineDraftRef.current = { row: r, col: c, value: initialText };
    setSelectionKind("cells");
    setCtrlAArmed(null);
    setAnchorCell({ row: r, col: c });
    setSelectionRange(null);
    setActiveCellPos({ row: r, col: c });
    setActiveCellRef(`${colIndexToLetter(c)}${r + activeSheet.offset + 1}`);
    setCellInput(initialText);
    const meta = activeSheet.styles?.[`${r}_${c}`];
    const formula = (activeSheet.formulas || {})[`${r}_${c}`];
    setActiveCellPreview(formula ? formula : formatCellValue(e.value, meta));
    setFormulaResult(null);
  }

  function handleCellEditingStopped(e: CellEditingStoppedEvent) {
    const colId = e.column?.getColId?.();
    const rowIdx = gridRowIndex(e.node);
    inlineDraftRef.current = null;
    if (!colId || !colId.startsWith("c_") || rowIdx == null) return;
    const colIdx = Number(colId.slice(2));
    if (!Number.isFinite(colIdx)) return;
    window.setTimeout(() => {
      const pos = activeCellPosRef.current;
      if (pos.row !== rowIdx || pos.col !== colIdx) return;
      if (document.activeElement === formulaInputRef.current) return;
      if (isGridEditing()) return;
      syncFormulaBarFromLatest(rowIdx, colIdx);
    }, 0);
  }

  function handleCellValueChanged(e: CellValueChangedEvent) {
    const colId = e.column.getColId();
    const changedRowIdx = gridRowIndex(e.node) ?? e.rowIndex;
    if (colId.startsWith("c_") && changedRowIdx != null) {
      const colIdx = Number(colId.slice(2));
      const rowIdx = changedRowIdx;
      const key = `${rowIdx}_${colIdx}`;
      const norm = normalizeResult(rawResult);
      const oldVal = key in activeSheet.edits ? activeSheet.edits[key] : norm.rows[rowIdx]?.[colIdx];
      const rejectChange = (message: string) => {
        setStatus(message);
        setError(message);
        if (e.node?.data) (e.node.data as Record<string, unknown>)[colId] = oldVal;
        e.api?.refreshCells({ rowNodes: [e.node], columns: [colId], force: true });
      };
      if (appMode === "workbook") {
        if (activeSheet.protected && isCellLocked(rowIdx, colIdx)) { rejectChange("Cell is locked (sheet protected)"); return; }
        if (isMergeCovered(activeSheet.merges || [], rowIdx, colIdx)) { rejectChange("Cell is part of a merged range"); return; }
        const cellSpillAnchor = activeSheet.spillSources?.[key];
        if (cellSpillAnchor) { rejectChange(spillBlockedMessage(cellSpillAnchor)); return; }
      }
      const rawInput = e.newValue;
      const nextFormulas = { ...(activeSheet.formulas || {}) };
      let nextEdits = { ...activeSheet.edits };

      if (typeof rawInput === "string" && rawInput.trim().startsWith("=")) {
        const formula = rawInput.trim();
        nextFormulas[key] = formula;
        const evalEdits = { ...nextEdits };
        delete evalEdits[key];
        const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, evalEdits, undefined, rowIdx, colIdx);
        const value = evaluateFormulaValue(formula, ctx);
        nextEdits[key] = formulaValueToCellValue(value);
        if (isFormulaError(value)) {
          setStatus(`Formula error: ${formulaValueToCellValue(value)}`);
        } else {
          setFormulaResult(`${formula}  ->  ${formatFormulaResult(value)}`);
        }
      } else {
        const asNum = typeof rawInput === "string" && rawInput !== "" && /^-?\d+(\.\d+)?$/.test(rawInput.trim()) ? Number(rawInput.trim()) : rawInput;
        const validationError = validateCellValue(key, asNum);
        if (validationError) {
          rejectChange(`Validation: ${validationError}`);
          return;
        }
        if (key in nextFormulas) delete nextFormulas[key];
        nextEdits[key] = asNum as unknown;
      }

      pushHistory();
      updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
      const nextFormula = nextFormulas[key];
      setCellInput(nextFormula ? nextFormula : (nextEdits[key] === null || nextEdits[key] === undefined ? "" : String(nextEdits[key])));
      setActiveCellPreview(nextFormula ? nextFormula : formatCellValue(nextEdits[key], activeSheet.styles[key]));
      if (appMode === "workbook") setWorkbookDirty(true);
      setStatus(`Edited ${colIndexToLetter(colIdx)}${rowIdx + activeSheet.offset + 1}`);
    }
  }

  async function onExport() {
    setError(null);
    setBusy(true);
    try {
      const picked = await save({ filters: [{ name: "Data Output", extensions: ["parquet", "csv", "xlsx"] }] });
      if (!picked) {
        setStatus("Export cancelled");
        return;
      }
      const hasSupportedExt = /\.(parquet|csv|xlsx)$/i.test(picked);
      const outPath = hasSupportedExt ? picked : `${picked}.parquet`;
      const effectiveSql = buildSortedSql(activeSheet.sql, activeSheet.sort);
      setStatus(`Exporting to ${outPath}...`);
      await invoke("export_dataset", { sql: effectiveSql, outPath });
      setStatus(`Exported to ${outPath}`);
    } catch (err) {
      setError(String(err));
      setStatus("Export failed");
    } finally {
      setBusy(false);
    }
  }

  const activeNorm = useMemo(() => normalizeResult(rawResult), [rawResult]);
  const baseColumns = activeNorm.columns;
  const baseRows = activeNorm.rows;
  const { totalRows, elapsedMs } = activeNorm;
  const { rows, columns } = useMemo(() => {
    let maxSheetRow = baseRows.length - 1;
    let maxSheetCol = baseColumns.length - 1;
    const scanSheetKey = (key: string) => {
      const sep = key.indexOf("_");
      if (sep < 0) return;
      const r = Number(key.slice(0, sep));
      const c = Number(key.slice(sep + 1));
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) return;
      if (r > maxSheetRow) maxSheetRow = r;
      if (c > maxSheetCol) maxSheetCol = c;
    };
    for (const key of Object.keys(activeSheet.edits)) scanSheetKey(key);
    for (const key of Object.keys(activeSheet.formulas || {})) scanSheetKey(key);
    const nextRows = maxSheetRow + 1 > baseRows.length
      ? [...baseRows, ...Array.from({ length: maxSheetRow + 1 - baseRows.length }, () => [] as unknown[])]
      : baseRows;
    const nextColumns: ColumnMeta[] = maxSheetCol + 1 > baseColumns.length
      ? [...baseColumns, ...Array.from({ length: maxSheetCol + 1 - baseColumns.length }, (_, i) => ({ name: colIndexToLetter(baseColumns.length + i) } as ColumnMeta))]
      : baseColumns;
    return { rows: nextRows, columns: nextColumns };
  }, [baseRows, baseColumns, activeSheet.edits, activeSheet.formulas]);

  useEffect(() => {
    const maxCol = Math.max(0, columns.length - 1);
    const maxRow = Math.max(0, rows.length - 1);
    if (selectionRange && selectionKind === "columns") {
      setNameBoxValue(selectionRange.c1 === selectionRange.c2
        ? `${colIndexToLetter(selectionRange.c1)}:${colIndexToLetter(selectionRange.c1)}`
        : `${colIndexToLetter(selectionRange.c1)}:${colIndexToLetter(selectionRange.c2)}`);
      return;
    }
    if (selectionRange && selectionKind === "rows") {
      const r1 = selectionRange.r1 + activeSheet.offset + 1;
      const r2 = selectionRange.r2 + activeSheet.offset + 1;
      setNameBoxValue(r1 === r2 ? `${r1}:${r1}` : `${r1}:${r2}`);
      return;
    }
    if (selectionRange && selectionKind === "all") {
      setNameBoxValue(`A1:${colIndexToLetter(maxCol)}${maxRow + activeSheet.offset + 1}`);
      return;
    }
    setNameBoxValue(selectionRange ? refFromRect({
      r1: selectionRange.r1 + activeSheet.offset,
      c1: selectionRange.c1,
      r2: selectionRange.r2 + activeSheet.offset,
      c2: selectionRange.c2,
    }) : activeCellRef);
  }, [selectionKind, selectionRange, activeCellRef, activeSheetIdx, activeSheet.offset, rows.length, columns.length]);

  {
    const deps = [
      activeSheetIdx,
      activeSheet.styles,
      activeSheet.edits,
      activeSheet.formulas,
      activeSheet.colWidths,
      activeSheet.rowHeights,
      activeSheet.hiddenRows,
      activeSheet.merges,
      columns,
      rows,
      showFormulas,
    ];
    const prev = rowAutoHeightCacheRef.current.deps;
    if (prev.length !== deps.length || deps.some((d, i) => d !== prev[i])) {
      rowAutoHeightCacheRef.current = { deps, map: new Map() };
    }
    rowAutoHeightCtxRef.current = {
      styles: activeSheet.styles,
      edits: activeSheet.edits,
      formulas: activeSheet.formulas || {},
      colWidths: activeSheet.colWidths || {},
      merges: activeSheet.merges || [],
      columns,
      rows,
      showFormulas,
    };
  }
  const currentPage = Math.floor(activeSheet.offset / limit) + 1;
  const totalPages = totalRows !== null ? Math.max(1, Math.ceil(totalRows / limit)) : null;
  const isLastPage = totalRows !== null ? activeSheet.offset + limit >= totalRows : rows.length < limit;

  function handleReplaceAll() {
    if (!findText) return;
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    let count = 0;
    rows.forEach((row, rIdx) => {
      row.forEach((cell, cIdx) => {
        const key = `${rIdx}_${cIdx}`;
        const cur = key in nextEdits ? nextEdits[key] : cell;
        if (cur !== null && cur !== undefined && String(cur).includes(findText)) {
          nextEdits[key] = String(cur).split(findText).join(replaceText);
          count++;
        }
      });
    });
    updateActiveSheet({ edits: nextEdits });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(`Replaced ${count} occurrence(s) of "${findText}"`);
  }

  const activeColStats = useMemo(() => {
    const colIdx = activeCellPos.col;
    const nums = rows
      .map((r, rIdx) => {
        const edited = activeSheet.edits[`${rIdx}_${colIdx}`];
        const v = edited !== undefined ? edited : r[colIdx];
        if (v === null || v === undefined || String(v).trim() === "") return NaN;
        return Number(v);
      })
      .filter((n) => Number.isFinite(n));
    if (nums.length === 0) return null;
    const sum = nums.reduce((a, b) => a + b, 0);
    return { count: nums.length, sum, avg: sum / nums.length, min: Math.min(...nums), max: Math.max(...nums) };
  }, [rows, activeCellPos.col, activeSheet.edits]);

  const rangeStats = useMemo(() => {
    if (!selectionRange) return null;
    const values: unknown[] = [];
    for (let r = selectionRange.r1; r <= selectionRange.r2; r++) {
      for (let c = selectionRange.c1; c <= selectionRange.c2; c++) {
        const key = `${r}_${c}`;
        const base = rows[r]?.[c];
        values.push(key in activeSheet.edits ? activeSheet.edits[key] : base);
      }
    }
    return computeRangeStats(values);
  }, [selectionRange, rows, activeSheet.edits]);

  function rowIndexForDomRow(rowEl: HTMLElement | null): number | null {
    if (!rowEl) return null;
    const raw = rowEl.getAttribute("row-index") || "";
    const api = gridApiRef.current;
    if (raw.startsWith("t-")) {
      const pinnedIdx = Number(raw.slice(2));
      if (!Number.isFinite(pinnedIdx)) return null;
      const node = api?.getPinnedTopRow?.(pinnedIdx);
      const resolved = gridRowIndex(node);
      return resolved != null && Number.isFinite(resolved) ? resolved : pinnedIdx;
    }
    const visualIdx = Number(raw);
    if (!Number.isFinite(visualIdx)) return null;
    const node = api?.getDisplayedRowAtIndex?.(visualIdx);
    const resolved = gridRowIndex(node);
    return resolved != null && Number.isFinite(resolved) ? resolved : visualIdx;
  }

  function findRenderedCellEl(targetRow: number, targetCol: number): HTMLElement | null {
    const wrap = gridWrapRef.current;
    if (!wrap) return null;
    const containerSelector = targetRow < freezeRows ? ".ag-grid-pinned-top-rows-container .ag-row[row-index]" : ".ag-grid-scrolling-container .ag-row[row-index]";
    const rowEls = wrap.querySelectorAll(containerSelector);
    for (const rowEl of Array.from(rowEls)) {
      if (rowIndexForDomRow(rowEl as HTMLElement) === targetRow) {
        const cellEl = (rowEl as HTMLElement).querySelector(`.ag-cell[col-id="c_${targetCol}"]`) as HTMLElement | null;
        if (cellEl) return cellEl;
      }
    }
    return null;
  }

  function getCellBox(row: number, col: number): { left: number; top: number; width: number; height: number } | null {
    const wrap = gridWrapRef.current;
    if (!wrap) return null;
    const merge = findMergeAt(activeSheet.merges || [], row, col);
    const targetRow = merge ? merge.r1 : row;
    const targetCol = merge ? merge.c1 : col;
    const cellEl = findRenderedCellEl(targetRow, targetCol);
    if (!cellEl) return null;
    const wr = wrap.getBoundingClientRect();
    const cr = cellEl.getBoundingClientRect();
    return { left: cr.left - wr.left, top: cr.top - wr.top, width: cr.width, height: cr.height };
  }

  function getRangeBox(r1: number, c1: number, r2: number, c2: number): { left: number; top: number; width: number; height: number } | null {
    const a = getCellBox(r1, c1);
    const b = getCellBox(r2, c2);
    if (!a || !b) return null;
    return { left: a.left, top: a.top, width: b.left + b.width - a.left, height: b.top + b.height - a.top };
  }

  function updateFillHandle() {
    setOverlayTick((n) => (n + 1) % 1000000);
    if (appMode !== "workbook") { setFillHandlePos(null); return; }
    const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const box = getRangeBox(rect.r1, rect.c1, rect.r2, rect.c2);
    if (!box) { setFillHandlePos(null); return; }
    setFillHandlePos({ left: box.left + box.width - 4, top: box.top + box.height - 4 });
  }

  function renderGridOverlays() {
    const source = featureSource();
    const overlayCloseStyle: React.CSSProperties = {
      position: "absolute",
      top: 2,
      right: 2,
      width: 18,
      height: 18,
      padding: 0,
      border: "1px solid transparent",
      borderRadius: 3,
      background: "rgba(255,255,255,0.86)",
      color: "#605e5c",
      cursor: "pointer",
      lineHeight: "14px",
      fontSize: 12,
      zIndex: 2,
      pointerEvents: "auto",
    };
    const inkStrokes = (activeSheet.drawings || []).filter((d) => d.sheetIdx === activeSheetIdx);
    const renderFormOptions = (id: string, kind: FormControlDefinition["kind"]) => {
      const options = ["Option 1", "Option 2", "Option 3"];
      const current = formValues[id] || options[0];
      if (kind === "dropdown") {
        return (
          <select
            aria-label={`Form dropdown ${id}`}
            value={current}
            onChange={(e) => {
              const value = e.target.value;
              setFormValues((prev) => ({ ...prev, [id]: value }));
              setStatus(`Form dropdown selected: ${value}`);
            }}
            style={{ width: "100%", fontSize: 11, padding: "2px 4px" }}
          >
            {options.map((opt) => <option key={opt} value={opt}>{opt}</option>)}
          </select>
        );
      }
      return (
        <div role="listbox" aria-label={`Form list ${id}`} style={{ display: "flex", flexDirection: "column", gap: 2, fontSize: 11 }}>
          {options.map((opt) => {
            const selected = current === opt;
            return (
              <button
                key={opt}
                type="button"
                role="option"
                aria-selected={selected}
                onClick={(e) => {
                  e.stopPropagation();
                  setFormValues((prev) => ({ ...prev, [id]: opt }));
                  setStatus(`Form list selected: ${opt}`);
                }}
                style={{ textAlign: "left", border: `1px solid ${selected ? t.accent : BORDER}`, background: selected ? t.accentSoft : "#fff", color: selected ? t.accentText : "#323130", borderRadius: 2, padding: "1px 4px", cursor: "pointer", fontSize: 11 }}
              >
                {opt}
              </button>
            );
          })}
        </div>
      );
    };

    return (
      <div className="sheet-overlays" data-overlay-tick={overlayTick} style={{ position: "absolute", inset: 0, zIndex: 15, pointerEvents: "none", overflow: "hidden" }}>
        {inkStrokes.length > 0 && (
          <svg
            className="ink-grid-overlay"
            aria-label="Sheet ink"
            viewBox="0 0 1 1"
            preserveAspectRatio="none"
            style={{ position: "absolute", inset: 0, width: "100%", height: "100%", pointerEvents: "none", zIndex: 19, overflow: "visible" }}
          >
            {inkStrokes.map((stroke) => {
              const pts = stroke.points.map(normalizeInkPoint);
              if (pts.length === 0) return null;
              const points = pts.map((p) => `${p.x},${p.y}`).join(" ");
              const strokeWidth = stroke.tool === "highlighter" ? stroke.width * 3.2 : stroke.width * 1.5;
              return (
                <g key={stroke.id} opacity={stroke.tool === "highlighter" ? 0.35 : 1}>
                  <polyline points={points} fill="none" stroke={stroke.color} strokeWidth={strokeWidth} strokeLinecap="round" strokeLinejoin="round" vectorEffect="non-scaling-stroke" />
                  {pts.length === 1 && <circle cx={pts[0].x} cy={pts[0].y} r={0.004} fill={stroke.color} />}
                </g>
              );
            })}
          </svg>
        )}

        {(activeSheet.sparklines || []).map((def) => (
          resolveSparklineCells(source, def).map((placement) => {
            const box = getCellBox(placement.row, placement.col);
            if (!box) return null;
            return (
              <div
                key={`spark-${def.id}-${placement.row}-${placement.col}`}
                className="sheet-sparkline-overlay"
                title={`${def.type} sparkline (${def.dataRef})`}
                style={{ position: "absolute", left: box.left + 2, top: box.top + 2, width: Math.max(8, box.width - 4), height: Math.max(8, box.height - 4), background: "#ffffff", boxSizing: "border-box", zIndex: 14, pointerEvents: "none" }}
              >
                <SparklineSvg values={placement.values} type={def.type} />
              </div>
            );
          })
        ))}

        {(activeSheet.charts || []).map((chart, idx) => {
          if (chart.fromCol == null || chart.fromRow == null || chart.toCol == null || chart.toRow == null) return null;
          if (chart.toCol <= chart.fromCol || chart.toRow <= chart.fromRow) return null;
          const box = getRangeBox(chart.fromRow, chart.fromCol, chart.toRow, chart.toCol);
          if (!box) return null;
          const title = chart.title || chart.name || `${chart.chartType || "Chart"} chart`;
          return (
            <div
              key={`chart-overlay-${chart.name || title}-${idx}`}
              className="sheet-chart-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              style={{ position: "absolute", left: box.left, top: box.top, width: Math.max(240, box.width), height: Math.max(160, box.height), display: "flex", flexDirection: "column", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, boxShadow: "0 2px 10px rgba(0,0,0,0.16)", zIndex: 17, pointerEvents: "auto", overflow: "hidden" }}
            >
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6, padding: "2px 4px 2px 8px", background: "#f3f2f1", borderBottom: `1px solid ${BORDER}`, fontSize: 11, fontWeight: 600, color: "#323130", flexShrink: 0 }}>
                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{title}</span>
                <button
                  type="button"
                  aria-label={`Remove chart ${title}`}
                  title="Remove chart"
                  onClick={() => {
                    pushHistory();
                    updateActiveSheet({ charts: (activeSheet.charts || []).filter((_, cIdx) => cIdx !== idx) });
                    setWorkbookDirty(true);
                    setStatus(`Removed chart "${title}"`);
                  }}
                  style={{ border: "none", background: "transparent", cursor: "pointer", color: "#605e5c", fontSize: 13, lineHeight: 1, padding: "2px 4px" }}
                >×</button>
              </div>
              <div style={{ flex: 1, minHeight: 0, padding: 4, overflow: "hidden" }}>
                <EmbeddedChartSvg chart={chart} sheets={sheets} activeSheetName={activeSheet.name} />
              </div>
            </div>
          );
        })}

        {(activeSheet.images || []).map((image, idx) => {
          if (image.fromCol == null || image.fromRow == null || image.toCol == null || image.toRow == null) return null;
          if (image.toCol <= image.fromCol || image.toRow <= image.fromRow) return null;
          const box = getRangeBox(image.fromRow, image.fromCol, image.toRow, image.toCol);
          if (!box) return null;
          const id = `${image.name || `image-${idx}`}#${idx}`;
          return (
            <div
              key={`image-overlay-${id}`}
              className="sheet-image-overlay"
              style={{ position: "absolute", left: box.left, top: box.top, width: Math.max(80, box.width), height: Math.max(60, box.height), zIndex: 15, pointerEvents: "none" }}
            >
              <img
                src={image.dataUrl}
                alt={image.name || `Embedded image ${idx + 1}`}
                style={{ width: "100%", height: "100%", objectFit: "contain", display: "block", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, boxShadow: "0 1px 5px rgba(0,0,0,0.12)", pointerEvents: "none" }}
              />
              <button
                type="button"
                aria-label={`Remove image ${image.name || idx + 1}`}
                title="Remove image"
                onClick={() => removeOverlay("images", id, "image")}
                style={{ ...overlayCloseStyle, top: 4, right: 4, background: "rgba(255,255,255,0.92)" }}
              >×</button>
            </div>
          );
        })}

        {(activeSheet.shapes || []).map((shape) => {
          const box = getRangeBox(shape.fromRow, shape.fromCol, shape.toRow, shape.toCol);
          if (!box) return null;
          const fill = shape.style?.bg || t.accentSoft;
          const stroke = shape.style?.color || t.accent;
          const commonStroke = { stroke, strokeWidth: 2, vectorEffect: "non-scaling-stroke" as const };
          return (
            <div
              key={shape.id}
              className="sheet-shape-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              title={`${shape.kind} shape`}
              style={{ position: "absolute", left: box.left, top: box.top, width: Math.max(16, box.width), height: Math.max(12, box.height), zIndex: 16, pointerEvents: shape.kind === "line" || shape.kind === "arrow" ? "none" : "auto" }}
            >
              <svg width="100%" height="100%" viewBox="0 0 100 100" preserveAspectRatio="none" style={{ display: "block", overflow: "visible", pointerEvents: "none" }}>
                {shape.kind === "rect" && <rect x={2} y={2} width={96} height={96} rx={4} fill={fill} {...commonStroke} />}
                {shape.kind === "oval" && <ellipse cx={50} cy={50} rx={47} ry={47} fill={fill} {...commonStroke} />}
                {(shape.kind === "line" || shape.kind === "arrow") && <line x1={2} y1={98} x2={98} y2={2} fill="none" {...commonStroke} />}
                {shape.kind === "arrow" && <polygon points="100,0 82,6 94,18" fill={stroke} />}
              </svg>
              <button
                type="button"
                aria-label="Remove shape"
                title={`Remove ${shape.kind} shape`}
                onClick={() => removeOverlay("shapes", shape.id, `${shape.kind} shape`)}
                style={{ ...overlayCloseStyle, ...(shape.kind === "line" || shape.kind === "arrow" ? { top: -10, right: -10 } : {}) }}
              >×</button>
            </div>
          );
        })}

        {(activeSheet.textBoxes || []).map((tb) => {
          const box = getRangeBox(tb.fromRow, tb.fromCol, tb.toRow, tb.toCol);
          if (!box) return null;
          const style = tb.style || {};
          return (
            <div
              key={tb.id}
              className="sheet-textbox-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              onDoubleClick={(e) => {
                e.stopPropagation();
                const next = window.prompt("Edit text box:", tb.text);
                if (next == null) return;
                pushHistory();
                updateActiveSheet({
                  textBoxes: (activeSheet.textBoxes || []).map((x) => (x.id === tb.id ? { ...x, text: next } : x)),
                });
                setWorkbookDirty(true);
                setStatus("Updated text box");
              }}
              title="Double-click to edit text box"
              style={{
                position: "absolute",
                left: box.left,
                top: box.top,
                width: Math.max(120, box.width),
                height: Math.max(48, box.height),
                background: style.bg || "#fffdf5",
                border: `1px solid ${style.color || t.accent}`,
                borderRadius: 4,
                padding: "6px 22px 6px 8px",
                color: style.color || "#201f1e",
                fontFamily: style.fontFamily,
                fontSize: typeof style.fontSize === "number" ? style.fontSize : 12,
                fontWeight: style.bold ? 600 : undefined,
                fontStyle: style.italic ? "italic" : undefined,
                boxShadow: "0 1px 5px rgba(0,0,0,0.14)",
                whiteSpace: "pre-wrap",
                overflow: "auto",
                boxSizing: "border-box",
                zIndex: 16,
                pointerEvents: "auto",
              }}
            >
              {tb.text || "Text box (double-click to edit)"}
              <button
                type="button"
                aria-label="Remove text box"
                title="Remove text box"
                onClick={() => removeOverlay("textBoxes", tb.id, "text box")}
                style={overlayCloseStyle}
              >×</button>
            </div>
          );
        })}

        {(activeSheet.checkboxes || []).map((cb) => {
          const box = getCellBox(cb.row, cb.col);
          if (!box) return null;
          const ref = `${colIndexToLetter(cb.col)}${cb.row + activeSheet.offset + 1}`;
          return (
            <div
              key={cb.id}
              className="sheet-checkbox-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              style={{ position: "absolute", left: box.left, top: box.top, width: box.width, height: box.height, display: "flex", alignItems: "center", gap: 6, padding: "0 22px 0 6px", background: "#ffffff", boxSizing: "border-box", zIndex: 18, pointerEvents: "auto", border: "1px solid transparent" }}
            >
              <input
                type="checkbox"
                checked={cb.checked}
                aria-label={cb.label ? `Checkbox ${cb.label} at ${ref}` : `Checkbox at ${ref}`}
                onChange={() => toggleCheckboxOverlay(cb)}
                onClick={(e) => e.stopPropagation()}
              />
              {cb.label && <span style={{ fontSize: 12, color: "#201f1e", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{cb.label}</span>}
              <button
                type="button"
                aria-label="Remove checkbox"
                title="Remove checkbox"
                onClick={() => removeOverlay("checkboxes", cb.id, "checkbox")}
                style={overlayCloseStyle}
              >×</button>
            </div>
          );
        })}

        {(activeSheet.slicers || []).map((slicer) => {
          const box = getRangeBox(slicer.fromRow, slicer.fromCol, slicer.toRow, slicer.toCol);
          const rect = resolveSourceRect(slicer.source);
          if (!box) return null;
          const values = rect ? uniqueFieldValues(source, rect, slicer.field) : [];
          const selected = slicer.items || [];
          return (
            <div
              key={slicer.id}
              className="sheet-slicer-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              style={{ position: "absolute", left: box.left, top: box.top, width: Math.max(180, box.width), height: Math.max(112, box.height), display: "flex", flexDirection: "column", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 5, boxShadow: "0 2px 10px rgba(0,0,0,0.16)", zIndex: 18, pointerEvents: "auto", overflow: "hidden" }}
            >
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6, padding: "4px 6px 4px 8px", background: "#f3f2f1", borderBottom: `1px solid ${BORDER}`, fontSize: 11, fontWeight: 600, color: "#323130", flexShrink: 0 }}>
                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{slicer.name} · {slicer.field}</span>
                <button type="button" aria-label="Remove slicer" title="Remove slicer" onClick={() => removeOverlay("slicers", slicer.id, "slicer")} style={{ border: "none", background: "transparent", cursor: "pointer", color: "#605e5c", fontSize: 13, lineHeight: 1, padding: "1px 3px" }}>×</button>
              </div>
              <div style={{ flex: 1, minHeight: 0, padding: 6, display: "flex", flexWrap: "wrap", alignContent: "flex-start", gap: 4, overflow: "auto" }}>
                {values.length === 0 ? (
                  <span style={{ fontSize: 11, color: "#605e5c" }}>No values found for {slicer.field}</span>
                ) : values.map((value) => {
                  const active = selected.includes(value);
                  return (
                    <button
                      key={value}
                      type="button"
                      aria-pressed={active}
                      onClick={() => {
                        const nextItems = active ? selected.filter((v) => v !== value) : [...selected, value];
                        pushHistory();
                        updateActiveSheet({
                          slicers: (activeSheet.slicers || []).map((x) => (x.id === slicer.id ? { ...x, items: nextItems } : x)),
                        });
                        setWorkbookDirty(true);
                        setStatus(nextItems.length > 0 ? `Slicer ${slicer.field}: ${nextItems.join(", ")}` : `Slicer ${slicer.field}: all values`);
                      }}
                      style={{ border: `1px solid ${active ? t.accent : BORDER_STRONG}`, background: active ? t.accent : "#ffffff", color: active ? "#ffffff" : "#323130", borderRadius: 3, padding: "2px 7px", fontSize: 11, cursor: "pointer", maxWidth: "100%", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}
                    >
                      {value}
                    </button>
                  );
                })}
              </div>
              {selected.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    pushHistory();
                    updateActiveSheet({
                      slicers: (activeSheet.slicers || []).map((x) => (x.id === slicer.id ? { ...x, items: [] } : x)),
                    });
                    setWorkbookDirty(true);
                    setStatus(`Slicer ${slicer.field}: cleared`);
                  }}
                  style={{ margin: "0 6px 6px", fontSize: 10.5, padding: "2px 6px", border: `1px solid ${BORDER_STRONG}`, background: "#faf9f8", borderRadius: 3, cursor: "pointer", color: "#323130" }}
                >
                  Clear filter
                </button>
              )}
            </div>
          );
        })}

        {(activeSheet.timelines || []).map((timeline) => {
          const box = getRangeBox(timeline.fromRow, timeline.fromCol, timeline.toRow, timeline.toCol);
          if (!box) return null;
          const updateTimeline = (patch: Partial<TimelineDefinition>, message: string) => {
            pushHistory();
            updateActiveSheet({
              timelines: (activeSheet.timelines || []).map((x) => (x.id === timeline.id ? { ...x, ...patch } : x)),
            });
            setWorkbookDirty(true);
            setStatus(message);
          };
          return (
            <div
              key={timeline.id}
              className="sheet-timeline-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              style={{ position: "absolute", left: box.left, top: box.top, width: Math.max(210, box.width), height: Math.max(102, box.height), display: "flex", flexDirection: "column", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 5, boxShadow: "0 2px 10px rgba(0,0,0,0.16)", zIndex: 18, pointerEvents: "auto", overflow: "hidden" }}
            >
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6, padding: "4px 6px 4px 8px", background: "#f3f2f1", borderBottom: `1px solid ${BORDER}`, fontSize: 11, fontWeight: 600, color: "#323130", flexShrink: 0 }}>
                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{timeline.name} · {timeline.field}</span>
                <button type="button" aria-label="Remove timeline" title="Remove timeline" onClick={() => removeOverlay("timelines", timeline.id, "timeline")} style={{ border: "none", background: "transparent", cursor: "pointer", color: "#605e5c", fontSize: 13, lineHeight: 1, padding: "1px 3px" }}>×</button>
              </div>
              <div style={{ flex: 1, minHeight: 0, padding: "6px 8px", display: "flex", flexDirection: "column", gap: 4, fontSize: 11, color: "#323130", overflow: "auto" }}>
                <label style={{ display: "flex", alignItems: "center", gap: 5 }}>
                  <span style={{ width: 34, color: "#605e5c" }}>Start</span>
                  <input
                    type="date"
                    aria-label={`Timeline ${timeline.name} start date`}
                    value={timeline.start || ""}
                    onChange={(e) => updateTimeline({ start: e.target.value || undefined }, `Timeline ${timeline.name}: start ${e.target.value || "cleared"}`)}
                    style={{ flex: 1, minWidth: 0, fontSize: 11, padding: "2px 4px", border: `1px solid ${BORDER_STRONG}`, borderRadius: 2 }}
                  />
                </label>
                <label style={{ display: "flex", alignItems: "center", gap: 5 }}>
                  <span style={{ width: 34, color: "#605e5c" }}>End</span>
                  <input
                    type="date"
                    aria-label={`Timeline ${timeline.name} end date`}
                    value={timeline.end || ""}
                    onChange={(e) => updateTimeline({ end: e.target.value || undefined }, `Timeline ${timeline.name}: end ${e.target.value || "cleared"}`)}
                    style={{ flex: 1, minWidth: 0, fontSize: 11, padding: "2px 4px", border: `1px solid ${BORDER_STRONG}`, borderRadius: 2 }}
                  />
                </label>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6 }}>
                  <span style={{ fontSize: 10, color: "#605e5c", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                    {timeline.start || timeline.end ? "Filtering source rows by date" : "Choose a date range to filter"}
                  </span>
                  {(timeline.start || timeline.end) && (
                    <button
                      type="button"
                      onClick={() => updateTimeline({ start: undefined, end: undefined }, `Timeline ${timeline.name}: cleared`)}
                      style={{ fontSize: 10.5, padding: "1px 5px", border: `1px solid ${BORDER_STRONG}`, background: "#faf9f8", borderRadius: 2, cursor: "pointer", color: "#323130", flexShrink: 0 }}
                    >
                      Clear
                    </button>
                  )}
                </div>
              </div>
            </div>
          );
        })}

        {(activeSheet.formControls || []).map((ctrl) => {
          const box = getRangeBox(ctrl.fromRow, ctrl.fromCol, ctrl.toRow, ctrl.toCol);
          if (!box) return null;
          const clicks = formClicks[ctrl.id] || 0;
          return (
            <div
              key={ctrl.id}
              className="sheet-form-overlay"
              onMouseDown={(e) => e.stopPropagation()}
              onClick={(e) => e.stopPropagation()}
              style={{ position: "absolute", left: box.left, top: box.top, width: Math.max(140, box.width), height: Math.max(74, box.height), display: "flex", flexDirection: "column", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 5, boxShadow: "0 2px 8px rgba(0,0,0,0.14)", zIndex: 18, pointerEvents: "auto", overflow: "hidden" }}
            >
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6, padding: "3px 6px 3px 8px", background: "#f3f2f1", borderBottom: `1px solid ${BORDER}`, fontSize: 11, fontWeight: 600, color: "#323130", flexShrink: 0 }}>
                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{ctrl.label || ctrl.kind}</span>
                <button type="button" aria-label="Remove form control" title="Remove form control" onClick={() => removeOverlay("formControls", ctrl.id, `${ctrl.kind} form control`)} style={{ border: "none", background: "transparent", cursor: "pointer", color: "#605e5c", fontSize: 13, lineHeight: 1, padding: "1px 3px" }}>×</button>
              </div>
              <div style={{ flex: 1, minHeight: 0, padding: "6px 8px", display: "flex", flexDirection: "column", justifyContent: "center", gap: 4, fontSize: 11, overflow: "auto" }}>
                {ctrl.kind === "button" ? (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        const next = clicks + 1;
                        setFormClicks((prev) => ({ ...prev, [ctrl.id]: next }));
                        setStatus(`${ctrl.label || "Form"} clicked (${next})`);
                      }}
                      style={{ border: `1px solid ${t.accent}`, background: t.accent, color: "#ffffff", borderRadius: 3, padding: "4px 10px", fontSize: 11.5, cursor: "pointer", alignSelf: "flex-start" }}
                    >
                      {ctrl.label || "Button"}
                    </button>
                    <span style={{ fontSize: 10, color: "#605e5c" }}>Clicks: {clicks}</span>
                  </>
                ) : (
                  <>
                    {renderFormOptions(ctrl.id, ctrl.kind)}
                    <span style={{ fontSize: 10, color: "#605e5c" }}>Selected: {formValues[ctrl.id] || "Option 1"}</span>
                  </>
                )}
              </div>
            </div>
          );
        })}
        {appMode === "workbook" && formulaFocused && activeSheet.loaded !== false && (() => {
          const key = `${activeCellPos.row}_${activeCellPos.col}`;
          const merge = findMergeAt(activeSheet.merges || [], activeCellPos.row, activeCellPos.col);
          const box = merge
            ? getRangeBox(merge.r1, merge.c1, merge.r2, merge.c2)
            : getCellBox(activeCellPos.row, activeCellPos.col);
          if (!box) return null;
          const meta = activeSheet.styles[key] || {};
          return (
            <div
              className="sheet-live-edit-cell"
              data-live-edit-cell="true"
              style={{
                position: "absolute",
                left: box.left,
                top: box.top,
                width: box.width,
                height: box.height,
                boxSizing: "border-box",
                background: meta.bg || "#ffffff",
                border: `2px solid ${t.accent}`,
                padding: "2px 8px",
                display: "flex",
                alignItems: meta.valign === "top" ? "flex-start" : meta.valign === "bottom" ? "flex-end" : "center",
                justifyContent: meta.align === "center" ? "center" : meta.align === "right" ? "flex-end" : "flex-start",
                color: meta.color || "#201f1e",
                fontFamily: meta.fontFamily,
                fontSize: typeof meta.fontSize === "number" ? `${meta.fontSize}px` : "12px",
                fontWeight: meta.bold ? 700 : undefined,
                fontStyle: meta.italic ? "italic" : undefined,
                textDecoration: meta.underline && meta.strikethrough ? "underline line-through" : meta.underline ? "underline" : meta.strikethrough ? "line-through" : undefined,
                textAlign: meta.align,
                pointerEvents: "none",
                zIndex: 19,
                overflow: "hidden",
                whiteSpace: meta.wrap ? "pre-wrap" : "nowrap",
                lineHeight: 1.2,
              }}
            >
              <span className="sheet-live-edit-text">{cellInput || "\u00a0"}</span>
            </div>
          );
        })()}
      </div>
    );
  }

  function fillTargetPreview(base: { r1: number; c1: number; r2: number; c2: number }, targetRow: number, targetCol: number) {
    let { r1, c1, r2, c2 } = base;
    if (targetRow > base.r2) r2 = targetRow;
    else if (targetRow < base.r1) r1 = targetRow;
    if (targetCol > base.c2) c2 = targetCol;
    else if (targetCol < base.c1) c1 = targetCol;
    return { r1, c1, r2, c2 };
  }

  function cellAtPoint(x: number, y: number): { row: number; col: number } | null {
    const el = document.elementFromPoint(x, y) as HTMLElement | null;
    const cellEl = el?.closest?.(".ag-cell[col-id^='c_']") as HTMLElement | null;
    const rowEl = cellEl?.closest?.(".ag-row[row-index]") as HTMLElement | null;
    if (!cellEl || !rowEl) return null;
    const colId = cellEl.getAttribute("col-id") || "";
    const rowIdx = rowIndexForDomRow(rowEl);
    const colIdx = Number(colId.slice(2));
    if (rowIdx == null || !Number.isFinite(rowIdx) || !Number.isFinite(colIdx)) return null;
    const merge = findMergeAt(activeSheet.merges || [], rowIdx, colIdx);
    if (merge) return { row: merge.r1, col: merge.c1 };
    return { row: rowIdx, col: colIdx };
  }

  useEffect(() => {
    const raf = window.requestAnimationFrame(updateFillHandle);
    const onResize = () => updateFillHandle();
    window.addEventListener("resize", onResize);
    return () => {
      window.cancelAnimationFrame(raf);
      window.removeEventListener("resize", onResize);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectionRange, activeCellPos, activeSheetIdx, rows.length, columns.length, zoom, appMode, activeSheet.merges, activeSheet.edits, activeSheet.styles, freezeRows, activeSheet.hiddenRows, activeSheet.rowHeights, copilotOpen, showCommentsPane, showEmbeddedVisuals, showChart]);

  useEffect(() => {
    if (!fillDrag) return;
    const base = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const handleMove = (e: MouseEvent) => {
      const cell = cellAtPoint(e.clientX, e.clientY);
      if (!cell) return;
      const preview = fillTargetPreview(base, cell.row, cell.col);
      const box = getRangeBox(preview.r1, preview.c1, preview.r2, preview.c2);
      setFillDrag((prev) => (prev ? { ...prev, targetRow: cell.row, targetCol: cell.col, preview, box } : prev));
    };
    const handleUp = (e: MouseEvent) => {
      const cell = cellAtPoint(e.clientX, e.clientY);
      const preview = cell ? fillTargetPreview(base, cell.row, cell.col) : base;
      setFillDrag(null);
      if (preview.r1 !== base.r1 || preview.c1 !== base.c1 || preview.r2 !== base.r2 || preview.c2 !== base.c2) {
        applyFill(base, preview, `Filled ${refFromRect(preview)}`);
      }
    };
    window.addEventListener("mousemove", handleMove);
    window.addEventListener("mouseup", handleUp);
    return () => {
      window.removeEventListener("mousemove", handleMove);
      window.removeEventListener("mouseup", handleUp);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [fillDrag !== null, selectionRange, activeCellPos, activeSheetIdx]);

  function updatePageSetup(patch: Partial<PageSetup>) {
    pushHistory();
    updateActiveSheet({ pageSetup: normalizePageSetup({ ...pageSetup, ...patch }) });
    if (appMode === "workbook") setWorkbookDirty(true);
  }

  function deleteNamedRange(name: string) {
    const next = namedRanges.filter((n) => n.name !== name);
    pushHistory();
    setNamedRanges(next);
    if (appMode === "workbook") {
      setSheets((prev) => recomputeWorkbookFormulas(prev, next));
      setWorkbookDirty(true);
    }
    setStatus(`Deleted name ${name}`);
  }

  function setFreezePane(cols: number, rows?: number) {
    const fc = Math.max(0, Math.min(16383, Math.round(cols)));
    const fr = rows === undefined ? (activeSheet.freezeRows || 0) : Math.max(0, Math.min(1048575, Math.round(rows)));
    pushHistory();
    updateActiveSheet({ freezeCols: fc, freezeRows: fr });
    if (appMode === "workbook") setWorkbookDirty(true);
  }

  const excelTheme = useMemo(
    () =>
      themeQuartz.withParams({
        accentColor: t.accent,
        backgroundColor: "#ffffff",
        foregroundColor: "#201f1e",
        borderColor: showGridlines ? "#d9d9d9" : "transparent",
        headerBackgroundColor: "#f5f5f5",
        headerTextColor: "#333333",
        headerFontSize: 12,
        headerFontWeight: 600,
        fontSize: 12,
        rowHeight: 24,
        headerHeight: 52,
        cellHorizontalPadding: 9,
        columnBorder: showGridlines,
        rowBorder: showGridlines,
        wrapperBorderRadius: 0,
        spacing: 4,
        fontFamily: SHEET_FONT_FAMILY,
      }),
    [showGridlines, t.accent]
  );

  const columnDefs = useMemo<ColDef[]>(() => {
    const rowIndexCol: ColDef = {
      headerName: "#",
      colId: "__rowIndex",
      width: 64,
      minWidth: 50,
      maxWidth: 96,
      pinned: "left",
      lockPinned: true,
      sortable: false,
      filter: false,
      editable: false,
      resizable: true,
      cellDataType: false,
      headerComponent: SheetHeaderComponent,
      headerComponentParams: { onHeaderSelect: handleHeaderSelect },
      headerClass: selectionKind === "all" ? "sheet-header-selected" : "",
      valueGetter: (params) => { const r = gridRowIndex(params.node); return r != null ? activeSheet.offset + r + 1 : ""; },
      cellStyle: (params) => {
        const r = gridRowIndex(params.node);
        const selected = r != null && selectionRange && (selectionKind === "rows" || selectionKind === "all")
          && r >= selectionRange.r1 && r <= selectionRange.r2;
        return {
          backgroundColor: selected ? "#dcefe3" : "#f3f2f1",
          color: selected ? "#0b5c2e" : "#605e5c",
          fontWeight: selected ? 600 : 400,
          textAlign: "right",
          fontSize: "11px",
          borderRight: "1px solid #c8c6c4",
        };
      },
    };

    const dataCols: ColDef[] = columns.map((col, idx) => {
      const letter = colIndexToLetter(idx);
      const baseName = col.data_type ? `${col.name} (${col.data_type})` : col.name;
      const headerName = showLetters ? (col.name === letter ? letter : `${letter} · ${baseName}`) : baseName;
      const colKey = col.name || `c_${idx}`;
      const hidden = (activeSheet.hiddenCols || []).includes(colKey);
      const legacyWidth = activeSheet.colWidths?.[colKey];
      const width = legacyWidth != null && Number.isFinite(legacyWidth) && legacyWidth > 0 ? legacyWidth : null;
      return {
        headerName,
        headerTooltip: col.data_type ? `${col.name} (${col.data_type})` : col.name,
        headerComponent: SheetHeaderComponent,
        headerComponentParams: { onHeaderSelect: handleHeaderSelect },
        headerClass: (selectionKind === "all" || (selectionKind === "columns" && selectionRange && idx >= selectionRange.c1 && idx <= selectionRange.c2))
          ? "sheet-header-selected"
          : "",
        field: `c_${idx}`,
        colId: `c_${idx}`,
        hide: hidden,
        pinned: idx < freezeCols ? "left" : null,
        lockPinned: idx < freezeCols,
        sortable: true,
        resizable: true,
        filter: false,
        cellDataType: false,
        cellRendererSelector: (params) => {
          const rr = gridRowIndex(params.node);
          if (!autoFilterEnabled || rr !== 0) return undefined;
          return {
            component: AutoFilterHeaderCell,
            params: {
              onOpenFilter: (anchor: HTMLElement) => openAutoFilterPopover(idx, anchor),
            },
          };
        },
        editable: (params) => {
          const rr = gridRowIndex(params.node);
          if (rr == null) return false;
          if (appMode === "workbook" && activeSheet.protected && activeSheet.styles[`${rr}_${idx}`]?.locked !== false) return false;
          if (isMergeCovered(activeSheet.merges || [], rr, idx)) return false;
          if (activeSheet.spillSources?.[`${rr}_${idx}`]) return false;
          return true;
        },
        cellEditor: SheetCellEditor,
        cellEditorParams: (params: any) => {
          const rr = gridRowIndex(params.node);
          const key = rr != null ? `${rr}_${idx}` : "";
          const formula = rr != null ? (activeSheet.formulas || {})[key] : undefined;
          const initialText = formula ?? (params.value === null || params.value === undefined ? "" : String(params.value));
          return {
            editorInitialText: initialText,
            onEditorDraft: (value: string) => {
              if (rr == null) return;
              inlineDraftRef.current = { row: rr, col: idx, value };
              setCellInput(value);
              const sheetNow = sheetsRef.current[activeSheetIdxRef.current];
              const meta = sheetNow?.styles?.[key];
              setActiveCellPreview(value.trim().startsWith("=") ? value : formatCellValue(value, meta));
              setFormulaResult(null);
            },
          };
        },
        colSpan: (params) => {
          const rr = gridRowIndex(params.node);
          if (rr == null) return 1;
          const m = findMergeAt(activeSheet.merges || [], rr, idx);
          if (m && m.r1 === rr && m.c1 === idx) return Math.max(1, m.c2 - m.c1 + 1);
          return 1;
        },
        rowSpan: (params) => {
          const rr = gridRowIndex(params.node);
          if (rr == null) return 1;
          const m = findMergeAt(activeSheet.merges || [], rr, idx);
          if (m && m.r1 === rr && m.c1 === idx) return Math.max(1, m.r2 - m.r1 + 1);
          return 1;
        },
        minWidth: width != null ? Math.min(24, Math.max(8, Math.round(width))) : 80,
        flex: width != null ? 0 : undefined,
        width: width ?? 120,
        valueFormatter: (params) => {
          const rr = gridRowIndex(params.node);
          if (rr != null && isMergeCovered(activeSheet.merges || [], rr, idx)) return "";
          const formula = showFormulas && rr != null ? (activeSheet.formulas || {})[`${rr}_${idx}`] : undefined;
          if (formula) return String(formula);
          const meta = rr != null ? activeSheet.styles[`${rr}_${idx}`] : undefined;
          return formatCellValue(params.value, meta);
        },
        tooltipValueGetter: (params) => {
          const rr = gridRowIndex(params.node);
          const note = rr != null ? (activeSheet.notes || {})[`${rr}_${idx}`] : undefined;
          return note || undefined;
        },
        cellClass: (params) => {
          const rr = gridRowIndex(params.node);
          if (rr == null) return "";
          const key = `${rr}_${idx}`;
          const meta = activeSheet.styles[key];
          const classes: string[] = [];
          if (meta?.wrap) classes.push("sheet-wrap-text");
          if (meta?.valign) classes.push(`sheet-valign-${meta.valign}`);
          if (meta?.indent) classes.push("sheet-indented");
          if (meta?.shrink) classes.push("sheet-shrink-to-fit");
          if (meta?.rotation != null && meta.rotation !== 0) {
            classes.push(meta.rotation === 270 ? "sheet-vertical-text" : "sheet-rotated-text");
          }
          if ((activeSheet.notes || {})[key]) classes.push("sheet-cell-has-note");
          const merge = findMergeAt(activeSheet.merges || [], rr, idx);
          if (merge) classes.push(isMergeTopLeft(merge, rr, idx) ? "sheet-merge-anchor" : "sheet-merge-covered");
          return classes.join(" ");
        },
        cellStyle: (params) => {
          const rr = gridRowIndex(params.node) ?? null;
          const meta = rr != null ? activeSheet.styles[`${rr}_${idx}`] : undefined;
          const merges = activeSheet.merges || [];
          const merge = rr != null ? findMergeAt(merges, rr, idx) : undefined;
          if (rr != null && isMergeCovered(merges, rr, idx)) {
            return { backgroundColor: "#ffffff", color: "transparent", border: showGridlines ? "1px solid #d9d9d9" : "none", zIndex: "0" };
          }
          const anchorMerge = isMergeTopLeft(merge, rr ?? -1, idx);
          const style: Record<string, string> = {};
          if (meta?.bold) style.fontWeight = "700";
          if (meta?.italic) style.fontStyle = "italic";
          if (meta?.underline && meta?.strikethrough) style.textDecoration = "underline line-through";
          else if (meta?.underline) style.textDecoration = "underline";
          else if (meta?.strikethrough) style.textDecoration = "line-through";
          if (meta?.fontFamily) style.fontFamily = meta.fontFamily;
          if (meta?.fontSize) style.fontSize = `${meta.fontSize}px`;
          if (meta?.color) style.color = meta.color;
          if (meta?.bg) style.backgroundColor = meta.bg;
          else if (anchorMerge) style.backgroundColor = "#ffffff";
          else if (bandedRows && rr != null && rr % 2 === 1) style.backgroundColor = "#f7f9fb";
          if (meta?.border) { style.border = "1px solid #666"; }
          if (meta?.borderTop !== undefined) style.borderTop = meta.borderTop ? "1px solid #333" : "none";
          if (meta?.borderRight !== undefined) style.borderRight = meta.borderRight ? "1px solid #333" : "none";
          if (meta?.borderBottom !== undefined) style.borderBottom = meta.borderBottom ? "1px solid #333" : "none";
          if (meta?.borderLeft !== undefined) style.borderLeft = meta.borderLeft ? "1px solid #333" : "none";
          if (meta?.indent) {
            style["--sheet-indent"] = `${Math.max(4, meta.indent * 10)}px`;
          }
          if (meta?.rotation) {
            style["--sheet-rotation"] = `${-meta.rotation}deg`;
          }
          if (anchorMerge && merge) {
            const hiddenRows = new Set(activeSheet.hiddenRows || []);
            let mergeHeight = 0;
            for (let row = merge.r1; row <= merge.r2; row++) {
              if (hiddenRows.has(row)) continue;
              const h = activeSheet.rowHeights?.[row];
              mergeHeight += typeof h === "number" && h > 0 ? h : 24;
            }
            if (mergeHeight > 0) style["--sheet-merge-height"] = `${mergeHeight}px`;
          }
          if (meta?.align) {
            style.textAlign = meta.align;
          } else if (toNumericCellValue(params.value, !!meta?.numFmt) !== null) {
            style.textAlign = "right";
            style.fontVariantNumeric = "tabular-nums";
          }
          if (anchorMerge) {
            style.zIndex = "1";
            style.overflow = "hidden";
            style.borderRight = "1px solid #8a8886";
            style.borderBottom = "1px solid #8a8886";
          }
          if (selectionRange && rr != null) {
            if (rr >= selectionRange.r1 && rr <= selectionRange.r2 && idx >= selectionRange.c1 && idx <= selectionRange.c2) {
              if (!style.backgroundColor) style.backgroundColor = "#dcefe3";
            }
          }
          const cfRules = activeSheet.cfRules || [];
          for (const rule of cfRules) {
            if (rr == null || !cellInA1Scope(rule.scope, rr, idx)) continue;
            if (cfRuleMatches(rule, params.value)) {
              if (!meta?.bg && rule.bg) style.backgroundColor = rule.bg;
              if (!meta?.color && rule.color) style.color = rule.color;
              if (rule.bold) style.fontWeight = "700";
              if (rule.italic) style.fontStyle = "italic";
              break;
            }
          }
          if (cfEnabled && typeof params.value === "number" && !meta?.bg) {
            if (params.value >= cfThreshold) {
              style.backgroundColor = "#dff6dd";
              style.color = "#107c41";
            } else {
              style.backgroundColor = "#fde7e9";
              style.color = "#a4262c";
            }
          }
          if (typeof params.value === "string" && /^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|ERROR!|SPILL!|CALC!|NULL!|LOADING!)/.test(params.value)) {
            style.color = "#b00020";
            style.fontWeight = "600";
            if (!meta?.bg) style.backgroundColor = "#fde7e9";
          }
          if (params.value === null || params.value === undefined) {
            style.color = "#a19f9d";
          }
          return style;
        },
      };
    });

    return [rowIndexCol, ...dataCols];
  }, [columns, activeSheet.offset, activeSheet.styles, activeSheet.formulas, activeSheet.spillSources, activeSheet.colWidths, activeSheet.hiddenCols, activeSheet.hiddenRows, activeSheet.rowHeights, activeSheet.notes, activeSheet.cfRules, activeSheet.merges, activeSheet.protected, appMode, showLetters, showFormulas, freezeCols, cfEnabled, cfThreshold, bandedRows, selectionRange, selectionKind, showGridlines, autoFilterEnabled]);

  const rowData = useMemo(() => {
    const editEntries: Array<[number, number, unknown]> = [];
    let maxRow = rows.length - 1;
    for (const [key, value] of Object.entries(activeSheet.edits)) {
      const sep = key.indexOf("_");
      if (sep < 0) continue;
      const r = Number(key.slice(0, sep));
      const c = Number(key.slice(sep + 1));
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) continue;
      editEntries.push([r, c, value]);
      if (r > maxRow) maxRow = r;
    }
    const baseRows: unknown[][] = rows.slice();
    while (baseRows.length <= maxRow) baseRows.push([]);
    const out: Array<Record<string, unknown>> = new Array(baseRows.length);
    for (let rIdx = 0; rIdx < baseRows.length; rIdx++) {
      const obj: Record<string, unknown> = { __sheetRowIdx: rIdx };
      const row = baseRows[rIdx];
      if (Array.isArray(row)) {
        for (let cIdx = 0; cIdx < row.length; cIdx++) {
          const cell = row[cIdx];
          if (cell === undefined) continue;
          obj[`c_${cIdx}`] = cell;
        }
      }
      out[rIdx] = obj;
    }
    for (const [r, c, value] of editEntries) {
      out[r][`c_${c}`] = value;
    }
    const hiddenRowSet = new Set<number>(activeSheet.hiddenRows || []);
    const isVisibleRow = (rowObj: Record<string, unknown>) => !hiddenRowSet.has(Number(rowObj.__sheetRowIdx));
    const activeSlicers = (activeSheet.slicers || []).filter((s) => Array.isArray(s.items) && s.items.length > 0);
    const activeTimelines = (activeSheet.timelines || []).filter((tl) => Boolean(tl.start?.trim() || tl.end?.trim()));
    const autoFilterEntries = autoFilterEnabled
      ? Object.entries(autoFilterModel).filter(([, selected]) => Array.isArray(selected))
      : [];
    if (activeSlicers.length === 0 && activeTimelines.length === 0 && autoFilterEntries.length === 0) {
      return hiddenRowSet.size > 0 ? out.filter(isVisibleRow) : out;
    }
    const source = { rows, edits: activeSheet.edits };
    type LocalRowFilter = { rect: FeatureRect; col: number; matches: (value: unknown) => boolean };
    const filters: LocalRowFilter[] = [];
    for (const slicer of activeSlicers) {
      const rect = resolveSourceRect(slicer.source);
      if (!rect) continue;
      const headers = getFieldNames(source, rect);
      const fieldLower = slicer.field.trim().toLowerCase();
      const idx = headers.findIndex((h) => h.trim().toLowerCase() === fieldLower);
      if (idx < 0) continue;
      const selected = slicer.items.map((item) => item.trim().toLowerCase());
      filters.push({
        rect,
        col: rect.c1 + idx,
        matches: (value) => selected.includes(String(value ?? "").trim().toLowerCase()),
      });
    }
    for (const timeline of activeTimelines) {
      const rect = resolveSourceRect(timeline.source);
      if (!rect) continue;
      const headers = getFieldNames(source, rect);
      const fieldLower = timeline.field.trim().toLowerCase();
      const idx = headers.findIndex((h) => h.trim().toLowerCase() === fieldLower);
      if (idx < 0) continue;
      filters.push({
        rect,
        col: rect.c1 + idx,
        matches: (value) => valueInTimelineRange(value, timeline.start, timeline.end),
      });
    }
    let result = hiddenRowSet.size > 0 ? out.filter(isVisibleRow) : out;
    if (filters.length > 0) {
      result = result.filter((rowObj) => {
        const rIdx = Number(rowObj.__sheetRowIdx);
        return filters.every((f) => {
          if (rIdx <= f.rect.r1 || rIdx > f.rect.r2) return true;
          return f.matches(cellValueAt(source, rIdx, f.col));
        });
      });
    }
    if (autoFilterEntries.length > 0) {
      result = result.filter((rowObj) => {
        const rIdx = Number(rowObj.__sheetRowIdx);
        if (!Number.isFinite(rIdx) || rIdx === 0) return true;
        return autoFilterEntries.every(([colStr, selected]) => {
          const col = Number(colStr);
          const raw = rowObj[`c_${col}`];
          const text = raw === null || raw === undefined ? "" : String(raw);
          return selected.includes(text);
        });
      });
    }
    return result;
  }, [rows, activeSheet.edits, activeSheet.slicers, activeSheet.timelines, activeSheet.tables, activeSheet.pivotTables, activeSheet.hiddenRows, autoFilterEnabled, autoFilterModel]);

  const sheetRowToGridIndex = useMemo(() => {
    const map = new Map<number, number>();
    rowData.forEach((rowObj, idx) => {
      const sheetRow = Number((rowObj as Record<string, unknown>).__sheetRowIdx);
      if (Number.isFinite(sheetRow)) map.set(sheetRow, idx);
    });
    return map;
  }, [rowData]);

  function gridIndexForSheetRow(row: number): number {
    return sheetRowToGridIndex.get(row) ?? Math.max(0, Math.min(rowData.length - 1, row));
  }

  const isRowPinned = useCallback((node: any): "top" | undefined => {
    const idx = gridRowIndex(node);
    return idx != null && idx < freezeRows ? "top" : undefined;
  }, [freezeRows, activeSheetIdx, rowData]);

  const getRowStyle = useCallback((params: any) => {
    const r = gridRowIndex(params.node);
    if (params.node?.rowPinned === "top" && r != null) {
      // Later pinned-top rows otherwise paint over multi-row merged cells that start in an earlier row.
      return { zIndex: String(10000 - r) } as any;
    }
    return undefined;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeSheetIdx]);

  const getRowHeight = useCallback((params: any) => {
    const meta = freezeRowMetaRef.current;
    const node = params.node as any;
    const r = gridRowIndex(params.node) ?? -1;
    if (meta.hiddenRows.includes(r)) return 0;
    // Frozen rows are shown as pinned copies; collapse their source rows in the body.
    if (node && !node.rowPinned && r >= 0 && r < meta.freezeRows) return 0;
    const explicit = meta.rowHeights[r];
    const baseHeight = typeof explicit === "number" && explicit > 0 ? explicit : 24;
    if (r >= 0) {
      const ctx = rowAutoHeightCtxRef.current;
      const cache = rowAutoHeightCacheRef.current.map;
      let required = cache.get(r);
      if (required === undefined) {
        required = 0;
        if (ctx) {
          const rowValues = ctx.rows[r] as unknown[] | undefined;
          const maxCols = ctx.columns.length;
          for (let c = 0; c < maxCols; c++) {
            const metaStyle = ctx.styles[`${r}_${c}`];
            if (!metaStyle?.wrap) continue;
            if (findMergeAt(ctx.merges, r, c)) continue;
            const key = `${r}_${c}`;
            const raw = key in ctx.edits ? ctx.edits[key] : rowValues?.[c];
            if (raw === null || raw === undefined) continue;
            const formula = ctx.showFormulas ? ctx.formulas[key] : undefined;
            const text = formula ? String(formula) : formatCellValue(raw, metaStyle);
            if (!text) continue;
            const colKey = ctx.columns[c]?.name || `c_${c}`;
            const parsedWidth = Number(ctx.colWidths[colKey]);
            const colWidth = Number.isFinite(parsedWidth) && parsedWidth > 0 ? parsedWidth : 80;
            const indent = metaStyle.indent ? Math.max(4, metaStyle.indent * 10) : 0;
            const innerWidth = Math.max(8, colWidth - SHEET_CELL_HORIZONTAL_PADDING * 2 - indent - 2);
            const fontSize = metaStyle.fontSize && metaStyle.fontSize > 0 ? metaStyle.fontSize : 12;
            const font = `${metaStyle.italic ? "italic " : ""}${metaStyle.bold ? 700 : 400} ${fontSize}px ${metaStyle.fontFamily ? `"${metaStyle.fontFamily}", ${SHEET_FONT_FAMILY}` : SHEET_FONT_FAMILY}`;
            const lines = wrappedTextLineCount(text, innerWidth, font);
            const needed = Math.ceil(lines * fontSize * 1.2 + 2);
            if (needed > required) required = needed;
          }
        }
        cache.set(r, required);
      }
      if (required > baseHeight) return required;
    }
    return typeof explicit === "number" && explicit > 0 ? explicit : undefined;
  }, []);

  useEffect(() => {
    const api = gridApiRef.current;
    if (!api || api.isDestroyed?.()) return;
    const raf = window.requestAnimationFrame(() => {
      const current = gridApiRef.current;
      if (!current || current.isDestroyed?.()) return;
      current.resetRowHeights?.();
      updateFillHandle();
    });
    return () => window.cancelAnimationFrame(raf);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [freezeRows, freezeCols, activeSheetIdx, activeSheet.styles, activeSheet.edits, activeSheet.formulas, activeSheet.colWidths, activeSheet.hiddenRows, activeSheet.rowHeights, activeSheet.merges, rows.length, showFormulas]);

  // Sheet cells hold mixed spreadsheet values (numbers, text, formulas), so let this app's
  // own coercion handle edits instead of AG Grid's inferred per-column data type validation.
  const defaultColDef = useMemo<ColDef>(() => ({ flex: 1, minWidth: 110, resizable: true, sortable: true, filter: false, cellDataType: false }), []);

  const chartBars = useMemo(() => {
    if (!showChart || rows.length === 0) return [];
    const colIdx = activeCellPos.col;
    const vals = rows.slice(0, 16).map((r, i) => {
      const key = `${i}_${colIdx}`;
      const raw = key in activeSheet.edits ? activeSheet.edits[key] : r[colIdx];
      if (raw === null || raw === undefined || String(raw).trim() === "") return null;
      const val = Number(raw);
      if (!Number.isFinite(val)) return null;
      const labelKey = `${i}_0`;
      const labelRaw = labelKey === key ? raw : (labelKey in activeSheet.edits ? activeSheet.edits[labelKey] : r[0]);
      const label = String(labelRaw ?? i + 1).trim() || `Row ${i + 1}`;
      return { label, val };
    }).filter((x): x is { label: string; val: number } => x !== null);
    if (vals.length === 0) return [];
    const maxVal = Math.max(...vals.map((x) => Math.abs(x.val)), 1);
    return vals.map((x) => ({ ...x, pct: Math.max(4, (Math.abs(x.val) / maxVal) * 100) }));
  }, [showChart, rows, activeCellPos.col, activeSheet.edits]);

  const printPreviewData = useMemo(() => {
    const norm = normalizeResult(rawResult);
    const totalRows = norm.rows.length;
    const totalCols = norm.columns.length;
    let r1 = 0;
    let c1 = 0;
    let r2 = Math.max(0, totalRows - 1);
    let c2 = Math.max(0, totalCols - 1);
    const area = pageSetup.printArea.trim().replace(/^[^!]+!/, "").replace(/\$/g, "");
    const m = area.match(/^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/);
    if (m) {
      const ca = letterToColIndex(m[1].toUpperCase());
      const ra = Number(m[2]) - 1;
      const cb = m[3] ? letterToColIndex(m[3].toUpperCase()) : ca;
      const rb = m[4] ? Number(m[4]) - 1 : ra;
      c1 = Math.max(0, Math.min(ca, cb));
      c2 = Math.max(c1, Math.min(totalCols - 1, Math.max(ca, cb)));
      r1 = Math.max(0, Math.min(ra, rb));
      r2 = Math.max(r1, Math.min(totalRows - 1, Math.max(ra, rb)));
    } else {
      let lastRow = -1;
      let lastCol = -1;
      for (let r = 0; r < totalRows; r++) {
        for (let c = 0; c < totalCols; c++) {
          const k = `${r}_${c}`;
          const v = k in activeSheet.edits ? activeSheet.edits[k] : norm.rows[r]?.[c];
          if (v !== null && v !== undefined && String(v) !== "") {
            if (r > lastRow) lastRow = r;
            if (c > lastCol) lastCol = c;
          }
        }
      }
      if (lastRow >= 0) { r2 = lastRow; c2 = lastCol; }
      else { r2 = Math.min(r2, 9); c2 = Math.min(c2, 5); }
    }
    const maxPreviewRows = 200;
    const truncated = r2 - r1 + 1 > maxPreviewRows;
    if (truncated) r2 = r1 + maxPreviewRows - 1;
    const colIdxs: number[] = [];
    for (let c = c1; c <= c2; c++) colIdxs.push(c);
    const rowIdxs: number[] = [];
    for (let r = r1; r <= r2; r++) rowIdxs.push(r);
    const values: Record<string, string> = {};
    for (const r of rowIdxs) {
      for (const c of colIdxs) {
        const k = `${r}_${c}`;
        const base = norm.rows[r]?.[c];
        const v = k in activeSheet.edits ? activeSheet.edits[k] : base;
        values[k] = v === null || v === undefined || v === "" ? "" : formatCellValue(v, activeSheet.styles[k]);
      }
    }
    return { r1, c1, r2, c2, colIdxs, rowIdxs, values, truncated, columns: norm.columns };
  }, [rawResult, activeSheet.edits, activeSheet.styles, pageSetup.printArea]);

  const activeKeyForInput = `${activeCellPos.row}_${activeCellPos.col}`;
  const committedRawVal = activeKeyForInput in activeSheet.edits ? activeSheet.edits[activeKeyForInput] : rows[activeCellPos.row]?.[activeCellPos.col];
  const committedFormula = (activeSheet.formulas || {})[activeKeyForInput];
  const committedCellInput = committedFormula
    ? committedFormula
    : (committedRawVal === null || committedRawVal === undefined ? "" : String(committedRawVal));

  function cellBlankNow(row: number, col: number): boolean {
    const k = `${row}_${col}`;
    const base = rows[row]?.[col];
    const v = k in activeSheet.edits ? activeSheet.edits[k] : base;
    if (v === null || v === undefined) return true;
    if (typeof v === "string") return v.trim() === "";
    return false;
  }

  function evaluateFormulaPreview(formula: string, row: number, col: number, editsOverride?: Record<string, unknown>): string {
    try {
      const ctx = makeEvalContext(sheets, activeSheetIdxRef.current, undefined, namedRangesRef.current, editsOverride, undefined, row, col);
      const value = evaluateFormulaValue(formula, ctx);
      if (isFormulaError(value)) return value.__formulaError === "#LOADING!" ? "#LOADING! (referenced sheet is still loading)" : value.__formulaError;
      return formatFormulaResult(value);
    } catch (err) {
      return `#ERROR! (${String(err)})`;
    }
  }

  function updateBarForCell(row: number, col: number) {
    const key = `${row}_${col}`;
    const raw = key in activeSheet.edits ? activeSheet.edits[key] : rows[row]?.[col];
    const formula = (activeSheet.formulas || {})[key];
    const meta = activeSheet.styles?.[key];
    setActiveCellPos({ row, col });
    setActiveCellRef(`${colIndexToLetter(col)}${row + activeSheet.offset + 1}`);
    setCellInput(formula ? formula : (raw === null || raw === undefined ? "" : String(raw)));
    setActiveCellPreview(formula ? formula : formatCellValue(raw, meta));
    setFormulaResult(formula ? `${formula}  ->  ${evaluateFormulaPreview(formula, row, col)}` : spillBannerForCell(key, raw, meta));
  }

  function selectCell(row: number, col: number, extend = false) {
    if (appMode === "workbook" && activeSheet.loaded === false) {
      setStatus("Sheet is still loading…");
      return;
    }
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    const nr = Math.max(0, Math.min(maxRow, row));
    const nc = Math.max(0, Math.min(maxCol, col));
    setSelectionKind("cells");
    setCtrlAArmed(null);
    if (extend) {
      const base = anchorCell ?? activeCellPos;
      setAnchorCell(base);
      setSelectionRange({
        r1: Math.min(base.row, nr), c1: Math.min(base.col, nc),
        r2: Math.max(base.row, nr), c2: Math.max(base.col, nc),
      });
    } else {
      setAnchorCell({ row: nr, col: nc });
      setSelectionRange(null);
    }
    updateBarForCell(nr, nc);
    window.setTimeout(() => {
      const api = gridApiRef.current;
      if (!api || api.isDestroyed?.()) return;
      const gridRow = gridIndexForSheetRow(nr);
      try {
        api.ensureIndexVisible?.(gridRow, "auto");
        api.ensureColumnVisible?.(`c_${nc}`, "auto");
        api.setFocusedCell?.(gridRow, `c_${nc}`);
      } catch { /* pinned or virtualized rows can reject focus sync */ }
    }, 0);
  }

  function isRowHiddenNow(row: number): boolean {
    return (activeSheet.hiddenRows || []).includes(row);
  }

  function isColHiddenNow(col: number): boolean {
    const colName = columns[col]?.name || `c_${col}`;
    return (activeSheet.hiddenCols || []).includes(colName) || (activeSheet.hiddenCols || []).includes(`c_${col}`);
  }

  function moveActiveCellBy(dRow: number, dCol: number, extend = false) {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    let nr = activeCellPos.row;
    let nc = activeCellPos.col;
    if (dRow !== 0) {
      const step = dRow > 0 ? 1 : -1;
      let candidate = Math.max(0, Math.min(maxRow, nr + dRow));
      let guard = 0;
      while (candidate !== nr && isRowHiddenNow(candidate) && guard++ < 5000) {
        const next = candidate + step;
        if (next < 0 || next > maxRow) break;
        candidate = next;
      }
      nr = candidate;
    }
    if (dCol !== 0) {
      const step = dCol > 0 ? 1 : -1;
      let candidate = Math.max(0, Math.min(maxCol, nc + dCol));
      let guard = 0;
      while (candidate !== nc && isColHiddenNow(candidate) && guard++ < 2000) {
        const next = candidate + step;
        if (next < 0 || next > maxCol) break;
        candidate = next;
      }
      nc = candidate;
    }
    if (nr === activeCellPos.row && nc === activeCellPos.col) return;
    selectCell(nr, nc, extend);
  }

  function jumpEdge(dRow: number, dCol: number, extend = false) {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    let r = activeCellPos.row;
    let c = activeCellPos.col;
    if (dRow !== 0) {
      const step = dRow > 0 ? 1 : -1;
      let nr = r + step;
      if (nr < 0 || nr > maxRow) {
        selectCell(r, c, extend);
        return;
      }
      if (!cellBlankNow(nr, c)) {
        while (nr + step >= 0 && nr + step <= maxRow && !cellBlankNow(nr + step, c)) nr += step;
      } else {
        while (nr >= 0 && nr <= maxRow && cellBlankNow(nr, c) && nr !== 0 && nr !== maxRow) nr += step;
      }
      r = nr;
    }
    if (dCol !== 0) {
      const step = dCol > 0 ? 1 : -1;
      let nc = c + step;
      if (nc < 0 || nc > maxCol) {
        selectCell(r, c, extend);
        return;
      }
      if (!cellBlankNow(r, nc)) {
        while (nc + step >= 0 && nc + step <= maxCol && !cellBlankNow(r, nc + step)) nc += step;
      } else {
        while (nc >= 0 && nc <= maxCol && cellBlankNow(r, nc) && nc !== 0 && nc !== maxCol) nc += step;
      }
      c = nc;
    }
    selectCell(r, c, extend);
  }

  function lastUsedCell(): { row: number; col: number } {
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    let lastRow = -1;
    let lastCol = -1;
    for (const [k, v] of Object.entries(activeSheet.edits)) {
      if (v === null || v === undefined || String(v).trim() === "") continue;
      const sep = k.indexOf("_");
      if (sep < 0) continue;
      const r = Number(k.slice(0, sep));
      const c = Number(k.slice(sep + 1));
      if (Number.isInteger(r) && Number.isInteger(c) && r >= 0 && c >= 0) {
        lastRow = Math.max(lastRow, r);
        lastCol = Math.max(lastCol, c);
      }
    }
    for (let r = maxRow; r >= 0; r--) {
      const row = rows[r];
      if (!Array.isArray(row) || row.length === 0) continue;
      for (let c = Math.min(maxCol, row.length - 1); c >= 0; c--) {
        const v = row[c];
        if (v !== null && v !== undefined && String(v).trim() !== "") {
          lastRow = Math.max(lastRow, r);
          lastCol = Math.max(lastCol, c);
          break;
        }
      }
    }
    if (lastRow < 0 || lastCol < 0) return { row: 0, col: 0 };
    return { row: lastRow, col: lastCol };
  }

  function handleHeaderSelect(colId: string, shiftKey: boolean, _event?: React.MouseEvent) {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    if (colId === "__rowIndex") {
      selectAllCells();
      return;
    }
    if (!colId.startsWith("c_")) return;
    const idx = Number(colId.slice(2));
    if (!Number.isFinite(idx)) return;
    const maxCol = Math.max(0, columns.length - 1);
    const target = Math.max(0, Math.min(maxCol, idx));
    const anchorCol = shiftKey
      ? (selectionKind === "columns" && anchorCell ? anchorCell.col : (selectionRange ? selectionRange.c1 : activeCellPos.col))
      : target;
    selectColumnRange(anchorCol, target);
    setAnchorCell({ row: 0, col: anchorCol });
    headerSelectionDragRef.current = { kind: "columns", anchor: anchorCol };
    const onMove = (ev: MouseEvent) => {
      const drag = headerSelectionDragRef.current;
      if (!drag || drag.kind !== "columns") return;
      const el = document.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null;
      const header = el?.closest?.("[data-sheet-col-index]") as HTMLElement | null;
      if (!header) return;
      const col = Number(header.dataset.sheetColIndex);
      if (Number.isFinite(col)) selectColumnRange(drag.anchor, col);
    };
    const onUp = () => {
      headerSelectionDragRef.current = null;
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  }

  function startRowHeaderDrag(anchorRow: number) {
    headerSelectionDragRef.current = { kind: "rows", anchor: anchorRow };
    const onMove = (ev: MouseEvent) => {
      const drag = headerSelectionDragRef.current;
      if (!drag || drag.kind !== "rows") return;
      const el = document.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null;
      const cell = el?.closest?.('.ag-cell[col-id="__rowIndex"], .ag-cell[row-index]') as HTMLElement | null;
      if (!cell) return;
      const rowEl = cell.closest('.ag-row[row-index]') as HTMLElement | null;
      const rowIdx = Number(cell.getAttribute("row-index") ?? rowEl?.getAttribute("row-index"));
      if (!Number.isFinite(rowIdx)) return;
      const rowField = gridApiRef.current?.getDisplayedRowAtIndex?.(rowIdx);
      const rr = rowField ? gridRowIndex(rowField) : null;
      if (rr != null) selectRowRange(drag.anchor, rr);
    };
    const onUp = () => {
      headerSelectionDragRef.current = null;
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  }

  function openAutoFilterPopover(col: number, anchor: HTMLElement) {
    const norm = normalizeResult(rawResult);
    const seen = new Set<string>();
    const allValues: string[] = [];
    for (let r = 1; r < norm.rows.length; r++) {
      const key = `${r}_${col}`;
      const raw = key in activeSheet.edits ? activeSheet.edits[key] : norm.rows[r]?.[col];
      const text = raw === null || raw === undefined ? "" : String(raw);
      if (!seen.has(text)) { seen.add(text); allValues.push(text); }
    }
    allValues.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" }));
    const selected = autoFilterModel[col] ? [...autoFilterModel[col]] : [...allValues];
    const rect = anchor.getBoundingClientRect();
    const width = 230;
    const height = 306;
    setAutoFilterPopover({
      col,
      left: Math.max(8, Math.min(window.innerWidth - width - 8, rect.left)),
      top: Math.max(8, Math.min(window.innerHeight - height - 8, rect.bottom + 2)),
      draft: selected,
      search: "",
      allValues,
    });
  }

  function applyAutoFilterPopover() {
    const pop = autoFilterPopover;
    if (!pop) return;
    if (pop.draft.length === 0) {
      setAutoFilterModel((prev) => ({ ...prev, [pop.col]: [] }));
    } else if (pop.draft.length === pop.allValues.length) {
      setAutoFilterModel((prev) => { const next = { ...prev }; delete next[pop.col]; return next; });
    } else {
      setAutoFilterModel((prev) => ({ ...prev, [pop.col]: [...pop.draft] }));
    }
    setAutoFilterPopover(null);
    setAutoFilterEnabled(true);
    setStatus(`AutoFilter applied to ${colIndexToLetter(pop.col)}`);
  }

  function clearAllAutoFilters() {
    setAutoFilterModel({});
    setAutoFilterPopover(null);
    setQuickFilter("");
    gridApiRef.current?.setFilterModel?.(null);
  }

  function selectColumnRange(anchorCol: number, focusCol: number) {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    const a = Math.max(0, Math.min(maxCol, anchorCol));
    const f = Math.max(0, Math.min(maxCol, focusCol));
    const c1 = Math.min(a, f);
    const c2 = Math.max(a, f);
    setSelectionKind("columns");
    setAnchorCell({ row: 0, col: a });
    setSelectionRange({ r1: 0, c1, r2: maxRow, c2 });
    setCtrlAArmed(null);
    const activeRow = Math.max(0, Math.min(maxRow, activeCellPos.row));
    updateBarForCell(activeRow, f);
    setStatus(c1 === c2
      ? `Selected column ${colIndexToLetter(c1)} (${maxRow + 1} row${maxRow === 0 ? "" : "s"})`
      : `Selected columns ${colIndexToLetter(c1)}:${colIndexToLetter(c2)} (${maxRow + 1} rows)`);
  }

  function selectRowRange(anchorRow: number, focusRow: number) {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    const a = Math.max(0, Math.min(maxRow, anchorRow));
    const f = Math.max(0, Math.min(maxRow, focusRow));
    const r1 = Math.min(a, f);
    const r2 = Math.max(a, f);
    setSelectionKind("rows");
    setAnchorCell({ row: a, col: 0 });
    setSelectionRange({ r1, c1: 0, r2, c2: maxCol });
    setCtrlAArmed(null);
    const activeCol = Math.max(0, Math.min(maxCol, activeCellPos.col));
    updateBarForCell(f, activeCol);
    setStatus(r1 === r2
      ? `Selected row ${r1 + activeSheet.offset + 1} (${maxCol + 1} column${maxCol === 0 ? "" : "s"})`
      : `Selected rows ${r1 + activeSheet.offset + 1}:${r2 + activeSheet.offset + 1} (${maxCol + 1} columns)`);
  }

  function setCtrlAArmed(value: { sheetIdx: number; rectKey: string } | null) {
    ctrlAArmedRef.current = value;
  }

  function selectCurrentColumn() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const anchorCol = selectionKind === "columns" && anchorCell ? anchorCell.col : activeCellPos.col;
    selectColumnRange(anchorCol, activeCellPos.col);
  }

  function selectCurrentRow() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const anchorRow = selectionKind === "rows" && anchorCell ? anchorCell.row : activeCellPos.row;
    selectRowRange(anchorRow, activeCellPos.row);
  }

  function selectAllCells() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    setSelectionKind("all");
    setAnchorCell({ row: 0, col: 0 });
    setSelectionRange({ r1: 0, c1: 0, r2: maxRow, c2: maxCol });
    setCtrlAArmed(null);
    setStatus(`Selected all cells (${maxRow + 1} × ${maxCol + 1})`);
  }

  function selectCurrentRegionOrAll() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const maxRow = Math.max(0, rows.length - 1);
    const maxCol = Math.max(0, columns.length - 1);
    const region = detectCurrentRegion(rows, activeSheet.edits, activeCellPos.row, activeCellPos.col, rows.length, columns.length);
    const clamped = {
      r1: Math.max(0, Math.min(maxRow, region.r1)),
      c1: Math.max(0, Math.min(maxCol, region.c1)),
      r2: Math.max(0, Math.min(maxRow, region.r2)),
      c2: Math.max(0, Math.min(maxCol, region.c2)),
    };
    const rectKey = `${clamped.r1}_${clamped.c1}_${clamped.r2}_${clamped.c2}`;
    if (ctrlAArmedRef.current && ctrlAArmedRef.current.sheetIdx === activeSheetIdx && ctrlAArmedRef.current.rectKey === rectKey) {
      selectAllCells();
      return;
    }
    setSelectionKind("cells");
    setAnchorCell({ row: clamped.r1, col: clamped.c1 });
    const single = clamped.r1 === clamped.r2 && clamped.c1 === clamped.c2;
    setSelectionRange(single ? null : clamped);
    setCtrlAArmed({ sheetIdx: activeSheetIdx, rectKey });
    if (!single) updateBarForCell(clamped.r1, clamped.c1);
    setStatus(`Selected current region ${refFromRect({ ...clamped, r1: clamped.r1 + activeSheet.offset, r2: clamped.r2 + activeSheet.offset })} — press Ctrl+A again for the entire sheet`);
  }

  function fillSelectionFromInput() {
    if (appMode !== "workbook") {
      void runPage(0, limit, activeSheet.sql, activeSheet.sort);
      return;
    }
    if (activeSheet.loaded === false) return;
    const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const startRow = activeCellPos.row;
    const startCol = activeCellPos.col;
    const raw = cellInput;
    const trimmed = raw.trim();
    const isFormula = trimmed.startsWith("=");
    const targetCells: Array<{ row: number; col: number }> = [];
    for (let r = rect.r1; r <= rect.r2; r++) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        if (activeSheet.protected && isCellLocked(r, c)) continue;
        targetCells.push({ row: r, col: c });
      }
    }
    if (targetCells.length === 0) {
      setStatus("Cells are locked (sheet protected)");
      return;
    }
    const blockedSpill = firstBlockedSpill(targetCells, false);
    if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
    pushHistory();
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    for (const { row, col } of targetCells) {
      const key = `${row}_${col}`;
      if (isFormula) {
        const formula = translateFormula(trimmed, row - startRow, col - startCol);
        nextFormulas[key] = formula;
        try {
          const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, nextEdits, undefined, row, col);
          nextEdits[key] = formulaValueToCellValue(evaluateFormulaValue(formula, ctx));
        } catch {
          nextEdits[key] = "";
        }
      } else {
        delete nextFormulas[key];
        const asNum = trimmed !== "" && /^-?\d+(\.\d+)?$/.test(trimmed) ? Number(trimmed) : raw;
        nextEdits[key] = asNum;
      }
    }
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    syncCellBarFromPatch({ edits: nextEdits, formulas: nextFormulas }, activeCellPos.row, activeCellPos.col);
    setWorkbookDirty(true);
    setError(null);
    setStatus(targetCells.length > 1
      ? `Filled ${targetCells.length} cell(s) in ${refFromRect(rect)}`
      : `Updated ${activeCellRef}`);
  }

  async function pasteValuesOnly() {
    if (appMode !== "workbook") {
      setStatus("Paste values only is available in workbook mode");
      return;
    }
    if (activeSheet.loaded === false) return;
    const clip = clipboardRef.current;
    if (!clip) {
      await pasteActiveCell();
      return;
    }
    const anchorRow = selectionRange ? selectionRange.r1 : activeCellPos.row;
    const anchorCol = selectionRange ? selectionRange.c1 : activeCellPos.col;
    const hasMultiSel = !!selectionRange && (selectionRange.r2 > selectionRange.r1 || selectionRange.c2 > selectionRange.c1);
    const selH = selectionRange ? selectionRange.r2 - selectionRange.r1 + 1 : 1;
    const selW = selectionRange ? selectionRange.c2 - selectionRange.c1 + 1 : 1;
    const outRows = hasMultiSel ? Math.max(selH, clip.rows) : clip.rows;
    const outCols = hasMultiSel ? Math.max(selW, clip.cols) : clip.cols;
    if (activeSheet.protected) {
      let anyUnlocked = false;
      for (let rr = 0; rr < outRows && !anyUnlocked; rr++) {
        for (let cc = 0; cc < outCols; cc++) {
          if (!isCellLocked(anchorRow + rr, anchorCol + cc)) { anyUnlocked = true; break; }
        }
      }
      if (!anyUnlocked) { setStatus("Cells are locked (sheet protected)"); return; }
    }
    {
      const destCells: Array<{ row: number; col: number }> = [];
      for (let rr = 0; rr < outRows; rr++) for (let cc = 0; cc < outCols; cc++) destCells.push({ row: anchorRow + rr, col: anchorCol + cc });
      const blockedSpill = firstBlockedSpill(destCells, false);
      if (blockedSpill) { setStatus(spillBlockedMessage(blockedSpill.anchor)); return; }
    }
    pushHistory();
    ensureSheetSize(anchorRow + outRows, anchorCol + outCols);
    const nextEdits = { ...activeSheet.edits };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    const mod = (n: number, m: number) => ((n % m) + m) % m;
    let skippedLocked = 0;
    for (let rr = 0; rr < outRows; rr++) {
      for (let cc = 0; cc < outCols; cc++) {
        const dr = anchorRow + rr;
        const dc = anchorCol + cc;
        if (activeSheet.protected && isCellLocked(dr, dc)) { skippedLocked++; continue; }
        const src = clip.cells[mod(rr, clip.rows)][mod(cc, clip.cols)];
        const dk = `${dr}_${dc}`;
        delete nextFormulas[dk];
        nextEdits[dk] = src.value;
      }
    }
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas });
    syncCellBarFromPatch({ edits: nextEdits, formulas: nextFormulas }, activeCellPos.row, activeCellPos.col);
    setWorkbookDirty(true);
    setStatus(`Pasted values only (${outRows} × ${outCols}) at ${colIndexToLetter(anchorCol)}${anchorRow + 1}${skippedLocked > 0 ? ` (${skippedLocked} locked skipped)` : ""}`);
  }

  function insertDateOrTime(kind: "date" | "time") {
    if (appMode !== "workbook") {
      setStatus("Date/time inserts are available in workbook mode");
      return;
    }
    if (activeSheet.loaded === false) return;
    const r = activeCellPos.row;
    const c = activeCellPos.col;
    if (activeSheet.protected && isCellLocked(r, c)) { setStatus("Cell is locked (sheet protected)"); return; }
    const key = `${r}_${c}`;
    const spillAnchor = activeSheet.spillSources?.[key];
    if (spillAnchor) { setStatus(spillBlockedMessage(spillAnchor)); return; }
    const now = new Date();
    const value = kind === "date"
      ? excelDateSerial(now)
      : (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds() + now.getMilliseconds() / 1000) / 86400;
    pushHistory();
    const nextEdits = { ...activeSheet.edits, [key]: value };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    delete nextFormulas[key];
    const nextStyles = { ...activeSheet.styles, [key]: { ...(activeSheet.styles[key] || {}), numFmt: kind, decimals: undefined } };
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas, styles: nextStyles });
    syncCellBarFromPatch({ edits: nextEdits, formulas: nextFormulas, styles: nextStyles }, r, c);
    setWorkbookDirty(true);
    setStatus(kind === "date" ? `Inserted date in ${activeCellRef}` : `Inserted time in ${activeCellRef}`);
  }

  function insertHyperlink() {
    if (appMode !== "workbook") {
      setStatus("Hyperlinks are available in workbook mode");
      return;
    }
    if (activeSheet.loaded === false) return;
    const r = activeCellPos.row;
    const c = activeCellPos.col;
    if (activeSheet.protected && isCellLocked(r, c)) { setStatus("Cell is locked (sheet protected)"); return; }
    const currentRaw = `${r}_${c}` in activeSheet.edits ? activeSheet.edits[`${r}_${c}`] : rows[r]?.[c];
    const url = window.prompt("Hyperlink URL:", currentRaw ? String(currentRaw) : "https://");
    if (url == null) return;
    const trimmed = url.trim();
    if (!trimmed) return;
    const key = `${r}_${c}`;
    pushHistory();
    const nextEdits = { ...activeSheet.edits, [key]: trimmed };
    const nextFormulas = { ...(activeSheet.formulas || {}) };
    delete nextFormulas[key];
    const nextStyles = { ...activeSheet.styles, [key]: { ...(activeSheet.styles[key] || {}), color: "#0563c1", underline: true } };
    updateActiveSheet({ edits: nextEdits, formulas: nextFormulas, styles: nextStyles });
    syncCellBarFromPatch({ edits: nextEdits, formulas: nextFormulas, styles: nextStyles }, r, c);
    setWorkbookDirty(true);
    setStatus(`Hyperlink set in ${activeCellRef}`);
  }

  function hideSelectedRows() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    if (activeSheet.protected) { guardProtected("hide rows"); return; }
    const range = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const hidden = new Set(activeSheet.hiddenRows || []);
    for (let r = range.r1; r <= range.r2; r++) hidden.add(r);
    pushHistory();
    updateActiveSheet({ hiddenRows: Array.from(hidden) });
    if (appMode === "workbook") setWorkbookDirty(true);
    setStatus(range.r1 === range.r2 ? `Hid row ${range.r1 + activeSheet.offset + 1}` : `Hid ${range.r2 - range.r1 + 1} row(s)`);
  }

  function hideSelectedCols() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    if (activeSheet.protected) { guardProtected("hide columns"); return; }
    const range = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
    const hidden = new Set(activeSheet.hiddenCols || []);
    for (let c = range.c1; c <= range.c2; c++) {
      const col = columns[c];
      hidden.add(col?.name || `c_${c}`);
    }
    pushHistory();
    updateActiveSheet({ hiddenCols: Array.from(hidden) });
    if (appMode === "workbook") setWorkbookDirty(true);
    const label = range.c1 === range.c2 ? colIndexToLetter(range.c1) : `${colIndexToLetter(range.c1)}:${colIndexToLetter(range.c2)}`;
    setStatus(`Hid column(s) ${label}`);
  }

  function recalculateNow() {
    if (appMode !== "workbook") {
      setStatus("Recalculate is available in workbook mode");
      return;
    }
    const count = totalFormulaCount(sheetsRef.current);
    if (count === 0) {
      setStatus("Nothing to recalculate — no formulas in this workbook");
      return;
    }
    if (count > MAX_EAGER_FORMULA_RECOMPUTE) {
      setStatus(`Workbook has ${count.toLocaleString()} formulas — cached values kept for speed`);
      return;
    }
    const next = recomputeWorkbookFormulas(sheetsRef.current, namedRangesRef.current);
    sheetsRef.current = next;
    setSheets(next);
    const active = next[activeSheetIdxRef.current];
    if (active) {
      const key = `${activeCellPosRef.current.row}_${activeCellPosRef.current.col}`;
      const norm = normalizeResult(active.data);
      const raw = key in active.edits ? active.edits[key] : norm.rows[activeCellPosRef.current.row]?.[activeCellPosRef.current.col];
      const formula = (active.formulas || {})[key];
      const meta = active.styles?.[key];
      setCellInput(formula ? formula : (raw === null || raw === undefined ? "" : String(raw)));
      setActiveCellPreview(formula ? formula : formatCellValue(raw, meta));
      if (formula) setFormulaResult(`${formula}  ->  ${formatCellValue(raw, meta)}`);
    }
    setWorkbookDirty(true);
    setStatus(`Recalculated ${count.toLocaleString()} formula(s)`);
  }

  function focusFormulaBar() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    const input = document.querySelector<HTMLInputElement>('[data-sheet-formula-input="true"]');
    if (!input) return;
    setCellInput(committedCellInput);
    input.focus();
    const end = input.value.length;
    window.setTimeout(() => {
      try { input.setSelectionRange(end, end); } catch { /* ignore */ }
    }, 0);
    setStatus(`Edit ${activeCellRef} — Enter to commit, Esc to cancel`);
  }

  function startTypingInCell(initialChar: string) {
    if (appMode !== "workbook" || activeSheet.loaded === false) return;
    if (activeSheet.protected && isCellLocked(activeCellPos.row, activeCellPos.col)) {
      setStatus("Cell is locked (sheet protected)");
      return;
    }
    const activeSpillAnchor = activeSheet.spillSources?.[`${activeCellPos.row}_${activeCellPos.col}`];
    if (activeSpillAnchor) {
      setStatus(spillBlockedMessage(activeSpillAnchor));
      return;
    }
    setCellInput(initialChar);
    setFormulaResult(null);
    const input = document.querySelector<HTMLInputElement>('[data-sheet-formula-input="true"]');
    if (!input) return;
    input.focus();
    window.setTimeout(() => {
      try {
        const end = input.value.length;
        input.setSelectionRange(end, end);
      } catch { /* ignore */ }
    }, 0);
  }

  function toggleReferenceF4() {
    const input = document.querySelector<HTMLInputElement>('[data-sheet-formula-input="true"]');
    if (input && document.activeElement === input) {
      const cursor = input.selectionStart ?? input.value.length;
      const res = cycleFormulaReference(input.value, cursor);
      if (!res.changed) {
        setStatus("F4: no cell references in formula");
        return;
      }
      input.value = res.value;
      setCellInput(res.value);
      window.setTimeout(() => {
        try { input.setSelectionRange(res.cursor, res.cursor); } catch { /* ignore */ }
      }, 0);
      setStatus(`F4: ${res.value}`);
      return;
    }
    const formula = committedFormula || (cellInput.trim().startsWith("=") ? cellInput.trim() : "");
    if (!formula) {
      setStatus("F4: edit a formula containing a cell reference first");
      return;
    }
    const res = cycleFormulaReference(formula, formula.length);
    if (!res.changed) {
      setStatus("F4: no cell references in formula");
      return;
    }
    setCellInput(res.value);
    window.setTimeout(() => {
      const el = document.querySelector<HTMLInputElement>('[data-sheet-formula-input="true"]');
      if (el) {
        setCellInput(res.value);
        el.focus();
        try { el.setSelectionRange(res.cursor, res.cursor); } catch { /* ignore */ }
      }
    }, 0);
    setStatus(`F4: ${res.value}`);
  }

  function focusNameBox() {
    const el = document.querySelector<HTMLInputElement>('[data-sheet-name-box="true"]');
    if (el) {
      setNameBoxOpen(true);
      el.focus();
      el.select();
    }
  }

  function openFindPanel(replace: boolean) {
    setShowFindReplace(true);
    setActiveTab("Home");
    window.setTimeout(() => {
      const sel = replace ? 'input[placeholder="Replace with..."]' : 'input[placeholder="Find..."]';
      const el = document.querySelector<HTMLInputElement>(sel);
      if (el) { el.focus(); el.select(); }
    }, 0);
  }

  function openFormatCells() {
    if (appMode === "workbook" && activeSheet.loaded === false) return;
    if (activeSheet.protected) {
      setStatus("Sheet is protected — unprotect to format cells");
      return;
    }
    const key = `${activeCellPos.row}_${activeCellPos.col}`;
    const existing = activeSheet.styles[key] || {};
    setFormatDraft({ ...existing });
    setCustomFormatInput(existing.numFmt && !isBuiltInNumberFormat(existing.numFmt) ? existing.numFmt : "");
    setFormatCategory("number");
    setShowFormatCells(true);
  }

  function applyFormatDraft() {
    updateActiveCellStyle({ ...formatDraft });
    setShowFormatCells(false);
    setStatus(selectionRange ? `Formatted ${refFromRect(selectionRange)}` : `Formatted ${activeCellRef}`);
  }

  function switchSheet(delta: number) {
    const list = sheetsRef.current;
    if (list.length <= 1) {
      setStatus("Workbook has only one sheet");
      return;
    }
    const current = activeSheetIdxRef.current;
    const idx = ((current + delta) % list.length + list.length) % list.length;
    if (appMode === "workbook") {
      selectSheet(idx);
      const target = list[idx];
      if (target?.loaded !== false) {
        const norm = normalizeResult(target.data);
        setDatasetInfo({ columns: norm.columns, rowCount: norm.totalRows, rawText: null });
      } else {
        setDatasetInfo({ columns: [], rowCount: null, rawText: null });
      }
    } else {
      setActiveSheetIdx(idx);
      activeSheetIdxRef.current = idx;
      setFormulaResult(null);
      if (datasetInfo) void runPage(list[idx].offset, limit, list[idx].sql, list[idx].sort);
    }
  }

  function addNewSheet() {
    const list = sheetsRef.current;
    let nextName = `Sheet${list.length + 1}`;
    let n = list.length + 1;
    while (list.some((s) => s.name === nextName)) { n++; nextName = `Sheet${n}`; }
    const nextIdx = list.length;
    const blank = makeBlankWorkbook();
    const newSheet: SheetState = {
      name: nextName,
      sql: SQL_PRESETS[0].sql,
      sort: null,
      offset: 0,
      edits: {},
      spillSources: {},
      styles: {},
      formulas: {},
      colWidths: {},
      rowHeights: {},
      hiddenCols: [],
      hiddenRows: [],
      validations: {},
      notes: {},
      cfRules: [],
      merges: [],
      freezeCols: 0,
      freezeRows: 0,
      rowAligned: true,
      loaded: true,
      data: { columns: blank.columns, rows: blank.rows, total_rows: blank.rows.length, elapsed_ms: 0 },
    };
    pushHistory();
    const next = [...list, newSheet];
    sheetsRef.current = next;
    setSheets(next);
    setActiveSheetIdx(nextIdx);
    activeSheetIdxRef.current = nextIdx;
    setDatasetInfo({ columns: blank.columns, rowCount: blank.rows.length, rawText: null });
    setActiveCellPos({ row: 0, col: 0 });
    setActiveCellRef("A1");
    setActiveCellPreview("");
    setCellInput("");
    setFormulaResult(null);
    setAnchorCell({ row: 0, col: 0 });
    setSelectionRange(null);
    setWorkbookDirty(true);
    setStatus(`Added sheet "${nextName}"`);
  }

  shortcutHandlerRef.current = (e: globalThis.KeyboardEvent) => {
    const target = e.target as HTMLElement | null;
    const tag = (target?.tagName || "").toLowerCase();
    const typing = tag === "input" || tag === "textarea" || tag === "select" || !!target?.isContentEditable;
    const onButton = tag === "button" || target?.getAttribute?.("role") === "button";
    const formulaInput = tag === "input" && target?.getAttribute?.("data-sheet-formula-input") === "true";
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key;
    const code = e.code;
    const lower = key.toLowerCase();
    const shift = e.shiftKey;

    // Modal dialogs own the keyboard while open.
    if (showFormatCells) {
      if (key === "Escape") { e.preventDefault(); setShowFormatCells(false); }
      return;
    }
    if (printPreviewOpen) {
      if (key === "Escape") { e.preventDefault(); setPrintPreviewOpen(false); }
      return;
    }
    if (showNameManager || showCfManager) {
      if (key === "Escape") {
        e.preventDefault();
        setShowNameManager(false);
        setShowCfManager(false);
      }
      return;
    }

    if (typing) {
      if (formulaInput) {
        const pristine = (target as HTMLInputElement).value === committedCellInput;
        if (mod && (lower === "z" || lower === "y") && pristine) {
          e.preventDefault();
          if (lower === "y" || shift) handleRedo(); else handleUndo();
          return;
        }
        if (mod && key === "Enter") {
          e.preventDefault();
          skipFormulaEnterRef.current = true;
          fillSelectionFromInput();
          (target as HTMLElement)?.blur();
          return;
        }
        if (key === "F4") {
          e.preventDefault();
          toggleReferenceF4();
          return;
        }
        if (mod && ["s", "o", "n", "p"].includes(lower)) {
          // Allow core file shortcuts to pass through below.
        } else {
          return;
        }
      } else {
        return;
      }
    }

    // Buttons keep native Enter/Space/Tab/arrow behavior; Ctrl shortcuts still work.
    if (onButton && !mod && !e.altKey && !key.startsWith("F")) return;

    if (key === "Escape") {
      e.preventDefault();
      setContextMenu(null);
      setSelectionRange(null);
      setSelectionKind("cells");
      setCtrlAArmed(null);
      setAnchorCell(null);
      if (formatPainter) setFormatPainter(null);
      if (endModeRef.current) {
        endModeRef.current = false;
        if (endModeTimerRef.current) { window.clearTimeout(endModeTimerRef.current); endModeTimerRef.current = null; }
        setStatus("End mode cancelled");
      }
      return;
    }

    if (e.altKey && !mod) {
      if (key === "=") {
        e.preventDefault();
        autoSum();
        return;
      }
      if (key === "PageDown") {
        e.preventDefault();
        const visibleCols = Math.max(1, Math.floor((gridWrapRef.current?.clientWidth || 700) / 110));
        moveActiveCellBy(0, visibleCols, shift);
        return;
      }
      if (key === "PageUp") {
        e.preventDefault();
        const visibleCols = Math.max(1, Math.floor((gridWrapRef.current?.clientWidth || 700) / 110));
        moveActiveCellBy(0, -visibleCols, shift);
        return;
      }
      return;
    }

    if (mod && !e.altKey) {
      // Ctrl+Shift+Left/Right with no modifiers? handled below; first shared navigation chords.
      if (key === "ArrowUp" || key === "ArrowDown" || key === "ArrowLeft" || key === "ArrowRight") {
        e.preventDefault();
        const dr = key === "ArrowDown" ? 1 : key === "ArrowUp" ? -1 : 0;
        const dc = key === "ArrowRight" ? 1 : key === "ArrowLeft" ? -1 : 0;
        jumpEdge(dr, dc, shift);
        return;
      }
      if (key === "Home") { e.preventDefault(); selectCell(0, 0, shift); return; }
      if (key === "End") { e.preventDefault(); const last = lastUsedCell(); selectCell(last.row, last.col, shift); return; }
      if (key === " " || code === "Space") { e.preventDefault(); selectCurrentColumn(); return; }
      if (lower === "a") { e.preventDefault(); selectCurrentRegionOrAll(); return; }

      if (shift) {
        if (code === "Digit1" || key === "!") { e.preventDefault(); updateActiveCellStyle({ numFmt: "comma", decimals: 2 }); return; }
        if (code === "Digit2" || key === "@") { e.preventDefault(); updateActiveCellStyle({ numFmt: "time", decimals: undefined }); return; }
        if (code === "Digit3" || key === "#") { e.preventDefault(); updateActiveCellStyle({ numFmt: "date", decimals: undefined }); return; }
        if (code === "Digit4" || key === "$") { e.preventDefault(); updateActiveCellStyle({ numFmt: "currency", decimals: 2 }); return; }
        if (code === "Digit5" || key === "%") { e.preventDefault(); updateActiveCellStyle({ numFmt: "percent", decimals: 1 }); return; }
        if (code === "Digit6" || key === "^") { e.preventDefault(); updateActiveCellStyle({ numFmt: "scientific", decimals: 2 }); return; }
        if (code === "Digit7" || key === "&") { e.preventDefault(); updateActiveCellStyle({ border: true }); setStatus("Applied outline border"); return; }
        if (code === "Minus" || key === "_") { e.preventDefault(); updateActiveCellStyle({ border: false }); setStatus("Removed borders"); return; }
        if (code === "Equal" || key === "+") { e.preventDefault(); insertRow(activeCellPos.row); return; }
        if (code === "Backquote" || key === "~") { e.preventDefault(); updateActiveCellStyle({ numFmt: "general", decimals: undefined }); setStatus("Applied General format"); return; }
        if (code === "Semicolon" || key === ":") { e.preventDefault(); insertDateOrTime("time"); return; }
        if (lower === "s") { e.preventDefault(); if (appMode === "workbook") void onSaveWorkbook(true); return; }
        if (lower === "z") { e.preventDefault(); handleRedo(); return; }
        if (lower === "v") { e.preventDefault(); void pasteValuesOnly(); return; }
        if (code === "Digit9") { e.preventDefault(); unhideRows(); return; }
        if (code === "Digit0") { e.preventDefault(); unhideColumns(); return; }
        if (key === "PageDown") { e.preventDefault(); switchSheet(1); return; }
        if (key === "PageUp") { e.preventDefault(); switchSheet(-1); return; }
        return;
      }

      if (code === "Backquote" || key === "`") {
        e.preventDefault();
        setShowFormulas((v) => {
          const next = !v;
          setStatus(next ? "Showing formulas in cells" : "Showing calculated values");
          return next;
        });
        return;
      }
      if (code === "Semicolon" || key === ";") { e.preventDefault(); insertDateOrTime("date"); return; }
      if (code === "Digit9" || key === "9") { e.preventDefault(); hideSelectedRows(); return; }
      if (code === "Digit0" || key === "0") { e.preventDefault(); hideSelectedCols(); return; }
      if (code === "Digit1" || key === "1") { e.preventDefault(); openFormatCells(); return; }
      if (key === "PageDown") { e.preventDefault(); switchSheet(1); return; }
      if (key === "PageUp") { e.preventDefault(); switchSheet(-1); return; }
      if (lower === "s") { e.preventDefault(); if (appMode === "workbook") void onSaveWorkbook(false); return; }
      if (lower === "o") { e.preventDefault(); void onOpenSpreadsheet(); return; }
      if (lower === "n") { e.preventDefault(); void onNewWorkbook(); return; }
      if (lower === "p") { e.preventDefault(); if (appMode === "workbook") setPrintPreviewOpen(true); return; }
      if (lower === "z") { e.preventDefault(); handleUndo(); return; }
      if (lower === "y") { e.preventDefault(); handleRedo(); return; }
      if (lower === "b") { e.preventDefault(); updateActiveCellStyle({ bold: !activeCellStyle.bold }); return; }
      if (lower === "i") { e.preventDefault(); updateActiveCellStyle({ italic: !activeCellStyle.italic }); return; }
      if (lower === "u") { e.preventDefault(); updateActiveCellStyle({ underline: !activeCellStyle.underline }); return; }
      if (lower === "f") { e.preventDefault(); openFindPanel(false); return; }
      if (lower === "h") { e.preventDefault(); openFindPanel(true); return; }
      if (lower === "g") { e.preventDefault(); focusNameBox(); return; }
      if (lower === "k") { e.preventDefault(); insertHyperlink(); return; }
      if (lower === "d") { e.preventDefault(); fillDown(); return; }
      if (lower === "r") { e.preventDefault(); fillRight(); return; }
      if (lower === "c") {
        const selText = window.getSelection?.()?.toString();
        if (!selText) { e.preventDefault(); void copyActiveCell(); }
        return;
      }
      if (lower === "x") {
        const selText = window.getSelection?.()?.toString();
        if (!selText) { e.preventDefault(); void copyActiveCell(true); }
        return;
      }
      if (lower === "v") { e.preventDefault(); void pasteActiveCell(); return; }
      if (key === "Enter") { e.preventDefault(); fillSelectionFromInput(); return; }
      if (code === "Minus" || key === "-") { e.preventDefault(); deleteRow(activeCellPos.row); return; }
      if (code === "Equal" || key === "=") { e.preventDefault(); insertRow(activeCellPos.row); return; }
      return;
    }

    // Non-modifier shortcuts (cell navigation, editing, F-keys)
    if (key === "F2") { e.preventDefault(); focusFormulaBar(); return; }
    if (key === "F4") { e.preventDefault(); toggleReferenceF4(); return; }
    if (key === "F5") { e.preventDefault(); focusNameBox(); return; }
    if (key === "F9") { e.preventDefault(); recalculateNow(); return; }
    if (key === "F11") {
      e.preventDefault();
      if (shift) addNewSheet();
      else setShowChart((v) => !v);
      return;
    }
    if (key === "F12") {
      e.preventDefault();
      if (appMode === "workbook") void onSaveWorkbook(true);
      return;
    }
    if (key === "Delete" || key === "Backspace") {
      e.preventDefault();
      clearActiveCell();
      return;
    }
    if (key === "ArrowUp" || key === "ArrowDown" || key === "ArrowLeft" || key === "ArrowRight") {
      e.preventDefault();
      const dr = key === "ArrowDown" ? 1 : key === "ArrowUp" ? -1 : 0;
      const dc = key === "ArrowRight" ? 1 : key === "ArrowLeft" ? -1 : 0;
      if (endModeRef.current) {
        endModeRef.current = false;
        if (endModeTimerRef.current) { window.clearTimeout(endModeTimerRef.current); endModeTimerRef.current = null; }
        jumpEdge(dr, dc, shift);
        return;
      }
      moveActiveCellBy(dr, dc, shift);
      return;
    }
    if (key === "Home") {
      e.preventDefault();
      selectCell(activeCellPos.row, 0, shift);
      return;
    }
    if (key === "End") {
      e.preventDefault();
      if (endModeRef.current) {
        endModeRef.current = false;
        if (endModeTimerRef.current) { window.clearTimeout(endModeTimerRef.current); endModeTimerRef.current = null; }
        const last = lastUsedCell();
        selectCell(last.row, last.col, shift);
        return;
      }
      endModeRef.current = true;
      if (endModeTimerRef.current) window.clearTimeout(endModeTimerRef.current);
      endModeTimerRef.current = window.setTimeout(() => {
        endModeRef.current = false;
        endModeTimerRef.current = null;
      }, 5000);
      setStatus("End mode — press an arrow key to jump, or press End again for the last cell");
      return;
    }
    if (key === "Tab") {
      e.preventDefault();
      const maxRow = Math.max(0, rows.length - 1);
      const maxCol = Math.max(0, columns.length - 1);
      if (shift) {
        if (activeCellPos.col > 0) moveActiveCellBy(0, -1, false);
        else selectCell(Math.max(0, activeCellPos.row - 1), activeCellPos.row > 0 ? maxCol : 0, false);
      } else if (activeCellPos.col < maxCol) {
        moveActiveCellBy(0, 1, false);
      } else {
        selectCell(Math.min(maxRow, activeCellPos.row + 1), 0, false);
      }
      return;
    }
    if (key === "Enter") {
      e.preventDefault();
      moveActiveCellBy(shift ? -1 : 1, 0, false);
      return;
    }
    if (key === "PageDown" || key === "PageUp") {
      e.preventDefault();
      const visibleRows = Math.max(1, Math.floor(((gridWrapRef.current?.clientHeight || 420) - 30) / 24));
      moveActiveCellBy(key === "PageDown" ? visibleRows : -visibleRows, 0, shift);
      return;
    }
    if (key === " " && shift) {
      e.preventDefault();
      selectCurrentRow();
      return;
    }
    if (appMode === "workbook" && key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      startTypingInCell(key);
      return;
    }
  };

  useEffect(() => {
    function onKeyDown(e: globalThis.KeyboardEvent) {
      shortcutHandlerRef.current(e);
    }
    window.addEventListener("keydown", onKeyDown, true);
    return () => window.removeEventListener("keydown", onKeyDown, true);
  }, []);
  return (
    <div className="app-shell" onClick={() => { setContextMenu(null); setNameBoxOpen(false); setOpenRibbonMenu(null); setSheetTabMenu(null); }} style={{ position: "relative", display: "flex", flexDirection: "column", height: "100vh", width: "100vw", overflow: "hidden", fontFamily: '"Segoe UI", "Segoe UI Variable", system-ui, sans-serif', backgroundColor: "#f3f2f1", color: "#201f1e" }}>
      <div className="app-topbar" style={{ height: 40, background: `linear-gradient(180deg, ${t.accent} 0%, ${t.accentDark} 100%)`, color: "#fff", display: "flex", alignItems: "center", padding: "0 12px", gap: 8, fontSize: 13, flexShrink: 0, boxShadow: "0 1px 2px rgba(0,0,0,0.12)" }}>
        <div className="app-logo" style={{ width: 22, height: 22, borderRadius: 4, background: "rgba(255,255,255,0.18)", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 12 }}>S</div>
        <div style={{ display: "flex", alignItems: "center", gap: 2, marginRight: 4, paddingRight: 8, borderRight: "1px solid rgba(255,255,255,0.25)" }}>
          <button type="button" aria-label="Save (Ctrl+S)" title="Save (Ctrl+S)" onClick={() => void onSaveWorkbook(false)} disabled={busy || appMode !== "workbook"} style={{ background: "transparent", color: "#fff", border: "none", borderRadius: 3, padding: "4px 6px", fontSize: 12, cursor: "pointer", opacity: appMode === "workbook" ? 1 : 0.5, display: "inline-flex", alignItems: "center" }}><Icon name="save" size={15} /></button>
          <button type="button" aria-label="Undo (Ctrl+Z)" title="Undo (Ctrl+Z)" onClick={handleUndo} disabled={history.length === 0} style={{ background: "transparent", color: "#fff", border: "none", borderRadius: 3, padding: "4px 6px", fontSize: 12, cursor: "pointer", opacity: history.length === 0 ? 0.5 : 1, display: "inline-flex", alignItems: "center" }}><Icon name="undo" size={15} /></button>
          <button type="button" aria-label="Redo (Ctrl+Y)" title="Redo (Ctrl+Y)" onClick={handleRedo} disabled={future.length === 0} style={{ background: "transparent", color: "#fff", border: "none", borderRadius: 3, padding: "4px 6px", fontSize: 12, cursor: "pointer", opacity: future.length === 0 ? 0.5 : 1, display: "inline-flex", alignItems: "center" }}><Icon name="redo" size={15} /></button>
        </div>
        <strong className="app-brand" style={{ fontWeight: 600, letterSpacing: 0.2, whiteSpace: "nowrap" }}>Sheet Desktop</strong>
        <span className="app-brand-sep" style={{ opacity: 0.35 }}>|</span>
        <span className="app-file-title" style={{ fontSize: 12, opacity: 0.95, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", minWidth: 0 }} title={appMode === "workbook" ? (workbookPath || "Untitled workbook") : filePath}>
          {fileName}{workbookDirty ? " *" : ""}
          <span style={{ opacity: 0.8, marginLeft: 6 }}>{appMode === "workbook" ? "Workbook" : datasetInfo?.rowCount != null ? `${datasetInfo.rowCount.toLocaleString()} rows` : "Dataset"}</span>
        </span>
        <div className="app-topbar-actions" style={{ marginLeft: "auto", display: "flex", gap: 8, alignItems: "center", flexShrink: 0 }}>
          <button type="button" onClick={() => void onPickAndOpen()} disabled={busy} style={{ background: "rgba(255,255,255,0.12)", color: "#fff", border: "1px solid rgba(255,255,255,0.28)", borderRadius: 2, padding: "4px 10px", fontSize: 12, cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 6 }}><Icon name="folder-open" size={14} /><span>Open</span></button>
          <button type="button" onClick={() => void onExport()} disabled={busy} style={{ background: "rgba(255,255,255,0.12)", color: "#fff", border: "1px solid rgba(255,255,255,0.28)", borderRadius: 2, padding: "4px 10px", fontSize: 12, cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 6 }}><Icon name="export" size={14} /><span>Export</span></button>
          <button type="button" onClick={() => setCopilotOpen((v) => !v)} style={{ background: copilotOpen ? "#ffffff" : "rgba(0,0,0,0.12)", color: copilotOpen ? t.accent : "#fff", border: "1px solid rgba(255,255,255,0.35)", borderRadius: 2, padding: "4px 12px", fontSize: 12, fontWeight: 600, cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 6 }}>
            <Icon name={copilotOpen ? "close" : "sparkles"} size={14} />
            <span>{copilotOpen ? "Hide Copilot" : "Copilot"}</span>
          </button>
        </div>
      </div>

      <div className="ribbon-tabs" role="tablist" style={ribbonVars}>
        {RIBBON_TABS.map(({ tab, icon }) => (
          <button
            key={tab}
            type="button"
            role="tab"
            aria-selected={activeTab === tab}
            className={`ribbon-tab-btn${tab === "File" ? " ribbon-tab-file" : ""}${activeTab === tab ? " is-active" : ""}`}
            onClick={() => setActiveTab(tab)}
          >
            <Icon name={icon} size={14} />
            <span>{tab}</span>
          </button>
        ))}
      </div>

      {(busy || gridLoading || chatBusy) && (
        <div style={{ height: 3, background: "#e6f2ea", overflow: "hidden", flexShrink: 0, position: "relative" }}>
          <div style={{ position: "absolute", inset: 0, width: "35%", background: `linear-gradient(90deg, transparent, ${t.accent}, transparent)`, animation: "sheet-loading 1s ease-in-out infinite" }} />
        </div>
      )}

      {activeTab === "File" && (() => {
        const navPrimary: Array<{ id: typeof fileSection | "save" | "save-as" | "pdf" | "print" | "close"; label: string; icon: IconName; disabled?: boolean; indent?: boolean; onClick: () => void }> = [
          { id: "home", label: "Home", icon: "home", onClick: () => setFileSection("home") },
          { id: "new", label: "New", icon: "file-plus", onClick: () => setFileSection("new") },
          { id: "open", label: "Open", icon: "folder-open", onClick: () => setFileSection("open") },
          { id: "info", label: "Info", icon: "info", onClick: () => { setFileSection("info"); void refreshCurrentFileInfo(); } },
          { id: "save", label: "Save", icon: "save", disabled: appMode !== "workbook", onClick: () => { void onSaveWorkbook(false); } },
          { id: "save-as", label: "Save As", icon: "save-as", onClick: () => { void onSaveWorkbook(true); } },
          { id: "pdf", label: "Save as PDF", icon: "pdf", indent: true, onClick: () => { void onExportPdf(); } },
          { id: "print", label: "Print", icon: "print", onClick: () => { setActiveTab("Home"); setPrintPreviewOpen(true); } },
          { id: "share", label: "Share", icon: "share", onClick: () => setFileSection("share") },
          { id: "export", label: "Export", icon: "export", onClick: () => setFileSection("export") },
          { id: "close", label: "Close", icon: "close", onClick: () => { if (confirmDiscardChanges()) { void onNewWorkbook(); setActiveTab("Home"); } } },
        ];
        const listSource = fileListTab === "favorites"
          ? filterFavoriteFiles(recentFiles, fileSearchQuery)
          : fileListTab === "shared"
            ? []
            : filterRecentFiles(recentFiles, fileSearchQuery);
        const renderThumb = (id: string, accentColor: string, title: string, desc: string, onClick: () => void) => (
          <button
            key={id}
            type="button"
            className="file-template-card"
            onClick={onClick}
            title={desc}
          >
            <div className="file-template-thumb" style={{ borderTopColor: accentColor }}>
              <div className="file-template-thumb-head" style={{ background: accentColor }} />
              <div className="file-template-thumb-grid">
                <span /><span /><span />
                <span /><span /><span />
                <span /><span /><span />
              </div>
            </div>
            <span className="file-template-label">{title}</span>
          </button>
        );
        const templateAccent = (idx: number) => ["#107c41", "#185abd", "#3b5b6e", "#038387", "#ca5010", "#8764b8", "#c50f1f"][idx % 7];
        const parentFolder = (fullPath: string) => {
          const parts = fullPath.split(/[/\\]/);
          if (parts.length <= 1) return "Local file";
          return parts.slice(0, -1).slice(-2).join(" › ");
        };
        const totalFormulas = sheets.reduce((sum, sh) => sum + Object.keys(sh.formulas || {}).length, 0);
        const totalNotes = sheets.reduce((sum, sh) => sum + Object.keys(sh.notes || {}).length, 0);
        const totalCharts = sheets.reduce((sum, sh) => sum + (sh.charts?.length || 0), 0);
        return (
          <div className="file-backstage" style={{ position: "absolute", inset: "40px 0 0 0", zIndex: 50, display: "flex", background: "#f5f5f5" }}>
            <div className="file-nav" style={{ width: 204, background: "#f3f2f1", borderRight: `1px solid ${BORDER}`, color: "#201f1e", display: "flex", flexDirection: "column", padding: "12px 0", flexShrink: 0 }}>
              <button type="button" className="file-nav-back" aria-label="Back" title="Back to workbook" onClick={() => setActiveTab("Home")}>
                <Icon name="arrow-left" size={16} />
              </button>
              <div className="file-nav-list">
                {navPrimary.map((item) => {
                  const isActive = item.id === fileSection;
                  return (
                    <div key={item.id}>
                      {item.id === "info" && <div className="file-nav-sep" />}
                      <button
                        type="button"
                        disabled={busy || item.disabled}
                        className={`file-nav-item${isActive ? " is-active" : ""}${item.indent ? " is-indented" : ""}`}
                        style={isActive ? { color: t.accentText, borderLeftColor: t.accent } : undefined}
                        onClick={item.onClick}
                      >
                        <Icon name={item.icon} size={item.indent ? 14 : 16} />
                        <span>{item.label}</span>
                      </button>
                    </div>
                  );
                })}
              </div>
              <div className="file-nav-bottom">
                <div className="file-nav-sep" />
                <button
                  type="button"
                  className={`file-nav-item${fileSection === "account" ? " is-active" : ""}`}
                  style={fileSection === "account" ? { color: t.accentText, borderLeftColor: t.accent } : undefined}
                  onClick={() => setFileSection("account")}
                >
                  <Icon name="account" size={16} />
                  <span>Account</span>
                </button>
                <button
                  type="button"
                  className={`file-nav-item${fileSection === "options" ? " is-active" : ""}`}
                  style={fileSection === "options" ? { color: t.accentText, borderLeftColor: t.accent } : undefined}
                  onClick={() => setFileSection("options")}
                >
                  <Icon name="options" size={16} />
                  <span>Options</span>
                </button>
              </div>
            </div>

            <div className="file-content" style={{ flex: 1, padding: "24px 36px", overflow: "auto", background: "#ffffff" }}>
              {fileSection === "home" && (
                <div className="file-home-view">
                  <div className="file-home-header">
                    <h2 className="file-greeting">{greetingForDate(new Date(), userProfile.displayName)}</h2>
                    <button
                      type="button"
                      className="file-avatar-btn"
                      title={userProfile.displayName ? `Account: ${userProfile.displayName}` : "Set local display name"}
                      style={{ background: t.accent }}
                      onClick={() => setFileSection("account")}
                    >
                      {profileInitials(userProfile.displayName)}
                    </button>
                  </div>

                  <div className="file-section-bar">
                    <span className="file-section-title">New</span>
                    <button type="button" className="file-link-btn" style={{ color: t.accentText }} onClick={() => setFileSection("new")}>
                      More templates →
                    </button>
                  </div>
                  <div className="file-template-strip">
                    {renderThumb("blank", t.accent, "Blank workbook", "Create a new empty workbook", () => { void onNewWorkbook(); setActiveTab("Home"); })}
                    {LOCAL_TEMPLATES.filter((tpl) => tpl.id !== "blank").slice(0, 7).map((tpl, idx) =>
                      renderThumb(tpl.id, templateAccent(idx), tpl.name, tpl.description, () => applyLocalTemplate(tpl.id)),
                    )}
                  </div>

                  <div className="file-list-toolbar">
                    <div className="file-pill-tabs" role="tablist">
                      <button type="button" role="tab" aria-selected={fileListTab === "recent"} className={`file-pill-tab${fileListTab === "recent" ? " is-active" : ""}`} style={fileListTab === "recent" ? { background: t.accent, borderColor: t.accent, color: "#fff" } : undefined} onClick={() => setFileListTab("recent")}>Recent</button>
                      <button type="button" role="tab" aria-selected={fileListTab === "favorites"} className={`file-pill-tab${fileListTab === "favorites" ? " is-active" : ""}`} style={fileListTab === "favorites" ? { background: t.accent, borderColor: t.accent, color: "#fff" } : undefined} onClick={() => setFileListTab("favorites")}>Favorites</button>
                      <button type="button" role="tab" aria-selected={fileListTab === "shared"} className={`file-pill-tab${fileListTab === "shared" ? " is-active" : ""}`} style={fileListTab === "shared" ? { background: t.accent, borderColor: t.accent, color: "#fff" } : undefined} onClick={() => setFileListTab("shared")}>Shared with Me</button>
                    </div>
                    <div className="file-search-box">
                      <Icon name="search" size={14} style={{ color: "#605e5c" }} />
                      <input type="text" value={fileSearchQuery} onChange={(e) => setFileSearchQuery(e.target.value)} placeholder="Search for a file" aria-label="Search for a file" />
                    </div>
                  </div>

                  <div className="file-list-table">
                    <div className="file-list-head">
                      <span>Name</span>
                      <span>Date modified</span>
                    </div>
                    {fileListTab === "shared" ? (
                      <div className="file-list-empty">Sheet Desktop is local-first — cloud shared files (OneDrive / SharePoint) are not connected.</div>
                    ) : listSource.length === 0 ? (
                      <div className="file-list-empty">{fileListTab === "favorites" ? "No favorite files yet. Click the star next to any recent file to pin it here." : "No matching recent files."}</div>
                    ) : (
                      listSource.map((entry) => (
                        <div key={entry.path} className="file-list-row">
                          <button type="button" className="file-list-main" onClick={() => openRecentEntry(entry)} title={entry.path}>
                            <span className="file-row-icon" style={{ background: entry.kind === "dataset" ? "#e8f1fb" : t.accentSoft, color: entry.kind === "dataset" ? "#185abd" : t.accentText }}>
                              <Icon name={entry.kind === "dataset" ? "database" : "table"} size={15} />
                            </span>
                            <span className="file-row-meta">
                              <span className="file-row-name">{fileNameFromPath(entry.path)}</span>
                              <span className="file-row-path">{parentFolder(entry.path)}</span>
                            </span>
                          </button>
                          <div className="file-list-right">
                            <button
                              type="button"
                              className={`file-star-btn${entry.favorite ? " is-fav" : ""}`}
                              title={entry.favorite ? "Remove from Favorites" : "Add to Favorites"}
                              aria-label={entry.favorite ? "Remove from Favorites" : "Add to Favorites"}
                              onClick={() => updateRecentFiles(toggleFavoriteRecentFile(recentFiles, entry.path))}
                            >
                              <Icon name="star" size={14} filled={!!entry.favorite} />
                            </button>
                            <button
                              type="button"
                              className="file-star-btn"
                              title="Remove from Recent"
                              aria-label="Remove from Recent"
                              onClick={() => updateRecentFiles(removeRecentFile(recentFiles, entry.path))}
                            >
                              <Icon name="close" size={12} />
                            </button>
                            <span className="file-row-date">{formatRecentFileOpened(entry)}</span>
                          </div>
                        </div>
                      ))
                    )}
                  </div>

                  <div className="file-home-footer">
                    <button type="button" className="file-link-btn" style={{ color: t.accentText, textDecoration: "underline" }} onClick={() => void checkAndRecoverDraft(true)}>
                      <Icon name="recover" size={14} />
                      <span>Recover unsaved workbooks</span>
                    </button>
                    <button type="button" className="file-link-btn" style={{ color: t.accentText }} onClick={() => setFileSection("open")}>
                      More workbooks →
                    </button>
                  </div>
                </div>
              )}

              {fileSection === "new" && (
                <div className="file-subview">
                  <h2>New</h2>
                  <p className="file-subview-desc">Start from a blank workbook or choose a local template.</p>
                  <div className="file-template-grid">
                    {renderThumb("blank-full", t.accent, "Blank workbook", "Create a new empty workbook", () => { void onNewWorkbook(); setActiveTab("Home"); })}
                    {LOCAL_TEMPLATES.filter((tpl) => tpl.id !== "blank").map((tpl, idx) =>
                      renderThumb(`grid-${tpl.id}`, templateAccent(idx), tpl.name, tpl.description, () => applyLocalTemplate(tpl.id)),
                    )}
                  </div>
                </div>
              )}

              {fileSection === "open" && (
                <div className="file-subview">
                  <h2>Open</h2>
                  <p className="file-subview-desc">Open a workbook (CSV, XLSX, XLSM, XLS, ODS) or SQL dataset (Parquet, Arrow, JSON, CSV).</p>
                  <div className="file-card" style={{ maxWidth: 640 }}>
                    <div className="file-card-title">Open by path</div>
                    <input type="text" value={filePath} onChange={(e) => setFilePath(e.target.value)} className="file-text-input" placeholder="/path/to/file.xlsx / .xlsm / .csv / .parquet" />
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }} onClick={() => { void onOpenExistingPath(); setActiveTab("Home"); }} disabled={busy}><Icon name="folder-open" size={14} /><span>Open Path</span></button>
                      <button type="button" style={ribbonBtnStyle} onClick={() => { void onPickAndOpen(); setActiveTab("Home"); }} disabled={busy}><Icon name="search" size={14} /><span>Browse Computer…</span></button>
                      <button type="button" style={ribbonBtnStyle} onClick={() => { void onOpenSpreadsheet(); setActiveTab("Home"); }} disabled={busy}><Icon name="table" size={14} /><span>Open Spreadsheet…</span></button>
                    </div>
                  </div>
                  <div className="file-card" style={{ maxWidth: 760 }}>
                    <div className="file-card-title">Recent &amp; Favorites</div>
                    {recentFiles.length === 0 ? (
                      <div style={{ fontSize: 12, color: "#666" }}>No recent files yet.</div>
                    ) : recentFiles.map((entry) => (
                      <div key={entry.path} className="file-list-row">
                        <button type="button" className="file-list-main" onClick={() => openRecentEntry(entry)}>
                          <span className="file-row-icon" style={{ background: entry.kind === "dataset" ? "#e8f1fb" : t.accentSoft, color: entry.kind === "dataset" ? "#185abd" : t.accentText }}>
                            <Icon name={entry.kind === "dataset" ? "database" : "table"} size={14} />
                          </span>
                          <span className="file-row-meta">
                            <span className="file-row-name">{fileNameFromPath(entry.path)}</span>
                            <span className="file-row-path">{entry.path}</span>
                          </span>
                        </button>
                        <div className="file-list-right">
                          <button type="button" className={`file-star-btn${entry.favorite ? " is-fav" : ""}`} onClick={() => updateRecentFiles(toggleFavoriteRecentFile(recentFiles, entry.path))}>
                            <Icon name="star" size={14} filled={!!entry.favorite} />
                          </button>
                          <span className="file-row-date">{formatRecentFileOpened(entry)}</span>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {fileSection === "info" && (
                <div className="file-subview">
                  <h2>Info</h2>
                  <p className="file-subview-desc">Workbook properties, protection, sensitivity label, and crash recovery.</p>
                  <div className="file-info-grid">
                    <div className="file-card">
                      <div className="file-card-title">Properties</div>
                      <div className="file-kv-list">
                        <div><span>Mode</span><strong>{appMode === "workbook" ? "Workbook" : "SQL Dataset"}</strong></div>
                        <div><span>File</span><strong style={{ wordBreak: "break-all" }}>{(appMode === "workbook" ? workbookPath : filePath) || "Untitled (unsaved)"}</strong></div>
                        <div><span>Status</span><strong>{workbookDirty ? "Unsaved changes" : "Saved"}</strong></div>
                        <div><span>Size</span><strong>{formatFileSize(currentFileMeta?.sizeBytes)}</strong></div>
                        <div><span>Modified</span><strong>{formatFullTimestamp(currentFileMeta?.modifiedMs)}</strong></div>
                        <div><span>Sheets</span><strong>{sheets.length}</strong></div>
                        <div><span>Formulas</span><strong>{totalFormulas}</strong></div>
                        <div><span>Named Ranges</span><strong>{namedRanges.length}</strong></div>
                        <div><span>Notes / Charts</span><strong>{totalNotes} / {totalCharts}</strong></div>
                      </div>
                      <button type="button" style={{ ...ribbonBtnStyle, marginTop: 10 }} onClick={() => void refreshCurrentFileInfo()}>
                        <Icon name="refresh" size={13} /><span>Refresh File Info</span>
                      </button>
                    </div>
                    <div className="file-card">
                      <div className="file-card-title">Protect &amp; Sensitivity</div>
                      <button type="button" style={ribbonBtnStyle} onClick={toggleSheetProtection}>
                        <Icon name={activeSheet.protected ? "unlock" : "lock"} size={14} />
                        <span>{activeSheet.protected ? "Unprotect Active Sheet" : "Protect Active Sheet"}</span>
                      </button>
                      <label className="sheet-dialog-field" style={{ marginTop: 12 }}>
                        <span>Sensitivity label (local)</span>
                        <select
                          value={sensitivityState.level}
                          onChange={(e) => {
                            const next: SensitivityState = { ...sensitivityState, level: e.target.value as SensitivityState["level"] };
                            setSensitivityState(next);
                            try { localStorage.setItem(SENSITIVITY_STORAGE_KEY, serializeSensitivity(next)); } catch {}
                            setStatus(`Sensitivity label set to ${next.level}`);
                          }}
                        >
                          {SENSITIVITY_LEVELS.map((lvl) => <option key={lvl} value={lvl}>{lvl}</option>)}
                        </select>
                      </label>
                      <div className="file-card-title" style={{ marginTop: 16 }}>Version Recovery</div>
                      <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                        <button type="button" style={ribbonBtnStyle} onClick={() => void saveRecoveryDraftNow()}><Icon name="save" size={13} /><span>Save Draft</span></button>
                        <button type="button" style={ribbonBtnStyle} onClick={() => void checkAndRecoverDraft(true)}><Icon name="recover" size={13} /><span>Recover Draft</span></button>
                        <button type="button" style={ribbonBtnStyle} onClick={() => void clearRecoveryDraftNow()}><Icon name="delete" size={13} /><span>Clear Draft</span></button>
                      </div>
                      {recoveryInfo && (
                        <div style={{ fontSize: 11, color: "#605e5c", marginTop: 6 }}>
                          Last draft: {formatRecoveryTime(recoveryInfo.savedAt)} · {recoveryInfo.sheetCount} sheet(s)
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              )}

              {fileSection === "share" && (
                <div className="file-subview">
                  <h2>Share</h2>
                  <p className="file-subview-desc">Sheet Desktop is local-first. Share files via your local filesystem or exported copies.</p>
                  <div className="file-card" style={{ maxWidth: 520, display: "flex", flexDirection: "column", gap: 8 }}>
                    <button type="button" style={ribbonBtnStyle} onClick={() => {
                      const target = (appMode === "workbook" ? workbookPath : filePath) || "";
                      if (!target) { setStatus("Save the workbook first to copy its file path"); return; }
                      void navigator.clipboard?.writeText(target);
                      setStatus("Copied file path to clipboard");
                    }}><Icon name="copy" size={14} /><span>Copy Local File Path</span></button>
                    <button type="button" style={ribbonBtnStyle} onClick={() => void onExportPdf()}><Icon name="pdf" size={14} /><span>Create Shareable PDF Copy</span></button>
                    <button type="button" style={ribbonBtnStyle} onClick={() => void onSaveWorkbook(true)}><Icon name="save-as" size={14} /><span>Save a Separate Copy (Save As…)</span></button>
                  </div>
                </div>
              )}

              {fileSection === "export" && (
                <div className="file-subview">
                  <h2>Export</h2>
                  <p className="file-subview-desc">Export your workbook or query results to portable formats.</p>
                  <div className="file-card" style={{ maxWidth: 520, display: "flex", flexDirection: "column", gap: 8 }}>
                    <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }} onClick={() => void onExportPdf()}><Icon name="pdf" size={14} /><span>Export Active Sheet as PDF…</span></button>
                    <button type="button" style={ribbonBtnStyle} onClick={() => void onSaveWorkbook(true)}><Icon name="save-as" size={14} /><span>Save Workbook as XLSX / CSV…</span></button>
                    <button type="button" style={ribbonBtnStyle} onClick={() => void onExport()}><Icon name="database-export" size={14} /><span>Export SQL Query Result…</span></button>
                  </div>
                </div>
              )}

              {fileSection === "account" && (
                <div className="file-subview">
                  <h2>Account</h2>
                  <p className="file-subview-desc">Local profile only — no cloud account or sign-in required.</p>
                  <div className="file-card" style={{ maxWidth: 460 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 14, marginBottom: 14 }}>
                      <div className="file-avatar-lg" style={{ background: t.accent }}>{profileInitials(userProfile.displayName)}</div>
                      <div>
                        <div style={{ fontSize: 16, fontWeight: 600 }}>{userProfile.displayName || "Local User"}</div>
                        <div style={{ fontSize: 12, color: "#605e5c" }}>{greetingForDate(new Date(), userProfile.displayName)}</div>
                      </div>
                    </div>
                    <label className="sheet-dialog-field">
                      <span>Display name</span>
                      <input
                        type="text"
                        value={userProfile.displayName}
                        onChange={(e) => {
                          const next = { displayName: e.target.value };
                          setUserProfile(next);
                          saveProfile(next);
                        }}
                        placeholder="Enter your name"
                      />
                    </label>
                  </div>
                </div>
              )}

              {fileSection === "options" && (
                <div className="file-subview">
                  <h2>Options</h2>
                  <p className="file-subview-desc">Preferences are saved locally on this device.</p>
                  <div className="file-card" style={{ maxWidth: 560, display: "flex", flexDirection: "column", gap: 12 }}>
                    <label className="sheet-dialog-field">
                      <span>Color Theme</span>
                      <select value={themeName} onChange={(e) => { const next = e.target.value as ThemeName; setThemeName(next); persistAppSettingPatch({ themeName: next }); }}>
                        {(Object.keys(THEMES) as ThemeName[]).map((name) => <option key={name} value={name}>{THEMES[name].name}</option>)}
                      </select>
                    </label>
                    <label className="sheet-dialog-field">
                      <span>Default Zoom ({zoom}%)</span>
                      <input type="range" min={50} max={200} step={10} value={zoom} onChange={(e) => { const next = Number(e.target.value); setZoom(next); persistAppSettingPatch({ zoom: next }); }} />
                    </label>
                    <label className="sheet-dialog-field">
                      <span>Default Save Format</span>
                      <select value={defaultSaveFormat} onChange={(e) => { const next = e.target.value as DefaultSaveFormat; setDefaultSaveFormat(next); persistAppSettingPatch({ defaultSaveFormat: next }); }}>
                        <option value="xlsx">Excel Workbook (.xlsx)</option>
                        <option value="csv">CSV (.csv)</option>
                      </select>
                    </label>
                    <div style={{ display: "flex", flexDirection: "column", gap: 6, fontSize: 12 }}>
                      <label style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><input type="checkbox" checked={showGridlines} onChange={(e) => { setShowGridlines(e.target.checked); persistAppSettingPatch({ showGridlines: e.target.checked }); }} />Show gridlines</label>
                      <label style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><input type="checkbox" checked={showLetters} onChange={(e) => { setShowLetters(e.target.checked); persistAppSettingPatch({ showLetters: e.target.checked }); }} />Show row and column headings</label>
                      <label style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><input type="checkbox" checked={bandedRows} onChange={(e) => { setBandedRows(e.target.checked); persistAppSettingPatch({ bandedRows: e.target.checked }); }} />Show banded rows</label>
                      <label style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><input type="checkbox" checked={showFormulas} onChange={(e) => { setShowFormulas(e.target.checked); persistAppSettingPatch({ showFormulas: e.target.checked }); }} />Show formulas in cells</label>
                      <label style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><input type="checkbox" checked={autoSaveEnabled} onChange={(e) => { setAutoSaveEnabled(e.target.checked); try { localStorage.setItem(AUTOSAVE_STORAGE_KEY, serializeAutoSave(e.target.checked)); } catch {} setStatus(`AutoSave preference: ${e.target.checked ? "On" : "Off"}`); }} />AutoSave preference (local flag)</label>
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
        );
      })()}

      <div className={`ribbon-panel ribbon-tab-${activeTab.toLowerCase().replace(/\s+/g, "-")}`} style={{ display: activeTab === "File" ? "none" : "flex", ...ribbonVars }}>

        {activeTab === "Home" && (
          <>
            <RibbonGroup label="Clipboard" className="home-clipboard">
              <div className="ribbon-pair" style={{ position: "relative" }}>
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Paste (Ctrl+V)" onClick={() => void pasteActiveCell()}><Icon name="paste" size={19} /><span className="ribbon-btn-label">Paste</span></button>
                <button type="button" className="ribbon-btn" title="Paste Special options" aria-label="Paste options" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "paste" ? null : "paste")); }}><Icon name="chevron-down" size={10} /></button>
              </div>
              <button type="button" className="ribbon-btn" title="Cut (Ctrl+X)" onClick={() => void copyActiveCell(true)}><Icon name="cut" size={15} /><span className="ribbon-btn-label">Cut</span></button>
              <button type="button" className="ribbon-btn" title="Copy (Ctrl+C)" onClick={() => void copyActiveCell()}><Icon name="copy" size={15} /><span className="ribbon-btn-label">Copy</span></button>
              <button type="button" className={`ribbon-btn${formatPainter ? " is-active" : ""}`} title="Format Painter" onClick={() => {
                if (formatPainter) { setFormatPainter(null); setStatus("Format painter off"); }
                else { setFormatPainter({ ...(activeCellStyle || {}) }); setStatus("Format painter: click a cell to apply"); }
              }}><Icon name="format-painter" size={15} /><span className="ribbon-btn-label">Format Painter</span></button>
            </RibbonGroup>
            <RibbonGroup label="Font" className="home-font">
              <div className="home-font-row home-font-row-main">
                <select aria-label="Font family" title="Font family" value={activeCellStyle.fontFamily || "Segoe UI"} onChange={(e) => updateActiveCellStyle({ fontFamily: e.target.value })}>
                  {["Segoe UI", "Arial", "Calibri", "Georgia", "Times New Roman", "Courier New", "Verdana"].map((f) => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
                <select aria-label="Font size" title="Font size" value={activeCellStyle.fontSize || 12} onChange={(e) => updateActiveCellStyle({ fontSize: Number(e.target.value) })}>
                  {Array.from(new Set([
                    8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36,
                    ...Object.values(activeSheet.styles || {})
                      .map((st) => st.fontSize)
                      .filter((n): n is number => typeof n === "number" && Number.isFinite(n) && n > 0),
                    activeCellStyle.fontSize || 12,
                  ])).sort((a, b) => a - b).map((n) => (
                    <option key={n} value={n}>{Number.isInteger(n) ? n : Number(n.toFixed(1))}</option>
                  ))}
                </select>
                <button type="button" className="ribbon-btn" title="Increase Font Size" onClick={() => updateActiveCellStyle({ fontSize: Math.min(96, (activeCellStyle.fontSize || 12) + 1) })}><Icon name="font-increase" size={15} /><span className="ribbon-btn-label">Increase Font Size</span></button>
                <button type="button" className="ribbon-btn" title="Decrease Font Size" onClick={() => updateActiveCellStyle({ fontSize: Math.max(6, (activeCellStyle.fontSize || 12) - 1) })}><Icon name="font-decrease" size={15} /><span className="ribbon-btn-label">Decrease Font Size</span></button>
              </div>
              <div className="home-font-row home-font-row-style">
                <button type="button" className={`ribbon-btn${activeCellStyle.bold ? " is-active" : ""}`} aria-label="Bold" title="Bold (Ctrl+B)" onClick={() => updateActiveCellStyle({ bold: !activeCellStyle.bold })}><strong>B</strong></button>
                <button type="button" className={`ribbon-btn${activeCellStyle.italic ? " is-active" : ""}`} aria-label="Italic" title="Italic (Ctrl+I)" onClick={() => updateActiveCellStyle({ italic: !activeCellStyle.italic })}><em>I</em></button>
                <button type="button" className={`ribbon-btn${activeCellStyle.underline ? " is-active" : ""}`} aria-label="Underline" title="Underline (Ctrl+U)" onClick={() => updateActiveCellStyle({ underline: !activeCellStyle.underline })}><u>U</u></button>
                <button type="button" className={`ribbon-btn${activeCellStyle.strikethrough ? " is-active" : ""}`} aria-label="Strikethrough" title="Strikethrough" onClick={() => updateActiveCellStyle({ strikethrough: !activeCellStyle.strikethrough })}><Icon name="strikethrough" size={14} /><span className="ribbon-btn-label">Strikethrough</span></button>
                <button type="button" className={`ribbon-btn${activeCellStyle.border || activeCellStyle.borderTop || activeCellStyle.borderBottom || activeCellStyle.borderLeft || activeCellStyle.borderRight ? " is-active" : ""}`} aria-label="Borders" title="Border options" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "borders" ? null : "borders")); }}><Icon name="borders" size={15} /><Icon name="chevron-down" size={8} /></button>
                <label title="Fill Color" aria-label="Fill Color">
                  <Icon name="fill" size={15} />
                  <input type="color" aria-label="Fill color" value={activeCellStyle.bg || "#fff59d"} onChange={(e) => updateActiveCellStyle({ bg: e.target.value })} />
                  <span className="sr-only">Fill</span>
                </label>
                <label title="Font Color" aria-label="Font Color">
                  <Icon name="font-color" size={15} />
                  <input type="color" aria-label="Text color" value={activeCellStyle.color || "#201f1e"} onChange={(e) => updateActiveCellStyle({ color: e.target.value })} />
                  <span className="sr-only">Text</span>
                </label>
              </div>
            </RibbonGroup>
            <RibbonGroup label="Alignment" className="home-alignment">
              <button type="button" className={`ribbon-btn${activeCellStyle.valign === "top" ? " is-active" : ""}`} title="Top Align" onClick={() => updateActiveCellStyle({ valign: "top" })}><Icon name="align-top" size={15} /><span className="ribbon-btn-label">Top</span></button>
              <button type="button" className={`ribbon-btn${activeCellStyle.valign === "middle" ? " is-active" : ""}`} title="Middle Align" onClick={() => updateActiveCellStyle({ valign: "middle" })}><Icon name="align-middle" size={15} /><span className="ribbon-btn-label">Middle</span></button>
              <button type="button" className={`ribbon-btn${activeCellStyle.valign === "bottom" ? " is-active" : ""}`} title="Bottom Align" onClick={() => updateActiveCellStyle({ valign: "bottom" })}><Icon name="align-bottom" size={15} /><span className="ribbon-btn-label">Bottom</span></button>
              <button type="button" className={`ribbon-btn${activeCellStyle.align === "left" ? " is-active" : ""}`} title="Align Left" onClick={() => updateActiveCellStyle({ align: "left" })}><Icon name="align-left" size={15} /><span className="ribbon-btn-label">Left</span></button>
              <button type="button" className={`ribbon-btn${activeCellStyle.align === "center" ? " is-active" : ""}`} title="Align Center" onClick={() => updateActiveCellStyle({ align: "center" })}><Icon name="align-center" size={15} /><span className="ribbon-btn-label">Center</span></button>
              <button type="button" className={`ribbon-btn${activeCellStyle.align === "right" ? " is-active" : ""}`} title="Align Right" onClick={() => updateActiveCellStyle({ align: "right" })}><Icon name="align-right" size={15} /><span className="ribbon-btn-label">Right</span></button>
              <button type="button" className="ribbon-btn" title="Decrease Indent" onClick={() => updateActiveCellStyle({ indent: Math.max(0, (activeCellStyle.indent || 0) - 1) })}><Icon name="indent-decrease" size={15} /><span className="ribbon-btn-label">Outdent</span></button>
              <button type="button" className="ribbon-btn" title="Increase Indent" onClick={() => updateActiveCellStyle({ indent: Math.min(10, (activeCellStyle.indent || 0) + 1) })}><Icon name="indent-increase" size={15} /><span className="ribbon-btn-label">Indent</span></button>
              <button type="button" className={`ribbon-btn${activeCellStyle.wrap ? " is-active" : ""}`} title="Wrap Text" onClick={() => updateActiveCellStyle({ wrap: !activeCellStyle.wrap })}><Icon name="wrap-text" size={15} /><span className="ribbon-btn-label">Wrap</span></button>
              <button type="button" className="ribbon-btn" title="Merge &amp; Center" onClick={() => mergeSelection(true, false)}><Icon name="merge" size={15} /><span className="ribbon-btn-label">Merge &amp; Center</span></button>
              <button type="button" className="ribbon-btn" title="Merge Across" onClick={() => mergeSelection(false, true)}><Icon name="merge-across" size={15} /><span className="ribbon-btn-label">Merge Across</span></button>
              <button type="button" className="ribbon-btn" title="Unmerge" onClick={() => unmergeSelection()}><Icon name="unmerge" size={15} /><span className="ribbon-btn-label">Unmerge</span></button>
            </RibbonGroup>
            <RibbonGroup label="Number" className="home-number">
              <div className="home-number-combo">
                <select aria-label="Number format" title="Number format" value={activeCellStyle.numFmt || "general"} onChange={(e) => {
                  const v = e.target.value;
                  if (v === "general") updateActiveCellStyle({ numFmt: "general", decimals: undefined });
                  else if (v === "currency") updateActiveCellStyle({ numFmt: "currency", decimals: 2 });
                  else if (v === "percent") updateActiveCellStyle({ numFmt: "percent", decimals: 1 });
                  else if (v === "comma") updateActiveCellStyle({ numFmt: "comma", decimals: 2 });
                  else updateActiveCellStyle({ numFmt: v });
                }}>
                  <option value="general">General</option>
                  <option value="currency">Currency</option>
                  <option value="percent">Percent</option>
                  <option value="comma">Comma</option>
                  <option value="scientific">Scientific</option>
                  <option value="date">Date</option>
                  <option value="time">Time</option>
                  <option value="text">Text</option>
                </select>
                <button type="button" className="ribbon-btn" title="Format Cells…" aria-label="More number formats" onClick={openFormatCells}><Icon name="chevron-down" size={9} /></button>
              </div>
              <div className="home-number-row">
                <button type="button" className={`ribbon-btn${activeCellStyle.numFmt === "currency" ? " is-active" : ""}`} title="Currency format" aria-label="$" onClick={() => updateActiveCellStyle({ numFmt: "currency", decimals: 2 })}><Icon name="currency" size={15} /><span className="ribbon-btn-label">$</span></button>
                <button type="button" className={`ribbon-btn${activeCellStyle.numFmt === "percent" ? " is-active" : ""}`} title="Percent format" aria-label="%" onClick={() => updateActiveCellStyle({ numFmt: "percent", decimals: 1 })}><Icon name="percent" size={15} /><span className="ribbon-btn-label">%</span></button>
                <button type="button" className={`ribbon-btn${activeCellStyle.numFmt === "comma" ? " is-active" : ""}`} title="Comma format" aria-label="," onClick={() => updateActiveCellStyle({ numFmt: "comma", decimals: 2 })}><Icon name="comma" size={15} /><span className="ribbon-btn-label">,</span></button>
                <button type="button" className="ribbon-btn" title="Increase Decimal" aria-label=".0→.00" onClick={() => updateActiveCellStyle({ decimals: Math.min(6, (activeCellStyle.decimals ?? 2) + 1) })}><Icon name="decimals-increase" size={15} /><span className="ribbon-btn-label">.0→.00</span></button>
                <button type="button" className="ribbon-btn" title="Decrease Decimal" aria-label=".00→.0" onClick={() => updateActiveCellStyle({ decimals: Math.max(0, (activeCellStyle.decimals ?? 2) - 1) })}><Icon name="decimals-decrease" size={15} /><span className="ribbon-btn-label">.00→.0</span></button>
              </div>
            </RibbonGroup>
            <RibbonGroup label="Styles" className="home-styles">
              <div className="home-styles-main">
                <label className="home-cf-highlight" title="Highlight cells greater than or equal to the threshold">
                  <input type="checkbox" checked={cfEnabled} onChange={(e) => setCfEnabled(e.target.checked)} />
                  <Icon name="conditional" size={14} />
                  <span className="home-cf-label">Highlight &gt;=</span>
                  <input className="home-cf-threshold" type="number" aria-label="Conditional format threshold" value={cfThreshold} onChange={(e) => setCfThreshold(Number(e.target.value) || 0)} />
                </label>
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Conditional formatting manager" onClick={() => setShowCfManager(true)}><Icon name="conditional" size={15} /><span className="ribbon-btn-label">CF Manager</span></button>
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Apply Excel cell style presets" onClick={() => setShowCellStylesGallery(true)}><Icon name="cell-styles" size={15} /><span className="ribbon-btn-label">Cell Styles…</span></button>
              </div>
              <div className="home-styles-side">
                <button type="button" className="ribbon-btn" title="Add Rule" aria-label="Add Rule" onClick={addConditionalFormatRule}><Icon name="rule-add" size={15} /><span className="ribbon-btn-label">Add Rule</span></button>
                <button type="button" className="ribbon-btn" title="Clear CF Rules" aria-label="Clear CF Rules" onClick={clearConditionalFormatRules}><Icon name="clear-rules" size={15} /><span className="ribbon-btn-label">Clear Rules</span></button>
                <button type="button" className="ribbon-btn" title="Clear Format" aria-label="Clear Format" onClick={clearSelectionFormats}><Icon name="clear-format" size={15} /><span className="ribbon-btn-label">Clear Format</span></button>
              </div>
            </RibbonGroup>
            <RibbonGroup label="Cells" className="home-cells">
              <div className="ribbon-pair">
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert row above active cell" onClick={() => insertRow(activeCellPos.row)}><Icon name="row-insert" size={15} /><span className="ribbon-btn-label">Insert Row</span></button>
                <button type="button" className="ribbon-btn" title="Insert Column Left" aria-label="Insert Column" onClick={() => insertColumn(activeCellPos.col)}><Icon name="col-insert" size={14} /></button>
              </div>
              <div className="ribbon-pair">
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Delete active row" onClick={() => deleteRow(activeCellPos.row)}><Icon name="row-delete" size={15} /><span className="ribbon-btn-label">Delete Row</span></button>
                <button type="button" className="ribbon-btn" title="Delete Column" aria-label="Delete Column" onClick={() => deleteColumn(activeCellPos.col)}><Icon name="col-delete" size={14} /></button>
              </div>
              <div className="ribbon-pair">
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Format Cells (Ctrl+1)" onClick={openFormatCells}><Icon name="format-cells" size={15} /><span className="ribbon-btn-label">Format Cells…</span></button>
                <button type="button" className="ribbon-btn" title="Hide / Unhide Rows &amp; Columns" aria-label="Hide or Unhide" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "cells" ? null : "cells")); }}><Icon name="chevron-down" size={9} /></button>
              </div>
            </RibbonGroup>
            <RibbonGroup label="Editing" className="home-editing">
              <div className="ribbon-pair">
                <button type="button" className="ribbon-btn ribbon-label-visible" title="AutoSum (Alt+&#61;)" onClick={() => autoSum("SUM")}><Icon name="sum" size={15} /><span className="ribbon-btn-label">AutoSum</span></button>
                <button type="button" className="ribbon-btn" title="AutoSum functions" aria-label="AutoSum options" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "autosum" ? null : "autosum")); }}><Icon name="chevron-down" size={9} /></button>
              </div>
              <div className="ribbon-pair">
                <button type="button" className={`ribbon-btn ribbon-label-visible${showFindReplace ? " is-active" : ""}`} title="Find &amp; Select" onClick={() => setShowFindReplace((v) => !v)}><Icon name="find" size={15} /><span className="ribbon-btn-label">Find &amp; Select</span></button>
                <button type="button" className="ribbon-btn" title="Fill options" aria-label="Fill options" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "fill" ? null : "fill")); }}><Icon name="fill-down" size={12} /></button>
              </div>
              <div className="ribbon-pair">
                <button type="button" className="ribbon-btn ribbon-label-visible" title="Clear contents of active cell" onClick={() => clearActiveCell()}><Icon name="clear" size={15} /><span className="ribbon-btn-label">Clear</span></button>
                <button type="button" className="ribbon-btn" title="Clear options" aria-label="Clear options" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "clear" ? null : "clear")); }}><Icon name="chevron-down" size={9} /></button>
              </div>
              <button type="button" className="ribbon-btn" title="Undo (Ctrl+Z)" aria-label="Undo" onClick={handleUndo} disabled={history.length === 0}><Icon name="undo" size={15} /><span className="ribbon-btn-label">Undo</span></button>
              <button type="button" className="ribbon-btn" title="Redo (Ctrl+Y)" aria-label="Redo" onClick={handleRedo} disabled={future.length === 0}><Icon name="redo" size={15} /><span className="ribbon-btn-label">Redo</span></button>
              <button type="button" className="ribbon-btn" title="Go To (Ctrl+G)" aria-label="Go To" onClick={() => {
                const ref = window.prompt("Go to cell or name (e.g. A1, C25, Sheet2!B4, MyRange):", nameBoxValue);
                if (ref) void navigateToRef(ref);
              }}><Icon name="go-to" size={15} /><span className="ribbon-btn-label">Go To</span></button>
            </RibbonGroup>
            <RibbonGroup label="Sensitivity" className="home-sensitivity">
              <button type="button" className="ribbon-btn" title="Sensitivity: cycle local label" aria-label="Sensitivity" onClick={() => {
                let current = parseSensitivity(window.localStorage.getItem(SENSITIVITY_STORAGE_KEY));
                const idx = SENSITIVITY_LEVELS.indexOf(current.level);
                const nextLevel = SENSITIVITY_LEVELS[(idx + 1) % SENSITIVITY_LEVELS.length];
                try { window.localStorage.setItem(SENSITIVITY_STORAGE_KEY, serializeSensitivity({ ...current, level: nextLevel })); } catch { /* local storage may be unavailable */ }
                setStatus(`Sensitivity label: ${nextLevel} (local only)`);
              }}><Icon name="sensitivity" size={16} /><span className="ribbon-btn-label">Sensitivity</span></button>
            </RibbonGroup>
            <RibbonGroup label="Add-ins" className="home-addins">
              <button type="button" className="ribbon-btn" title="Add-ins: no marketplace or cloud add-ins in this local build" aria-label="Add-ins" onClick={() => setStatus("Add-ins: local build — no cloud add-ins marketplace available.")}><Icon name="add-ins" size={16} /><span className="ribbon-btn-label">Add-ins</span></button>
            </RibbonGroup>
            <RibbonGroup label="Adobe" className="home-adobe">
              <button type="button" className="ribbon-btn" title="Adobe Acrobat: use File → Export PDF locally" aria-label="Adobe Acrobat" onClick={() => setStatus("Adobe Acrobat integration is unavailable locally — use File → Export PDF.")}><Icon name="pdf" size={16} /><span className="ribbon-btn-label">Adobe Acrobat</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "Insert" && (
          <>
            <RibbonGroup label="Tables" className="insert-tables">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Convert the selected range into a formatted table" onClick={formatSelectionAsTable}><Icon name="table" size={15} /><span className="ribbon-btn-label">Format as Table</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Create a PivotTable from the selected data" onClick={openPivotDialog}><Icon name="pivot-table" size={15} /><span className="ribbon-btn-label">PivotTable</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Let Excel recommend PivotTables for your data" onClick={() => setShowRecommendedPivotDialog(true)}><Icon name="pivot-table-recommended" size={15} /><span className="ribbon-btn-label">Recommended PivotTables</span></button>
            </RibbonGroup>
            <RibbonGroup label="Charts" className="insert-charts">
              <button type="button" className={`ribbon-btn ribbon-label-visible${showChartInsertDialog ? " is-active" : ""}`} title="Insert a chart (column, bar, line, area, pie, map) from the selected range" onClick={() => openChartInsertDialog(chartInsertType || "column")}><Icon name="chart-types" size={15} /><span className="ribbon-btn-label">Recommended Charts</span></button>
              {([
                ["column", "Column", "chart-column"],
                ["bar", "Bar", "chart-bar"],
                ["line", "Line", "chart-line"],
                ["area", "Area", "chart-area"],
                ["pie", "Pie", "chart-pie"],
                ["map", "Map", "chart-map"],
              ] as Array<[string, string, IconName]>).map(([ct, label, icon]) => (
                <button key={ct} type="button" className={`ribbon-btn${showChartInsertDialog && chartInsertType === ct ? " is-active" : ""}`} aria-label={`Insert ${label} chart`} title={`Insert ${label} chart`} onClick={() => openChartInsertDialog(ct)}><Icon name={icon} size={15} /></button>
              ))}
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a PivotChart from a PivotTable" onClick={openPivotChartDialog}><Icon name="pivot-chart" size={15} /><span className="ribbon-btn-label">PivotChart</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a sparkline (line, column, win/loss)" onClick={openSparklineDialog}><Icon name="sparklines" size={15} /><span className="ribbon-btn-label">Sparklines</span></button>
            </RibbonGroup>
            <RibbonGroup label="Illustrations" className="insert-illustrations">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a picture from this device" onClick={() => imageInputRef.current?.click()}><Icon name="picture" size={15} /><span className="ribbon-btn-label">Pictures</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a shape — Icons, 3D models and SmartArt are not available in this local build" onClick={() => { setShowShapeDialog(true); setStatus("Choose a shape to insert at the active cell"); }}><Icon name="shape" size={15} /><span className="ribbon-btn-label">Shapes</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Icons, 3D models and SmartArt are not available in this local build" onClick={() => setStatus("Icons, 3D models and SmartArt are not available in this local build.")}><Icon name="illustrations" size={15} /><span className="ribbon-btn-label">Icons &amp; 3D</span></button>
            </RibbonGroup>
            <RibbonGroup label="Checkbox" className="insert-checkbox">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a checkbox into the active cell" onClick={() => { setCheckboxDraft({ checked: false, label: "" }); setShowCheckboxDialog(true); }}><Icon name="checkbox" size={15} /><span className="ribbon-btn-label">Checkbox</span></button>
            </RibbonGroup>
            <RibbonGroup label="Links" className="insert-links">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a hyperlink in the active cell (stored locally)" onClick={insertHyperlink}><Icon name="link" size={15} /><span className="ribbon-btn-label">Link</span></button>
            </RibbonGroup>
            <RibbonGroup label="Comments" className="insert-comments">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Add or edit a note on the active cell" onClick={editCellNote}><Icon name="comment" size={15} /><span className="ribbon-btn-label">Add Note</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${showCommentsPane ? " is-active" : ""}`} title="Show or hide notes on this sheet" onClick={() => setShowCommentsPane((v) => !v)}><Icon name="comments-list" size={15} /><span className="ribbon-btn-label">Comments Pane</span></button>
            </RibbonGroup>
            <RibbonGroup label="Text" className="insert-text">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a text box" onClick={() => { setTextBoxDraft({ text: "", style: {} }); setShowTextBoxDialog(true); }}><Icon name="text-box" size={15} /><span className="ribbon-btn-label">Text Box</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a symbol or special character" onClick={() => setShowSymbolDialog(true)}><Icon name="symbols" size={15} /><span className="ribbon-btn-label">Symbols</span></button>
            </RibbonGroup>
            <RibbonGroup label="Filters" className="insert-filters">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a slicer to filter tables or PivotTables" onClick={openSlicerDialog}><Icon name="slicer" size={15} /><span className="ribbon-btn-label">Slicer</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert a timeline to filter date fields" onClick={openTimelineDialog}><Icon name="timeline" size={15} /><span className="ribbon-btn-label">Timeline</span></button>
            </RibbonGroup>
            <RibbonGroup label="Forms" className="insert-forms">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Local form controls — no cloud services" onClick={() => setShowFormsDialog(true)}><Icon name="forms" size={15} /><span className="ribbon-btn-label">Forms</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "Draw" && (
          <>
            <RibbonGroup label="Drawing Tools" className="draw-tools">
              <button type="button" className={`ribbon-btn ribbon-label-visible${drawingTool === "pen" ? " is-active" : ""}`} title="Pen" onClick={() => setDrawingTool("pen")}><Icon name="draw-pen" size={15} /><span className="ribbon-btn-label">Pen</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${drawingTool === "highlighter" ? " is-active" : ""}`} title="Highlighter" onClick={() => setDrawingTool("highlighter")}><Icon name="draw-highlighter" size={15} /><span className="ribbon-btn-label">Highlighter</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${drawingTool === "eraser" ? " is-active" : ""}`} title="Eraser" onClick={() => setDrawingTool("eraser")}><Icon name="draw-eraser" size={15} /><span className="ribbon-btn-label">Eraser</span></button>
              <label className="ribbon-control ribbon-color" title="Ink color" aria-label="Ink color">
                <Icon name="draw-colors" size={15} />
                <input type="color" aria-label="Ink color" value={drawingColor} onChange={(e) => setDrawingColor(e.target.value)} />
                <span className="ribbon-btn-label">Color</span>
              </label>
              <label className="ribbon-control ribbon-range" title="Ink width" aria-label="Ink width">
                <Icon name="line-weight" size={15} />
                <span className="ribbon-btn-label">Width</span>
                <input type="range" aria-label="Ink width" min={1} max={8} step={1} value={drawingWidth} onChange={(e) => setDrawingWidth(Number(e.target.value))} />
                <span className="ribbon-range-value">{drawingWidth}</span>
              </label>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Add a new pen with default ink settings" onClick={() => { setDrawingColor("#107c41"); setDrawingWidth(3); setDrawingTool("pen"); setStatus("Pen added (local ink tool)"); }}><Icon name="draw-add-pen" size={15} /><span className="ribbon-btn-label">Add Pen</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Undo last ink stroke or sheet change (Ctrl+Z)" onClick={handleUndo} disabled={history.length === 0}><Icon name="undo" size={15} /><span className="ribbon-btn-label">Undo</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Open the drawing canvas" onClick={() => setShowDrawingCanvas(true)}><Icon name="draw" size={15} /><span className="ribbon-btn-label">Drawing Canvas</span></button>
            </RibbonGroup>
            <RibbonGroup label="Ink Conversion" className="draw-ink">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Convert the latest ink stroke to a local shape" onClick={inkToShape}><Icon name="draw-ink-shape" size={15} /><span className="ribbon-btn-label">Ink to Shape</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Convert ink to a local math equation" onClick={inkToMath}><Icon name="draw-ink-math" size={15} /><span className="ribbon-btn-label">Ink to Math</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Replay the ink strokes on the canvas" onClick={() => { if (activeInkStrokes().length === 0) { setStatus("Ink Replay: draw an ink stroke first"); return; } setShowDrawingCanvas(true); setReplayProgress(0); setStatus("Replaying ink strokes on the canvas"); }}><Icon name="draw-ink-replay" size={15} /><span className="ribbon-btn-label">Ink Replay</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Ink help" onClick={() => setShowInkHelp(true)}><Icon name="draw-ink-help" size={15} /><span className="ribbon-btn-label">Ink Help</span></button>
            </RibbonGroup>
            <RibbonGroup label="Format" className="draw-format">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Apply all borders to the selection" onClick={() => applyBorderPreset("all")}><Icon name="borders" size={15} /><span className="ribbon-btn-label">All Borders</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Apply outside borders to the selection" onClick={() => applyBorderPreset("outside")}><Icon name="border-outside" size={15} /><span className="ribbon-btn-label">Outside Borders</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Remove borders from the selection" onClick={() => applyBorderPreset("none")}><Icon name="border-none" size={15} /><span className="ribbon-btn-label">No Border</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Open the full Format Cells dialog" onClick={openFormatCells}><Icon name="format-cells" size={15} /><span className="ribbon-btn-label">Cell Formatting</span></button>
            </RibbonGroup>
            <RibbonGroup label="Convert" className="draw-convert">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Select the current data region" onClick={() => {
                const rect = detectCurrentRegion(rows, activeSheet.edits, activeCellPos.row, activeCellPos.col);
                selectCell(rect.r1, rect.c1);
                if (rect.r2 > rect.r1 || rect.c2 > rect.c1) {
                  setAnchorCell({ row: rect.r1, col: rect.c1 });
                  setSelectionRange({ r1: rect.r1, c1: rect.c1, r2: rect.r2, c2: rect.c2 });
                }
                setStatus(`Current region selected: ${colIndexToLetter(rect.c1)}${rect.r1 + 1}:${colIndexToLetter(rect.c2)}${rect.r2 + 1}`);
              }}><Icon name="select-all" size={15} /><span className="ribbon-btn-label">Current Region</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "Page Layout" && (
          <>
            <RibbonGroup label="Themes" className="pl-themes">
              {(Object.keys(THEMES) as ThemeName[]).map((name) => (
                <button key={name} type="button" className={`ribbon-btn ribbon-label-visible${themeName === name ? " is-active" : ""}`} title={`Theme: ${THEMES[name].name}`} onClick={() => setThemeName(name)}>
                  <Icon name="theme" size={15} style={{ color: THEMES[name].accent }} />
                  <span className="ribbon-btn-label">{THEMES[name].name}</span>
                </button>
              ))}
            </RibbonGroup>
            <RibbonGroup label="Sheet Options" className="pl-sheet-options">
              <label className="ribbon-check" title="Show gridlines"><Icon name="grid-view" size={15} /><input type="checkbox" checked={showGridlines} onChange={(e) => setShowGridlines(e.target.checked)} /><span>Gridlines</span></label>
              <label className="ribbon-check" title="Show row and column headings"><Icon name="headings" size={15} /><input type="checkbox" checked={showLetters} onChange={(e) => setShowLetters(e.target.checked)} /><span>Headings</span></label>
            </RibbonGroup>
            <RibbonGroup label="Page Setup" className="pl-page-setup">
              <label className="ribbon-control pl-field" title="Page orientation"><Icon name="orientation" size={15} /><span className="pl-field-text">Orientation</span>
                <select aria-label="Orientation" value={pageSetup.orientation} onChange={(e) => updatePageSetup({ orientation: e.target.value as PageSetup["orientation"] })}>
                  <option value="portrait">Portrait</option>
                  <option value="landscape">Landscape</option>
                </select>
              </label>
              <label className="ribbon-control pl-field" title="Paper size"><Icon name="page-layout" size={15} /><span className="pl-field-text">Paper</span>
                <select aria-label="Paper size" value={pageSetup.paper} onChange={(e) => updatePageSetup({ paper: e.target.value as PageSetup["paper"] })}>
                  <option value="A4">A4</option>
                  <option value="Letter">Letter</option>
                </select>
              </label>
              <label className="ribbon-control pl-field" title="Page margins"><Icon name="margins" size={15} /><span className="pl-field-text">Margins</span>
                <select aria-label="Margins" value={pageSetup.margins} onChange={(e) => updatePageSetup({ margins: e.target.value as PageSetup["margins"] })}>
                  <option value="narrow">Narrow</option>
                  <option value="normal">Normal</option>
                  <option value="wide">Wide</option>
                </select>
              </label>
              <label className="ribbon-control pl-field" title="Print scale"><Icon name="zoom" size={15} /><span className="pl-field-text">Scale</span>
                <input className="pl-scale-input" type="number" aria-label="Scale" min={10} max={400} value={pageSetup.scale} onChange={(e) => updatePageSetup({ scale: Math.max(10, Math.min(400, Number(e.target.value) || 100)) })} /><span className="pl-suffix">%</span>
              </label>
              <label className="ribbon-control pl-field" title="Print area"><Icon name="select-all" size={15} /><span className="pl-field-text">Print Area</span>
                <input className="pl-print-area-input" type="text" aria-label="Print area" value={pageSetup.printArea} onChange={(e) => updatePageSetup({ printArea: e.target.value })} placeholder="A1:F20" />
              </label>
              <label className="ribbon-check pl-field" title="Print gridlines"><Icon name="grid-view" size={15} /><input type="checkbox" checked={pageSetup.printGridlines} onChange={(e) => updatePageSetup({ printGridlines: e.target.checked })} /><span className="pl-field-text">Print Gridlines</span></label>
              <label className="ribbon-check pl-field" title="Print headings"><Icon name="headings" size={15} /><input type="checkbox" checked={pageSetup.printHeadings} onChange={(e) => updatePageSetup({ printHeadings: e.target.checked })} /><span className="pl-field-text">Print Headings</span></label>
              <label className="ribbon-check pl-field" title="Repeat header row on each printed page"><Icon name="duplicate" size={15} /><input type="checkbox" checked={pageSetup.repeatHeaderRow} onChange={(e) => updatePageSetup({ repeatHeaderRow: e.target.checked })} /><span className="pl-field-text">Repeat Header Row</span></label>
            </RibbonGroup>
            <RibbonGroup label="Print" className="pl-print">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Open print preview" onClick={() => setPrintPreviewOpen(true)}><Icon name="preview" size={15} /><span className="ribbon-btn-label">Print Preview</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Print..." onClick={() => setPrintPreviewOpen(true)}><Icon name="print" size={15} /><span className="ribbon-btn-label">Print...</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "Formulas" && (
          <>
            <RibbonGroup label="Insert" className="formulas-insert">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Browse and insert any Excel function" onClick={() => setShowFunctionPicker(true)}><Icon name="fx-picker" size={16} /><span className="ribbon-btn-label">Insert Function</span></button>
            </RibbonGroup>
            <RibbonGroup label="Function Library" className="formulas-functions">
              {["SUM", "AVG", "MEDIAN", "MIN", "MAX", "COUNT"].map((fn) => (
                <button key={fn} type="button" className="ribbon-btn ribbon-label-visible" title={`Insert ${fn} formula`} onClick={() => {
                  const colLetter = colIndexToLetter(activeCellPos.col);
                  const formula = `=${fn}(${colLetter})`;
                  if (appMode === "workbook") {
                    setCellInput(formula);
                    const ctx = makeEvalContext(sheets, activeSheetIdx, undefined, namedRanges, undefined, undefined, activeCellPos.row, activeCellPos.col);
                    const value = evaluateFormulaValue(formula, ctx);
                    setFormulaResult(`${formula}  ->  ${formatFormulaResult(value)}`);
                  } else {
                    updateActiveSheet({ sql: formula });
                    const result = evaluateFormula(formula, rows, columns, activeSheet.edits);
                    setFormulaResult(`${formula}  ->  ${result}`);
                  }
                }}><Icon name={fn === "SUM" ? "sum" : "function"} size={15} /><span className="ribbon-btn-label">{fn}</span></button>
              ))}
            </RibbonGroup>
            <RibbonGroup label="Defined Names" className="formulas-names">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Define a named range" onClick={defineNamedRange}><Icon name="name-tag" size={15} /><span className="ribbon-btn-label">Define Name</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Manage named ranges" onClick={() => setShowNameManager(true)}><Icon name="name-manager" size={15} /><span className="ribbon-btn-label">Name Manager</span></button>
            </RibbonGroup>
            <RibbonGroup label="Formula Auditing" className="formulas-audit">
              <button type="button" className={`ribbon-btn ribbon-label-visible${showFormulas ? " is-active" : ""}`} title="Show or hide formulas in cells (Ctrl+`)" onClick={() => setShowFormulas((v) => { const next = !v; setStatus(next ? "Showing formulas in cells" : "Showing calculated values"); return next; })}><Icon name="show-formulas" size={15} /><span className="ribbon-btn-label">Show Formulas</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Scan sheet for formula errors" onClick={runErrorCheck}><Icon name="error-check" size={15} /><span className="ribbon-btn-label">Error Checking</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Recalculate all workbook formulas" onClick={recalculateWorkbookNow}><Icon name="recalc" size={15} /><span className="ribbon-btn-label">Calculate Now</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="What-If Analysis: Goal Seek" onClick={() => { setGoalSeekSetRef(activeCellRef); setGoalSeekTarget("0"); setShowGoalSeekDialog(true); }}><Icon name="goal-seek" size={15} /><span className="ribbon-btn-label">Goal Seek…</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "Data" && (
          <>
            <RibbonGroup label="Get &amp; Transform Data" className="data-get">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Open a local dataset or workbook" onClick={() => void onPickAndOpen()} disabled={busy}><Icon name="database" size={15} /><span className="ribbon-btn-label">Get Data</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Refresh the active query or page" onClick={() => void runPage(0, limit, activeSheet.sql, activeSheet.sort)} disabled={busy}><Icon name="refresh" size={15} /><span className="ribbon-btn-label">Refresh</span></button>
            </RibbonGroup>
            <RibbonGroup label="Sort &amp; Filter" className="data-sort">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Sort ascending by active column" onClick={() => sortWorkbookRows("ASC")} disabled={busy}><Icon name="sort-asc" size={15} /><span className="ribbon-btn-label">Sort A→Z</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Sort descending by active column" onClick={() => sortWorkbookRows("DESC")} disabled={busy}><Icon name="sort-desc" size={15} /><span className="ribbon-btn-label">Sort Z→A</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Multi-level custom sort" onClick={() => setShowMultiSortDialog(true)} disabled={busy}><Icon name="multi-sort" size={15} /><span className="ribbon-btn-label">Custom Sort…</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="What-If Analysis: Goal Seek" onClick={() => { setGoalSeekSetRef(activeCellRef); setGoalSeekTarget("0"); setShowGoalSeekDialog(true); }} disabled={busy}><Icon name="goal-seek" size={15} /><span className="ribbon-btn-label">Goal Seek…</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Clear current sort" onClick={() => { if (appMode === "workbook") setStatus("Workbook rows are sorted in place — use Undo to restore order"); else void runPage(0, limit, activeSheet.sql, null); }} disabled={busy || (appMode !== "workbook" && !activeSheet.sort)}><Icon name="clear" size={15} /><span className="ribbon-btn-label">Clear Sort</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${autoFilterEnabled ? " is-active" : ""}`} title="Toggle AutoFilter arrows in the data header row" onClick={() => { setAutoFilterEnabled((v) => { const next = !v; if (!next) { setAutoFilterModel({}); setAutoFilterPopover(null); setStatus("AutoFilter off"); } else { setStatus("AutoFilter on — use the arrows in the header row"); } return next; }); }} disabled={busy}><Icon name="filter" size={15} /><span className="ribbon-btn-label">AutoFilter</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Clear filters" onClick={clearAllAutoFilters} disabled={busy}><Icon name="filter" size={15} /><span className="ribbon-btn-label">Clear Filters</span></button>
              <label className="ribbon-control data-filter-field" title="Quick filter"><Icon name="search" size={14} /><input className="data-filter-input" type="text" aria-label="Filter" value={quickFilter} onChange={(e) => setQuickFilter(e.target.value)} placeholder="Filter..." /></label>
            </RibbonGroup>
            <RibbonGroup label="Data Tools" className="data-tools">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Remove duplicate rows" onClick={removeDuplicateRows} disabled={busy}><Icon name="duplicate" size={15} /><span className="ribbon-btn-label">Remove Duplicates</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Split text into columns" onClick={textToColumns} disabled={busy}><Icon name="text-columns" size={15} /><span className="ribbon-btn-label">Text to Columns</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Trim extra whitespace in selected cells" onClick={() => applyTextTransform("trim")} disabled={busy}><Icon name="trim" size={15} /><span className="ribbon-btn-label">Trim</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Change text case (UPPER / lower / Proper)" onClick={(e) => { e.stopPropagation(); setOpenRibbonMenu((m) => (m === "case" ? null : "case")); }} disabled={busy}><Icon name="case-change" size={15} /><span className="ribbon-btn-label">Case</span><Icon name="chevron-down" size={9} /></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Transpose selected rows and columns" onClick={transposeSelectionInPlace} disabled={busy}><Icon name="transpose" size={15} /><span className="ribbon-btn-label">Transpose</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Fill linear numeric or label series" onClick={fillSeriesLinear} disabled={busy}><Icon name="fill-series" size={15} /><span className="ribbon-btn-label">Series</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Fill down from the selection" onClick={fillDown} disabled={busy}><Icon name="fill-down" size={15} /><span className="ribbon-btn-label">Fill Down</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Fill right from the selection" onClick={fillRight} disabled={busy}><Icon name="fill-right" size={15} /><span className="ribbon-btn-label">Fill Right</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Data validation" onClick={setActiveCellValidation} disabled={busy}><Icon name="check-square" size={15} /><span className="ribbon-btn-label">Validation</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Insert today's date (Ctrl+;)" onClick={() => insertDateOrTime("date")} disabled={busy}><Icon name="calendar" size={15} /><span className="ribbon-btn-label">Today</span></button>
            </RibbonGroup>
            <RibbonGroup label="Queries" className="data-queries">
              {SQL_PRESETS.map((preset, idx) => (
                <button key={preset.label} type="button" className="ribbon-btn ribbon-label-visible" title={preset.sql} onClick={() => updateActiveSheet({ sql: preset.sql, sort: null, offset: 0 })} disabled={busy}>
                  <Icon name={idx === 0 ? "table" : idx === 1 ? "database" : "filter"} size={15} />
                  <span className="ribbon-btn-label">{preset.label}</span>
                </button>
              ))}
            </RibbonGroup>
          </>
        )}

        {activeTab === "Review" && (
          <>
            <RibbonGroup label="Proofing" className="review-proofing">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Count words and characters in edited cells" onClick={() => { const text = Object.values(activeSheet.edits).map(String).join(" "); const words = text.trim() ? text.trim().split(/\s+/).length : 0; setStatus(`Quick count (edited cells): ${words} word(s), ${text.length} chars`); }}><Icon name="word-count" size={15} /><span className="ribbon-btn-label">Word Count</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Check sheet for formula errors" onClick={runErrorCheck}><Icon name="error-check" size={15} /><span className="ribbon-btn-label">Error Check</span></button>
            </RibbonGroup>
            <RibbonGroup label="Comments" className="review-comments">
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Add or edit a note on the active cell" onClick={editCellNote}><Icon name="comment" size={15} /><span className="ribbon-btn-label">Add/Edit Note</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Show the note on the active cell" onClick={() => {
                const key = `${activeCellPos.row}_${activeCellPos.col}`;
                const note = (activeSheet.notes || {})[key];
                setStatus(note ? `Note (${activeCellRef}): ${note}` : `No note on ${activeCellRef}`);
              }}><Icon name="eye" size={15} /><span className="ribbon-btn-label">Show Note</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Delete note from active cell" onClick={deleteActiveCellNote}><Icon name="note-delete" size={15} /><span className="ribbon-btn-label">Delete Note</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${showCommentsPane ? " is-active" : ""}`} title="Show or hide notes pane" onClick={() => setShowCommentsPane((v) => !v)}><Icon name="comments-list" size={15} /><span className="ribbon-btn-label">Comments Pane</span></button>
            </RibbonGroup>
            <RibbonGroup label="Protect" className="review-protect">
              <button type="button" className={`ribbon-btn ribbon-label-visible${activeSheet.protected ? " is-active" : ""}`} title={activeSheet.protected ? "Unprotect sheet" : "Protect sheet"} onClick={toggleSheetProtection}><Icon name={activeSheet.protected ? "unlock" : "lock"} size={15} /><span className="ribbon-btn-label">{activeSheet.protected ? "Unprotect Sheet" : "Protect Sheet"}</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Lock cells in the selection" onClick={() => setSelectionLocked(true)}><Icon name="lock" size={15} /><span className="ribbon-btn-label">Lock Cells</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Unlock cells in the selection" onClick={() => setSelectionLocked(false)}><Icon name="unlock" size={15} /><span className="ribbon-btn-label">Unlock Cells</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "View" && (
          <>
            <RibbonGroup label="Show" className="view-show">
              <label className="ribbon-check" title="Show gridlines"><Icon name="grid-view" size={15} /><input type="checkbox" checked={showGridlines} onChange={(e) => setShowGridlines(e.target.checked)} /><span>Gridlines</span></label>
              <label className="ribbon-check" title="Show headings"><Icon name="headings" size={15} /><input type="checkbox" checked={showLetters} onChange={(e) => setShowLetters(e.target.checked)} /><span>Headings</span></label>
              <label className="ribbon-check" title="Show schema bar"><Icon name="database" size={15} /><input type="checkbox" checked={showSchemaBar} onChange={(e) => setShowSchemaBar(e.target.checked)} /><span>Schema Bar</span></label>
              <label className="ribbon-check" title="Show banded rows"><Icon name="banded-rows" size={15} /><input type="checkbox" checked={bandedRows} onChange={(e) => setBandedRows(e.target.checked)} /><span>Banded Rows</span></label>
              <label className="ribbon-check" title="Show formulas in cells (Ctrl+`)"><Icon name="show-formulas" size={15} /><input type="checkbox" checked={showFormulas} onChange={(e) => setShowFormulas(e.target.checked)} /><span>Formulas</span></label>
              <label className="ribbon-check" title={activeSheetVisualCount > 0 ? "Show embedded charts and images from this sheet" : "This sheet has no embedded charts or images"} style={{ opacity: activeSheetVisualCount > 0 ? 1 : 0.5 }}><Icon name="image" size={15} /><input type="checkbox" checked={showEmbeddedVisuals && activeSheetVisualCount > 0} disabled={activeSheetVisualCount === 0} onChange={(e) => { setShowEmbeddedVisuals(e.target.checked); if (e.target.checked) setEmbeddedVisualsCollapsed(true); }} /><span>Charts &amp; Images{activeSheetVisualCount > 0 ? ` (${activeSheetVisualCount})` : ""}</span></label>
            </RibbonGroup>
            <RibbonGroup label="Freeze Panes" className="view-freeze">
              <button type="button" className={`ribbon-btn ribbon-label-visible${freezeRows === 1 && freezeCols === 0 ? " is-active" : ""}`} title="Freeze top row" onClick={() => { setFreezePane(0, freezeRows === 1 && freezeCols === 0 ? 0 : 1); setStatus(freezeRows === 1 && freezeCols === 0 ? "Unfroze top row" : "Froze top row"); }}><Icon name="freeze-row" size={15} /><span className="ribbon-btn-label">Freeze Top Row</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${freezeCols === 1 && freezeRows === 0 ? " is-active" : ""}`} title="Freeze first column" onClick={() => { setFreezePane(freezeCols === 1 && freezeRows === 0 ? 0 : 1, 0); setStatus(freezeCols === 1 && freezeRows === 0 ? "Unfroze first column" : "Froze first column"); }}><Icon name="freeze-col" size={15} /><span className="ribbon-btn-label">Freeze First Column</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Freeze rows and columns above and left of active cell" onClick={() => { setFreezePane(activeCellPos.col, activeCellPos.row); setStatus(`Froze ${activeCellPos.row} row(s) and ${activeCellPos.col} column(s)`); }}><Icon name="freeze-panes" size={15} /><span className="ribbon-btn-label">Freeze Panes</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Unfreeze panes" onClick={() => { setFreezePane(0, 0); setStatus("Unfroze panes"); }}><Icon name="unfreeze" size={15} /><span className="ribbon-btn-label">Unfreeze</span></button>
            </RibbonGroup>
            <RibbonGroup label="Zoom" className="view-zoom">
              <button type="button" className="ribbon-btn" title="Zoom out" aria-label="Zoom out" onClick={() => setZoom((z) => Math.max(50, z - 10))}><Icon name="zoom-out" size={15} /><span className="ribbon-btn-label">Zoom Out</span></button>
              <span className="view-zoom-value">{zoom}%</span>
              <button type="button" className="ribbon-btn" title="Zoom in" aria-label="Zoom in" onClick={() => setZoom((z) => Math.min(200, z + 10))}><Icon name="zoom-in" size={15} /><span className="ribbon-btn-label">Zoom In</span></button>
              <button type="button" className="ribbon-btn" title="Zoom 100%" aria-label="Zoom 100%" onClick={() => setZoom(100)}><Icon name="zoom" size={15} /><span className="ribbon-btn-label">100%</span></button>
            </RibbonGroup>
            <RibbonGroup label="Window" className="view-window">
              <label className="ribbon-control view-rows-field" title="Rows per page"><Icon name="grid-view" size={15} /><span className="ribbon-btn-label">Rows/page</span><input type="number" aria-label="Rows per page" min={1} max={10000} value={limit} onChange={(e) => setLimit(Math.max(1, Number(e.target.value) || 100))} /></label>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Auto-fit all columns" onClick={() => gridApiRef.current?.autoSizeAllColumns?.()}><Icon name="expand" size={15} /><span className="ribbon-btn-label">Auto-fit Columns</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Print" onClick={() => setPrintPreviewOpen(true)}><Icon name="print" size={15} /><span className="ribbon-btn-label">Print</span></button>
              <button type="button" className={`ribbon-btn ribbon-label-visible${copilotOpen ? " is-active" : ""}`} title={copilotOpen ? "Hide Copilot" : "Show Copilot"} onClick={() => setCopilotOpen((v) => !v)}><Icon name="sparkles" size={15} /><span className="ribbon-btn-label">{copilotOpen ? "Hide Copilot" : "Show Copilot"}</span></button>
            </RibbonGroup>
          </>
        )}

        {activeTab === "Copilot" && (
          <>
            <RibbonGroup label="AI Assistant" className="copilot-assistant">
              <label className="ribbon-control copilot-model-field" title="Ollama model"><Icon name="sparkles" size={15} /><span>Model</span>
                <input type="text" aria-label="Model" value={ollamaModel} onChange={(e) => setOllamaModel(e.target.value)} />
              </label>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Open Copilot pane" onClick={() => setCopilotOpen(true)}><Icon name="sparkles" size={15} /><span className="ribbon-btn-label">Open Pane</span></button>
              <button type="button" className="ribbon-btn ribbon-label-visible" title="Clear chat history" onClick={() => setChat([{ id: msgIdRef.current++, role: "assistant", text: "Hi! Ask me anything about your sheet." }])}><Icon name="clear" size={15} /><span className="ribbon-btn-label">Clear Chat</span></button>
            </RibbonGroup>
          </>
        )}
      </div>

      {openRibbonMenu && (
        <div
          className="ribbon-menu-popover"
          role="menu"
          onClick={(e) => e.stopPropagation()}
          style={{
            position: "fixed",
            top: 162,
            left: openRibbonMenu === "paste" ? 16 : openRibbonMenu === "borders" ? 210 : openRibbonMenu === "cells" ? 640 : openRibbonMenu === "case" ? 420 : 790,
            zIndex: 220,
            background: "#ffffff",
            border: `1px solid ${BORDER_STRONG}`,
            borderRadius: 6,
            boxShadow: "0 10px 28px rgba(0,0,0,0.18)",
            padding: 6,
            minWidth: 190,
            display: "flex",
            flexDirection: "column",
            gap: 2,
          }}
        >
          {openRibbonMenu === "paste" && (
            <>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); void pasteActiveCell(); }}><Icon name="paste" size={14} /><span>Paste (Ctrl+V)</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); void pasteValuesOnly(); }}><Icon name="paste-values" size={14} /><span>Paste Values Only</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); pasteFormatsOnly(); }}><Icon name="paste-formats" size={14} /><span>Paste Formatting Only</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); transposeSelectionInPlace(); }}><Icon name="transpose" size={14} /><span>Transpose Selection</span></button>
            </>
          )}
          {openRibbonMenu === "borders" && (
            <>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyBorderPreset("all"); }}><Icon name="borders" size={14} /><span>All Borders</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyBorderPreset("outside"); }}><Icon name="border-outside" size={14} /><span>Outside Borders</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyBorderPreset("top"); }}><Icon name="border-top" size={14} /><span>Top Border</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyBorderPreset("bottom"); }}><Icon name="border-bottom" size={14} /><span>Bottom Border</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyBorderPreset("top-bottom"); }}><Icon name="border-bottom" size={14} /><span>Top &amp; Bottom Borders</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyBorderPreset("none"); }}><Icon name="border-none" size={14} /><span>No Border</span></button>
            </>
          )}
          {openRibbonMenu === "cells" && (
            <>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); hideSelectedRows(); }}><Icon name="hide-row" size={14} /><span>Hide Row(s)</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); unhideRows(); }}><Icon name="row-insert" size={14} /><span>Unhide All Rows</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); hideSelectedCols(); }}><Icon name="hide-col" size={14} /><span>Hide Column(s)</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); unhideColumns(); }}><Icon name="col-insert" size={14} /><span>Unhide All Columns</span></button>
            </>
          )}
          {openRibbonMenu === "autosum" && (
            <>
              {(["SUM", "AVERAGE", "COUNT", "MAX", "MIN"] as const).map((fnName) => (
                <button key={fnName} type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); autoSum(fnName); }}>
                  <Icon name={fnName === "SUM" ? "sum" : "function"} size={14} />
                  <span>{fnName === "SUM" ? "Sum" : fnName === "AVERAGE" ? "Average" : fnName === "COUNT" ? "Count Numbers" : fnName === "MAX" ? "Max" : "Min"}</span>
                </button>
              ))}
            </>
          )}
          {openRibbonMenu === "fill" && (
            <>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); fillDown(); }}><Icon name="fill-down" size={14} /><span>Fill Down (Ctrl+D)</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); fillRight(); }}><Icon name="fill-right" size={14} /><span>Fill Right (Ctrl+R)</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); fillUp(); }}><Icon name="fill-up" size={14} /><span>Fill Up</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); fillLeft(); }}><Icon name="fill-left" size={14} /><span>Fill Left</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); fillSeriesLinear(); }}><Icon name="fill-series" size={14} /><span>Fill Linear Series…</span></button>
            </>
          )}
          {openRibbonMenu === "clear" && (
            <>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); clearActiveCell(); }}><Icon name="clear" size={14} /><span>Clear Contents</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); clearSelectionFormats(); }}><Icon name="clear-format" size={14} /><span>Clear Formats</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); clearActiveCellAll(); }}><Icon name="delete" size={14} /><span>Clear All</span></button>
            </>
          )}
          {openRibbonMenu === "case" && (
            <>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyTextTransform("upper"); }}><Icon name="case-change" size={14} /><span>UPPERCASE</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyTextTransform("lower"); }}><Icon name="case-change" size={14} /><span>lowercase</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyTextTransform("proper"); }}><Icon name="case-change" size={14} /><span>Proper Case</span></button>
              <button type="button" className="ribbon-menu-item" onClick={() => { setOpenRibbonMenu(null); applyTextTransform("trim"); }}><Icon name="trim" size={14} /><span>Trim Extra Spaces</span></button>
            </>
          )}
        </div>
      )}


      <input
        ref={imageInputRef}
        type="file"
        accept="image/*"
        style={{ display: "none" }}
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) insertImageFile(file);
          e.target.value = "";
        }}
      />

      {/* ---------- Insert: PivotTable ---------- */}
      {showPivotDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowPivotDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(560px, 94vw)", maxHeight: "88vh", overflow: "auto" }} role="dialog" aria-modal="true" aria-label="PivotTable" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">PivotTable</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · local PivotTable</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close PivotTable" onClick={() => setShowPivotDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Table/Range</span>
                <input type="text" aria-label="PivotTable source range" value={pivotDraft.sourceRef} onChange={(e) => setPivotDraft((d) => ({ ...d, sourceRef: e.target.value }))} placeholder="A1:D10" />
              </label>
              <label className="sheet-dialog-field">
                <span>Location</span>
                <input type="text" aria-label="PivotTable location" value={pivotDraft.locationRef} onChange={(e) => setPivotDraft((d) => ({ ...d, locationRef: e.target.value }))} placeholder="E3" />
              </label>
              <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginTop: 8 }}>
                <div style={{ flex: 1, minWidth: 140, border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, padding: 6, display: "flex", flexDirection: "column", gap: 6 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: "#323130" }}>Rows</div>
                  {pivotDraft.rows.map((f, i) => (
                    <div key={i} style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 11, color: "#605e5c" }}>{f} <span style={{ cursor: "pointer", color: "#a4262c" }} onClick={() => { const n = [...pivotDraft.rows]; n.splice(i, 1); setPivotDraft((d) => ({ ...d, rows: n })); }}>{'\u00D7'}</span></div>
                  ))}
                  <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 6px", fontSize: 11, marginTop: 4 }} onClick={() => { const f = window.prompt("Row field name:"); if (f) { setPivotDraft((d) => ({ ...d, rows: [...pivotDraft.rows, f] })); } }}>Add Field</button>
                </div>
                <div style={{ flex: 1, minWidth: 140, border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, padding: 6, display: "flex", flexDirection: "column", gap: 6 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: "#323130" }}>Values</div>
                  {pivotDraft.values.map((f, i) => (
                    <div key={i} style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 11, color: "#605e5c" }}>{f} <span style={{ cursor: "pointer", color: "#a4262c" }} onClick={() => { const n = [...pivotDraft.values]; n.splice(i, 1); setPivotDraft((d) => ({ ...d, values: n })); }}>{'\u00D7'}</span></div>
                  ))}
                  <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 6px", fontSize: 11, marginTop: 4 }} onClick={() => { const f = window.prompt("Value field name:"); if (f) { setPivotDraft((d) => ({ ...d, values: [...pivotDraft.values, f] })); } }}>Add Field</button>
                </div>
              </div>
              <div className="sheet-dialog-hint">Creates a local PivotTable that summarizes the source range and writes the calculated result at Location. Fields are arranged by adding them to Rows/Values.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowPivotDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => {
                const ok = applyPivotInput({
                  sourceRef: pivotDraft.sourceRef,
                  locationRef: pivotDraft.locationRef,
                  rows: pivotDraft.rows,
                  columns: pivotDraft.columns,
                  values: pivotDraft.values,
                  filters: pivotDraft.filters,
                });
                if (ok) setShowPivotDialog(false);
              }}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Recommended PivotTables ---------- */}
      {showRecommendedPivotDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowRecommendedPivotDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(620px, 94vw)", maxHeight: "88vh", overflow: "auto" }} role="dialog" aria-modal="true" aria-label="Recommended PivotTables" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Recommended PivotTables</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · local recommendations</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowRecommendedPivotDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <div style={{ fontSize: 11, color: "#605e5c", marginBottom: 8 }}>Choose a PivotTable layout. These are computed locally from the current sheet data.</div>
              {(() => {
                const rect = selectedDataRect();
                const recs = buildPivotRecommendations(featureSource(), rect, rect.r1, rect.c2 + 2);
                if (recs.length === 0) {
                  return <div style={{ fontSize: 12, color: "#605e5c", padding: 12 }}>No tabular data in the current region. Select a range with headers and data rows, then try again.</div>;
                }
                return (
                  <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(200px, 1fr))", gap: 8, maxHeight: 300, overflowY: "auto", border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, padding: 8, background: "#faf9f8" }}>
                    {recs.map((rec, i) => (
                      <button key={i} type="button" style={{ ...ribbonBtnStyle, display: "flex", flexDirection: "column", gap: 4, alignItems: "flex-start", padding: "8px 10px", textAlign: "left" }} onClick={() => {
                        const ok = applyPivotInput({
                          sourceRef: rec.sourceRef,
                          locationRef: rec.locationRef,
                          rows: rec.rows,
                          values: rec.values,
                        });
                        if (ok) {
                          setShowRecommendedPivotDialog(false);
                          setStatus(`Applied recommended PivotTable: ${rec.name}`);
                        }
                      }}>
                        <div style={{ fontWeight: 600, color: "#323130" }}>{rec.name}</div>
                        <div style={{ fontSize: 10, color: "#605e5c" }}>Rows: {rec.rows.join(", ")} · Values: {rec.values.join(", ")}</div>
                      </button>
                    ))}
                  </div>
                );
              })()}
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => setShowRecommendedPivotDialog(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Chart ---------- */}
      {showChartInsertDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowChartInsertDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Insert Chart" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Insert Chart</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · local chart</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowChartInsertDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Chart type</span>
                <select aria-label="Chart type" value={chartInsertType} onChange={(e) => setChartInsertType(e.target.value)}>
                  {["column", "bar", "line", "area", "pie", "map"].map((ct) => <option key={ct} value={ct}>{ct.charAt(0).toUpperCase() + ct.slice(1)}</option>)}
                </select>
              </label>
              <label className="sheet-dialog-field">
                <span>Data range</span>
                <input type="text" aria-label="Chart data range" value={pivotChartDraft.sourceRef} onChange={(e) => setPivotChartDraft((d) => ({ ...d, sourceRef: e.target.value }))} placeholder="A1:D10" />
              </label>
              <label className="sheet-dialog-field">
                <span>Location</span>
                <input type="text" aria-label="Chart location" value={pivotChartDraft.locationRef} onChange={(e) => setPivotChartDraft((d) => ({ ...d, locationRef: e.target.value }))} placeholder="F3" />
              </label>
              <div className="sheet-dialog-hint">The chart is drawn from the selected range and rendered locally. Map charts show a local schematic (no online map service).</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowChartInsertDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => applyChartInsert("chart")}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: PivotChart ---------- */}
      {showPivotChartDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowPivotChartDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="PivotChart" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">PivotChart</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · chart linked to a PivotTable</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowPivotChartDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Source PivotTable range</span>
                <input type="text" aria-label="PivotChart source" value={pivotChartDraft.sourceRef} onChange={(e) => setPivotChartDraft((d) => ({ ...d, sourceRef: e.target.value }))} placeholder="A1:D10" />
              </label>
              <label className="sheet-dialog-field">
                <span>Chart type</span>
                <select aria-label="PivotChart type" value={pivotChartDraft.chartType} onChange={(e) => setPivotChartDraft((d) => ({ ...d, chartType: e.target.value }))}>
                  {["column", "bar", "line", "area", "pie"].map((ct) => <option key={ct} value={ct}>{ct.charAt(0).toUpperCase() + ct.slice(1)}</option>)}
                </select>
              </label>
              <label className="sheet-dialog-field">
                <span>Location</span>
                <input type="text" aria-label="PivotChart location" value={pivotChartDraft.locationRef} onChange={(e) => setPivotChartDraft((d) => ({ ...d, locationRef: e.target.value }))} placeholder="F3" />
              </label>
              <div className="sheet-dialog-hint">Creates a local PivotChart that summarizes the source PivotTable range.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowPivotChartDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => applyChartInsert("pivot")}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Sparklines ---------- */}
      {showSparklineDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowSparklineDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Sparklines" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Sparklines</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · tiny in-cell charts</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowSparklineDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Type</span>
                <select aria-label="Sparkline type" value={sparklineDraft.type} onChange={(e) => setSparklineDraft((d) => ({ ...d, type: e.target.value as "line" | "column" | "winloss" }))}>
                  <option value="line">Line</option>
                  <option value="column">Column</option>
                  <option value="winloss">Win/Loss</option>
                </select>
              </label>
              <label className="sheet-dialog-field">
                <span>Data range</span>
                <input type="text" aria-label="Sparkline data range" value={sparklineDraft.dataRef} onChange={(e) => setSparklineDraft((d) => ({ ...d, dataRef: e.target.value }))} placeholder="A1:A10" />
              </label>
              <label className="sheet-dialog-field">
                <span>Location range</span>
                <input type="text" aria-label="Sparkline location range" value={sparklineDraft.locationRef} onChange={(e) => setSparklineDraft((d) => ({ ...d, locationRef: e.target.value }))} placeholder="B1:B10" />
              </label>
              <div className="sheet-dialog-hint">Sparklines are tiny charts drawn inside a single row of cells, showing trends for the data range.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowSparklineDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={applySparklineInsert}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Text Box ---------- */}
      {showTextBoxDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowTextBoxDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Text Box" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Text Box</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · floating text box</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowTextBoxDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Text</span>
                <textarea aria-label="Text box text" rows={4} value={textBoxDraft.text} onChange={(e) => setTextBoxDraft((d) => ({ ...d, text: e.target.value }))} style={{ width: "100%", boxSizing: "border-box", padding: "5px 7px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
              </label>
              <div className="sheet-dialog-hint">Places a floating text box on the sheet. Position and size are relative to the grid.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowTextBoxDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => {
                const id = String(Date.now());
                pushHistory();
                updateActiveSheet({ textBoxes: [...(activeSheet.textBoxes || []), { id, text: textBoxDraft.text, fromCol: activeCellPos.col, fromRow: activeCellPos.row, toCol: activeCellPos.col + 3, toRow: activeCellPos.row + 2, style: { ...(textBoxDraft.style || {}) } }] });
                setWorkbookDirty(true);
                setShowTextBoxDialog(false);
                setStatus("Inserted text box");
              }}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Symbols ---------- */}
      {showSymbolDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowSymbolDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(560px, 94vw)", maxHeight: "88vh", overflow: "auto" }} role="dialog" aria-modal="true" aria-label="Symbol" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Symbol</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · insert a special character</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowSymbolDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <div style={{ display: "grid", gridTemplateColumns: "repeat(10, 1fr)", gap: 4, fontSize: 20 }}>
                {["©","®","™","€","£","¥","§","¶","±","×","÷","°","→","↑","↓","←","★","☆","♥","♦","♣","♠","▲","▼","◀","▶","✓","✗","⚠","⚡","💡","📊","📈","📉","🎯","🔺","🔻","⬆","⬇","⬅","➡","∑","∞","π","α","β","γ","δ","λ","σ","μ","Ω"].map((ch, i) => (
                  <button key={i} type="button" onClick={() => insertSymbolIntoCell(ch)} style={{ ...ribbonBtnStyle, padding: "6px 4px", fontSize: 18, minHeight: 36, display: "flex", alignItems: "center", justifyContent: "center" }}>{ch}</button>
                ))}
              </div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => setShowSymbolDialog(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Slicer ---------- */}
      {showSlicerDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowSlicerDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Slicer" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Slicer</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · filter a table or PivotTable</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowSlicerDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Source</span>
                <input type="text" aria-label="Slicer source" value={slicerDraft.source} onChange={(e) => setSlicerDraft((d) => ({ ...d, source: e.target.value }))} placeholder="Table1 or PivotTable1" />
              </label>
              <label className="sheet-dialog-field">
                <span>Field</span>
                <input type="text" aria-label="Slicer field" value={slicerDraft.field} onChange={(e) => setSlicerDraft((d) => ({ ...d, field: e.target.value }))} placeholder="Category" />
              </label>
              <div className="sheet-dialog-hint">A slicer adds button filters for a field. Choose distinct values to filter the source table locally; leave all unselected to show every row.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowSlicerDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => {
                const source = slicerDraft.source.trim() || rectToRef(selectedDataRect());
                const rect = resolveSourceRect(source);
                if (!rect) {
                  setStatus("Slicer: enter a valid table, PivotTable, or range such as A1:C10");
                  return;
                }
                const field = slicerDraft.field.trim();
                if (!field) {
                  setStatus("Slicer: enter a field name");
                  return;
                }
                const headers = getFieldNames(featureSource(), rect);
                if (!headers.some((h) => h.trim().toLowerCase() === field.toLowerCase())) {
                  setStatus(`Slicer field "${field}" not found. Available fields: ${headers.join(", ") || "none"}`);
                  return;
                }
                const id = String(Date.now());
                const fromCol = rect.c2 + 2;
                const fromRow = rect.r1;
                pushHistory();
                updateActiveSheet({
                  slicers: [
                    ...(activeSheet.slicers || []),
                    {
                      id,
                      name: `Slicer${(activeSheet.slicers?.length || 0) + 1}`,
                      source,
                      field,
                      items: [],
                      fromCol,
                      fromRow,
                      toCol: fromCol + 3,
                      toRow: fromRow + 5,
                    },
                  ],
                });
                setWorkbookDirty(true);
                setShowSlicerDialog(false);
                setStatus(`Inserted slicer for ${field} from ${source}`);
              }}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Timeline ---------- */}
      {showTimelineDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowTimelineDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Timeline" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Timeline</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · filter by date</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowTimelineDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Source</span>
                <input type="text" aria-label="Timeline source" value={timelineDraft.source} onChange={(e) => setTimelineDraft((d) => ({ ...d, source: e.target.value }))} placeholder="Table1" />
              </label>
              <label className="sheet-dialog-field">
                <span>Date field</span>
                <input type="text" aria-label="Timeline date field" value={timelineDraft.field} onChange={(e) => setTimelineDraft((d) => ({ ...d, field: e.target.value }))} placeholder="Date" />
              </label>
              <div className="sheet-dialog-hint">A timeline filters date fields interactively. Set a start and end date in the timeline card to filter the source table locally.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowTimelineDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => {
                const source = timelineDraft.source.trim() || rectToRef(selectedDataRect());
                const rect = resolveSourceRect(source);
                if (!rect) {
                  setStatus("Timeline: enter a valid table, PivotTable, or range such as A1:C10");
                  return;
                }
                const field = timelineDraft.field.trim();
                if (!field) {
                  setStatus("Timeline: enter a date field name");
                  return;
                }
                const headers = getFieldNames(featureSource(), rect);
                if (!headers.some((h) => h.trim().toLowerCase() === field.toLowerCase())) {
                  setStatus(`Timeline field "${field}" not found. Available fields: ${headers.join(", ") || "none"}`);
                  return;
                }
                const id = String(Date.now());
                const fromCol = rect.c2 + 2;
                const fromRow = rect.r1 + 1;
                pushHistory();
                updateActiveSheet({
                  timelines: [
                    ...(activeSheet.timelines || []),
                    {
                      id,
                      name: `Timeline${(activeSheet.timelines?.length || 0) + 1}`,
                      source,
                      field,
                      fromCol,
                      fromRow,
                      toCol: fromCol + 5,
                      toRow: fromRow + 3,
                    },
                  ],
                });
                setWorkbookDirty(true);
                setShowTimelineDialog(false);
                setStatus(`Inserted timeline for ${field} from ${source}`);
              }}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Checkbox ---------- */}
      {showCheckboxDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowCheckboxDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(460px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Checkbox" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Checkbox</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · insert a checkbox</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowCheckboxDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Label</span>
                <input type="text" aria-label="Checkbox label" value={checkboxDraft.label} onChange={(e) => setCheckboxDraft((d) => ({ ...d, label: e.target.value }))} placeholder="Completed" />
              </label>
              <label className="sheet-dialog-check">
                <input type="checkbox" checked={checkboxDraft.checked} onChange={(e) => setCheckboxDraft((d) => ({ ...d, checked: e.target.checked }))} />
                Checked by default
              </label>
              <div className="sheet-dialog-hint">Places a checkbox in the active cell. Clicking it toggles between checked and unchecked.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowCheckboxDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => {
                const id = String(Date.now());
                const key = `${activeCellPos.row}_${activeCellPos.col}`;
                pushHistory();
                const nextCheckboxes = [...(activeSheet.checkboxes || []), { id, checked: checkboxDraft.checked, row: activeCellPos.row, col: activeCellPos.col, label: checkboxDraft.label || undefined }];
                const nextEdits = { ...activeSheet.edits, [key]: checkboxDraft.checked ? "TRUE" : "FALSE" };
                const nextFormulas = { ...(activeSheet.formulas || {}) };
                delete nextFormulas[key];
                updateActiveSheet({ checkboxes: nextCheckboxes, edits: nextEdits, formulas: nextFormulas });
                syncCellBarFromPatch({ edits: nextEdits, formulas: nextFormulas }, activeCellPos.row, activeCellPos.col);
                setWorkbookDirty(true);
                setShowCheckboxDialog(false);
                setStatus("Inserted checkbox");
              }}>OK</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Forms ---------- */}
      {showFormsDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowFormsDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Forms" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Forms</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · local form controls</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close" onClick={() => setShowFormsDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                {["button", "dropdown", "list"].map((kind) => (
                  <button key={kind} type="button" onClick={() => {
                    const id = String(Date.now());
                    pushHistory();
                    updateActiveSheet({ formControls: [...(activeSheet.formControls || []), { id, kind: kind as "button" | "dropdown" | "list", label: kind.charAt(0).toUpperCase() + kind.slice(1), fromCol: activeCellPos.col, fromRow: activeCellPos.row, toCol: activeCellPos.col + 4, toRow: activeCellPos.row + 2 }] });
                    setWorkbookDirty(true);
                    setShowFormsDialog(false);
                    setStatus(`Inserted ${kind} form control`);
                  }} style={{ ...ribbonBtnStyle, padding: "10px 14px", minHeight: 44 }}>{kind.charAt(0).toUpperCase() + kind.slice(1)}</button>
                ))}
              </div>
              <div className="sheet-dialog-hint">Form controls are local UI elements placed on the sheet. They do not connect to any cloud service.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => setShowFormsDialog(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Insert: Shapes ---------- */}
      {showShapeDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 204, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowShapeDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(440px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Shapes" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Shapes</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · insert a shape at the active cell</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Shapes" onClick={() => setShowShapeDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 8 }}>
                {([
                  ["rect", "Rectangle"],
                  ["oval", "Oval"],
                  ["line", "Line"],
                  ["arrow", "Arrow"],
                ] as Array<[ShapeDefinition["kind"], string]>).map(([kind, label]) => (
                  <button key={kind} type="button" onClick={() => insertShape(kind)} title={`Insert ${label}`} style={{ ...ribbonBtnStyle, flexDirection: "column", gap: 6, padding: "12px 6px", minHeight: 76, alignItems: "center" }}>
                    <svg width="40" height="28" viewBox="0 0 40 28" aria-hidden="true">
                      {kind === "rect" && <rect x="5" y="4" width="30" height="20" rx="2" fill={t.accentSoft} stroke={t.accent} strokeWidth="2" />}
                      {kind === "oval" && <ellipse cx="20" cy="14" rx="15" ry="10" fill={t.accentSoft} stroke={t.accent} strokeWidth="2" />}
                      {kind === "line" && <line x1="4" y1="24" x2="36" y2="4" stroke={t.accent} strokeWidth="2.5" strokeLinecap="round" />}
                      {kind === "arrow" && <><line x1="4" y1="24" x2="34" y2="6" stroke={t.accent} strokeWidth="2.5" strokeLinecap="round" /><polygon points="36,4 25,6 31,13" fill={t.accent} /></>}
                    </svg>
                    <span style={{ fontSize: 11 }}>{label}</span>
                  </button>
                ))}
              </div>
              <div className="sheet-dialog-hint">Shapes float above the grid and can be removed with the × button. Icons, 3D models and SmartArt are unavailable in this local build.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => setShowShapeDialog(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Draw: Ink Help ---------- */}
      {showInkHelp && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 206, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowInkHelp(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Ink Help" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Ink Help</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · local drawing tools</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Ink Help" onClick={() => setShowInkHelp(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body" style={{ fontSize: 12, color: "#323130", lineHeight: 1.65 }}>
              <ul style={{ margin: "0 0 8px 18px", padding: 0 }}>
                <li><strong>Pen / Highlighter / Eraser</strong>: choose ink color and width on the Draw tab, then draw on the Drawing Canvas or use the pen controls there.</li>
                <li><strong>Ink to Shape</strong>: converts the latest ink stroke into a rectangle, oval, line or arrow placed over the grid.</li>
                <li><strong>Ink to Math</strong>: locally recognizes simple strokes and lets you edit/insert the formula into the active cell.</li>
                <li><strong>Ink Replay</strong>: replays the ink strokes progressively on the canvas.</li>
                <li><strong>Undo</strong>: Ctrl+Z or the Draw tab Undo button removes the last ink stroke or sheet change.</li>
              </ul>
              <div className="sheet-dialog-hint">Ink is stored locally with the sheet. No cloud handwriting service is used.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowInkHelp(false)}>Close</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={() => { setShowInkHelp(false); setShowDrawingCanvas(true); }}>Open Drawing Canvas</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Draw: Ink to Math result ---------- */}
      {inkMathOpen && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 206, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setInkMathOpen(false)}>
          <div className="sheet-dialog" style={{ width: "min(440px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Ink to Math" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Ink to Math</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · insert into {activeCellRef}</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Ink to Math" onClick={() => setInkMathOpen(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <label className="sheet-dialog-field">
                <span>Recognized expression (editable)</span>
                <input type="text" aria-label="Ink math expression" value={inkMathText} onChange={(e) => setInkMathText(e.target.value)} placeholder="e.g. 1+1 or =SUM(A1:A3)" />
              </label>
              <div className="sheet-dialog-hint">Recognition happens locally from the ink strokes. Edit the expression before inserting; arithmetic expressions are inserted as formulas.</div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setInkMathOpen(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={insertInkMathResult}>Insert into {activeCellRef}</button>
            </div>
          </div>
        </div>
      )}

      {/* ---------- Draw: Ink canvas ---------- */}
      {showDrawingCanvas && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 205, background: "rgba(0,0,0,0.35)", display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setShowDrawingCanvas(false)}>
          <div className="sheet-dialog" style={{ width: "min(700px, 96vw)", height: "min(520px, 90vh)", display: "flex", flexDirection: "column", overflow: "hidden" }} role="dialog" aria-modal="true" aria-label="Drawing Canvas" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header" style={{ flexShrink: 0, padding: "10px 14px", borderBottom: `1px solid ${BORDER_STRONG}`, background: "#faf9f8", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
              <div>
                <div className="sheet-dialog-title">Drawing Canvas</div>
                <div className="sheet-dialog-subtitle">{activeSheet.name} · draw ink on the sheet</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Drawing Canvas" onClick={() => setShowDrawingCanvas(false)}><Icon name="close" size={13} /></button>
            </div>
            <div style={{ flex: 1, position: "relative", background: "#ffffff", overflow: "hidden", display: "flex", alignItems: "center", justifyContent: "center" }}>
              <canvas
                id="drawing-canvas"
                ref={drawingCanvasRef}
                width={700}
                height={400}
                style={{ width: "100%", height: "100%", display: "block", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, touchAction: "none", cursor: drawingTool === "eraser" ? "cell" : "crosshair" }}
                onPointerDown={(e) => {
                  e.preventDefault();
                  const el = e.currentTarget as HTMLCanvasElement;
                  el.setPointerCapture?.(e.pointerId);
                  const rect = el.getBoundingClientRect();
                  const point = {
                    x: Math.min(1, Math.max(0, (e.clientX - rect.left) / Math.max(1, rect.width))),
                    y: Math.min(1, Math.max(0, (e.clientY - rect.top) / Math.max(1, rect.height))),
                  };
                  drawingPointsRef.current = [point];
                  setDrawingPoints([point]);
                  setDrawingInProgress(true);
                  setReplayProgress(null);
                }}
                onPointerMove={(e) => {
                  if (drawingPointsRef.current.length === 0) return;
                  const rect = (e.currentTarget as HTMLCanvasElement).getBoundingClientRect();
                  const point = {
                    x: Math.min(1, Math.max(0, (e.clientX - rect.left) / Math.max(1, rect.width))),
                    y: Math.min(1, Math.max(0, (e.clientY - rect.top) / Math.max(1, rect.height))),
                  };
                  drawingPointsRef.current = [...drawingPointsRef.current, point];
                  setDrawingPoints(drawingPointsRef.current);
                }}
                onPointerUp={() => {
                  if (drawingPointsRef.current.length === 0) return;
                  finishInkStroke();
                }}
                onPointerCancel={() => {
                  drawingPointsRef.current = [];
                  setDrawingPoints([]);
                  setDrawingInProgress(false);
                }}
              />
              <div style={{ position: "absolute", bottom: 10, left: 10, right: 10, display: "flex", gap: 6, justifyContent: "center", flexWrap: "wrap" }}>
                <button type="button" onClick={() => setDrawingTool("pen")} style={{ ...ribbonBtnStyle, padding: "4px 10px", fontSize: 11, background: drawingTool === "pen" ? t.accentSoft : "#fff", borderColor: drawingTool === "pen" ? t.accent : BORDER_STRONG, color: drawingTool === "pen" ? t.accentText : "#323130" }}><Icon name="draw-pen" size={13} />Pen</button>
                <button type="button" onClick={() => setDrawingTool("highlighter")} style={{ ...ribbonBtnStyle, padding: "4px 10px", fontSize: 11, background: drawingTool === "highlighter" ? t.accentSoft : "#fff", borderColor: drawingTool === "highlighter" ? t.accent : BORDER_STRONG, color: drawingTool === "highlighter" ? t.accentText : "#323130" }}><Icon name="draw-highlighter" size={13} />Highlighter</button>
                <button type="button" onClick={() => setDrawingTool("eraser")} style={{ ...ribbonBtnStyle, padding: "4px 10px", fontSize: 11, background: drawingTool === "eraser" ? t.accentSoft : "#fff", borderColor: drawingTool === "eraser" ? t.accent : BORDER_STRONG, color: drawingTool === "eraser" ? t.accentText : "#323130" }}><Icon name="draw-eraser" size={13} />Eraser</button>
                <input type="color" value={drawingColor} onChange={(e) => setDrawingColor(e.target.value)} style={{ width: 26, height: 26, border: "none", borderRadius: 3, cursor: "pointer" }} />
                <label style={{ fontSize: 11, color: "#605e5c", display: "flex", alignItems: "center", gap: 4 }}>Width <input type="range" min={1} max={8} step={1} value={drawingWidth} onChange={(e) => setDrawingWidth(Number(e.target.value))} style={{ width: 80 }} /></label>
                <button type="button" onClick={() => { if (activeInkStrokes().length === 0) { setStatus("No ink strokes to replay"); return; } setReplayProgress(0); setStatus("Replaying ink strokes..."); }} style={{ ...ribbonBtnStyle, padding: "4px 10px", fontSize: 11 }}><Icon name="draw-ink-replay" size={13} />Replay</button>
                <button type="button" onClick={handleUndo} disabled={history.length === 0} style={{ ...ribbonBtnStyle, padding: "4px 10px", fontSize: 11 }}><Icon name="undo" size={13} />Undo</button>
                <button type="button" onClick={() => {
                  const existing = activeSheet.drawings || [];
                  const remaining = existing.filter((d) => d.sheetIdx !== activeSheetIdx);
                  if (remaining.length === existing.length) { setStatus("No ink strokes to clear on this sheet"); return; }
                  pushHistory();
                  updateActiveSheet({ drawings: remaining });
                  setWorkbookDirty(true);
                  setStatus("Cleared ink strokes on this sheet");
                }} style={{ ...ribbonBtnStyle, padding: "4px 10px", fontSize: 11, color: "#a4262c" }}>Clear All</button>
                <button type="button" onClick={() => { setShowDrawingCanvas(false); setStatus("Drawing canvas closed"); }} style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }}>Done</button>
              </div>
            </div>
          </div>
        </div>
      )}

      <div className="formula-bar" style={{ display: "flex", alignItems: "center", backgroundColor: "#ffffff", borderBottom: `1px solid ${BORDER_STRONG}`, padding: "5px 10px", gap: 8, flexShrink: 0 }}>
        <div className="formula-name-box" style={{ position: "relative", width: 112, flexShrink: 0 }} onClick={(e) => e.stopPropagation()}>
          <div style={{ display: "flex", alignItems: "stretch", border: `1px solid ${BORDER_STRONG}`, borderRadius: 0, backgroundColor: "#ffffff", height: 28, boxSizing: "border-box" }} title={activeCellPreview ? `${activeCellRef}: ${activeCellPreview}` : activeCellRef}>
            <input
              type="text"
              data-sheet-name-box="true"
              value={nameBoxValue}
              onChange={(e) => setNameBoxValue(e.target.value)}
              onFocus={(e) => { e.currentTarget.select(); setNameBoxOpen(true); }}
              onKeyDown={(e) => {
                if (e.key === "Enter") {
                  e.preventDefault();
                  void navigateToRef(nameBoxValue);
                  e.currentTarget.blur();
                } else if (e.key === "Escape") {
                  setNameBoxValue(activeCellRef);
                  setNameBoxOpen(false);
                  e.currentTarget.blur();
                }
              }}
              style={{ flex: 1, minWidth: 0, width: 82, border: "none", outline: "none", padding: "4px 6px", fontSize: 12, textAlign: "center", fontWeight: 500, color: "#323130", background: "transparent" }}
            />
            <button
              type="button"
              onClick={() => setNameBoxOpen((v) => !v)}
              style={{ width: 24, border: "none", borderLeft: `1px solid ${BORDER}`, background: "#faf9f8", cursor: "pointer", color: "#605e5c", fontSize: 10, padding: 0 }}
              title="Named ranges"
            >
              ▾
            </button>
          </div>
          {nameBoxOpen && (
            <div style={{ position: "absolute", top: "100%", left: 0, zIndex: 130, marginTop: 2, background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, boxShadow: "0 4px 14px rgba(0,0,0,0.16)", minWidth: 240, maxHeight: 260, overflowY: "auto", padding: 4 }}>
              {namedRanges.length === 0 ? (
                <div style={{ padding: "8px 10px", fontSize: 11, color: "#777" }}>No named ranges. Use Formulas → Define Name.</div>
              ) : namedRanges.map((n) => (
                <button
                  key={n.name}
                  type="button"
                  onClick={() => void navigateToRef(n.name)}
                  style={{ display: "flex", flexDirection: "column", alignItems: "flex-start", width: "100%", padding: "6px 10px", border: "none", background: "transparent", cursor: "pointer", fontSize: 12, color: "#222", textAlign: "left" }}
                  onMouseEnter={(e) => (e.currentTarget.style.background = "#f3f2f1")}
                  onMouseLeave={(e) => (e.currentTarget.style.background = "transparent")}
                >
                  <span style={{ fontWeight: 600 }}>{n.name}</span>
                  <span style={{ fontSize: 10.5, color: "#777" }}>{n.refersTo}</span>
                </button>
              ))}
              <div style={{ borderTop: `1px solid ${BORDER}`, marginTop: 4, paddingTop: 4 }}>
                <button
                  type="button"
                  onClick={() => { setNameBoxOpen(false); setShowNameManager(true); }}
                  style={{ width: "100%", padding: "6px 10px", border: "none", background: "transparent", cursor: "pointer", fontSize: 12, color: t.accentText, textAlign: "left", fontWeight: 600 }}
                >
                  Name Manager...
                </button>
              </div>
            </div>
          )}
        </div>
        <div style={{ width: 1, alignSelf: "stretch", background: BORDER }} />
        <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "0 4px", color: "#666" }}>
          <span style={{ fontFamily: "Cambria, Georgia, serif", fontStyle: "italic", fontWeight: 700, fontSize: 15, color: "#605e5c" }}>fx</span>
        </div>
        <div className="formula-input-wrap" style={{ position: "relative", flex: 1, minWidth: 60, display: "flex" }}>
          <input
            ref={formulaInputRef}
            type="text"
            data-sheet-formula-input="true"
            value={appMode === "workbook" ? cellInput : activeSheet.sql}
            onChange={(e) => {
              const value = e.target.value;
              if (appMode === "workbook") setCellInput(value);
              else updateActiveSheet({ sql: value });
              updateFunctionSuggestions(value, e.target.selectionStart ?? value.length);
            }}
            onKeyDown={handleFormulaKeyDown}
            onKeyUp={(e) => {
              if (["ArrowDown", "ArrowUp", "Enter", "Tab", "Escape"].includes(e.key)) return;
              updateFunctionSuggestions(e.currentTarget.value, e.currentTarget.selectionStart ?? e.currentTarget.value.length);
            }}
            onClick={(e) => updateFunctionSuggestions(e.currentTarget.value, e.currentTarget.selectionStart ?? e.currentTarget.value.length)}
            onFocus={(e) => {
              setFormulaFocused(true);
              const draft = inlineDraftRef.current;
              if (isGridEditing()) {
                // Take over the in-progress inline draft in the formula bar. The draft
                // was mirrored into cellInput while typing; cancel the grid editor so
                // there is only one active editor and keep the draft text intact.
                const nextValue = draft?.value ?? e.currentTarget.value;
                gridApiRef.current.stopEditing(true);
                setCellInput(nextValue);
                updateFunctionSuggestions(nextValue, nextValue.length);
                if (e.currentTarget.value !== nextValue) {
                  window.setTimeout(() => {
                    const el = formulaInputRef.current;
                    if (!el || document.activeElement !== el) return;
                    try { el.setSelectionRange(nextValue.length, nextValue.length); } catch { /* ignore */ }
                  }, 0);
                }
                return;
              }
              updateFunctionSuggestions(e.currentTarget.value, e.currentTarget.selectionStart ?? e.currentTarget.value.length);
            }}
            onBlur={() => {
              setFormulaFocused(false);
              window.setTimeout(() => setShowFunctionSuggestions(false), 150);
            }}
            placeholder={appMode === "workbook" ? "Edit cell value or formula (=SUM(A:A))..." : "Enter SQL or formula (=SUM(C1:C20), =AVG(price))..."}
            style={{ flex: 1, minWidth: 60, padding: "5px 8px", fontFamily: "Consolas, 'SF Mono', monospace", fontSize: 12, border: "none", outline: "none", background: "transparent", color: "#201f1e" }}
            autoComplete="off"
            spellCheck={false}
          />
          {showFunctionSuggestions && functionSuggestions.length > 0 && (
            <div className="formula-suggestions" role="listbox" aria-label="Formula function suggestions">
              {functionSuggestions.map((fn, idx) => (
                <button
                  key={fn.name}
                  type="button"
                  role="option"
                  aria-selected={idx === suggestionIdx}
                  className={`formula-suggestion${idx === suggestionIdx ? " active" : ""}`}
                  onMouseDown={(e) => e.preventDefault()}
                  onMouseEnter={() => setSuggestionIdx(idx)}
                  onClick={() => acceptFunctionSuggestion(fn)}
                >
                  <span className="formula-suggestion-top">
                    <span className="formula-suggestion-name">{fn.name}</span>
                    <span className="formula-suggestion-category">{fn.category}</span>
                  </span>
                  <span className="formula-suggestion-sig">{fn.signature}</span>
                  <span className="formula-suggestion-desc">{fn.description}</span>
                </button>
              ))}
              <div className="formula-suggestions-hint">↑↓ navigate · Enter/Tab insert · Esc dismiss</div>
            </div>
          )}
        </div>
        {formulaResult && (
          <div
            className="formula-result-chip"
            title={formulaResult}
            style={{
              background: t.accentSoft,
              color: t.accentText,
              border: `1px solid ${t.accent}33`,
              borderRadius: 3,
              padding: "2px 5px 2px 7px",
              fontSize: 11,
              display: "inline-flex",
              alignItems: "center",
              gap: 4,
              minWidth: 0,
              maxWidth: "26vw",
              flexShrink: 1,
              whiteSpace: "nowrap",
            }}
          >
            <span style={{ overflow: "hidden", textOverflow: "ellipsis", minWidth: 0 }}><strong>Formula Result:</strong> {formulaResult}</span>
            <button
              type="button"
              aria-label="Dismiss formula result"
              title="Dismiss formula result"
              onClick={() => setFormulaResult(null)}
              style={{ border: "none", background: "transparent", color: "inherit", cursor: "pointer", flexShrink: 0, padding: "0 2px", fontSize: 13, lineHeight: 1 }}
            >
              ×
            </button>
          </div>
        )}
        <button className="formula-apply-btn" type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent, minWidth: 64, justifyContent: "center" }} onClick={() => {
          if (appMode === "workbook") {
            if (isGridEditing()) gridApiRef.current?.stopEditing(true);
            commitCellInput();
          } else {
            void runPage(0, limit, activeSheet.sql, activeSheet.sort);
          }
        }} disabled={busy}>{appMode === "workbook" ? "Apply" : "Run"}</button>
      </div>

      {showFindReplace && (
        <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "4px 10px", background: "#faf9f8", borderBottom: `1px solid ${BORDER}`, fontSize: 12, flexShrink: 0 }}>
          <input type="text" value={findText} onChange={(e) => setFindText(e.target.value)} placeholder="Find..." style={{ padding: "3px 6px", border: `1px solid ${BORDER}`, borderRadius: 2 }} />
          <input type="text" value={replaceText} onChange={(e) => setReplaceText(e.target.value)} placeholder="Replace with..." style={{ padding: "3px 6px", border: `1px solid ${BORDER}`, borderRadius: 2 }} />
          <button type="button" style={ribbonBtnStyle} onClick={() => {
            if (!findText) return;
            const norm = normalizeResult(rawResult);
            const totalCols = norm.columns.length;
            const totalRowsCount = norm.rows.length;
            const start = activeCellPos.row * totalCols + activeCellPos.col + 1;
            for (let i = 0; i < totalRowsCount * totalCols; i++) {
              const idx = (start + i) % (totalRowsCount * totalCols);
              const r = Math.floor(idx / totalCols);
              const c = idx % totalCols;
              const key = `${r}_${c}`;
              const val = key in activeSheet.edits ? activeSheet.edits[key] : norm.rows[r]?.[c];
              if (val !== null && val !== undefined && String(val).toLowerCase().includes(findText.toLowerCase())) {
                setActiveCellPos({ row: r, col: c });
                setActiveCellRef(`${colIndexToLetter(c)}${r + activeSheet.offset + 1}`);
                setSelectionRange(null);
                setAnchorCell({ row: r, col: c });
                const gridRow = gridIndexForSheetRow(r);
                gridApiRef.current?.ensureIndexVisible?.(gridRow);
                gridApiRef.current?.ensureColumnVisible?.(`c_${c}`);
                gridApiRef.current?.setFocusedCell?.(gridRow, `c_${c}`);
                setStatus(`Found "${findText}" at ${colIndexToLetter(c)}${r + activeSheet.offset + 1}`);
                return;
              }
            }
            setStatus(`"${findText}" not found`);
          }}>Find Next</button>
          <button type="button" style={ribbonBtnStyle} onClick={handleReplaceAll}>Replace All</button>
          <button type="button" style={ribbonBtnStyle} onClick={() => setShowFindReplace(false)}>Close</button>
        </div>
      )}

      {showSchemaBar && datasetInfo && (
        <div className="schema-bar" style={{ background: "#f8f9fa", borderBottom: `1px solid ${BORDER}`, padding: "6px 10px", fontSize: 12, flexShrink: 0 }}>
          <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
            <strong>{appMode === "workbook" ? "Sheet Columns:" : "Dataset Schema:"}</strong>
            {datasetInfo.rowCount !== null && <span>Rows: {datasetInfo.rowCount.toLocaleString()}</span>}
            {datasetInfo.columns.length > 0 && <span>Columns ({datasetInfo.columns.length}):</span>}
          </div>
          {datasetInfo.columns.length > 0 && (
            <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginTop: 4 }}>
              {datasetInfo.columns.map((col, idx) => (
                <span key={`${col.name}-${idx}`} style={{ background: "#fff", border: "1px solid #d0d7de", borderRadius: 3, padding: "2px 6px", fontFamily: "monospace" }}>
                  {showLetters ? `${colIndexToLetter(idx)}:` : ""}{col.name}{col.data_type ? `: ${col.data_type}` : ""}
                </span>
              ))}
            </div>
          )}
          {datasetInfo.rawText && <div style={{ marginTop: 4, fontFamily: "monospace" }}>{datasetInfo.rawText}</div>}
        </div>
      )}

      {error && (
        <div style={{ background: "#fee", color: "#900", padding: "6px 12px", borderBottom: "1px solid #f1bbbf", display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 12, flexShrink: 0 }}>
          <pre style={{ margin: 0, whiteSpace: "pre-wrap", flex: 1, fontSize: 12 }}>{error}</pre>
          <button type="button" onClick={() => setError(null)} style={{ padding: "2px 8px", cursor: "pointer" }}>Dismiss</button>
        </div>
      )}

      {showChart && (
        <div style={{ background: "#ffffff", borderBottom: `1px solid ${BORDER}`, padding: "8px 14px", flexShrink: 0 }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, marginBottom: 4 }}>
            <div style={{ fontSize: 12, fontWeight: 600, color: "#323130" }}>
              {chartType.charAt(0).toUpperCase() + chartType.slice(1)} Chart
              {chartBars.length > 0 ? ` — ${columns[activeCellPos.col]?.name ?? colIndexToLetter(activeCellPos.col)} (first ${chartBars.length} rows)` : ""}
            </div>
            <div style={{ display: "flex", gap: 4 }}>
              {(["column", "bar", "line", "area", "pie"] as ChartType[]).map((ct) => (
                <button key={ct} type="button" onClick={() => setChartType(ct)} style={{ ...(chartType === ct ? activeBtnStyle : ribbonBtnStyle), padding: "2px 8px", minHeight: 22, fontSize: 11 }}>
                  {ct.charAt(0).toUpperCase() + ct.slice(1)}
                </button>
              ))}
              <button type="button" onClick={() => setShowChart(false)} style={{ ...ribbonBtnStyle, padding: "2px 8px", minHeight: 22, fontSize: 11 }}>Hide</button>
            </div>
          </div>
          {chartBars.length > 0 ? (
            <ChartSvg type={chartType} bars={chartBars} accent={t.accent} />
          ) : (
            <div style={{ fontSize: 12, color: "#777", padding: "18px 4px" }}>
              No numeric data in the selected column to chart. Click a column with numbers and try again.
            </div>
          )}
        </div>
      )}

      <div className="app-main" style={{ display: "flex", flex: 1, minHeight: 0, overflow: "hidden", background: "#ffffff" }}>
        <div className="grid-wrap" ref={gridWrapRef} style={{ flex: 1, minWidth: 0, minHeight: 0, position: "relative", background: "#ffffff" }} onDoubleClick={handleGridDoubleClick} onContextMenu={(e) => {
          // fallback: show menu at pointer if we have an active cell
          if ((e.target as HTMLElement)?.closest?.(".ag-root") && !(e.target as HTMLElement)?.closest?.(".ag-cell")) {
            e.preventDefault();
            setContextMenu({ x: e.clientX, y: e.clientY, row: activeCellPos.row, col: activeCellPos.col, kind: "cell" });
          }
        }}>
          <div style={{ position: "absolute", inset: 0, background: "#ffffff", ...( { zoom: zoom / 100 } as any) }}>
            <AgGridReact
              key={`${activeSheetIdx}-${gridEpoch}`}
              animateRows={false}
              columnDefs={columnDefs}
              defaultColDef={defaultColDef}
              enableCellTextSelection={true}
              enableCellSpan={true}
              enterNavigatesVerticallyAfterEdit={true}
              loading={gridLoading}
              overlayLoadingTemplate={'<div style="display:flex;align-items:center;justify-content:center;height:100%;width:100%;font-size:13px;color:#605e5c;"><span style="padding:10px 16px;background:#fff;border:1px solid #e1dfdd;border-radius:4px;box-shadow:0 2px 8px rgba(0,0,0,0.08);">Loading…</span></div>'}
              onGridReady={(e) => { gridApiRef.current = e.api; }}
              onFirstDataRendered={() => updateFillHandle()}
              onBodyScroll={() => window.requestAnimationFrame(updateFillHandle)}
              onColumnResized={(e) => {
                if (!e.finished || !e.column) return;
                // Flex layout recalculates column widths when freezing panes, resizing the window,
                // or showing/hiding the Copilot pane. Only user drags (and explicit auto-fit) should
                // update persisted widths and create undo history.
                if (e.source !== "uiColumnResized" && e.source !== "autosizeColumns") return;
                const colId = e.column.getColId?.();
                if (!colId || !colId.startsWith("c_")) return;
                const idx = Number(colId.slice(2));
                const colName = columns[idx]?.name || colId;
                const width = Math.round(e.column.getActualWidth?.() ?? 120);
                if (width > 0) {
                  pushHistory();
                  updateActiveSheet({ colWidths: { ...(activeSheet.colWidths || {}), [colName]: width } });
                  if (appMode === "workbook") setWorkbookDirty(true);
                }
              }}
              enableRowPinning={true}
              isRowPinned={isRowPinned}
              getRowStyle={getRowStyle}
              getRowHeight={getRowHeight}
              onCellClicked={handleCellClicked}
              onCellMouseDown={(e) => {
                const colId = e.column?.getColId?.();
                if (colId !== "__rowIndex") return;
                const rowIdx = gridRowIndex(e.node) ?? e.rowIndex;
                if (rowIdx != null) {
                  const shift = (e.event as MouseEvent | undefined)?.shiftKey;
                  const anchorRow = shift && selectionKind === "rows" && anchorCell ? anchorCell.row : (shift && selectionRange ? selectionRange.r1 : rowIdx);
                  selectRowRange(anchorRow, rowIdx);
                  startRowHeaderDrag(anchorRow);
                }
              }}
              onCellFocused={handleGridCellFocused}
              onCellEditingStarted={handleCellEditingStarted}
              onCellEditingStopped={handleCellEditingStopped}
              onCellContextMenu={(e) => {
                const colId = e.column?.getColId?.() || "";
                const ev = e.event as MouseEvent | undefined;
                if (ev) ev.preventDefault?.();
                const ctxRowIdx = gridRowIndex(e.node) ?? e.rowIndex;
                if (colId.startsWith("c_") && ctxRowIdx != null) {
                  let colIdx = Number(colId.slice(2));
                  let rowIdx = ctxRowIdx;
                  if (appMode === "workbook") {
                    const merge = findMergeAt(activeSheet.merges || [], rowIdx, colIdx);
                    if (merge) { rowIdx = merge.r1; colIdx = merge.c1; }
                  }
                  const key = `${rowIdx}_${colIdx}`;
                  const meta = activeSheet.styles[key];
                  const formula = (activeSheet.formulas || {})[key];
                  const norm = normalizeResult(rawResult);
                  const rawVal = key in activeSheet.edits ? activeSheet.edits[key] : norm.rows[rowIdx]?.[colIdx];
                  setAnchorCell({ row: rowIdx, col: colIdx });
                  setSelectionRange(null);
                  setSelectionKind("cells");
                  setCtrlAArmed(null);
                  setActiveCellPos({ row: rowIdx, col: colIdx });
                  setActiveCellRef(`${colIndexToLetter(colIdx)}${rowIdx + activeSheet.offset + 1}`);
                  setActiveCellPreview(formula ? String(formula) : formatCellValue(rawVal, meta));
                  setCellInput(formula ? String(formula) : (rawVal === null || rawVal === undefined ? "" : String(rawVal)));
                  if (formula) setFormulaResult(`${formula}  ->  ${formatCellValue(rawVal, meta)}`);
                  else setFormulaResult(null);
                  if (ev) setContextMenu({ x: ev.clientX, y: ev.clientY, row: rowIdx, col: colIdx, kind: "cell" });
                } else if (ctxRowIdx != null) {
                  // row number/header area
                  const rowIdx = ctxRowIdx;
                  setActiveCellPos((p) => ({ row: rowIdx, col: p.col }));
                  setActiveCellRef(`${colIndexToLetter(activeCellPos.col)}${rowIdx + activeSheet.offset + 1}`);
                  if (ev) setContextMenu({ x: ev.clientX, y: ev.clientY, row: rowIdx, col: activeCellPos.col, kind: "row" });
                }
              }}
              onCellValueChanged={handleCellValueChanged}
              quickFilterText={quickFilter}
              rowData={rowData}
              theme={excelTheme}
            />
          </div>
          {appMode === "workbook" && activeSheet.loaded === false && (
            <div className="sheet-loading-overlay" role="status" aria-live="polite">
              {activeSheet.loadError ? (
                <div className="sheet-loading-card">
                  <div style={{ fontWeight: 600, color: "#a4262c", marginBottom: 4 }}>Could not load “{activeSheet.name}”</div>
                  <div style={{ fontSize: 11, color: "#605e5c", marginBottom: 10, maxWidth: 360, textAlign: "center", wordBreak: "break-word" }}>{activeSheet.loadError}</div>
                  <button
                    type="button"
                    style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }}
                    onClick={() => { if (workbookPath) void loadSheetAtIndex(workbookPath, activeSheetIdx, loadSessionRef.current); }}
                  >
                    Retry
                  </button>
                </div>
              ) : (
                <div className="sheet-loading-card">
                  <div className="sheet-loading-spinner" style={{ borderTopColor: t.accent, borderRightColor: t.accent }} />
                  <div style={{ fontWeight: 600, color: "#323130", fontSize: 13 }}>Loading “{activeSheet.name}”…</div>
                  <div style={{ fontSize: 11, color: "#605e5c" }}>Reading cells, styles, formulas and embedded visuals</div>
                </div>
              )}
            </div>
          )}
          {appMode === "workbook" && renderGridOverlays()}
          {fillDrag?.box && (
            <div style={{ position: "absolute", left: fillDrag.box.left, top: fillDrag.box.top, width: fillDrag.box.width, height: fillDrag.box.height, border: `1.5px dashed ${t.accent}`, background: "rgba(16,124,65,0.07)", pointerEvents: "none", zIndex: 18 }} />
          )}
          {fillHandlePos && !fillDrag && appMode === "workbook" && (
            <div
              title="Drag to fill (double-click to fill down)"
              onMouseDown={(e) => {
                e.preventDefault();
                e.stopPropagation();
                const base = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
                const box = getRangeBox(base.r1, base.c1, base.r2, base.c2);
                setFillDrag({ targetRow: base.r2, targetCol: base.c2, preview: base, box });
              }}
              onDoubleClick={(e) => {
                e.preventDefault();
                e.stopPropagation();
                const base = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
                if (rows.length - 1 > base.r2) applyFill(base, { ...base, r2: rows.length - 1 }, `Filled down to row ${rows.length}`);
              }}
              style={{ position: "absolute", left: fillHandlePos.left, top: fillHandlePos.top, width: 8, height: 8, background: "#ffffff", border: `1.5px solid ${t.accent}`, cursor: "crosshair", zIndex: 20, boxShadow: "0 0 0 1px rgba(255,255,255,0.7)" }}
            />
          )}
          {contextMenu && (
            <div style={{ position: "fixed", top: Math.max(8, Math.min(contextMenu.y, window.innerHeight - 240)), left: Math.max(8, Math.min(contextMenu.x, window.innerWidth - 224)), maxHeight: window.innerHeight - Math.max(8, Math.min(contextMenu.y, window.innerHeight - 240)) - 8, overflowY: "auto", zIndex: 100, background: "#fff", border: `1px solid ${BORDER_STRONG}`, boxShadow: "0 4px 12px rgba(0,0,0,0.14)", borderRadius: 4, minWidth: 210, padding: 4 }} onClick={(e) => e.stopPropagation()}>
              {[
                { label: "Cut", action: () => void copyActiveCell(true) },
                { label: "Copy", action: () => void copyActiveCell() },
                { label: "Paste", action: () => void pasteActiveCell() },
                { label: "Clear Contents", action: () => clearActiveCell() },
                { label: "Clear Contents + Format", action: () => clearActiveCellAll() },
                { label: "Data Validation...", action: () => setActiveCellValidation() },
                { label: "Edit Note...", action: () => editCellNote() },
                { sep: true },
                { label: "Bold", action: () => updateActiveCellStyle({ bold: !activeCellStyle.bold }) },
                { label: "Italic", action: () => updateActiveCellStyle({ italic: !activeCellStyle.italic }) },
                { label: "Underline", action: () => updateActiveCellStyle({ underline: !activeCellStyle.underline }) },
                { label: "Format: Currency", action: () => updateActiveCellStyle({ numFmt: "currency", decimals: 2 }) },
                { label: "Format: Percent", action: () => updateActiveCellStyle({ numFmt: "percent", decimals: 1 }) },
                { label: "Format Cells…", action: openFormatCells },
                { label: "Copy Format", action: () => { setFormatPainter({ ...(activeSheet.styles[`${contextMenu.row}_${contextMenu.col}`] || {}) }); setStatus("Format painter: click a cell to apply"); } },
                { sep: true },
                { label: "Insert Row Above", action: () => insertRow(contextMenu.row) },
                { label: "Insert Row Below", action: () => insertRow(contextMenu.row + 1) },
                { label: "Delete Row", action: () => deleteRow(contextMenu.row) },
                { label: "Hide Row", action: () => hideRow(contextMenu.row) },
                { label: "Unhide Rows", action: () => unhideRows() },
                { label: "Row Height...", action: () => {
                  const cur = (activeSheet.rowHeights || {})[contextMenu.row] ?? 24;
                  const v = window.prompt("Row height (pixels):", String(cur));
                  if (v == null) return;
                  const n = Number(v);
                  if (!Number.isFinite(n) || n <= 0) return;
                  pushHistory();
                  updateActiveSheet({ rowHeights: { ...(activeSheet.rowHeights || {}), [contextMenu.row]: Math.round(n) } });
                  setWorkbookDirty(appMode === "workbook" ? true : workbookDirty);
                } },
                { label: "Insert Column Left", action: () => insertColumn(contextMenu.col) },
                { label: "Insert Column Right", action: () => insertColumn(contextMenu.col + 1) },
                { label: "Delete Column", action: () => deleteColumn(contextMenu.col) },
                { label: "Hide Column", action: () => hideColumn(contextMenu.col) },
                { label: "Unhide Columns", action: () => unhideColumns() },
                { sep: true },
                { label: "Fill Down", action: () => fillDown() },
                { label: "Fill Right", action: () => fillRight() },
                { label: "Merge & Center", action: () => mergeSelection(true, false) },
                { label: "Merge Across", action: () => mergeSelection(false, true) },
                { label: "Unmerge Cells", action: () => unmergeSelection() },
                { label: "Freeze to This Column", action: () => { setFreezePane(contextMenu.col + 1); setStatus(`Froze first ${contextMenu.col + 1} column(s)`); } },
                { label: "Freeze Panes Here", action: () => { setFreezePane(contextMenu.col, contextMenu.row); setStatus(`Froze ${contextMenu.row} row(s) and ${contextMenu.col} column(s)`); } },
                { label: "Unfreeze Panes", action: () => { setFreezePane(0, 0); setStatus("Unfroze panes"); } },
              ].map((item, i) => item.sep ? (
                <div key={`sep-${i}`} style={{ height: 1, background: BORDER, margin: "4px 2px" }} />
              ) : (
                <button key={item.label} type="button" onClick={() => { item.action?.(); setContextMenu(null); }} style={{ display: "block", width: "100%", textAlign: "left", padding: "7px 10px", border: "none", background: "transparent", fontSize: 12, cursor: "pointer", color: "#222" }}
                  onMouseEnter={(e) => (e.currentTarget.style.background = "#f3f2f1")} onMouseLeave={(e) => (e.currentTarget.style.background = "transparent")}>
                  {item.label}
                </button>
              ))}
            </div>
          )}
        </div>

        {showCommentsPane && (() => {
          const entries = Object.entries(activeSheet.notes || {})
            .map(([key, text]) => {
              const [row, col] = key.split("_").map(Number);
              return { key, row, col, text };
            })
            .filter((e) => Number.isInteger(e.row) && Number.isInteger(e.col) && e.row >= 0 && e.col >= 0)
            .sort((a, b) => a.row - b.row || a.col - b.col);
          const jumpToNote = (row: number, col: number) => {
            selectCell(row, col);
            const gridRow = gridIndexForSheetRow(row);
            gridApiRef.current?.ensureIndexVisible?.(gridRow);
            gridApiRef.current?.ensureColumnVisible?.(`c_${col}`);
            gridApiRef.current?.setFocusedCell?.(gridRow, `c_${col}`);
          };
          const updateNote = (key: string, next: string | null) => {
            pushHistory();
            const notes = { ...(activeSheet.notes || {}) };
            if (next == null || next.trim() === "") delete notes[key];
            else notes[key] = next;
            updateActiveSheet({ notes });
            if (appMode === "workbook") setWorkbookDirty(true);
            setStatus(next == null ? "Note removed" : "Note saved");
          };
          return (
            <aside className="comments-pane" aria-label="Comments pane" style={{ width: 252, minWidth: 220, maxWidth: 300, backgroundColor: "#faf9f8", borderLeft: `1px solid ${BORDER}`, display: "flex", flexDirection: "column", flexShrink: 0, overflow: "hidden" }}>
              <div style={{ padding: "8px 10px", borderBottom: `1px solid ${BORDER_STRONG}`, backgroundColor: "#ffffff", display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6 }}>
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 600, fontSize: 13, color: "#201f1e" }}>Comments</div>
                  <div style={{ fontSize: 11, color: "#605e5c" }}>{entries.length} note{entries.length === 1 ? "" : "s"} on {activeSheet.name}</div>
                </div>
                <button type="button" aria-label="Close comments pane" title="Close comments pane" onClick={() => setShowCommentsPane(false)} style={{ border: `1px solid ${BORDER_STRONG}`, background: "#fff", fontSize: 12, cursor: "pointer", color: "#605e5c", borderRadius: 2, width: 24, height: 24, lineHeight: 1, flexShrink: 0 }}>×</button>
              </div>
              <div style={{ padding: 8, borderBottom: `1px solid ${BORDER}`, display: "flex", gap: 6 }}>
                <button type="button" onClick={() => editCellNote()} style={{ ...ribbonBtnStyle, flex: 1, justifyContent: "center", fontSize: 11 }}><Icon name="comment" size={13} /><span>Add / Edit Note</span></button>
              </div>
              <div style={{ flex: 1, minHeight: 0, overflowY: "auto", padding: 8, display: "flex", flexDirection: "column", gap: 6 }}>
                {entries.length === 0 ? (
                  <div style={{ fontSize: 11.5, color: "#605e5c", lineHeight: 1.5 }}>No notes on this sheet. Select a cell and choose Add / Edit Note.</div>
                ) : entries.map((entry) => {
                  const ref = `${colIndexToLetter(entry.col)}${entry.row + activeSheet.offset + 1}`;
                  return (
                    <div key={entry.key} className="comment-card" style={{ background: "#ffffff", border: `1px solid ${BORDER}`, borderLeft: `3px solid ${t.accent}`, borderRadius: 4, padding: "6px 8px", display: "flex", flexDirection: "column", gap: 4 }}>
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 4 }}>
                        <button type="button" title={`Go to ${ref}`} onClick={() => jumpToNote(entry.row, entry.col)} style={{ border: "none", background: "transparent", padding: 0, cursor: "pointer", fontWeight: 600, fontSize: 11.5, color: t.accentText }}>{ref}</button>
                        <div style={{ display: "flex", gap: 2 }}>
                          <button type="button" title={`Edit note at ${ref}`} onClick={() => {
                            const next = window.prompt(`Note for ${ref} (leave empty to remove):`, entry.text);
                            if (next != null) updateNote(entry.key, next);
                          }} style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 10.5, color: "#605e5c", padding: "1px 3px" }}>Edit</button>
                          <button type="button" title={`Delete note at ${ref}`} onClick={() => updateNote(entry.key, null)} style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 10.5, color: "#a4262c", padding: "1px 3px" }}>Delete</button>
                        </div>
                      </div>
                      <div style={{ fontSize: 11.5, color: "#323130", whiteSpace: "pre-wrap", wordBreak: "break-word", lineHeight: 1.45 }}>{entry.text}</div>
                    </div>
                  );
                })}
              </div>
            </aside>
          );
        })()}

        {copilotOpen && (
          <aside className="copilot-pane" style={{ width: 340, minWidth: 280, maxWidth: 420, backgroundColor: "#faf9f8", borderLeft: `1px solid ${BORDER}`, display: "flex", flexDirection: "column", flexShrink: 0 }}>
            <div style={{ padding: "10px 12px", borderBottom: `1px solid ${BORDER_STRONG}`, backgroundColor: "#ffffff", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
              <div>
                <div style={{ fontWeight: 600, fontSize: 13, color: "#201f1e" }}>Copilot</div>
                <div style={{ fontSize: 11, color: "#605e5c" }}>Local model · {ollamaModel}</div>
              </div>
              <button type="button" onClick={() => setCopilotOpen(false)} style={{ border: `1px solid ${BORDER_STRONG}`, background: "#fff", fontSize: 12, cursor: "pointer", color: "#605e5c", borderRadius: 2, width: 24, height: 24, lineHeight: 1 }}>×</button>
            </div>

            <div style={{ flex: 1, overflowY: "auto", padding: 10, display: "flex", flexDirection: "column", gap: 8 }}>
              {chat.map((m) => (
                <div key={m.id} style={{ alignSelf: m.role === "user" ? "flex-end" : "flex-start", maxWidth: "92%", backgroundColor: m.role === "user" ? t.accent : "#ffffff", color: m.role === "user" ? "#ffffff" : "#201f1e", border: m.role === "user" ? "none" : `1px solid ${BORDER}`, borderRadius: 6, padding: "8px 10px", fontSize: 12, lineHeight: 1.45 }}>
                  <div style={{ whiteSpace: "pre-wrap" }}>{m.text}</div>
                  {m.sql && (
                    <details style={{ marginTop: 6, fontSize: 11, opacity: 0.85 }}>
                      <summary style={{ cursor: "pointer", userSelect: "none" }}>View SQL</summary>
                      <pre style={{ margin: "4px 0 0", whiteSpace: "pre-wrap", fontSize: 11, fontFamily: "Consolas, monospace" }}>{m.sql}</pre>
                    </details>
                  )}
                </div>
              ))}
              {chatBusy && (() => {
                const phrase = COPILOT_STATUS_PHRASES[copilotStatusIdx % COPILOT_STATUS_PHRASES.length];
                return (
                  <div style={{ alignSelf: "flex-start", maxWidth: "92%", backgroundColor: "#ffffff", border: `1px solid ${BORDER}`, borderRadius: 6, padding: "10px 12px", fontSize: 12, color: "#605e5c", display: "inline-flex", alignItems: "center", gap: 10 }}>
                    <span
                      key={`icon-${copilotStatusIdx}`}
                      aria-hidden="true"
                      style={{ fontSize: 16, lineHeight: 1, display: "inline-flex", width: 20, justifyContent: "center", animation: phrase.anim, transformOrigin: "center" }}
                    >
                      {phrase.icon}
                    </span>
                    <span style={{ display: "inline-flex", flexDirection: "column", gap: 2, minWidth: 0 }}>
                      <span key={`text-${copilotStatusIdx}`} style={{ color: "#323130", fontWeight: 500, animation: "copilot-text-in 0.28s ease-out" }}>
                        {phrase.text}...
                      </span>
                      <span style={{ display: "inline-flex", gap: 3, opacity: 0.7 }}>
                        <span style={{ width: 4, height: 4, borderRadius: "50%", background: t.accent, animation: "sheet-pulse 1s ease-in-out infinite" }} />
                        <span style={{ width: 4, height: 4, borderRadius: "50%", background: t.accent, animation: "sheet-pulse 1s ease-in-out 0.15s infinite" }} />
                        <span style={{ width: 4, height: 4, borderRadius: "50%", background: t.accent, animation: "sheet-pulse 1s ease-in-out 0.3s infinite" }} />
                      </span>
                    </span>
                  </div>
                );
              })()}
            </div>

            <div style={{ padding: 8, borderTop: `1px solid ${BORDER}`, backgroundColor: "#ffffff", display: "flex", flexDirection: "column", gap: 6 }}>
              <textarea
                rows={2}
                value={aiInput}
                onChange={(e) => setAiInput(e.target.value)}
                onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey && !busy) { e.preventDefault(); void onSendChat(false); } }}
                placeholder="Ask a question..."
                style={{ width: "100%", boxSizing: "border-box", padding: "6px 8px", fontSize: 12, border: `1px solid ${BORDER}`, borderRadius: 4, resize: "none", fontFamily: "inherit" }}
              />
              <div style={{ display: "flex", gap: 6, justifyContent: "flex-end" }}>
                <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent, minWidth: 72, justifyContent: "center" }} onClick={() => void onSendChat(false)} disabled={busy}>Send</button>
              </div>
            </div>
          </aside>
        )}
      </div>

      {appMode === "workbook" && showEmbeddedVisuals && activeSheetVisualCount > 0 && (
        <EmbeddedVisualsPanel
          charts={activeSheet.charts || []}
          images={activeSheet.images || []}
          sheets={sheets}
          activeSheetName={activeSheet.name}
          accent={t.accent}
          collapsed={embeddedVisualsCollapsed}
          onToggleCollapsed={() => setEmbeddedVisualsCollapsed((v) => !v)}
          onHide={() => setShowEmbeddedVisuals(false)}
        />
      )}

      <div className="statusbar" style={{ minHeight: 28, backgroundColor: "#ffffff", borderTop: `1px solid ${BORDER_STRONG}`, display: "flex", alignItems: "center", padding: "0 8px", gap: 2, flexShrink: 0 }}>
        <button type="button" className="sheet-tabs-nav" aria-label="Scroll sheet tabs left" title="Scroll sheet tabs left" onClick={() => scrollSheetTabs(-160)} disabled={!sheetTabScroll.left}><Icon name="chevron-left" size={14} /></button>
        <button type="button" className="sheet-tabs-nav" aria-label="Scroll sheet tabs right" title="Scroll sheet tabs right" onClick={() => scrollSheetTabs(160)} disabled={!sheetTabScroll.right}><Icon name="chevron-right" size={14} /></button>
        <div ref={sheetTabsRef} className="sheet-tabs-list" onScroll={updateSheetTabScroll} style={{ display: "flex", alignItems: "center", gap: 2, paddingRight: 4, borderRight: `1px solid ${BORDER}`, marginRight: 4, height: 28, minWidth: 0, overflowX: "auto", overflowY: "hidden" }}>
          {sheets.map((s, idx) => (
            <button
              key={`${s.name}-${idx}`}
              type="button"
              onClick={() => {
                setTabTooltip(null);
                if (appMode === "workbook") {
                  selectSheet(idx);
                  if (s.loaded !== false) {
                    const norm = normalizeResult(s.data);
                    setDatasetInfo({ columns: norm.columns, rowCount: norm.totalRows, rawText: null });
                  } else {
                    setDatasetInfo({ columns: [], rowCount: null, rawText: null });
                  }
                } else {
                  setActiveSheetIdx(idx);
                  setFormulaResult(null);
                  if (datasetInfo) {
                    void runPage(s.offset, limit, s.sql, s.sort);
                  }
                }
              }}
              onDoubleClick={() => {
                const next = window.prompt("Rename sheet:", s.name)?.trim();
                if (!next || next === s.name) return;
                if (sheets.some((x, i) => i !== idx && x.name === next)) { window.alert("Sheet name already exists."); return; }
                pushHistory();
                const oldName = s.name;
                const esc = (str: string) => str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
                const newRef = `${quoteSheetName(next)}!`;
                const oldQuoted = `'${oldName.replace(/'/g, "''")}'!`;
                const oldPlainRe = new RegExp(`(?<![A-Za-z0-9_'.])${esc(oldName)}!`, "gi");
                const renameRefs = (text: string) => text.split(oldQuoted).join(newRef).replace(oldPlainRe, newRef);
                const nextNamed = namedRanges.map((n) => ({ ...n, refersTo: renameRefs(n.refersTo) }));
                setNamedRanges(nextNamed);
                setSheets((prev) => {
                  const renamed = prev.map((sh, i) => {
                    const formulas = Object.fromEntries(
                      Object.entries(sh.formulas || {}).map(([k, f]) => [k, renameRefs(f)])
                    );
                    return i === idx ? { ...sh, name: next, formulas } : { ...sh, formulas };
                  });
                  return recomputeWorkbookFormulas(renamed, nextNamed);
                });
                setWorkbookDirty(true);
                setStatus(`Renamed sheet "${oldName}" to "${next}"`);
              }}
              onContextMenu={(e) => {
                e.preventDefault();
                e.stopPropagation();
                setSheetTabMenu({ x: e.clientX, y: Math.max(8, e.clientY - 210), idx });
              }}
              aria-label={`Sheet ${s.name}. Double-click to rename, right-click for options`}
              onMouseEnter={(e) => {
                const r = e.currentTarget.getBoundingClientRect();
                setTabTooltip({ left: Math.max(8, Math.min(window.innerWidth - 300, r.left)), top: Math.max(8, r.top - 30), text: "Double-click to rename · Right-click for tab color & options" });
              }}
              onMouseLeave={() => setTabTooltip(null)}
              onBlur={() => setTabTooltip(null)}
              data-sheet-tab-index={idx}
              style={{ height: 24, padding: "0 10px", borderLeft: "1px solid " + (activeSheetIdx === idx ? BORDER_STRONG : "transparent"), borderRight: "1px solid " + (activeSheetIdx === idx ? BORDER_STRONG : "transparent"), borderTop: s.tabColor ? `2px solid ${s.tabColor}` : "none", borderBottom: activeSheetIdx === idx ? `2px solid ${s.tabColor || t.accent}` : s.tabColor ? `2px solid ${s.tabColor}66` : "2px solid transparent", background: activeSheetIdx === idx ? "#ffffff" : s.tabColor ? `${s.tabColor}18` : "#f8f8f8", fontWeight: activeSheetIdx === idx ? 600 : 400, color: activeSheetIdx === idx ? (s.tabColor || t.accent) : "#444", cursor: "pointer", fontSize: 11, borderRadius: 0, display: "inline-flex", alignItems: "center", gap: 4 }}
            >
              <span>{s.name}</span>
              {s.protected && <Icon name="lock" size={11} />}
            </button>
          ))}
        </div>
          <button
            type="button"
            className="sheet-tab-action"
            onClick={() => addNewSheet()}
            aria-label="New sheet"
            style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 15, padding: "0 6px", color: "#666", lineHeight: 1, display: "inline-flex", alignItems: "center" }}
            title="New sheet"
          >
            <Icon name="plus" size={14} />
          </button>
          <button
            type="button"
            className="sheet-tab-action"
            onClick={() => {
              const src = sheets[activeSheetIdx];
              if (!src) return;
              if (src.loaded === false) { setStatus(`Wait for “${src.name}” to finish loading before duplicating`); return; }
              let name = `${src.name} (2)`;
              let i = 2;
              while (sheets.some((s) => s.name === name)) { i++; name = `${src.name} (${i})`; }
              const copy = { ...src, name, loaded: true, loading: false, loadError: undefined, edits: { ...src.edits }, spillSources: { ...(src.spillSources || {}) }, spillUnderlays: { ...(src.spillUnderlays || {}) }, styles: { ...src.styles }, formulas: { ...(src.formulas || {}) }, colWidths: { ...(src.colWidths || {}) }, rowHeights: { ...(src.rowHeights || {}) }, hiddenCols: [...(src.hiddenCols || [])], hiddenRows: [...(src.hiddenRows || [])], validations: { ...(src.validations || {}) }, notes: { ...(src.notes || {}) }, cfRules: [...(src.cfRules || [])], merges: [...(src.merges || [])], charts: (src.charts || []).map((c) => ({ ...c, series: (c.series || []).map((x) => ({ ...x })) })), images: (src.images || []).map((im) => ({ ...im })), tables: (src.tables || []).map((t) => ({ ...t })), pivotTables: (src.pivotTables || []).map((p) => ({ ...p, output: JSON.parse(JSON.stringify(p.output || [])) })), sparklines: (src.sparklines || []).map((s) => ({ ...s })), slicers: (src.slicers || []).map((s) => ({ ...s })), timelines: (src.timelines || []).map((t) => ({ ...t })), textBoxes: (src.textBoxes || []).map((t) => ({ ...t, style: { ...(t.style || {}) } })), shapes: (src.shapes || []).map((s) => ({ ...s, style: { ...(s.style || {}) } })), checkboxes: (src.checkboxes || []).map((c) => ({ ...c })), formControls: (src.formControls || []).map((f) => ({ ...f })), symbols: (src.symbols || []).map((s) => ({ ...s })), drawings: (src.drawings || []).map((d) => ({ ...d, points: [...(d.points || [])] })), pageSetup: src.pageSetup ? { ...src.pageSetup } : undefined, data: src.data ? JSON.parse(JSON.stringify(src.data)) : src.data };
              pushHistory();
              const nextIdx = activeSheetIdx + 1;
              setSheets((prev) => [...prev.slice(0, activeSheetIdx + 1), copy, ...prev.slice(activeSheetIdx + 1)]);
              setActiveSheetIdx(nextIdx);
              activeSheetIdxRef.current = nextIdx;
              setWorkbookDirty(true);
            }}
            aria-label="Duplicate sheet"
            style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 11, padding: "0 6px", color: "#666", display: "inline-flex", alignItems: "center" }}
            title="Duplicate sheet"
          >
            <Icon name="duplicate" size={14} />
          </button>
          <button
            type="button"
            className="sheet-tab-action"
            onClick={() => {
              if (sheets.length <= 1) return;
              if (!window.confirm(`Delete sheet "${activeSheet.name}"?`)) return;
              const nextSheets = sheets.filter((_, i) => i !== activeSheetIdx);
              const nextIdx = Math.max(0, activeSheetIdx - 1);
              pushHistory();
              setSheets(nextSheets);
              setActiveSheetIdx(nextIdx);
              activeSheetIdxRef.current = nextIdx;
              setWorkbookDirty(true);
            }}
            disabled={sheets.length <= 1}
            aria-label="Delete sheet"
            style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 11, padding: "0 6px", color: "#666", opacity: sheets.length <= 1 ? 0.5 : 1, display: "inline-flex", alignItems: "center" }}
            title="Delete sheet"
          >
            <Icon name="delete" size={14} />
          </button>

        {appMode === "dataset" && (
          <>
            <button type="button" style={{ ...ribbonBtnStyle, padding: "2px 8px", minHeight: 22, fontSize: 11 }} onClick={() => void runPage(Math.max(0, activeSheet.offset - limit), limit, activeSheet.sql, activeSheet.sort)} disabled={busy || activeSheet.offset === 0}>Prev</button>
            <button type="button" style={{ ...ribbonBtnStyle, padding: "2px 8px", minHeight: 22, fontSize: 11 }} onClick={() => void runPage(activeSheet.offset + limit, limit, activeSheet.sql, activeSheet.sort)} disabled={busy || isLastPage}>Next</button>
            <span style={{ fontSize: 11, color: "#444", marginLeft: 6 }}>Page {currentPage}{totalPages !== null ? ` of ${totalPages}` : ""}</span>
            {totalRows !== null && <span style={{ fontSize: 11, color: "#444", marginLeft: 8 }}>Rows: {totalRows.toLocaleString()}</span>}
            {elapsedMs !== null && <span style={{ fontSize: 11, color: "#666", marginLeft: 8 }}>{elapsedMs.toFixed(2)} ms</span>}
          </>
        )}
        {(rangeStats || activeColStats) && (() => {
          const st = (rangeStats || activeColStats)!;
          return (
            <span className="status-stats" style={{ fontSize: 11, color: "#444", marginLeft: 10, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", display: "inline-flex", alignItems: "center", gap: 8 }}>
              <Icon name="stats" size={12} style={{ opacity: 0.7 }} />
              {selectionRange ? <span>{colIndexToLetter(selectionRange.c1)}{selectionRange.r1 + 1}:{colIndexToLetter(selectionRange.c2)}{selectionRange.r2 + 1}</span> : null}
              <span>Avg: {st.avg.toLocaleString(undefined, { maximumFractionDigits: 2 })}</span>
              <span>Count: {st.count}</span>
              <span>Min: {st.min.toLocaleString(undefined, { maximumFractionDigits: 2 })}</span>
              <span>Max: {st.max.toLocaleString(undefined, { maximumFractionDigits: 2 })}</span>
              <span>Sum: {st.sum.toLocaleString(undefined, { maximumFractionDigits: 2 })}</span>
            </span>
          );
        })()}
        <span className="status-message" title={status} style={{ marginLeft: "auto", fontSize: 11, color: "#fff", background: t.statusBg, padding: "4px 10px", alignSelf: "stretch", display: "inline-flex", alignItems: "center", fontWeight: 500, minWidth: 120, maxWidth: "46vw", overflow: "hidden", whiteSpace: "nowrap", flexShrink: 0 }}>
          <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", minWidth: 0 }}>{status}</span>
        </span>
      </div>

      {tabTooltip && (
        <div className="sheet-tab-tooltip" role="tooltip" style={{ position: "fixed", left: tabTooltip.left, top: tabTooltip.top, zIndex: 230, pointerEvents: "none" }}>
          {tabTooltip.text}
        </div>
      )}

      {autoFilterPopover && (
        <div
          className="autofilter-popover"
          role="dialog"
          aria-label={`AutoFilter ${colIndexToLetter(autoFilterPopover.col)}`}
          style={{ position: "fixed", left: autoFilterPopover.left, top: autoFilterPopover.top, zIndex: 220, width: 230, maxHeight: 306, background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, boxShadow: "0 6px 18px rgba(0,0,0,0.18)", display: "flex", flexDirection: "column", overflow: "hidden" }}
          onClick={(e) => e.stopPropagation()}
        >
          <div style={{ padding: "6px 8px", borderBottom: `1px solid ${BORDER}`, fontSize: 11.5, fontWeight: 600, color: "#323130" }}>
            AutoFilter · {colIndexToLetter(autoFilterPopover.col)}
          </div>
          <div style={{ padding: 6, borderBottom: `1px solid ${BORDER}` }}>
            <input
              type="text"
              autoFocus
              aria-label="Search filter values"
              placeholder="Search values..."
              value={autoFilterPopover.search}
              onChange={(e) => setAutoFilterPopover((p) => p ? { ...p, search: e.target.value } : p)}
              style={{ width: "100%", padding: "4px 6px", fontSize: 11.5, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}
            />
            <div style={{ display: "flex", gap: 4, marginTop: 5 }}>
              <button type="button" style={{ ...ribbonBtnStyle, fontSize: 10.5, padding: "2px 6px" }} onClick={() => setAutoFilterPopover((p) => p ? { ...p, draft: [...p.allValues] } : p)}>Select All</button>
              <button type="button" style={{ ...ribbonBtnStyle, fontSize: 10.5, padding: "2px 6px" }} onClick={() => setAutoFilterPopover((p) => p ? { ...p, draft: [] } : p)}>Clear</button>
            </div>
          </div>
          <div style={{ overflowY: "auto", padding: "4px 6px", flex: 1, minHeight: 80, maxHeight: 160 }}>
            {autoFilterPopover.allValues
              .filter((v) => !autoFilterPopover.search.trim() || v.toLowerCase().includes(autoFilterPopover.search.trim().toLowerCase()))
              .map((v) => {
                const checked = autoFilterPopover.draft.includes(v);
                return (
                  <label key={v || "(blank)"} style={{ display: "flex", alignItems: "center", gap: 6, padding: "2px 1px", fontSize: 11.5, color: "#323130", cursor: "pointer", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={(e) => setAutoFilterPopover((p) => {
                        if (!p) return p;
                        const draft = e.target.checked ? [...new Set([...p.draft, v])] : p.draft.filter((x) => x !== v);
                        return { ...p, draft };
                      })}
                    />
                    <span style={{ overflow: "hidden", textOverflow: "ellipsis" }} title={v}>{v === "" ? "(blank)" : v}</span>
                  </label>
                );
              })}
          </div>
          <div style={{ display: "flex", gap: 6, justifyContent: "flex-end", padding: 6, borderTop: `1px solid ${BORDER}` }}>
            <button type="button" style={{ ...ribbonBtnStyle, fontSize: 11 }} onClick={() => setAutoFilterPopover(null)}>Cancel</button>
            <button type="button" style={{ ...ribbonBtnStyle, fontSize: 11, background: t.accent, color: "#fff", borderColor: t.accent }} onClick={applyAutoFilterPopover}>OK</button>
          </div>
        </div>
      )}

      {showFormatCells && (
        <div className="format-cells-backdrop" style={{ position: "fixed", inset: 0, zIndex: 205, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setShowFormatCells(false)}>
          <div className="format-cells-dialog" role="dialog" aria-label="Format Cells" style={{ width: "min(680px, 94vw)", maxHeight: "88vh", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 6, boxShadow: "0 14px 36px rgba(0,0,0,0.28)", display: "flex", flexDirection: "column", overflow: "hidden" }} onClick={(e) => e.stopPropagation()}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "12px 16px", borderBottom: `1px solid ${BORDER}` }}>
              <div>
                <div style={{ fontSize: 15, fontWeight: 600, color: "#201f1e" }}>Format Cells</div>
                <div style={{ fontSize: 11.5, color: "#666", marginTop: 2 }}>{selectionRange ? refFromRect(selectionRange) : activeCellRef} · {activeSheet.name}</div>
              </div>
              <button type="button" onClick={() => setShowFormatCells(false)} style={ribbonBtnStyle}>Close</button>
            </div>
            <div style={{ display: "flex", flex: 1, minHeight: 0, flexWrap: "wrap" }}>
              <div className="format-cells-nav" style={{ width: 140, borderRight: `1px solid ${BORDER}`, background: "#faf9f8", padding: "8px 6px", display: "flex", flexDirection: "column", gap: 2 }}>
                {([
                  ["number", "Number"],
                  ["font", "Font"],
                  ["alignment", "Alignment"],
                  ["fill", "Fill"],
                  ["border", "Border"],
                ] as Array<[typeof formatCategory, string]>).map(([id, label]) => (
                  <button
                    key={id}
                    type="button"
                    onClick={() => setFormatCategory(id)}
                    style={{
                      textAlign: "left",
                      padding: "7px 10px",
                      fontSize: 12,
                      border: "none",
                      borderRadius: 4,
                      cursor: "pointer",
                      background: formatCategory === id ? t.accentSoft : "transparent",
                      color: formatCategory === id ? t.accentText : "#323130",
                      fontWeight: formatCategory === id ? 600 : 400,
                      borderLeft: formatCategory === id ? `3px solid ${t.accent}` : "3px solid transparent",
                    }}
                  >
                    {label}
                  </button>
                ))}
              </div>
              <div className="format-cells-body" style={{ flex: 1, minWidth: 280, padding: 16, overflow: "auto" }}>
                {formatCategory === "number" && (
                  <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                    <div>
                      <div style={{ fontSize: 11.5, fontWeight: 600, color: "#323130", marginBottom: 5 }}>Category</div>
                      <div style={{ display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: 5 }}>
                        {([
                          ["general", "General"],
                          ["comma", "Number"],
                          ["currency", "Currency"],
                          ["percent", "Percentage"],
                          ["scientific", "Scientific"],
                          ["date", "Date"],
                          ["time", "Time"],
                          ["text", "Text"],
                        ] as Array<[NumberFormat, string]>).map(([fmt, label]) => {
                          const active = (formatDraft.numFmt || "general") === fmt;
                          return (
                            <button
                              key={fmt}
                              type="button"
                              onClick={() => {
                                setCustomFormatInput("");
                                setFormatDraft((d) => ({
                                  ...d,
                                  numFmt: fmt,
                                  decimals: fmt === "general" || fmt === "date" || fmt === "time" || fmt === "text" ? undefined : (d.decimals ?? (fmt === "percent" ? 1 : 2)),
                                }));
                              }}
                              style={{ padding: "7px 8px", fontSize: 12, textAlign: "left", borderRadius: 3, cursor: "pointer", border: active ? `1.5px solid ${t.accent}` : `1px solid ${BORDER_STRONG}`, background: active ? t.accentSoft : "#fff", color: active ? t.accentText : "#323130", fontWeight: active ? 600 : 400 }}
                            >
                              {label}
                            </button>
                          );
                        })}
                      </div>
                    </div>
                    <label style={{ fontSize: 12, color: "#323130", display: "flex", alignItems: "center", gap: 8, opacity: ["general", "date", "time", "text"].includes(formatDraft.numFmt || "general") ? 0.5 : 1 }}>
                      Decimal places
                      <input
                        type="number"
                        min={0}
                        max={8}
                        value={formatDraft.decimals ?? 2}
                        disabled={["general", "date", "time", "text"].includes(formatDraft.numFmt || "general")}
                        onChange={(e) => setFormatDraft((d) => ({ ...d, decimals: Math.max(0, Math.min(8, Number(e.target.value) || 0)) }))}
                        style={{ width: 70, padding: "4px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}
                      />
                    </label>
                    <div style={{ borderTop: `1px solid ${BORDER}`, paddingTop: 10 }}>
                      <div style={{ fontSize: 11.5, fontWeight: 600, color: "#323130", marginBottom: 5 }}>Custom format code</div>
                      <input
                        type="text"
                        data-format-custom-input="true"
                        value={customFormatInput}
                        placeholder="e.g. $#,##0.00;[Red]($#,##0.00)"
                        onChange={(e) => {
                          const value = e.target.value;
                          setCustomFormatInput(value);
                          if (value.trim() !== "") {
                            setFormatDraft((d) => ({ ...d, numFmt: value, decimals: undefined }));
                          } else {
                            setFormatDraft((d) => ({ ...d, numFmt: d.numFmt && !isBuiltInNumberFormat(d.numFmt) ? "general" : d.numFmt }));
                          }
                        }}
                        style={{ width: "100%", padding: "6px 8px", fontSize: 12, fontFamily: "Consolas, 'SF Mono', monospace", border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}
                      />
                      <div style={{ display: "flex", gap: 4, flexWrap: "wrap", marginTop: 6 }}>
                        {["#,##0.00", "$#,##0.00;[Red]-$#,##0.00", "0.0%", "yyyy-mm-dd", "[h]:mm:ss", "0.00E+00", "#,##0.0,,\M"].map((code) => (
                          <button
                            key={code}
                            type="button"
                            title={code}
                            onClick={() => {
                              setCustomFormatInput(code);
                              setFormatDraft((d) => ({ ...d, numFmt: code, decimals: undefined }));
                            }}
                            style={{ ...ribbonBtnStyle, padding: "2px 6px", fontSize: 10.5, fontFamily: "Consolas, 'SF Mono', monospace", maxWidth: "100%", overflow: "hidden", textOverflow: "ellipsis" }}
                          >
                            {code}
                          </button>
                        ))}
                      </div>
                      <div style={{ fontSize: 11, color: "#777", marginTop: 6 }}>Supports sections (positive;negative;zero;text), conditions, colors, percent, scaling commas, fractions, scientific notation, and date/time tokens.</div>
                    </div>
                    <div style={{ fontSize: 11, color: "#777" }}>Date/time formats display Excel serial numbers as calendar dates or clock times. Built-in formats keep fixed decimals; custom codes control their own decimals.</div>
                  </div>
                )}
                {formatCategory === "font" && (
                  <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                    <label style={{ fontSize: 12, color: "#323130", display: "flex", flexDirection: "column", gap: 4 }}>
                      Font family
                      <select value={formatDraft.fontFamily || "Segoe UI"} onChange={(e) => setFormatDraft((d) => ({ ...d, fontFamily: e.target.value }))} style={{ padding: "5px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}>
                        {["Segoe UI", "Arial", "Calibri", "Georgia", "Times New Roman", "Courier New", "Verdana"].map((f) => <option key={f} value={f}>{f}</option>)}
                      </select>
                    </label>
                    <label style={{ fontSize: 12, color: "#323130", display: "flex", flexDirection: "column", gap: 4 }}>
                      Font size
                      <input type="number" min={6} max={72} step={1} value={formatDraft.fontSize ?? 12} onChange={(e) => setFormatDraft((d) => ({ ...d, fontSize: Math.max(6, Math.min(96, Number(e.target.value) || 12)) }))} style={{ width: 100, padding: "5px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                    </label>
                    <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                      <button type="button" onClick={() => setFormatDraft((d) => ({ ...d, bold: !d.bold }))} style={{ ...(formatDraft.bold ? activeBtnStyle : ribbonBtnStyle), minWidth: 36 }}><strong>B</strong></button>
                      <button type="button" onClick={() => setFormatDraft((d) => ({ ...d, italic: !d.italic }))} style={{ ...(formatDraft.italic ? activeBtnStyle : ribbonBtnStyle), minWidth: 36 }}><em>I</em></button>
                      <button type="button" onClick={() => setFormatDraft((d) => ({ ...d, underline: !d.underline }))} style={{ ...(formatDraft.underline ? activeBtnStyle : ribbonBtnStyle), minWidth: 36 }}><u>U</u></button>
                      <button type="button" onClick={() => setFormatDraft((d) => ({ ...d, strikethrough: !d.strikethrough }))} style={{ ...(formatDraft.strikethrough ? activeBtnStyle : ribbonBtnStyle), minWidth: 36 }}><span style={{ textDecoration: "line-through" }}>S</span></button>
                    </div>
                    <label style={{ fontSize: 12, color: "#323130", display: "flex", alignItems: "center", gap: 8 }}>
                      Text color
                      <input type="color" value={formatDraft.color || "#201f1e"} onChange={(e) => setFormatDraft((d) => ({ ...d, color: e.target.value }))} style={{ width: 34, height: 28, padding: 0, border: "none" }} />
                      <button type="button" style={{ ...ribbonBtnStyle, fontSize: 11, padding: "3px 8px" }} onClick={() => setFormatDraft((d) => ({ ...d, color: undefined }))}>Auto</button>
                    </label>
                  </div>
                )}
                {formatCategory === "alignment" && (
                  <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                    <div>
                      <div style={{ fontSize: 11.5, fontWeight: 600, color: "#323130", marginBottom: 5 }}>Horizontal alignment</div>
                      <div style={{ display: "flex", gap: 5 }}>
                        {([
                          ["left", "Left"],
                          ["center", "Center"],
                          ["right", "Right"],
                        ] as Array<[NonNullable<CellStyleMeta["align"]>, string]>).map(([a, label]) => (
                          <button key={a} type="button" onClick={() => setFormatDraft((d) => ({ ...d, align: a }))} style={{ ...(formatDraft.align === a ? activeBtnStyle : ribbonBtnStyle), flex: 1 }}>{label}</button>
                        ))}
                      </div>
                    </div>
                    <div>
                      <div style={{ fontSize: 11.5, fontWeight: 600, color: "#323130", marginBottom: 5 }}>Vertical alignment</div>
                      <div style={{ display: "flex", gap: 5 }}>
                        {([
                          ["top", "Top"],
                          ["middle", "Middle"],
                          ["bottom", "Bottom"],
                        ] as Array<[NonNullable<CellStyleMeta["valign"]>, string]>).map(([va, label]) => (
                          <button key={va} type="button" onClick={() => setFormatDraft((d) => ({ ...d, valign: va }))} style={{ ...(formatDraft.valign === va ? activeBtnStyle : ribbonBtnStyle), flex: 1 }}>{label}</button>
                        ))}
                      </div>
                    </div>
                    <label style={{ fontSize: 12, color: "#323130", display: "flex", alignItems: "center", gap: 8 }}>
                      Indent level
                      <input type="number" min={0} max={10} value={formatDraft.indent ?? 0} onChange={(e) => setFormatDraft((d) => ({ ...d, indent: Math.max(0, Math.min(10, Number(e.target.value) || 0)) }))} style={{ width: 64, padding: "4px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                    </label>
                    <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                      <input type="checkbox" checked={!!formatDraft.wrap} onChange={(e) => setFormatDraft((d) => ({ ...d, wrap: e.target.checked }))} />
                      Wrap text
                    </label>
                    <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                      <input type="checkbox" checked={!!formatDraft.locked} onChange={(e) => setFormatDraft((d) => ({ ...d, locked: e.target.checked }))} />
                      Locked (applies when sheet is protected)
                    </label>
                  </div>
                )}
                {formatCategory === "fill" && (
                  <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                    <div style={{ fontSize: 12, color: "#323130" }}>Cell background fill</div>
                    <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                      <input type="color" value={formatDraft.bg || "#fff59d"} onChange={(e) => setFormatDraft((d) => ({ ...d, bg: e.target.value }))} style={{ width: 48, height: 36, padding: 0, border: "none" }} />
                      <button type="button" style={ribbonBtnStyle} onClick={() => setFormatDraft((d) => ({ ...d, bg: undefined }))}>No Fill</button>
                    </div>
                    <div style={{ display: "flex", gap: 5, flexWrap: "wrap" }}>
                      {["#fff59d", "#c6efce", "#bdd7ee", "#ffc7ce", "#ffeb9c", "#e2d9f3", "#f2f2f2"].map((c) => (
                        <button key={c} type="button" title={c} onClick={() => setFormatDraft((d) => ({ ...d, bg: c }))} style={{ width: 28, height: 24, borderRadius: 3, border: formatDraft.bg === c ? `2px solid ${t.accent}` : `1px solid ${BORDER_STRONG}`, background: c, cursor: "pointer", padding: 0 }} />
                      ))}
                    </div>
                  </div>
                )}
                {formatCategory === "border" && (
                  <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                    <div style={{ fontSize: 12, color: "#323130" }}>Cell borders</div>
                    <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                      <input type="checkbox" checked={!!formatDraft.border} onChange={(e) => setFormatDraft((d) => ({ ...d, border: e.target.checked }))} />
                      Outline border around selected cell(s)
                    </label>
                    <div style={{ display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: 6 }}>
                      <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                        <input type="checkbox" checked={!!formatDraft.borderTop} onChange={(e) => setFormatDraft((d) => ({ ...d, borderTop: e.target.checked }))} />
                        Top border
                      </label>
                      <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                        <input type="checkbox" checked={!!formatDraft.borderBottom} onChange={(e) => setFormatDraft((d) => ({ ...d, borderBottom: e.target.checked }))} />
                        Bottom border
                      </label>
                      <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                        <input type="checkbox" checked={!!formatDraft.borderLeft} onChange={(e) => setFormatDraft((d) => ({ ...d, borderLeft: e.target.checked }))} />
                        Left border
                      </label>
                      <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                        <input type="checkbox" checked={!!formatDraft.borderRight} onChange={(e) => setFormatDraft((d) => ({ ...d, borderRight: e.target.checked }))} />
                        Right border
                      </label>
                    </div>
                    <div style={{ display: "flex", gap: 6 }}>
                      <button type="button" style={ribbonBtnStyle} onClick={() => setFormatDraft((d) => ({ ...d, border: true, borderTop: undefined, borderRight: undefined, borderBottom: undefined, borderLeft: undefined }))}>All Borders</button>
                      <button type="button" style={ribbonBtnStyle} onClick={() => setFormatDraft((d) => ({ ...d, border: false, borderTop: false, borderRight: false, borderBottom: false, borderLeft: false }))}>No Border</button>
                    </div>
                  </div>
                )}
                <div style={{ marginTop: 16, borderTop: `1px solid ${BORDER}`, paddingTop: 12 }}>
                  <div style={{ fontSize: 11, color: "#666", marginBottom: 6 }}>Preview</div>
                  <div style={{
                    height: 54,
                    borderRadius: 4,
                    border: `1px solid ${BORDER_STRONG}`,
                    display: "flex",
                    alignItems: "center",
                    justifyContent: formatDraft.align === "center" ? "center" : formatDraft.align === "right" ? "flex-end" : "flex-start",
                    padding: "0 12px",
                    background: formatDraft.bg || "#ffffff",
                    color: formatDraft.color || "#201f1e",
                    fontFamily: formatDraft.fontFamily || "Segoe UI",
                    fontSize: formatDraft.fontSize || 12,
                    fontWeight: formatDraft.bold ? 700 : 400,
                    fontStyle: formatDraft.italic ? "italic" : "normal",
                    textDecoration: formatDraft.underline ? "underline" : "none",
                    outline: formatDraft.border ? "2px solid #201f1e" : "none",
                    outlineOffset: -2,
                    whiteSpace: formatDraft.wrap ? "normal" : "nowrap",
                    overflow: "hidden",
                  }}>
                    {formatCellValue(1234.56, formatDraft)}
                  </div>
                </div>
              </div>
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, padding: "10px 16px", borderTop: `1px solid ${BORDER}`, background: "#faf9f8" }}>
              <button type="button" style={ribbonBtnStyle} onClick={() => setShowFormatCells(false)}>Cancel</button>
              <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent, fontWeight: 600 }} onClick={() => { applyFormatDraft(); setFormatCategory("number"); }}>OK</button>
            </div>
          </div>
        </div>
      )}

      {showCellStylesGallery && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 206, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowCellStylesGallery(false)}>
          <div className="sheet-dialog" style={{ width: "min(620px, 94vw)", maxHeight: "86vh", overflow: "auto" }} role="dialog" aria-modal="true" aria-label="Cell Styles" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Cell Styles</div>
                <div className="sheet-dialog-subtitle">Apply a preset style to {selectionRange ? refFromRect(selectionRange) : activeCellRef}</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Cell Styles" onClick={() => setShowCellStylesGallery(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body">
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(135px, 1fr))", gap: 8 }}>
                {CELL_STYLE_PRESETS.map((preset) => (
                  <button
                    key={preset.id}
                    type="button"
                    title={preset.description}
                    onClick={() => applyCellStylePresetById(preset.id)}
                    style={{
                      padding: "8px 10px",
                      borderRadius: 4,
                      cursor: "pointer",
                      textAlign: "left",
                      background: preset.style.bg || "#ffffff",
                      color: preset.style.color || "#201f1e",
                      fontWeight: preset.style.bold ? 700 : 400,
                      fontStyle: preset.style.italic ? "italic" : "normal",
                      textDecoration: preset.style.underline ? "underline" : "none",
                      borderTop: preset.style.borderTop || preset.style.border ? "1.5px solid #444" : `1px solid ${BORDER_STRONG}`,
                      borderBottom: preset.style.borderBottom || preset.style.border ? "1.5px solid #444" : `1px solid ${BORDER_STRONG}`,
                      borderLeft: preset.style.borderLeft || preset.style.border ? "1.5px solid #444" : `1px solid ${BORDER_STRONG}`,
                      borderRight: preset.style.borderRight || preset.style.border ? "1.5px solid #444" : `1px solid ${BORDER_STRONG}`,
                      fontSize: Math.min(15, preset.style.fontSize || 12),
                    }}
                  >
                    <div>{preset.label}</div>
                    <div style={{ fontSize: 10, opacity: 0.72, fontWeight: 400, marginTop: 2 }}>{preset.category}</div>
                  </button>
                ))}
              </div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowCellStylesGallery(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {showFunctionPicker && (() => {
        const categories = ["All", ...Array.from(new Set(FORMULA_FUNCTIONS.map((f) => f.category)))];
        const q = fnPickerSearch.trim().toLowerCase();
        const filtered = FORMULA_FUNCTIONS.filter((f) => {
          if (fnPickerCategory !== "All" && f.category !== fnPickerCategory) return false;
          if (!q) return true;
          return f.name.toLowerCase().includes(q) || f.description.toLowerCase().includes(q) || f.signature.toLowerCase().includes(q);
        });
        return (
          <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 207, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowFunctionPicker(false)}>
            <div className="sheet-dialog" style={{ width: "min(680px, 95vw)", maxHeight: "86vh", display: "flex", flexDirection: "column", overflow: "hidden" }} role="dialog" aria-modal="true" aria-label="Insert Function" onClick={(e) => e.stopPropagation()}>
              <div className="sheet-dialog-header">
                <div>
                  <div className="sheet-dialog-title">Insert Function (fx)</div>
                  <div className="sheet-dialog-subtitle">{FORMULA_FUNCTIONS.length} Excel-compatible functions available</div>
                </div>
                <button type="button" className="sheet-dialog-close" aria-label="Close Insert Function" onClick={() => setShowFunctionPicker(false)}><Icon name="close" size={13} /></button>
              </div>
              <div className="sheet-dialog-body" style={{ display: "flex", flexDirection: "column", gap: 10, flex: 1, minHeight: 0 }}>
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <input
                    type="text"
                    autoFocus
                    value={fnPickerSearch}
                    onChange={(e) => setFnPickerSearch(e.target.value)}
                    placeholder="Search function name or description (e.g. XLOOKUP, PMT, SUMIFS)..."
                    style={{ flex: 1, minWidth: 220, padding: "6px 8px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 4 }}
                  />
                  <select
                    aria-label="Function category"
                    value={fnPickerCategory}
                    onChange={(e) => setFnPickerCategory(e.target.value)}
                    style={{ padding: "6px 8px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 4, background: "#fff" }}
                  >
                    {categories.map((cat) => <option key={cat} value={cat}>{cat}</option>)}
                  </select>
                </div>
                <div style={{ flex: 1, minHeight: 200, maxHeight: 360, overflowY: "auto", border: `1px solid ${BORDER}`, borderRadius: 4 }}>
                  {filtered.length === 0 ? (
                    <div style={{ padding: 16, fontSize: 12, color: "#666" }}>No matching functions found.</div>
                  ) : filtered.map((fn) => (
                    <button
                      key={fn.name}
                      type="button"
                      onClick={() => {
                        const snippet = `=${fn.name}(`;
                        setCellInput(snippet);
                        setShowFunctionPicker(false);
                        setTimeout(() => { formulaInputRef.current?.focus(); }, 0);
                        setStatus(`Inserted ${fn.signature} into formula bar`);
                      }}
                      style={{
                        width: "100%",
                        textAlign: "left",
                        background: "#fff",
                        border: "none",
                        borderBottom: `1px solid ${BORDER}`,
                        padding: "8px 12px",
                        cursor: "pointer",
                        display: "flex",
                        flexDirection: "column",
                        gap: 2,
                      }}
                    >
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8 }}>
                        <strong style={{ fontSize: 12, color: t.accentText, fontFamily: "Consolas, monospace" }}>{fn.signature}</strong>
                        <span style={{ fontSize: 10, color: "#605e5c", background: "#f3f2f1", padding: "1px 6px", borderRadius: 10 }}>{fn.category}</span>
                      </div>
                      <span style={{ fontSize: 11.5, color: "#444" }}>{fn.description}</span>
                    </button>
                  ))}
                </div>
              </div>
              <div className="sheet-dialog-footer">
                <span style={{ fontSize: 11, color: "#605e5c", marginRight: "auto" }}>Showing {filtered.length} of {FORMULA_FUNCTIONS.length} functions</span>
                <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowFunctionPicker(false)}>Close</button>
              </div>
            </div>
          </div>
        );
      })()}

      {showTableStylesGallery && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 206, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowTableStylesGallery(false)}>
          <div className="sheet-dialog" style={{ width: "min(560px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Format as Table" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Format as Table</div>
                <div className="sheet-dialog-subtitle">Choose a table style for {rectToRef(selectedDataRect())}</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Format as Table" onClick={() => setShowTableStylesGallery(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body" style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                <input type="checkbox" checked={tableStyleHasHeader} onChange={(e) => setTableStyleHasHeader(e.target.checked)} />
                My table has headers
              </label>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(150px, 1fr))", gap: 10 }}>
                {TABLE_STYLE_PRESETS.map((preset) => (
                  <button
                    key={preset.id}
                    type="button"
                    onClick={() => applyTableStylePreset(preset.id)}
                    style={{ padding: 0, border: `1px solid ${preset.borderColor}`, borderRadius: 4, overflow: "hidden", cursor: "pointer", background: "#fff", textAlign: "left" }}
                  >
                    <div style={{ background: preset.headerBg, color: preset.headerColor, padding: "5px 8px", fontSize: 11, fontWeight: 700 }}>{preset.label}</div>
                    <div style={{ background: preset.bodyBg, padding: "4px 8px", fontSize: 10, color: "#444" }}>Row 1 · Sample</div>
                    <div style={{ background: preset.bandBg, padding: "4px 8px", fontSize: 10, color: "#444" }}>Row 2 · Banded</div>
                    <div style={{ background: preset.bodyBg, padding: "4px 8px", fontSize: 10, color: "#444" }}>Row 3 · Sample</div>
                  </button>
                ))}
              </div>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowTableStylesGallery(false)}>Cancel</button>
            </div>
          </div>
        </div>
      )}

      {showMultiSortDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 206, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowMultiSortDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(520px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Custom Sort" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Custom Multi-Level Sort</div>
                <div className="sheet-dialog-subtitle">Sort rows by up to 3 columns in priority order</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Custom Sort" onClick={() => setShowMultiSortDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body" style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              <label style={{ fontSize: 12, display: "inline-flex", alignItems: "center", gap: 6 }}>
                <input type="checkbox" checked={multiSortHasHeader} onChange={(e) => setMultiSortHasHeader(e.target.checked)} />
                My data has headers (keep row 1 fixed)
              </label>
              {multiSortLevels.map((lv, idx) => (
                <div key={idx} style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 8px", border: `1px solid ${BORDER}`, borderRadius: 4, background: multiSortEnabled[idx] ? "#fff" : "#f8f8f8", opacity: multiSortEnabled[idx] ? 1 : 0.65 }}>
                  <input
                    type="checkbox"
                    aria-label={`Enable sort level ${idx + 1}`}
                    checked={multiSortEnabled[idx]}
                    onChange={(e) => setMultiSortEnabled((prev) => prev.map((v, i) => (i === idx ? e.target.checked : v)))}
                  />
                  <span style={{ fontSize: 11.5, width: 64, fontWeight: 600 }}>{idx === 0 ? "Sort by" : "Then by"}</span>
                  <select
                    aria-label={`Sort level ${idx + 1} column`}
                    value={lv.col}
                    onChange={(e) => {
                      const col = Number(e.target.value);
                      setMultiSortLevels((prev) => prev.map((item, i) => (i === idx ? { ...item, col } : item)));
                    }}
                    style={{ flex: 1, padding: "4px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}
                  >
                    {columns.map((c, cIdx) => {
                      const hdr = multiSortHasHeader ? String(activeSheet.edits[`0_${cIdx}`] ?? rows[0]?.[cIdx] ?? "").trim() : "";
                      return (
                        <option key={cIdx} value={cIdx}>
                          {colIndexToLetter(cIdx)}{hdr ? ` — ${hdr}` : c.name && c.name !== colIndexToLetter(cIdx) ? ` — ${c.name}` : ""}
                        </option>
                      );
                    })}
                  </select>
                  <select
                    aria-label={`Sort level ${idx + 1} order`}
                    value={lv.direction}
                    onChange={(e) => {
                      const direction = e.target.value as "ASC" | "DESC";
                      setMultiSortLevels((prev) => prev.map((item, i) => (i === idx ? { ...item, direction } : item)));
                    }}
                    style={{ width: 112, padding: "4px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}
                  >
                    <option value="ASC">A → Z / Smallest</option>
                    <option value="DESC">Z → A / Largest</option>
                  </select>
                </div>
              ))}
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowMultiSortDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={applyMultiLevelSort}>Sort</button>
            </div>
          </div>
        </div>
      )}

      {showGoalSeekDialog && (
        <div className="sheet-dialog-backdrop" style={{ position: "fixed", inset: 0, zIndex: 206, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center", padding: 12 }} onClick={() => setShowGoalSeekDialog(false)}>
          <div className="sheet-dialog" style={{ width: "min(440px, 94vw)" }} role="dialog" aria-modal="true" aria-label="Goal Seek" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-dialog-header">
              <div>
                <div className="sheet-dialog-title">Goal Seek</div>
                <div className="sheet-dialog-subtitle">Find the input value that hits a formula target</div>
              </div>
              <button type="button" className="sheet-dialog-close" aria-label="Close Goal Seek" onClick={() => setShowGoalSeekDialog(false)}><Icon name="close" size={13} /></button>
            </div>
            <div className="sheet-dialog-body" style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              <label className="sheet-dialog-field">
                <span>Set cell (must contain a formula)</span>
                <input type="text" value={goalSeekSetRef} onChange={(e) => setGoalSeekSetRef(e.target.value)} placeholder="e.g. C5" />
              </label>
              <label className="sheet-dialog-field">
                <span>To value</span>
                <input type="number" step="any" value={goalSeekTarget} onChange={(e) => setGoalSeekTarget(e.target.value)} placeholder="e.g. 1000" />
              </label>
              <label className="sheet-dialog-field">
                <span>By changing cell (input cell)</span>
                <input type="text" value={goalSeekChangingRef} onChange={(e) => setGoalSeekChangingRef(e.target.value)} placeholder="e.g. B2" />
              </label>
            </div>
            <div className="sheet-dialog-footer">
              <button type="button" className="sheet-dialog-btn secondary" onClick={() => setShowGoalSeekDialog(false)}>Cancel</button>
              <button type="button" className="sheet-dialog-btn primary" style={{ background: t.accent, borderColor: t.accent }} onClick={runGoalSeekSolver}>Solve</button>
            </div>
          </div>
        </div>
      )}

      {sheetTabMenu && (() => {
        const targetSheet = sheets[sheetTabMenu.idx];
        if (!targetSheet) return null;
        const tabSwatches = ["#107c41", "#185abd", "#d83b01", "#c50f1f", "#8764b8", "#038387", "#ca5010", "#605e5c"];
        return (
          <div
            className="ribbon-menu-popover"
            role="menu"
            onClick={(e) => e.stopPropagation()}
            style={{ position: "fixed", left: sheetTabMenu.x, top: sheetTabMenu.y, zIndex: 230, background: "#fff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 6, boxShadow: "0 10px 28px rgba(0,0,0,0.2)", padding: 8, minWidth: 190, display: "flex", flexDirection: "column", gap: 4 }}
          >
            <div style={{ fontSize: 11, fontWeight: 600, color: "#605e5c", padding: "2px 4px", display: "flex", alignItems: "center", gap: 6 }}>
              <Icon name="palette" size={13} />
              <span>Tab Color</span>
            </div>
            <div style={{ display: "flex", gap: 5, flexWrap: "wrap", padding: "2px 4px 6px" }}>
              {tabSwatches.map((color) => (
                <button
                  key={color}
                  type="button"
                  title={color}
                  aria-label={`Set tab color ${color}`}
                  onClick={() => {
                    const idx = sheetTabMenu.idx;
                    setSheets((prev) => prev.map((sh, i) => (i === idx ? { ...sh, tabColor: color } : sh)));
                    setWorkbookDirty(true);
                    setSheetTabMenu(null);
                  }}
                  style={{ width: 18, height: 18, borderRadius: 3, background: color, border: targetSheet.tabColor === color ? "2px solid #201f1e" : "1px solid rgba(0,0,0,0.2)", cursor: "pointer", padding: 0 }}
                />
              ))}
              <button
                type="button"
                title="Clear tab color"
                onClick={() => {
                  const idx = sheetTabMenu.idx;
                  setSheets((prev) => prev.map((sh, i) => (i === idx ? { ...sh, tabColor: undefined } : sh)));
                  setWorkbookDirty(true);
                  setSheetTabMenu(null);
                }}
                style={{ fontSize: 10, padding: "1px 6px", border: `1px solid ${BORDER_STRONG}`, borderRadius: 3, background: "#fff", cursor: "pointer" }}
              >
                None
              </button>
            </div>
            <div style={{ height: 1, background: BORDER, margin: "2px 0" }} />
            <button type="button" className="ribbon-menu-item" onClick={() => {
              setSheetTabMenu(null);
              const idx = sheetTabMenu.idx;
              setSheets((prev) => prev.map((sh, i) => (i === idx ? { ...sh, protected: !sh.protected } : sh)));
              setWorkbookDirty(true);
            }}><Icon name={targetSheet.protected ? "unlock" : "lock"} size={14} /><span>{targetSheet.protected ? "Unprotect Sheet" : "Protect Sheet"}</span></button>
          </div>
        );
      })()}

      {showNameManager && (
        <div style={{ position: "fixed", inset: 0, zIndex: 200, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setShowNameManager(false)}>
          <div style={{ width: "min(640px, 92vw)", maxHeight: "82vh", overflow: "auto", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 6, boxShadow: "0 12px 32px rgba(0,0,0,0.25)", padding: 18 }} onClick={(e) => e.stopPropagation()}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
              <div>
                <div style={{ fontSize: 16, fontWeight: 600, color: "#201f1e" }}>Name Manager</div>
                <div style={{ fontSize: 11.5, color: "#666", marginTop: 2 }}>Named ranges can be used in formulas and the Name Box.</div>
              </div>
              <button type="button" onClick={() => setShowNameManager(false)} style={ribbonBtnStyle}>Close</button>
            </div>
            {namedRanges.length === 0 ? (
              <div style={{ padding: "16px 12px", fontSize: 12, color: "#777", border: `1px dashed ${BORDER_STRONG}`, borderRadius: 4, textAlign: "center" }}>No named ranges yet. Add one below.</div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 14 }}>
                {namedRanges.map((n) => (
                  <div key={n.name} style={{ display: "grid", gridTemplateColumns: "1fr 1.2fr auto", gap: 8, alignItems: "center", border: `1px solid ${BORDER}`, borderRadius: 4, padding: "7px 9px", background: "#faf9f8" }}>
                    <span style={{ fontSize: 12.5, fontWeight: 600, color: "#201f1e", wordBreak: "break-all" }}>{n.name}</span>
                    <span style={{ fontSize: 11.5, fontFamily: "Consolas, monospace", color: "#555", wordBreak: "break-all" }}>{n.refersTo}</span>
                    <div style={{ display: "flex", gap: 4, flexWrap: "wrap", justifyContent: "flex-end" }}>
                      <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 7px", fontSize: 11 }} onClick={() => { void navigateToRef(n.name); setShowNameManager(false); }}>Go To</button>
                      <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 7px", fontSize: 11 }} onClick={() => {
                        const next = window.prompt("New name:", n.name);
                        if (next == null) return;
                        saveNamedRange(next, n.refersTo, n.name);
                      }}>Rename</button>
                      <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 7px", fontSize: 11 }} onClick={() => {
                        const next = window.prompt("Refers to (cell/range):", n.refersTo);
                        if (next != null) saveNamedRange(n.name, next, n.name);
                      }}>Edit Ref</button>
                      <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 7px", fontSize: 11, color: "#a4262c" }} onClick={() => deleteNamedRange(n.name)}>Delete</button>
                    </div>
                  </div>
                ))}
              </div>
            )}
            <div style={{ borderTop: `1px solid ${BORDER}`, paddingTop: 12 }}>
              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 8, color: "#323130" }}>New name</div>
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
                <input type="text" value={newRangeName} onChange={(e) => setNewRangeName(e.target.value)} placeholder="Name (e.g. SalesTotal)" style={{ width: 170, padding: "5px 7px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                <input type="text" value={newRangeRef} onChange={(e) => setNewRangeRef(e.target.value)} placeholder="Refers to (e.g. Sheet1!A1:B10)" style={{ flex: 1, minWidth: 210, padding: "5px 7px", fontSize: 12, fontFamily: "Consolas, monospace", border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }} onClick={() => {
                  if (saveNamedRange(newRangeName, newRangeRef)) {
                    setNewRangeName("");
                    setNewRangeRef("");
                  }
                }}>Add Name</button>
                <button type="button" style={ribbonBtnStyle} onClick={() => {
                  const rect = selectionRange ?? { r1: activeCellPos.row, c1: activeCellPos.col, r2: activeCellPos.row, c2: activeCellPos.col };
                  setNewRangeRef(refFromRect(rect, true));
                }}>Use Selection</button>
              </div>
              <div style={{ fontSize: 11, color: "#777", marginTop: 6 }}>Names must start with a letter or underscore and cannot look like a cell reference (e.g. A1).</div>
            </div>
          </div>
        </div>
      )}

      {showCfManager && (
        <div style={{ position: "fixed", inset: 0, zIndex: 200, background: "rgba(0,0,0,0.32)", display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setShowCfManager(false)}>
          <div style={{ width: "min(700px, 92vw)", maxHeight: "84vh", overflow: "auto", background: "#ffffff", border: `1px solid ${BORDER_STRONG}`, borderRadius: 6, boxShadow: "0 12px 32px rgba(0,0,0,0.25)", padding: 18 }} onClick={(e) => e.stopPropagation()}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
              <div>
                <div style={{ fontSize: 16, fontWeight: 600, color: "#201f1e" }}>Conditional Formatting Rules</div>
                <div style={{ fontSize: 11.5, color: "#666", marginTop: 2 }}>Sheet: {activeSheet.name}</div>
              </div>
              <button type="button" onClick={() => setShowCfManager(false)} style={ribbonBtnStyle}>Close</button>
            </div>
            {(activeSheet.cfRules || []).length === 0 ? (
              <div style={{ padding: "16px 12px", fontSize: 12, color: "#777", border: `1px dashed ${BORDER_STRONG}`, borderRadius: 4, textAlign: "center", marginBottom: 14 }}>No conditional formatting rules on this sheet.</div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 14 }}>
                {(activeSheet.cfRules || []).map((rule) => (
                  <div key={rule.id} style={{ display: "flex", alignItems: "center", gap: 10, border: `1px solid ${BORDER}`, borderRadius: 4, padding: "7px 9px", background: "#faf9f8" }}>
                    <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", minWidth: 38, height: 24, borderRadius: 3, border: `1px solid ${BORDER_STRONG}`, background: rule.bg, color: rule.color, fontSize: 11, fontWeight: rule.bold ? 700 : 600, fontStyle: rule.italic ? "italic" : "normal" }}>Aa</span>
                    <span style={{ fontSize: 12, color: "#323130", flex: 1 }}>
                      Cell value <strong>{rule.op === "between" || rule.op === "notBetween" ? `${cfRuleOpLabel(rule.op)} ${rule.value} and ${rule.value2 ?? rule.value}` : cfRuleNeedsValue(rule.op) ? `${cfRuleOpLabel(rule.op)} ${rule.value}` : cfRuleOpLabel(rule.op)}</strong>
                      {rule.bold ? <span style={{ color: "#777" }}> · Bold</span> : null}
                      {rule.italic ? <span style={{ color: "#777" }}> · Italic</span> : null}
                      <span style={{ color: "#777" }}> · Applies to: {rule.scope || "entire sheet"}</span>
                    </span>
                    <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 7px", fontSize: 11 }} onClick={() => {
                      const next = window.prompt("Apply to range (blank = entire sheet):", rule.scope || "");
                      if (next == null) return;
                      pushHistory();
                      updateActiveSheet({ cfRules: (activeSheet.cfRules || []).map((r) => r.id === rule.id ? { ...r, scope: next.trim() || undefined } : r) });
                      setWorkbookDirty(appMode === "workbook" ? true : workbookDirty);
                    }}>Scope</button>
                    <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 7px", fontSize: 11, color: "#a4262c" }} onClick={() => {
                      pushHistory();
                      updateActiveSheet({ cfRules: (activeSheet.cfRules || []).filter((r) => r.id !== rule.id) });
                      setWorkbookDirty(appMode === "workbook" ? true : workbookDirty);
                      setStatus("Removed conditional format rule");
                    }}>Delete</button>
                  </div>
                ))}
              </div>
            )}
            <div style={{ borderTop: `1px solid ${BORDER}`, paddingTop: 12 }}>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#323130" }}>Add rule</div>
                <button type="button" style={{ ...ribbonBtnStyle, padding: "3px 8px", fontSize: 11 }} onClick={clearConditionalFormatRules} disabled={(activeSheet.cfRules || []).length === 0}>Clear All Rules</button>
              </div>
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
                <select value={cfDraft.op} onChange={(e) => setCfDraft((d) => ({ ...d, op: e.target.value as CfRuleOp }))} style={{ padding: "5px 6px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }}>
                  <option value="gt">greater than</option>
                  <option value="gte">greater than or equal to</option>
                  <option value="lt">less than</option>
                  <option value="lte">less than or equal to</option>
                  <option value="eq">equal to</option>
                  <option value="neq">not equal to</option>
                  <option value="between">between</option>
                  <option value="notBetween">not between</option>
                  <option value="contains">contains text</option>
                  <option value="notContains">does not contain</option>
                  <option value="beginsWith">begins with</option>
                  <option value="endsWith">ends with</option>
                  <option value="blank">is blank</option>
                  <option value="notBlank">is not blank</option>
                  <option value="error">is an error</option>
                  <option value="notError">is not an error</option>
                </select>
                {cfRuleNeedsValue(cfDraft.op) && (
                  <input type="text" value={cfDraft.value} onChange={(e) => setCfDraft((d) => ({ ...d, value: e.target.value }))} placeholder={cfDraft.op === "between" || cfDraft.op === "notBetween" ? "From" : "Value"} style={{ width: 86, padding: "5px 7px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                )}
                {(cfDraft.op === "between" || cfDraft.op === "notBetween") && (
                  <input type="text" value={cfDraft.value2} onChange={(e) => setCfDraft((d) => ({ ...d, value2: e.target.value }))} placeholder="To" style={{ width: 86, padding: "5px 7px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                )}
                <input type="text" value={cfDraft.scope} onChange={(e) => setCfDraft((d) => ({ ...d, scope: e.target.value }))} placeholder="Scope (blank = whole sheet)" style={{ flex: 1, minWidth: 150, padding: "5px 7px", fontSize: 12, border: `1px solid ${BORDER_STRONG}`, borderRadius: 3 }} />
                <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}>Fill <input type="color" value={cfDraft.bg} onChange={(e) => setCfDraft((d) => ({ ...d, bg: e.target.value }))} style={{ width: 24, height: 24, padding: 0, border: "none" }} /></label>
                <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}>Text <input type="color" value={cfDraft.color} onChange={(e) => setCfDraft((d) => ({ ...d, color: e.target.value }))} style={{ width: 24, height: 24, padding: 0, border: "none" }} /></label>
                <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}><input type="checkbox" checked={cfDraft.bold} onChange={(e) => setCfDraft((d) => ({ ...d, bold: e.target.checked }))} /><strong>B</strong></label>
                <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}><input type="checkbox" checked={cfDraft.italic} onChange={(e) => setCfDraft((d) => ({ ...d, italic: e.target.checked }))} /><em>I</em></label>
                <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }} onClick={() => {
                  if (appMode === "workbook" && guardProtected("edit conditional formatting")) return;
                  if (cfRuleNeedsValue(cfDraft.op) && cfDraft.value.trim() === "") { setStatus("Enter a value for the conditional format rule"); return; }
                  if ((cfDraft.op === "between" || cfDraft.op === "notBetween") && cfDraft.value2.trim() === "") { setStatus("Enter the second value for the between rule"); return; }
                  const rule: CfRule = {
                    id: String(Date.now()),
                    op: cfDraft.op,
                    value: cfRuleNeedsValue(cfDraft.op) ? cfDraft.value : "",
                    value2: cfDraft.op === "between" || cfDraft.op === "notBetween" ? cfDraft.value2 : undefined,
                    bg: cfDraft.bg,
                    color: cfDraft.color,
                    scope: cfDraft.scope.trim() || undefined,
                    bold: cfDraft.bold || undefined,
                    italic: cfDraft.italic || undefined,
                  };
                  pushHistory();
                  updateActiveSheet({ cfRules: [...(activeSheet.cfRules || []), rule] });
                  if (appMode === "workbook") setWorkbookDirty(true);
                  setStatus("Conditional format rule added");
                }}>Add Rule</button>
              </div>
              <div style={{ fontSize: 11, color: "#777", marginTop: 6 }}>Scope examples: A1, A1:B10, C:C, or leave blank for the whole sheet. Use the selection via Home → Add Rule to prefill scope.</div>
            </div>
          </div>
        </div>
      )}

      {printPreviewOpen && (
        <div className="print-preview-backdrop" style={{ position: "fixed", inset: 0, zIndex: 210, background: "rgba(0,0,0,0.42)", display: "flex", alignItems: "center", justifyContent: "center" }}>
          <div className="print-preview-dialog" style={{ width: "min(1080px, 96vw)", height: "92vh", background: "#f3f2f1", borderRadius: 6, boxShadow: "0 16px 40px rgba(0,0,0,0.35)", display: "flex", flexDirection: "column", overflow: "hidden" }}>
            <div className="print-preview-toolbar" style={{ display: "flex", alignItems: "center", gap: 8, padding: "10px 14px", background: "#ffffff", borderBottom: `1px solid ${BORDER_STRONG}`, flexWrap: "wrap" }}>
              <strong style={{ fontSize: 14 }}>Print Preview</strong>
              <span style={{ fontSize: 11, color: "#666" }}>{activeSheet.name} · {pageSetup.paper} · {pageSetup.orientation} · {pageSetup.scale}%</span>
              <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}>Header
                <input type="text" value={pageSetup.header} onChange={(e) => updatePageSetup({ header: e.target.value })} placeholder="Page header" style={{ width: 120, padding: "3px 6px", fontSize: 11, border: `1px solid ${BORDER}`, borderRadius: 2 }} />
              </label>
              <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}>Footer
                <input type="text" value={pageSetup.footer} onChange={(e) => updatePageSetup({ footer: e.target.value })} placeholder="Page footer" style={{ width: 120, padding: "3px 6px", fontSize: 11, border: `1px solid ${BORDER}`, borderRadius: 2 }} />
              </label>
              <label style={{ fontSize: 11, display: "inline-flex", alignItems: "center", gap: 4 }}>Orientation
                <select value={pageSetup.orientation} onChange={(e) => updatePageSetup({ orientation: e.target.value as PageSetup["orientation"] })} style={{ padding: "3px 5px", fontSize: 11, border: `1px solid ${BORDER}`, borderRadius: 2 }}>
                  <option value="portrait">Portrait</option>
                  <option value="landscape">Landscape</option>
                </select>
              </label>
              <div style={{ marginLeft: "auto", display: "flex", gap: 6 }}>
                <button type="button" style={{ ...ribbonBtnStyle, background: t.accent, color: "#fff", borderColor: t.accent }} onClick={() => window.print()}>Print</button>
                <button type="button" style={ribbonBtnStyle} onClick={() => setPrintPreviewOpen(false)}>Close</button>
              </div>
            </div>
            <div className="print-preview-body" style={{ flex: 1, overflow: "auto", padding: "24px 0", display: "flex", justifyContent: "center", alignItems: "flex-start" }}>
              <div
                className="print-preview-paper"
                style={{
                  background: "#ffffff",
                  color: "#000000",
                  width: pageSetup.orientation === "landscape" ? 900 : 660,
                  maxWidth: "94%",
                  minHeight: pageSetup.orientation === "landscape" ? 560 : 760,
                  padding: pageSetup.margins === "narrow" ? "18px 20px" : pageSetup.margins === "wide" ? "64px 70px" : "40px 44px",
                  boxShadow: "0 2px 12px rgba(0,0,0,0.22)",
                  display: "flex",
                  flexDirection: "column",
                  boxSizing: "border-box",
                  fontSize: 11,
                  fontFamily: "Arial, Helvetica, sans-serif",
                }}
              >
                {pageSetup.header && <div style={{ textAlign: "center", fontSize: 10, color: "#333", marginBottom: 10 }}>{pageSetup.header}</div>}
                <div style={{ flex: 1, ...({ zoom: pageSetup.scale / 100 } as any) }}>
                  <table style={{ borderCollapse: "collapse", width: "100%", tableLayout: "auto" }}>
                    {pageSetup.printHeadings && (
                      <thead>
                        <tr>
                          <th style={{ border: pageSetup.printGridlines ? "1px solid #b8b8b8" : "none", background: "#f2f2f2", padding: "2px 4px", fontSize: 9, fontWeight: 600, width: 26 }} />
                          {printPreviewData.colIdxs.map((c) => (
                            <th key={c} style={{ border: pageSetup.printGridlines ? "1px solid #b8b8b8" : "none", background: "#f2f2f2", padding: "2px 4px", fontSize: 9, fontWeight: 600 }}>{colIndexToLetter(c)}</th>
                          ))}
                        </tr>
                      </thead>
                    )}
                    <tbody>
                      {printPreviewData.rowIdxs.map((rIdx) => (
                        <tr key={rIdx}>
                          {pageSetup.printHeadings && (
                            <td style={{ border: pageSetup.printGridlines ? "1px solid #b8b8b8" : "none", background: "#f2f2f2", padding: "2px 4px", fontSize: 9, color: "#555", textAlign: "right", width: 26 }}>{rIdx + 1}</td>
                          )}
                          {printPreviewData.colIdxs.map((c) => {
                            const merge = findMergeAt(activeSheet.merges || [], rIdx, c);
                            if (merge && !(merge.r1 === rIdx && merge.c1 === c)) return null;
                            const colSpan = merge && merge.r1 === rIdx && merge.c1 === c ? Math.max(1, Math.min(merge.c2, printPreviewData.c2) - c + 1) : 1;
                            const rowSpan = merge && merge.r1 === rIdx && merge.c1 === c ? Math.max(1, Math.min(merge.r2, printPreviewData.r2) - rIdx + 1) : 1;
                            const meta = activeSheet.styles[`${rIdx}_${c}`];
                            const text = printPreviewData.values[`${rIdx}_${c}`] ?? "";
                            const numeric = text !== "" && /^-?[$€£]?[\d,]+(\.\d+)?%?$/.test(text);
                            const cellStyle: React.CSSProperties = {
                              border: meta?.border ? "1px solid #333" : pageSetup.printGridlines ? "1px solid #b8b8b8" : "none",
                              padding: "3px 5px",
                              verticalAlign: "top",
                              fontWeight: meta?.bold || (pageSetup.repeatHeaderRow && rIdx === 0) ? 700 : 400,
                              fontStyle: meta?.italic ? "italic" : "normal",
                              textDecoration: meta?.underline ? "underline" : "none",
                              fontFamily: meta?.fontFamily || undefined,
                              fontSize: meta?.fontSize ? `${meta.fontSize}px` : undefined,
                              background: meta?.bg || undefined,
                              color: meta?.color || "#000",
                              textAlign: meta?.align || (numeric ? "right" : "left"),
                              whiteSpace: meta?.wrap ? "pre-wrap" : "nowrap",
                              overflow: "hidden",
                              maxWidth: 260,
                            };
                            return (
                              <td key={c} colSpan={colSpan} rowSpan={rowSpan} style={cellStyle}>
                                {text}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {printPreviewData.truncated && (
                    <div style={{ fontSize: 9, color: "#888", marginTop: 8 }}>Preview limited to 200 rows. Narrow the Print Area for a smaller range.</div>
                  )}
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 10, color: "#555", marginTop: 12, borderTop: pageSetup.footer ? "1px solid #ddd" : "none", paddingTop: 6 }}>
                  <span>{pageSetup.footer || ""}</span>
                  <span>Page 1</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
