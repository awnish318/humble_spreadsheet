// Pure helpers for Excel-like cell styles, number format presets, and table styles.
// Kept dependency-free so both the React UI and Node tests can import it directly.

export type StylePatch = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  color?: string;
  bg?: string;
  numFmt?: string;
  decimals?: number;
  wrap?: boolean;
  border?: boolean;
  locked?: boolean;
  fontFamily?: string;
  fontSize?: number;
  indent?: number;
  rotation?: number;
  shrink?: boolean;
  borderTop?: boolean;
  borderRight?: boolean;
  borderBottom?: boolean;
  borderLeft?: boolean;
};

export type CellStylePreset = {
  id: string;
  label: string;
  category: string;
  description: string;
  style: StylePatch;
};

export const CELL_STYLE_PRESETS: CellStylePreset[] = [
  {
    id: "normal",
    label: "Normal",
    category: "Default",
    description: "Default cell formatting with no fill or borders.",
    style: {},
  },
  {
    id: "bad",
    label: "Bad",
    category: "Good / Bad",
    description: "Light red fill with dark red text.",
    style: { bg: "#ffc7ce", color: "#9c0006" },
  },
  {
    id: "good",
    label: "Good",
    category: "Good / Bad",
    description: "Light green fill with dark green text.",
    style: { bg: "#c6efce", color: "#006100" },
  },
  {
    id: "neutral",
    label: "Neutral",
    category: "Good / Bad",
    description: "Light yellow fill with dark yellow text.",
    style: { bg: "#ffeb9c", color: "#9c6500" },
  },
  {
    id: "calculation",
    label: "Calculation",
    category: "Data and Model",
    description: "Neutral grey fill for calculated cells.",
    style: { bg: "#f2f2f2", color: "#3f3f3f" },
  },
  {
    id: "check-cell",
    label: "Check Cell",
    category: "Data and Model",
    description: "Green fill with dark green bold text and a thin border.",
    style: { bold: true, bg: "#c6efce", color: "#006100", border: true },
  },
  {
    id: "explanatory",
    label: "Explanatory",
    category: "Data and Model",
    description: "Italic grey text for explanatory notes.",
    style: { italic: true, color: "#7f7f7f" },
  },
  {
    id: "input",
    label: "Input",
    category: "Data and Model",
    description: "Light orange fill with a thin border for user input.",
    style: { bold: true, bg: "#ffcc99", color: "#3f3f3f", border: true },
  },
  {
    id: "linked",
    label: "Linked",
    category: "Data and Model",
    description: "Blue underlined text for linked cells.",
    style: { color: "#0563c1", underline: true },
  },
  {
    id: "note",
    label: "Note",
    category: "Data and Model",
    description: "Pale yellow fill for cell notes.",
    style: { bg: "#ffffcc", color: "#333333" },
  },
  {
    id: "output",
    label: "Output",
    category: "Data and Model",
    description: "Grey fill, bold text, and a border for model output.",
    style: { bold: true, bg: "#f2f2f2", color: "#3f3f3f", border: true },
  },
  {
    id: "warning",
    label: "Warning",
    category: "Data and Model",
    description: "Light yellow fill with brown text.",
    style: { bg: "#ffeb9c", color: "#9c5700" },
  },
  {
    id: "heading-1",
    label: "Heading 1",
    category: "Titles and Headings",
    description: "Large bold heading text.",
    style: { bold: true, color: "#44546a", fontSize: 15 },
  },
  {
    id: "heading-2",
    label: "Heading 2",
    category: "Titles and Headings",
    description: "Medium bold heading text.",
    style: { bold: true, color: "#44546a", fontSize: 13 },
  },
  {
    id: "heading-3",
    label: "Heading 3",
    category: "Titles and Headings",
    description: "Bold heading text.",
    style: { bold: true, color: "#44546a", fontSize: 12 },
  },
  {
    id: "heading-4",
    label: "Heading 4",
    category: "Titles and Headings",
    description: "Compact bold heading text.",
    style: { bold: true, color: "#44546a", fontSize: 11 },
  },
  {
    id: "title",
    label: "Title",
    category: "Titles and Headings",
    description: "Large bold title text.",
    style: { bold: true, color: "#44546a", fontSize: 18 },
  },
  {
    id: "total",
    label: "Total",
    category: "Titles and Headings",
    description: "Bold text with top and bottom borders for totals.",
    style: { bold: true, borderTop: true, borderBottom: true },
  },
];

export const CELL_STYLE_GALLERY_IDS = [
  "normal",
  "bad",
  "good",
  "neutral",
  "calculation",
  "check-cell",
  "explanatory",
  "input",
  "linked",
  "note",
  "output",
  "warning",
] as const;

const CELL_STYLE_BY_ID = new Map(CELL_STYLE_PRESETS.map((preset) => [preset.id, preset]));

export function getCellStylePreset(id: string): CellStylePreset | null {
  return CELL_STYLE_BY_ID.get(id) ?? null;
}

/** Cell style presets replace prior formatting (Normal clears formatting). */
export function cellStylePresetStyle(id: string): StylePatch | null {
  const preset = CELL_STYLE_BY_ID.get(id);
  if (!preset) return null;
  return { ...preset.style };
}

export type NumberFormatPresetId =
  | "general"
  | "number"
  | "currency"
  | "accounting"
  | "shortDate"
  | "longDate"
  | "time"
  | "percentage"
  | "fraction"
  | "scientific"
  | "text"
  | "custom";

export type NumberFormatPreset = {
  id: NumberFormatPresetId;
  label: string;
  group: string;
  example: string;
  numFmt?: string;
  decimals?: number;
};

export const NUMBER_FORMAT_PRESETS: NumberFormatPreset[] = [
  { id: "general", label: "General", group: "General", example: "1234.56", numFmt: "general" },
  { id: "number", label: "Number", group: "Number", example: "1,234.56", numFmt: "comma", decimals: 2 },
  { id: "currency", label: "Currency", group: "Number", example: "$1,234.56", numFmt: "currency", decimals: 2 },
  {
    id: "accounting",
    label: "Accounting",
    group: "Number",
    example: "$ 1,234.56",
    numFmt: "$#,##0.00_);[Red]($#,##0.00)",
  },
  { id: "shortDate", label: "Short Date", group: "Date", example: "3/14/2012", numFmt: "date" },
  {
    id: "longDate",
    label: "Long Date",
    group: "Date",
    example: "Wednesday, March 14, 2012",
    numFmt: "dddd, mmmm d, yyyy",
  },
  { id: "time", label: "Time", group: "Date", example: "1:30:00 PM", numFmt: "time" },
  { id: "percentage", label: "Percentage", group: "Number", example: "12.34%", numFmt: "percent", decimals: 2 },
  { id: "fraction", label: "Fraction", group: "Number", example: "1 1/2", numFmt: "# ?/?" },
  { id: "scientific", label: "Scientific", group: "Number", example: "1.23E+03", numFmt: "scientific", decimals: 2 },
  { id: "text", label: "Text", group: "General", example: "1234.56", numFmt: "text" },
  { id: "custom", label: "Custom…", group: "More Formats", example: "Custom code" },
];

const NUMBER_FORMAT_BY_ID = new Map(NUMBER_FORMAT_PRESETS.map((preset) => [preset.id, preset]));

export function getNumberFormatPreset(id: string): NumberFormatPreset | null {
  return NUMBER_FORMAT_BY_ID.get(id as NumberFormatPresetId) ?? null;
}

export function numberFormatPresetStyle(id: string): StylePatch | null {
  const preset = NUMBER_FORMAT_BY_ID.get(id as NumberFormatPresetId);
  if (!preset) return null;
  if (!preset.numFmt) return null;
  const patch: StylePatch = { numFmt: preset.numFmt };
  if (preset.decimals !== undefined) patch.decimals = preset.decimals;
  else patch.decimals = undefined;
  return patch;
}

export type TableStylePreset = {
  id: string;
  label: string;
  headerBg: string;
  headerColor: string;
  bodyBg: string;
  bandBg: string;
  borderColor: string;
  accent: string;
};

export const TABLE_STYLE_PRESETS: TableStylePreset[] = [
  {
    id: "blue",
    label: "Table Style Medium 2",
    headerBg: "#4472c4",
    headerColor: "#ffffff",
    bodyBg: "#ffffff",
    bandBg: "#d9e2f3",
    borderColor: "#8ea9db",
    accent: "#4472c4",
  },
  {
    id: "green",
    label: "Table Style Medium 4",
    headerBg: "#70ad47",
    headerColor: "#ffffff",
    bodyBg: "#ffffff",
    bandBg: "#e2efda",
    borderColor: "#a9d08e",
    accent: "#70ad47",
  },
  {
    id: "orange",
    label: "Table Style Medium 3",
    headerBg: "#ed7d31",
    headerColor: "#ffffff",
    bodyBg: "#ffffff",
    bandBg: "#fce4d6",
    borderColor: "#f4b183",
    accent: "#ed7d31",
  },
  {
    id: "teal",
    label: "Table Style Medium 5",
    headerBg: "#00b0f0",
    headerColor: "#ffffff",
    bodyBg: "#ffffff",
    bandBg: "#ddebf7",
    borderColor: "#9bc2e6",
    accent: "#00b0f0",
  },
  {
    id: "grey",
    label: "Table Style Medium 1",
    headerBg: "#7f7f7f",
    headerColor: "#ffffff",
    bodyBg: "#ffffff",
    bandBg: "#ededed",
    borderColor: "#bfbfbf",
    accent: "#7f7f7f",
  },
  {
    id: "yellow",
    label: "Table Style Medium 6",
    headerBg: "#ffc000",
    headerColor: "#000000",
    bodyBg: "#ffffff",
    bandBg: "#fff2cc",
    borderColor: "#ffd966",
    accent: "#ffc000",
  },
];

const TABLE_STYLE_BY_ID = new Map(TABLE_STYLE_PRESETS.map((preset) => [preset.id, preset]));

export function getTableStylePreset(id: string): TableStylePreset | null {
  return TABLE_STYLE_BY_ID.get(id) ?? null;
}

export type CellRect = { r1: number; c1: number; r2: number; c2: number };

/**
 * Builds a style patch for every cell in the rectangular range for the chosen
 * table style. Header rows are bold with accent fill; body rows are banded.
 */
export function buildTableStyleMap(
  range: CellRect,
  styleId: string,
  hasHeader = true,
): Record<string, StylePatch> {
  const preset = TABLE_STYLE_BY_ID.get(styleId);
  if (!preset) return {};
  const r1 = Math.min(range.r1, range.r2);
  const r2 = Math.max(range.r1, range.r2);
  const c1 = Math.min(range.c1, range.c2);
  const c2 = Math.max(range.c1, range.c2);
  if (r1 < 0 || c1 < 0) return {};
  const out: Record<string, StylePatch> = {};
  const bodyStart = hasHeader ? r1 + 1 : r1;
  for (let r = r1; r <= r2; r++) {
    const isHeader = hasHeader && r === r1;
    const banded = !isHeader && (r - bodyStart) % 2 === 1;
    for (let c = c1; c <= c2; c++) {
      const style: StylePatch = isHeader
        ? {
            bold: true,
            color: preset.headerColor,
            bg: preset.headerBg,
            border: true,
          }
        : {
            bg: banded ? preset.bandBg : preset.bodyBg,
            color: "#201f1e",
            border: true,
          };
      out[`${r}_${c}`] = style;
    }
  }
  return out;
}

/** Returns whether a cell style draws any border (compat with legacy `border`). */
export function cellStyleHasBorder(style: StylePatch | undefined): boolean {
  if (!style) return false;
  if (style.border) return true;
  return !!(style.borderTop || style.borderRight || style.borderBottom || style.borderLeft);
}
