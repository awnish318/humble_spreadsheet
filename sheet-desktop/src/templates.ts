export type LocalTemplateStyle = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: "left" | "center" | "right";
  color?: string;
  bg?: string;
  numFmt?: string;
  decimals?: number;
  wrap?: boolean;
  border?: boolean;
  fontFamily?: string;
  fontSize?: number;
};

export type LocalTemplateSheet = {
  name: string;
  columns: string[];
  rows: string[][];
  styles?: Record<string, LocalTemplateStyle>;
  colWidths?: Record<string, number>;
};

export type LocalTemplate = {
  id: string;
  name: string;
  description: string;
  sheets: LocalTemplateSheet[];
};

function styleRow(rowIndex: number, columnCount: number, style: LocalTemplateStyle): Record<string, LocalTemplateStyle> {
  const out: Record<string, LocalTemplateStyle> = {};
  for (let c = 0; c < columnCount; c += 1) out[`${rowIndex}_${c}`] = { ...style };
  return out;
}

function styleColumns(rowIndices: number[], columnIndices: number[], style: LocalTemplateStyle): Record<string, LocalTemplateStyle> {
  const out: Record<string, LocalTemplateStyle> = {};
  for (const r of rowIndices) {
    for (const c of columnIndices) out[`${r}_${c}`] = { ...style };
  }
  return out;
}

const budgetSheet: LocalTemplateSheet = {
  name: "Budget",
  columns: ["Category", "Planned", "Actual", "Difference"],
  rows: [
    ["Category", "Planned", "Actual", "Difference"],
    ["Housing", "1200", "1200", "0"],
    ["Groceries", "450", "480", "-30"],
    ["Transport", "180", "160", "20"],
    ["Utilities", "220", "210", "10"],
    ["Entertainment", "150", "200", "-50"],
    ["Savings", "400", "350", "50"],
    ["Total", "2600", "2600", "0"],
  ],
  styles: {
    ...styleRow(0, 4, { bold: true, color: "#ffffff", bg: "#107c41", border: true }),
    ...styleColumns([1, 2, 3, 4, 5, 6, 7], [1, 2, 3], { numFmt: "currency", decimals: 0 }),
    ...styleRow(7, 4, { bold: true, bg: "#e6f2ea", border: true }),
  },
  colWidths: { Category: 160, Planned: 110, Actual: 110, Difference: 110 },
};

const invoiceSheet: LocalTemplateSheet = {
  name: "Invoice",
  columns: ["Description", "Qty", "Unit Price", "Amount"],
  rows: [
    ["Description", "Qty", "Unit Price", "Amount"],
    ["Consulting hours", "8", "125", "1000"],
    ["Design workshop", "2", "450", "900"],
    ["Support retainer", "1", "350", "350"],
    ["Total", "", "", "2250"],
  ],
  styles: {
    ...styleRow(0, 4, { bold: true, color: "#ffffff", bg: "#185abd", border: true }),
    ...styleColumns([1, 2, 3, 4], [2, 3], { numFmt: "currency", decimals: 2 }),
    ...styleRow(4, 4, { bold: true, bg: "#e8f1fb", border: true }),
  },
  colWidths: { Description: 200, Qty: 70, "Unit Price": 110, Amount: 110 },
};

const tasksSheet: LocalTemplateSheet = {
  name: "Tasks",
  columns: ["Task", "Owner", "Due", "Status"],
  rows: [
    ["Task", "Owner", "Due", "Status"],
    ["Draft project plan", "Alex", "2026-01-05", "Not started"],
    ["Review budget", "Sam", "2026-01-08", "In progress"],
    ["Send client update", "Jordan", "2026-01-10", "Not started"],
    ["Prepare kickoff deck", "Alex", "2026-01-12", "Not started"],
  ],
  styles: {
    ...styleRow(0, 4, { bold: true, color: "#ffffff", bg: "#3b5b6e", border: true }),
  },
  colWidths: { Task: 210, Owner: 100, Due: 110, Status: 120 },
};

const calendarSheet: LocalTemplateSheet = {
  name: "Calendar",
  columns: ["Week", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
  rows: [
    ["Week", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
    ["Week 1", "1", "2", "3", "4", "5", "6", "7"],
    ["Week 2", "8", "9", "10", "11", "12", "13", "14"],
    ["Week 3", "15", "16", "17", "18", "19", "20", "21"],
    ["Week 4", "22", "23", "24", "25", "26", "27", "28"],
    ["Notes", "", "", "", "", "", "", ""],
  ],
  styles: {
    ...styleRow(0, 8, { bold: true, color: "#ffffff", bg: "#8764b8", align: "center", border: true }),
    ...styleColumns([1, 2, 3, 4, 5], [0], { bold: true, bg: "#f3eff9", border: true }),
    ...styleColumns([1, 2, 3, 4], [1, 2, 3, 4, 5, 6, 7], { align: "center", border: true }),
  },
  colWidths: { Week: 90, Monday: 100, Tuesday: 100, Wednesday: 100, Thursday: 100, Friday: 100, Saturday: 100, Sunday: 100 },
};

const eventBudgetSheet: LocalTemplateSheet = {
  name: "Event Budget",
  columns: ["Item", "Category", "Estimated", "Actual", "Difference"],
  rows: [
    ["Item", "Category", "Estimated", "Actual", "Difference"],
    ["Venue hire", "Venue", "800", "750", "50"],
    ["Catering", "Food", "600", "640", "-40"],
    ["Invitations", "Marketing", "150", "120", "30"],
    ["Audio visual", "Equipment", "350", "400", "-50"],
    ["Total", "", "1900", "1910", "-10"],
  ],
  styles: {
    ...styleRow(0, 5, { bold: true, color: "#ffffff", bg: "#c43e1c", border: true }),
    ...styleColumns([1, 2, 3, 4, 5], [2, 3, 4], { numFmt: "currency", decimals: 0 }),
    ...styleRow(5, 5, { bold: true, bg: "#fbeee8", border: true }),
  },
  colWidths: { Item: 180, Category: 120, Estimated: 110, Actual: 110, Difference: 110 },
};

const inventorySheet: LocalTemplateSheet = {
  name: "Inventory",
  columns: ["SKU", "Item", "Category", "On hand", "Reorder level", "Unit cost"],
  rows: [
    ["SKU", "Item", "Category", "On hand", "Reorder level", "Unit cost"],
    ["SKU-001", "Printer paper", "Office", "24", "10", "6.5"],
    ["SKU-002", "Ink cartridge", "Office", "6", "8", "32"],
    ["SKU-003", "Shipping labels", "Packaging", "120", "40", "0.15"],
    ["SKU-004", "Packing tape", "Packaging", "9", "12", "2.75"],
    ["SKU-005", "Desk organizer", "Furniture", "3", "2", "18"],
  ],
  styles: {
    ...styleRow(0, 6, { bold: true, color: "#ffffff", bg: "#0f6cbd", border: true }),
    ...styleColumns([1, 2, 3, 4, 5], [3, 4], { align: "right" }),
    ...styleColumns([1, 2, 3, 4, 5], [5], { numFmt: "currency", decimals: 2 }),
  },
  colWidths: { SKU: 100, Item: 180, Category: 120, "On hand": 90, "Reorder level": 110, "Unit cost": 100 },
};

const projectPlanSheet: LocalTemplateSheet = {
  name: "Project Plan",
  columns: ["Task", "Owner", "Start", "End", "Status", "Progress"],
  rows: [
    ["Task", "Owner", "Start", "End", "Status", "Progress"],
    ["Kickoff", "Alex", "2026-01-05", "2026-01-05", "Done", "100%"],
    ["Requirements", "Sam", "2026-01-06", "2026-01-16", "In progress", "60%"],
    ["Design", "Jordan", "2026-01-19", "2026-02-06", "Not started", "0%"],
    ["Build", "Taylor", "2026-02-09", "2026-03-13", "Not started", "0%"],
    ["Launch", "Alex", "2026-03-16", "2026-03-20", "Not started", "0%"],
  ],
  styles: {
    ...styleRow(0, 6, { bold: true, color: "#ffffff", bg: "#2f7d32", border: true }),
  },
  colWidths: { Task: 170, Owner: 100, Start: 110, End: 110, Status: 120, Progress: 90 },
};

export const LOCAL_TEMPLATES: LocalTemplate[] = [
  {
    id: "blank",
    name: "Blank workbook",
    description: "Start with an empty 12-column workbook.",
    sheets: [],
  },
  {
    id: "budget",
    name: "Monthly budget",
    description: "Track planned versus actual spending by category.",
    sheets: [budgetSheet],
  },
  {
    id: "invoice",
    name: "Invoice",
    description: "Simple line-item invoice with quantity and pricing.",
    sheets: [invoiceSheet],
  },
  {
    id: "tasks",
    name: "Task tracker",
    description: "Lightweight task list with owner, due date, and status.",
    sheets: [tasksSheet],
  },
  {
    id: "calendar",
    name: "Calendar",
    description: "Four-week monthly calendar grid for planning.",
    sheets: [calendarSheet],
  },
  {
    id: "event-budget",
    name: "Event budget",
    description: "Estimate and compare costs for an event or project.",
    sheets: [eventBudgetSheet],
  },
  {
    id: "inventory",
    name: "Inventory list",
    description: "Track stock levels, reorder thresholds, and unit costs.",
    sheets: [inventorySheet],
  },
  {
    id: "project-plan",
    name: "Project plan",
    description: "Schedule tasks with owners, dates, status, and progress.",
    sheets: [projectPlanSheet],
  },
];

export function getLocalTemplate(id: string): LocalTemplate | null {
  return LOCAL_TEMPLATES.find((template) => template.id === id) ?? null;
}

export function cloneTemplateSheet(sheet: LocalTemplateSheet): LocalTemplateSheet {
  const styles: Record<string, LocalTemplateStyle> = {};
  for (const [key, value] of Object.entries(sheet.styles || {})) styles[key] = { ...value };
  return {
    name: sheet.name,
    columns: sheet.columns.slice(),
    rows: sheet.rows.map((row) => row.slice()),
    styles,
    colWidths: { ...(sheet.colWidths || {}) },
  };
}
