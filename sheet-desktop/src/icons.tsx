import type { CSSProperties } from "react";

export type IconName =
  | "arrow-left"
  | "home"
  | "file-plus"
  | "folder-open"
  | "info"
  | "save"
  | "save-as"
  | "pdf"
  | "print"
  | "share"
  | "share-pdf"
  | "export"
  | "database"
  | "database-export"
  | "recover"
  | "close"
  | "account"
  | "options"
  | "clock"
  | "star"
  | "users"
  | "copy"
  | "undo"
  | "redo"
  | "sparkles"
  | "download"
  | "templates"
  | "wallet"
  | "receipt"
  | "check-square"
  | "calendar"
  | "ticket"
  | "box"
  | "kanban"
  | "cut"
  | "paste"
  | "format-painter"
  | "fill"
  | "font-color"
  | "borders"
  | "font-increase"
  | "font-decrease"
  | "align-left"
  | "align-center"
  | "align-right"
  | "align-top"
  | "align-middle"
  | "align-bottom"
  | "orientation"
  | "indent-increase"
  | "indent-decrease"
  | "wrap-text"
  | "merge"
  | "merge-across"
  | "unmerge"
  | "currency"
  | "percent"
  | "comma"
  | "decimals-increase"
  | "decimals-decrease"
  | "clear-format"
  | "format-cells"
  | "conditional"
  | "table"
  | "cell-styles"
  | "insert"
  | "delete"
  | "sort-asc"
  | "sort-desc"
  | "filter"
  | "find"
  | "replace"
  | "go-to"
  | "select-all"
  | "sum"
  | "fill-down"
  | "fill-right"
  | "fill-up"
  | "fill-left"
  | "clear"
  | "sensitivity"
  | "add-ins"
  | "comment"
  | "search"
  | "draw"
  | "automate"
  | "code"
  | "help"
  | "eye"
  | "zoom"
  | "chevron-down"
  | "chevron-left"
  | "chevron-right"
  | "image"
  | "text-box"
  | "link"
  | "pencil"
  | "duplicate"
  | "plus"
  | "lock"
  | "unlock"
  | "expand"
  | "accessibility"
  | "check"
  | "more"
  | "grid-view"
  | "page-layout"
  | "page-break"
  | "zoom-in"
  | "zoom-out"
  // Insert
  | "pivot-table"
  | "pivot-table-recommended"
  | "pivot-chart"
  | "forms"
  | "illustrations"
  | "picture"
  | "shape"
  | "checkbox"
  | "chart-types"
  | "chart-map"
  | "sparklines"
  | "sparkline-line"
  | "sparkline-column"
  | "sparkline-winloss"
  | "slicer"
  | "timeline"
  | "symbols"
  // Draw
  | "draw-pen"
  | "draw-eraser"
  | "draw-highlighter"
  | "draw-colors"
  | "draw-add-pen"
  | "draw-ink-shape"
  | "draw-ink-math"
  | "draw-ink-replay"
  | "draw-ink-help"
  // Additional ribbon icons
  | "chart-column"
  | "chart-bar"
  | "chart-line"
  | "chart-area"
  | "chart-pie"
  | "theme"
  | "headings"
  | "refresh"
  | "text-columns"
  | "word-count"
  | "freeze"
  | "function"
  | "margins"
  | "line-weight"
  | "banded-rows"
  | "name-tag"
  | "name-manager"
  // Excel parity & fixed distinct icons
  | "strikethrough"
  | "border-outside"
  | "border-top"
  | "border-bottom"
  | "border-none"
  | "freeze-panes"
  | "freeze-row"
  | "freeze-col"
  | "unfreeze"
  | "row-insert"
  | "row-delete"
  | "col-insert"
  | "col-delete"
  | "hide-row"
  | "hide-col"
  | "comments-list"
  | "note-delete"
  | "preview"
  | "rule-add"
  | "clear-rules"
  | "paste-values"
  | "paste-formats"
  | "transpose"
  | "error-check"
  | "show-formulas"
  | "fx-picker"
  | "recalc"
  | "trim"
  | "case-change"
  | "fill-series"
  | "template-doc"
  | "stats"
  | "multi-sort"
  | "goal-seek"
  | "palette";

type IconProps = {
  name: IconName;
  size?: number;
  filled?: boolean;
  style?: CSSProperties;
  className?: string;
  strokeWidth?: number;
};

export function Icon({
  name,
  size = 16,
  filled = false,
  style,
  className,
  strokeWidth = 1.8,
}: IconProps) {
  const common = {
    width: size,
    height: size,
    viewBox: "0 0 24 24",
    fill: filled ? "currentColor" : "none",
    stroke: "currentColor",
    strokeWidth,
    strokeLinecap: "round" as const,
    strokeLinejoin: "round" as const,
    "aria-hidden": true,
    focusable: "false" as const,
    style: { flexShrink: 0, ...style },
    className,
  };
  switch (name) {
    case "arrow-left":
      return (
        <svg {...common}>
          <path d="M19 12H5" />
          <path d="m12 19-7-7 7-7" />
        </svg>
      );
    case "home":
      return (
        <svg {...common}>
          <path d="M3 10.5 12 3l9 7.5" />
          <path d="M5 9.5V21h14V9.5" />
          <path d="M9.5 21v-6h5v6" />
        </svg>
      );
    case "file-plus":
      return (
        <svg {...common}>
          <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" />
          <path d="M14 3v6h6" />
          <path d="M12 12v6" />
          <path d="M9 15h6" />
        </svg>
      );
    case "folder-open":
      return (
        <svg {...common}>
          <path d="M3 7a2 2 0 0 1 2-2h5l2 2h7a2 2 0 0 1 2 2v1" />
          <path d="M3 9h18l-2 10H5z" />
        </svg>
      );
    case "info":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="9" />
          <path d="M12 11v5" />
          <path d="M12 8h.01" />
        </svg>
      );
    case "save":
      return (
        <svg {...common}>
          <path d="M5 3h11l3 3v15H5z" />
          <path d="M8 3v6h8V3" />
          <path d="M8 21v-7h8v7" />
        </svg>
      );
    case "save-as":
      return (
        <svg {...common}>
          <path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l3 3v5" />
          <path d="M8 3v6h7" />
          <path d="M16 13v3h3" />
          <path d="m15.5 20 5.5-5.5 1.5 1.5L17 21.5 14.5 22z" />
        </svg>
      );
    case "pdf":
      return (
        <svg {...common}>
          <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" />
          <path d="M14 3v6h6" />
          <path d="M8 14h8" />
          <path d="M8 17.5h5" />
        </svg>
      );
    case "print":
      return (
        <svg {...common}>
          <path d="M6 9V3h12v6" />
          <rect x="4" y="9" width="16" height="8" rx="2" />
          <path d="M8 17h8v4H8z" />
        </svg>
      );
    case "share":
      return (
        <svg {...common}>
          <circle cx="18" cy="5" r="2.5" />
          <circle cx="6" cy="12" r="2.5" />
          <circle cx="18" cy="19" r="2.5" />
          <path d="m8.2 10.8 7.6-4.4" />
          <path d="m8.2 13.2 7.6 4.4" />
        </svg>
      );
    case "share-pdf":
      return (
        <svg {...common}>
          <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" />
          <path d="M14 3v6h6" />
          <circle cx="9" cy="15" r="1.2" />
          <circle cx="15" cy="12.5" r="1.2" />
          <circle cx="15" cy="17.5" r="1.2" />
          <path d="m10 14.4 4-1.4" />
          <path d="m10 15.6 4 1.4" />
        </svg>
      );
    case "export":
      return (
        <svg {...common}>
          <path d="M12 15V3" />
          <path d="m7.5 7.5 4.5-4.5 4.5 4.5" />
          <path d="M4 15v4a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-4" />
        </svg>
      );
    case "database":
      return (
        <svg {...common}>
          <ellipse cx="12" cy="5" rx="8" ry="3" />
          <path d="M4 5v7c0 1.7 3.6 3 8 3s8-1.3 8-3V5" />
          <path d="M4 12v7c0 1.7 3.6 3 8 3s8-1.3 8-3v-7" />
        </svg>
      );
    case "database-export":
      return (
        <svg {...common}>
          <ellipse cx="9" cy="5" rx="6" ry="2.5" />
          <path d="M3 5v7c0 1.4 2.7 2.5 6 2.5s6-1.1 6-2.5V5" />
          <path d="M3 12v6c0 1.4 2.7 2.5 6 2.5" />
          <path d="M18 12v8" />
          <path d="m15 17 3 3 3-3" />
        </svg>
      );
    case "recover":
      return (
        <svg {...common}>
          <path d="M3 12a9 9 0 1 0 3-6.7L3 8" />
          <path d="M3 3v5h5" />
          <path d="M12 8v4l3 2" />
        </svg>
      );
    case "close":
      return (
        <svg {...common}>
          <path d="M6 6l12 12" />
          <path d="M18 6 6 18" />
        </svg>
      );
    case "account":
      return (
        <svg {...common}>
          <circle cx="12" cy="8" r="4" />
          <path d="M4 21a8 8 0 0 1 16 0" />
        </svg>
      );
    case "options":
      return (
        <svg {...common}>
          <path d="M4 7h10" />
          <path d="M18 7h2" />
          <path d="M4 17h2" />
          <path d="M10 17h10" />
          <circle cx="16" cy="7" r="2" />
          <circle cx="8" cy="17" r="2" />
        </svg>
      );
    case "clock":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="9" />
          <path d="M12 7v5l3 2" />
        </svg>
      );
    case "star":
      return (
        <svg {...common}>
          <path d="m12 3 2.8 5.7 6.2.9-4.5 4.4 1.1 6.2L12 17.3 6.4 20.2l1.1-6.2L3 9.6l6.2-.9z" />
        </svg>
      );
    case "users":
      return (
        <svg {...common}>
          <circle cx="9" cy="8" r="3.5" />
          <path d="M2.5 20a6.5 6.5 0 0 1 13 0" />
          <path d="M16 5.5a3.5 3.5 0 0 1 0 7" />
          <path d="M18 14.5a5.5 5.5 0 0 1 3.5 5.5" />
        </svg>
      );
    case "copy":
      return (
        <svg {...common}>
          <rect x="9" y="9" width="11" height="12" rx="2" />
          <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1" />
        </svg>
      );
    case "undo":
      return (
        <svg {...common}>
          <path d="M9 7 4 12l5 5" />
          <path d="M4 12h9a6 6 0 0 1 6 6v1" />
        </svg>
      );
    case "redo":
      return (
        <svg {...common}>
          <path d="m15 7 5 5-5 5" />
          <path d="M20 12h-9a6 6 0 0 0-6 6v1" />
        </svg>
      );
    case "sparkles":
      return (
        <svg {...common}>
          <path d="m12 3 1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z" />
          <path d="m19 16 .8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8z" />
        </svg>
      );
    case "download":
      return (
        <svg {...common}>
          <path d="M12 3v12" />
          <path d="m7.5 10.5 4.5 4.5 4.5-4.5" />
          <path d="M4 19h16" />
        </svg>
      );
    case "templates":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="7" height="7" rx="1" />
          <rect x="14" y="3" width="7" height="7" rx="1" />
          <rect x="3" y="14" width="7" height="7" rx="1" />
          <rect x="14" y="14" width="7" height="7" rx="1" />
        </svg>
      );
    case "wallet":
      return (
        <svg {...common}>
          <path d="M4 7a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v11a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2z" />
          <path d="M3 9h18" />
          <path d="M16 14h2" />
        </svg>
      );
    case "receipt":
      return (
        <svg {...common}>
          <path d="M6 3h12v18l-3-2-3 2-3-2-3 2z" />
          <path d="M9 8h6" />
          <path d="M9 12h6" />
        </svg>
      );
    case "check-square":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="18" height="18" rx="2" />
          <path d="m8 12 3 3 5-6" />
        </svg>
      );
    case "calendar":
      return (
        <svg {...common}>
          <rect x="3" y="5" width="18" height="16" rx="2" />
          <path d="M8 3v4" />
          <path d="M16 3v4" />
          <path d="M3 10h18" />
        </svg>
      );
    case "ticket":
      return (
        <svg {...common}>
          <path d="M3 8a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v2a2 2 0 0 0 0 4v2a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-2a2 2 0 0 0 0-4z" />
          <path d="M14 6v12" />
        </svg>
      );
    case "box":
      return (
        <svg {...common}>
          <path d="m12 3 8 4.5v9L12 21l-8-4.5v-9z" />
          <path d="m4 7.5 8 4.5 8-4.5" />
          <path d="M12 12v9" />
        </svg>
      );
    case "kanban":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="5" height="16" rx="1.5" />
          <rect x="10" y="4" width="5" height="11" rx="1.5" />
          <rect x="17" y="4" width="4" height="7" rx="1.5" />
        </svg>
      );
    case "cut":
      return (
        <svg {...common}>
          <circle cx="6" cy="6" r="2.5" />
          <circle cx="6" cy="18" r="2.5" />
          <path d="M8 8l11 11" />
          <path d="M8 16 19 5" />
        </svg>
      );
    case "paste":
      return (
        <svg {...common}>
          <path d="M9 4h6v3H9z" />
          <path d="M9 6H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-3" />
          <path d="M8 12h8" />
          <path d="M8 16h6" />
        </svg>
      );
    case "format-painter":
      return (
        <svg {...common}>
          <path d="M4 5h12v5H4z" />
          <path d="M16 7h3v4h-7v3" />
          <path d="M12 14v6h-2v-6" />
        </svg>
      );
    case "fill":
      return (
        <svg {...common}>
          <path d="m5 12 7-7 6 6-7 7z" />
          <path d="M4 20h11" />
          <path d="M19 15c1 1.4 1 2.6 0 3.5-1-.9-1-2.1 0-3.5z" />
        </svg>
      );
    case "font-color":
      return (
        <svg {...common}>
          <path d="M6 18 12 5l6 13" />
          <path d="M8.5 13h7" />
          <path d="M4 21h16" />
        </svg>
      );
    case "borders":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="18" height="18" rx="1" />
          <path d="M3 12h18" />
          <path d="M12 3v18" />
          <path d="M3 7.5h18" strokeDasharray="1.5 2" />
        </svg>
      );
    case "font-increase":
      return (
        <svg {...common}>
          <path d="m4 18 5-12 5 12" />
          <path d="M6 14h6" />
          <path d="M17 8v8" />
          <path d="M14 11h6" />
        </svg>
      );
    case "font-decrease":
      return (
        <svg {...common}>
          <path d="m4 18 5-12 5 12" />
          <path d="M6 14h6" />
          <path d="M14 11h6" />
        </svg>
      );
    case "align-left":
      return (
        <svg {...common}>
          <path d="M4 6h16" />
          <path d="M4 10h10" />
          <path d="M4 14h16" />
          <path d="M4 18h10" />
        </svg>
      );
    case "align-center":
      return (
        <svg {...common}>
          <path d="M4 6h16" />
          <path d="M7 10h10" />
          <path d="M4 14h16" />
          <path d="M7 18h10" />
        </svg>
      );
    case "align-right":
      return (
        <svg {...common}>
          <path d="M4 6h16" />
          <path d="M10 10h10" />
          <path d="M4 14h16" />
          <path d="M10 18h10" />
        </svg>
      );
    case "align-top":
      return (
        <svg {...common}>
          <path d="M4 4h16" />
          <path d="M9 8v10" />
          <path d="M15 8v6" />
        </svg>
      );
    case "align-middle":
      return (
        <svg {...common}>
          <path d="M4 12h16" />
          <path d="M9 6v12" />
          <path d="M15 8v8" />
        </svg>
      );
    case "align-bottom":
      return (
        <svg {...common}>
          <path d="M4 20h16" />
          <path d="M9 6v10" />
          <path d="M15 10v6" />
        </svg>
      );
    case "orientation":
      return (
        <svg {...common}>
          <path d="M5 17 16 6" />
          <path d="m12 6 4 0 0 4" />
          <path d="M5 11.5 9 7.5" strokeWidth="1.5" />
          <path d="M9.5 16l4-4" strokeWidth="1.5" />
          <path d="M4 20h16" />
        </svg>
      );
    case "indent-increase":
      return (
        <svg {...common}>
          <path d="M4 6h16" />
          <path d="M10 10h10" />
          <path d="M10 14h10" />
          <path d="M4 18h16" />
          <path d="m4 10 4 2-4 2z" fill="currentColor" stroke="none" />
        </svg>
      );
    case "indent-decrease":
      return (
        <svg {...common}>
          <path d="M4 6h16" />
          <path d="M10 10h10" />
          <path d="M10 14h10" />
          <path d="M4 18h16" />
          <path d="m8 10-4 2 4 2z" fill="currentColor" stroke="none" />
        </svg>
      );
    case "wrap-text":
      return (
        <svg {...common}>
          <path d="M4 6h16" />
          <path d="M4 12h12a3 3 0 1 1 0 6h-4" />
          <path d="m14 16-2 2 2 2" />
          <path d="M4 18h4" />
        </svg>
      );
    case "merge":
      return (
        <svg {...common}>
          <rect x="3" y="6" width="18" height="12" rx="1" />
          <path d="M8 12h8" />
          <path d="m10 9-3 3 3 3" />
          <path d="m14 9 3 3-3 3" />
        </svg>
      );
    case "merge-across":
      return (
        <svg {...common}>
          <rect x="3" y="6" width="8" height="12" rx="1" />
          <rect x="13" y="6" width="8" height="12" rx="1" />
          <path d="M7 12h10" />
          <path d="m8.5 10 2 2-2 2" />
          <path d="m15.5 10-2 2 2 2" />
        </svg>
      );
    case "unmerge":
      return (
        <svg {...common}>
          <rect x="3" y="6" width="8" height="12" rx="1" />
          <rect x="13" y="6" width="8" height="12" rx="1" />
          <path d="m9 3 6 18" />
        </svg>
      );
    case "currency":
      return (
        <svg {...common}>
          <path d="M15 6c-1-1-2.2-1.5-3.5-1.5C9 4.5 7.5 6 7.5 8c0 4 7 2 7 6 0 2-1.6 3.5-4 3.5-1.5 0-3-.6-4-1.7" />
          <path d="M12 3v18" />
        </svg>
      );
    case "percent":
      return (
        <svg {...common}>
          <path d="m5 19 14-14" />
          <circle cx="7" cy="7" r="2.5" />
          <circle cx="17" cy="17" r="2.5" />
        </svg>
      );
    case "comma":
      return (
        <svg {...common}>
          <path d="M4 9h3v4H4z" fill="currentColor" stroke="none" opacity="0.35" />
          <path d="M11 9h3v4h-3z" fill="currentColor" stroke="none" opacity="0.35" />
          <path d="M17 9h3v4h-3z" fill="currentColor" stroke="none" opacity="0.35" />
          <path d="M10.5 14.5c0 2-.9 3.5-2.5 4.3" strokeWidth="2.2" />
          <circle cx="9.8" cy="14" r="1.2" fill="currentColor" stroke="none" />
        </svg>
      );
    case "decimals-increase":
      return (
        <svg {...common}>
          <circle cx="4.5" cy="10.5" r="1" fill="currentColor" stroke="none" />
          <ellipse cx="9.2" cy="8.5" rx="2" ry="3" />
          <ellipse cx="15.2" cy="8.5" rx="2" ry="3" />
          <path d="M6 17h12" />
          <path d="m15 14 3 3-3 3" />
        </svg>
      );
    case "decimals-decrease":
      return (
        <svg {...common}>
          <circle cx="4.5" cy="10.5" r="1" fill="currentColor" stroke="none" />
          <ellipse cx="9.2" cy="8.5" rx="2" ry="3" />
          <ellipse cx="15.2" cy="8.5" rx="2" ry="3" />
          <path d="M18 17H6" />
          <path d="m9 14-3 3 3 3" />
        </svg>
      );
    case "clear-format":
      return (
        <svg {...common}>
          <path d="m4 15 4-9 4 9" />
          <path d="M5.5 12h5" />
          <path d="m13 17 4.5-5 3.5 3-4.5 5H13z" />
          <path d="M11 20h9" />
        </svg>
      );
    case "format-cells":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="14" height="14" rx="1.5" />
          <path d="M3 8h14M8 3v14" />
          <path d="M14 19h6M17 16v6" />
        </svg>
      );
    case "conditional":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="18" height="18" rx="2" />
          <path d="M7 8h5" />
          <path d="M7 12h10" />
          <path d="M7 16h7" />
          <circle cx="16.5" cy="8" r="1.5" fill="currentColor" stroke="none" />
        </svg>
      );
    case "table":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="3.5" y="4.5" width="17" height="4.5" fill="currentColor" fillOpacity="0.22" stroke="none" />
          <path d="M3 9h18" />
          <path d="M3 14.5h18" />
          <path d="M9 9v11" />
          <path d="M15 9v11" />
        </svg>
      );
    case "cell-styles":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="18" height="18" rx="2" />
          <path d="M3 9h18" />
          <path d="M9 3v18" />
          <path d="M13 15.5 18 10.5l1 1-5 5-2 .5z" />
        </svg>
      );
    case "insert":
      return (
        <svg {...common}>
          <rect x="4" y="4" width="16" height="16" rx="2" />
          <path d="M12 8v8" />
          <path d="M8 12h8" />
        </svg>
      );
    case "delete":
      return (
        <svg {...common}>
          <path d="M4 7h16" />
          <path d="M9 7V4h6v3" />
          <path d="M6 7l1 13h10l1-13" />
          <path d="M10 11v6" />
          <path d="M14 11v6" />
        </svg>
      );
    case "sort-asc":
      return (
        <svg {...common}>
          <path d="M8 19V5" />
          <path d="m5 8 3-3 3 3" />
          <path d="M13 8h7" />
          <path d="M13 12h5" />
          <path d="M13 16h3" />
        </svg>
      );
    case "sort-desc":
      return (
        <svg {...common}>
          <path d="M8 5v14" />
          <path d="m5 16 3 3 3-3" />
          <path d="M13 8h3" />
          <path d="M13 12h5" />
          <path d="M13 16h7" />
        </svg>
      );
    case "filter":
      return (
        <svg {...common}>
          <path d="M4 5h16l-6 7v6l-4 2v-8z" />
        </svg>
      );
    case "find":
      return (
        <svg {...common}>
          <circle cx="11" cy="11" r="6" />
          <path d="m16 16 5 5" />
        </svg>
      );
    case "replace":
      return (
        <svg {...common}>
          <path d="M4 8h13l-3-3" />
          <path d="M20 16H7l3 3" />
          <path d="M17 8 20 5" />
          <path d="M7 16 4 19" />
        </svg>
      );
    case "go-to":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="7" />
          <path d="M12 2v4" />
          <path d="M12 18v4" />
          <path d="M2 12h4" />
          <path d="M18 12h4" />
          <circle cx="12" cy="12" r="2" fill="currentColor" stroke="none" />
        </svg>
      );
    case "select-all":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="18" height="18" rx="1.5" />
          <path d="M3 9h18" strokeDasharray="2 2" />
          <path d="M9 3v18" strokeDasharray="2 2" />
          <path d="M3 9L9 3v6z" fill="currentColor" stroke="none" />
        </svg>
      );
    case "sum":
      return (
        <svg {...common}>
          <path d="M18 5H6l6 7-6 7h12" />
        </svg>
      );
    case "fill-down":
      return (
        <svg {...common}>
          <path d="M12 4v14" />
          <path d="m7 13 5 5 5-5" />
          <path d="M5 21h14" />
        </svg>
      );
    case "fill-right":
      return (
        <svg {...common}>
          <path d="M4 12h14" />
          <path d="m13 7 5 5-5 5" />
          <path d="M21 5v14" />
        </svg>
      );
    case "fill-up":
      return (
        <svg {...common}>
          <path d="M12 20V6" />
          <path d="m7 11 5-5 5 5" />
          <path d="M5 3h14" />
        </svg>
      );
    case "fill-left":
      return (
        <svg {...common}>
          <path d="M20 12H6" />
          <path d="m11 7-5 5 5 5" />
          <path d="M3 5v14" />
        </svg>
      );
    case "clear":
      return (
        <svg {...common}>
          <path d="M4 16 12 6l7 5-6 8z" />
          <path d="M4 20h16" />
          <path d="m9 11 5 4" />
          <path d="m16 15 5 5" />
          <path d="m21 15-5 5" />
        </svg>
      );
    case "sensitivity":
      return (
        <svg {...common}>
          <path d="M12 3 5 6v5c0 4.5 2.8 7.8 7 10 4.2-2.2 7-5.5 7-10V6z" />
          <path d="M12 8v5" />
          <path d="M12 16h.01" />
        </svg>
      );
    case "add-ins":
      return (
        <svg {...common}>
          <path d="M9 3h6v5h5v6h-5v5H9v-5H4V8h5z" />
        </svg>
      );
    case "comment":
      return (
        <svg {...common}>
          <path d="M4 5h16a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1H9l-5 3v-3a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1z" />
          <path d="M8 9h8" />
          <path d="M8 13h5" />
        </svg>
      );
    case "search":
      return (
        <svg {...common}>
          <circle cx="10.5" cy="10.5" r="6.5" />
          <path d="m15.5 15.5 5 5" />
        </svg>
      );
    case "draw":
      return (
        <svg {...common}>
          <path d="m4 20 4-1 11-11-3-3L5 16z" />
          <path d="m13 8 3 3" />
        </svg>
      );
    case "automate":
      return (
        <svg {...common}>
          <path d="M13 2 4 14h7l-1 8 9-12h-7z" />
        </svg>
      );
    case "code":
      return (
        <svg {...common}>
          <path d="m8 7-5 5 5 5" />
          <path d="m16 7 5 5-5 5" />
          <path d="m13 5-2 14" />
        </svg>
      );
    case "help":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="9" />
          <path d="M9.5 9a2.6 2.6 0 1 1 4 2.2c-.8.5-1.5 1-1.5 2.3" />
          <path d="M12 17h.01" />
        </svg>
      );
    case "eye":
      return (
        <svg {...common}>
          <path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z" />
          <circle cx="12" cy="12" r="2.8" />
        </svg>
      );
    case "zoom":
      return (
        <svg {...common}>
          <circle cx="10.5" cy="10.5" r="6.5" />
          <path d="m15.5 15.5 5 5" />
          <path d="M8 10.5h5" />
          <path d="M10.5 8v5" />
        </svg>
      );
    case "grid-view":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <path d="M3 9h18" />
          <path d="M3 14h18" />
          <path d="M9 4v16" />
          <path d="M15 4v16" />
        </svg>
      );
    case "page-layout":
      return (
        <svg {...common}>
          <rect x="5" y="3" width="14" height="18" rx="1.5" />
          <path d="M8 7h8" />
          <path d="M8 10h5" />
          <path d="M3 6v2" />
          <path d="M3 16v2" />
          <path d="M21 6v2" />
          <path d="M21 16v2" />
        </svg>
      );
    case "page-break":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <path d="M3 12h5" strokeDasharray="2 2" />
          <path d="M10 12h4" strokeDasharray="2 2" />
          <path d="M16 12h5" strokeDasharray="2 2" />
          <path d="M7 8h10" />
          <path d="M7 16h10" />
        </svg>
      );
    case "zoom-in":
      return (
        <svg {...common}>
          <circle cx="10.5" cy="10.5" r="6.5" />
          <path d="m15.5 15.5 5 5" />
          <path d="M8 10.5h5" />
          <path d="M10.5 8v5" />
        </svg>
      );
    case "zoom-out":
      return (
        <svg {...common}>
          <circle cx="10.5" cy="10.5" r="6.5" />
          <path d="m15.5 15.5 5 5" />
          <path d="M8 10.5h5" />
        </svg>
      );
    case "chevron-down":
      return (
        <svg {...common}>
          <path d="m6 9 6 6 6-6" />
        </svg>
      );
    case "chevron-left":
      return (
        <svg {...common}>
          <path d="m15 6-6 6 6 6" />
        </svg>
      );
    case "chevron-right":
      return (
        <svg {...common}>
          <path d="m9 6 6 6-6 6" />
        </svg>
      );
    case "image":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <circle cx="8.5" cy="9.5" r="1.5" />
          <path d="m4 17 5-4 4 3 3-2 4 4" />
        </svg>
      );
    case "text-box":
      return (
        <svg {...common}>
          <rect x="3" y="5" width="18" height="14" rx="2" />
          <path d="M8 9v6" />
          <path d="M6.5 9H9.5" />
          <path d="M11 15V9" />
          <path d="M15 9v6" />
          <path d="M15 9h3" />
        </svg>
      );
    case "link":
      return (
        <svg {...common}>
          <path d="M10 13a4 4 0 0 0 5.7 0l2.8-2.8a4 4 0 0 0-5.7-5.7L11 6.3" />
          <path d="M14 11a4 4 0 0 0-5.7 0l-2.8 2.8a4 4 0 0 0 5.7 5.7l1.8-1.8" />
        </svg>
      );
    case "pencil":
      return (
        <svg {...common}>
          <path d="m4 20 4-1 11-11-3-3L5 16z" />
          <path d="m13 8 3 3" />
        </svg>
      );
    case "duplicate":
      return (
        <svg {...common}>
          <rect x="8" y="8" width="12" height="12" rx="1.5" />
          <path d="M4 16V5a1 1 0 0 1 1-1h11" />
        </svg>
      );
    case "plus":
      return (
        <svg {...common}>
          <path d="M12 5v14" />
          <path d="M5 12h14" />
        </svg>
      );
    case "lock":
      return (
        <svg {...common}>
          <rect x="5" y="10" width="14" height="10" rx="2" />
          <path d="M8 10V7a4 4 0 0 1 8 0v3" />
          <path d="M12 14v2" />
        </svg>
      );
    case "unlock":
      return (
        <svg {...common}>
          <rect x="5" y="10" width="14" height="10" rx="2" />
          <path d="M8 10V7a4 4 0 0 1 7.5-2" />
          <path d="M12 14v2" />
        </svg>
      );
    case "expand":
      return (
        <svg {...common}>
          <path d="m8 9 4-4 4 4" />
          <path d="m8 15 4 4 4-4" />
        </svg>
      );
    case "accessibility":
      return (
        <svg {...common}>
          <circle cx="12" cy="5" r="2" />
          <path d="M4 9h16" />
          <path d="M12 9v5" />
          <path d="m12 14-4 7" />
          <path d="m12 14 4 7" />
        </svg>
      );
    case "check":
      return (
        <svg {...common}>
          <path d="m5 12.5 4.5 4.5L19 7" />
        </svg>
      );
    case "more":
      return (
        <svg {...common}>
          <circle cx="5" cy="12" r="1.6" fill="currentColor" stroke="none" />
          <circle cx="12" cy="12" r="1.6" fill="currentColor" stroke="none" />
          <circle cx="19" cy="12" r="1.6" fill="currentColor" stroke="none" />
        </svg>
      );
    // ---- Insert ----
    case "pivot-table":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <path d="M3 9h18M9 9v11" />
          <path d="M12.5 13h5M12.5 16.5h5" />
          <path d="M5.5 6.2h1.8" strokeOpacity="0.55" />
        </svg>
      );
    case "pivot-table-recommended":
      return (
        <svg {...common}>
          <rect x="3" y="6" width="15" height="14" rx="2" />
          <path d="M3 10.5h15M8 10.5V20" />
          <path d="M18.5 3l.8 1.9 1.9.8-1.9.8-.8 1.9-.8-1.9-1.9-.8 1.9-.8z" fill="currentColor" fillOpacity="0.16" />
        </svg>
      );
    case "pivot-chart":
      return (
        <svg {...common}>
          <path d="M3 20h18" />
          <rect x="5" y="11" width="4" height="9" rx="1" />
          <rect x="11" y="6.5" width="4" height="13.5" rx="1" />
          <rect x="17" y="13" width="3" height="7" rx="1" />
          <path d="M4.5 6.5h5M7 4v5" strokeOpacity="0.65" />
        </svg>
      );
    case "forms":
      return (
        <svg {...common}>
          <rect x="5" y="3" width="14" height="18" rx="2" />
          <rect x="8" y="7" width="3" height="3" rx="0.6" />
          <path d="m8.7 8.5.9.9 1.6-1.7" />
          <path d="M13 8.5h3M13 14.5h3M13 19h3" />
          <rect x="8" y="14" width="3" height="3" rx="0.6" />
        </svg>
      );
    case "illustrations":
      return (
        <svg {...common}>
          <rect x="3" y="5" width="12" height="10" rx="1.5" />
          <path d="m17 11 1.4 3.1L21.5 15.5l-3.1 1.4L17 20l-1.4-3.1-3.1-1.4 3.1-1.4z" fill="currentColor" fillOpacity="0.2" />
          <path d="m5 13 3-3 2.5 2.5" />
        </svg>
      );
    case "picture":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <circle cx="8.5" cy="9.5" r="1.6" />
          <path d="m4 17 5-4 4 3 3-2 4 4" />
        </svg>
      );
    case "shape":
      return (
        <svg {...common}>
          <rect x="3.5" y="4" width="11" height="11" rx="1.5" />
          <circle cx="15.5" cy="15.5" r="4.5" />
        </svg>
      );
    case "checkbox":
      return (
        <svg {...common}>
          <rect x="4" y="4" width="16" height="16" rx="3" />
          <path d="m7.5 12 3 3 6-6.5" />
        </svg>
      );
    case "chart-types":
      return (
        <svg {...common}>
          <path d="M3 20h18" />
          <rect x="5" y="13" width="3" height="7" rx="0.5" fill="currentColor" fillOpacity="0.18" />
          <rect x="10.5" y="9" width="3" height="11" rx="0.5" fill="currentColor" fillOpacity="0.18" />
          <rect x="16" y="11" width="3" height="9" rx="0.5" fill="currentColor" fillOpacity="0.18" />
          <path d="m5 9 5.5-4 5.5 3 4-4" />
        </svg>
      );
    case "chart-map":
      return (
        <svg {...common}>
          <path d="M3 6.5 9 4l6 2 6-2v13.5L15 20l-6-2-6 2z" />
          <path d="M9 4v14M15 6v14" />
        </svg>
      );
    case "sparklines":
      return (
        <svg {...common}>
          <path d="M4 12l4-5 3 4 4-6 5 7" />
          <rect x="4" y="18" width="16" height="2.5" rx="1" />
        </svg>
      );
    case "sparkline-line":
      return (
        <svg {...common}>
          <path d="M4 12Q8 4 12 12T20 12" fill="none" stroke="currentColor" strokeWidth={1.8} />
        </svg>
      );
    case "sparkline-column":
      return (
        <svg {...common}>
          <rect x="5" y="9" width="3" height="7" />
          <rect x="9" y="5" width="3" height="11" />
          <rect x="13" y="12" width="3" height="4" />
          <rect x="17" y="7" width="3" height="9" />
        </svg>
      );
    case "sparkline-winloss":
      return (
        <svg {...common}>
          <path d="M4 12h16" />
          <rect x="5.5" y="6" width="2.5" height="6" rx="0.5" fill="currentColor" stroke="none" />
          <rect x="9.5" y="12" width="2.5" height="6" rx="0.5" />
          <rect x="13.5" y="7" width="2.5" height="5" rx="0.5" fill="currentColor" stroke="none" />
          <rect x="17.5" y="12" width="2.5" height="6" rx="0.5" />
        </svg>
      );
    case "slicer":
      return (
        <svg {...common}>
          <rect x="4" y="3.5" width="16" height="17" rx="2" />
          <path d="M4 8.5h16" />
          <rect x="7" y="11" width="4" height="2.2" rx="1.1" fill="currentColor" stroke="none" />
          <rect x="13" y="11" width="4" height="2.2" rx="1.1" />
          <rect x="7" y="15" width="4" height="2.2" rx="1.1" />
          <rect x="13" y="15" width="4" height="2.2" rx="1.1" fill="currentColor" stroke="none" />
        </svg>
      );
    case "timeline":
      return (
        <svg {...common}>
          <path d="M3 12h18" />
          <path d="M7 12V7h4" />
          <circle cx="7" cy="12" r="2" fill="currentColor" stroke="none" />
          <circle cx="13" cy="12" r="1.7" />
          <path d="M17 12v5h4" />
          <circle cx="17" cy="12" r="1.7" />
        </svg>
      );
    case "symbols":
      return (
        <svg {...common}>
          <rect x="3.5" y="3.5" width="17" height="17" rx="2.5" />
          <path d="M8 6.7v4.6M5.7 9h4.6" />
          <path d="M13.5 9h4" />
          <path d="M13.5 14.5h4M13.5 17h4" />
          <path d="m6.3 14.5 3.4 3.4M9.7 14.5l-3.4 3.4" />
        </svg>
      );
    case "draw-pen":
      return (
        <svg {...common}>
          <path d="M4 20l1.3-4 10.9-10.9a2.1 2.1 0 0 1 3 3L8.3 19z" />
          <path d="m14.8 6.6 2.9 2.9" />
          <path d="M4 20h4" />
        </svg>
      );
    case "draw-eraser":
      return (
        <svg {...common}>
          <path d="M14.5 4.5 19.5 9.5 11 18H7.5L4 14.5z" />
          <path d="m9.5 9.5 5 5" />
          <path d="M11 18h9" />
        </svg>
      );
    case "draw-highlighter":
      return (
        <svg {...common}>
          <path d="M8.5 14.5 15 8l4 4-6.5 6.5H10L8.5 17z" />
          <path d="M8.5 14.5 6 17v3h4l1.5-1.5" />
          <path d="M4 20h11" strokeWidth="2.6" />
        </svg>
      );
    case "draw-colors":
      return (
        <svg {...common}>
          <path d="M12 3a9 9 0 1 0 0 18c1.4 0 2.1-.9 1.7-2-.4-1 .2-2 1.4-2H17a4 4 0 0 0 4-4c0-5.2-4-10-9-10z" />
          <circle cx="7.5" cy="10" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="10.5" cy="7.2" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="14.5" cy="7.8" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="7.8" cy="14.2" r="1.1" fill="currentColor" stroke="none" />
        </svg>
      );
    case "draw-add-pen":
      return (
        <svg {...common}>
          <path d="M4 20l1.3-4 9.2-9.2 2.7 2.7L8 18.7z" />
          <path d="m13.4 7.6 2.7 2.7" />
          <path d="M18 13.5v6M15 16.5h6" />
        </svg>
      );
    case "draw-ink-shape":
      return (
        <svg {...common}>
          <rect x="3.5" y="4.5" width="9.5" height="9.5" rx="1.5" />
          <circle cx="16" cy="15.5" r="4.5" />
          <path d="m15 4 3.5 3.5M18.5 4 15 7.5" />
        </svg>
      );
    case "draw-ink-math":
      return (
        <svg {...common}>
          <path d="M3.5 13.5 6 18l3-10h11" />
          <path d="m13.5 12 4 6M17.5 12l-4 6" />
        </svg>
      );
    case "draw-ink-replay":
      return (
        <svg {...common}>
          <path d="M4 12a8 8 0 1 0 2.4-5.7" />
          <path d="M4 4.5V8h3.5" />
          <path d="M10.5 9 15 12l-4.5 3z" fill="currentColor" stroke="none" />
        </svg>
      );
    case "draw-ink-help":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="9" />
          <path d="M9.5 9.2a2.6 2.6 0 1 1 3.8 2.3c-.9.5-1.3 1-1.3 2" />
          <circle cx="12" cy="17" r="1" fill="currentColor" stroke="none" />
        </svg>
      );
    case "chart-column":
      return (
        <svg {...common}>
          <path d="M4 20h16" />
          <rect x="6" y="11" width="3.5" height="9" rx="0.6" />
          <rect x="11" y="7" width="3.5" height="13" rx="0.6" />
          <rect x="16" y="13" width="3.5" height="7" rx="0.6" />
        </svg>
      );
    case "chart-bar":
      return (
        <svg {...common}>
          <path d="M4 4v16" />
          <rect x="7" y="6" width="12" height="3.4" rx="0.6" />
          <rect x="7" y="11" width="9" height="3.4" rx="0.6" />
          <rect x="7" y="16" width="6" height="3.4" rx="0.6" />
        </svg>
      );
    case "chart-line":
      return (
        <svg {...common}>
          <path d="M4 4v16h16" />
          <path d="m7 15 3.5-5 3 3 4-6.5" />
        </svg>
      );
    case "chart-area":
      return (
        <svg {...common}>
          <path d="M4 4v16h16" />
          <path d="M7 17v-6l4-3 4 4 3-4v9z" fill="currentColor" fillOpacity="0.2" />
        </svg>
      );
    case "chart-pie":
      return (
        <svg {...common}>
          <path d="M11 4a8 8 0 1 0 9 9h-9z" />
          <path d="M13.5 3.2A8 8 0 0 1 20.8 10.5h-7.3z" />
        </svg>
      );
    case "theme":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="8.5" />
          <path d="M12 3.5a8.5 8.5 0 0 1 0 17z" fill="currentColor" fillOpacity="0.26" stroke="none" />
          <path d="M12 3.5v17" />
        </svg>
      );
    case "headings":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <rect x="4" y="5" width="16" height="3.5" fill="currentColor" fillOpacity="0.17" stroke="none" />
          <path d="M3 9h18M3 14h18M9 9v11" />
        </svg>
      );
    case "refresh":
      return (
        <svg {...common}>
          <path d="M20 11a8 8 0 0 0-14.9-3" />
          <path d="M4 5v4h4" />
          <path d="M4 13a8 8 0 0 0 14.9 3" />
          <path d="M20 19v-4h-4" />
        </svg>
      );
    case "text-columns":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <path d="M12 4v16" />
          <path d="M6 8h3M6 12h3M6 16h3M15 8h3M15 12h3M15 16h3" />
        </svg>
      );
    case "word-count":
      return (
        <svg {...common}>
          <rect x="4" y="3" width="16" height="18" rx="2" />
          <path d="M7.5 9h9" />
          <path d="M7.5 13h5" />
          <text x="7.5" y="18.2" fontSize="6" fontWeight="700" fill="currentColor" stroke="none" fontFamily="sans-serif">123</text>
        </svg>
      );
    case "freeze":
      return (
        <svg {...common}>
          <path d="M12 3v18M4.2 7.5l15.6 9M19.8 7.5l-15.6 9" />
          <path d="M9.4 4.2 12 6l2.6-1.8M9.4 19.8 12 18l2.6 1.8" />
          <path d="m5.8 10.8-1.6 1.2 1.6 1.2M18.2 10.8l1.6 1.2-1.6 1.2" />
        </svg>
      );
    case "function":
      return (
        <svg {...common}>
          <path d="M14.5 4.5c-2.2 0-3.4 1.4-3.8 3.6L9.3 15c-.3 1.8-1.2 3-2.8 3.5" />
          <path d="M7 10h7" />
          <path d="M14.5 13.5 19 19M19 13.5 14.5 19" />
        </svg>
      );
    case "margins":
      return (
        <svg {...common}>
          <rect x="5" y="3" width="14" height="18" rx="2" />
          <path d="M9 8v8M15 8v8" />
          <path d="M9 10.5 7.5 12 9 13.5M15 10.5 16.5 12 15 13.5" />
        </svg>
      );
    case "line-weight":
      return (
        <svg {...common}>
          <path d="M4 7h16" strokeWidth="1" />
          <path d="M4 12h16" strokeWidth="2" />
          <path d="M4 17h16" strokeWidth="3" />
        </svg>
      );
    case "banded-rows":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <rect x="4" y="9.6" width="16" height="4.2" fill="currentColor" fillOpacity="0.16" stroke="none" />
          <path d="M3 9.3h18M3 14.7h18M9 4v16" />
        </svg>
      );
    case "name-tag":
      return (
        <svg {...common}>
          <path d="M3.5 12.5V4.5h8l8.5 8.5-8 8z" />
          <circle cx="8.5" cy="8.5" r="1.5" />
        </svg>
      );
    case "name-manager":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <path d="M7 9h3M13 9h4M7 13h3M13 13h4M7 17h3M13 17h4" />
        </svg>
      );
    // ---- Excel parity & fixed distinct icons ----
    case "strikethrough":
      return (
        <svg {...common}>
          <path d="M16 7.5c-.6-1.5-2.1-2.5-4-2.5-2.2 0-4 1.3-4 3 0 1 .5 1.8 1.4 2.4" />
          <path d="M7.6 16.5c.7 1.5 2.3 2.5 4.4 2.5 2.5 0 4.2-1.4 4.2-3.2 0-1-.5-1.8-1.5-2.3" />
          <path d="M4 12h16" strokeWidth="2" />
        </svg>
      );
    case "border-outside":
      return (
        <svg {...common}>
          <rect x="3.5" y="3.5" width="17" height="17" rx="1" strokeWidth="2" />
          <path d="M3.5 12h17" strokeDasharray="2 2.2" strokeOpacity="0.45" />
          <path d="M12 3.5v17" strokeDasharray="2 2.2" strokeOpacity="0.45" />
        </svg>
      );
    case "border-top":
      return (
        <svg {...common}>
          <rect x="4" y="4" width="16" height="16" rx="1" strokeDasharray="2 2" strokeOpacity="0.5" />
          <path d="M3.5 4h17" strokeWidth="2.4" />
        </svg>
      );
    case "border-bottom":
      return (
        <svg {...common}>
          <rect x="4" y="4" width="16" height="16" rx="1" strokeDasharray="2 2" strokeOpacity="0.5" />
          <path d="M3.5 20h17" strokeWidth="2.4" />
        </svg>
      );
    case "border-none":
      return (
        <svg {...common}>
          <rect x="4" y="4" width="16" height="16" rx="1" strokeDasharray="2 2" strokeOpacity="0.55" />
          <path d="M5 19 19 5" strokeOpacity="0.8" />
        </svg>
      );
    case "freeze-panes":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="3.5" y="4.5" width="17" height="5" fill="currentColor" fillOpacity="0.2" stroke="none" />
          <rect x="3.5" y="4.5" width="5.5" height="15" fill="currentColor" fillOpacity="0.2" stroke="none" />
          <path d="M3 9.5h18" strokeWidth="2" />
          <path d="M9 4v16" strokeWidth="2" />
        </svg>
      );
    case "freeze-row":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="3.5" y="4.5" width="17" height="5" fill="currentColor" fillOpacity="0.28" stroke="none" />
          <path d="M3 9.5h18" strokeWidth="2.2" />
          <path d="M9 9.5v10.5M15 9.5v10.5" strokeOpacity="0.45" />
        </svg>
      );
    case "freeze-col":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="3.5" y="4.5" width="6" height="15" fill="currentColor" fillOpacity="0.28" stroke="none" />
          <path d="M9.5 4v16" strokeWidth="2.2" />
          <path d="M9.5 9.5h11.5M9.5 14.5h11.5" strokeOpacity="0.45" />
        </svg>
      );
    case "unfreeze":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" strokeDasharray="2.5 2" />
          <path d="M9.5 4v16M3 9.5h18" strokeOpacity="0.45" />
          <path d="m14 12.5 4 4M18 12.5l-4 4" strokeWidth="2" />
        </svg>
      );
    case "row-insert":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="3.5" y="9.5" width="17" height="5" fill="currentColor" fillOpacity="0.22" stroke="none" />
          <path d="M3 9.5h18M3 14.5h18" />
          <path d="M12 10v4M10 12h4" strokeWidth="2" />
        </svg>
      );
    case "row-delete":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="3.5" y="9.5" width="17" height="5" fill="currentColor" fillOpacity="0.16" stroke="none" />
          <path d="M3 9.5h18M3 14.5h18" />
          <path d="M9.5 12h5" strokeWidth="2.2" />
        </svg>
      );
    case "col-insert":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="9.5" y="4.5" width="5" height="15" fill="currentColor" fillOpacity="0.22" stroke="none" />
          <path d="M9.5 4v16M14.5 4v16" />
          <path d="M12 10v4M10 12h4" strokeWidth="2" />
        </svg>
      );
    case "col-delete":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <rect x="9.5" y="4.5" width="5" height="15" fill="currentColor" fillOpacity="0.16" stroke="none" />
          <path d="M9.5 4v16M14.5 4v16" />
          <path d="m10.5 10.5 3 3M13.5 10.5l-3 3" strokeWidth="2" />
        </svg>
      );
    case "hide-row":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <path d="M3 10h18M3 14h18" strokeDasharray="2 2" />
          <path d="M12 7v2M12 15v2" />
        </svg>
      );
    case "hide-col":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="1.5" />
          <path d="M10 4v16M14 4v16" strokeDasharray="2 2" />
          <path d="M6.5 12h2M15.5 12h2" />
        </svg>
      );
    case "comments-list":
      return (
        <svg {...common}>
          <path d="M4 4h12a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H9l-3.5 2.5V13H4a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1z" />
          <path d="M17 9h3a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1h-1v2.5L15.5 18H11" />
        </svg>
      );
    case "note-delete":
      return (
        <svg {...common}>
          <path d="M4 5h16a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H9l-5 3v-3a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1z" />
          <path d="m10 8.5 4 4M14 8.5l-4 4" />
        </svg>
      );
    case "preview":
      return (
        <svg {...common}>
          <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h7" />
          <path d="M14 3v5h5" />
          <circle cx="16" cy="15.5" r="3" />
          <path d="m18.5 18 2.5 2.5" />
        </svg>
      );
    case "rule-add":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="14" height="14" rx="2" />
          <path d="M6 9h8M6 13h5" />
          <path d="M19 14v6M16 17h6" strokeWidth="2" />
        </svg>
      );
    case "clear-rules":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="14" height="14" rx="2" />
          <path d="M6 9h8M6 13h5" />
          <path d="m15.5 14.5 5 5M20.5 14.5l-5 5" strokeWidth="2" />
        </svg>
      );
    case "paste-values":
      return (
        <svg {...common}>
          <path d="M9 4h6v3H9z" />
          <path d="M9 6H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-3" />
          <text x="7.5" y="16.8" fontSize="6.5" fontWeight="700" fill="currentColor" stroke="none" fontFamily="sans-serif">123</text>
        </svg>
      );
    case "paste-formats":
      return (
        <svg {...common}>
          <path d="M9 4h6v3H9z" />
          <path d="M9 6H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-3" />
          <path d="m10 17 4.5-4.5 2 2L12 19H10z" />
        </svg>
      );
    case "transpose":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="10" height="6" rx="1" />
          <rect x="14" y="10" width="6" height="10" rx="1" />
          <path d="M16 5a4 4 0 0 1 3 3" />
          <path d="m19 5.5 0 2.5-2.5 0" />
        </svg>
      );
    case "error-check":
      return (
        <svg {...common}>
          <path d="M12 3 2.8 19a1.5 1.5 0 0 0 1.3 2.2h15.8a1.5 1.5 0 0 0 1.3-2.2z" />
          <path d="M12 9v5" strokeWidth="2" />
          <circle cx="12" cy="17.2" r="1" fill="currentColor" stroke="none" />
        </svg>
      );
    case "show-formulas":
      return (
        <svg {...common}>
          <rect x="3" y="4" width="18" height="16" rx="2" />
          <path d="M10.5 7.5c-1.5 0-2.3 1-2.6 2.5L6.5 16" />
          <path d="M5.5 11.5h4.5" />
          <path d="M13 10.5h5M13 14.5h3.5" />
        </svg>
      );
    case "fx-picker":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="9" />
          <path d="M11.5 7c-1.4 0-2.2.9-2.5 2.4L7.7 16" />
          <path d="M6.8 11.5h4.2" />
          <path d="m12.8 11 3.6 4.8M16.4 11l-3.6 4.8" />
        </svg>
      );
    case "recalc":
      return (
        <svg {...common}>
          <path d="M20 11a8 8 0 0 0-14.9-3" />
          <path d="M4 5v4h4" />
          <path d="M4 13a8 8 0 0 0 14.9 3" />
          <path d="M20 19v-4h-4" />
          <path d="M10 10.5h4M10 13.5h4" strokeWidth="1.6" />
        </svg>
      );
    case "trim":
      return (
        <svg {...common}>
          <path d="M4 6v12" />
          <path d="M20 6v12" />
          <path d="M8 12h8" />
          <path d="m10 9.5-2.5 2.5L10 14.5" />
          <path d="m14 9.5 2.5 2.5-2.5 2.5" />
        </svg>
      );
    case "case-change":
      return (
        <svg {...common}>
          <path d="m3 18 4.5-12L12 18" />
          <path d="M4.5 14h6" />
          <circle cx="17.5" cy="14.5" r="3" />
          <path d="M20.5 11.5V18" />
        </svg>
      );
    case "fill-series":
      return (
        <svg {...common}>
          <path d="M6 6h4v12" />
          <path d="M14 9.5a2.5 2.5 0 0 1 5 0c0 2-5 4-5 6.5h5" />
        </svg>
      );
    case "template-doc":
      return (
        <svg {...common}>
          <rect x="3.5" y="3.5" width="17" height="17" rx="2" />
          <rect x="4" y="4" width="16" height="4.5" fill="currentColor" fillOpacity="0.2" stroke="none" />
          <path d="M3.5 8.5h17M9.5 8.5v12M14.5 13h4M14.5 16.5h4" />
        </svg>
      );
    case "stats":
      return (
        <svg {...common}>
          <path d="M4 19h16" />
          <path d="M7 19v-7M12 19V5M17 19v-10" strokeWidth="2.5" />
        </svg>
      );
    case "multi-sort":
      return (
        <svg {...common}>
          <path d="M6 19V5" />
          <path d="m3.5 8 2.5-3 2.5 3" />
          <path d="M12 6h8M12 10h6M12 14h4M12 18h8" />
          <path d="m19 15.5 2 2.5-2 2.5" strokeOpacity="0.65" />
        </svg>
      );
    case "goal-seek":
      return (
        <svg {...common}>
          <circle cx="12" cy="12" r="8.5" />
          <circle cx="12" cy="12" r="4.5" />
          <circle cx="12" cy="12" r="1.4" fill="currentColor" stroke="none" />
          <path d="m15.5 8.5 5-5M17.5 3.5h3v3" />
        </svg>
      );
    case "palette":
      return (
        <svg {...common}>
          <path d="M12 3a9 9 0 1 0 0 18c1.3 0 2-.9 1.7-2-.3-1 .3-2 1.5-2H17a4 4 0 0 0 4-4c0-5.2-4-10-9-10z" />
          <circle cx="8" cy="11" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="11.5" cy="7.5" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="15.5" cy="9" r="1.1" fill="currentColor" stroke="none" />
        </svg>
      );
    default:
      return null;
  }
}
