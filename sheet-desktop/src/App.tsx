import { useState, type KeyboardEvent } from "react";
import { invoke } from "@tauri-apps/api/core";
import { open, save } from "@tauri-apps/plugin-dialog";

type ColumnMeta = {
  name: string;
  data_type?: string;
};

type QueryPageResult = {
  columns?: Array<ColumnMeta | string>;
  rows?: unknown[][];
  total_rows?: number;
  elapsed_ms?: number;
};

type SqlPreset = {
  label: string;
  sql: string;
};

type SortState = {
  column: string;
  direction: "ASC" | "DESC";
} | null;

type DatasetSchemaInfo = {
  columns: ColumnMeta[];
  rowCount: number | null;
  rawText: string | null;
};

const DEFAULT_DATASET_PATH =
  "/home/awnish/spreadheet/sheet-engine-cli/big_20m.parquet";

const SQL_PRESETS: SqlPreset[] = [
  {
    label: "All Rows",
    sql: "SELECT * FROM data",
  },
  {
    label: "Category Summary",
    sql: "SELECT category, COUNT(*) AS rows, AVG(price) AS avg_price FROM data GROUP BY category ORDER BY category",
  },
  {
    label: "Filtered Slice",
    sql: "SELECT * FROM data WHERE price > 400 AND id > 5000000",
  },
];

function normalizeResult(raw: unknown): {
  columns: ColumnMeta[];
  rows: unknown[][];
  totalRows: number | null;
  elapsedMs: number | null;
} {
  if (!raw || typeof raw !== "object") {
    return { columns: [], rows: [], totalRows: null, elapsedMs: null };
  }

  const res = raw as QueryPageResult;
  const rows = Array.isArray(res.rows) ? res.rows : [];
  const totalRows = typeof res.total_rows === "number" ? res.total_rows : null;
  const elapsedMs = typeof res.elapsed_ms === "number" ? res.elapsed_ms : null;

  const columns: ColumnMeta[] = Array.isArray(res.columns)
    ? res.columns.map((col, idx) =>
        typeof col === "string"
          ? { name: col }
          : {
              name: col?.name ?? `col_${idx}`,
              data_type: col?.data_type,
            }
      )
    : Array.isArray(rows[0])
    ? rows[0].map((_, idx) => ({ name: `col_${idx}` }))
    : [];

  return { columns, rows, totalRows, elapsedMs };
}

function normalizeDatasetInfo(info: unknown): DatasetSchemaInfo {
  if (!info) {
    return { columns: [], rowCount: null, rawText: null };
  }
  if (typeof info === "string") {
    return { columns: [], rowCount: null, rawText: info };
  }
  if (typeof info !== "object") {
    return { columns: [], rowCount: null, rawText: String(info) };
  }

  const obj = info as Record<string, unknown>;
  const rawCols = Array.isArray(obj.columns)
    ? obj.columns
    : Array.isArray(obj.schema)
    ? obj.schema
    : Array.isArray(obj.fields)
    ? obj.fields
    : [];

  const columns: ColumnMeta[] = rawCols.map((col, idx) => {
    if (typeof col === "string") return { name: col };
    if (col && typeof col === "object") {
      const c = col as Record<string, unknown>;
      return {
        name: String(c.name ?? c.field_name ?? `col_${idx}`),
        data_type:
          typeof c.data_type === "string"
            ? c.data_type
            : typeof c.type === "string"
            ? c.type
            : undefined,
      };
    }
    return { name: `col_${idx}` };
  });

  const rowCount =
    typeof obj.row_count === "number"
      ? obj.row_count
      : typeof obj.total_rows === "number"
      ? obj.total_rows
      : typeof obj.num_rows === "number"
      ? obj.num_rows
      : null;

  const rawText =
    columns.length === 0 && rowCount === null ? JSON.stringify(info) : null;

  return { columns, rowCount, rawText };
}

function buildSortedSql(baseSql: string, sort: SortState): string {
  const cleaned = baseSql.trim().replace(/;+\s*$/, "");
  if (!sort) return cleaned;
  const escapedCol = sort.column.replace(/"/g, '""');
  return `SELECT * FROM (${cleaned}) AS _sorted ORDER BY "${escapedCol}" ${sort.direction}`;
}

function formatCell(cell: unknown): {
  text: string;
  isNull: boolean;
  isNumber: boolean;
} {
  if (cell === null || cell === undefined) {
    return { text: "NULL", isNull: true, isNumber: false };
  }
  if (typeof cell === "number") {
    if (!Number.isFinite(cell)) {
      return { text: String(cell), isNull: false, isNumber: false };
    }
    const formatted = Number.isInteger(cell)
      ? cell.toLocaleString()
      : cell.toLocaleString(undefined, { maximumFractionDigits: 4 });
    return { text: formatted, isNull: false, isNumber: true };
  }
  if (typeof cell === "boolean") {
    return { text: cell ? "true" : "false", isNull: false, isNumber: false };
  }
  return { text: String(cell), isNull: false, isNumber: false };
}

export default function App() {
  const [filePath, setFilePath] = useState<string>(DEFAULT_DATASET_PATH);
  const [datasetInfo, setDatasetInfo] = useState<DatasetSchemaInfo | null>(null);
  const [sql, setSql] = useState<string>(SQL_PRESETS[0].sql);
  const [sort, setSort] = useState<SortState>(null);
  const [offset, setOffset] = useState<number>(0);
  const [limit, setLimit] = useState<number>(25);
  const [rawResult, setRawResult] = useState<unknown>(null);
  const [status, setStatus] = useState<string>("Ready — click Open Path first");
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState<boolean>(false);

  async function applyOpenedDataset(targetPath: string) {
    setFilePath(targetPath);
    setRawResult(null);
    setSort(null);
    setOffset(0);
    setStatus("Registering dataset...");
    const info = await invoke("open_dataset", { path: targetPath });
    console.log("open_dataset result:", info);
    setDatasetInfo(normalizeDatasetInfo(info));
    setStatus(`Loaded: ${targetPath}`);
  }

  async function onPickAndOpen() {
    setError(null);
    setBusy(true);
    try {
      const selected = await open({
        multiple: false,
        filters: [
          {
            name: "Datasets",
            extensions: ["parquet", "csv", "xlsx", "arrow", "json"],
          },
        ],
      });

      const chosen = Array.isArray(selected) ? selected[0] : selected;
      const targetPath = chosen || filePath;
      if (!targetPath) {
        setStatus("No file selected");
        return;
      }

      await applyOpenedDataset(targetPath);
    } catch (err) {
      setError(String(err));
      setStatus("Failed to open dataset");
    } finally {
      setBusy(false);
    }
  }

  async function onOpenExistingPath() {
    if (!filePath.trim()) return;
    setError(null);
    setBusy(true);
    try {
      await applyOpenedDataset(filePath.trim());
    } catch (err) {
      setError(String(err));
      setStatus("Failed to open dataset");
    } finally {
      setBusy(false);
    }
  }

  async function runPage(
    nextOffset = offset,
    nextLimit = limit,
    sqlOverride = sql,
    sortOverride: SortState = sort
  ) {
    if (!sqlOverride.trim()) {
      setError("SQL query cannot be empty.");
      setStatus("Query skipped");
      return;
    }

    setError(null);
    setBusy(true);
    const effectiveSql = buildSortedSql(sqlOverride, sortOverride);
    try {
      setStatus(`Querying offset=${nextOffset}, limit=${nextLimit}...`);
      const res = await invoke("run_query_page", {
        sql: effectiveSql,
        offset: nextOffset,
        limit: nextLimit,
      });
      console.log("run_query_page raw result:", res);
      setRawResult(res);
      setOffset(nextOffset);
      setLimit(nextLimit);
      setStatus("Query complete");
    } catch (err) {
      setError(String(err));
      setStatus("Query failed");
    } finally {
      setBusy(false);
    }
  }

  function handleApplyPreset(presetSql: string) {
    setSql(presetSql);
    setSort(null);
    setOffset(0);
  }

  function handleSqlKeyDown(e: KeyboardEvent<HTMLTextAreaElement>) {
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (!busy) {
        void runPage(0, limit, sql, sort);
      }
    }
  }

  function handleToggleSort(columnName: string) {
    if (busy) return;
    let nextSort: SortState;
    if (!sort || sort.column !== columnName) {
      nextSort = { column: columnName, direction: "ASC" };
    } else if (sort.direction === "ASC") {
      nextSort = { column: columnName, direction: "DESC" };
    } else {
      nextSort = null;
    }
    setSort(nextSort);
    void runPage(0, limit, sql, nextSort);
  }

  async function onExport() {
    setError(null);
    setBusy(true);
    try {
      const picked = await save({
        filters: [
          { name: "Data Output", extensions: ["parquet", "csv", "xlsx"] },
        ],
      });
      if (!picked) {
        setStatus("Export cancelled");
        return;
      }

      const hasSupportedExt = /\.(parquet|csv|xlsx)$/i.test(picked);
      const outPath = hasSupportedExt ? picked : `${picked}.parquet`;
      const effectiveSql = buildSortedSql(sql, sort);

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

  const { columns, rows, totalRows, elapsedMs } = normalizeResult(rawResult);
  const currentPage = Math.floor(offset / limit) + 1;
  const totalPages =
    totalRows !== null ? Math.max(1, Math.ceil(totalRows / limit)) : null;
  const isLastPage =
    totalRows !== null ? offset + limit >= totalRows : rows.length < limit;

  return (
    <div style={{ padding: 16, fontFamily: "sans-serif", maxWidth: 1200 }}>
      <h2>Sheet Desktop</h2>

      <div style={{ display: "flex", gap: 8, marginBottom: 10 }}>
        <input
          type="text"
          value={filePath}
          onChange={(e) => setFilePath(e.target.value)}
          style={{ flex: 1, padding: 6 }}
          placeholder="/path/to/dataset.parquet"
        />
        <button onClick={onOpenExistingPath} disabled={busy}>
          Open Path
        </button>
        <button onClick={onPickAndOpen} disabled={busy}>
          Browse File
        </button>
      </div>

      {datasetInfo && (
        <div
          style={{
            background: "#f8f9fa",
            border: "1px solid #e0e0e0",
            borderRadius: 4,
            padding: "8px 10px",
            marginBottom: 12,
            fontSize: 12,
          }}
        >
          <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
            <strong>Dataset Schema:</strong>
            {datasetInfo.rowCount !== null && (
              <span>Rows: {datasetInfo.rowCount.toLocaleString()}</span>
            )}
            {datasetInfo.columns.length > 0 && (
              <span>Columns ({datasetInfo.columns.length}):</span>
            )}
          </div>
          {datasetInfo.columns.length > 0 && (
            <div
              style={{
                display: "flex",
                gap: 6,
                flexWrap: "wrap",
                marginTop: 6,
              }}
            >
              {datasetInfo.columns.map((col, idx) => (
                <span
                  key={`${col.name}-${idx}`}
                  style={{
                    background: "#fff",
                    border: "1px solid #d5d5d5",
                    borderRadius: 3,
                    padding: "2px 6px",
                    fontFamily: "monospace",
                  }}
                >
                  {col.name}
                  {col.data_type ? `: ${col.data_type}` : ""}
                </span>
              ))}
            </div>
          )}
          {datasetInfo.rawText && (
            <div style={{ marginTop: 4, fontFamily: "monospace" }}>
              {datasetInfo.rawText}
            </div>
          )}
        </div>
      )}

      <div
        style={{
          display: "flex",
          gap: 8,
          alignItems: "center",
          flexWrap: "wrap",
          marginBottom: 8,
        }}
      >
        <span style={{ fontSize: 13, color: "#444" }}>Presets:</span>
        {SQL_PRESETS.map((preset) => (
          <button
            key={preset.label}
            type="button"
            onClick={() => handleApplyPreset(preset.sql)}
            disabled={busy}
          >
            {preset.label}
          </button>
        ))}
        {sort && (
          <button
            type="button"
            onClick={() => {
              setSort(null);
              void runPage(0, limit, sql, null);
            }}
            disabled={busy}
          >
            Clear Sort ({sort.column} {sort.direction})
          </button>
        )}
        <span style={{ fontSize: 12, color: "#666", marginLeft: "auto" }}>
          Shortcut: Ctrl/Cmd + Enter to run
        </span>
      </div>

      <div style={{ marginBottom: 12 }}>
        <textarea
          rows={3}
          value={sql}
          onChange={(e) => setSql(e.target.value)}
          onKeyDown={handleSqlKeyDown}
          style={{ width: "100%", padding: 8, fontFamily: "monospace" }}
        />
      </div>

      <div
        style={{
          display: "flex",
          gap: 8,
          alignItems: "center",
          flexWrap: "wrap",
          marginBottom: 12,
        }}
      >
        <button onClick={() => runPage(0, limit, sql, sort)} disabled={busy}>
          Run Query
        </button>
        <button
          onClick={() => runPage(Math.max(0, offset - limit), limit, sql, sort)}
          disabled={busy || offset === 0}
        >
          Prev Page
        </button>
        <button
          onClick={() => runPage(offset + limit, limit, sql, sort)}
          disabled={busy || isLastPage}
        >
          Next Page
        </button>
        <span style={{ fontSize: 13 }}>
          Page {currentPage}
          {totalPages !== null ? ` of ${totalPages}` : ""}
        </span>
        <label>
          Limit:{" "}
          <input
            type="number"
            min={1}
            max={10000}
            value={limit}
            onChange={(e) => setLimit(Math.max(1, Number(e.target.value) || 25))}
            style={{ width: 70, padding: 4 }}
          />
        </label>
        <span>Offset: {offset}</span>
        {totalRows !== null && <span>| Total: {totalRows.toLocaleString()}</span>}
        {elapsedMs !== null && <span>| {elapsedMs.toFixed(2)} ms</span>}
        <button onClick={onExport} disabled={busy} style={{ marginLeft: "auto" }}>
          Export Query
        </button>
      </div>

      <div style={{ marginBottom: 10, fontSize: 13 }}>
        <strong>Status:</strong> {status}
      </div>

      {error && (
        <div
          style={{
            background: "#fee",
            color: "#900",
            padding: 10,
            borderRadius: 4,
            marginBottom: 12,
            display: "flex",
            justifyContent: "space-between",
            alignItems: "flex-start",
            gap: 12,
          }}
        >
          <pre style={{ margin: 0, whiteSpace: "pre-wrap", flex: 1 }}>
            {error}
          </pre>
          <button
            type="button"
            onClick={() => setError(null)}
            style={{ padding: "2px 8px", cursor: "pointer" }}
          >
            Dismiss
          </button>
        </div>
      )}

      <div style={{ overflowX: "auto", border: "1px solid #ddd" }}>
        <table style={{ borderCollapse: "collapse", width: "100%" }}>
          <thead>
            <tr>
              {columns.map((col, idx) => {
                const isSorted = sort?.column === col.name;
                const arrow = isSorted
                  ? sort.direction === "ASC"
                    ? " ▲"
                    : " ▼"
                  : "";
                return (
                  <th
                    key={`${col.name}-${idx}`}
                    onClick={() => handleToggleSort(col.name)}
                    title="Click to sort ASC / DESC"
                    style={{
                      border: "1px solid #ccc",
                      padding: 6,
                      textAlign: "left",
                      background: isSorted ? "#e8f0fe" : "#f4f4f4",
                      cursor: busy ? "default" : "pointer",
                      userSelect: "none",
                    }}
                  >
                    <div>
                      {col.name}
                      {arrow}
                    </div>
                    {col.data_type && (
                      <div
                        style={{ fontSize: 11, fontWeight: 400, color: "#666" }}
                      >
                        {col.data_type}
                      </div>
                    )}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {rows.map((row, rIdx) => (
              <tr key={rIdx}>
                {Array.isArray(row) ? (
                  row.map((cell, cIdx) => {
                    const formatted = formatCell(cell);
                    return (
                      <td
                        key={cIdx}
                        style={{
                          border: "1px solid #eee",
                          padding: 6,
                          textAlign: formatted.isNumber ? "right" : "left",
                          color: formatted.isNull ? "#999" : "inherit",
                          fontStyle: formatted.isNull ? "italic" : "normal",
                        }}
                      >
                        {formatted.text}
                      </td>
                    );
                  })
                ) : (
                  <td style={{ border: "1px solid #ddd", padding: 6 }}>
                    {JSON.stringify(row)}
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}