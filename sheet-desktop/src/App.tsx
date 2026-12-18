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

export default function App() {
  const [filePath, setFilePath] = useState<string>(DEFAULT_DATASET_PATH);
  const [sql, setSql] = useState<string>(SQL_PRESETS[0].sql);
  const [offset, setOffset] = useState<number>(0);
  const [limit, setLimit] = useState<number>(25);
  const [rawResult, setRawResult] = useState<unknown>(null);
  const [status, setStatus] = useState<string>("Ready — click Open Path first");
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState<boolean>(false);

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

      setFilePath(targetPath);
      setStatus("Registering dataset...");
      const info = await invoke("open_dataset", { path: targetPath });
      console.log("open_dataset result:", info);
      setStatus(`Loaded: ${targetPath}`);
      setOffset(0);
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
      setStatus("Registering dataset...");
      const info = await invoke("open_dataset", { path: filePath.trim() });
      console.log("open_dataset result:", info);
      setStatus(`Loaded: ${filePath.trim()}`);
      setOffset(0);
    } catch (err) {
      setError(String(err));
      setStatus("Failed to open dataset");
    } finally {
      setBusy(false);
    }
  }

  async function runPage(nextOffset = offset, nextLimit = limit, sqlOverride = sql) {
    setError(null);
    setBusy(true);
    try {
      setStatus(`Querying offset=${nextOffset}, limit=${nextLimit}...`);
      const res = await invoke("run_query_page", {
        sql: sqlOverride,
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
    setOffset(0);
  }

  function handleSqlKeyDown(e: KeyboardEvent<HTMLTextAreaElement>) {
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (!busy) {
        void runPage(0, limit, sql);
      }
    }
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

      setStatus(`Exporting to ${outPath}...`);
      await invoke("export_dataset", { sql, outPath });
      setStatus(`Exported to ${outPath}`);
    } catch (err) {
      setError(String(err));
      setStatus("Export failed");
    } finally {
      setBusy(false);
    }
  }

  const { columns, rows, totalRows, elapsedMs } = normalizeResult(rawResult);

  return (
    <div style={{ padding: 16, fontFamily: "sans-serif", maxWidth: 1200 }}>
      <h2>Sheet Desktop</h2>

      <div style={{ display: "flex", gap: 8, marginBottom: 12 }}>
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
          marginBottom: 12,
        }}
      >
        <button onClick={() => runPage(0, limit)} disabled={busy}>
          Run Query
        </button>
        <button
          onClick={() => runPage(Math.max(0, offset - limit), limit)}
          disabled={busy || offset === 0}
        >
          Prev Page
        </button>
        <button
          onClick={() => runPage(offset + limit, limit)}
          disabled={busy}
        >
          Next Page
        </button>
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
        {totalRows !== null && <span>| Total: {totalRows}</span>}
        {elapsedMs !== null && <span>| {elapsedMs.toFixed(2)} ms</span>}
        <button onClick={onExport} disabled={busy} style={{ marginLeft: "auto" }}>
          Export Query
        </button>
      </div>

      <div style={{ marginBottom: 10, fontSize: 13 }}>
        <strong>Status:</strong> {status}
      </div>

      {error && (
        <pre
          style={{
            background: "#fee",
            color: "#900",
            padding: 10,
            borderRadius: 4,
            whiteSpace: "pre-wrap",
          }}
        >
          {error}
        </pre>
      )}

      <div style={{ overflowX: "auto", border: "1px solid #ddd" }}>
        <table style={{ borderCollapse: "collapse", width: "100%" }}>
          <thead>
            <tr>
              {columns.map((col, idx) => (
                <th
                  key={`${col.name}-${idx}`}
                  style={{
                    border: "1px solid #ccc",
                    padding: 6,
                    textAlign: "left",
                    background: "#f4f4f4",
                  }}
                >
                  <div>{col.name}</div>
                  {col.data_type && (
                    <div style={{ fontSize: 11, fontWeight: 400, color: "#666" }}>
                      {col.data_type}
                    </div>
                  )}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((row, rIdx) => (
              <tr key={rIdx}>
                {Array.isArray(row) ? (
                  row.map((cell, cIdx) => (
                    <td
                      key={cIdx}
                      style={{ border: "1px solid #eee", padding: 6 }}
                    >
                      {cell === null || cell === undefined ? "" : String(cell)}
                    </td>
                  ))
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