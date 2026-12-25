# Sheet Desktop

Sheet Desktop is a local-first spreadsheet and SQL dataset desktop app. It combines an Excel-style workbook editor with a DataFusion-powered SQL workbench, packaged as a Tauri desktop application with a Rust engine.

## What it does

- **Workbook mode**: edit sheets with formulas (including modern functions and spilling arrays), built-in and custom number formats, styles, merges, notes, data validations, conditional formatting, freeze panes, page setup, and named ranges.
- **Dataset / SQL mode**: open local datasets, inspect their schema, run DataFusion SQL queries, page through results, and export query results.
- **File backstage**: an Excel-style File screen with a time-of-day greeting, Home templates, Recent/Favorites/Shared with Me tabs, New (local templates), Open, Info, Save, Save As, Save as PDF, Print, Share, Share PDF, Export, Recover, Close, Account, and Options, plus recent files with search, favorites, removal, modified times, and missing-file badges.
- **Print and local PDF export**: configure page setup, preview printing, print from the browser/system dialog, or export the active sheet to a local `.pdf` file. No cloud or Adobe service is used.
- **Local Copilot**: optional assistant chat backed by a local Ollama server (`http://127.0.0.1:11434`). No API keys or cloud services are required.
- **Responsive UI**: usable at the 800×600 minimum window size.

## Supported formats

| Direction | Formats |
| --- | --- |
| Workbook open | `.xlsx`, `.csv`, `.xlsm`, `.xls`, `.ods` |
| Workbook save | `.xlsx` (multi-sheet, formatting, formulas) or `.csv` (active sheet, plain values) |
| Dataset open | `.parquet`, `.csv`, `.arrow`, `.feather` |
| Query export | `.parquet`, `.csv`, `.xlsx` |
| Print / PDF | `.pdf` (active sheet, exported locally) |

`.xlsm`, `.xls`, and `.ods` are import-only: they are converted to `.xlsx` when saved. `.json` is not a supported input format.

## File safety and compatibility

- **Atomic writes**: workbook saves, CSV saves, and query exports write to a sibling temporary file and then replace the destination. If writing fails, the original file is left untouched. On Windows, replacement uses a backup-and-restore fallback when a direct rename cannot overwrite an existing file.
- **Pre-save warnings**: before overwriting, Sheet Desktop checks the source workbook and target format for features that cannot be preserved and asks for confirmation with the specific warnings.
- **Recovery drafts**: unsaved workbook changes are autosaved after a short debounce to a recovery draft in the app data directory (`recovery-draft.json`). On the next launch, a banner offers **Restore** or **Discard**. Drafts are cleared after a successful save, opening another file, creating a new workbook, or discarding. Only one draft is kept, and it is capped at 100 MB.
- **Unsaved-change guard**: the app warns before closing/reloading when the workbook has unsaved changes. Closing from File also confirms when dirty and clears the recovery draft when you discard changes.
- **Persisted UI settings**: theme, zoom, gridlines, headings, banded rows, show formulas, and the default save format are stored locally (`sheetdesk.settings.v1`); defaults are portable and contain no machine-specific paths.
- **Recent files**: recent entries are stored locally under `sheetdesk.recentFiles` (up to 12), and legacy string arrays are migrated automatically. The File backstage can search and remove entries, mark favorites, show local modified times, and flag files that are missing on disk. The optional local profile name used for the Home greeting is stored under `sheetdesk.profile.v1`.

## File backstage and local PDF export

- The File screen mirrors the Excel File layout locally: Home, New, Open, Info, Save, Save As, **Save as PDF**, Print, **Share**, **Share PDF**, Export, Recover, Close, Account, and Options, with Back returning to the workbook. Cloud-backed Excel items are mapped to honest local equivalents: Save as PDF and Share PDF export local PDFs, Share copies the local path/saves a copy/exports a PDF, Account is a local display-name profile with greeting, Favorites filters recent files, and Shared with Me explains that OneDrive/shared links require a cloud service.
- **Home** includes the greeting, quick template cards with **More templates**, Recent/Favorites/Shared with Me tabs, **Recover unsaved workbooks**, and **More workbooks** links.
- **New** offers local templates (blank workbook, monthly budget, invoice, task tracker, calendar, event budget, inventory list, and project plan). Templates are bundled with the app and open as unsaved workbooks until you save them.
- **Info** shows the current file/path, sheets and named ranges, compatibility warnings, recovery status, and local file metadata (size and modification time).
- **Recover** shows the local autosave draft and lets you restore or discard it. Only one draft is kept in the app data directory.
- **Options** includes theme, zoom, view toggles (including show formulas in cells), and the default save format (`.xlsx` or `.csv`) for new/untitled workbooks, plus **Reset to Defaults**.
- **Print / Export PDF** uses the active sheet's page setup: orientation, paper size, margins, header/footer, scale, print area, gridlines, headings, and repeat header row. Print Preview renders up to 200 rows; **Export PDF** writes a local PDF of up to 2,000 rows using the built-in dependency-free generator and atomic file replacement, with a 50 MB cap and `.pdf` path validation. The PDF includes text styles, fills, borders, merges, and pagination; embedded charts and images are not included. Text uses built-in Helvetica with WinAnsi encoding, so characters outside that encoding are replaced rather than embedded with a Unicode font.

### Features not written back to `.xlsx`

The editor warns before saving if these are detected:

- VBA macros (`.xlsm` is saved as `.xlsx` without macros)
- PivotTables and PivotCaches
- Excel Tables
- Charts, shapes/drawings, images, and other media
- Threaded comments and mentions
- External workbook links
- Slicers and timelines
- Form controls, ActiveX, and embedded objects
- Rich data types

Imported charts and images are displayed read-only in the app, but they are not re-exported by the current writer. Legacy `.xls` and OpenDocument `.ods` imports may simplify platform-specific formatting.

## Development

Prerequisites: Node.js 24+ (for the native TypeScript test runner), Rust stable, and the [Tauri v2 system prerequisites](https://v2.tauri.app/start/prerequisites/) for desktop builds.

```bash
cd sheet-desktop
npm install
npm run dev          # Vite frontend
npm run tauri dev    # desktop app
npm test             # frontend/recovery/settings tests
npm run build        # TypeScript + Vite production build
```

Engine tests live in `../sheet-engine-cli`:

```bash
cd ../sheet-engine-cli
cargo test
# Use --offline when dependencies are already cached locally.
```

## Project layout

- `sheet-desktop/src/` — React UI, AG Grid integration, formula/number-format modules, local template/PDF/print helpers, recent-file/metadata/profile helpers, pure save-warning/recovery/settings helpers and tests.
- `sheet-desktop/src-tauri/` — Tauri shell, native commands (file metadata, atomic workbook/PDF writes, recovery draft storage), file dialogs.
- `sheet-engine-cli/` — Rust engine for reading/writing workbooks (calamine + rust_xlsxwriter), SQL via DataFusion, Arrow, and atomic output handling.
- `.github/workflows/ci.yml` — frontend tests/build and engine tests.
