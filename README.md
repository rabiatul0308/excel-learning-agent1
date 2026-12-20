# Excel Learning Agent — Phase 1

A local-first Windows desktop application built with **Tauri 2**, **Rust**, **TypeScript**, and **Calamine** for importing, scanning, and inspecting Excel workbooks without modifying original files or sending data anywhere off your machine.

> **Phase 1 Scope:** Workbook import, metadata scanning, worksheet navigation, column/type profiling, formula inspection, and bounded grid preview. Formula generation, PivotTable generation, AI/LLM features, and live Excel Office.js execution are intentionally not implemented in this phase.
>
> **User Manual (Bahasa Indonesia):** Baca panduan instalasi, pengaturan *Cross-Sheet Formula Builder*, keamanan *read-only*, dan *troubleshooting* di [MANUAL.md](MANUAL.md).

---

## Features

- **Local Workbook Import**: Open `.xlsx`, `.xlsm`, and `.xls` files via native file picker or drag-and-drop directly onto the application window.
- **Strictly Read-Only**: Files are opened read-only; original workbooks are never modified or overwritten.
- **Multi-Sheet Inspection**: Reads all worksheets (including hidden and empty sheets) with fast sidebar navigation.
- **Automatic Metadata Scanning**:
  - Worksheet names, kinds, and visibility states
  - Used cell ranges in A1 notation (including formula-only cells without cached values)
  - Row counts, column counts, and non-empty cell counts
  - Header row detection with explicit `Header` vs `Fallback` labeling
  - Column data-type inference (`Text`, `Integer`, `Number`, `Boolean`, `Date/Time`, `Error`, `Mixed`, `Empty`), fill rates, type breakdowns, and sample values
  - Existing formulas normalized with `=` alongside stored cached values when present
- **Interactive Preview Grid**: Click any cell to inspect its coordinate, value type, display value, and underlying formula expression.
- **Graceful Error Handling**: Clearly classifies missing files, empty (0-byte) files, unsupported formats, corrupted/invalid files, and encrypted/password-protected `.xlsx`/`.xlsm`/`.xls` workbooks.
- **Zero External Services**: No network calls, cloud services, LLMs, API keys, or telemetry.

---

## Project Architecture

```text
excel-learning-agent/
├── index.html                        # Vite HTML entry
├── package.json                      # Frontend scripts & dependencies
├── tsconfig.json                     # Strict TypeScript config
├── vite.config.ts                    # Vite build config
├── vitest.config.ts                  # Vitest jsdom test config
├── samples/                          # Generated test workbooks & edge cases
│   ├── sales_report.xlsx
│   ├── macro_budget.xlsm
│   ├── legacy_inventory.xls
│   └── edge_cases/
│       ├── empty_file.xlsx
│       ├── empty_sheets.xlsx
│       ├── corrupt_invalid.xlsx
│       ├── encrypted_sample.xlsx
│       ├── encrypted_legacy.xls
│       └── unsupported_notes.csv
├── src/
│   ├── main.ts                       # Application bootstrap & event delegation
│   ├── styles/main.css               # Productivity desktop theme
│   ├── types/workbook.ts             # TypeScript models matching Rust payloads
│   ├── adapters/
│   │   ├── workbookAdapter.ts        # Source-agnostic workbook adapter interface
│   │   ├── tauriWorkbookAdapter.ts   # Phase 1 Tauri IPC + dialog + drag-drop impl
│   │   └── officeJsAdapter.ts        # Future Office.js live integration interfaces
│   ├── state/appState.ts             # Observable frontend state store
│   ├── utils/format.ts               # Formatting & XSS-safe HTML escaping
│   ├── components/                   # Modular view renderers
│   └── __tests__/                    # Frontend unit & component tests
└── src-tauri/
    ├── Cargo.toml
    ├── build.rs
    ├── tauri.conf.json
    ├── capabilities/default.json     # Least-privilege local permissions
    ├── icons/                        # Application PNG & Windows ICO assets
    ├── examples/generate_samples.rs  # Pure-Rust sample & fixture generator
    ├── src/
    │   ├── main.rs                   # Windows desktop entry point
    │   ├── lib.rs                    # Tauri builder & command registration
    │   ├── commands/workbook.rs      # Tauri IPC commands
    │   └── workbook/
    │       ├── model.rs              # Workbook metadata & error structs
    │       ├── reader.rs             # Read-only Calamine reader + preflight checks
    │       └── scanner.rs            # Pure metadata, type & preview scanner
    └── tests/workbook_integration.rs # End-to-end Rust tests against samples/
```

### Future Office.js Integration Seam

All frontend workbook operations flow through `WorkbookSourceAdapter` (`src/adapters/workbookAdapter.ts`). Phase 1 ships `TauriWorkbookAdapter` for local read-only files. `src/adapters/officeJsAdapter.ts` defines `OfficeJsWorkbookAdapter`, host/range snapshot contracts, and an unmounted `OfficeJsStubAdapter` so future Excel add-in integration can be added without rewriting UI components or state management.

---

## Prerequisites (Windows)

- **Windows 10/11** with Microsoft Edge WebView2 Runtime
- **Rust & Cargo** (`x86_64-pc-windows-msvc` toolchain) with Visual Studio C++ Build Tools
- **Node.js** (18+ recommended) and **npm**

---

## Setup & Execution

1. Install frontend dependencies:
   ```powershell
   npm install
   ```

2. (Optional) Regenerate sample workbooks:
   ```powershell
   Set-Location src-tauri
   cargo run --example generate_samples
   Set-Location ..
   ```

3. Run the desktop application in development mode:
   ```powershell
   npm run tauri:dev
   ```

4. Build the production Windows desktop executable and installers:
   ```powershell
   npm run tauri:build
   ```

   Or compile just the Rust/Tauri debug binary:
   ```powershell
   Set-Location src-tauri
   cargo build
   ```

---

## Automated Tests

Run all frontend type checks, unit/component tests, and production bundle checks:
```powershell
npm run typecheck
npm test
npm run build
```

Run all Rust unit and integration tests:
```powershell
Set-Location src-tauri
cargo test
```

---

## Sample Workbooks

| File | Purpose |
| --- | --- |
| `samples/sales_report.xlsx` | Multi-sheet workbook with headers, mixed types (text, integers, floats, dates, booleans), row/aggregate formulas, cross-sheet references, and an empty notes sheet. |
| `samples/macro_budget.xlsm` | Macro-enabled workbook format check (data & formulas read; honest macro warning shown). |
| `samples/legacy_inventory.xls` | Genuine binary BIFF8 Excel 97–2003 workbook with 2 worksheets. |
| `samples/edge_cases/empty_file.xlsx` | 0-byte file (`emptyFile` error). |
| `samples/edge_cases/empty_sheets.xlsx` | Valid workbook with 2 empty sheets (succeeds with `hasData: false`). |
| `samples/edge_cases/corrupt_invalid.xlsx` | Non-ZIP text saved with `.xlsx` extension (`invalidWorkbook` error). |
| `samples/edge_cases/encrypted_sample.xlsx` | OLE2 container with `EncryptionInfo`/`EncryptedPackage` markers (`encryptedWorkbook` error). |
| `samples/edge_cases/encrypted_legacy.xls` | BIFF8 workbook containing `FILEPASS` (`encryptedWorkbook` error). |
| `samples/edge_cases/unsupported_notes.csv` | Unsupported extension check (`unsupportedFormat` error). |

---

## Honest Limitations & Unsupported Features (Phase 1)

- **Encrypted / password-protected files:** Detected and rejected clearly; decryption is not supported.
- **`.xlsm` VBA macros:** Worksheet data and formulas are read safely; VBA macro projects are neither parsed nor executed.
- **Formula evaluation:** Formulas are read as text alongside cached values stored in the file. Cells without cached values are flagged and **not** recalculated.
- **Unsupported formats:** `.xlsb`, `.ods`, `.csv`, and other non-`.xlsx`/`.xlsm`/`.xls` files are rejected in Phase 1.
- **Legacy `.xls` formulas:** Calamine may not decode every legacy BIFF formula token; when formula extraction fails on a sheet, the app reports a per-sheet warning and still displays cell values.
- **Visual/structural features not extracted:** Cell styling/colors, number format strings (beyond Calamine date detection), charts, PivotTables, comments/notes, images, data validations, and merged-cell spans are not extracted in Phase 1.
- **Preview bounds:** Preview grids are bounded to the first 200 rows × 50 columns (configurable in backend command options) and formula tables list up to 500 entries per sheet for responsiveness, with clear truncation notices.
- **No AI / formula generation / PivotTable creation / live Office.js:** All deferred beyond Phase 1.
