# CellForge

> 🇬🇧 **English** | 🇫🇷 **[Version française (README.md)](./README.md)**
>
> Version `1.1.1` (build `3`) — updated 2026-12-10.

Cross-platform desktop spreadsheet for **Windows 11, macOS, and Linux**, featuring faithful `.xlsx` import/export and an honest **compatibility report** that tells you exactly what is preserved, degraded, or dropped.

> Status: **Phases 2–5 and Excel Parity Tiers 1–4 delivered** (excluding VBA macros and real-time collaboration). CellForge opens, edits, and saves `.xlsx` workbooks — including **password-encrypted workbooks (ECMA-376 Agile AES-256 / Standard AES-128)** — powered by Univer `1.6.2` OSS, the Forge Suite UI (light/dark theme, Command Palette `Cmd/Ctrl+Shift+P`, Shortcuts Guide `Cmd/Ctrl+/`, 24 native shortcuts), find & replace, crash recovery, Excel-compatible clipboard, CSV import/export, and vector PDF 1.4 export (JPEG & PNG with `/SMask` + conditional formatting icon sets).
> Its custom OOXML layer preserves and rewrites extended styles, multi-run rich text, conditional formatting (13 types including icon sets), data validation, interactive sheet protection, `x14` sparklines, 2D/3D & combo charts, pivot tables (interactive side panel, calculated fields, slicers, and drill-down), structured tables, dynamic arrays (`_xlfn.` / spill), notes, modern threaded comments (`xl/threadedComments/`), shapes/images, external links, import queries (CSV/JSON/HTML + transforms), Solver models (`solver_*`), sandboxed automation scripts (`customXml`), and page setup — while byte-preserving foreign OOXML parts untouched.

## Why This Project Isn't "100% Excel"

No spreadsheet is, not even LibreOffice after 25 years. "Compatible" is not a claim here — it is a **measurement**: `@cellforge/xlsx-io` returns a `CompatibilityReport` on every read and write. Scope covers modern `.xlsx` workbooks **without VBA macros** (opening a `.xlsm` saves to a `.xlsx` copy without overwriting the original).

## Quick Start

Prerequisites: **Node.js `>= 22.19`** and **pnpm `11+`** (`packageManager: pnpm@11.7.0`).

```bash
pnpm install
pnpm dev              # launch desktop app with renderer HMR
pnpm lint             # local guardrails (unsigned packaging, CSP, harnesses)
pnpm typecheck        # strict TypeScript across all packages + tools/
pnpm test             # full suite: model, xlsx-io, engine, grid-ui, desktop, corpus, verifiers
```

Electron smoke tests and packaging:

```bash
pnpm --filter @cellforge/desktop smoke             # verify app startup
pnpm --filter @cellforge/desktop smoke:recovery    # simulate crash & verify recovery
pnpm --filter @cellforge/desktop smoke:roundtrip   # disk round-trip verification
pnpm --filter @cellforge/desktop smoke:find        # verify find & selection jump
pnpm --filter @cellforge/desktop smoke:model       # verify rich workbook in live grid
pnpm --filter @cellforge/desktop smoke:packaged    # replay all 5 smokes on packaged binary
pnpm package:mac                                   # universal macOS DMG (also package:win / package:linux)
./scripts/distribute.sh                            # macOS: Developer ID sign + Apple notarization + DMG + latest.json
./scripts/publish.sh                               # publish Git + latest.json + vX.Y.Z tag to GitHub
pnpm checksum:release                              # write apps/desktop/release/SHA256SUMS.txt
```

Independent verification harnesses (no Excel or Windows required):

```bash
pnpm setup:verify         # create .cache/venv with openpyxl + pillow
pnpm verify:xlsx          # re-read CellForge workbooks with openpyxl
pnpm verify:libreoffice   # LibreOffice headless differential check (skipped if soffice absent)
```

## Key Features

### Desktop UI (`@cellforge/desktop` + `@cellforge/grid-ui`)
- **Full Spreadsheet Editing**: Univer `1.6.2` OSS canvas grid, formula bar (`fx`), fill handle, sheet tabs, status bar (`Count`, `Sum`, `Average`), System/Light/Dark themes, Command Palette (`Cmd/Ctrl+Shift+P`), Shortcuts Guide (`Cmd/Ctrl+/`), `fr`/`en` i18n.
- **Off-UI-Thread Safe I/O**: `.xlsx`/CSV/PDF serialization and Solver run in a Web Worker (`io-worker.ts`), atomic disk writes (`writeFileAtomic`), IPC path allowlist, 10 recent files, auto-recovery every 20 s in `<userData>/recovery/`, protection against overwriting macro workbooks (`.xlsm`, `.xlsb`, `.xltm`, `.xlam`).
- **Daily Excel Productivity (Tier 1)**: Multi-column sort & auto-filter (`Cmd/Ctrl+Shift+F`), conditional formatting (13 types), data validation dropdowns, find & replace (`Cmd/Ctrl+H`), Paste Special (`Cmd/Ctrl+Shift+V`, 9 modes), hyperlinks (`Cmd/Ctrl+K`), Name Manager (`Cmd/Ctrl+F3`), remove duplicates, text-to-columns, frozen panes.
- **Visuals, Pivot Tables & Reporting (Tier 2)**: In-cell sparklines (`line`, `column`, `winLoss`), 2D/3D & combo charts (secondary axis, log scale), interactive image/shape & note layers, Pivot Table side panel (value filters, numeric/date grouping), paginated preview, printing, and vector **PDF 1.4 export**.
- **Analytics, Rich Text & Automation (Tier 3)**: Formula auditing with SVG precedent/dependent arrows (`Cmd/Ctrl+Shift+A`), Show Formulas toggle (`` Cmd/Ctrl+` ``), multi-run rich text, Flash Fill (`Cmd/Ctrl+E`), CSV/JSON/HTML table import queries, Solver with answer & sensitivity reports, sandboxed JS automation scripts (`customXml`).
- **Excel Pro Security & 275 Functions (Tier 4)**: Vector PDF with PNG `/SMask` transparency & icon sets, interactive sheet protection, **ECMA-376 Agile AES-256-CBC + SHA-512** password encryption (pure TS + WebCrypto, zero `node:*`), interactive Pivot Table slicers, calculated fields & drill-down, modern threaded comments, 3D references (`Jan:Mar!A1`), full-column/row ranges (`A:A`, `1:1`), and **275 native Excel functions** in `@cellforge/engine`.
- **1-Click Auto-Updater**: Checks `latest.json` on GitHub every 6 hours (`Cmd/Ctrl+U` or header badge); on macOS, downloads the notarized universal DMG, verifies SHA-256 + `codesign --verify --deep --strict`, atomically replaces the app, and relaunches.

## Preview

![CellForge Visual Overview and Architecture](docs/apercu.png)

## Architecture & Packages

| Package | Role |
| --- | --- |
| `@cellforge/model` | Pure `WorkbookModel`: A1 addressing, sparse cells, styles, 1900/1904 dates, OOXML objects. Zero dependencies. |
| `@cellforge/xlsx-io` | Hybrid `.xlsx` reader/writer, `CompatibilityReport`, CSV, PDF 1.4, queries. Isomorphic (renderer + Node). |
| `@cellforge/grid-ui` | Spreadsheet surface: Univer grid, formula bar, chart/slicer/shape layers, find, clipboard, themes, `fr`/`en` i18n. |
| `@cellforge/engine` | `IEnginePort`, worker protocol, `FormulaEngine` (275 functions, dynamic arrays), Goal Seek & Solver. |
| `@cellforge/desktop` | Electron main process, sandboxed preload, React renderer, smoke tests & packaging scripts. |

## Documentation (French detailed docs)

- [`README.md`](README.md) — French overview
- [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) — Architecture, Mermaid diagrams, OOXML hybrid layer
- [`docs/UTILISATION.md`](docs/UTILISATION.md) — Step-by-step user guide & FAQ
- [`docs/COMPATIBILITY.md`](docs/COMPATIBILITY.md) — Detailed preserved / degraded / dropped matrix
- [`docs/SHORTCUTS.md`](docs/SHORTCUTS.md) — Keyboard shortcuts
- [`docs/TESTS.md`](docs/TESTS.md) — Test strategy & coverage (**134 files / 1,453 tests passing**)
- [`docs/ROADMAP.md`](docs/ROADMAP.md) — Phases and release history

---

## 🐛 Report a Bug / Feature Request

Found a bug, a `.xlsx` compatibility edge case, or have an idea? Open an issue on GitHub:
- **[Report a Bug or Request a Feature](https://github.com/CUTFORGE-VIDEO/CellForge/issues/new/choose)**
- When reporting a bug, please include your **CellForge version**, **OS** (macOS / Windows / Linux), any **Compatibility Report** warnings, and steps to reproduce.
