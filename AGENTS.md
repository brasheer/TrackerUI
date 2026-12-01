# TrackerUI — Workspace Agent Rules & Architecture Invariants

These rules apply to all AI models and coding assistants working in the `TrackerUI` repository. Follow these constraints strictly to keep the project consistent.

---

## 1. Modular Zero-Build PWA Structure (No Bundlers, No Inline Monoliths)
- **Keep CSS and JS Separated**: Maintain the modular layout:
  - `index.html`: Application shell, popover menu, banners, and modal markup only.
  - `css/styles.css`: All styles, CSS custom properties, and responsive rules.
  - `js/` Modular Script Files (loaded in order without bundlers):
    - `js/mockMasterAccounts.js`: Dev/localhost mock account records for auto-fill testing.
    - `js/core-ui.js`: Shared application state (including Multi-Department Tracker Profiles & Dynamic Schema state), DOM references, Light/Auto/Dark theme & font scaling, ticket extraction/merge & category helpers, modal dialog engine, Tools popover, status bar telemetry, toasts, and PWA Service Worker update checks.
    - `js/directory-handles.js`: Profile-scoped IndexedDB directory handles, folder pickers, auto-reconnect, Team Root directory scaffolding (`#btnScaffoldTeamRoot`) & startup `.json` config checks, multi-profile runtime snapshots & tab switching, and first-connect Agent Name onboarding prompt.
    - `js/xlsx-openxml.js`: OpenXML ZIP preservation/repair, ExcelJS load/save, primary save fail-safe staging (`stagedPrimarySave::*`), dual-write mirroring & 15s auto-retry, schema bootstrapping/repair, and daily tab CRUD.
    - `js/schema-mapper.js`: Standard + Custom Department schema discovery, reference sheet parsing (`Master Accounts`, `Yard List`, `validation lists`) & bidirectional auto-fill, and full-column role/validation mapper (`#schemaMapperModal`).
    - `js/backups-state.js`: Portable `.json` workspace config export/import, Agent Identity modal (`#agentIdentityModal`) & startup view routing, hidden `TrackerConfig` sheet read/write, rolling `_Backups/` ring buffer & `#backupRestoreModal`, and `_State/` Chrome-wipe recovery.
    - `js/shared-queue.js`: Explicit `ledgerId` manifest binding, lock-free `_ViewOnly_JSON/` mirror emission, conflict-free `_SharedQueue/` modal/claiming/releasing, and UTF-8 BOM `.csv` view export.
    - `js/tracker-table.js`: Standard + Custom Department worksheet row indexing & UUIDv4 backfill, sheet stepper/tab strip, dynamic `#tableHead` & `#listBody` rendering, global search, sorting, Like-Item filtering, batch status updates, and batch delete.
    - `js/request-editors.js`: Collapsible bottom editor dock, modal request editor, dynamic custom schema form grids, `🎯 Grab Ticket` (`[XXXX-XX-XXXX]`), `📥 Pull from Prior Tab`, `🔄 Sync Forward Across Tabs`, cross-tab status propagation, ticket details timeline modal, and Supervisor View-Only Mirror inspector.
    - `js/spreadsheet-engine.js`: Pure spreadsheet & OpenXML engine (theme/tint & ARGB color math, style snapshots & text formatting helpers, `numFmt` & type inference, `applyRawEditToExcelCell`, `extractScratchCellInfo`, `measureScratchWorksheetBounds`, formula tokenizer/AST parser, `recalculateScratchWorksheetFormulas` dynamic array spill evaluator, fill-handle series extrapolation, RFC-4180 TSV / Excel HTML `<table>` clipboard matrix parsers & serializers, and delimited line tokenizer).
    - `js/scratch-sheets.js`: Multi-Tracker Profile + custom scratch sheet workspace tabs (`#workspaceTabsBar`), editable spreadsheet grid UI & pointer selection loop, inline cell editor, 50-step Undo/Redo & per-profile runtime snapshot managers, context menu, Excel default cell fill colors, app-only striped rows, Data to Columns wizard (`#textToColumnsModal`), and Auto-Filter Side Lists builder (`#scratchAutoFilterModal`).
    - `js/rollover.js`: Unique request identity matching (including multi-ticket token overlap & custom schemas), chronological notes merging, smart multi-sheet / previous-sheet rollover engine, and startup initialization.
  - `manifest.json` & `sw.js`: PWA manifest and offline Service Worker.
  - `assets/icons/`: App icons (`icon.svg`, `icon-192.png`, `icon-512.png`).
- **Do NOT inline** `<style>` or `<script>` blocks back into `index.html`.
- **Do NOT introduce** build steps, bundlers (Vite, Webpack, Rollup), npm runtime dependencies, or UI frameworks. The app must run directly via VS Code Live Server (`localhost`) and GitHub Pages (`https://`).
- **Service Worker Cache**: Whenever `index.html`, `css/styles.css`, or any file in `js/` changes, increment `CACHE_NAME` in `sw.js` (and keep `ASSETS_TO_CACHE` and `?v=` query strings in `index.html` synced).

---

## 2. Directory-Based I/O & Lock-Free JSON Mirroring (`_ViewOnly_JSON/`)
- **Agent Folder (`showDirectoryPicker`)**: Always use `window.showDirectoryPicker({ mode: 'readwrite' })` rather than `showOpenFilePicker`.
- **Workbook Filtering**: When scanning the agent folder for working `.xlsx` files, always exclude:
  - Excel temporary lock files starting with `~$`
  - Legacy mirror files ending with `(VIEW ONLY).xlsx` (case-insensitive)
- **IndexedDB Handle Persistence**: Persist `agentFolderHandle`, `templatesFolderHandle`, `teamRootFolderHandle`, and `lastActiveWorkbookName` in `IndexedDB` (`TrackerUI_DirectoryDB` -> `handles`) so the app can auto-reconnect on reload (when `TrackerUI_AutoReconnect` is enabled) or reconnect with 1 click.
- **Primary Save + Lock-Free JSON Mirror (`saveWorkbookToDisk` / `writeJsonViewOnlyMirror`)**:
  1. Write the serialized `workbook.xlsx.writeBuffer()` to the primary working `.xlsx` file inside a `try/catch` that stages edits in IndexedDB fail-safe cache (`stagedPrimarySave::*`) if Desktop Excel has the working file locked.
  2. Write `_ViewOnly_JSON/mirror_<ownerUuid>__<workbookSlug>.json` (`trackerui.mirror.v1`) as the sole lock-free mirror ingested by **LedgerUI** (legacy `(VIEW ONLY).xlsx` dual-writing was retired in `v1.24.0`).
  3. Preserve workbook-scoped owner identity (`resolveActiveWorkbookOwnerIdentity()`) so viewing another teammate's workbook never stamps the viewer's `agentIdentity` into `TrackerConfig` or `_ViewOnly_JSON/`.

---

## 3. Workbook Schema, Bootstrapping & Pure Immutable GUIDs (Column K)
Daily tabs must use `MM-DD-YYYY` naming and follow this exact 11-column schema:
- **Col A (1)**: `Subject`
- **Col B (2)**: `Ticket Number` (optional metadata, normalized to uppercase on save)
- **Col C (3)**: `Broker Name`
- **Col D (4)**: `Master #` (normalized to uppercase on save)
- **Col E (5)**: `Bidder #` (normalized to uppercase on save)
- **Col F (6)**: `Requested Action`
- **Col G (7)**: `Yard #` (normalized to uppercase on save)
- **Col H (8)**: `Lot Numbers`
- **Col I (9)**: `Action Notes`
- **Col J (10)**: `Request Status`
- **Col K (11)**: `Tracking ID` (**Hidden column**: `worksheet.getColumn(11).hidden = true`)

### Schema Bootstrapping (`bootstrapWorkbookSchemaInMemory`)
- Support creating a brand-new monthly `.xlsx` file in the Agent Folder (either cloned from a `.xlsx` file in the configured **Templates Folder** or bootstrapped in memory) as well as non-destructively initializing/repairing blank or incomplete workbooks with:
  - `template` sheet (11 styled headers, column widths, hidden Column K)
  - `validation lists` sheet (default `Requested Actions` in Col A and `Status Options` in Col B)
  - Today's `MM-DD-YYYY` daily tab cloned from `template`.
  - *(Note: `Master Accounts` is excluded when bootstrapping new monthly workbooks, though optional `Master Accounts` sheets are still parsed if present).*

### Primary Key Rules (Column K)
- **Pure UUIDv4 Only**: New rows must always generate a lowercase 36-character UUIDv4 via `crypto.randomUUID()` (`generateTrackingGuid()`). Never use Ticket Number (Col B) or composite broker hashes as a primary key for new rows.
- **Strict Immutability on Edit**: Editing an existing row must strictly preserve its existing Column K value (`editingTarget.key`), even if Column B (`Ticket Number`) is added, modified, or cleared.
- **Deterministic Legacy Backfill**: If an existing row on a `MM-DD-YYYY` sheet has data in Columns A–J but a blank Column K, assign a UUIDv4 cached in `legacyBackfillMap` (keyed by `fileName::sheetName::rowNumber`) and write it to Cell 11 so it persists on the next save.
- **8-Character UI Chip**: Render the Tracking ID chip in the table using the first 8 characters (`🔍 8f4a92c1...`) with the full ID in `title` and `data-key`.

---

## 4. Reference Sheet Parsing & Bidirectional Auto-Fill
- **`validation lists` / `Validation List`** (case-insensitive):
  - Column A (Row 2+): Populates `<datalist id="actionList">`.
  - Column B (Row 2+): Populates `<select id="fStatus">`, falling back to `['Pending', 'In Progress', 'Waiting on Buyer', 'Escalated', 'Complete']`.
- **`Master Accounts` / `Master Account`** (case-insensitive):
  - Column A (Row 2+): `Broker Name`
  - Column B (Row 2+): `Master#`
  - Column C (Row 2+): `Default Bidder#` (optional)
  - Typing a known Broker Name in `#fBroker` auto-fills `#fMaster` (and `#fBidder` if empty); typing a known `Master#` in `#fMaster` reverse-fills `#fBroker` (and `#fBidder` if empty).

---

## 5. UI Navigation, Sheet Management, Search, Delete Mode & Smart Rollover
- **Popover Tools & Setup Menu (`#toolsMenuWrap`)**: Keep secondary administrative actions (folder switching, supervisor folder config, workbook creation/schema repair, tab create/rename/delete, and batch delete mode) inside the `⚙️ Tools & Setup ▾` popover menu so the primary header stays uncluttered.
- **Day Tab Stepper & Quick Tab Bar**: Maintain both the `◀` / `▶` stepper buttons flanking `#sheetSelect` and the horizontal `#sheetTabsBar` pill strip showing request counts per `MM-DD-YYYY` tab.
- **Protected Sheet Renaming & Deletion**: Only allow renaming/deleting `MM-DD-YYYY` daily tabs; never delete reference sheets (`template`, `validation lists`, `Master Accounts`) and always ensure at least one worksheet remains in the workbook.
- **Automatic Global Search**: Typing a non-empty query in `#searchInput` must automatically search across **all** `MM-DD-YYYY` sheets regardless of the `#scopeSelect` dropdown value, returning to `#scopeSelect` filtering when the search box is cleared.
- **Batch Delete Mode**: Deleting rows uses the checkbox selection mode (`#btnDeleteMode` / `#deleteBanner`), requires user confirmation, and sorts target row numbers **descending** (`b.rowNumber - a.rowNumber`) per worksheet before calling `ws.spliceRows(rowNumber, 1)` so row indices never shift during deletion.
- **Idempotent Multi-Sheet Rollover & Future Date Handling**:
  - Scans all prior `MM-DD-YYYY` sheets chronologically (oldest to newest) to resolve the latest state of each Tracking ID.
  - Detects future-dated tabs and provides preset targets (`Latest Tab`, `Next Day`, `Today`) plus an option to include unfinished items from future-dated tabs.
  - Surfaces older open requests that were marked `Complete` on a later sheet so the user can optionally reopen and carry them over.

---

## 6. Automatic Changelog & Feature Tracking (`CHANGELOG.md` & `FUTURE_FEATURES.md`)
- **Always Keep Docs Synced**:
  1. Record upcoming proposals, backlog items, or architecture plans in [`FUTURE_FEATURES.md`](FUTURE_FEATURES.md) (`📋 Planned`, `⏳ Partially Implemented`, `⏸️ Parked`, or `🚫 Decided Against`).
  2. When bumping the app version (e.g., in `index.html`, `js/core-ui.js`, and `sw.js`), add a new release entry under **Version Release History** in [`CHANGELOG.md`](CHANGELOG.md).
- **Status Reporting**: When the user asks for feature status or after completing a feature from [`FUTURE_FEATURES.md`](FUTURE_FEATURES.md), automatically report which items are newly implemented, remaining in progress/backlog, or decided against.

