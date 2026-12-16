# TrackerUI — Future Features & Strategic Roadmap

This document maintains the roadmap, feature requests, planned enhancements, and architectural backlog for **TrackerUI**.

---

## 1. Planned Enhancements & Active Backlog (📋 Planned)

### 💾 Queue #4 — JSON View-Only Mirrors, Shared Request Queue, Chrome-Wipe Recovery & CSV Export (**LedgerUI** Appliance)
- **Status**: ⏳ Partially Implemented *(TrackerUI Client Side & `v1.23.0` Zero-Friction Queue Sync Implemented; **LedgerUI** Hosted at `ledgerui.aarontrent.us`)*
- **Proposal**:
  - **Explicit Ledger Binding (`ledgerId` UUIDv4 via `_Config/ledger-manifest.json`)**: ✅ Implemented in `v1.21.0` (TrackerUI side)
    - Bind TrackerUI profiles and workbooks explicitly to a `ledgerId` (stored in `_Config/ledger-manifest.json`, `_Config/trackerui-config.json`, per-profile settings, and the hidden `TrackerConfig` sheet) rather than relying solely on directory paths. LedgerUI validates `payload.ledgerId === activeLedgerId` on ingestion.
  - **Per-Agent, Per-Workbook `.json` View-Only Mirrors (`_ViewOnly_JSON/mirror_<agentUuid>__<workbookSlug>.json`)**: ✅ Implemented in `v1.21.0` (TrackerUI side)
    - Auto-write fast (~2–10ms), lock-free `.json` mirrors (`trackerui.mirror.v1`) on every save when linked to a `ledgerId`, containing deduplicated `records[]` (latest fields, aggregated chronological notes, `carryCount`, `overdueMetrics`, `lastAccessedAt`, custom schema values) **plus** a compact per-record `timeline[]` so multiple months and department profiles coexist without overwriting each other.
    - Keep `(VIEW ONLY).xlsx` ON by default during migration with a per-profile **"Legacy Excel Mirror"** toggle so teams can disable it once **LedgerUI** is live.
  - **Conflict-Free Shared Request Queue (`_SharedQueue/`)**: ✅ Implemented in `v1.21.0` & Upgraded in `v1.23.0`
    - Both **LedgerUI** (`ledgerui.aarontrent.us`) and **TrackerUI** post/return unassigned tickets to `_SharedQueue/items/<trackingUuid>.json` (`trackerui.queue.item.v1`), including `📤 Send to Queue` directly from existing TrackerUI requests.
    - Agents claim tickets in **TrackerUI** via `_SharedQueue/claims/<trackingUuid>__<agentUuid>.json` (`trackerui.queue.claim.v1`), using zero-friction Active-Today Priority (stale prior-day out-sick claims yield automatically; active-today claims offer `⚡ Claim Anyway` with `takeover: true`) and duplicate-safe row merging into the active daily tab.
  - **Private Browser State NoSQL JSON Export/Restore (`Agents/<AgentName>/_State/state_<agentUuid>.json`)**: ✅ Implemented in `v1.21.0`
    - Auto-snapshot `localStorage` + `IndexedDB` metadata (`trackerui.state.v1`) on config/save changes with automated plain-English wipe-recovery detection on folder connect and manual 1-click **Restore Settings from `_State/`**.
  - **CSV & XLSX Export Options**: ✅ Implemented in `v1.21.0` (TrackerUI `.csv` export); LedgerUI `.csv`/`.xlsx`
    - **TrackerUI**: Quick **`Export Current View (.csv)`** button (UTF-8 BOM, RFC-4180) alongside `.xlsx` saves.
    - **LedgerUI**: Export **Current Filtered View** or **Full Ledger** as `.csv` (flat RFC-4180) or styled multi-tab `.xlsx` (`Master Ledger`, `KPI & Category Summary`, `Agent Breakdown`) with an optional metadata toggle (`trackingUuid`, `agentName`, `carryCount`, ledger overlays).
  - **Separate **LedgerUI** Team Ledger & Shared-Queue Appliance (`Projects/LedgerUI` / `ledgerui.aarontrent.us`) + Shared [`CONTRACT.md`](CONTRACT.md)**: ✅ Live Appliance Hosted at `ledgerui.aarontrent.us`
    - Standalone zero-build modular Vanilla HTML/CSS/JS PWA powered by `IndexedDB` + the OneDrive/SharePoint JSON store—designed as an independent **team ledger & shared-queue appliance** supporting actor-owned `_Ledger/overlays_<actorUuid>.json` annotations and reserving `_Inbox/<agentUuid>/` for future bidirectional sync.

---

| Feature / Suggestion | Subsystem | Status | Description & Architecture |
|---|---|---|---|
| **Stale Cached Directory Handle Auto-Reconnect Fix** | *Directory I/O / Startup* | ✅ Implemented in `v1.23.0` | Hardened `attemptReconnectFolders()` with `verifyDirectoryHandleAccess()`, a shared in-flight promise lock, automatic stale-handle pruning, and non-blocking secondary handles so reload auto-reconnect never deadlocks. |
| **Split `js/workbook-io.js` into Focused Modules** | *Architecture / Maintainability* | ✅ Implemented in `v1.22.1` | Broke the ~9k-line `js/workbook-io.js` monolith into five focused zero-build modules (`directory-handles.js`, `xlsx-openxml.js`, `schema-mapper.js`, `backups-state.js`, `shared-queue.js`). |
| **1. Rolling Daily, Pre-Action & Version-Upgrade Backups (`_Backups/`)** | *Workbook I/O / Safety* | ✅ Implemented in `v1.20.0` | Capped 7-day `.xlsx` daily ring buffer + `SHA-256` dedup + automatic pre-version-upgrade & pre-rollover/delete safety snapshots with an in-app **Workbook Backups & Restore** picker (`#backupRestoreModal`). |
| **2. Agent Identity Schema (`Agent Name`, `UUIDv4`, `Role`, `Default View`) & Hidden `TrackerConfig` Sheet** | *Identity / Workbook I/O* | ✅ Implemented in `v1.20.0` | Enter Agent Name, generate persistent `UUIDv4`, and optionally set a non-restrictive `role` & `defaultView` (`#agentIdentityModal`); persist identity & workbook-level settings in a hidden `TrackerConfig` Excel sheet. |
| **3. Team Root Auto-Scaffolding & Startup `.json` Config** | *Config / Onboarding* | ✅ Implemented in `v1.20.0` | Auto-create canonical OneDrive/SharePoint folder tree from a single Team Root handle (`{ create: true }`), store agent identity + subpaths in `.json`, and auto-check `_Config/trackerui-config.json` on startup. |
| **4. JSON Mirrors, Shared Queue, Wipe Recovery, CSV Export & LedgerUI Appliance** | *Sync / Persistence / Multi-Repo* | ✅ Implemented (`v1.21.0`–`v1.25.0`; `ledgerui.aarontrent.us` Live) | TrackerUI client side implemented & synced (`v1.25.0` Contract `v1.3`: bidirectional flags & timestamped notes, uniform `[MM-DD-YYYY hh:mm AM/PM]` timestamps, coordinator `statusOverride` + tags display, `TrackerConfig`-first ownership, and `timeline[].isOverdue`; paired with LedgerUI `v1.7.0`). |
| **Custom Color Theming & Accent Palettes** | *Setup → Appearance & Display* | ✅ Implemented in `v1.23.0` | 6 surface color themes (`Slate Navy`, `Midnight Contrast`, `Graphite Neutral`, `Arctic Nord`, `Warm Espresso`, `Deep Forest`) + 8 accent swatches + custom hex picker with WCAG contrast derivation inside **`⚙️ Setup ▾ → Appearance & Display`**. |
| **Custom Ticket ID Schemas** | *Core UI / Editors* | 📋 Planned | Settings input to define custom ticket formats via Regular Expressions, removing hardcoded validations for greater queue flexibility. |
| **In-Cell Validation Dropdowns** | *Scratch Sheets* | 📋 Planned | Map IndexedDB validation lists to custom columns using isolated `<select>` nodes that bypass the grid's multi-cell selection event bubbling. |
| **Charts & Visual Analytics Panel** | *Reporting / Statistics* | 🚫 Moved to LedgerUI (`v1.4.0`) | Dropped from TrackerUI; implemented in **LedgerUI** (zero-dependency SVG Status Donut, Agent Workload stacked bars, Category Breakdown, and 14-Day Activity Trend + clickable KPI count filter panels). |
| **Supervisor Dashboard Auto-Refresh** | *Supervisor / Reporting* | 🚫 Moved to LedgerUI | Dropped from TrackerUI; **LedgerUI** is the dedicated supervisor dashboard with built-in 1m/3m/5m auto-refresh sync. |
| **`Newest First` Switch Green Active State** | *Controls Bar / UI Polish* | ✅ Implemented in `v1.25.0` | Updated `#btnToggleInverseList.active` styling in `css/styles.css` so the `Newest First` toggle turns green when enabled. |
| **Overdue `> 10d` Auto-Close & `Keep Open` Override** | *Rollover / Overdue Engine* | ✅ Implemented in `v1.26.0` | Automatically marks requests Overdue for `> 10` days as `Closed` during Rollover/Sync unless explicitly checked `🔓 Keep Open` (unchecked by default; editable in Dock, Modal, Ticket Details, and Rollover preview). |
| **Keep Request Fields on New Save (Click + Enter)** | *Request Editors / Setup* | ✅ Implemented in `v1.26.0` | Retained form fields for new requests when saving via **Save** button click or `Enter` (`#chkKeepNewRequestOnEnter`), while always resetting `Keep Open` back to unchecked. |
| **Peer Claim / Status Badges & On-Access Closure Sync** | *Shared Queue / Mirrors* | ✅ Implemented in `v1.26.0` | Scans peer `_ViewOnly_JSON/` mirrors & `_SharedQueue/` active claims to show `🤝 Claimed`, `🔄 Status`, and `✅ Closed by` pills inline, and offers a `Close Here?` prompt strictly when accessing an open request already closed by a teammate. |
| **Distinct `Closed` Status Badge Color** | *Table / Status Badges* | 📋 Planned | Differentiate `Closed` requests from `Complete` bright green using a distinct shade such as dark green (avoiding orange/amber, which is used for `Pending`). |

---

## 2. Newly & Recently Implemented Features (`v1.17.0` – `v1.24.3`)

### 📂 Cross-Workbook Prior-Month Rollover (`v1.24.3`)
- **Status**: ✅ Implemented in `v1.24.3`
- **Delivered**:
  - Added read-only external workbook snapshot extraction (`extractExternalWorkbookRolloverSnapshot()` / `loadPriorWorkbookRolloverSnapshot()`), series-aware candidate discovery (`findDefaultPriorWorkbookEntry()`), and cross-workbook `computeRolloverAnalysis()` in [`js/rollover.js`](js/rollover.js) so agents can pull unfinished requests from a previous month's `.xlsx` workbook (including spillover same-date tabs) into a newly created or fresh monthly tracker without mutating the old workbook or restricting next-month tabs inside the same workbook.
  - Wired automatic post-creation rollover prompting in `promptCreateNewWorkbook()`, empty-tab CTA rollover (`#btnEmptyTabRolloverPrev`), New Daily Tab prior-workbook seeding (`#btnAddBlankTab`), and numeric `YYYY-MM` / `MM-YYYY` month detection in [`js/directory-handles.js`](js/directory-handles.js) and [`js/schema-mapper.js`](js/schema-mapper.js).

### ♻️ JSON-Only Mirror Cycle, Live Pre-Claim Scan & Daily Audit Ledger (`v1.24.0` / LedgerUI `v1.3.0`)
- **Status**: ✅ Implemented in `v1.24.0` (TrackerUI) & `v1.3.0` (LedgerUI)
- **Delivered**:
  - Retired legacy `(VIEW ONLY).xlsx` dual-writing, Supervisor Folder picker, mirror-lock retry countdown, and `#viewOnlyModal` inspector in TrackerUI so `_ViewOnly_JSON/` is the sole lock-free mirror.
  - Added live pre-claim `_SharedQueue/claims/` collision scanning and `[MM-DD-YYYY HH:MM AM/PM] Claimed ...` Action Notes stamping in [`js/shared-queue.js`](js/shared-queue.js), keeping manual queue posting (`_SharedQueue/items/`).
  - Added daily rotated `_Ledger/ledger-YYYY-MM-DD.json` diff-only audit logs (`created`, `claimed`, `claim_confirmed`, `released`, `reassigned`, `status_changed`), IndexedDB `auditEvents` history in `#recordDetailModal`, and automatic pruning of confirmed/completed/released/stale claim files and consumed manual items in LedgerUI `v1.3.0`.

### 🛡️ Foreign Workbook Owner Preservation & Mirror Self-Healing (`v1.23.2`)
- **Status**: ✅ Implemented in `v1.23.2`
- **Delivered**:
  - Added `resolveActiveWorkbookOwnerIdentity()`, `inferExplicitAgentFromWorkbookFileName()`, `inferExplicitAgentFromFolderName()`, and `deterministicAgentUuidFromName()` across [`js/core-ui.js`](js/core-ui.js), [`js/backups-state.js`](js/backups-state.js), [`js/directory-handles.js`](js/directory-handles.js), and [`js/shared-queue.js`](js/shared-queue.js) so viewing/editing another agent's workbook preserves that agent's ownership in `TrackerConfig`, `_ViewOnly_JSON/`, `_SharedQueue/`, and status bar telemetry, while automatically cleaning up stale polluted mirrors and healing polluted `shared-queue.json` entries.

### 👤 Prominent Source-Agent ("Whose Queue") UI & `shared-queue.json` Snapshot Ingestion (`v1.23.1`)
- **Status**: ✅ Implemented in `v1.23.1`
- **Delivered**:
  - Added `mergeSharedQueueSources()` and `resolveQueueItemSourceAgent()` in [`js/shared-queue.js`](js/shared-queue.js) so TrackerUI reads both `_SharedQueue/shared-queue.json` (written by LedgerUI `v1.2.2`) and `_SharedQueue/items/*.json` + live `_SharedQueue/claims/*.json`.
  - Added `#sqAgentFilterSelect` (**Whose Queue** dropdown), `#sqAgentChipsBar` (1-click teammate queue filter pills), prominent `.sq-card-agent-banner` card headers (`<Agent>'s Queue`, avatar initials, `Active Today` / `Inactive Today`, last tab date, carry/overdue & coordinator overlay pills, and explicit **`⚡ Pull from <FirstName>'s Queue`** buttons).

### 📥 Zero-Friction SharedQueue Sync, Hardened Auto-Reconnect & Custom Color Theming (`v1.23.0`)
- **Status**: ✅ Implemented in `v1.23.0`
- **Delivered**:
  - **Zero-Friction `_SharedQueue/` Sync (`CONTRACT.md` v1, `js/shared-queue.js`, `js/request-editors.js`, `index.html`)**: Added Active-Today Priority & `takeover: true` (`⚡ Claim Anyway`) resolution, direct Team Root folder link (`#btnTeamRootDir`), live `#sharedQueueFolderBar` & `#sharedQueueLedgerMismatchBar`, **`📤 Send to Queue`** from existing requests, duplicate-row-safe claim imports, and background badge refreshes.
  - **Hardened Reload Auto-Reconnect (`js/directory-handles.js`)**: Verified primary handle disk readability before hiding `#btnReconnect`/`#btnLinkFile`, pruned stale handles from IndexedDB automatically, prevented secondary handles from consuming transient user activation, and added rollback on error.
  - **Custom Color Theming & Accent Palettes (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/backups-state.js`)**: Added 6 surface color themes and 8 accent swatches + custom hex picker with WCAG contrast calculation in **`⚙️ Setup ▾ → Appearance & Display`**.

### 🧩 Modular Refactor — Split `js/workbook-io.js` into 5 Focused Modules (`v1.22.1`)
- **Status**: ✅ Implemented in `v1.22.1`
- **Delivered**:
  - Split the 8,958-line `js/workbook-io.js` monolith into five focused zero-build classic script modules loaded sequentially in [`index.html`](index.html) and cached in [`sw.js`](sw.js):
    1. [`js/directory-handles.js`](js/directory-handles.js) — IndexedDB directory handles, folder pickers, auto-reconnect, multi-profile runtime snapshots & tab switching, Team Root scaffolding, and first-connect Agent Name prompt.
    2. [`js/xlsx-openxml.js`](js/xlsx-openxml.js) — OpenXML ZIP archive preservation/repair, ExcelJS load/save, schema bootstrap/repair, daily tab CRUD, primary save fail-safe staging, and dual-write mirroring.
    3. [`js/schema-mapper.js`](js/schema-mapper.js) — Standard vs. Custom Department schema discovery, reference sheet parsing (`Master Accounts`, `Yard List`, `validation lists`) & bidirectional auto-fill, and `#schemaMapperModal`.
    4. [`js/backups-state.js`](js/backups-state.js) — Portable `.json` workspace config export/import, Agent Identity modal & startup view routing, hidden `TrackerConfig` sheet read/write, rolling `_Backups/` ring buffer & `#backupRestoreModal`, and `_State/` Chrome-wipe recovery.
    5. [`js/shared-queue.js`](js/shared-queue.js) — Explicit `ledgerId` manifest binding, `_ViewOnly_JSON/` mirror emission, conflict-free `_SharedQueue/` modal/claiming/releasing, and UTF-8 BOM `.csv` export.

### 🛡️ Rolling `_Backups/`, Agent Identity & Hidden `TrackerConfig`, and Team Root Auto-Scaffolding (`v1.20.0`)
- **Status**: ✅ Implemented in `v1.20.0`
- **Delivered**:
  - **Queue #1 — Rolling Daily, Pre-Version & Pre-Action Backups (`_Backups/`) (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/workbook-io.js`, `js/tracker-table.js`, `js/rollover.js`)**: Automatic `SHA-256`-deduplicated daily snapshots (7-day cap), pre-version-upgrade safety copies before first write after an `APP_VERSION` bump, pre-action snapshots before Smart Rollover / Batch Delete / Day Tab delete, and the **Workbook Backups & Restore** modal (`#backupRestoreModal`) with 1-click Snapshot, Restore, and Download.
  - **Queue #2 — Agent Identity Schema & Hidden `TrackerConfig` Sheet (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/workbook-io.js`)**: Added `#agentIdentityModal` (`agentName`, immutable `agentUuid`, optional non-restrictive `role`, and startup `defaultView` routing) synced bidirectionally with a hidden `TrackerConfig` worksheet inside each `.xlsx` workbook alongside schema overrides, form layouts, and table column widths.
  - **Queue #3 — Team Root Directory Auto-Scaffolding & Startup `.json` Config (`index.html`, `js/core-ui.js`, `js/workbook-io.js`)**: Added 1-click **Auto-Scaffold Team Root Folder...** (`#btnScaffoldTeamRoot`) creating `_Config/`, `_Templates/`, `_ViewOnly_JSON/`, `_SharedQueue/`, and `Agents/<AgentName>/{_Backups/, _State/}`, writing `_Config/trackerui-config.json`, extending `.json` config export/import to `TrackerUI_WorkspaceConfig_v2`, and auto-checking startup JSON configs on folder connect/reconnect.

### 🟠 Orange Pulsing Update Alert, Completed Green Rows, Toggle Switches, Compact Headers, Duplicate UUID Reuse & `TrackerConfig` Guard (`v1.19.10`)
- **Status**: ✅ Implemented in `v1.19.10`
- **Delivered**:
  - **Orange Pulsing Update Alert (`index.html`, `css/styles.css`, `js/core-ui.js`)**: Friendly warm-orange pulsing version badge (`#appVersionTag.update-available`), Tools menu indicator, and orange pulsing `#pwaUpdateBanner` so agents notice available updates without alarm-red styling.
  - **Completed Green Rows & "Hiding Completed" Switch (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/tracker-table.js`, `js/rollover.js`, `js/workbook-io.js`)**: Added `.completed-outline-green` (`--success` perimeter outline & `--success-soft` green background) on completed entries and Rollover target previews, plus a persistent **`Hide Completed`** / **`Hiding Completed`** sliding pill switch (`role="switch"`) displaying `"Hiding Completed (N)"` when active.
  - **Compact `Master # / Bidder #` Header, Status-Folded `Accessed` Time & "Hide ID" Switch (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/tracker-table.js`, `js/workbook-io.js`)**: Dropped `"Broker "` from Col D/E table headers, stacked `Master #` / `Bidder #` sort controls vertically in a compact column (`.col-master-bidder`), folded transparent corner Last Accessed timestamps directly beneath Status badges inside `.tracker-status-cell` (with `Accessed ↕` stacked in `th.tracker-status-th`), and added a persistent **`Hide ID`** / **`Hiding ID`** switch (`#btnToggleHideUuid`) that collapses the bottom UUID bar completely when active.
  - **Duplicate Request Check & Shared UUIDv4 Assignment (`js/request-editors.js`)**: Allows duplicate/follow-up request entries (e.g., duplicate email subjects) to be saved normally while automatically reusing the existing matching request's UUIDv4 Tracking ID (`findExistingMatchingRequestForNewEntry()`).
  - **1-Click Copyable UUIDv4 Tracking IDs (`js/tracker-table.js`, `js/request-editors.js`, `css/styles.css`)**: Integrated split-pill copy button next to each row's UUIDv4 chip plus 1-click copy on `#dockKeyBadge`, `#modalKeyDisplay`, and `#ticketDetailsKeyBadge`.
  - **Resizable Tracker Table Columns (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/tracker-table.js`, `js/workbook-io.js`)**: Draggable right-edge resize handles + double-click auto-fit on `#tableHead` across Standard & Custom Department schemas, persisted per profile/schema in `localStorage` and `.json` config export/import, plus **Reset Table Column Widths** in Tools & Setup.
  - **Forward-Compat `TrackerConfig` Protection (`js/core-ui.js`)**: Added `TrackerConfig` / `Tracker Config` to `isProtectedReferenceSheetName()` so older cached clients safely ignore upcoming hidden `TrackerConfig` sheets.

### ✍️ Simple Text Editing & Cell Formatting Controls for Scratch Sheets (`v1.19.9`)
- **Status**: ✅ Implemented in `v1.19.9`
- **Delivered**:
  - Added **Bold (`Ctrl+B`)**, **Italic (`Ctrl+I`)**, **Underline (`Ctrl+U`)**, **Text Alignment (`Left`, `Center`, `Right`)**, and **Clear Text Formatting / Unbold** controls to both the Scratch Sheet toolbar (`#scratchTextFormatGroup`) and `#scratchContextMenu` (`.scratch-ctx-format-section`).
  - Persists `cell.font` (`bold`, `italic`, `underline`) and `cell.alignment.horizontal` through 50-step Undo/Redo, HTML clipboard copy/paste (`serializeScratchSelectionToExcelHtml` / `parseClipboardHtmlTableToMatrix`), and `.xlsx` dual-write saves, including an explicit Row-1 Bold/Unbold override (`trackerui_scratch_row1_unbold_v1` / `.unbold-cell`).

### 🧱 Modular Scratch Sheet & Spreadsheet Engine Split (`v1.19.8`)
- **Status**: ✅ Implemented in `v1.19.8`
- **Delivered**:
  - Extracted the pure OpenXML styling, cell type/date parsing, `applyRawEditToExcelCell()`, `extractScratchCellInfo()`, `measureScratchWorksheetBounds()`, formula AST tokenizer & dynamic array spill evaluator (`recalculateScratchWorksheetFormulas()`), fill-handle series extrapolation, RFC-4180 TSV / Excel HTML `<table>` clipboard matrix parsers & serializers, and delimited line tokenizer into [`js/spreadsheet-engine.js`](js/spreadsheet-engine.js), loaded right before [`js/scratch-sheets.js`](js/scratch-sheets.js).
  - Kept UI rendering, pointer range selection, inline editing, Undo/Redo, per-profile runtime snapshots, fill palette UI, context menu, and modals in [`js/scratch-sheets.js`](js/scratch-sheets.js), while extending style snapshots with `alignment`, `italic`, `underline`, and `buildStyleSnapshotForTextFormatting()` in preparation for Scratch Sheet formatting controls.

### 🧩 Comprehensive Full-Column Schema Mapping & Custom Field Validation (`v1.19.7`)
- **Status**: ✅ Implemented in `v1.19.7`
- **Delivered**:
  - **Unlimited Full-Column Schema Manager (`index.html`, `css/styles.css`, `js/core-ui.js`, `js/workbook-io.js`)**: Redesigned `#schemaMapperModal` into a unified table listing every workbook column (across both Standard and Custom Department schemas) with **Table** / **Editor** visibility toggles, custom **Display Labels** (non-destructive to Excel Row-1 headers), **Semantic Role** assignment (adding `Requested Action`), **Data Type**, **Dropdown / Validation Source**, **Input Control (`<datalist>` vs. `<select>`)**, and **`📋 Copy`** toggles, plus column search and Select-All controls.
  - **End-to-End Standard & Custom Visibility, Labels & Validation Wiring (`js/tracker-table.js`, `js/request-editors.js`)**: Wired custom column visibility, display labels, strict `<select>` mirrors, extra Standard columns (e.g., Col K `Sent Email Subject`), and non-destructive hidden-column preservation across the Daily Table, Bottom Dock, Popup Editor, and Ticket Details modal.

### 🛡️ Comprehensive Defensive Code Audit Fixes, Advanced Column Settings & Yard # Dropdown (`v1.19.6`)
- **Status**: ✅ Implemented in `v1.19.6`
- **Delivered**:
  - **Advanced Column Mapping Settings (`index.html`, `css/styles.css`, `js/workbook-io.js`, `js/request-editors.js`)**: Added the expandable **`⚙️ Advanced Column Settings ▾`** table inside `#schemaMapperModal` allowing per-column **Data Type** (`Auto`, `Uppercase Code / ID`, `Number`, `Currency`, `Date`, `Multi-line Notes`), **Dropdown / Validation Source** (`Auto-Detect`, `None`, `Yard # / Name List`, `Master Accounts`, `Validation Lists`, or custom comma-separated lists), **Input Control** (`Searchable Input + Dropdown` vs. `Strict <select>`), and **`📋 Copy`** toggles across all columns.
  - **Standalone `Yard # / Yard Name` Dropdown & Strict `Broker ↔ Master #` Decoupling (`index.html`, `js/mockMasterAccounts.js`, `js/workbook-io.js`, `js/request-editors.js`)**: Decoupled `Bidder #` and `Yard #` from `Broker Name` ↔ `Master #` auto-fill, and wired `<datalist id="yardList">` to the existing `Yard #` (`Col G`) field so linked `Yard List` tabs or `validation lists` columns provide searchable `Yard # — Yard Name` autocomplete without adding a column.
  - **String Normalization, Casing Deduplication & Formula Parity (`js/core-ui.js`, `js/workbook-io.js`, `js/request-editors.js`, `js/scratch-sheets.js`)**: Normalized `actionCategoryOverridesStore` keys, case-insensitively deduplicated `validation lists` and status `<select>` options, merged Master Rollup parent categories case-insensitively, and added `==`, matrix `=IF` false-branches, Date-vs-String comparisons, and `"="` / `"<>"` `=COUNTIF` shorthand.
  - **Tiered Priority Role Inference, UUIDv4 Scrubbing & 11-Col Validation Bootstrap (`js/workbook-io.js`, `js/request-editors.js`, `index.html`)**: Added 3-tier priority matching + `usedSet` so `"Title Status"` never collides with `Subject`, added `buildStandardSchemaDataValidationsExtLst()` (`J2:J500` & `F2:F500`), gated Column C `XLOOKUP` XML rewriting, and scrubbed UUIDv4 strings from visible columns in View-Only Inspector and Master Rollup.
  - **Scratch `Type: Text (@)` Formula Guard, Non-Blocking Auto-Save Lock Toast & Per-Profile Scratch State (`js/core-ui.js`, `js/workbook-io.js`, `js/scratch-sheets.js`, `js/rollover.js`)**: Checked `Type: Text (@)` before `=` formula parsing, stripped `<rPh>` phonetic XML tags, made background scratch auto-save locks non-blocking (`silentLockAlert`), isolated open Scratch Sheets & Undo/Redo stacks per Tracker Profile (`captureScratchRuntimeSnapshot` / `restoreScratchRuntimeSnapshot`), and fixed Rollover target-tab `New → In Progress` & superseded force-reopen preservation.

### 🕒 Row Last-Accessed Timestamp, Compact `#`/Checkbox Columns & Unsaved New Request Draft Autosave/Warning (`v1.19.5`)
- **Status**: ✅ Implemented in `v1.19.5`
- **Delivered**:
  - **Sortable `Accessed` Column (`js/core-ui.js`, `js/tracker-table.js`)**: Records and displays when each request row was last clicked/opened (persisted per Tracking ID in `localStorage` without altering the `.xlsx` schema), with live DOM updates and full timestamp tooltips.
  - **Compact `#` & Checkbox Columns (`css/styles.css`)**: Squished row-number and checkbox columns to minimal width with a `1px` right separator on the checkbox column.
  - **New Request Draft Autosave & Overwrite Guard (`index.html`, `js/request-editors.js`, `js/tracker-table.js`)**: Auto-saves in-progress new requests in `localStorage` (`#dockDraftBadge`, `#btnDockResumeDraft`) and warns before clicking another row overwrites an unsaved new request.

### 🔄 Always-Live Bidirectional Master Buyer Account Sync, Rollover Status Rules & Scratch Sheet Workflow Upgrades (`v1.19.4`)
- **Status**: ✅ Implemented in `v1.19.4`
- **Delivered**:
  - **Always-Live Bidirectional Master Buyer Account Sync (`js/workbook-io.js`)**: Entering or switching a known `Broker Name` or `Master #` immediately updates the paired field and default `Bidder #` without requiring fields to be cleared first.
  - **Rollover Status Transitions & Waiting/Hold Exemption (`js/core-ui.js`, `js/rollover.js`)**: Automatically transitions `New` → `In Progress` when carrying forward to a subsequent daily tab, and exempts `Waiting`, `Waiting on Buyer`, and `On Hold` from auto-`Overdue` aging mutation.
  - **Scratch Sheet Email `<table>` Paste, Transpose, `Auto-increment` Toggle & Newline / Split-Down (`index.html`, `js/scratch-sheets.js`, `css/styles.css`)**: Prioritizes `text/html` `<table>` reconstruction (preserving `<br>` / `<p>` multi-line cells, `colspan`/`rowspan`, and styles), adds `Paste Special → Transpose` & `Transpose Selection`, adds the explicit `#chkScratchAutoIncrement` toolbar checkbox (supporting 11+ digit `BigInt` series stored as text), and adds `Newline (\n)` + `Split Across / Split Down` to `#textToColumnsModal`.

### 📐 1080p Screen-Space Optimization & Overdue / Waiting Row Backgrounds (`v1.19.1`)
- **Status**: ✅ Implemented in `v1.19.1`
- **Delivered**: Added `@media (max-width: 1920px), (max-height: 1080px)` CSS rules hiding `#sheetTabsBar` and compacting vertical toolbar/table/dock spacing on 1080p and smaller screens (while retaining `#sheetTabsBar` on ultrawide monitors), updated `overdue-outline-red` table rows with `var(--danger-soft)` red fills, and added `waiting-outline-purple` (`var(--waiting-soft)` + `var(--waiting)`) styling for **Waiting / Waiting on Buyer / On Hold** rows in both the main table and Rollover preview pane.

### ⚡ Scratch Sheet Excel Fill Handle, Cell Types, Copy+Enter Paste & Live `=FILTER` Array Lists (`v1.19.0`)
- **Status**: ✅ Implemented in `v1.19.0`
- **Delivered**:
  - **Copy + `Enter` to Paste**: `Ctrl+C` → move to destination → `Enter` pastes and clears the copy marquee (`Ctrl+V` retains marquee for repeated pasting), with relative formula reference shifting.
  - **Cell Data Types / Formats (`#scratchCellFormatSelect`) & Corner Fill Handle (`.scratch-fill-handle`)**: Supports `Auto`, `Text (@)`, `Date (MM/DD/YYYY)`, `Number (123)`, and `Currency ($)` (`numFmt`), dragging or double-clicking the corner fill square to copy or auto-increment Dates & Numbers (`+1` or multi-cell delta; `Ctrl` or `Text (@)` skips incrementing).
  - **Live `=FILTER` Dynamic Array Engine & Auto-Filter Side Lists (`#scratchAutoFilterModal`)**: Evaluates `=FILTER`, `=UNIQUE`, `=SORT`, `=IF`, `=COUNTIF`, `=COUNTA`, `=SUM`, etc. live in-app with spill bounds and 1-click Red (Empty) / Yellow (`"Duplicate"`) / Green (Occupied) Title Tracking side lists.

### 🔢 Left-Hand Row Numbers (`v1.18.3` on `meerkat`)
- **Status**: ✅ Implemented in `v1.18.3`
- **Delivered**: Injected read-only Excel-style `<th scope="row" class="tracker-row-num-cell">` line numbers (`1..N`) along the left edge of the Daily Tracker table across both Standard and Custom Department views (showing underlying Excel row and sheet name on hover), preserving batch checkbox selection, Like-Item filtering, and click-to-edit row interactions.

---

### 🔒 Multi-Tab Instance Locking, Save Mutex & External Modification Guard (`v1.18.2` on `meerkat`)
- **Status**: ✅ Implemented in `v1.18.2`
- **Delivered**: Added cross-tab session coordination (`initMultiTabInstanceLock` using Web Locks API `navigator.locks` + `BroadcastChannel` + `localStorage` heartbeat fallback) in `js/core-ui.js`, placing duplicate tabs into **Read-Only Standby Mode** (`#multiTabLockBanner`, pausing background auto-saves and mirror retries) with a 1-click **`⚡ Take Over Active Session Here`** button (`#btnTakeOverSession`), plus an in-tab async `saveWorkbookMutexPromise` queue and `lastLoadedDiskModifiedMs` external file modification guard in `js/workbook-io.js` and `js/scratch-sheets.js`.

---

### 🔧 Secondary / Custom Tracker Auto-Healing & Chronological Ordering (`v1.18.2` on `main`)
- **Status**: ✅ Implemented in `v1.18.2`
- **Delivered**:
  - Removed mandatory first field requirement on custom schemas;
  - Added chronological left-to-right daily tab ordering (`orderWorkbookSheetsChronologically`);
  - Fixed mid-month Status column vs. retroactive UUIDv4 collision by auto-migrating legacy UUIDs to Column K and restoring clean statuses;
  - Cleaned validation list dropdown synchronization and prevented UUID scraping into status dropdowns.

---

### 🚨 Smart Overdue Mutation & `.overdue-outline-red` Alerting (`v1.18.1` on `meerkat`)
- **Status**: ✅ Implemented in `v1.18.1`
- **Delivered**: Added first-class **`Overdue`** status badges (`.badge-overdue`) and automated aging evaluation (`evaluateRequestOverdueMetrics` in `js/core-ui.js`, `js/rollover.js`, `js/tracker-table.js`). Unfinished active items that are **> 5 days old** or **carried over 7+ times** automatically update to `"Overdue"` during rollover and render a red row/preview outline (`.overdue-outline-red`).

---

### ⏳ "Waiting" & "On Hold" Rollover Whitelist (`v1.18.1` on `meerkat`)
- **Status**: ✅ Implemented in `v1.18.1`
- **Delivered**: Added **`Waiting`** and **`On Hold`** to `DEFAULT_STATUSES`, status dropdowns (`#batchStatusSelect`, `#dockStatus`, `#fStatus`, dynamic custom status columns, and `mergeRequiredOperationalStatuses`), distinct purple/violet status badges (`.badge-waiting`), and explicit `ROLLOVER_ACTIVE_STATUS_WHITELIST` / `isRolloverActiveStatus` preservation in `js/rollover.js` so Waiting / Waiting on Buyer / On Hold items are never dropped.

---

### 📋 Inline Copy Buttons (`v1.18.1` → Enhanced Split-Pill in `v1.18.3`)
- **Status**: ✅ Implemented in `v1.18.1` / Upgraded in `v1.18.3`
- **Delivered**: Injected isolated inline SVG copy icon buttons (`.btn-inline-copy` via `renderInlineCopyBtnHtml` & `copyTextToClipboard`) styled as an **integrated split-pill** (`.cell-copy-group`: clicking the left value segment filters; clicking the integrated right copy segment copies to clipboard, sharing one unified hover outline) across **Email Subject, Ticket #, Master #, Bidder #, Yard #, and Lot #** on the Standard Daily Tracker (excluding Broker Name, Requested Action, Action Notes, Status, and Tracking ID) and `#ticketDetailsModal`, plus per-column **`📋 Copy`** checkboxes inside **Configure Column Mapping (`#schemaMapperModal`)** for Custom Department Trackers.

---

### 📋 Manual Row Copy & Paste Across Daily Tabs (`v1.18.1` on `main`)
- **Status**: ✅ Implemented in `v1.18.1`
- **Delivered**: Manual checkbox-based row copy & paste (`#btnBatchCopyRows`, `#btnBatchCopyToTab`, `#btnPasteTrackerRows`) allowing 1-click or two-step copying of requests across daily tabs on any tracker profile.

---

### 📖 Interactive In-App User Manual & Reference Guide (`v1.18.0`)
- **Status**: ✅ Implemented in `v1.18.0`
- **Delivered**: Interactive two-column documentation modal (`#userManualModal`, `USER_MANUAL.md`) with live search, sticky Table of Contents, 10 high-resolution screenshots, and lightbox viewer.

---

### 🎯 Grab Ticket Number from Email Subject (`[XXXX-XX-XXXX]`)
- **Status**: ✅ Implemented in `v1.17.0`
- **Delivered**: Manual `🎯 Grab Ticket` button (`#btnDockGrabTicket`, `#btnModalGrabTicket`, and dynamic custom ticket fields) extracts bracketed hyphenated ticket patterns from Subject, normalizes to uppercase, and merges comma-delimited without duplicates.

---

### 🔄 Forward Batch Sync Across Daily Tabs
- **Status**: ✅ Implemented in `v1.17.0`
- **Delivered**: `🔄 Sync Forward` button in `#bottomEditorDock` and `#ticketDetailsModal` (`handleForwardBatchSync`). Propagates newly added details forward across newer `MM-DD-YYYY` tabs non-destructively with confirmation diff preview.

---

### 📥 Sync from Previous Entry ("Pull from Prior Tab")
- **Status**: ✅ Implemented in `v1.17.0`
- **Delivered**: `📥 Pull Prior` / `📥 Pull from Prior Tab` button in `#bottomEditorDock` and `#editModal` (`handlePullFromPriorTab`). Scans earlier `MM-DD-YYYY` tabs for matching requests and fills blank fields while comma-merging Ticket Numbers.

---

### 🗂️ Multi-Department Tracker Tabs & Dynamic Column Schema Engine
- **Status**: ✅ Implemented in `v1.17.0`
- **Delivered**: Multiple Tracker Profiles in `#trackerProfilesBar`, dynamic Row-1 header discovery & role mapper (`#schemaMapperModal`), and dynamic table/editor grid generation.

---

## 3. Completed Architectural Backlog (`v1.17.0`)

| Feature / Suggestion | Source | Status | Implementation Summary |
|---|---|---|---|
| **Dynamic Schema Mapping Configuration** | `TrackerUI Architectural Recs` | ✅ Implemented in `v1.17.0` | Full Row-1 header discovery (`resolveWorkbookSchemaConfig`), semantic role mapper modal (`#schemaMapperModal`), series-aware override persistence (`getWorkbookSeriesKey`), and dynamic table/form generation. |
| **IndexedDB Local Fail-Safe Cache** | `TrackerUI Architectural Recs` | ✅ Implemented in `v1.17.0` | Stages serialized `.xlsx` buffers in `IndexedDB` (`stagedPrimarySave::*`) whenever Desktop Excel locks the primary working file, keeps in-memory edits live, surfaces `💾 Retry Primary Save` (`#btnRetryPrimarySave`), and prompts recovery on reload. |
| **Supervisor Pipeline: Subtype → Parent Type Lookup** | `Supervisor Pipeline (Phase 2)` | ✅ Implemented in `v1.17.0` | `resolveActionParentCategory()` maps action subtypes via custom JSON overrides, `validation lists` category columns, and built-in operational category rules across `#ticketDetailsModal` and `#masterRollupModal`. |
| **Web Worker Background ExcelJS Parsing** | `Deep Processing (Phase 3)` | 🔄 Superseded by **LedgerUI** (`v1.22.0`) | Originally offloaded multi-workbook `.xlsx` parsing to a `Blob` Web Worker; superseded in `v1.22.0` by lock-free `_ViewOnly_JSON/` mirrors indexed in **LedgerUI**'s `IndexedDB` store. |
| **Multi-File Master Tracker Aggregation Loop** | `Deep Processing (Phase 3)` | 🔄 Deprecated in TrackerUI (`v1.22.0`) → **LedgerUI** | Removed from TrackerUI in `v1.22.0` (did not traverse `Agents/<Name>/` subfolders and duplicated **LedgerUI**'s standalone team ledger appliance). |
| **External Config File (`.json`)** | `TrackerUI Architecture` | ✅ Implemented in `v1.17.0` | `Export Workspace Config (.json)` (`#btnExportConfigJson`) and `Import Workspace Config (.json)...` (`#btnImportConfigJson`) in **Tools & Setup**. |

---

---
## 4. Parked & Deferred Scope

| Concept | Status | Rationale |
|---|---|---|
| **Cross-Queue Ticket Claiming (Direct Workbook Tombstoning)** | 🔄 Superseded by Queue #4 (**LedgerUI**) | Direct workbook-to-workbook tombstoning is superseded by the planned **LedgerUI** database & conflict-free `_SharedQueue/` claim architecture in Queue #4. |
| **Hidden UUID Configuration Sheets (`TrackerConfig`)** | ✅ Implemented in `v1.20.0` | Delivered in **Queue #2** (`v1.20.0`) storing Agent Name, Agent UUIDv4, optional Role/Default View, and workbook-level settings in a hidden `TrackerConfig` tab. |
| **Nested Agent JSON Config Storage** | ✅ Implemented in `v1.20.0` | Delivered in **Queue #3** (`v1.20.0`) via `_Config/trackerui-config.json` and `Agents/<AgentName>/_State/trackerui-config.json` (with full Chrome-wipe state snapshots queued in Queue #4). |
| **Mass Report Filter (380,000-Row Client-Side `Set` Filter)** | ⏸️ Parked | Explicitly parked. High memory overhead; requires `{ header: 1 }` stream parsing to avoid V8 memory crashes. |
| **Smart Scratchpad (Real-Time Regex Lot # & Title Extractor)** | ⏸️ Parked | Split-pane scratchpad with automated regex scraping for 8-digit lot numbers. Parked in favor of Excel-like in-app scratch sheet tabs (`v1.15.0`). |
| **Chart.js Metric View for Current Data** | 📋 Promoted to Section 1 | Superseded by the **Charts & Visual Analytics Panel (Phase 1 & 2)** proposal in Section 1 above (preferring lightweight zero-dependency SVG charts first, with optional Chart.js UMD if needed). |

---

## 5. Established Architecture Decisions (Implemented vs. Decided Against)

| Implemented Choice | Decided Against | Date | Rationale |
|---|---|---|---|
| **IndexedDB + JSON NoSQL Store (`LedgerUI` Appliance)** | Ring-buffer `.xlsx` mirror synchronization | `2026-11` | Per-agent, per-workbook `.json` mirrors (`_ViewOnly_JSON/`) + IndexedDB indexing eliminate Desktop Excel file locks and OneDrive multi-writer contention while powering the shared queue (`_SharedQueue/`) and CSV/XLSX exports cleanly. |
| **Exclude `Master Accounts` Tab from New Monthly Workbooks** | Auto-generating a `Master Accounts` tab | `2026-11` | Creating a new monthly workbook no longer requires or creates a `Master Accounts` sheet. Bidirectional Broker ↔ Master # auto-fill automatically learns from existing entries across daily tabs. |
| **Pure Immutable UUIDv4 Primary Keys (Hidden Col K/L)** | Using Ticket # as Primary Key | `2026-10` | Ticket numbers are optional metadata that may be omitted or updated later. Hidden Column K/L strictly holds a pure 36-character UUIDv4 (`crypto.randomUUID()`) as the immutable row key. |
| **Directory-Based I/O (`showDirectoryPicker`)** | Single-file `showOpenFilePicker` | `2026-10` | Directory handles allow automatic monthly workbook discovery, template cloning, `_Backups/` management, and background dual-write mirroring without repeated file-dialog prompts. |
| **Zero-Build Vanilla PWA Structure** | Bundlers / Frameworks (Vite, Webpack, React) | `2026-10` | Keeps the app directly runnable on `localhost` (VS Code Live Server) and GitHub Pages (`https://`) with zero build steps. |
