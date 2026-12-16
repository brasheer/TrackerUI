# TrackerUI (`v1.26.1`) — Complete User Manual & Reference Guide

Welcome to the official **TrackerUI User Manual**. TrackerUI is a standalone, zero-build Progressive Web App (PWA) purpose-built for managing daily support requests, multi-department Excel workbooks, editable scratch spreadsheets with live `=FILTER` array formulas, conflict-free **`_SharedQueue/`** team handoffs, and lock-free **`_ViewOnly_JSON/`** mirrors synced bidirectionally with **LedgerUI** directly inside your local, OneDrive, or SharePoint folders.

---

## 📑 Table of Contents

1. [Browser Requirements, First-Time Setup & Agent Identity](#1-browser-requirements-first-time-setup--agent-identity)
2. [Workspace Layout, Navigation Hierarchy & Display Modes](#2-workspace-layout-navigation-hierarchy--display-modes)
3. [Connecting Folders, Lock-Free JSON Mirroring, Multi-Tab Locking & Fail-Safe Saves](#3-connecting-folders-lock-free-json-mirroring-multi-tab-locking--fail-safe-saves)
4. [The Split Header Menus (`🛠️ Tools ▾` & `⚙️ Setup ▾`)](#4-the-split-header-menus-️-tools---️-setup-)
5. [Daily Request Management, Toolbar Switches, Flagging, Row Highlights & Resizable Columns](#5-daily-request-management-toolbar-switches-flagging-row-highlights--resizable-columns)
6. [Time-Saving Editor Power Tools (`🎯 Grab Ticket`, `📥 Pull Prior`, `🔄 Sync Forward`, Drafts & `Enter` Save)](#6-time-saving-editor-power-tools--grab-ticket--pull-prior--sync-forward-drafts--enter-save)
7. [Multi-Department Trackers, Full-Column Schema Manager & Lockable Form Layout](#7-multi-department-trackers-full-column-schema-manager--lockable-form-layout)
8. [Ticket Details, Multi-Day Timeline & Coordinator Overlays](#8-ticket-details-multi-day-timeline--coordinator-overlays)
9. [Searching, Sorting, Like-Item Filtering, Batch Actions & Row Copy/Paste](#9-searching-sorting-like-item-filtering-batch-actions--row-copypaste)
10. [Smart Daily & Cross-Workbook Rollover, Overdue Aging & Carryover Engine](#10-smart-daily--cross-workbook-rollover-overdue-aging--carryover-engine)
11. [Workbook Scratch Sheets (Formatting, Cell Types, Fill Handle, Copy + `Enter` & `Auto-Filter Lists`)](#11-workbook-scratch-sheets-formatting-cell-types-fill-handle-copy--enter--auto-filter-lists)
12. [Scratch Sheet Excel Functions, Formula Syntax & Dynamic Array Reference](#12-scratch-sheet-excel-functions-formula-syntax--dynamic-array-reference)
13. [Team Root, Shared Request Queue (`_SharedQueue/`) & Bidirectional LedgerUI Sync](#13-team-root-shared-request-queue-_sharedqueue--bidirectional-ledgerui-sync)
14. [Rolling `_Backups/`, `_State/` Chrome-Wipe Recovery, `.json` Config & PWA Updates](#14-rolling-_backups-_state-chrome-wipe-recovery-json-config--pwa-updates)
15. [Quick Reference: Where to Click & Keyboard Shortcuts](#15-quick-reference-where-to-click--keyboard-shortcuts)

---

## 1. Browser Requirements, First-Time Setup & Agent Identity

> [!IMPORTANT]
> **Use Google Chrome in Desktop Mode:** TrackerUI relies on the Chromium **File System Access API** (`window.showDirectoryPicker`) to read and write `.xlsx` workbooks and team JSON files directly in your local, OneDrive, or SharePoint folders. Opening TrackerUI in a non-Chromium browser or mobile viewport triggers a compatibility reminder that TrackerUI is designed specifically for **Google Chrome in Desktop Mode**.

### First-Time Startup Steps
1. Open TrackerUI in **Desktop Google Chrome**.
2. In the top header bar, click **`Select Agent Folder`** (or open **`⚙️ Setup ▾` → `Auto-Scaffold Team Root Folder...`** if setting up a shared team folder for the first time).
3. Select your agent tracker folder (for example, `Trackers\Agents\Jane Doe\`) and click **View files** / **Save changes** when Chrome prompts for folder access.
4. **First-Connect Agent Name Prompt**: If no identity is stored yet, TrackerUI prompts for your **Agent Name** (pre-suggesting your folder name when applicable), assigns an immutable **Agent UUIDv4**, and saves your identity to the workbook's hidden **`TrackerConfig`** sheet and `_State/`.
5. Directory handles persist per workspace profile inside `IndexedDB` so future sessions reconnect automatically (when **`Auto-Reconnect Folders on Startup`** is enabled) or with **1 click**.

---

## 2. Workspace Layout, Navigation Hierarchy & Display Modes

TrackerUI organizes your workspace into a clear **top-to-bottom parent-child hierarchy** so you always know which department workbook and which worksheet tab you are viewing:

![Main Workspace Overview](assets/images/manual/01-main-workspace-overview.png)

### Visual Anatomy (Top to Bottom)

| Zone | UI Location | Purpose & Where to Click |
| :--- | :--- | :--- |
| **1. Top Header Bar** | Very top of window | Switch monthly `.xlsx` files via **`Workbook`**, click **`Select Agent Folder`** / **`Reconnect Folder`**, launch **`Rollover / Sync`**, open **`Shared Queue`** (with live unread count badge), open **`Manual`**, or open **`🛠️ Tools ▾`** and **`⚙️ Setup ▾`**. |
| **2. `Workbooks` Bar** | Level 1 bar (below Header) | Switch between separate department tracker profiles (e.g., **`Daily Tracker`** vs. **`Vendor Operations`**). Click **`+ Tracker Tab`** on the right to add another department workbook. |
| **3. `Sheets` Bar** | Level 2 bar (below `Workbooks`) | Switch between views **inside** the active workbook: **`Daily Requests`** (all `MM-DD-YYYY` tabs) and any open **Scratch Sheets** (`Title Tracking`, `Lot Audit`, etc.). Click **`Scratch Sheets ▾`** on the right to open or create scratch sheets. |
| **4. Controls & Search Bar** | Above the table | Click **`+ New Request`**, use **`📥 Paste Row(s)`** when rows are copied, step dates via **`◀` / `▶`** around **`Day Tab`**, switch **`Scope`**, toggle **`Hide Completed`**, **`Hide ID`**, **`Newest First`**, or **`🚩 Flagged`**, or search in the **Global Search Box**. |
| **5. Quick Date Pill Strip** | Below Controls *(Ultrawide `> 1920×1080`)* | Displays clickable `MM-DD-YYYY` pills ordered oldest left → newest right with request counts. On **`1920×1080` and smaller screens**, this strip hides automatically (use **`Day Tab`** and **`◀` / `▶`**) to maximize visible table rows. |
| **6. Main Requests Table** | Center workspace | Excel-style row numbers (`#`), batch selection checkboxes, resizable columns, copyable Tracking IDs (`🔍`), split-pill filter/copy cells, wrapped multi-Master/Bidder tokens, `🚩` flag toggles, coordinator overlay pills, and color-highlighted rows. |
| **7. Bottom Editor Dock** | Pinned above Status Bar | Instant request creation & row editing without hiding the table, including auto-saved new request drafts (`● Draft Saved`), `🚩 Flag`, `📤 Send to Queue`, and lockable 12-column form layout. Click **`▾ Collapse`** (or the dock header) to fold. |
| **8. Bottom Status Bar** | Bottom edge of window | Displays save & JSON mirror telemetry, fail-safe **`💾 Retry Primary Save`** recovery button, active Agent/Workbook owner summary (including `Viewing <Teammate>'s Workbook`), open request counts, last save time, and app version (**`v1.26.1`**). |

---

## 3. Connecting Folders, Lock-Free JSON Mirroring, Multi-Tab Locking & Fail-Safe Saves

TrackerUI pairs **Primary `.xlsx` Fail-Safe Staging** with **Lock-Free `_ViewOnly_JSON/` Mirroring** (`Contract v1.3`) and **Browser Multi-Tab Session Locking** so Desktop Excel file locks never stall agents or coordinators.

```mermaid
flowchart LR
  A["Agent Saves Request / Flag / Scratch Edit"] --> B["Acquire Cross-Tab Lock & Save Mutex"]
  B --> C["1. Sync Hidden TrackerConfig & Write Working .xlsx"]
  C -->|Success| D["2. Write _ViewOnly_JSON/mirror_<ownerUuid>__<slug>.json"]
  C -->|Locked in Desktop Excel| E["Stage Buffer in IndexedDB + Show '💾 Retry Primary Save'"]
  D --> F["Ingested Lock-Free by LedgerUI & Shared Queue"]
```

![Multi-Tab Standby Lock Banner and Fail-Safe Recovery Status Bar](assets/images/manual/15-multi-tab-standby-and-fail-safe-banners.png)

### How File Safety & Ownership Protections Work
1. **Automatic File Filtering**: When scanning your Agent Folder, TrackerUI excludes temporary Excel lock files (`~$*`), legacy `*(VIEW ONLY).xlsx` files, and `_Backups/` snapshots so you only open working `.xlsx` files.
2. **Lock-Free `_ViewOnly_JSON/` Mirror**: Every save automatically emits `_ViewOnly_JSON/mirror_<ownerUuid>__<workbookSlug>.json` (`trackerui.mirror.v1`) containing normalized, deduplicated request records, uniform `[MM-DD-YYYY hh:mm AM/PM]` chronological notes, `timeline[].isOverdue` history, and timestamped `flagged` states for **LedgerUI**—completely eliminating Excel file-lock collisions.
3. **Foreign Workbook Owner Identity Preservation (`TrackerConfig`-First)**: Owner attribution resolves from the workbook's hidden **`TrackerConfig`** sheet first, then `Agents/<Name>/` folder path, and filename prefix only as a last resort. If you open a teammate's workbook, TrackerUI displays `Viewing <Owner>'s Workbook` and **never** overwrites their `TrackerConfig` identity, `_State/`, or `_ViewOnly_JSON/` owner UUID.
4. **Fail-Safe Primary Save Cache (`💾 Retry Primary Save`)**: If Desktop Excel has your working `.xlsx` file locked during a save, TrackerUI stages the exact serialized workbook buffer inside `IndexedDB` so **zero edits are lost** (while still updating `_ViewOnly_JSON/`). Close Desktop Excel and click **`💾 Retry Primary Save`** on the bottom-left status bar.
5. **Multi-Tab Standby Lock & External Modification Guard**: Opening TrackerUI in a second browser tab places the duplicate tab into **Read-Only Standby Mode** (`🔒 Active in Another Tab`), pausing auto-saves to prevent race conditions. Click **`⚡ Take Over Active Session Here`** to claim the session and reload fresh data from disk.

---

## 4. The Split Header Menus (`🛠️ Tools ▾` & `⚙️ Setup ▾`)

To keep everyday workflow actions separate from configuration and appearance settings, the top-right header divides actions into **`🛠️ Tools ▾`** and **`⚙️ Setup ▾`**:

### A. `🛠️ Tools ▾` (Everyday Workflow Actions)
- **Active Day Tab Management**:
  - **`New Day Tab (Blank or Rollover)...`**: Create a blank `MM-DD-YYYY` tab or immediately roll over unfinished requests (from the active workbook or a prior month's tracker).
  - **`Rollover from Previous Sheet...`**: Carry unfinished items strictly from the immediately preceding `MM-DD-YYYY` sheet.
  - **`Rename Current Day Tab...`** / **`Delete Current Day Tab...`**: Rename or delete `MM-DD-YYYY` daily sheets (reference sheets `template`, `validation lists`, `Master Accounts`, and `TrackerConfig` remain protected).
- **Workspace, Queue & Export**:
  - **`Shared Request Queue...` (`_SharedQueue`)**: View, post, claim, or take over team requests (also accessible directly from the top header **`Shared Queue`** button).
  - **`Create New Scratch Sheet...`**: Add a freeform spreadsheet tab or launch the **Title Tracking + Red/Yellow/Green `=FILTER` Side Lists** starter template.
  - **`Export Current View (.csv)`**: Download the currently filtered Standard or Custom Department table view as a clean UTF-8 BOM `.csv` file.
  - **`Batch Delete Requests Mode`**: Toggle checkbox deletion mode with confirmation banner.

### B. `⚙️ Setup ▾` (Appearance, Editor, Identity, Folders, Schema & Recovery)
1. **Appearance & Display**:
   - **`Light` / `Auto` / `Dark`**: Switch display mode anytime.
   - **`Color Theme`**: Choose from **6 surface palettes**: `Slate Navy (Default)`, `Midnight Contrast`, `Graphite Neutral`, `Arctic Nord`, `Warm Espresso`, or `Deep Forest`.
   - **`Accent Color`**: Pick from **8 preset swatches** (`Sky`, `Indigo`, `Violet`, `Emerald`, `Teal`, `Amber`, `Rose`, `Coral`) or click **`🎨`** to choose any custom hex accent color (with automatic WCAG contrast adjustment).
   - **`Text Size` (`A−` / Slider / `A+`)**: Scale UI typography and controls from **85% to 125%** (`Reset` restores `100%`).
   - **`Reset Table Column Widths`**: Restore dragged table column widths back to automatic defaults.
2. **Request Editor**:
   - **`Keep Request Fields on New Save`**: When checked, saving a new request (either by pressing **`Enter`** or clicking **`Save`**) keeps it open in the editor and automatically switches to **Editing mode** for that newly saved entry—so subsequent saves update that same row in place instead of creating duplicate entries. Click **`＋ Clear / New`** whenever you want to clear the editor and start a fresh request.
3. **Agent Identity & Startup View**:
   - **`Set Agent Name & Identity...`**: Configure your **Agent Name**, view your immutable **Agent UUIDv4**, set an optional **Role** (`Agent`, `Supervisor`, `Team Lead`), and choose your **Startup Default View** (`Daily Tracker` or `First Scratch Sheet`), synced into the hidden `TrackerConfig` worksheet.
4. **Directories & Mirroring**:
   - **`Tracker Workbooks Folder...`**, **`Templates Folder`**, and **`Team Root Folder`**: Connect or reset directory handles.
   - **`Auto-Scaffold Team Root Folder...`**: Select a shared OneDrive/SharePoint root folder to automatically build `_Config/`, `_Templates/`, `_ViewOnly_JSON/`, `_SharedQueue/`, and `Agents/<YourName>/{_Backups/, _State/}` (with pre-flight nesting protection).
   - **`Write JSON Mirror (_ViewOnly_JSON/)`** & **`Auto-Reconnect Folders on Startup`**.
5. **Workbook, Schema & Backups**:
   - **`Create New Monthly Workbook...`**: Clone from a template `.xlsx` or bootstrap a fresh workbook (and optionally roll over unfinished items from last month's workbook right away).
   - **`Workbook Backups & Restore...` (`_Backups`)**: Capture manual snapshots, download backups, or restore rolling daily / pre-version / pre-action backups.
   - **`Configure Column Mapping...`**: Open the Full-Column Schema Manager.
   - **`Bootstrap / Repair Workbook Schema`**, **`Add Department Tracker Tab...`**, **`Rename Active Tracker Tab...`**, and **`Use Mock Master Accounts (Dev Test)`**.
6. **Recovery, Config & Updates**:
   - **`Restore Settings from _State/...`**: Recover personal settings, column widths, flags, and preferences after a browser cache wipe or computer switch.
   - **`Export Workspace Config (.json)`** / **`Import Workspace Config (.json)...`**: Portable workspace backup/restore.
   - **`User Manual & Reference Guide...`** & **`Check for Updates & Clear Cache`**.

---

## 5. Daily Request Management, Toolbar Switches, Flagging, Row Highlights & Resizable Columns

![Overdue Red and Waiting Purple Row Highlights, Row Numbers, and Split-Pill Copy Buttons](assets/images/manual/11-overdue-and-waiting-highlights.png)

### Toolbar Toggle Switches (Persistent Across Sessions)
- **`Hide Completed`**: Collapses `Complete` rows (turns **green** and shows `Hiding Completed (N)` when active).
- **`Hide ID`**: Hides the bottom UUIDv4 Tracking ID strip on every row for a tighter vertical view. When visible, clicking the `🔍` UUID filters history across tabs, while clicking its inline copy button copies the full 36-character UUIDv4.
- **`Newest First`**: Reverses row order (turns **green** when active) so newer daily tabs and newest rows appear at the top of the list instead of bottom-appended Excel order.
- **`🚩 Flagged`**: Filters the table to requests flagged for follow-up (`🚩 Flagged Only (N)`), synced bidirectionally with **LedgerUI**.

### Visual Row Cues, Resizable Columns & Table Ergonomics
1. **Excel-Style Row Numbers (`#`) & Draggable Column Widths**:
   - Sequential row numbers (`1..N`) appear down the left edge (hovering shows the exact Excel sheet and row number).
   - Drag the right border of any column header (`48px–680px`) to resize columns 1:1 with your cursor, double-click a divider to reset, or use **`⚙️ Setup ▾` → `Reset Table Column Widths`**. Widths persist per profile/schema in `localStorage`, `_State/`, and `TrackerConfig`.
2. **Row Status Color-Coding (`Overdue`, `Waiting / On Hold`, & `Complete`)**:
   - **`Overdue` Rows**: Bold **red perimeter outline** + **red row tint**.
   - **`Waiting` / `Waiting on Buyer` / `On Hold` Rows**: **Purple perimeter outline** + **purple row tint**.
   - **`Complete` Rows**: **Green perimeter outline** + **green row tint**.
3. **Split-Pill Filter/Copy & Multi-Master/Bidder Token Wrapping**:
   - On **Subject**, **Ticket #**, **Master #**, **Bidder #**, **Yard #**, and individual **Lot #** tokens: **click the left value text** to filter matching rows across all tabs, or **hover and click the right copy icon** to copy to clipboard without filtering.
   - Multiple Master or Bidder codes on a single request wrap cleanly as individual clickable token chips aligned beneath `M:` and `B:`.
   - **Status-Folded `Accessed` Time**: Each row's last-accessed time appears neatly beneath its Status pill (`Status • Accessed ↕` sortable).
4. **1-Click Bidirectional Request Flagging (`🚩`) & Coordinator Badges**:
   - Click **`🚩`** in any row's Actions cell (or **`🚩 Flag`** in the Bottom Dock / Ticket Details, or **`🚩 Flag for Follow-Up`** in the Popup Modal) to flag or unflag a request.
   - Flag changes stamp `flagUpdatedAt` and `flaggedBy` (including explicit unflag tombstones, newest timestamp wins) so flags and unflags sync cleanly in both directions between **TrackerUI** and **LedgerUI**.
   - Any coordinator **tags (`🏷️`)** or **status override (`📌 Coord: <Status>`)** applied in **LedgerUI** appear directly on the request row and are searchable in Global Search.

### Creating & Editing Requests
- **Create / Edit**: Click **`+ New Request`** in Controls, **single-click any table row** to edit in the **Bottom Editor Dock**, or click **`Edit`** / **`Popup Editor`** for a modal dialog.
- **Strict `Broker Name ↔ Master #` Auto-Fill & Standalone `Yard #` List**:
  - Typing or selecting a known **Broker Name** (`Col C`) auto-fills its paired **Master #** (`Col D`), and typing a **Master #** reverse-fills **Broker Name**—without overwriting **Bidder #** (`Col E`) or **Yard #** (`Col G`).
  - **Yard #** (`Col G`) provides its own searchable `Yard # — Yard Name` dropdown populated from `Yard List` / `validation lists` (resolving typed Yard Names to their Yard # automatically).
- **Immutable UUIDv4 (`Col K`) & Duplicate-Safe Key Reuse**: Hidden Column K stores a lowercase 36-character UUIDv4 (`crypto.randomUUID()`). Editing a row strictly preserves its UUIDv4; creating a new entry matching an existing request's identity automatically reuses its Tracking ID so multi-day history stays unified.
- **Uniform Timestamp Standard (`[MM-DD-YYYY hh:mm AM/PM]`)**: Clicking **`+ Insert Timestamp`** (or saving Quick Notes, Rollovers, Queue Handoffs, and Bidirectional LedgerUI Notes) formats all timestamps uniformly as **`[MM-DD-YYYY hh:mm AM/PM]`** and automatically normalizes legacy slash-formatted dates.

---

## 6. Time-Saving Editor Power Tools (`🎯 Grab Ticket`, `📥 Pull Prior`, `🔄 Sync Forward`, Drafts & `Enter` Save)

Located in the **Bottom Editor Dock** and **Popup Modal Editor**:

1. **`🎯 Grab Ticket` (Above Ticket Number)**: Extracts bracketed, hyphenated ticket IDs such as `[REQ-26-4418]` from **Subject**, strips brackets, normalizes to uppercase, and merges comma-delimited into **Ticket Number** without duplicates.
2. **`📥 Pull Prior` (Dock / Modal Header)**: Scans older `MM-DD-YYYY` tabs for the latest matching request (by UUID, Ticket #, Broker/Master/Lot identity, or Subject) and fills **only currently blank fields** while comma-merging Ticket Numbers.
3. **`🔄 Sync Forward` (Dock Header & Ticket Details)**: Propagates newly entered Ticket #s, Master #s, Bidder #s, or Lot #s forward onto newer rolled-over daily tabs non-destructively after preview confirmation.
4. **Auto-Saved New Request Drafts (`● Draft Saved` / `📝 Resume Draft`)**: Unsaved text typed in New Request mode is cached automatically in browser storage. If you click an existing row to edit it, click **`📝 Resume Draft`** in the dock header to jump right back to your draft.
5. **Keep Saved Request Open & Auto-Switch to Editing (`Keep Request Fields on New Save`)**: Enable **`Keep Request Fields on New Save`** under **`⚙️ Setup ▾ → Request Editor`** to keep a newly saved request open in the editor and automatically switch into **Editing mode** for that entry (so further edits and `Enter`/`Save` updates modify it in place until you click **`＋ Clear / New`**).
6. **`📤 Send to Queue` (Dock Header & Ticket Details)**: Publishes or returns the active request directly to `_SharedQueue/` when connected to a Team Root folder.

---

## 7. Multi-Department Trackers, Full-Column Schema Manager & Lockable Form Layout

![Custom Department Tracker with Unlocked 12-Column Form Layout Controls](assets/images/manual/03-custom-department-and-layout-editor.png)

### Managing Multiple Department Trackers (`Workbooks` Bar)
- Click **`+ Tracker Tab`** on the right of the **`Workbooks`** bar (or inside `⚙️ Setup ▾`) to open an independent department profile (`Vendor Operations`, `Title Desk`, etc.), each with its own folders, workbook, and schema.
- **Double-click** any workbook tab to rename it, or click **`×`** to close secondary tabs without touching files on disk.

### Adjusting the 12-Column Form Grid (`🔒 Layout` → `🔓 Lock Layout`)
1. Click **`🔒 Layout`** in the Bottom Editor Dock header to unlock customization controls (**`🔓 Lock Layout`**).
2. Reorder field cards visually with **`◀` / `▶`** without altering Excel column positions (`Col A`, `Col B`, etc.).
3. Resize field widths (`2/12` to `12/12`) via **`−` / `+`** or by dragging card right borders; adjust Notes textarea height (`1r`–`6r`) with **`↕−` / `↕+`**.
4. Click **`🔓 Lock Layout`** to save per schema, or **`↺ Reset Layout`** to restore defaults.

### Full-Column Schema Manager (`Configure Column Mapping...`)

![Configure Column Mapping Modal](assets/images/manual/04-column-mapping-modal.png)

Open **`⚙️ Setup ▾` → `Configure Column Mapping...`** to customize every detected column across both **Standard** and **Custom Department** workbooks:
- **Table & Editor Visibility**: Show or hide individual columns in the table or editor (hidden editor columns are preserved non-destructively on save).
- **Custom Display Labels & Semantic Roles**: Override display labels (preserving Excel Row-1 headers) and assign semantic roles (`Primary Subject`, `Status`, `Action Notes`, `Ticket #`, `Requested Action / Subtype`, `Secondary / Account`).
- **Per-Column Data Types, Dropdown Sources & Input Controls**: Choose `Text (Auto)`, `Uppercase Code`, `Number`, `Currency`, `Date`, or `Multi-line Notes`; bind any `validation lists` column, `Master Accounts`, `Yard List`, or custom comma-separated options; and switch between **Searchable `<datalist>`** vs. **Strict `<select>`** dropdowns.
- **Per-Column `📋 Copy` Toggles**: Choose exactly which columns render split-pill copy buttons.

---

## 8. Ticket Details, Multi-Day Timeline & Coordinator Overlays

![Ticket Details and Aggregated Notes Timeline](assets/images/manual/05-ticket-details-and-timeline.png)

### How to Open & Use Ticket Details
- Click **`Details`** on any row, click **`[+] Expand`** inside Action Notes, or click **`Ticket Details & History`** in the Bottom Dock header.
- Inspect full request metadata with **Split-Pill Copy Buttons**, **1-click copyable UUIDv4 badge**, **Parent Category** classification, **`🚩 Flag` toggle**, **`📤 Send to Queue`**, and total days tracked.
- **Coordinator Overlay Banner (`LedgerUI` Sync)**: When a coordinator in **LedgerUI** applies a **Status Override (`📌 Coord: ...`)**, **Tags (`🏷️`)**, or **Coordinator Notes**, Ticket Details highlights them at the top with a 1-click **`✓ Apply`** button to adopt the coordinator's suggested status directly into your Excel sheet.
- **Chronological Daily Timeline & Quick Notes**: View every daily appearance ordered oldest → newest with uniform **`[MM-DD-YYYY hh:mm AM/PM]`** timestamp chips, click **`Edit Row`** on any day, or type in **`Append New Timestamped Note to Latest Entry`** and click **`＋ Add Timestamped Note`**.

---

## 9. Searching, Sorting, Like-Item Filtering, Batch Actions & Row Copy/Paste

![Light Mode Theme, 1-Click Like-Item Filter and Floating Batch Action Bar](assets/images/manual/10-light-mode-and-batch-actions.png)

1. **Automatic Global Search**: Typing in `#searchInput` searches **all `MM-DD-YYYY` tabs** across every column—including **flagged** state, coordinator **tags**, and coordinator **notes**—then returns to your **`Scope`** (`Current Day Tab Only` / `All Daily Tabs`) when cleared.
2. **Column & Sub-Column Sorting**: Click any column header to sort ascending (`↑`) / descending (`↓`), or click sub-headers (**`Master`** vs. **`Bidder`**, **`Yard`** vs. **`Lots`**, **`Accessed`** vs. **`ID`**) individually.
3. **1-Click Like-Item Filtering**: Click any **`🔍 Tracking ID`**, **`Ticket #`**, **`Broker`**, **`Master #`**, **`Bidder #`**, **`Action`**, **`Yard #`**, **`Lot #`**, or **`Status`** chip to isolate matching entries across the workbook. Click **`✕ Clear Filter / Sort`** to reset.
4. **Floating Batch Action Bar**: Tick left-hand row checkboxes to open the bottom Batch Bar (`X selected`):
   - **Batch Status Update**: Pick a status (`Pending`, `In Progress`, `Waiting`, `Waiting on Buyer`, `On Hold`, `Overdue`, `Escalated`, `Complete`) and click **`Apply`**.
   - **Batch Delete**: Click **`Delete`** (automatically captures a `pre-delete` `.xlsx` backup first and deletes bottom-up so row indices never shift).

### Manual Row Copy & Paste Across Daily Tabs

![Manual Row Copy and Paste Across Daily Tabs](assets/images/manual/12-manual-row-copy-and-paste-across-tabs.png)

- **Direct 1-Step Copy**: Check 1+ rows → click **`📅 Copy to Next Day / Tab...`** → pick or type any `MM-DD-YYYY` date (auto-creates the tab from `template` if missing) while preserving hidden Column K Tracking IDs.
- **Two-Step Copy & Paste**: Check 1+ rows → click **`📋 Copy Row(s)`** (or `Ctrl+C`) → switch to any `MM-DD-YYYY` tab → click **`📥 Paste Row(s) (N)`** in Controls (or `Ctrl+V`).

---

## 10. Smart Daily & Cross-Workbook Rollover, Overdue Aging & Carryover Engine

![Rollover and Sync Unfinished Requests Modal](assets/images/manual/06-smart-rollover-modal.png)

Click **`Rollover / Sync`** in the top header (or **`🛠️ Tools ▾` → `Rollover from Previous Sheet...`**) at the start of a shift or new month:

1. **Target Daily Tab (`MM-DD-YYYY`)**: Choose **`Today`**, **`Tomorrow`**, **`Latest Tab`**, or enter a custom date. Missing tabs are cloned automatically from `template` in chronological left-to-right order.
2. **Cross-Workbook Prior-Month Rollover (`Source Tracker Workbook`)**: Starting a brand-new monthly workbook (e.g., transitioning from `November 2026.xlsx` to `December 2026.xlsx`)? Select the previous month's `.xlsx` file in **`Source Tracker Workbook`** (auto-suggested when creating a new monthly workbook or rolling into an empty first tab) to carry forward all unfinished requests—preserving original UUIDv4 Tracking IDs, uniform chronological notes, and custom column mappings **read-only without mutating last month's file**.
3. **Source Sheet Scope**: Choose **`Previous Sheet Only`** or **`All Prior Sheets`** (scans oldest → newest, plus optional future-dated tab inclusion).
4. **Waiting / On Hold Preservation, Smart Overdue Aging & `>10d` Auto-Close (`🔓 Keep Open`)**:
   - **`Waiting`**, **`Waiting on Buyer`**, and **`On Hold`** requests stay preserved in **purple preview cards** and are never dropped.
   - Active unfinished items **more than 5 days old** (`> 5d`) or **carried over 7+ times** automatically promote to **`Overdue`** (`red outline + red background tint`) with an aging summary badge.
   - Requests that have been **Overdue for more than 10 days (`> 10d`)** are automatically marked **`Closed`** during Rollover/Sync unless you explicitly check **`🔓 Keep Open`** (unchecked by default—toggleable in the Bottom Dock, Popup Editor, Ticket Details, or directly inside the Rollover preview).
5. **Pre-Rollover Safety Backup & Idempotent Merge**: Automatically captures a `pre-rollover` `.xlsx` backup in `_Backups/`, merges newer notes chronologically without duplicating rows already on the target tab, and lets you optionally reopen items completed on a later sheet.

---

## 11. Workbook Scratch Sheets (Formatting, Cell Types, Fill Handle, Copy + `Enter` & `Auto-Filter Lists`)

Any non-`MM-DD-YYYY` worksheet outside reserved reference tabs (`template`, `validation lists`, `Master Accounts`, `Yard List`, `TrackerConfig`) opens as a full editable **Scratch Sheet** under **`Scratch Sheets ▾`**.

![Scratch Sheet Workspace and Right-Click Context Menu](assets/images/manual/07-scratch-sheet-and-context-menu.png)

### 1. Navigation, Text Formatting (`B` / `I` / `U` / Align) & Copy + `Enter` Paste
- **Inline Editing**: Single-click and type to replace, or press `F2` / double-click to edit existing text or formulas.
- **Text Formatting & Alignment Toolbar / Context Menu**:
  - Toggle **Bold (`Ctrl+B`)**, **Italic (`Ctrl+I`)**, **Underline (`Ctrl+U`)**, **Text Alignment (`Left`, `Center`, `Right`)**, or **Clear Text Formatting** (including **Row 1 Unbold** when Row 1 holds regular data rather than headers). All styles persist directly to `.xlsx` and 50-step Undo/Redo.
- **Range Selection Stats**: Highlighting 2+ cells displays **`Count`**, **`Sum`**, and **`Avg`** in the Formula Bar.
- **Copy + `Enter` Paste vs. `Ctrl+V`**:
  - **`Ctrl+C` → move → `Enter`**: Pastes immediately and clears the copy marquee.
  - **`Ctrl+C` → `Ctrl+V`**: Pastes while keeping the marquee active for repeated pasting.
  - Preserves fill colors, bold/italic/underline styles, alignments, borders, and auto-shifted relative formulas—and pastes clean styled HTML tables into Outlook, Gmail, and Teams.

### 2. Cell Data Types (`Type:`) & Corner Fill Handle Square
- **`Type:` Selector**: Choose **`Auto`**, **`Text (@)`** (strictly locks Lot IDs and `11+`-digit carrier tracking numbers against scientific notation or auto-incrementing), **`Date (MM/DD/YYYY)`**, **`Number (123)`**, or **`Currency ($)`**.
- **Corner Fill Handle Square**: Drag the bottom-right blue square to extrapolate **Dates** (`+1 day`) and **Numbers** (`+1` or multi-cell linear delta), **double-click** to auto-fill down alongside adjacent columns, or hold **`Ctrl`** while dragging to copy without incrementing.

### 3. Live `Auto-Filter Side Lists` (Red / Yellow / Green Title Tracking Workflow)

![Auto-Filter Side Lists Formula Builder Modal](assets/images/manual/13-scratch-auto-filter-lists-modal.png)

Click **`Auto-Filter Lists`** in the Scratch toolbar (or right-click → **`Auto-Filter Side Lists...`**) to generate three live `=FILTER` side buckets:
- **Red List (Missing Tracking #)**: Rows where the criteria column is blank.
- **Yellow List (`"Duplicate"`)**: Rows matching `"Duplicate"` (case-insensitive).
- **Green List (Available / Occupied)**: Rows with an occupied tracking number.

![Live =FILTER Red, Yellow and Green Side Lists with Corner Fill Handle](assets/images/manual/14-scratch-live-filter-buckets-and-fill-handle.png)

### 4. Excel Fill Colors, Striped Rows & `Data to Columns`
- **`Fill ▾` & Context Swatches**: Apply Excel-native pastel fills and status tints (`Good`, `Neutral`, `Bad`) saved into `.xlsx`.
- **`Striped rows`**: App-only alternating row shading (never alters `.xlsx` fills).
- **`Data to Columns`**: Split delimited text (`Comma`, `Tab`, `Semicolon`, `Pipe`, `Hyphen`, `Space`, or `Other`) across columns with live preview and `Ctrl+Z` undo.

![Data to Columns Split Delimited Text Wizard](assets/images/manual/08-data-to-columns-modal.png)

---

## 12. Scratch Sheet Excel Functions, Formula Syntax & Dynamic Array Reference

TrackerUI includes a live in-app **Scratch Sheet Formula & Dynamic Array Spill Engine** (`fx`). Formulas execute immediately as cells change and save as real OpenXML `<f>` formulas compatible with Desktop Excel.

> [!NOTE]
> Complex Desktop Excel-only formulas (such as `=XLOOKUP`, `=LET`, `=LAMBDA`, or external workbook links) remain safely preserved inside the `.xlsx` archive and recalculate when opened in Desktop Excel. Dismiss the blue formula notice strip anytime via **`Acknowledge ✕`**.

### A. Supported Dynamic Array, Logical, Math & Text Functions

| Category | Function & Syntax | What It Does in TrackerUI |
| :--- | :--- | :--- |
| **Dynamic Arrays** | `=FILTER(array, include, [if_empty])` | Filters rows (or single-row columns) where `include` is true and **spills** matches downward/rightward while skipping blank source rows. Returns `if_empty` (or `#CALC!`) when 0 rows match. |
| **Dynamic Arrays** | `=UNIQUE(array)` | Extracts deduplicated rows/values (case-insensitive) and spills the unique list. |
| **Dynamic Arrays** | `=SORT(array, [sort_index], [sort_order])` | Sorts a range or nested `=FILTER(...)` output by 1-based `sort_index` (default `1`) and `sort_order` (`1` asc, `-1` desc) across Dates, Numbers, and text. |
| **Conditional / Logic** | `=IF(condition, value_if_true, [value_if_false])` | Evaluates scalar conditions or broadcasts across array ranges (including range false-branches). |
| **Conditional / Logic** | `=AND(...)` / `=OR(...)` / `=NOT(logical)` | Multi-argument boolean logic (`AND`/`OR`) and scalar or array-broadcast negation (`NOT`). |
| **Information** | `=ISBLANK(v)` / `=ISEMPTY(v)` / `=ISNUMBER(v)` / `=ISTEXT(v)` | Tests blank, numeric, or text cells (supports range array broadcasting). |
| **Counting** | `=COUNTIF(range, criteria)` | Counts matching cells via exact match (`"Duplicate"`), operators (`">100"`, `"<>Duplicate"`, `"="`, `"<>"`), or wildcards (`"*FEDEX*"`, `"B-?????"`). |
| **Counting** | `=COUNTA(v1, ...)` / `=COUNTBLANK(range)` | Counts non-empty or blank cells across ranges and spilled arrays. |
| **Aggregation Math** | `=SUM(...)` / `=AVERAGE(...)` / `=MIN(...)` / `=MAX(...)` | Numeric aggregation across cells and ranges (`AVERAGE` returns `#DIV/0!` if empty). |
| **Text Functions** | `=TRIM`, `=UPPER`, `=LOWER`, `=LEN`, `=LEFT`, `=RIGHT`, `=MID`, `=SEARCH`, `=FIND` | String cleanup, substring extraction, and 1-based lookup (`SEARCH` case-insensitive, `FIND` case-sensitive; all array-capable). |
| **Date Functions** | `=TODAY()` | Returns today's local date formatted as `MM/DD/YYYY` for comparisons and sorting. |

### B. Operators, Compound `=FILTER` Logic & Spill Error Codes
- **Operators**: `=`, `==`, `<>`, `!=`, `<`, `<=`, `>`, `>=`, `+`, `-`, `*`, `/`, and `&` (string concatenation).
- **Compound Array Criteria**: Multiply boolean ranges `(Cond1)*(Cond2)` for row-by-row **AND** logic, or add `(Cond1)+(Cond2)` for **OR** logic inside `=FILTER(...)`.
- **Relative vs. Absolute (`$`) & Cross-Sheet References**: Supports `$A$2:$D$200` locking and `'Title Tracking'!A2:D200` cross-sheet reads.
- **Spill & Error Indicators**: Blue top-left triangle marks dynamic array anchors; `#SPILL!` clears automatically once blocking cells are emptied; standard `#CALC!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, and `#CIRC!` error codes apply.

---

## 13. Team Root, Shared Request Queue (`_SharedQueue/`) & Bidirectional LedgerUI Sync

Cross-agent analytics, team rollup charts, and coordinator overlays are powered by **LedgerUI** working in lockstep with **TrackerUI** over a shared **Team Root** directory (`Contract v1.3`)—with zero Excel file-locking.

### 1. Team Root Directory Structure (`Auto-Scaffold Team Root Folder...`)
- **`_Config/ledger-manifest.json` & `trackerui-config.json`**: Binds all agents and **LedgerUI** to one explicit `ledgerId` (UUIDv4) and shared workspace defaults (without leaking personal `agentIdentity`).
- **`_ViewOnly_JSON/`**: Lock-free `mirror_<ownerUuid>__<workbookSlug>.json` snapshots written on every TrackerUI save.
- **`_SharedQueue/`**: Consolidated `shared-queue.json`, manual `items/*.json`, and per-agent `claims/*.json` receipts.
- **`_Ledger/`**: Coordinator `overlays_<actorUuid>.json` files and daily `ledger-YYYY-MM-DD.json` audit logs written by **LedgerUI**.
- **`Agents/<AgentName>/_Backups/` & `_State/`**: Per-agent rolling `.xlsx` backups and browser-wipe recovery snapshots.

### 2. Using the Shared Request Queue (`Shared Queue` Button in Header)
1. **Open & Filter by `Whose Queue`**: Click **`Shared Queue`** in the top header (shows a live unread badge excluding your own workbook echoes). Filter by **`Whose Queue`** quick-pills (`Unassigned Team Queue`, `<Teammate>'s Queue`, `My Queue`, or `Claimed Today`) and search across tickets, brokers, lots, and notes.
2. **Post or Return Requests (`📤 Send to Queue`)**: Click **`＋ Post Request to Queue`** inside the modal to create a new unassigned item, or click **`📤 Send to Queue`** in the Bottom Editor Dock / Ticket Details to hand off an existing row.
3. **Zero-Friction Out-Sick Claiming & Takeovers**:
   - Each card shows source-agent attribution, `Active Today` vs. `Inactive Today` presence, carryover/overdue badges, and any **LedgerUI** coordinator flags/tags/notes.
   - **Active-Today Priority**: Stale prior-day claims from an out-sick teammate yield automatically so you can pull and claim the ticket in **1 click**.
   - **Active Takeover (`⚡ Claim Anyway`)**: If another teammate already claimed the item today, TrackerUI warns you via a live pre-claim scan of `_SharedQueue/claims/` and lets you confirm an explicit takeover (`takeover: true`).
   - **Automatic Claim Audit Stamp**: Claiming imports (or updates) the row on your active `MM-DD-YYYY` tab, carries over any coordinator notes, and stamps `[MM-DD-YYYY hh:mm AM/PM] Claimed from <SourceAgent> by <Claimant>` into Action Notes.

### 3. Bidirectional Sync with LedgerUI (`Flags`, `Notes`, `Status Overrides` & `Tags`)
- **Bidirectional Flags, Notes, Status Overrides & Shared Team Activity (`TrackerUI ↔ LedgerUI`)**:
  - Flagging/unflagging syncs bidirectionally via `flagUpdatedAt` tombstones; coordinator notes (`ledgerNotes[]`) merge chronologically into the owning agent's latest daily tab **`Action Notes`**; and coordinator `📌 Coord:` status overrides and `🏷️` tags appear inline on rows and in Ticket Details.
  - **Peer Claims, Status Badges & On-Access Closure Sync**: Scanning `_ViewOnly_JSON/` peer mirrors and `_SharedQueue/` active claims shows compact **`🤝 Claimed by <Name>`**, **`🔄 <Name>: <Status>`**, and **`✅ Closed by <Name>`** badges inline on matching rows and inside Ticket Details. When you **open/access** an active local request that a teammate already closed, TrackerUI prompts **"Closed by <Name> — Would you like to close it here too?"** (never interrupting while you aren't accessing the row).

---

## 14. Rolling `_Backups/`, `_State/` Chrome-Wipe Recovery, `.json` Config & PWA Updates

1. **Automated Rolling Workbook Backups (`⚙️ Setup ▾` → `Workbook Backups & Restore...`)**:
   - TrackerUI maintains an automatic `.xlsx` safety ring buffer inside `_Backups/`:
     - **Daily Snapshots (`7` retained)**: Content-hashed (`SHA-256`) so unchanged files are never duplicated.
     - **Pre-Version Upgrade Snapshots (`3` retained)**: Captured automatically before the first save after a TrackerUI version upgrade.
     - **Pre-Destructive-Action Snapshots (`3` per action type)**: Captured automatically before **Smart Rollover**, **Batch Delete**, **Day Tab Delete**, and **Backup Restore**.
   - Open **`Workbook Backups & Restore...`** anytime to click **`📸 Snapshot Now`**, **`⏪ Restore`**, or **`⬇️ Download`**.
2. **Automated `_State/` Chrome-Wipe Recovery (`Restore Settings from _State/...`)**:
   - Personal preferences, theme/accent palette, column widths, form layouts, `Keep Request Fields on New Save`, and `rowFlags` / `keepOpen` snapshot automatically into `Agents/<YourName>/_State/state_<agentUuid>.json` and the workbook's hidden **`TrackerConfig`** sheet.
   - If Chrome storage is cleared or you move to a new PC, reconnecting your folder offers a 1-click **Restore My Settings** prompt (or trigger **`⚙️ Setup ▾` → `Restore Settings from _State/...`** anytime).
3. **Portable `.json` Config & Orange Pulsing PWA Updates**:
   - Use **`Export Workspace Config (.json)`** / **`Import Workspace Config (.json)...`** under **`⚙️ Setup ▾`** to share department profile schemas and form layouts.
   - When a new release deploys, the top-left **`v1.26.1`** version pill pulses **orange** (`Update Ready`) alongside an **Update Available → `Reload Now`** banner (or click **`Check for Updates & Clear Cache`** in **`⚙️ Setup ▾`**).

---

## 15. Quick Reference: Where to Click & Keyboard Shortcuts

### Where to Click Cheat Sheet

| Goal / Task | Where to Click |
| :--- | :--- |
| **Connect folder or scaffold a Team Root** | Top Header → **`Select Agent Folder`** (or **`⚙️ Setup ▾` → `Auto-Scaffold Team Root Folder...`**) |
| **Open Shared Queue or hand off a row** | Top Header → **`Shared Queue`** • Bottom Dock / Ticket Details → **`📤 Send to Queue`** |
| **Flag a request or filter to flagged items** | Row / Dock / Details → **`🚩`** / **`🚩 Flag`** • Toolbar Switch → **`🚩 Flagged`** |
| **Keep saved request open in editor & switch to editing** | **`⚙️ Setup ▾` → `Request Editor` → `Keep Request Fields on New Save`** |
| **Keep an `>10d` Overdue request open past auto-close** | Bottom Dock / Popup Modal / Ticket Details / Rollover Preview → Check **`🔓 Keep Open`** *(unchecked by default)* |
| **Reverse list order / hide completed or IDs** | Toolbar Switches → **`Newest First`**, **`Hide Completed`**, **`Hide ID`** |
| **Resize or reset Daily Table column widths** | Drag column header right border (`48px–680px`) • Reset in **`⚙️ Setup ▾` → `Reset Table Column Widths`** |
| **Customize theme, palette, accent, or text size** | **`⚙️ Setup ▾` → `Appearance & Display`** (`Color Theme`, `Accent Color`, `Text Size`) |
| **Roll over from yesterday or last month's `.xlsx`** | Top Header → **`Rollover / Sync`** (pick **`Source Tracker Workbook`** for prior-month rollover) |
| **Restore `.xlsx` backup or wiped browser state** | **`⚙️ Setup ▾` → `Workbook Backups & Restore...`** or **`Restore Settings from _State/...`** |
| **Export current filtered table to CSV** | **`🛠️ Tools ▾` → `Export Current View (.csv)`** |
| **Customize columns, dropdowns & copy pills** | **`⚙️ Setup ▾` → `Configure Column Mapping...`** |
| **Adjust form field widths, order, or rows** | Bottom Dock Header → **`🔒 Layout`** (`◀ ▶`, `− +`, `↕− ↕+`, drag borders) |
| **Build Red/Yellow/Green `=FILTER` side lists** | Scratch Toolbar (or Right-Click) → **`Auto-Filter Lists`** |

### Keyboard Shortcuts (Request Editor, Daily Table & Scratch Sheets)

| Shortcut | Action |
| :--- | :--- |
| `Enter` / `Save` *(New Request)* | Saves request (keeps it open and switches to Editing mode for that entry when **`Keep Request Fields on New Save`** is enabled; use `Shift+Enter` for newlines in Notes) |
| `Arrow Keys` / `Tab` / `Shift+Tab` | Move active cell selection across the Scratch Sheet grid |
| `Shift + Arrow Keys` | Expand multi-cell range selection on Scratch Sheets |
| `Ctrl + B` / `Ctrl + I` / `Ctrl + U` | Toggle **Bold**, **Italic**, or **Underline** on selected Scratch Sheet cells |
| `Ctrl + C` then `Enter` | Paste copied Scratch cell/range at destination and clear copy marquee immediately |
| `Ctrl + C` / `Ctrl + X` / `Ctrl + V` | Copy / Cut / Paste Scratch cells (preserving fills, text styles, HTML email tables & shifted formulas) or copy/paste checked Daily Request rows |
| `Drag Corner Square` | Fill cells across rows/columns (auto-increments Dates & Numbers `<= 10` digits; hold **`Ctrl`** to copy without incrementing) |
| `Double-Click Corner Square` | Auto-fill formula or value down alongside adjacent populated columns |
| `F2` or `Double-Click Cell` | Edit inside active Scratch Sheet cell without overwriting existing text |
| `Delete` / `Backspace` | Clear contents of all selected Scratch Sheet cells |
| `Ctrl + Z` / `Ctrl + Y` (or `Ctrl+Shift+Z`) | Undo / Redo cell values, text styles, fill colors, data types & `Data to Columns` splits (up to 50 steps) |
| `Ctrl + S` | Immediately flush and save pending Scratch Sheet edits to `.xlsx` & `_ViewOnly_JSON/` |
| `Escape` | Cancel inline cell edit or close active modal / context menu / popover |
