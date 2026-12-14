# IdeaSmart MAS — Automatic Network Solutions · Maintenance Software Guide

## Overview

This maintenance software is a PowerShell-based GUI application (built on Windows Forms) that manages:

- **Parts Rooms** — local inventory plus same-day parts rooms at other sites
- **Parts Books** — searchable cross-reference across MS handbook volumes
- **Work Tracking** — reactive calls, work orders, PM checklists, weekly eDAC worksheets, and an append-only event log ("Historian")
- **Search** — NSN, OEM/Part Number, and description search across all sources
- **Reporting** — on-demand work-tracking reports exportable as text

The application is driven by a single script, `UI-Script.ps1`, plus a small on-disk data tree (config + CSVs + JSON). An installation wizard is built into the UI and can be re-run from the **Settings** tab at any time.

> **New to the app?** Start with [GETTING-STARTED.md](GETTING-STARTED.md) for a step-by-step first-time walkthrough.

---

> **You are reading the `feature/html-source-backend` branch.**
> This is a **preview** of the next backend: the downloaded handbook HTML is the
> single source of truth, per-figure CSV conversion is gone, and each book gets one
> pre-cross-referenced `BookData.json`. The shipped product remains `main`
> (see that branch's README). Everything below the *Branch internals* section is
> the shared user guide and still applies.

---

## Branch internals — what `UI-v2.ps1` does differently on this branch

Four changes, all behind the same single-script UI:

1. **HTML is the source of truth.** The merge parses each figure page in memory
   (`Get-PmFigureTableRows`) instead of reading a per-figure CSV. `Convert-HtmlFigureToCsv`
   survives only as an optional export/debug helper.
2. **No `SectionNames.txt`.** Section names live in `Config.json` → `Books.<name>.SectionMap`
   (written at download time; the tree parser returns the map directly).
3. **One pre-cross-referenced database per book: `BookData.json`.**
   - `Sections[]` — key, display name, headers, rows (Location/QTY already joined with the parts room)
   - `Figures[]` — figure number → title + section (so the viewer needs no `Volumes-to-URL.csv` lookup)
   - Book view, figure titles and figure stock columns read this file (session-cached);
     section CSVs remain as a fallback and as the Excel-export source.
4. **Figure pages are processed once at download time.** Each downloaded page is
   re-encoded to UTF-8 with BOM, the legacy `charset=iso-8859-1` meta tag is removed,
   and the static view block (zoom bar, clickable drawing numbers, figure links,
   stock-column helpers) is embedded once behind a version marker.

### Pipeline on this branch

```mermaid
flowchart LR
    A["MTSC figure page (HTML)<br/>downloaded once"] --> B["Optimize-PmFigureHtmlFile<br/>UTF-8 + BOM, legacy meta removed,<br/>static view block embedded (marker v4)"]
    B --> C["HTML and CSV Files/Figure x-y.html<br/>(opens directly — no temp copy)"]
    B --> D["Get-PmFigureTableRows<br/>(in-memory parts-table parse)"]
    D --> M["Merge-PartsBookSections"]
    R1["Parts Room/&lt;site&gt;.csv<br/>(+ Same Day CSVs)"] --> M
    M --> S1["CombinedSections/Section N.csv<br/>(fallback + Excel export)"]
    M --> S2["BookData.json<br/>(pre-cross-referenced: sections + figure index)"]
    S2 --> V1["Book view · Search · figure titles · stock columns"]
    S1 --> X1["Excel workbook (.xlsx mirror)"]
```

### `BookData.json` shape

```mermaid
flowchart TD
    DB["&lt;BookDir&gt;\BookData.json"] --> META["Version · Book · GeneratedUtc"]
    DB --> SEC["Sections []"]
    DB --> FIG["Figures []"]
    SEC --> S1["Key: 'Section 2'"]
    SEC --> S2["Name: 'Section 2 - SYSTEM-LEVEL PARTS INFORMATION'"]
    SEC --> S3["Headers: NO. · PART DESCRIPTION · REF. · STOCK NO.<br/>PART NO. · CAGE · Location · QTY"]
    SEC --> S4["Rows: [ values... ] (already joined with stock)"]
    FIG --> F1["No: '4-10'"]
    FIG --> F2["Title: 'Waterfall Front Panel Assembly'"]
    FIG --> F3["Section: 'Section 4'"]
```

### Opening a figure (no rebuild at click time)

```mermaid
flowchart TD
    A["Book grid: click REF. cell"] --> B["Find-PmBookFigureHtml"]
    B --> C{"Page processed?<br/>(marker v4)"}
    C -- "yes" --> D["Load the original HTML directly"]
    C -- "no (legacy page)" --> E["New-PmFigureViewHtml<br/>patched temp copy (fallback)"]
    D --> F["AfterLoad: window.pmApply(items, stock)<br/>row highlight + LOCATION/QTY columns"]
    E --> F
    F --> G["WebBrowser: zoom, drag-to-pan,<br/>clickable numbers, figure-to-figure links"]
```

### Flattened Search tab (this branch)

```mermaid
flowchart TD
    A["NSN · OEM · Description<br/>Book · Section (optional narrowing)"] --> B["Enter / Search"]
    B --> C["Search-Parts"]
    C --> D["Get-PmSearchPartsRoomRows<br/>(cached: local + Same Day)"]
    C --> E["Search-PmBookRows<br/>(cached per-book indexes over BookData.json)"]
    D --> F["Availability (with Show 0-qty parts)"]
    D --> G["Same Day"]
    E --> H["Cross Reference — all books by default"]
    F --> I["Double-click: Where used -><br/>Find-PmPartsFigureUsage -> open figure"]
    H --> J["Double-click: open that figure with NO. highlighted"]
    G --> I
```

### Historian insight (this branch)

```mermaid
flowchart LR
    A["Historian list: right-click<br/>'Open Related Figure(s)'"] --> B["Resolve-PmHistorianContext"]
    B --> C["Part numbers from the event payload<br/>(payload.job.parts ...)"]
    C --> D["Lookup across BookData.json indexes<br/>(book · section · figure · NO · location · qty)"]
    D --> E["One hit: Open-PmBookFigure<br/>Several: picker"]
```

### Wizards and eMARS identity (offline-friendly)

```mermaid
flowchart TD
    A["Settings → eMARS group"] --> B["'Paste my eMARS user & site…'"]
    B --> C["User signs in to eMARS themselves,<br/>pastes the page URL or &lt;param&gt; block"]
    C --> D["Get-PmEmarsIdentityFromText<br/>reads ONLY p_user and p_site"]
    D --> E["Fills the eMARS User / Site boxes<br/>(nothing else is captured)"]
    F["Sites / Parts-Volumes wizards"] --> G["Automatic fetch (intranet)"]
    F --> H["Fallback: paste &lt;select&gt; HTML"]
    H --> I["'Load from file…' imports a saved page"]
    I --> J["New-SitesCsv / New-PartsVolumesCsv"]
```

### Differences from `main`

| Area | `main` (shipped) | `feature/html-source-backend` (preview) |
|---|---|---|
| Figure data source | `Figure x-y.csv` per figure (converted at download) | the figure HTML, parsed in memory at merge time |
| Section names | `SectionNames.txt` in each book folder | `Config.json` → `SectionMap` |
| Book data for viewers | `CombinedSections/Section N.csv` | `BookData.json` (CSV kept as fallback / Excel source) |
| Figure open path | always builds a patched temp copy | loads the processed page directly + `window.pmApply(...)` |
| Figure page contents | original download | UTF-8+BOM, legacy meta removed, static view block embedded (v4) |
| Search cross-reference | only when Book **and** Section are chosen | all books by default; Book/Section narrow it |
| Out-of-stock rows | hidden (`QTY <= 0` skipped in `Search-Parts`) | shown and greyed, with a `Show 0-qty parts` toggle |
| Historian | view details, copy, report | + `Open Related Figure(s)` (part → figure) |
| Speed | re-imports CSVs on every search | session caches for parts room + per-book indexes (~1 s warm) |
| Excel | required for building `.xlsx` | unchanged (still COM; the in-app views never need it) |

### Migrating a `main` installation to this branch

The migrations are additive; you can switch back to `main` at any time.

1. Replace `UI-v2.ps1` with this branch's version.
2. Reprocess figure pages (adds the current view block):
   `Optimize-PmFigureFolder -BookDir <book folder>` for each book — or simply run
   **Rebuild Book Data** in a book viewer, which does it for that book.
3. Generate the databases: book creator/rebuild writes `BookData.json` per book;
   to backfill every book at once, call `Write-PmBookDatabase -BookDir <book> -BookName <name>`
   for each entry in `Config.json → Books`.
4. Nothing else is required — with no `BookData.json` the app falls back to the
   section CSVs, so a partially migrated install still works.

**Rollback:** copy the `main` version of `UI-v2.ps1` back. The extra
`BookData.json` files and the newer figure-page blocks are ignored by that build.

### Compiled C# components (`Add-Type`)

The hot paths are compiled once at startup — no install, .NET Framework only:

| Class | What it does | Why it exists |
|---|---|---|
| `ModernProgressBar` | owner-drawn progress bar control | accent-coloured loading bar |
| `ThemeNative` | `DwmSetWindowAttribute` P/Invoke | dark title bar / scrollbars |
| `PmSearchEngine` | builds `BookIndex.tsv`, loads all per-book indexes on a background thread, searches handbook rows (`Search` / `FindUsage`) | PowerShell index build + scan cost ~25 s per session; C# builds one book in ~7 ms, loads 86k rows in ~0.7 s and searches them in ~20-40 ms |
| `PmRoomEngine` | parses Parts Room + Same Day CSVs, caches match keys, searches the stock rows | PowerShell spent ~22 s on `Add-Member` for 43,684 rows; C# loads them in ~0.7 s and searches in ~10 ms |

```mermaid
flowchart LR
    A["Show-MainForm"] --> B["Start-PmSearchIndexWarm"]
    B --> C["PmSearchEngine.StartWarm<br/>BookIndex.tsv per book"]
    B --> D["PmRoomEngine.StartWarm<br/>Parts Room + Same Day CSVs"]
    C --> E["WaitReady / IsReady"]
    D --> E
    E --> F["Search-Parts: C# scan"]
    E --> G["Where-used: C# scan"]
    C --> H["BookIndex.tsv built by<br/>Write-PmBookDatabase"]
```

Measured on this 18-book install (fresh PowerShell 5.1 process, real data):

| Operation | Before (PowerShell) | After (compiled C#) |
|---|---|---|
| Warm-up of both engines (background) | not applicable | **751 ms** total |
| First search of a session | 22.6-27.6 s | **141 ms** |
| Repeat search | 300-990 ms | **39 ms** |
| Wildcard `3040*` across all books (1,466 rows) | 24.6 s | **1.18 s** |
| Where-used lookup | 22 ms (already indexed) | **22 ms** |
| Build one book's index (`MS-141`, 1,608 rows) | (part of the 25 s session cost) | **7 ms** |

`BookIndex.tsv` is written next to `BookData.json` by `Write-PmBookDatabase`; if it is absent the
PowerShell index path still answers the search correctly (just slower for that session).
#### View and merge accelerators (second pass)

| Class | Job | Before (PowerShell) | After (C#) |
|---|---|---|---|
| `PmCsvFast` + `PmSheetBuilder` | CSV read, CSV→rows, DataTable build for both viewers | 317 ms CSV read (10,921 rows) / 709 ms DataTable build (MS-266) | **16 ms** / **90 ms** |
| `PmHtmlTable` | parts-table parse of figure HTML (merge + converter) | ~59 ms per figure | **~9 ms per figure** |
| `PmBookMerger` | the whole merge: figure parse + NSN/OEM first-match indexes + site-row join/mutation + CSV write | 2.59 s (MS-174, 5 figures) / 3.34 s (MS-243, 25 figures) | **0.22 s** / **0.90 s** |

Verified byte-identical output: the C# merge produced the same section CSVs and the same
updated 21,383-line site CSV as the PowerShell merge on both fixtures. `Merge-PartsBookSections`
now calls the C# merger and falls back to `Merge-PartsBookSectionsLegacy` (the original body) if
anything throws.

`Get-PmBookSectionSheets` reads the section CSVs through `PmSheetBuilder` (MS-266: 684 ms cold /
580 ms warm and 709 ms DataTable build before → **125 ms cold / 13 ms warm**; 90 ms tabs);
`Add-PmSheetTabs` builds DataTables through `PmSheetBuilder.ToDataTable`; `PmCsvReader.ReadFile`
delegates to the C# CSV reader (the PS class remains for callers that reference it).
### Offline install test: the LAN mock server (`PmMockServer`)

> **Test build notice:** this branch's `UI-v2.ps1` defaults every network base to a
> local mock of the USPS hosts (`$script:pmDefaultServerBase = 'http://192.168.1.155:8765'`),
> so a **naked install** on another PC on this LAN can download parts-room pages, book
> lists, handbook trees and figure pages without the USPS intranet. Set the overrides
> below (or `PmServer.production.json`) to go back to the real hosts.

`tools\PmMockServer\server.py` (Python 3, no packages) serves the data already
downloaded on this PC (`PartsMgmt`), reproducing the exact endpoints the app calls:

| Route | Serves | Used by |
|---|---|---|
| `GET /apps/phbk/index.php?msbookno=N&volno=V` | sections list | Parts Book Creator: handbook tree |
| `POST /apps/phbk/content/build_Tree_sections.php` | sections list (fallback path) | " |
| `POST /apps/phbk/ajax/section_figures.php` | figures for one section | " |
| `GET /apps/phbk/content/printfigandtable.php?...` | the real figure HTML page | figure download |
| `GET /pemarsnp/nm_national_stock.stockroom_by_site?p_site_id=ID` | stockroom page (BROCKTON saved HTML; the 3 same-day sites synthesized from their CSVs) | Update Parts Room / Same Day |
| `GET /pemarsnp/nm_national_stock.stockroom_criteria` | sites `<select>` (296) | Settings → Regenerate Sites List |
| `GET /apps/mtsc/index.php` | books `<select>` (96) | Settings → Regenerate Parts Volumes List |

Start it on the hosting PC (this PC):

```powershell
python tools\PmMockServer\server.py --root "<...>\PartsMgmt" --port 8765
# or the launcher next to the script: PmMockServer\start-server.cmd
```

From the test PC open `http://192.168.1.155:8765/` in a browser to confirm
reachability. The hosting PC's firewall must allow TCP 8765 (and/or `python.exe`)
for the active network profile — on a Private network:

```powershell
New-NetFirewallRule -DisplayName "PmMockServer 8765" -Direction Inbound -Protocol TCP -LocalPort 8765 -Action Allow -Profile Private,Domain
```

**Naked-install steps on the test PC** — only `UI-v2.ps1` needs to be copied:

1. Run `UI-v2.ps1` → Installation Setup wizard → choose a data root (a blank CSV
   source folder is fine; the lists are fetched next).
2. Settings → Installation → **Regenerate Sites List** (296 sites) and
   **Regenerate Parts Volumes List** (96 books).
3. Actions → **Update Parts Room** → pick a site (e.g. BROCKTON PDC, MA) → 10,921 rows.
4. Actions → **Add Parts Book** → pick handbooks (e.g. MS-141) → tree + figure pages
   come from the mock, then merge + `BookData.json` are built automatically.
5. Optional: Actions → **Add Same Day Parts Room** (BOSTON PDC / CENTRAL MASS PDC /
   PROVIDENCE PDC are served by the mock).

**Override order** (first match wins): env var `PM_<Name>` (e.g. `PM_MtscBaseUrl`,
`PM_EmarsOrigin`, `PM_SitesListEndpointUrl`, `PM_PartsVolumesEndpointUrl`) →
`PmServer.json` next to the script → `Config.json` top-level key → `WorkTracking.<Name>`
→ built-in default. To switch back to production hosts, copy `PmServer.production.json`
over `PmServer.json` (for an existing config also change `EmarsOrigin` in Settings),
or blank `$script:pmDefaultServerBase` in the script.

Mock limits: only the 18 books and 4 stockroom sites present in the `PartsMgmt`
data folder; no eDAC worksheet pages and no eCBM XML endpoints (work-order / PM
features still need the real intranet).
### Known limitations on this branch

- The **first** search of a session warms the per-book indexes (measured ~24 s on
  an 18-book / 151k-row install, then ~0.97 s per search). A flat TSV index was
  tried and rejected: PS 5.1 tab-splitting was slower than `ConvertFrom-Json`.
- Parts Room / Same Day Parts Room are still CSV-backed; giving them the same
  pre-cross-referenced JSON store is the next step on this branch.
- Everything still runs on base Windows + Office + PowerShell 5.1 — no installs,
  no services, file-based storage only.


## Requirements

- **Windows** with PowerShell (Windows PowerShell 5.1 or PowerShell 7)
- **Microsoft Excel** installed (parts-room workbooks and parts books are built via Excel COM automation)
- **USPS intranet access** for the download features (MTSC / eMARS / eDAC pages)

---

## Initial Setup

### Step 1: First Launch

Right-click `UI-Script.ps1` and choose **Run with PowerShell**.

If no `Config.json` exists yet, the **Installation Setup** wizard opens automatically. It will:

1. Ask for a **Data root** folder (e.g. `C:\Maintenance` or a network share).
2. Optionally ask for a **CSV source folder** containing pre-built `Sites.csv`, `Parsed-Parts-Volumes.csv`, and `Machines.csv`. If left blank, header-only blanks are created and you can fill them in later.
3. Create the following directory tree under the chosen root:

```
<Data Root>/
├── Config.json
├── Dropdown CSVs/
│   ├── Sites.csv
│   ├── Parsed-Parts-Volumes.csv
│   └── Machines.csv
├── Parts Room/
│   ├── <LocalSite>.csv
│   ├── <LocalSite>.xlsx
│   ├── Same Day Parts Room/
│   │   ├── <Site A>.csv
│   │   └── <Site A>.html
│   └── error_log.txt
├── Parts Books/
│   └── <Book Name>/
│       ├── Volumes-to-URL.csv
│       ├── SectionNames.txt
│       ├── HTML and CSV Files/
│       │   ├── Figure <sec>-<fig>.html
│       │   └── Figure <sec>-<fig>.csv
│       ├── CombinedSections/
│       │   └── Section <n>.csv
│       └── <Book Name>.xlsx
├── Work Tracking/
│   ├── Jobs.json
│   ├── Breaks.json
│   ├── Historian.jsonl
│   ├── Weekly Worksheets/
│   │   └── YYYY-MM-DD.json
│   ├── PM Checklists/
│   │   └── <ACRONYM>_<MNO>_<CHECKNO>_<YYYY-MM-DD>.{html,json}
│   └── Reports/
└── Debug Dumps/          (created on demand for failed automatic fetches)
```

Existing files are never overwritten by the wizard.

### Step 2: Required CSV Files (in `Dropdown CSVs/`)

| File | Header | Required? | Purpose |
|---|---|---|---|
| `Sites.csv` | `Site ID,Full Name` | Yes, for parts-room downloads and same-day sites | Site lookup. |
| `Parsed-Parts-Volumes.csv` | `MS Book No,Volume,Full Name` | Yes, for Parts Book Creator | Catalog of MS parts handbook volumes. |
| `Machines.csv` | `Machine Acronym,Machine Number` | Seeded automatically; new machines are appended when jobs are saved | Machine registry. |

Example `Sites.csv`:

```csv
Site ID,Full Name
ABC,Alpha Bravo Center
XYZ,X-Ray Yankee Zone
```

You can regenerate `Sites.csv` and `Parsed-Parts-Volumes.csv` at any time from the **Settings** tab — the app fetches them automatically from the MTSC / eMARS pages and only falls back to a paste dialog if the automatic fetch fails.

> **Note:** Earlier versions of this software used `Actions.csv`, `Causes.csv`, and `Nouns.csv` for a Call Log workflow. Those files are **no longer used** and are not created by the installer. If they exist on disk they are harmless — the script never reads them.

---

## The Interface at a Glance

The main window has five top-level tabs:

1. **Parts Books** — open the local parts room, run the Parts Book Creator, launch any installed book.
2. **Work Tracking** — Job Log, PM Checklist, Weekly Worksheet, and Historian sub-tabs.
3. **Actions** — maintenance and housekeeping commands.
4. **Search** — NSN / OEM / Description search across all parts sources.
5. **Settings** — identity, work-tracking config, work budget, and installation utilities.

---

## Parts Books Tab

### Buttons
- **Open Parts Room** — opens the local parts-room `.xlsx` workbook in Excel.
- **Create Parts Book** — launches the Parts Book Creator (see below).
- **<Book Name>** — one button per installed book; opens its `.xlsx`.

### Creating a Parts Book
1. Click **Create Parts Book**.
2. If `Parsed-Parts-Volumes.csv` is missing or empty, the Parts Volumes wizard runs first — it fetches the handbook dropdown automatically from MTSC and only asks you to paste the `<select>` HTML if that fails.
3. In the book picker, check the volumes you want and click **Process Selected**.
4. For each book, the UI:
   - Automatically fetches the handbook tree (sections + figures) from the phbk viewer. If the automatic fetch fails, it opens the tree page in your browser and asks you to paste the page source (Ctrl+U, Ctrl+A, Ctrl+C).
   - Parses the tree into `Volumes-to-URL.csv` + `SectionNames.txt`.
   - Downloads every figure HTML, converts it to CSV.
   - Merges section CSVs against your local parts room.
   - Builds a workbook with one worksheet per section, hyperlinked to the original figure HTML.
   - Renames worksheets to full section names.

Already-installed books are greyed out in the picker.

---

## Work Tracking Tab

### Job Log

Records reactive calls and work orders against a machine.

- **+ New Reactive Call** and **+ New Work Order** open the Job editor.
- **Refresh** re-reads `Jobs.json`, `Breaks.json`, and the budget panel.
- **Send all ready** pushes every unsent, valid job into the Historian.

Double-click any row to edit or delete it.

**Job editor fields:**
- **Machine ID** — any of `DBCS 49`, `dbcs-49`, `DBCS_0049` normalize to `DBCS 49`. Bare numbers (e.g. `49`) become `MNO 49`.
- **Start** / **End** — 24-hour HH:mm, with **Now** buttons.
- **Hours** — computed live from Start/End.
- **Work Order #** — required if duration > 30 min or any parts are attached.
- **Description** — required under the same rule.
- **Parts Used** — list with **+ Add Part** / **Remove**. Part search supports NSN and Description; quantities are capped at the on-hand Qty.

New machine IDs are automatically registered in `Machines.csv` when a job is saved.

**Bottom panel:**
- **Work Budget (Today)** — shows scheduled non-work time (lunch, wash-up, breaks, startup, paperwork), your work target, hours logged today (from jobs + selected PM tasks), break time, and either the remaining hours or an **OVER BY** warning. If work exceeds the target, a grievance reminder is shown.
- **Breaks & Non-Work Time (Today)** — log paid breaks, lunch, wash-up, etc. Each break has a type, start time, duration, and notes.

### PM Checklist

Manages the PM checklists you pull from eDAC.

- **+ Import PM Checklist** — paste the raw HTML of a checklist popup; it's parsed, archived as `<ACRONYM>_<MNO>_<CHECKNO>_<YYYY-MM-DD>.{html,json}`, and displayed.
- **Scan Archive** — reparses any non-canonical HTML in the archive folder and collapses duplicates.
- **Reload** — re-reads all JSONs from disk.
- **Send Checklist** — pushes the selected date's completed tasks to the Historian as one event per machine.
- **Date picker** / **Today** — filters the machine tabs.
- **Open Archive Folder** — opens the archive directory.

Each machine is a tab. The task grid supports:
- Checkbox to mark a task complete.
- Double-click to open the task editor (mark complete, override estimated time, read the full instruction).
- Row coloring:
  - 🟧 **Orange** — overdue + Power Off
  - 🟩 **Green** — overdue + Power On
  - 🟨 **Yellow** — future due date

Selections persist in a per-checklist `.session.json` sidecar.

### Weekly Worksheet

Works with the eDAC **Weekly Assignment Worksheet**.

- **Fetch from eDAC** — downloads the configured `WorkTracking.eDacUrl` and imports every date section it contains.
- **Paste HTML** — imports from clipboard-style pasted HTML.
- **Sync Actual Times** — applies the D1 rule:
  - Checklist No = `000` and PM data exists → actual hours = sum of selected PM task times.
  - No PM data → actual hours = estimated hours.
  - Otherwise → leave manual entry alone.
- **Send Day** — pushes the current worksheet to the Historian as a single event (rows flagged **AUDIT** are noted but not counted in the summary).
- **Reload** / **Today** — reloads the JSON for the selected date.
- **Date picker** — switches to a different day's worksheet.

Double-click a row to override its actual hours or clear an auto value. Flagged rows are highlighted yellow. Rows auto-filled by sync show a ⚡ indicator.

**How jobs and the worksheet stay in sync:** rows created from your job log are flagged internally (`AutoRow`). When you edit or delete a work order and then Sync, the stale worksheet row is pruned and rebuilt from the job log — no duplicates. Manual overrides on a row are respected and left alone.

### Historian

Read-only viewer for the append-only `Historian.jsonl` event log.

- **Filters** — Kind (`reactive`, `workorder`, `pm.checklist`, `worksheet`), Machine, and free-text search across summary and detail.
- **Refresh** — re-reads and re-filters.
- **Open Historian File** — opens the JSONL in your default editor.
- **Debug Dump** — writes a diagnostic snapshot to the console for troubleshooting.
- **Generate Report** — see below.
- **Clear Filters** — resets to All / (any) / empty.

Double-click a row for a full detail view including the raw event payload.

**Generate Report** produces a monospaced text report covering any selected subset of:
- **[1] Jobs** — reactive calls and work orders with totals.
- **[2] PM Checklists** — per-machine checklist, task count, hours.
- **[3] Weekly Worksheets** — row counts, estimated vs. actual with diffs.
- **[4] Work Budget Roll-up** — per-day job + PM hours against your target, plus break time logged.

Reports can be copied to the clipboard or saved under `Work Tracking/Reports/`.

---

## Actions Tab

### Maintenance
| Action | Behavior |
|---|---|
| **Update Files** | Master refresh — same-day sites, local parts room, then parts books. |
| **Update Parts Books** | Refreshes Qty and Location in every section CSV and worksheet. |
| **Update Parts Room** | Downloads the local site's stockroom HTML and merges with the existing CSV (preserves book-reference columns, marks missing parts as "Not in current inventory"). |

### Parts
| Action | Behavior |
|---|---|
| **Take a Part Out** | *(not yet implemented)* |
| **Search for a Part** | Switches to the Search tab. |
| **Request a Part to be Ordered** | *(not yet implemented)* |

### Work Management
| Action | Behavior |
|---|---|
| **Request a Work Order** | *(not yet implemented)* |
| **Make an MTSC Ticket** | Opens the MTSC ticket login page. |
| **Search Knowledge Base** | Opens a small dialog; submits the query to ServiceNow KB search. |

### Parts Book / Parts Room Registry
| Action | Behavior |
|---|---|
| **Add Parts Book** | Adds a volume from `Parsed-Parts-Volumes.csv` to the config and creates its folder. |
| **Remove Parts Book** | Removes a book from the config (files on disk are preserved). |
| **Add Same Day Parts Room** | Pick sites from `Sites.csv`; the app downloads their stockroom HTML and creates CSVs. |
| **Remove Same Day Parts Room** | Removes sites from the config (cached CSVs are preserved). |
| **Add 1-Day / 2-Day Parts Room** | *(future)* |

> The **Actions** tab is a UI feature. It is unrelated to the legacy `Actions.csv` file, which is no longer used.

---

## Search Tab

Searches the local parts room, all same-day parts rooms, and every installed book's combined sections.

### Inputs
- **NSN** — digits plus `*` wildcard. Non-digits are stripped, so `1234-56-78` and `12345678` behave the same. `1234*` finds all NSNs starting with `1234`.
- **OEM** — alphanumerics plus `*`. Punctuation is stripped and case is ignored.
- **Description** — space-separated tokens; every token must be present.

### Result Panels
1. **Availability** — Local parts room.
2. **Same Day Parts Availability** — One row per matching part per site, with `Site Name`.
3. **Cross Reference** — Combined section rows from every book.

### Bottom Buttons
- **Open Figures** — opens the HTML figure for each checked cross-reference row.
- **Take Part(s) Out** — enabled when any Availability / Same Day row is checked.

---

## Settings Tab

### Identity
- **Technician Name** — stamped on every Historian event as `capturedBy`.
- **Supervisor Email** — informational.

### Work Tracking
- **eDAC Worksheet URL** — used by **Fetch from eDAC**.
- **Reactive → WO threshold (min)** — currently informational; default 15.

### Work Budget
- Day Length (hours)
- Lunch (min, 0 to skip)
- Wash-up at Lunch (min)
- Startup (min)
- Paid Break 1 / 2 (min)
- Wash-up End-of-Day (min)
- Paperwork (min)
- Work Target (hours)

Zero-valued items are skipped in the budget roll-up.

### Installation
- **Run Installation Wizard** — reopens the setup dialog. Safe to run again; existing data is preserved.
- **Open Root Folder** / **Open Scripts Folder** — shortcuts.
- **Regenerate Parts Volumes List** — re-runs the parts-volumes wizard (automatic fetch first).
- **Convert Figure HTML → CSV** — batch-converts a folder of `Figure <sec>-<fig>.html` files into CSVs.
- **Regenerate Sites List** — re-runs the sites wizard (automatic fetch first).

Buttons at the bottom of the tab:
- **Save Settings** — writes `Config.json`.
- **Reload from File** — discards unsaved edits and re-reads `Config.json`.

---

## Automatic Fetching

The download features try the network first and only ask you to paste anything if the automatic route fails.

| Feature | How it fetches |
|---|---|
| **Sites list** | GETs the eMARS stockroom criteria page and parses the site `<select>` (tolerates the page's unclosed `<option>` tags). |
| **Parts volumes list** | GETs the MTSC shell, then the parts-search content page (`contents/partsSearch_information.php`, fallback `msbook_information.php`), and parses the handbook dropdown (placeholder "All MS Handbooks" row is filtered out). |
| **Parts book tree** | GETs `phbk/index.php?msbookno=N&volno=V`, then POSTs `content/build_Tree_sections.php` (sections) and `ajax/section_figures.php` (figures per section), and builds the same `Volumes-to-URL.csv` / `SectionNames.txt` the paste flow used to produce. Figure pages come from `content/printfigandtable.php`. |

**Failure behavior:** any automatic step that fails logs the reason to `UI.log`, saves the offending HTML to `<Data Root>/Debug Dumps/` where applicable, and falls back to the original paste dialogs — so a page change upstream never blocks you.

---

## Machine ID Convention

Machine IDs are canonicalized everywhere:

| Input | Stored as |
|---|---|
| `DBCS 49` | `DBCS 49` |
| `dbcs-49` | `DBCS 49` |
| `DBCS_0049` | `DBCS 49` |
| `49` | `MNO 49` |

The same number with different acronyms is allowed (`ASD 47` and `DBCS 47` can coexist). Saving a new `ACRONYM N` combination adds it to `Machines.csv`.

---

## Historian Format

`Historian.jsonl` is newline-delimited JSON. Every event includes:

- `id` — GUID
- `source` — `work_tracking`
- `kind` — `reactive`, `workorder`, `pm.checklist`, or `worksheet`
- `machineId`
- `eventTime` — ISO 8601
- `summary` — one-line description
- `detail` — multi-line detail block
- `payload` — structured data (the job, the checklist, or the worksheet)
- `capturedAt`, `capturedBy`

The file is **append-only**. Once an event is written it cannot be removed from the UI.

---

## Known Behaviors & Limitations

### Data Refresh
Several lists hold data in memory and are only re-read when you click **Refresh** or change the date filter. If you edit `Jobs.json`, `Breaks.json`, or add new PM checklists on disk outside the app, use **Refresh** (or **Reload** on the PM Checklist sub-tab).

### Excel via COM
Updating parts-room workbooks and creating parts books uses Excel COM automation. Excel must be installed on the machine running the UI. Very large parts rooms can take a while — the progress bar updates as cells are written.

### Historian is Append-Only
There is no built-in way to delete or edit an event once it has been pushed. If you send a job and then realize it was wrong, edit the job and re-send; both events will remain in the log.

### Parts on Jobs
Parts attached to a job are stored inside `Jobs.json` with the job itself. They are **not** removed from the parts-room CSV when you click **Take Part(s) Out** — that action is currently a stub.

### Automatic Fetch Depends on the Source Pages
The MTSC / eMARS / phbk pages are USPS intranet pages whose structure can change. Every automatic fetch is defensive (tolerant parsing, multiple candidate endpoints) and falls back to the paste workflows, which always work because they use whatever your browser shows you.

### Actions Not Yet Implemented
The following buttons display an informational dialog and do nothing else:

- **Take a Part Out**
- **Request a Part to be Ordered**
- **Request a Work Order**
- **Add 1-Day Parts Room**
- **Add 2-Day Parts Room**

---

## Best Practices

1. **Back up `Historian.jsonl` and `Jobs.json` regularly** — they hold the only durable record of work tracking.
2. **Run Update Files at least once a day** to keep availability fresh. It updates same-day rooms, local parts room, and parts books in one pass.
3. **Assign work order numbers promptly.** The job editor enforces this on save (>30 min or any parts attached), but it cannot retroactively flag jobs created outside the UI.
4. **Use the Historian report** rather than screen-scraping the list when you need something to hand to a supervisor. Reports are self-contained text.
5. **Keep `Machines.csv` curated.** New entries are appended automatically; if you see a bad acronym, edit the file directly (with the app closed).
6. **Don't edit `Config.json` by hand** unless you know the schema. Use **Settings** → **Save Settings** where possible.
7. **Verify search results** by spot-checking against `Parts Room/<LocalSite>.csv` when a query returns unexpectedly few or many rows.

---

## Troubleshooting

- **App won't start / no tabs appear** — confirm `Config.json` exists. If not, the installation wizard should have launched. If it didn't, run `UI-Script.ps1` from an elevated PowerShell prompt and watch the console.
- **PowerShell refuses to run the script** — set the execution policy for the current user:

  ```powershell
  Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
  ```

- **An automatic fetch failed and asked me to paste** — check `UI.log` for the `Invoke-PmHttpGet/Post` and `auto-fetch failed` lines, and look in `<Data Root>/Debug Dumps/` for the saved page. The paste fallback is a fully working path, so finish the task manually and keep the log + dump for diagnostics.
- **Duplicate work orders after editing** — fixed in the current build: worksheet rows created from the job log are flagged and pruned/rebuilt on Sync. If you still see duplicates from an older data file, click **Sync** on the Weekly Worksheet once to prune the stale rows, then delete any leftover phantom jobs in the Job Log (double-click → Delete).
- **"No CSV files found in …"** — the local parts room CSV is missing. Run **Actions → Update Parts Room** and pick a site, or drop a CSV into `Parts Room/`.
- **"Multiple CSV files found in …"** — the Search tab expects exactly one `.csv` (plus the `.xlsx`) at the root of `Parts Room/`. Move extras into `Same Day Parts Room/`.
- **Excel operations hang** — close any open workbooks with the same name, and end leftover `EXCEL.EXE` processes from Task Manager. The app releases COM objects after each operation.
- **Historian shows fewer events than expected** — filters persist until cleared. Click **Clear Filters** or run **Debug Dump** to see the raw event count.
- **A PM checklist is not appearing** — click **Scan Archive**. Canonical files (`ACRONYM_MNO_CHECKNO_YYYY-MM-DD.json`) require a matching `.json`; raw HTML files are parsed on scan.
- **Check the log first** — `UI.log` in the script directory records every action, warning, and error.

---

## Related Documents

- [GETTING-STARTED.md](GETTING-STARTED.md) — first-time setup, step by step.
- [TESTING-CHECKLIST.md](TESTING-CHECKLIST.md) — regression checklist for the download and sync features.