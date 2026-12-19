# IdeaSmart MAS — Automatic Network Solutions · Maintenance Software Guide

## Overview

This maintenance software is a PowerShell-based GUI application (built on Windows Forms) that manages:

- **Parts Rooms** — local inventory plus same-day parts rooms at other sites
- **Parts Books** — searchable cross-reference across MS handbook volumes
- **Work Tracking** — reactive calls, work orders, PM checklists, weekly eDAC worksheets, and an append-only event log ("Historian")
- **Search** — NSN, OEM/Part Number, and description search across all sources
- **Reporting** — on-demand work-tracking reports exportable as text, plus a printable daily paper template

The application is driven by a single script, `UI-Script.ps1`, plus a small on-disk data tree (config + CSVs + JSON). An installation wizard is built into the UI and can be re-run from the **Settings** tab at any time.

> **New to the app?** Start with [GETTING-STARTED.md](GETTING-STARTED.md) for a step-by-step first-time walkthrough.

---

> **You are reading the `feature/html-source-backend` branch.**
> This is a **preview** of the next backend: the downloaded handbook HTML is the
> single source of truth, per-figure CSV conversion is gone, the merged section CSVs
> are the only stored book data (the per-book database and search index are derived
> from them on demand), and network defaults are the production USPS endpoints.
> The shipped product remains `main` (see that branch's README). Everything below
> the *Branch internals* section is the shared user guide and still applies.

---

## Branch internals — what `UI-v2.ps1` does differently on this branch

Five changes, all behind the same single-script UI:

1. **HTML is the source of truth.** The merge parses each figure page in memory
   (`Get-PmFigureTableRows`) instead of reading a per-figure CSV. `Convert-HtmlFigureToCsv`
   survives only as an optional export/debug helper.
2. **No `SectionNames.txt`.** Section names live in `Config.json` → `Books.<name>.SectionMap`
   (written at download time; the tree parser returns the map directly).
3. **Derived per-book database — no stored `BookData.json`.**
   - `Get-PmBookDatabase` builds `Sections[]` (key, display name, headers, rows with
     Location/QTY already joined) from `CombinedSections\Section N.csv` and `Figures[]`
     (number → title + section) from `Volumes-to-URL.csv`; it is session-cached by
     file mtime and never written to disk.
   - Book view, figure titles and figure stock columns use it; the merged CSVs are the
     single source of truth (and the Excel-export source).
   - `BookIndex.tsv` (search) is the only derived file kept, rebuilt by
     `Update-PmBookSearchIndex` on book creation / Update Parts Books.
4. **Figure pages are processed once at download time.** Each downloaded page is
   re-encoded to UTF-8 with BOM, the legacy `charset=iso-8859-1` meta tag is removed,
   and the static view block (zoom bar, clickable drawing numbers, figure links,
   stock-column helpers) is embedded once behind a version marker.
5. **C# data pipeline with atomic writes.** Stockroom HTML parsing/merging, downloads,
   figure-page processing and the data writers run through compiled helpers
   (`PmStockroom`, `PmHttp`, `PmFigureHtml`, `PmAtomic`); every data file is written to
   a temp file in the same folder and swapped in, so no reader ever sees a half-written
   Config, CSV, index or figure page.

**Also added on this branch:** **Actions → Create Paper Template** builds a printable daily field form from the worksheet work orders and PM checklists (with eMARS task selection and optional task steps, plus blank reactive-call and new-work-order rows). See *Paper Template* under the Actions Tab below.

### Pipeline on this branch

```mermaid
flowchart LR
    A["MTSC figure page (HTML)<br/>downloaded once"] --> B["Optimize-PmFigureHtmlFile<br/>UTF-8 + BOM, legacy meta removed,<br/>static view block embedded (marker v4)"]
    B --> C["HTML and CSV Files/Figure x-y.html<br/>(opens directly — no temp copy)"]
    B --> D["Get-PmFigureTableRows<br/>(in-memory parts-table parse)"]
    D --> M["Merge-PartsBookSections"]
    R1["Parts Room/&lt;site&gt;.csv<br/>(+ Same Day CSVs)"] --> M
    M --> S1["CombinedSections/Section N.csv<br/>(single source of truth)"]
    S1 --> S2["Derived in memory<br/>Get-PmBookDatabase · BookIndex.tsv"]
    S2 --> V1["Book view · Search · figure titles · stock columns"]
    S1 --> X1["Excel workbook (.xlsx mirror)"]
```

### Derived per-book database (no `BookData.json` file)

```mermaid
flowchart TD
    CS["CombinedSections/Section N.csv"] --> SEC["Sections[]<br/>Key: 'Section 2' · Name from Config SectionMap<br/>Headers: NO. · PART DESCRIPTION · REF. · STOCK NO. · PART NO. · CAGE · Location · QTY<br/>Rows: [ values... ] (already joined with stock)"]
    VU["Volumes-to-URL.csv"] --> FIG["Figures[]<br/>No: '4-10' → Title · Section"]
    SEC --> DB["Get-PmBookDatabase<br/>(session-cached, derived on demand)"]
    FIG --> DB
```

The merged CSVs are the single source of truth: the database is rebuilt in memory
(mtime-keyed session cache) and never stored. Legacy `BookData.json` files are ignored
and removed when a book is re-indexed.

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
    C --> E["Search-PmBookRows<br/>(C# engine over BookIndex.tsv)"]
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
    C --> D["Lookup across the derived book indexes<br/>(book · section · figure · NO · location · qty)"]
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
| Book data for viewers | `CombinedSections/Section N.csv` | same CSVs (single source) + in-memory derived database |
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
3. Re-index for search (the book creator and **Update Parts Books** do this
   automatically): `Update-PmBookSearchIndex -BookDir <book> -BookName <name>` for
   each entry in `Config.json → Books`. Legacy `BookData.json` files are ignored and
   removed when a book is re-indexed.
4. Nothing else is required — with no `BookIndex.tsv` the PowerShell fallback builds
   the search rows from the section CSVs, so a partially migrated install still works.

**Rollback:** copy the `main` version of `UI-v2.ps1` back. The branch's extra files
(`BookIndex.tsv`, processed figure pages, `CombinedSections`) are ignored by that build.

### Compiled C# components (`Add-Type`)

The hot paths are compiled once at startup — no install, .NET Framework only:

| Class | What it does | Why it exists |
|---|---|---|
| `ModernProgressBar` | owner-drawn progress bar control | accent-coloured loading bar |
| `ThemeNative` | `DwmSetWindowAttribute` P/Invoke | dark title bar / scrollbars |
| `PmSearchEngine` | builds `BookIndex.tsv`, loads all per-book indexes on a background thread, searches handbook rows (`Search` / `FindUsage`) | PowerShell index build + scan cost ~25 s per session; C# builds one book in ~7 ms, loads 86k rows in ~0.7 s and searches them in ~20-40 ms |
| `PmRoomEngine` | parses Parts Room + Same Day CSVs, caches match keys, searches the stock rows | PowerShell spent ~22 s on `Add-Member` for 43,684 rows; C# loads them in ~0.7 s and searches in ~10 ms |
| `PmStockroom` | eMARS stockroom HTML → rows + CSV merge (same rules as the PS parsers) | 10,921 rows: 5.9 s → **0.36 s** (laptop 26 s → 0.77 s); full site update 30 s → **0.52 s** |
| `PmHttp` | fast GET (`GetBytes` / `GetString`, `HttpWebRequest`) | stockroom page 2.6 s → **50 ms**; figure pages ~1 s → **~70 ms** |
| `PmFigureHtml` | build-time figure-page processing (`Optimize-PmFigureHtmlFile`) | same bytes as the PS optimizer, lower overhead |
| `PmAtomic` | temp-file + replace writes for every data writer | no half-written Config / CSV / index / HTML |
| `PmHtmlDoc` | built-in tolerant HTML parser/DOM (replaces the MSHTML `HTMLFile` COM document) | eDAC weekly worksheets, PM checklists and handbook-tree parsing work on managed PCs that block MSHTML — there the COM object is created but its first DOM call throws `NotSupportedException: Unspecified error` |

```mermaid
flowchart LR
    A["Show-MainForm"] --> B["Start-PmSearchIndexWarm"]
    B --> C["PmSearchEngine.StartWarm<br/>BookIndex.tsv per book"]
    B --> D["PmRoomEngine.StartWarm<br/>Parts Room + Same Day CSVs"]
    C --> E["WaitReady / IsReady"]
    D --> E
    E --> F["Search-Parts: C# scan"]
    E --> G["Where-used: C# scan"]
    C --> H["BookIndex.tsv built by<br/>Update-PmBookSearchIndex"]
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

**Search with many results (fourth pass)** — the examples below are on this 18-book install
(86,632 index rows + 43,684 parts-room rows), measured after the warm-up fix:

| Operation | Before | After |
|---|---|---|
| First search in a session (`3*9`, 17,910 results — engines not warmed yet) | **50.3 s** (PS fallback: `Import-Csv` + `Add-Member` over 40k room rows ≈ 43 s) | **3.6 s** (engines start/wait on demand) |
| Warm `Search-Parts` for `3*9` (17,910 results) | 3.5-4.2 s (Add-Member ×3 over 2,000 cross rows ≈ 2 s) | **1.8 s** |
| Click → results shown in the three Search grids | **10.4 s** (6.9 s building 8,000 ListView rows in PowerShell) | **2.9 s** (`PmListViewFiller`, ~10 ms/3,000 rows) |

What changed: `Search-Parts` / `Search-PmBookRows` / `Find-PmPartsFigureUsage` now start (and
wait up to 20 s for) the compiled engines when the startup warm-up hasn't finished, instead of
falling back to the PowerShell loaders; `Start-PmSearchIndexWarm` also builds `BookIndex.tsv`
for any searchable book that is missing one; cross-ref rows carry `Kind`/`InStock`/`Source`
from one conversion (no per-row `Add-Member`); and the three Search grids are filled by the
compiled `PmListViewFiller`. Result counts and ListView contents are unchanged.
The Search status line shows `C# index (N rows)` when the compiled engines answered, or
`PS fallback (index warming)` when the fallback was used.
`BookIndex.tsv` is written by `Update-PmBookSearchIndex` (Parts Book Creator and Update
Parts Books); if it is absent the PowerShell index path still answers the search
correctly (just slower for that session).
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

#### Storage, install speed and atomic writes (third pass)

| Change | Before | After |
|---|---|---|
| Stockroom HTML parse (10,921 rows) | 5.9 s (laptop ~26 s) | **0.36 s** (laptop 0.77 s) — byte-identical values |
| `Update-SinglePartsRoomFromUrl` (download → parse → merge → write) | 30 s (laptop 31.8 s) | **0.52 s** (laptop 1.43 s) — CSV byte-identical to the PS path |
| Stockroom page download | 2.64 s | **50 ms** |
| Two figure pages (download + process) | ~2 s | **0.14 s** (laptop 0.46 s) |
| Installation wizard, parts-room step | 32.9 s | **2.1 s** |
| `BookData.json` on disk | 10.66 MB / 18 books | **0 MB** — derived in memory (`Get-PmBookDatabase`) |

- `BookData.json` is no longer written; `CombinedSections\Section N.csv` + `Volumes-to-URL.csv`
  are the single source. The derived database is content-identical to the old file
  (verified: 0 row / name / header / figure differences on MS-141 and MS-174).
- All data writes are atomic (temp file in the same folder → `File.Replace`/move, with
  retries): `Config.json`, parts-room CSVs, `CombinedSections` CSVs, `BookIndex.tsv`,
  section CSVs written by Update Parts Books, figure/stockroom HTML, optimized pages.
- `Update-PartsRoom` and `Add Same Day Parts Room` now share the C# stockroom engine
  (`Update-SinglePartsRoomFromUrl`); the old PowerShell parsers/mergers remain as
  offline fallbacks (`...Legacy`) and as the byte-parity reference.

### Offline install test: the LAN mock server (`PmMockServer`) — optional

> **Defaults are the production USPS hosts** (eMARS `http://emarssu3.eng.usps.gov`,
> MTSC `https://www1.mtsc.usps.gov/apps/phbk`), so the branch runs against the real
> intranet with no configuration. The mock server below reproduces the same endpoints
> from data already downloaded on a PC, for testing with no intranet access. To use it,
> point `PmServer.json` next to the script at the mock server (or set the `PM_*`
> environment variables):
>
> ```json
> {
>   "MtscBaseUrl": "http://192.168.1.155:8765/apps/phbk",
>   "EmarsOrigin": "http://192.168.1.155:8765",
>   "SitesListEndpointUrl": "http://192.168.1.155:8765/pemarsnp/nm_national_stock.stockroom_criteria",
>   "PartsVolumesEndpointUrl": "http://192.168.1.155:8765/apps/mtsc/index.php"
> }
> ```
>
> `PmServer.production.json` is the production set, to restore `PmServer.json` afterwards.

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

1. Run `UI-v2.ps1` → Installation Setup wizard → choose a data root. The **Facility
   (opt)** dropdown loads the live site list (296); pick your site and **Create /
   Verify** builds the parts room (10,921 rows for BROCKTON), caches `Sites.csv` and the
   96-book catalog. Leave it blank to do this later from Actions → **Update Parts
   Room**, which uses the same live-listed site picker and remembers the choice.
2. Actions → **Add Parts Book** → pick handbooks (e.g. MS-141) → tree + figure pages
   come from the server, then merge + `BookIndex.tsv` are built automatically.
3. Optional: Actions → **Add Same Day Parts Room** (BOSTON PDC / CENTRAL MASS PDC /
   PROVIDENCE PDC are served by the mock).

**Override order** (first match wins): env var `PM_<Name>` (e.g. `PM_MtscBaseUrl`,
`PM_EmarsOrigin`, `PM_SitesListEndpointUrl`, `PM_PartsVolumesEndpointUrl`) →
`PmServer.json` next to the script → `Config.json` top-level key → `WorkTracking.<Name>`
→ built-in default (production hosts). For a mock test, point `PmServer.json` at the LAN
server as shown above; for an existing config also set the eMARS origin in Settings
(it is stored in `WorkTracking.EmarsOrigin`).

Mock limits: only the 18 books and 4 stockroom sites present in the `PartsMgmt`
data folder; no eDAC worksheet pages and no eCBM XML endpoints (work-order / PM
features still need the real intranet).
### Known limitations on this branch

- Storage is plain files under the data root (CSV/JSON, with C# fast paths and atomic
  writes); there is no database engine.
- The first search of a session warms `BookIndex.tsv` in the background (C#: all 18
  books in ~0.7 s); until it is ready the PowerShell fallback answers from the CSVs.
- The LAN mock server only serves the 18 books / 4 stockroom sites present in its
  `PartsMgmt` folder; eDAC worksheets and eCBM XML endpoints still need the real intranet.
- Everything still runs on base Windows + Office + PowerShell 5.1 — no installs,
  no services, file-based storage only.


## Requirements

- **Windows** with Windows PowerShell 5.1 (recommended — the script is built and tested on 5.1; see *How to launch* below)
- **Microsoft Excel** installed (parts-room workbooks and parts books are built via Excel COM automation)
- **USPS intranet access** for the download features (MTSC / eMARS / eDAC pages)

---

## Initial Setup

### Step 1: First Launch

**How to launch (recommended)** — run it with `-File`:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\path\to\UI-v2.ps1"
```

A shortcut or `.cmd` with that command works well.  (Right-click → **Run with PowerShell** does the same thing on most machines; on this branch the script is `UI-v2.ps1`, not `UI-Script.ps1`.)

Typing `.\UI-v2.ps1` at a PowerShell prompt (or `& "…\UI-v2.ps1"`, interactive launch) also works now: at startup the script exports its helper functions to the global scope (logged as `Function scope: hoisted N script function(s) to global …`), because `.GetNewClosure()` closures only resolve script-scope functions by name when the script is run with `-File` or dot-sourced.  Without that hoist, interactive launch produced "The term 'Get-JobById' / 'Write-Log' / 'Add-PmGridCopyMenu' is not recognized" inside timer, context-menu and viewer closures.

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
│   ├── PM Default Tasks.json     per-MMO "Set default tasks" selections
│   ├── Paper Templates/
│   │   └── Paper-Template-<YYYY-MM-DD>-<HHMMSS>.html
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
- **Set default tasks for <MMO No>** — opens a picker for the selected machine tab's tasks and saves the tasks you normally do for that **MMO No** (e.g. `MMO-047-26`) in `Work Tracking/PM Default Tasks.json`. Defaults are keyed by MMO No, so several people/routes on the same machine keep separate sets. A default task is **preticked on the PM Checklist tab** and **pre-checked on the paper template** whenever it is present in that MMO's checklist (same item number + task name) **and due that day** (overdue/blank/other-day tasks are not auto-ticked). Explicit PM-tab entries — a tick or an untick — always win over defaults; tasks you have not touched follow the defaults. Saving the dialog reloads the PM tab so the pretick updates; save with nothing checked to clear an MMO's defaults.
- **Send Checklist** — pushes the selected date's completed tasks to the Historian as one event per machine.
- **Date picker** / **Today** — filters the machine tabs.
- **Open Archive Folder** — opens the archive directory.

Each machine is a tab. The task grid supports:
- Checkbox to mark a task complete / include it on the day's paper template (MMO default tasks are preticked; see above).
- Double-click to open the task editor (mark complete, override estimated time, read the full instruction).
- **Overdue highlighting**: the **Due** column shows `OVERDUE` in bold red for tasks due before today (or `TODAY` in bold blue for tasks due today), and the totals line turns red with an `N overdue` count (overdue tasks not yet ticked). Row shading:
  - 🟧 **Orange** — overdue (due before today) + Power Off
  - 🟩 **Green** — overdue (due before today) + Power On
  - 🟦 **Light blue** — due today
  - 🟨 **Yellow** — future due date

Selections persist in a per-checklist `.session.json` sidecar.

Each archive also records the checklist's **MMO No** (`MMO-047-26`) from the popup header / eMARS machine description (archived HTML is scanned on load for pasted checklists; older API-fetched archives that predate this are resolved from eMARS when you click **Set default tasks for <MMO No>** — offline, the button falls back to the machine name). Tasks fetched from eMARS also record their eMARS status (`Status`: `pending` / `done`) in the archive JSON; the paper template now defaults from your PM-tab state or the MMO's saved default tasks, not from eMARS pending status.

Task **components and instruction text** fetched from eMARS now decode HTML entities (`VACUUM&#47;CLEAN` → `VACUUM/CLEAN`). The eMARS XML API double-escapes them, which is why older eMARS-fetched checklists (not ones pasted from the popup) showed `&#47;` and similar artifacts in component names. Existing archives are healed automatically the first time `Load-PmMachines` reads them (the JSON and our canonical HTML are rewritten; raw eMARS popup HTML is left alone because browsers decode entities themselves) — look for `Load-PmMachines: repaired HTML entities in <file>` in `UI.log`. Semicolons in eMARS instruction text (e.g. `Generate; print; or view…`) are how eMARS stores the text — the raw popup HTML has them too — so they are not a parsing artifact.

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
| **Create Paper Template** | Builds a printable daily field form from the worksheet work orders + PM checklists (see *Paper Template* below). |

### Parts Book / Parts Room Registry
| Action | Behavior |
|---|---|
| **Add Parts Book** | Adds a volume from `Parsed-Parts-Volumes.csv` to the config and creates its folder. |
| **Remove Parts Book** | Removes a book from the config (files on disk are preserved). |
| **Add Same Day Parts Room** | Pick sites from `Sites.csv`; the app downloads their stockroom HTML and creates CSVs. |
| **Remove Same Day Parts Room** | Removes sites from the config (cached CSVs are preserved). |
| **Add 1-Day / 2-Day Parts Room** | *(future)* |

> The **Actions** tab is a UI feature. It is unrelated to the legacy `Actions.csv` file, which is no longer used.

### Paper Template

**Create Paper Template** builds a printable HTML form for a day and opens it in your default browser — use **Print / Save as PDF** (or Ctrl+P), fill it in by hand, then enter the items in the app when you are back at your desk. It is meant for days when there is no time to track every little thing in the app.

The dialog:
- **Date** — defaults to the PM Checklist sub-tab's date (then the worksheet date, then today). Changing it reloads the PMs and work orders for that day.
- **PM / task list** — one checked row per PM, with its checklist tasks indented underneath. It starts out matching the PM Checklist tab: **explicit ticks/untick there win**, and untouched **MMO default tasks** (set with **Set default tasks for <MMO No>** in the PM panel) that are present in the checklist and due that day are checked; if there are none, nothing is checked — pick the ones you intend to do here. Check or uncheck PMs (a parent toggles all its tasks; checking a task while its PM is unchecked re-checks that PM without changing the other tasks). **Check All Tasks** / **Clear All Tasks** toggle the whole list.
- **Include PM task steps (instructions)** — ticked by default; prints each selected task's instruction text under the task. Uncheck for a compact check-off list.
- **Breaks to show** — default = the number of entries in your configured break schedule (**7** with the default Work Budget: Startup, Paid Break 1, Lunch, Wash-up (lunch), Paid Break 2, Wash-up (end), Paperwork; falls back to 4 when none are configured), 0-20. The first rows print the configured break names plus their default minutes; extra rows are blank.
- **Reactive call rows** / **New work-order rows** — default **7** each (0-20).

What the printed form contains:
- **Header** — date, site, technician, printed timestamp. The site is resolved from your saved eMARS site/subsite ID against the parsed site list (e.g. site `345` → `PITTSBURGH PDC, PA, 15290-9710`; falls back to the archive's site name).
1. **PM Checklists** — deduplicated PM rows from the worksheet (`RowType` A/B checklist work orders + `PM` placeholders) and archived PM machines for the date. Each PM shows its **Checklist No. with frequency** (e.g. `Checklist No. 37860213 (Freq D)`), Reg-WO, the worksheet assignment **Due** date (e.g. `Due 9/25/2026`), checklist date, estimate, task/selection counts, and an `N overdue` count when any task is past due.
   - Selected tasks print as tables (`Done` box, item, component, **Due**, Est, Actual, Notes), grouped by **Power Off / Power On**. Task estimates print in minutes under an hour and `h + min` over an hour (e.g. `16 min`, `1 h 10 min`); PM totals print decimal hours plus the `h + min` conversion (`6.4 h (6 h 24 min)`), or minutes only when under an hour (`30 min`).
   - **Due dates**: each task shows its due date (`M/d/yyyy`). Tasks due before the template day get a red bold **OVERDUE** marker and a light-red row; tasks due that day print normally.
   - PMs with no tasks selected (including PMs with no checklist yet) simply print blank task rows for handwriting.
2. **Work Orders** — every `RowType` W row: WO #, equipment, description (plus PM description and priority), a dedicated **Due** column (date; red bold **OVERDUE** + light-red row when past due), estimated hours (same hours/minutes conversion), and blank actual-hours / notes columns. The stray trailing backtick eDAC appends to priority/frequency codes is stripped; Route is not printed.
3. **Reactive Calls** — numbered blank rows (time, equipment, problem/work performed, WO #, hrs, notes/parts).
4. **New Work Orders to be Created** — numbered blank rows (equipment, description/problem found, priority, est. hours, notes/parts).
5. **Breaks / Non-Work Time** — numbered rows (count = *Breaks to show*) showing the configured break names and default minutes, with blank Start / End / Min / Notes columns. Set *Breaks to show* to 0 to omit the section.
6. **Notes** — a ruled blank box, plus a footer with PM / task / work-order / row counts and print timestamp.

Files are saved under `Work Tracking/Paper Templates/` (override with `WorkTracking.PaperTemplatesDirectory` in `Config.json`); the filename is `Paper-Template-<date>-<timestamp>.html`. Nothing is written to eMARS and no network calls are made — it uses the worksheet and PM archive already on disk.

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
- **Search feels slow / took minutes** — fixed: a search that lands before the background index warm-up finishes now starts/waits for the compiled engines instead of loading the parts room with the PowerShell fallback (~43 s for 40k rows). After pulling the latest `UI-v2.ps1`, a first `3*9` wildcard should return in a few seconds and the Search status line should read `C# index (… rows)`. If it still shows `PS fallback (index warming)`, look in `UI.log` for `Search: waited … for parts-room index` / `for book index` (they include `ready=` and the engine `err=` text) and send those lines.
- **`UI.log` starts with `Build:` and `Self-check:` lines** — the `Build` line shows the exact script path, size, modified time and PowerShell version that is running; `Self-check` lists any missing helper functions or C# types. Paste those lines when reporting a problem: they immediately reveal a stale or truncated `UI-v2.ps1`. The `Function scope: hoisted N script function(s) to global` line confirms the closure-scope hoist ran (see *How to launch*). If the `Build:` size does not match the `UI-v2.ps1` you just copied into that folder, or the `Function scope:` line is missing, the app is running a stale script copy from another folder or an older commit.
- **eDAC fetch or PM checklist failed with `NotSupportedException: Unspecified error`** — that was the MSHTML `HTMLFile` COM parser being blocked on a managed PC. HTML now goes through the built-in `PmHtmlDoc` parser (no COM) for eDAC worksheets, PM checklists and handbook trees; `New-PmHtmlDoc` only falls back to MSHTML if the compiled parser failed to load.
- **Book opens but the right-click copy menu is missing** — the viewer logs `Add-PmGridCopyMenu is not available in this session`; check the `Build:`/`Self-check:` lines in `UI.log` (stale or truncated `UI-v2.ps1`) and re-copy the script.
- **"The term `Get-JobById` / `Write-Log` / `Add-PmGridCopyMenu` is not recognized" inside a timer, menu or viewer handler** — the script was launched interactively instead of with `-File`; see *How to launch*. The startup hoist (`Function scope: hoisted …`) fixes closures under any launch method. **Recommended:** start it with `powershell.exe -NoProfile -ExecutionPolicy Bypass -File "…\UI-v2.ps1"`. A copy from before the closure fix (`b3e4f0f`, ~1.07 MB) still shows these errors even when launched interactively — and its Job Log timer then throws `Cannot access a disposed object. Object name: 'Form'` and floods `Write-Log is not recognized` every 500 ms (the timer's first refresh fails, closes its not-yet-shown form, then `$form.Show()` throws; the tick catch cannot log either). That whole cascade is fixed from `29845dc` onward: replace `UI-v2.ps1` with the current branch file and confirm `UI.log` has the `Build:`, `Function scope: hoisted …` and `Self-check:` lines.
- **Job Log timer click does nothing / timer window won't open, or "Context menu action failed: The expression after '&' in a pipeline element produced an object that was not valid"** — fixed: context-menu and double-click handlers now capture their action scriptblock / ListView references (previously lost when the click fired), and `Get-JobById` now handles the preserved-array return from `Get-Jobs` (it failed whenever `Jobs.json` held 2+ jobs and the in-memory cache was empty). Pull the latest `UI-v2.ps1`. The timer window also now guards its initial refresh / `Show()` and stops ticking after the first display error (with guarded logging), so a failure leaves one clear `Job timer … error` line in `UI.log` instead of a disposed-form error and a 500 ms error flood.

---

## Related Documents

- [GETTING-STARTED.md](GETTING-STARTED.md) — first-time setup, step by step.
- [TESTING-CHECKLIST.md](TESTING-CHECKLIST.md) — regression checklist for the download and sync features.
