Logic optimizations
Search index engine — NSN/OEM literal maps + description token index with substring semantics (proven exactly equivalent to the PS .Contains() behavior by automated A/B testing against brute-force scans on your real data). Cold build + query over a simulated 61k-row corpus: sub-millisecond; every mutation auto-invalidates via the single persist chokepoint.
Lazy rendering — result grids cap at 400 rows with "load more" instead of freezing on huge result sets.
Part picker fix — was running the search 3× per query; now one indexed query.
Cleaner modal engine — sane close semantics, an open-modal registry (Esc closes topmost), and guarded timer dialogs.
Undo (Ctrl+Z) — top-bar Undo button + shortcut restores deleted jobs, breaks, books, and same-day sites (stack of 30).
UI state persistence — the app reopens on your last tab/sub-tab/dates.
Workflow optimizations
New "Today" dashboard (default tab) — work budget vs target, jobs today, PM task progress bars per machine, missed breaks, latest historian events, and one-click quick actions: the whole morning on one screen.
Live search-as-you-type (debounced, Enter still forces it) with / as a global shortcut to jump to the search box.
Search → Job Log handoff — check parts in any result grid → "Log Job w/ Parts" → quantity prompts → job editor opens with parts prefilled.
Book Explorer — flat, filterable view across all sections, per-row figure links, and an in-app figure viewer (iframe with the highlight-row injection, plus open-in-new-tab).
Historian quick ranges (Today/7d/30d/All) and live per-kind counts.
First-run onboarding — welcome screen offers "Import existing PartsMgmt folder", "Load a data file", or "Start fresh".
Keyboard shortcuts: / search · Ctrl+S save · Ctrl+Z undo · Esc close.
Autosave indicator, storage-limit warnings, and a refreshed welcome/help path.
Validation
The full suite ran headless against your real PartsMgmt data: 92/92 checks pass — every v1 feature regression-tested plus 18 new v2 checks (index↔brute-force equivalence over 7 query patterns, live search, load-more, dashboard, undo round-trip, explorer, figure modal, Esc/shortcuts, UI-state persistence). Previews: PartsMgmt-v2-Dashboard.png
, -Search.png, -BookExplorer.png, -Figure.png, -Dark.png.

Intranet endpoints (eMARS/eDAC/MTSC) are unchanged from v1 — ported faithfully, best-effort in-browser, with paste fallbacks. Want anything else reshaped — e.g., a different dashboard layout, per-book open states remembered, or a batch "send all worksheets for a week" action?
