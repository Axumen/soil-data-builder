# Soil Investigation — Relational Database (Excel lab values)

A normalised SQLite database of the **natural moisture content (NMC)**, **Atterberg
limits (LL / PL / PI)** and **grain-size analysis (gravel / sand / fines %)** values
extracted from the lab Excel worksheets, keyed and ordered by depth.

## Files produced

| File | Purpose |
|------|---------|
| `SoilDBBuilder.exe` | **Standalone Windows app** — double-click to build. |
| `app.py` | GUI entry point (source of the exe; also `--cli` mode). |
| `soil_investigation.db` | The relational database (SQLite 3) — output folder, **only with _Also write .db files_** (off by default). |
| `schema.sql` | The DDL — tables, indexes and the depth-ordered view (output folder, with the `.db`). |
| `soil_samples_by_depth.csv` | Flat export of the results, ordered by depth (output folder). |
| `cell_map.csv` | field → source file / sheet / cell map, persisted for the CSV→GSA import (output folder). |
| `boring_log_samples.csv` | **Separate product** — every SS / CS / UDS sample from the boring logs with its SPT N-values, USCS / consistency / description and interval; blank buffer row between boreholes. |
| `boring_log.db` | **Separate product** — SQLite database of the boring-log samples (`boreholes` → `boring_log_samples`, view `v_boring_log`). Only with _Also write .db files_. |
| `merged_soil_investigation.db` | **Separate product** — GSA merged with the boring logs: GSA index values **plus** N-values, coring recovery/RQD, UDS values and the SPT test depth (`v_merged`). Only with _Also write .db files_. |
| `Summary of Field and Laboratory Test Results.xlsx` | The merged build (GSA + boring log) — written to the **merged folder** (next to the exe), not the output folder. Sheet *Summary*: one row per sample, ordered by depth; sheet *Test Count & Cost*: the NMC / LLPL / GSA tests per borehole and the weighing factors for actual vs target test cost (see [The merged workbook](#the-merged-workbook)). Before 1.4.0 this was `Summary of Field and Laboratory Test Results.csv`. |
| `BH-X.pdf` | Each borehole's merged PDF (boring log, GSA, UCT by default) — **merged folder**. |
| `build_database.py` | The engine: discovery + parsing + merge + build + import + boring-log extraction + merged build. |
| `verify_db.py` | Quick sanity-check queries. |

## Running the executable

Double-click **`SoilDBBuilder.exe`**. The window has a shared header, **one tab per
job**, and a shared log pane:

```
  Search folder  [ ......................... ] [Browse…]                        ┐
  Output folder  [ ......................... ] [Browse…]  [ ] Also write .db files │ shared
  Merged folder  [ ......................... ] [Browse…]                        ┘ by all
  ┌────────────┬──────────────┬──────────────┬───────────────────┐
  │ Database   │ Export PDF   │ Boring Log   │ Import → GSA      │
  └────────────┴──────────────┴──────────────┴───────────────────┘
  log pane  (full width; scrolls sideways so wide tables keep their columns)
  Ready                         [ Open Merged Folder ] [ Open Output Folder ]
```

- **Search folder** / **Output folder** / **Merged folder** — shared by all four
  tabs, so an inactive tab can never be hiding a stale path.
  - **Search** defaults to the exe's folder; it is searched **with one level of
    subfolders**, so the workbooks can sit in e.g. `Boring Logs\` next to the exe.
  - **Output** (default `<exe folder>\Soil Data`) gets the working files: one PDF
    per workbook, `soil_samples_by_depth.csv`, `cell_map.csv`,
    `boring_log_samples.csv`, and the `.db` files when asked for.
  - **Merged** (default: the exe's own folder, i.e. just outside the borehole
    folders) gets the merged results: each borehole's `BH-X.pdf` and
    `Summary of Field and Laboratory Test Results.xlsx`.

  Folders are created when first written to.
- **Also write .db files** — off by default. When off, no SQLite files
  (`soil_investigation.db`, `schema.sql`, `boring_log.db`,
  `merged_soil_investigation.db`) are written; every CSV and report is the same
  either way. An old `.db` already in the output folder is left as it is. On the
  command line: `--db`.
- **Database** — the `NMC` / `LLPL` / `GSA` include checkboxes (all on by default)
  plus **Build Database**.
- **Export PDF** — **Export PDF…**, which finds the workbooks first and then asks
  which boreholes to export and what the merged PDFs contain. Once an export has
  started, the tab shows its progress per borehole instead of the log pane, with
  **Re-export failed** for what went wrong (see below).
- **Boring Log** — two independent actions: **Extract Boring Log N-Values** and
  **Merge Boring Log with GSA** (see the merged-build section below).
- **Import → GSA** — the **CSV source** switch (plain / merged build), **Dry run**,
  the **Show** filters, and **Update GSA from CSV**.

Each tab carries only the controls its own action uses, so `Dry run` can't be
mistaken for a build option and the `Include` checkboxes can't be mistaken for
something the PDF export honours. The log pane sits outside the tabs on purpose:
a report survives a tab switch, and the import tab's **live filter** keeps
re-rendering the same report in place (no re-run). The one exception is the
**Export PDF** tab after an export has started: its progress view takes the log
pane's place (its **Show details** holds the same report), and the log pane comes
back on the other tabs.

Drop the exe in the project folder, next to the borehole folders, and run it:

```
D:\Project\
  SoilDBBuilder.exe
  BH-01\    BH-1 - Boring Log.xlsx, BH-01 - GSA1.xlsx, BH-01 - UCT ROCK cs-9.xlsx, ...
  BH-02\    ...                                  <- one folder per borehole (searched)
  P-145\    P-145 - Boring Log.xlsx, P-145 - GSA1.xlsx, ...
  BH-01.pdf, BH-02.pdf, P-145.pdf, ...          <- merged folder: one merged PDF per borehole
  Summary of Field and Laboratory Test Results.xlsx
  Soil Data\                                    <- output folder: individual PDFs, working CSVs, (.db)
```

The workbooks may also sit directly next to the exe, or all in one subfolder: the
search covers the exe's folder and one level of subfolders, whatever their names.

Headless run (also honours the include and output options):

```
SoilDBBuilder.exe --cli                          # build all tests -> .\Soil Data
SoilDBBuilder.exe --cli --include NMC,GSA        # build only NMC + GSA
SoilDBBuilder.exe --cli --out "D:\results"       # custom output folder
SoilDBBuilder.exe --cli --merged-out "D:\final"  # custom merged folder (BH-X.pdf, summary workbook)
SoilDBBuilder.exe --cli --db                     # also write the SQLite .db files
SoilDBBuilder.exe --cli --export-pdf             # export PDFs only (no build)
SoilDBBuilder.exe --cli --export-pdf --boreholes BH-01,BH-07   # only these boreholes
SoilDBBuilder.exe --cli --export-pdf --merge-include gsa,uct   # merged PDFs hold GSA + UCT only
SoilDBBuilder.exe --cli --export-pdf --merge-include uct,boring,gsa   # ... in this order
SoilDBBuilder.exe --cli --export-pdf --no-merge-pdf            # individual PDFs only
SoilDBBuilder.exe --cli --apply-csv              # push edited CSV back into GSA workbooks
SoilDBBuilder.exe --cli --apply-csv --dry-run    # preview only (writes nothing)
SoilDBBuilder.exe --cli --apply-csv --show all   # list every cell, not just changes
SoilDBBuilder.exe --cli --boring-log             # extract the boring-log SPT N-values only
SoilDBBuilder.exe --cli --merge-gsa              # merge GSA + boring logs (summary workbook)
```

## PDF export

The **Export PDF** button (or `--export-pdf`) converts each workbook to its own PDF
**in the output folder**, using the locally installed Microsoft Excel (the merged
`BH-X.pdf` files go to the merged folder, see below):

- `BH-X - Boring Log.xlsx` → **all sheets** are exported
  (e.g. `BH-01 - Boring Log.pdf`)
- `BH-X - GSA<n>.xlsx` → **only the `GRAPH` sheet** is exported
  (e.g. `BH-01 - GSA1.pdf`)
- `BH-X - UCT … .xlsx` → **only the `graph` sheet** is exported
  (e.g. `BH-01 - UCT ROCK cs-9.pdf`); the `data` sheet is left out

Other workbooks (NMC, LLPL, …) are ignored by the export.

A UCT workbook is any `.xlsx` whose name has **`UCT` right after the borehole
id**, followed by whatever was tested, the sample and, if you like, its depth:

| File name | Shown as |
|---|---|
| `BH-01 - UCT ROCK cs-09.xlsx` | UCT cs-9 |
| `BH-01 - UCT UDS uds-01.xlsx` | UCT uds-1 |
| `BH-01 - UCT BASALT cs-11.xlsx` | UCT cs-11 |
| `BH-01 - UCT ROCK cs-1 (1.00-2.00).xlsx` | UCT cs-1 (1.00-2.00) |
| `BH-01 - UCT ROCK cs-1 (3.00).xlsx` | UCT cs-1 (3.00) |
| `BH-01 - UCT ROCK cs-9 Latest.xlsx` | UCT cs-9 |
| `BH-01 - UCT ROCK.xlsx` (no sample) | UCT |
| `BH-01 - xUCT ROCK cs-09.xlsx` | **not exported**: an x in front of UCT sets a file aside |

- Upper or lower case, and spaces around the dash, don't matter.
- The sample is the first `cs`, `ss` or `uds` code with a number in the name
  (`cs-09`, `cs9`, `uds - 1`); leading zeros don't count, so `cs-09` is cs-9. It
  decides the order in `BH-X.pdf`: UCT files go by sample number. A name without
  a sample code is exported too, labelled just `UCT`, and goes first.
- The depth is optional and goes in brackets after the sample: a range
  `(1.00-2.00)` or a single depth `(1.00)`. Write it with decimals (`1.00`, not
  `1`), so a bracketed copy number like `(2)` is not taken for a depth; `m` after
  the numbers, `to`, `~` or a long dash between them are fine and shown as
  `1.00-2.00`. Samples with the same number go shallowest first, those without
  a depth before them. So `cs-1 (1.00-2.00)` and `cs-01 (5.00-6.50)` are two
  samples, in that order; only two files with the same sample **and** depth
  (or both without one) are the same sample twice.
- The blank template (`BH-xx - UCT ROCK cs-xx Latest.xlsx`) is skipped because
  `xx` is not a borehole number.
- A Windows copy such as `BH-01 - UCT ROCK cs-9 - Copy.xlsx` **is** picked up and
  would be exported and merged as a second cs-9. Keep copies out of the search
  folder, or put an x in front of their UCT.
- Every UCT workbook needs a `graph` sheet; one without it fails with `sheet
  'graph' not found`. UCT files are only exported to PDF; the database builds do
  not read them.

### Choosing what to export

**Export PDF…** first searches the folder, then opens a window listing every
borehole it found, with the files each one has:

```
  Found 12 borehole(s) in: D:\Project\Lab
  Boreholes to export
    [x] BH-01   Boring Log · GSA1 · GSA2 · UCT cs-9 · UCT cs-10
    [x] BH-02   Boring Log · GSA1 · GSA2 · GSA3
    [ ] BH-03   Boring Log
    ...
  [Select all] [Select none]                        11 of 12 selected

  [x] Merge each borehole's PDFs into BH-X.pdf
      Contents of BH-X.pdf, first to last:
        [x] 1. Boring log   [▲] [▼]
        [x] 2. GSA          [▲] [▼]
        [x] 3. UCT          [▲] [▼]
        [Default order]
                                                  [Export]  [Cancel]
```

- Untick the boreholes you don't want; only their workbooks are opened in Excel.
  If the same BH id is in two folders, each gets its own row, named with its
  folder (`BH-01  (ProjB)`).
- **Contents of BH-X.pdf** picks which file types go into `BH-X.pdf` (the ticks)
  and in which order (the arrows). The default order is **Boring Log → GSA →
  UCT**; **Default order** puts it back. Within a type, GSA files go by number
  (GSA1, GSA2, …) and UCT files by sample number (cs-9 before cs-10), then
  depth. Every selected workbook is still exported to its own PDF either way;
  the ticks only decide what is combined. Untick **Merge…** to skip merging altogether.
- **Cancel** (or Esc) exports nothing and forgets the ticks you changed. After an
  **Export**, the window remembers your choices until the app is closed:
  boreholes you left out stay unticked next time, newly found ones start ticked.
- If nothing is found, the log says so and no window opens.

### Following the export

When **Export** is pressed, the tab shows the export as it happens instead of a
stream of text:

```
  ◐ Exporting  BH-07 - Boring Log.xlsx      ✓ 9 exported  ⚠ 1 sheet left out  ✕ 0 failed  3 of 5 merged
  ████████████████████████████████░░░░░░░░░░░░░░░          10 of 15 workbooks · about 45 s left
  ┌──────────┬─────────────────────────────────────────┬──────────────────────────────────────┐
  │ Borehole │ Workbooks → PDF  (output folder)        │ Merged PDF  (merged folder)          │
  │ BH-01    │ ✓ Boring Log  ✓ GSA1  ✓ GSA2  ✓ UCT cs-9 │ ✓ BH-01.pdf  14 pages        [Open] │
  │ BH-03    │ ⚠ Boring Log  ✓ GSA1  ✓ GSA2             │ ✓ BH-03.pdf  11 pages        [Open] │
  │          │ ⚠ Sheet 'Sheet3' left out of the Boring Log PDF                                  │
  │          │   Excel could not print it (…). The other sheets are in the PDF; check …         │
  │ BH-07    │ ◐ Boring Log  ○ GSA1  ○ UCT cs-2         │ merged once its 3 workbooks are done │
  │ P-145    │ ○ Boring Log                             │ only 1 PDF, nothing to merge         │
  └──────────┴─────────────────────────────────────────┴──────────────────────────────────────┘
  [▸ Show details]  the full report, as text                 [Re-export failed]  [Export PDF…]
```

- Each workbook is a label that goes from **○ waiting** to **◐ exporting** to
  **✓ done**, **⚠ sheet left out** or **✕ failed**. The bar shows the same, and
  the time left is estimated from the workbooks done so far.
- Each borehole is **merged as soon as its own workbooks are done**, so its
  `BH-X.pdf` (with its page count and an **Open** button) appears while the rest
  is still exporting.
- A problem is explained in plain words **under its borehole**, with what to do
  about it. A merged PDF that is missing a failed workbook says so
  (`4 pages, no Boring Log`), instead of looking complete.
- When it is done, the top line says how many things to check and where
  (`Finished — 2 things to check (BH-03, BH-07)`).
- **Show details** opens the full text report underneath (the same report the
  command line writes). The other tabs keep the shared log pane, which gets a
  copy of the report too.
- **Re-export failed (N)** exports only the workbooks that failed, with the same
  folders and choices as the export it belongs to, then merges those boreholes
  again from their PDFs, the new ones and the ones already exported. A merged PDF
  that could not be written (open in a viewer) is merged again the same way. Close
  the PDF viewer (or fix the workbook) first. A sheet left out is not a failure,
  so it is not re-exported: fix the sheet, then export that borehole again.

On the command line the same choices are `--boreholes` (comma-separated BH ids,
`BH-7` and `BH-07` both work; unknown ids are listed as `not found`) and
`--merge-include` (any of `boring`, `gsa`, `uct`, in the order they should appear;
default `boring,gsa,uct`). The report header shows what was chosen:

```
=== PDF export ===
  search:    D:\Project
  output:    D:\Project\Soil Data
  boreholes: BH-01, BH-02, BH-05  (3 of 12)
  merge:     GSA + UCT into BH-X.pdf
  merged to: D:\Project
```

### When an export fails

A `FAILED` line shows Excel's own message. Three causes get special handling:

- **The PDF is open in another program.** Excel cannot overwrite a PDF that a
  viewer holds open, and only says `Document not saved`. The tool checks first and
  reports `BH-7 - BORING LOG.pdf is open in another program (a PDF viewer?) - close
  it and export again`. The merged `BH-X.pdf` is checked the same way.
- **A boring-log sheet Excel cannot print.** A boring log's sheets are exported
  together, and Excel fails the whole export with `Document not saved` if any one
  sheet cannot be printed (typically a blank leftover template page or a broken
  print area). The tool then exports each visible sheet on its own, joins the ones
  that work, and names the rest:

  ```
  exported BH-7 - BORING LOG.xlsx  (all sheets) -> BH-7 - BORING LOG.pdf
    ! sheet 'Page 4' left out: Document not saved. ...
  ```

  Fix or delete that sheet and export again for the complete log. In this
  fallback, header/footer page numbers count each sheet separately.
- **A sheet Excel will not save as PDF.** Excel lays a sheet out for its
  printer, and some printers cannot take a template's page setup (very small
  margins, for one); Excel then says only `Document not saved`. So the export
  lays every workbook out for the **Adobe PDF** printer (installed with Adobe
  Acrobat), or for *Microsoft Print to PDF* if Adobe PDF is not installed, and
  sets Excel's own printer back at the end. Excel still writes the PDF itself.
  The report's header names the printer:

  ```
  printer:   Adobe PDF on Ne01:  (Excel's own, HP Smart Tank 510 series on Ne02:, is set back afterwards)
  ```

  A sheet Excel still refuses is tried again, one step further each time,
  stopping at the first that works:
  1. laid out for the other PDF printer, then for Excel's own printer;
  2. printed with *Microsoft Print to PDF*;
  3. from a copy of the sheet in a new workbook;
  4. without the columns repeated on every page (Print Titles > *Columns to repeat
     at left*), keeping the rows repeated at the top;
  5. without any print titles.

  Only 4 and 5 change what the PDF shows. The workbook is only read, never
  changed. The report notes what worked:

  ```
  exported BH-01 - Boring Log.xlsx  (all sheets) -> BH-01 - Boring Log.pdf
    note: sheet 'BH-1' laid out for 'Microsoft Print to PDF on Ne00:': 'Adobe PDF on Ne01:' could not lay it out
  ```

  If nothing works, the `FAILED` line lists each attempt in `[tried ...]`, with
  the printer and whether the sheet prints when its print area is ignored
  (a test only, not kept).

When a workbook fails, its borehole is still merged from the PDFs that did export,
and the report says what is missing:

```
merged 2 PDF(s) -> BH-07.pdf  (4 pages: BH-07 - GSA1.pdf, BH-07 - UCT ROCK cs-2.pdf)
  ! without BH-07 - Boring Log.xlsx: not exported
```

In the window, **Re-export failed** then exports the failed workbook and merges
`BH-07.pdf` again, complete.

### Merging per borehole

As soon as a borehole's workbooks are exported, its PDFs (same folder **and**
same BH id) are combined into one file, `BH-X.pdf`, in the **merged folder** (by
default the exe's folder, just outside the borehole folders). By default it holds
the **boring log first, then GSA1, GSA2, … in numeric order, then the UCT
tests by sample number** (cs-9 before cs-10); the export window can leave types
out or change their order:

```
exported  BH-1 - BORING LOG.xlsx       (all sheets)        -> BH-1 - BORING LOG.pdf       (3 pages)
exported  BH-01 - GSA1.xlsx            (GRAPH sheet only)  -> BH-01 - GSA1.pdf            (1 page)
exported  BH-01 - UCT ROCK cs-9.xlsx   (graph sheet only)  -> BH-01 - UCT ROCK cs-9.pdf   (1 page)
merged 3 PDF(s) -> BH-01.pdf  (5 pages: BH-1 - BORING LOG.pdf, BH-01 - GSA1.pdf, BH-01 - UCT ROCK cs-9.pdf)
BH-02: 1 PDF - nothing to merge
BH-03: no PDF of the chosen types - nothing to merge
```

- The **individual PDFs are kept** in the output folder, so you still have the
  GSA `GRAPH` sheet and each UCT `graph` sheet on its own.
- A borehole with only **one** PDF of the chosen types has nothing to merge, so
  no `BH-X.pdf` is written for it (e.g. with only **GSA** ticked, a borehole with a
  single GSA).
- If the same BH id appears in **two different folders**, the merged name is
  disambiguated with the folder name (`BH-01 (Folder).pdf`) rather than silently
  merging two projects together. The individual PDFs are too: the second
  folder's `BH-01 - GSA1.xlsx` becomes `BH-01 - GSA1 (Folder).pdf`, so neither
  overwrites the other. These names are worked out over every workbook found,
  so they are the same whichever boreholes are ticked: exporting only the second
  folder's BH-01 still writes `BH-01 (Folder).pdf`, never over the first one's
  `BH-01.pdf`.
- Untick **Merge each borehole's PDFs** in the export window (or pass
  `--no-merge-pdf` on the CLI) to keep only the individual PDFs.

Merging uses `pypdf` (pure Python, bundled into the exe). It is only invoked for the
merge step; if the library is somehow missing the individual PDFs are still produced
and the report says `MERGE FAILED`.

## CSV → GSA import (Update GSA from CSV)

The reverse of the build: edit `soil_samples_by_depth.csv`, then push your changes
back into the GSA workbooks. Only the **GSA `GRAPH` sheet's `INDEX PROPERTY TESTS`
table** is written, and updated copies are saved into **`<output folder>\Updated\`**
with the same file names (originals are never touched).

**Which CSV it reads.** The Import tab has a **CSV source** switch:

| Choice | Reads | Use when |
|---|---|---|
| *plain build* (default) | `soil_samples_by_depth.csv` | pushing the NMC / LLPL lab values into GSA — this is the one that actually **changes** GSA, because it merges workbooks whose values GSA may not hold |
| *merged build* | the *Summary* sheet of `Summary of Field and Laboratory Test Results.xlsx` (merged folder) | pushing **edits you made in the merged workbook**. Its NMC / LL / PL / PI / USCS / description come *from* GSA, so an unedited workbook writes nothing — it is only useful once you change something. A cell the merge left blank because GSA shows an Excel error there is not cleared |

Both files carry every writable column, so neither needs converting; the import
matches samples by `borehole_id` + `sample_code` and ignores any row that has no
matching GSA index entry (so the merged workbook's `cs-*`, `uds-*` and boring-log-only
samples are simply skipped — rows are never added). The workbook's headers
(`Borehole`, `NMC (%)`, ...) stand for the CSV's column names. On the CLI, point
`--csv` at either file.

Workflow:

1. **Build Database** → produces `soil_samples_by_depth.csv` and `cell_map.csv` in
   the output folder (or **Merge Boring Log with GSA** → the summary workbook in
   the merged folder).
2. Edit the CSV. The writable columns are:

   | CSV column | GSA `GRAPH` cell |
   |---|---|
   | `depth_from_m` + `depth_to_m` | `DEPTH (m)` — combined as `x.xx-y.yy` (always 2 dp), or `x.xx` when the source only records the top of the interval |
   | `nmc_pct` | `Water Content` |
   | `ll` / `pl` / `pi` | `LL` / `PL` / `PI` |
   | `uscs` | `USCS` |
   | `description` | `DESCRIPTION` |

3. **Update GSA from CSV** (tick **Dry run** to preview first).

Rules: samples are matched by borehole + sample name and rows are never added; a
blank CSV cell clears the cell; `NP`, `-`, `*`, `insufficient sample`, `no recovery`,
`no penetration`, `visual description only` are written as text; numbers keep the
decimal places you wrote
(`12` → `12`, `12.00` → `12.00`). Everything else in the workbook (SHT A/B, charts,
Gravel/Sand/Fines, formatting) is left untouched. To rebuild/export from the
corrected data, point the **Search folder** at `Soil Data\Updated`.

Only **changed** cells are written, and a value counts as changed only when it really
differs at the precision written in the CSV — the workbook usually holds more decimals
than the rounded CSV, and that is **not** treated as a change (so editing one number
reports exactly one change). Any target cell that holds a formula is marked
**`[formula]`** in the report — so a formula is only replaced when you actually change
that value (in these workbooks the `DEPTH (m)` cell is usually a formula such as
`='SHT A'!E16`).

### Filtering the report (live)

The import is run **once** and the full result is kept; the **Show** checkboxes next to
the button then filter the *displayed* report instantly — ticking/unticking them does
**not** run the import again.

| Checkbox | Lists |
|----------|-------|
| `changed` *(on)* | cells whose value differs |
| `cleared` *(on)* | cells blanked |
| `skipped` *(on)* | cells that couldn't be written |
| `unchanged` *(off)* | cells that matched |

Unchanged cells and files with nothing to show are hidden by default. Every run ends
with a totals block, e.g.

```
=== Summary ===
  files      26 processed, 3 with changes
  changed    21
  cleared    0
  skipped    0
  unchanged  480
```

On the CLI (`soil_db_apply_report.txt`) `--show` accepts `changes` (default), `all`, or
a comma-separated list, e.g. `--show changed,cleared`.

## Boring-log extraction (SPT N-values)

**`Extract Boring Log N-Values`** (or `--cli --boring-log`) is a **separate product**.
It reads only `BH-X - Boring Log.xlsx` workbooks and writes its own
`boring_log_samples.csv` (+ `boring_log.db` with _Also write .db files_). It is never merged with the
NMC / LLPL / GSA database, so nothing here can conflict with a lab value.

A boring log keeps its machine-readable data in **three hidden blocks that share
one header row** (found by locating the `SPT ID` label):

```
SPT     : DEPTH | SPT ID | RAW N VALUE | Ce | Round off | MC | LL | PL
CORING  : Recovery | RQD | DEPTH | CORING ID
UDS     : DEPTH | UDS ID | MC | LL | PL
```

- `n_raw` ← **RAW N VALUE** (the typed blow count)
- `n_corrected` ← **Round off** = raw N × Ce, rounded — i.e. the corrected N
- `recovery_pct` / `rqd_pct` ← the coring block (CS samples)
- `test_depth_m` ← the hidden block's depth; `depth_from_m`/`depth_to_m` ← the
  interval drawn on the log, e.g. `(0.55-1.00 m)`, matched to the same sample id
- `uscs`, `consistency`, `description` ← the **drawn log** (see below)

Columns are located **by header label, not by column letter**, so a template that
shifts a column keeps working. `Ce` is not needed directly: `Round off` is taken
from the sheet after recalculation.

### Drawn-log fields (this product only)

The drawn log sits to the left of the hidden blocks and is located by its data, not
by letter: the interval column holds the `(0.55-1.00 m)` cells and the id column holds
`ss-N` / `cs-N` / `uds-N`. `USCS` and `consistency` sit two and one column right of the
id; the description is one column left.

A description — and a second USCS or consistency — **spills onto the rows below until
the next sample id**, so those rows are joined:

| Field | Rule | Example |
|---|---|---|
| `description` | joined text of the description cells, `(Rec: …)` notes excluded | `Gray, poorly graded GRAVEL with ` + `silt and sand, non-plastic` |
| `consistency` | distinct words joined with ` / ` | `Med / Dense` |
| `uscs` | distinct symbols joined with `-` | `GP` + `GM` → `GP-GM` |

These three are **only** produced by this product. The merged build does not use
them — there GSA is the sole source of USCS and description.

**SS / CS / UDS are all listed.** Two traps are handled for you:

- the UDS block ships with every `uds-N` id **pre-typed as a blank template** —
  a UDS row only counts once it has a depth or some data, and the ignored count
  is reported in the run log;
- a workbook can contain **leftover rows from blank template pages** (duplicate
  sample ids at meaningless depths) — only the first occurrence that actually
  carries a description is kept.

The CSV is ordered **by borehole, then depth**, with a **blank buffer row between
boreholes**:

```
borehole_id,sample_code,sample_type,sample_number,test_depth_m,depth_from_m,depth_to_m,n_raw,n_corrected,recovery_pct,rqd_pct,uds_mc_pct,uds_ll,uds_pl,uscs,consistency,description,source_file
BH-01,ss-1,SS,1,0.5,0.55,1.0,7,9,,,,,,SM,Loose,"Gray, silty SAND, non-plastic",\...\BH-1 - BORING LOG.xlsx
BH-01,ss-2,SS,2,1.5,1.55,2.0,8,10,,,,,,SM,Loose,"Gray, silty SAND, non-plastic",\...\BH-1 - BORING LOG.xlsx
...
BH-01,ss-4,SS,4,4.1,4.05,4.5,32,40,,,,,,GP-GM,Dense,"Gray, poorly graded GRAVEL with silt and sand, non-plastic",\...\BH-1 - BORING LOG.xlsx
BH-01,cs-1,CS,1,18.5,18.05,19.5,,,38,7,,,,,,\...\BH-1 - BORING LOG.xlsx

BH-02,ss-1,SS,1,0.5,0.55,1.0,3,4,,,,,,ML,Soft,"Gray, sandy SILT",\...\BH-2 - BORING LOG.xlsx
```

The database mirrors the CSV (view `v_boring_log`, same ordering):

```sql
SELECT sample_code, test_depth_m, n_raw, n_corrected, uscs, consistency
FROM v_boring_log WHERE borehole_id = 'BH-01' AND n_raw IS NOT NULL;
```

## Merged build: GSA + boring log

**`Merge Boring Log with GSA`** (or `--cli --merge-gsa`) is a third, separate product:
`Summary of Field and Laboratory Test Results.xlsx` in the merged folder (+ `merged_soil_investigation.db` in the output folder
with _Also write .db files_). It reads the **GSA
workbooks and the boring logs, and nothing else** — no NMC / LLPL workbooks.

| Field group | Source |
|---|---|
| `nmc_pct`, `ll`, `pl`, `pi`, `uscs`, `description`, gravel/sand/fines, D-values, `cu`, `cc`, `main_classification` | **GSA only** (index property table + `SHT A`/`SHT B`) |
| `n_raw`, `n_corrected`, `recovery_pct`, `rqd_pct`, `test_depth_m` | **boring log only** |
| `nmc_pct`, `ll`, `pl`, `pi` **for UDS samples** | the boring log's UDS block fills these when GSA has no row (they are the same measurements — see the note on `uds_*` below) |

The sample list is the **union** of both sources, so samples with N-values but no GSA
row (e.g. `BH-01 ss-7`…`ss-15`) are included, as are `cs` and `uds` samples. **GSA wins
wherever the two overlap** — in practice only the depth, and its interval is used; the
boring log's interval is a fallback for samples GSA does not have.

`test_depth_m` is a genuinely new column: GSA has no equivalent concept, and it differs
from the sampled interval (`ss-1`: test depth **0.50 m** vs interval **0.55-1.00 m**).

The drawn log's `uscs` / `description` / `consistency` are **deliberately not merged** —
GSA is the sole source for those, so a sample without GSA data shows blank USCS and
class rather than silently borrowing the log's value.

### `consistency` (derived, not read)

Because the drawn log is not used in the merge, the merged table carries a
**derived** `consistency`, computed from the GSA classification plus the corrected
N-value — **SS and UDS samples only** (`CS` coring samples are always blank). It
needs both inputs, so a sample with an N-value but no GSA row stays blank.

| Classification | Corrected N | Consistency |
|---|---|---|
| cohesionless | ≤ 3 | Very loose |
| | 4 – 10 | Loose |
| | 11 – 30 | Medium dense |
| | 31 – 50 | Dense |
| | > 50 | Very dense |
| cohesive | ≤ 1 | Very soft |
| | 2 – 4 | Soft |
| | 5 – 8 | Medium stiff |
| | 9 – 15 | Stiff |
| | 16 – 30 | Very stiff |
| | > 30 | Hard |

These are the standard Terzaghi & Peck ranges, and the bounds are **inclusive upper
limits** — which is what the boring logs themselves use (cohesionless `N = 10` is
still *Loose*; cohesive `N = 4` is still *Soft*). The table reproduces the drawn
logs' own consistency descriptions on **35 of 35** samples across both test
workbooks, with zero differences.

### Column order

```
borehole_id, sample_code, sample_type, sample_number,
depth_from_m, depth_to_m, test_depth_m,
n_raw, n_corrected, consistency,
nmc_pct, ll, pl, pi, uscs, description,
gravel_pct, sand_pct, fines_pct,
d10_mm, d30_mm, d50_mm, d60_mm, cu, cc,
main_classification, recovery_pct, rqd_pct,
notes
```

29 columns, and **the workbook's *Summary* sheet and `SELECT * FROM v_merged` are in
exactly this order** (the sheet with readable headers, then an NMC / LLPL / GSA test
column each).

So the SPT block (`test_depth`, `n_raw`, `n_corrected`, `consistency`) sits together
near the top, and `USCS` + `description` follow `pi`. `recovery_pct` / `rqd_pct` /
`notes` stay at the end — coring data is a different block from SPT.

There are **no `uds_*` columns**. A UDS sample's own moisture content, LL and PL are
the *same measurements* as the GSA index table's water content / LL / PL, so they
share those columns (`nmc_pct`, `ll`, `pl`, with `pi` derived as `ll − pl`). GSA still
wins if it ever holds a value for that sample — which it never does in practice,
since UDS samples have no GSA row. The standalone boring-log product keeps its
`uds_mc_pct` / `uds_ll` / `uds_pl` columns, because it has no `nmc_pct` / `ll` / `pl`
of its own.

The **main build's** CSV uses the same `pi → uscs → description` order; it has no
SPT columns. Reordering is safe for the write-back because `_read_csv_raw` reads by
**header name**, not position.

```sql
-- N-values beside the GSA index values
SELECT sample_code, nmc_pct, uscs, d10_mm, cu, test_depth_m, n_raw, n_corrected
FROM v_merged WHERE borehole_id = 'BH-01';

-- coring samples (GSA has no cs/uds rows at all)
SELECT sample_code, depth_from_m, test_depth_m, recovery_pct, rqd_pct
FROM v_merged WHERE sample_type = 'CS';
```

Because GSA's index table currently carries `LL` for only a handful of rows, a merged
database built from unfilled templates will show blank `ll`/`pl`/`pi`. That is a
data-entry state, not a parser gap: fill the index property table and the values are
extracted.


### The merged workbook

`Summary of Field and Laboratory Test Results.xlsx` has two sheets:

- **Summary** — one row per sample (the columns below, with readable headers),
  frozen at the sample column and filterable. The last three columns, **NMC test**,
  **LLPL test** and **GSA test**, hold `1` when the sample had that test and `0`
  when not; change one to correct the count. A sample counts as tested for
  - **NMC** when it has a water content,
  - **LLPL** when it has a liquid or plastic limit, or `NP` (tested and found
    non-plastic) — `insufficient sample`, `no recovery` and `-` do not count,
  - **GSA** when it has a gravel, sand or fines percentage.

  A sample whose **LL column says `visual description only`** (any case, or split
  over LL / PL / PI) was described by eye, not tested: it counts as **0 for NMC,
  LLPL and GSA**, even if a water content or gradation is also on its row. The
  report says how many such samples there were.

  **LL / PL / PI are written the same way every time**, so no stray 0 pulls an
  average down:

  | In the GSA sheet (LL / PL / PI) | In the Summary sheet |
  |---|---|
  | `-` / `-` / anything | `-` / `-` / `-` |
  | `NP` / `NP` / anything | `NP` / `NP` / `NP` |
  | `No Recovery`, `Insufficient Sample`, `No Penetration` or `Visual Description Only` in any of the three (no LL number) | the phrase in **LL**; PL and PI **blank** (not 0) |
  | numbers | as they are (a tested PI of 0 stays 0) |

  The Notes column says what was changed (`PI 0 written as '-': LL and PL are
  '-'`, `PL and PI 0 left blank: no recovery`, `PL 18 left blank: insufficient
  sample`). Import → GSA does not write these back over the GSA sheet's own PL /
  PI cells (a 0 or a formula there is left as it is); a phrase that sat in PL is
  moved to LL.

  UDS samples count with their own MC / LL / PL from the boring log.
- **Test Count & Cost** — worked out by Excel from the Summary sheet:
  - *Tests per borehole*: samples, NMC, LLPL and GSA tests per borehole, and the
    total.
  - *Weighing factors*: for each test, the actual tests (the total above), the
    **target tests** and the **weighing factor**, giving the actual cost (actual
    tests × factor × cost per weighted unit), the target cost, the difference and
    actual / target. With **Cost per weighted unit** at 1, the weighing factor is
    the cost of one test; or give relative weights (e.g. NMC 1, LLPL 2, GSA 3)
    and the cost of one weighted unit.

  The yellow cells — target tests, weighing factors, cost per weighted unit — are
  yours to fill in.

**Merging again only replaces the Summary sheet.** Once the workbook exists, the
merge writes the new raw data into *Summary* and leaves *Test Count & Cost* — and
any sheet, note, colour or formula you added — exactly as it is; the counts follow
the new data because they are formulas on the Summary sheet. So:

- a `0` or `1` you typed in a Summary test column is replaced by the merge — make
  such corrections on the cost sheet instead, or after the last merge;
- a **new borehole** has no row on the cost sheet yet: the report names it
  (`not in the 'Test Count & Cost' sheet: BH-03 - add a row for each ...`); copy a
  borehole row and change its name, or delete the workbook to have it made afresh;
- to rebuild the cost sheet from scratch, delete the workbook and merge again.

The Summary sheet is updated through Excel when it is installed (so charts and
pictures elsewhere in the workbook are kept); without Excel it is updated directly,
which keeps the cells but not charts or pictures — the report says which. Close the
workbook in Excel before merging again.

The report ends with the test count:

```
=== Test count ===
  NMC   9
  LLPL  9
  GSA   7
```

## Report layout (aligned columns)

Every table printed to the log pane (build, boring-log, import) is laid out by a
single `format_table()` helper that **measures each column from the data** and then
pads it. Column widths are never hand-picked, which is what used to break:

```
BEFORE  ('%-10s' does not truncate, so an 11-char depth shifted everything right)
  ss-7   8.55-9.00   43.64  38.66
  ss-8   10.05-10.50  64.42  44.99     <- +1 character, and every later column too

AFTER
  ss-7   8.55-9.00   43.64  38.66
  ss-8   10.05-10.50 64.42  44.99
```

Adding a column therefore cannot misalign the table — the widths re-measure
themselves.

**Long LL/PL/PI tokens are shown shortened** so a wide value can't stretch the
table. This is display only; the CSV and database keep the full text:

| Stored value (CSV / DB) | Shown in the report |
|---|---|
| `insufficient sample` (any case) | `Ins` |
| `no recovery` (any case) | `No Rec` |
| `no penetration` (any case) | `No Pen` |
| `visual description only` (any case) | `Vis Desc` |
| `NP`, `*`, numbers, `-` | unchanged |

The abbreviation match is case-insensitive, so it works whether the sheet says
`No Recovery` or `NO RECOVERY` — the CSV keeps the original casing either way.

Any value that still exceeds its column cap (e.g. a long description in the import
diff) is clipped with `…`. The log pane uses `wrap="none"` with a horizontal
scrollbar, so a wide table scrolls sideways instead of soft-wrapping and
destroying the columns.

## File discovery

Searches the workspace **and one level of subfolders** for `*.xlsx` files matching:

```
{BH id}-{number1} - {Test id}{number}.xlsx      e.g.  BH-01 - NMC1.xlsx, P-145 - GSA2.xlsx
{BH id}-{number1} - Boring Log.xlsx             e.g.  BH-1 - Boring Log.xlsx
{BH id}-{number1} - UCT {anything}.xlsx        e.g.  P-145 - UCT ROCK cs-3.xlsx, BH-01 - UCT UDS uds-01 (1.00-2.00).xlsx
```

- The **borehole id is read from the file name**, not the folder: any letters, a
  hyphen, then a number — `BH-01`, `P-145`, `TP-3`, `MW-12` all work, side by side
  in one project. The letters are upper-cased (`bh-1` → `BH-1`).
- `{number1}` is the borehole number and may be zero-padded (`01`) or not (`1`);
  it is normalised to at least two digits, so `BH-1` and `BH-01` both become
  `BH-01` (and `P-5` becomes `P-05`; `P-145` stays as it is).
- Boreholes are listed and ordered **by prefix, then by number**: `BH-09`,
  `BH-10`, then `P-20`, `P-145` (not text order, which would put `P-145` first).
- Not recognised: a letter after the number (`BH-03A`), no hyphen (`BH04`), or a
  number before the letters. Such files are skipped without a message.
- The separator around the middle ` - ` is optional (a plain `-` also works).
- Recognised tests: `NMC`, `LLPL`, `GSA`.
- Borehole numbers do **not** have to be contiguous (`BH-01`, `BH-04`, `BH-09`, …),
  and the **folder name is irrelevant** — only the file name is matched.

## Formula recalculation (important)

Many lab workbooks are saved by tools that write formulas **without computing them**,
so the values cached in the file are stale (e.g. a `SAMPLE NAME` built with
`CONCAT("ss-", n)` reads as just `ss-`). Before reading, the tool therefore opens each
workbook in **Excel**, recalculates it, and reads a recalculated copy (cached in the
temp folder by path + modified-time).

- First run is slower (Excel opens each workbook); **later runs reuse the cache** and
  are fast. Changing a workbook invalidates its cached copy automatically.
- If Excel isn't available the tool falls back to the file's cached values (the old
  behaviour), so files with stale caches may come back incomplete.
- **Formulas the recalculation cannot compute.** The recalculation runs in a hidden
  Excel of its own, without your add-ins and without the other workbooks open. A
  formula that needs them (an add-in function, `INDIRECT` into another workbook,
  ...) comes out there as an error such as `#NAME?` or `#REF!`, although your
  Excel shows its value. Such a cell is read **as last saved** in the workbook
  instead, and the report says so:

  ```
  note: BH-01 - GSA1.xlsx: 2 formula cell(s) the recalculation could not compute (GRAPH!K25, GRAPH!L25) read as last saved in Excel
  ```

  Open and save the workbook in Excel after changing what such formulas depend on,
  so the saved value is current.
- **An error never reaches the CSV.** A USCS or description cell that is an error
  in the saved workbook too (your Excel shows `#N/A` as well) is left blank, and
  the CSV's `notes` column names the cell to check, e.g. `uscs: #N/A in GRAPH!K27 -
  left blank (check the formula there)`. The boring log's USCS, consistency and
  description cells leave error values out the same way.

## Sources & extracted values

| Test id | Sheet(s) | Values extracted |
|---------|----------|------------------|
| `NMC`   | `nmc`    | `nmc_pct` (natural moisture content, %) + depth |
| `LLPL`  | `Data`   | `ll` (flow-curve), `pl` (average of two trials); `pi` = LL − PL |
| `GSA`   | `GRAPH` (INDEX PROPERTY TESTS table) + `SHT A`/`SHT B` | `gravel_pct`, `sand_pct`, `fines_pct`, `uscs`, `description`, `main_classification`, plus water content and LL/PL/PI from the index table; `d10_mm`, `d30_mm`, `d50_mm`, `d60_mm`, `cu`, `cc` computed from the sieve sheets (falls back to the sieve sheets for everything if the index table is absent) |

**`main_classification`** is derived from the **capitalized (main) soil word** in the
description: `SAND` / `GRAVEL` → `cohesionless`; `SILT` / `CLAY` → `cohesive`
(e.g. `"Gray, silty SAND, non-plastic"` → cohesionless).

The **`ll`, `pl`, `pi` columns hold a number, or the literal text written in the
table**: `NP`, `insufficient sample`, `no recovery`, `no penetration`,
`visual description only`, or the marker `*`. A `-` in the source (decided: not
tested) is written literally as `-`; a true blank is kept empty (still undecided /
may be tested later).

Matching is **case-insensitive**, but the stored value keeps **the case written in
the sheet** — `Visual Description Only` stays `Visual Description Only`, `No
Recovery` stays `No Recovery`. Only runs of whitespace are collapsed. (`NP` is the
one canonical form: any case becomes `NP`.) The report still shortens them for
display, so casing never affects the abbreviations.

**Validation:** those are the only accepted LL/PL/PI values (plus blank and `-`).
Any other text found in an LL/PL/PI cell is **rejected** — it is not written to the
column, and it is reported in the `notes` column as `unaccepted value` so you can
review it.

**LL / PL / PI are copied, never recomputed.** Each cell keeps what the sheet says —
including a *text* PI such as `Visual Description Only`, which is not blanked and not
replaced by an arithmetic PI.

In the **merge with GSA** build (and only there), when **all three are numbers** the
arithmetic is checked; a disagreement is flagged in `notes` rather than silently
corrected, and the reported value wins:

```
PI 15 does not match LL-PL (42.5 - 30.1 = 12.4); kept the reported value
```

That note sets the `!` warning flag for the sample. The flag is deliberately **not**
applied by the plain **Build Database**, whose merge rules are different — there the
LLPL workbook may legitimately supply a numeric PI. The LLPL workbook has no PI cell
of its own, so PI from that source is derived as `LL − PL`.

A long phrase may be **split across the three cells** (`No` in LL, `Recovery` in PL)
— the parts are joined, matched as one phrase, and stored in `ll` with each part's
own casing (`No Recovery`, or `NO RECOVERY` if that's how it was typed). The `*`
marker is kept **in its own column**, so a `*` in all three cells stays in all three.

### `*` and `-` in the other GSA index cells

The markers are **not limited to LL/PL/PI**. The GSA index table's **water content**
and **gravel / sand / fines** cells can carry `*` or `-` too, and `USCS` can carry
either as well. All of them are now read and written straight through:

| Cell | `*` | `-` |
|---|---|---|
| `nmc_pct` (water content) | stored as `*` | stored as `-` |
| `gravel_pct` / `sand_pct` / `fines_pct` | stored as `*` | stored as `-` |
| `uscs` | stored as `*` | stored as `-` |

Previously the numeric ones were silently dropped: `to_float('-')` returns `None`
(it is in the "no value" list) and `to_float('*')` raises, so both became a blank —
indistinguishable from "not tested yet". `_num_or_marker()` now preserves the marker
while still discarding genuine Excel errors (`#DIV/0!`, `#VALUE!`, `#NUM!`).

A marker is stored **as text**, so a numeric `WHERE nmc_pct > 50` needs the same
guard as the Cu/Cc columns:
`AND typeof(nmc_pct) IN ('real','integer')`.

## Gradation: D-values, Cu and Cc (computed, not read from the template)

`D10`, `D30`, `D50`, `D60` are **interpolated log-linearly** from the measured
`(diameter, % passing)` series in `SHT A` / `SHT B`, and `Cu = D60/D10`,
`Cc = D30²/(D10·D60)` are derived from them.

**The template's own formulas are deliberately not used.** They fit a *single*
straight line between only the coarsest and finest sieves and then evaluate it
wherever asked — extrapolating with no limit. On a curved gradation that produces
impossible answers. For `BH-01` `ss-1` the template reports `D10 = 4.63 mm` even
though **94.85 % passes the #4**, which forces `D10 > D50` and `Cu < 1`. Across the
27 GSA files, 158 of 162 template `Cu` cells were below 1 — which cannot happen,
since `Cu = D60/D10 ≥ 1` by definition.

**The rule** (`_GSA_D_TOL = 2` percentage points):

| Passing at the finest sieve | Action |
|---|---|
| `#200 < 10 %` | **interpolate** (10 % passing is bracketed by measured points) |
| `#200` 10–12 % | **extrapolate** — a small, tolerated overshoot |
| `#200 > 12 %` | **refuse** — D10, Cu and Cc all become `-` |

**When D10 cannot be placed, Cu and Cc are not calculated either.** Everything is
written as the literal `-`, which stays distinct from blank:

| Value | Meaning |
|---|---|
| a number | computed from the measured gradation |
| `-` | deliberately **not calculable** (would need extrapolation past the data) |
| *(blank)* | not analysed — no sieve data at all |

A `-` is **never accompanied by a note** — the dash in the column is the whole
message, so the `!` warning flag stays reserved for real conflicts. The run summary
carries the count instead, e.g. `Cu / Cc values 2 (19 sample(s) show '-' ...)`.

`Cu`/`Cc` are **not** in the CSV→GSA write-back: they are formula cells in the
template, and writing them back would replace the formula with a static number.

> **Querying:** SQLite sorts text *above* numbers, so `WHERE cu > 1` also matches the
> `-` rows. Guard numeric comparisons with
> `AND typeof(cu) IN ('real','integer')` — see the example queries below.

A populated **hydrometer** block below `#200` joins the same series automatically, so
samples currently refused become computable once you fill it in.

## Merging & conflicts

A sample can appear in several files. Values are merged per sample with these rules:

1. **A real (numeric) value wins over a missing value / text token** (e.g. a moisture
   number beats an `NP`/`no recovery` token in the same column).
2. **On a value conflict, GSA wins** (e.g. if GSA and NMC report different depths,
   the GSA depth is kept).
3. Every conflict is recorded in the **`notes`** column (depth mismatch or differing
   duplicate values).

## Schema (normalised: boreholes → samples → index_properties)

```
boreholes 1 ──── n samples 1 ──── 1 index_properties
```

- **`boreholes`** — `borehole_id` (PK, zero-padded) and `source_file`.
- **`samples`** — one row per sample: `sample_code` (`ss-1`…), `sample_type`
  (`SS`/`CS`/`UDS`), `sample_number`, `depth_from_m`, `depth_to_m`.
- **`index_properties`** — `nmc_pct`, `ll`, `pl`, `pi`, `uscs`, `description`,
  `gravel_pct`, `sand_pct`, `fines_pct`, `d10_mm`, `d30_mm`, `d50_mm`, `d60_mm`,
  `cu`, `cc` (number or `-`), `main_classification`, `notes`, and per-test
  `*_source` columns.

## Ordering

The view and CSV order by `borehole_id`, then `depth_from_m`, `depth_to_m`,
`sample_number` (samples with no depth sort last).

## Example queries

```sql
SELECT * FROM v_index_properties;                 -- everything, ordered by depth

-- GSA summary per sample
SELECT sample_code, gravel_pct, sand_pct, fines_pct, d10_mm, d30_mm, d50_mm, d60_mm
FROM v_index_properties WHERE gravel_pct IS NOT NULL;

-- Cu / Cc, always guarding numeric comparisons (text '-' sorts ABOVE numbers)
SELECT sample_code, d10_mm, d30_mm, d60_mm, cu, cc
FROM v_index_properties
WHERE typeof(cu) IN ('real','integer') AND cu > 1;

-- samples where Cu / Cc could not be placed (shown as '-')
SELECT sample_code, fines_pct, d10_mm, cu, cc
FROM v_index_properties WHERE cu = '-';

-- samples with no gradation data at all (blank, i.e. never analysed)
SELECT sample_code, d10_mm, cu FROM v_index_properties WHERE cu IS NULL;

-- cohesive vs cohesionless
SELECT sample_code, main_classification, description
FROM v_index_properties WHERE main_classification IS NOT NULL;

-- non-plastic / no-data samples (NP in the LL/PL/PI columns)
SELECT sample_code, ll, pl, pi FROM v_index_properties WHERE ll = 'NP';

-- any merge conflicts
SELECT sample_code, notes FROM v_index_properties WHERE notes IS NOT NULL;
```

## Extracted values (depth order, BH-01)

| sample | depth (m) | NMC % | LL | PL | PI | gravel % | sand % | fines % | D10 | D50 | Cu | Cc | class |
|--------|-----------|-------|------|------|------|----------|--------|---------|-----|-----|----|----|-------|
| ss-1   | 0.55–1.00 | 29.18 | NP | NP | NP | 5.15 | 70.13 | 24.72 | – | 0.279 | – | – | cohesionless |
| ss-2   | 1.55–2.00 | 27.29 | NP | NP | NP | 2.69 | 77.94 | 19.38 | – | 0.266 | – | – | cohesionless |
| ss-3   | 2.55–3.00 | 67.91 | NP | NP | NP | 4.98 | 81.66 | 13.36 | – | 0.227 | – | – | cohesionless |
| ss-4   | 4.05–4.50 | 33.64 | NP | NP | NP | 51.32 | 40.33 | 8.35 | 0.100 | 5.160 | 95.790 | 0.111 | cohesionless |
| ss-5   | 5.55–6.00 | 34.62 | NP | NP | NP | 23.55 | 57.32 | 19.13 | – | 0.367 | – | – | cohesionless |
| ss-6   | 7.05–7.50 | 30.64 | NP | NP | NP | 34.84 | 44.65 | 20.51 | – | 2.018 | – | – | cohesionless |
| ss-7   | 8.55–9.00 | 43.64 | 38.66 | 29.16 | 9.50 | – | – | – | – | – | – | – | – |
| ss-8   | 10.05–10.50 | 64.42 | 44.99 | 32.92 | 12.07 | – | – | – | – | – | – | – | – |
| ss-9   | 11.50–11.95 | 46.38 | – | – | – | – | – | – | – | – | – | – | – |
| ss-10  | 13.05–13.50 | 50.00 | 39.70 | 31.51 | 8.19 | – | – | – | – | – | – | – | – |
| ss-11  | 14.55–15.00 | 53.84 | 45.49 | 32.87 | 12.62 | – | – | – | – | – | – | – | – |
| ss-12  | 16.05–16.50 | 46.55 | 42.27 | 27.43 | 14.84 | – | – | – | – | – | – | – | – |
| ss-13  | 17.55–18.00 | 53.52 | – | – | – | – | – | – | – | – | – | – | – |
| ss-15  | 22.50–22.95 | 24.94 | – | – | – | – | – | – | – | – | – | – | – |

`ss-1`…`ss-6` are **non-plastic** — the GSA index table has `NP` in LL/PL/PI, written
literally into the `ll`/`pl`/`pi` columns — and **cohesionless** (SAND/GRAVEL).

Note the `D10` column: `ss-1`…`ss-3` and `ss-5`…`ss-6` show `-` because their `#200`
passing (24.72 %, 19.38 %, 13.36 %, 19.13 %, 20.51 %) is above the 12 % limit, so
10 % passing lies beyond the measured sieves. The old output printed **4.630**,
**2.138**, **0.428**, **2.043** there — extrapolated values that put `D10` above
`D50`, which is impossible. Only `ss-4` (8.35 % passing the `#200`) can be
interpolated, and it is the only sample here with a `Cu`/`Cc`.

A dash in `D10`/`Cu`/`Cc` is `-` = *deliberately not calculable*; a blank would mean
*never analysed*. Samples with no sieve data at all (`ss-7` onward) are blank.

## Expanding for future tests

Add a sample row, then its index-properties row — no table changes needed:

```sql
INSERT INTO samples (borehole_id, sample_code, sample_type, sample_number,
                     depth_from_m, depth_to_m)
VALUES ('BH-01', 'uds-1', 'UDS', 1, 6.50, 7.00);

INSERT INTO index_properties (sample_id, nmc_pct, ll, pl, pi)
VALUES ((SELECT sample_id FROM samples WHERE sample_code='uds-1'),
        41.2, 52, 24, 28);
```

Re-run `build_database.py` (or the exe) to rebuild from scratch after dropping new
workbooks into the workspace.
