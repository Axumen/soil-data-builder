# Changelog

What changed in each released version of SoilDBBuilder. The version is set in
`app_version.py`; each release on GitHub is tagged `v<version>` and carries
`SoilDBBuilder-v<version>.exe`. The running version shows in the window title,
in the first line of every report file, and in the exe's Properties > Details.

## 1.4.2 (2026-12-15)

### Fixed
- **LL / PL / PI in the merged workbook are written the same way every time**, so
  no stray 0 pulls an average down: LL and PL both `-` → PI `-`; LL and PL both
  `NP` → PI `NP`; `No Recovery`, `Insufficient Sample`, `No Penetration` or
  `Visual Description Only` → the phrase in LL, PL and PI blank (not 0). The
  Notes column says what was changed. Import → GSA leaves the GSA sheet's own
  PL / PI cells as they are.

## 1.4.1 (2026-12-15)

### Fixed
- **PL and PI showed 0 on `visual description only` samples** in the merged
  workbook's Summary sheet, pulling PL / PI averages down. A 0 in PL or PI on such
  a row is now left blank, with a note in the Notes column; a non-zero value is
  kept. Import → GSA leaves the GSA workbook's 0 as it is.

## 1.4.0 (2026-12-15)

### Changed
- **Merge Boring Log with GSA now writes an Excel workbook**,
  `Summary of Field and Laboratory Test Results.xlsx`, instead of the CSV. Sheet
  *Summary* holds the merged table, plus an NMC / LLPL / GSA test column per
  sample (1 = tested). Sheet *Test Count & Cost* counts the NMC, LLPL and GSA
  tests per borehole, and has a **weighing factors** table: actual vs target
  tests, each times its weighing factor and a cost per weighted unit, giving the
  actual and target test cost, the difference and actual / target. Merging
  again **only replaces the Summary sheet**: the cost sheet, and anything else you
  added to the workbook, is left as it is, and the report names any new borehole
  that needs a row there. Delete the workbook to have it made afresh. The report
  lists the test count. A sample marked `visual description only` in its LL
  column counts for no test (NMC, LLPL or GSA).
- **Import → GSA** reads the merged workbook's *Summary* sheet (the *merged
  build* choice) instead of the merged CSV. A cell the merge left blank because
  GSA shows an Excel error there is no longer cleared.

### Fixed
- **Merge Boring Log with GSA failed with `FileNotFoundError`** when writing the
  summary CSV. Files in deep folders are now written past Windows' 260-character
  path limit; a folder typed or pasted with a trailing space or dot, or with
  quotes (Explorer's *Copy as path*), is cleaned up first; and if a CSV still
  cannot be written, the message names the file, the folder, the reason and the
  path length.

## 1.3.2 (2026-12-12)

### Changed
- **The PDF export lays every workbook out for the Adobe PDF printer**, or for
  *Microsoft Print to PDF* when Adobe PDF is not installed, instead of whatever
  printer Excel has; Excel's own printer is set back at the end. The report's
  header names the printer used. A sheet still refused is tried with the other
  PDF printer, then with Excel's own printer, before the other fallbacks.

### Fixed
- **USCS and description formulas no longer show up as errors** (`#NAME?`,
  `#REF!`, `#N/A`, ...) in the CSVs. A formula the hidden Excel's recalculation
  cannot compute (an add-in function, a link into another workbook) is read as
  last saved in the workbook, and the report names those cells. A cell that is
  an error in the saved workbook too is left blank and noted in the `notes`
  column with the cell to check. This applies to every workbook read, the boring
  logs included.

## 1.3.1 (2026-12-05)

### Fixed
- **Boring logs that Excel would not save as PDF** (`Document not saved`, even
  sheet by sheet) are exported again. Excel lays a sheet out for its current
  printer, and some printers cannot take the boring-log template's page setup;
  such a sheet is now laid out for the *Microsoft Print to PDF* printer instead.
  If that is not enough, it is printed with that printer, then copied into a new
  workbook, and only as a last resort exported without its repeated columns or
  print titles. The report notes what worked, or lists every attempt when
  nothing did. Workbooks are never changed, and Excel's printer is set back.

## 1.3.0 (2026-12-05)

### Changed
- **More UCT file names are recognised.** Any words may follow `UCT`, so
  `BH-01 - UCT UDS uds-01.xlsx` and `BH-01 - UCT BASALT cs-11.xlsx` are exported
  and merged like `BH-01 - UCT ROCK cs-09.xlsx`. The sample code is read wherever
  it is (`cs-09`, `uds-01`, `ss-3`). A file with an x in front of UCT
  (`BH-01 - xUCT ROCK cs-09.xlsx`) is set aside and not exported.
- **A UCT file name can carry the sample's depth** after the sample:
  `BH-01 - UCT ROCK cs-1 (1.00-2.00).xlsx` or `BH-01 - UCT ROCK cs-1 (1.00).xlsx`.
  It is shown in the labels (`UCT cs-1 (1.00-2.00)`), and samples with the same
  number are merged shallowest first, so `cs-1` and `cs-01` at different depths
  are told apart.
- The file type is now called **UCT** instead of "UCT rock" (in the export window
  and the report), since it covers soil (UDS) samples too.

### Fixed
- In the export progress, a borehole with many workbooks wraps its labels onto
  more lines instead of cutting off the long ones.

## 1.2.0 (2026-12-05)

### Added
- **Export progress you can read at a glance.** While exporting, the Export PDF
  tab shows one row per borehole with a label per workbook (waiting, exporting,
  done, sheet left out, failed), a progress bar with the time left, and each
  merged `BH-X.pdf` with its page count and an **Open** button. Problems are
  explained in plain words under their borehole, with what to do. The text report
  is still there under **Show details**.
- **Re-export failed** button: exports only the workbooks that failed (and
  re-merges merged PDFs that could not be written), then merges those boreholes
  again with the PDFs already exported.

### Changed
- Each borehole is merged as soon as its own workbooks are exported, instead of
  all at the end.
- A merged PDF missing a workbook that failed now says so: `! without <workbook>:
  not exported` in the report, `no Boring Log` in the window.

### Fixed
- Exporting only some boreholes could give a second folder's borehole the plain
  names: exporting only `ProjB\BH-01` wrote `BH-01.pdf`, over the main folder's
  `BH-01.pdf`. PDF names no longer depend on which boreholes are ticked.

## 1.1.0 (2026-12-05)

### Added
- **Choose before exporting PDFs.** *Export PDF…* finds the workbooks first, then
  asks which boreholes to export, whether to merge each borehole's PDFs into
  `BH-X.pdf`, and which file types go into it in which order (▲/▼; default
  Boring Log → GSA → UCT). On the command line: `--boreholes BH-01,P-145` and
  `--merge-include boring,gsa,uct`.
- **UCT rock workbooks** (`BH-X - UCT ROCK cs-<n>.xlsx`): only the `graph` sheet
  is exported, and the UCT pages are merged after GSA, by sample number.
- **Merged folder** (new field, default: the exe's own folder, next to the
  borehole folders). The merged `BH-X.pdf` files and the summary CSV go there;
  individual PDFs and working files stay in the output folder. Command line:
  `--merged-out <folder>`.
- **Also write .db files** switch (off by default; command line `--db`).
- **Open Merged Folder** button.
- **Version number** in the window title, report files and exe properties.

### Changed
- `merged_samples_by_depth.csv` is now **`Summary of Field and Laboratory Test
  Results.csv`**, written to the merged folder.
- The SQLite files (`soil_investigation.db`, `schema.sql`, `boring_log.db`,
  `merged_soil_investigation.db`) are **no longer written unless asked for**.
  The CSVs and reports are unchanged.
- Boreholes are ordered by prefix, then number (`P-20` before `P-145`)
  everywhere: export window, PDFs, CSVs and the database views.
- The release exe is named `SoilDBBuilder-v<version>.exe`.

### Fixed
- Boring-log PDF export failing with *"Document not saved"*. The tool now says
  when the PDF is open in another program, and when one sheet cannot be printed
  it exports the other sheets and names the one left out.
- The same workbook name in two folders made the second PDF overwrite the first,
  so a borehole's merged PDF could pick up another project's pages.
- A CSV that Excel holds open now gives a clear message instead of a crash.

## 1.0.0 (2026-12-03)

First release.
- Builds the NMC / LLPL / GSA lab values into `soil_samples_by_depth.csv` and an
  SQLite database.
- Extracts the boring logs' SPT N-values, and merges GSA with the boring logs.
- Exports boring logs (all sheets) and GSA workbooks (GRAPH sheet) to PDF and
  merges them per borehole.
- Writes edited CSV values back into the GSA workbooks.
