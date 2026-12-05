# Changelog

What changed in each released version of SoilDBBuilder. The version is set in
`app_version.py`; each release on GitHub is tagged `v<version>` and carries
`SoilDBBuilder-v<version>.exe`. The running version shows in the window title,
in the first line of every report file, and in the exe's Properties > Details.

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
