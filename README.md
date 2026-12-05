# SoilDBBuilder

Windows desktop tool that reads the soil-investigation Excel templates (NMC, LLPL,
GSA, UCT rock and boring logs) and consolidates them into CSVs (and optionally
SQLite databases), exports the workbooks to PDF and merges them per borehole, and
writes edited CSV values back into the GSA workbooks.

What the app does, its rules and its outputs are documented in
[`DATABASE_README.md`](DATABASE_README.md).

## Files

| File | Purpose |
|------|---------|
| `app.py` | Entry point: the Tkinter window, or headless with `--cli` |
| `app_version.py` | The version number (`VERSION`), the one place it is set |
| `CHANGELOG.md` | What changed in each version |
| `build_database.py` | The engine: discovery, parsing, merging, database build, PDF export, CSV → GSA import |
| `verify_db.py` | Sanity-check queries against a built `soil_investigation.db` (needs _Also write .db files_ / `--db`) |
| `SoilDBBuilder.spec` | PyInstaller recipe for `SoilDBBuilder.exe` |
| `requirements.txt` | Python packages for running and compiling |

## Setup (Windows)

Python 3.10 or later from python.org (includes Tkinter). Microsoft Excel is needed
for formula recalculation and the PDF export; without it the app reads the values
last saved in each workbook.

```bat
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Run from source

```bat
python app.py
python app.py --cli --out "D:\results"
```

All CLI options are listed in `DATABASE_README.md`. When run from source, the
search folder defaults to this folder, output goes to `Soil Data\` here, and the
merged results (`BH-X.pdf`, the summary CSV) to this folder itself; all of them are
git-ignored.

## Compile the .exe

```bat
pyinstaller SoilDBBuilder.spec
```

The result is `dist\SoilDBBuilder.exe`, a single windowed executable. Build it on
Windows: PyInstaller does not cross-compile.

## Versions and releases

The version lives in `app_version.py` and shows in the window title, in the first
line of every report file, and in the exe's **Properties > Details**. Each version's
changes are listed in `CHANGELOG.md`.

To release a new version:

1. Set `VERSION` in `app_version.py` (MAJOR.MINOR.PATCH: PATCH for fixes, MINOR for
   new features, MAJOR when existing files or folders must be used differently) and
   add its entry to `CHANGELOG.md`.
2. Merge into `main`.
3. Publish a GitHub release tagged `v` + that version (e.g. `v1.1.0`), with its
   `CHANGELOG.md` entry as the notes.

Publishing the release runs the **Build Windows exe** workflow
(`.github/workflows/build-exe.yml`): it compiles the exe from the release's tag on a
Windows runner, checks that every `--cli` mode runs and that the exe reports the
right version, and attaches `SoilDBBuilder-v<version>.exe` and its `.sha256`
checksum to the release a few minutes later. If the tag does not match
`app_version.py`, the build stops before compiling and nothing is attached.

The workflow can also be run by hand from the **Actions** tab (**Run workflow**);
the exe is then kept as a workflow artifact named `SoilDBBuilder-v<version>-<commit>`
for 30 days.

The newest release is always at
<https://github.com/Axumen/soil-data-builder/releases/latest>.
