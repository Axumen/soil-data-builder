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

## Releases

Publishing a GitHub release builds the exe automatically. The **Build Windows exe**
workflow (`.github/workflows/build-exe.yml`) compiles `SoilDBBuilder.exe` from the
release's tag on a Windows runner, checks that every `--cli` mode runs, and attaches
the exe and its `.sha256` checksum to the release a few minutes after publishing.

It can also be run by hand from the **Actions** tab (**Run workflow**); the exe is
then kept as a downloadable workflow artifact for 30 days instead.

The newest release's exe is always at
<https://github.com/Axumen/soil-data-builder/releases/latest/download/SoilDBBuilder.exe>.
