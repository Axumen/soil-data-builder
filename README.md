# SoilDBBuilder

Windows desktop tool that reads the soil-investigation Excel templates (NMC, LLPL,
GSA and boring logs) and consolidates them into SQLite databases and CSVs, exports
the workbooks to PDF, and writes edited CSV values back into the GSA workbooks.

What the app does, its rules and its outputs are documented in
[`DATABASE_README.md`](DATABASE_README.md).

## Files

| File | Purpose |
|------|---------|
| `app.py` | Entry point: the Tkinter window, or headless with `--cli` |
| `build_database.py` | The engine: discovery, parsing, merging, database build, PDF export, CSV → GSA import |
| `verify_db.py` | Sanity-check queries against a built `soil_investigation.db` |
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
search folder defaults to this folder and output goes to `Soil Data\` here.

## Compile the .exe

```bat
pyinstaller SoilDBBuilder.spec
```

The result is `dist\SoilDBBuilder.exe`, a single windowed executable. Build it on
Windows: PyInstaller does not cross-compile.
