#!/usr/bin/env python3
"""Minimal GUI / entry point for the soil-investigation database builder.

Run normally       -> a window with a shared Search/Output folder header, one tab
                       per job (Database · Export PDF · Boring Log · Import → GSA),
                       and a shared log pane + status bar.
Run with --cli     -> builds headlessly and writes a report file (for automation).
                       optional: --include NMC,LLPL,GSA  and  --out <folder>
Run --cli --export-pdf -> exports boring-log (all sheets) and GSA (GRAPH sheet
                       only) workbooks to PDF instead of building, then merges each
                       borehole's PDFs into 'BH-X.pdf' (boring log first). Pass
                       --no-merge-pdf to keep only the individual PDFs.
Run --cli --apply-csv  -> pushes the edited CSV back into the GSA workbooks
                       (optional: --dry-run, --csv <path>, --out <folder>).
In the GUI the **Boring Log** tab has two independent actions:

* **Extract Boring Log N-Values** — reads only `BH-X - Boring Log.xlsx` and writes
  `boring_log_samples.csv` + `boring_log.db`.
* **Merge Boring Log with GSA** — merges the GSA workbooks with the boring logs and
  writes `merged_soil_investigation.db` + `merged_samples_by_depth.csv`.

Run --cli --boring-log -> extracts the SPT N-values from 'BH-X - Boring Log.xlsx'
                       into boring_log_samples.csv + boring_log.db (separate
                       from the NMC/LLPL/GSA database).
Run --cli --merge-gsa  -> merges the GSA workbooks with the boring logs into
                       merged_soil_investigation.db + merged_samples_by_depth.csv.

Outputs are written to the output folder (default '<exe folder>/Soil Data').
"""

import os
import sys
import threading
import traceback

import tkinter as tk
from tkinter import filedialog, scrolledtext, ttk

import build_database as bd


def _parse_include(argv):
    for i, a in enumerate(argv):
        if a == "--include" and i + 1 < len(argv):
            return [t.strip().upper() for t in argv[i + 1].split(",") if t.strip()]
        if a.startswith("--include="):
            return [t.strip().upper() for t in a.split("=", 1)[1].split(",") if t.strip()]
    return list(bd.EXTRACTED_TESTS)


def _parse_out(argv):
    for i, a in enumerate(argv):
        if a == "--out" and i + 1 < len(argv):
            return argv[i + 1]
        if a.startswith("--out="):
            return a.split("=", 1)[1]
    return None


def _parse_csv(argv):
    for i, a in enumerate(argv):
        if a == "--csv" and i + 1 < len(argv):
            return argv[i + 1]
        if a.startswith("--csv="):
            return a.split("=", 1)[1]
    return None


def _parse_show(argv):
    for i, a in enumerate(argv):
        if a == "--show" and i + 1 < len(argv):
            return argv[i + 1].lower()
        if a.startswith("--show="):
            return a.split("=", 1)[1].lower()
    return "changes"


def _cli():
    args = sys.argv[1:]
    base = bd.get_base_dir()
    out_dir = _parse_out(args) or bd.default_out_dir()
    if "--boring-log" in args:
        text, _csv = bd.build_boring_log(out_dir=out_dir)
        report_path = os.path.join(base, "soil_db_boring_log_report.txt")
        db_path = None
    elif "--merge-gsa" in args:
        text, db_path = bd.build_merged(out_dir=out_dir)
        report_path = os.path.join(base, "soil_db_merged_report.txt")
    elif "--apply-csv" in args:
        text = bd.apply_csv_to_gsa(out_dir=out_dir, csv_path=_parse_csv(args),
                                   dry_run="--dry-run" in args,
                                   show=_parse_show(args))
        report_path = os.path.join(base, "soil_db_apply_report.txt")
        db_path = None
    elif "--export-pdf" in args:
        text = bd.export_pdf(out_dir=out_dir, merge="--no-merge-pdf" not in args)
        report_path = os.path.join(base, "soil_db_pdf_report.txt")
        db_path = None
    else:
        include = _parse_include(args)
        text, db_path = bd.run(include=include, out_dir=out_dir)
        report_path = os.path.join(base, "soil_db_build_report.txt")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write(text)
    try:
        print(text)
        if db_path:
            print("\nOutputs:", db_path)
        print("Report:  ", report_path)
    except Exception:
        pass


def _gui():
    # Wrap width (px) for long description labels. Must fit inside a tab at the
    # window's minimum width (820 px wide leaves ~765 px), or the text is cut off.
    WRAP = 740

    class App:
        def __init__(self, root):
            self.root = root
            root.title("Soil Investigation \u2014 Excel Tools")
            root.geometry("900x660")
            root.minsize(820, 560)

            # ------------------------------------------------------------------
            # Shared header: the two folders every job reads from / writes to.
            # Kept outside the tabs on purpose - one place to set them, so an
            # inactive tab can never be hiding a stale folder.
            # ------------------------------------------------------------------
            top = ttk.Frame(root, padding=(12, 10, 12, 2))
            top.pack(fill="x")
            ttk.Label(top, text="Soil Investigation \u2014 Excel Tools",
                      font=("Segoe UI", 11, "bold")).pack(anchor="w")

            dirframe = ttk.Frame(top)
            dirframe.pack(fill="x", pady=(6, 0))
            ttk.Label(dirframe, text="Search folder:").pack(side="left")
            self.dir_var = tk.StringVar(value=bd.get_base_dir())
            ttk.Entry(dirframe, textvariable=self.dir_var).pack(
                side="left", fill="x", expand=True, padx=6)
            ttk.Button(dirframe, text="Browse\u2026", command=self.on_browse).pack(side="left")

            outframe = ttk.Frame(top)
            outframe.pack(fill="x", pady=(6, 0))
            ttk.Label(outframe, text="Output folder:").pack(side="left")
            self.out_var = tk.StringVar(value=bd.default_out_dir())
            ttk.Entry(outframe, textvariable=self.out_var).pack(
                side="left", fill="x", expand=True, padx=6)
            ttk.Button(outframe, text="Browse\u2026",
                       command=self.on_browse_out).pack(side="left")

            # ------------------------------------------------------------------
            # One tab per job, so an option always sits next to the button it
            # actually affects.
            # ------------------------------------------------------------------
            nb = ttk.Notebook(root)
            nb.pack(fill="x", padx=12, pady=(10, 4))
            self.nb = nb

            # --- Database -----------------------------------------------------
            tab = ttk.Frame(nb, padding=(14, 12))
            ttk.Label(tab, text="Reads the lab workbooks and writes:",
                      foreground="#555").pack(anchor="w")
            ttk.Label(tab,
                      text="soil_investigation.db  \u00b7  schema.sql  \u00b7  "
                           "soil_samples_by_depth.csv  \u00b7  cell_map.csv",
                      foreground="#555").pack(anchor="w", pady=(0, 8))
            tests = ttk.Frame(tab)
            tests.pack(anchor="w", pady=(0, 10))
            ttk.Label(tests, text="Include:").pack(side="left")
            self.inc_vars = {}
            for t in ("NMC", "LLPL", "GSA"):
                v = tk.BooleanVar(value=True)
                self.inc_vars[t] = v
                ttk.Checkbutton(tests, text=t, variable=v).pack(side="left", padx=6)
            self.build_btn = ttk.Button(tab, text="Build Database", command=self.on_build)
            self.build_btn.pack(anchor="w")
            nb.add(tab, text="  Database  ")

            # --- Export PDF ---------------------------------------------------
            tab = ttk.Frame(nb, padding=(14, 12))
            ttk.Label(tab, text="Converts workbooks to PDF into the output folder:",
                      foreground="#555").pack(anchor="w")
            ttk.Label(tab, text="\u2022  BH-X - Boring Log.xlsx   \u2192  every sheet",
                      foreground="#555").pack(anchor="w", pady=(4, 0))
            ttk.Label(tab, text="\u2022  BH-X - GSA<k>.xlsx          \u2192  the GRAPH sheet only",
                      foreground="#555").pack(anchor="w")
            ttk.Label(tab,
                      text="Then the PDFs of each borehole (same folder + BH id) are merged into\n"
                           "'BH-X.pdf' - boring log first, then GSA1, GSA2, ...",
                      foreground="#555").pack(anchor="w", pady=(6, 0))
            self.merge_pdf_var = tk.BooleanVar(value=True)
            ttk.Checkbutton(tab, text="Merge per borehole",
                            variable=self.merge_pdf_var).pack(anchor="w", pady=(6, 0))
            self.export_btn = ttk.Button(tab, text="Export PDF", command=self.on_export)
            self.export_btn.pack(anchor="w", pady=(10, 0))
            nb.add(tab, text="  Export PDF  ")

            # --- Boring Log ---------------------------------------------------
            tab = ttk.Frame(nb, padding=(14, 12))

            # two independent products, each with its own action
            ttk.Label(tab, text="Boring log only",
                      font=("Segoe UI", 9, "bold")).pack(anchor="w")
            ttk.Label(tab,
                      text="Reads only 'BH-X - Boring Log.xlsx' \u2192 "
                           "boring_log_samples.csv + boring_log.db",
                      foreground="#555").pack(anchor="w", pady=(0, 2))
            ttk.Label(tab,
                      text="SPT N raw / corrected \u00b7 SS + CS + UDS \u00b7 "
                           "USCS, consistency, description \u00b7 by borehole, then depth.",
                      foreground="#555").pack(anchor="w")
            self.bl_btn = ttk.Button(tab, text="Extract Boring Log N-Values",
                                     command=self.on_boring_log)
            self.bl_btn.pack(anchor="w", pady=(6, 12))

            ttk.Separator(tab, orient="horizontal").pack(fill="x", pady=(0, 10))

            ttk.Label(tab, text="Merge with GSA",
                      font=("Segoe UI", 9, "bold")).pack(anchor="w")
            ttk.Label(tab,
                      text="GSA (index property table + sieve sheets) + the boring log "
                           "\u2192 merged_soil_investigation.db + merged_samples_by_depth.csv",
                      foreground="#555", wraplength=WRAP,
                      justify="left").pack(anchor="w", pady=(0, 2))
            ttk.Label(tab,
                      text="GSA supplies the index values (NMC / LL / PL / PI / USCS / "
                           "description / D-values); the boring log adds N-values, coring "
                           "recovery & RQD, the SPT test depth, and the UDS samples' own "
                           "MC / LL / PL (which share those columns). GSA wins where both hold a value.",
                      foreground="#555", wraplength=WRAP, justify="left").pack(anchor="w")
            self.merge_btn = ttk.Button(tab, text="Merge Boring Log with GSA",
                                        command=self.on_merge)
            self.merge_btn.pack(anchor="w", pady=(6, 0))
            nb.add(tab, text="  Boring Log  ")

            # --- Import -> GSA ------------------------------------------------
            tab = ttk.Frame(nb, padding=(14, 12))
            ttk.Label(tab,
                      text="Writes edited CSV values back into the GSA GRAPH sheets.",
                      foreground="#555").pack(anchor="w")
            ttk.Label(tab,
                      text="Updated copies are saved to <output folder>\\Updated.",
                      foreground="#555").pack(anchor="w", pady=(0, 8))
            csvrow = ttk.Frame(tab)
            csvrow.pack(anchor="w", pady=(0, 2))
            ttk.Label(csvrow, text="CSV source:").pack(side="left")
            self.csv_src_var = tk.StringVar(value="plain")
            ttk.Radiobutton(csvrow, text="plain build",
                            value="plain", variable=self.csv_src_var).pack(side="left", padx=(8, 0))
            ttk.Radiobutton(csvrow, text="merged build (GSA + boring log)",
                            value="merged", variable=self.csv_src_var).pack(side="left", padx=(8, 0))
            ttk.Label(tab,
                      text="  soil_samples_by_depth.csv fills GSA blanks from the NMC/LLPL "
                           "workbooks (real changes);\n  merged_samples_by_depth.csv matches what "
                           "GSA already holds, so it only writes cells you edited.",
                      foreground="#555").pack(anchor="w", pady=(0, 8))
            applyrow = ttk.Frame(tab)
            applyrow.pack(anchor="w", pady=(0, 10))
            self.dry_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(applyrow, text="Dry run",
                            variable=self.dry_var).pack(side="left")
            ttk.Label(applyrow, text="Show:").pack(side="left", padx=(14, 2))
            self.filter_vars = {}
            for k in ("changed", "cleared", "skipped", "unchanged"):
                v = tk.BooleanVar(value=(k != "unchanged"))
                self.filter_vars[k] = v
                ttk.Checkbutton(applyrow, text=k, variable=v,
                                command=self.on_filter_change).pack(side="left")
            self.apply_btn = ttk.Button(tab, text="Update GSA from CSV",
                                        command=self.on_apply)
            self.apply_btn.pack(anchor="w")
            nb.add(tab, text="  Import \u2192 GSA  ")

            # --- shared status bar --------------------------------------------
            # Packed BEFORE the log, at the bottom. Tk's packer hands out space
            # in packing order, so when the window is shorter than its contents
            # ask for, whatever was packed last is cut off. Packing the status
            # bar first means only the log pane ever shrinks.
            bar = ttk.Frame(root, padding=(12, 0, 12, 10))
            bar.pack(side="bottom", fill="x")
            self.status = ttk.Label(bar, text="Ready")
            self.status.pack(side="left")
            self.open_btn = ttk.Button(bar, text="Open Output Folder",
                                       command=self.on_open, state="disabled")
            self.open_btn.pack(side="right")

            # ------------------------------------------------------------------
            # Shared output: the log stays outside the notebook so a report
            # survives a tab switch, and so the live import filter can keep
            # rewriting the same widget.
            # wrap="none": the reports are fixed-width tables, so a long line
            # must scroll sideways rather than soft-wrap and break the columns.
            # height=8 is only the size the pane asks for; it expands to fill
            # the window. Tk's default of 24 lines asked for more height than
            # the 900x660 window has, which pushed the status bar off-screen.
            # ------------------------------------------------------------------
            logframe = ttk.Frame(root, padding=(12, 4, 12, 6))
            logframe.pack(fill="both", expand=True)
            self.log = scrolledtext.ScrolledText(
                logframe, wrap="none", state="disabled", font=("Consolas", 9),
                height=8)
            hbar = ttk.Scrollbar(logframe, orient="horizontal", command=self.log.xview)
            self.log.configure(xscrollcommand=hbar.set)
            hbar.pack(side="bottom", fill="x")      # before the text, same reason
            self.log.pack(side="top", fill="both", expand=True)

            self._apply_data = None      # structured result of the last apply run
            self._apply_range = None     # where that report sits in the log

        def append(self, text):
            self.log.configure(state="normal")
            self.log.insert("end", text + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")

        def on_browse(self):
            d = filedialog.askdirectory(
                initialdir=self.dir_var.get() or bd.get_base_dir())
            if d:
                self.dir_var.set(d)

        def on_browse_out(self):
            d = filedialog.askdirectory(
                initialdir=self.out_var.get() or bd.get_base_dir())
            if d:
                self.out_var.set(d)

        def on_build(self):
            include = [t for t, v in self.inc_vars.items() if v.get()]
            if not include:
                self.append("Select at least one test to include.")
                return
            self.build_btn.config(state="disabled")
            self.status.config(text="Building\u2026")
            self.append("Building\u2026\n")
            threading.Thread(target=self._worker,
                             args=(include, self.out_var.get()), daemon=True).start()

        def _worker(self, include, out_dir):
            try:
                text, db_path = bd.run(self.dir_var.get(), include=include,
                                       out_dir=out_dir)
                result = ("ok", text, db_path)
            except Exception:
                result = ("err", traceback.format_exc(), None)
            self.root.after(0, self._done, result)

        def _done(self, result):
            status, text, db_path = result
            self.append(text)
            if status == "ok":
                self.append("\nOutput folder: %s" % os.path.dirname(db_path))
                self.status.config(text="Done")
                self.open_btn.config(state="normal")
            else:
                self.status.config(text="Failed")
            self.build_btn.config(state="normal")

        def on_open(self):
            d = self.out_var.get() or bd.default_out_dir()
            if not os.path.isdir(d):
                self.append("Output folder does not exist yet: %s" % d)
                return
            try:
                os.startfile(d)
            except Exception as e:
                self.append("Could not open folder: %s" % e)

        def on_export(self):
            self.export_btn.config(state="disabled")
            self.status.config(text="Exporting\u2026")
            self.append("Exporting PDF\u2026\n")
            threading.Thread(target=self._export_worker,
                             args=(self.out_var.get(),), daemon=True).start()

        def _export_worker(self, out_dir):
            try:
                text = bd.export_pdf(self.dir_var.get(), out_dir=out_dir,
                                     merge=self.merge_pdf_var.get())
                result = ("ok", text)
            except Exception:
                result = ("err", traceback.format_exc())
            self.root.after(0, self._export_done, result)

        def _export_done(self, result):
            status, text = result
            self.append(text)
            self.status.config(text="Done" if status == "ok" else "Failed")
            self.export_btn.config(state="normal")

        def on_boring_log(self):
            self.bl_btn.config(state="disabled")
            self.status.config(text="Extracting\u2026")
            self.append("Extracting boring-log N-values\u2026\n")
            threading.Thread(target=self._bl_worker,
                             args=(self.dir_var.get(), self.out_var.get()),
                             daemon=True).start()

        def _bl_worker(self, base_dir, out_dir):
            try:
                text, csv_path = bd.build_boring_log(base_dir, out_dir=out_dir)
                result = ("ok", text)
            except Exception:
                result = ("err", traceback.format_exc())
            self.root.after(0, self._bl_done, result)

        def _bl_done(self, result):
            status, text = result
            self.append(text)
            self.status.config(text="Done" if status == "ok" else "Failed")
            self.bl_btn.config(state="normal")
            if status == "ok":
                self.open_btn.config(state="normal")

        def on_merge(self):
            self.merge_btn.config(state="disabled")
            self.status.config(text="Merging\u2026")
            self.append("Merging GSA workbooks with the boring logs\u2026\n")
            threading.Thread(target=self._merge_worker,
                             args=(self.dir_var.get(), self.out_var.get()),
                             daemon=True).start()

        def _merge_worker(self, base_dir, out_dir):
            try:
                text, db_path = bd.build_merged(base_dir, out_dir=out_dir)
                result = ("ok", text)
            except Exception:
                result = ("err", traceback.format_exc())
            self.root.after(0, self._merge_done, result)

        def _merge_done(self, result):
            status, text = result
            self.append(text)
            self.status.config(text="Done" if status == "ok" else "Failed")
            self.merge_btn.config(state="normal")
            if status == "ok":
                self.open_btn.config(state="normal")

        def on_apply(self):
            self.apply_btn.config(state="disabled")
            self.status.config(text="Applying\u2026")
            self.append("Applying CSV to GSA workbooks\u2026\n")
            threading.Thread(target=self._apply_worker, daemon=True).start()

        def _apply_csv_path(self):
            """Which CSV the import reads. None = the plain build's own CSV."""
            if self.csv_src_var.get() == "merged":
                return os.path.join(self.out_var.get() or bd.default_out_dir(),
                                    bd.OUT_MERGED_CSV)
            return None

        def _apply_worker(self):
            try:
                data = bd.apply_csv_to_gsa_data(self.dir_var.get(),
                                                out_dir=self.out_var.get(),
                                                csv_path=self._apply_csv_path(),
                                                dry_run=self.dry_var.get())
                result = ("ok", data)
            except Exception:
                result = ("err", traceback.format_exc())
            self.root.after(0, self._apply_done, result)

        def _apply_done(self, result):
            status, payload = result
            if status == "ok":
                self._apply_data = payload
                self._render_apply()
                self.status.config(text="Done")
            else:
                self.append(payload)
                self.status.config(text="Failed")
            self.apply_btn.config(state="normal")

        def on_filter_change(self):
            # re-render the last result only - no re-run
            if self._apply_data is not None:
                self._render_apply()

        def _render_apply(self):
            kinds = {k for k, v in self.filter_vars.items() if v.get()}
            text = bd.render_apply(self._apply_data, kinds)
            self.log.configure(state="normal")
            if self._apply_range is not None:
                start = self._apply_range[0]
                self.log.delete(*self._apply_range)
            else:
                start = self.log.index("end-1c")
            self.log.insert(start, "\n" + text + "\n")
            self.log.see("end")
            self._apply_range = (start, self.log.index("end-1c"))
            self.log.configure(state="disabled")

    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    if "--cli" in sys.argv:
        _cli()
    else:
        _gui()
