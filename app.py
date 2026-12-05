#!/usr/bin/env python3
"""Minimal GUI / entry point for the soil-investigation database builder.

Run normally       -> a window with a shared Search / Output / Merged folder
                       header, one tab per job (Database · Export PDF · Boring Log ·
                       Import → GSA), and a shared log pane + status bar.
Run with --cli     -> builds headlessly and writes a report file (for automation).
                       optional: --include NMC,LLPL,GSA, --out <folder>,
                       --merged-out <folder> and --db (also write the SQLite .db
                       files; off by default, the CSVs are always written)
Run --cli --export-pdf -> exports boring-log (all sheets), GSA (GRAPH sheet only)
                       and UCT rock (graph sheet only) workbooks to PDF in the output
                       folder instead of building, then merges each borehole's PDFs
                       into 'BH-X.pdf' in the merged folder. Pass --no-merge-pdf to
                       keep only the individual PDFs, --boreholes BH-01,BH-07 to
                       export only those boreholes, and --merge-include
                       boring,gsa,uct to choose what the merged PDFs hold, in that
                       order (the default order).
                       (In the GUI, Export PDF... asks for the same choices.)
Run --cli --apply-csv  -> pushes the edited CSV back into the GSA workbooks
                       (optional: --dry-run, --csv <path>, --out <folder>).
In the GUI the **Boring Log** tab has two independent actions:

* **Extract Boring Log N-Values** — reads only `BH-X - Boring Log.xlsx` and writes
  `boring_log_samples.csv` + `boring_log.db`.
* **Merge Boring Log with GSA** — merges the GSA workbooks with the boring logs and
  writes `Summary of Field and Laboratory Test Results.csv` to the merged folder
  (+ `merged_soil_investigation.db` to the output folder with --db).

Run --cli --boring-log -> extracts the SPT N-values from 'BH-X - Boring Log.xlsx'
                       into boring_log_samples.csv + boring_log.db (separate
                       from the NMC/LLPL/GSA database).
Run --cli --merge-gsa  -> merges the GSA workbooks with the boring logs into
                       'Summary of Field and Laboratory Test Results.csv'.

Outputs are written to the output folder (default '<exe folder>/Soil Data'), except
the merged results - the 'BH-X.pdf' files and the summary CSV - which go to the
merged folder (default: the exe's own folder, next to the borehole folders).
"""

import os
import sys
import threading
import traceback

import tkinter as tk
from tkinter import filedialog, scrolledtext, ttk

import build_database as bd
from app_version import VERSION


def _parse_include(argv):
    for i, a in enumerate(argv):
        if a == "--include" and i + 1 < len(argv):
            return [t.strip().upper() for t in argv[i + 1].split(",") if t.strip()]
        if a.startswith("--include="):
            return [t.strip().upper() for t in a.split("=", 1)[1].split(",") if t.strip()]
    return list(bd.EXTRACTED_TESTS)


def _parse_out(argv, flag="--out"):
    for i, a in enumerate(argv):
        if a == flag and i + 1 < len(argv):
            return argv[i + 1]
        if a.startswith(flag + "="):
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


def _parse_list(argv, flag):
    """Comma-separated values of '--flag a,b' or '--flag=a,b'; None if absent."""
    for i, a in enumerate(argv):
        if a == flag and i + 1 < len(argv):
            value = argv[i + 1]
        elif a.startswith(flag + "="):
            value = a.split("=", 1)[1]
        else:
            continue
        return [t.strip() for t in value.split(",") if t.strip()]
    return None


def _cli():
    args = sys.argv[1:]
    base = bd.get_base_dir()
    out_dir = _parse_out(args) or bd.default_out_dir()
    merged_dir = _parse_out(args, "--merged-out") or bd.default_merged_dir()
    write_db = "--db" in args
    if "--boring-log" in args:
        text, _csv = bd.build_boring_log(out_dir=out_dir, write_db=write_db)
        report_path = os.path.join(base, "soil_db_boring_log_report.txt")
        db_path = None
    elif "--merge-gsa" in args:
        text, db_path = bd.build_merged(out_dir=out_dir, write_db=write_db,
                                        merged_dir=merged_dir)
        report_path = os.path.join(base, "soil_db_merged_report.txt")
    elif "--apply-csv" in args:
        text = bd.apply_csv_to_gsa(out_dir=out_dir, csv_path=_parse_csv(args),
                                   dry_run="--dry-run" in args,
                                   show=_parse_show(args))
        report_path = os.path.join(base, "soil_db_apply_report.txt")
        db_path = None
    elif "--export-pdf" in args:
        text = bd.export_pdf(out_dir=out_dir, merge="--no-merge-pdf" not in args,
                             boreholes=_parse_list(args, "--boreholes"),
                             merge_kinds=_parse_list(args, "--merge-include"),
                             merged_dir=merged_dir)
        report_path = os.path.join(base, "soil_db_pdf_report.txt")
        db_path = None
    else:
        include = _parse_include(args)
        text, db_path = bd.run(include=include, out_dir=out_dir, write_db=write_db)
        report_path = os.path.join(base, "soil_db_build_report.txt")
    text = "SoilDBBuilder v%s\n\n%s" % (VERSION, text)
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

    class PdfExportDialog:
        """Modal dialog shown after the PDF export has found its workbooks: which
        boreholes to export, and what the merged 'BH-X.pdf' files contain.

        After it closes, `result` is (keys, merge, kinds, order) - the (folder, BH)
        keys to export, whether to merge, the file types to merge in merge order,
        and the order of all types (ticked or not) to offer next time - or None if
        the user cancelled.
        """
        MAX_ROWS = 10                   # rows shown before the list scrolls

        def __init__(self, parent, base_dir, groups, unselected, merge, kinds, order):
            self.result = None
            d = self.win = tk.Toplevel(parent)
            d.title("Export PDF")
            d.transient(parent)
            d.protocol("WM_DELETE_WINDOW", self.cancel)
            body = ttk.Frame(d, padding=(14, 12))
            body.pack(fill="both", expand=True)
            bold = ("Segoe UI", 9, "bold")

            ttk.Label(body, text="Found %d borehole(s) in:" % len(groups)).pack(anchor="w")
            ttk.Label(body, text=base_dir, foreground="#555",
                      wraplength=560).pack(anchor="w", pady=(0, 10))

            # --- boreholes: a scrollable list of checkboxes -------------------
            ttk.Label(body, text="Boreholes to export", font=bold).pack(anchor="w")
            box = ttk.Frame(body, relief="sunken", borderwidth=1)
            box.pack(fill="both", expand=True, pady=(4, 4))
            bg = ttk.Style().lookup("TFrame", "background")
            canvas = tk.Canvas(box, highlightthickness=0, borderwidth=0, background=bg)
            bar = ttk.Scrollbar(box, orient="vertical", command=canvas.yview)
            inner = ttk.Frame(canvas, padding=(8, 4))
            canvas.create_window((0, 0), window=inner, anchor="nw")
            canvas.configure(yscrollcommand=bar.set)

            # a BH id found in two folders is shown with its folder name
            ids = [g["bh"] for g in groups]
            self.vars = {}
            for row, g in enumerate(groups):
                name = g["bh"]
                if ids.count(g["bh"]) > 1:
                    name += "  (%s)" % (os.path.basename(g["folder"]) or g["folder"])
                v = tk.BooleanVar(value=g["key"] not in unselected)
                self.vars[g["key"]] = v
                ttk.Checkbutton(inner, text=name, variable=v,
                                command=self.refresh).grid(row=row, column=0,
                                                           sticky="w", padx=(0, 18))
                ttk.Label(inner, foreground="#555",
                          text="  ·  ".join(bd.pdf_file_label(t) for t in g["targets"])
                          ).grid(row=row, column=1, sticky="w")

            inner.update_idletasks()
            row_h = inner.winfo_reqheight() / max(1, len(groups))
            shown = min(len(groups), self.MAX_ROWS)
            canvas.configure(width=max(inner.winfo_reqwidth(), 420),
                             height=int(row_h * shown) + 8,
                             scrollregion=(0, 0, inner.winfo_reqwidth(),
                                           inner.winfo_reqheight()))
            canvas.pack(side="left", fill="both", expand=True)
            if len(groups) > shown:
                bar.pack(side="right", fill="y")
                self._wheel = lambda e: canvas.yview_scroll(
                    -1 if (getattr(e, "delta", 0) > 0 or e.num == 4) else 1, "units")
                for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                    d.bind_all(seq, self._wheel)

            row = ttk.Frame(body)
            row.pack(fill="x")
            ttk.Button(row, text="Select all",
                       command=lambda: self.set_all(True)).pack(side="left")
            ttk.Button(row, text="Select none",
                       command=lambda: self.set_all(False)).pack(side="left", padx=6)
            self.count = ttk.Label(row, foreground="#555")
            self.count.pack(side="right")

            # --- merging ------------------------------------------------------
            ttk.Separator(body, orient="horizontal").pack(fill="x", pady=10)
            self.merge_var = tk.BooleanVar(value=merge)
            ttk.Checkbutton(body, text="Merge each borehole's PDFs into BH-X.pdf",
                            variable=self.merge_var,
                            command=self.refresh).pack(anchor="w")
            ttk.Label(body, text="Contents of BH-X.pdf, first to last:"
                      ).pack(anchor="w", padx=(22, 0), pady=(4, 2))
            # one row per type: tick to include, arrows to change the order
            self.order = [k for k in order if k in bd.PDF_KINDS]
            self.order += [k for k in bd.PDF_KINDS if k not in self.order]
            self.order_box = ttk.Frame(body)
            self.order_box.pack(anchor="w", padx=(22, 0))
            self.kind_vars, self.kind_rows = {}, {}
            for k in self.order:
                r = ttk.Frame(self.order_box)
                v = tk.BooleanVar(value=k in kinds)
                cb = ttk.Checkbutton(r, variable=v, width=14, command=self.refresh)
                up = ttk.Button(r, text="\u25b2", width=3,
                                command=lambda k=k: self.move(k, -1))
                down = ttk.Button(r, text="\u25bc", width=3,
                                  command=lambda k=k: self.move(k, +1))
                cb.pack(side="left")
                up.pack(side="left")
                down.pack(side="left", padx=(2, 0))
                self.kind_vars[k] = v
                self.kind_rows[k] = (r, cb, up, down)
            self.default_btn = ttk.Button(body, text="Default order",
                                          command=self.default_order)
            self.default_btn.pack(anchor="w", padx=(22, 0), pady=(4, 0))
            ttk.Label(body, foreground="#555", wraplength=560, justify="left",
                      text="Each selected borehole still gets its own PDF per workbook in "
                           "the output folder. BH-X.pdf goes to the merged folder and "
                           "holds the ticked types in the order above: GSA files by "
                           "number, UCT files by sample number."
                      ).pack(anchor="w", pady=(6, 0))
            self._layout_order()

            # --- buttons ------------------------------------------------------
            ttk.Separator(body, orient="horizontal").pack(fill="x", pady=10)
            btns = ttk.Frame(body)
            btns.pack(fill="x")
            ttk.Button(btns, text="Cancel", command=self.cancel).pack(side="right")
            self.ok_btn = ttk.Button(btns, text="Export", command=self.ok)
            self.ok_btn.pack(side="right", padx=(0, 6))
            d.bind("<Escape>", lambda e: self.cancel())
            d.bind("<Return>", lambda e: self.ok())
            self.refresh()

            # centred over the main window, modal
            d.update_idletasks()
            x = parent.winfo_rootx() + max(0, (parent.winfo_width() - d.winfo_reqwidth()) // 2)
            y = parent.winfo_rooty() + max(0, (parent.winfo_height() - d.winfo_reqheight()) // 3)
            d.geometry("+%d+%d" % (x, y))
            d.grab_set()
            self.ok_btn.focus_set()
            parent.wait_window(d)

        def _layout_order(self):
            """Show the type rows in the current order, numbered, with the arrows
            that cannot move a row any further greyed out."""
            for r, *_ in self.kind_rows.values():
                r.pack_forget()
            last = len(self.order) - 1
            for i, k in enumerate(self.order):
                r, cb, up, down = self.kind_rows[k]
                name = bd.PDF_KIND_NAMES[k]
                cb.config(text="%d. %s" % (i + 1, name[:1].upper() + name[1:]))
                r.pack(anchor="w", pady=1)
                up.state(["disabled"] if i == 0 else ["!disabled"])
                down.state(["disabled"] if i == last else ["!disabled"])
            if hasattr(self, "ok_btn"):      # not yet while the window is built
                self.refresh()

        def move(self, kind, step):
            i = self.order.index(kind)
            j = i + step
            if 0 <= j < len(self.order):
                self.order[i], self.order[j] = self.order[j], self.order[i]
                self._layout_order()

        def default_order(self):
            self.order = list(bd.PDF_KINDS)
            self._layout_order()

        def refresh(self):
            """Update the count, the merge-type rows and whether Export is allowed."""
            n = sum(v.get() for v in self.vars.values())
            merge = self.merge_var.get()
            last = len(self.order) - 1
            for i, k in enumerate(self.order):
                _r, cb, up, down = self.kind_rows[k]
                cb.state(["!disabled"] if merge else ["disabled"])
                up.state(["!disabled"] if merge and i > 0 else ["disabled"])
                down.state(["!disabled"] if merge and i < last else ["disabled"])
            self.default_btn.state(
                ["!disabled"] if merge and self.order != list(bd.PDF_KINDS) else ["disabled"])
            if n == 0:
                text, ok = "Select at least one borehole", False
            elif merge and not any(v.get() for v in self.kind_vars.values()):
                text, ok = "Tick a type to merge, or untick merging", False
            else:
                text, ok = "%d of %d selected" % (n, len(self.vars)), True
            self.count.config(text=text)
            self.ok_btn.state(["!disabled"] if ok else ["disabled"])

        def set_all(self, value):
            for v in self.vars.values():
                v.set(value)
            self.refresh()

        def ok(self):
            if self.ok_btn.instate(["disabled"]):
                return
            self.result = ([k for k, v in self.vars.items() if v.get()],
                           self.merge_var.get(),
                           [k for k in self.order if self.kind_vars[k].get()],
                           list(self.order))
            self._close()

        def cancel(self):
            self.result = None
            self._close()

        def _close(self):
            for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                self.win.unbind_all(seq)
            self.win.grab_release()
            self.win.destroy()

    class App:
        def __init__(self, root):
            self.root = root
            root.title("Soil Investigation \u2014 Excel Tools  (v%s)" % VERSION)
            root.geometry("900x690")
            root.minsize(820, 590)

            # ------------------------------------------------------------------
            # Shared header: the folders every job reads from / writes to.
            # Kept outside the tabs on purpose - one place to set them, so an
            # inactive tab can never be hiding a stale folder.
            #   Search  - where the workbooks are (and one level of subfolders)
            #   Output  - working files: individual PDFs, CSVs, optional .db
            #   Merged  - the merged results: BH-X.pdf and the summary CSV,
            #             by default next to the exe, outside the borehole folders
            # ------------------------------------------------------------------
            top = ttk.Frame(root, padding=(12, 10, 12, 2))
            top.pack(fill="x")
            title = ttk.Frame(top)
            title.pack(fill="x")
            ttk.Label(title, text="Soil Investigation \u2014 Excel Tools",
                      font=("Segoe UI", 11, "bold")).pack(side="left")
            ttk.Label(title, text="v" + VERSION,
                      foreground="#555").pack(side="right")

            folders = ttk.Frame(top)
            folders.pack(fill="x", pady=(6, 0))
            folders.columnconfigure(1, weight=1)
            self.dir_var = tk.StringVar(value=bd.get_base_dir())
            self.out_var = tk.StringVar(value=bd.default_out_dir())
            self.merged_var = tk.StringVar(value=bd.default_merged_dir())
            for r, (label, var) in enumerate((("Search folder:", self.dir_var),
                                              ("Output folder:", self.out_var),
                                              ("Merged folder:", self.merged_var))):
                ttk.Label(folders, text=label).grid(row=r, column=0, sticky="w",
                                                    pady=(0 if r == 0 else 6, 0))
                ttk.Entry(folders, textvariable=var).grid(
                    row=r, column=1, sticky="ew", padx=6, pady=(0 if r == 0 else 6, 0))
                ttk.Button(folders, text="Browse\u2026",
                           command=lambda v=var: self.on_browse(v)
                           ).grid(row=r, column=2, pady=(0 if r == 0 else 6, 0))
            # The .db files are optional working files of the output folder, so
            # the switch sits on that row and applies to every build.
            self.db_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(folders, text="Also write .db files",
                            variable=self.db_var).grid(row=1, column=3, sticky="w",
                                                       padx=(10, 0), pady=(6, 0))

            # ------------------------------------------------------------------
            # One tab per job, so an option always sits next to the button it
            # actually affects.
            # ------------------------------------------------------------------
            nb = ttk.Notebook(root)
            nb.pack(fill="x", padx=12, pady=(10, 4))
            self.nb = nb

            # --- Database -----------------------------------------------------
            tab = ttk.Frame(nb, padding=(14, 12))
            ttk.Label(tab, text="Reads the lab workbooks and writes to the output folder:",
                      foreground="#555").pack(anchor="w")
            ttk.Label(tab,
                      text="soil_samples_by_depth.csv  \u00b7  cell_map.csv  "
                           "(+ soil_investigation.db  \u00b7  schema.sql with "
                           "'Also write .db files')",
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
            ttk.Label(tab, text="Converts workbooks to PDF, one per workbook, into the "
                                "output folder:",
                      foreground="#555").pack(anchor="w")
            types_grid = ttk.Frame(tab)     # a grid, so the arrows line up in any font
            types_grid.pack(anchor="w", pady=(4, 0))
            for r, (pattern, what) in enumerate((
                    ("BH-X - Boring Log.xlsx", "every sheet"),
                    ("BH-X - GSA<k>.xlsx", "the GRAPH sheet only"),
                    ("BH-X - UCT ROCK cs-<n>.xlsx", "the graph sheet only"))):
                ttk.Label(types_grid, text="\u2022  " + pattern,
                          foreground="#555").grid(row=r, column=0, sticky="w")
                ttk.Label(types_grid, text="\u2192  " + what,
                          foreground="#555").grid(row=r, column=1, sticky="w", padx=(12, 0))
            ttk.Label(tab,
                      text="Each borehole's PDFs (same folder + BH id) can then be merged into "
                           "'BH-X.pdf' in the merged folder - by default boring log, then "
                           "GSA1, GSA2, ..., then UCT by sample number.",
                      foreground="#555", wraplength=WRAP,
                      justify="left").pack(anchor="w", pady=(6, 0))
            ttk.Label(tab,
                      text="Export PDF… finds the workbooks first, then asks which "
                           "boreholes to export and what the merged PDFs contain, in "
                           "which order.",
                      foreground="#555", wraplength=WRAP,
                      justify="left").pack(anchor="w", pady=(6, 0))
            # the dialog's last choices, offered again next time
            self._pdf_merge = True
            self._pdf_kinds = list(bd.PDF_KINDS)
            self._pdf_order = list(bd.PDF_KINDS)    # default: boring log, GSA, UCT
            self._pdf_unselected = set()       # (folder, BH) keys left unticked
            self.export_btn = ttk.Button(tab, text="Export PDF…", command=self.on_export)
            self.export_btn.pack(anchor="w", pady=(10, 0))
            nb.add(tab, text="  Export PDF  ")

            # --- Boring Log ---------------------------------------------------
            tab = ttk.Frame(nb, padding=(14, 12))

            # two independent products, each with its own action
            ttk.Label(tab, text="Boring log only",
                      font=("Segoe UI", 9, "bold")).pack(anchor="w")
            ttk.Label(tab,
                      text="Reads only 'BH-X - Boring Log.xlsx' \u2192 "
                           "boring_log_samples.csv (+ boring_log.db) in the output folder",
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
                      text="GSA + the boring log \u2192 '%s' in the merged folder"
                           % bd.OUT_MERGED_CSV,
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
                      text="plain: soil_samples_by_depth.csv fills GSA blanks from the "
                           "NMC/LLPL workbooks (real changes).\nmerged: the summary CSV in "
                           "the merged folder matches GSA, so it only writes cells you edited.",
                      foreground="#555", wraplength=WRAP,
                      justify="left").pack(anchor="w", padx=(8, 0), pady=(0, 8))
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
                                       command=lambda: self.on_open(self.out_var))
            self.open_btn.pack(side="right")
            ttk.Button(bar, text="Open Merged Folder",
                       command=lambda: self.on_open(self.merged_var)
                       ).pack(side="right", padx=(0, 6))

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

        def on_browse(self, var):
            d = filedialog.askdirectory(initialdir=var.get() or bd.get_base_dir())
            if d:
                var.set(d)

        def _merged_dir(self):
            return self.merged_var.get() or bd.default_merged_dir()

        def on_build(self):
            include = [t for t, v in self.inc_vars.items() if v.get()]
            if not include:
                self.append("Select at least one test to include.")
                return
            self.build_btn.config(state="disabled")
            self.status.config(text="Building\u2026")
            self.append("Building\u2026\n")
            threading.Thread(target=self._worker,
                             args=(include, self.out_var.get(), self.db_var.get()),
                             daemon=True).start()

        def _worker(self, include, out_dir, write_db):
            try:
                text, db_path = bd.run(self.dir_var.get(), include=include,
                                       out_dir=out_dir, write_db=write_db)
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

        def on_open(self, var):
            d = var.get() or (bd.default_merged_dir() if var is self.merged_var
                              else bd.default_out_dir())
            if not os.path.isdir(d):
                self.append("Folder does not exist yet: %s" % d)
                return
            try:
                os.startfile(d)
            except Exception as e:
                self.append("Could not open folder: %s" % e)

        def on_export(self):
            # Find the workbooks first, then let the user choose before exporting.
            base = self.dir_var.get() or bd.get_base_dir()
            groups = bd.pdf_borehole_groups(base)
            if not groups:
                self.append(bd.NO_PDF_TARGETS % base + "\n")
                return
            dlg = PdfExportDialog(self.root, base, groups, self._pdf_unselected,
                                  self._pdf_merge, self._pdf_kinds, self._pdf_order)
            if dlg.result is None:
                self.append("PDF export cancelled.\n")
                return
            keys, merge, kinds, order = dlg.result
            found = {g["key"] for g in groups}
            self._pdf_unselected = (self._pdf_unselected - found) | (found - set(keys))
            self._pdf_merge, self._pdf_kinds, self._pdf_order = merge, kinds, order

            self.export_btn.config(state="disabled")
            self.status.config(text="Exporting\u2026")
            self.append("Exporting PDF\u2026\n")
            threading.Thread(target=self._export_worker,
                             args=(base, self.out_var.get(), keys, merge, kinds,
                                   self._merged_dir()),
                             daemon=True).start()

        def _export_worker(self, base, out_dir, keys, merge, kinds, merged_dir):
            try:
                text = bd.export_pdf(base, out_dir=out_dir, merge=merge,
                                     boreholes=keys, merge_kinds=kinds,
                                     merged_dir=merged_dir)
                result = ("ok", text)
            except Exception:
                result = ("err", traceback.format_exc())
            self.root.after(0, self._export_done, result)

        def _export_done(self, result):
            status, text = result
            self.append(text)
            self.status.config(text="Done" if status == "ok" else "Failed")
            self.export_btn.config(state="normal")
            if status == "ok":
                self.open_btn.config(state="normal")

        def on_boring_log(self):
            self.bl_btn.config(state="disabled")
            self.status.config(text="Extracting\u2026")
            self.append("Extracting boring-log N-values\u2026\n")
            threading.Thread(target=self._bl_worker,
                             args=(self.dir_var.get(), self.out_var.get(),
                                   self.db_var.get()),
                             daemon=True).start()

        def _bl_worker(self, base_dir, out_dir, write_db):
            try:
                text, csv_path = bd.build_boring_log(base_dir, out_dir=out_dir,
                                                     write_db=write_db)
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
                             args=(self.dir_var.get(), self.out_var.get(),
                                   self.db_var.get(), self._merged_dir()),
                             daemon=True).start()

        def _merge_worker(self, base_dir, out_dir, write_db, merged_dir):
            try:
                text, csv_path = bd.build_merged(base_dir, out_dir=out_dir,
                                                 write_db=write_db,
                                                 merged_dir=merged_dir)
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
                return os.path.join(self._merged_dir(), bd.OUT_MERGED_CSV)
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
