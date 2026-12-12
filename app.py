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
                       and UCT (graph sheet only) workbooks to PDF in the output
                       folder instead of building, then merges each borehole's PDFs
                       into 'BH-X.pdf' in the merged folder. Pass --no-merge-pdf to
                       keep only the individual PDFs, --boreholes BH-01,BH-07 to
                       export only those boreholes, and --merge-include
                       boring,gsa,uct to choose what the merged PDFs hold, in that
                       order (the default order).
                       (In the GUI, Export PDF... asks for the same choices, then
                       shows the export's progress per borehole in its tab, with
                       Re-export failed for the workbooks that did not export.)
Run --cli --apply-csv  -> pushes the edited CSV back into the GSA workbooks
                       (optional: --dry-run, --csv <path>, --out <folder>).
In the GUI the **Boring Log** tab has two independent actions:

* **Extract Boring Log N-Values** — reads only `BH-X - Boring Log.xlsx` and writes
  `boring_log_samples.csv` + `boring_log.db`.
* **Merge Boring Log with GSA** — merges the GSA workbooks with the boring logs and
  writes `Summary of Field and Laboratory Test Results.xlsx` to the merged folder:
  the summary table, the NMC / LLPL / GSA test count per borehole, and weighing
  factors for the actual vs target test cost (+ `merged_soil_investigation.db` to
  the output folder with --db). Once the workbook exists, merging again replaces
  only its Summary sheet; the cost sheet is left as it is.

Run --cli --boring-log -> extracts the SPT N-values from 'BH-X - Boring Log.xlsx'
                       into boring_log_samples.csv + boring_log.db (separate
                       from the NMC/LLPL/GSA database).
Run --cli --merge-gsa  -> merges the GSA workbooks with the boring logs into
                       'Summary of Field and Laboratory Test Results.xlsx'.

Outputs are written to the output folder (default '<exe folder>/Soil Data'), except
the merged results - the 'BH-X.pdf' files and the summary workbook - which go to the
merged folder (default: the exe's own folder, next to the borehole folders).
"""

import os
import queue
import sys
import threading
import time
import traceback

import tkinter as tk
import tkinter.font
from tkinter import filedialog, messagebox, scrolledtext, ttk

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

    class PdfProgressView(ttk.Frame):
        """The Export PDF tab during and after an export: what Excel is doing now,
        counts and a progress bar, then one row per borehole with a label per
        workbook (waiting / exporting / done / sheet left out / failed) and its
        merged PDF. A problem is explained in plain words under its borehole; the
        text report is behind 'Show details'.

        Fed by export_pdf's progress events (see bd.export_pdf): begin(), then
        event() for each, then finish().
        """
        WHITE, ACTIVE = "#ffffff", "#f2f6fd"
        BLUE, AMBER, RED, GREY = "#1d4ea3", "#a15c00", "#9b1c1c", "#555b63"
        # workbook state: (symbol, background, border, text colour)
        STATES = {
            "queued": ("\u25cb", "#ffffff", "#c3c7cd", "#555b63"),
            "running": ("\u25d0", "#ffffff", "#2563c9", "#1d4ea3"),
            "done": ("\u2713", "#eaf0fb", "#c3d3f1", "#1d4ea3"),
            "partial": ("\u26a0", "#fff3dd", "#e9b866", "#7a4300"),
            "failed": ("\u2715", "#fbe9e7", "#e3a299", "#8f1d18"),
        }
        BAR = {"done": "#2563c9", "partial": "#f0a531", "failed": "#7a1515",
               "running": "#9dbcf0"}
        SPIN = "\u25d0\u25d3\u25d1\u25d2"
        STOPPED = "the export stopped before this workbook was done"
        BH_W, MERGED_W = 96, 300           # fixed widths of the outer columns

        def __init__(self, parent, on_export, on_retry, on_open):
            super().__init__(parent)
            self.on_open = on_open
            self.rows, self.files, self.keys = {}, {}, []
            self.running = False
            self._spin = 0
            self.font = tk.font.nametofont("TkDefaultFont").actual()
            self.bold = (self.font["family"], self.font["size"], "bold")

            # --- what is happening, the counts and the bar ---------------------
            head = ttk.Frame(self)
            head.pack(fill="x")
            big = (self.font["family"], self.font["size"] + 2)
            # the counts are packed first: in a narrow window the end of the
            # title gives way, not the counts
            counts = ttk.Frame(head)
            counts.pack(side="right")
            self.icon = ttk.Label(head, font=big, width=2)
            self.icon.pack(side="left")
            self.title = ttk.Label(head, font=big)
            self.title.pack(side="left")
            self.name = ttk.Label(head, font=(big[0], big[1], "bold"))
            self.name.pack(side="left")
            self.after_name = ttk.Label(head, font=big)
            self.after_name.pack(side="left")
            self.count = {}
            for key, sym, colour in (("done", "\u2713", "#2563c9"),
                                     ("partial", "\u26a0", self.AMBER),
                                     ("failed", "\u2715", self.RED),
                                     ("merged", "", None)):
                if sym:
                    ttk.Label(counts, text=sym, foreground=colour).pack(side="left",
                                                                         padx=(14, 3))
                self.count[key] = ttk.Label(counts, foreground="#3d434a")
                self.count[key].pack(side="left", padx=(0 if sym else 14, 0))
            barrow = ttk.Frame(self)
            barrow.pack(fill="x", pady=(6, 0))
            self.eta = ttk.Label(barrow, foreground="#3d434a")
            self.eta.pack(side="right", padx=(12, 0))
            bg = ttk.Style().lookup("TFrame", "background") or "#f0f0f0"
            self.bar = tk.Canvas(barrow, height=10, highlightthickness=0, borderwidth=0,
                                 background=bg)
            self.bar.pack(side="left", fill="x", expand=True)
            self.bar.bind("<Configure>", lambda e: self._draw_bar())

            # --- bottom row (packed before the list, so the list shrinks) -------
            self.bottom = ttk.Frame(self)
            self.bottom.pack(side="bottom", fill="x", pady=(8, 0))
            self.toggle = ttk.Button(self.bottom, command=self.toggle_details)
            self.toggle.pack(side="left")
            ttk.Label(self.bottom, text="the full report, as text",
                      foreground=self.GREY).pack(side="left", padx=8)
            self.export_btn = ttk.Button(self.bottom, text="Export PDF\u2026",
                                         command=on_export)
            self.export_btn.pack(side="right")
            self.retry_btn = ttk.Button(self.bottom, text="Re-export failed",
                                        command=on_retry)
            self.retry_btn.pack(side="right", padx=(0, 6))
            self.details = ttk.Frame(self)        # shown under the bottom row
            self.log = scrolledtext.ScrolledText(self.details, wrap="none", height=6,
                                                 font=("Consolas", 9), state="disabled")
            hbar = ttk.Scrollbar(self.details, orient="horizontal", command=self.log.xview)
            self.log.configure(xscrollcommand=hbar.set)
            hbar.pack(side="bottom", fill="x")
            self.log.pack(fill="both", expand=True)
            self._details_open = False
            self.toggle.config(text="\u25b8  Show details")

            # --- the boreholes: a white list that scrolls ----------------------
            box = tk.Frame(self, background="#c9ccd1")
            box.pack(fill="both", expand=True, pady=(10, 0))
            inside = tk.Frame(box, background=self.WHITE)
            inside.pack(fill="both", expand=True, padx=1, pady=1)
            area = tk.Frame(inside, background=self.WHITE)
            vbar = ttk.Scrollbar(area, orient="vertical")
            hdr = tk.Frame(inside, background="#f3f4f6")
            hdr.pack(fill="x", padx=(0, vbar.winfo_reqwidth()))
            self._columns(hdr)
            for c, text in enumerate(("Borehole", "Workbooks \u2192 PDF  (output folder)",
                                      "Merged PDF  (merged folder)")):
                tk.Label(hdr, text=text, background="#f3f4f6", foreground="#3d434a",
                         font=self.bold, anchor="w").grid(
                    row=0, column=c, sticky="w", pady=4, padx=(10, 6) if c == 0 else
                    (0, 0) if c == 1 else (6, 10))
            tk.Frame(inside, height=1, background="#e1e4e8").pack(fill="x")
            area.pack(fill="both", expand=True)
            self.canvas = tk.Canvas(area, highlightthickness=0, borderwidth=0,
                                    background=self.WHITE, height=40)
            vbar.configure(command=self.canvas.yview)
            self.canvas.configure(yscrollcommand=vbar.set)
            vbar.pack(side="right", fill="y")
            self.canvas.pack(side="left", fill="both", expand=True)
            self.inner = tk.Frame(self.canvas, background=self.WHITE)
            self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
            self.inner.bind("<Configure>", lambda e: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")))
            self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(
                self._win, width=e.width))
            wheel = lambda e: self.canvas.yview_scroll(
                -1 if (getattr(e, "delta", 0) > 0 or e.num == 4) else 1, "units")
            seqs = ("<MouseWheel>", "<Button-4>", "<Button-5>")
            self.canvas.bind("<Enter>", lambda e: [self.bind_all(s, wheel) for s in seqs])
            self.canvas.bind("<Leave>", lambda e: [self.unbind_all(s) for s in seqs])
            self._update_buttons()

        # ---- layout helpers ---------------------------------------------------
        def _columns(self, f):
            f.columnconfigure(0, minsize=self.BH_W)
            f.columnconfigure(1, weight=1)
            f.columnconfigure(2, minsize=self.MERGED_W)

        def _label(self, parent, text, fg="#1f2328", bold=False, **kw):
            return tk.Label(parent, text=text, foreground=fg, background=parent["background"],
                            font=self.bold if bold else None, anchor="w", justify="left", **kw)

        def _clear(self, w):
            for c in w.winfo_children():
                c.destroy()

        def toggle_details(self):
            self._details_open = not self._details_open
            if self._details_open:
                self.details.pack(side="bottom", fill="x", pady=(6, 0), before=self.bottom)
                self.toggle.config(text="\u25be  Hide details")
                self.log.see("end")
            else:
                self.details.pack_forget()
                self.toggle.config(text="\u25b8  Show details")

        def _log(self, line):
            self.log.configure(state="normal")
            self.log.insert("end", line + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")

        # ---- one run ------------------------------------------------------------
        def begin(self, again):
            """A new export (again=False: the list is rebuilt from its plan) or a
            re-export of the failed workbooks (again=True: their rows update)."""
            self.running, self.again, self.planned = True, again, False
            self.t0, self.run_total, self.run_done = time.time(), 0, 0
            self.log.configure(state="normal")
            if again:
                self.log.insert("end", "\n")
            else:
                self.log.delete("1.0", "end")
                self.rows, self.files, self.keys = {}, {}, []
                self._clear(self.inner)
            self.log.configure(state="disabled")
            self._set_title("\u25d0", "#2563c9", "Looking for the workbooks\u2026", "", "")
            self.eta.config(text="")
            self._refresh()

        def event(self, ev):
            kind = ev["event"]
            if kind == "log":
                self._log(ev["line"])
            elif kind == "plan":
                self._plan(ev)
            elif kind == "file":
                f = self.files.get(ev["path"])
                if f is None:
                    return
                f["state"] = ev["state"]
                f["skipped"] = ev.get("skipped") or []
                f["error"] = ev.get("error", "")
                row = self.rows[f["key"]]
                if ev["state"] == "running":
                    self._set_active(row)
                    self._show(row)
                    self._set_title(self.SPIN[self._spin], "#2563c9", "Exporting  ",
                                    f["name"], "")
                else:
                    self.run_done += 1
                self._render_chips(row)
                self._render_problems(row)
                self._refresh()
            elif kind == "merge":
                row = self.rows.get(ev["key"])
                if row is None:
                    return
                row["merge"] = dict(ev)
                self._render_merge(row)
                self._render_problems(row)
                self._refresh()

        def _plan(self, ev):
            self.run_total, self.planned = ev["total"], True
            known = all(b["key"] in self.rows and all(f["path"] in self.files for f in b["files"])
                        for b in ev["boreholes"])
            if not (self.again and known):          # a new list
                self.rows, self.files, self.keys = {}, {}, []
                self._clear(self.inner)
                for b in ev["boreholes"]:
                    self._add_row(b)
            for b in ev["boreholes"]:
                row = self.rows[b["key"]]
                for fp in b["files"]:
                    if fp["export"]:
                        self.files[fp["path"]].update(state="queued", skipped=[], error="")
                row["merge"] = self._merge_plan(b, ev["merge"])
                self._render_chips(row)
                self._render_merge(row)
                self._render_problems(row)
            self._refresh()

        def _merge_plan(self, b, merging):
            if not merging:
                return dict(state="off")
            if b["to_merge"] < 2:
                return dict(state="none", reason="1 PDF" if b["to_merge"] else
                            "no PDF of the chosen types")
            return dict(state="waiting", n=b["to_merge"])

        def _add_row(self, b):
            f = tk.Frame(self.inner, background=self.WHITE)
            f.pack(fill="x")
            self._columns(f)
            row = dict(key=b["key"], name=b["name"], merged=b["merged"], frame=f,
                       files=[fp["path"] for fp in b["files"]])
            row["bh"] = self._label(f, b["name"], bold=True, wraplength=self.BH_W - 14)
            row["bh"].grid(row=0, column=0, sticky="w", padx=(10, 4), pady=6)
            row["chips"] = tk.Frame(f, background=self.WHITE)
            row["chips"].grid(row=0, column=1, sticky="ew", pady=3)
            row["chips"].bind("<Configure>", lambda e, r=row: self._flow(r))
            row["mcell"] = tk.Frame(f, background=self.WHITE)
            row["mcell"].grid(row=0, column=2, sticky="ew", padx=(6, 10), pady=3)
            row["probs"] = tk.Frame(f, background=self.WHITE)
            row["probs"].grid(row=1, column=1, columnspan=2, sticky="ew", padx=(0, 10))
            tk.Frame(self.inner, height=1, background="#eceef1").pack(fill="x")
            row["chip_w"], row["lines"], row["flow_w"] = [], [], 0
            for fp in b["files"]:
                self.files[fp["path"]] = dict(fp, key=b["key"], state="queued",
                                              skipped=[], error="")
            self.rows[b["key"]] = row
            self.keys.append(b["key"])

        def _set_active(self, active):
            for row in self.rows.values():
                bg = self.ACTIVE if row is active else self.WHITE
                if row["frame"]["background"] != bg:
                    self._paint(row["frame"], bg)

        def _show(self, row):
            """Scroll the list so that the borehole being exported is in view."""
            self.inner.update_idletasks()
            total = max(1, self.inner.winfo_height())
            top = row["frame"].winfo_y()
            bottom = top + row["frame"].winfo_height()
            first, last = self.canvas.yview()
            if top < first * total or bottom > last * total:
                self.canvas.yview_moveto(max(0.0, (top - 4) / total))

        def _paint(self, w, bg):
            """Give a row and everything on its white background a new background."""
            if hasattr(w, "st"):                # a workbook label keeps its colour
                return
            if isinstance(w, (tk.Frame, tk.Label)) and w["background"] in (self.WHITE, self.ACTIVE):
                w.configure(background=bg)
            for c in w.winfo_children():
                self._paint(c, bg)

        # ---- one row's three cells -------------------------------------------
        def _render_chips(self, row):
            self._clear(row["chips"])
            row["chip_w"], row["lines"] = [], []
            for path in row["files"]:
                f = self.files[path]
                sym, bg, bd_, fg = self.STATES[f["state"]]
                if f["state"] == "running":
                    sym = self.SPIN[self._spin]
                chip = tk.Label(row["chips"], text="%s  %s" % (sym, f["label"]),
                                background=bg, foreground=fg, padx=6, pady=0,
                                font=self.bold if f["state"] == "running" else None,
                                highlightthickness=1, highlightbackground=bd_,
                                highlightcolor=bd_, borderwidth=0)
                chip.st = f["state"]          # marks it as a chip, too
                row["chip_w"].append(chip)
            row["flow_w"] = 0
            self._flow(row)

        def _flow(self, row):
            """Lay the workbook labels out left to right, wrapping to a new line
            when the column is full."""
            width = row["chips"].winfo_width()
            if width <= 1:
                width = 380
            if width == row["flow_w"] and row["chip_w"] and row["chip_w"][0].winfo_manager():
                return
            row["flow_w"] = width
            # one frame per line: a grid would share column widths between the
            # lines and cut off a long label such as 'UCT cs-1 (1.00-2.00)'
            for line in row["lines"]:
                line.destroy()
            row["lines"], x = [], 0
            for chip in row["chip_w"]:
                w = chip.winfo_reqwidth() + 6
                if not row["lines"] or (x and x + w > width):
                    line = tk.Frame(row["chips"], background=row["chips"]["background"])
                    line.pack(anchor="w")
                    row["lines"].append(line)
                    x = 0
                chip.pack(in_=row["lines"][-1], side="left", padx=(0, 6), pady=3)
                chip.lift()                     # above its line frame, made after it
                x += w

        def _render_merge(self, row):
            cell = row["mcell"]
            self._clear(cell)
            m = row["merge"]
            st = m["state"]
            if st == "done":
                ok = not m.get("without")
                self._label(cell, "\u2713" if ok else "\u26a0",
                            fg="#2563c9" if ok else self.AMBER).pack(side="left")
                self._label(cell, os.path.basename(m["path"]), bold=True).pack(
                    side="left", padx=(4, 6))
                note = "%d pages" % m["pages"]
                if not ok:
                    note += ", no " + ", ".join(m["without"])
                self._label(cell, note, fg=self.GREY if ok else "#7a4300",
                            wraplength=150).pack(side="left")
                ttk.Button(cell, text="Open", width=6,
                           command=lambda p=m["path"]: self.on_open(p)).pack(side="right")
            elif st == "failed":
                self._label(cell, "\u2715", fg=self.RED).pack(side="left")
                self._label(cell, row["merged"], bold=True).pack(side="left", padx=(4, 6))
                self._label(cell, "not merged", fg="#8f1d18").pack(side="left")
            else:
                text = {"off": "not merged (merging is off)",
                        "waiting": "merged once its %d workbooks are done" % m.get("n", 0),
                        "none": "%s, nothing to merge" % (
                            "only 1 PDF" if m.get("reason") == "1 PDF" else m.get("reason", ""))
                        }.get(st, "")
                if st == "waiting" and not self.running:
                    text = "not merged"
                self._label(cell, text, fg=self.GREY, wraplength=self.MERGED_W - 16
                            ).pack(side="left")

        def _problems(self, row):
            """(kind, title, text) for each thing to check in this borehole."""
            out = []
            m = row["merge"]
            without = m.get("without") or [] if m.get("state") == "done" else []
            for path in row["files"]:
                f = self.files[path]
                if f["error"] == self.STOPPED:  # the header explains it
                    continue
                pdf = os.path.basename(f["pdf"])
                if f["state"] == "partial":
                    names = ", ".join("'%s'" % s for s, _ in f["skipped"])
                    many = len(f["skipped"]) > 1
                    said = f["skipped"][0][1].strip().rstrip(".") if f["skipped"] else ""
                    out.append(("partial",
                                "Sheet%s %s left out of the %s PDF" % (
                                    "s" if many else "", names, f["label"]),
                                "Excel could not print %s (usually a blank leftover page or "
                                "a broken print area%s). The other sheets are in the PDF; "
                                "check %s in %s." % (
                                    "them" if many else "it",
                                    "; Excel said: %s" % said if said else "",
                                    "those sheets" if many else "that sheet", f["name"])))
                elif f["state"] == "failed":
                    err = f["error"].strip()
                    if "open in another program" in err:
                        title = "%s not exported: its PDF is open in another program" % f["label"]
                        text = "Close %s (a PDF viewer?), then use Re-export failed." % pdf
                    else:
                        title = "%s not exported" % f["label"]
                        text = "Excel said: %s. Fix it in %s, then use Re-export failed." % (
                            err.rstrip("."), f["name"])
                    if f["label"] in without:
                        text += " %s was merged without it." % os.path.basename(m["path"])
                    out.append(("failed", title, text))
            if m.get("state") == "failed":
                err = m.get("error", "")
                if "open in another program" in err:
                    text = ("It is open in another program (a PDF viewer?). Close it, "
                            "then use Re-export failed.")
                else:
                    text = "%s. Then use Re-export failed." % err.rstrip(".")
                out.append(("failed", "%s not merged" % row["merged"], text))
            return out

        def _render_problems(self, row):
            probs = row["probs"]
            self._clear(probs)
            problems = self._problems(row)
            # An emptied frame keeps its old height in Tk, so take it out of the
            # row while there is nothing to show (or the row keeps a blank gap).
            if not problems:
                probs.grid_remove()
                return
            probs.grid()
            for kind, title, text in problems:
                bg, bd_, sym, fg = (("#fdf1ef", "#ecb9b2", "\u2715", self.RED)
                                    if kind == "failed" else
                                    ("#fff8ea", "#efd3a0", "\u26a0", self.AMBER))
                box = tk.Frame(probs, background=bg, highlightthickness=1,
                               highlightbackground=bd_, highlightcolor=bd_)
                box.pack(fill="x", pady=(0, 6))
                self._label(box, sym, fg=fg).pack(side="left", anchor="n", padx=(8, 6),
                                                  pady=4)
                words = tk.Frame(box, background=bg)
                words.pack(side="left", fill="x", expand=True, pady=4, padx=(0, 8))
                self._label(words, title, bold=True, wraplength=560).pack(anchor="w")
                body = self._label(words, text, fg="#3d434a", wraplength=560)
                body.pack(anchor="w", fill="x")
                words.bind("<Configure>", lambda e, ws=words: [
                    c.configure(wraplength=max(200, e.width - 4)) for c in ws.winfo_children()])

        # ---- the header -----------------------------------------------------------
        def _set_title(self, sym, colour, before, name, after):
            self.icon.config(text=sym, foreground=colour)
            self.title.config(text=before)
            self.name.config(text=name)
            self.after_name.config(text=after)

        def tally(self):
            n = dict(done=0, partial=0, failed=0, running=0, queued=0)
            for f in self.files.values():
                n[f["state"]] += 1
            merges = [r["merge"] for r in self.rows.values()]
            n["merged"] = sum(m.get("state") == "done" for m in merges)
            n["to_merge"] = sum(m.get("state") in ("done", "failed", "waiting") for m in merges)
            n["merge_failed"] = sum(m.get("state") == "failed" for m in merges)
            return n

        def _refresh(self):
            n = self.tally()
            self.count["done"].config(text="%d exported" % (n["done"] + n["partial"]))
            self.count["partial"].config(text="%d sheet%s left out" % (
                n["partial"], "" if n["partial"] == 1 else "s"))
            self.count["failed"].config(text="%d failed" % (n["failed"] + n["merge_failed"]))
            self.count["merged"].config(
                text=("%d of %d merged" % (n["merged"], n["to_merge"])) if self.running
                else "%d merged" % n["merged"])
            if self.running:
                text = "%d of %d workbooks" % (min(self.run_done + 1, self.run_total),
                                               self.run_total) if self.run_total else ""
                if self.run_done and self.run_total > self.run_done:
                    per = (time.time() - self.t0) / self.run_done
                    text += "  \u00b7  about %s left" % _duration(
                        per * (self.run_total - self.run_done))
                self.eta.config(text=text)
            self._draw_bar()
            self._update_buttons()

        def _draw_bar(self):
            c = self.bar
            c.delete("all")
            w, h = c.winfo_width(), 10
            c.create_rectangle(0, 0, w, h, fill="#dfe3e8", outline="")
            files = [self.files[p] for k in self.keys for p in self.rows[k]["files"]]
            if not files or w <= 1:
                return
            x, step = 0.0, w / len(files)
            # done first, then the problems, then what is running - like the mockup
            for state in ("done", "partial", "failed", "running"):
                n = sum(f["state"] == state for f in files)
                if n:
                    c.create_rectangle(x, 0, x + n * step, h, fill=self.BAR[state], outline="")
                    x += n * step

        def failed(self):
            """(borehole keys, workbook paths) to export again: the failed workbooks,
            and the boreholes whose merged PDF failed."""
            paths = [p for p, f in self.files.items() if f["state"] == "failed"]
            keys = {self.files[p]["key"] for p in paths}
            keys |= {k for k, r in self.rows.items() if r["merge"].get("state") == "failed"}
            return [k for k in self.keys if k in keys], paths

        def _update_buttons(self):
            n = len(self.failed()[1]) + sum(r["merge"].get("state") == "failed"
                                            for r in self.rows.values())
            self.retry_btn.config(text="Re-export failed (%d)" % n if n else "Re-export failed")
            self.retry_btn.state(["!disabled"] if n and not self.running else ["disabled"])
            self.export_btn.state(["disabled"] if self.running else ["!disabled"])

        def tick(self):
            """Turn the spinner on the running workbook; called a few times a second."""
            self._spin = (self._spin + 1) % len(self.SPIN)
            sym = self.SPIN[self._spin]
            if self.icon.cget("text") in self.SPIN:
                self.icon.config(text=sym)
            for row in self.rows.values():
                for chip in row["chip_w"]:
                    if chip.st == "running":
                        chip.config(text=sym + chip.cget("text")[1:])

        def finish(self, status, text):
            """The run is over: `text` is the report (status 'ok') or the error."""
            self.running = False
            if status != "ok":
                # stopped by an error mid-way: what was not done counts as failed,
                # so Re-export failed picks it all up
                for f in self.files.values():
                    if f["state"] in ("running", "queued"):
                        f.update(state="failed", error=self.STOPPED)
            for row in self.rows.values():
                if row["merge"].get("state") == "waiting":
                    self._render_merge(row)
            self._set_active(None)
            for row in self.rows.values():
                self._render_chips(row)
                self._render_problems(row)
            took = _duration(time.time() - self.t0)
            n = self.tally()
            if status != "ok":
                self._log(text)
                self._set_title("\u2715", self.RED, "", "Export stopped",
                                "  \u2014  see the details below")
                if not self._details_open:
                    self.toggle_details()
            elif not self.planned:              # nothing to export, e.g. none found
                lines = text.strip().splitlines() or [""]
                self._log(text)
                self._set_title("\u26a0", self.AMBER, "",
                                lines[-1] if lines[0].startswith("===") else lines[0], "")
            else:
                trouble = [self.rows[k]["name"] for k in self.keys if self._problems(self.rows[k])]
                count = sum(len(self._problems(self.rows[k])) for k in self.keys)
                if count:
                    self._set_title("\u26a0", self.AMBER, "Finished  \u2014  ",
                                    "%d thing%s to check" % (count, "" if count == 1 else "s"),
                                    "  (%s)" % ", ".join(trouble[:3] + (["\u2026"] if len(trouble) > 3 else [])))
                else:
                    self._set_title("\u2713", "#2563c9", "Finished  \u2014  ",
                                    "everything exported", "")
            what = ("%d workbook%s exported again" % (self.run_total, "" if self.run_total == 1 else "s")
                    if self.again else "%d workbook%s" % (self.run_total, "" if self.run_total == 1 else "s"))
            self.eta.config(text="%s  \u00b7  %s" % (what, took) if self.files else took)
            self._refresh()
            return n

    def _duration(seconds):
        s = int(round(seconds))
        if s < 60:
            return "%d s" % max(s, 1)
        return "%d min %d s" % (s // 60, s % 60) if s < 600 else "%d min" % round(s / 60)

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
            #   Merged  - the merged results: BH-X.pdf and the summary workbook,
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
            self.pdf_view = None           # the Export PDF tab's progress view
            self._pdf_full = False         # Export PDF tab showing it, log pane hidden
            self._pdf_events = queue.Queue()
            self._pdf_last = None          # (base, out, merged, merge, kinds) of the last run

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
            self.pdf_tab = tab
            # The tab's description until the first export; from then on it shows
            # that export (PdfProgressView, made on first use).
            intro = self.pdf_intro = ttk.Frame(tab)
            intro.pack(fill="both", expand=True)
            ttk.Label(intro, text="Converts workbooks to PDF, one per workbook, into the "
                                "output folder:",
                      foreground="#555").pack(anchor="w")
            types_grid = ttk.Frame(intro)     # a grid, so the arrows line up in any font
            types_grid.pack(anchor="w", pady=(4, 0))
            for r, (pattern, what) in enumerate((
                    ("BH-X - Boring Log.xlsx", "every sheet"),
                    ("BH-X - GSA<k>.xlsx", "the GRAPH sheet only"),
                    ("BH-X - UCT ROCK / UDS / BASALT ... <sample>.xlsx",
                     "the graph sheet only"))):
                ttk.Label(types_grid, text="\u2022  " + pattern,
                          foreground="#555").grid(row=r, column=0, sticky="w")
                ttk.Label(types_grid, text="\u2192  " + what,
                          foreground="#555").grid(row=r, column=1, sticky="w", padx=(12, 0))
            ttk.Label(intro,
                      text="Each borehole's PDFs (same folder + BH id) can then be merged into "
                           "'BH-X.pdf' in the merged folder - by default boring log, then "
                           "GSA1, GSA2, ..., then UCT by sample number.",
                      foreground="#555", wraplength=WRAP,
                      justify="left").pack(anchor="w", pady=(6, 0))
            ttk.Label(intro,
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
            self.export_btn = ttk.Button(intro, text="Export PDF…", command=self.on_export)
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
                           % bd.OUT_MERGED_XLSX,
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
            ttk.Label(csvrow, text="Source:").pack(side="left")
            self.csv_src_var = tk.StringVar(value="plain")
            ttk.Radiobutton(csvrow, text="plain build",
                            value="plain", variable=self.csv_src_var).pack(side="left", padx=(8, 0))
            ttk.Radiobutton(csvrow, text="merged build (GSA + boring log)",
                            value="merged", variable=self.csv_src_var).pack(side="left", padx=(8, 0))
            ttk.Label(tab,
                      text="plain: soil_samples_by_depth.csv fills GSA blanks from the "
                           "NMC/LLPL workbooks (real changes).\nmerged: the Summary sheet of the "
                           "merged workbook matches GSA, so it only writes cells you edited.",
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
            logframe = self.logframe = ttk.Frame(root, padding=(12, 4, 12, 6))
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
            nb.bind("<<NotebookTabChanged>>", self._fit_tab)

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
                if self._pdf_full:             # the log pane is hidden on this tab
                    messagebox.showwarning("Export PDF", bd.NO_PDF_TARGETS % base,
                                           parent=self.root)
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

            self._start_pdf(base, self.out_var.get(), self._merged_dir(), keys,
                            merge, kinds)

        def on_retry_failed(self):
            """Export again what failed in the last export - the failed workbooks,
            and the merged PDFs that could not be written - with that export's
            folders and choices. The other PDFs are merged as they are."""
            if self._pdf_last is None or self.pdf_view is None:
                return
            keys, paths = self.pdf_view.failed()
            if not keys:
                return
            base, out_dir, merged_dir, merge, kinds = self._pdf_last
            self._start_pdf(base, out_dir, merged_dir, keys, merge, kinds, only=paths)

        def _start_pdf(self, base, out_dir, merged_dir, keys, merge, kinds, only=None):
            if self.pdf_view is None:
                self.pdf_intro.pack_forget()
                self.pdf_view = PdfProgressView(self.pdf_tab, self.on_export,
                                                self.on_retry_failed, self.open_path)
                self.pdf_view.pack(fill="both", expand=True)
                self._fit_tab()
            self._pdf_last = (base, out_dir, merged_dir, merge, kinds)
            self.export_btn.config(state="disabled")
            self.pdf_view.begin(again=only is not None)
            self.status.config(text="Exporting…")
            self.append("Exporting PDF…\n" if only is None else
                        "Exporting the failed PDFs again…\n")
            threading.Thread(target=self._export_worker,
                             args=(base, out_dir, keys, merge, kinds, merged_dir, only),
                             daemon=True).start()
            self._poll_pdf()

        def _export_worker(self, base, out_dir, keys, merge, kinds, merged_dir, only):
            # Tk may only be used from the main thread: the progress goes through a
            # queue that _poll_pdf empties, and the result is its last item.
            q = self._pdf_events
            try:
                text = bd.export_pdf(base, out_dir=out_dir, merge=merge,
                                     boreholes=keys, merge_kinds=kinds,
                                     merged_dir=merged_dir, only=only, progress=q.put)
                q.put({"event": "end", "status": "ok", "text": text})
            except Exception:
                q.put({"event": "end", "status": "err", "text": traceback.format_exc()})

        def _poll_pdf(self):
            view = self.pdf_view
            try:
                while True:
                    ev = self._pdf_events.get_nowait()
                    if ev["event"] == "end":
                        self._export_done(ev["status"], ev["text"])
                        return
                    view.event(ev)
                    if ev["event"] == "file":
                        self.status.config(text="Exporting…  %s" % view.eta.cget("text"))
            except queue.Empty:
                pass
            view.tick()
            self.root.after(150, self._poll_pdf)

        def _export_done(self, status, text):
            view = self.pdf_view
            view.finish(status, text)
            self.append(text)
            if status == "ok":
                n = view.tally()
                exported = n["done"] + n["partial"]
                fails = n["failed"] + n["merge_failed"]
                self.status.config(text="Done — %d exported%s" % (
                    exported, ", %d failed" % fails if fails else ""))
                self.open_btn.config(state="normal")
            else:
                self.status.config(text="Failed")
            self.export_btn.config(state="normal")

        def open_path(self, path):
            try:
                os.startfile(path)
            except Exception as e:
                self.status.config(text="Could not open %s: %s" % (os.path.basename(path), e))

        def _fit_tab(self, _event=None):
            """Once the Export PDF tab shows an export it takes the log pane's
            place too (its 'Show details' holds the report); the other tabs keep
            the shared log pane."""
            full = self.pdf_view is not None and self.nb.select() == str(self.pdf_tab)
            if full == self._pdf_full:
                return
            self._pdf_full = full
            if full:
                self.logframe.pack_forget()
                self.nb.pack_configure(fill="both", expand=True)
            else:
                self.nb.pack_configure(fill="x", expand=False)
                self.logframe.pack(fill="both", expand=True)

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
                return os.path.join(self._merged_dir(), bd.OUT_MERGED_XLSX)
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
