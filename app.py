"""Tally TB Builder - desktop window (tkinter).

Tab 1  Day Book Export : drop day books -> checked Parquet + CSV + Excel summary (start analysis)
Tab 2  Trial Balance   : drop day books + ledger lists -> checked trial balance
Tab 3  Internal Audit  : drop a TB Output folder (daybook / ledger / trial_balance Parquet) -> internal audit report
Tab 4  Outstanding     : drop the Tally bills exports (+ ledger.parquet) -> outstanding statement reconciled to the books
"""
import os
import queue
import sys
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

APP_DIR = Path(__file__).parent
CONFIG = APP_DIR / "subsidiaries.yaml"

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAVE_DND = True
except Exception:  # drag-and-drop add-on missing: buttons still work
    HAVE_DND = False

from tally_engine import APP_VERSION, Runner, detect, fmt_d, load_config
from ia_report import IARunner, expand_paths, file_dates, inspect_file, parse_date
from outstanding_report import OSRunner, expand_paths as os_expand_paths, inspect_file as os_inspect_file

ICON = {"PASS": "✔  PASS", "WARN": "⚠  CHECK", "FAIL": "✖  FAIL", "INFO": "ℹ  INFO"}
COLORS = {"PASS": "#C6EFCE", "WARN": "#FFEB9C", "FAIL": "#FFC7CE", "INFO": "#DDEBF7"}

MODES = {
    "daybook": dict(
        tab="  Day Book Export  ",
        step1="  1.  Drop the Tally DAY BOOK .txt files (ledger lists not needed)  ",
        hint="Drag day book files or a folder here",
        button="Export Day Books",
        ready=("#1E7B34", "Checks passed - day books exported"),
        warn=("#9C6500", "Day books exported - some items need a look (yellow)"),
        fail=("#9C0006", "Checks failed - NOTHING exported. See the red items."),
        open_xl="Open Summary (Excel)"),
    "tb": dict(
        tab="  Trial Balance  ",
        step1="  1.  Drop the Tally day book AND ledger list .txt files  ",
        hint="Drag day books + ledger lists (or their folder) here",
        button="Build Trial Balance",
        ready=("#1E7B34", "All checks passed - trial balance ready"),
        warn=("#9C6500", "Trial balance ready - some items need a look (yellow)"),
        fail=("#9C0006", "Checks failed - NO trial balance produced. See the red items."),
        open_xl="Open Excel"),
}

HELP = """How to use

DAY BOOK EXPORT tab - start analysing straight away
 0. The Tally TDL comes with the app: press 'Tally TDLs' (top right) - one file has every export.
    Big company: load the Fast TDL and use 'DDCO Export All (fast)' with 'One file per month', then
    drop all the monthly day book files together (a month with no vouchers is recognised and set aside).
 1. In Tally, export the Day Book (.txt) with the DDCO TDL.
 2. Drag the day book files (or their folder) onto the tab and press 'Export Day Books'.
 3. You get: a CSV (opens in Excel / Power BI), a Parquet file (for SQL) and an Excel summary
    by month, voucher type and ledger. Nothing is produced if the files fail the checks.
    Day books exported with 'DDCO Day Book CSV + Booking details' also carry Booking ID, Lead Pax,
    PAN, Started By and three UDF columns: they are added to the CSV / Parquet, and the summary
    gets a 'By Booking' sheet. Plain and booking day books can be dropped together.

TRIAL BALANCE tab - tie-out
 1. Export the Day Book(s) AND the Ledger list. The ledger list must start on the
    same day as the first day book (opening balances). With TDL v13, export the ledger
    list for the whole period (e.g. 1-Apr to 30-Sep) so every ledger's closing is
    checked against Tally.
 2. Drag all files onto the tab and press 'Build Trial Balance'.

Colours: green = good, yellow = worth a look (output still produced),
red = something is wrong with the files; nothing is produced until it is fixed.
The output folder is created next to the files you dropped.

INTERNAL AUDIT tab - internal audit report
 1. Build the trial balance first (Trial Balance tab).
 2. Drag its output folder ("TB Output - ...") onto the tab - or the 'parquet' folder inside it,
    or the three files daybook.parquet, ledger.parquet and trial_balance.parquet.
 3. Press 'Build Internal Audit Report'. You get two Excel files in a new
    "Internal Audit - ..." folder: the IA report (Top findings, Summary, Findings,
    one sheet per finding) and the booking-wise profit workbook.
    Checks, texts and limits live in the ia_config folder.

OUTSTANDING tab - supplier / customer outstanding statement
 1. In Tally (Fast TDL) run 'DDCO Export All (fast)' with the Creditors (or Debtors) bills ticked: Bill history
    (from the first day of the books), Opening bills and Open bills, all to the same To date.
 2. Drag the files (or their folder) onto the tab. For the reconciliation to the books, also drop the
    TB Output folder (its ledger.parquet) built for the same To date - without it you get the statement only.
 3. Press 'Build Outstanding Statement'. The workbook has: Summary, Reconciliation (bills to books,
    line J must be nil), Party Ageing, Open Bills (bill currency and INR side by side, Tally's own pending,
    Flags), Red Flags, Schedule III Ageing, Payments and all bills.

New subsidiary? It works automatically. To give it a proper name and currency,
add its company ID (shown in the file list) to subsidiaries.yaml."""


class Panel(ttk.Frame):
    def __init__(self, master, app, mode):
        super().__init__(master, padding=(0, 6))
        self.app, self.mode, self.cfg = app, mode, MODES[mode]
        self.files = {}
        self.q = queue.Queue()
        self.result = None
        self.running = False

        s1 = ttk.LabelFrame(self, text=self.cfg["step1"], padding=10)
        s1.pack(fill="both", expand=True, padx=8)
        cols = ("type", "company", "from", "size", "note")
        self.ftree = ttk.Treeview(s1, columns=cols, show="tree headings", height=6)
        self.ftree.heading("#0", text="File")
        for c, t, w in zip(cols, ("Type", "Company", "From", "Size", "Note"), (110, 150, 100, 80, 330)):
            self.ftree.heading(c, text=t)
            self.ftree.column(c, width=w, anchor="w")
        self.ftree.column("#0", width=300)
        self.ftree.tag_configure("bad", background=COLORS["FAIL"])
        self.ftree.tag_configure("skip", foreground="#9C9C9C")
        self.ftree.pack(fill="both", expand=True)
        hint = self.cfg["hint"] if HAVE_DND else "(drag-and-drop unavailable - use the buttons)"
        self.hint = tk.Label(self.ftree, text=f"⤓\n{hint}\n\nas exported from Tally", font=("Segoe UI", 13),
                             fg="#7F7F7F", bg="white")
        self.hint.place(relx=0.5, rely=0.55, anchor="center")
        b = ttk.Frame(s1)
        b.pack(fill="x", pady=(8, 0))
        ttk.Button(b, text="Add files…", command=self.add_files).pack(side="left")
        ttk.Button(b, text="Add folder…", command=self.add_folder).pack(side="left", padx=6)
        ttk.Button(b, text="Remove selected", command=self.remove).pack(side="left")
        ttk.Button(b, text="Clear", command=self.clear).pack(side="left", padx=6)
        self.company_lbl = ttk.Label(b, text="", font=("Segoe UI", 10, "bold"))
        self.company_lbl.pack(side="right")

        s2 = ttk.LabelFrame(self, text="  2.  Run  ", padding=10)
        s2.pack(fill="x", padx=8, pady=8)
        self.build_btn = ttk.Button(s2, text=self.cfg["button"], style="Big.TButton", command=self.build)
        self.build_btn.pack(side="left")
        self.csv_var = tk.BooleanVar(value=True)
        if mode == "daybook":
            ttk.Checkbutton(s2, text="Also save as CSV", variable=self.csv_var).pack(side="left", padx=(12, 0))
        right = ttk.Frame(s2)
        right.pack(side="left", fill="x", expand=True, padx=12)
        self.bar = ttk.Progressbar(right, maximum=1000)
        self.bar.pack(fill="x")
        self.status = ttk.Label(right, text="Waiting for files.")
        self.status.pack(anchor="w", pady=(4, 0))

        s3 = ttk.LabelFrame(self, text="  3.  Results  ", padding=10)
        s3.pack(fill="both", expand=True, padx=8)
        self.banner = tk.Label(s3, text="", font=("Segoe UI", 12, "bold"), fg="white", anchor="w", padx=10, pady=6)
        self.banner.pack(fill="x")
        pane = ttk.PanedWindow(s3, orient="horizontal")
        pane.pack(fill="both", expand=True, pady=6)
        self.ctree = ttk.Treeview(pane, columns=("result",), show="tree headings", height=7)
        self.ctree.heading("#0", text="Check")
        self.ctree.heading("result", text="Result")
        self.ctree.column("#0", width=380)
        self.ctree.column("result", width=100, anchor="center")
        for k, v in COLORS.items():
            self.ctree.tag_configure(k, background=v)
        self.ctree.bind("<<TreeviewSelect>>", self.show_detail)
        pane.add(self.ctree, weight=1)
        self.detail = tk.Text(pane, wrap="word", font=("Consolas", 10), height=7, relief="flat", bg="#FAFAFA")
        pane.add(self.detail, weight=2)
        ob = ttk.Frame(s3)
        ob.pack(fill="x")
        self.open_xl = ttk.Button(ob, text=self.cfg["open_xl"], state="disabled",
                                  command=lambda: self.open(self.result.excel))
        self.open_xl.pack(side="left")
        self.open_dir = ttk.Button(ob, text="Open output folder", state="disabled",
                                   command=lambda: self.open(self.result.out_dir))
        self.open_dir.pack(side="left", padx=6)

        if HAVE_DND:
            for w in (self, self.ftree, self.hint):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_drop)

    # ------------------------------------------------------------------ files
    def on_drop(self, event):
        self.add_paths(self.tk.splitlist(event.data))
        return event.action

    def add_files(self):
        self.add_paths(filedialog.askopenfilenames(title="Choose Tally .txt exports",
                                                   filetypes=[("Tally exports", "*.txt"), ("All files", "*.*")]))

    def add_folder(self):
        d = filedialog.askdirectory(title="Choose the folder with the Tally .txt exports")
        if d:
            self.add_paths([d])

    def add_paths(self, paths):
        if self.running:
            return
        for p in paths:
            p = Path(p)
            items = sorted(p.glob("*.txt")) if p.is_dir() else [p]
            for f in items:
                key = str(f.resolve())
                if key not in self.files:
                    self.files[key] = detect(f)
        self.refresh()

    def remove(self):
        for iid in self.ftree.selection():
            self.files.pop(iid, None)
        self.refresh()

    def clear(self):
        self.files.clear()
        self.refresh()

    def refresh(self):
        companies = self.app.companies
        self.ftree.delete(*self.ftree.get_children())
        for key, tf in sorted(self.files.items(), key=lambda kv: (kv[1].kind, kv[1].from_date or 0, kv[0])):
            comp = companies.get(tf.company_id, {}).get("name") or (
                f"new: {tf.company_id[:8]}…" if tf.company_id else "?")
            skip = self.mode == "daybook" and tf.kind == "ledger"
            note = tf.problem or ("not needed here - will be ignored" if skip else
                                  f"Tally: {tf.footer_count:,} {'lines' if tf.kind == 'daybook' else 'ledgers'}"
                                  + (f", to {fmt_d(tf.to_date)}" if tf.to_date else "")
                                  + (", with booking details" if tf.has_booking else "")
                                  if tf.footer_count is not None else "")
            self.ftree.insert("", "end", iid=key, text=tf.name,
                              values=(tf.label, comp, fmt_d(tf.from_date), f"{tf.size / 1e6:,.1f} MB", note),
                              tags=("bad",) if tf.problem else (("skip",) if skip else ()))
        if self.files:
            self.hint.place_forget()
        else:
            self.hint.place(relx=0.5, rely=0.55, anchor="center")
        ids = {tf.company_id for tf in self.files.values() if tf.company_id}
        if len(ids) == 1:
            i = ids.pop()
            c = companies.get(i)
            self.company_lbl.config(text=f"Company: {c['name']} ({c.get('currency', '')})" if c else
                                    f"New company - ID {i}", foreground="#1F3864")
        elif len(ids) > 1:
            self.company_lbl.config(text="⚠ Files from more than one company!", foreground="#9C0006")
        else:
            self.company_lbl.config(text="")
        n_db = sum(tf.kind == "daybook" for tf in self.files.values())
        n_l = sum(tf.kind == "ledger" for tf in self.files.values())
        if not self.running:
            msg = (f"{n_db} day book(s) ready." if self.mode == "daybook"
                   else f"{n_db} day book(s), {n_l} ledger list(s) ready.")
            self.status.config(text=msg if self.files else "Waiting for files.")

    # ------------------------------------------------------------------ run
    def build(self):
        if not self.files:
            messagebox.showwarning("No files", "Drag the Tally .txt files onto the window first.")
            return
        self.running = True
        for w in (self.build_btn, self.open_xl, self.open_dir):
            w.config(state="disabled")
        self.ctree.delete(*self.ctree.get_children())
        self.detail.delete("1.0", "end")
        self.banner.config(text="Working… large day books take a few minutes.", bg="#1F3864")
        paths, csv_on = list(self.files), self.csv_var.get()

        def work():
            try:
                res = Runner(paths, CONFIG, lambda f, m: self.q.put(("p", f, m)),
                             mode=self.mode, csv_export=csv_on).run()
                self.q.put(("done", res))
            except Exception:
                self.q.put(("crash", traceback.format_exc()))

        threading.Thread(target=work, daemon=True).start()
        self.after(150, self.poll)

    def poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "p":
                    self.bar["value"] = msg[1] * 1000
                    self.status.config(text=msg[2])
                elif msg[0] == "done":
                    self.finish(msg[1])
                    return
                elif msg[0] == "crash":
                    self.running = False
                    self.build_btn.config(state="normal")
                    log_error(msg[1])
                    messagebox.showerror("Error", "Something went wrong. Details saved to app_error.log.")
                    return
        except queue.Empty:
            pass
        self.after(150, self.poll)

    def finish(self, res):
        self.running = False
        self.result = res
        self.build_btn.config(state="normal")
        self.bar["value"] = 1000
        color, text = {"PASS": self.cfg["ready"], "WARN": self.cfg["warn"], "FAIL": self.cfg["fail"]}[res.status]
        extra = f"   |   {res.company}  {fmt_d(res.period_from)} to {fmt_d(res.period_to)}   |   {res.summary}" \
            if res.status != "FAIL" else ""
        self.banner.config(text=text + extra, bg=color)
        self.status.config(text=f"Finished in {res.seconds / 60:.1f} min. Output: {res.out_dir}")
        for i, c in enumerate(res.checks):
            self.ctree.insert("", "end", iid=str(i), text=c.title, values=(ICON.get(c.status, c.status),),
                              tags=(c.status,))
        first = next((str(i) for i, c in enumerate(res.checks) if c.status == "FAIL"), None) or \
            next((str(i) for i, c in enumerate(res.checks) if c.status == "WARN"), "0")
        if res.checks:
            self.ctree.selection_set(first)
        self.open_xl.config(state="normal" if res.excel and res.excel.exists() else "disabled")
        self.open_dir.config(state="normal" if res.out_dir and res.out_dir.exists() else "disabled")

    def show_detail(self, _=None):
        sel = self.ctree.selection()
        if not sel or not self.result:
            return
        c = self.result.checks[int(sel[0])]
        self.detail.delete("1.0", "end")
        self.detail.insert("1.0", f"{c.title}  -  {c.status}\n\n{c.detail}")

    def open(self, path):
        open_path(path, self)


class IAPanel(ttk.Frame):
    """Internal Audit tab: three Parquet files of one TB Output folder -> IA report + booking profit workbook."""

    def __init__(self, master, app):
        super().__init__(master, padding=(0, 6))
        self.app = app
        self.files = {}
        self.q = queue.Queue()
        self.result = None
        self.running = False

        s1 = ttk.LabelFrame(self, text="  1.  Drop the TB Output folder (day book, ledger and trial balance Parquet files)  ", padding=10)
        s1.pack(fill="both", expand=True, padx=8)
        cols = ("type", "company", "rows", "note")
        self.ftree = ttk.Treeview(s1, columns=cols, show="tree headings", height=5)
        self.ftree.heading("#0", text="File")
        for c, t, w in zip(cols, ("Type", "Company", "Rows", "Note"), (130, 150, 90, 420)):
            self.ftree.heading(c, text=t)
            self.ftree.column(c, width=w, anchor="w")
        self.ftree.column("#0", width=260)
        self.ftree.tag_configure("bad", background=COLORS["FAIL"])
        self.ftree.tag_configure("skip", foreground="#9C9C9C")
        self.ftree.pack(fill="both", expand=True)
        hint = ("Drag a 'TB Output - ...' folder here" if HAVE_DND else "(drag-and-drop unavailable - use the buttons)")
        self.hint = tk.Label(self.ftree, text=f"⤓\n{hint}\n\nor its 'parquet' folder, or the three .parquet files",
                             font=("Segoe UI", 13), fg="#7F7F7F", bg="white")
        self.hint.place(relx=0.5, rely=0.55, anchor="center")
        b = ttk.Frame(s1)
        b.pack(fill="x", pady=(8, 0))
        ttk.Button(b, text="Add files…", command=self.add_files).pack(side="left")
        ttk.Button(b, text="Add folder…", command=self.add_folder).pack(side="left", padx=6)
        ttk.Button(b, text="Remove selected", command=self.remove).pack(side="left")
        ttk.Button(b, text="Clear", command=self.clear).pack(side="left", padx=6)
        self.company_lbl = ttk.Label(b, text="", font=("Segoe UI", 10, "bold"))
        self.company_lbl.pack(side="right")

        sp = ttk.LabelFrame(self, text="  2.  Period to audit  ", padding=10)
        sp.pack(fill="x", padx=8, pady=(8, 0))
        self.range_lbl = ttk.Label(sp, text="Add the files to see the dates they hold.", foreground="#595959")
        self.range_lbl.pack(anchor="w")
        pr = ttk.Frame(sp)
        pr.pack(fill="x", pady=(6, 0))
        ttk.Label(pr, text="Choose:").pack(side="left")
        self.WHOLE, self.CUSTOM = "Whole file", "Custom dates"
        self.period_var = tk.StringVar(value=self.WHOLE)
        self.period_cb = ttk.Combobox(pr, textvariable=self.period_var, state="readonly", width=18, values=[self.WHOLE, self.CUSTOM])
        self.period_cb.pack(side="left", padx=(4, 16))
        self.period_cb.bind("<<ComboboxSelected>>", self.pick_period)
        self.from_var, self.to_var = tk.StringVar(), tk.StringVar()
        ttk.Label(pr, text="From").pack(side="left")
        self.from_e = ttk.Entry(pr, textvariable=self.from_var, width=14)
        self.from_e.pack(side="left", padx=(4, 12))
        ttk.Label(pr, text="To").pack(side="left")
        self.to_e = ttk.Entry(pr, textvariable=self.to_var, width=14)
        self.to_e.pack(side="left", padx=(4, 12))
        for e in (self.from_e, self.to_e):
            e.bind("<KeyRelease>", lambda _e: self.period_var.set(self.CUSTOM))
        ttk.Label(pr, text="Dates like 05-Sep-2026 or 05-09-2026. Pick a month in the list to fill them in.",
                  foreground="#7F7F7F").pack(side="left")
        self.dates = None
        self.months = {}
        pv = ttk.Frame(sp)
        pv.pack(fill="x", pady=(8, 0))
        ttk.Label(pv, text="Last report (optional):").pack(side="left")
        self.prev_path = None
        self.prev_lbl = ttk.Label(pv, text="none - the response columns start empty", foreground="#595959")
        self.prev_lbl.pack(side="left", padx=(4, 12))
        ttk.Button(pv, text="Choose…", command=self.pick_prev).pack(side="left")
        ttk.Button(pv, text="Clear", command=lambda: self.set_prev(None)).pack(side="left", padx=6)
        ttk.Label(pv, text="Management responses are copied to the same items; open items not seen again are carried forward.",
                  foreground="#7F7F7F").pack(side="left", padx=(6, 0))

        s2 = ttk.LabelFrame(self, text="  3.  Run  ", padding=10)
        s2.pack(fill="x", padx=8, pady=8)
        self.build_btn = ttk.Button(s2, text="Build Internal Audit Report", style="Big.TButton", command=self.build)
        self.build_btn.pack(side="left")
        right = ttk.Frame(s2)
        right.pack(side="left", fill="x", expand=True, padx=12)
        self.bar = ttk.Progressbar(right, maximum=1000)
        self.bar.pack(fill="x")
        self.status = ttk.Label(right, text="Waiting for files.")
        self.status.pack(anchor="w", pady=(4, 0))

        s3 = ttk.LabelFrame(self, text="  4.  Results  ", padding=10)
        s3.pack(fill="both", expand=True, padx=8)
        self.banner = tk.Label(s3, text="", font=("Segoe UI", 12, "bold"), fg="white", anchor="w", padx=10, pady=6)
        self.banner.pack(fill="x")
        pane = ttk.PanedWindow(s3, orient="horizontal")
        pane.pack(fill="both", expand=True, pady=6)
        self.ctree = ttk.Treeview(pane, columns=("result",), show="tree headings", height=7)
        self.ctree.heading("#0", text="Check")
        self.ctree.heading("result", text="Result")
        self.ctree.column("#0", width=380)
        self.ctree.column("result", width=100, anchor="center")
        for k, v in COLORS.items():
            self.ctree.tag_configure(k, background=v)
        self.ctree.bind("<<TreeviewSelect>>", self.show_detail)
        pane.add(self.ctree, weight=1)
        self.detail = tk.Text(pane, wrap="word", font=("Consolas", 10), height=7, relief="flat", bg="#FAFAFA")
        pane.add(self.detail, weight=2)
        ob = ttk.Frame(s3)
        ob.pack(fill="x")
        self.open_ia = ttk.Button(ob, text="Open IA Report", state="disabled", command=lambda: self.open(self.result.excel))
        self.open_ia.pack(side="left")
        self.open_bid = ttk.Button(ob, text="Open Booking Profit", state="disabled", command=lambda: self.open(self.result.bid_excel))
        self.open_bid.pack(side="left", padx=6)
        self.open_dir = ttk.Button(ob, text="Open output folder", state="disabled", command=lambda: self.open(self.result.out_dir))
        self.open_dir.pack(side="left")

        if HAVE_DND:
            for w in (self, self.ftree, self.hint):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_drop)

    # ------------------------------------------------------------------ files
    def on_drop(self, event):
        self.add_paths(self.tk.splitlist(event.data))
        return event.action

    def add_files(self):
        self.add_paths(filedialog.askopenfilenames(title="Choose daybook / ledger / trial_balance .parquet",
                                                   filetypes=[("Parquet", "*.parquet"), ("All files", "*.*")]))

    def add_folder(self):
        d = filedialog.askdirectory(title="Choose the TB Output folder (or its parquet folder)")
        if d:
            self.add_paths([d])

    def add_paths(self, paths):
        if self.running:
            return
        for f in expand_paths(paths):
            key = str(Path(f).resolve())
            if key not in self.files:
                self.files[key] = inspect_file(f)
        self.refresh()

    def remove(self):
        for iid in self.ftree.selection():
            self.files.pop(iid, None)
        self.refresh()

    def clear(self):
        self.files.clear()
        self.refresh()

    def refresh(self):
        companies = self.app.companies
        self.ftree.delete(*self.ftree.get_children())
        order = {"daybook": 0, "ledger": 1, "trial_balance": 2}
        roles = {}
        for key, f in sorted(self.files.items(), key=lambda kv: (order.get(kv[1].role, 9), kv[0])):
            roles.setdefault(f.role, 0)
            roles[f.role] += 1
            comp = companies.get(f.company_id or "", {}).get("name") or (f"new: {f.company_id[:8]}…" if f.company_id and f.company_id != "several" else "")
            self.ftree.insert("", "end", iid=key, text=f.path.name,
                              values=(f.label if f.role else "-", comp, f"{f.rows:,}" if f.role else "", f.problem or str(f.path.parent)),
                              tags=("skip",) if not f.role else ())
        if self.files:
            self.hint.place_forget()
        else:
            self.hint.place(relx=0.5, rely=0.55, anchor="center")
        ids = {f.company_id for f in self.files.values() if f.company_id}
        if len(ids) == 1 and "several" not in ids:
            i = ids.pop()
            c = companies.get(i)
            self.company_lbl.config(text=f"Company: {c['name']} ({c.get('currency', '')}) - audit code {c.get('audit_entity') or 'none'}"
                                    if c else f"New company - ID {i}", foreground="#1F3864")
        elif len(ids) > 1:
            self.company_lbl.config(text="⚠ Files from more than one company!", foreground="#9C0006")
        else:
            self.company_lbl.config(text="")
        self.load_dates()
        if not self.running:
            missing = [lab for r, lab in (("daybook", "day book"), ("ledger", "ledger"), ("trial_balance", "trial balance")) if r not in roles]
            msg = ("Ready: day book, ledger masters and trial balance found." if not missing
                   else "Still needed: " + ", ".join(missing) + ".")
            self.status.config(text=msg if self.files else "Waiting for files.")

    # ------------------------------------------------------------------ period
    def load_dates(self):
        """Show the first and last date of the day book and offer its months; keep the user's choice if the dates are unchanged."""
        d = file_dates([f.path for f in self.files.values() if f.role == "daybook"])
        if d == self.dates:
            return
        self.dates = d
        if not d:
            self.range_lbl.config(text="Add the files to see the dates they hold.")
            self.months = {}
            self.period_cb.config(values=[self.WHOLE, self.CUSTOM])
        else:
            a, b, months = d
            self.range_lbl.config(text=f"The day book holds {fmt_d(a)} to {fmt_d(b)} (earliest to latest date). "
                                       f"Audit all of it, one month, or any dates in between.")
            self.months = {f"Month: {lab}": (m0, m1) for lab, m0, m1 in months}
            self.period_cb.config(values=[self.WHOLE] + list(self.months) + [self.CUSTOM])
        self.period_var.set(self.WHOLE)
        self.pick_period()

    def pick_period(self, _e=None):
        v = self.period_var.get()
        if v == self.WHOLE and self.dates:
            a, b = self.dates[0], self.dates[1]
        elif v in self.months:
            a, b = self.months[v]
        else:
            if v == self.CUSTOM:
                self.from_e.focus_set()
            return
        self.from_var.set(fmt_d(a))
        self.to_var.set(fmt_d(b))

    def pick_prev(self):
        f = filedialog.askopenfilename(title="Choose the last Internal Audit report (IA Report ... .xlsx)",
                                       filetypes=[("Excel", "*.xlsx"), ("All files", "*.*")])
        if f:
            self.set_prev(f)

    def set_prev(self, f):
        self.prev_path = Path(f) if f else None
        self.prev_lbl.config(text=self.prev_path.name if f else "none - the response columns start empty",
                             foreground="#1F3864" if f else "#595959")

    def chosen_dates(self):
        """(from, to) to pass to the runner; (None, None) for the whole file. Raises ValueError with a readable message."""
        a, b = parse_date(self.from_var.get()), parse_date(self.to_var.get())
        if self.dates:
            a, b = a or self.dates[0], b or self.dates[1]
            if a > b:
                raise ValueError("The From date is after the To date.")
            if a < self.dates[0] or b > self.dates[1]:
                raise ValueError(f"Choose dates between {fmt_d(self.dates[0])} and {fmt_d(self.dates[1])}: the files hold nothing outside them.")
            if (a, b) == (self.dates[0], self.dates[1]):
                return None, None
        return a, b

    # ------------------------------------------------------------------ run
    def build(self):
        if not self.files:
            messagebox.showwarning("No files", "Drag the TB Output folder onto the window first.")
            return
        try:
            d0, d1 = self.chosen_dates()
        except ValueError as e:
            messagebox.showwarning("Period to audit", str(e))
            return
        self.running = True
        for w in (self.build_btn, self.open_ia, self.open_bid, self.open_dir):
            w.config(state="disabled")
        self.ctree.delete(*self.ctree.get_children())
        self.detail.delete("1.0", "end")
        self.banner.config(text="Working… running the audit checks.", bg="#1F3864")
        paths = [f.path for f in self.files.values() if f.role]
        prev = self.prev_path

        def work():
            try:
                res = IARunner(paths, CONFIG, lambda f, m: self.q.put(("p", f, m)), date_from=d0, date_to=d1,
                               prev_report=prev).run()
                self.q.put(("done", res))
            except Exception:
                self.q.put(("crash", traceback.format_exc()))

        threading.Thread(target=work, daemon=True).start()
        self.after(150, self.poll)

    def poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "p":
                    self.bar["value"] = msg[1] * 1000
                    self.status.config(text=msg[2])
                elif msg[0] == "done":
                    self.finish(msg[1])
                    return
                elif msg[0] == "crash":
                    self.running = False
                    self.build_btn.config(state="normal")
                    log_error(msg[1])
                    messagebox.showerror("Error", "Something went wrong. Details saved to app_error.log.")
                    return
        except queue.Empty:
            pass
        self.after(150, self.poll)

    def finish(self, res):
        self.running = False
        self.result = res
        self.build_btn.config(state="normal")
        self.bar["value"] = 1000
        color, text = {"PASS": ("#1E7B34", "Internal audit report ready"),
                       "WARN": ("#9C6500", "Report ready - some control checks need a look (yellow)"),
                       "FAIL": ("#9C0006", "Checks failed - NO report produced. See the red items.")}[res.status]
        extra = f"   |   {res.company}  {fmt_d(res.period_from)} to {fmt_d(res.period_to)}   |   {res.summary}" if res.status != "FAIL" else ""
        self.banner.config(text=text + extra, bg=color)
        self.status.config(text=f"Finished in {res.seconds:.0f} s." + (f" Output: {res.out_dir}" if res.out_dir else ""))
        for i, c in enumerate(res.checks):
            self.ctree.insert("", "end", iid=str(i), text=c.title, values=(ICON.get(c.status, c.status),), tags=(c.status,))
        first = next((str(i) for i, c in enumerate(res.checks) if c.status == "FAIL"), None) or \
            next((str(i) for i, c in enumerate(res.checks) if c.status == "WARN"), "0")
        if res.checks:
            self.ctree.selection_set(first)
        ok = lambda p: "normal" if p and Path(p).exists() else "disabled"  # noqa: E731
        self.open_ia.config(state=ok(res.excel))
        self.open_bid.config(state=ok(res.bid_excel))
        self.open_dir.config(state=ok(res.out_dir))

    def show_detail(self, _=None):
        sel = self.ctree.selection()
        if not sel or not self.result:
            return
        c = self.result.checks[int(sel[0])]
        self.detail.delete("1.0", "end")
        self.detail.insert("1.0", f"{c.title}  -  {c.status}\n\n{c.detail}")

    def open(self, path):
        open_path(path, self)


class OSPanel(ttk.Frame):
    """Outstanding tab: Tally bill-wise exports (+ optional books balance) -> outstanding statement with reconciliation."""

    def __init__(self, master, app):
        super().__init__(master, padding=(0, 6))
        self.app = app
        self.files = {}
        self.q = queue.Queue()
        self.result = None
        self.running = False

        s1 = ttk.LabelFrame(self, text="  1.  Drop the Tally bills exports (bill history, opening bills, open bills) "
                                       "- and the ledger.parquet for the books balance (optional)  ", padding=10)
        s1.pack(fill="both", expand=True, padx=8)
        cols = ("type", "scope", "period", "rows", "note")
        self.ftree = ttk.Treeview(s1, columns=cols, show="tree headings", height=6)
        self.ftree.heading("#0", text="File")
        for c, t, w in zip(cols, ("Type", "Scope", "Period", "Rows", "Note"), (190, 120, 150, 70, 330)):
            self.ftree.heading(c, text=t)
            self.ftree.column(c, width=w, anchor="w")
        self.ftree.column("#0", width=300)
        self.ftree.tag_configure("skip", foreground="#9C9C9C")
        self.ftree.pack(fill="both", expand=True)
        hint = "Drag the bills files or their folder here" if HAVE_DND else "(drag-and-drop unavailable - use the buttons)"
        self.hint = tk.Label(self.ftree, text=f"⤓\n{hint}\n\nplus a TB Output folder (ledger.parquet) for the books reconciliation",
                             font=("Segoe UI", 13), fg="#7F7F7F", bg="white")
        self.hint.place(relx=0.5, rely=0.55, anchor="center")
        b = ttk.Frame(s1)
        b.pack(fill="x", pady=(8, 0))
        ttk.Button(b, text="Add files…", command=self.add_files).pack(side="left")
        ttk.Button(b, text="Add folder…", command=self.add_folder).pack(side="left", padx=6)
        ttk.Button(b, text="Remove selected", command=self.remove).pack(side="left")
        ttk.Button(b, text="Clear", command=self.clear).pack(side="left", padx=6)
        ttk.Label(b, text="Base currency").pack(side="right")
        self.base_var = tk.StringVar(value="INR")
        ttk.Combobox(b, textvariable=self.base_var, width=6, values=["INR", "AED", "USD", "EUR", "GBP", "SGD"]).pack(side="right", padx=(0, 6))

        s2 = ttk.LabelFrame(self, text="  2.  Run  ", padding=10)
        s2.pack(fill="x", padx=8, pady=8)
        self.build_btn = ttk.Button(s2, text="Build Outstanding Statement", style="Big.TButton", command=self.build)
        self.build_btn.pack(side="left")
        right = ttk.Frame(s2)
        right.pack(side="left", fill="x", expand=True, padx=12)
        self.bar = ttk.Progressbar(right, maximum=1000)
        self.bar.pack(fill="x")
        self.status = ttk.Label(right, text="Waiting for files.")
        self.status.pack(anchor="w", pady=(4, 0))

        s3 = ttk.LabelFrame(self, text="  3.  Results  ", padding=10)
        s3.pack(fill="both", expand=True, padx=8)
        self.banner = tk.Label(s3, text="", font=("Segoe UI", 12, "bold"), fg="white", anchor="w", padx=10, pady=6)
        self.banner.pack(fill="x")
        pane = ttk.PanedWindow(s3, orient="horizontal")
        pane.pack(fill="both", expand=True, pady=6)
        self.ctree = ttk.Treeview(pane, columns=("result",), show="tree headings", height=7)
        self.ctree.heading("#0", text="Check")
        self.ctree.heading("result", text="Result")
        self.ctree.column("#0", width=340)
        self.ctree.column("result", width=100, anchor="center")
        for k, v in COLORS.items():
            self.ctree.tag_configure(k, background=v)
        self.ctree.bind("<<TreeviewSelect>>", self.show_detail)
        pane.add(self.ctree, weight=1)
        self.detail = tk.Text(pane, wrap="word", font=("Consolas", 10), height=7, relief="flat", bg="#FAFAFA")
        pane.add(self.detail, weight=2)
        ob = ttk.Frame(s3)
        ob.pack(fill="x")
        self.open_xl = ttk.Button(ob, text="Open Outstanding Statement", state="disabled", command=lambda: self.open(self.result.excel))
        self.open_xl.pack(side="left")
        self.open_dir = ttk.Button(ob, text="Open output folder", state="disabled", command=lambda: self.open(self.result.out_dir))
        self.open_dir.pack(side="left", padx=6)

        if HAVE_DND:
            for w in (self, self.ftree, self.hint):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_drop)

    def on_drop(self, event):
        self.add_paths(self.tk.splitlist(event.data))
        return event.action

    def add_files(self):
        self.add_paths(filedialog.askopenfilenames(title="Choose the bills exports (.txt) and the ledger.parquet",
                                                   filetypes=[("Tally exports / Parquet", "*.txt *.parquet *.xlsx"), ("All files", "*.*")]))

    def add_folder(self):
        d = filedialog.askdirectory(title="Choose the folder with the bills exports (or a TB Output folder)")
        if d:
            self.add_paths([d])

    def add_paths(self, paths):
        if self.running:
            return
        for f in os_expand_paths(paths):
            key = str(Path(f).resolve())
            if key not in self.files:
                self.files[key] = os_inspect_file(f)
        self.refresh()

    def remove(self):
        for iid in self.ftree.selection():
            self.files.pop(iid, None)
        self.refresh()

    def clear(self):
        self.files.clear()
        self.refresh()

    def refresh(self):
        self.ftree.delete(*self.ftree.get_children())
        order = {"history": 0, "history_xlsx": 0, "opening": 1, "open": 2, "ledger_parquet": 3, "ledgers_txt": 3}
        for key, f in sorted(self.files.items(), key=lambda kv: (order.get(kv[1].role, 9), kv[0])):
            per = " to ".join(x for x in f.period if x)
            self.ftree.insert("", "end", iid=key, text=f.path.name,
                              values=(f.label if f.role else "-", f.scope, per, f"{f.rows:,}" if f.role else "",
                                      f.problem or str(f.path.parent)), tags=("skip",) if not f.role else ())
        if self.files:
            self.hint.place_forget()
        else:
            self.hint.place(relx=0.5, rely=0.55, anchor="center")
        if not self.running:
            roles = {f.role for f in self.files.values()}
            if not self.files:
                msg = "Waiting for files."
            elif not roles & {"history", "history_xlsx"}:
                msg = "Still needed: the bill history."
            else:
                extra = [lab for r, lab in (("opening", "opening bills"), ("open", "open bills"))
                         if r not in roles]
                books = roles & {"ledger_parquet", "ledgers_txt"}
                msg = ("Ready" + (" - without " + " and ".join(extra) if extra else "") +
                       (". Books balance given: the statement is reconciled to the books." if books
                        else ". No books balance: outstanding statement only."))
            self.status.config(text=msg)

    def build(self):
        if not any(f.role for f in self.files.values()):
            messagebox.showwarning("No files", "Drag the bills exports onto the window first.")
            return
        self.running = True
        for w in (self.build_btn, self.open_xl, self.open_dir):
            w.config(state="disabled")
        self.ctree.delete(*self.ctree.get_children())
        self.detail.delete("1.0", "end")
        self.banner.config(text="Working… building the outstanding statement.", bg="#1F3864")
        files = [f for f in self.files.values() if f.role]
        base = self.base_var.get()

        def work():
            try:
                res = OSRunner(files, base, lambda fr, m: self.q.put(("p", fr, m))).run()
                self.q.put(("done", res))
            except Exception:
                self.q.put(("crash", traceback.format_exc()))

        threading.Thread(target=work, daemon=True).start()
        self.after(150, self.poll)

    def poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "p":
                    self.bar["value"] = msg[1] * 1000
                    self.status.config(text=msg[2])
                elif msg[0] == "done":
                    self.finish(msg[1])
                    return
                elif msg[0] == "crash":
                    self.running = False
                    self.build_btn.config(state="normal")
                    log_error(msg[1])
                    messagebox.showerror("Error", "Something went wrong. Details saved to app_error.log.")
                    return
        except queue.Empty:
            pass
        self.after(150, self.poll)

    def finish(self, res):
        self.running = False
        self.result = res
        self.build_btn.config(state="normal")
        self.bar["value"] = 1000
        color, text = {"PASS": ("#1E7B34", "Outstanding statement ready - agrees with Tally"),
                       "WARN": ("#9C6500", "Outstanding statement ready - some items need a look (yellow)"),
                       "FAIL": ("#9C0006", "NO statement produced. See the red items.")}[res.status]
        extra = (f"   |   {res.company}  {fmt_d(res.period_from)} to {fmt_d(res.period_to)}   |   {res.summary}"
                 if res.status != "FAIL" else "")
        self.banner.config(text=text + extra, bg=color)
        self.status.config(text=f"Finished in {res.seconds:.0f} s." + (f" Output: {res.out_dir}" if res.out_dir else ""))
        for i, c in enumerate(res.checks):
            self.ctree.insert("", "end", iid=str(i), text=c.title, values=(ICON.get(c.status, c.status),), tags=(c.status,))
        first = next((str(i) for i, c in enumerate(res.checks) if c.status == "FAIL"), None) or \
            next((str(i) for i, c in enumerate(res.checks) if c.status == "WARN"), "0")
        if res.checks:
            self.ctree.selection_set(first)
        ok = lambda p: "normal" if p and Path(p).exists() else "disabled"  # noqa: E731
        self.open_xl.config(state=ok(res.excel))
        self.open_dir.config(state=ok(res.out_dir))

    def show_detail(self, _=None):
        sel = self.ctree.selection()
        if not sel or not self.result:
            return
        c = self.result.checks[int(sel[0])]
        self.detail.delete("1.0", "end")
        self.detail.insert("1.0", f"{c.title}  -  {c.status}\n\n{c.detail}")

    def open(self, path):
        open_path(path, self)


class App:
    def __init__(self, root, initial):
        self.root = root
        self.companies = (load_config(CONFIG).get("companies") or {})
        root.title(f"Tally TB Builder  v{APP_VERSION}")
        root.geometry("1100x800")
        root.minsize(900, 660)
        style = ttk.Style()
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("Big.TButton", font=("Segoe UI", 12, "bold"), padding=8)
        style.configure("Treeview", rowheight=24, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        style.configure("TNotebook.Tab", font=("Segoe UI", 11, "bold"), padding=(12, 6))

        top = ttk.Frame(root, padding=(14, 10, 14, 0))
        top.pack(fill="x")
        ttk.Label(top, text="Tally TB Builder", font=("Segoe UI", 18, "bold")).pack(side="left")
        ttk.Button(top, text="Help", command=lambda: messagebox.showinfo("How to use", HELP)).pack(side="right")
        ttk.Button(top, text="Tally TDLs", command=lambda: TDLDialog(root)).pack(side="right", padx=6)

        self.nb = ttk.Notebook(root)
        self.nb.pack(fill="both", expand=True, padx=14, pady=(6, 12))
        self.panels = [Panel(self.nb, self, m) for m in ("daybook", "tb")]
        for p in self.panels:
            self.nb.add(p, text=p.cfg["tab"])
        self.ia_panel = IAPanel(self.nb, self)
        self.nb.add(self.ia_panel, text="  Internal Audit  ")
        self.os_panel = OSPanel(self.nb, self)
        self.nb.add(self.os_panel, text="  Outstanding  ")
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        if initial:
            self.panels[0].add_paths(initial)

    def on_close(self):
        if any(p.running for p in self.panels + [self.ia_panel, self.os_panel]) and not messagebox.askyesno(
                "Still working", "Files are still being processed. Quit anyway?"):
            return
        self.root.destroy()


# Tally TDLs shipped with the app (tally\ folder). Load ONE of them in Tally, never both: they define the same
# objects. The first is the one to load (the tally.ini line is made for it); the second is the fallback.
TDL_DIR = APP_DIR / "tally"
TDLS = [
    ("DDCO_Tally_Exports_Fast_v16.tdl", "Fast - all exports in one file, for big companies (load this one only)",
     "The same exports and the same file layouts as final v15, lighter for Tally. Its menu items end in '(fast)': "
     "'DDCO Day Book CSV (fast)', 'DDCO Day Book CSV + Booking details (fast)', 'DDCO Ledger Masters CSV (fast)', "
     "'DDCO Bills Outstanding CSV (fast)' and 'DDCO Export All (fast)'. Export All writes into the folder you type, "
     "overwrites older files, and can write the day book and the bill history one file per month, so Tally never "
     "holds the whole period at once; a group's bill history is read ledger by ledger. Drop all the monthly files "
     "on the app together. Read only. Unload final v15 and the older separate TDLs first; do not load it where "
     "GRN's own booking add-on is loaded. New in Dec 2026: if an export misbehaves, go back to final v15 below."),
    ("DDCO_Tally_Exports_Final_v15.tdl", "Fallback - final v15 (load it instead of the fast file, not with it)",
     "Gateway of Tally menu items 'DDCO Day Book CSV', 'DDCO Day Book CSV + Booking details', 'DDCO Ledger "
     "Masters CSV', 'DDCO Bills Outstanding CSV' (Open bills, Bill history with booking details, Opening "
     "bills) and 'DDCO Export All' (one screen: folder + tick boxes, every file in one go), plus GRN's booking fields on vouchers: Booking ID, Lead Pax, PAN, Started By and "
     "three date fields. Read only. Remove the older separate TDLs (tally\\older) from Tally first; do not load "
     "it where GRN's own booking add-on is loaded."),
]


class TDLDialog(tk.Toplevel):
    """Lists the Tally TDLs that come with the app and copies them where Tally can load them."""

    def __init__(self, root):
        super().__init__(root)
        self.title("Tally TDLs")
        self.geometry("820x660")
        f = ttk.Frame(self, padding=14)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Tally TDLs for these exports", font=("Segoe UI", 13, "bold")).pack(anchor="w")
        ttk.Label(f, wraplength=780, justify="left", text=(
            "Load ONE of these files in Tally - number 1, or number 2 if number 1 gives trouble; never both "
            "(F1 Help > TDL & Add-On > F4 Manage Local TDLs: take the other one off the list), then close and "
            "reopen Tally: Tally reads TDL files only when it starts. Editing tally.ini while Tally is running "
            "does not work - Tally rewrites it from its own list.")).pack(anchor="w", pady=(4, 8))
        for i, (fn, title, what) in enumerate(TDLS, 1):
            ok = (TDL_DIR / fn).exists()
            box = ttk.LabelFrame(f, text=f" {i}. {title} ", padding=8)
            box.pack(fill="x", pady=3)
            ttk.Label(box, text=fn + ("" if ok else "   (missing from the app folder)"),
                      font=("Segoe UI", 10, "bold")).pack(anchor="w")
            ttk.Label(box, text=what, wraplength=760, justify="left").pack(anchor="w")
        b = ttk.Frame(f)
        b.pack(fill="x", pady=(12, 0))
        ttk.Button(b, text="Copy TDLs to a folder…", command=self.copy_to).pack(side="left")
        ttk.Button(b, text="Copy tally.ini lines", command=self.ini_lines).pack(side="left", padx=6)
        ttk.Button(b, text="Open TDL folder", command=lambda: open_path(TDL_DIR, self)).pack(side="left")
        ttk.Button(b, text="Close", command=self.destroy).pack(side="right")

    def copy_to(self):
        import shutil
        d = filedialog.askdirectory(parent=self, title="Folder to copy the Tally TDLs to")
        if not d:
            return
        done = [fn for fn, _, _ in TDLS if (TDL_DIR / fn).exists() and shutil.copy2(TDL_DIR / fn, Path(d) / fn)]
        messagebox.showinfo("Tally TDLs", f"Copied {len(done)} TDL file(s) to\n{d}\n\nLoad ONE of them in Tally "
                            f"(F4 Manage Local TDLs) - {TDLS[0][0]}, or {TDLS[-1][0]} as the fallback - and "
                            "restart Tally.", parent=self)

    def ini_lines(self):
        lines = f"TDL={TDL_DIR / TDLS[0][0]}"       # one file only: the two TDLs must never be loaded together
        self.clipboard_clear()
        self.clipboard_append(lines)
        messagebox.showinfo("Tally TDLs", "Copied to the clipboard - paste into tally.ini (after 'User TDL=Yes'), "
                            "and remove any other DDCO TDL line there:\n\n" + lines, parent=self)


def open_path(path, parent=None):
    """Open a file or folder with Windows. If that fails (no Excel, no file association, file gone),
    say so with the full path and open the folder that holds it instead."""
    if not path:
        return
    p = Path(path)
    try:
        os.startfile(p)
    except OSError as e:
        messagebox.showwarning("Could not open", f"Windows could not open:\n{p}\n\n({e})\n\n"
                               "The folder that holds it is opened instead.", parent=parent)
        folder = p if p.is_dir() else p.parent
        if folder.exists():
            try:
                os.startfile(folder)
            except OSError:
                pass


def log_error(text):
    # the app folder may be read-only (e.g. installed under Program Files): fall back to Documents
    for folder in (APP_DIR, Path.home() / "Documents" / "TB Builder Output"):
        try:
            folder.mkdir(parents=True, exist_ok=True)
            with open(folder / "app_error.log", "a", encoding="utf-8") as fh:
                fh.write(text + "\n")
            return
        except OSError:
            continue


def main():
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = TkinterDnD.Tk() if HAVE_DND else tk.Tk()
    App(root, sys.argv[1:])
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        log_error(traceback.format_exc())
        raise
