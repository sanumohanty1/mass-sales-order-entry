"""Tkinter window for Mass Sales Order Entry."""
from __future__ import annotations

import datetime as dt
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import __version__, config, engine
from .numbering import OrderNumberer, clean_initials


class SettingsDialog(tk.Toplevel):
    def __init__(self, master, data: dict):
        super().__init__(master)
        self.title("Oracle Fusion connection")
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()
        self.result = None
        self.vars = {k: tk.StringVar(value=data.get(k, "")) for k in
                     ("base_url", "username", "password", "initials", "source_system", "currency", "default_uom")}
        rows = [
            ("Fusion URL", "base_url", "e.g. https://abcd-dev1.fa.us2.oraclecloud.com"),
            ("Username", "username", ""),
            ("Password", "password", "Saved in Windows Credential Manager"),
            ("Your initials", "initials", "Start of each order number, e.g. AM20261213100"),
            ("Source system", "source_system", "Order source system code (OPS by default)"),
            ("Currency", "currency", "Used when the sheet has no Currency column"),
            ("Default UOM", "default_uom", "Used when a row's UOM is blank"),
        ]
        frm = ttk.Frame(self, padding=12)
        frm.grid()
        for r, (label, key, hint) in enumerate(rows):
            ttk.Label(frm, text=label).grid(row=r * 2, column=0, sticky="w", pady=(6, 0))
            e = ttk.Entry(frm, textvariable=self.vars[key], width=55,
                          show="•" if key == "password" else "")
            e.grid(row=r * 2, column=1, sticky="we", pady=(6, 0))
            if hint:
                ttk.Label(frm, text=hint, foreground="#666").grid(row=r * 2 + 1, column=1, sticky="w")
        btns = ttk.Frame(frm)
        btns.grid(row=len(rows) * 2, column=0, columnspan=2, pady=(14, 0), sticky="e")
        ttk.Button(btns, text="Test connection", command=self.test).pack(side="left", padx=4)
        ttk.Button(btns, text="Save", command=self.ok).pack(side="left", padx=4)
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="left", padx=4)

    def values(self) -> dict:
        v = {k: var.get().strip() for k, var in self.vars.items()}
        v["password"] = self.vars["password"].get()
        v["initials"] = clean_initials(v["initials"])
        if v["base_url"] and not v["base_url"].startswith("http"):
            v["base_url"] = "https://" + v["base_url"]
        return v

    def test(self):
        v = self.values()
        if not (v["base_url"] and v["username"] and v["password"]):
            messagebox.showwarning("Missing details", "Enter the URL, username and password first.", parent=self)
            return
        self.config(cursor="watch")
        self.update()
        ok, msg = engine.test_connection(engine.Settings(v["base_url"], v["username"], v["password"]))
        self.config(cursor="")
        (messagebox.showinfo if ok else messagebox.showerror)("Connection test", msg, parent=self)

    def ok(self):
        v = self.values()
        if not (v["base_url"] and v["username"] and v["password"] and v["initials"]):
            messagebox.showwarning("Missing details", "URL, username, password and initials are required.",
                                   parent=self)
            return
        if len(v["initials"]) > 5:
            messagebox.showwarning("Initials", "Use at most 5 letters for initials.", parent=self)
            return
        self.result = v
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Mass Sales Order Entry for Oracle Fusion  v{__version__}")
        self.geometry("1040x580")
        self.minsize(760, 460)
        self.settings = config.load()
        self.file_var = tk.StringVar()
        self.conn_var = tk.StringVar()
        self.events: queue.Queue = queue.Queue()
        self.stop_flag = threading.Event()
        self.worker = None
        self._build()
        self._refresh_conn()
        self.after(150, self._poll)
        if not (self.settings["base_url"] and self.settings["username"] and self.settings["password"]
                and self.settings.get("initials")):
            self.after(300, self.edit_settings)

    # ---- layout
    def _build(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        ttk.Label(top, textvariable=self.conn_var).pack(side="left")
        ttk.Button(top, text="Connection settings…", command=self.edit_settings).pack(side="right")

        f = ttk.LabelFrame(self, text="Order spreadsheet", padding=10)
        f.pack(fill="x", padx=10)
        ttk.Entry(f, textvariable=self.file_var).pack(side="left", fill="x", expand=True)
        ttk.Button(f, text="Browse…", command=self.browse).pack(side="left", padx=(6, 0))

        actions = ttk.Frame(self, padding=(10, 8))
        actions.pack(fill="x")
        self.btn_check = ttk.Button(actions, text="Check file only", command=lambda: self.run(True))
        self.btn_check.pack(side="left")
        self.btn_run = ttk.Button(actions, text="Create orders in Fusion", command=lambda: self.run(False))
        self.btn_run.pack(side="left", padx=6)
        self.btn_stop = ttk.Button(actions, text="Stop", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left")
        self.progress = ttk.Progressbar(actions, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(12, 0))

        cols = ("rows", "customer", "po", "lines", "status", "source", "order", "message")
        heads = ("Rows", "Customer", "Customer PO", "Lines", "Status", "Order # sent", "Fusion Order #", "Message")
        widths = (60, 140, 110, 45, 65, 125, 100, 330)
        tf = ttk.Frame(self, padding=(10, 0, 10, 0))
        tf.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tf, columns=cols, show="headings")
        for c, h, w in zip(cols, heads, widths):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=w, stretch=(c == "message"))
        sb = ttk.Scrollbar(tf, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("ok", background="#E2F3E5")
        self.tree.tag_configure("bad", background="#FBE3E4")

        bottom = ttk.Frame(self, padding=10)
        bottom.pack(fill="x")
        self.status_var = tk.StringVar(value="Choose a spreadsheet to begin.")
        ttk.Label(bottom, textvariable=self.status_var).pack(side="left")
        self.btn_open = ttk.Button(bottom, text="Open results file", command=self.open_results, state="disabled")
        self.btn_open.pack(side="right")
        self.results_path = None

    def _refresh_conn(self):
        s = self.settings
        if s.get("base_url") and s.get("username"):
            self.conn_var.set(f"Fusion instance: {s['base_url']}   (user: {s['username']})")
        else:
            self.conn_var.set("No Fusion connection saved yet.")

    # ---- actions
    def edit_settings(self):
        dlg = SettingsDialog(self, self.settings)
        self.wait_window(dlg)
        if dlg.result:
            old_user = self.settings.get("username")
            self.settings.update(dlg.result)
            config.save(self.settings)
            if old_user and old_user != self.settings["username"]:
                config.forget_password(old_user)
            self._refresh_conn()

    def browse(self):
        path = filedialog.askopenfilename(
            title="Choose order spreadsheet",
            initialdir=self.settings.get("last_folder") or str(Path.home()),
            filetypes=[("Excel workbook", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if path:
            self.file_var.set(path)
            self.settings["last_folder"] = str(Path(path).parent)
            config.save(self.settings)

    def run(self, validate_only: bool):
        path = self.file_var.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("No file", "Choose an order spreadsheet first.")
            return
        s = self.settings
        if not validate_only and not (s.get("base_url") and s.get("username") and s.get("password")
                                      and s.get("initials")):
            self.edit_settings()
            return
        try:
            _, rows, lookup = engine.read_rows(path)
            orders = engine.group_orders(rows, lookup)
        except Exception as exc:
            messagebox.showerror("Could not read file", f"{exc}")
            return
        if not orders:
            messagebox.showinfo("Nothing to do", "The spreadsheet has no order rows.")
            return
        if not validate_only:
            valid = sum(1 for o in orders if o.status != "Invalid")
            first = OrderNumberer(s["initials"], config.sequence_file()).peek()
            msg = f"Create and submit {valid} order(s) in\n{s['base_url']}?\n\nFirst order number: {first}"
            if valid < len(orders):
                msg += f"\n\n{len(orders) - valid} order(s) have errors and will be skipped."
            if not messagebox.askyesno("Confirm", msg):
                return
        self.tree.delete(*self.tree.get_children())
        self.progress.configure(maximum=len(orders), value=0)
        self.btn_open.configure(state="disabled")
        self._set_running(True)
        self.stop_flag.clear()
        batch = dt.datetime.now().strftime("%Y%m%d%H%M%S")
        settings = engine.Settings(s.get("base_url", ""), s.get("username", ""), s.get("password", ""),
                                   s.get("source_system") or "OPS", s.get("currency") or "USD",
                                   s.get("default_uom") or "Each")
        numberer = OrderNumberer(s.get("initials") or "XX", config.sequence_file())
        self.worker = threading.Thread(target=self._work,
                                       args=(path, orders, settings, batch, validate_only, numberer),
                                       daemon=True)
        self.worker.start()

    def _work(self, path, orders, settings, batch, validate_only, numberer):
        try:
            engine.process_orders(
                orders, settings, numberer.next,
                progress=lambda i, n, o: self.events.put(("row", i, n, o)),
                validate_only=validate_only, should_stop=self.stop_flag.is_set)
            p = Path(path)
            suffix = "check" if validate_only else "results"
            out = p.with_name(f"{p.stem}_{suffix}_{batch}.xlsx")
            engine.write_results(path, orders, str(out))
            self.events.put(("done", orders, str(out)))
        except Exception as exc:
            self.events.put(("error", exc))

    def stop(self):
        self.stop_flag.set()
        self.status_var.set("Stopping after the current order…")

    def _set_running(self, running):
        st = "disabled" if running else "normal"
        self.btn_run.configure(state=st)
        self.btn_check.configure(state=st)
        self.btn_stop.configure(state="normal" if running else "disabled")

    def _poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                if ev[0] == "row":
                    _, i, n, o = ev
                    rows = f"{o.rows[0].excel_row}-{o.rows[-1].excel_row}" if len(o.rows) > 1 else str(o.first_row)
                    tag = "ok" if o.status in ("Created", "Valid") else "bad"
                    self.tree.insert("", "end", tags=(tag,), values=(
                        rows, o.header.get("customer") or "", o.header.get("customer_po") or "",
                        len(o.rows), o.status, o.source_ref, o.order_number, o.message))
                    self.progress.configure(value=i)
                    self.status_var.set(f"Processed {i} of {n} orders…")
                elif ev[0] == "done":
                    _, orders, out = ev
                    self._set_running(False)
                    self.results_path = out
                    self.btn_open.configure(state="normal")
                    counts = {}
                    for o in orders:
                        counts[o.status] = counts.get(o.status, 0) + 1
                    summary = ", ".join(f"{v} {k.lower()}" for k, v in counts.items())
                    self.status_var.set(f"Finished: {summary}. Results saved to {Path(out).name}")
                elif ev[0] == "error":
                    self._set_running(False)
                    messagebox.showerror("Error", str(ev[1]))
                    self.status_var.set("Stopped because of an error.")
        except queue.Empty:
            pass
        self.after(150, self._poll)

    def open_results(self):
        if self.results_path and os.path.exists(self.results_path):
            os.startfile(self.results_path)  # type: ignore[attr-defined]  (Windows only)


def main():
    App().mainloop()
