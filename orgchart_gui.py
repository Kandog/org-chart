"""Desktop window for the org chart generator.

Pick an Excel file (or a folder of Excel files), a destination folder and the
options, then press Generate. Uses the same engine as orgchart.py.

    .venv\\Scripts\\pythonw orgchart_gui.py      (or double-click OrgChart.bat)
"""

from __future__ import annotations

import json
import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import orgchart

if getattr(sys, "frozen", False):
    # packaged .exe: keep settings per user, the exe folder may be read-only
    SETTINGS_FILE = Path(os.environ.get("APPDATA", Path.home())) / "OrgChartGenerator" / "settings.json"
else:
    SETTINGS_FILE = orgchart.HERE / "orgchart_gui_settings.json"
FILE_SEP = "; "
PAGE_LABELS = {
    "tabloid": "Tabloid 11 x 17 (landscape)",
    "legal": "Legal 8.5 x 14 (landscape)",
    "letter": "Letter 8.5 x 11 (landscape)",
    "auto": "Auto - one page sized to the whole chart",
}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Org Chart Generator")
        icon = orgchart.BUNDLE / "assets" / "orgchart.ico"
        if icon.is_file():
            try:
                self.iconbitmap(default=str(icon))
            except tk.TclError:
                pass
        self.minsize(720, 560)
        self.msgs: queue.Queue = queue.Queue()
        self.last_pdfs: list[Path] = []
        self.worker: threading.Thread | None = None

        s = self._load_settings()
        default_src = str(orgchart.DEFAULT_DATA) if orgchart.DEFAULT_DATA.is_dir() else ""
        self.source = tk.StringVar(value=s.get("source", default_src))
        self.dest = tk.StringVar(value=s.get("dest", str(orgchart.DEFAULT_OUT)))
        self.page = tk.StringVar(value=PAGE_LABELS.get(s.get("page", "tabloid"), PAGE_LABELS["tabloid"]))
        self.split = tk.BooleanVar(value=s.get("split", True))
        mode = s.get("pdf", "one")
        self.pdf_mode = tk.StringVar(value=mode if mode in orgchart.PDF_MODES else "one")
        self.date = tk.StringVar(value=orgchart.today_text())
        self.complement = tk.StringVar(value="")
        self.show_complement = tk.BooleanVar(value=s.get("show_complement", False))
        self.use_logo = tk.BooleanVar(value=s.get("use_logo", True))
        # blank = the built-in logo; only a custom image path is shown/saved
        saved_logo = s.get("logo", "")
        if saved_logo and (not Path(saved_logo).is_file() or Path(saved_logo) == orgchart.DEFAULT_LOGO):
            saved_logo = ""
        self.logo = tk.StringVar(value=saved_logo)
        self.open_when_done = tk.BooleanVar(value=s.get("open_when_done", True))
        self.found = tk.StringVar()

        self._build()
        self.source.trace_add("write", lambda *_: self._update_found())
        self.page.trace_add("write", lambda *_: self._update_states())
        self.use_logo.trace_add("write", lambda *_: self._update_states())
        self.show_complement.trace_add("write", lambda *_: self._update_states())
        self._update_found()
        self._update_states()
        self.after(100, self._drain)

    # ------------------------------------------------------------------ UI
    def _build(self):
        pad = {"padx": 6, "pady": 4}
        root = ttk.Frame(self, padding=10)
        root.pack(fill="both", expand=True)
        root.columnconfigure(1, weight=1)

        # source / destination
        io = ttk.LabelFrame(root, text="Files", padding=8)
        io.grid(row=0, column=0, columnspan=2, sticky="ew")
        io.columnconfigure(1, weight=1)

        ttk.Label(io, text="Source data:").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(io, textvariable=self.source).grid(row=0, column=1, sticky="ew", **pad)
        ttk.Button(io, text="File(s)...", command=self._pick_files).grid(row=0, column=2, **pad)
        ttk.Button(io, text="Folder...", command=self._pick_source_folder).grid(row=0, column=3, **pad)
        ttk.Label(io, textvariable=self.found, foreground="#555").grid(row=1, column=1, columnspan=3, sticky="w", padx=6)

        ttk.Label(io, text="Destination folder:").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(io, textvariable=self.dest).grid(row=2, column=1, sticky="ew", **pad)
        ttk.Button(io, text="Folder...", command=self._pick_dest).grid(row=2, column=2, **pad)
        ttk.Button(io, text="Open", command=self._open_dest).grid(row=2, column=3, **pad)

        # options
        op = ttk.LabelFrame(root, text="Options", padding=8)
        op.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        op.columnconfigure(1, weight=1)

        ttk.Label(op, text="Page size:").grid(row=0, column=0, sticky="w", **pad)
        ttk.Combobox(op, textvariable=self.page, values=list(PAGE_LABELS.values()),
                     state="readonly", width=42).grid(row=0, column=1, sticky="w", **pad)
        self.split_chk = ttk.Checkbutton(op, text="Split big charts across pages", variable=self.split)
        self.split_chk.grid(row=1, column=1, columnspan=3, sticky="w", **pad)

        ttk.Label(op, text="PDF output:").grid(row=2, column=0, sticky="w", **pad)
        f = ttk.Frame(op)
        f.grid(row=2, column=1, columnspan=3, sticky="w")
        ttk.Radiobutton(f, text="All divisions in one PDF", value="one",
                        variable=self.pdf_mode).pack(side="left", padx=6)
        ttk.Radiobutton(f, text="One PDF per division", value="per-division",
                        variable=self.pdf_mode).pack(side="left", padx=6)

        ttk.Label(op, text='"Updated" date:').grid(row=3, column=0, sticky="w", **pad)
        ttk.Entry(op, textvariable=self.date, width=28).grid(row=3, column=1, sticky="w", **pad)

        ttk.Label(op, text="Approved Core Complement:").grid(row=4, column=0, sticky="w", **pad)
        f = ttk.Frame(op)
        f.grid(row=4, column=1, columnspan=3, sticky="w")
        ttk.Checkbutton(f, text="Show", variable=self.show_complement).pack(side="left", padx=6)
        self.complement_entry = ttk.Entry(f, textvariable=self.complement, width=10)
        self.complement_entry.pack(side="left", padx=6)
        ttk.Label(f, text="leave blank to count Regular positions from the data (a number is used only for a one-chart file)",
                  foreground="#555").pack(side="left")

        ttk.Label(op, text="Logo:").grid(row=5, column=0, sticky="w", **pad)
        ttk.Checkbutton(op, text="Show logo", variable=self.use_logo).grid(row=5, column=1, sticky="w", **pad)
        self.logo_entry = ttk.Entry(op, textvariable=self.logo)
        self.logo_entry.grid(row=6, column=1, sticky="ew", **pad)
        self.logo_btn = ttk.Button(op, text="Image...", command=self._pick_logo)
        self.logo_btn.grid(row=6, column=2, **pad)
        ttk.Label(op, text="leave blank for the built-in Kitchener logo", foreground="#555").grid(
            row=7, column=1, sticky="w", padx=6)

        ttk.Checkbutton(op, text="Open the PDF when finished", variable=self.open_when_done).grid(
            row=8, column=1, columnspan=3, sticky="w", **pad)

        # actions
        act = ttk.Frame(root)
        act.grid(row=2, column=0, columnspan=2, sticky="ew", pady=8)
        self.gen_btn = ttk.Button(act, text="Generate Org Chart", command=self._generate)
        self.gen_btn.pack(side="left")
        self.progress = ttk.Progressbar(act, mode="indeterminate", length=180)
        # only shown while generating
        ttk.Button(act, text="Close", command=self.destroy).pack(side="right")

        # log
        root.rowconfigure(3, weight=1)
        self.log = ScrolledText(root, height=10, state="disabled", font=("Consolas", 9))
        self.log.grid(row=3, column=0, columnspan=2, sticky="nsew")

    # ------------------------------------------------------------------ pickers
    def _initial_dir(self, value: str) -> str:
        p = Path(value.split(FILE_SEP)[0]) if value else orgchart.HERE
        return str(p if p.is_dir() else p.parent if p.parent.is_dir() else orgchart.HERE)

    def _pick_files(self):
        files = filedialog.askopenfilenames(
            title="Choose Excel file(s)", initialdir=self._initial_dir(self.source.get()),
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if files:
            self.source.set(FILE_SEP.join(files))

    def _pick_source_folder(self):
        d = filedialog.askdirectory(title="Choose a folder of Excel files",
                                    initialdir=self._initial_dir(self.source.get()))
        if d:
            self.source.set(d)

    def _pick_dest(self):
        d = filedialog.askdirectory(title="Choose destination folder",
                                    initialdir=self._initial_dir(self.dest.get()))
        if d:
            self.dest.set(d)

    def _pick_logo(self):
        f = filedialog.askopenfilename(
            title="Choose logo image", initialdir=self._initial_dir(self.logo.get()),
            filetypes=[("Images", "*.png *.jpg *.jpeg *.gif *.bmp"), ("All files", "*.*")])
        if f:
            self.logo.set(f)

    def _open_dest(self):
        d = Path(self.dest.get())
        if d.is_dir():
            os.startfile(d)
        else:
            messagebox.showinfo("Org Chart Generator", f"Folder does not exist yet:\n{d}")

    # ------------------------------------------------------------------ state
    def _source_files(self) -> list[Path]:
        raw = self.source.get().strip()
        if not raw:
            return []
        p = Path(raw)
        if p.is_dir():
            return orgchart.find_excel_files(p)
        return [Path(x.strip()) for x in raw.split(FILE_SEP.strip()) if x.strip()]

    def _update_found(self):
        files = self._source_files()
        missing = [f for f in files if not f.is_file()]
        if not self.source.get().strip():
            self.found.set("")
        elif missing:
            self.found.set(f"Not found: {missing[0]}")
        elif not files:
            self.found.set("No Excel files (.xlsx) in this folder")
        else:
            names = ", ".join(f.name for f in files[:4]) + (" ..." if len(files) > 4 else "")
            self.found.set(f"{len(files)} Excel file(s): {names}")

    def _page_key(self) -> str:
        return next((k for k, v in PAGE_LABELS.items() if v == self.page.get()), "tabloid")

    def _update_states(self):
        self.split_chk.state(["disabled"] if self._page_key() == "auto" else ["!disabled"])
        st = ["!disabled"] if self.use_logo.get() else ["disabled"]
        self.logo_entry.state(st)
        self.logo_btn.state(st)
        self.complement_entry.state(["!disabled"] if self.show_complement.get() else ["disabled"])

    # ------------------------------------------------------------------ run
    def _write(self, text: str):
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _generate(self):
        if self.worker and self.worker.is_alive():
            return
        files = self._source_files()
        if not files:
            messagebox.showwarning("Org Chart Generator", "Choose an Excel file or a folder with Excel files.")
            return
        missing = [f for f in files if not f.is_file()]
        if missing:
            messagebox.showwarning("Org Chart Generator", f"File not found:\n{missing[0]}")
            return
        dest = self.dest.get().strip()
        if not dest:
            messagebox.showwarning("Org Chart Generator", "Choose a destination folder.")
            return
        comp_txt = self.complement.get().strip()
        complement = None
        if comp_txt and self.show_complement.get():
            try:
                complement = int(comp_txt)
                if complement < 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Org Chart Generator",
                                       "Approved Core Complement must be a whole number (0 or more).")
                return
        logo = None
        if self.use_logo.get():
            custom = self.logo.get().strip()
            logo = Path(custom) if custom else orgchart.DEFAULT_LOGO

        kwargs = dict(files=files, out_dir=Path(dest), page=self._page_key(), split=self.split.get(),
                      logo=logo, complement=complement, updated=self.date.get().strip() or None,
                      pdf=self.pdf_mode.get(), show_complement=self.show_complement.get())
        self._save_settings()
        self._write(f"Generating {len(files)} chart(s) -> {dest}")
        self.gen_btn.state(["disabled"])
        self.progress.pack(side="left", padx=10)
        self.progress.start(12)

        def work():
            try:
                pdfs = orgchart.generate(**kwargs, log=lambda m: self.msgs.put(("log", m)))
                self.msgs.put(("done", pdfs))
            except Exception as e:  # unexpected failure: report it, keep the window alive
                self.msgs.put(("log", f"  ERROR: {e}"))
                self.msgs.put(("done", []))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def _drain(self):
        try:
            while True:
                kind, payload = self.msgs.get_nowait()
                if kind == "log":
                    self._write(str(payload).strip())
                elif kind == "done":
                    self.progress.stop()
                    self.progress.pack_forget()
                    self.gen_btn.state(["!disabled"])
                    self._write(f"Done: {len(payload)} PDF(s) written.\n")
                    if payload and self.open_when_done.get():
                        if self.pdf_mode.get() == "per-division":
                            # many small PDFs: open the folder(s) they're in
                            for folder in list(dict.fromkeys(p.parent for p in payload))[:5]:
                                os.startfile(folder)
                        else:
                            for pdf in payload[:5]:
                                os.startfile(pdf)
        except queue.Empty:
            pass
        self.after(100, self._drain)

    # ------------------------------------------------------------------ settings
    def _load_settings(self) -> dict:
        try:
            return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def _save_settings(self):
        data = {
            "source": self.source.get(), "dest": self.dest.get(), "page": self._page_key(),
            "split": self.split.get(), "pdf": self.pdf_mode.get(), "use_logo": self.use_logo.get(), "logo": self.logo.get(),
            "open_when_done": self.open_when_done.get(), "show_complement": self.show_complement.get(),
        }
        try:
            SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
            SETTINGS_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")
        except OSError:
            pass


if __name__ == "__main__":
    if len(sys.argv) > 1:
        # arguments given: behave like the command-line tool (same options as orgchart.py)
        orgchart.main()
    else:
        App().mainloop()
