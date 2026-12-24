"""Desktop GUI (tkinter) for pdf-to-word, aimed at double-click use on Windows 11.

    pdf-to-word-gui [INPUT.pdf or folder ...]

The window holds a queue of PDFs (add, add folder, or drag and drop) and drives
the same batch runner as the CLI, so atomic no-clobber writes and source-PDF
immutability are unchanged. Files are converted one at a time on a worker
thread; log records and progress reach the window through a queue.

On Windows, PyMuPDF (and so pdf2docx) is skipped by default, because managed
Windows 11 PCs frequently block its _extra.pyd with Application Control. Set
PDF_TO_WORD_DISABLE_BACKENDS yourself (even to an empty string) to override, or
tick "Allow PyMuPDF / pdf2docx" in the window.
"""

from __future__ import annotations

import io
import logging
import os
import queue
import subprocess
import sys
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from . import __version__, backends, batch
from .backends import ENV_DISABLE

GUI_MODES = ("auto", "layout", "ocr")
PYMUPDF_BACKENDS = ("pymupdf", "pdf2docx")

log = logging.getLogger("pdf_to_word")


# --------------------------------------------------------------------------- testable core
def apply_platform_defaults(env: Optional[dict] = None, platform: Optional[str] = None) -> bool:
    """On Windows, disable PyMuPDF unless the user already set PDF_TO_WORD_DISABLE_BACKENDS.

    Returns True when the default was applied.
    """
    env = os.environ if env is None else env
    platform = sys.platform if platform is None else platform
    if platform.startswith("win") and ENV_DISABLE not in env:
        env[ENV_DISABLE] = "pymupdf"
        return True
    return False


def pymupdf_allowed(env: Optional[dict] = None) -> bool:
    env = os.environ if env is None else env
    names = {p.strip().lower() for p in env.get(ENV_DISABLE, "").replace(";", ",").split(",")}
    return not ({"pymupdf", "fitz", "pdf2docx"} & names)


def set_pymupdf_allowed(allowed: bool, env: Optional[dict] = None) -> None:
    """Edit PDF_TO_WORD_DISABLE_BACKENDS in place, keeping any other entries, and reset probes."""
    env = os.environ if env is None else env
    names = [p.strip() for p in env.get(ENV_DISABLE, "").replace(";", ",").split(",") if p.strip()]
    names = [n for n in names if n.lower() not in ("pymupdf", "fitz", "pdf2docx")]
    if not allowed:
        names.insert(0, "pymupdf")
    env[ENV_DISABLE] = ",".join(names)
    backends.reset_cache()


@dataclass
class Job:
    items: list  # planned batch.BatchItem objects
    mode: str = "auto"
    ocr_flat: bool = False
    overwrite: bool = False
    lang: str = "eng"
    stop: threading.Event = field(default_factory=threading.Event)


class QueueLogHandler(logging.Handler):
    def __init__(self, events: "queue.Queue"):
        super().__init__(logging.INFO)
        self.events = events
        self.setFormatter(logging.Formatter("%(asctime)s  %(levelname)s  %(message)s", "%H:%M:%S"))

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.events.put(("log", self.format(record)))
        except Exception:  # pragma: no cover - never let logging kill the worker
            self.handleError(record)


def run_job(job: Job, events: "queue.Queue") -> None:
    """Convert every item in ``job``. Never raises.

    Events: ("log", text), ("started", index), ("progress", index, done, total),
    ("result", index, record) for each file, then one ("finished", records).
    """
    from .ocr import OCROptions

    def on_event(kind: str, index: int, data) -> None:
        if kind == "started":
            events.put(("started", index))
        elif kind == "progress":
            events.put(("progress", index, *data))
        else:
            for line in describe(data):
                events.put(("log", line))
            events.put(("result", index, data))

    handler = QueueLogHandler(events)
    log.addHandler(handler)
    previous_level = log.level
    if log.level == logging.NOTSET or log.level > logging.INFO:
        log.setLevel(logging.INFO)
    records: list = []
    try:
        if job.mode not in GUI_MODES:
            raise ValueError(f"unknown mode {job.mode!r}")
        options = dict(
            mode=job.mode,
            overwrite=job.overwrite,
            ocr_options=OCROptions(lang=job.lang or "eng", layout=not job.ocr_flat),
        )
        records = batch.run_batch(job.items, options, on_event=on_event, stop=job.stop)
    except Exception as exc:  # unexpected: show it rather than die silently
        log.debug("GUI job failed", exc_info=True)
        events.put(("log", f"ERROR: Unexpected error: {type(exc).__name__}: {exc}"))
    finally:
        log.removeHandler(handler)
        log.setLevel(previous_level)
        events.put(("finished", records))


def describe(record: dict) -> list:
    """Log lines for one finished file. Warnings are already logged by the converter."""
    if record["status"] == batch.OK:
        how = record["method"]
        if record["fallback_reason"]:
            how += f" (fallback: {record['fallback_reason']})"
        return [f"Saved {record['output']} using {how} in {record['duration_s']}s"]
    if record["status"] == batch.EXISTS:
        return [f"Skipped: {record['output']} already exists. Tick 'Overwrite existing .docx' or change the output folder."]
    if record["status"] == batch.CANCELLED:
        return [record["error"]]
    return [f"ERROR: {record['source']}: {record['error']}"]


def doctor_report() -> str:
    from .converter import select_auto_backend
    from .doctor import doctor

    buf = io.StringIO()
    doctor(out=buf)
    buf.write(f"\nPDF_TO_WORD_DISABLE_BACKENDS={os.environ.get(ENV_DISABLE, '')!r}\n")
    buf.write(f"Backend for digital PDFs right now: {select_auto_backend()}\n")
    return buf.getvalue()


def open_in_file_manager(path: Path) -> None:
    folder = path if path.is_dir() else path.parent
    if sys.platform.startswith("win"):
        if path.is_file():
            subprocess.Popen(["explorer", "/select,", str(path)])
        else:
            os.startfile(str(folder))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", str(path)] if path.is_file() else ["open", str(folder)])
    else:
        subprocess.Popen(["xdg-open", str(folder)])


# --------------------------------------------------------------------------- Tk window
QUEUED, CONVERTING = "Queued", "Converting…"
STATUS_LABELS = {
    batch.OK: "Done",
    batch.EXISTS: "Skipped (exists)",
    batch.FAILED: "Failed",
    batch.CANCELLED: QUEUED,  # stopped before it started: still waiting
}


class App:
    POLL_MS = 100

    def __init__(self, root, initial: Optional[list] = None):
        import tkinter as tk
        from tkinter import font as tkfont
        from tkinter import ttk
        from tkinter.scrolledtext import ScrolledText

        from .windrop import enable_file_drop

        self.tk, self.ttk = tk, ttk
        self.root = root
        self.events: "queue.Queue" = queue.Queue()
        self.worker: Optional[threading.Thread] = None
        self.job: Optional[Job] = None
        self.sources: list = []  # queue order; row id in the table == str(index)
        self.records: dict = {}  # index -> last record
        self.last_output: Optional[Path] = None
        self._finished_files = 0

        root.title(f"PDF to Word {__version__}")
        root.minsize(720, 600)
        pad = {"padx": 8, "pady": 4}

        frm = ttk.Frame(root, padding=10)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        self.out_var = tk.StringVar()
        self.mode_var = tk.StringVar(value="auto")
        self.flat_var = tk.BooleanVar(value=False)
        self.overwrite_var = tk.BooleanVar(value=False)
        self.lang_var = tk.StringVar(value="eng")
        self.pymupdf_var = tk.BooleanVar(value=pymupdf_allowed())
        self.status_var = tk.StringVar()

        tools = ttk.Frame(frm)
        tools.grid(row=0, column=0, columnspan=3, sticky="ew", **pad)
        ttk.Button(tools, text="Add PDFs…", command=self.pick_pdfs).pack(side="left")
        ttk.Button(tools, text="Add folder…", command=self.pick_folder).pack(side="left", padx=6)
        self.remove_btn = ttk.Button(tools, text="Remove selected", command=self.remove_selected)
        self.remove_btn.pack(side="left")
        self.clear_btn = ttk.Button(tools, text="Clear", command=self.clear)
        self.clear_btn.pack(side="left", padx=6)

        box = ttk.Frame(frm)
        box.grid(row=1, column=0, columnspan=3, sticky="nsew", **pad)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        # ttk's fixed 20 px rows clip the text on high-DPI screens
        line = tkfont.nametofont("TkDefaultFont").metrics("linespace")
        ttk.Style(root).configure("Treeview", rowheight=line + 6)
        columns = ("file", "status", "detail", "folder")
        self.table = ttk.Treeview(box, columns=columns, show="headings", height=6)
        for name, title, width, stretch in (
            ("file", "PDF", 10 * line, True),
            ("status", "Status", 9 * line, False),
            ("detail", "Result", 12 * line, True),
            ("folder", "Folder", 10 * line, True),
        ):
            self.table.heading(name, text=title, anchor="w")
            self.table.column(name, width=width, stretch=stretch, anchor="w")
        scroll = ttk.Scrollbar(box, orient="vertical", command=self.table.yview)
        self.table.configure(yscrollcommand=scroll.set)
        self.table.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.table.bind("<Delete>", lambda _e: self.remove_selected())
        self.table.bind("<Double-1>", lambda _e: self.show_output())
        frm.rowconfigure(1, weight=2)

        ttk.Label(frm, text="Output folder").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.out_var).grid(row=2, column=1, sticky="ew", **pad)
        ttk.Button(frm, text="Browse…", command=self.pick_output).grid(row=2, column=2, **pad)
        ttk.Label(frm, text="Leave empty to save each Word file beside its PDF.", foreground="#555").grid(
            row=3, column=1, columnspan=2, sticky="w", padx=8
        )

        opts = ttk.LabelFrame(frm, text="Options", padding=8)
        opts.grid(row=4, column=0, columnspan=3, sticky="ew", **pad)
        ttk.Label(opts, text="Mode").grid(row=0, column=0, sticky="w")
        mode = ttk.Combobox(opts, textvariable=self.mode_var, values=GUI_MODES, state="readonly", width=10)
        mode.grid(row=0, column=1, sticky="w", padx=(4, 16))
        ttk.Label(opts, text="OCR language").grid(row=0, column=2, sticky="w")
        ttk.Entry(opts, textvariable=self.lang_var, width=12).grid(row=0, column=3, sticky="w", padx=(4, 16))
        ttk.Checkbutton(opts, text="Plain OCR text (no layout)", variable=self.flat_var).grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(6, 0)
        )
        ttk.Checkbutton(opts, text="Overwrite existing .docx", variable=self.overwrite_var).grid(
            row=1, column=2, columnspan=2, sticky="w", pady=(6, 0)
        )
        self.pymupdf_check = ttk.Checkbutton(
            opts,
            text="Allow PyMuPDF / pdf2docx (best layout; may be blocked by Windows Application Control)",
            variable=self.pymupdf_var,
            command=self.toggle_pymupdf,
        )
        self.pymupdf_check.grid(row=2, column=0, columnspan=4, sticky="w", pady=(6, 0))
        ttk.Label(
            opts,
            text="auto: best available backend, OCR for scans · layout: pdfplumber only · ocr: always OCR",
            foreground="#555",
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(6, 0))

        btns = ttk.Frame(frm)
        btns.grid(row=5, column=0, columnspan=3, sticky="ew", **pad)
        self.convert_btn = ttk.Button(btns, text="Convert", command=self.start)
        self.convert_btn.pack(side="left")
        self.stop_btn = ttk.Button(btns, text="Stop after this file", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=6)
        self.open_btn = ttk.Button(btns, text="Show output", command=self.show_output, state="disabled")
        self.open_btn.pack(side="left")
        self.doctor_btn = ttk.Button(btns, text="Doctor (check setup)", command=self.run_doctor)
        self.doctor_btn.pack(side="left", padx=6)
        ttk.Button(btns, text="Quit", command=root.destroy).pack(side="right")

        self.progress = ttk.Progressbar(frm, mode="determinate", maximum=1)
        self.progress.grid(row=6, column=0, columnspan=3, sticky="ew", **pad)
        ttk.Label(frm, textvariable=self.status_var).grid(row=7, column=0, columnspan=3, sticky="w", **pad)

        self.log = ScrolledText(frm, height=8, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.grid(row=8, column=0, columnspan=3, sticky="nsew", **pad)
        frm.rowconfigure(8, weight=1)

        # The callback runs inside the window procedure, so it only queues the paths.
        self.can_drop = enable_file_drop(root, lambda paths: self.events.put(("drop", paths)))
        self.status_var.set("Add PDFs, or drop them here." if self.can_drop else "Add PDFs to convert.")
        if initial:
            self.add_paths(initial)
        if os.environ.get(ENV_DISABLE):
            self.append(f"{ENV_DISABLE}={os.environ[ENV_DISABLE]} (PyMuPDF is skipped on this PC by default)")
        root.after(self.POLL_MS, self.drain)

    # ---- helpers
    @property
    def running(self) -> bool:
        return self.job is not None

    def append(self, line: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", line + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def set_row(self, index: int, status: str, detail: str = "") -> None:
        self.table.item(str(index), values=(self.sources[index].name, status, detail, str(self.sources[index].parent)))

    def row(self, index: int) -> tuple:
        return tuple(self.table.item(str(index), "values"))

    # ---- queue
    def add_paths(self, paths: list) -> None:
        """Queue files and the PDFs inside folders; files already queued are ignored."""
        have = {os.path.normcase(os.path.realpath(p)) for p in self.sources}
        added = 0
        for item in batch.expand_inputs(paths):
            if item.error:
                self.append(item.error)
            elif not batch.is_pdf_name(item.source.name):
                self.append(f"Not a PDF, ignored: {item.source}")
            elif os.path.normcase(os.path.realpath(item.source)) not in have:
                index = len(self.sources)
                self.sources.append(item.source)
                self.table.insert("", "end", iid=str(index))
                self.set_row(index, QUEUED)
                added += 1
        if not self.running:
            self.status_var.set(f"{added} added, {len(self.sources)} in the queue.")

    def remove_selected(self) -> None:
        if self.running:
            return
        drop = {int(i) for i in self.table.selection()}
        rows = [(self.sources[i], self.records.get(i), self.row(i)) for i in range(len(self.sources)) if i not in drop]
        self.clear()
        for index, (source, record, values) in enumerate(rows):
            self.sources.append(source)
            if record:
                self.records[index] = record
            self.table.insert("", "end", iid=str(index), values=values)
        self.status_var.set(f"{len(self.sources)} in the queue.")

    def clear(self) -> None:
        if self.running:
            return
        self.table.delete(*self.table.get_children())
        self.sources.clear()
        self.records.clear()
        self.progress.configure(value=0)
        self.status_var.set("Queue is empty.")

    def pick_pdfs(self) -> None:
        from tkinter import filedialog

        paths = filedialog.askopenfilenames(
            title="Choose PDFs", filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
        )
        if paths:
            self.add_paths(list(paths))

    def pick_folder(self) -> None:
        from tkinter import filedialog

        path = filedialog.askdirectory(title="Add every PDF in a folder", mustexist=True)
        if path:
            self.add_paths([path])

    def pick_output(self) -> None:
        from tkinter import filedialog

        path = filedialog.askdirectory(title="Save Word files in", initialdir=self.out_var.get().strip() or None)
        if path:
            self.out_var.set(str(Path(path)))

    def toggle_pymupdf(self) -> None:
        set_pymupdf_allowed(self.pymupdf_var.get())
        self.append(f"{ENV_DISABLE}={os.environ.get(ENV_DISABLE, '')!r}")

    def busy(self, on: bool) -> None:
        state = "disabled" if on else "normal"
        for button in (self.convert_btn, self.doctor_btn, self.remove_btn, self.clear_btn, self.pymupdf_check):
            button.configure(state=state)

    # ---- actions
    def plan(self) -> list:
        """Planned items still to convert. Finished files are redone only with Overwrite ticked."""
        items = [batch.BatchItem(i, source) for i, source in enumerate(self.sources)]
        out = self.out_var.get().strip()
        if out.lower().endswith(".docx") and len(items) == 1:
            planned = batch.plan_outputs(items, output=out)  # a typed file name still works for one PDF
        else:
            planned = batch.plan_outputs(items, output_dir=out or None)
        done = {i for i, r in self.records.items() if r["status"] == batch.OK}
        return [item for item in planned if self.overwrite_var.get() or item.index not in done]

    def start(self) -> None:
        from tkinter import messagebox

        if not self.sources:
            messagebox.showwarning("PDF to Word", "Add at least one PDF first.")
            return
        items = self.plan()
        if not items:
            messagebox.showinfo(
                "PDF to Word", "Every file in the queue is already converted.\n\nTick 'Overwrite existing .docx' to redo them."
            )
            return
        for item in items:
            self.set_row(item.index, QUEUED, item.note or "")
            if item.note:
                self.append(f"{item.source}: {item.note}")
        self.job = Job(
            items=items,
            mode=self.mode_var.get(),
            ocr_flat=self.flat_var.get(),
            overwrite=self.overwrite_var.get(),
            lang=self.lang_var.get().strip(),
        )
        self._finished_files = 0
        self.busy(True)
        self.stop_btn.configure(state="normal")
        self.progress.configure(maximum=len(items), value=0)
        self.status_var.set("Converting…")
        self.worker = threading.Thread(target=run_job, args=(self.job, self.events), daemon=True)
        self.worker.start()

    def stop(self) -> None:
        if self.job:
            self.job.stop.set()
            self.stop_btn.configure(state="disabled")
            self.append("Stopping after the current file…")

    def run_doctor(self) -> None:
        self.busy(True)
        self.status_var.set("Checking dependencies…")

        def work() -> None:
            try:
                self.events.put(("doctor", doctor_report()))
            except Exception as exc:
                self.events.put(("doctor", f"Doctor failed: {exc}"))

        threading.Thread(target=work, daemon=True).start()

    def show_output(self) -> None:
        """Open the folder of the selected finished file, else of the latest one."""
        target = self.last_output
        for row in self.table.selection():
            record = self.records.get(int(row))
            if record and record["status"] == batch.OK:
                target = Path(record["output"])
                break
        if target:
            try:
                open_in_file_manager(target)
            except OSError as exc:
                self.append(f"Could not open the folder: {exc}")

    # ---- events
    def drain(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                getattr(self, "_on_" + event[0])(*event[1:])
        except queue.Empty:
            pass
        self.root.after(self.POLL_MS, self.drain)

    def _on_log(self, text: str) -> None:
        self.append(text)

    def _on_drop(self, paths: list) -> None:
        self.add_paths(paths)

    def _on_started(self, index: int) -> None:
        self.set_row(index, CONVERTING)
        self.table.see(str(index))
        position = f"{self._finished_files + 1} of {len(self.job.items)}"
        self.status_var.set(f"Converting {position}: {self.sources[index].name}")

    def _on_progress(self, index: int, done: int, total: int) -> None:
        self.set_row(index, f"OCR page {done} of {total}")
        self.progress.configure(value=self._finished_files + done / max(total, 1))

    def _on_result(self, index: int, record: dict) -> None:
        self.records[index] = record
        ok = record["status"] == batch.OK
        self.set_row(index, STATUS_LABELS[record["status"]], Path(record["output"]).name if ok else record["error"])
        if ok:
            self.last_output = Path(record["output"])
            self.open_btn.configure(state="normal")
        self._finished_files += 1
        self.progress.configure(value=self._finished_files)

    def _on_finished(self, records: list) -> None:
        from tkinter import messagebox

        self.job = None
        self.busy(False)
        self.stop_btn.configure(state="disabled")
        summary = batch.summary_text(records) if records else "Conversion failed; see the log."
        self.status_var.set(f"Finished: {summary}")
        self.append(summary)
        bad = [r for r in records if r["status"] in (batch.FAILED, batch.EXISTS)]
        if bad or not records:
            lines = [f"{Path(r['source']).name}: {r['error']}" for r in bad[:5]]
            if len(bad) > 5:
                lines.append(f"…and {len(bad) - 5} more (see the Result column)")
            messagebox.showwarning("PDF to Word", "\n\n".join([summary, *lines]))

    def _on_doctor(self, report: str) -> None:
        self.busy(False)
        self.status_var.set("Dependency check finished.")
        self.append(report.rstrip())


def _enable_hidpi() -> None:
    if sys.platform.startswith("win"):
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:
            pass


def main(argv: Optional[list] = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    # A windowed exe (PyInstaller console=False) has no stdout/stderr; libraries that
    # print or log to them would crash, so point them at the null device.
    batch.ensure_streams()
    apply_platform_defaults()
    logging.getLogger("pdf_to_word").setLevel(logging.INFO)
    try:
        import tkinter as tk
    except ImportError:
        print("tkinter is not available in this Python; use the pdf-to-word command instead.", file=sys.stderr)
        return 2
    _enable_hidpi()
    root = tk.Tk()
    App(root, initial=[a for a in argv if not a.startswith("-")])
    root.mainloop()
    return 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
