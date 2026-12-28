"""Small English desktop interface, based on the original Tkinter workflow."""
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk
from tkinter.scrolledtext import ScrolledText

from .pipeline import run_pipeline


def launch():
    window = tk.Tk()
    window.title("Academic Quality Assessment Toolkit")
    window.geometry("760x555")
    outer = ttk.Frame(window, padding=20)
    outer.pack(fill="both", expand=True)
    ttk.Label(outer, text="Academic Quality Assessment", font=("TkDefaultFont", 18, "bold")).pack(anchor="w")
    ttk.Label(outer, text="Local reports from aggregate course survey exports. AI disabled.").pack(anchor="w", pady=(3, 12))
    values = {k: tk.StringVar() for k in ("input", "output", "title", "year", "intro")}
    values["title"].set("Course evaluation report")
    for key, title, pick in (("input", "Survey export directory", "dir"),
                             ("output", "Empty output directory", "dir"),
                             ("title", "Report title", None),
                             ("year", "Academic year", None),
                             ("intro", "Optional introduction PDF", "pdf")):
        row = ttk.Frame(outer)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text=title, width=28).pack(side="left")
        ttk.Entry(row, textvariable=values[key]).pack(side="left", fill="x", expand=True)
        if pick:
            def choose(k=key, mode=pick):
                path = filedialog.askdirectory() if mode == "dir" else filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
                if path:
                    values[k].set(path)
            ttk.Button(row, text="Browse", command=choose).pack(side="left", padx=(6, 0))

    controls = ttk.Frame(outer)
    controls.pack(fill="x", pady=(16, 8))
    progress = ttk.Progressbar(controls, mode="indeterminate")
    status = tk.StringVar(value="Ready")
    q = queue.Queue()
    logs = ScrolledText(outer, height=12, state="disabled", wrap="word")
    logs.pack(fill="both", expand=True)
    def write_log(message):
        logs.configure(state="normal"); logs.insert("end", message+"\n"); logs.see("end"); logs.configure(state="disabled")
    def start():
        data = {k:v.get().strip() for k,v in values.items()}
        if not all(data[k] for k in ("input", "output", "title", "year")):
            write_log("Enter the input, output, report title and year.")
            return
        button.configure(state="disabled"); progress.start(10); status.set("Processing")
        def worker():
            try:
                result = run_pipeline(Path(data["input"]), Path(data["output"]), title=data["title"],
                                      year=data["year"], intro=Path(data["intro"]) if data["intro"] else None,
                                      log=lambda msg:q.put(("log",msg)))
                q.put(("done", f"Saved {result.name}"))
            except Exception as exc:
                q.put(("done", f"Error: {exc}"))
        threading.Thread(target=worker, daemon=True).start()
    button = ttk.Button(controls, text="Generate report", command=start)
    button.pack(side="left")
    progress.pack(side="left", padx=12)
    ttk.Label(controls, textvariable=status).pack(side="left")
    def drain():
        while not q.empty():
            kind, message = q.get_nowait()
            write_log(message)
            if kind == "done":
                progress.stop(); button.configure(state="normal"); status.set(message)
        window.after(100, drain)
    window.after(100, drain)
    window.mainloop()
