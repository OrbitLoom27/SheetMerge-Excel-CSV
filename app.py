"""Excel & CSV merger. Run without arguments for the desktop app."""
import argparse
import sys
from pathlib import Path

import csv
import tempfile
from contextlib import closing

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell

NAME = "SheetMerge"
SUMMARY = "Match columns by name and remove duplicate rows in one workbook."
ACCENT = "#086648"
FIELDS = [('key', 'Unique column • optional', '', None)]


def sources(folder):
    if not folder.is_dir():
        raise ValueError("Choose an existing folder.")
    own = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve()
    found = []
    for path in folder.iterdir():
        if path.name.startswith((".", "~$", "~QL")) or path.is_symlink():
            continue
        if path.is_file() and path.resolve() != own and eligible(path):
            found.append(path)
    if not found:
        raise ValueError("No matching files in the top level of this folder.")
    return sorted(found, key=lambda p: (p.name.casefold(), p.name))


def eligible(path):
    return path.suffix.lower() in {".xlsx", ".csv"}


def read_rows(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            yield from csv.reader(stream)
    else:
        wb = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            for row in wb.worksheets[0]:
                if any(cell.data_type == "f" for cell in row):
                    raise ValueError(f"{path.name}: export formulas as values first.")
                yield [cell.value for cell in row]
        finally:
            wb.close()


def literal(sheet, value):
    if isinstance(value, str):
        if len(value) > 32767:
            raise ValueError("A cell is longer than the Excel limit.")
        cell = WriteOnlyCell(sheet, value=value)
        cell.data_type = "s"
        return cell
    return value


def process(files, opts, output):
    columns = None
    seen, rows, details = set(), [], []
    for path in files:
        read = kept = 0
        with closing(read_rows(path)) as stream:
            header = [str(v).strip() if v is not None else "" for v in next(stream, [])]
            if not header or not all(header) or len(set(header)) != len(header):
                raise ValueError(f"{path.name}: headers must be non-empty and unique.")
            if columns is None:
                columns = header
                if len(columns) > 16384:
                    raise ValueError("Too many columns for Excel.")
                if opts.key and opts.key not in columns:
                    raise ValueError(f"Unknown column: {opts.key}")
            if set(columns) != set(header):
                raise ValueError(f"{path.name}: column names do not match the first file.")
            order = [header.index(c) for c in columns]
            for line, raw in enumerate(stream, 2):
                if not any(v is not None and v != "" for v in raw):
                    continue
                if len(raw) != len(header):
                    raise ValueError(f"{path.name}, row {line}: unexpected field count.")
                row = tuple(raw[i] if raw[i] != "" else None for i in order)
                read += 1
                if opts.key:
                    value = row[columns.index(opts.key)]
                    key = None if value is None or not str(value).strip() else str(value).strip()
                else:
                    key = tuple(None if x is None else str(x) for x in row)
                if key is not None and key in seen:
                    continue
                seen.add(key)
                rows.append(row)
                kept += 1
                if len(rows) > 1048575:
                    raise ValueError("Too many rows for one Excel worksheet.")
        details.append(f"{path.name}: {read} rows, {kept} kept, {read-kept} duplicates")
    if output:
        wb = Workbook(write_only=True)
        sheet = wb.create_sheet("Merged")
        sheet.freeze_panes = "A2"
        sheet.append([literal(sheet, x) for x in columns])
        for row in rows:
            sheet.append([literal(sheet, x) for x in row])
        wb.save(output / "merged.xlsx")
    return [f"merged.xlsx | {len(rows)} rows | {len(columns)} columns", *details]


def execute(opts, apply=False, expected=None):
    folder = opts.folder.resolve()
    files = sources(folder)
    signature = []
    for path in files:
        info = path.stat()
        signature.append((path, info.st_size, info.st_mtime_ns, info.st_ino))
    if expected is not None and expected != signature:
        raise ValueError("Inputs changed since preview. Preview again.")
    if not apply:
        rows = process(files, opts, None)
        return [f"Preview only | {len(files)} inputs", "", *rows], signature
    # Each run gets a new directory outside the top-level input set.
    out = Path(tempfile.mkdtemp(prefix=NAME + "-", dir=folder))
    try:
        rows = process(files, opts, out)
    except Exception as exc:
        raise RuntimeError(f"{exc}\nOutput incomplete. Inspect {out}") from exc
    return [f"Output: {out}", "", *rows], signature


def parser():
    cli = argparse.ArgumentParser(description=SUMMARY)
    cli.add_argument("folder", type=Path, help="Input folder (top level only)")
    for key, label, default, choices in FIELDS:
        cli.add_argument("--" + key.replace("_", "-"), default=default,
                         choices=choices, help=f"{label} (default: {default})")
    cli.add_argument("--apply", action="store_true", help="Run instead of previewing")
    return cli


def desktop():
    import queue
    import threading
    import tkinter as tk
    from tkinter import filedialog, ttk, messagebox

    root = tk.Tk()
    root.title(NAME + "   ·   QuietLoop")
    root.geometry("860x650")
    root.minsize(740, 570)
    root.configure(bg="#f2f5f8")
    style = ttk.Style()
    style.theme_use("clam")
    style.configure("TButton", font=("Segoe UI", 10, "bold"), padding=(15, 9),
                    background="#e3e9f0", foreground="#17243d", borderwidth=0)
    style.map("TButton", background=[("active", "#d2dce8")])
    style.configure("Run.TButton", background=ACCENT, foreground="white")
    style.map("Run.TButton", background=[("disabled", "#ced7e3"), ("active", "#19314f")])
    style.configure("TCombobox", padding=6, arrowsize=15)
    style.configure("TEntry", padding=7)
    bar = tk.Frame(root, bg="#11213a", padx=26, pady=18)
    bar.pack(fill="x")
    tk.Label(bar, text=NAME, bg="#11213a", fg="white",
             font=("Segoe UI", 21, "bold")).pack(anchor="w")
    tk.Label(bar, text=SUMMARY, bg="#11213a", fg="#c8d9ec",
             font=("Segoe UI", 11)).pack(anchor="w")
    form = tk.Frame(root, bg="#f2f5f8", padx=26, pady=14)
    form.pack(fill="x")
    form.columnconfigure(1, weight=1)
    folder = tk.StringVar()
    values = {}
    inputs = []

    def label(row, title):
        tk.Label(form, text=title, bg="#f2f5f8", fg="#263853",
                 font=("Segoe UI", 10, "bold")).grid(row=row, column=0, sticky="w", padx=(0, 18))

    def browse():
        selected = filedialog.askdirectory(mustexist=True)
        if selected:
            folder.set(selected)

    label(0, "Input folder")
    path = ttk.Entry(form, textvariable=folder, font=("Segoe UI", 10))
    path.grid(row=0, column=1, sticky="ew", pady=4)
    chooser = ttk.Button(form, text="Browse…", command=browse)
    chooser.grid(row=0, column=2, padx=(10, 0))
    inputs.extend([(path, "normal"), (chooser, "normal")])
    for idx, (key, title, default, choices) in enumerate(FIELDS, 1):
        label(idx, title)
        var = values[key] = tk.StringVar(value=default)
        if choices:
            box = ttk.Combobox(form, textvariable=var, values=choices, state="readonly")
        else:
            box = ttk.Entry(form, textvariable=var, font=("Segoe UI", 10))
        box.grid(row=idx, column=1, columnspan=2, sticky="ew", pady=3)
        inputs.append((box, "readonly" if choices else "normal"))

    bottom = tk.Frame(root, bg="#f2f5f8", padx=26, pady=16)
    bottom.pack(side="bottom", fill="x")
    status = tk.StringVar(value="Choose a folder, then preview.")
    tk.Label(bottom, textvariable=status, bg="#f2f5f8", fg="#314766",
             font=("Segoe UI", 10)).pack(side="left")
    panel = tk.Frame(root, bg="white", padx=12, pady=10)
    panel.pack(fill="both", expand=True, padx=26)
    scroll = ttk.Scrollbar(panel)
    scroll.pack(side="right", fill="y")
    output = tk.Text(panel, font=("Consolas", 10), fg="#1e3453", wrap="word",
                     borderwidth=0, yscrollcommand=scroll.set, state="disabled")
    scroll.config(command=output.yview)
    output.pack(fill="both", expand=True)
    results = queue.Queue()
    snapshot = None
    busy = False

    def show(text):
        output.configure(state="normal")
        output.delete("1.0", "end")
        output.insert("end", text)
        output.configure(state="disabled")

    def reset(*_):
        nonlocal snapshot
        snapshot = None
        run_btn.configure(state="disabled")
        status.set("Preview required.")
        show("Preview will appear here. No files have been changed.")

    def work(opts, apply, expected):
        try:
            rows, signature = execute(opts, apply, expected)
            results.put((rows, signature, None))
        except Exception as exc:
            results.put((None, None, str(exc) or type(exc).__name__))

    def poll(apply):
        nonlocal snapshot, busy
        try:
            rows, signature, error = results.get_nowait()
        except queue.Empty:
            root.after(100, poll, apply)
            return
        busy = False
        for item, state in inputs:
            item.configure(state=state)
        snapshot = None if apply or error else signature
        run_btn.configure(state="normal" if snapshot is not None else "disabled")
        status.set("Check details" if error else ("Finished" if apply else "Preview ready"))
        show(error or "\n".join(rows))

    def begin(apply):
        nonlocal busy
        if busy or not folder.get().strip():
            return
        if apply and (snapshot is None or not messagebox.askokcancel(
                NAME, "Create a new output folder inside the selected folder?", parent=root)):
            return
        opts = argparse.Namespace(folder=Path(folder.get()),
                                  **{k: v.get() for k, v in values.items()})
        busy = True
        for item, _ in inputs:
            item.configure(state="disabled")
        run_btn.configure(state="disabled")
        status.set("Working…")
        threading.Thread(target=work, args=(opts, apply, snapshot)).start()
        root.after(100, poll, apply)

    run_btn = ttk.Button(bottom, text="Create output", command=lambda: begin(True),
                         style="Run.TButton", state="disabled")
    run_btn.pack(side="right")
    preview = ttk.Button(bottom, text="Preview", command=lambda: begin(False))
    preview.pack(side="right", padx=10)
    inputs.append((preview, "normal"))
    for var in [folder, *values.values()]:
        var.trace_add("write", reset)
    show("Preview first. Each run creates a new folder and keeps the original files.")
    root.protocol("WM_DELETE_WINDOW", lambda: None if busy else root.destroy())
    root.mainloop()


def main():
    if len(sys.argv) == 1:
        desktop()
        return 0
    cli = parser()
    opts = cli.parse_args()
    try:
        lines, _ = execute(opts, opts.apply)
        for line in lines:
            print(line)
        return 0
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
