"""
Risk Aggregation Tool – 12-Month Rolling Window
================================================
Double-click this file (or run  python aggregate_risk_12m.py) to open the window.
All missing packages are installed automatically on the first run.

Command-line usage (no window):
  python aggregate_risk_12m.py --no-gui
  python aggregate_risk_12m.py --no-gui -i "C:\\Data\\CPTTRANS"
  python aggregate_risk_12m.py --no-gui -i "C:\\Data\\CPTTRANS" -o "C:\\Data\\Output"
  python aggregate_risk_12m.py --no-gui --months 6

To build a standalone Windows .exe:
  → double-click  build_exe.bat
"""

# ── Auto-install missing packages ─────────────────────────────────────────────
import importlib, subprocess, sys

_REQUIRED = {
    "pandas":         "pandas",
    "openpyxl":       "openpyxl",
    "dateutil":       "python-dateutil",
    "rich":           "rich",
    "customtkinter":  "customtkinter",
}

for _module, _package in _REQUIRED.items():
    if importlib.util.find_spec(_module) is None:
        print(f"Installing {_package}…")
        subprocess.check_call([sys.executable, "-m", "pip", "install", _package, "-q"])

# ── Standard imports ──────────────────────────────────────────────────────────
import os
import re
import queue
import argparse
import threading
import tkinter as tk
from tkinter import filedialog
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import customtkinter as ctk
from dateutil.relativedelta import relativedelta
from rich.console import Console
from rich.panel import Panel
from rich.progress import (
    BarColumn,
    Progress,
    SpinnerColumn,
    TaskProgressColumn,
    TextColumn,
    TimeElapsedColumn,
)
from rich.prompt import Prompt
from rich.rule import Rule
from rich.table import Table

console = Console()


# ── Risk hierarchy ─────────────────────────────────────────────────────────────

class RiskLevel:
    LOW    = 1
    MEDIUM = 2
    HIGH   = 3

    HIERARCHY   = {"LOW": 1, "MEDIUM": 2, "HIGH": 3}
    REVERSE_MAP = {1: "LOW", 2: "MEDIUM", 3: "HIGH"}
    COLOUR      = {"LOW": "green", "MEDIUM": "yellow", "HIGH": "red", "UNKNOWN": "dim"}




# ── Filename helpers ───────────────────────────────────────────────────────────

def extract_date_from_filename(
    filename: str, folder_path: Optional[str] = None
) -> Tuple[Optional[int], Optional[int]]:
    """
    Return (year, month) extracted from a filename, or (None, None).

    Supported patterns
    ──────────────────
    • file_YYYY_MM.xlsx
    • FIN - T - MM.YYYY.xlsx  (with optional trailing text / REVU)
    • FIN - T -XXX_ up_MM.xlsx  →  year is taken from the parent folder path
    """
    # Pattern 1: file_YYYY_MM.xlsx
    m = re.search(r"file_(\d{4})_(\d{2})\.xlsx", filename)
    if m:
        return int(m.group(1)), int(m.group(2))

    # Pattern 2: FIN - T - MM.YYYY
    m = re.search(r"FIN\s*-\s*T\s*-\s*(\d{2})\.(\d{4})", filename)
    if m:
        return int(m.group(2)), int(m.group(1))

    # Pattern 3: FIN - T -XXX_ up_MM  (year from folder path)
    m = re.search(r"FIN\s*-\s*T\s*-.*?up[_\s]*(\d{2})", filename)
    if m and folder_path:
        month = int(m.group(1))
        year_matches = re.findall(r"(\d{4})", folder_path)
        if year_matches:
            return int(year_matches[-1]), month

    return None, None


def get_target_months(
    current_date: datetime, num_months: int = 12
) -> List[Tuple[int, int]]:
    """Return (year, month) tuples for the current month plus the previous num_months."""
    months = [(current_date.year, current_date.month)]
    for i in range(1, num_months + 1):
        d = current_date - relativedelta(months=i)
        months.append((d.year, d.month))
    return months


# ── File discovery ─────────────────────────────────────────────────────────────

def find_files_in_folder(
    base_path: str,
    target_months: List[Tuple[int, int]],
) -> Tuple[List[str], Dict[Tuple[int, int], List[str]]]:
    """
    Recursively search base_path for .xlsx files whose names match target_months.

    Returns
    ───────
    • Sorted list of matching file paths
    • Dict of (year, month) → [paths] for months that have more than one file
    """
    found:    List[str]                          = []
    by_month: Dict[Tuple[int, int], List[str]] = {}
    base = Path(base_path)

    if not base.exists():
        console.print(f"[red]✗  Folder not found:[/] {base_path}")
        return [], {}

    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        transient=True,
        console=console,
    ) as progress:
        task = progress.add_task("Scanning for Excel files…", total=None)

        for xlsx in base.rglob("*.xlsx"):
            if xlsx.name.startswith("~$"):   # skip Excel lock files
                continue
            year, month = extract_date_from_filename(xlsx.name, str(xlsx.parent))
            if year and month and (year, month) in target_months:
                path_str = str(xlsx)
                found.append(path_str)
                by_month.setdefault((year, month), []).append(path_str)
                progress.update(task, description=f"Found [cyan]{xlsx.name}[/]")

    duplicates = {k: v for k, v in by_month.items() if len(v) > 1}
    return sorted(found), duplicates


# ── Duplicate validation ───────────────────────────────────────────────────────

def validate_duplicate_files(
    duplicates: Dict[Tuple[int, int], List[str]],
) -> Dict[Tuple[int, int], Optional[str]]:
    """
    When a month has several files, verify all copies have the same columns.

    Returns
    ───────
    Dict of (year, month) → file_to_use  (None if there is a column conflict)
    """
    validated: Dict[Tuple[int, int], Optional[str]] = {}
    conflicts: List[Tuple[int, int]] = []

    for (year, month), paths in duplicates.items():
        console.print(f"\n[bold]Validating {len(paths)} files for {year}-{month:02d}[/]")
        col_sets: Dict[str, Optional[set]] = {}

        for fp in paths:
            try:
                df = pd.read_excel(fp, nrows=0)
                col_sets[fp] = set(df.columns)
                console.print(f"  [dim]{Path(fp).name}[/]  →  {len(df.columns)} columns")
            except Exception as exc:
                console.print(f"  [red]✗  {Path(fp).name}:[/] {exc}")
                col_sets[fp] = None

        valid_cols = [c for c in col_sets.values() if c is not None]

        if not valid_cols:
            console.print(f"  [red]⚠  No readable file for {year}-{month:02d} – skipped[/]")
            conflicts.append((year, month))
            validated[(year, month)] = None
            continue

        first = valid_cols[0]
        if all(c == first for c in valid_cols):
            console.print("  [green]✓  Identical columns in all copies – using first file[/]")
            validated[(year, month)] = paths[0]
        else:
            console.print("  [red]⚠  Column mismatch – this month will be skipped[/]")
            for fp, cols in col_sets.items():
                if cols:
                    missing = first - cols
                    extra   = cols - first
                    if missing:
                        console.print(f"    [yellow]{Path(fp).name}[/] missing: {missing}")
                    if extra:
                        console.print(f"    [yellow]{Path(fp).name}[/] extra:   {extra}")
            conflicts.append((year, month))
            validated[(year, month)] = None

    if conflicts:
        console.print(
            f"\n[yellow]⚠  {len(conflicts)} month(s) skipped due to file conflicts: "
            + ", ".join(f"{y}-{m:02d}" for y, m in conflicts)
            + "[/]"
        )

    return validated


# ── Data reading & aggregation ─────────────────────────────────────────────────

def read_risk_data(file_path: str) -> pd.DataFrame:
    """Read the Account ID and RISK_IND columns from an Excel file."""
    try:
        df = pd.read_excel(file_path)
        required = ["Account ID", "RISK_IND"]
        missing = [c for c in required if c not in df.columns]
        if missing:
            console.print(
                f"  [yellow]⚠  Missing columns {missing} in {Path(file_path).name}[/]"
            )
            return pd.DataFrame()
        result = df[required].dropna(subset=required).copy()
        result["_source_file"] = Path(file_path).name
        return result
    except Exception as exc:
        console.print(f"  [red]✗  Error reading {Path(file_path).name}:[/] {exc}")
        return pd.DataFrame()


def aggregate_risk_levels(data: pd.DataFrame) -> Dict[str, str]:
    """Return {Account ID → highest risk label} from a combined DataFrame."""
    if data.empty:
        return {}
    data = data.copy()
    data["_risk_num"] = data["RISK_IND"].map(RiskLevel.HIERARCHY)
    max_risk = data.groupby("Account ID")["_risk_num"].max()
    return {
        str(aid): RiskLevel.REVERSE_MAP.get(v, "UNKNOWN")
        for aid, v in max_risk.items()
    }


def calculate_rolling_risk(
    file_path: str,
    all_files: List[str],
    num_months: int = 12,
) -> Dict[str, str]:
    """
    Build the risk map for one file using a rolling window ending at that
    file's own date (inclusive) and going back num_months months.
    """
    name   = Path(file_path).name
    folder = str(Path(file_path).parent)
    year, month = extract_date_from_filename(name, folder)

    if not year or not month:
        console.print(f"  [yellow]⚠  Cannot parse date from {name} – skipped[/]")
        return {}

    window = get_target_months(datetime(year, month, 1), num_months)
    frames: List[pd.DataFrame] = []

    for fp in all_files:
        y, m = extract_date_from_filename(Path(fp).name, str(Path(fp).parent))
        if y and m and (y, m) in window:
            df = read_risk_data(fp)
            if not df.empty:
                frames.append(df)

    if not frames:
        return {}

    return aggregate_risk_levels(pd.concat(frames, ignore_index=True))


# ── File updating ──────────────────────────────────────────────────────────────

def add_risk_column_to_files(
    file_paths: List[str],
    num_months: int = 12,
    output_folder: Optional[str] = None,
) -> Dict[str, str]:
    """
    Add the HIGHER_LEVEL_RISK_12M column to every file in file_paths.

    Returns a summary dict {filename → status message}.
    """
    summary: Dict[str, str] = {}

    with Progress(
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        TaskProgressColumn(),
        TimeElapsedColumn(),
        console=console,
    ) as progress:
        task = progress.add_task("Processing files…", total=len(file_paths))

        for fp in file_paths:
            name = Path(fp).name
            progress.update(task, description=f"[cyan]{name}[/]")

            try:
                risk_map = calculate_rolling_risk(fp, file_paths, num_months)

                if not risk_map:
                    summary[name] = "skipped – no risk data"
                    progress.advance(task)
                    continue

                df = pd.read_excel(fp)
                if "Account ID" not in df.columns:
                    summary[name] = "skipped – no Account ID column"
                    progress.advance(task)
                    continue

                df["HIGHER_LEVEL_RISK_12M"] = df["Account ID"].astype(str).map(risk_map)

                if output_folder:
                    out = Path(output_folder) / name
                    out.parent.mkdir(parents=True, exist_ok=True)
                else:
                    out = Path(fp)

                df.to_excel(out, index=False)
                summary[name] = f"ok – {len(risk_map)} accounts updated"

            except Exception as exc:
                summary[name] = f"error – {exc}"

            progress.advance(task)

    return summary


# ── Main process ───────────────────────────────────────────────────────────────

def run_process(
    base_path: str,
    num_months: int = 12,
    output_folder: Optional[str] = None,
) -> None:
    """End-to-end risk aggregation process."""

    # ── Banner ───────────────────────────────────────────────────────────────
    console.print(
        Panel.fit(
            "[bold white]Risk Aggregation Tool[/]  [dim]–[/]  "
            "[cyan]12-Month Rolling Window[/]\n"
            "[dim]Adds HIGHER_LEVEL_RISK_12M to every matching Excel file[/]",
            border_style="cyan",
            padding=(1, 4),
        )
    )
    console.print(f"[dim]Run date:[/]  {datetime.now().strftime('%d %B %Y  %H:%M')}\n")

    # ── Configuration recap ──────────────────────────────────────────────────
    cfg = Table(show_header=False, box=None, padding=(0, 2))
    cfg.add_column(style="dim", min_width=16)
    cfg.add_column(style="white")
    cfg.add_row("Input folder",  base_path)
    cfg.add_row(
        "Output folder",
        output_folder if output_folder else "[italic dim]overwrite originals[/]",
    )
    cfg.add_row("Rolling window", f"{num_months} months")
    console.print(cfg)

    # ── Target months ────────────────────────────────────────────────────────
    target_months = get_target_months(datetime.now(), num_months)

    months_tbl = Table(title="Target months", show_header=False, box=None, padding=(0, 1))
    months_tbl.add_column(style="cyan")
    # Display months in rows of 6
    for chunk in [target_months[i : i + 6] for i in range(0, len(target_months), 6)]:
        months_tbl.add_row("  ".join(f"{y}-{m:02d}" for y, m in chunk))
    console.print()
    console.print(months_tbl)

    # ── Scan for files ───────────────────────────────────────────────────────
    console.print()
    console.print(Rule("[bold cyan]Step 1 – Scanning for files[/]", style="cyan"))
    file_paths, duplicates = find_files_in_folder(base_path, target_months)

    if not file_paths:
        console.print(
            "\n[red bold]No matching Excel files found.[/]\n"
            "[dim]Check the input folder path and file naming conventions.[/]"
        )
        return

    # Table of found files
    found_tbl = Table(
        title=f"[bold]{len(file_paths)} file(s) found[/]",
        show_header=True,
        header_style="bold",
    )
    found_tbl.add_column("File",   style="cyan")
    found_tbl.add_column("Month",  style="white", justify="center")
    found_tbl.add_column("Folder", style="dim")
    for fp in file_paths:
        p = Path(fp)
        y, m = extract_date_from_filename(p.name, str(p.parent))
        date_str = f"{y}-{m:02d}" if y and m else "[red]?[/]"
        found_tbl.add_row(p.name, date_str, str(p.parent))
    console.print()
    console.print(found_tbl)

    # ── Duplicate handling ───────────────────────────────────────────────────
    if duplicates:
        console.print()
        console.print(Rule("[bold yellow]Step 2 – Duplicate files[/]", style="yellow"))
        console.print(
            f"[yellow]{len(duplicates)} month(s) have more than one file – validating…[/]"
        )
        validated = validate_duplicate_files(duplicates)

        final_paths: List[str] = []
        skip_set: set = set()
        for fp in file_paths:
            in_dup = False
            for (y, m), dup_files in duplicates.items():
                if fp in dup_files:
                    in_dup = True
                    chosen = validated.get((y, m))
                    if chosen == fp:
                        final_paths.append(fp)
                    elif chosen is None:
                        skip_set.update(dup_files)
                    break
            if not in_dup:
                final_paths.append(fp)

        file_paths = final_paths
        if skip_set:
            console.print(
                f"[yellow]⚠  {len(skip_set)} file(s) skipped due to column conflicts.[/]"
            )
        console.print(f"[green]✓  {len(file_paths)} file(s) will be processed.[/]")

    # ── Process files ────────────────────────────────────────────────────────
    console.print()
    console.print(Rule("[bold cyan]Step 3 – Calculating & writing risk[/]", style="cyan"))
    console.print(
        f"[dim]Each file receives HIGHER_LEVEL_RISK_12M based on its own "
        f"{num_months}-month rolling window.[/]\n"
    )
    summary = add_risk_column_to_files(file_paths, num_months, output_folder)

    # ── Summary ──────────────────────────────────────────────────────────────
    console.print()
    console.print(Rule("[bold cyan]Summary[/]", style="cyan"))

    res_tbl = Table(show_header=True, header_style="bold cyan")
    res_tbl.add_column("File")
    res_tbl.add_column("Result")

    ok = err = skipped = 0
    for fname, status in summary.items():
        if status.startswith("ok"):
            style, ok = "green", ok + 1
        elif status.startswith("error"):
            style, err = "red", err + 1
        else:
            style, skipped = "yellow", skipped + 1
        res_tbl.add_row(fname, f"[{style}]{status}[/]")

    console.print(res_tbl)
    console.print(
        f"\n[bold]Finished[/]  –  "
        f"[green]{ok} updated[/]   "
        f"[yellow]{skipped} skipped[/]   "
        f"[red]{err} errors[/]"
    )


# ── GUI ───────────────────────────────────────────────────────────────────────

ANSI_RE = re.compile(r"\x1b\[[0-9;]*[mGKHFJA-Za-z]|\r")
DEFAULT_INPUT = str(Path.home() / "Downloads" / "CPTTRANS")


def _log_tag(line: str) -> str:
    if any(c in line for c in ("✓", "ok –", "updated", "Completed", "Finished")):
        return "ok"
    if any(c in line for c in ("✗", "Error", "error –", "ERROR")):
        return "error"
    if any(c in line for c in ("⚠", "Warning", "skipped", "conflict")):
        return "warn"
    if any(c in line for c in ("Step", "─", "Summary", "Scanning", "Calculating", "Found", "RISK")):
        return "head"
    return "normal"


class App(ctk.CTk):

    def __init__(self, default_input: str = DEFAULT_INPUT):
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("Risk Aggregation Tool  ·  12-Month Window")
        self.geometry("960x700")
        self.minsize(760, 540)

        self._thread: threading.Thread | None = None
        self._stop_evt = threading.Event()
        self._q: queue.Queue = queue.Queue()

        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_header()
        self._build_config(default_input)
        self._build_log()
        self._build_footer()
        self._poll()

    # ── Header ────────────────────────────────────────────────────────────────
    def _build_header(self):
        bar = ctk.CTkFrame(self, corner_radius=0, fg_color="#1a73e8", height=54)
        bar.grid(row=0, column=0, sticky="ew")
        bar.grid_columnconfigure(1, weight=1)
        bar.grid_propagate(False)
        ctk.CTkLabel(bar, text="📊", font=ctk.CTkFont(size=26),
                     text_color="white").grid(row=0, column=0, padx=(18, 6), pady=8)
        ctk.CTkLabel(bar, text="Risk Aggregation Tool",
                     font=ctk.CTkFont(size=19, weight="bold"),
                     text_color="white").grid(row=0, column=1, sticky="w")
        ctk.CTkLabel(bar, text="12-Month Rolling Window",
                     font=ctk.CTkFont(size=12),
                     text_color="#b8d4ff").grid(row=0, column=2, padx=18)

    # ── Config panel ──────────────────────────────────────────────────────────
    def _build_config(self, default_input: str):
        f = ctk.CTkFrame(self, corner_radius=0, fg_color=("gray93", "gray16"))
        f.grid(row=1, column=0, sticky="ew")
        f.grid_columnconfigure(1, weight=1)

        lbl = {"padx": (20, 8), "pady": (10, 4), "sticky": "w"}
        ent = {"padx": (0, 6),  "pady": (10, 4), "sticky": "ew"}

        ctk.CTkLabel(f, text="Input folder").grid(row=0, column=0, **lbl)
        self._in_var = tk.StringVar(value=default_input)
        ctk.CTkEntry(f, textvariable=self._in_var, height=32).grid(row=0, column=1, **ent)
        ctk.CTkButton(f, text="Browse…", width=90, height=32,
                      command=lambda: self._browse(self._in_var)).grid(
            row=0, column=2, padx=(0, 20), pady=(10, 4))

        ctk.CTkLabel(f, text="Output folder").grid(
            row=1, column=0, padx=(20, 8), pady=(4, 4), sticky="w")
        self._out_var = tk.StringVar(value="")
        ctk.CTkEntry(f, textvariable=self._out_var, height=32,
                     placeholder_text="leave empty → overwrite originals").grid(
            row=1, column=1, padx=(0, 6), pady=(4, 4), sticky="ew")
        ctk.CTkButton(f, text="Browse…", width=90, height=32,
                      command=lambda: self._browse(self._out_var)).grid(
            row=1, column=2, padx=(0, 20), pady=(4, 4))

        bot = ctk.CTkFrame(f, fg_color="transparent")
        bot.grid(row=2, column=0, columnspan=3, sticky="ew", padx=20, pady=(6, 12))
        bot.grid_columnconfigure(2, weight=1)

        ctk.CTkLabel(bot, text="Rolling window").grid(row=0, column=0, padx=(0, 8))
        self._months_var = tk.StringVar(value="12")
        ctk.CTkEntry(bot, textvariable=self._months_var,
                     width=52, justify="center").grid(row=0, column=1)
        ctk.CTkLabel(bot, text="months").grid(row=0, column=2, padx=(6, 0), sticky="w")

        self._run_btn = ctk.CTkButton(
            bot, text="▶  Run", width=130, height=38,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._toggle_run,
        )
        self._run_btn.grid(row=0, column=3)

        self._pbar = ctk.CTkProgressBar(f, mode="indeterminate")
        self._pbar.grid(row=3, column=0, columnspan=3,
                        sticky="ew", padx=20, pady=(0, 10))
        self._pbar.set(0)

    # ── Log area ──────────────────────────────────────────────────────────────
    def _build_log(self):
        outer = ctk.CTkFrame(self, corner_radius=8)
        outer.grid(row=2, column=0, sticky="nsew", padx=10, pady=6)
        outer.grid_rowconfigure(0, weight=1)
        outer.grid_columnconfigure(0, weight=1)

        mono = ("Consolas", 11) if sys.platform == "win32" else ("Menlo", 11)
        self._log = tk.Text(outer, bg="#1e1e1e", fg="#d4d4d4",
                            font=mono, relief="flat", bd=0,
                            wrap="word", state="disabled",
                            selectbackground="#264f78")
        self._log.grid(row=0, column=0, sticky="nsew", padx=2, pady=2)

        sb = ctk.CTkScrollbar(outer, command=self._log.yview)
        sb.grid(row=0, column=1, sticky="ns", pady=2)
        self._log.configure(yscrollcommand=sb.set)

        self._log.tag_configure("ok",     foreground="#4ec9b0")
        self._log.tag_configure("error",  foreground="#f48771")
        self._log.tag_configure("warn",   foreground="#dcdcaa")
        self._log.tag_configure("head",   foreground="#9cdcfe")
        self._log.tag_configure("normal", foreground="#d4d4d4")
        self._log.tag_configure("ts",     foreground="#6a9955")

    # ── Status bar ────────────────────────────────────────────────────────────
    def _build_footer(self):
        bar = ctk.CTkFrame(self, corner_radius=0,
                           fg_color=("gray90", "gray13"), height=26)
        bar.grid(row=3, column=0, sticky="ew")
        bar.grid_propagate(False)
        self._status_var = tk.StringVar(
            value="Ready – set the folders above then click  ▶ Run")
        ctk.CTkLabel(bar, textvariable=self._status_var,
                     font=ctk.CTkFont(size=11),
                     text_color=("gray40", "gray60")).pack(
            side="left", padx=12, pady=3)

    # ── Helpers ───────────────────────────────────────────────────────────────
    def _browse(self, var: tk.StringVar):
        initial = var.get().strip() or str(Path.home())
        d = filedialog.askdirectory(initialdir=initial)
        if d:
            var.set(d)

    def _toggle_run(self):
        if self._thread and self._thread.is_alive():
            self._stop_evt.set()
            self._on_done(None)
        else:
            self._start()

    # ── Run logic ─────────────────────────────────────────────────────────────
    def _start(self):
        self._clear_log()
        self._run_btn.configure(text="■  Stop",
                                fg_color="#c0392b", hover_color="#a93226")
        self._pbar.start()
        self._status_var.set("Running…")
        self._stop_evt.clear()

        inp  = self._in_var.get().strip()
        out  = self._out_var.get().strip() or None
        mths = int(self._months_var.get().strip() or "12")

        self._thread = threading.Thread(
            target=self._worker, args=(inp, out, mths), daemon=True
        )
        self._thread.start()

    def _worker(self, inp: str, out: Optional[str], mths: int):
        """Runs run_process() in a background thread, capturing its output."""
        # Redirect console output into our queue
        buf: List[str] = []

        class QueueFile:
            def write(self_, s):
                text = ANSI_RE.sub("", s)
                for line in text.splitlines():
                    if line.strip():
                        self._q.put(line.strip())
            def flush(self_): pass

        import io
        gui_console = Console(file=QueueFile(), highlight=False, markup=False)

        # Temporarily swap the module-level console
        global console
        _orig = console
        console = gui_console
        try:
            run_process(inp, num_months=mths, output_folder=out)
            self._q.put(("__DONE__", 0))
        except Exception as exc:
            self._q.put(f"✗  {exc}")
            self._q.put(("__DONE__", 1))
        finally:
            console = _orig

    # ── Queue poller (main thread) ────────────────────────────────────────────
    def _poll(self):
        try:
            while True:
                item = self._q.get_nowait()
                if isinstance(item, tuple) and item[0] == "__DONE__":
                    self._on_done(item[1])
                else:
                    self._append(item, _log_tag(item))
        except queue.Empty:
            pass
        self.after(50, self._poll)

    def _on_done(self, rc):
        self._pbar.stop()
        self._pbar.set(0)
        self._run_btn.configure(text="▶  Run",
                                fg_color=("#1a73e8", "#1f538d"),
                                hover_color=("#1558b0", "#14375e"))
        ts = datetime.now().strftime("%H:%M:%S")
        if rc == 0:
            self._status_var.set(f"✓  Completed successfully  ·  {ts}")
        elif rc is None:
            self._status_var.set(f"Stopped  ·  {ts}")
        else:
            self._status_var.set(f"✗  Finished with errors  ·  {ts}")

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    def _append(self, line: str, tag: str = "normal"):
        self._log.configure(state="normal")
        ts = datetime.now().strftime("%H:%M:%S")
        self._log.insert("end", f"[{ts}]  ", "ts")
        self._log.insert("end", line + "\n", tag)
        self._log.see("end")
        self._log.configure(state="disabled")


# ── Entry point ───────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        prog="aggregate_risk_12m",
        description="Risk Aggregation Tool – 12-Month Rolling Window",
    )
    parser.add_argument("--no-gui", action="store_true",
                        help="Run in terminal only (no window)")
    parser.add_argument("-i", "--input",  metavar="FOLDER",
                        help="Input folder containing the Excel files")
    parser.add_argument("-o", "--output", metavar="FOLDER",
                        help="Output folder (default: overwrite originals)")
    parser.add_argument("--months", type=int, default=12, metavar="N",
                        help="Rolling window in months (default: 12)")
    args = parser.parse_args()

    DEFAULT_PATH = str(Path.home() / "Downloads" / "CPTTRANS")
    base_path    = str(Path(args.input or DEFAULT_PATH).expanduser().resolve())

    if args.no_gui:
        run_process(base_path, num_months=args.months, output_folder=args.output)
    else:
        app = App(default_input=base_path)
        app.mainloop()


if __name__ == "__main__":
    main()

