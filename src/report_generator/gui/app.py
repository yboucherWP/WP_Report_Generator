"""Minimal Tkinter GUI for running the quote and recurring report scripts."""

from __future__ import annotations

import multiprocessing as mp
import os
import queue
import traceback
import tkinter as tk
from contextlib import redirect_stderr, redirect_stdout
import calendar
import datetime
from pathlib import Path
import subprocess
import sys
from tkinter import filedialog, messagebox, ttk
from typing import Optional

from report_generator.reports import run_quote_report, run_recurring_report
from report_generator.reports import aggregate_summary as agg_summary

DEFAULT_OUTPUT = Path.home() / "Desktop"


def launch_gui() -> None:
    app = _ReportGeneratorApp()
    app.mainloop()


def _child_worker(
    task: str,
    output_dir: str,
    per_page: int,
    detail_workers: int,
    template: Optional[str],
    extra_args: Optional[list[str]],
    agg_input_dir: Optional[str],
    agg_start: Optional[str],
    agg_end: Optional[str],
    log_queue: mp.Queue,
) -> None:
    stream = _QueueStream(log_queue, prefix=f"[{task}] ")
    output_path = Path(output_dir) if output_dir else None
    try:
        with redirect_stdout(stream), redirect_stderr(stream):
            if task == "quote":
                run_quote_report(
                    output_dir=output_path,
                    extra_args=extra_args or [],
                )
                log_queue.put(("complete", task, str(output_path or "")))
            elif task == "recurring":
                run_recurring_report(
                    output_dir=output_path,
                    per_page=per_page,
                    detail_workers=detail_workers,
                    template=template,
                    extra_args=extra_args or [],
                )
                log_queue.put(("complete", task, str(output_path or "")))
            elif task == "aggregate":
                input_dir = Path(agg_input_dir).expanduser() if agg_input_dir else (output_path or Path.cwd())
                output_file = input_dir / "Aggregate_Filled.xlsx"
                start_dt = datetime.datetime.fromisoformat(agg_start) if agg_start else None
                end_dt = datetime.datetime.fromisoformat(agg_end) if agg_end else None
                result = agg_summary.aggregate_folder(input_dir, output_file, start=start_dt, end=end_dt)
                log_queue.put(("complete", task, str(result)))
            else:
                raise ValueError(f"Unknown task: {task}")
    except Exception as exc:  # pylint: disable=broad-except
        tb = traceback.format_exc()
        log_queue.put(("error", task, str(exc), tb))


class _ReportGeneratorApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Report Generator")
        self.resizable(False, False)

        self.output_path_var = tk.StringVar(value=str(DEFAULT_OUTPUT))
        self.aggregate_input_var = tk.StringVar(value=str(DEFAULT_OUTPUT))
        now = datetime.datetime.now()
        self.agg_start_year_var = tk.StringVar(value=str(now.year))
        self.agg_start_month_var = tk.StringVar(value=f"{now.month:02d}")
        self.agg_end_year_var = tk.StringVar(value=str(now.year))
        self.agg_end_month_var = tk.StringVar(value=f"{now.month:02d}")
        self.status_var = tk.StringVar(value="Ready.")
        self._progress: Optional[ttk.Progressbar] = None
        self.detail_workers_var = tk.StringVar(value="5")  # higher = faster, but watch rate limits
        self._mp_ctx = mp.get_context("spawn")
        self._log_queue: mp.Queue = self._mp_ctx.Queue()
        self._log_widget: Optional[tk.Text] = None
        self._cancel_btn: Optional[ttk.Button] = None
        self._log_file = self._init_log_file()

        self._worker_proc: Optional[mp.Process] = None
        self._current_task: Optional[str] = None
        self._poll_idle_ms = 250
        self._poll_active_ms = 100

        self._build_layout()
        self._ensure_default_output_dir()
        self.after(100, self._poll_log_queue)

    def _build_layout(self) -> None:
        padding = {"padx": 12, "pady": 8}
        now = datetime.datetime.now()

        frm = ttk.Frame(self)
        frm.grid(row=0, column=0, sticky="nsew")

        lbl = ttk.Label(frm, text="Output folder:")
        lbl.grid(row=0, column=0, sticky="w", **padding)

        entry = ttk.Entry(frm, width=50, textvariable=self.output_path_var)
        entry.grid(row=0, column=1, sticky="ew", **padding)

        browse_btn = ttk.Button(frm, text="Browse...", command=self._choose_directory)
        browse_btn.grid(row=0, column=2, sticky="e", **padding)

        agg_dir_lbl = ttk.Label(frm, text="Aggregate input folder:")
        agg_dir_lbl.grid(row=1, column=0, sticky="w", **padding)
        agg_dir_entry = ttk.Entry(frm, width=50, textvariable=self.aggregate_input_var)
        agg_dir_entry.grid(row=1, column=1, sticky="ew", **padding)
        agg_dir_btn = ttk.Button(frm, text="Browse...", command=self._choose_aggregate_directory)
        agg_dir_btn.grid(row=1, column=2, sticky="e", **padding)

        workers_lbl = ttk.Label(frm, text="Detail workers (recurring):")
        workers_lbl.grid(row=3, column=0, sticky="w", **padding)
        workers_entry = ttk.Entry(frm, width=10, textvariable=self.detail_workers_var)
        workers_entry.grid(row=3, column=1, sticky="w", **padding)
        workers_help = ttk.Button(frm, text="?", width=3, command=self._show_detail_workers_help)
        workers_help.grid(row=3, column=2, sticky="w", **padding)

        ttk.Separator(frm, orient="horizontal").grid(row=2, column=0, columnspan=3, sticky="ew", padx=12, pady=(4, 12))

        quote_btn = ttk.Button(frm, text="Run Quote Report", command=lambda: self._run_task("quote"))
        quote_btn.grid(row=4, column=0, columnspan=3, sticky="ew", **padding)

        recurring_btn = ttk.Button(frm, text="Run Recurring Report", command=lambda: self._run_task("recurring"))
        recurring_btn.grid(row=5, column=0, columnspan=3, sticky="ew", **padding)

        # Aggregate date range (calendar-like selection via dropdowns)
        ttk.Label(frm, text="Aggregate start (YYYY-MM):").grid(row=6, column=0, sticky="w", **padding)
        years = [str(y) for y in range(now.year - 5, now.year + 6)]
        months = [f"{m:02d}" for m in range(1, 13)]
        ttk.Combobox(frm, width=6, values=years, state="readonly", textvariable=self.agg_start_year_var).grid(row=6, column=1, sticky="w", **padding)
        ttk.Combobox(frm, width=4, values=months, state="readonly", textvariable=self.agg_start_month_var).grid(row=6, column=2, sticky="w", **padding)

        ttk.Label(frm, text="Aggregate end (YYYY-MM):").grid(row=7, column=0, sticky="w", **padding)
        ttk.Combobox(frm, width=6, values=years, state="readonly", textvariable=self.agg_end_year_var).grid(row=7, column=1, sticky="w", **padding)
        ttk.Combobox(frm, width=4, values=months, state="readonly", textvariable=self.agg_end_month_var).grid(row=7, column=2, sticky="w", **padding)

        aggregate_btn = ttk.Button(frm, text="Aggregate Reports", command=lambda: self._run_task("aggregate"))
        aggregate_btn.grid(row=8, column=0, columnspan=3, sticky="ew", **padding)

        self._cancel_btn = ttk.Button(frm, text="Cancel", command=self._cancel_task, state="disabled")
        self._cancel_btn.grid(row=9, column=0, columnspan=3, sticky="ew", **padding)

        self._progress = ttk.Progressbar(frm, mode="indeterminate")
        self._progress.grid(row=10, column=0, columnspan=3, sticky="ew", padx=12, pady=(0, 6))

        status_lbl = ttk.Label(frm, textvariable=self.status_var, anchor="w")
        status_lbl.grid(row=11, column=0, columnspan=3, sticky="ew", padx=12, pady=(6, 12))

        log_frame = ttk.LabelFrame(frm, text="Activity Log")
        log_frame.grid(row=12, column=0, columnspan=3, sticky="nsew", padx=12, pady=(0, 12))
        frm.rowconfigure(12, weight=1)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self._log_widget = tk.Text(log_frame, height=12, width=80, state="disabled", wrap="word")
        self._log_widget.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self._log_widget.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self._log_widget.configure(yscrollcommand=scrollbar.set)

        frm.columnconfigure(1, weight=1)

    def _init_log_file(self) -> Optional[Path]:
        """Create a daily log file under user cache dir for diagnostics."""
        try:
            base = Path(os.getenv("LOCALAPPDATA", Path.home() / ".report_generator"))
            log_dir = base / "ReportGenerator" / "logs"
            log_dir.mkdir(parents=True, exist_ok=True)
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            return log_dir / f"report_generator_{ts}.log"
        except Exception:
            return None

    def _ensure_default_output_dir(self) -> None:
        """Make sure the default output path exists; fall back to home if not writable."""
        default_path = Path(self.output_path_var.get()).expanduser()
        try:
            default_path.mkdir(parents=True, exist_ok=True)
        except OSError:
            fallback = Path.home()
            try:
                fallback.mkdir(parents=True, exist_ok=True)
            except OSError:
                self.status_var.set("Select an output folder to continue.")
            else:
                self.output_path_var.set(str(fallback))

    def _choose_directory(self) -> None:
        initial = Path(self.output_path_var.get()).expanduser()
        directory = filedialog.askdirectory(initialdir=initial, title="Select output folder")
        if directory:
            self.output_path_var.set(directory)

    def _choose_aggregate_directory(self) -> None:
        initial = Path(self.aggregate_input_var.get()).expanduser()
        directory = filedialog.askdirectory(initialdir=initial, title="Select aggregate input folder")
        if directory:
            self.aggregate_input_var.set(directory)

    def _show_detail_workers_help(self) -> None:
        message = (
            "Detail workers = number of concurrent API requests when fetching recurring "
            "invoice details. Higher is faster but can hit rate limits. Start with 5; "
            "lower it if you see throttling."
        )
        messagebox.showinfo("Detail workers", message)

    def _build_recurring_extra_args(self) -> list[str]:
        """Build CLI extras for recurring using the current month cutoff."""
        now = datetime.datetime.now()
        last_day = calendar.monthrange(now.year, now.month)[1]
        cutoff = f"{now.year:04d}-{now.month:02d}-{last_day:02d}"
        return ["--max-start-date", cutoff]

    def _run_task(self, task: str) -> None:
        if self._worker_proc and self._worker_proc.is_alive():  # type: ignore[union-attr]
            messagebox.showwarning("Report Generator", "A report is already running. Please wait or cancel it first.")
            return

        detail_workers = 1
        try:
            detail_workers = int(self.detail_workers_var.get())
        except ValueError:
            messagebox.showerror("Report Generator", "Detail workers must be an integer.")
            return
        if detail_workers < 1:
            messagebox.showerror("Report Generator", "Detail workers must be at least 1.")
            return

        output_dir = self._validate_directory(self.output_path_var.get())
        if not output_dir:
            return
        template = None
        per_page = 200

        self.status_var.set(f"Running {task} report...")
        self._clear_log()
        self._set_buttons_state("disabled")
        self._start_progress()
        if self._cancel_btn:
            self._cancel_btn["state"] = "normal"

        self._current_task = task
        self._log_queue = self._mp_ctx.Queue()
        extra_args: list[str] = []
        if task == "recurring":
            cutoff_args = self._build_recurring_extra_args()
            extra_args.extend(cutoff_args)

        agg_input_dir = self.aggregate_input_var.get().strip()
        agg_start_iso = ""
        agg_end_iso = ""
        if task == "aggregate":
            try:
                agg_start = datetime.datetime(
                    int(self.agg_start_year_var.get()),
                    int(self.agg_start_month_var.get()),
                    1,
                )
                agg_end = datetime.datetime(
                    int(self.agg_end_year_var.get()),
                    int(self.agg_end_month_var.get()),
                    1,
                )
            except Exception:
                messagebox.showerror("Report Generator", "Invalid aggregate start/end date.")
                self._finish_task()
                return
            if not agg_input_dir or not Path(agg_input_dir).expanduser().is_dir():
                messagebox.showerror("Report Generator", "Please select a valid aggregate input folder.")
                self._finish_task()
                return
            agg_start_iso = agg_start.isoformat()
            agg_end_iso = agg_end.isoformat()

        worker = self._mp_ctx.Process(
            target=_child_worker,
            args=(
                task,
                str(output_dir),
                per_page,
                detail_workers,
                template,
                extra_args,
                agg_input_dir,
                agg_start_iso,
                agg_end_iso,
                self._log_queue,
            ),
        )
        worker.daemon = True
        worker.start()
        self._worker_proc = worker  # type: ignore[assignment]

    def _handle_success(self, task: str, output_path: Optional[str]) -> None:
        self._stop_progress()
        folder_path = Path(output_path).expanduser() if output_path else None
        message_lines = [f"{task.capitalize()} report finished."]
        if folder_path:
            message_lines.append(f"Output folder: {folder_path}")
        self.status_var.set(f"{task.capitalize()} report completed.")
        messagebox.showinfo(title="Report Generator", message="\n".join(message_lines))
        if folder_path and folder_path.exists():
            if messagebox.askyesno("Report Generator", "Open the output folder now?"):
                self._open_output_folder(folder_path)
        self._finish_task()

    def _handle_failure(self, task: str, message: str) -> None:
        self._stop_progress()
        self.status_var.set("Ready.")
        self._append_log(message)
        messagebox.showerror(title="Report Generator", message=f"Failed to run {task} report.\n\n{message}")
        self._finish_task()

    def _cancel_task(self) -> None:
        if self._worker_proc and self._worker_proc.is_alive():
            self._worker_proc.terminate()
            self._worker_proc.join(timeout=5)
            self._worker_proc = None
            self._append_log("[system] Task cancelled by user.")
        self._stop_progress()
        self.status_var.set("Cancelled.")
        self._finish_task()

    def _finish_task(self) -> None:
        if self._worker_proc:
            self._worker_proc.join(timeout=0.5)
        self._worker_proc = None
        self._current_task = None
        if self._cancel_btn:
            self._cancel_btn["state"] = "disabled"
        self._set_buttons_state("normal")

    def _open_output_folder(self, path: Path) -> None:
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            else:
                subprocess.Popen(["xdg-open", str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception as exc:  # pylint: disable=broad-except
            messagebox.showerror("Report Generator", f"Unable to open folder:\n{exc}")

    def _set_buttons_state(self, state: str) -> None:
        for child in self.winfo_children():
            for btn in child.winfo_children():
                if isinstance(btn, ttk.Button) and btn["text"].startswith("Run"):
                    btn["state"] = state

    def _start_progress(self) -> None:
        if self._progress is not None:
            self._progress.configure(mode="indeterminate")
            self._progress.start(10)

    def _stop_progress(self) -> None:
        if self._progress is not None:
            self._progress.stop()
            self._progress.configure(value=0)

    def _append_log(self, message: str) -> None:
        if not self._log_widget:
            return
        if self._log_file:
            try:
                with self._log_file.open("a", encoding="utf-8") as fh:
                    fh.write(message + "\n")
            except Exception:
                pass
        self._log_widget.configure(state="normal")
        self._log_widget.insert("end", message + "\n")
        self._log_widget.see("end")
        self._log_widget.configure(state="disabled")

    def _clear_log(self) -> None:
        if not self._log_widget:
            return
        self._log_widget.configure(state="normal")
        self._log_widget.delete("1.0", "end")
        self._log_widget.configure(state="disabled")

    def _poll_log_queue(self) -> None:
        delay = self._poll_idle_ms if not self._worker_proc else self._poll_active_ms
        try:
            while True:
                item = self._log_queue.get_nowait()
                kind = item[0]
                if kind == "log":
                    _, _, message = item
                    self._append_log(message)
                elif kind == "complete":
                    _, task, output_path = item
                    self._handle_success(task, output_path or None)
                elif kind == "error":
                    if len(item) >= 4:
                        _, task, message, tb = item
                        self._append_log(tb)
                    else:
                        _, task, message = item
                    self._handle_failure(task, message)
        except (queue.Empty, EOFError, OSError):
            pass
        finally:
            self.after(delay, self._poll_log_queue)

    @staticmethod
    def _validate_directory(path_str: str) -> Optional[Path]:
        if not path_str:
            messagebox.showerror("Report Generator", "Please select an output folder.")
            return None
        output_dir = Path(path_str).expanduser()
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("Report Generator", f"Cannot access output folder:\n{exc}")
            return None
        return output_dir


class _QueueStream:
    """File-like object that forwards writes to a queue."""

    def __init__(self, q: mp.Queue, prefix: str = "") -> None:
        self._queue = q
        self._prefix = prefix

    def write(self, data: str) -> int:
        for chunk in data.splitlines():
            if chunk:
                self._queue.put(("log", "", self._prefix + chunk))
        return len(data)

    def flush(self) -> None:
        return


def main() -> None:
    mp.freeze_support()
    launch_gui()


if __name__ == "__main__":
    main()
