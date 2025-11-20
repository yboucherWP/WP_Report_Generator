"""Wrapper for executing the bundled recurring report module."""

from __future__ import annotations

import os
import runpy
import sys
from pathlib import Path
from typing import Iterable, List, Optional

MODULE_NAME = "report_generator.reports.scripts.RecurringReports_V0"


def run_recurring_report(
    output_dir: Optional[Path | str] = None,
    *,
    per_page: int = 200,
    detail_workers: int = 5,
    template: Optional[str | Path] = None,
    extra_args: Optional[Iterable[str]] = None,
) -> None:
    """Execute the bundled recurring report inside the current interpreter."""
    target_dir = Path(output_dir) if output_dir else Path.home() / "Desktop"
    target_dir = target_dir.expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    argv: List[str] = [
        MODULE_NAME,
        "--per-page",
        str(per_page),
        "--detail-workers",
        str(detail_workers),
    ]
    if template:
        argv.extend(["--template", str(template)])
    if extra_args:
        argv.extend(list(extra_args))

    print("[RECURRING] Launching recurring report module.")
    print(f"[RECURRING] Working directory: {target_dir}")
    print(f"[RECURRING] Arguments: {argv}")

    old_cwd = Path.cwd()
    old_argv = list(sys.argv)
    os.chdir(target_dir)
    sys.argv = argv
    try:
        runpy.run_module(MODULE_NAME, run_name="__main__")
        print("[RECURRING] Recurring report completed successfully.")
    finally:
        os.chdir(old_cwd)
        sys.argv = old_argv
