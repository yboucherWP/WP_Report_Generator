"""Wrapper for executing the bundled quote report module."""

from __future__ import annotations

import os
import runpy
import sys
from pathlib import Path
from typing import Iterable, List, Optional

MODULE_NAME = "report_generator.reports.scripts.Quote_Report_V1"


def run_quote_report(
    output_dir: Optional[Path | str] = None,
    extra_args: Optional[Iterable[str]] = None,
) -> None:
    """Execute the bundled quote report inside the current interpreter."""
    target_dir = Path(output_dir) if output_dir else Path.home() / "Desktop"
    target_dir = target_dir.expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    argv: List[str] = [MODULE_NAME, "--output", str(target_dir)]
    if extra_args:
        argv.extend(list(extra_args))

    print("[QUOTE] Launching quote report module.")
    print(f"[QUOTE] Working directory: {target_dir}")
    print(f"[QUOTE] Arguments: {argv}")

    old_cwd = Path.cwd()
    old_argv = list(sys.argv)
    os.chdir(target_dir)
    sys.argv = argv
    try:
        runpy.run_module(MODULE_NAME, run_name="__main__")
        print("[QUOTE] Quote report completed successfully.")
    finally:
        os.chdir(old_cwd)
        sys.argv = old_argv
