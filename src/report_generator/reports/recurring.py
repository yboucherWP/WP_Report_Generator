"""Wrapper for executing the recurring report module."""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, List, Optional


def run_recurring_report(
    output_dir: Optional[Path | str] = None,
    *,
    per_page: int = 200,
    detail_workers: int = 5,
    template: Optional[str | Path] = None,
    extra_args: Optional[Iterable[str]] = None,
) -> Path:
    """Execute the recurring report inside the current interpreter."""
    # Import lazily to avoid loading heavy dependencies until needed.
    from . import recurring_report
    target_dir = Path(output_dir) if output_dir else Path.home() / "Desktop"
    target_dir = target_dir.expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    argv: List[str] = [
        "recurring_report",
        "--per-page",
        str(per_page),
        "--detail-workers",
        str(detail_workers),
    ]
    if template:
        argv.extend(["--template", str(template)])
    if extra_args:
        argv.extend(list(extra_args))

    print("[RECURRING] Launching recurring report.")
    print(f"[RECURRING] Working directory: {target_dir}")
    print(f"[RECURRING] Arguments: {argv[1:]}")

    result_path = recurring_report.main(argv[1:], output_dir=target_dir)
    print("[RECURRING] Recurring report completed successfully.")
    return Path(result_path)
