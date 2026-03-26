"""Wrapper for executing the quote report module."""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, Optional


def run_quote_report(
    output_dir: Optional[Path | str] = None,
    extra_args: Optional[Iterable[str]] = None,
) -> Path:
    """Execute the quote report inside the current interpreter."""
    # Import lazily to avoid loading heavy dependencies until needed.
    from . import quote_report

    target_dir = Path(output_dir) if output_dir else Path.home() / "Desktop"
    target_dir = target_dir.expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    if extra_args:
        # Extra args are ignored now that we call directly; kept for API compatibility.
        print(f"[QUOTE] Ignoring extra args: {list(extra_args)}")

    print("[QUOTE] Launching quote report.")
    print(f"[QUOTE] Working directory: {target_dir}")

    result_path = quote_report.generate_quote_report(output_dir=target_dir)
    print("[QUOTE] Quote report completed successfully.")
    return Path(result_path)
