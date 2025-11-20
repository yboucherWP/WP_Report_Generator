"""Minimal env loader for secrets/settings (avoids extra dependencies)."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Iterable

_DOTENV_LOADED = False


def load_env(dotenv_paths: Iterable[Path | str] | None = None) -> None:
    """
    Populate os.environ from the first .env file found.
    Does nothing if already loaded in this process.
    """
    global _DOTENV_LOADED
    if _DOTENV_LOADED:
        return

    if dotenv_paths is None:
        dotenv_paths = [
            Path.cwd() / ".env",
            Path(__file__).resolve().parents[3] / ".env",  # repo root when running from source
        ]
        # When bundled, try alongside the executable.
        exe_path = Path(getattr(sys, "executable", ""))
        if exe_path and exe_path.exists():
            dotenv_paths.insert(1, exe_path.parent / ".env")

    for p in dotenv_paths:
        path = Path(p)
        if not path.exists():
            continue
        try:
            for line in path.read_text(encoding="utf-8").splitlines():
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, value = line.split("=", 1)
                key = key.strip()
                if key and key not in os.environ:
                    os.environ[key] = value
            break  # stop after first .env found
        except OSError:
            continue

    _DOTENV_LOADED = True
