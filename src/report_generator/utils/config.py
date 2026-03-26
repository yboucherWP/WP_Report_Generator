"""Minimal env loader for secrets/settings (avoids extra dependencies)."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Iterable

_DOTENV_LOADED = False


def _default_dotenv_paths() -> list[Path]:
    candidates: list[Path] = []

    env_override = os.getenv("REPORT_GENERATOR_ENV_FILE", "").strip()
    if env_override:
        candidates.append(Path(env_override).expanduser())

    candidates.append(Path.cwd() / ".env")

    exe_path = Path(getattr(sys, "executable", ""))
    if exe_path.exists():
        candidates.append(exe_path.parent / ".env")

    bundle_root = getattr(sys, "_MEIPASS", "")
    if bundle_root:
        candidates.append(Path(bundle_root) / ".env")

    candidates.append(Path(__file__).resolve().parents[3] / ".env")

    unique_paths: list[Path] = []
    seen: set[Path] = set()
    for path in candidates:
        if path in seen:
            continue
        seen.add(path)
        unique_paths.append(path)
    return unique_paths


def load_env(dotenv_paths: Iterable[Path | str] | None = None) -> None:
    """
    Populate os.environ from the first .env file found.
    Does nothing if already loaded in this process.
    """
    global _DOTENV_LOADED
    if _DOTENV_LOADED:
        return

    if dotenv_paths is None:
        dotenv_paths = _default_dotenv_paths()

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
