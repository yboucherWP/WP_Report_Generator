"""Report Generator package entry point."""

from __future__ import annotations


def launch_gui() -> None:
    from .gui.app import launch_gui as _launch_gui

    _launch_gui()

__all__ = ["launch_gui"]
