"""Wrappers around legacy reporting scripts."""

from .quotes import run_quote_report
from .recurring import run_recurring_report

__all__ = ["run_quote_report", "run_recurring_report"]
