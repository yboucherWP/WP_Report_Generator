"""Headless runner for scheduled quote, recurring, and aggregate reports."""

from __future__ import annotations

import argparse
import calendar
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import Iterable, Optional

from .reports import run_quote_report, run_recurring_report
from .reports import aggregate_summary as agg_summary
from .utils import upload_file, workdrive_enabled

DEFAULT_OUTPUT_DIR = Path.home() / "Documents" / "ReportGeneratorOutput"


def _now_local() -> datetime:
    return datetime.now().astimezone()


def _parse_datetime_arg(raw: Optional[str], *, month_end: bool = False) -> Optional[datetime]:
    if raw is None:
        return None
    text = str(raw).strip()
    if not text:
        return None
    if len(text) == 7 and text[4] == "-":
        year = int(text[:4])
        month = int(text[5:7])
        day = calendar.monthrange(year, month)[1] if month_end else 1
        return datetime(year, month, day)
    if len(text) == 10 and text[4] == "-" and text[7] == "-":
        return datetime.fromisoformat(text)
    return datetime.fromisoformat(text)


def _default_cutoff_date(now: Optional[datetime] = None) -> str:
    current = now or _now_local()
    first_of_month = current.date().replace(day=1)
    previous_month_end = first_of_month - timedelta(days=1)
    return previous_month_end.isoformat()


def parse_args(argv: Optional[Iterable[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run quote, recurring, and aggregate reports without the GUI.",
    )
    parser.add_argument(
        "--output-dir",
        default=str(DEFAULT_OUTPUT_DIR),
        help="Directory where generated report files will be saved.",
    )
    parser.add_argument(
        "--aggregate-input-dir",
        default=None,
        help="Folder containing Quote_Information_*.xlsx files for aggregation. Defaults to --output-dir.",
    )
    parser.add_argument(
        "--aggregate-output",
        default=None,
        help="Path for the aggregate workbook. Defaults to <aggregate-input-dir>\\Aggregate_Filled.xlsx.",
    )
    parser.add_argument("--aggregate-start", default=None, help="Optional aggregate start date (YYYY-MM or YYYY-MM-DD).")
    parser.add_argument("--aggregate-end", default=None, help="Optional aggregate end date (YYYY-MM or YYYY-MM-DD).")
    parser.add_argument("--per-page", type=int, default=200, help="Recurring report page size.")
    parser.add_argument("--detail-workers", type=int, default=5, help="Recurring report detail worker count.")
    parser.add_argument(
        "--max-start-date",
        default=None,
        help="Recurring report cutoff passed through to --max-start-date.",
    )
    parser.add_argument(
        "--no-default-recurring-cutoff",
        action="store_true",
        help="Do not auto-apply the end-of-current-month cutoff to the recurring report.",
    )
    parser.add_argument("--skip-quote", action="store_true", help="Skip the quote report.")
    parser.add_argument("--skip-recurring", action="store_true", help="Skip the recurring report.")
    parser.add_argument("--skip-aggregate", action="store_true", help="Skip the aggregate workbook refresh.")
    parser.add_argument(
        "--upload-workdrive",
        action="store_true",
        help="Upload each generated workbook to Zoho WorkDrive after it is created.",
    )
    parser.add_argument(
        "--only-on-day",
        type=int,
        default=None,
        help="If set, skip the run unless the local day-of-month matches this number.",
    )
    return parser.parse_args(list(argv) if argv is not None else None)


def main(argv: Optional[Iterable[str]] = None) -> int:
    args = parse_args(argv)
    now = _now_local()

    if args.only_on_day is not None:
        if not 1 <= args.only_on_day <= 31:
            print("--only-on-day must be between 1 and 31.", file=sys.stderr)
            return 2
        if now.day != args.only_on_day:
            print(
                f"[SCHEDULE] Skipping run on {now:%Y-%m-%d}; configured day is {args.only_on_day}.",
                file=sys.stderr,
            )
            return 0

    if args.skip_quote and args.skip_recurring and args.skip_aggregate:
        print("Nothing to do: all report stages were skipped.", file=sys.stderr)
        return 0

    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    aggregate_input_dir = (
        Path(args.aggregate_input_dir).expanduser().resolve()
        if args.aggregate_input_dir
        else output_dir
    )
    aggregate_output = (
        Path(args.aggregate_output).expanduser().resolve()
        if args.aggregate_output
        else aggregate_input_dir / "Aggregate_Filled.xlsx"
    )

    aggregate_start = _parse_datetime_arg(args.aggregate_start, month_end=False)
    aggregate_end = _parse_datetime_arg(args.aggregate_end, month_end=True)
    should_upload = args.upload_workdrive or workdrive_enabled()

    completed: list[tuple[str, Path]] = []

    try:
        if not args.skip_quote:
            print(f"[SCHEDULE] Running quote report into {output_dir}")
            quote_path = run_quote_report(output_dir=output_dir)
            quote_file = Path(quote_path)
            completed.append(("quote", quote_file))
            if should_upload:
                print(f"[SCHEDULE] Uploading quote workbook to WorkDrive: {quote_file.name}")
                upload_file(quote_file, "quote")

        if not args.skip_recurring:
            recurring_args: list[str] = []
            if args.max_start_date:
                recurring_args.extend(["--max-start-date", args.max_start_date])
            elif not args.no_default_recurring_cutoff:
                recurring_args.extend(["--max-start-date", _default_cutoff_date(now)])

            print(f"[SCHEDULE] Running recurring report into {output_dir}")
            recurring_path = run_recurring_report(
                output_dir=output_dir,
                per_page=args.per_page,
                detail_workers=args.detail_workers,
                extra_args=recurring_args,
            )
            recurring_file = Path(recurring_path)
            completed.append(("recurring", recurring_file))
            if should_upload:
                print(f"[SCHEDULE] Uploading recurring workbook to WorkDrive: {recurring_file.name}")
                upload_file(recurring_file, "recurring")

        if not args.skip_aggregate:
            aggregate_input_dir.mkdir(parents=True, exist_ok=True)
            print(f"[SCHEDULE] Refreshing aggregate workbook from {aggregate_input_dir}")
            aggregate_path = agg_summary.aggregate_folder(
                aggregate_input_dir,
                aggregate_output,
                start=aggregate_start,
                end=aggregate_end,
            )
            aggregate_file = Path(aggregate_path)
            completed.append(("aggregate", aggregate_file))
            if should_upload:
                print(f"[SCHEDULE] Uploading aggregate workbook to WorkDrive: {aggregate_file.name}")
                upload_file(aggregate_file, "aggregate")
    except Exception as exc:
        print(f"[SCHEDULE] Run failed: {exc}", file=sys.stderr)
        return 1

    for name, path in completed:
        print(f"[SCHEDULE] {name} output: {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
