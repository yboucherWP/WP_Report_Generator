# -*- coding: utf-8 -*-
"""
Fill resources/Aggregate_Template.xlsx with monthly totals from individual Quote_Information reports.

Usage:
    python -m report_generator.reports.aggregate_summary --input <folder> --output <file>

Behaviour:
    - Scans the input folder for Quote_Information_YYYY-MM*.xlsx files.
    - For each file (sorted by date), reads metrics from the relevant sheets:
        * $ total:      sheet cell F62
        * # total:      sheet cell D62
        * # immeubles:  sheet cell K2
        * # portes:     sheet cell K3
    - Populates the aggregate template rows for (month label column B as "YYYY-MM"):
        * Latest "Tout Ouvert" -> row 6 (latest month only)
        * "Tout le mois ..."   -> rows 10 and 27
        * "Perdu ..."          -> row 44
        * "Accepté ..."        -> row 61
        * "Facturé ..."        -> row 78
        * "Accepté NF ..."     -> row 95
"""
from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path
from typing import Optional, Iterable

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from .quote_report import get_template_path, normalize_label


def _parse_report_date(name: str) -> Optional[datetime]:
    """Extract a date from filename tokens like YYYY-MM or YYYY-MM-DD."""
    tokens = re.split(r"[_\s]+", name)
    for tok in tokens:
        for fmt in ("%Y-%m-%d", "%Y-%m"):
            try:
                return datetime.strptime(tok, fmt)
            except ValueError:
                continue
    return None


def _find_sheet(wb, base_label: str):
    """Find sheet whose normalized name starts with the normalized base_label."""
    target = normalize_label(base_label)
    for name in wb.sheetnames:
        if normalize_label(name).startswith(target):
            return wb[name]
    return None


def _safe_value(ws, cell_ref: str) -> float | str | None:
    try:
        return ws[cell_ref].value
    except Exception:
        return None


def _target_cell(ws_out, row_idx: int, col_idx: int):
    """
    Return a writable cell; if the target is inside a merged range, use the top-left cell.
    """
    target = ws_out.cell(row=row_idx, column=col_idx)
    coord = target.coordinate
    for mrange in ws_out.merged_cells.ranges:
        if coord in mrange:
            min_col, min_row, _, _ = mrange.bounds
            return ws_out.cell(row=min_row, column=min_col)
    return target


def _as_number(val) -> float:
    """
    Best-effort numeric parser: handles currency symbols, commas, decimal commas, percents.
    """
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        import re

        txt = val.strip()
        is_percent = txt.endswith("%")
        if is_percent:
            txt = txt[:-1]
        m = re.search(r"[-+]?[0-9][0-9.,]*", txt)
        if not m:
            return 0.0
        num_str = m.group(0)
        if "," in num_str and "." in num_str:
            num_str = num_str.replace(",", "")
        elif "," in num_str and "." not in num_str:
            num_str = num_str.replace(",", ".")
        try:
            num = float(num_str)
            return num / 100.0 if is_percent else num
        except Exception:
            return 0.0
    return 0.0


def _compute_total_amount(ws_raw, ws_data=None) -> float:
    def _sum(ws):
        return sum(_as_number(_safe_value(ws, f"F{r}")) for r in range(2, 12))
    if ws_data:
        total = _sum(ws_data)
        if total:
            return total
    return _sum(ws_raw)


def _sum_range(ws_raw, col: str, start_row: int, end_row: int) -> float:
    return sum(_as_number(ws_raw[f"{col}{r}"].value) for r in range(start_row, end_row + 1))


def _resolve_value(ws_data, ws_raw, ref: str) -> float | str | None:
    val = _safe_value(ws_data, ref) if ws_data else None
    if val is None:
        val = _safe_value(ws_raw, ref) if ws_raw else None
    if isinstance(val, (int, float)):
        return val
    ref_norm = ref.upper()
    if ref_norm == "F12":
        return _compute_total_amount(ws_raw, ws_data)
    if ref_norm == "D12":
        return sum(_as_number(ws_raw[f"D{r}"].value) for r in range(4, 12)) + sum(_as_number(ws_raw[f"E{r}"].value) for r in range(4, 12))
    if ref_norm == "K15":
        stored = _safe_value(ws_data, "K15") if ws_data else None
        if stored is None:
            stored = _safe_value(ws_raw, "K15") if ws_raw else None
        if isinstance(stored, (int, float)):
            return stored
        d20 = _sum_range(ws_raw, "D", 15, 20)
        e20 = _sum_range(ws_raw, "E", 15, 20)
        if d20:
            return round(e20 / d20, 0)
        return 0.0
    if ref_norm == "J15":
        def _sum_cells(ws, col: str, rows: range) -> float:
            return sum(_as_number(_safe_value(ws, f"{col}{r}")) for r in rows)

        # If the source workbook already has a value (number or string), use it directly.
        for ws in (ws_data, ws_raw):
            cached = _safe_value(ws, "J15") if ws else None
            if cached is not None:
                return _as_number(cached)

        # First, if evaluated values exist, use them.
        if ws_data:
            h20_val = _sum_cells(ws_data, "H", range(16, 20))
            e20_val = _sum_cells(ws_data, "E", range(15, 20))
            if e20_val:
                return round(h20_val / e20_val, 0)

        # Recompute from percentages.
        total_amount = _compute_total_amount(ws_raw, ws_data)
        h20 = 0.0
        for r in range(16, 20):
            pct = None
            for ws in (ws_data, ws_raw):
                v = _safe_value(ws, f"F{r}") if ws else None
                if v is None:
                    continue
                num = _as_number(v)
                pct = num
                break
            if pct is None:
                continue
            pct = pct / 100.0 if pct > 1 else pct
            h20 += pct * total_amount
        e20 = 0.0
        for r in range(15, 20):
            val = None
            for ws in (ws_data, ws_raw):
                v = _safe_value(ws, f"E{r}") if ws else None
                if v is None:
                    continue
                val = _as_number(v)
                break
            e20 += val or 0
        if e20:
            return round(h20 / e20, 0)

        # Fall back to any stored numeric value.
        for ws in (ws_data, ws_raw):
            fallback = _safe_value(ws, "J15") if ws else None
            if isinstance(fallback, (int, float)):
                return fallback
        return 0.0
    if ref_norm == "C66":
        return sum(1 for r in range(52, 60) if _as_number(ws_raw[f"D{r}"].value) > 0)
    return val


def _write_row_from_mapping(ws_out, row_idx: int, month_label: str, src_ws_data, src_ws_raw, mapping: dict[str, str]) -> None:
    """
    Write a single row into ws_out using the provided mapping of target column letter -> source cell ref.
    """
    _target_cell(ws_out, row_idx, 2).value = month_label
    for tgt_col_letter, src_ref in mapping.items():
        tgt_col_idx = column_index_from_string(tgt_col_letter)
        _target_cell(ws_out, row_idx, tgt_col_idx).value = _resolve_value(src_ws_data, src_ws_raw, src_ref)


def aggregate_folder(
    input_dir: Path,
    output_path: Path,
    limit: Optional[int] = None,
    start: Optional[datetime] = None,
    end: Optional[datetime] = None,
) -> Path:
    input_dir = input_dir.expanduser().resolve()
    if not input_dir.is_dir():
        raise FileNotFoundError(f"Input directory not found: {input_dir}")

    files = []
    for p in input_dir.glob("Quote_Information_*.xlsx"):
        dt = _parse_report_date(p.stem)
        if dt:
            files.append((dt, p))
    if not files:
        raise RuntimeError(f"No Quote_Information_*.xlsx files found in {input_dir}")

    files.sort(key=lambda t: t[0])
    if start:
        files = [fp for fp in files if fp[0] >= start]
    if end:
        files = [fp for fp in files if fp[0] <= end]
    if not files:
        raise RuntimeError(f"No Quote_Information_*.xlsx files found in {input_dir} for the selected date range.")
    latest_dt, latest_path = files[-1]
    if limit is not None:
        files = files[:limit]

    template_path = None
    # Try common locations: project_root/resources and src/resources.
    for ancestor in Path(__file__).resolve().parents:
        candidate = ancestor / "resources" / "Aggregate_Template.xlsx"
        if candidate.exists():
            template_path = candidate
            break
    if template_path is None:
        raise FileNotFoundError("Aggregate template not found. Expected at <project>/resources/Aggregate_Template.xlsx")

    wb_out = load_workbook(template_path)
    ws_out = wb_out.active

    # Map source sheets into the aggregate workbook (values only, no formulas).
    base_mapping = {
        "C": "F12",  # $ total
        "D": "K4",   # # total
        "E": "K2",   # # immeuble
        "F": "K3",   # # portes
        "G": "J15",  # IFERROR(ROUND(H20/E20,0),0)
        "H": "K15",  # IFERROR(ROUND(E20/D20,0),0)
        "I": "C66",
    }
    sections = [
        ("Tout le mois", 10, base_mapping),
        ("Tout le mois", 27, base_mapping),
        ("Perdu", 44, base_mapping),
        ("Accepté", 61, base_mapping),
        ("Facturé", 78, base_mapping),
        ("Accepté NF", 95, base_mapping),
    ]

    report_wbs = {}
    for idx, (dt, path) in enumerate(files):
        month_label = dt.strftime("%Y-%m")
        if limit and idx >= limit:
            break
        if path not in report_wbs:
            report_wbs[path] = {
                "raw": load_workbook(path, data_only=False),
                "data": load_workbook(path, data_only=True),
            }
        report_wb_raw = report_wbs[path]["raw"]
        report_wb_data = report_wbs[path]["data"]

        for base_label, start_row, mapping in sections:
            target_row = start_row + idx
            src_ws_raw = _find_sheet(report_wb_raw, base_label)
            src_ws_data = _find_sheet(report_wb_data, base_label)
            if not (src_ws_raw or src_ws_data):
                continue
            _write_row_from_mapping(ws_out, target_row, month_label, src_ws_data, src_ws_raw, mapping)

    # Latest month only: write "Tout Ouvert" into row 6.
    latest_label = latest_dt.strftime("%Y-%m")
    if latest_path not in report_wbs:
        report_wbs[latest_path] = {
            "raw": load_workbook(latest_path, data_only=False),
            "data": load_workbook(latest_path, data_only=True),
        }
    latest_wb_raw = report_wbs[latest_path]["raw"]
    latest_wb_data = report_wbs[latest_path]["data"]
    src_ws_raw = _find_sheet(latest_wb_raw, "Tout Ouvert")
    src_ws_data = _find_sheet(latest_wb_data, "Tout Ouvert")
    if src_ws_raw or src_ws_data:
        _write_row_from_mapping(ws_out, 6, latest_label, src_ws_data, src_ws_raw, base_mapping)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(output_path)
    return output_path


def parse_args(argv: Optional[Iterable[str]] = None):
    parser = argparse.ArgumentParser(description="Populate Aggregate_Template.xlsx with monthly totals.")
    parser.add_argument("--input", required=True, help="Folder containing Quote_Information_*.xlsx reports.")
    parser.add_argument("--output", required=False, help="Output path for the filled aggregate workbook.")
    parser.add_argument("--limit", type=int, default=None, help="Optional limit of months to include.")
    parser.add_argument("--start", required=False, help="Start date (YYYY-MM or YYYY-MM-DD), inclusive.")
    parser.add_argument("--end", required=False, help="End date (YYYY-MM or YYYY-MM-DD), inclusive.")
    return parser.parse_args(argv)


def main(argv: Optional[Iterable[str]] = None):
    args = parse_args(argv)
    input_dir = Path(args.input)
    if args.output:
        output_path = Path(args.output).expanduser()
    else:
        output_path = input_dir / "Aggregate_Filled.xlsx"
    start_dt = _parse_report_date(args.start) if args.start else None
    end_dt = _parse_report_date(args.end) if args.end else None
    result = aggregate_folder(input_dir, output_path, limit=args.limit, start=start_dt, end=end_dt)
    print(f"Aggregate workbook written to {result}")


if __name__ == "__main__":
    main()
