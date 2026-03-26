# -*- coding: utf-8 -*-
"""
Utility script to fetch a small sample of quotes and dump their details/line items as JSON.
This is for inspection/testing only; it does not write Excel.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from report_generator.reports.quote_report import (
    _settings,
    _extract_line_items,
    _line_item_amount,
    _line_item_product_id,
    _line_item_quantity,
    fetch_all_quotes_by_cvid,
    fetch_quote_details,
    get_access_token,
)


def fetch_sample_quotes(limit: int, cvid: str | None):
    token = get_access_token()
    if cvid is None:
        cvid = _settings()["custom_view_id"]
    quotes = fetch_all_quotes_by_cvid(token, cvid)
    quotes = quotes[:limit] if limit and limit > 0 else quotes
    details = fetch_quote_details(token, [q.get("id") for q in quotes if q.get("id")])
    out = []
    for q in quotes:
        qid = q.get("id")
        detail = details.get(qid, {})
        items = []
        for item in _extract_line_items(detail):
            items.append(
                {
                    "product_id": _line_item_product_id(item),
                    "quantity": _line_item_quantity(item),
                    "amount": _line_item_amount(item),
                    "raw": item,
                }
            )
        out.append(
            {
                "id": qid,
                "quote_number": q.get("Quote_Number") or detail.get("Quote_Number"),
                "deal_id": (q.get("Deal_Name") or {}).get("id") if isinstance(q.get("Deal_Name"), dict) else None,
                "raw": q,
                "detail": detail,
                "line_items": items,
            }
        )
    return out


def main(argv=None):
    parser = argparse.ArgumentParser(description="Dump sample quotes with line items as JSON")
    parser.add_argument("-n", "--limit", type=int, default=5, help="Number of quotes to fetch (default 5)")
    parser.add_argument("--cvid", help="Custom view ID to use; defaults to ZOHO_CUSTOM_VIEW_ID")
    parser.add_argument("-o", "--output", help="Output JSON file (defaults to stdout)")
    args = parser.parse_args(argv)

    payload = fetch_sample_quotes(limit=args.limit, cvid=args.cvid)
    data = json.dumps(payload, indent=2, ensure_ascii=False)
    if args.output:
        out_path = Path(args.output).expanduser()
        out_path.write_text(data, encoding="utf-8")
        print(f"[+] Wrote {len(payload)} quotes to {out_path}")
    else:
        print(data)


if __name__ == "__main__":
    main()
