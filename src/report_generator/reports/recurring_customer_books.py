#!/usr/bin/env python3
"""Standalone report generator for the customer Zoho Books org."""
from __future__ import annotations

import argparse
import datetime
import json
import os
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Any, Dict, Iterable, List, Optional, Tuple
from collections import defaultdict

import requests
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter

from report_generator.utils import load_env

STATIC_CONFIG: Dict[str, Optional[str]] = {
    "ZOHO_ORG_ID": None,
    "ZOHO_CLIENT_ID": None,
    "ZOHO_CLIENT_SECRET": None,
    "ZOHO_REFRESH_TOKEN": None,
    "ZOHO_ACCESS_TOKEN": None,
    "ZOHO_BOOKS_DOMAIN": "https://www.zohoapis.ca",
    "ZOHO_ACCOUNTS_DOMAIN": "https://accounts.zohocloud.ca",
}

REQUEST_THROTTLE_SECONDS = 0.2
MAX_RETRIES = 5

_session_local = threading.local()
_ACCESS_TOKEN_CACHE: Optional[str] = None

# Prefer customer-specific env vars when set
CUSTOM_ENV_OVERRIDES = {
    "ZOHO_ORG_ID": "ZOHO_ORG_ID_CUSTOMER_BOOKS",
    "ZOHO_CLIENT_ID": "ZOHO_CLIENT_ID_CUSTOMER",
    "ZOHO_CLIENT_SECRET": "ZOHO_CLIENT_SECRET_CUSTOMER",
    "ZOHO_REFRESH_TOKEN": "ZOHO_REFRESH_TOKEN_CUSTOMER",
    "ZOHO_ACCESS_TOKEN": "ZOHO_ACCESS_TOKEN_CUSTOMER",
}

TOP_LEVEL_COLUMNS = [
    "idx",
    "recurring_invoice_id",
    "recurrence_name",
    "repeat_every",
    "repeat_frequency",
    "customer_name",
    "customer_id",
    "status",
    "start_date",
    "end_date",
    "next_invoice_date",
    "total",
    "balance",
    "currency_code",
    "last_sent_date",
    "json_pretty",
]

DETAIL_COLUMNS = [
    "recurring_invoice_id",
    "recurrence_name",
    "status",
    "customer_name",
    "recurrence_frequency",
    "start_date",
    "end_date",
    "next_invoice_date",
    "created_time",
    "item_id",
    "item_name",
    "quantity",
    "price",
    "line_total",
]

ITEM_ID_INDEX = DETAIL_COLUMNS.index("item_id")
QUANTITY_INDEX = DETAIL_COLUMNS.index("quantity")
PRICE_INDEX = DETAIL_COLUMNS.index("price")
LINE_TOTAL_INDEX = DETAIL_COLUMNS.index("line_total")

CURRENCY_FORMAT = '"$"#,##0.00'


def _to_number(value: Any) -> float:
    if value in (None, "", " "):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except (ValueError, TypeError):
        return 0.0


def _monthly_amount(detail: Dict[str, Any], price_value: float) -> float:
    if price_value == 0:
        return 0.0
    repeat_every = detail.get("repeat_every") or detail.get("repeat_interval") or detail.get("repeat_cycle")
    try:
        repeat_every_val = float(repeat_every) if repeat_every not in (None, "", 0) else 1.0
    except (TypeError, ValueError):
        repeat_every_val = 1.0
    if repeat_every_val <= 0:
        repeat_every_val = 1.0

    freq = (
        detail.get("recurrence_frequency")
        or detail.get("repeat_frequency")
        or detail.get("repeat_cycle")
        or detail.get("repeat_unit")
        or detail.get("frequency")
        or ""
    )
    freq = str(freq).lower()

    if "year" in freq:
        months = repeat_every_val * 12.0
        return price_value / months if months else price_value
    if "quarter" in freq:
        months = repeat_every_val * 3.0
        return price_value / months if months else price_value
    if "month" in freq:
        months = repeat_every_val
        return price_value / months if months else price_value
    if "week" in freq:
        periods = repeat_every_val or 1.0
        return (price_value / periods) * (52.0 / 12.0)
    if "day" in freq:
        periods = repeat_every_val or 1.0
        return (price_value / periods) * 30.0
    if "bi" in freq and "month" in freq:
        months = repeat_every_val * 2.0
        return price_value / months if months else price_value
    return price_value


IPTV_ITEM_IDS = {
    "27447000000148025",
    "27447000000062392",
    "27447000000173007",
    "27447000000148065",
    "27447000000062266",
    "27447000000096041",
    "27447000000040129",
    "27447000000109122",
    "27447000000109124",
    "27447000000180127",
    "27447000000180129",
    "27447000000047001",
    "27447000000047010",
    "27447000000047019",
    "27447000000148067",
}

PHONE_ITEM_IDS = {
    "27447000000085040",
}


def get_env(name: str, default: Optional[str] = None) -> str:
    load_env()
    override = CUSTOM_ENV_OVERRIDES.get(name)
    val = os.getenv(override) if override else None
    if not val:
        val = os.getenv(name)
    if not val:
        val = STATIC_CONFIG.get(name)
    if val in (None, ""):
        return default or ""
    return str(val)


def build_books_base_url() -> str:
    domain = get_env("ZOHO_BOOKS_DOMAIN", "books.zohoapis.com").strip()
    if not domain:
        domain = "books.zohoapis.com"
    if domain.startswith(("http://", "https://")):
        base = domain.rstrip("/")
    else:
        base = f"https://{domain}".rstrip("/")

    for suffix in ("/api/v3", "/books/v3"):
        if base.lower().endswith(suffix):
            return base

    host = base.split("://", 1)[1]
    if host.startswith("books.") and "zohoapis" in host:
        return f"{base}/api/v3"
    if host.endswith(("zohoapis.com", "zohoapis.ca", "zohocloud.com", "zohocloud.ca")):
        return f"{base}/books/v3"
    return f"{base}/api/v3"


def build_accounts_base_url() -> str:
    domain = get_env("ZOHO_ACCOUNTS_DOMAIN", "accounts.zoho.com").strip()
    if not domain:
        domain = "accounts.zoho.com"
    if domain.startswith(("http://", "https://")):
        return domain.rstrip("/")
    return f"https://{domain}".rstrip("/")


def get_http_session(key: str) -> requests.Session:
    sessions = getattr(_session_local, "sessions", None)
    if sessions is None:
        sessions = {}
        _session_local.sessions = sessions
    session = sessions.get(key)
    if session is None:
        session = requests.Session()
        adapter = HTTPAdapter(pool_connections=20, pool_maxsize=20)
        session.mount("https://", adapter)
        session.mount("http://", adapter)
        sessions[key] = session
    return session


def refresh_access_token_if_possible() -> Optional[str]:
    refresh_token = get_env("ZOHO_REFRESH_TOKEN")
    client_id = get_env("ZOHO_CLIENT_ID")
    client_secret = get_env("ZOHO_CLIENT_SECRET")
    if not (refresh_token and client_id and client_secret):
        print("[WARN] Refresh token flow unavailable; using cached token.", file=sys.stderr)
        return None

    token_url = f"{build_accounts_base_url()}/oauth/v2/token"
    data = {
        "refresh_token": refresh_token,
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "refresh_token",
    }
    session = get_http_session("zoho_accounts")
    try:
        resp = session.post(token_url, data=data, timeout=30)
    except requests.RequestException as exc:
        print(f"[WARN] Token refresh request failed: {exc}", file=sys.stderr)
        return None

    if resp.status_code != 200:
        print(f"[WARN] Token refresh failed: {resp.status_code} - {resp.text}", file=sys.stderr)
        return None

    payload = safe_json(resp) or {}
    token = payload.get("access_token")
    if token:
        STATIC_CONFIG["ZOHO_ACCESS_TOKEN"] = token
        os.environ["ZOHO_ACCESS_TOKEN"] = token
        global _ACCESS_TOKEN_CACHE  # pylint: disable=global-statement
        _ACCESS_TOKEN_CACHE = token
        print("[INFO] Refreshed customer books access token.", file=sys.stderr)
        return token

    print(f"[WARN] Token refresh response missing access_token: {payload}", file=sys.stderr)
    return None


def ensure_access_token(force_refresh: bool = False) -> str:
    global _ACCESS_TOKEN_CACHE  # pylint: disable=global-statement
    if not force_refresh and _ACCESS_TOKEN_CACHE:
        return _ACCESS_TOKEN_CACHE

    if not force_refresh:
        token = get_env("ZOHO_ACCESS_TOKEN")
        if token:
            _ACCESS_TOKEN_CACHE = token
            return token

    refreshed = refresh_access_token_if_possible()
    if refreshed:
        return refreshed

    if not force_refresh:
        token = get_env("ZOHO_ACCESS_TOKEN")
        if token:
            _ACCESS_TOKEN_CACHE = token
            return token

    raise RuntimeError("Unable to obtain a Zoho Books access token for the customer org.")


def zoho_request(
    method: str,
    path: str,
    params: Dict[str, Any],
    *,
    max_retries: int = MAX_RETRIES,
) -> requests.Response:
    if not path.startswith("/"):
        raise ValueError("path must begin with '/'")
    url = f"{build_books_base_url()}{path}"
    session = get_http_session("customer_books")

    for attempt in range(1, max_retries + 1):
        token = ensure_access_token()
        headers = {
            "Authorization": f"Zoho-oauthtoken {token}",
            "Accept": "application/json",
            "User-Agent": "customer-books-recurring-report/1.1",
        }
        try:
            if REQUEST_THROTTLE_SECONDS > 0:
                time.sleep(REQUEST_THROTTLE_SECONDS)
            resp = session.request(method, url, headers=headers, params=params, timeout=45)
        except requests.RequestException as exc:
            if attempt == max_retries:
                raise RuntimeError(f"Network error calling Zoho Books: {exc}") from exc
            sleep_s = min(45.0, 1.6 ** attempt)
            print(f"[WARN] Network error ({exc}); retrying in {sleep_s:.1f}s (attempt {attempt}/{max_retries})", file=sys.stderr)
            time.sleep(sleep_s)
            continue

        if resp.status_code == 200:
            return resp

        if resp.status_code == 401 and attempt < max_retries:
            print("[INFO] Access token rejected; refreshing...", file=sys.stderr)
            ensure_access_token(force_refresh=True)
            continue

        if resp.status_code == 429 and attempt < max_retries:
            retry_after = resp.headers.get("Retry-After")
            try:
                sleep_s = float(retry_after) if retry_after else min(60.0, 1.6 ** attempt)
            except ValueError:
                sleep_s = min(60.0, 1.6 ** attempt)
            sleep_s = max(1.0, sleep_s)
            print(f"[WARN] Rate limited. Sleeping {sleep_s:.1f}s (attempt {attempt}/{max_retries})", file=sys.stderr)
            time.sleep(sleep_s)
            continue

        if 500 <= resp.status_code < 600 and attempt < max_retries:
            sleep_s = min(45.0, 1.6 ** attempt)
            print(f"[WARN] Zoho server error {resp.status_code}; retrying in {sleep_s:.1f}s (attempt {attempt}/{max_retries})", file=sys.stderr)
            time.sleep(sleep_s)
            continue

        raise RuntimeError(f"Zoho API error HTTP {resp.status_code}: {resp.text}")

    raise RuntimeError("Exceeded retry budget for Zoho Books request.")


def safe_json(resp: requests.Response) -> Any:
    try:
        return resp.json()
    except Exception:  # pylint: disable=broad-except
        return None


def fetch_all_recurring_invoices(per_page: int) -> List[Dict[str, Any]]:
    if not 1 <= per_page <= 200:
        raise ValueError("per_page must be between 1 and 200")

    records: List[Dict[str, Any]] = []
    page = 1

    while True:
        params = {
            "organization_id": get_env("ZOHO_ORG_ID"),
            "per_page": per_page,
            "page": page,
            "status": "active",
        }
        resp = zoho_request("GET", "/recurringinvoices", params)
        payload = safe_json(resp)
        if not isinstance(payload, dict):
            raise RuntimeError("Unexpected non-JSON response from Zoho Books.")
        if str(payload.get("code")) != "0":
            raise RuntimeError(f"Zoho API returned code={payload.get('code')}: {payload}")

        batch = payload.get("recurring_invoices") or []
        if not isinstance(batch, list):
            raise RuntimeError("recurring_invoices payload was not a list.")
        records.extend(batch)

        page_ctx = payload.get("page_context") or {}
        if not page_ctx.get("has_more_page"):
            break
        page += 1

    return records


def fetch_recurring_invoice_detail(recurring_invoice_id: str) -> Dict[str, Any]:
    params = {"organization_id": get_env("ZOHO_ORG_ID")}
    resp = zoho_request("GET", f"/recurringinvoices/{recurring_invoice_id}", params)
    payload = safe_json(resp)
    if not isinstance(payload, dict):
        raise RuntimeError("Unexpected non-JSON response while fetching invoice detail.")
    if str(payload.get("code")) != "0":
        raise RuntimeError(f"Zoho API returned code={payload.get('code')} for {recurring_invoice_id}: {payload}")
    invoice = payload.get("recurring_invoice")
    if not isinstance(invoice, dict):
        raise RuntimeError("Detail response missing recurring_invoice object.")
    return invoice


def project_row(idx: int, invoice: Dict[str, Any]) -> List[Any]:
    def g(key: str, default: Any = "") -> Any:
        return invoice.get(key, default)

    pretty = json.dumps(invoice, ensure_ascii=False, indent=2)
    if len(pretty) > 30_000:
        pretty = pretty[:30_000] + "\n...[TRUNCATED]..."

    return [
        idx,
        g("recurring_invoice_id"),
        g("recurrence_name"),
        g("repeat_every"),
        g("repeat_frequency"),
        g("customer_name"),
        g("customer_id"),
        g("status"),
        g("start_date"),
        g("end_date"),
        g("next_invoice_date"),
        g("total"),
        g("balance"),
        g("currency_code"),
        g("last_sent_date"),
        pretty,
    ]


def project_detail_row(detail: Dict[str, Any], item: Dict[str, Any]) -> Tuple[List[Any], float]:
    recurrence_frequency = (
        detail.get("recurrence_frequency")
        or detail.get("repeat_frequency")
        or detail.get("repeat_cycle")
        or ""
    )
    item_id = (
        item.get("item_id")
        or item.get("line_item_id")
        or item.get("item")
        or item.get("product_id")
        or ""
    )
    item_name = (
        item.get("name")
        or item.get("item_name")
        or item.get("description")
        or ""
    )
    quantity_raw = item.get("quantity", "")
    quantity_val = _to_number(quantity_raw)
    price_raw = (
        item.get("rate")
        or item.get("price")
        or item.get("item_total")
        or item.get("unit_price")
        or ""
    )
    price_val = _to_number(price_raw)
    price_display = price_val if price_raw not in ("", None) else price_raw
    line_total_candidates = [
        item.get("item_total"),
        item.get("total"),
        item.get("amount"),
        item.get("line_total"),
        item.get("item_total_including_tax"),
        item.get("item_total_with_tax"),
    ]
    line_total = 0.0
    for candidate in line_total_candidates:
        candidate_val = _to_number(candidate)
        if candidate_val:
            line_total = candidate_val
            break
    if line_total == 0.0:
        if quantity_val:
            line_total = price_val * quantity_val
        else:
            line_total = price_val

    row = [
        detail.get("recurring_invoice_id", ""),
        detail.get("recurrence_name", ""),
        detail.get("status", ""),
        detail.get("customer_name", ""),
        recurrence_frequency,
        detail.get("start_date", ""),
        detail.get("end_date", ""),
        detail.get("next_invoice_date", ""),
        detail.get("created_time", ""),
        str(item_id) if item_id not in ("", None) else "",
        str(item_name) if item_name not in ("", None) else "",
        quantity_val,
        price_display,
    ]
    return row, line_total


def autosize_columns(ws) -> None:
    max_width: Dict[int, int] = {}
    for row in ws.iter_rows(values_only=True):
        for col_idx, value in enumerate(row, start=1):
            text = "" if value is None else str(value)
            max_width[col_idx] = max(max_width.get(col_idx, 0), len(text))
    for col_idx, width in max_width.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(80, max(10, width + 2))


def collect_detail_rows(
    invoices: Iterable[Dict[str, Any]], workers: int
) -> Tuple[List[List[Any]], List[List[Any]], List[List[Any]], Dict[str, Dict[str, float]]]:
    invoice_ids = [str(inv.get("recurring_invoice_id")) for inv in invoices if inv.get("recurring_invoice_id")]
    if not invoice_ids:
        return [], [], [], {}

    workers = max(1, min(workers, len(invoice_ids)))
    rows: List[List[Any]] = []
    phone_rows: List[List[Any]] = []
    iptv_rows: List[List[Any]] = []
    totals: Dict[str, Dict[str, float]] = defaultdict(lambda: {"quantity": 0.0, "monthly": 0.0})

    print(f"[INFO] Fetching detailed line items for {len(invoice_ids)} invoices using {workers} workers...")
    with ThreadPoolExecutor(max_workers=workers) as executor:
        future_map = {executor.submit(fetch_recurring_invoice_detail, inv_id): inv_id for inv_id in invoice_ids}
        for idx, future in enumerate(as_completed(future_map), start=1):
            inv_id = future_map[future]
            try:
                detail = future.result()
            except Exception as exc:  # pylint: disable=broad-except
                print(f"[WARN] Detail request failed for {inv_id}: {exc}", file=sys.stderr)
                continue

            line_items = detail.get("line_items") or []
            if line_items:
                for item in line_items:
                    if not isinstance(item, dict):
                        continue
                    base_row, line_total = project_detail_row(detail, item)
                    row = base_row + [line_total]
                    rows.append(row)
                    item_id = row[ITEM_ID_INDEX]
                    quantity_val = _to_number(row[QUANTITY_INDEX])
                    monthly_val = _monthly_amount(detail, line_total)
                    if item_id in PHONE_ITEM_IDS:
                        phone_rows.append(row)
                        entry = totals["PHONE"]
                        entry["quantity"] += quantity_val
                        entry["monthly"] += monthly_val
                    if item_id in IPTV_ITEM_IDS:
                        iptv_rows.append(row)
                        entry = totals["IPTV"]
                        entry["quantity"] += quantity_val
                        entry["monthly"] += monthly_val
            else:
                base_row, line_total = project_detail_row(detail, {})
                row = base_row + [line_total]
                rows.append(row)
                item_id = row[ITEM_ID_INDEX]
                quantity_val = _to_number(row[QUANTITY_INDEX])
                monthly_val = _monthly_amount(detail, line_total)
                if item_id in PHONE_ITEM_IDS:
                    phone_rows.append(row)
                    entry = totals["PHONE"]
                    entry["quantity"] += quantity_val
                    entry["monthly"] += monthly_val
                if item_id in IPTV_ITEM_IDS:
                    iptv_rows.append(row)
                    entry = totals["IPTV"]
                    entry["quantity"] += quantity_val
                    entry["monthly"] += monthly_val

            if idx % max(25, workers) == 0 or idx == len(invoice_ids):
                print(f"[DEBUG] Processed {idx}/{len(invoice_ids)} invoice details.", file=sys.stderr)

    print(
        "[INFO] Collected %s line-item rows (PHONE=%s, IPTV=%s) from customer books."
        % (len(rows), len(phone_rows), len(iptv_rows)),
        file=sys.stderr,
    )
    return rows, phone_rows, iptv_rows, totals


def collect_customer_books_data(
    per_page: int = 200,
    detail_workers: int = 5,
    throttle: float = REQUEST_THROTTLE_SECONDS,
) -> Dict[str, Any]:
    if not 1 <= per_page <= 200:
        raise ValueError("per_page must be between 1 and 200")
    if detail_workers < 1:
        raise ValueError("detail_workers must be at least 1")
    if throttle < 0:
        raise ValueError("throttle must be non-negative")

    global REQUEST_THROTTLE_SECONDS  # pylint: disable=global-statement
    original_throttle = REQUEST_THROTTLE_SECONDS
    REQUEST_THROTTLE_SECONDS = throttle
    try:
        print("[INFO] Fetching active recurring invoices from customer books org...", file=sys.stderr)
        start_ts = time.time()
        invoices = fetch_all_recurring_invoices(per_page=per_page)
        elapsed = time.time() - start_ts
        print(f"[INFO] Retrieved {len(invoices)} recurring invoices in {elapsed:.2f}s.", file=sys.stderr)

        detail_rows, phone_rows, iptv_rows, summary_totals = collect_detail_rows(invoices, detail_workers)
        summary_rows = [project_row(idx, invoice) for idx, invoice in enumerate(invoices, start=1)]

        return {
            "invoices": invoices,
            "summary_rows": summary_rows,
            "detail_rows": detail_rows,
            "phone_rows": phone_rows,
            "iptv_rows": iptv_rows,
            "summary_totals": summary_totals,
            "elapsed": elapsed,
        }
    finally:
        REQUEST_THROTTLE_SECONDS = original_throttle


def build_workbook() -> Workbook:
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    for name in ("All_CUSTOMER_RECURRING", "PHONE", "IPTV"):
        wb.create_sheet(name)
    return wb


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate recurring invoice report for customer books org.")
    parser.add_argument("--output-dir", type=str, default=".", help="Directory for the generated report.")
    parser.add_argument("--per-page", type=int, default=200, help="Items per page (1..200).")
    parser.add_argument("--detail-workers", type=int, default=5, help="Concurrent detail fetch workers.")
    parser.add_argument("--throttle", type=float, default=REQUEST_THROTTLE_SECONDS, help="Seconds to wait between API calls.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    required = ["ZOHO_ORG_ID", "ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET", "ZOHO_REFRESH_TOKEN"]
    missing = [name for name in required if not get_env(name)]
    if missing:
        print(f"Missing required Zoho settings: {', '.join(missing)}", file=sys.stderr)
        sys.exit(1)
    if not 1 <= args.per_page <= 200:
        print("--per-page must be between 1 and 200.", file=sys.stderr)
        sys.exit(2)
    if args.detail_workers < 1:
        print("--detail-workers must be at least 1.", file=sys.stderr)
        sys.exit(2)
    if args.throttle < 0:
        print("--throttle must be non-negative.", file=sys.stderr)
        sys.exit(2)

    data = collect_customer_books_data(
        per_page=args.per_page,
        detail_workers=args.detail_workers,
        throttle=args.throttle,
    )
    invoices = data["invoices"]
    summary_rows = data["summary_rows"]
    detail_rows = data["detail_rows"]
    phone_rows = data["phone_rows"]
    iptv_rows = data["iptv_rows"]

    wb = build_workbook()

    summary_ws = wb["All_CUSTOMER_RECURRING"]
    summary_ws.append(TOP_LEVEL_COLUMNS)
    for row in summary_rows:
        summary_ws.append(row)
    autosize_columns(summary_ws)

    phone_ws = wb["PHONE"]
    iptv_ws = wb["IPTV"]
    phone_ws.append(DETAIL_COLUMNS)
    iptv_ws.append(DETAIL_COLUMNS)

    for row in phone_rows:
        phone_ws.append(row)
    for row in iptv_rows:
        iptv_ws.append(row)

    for ws in (phone_ws, iptv_ws):
        ws.insert_rows(1, amount=2)

    def _apply_totals(ws) -> None:
        first_data_row = 4
        last_row = ws.max_row
        quantity_col_letter = get_column_letter(QUANTITY_INDEX + 1)
        line_total_col_letter = get_column_letter(LINE_TOTAL_INDEX + 1)
        ws["N1"] = "Total Price"
        ws["O1"] = "Total Quantity"
        if last_row >= first_data_row:
            ws["N2"] = f"=SUM({line_total_col_letter}{first_data_row}:{line_total_col_letter}{last_row})"
            ws["O2"] = f"=SUM({quantity_col_letter}{first_data_row}:{quantity_col_letter}{last_row})"
        else:
            ws["N2"] = 0
            ws["O2"] = 0
        ws["N2"].number_format = CURRENCY_FORMAT
        ws["O2"].number_format = "0"
        ws["P1"] = ""
        ws["P2"] = ""
        for row_idx in range(first_data_row, last_row + 1):
            price_cell = ws.cell(row=row_idx, column=PRICE_INDEX + 1)
            price_cell.number_format = CURRENCY_FORMAT
            line_total_cell = ws.cell(row=row_idx, column=LINE_TOTAL_INDEX + 1)
            line_total_cell.number_format = CURRENCY_FORMAT

    _apply_totals(phone_ws)
    _apply_totals(iptv_ws)

    autosize_columns(phone_ws)
    autosize_columns(iptv_ws)

    timestamp = datetime.datetime.now(datetime.timezone.utc).astimezone().strftime("_%Y-%m-%d_%H-%M-%S")
    os.makedirs(args.output_dir, exist_ok=True)
    output_path = os.path.join(args.output_dir, f"CustomerRecurringReport{timestamp}.xlsx")
    wb.save(output_path)

    print(f"[INFO] Wrote customer recurring report: {output_path}")
    print(
        "[INFO] Summary rows: %s | Detail rows (PHONE=%s, IPTV=%s, total=%s)"
        % (len(summary_rows), len(phone_rows), len(iptv_rows), len(detail_rows)),
        file=sys.stderr,
    )


if __name__ == "__main__":
    main()
