
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Fetch ALL active Recurring Invoices from Zoho Books (API v3), then write a raw
inspection workbook (optionally starting from an existing Excel template).

What it does (Phase 1: Inspect):
- Calls /recurringinvoices with pagination until page_context.has_more_page is false
- Writes a worksheet named 'All_Active_Recurring_Invoices' into your Excel file
  (creating/replacing that sheet if it exists) with:
    idx, recurring_invoice_id, customer_name, status, next_invoice_date,
    start_date, end_date, total, currency_code, json_pretty (truncated if huge)
- Writes detail worksheets with one row per matching line item:
    * 'All_Recurring_Support' for designated support SKU IDs
    * 'All_Recurring_Cameras' for designated camera SKU IDs
    * 'All_Recurring_Intercom' for designated intercom SKU IDs
    * 'All_Recurring_Warranty' for designated warranty SKU IDs

Usage (env vars):
  export ZOHO_ORG_ID="1234567890"
  export ZOHO_ACCESS_TOKEN="1000.xxxxxx"          # current OAuth access token
  # Optional (auto-refresh if 401 invalid token):
  export ZOHO_REFRESH_TOKEN="1000.xxxxxx"
  export ZOHO_CLIENT_ID="1000.xxxxxx"
  export ZOHO_CLIENT_SECRET="xxxxxxxxxx"
  # Optional domains (defaults shown):
  export ZOHO_BOOKS_DOMAIN="books.zohoapis.com"
  export ZOHO_ACCOUNTS_DOMAIN="accounts.zoho.com"

Run (fresh workbook):
  python3 recurring_report.py --per-page 200

Run (reuse a template):
  python3 recurring_report.py \
      --template "Recurring_Report_Template.xlsx" \
      --sheet All_Active_Recurring_Invoices \
      --per-page 200

Notes:
- Requires: requests, openpyxl  (pip install requests openpyxl)
- Only invoices with status 'active' are fetched.
- json_pretty column is truncated to ~30k chars to avoid Excel cell limits.
"""

import os
import sys
import json
import time
import argparse
import datetime
import threading
import calendar
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from collections import defaultdict
from functools import lru_cache
from typing import Dict, Any, List, Optional, Tuple, Set

import requests
from requests.adapters import HTTPAdapter
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from report_generator.utils import load_env

try:
    from .recurring_customer_books import collect_customer_books_data
except ImportError:
    try:  # fallback when executed as a top-level script
        from recurring_customer_books import collect_customer_books_data  # type: ignore
    except ImportError:
        collect_customer_books_data = None  # type: ignore

STATIC_CONFIG: Dict[str, Optional[str]] = {
    # Fill values below if you prefer hard-coded credentials instead of environment variables.
    "ZOHO_ORG_ID": None,
    "ZOHO_ACCESS_TOKEN": None,
    "ZOHO_REFRESH_TOKEN": None,
    "ZOHO_CLIENT_ID": None,
    "ZOHO_CLIENT_SECRET": None,
    "ZOHO_BOOKS_DOMAIN":  "www.zohoapis.com",
    "ZOHO_ACCOUNTS_DOMAIN": 'accounts.zoho.com',
}

_ACCESS_TOKEN_CACHE: Optional[str] = None
_session_local = threading.local()
REQUEST_THROTTLE_SECONDS = 0.2


def get_http_session(key: str = "zoho_books") -> requests.Session:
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

# -----------------------------
# Config helpers
# -----------------------------

def get_env(name: str, default: Optional[str] = None, required: bool = False) -> Optional[str]:
    load_env()
    val = os.getenv(name)
    if not val:
        val = STATIC_CONFIG.get(name)
    if val in (None, ""):
        val = default
    if required and not val:
        print(
            f"ERROR: Missing required setting for {name}. "
            f"Provide it via environment variable or STATIC_CONFIG.",
            file=sys.stderr,
        )
        sys.exit(1)
    return val

@lru_cache(maxsize=None)
def build_books_base_url() -> str:
    domain = get_env("ZOHO_BOOKS_DOMAIN", "books.zohoapis.com") or "books.zohoapis.com"
    domain = str(domain).strip()
    if not domain:
        domain = "books.zohoapis.com"

    if domain.startswith(("http://", "https://")):
        base = domain.rstrip("/")
    else:
        base = f"https://{domain}".rstrip("/")

    # If caller already supplied the full API root, honor it as-is.
    for suffix in ("/api/v3", "/books/v3"):
        if base.lower().endswith(suffix):
            return base

    host_part = base.split("://", 1)[1]
    if host_part.startswith("books.") and "zohoapis.com" in host_part:
        return f"{base}/api/v3"
    if host_part.endswith("zohoapis.com"):
        return f"{base}/books/v3"
    return f"{base}/api/v3"

@lru_cache(maxsize=None)
def build_accounts_base_url() -> str:
    domain = get_env("ZOHO_ACCOUNTS_DOMAIN", "accounts.zoho.com")
    return f"https://{domain}"

# -----------------------------
# OAuth Refresh
# -----------------------------

def refresh_access_token_if_possible() -> Optional[str]:
    """
    Attempts to refresh the OAuth access token using refresh_token flow.
    Returns new access token if successful, else None.
    """
    global _ACCESS_TOKEN_CACHE
    client_id = get_env("ZOHO_CLIENT_ID")
    client_secret = get_env("ZOHO_CLIENT_SECRET")
    refresh_token = get_env("ZOHO_REFRESH_TOKEN")
    if not (refresh_token and client_id and client_secret):
        if not getattr(refresh_access_token_if_possible, "_warned_missing", False):
            print(
                "Cannot refresh access token automatically: missing ZOHO_CLIENT_ID, "
                "ZOHO_CLIENT_SECRET, or ZOHO_REFRESH_TOKEN.",
                file=sys.stderr,
            )
            refresh_access_token_if_possible._warned_missing = True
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
    except requests.RequestException as e:
        print(f"Token refresh request failed: {e}", file=sys.stderr)
        return None

    if resp.status_code != 200:
        print(f"Token refresh failed: HTTP {resp.status_code} - {resp.text}", file=sys.stderr)
        return None

    payload = safe_json(resp)
    access_token = payload.get("access_token") if isinstance(payload, dict) else None
    if access_token:
        os.environ["ZOHO_ACCESS_TOKEN"] = access_token
        STATIC_CONFIG["ZOHO_ACCESS_TOKEN"] = access_token
        _ACCESS_TOKEN_CACHE = access_token
        print("Refreshed access token successfully.", file=sys.stderr)
        return access_token

    print(f"Token refresh response missing access_token: {payload}", file=sys.stderr)
    return None


def ensure_access_token(force_refresh: bool = False) -> str:
    """
    Returns a usable Zoho access token. If force_refresh is True, skips cache
    and attempts a refresh using the stored refresh token details.
    """
    global _ACCESS_TOKEN_CACHE

    if not force_refresh:
        if _ACCESS_TOKEN_CACHE:
            return _ACCESS_TOKEN_CACHE
        token = get_env("ZOHO_ACCESS_TOKEN")
        if token:
            _ACCESS_TOKEN_CACHE = str(token)
            return _ACCESS_TOKEN_CACHE

    refreshed = refresh_access_token_if_possible()
    if refreshed:
        return refreshed

    if not force_refresh:
        token = get_env("ZOHO_ACCESS_TOKEN")
        if token:
            _ACCESS_TOKEN_CACHE = str(token)
            return _ACCESS_TOKEN_CACHE

    print(
        "ERROR: Unable to obtain a Zoho access token. Provide ZOHO_ACCESS_TOKEN or "
        "configure refresh credentials in STATIC_CONFIG or environment variables.",
        file=sys.stderr,
    )
    sys.exit(1)

# -----------------------------
# Request helper with retries
# -----------------------------

def zoho_request(
    method: str,
    path: str,
    params: Dict[str, Any],
    max_retries: int = 5,
    backoff_base: float = 1.6,
) -> requests.Response:
    """
    Make a Zoho Books API request with:
      - Bearer token auth (Zoho-oauthtoken)
      - Exponential backoff on 429
      - Single token-refresh attempt on 401 invalid token
      - Retries on transient 5xx
    """
    url = f"{build_books_base_url()}{path}"
    attempt = 0
    session = get_http_session("zoho_books")

    while True:
        attempt += 1
        access_token = ensure_access_token()
        headers = {
            "Authorization": f"Zoho-oauthtoken {access_token}",
            "Accept": "application/json",
            "User-Agent": "wifiplex-zoho-books-recurring-invoices/1.1",
        }
        try:
            if REQUEST_THROTTLE_SECONDS > 0:
                time.sleep(REQUEST_THROTTLE_SECONDS)
            resp = session.request(method, url, headers=headers, params=params, timeout=45)
        except requests.RequestException as e:
            if attempt >= max_retries:
                raise
            sleep_s = min(45, backoff_base ** attempt)
            print(
                f"Network error: {e}; retrying in {sleep_s:.1f}s "
                f"(attempt {attempt}/{max_retries})",
                file=sys.stderr,
            )
            time.sleep(sleep_s)
            continue

        if resp.status_code == 200:
            return resp

        if resp.status_code == 429:
            if attempt >= max_retries:
                return resp
            retry_after = resp.headers.get("Retry-After")
            try:
                sleep_s = float(retry_after) if retry_after else backoff_base ** attempt
            except ValueError:
                sleep_s = backoff_base ** attempt
            sleep_s = max(1.0, min(60.0, sleep_s))
            print(f"Rate limited (429). Sleeping {sleep_s:.1f}s then retry (attempt {attempt}/{max_retries})", file=sys.stderr)
            time.sleep(sleep_s)
            continue

        if resp.status_code == 401 and attempt <= max_retries:
            body = safe_json(resp)
            msg = (body or {}).get("message", "")
            code = (body or {}).get("code")
            invalid = (isinstance(code, (int, str)) and str(code).upper().find("INVALID") >= 0) \
                      or ("invalid oauth token" in str(msg).lower())
            if invalid:
                ensure_access_token(force_refresh=True)
                continue  # retry immediately
        if 500 <= resp.status_code < 600 and attempt < max_retries:
            sleep_s = min(45, backoff_base ** attempt)
            print(f"Server error {resp.status_code}. Retrying in {sleep_s:.1f}s (attempt {attempt}/{max_retries})", file=sys.stderr)
            time.sleep(sleep_s)
            continue
        return resp

def safe_json(resp: requests.Response) -> Any:
    try:
        return resp.json()
    except Exception:
        return None

# -----------------------------
# Recurring Invoices fetcher
# -----------------------------

def fetch_all_recurring_invoices(
    organization_id: str,
    per_page: int = 200,
    status: str = "all",
    extra_params: Optional[Dict[str, Any]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """
    Fetch all recurring invoices following page_context.has_more_page.
    status: 'all' | 'draft' | 'active' | 'paused' | 'expired'
    Returns (records, last_page_context)
    """
    if not 1 <= per_page <= 200:
        raise ValueError("per_page must be between 1 and 200")
    normalized_status = (status or "all").lower()
    if normalized_status not in {"draft", "active", "paused", "expired", "all"}:
        raise ValueError(f"Unsupported status '{status}'.")
    records: List[Dict[str, Any]] = []
    page = 1
    last_page_ctx: Dict[str, Any] = {}

    base_params: Dict[str, Any] = {
        "organization_id": organization_id,
        "per_page": per_page,
        "page": page,
    }
    if normalized_status != "all":
        base_params["status"] = normalized_status
    if extra_params:
        base_params.update(extra_params)

    while True:
        base_params["page"] = page
        resp = zoho_request("GET", "/recurringinvoices", base_params)
        if resp.status_code != 200:
            raise RuntimeError(f"Zoho API error HTTP {resp.status_code}: {resp.text}")
        payload = safe_json(resp)
        if not isinstance(payload, dict):
            raise RuntimeError("Unexpected non-JSON response from Zoho API")

        code = payload.get("code", 0)
        if str(code) != "0":
            raise RuntimeError(f"Zoho API returned code={code}, payload={payload}")

        page_ctx = payload.get("page_context") or {}
        last_page_ctx = page_ctx

        items = payload.get("recurring_invoices") or []
        if not isinstance(items, list):
            raise RuntimeError(f"Unexpected 'recurring_invoices' type: {type(items)}")
        records.extend(items)

        if not bool(page_ctx.get("has_more_page")):
            break
        page += 1

    return records, last_page_ctx

def fetch_recurring_invoice_detail(
    organization_id: str,
    recurring_invoice_id: str,
) -> Dict[str, Any]:
    params = {"organization_id": organization_id}
    resp = zoho_request("GET", f"/recurringinvoices/{recurring_invoice_id}", params)
    if resp.status_code != 200:
        raise RuntimeError(f"Recurring invoice {recurring_invoice_id} failed with HTTP {resp.status_code}: {resp.text}")

    payload = safe_json(resp)
    if not isinstance(payload, dict):
        raise RuntimeError(f"Unexpected non-JSON response for recurring invoice {recurring_invoice_id}")
    code = payload.get("code", 0)
    if str(code) != "0":
        raise RuntimeError(f"Zoho API returned code={code} for recurring invoice {recurring_invoice_id}: {payload}")

    invoice = payload.get("recurring_invoice")
    if not isinstance(invoice, dict):
        raise RuntimeError(f"Recurring invoice payload missing 'recurring_invoice' object: {payload}")
    return invoice

# -----------------------------
# Excel helpers
# -----------------------------

def ensure_workbook(path: str) -> Workbook:
    """
    Load an existing workbook. If it doesn't exist, create a new one.
    """
    if os.path.exists(path):
        try:
            return load_workbook(path)
        except Exception as e:
            print(f"Failed to load workbook '{path}': {e}", file=sys.stderr)
            sys.exit(1)
    wb = Workbook()
    # Create an initial dummy sheet; we'll replace with our target sheet anyway.
    ws = wb.active
    ws.title = "Sheet1"
    return wb

def prepare_output_sheets(
    wb: Workbook,
    summary_name: str,
    detail_name: Optional[str],
    extra_names: Optional[List[str]] = None,
    include_details: bool = True,
) -> Tuple[Worksheet, Optional[Worksheet], Dict[str, Worksheet]]:
    """
    Ensure the workbook contains only the requested summary (and optional detail) sheets,
    clearing their contents.
    """
    target_names: List[str] = [summary_name]
    if include_details and detail_name:
        target_names.append(detail_name)
    if extra_names:
        target_names.extend([name for name in extra_names if name not in target_names])

    sheets: Dict[str, Worksheet] = {}
    for name in target_names:
        if name in wb.sheetnames:
            ws = wb[name]
            ws.delete_rows(1, ws.max_row)
            sheets[name] = ws
        else:
            sheets[name] = wb.create_sheet(title=name)

    for name in list(wb.sheetnames):
        if name not in target_names:
            wb.remove(wb[name])

    if target_names:
        wb._sheets = [wb[name] for name in target_names]

    summary_ws = sheets[summary_name]
    detail_ws = sheets.get(detail_name) if (include_details and detail_name) else None
    extra_ws = {}
    if extra_names:
        for name in extra_names:
            if name in sheets:
                extra_ws[name] = sheets[name]
    return summary_ws, detail_ws, extra_ws

def autosize_columns(ws):
    """
    Best-effort autosize based on content length (cap width for very long columns).
    """
    max_width = {}
    for row in ws.iter_rows(values_only=True):
        for idx, val in enumerate(row, start=1):
            s = "" if val is None else str(val)
            max_width[idx] = max(max_width.get(idx, 0), len(s))
    for idx, w in max_width.items():
        col = get_column_letter(idx)
        ws.column_dimensions[col].width = min(80, max(10, w + 2))

def hide_non_dashboard_sheets(wb: Workbook, keep_visible: Optional[Set[str]] = None) -> None:
    """
    Hide all sheets except the dashboard (and any explicitly kept visible).
    """
    visible = {DASHBOARD_SHEET_NAME}
    if keep_visible:
        visible |= set(keep_visible)
    if DASHBOARD_SHEET_NAME not in wb.sheetnames:
        return
    for name in wb.sheetnames:
        if name not in visible:
            wb[name].sheet_state = "hidden"
    wb.active = wb.sheetnames.index(DASHBOARD_SHEET_NAME)

# -----------------------------
# Row projection for quick scan
# -----------------------------

TOP_LEVEL_COLUMNS = [
    "idx",
    "recurring_invoice_id",
    "recurrence_name",
    "repeat_every",
    "repeat_frequency",      # day/week/month/year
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
    "json_pretty",           # truncated if needed
]

def project_row(idx: int, inv: Dict[str, Any]) -> List[Any]:
    """
    Extract some helpful top-level fields; keep full JSON (pretty) at the end.
    """
    def g(k, default=""):
        return inv.get(k, default)

    pretty = json.dumps(inv, ensure_ascii=False, indent=2)
    # Excel cell content limit is ~32k chars; truncate to ~30k to be safe.
    MAX_CELL = 30000
    if len(pretty) > MAX_CELL:
        pretty = pretty[:MAX_CELL] + "\n...[TRUNCATED]..."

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

BASE_DETAIL_COLUMNS = [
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
]

DETAIL_COLUMNS = BASE_DETAIL_COLUMNS + ["line_total"]
SUPPORT_DETAIL_COLUMNS = BASE_DETAIL_COLUMNS + ["Logements", "line_total"]

RECURRING_INVOICE_INDEX = BASE_DETAIL_COLUMNS.index("recurring_invoice_id")
ITEM_ID_INDEX = BASE_DETAIL_COLUMNS.index("item_id")
QUANTITY_INDEX = BASE_DETAIL_COLUMNS.index("quantity")
PRICE_INDEX = BASE_DETAIL_COLUMNS.index("price")
LINE_TOTAL_INDEX = DETAIL_COLUMNS.index("line_total")
SUPPORT_LOGEMENTS_INDEX = SUPPORT_DETAIL_COLUMNS.index("Logements")
SUPPORT_LINE_TOTAL_INDEX = SUPPORT_DETAIL_COLUMNS.index("line_total")

CURRENCY_FORMAT = '"$"#,##0.00'

DASHBOARD_SHEET_NAME = "Recurring_Dashboard"
LANDLORD_PHONE_SHEET_NAME = "Landlord Phone"
ALL_ITEMS_SHEET_NAME = "All_Recurring_Internet"
SUMMARY_SHEETS = [
    ("All_Recurring_Support", "Logements"),
    ("All_Recurring_Cameras", "Quantity"),
    ("All_Recurring_Intercom", "Quantity"),
    ("All_Recurring_Warranty", "Quantity"),
    (ALL_ITEMS_SHEET_NAME, "Quantity"),
    (LANDLORD_PHONE_SHEET_NAME, "Quantity"),
    ("PHONE", "Quantity"),
    ("IPTV", "Quantity"),
]
SUMMARY_SHEET_NAMES = {name for name, _ in SUMMARY_SHEETS}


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

def _now_local() -> datetime.datetime:
    return datetime.datetime.now(datetime.timezone.utc).astimezone()


def _previous_month_end(now: Optional[datetime.datetime] = None) -> datetime.date:
    current = (now or _now_local()).date()
    first_of_month = current.replace(day=1)
    return first_of_month - datetime.timedelta(days=1)


def _reporting_month_key(cutoff: Optional[datetime.date] = None) -> str:
    target = cutoff or _previous_month_end()
    return target.strftime("%Y-%m")

def _parse_date_value(value: Any) -> Optional[datetime.date]:
    if not value:
        return None
    if isinstance(value, datetime.date):
        return value
    text = str(value).strip()
    if not text:
        return None
    try:
        return datetime.date.fromisoformat(text.split("T", 1)[0])
    except Exception:
        return None

def _parse_cutoff_date(raw: Optional[str]) -> Optional[datetime.date]:
    if not raw:
        return None
    text = str(raw).strip()
    if not text:
        return None
    try:
        if len(text) == 7 and text[4] == "-":
            year = int(text[:4])
            month = int(text[5:7])
            last_day = calendar.monthrange(year, month)[1]
            return datetime.date(year, month, last_day)
        return datetime.date.fromisoformat(text)
    except Exception:
        return None

def _within_start_cutoff(inv: Dict[str, Any], cutoff: datetime.date) -> bool:
    start_dt = _parse_date_value(inv.get("start_date") or "")
    if start_dt is None:
        return True
    return start_dt <= cutoff

def project_detail_row(detail: Dict[str, Any], item: Dict[str, Any]) -> Tuple[List[Any], float, float]:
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
    if item_id not in ("", None):
        item_id = str(item_id)
    else:
        item_id = ""
    item_name = (
        item.get("name")
        or item.get("item_name")
        or item.get("description")
        or ""
    )
    if item_name not in ("", None):
        item_name = str(item_name)
    quantity_raw = item.get("quantity", "")
    quantity_val = _to_number(quantity_raw)
    quantity_display = quantity_val
    price_raw = (
        item.get("rate")
        or item.get("price")
        or item.get("item_total")
        or item.get("unit_price")
        or ""
    )
    price_val = _to_number(price_raw)
    price_display = price_val if price_raw not in ("", None) else price_raw
    logements = 9.0 if abs(price_val - 480.0) < 1e-6 else quantity_val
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
        item_id,
        item_name,
        quantity_display,
        price_display,
    ]
    return row, logements, line_total

# -----------------------------
# CLI + main
# -----------------------------

EMPTY_SUPPORT_SHEETS = [
    "All_Recurring_Cameras",
    "All_Recurring_Intercom",
    "All_Recurring_Warranty",
    ALL_ITEMS_SHEET_NAME,
    "All_CUSTOMER_RECURRING",
    LANDLORD_PHONE_SHEET_NAME,
    "PHONE",
    "IPTV",
    DASHBOARD_SHEET_NAME,
]

SUPPORT_ITEM_IDS = {
    "1935582000000162307",
    "1935582000044421011",
    "1935582000050507349",
    "1935582000050507360",
    "1935582000075939107",
}

CAMERA_ITEM_IDS = {
    "1935582000000162316",
}

INTERCOM_ITEM_IDS = {
    "1935582000024177902",
}

WARRANTY_ITEM_IDS = {
    "1935582000010312374",
}

LANDLORD_PHONE_ITEM_IDS = {
    "1935582000005624640",
    "1935582000024177785",
    "1935582000070445623",
    "1935582000024177794",
}

INTERNET_ITEM_IDS = {
    "1935582000002551252",
    "1935582000014649185",
    "1935582000024177776",
    "1935582000024177920",
    "1935582000024529785",
    "1935582000026807125",
    "1935582000027149009",
    "1935582000027443101",
    "1935582000029819435",
    "1935582000035664943",
    "1935582000051164333",
    "1935582000051164342",
    "1935582000051164351",
    "1935582000051164360",
    "1935582000051164369",
    "1935582000051164378",
    "1935582000051579674",
    "1935582000053382010",
    "1935582000053382028",
    "1935582000053382052",
    "1935582000053382061",
    "1935582000053382079",
    "1935582000053382088",
    "1935582000056688265",
    "1935582000056896032",
    "1935582000056896042",
    "1935582000056896131",
    "1935582000056896140",
    "1935582000056896149",
    "1935582000056896549",
    "1935582000056913127",
    "1935582000057763013",
    "1935582000057772015",
    "1935582000057969347",
    "1935582000057971241",
    "1935582000058418075",
    "1935582000059624035",
    "1935582000060871028",
    "1935582000064113711",
    "1935582000068314446",
    "1935582000068314619",
    "1935582000068979253",
    "1935582000074043961",
}

def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Fetch all Zoho Books active Recurring Invoices and write Excel summaries.")
    p.add_argument("--template", type=str, default=None,
                   help="Optional path to an existing Excel template; if omitted a fresh workbook is used")
    p.add_argument("--sheet", type=str, default="All_Active_Recurring_Invoices",
                   help="Worksheet name to (re)create for active recurring invoices (default: All_Active_Recurring_Invoices)")
    p.add_argument("--per-page", type=int, default=200, help="Items per page (1..200). Default: 200")
    p.add_argument("--extra", type=str, default=None,
                   help='Extra query params as JSON, e.g. \'{"customer_id": "123"}\'')
    p.add_argument("--max-start-date", type=str, default=None,
                   help="Exclude invoices with start_date after this date (YYYY-MM or YYYY-MM-DD).")
    p.add_argument("--details-sheet", type=str, default="All_Recurring_Support",
                   help="Worksheet name for flattened recurring invoice line items (default: All_Recurring_Support)")
    p.add_argument("--skip-details", action="store_true",
                   help="Skip per-invoice detail fetch (only writes the raw list).")
    p.add_argument("--detail-workers", type=int, default=5,
                   help="Concurrent requests for per-invoice details (default: 5).")
    return p.parse_args(argv)

def main(argv: Optional[List[str]] = None, output_dir: Optional[str | Path] = None) -> Path:
    args = parse_args(argv)

    if not 1 <= args.per_page <= 200:
        print("--per-page must be between 1 and 200.", file=sys.stderr)
        sys.exit(2)

    if args.detail_workers is not None and args.detail_workers < 1:
        print("--detail-workers must be at least 1.", file=sys.stderr)
        sys.exit(2)

    org_id = str(get_env("ZOHO_ORG_ID", required=True))

    # Ensure we have a valid token before making API calls.
    ensure_access_token()

    # Parse optional extra params
    extra_params = None
    if args.extra:
        try:
            extra_params = json.loads(args.extra)
            if not isinstance(extra_params, dict):
                raise ValueError("extra must be a JSON object")
        except Exception as e:
            print(f"Invalid --extra JSON: {e}", file=sys.stderr)
            sys.exit(2)

    start_ts = time.time()
    invoices, page_ctx = fetch_all_recurring_invoices(
        organization_id=org_id,
        per_page=args.per_page,
        status="active",
        extra_params=extra_params,
    )
    elapsed = time.time() - start_ts

    cutoff_date = _parse_cutoff_date(args.max_start_date)
    if args.max_start_date and not cutoff_date:
        print(f"[WARN] Ignoring invalid --max-start-date value: {args.max_start_date}", file=sys.stderr)
    if cutoff_date:
        before_count = len(invoices)
        invoices = [inv for inv in invoices if _within_start_cutoff(inv, cutoff_date)]
        removed = before_count - len(invoices)
        if removed > 0:
            print(
                f"[INFO] Filtered out {removed} invoices with start_date after {cutoff_date.isoformat()}",
                file=sys.stderr,
            )

    include_details = not args.skip_details

    output_base = None
    if output_dir:
        output_base = Path(output_dir).expanduser().resolve()
    if args.template:
        wb = ensure_workbook(args.template)
        if output_base is None:
            output_base = Path(args.template).resolve().parent
    else:
        wb = Workbook()
        if output_base is None:
            output_base = Path.cwd()
    output_base.mkdir(parents=True, exist_ok=True)
    summary_ws, support_ws, extra_ws = prepare_output_sheets(
        wb,
        args.sheet,
        args.details_sheet,
        extra_names=EMPTY_SUPPORT_SHEETS,
        include_details=include_details,
    )

    # Header
    summary_ws.append(TOP_LEVEL_COLUMNS)

    # Rows
    for i, inv in enumerate(invoices, start=1):
        summary_ws.append(project_row(i, inv))

    detail_counts: Dict[str, int] = {}
    rows_by_sheet: Dict[str, List[List[Any]]] = {}
    sheet_summary: Dict[str, Dict[str, float]] = defaultdict(lambda: {"quantity": 0.0, "monthly": 0.0})
    if include_details and invoices:
        detail_targets: Dict[str, Optional[Set[str]]] = {
            args.details_sheet: SUPPORT_ITEM_IDS,
            "All_Recurring_Cameras": CAMERA_ITEM_IDS,
            "All_Recurring_Intercom": INTERCOM_ITEM_IDS,
            "All_Recurring_Warranty": WARRANTY_ITEM_IDS,
            LANDLORD_PHONE_SHEET_NAME: LANDLORD_PHONE_ITEM_IDS,
            ALL_ITEMS_SHEET_NAME: INTERNET_ITEM_IDS,
        }
        rows_by_sheet = {name: [] for name in detail_targets}
        failed_detail_ids: List[str] = []
        failed_lock = threading.Lock()

        invoice_ids = [str(inv.get("recurring_invoice_id")) for inv in invoices if inv.get("recurring_invoice_id")]
        if invoice_ids:
            worker_count = min(max(1, args.detail_workers or 1), len(invoice_ids))

            def fetch_rows(
                inv_id: str,
            ) -> Tuple[
                List[List[Any]],
                List[List[Any]],
                List[List[Any]],
                List[List[Any]],
                List[List[Any]],
                List[List[Any]],
                Dict[str, Dict[str, float]],
            ]:
                detail = fetch_recurring_invoice_detail(org_id, inv_id)
                support_rows: List[List[Any]] = []
                camera_rows: List[List[Any]] = []
                intercom_rows: List[List[Any]] = []
                warranty_rows: List[List[Any]] = []
                landlord_phone_rows: List[List[Any]] = []
                all_item_rows: List[List[Any]] = []
                totals: Dict[str, Dict[str, float]] = defaultdict(lambda: {"quantity": 0.0, "monthly": 0.0})

                def record(sheet_name: str, quantity_value: float, monthly_value: float) -> None:
                    if sheet_name not in SUMMARY_SHEET_NAMES:
                        return
                    summary_entry = totals[sheet_name]
                    summary_entry["quantity"] += quantity_value
                    summary_entry["monthly"] += monthly_value

                line_items = detail.get("line_items") or []
                if line_items:
                    for item in line_items:
                        if not isinstance(item, dict):
                            continue
                        row, logements_val, line_total = project_detail_row(detail, item)
                        item_id = row[ITEM_ID_INDEX]
                        if item_id in INTERNET_ITEM_IDS:
                            all_item_rows.append(row + [line_total])
                            quantity_val = _to_number(row[QUANTITY_INDEX])
                            monthly_val = _monthly_amount(detail, line_total)
                            record(ALL_ITEMS_SHEET_NAME, quantity_val, monthly_val)
                        if not item_id:
                            continue
                        quantity_val = _to_number(row[QUANTITY_INDEX])
                        monthly_val = _monthly_amount(detail, line_total)
                        if item_id in SUPPORT_ITEM_IDS:
                            support_rows.append(row + [logements_val, line_total])
                            record("All_Recurring_Support", logements_val, monthly_val)
                        if item_id in CAMERA_ITEM_IDS:
                            camera_rows.append(row + [line_total])
                            record("All_Recurring_Cameras", quantity_val, monthly_val)
                        if item_id in INTERCOM_ITEM_IDS:
                            intercom_rows.append(row + [line_total])
                            record("All_Recurring_Intercom", quantity_val, monthly_val)
                        if item_id in WARRANTY_ITEM_IDS:
                            warranty_rows.append(row + [line_total])
                            record("All_Recurring_Warranty", quantity_val, monthly_val)
                        if item_id in LANDLORD_PHONE_ITEM_IDS:
                            landlord_phone_rows.append(row + [line_total])
                            record(LANDLORD_PHONE_SHEET_NAME, quantity_val, monthly_val)
                else:
                    row, logements_val, line_total = project_detail_row(detail, {})
                    item_id = row[ITEM_ID_INDEX]
                    if item_id in INTERNET_ITEM_IDS:
                        all_item_rows.append(row + [line_total])
                        quantity_val = _to_number(row[QUANTITY_INDEX])
                        monthly_val = _monthly_amount(detail, line_total)
                        record(ALL_ITEMS_SHEET_NAME, quantity_val, monthly_val)
                    if item_id:
                        quantity_val = _to_number(row[QUANTITY_INDEX])
                        monthly_val = _monthly_amount(detail, line_total)
                        if item_id in SUPPORT_ITEM_IDS:
                            support_rows.append(row + [logements_val, line_total])
                            record("All_Recurring_Support", logements_val, monthly_val)
                        if item_id in CAMERA_ITEM_IDS:
                            camera_rows.append(row + [line_total])
                            record("All_Recurring_Cameras", quantity_val, monthly_val)
                        if item_id in INTERCOM_ITEM_IDS:
                            intercom_rows.append(row + [line_total])
                            record("All_Recurring_Intercom", quantity_val, monthly_val)
                        if item_id in WARRANTY_ITEM_IDS:
                            warranty_rows.append(row + [line_total])
                            record("All_Recurring_Warranty", quantity_val, monthly_val)
                        if item_id in LANDLORD_PHONE_ITEM_IDS:
                            landlord_phone_rows.append(row + [line_total])
                            record(LANDLORD_PHONE_SHEET_NAME, quantity_val, monthly_val)
                return (
                    support_rows,
                    camera_rows,
                    intercom_rows,
                    warranty_rows,
                    landlord_phone_rows,
                    all_item_rows,
                    totals,
                )

            progress_interval = max(25, worker_count)
            total = len(invoice_ids)
            with ThreadPoolExecutor(max_workers=worker_count) as executor:
                future_map = {executor.submit(fetch_rows, inv_id): inv_id for inv_id in invoice_ids}
                for idx, future in enumerate(as_completed(future_map), start=1):
                    inv_id = future_map[future]
                    try:
                        (
                            support_rows,
                            camera_rows,
                            intercom_rows,
                            warranty_rows,
                            landlord_phone_rows,
                            all_item_rows,
                            totals,
                        ) = future.result()
                    except Exception as exc:
                        print(f"Failed to fetch detail for {inv_id}: {exc}", file=sys.stderr)
                        with failed_lock:
                            failed_detail_ids.append(inv_id)
                        continue
                    if support_rows:
                        rows_by_sheet[args.details_sheet].extend(support_rows)
                    if camera_rows:
                        rows_by_sheet["All_Recurring_Cameras"].extend(camera_rows)
                    if intercom_rows:
                        rows_by_sheet["All_Recurring_Intercom"].extend(intercom_rows)
                    if warranty_rows:
                        rows_by_sheet["All_Recurring_Warranty"].extend(warranty_rows)
                    if landlord_phone_rows:
                        rows_by_sheet[LANDLORD_PHONE_SHEET_NAME].extend(landlord_phone_rows)
                    if all_item_rows:
                        rows_by_sheet[ALL_ITEMS_SHEET_NAME].extend(all_item_rows)
                    for sheet_name, data in totals.items():
                        entry = sheet_summary[sheet_name]
                        entry["quantity"] += data["quantity"]
                        entry["monthly"] += data["monthly"]
                    if idx % progress_interval == 0 or idx == total:
                        print(
                            f"Fetched details for {idx}/{total} invoices...",
                            file=sys.stderr,
                        )

            if failed_detail_ids:
                print(
                    f"[WARN] Retrying detail fetch for {len(failed_detail_ids)} invoices serially...",
                    file=sys.stderr,
                )
                for inv_id in failed_detail_ids:
                    for attempt in range(1, 4):
                        try:
                            (
                                support_rows,
                                camera_rows,
                                intercom_rows,
                                warranty_rows,
                                landlord_phone_rows,
                                all_item_rows,
                                totals,
                            ) = fetch_rows(inv_id)
                        except Exception as exc:
                            if attempt >= 3:
                                print(f"[ERROR] Giving up on detail for {inv_id}: {exc}", file=sys.stderr)
                                break
                            backoff = min(120, 30 * attempt)
                            print(
                                f"[WARN] Retry {attempt} for {inv_id} in {backoff}s due to {exc}",
                                file=sys.stderr,
                            )
                            time.sleep(backoff)
                            continue
                        else:
                            if support_rows:
                                rows_by_sheet[args.details_sheet].extend(support_rows)
                            if camera_rows:
                                rows_by_sheet["All_Recurring_Cameras"].extend(camera_rows)
                            if intercom_rows:
                                rows_by_sheet["All_Recurring_Intercom"].extend(intercom_rows)
                            if warranty_rows:
                                rows_by_sheet["All_Recurring_Warranty"].extend(warranty_rows)
                            if landlord_phone_rows:
                                rows_by_sheet[LANDLORD_PHONE_SHEET_NAME].extend(landlord_phone_rows)
                            if all_item_rows:
                                rows_by_sheet[ALL_ITEMS_SHEET_NAME].extend(all_item_rows)
                            for sheet_name, data in totals.items():
                                entry = sheet_summary[sheet_name]
                                entry["quantity"] += data["quantity"]
                                entry["monthly"] += data["monthly"]
                            break

    # Autosize for readability
    autosize_columns(summary_ws)

    detail_count = 0
    if include_details:
        sheet_to_ws: Dict[str, Worksheet] = {}
        if support_ws is not None:
            sheet_to_ws[args.details_sheet] = support_ws
        sheet_to_ws.update(extra_ws)

        for sheet_name, rows in rows_by_sheet.items():
            ws_target = sheet_to_ws.get(sheet_name)
            if not ws_target:
                continue
            is_support_sheet = sheet_name == args.details_sheet
            header = SUPPORT_DETAIL_COLUMNS if is_support_sheet else DETAIL_COLUMNS
            if rows:
                ws_target.append(header)
                for row in rows:
                    ws_target.append(row)

                ws_target.insert_rows(1, amount=2)

                quantity_col_letter = get_column_letter(QUANTITY_INDEX + 1)
                price_col_letter = get_column_letter(PRICE_INDEX + 1)
                line_total_col_letter = (
                    get_column_letter(SUPPORT_LINE_TOTAL_INDEX + 1)
                    if is_support_sheet
                    else get_column_letter(LINE_TOTAL_INDEX + 1)
                )
                first_data_row = 4
                last_row = ws_target.max_row

                if is_support_sheet:
                    logements_col_letter = get_column_letter(SUPPORT_LOGEMENTS_INDEX + 1)
                    ws_target["N1"] = "Total Logements"
                    ws_target["O1"] = ""
                    if last_row >= first_data_row:
                        ws_target["N2"] = (
                            f"=SUM({logements_col_letter}{first_data_row}:{logements_col_letter}{last_row})"
                        )
                    else:
                        ws_target["N2"] = 0
                    ws_target["O2"] = ""
                    ws_target["P1"] = ""
                    ws_target["P2"] = ""
                else:
                    ws_target["N1"] = "Total Price"
                    ws_target["O1"] = "Total Quantity"
                    if last_row >= first_data_row:
                        ws_target["N2"] = (
                            f"=SUM({line_total_col_letter}{first_data_row}:{line_total_col_letter}{last_row})"
                        )
                        ws_target["O2"] = (
                            f"=SUM({quantity_col_letter}{first_data_row}:{quantity_col_letter}{last_row})"
                        )
                    else:
                        ws_target["N2"] = 0
                        ws_target["O2"] = 0
                    ws_target["N2"].number_format = CURRENCY_FORMAT
                    ws_target["O2"].number_format = "0"
                    ws_target["P1"] = ""
                    ws_target["P2"] = ""

                for row_idx in range(first_data_row, last_row + 1):
                    price_cell = ws_target.cell(row=row_idx, column=PRICE_INDEX + 1)
                    price_cell.number_format = CURRENCY_FORMAT
                    line_total_cell = ws_target.cell(
                        row=row_idx,
                        column=(SUPPORT_LINE_TOTAL_INDEX + 1) if is_support_sheet else (LINE_TOTAL_INDEX + 1),
                    )
                    line_total_cell.number_format = CURRENCY_FORMAT

                autosize_columns(ws_target)
                detail_counts[sheet_name] = len(rows)
                detail_count += len(rows)
            else:
                # Ensure All_Recurring_Internet sheet appears even if empty
                if sheet_name == ALL_ITEMS_SHEET_NAME:
                    ws_target.append(header)
                    autosize_columns(ws_target)
                detail_counts[sheet_name] = len(rows)

    # Populate sheets with customer recurring invoices
    customer_summary_rows: List[List[Any]] = []
    customer_phone_rows: List[List[Any]] = []
    customer_iptv_rows: List[List[Any]] = []

    customer_summary_totals: Dict[str, Dict[str, float]] = {}
    if collect_customer_books_data is not None:
        try:
            customer_dataset = collect_customer_books_data(
                per_page=args.per_page,
                detail_workers=args.detail_workers,
                throttle=REQUEST_THROTTLE_SECONDS,
            )
            customer_summary_rows = customer_dataset.get("summary_rows", [])
            customer_phone_rows = customer_dataset.get("phone_rows", [])
            customer_iptv_rows = customer_dataset.get("iptv_rows", [])
            customer_summary_totals = customer_dataset.get("summary_totals", {}) or {}
            print(
                "[DEBUG] CUSTOMER_BOOKS summary=%s phone=%s iptv=%s"
                % (
                    len(customer_summary_rows),
                    len(customer_phone_rows),
                    len(customer_iptv_rows),
                ),
                file=sys.stderr,
            )
        except Exception as exc:  # pylint: disable=broad-except
            print(f"Failed to collect CUSTOMER_BOOKS data: {exc}", file=sys.stderr)
    else:
        print("[DEBUG] CUSTOMER_BOOKS helper not available; skipping.", file=sys.stderr)
    for sheet_name, data in customer_summary_totals.items():
        entry = sheet_summary[sheet_name]
        entry["quantity"] += data.get("quantity", 0.0)
        entry["monthly"] += data.get("monthly", 0.0)

    customer_ws = extra_ws.get("All_CUSTOMER_RECURRING")
    if customer_ws is not None:
        customer_ws.append(TOP_LEVEL_COLUMNS)
        for row in customer_summary_rows:
            customer_ws.append(row)
        autosize_columns(customer_ws)

    phone_ws = extra_ws.get("PHONE")
    if phone_ws is not None:
        phone_ws.append(DETAIL_COLUMNS)
        for row in customer_phone_rows:
            phone_ws.append(row)
        phone_ws.insert_rows(1, amount=2)
        first_data_row = 4
        last_row = phone_ws.max_row
        quantity_col_letter = get_column_letter(QUANTITY_INDEX + 1)
        line_total_col_letter = get_column_letter(LINE_TOTAL_INDEX + 1)
        phone_ws["N1"] = "Total Price"
        phone_ws["O1"] = "Total Quantity"
        if last_row >= first_data_row:
            phone_ws["N2"] = f"=SUM({line_total_col_letter}{first_data_row}:{line_total_col_letter}{last_row})"
            phone_ws["O2"] = f"=SUM({quantity_col_letter}{first_data_row}:{quantity_col_letter}{last_row})"
        else:
            phone_ws["N2"] = 0
            phone_ws["O2"] = 0
        phone_ws["N2"].number_format = CURRENCY_FORMAT
        phone_ws["O2"].number_format = "0"
        phone_ws["P1"] = ""
        phone_ws["P2"] = ""
        for row_idx in range(first_data_row, last_row + 1):
            price_cell = phone_ws.cell(row=row_idx, column=PRICE_INDEX + 1)
            price_cell.number_format = CURRENCY_FORMAT
            line_total_cell = phone_ws.cell(row=row_idx, column=LINE_TOTAL_INDEX + 1)
            line_total_cell.number_format = CURRENCY_FORMAT
        autosize_columns(phone_ws)
        detail_counts["PHONE"] = len(customer_phone_rows)
    else:
        detail_counts.setdefault("PHONE", 0)

    unique_iptv_tenants = 0
    iptv_ws = extra_ws.get("IPTV")
    if iptv_ws is not None:
        iptv_ws.append(DETAIL_COLUMNS)
        for row in customer_iptv_rows:
            iptv_ws.append(row)
        iptv_invoice_ids = {
            str(row[RECURRING_INVOICE_INDEX])
            for row in customer_iptv_rows
            if len(row) > RECURRING_INVOICE_INDEX and row[RECURRING_INVOICE_INDEX]
        }
        unique_iptv_tenants = len(iptv_invoice_ids)
        iptv_ws.insert_rows(1, amount=2)
        first_data_row = 4
        last_row = iptv_ws.max_row
        quantity_col_letter = get_column_letter(QUANTITY_INDEX + 1)
        line_total_col_letter = get_column_letter(LINE_TOTAL_INDEX + 1)
        iptv_ws["N1"] = "Total Price"
        iptv_ws["O1"] = "Total Quantity"
        if last_row >= first_data_row:
            iptv_ws["N2"] = f"=SUM({line_total_col_letter}{first_data_row}:{line_total_col_letter}{last_row})"
            iptv_ws["O2"] = f"=SUM({quantity_col_letter}{first_data_row}:{quantity_col_letter}{last_row})"
        else:
            iptv_ws["N2"] = 0
            iptv_ws["O2"] = 0
        iptv_ws["N2"].number_format = CURRENCY_FORMAT
        iptv_ws["O2"].number_format = "0"
        iptv_ws["P1"] = ""
        iptv_ws["P2"] = ""
        for row_idx in range(first_data_row, last_row + 1):
            price_cell = iptv_ws.cell(row=row_idx, column=PRICE_INDEX + 1)
            price_cell.number_format = CURRENCY_FORMAT
            line_total_cell = iptv_ws.cell(row=row_idx, column=LINE_TOTAL_INDEX + 1)
            line_total_cell.number_format = CURRENCY_FORMAT
        autosize_columns(iptv_ws)
        detail_counts["IPTV"] = len(customer_iptv_rows)
    else:
        detail_counts.setdefault("IPTV", 0)
    iptv_summary_entry = sheet_summary["IPTV"]
    iptv_summary_entry["quantity"] = float(unique_iptv_tenants)
    iptv_summary_entry["monthly"] = float(unique_iptv_tenants) * 5.0

    dashboard_ws = extra_ws.get(DASHBOARD_SHEET_NAME)
    if dashboard_ws is not None:
        dashboard_ws.delete_rows(1, dashboard_ws.max_row)
        dashboard_ws.append(["Item", "Units/Logements", "Monthly Revenue", "Yearly Revenue"])
        total_monthly_all = 0.0
        dashboard_rows = [
            ("Support", "All_Recurring_Support"),
            ("Cameras", "All_Recurring_Cameras"),
            ("Intercom", "All_Recurring_Intercom"),
            ("Garantie Prolong\u00e9e", "All_Recurring_Warranty"),
            ("Ligne IP Proprietaire", LANDLORD_PHONE_SHEET_NAME),
            ("Ligne IP Locataires", "PHONE"),
            ("IPTV", "IPTV"),
            ("Connexion Internet", ALL_ITEMS_SHEET_NAME),
            ("Service Premium", None),
        ]
        for label, sheet_name in dashboard_rows:
            data = sheet_summary.get(sheet_name, {"quantity": 0.0, "monthly": 0.0}) if sheet_name else {"quantity": 0.0, "monthly": 0.0}
            qty = data.get("quantity", 0.0)
            monthly_val = data.get("monthly", 0.0)
            yearly_val = monthly_val * 12.0
            dashboard_ws.append([label, qty, monthly_val, yearly_val])
            total_monthly_all += monthly_val
        dashboard_ws.append([])
        dashboard_ws.append(["TOTAL", "", total_monthly_all, total_monthly_all * 12.0])
        for row in dashboard_ws.iter_rows(min_row=2, max_row=dashboard_ws.max_row, min_col=3, max_col=4):
            for cell in row:
                cell.number_format = CURRENCY_FORMAT
        qty_cells_row = dashboard_ws.max_row - 1
        qty_cell = dashboard_ws.cell(row=qty_cells_row, column=2)
        qty_cell.number_format = "0"
        autosize_columns(dashboard_ws)
        wb.active = wb.sheetnames.index(dashboard_ws.title)

    # Hide all tabs except the dashboard.
    hide_non_dashboard_sheets(wb)

    output_filename = f"RecurringReport-{_reporting_month_key(cutoff_date)}.xlsx"
    output_path = output_base / output_filename

    # Save workbook
    try:
        wb.save(output_path)
        print(f"Updated Excel: {output_path} [sheet: {args.sheet}] with {len(invoices)} rows.", file=sys.stderr)
        if include_details:
            ordered_names = [
                args.details_sheet,
                ALL_ITEMS_SHEET_NAME,
                "All_Recurring_Cameras",
                "All_Recurring_Intercom",
                "All_Recurring_Warranty",
                LANDLORD_PHONE_SHEET_NAME,
                "PHONE",
                "IPTV",
            ]
            summary_bits = [f"{name}={detail_counts.get(name, 0)}" for name in ordered_names if name in detail_counts]
            if summary_bits:
                print(f"Detail rows written: {', '.join(summary_bits)}", file=sys.stderr)
            else:
                print("Detail sheets: no matching line items found.", file=sys.stderr)
    except Exception as e:
        print(f"Failed to save workbook '{output_path}': {e}", file=sys.stderr)
        sys.exit(1)

    # Summary to stderr
    by_status = {}
    for inv in invoices:
        st = (inv.get("status") or "unknown").lower()
        by_status[st] = by_status.get(st, 0) + 1

    now_local = _now_local()
    print(
        f"[{now_local:%Y-%m-%d %H:%M:%S %Z}] Retrieved {len(invoices)} recurring invoices in {elapsed:.2f}s | by_status={by_status}",
        file=sys.stderr,
    )
    return output_path

if __name__ == "__main__":
    main()
