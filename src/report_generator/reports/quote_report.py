# -*- coding: utf-8 -*-
import argparse
import os
import sys
from pathlib import Path
import threading
import time
from datetime import datetime, timedelta
from collections import defaultdict
from difflib import get_close_matches
from concurrent.futures import ThreadPoolExecutor
from threading import Lock, local
import json
from json import JSONDecodeError
import math
import unicodedata

from requests.adapters import HTTPAdapter
import requests
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point
from openpyxl import Workbook, load_workbook

from report_generator.utils import load_env

# ==============================
# Config (Zoho, Google)
# ==============================
_SETTINGS_CACHE = None


def _settings():
    """Load settings from environment (optionally via .env)."""
    global _SETTINGS_CACHE
    if _SETTINGS_CACHE is not None:
        return _SETTINGS_CACHE
    load_env()
    cfg = {
        "client_id": os.getenv("ZOHO_CLIENT_ID"),
        "client_secret": os.getenv("ZOHO_CLIENT_SECRET"),
        "refresh_token": os.getenv("ZOHO_REFRESH_TOKEN"),
        "access_token": os.getenv("ZOHO_ACCESS_TOKEN"),
        "api_key": os.getenv("GOOGLE_MAPS_API_KEY"),
        "custom_view_id": os.getenv("ZOHO_CUSTOM_VIEW_ID", "4143382000171993688"),
    }
    missing = [k for k in ("client_id", "client_secret", "refresh_token", "api_key") if not cfg.get(k)]
    if missing:
        raise RuntimeError(
            f"Missing required secrets: {', '.join(missing)}. "
            "Set them in environment variables or a .env file."
        )
    _SETTINGS_CACHE = cfg
    return _SETTINGS_CACHE


def _request_with_retry(
    session: requests.Session,
    method: str,
    url: str,
    max_attempts: int = 4,
    backoff_base: float = 1.6,
    retry_status: tuple[int, ...] = (429, 500, 502, 503, 504),
    timeout: float | int | None = 45,
    **kwargs,
) -> requests.Response:
    """
    Minimal retry helper with exponential backoff on common transient codes.
    """
    attempt = 0
    while True:
        attempt += 1
        request_kwargs = dict(kwargs)
        if "timeout" not in request_kwargs and timeout is not None:
            request_kwargs["timeout"] = timeout
        try:
            resp = session.request(method, url, **request_kwargs)
        except requests.RequestException as exc:
            if attempt >= max_attempts:
                raise
            sleep_s = min(60.0, backoff_base ** attempt)
            debug_logs.append(["HTTP", f"{method} {url} failed ({exc}); retry in {sleep_s:.1f}s"])
            time.sleep(sleep_s)
            continue

        if resp.status_code not in retry_status:
            return resp

        if attempt >= max_attempts:
            return resp

        sleep_s = min(60.0, backoff_base ** attempt)
        debug_logs.append(["HTTP", f"{method} {url} -> {resp.status_code}; retry in {sleep_s:.1f}s"])
        time.sleep(sleep_s)

# ==============================
# Static mappings
# ==============================
SHEET_STAGE_FILTERS = {
    "Tout Ouvert": None,
    "Tout le mois $PREVIOUS_MONTH": None,
    "Ouvert $PREVIOUS_MONTH": None,
    "Perdu $PREVIOUS_MONTH": None,
    "Accept\u00e9 $PREVIOUS_MONTH": None,
    "Factur\u00e9 $PREVIOUS_MONTH": None,
    "Accept\u00e9 NF $PREVIOUS_MONTH": None,
}


# Regions block: 24..42
region_excel_rows = {
    "Bas-Saint-Laurent": 24,
    "Saguenay-Lac-Saint-Jean": 25,
    "Capitale-Nationale": 26,
    "Mauricie": 27,
    "Estrie": 28,
    "Montreal": 29,
    "Outaouais": 30,
    "Abitibi-Temiscamingue": 31,
    "Cote-Nord": 32,
    "Nord-du-Quebec": 33,
    "Gaspesie-Iles-de-la-Madeleine": 34,
    "Chaudiere-Appalaches": 35,
    "Laval": 36,
    "Lanaudiere": 37,
    "Laurentides": 38,
    "Monteregie": 39,
    "Centre-du-Quebec": 40,
    "Region inconnue": 41,
    "Total general": 42
}

# Unit ranges block:
unit_range_map = {
    "Inconnu / 0 unite": 15,  # new bucket for 0 or missing units
    "1-9": 16,
    "10-20": 17,
    "21-50": 18,
    "51+": 19
}

# Type de devis rows (were 51..60 + total 61) -> now 52..61 + total 62
type_de_devis_map = {
    "Nouvelle Installation": 52,
    "Service Internet": 53,
    "Telephone IP": 54,
    "Television IP": 55,
    "Installation Intercoms": 56,
    "Installation Cameras": 57,
    "No Match": 61
}
total_row = 62
TARGET_PRODUCT_ID = "4143382000131266037"  # legacy target (no longer summed for nouvelle)
# Nouvelle Installation IDs (row 52) to track (explicit rules)
NOUVELLE_QTY_RECUR_ID = "4143382000190536002"      # use actual qty and recurring
NOUVELLE_FIXED_ID = "4143382000115256001"          # force qty=9, recurring=40
NOUVELLE_BASE_ID = "4143382000131266037"           # use actual qty and recurring
NOUVELLE_OTHER_ID = "4143382000183709522"           # use actual qty/recurring
NOUVELLE_INSTALLATION_PRODUCT_IDS = {
    NOUVELLE_QTY_RECUR_ID,
    NOUVELLE_FIXED_ID,
    NOUVELLE_BASE_ID,
    NOUVELLE_OTHER_ID,
}
SERVICE_INTERNET_PRODUCT_IDS = {
    "4143382000189817092",
    "4143382000189817091",
    "4143382000189817090",
    "4143382000189817089",
    "4143382000189817088",
    "4143382000189817087",
    "4143382000189817086",
    "4143382000063863006",
    "4143382000185120043",
    "4143382000185120042",
    "4143382000181253091",
    "4143382000177669561",
    "4143382000175969002",
    "4143382000173779003",
    "4143382000173779002",
    "4143382000173779001",
    "4143382000173029007",
    "4143382000171606004",
    "4143382000170241010",
    "4143382000170241005",
    "4143382000170241004",
    "4143382000170241003",
    "4143382000170241002",
    "4143382000170241001",
    "4143382000169396014",
    "4143382000169396013",
    "4143382000169396012",
    "4143382000169396011",
    "4143382000169396010",
    "4143382000169396009",
    "4143382000169396008",
    "4143382000169396007",
    "4143382000169396006",
    "4143382000169396005",
    "4143382000167851001",
    "4143382000166858001",
    "4143382000165873021",
    "4143382000165873020",
    "4143382000165873019",
    "4143382000165873018",
    "4143382000165873017",
    "4143382000165873016",
    "4143382000165873015",
    "4143382000165873014",
    "4143382000165873013",
    "4143382000165873012",
    "4143382000064138094",
    "4143382000160524017",
    "4143382000137132071",
    "4143382000137132068",
    "4143382000137132066",
    "4143382000137132064",
    "4143382000157639056",
    "4143382000150383165",
    "4143382000153407019",
    "4143382000152611079",
    "4143382000150383166",
    "4143382000151986111",
    "4143382000150010233",
    "4143382000148307061",
    "4143382000147609215",
    "4143382000147609214",
    "4143382000147609213",
    "4143382000147609212",
    "4143382000147203239",
    "4143382000147203238",
    "4143382000145621022",
    "4143382000145423130",
    "4143382000145423129",
    "4143382000145423128",
    "4143382000145423127",
    "4143382000145423126",
    "4143382000145423125",
    "4143382000145024112",
    "4143382000137132073",
    "4143382000137132072",
    "4143382000137132070",
    "4143382000137132069",
    "4143382000137132067",
    "4143382000137132065",
    "4143382000133178057",
    "4143382000133175047",
    "4143382000133175046",
    "4143382000133175045",
    "4143382000133175044",
    "4143382000132352108",
    "4143382000132352107",
    "4143382000132352106",
    "4143382000132352105",
    "4143382000132352104",
    "4143382000132352103",
    "4143382000095370204",
    "4143382000088417152",
    "4143382000088417151",
    "4143382000088416067",
    "4143382000088058024",
    "4143382000087881034",
    "4143382000087349025",
    "4143382000064318508",
    "4143382000063073117",
    "4143382000063073116",
    "4143382000063073115",
    "4143382000058554141",
    "4143382000058554116",
    "4143382000058554115",
    "4143382000058554114",
    "4143382000033310015",
    "4143382000021331017",
    "4143382000014367001",
    "4143382000011418136",
    "4143382000005918064",
}
TELEPHONE_PRODUCT_IDS = {
    "4143382000173779005",
    "4143382000167851002",
    "4143382000058554117",
    "4143382000022552016",
    "4143382000014367005",
    "4143382000008304132",
    "4143382000194315034",
}
TELEVISION_PRODUCT_IDS = {
    "4143382000173779011",
    "4143382000194310059",
}
INTERCOM_PRODUCT_IDS = {
    "4143382000058554139",
    "4143382000058554130",
}
CAMERA_PRODUCT_IDS = {
    "4143382000000399049",
    "4143382000058554128",
}

debug_logs = []

_session_local = local()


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


def safe_json(response: requests.Response, context: str) -> dict:
    try:
        return response.json()
    except JSONDecodeError as exc:
        snippet = response.text[:300]
        raise RuntimeError(
            f"{context} returned a non-JSON response (status {response.status_code}). Body snippet: {snippet!r}"
        ) from exc

def normalize_label(value: str) -> str:
    if value is None:
        return ""
    if not isinstance(value, str):
        value = str(value)
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    replacements = {
        "\u2010": "-",  # hyphen
        "\u2011": "-",  # non-breaking hyphen
        "\u2012": "-",
        "\u2013": "-",  # en dash
        "\u2014": "-",  # em dash
        "\u2015": "-",
        "\u2212": "-",  # minus sign
        "\u00A0": " ",  # non-breaking space
    }
    if any(ch in value for ch in replacements):
        for src, dst in replacements.items():
            value = value.replace(src, dst)
    return value.lower().strip()

def _quote_stage_value(q: dict) -> str:
    """Best-effort extraction of the quote stage from common payload shapes."""
    for source in (q, q.get("raw"), q.get("detail")):
        if not isinstance(source, dict):
            continue
        for key in ("Quote_Stage", "Stage", "quote_stage", "stage"):
            val = source.get(key)
            if val:
                return str(val)
    return ""

def _filter_quotes_by_stage(quotes, allowed_stages):
    """
    Keep only quotes whose normalized stage is in allowed_stages.
    If allowed_stages is falsy, returns the input list unchanged.
    """
    if not allowed_stages:
        return list(quotes)
    allowed_norm = {normalize_label(s) for s in allowed_stages}
    return [q for q in quotes if normalize_label(_quote_stage_value(q)) in allowed_norm]

def _merge_quotes_unique(primary, extra):
    """Merge two quote lists, de-duping by quote id when available."""
    merged = {}
    for q in primary or []:
        merged[q.get("id") or id(q)] = q
    for q in extra or []:
        merged[q.get("id") or id(q)] = q
    return list(merged.values())

UNKNOWN_REGION_DISPLAY = "Region inconnue"
UNKNOWN_REGION_KEY = normalize_label(UNKNOWN_REGION_DISPLAY)

REGION_ROW_BY_KEY = {normalize_label(k): v for k, v in region_excel_rows.items()}
UNIT_ROW_BY_KEY = {normalize_label(k): v for k, v in unit_range_map.items()}
DEVIS_ROW_BY_KEY = {normalize_label(k): v for k, v in type_de_devis_map.items()}

UNIT_ZERO_KEY = normalize_label(next(iter(unit_range_map)))
UNIT_1_9_KEY = normalize_label("1-9")
UNIT_10_20_KEY = normalize_label("10-20")
UNIT_21_50_KEY = normalize_label("21-50")
UNIT_51_PLUS_KEY = normalize_label("51+")
NOUVELLE_INSTALLATION_KEY = normalize_label("Nouvelle Installation")
SERVICE_INTERNET_KEY = normalize_label("Service Internet")
TELEPHONE_IP_KEY = normalize_label("Telephone IP")
TELEVISION_IP_KEY = normalize_label("Television IP")
INTERCOM_KEY = normalize_label("Installation Intercoms")
CAMERA_KEY = normalize_label("Installation Cameras")

TOTAL_REGION_KEY = normalize_label("Total general")
DEVIS_NO_MATCH_KEY = normalize_label("No Match")
DEVIS_MATCH_KEYS = [key for key in DEVIS_ROW_BY_KEY if key != DEVIS_NO_MATCH_KEY]
SHEET_STAGE_FILTERS_NORM = {normalize_label(k): v for k, v in SHEET_STAGE_FILTERS.items()}
SHEET_KEY_TOUT_OUVERT = normalize_label("Tout Ouvert")
SHEET_KEY_TOUT_MOIS = normalize_label("Tout le mois $PREVIOUS_MONTH")
SHEET_KEY_OUVERT_PREV = normalize_label("Ouvert $PREVIOUS_MONTH")
SHEET_KEY_PERDU_PREV = normalize_label("Perdu $PREVIOUS_MONTH")
SHEET_KEY_ACCEPT_PREV = normalize_label("Accept\u00e9 $PREVIOUS_MONTH")
SHEET_KEY_FACTURE_PREV = normalize_label("Factur\u00e9 $PREVIOUS_MONTH")
SHEET_KEY_ACCEPT_NF_PREV = normalize_label("Accept\u00e9 NF $PREVIOUS_MONTH")

# Titles/descriptions used when building sheets in-code (no external template needed)
SHEET_TITLE_MAP = {
    "Tout Ouvert": "Tout Ouvert",
    "Tout le mois $PREVIOUS_MONTH": "Tout le mois $PREVIOUS_MONTH",
    "Ouvert $PREVIOUS_MONTH": "Ouvert $PREVIOUS_MONTH",
    "Perdu $PREVIOUS_MONTH": "Perdu $PREVIOUS_MONTH",
    "Accept\u00e9 $PREVIOUS_MONTH": "Accept\u00e9 $PREVIOUS_MONTH",
    "Factur\u00e9 $PREVIOUS_MONTH": "Factur\u00e9 $PREVIOUS_MONTH",
    "Accept\u00e9 NF $PREVIOUS_MONTH": "Accept\u00e9 NF $PREVIOUS_MONTH",
}

SHEET_DESCRIPTION_MAP = {
    "Tout le mois $PREVIOUS_MONTH": "Tous les nouveaux devis du mois pr\u00e9c\u00e9dent peut importe le statut",
    "Ouvert $PREVIOUS_MONTH": "Tous les devis ouverts du mois pr\u00e9c\u00e9dent",
    "Tout Ouvert": "Tous les devis avec status ouvert depuis le d\u00e9but",
    "Perdu $PREVIOUS_MONTH": "Tous les devis perdu du mois pr\u00e9c\u00e9dant",
    "Accept\u00e9 $PREVIOUS_MONTH": "Devis accept\u00e9 dans le mois pr\u00e9cedant peut importe la date de cr\u00e9ation du devis",
    "Factur\u00e9 $PREVIOUS_MONTH": "Devis Factur\u00e9 dans le mois pr\u00e9c\u00e9dant",
    "Accept\u00e9 NF $PREVIOUS_MONTH": "Devis accept\u00e9 non factur\u00e9 dans le mois pr\u00e9c\u00e9dant",
}

BUILDING_TYPE_ROWS = [
    (4, "Multilogement"),
    (5, "Condonium"),
    (6, "R\u00e9sidence pour personnes \u00e2g\u00e9es"),
    (7, "Commercial"),
    (8, "Industriel"),
    (9, "Institutionnel"),
    (10, "R\u00e9sidence \u00e9tudiante"),
    (11, "Autre"),
]
BUILDING_TYPE_KEYS = {normalize_label(label) for _, label in BUILDING_TYPE_ROWS}
AUTRE_BUILDING_KEY = normalize_label("Autre")

UNIT_DISPLAY_LABELS = {
    normalize_label("Inconnu / 0 unite"): "0 portes",
    normalize_label("1-9"): "< 10 portes",
    normalize_label("10-20"): "10 - 20 portes",
    normalize_label("21-50"): "21 - 50 portes",
    normalize_label("51+"): ">= 51 portes",
}

TYPE_DEVIS_LABELS = {
    "Nouvelle Installation": "Nouvelle Installation",
    "Service Internet": "Service Internet",
    "Telephone IP": "T\u00e9l\u00e9phone IP",
    "Television IP": "T\u00e9l\u00e9vision IP",
    "Installation Intercoms": "Installation Intercoms",
    "Installation Cameras": "Installation Cam\u00e9ras",
    "No Match": "No Match",
}

# ------------------------------
# Line-item helpers (target product)
# ------------------------------
def _extract_line_items(detail: dict):
    """Return list of possible line-item dicts from a Zoho quote detail payload."""
    if not isinstance(detail, dict):
        return []
    for key in (
        "Product_Details",
        "product_details",
        "Line_Items",
        "line_items",
        "Quoted_Items",
        "quoted_items",
        "quote_items",
    ):
        items = detail.get(key)
        if isinstance(items, list):
            return items
    return []


def _line_item_product_id(item: dict):
    """Best-effort extraction of product ID from a line-item dict."""
    if not isinstance(item, dict):
        return None
    for key in ("product", "Product_Name"):
        obj = item.get(key)
        if isinstance(obj, dict):
            pid = obj.get("id")
            if pid:
                return str(pid)
    pid = item.get("product_id") or item.get("Product_Id")
    if pid:
        return str(pid)
    return None


def _line_item_quantity(item: dict) -> float:
    val = None
    for key in ("quantity", "Quantity"):
        if key in item:
            val = item.get(key)
            break
    try:
        return float(val or 0)
    except Exception:
        return 0.0


def _line_item_amount(item: dict) -> float:
    """Return total amount for the line item."""
    for key in (
        "total",
        "Total",
        "net_total",
        "netTotal",
        "total_after_discount",
        "Total_After_Discount",
        "amount",
        "Amount",
    ):
        if key in item:
            try:
                return float(item.get(key) or 0)
            except Exception:
                pass
    qty = _line_item_quantity(item)
    rate = (
        item.get("rate")
        or item.get("Rate")
        or item.get("list_price")
        or item.get("List_Price")
        or item.get("unit_price")
        or item.get("Unit_Price")
    )
    try:
        rate_f = float(rate or 0)
        return qty * rate_f
    except Exception:
        return 0.0


def _line_item_recurring(item: dict) -> float:
    """Extract recurring amount if present."""
    for key in ("Total_Recurring1", "total_recurring1", "total_recurring", "Recurring_Amount", "recurring_amount"):
        if key in item:
            try:
                return float(item.get(key) or 0)
            except Exception:
                pass
    return 0.0


# ==============================
# Helpers (resources and paths)
# ==============================
def resource_path(*relative_parts: str) -> Path:
    """
    Resolve bundled resources both in-dev and in a PyInstaller bundle.
    Tries the module directory, then the repo-level /resources, then _MEIPASS.
    """
    candidates = []
    here = Path(__file__).resolve().parent
    candidates.append(here)
    candidates.append(here.parent.parent.parent / "resources")
    if hasattr(sys, "_MEIPASS"):
        candidates.insert(0, Path(sys._MEIPASS))  # temp dir used by PyInstaller

    for base in candidates:
        # Avoid double "resources/resources" when callers already include "resources"
        parts = list(relative_parts)
        if base.name == "resources" and parts and parts[0] == "resources":
            parts = parts[1:]
        candidate = base.joinpath(*parts)
        if candidate.exists():
            return candidate
    # Fall back to the first candidate even if it doesn't exist; caller will handle errors.
    parts = list(relative_parts)
    if candidates and candidates[0].name == "resources" and parts and parts[0] == "resources":
        parts = parts[1:]
    return candidates[0].joinpath(*parts)


def get_template_path() -> Path:
    """Locate resources/template.xlsx next to the code or bundled resources."""
    fallback = resource_path("resources", "template.xlsx")
    if not fallback.exists():
        raise FileNotFoundError(
            f"Excel template not found. Please place it at: {fallback}"
        )
    return fallback


def _previous_month_label(today=None) -> str:
    today = today or datetime.now().date()
    first_of_month = today.replace(day=1)
    prev_day = first_of_month - timedelta(days=1)
    month_names = {
        1: "Janvier", 2: "Février", 3: "Mars", 4: "Avril",
        5: "Mai", 6: "Juin", 7: "Juillet", 8: "Août",
        9: "Septembre", 10: "Octobre", 11: "Novembre", 12: "Décembre",
    }
    return f"{month_names[prev_day.month]} {prev_day.year}"


def _previous_month_key(today=None) -> str:
    today = today or datetime.now().date()
    first_of_month = today.replace(day=1)
    prev_day = first_of_month - timedelta(days=1)
    return prev_day.strftime("%Y-%m")


def fill_template_placeholders(wb, today=None):
    """
    Replace $PREVIOUS_MONTH / $PREIVOUS_MONTH placeholders in the workbook, including sheet titles.
    Returns the token map used for substitution.
    """
    prev_label = _previous_month_label(today=today)
    tokens = {
        "$PREVIOUS_MONTH": prev_label,
        "$PREIVOUS_MONTH": prev_label,  # template typo
    }

    # Update sheet titles first so downstream matching can use the resolved names.
    for ws in list(wb.worksheets):
        new_title = ws.title
        for token, replacement in tokens.items():
            if token in new_title:
                new_title = new_title.replace(token, replacement)
        if new_title != ws.title:
            ws.title = new_title

    # Update cell contents.
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str):
                    new_val = val
                    for token, replacement in tokens.items():
                        if token in new_val:
                            new_val = new_val.replace(token, replacement)
                    if new_val != val:
                        cell.value = new_val
    return tokens


def _populate_building_types(ws):
    for row, label in BUILDING_TYPE_ROWS:
        ws[f"C{row}"] = label
        ws[f"D{row}"] = 0
        ws[f"F{row}"] = 0
        ws[f"G{row}"] = 0
        ws[f"H{row}"] = f"=IFERROR(F{row}/D{row}, 0)"
        ws[f"I{row}"] = "N/A"
    ws["C12"] = "TOTAL"
    ws["D12"] = "=SUM(D4:E11)"
    ws["F12"] = "=SUM(F2:F11)"
    ws["G12"] = "=SUM(G2:G11)"


def _populate_unit_buckets(ws):
    ws["B14"] = "Immeubles par porte"
    ws["C14"] = "Criteres de portes"
    ws["D14"] = "# immeubles"
    ws["E14"] = "# de portes"
    ws["F14"] = "% portes"
    ws["G14"] = "% immeuble"
    ws["H14"] = "Montant total"
    ws["I14"] = "Montant moyen par immeuble"

    for label, row in sorted(unit_range_map.items(), key=lambda kv: kv[1]):
        display = UNIT_DISPLAY_LABELS.get(normalize_label(label), label)
        ws[f"C{row}"] = display
        ws[f"D{row}"] = 0
        ws[f"E{row}"] = 0
        ws[f"F{row}"] = 0
        ws[f"G{row}"] = 0
        ws[f"H{row}"] = f"=(F{row}*F12)/100"
        ws[f"I{row}"] = f"=IFERROR(H{row}/D{row}, 0)"

    ws["C20"] = "TOTAL"
    ws["D20"] = "=SUM(D15:D19)"
    ws["E20"] = "=SUM(E15:E19)"
    ws["F20"] = "=SUM(F15:F19)"
    ws["G20"] = "=SUM(G15:G19)"
    ws["H20"] = "=SUM(H16:H19)"


def _populate_regions(ws):
    ws["B22"] = "R\u00e9gions"
    ws["D22"] = "# immeubles"
    ws["E22"] = "# de portes"
    ws["G22"] = "%"
    ws["H22"] = "Moyenne de portes par immeuble"
    ws["I22"] = "Median de portes par immeubles"
    ws["C23"] = "Region Administrative Qu\u00e9bec"

    for label, row in sorted(region_excel_rows.items(), key=lambda kv: kv[1]):
        ws[f"C{row}"] = label
        if normalize_label(label) == TOTAL_REGION_KEY:
            continue
        ws[f"D{row}"] = 0
        ws[f"E{row}"] = 0
        ws[f"G{row}"] = 0
        ws[f"H{row}"] = 0
        ws[f"I{row}"] = 0

    total_row_idx = region_excel_rows.get("Total general")
    if total_row_idx:
        ws[f"C{total_row_idx}"] = "TOTAL"
        ws[f"D{total_row_idx}"] = "=SUM(D24:D41)"
        ws[f"E{total_row_idx}"] = "=SUM(E24:E41)"
        ws[f"G{total_row_idx}"] = "=SUM(G24:G41)"

    # Optional rows seen in the legacy template (not used for calculations)
    extras = [
        (43, "Ontario"),
        (44, "Ottawa et banlieu"),
        (45, "Toronto + banlieu"),
        (46, "autres Ontario"),
        (47, "Reste du Canada"),
        (49, "TOTAL"),
    ]
    for row, label in extras:
        ws[f"C{row}"] = label


def _populate_type_de_devis(ws):
    ws["B51"] = "Produits"
    ws["D51"] = "# Devis"
    ws["F51"] = "$"
    ws["G51"] = "%"
    ws["H51"] = "Prix moyen par service"
    ws["I51"] = "Prix median par service"

    for raw_label, row in type_de_devis_map.items():
        ws[f"C{row}"] = TYPE_DEVIS_LABELS.get(raw_label, raw_label)
        ws[f"D{row}"] = 0
        ws[f"F{row}"] = 0
        ws[f"G{row}"] = 0
        ws[f"H{row}"] = 0
        ws[f"I{row}"] = "N/A" if raw_label != "No Match" else 0

    min_row = min(type_de_devis_map.values())
    max_row = max(type_de_devis_map.values())
    ws[f"C{total_row}"] = "TOTAL"
    ws[f"D{total_row}"] = f"=SUM(D{min_row}:D{max_row})"
    ws[f"F{total_row}"] = f"=SUM(F{min_row}:F{max_row})"
    ws[f"G{total_row}"] = f"=SUM(G{min_row}:G{max_row})"
    ws[f"I{total_row}"] = f"=SUM(I{min_row}:I{max_row})"


def _build_quote_sheet(ws, description: str):
    ws["B2"] = description or ""
    ws["J2"] = "Nombre total d'immeuble unique"
    ws["K2"] = 0

    ws["B3"] = "Type d'immeuble"
    ws["D3"] = "# Devis"
    ws["F3"] = "$"
    ws["G3"] = "%"
    ws["H3"] = "Moyenne par devis"
    ws["I3"] = "Median par devis"
    ws["J3"] = "Nombre total de porte unique"
    ws["K3"] = 0
    ws["J4"] = "Nombre total de Devis"
    ws["J6"] = "Tout Ouvert = Sent, Draft, On Hold"
    ws["J7"] = "Perdu = Refused"
    ws["J8"] = "Factur\u00e9 = Factur\u00e9, Pay\u00e9, Install\u00e9"

    _populate_building_types(ws)
    _populate_unit_buckets(ws)
    _populate_regions(ws)
    _populate_type_de_devis(ws)
    ws["K4"] = 0  # matches placeholder cell in the legacy template


def create_quote_workbook() -> Workbook:
    """
    Build the Excel workbook structure programmatically (no external template).
    """
    wb = Workbook()
    # Remove the default sheet created by openpyxl.
    try:
        default = wb.active
        wb.remove(default)
    except Exception:
        pass

    for sheet_label in SHEET_STAGE_FILTERS:
        title = SHEET_TITLE_MAP.get(sheet_label, sheet_label)
        desc = SHEET_DESCRIPTION_MAP.get(sheet_label, sheet_label)
        ws = wb.create_sheet(title=title)
        _build_quote_sheet(ws, desc)

    wb.create_sheet("Debug")
    return wb


def _infer_devis_key(q) -> str:
    devis_raw = (q.get("Type_de_devis") or "").strip()
    devis_norm = normalize_label(devis_raw)
    devis_match = get_close_matches(devis_norm, DEVIS_MATCH_KEYS, n=1, cutoff=0.85)
    if devis_match:
        return devis_match[0]
    if "nouvelle" in devis_norm:
        return NOUVELLE_INSTALLATION_KEY
    return DEVIS_NO_MATCH_KEY


def load_regions_gdf() -> gpd.GeoDataFrame:
    """Load shapefile from resources/regio_s"""
    shp_dir = resource_path("resources", "regio_s")
    shp_path = shp_dir / "regio_s.shp"
    if not shp_path.exists():
        raise FileNotFoundError(
            f"Shapefile not found at {shp_path}\nExpected files in resources/regio_s/"
        )
    return gpd.read_file(shp_path).to_crs("EPSG:4326")

# ------------------------------
# Geocoding cache (persisted JSON under a user-writable cache dir)
# ------------------------------

CACHE_DIR = Path(os.getenv("REPORT_GENERATOR_CACHE_DIR", "") or (Path.home() / ".report_generator"))
GEOCODE_CACHE_PATH = CACHE_DIR / "geocode_cache.json"
_fallback_cache = resource_path("resources", "geocode_cache.json")
_geocode_cache_lock = Lock()
try:
    if GEOCODE_CACHE_PATH.exists():
        with GEOCODE_CACHE_PATH.open("r", encoding="utf-8") as fh:
            _geocode_cache = json.load(fh) or {}
    elif _fallback_cache and _fallback_cache.exists():
        with _fallback_cache.open("r", encoding="utf-8") as fh:
            _geocode_cache = json.load(fh) or {}
    else:
        _geocode_cache = {}
except (FileNotFoundError, json.JSONDecodeError, ValueError):
    _geocode_cache = {}
except Exception as exc:
    debug_logs.append(["Geocode Cache", f"load failed: {exc}"])
    _geocode_cache = {}
_geocode_cache_dirty = False


def _geo_cache_get(key: str):
    if not key:
        return None
    with _geocode_cache_lock:
        cached = _geocode_cache.get(key)
    if not cached:
        return None
    try:
        lat, lon = float(cached[0]), float(cached[1])
        return lat, lon
    except Exception:
        return None


def _geo_cache_set(key: str, lat, lon):
    global _geocode_cache_dirty
    if not key:
        return
    if lat is None or lon is None:
        return
    with _geocode_cache_lock:
        _geocode_cache[key] = [float(lat), float(lon)]
        _geocode_cache_dirty = True


def _geo_cache_save():
    global _geocode_cache_dirty
    if not _geocode_cache_dirty:
        return
    try:
        GEOCODE_CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
        with GEOCODE_CACHE_PATH.open("w", encoding="utf-8") as fh:
            json.dump(_geocode_cache, fh)
        _geocode_cache_dirty = False
    except Exception as exc:
        debug_logs.append(["Geocode Cache", f"save failed: {exc}"])

# ==============================
# Zoho API (keep v8/v2 exactly)
# ==============================
def get_access_token():
    cfg = _settings()
    if cfg.get("access_token"):
        return cfg["access_token"]

    session = get_http_session("zoho")
    r = _request_with_retry(
        session,
        "POST",
        "https://accounts.zoho.com/oauth/v2/token",
        data={
            "refresh_token": cfg["refresh_token"],
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
            "grant_type": "refresh_token",
        },
    )
    r.raise_for_status()
    payload = safe_json(r, "Zoho Accounts token endpoint")
    token = payload.get("access_token")
    if not token:
        raise RuntimeError(f"Token endpoint response missing access_token field: {payload}")
    return token


def fetch_all_quotes_by_cvid(token, cvid):
    url = "https://www.zohoapis.com/crm/v8/Quotes"
    headers = {"Authorization": f"Zoho-oauthtoken {token}"}
    session = get_http_session("zoho")
    out, page = [], 1
    while True:
        params = {"cvid": cvid, "page": page, "per_page": 200}
        r = _request_with_retry(session, "GET", url, headers=headers, params=params, timeout=60)
        r.raise_for_status()
        if r.status_code == 204 or not (r.content or b"").strip():
            break
        payload = safe_json(r, f"Zoho CRM quotes CVID {cvid}")
        data = payload.get("data", []) or []
        if not data:
            break
        out.extend(data)
        if not payload.get("info", {}).get("more_records"):
            break
        page += 1
    return out


    # --- wrappers for your various custom view IDs ---
def fetch_all_quotes_ALL_OPENED(token): return fetch_all_quotes_by_cvid(token, "4143382000180992003")
def fetch_all_quotes_OPEN_Previous_Month(token): return fetch_all_quotes_by_cvid(token, "4143382000197497126")
def fetch_all_quotes_ALL_ACCEPTED_Previous_Month(token): return fetch_all_quotes_by_cvid(token, "4143382000181048143")
def fetch_all_quotes_ACCEPTED_NF(token): return fetch_all_quotes_by_cvid(token, "4143382000197497231")
def fetch_all_quotes_REFUSED_Previous_Month(token): return fetch_all_quotes_by_cvid(token, "4143382000181048190")
def fetch_all_quotes_ALL_Previous_Month(token): return fetch_all_quotes_by_cvid(token, "4143382000171993688")
def fetch_all_quotes_INVOICED(token): return fetch_all_quotes_by_cvid(token, "4143382000188683063")


def fetch_all_subsets(token):
    fetch_map = {
        "all_prev_month": (fetch_all_quotes_ALL_Previous_Month, (token,)),
        "opened": (fetch_all_quotes_ALL_OPENED, (token,)),
        "opened_prev_month": (fetch_all_quotes_OPEN_Previous_Month, (token,)),
        "accepted_prev_month": (fetch_all_quotes_ALL_ACCEPTED_Previous_Month, (token,)),
        "accepted_nf_prev_month": (fetch_all_quotes_ACCEPTED_NF, (token,)),
        "invoiced_prev_month": (fetch_all_quotes_INVOICED, (token,)),
        "refused_prev_month": (fetch_all_quotes_REFUSED_Previous_Month, (token,)),
    }
    results = {}
    with ThreadPoolExecutor(max_workers=len(fetch_map)) as ex:
        futures = {name: ex.submit(func, *args) for name, (func, args) in fetch_map.items()}
        for name, fut in futures.items():
            results[name] = fut.result()
    return results


def fetch_quote_details(token, quote_ids):
    headers = {"Authorization": f"Zoho-oauthtoken {token}"}
    base_url = "https://www.zohoapis.com/crm/v8/Quotes"
    out = {}
    quote_ids = list(dict.fromkeys(quote_ids or []))
    if not quote_ids:
        return out

    def fetch_one(qid):
        session = get_http_session("zoho")
        try:
            r = _request_with_retry(session, "GET", f"{base_url}/{qid}", headers=headers, timeout=30)
            if r.ok:
                payload = safe_json(r, f"Zoho quote detail {qid}")
                out[qid] = payload.get("data", [{}])[0]
        except Exception as e:
            debug_logs.append(["Quote Fetch", f"{qid}: {e}"])

    with ThreadPoolExecutor(max_workers=10) as ex:
        ex.map(fetch_one, quote_ids)
    return out
def fetch_deal_details(token, deal_ids, regions_gdf: gpd.GeoDataFrame):
    headers = {"Authorization": f"Zoho-oauthtoken {token}"}
    base_url = "https://www.zohoapis.com/crm/v2/Deals"
    out = {}
    deal_ids = list(dict.fromkeys(deal_ids or []))
    if not deal_ids:
        return out

    try:
        regions_sindex = regions_gdf.sindex if len(regions_gdf) else None
    except Exception:
        regions_sindex = None
    name_col_candidates = ["RES_NM_REG", "RES_NM", "NAME", "NOM_REG", "RES_NAME"]
    region_name_columns = [c for c in name_col_candidates if c in regions_gdf.columns]
    region_lookup_cache = {}

    def geocode_google(address_or_name: str):
        cache_key = (address_or_name or "").strip()
        cached = _geo_cache_get(cache_key)
        if cached:
            return cached
        if not cache_key:
            return None, None
        url = "https://maps.googleapis.com/maps/api/geocode/json"
        params = {"address": cache_key, "region": "ca", "key": _settings()["api_key"]}
        try:
            session = get_http_session("google")
            r = _request_with_retry(session, "GET", url, params=params, timeout=30)
            if r.status_code == 200:
                payload = safe_json(r, "Google Geocode API")
                if payload.get("results"):
                    loc = payload["results"][0]["geometry"]["location"]
                    lat, lon = loc["lat"], loc["lng"]
                    _geo_cache_set(cache_key, lat, lon)
                    return lat, lon
        except Exception as exc:
            debug_logs.append(["Geocode", f"{cache_key}: {exc}"])
        return None, None

    def find_qc_region(lat, lon):
        if lat is None or lon is None:
            return UNKNOWN_REGION_DISPLAY
        try:
            lat_f = float(lat)
            lon_f = float(lon)
        except Exception:
            return UNKNOWN_REGION_DISPLAY
        key = (round(lat_f, 6), round(lon_f, 6))
        cached = region_lookup_cache.get(key)
        if cached:
            return cached
        point = Point(lon_f, lat_f)
        if regions_sindex is not None:
            try:
                candidate_idx = list(regions_sindex.query(point, predicate="intersects"))
                for idx in candidate_idx:
                    row = regions_gdf.iloc[idx]
                    geom = row.geometry
                    if geom is not None and not geom.is_empty and geom.contains(point):
                        for col in region_name_columns:
                            value = row.get(col)
                            if value and not pd.isna(value):
                                region_lookup_cache[key] = str(value)
                                return region_lookup_cache[key]
                        break
            except Exception as exc:
                debug_logs.append(["RegionLookup", f"sindex fail: {exc}"])
        try:
            pt = gpd.GeoDataFrame(geometry=[point], crs="EPSG:4326")
            match = gpd.sjoin(pt, regions_gdf, how="left", predicate="within")
            for col in region_name_columns:
                if col in match.columns:
                    value = match.iloc[0].get(col)
                    if value and not pd.isna(value):
                        region_lookup_cache[key] = str(value)
                        return region_lookup_cache[key]
        except Exception as exc:
            debug_logs.append(["RegionLookup", f"sjoin fail: {exc}"])
        region_lookup_cache[key] = UNKNOWN_REGION_DISPLAY
        return UNKNOWN_REGION_DISPLAY

    def fetch_one(did):
        try:
            session = get_http_session("zoho")
            r = _request_with_retry(session, "GET", f"{base_url}/{did}", headers=headers, timeout=30)
            if not r.ok:
                return
            payload = safe_json(r, f"Zoho deal detail {did}")
            deal = payload.get("data", [{}])[0]
            addr = (deal.get("Adresse_Poste_Canada") or "").strip()
            lat, lon = deal.get("Latitude"), deal.get("Longitude")
            name = (deal.get("Deal_Name") or "").strip()

            if addr:
                lat, lon = geocode_google(addr)
            elif lat and lon:
                try:
                    lat, lon = float(lat), float(lon)
                except Exception:
                    lat = lon = None
            elif name:
                lat, lon = geocode_google(f"name::{name}")

            region_display = find_qc_region(lat, lon)
            region_key = normalize_label(region_display) or UNKNOWN_REGION_KEY
            if not region_key:
                region_key = UNKNOWN_REGION_KEY
            units = int(deal.get("Nombre_d_unit_de_l_immeuble", 0) or 0)
            out[did] = {"region": region_display, "region_key": region_key, "units": units}
        except Exception as e:
            debug_logs.append(["Deal Fetch", f"{did}: {e}"])

    with ThreadPoolExecutor(max_workers=10) as ex:
        ex.map(fetch_one, deal_ids)
    return out


# ==============================
# Rounding helpers (largest remainder to 0.1%)
# ==============================
def round_percent_tenths(numerators, denom, keys, prefer_key=None):
    """
    Returns dict of key -> percentage (one decimal) such that the values sum to exactly 100.0
    using largest-remainder rounding to tenths. If denom == 0, returns 0.0 for all.
    """
    result = {k: 0.0 for k in keys}
    if denom is None or denom <= 0:
        return result

    raw_tenths = [num / denom * 1000.0 for num in numerators]  # tenths = % * 10
    floors = [int(math.floor(x)) for x in raw_tenths]
    remainder = 1000 - sum(floors)

    # fractional parts with tie-breaking: prefer_key gets tiny boost
    fracs = []
    for i, x in enumerate(raw_tenths):
        frac = x - floors[i]
        if prefer_key is not None and keys[i] == prefer_key:
            frac += 1e-6  # tiny bias to drop remainder here first
        fracs.append((frac, i))

    # sort by largest fractional part, then index stable
    fracs.sort(key=lambda t: (-t[0], t[1]))

    # distribute leftover tenths
    bonus = [0] * len(keys)
    for j in range(max(0, remainder)):
        bonus[fracs[j % len(keys)][1]] += 1

    for i, k in enumerate(keys):
        result[k] = (floors[i] + bonus[i]) / 10.0
    return result

def percent_fmt(cell):
    cell.number_format = '0.0"%"'

CACHE_SUMMARY_ENABLED = str(os.getenv("QUOTE_CACHE_SUMMARY", "1")).lower() not in {"0", "false", "no"}


def _to_number(val) -> float:
    try:
        return float(val or 0)
    except Exception:
        return 0.0


def _fill_summary_cache(ws):
    """
    Compute and write numeric values for totals/ratios that are otherwise Excel formulas.
    This ensures downstream aggregation sees evaluated numbers without opening in Excel.
    """
    existing_j15 = ws["J15"].value
    # If the user/template already has a numeric J15, keep it.
    try:
        if isinstance(existing_j15, (int, float)) and existing_j15 != 0:
            return
        if isinstance(existing_j15, str) and not existing_j15.strip().startswith("="):
            parsed = float(existing_j15.replace(",", "").replace("$", "").strip())
            if parsed != 0:
                return
    except Exception:
        pass

    total_amount = sum(_to_number(ws[f"F{r}"].value) for r in range(2, 12))
    ws["F12"] = total_amount

    h_values = {}
    for row in range(15, 20):
        pct = _to_number(ws[f"F{row}"].value)
        pct_fraction = pct / 100.0 if pct > 1 else pct
        h_val = pct_fraction * total_amount
        h_values[row] = h_val
        ws[f"H{row}"] = h_val

    d20 = sum(_to_number(ws[f"D{r}"].value) for r in range(15, 20))
    e20 = sum(_to_number(ws[f"E{r}"].value) for r in range(15, 20))
    h20 = sum(h_values.get(r, 0.0) for r in range(16, 20))
    ws["D20"] = d20
    ws["E20"] = e20
    ws["H20"] = h20
    ws["F20"] = sum(_to_number(ws[f"F{r}"].value) for r in range(15, 20))
    ws["G20"] = sum(_to_number(ws[f"G{r}"].value) for r in range(15, 20))

    # Only overwrite J15 if it was a formula/blank.
    if isinstance(existing_j15, str) and existing_j15.strip().startswith("="):
        ws["J15"] = round(h20 / e20, 0) if e20 else 0.0
    ws["K15"] = round(e20 / d20, 0) if d20 else 0.0

# ==============================
# Aggregation + writing
# ==============================
def aggregate_metrics(subset, quote_cache, deal_cache):
    type_amounts = defaultdict(float)
    type_counts = defaultdict(int)
    devis_amounts = defaultdict(float)
    devis_counts = defaultdict(int)
    devis_target_quotes = defaultdict(int)  # quotes that contain target product IDs per type
    devis_units = defaultdict(float)
    devis_units_amount = defaultdict(float)
    region_units = defaultdict(int)
    region_counts = defaultdict(int)
    unit_range_counts = defaultdict(int)
    unit_range_sums = defaultdict(int)
    unique_deals, total_units = set(), 0

    for q in subset:
        qid = q.get("id")
        detail = quote_cache.get(qid, {})
        fee = float(detail.get("Total_installation_Fees", 0) or 0.0)

        type_imm = (q.get("Type_d_immeuble") or "Autre").strip() or "Autre"
        type_key = normalize_label(type_imm)
        if type_key not in BUILDING_TYPE_KEYS:
            type_key = AUTRE_BUILDING_KEY
        type_amounts[type_key] += fee
        type_counts[type_key] += 1

        deal = q.get("Deal_Name")
        if isinstance(deal, dict):
            did = deal.get("id")
            if did and did not in unique_deals:
                unique_deals.add(did)
                d = deal_cache.get(did, {})
                region_key = d.get("region_key") or normalize_label(d.get("region"))
                if not region_key or region_key not in REGION_ROW_BY_KEY:
                    region_key = UNKNOWN_REGION_KEY
                units = int(d.get("units", 0) or 0)
                region_units[region_key] += units
                region_counts[region_key] += 1
                total_units += units

                if units <= 0:
                    bucket_key = UNIT_ZERO_KEY
                elif 1 <= units <= 9:
                    bucket_key = UNIT_1_9_KEY
                elif 10 <= units <= 20:
                    bucket_key = UNIT_10_20_KEY
                elif 21 <= units <= 50:
                    bucket_key = UNIT_21_50_KEY
                else:
                    bucket_key = UNIT_51_PLUS_KEY

                unit_range_counts[bucket_key] += 1
                unit_range_sums[bucket_key] += units

        devis_raw = (q.get("Type_de_devis") or "").strip()
        devis_norm = normalize_label(devis_raw)
        devis_match = get_close_matches(devis_norm, DEVIS_MATCH_KEYS, n=1, cutoff=0.85)
        if devis_match:
            final_key = devis_match[0]
        elif "nouvelle" in devis_norm:
            final_key = NOUVELLE_INSTALLATION_KEY
        else:
            final_key = DEVIS_NO_MATCH_KEY
        devis_amounts[final_key] += fee
        devis_counts[final_key] += 1

        # Target product units/amounts
        detail_items = _extract_line_items(detail)
        if not detail_items:
            detail_items = _extract_line_items(q)
        found_target_in_quote = False
        for item in detail_items:
            pid = _line_item_product_id(item)
            if not pid:
                continue
            pid_str = str(pid)

            # Nouvelle Installation logic (row 52): aggregate whenever the item matches, regardless of quote type
            if pid_str in NOUVELLE_INSTALLATION_PRODUCT_IDS:
                found_target_in_quote = True
                if pid_str == NOUVELLE_FIXED_ID:
                    qty = 9.0
                    amt = 40.0
                else:  # base or qty/recurring ids use raw values
                    qty = _line_item_quantity(item)
                    amt = _line_item_recurring(item)
                devis_units[NOUVELLE_INSTALLATION_KEY] += qty
                devis_units_amount[NOUVELLE_INSTALLATION_KEY] += amt
                continue

            if pid_str in SERVICE_INTERNET_PRODUCT_IDS:
                if final_key != SERVICE_INTERNET_KEY:
                    continue
                qty = _line_item_quantity(item)
                amt = _line_item_recurring(item)
            elif pid_str in TELEPHONE_PRODUCT_IDS:
                if final_key != TELEPHONE_IP_KEY:
                    continue
                qty = _line_item_quantity(item)
                amt = _line_item_recurring(item)
            elif pid_str in TELEVISION_PRODUCT_IDS:
                if final_key != TELEVISION_IP_KEY:
                    continue
                qty = _line_item_quantity(item)
                amt = _line_item_recurring(item)
            elif pid_str in INTERCOM_PRODUCT_IDS:
                if final_key != INTERCOM_KEY:
                    continue
                qty = _line_item_quantity(item)
                amt = _line_item_recurring(item)
            elif pid_str in CAMERA_PRODUCT_IDS:
                if final_key != CAMERA_KEY:
                    continue
                qty = _line_item_quantity(item)
                amt = _line_item_recurring(item)
            else:
                continue

            devis_units[final_key] += qty
            devis_units_amount[final_key] += amt
        if found_target_in_quote:
            devis_target_quotes[NOUVELLE_INSTALLATION_KEY] += 1

    return dict(
        type_amounts=type_amounts, type_counts=type_counts,
        devis_amounts=devis_amounts, devis_counts=devis_counts,
        devis_target_quotes=devis_target_quotes,
        devis_units=devis_units, devis_units_amount=devis_units_amount,
        region_units=region_units, region_counts=region_counts,
        unique_deals=unique_deals, total_units=total_units,
        unit_range_counts=unit_range_counts, unit_range_sums=unit_range_sums,
        subset_len=len(subset)
    )

def write_sheet(ws, agg):
    """
    Writes blocks using rounded percentages that sum to exactly 100.0:
      - Header KPIs (K2/K3/K4)
      - Unit ranges (rows per unit_range_map) with %Units/%Sites balanced to 100.0
      - Building type distribution (rows C4..C11) % of quotes = 100.0
      - Regions (rows per region_excel_rows) %Units/%Sites = 100.0
      - Type de devis (rows per type_de_devis_map) + total row; % of quotes = 100.0
    """

    # --- Header KPIs (sites / units / quotes) ---
    ws["K2"] = len(agg["unique_deals"])      # Sites (unique deals)
    ws["K3"] = agg["total_units"]            # Units
    ws["K4"] = agg["subset_len"]             # # of quotes

    total_amount = sum(agg["type_amounts"].values())
    ws["F12"] = total_amount

    # --- Unit ranges block (counts, units, percentages) ---
    unit_labels = list(unit_range_map.keys())
    unit_keys_norm = [normalize_label(label) for label in unit_labels]
    site_counts = [agg["unit_range_counts"].get(key, 0) for key in unit_keys_norm]
    unit_sums = [agg["unit_range_sums"].get(key, 0) for key in unit_keys_norm]
    denom_sites = sum(site_counts)
    denom_units = sum(unit_sums)

    pct_units = round_percent_tenths(unit_sums, denom_units, unit_keys_norm, prefer_key=UNIT_ZERO_KEY)
    pct_sites = round_percent_tenths(site_counts, denom_sites, unit_keys_norm, prefer_key=UNIT_ZERO_KEY)

    h_values = {}
    for label, row in unit_range_map.items():
        key_norm = normalize_label(label)
        cnt = agg["unit_range_counts"].get(key_norm, 0)
        sm = agg["unit_range_sums"].get(key_norm, 0)
        pct_units_val = pct_units.get(key_norm, 0.0)
        ws[f"D{row}"] = cnt
        ws[f"E{row}"] = sm
        ws[f"F{row}"] = pct_units_val
        ws[f"G{row}"] = pct_sites.get(key_norm, 0.0)
        percent_fmt(ws[f"F{row}"])
        percent_fmt(ws[f"G{row}"])
        h_val = (pct_units_val / 100.0) * total_amount if total_amount else 0.0
        ws[f"H{row}"] = h_val
        h_values[row] = h_val

    d20 = sum(site_counts)
    e20 = sum(unit_sums)
    h20 = sum(h_values.get(r, 0.0) for r in range(16, 20))
    ws["D20"] = d20
    ws["E20"] = e20
    ws["H20"] = h20
    ws["F20"] = sum(pct_units.values())
    ws["G20"] = sum(pct_sites.values())
    ws["J15"] = round(h20 / e20, 0) if e20 else 0.0
    ws["K15"] = round(e20 / d20, 0) if d20 else 0.0

    # --- Building type block (by labels already present in col C rows 4..11) ---
    rows_bt, labels_bt, counts_bt, fees_bt = [], [], [], []
    for row in range(4, 12):  # template area for building types
        label = ws[f"C{row}"].value
        if not label:
            continue
        key_norm = normalize_label(label)
        labels_bt.append(label)
        rows_bt.append(row)
        counts_bt.append(agg["type_counts"].get(key_norm, 0))
        fees_bt.append(agg["type_amounts"].get(key_norm, 0.0))

    denom_bt = sum(counts_bt)
    prefer_bt = "Autre" if "Autre" in labels_bt else (labels_bt[0] if labels_bt else None)
    pct_bt = round_percent_tenths(counts_bt, denom_bt, labels_bt, prefer_key=prefer_bt)

    for i, row in enumerate(rows_bt):
        ws[f"D{row}"] = counts_bt[i]
        ws[f"F{row}"] = fees_bt[i]
        ws[f"G{row}"] = pct_bt[labels_bt[i]]
        percent_fmt(ws[f"G{row}"])

    # --- Regions block (sites, units, percentages) ---
    reg_labels = [label for label in region_excel_rows if normalize_label(label) != TOTAL_REGION_KEY]
    reg_keys_norm = [normalize_label(label) for label in reg_labels]
    reg_sites = [agg["region_counts"].get(key, 0) for key in reg_keys_norm]
    reg_units = [agg["region_units"].get(key, 0) for key in reg_keys_norm]
    denom_reg_sites = sum(reg_sites)
    denom_reg_units = sum(reg_units)

    pct_reg_units = round_percent_tenths(reg_units, denom_reg_units, reg_keys_norm, prefer_key=UNKNOWN_REGION_KEY)
    pct_reg_sites = round_percent_tenths(reg_sites, denom_reg_sites, reg_keys_norm, prefer_key=UNKNOWN_REGION_KEY)

    sum_sites_written = 0
    sum_units_written = 0
    for label, key_norm in zip(reg_labels, reg_keys_norm):
        row = region_excel_rows[label]
        sites = agg["region_counts"].get(key_norm, 0)
        units = agg["region_units"].get(key_norm, 0)
        sum_sites_written += sites
        sum_units_written += units
        ws[f"D{row}"] = sites
        ws[f"E{row}"] = units
        ws[f"F{row}"] = pct_reg_units.get(key_norm, 0.0)
        ws[f"G{row}"] = pct_reg_sites.get(key_norm, 0.0)
        percent_fmt(ws[f"F{row}"])
        percent_fmt(ws[f"G{row}"])

    total_region_label = next((label for label in region_excel_rows if normalize_label(label) == TOTAL_REGION_KEY), None)
    if total_region_label:
        rtot = region_excel_rows[total_region_label]
        ws[f"D{rtot}"] = sum_sites_written
        ws[f"E{rtot}"] = sum_units_written
        ws[f"F{rtot}"] = 100.0 if sum_units_written > 0 else 0.0
        ws[f"G{rtot}"] = 100.0 if sum_sites_written > 0 else 0.0
        percent_fmt(ws[f"F{rtot}"])
        percent_fmt(ws[f"G{rtot}"])

    # --- Type de devis (rows 52..61) and Total (row 62) ---
    devis_labels = list(type_de_devis_map.keys())
    devis_keys_norm = [normalize_label(label) for label in devis_labels]
    devis_counts_list = [agg["devis_counts"].get(key, 0) for key in devis_keys_norm]
    devis_amounts_list = [agg["devis_amounts"].get(key, 0.0) for key in devis_keys_norm]
    devis_units_list = [agg.get("devis_units", {}).get(key, 0.0) for key in devis_keys_norm]
    devis_units_amount_list = [agg.get("devis_units_amount", {}).get(key, 0.0) for key in devis_keys_norm]
    denom_devis = sum(devis_counts_list)
    pct_devis = round_percent_tenths(devis_counts_list, denom_devis, devis_keys_norm, prefer_key=DEVIS_NO_MATCH_KEY)
    min_row = min(type_de_devis_map.values())
    max_row = max(type_de_devis_map.values())

    total_devis_count = 0
    total_devis_amount = 0.0
    total_devis_units = 0.0
    total_devis_units_amount = 0.0
    for i, label in enumerate(devis_labels):
        row = type_de_devis_map[label]
        key_norm = devis_keys_norm[i]
        cnt = devis_counts_list[i]
        amount = devis_amounts_list[i]
        units = devis_units_list[i]
        unit_amount = devis_units_amount_list[i]
        total_devis_count += cnt
        total_devis_amount += amount
        total_devis_units += units
        total_devis_units_amount += unit_amount
        ws[f"D{row}"] = cnt
        ws[f"E{row}"] = units
        ws[f"F{row}"] = amount
        ws[f"G{row}"] = pct_devis.get(key_norm, 0.0)
        if row != type_de_devis_map.get("No Match"):
            ws[f"I{row}"] = unit_amount
        percent_fmt(ws[f"G{row}"])

    ws[f"D{total_row}"] = total_devis_count
    ws[f"E{total_row}"] = total_devis_units
    ws[f"F{total_row}"] = total_devis_amount
    ws[f"G{total_row}"] = 100.0 if total_devis_count > 0 else 0.0
    percent_fmt(ws[f"G{total_row}"])
    ws[f"I{total_row}"] = f"=SUM(I{min_row}:I{max_row})"
    ws[f"I{total_row}"].number_format = "$#,##0.00"

    if CACHE_SUMMARY_ENABLED:
        _fill_summary_cache(ws)

def save_report_locally(wb, out):
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    print(f"[+] Report saved: {out}")

# ==============================
# Main
# ==============================
def generate_quote_report(output_dir=None, status_callback=None):
    """Run the quote report workflow and return the output path."""

    def notify(message, progress=None):
        if progress is not None:
            try:
                progress = max(0.0, min(float(progress), 1.0))
            except Exception:
                progress = None
        if status_callback:
            try:
                status_callback(message, progress)
            except Exception:
                pass

    today = datetime.now().date()
    notify("Loading regional data...", 0.05)
    regions_gdf = load_regions_gdf()

    notify("Authenticating with Zoho...", 0.10)
    token = get_access_token()

    notify("Fetching quote subsets from Zoho...", 0.25)
    subsets = fetch_all_subsets(token)
    notify("Quote subsets fetched.", 0.30)
    all_quotes = subsets["all_prev_month"]
    all_quotes_OPENED = subsets["opened"]
    all_quotes_OPENED_PREV = subsets["opened_prev_month"]
    all_quotes_ACCEPTED_PREV = subsets["accepted_prev_month"]
    all_quotes_ACCEPTED_NF_PREV = subsets["accepted_nf_prev_month"]
    all_quotes_INVOICED_PREV = subsets["invoiced_prev_month"]
    all_quotes_REFUSED_PREV = subsets["refused_prev_month"]

    notify("Collecting quote and deal identifiers...", 0.35)
    quote_ids = set()
    deal_ids = set()
    for subset in subsets.values():
        for quote in subset:
            qid = quote.get("id")
            if qid:
                quote_ids.add(qid)
            deal = quote.get("Deal_Name")
            if isinstance(deal, dict):
                did = deal.get("id")
                if did:
                    deal_ids.add(did)

    notify("Identifiers collected.", 0.45)

    quote_cache = {}
    deal_cache = {}
    if quote_ids or deal_ids:
        notify("Fetching detailed quote/deal information...", 0.50)
        with ThreadPoolExecutor(max_workers=2) as ex:
            future_quotes = ex.submit(fetch_quote_details, token, list(quote_ids)) if quote_ids else None
            future_deals = ex.submit(fetch_deal_details, token, list(deal_ids), regions_gdf) if deal_ids else None
            if future_quotes:
                quote_cache = future_quotes.result()
            if future_deals:
                deal_cache = future_deals.result()
        notify("Detailed quote/deal information fetched.", 0.60)
    else:
        notify("No detailed quote/deal information required.", 0.60)

    notify("Loading Excel template...", 0.65)
    template_path = get_template_path()
    wb = load_workbook(template_path)
    tokens = fill_template_placeholders(wb, today=today)
    subset_by_label = {
        "Tout Ouvert": all_quotes_OPENED,
        "Tout le mois $PREVIOUS_MONTH": all_quotes,
        "Ouvert $PREVIOUS_MONTH": all_quotes_OPENED_PREV,
        "Accepté $PREVIOUS_MONTH": all_quotes_ACCEPTED_PREV,
        "Accepté NF $PREVIOUS_MONTH": all_quotes_ACCEPTED_NF_PREV,
        "Facturé $PREVIOUS_MONTH": all_quotes_INVOICED_PREV,
        "Perdu $PREVIOUS_MONTH": all_quotes_REFUSED_PREV,
    }

    sheet_tasks = []
    for sheet_label in SHEET_STAGE_FILTERS.keys():
        sheet_label_resolved = sheet_label
        for token, replacement in tokens.items():
            sheet_label_resolved = sheet_label_resolved.replace(token, replacement)
        sheet_norm = normalize_label(sheet_label_resolved)
        target_sheet = next((name for name in wb.sheetnames if normalize_label(name) == sheet_norm), None)
        if not target_sheet:
            continue
        subset = subset_by_label.get(sheet_label, all_quotes)
        sheet_tasks.append((target_sheet, subset))

    sheet_count = len(sheet_tasks)
    progress_start = 0.68
    progress_end = 0.92
    progress_step = (progress_end - progress_start) / sheet_count if sheet_count else 0

    if not sheet_tasks:
        notify("No matching sheets found in workbook.", progress_end)

    for idx, (target_sheet, subset) in enumerate(sheet_tasks, start=1):
        progress_value = progress_start + progress_step * (idx - 1)
        notify(f"Populating sheet: {target_sheet}", progress_value)
        agg = aggregate_metrics(subset, quote_cache, deal_cache)
        write_sheet(wb[target_sheet], agg)
        notify(f"Finished sheet: {target_sheet}", progress_start + progress_step * idx if sheet_count else progress_end)

    out_dir = Path(output_dir).expanduser() if output_dir else Path.home() / "Documents"
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except Exception:
        out_dir = resource_path()
        out_dir.mkdir(parents=True, exist_ok=True)

    out_path = out_dir / f"Quote_Information_{_previous_month_key(today=today)}.xlsx"

    notify("Saving workbook...", 0.95)
    save_report_locally(wb, out_path)
    _geo_cache_save()

    notify(f"Report saved to {out_path}", 1.0)
    return out_path


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Generate Quote Information report")
    parser.add_argument("-o", "--output", help="Directory where the Excel report will be saved")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    output_dir = Path(args.output).expanduser() if args.output else None

    def cli_status(message, progress=None):
        print(message)

    try:
        result_path = generate_quote_report(output_dir=output_dir, status_callback=cli_status)
        print(f"Report generated: {result_path}")
    except Exception as exc:
        print(f"Error generating report: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
