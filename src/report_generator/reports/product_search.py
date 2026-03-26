# -*- coding: utf-8 -*-
"""
Quick helper to fetch all Zoho CRM product IDs whose name contains a keyword.
Uses the existing Zoho tokens (same as quote_report.py).
Usage:
    python -m report_generator.reports.product_search --keyword internet
"""

from __future__ import annotations

import argparse
import json
from typing import List, Dict, Any

import requests
import unicodedata

from report_generator.reports.quote_report import _settings, get_access_token


def fetch_products_by_keyword(keyword: str) -> List[Dict[str, Any]]:
    cfg = _settings()
    token = get_access_token()
    base = cfg.get("api_domain") or cfg.get("crm_domain") or "https://www.zohoapis.com"
    base = base.rstrip("/")
    headers = {"Authorization": f"Zoho-oauthtoken {token}"}
    page = 1
    per_page = 200
    out: List[Dict[str, Any]] = []
    seen_ids = set()
    keywords = [kw.strip() for kw in keyword.split(",") if kw.strip()] or [keyword]
    def _norm(text: str) -> str:
        if text is None:
            return ""
        text = unicodedata.normalize("NFKD", text)
        text = "".join(ch for ch in text if not unicodedata.combining(ch))
        return text.lower()
    keywords_norm = [_norm(kw) for kw in keywords]

    # Prefer v2 search (more permissive for criteria) and fall back to v8 if needed.
    def do_fetch(version: str, mode: str, kw: str) -> List[Dict[str, Any]]:
        url = f"{base}/crm/{version}/Products/search"
        page_local = 1
        collected: List[Dict[str, Any]] = []
        while True:
            if mode == "criteria":
                params = {"criteria": f"(Product_Name:contains:{kw})", "page": page_local, "per_page": per_page, "fields": "Product_Name"}
            else:  # word search
                params = {"word": kw, "page": page_local, "per_page": per_page, "fields": "Product_Name"}
            resp = requests.get(url, headers=headers, params=params, timeout=30)
            if resp.status_code == 204:
                break
            resp.raise_for_status()
            payload = resp.json()
            data = payload.get("data", []) or []
            if not data:
                break
            collected.extend(data)
            info = payload.get("info", {}) or {}
            if not info.get("more_records"):
                break
            page_local += 1
        return collected

    last_exc = None
    for kw in keywords:
        for ver, mode in (("v2", "criteria"), ("v2", "word"), ("v8", "criteria"), ("v8", "word")):
            try:
                batch = do_fetch(ver, mode, kw)
                for item in batch:
                    pid = item.get("id")
                    if pid in seen_ids:
                        continue
                    seen_ids.add(pid)
                    out.append(item)
                break  # move to next keyword once one variant succeeds
            except requests.HTTPError as exc:
                last_exc = exc
                if ver == "v8" and mode == "word":
                    # last attempt for this keyword; continue to next keyword
                    continue
                else:
                    continue
    if not out and last_exc:
        raise RuntimeError(f"Zoho Products search failed: {last_exc.response.text}") from last_exc
    # Client-side filter using accent-insensitive substring match
    filtered = []
    for item in out:
        name = item.get("Product_Name") or item.get("product_name") or ""
        name_n = _norm(name)
        if any(kw in name_n for kw in keywords_norm):
            filtered.append(item)
    return filtered


def main(argv=None):
    parser = argparse.ArgumentParser(description="Fetch Zoho Products by keyword and print IDs/names as JSON.")
    parser.add_argument("--keyword", default="intercom", help="Keyword(s) to search in Product_Name (default: intercom; comma-separated for multiples)")
    parser.add_argument("-o", "--output", help="Optional output file; prints to stdout if omitted")
    args = parser.parse_args(argv)

    products = fetch_products_by_keyword(args.keyword)
    summary = [{"id": p.get("id"), "name": p.get("Product_Name") or p.get("product_name")} for p in products]
    data = json.dumps(summary, ensure_ascii=False, indent=2)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as fh:
            fh.write(data)
        print(f"[+] Wrote {len(summary)} products to {args.output}")
    else:
        print(data)


if __name__ == "__main__":
    main()
