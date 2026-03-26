"""Zoho WorkDrive upload helper for generated report files."""

from __future__ import annotations

import mimetypes
import os
from pathlib import Path
from typing import Any, Optional

import requests
from requests.adapters import HTTPAdapter

from .config import load_env

_ACCESS_TOKEN_CACHE: Optional[str] = None
_SESSION: Optional[requests.Session] = None


def _get_env(name: str, default: Optional[str] = None) -> Optional[str]:
    load_env()
    value = os.getenv(name)
    if value in (None, ""):
        return default
    return str(value)


def _truthy(name: str, default: bool = False) -> bool:
    raw = _get_env(name)
    if raw is None:
        return default
    return raw.strip().lower() not in {"0", "false", "no", "off", ""}


def _get_session() -> requests.Session:
    global _SESSION
    if _SESSION is None:
        session = requests.Session()
        adapter = HTTPAdapter(pool_connections=4, pool_maxsize=4)
        session.mount("https://", adapter)
        session.mount("http://", adapter)
        _SESSION = session
    return _SESSION


def _accounts_base_url() -> str:
    domain = (_get_env("WORKDRIVE_ACCOUNTS_DOMAIN", "accounts.zoho.com") or "accounts.zoho.com").strip()
    if domain.startswith(("http://", "https://")):
        return domain.rstrip("/")
    return f"https://{domain}".rstrip("/")


def _upload_url() -> str:
    url = (_get_env("WORKDRIVE_UPLOAD_URL", "https://workdrive.zoho.com/api/v1/upload") or "").strip()
    if not url:
        raise RuntimeError("Missing WORKDRIVE_UPLOAD_URL.")
    if url.startswith(("http://", "https://")):
        return url
    return f"https://{url.lstrip('/')}"


def _safe_json(resp: requests.Response) -> Any:
    try:
        return resp.json()
    except ValueError:
        return {}


def workdrive_enabled() -> bool:
    return _truthy("WORKDRIVE_UPLOAD_ENABLED", default=False)


def _folder_id_for(report_type: str) -> str:
    per_report_name = f"WORKDRIVE_FOLDER_ID_{report_type.upper()}"
    folder_id = _get_env(per_report_name) or _get_env("WORKDRIVE_FOLDER_ID")
    if not folder_id:
        raise RuntimeError(
            f"Missing WorkDrive folder id. Set {per_report_name} or WORKDRIVE_FOLDER_ID."
        )
    return str(folder_id)


def _refresh_access_token_if_possible() -> Optional[str]:
    global _ACCESS_TOKEN_CACHE
    refresh_token = _get_env("WORKDRIVE_REFRESH_TOKEN")
    client_id = _get_env("WORKDRIVE_CLIENT_ID")
    client_secret = _get_env("WORKDRIVE_CLIENT_SECRET")
    if not (refresh_token and client_id and client_secret):
        return None

    token_url = f"{_accounts_base_url()}/oauth/v2/token"
    data = {
        "refresh_token": refresh_token,
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "refresh_token",
    }
    resp = _get_session().post(token_url, data=data, timeout=30)
    if resp.status_code != 200:
        raise RuntimeError(f"WorkDrive token refresh failed: HTTP {resp.status_code} - {resp.text}")
    payload = _safe_json(resp)
    access_token = payload.get("access_token") if isinstance(payload, dict) else None
    if not access_token:
        raise RuntimeError(f"WorkDrive token refresh response missing access_token: {payload}")

    os.environ["WORKDRIVE_ACCESS_TOKEN"] = str(access_token)
    _ACCESS_TOKEN_CACHE = str(access_token)
    return _ACCESS_TOKEN_CACHE


def ensure_access_token(force_refresh: bool = False) -> str:
    global _ACCESS_TOKEN_CACHE

    if not force_refresh:
        if _ACCESS_TOKEN_CACHE:
            return _ACCESS_TOKEN_CACHE
        token = _get_env("WORKDRIVE_ACCESS_TOKEN")
        if token:
            _ACCESS_TOKEN_CACHE = str(token)
            return _ACCESS_TOKEN_CACHE

    refreshed = _refresh_access_token_if_possible()
    if refreshed:
        return refreshed

    if not force_refresh:
        token = _get_env("WORKDRIVE_ACCESS_TOKEN")
        if token:
            _ACCESS_TOKEN_CACHE = str(token)
            return _ACCESS_TOKEN_CACHE

    raise RuntimeError(
        "Unable to obtain a WorkDrive access token. Set WORKDRIVE_ACCESS_TOKEN or "
        "configure WORKDRIVE_CLIENT_ID / WORKDRIVE_CLIENT_SECRET / WORKDRIVE_REFRESH_TOKEN."
    )


def upload_file(path: str | Path, report_type: str = "general") -> Any:
    file_path = Path(path).expanduser().resolve()
    if not file_path.exists():
        raise FileNotFoundError(f"Cannot upload missing file: {file_path}")

    token = ensure_access_token()
    folder_id = _folder_id_for(report_type)
    mime_type = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"

    data: dict[str, str] = {"parent_id": folder_id}
    if _truthy("WORKDRIVE_OVERWRITE_EXISTING", default=False):
        data["override-name-exist"] = "true"

    headers = {"Authorization": f"Zoho-oauthtoken {token}"}
    with file_path.open("rb") as handle:
        files = {"content": (file_path.name, handle, mime_type)}
        resp = _get_session().post(_upload_url(), headers=headers, data=data, files=files, timeout=300)

    if resp.status_code == 401:
        token = ensure_access_token(force_refresh=True)
        headers = {"Authorization": f"Zoho-oauthtoken {token}"}
        with file_path.open("rb") as handle:
            files = {"content": (file_path.name, handle, mime_type)}
            resp = _get_session().post(_upload_url(), headers=headers, data=data, files=files, timeout=300)

    if resp.status_code not in (200, 201):
        raise RuntimeError(f"WorkDrive upload failed: HTTP {resp.status_code} - {resp.text}")

    payload = _safe_json(resp)
    if isinstance(payload, dict) and payload.get("errors"):
        raise RuntimeError(f"WorkDrive upload returned errors: {payload}")
    return payload
