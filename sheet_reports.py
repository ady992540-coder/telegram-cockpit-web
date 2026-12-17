"""
================================================================
  ĐỌC BÁO CÁO GOOGLE SHEET — BẢN GỌN CHỈ ĐỌC CHO WEB 24/7
================================================================

Dùng cho dịch vụ web CEO Cockpit trên Render. Không chứa dữ liệu,
không chứa bí mật, không ghi Google Sheet.

- Registry báo cáo: đọc từ file JSON (SHEET_REPORTS_REGISTRY_FILE)
  nếu có; nếu không thì dựng trực tiếp từ trang tổng quan
  'Tong_Quan_Bao_Cao' (biến môi trường TONG_QUAN_SHEET_ID).
- Credentials: GOOGLE_CREDENTIALS_FILE hoặc /etc/secrets/fb_sheet_sa.json
  hoặc biến GOOGLE_CREDENTIALS (JSON).
"""

from __future__ import annotations

import json
import os
import re
import time
from pathlib import Path

from google.oauth2.service_account import Credentials as SACred
from googleapiclient.discovery import build

BASE = Path(__file__).resolve().parent
SCOPES_ALL = ["https://www.googleapis.com/auth/drive",
              "https://www.googleapis.com/auth/spreadsheets"]
CACHE_TTL = int(os.getenv("COCKPIT_CACHE_SECONDS", "300"))
_CACHE_REG = {"at": 0.0, "data": None}


def _duong_dan(env_name: str, mac_dinh: str) -> Path:
    raw = os.getenv(env_name, "").strip()
    if raw:
        return Path(raw)
    return BASE / mac_dinh


def _sa_file() -> Path:
    raw = os.getenv("GOOGLE_CREDENTIALS_FILE", "").strip()
    if raw and Path(raw).is_file():
        return Path(raw)
    mac_dinh = Path("/etc/secrets/fb_sheet_sa.json")
    if mac_dinh.is_file():
        return mac_dinh
    chuoi = (os.getenv("GOOGLE_CREDENTIALS", "")
             or os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "")).strip()
    if chuoi:
        tam = Path("/tmp/fb_sheet_sa.json")
        if not tam.is_file():
            tam.write_text(chuoi, encoding="utf-8")
        return tam
    return BASE / "fb_sheet_sa.json"


def _sa_creds():
    return SACred.from_service_account_file(str(_sa_file()), scopes=SCOPES_ALL)


def _sa_sheets():
    return build("sheets", "v4", credentials=_sa_creds(), cache_discovery=False)


def _load_config() -> dict:
    p = _duong_dan("DRIVE_REPORTS_CONFIG_FILE", "drive_reports_config.json")
    cfg: dict = {}
    if p.is_file():
        try:
            cfg = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            cfg = {}
    if not cfg.get("folder_url"):
        url = os.getenv("DRIVE_REPORTS_FOLDER_URL", "").strip()
        if url:
            cfg["folder_url"] = url
    if not cfg.get("folder_id"):
        fid = os.getenv("DRIVE_REPORTS_FOLDER_ID", "").strip()
        if fid:
            cfg["folder_id"] = fid
    return cfg


def _id_tu_url(url: str) -> str:
    m = re.search(r"/d/([a-zA-Z0-9_-]+)", str(url or ""))
    return m.group(1) if m else ""


def _tach_bang(rows, header_key: str = "STT"):
    h = None
    for i, r in enumerate(rows or []):
        if r and str(r[0]).strip() == header_key:
            h = i
            break
    if h is None:
        return [], []
    headers = [str(x).strip() if x is not None else "" for x in rows[h]]
    data = [[str(v).strip() if v is not None else "" for v in r]
            for r in rows[h + 1:]
            if r and any(str(v).strip() for v in r)]
    return headers, data


def _cot(headers, ten: str):
    for i, h in enumerate(headers):
        if h.strip().lower() == ten.strip().lower():
            return i
    for i, h in enumerate(headers):
        if ten.strip().lower() in h.strip().lower():
            return i
    return None


def _registry_tu_tong_quan() -> dict:
    oid = os.getenv("TONG_QUAN_SHEET_ID", "").strip()
    out = {"reports": {}, "files": {}}
    if not oid:
        return out
    svc = _sa_sheets()

    try:
        rows = svc.spreadsheets().values().get(
            spreadsheetId=oid,
            range="'Báo cáo mới nhất'!A1:Z5000").execute().get("values", [])
        headers, data = _tach_bang(rows)
        i_loai = _cot(headers, "Loại báo cáo")
        i_ten = _cot(headers, "Tên Google Sheet")
        i_cn = _cot(headers, "Cập nhật lúc")
        i_link = _cot(headers, "Link")
        for r in data:
            key = r[i_loai] if i_loai is not None and i_loai < len(r) else ""
            if not key:
                continue
            url = r[i_link] if i_link is not None and i_link < len(r) else ""
            out["reports"][key] = {
                "id": _id_tu_url(url),
                "url": url,
                "name": r[i_ten] if i_ten is not None and i_ten < len(r) else key,
                "updated": r[i_cn] if i_cn is not None and i_cn < len(r) else "",
            }
    except Exception as exc:
        print(f"⚠️ Không đọc được tab Báo cáo mới nhất: {str(exc)[:120]}")

    try:
        rows = svc.spreadsheets().values().get(
            spreadsheetId=oid,
            range="'Lịch sử migrate'!A1:Z5000").execute().get("values", [])
        headers, data = _tach_bang(rows)
        i_file = _cot(headers, "File gốc")
        i_ten = _cot(headers, "Tên Google Sheet")
        i_lu = _cot(headers, "Đã chuyển lúc")
        i_link = _cot(headers, "Link")
        for r in data:
            ten_file = r[i_file] if i_file is not None and i_file < len(r) else ""
            if not ten_file:
                continue
            url = r[i_link] if i_link is not None and i_link < len(r) else ""
            out["files"][ten_file] = {
                "id": _id_tu_url(url),
                "url": url,
                "name": r[i_ten] if i_ten is not None and i_ten < len(r) else ten_file,
                "migrated_at": r[i_lu] if i_lu is not None and i_lu < len(r) else "",
            }
    except Exception as exc:
        print(f"⚠️ Không đọc được tab Lịch sử migrate: {str(exc)[:120]}")

    out["reports"].setdefault("Tong_Quan_Bao_Cao", {
        "id": oid,
        "url": f"https://docs.google.com/spreadsheets/d/{oid}/edit",
        "name": "Tong_Quan_Bao_Cao",
        "updated": "",
    })
    ceo_url = os.getenv("CEO_COCKPIT_SHEET_URL", "").strip()
    if ceo_url:
        out["reports"].setdefault("Ceo_Cockpit", {
            "id": _id_tu_url(ceo_url),
            "url": ceo_url,
            "name": "CEO Cockpit",
            "updated": "",
        })
    return out


def _load_registry() -> dict:
    now = time.time()
    if _CACHE_REG["data"] is not None and now - _CACHE_REG["at"] < CACHE_TTL:
        return _CACHE_REG["data"]
    p = _duong_dan("SHEET_REPORTS_REGISTRY_FILE", "sheet_reports_registry.json")
    data = None
    if p.is_file():
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            data = None
    if not isinstance(data, dict) or not data.get("reports"):
        try:
            data = _registry_tu_tong_quan()
        except Exception as exc:
            print(f"⚠️ Không dựng được registry từ trang tổng quan: {str(exc)[:120]}")
            data = {"reports": {}, "files": {}}
    _CACHE_REG.update({"at": now, "data": data})
    return data


def latest_report(key: str):
    return _load_registry().get("reports", {}).get(key)


def latest_data(key: str, tab: str | None = None):
    """Đọc dữ liệu báo cáo mới nhất. Trả về list rows."""
    entry = latest_report(key)
    if not entry:
        return []
    sid = entry.get("id") or _id_tu_url(entry.get("url", ""))
    if not sid:
        return []
    rng = "A1:ZZ200000" if not tab else f"'{tab}'!A1:ZZ200000"
    try:
        return _sa_sheets().spreadsheets().values().get(
            spreadsheetId=sid, range=rng).execute().get("values", [])
    except Exception as exc:
        print(f"⚠️ Không đọc được Sheet '{key}': {str(exc)[:120]}")
        return []


# Chế độ web chỉ đọc — không ghi Google Sheet.
def publish_data(*_args, **_kwargs):
    raise RuntimeError("Bản web chỉ đọc — không xuất Google Sheet trên Render.")


def share_file(*_args, **_kwargs):
    return None
