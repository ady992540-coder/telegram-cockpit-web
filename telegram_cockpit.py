"""
================================================================
  TELEGRAM COCKPIT — BÁO CÁO ĐỘNG TOÀN BỘ TÀI KHOẢN TELEGRAM
================================================================

CÁCH DÙNG:
    python telegram_cockpit.py              # xuất Google Sheet + tạo HTML
    python telegram_cockpit.py --sheet-only # chỉ xuất Google Sheet
    python telegram_cockpit.py --html-only  # chỉ tạo telegram_cockpit.html

NGUỒN DỮ LIỆU (đọc trực tiếp từ Google Sheet có thẩm quyền):
    - Sheet nguồn "Tegegram Organise": tab Sheet1, Sheet2
    - Bao_Cao_Telegram_Alive / Kết Quả
    - Bao_Cao_Tong_Hop_Session / Tong Hop Session
    - telegram_tin_nhan_24h / Tổng hợp, Tin nhắn, Thông tin
    - Thong_Ke_Anh_Telegram / Tổng quan, Theo mã
    - Danh_Sach_Nhom_Va_Bot_Telegram / Danh Sách Telegram
    - bao_cao_cskh_telegram / Tổng hợp
    - Tệp JSON cục bộ (nếu có): telegram_login_verified.json,
      telegram_session_status.json, account_manual_status.json,
      telegram_sessions.json

NGUYÊN TẮC:
    - Thiếu dữ liệu hiển thị N/A, KHÔNG hiển thị 0.
    - Không ghi tệp .xlsx xuống máy.
    - Không hiển thị đầy đủ api_hash (chỉ hiển thị dạng đã ẩn).
    - Mọi chuỗi tiếng Việt có dấu đầy đủ.
"""

from __future__ import annotations

import argparse
import html as html_lib
import json
import os
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

import sheet_reports as sr

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent
SOURCE_SHEET_ID = os.getenv(
    "TELEGRAM_SOURCE_SHEET_ID", "1z9IcXLdYu5vUOAYuHboOR8NyKuJICYETIutU0UA4-U8")
OUT_HTML = BASE / "telegram_cockpit.html"
REPORT_KEY = "Telegram_Cockpit"
REPORT_NAME = "Telegram Cockpit"


# ================================================================
#  TIỆN ÍCH
# ================================================================
def _e(x) -> str:
    return html_lib.escape(str(x if x is not None else ""), quote=True)


def _s(x) -> str:
    return "" if x is None else str(x).strip()


def _chuan(s) -> str:
    return re.sub(r"\s+", " ", str(s or "").replace("\n", " ")).strip().lower()


def _cot(headers, *mau):
    """Tìm chỉ số cột theo tiêu đề (ưu tiên khớp đúng, rồi mới khớp đầu)."""
    ds = [_chuan(h) for h in (headers or [])]
    for m in mau:
        mc = _chuan(m)
        for i, h in enumerate(ds):
            if h == mc:
                return i
    for m in mau:
        mc = _chuan(m)
        for i, h in enumerate(ds):
            if h.startswith(mc):
                return i
    return None


def _val(row, idx) -> str:
    if idx is None or idx < 0 or row is None or idx >= len(row):
        return ""
    return _s(row[idx])


def _tach_bang(rows, cot_dau=("stt", "no.", "no"), bat_buoc=()):
    """Tìm dòng tiêu đề và trả về (headers, data, header_index)."""
    for i, r in enumerate(rows or []):
        if not r:
            continue
        c0 = _chuan(r[0])
        joined = " ".join(_chuan(x) for x in r)
        if c0 in cot_dau and all(_chuan(k) in joined for k in bat_buoc):
            headers = [_s(x) for x in r]
            data = []
            for rr in rows[i + 1:]:
                if rr and any(_s(x) for x in rr):
                    data.append([_s(x) for x in rr])
            return headers, data, i
    return [], [], -1


def _bang_dau(rows):
    """Dùng dòng đầu tiên làm tiêu đề (cho báo cáo Tin nhắn 24h/Tổng hợp)."""
    if not rows:
        return [], []
    headers = [_s(x) for x in rows[0]]
    data = []
    for rr in rows[1:]:
        if rr and any(_s(x) for x in rr):
            data.append([_s(x) for x in rr])
    return headers, data


def _bang_kv(rows):
    """Đọc bảng 2 cột (Chỉ số / Giá trị), bỏ dòng tiêu đề."""
    out = []
    for i, r in enumerate(rows or []):
        if not r:
            continue
        k = _s(r[0]) if len(r) > 0 else ""
        v = _s(r[1]) if len(r) > 1 else ""
        if not k:
            continue
        if i == 0 and _chuan(k) in ("chỉ số", "hạng mục", "chỉ tiêu"):
            continue
        out.append((k, v))
    return out


def _nguyen(v, mac_dinh=0) -> int:
    s = re.sub(r"\D", "", str(v or ""))
    return int(s) if s else mac_dinh


def _so_vn(n) -> str:
    if n is None:
        return "N/A"
    try:
        return f"{int(n):,}".replace(",", ".")
    except Exception:
        return str(n)


def _pct(a, b):
    if not b:
        return None
    return a / b


def _fmt_pct(x) -> str:
    if x is None:
        return "N/A"
    return f"{x * 100:.1f}".replace(".", ",") + "%"


def _doc_json(name: str, mac_dinh):
    p = BASE / name
    if not p.is_file():
        return mac_dinh
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return mac_dinh


def _doc_sheet(rng: str, sid: str = SOURCE_SHEET_ID):
    try:
        svc = sr._sa_sheets()
        return svc.spreadsheets().values().get(
            spreadsheetId=sid, range=rng).execute().get("values", [])
    except Exception as exc:
        print(f"⚠️ Không đọc được Sheet nguồn ({rng}): {str(exc)[:140]}")
        return []


def _bao_cao(nguon, key: str, tab: str | None = None):
    try:
        rows = sr.latest_data(key, tab)
    except Exception as exc:
        nguon.append({"ten": f"{key} / {tab}", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
        return []
    ten = f"{key} / {tab}" if tab else key
    if not rows:
        nguon.append({"ten": ten, "trang_thai": "Trống",
                      "so_dong": 0, "ghi_chu": "Chưa có dữ liệu hoặc không đọc được"})
    else:
        nguon.append({"ten": ten, "trang_thai": "OK",
                      "so_dong": len(rows), "ghi_chu": "Đã đọc dữ liệu"})
    return rows


def _tach_username(raw: str) -> str:
    raw = _s(raw)
    if not raw:
        return ""
    m = re.search(r"(?:t\.me/|@)([A-Za-z][A-Za-z0-9_]{3,31})", raw)
    if m:
        return "@" + m.group(1)
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{3,31}", raw):
        return "@" + raw
    return ""


def _handle(raw: str) -> str:
    u = _tach_username(raw).lstrip("@").lower()
    return u


def _link_tg(username: str) -> str:
    u = _s(username)
    if u.startswith("@"):
        return "https://t.me/" + u[1:]
    return ""


def _an_hash(h: str) -> str:
    h = _s(h)
    if not h:
        return ""
    if len(h) <= 8:
        return "•" * len(h)
    return f"{h[:4]}…{h[-4:]}"


def _phan_loai_alive(kq: str):
    k = _chuan(kq)
    if not k:
        return "chua_kiem_tra", "Chưa kiểm tra", "xam"
    if "còn sống" in k:
        return "song", "Còn sống", "xanhla"
    if "username" in k:
        return "username_chet", "Username không tồn tại", "vang"
    if "chết" in k or "không tồn tại" in k:
        return "chet", "Đã chết", "do"
    if "không kiểm tra" in k or "chưa" in k:
        return "khong_ro", "Không kiểm tra được", "vang"
    return "khong_ro", kq or "Không rõ", "vang"


def _phan_loai_session(status: str):
    s = _chuan(status)
    if not s:
        return "chua_kiem_tra", "Chưa kiểm tra", "xam"
    if "còn hiệu lực" in s:
        return "hop_le", "Còn hiệu lực", "xanhla"
    if "chưa đăng nhập" in s:
        return "chua_dang_nhap", "Chưa đăng nhập", "vang"
    if "thu hồi" in s:
        return "thu_hoi", "Bị thu hồi", "do"
    if "mất otp" in s or "không thể đăng nhập" in s:
        return "mat_otp", "Mất OTP / không thể đăng nhập", "do"
    if "chưa có session" in s:
        return "chua_co", "Chưa có session", "do"
    if "chưa kiểm tra" in s:
        return "chua_kiem_tra", "Chưa kiểm tra", "xam"
    return "khac", status, "vang"


def _loai_nhom(raw: str) -> str:
    s = _chuan(raw)
    if "kênh" in s or "channel" in s:
        return "Kênh"
    if "nhóm" in s or "group" in s:
        return "Nhóm"
    if "bot" in s:
        return "Bot"
    return raw or "Khác"


def _ngay_tu_chuoi_detail(s: str) -> str:
    m = re.findall(r"(\d{2}/\d{2}/\d{4}(?:\s+\d{2}:\d{2})?)", str(s or ""))
    return m[-1] if m else ""


def _them_doc_nhat(ds, x):
    if x and x not in ds:
        ds.append(x)


# ================================================================
#  DỰNG MÔ HÌNH DỮ LIỆU
# ================================================================
def _nap_tai_khoan(nguon):
    # ---------- 1) Đọc Sheet1 + Sheet2 của Sheet nguồn ----------
    rows1 = _doc_sheet(f"'Sheet1'!A1:ZZ500")
    if rows1:
        nguon.append({"ten": "Sheet nguồn / Sheet1", "trang_thai": "OK",
                      "so_dong": len(rows1), "ghi_chu": SOURCE_SHEET_ID})
    else:
        rows1 = _doc_json("telegram_sheet1_cache.json", [])
        if rows1:
            nguon.append({"ten": "Sheet nguồn / Sheet1", "trang_thai": "OK",
                          "so_dong": len(rows1),
                          "ghi_chu": "Dùng bản cache cục bộ telegram_sheet1_cache.json"})
        else:
            nguon.append({"ten": "Sheet nguồn / Sheet1", "trang_thai": "Lỗi",
                          "so_dong": 0, "ghi_chu": "Không đọc được và không có cache"})

    rows2 = _doc_sheet(f"'Sheet2'!A1:ZZ500")
    if rows2:
        nguon.append({"ten": "Sheet nguồn / Sheet2", "trang_thai": "OK",
                      "so_dong": len(rows2), "ghi_chu": SOURCE_SHEET_ID})
    else:
        nguon.append({"ten": "Sheet nguồn / Sheet2", "trang_thai": "Trống",
                      "so_dong": 0, "ghi_chu": "Không đọc được Sheet2"})

    h1, d1, hdr1 = _tach_bang(rows1, bat_buoc=("phone",))
    if not h1:
        h1 = [_s(x) for x in (rows1[0] if rows1 else [])]
        d1 = [[_s(x) for x in r] for r in rows1[1:]]
        hdr1 = 0
    h2, d2, _ = _tach_bang(rows2, bat_buoc=("phone",))

    # ---------- 2) Đọc báo cáo Session + Alive + Accounts (dự phòng) ----------
    session_rows = _bao_cao(nguon, "Bao_Cao_Tong_Hop_Session",
                            "Tong Hop Session")
    hs, ds, _ = _tach_bang(session_rows, bat_buoc=("telegram id",))
    if hs:
        nguon[-1].update({"so_dong": len(ds), "ghi_chu": "Đã đọc bảng session"})
    sess_by_id = {}
    sess_by_no = {}
    for r in ds:
        sid = re.sub(r"\.0$", "", _val(r, _cot(hs, "Telegram ID")))
        no = _val(r, _cot(hs, "No."))
        item = {
            "username": _s(_val(r, _cot(hs, "Username"))),
            "co_session": _val(r, _cot(hs, "Có session?")),
            "session_status": _val(r, _cot(hs, "Trạng thái session")),
            "login_date": _val(r, _cot(hs, "Ngày đăng nhập")),
            "checked": _val(r, _cot(hs, "Ngày kiểm tra session")),
            "note": _val(r, _cot(hs, "Ghi chú quản lý")),
        }
        if sid:
            sess_by_id[sid] = item
        if no:
            sess_by_no[no] = item

    alive_rows = _bao_cao(nguon, "Bao_Cao_Telegram_Alive", "Kết Quả")
    ha, da, _ = _tach_bang(alive_rows, bat_buoc=("kết quả",))
    if ha:
        nguon[-1].update({"so_dong": len(da), "ghi_chu": "Đã đọc bảng kết quả alive"})
    alive_map = {}
    for r in da:
        tab = _s(_val(r, _cot(ha, "Tab")))
        dong = re.sub(r"\.0$", "", _val(r, _cot(ha, "Dòng")))
        if tab and dong:
            alive_map[(tab, dong)] = {
                "kq": _val(r, _cot(ha, "Kết quả")),
                "detail": _val(r, _cot(ha, "Chi tiết")),
                "target": _val(r, _cot(ha, "Username / Link")),
            }

    acc_rows = _bao_cao(nguon, "Bao_Cao_Telegram_Accounts",
                        "Danh sách tài khoản")
    hacc, dacc = _bang_dau(acc_rows)
    if hacc:
        nguon[-1].update({"so_dong": len(dacc), "ghi_chu": "Đã đọc danh sách API (dự phòng)"})
    acc_by_id = {}
    acc_by_no = {}
    for r in dacc:
        it = {
            "no": _val(r, _cot(hacc, "No.")),
            "phone": _val(r, _cot(hacc, "Số điện thoại")),
            "name": _val(r, _cot(hacc, "Tên")),
            "username": _val(r, _cot(hacc, "Username/Channel")),
            "tg_id": re.sub(r"\.0$", "", _val(r, _cot(hacc, "Telegram ID"))),
            "api_id": _val(r, _cot(hacc, "api_id")),
            "api_hash": _val(r, _cot(hacc, "api_hash")),
            "api_ok": _val(r, _cot(hacc, "API hợp lệ")),
            "has_session": _val(r, _cot(hacc, "Có session")),
            "status": _val(r, _cot(hacc, "Trạng thái")),
            "note": _val(r, _cot(hacc, "Ghi chú")),
        }
        if it["tg_id"]:
            acc_by_id[it["tg_id"]] = it
        if it["no"]:
            acc_by_no[it["no"]] = it

    # ---------- 3) Dữ liệu JSON cục bộ (nếu chạy trên máy) ----------
    login_verified = _doc_json("telegram_login_verified.json", {})
    login_results = _doc_json("telegram_login_results.json", {})
    login_map = login_verified if login_verified else login_results
    session_local = _doc_json("telegram_session_status.json", {})
    manual_map = _doc_json("account_manual_status.json", {})
    main_sessions = _doc_json("telegram_sessions.json", {})
    main_phones = {re.sub(r"\D", "", _s(v.get("phone")))
                   for v in main_sessions.values() if isinstance(v, dict)}

    # ---------- 4) Tin nhắn 24h theo tài khoản ----------
    msg_sum_rows = _bao_cao(nguon, "telegram_tin_nhan_24h", "Tổng hợp")
    hm, dm = _bang_dau(msg_sum_rows)
    if hm:
        nguon[-1].update({"so_dong": len(dm), "ghi_chu": "Đã đọc tổng hợp tin nhắn 24h"})
    msg_by_handle = {}
    msg_summary = []
    for r in dm:
        tk = _val(r, _cot(hm, "Tài khoản"))
        h = _handle(tk)
        item = {
            "tai_khoan": tk,
            "tin_rieng": _nguyen(_val(r, _cot(hm, "Tin riêng"))),
            "tin_nhom": _nguyen(_val(r, _cot(hm, "Tin nhóm"))),
            "bai_kenh": _nguyen(_val(r, _cot(hm, "Bài kênh"))),
            "so_nguoi": _nguyen(_val(r, _cot(hm, "Số người nhắn"))),
            "so_loi": _nguyen(_val(r, _cot(hm, "Số lỗi"))),
        }
        item["tong"] = item["tin_rieng"] + item["tin_nhom"] + item["bai_kenh"]
        msg_summary.append(item)
        if h:
            msg_by_handle[h] = item

    # ---------- 5) Chuẩn hóa chỉ số cột Sheet1 / Sheet2 ----------
    i_no = _cot(h1, "No.")
    i_phone = _cot(h1, "Phone Number")
    i_name = _cot(h1, "Name")
    i_user = _cot(h1, "Username")
    i_tgid = _cot(h1, "Telegram ID")
    i_api_id = _cot(h1, "App api_id")
    i_api_hash = _cot(h1, "App api_hash")
    i_alive1 = _cot(h1, "Kiểm tra Telegram")
    i_login_date1 = _cot(h1, "Ngày đăng nhập kiểm tra")
    i_session_alive1 = _cot(h1, "Session còn hiệu lực")
    i_session_date1 = _cot(h1, "Ngày kiểm tra session")
    i_co_session1 = _cot(h1, "Có session?")
    i_session_status1 = _cot(h1, "Trạng thái session (quản lý)")
    i_note1 = _cot(h1, "Ghi chú quản lý")

    # Sheet2: ghép theo No. hoặc SĐT/ID
    sheet2_by_no = {}
    sheet2_by_id = {}
    sheet2_by_phone = {}
    if h2:
        j_no = _cot(h2, "No.")
        j_phone = _cot(h2, "Phone Number")
        j_channel = _cot(h2, "Channel")
        j_alive = _cot(h2, "Kiểm tra Telegram")
        j_login_date = _cot(h2, "Ngày đăng nhập kiểm tra")
        j_session_date = _cot(h2, "Ngày kiểm tra session")
        j_co_session = _cot(h2, "Có session?")
        j_session_status = _cot(h2, "Trạng thái session (quản lý)")
        j_note = _cot(h2, "Ghi chú quản lý")
        for r in d2:
            it = {
                "no": _val(r, j_no),
                "phone": _val(r, j_phone),
                "channel": _val(r, j_channel),
                "alive": _val(r, j_alive),
                "login_date": _val(r, j_login_date),
                "session_date": _val(r, j_session_date),
                "co_session": _val(r, j_co_session),
                "session_status": _val(r, j_session_status),
                "note": _val(r, j_note),
            }
            if it["no"]:
                sheet2_by_no[it["no"]] = it
            p2 = re.sub(r"\D", "", it["phone"])
            if p2:
                sheet2_by_phone[p2] = it

    # ---------- 6) Tạo danh sách tài khoản ----------
    accounts = []
    for j, r in enumerate(d1):
        excel_row = (hdr1 + 2 + j) if hdr1 >= 0 else (j + 2)
        no = _val(r, i_no) or str(j + 1)
        phone = _val(r, i_phone)
        name = _val(r, i_name)
        username_raw = _val(r, i_user)
        tg_id = re.sub(r"\.0$", "", _val(r, i_tgid))
        api_id = _val(r, i_api_id)
        api_hash = _val(r, i_api_hash)
        alive_sheet1 = _val(r, i_alive1)
        login_date1 = _val(r, i_login_date1)
        session_alive1 = _val(r, i_session_alive1)
        session_date1 = _val(r, i_session_date1)
        co_session1 = _val(r, i_co_session1)
        session_status1 = _val(r, i_session_status1)
        note1 = _val(r, i_note1)

        ac = acc_by_id.get(tg_id) or acc_by_no.get(no) or {}
        if not phone:
            phone = ac.get("phone", "")
        if not name:
            name = ac.get("name", "")
        if not username_raw:
            username_raw = ac.get("username", "")
        if not api_id:
            api_id = ac.get("api_id", "")
        if not api_hash:
            api_hash = ac.get("api_hash", "")
        if not no:
            no = ac.get("no", str(j + 1))

        # Bổ sung từ Sheet2
        s2 = sheet2_by_no.get(no)
        if not s2 and tg_id:
            s2 = sheet2_by_id.get(tg_id)
        if not s2 and phone:
            s2 = sheet2_by_phone.get(re.sub(r"\D", "", phone))
        s2 = s2 or {}
        channel = s2.get("channel", "")
        alive2 = s2.get("alive", "")
        if not login_date1:
            login_date1 = s2.get("login_date", "")
        if not session_date1:
            session_date1 = s2.get("session_date", "")
        if not co_session1:
            co_session1 = s2.get("co_session", "")
        if not session_status1:
            session_status1 = s2.get("session_status", "")
        if not note1:
            note1 = s2.get("note", "")

        rong = not any([phone, name, tg_id, username_raw, api_id, api_hash, channel])

        # Đọc báo cáo Session (ưu tiên hơn cột Sheet)
        ss = sess_by_id.get(tg_id) or sess_by_no.get(no) or {}
        if ss:
            username_raw = username_raw or ss.get("username", "")
            co_session = ss.get("co_session") or co_session1 or ("Không" if not rong else "")
            session_status = ss.get("session_status") or session_status1 or session_alive1
            login_date = ss.get("login_date") or login_date1
            session_checked = ss.get("checked") or session_date1
            session_note = ss.get("note") or note1
        else:
            co_session = co_session1 or ("Không" if not rong else "")
            session_status = session_status1 or session_alive1
            login_date = login_date1
            session_checked = session_date1
            session_note = note1

        # Đọc báo cáo Alive
        al = alive_map.get(("Sheet1", str(excel_row))) or alive_map.get(("Sheet2", str(excel_row)))
        if al and al.get("kq"):
            alive_raw = al.get("kq", "")
            alive_detail = al.get("detail", "")
        else:
            alive_raw = alive_sheet1 or (alive2 if alive2 and "không kiểm tra" not in _chuan(alive2) else "")
            alive_detail = ""
        if rong:
            alive_raw = alive_raw if alive_sheet1 else ""

        # Thông tin đăng nhập kiểm tra
        lg = login_map.get(tg_id) or {}
        login_status = _s(lg.get("status"))
        login_detail = _s(lg.get("detail"))
        login_note = _s(lg.get("verify_note"))
        login_source = _s(lg.get("source"))
        login_checked = _s(lg.get("checked_at")) or login_date
        if not username_raw and lg.get("username"):
            username_raw = "@" + _s(lg.get("username"))

        # Trạng thái session cục bộ (chi tiết)
        sl = session_local.get(tg_id) or {}
        session_detail = _s(sl.get("detail")) or session_note
        if sl.get("checked_at"):
            session_checked = _s(sl.get("checked_at")) or session_checked

        # Ghi đè thủ công
        mn = manual_map.get(tg_id) or {}
        if mn:
            co_session = "Không dùng được"
            session_status = _s(mn.get("status")) or session_status
            session_note = _s(mn.get("note")) or session_note
            session_detail = session_note
            session_checked = _s(mn.get("updated_at")) or session_checked

        username = _tach_username(username_raw)
        if not username and lg.get("username"):
            username = "@" + _s(lg.get("username"))

        api_ok = bool(
            re.fullmatch(r"\d{5,12}", api_id)
            and re.fullmatch(r"[0-9a-fA-F]{32}", api_hash)
        )

        alive_loai, alive_nhan, alive_mau = _phan_loai_alive(alive_raw)
        if rong:
            alive_loai, alive_nhan, alive_mau = _phan_loai_alive("")
        session_loai, session_nhan, session_mau = _phan_loai_session(session_status)
        if rong:
            session_loai, session_nhan, session_mau = _phan_loai_session("")

        if rong:
            api_nhan, api_mau = "Chưa nhập", "xam"
        elif api_ok:
            api_nhan, api_mau = "Hợp lệ", "xanhla"
        elif not api_id and not api_hash:
            api_nhan, api_mau = "Thiếu API", "vang"
        else:
            api_nhan, api_mau = "Không hợp lệ", "do"

        h = _handle(username) or _handle(username_raw) or _handle(channel)
        msg = msg_by_handle.get(h) if h else None
        if not msg and main_phones and re.sub(r"\D", "", phone) in main_phones:
            # Tài khoản chính dùng session manila_xiuche2026
            msg = msg_by_handle.get("manila_xiuche2026")

        acct = {
            "idx": len(accounts),
            "no": no,
            "row": excel_row,
            "phone": phone,
            "name": name,
            "username": username,
            "username_raw": username_raw,
            "link_tg": _link_tg(username),
            "tg_id": tg_id,
            "api_id": api_id,
            "api_hash_an": _an_hash(api_hash),
            "api_ok": api_ok,
            "api_nhan": api_nhan,
            "api_mau": api_mau,
            "alive_raw": alive_raw,
            "alive_loai": alive_loai,
            "alive_nhan": alive_nhan,
            "alive_mau": alive_mau,
            "alive_detail": alive_detail,
            "alive_checked": _ngay_tu_chuoi_detail(alive_detail),
            "co_session": co_session,
            "session_status": session_status,
            "session_loai": session_loai,
            "session_nhan": session_nhan,
            "session_mau": session_mau,
            "session_detail": session_detail,
            "session_checked": session_checked,
            "login_date": login_date,
            "login_status": login_status,
            "login_detail": login_detail,
            "login_note": login_note,
            "login_source": login_source,
            "login_checked": login_checked,
            "channel": channel,
            "messages": msg,
            "session_note": session_note,
            "rong": rong,
            "ac_status": ac.get("status", ""),
        }

        # ---- Đánh giá mức sức khỏe + vấn đề + gợi ý ----
        issues, goiy = [], []
        severe = False
        if rong:
            issues.append("Chưa nhập dữ liệu tài khoản")
            goiy.append("Điền SĐT, tên, Telegram ID, api_id/api_hash vào Sheet1.")
        else:
            if alive_loai == "chet":
                severe = True
                issues.append("Tài khoản đã chết / không tồn tại")
                _them_doc_nhat(goiy, "Ngừng sử dụng tài khoản này và kiểm tra lại nguồn.")
            elif alive_loai == "username_chet":
                issues.append("Username không tồn tại (tài khoản chưa rõ)")
                _them_doc_nhat(goiy, "Cập nhật username mới hoặc đăng nhập kiểm tra tài khoản.")
            elif alive_loai in ("khong_ro", "chua_kiem_tra"):
                issues.append("Chưa kiểm tra được tài khoản còn sống")
                _them_doc_nhat(goiy, "Bổ sung username công khai để kiểm tra hoặc đăng nhập trực tiếp.")

            if session_loai in ("mat_otp", "thu_hoi", "chua_co"):
                severe = True
                issues.append(f"Session: {session_nhan}")
                _them_doc_nhat(goiy, "Cần đăng nhập lại / OTP để tạo session mới.")
            elif session_loai in ("chua_dang_nhap", "chua_kiem_tra", "khac"):
                issues.append(f"Session: {session_nhan}")
                _them_doc_nhat(goiy, "Kiểm tra session và đăng nhập lại nếu cần.")

            if not api_ok:
                if not api_id and not api_hash:
                    issues.append("Thiếu api_id và api_hash")
                    _them_doc_nhat(goiy, "Tạo ứng dụng trên my.telegram.org rồi điền api_id/api_hash.")
                else:
                    issues.append("api_id hoặc api_hash không hợp lệ")
                    _them_doc_nhat(goiy, "Điền api_id (số) và api_hash (32 ký tự hex) cho đúng.")
            if not phone:
                issues.append("Thiếu số điện thoại")
                _them_doc_nhat(goiy, "Bổ sung số điện thoại của tài khoản.")

        if rong:
            suc_ma, suc_nhan, suc_mau = "chua_nhap", "⚪ Chưa nhập dữ liệu", "xam"
        elif severe:
            suc_ma, suc_nhan, suc_mau = "can_xu_ly", "🔴 Cần xử lý", "do"
        elif issues:
            suc_ma, suc_nhan, suc_mau = "can_kiem_tra", "🟡 Cần kiểm tra", "vang"
        else:
            suc_ma, suc_nhan, suc_mau = "on_dinh", "🟢 Ổn định", "xanhla"

        acct.update({
            "suc_khoe_ma": suc_ma,
            "suc_khoe_nhan": suc_nhan,
            "suc_khoe_mau": suc_mau,
            "issues": issues,
            "goiy": goiy,
            "issues_text": "; ".join(issues),
            "goiy_text": "; ".join(goiy) if goiy else "Không cần xử lý.",
        })
        accounts.append(acct)

    return accounts, msg_summary, msg_by_handle


def _nap_tin_nhan_chi_tiet(nguon):
    rows = _bao_cao(nguon, "telegram_tin_nhan_24h", "Tin nhắn")
    h, d = _bang_dau(rows)
    if h:
        nguon[-1].update({"so_dong": len(d), "ghi_chu": "Đã đọc danh sách tin nhắn 24h"})
    out = []
    if not h:
        return out
    i_tk = _cot(h, "Tài khoản")
    i_loai = _cot(h, "Loại")
    i_tg = _cot(h, "Thời gian")
    i_nguoi = _cot(h, "Người gửi")
    i_un = _cot(h, "Username")
    i_id = _cot(h, "ID người gửi")
    i_bot = _cot(h, "Bot")
    i_hoi = _cot(h, "Hội thoại")
    i_media = _cot(h, "Media")
    i_nd = _cot(h, "Nội dung")
    i_link = _cot(h, "Link")
    for r in d:
        nd = _val(r, i_nd)
        if len(nd) > 500:
            nd = nd[:497] + "…"
        out.append({
            "tk": _val(r, i_tk),
            "loai": _val(r, i_loai),
            "tg": _val(r, i_tg),
            "nguoi": _val(r, i_nguoi),
            "un": _val(r, i_un),
            "id": _val(r, i_id),
            "bot": _val(r, i_bot),
            "hoi": _val(r, i_hoi),
            "media": _val(r, i_media),
            "nd": nd,
            "link": _val(r, i_link),
        })
    return out


def _nap_info_24h(nguon):
    rows = _bao_cao(nguon, "telegram_tin_nhan_24h", "Thông tin")
    kv = _bang_kv(rows)
    return {k: v for k, v in kv}


def _nap_nhom_bot(nguon):
    rows = _bao_cao(nguon, "Danh_Sach_Nhom_Va_Bot_Telegram",
                    "Danh Sách Telegram")
    h, d, _ = _tach_bang(rows, bat_buoc=("loại",))
    if h:
        nguon[-1].update({"so_dong": len(d), "ghi_chu": "Đã đọc danh sách kênh/nhóm/bot"})
    i_stt = _cot(h, "STT")
    i_ten = _cot(h, "Tên Kênh/Nhóm/Bot")
    i_id = _cot(h, "ID Telegram")
    i_loai = _cot(h, "Loại")
    i_un = _cot(h, "Username")
    i_vt = _cot(h, "Vai Trò")
    i_url = _cot(h, "Đường Dẫn")
    out = []
    for r in d:
        loai_raw = _val(r, i_loai)
        item = {
            "stt": _val(r, i_stt),
            "ten": _val(r, i_ten),
            "id": _val(r, i_id),
            "loai": _loai_nhom(loai_raw),
            "loai_raw": loai_raw,
            "username": _val(r, i_un),
            "vai_tro": _val(r, i_vt),
            "url": _val(r, i_url),
        }
        out.append(item)
    return out


def _nap_anh(nguon):
    tq_rows = _bao_cao(nguon, "Thong_Ke_Anh_Telegram", "Tổng quan")
    kv = _bang_kv(tq_rows)
    if kv:
        nguon[-1].update({"so_dong": len(kv), "ghi_chu": "Đã đọc chỉ số ảnh Telegram"})
    ma_rows = _bao_cao(nguon, "Thong_Ke_Anh_Telegram", "Theo mã")
    h, d = _bang_dau(ma_rows)
    if h:
        nguon[-1].update({"so_dong": len(d), "ghi_chu": "Đã đọc bảng ảnh theo mã nhân viên"})
    return kv, h, d


def _nap_cskh(nguon):
    rows = _bao_cao(nguon, "bao_cao_cskh_telegram", "Tổng hợp")
    kv = _bang_kv(rows)
    if kv:
        nguon[-1].update({"so_dong": len(kv), "ghi_chu": "Đã đọc tổng hợp CSKH Telegram"})
    return kv


def _lien_ket():
    ds = [
        ("Telegram_Cockpit", "Telegram Cockpit (báo cáo này)"),
        ("Bao_Cao_Telegram_Alive", "Kiểm tra tài khoản còn sống"),
        ("Bao_Cao_Tong_Hop_Session", "Tổng hợp session Telegram"),
        ("Bao_Cao_Telegram_Accounts", "Thống kê tài khoản Telegram"),
        ("telegram_tin_nhan_24h", "Tin nhắn Telegram 24h"),
        ("Thong_Ke_Anh_Telegram", "Thống kê ảnh Telegram"),
        ("Danh_Sach_Nhom_Va_Bot_Telegram", "Danh sách kênh / nhóm / bot"),
        ("bao_cao_cskh_telegram", "Báo cáo CSKH Telegram"),
        ("Bao_Cao_Tin_Nhan_Telegram", "Trích xuất tin nhắn Telegram"),
    ]
    out = []
    for key, ten in ds:
        try:
            e = sr.latest_report(key) or {}
        except Exception:
            e = {}
        url = _s(e.get("url"))
        if key == REPORT_KEY and not url:
            url = os.getenv("TELEGRAM_COCKPIT_SHEET_URL", "").strip()
        if key == "Bao_Cao_Telegram_Alive" and not url:
            pass
        out.append({"key": key, "ten": ten, "url": url,
                    "cap_nhat": _s(e.get("updated"))})
    out.insert(1, {
        "key": "Sheet_Nguon",
        "ten": "Sheet nguồn Tegegram Organise",
        "url": f"https://docs.google.com/spreadsheets/d/{SOURCE_SHEET_ID}/edit",
        "cap_nhat": "",
    })
    return out


def _web_url():
    raw = os.getenv("TELEGRAM_COCKPIT_WEB_URL", "").strip()
    if raw:
        return raw
    cfg = _doc_json("telegram_cockpit_web.json", {})
    if isinstance(cfg, dict):
        return _s(cfg.get("url"))
    return ""


def xay_mo_hinh():
    nguon = []
    accounts, msg_summary, _ = _nap_tai_khoan(nguon)
    messages = _nap_tin_nhan_chi_tiet(nguon)
    info_24h = _nap_info_24h(nguon)
    nhom_bot = _nap_nhom_bot(nguon)
    anh_kv, anh_headers, anh_rows = _nap_anh(nguon)
    cskh_kv = _nap_cskh(nguon)

    # ---------- Thống kê tổng ----------
    tong = len(accounts)
    co_du_lieu = sum(1 for a in accounts if not a["rong"])
    rong = tong - co_du_lieu
    dem_alive = Counter(a["alive_loai"] for a in accounts if not a["rong"])
    dem_session = Counter(a["session_loai"] for a in accounts if not a["rong"])
    dem_suc_khoe = Counter(a["suc_khoe_ma"] for a in accounts)
    song = dem_alive.get("song", 0)
    chet = dem_alive.get("chet", 0)
    username_chet = dem_alive.get("username_chet", 0)
    khong_ro = dem_alive.get("khong_ro", 0) + dem_alive.get("chua_kiem_tra", 0)
    hop_le = dem_session.get("hop_le", 0)
    mat_session = dem_session.get("mat_otp", 0) + dem_session.get("thu_hoi", 0)
    chua_dang_nhap = dem_session.get("chua_dang_nhap", 0) + dem_session.get("chua_kiem_tra", 0)
    chua_co_session = dem_session.get("chua_co", 0)
    api_ok = sum(1 for a in accounts if a["api_ok"])
    so_co_du_lieu_api = co_du_lieu

    tin_tong = sum(x["tong"] for x in msg_summary)
    tin_rieng = sum(x["tin_rieng"] for x in msg_summary)
    tin_nhom = sum(x["tin_nhom"] for x in msg_summary)
    bai_kenh = sum(x["bai_kenh"] for x in msg_summary)
    so_nguoi = sum(x["so_nguoi"] for x in msg_summary)
    so_loi = sum(x["so_loi"] for x in msg_summary)
    so_tk_quet_tin = len(msg_summary)

    loai_nhom = Counter(x["loai"] for x in nhom_bot)
    vai_tro_nhom = Counter(x["vai_tro"] for x in nhom_bot)

    kpi = [
        {
            "khoa": "tong", "ico": "👥", "nhan": "Tổng tài khoản",
            "gia_tri": _so_vn(tong),
            "badge": f"📋 {co_du_lieu} có dữ liệu · {rong} chưa nhập",
            "ghi_chu": f"Nguồn: Sheet1 · {tong} dòng tài khoản",
            "mau": "xanhduong",
        },
        {
            "khoa": "song", "ico": "🟢", "nhan": "Tài khoản còn sống",
            "gia_tri": _fmt_pct(_pct(song, co_du_lieu)),
            "badge": f"🟢 {song}/{co_du_lieu} tài khoản",
            "ghi_chu": f"Chết: {chet} · Username chết: {username_chet} · Chưa rõ: {khong_ro}",
            "mau": "xanhla",
        },
        {
            "khoa": "session", "ico": "🔐", "nhan": "Session hiệu lực",
            "gia_tri": _fmt_pct(_pct(hop_le, co_du_lieu)),
            "badge": f"🟢 {hop_le}/{co_du_lieu} session",
            "ghi_chu": f"Mất OTP / thu hồi: {mat_session} · Chưa đăng nhập: {chua_dang_nhap} · Chưa có: {chua_co_session}",
            "mau": "tim",
        },
        {
            "khoa": "tin", "ico": "💬", "nhan": "Tin nhắn 24h",
            "gia_tri": _so_vn(tin_tong),
            "badge": f"📡 {so_tk_quet_tin} tài khoản đang quét",
            "ghi_chu": f"Riêng {_so_vn(tin_rieng)} · Nhóm {_so_vn(tin_nhom)} · Kênh {_so_vn(bai_kenh)} · Lỗi {so_loi}",
            "mau": "cam",
        },
    ]

    suc_khoe = [
        {"nhan": "Tài khoản còn sống", "ty_le": _pct(song, co_du_lieu),
         "dat": song, "tong": co_du_lieu, "mo_ta": f"{song}/{co_du_lieu} tài khoản có kết quả còn sống"},
        {"nhan": "Session Telegram hiệu lực", "ty_le": _pct(hop_le, co_du_lieu),
         "dat": hop_le, "tong": co_du_lieu, "mo_ta": f"{hop_le}/{co_du_lieu} session còn hiệu lực"},
        {"nhan": "Bộ API hợp lệ (api_id + api_hash)", "ty_le": _pct(api_ok, tong),
         "dat": api_ok, "tong": tong, "mo_ta": f"{api_ok}/{tong} tài khoản có API hợp lệ"},
        {"nhan": "Dữ liệu tài khoản đã nhập", "ty_le": _pct(co_du_lieu, tong),
         "dat": co_du_lieu, "tong": tong, "mo_ta": f"{co_du_lieu}/{tong} dòng có thông tin"},
        {"nhan": "Đã quét tin nhắn 24h", "ty_le": _pct(so_tk_quet_tin, co_du_lieu),
         "dat": so_tk_quet_tin, "tong": co_du_lieu,
         "mo_ta": f"{so_tk_quet_tin}/{co_du_lieu} tài khoản có dữ liệu tin nhắn 24h"},
    ]
    for x in suc_khoe:
        if x["ty_le"] is None:
            x["mau"] = "xam"
        elif x["ty_le"] >= 0.9:
            x["mau"] = "xanhla"
        elif x["ty_le"] >= 0.5:
            x["mau"] = "vang"
        else:
            x["mau"] = "do"

    # Badge sức khỏe chỉ dựa trên 3 chỉ số cốt lõi (sống / session / API)
    cot_loi = suc_khoe[:3]
    if not co_du_lieu:
        badge_sk = {"nhan": "N/A — chưa có dữ liệu", "mau": "xam"}
    elif any((x["ty_le"] or 0) < 0.5 for x in cot_loi):
        badge_sk = {"nhan": "🔴 Rủi ro", "mau": "do"}
    elif any((x["ty_le"] or 0) < 0.9 for x in cot_loi):
        badge_sk = {"nhan": "🟡 Cần chú ý", "mau": "vang"}
    else:
        badge_sk = {"nhan": "🟢 Ổn định", "mau": "xanhla"}

    co_cau = [
        {"nhan": "Ổn định", "gia_tri": dem_suc_khoe.get("on_dinh", 0), "mau": "#22c55e"},
        {"nhan": "Cần kiểm tra", "gia_tri": dem_suc_khoe.get("can_kiem_tra", 0), "mau": "#eab308"},
        {"nhan": "Cần xử lý", "gia_tri": dem_suc_khoe.get("can_xu_ly", 0), "mau": "#ef4444"},
        {"nhan": "Chưa nhập dữ liệu", "gia_tri": dem_suc_khoe.get("chua_nhap", 0), "mau": "#9ca3af"},
    ]

    theo_session = []
    for ma, nhan in [
        ("hop_le", "Còn hiệu lực"), ("chua_dang_nhap", "Chưa đăng nhập"),
        ("mat_otp", "Mất OTP / không thể đăng nhập"), ("thu_hoi", "Bị thu hồi"),
        ("chua_co", "Chưa có session"), ("chua_kiem_tra", "Chưa kiểm tra"),
        ("khac", "Khác"),
    ]:
        n = dem_session.get(ma, 0)
        if ma == "hop_le" or n:
            theo_session.append({"nhan": nhan, "gia_tri": n,
                                 "ty_le": _pct(n, co_du_lieu)})

    # Danh sách ưu tiên xử lý (bỏ dòng chưa nhập dữ liệu)
    thu_tu = {"can_xu_ly": 0, "can_kiem_tra": 1}
    ngoai_le = []
    for a in accounts:
        if a["suc_khoe_ma"] in thu_tu:
            ngoai_le.append({
                "muc_do": a["suc_khoe_nhan"],
                "mau": a["suc_khoe_mau"],
                "doi_tuong": (a["name"] or a["username"] or a["phone"] or a["tg_id"]
                              or f"Dòng {a['no']}"),
                "phu": " · ".join(x for x in [a["username"], a["phone"], a["tg_id"]] if x),
                "van_de": a["issues_text"] or "—",
                "goi_y": a["goiy_text"] or "—",
                "link": a["link_tg"],
                "idx": a["idx"],
            })
    ngoai_le.sort(key=lambda x: (thu_tu.get(
        "can_xu_ly" if "Cần xử lý" in x["muc_do"] else "can_kiem_tra", 9),
        x["doi_tuong"]))

    sheet_url = os.getenv("TELEGRAM_COCKPIT_SHEET_URL", "").strip()
    if not sheet_url:
        try:
            e = sr.latest_report(REPORT_KEY) or {}
            sheet_url = _s(e.get("url"))
        except Exception:
            sheet_url = ""

    return {
        "cap_nhat": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "nguon": nguon,
        "tai_khoan": accounts,
        "kpi": kpi,
        "suc_khoe": suc_khoe,
        "badge_suc_khoe": badge_sk,
        "co_cau": co_cau,
        "theo_session": theo_session,
        "tin_nhan_tong_hop": msg_summary,
        "tin_nhan": messages,
        "tin_nhan_info": info_24h,
        "tin_tong": tin_tong,
        "nhom_bot": nhom_bot,
        "nhom_bot_thong_ke": {
            "tong": len(nhom_bot),
            "theo_loai": dict(loai_nhom),
            "theo_vai_tro": vai_tro_nhom.most_common(8),
        },
        "anh_tong_quan": anh_kv,
        "anh_headers": anh_headers,
        "anh_theo_ma": anh_rows,
        "cskh": cskh_kv,
        "ngoai_le": ngoai_le,
        "lien_ket": _lien_ket(),
        "sheet_url": sheet_url,
        "source_sheet_url": f"https://docs.google.com/spreadsheets/d/{SOURCE_SHEET_ID}/edit",
        "web_url": _web_url(),
        "so_lieu": {
            "tong": tong, "co_du_lieu": co_du_lieu, "rong": rong,
            "song": song, "chet": chet, "username_chet": username_chet,
            "khong_ro": khong_ro, "hop_le": hop_le,
            "mat_session": mat_session, "api_ok": api_ok,
            "tin_tong": tin_tong, "tin_rieng": tin_rieng,
            "tin_nhom": tin_nhom, "bai_kenh": bai_kenh,
            "so_nguoi": so_nguoi, "so_loi": so_loi,
            "so_tk_quet_tin": so_tk_quet_tin,
        },
    }


# ================================================================
#  GIAO DIỆN HTML
# ================================================================
_CSS = r"""
:root{
  --nen:#f4f6fb; --trang:#ffffff; --chu:#111827; --chu-nhat:#6b7280;
  --vien:#e5e7eb; --bong:0 4px 18px rgba(15,23,42,.06);
  --xanhduong:#3b82f6; --xanhla:#22c55e; --tim:#8b5cf6;
  --cam:#f59e0b; --do:#ef4444; --vang:#eab308;
}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{margin:0;background:var(--nen);color:var(--chu);
  font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif;font-size:14px;line-height:1.45}
a{color:#2563eb;text-decoration:none}
a:hover{text-decoration:underline}
.na{padding:18px;color:#6b7280;font-size:13px;text-align:center}

.sidebar{position:fixed;inset:0 auto 0 0;width:240px;background:var(--trang);
  border-right:1px solid var(--vien);overflow-y:auto;padding:16px 12px;z-index:30}
.logo{display:flex;align-items:center;gap:10px;padding:4px 8px 14px}
.logo-ico{width:34px;height:34px;border-radius:10px;display:flex;align-items:center;
  justify-content:center;background:linear-gradient(135deg,#0ea5e9,#6366f1);color:#fff;font-size:17px}
.logo b{display:block;font-size:13.5px}
.logo small{display:block;color:var(--chu-nhat);font-size:10.5px;margin-top:1px}
.nav-title{font-size:10.5px;letter-spacing:.8px;color:#9ca3af;text-transform:uppercase;
  margin:14px 10px 6px;font-weight:600}
.nav-item{display:flex;align-items:center;gap:8px;padding:9px 11px;border-radius:10px;
  color:#374151;font-size:13px;margin-bottom:2px}
.nav-item:hover{background:#f3f4f6;text-decoration:none}
.nav-item.active{background:#eef2f7;color:#111827;font-weight:600}
.nav-badge{margin-left:auto;background:#fee2e2;color:#b91c1c;border-radius:999px;
  font-size:10px;font-weight:700;padding:1px 7px}
.nav-sep{height:1px;background:var(--vien);margin:12px 8px}

.topbar{position:sticky;top:0;z-index:20;display:flex;align-items:center;gap:14px;
  height:56px;margin-left:240px;padding:0 24px;background:rgba(255,255,255,.92);
  backdrop-filter:blur(6px);border-bottom:1px solid var(--vien)}
.tim-kiem{display:flex;align-items:center;gap:8px;flex:0 1 420px;background:#f3f4f6;
  border:1px solid #e5e7eb;border-radius:999px;padding:7px 14px;color:#6b7280;font-size:12.5px}
.tim-kiem input{border:0;background:transparent;outline:none;width:100%;
  font-size:12.5px;color:#111827;font-family:inherit}
.topbar-phai{margin-left:auto;display:flex;align-items:center;gap:12px;color:var(--chu-nhat);font-size:11.5px}
.nut-lam-moi{background:#fff;border:1px solid #d1d5db;border-radius:8px;padding:6px 10px;
  font-size:11.5px;color:#374151;cursor:pointer;font-family:inherit}
.nut-lam-moi:hover{background:#f9fafb}
.avatar{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;
  justify-content:center;background:linear-gradient(135deg,#0ea5e9,#6366f1);color:#fff;
  font-size:10.5px;font-weight:700}

.main{margin-left:240px;padding:20px 24px 40px}
.tieu-de-trang{display:flex;justify-content:space-between;align-items:flex-end;
  gap:14px;flex-wrap:wrap}
.tieu-de-trang h1{margin:0 0 3px;font-size:24px;letter-spacing:-.1px}
.mo-ta{margin:0;font-size:12.5px;color:var(--chu-nhat)}
.nut-dau{display:flex;gap:8px;flex-wrap:wrap}
.nut-chinh{background:#111827;color:#fff;border:0;border-radius:8px;padding:8px 14px;
  font-size:12px;font-weight:600;cursor:pointer;font-family:inherit}
.nut-chinh:hover{background:#000}
.nut-phu{background:#fff;border:1px solid #d1d5db;border-radius:8px;padding:8px 12px;
  font-size:12px;color:#374151;cursor:pointer;font-family:inherit}
.nut-phu:hover{background:#f9fafb}

.thanh-tab{display:flex;gap:3px;flex-wrap:wrap;margin:14px 0 4px}
.tab-link{padding:8px 12px;border-radius:8px;font-size:12.5px;color:#4b5563}
.tab-link:hover{background:#eef2f7;text-decoration:none}
.tab-link.active{background:#e3e8ef;color:#111827;font-weight:600}

.chao{display:flex;justify-content:space-between;align-items:center;gap:18px;
  flex-wrap:wrap;margin:6px 0 4px}
.chao h2{margin:0 0 4px;font-size:20px}
.chao p{margin:0;color:var(--chu-nhat);font-size:12.5px}
.chips{display:flex;gap:8px;flex-wrap:wrap}
.chip{display:inline-flex;align-items:center;gap:6px;background:var(--trang);
  border:1px solid var(--vien);border-radius:999px;padding:6px 12px;
  font-size:11.5px;color:#374151;box-shadow:0 1px 2px rgba(15,23,42,.03)}

.kpi-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px;margin:16px 0 18px}
.kpi-card{border-radius:18px;padding:16px 18px;color:#fff;position:relative;
  overflow:hidden;box-shadow:0 10px 24px rgba(15,23,42,.12);min-height:138px}
.kpi-xanhduong{background:linear-gradient(135deg,#4f7cff 0%,#8b5cf6 100%)}
.kpi-xanhla{background:linear-gradient(135deg,#22c55e 0%,#16a34a 100%)}
.kpi-tim{background:linear-gradient(135deg,#8b5cf6 0%,#a855f7 100%)}
.kpi-cam{background:linear-gradient(135deg,#fb923c 0%,#f59e0b 100%)}
.kpi-dau{display:flex;justify-content:space-between;gap:8px;position:relative}
.kpi-nhan{font-size:12.5px;opacity:.94;display:flex;align-items:center;gap:6px}
.kpi-value{font-size:30px;font-weight:800;letter-spacing:-.5px;margin:8px 0 6px;line-height:1}
.kpi-badge{display:inline-block;background:rgba(255,255,255,.22);padding:3px 8px;
  border-radius:999px;font-size:11px;font-weight:600;white-space:nowrap}
.kpi-chan{font-size:11px;opacity:.9;margin-top:10px}

.luoi-3{display:grid;grid-template-columns:1.1fr 1fr 1fr;gap:16px;margin-bottom:16px}
.luoi-2{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px}
.luoi-so{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:16px}
.the{background:var(--trang);border:1px solid var(--vien);border-radius:16px;
  padding:16px 18px;box-shadow:var(--bong)}
.panel-dau{display:flex;justify-content:space-between;align-items:flex-start;
  gap:10px;margin-bottom:10px}
.panel-dau h3{margin:0;font-size:14.5px;font-weight:700}
.panel-phu{margin:3px 0 0;font-size:11.5px;color:var(--chu-nhat)}
.panel-dau > a{font-size:12px;white-space:nowrap}

.so-card{padding:14px 16px}
.so-nhan{font-size:11px;color:var(--chu-nhat);text-transform:uppercase;letter-spacing:.4px}
.so-gt{font-size:22px;font-weight:800;margin:5px 0 3px}
.so-phu{font-size:11px;color:var(--chu-nhat)}

.barra{height:8px;background:#eef2f7;border-radius:999px;overflow:hidden;flex:1;min-width:50px}
.barra-fill{height:100%;border-radius:999px;background:#3b82f6}
.barra-fill.xanhla{background:#22c55e}
.barra-fill.xanhduong{background:#3b82f6}
.barra-fill.tim{background:#8b5cf6}
.barra-fill.cam{background:#f59e0b}
.barra-fill.vang{background:#eab308}
.barra-fill.do{background:#ef4444}
.barra-fill.xam{background:#9ca3af}

.chip-tt{display:inline-flex;align-items:center;gap:3px;padding:3px 9px;border-radius:999px;
  font-size:11px;font-weight:600;white-space:nowrap}
.chip-tt.xanhla{background:#dcfce7;color:#166534}
.chip-tt.xanhduong{background:#dbeafe;color:#1d4ed8}
.chip-tt.tim{background:#ede9fe;color:#6d28d9}
.chip-tt.vang{background:#fef9c3;color:#854d0e}
.chip-tt.cam{background:#ffedd5;color:#c2410c}
.chip-tt.do{background:#fee2e2;color:#b91c1c}
.chip-tt.xam{background:#f3f4f6;color:#4b5563}

.bang-boc{overflow:auto;max-height:620px}
.bang{width:100%;border-collapse:collapse;font-size:12.5px}
.bang th{text-align:left;font-size:11px;color:var(--chu-nhat);font-weight:600;
  padding:8px 8px;border-bottom:1px solid #e5e7eb;white-space:nowrap;
  position:sticky;top:0;background:#fff;z-index:1}
.bang td{padding:9px 8px;border-bottom:1px solid #f1f5f9;vertical-align:middle}
.bang tbody tr:hover{background:#f9fafb}
.ten-viec{font-weight:600}
.phu{font-size:11px;color:var(--chu-nhat);margin-top:2px}
.tk-row{cursor:pointer}
.tk-row:hover{background:#f0f9ff !important}
.bang-gon td{padding:7px 7px;font-size:12px}
.no-wrap{white-space:nowrap}
.cat-nhau{max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}

.chart-legend{display:flex;gap:14px;align-items:center;flex-wrap:wrap;
  font-size:11.5px;color:var(--chu-nhat);margin-bottom:4px}
.cham{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:5px}

.donut-wrap{display:flex;align-items:center;gap:18px;flex-wrap:wrap}
.donut{width:150px;height:150px;flex:none}
.donut-legend{list-style:none;margin:0;padding:0;font-size:12px;flex:1;min-width:140px}
.donut-legend li{display:flex;align-items:center;gap:8px;margin:7px 0}
.donut-ten{flex:1}
.donut-legend b{font-weight:700}
.donut-legend small{color:var(--chu-nhat);min-width:44px;text-align:right}

.sk-list{display:flex;flex-direction:column;gap:12px}
.sk-row{display:flex;gap:10px;align-items:flex-start}
.sk-ico{font-size:15px;width:20px;text-align:center;flex:none;margin-top:1px}
.sk-giua{flex:1;min-width:0}
.sk-top{display:flex;justify-content:space-between;gap:10px;font-size:12px;margin-bottom:5px}
.sk-top b{font-weight:700}
.sk-giua small{display:block;color:var(--chu-nhat);font-size:10.5px;margin-top:4px}

.hbar-list{display:flex;flex-direction:column;gap:10px}
.hbar-row .hbar-top{display:flex;justify-content:space-between;gap:8px;font-size:12px;margin-bottom:4px}
.hbar-row .hbar-top small{color:var(--chu-nhat)}
.hbar{height:10px;border-radius:999px;background:#eef2f7;overflow:hidden;display:flex}
.hbar span{display:block;height:100%}
.hbar-seg-rieng{background:#6366f1}
.hbar-seg-nhom{background:#22c55e}
.hbar-seg-kenh{background:#f59e0b}
.hbar-legend{display:flex;gap:12px;flex-wrap:wrap;font-size:11px;color:var(--chu-nhat);margin:4px 0 10px}
.hbar-legend i{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:4px}

.uu-tien-list{display:flex;flex-direction:column;gap:8px}
.uu-tien-item{display:flex;gap:10px;align-items:flex-start;padding:10px 12px;border:1px solid #eef2f7;
  border-radius:12px;background:#fafafa;cursor:pointer}
.uu-tien-item:hover{background:#f0f9ff;border-color:#bae6fd}
.uu-tien-item .ut-ico{font-size:16px;flex:none;margin-top:1px}
.uu-tien-item b{font-size:12.5px}
.uu-tien-item small{display:block;color:var(--chu-nhat);font-size:11px;margin-top:2px}

.bo-loc{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
.bo-loc input[type=search],.bo-loc select{padding:7px 10px;border:1px solid #d1d5db;border-radius:8px;
  font-size:12px;font-family:inherit;color:#111827;background:#fff}
.bo-loc input[type=search]{min-width:220px;flex:1 1 220px}
.bo-loc .dem-loc{font-size:11.5px;color:var(--chu-nhat);margin-left:auto}
.nut-nho{background:transparent;border:1px solid #d1d5db;border-radius:8px;
  padding:7px 10px;font-size:12px;color:#374151;cursor:pointer;font-family:inherit}
.nut-nho:hover{background:#f9fafb}

.tieu-de-muc{margin:8px 0 14px}
.tieu-de-muc h2{margin:0 0 4px;font-size:19px}
.tieu-de-muc p{margin:0;color:var(--chu-nhat);font-size:12.5px}
.khoi-cach{margin-bottom:16px}
.tab-panel{display:none}
.tab-panel.active{display:block}

.modal-nen{position:fixed;inset:0;background:rgba(15,23,42,.45);z-index:100;
  display:none;align-items:flex-start;justify-content:center;padding:40px 16px;overflow-y:auto}
.modal-nen.mo{display:flex}
.modal-hop{background:#fff;border-radius:18px;max-width:820px;width:100%;
  box-shadow:0 24px 60px rgba(15,23,42,.25);padding:20px 22px}
.modal-dau{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;margin-bottom:12px}
.modal-dau h3{margin:0 0 4px;font-size:18px}
.modal-dau p{margin:0;color:var(--chu-nhat);font-size:12px}
.modal-dong{background:#f3f4f6;border:0;border-radius:8px;width:32px;height:32px;
  font-size:16px;cursor:pointer;color:#374151}
.modal-luoi{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}
.modal-o{background:#f8fafc;border:1px solid #eef2f7;border-radius:10px;padding:10px 12px}
.modal-o small{display:block;color:var(--chu-nhat);font-size:10.5px;text-transform:uppercase;
  letter-spacing:.3px;margin-bottom:3px}
.modal-o b,.modal-o span{font-size:12.5px;word-break:break-word}
.modal-rong{grid-column:1 / -1}
.modal-muc{margin-top:14px}
.modal-muc h4{margin:0 0 6px;font-size:13px}
.modal-muc ul{margin:0;padding-left:18px;font-size:12.5px}
.modal-muc li{margin:3px 0}

.chan-trang{margin-top:24px;border-top:1px solid var(--vien);padding-top:12px;
  display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap;
  font-size:11.5px;color:var(--chu-nhat)}

@media (max-width:1200px){
  .luoi-3{grid-template-columns:1fr 1fr}
  .luoi-3 > .the:first-child{grid-column:1 / -1}
}
@media (max-width:900px){
  .sidebar{display:none}
  .main{margin-left:0;padding:16px 14px 32px}
  .topbar{margin-left:0;padding:0 14px}
  .kpi-grid{grid-template-columns:repeat(2,minmax(0,1fr))}
  .luoi-3,.luoi-2{grid-template-columns:1fr}
  .luoi-3 > .the:first-child{grid-column:auto}
  .modal-luoi{grid-template-columns:1fr}
}
@media (max-width:560px){
  .kpi-grid{grid-template-columns:1fr}
  .tim-kiem{display:none}
  .topbar-phai .cap-nhat-txt{display:none}
}
@media print{
  .sidebar,.topbar,.thanh-tab,.bo-loc,.nut-phu,.nut-chinh,.nut-lam-moi{display:none}
  .main{margin:0;padding:0}
  .tab-panel{display:block !important}
  .bang-boc{max-height:none;overflow:visible}
}
"""

_JS = r"""
const DU_LIEU = __DU_LIEU__;
const ESC_MAP = {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"};
function esc(s){return String(s === null || s === undefined ? "" : s).replace(/[&<>"']/g, function(c){return ESC_MAP[c];});}
function fmtSo(n){ if(n===null || n===undefined || isNaN(n)) return "N/A"; return Number(n).toLocaleString("vi-VN"); }

/* ---------- Chuyển tab ---------- */
function moTab(id, ev){
  if(ev) ev.preventDefault();
  document.querySelectorAll(".tab-panel").forEach(function(p){ p.classList.toggle("active", p.id === id); });
  document.querySelectorAll("[data-tab]").forEach(function(a){ a.classList.toggle("active", a.getAttribute("data-tab") === id); });
  window.scrollTo({top:0, behavior:"smooth"});
  return false;
}

/* ---------- Bộ lọc bảng tài khoản ---------- */
function locTaiKhoan(){
  const q = (document.getElementById("locTkSearch") || {}).value || "";
  const sk = (document.getElementById("locSucKhoe") || {}).value || "";
  const ss = (document.getElementById("locSession") || {}).value || "";
  const al = (document.getElementById("locAlive") || {}).value || "";
  const api = (document.getElementById("locApi") || {}).value || "";
  const tin = (document.getElementById("locTin") || {}).value || "";
  const qq = q.toLowerCase().trim();
  let dem = 0;
  document.querySelectorAll("tr.tk-row").forEach(function(tr){
    let ok = true;
    if (qq && (tr.getAttribute("data-tim") || "").indexOf(qq) < 0) ok = false;
    if (sk && tr.getAttribute("data-suc-khoe") !== sk) ok = false;
    if (ss && tr.getAttribute("data-session") !== ss) ok = false;
    if (al && tr.getAttribute("data-alive") !== al) ok = false;
    if (api && tr.getAttribute("data-api") !== api) ok = false;
    if (tin && tr.getAttribute("data-co-tin") !== tin) ok = false;
    tr.style.display = ok ? "" : "none";
    if (ok) dem++;
  });
  const o = document.getElementById("demTk");
  if (o) o.textContent = "Hiển thị " + dem + " / " + (DU_LIEU.taiKhoan || []).length + " tài khoản";
}
function xoaLocTk(){
  ["locTkSearch","locSucKhoe","locSession","locAlive","locApi","locTin"].forEach(function(id){
    const el = document.getElementById(id); if(el) el.value = "";
  });
  locTaiKhoan();
}

/* ---------- Modal chi tiết tài khoản ---------- */
function moChiTiet(i){
  const a = (DU_LIEU.taiKhoan || [])[i];
  if(!a) return;
  const msg = a.messages ? (
    "<div class='modal-o modal-rong'><small>Tin nhắn 24h</small><b>" +
    fmtSo(a.messages.tong) + " tin</b> · " +
    fmtSo(a.messages.tin_rieng) + " riêng · " +
    fmtSo(a.messages.tin_nhom) + " nhóm · " +
    fmtSo(a.messages.bai_kenh) + " kênh · " +
    fmtSo(a.messages.so_nguoi) + " người nhắn · " +
    fmtSo(a.messages.so_loi) + " lỗi</div>"
  ) : "<div class='modal-o modal-rong'><small>Tin nhắn 24h</small><span>N/A — tài khoản chưa có dữ liệu quét tin nhắn 24h</span></div>";
  const linkUser = a.link_tg ? "<a href='" + esc(a.link_tg) + "' target='_blank' rel='noopener'>@" + esc(a.username.replace(/^@/, "")) + "</a>" : (esc(a.username) || "N/A");
  const issues = (a.issues || []).length ? "<ul>" + a.issues.map(function(x){return "<li>" + esc(x) + "</li>";}).join("") + "</ul>" : "<p class='panel-phu'>Không có vấn đề.</p>";
  const goiy = (a.goiy || []).length ? "<ul>" + a.goiy.map(function(x){return "<li>" + esc(x) + "</li>";}).join("") + "</ul>" : "<p class='panel-phu'>Không cần xử lý.</p>";
  const html =
    "<div class='modal-dau'><div><h3>" + esc(a.name || a.username || a.phone || ("Dòng " + a.no)) + "</h3>" +
    "<p>Dòng " + esc(a.no) + " trên Sheet1 · Telegram ID " + esc(a.tg_id || "N/A") + "</p></div>" +
    "<button class='modal-dong' onclick='dongChiTiet()' aria-label='Đóng'>✕</button></div>" +
    "<div class='modal-luoi'>" +
    "<div class='modal-o'><small>Tên hiển thị</small><b>" + esc(a.name || "N/A") + "</b></div>" +
    "<div class='modal-o'><small>Username / Link</small><b>" + linkUser + "</b></div>" +
    "<div class='modal-o'><small>Số điện thoại</small><b>" + esc(a.phone || "N/A") + "</b></div>" +
    "<div class='modal-o'><small>Telegram ID</small><b>" + esc(a.tg_id || "N/A") + "</b></div>" +
    "<div class='modal-o'><small>Mức sức khỏe</small><span class='chip-tt " + esc(a.suc_khoe_mau) + "'>" + esc(a.suc_khoe_nhan) + "</span></div>" +
    "<div class='modal-o'><small>Trạng thái API</small><span class='chip-tt " + esc(a.api_mau) + "'>" + esc(a.api_nhan) + "</span> · api_id " + esc(a.api_id || "N/A") + " · hash " + esc(a.api_hash_an || "N/A") + "</div>" +
    "<div class='modal-o'><small>Còn sống</small><span class='chip-tt " + esc(a.alive_mau) + "'>" + esc(a.alive_nhan) + "</span>" + (a.alive_detail ? " · " + esc(a.alive_detail) : "") + "</div>" +
    "<div class='modal-o'><small>Session</small><span class='chip-tt " + esc(a.session_mau) + "'>" + esc(a.session_nhan) + "</span> · " + esc(a.co_session || "N/A") + (a.session_detail ? " · " + esc(a.session_detail) : "") + "</div>" +
    "<div class='modal-o'><small>Ngày đăng nhập kiểm tra</small><b>" + esc(a.login_checked || a.login_date || "N/A") + "</b></div>" +
    "<div class='modal-o'><small>Ngày kiểm tra session</small><b>" + esc(a.session_checked || "N/A") + "</b></div>" +
    "<div class='modal-o'><small>Trạng thái đăng nhập</small><b>" + esc(a.login_status || "N/A") + "</b>" + (a.login_detail ? " · " + esc(a.login_detail) : "") + (a.login_note ? " · " + esc(a.login_note) : "") + "</div>" +
    "<div class='modal-o'><small>Kênh / nhóm (Sheet2)</small><b>" + esc(a.channel || "N/A") + "</b></div>" +
    msg +
    (a.session_note ? "<div class='modal-o modal-rong'><small>Ghi chú quản lý</small><span>" + esc(a.session_note) + "</span></div>" : "") +
    "</div>" +
    "<div class='modal-muc'><h4>Vấn đề phát hiện</h4>" + issues + "</div>" +
    "<div class='modal-muc'><h4>Gợi ý xử lý</h4>" + goiy + "</div>";
  const noiDung = document.getElementById("modalNoiDung");
  noiDung.innerHTML = html;
  document.getElementById("modalNen").classList.add("mo");
}
function dongChiTiet(){
  const el = document.getElementById("modalNen");
  if(el) el.classList.remove("mo");
}
document.addEventListener("keydown", function(e){ if(e.key === "Escape") dongChiTiet(); });

/* ---------- Tin nhắn 24h (tải dần) ---------- */
let TN_SO_HIEN = 100;
function _tnLoc(){
  const tk = (document.getElementById("locTnTk") || {}).value || "";
  const loai = (document.getElementById("locTnLoai") || {}).value || "";
  const q = ((document.getElementById("locTnSearch") || {}).value || "").toLowerCase().trim();
  const all = DU_LIEU.tin_nhan || [];
  return all.filter(function(m){
    if (tk && m.tk !== tk) return false;
    if (loai && m.loai !== loai) return false;
    if (q) {
      const s = [m.tk,m.loai,m.tg,m.nguoi,m.un,m.id,m.bot,m.hoi,m.media,m.nd,m.link].join(" ").toLowerCase();
      if (s.indexOf(q) < 0) return false;
    }
    return true;
  });
}
function veTinNhan(){
  const ds = _tnLoc();
  const hang = ds.slice(0, TN_SO_HIEN);
  const tbody = document.getElementById("bangTinNhan");
  if(!tbody) return;
  if(!ds.length){
    tbody.innerHTML = "<tr><td colspan='8' class='na'>Không có tin nhắn phù hợp bộ lọc.</td></tr>";
  } else {
    tbody.innerHTML = hang.map(function(m){
      const link = m.link ? "<a href='" + esc(m.link) + "' target='_blank' rel='noopener'>Mở</a>" : "N/A";
      const nd = esc(m.nd || "");
      const noiDung = nd.length > 260 ? nd.slice(0, 257) + "…" : nd;
      return "<tr class='tim-duoc'>" +
        "<td class='no-wrap'>" + esc(m.tg || "N/A") + "</td>" +
        "<td class='no-wrap'>" + esc(m.tk) + "</td>" +
        "<td class='no-wrap'>" + esc(m.loai) + "</td>" +
        "<td>" + esc(m.nguoi || "N/A") + (m.un ? "<div class='phu'>" + esc(m.un) + (m.bot ? " · BOT" : "") + "</div>" : "") + "</td>" +
        "<td class='cat-nhau' title='" + esc(m.hoi) + "'>" + esc(m.hoi || "N/A") + "</td>" +
        "<td class='no-wrap'>" + esc(m.media || "—") + "</td>" +
        "<td style='max-width:360px'>" + (noiDung || "<span class='phu'>—</span>") + "</td>" +
        "<td class='no-wrap'>" + link + "</td>" +
        "</tr>";
    }).join("");
  }
  const dem = document.getElementById("demTn");
  if (dem) dem.textContent = "Hiển thị " + hang.length + " / " + ds.length + " tin nhắn";
  const nut = document.getElementById("nutXemThemTn");
  if (nut) nut.style.display = hang.length < ds.length ? "" : "none";
}
function themTinNhan(){ TN_SO_HIEN += 200; veTinNhan(); }

/* ---------- Kênh / nhóm / bot ---------- */
function locNhom(){
  const q = ((document.getElementById("locNhomSearch") || {}).value || "").toLowerCase().trim();
  const loai = (document.getElementById("locNhomLoai") || {}).value || "";
  const vt = (document.getElementById("locNhomVaiTro") || {}).value || "";
  let dem = 0;
  document.querySelectorAll("tr.nhom-row").forEach(function(tr){
    let ok = true;
    if (q && (tr.getAttribute("data-tim") || "").indexOf(q) < 0) ok = false;
    if (loai && tr.getAttribute("data-loai") !== loai) ok = false;
    if (vt && tr.getAttribute("data-vai-tro") !== vt) ok = false;
    tr.style.display = ok ? "" : "none";
    if (ok) dem++;
  });
  const o = document.getElementById("demNhom");
  if (o) o.textContent = "Hiển thị " + dem + " / " + (DU_LIEU.nhom_bot || []).length + " mục";
}

/* ---------- Ảnh theo mã ---------- */
function locAnh(){
  const q = ((document.getElementById("locAnhSearch") || {}).value || "").toLowerCase().trim();
  let dem = 0;
  document.querySelectorAll("tr.anh-row").forEach(function(tr){
    const ok = !q || (tr.getAttribute("data-tim") || "").indexOf(q) >= 0;
    tr.style.display = ok ? "" : "none";
    if (ok) dem++;
  });
  const o = document.getElementById("demAnh");
  if (o) o.textContent = "Hiển thị " + dem + " / " + (DU_LIEU.anh_theo_ma || []).length + " mã nhân viên";
}

/* ---------- Tìm kiếm toàn cục ---------- */
const TIM_THEO_TAB = {
  "tab-tai-khoan": ["locTkSearch", "locTaiKhoan"],
  "tab-tin-nhan": ["locTnSearch", "veTinNhan"],
  "tab-nhom-bot": ["locNhomSearch", "locNhom"],
  "tab-anh-cskh": ["locAnhSearch", "locAnh"]
};
function timToanCuc(){
  const q = ((document.getElementById("oTimKiem") || {}).value || "").toLowerCase().trim();
  const panel = document.querySelector(".tab-panel.active");
  if (!panel) return;
  const cauHinh = TIM_THEO_TAB[panel.id];
  if (cauHinh) {
    const inp = document.getElementById(cauHinh[0]);
    if (inp && inp.value !== q) inp.value = q;
    window[cauHinh[1]]();
    return;
  }
  panel.querySelectorAll("tr.tim-duoc").forEach(function(tr){
    const ok = !q || (tr.getAttribute("data-tim") || "").indexOf(q) >= 0;
    tr.style.display = ok ? "" : "none";
  });
}

(function khoiTao(){
  const oTim = document.getElementById("oTimKiem");
  if (oTim) oTim.addEventListener("input", timToanCuc);
  ["locTkSearch","locSucKhoe","locSession","locAlive","locApi","locTin"].forEach(function(id){
    const el = document.getElementById(id);
    if (el) el.addEventListener("input", locTaiKhoan);
    if (el) el.addEventListener("change", locTaiKhoan);
  });
  ["locTnTk","locTnLoai","locTnSearch"].forEach(function(id){
    const el = document.getElementById(id);
    if (el) el.addEventListener("input", function(){ TN_SO_HIEN = 100; veTinNhan(); });
    if (el) el.addEventListener("change", function(){ TN_SO_HIEN = 100; veTinNhan(); });
  });
  ["locNhomSearch","locNhomLoai","locNhomVaiTro"].forEach(function(id){
    const el = document.getElementById(id);
    if (el) el.addEventListener("input", locNhom);
    if (el) el.addEventListener("change", locNhom);
  });
  const oAnh = document.getElementById("locAnhSearch");
  if (oAnh) oAnh.addEventListener("input", locAnh);

  veTinNhan();
  locTaiKhoan();
  locNhom();
  locAnh();
  if (location.hash) {
    const id = location.hash.slice(1);
    if (document.getElementById(id)) moTab(id);
  }
})();
"""


def _donut_svg(items, tong, nhan_giua="TK"):
    r = 54
    c = 2 * 3.141592653589793 * r
    if not tong:
        return (
            f'<svg class="donut" viewBox="0 0 150 150" role="img" aria-label="Chưa có dữ liệu">'
            f'<circle cx="75" cy="75" r="{r}" fill="none" stroke="#e5e7eb" stroke-width="18"/>'
            f'<text x="75" y="80" text-anchor="middle" font-size="18" font-weight="700" fill="#9ca3af">N/A</text>'
            f'</svg>'
        )
    parts = []
    offset = 0.0
    for it in items:
        gt = it["gia_tri"]
        if not gt:
            continue
        do_dai = c * gt / tong
        parts.append(
            f'<circle cx="75" cy="75" r="{r}" fill="none" stroke="{it["mau"]}" '
            f'stroke-width="18" stroke-dasharray="{do_dai:.2f} {c - do_dai:.2f}" '
            f'stroke-dashoffset="{-offset:.2f}" transform="rotate(-90 75 75)">'
            f'<title>{_e(it["nhan"])}: {gt}</title></circle>'
        )
        offset += do_dai
    return (
        '<svg class="donut" viewBox="0 0 150 150" role="img" aria-label="Cơ cấu tài khoản">'
        + "".join(parts)
        + f'<text x="75" y="72" text-anchor="middle" font-size="22" font-weight="800" fill="#111827">{tong}</text>'
        + f'<text x="75" y="88" text-anchor="middle" font-size="10" fill="#6b7280">{_e(nhan_giua)}</text>'
        + '</svg>'
    )


def _donut_legend(items, tong):
    parts = []
    for it in items:
        gt = it["gia_tri"]
        pct = f"{gt / tong * 100:.1f}".replace(".", ",") + "%" if tong else "N/A"
        parts.append(
            f'<li><i class="cham" style="background:{it["mau"]}"></i>'
            f'<span class="donut-ten">{_e(it["nhan"])}</span>'
            f'<b>{gt}</b><small>{pct}</small></li>'
        )
    return '<ul class="donut-legend">' + "".join(parts) + '</ul>'


def _kpi_html(kpis):
    out = []
    for k in kpis:
        out.append(
            f'<div class="kpi-card kpi-{k["mau"]}">'
            f'<div class="kpi-dau"><div class="kpi-nhan">{k["ico"]} {_e(k["nhan"])}</div></div>'
            f'<div class="kpi-value">{_e(k["gia_tri"])}</div>'
            f'<div class="kpi-badge">{_e(k["badge"])}</div>'
            f'<div class="kpi-chan">{_e(k["ghi_chu"])}</div>'
            f'</div>'
        )
    return "".join(out)


def _so_card(nhan, gia_tri, phu):
    return (
        f'<div class="the so-card"><div class="so-nhan">{_e(nhan)}</div>'
        f'<div class="so-gt">{_e(gia_tri)}</div>'
        f'<div class="so-phu">{_e(phu)}</div></div>'
    )


def _suc_khoe_html(items):
    out = []
    for x in items:
        pct = x["ty_le"]
        rong = 0 if pct is None else max(0, min(100, pct * 100))
        ico = {"xanhla": "🟢", "vang": "🟡", "do": "🔴", "xam": "⚪"}.get(x["mau"], "🔵")
        out.append(
            f'<div class="sk-row"><div class="sk-ico">{ico}</div><div class="sk-giua">'
            f'<div class="sk-top"><b>{_e(x["nhan"])}</b><span>{_fmt_pct(pct)}</span></div>'
            f'<div class="barra"><div class="barra-fill {x["mau"]}" style="width:{rong:.1f}%"></div></div>'
            f'<small>{_e(x["mo_ta"])}</small></div></div>'
        )
    return "".join(out)


def _thanh_session_html(items):
    out = []
    for x in items:
        rong = 0 if x["ty_le"] is None else max(0, min(100, x["ty_le"] * 100))
        mau = "xanhla" if "hiệu lực" in x["nhan"] else (
            "do" if any(k in x["nhan"] for k in ("Mất", "thu hồi", "Chưa có")) else "vang")
        out.append(
            f'<div class="hbar-row"><div class="hbar-top"><span>{_e(x["nhan"])}</span>'
            f'<small><b>{x["gia_tri"]}</b> · {_fmt_pct(x["ty_le"])}</small></div>'
            f'<div class="barra"><div class="barra-fill {mau}" style="width:{rong:.1f}%"></div></div></div>'
        )
    return '<div class="hbar-list">' + "".join(out) + '</div>'


def _tin_nhan_theo_tk_html(msg_summary):
    if not msg_summary:
        return '<div class="na">N/A — chưa có dữ liệu tin nhắn 24h.</div>'
    max_tong = max((x["tong"] for x in msg_summary), default=0) or 1
    out = []
    for x in msg_summary:
        w = x["tong"] / max_tong * 100 if max_tong else 0
        r = x["tin_rieng"] / max_tong * 100 if max_tong else 0
        n = x["tin_nhom"] / max_tong * 100 if max_tong else 0
        k = x["bai_kenh"] / max_tong * 100 if max_tong else 0
        out.append(
            f'<div class="hbar-row"><div class="hbar-top"><span>{_e(x["tai_khoan"])}</span>'
            f'<small><b>{_so_vn(x["tong"])}</b> tin · {_so_vn(x["so_nguoi"])} người · {x["so_loi"]} lỗi</small></div>'
            f'<div class="hbar" style="width:{max(w, 2):.1f}%">'
            f'<span class="hbar-seg-rieng" style="width:{r:.1f}%" title="Tin riêng {x["tin_rieng"]}"></span>'
            f'<span class="hbar-seg-nhom" style="width:{n:.1f}%" title="Tin nhóm {x["tin_nhom"]}"></span>'
            f'<span class="hbar-seg-kenh" style="width:{k:.1f}%" title="Bài kênh {x["bai_kenh"]}"></span>'
            f'</div></div>'
        )
    return (
        '<div class="hbar-legend">'
        '<span><i class="hbar-seg-rieng"></i> Tin riêng</span>'
        '<span><i class="hbar-seg-nhom"></i> Tin nhóm</span>'
        '<span><i class="hbar-seg-kenh"></i> Bài kênh</span>'
        '</div><div class="hbar-list">' + "".join(out) + '</div>'
    )


def _uu_tien_html(ngoai_le, gioi_han=6):
    if not ngoai_le:
        return '<div class="na">Không có tài khoản nào cần chú ý.</div>'
    out = []
    for x in ngoai_le[:gioi_han]:
        ico = "🔴" if x["mau"] == "do" else "🟡"
        out.append(
            f'<div class="uu-tien-item" onclick="moChiTiet({x["idx"]})">'
            f'<div class="ut-ico">{ico}</div><div>'
            f'<b>{_e(x["doi_tuong"])}</b>'
            f'<small>{_e(x["van_de"])}</small>'
            f'<small>💡 {_e(x["goi_y"])}</small>'
            f'</div></div>'
        )
    return '<div class="uu-tien-list">' + "".join(out) + '</div>'


def _bang_tai_khoan(accounts):
    rows = []
    for a in accounts:
        tim = " ".join(str(a.get(k, "")) for k in (
            "no", "name", "phone", "username", "tg_id", "channel",
            "issues_text", "session_note", "session_status", "alive_raw",
        )).lower()
        user_html = (
            f'<a href="{_e(a["link_tg"])}" target="_blank" rel="noopener" '
            f'onclick="event.stopPropagation()">{_e(a["username"])}</a>'
            if a["link_tg"] else (_e(a["username"]) or "—")
        )
        msg_html = "N/A"
        if a["messages"]:
            m = a["messages"]
            msg_html = (
                f'<b>{_so_vn(m["tong"])}</b>'
                f'<div class="phu">{_so_vn(m["tin_rieng"])} riêng · '
                f'{_so_vn(m["tin_nhom"])} nhóm · {_so_vn(m["bai_kenh"])} kênh</div>'
            )
        alive_phu = a["alive_detail"][:60] + ("…" if len(a["alive_detail"]) > 60 else "")
        rows.append(
            f'<tr class="tim-duoc tk-row" data-idx="{a["idx"]}" '
            f'data-tim="{_e(tim)}" data-suc-khoe="{a["suc_khoe_ma"]}" '
            f'data-session="{a["session_loai"]}" data-alive="{a["alive_loai"]}" '
            f'data-api="{1 if a["api_ok"] else 0}" '
            f'data-co-tin="{1 if a["messages"] else 0}" '
            f'onclick="moChiTiet({a["idx"]})">'
            f'<td class="no-wrap">{_e(a["no"])}</td>'
            f'<td><div class="ten-viec">{_e(a["name"] or "Chưa đặt tên")}</div>'
            f'<div class="phu">{user_html}</div></td>'
            f'<td class="no-wrap">{_e(a["phone"] or "N/A")}</td>'
            f'<td class="no-wrap">{_e(a["tg_id"] or "N/A")}</td>'
            f'<td class="no-wrap"><span class="chip-tt {a["suc_khoe_mau"]}">{_e(a["suc_khoe_nhan"])}</span></td>'
            f'<td><span class="chip-tt {a["alive_mau"]}">{_e(a["alive_nhan"])}</span>'
            f'{f"<div class=phu>{_e(alive_phu)}</div>" if alive_phu else ""}</td>'
            f'<td><span class="chip-tt {a["session_mau"]}">{_e(a["session_nhan"])}</span>'
            f'<div class="phu">{_e(a["co_session"] or "N/A")}</div></td>'
            f'<td class="no-wrap"><span class="chip-tt {a["api_mau"]}">{_e(a["api_nhan"])}</span></td>'
            f'<td>{msg_html}</td>'
            f'<td class="cat-nhau" title="{_e(a["goiy_text"])}">{_e(a["goiy_text"])}</td>'
            f'</tr>'
        )
    return (
        '<div class="bang-boc"><table class="bang">'
        '<thead><tr><th>No.</th><th>Tài khoản</th><th>SĐT</th><th>Telegram ID</th>'
        '<th>Sức khỏe</th><th>Còn sống</th><th>Session</th><th>API</th>'
        '<th>Tin nhắn 24h</th><th>Gợi ý xử lý</th></tr></thead>'
        '<tbody>' + "".join(rows) + '</tbody></table></div>'
    )


def _bang_ngoai_le(ngoai_le):
    if not ngoai_le:
        return '<div class="na">Không có tài khoản nào cần chú ý.</div>'
    rows = []
    for x in ngoai_le:
        rows.append(
            f'<tr class="tim-duoc" data-tim="{_e((x["doi_tuong"] + " " + x["phu"] + " " + x["van_de"]).lower())}">'
            f'<td class="no-wrap"><span class="chip-tt {x["mau"]}">{_e(x["muc_do"])}</span></td>'
            f'<td><div class="ten-viec">{_e(x["doi_tuong"])}</div>'
            f'<div class="phu">{_e(x["phu"])}</div></td>'
            f'<td>{_e(x["van_de"])}</td>'
            f'<td>{_e(x["goi_y"])}</td>'
            f'<td class="no-wrap"><a href="#" onclick="moChiTiet({x["idx"]});return false;">Chi tiết</a>'
            + (f' · <a href="{_e(x["link"])}" target="_blank" rel="noopener">Telegram</a>' if x["link"] else "")
            + '</td></tr>'
        )
    return (
        '<div class="bang-boc"><table class="bang">'
        '<thead><tr><th>Mức độ</th><th>Đối tượng</th><th>Vấn đề</th>'
        '<th>Gợi ý xử lý</th><th>Liên kết</th></tr></thead>'
        '<tbody>' + "".join(rows) + '</tbody></table></div>'
    )


def _bang_nhom_bot(nhom_bot):
    if not nhom_bot:
        return '<div class="na">N/A — chưa có danh sách kênh / nhóm / bot.</div>'
    rows = []
    for x in nhom_bot:
        tim = " ".join([x["ten"], x["id"], x["username"], x["loai"], x["vai_tro"], x["url"]]).lower()
        url = x["url"]
        link = (f'<a href="{_e(url)}" target="_blank" rel="noopener">Mở</a>'
                if url and url.upper() != "N/A" else "—")
        rows.append(
            f'<tr class="tim-duoc nhom-row" data-tim="{_e(tim)}" '
            f'data-loai="{_e(x["loai"])}" data-vai-tro="{_e(x["vai_tro"])}">'
            f'<td class="no-wrap">{_e(x["stt"])}</td>'
            f'<td><div class="ten-viec">{_e(x["ten"] or "—")}</div></td>'
            f'<td class="no-wrap">{_e(x["id"] or "—")}</td>'
            f'<td class="no-wrap">{_e(x["loai"])}</td>'
            f'<td class="no-wrap">{_e(x["username"] or "—")}</td>'
            f'<td class="no-wrap">{_e(x["vai_tro"] or "—")}</td>'
            f'<td class="no-wrap">{link}</td></tr>'
        )
    return (
        '<div class="bang-boc"><table class="bang">'
        '<thead><tr><th>STT</th><th>Tên kênh / nhóm / bot</th><th>ID Telegram</th>'
        '<th>Loại</th><th>Username</th><th>Vai trò (quyền)</th><th>Đường dẫn</th></tr></thead>'
        '<tbody>' + "".join(rows) + '</tbody></table></div>'
    )


def _bang_anh_theo_ma(headers, rows, gioi_han=None, lop="anh-row"):
    if not headers or not rows:
        return '<div class="na">N/A — chưa có bảng ảnh theo mã.</div>'
    hien = rows[:gioi_han] if gioi_han else rows
    the = "".join(f"<th>{_e(h)}</th>" for h in headers)
    body = []
    for r in hien:
        tim = " ".join(r).lower()
        o = []
        for j, v in enumerate(r[:len(headers)]):
            if _s(v).startswith("http"):
                o.append(f'<td class="no-wrap"><a href="{_e(v)}" target="_blank" rel="noopener">Mở</a></td>')
            else:
                o.append(f"<td>{_e(v)}</td>")
        body.append(f'<tr class="tim-duoc {lop}" data-tim="{_e(tim)}">{"".join(o)}</tr>')
    return (
        f'<div class="bang-boc"><table class="bang bang-gon"><thead><tr>{the}</tr></thead>'
        f'<tbody>{"".join(body)}</tbody></table></div>'
    )


def _bang_kv_html(kv, cot1="Chỉ số", cot2="Giá trị"):
    if not kv:
        return '<div class="na">N/A — chưa có dữ liệu.</div>'
    rows = "".join(
        f'<tr><td class="ten-viec">{_e(k)}</td><td>{_e(v)}</td></tr>' for k, v in kv
    )
    return (
        f'<div class="bang-boc"><table class="bang bang-gon">'
        f'<thead><tr><th>{_e(cot1)}</th><th>{_e(cot2)}</th></tr></thead>'
        f'<tbody>{rows}</tbody></table></div>'
    )


def _bang_tin_nhan_tong_hop(msg_summary):
    if not msg_summary:
        return '<div class="na">N/A — chưa có dữ liệu.</div>'
    body = []
    for x in msg_summary:
        body.append(
            f'<tr class="tim-duoc" data-tim="{_e(x["tai_khoan"].lower())}">'
            f'<td><b>{_e(x["tai_khoan"])}</b></td>'
            f'<td>{_so_vn(x["tin_rieng"])}</td><td>{_so_vn(x["tin_nhom"])}</td>'
            f'<td>{_so_vn(x["bai_kenh"])}</td><th>{_so_vn(x["tong"])}</th>'
            f'<td>{_so_vn(x["so_nguoi"])}</td><td>{x["so_loi"]}</td></tr>'
        )
    return (
        '<div class="bang-boc"><table class="bang bang-gon">'
        '<thead><tr><th>Tài khoản</th><th>Tin riêng</th><th>Tin nhóm</th>'
        '<th>Bài kênh</th><th>Tổng</th><th>Số người nhắn</th><th>Số lỗi</th></tr></thead>'
        '<tbody>' + "".join(body) + '</tbody></table></div>'
    )


def _select_options(items, nhan_tat_ca):
    return f'<option value="">{_e(nhan_tat_ca)}</option>' + "".join(
        f'<option value="{_e(v)}">{_e(n)}</option>' for v, n in items
    )


def _bang_nguon(nguon):
    body = []
    mau_tt = {"OK": "xanhla", "Trống": "vang", "Lỗi": "do"}
    for x in nguon:
        tt = x.get("trang_thai", "")
        body.append(
            f'<tr class="tim-duoc" data-tim="{_e((x.get("ten","") + " " + tt + " " + x.get("ghi_chu","")).lower())}">'
            f'<td class="ten-viec">{_e(x.get("ten",""))}</td>'
            f'<td class="no-wrap"><span class="chip-tt {mau_tt.get(tt, "xam")}">{_e(tt)}</span></td>'
            f'<td class="no-wrap">{x.get("so_dong", 0)}</td>'
            f'<td>{_e(x.get("ghi_chu",""))}</td></tr>'
        )
    return (
        '<div class="bang-boc"><table class="bang">'
        '<thead><tr><th>Nguồn dữ liệu</th><th>Trạng thái</th><th>Số dòng</th><th>Ghi chú</th></tr></thead>'
        '<tbody>' + "".join(body) + '</tbody></table></div>'
    )


def _bang_lien_ket(lien_ket):
    body = []
    for i, x in enumerate(lien_ket, 1):
        url = x.get("url", "")
        link = f'<a href="{_e(url)}" target="_blank" rel="noopener">Mở Google Sheet</a>' if url else "Chưa có liên kết"
        body.append(
            f'<tr class="tim-duoc" data-tim="{_e((x.get("ten","") + " " + x.get("key","")).lower())}">'
            f'<td>{i}</td><td class="ten-viec">{_e(x.get("ten",""))}</td>'
            f'<td class="no-wrap">{_e(x.get("key",""))}</td>'
            f'<td class="no-wrap">{_e(x.get("cap_nhat","") or "—")}</td>'
            f'<td class="no-wrap">{link}</td></tr>'
        )
    return (
        '<div class="bang-boc"><table class="bang">'
        '<thead><tr><th>STT</th><th>Tên báo cáo</th><th>Khóa</th><th>Cập nhật lúc</th><th>Liên kết</th></tr></thead>'
        '<tbody>' + "".join(body) + '</tbody></table></div>'
    )


def tao_html(m):
    tk = m["tai_khoan"]
    so = m["so_lieu"]
    tong = so["tong"]
    donut = _donut_svg(m["co_cau"], tong, "tài khoản")
    donut_legend = _donut_legend(m["co_cau"], tong)
    badge_sk = m["badge_suc_khoe"]
    sheet_url = m.get("sheet_url") or "#"
    source_url = m.get("source_sheet_url") or "#"
    web_url = m.get("web_url") or ""

    chips = [
        '<span class="chip">👥 ' + _so_vn(tong) + ' tài khoản</span>',
        '<span class="chip">🟢 ' + _so_vn(so["song"]) + '/' + _so_vn(so["co_du_lieu"]) + ' còn sống</span>',
        '<span class="chip">🔐 ' + _so_vn(so["hop_le"]) + ' session hiệu lực</span>',
        '<span class="chip">💬 ' + _so_vn(so["tin_tong"]) + ' tin nhắn 24h</span>',
    ]
    if len(m["nguon"]):
        chips.append(f'<span class="chip">🔍 {len(m["nguon"])} nguồn dữ liệu</span>')

    # Các thẻ tab
    tabs = [
        ("tab-tong-quan", "Tổng quan"),
        ("tab-tai-khoan", "Toàn bộ tài khoản"),
        ("tab-chu-y", "Cần chú ý"),
        ("tab-tin-nhan", "Tin nhắn 24h"),
        ("tab-nhom-bot", "Kênh / Nhóm / Bot"),
        ("tab-anh-cskh", "Ảnh & CSKH"),
        ("tab-nguon", "Nguồn dữ liệu"),
    ]
    tabs_html = "".join(
        f'<a href="#{tid}" class="tab-link{" active" if tid == "tab-tong-quan" else ""}" '
        f'data-tab="{tid}" onclick="return moTab(\'{tid}\', event)">{_e(nhan)}</a>'
        for tid, nhan in tabs
    )
    badge_chu_y = len(m["ngoai_le"])
    nav_badge = f'<span class="nav-badge">{badge_chu_y}</span>' if badge_chu_y else ""

    # Thẻ số liệu nhanh
    anh_kv = dict(m["anh_tong_quan"])
    cskh_kv = dict(m["cskh"])
    nhom_tk = m["nhom_bot_thong_ke"]
    so_cards = "".join([
        _so_card("Bộ API hợp lệ", f'{so["api_ok"]}/{tong}',
                 f'Còn thiếu/không hợp lệ: {tong - so["api_ok"]}'),
        _so_card("Tài khoản chết / chưa rõ",
                 f'{so["chet"]} / {so["khong_ro"]}',
                 f'Username không tồn tại: {so["username_chet"]}'),
        _so_card("Kênh / Nhóm / Bot",
                 _so_vn(nhom_tk["tong"]),
                 " · ".join(f"{k}: {v}" for k, v in nhom_tk["theo_loai"].items()) or "Chưa có dữ liệu"),
        _so_card("Ảnh Telegram đã quét",
                 _so_vn(anh_kv.get("Tổng ảnh (photo)", "") or "N/A"),
                 f'Video: {anh_kv.get("Tổng video", "N/A")} · Nhóm/bài: {anh_kv.get("Tổng nhóm/bài", "N/A")}'),
        _so_card("Mã nhân viên có ảnh",
                 _so_vn(anh_kv.get("Số mã nhân viên có ảnh trên Telegram", "") or "N/A"),
                 f'Link Sheet OK: {anh_kv.get("Mã có link Sheet hoạt động (OK)", "N/A")} · Lỗi: {anh_kv.get("Mã có link Sheet bị lỗi", "N/A")}'),
        _so_card("Tin nhắn CSKH đã ghi nhận",
                 _so_vn(cskh_kv.get("Tổng tin nhắn hội thoại", "") or "N/A"),
                 f'Đi khách: {cskh_kv.get("Lượt đi khách", "N/A")} · Remit: {cskh_kv.get("Lượt nộp remit", "N/A")}'),
    ])

    # Bộ lọc tài khoản
    loc_tk = (
        '<div class="bo-loc">'
        '<input type="search" id="locTkSearch" placeholder="🔎 Tìm tên, SĐT, username, Telegram ID...">'
        '<select id="locSucKhoe">' + _select_options([
            ("on_dinh", "🟢 Ổn định"), ("can_kiem_tra", "🟡 Cần kiểm tra"),
            ("can_xu_ly", "🔴 Cần xử lý"), ("chua_nhap", "⚪ Chưa nhập dữ liệu"),
        ], "Mọi mức sức khỏe") + '</select>'
        '<select id="locSession">' + _select_options([
            ("hop_le", "Còn hiệu lực"), ("chua_dang_nhap", "Chưa đăng nhập"),
            ("mat_otp", "Mất OTP / không thể đăng nhập"), ("thu_hoi", "Bị thu hồi"),
            ("chua_co", "Chưa có session"), ("chua_kiem_tra", "Chưa kiểm tra"),
        ], "Mọi trạng thái session") + '</select>'
        '<select id="locAlive">' + _select_options([
            ("song", "Còn sống"), ("username_chet", "Username không tồn tại"),
            ("chet", "Đã chết"), ("khong_ro", "Không kiểm tra được"),
            ("chua_kiem_tra", "Chưa kiểm tra"),
        ], "Mọi trạng thái còn sống") + '</select>'
        '<select id="locApi">' + _select_options([
            ("1", "API hợp lệ"), ("0", "API chưa hợp lệ"),
        ], "Mọi trạng thái API") + '</select>'
        '<select id="locTin">' + _select_options([
            ("1", "Có dữ liệu tin nhắn"), ("0", "Chưa có dữ liệu tin nhắn"),
        ], "Mọi trạng thái tin nhắn") + '</select>'
        '<button class="nut-nho" onclick="xoaLocTk()">Xóa lọc</button>'
        '<span class="dem-loc" id="demTk"></span>'
        '</div>'
    )

    # Tùy chọn cho bộ lọc tin nhắn
    tk_tin = sorted({x["tai_khoan"] for x in m["tin_nhan_tong_hop"] if x["tai_khoan"]})
    loai_tin = sorted({x["loai"] for x in m["tin_nhan"] if x["loai"]})
    loc_tin = (
        '<div class="bo-loc">'
        '<input type="search" id="locTnSearch" placeholder="🔎 Tìm nội dung, người gửi, hội thoại...">'
        '<select id="locTnTk">' + _select_options([(x, x) for x in tk_tin], "Mọi tài khoản") + '</select>'
        '<select id="locTnLoai">' + _select_options([(x, x) for x in loai_tin], "Mọi loại tin") + '</select>'
        '<span class="dem-loc" id="demTn"></span>'
        '</div>'
    )

    loai_nhom = sorted(nhom_tk["theo_loai"].keys())
    vai_tro_nhom = sorted({x["vai_tro"] for x in m["nhom_bot"] if x["vai_tro"]})
    loc_nhom = (
        '<div class="bo-loc">'
        '<input type="search" id="locNhomSearch" placeholder="🔎 Tìm tên kênh, nhóm, bot, username...">'
        '<select id="locNhomLoai">' + _select_options([(x, x) for x in loai_nhom], "Mọi loại") + '</select>'
        '<select id="locNhomVaiTro">' + _select_options([(x, x) for x in vai_tro_nhom], "Mọi vai trò") + '</select>'
        '<span class="dem-loc" id="demNhom"></span>'
        '</div>'
    )

    # Top ảnh theo mã (sắp xếp theo số ảnh nếu có)
    anh_rows = m["anh_theo_ma"]
    anh_top = []
    if anh_rows:
        def _so_anh(r):
            return _nguyen(r[4]) if len(r) > 4 else 0
        anh_top = sorted(anh_rows, key=_so_anh, reverse=True)[:15]

    modal = (
        '<div class="modal-nen" id="modalNen" onclick="if(event.target===this) dongChiTiet()">'
        '<div class="modal-hop" role="dialog" aria-modal="true">'
        '<div id="modalNoiDung"></div></div></div>'
    )

    du_lieu = {
        "taiKhoan": tk,
        "tin_nhan": m["tin_nhan"],
        "nhom_bot": m["nhom_bot"],
        "anh_theo_ma": anh_rows,
    }
    du_lieu_json = json.dumps(du_lieu, ensure_ascii=False).replace("</", "<\\/")
    js = _JS.replace("__DU_LIEU__", du_lieu_json)

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Telegram Cockpit — Báo cáo động toàn bộ tài khoản Telegram</title>
<style>{_CSS}</style>
</head>
<body>

<aside class="sidebar">
  <div class="logo">
    <div class="logo-ico">✈️</div>
    <div><b>Telegram Cockpit</b><small>Toàn bộ tài khoản Telegram</small></div>
  </div>
  <nav>
    <div class="nav-title">Tổng quan</div>
    <a href="#tab-tong-quan" class="nav-item active" data-tab="tab-tong-quan" onclick="return moTab('tab-tong-quan', event)">🏠 Tổng quan</a>
    <a href="#tab-tai-khoan" class="nav-item" data-tab="tab-tai-khoan" onclick="return moTab('tab-tai-khoan', event)">👥 Toàn bộ tài khoản</a>
    <a href="#tab-chu-y" class="nav-item" data-tab="tab-chu-y" onclick="return moTab('tab-chu-y', event)">⚠️ Cần chú ý {nav_badge}</a>
    <div class="nav-title">Hoạt động</div>
    <a href="#tab-tin-nhan" class="nav-item" data-tab="tab-tin-nhan" onclick="return moTab('tab-tin-nhan', event)">💬 Tin nhắn 24h</a>
    <a href="#tab-nhom-bot" class="nav-item" data-tab="tab-nhom-bot" onclick="return moTab('tab-nhom-bot', event)">📡 Kênh / Nhóm / Bot</a>
    <a href="#tab-anh-cskh" class="nav-item" data-tab="tab-anh-cskh" onclick="return moTab('tab-anh-cskh', event)">🖼️ Ảnh &amp; CSKH</a>
    <div class="nav-title">Nguồn &amp; Liên kết</div>
    <a href="#tab-nguon" class="nav-item" data-tab="tab-nguon" onclick="return moTab('tab-nguon', event)">🔍 Nguồn dữ liệu</a>
    <div class="nav-sep"></div>
    <a href="{_e(sheet_url)}" class="nav-item" target="_blank" rel="noopener">📊 Mở Telegram Cockpit (Google Sheet)</a>
    <a href="{_e(source_url)}" class="nav-item" target="_blank" rel="noopener">🗂️ Mở Sheet nguồn tài khoản</a>
    {f'<a href="{_e(web_url)}" class="nav-item" target="_blank" rel="noopener">🌐 Mở Telegram Cockpit (Web)</a>' if web_url else ''}
  </nav>
</aside>

<header class="topbar">
  <div class="tim-kiem">
    <span>🔎</span>
    <input id="oTimKiem" type="search" placeholder="Tìm tài khoản, SĐT, username, tin nhắn, kênh/nhóm..." aria-label="Tìm kiếm">
  </div>
  <div class="topbar-phai">
    <span class="cap-nhat-txt">🕒 {_e(m["cap_nhat"])}</span>
    <button class="nut-lam-moi" onclick="location.reload()">🔄 Làm mới</button>
    <div class="avatar">TG</div>
  </div>
</header>

<main class="main">
  <div class="tieu-de-trang">
    <div>
      <h1>Telegram Cockpit</h1>
      <p class="mo-ta">Báo cáo động toàn bộ tài khoản Telegram: còn sống, session, API, tin nhắn 24h, kênh/nhóm/bot, ảnh và CSKH. N/A = chưa có dữ liệu, không phải 0.</p>
    </div>
    <div class="nut-dau">
      <a class="nut-phu" href="{_e(sheet_url)}" target="_blank" rel="noopener" style="text-decoration:none">📊 Mở Google Sheet</a>
      <a class="nut-phu" href="{_e(source_url)}" target="_blank" rel="noopener" style="text-decoration:none">🗂️ Sheet nguồn</a>
    </div>
  </div>

  <div class="thanh-tab" role="tablist">{tabs_html}</div>

  <!-- ================= TAB TỔNG QUAN ================= -->
  <section id="tab-tong-quan" class="tab-panel active">
    <div class="chao">
      <div>
        <h2>Toàn cảnh tài khoản Telegram ✈️</h2>
        <p>Tất cả tài khoản trong Sheet nguồn, được đối chiếu với báo cáo kiểm tra còn sống, session, tin nhắn 24h, ảnh và CSKH.</p>
      </div>
      <div class="chips">{"".join(chips)}</div>
    </div>

    <div class="kpi-grid">{_kpi_html(m["kpi"])}</div>

    <div class="luoi-3">
      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Cơ cấu tài khoản theo mức sức khỏe</h3>
            <p class="panel-phu">Tổng {_so_vn(tong)} dòng tài khoản · gồm cả dòng chưa nhập</p>
          </div>
        </div>
        <div class="donut-wrap">{donut}{donut_legend}</div>
      </div>

      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Trạng thái session</h3>
            <p class="panel-phu">Nguồn: Bao_Cao_Tong_Hop_Session</p>
          </div>
        </div>
        {_thanh_session_html(m["theo_session"])}
      </div>

      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Sức khỏe vận hành</h3>
            <p class="panel-phu">Các tỷ lệ chính từ nguồn có thẩm quyền</p>
          </div>
          <span class="chip-tt {badge_sk["mau"]}">{_e(badge_sk["nhan"])}</span>
        </div>
        <div class="sk-list">{_suc_khoe_html(m["suc_khoe"])}</div>
      </div>
    </div>

    <div class="luoi-2">
      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Tin nhắn 24h theo tài khoản</h3>
            <p class="panel-phu">Nguồn: telegram_tin_nhan_24h / Tổng hợp</p>
          </div>
          <a href="#tab-tin-nhan" data-tab="tab-tin-nhan" onclick="return moTab('tab-tin-nhan', event)">Xem chi tiết →</a>
        </div>
        {_tin_nhan_theo_tk_html(m["tin_nhan_tong_hop"])}
      </div>

      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Ưu tiên xử lý</h3>
            <p class="panel-phu">Tài khoản cần xử lý / cần kiểm tra ({len(m["ngoai_le"])})</p>
          </div>
          <a href="#tab-chu-y" data-tab="tab-chu-y" onclick="return moTab('tab-chu-y', event)">Xem tất cả →</a>
        </div>
        {_uu_tien_html(m["ngoai_le"])}
      </div>
    </div>

    <div class="luoi-so">{so_cards}</div>
  </section>

  <!-- ================= TAB TÀI KHOẢN ================= -->
  <section id="tab-tai-khoan" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Toàn bộ tài khoản Telegram</h2>
      <p>{_so_vn(tong)} dòng trong Sheet1 · {_so_vn(so["co_du_lieu"])} có dữ liệu · {so["rong"]} dòng chưa nhập · bấm vào dòng để xem chi tiết.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Danh sách chi tiết</h3>
          <p class="panel-phu">Ghép Sheet1 + Sheet2 + báo cáo Alive + báo cáo Session + tin nhắn 24h</p>
        </div>
        <a href="{_e(source_url)}" target="_blank" rel="noopener">Mở Sheet nguồn →</a>
      </div>
      {loc_tk}
      {_bang_tai_khoan(tk)}
    </div>
  </section>

  <!-- ================= TAB CẦN CHÚ Ý ================= -->
  <section id="tab-chu-y" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Cần chú ý</h2>
      <p>{len(m["ngoai_le"])} tài khoản có vấn đề về còn sống, session hoặc API. Dòng chưa nhập dữ liệu được thống kê ở KPI tổng.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Danh sách cần xử lý / cần kiểm tra</h3>
          <p class="panel-phu">Ưu tiên: 🔴 Cần xử lý trước, sau đó 🟡 Cần kiểm tra</p>
        </div>
      </div>
      {_bang_ngoai_le(m["ngoai_le"])}
    </div>
  </section>

  <!-- ================= TAB TIN NHẮN 24H ================= -->
  <section id="tab-tin-nhan" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Tin nhắn Telegram 24h</h2>
      <p>Tạo lúc {_e(m["tin_nhan_info"].get("Tạo lúc", "N/A"))} · cửa sổ {_e(m["tin_nhan_info"].get("Số giờ", "N/A"))} giờ · tổng {_so_vn(m["tin_tong"])} tin nhắn.</p>
    </div>
    <div class="luoi-so">
      {_so_card("Tổng tin nhắn", _so_vn(m["tin_tong"]), f'{_so_vn(m["tin_nhan_info"].get("Số giờ", "N/A"))} giờ gần nhất')}
      {_so_card("Tin riêng", _so_vn(so["tin_rieng"]), "Hội thoại cá nhân")}
      {_so_card("Tin nhóm", _so_vn(so["tin_nhom"]), "Nhóm / supergroup")}
      {_so_card("Bài kênh", _so_vn(so["bai_kenh"]), "Kênh / channel")}
      {_so_card("Số người nhắn", _so_vn(so["so_nguoi"]), "Người gửi khác nhau")}
      {_so_card("Số lỗi", _so_vn(so["so_loi"]), "Lỗi khi đọc tin")}
    </div>
    <div class="the khoi-cach">
      <div class="panel-dau">
        <div>
          <h3>Tổng hợp theo tài khoản</h3>
          <p class="panel-phu">Nguồn: telegram_tin_nhan_24h / Tổng hợp</p>
        </div>
      </div>
      {_bang_tin_nhan_tong_hop(m["tin_nhan_tong_hop"])}
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Chi tiết tin nhắn ({_so_vn(len(m["tin_nhan"]))})</h3>
          <p class="panel-phu">Hiển thị tối đa 100 tin đầu, bấm “Xem thêm” để tải tiếp · nội dung dài được rút gọn 500 ký tự</p>
        </div>
      </div>
      {loc_tin}
      <div class="bang-boc"><table class="bang">
        <thead><tr><th>Thời gian</th><th>Tài khoản</th><th>Loại</th><th>Người gửi</th>
        <th>Hội thoại</th><th>Media</th><th>Nội dung</th><th>Link</th></tr></thead>
        <tbody id="bangTinNhan"></tbody>
      </table></div>
      <div style="text-align:center;margin-top:10px">
        <button class="nut-phu" id="nutXemThemTn" onclick="themTinNhan()">Xem thêm 200 tin</button>
      </div>
    </div>
  </section>

  <!-- ================= TAB KÊNH / NHÓM / BOT ================= -->
  <section id="tab-nhom-bot" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Kênh / Nhóm / Bot</h2>
      <p>{_so_vn(nhom_tk["tong"])} mục từ báo cáo Danh_Sach_Nhom_Va_Bot_Telegram.</p>
    </div>
    <div class="luoi-so">
      {_so_card("Tổng kênh / nhóm / bot", _so_vn(nhom_tk["tong"]), "Tất cả mục")}
      {_so_card("Kênh", _so_vn(nhom_tk["theo_loai"].get("Kênh", 0)), "📢 Channel")}
      {_so_card("Nhóm", _so_vn(nhom_tk["theo_loai"].get("Nhóm", 0)), "👥 Group / Supergroup")}
      {_so_card("Bot", _so_vn(nhom_tk["theo_loai"].get("Bot", 0)), "🤖 Bot")}
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Danh sách chi tiết</h3>
          <p class="panel-phu">Lọc theo loại, vai trò hoặc tìm kiếm tên / username</p>
        </div>
      </div>
      {loc_nhom}
      {_bang_nhom_bot(m["nhom_bot"])}
    </div>
  </section>

  <!-- ================= TAB ẢNH & CSKH ================= -->
  <section id="tab-anh-cskh" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Ảnh Telegram &amp; CSKH</h2>
      <p>Thống kê ảnh kênh Telegram và hoạt động CSKH ghi nhận từ hội thoại.</p>
    </div>

    <div class="luoi-so">
      {_so_card("Tổng ảnh", _so_vn(anh_kv.get("Tổng ảnh (photo)", "") or "N/A"), f'Video: {anh_kv.get("Tổng video", "N/A")}')}
      {_so_card("Tổng nhóm / bài", _so_vn(anh_kv.get("Tổng nhóm/bài", "") or "N/A"), "Album / bài đăng")}
      {_so_card("Mã nhân viên có ảnh", _so_vn(anh_kv.get("Số mã nhân viên có ảnh trên Telegram", "") or "N/A"), f'Tổng mã trong tab Nhân viên: {anh_kv.get("Số mã trong tab Nhân viên", "N/A")}')}
      {_so_card("Link Sheet hoạt động", _so_vn(anh_kv.get("Mã có link Sheet hoạt động (OK)", "") or "N/A"), f'Link lỗi: {anh_kv.get("Mã có link Sheet bị lỗi", "N/A")}')}
      {_so_card("Tin nhắn CSKH", _so_vn(cskh_kv.get("Tổng tin nhắn hội thoại", "") or "N/A"), f'Đi khách: {cskh_kv.get("Lượt đi khách", "N/A")} · Remit: {cskh_kv.get("Lượt nộp remit", "N/A")}')}
    </div>

    <div class="luoi-2">
      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Thống kê ảnh Telegram</h3>
            <p class="panel-phu">Nguồn: Thong_Ke_Anh_Telegram / Tổng quan</p>
          </div>
        </div>
        {_bang_kv_html(m["anh_tong_quan"])}
      </div>
      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Hoạt động CSKH Telegram</h3>
            <p class="panel-phu">Nguồn: bao_cao_cskh_telegram / Tổng hợp</p>
          </div>
        </div>
        {_bang_kv_html(m["cskh"])}
      </div>
    </div>

    <div class="the khoi-cach">
      <div class="panel-dau">
        <div>
          <h3>Top 15 mã nhân viên có nhiều ảnh nhất</h3>
          <p class="panel-phu">Nguồn: Thong_Ke_Anh_Telegram / Theo mã</p>
        </div>
      </div>
      {_bang_anh_theo_ma(m["anh_headers"], anh_top, lop="anh-row")}
    </div>

    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Toàn bộ ảnh theo mã nhân viên ({_so_vn(len(anh_rows))})</h3>
          <p class="panel-phu">Bấm mã hoặc tìm kiếm để tra cứu nhanh</p>
        </div>
      </div>
      <div class="bo-loc">
        <input type="search" id="locAnhSearch" placeholder="🔎 Tìm mã, địa điểm, trạng thái...">
        <span class="dem-loc" id="demAnh"></span>
      </div>
      {_bang_anh_theo_ma(m["anh_headers"], anh_rows, lop="anh-row")}
    </div>
  </section>

  <!-- ================= TAB NGUỒN DỮ LIỆU ================= -->
  <section id="tab-nguon" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Nguồn dữ liệu</h2>
      <p>Trạng thái đọc từng nguồn Google Sheet. Nguồn lỗi hoặc trống sẽ hiển thị N/A thay vì 0.</p>
    </div>
    <div class="the khoi-cach">
      <div class="panel-dau">
        <div>
          <h3>Kiểm tra nguồn</h3>
          <p class="panel-phu">Cập nhật lúc {_e(m["cap_nhat"])} · {len(m["nguon"])} nguồn</p>
        </div>
      </div>
      {_bang_nguon(m["nguon"])}
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Liên kết Google Sheet</h3>
          <p class="panel-phu">Mở trực tiếp các báo cáo nguồn để đối chiếu</p>
        </div>
      </div>
      {_bang_lien_ket(m["lien_ket"])}
    </div>
  </section>

  <footer class="chan-trang">
    <div>📌 Số liệu lấy trực tiếp từ Sheet nguồn và báo cáo Google Sheet. N/A = chưa có dữ liệu, không phải 0.</div>
    <div>⏱️ Cập nhật lúc: {_e(m["cap_nhat"])} · <a href="{_e(sheet_url)}" target="_blank" rel="noopener">Mở Google Sheet Telegram Cockpit</a></div>
  </footer>
</main>

{modal}
<script>{js}</script>
</body>
</html>
"""


# ================================================================
#  XUẤT GOOGLE SHEET
# ================================================================
def tao_tabs_sheet(m):
    so = m["so_lieu"]
    tong_quan = [
        ["BÁO CÁO ĐỘNG TELEGRAM COCKPIT"],
        [f"Cập nhật lúc: {m['cap_nhat']}"],
        [f"Trang web: {m.get('web_url') or '(chưa triển khai)'}"],
        [f"Sheet nguồn: {m['source_sheet_url']}"],
        [],
        ["Chỉ số", "Giá trị", "Ghi chú"],
    ]
    for k in m["kpi"]:
        tong_quan.append([k["nhan"], k["gia_tri"], f"{k['badge']} · {k['ghi_chu']}"])
    tong_quan.append([])
    tong_quan.append(["Sức khỏe vận hành", "Tỷ lệ", "Đạt / Tổng", "Mô tả"])
    for x in m["suc_khoe"]:
        tong_quan.append([x["nhan"], _fmt_pct(x["ty_le"]),
                          f"{x['dat']}/{x['tong']}", x["mo_ta"]])
    tong_quan.append([])
    tong_quan.append(["Cơ cấu sức khỏe", "Số lượng"])
    for x in m["co_cau"]:
        tong_quan.append([x["nhan"], x["gia_tri"]])
    tong_quan.append([])
    tong_quan.append(["Tin nhắn 24h", "Số lượng"])
    tong_quan.append(["Tổng tin nhắn", so["tin_tong"]])
    tong_quan.append(["Tin riêng", so["tin_rieng"]])
    tong_quan.append(["Tin nhóm", so["tin_nhom"]])
    tong_quan.append(["Bài kênh", so["bai_kenh"]])
    tong_quan.append(["Số người nhắn", so["so_nguoi"]])
    tong_quan.append(["Số lỗi", so["so_loi"]])
    tong_quan.append([])
    tong_quan.append(["Ghi chú", "Nguồn dữ liệu và nguyên tắc hiển thị N/A"])
    for x in m["nguon"]:
        tong_quan.append([f"  {x['ten']}", x["trang_thai"],
                          f"{x['so_dong']} dòng · {x['ghi_chu']}"])

    tk_header = [
        "No.", "Tên", "Số điện thoại", "Username", "Link Telegram",
        "Telegram ID", "api_id", "api_hash (đã ẩn)", "API hợp lệ",
        "Trạng thái API", "Còn sống", "Chi tiết kiểm tra", "Lần đăng nhập kiểm tra",
        "Trạng thái đăng nhập", "Có session?", "Trạng thái session",
        "Ngày đăng nhập", "Ngày kiểm tra session", "Ghi chú quản lý",
        "Kênh (Sheet2)", "Tin riêng 24h", "Tin nhóm 24h", "Bài kênh 24h",
        "Số người nhắn", "Số lỗi", "Tổng tin 24h", "Mức sức khỏe",
        "Vấn đề", "Gợi ý xử lý",
    ]
    tk_rows = [tk_header]
    for a in m["tai_khoan"]:
        msg = a["messages"] or {}
        tk_rows.append([
            a["no"], a["name"], a["phone"], a["username"], a["link_tg"],
            a["tg_id"], a["api_id"], a["api_hash_an"], "Có" if a["api_ok"] else "Không",
            a["api_nhan"], a["alive_nhan"], a["alive_detail"],
            a["login_checked"] or a["login_date"], a["login_status"],
            a["co_session"], a["session_nhan"], a["login_date"],
            a["session_checked"], a["session_note"], a["channel"],
            msg.get("tin_rieng", "N/A") if a["messages"] else "N/A",
            msg.get("tin_nhom", "N/A") if a["messages"] else "N/A",
            msg.get("bai_kenh", "N/A") if a["messages"] else "N/A",
            msg.get("so_nguoi", "N/A") if a["messages"] else "N/A",
            msg.get("so_loi", "N/A") if a["messages"] else "N/A",
            msg.get("tong", "N/A") if a["messages"] else "N/A",
            a["suc_khoe_nhan"], a["issues_text"], a["goiy_text"],
        ])

    tn_tong = [["Tài khoản", "Tin riêng", "Tin nhóm", "Bài kênh", "Tổng tin",
                "Số người nhắn", "Số lỗi"]]
    for x in m["tin_nhan_tong_hop"]:
        tn_tong.append([x["tai_khoan"], x["tin_rieng"], x["tin_nhom"],
                        x["bai_kenh"], x["tong"], x["so_nguoi"], x["so_loi"]])
    tn_tong.append([])
    tn_tong.append(["Thông tin", "Giá trị"])
    for k, v in m["tin_nhan_info"].items():
        tn_tong.append([k, v])

    tn_chi_tiet = [["Tài khoản", "Loại", "Thời gian (UTC+7)", "Người gửi",
                    "Username", "ID người gửi", "Bot", "Hội thoại", "Media",
                    "Nội dung", "Link"]]
    for x in m["tin_nhan"]:
        tn_chi_tiet.append([x["tk"], x["loai"], x["tg"], x["nguoi"], x["un"],
                            x["id"], x["bot"], x["hoi"], x["media"],
                            x["nd"], x["link"]])

    nhom = [["STT", "Tên Kênh/Nhóm/Bot", "ID Telegram", "Loại", "Username",
             "Vai trò (quyền)", "Đường dẫn (URL)"]]
    for x in m["nhom_bot"]:
        nhom.append([x["stt"], x["ten"], x["id"], x["loai"], x["username"],
                     x["vai_tro"], x["url"]])

    anh_tq = [["Chỉ số", "Giá trị"]] + [[k, v] for k, v in m["anh_tong_quan"]]
    anh_ma = [m["anh_headers"]] + [list(r) for r in m["anh_theo_ma"]] \
        if m["anh_headers"] else [["Chưa có dữ liệu ảnh theo mã"]]
    cskh = [["Chỉ số", "Giá trị"]] + [[k, v] for k, v in m["cskh"]]

    nguon = [["Nguồn dữ liệu", "Trạng thái", "Số dòng", "Ghi chú"]]
    for x in m["nguon"]:
        nguon.append([x["ten"], x["trang_thai"], x["so_dong"], x["ghi_chu"]])
    nguon.append([])
    nguon.append(["Liên kết", "Khóa", "Cập nhật lúc", "URL"])
    for x in m["lien_ket"]:
        nguon.append([x["ten"], x["key"], x["cap_nhat"], x["url"]])

    return {
        "Tổng quan": tong_quan,
        "Tài khoản": tk_rows,
        "Tin nhắn tổng hợp": tn_tong,
        "Tin nhắn chi tiết": tn_chi_tiet,
        "Kênh Nhóm Bot": nhom,
        "Ảnh tổng quan": anh_tq,
        "Ảnh theo mã": anh_ma,
        "CSKH Telegram": cskh,
        "Nguồn dữ liệu": nguon,
    }


def xuat_google_sheet(m):
    tabs = tao_tabs_sheet(m)
    entry = sr.publish_data(REPORT_NAME, tabs, key=REPORT_KEY)
    return entry


# ================================================================
#  CHẠY CHÍNH
# ================================================================
def main():
    parser = argparse.ArgumentParser(description="Telegram Cockpit — báo cáo động toàn bộ tài khoản Telegram")
    parser.add_argument("--sheet-only", action="store_true", help="Chỉ xuất Google Sheet")
    parser.add_argument("--html-only", action="store_true", help="Chỉ tạo tệp HTML")
    args = parser.parse_args()

    print("🟠 Đang đọc dữ liệu Telegram từ Google Sheet...")
    m = xay_mo_hinh()
    so = m["so_lieu"]
    print(f"🟢 Đã dựng mô hình: {so['tong']} tài khoản · "
          f"{so['song']}/{so['co_du_lieu']} còn sống · "
          f"{so['hop_le']} session hiệu lực · {so['api_ok']} API hợp lệ · "
          f"{so['tin_tong']} tin nhắn 24h")

    if not args.html_only:
        entry = xuat_google_sheet(m)
        url = entry.get("url", "")
        print(f"🟢 Đã xuất Google Sheet Telegram Cockpit: {url}")
        if url:
            m["sheet_url"] = url

    if not args.sheet_only:
        html_text = tao_html(m)
        OUT_HTML.write_text(html_text, encoding="utf-8")
        print(f"🟢 Đã tạo tệp HTML: {OUT_HTML} ({len(html_text):,} ký tự)")


if __name__ == "__main__":
    main()
