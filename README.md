# Telegram Cockpit Web (mã nguồn deploy Render)

Web dashboard báo cáo động **toàn bộ tài khoản Telegram** chạy 24/7, đọc dữ
liệu thật từ Google Sheet nguồn qua Service Account. Kho mã này **chỉ chứa mã
nguồn**, không chứa dữ liệu, API key hay bí mật.

## Thành phần

- `telegram_cockpit_web.py` — HTTP server (đọc dữ liệu, cache HTML, `/health`,
  Basic Auth).
- `telegram_cockpit.py` — dựng mô hình dữ liệu và giao diện Telegram Cockpit
  (KPI, biểu đồ, bộ lọc, chi tiết từng tài khoản, tin nhắn 24h, kênh/nhóm/bot,
  ảnh, CSKH).
- `sheet_reports.py` — bản gọn chỉ đọc Google Sheet báo cáo (dựng registry từ
  trang tổng quan `Tong_Quan_Bao_Cao`).
- `requirements-cockpit.txt` — gói Python tối thiểu.

## Cấu hình bắt buộc (đặt trên Render)

| Biến / Secret File | Ý nghĩa |
|---|---|
| Secret File `fb_sheet_sa.json` | Service Account JSON đọc Google Sheet |
| `GOOGLE_CREDENTIALS_FILE` | `/etc/secrets/fb_sheet_sa.json` |
| `TONG_QUAN_SHEET_ID` | ID Google Sheet `Tong_Quan_Bao_Cao` (dựng registry báo cáo) |
| `TELEGRAM_SOURCE_SHEET_ID` | ID Sheet nguồn `Tegegram Organise` |
| `TELEGRAM_COCKPIT_SHEET_URL` | URL Google Sheet `Telegram Cockpit` |
| `TELEGRAM_COCKPIT_USER` / `TELEGRAM_COCKPIT_PASSWORD` | Bảo vệ Basic Auth cho trang `/` |
| `TELEGRAM_COCKPIT_CACHE_SECONDS` | Thời gian cache HTML (mặc định 300 giây) |

`/health` không yêu cầu đăng nhập để UptimeRobot ping giữ dịch vụ thức 24/24.

## Chạy local

```bash
pip install -r requirements-cockpit.txt
set GOOGLE_CREDENTIALS_FILE=...\fb_sheet_sa.json
set TONG_QUAN_SHEET_ID=1PSR0DXpdrrjEjkpmG9YN8cXZpebKtmjo-_x3WM6inno
set TELEGRAM_SOURCE_SHEET_ID=1z9IcXLdYu5vUOAYuHboOR8NyKuJICYETIutU0UA4-U8
set TELEGRAM_COCKPIT_SHEET_URL=https://docs.google.com/spreadsheets/d/144etK-gVLq4cWzAh54BT6_rdng2535PwuVYKNQ1zHhc/edit
python telegram_cockpit_web.py --port 8080
# Mở http://127.0.0.1:8080/
```
