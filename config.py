"""
config.py — Cấu hình trung tâm QR ERP
"""
import os, sys, secrets

# ── BASE DIR ──────────────────────────────────────────────────
# BASE_DIR  = nơi LƯU dữ liệu người dùng (projects, db, qr_output...) — ghi được.
# RES_DIR   = nơi chứa tài nguyên ĐÓNG GÓI (templates, static) — chỉ đọc.
# Ở chế độ thường: cả hai = thư mục mã nguồn. Khi đóng gói (PyInstaller onedir):
#   BASE_DIR = thư mục chứa file .exe; RES_DIR = thư mục giải nén tài nguyên (_MEIPASS).
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
    RES_DIR  = getattr(sys, "_MEIPASS", BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RES_DIR  = BASE_DIR

# ── SERVER ────────────────────────────────────────────────────
PORT        = int(os.environ.get("IO_PORT", "8000"))   # run_all.bat đặt IO_PORT=8002
APP_TITLE   = "QR ERP System"
APP_VERSION = "2.1.0"

# ── DIRECTORIES ───────────────────────────────────────────────
PROJECTS_DIR  = os.path.join(BASE_DIR, "projects")
BACKUP_DIR    = os.path.join(PROJECTS_DIR, "backup")
DEL_BAK_DIR   = os.path.join(PROJECTS_DIR, "deleted_backup")
PARQUET_DIR   = os.path.join(BASE_DIR, "parquet")
QR_OUT_DIR    = os.path.join(BASE_DIR, "qr_output")
TEMPLATES_DIR = os.path.join(RES_DIR, "templates")   # tài nguyên đóng gói (chỉ đọc)
STATIC_DIR    = os.path.join(RES_DIR, "static")      # tài nguyên đóng gói (chỉ đọc)
STATIC_DATA   = os.path.join(BASE_DIR, "static_data")  # dữ liệu ghi (tách khỏi static đóng gói)
DB_DIR        = os.path.join(BASE_DIR, "db")
DB_BACKUP_DIR = os.path.join(DB_DIR, "backup")   # sao lưu SQLite (DB là nguồn gốc)
DIST_DIR      = os.path.join(BASE_DIR, "dist")

# ── FILES ─────────────────────────────────────────────────────
DB_FILE         = os.path.join(DB_DIR, "master")
TUNNEL_FILE     = os.path.join(BASE_DIR, "tunnel_url.txt")
ERROR_LOG       = os.path.join(BASE_DIR, "error_log.txt")
SECRET_KEY_FILE = os.path.join(BASE_DIR, ".secret_key")
QR_PRINT_TPL    = os.path.join(TEMPLATES_DIR, "QR_PRINT.xlsx")
QR_PRINT_OUT    = os.path.join(QR_OUT_DIR, "QR_PRINT_generated.xlsx")

# ── SECRET KEY ────────────────────────────────────────────────
def get_secret_key() -> str:
    if os.path.exists(SECRET_KEY_FILE):
        with open(SECRET_KEY_FILE, "r") as f:
            key = f.read().strip()
            if key:
                return key
    key = secrets.token_hex(32)
    with open(SECRET_KEY_FILE, "w") as f:
        f.write(key)
    return key

SECRET_KEY = get_secret_key()

# ── EXCEL ─────────────────────────────────────────────────────
SHEET_NAME  = "QR_STATUS"
HEADER_ROW  = 3   # skiprows=3 -> header o dong 4

# ── COLUMN MAPPING ────────────────────────────────────────────
KNOWN_COLS: dict[str, list[str]] = {
    "PROJECT":     ["PROJECT", "DU AN", "DUAN", "PROJ"],
    "ITEM":        ["ITEM", "MA CK", "ITEM NO", "ASSEMBLY NO", "ASSEMBLY"],
    "CUSTOMER":    ["CUSTOMER", "KHACH HANG", "CLIENT", "CUST"],
    "IMPORT":      ["IMPORT", "NHAP", "NHAP KHO", "IMPORT DATE", "DATE IMPORT", "IN DATE"],
    "EXPORT":      ["EXPORT", "XUAT", "XUAT KHO", "EXPORT DATE", "DATE EXPORT", "OUT DATE"],
    "BLASTING":    ["BLASTING", "PHUN CAT", "PHUN CÁT"],
    "WEIGHT":      ["WEIGHT", "WEIGHT (KG)", "WEIGHT(KG)", "KL", "KHOI LUONG", "W(KG)", "KL(KG)"],
    "QUANTITY":    ["QUANTITY", "Q'TY", "QTY", "SL", "SO LUONG", "Q.TY", "Q TY", "AMOUNT"],
    "DESCRIPTION": ["DESCRIPTION", "MO TA", "DESC", "TEN", "DIEN GIAI"],
    "UNIT":        ["UNIT", "DVT", "DON VI"],
    "SHIPMENT":    ["SHIPMENT", "SHIP", "CHUYEN HANG", "LOT"],
    "SIZE":        ["SIZE", "KICH THUOC", "KT", "DIMENSION"],
    "MATERIAL":    ["MATERIAL", "VAT LIEU", "VL"],
    "DWG":         ["DWG", "DRAWING", "BAN VE", "DRAWING NO"],
    "REMARK":      ["REMARK", "GHI CHU", "NOTE"],
    # Công đoạn xử lý bề mặt (định tuyến Painting/Galvanized) — chuẩn hoá thay cho remark
    "PROCESS":     ["PROCESS", "CÔNG ĐOẠN", "CONG DOAN", "CONGDOAN",
                    "CÔNG ĐOẠN XỬ LÝ", "XU LY BE MAT", "XU LY", "SURFACE",
                    "SURFACE TREATMENT", "ROUTING", "TREATMENT"],
}

COL_DISPLAY_ORDER = [
    "PROJECT", "CUSTOMER", "SHIPMENT", "ITEM", "SIZE",
    "MATERIAL", "DWG", "QUANTITY", "WEIGHT",
    "IMPORT", "EXPORT", "STATUS",
    "DESCRIPTION", "UNIT", "REMARK", "QR_URL",
]

# ── TIMING ────────────────────────────────────────────────────
WATCH_INTERVAL    = 30   # giay -- kiem tra file Excel thay doi (tang tu 5 -> 30)
DASHBOARD_REFRESH = 60   # giay -- fallback reload (adaptive poll xu ly truoc)

# ── LIMITS / RETENTION ───────────────────────────────────────
MAX_BACKUPS_PER_PROJECT = 1                # chi giu 1 ban backup gan nhat moi du an
MAX_DB_BACKUPS          = 7                 # giu 7 ban sao luu SQLite gan nhat (DB la goc)
MAX_LOG_BYTES           = 2 * 1024 * 1024  # xoay vong error_log khi vuot 2MB

# ── INIT DIRS ─────────────────────────────────────────────────
# Chỉ tạo các thư mục GHI ĐƯỢC (templates/static là tài nguyên đóng gói, không tạo)
for _d in [PROJECTS_DIR, BACKUP_DIR, DEL_BAK_DIR, PARQUET_DIR,
           QR_OUT_DIR, STATIC_DATA, DB_DIR, DB_BACKUP_DIR, DIST_DIR]:
    os.makedirs(_d, exist_ok=True)

# ── QR GENERATOR ─────────────────────────────────────────────
from pathlib import Path as _Path

COL_PROJECT  = "PROJECT"
COL_SHIPMENT = "SHIPMENT"
COL_ASSEMBLY = "ITEM"
COL_SIZE     = "SIZE"
COL_MATERIAL = "MATERIAL"
COL_WEIGHT   = "WEIGHT"

STAGES = [
    {"col": "IMPORT", "label": "NHAP KHO"},
    {"col": "EXPORT", "label": "XUAT KHO"},
]

NGROK_DOMAIN_FILE = _Path(TUNNEL_FILE)   # alias for qr_generator.py compat
QR_ZIP_OUT        = os.path.join(QR_OUT_DIR, "QR_cards.zip")

