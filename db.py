"""
db.py — SQLite master database
File: db/master
Lưu trữ snapshot tất cả cấu kiện để query nhanh,
không cần đọc lại Excel mỗi lần.

CHANGES v2.2:
  - sync_project_to_db: thay INSERT OR REPLACE bằng UPSERT đúng cách.
    Các trường scan (import_date, export_date, status) KHÔNG bị ghi đè
    nếu DB đang có giá trị — chỉ cập nhật khi Excel có dữ liệu mới hơn.
  - get_kpi: sửa logic đếm imported (EXPORT cũng tính là đã IMPORT).
  - query_items: thêm filter date_from/date_to theo import_date thay vì ref_date
    để lọc chính xác hơn.
"""
import os
import sqlite3
import threading
import pandas as pd
from datetime import datetime
from contextlib import contextmanager
from config import DB_FILE
from ingest import log_error

# ─────────────────────────────────────────────────────────────
# CONNECTION — TÁI DÙNG THEO THREAD
# Mỗi thread giữ 1 kết nối bền (đặt PRAGMA một lần) thay vì mở/đóng + chạy lại 3
# PRAGMA mỗi truy vấn → giảm độ trễ khi quét QR / tải dashboard dày. Mỗi khối
# `with get_conn()` vẫn commit/rollback riêng nên các thao tác KHÔNG lẫn nhau.
# Tự mở lại nếu DB_FILE đổi (vd test trỏ sang DB tạm) để giữ cô lập.
# ─────────────────────────────────────────────────────────────

_pool = threading.local()

def _thread_conn() -> sqlite3.Connection:
    conn = getattr(_pool, "conn", None)
    if conn is None or getattr(_pool, "db_file", None) != DB_FILE:
        if conn is not None:
            try: conn.close()
            except Exception: pass
        conn = sqlite3.connect(DB_FILE, check_same_thread=False, timeout=30)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        # Chờ tối đa 30s nếu DB đang bị khoá (tránh "database is locked" khi
        # watch/scheduler/request ghi đồng thời)
        conn.execute("PRAGMA busy_timeout=30000")
        _pool.conn = conn
        _pool.db_file = DB_FILE
    return conn


@contextmanager
def get_conn():
    conn = _thread_conn()
    try:
        yield conn
        conn.commit()
    except Exception:
        try: conn.rollback()
        except Exception: pass
        raise


# ─────────────────────────────────────────────────────────────
# SCHEMA
# ─────────────────────────────────────────────────────────────

SCHEMA = """
CREATE TABLE IF NOT EXISTS items (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    qr_id       TEXT NOT NULL,
    project     TEXT NOT NULL,
    item        TEXT NOT NULL,
    customer    TEXT,
    shipment    TEXT,
    import_date TEXT,
    export_date TEXT,
    status      TEXT NOT NULL DEFAULT 'PENDING',
    weight      REAL DEFAULT 0,
    quantity    REAL DEFAULT 0,
    unit        TEXT,
    description TEXT,
    remark      TEXT,
    size        TEXT,
    material    TEXT,
    dwg         TEXT,
    ref_date    TEXT,
    src_file    TEXT,
    updated_at  TEXT,
    blasting    TEXT,
    blasting_date TEXT,
    UNIQUE(qr_id)
);

CREATE INDEX IF NOT EXISTS idx_project  ON items(project);
CREATE INDEX IF NOT EXISTS idx_status   ON items(status);
CREATE INDEX IF NOT EXISTS idx_customer ON items(customer);
CREATE INDEX IF NOT EXISTS idx_shipment ON items(shipment);
CREATE INDEX IF NOT EXISTS idx_qr_id      ON items(qr_id);

CREATE TABLE IF NOT EXISTS sync_log (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    project    TEXT NOT NULL,
    synced_at  TEXT NOT NULL,
    row_count  INTEGER DEFAULT 0,
    status     TEXT DEFAULT 'ok',
    message    TEXT
);

-- Phiên đăng nhập (lưu DB để không mất khi restart + nhiều worker dùng chung)
CREATE TABLE IF NOT EXISTS sessions (
    token      TEXT PRIMARY KEY,
    username   TEXT NOT NULL,
    role       TEXT NOT NULL,
    exp        REAL NOT NULL,
    created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_sessions_exp ON sessions(exp);

-- Biên bản bàn giao xuất/nhập: 1 biên bản gom nhiều cấu kiện
CREATE TABLE IF NOT EXISTS handovers (
    handover_no  TEXT PRIMARY KEY,
    kind         TEXT,                       -- 'IMPORT' | 'EXPORT' | '' (chung)
    project      TEXT,
    customer     TEXT,
    shipment     TEXT,
    note         TEXT,
    item_count   INTEGER DEFAULT 0,
    created_by   TEXT,
    created_at   TEXT,
    confirmed    INTEGER DEFAULT 0,          -- 0 chưa, 1 đã quét xác nhận
    confirmed_at TEXT,
    confirmed_by TEXT,
    delivery_date TEXT
);

-- Cấu kiện thuộc từng biên bản
CREATE TABLE IF NOT EXISTS handover_items (
    handover_no TEXT NOT NULL,
    qr_id       TEXT NOT NULL,
    PRIMARY KEY (handover_no, qr_id)
);
CREATE INDEX IF NOT EXISTS idx_ho_items ON handover_items(handover_no);

-- Nhật ký lưu vết (sửa / xóa dòng / xóa dự án) — quy trách nhiệm
CREATE TABLE IF NOT EXISTS audit_log (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    ts        TEXT NOT NULL,
    username  TEXT,
    action    TEXT NOT NULL,     -- edit_item | delete_items | delete_project | confirm_handover
    target    TEXT,              -- qr_id / project / handover_no
    detail    TEXT
);
CREATE INDEX IF NOT EXISTS idx_audit_ts ON audit_log(id DESC);

-- Nhật ký thay đổi cho realtime (SSE/poll). Lưu DB để dùng chung giữa nhiều
-- worker và bền qua restart (trước đây để trong RAM 1 tiến trình).
CREATE TABLE IF NOT EXISTS changes (
    seq    INTEGER PRIMARY KEY AUTOINCREMENT,
    ctype  TEXT NOT NULL,        -- 'item' | 'delete' | 'reload'
    qr_id  TEXT,
    ids    TEXT,                 -- JSON list khi xoá nhiều
    ts     REAL NOT NULL
);

-- Hàng đợi DUYỆT GHI ĐÈ khi upload lại 1 dự án (ô gốc đã có giá trị, file mới
-- khác). Chờ người có quyền 'overwrite' duyệt từng nội dung một rồi mới ghi vào
-- file Excel gốc. Mỗi lần upload sinh 1 token gom các xung đột của lần đó.
CREATE TABLE IF NOT EXISTS upload_staging (
    token      TEXT NOT NULL,
    project    TEXT NOT NULL,
    qr_id      TEXT NOT NULL,
    colkey     TEXT NOT NULL,     -- khoá cột nội bộ (canonical hoặc RAW:<HEADER>)
    col        TEXT,              -- tên cột hiển thị
    old_value  TEXT,
    new_value  TEXT,
    created_at REAL NOT NULL,
    PRIMARY KEY (token, qr_id, colkey)
);
CREATE INDEX IF NOT EXISTS idx_staging_token ON upload_staging(token);

-- Chống DÙNG LẠI token chuyển giao SSO: mỗi 'jti' chỉ tiêu thụ được 1 lần.
CREATE TABLE IF NOT EXISTS sso_jti (
    jti TEXT PRIMARY KEY,
    exp REAL NOT NULL
);

-- ══════════════════════════════════════════════════════════════
-- MODULE PRODUCTION — bảng độc lập (v2.5)
-- Quản lý sản xuất: start→fitup→welding→shop_out + QC tích hợp
-- ══════════════════════════════════════════════════════════════
CREATE TABLE IF NOT EXISTS production_items (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    qr_id         TEXT NOT NULL,
    project       TEXT NOT NULL DEFAULT '',
    customer      TEXT DEFAULT '',
    item          TEXT NOT NULL DEFAULT '',
    shipment      TEXT DEFAULT '',
    quantity      REAL DEFAULT 1,
    weight        REAL DEFAULT 0,
    unit          TEXT DEFAULT '',
    size          TEXT DEFAULT '',
    material      TEXT DEFAULT '',
    dwg           TEXT DEFAULT '',
    description   TEXT DEFAULT '',
    remark        TEXT DEFAULT '',
    status        TEXT DEFAULT 'PENDING',
    import_date   TEXT DEFAULT '',
    export_date   TEXT DEFAULT '',
    delivery      TEXT DEFAULT '',
    handover_no   TEXT DEFAULT '',
    packing_no    TEXT DEFAULT '',
    packing_date  TEXT DEFAULT '',
    date_start    TEXT DEFAULT '',
    date_fitup    TEXT DEFAULT '',
    date_welding  TEXT DEFAULT '',
    date_shop_out TEXT DEFAULT '',
    plan_date     TEXT DEFAULT '',
    actual_date   TEXT DEFAULT '',
    progress_pct  REAL DEFAULT 0,
    prod_stage    TEXT DEFAULT '',
    prod_note     TEXT DEFAULT '',
    qc_status     TEXT DEFAULT '',
    qc_date       TEXT DEFAULT '',
    qc_note       TEXT DEFAULT '',
    qc_by         TEXT DEFAULT '',
    ref_date      TEXT DEFAULT '',
    src_file      TEXT DEFAULT '',
    updated_at    TEXT DEFAULT '',
    blasting      TEXT DEFAULT '',
    blasting_date TEXT DEFAULT '',
    UNIQUE(qr_id)
);
CREATE INDEX IF NOT EXISTS idx_prod_project  ON production_items(project);
CREATE INDEX IF NOT EXISTS idx_prod_status   ON production_items(status);
CREATE INDEX IF NOT EXISTS idx_prod_customer ON production_items(customer);
CREATE INDEX IF NOT EXISTS idx_prod_qr       ON production_items(qr_id);
CREATE INDEX IF NOT EXISTS idx_prod_qc       ON production_items(qc_status);

-- ══════════════════════════════════════════════════════════════
-- MODULE PAINTING — bảng độc lập (v2.5)
-- Quản lý sơn: cả cấu kiện nội bộ lẫn khách hàng ngoài
-- ══════════════════════════════════════════════════════════════
CREATE TABLE IF NOT EXISTS painting_items (
    id                 INTEGER PRIMARY KEY AUTOINCREMENT,
    qr_id              TEXT NOT NULL,
    project            TEXT NOT NULL DEFAULT '',
    customer           TEXT DEFAULT '',
    item               TEXT NOT NULL DEFAULT '',
    shipment           TEXT DEFAULT '',
    quantity           REAL DEFAULT 1,
    weight             REAL DEFAULT 0,
    unit               TEXT DEFAULT '',
    size               TEXT DEFAULT '',
    material           TEXT DEFAULT '',
    description        TEXT DEFAULT '',
    remark             TEXT DEFAULT '',
    status             TEXT DEFAULT 'PENDING',
    import_date        TEXT DEFAULT '',
    export_date        TEXT DEFAULT '',
    delivery           TEXT DEFAULT '',
    handover_no        TEXT DEFAULT '',
    packing_no         TEXT DEFAULT '',
    packing_date       TEXT DEFAULT '',
    color_code         TEXT DEFAULT '',
    paint_system       TEXT DEFAULT '',
    paint_date         TEXT DEFAULT '',
    dry_film_thickness TEXT DEFAULT '',
    paint_note         TEXT DEFAULT '',
    qc_status          TEXT DEFAULT '',
    qc_date            TEXT DEFAULT '',
    qc_note            TEXT DEFAULT '',
    qc_by              TEXT DEFAULT '',
    ref_date           TEXT DEFAULT '',
    src_file           TEXT DEFAULT '',
    updated_at         TEXT DEFAULT '',
    blasting           TEXT DEFAULT '',
    blasting_date      TEXT DEFAULT '',
    UNIQUE(qr_id)
);
CREATE INDEX IF NOT EXISTS idx_paint_project  ON painting_items(project);
CREATE INDEX IF NOT EXISTS idx_paint_status   ON painting_items(status);
CREATE INDEX IF NOT EXISTS idx_paint_customer ON painting_items(customer);
CREATE INDEX IF NOT EXISTS idx_paint_qr       ON painting_items(qr_id);
CREATE INDEX IF NOT EXISTS idx_paint_qc       ON painting_items(qc_status);
"""


# Các cột bổ sung cho bảng items (thêm dần qua migration, không mất dữ liệu cũ)
_ITEMS_EXTRA_COLS = {
    "remark":      "TEXT",
    "delivery":    "TEXT",   # ngày bàn giao (do quét QR biên bản cập nhật)
    "handover_no": "TEXT",   # biên bản bàn giao gần nhất của cấu kiện
    "packing_no":  "TEXT",   # = số biên bản khi xác nhận bàn giao

    # ── Blasting columns ─────────────────────────────────────
    "blasting":      "TEXT",
    "blasting_date": "TEXT",

    # ── Module Sản xuất ──────────────────────────────────────
    "plan_date":    "TEXT",  # ngày kế hoạch hoàn thành
    "actual_date":  "TEXT",  # ngày thực tế hoàn thành
    "progress_pct": "REAL",  # % hoàn thành (0–100)
    "prod_stage":   "TEXT",  # công đoạn hiện tại (cắt/hàn/sơn/lắp ráp...)
    "prod_note":    "TEXT",  # ghi chú tiến độ sản xuất
    # ── Công đoạn chi tiết (v2.4.1) ─────────────────────────
    "date_start":   "TEXT",  # ngày bắt đầu sản xuất
    "date_fitup":   "TEXT",  # ngày hoàn thành fit-up
    "date_welding": "TEXT",  # ngày hoàn thành welding
    "date_shop_out":"TEXT",  # ngày shop out (xuất xưởng)

    # ── Module QC ────────────────────────────────────────────
    "qc_status":    "TEXT",  # PASS | FAIL | PENDING
    "qc_date":      "TEXT",  # ngày kiểm tra QC
    "qc_note":      "TEXT",  # ghi chú lỗi / nội dung kiểm tra
    "qc_by":        "TEXT",  # người kiểm tra
}


# Tập cột DÙNG CHUNG mà các truy vấn liên bảng (UNION handover/dashboard,
# create_handover, handover_item_rows...) tham chiếu trên CẢ 3 bảng module.
# Bảo đảm chúng luôn tồn tại để không bao giờ gặp 'no such column' khi thêm
# tính năng mới (blasting, packing...) mà schema chưa kịp đồng bộ.
_CROSS_TABLE_COLS = {
    "customer": "TEXT", "shipment": "TEXT",
    "import_date": "TEXT", "export_date": "TEXT",
    "delivery": "TEXT", "handover_no": "TEXT", "packing_no": "TEXT",
    "packing_date": "TEXT",   # ngày đóng kiện (xác nhận qua quét QR tại hiện trường)
    "process": "TEXT",        # Công đoạn xử lý bề mặt: 'Painting' | 'Galvanized' (định tuyến)
    "ref_date": "TEXT", "src_file": "TEXT", "updated_at": "TEXT",
    "dwg": "TEXT", "remark": "TEXT", "description": "TEXT",
    "size": "TEXT", "material": "TEXT", "unit": "TEXT",
    "weight": "REAL", "quantity": "REAL", "status": "TEXT",
    "qc_status": "TEXT", "qc_date": "TEXT", "qc_note": "TEXT", "qc_by": "TEXT",
    "blasting": "TEXT", "blasting_date": "TEXT",
}


def _ensure_columns(conn, table: str, cols: dict):
    """Thêm các cột còn thiếu vào `table` (idempotent, an toàn, giữ nguyên dữ liệu)."""
    existing = {r[1] for r in conn.execute(f"PRAGMA table_info({table})")}
    for col, typ in cols.items():
        if col not in existing:
            try:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {typ}")
            except Exception as e:
                log_error(f"ensure_col_{table}_{col}", e)


def _migrate(conn):
    """Thêm cột còn thiếu (idempotent) — bảo đảm MỌI cột mà truy vấn tham chiếu đều
    tồn tại trên cả 3 bảng module. Tránh lớp lỗi 'no such column' (blasting,
    description...) tái diễn mỗi khi bổ sung tính năng mà chưa đồng bộ schema."""
    # items: tập cột mở rộng đầy đủ (sản xuất + QC + blasting + bàn giao...)
    _ensure_columns(conn, "items", _ITEMS_EXTRA_COLS)
    # Cả 3 bảng module: đủ tập cột dùng chung giữa các truy vấn liên bảng.
    for _t in ("items", "production_items", "painting_items"):
        _ensure_columns(conn, _t, _CROSS_TABLE_COLS)

    # Index cho cột mới — tạo SAU khi cột đã tồn tại (tránh lỗi DB cũ)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_qc_status  ON items(qc_status)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_prod_stage ON items(prod_stage)")

    # Backfill Công đoạn (process) từ remark/description cho dữ liệu cũ (idempotent).
    # Chỉ điền khi process đang TRỐNG; chuẩn hoá về 'Painting' | 'Galvanized'.
    for _t in ("items", "production_items", "painting_items"):
        try:
            conn.execute(f"""
                UPDATE {_t} SET process = CASE
                    WHEN lower(COALESCE(remark,'')||' '||COALESCE(description,'')) LIKE '%paint%'
                      OR lower(COALESCE(remark,'')||' '||COALESCE(description,'')) LIKE '%sơn%'
                      OR lower(COALESCE(remark,'')||' '||COALESCE(description,'')) LIKE '%son%'
                      THEN 'Painting'
                    WHEN lower(COALESCE(remark,'')||' '||COALESCE(description,'')) LIKE '%galvan%'
                      OR lower(COALESCE(remark,'')||' '||COALESCE(description,'')) LIKE '%mạ%'
                      THEN 'Galvanized'
                    ELSE process END
                WHERE COALESCE(process,'') = ''
            """)
        except Exception as e:
            log_error(f"backfill_process_{_t}", e)


def backfill_consistency(conn):
    """Tự lành dữ liệu (idempotent, gọi lúc khởi động): điền `ref_date` còn TRỐNG
    từ ngày Xuất/Blasting/Nhập để bộ lọc theo ngày & biểu đồ theo tháng không bỏ
    sót cấu kiện. KHÔNG đụng `status` → giữ nguyên WAITING/PACKING và trạng thái
    do quét QR sinh ra."""
    for t in ("items", "production_items", "painting_items"):
        try:
            conn.execute(f"""
                UPDATE {t}
                   SET ref_date = substr(
                        COALESCE(NULLIF(export_date,   ''),
                                 NULLIF(blasting_date, ''),
                                 NULLIF(import_date,   '')), 1, 10)
                 WHERE COALESCE(ref_date, '') = ''
                   AND COALESCE(NULLIF(export_date,   ''),
                                NULLIF(blasting_date, ''),
                                NULLIF(import_date,   '')) IS NOT NULL
            """)
        except Exception as e:
            log_error(f"backfill_ref_{t}", e)


# ─────────────────────────────────────────────────────────────
# ĐỒNG NHẤT DỮ LIỆU LIÊN BẢNG (consistency layer)
# Một cấu kiện (qr_id) có thể tồn tại đồng thời ở nhiều bảng module (vd: vừa ở
# production_items vừa ở painting_items khi định tuyến). Các trường METADATA DÙNG
# CHUNG (mô tả vật lý của cấu kiện) PHẢI giống nhau ở mọi bảng. Ngày/Trạng thái/QC
# KHÔNG dùng chung — mỗi module có vòng đời riêng (production vs painting vs mạ).
# ─────────────────────────────────────────────────────────────

# Các cột mô tả VẬT LÝ của cấu kiện → phải đồng nhất giữa các bảng cho cùng qr_id.
# (project/item là định danh nằm trong qr_id nên luôn bằng nhau → không cần liệt kê.)
SHARED_META_COLS = [
    "customer", "shipment", "weight", "quantity",
    "unit", "size", "material", "dwg", "description", "remark",
]

_ALL_MODULE_TABLES = ("production_items", "painting_items", "items")
# Thứ tự ưu tiên khi updated_at BẰNG NHAU: production là nguồn upload gốc của
# metadata vật lý → ưu tiên cao nhất, rồi painting, rồi items.
_TABLE_PRIORITY = {"production_items": 2, "painting_items": 1, "items": 0}


def reconcile_metadata(conn, qr_ids=None, prefer_table: str = None) -> int:
    """Đồng nhất METADATA DÙNG CHUNG giữa các bảng cho mỗi qr_id tồn tại ở >1 bảng.

    - Chọn 1 dòng LÀM CHUẨN: `prefer_table` nếu được chỉ định & có dòng (dùng khi
      người dùng vừa sửa ở 1 module → lan giá trị đó sang các bảng khác); ngược lại
      lấy dòng có `updated_at` MỚI NHẤT (tie-break theo _TABLE_PRIORITY) → tránh đè
      mất chỉnh sửa gần đây.
    - Chỉ ghi đè khi giá trị CHUẨN khác & KHÔNG rỗng (không bao giờ xoá dữ liệu sẵn
      có bằng ô trống). KHÔNG đụng ngày/trạng thái/QC.
    Trả về số ô (field) đã đồng nhất."""
    if qr_ids is None:
        from collections import Counter
        cnt = Counter()
        for t in _ALL_MODULE_TABLES:
            try:
                for (q,) in conn.execute(f"SELECT qr_id FROM {t}"):
                    if q:
                        cnt[q] += 1
            except Exception:
                pass
        targets = [q for q, n in cnt.items() if n > 1]
    else:
        targets = [q for q in qr_ids if q]

    fixed = 0
    for q in targets:
        rows = {}
        for t in _ALL_MODULE_TABLES:
            try:
                r = conn.execute(f"SELECT * FROM {t} WHERE qr_id=?", (q,)).fetchone()
            except Exception:
                r = None
            if r:
                rows[t] = dict(r)
        if len(rows) < 2:
            continue
        if prefer_table and prefer_table in rows:
            auth_t = prefer_table
        else:
            auth_t = max(rows, key=lambda t: (str(rows[t].get("updated_at") or ""),
                                              _TABLE_PRIORITY.get(t, 0)))
        # Giá trị CHUẨN cho từng trường: ưu tiên dòng 'auth'; nếu auth RỖNG thì lấy
        # giá trị KHÁC RỖNG đầu tiên theo thứ tự ưu tiên bảng (ĐIỀN ô trống) — không
        # bao giờ ghi đè giá trị tốt bằng ô trống. Sau đó đặt MỌI bảng về giá trị này.
        order_tables = sorted(rows.keys(),
                              key=lambda t: (t != auth_t, -_TABLE_PRIORITY.get(t, 0)))
        for col in SHARED_META_COLS:
            unified = ""
            for t in order_tables:
                v = rows[t].get(col)
                if v is not None and str(v).strip() != "":
                    unified = v
                    break
            if str(unified).strip() == "":
                continue                          # không bảng nào có giá trị → bỏ qua
            for t in rows:
                if str(rows[t].get(col) or "") != str(unified):
                    try:
                        conn.execute(f"UPDATE {t} SET {col}=? WHERE qr_id=?", (unified, q))
                        fixed += 1
                    except Exception as e:
                        log_error(f"reconcile_{t}", e)
    return fixed


def consistency_report() -> dict:
    """CHẨN ĐOÁN (không sửa): liệt kê qr_id nằm ở nhiều bảng và các trường metadata
    dùng chung đang LỆCH giữa các bảng. Dùng cho endpoint admin."""
    with get_conn() as conn:
        present = {}
        for t in _ALL_MODULE_TABLES:
            try:
                for (q,) in conn.execute(f"SELECT qr_id FROM {t}"):
                    present.setdefault(q, []).append(t)
            except Exception:
                pass
        multi = {q: ts for q, ts in present.items() if len(ts) > 1}
        diffs = []
        for q, ts in multi.items():
            rows = {t: dict(conn.execute(f"SELECT * FROM {t} WHERE qr_id=?", (q,)).fetchone())
                    for t in ts}
            for col in SHARED_META_COLS:
                vals = {t: str(rows[t].get(col) or "").strip() for t in ts}
                if len({v for v in vals.values()}) > 1:
                    diffs.append({"qr_id": q, "field": col, "values": vals})
    return {"multi_table": len(multi), "divergences": len(diffs),
            "detail": diffs[:200]}


# ─────────────────────────────────────────────────────────────
# MODULE TABLE HELPERS  (v2.5)
# ─────────────────────────────────────────────────────────────

# Map tên module → tên bảng DB
_MODULE_TABLES = {
    "production": "production_items",
    "painting":   "painting_items",
    "warehouse":  "items",
    "handover":   "items",   # handover dùng chung items
}

def get_module_table(module: str) -> str:
    """Trả về tên bảng DB tương ứng với module. Default = 'items'."""
    return _MODULE_TABLES.get(module, "items")


def _migrate_to_module_tables(conn):
    """
    Chạy 1 lần khi nâng cấp lên v2.5: copy dữ liệu từ bảng items
    sang production_items nếu production_items còn rỗng.
    Painting bắt đầu rỗng (dữ liệu sơn nhập mới từ đầu).
    """
    count = conn.execute("SELECT COUNT(*) FROM production_items").fetchone()[0]
    if count > 0:
        return  # đã migrate rồi

    # Copy toàn bộ items → production_items (giữ nguyên mọi cột)
    common_cols = [
        "qr_id", "project", "customer", "item", "shipment",
        "quantity", "weight", "unit", "size", "material", "dwg", "remark",
        "status", "import_date", "export_date", "delivery",
        "handover_no", "packing_no",
        "date_start", "date_fitup", "date_welding", "date_shop_out",
        "plan_date", "actual_date", "progress_pct", "prod_stage", "prod_note",
        "qc_status", "qc_date", "qc_note", "qc_by",
        "ref_date", "src_file", "updated_at",
    ]
    # Kiểm tra cột nào thực sự tồn tại trong items (tránh lỗi cột chưa migrate)
    existing_items = {r[1] for r in conn.execute("PRAGMA table_info(items)")}
    cols = [c for c in common_cols if c in existing_items]
    col_str = ", ".join(cols)

    conn.execute(f"""
        INSERT OR IGNORE INTO production_items ({col_str})
        SELECT {col_str} FROM items
    """)
    n = conn.execute("SELECT COUNT(*) FROM production_items").fetchone()[0]
    print(f"[DB v2.5] Migrated {n} rows: items → production_items")


def sync_module_to_db(
    module: str,
    project_name: str,
    df,
    force_dates: bool = False,
) -> int:
    """
    Đồng bộ DataFrame vào bảng của module tương ứng.
    Dùng cùng logic UPSERT 'scan thắng' như sync_project_to_db.
    """
    import pandas as pd
    tbl = get_module_table(module)
    if tbl == "items":
        return sync_project_to_db(project_name, df, force_dates)

    if df.empty:
        return 0

    def _g(row, col, default=""):
        v = row.get(col, default)
        return "" if (v is None or str(v).strip().lower() in ("nan", "none", "nat", "")) else str(v).strip()

    def _f(row, col):
        try:
            v = float(str(row.get(col, 0)).replace(",", ""))
            return v if v == v else 0.0
        except Exception:
            return 0.0

    now = datetime.now().isoformat()

    # Cột chung cho cả 2 module mới
    base_cols = [
        "qr_id", "project", "customer", "item", "shipment",
        "quantity", "weight", "unit", "size", "material", "remark",
        "status", "import_date", "export_date",
        "ref_date", "src_file", "updated_at",
        "blasting", "blasting_date",
    ]

    # Cột đặc thù painting
    paint_extra = ["color_code", "paint_system", "paint_date",
                   "dry_film_thickness", "paint_note"]
    # Cột đặc thù production
    prod_extra  = ["date_start", "date_fitup", "date_welding", "date_shop_out",
                   "plan_date", "actual_date", "progress_pct", "prod_stage",
                   "prod_note", "dwg"]

    extra_cols = paint_extra if module == "painting" else prod_extra
    all_cols   = base_cols + extra_cols
    col_str    = ", ".join(all_cols)
    placeholder = ", ".join(["?"] * len(all_cols))

    rows = []
    for _, row in df.iterrows():
        base_vals = [
            _g(row, "QR_ID") or _g(row, "__qr_id__"),
            _g(row, "PROJECT"),
            _g(row, "CUSTOMER"),
            _g(row, "ITEM"),
            _g(row, "SHIPMENT"),
            _f(row, "QUANTITY"),
            _f(row, "WEIGHT"),
            _g(row, "UNIT"),
            _g(row, "SIZE"),
            _g(row, "MATERIAL"),
            _g(row, "REMARK"),
            _g(row, "STATUS", "PENDING"),
            _g(row, "IMPORT"),
            _g(row, "EXPORT"),
            _g(row, "ref_date") or _g(row, "_ref_date"),
            project_name,
            now,
            _g(row, "BLASTING"),
            _g(row, "BLASTING_DATE"),
        ]
        if module == "painting":
            extra_vals = [
                _g(row, "COLOR_CODE"),
                _g(row, "PAINT_SYSTEM"),
                _g(row, "PAINT_DATE"),
                _g(row, "DFT") or _g(row, "DRY_FILM_THICKNESS"),
                _g(row, "PAINT_NOTE"),
            ]
        else:
            extra_vals = [
                _g(row, "DATE_START"),
                _g(row, "DATE_FITUP"),
                _g(row, "DATE_WELDING"),
                _g(row, "DATE_SHOP_OUT"),
                _g(row, "PLAN_DATE"),
                _g(row, "ACTUAL_DATE"),
                _f(row, "PROGRESS_PCT"),
                _g(row, "PROD_STAGE"),
                _g(row, "PROD_NOTE"),
                _g(row, "DWG"),
            ]
        rows.append(tuple(base_vals + extra_vals))

    # Cột metadata luôn cập nhật từ Excel
    meta_update = """
        project     = excluded.project,
        customer    = excluded.customer,
        item        = excluded.item,
        shipment    = excluded.shipment,
        weight      = excluded.weight,
        quantity    = excluded.quantity,
        unit        = excluded.unit,
        src_file    = excluded.src_file,
        updated_at  = excluded.updated_at,
        blasting    = excluded.blasting
    """

    if force_dates:
        date_update = """
        , import_date = excluded.import_date
        , export_date = excluded.export_date
        , blasting_date = excluded.blasting_date
        """
    else:
        date_update = f"""
        , import_date = CASE
            WHEN excluded.import_date != '' AND
                 (COALESCE({tbl}.import_date,'') = '')
            THEN excluded.import_date ELSE {tbl}.import_date END
        , export_date = CASE
            WHEN excluded.export_date != '' AND
                 (COALESCE({tbl}.export_date,'') = '')
            THEN excluded.export_date ELSE {tbl}.export_date END
        , blasting_date = CASE
            WHEN excluded.blasting_date != '' AND
                 (COALESCE({tbl}.blasting_date,'') = '')
            THEN excluded.blasting_date ELSE {tbl}.blasting_date END
        """

    with get_conn() as conn:
        conn.executemany(f"""
            INSERT INTO {tbl} ({col_str})
            VALUES ({placeholder})
            ON CONFLICT(qr_id) DO UPDATE SET
                {meta_update}
                {date_update}
        """, rows)

        # Cập nhật status từ ngày
        conn.execute(f"""
            UPDATE {tbl} SET status = CASE
                WHEN COALESCE(export_date,'') != '' THEN 'EXPORT'
                WHEN COALESCE(blasting_date,'') != '' THEN 'BLASTING'
                WHEN COALESCE(import_date,'') != '' THEN 'IMPORT'
                ELSE 'PENDING' END
            WHERE project = ?
        """, (project_name,))

        conn.execute("""
            INSERT INTO sync_log (project, synced_at, row_count, status)
            VALUES (?, ?, ?, 'ok')
        """, (f"{module}:{project_name}", now, len(rows)))

    return len(rows)


def query_module_items(
    module: str,
    project:   str = "",
    customer:  str = "",
    shipment:  str = "",
    status:    str = "",
    date_from: str = "",
    date_to:   str = "",
    stage:     str = "",
) -> list[dict]:
    """Query items từ bảng đúng theo module, với các bộ lọc."""
    tbl = get_module_table(module)
    clauses, params = [], []

    if project:
        clauses.append("project = ?");  params.append(project)
    if customer:
        clauses.append("customer = ?"); params.append(customer)
    if shipment:
        clauses.append("shipment = ?"); params.append(shipment)
    if status and status != "ALL":
        if status == "IMPORT":
            clauses.append("status IN ('IMPORT','EXPORT')")
        else:
            clauses.append("status = ?"); params.append(status)
    if date_from:
        clauses.append("ref_date != '' AND substr(ref_date,1,10) >= ?")
        params.append(date_from[:10])
    if date_to:
        clauses.append("ref_date != '' AND substr(ref_date,1,10) <= ?")
        params.append(date_to[:10])
    # Filter công đoạn (chỉ production)
    if stage and tbl == "production_items":
        clauses.append("prod_stage = ?"); params.append(stage)

    if module == "handover":
        cond = (" AND " + " AND ".join(clauses)) if clauses else ""
        sql = f"""
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM production_items 
            WHERE qr_id NOT IN (SELECT qr_id FROM painting_items)
              AND qr_id NOT IN (SELECT qr_id FROM items)
              {cond}
            UNION ALL
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   '' AS dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM painting_items
            WHERE 1=1 {cond}
            UNION ALL
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM items
            WHERE qr_id NOT IN (SELECT qr_id FROM painting_items) {cond}
            ORDER BY project, item
        """
        params = params + params + params
    else:
        where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        sql   = f"SELECT * FROM {tbl} {where} ORDER BY project, item"

    with get_conn() as conn:
        rows = conn.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


def get_module_distinct(module: str, field: str) -> list[str]:
    """Lấy giá trị duy nhất của 1 trường trong bảng của module."""
    tbl     = get_module_table(module)
    allowed = {"project", "customer", "shipment", "status", "unit",
               "prod_stage", "color_code", "paint_system"}
    if field not in allowed:
        return []
    with get_conn() as conn:
        rows = conn.execute(
            f"SELECT DISTINCT {field} FROM {tbl} "
            f"WHERE {field} IS NOT NULL AND {field} != '' ORDER BY {field}"
        ).fetchall()
    return [r[0] for r in rows]


def get_module_kpi(rows: list[dict], module: str) -> dict:
    """Tính KPI phù hợp với từng module."""
    total    = len(rows)
    exported = sum(1 for r in rows if r.get("status") == "EXPORT")
    imported = sum(1 for r in rows if r.get("status") in ("IMPORT","EXPORT"))
    pending  = sum(1 for r in rows if r.get("status") == "PENDING")
    total_w  = sum(r.get("weight")   or 0 for r in rows)
    total_q  = sum(r.get("quantity") or 0 for r in rows)

    if total_w >= 1000:
        weight_display, weight_unit = round(total_w / 1000, 2), "T"
    else:
        weight_display, weight_unit = round(total_w, 1), "kg"

    base = {
        "total": total, "imported": imported, "exported": exported,
        "pending": pending, "total_qty": round(total_q, 2),
        "total_weight": weight_display, "weight_unit": weight_unit,
        "progress_pct": round(exported / max(total, 1) * 100, 1),
    }

    if module == "production":
        qc_pass    = sum(1 for r in rows if r.get("qc_status") == "PASS")
        qc_fail    = sum(1 for r in rows if r.get("qc_status") == "FAIL")
        qc_pending = total - qc_pass - qc_fail
        # Stage progress
        stage_done = sum(1 for r in rows if r.get("date_shop_out"))
        avg_pct    = (sum(r.get("progress_pct") or 0 for r in rows) / max(total, 1))
        base.update({
            "qc_pass": qc_pass, "qc_fail": qc_fail, "qc_pending": qc_pending,
            "stage_done": stage_done, "avg_progress": round(avg_pct, 1),
        })
    elif module == "painting":
        qc_pass    = sum(1 for r in rows if r.get("qc_status") == "PASS")
        qc_fail    = sum(1 for r in rows if r.get("qc_status") == "FAIL")
        qc_pending = total - qc_pass - qc_fail
        base.update({
            "qc_pass": qc_pass, "qc_fail": qc_fail, "qc_pending": qc_pending,
        })

    return base




# ─────────────────────────────────────────────────────────────
# SESSIONS (token đăng nhập, lưu bền trong SQLite)
# ─────────────────────────────────────────────────────────────

def session_create(token: str, username: str, role: str, exp: float):
    with get_conn() as conn:
        conn.execute(
            "INSERT OR REPLACE INTO sessions (token, username, role, exp, created_at) "
            "VALUES (?,?,?,?,?)",
            (token, username, role, exp, datetime.now().isoformat()),
        )


def session_get(token: str) -> dict | None:
    if not token:
        return None
    import time as _t
    with get_conn() as conn:
        row = conn.execute(
            "SELECT username, role, exp FROM sessions WHERE token=?", (token,)
        ).fetchone()
        if not row:
            return None
        if row["exp"] <= _t.time():
            conn.execute("DELETE FROM sessions WHERE token=?", (token,))
            return None
    return {"username": row["username"], "role": row["role"], "exp": row["exp"]}


def session_delete(token: str):
    if not token:
        return
    with get_conn() as conn:
        conn.execute("DELETE FROM sessions WHERE token=?", (token,))


def session_cleanup():
    """Xoá các phiên đã hết hạn."""
    import time as _t
    with get_conn() as conn:
        conn.execute("DELETE FROM sessions WHERE exp <= ?", (_t.time(),))


def session_clear_all():
    """Xoá TẤT CẢ phiên — gọi khi server khởi động để bắt buộc đăng nhập lại."""
    try:
        with get_conn() as conn:
            conn.execute("DELETE FROM sessions")
    except Exception:
        pass


def init_db():
    """Khởi tạo schema nếu chưa có + migrate cột mới + migrate sang bảng module
    + tự lành ref_date còn trống (idempotent)."""
    with get_conn() as conn:
        conn.executescript(SCHEMA)
        _migrate(conn)
        _migrate_to_module_tables(conn)
        backfill_consistency(conn)
        reconcile_metadata(conn)   # đồng nhất metadata dùng chung giữa các bảng


def backup_db(keep: int = None) -> str:
    """Sao lưu SQLite AN TOÀN bằng Online Backup API (chạy được khi DB đang mở/WAL,
    không cần dừng server). Lưu db/backup/master_YYYYMMDD_HHMMSS.db, giữ `keep` bản
    gần nhất. DB là NGUỒN GỐC vận hành nên cần được sao lưu định kỳ + lúc khởi động."""
    import glob
    from config import DB_BACKUP_DIR, MAX_DB_BACKUPS
    if keep is None:
        keep = MAX_DB_BACKUPS
    if not os.path.exists(DB_FILE):
        return ""
    os.makedirs(DB_BACKUP_DIR, exist_ok=True)
    ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(DB_BACKUP_DIR, f"master_{ts}.db")
    try:
        src = sqlite3.connect(DB_FILE, timeout=30)
        try:
            bck = sqlite3.connect(dst)
            try:
                src.backup(bck)          # sao chép nhất quán toàn bộ trang DB
            finally:
                bck.close()
        finally:
            src.close()
    except Exception as e:
        log_error("backup_db", e)
        return ""
    # Prune: chỉ giữ N bản gần nhất (tên có timestamp → sort giảm dần = mới trước)
    try:
        files = sorted(glob.glob(os.path.join(DB_BACKUP_DIR, "master_*.db")), reverse=True)
        for old in files[max(keep, 0):]:
            try: os.remove(old)
            except Exception: pass
    except Exception:
        pass
    return dst


# ─────────────────────────────────────────────────────────────
# HANDOVER (Biên bản bàn giao)
# ─────────────────────────────────────────────────────────────

def audit(username: str, action: str, target: str = "", detail: str = ""):
    """Ghi 1 dòng nhật ký lưu vết."""
    try:
        with get_conn() as conn:
            conn.execute(
                "INSERT INTO audit_log (ts, username, action, target, detail) "
                "VALUES (?,?,?,?,?)",
                (datetime.now().isoformat(timespec="seconds"),
                 username or "", action, target, detail))
    except Exception as e:
        log_error("audit", e)


def get_audit(limit: int = 200) -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT ts, username, action, target, detail FROM audit_log "
            "ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
    return [dict(r) for r in rows]


def handover_create(qr_ids: list[str], *, kind="", project="",
                    customer="", shipment="", note="", created_by="") -> str:
    """Tạo biên bản + cấp SỐ DUY NHẤT (atomically) + gắn cấu kiện.

    Trả về số biên bản (BBG-YYYYMMDD-NNN). Cấp số trong cùng transaction và
    thử lại nếu trùng (chống đua khi nhiều người tạo cùng lúc).
    """
    qr_ids = [q for q in dict.fromkeys(qr_ids) if q]  # bỏ trùng, giữ thứ tự
    now = datetime.now().isoformat(timespec="seconds")
    today = datetime.now().strftime("%Y%m%d")
    prefix = f"BBG-{today}-"
    with get_conn() as conn:
        handover_no = None
        for _ in range(100):
            row = conn.execute(
                "SELECT handover_no FROM handovers WHERE handover_no LIKE ? "
                "ORDER BY handover_no DESC LIMIT 1", (prefix + "%",)).fetchone()
            seq = 1
            if row and row[0]:
                try: seq = int(row[0].rsplit("-", 1)[1]) + 1
                except Exception: seq = 1
            cand = f"{prefix}{seq:03d}"
            try:
                conn.execute(
                    "INSERT INTO handovers "
                    "(handover_no, kind, project, customer, shipment, note, "
                    " item_count, created_by, created_at, confirmed) "
                    "VALUES (?,?,?,?,?,?,?,?,?,0)",
                    (cand, kind, project, customer, shipment, note,
                     len(qr_ids), created_by, now))
                handover_no = cand
                break
            except sqlite3.IntegrityError:
                continue   # số bị chiếm → thử số kế tiếp
        if not handover_no:
            raise RuntimeError("Không cấp được số biên bản duy nhất.")
        conn.executemany(
            "INSERT OR IGNORE INTO handover_items (handover_no, qr_id) VALUES (?,?)",
            [(handover_no, q) for q in qr_ids])
    return handover_no


# Cột được phép sửa (KHÓA project & item — định danh cấu kiện)
EDITABLE_COLS = {
    "customer", "shipment", "import_date", "export_date", "weight", "quantity",
    "unit", "description", "size", "material", "dwg", "delivery", "packing_no",
    "blasting", "blasting_date",
}


def update_item(qr_id: str, fields: dict, module_name: str = "plating") -> dict | None:
    """Cập nhật 1 cấu kiện (chỉ các cột cho phép). Tự tính lại status/ref_date
    nếu sửa ngày nhập/xuất. Trả về {'old':..., 'changes':...} để ghi audit."""
    if module_name == "warehouse":
        fields.pop("delivery", None)
        fields.pop("packing_no", None)
    sets = {k: v for k, v in fields.items() if k in EDITABLE_COLS}
    if not sets:
        return None
    target_table = get_module_table(module_name)
    with get_conn() as conn:
        row = conn.execute(f"SELECT * FROM {target_table} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            return None
        old = dict(row)
        cols, vals = [], []
        for k, v in sets.items():
            cols.append(f"{k}=?"); vals.append(v)
        # Nếu sửa ngày → tính lại trạng thái & ref_date
        if "import_date" in sets or "export_date" in sets or "blasting_date" in sets:
            imp = str(sets.get("import_date", old.get("import_date") or "")).strip()
            bla = str(sets.get("blasting_date", old.get("blasting_date") or "")).strip()
            exp = str(sets.get("export_date", old.get("export_date") or "")).strip()

            # ── Chặn "nhảy cóc" công đoạn (work flow: Nhận hàng → Blasting → Xuất) ──
            # Áp dụng cho Painting (painting_items) và Galvanized (items). Kiểm tra
            # trên TRẠNG THÁI KẾT QUẢ sau khi sửa, nên đặt cả 3 ngày 1 lần vẫn hợp lệ.
            def _has(s):
                return str(s or "").strip().lower() not in ("", "none", "nan", "nat")
            if target_table in ("painting_items", "items"):
                blasting_required = True
                if target_table == "items":
                    # Galvanized: cấu kiện có spec blasting = 'N/A' thì không bắt buộc blasting
                    if str(old.get("blasting") or "").strip().upper() == "N/A":
                        blasting_required = False
                if _has(exp):
                    if not _has(imp):
                        raise ValueError("Không thể đặt ngày Xuất khi chưa có ngày Nhận hàng "
                                         "(work flow: Nhận hàng → Blasting → Xuất).")
                    if blasting_required and not _has(bla):
                        raise ValueError("Không thể đặt ngày Xuất khi chưa có ngày Blasting "
                                         "(work flow: Nhận hàng → Blasting → Xuất).")
                if _has(bla) and not _has(imp):
                    raise ValueError("Không thể đặt ngày Blasting khi chưa có ngày Nhận hàng "
                                     "(work flow: Nhận hàng → Blasting → Xuất).")

            if exp:
                status = "EXPORT"
                ref = exp[:10]
            elif bla:
                status = "BLASTING"
                ref = bla[:10]
            elif imp:
                status = "IMPORT"
                ref = imp[:10]
            else:
                status = "PENDING"
                ref = ""
            cols += ["status=?", "ref_date=?"]; vals += [status, ref]
        cols.append("updated_at=?"); vals.append(datetime.now().isoformat())
        vals.append(qr_id)
        conn.execute(f"UPDATE {target_table} SET {', '.join(cols)} WHERE qr_id=?", vals)
        # Đồng nhất metadata dùng chung sang các bảng khác chứa cùng qr_id
        # (lấy bảng vừa sửa làm CHUẨN → lan đúng giá trị người dùng vừa nhập).
        try:
            reconcile_metadata(conn, [qr_id], prefer_table=target_table)
        except Exception as e:
            log_error("update_item_reconcile", e)
    changes = {k: [old.get(k), sets[k]] for k in sets
               if str(old.get(k) or "") != str(sets[k] or "")}
    return {"old": old, "changes": changes}


def delete_items(qr_ids: list[str], module_name: str = "plating") -> int:
    qr_ids = [q for q in qr_ids if q]
    if not qr_ids:
        return 0
    target_table = get_module_table(module_name)
    with get_conn() as conn:
        ph = ",".join("?" * len(qr_ids))
        
        # Lấy rowcount từ bảng đích cần xóa
        cur = conn.execute(f"DELETE FROM {target_table} WHERE qr_id IN ({ph})", qr_ids)
        deleted_count = cur.rowcount
        
        # Xóa khỏi các bảng module khác để tránh trôi nổi / hồi sinh dữ liệu
        tables_to_delete = {"items", "production_items", "painting_items"}
        tables_to_delete.discard(target_table)
        for tbl in tables_to_delete:
            conn.execute(f"DELETE FROM {tbl} WHERE qr_id IN ({ph})", qr_ids)
            
        conn.execute(f"DELETE FROM handover_items WHERE qr_id IN ({ph})", qr_ids)
        return deleted_count


def handover_get(handover_no: str) -> dict | None:
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM handovers WHERE handover_no=?",
                           (handover_no,)).fetchone()
    return dict(row) if row else None


def handover_item_rows(handover_no: str) -> list[dict]:
    """Lấy chi tiết cấu kiện trong biên bản (join sang items)."""
    with get_conn() as conn:
        rows = conn.execute(
            """
            SELECT p.id, p.qr_id, p.project, p.customer, p.item, p.shipment, p.quantity, p.weight, p.unit, p.size, p.material,
                   p.import_date, p.export_date, p.status, p.delivery, p.handover_no, p.packing_no, p.ref_date, p.src_file, p.updated_at,
                   p.dwg, p.remark, p.qc_status, p.qc_date, p.qc_note, p.qc_by, p.blasting, p.blasting_date
            FROM handover_items h 
            JOIN production_items p ON p.qr_id = h.qr_id 
            WHERE h.handover_no=? AND p.qr_id NOT IN (SELECT qr_id FROM painting_items)
            UNION ALL
            SELECT p.id, p.qr_id, p.project, p.customer, p.item, p.shipment, p.quantity, p.weight, p.unit, p.size, p.material,
                   p.import_date, p.export_date, p.status, p.delivery, p.handover_no, p.packing_no, p.ref_date, p.src_file, p.updated_at,
                   '' AS dwg, p.remark, p.qc_status, p.qc_date, p.qc_note, p.qc_by, p.blasting, p.blasting_date
            FROM handover_items h 
            JOIN painting_items p ON p.qr_id = h.qr_id 
            WHERE h.handover_no=?
            UNION ALL
            SELECT p.id, p.qr_id, p.project, p.customer, p.item, p.shipment, p.quantity, p.weight, p.unit, p.size, p.material,
                   p.import_date, p.export_date, p.status, p.delivery, p.handover_no, p.packing_no, p.ref_date, p.src_file, p.updated_at,
                   p.dwg, p.remark, p.qc_status, p.qc_date, p.qc_note, p.qc_by, p.blasting, p.blasting_date
            FROM handover_items h 
            JOIN items p ON p.qr_id = h.qr_id 
            WHERE h.handover_no=? 
              AND p.qr_id NOT IN (SELECT qr_id FROM production_items)
              AND p.qr_id NOT IN (SELECT qr_id FROM painting_items)
            ORDER BY project, item
            """, (handover_no, handover_no, handover_no)
        ).fetchall()
    return [dict(r) for r in rows]


def handover_confirm(handover_no: str, delivery_date: str, confirmed_by: str = "") -> int:
    """Xác nhận biên bản: ghi delivery cho TẤT CẢ cấu kiện trong biên bản."""
    now = datetime.now().isoformat(timespec="seconds")
    with get_conn() as conn:
        ho = conn.execute("SELECT handover_no FROM handovers WHERE handover_no=?",
                          (handover_no,)).fetchone()
        if not ho:
            return -1
        qids = [r[0] for r in conn.execute(
            "SELECT qr_id FROM handover_items WHERE handover_no=?", (handover_no,))]
        # Ghi delivery (ngày bàn giao) + số biên bản (handover_no).
        # KHÔNG ghi đè packing_no — đây là SỐ KIỆN (nhập tay/Excel), không phải số biên bản.
        n = 0
        for q in qids:
            cur = conn.execute(
                "UPDATE items SET delivery=?, handover_no=? WHERE qr_id=?",
                (delivery_date, handover_no, q))
            n += cur.rowcount
            conn.execute(
                "UPDATE production_items SET delivery=?, handover_no=? WHERE qr_id=?",
                (delivery_date, handover_no, q))
            conn.execute(
                "UPDATE painting_items SET delivery=?, handover_no=? WHERE qr_id=?",
                (delivery_date, handover_no, q))
        conn.execute(
            "UPDATE handovers SET confirmed=1, confirmed_at=?, confirmed_by=?, "
            "delivery_date=? WHERE handover_no=?",
            (now, confirmed_by, delivery_date, handover_no))
    return n


# ─────────────────────────────────────────────────────────────
# SYNC: Excel → SQLite
# ─────────────────────────────────────────────────────────────

def sync_project_to_db(project_name: str, df: pd.DataFrame, force_dates: bool = False, module_name: str = "production") -> int:
    """
    Đồng bộ DataFrame của 1 dự án vào bảng theo module.
    """
    if df.empty:
        return 0

    def _g(row, col, default=""):
        v = row.get(col, default)
        return "" if (v is None or str(v).strip().lower() in ("nan", "none", "nat", "")) else str(v).strip()

    def _f(row, col):
        try:
            v = float(str(row.get(col, 0)).replace(",", ""))
            return v if v == v else 0.0   # NaN check
        except Exception:
            return 0.0

    def _refdate(row):
        """Chuẩn hoá ref_date về 'YYYY-MM-DD' (không kèm giờ) để lọc theo ngày đúng."""
        rd = row.get("_ref_date")
        try:
            if pd.notna(rd):
                return pd.to_datetime(rd, dayfirst=True).strftime("%Y-%m-%d")
        except Exception:
            pass
        return ""

    now = datetime.now().isoformat()
    rows = []
    for _, row in df.iterrows():
        rows.append((
            _g(row, "__qr_id__"),
            _g(row, "PROJECT"),
            _g(row, "ITEM"),
            _g(row, "CUSTOMER"),
            _g(row, "SHIPMENT"),
            _g(row, "IMPORT"),      # excel_import
            _g(row, "EXPORT"),      # excel_export
            _g(row, "STATUS", "PENDING"),  # excel_status
            _f(row, "WEIGHT"),
            _f(row, "QUANTITY"),
            _g(row, "UNIT"),
            _g(row, "DESCRIPTION"),
            _g(row, "SIZE"),
            _g(row, "MATERIAL"),
            _g(row, "DWG"),
            _g(row, "REMARK"),
            _refdate(row),
            project_name,
            now,
            _g(row, "BLASTING"),
            "",
            _g(row, "PROCESS"),
        ))

    target_table = get_module_table(module_name)

    # Biểu thức cập nhật ngày tuỳ chế độ
    if force_dates:
        imp_expr  = "import_date = excluded.import_date"
        exp_expr  = "export_date = excluded.export_date"
        bla_expr  = "blasting_date = excluded.blasting_date"
        refd_expr = "ref_date    = excluded.ref_date"
    else:
        imp_expr = (f"import_date = CASE "
                    f"WHEN excluded.import_date != '' AND ({target_table}.import_date IS NULL OR {target_table}.import_date = '') "
                    f"THEN excluded.import_date ELSE {target_table}.import_date END")
        exp_expr = (f"export_date = CASE "
                    f"WHEN excluded.export_date != '' AND ({target_table}.export_date IS NULL OR {target_table}.export_date = '') "
                    f"THEN excluded.export_date ELSE {target_table}.export_date END")
        bla_expr = (f"blasting_date = CASE "
                    f"WHEN excluded.blasting_date != '' AND ({target_table}.blasting_date IS NULL OR {target_table}.blasting_date = '') "
                    f"THEN excluded.blasting_date ELSE {target_table}.blasting_date END")
        refd_expr = (f"ref_date    = CASE "
                     f"WHEN excluded.ref_date != '' THEN excluded.ref_date ELSE {target_table}.ref_date END")

    with get_conn() as conn:
        conn.executemany(f"""
            INSERT INTO {target_table}
                (qr_id, project, item, customer, shipment,
                 import_date, export_date, status,
                 weight, quantity, unit, description,
                 size, material, dwg, remark, ref_date,
                 src_file, updated_at, blasting, blasting_date, process)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(qr_id) DO UPDATE SET
                -- Metadata từ Excel: luôn cập nhật
                project     = excluded.project,
                item        = excluded.item,
                customer    = excluded.customer,
                shipment    = excluded.shipment,
                weight      = excluded.weight,
                quantity    = excluded.quantity,
                unit        = excluded.unit,
                description = excluded.description,
                size        = excluded.size,
                material    = excluded.material,
                dwg         = excluded.dwg,
                remark      = excluded.remark,
                blasting    = excluded.blasting,
                process     = excluded.process,
                {refd_expr},
                src_file    = excluded.src_file,
                updated_at  = excluded.updated_at,
                {imp_expr},
                {exp_expr},
                {bla_expr}
        """, rows)

        conn.execute(f"""
            UPDATE {target_table} SET status = CASE
                WHEN COALESCE(export_date,'') != '' THEN 'EXPORT'
                WHEN COALESCE(blasting_date,'') != '' THEN 'BLASTING'
                WHEN COALESCE(import_date,'') != '' THEN 'IMPORT'
                ELSE 'PENDING' END
            WHERE project = ?
        """, (project_name,))

        if module_name == "production":
            for _, row in df.iterrows():
                qr_id = _g(row, "__qr_id__") or _g(row, "QR_ID")
                remark = _g(row, "REMARK")
                remark_lower = remark.lower()
                status_to_insert = "PENDING" if _g(row, "DATE_SHOP_OUT") else "WAITING"
                
                # Check for painting
                if "painting" in remark_lower or "sơn" in remark_lower:
                    conn.execute("""
                        INSERT INTO painting_items
                            (qr_id, project, customer, item, shipment, quantity, weight, unit, size, material, remark, ref_date, src_file, updated_at, status, blasting)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(qr_id) DO UPDATE SET
                            project = excluded.project,
                            customer = excluded.customer,
                            item = excluded.item,
                            shipment = excluded.shipment,
                            quantity = excluded.quantity,
                            weight = excluded.weight,
                            unit = excluded.unit,
                            size = excluded.size,
                            material = excluded.material,
                            remark = excluded.remark,
                            ref_date = excluded.ref_date,
                            src_file = excluded.src_file,
                            updated_at = excluded.updated_at,
                            blasting = excluded.blasting,
                            status = CASE WHEN status IS NOT NULL AND status != 'WAITING' AND status != '' THEN status ELSE excluded.status END
                    """, (
                        qr_id,
                        _g(row, "PROJECT"),
                        _g(row, "CUSTOMER"),
                        _g(row, "ITEM"),
                        _g(row, "SHIPMENT"),
                        _f(row, "QUANTITY"),
                        _f(row, "WEIGHT"),
                        _g(row, "UNIT"),
                        _g(row, "SIZE"),
                        _g(row, "MATERIAL"),
                        remark,
                        _refdate(row),
                        project_name,
                        now,
                        status_to_insert,
                        _g(row, "BLASTING"),
                    ))
                    # Clean/delete WAITING from items
                    conn.execute("DELETE FROM items WHERE qr_id = ? AND status = 'WAITING'", (qr_id,))
                
                # Check for galvanized
                elif "galvanized" in remark_lower or "mạ" in remark_lower:
                    conn.execute("""
                        INSERT INTO items
                            (qr_id, project, customer, item, shipment, quantity, weight, unit, size, material, dwg, description, remark, ref_date, src_file, updated_at, status, blasting)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(qr_id) DO UPDATE SET
                            project = excluded.project,
                            customer = excluded.customer,
                            item = excluded.item,
                            shipment = excluded.shipment,
                            quantity = excluded.quantity,
                            weight = excluded.weight,
                            unit = excluded.unit,
                            size = excluded.size,
                            material = excluded.material,
                            dwg = excluded.dwg,
                            description = excluded.description,
                            remark = excluded.remark,
                            ref_date = excluded.ref_date,
                            src_file = excluded.src_file,
                            updated_at = excluded.updated_at,
                            blasting = excluded.blasting,
                            status = CASE WHEN status IS NOT NULL AND status != 'WAITING' AND status != '' THEN status ELSE excluded.status END
                    """, (
                        qr_id,
                        _g(row, "PROJECT"),
                        _g(row, "CUSTOMER"),
                        _g(row, "ITEM"),
                        _g(row, "SHIPMENT"),
                        _f(row, "QUANTITY"),
                        _f(row, "WEIGHT"),
                        _g(row, "UNIT"),
                        _g(row, "SIZE"),
                        _g(row, "MATERIAL"),
                        _g(row, "DWG"),
                        remark, # description
                        remark, # remark
                        _refdate(row),
                        project_name,
                        now,
                        status_to_insert,
                        _g(row, "BLASTING"),
                    ))
                    # Clean/delete WAITING from painting_items
                    conn.execute("DELETE FROM painting_items WHERE qr_id = ? AND status = 'WAITING'", (qr_id,))
                
                # No special remark
                else:
                    conn.execute("DELETE FROM painting_items WHERE qr_id = ? AND status = 'WAITING'", (qr_id,))
                    conn.execute("DELETE FROM items WHERE qr_id = ? AND status = 'WAITING'", (qr_id,))

        conn.execute("""
            INSERT INTO sync_log (project, synced_at, row_count, status)
            VALUES (?, ?, ?, 'ok')
        """, (f"{module_name}:{project_name}", now, len(rows)))

    return len(rows)


def sync_all_projects(force_dates: bool = False, module_name: str = "production"):
    """Đồng bộ tất cả dự án vào DB. force_dates=True: ghi đè ngày theo Excel."""
    from ingest import list_projects, read_project_cached
    init_db()
    total = 0
    for p in list_projects():
        try:
            df = read_project_cached(p)
            n  = sync_project_to_db(p, df, force_dates=force_dates, module_name=module_name)
            total += n
            print(f"[DB] Synced {p}: {n} rows")
        except Exception as e:
            log_error(f"db_sync_{p}", e)
            print(f"[DB] Error syncing {p}: {e}")
            with get_conn() as conn:
                conn.execute("""
                    INSERT INTO sync_log (project, synced_at, row_count, status, message)
                    VALUES (?, ?, 0, 'error', ?)
                """, (p, datetime.now().isoformat(), str(e)))
    return total


# ─────────────────────────────────────────────────────────────
# QUERY HELPERS
# ─────────────────────────────────────────────────────────────

def query_items(
    project:   str = "",
    customer:  str = "",
    shipment:  str = "",
    status:    str = "",
    date_from: str = "",
    date_to:   str = "",
) -> list[dict]:
    """
    Query items với các bộ lọc. Trả về list of dict.
    date_from/date_to lọc theo ref_date (ngày EXPORT hoặc IMPORT).
    """
    clauses = []
    params  = []

    if project:
        clauses.append("project = ?");   params.append(project)
    if customer:
        clauses.append("customer = ?");  params.append(customer)
    if shipment:
        clauses.append("shipment = ?");  params.append(shipment)
    if status and status != "ALL":
        # IMPORT filter: bao gồm cả EXPORT (vì đã qua bước IMPORT rồi)
        if status == "IMPORT":
            clauses.append("status IN ('IMPORT','EXPORT')")
        else:
            clauses.append("status = ?")
            params.append(status)
    # Lọc theo ngày: so sánh phần 'YYYY-MM-DD' (substr 10 ký tự) để đúng cả khi
    # ref_date là timestamp đầy đủ lẫn ngày thuần, và không loại nhầm ngày cuối.
    if date_from:
        clauses.append("ref_date != '' AND substr(ref_date,1,10) >= ?"); params.append(date_from[:10])
    if date_to:
        clauses.append("ref_date != '' AND substr(ref_date,1,10) <= ?"); params.append(date_to[:10])

    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    sql   = f"SELECT * FROM items {where} ORDER BY project, item"

    with get_conn() as conn:
        rows = conn.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


def get_kpi(rows: list[dict]) -> dict:
    """
    Tính KPI từ list rows đã query.
    - imported: số item đã qua bước nhập kho (IMPORT + EXPORT)
    - exported: số item đã xuất kho (EXPORT)
    - pending:  số item chưa nhập (PENDING)
    """
    total    = len(rows)
    exported = sum(1 for r in rows if r.get("status") == "EXPORT")
    imported = sum(1 for r in rows if r.get("status") in ("IMPORT", "EXPORT"))
    pending  = sum(1 for r in rows if r.get("status") == "PENDING")
    total_w  = sum(r.get("weight")   or 0 for r in rows)
    total_q  = sum(r.get("quantity") or 0 for r in rows)

    if total_w >= 1000:
        weight_display = round(total_w / 1000, 2)
        weight_unit    = "T"
    else:
        weight_display = round(total_w, 1)
        weight_unit    = "kg"

    return {
        "total":        total,
        "imported":     imported,
        "exported":     exported,
        "pending":      pending,
        "total_qty":    round(total_q, 2),
        "total_weight": weight_display,
        "weight_unit":  weight_unit,
        "progress_pct": round(exported / max(total, 1) * 100, 1),
    }


def get_by_project(rows: list[dict], weight_is_kg: bool) -> list[dict]:
    agg: dict[str, dict] = {}
    for r in rows:
        p = r["project"]
        if p not in agg:
            agg[p] = {"PROJECT": p, "count": 0, "qty": 0.0, "weight": 0.0,
                      "imported": 0, "exported": 0}
        agg[p]["count"]  += 1
        agg[p]["qty"]    += r.get("quantity") or 0
        agg[p]["weight"] += r.get("weight")   or 0
        if r.get("status") in ("IMPORT", "EXPORT"): agg[p]["imported"] += 1
        if r.get("status") == "EXPORT":             agg[p]["exported"] += 1

    result = []
    for p, v in agg.items():
        w = v["weight"] / 1000 if weight_is_kg else v["weight"]
        result.append({
            "PROJECT":  p,
            "count":    v["count"],
            "qty":      round(v["qty"], 2),
            "weight":   round(w, 3),
            "imported": v["imported"],
            "exported": v["exported"],
        })
    return sorted(result, key=lambda x: x["weight"], reverse=True)[:15]


def get_by_month(rows: list[dict]) -> list[dict]:
    agg: dict[str, dict] = {}
    for r in rows:
        rd = r.get("ref_date", "")
        if not rd or len(rd) < 7:
            continue
        month = rd[:7]  # "YYYY-MM"
        if month not in agg:
            agg[month] = {"month": month, "count": 0, "imported": 0, "exported": 0}
        agg[month]["count"] += 1
        if r.get("status") in ("IMPORT", "EXPORT"): agg[month]["imported"] += 1
        if r.get("status") == "EXPORT":             agg[month]["exported"] += 1

    return sorted(agg.values(), key=lambda x: x["month"])


def get_distinct_values(field: str) -> list[str]:
    """Lấy danh sách giá trị duy nhất của 1 trường."""
    allowed = {"project", "customer", "shipment", "status", "unit"}
    if field not in allowed:
        return []
    with get_conn() as conn:
        rows = conn.execute(
            f"SELECT DISTINCT {field} FROM items WHERE {field} != '' ORDER BY {field}"
        ).fetchall()
    return [r[0] for r in rows if r[0]]


def get_last_sync() -> dict:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT synced_at, row_count FROM sync_log ORDER BY id DESC LIMIT 1"
        ).fetchone()
    if row:
        return {"synced_at": row["synced_at"], "row_count": row["row_count"]}
    return {}


# ─────────────────────────────────────────────────────────────
# CHANGE FEED (realtime SSE/poll) — lưu DB để dùng chung nhiều worker + bền restart
# ─────────────────────────────────────────────────────────────

_CHANGES_KEEP = 1000   # giữ tối đa N event gần nhất

def record_change(ctype: str, qr_id: str = "", ids=None) -> int:
    """Ghi 1 event thay đổi, trả về seq mới. ids: list qr_id (khi xoá nhiều)."""
    import json as _json, time as _t
    ids_json = _json.dumps(list(ids)) if ids else None
    with get_conn() as conn:
        cur = conn.execute(
            "INSERT INTO changes (ctype, qr_id, ids, ts) VALUES (?,?,?,?)",
            (ctype, qr_id or None, ids_json, _t.time()))
        seq = cur.lastrowid
        # Prune: chỉ giữ N event gần nhất để bảng không phình
        conn.execute(
            "DELETE FROM changes WHERE seq <= ?", (seq - _CHANGES_KEEP,))
    return seq

def changes_since(seq: int) -> list[dict]:
    """Các event có seq > `seq` (để client vá đúng dòng)."""
    import json as _json
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT seq, ctype, qr_id, ids FROM changes WHERE seq > ? ORDER BY seq",
            (seq,)).fetchall()
    out = []
    for r in rows:
        ev = {"seq": r["seq"], "type": r["ctype"]}
        if r["qr_id"]:
            ev["qr_id"] = r["qr_id"]
        if r["ids"]:
            try: ev["ids"] = _json.loads(r["ids"])
            except Exception: pass
        out.append(ev)
    return out

def change_version() -> int:
    """seq lớn nhất hiện tại (0 nếu chưa có thay đổi nào)."""
    with get_conn() as conn:
        row = conn.execute("SELECT COALESCE(MAX(seq), 0) FROM changes").fetchone()
    return row[0] if row else 0


# ─────────────────────────────────────────────────────────────
# UPLOAD STAGING — hàng đợi duyệt ghi đè khi upload lại
# ─────────────────────────────────────────────────────────────

_STAGING_TTL = 86400   # giữ tối đa 1 ngày; xung đột chưa duyệt sau đó bị dọn

def staging_prune(max_age: int = _STAGING_TTL):
    import time as _t
    try:
        with get_conn() as conn:
            conn.execute("DELETE FROM upload_staging WHERE created_at < ?",
                         (_t.time() - max_age,))
    except Exception as e:
        log_error("staging_prune", e)

def staging_save(token: str, project: str, conflicts: list[dict]):
    """Lưu danh sách ô xung đột chờ duyệt. conflicts: [{qr_id,colkey,col,old,new}]."""
    import time as _t
    now = _t.time()
    rows = [(token, project, c["qr_id"], c["colkey"], c.get("col", ""),
             c.get("old", ""), c.get("new", ""), now) for c in conflicts]
    with get_conn() as conn:
        conn.executemany(
            "INSERT OR REPLACE INTO upload_staging "
            "(token, project, qr_id, colkey, col, old_value, new_value, created_at) "
            "VALUES (?,?,?,?,?,?,?,?)", rows)

def staging_get(token: str) -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT project, qr_id, colkey, col, old_value, new_value "
            "FROM upload_staging WHERE token=? ORDER BY qr_id, colkey",
            (token,)).fetchall()
    return [dict(r) for r in rows]

def staging_delete(token: str):
    with get_conn() as conn:
        conn.execute("DELETE FROM upload_staging WHERE token=?", (token,))


# ─────────────────────────────────────────────────────────────
# SSO — chống dùng lại token chuyển giao (nonce/jti một lần)
# ─────────────────────────────────────────────────────────────

def sso_jti_consume(jti: str, exp: float) -> bool:
    """Đánh dấu jti đã dùng. Trả về True nếu LẦN ĐẦU (hợp lệ), False nếu ĐÃ dùng
    (token bị phát lại → từ chối). Tự dọn jti đã hết hạn."""
    import time as _t
    if not jti:
        return True   # token cũ không có jti → không chặn (tương thích ngược)
    with get_conn() as conn:
        conn.execute("DELETE FROM sso_jti WHERE exp <= ?", (_t.time(),))
        try:
            conn.execute("INSERT INTO sso_jti (jti, exp) VALUES (?,?)", (jti, exp))
            return True
        except sqlite3.IntegrityError:
            return False   # đã tồn tại → dùng lại

# Workflow no-skip enforcement lives in update_item() above (v2.7).
