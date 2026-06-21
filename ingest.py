"""
ingest.py — Đọc & chuẩn hoá dữ liệu từ nhiều file Excel theo dự án
Mỗi dự án = 1 file Excel trong projects/
Parquet cache: parquet/{PROJECT_NAME}/*.parquet
"""
import os
import shutil
import pandas as pd
from datetime import datetime
from config import (
    PROJECTS_DIR, BACKUP_DIR, PARQUET_DIR,
    KNOWN_COLS, ERROR_LOG,
    MAX_BACKUPS_PER_PROJECT, MAX_LOG_BYTES,
)


# ─────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────

def val_is_empty(v) -> bool:
    if v is None:
        return True
    return str(v).strip().lower() in ("", "nan", "none", "nat", "n/a", "-", "--")


def find_col(df_cols: list, *candidates) -> str | None:
    upper = {c.upper(): c for c in df_cols}
    for cand in candidates:
        if cand.upper() in upper:
            return upper[cand.upper()]
    return None


def log_error(tag: str, err):
    try:
        # Xoay vòng log khi vượt ngưỡng: giữ 1 bản .1, không để file phình vô hạn
        try:
            if os.path.exists(ERROR_LOG) and os.path.getsize(ERROR_LOG) > MAX_LOG_BYTES:
                bak = ERROR_LOG + ".1"
                if os.path.exists(bak):
                    os.remove(bak)
                os.replace(ERROR_LOG, bak)
        except Exception:
            pass
        with open(ERROR_LOG, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] [{tag}] {err}\n")
    except Exception:
        pass


# ─────────────────────────────────────────────────────────────
# PROJECT LIST
# ─────────────────────────────────────────────────────────────

def list_projects() -> list[str]:
    """Trả về danh sách tên dự án (tên file Excel không có .xlsx)."""
    if not os.path.exists(PROJECTS_DIR):
        return []
    result = []
    for f in sorted(os.listdir(PROJECTS_DIR)):
        if f.endswith(".xlsx") and not f.startswith("~"):
            result.append(os.path.splitext(f)[0])
    return result


def get_project_excel(project_name: str) -> str:
    return os.path.join(PROJECTS_DIR, f"{project_name}.xlsx")


# ─────────────────────────────────────────────────────────────
# AUTO-DETECT SHEET + HEADER ROW
# ─────────────────────────────────────────────────────────────

def detect_sheet_and_header(excel_file: str, scan_rows: int = 20) -> tuple[str, int]:
    """
    Tự dò sheet và dòng tiêu đề trong file Excel.

    Không phụ thuộc tên sheet hay vị trí cố định: quét tất cả sheet, tìm
    dòng đầu tiên có chứa CẢ cột PROJECT lẫn cột ITEM (theo các tên ứng
    viên trong KNOWN_COLS).

    Trả về (sheet_name, header_row_0based) — dùng trực tiếp cho
    pandas.read_excel(skiprows=header_row_0based). Để dùng với openpyxl
    (1-based): dòng tiêu đề = header_row_0based + 1.

    Raise ValueError nếu không tìm thấy sheet hợp lệ.
    """
    import openpyxl
    proj_cands = {c.strip().upper() for c in KNOWN_COLS["PROJECT"]}
    item_cands = {c.strip().upper() for c in KNOWN_COLS["ITEM"]}

    wb = openpyxl.load_workbook(excel_file, read_only=True, data_only=True)
    try:
        for sn in wb.sheetnames:
            ws = wb[sn]
            for r_idx, row in enumerate(
                ws.iter_rows(min_row=1, max_row=scan_rows, values_only=True)
            ):
                cells = {
                    str(v).strip().upper()
                    for v in row
                    if v is not None and str(v).strip()
                }
                if (cells & proj_cands) and (cells & item_cands):
                    return sn, r_idx
    finally:
        wb.close()

    raise ValueError(
        "Không tìm thấy dòng tiêu đề chứa cột PROJECT và ITEM trong bất kỳ "
        f"sheet nào (đã quét {scan_rows} dòng đầu mỗi sheet)."
    )


# ─────────────────────────────────────────────────────────────
# COLUMN NORMALIZER
# ─────────────────────────────────────────────────────────────

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    cols = list(df.columns)
    rename = {}
    for std_name, candidates in KNOWN_COLS.items():
        found = find_col(cols, *candidates)
        if found and found != std_name:
            rename[found] = std_name
    if rename:
        df = df.rename(columns=rename)
    required = ["PROJECT", "ITEM", "CUSTOMER", "IMPORT", "EXPORT", "BLASTING",
                "WEIGHT", "QUANTITY", "DESCRIPTION", "UNIT", "SHIPMENT",
                "REMARK", "PROCESS"]
    for c in required:
        if c not in df.columns:
            df[c] = ""

    def _fill_remark(row):
        rem = row.get("REMARK")
        proc = row.get("PROCESS")
        if val_is_empty(rem) and not val_is_empty(proc):
            return str(proc).strip()
        return rem
    df["REMARK"] = df.apply(_fill_remark, axis=1)

    # Chuẩn hoá Công đoạn (PROCESS) → 'Painting' | 'Galvanized'.
    # Nếu cột PROCESS trống thì suy từ DESCRIPTION/REMARK (tương thích file cũ dùng remark).
    def _canon_process(row):
        raw = str(row.get("PROCESS", "") or "").strip()
        probe = raw.lower()
        if probe in ("", "nan", "none", "nat", "-", "--", "n/a"):
            probe = (str(row.get("DESCRIPTION", "") or "") + " " +
                     str(row.get("REMARK", "") or "")).lower()
        if "paint" in probe or "sơn" in probe or "son" in probe:
            return "Painting"
        if "galvan" in probe or "mạ" in probe:
            return "Galvanized"
        return raw
    df["PROCESS"] = df.apply(_canon_process, axis=1)
    return df


def calc_status(row) -> str:
    if not val_is_empty(row.get("EXPORT", "")):
        return "EXPORT"
    if not val_is_empty(row.get("IMPORT", "")):
        return "IMPORT"
    return "PENDING"


# ─────────────────────────────────────────────────────────────
# READ ONE PROJECT
# ─────────────────────────────────────────────────────────────

def read_project_df(project_name: str) -> pd.DataFrame:
    """Đọc 1 file Excel dự án, trả về DataFrame đã chuẩn hoá.

    Tự dò sheet và dòng tiêu đề — KHÔNG phụ thuộc tên sheet cố định hay
    vị trí header cố định. Điều kiện hợp lệ của 1 dòng: PROJECT, ITEM và
    QUANTITY (Q'TY) đều phải có dữ liệu; các cột khác để trống vẫn nạp.
    """
    excel_file = get_project_excel(project_name)
    if not os.path.exists(excel_file):
        raise FileNotFoundError(f"Không tìm thấy: {excel_file}")

    sheet, header_row = detect_sheet_and_header(excel_file)

    df = pd.read_excel(excel_file, sheet_name=sheet,
                       skiprows=header_row, dtype=str)
    df.columns = df.columns.str.strip()
    df = normalize_columns(df)

    # Gán PROJECT từ tên file nếu cột trống
    if "PROJECT" not in df.columns or df["PROJECT"].apply(val_is_empty).all():
        df["PROJECT"] = project_name

    # Bắt buộc: PROJECT, ITEM, QUANTITY phải có dữ liệu
    mask = (
        (~df["PROJECT"].apply(val_is_empty))
        & (~df["ITEM"].apply(val_is_empty))
        & (~df["QUANTITY"].apply(val_is_empty))
    )
    df = df[mask].copy().reset_index(drop=True)
    if df.empty:
        return df

    df["STATUS"]    = df.apply(calc_status, axis=1)
    df["__qr_id__"] = df["PROJECT"].str.strip() + "/" + df["ITEM"].str.strip()
    df["__src__"]   = project_name  # nguồn file

    # dayfirst=True: ngày trong Excel của người dùng VN thường là dd/mm/yyyy.
    # Không đặt cờ này → pandas hiểu theo kiểu Mỹ mm/dd → '03/06/2026' bị đọc thành
    # 6 tháng 3 (sai), làm lệch ref_date → sai bộ lọc ngày & biểu đồ theo tháng.
    df["_dt_IMPORT"] = pd.to_datetime(df["IMPORT"], errors="coerce", dayfirst=True)
    df["_dt_EXPORT"] = pd.to_datetime(df["EXPORT"], errors="coerce", dayfirst=True)
    df["_ref_date"]  = df["_dt_EXPORT"].combine_first(df["_dt_IMPORT"])

    for c in df.columns:
        if not c.startswith("_"):
            df[c] = df[c].apply(lambda v: "" if val_is_empty(v) else str(v).strip())

    return df


# ─────────────────────────────────────────────────────────────
# PARQUET CACHE — per project subfolder
# ─────────────────────────────────────────────────────────────

def _parquet_path(project_name: str) -> str:
    folder = os.path.join(PARQUET_DIR, project_name)
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "data.parquet")


def read_project_cached(project_name: str) -> pd.DataFrame:
    """Đọc từ parquet cache nếu Excel chưa thay đổi."""
    excel_file = get_project_excel(project_name)
    pq_path    = _parquet_path(project_name)

    try:
        excel_mtime = os.path.getmtime(excel_file)
        if os.path.exists(pq_path) and os.path.getmtime(pq_path) >= excel_mtime:
            df = pd.read_parquet(pq_path)
            for c in ["_dt_IMPORT", "_dt_EXPORT", "_ref_date"]:
                if c in df.columns:
                    df[c] = pd.to_datetime(df[c], errors="coerce", dayfirst=True)
            return df
    except Exception:
        pass

    df = read_project_df(project_name)
    try:
        df.to_parquet(pq_path, index=False)
    except Exception as e:
        log_error("parquet_write", e)
    return df


def invalidate_cache(project_name: str):
    pq_path = _parquet_path(project_name)
    if os.path.exists(pq_path):
        try:
            os.remove(pq_path)
        except Exception as e:
            log_error("parquet_invalidate", e)


def invalidate_all_cache():
    for p in list_projects():
        invalidate_cache(p)


# ─────────────────────────────────────────────────────────────
# READ ALL PROJECTS (merge)
# ─────────────────────────────────────────────────────────────

def read_all_projects(project_filter: str = "") -> pd.DataFrame:
    """
    Đọc tất cả (hoặc 1) dự án, merge thành 1 DataFrame.
    project_filter: tên dự án cụ thể hoặc "" = tất cả
    """
    projects = [project_filter] if project_filter else list_projects()
    frames = []
    for p in projects:
        try:
            df = read_project_cached(p)
            if not df.empty:
                frames.append(df)
        except Exception as e:
            log_error(f"read_{p}", e)

    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


# ─────────────────────────────────────────────────────────────
# BACKUP
# ─────────────────────────────────────────────────────────────
# (Đã gỡ find_row_by_id / find_col_by_header / safe_num — mã chết, không còn
#  luồng nào dùng sau khi ghi Excel chuyển sang openpyxl trực tiếp trong main.py.)

def _prune_backups(project_name: str, keep: int = MAX_BACKUPS_PER_PROJECT):
    """Chỉ giữ `keep` bản backup gần nhất của 1 dự án, xoá các bản cũ hơn."""
    try:
        prefix = f"{project_name}_"
        files = sorted(
            (f for f in os.listdir(BACKUP_DIR)
             if f.startswith(prefix) and f.endswith(".xlsx")),
            reverse=True,   # tên có timestamp YYYYMMDD_HHMMSS → sort giảm dần = mới nhất trước
        )
        for old in files[keep:]:
            try:
                os.remove(os.path.join(BACKUP_DIR, old))
            except Exception:
                pass
    except Exception as e:
        log_error("prune_backups", e)


def prune_all_backups(keep: int = MAX_BACKUPS_PER_PROJECT):
    """Dọn backup dư cho MỌI dự án trong BACKUP_DIR (kể cả dự án đã xoá), chỉ giữ
    `keep` bản gần nhất mỗi dự án. Gọi lúc khởi động để áp dụng giới hạn mới ngay,
    không phải chờ tới lần ghi tiếp theo của từng dự án."""
    import re
    pat = re.compile(r"^(.*)_\d{8}_\d{6}\.xlsx$")   # {project}_{YYYYMMDD_HHMMSS}.xlsx
    try:
        groups: dict[str, list[str]] = {}
        for f in os.listdir(BACKUP_DIR):
            m = pat.match(f)
            if m:
                groups.setdefault(m.group(1), []).append(f)
        removed = 0
        for _proj, files in groups.items():
            for old in sorted(files, reverse=True)[max(keep, 0):]:
                try:
                    os.remove(os.path.join(BACKUP_DIR, old)); removed += 1
                except Exception:
                    pass
        if removed:
            print(f"[Backup] Đã dọn {removed} file backup cũ (giữ {keep}/dự án).")
    except Exception as e:
        log_error("prune_all_backups", e)


def backup_project(project_name: str) -> str:
    """Tạo bản backup của file Excel trước khi ghi (giữ tối đa N bản gần nhất)."""
    src = get_project_excel(project_name)
    if not os.path.exists(src):
        return ""
    ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(BACKUP_DIR, f"{project_name}_{ts}.xlsx")
    shutil.copy2(src, dst)
    _prune_backups(project_name)
    return dst
