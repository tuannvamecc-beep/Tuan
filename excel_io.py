"""
excel_io.py — Trộn dữ liệu khi UPLOAD LẠI một dự án (không thay thế file gốc).

Nguyên tắc:
  - File Excel gốc của dự án KHÔNG bị thay thế. Lần upload sau chỉ:
      • THÊM dòng mới (cấu kiện chưa có trong file gốc), và
      • ĐIỀN vào ô đang TRỐNG của cấu kiện đã có.
  - Ô đã có giá trị mà file mới khác → coi là XUNG ĐỘT, KHÔNG tự ghi đè;
    phải được người có quyền 'overwrite' duyệt từng nội dung một.
  - KHÔNG đụng tới cột do hệ thống quản lý: ngày Nhập/Xuất/Trạng thái (quét QR)
    và Delivery/Packing/Handover (bàn giao). Riêng DÒNG MỚI thì chép nguyên các
    cột này từ file (vì cấu kiện chưa tồn tại → không ghi đè dữ liệu quét nào).

Module thuần (không giữ khoá ghi): caller (main.py) mở workbook trong
_EXCEL_WRITE_LOCK rồi gọi apply_*; lưu file bằng _atomic_save_workbook.
"""
from datetime import datetime, date

import openpyxl
from ingest import detect_sheet_and_header, KNOWN_COLS


# Cột định danh + cột do hệ thống quản lý → KHÔNG trộn cho cấu kiện đã có.
IDENTITY_CANON = {"PROJECT", "ITEM"}
SYSTEM_CANON   = {"IMPORT", "EXPORT", "STATUS",
                  "DELIVERY", "PACKING_NO", "HANDOVER_NO", "BLASTING_DATE"}
# Cột không được tham gia trộn (điền/ghi đè) đối với cấu kiện đã tồn tại.
MERGE_EXCLUDE  = IDENTITY_CANON | SYSTEM_CANON


def canon_header(header) -> str | None:
    """Quy chuẩn tên cột Excel về tên canonical (PROJECT/ITEM/WEIGHT...).
    Trả về None nếu không khớp cột nào đã biết (cột tự do, vd 'Remark')."""
    hu = str(header).strip().upper()
    if hu == "STATUS":
        return "STATUS"
    if hu in ("DELIVERY", "DELIVERY TIME", "NGAY GIAO", "NGÀY GIAO"):
        return "DELIVERY"
    if hu in ("PACKING NO", "PACKING_NO", "PACKING", "PACKINGNO",
              "SO BIEN BAN", "SỐ BIÊN BẢN"):
        return "PACKING_NO"
    if hu in ("HANDOVER", "HANDOVER NO", "HANDOVER_NO", "BIEN BAN", "BIÊN BẢN"):
        return "HANDOVER_NO"
    if hu in ("BLASTING_DATE", "BLASTING DATE", "NGAY PHUN CAT", "NGÀY PHUN CÁT"):
        return "BLASTING_DATE"
    for canon, variants in KNOWN_COLS.items():
        if hu == canon or hu in {str(v).strip().upper() for v in variants}:
            return canon
    return None


def _colkey(header) -> str:
    """Khoá đối chiếu cột giữa 2 file: canonical nếu có, ngược lại 'RAW:<HEADER>'.
    Nhờ vậy file gốc và file mới khớp cột dù tên hơi khác (DVT≈UNIT...)."""
    cn = canon_header(header)
    return cn if cn else "RAW:" + str(header).strip().upper()


def _is_empty(v) -> bool:
    if v is None:
        return True
    return str(v).strip().lower() in ("", "nan", "none", "nat", "n/a", "-", "--")


def _norm(v):
    """Chuẩn hoá để SO SÁNH: số coi như số (5 == 5.0), ngày coi như YYYY-MM-DD,
    còn lại là chuỗi đã trim. Tránh báo xung đột giả ('5' vs '5.0')."""
    if isinstance(v, (datetime, date)):
        return ("d", v.strftime("%Y-%m-%d"))
    s = str(v).strip()
    try:
        f = float(s.replace(",", ""))
        return ("n", f)
    except Exception:
        return ("s", s)


def _write_val(v):
    """Giá trị ghi xuống ô Excel (giữ số/ngày, còn lại chuỗi đã trim)."""
    if isinstance(v, (datetime, date)):
        return v
    if isinstance(v, (int, float)):
        return v
    return str(v).strip()


# ─────────────────────────────────────────────────────────────
# ĐỌC 1 FILE → bản đồ cột + các dòng theo qr_id
# ─────────────────────────────────────────────────────────────

def _scan_workbook(path):
    """Mở read-only, trả về (sheet, hdr1, colmap, headers, rows, order, qr_row).
      colmap : {colkey -> col_idx}
      headers: {colkey -> tên cột gốc để hiển thị}
      rows   : {qr_id -> {colkey -> value}}
      order  : [qr_id...] theo thứ tự trong file
      qr_row : {qr_id -> row_idx 1-based}
    """
    sheet, hdr0 = detect_sheet_and_header(path)
    hdr1 = hdr0 + 1
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb[sheet]
        colmap, headers = {}, {}
        proj_col = item_col = None
        for c in range(1, ws.max_column + 1):
            h = ws.cell(row=hdr1, column=c).value
            if h is None or str(h).strip() == "":
                continue
            ck = _colkey(h)
            if ck in colmap:        # cột trùng tên → giữ cột đầu tiên
                continue
            colmap[ck] = c
            headers[ck] = str(h).strip()
            cn = canon_header(h)
            if cn == "PROJECT":
                proj_col = c
            elif cn == "ITEM":
                item_col = c

        rows, order, qr_row = {}, [], {}
        if proj_col and item_col:
            for r in range(hdr1 + 1, ws.max_row + 1):
                pv = ws.cell(row=r, column=proj_col).value
                iv = ws.cell(row=r, column=item_col).value
                p = "" if pv is None else str(pv).strip()
                it = "" if iv is None else str(iv).strip()
                if not p or not it:
                    continue
                qr = f"{p}/{it}"
                if qr in rows:      # dòng trùng (đã chặn ở upload) → giữ dòng đầu
                    continue
                rows[qr] = {ck: ws.cell(row=r, column=ci).value
                            for ck, ci in colmap.items()}
                order.append(qr)
                qr_row[qr] = r
        return {"sheet": sheet, "hdr1": hdr1, "colmap": colmap,
                "headers": headers, "rows": rows, "order": order,
                "qr_row": qr_row}
    finally:
        wb.close()


def _colmap_of_ws(ws, hdr1):
    """Bản đồ cột từ một worksheet đang mở để GHI."""
    colmap = {}
    proj_col = item_col = None
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=hdr1, column=c).value
        if h is None or str(h).strip() == "":
            continue
        ck = _colkey(h)
        if ck in colmap:
            continue
        colmap[ck] = c
        cn = canon_header(h)
        if cn == "PROJECT":
            proj_col = c
        elif cn == "ITEM":
            item_col = c
    return colmap, proj_col, item_col


def _qr_rows_of_ws(ws, hdr1, proj_col, item_col):
    qr_row = {}
    if not (proj_col and item_col):
        return qr_row
    for r in range(hdr1 + 1, ws.max_row + 1):
        pv = ws.cell(row=r, column=proj_col).value
        iv = ws.cell(row=r, column=item_col).value
        p = "" if pv is None else str(pv).strip()
        it = "" if iv is None else str(iv).strip()
        if p and it:
            qr_row.setdefault(f"{p}/{it}", r)
    return qr_row


# ─────────────────────────────────────────────────────────────
# TÍNH KẾ HOẠCH TRỘN
# ─────────────────────────────────────────────────────────────

def compute_merge(orig_path: str, new_path: str) -> dict:
    """So file gốc với file mới, trả về kế hoạch trộn:
      {
        sheet, hdr1,
        added:   [{qr_id, values:{colkey->value}}],   # dòng mới (chép mọi cột)
        filled:  [{qr_id, colkey, col, value}],        # điền ô đang trống
        conflicts:[{qr_id, colkey, col, old, new}],    # ô khác giá trị → cần duyệt
      }
    Chỉ xét các cột CÓ trong file gốc (không thêm cột mới vào file gốc).
    """
    o = _scan_workbook(orig_path)
    n = _scan_workbook(new_path)

    merge_keys = [k for k in o["colmap"]
                  if canon_header_of_key(k) not in MERGE_EXCLUDE]

    added, filled, conflicts = [], [], []
    for qr, nrow in n["rows"].items():
        if qr not in o["rows"]:
            # Dòng mới: chép giá trị cho MỌI cột mà file gốc có (kể cả ngày, vì
            # cấu kiện chưa tồn tại → không ghi đè dữ liệu quét của ai).
            values = {ck: nrow.get(ck) for ck in o["colmap"]
                      if not _is_empty(nrow.get(ck))}
            if values:
                added.append({"qr_id": qr, "values": values})
            continue
        orow = o["rows"][qr]
        for ck in merge_keys:
            nv = nrow.get(ck)
            if _is_empty(nv):
                continue
            ov = orow.get(ck)
            if _is_empty(ov):
                filled.append({"qr_id": qr, "colkey": ck,
                               "col": o["headers"].get(ck, ck),
                               "value": _to_text(nv)})
            elif _norm(ov) != _norm(nv):
                conflicts.append({"qr_id": qr, "colkey": ck,
                                  "col": o["headers"].get(ck, ck),
                                  "old": _to_text(ov), "new": _to_text(nv)})
    return {"sheet": o["sheet"], "hdr1": o["hdr1"],
            "added": added, "filled": filled, "conflicts": conflicts}


def canon_header_of_key(colkey: str) -> str | None:
    """Lấy canonical từ colkey ('RAW:...' → None)."""
    return None if colkey.startswith("RAW:") else colkey


def _to_text(v) -> str:
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


# ─────────────────────────────────────────────────────────────
# ÁP DỤNG (ghi vào worksheet đang mở)
# ─────────────────────────────────────────────────────────────

def apply_fills_and_rows(ws, hdr1: int, plan: dict) -> tuple[int, int]:
    """Ghi 'filled' (điền ô trống) + 'added' (thêm dòng mới) vào worksheet.
    Trả về (số_dòng_thêm, số_ô_điền)."""
    colmap, proj_col, item_col = _colmap_of_ws(ws, hdr1)
    qr_row = _qr_rows_of_ws(ws, hdr1, proj_col, item_col)

    n_filled = 0
    for f in plan.get("filled", []):
        r = qr_row.get(f["qr_id"])
        c = colmap.get(f["colkey"])
        if r and c:
            ws.cell(row=r, column=c, value=_write_val(f["value"]))
            n_filled += 1

    n_added = 0
    next_row = ws.max_row + 1
    for a in plan.get("added", []):
        r = next_row
        next_row += 1
        for ck, val in a["values"].items():
            c = colmap.get(ck)
            if c and not _is_empty(val):
                ws.cell(row=r, column=c, value=_write_val(val))
        n_added += 1
    return n_added, n_filled


def _numfmt(v):
    try:
        f = float(v)
        return int(f) if f == int(f) else f
    except Exception:
        return v


def patch_from_db(ws, hdr1: int, db_by_key: dict,
                  numeric_fields=("WEIGHT", "QUANTITY")) -> tuple[int, int]:
    """Ghi dữ liệu từ DB ngược lại Excel THEO KIỂU VÁ-TẠI-CHỖ (không xoá, không
    sắp xếp lại, không mất dòng):
      - Dòng đã có (khớp PROJECT/ITEM) → cập nhật các ô có giá trị trong DB.
        Ô DB trống thì GIỮ NGUYÊN ô Excel (không bao giờ xoá dữ liệu sẵn có).
      - qr_id có trong DB nhưng KHÔNG có trong Excel → thêm dòng mới ở cuối.
    db_by_key: {qr_id -> {CANON_FIELD -> value}} với CANON_FIELD là tên canonical
    (PROJECT, ITEM, IMPORT, EXPORT, STATUS, WEIGHT, ... DELIVERY, PACKING_NO,
    HANDOVER_NO). Trả về (số_ô_ghi, số_dòng_thêm)."""
    colmap, proj_col, item_col = _colmap_of_ws(ws, hdr1)
    qr_row = _qr_rows_of_ws(ws, hdr1, proj_col, item_col)
    patched = appended = 0
    next_row = ws.max_row + 1
    for qr, rec in db_by_key.items():
        r = qr_row.get(qr)
        if r is None:
            r = next_row
            next_row += 1
            appended += 1
            p, _, it = qr.partition("/")
            if proj_col:
                ws.cell(row=r, column=proj_col, value=p)
            if item_col:
                ws.cell(row=r, column=item_col, value=it)
        for field, val in rec.items():
            if field in ("PROJECT", "ITEM"):
                continue                      # định danh: không ghi đè
            c = colmap.get(field)
            if not c or _is_empty(val):
                continue                      # DB trống → giữ nguyên ô Excel
            ws.cell(row=r, column=c,
                    value=_write_val(_numfmt(val) if field in numeric_fields else val))
            patched += 1
    return patched, appended


def apply_overwrites(ws, hdr1: int, items: list[dict]) -> int:
    """Ghi đè các ô đã được duyệt. items: [{qr_id, colkey, value}]. Trả về số ô ghi."""
    colmap, proj_col, item_col = _colmap_of_ws(ws, hdr1)
    qr_row = _qr_rows_of_ws(ws, hdr1, proj_col, item_col)
    n = 0
    for it in items:
        r = qr_row.get(it["qr_id"])
        c = colmap.get(it["colkey"])
        if r and c:
            ws.cell(row=r, column=c, value=_write_val(it["value"]))
            n += 1
    return n


def delete_items_from_excel(ws, qr_row: dict, qr_ids: list[str]) -> int:
    """
    Xóa các dòng tương ứng với qr_ids khỏi worksheet.
    qr_row: bản đồ qr_id -> row index (được lấy từ _scan_workbook).
    Trả về số dòng thực tế đã xóa.
    """
    rows_to_delete = []
    for qr_id in qr_ids:
        row_idx = qr_row.get(qr_id)
        if row_idx is not None:
            rows_to_delete.append(row_idx)
    
    # Deduplicate row indices to prevent duplicate deletes causing index shift corruption
    rows_to_delete = list(set(rows_to_delete))
    
    # Sắp xếp giảm dần để tránh lệch index khi xóa từ dưới lên
    rows_to_delete.sort(reverse=True)
    
    deleted_count = 0
    for r in rows_to_delete:
        ws.delete_rows(r, 1)
        deleted_count += 1
        
    return deleted_count

