"""
handover.py — Sinh Biên bản bàn giao xuất/nhập (.xlsx) có QR code xác nhận.

Quy trình:
  - Người dùng chọn cấu kiện trên dashboard → tạo biên bản.
  - File .xlsx được điền sẵn toàn bộ dữ liệu cấu kiện + 1 mã QR.
  - Quét QR (mở /delivery?id=<số biên bản>) → xác nhận → toàn bộ cấu kiện
    trong biên bản được cập nhật ngày bàn giao (delivery).
"""
import os
from datetime import datetime
from urllib.parse import quote as _q

import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

from config import QR_OUT_DIR
from ingest import log_error

try:
    import qrcode
    from PIL import Image  # noqa
    _HAS_QR = True
except Exception:
    _HAS_QR = False

# ── Style ──────────────────────────────────────────────────────
_NAVY   = "1F3864"
_BLUE   = "1B6EC2"
_GREYBG = "F2F4F8"
_thin   = Side(style="thin", color="B7BEC9")
_BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

# Cột bảng chi tiết: (tiêu đề, khoá dữ liệu trong dict item, độ rộng, canh)
_COLUMNS = [
    ("STT",          "_stt",        6,   "center"),
    ("MÃ CẤU KIỆN",  "item",        18,  "left"),
    ("MÔ TẢ",        "description", 26,  "left"),
    ("KÍCH THƯỚC",   "size",        16,  "left"),
    ("VẬT LIỆU",     "material",    14,  "left"),
    ("ĐVT",          "unit",        7,   "center"),
    ("SL",           "quantity",    8,   "center"),
    ("KL (kg)",      "weight",      10,  "right"),
    ("NGÀY NHẬP",    "import_date", 13,  "center"),
    ("NGÀY XUẤT",    "export_date", 13,  "center"),
    ("GHI CHÚ",      "remark",      18,  "left"),
]

# ════════════════════════════════════════════════════════════════
#  THÔNG TIN TRÊN BIÊN BẢN — SỬA TRỰC TIẾP Ở ĐÂY
#  (tên công ty, địa chỉ, tiêu đề, nhãn chữ ký). Sửa xong lưu file,
#   khởi động lại app là biên bản mới sẽ dùng nội dung này.
# ════════════════════════════════════════════════════════════════
COMPANY_NAME    = "CÔNG TY CỔ PHẦN CƠ KHÍ XÂY DỰNG AMECC"
COMPANY_ADDRESS = "KM 35 QUỐC LỘ 10 XÃ AN QUANG HẢI PHÒNG"
DOC_TITLE       = "BIÊN BẢN BÀN GIAO HÀNG HÓA"   # phần "— XUẤT KHO" tự thêm theo loại
SIGN_LEFT       = "BÊN GIAO"
SIGN_RIGHT      = "BÊN NHẬN"
SIGN_NOTE       = "(Ký, ghi rõ họ tên)"

_COMPANY = COMPANY_NAME   # giữ tương thích tên cũ


def _num(v):
    try:
        f = float(v)
        return int(f) if f == int(f) else round(f, 2)
    except Exception:
        return v if v not in (None, "None") else ""


def _datestr(v):
    s = str(v or "").strip()
    if not s or s.lower() in ("none", "nat", "nan"):
        return ""
    return s[:10]  # YYYY-MM-DD


def generate_handover_xlsx(handover_no: str, base_url: str, meta: dict,
                           item_rows: list[dict]) -> str:
    """Tạo file .xlsx biên bản, trả về đường dẫn file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BienBanBanGiao"
    ncol = len(_COLUMNS)
    last_col = get_column_letter(ncol)

    # Độ rộng cột
    for idx, (_, _, w, _a) in enumerate(_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    r = 1
    # ── Header công ty ──
    ws.merge_cells(f"A{r}:{last_col}{r}")
    c = ws[f"A{r}"]; c.value = _COMPANY
    c.font = Font(bold=True, size=12, color=_NAVY); c.alignment = Alignment(horizontal="center")
    r += 1
    ws.merge_cells(f"A{r}:{last_col}{r}")
    c = ws[f"A{r}"]; c.value = COMPANY_ADDRESS
    c.font = Font(size=9, italic=True, color="555555"); c.alignment = Alignment(horizontal="center")
    r += 2

    # ── Tiêu đề ──
    ws.merge_cells(f"A{r}:{last_col}{r}")
    kind = (meta.get("kind") or "").upper()
    title = DOC_TITLE
    if kind == "IMPORT": title += " — NHẬP KHO"
    elif kind == "EXPORT": title += " — XUẤT KHO"
    c = ws[f"A{r}"]; c.value = title
    c.font = Font(bold=True, size=16, color=_BLUE); c.alignment = Alignment(horizontal="center")
    r += 1
    ws.merge_cells(f"A{r}:{last_col}{r}")
    c = ws[f"A{r}"]; c.value = f"Số: {handover_no}"
    c.font = Font(bold=True, size=10); c.alignment = Alignment(horizontal="center")
    r += 2

    # ── Thông tin chung ──
    info = [
        ("Dự án:",      meta.get("project", "")),
        ("Khách hàng:", meta.get("customer", "")),
        ("Shipment:",   meta.get("shipment", "")),
        ("Ngày lập:",   datetime.now().strftime("%d/%m/%Y %H:%M")),
    ]
    # Nhãn gộp 2 cột (A:B) để không bị cắt; giá trị gộp từ cột C tới hết
    from openpyxl.utils import get_column_letter as _col
    lab_end = 2 if ncol >= 3 else 1
    val_start = lab_end + 1
    def _info_row(rr, label, val):
        ws.merge_cells(f"A{rr}:{_col(lab_end)}{rr}")
        cL = ws[f"A{rr}"]; cL.value = label
        cL.font = Font(bold=True, size=10); cL.alignment = Alignment(horizontal="left")
        ws.merge_cells(f"{_col(val_start)}{rr}:{last_col}{rr}")
        cV = ws[f"{_col(val_start)}{rr}"]; cV.value = str(val)
        cV.font = Font(size=10); cV.alignment = Alignment(horizontal="left")
    for label, val in info:
        _info_row(r, label, val); r += 1
    if meta.get("note"):
        _info_row(r, "Nội dung:", meta["note"]); r += 1
    r += 1

    # ── Bảng chi tiết: header ──
    hdr_fill = PatternFill("solid", fgColor=_NAVY)
    for idx, (title_c, _key, _w, _al) in enumerate(_COLUMNS, start=1):
        cell = ws.cell(row=r, column=idx, value=title_c)
        cell.font = Font(bold=True, color="FFFFFF", size=9)
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
    r += 1

    # ── Bảng chi tiết: dữ liệu ──
    total_qty = 0.0; total_wt = 0.0
    for i, it in enumerate(item_rows, start=1):
        it = dict(it); it["_stt"] = i
        it["remark"] = it.get("remark") or it.get("description_note") or ""
        for idx, (_t, key, _w, al) in enumerate(_COLUMNS, start=1):
            if key in ("import_date", "export_date"):
                val = _datestr(it.get(key))
            elif key in ("quantity", "weight"):
                val = _num(it.get(key))
            elif key == "_stt":
                val = i
            else:
                val = it.get(key, "") or ""
            cell = ws.cell(row=r, column=idx, value=val)
            cell.font = Font(size=9)
            cell.alignment = Alignment(horizontal=al, vertical="center")
            cell.border = _BORDER
        try: total_qty += float(it.get("quantity") or 0)
        except Exception: pass
        try: total_wt += float(it.get("weight") or 0)
        except Exception: pass
        r += 1

    # ── Dòng tổng ──
    ws.cell(row=r, column=1, value="TỔNG")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    tcell = ws.cell(row=r, column=1)
    tcell.font = Font(bold=True, size=9); tcell.alignment = Alignment(horizontal="right")
    tcell.fill = PatternFill("solid", fgColor=_GREYBG)
    qc = ws.cell(row=r, column=7, value=_num(total_qty))
    wc = ws.cell(row=r, column=8, value=_num(total_wt))
    for cc in (qc, wc):
        cc.font = Font(bold=True, size=9)
        cc.alignment = Alignment(horizontal="center")
        cc.fill = PatternFill("solid", fgColor=_GREYBG)
    for idx in range(1, ncol + 1):
        ws.cell(row=r, column=idx).border = _BORDER
    r += 2

    # ── QR code xác nhận ──
    confirm_url = f"{base_url.rstrip('/')}/delivery?id={_q(handover_no, safe='')}"
    qr_row = r
    if _HAS_QR:
        try:
            qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M,
                               box_size=4, border=2)
            qr.add_data(confirm_url); qr.make(fit=True)
            img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
            os.makedirs(QR_OUT_DIR, exist_ok=True)
            qr_png = os.path.join(QR_OUT_DIR, f"{handover_no}_qr.png")
            img.save(qr_png)
            xl_img = openpyxl.drawing.image.Image(qr_png)
            xl_img.width = 130; xl_img.height = 130
            ws.add_image(xl_img, f"A{qr_row}")
        except Exception as e:
            log_error("handover_qr", e)
    ws.merge_cells(start_row=qr_row, start_column=3, end_row=qr_row, end_column=ncol)
    note_cell = ws.cell(row=qr_row, column=3,
        value="↩ QUÉT MÃ QR (bên trái) để XÁC NHẬN BÀN GIAO.\n"
              "Khi xác nhận, toàn bộ cấu kiện trong biên bản này sẽ được ghi nhận ngày bàn giao.")
    note_cell.font = Font(size=9, italic=True, color="555555")
    note_cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[qr_row].height = 105
    r = qr_row + 2

    # ── Chữ ký ──
    half = max(1, ncol // 2)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=half)
    ws.merge_cells(start_row=r, start_column=half + 1, end_row=r, end_column=ncol)
    g = ws.cell(row=r, column=1, value=SIGN_LEFT)
    n = ws.cell(row=r, column=half + 1, value=SIGN_RIGHT)
    for cc in (g, n):
        cc.font = Font(bold=True, size=10); cc.alignment = Alignment(horizontal="center")
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=half)
    ws.merge_cells(start_row=r, start_column=half + 1, end_row=r, end_column=ncol)
    for col in (1, half + 1):
        cc = ws.cell(row=r, column=col, value=SIGN_NOTE)
        cc.font = Font(size=8, italic=True, color="888888")
        cc.alignment = Alignment(horizontal="center")
    ws.row_dimensions[r].height = 70

    # ── Lưu file ──
    os.makedirs(QR_OUT_DIR, exist_ok=True)
    out_path = os.path.join(QR_OUT_DIR, f"{handover_no}.xlsx")
    wb.save(out_path)
    return out_path
