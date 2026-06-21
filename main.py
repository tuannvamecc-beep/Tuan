"""
main.py — FastAPI application & routes (multi-project)
"""
import os, sys, threading, time
import asyncio
import hashlib, secrets, json
import requests as http_req
from datetime import datetime
from urllib.parse import quote

# ── Scheduler server-side (midnight sync) ─────────────────────
try:
    from apscheduler.schedulers.background import BackgroundScheduler
    _HAS_SCHEDULER = True
except ImportError:
    _HAS_SCHEDULER = False

import pandas as pd
import openpyxl

import shutil
from fastapi import FastAPI, Request, Form, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, RedirectResponse, FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from config import (
    PORT, APP_TITLE, APP_VERSION, BASE_DIR,
    QR_PRINT_OUT, QR_ZIP_OUT, TEMPLATES_DIR, STATIC_DIR,
    SHEET_NAME, DASHBOARD_REFRESH, WATCH_INTERVAL,
)
from ingest import (
    list_projects, read_project_cached, read_all_projects,
    get_project_excel, backup_project, prune_all_backups,
    log_error, invalidate_cache, invalidate_all_cache,
)
from tunnel   import get_tunnel_url, start_tunnel
from db       import (
    init_db, sync_all_projects, sync_project_to_db,
    query_items, get_kpi,
    get_distinct_values, get_last_sync, get_conn,
    handover_create, handover_get,
    handover_item_rows, handover_confirm,
    update_item, delete_items, audit, get_audit,
    staging_save, staging_get, staging_delete, staging_prune,
    # ── v2.5: module tables ──
    get_module_table, query_module_items,
    get_module_distinct, get_module_kpi, sync_module_to_db,
    backup_db, sso_jti_consume,
)
from handover import generate_handover_xlsx
import excel_io

# ─────────────────────────────────────────────────────────────
# APP
# ─────────────────────────────────────────────────────────────

if sys.stdout is None: sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None: sys.stderr = open(os.devnull, "w", encoding="utf-8")

app = FastAPI(title=APP_TITLE, version=APP_VERSION)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
templates = Jinja2Templates(directory=TEMPLATES_DIR)


# ─────────────────────────────────────────────────────────────
# ĐỒNG THỜI: khoá ghi Excel + ghi nguyên tử + chống watch tự kích hoạt
# ─────────────────────────────────────────────────────────────
# Mọi thao tác MỞ-GHI cùng một workbook (midnight 17h, db-to-excel thủ công,
# upload) phải đi qua khoá này để không ghi đè lẫn nhau → tránh HỎNG file .xlsx.
_EXCEL_WRITE_LOCK = threading.RLock()

# mtime của các file Excel do CHÍNH server vừa ghi → để _watch_projects bỏ qua,
# không sync ngược lại (chống vòng lặp watch ↔ midnight/db-to-excel, B7 cũ).
_SERVER_WRITES: dict[str, float] = {}

def _atomic_save_workbook(wb, path: str):
    """Ghi workbook an toàn & nguyên tử: lưu ra file tạm → os.replace, có khoá ghi
    chung nên không bao giờ hai tiến trình swap cùng lúc (chống hỏng .xlsx).
    Ghi nhớ mtime để _watch_projects bỏ qua. _EXCEL_WRITE_LOCK là RLock nên gọi
    được cả khi đã giữ khoá ở ngoài (cùng thread)."""
    tmp = f"{path}.tmp{os.getpid()}"
    with _EXCEL_WRITE_LOCK:
        wb.save(tmp)
        wb.close()
        os.replace(tmp, path)
        try:
            proj = os.path.splitext(os.path.basename(path))[0]
            _SERVER_WRITES[proj] = os.path.getmtime(path)
        except Exception:
            pass


# ─────────────────────────────────────────────────────────────
# BACKGROUND TASKS
# ─────────────────────────────────────────────────────────────

def _watch_projects():
    """Theo dõi Excel → sync DB + invalidate cache.

    - File CÓ SẴN lúc khởi động: đã được sync_all_projects() xử lý, nên chỉ
      ghi nhớ mtime ban đầu (seed) để không sync lặp lại vô ích.
    - File MỚI THÊM hoặc file ĐÃ SỬA khi server đang chạy: tự động sync.
    """
    # Seed: ghi nhớ các file có sẵn lúc khởi động (đã được sync ở startup)
    mtimes: dict[str, float] = {}
    for proj in list_projects():
        path = get_project_excel(proj)
        if os.path.exists(path):
            mtimes[proj] = os.path.getmtime(path)

    while True:
        time.sleep(WATCH_INTERVAL)
        try:
            for proj in list_projects():
                path = get_project_excel(proj)
                if not os.path.exists(path):
                    continue
                mt   = os.path.getmtime(path)
                prev = mtimes.get(proj)          # None = dự án mới chưa từng thấy

                # Bỏ qua file do CHÍNH server vừa ghi (midnight/db-to-excel) → không
                # sync ngược lại vô ích, tránh vòng lặp watch ↔ server (B7).
                if _SERVER_WRITES.get(proj) == mt:
                    mtimes[proj] = mt
                    continue

                # Đã thấy và không có thay đổi → bỏ qua
                if prev is not None and mt <= prev:
                    continue

                ts = datetime.now().strftime("%H:%M:%S")
                if prev is None:
                    print(f"[{ts}] New project: {proj}.xlsx — syncing...")
                else:
                    print(f"[{ts}] Detected change: {proj}.xlsx — syncing...")
                    time.sleep(2)  # chờ ghi file hoàn tất nếu là chỉnh sửa

                invalidate_cache(proj)
                df = read_project_cached(proj)
                sync_project_to_db(proj, df)
                mtimes[proj] = mt
                # Sửa/đặt file Excel trực tiếp trên đĩa cũng đẩy lên dashboard realtime
                _bump_db_version()

                # QR KHÔNG tạo tự động ở đây nữa — chỉ tạo khi người dùng bấm
                # "Xuất QR PDF" / "In QR" (tránh tự sinh ZIP & ghi log thừa).
        except Exception as e:
            log_error("watch_projects", e)


def _open_browser():
    import webbrowser
    # Mở trang ĐĂNG NHẬP (không vào thẳng dashboard) — bắt buộc qua đăng nhập
    for _ in range(30):
        time.sleep(0.5)
        try:
            r = http_req.get(f"http://localhost:{PORT}/login", timeout=1)
            if r.status_code == 200:
                webbrowser.open(f"http://localhost:{PORT}/login")
                print(f"[Browser] http://localhost:{PORT}/login")
                return
        except Exception:
            pass
    webbrowser.open(f"http://localhost:{PORT}/login")


# ─────────────────────────────────────────────────────────────
# AUTH HELPERS (forward-declared; _verify_token defined below)
# ─────────────────────────────────────────────────────────────

def _get_token(request: Request) -> str:
    """Lấy token đăng nhập từ header HOẶC cookie.

    Trả về token nào ĐANG có phiên hợp lệ — tránh trường hợp header (lưu ở
    localStorage) bị cũ/lệch so với cookie gây vòng lặp login↔dashboard.
    """
    hdr = request.headers.get("X-Auth-Token", "")
    ck  = request.cookies.get("qr_token", "")
    try:
        if hdr and session_get(hdr):
            return hdr
        if ck and session_get(ck):
            return ck
    except Exception:
        pass
    return hdr or ck

def _require_auth(request: Request) -> dict:
    """Trả về user data nếu hợp lệ, raise 401 nếu không."""
    data = _verify_token(_get_token(request))
    if not data:
        raise HTTPException(401, "Chưa đăng nhập hoặc phiên đã hết hạn.")
    return data

def _require_admin(request: Request) -> dict:
    """Trả về user data nếu là admin, raise 403 nếu không."""
    data = _require_auth(request)
    if data.get("role") != "admin":
        raise HTTPException(403, "Yêu cầu quyền admin.")
    _block_if_must_change(data)
    return data

# Các quyền có thể gán cho tài khoản (admin luôn có đủ)
#  scan = quét QR cập nhật Nhập/Xuất   confirm = xác nhận bàn giao   sync = đồng bộ DB ↔ Excel
ALL_PERMS = {"edit", "upload", "overwrite", "delete", "handover",
             "scan", "confirm", "sync",
             # ── Module permissions (v2.5) ──────────────────
             "view_production",  # xem tab Sản xuất
             "edit_production",  # cập nhật tiến độ / QC sản xuất
             "view_painting",    # xem tab Painting
             "edit_painting",    # cập nhật sơn / QC painting
             # ── Module Mạ (v2.7, đổi tên từ Xuất nhập kho) ──
             "view_warehouse",   # xem tab Mạ
             "edit_warehouse",   # cập nhật nhập/xuất Mạ
             }

# Module → quyền tối thiểu để thấy tab (None = mọi user đăng nhập)
MODULE_PERMS = {
    "production": "view_production",
    "warehouse":  "view_warehouse",   # v2.7: hiện lại, đổi tên "Mạ", đặt sau Production
    "painting":   "view_painting",
    "handover":   "handover",
}

def _user_perms(username: str, role: str) -> set:
    """Tập quyền hiệu lực của user. Admin = tất cả."""
    if role == "admin":
        return set(ALL_PERMS)
    acc = _load_accounts().get(username, {})
    return {p for p in (acc.get("permissions") or []) if p in ALL_PERMS}

def _require_perm(request: Request, perm: str) -> dict:
    """Yêu cầu user có quyền `perm` (admin luôn qua)."""
    data = _require_auth(request)
    _block_if_must_change(data)
    if data.get("role") == "admin":
        return data
    if perm not in _user_perms(data["username"], data.get("role", "user")):
        raise HTTPException(403, f"Không có quyền: {perm}.")
    return data


# ── Ép đổi mật khẩu mặc định (C2/2.3) ─────────────────────────
def _must_change_password(username: str) -> bool:
    try:
        return bool(_load_accounts().get(username, {}).get("must_change_password"))
    except Exception:
        return False

def _block_if_must_change(data: dict):
    """Chặn thao tác ghi/admin khi tài khoản còn dùng mật khẩu mặc định.
    Đăng nhập & xem dashboard vẫn được, nhưng phải đổi mật khẩu trước khi
    upload/sửa/xoá/quản trị — kể cả khi gọi thẳng API (không qua giao diện)."""
    if _must_change_password(data.get("username", "")):
        raise HTTPException(403,
            "Bạn đang dùng mật khẩu mặc định. Hãy đổi mật khẩu "
            "(POST /api/auth/change-password) trước khi thực hiện thao tác này.")


# ── Cookie phiên: bật Secure khi truy cập qua HTTPS (tunnel) ──
def _cookie_secure(request: Request) -> bool:
    xfp = request.headers.get("x-forwarded-proto", "").split(",")[0].strip().lower()
    return xfp == "https" or request.url.scheme == "https"

def _set_session_cookie(resp, request: Request, token: str):
    """Đặt cookie qr_token thống nhất: httponly + samesite=lax + Secure (nếu HTTPS)."""
    resp.set_cookie("qr_token", token, max_age=SESSION_TTL, httponly=True,
                    samesite="lax", secure=_cookie_secure(request))


# ── Redirect-back sau đăng nhập (?next=...) ───────────────────
def _safe_next(next_path: str) -> str:
    """Chỉ cho phép redirect nội bộ (bắt đầu bằng '/', không phải '//' hay '/\\').

    Tránh open-redirect (next=//evil.com hoặc next=https://evil.com).
    Mặc định về /dashboard nếu giá trị không hợp lệ/rỗng.
    """
    p = (next_path or "").strip()
    if not p or not p.startswith("/") or p.startswith("//") or p.startswith("/\\"):
        return "/dashboard"
    return p


# ─────────────────────────────────────────────────────────────
# ROUTES — STATIC / ROOT
# ─────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def root():
    return RedirectResponse(url="/dashboard", status_code=302)


# ─────────────────────────────────────────────────────────────
# ROUTES — TRACK (QR scan)
# ─────────────────────────────────────────────────────────────

@app.get("/track", response_class=HTMLResponse)
def track(request: Request, id: str):
    """
    QR scan entry point. Nhận biết luồng từ qr_id (đã chuẩn hoá DỰ ÁN/MÃ CK).
    """
    qr_id    = id.strip()
    authed   = bool(_verify_token(_get_token(request)))
    login_url = f"/login?next={quote(f'/track?id={qr_id}', safe='')}"

    paint_item = None
    prod_item = None
    plating_item = None

    try:
        with get_conn() as conn:
            paint_item = conn.execute("SELECT * FROM painting_items WHERE qr_id=?", (qr_id,)).fetchone()
            if paint_item: paint_item = dict(paint_item)
            
            prod_item = conn.execute("SELECT * FROM production_items WHERE qr_id=?", (qr_id,)).fetchone()
            if prod_item: prod_item = dict(prod_item)
            
            plating_item = conn.execute("SELECT * FROM items WHERE qr_id=?", (qr_id,)).fetchone()
            if plating_item: plating_item = dict(plating_item)
    except Exception as e:
        log_error("track", e)

    # Detect if any database table has a delivery date or handover number set
    has_delivery = False
    delivery_val = ""
    handover_no_val = ""
    for tbl_item in [paint_item, prod_item, plating_item]:
        if tbl_item:
            d = tbl_item.get("delivery")
            h = tbl_item.get("handover_no")
            if d and str(d).strip() not in ("", "None", "nan", "NaN"):
                has_delivery = True
                delivery_val = str(d).strip()
            if h and str(h).strip() not in ("", "None", "nan", "NaN"):
                has_delivery = True
                handover_no_val = str(h).strip()

    if has_delivery:
        if prod_item:
            prod_item["status"] = "HANDOVER"
            prod_item["delivery"] = delivery_val
            prod_item["handover_no"] = handover_no_val
        if paint_item:
            paint_item["status"] = "HANDOVER"
            paint_item["delivery"] = delivery_val
            paint_item["handover_no"] = handover_no_val
        if plating_item:
            plating_item["status"] = "HANDOVER"
            plating_item["delivery"] = delivery_val
            plating_item["handover_no"] = handover_no_val

        if paint_item:
            p_item = {k: ("" if v is None else v) for k, v in paint_item.items()}
            p_prod_item = {k: ("" if v is None else v) for k, v in prod_item.items()} if prod_item else None
            return templates.TemplateResponse(request=request, name="painting_status.html",
                context={"item": p_item, "prod_item": p_prod_item, "object_id": qr_id, "authed": authed, "login_url": login_url, "flow": "painting"})
        else:
            target_item = plating_item if plating_item else prod_item
            pl_item = {k: ("" if v is None else v) for k, v in target_item.items() if not k.startswith("_") and k not in ("id","src_file","updated_at","ref_date")}
            pl_item["status"] = "HANDOVER"
            return templates.TemplateResponse(request=request, name="status.html",
                context={"item": pl_item, "object_id": qr_id, "authed": authed, "login_url": login_url})

    # 1. Đang ở Production (hoặc đã Shop Out nhưng có lưu vết)
    if prod_item:
        item = {k: ("" if v is None else v) for k, v in prod_item.items()}
        if not item.get("date_shop_out"):
            # Chưa Shop Out -> đang ở Production
            return templates.TemplateResponse(request=request, name="production_status.html",
                context={"item": item, "object_id": qr_id, "authed": authed, "login_url": login_url})
        else:
            # Đã Shop Out -> Kiểm tra remark để điều hướng
            remark_lower = str(item.get("remark", "")).lower()
            if "painting" in remark_lower or "sơn" in remark_lower:
                if paint_item:
                    p_item = {k: ("" if v is None else v) for k, v in paint_item.items()}
                    return templates.TemplateResponse(request=request, name="painting_status.html",
                        context={"item": p_item, "prod_item": item, "object_id": qr_id, "authed": authed, "login_url": login_url, "flow": "painting"})
                else:
                    return templates.TemplateResponse(request=request, name="error.html",
                        context={"message": f"Chưa có dữ liệu Sơn cho cấu kiện: {qr_id} (Đã Shop Out nhưng thiếu dữ liệu Sơn)"})
            elif "galvanized" in remark_lower or "mạ" in remark_lower:
                if plating_item:
                    pl_item = {k: ("" if v is None else v) for k, v in plating_item.items() if not k.startswith("_") and k not in ("id","src_file","updated_at","ref_date")}
                    return templates.TemplateResponse(request=request, name="status.html",
                        context={"item": pl_item, "object_id": qr_id, "authed": authed, "login_url": login_url})
                else:
                    return templates.TemplateResponse(request=request, name="error.html",
                        context={"message": f"Chưa có dữ liệu Mạ cho cấu kiện: {qr_id} (Đã Shop Out nhưng thiếu dữ liệu Mạ)"})
            else:
                # Không đi Sơn/Mạ -> kết thúc ở Production
                return templates.TemplateResponse(request=request, name="production_status.html",
                    context={"item": item, "object_id": qr_id, "authed": authed, "login_url": login_url})

    # 2. Upload trực tiếp vào Sơn (không qua Production)
    if paint_item:
        item = {k: ("" if v is None else v) for k, v in paint_item.items()}
        return templates.TemplateResponse(request=request, name="painting_status.html",
            context={"item": item, "prod_item": None, "object_id": qr_id, "authed": authed, "login_url": login_url, "flow": "painting"})

    # 3. Upload trực tiếp vào Mạ (không qua Production)
    if plating_item:
        item = {k: ("" if v is None else v) for k, v in plating_item.items() if not k.startswith("_") and k not in ("id","src_file","updated_at","ref_date")}
        return templates.TemplateResponse(request=request, name="status.html",
            context={"item": item, "object_id": qr_id, "authed": authed, "login_url": login_url})

    # 4. Fallback: Chưa có trong DB, đọc từ file Excel
    parts = qr_id.split("/", 1)
    if len(parts) == 2:
        proj_name  = parts[0]
        excel_file = get_project_excel(proj_name)
        if os.path.exists(excel_file):
            try:
                df = read_project_cached(proj_name)
                row = df[df["__qr_id__"] == qr_id]
                if not row.empty:
                    item_data = {k: v for k, v in row.iloc[0].items() if not k.startswith("_")}
                    return templates.TemplateResponse(request=request, name="status.html",
                        context={"item": item_data, "object_id": qr_id, "authed": authed, "login_url": login_url})
            except Exception:
                pass

    return templates.TemplateResponse(request=request, name="error.html",
        context={"message": f"Không tìm thấy dữ liệu cho cấu kiện: {qr_id}"})



# ─────────────────────────────────────────────────────────────
# ROUTES — UPDATE STATUS
# ─────────────────────────────────────────────────────────────

@app.post("/update-status")
def update_status(request: Request,
                  object_id: str = Form(...), status_column: str = Form(...)):
    """
    Khi quét QR → CHỈ ghi vào DB, KHÔNG ghi vào Excel.
    Yêu cầu đăng nhập (admin hoặc user). Excel được ghi lại lúc 17:00 mỗi ngày.
    """
    # Bắt buộc đăng nhập — nếu chưa thì chuyển về trang login (form trên trình duyệt),
    # kèm ?next= để sau khi đăng nhập quay lại đúng trang cấu kiện này.
    user = _verify_token(_get_token(request))
    if not user:
        next_url = f"/login?next={quote(f'/track?id={object_id}', safe='')}"
        return RedirectResponse(url=next_url, status_code=303)
    # Cần quyền 'scan' để đổi trạng thái kho (admin luôn có) → cho phép tài khoản CHỈ XEM
    if user.get("role") != "admin" and "scan" not in _user_perms(user["username"], user.get("role", "user")):
        raise HTTPException(403, "Tài khoản của bạn không có quyền cập nhật Nhập/Xuất.")

    if status_column not in {"IMPORT", "EXPORT", "BLASTING", "PACKING"}:
        raise HTTPException(400, "Trạng thái không hợp lệ.")

    today = datetime.now().strftime("%Y-%m-%d")

    try:
        # Chỉ cập nhật DB — nhẹ, nhanh, không đụng file Excel
        update_item_status_db(object_id, status_column, today)
    except ValueError as e:
        # Lỗi nghiệp vụ (vd: EXPORT trước IMPORT) → trả về trang lỗi thân thiện
        log_error("update_status_order", e)
        raise HTTPException(400, str(e))
    except Exception as e:
        log_error("update_status_db", e)
        raise HTTPException(500, f"Lỗi ghi DB: {e}")

    return RedirectResponse(url=f"/track?id={quote(object_id, safe='/')}", status_code=303)


@app.post("/api/update-status")
async def api_update_status(request: Request):
    """JSON API version — dùng cho mobile scanner. Cần quyền 'scan' (admin luôn có)."""
    _require_perm(request, "scan")
    body = await request.json()
    object_id     = (body.get("object_id") or "").strip()
    status_column = (body.get("status_column") or "").strip().upper()
    if not object_id:
        raise HTTPException(400, "Thiếu object_id")
    if status_column not in {"IMPORT", "EXPORT", "BLASTING", "PACKING"}:
        raise HTTPException(400, "status_column phải là IMPORT, EXPORT, BLASTING hoặc PACKING")
    today = datetime.now().strftime("%Y-%m-%d")
    try:
        update_item_status_db(object_id, status_column, today)
    except ValueError as e:
        # Lỗi nghiệp vụ (vd: EXPORT trước IMPORT) → 400, không phải 500
        log_error("api_update_status_order", e)
        raise HTTPException(400, str(e))
    except Exception as e:
        log_error("api_update_status", e)
        raise HTTPException(500, f"Lỗi ghi DB: {e}")
    return {"status": "ok", "object_id": object_id, "column": status_column, "date": today}


# ─────────────────────────────────────────────────────────────
# (ĐÃ GỠ) ROUTES — QR PRINT
# Chức năng "Xuất QR PDF" (tạo lại tem QR + tải ZIP) đã được loại bỏ theo yêu cầu.
# Việc quét QR vẫn hoạt động bình thường qua URL /track?id=PROJECT/ITEM.
# ─────────────────────────────────────────────────────────────


# ─────────────────────────────────────────────────────────────
# ROUTES — DASHBOARD PAGE
# ─────────────────────────────────────────────────────────────

@app.get("/login", response_class=HTMLResponse)
async def login_page(request: Request, next: str = ""):
    """Trang đăng nhập riêng.

    Hỗ trợ ?next=<đường dẫn> để sau khi đăng nhập quay lại đúng trang vừa
    yêu cầu (vd: /track?id=PROJECT/ITEM) — tránh phải vào dashboard rồi
    quét/tìm lại cấu kiện.
    """
    safe_next = _safe_next(next)
    # Nếu đã có token hợp lệ thì redirect thẳng tới next (hoặc dashboard)
    token = request.headers.get("X-Auth-Token", "") or request.cookies.get("qr_token", "")
    if token and _verify_token(token):
        return RedirectResponse(url=safe_next, status_code=302)
    return templates.TemplateResponse(request=request, name="login.html",
        context={"next": safe_next})


@app.get("/sso")
def sso_login(request: Request, token: str = ""):
    """Nhận token hand-off từ Portal chung → tạo phiên v2.1 → vào dashboard.

    Cho phép đăng nhập một lần: user đăng nhập ở Portal (tài khoản V20), bấm tab
    'Xuất nhập' sẽ tới đây kèm ?token=<JWT>. Verify bằng secret chung (sso.py).
    """
    try:
        import sso as _sso
        data = _sso.verify(token)
    except Exception:
        data = None
    if not data:
        return RedirectResponse(url="/login", status_code=302)
    # Chống DÙNG LẠI: token chuyển giao chỉ tiêu thụ được 1 lần (theo jti).
    if not sso_jti_consume(data.get("jti", ""), float(data.get("exp", time.time()))):
        log_error("sso_replay", Exception(f"jti reused: {data.get('jti')}"))
        return RedirectResponse(url="/login", status_code=302)
    role = "admin" if data.get("role") == "admin" else "user"
    tk = _make_token(data.get("sub", "user"), role)
    resp = RedirectResponse(url="/dashboard", status_code=302)
    _set_session_cookie(resp, request, tk)
    return resp


@app.get("/dashboard", response_class=HTMLResponse)
def dashboard(request: Request):
    # Server-side auth check — redirect to /login nếu chưa đăng nhập
    user = _verify_token(_get_token(request))
    if not user:
        return RedirectResponse(url="/login", status_code=302)

    projects  = get_distinct_values("project")
    customers = get_distinct_values("customer")
    shipments = get_distinct_values("shipment")

    # Fallback: đọc thẳng từ file nếu DB chưa có gì
    if not projects:
        projects = list_projects()

    return templates.TemplateResponse(request=request, name="dashboard.html",
        context={
            "projects":          projects,
            "customers":         customers,
            "shipments":         shipments,
            "tunnel_url":        get_tunnel_url() or f"http://localhost:{PORT}",
            "dashboard_refresh": DASHBOARD_REFRESH,
            "app_version":       APP_VERSION,
            # Vai trò được server xác thực qua cookie → frontend không cần token
            # trong localStorage để biết quyền (tránh vòng lặp login↔dashboard).
            "current_user":      {
                "username":    user["username"],
                "role":        user["role"],
                "permissions": sorted(_user_perms(user["username"], user["role"])),
            },
        })


# ─────────────────────────────────────────────────────────────
# ROUTES — API: DASHBOARD DATA  (từ SQLite)
# ─────────────────────────────────────────────────────────────

@app.get("/api/dashboard-data")
def api_dashboard_data(
    request:   Request,
    module:    str = "warehouse",   # v2.5: chọn bảng DB theo module
    project:   str = "",
    customer:  str = "",
    shipment:  str = "",
    date_from: str = "",
    date_to:   str = "",
    stage:     str = "ALL",
):
    _require_auth(request)
    # ── Tách đa trị (phân tách bằng dấu phẩy) ──
    def _multi(s):
        return [x.strip() for x in str(s).split(",") if x.strip() and x.strip().upper() != "ALL"]
    sel_proj  = _multi(project)
    sel_cust  = _multi(customer)
    sel_ship  = _multi(shipment)
    sel_stage = [s.upper() for s in _multi(stage)]

    # ── v2.5: chọn bảng theo module ──────────────────────────
    tbl = get_module_table(module)

    # ── 1. Lọc NGAY trong SQL (project/customer/shipment/ngày) — B1 ────
    clauses, params = ["1=1"], []
    def _in(col, vals):
        clauses.append(f"{col} IN ({','.join('?' * len(vals))})")
        params.extend(vals)
    if sel_proj: _in("project", sel_proj)
    if sel_cust: _in("customer", sel_cust)
    if sel_ship: _in("shipment", sel_ship)
    if date_from:
        clauses.append("ref_date != '' AND substr(ref_date,1,10) >= ?"); params.append(date_from[:10])
    if date_to:
        clauses.append("ref_date != '' AND substr(ref_date,1,10) <= ?"); params.append(date_to[:10])
        
    if module == "handover":
        cond = " AND ".join(clauses)
        sql = f"""
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM production_items 
            WHERE qr_id NOT IN (SELECT qr_id FROM painting_items)
              AND qr_id NOT IN (SELECT qr_id FROM items)
              AND ({cond})
            UNION ALL
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   '' AS dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM painting_items
            WHERE ({cond})
            UNION ALL
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM items
            WHERE ({cond}) AND qr_id NOT IN (SELECT qr_id FROM painting_items)
            ORDER BY project, item
        """
        params = params + params + params
    else:
        sql = f"SELECT * FROM {tbl} WHERE {' AND '.join(clauses)} ORDER BY project, item"

    rows = []
    db_empty = False
    try:
        with get_conn() as conn:
            rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
            if not rows:
                db_empty = conn.execute(f"SELECT COUNT(*) FROM {tbl}").fetchone()[0] == 0
    except Exception as e:
        log_error("api_dashboard_query", e)

    # Fallback Excel CHỈ khi DB hoàn toàn trống (lần đầu chưa sync)
    if db_empty:
        try:
            df = read_all_projects("")
            rows = df.fillna("").to_dict(orient="records")
            def _rv(r, *keys):
                for k in keys:
                    v = r.get(k, "")
                    if v not in (None, "") and str(v).strip().lower() not in ("nan","none","nat"):
                        return str(v).strip()
                return ""
            if sel_proj or sel_cust or sel_ship:
                rows = [r for r in rows if
                        (not sel_proj or _rv(r,"project","PROJECT")   in sel_proj) and
                        (not sel_cust or _rv(r,"customer","CUSTOMER") in sel_cust) and
                        (not sel_ship or _rv(r,"shipment","SHIPMENT","SHIP","LOT") in sel_ship)]
        except Exception as e:
            log_error("api_fallback", e)
            rows = []

    tunnel = get_tunnel_url() or f"http://localhost:{PORT}"

    # ── 2. Helper: lấy giá trị từ nhiều key khả năng ─────────
    def _v(r, *keys):
        for k in keys:
            v = r.get(k, "")
            if v and str(v).strip() not in ("", "nan", "None", "NaN"):
                return str(v).strip()
        return ""

    def _is_date(v):
        return bool(v and str(v).strip() not in ("", "nan", "None", "NaN"))

    # ── 3. Build table + tính KPI ─────────────────────────────
    table = []
    total = imported = exported = pending = 0
    total_qty = 0
    total_weight = 0.0
    by_proj: dict = {}

    for r in rows:
        proj      = _v(r, "project",     "PROJECT")
        item      = _v(r, "item",        "ITEM")
        cust      = _v(r, "customer",    "CUSTOMER")
        imp_date  = _v(r, "import_date", "IMPORT")
        exp_date  = _v(r, "export_date", "EXPORT")
        has_imp   = _is_date(imp_date)
        has_exp   = _is_date(exp_date)
        delivery  = _v(r, "delivery",    "Delivery",  "DELIVERY")
        packing   = _v(r, "packing_no",  "Packing No","PACKING_NO","PACKINGNO")
        remark    = _v(r, "remark",      "Remark",    "REMARK","description","DESCRIPTION","note","NOTE")
        qr_id     = _v(r, "qr_id",      "__qr_id__")
        dwg       = _v(r, "dwg",        "DWG",        "DRAWING", "BAN VE")
        shipment  = _v(r, "shipment",   "SHIPMENT",   "SHIP",    "LOT")
        unit      = _v(r, "unit",       "UNIT",       "DVT")

        try: qty = float(_v(r, "quantity", "Q'TY", "QTY", "QUANTITY") or 0)
        except: qty = 0.0
        try: wt = float(_v(r, "weight", "WEIGHT") or 0)
        except: wt = 0.0

        # Determine status
        db_status = _v(r, "status")
        if db_status == "PACKING":
            status = "PACKING"
        elif db_status == "WAITING" and module != "handover":
            # Giữ trạng thái CHỜ (painting/galv chưa hoàn thành Sản xuất → chưa quét được)
            # — không suy lại từ ngày để không hiển thị nhầm thành PENDING.
            status = "WAITING"
        elif module == "handover":
            has_del = _is_date(delivery)
            has_shop_out = _is_date(_v(r, "date_shop_out"))
            has_workshop_exp = has_exp or has_shop_out
            if has_del:
                status = "DONE"
            elif has_workshop_exp:
                status = "EXPORT"
            else:
                status = "PENDING"
        elif module == "production":
            has_start = _is_date(_v(r, "date_start"))
            has_shop_out = _is_date(_v(r, "date_shop_out"))
            if has_shop_out:
                status = "EXPORT"
            elif has_start:
                status = "IMPORT"
            else:
                status = "PENDING"
        else: # warehouse/painting
            has_bla = _is_date(_v(r, "blasting_date"))
            if has_exp:
                status = "EXPORT"
            elif has_bla:
                status = "BLASTING"
            elif has_imp:
                status = "IMPORT"
            else:
                status = "PENDING"

        # Lọc theo công đoạn (đa trị)
        if sel_stage:
            keep = False
            for stg in sel_stage:
                if stg == "IMPORT" and status in ("IMPORT", "BLASTING", "EXPORT", "PACKING", "DONE"):
                    keep = True
                elif stg == "BLASTING" and status in ("BLASTING", "EXPORT", "PACKING", "DONE"):
                    keep = True
                elif stg == "EXPORT" and status in ("EXPORT", "PACKING", "DONE"):
                    keep = True
                elif stg == "PACKING" and status in ("PACKING", "DONE"):
                    keep = True
                elif stg == "PENDING" and status in ("PENDING", "WAITING"):
                    keep = True
            if not keep:
                continue

        total        += 1
        total_qty    += qty          # giữ nguyên số thực, KHÔNG cắt cụt phần lẻ
        total_weight += wt

        if module == "handover":
            if status in ("EXPORT", "PACKING", "DONE"):
                imported += 1
            if status == "DONE":
                exported += 1
            if status in ("PENDING", "EXPORT", "PACKING"):
                pending += 1
        else:
            if status in ("IMPORT", "BLASTING", "EXPORT", "PACKING"):
                imported += 1
            if status in ("EXPORT", "PACKING"):
                exported += 1
            if status in ("PENDING", "WAITING"):
                pending += 1

        if proj not in by_proj:
            by_proj[proj] = {"count":0,"qty":0.0,"weight":0.0,"imported":0,"exported":0}
        bp = by_proj[proj]
        bp["count"]   += 1
        bp["qty"]     += qty
        bp["weight"]  += wt
        if module == "handover":
            if status in ("EXPORT", "PACKING", "DONE"): bp["imported"] += 1
            if status == "DONE": bp["exported"] += 1
        else:
            if status in ("IMPORT", "BLASTING", "EXPORT", "PACKING"): bp["imported"] += 1
            if status in ("EXPORT", "PACKING"): bp["exported"] += 1

        size_val = _v(r, "size",     "SIZE")
        mat_val  = _v(r, "material", "MATERIAL")
        data_row = {
            "PROJECT":    proj,
            "CUSTOMER":   cust,
            "ITEM":       item,
            "Q'TY":       int(qty) if qty == int(qty) else qty,
            "WEIGHT":     int(wt)  if wt  == int(wt)  else wt,
            "UNIT":       unit,
            "SIZE":       size_val,
            "MATERIAL":   mat_val,
            "IMPORT":     imp_date,
            "EXPORT":     exp_date,
            "Delivery":   delivery,
            "Packing No": packing,
            "Remark":     remark,
            "DWG":        dwg,
            "SHIPMENT":   shipment,
            "STATUS":     status,
            "QR_URL":     f"{tunnel}/track?id={qr_id}" if qr_id else "",
            "blasting":   _v(r, "blasting"),
            "blasting_date": _v(r, "blasting_date"),
            "packing_date":  _v(r, "packing_date"),
        }
        if module == "production":
            data_row.update({
                "date_start":     _v(r, "date_start"),
                "date_fitup":     _v(r, "date_fitup"),
                "date_welding":   _v(r, "date_welding"),
                "date_shop_out":  _v(r, "date_shop_out"),
                "progress_pct":   _v(r, "progress_pct"),
                "qc_status":      _v(r, "qc_status"),
                "qc_date":        _v(r, "qc_date"),
                "qc_note":        _v(r, "qc_note"),
                "qc_by":          _v(r, "qc_by"),
                "plan_date":      _v(r, "plan_date"),
                "actual_date":    _v(r, "actual_date")
            })
            
        table.append(data_row)

    # ── 4. KPI ────────────────────────────────────────────────
    # Weight: hiển thị kg, nếu >= 1000 thì chuyển sang tấn
    if total_weight >= 1000:
        weight_display = round(total_weight / 1000, 2)
        weight_unit    = "T"
    else:
        weight_display = round(total_weight, 1)
        weight_unit    = "kg"

    progress_pct = round(exported / total * 100, 1) if total else 0.0

    # Hiển thị số nguyên nếu là số tròn, ngược lại làm tròn 2 chữ số
    total_qty_disp = int(total_qty) if float(total_qty) == int(total_qty) else round(total_qty, 2)

    kpi = {
        "total":        total,
        "imported":     imported,
        "exported":     exported,
        "pending":      pending,
        "total_qty":    total_qty_disp,
        "total_weight": weight_display,
        "weight_unit":  weight_unit,
        "progress_pct": progress_pct,
        "stage_counts": {
            "IMPORT":  imported,
            "EXPORT":  exported,
            "PENDING": pending,
        },
    }

    # ── 5. By-project list (cho biểu đồ) ─────────────────────
    by_proj_list = []
    for p, d in sorted(by_proj.items()):
        w = d["weight"]
        wd = round(w / 1000, 3) if weight_unit == "T" else round(w, 1)
        q = d["qty"]
        by_proj_list.append({
            "PROJECT":  p,
            "count":    d["count"],
            "qty":      int(q) if float(q) == int(q) else round(q, 2),
            "weight":   wd,
            "imported": d["imported"],
            "exported": d["exported"],
        })

    return {
        "kpi":          kpi,
        "by_project":   by_proj_list,
        "by_month":     [],
        "status_chart": [
            {"status": "IMPORT",  "count": imported},
            {"status": "EXPORT",  "count": exported},
            {"status": "PENDING", "count": pending},
        ],
        "table": table,
        "meta": {
            "projects":  list_projects(),
            "last_sync": get_last_sync(),
        },
    }


# ─────────────────────────────────────────────────────────────
# ROUTES — UPLOAD & PROJECT MANAGEMENT
# ─────────────────────────────────────────────────────────────

@app.get("/projects", response_class=HTMLResponse)
def projects_page(request: Request):
    """Trang quản lý dự án — upload, xem, xoá. Chỉ admin."""
    data = _verify_token(_get_token(request))
    if not data:
        return RedirectResponse(url="/login", status_code=302)
    if data.get("role") != "admin":
        # User thường không có quyền quản lý dự án → quay lại dashboard
        return RedirectResponse(url="/dashboard", status_code=302)

    proj_list = list_projects()
    stats = []
    for p in proj_list:
        excel = get_project_excel(p)
        try:
            rows  = query_items(project=p)
            kpi   = get_kpi(rows) if rows else {}
            mtime = datetime.fromtimestamp(os.path.getmtime(excel)).strftime("%d/%m/%Y %H:%M")
            fsize = round(os.path.getsize(excel) / 1024, 1)
        except Exception:
            kpi, mtime, fsize = {}, "—", 0
        stats.append({
            "name":     p,
            "total":    kpi.get("total", 0),
            "exported": kpi.get("exported", 0),
            "pending":  kpi.get("pending", 0),
            "progress": kpi.get("progress_pct", 0),
            "weight":   kpi.get("total_weight", 0),
            "weight_unit": kpi.get("weight_unit", "T"),
            "modified": mtime,
            "size_kb":  fsize,
        })
    return templates.TemplateResponse(request=request, name="projects.html",
        context={"projects": stats, "app_version": APP_VERSION})


@app.post("/api/upload")
async def upload_project(
    request:      Request,
    file:         UploadFile = File(...),
    project_name: str = Form(""),
    module_name:  str = Form("production"),
    force_replace: bool = Form(False),
):
    """
    Upload file Excel vào thư mục projects/.
    - Mỗi file Excel chỉ được chứa đúng 1 dự án (1 giá trị PROJECT duy nhất
      trong cột PROJECT) — nếu có nhiều giá trị, từ chối.
    - Mã cấu kiện (ITEM) phải DUY NHẤT trong file và không chứa ký tự '/'.
    - Nếu người dùng nhập project_name: phải khớp với PROJECT trong file
      (không phân biệt hoa/thường) — nếu không khớp, từ chối.
    - Nếu không nhập project_name: tự lấy theo PROJECT trong file
      (fallback: tên file nếu cột PROJECT trống).

    UPLOAD LẠI dự án ĐÃ CÓ = TRỘN, KHÔNG thay thế file gốc:
      • Cấu kiện mới  → thêm dòng vào file gốc.
      • Ô đang trống   → điền giá trị từ file mới.
      • Ô khác giá trị → XUNG ĐỘT: không tự ghi đè; người có quyền 'overwrite'
        duyệt từng ô qua /api/upload/resolve (trả status='needs_approval').
      • KHÔNG đụng ngày Nhập/Xuất/Trạng thái (quét QR) & Delivery/Packing (bàn giao).
    """
    user = _require_perm(request, "upload")
    is_admin = user.get("role") == "admin"
    can_overwrite = is_admin or ("overwrite" in _user_perms(user["username"], user.get("role", "user")))
    from config import PROJECTS_DIR, KNOWN_COLS
    import tempfile
    from ingest import detect_sheet_and_header, find_col, val_is_empty

    original = file.filename or "unknown.xlsx"
    if not original.lower().endswith(".xlsx"):
        raise HTTPException(400, "Chỉ hỗ trợ file .xlsx")

    project_name = project_name.strip()
    if not project_name:
        raise HTTPException(400, "Vui lòng chọn tên dự án.")
    if project_name not in list_projects():
        raise HTTPException(400, f"Dự án '{project_name}' không tồn tại trong hệ thống.")

    MAX_UPLOAD_BYTES = 50 * 1024 * 1024  # 50 MB
    # Đọc theo từng khối, dừng ngay khi vượt ngưỡng (không nạp vô hạn vào RAM)
    chunks, size = [], 0
    while True:
        chunk = await file.read(1024 * 1024)  # 1 MB mỗi lần
        if not chunk:
            break
        size += len(chunk)
        if size > MAX_UPLOAD_BYTES:
            raise HTTPException(400, "File quá lớn. Tối đa 50 MB.")
        chunks.append(chunk)
    content = b"".join(chunks)
    if size == 0:
        raise HTTPException(400, "File rỗng.")

    # ── Validate trên file TẠM trước — không đụng tới dữ liệu dự án hiện có
    #    nếu file mới không hợp lệ ───────────────────────────────────────
    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir=PROJECTS_DIR)
    sheet, safe_name, dest = None, None, None
    try:
        with os.fdopen(tmp_fd, "wb") as f:
            f.write(content)

        # 1) Phải dò được sheet + dòng tiêu đề có cột PROJECT và ITEM
        try:
            sheet, header_row = detect_sheet_and_header(tmp_path)
        except Exception as e:
            try:
                import openpyxl as xl
                wb = xl.load_workbook(tmp_path, read_only=True)
                sheets = wb.sheetnames
                wb.close()
                sheet_info = f" Các sheet hiện có: {', '.join(sheets)}."
            except Exception:
                sheet_info = ""
            raise HTTPException(400,
                f"File không hợp lệ: không tìm thấy dòng tiêu đề chứa cột "
                f"PROJECT và ITEM.{sheet_info} ({e})")

        # 2) Lấy các giá trị PROJECT thực tế trong file (đọc Excel = nặng → thread riêng)
        df_check = await asyncio.to_thread(
            pd.read_excel, tmp_path, sheet_name=sheet, skiprows=header_row, dtype=str)
        df_check.columns = df_check.columns.str.strip()
        proj_col = find_col(list(df_check.columns), *KNOWN_COLS["PROJECT"])

        excel_projects = set()
        if proj_col:
            excel_projects = {
                str(v).strip() for v in df_check[proj_col]
                if not val_is_empty(v)
            }

        # 3) Một file Excel chỉ được chứa đúng 1 dự án
        if len(excel_projects) > 1:
            raise HTTPException(400,
                "File chứa nhiều hơn 1 dự án ở cột PROJECT "
                f"({', '.join(sorted(excel_projects))}). "
                "Mỗi file Excel chỉ được chứa đúng 1 dự án.")

        excel_proj = next(iter(excel_projects)) if excel_projects else ""

        # 3b) QUY TẮC: số lượng (Q'TY) của mỗi cấu kiện PHẢI = 1
        #     (mỗi dòng = 1 cấu kiện có QR riêng). Sai → báo lỗi, KHÔNG nạp.
        qty_col  = find_col(list(df_check.columns), *KNOWN_COLS["QUANTITY"])
        item_col = find_col(list(df_check.columns), *KNOWN_COLS["ITEM"])
        if qty_col and item_col:
            bad = []
            for _, rr in df_check.iterrows():
                it = rr.get(item_col)
                if val_is_empty(it):
                    continue
                try:
                    q = float(str(rr.get(qty_col, "")).replace(",", "").strip())
                except Exception:
                    q = None
                if q != 1:
                    bad.append(str(it).strip())
            if bad:
                preview = ", ".join(bad[:10]) + ("…" if len(bad) > 10 else "")
                raise HTTPException(400,
                    "Sai định dạng: cột số lượng (Q'TY) phải = 1 cho mỗi cấu kiện "
                    f"(mỗi dòng = 1 cấu kiện). {len(bad)} dòng sai: {preview}. "
                    "Vui lòng tách thành từng dòng SL=1 rồi tải lại — file chưa được nạp.")

        # 3c) QUY TẮC: mã cấu kiện (ITEM) không được TRÙNG trong cùng 1 file và
        #     không được chứa ký tự '/'. Khoá định danh là "PROJECT/ITEM"; trùng
        #     mã → 2 cấu kiện bị gộp thành 1 (mất dữ liệu) khi ghi DB; ký tự '/'
        #     trong mã làm sai khi tách project/item lúc quét QR.
        if item_col:
            counts: dict[str, int] = {}
            slashed: list[str] = []
            for v in df_check[item_col]:
                if val_is_empty(v):
                    continue
                key = str(v).strip()
                counts[key] = counts.get(key, 0) + 1
                if "/" in key:
                    slashed.append(key)
            dups = [k for k, c in counts.items() if c > 1]
            if dups:
                preview = ", ".join(sorted(dups)[:10]) + ("…" if len(dups) > 10 else "")
                raise HTTPException(400,
                    f"Mã cấu kiện (ITEM) bị TRÙNG trong file: {preview}. "
                    "Mỗi cấu kiện phải có mã DUY NHẤT trong dự án (khoá định danh là "
                    "'DỰ ÁN/MÃ CK'). Vui lòng sửa cho mỗi mã là duy nhất rồi tải lại "
                    "— file chưa được nạp.")
            if slashed:
                preview = ", ".join(sorted(set(slashed))[:10]) + ("…" if len(set(slashed)) > 10 else "")
                raise HTTPException(400,
                    f"Mã cấu kiện (ITEM) không được chứa ký tự '/': {preview}. "
                    "Ký tự '/' dùng để tách 'DỰ ÁN/MÃ CK' nên sẽ làm sai khi quét QR. "
                    "Vui lòng đổi mã rồi tải lại — file chưa được nạp.")

        # 4) Xác định tên dự án cuối cùng
        if not excel_proj or excel_proj.upper() != project_name.upper():
            raise HTTPException(400,
                f'Tên dự án được chọn ("{project_name}") không khớp với PROJECT '
                f'trong file ("{excel_proj}").')
        final_name = project_name

        safe_name = "".join(c for c in final_name if c.isalnum() or c in ("-", "_")).strip()
        if not safe_name:
            raise HTTPException(400,
                "Không xác định được tên dự án hợp lệ — vui lòng nhập tên dự án "
                "(chỉ gồm chữ, số, - và _).")

        # ── Global Uniqueness Check ─────────────────────────────────────
        import ingest
        df_check = ingest.normalize_columns(df_check)
        uploaded_items = []
        for _, row in df_check.iterrows():
            item_val = str(row.get("ITEM") or "").strip()
            if not item_val:
                continue
            qr_id = f"{final_name}/{item_val}"
            remark_raw = row.get("REMARK")
            remark_val = "" if val_is_empty(remark_raw) else str(remark_raw).strip()
            uploaded_items.append({"qr_id": qr_id, "remark": remark_val})

        qr_ids = [item["qr_id"] for item in uploaded_items]
        if qr_ids:
            with get_conn() as conn:
                if module_name == "painting":
                    conflicts = []
                    chunk_size = 500
                    for i in range(0, len(qr_ids), chunk_size):
                        chunk = qr_ids[i:i+chunk_size]
                        placeholders = ",".join(["?"] * len(chunk))
                        rows = conn.execute(f"SELECT qr_id FROM items WHERE qr_id IN ({placeholders}) AND project != ?", chunk + [final_name]).fetchall()
                        conflicts.extend([r["qr_id"] for r in rows])
                    if conflicts:
                        raise HTTPException(400, f"Các cấu kiện sau đã tồn tại trong module Mạ (Galvanized): {', '.join(conflicts[:10])}" + ("..." if len(conflicts) > 10 else ""))
                
                elif module_name == "warehouse":
                    conflicts = []
                    chunk_size = 500
                    for i in range(0, len(qr_ids), chunk_size):
                        chunk = qr_ids[i:i+chunk_size]
                        placeholders = ",".join(["?"] * len(chunk))
                        rows = conn.execute(f"SELECT qr_id FROM painting_items WHERE qr_id IN ({placeholders}) AND project != ?", chunk + [final_name]).fetchall()
                        conflicts.extend([r["qr_id"] for r in rows])
                    if conflicts:
                        raise HTTPException(400, f"Các cấu kiện sau đã tồn tại trong module Sơn (Painting): {', '.join(conflicts[:10])}" + ("..." if len(conflicts) > 10 else ""))
                
                elif module_name == "production":
                    paint_routed = []
                    galv_routed = []
                    for item in uploaded_items:
                        rem_lower = item["remark"].lower()
                        if "painting" in rem_lower or "sơn" in rem_lower:
                            paint_routed.append(item["qr_id"])
                        elif "galvanized" in rem_lower or "mạ" in rem_lower:
                            galv_routed.append(item["qr_id"])
                    
                    conflicts_galv = []
                    if paint_routed:
                        chunk_size = 500
                        for i in range(0, len(paint_routed), chunk_size):
                            chunk = paint_routed[i:i+chunk_size]
                            placeholders = ",".join(["?"] * len(chunk))
                            rows = conn.execute(f"SELECT qr_id FROM items WHERE qr_id IN ({placeholders}) AND project != ?", chunk + [final_name]).fetchall()
                            conflicts_galv.extend([r["qr_id"] for r in rows])
                            
                    conflicts_paint = []
                    if galv_routed:
                        chunk_size = 500
                        for i in range(0, len(galv_routed), chunk_size):
                            chunk = galv_routed[i:i+chunk_size]
                            placeholders = ",".join(["?"] * len(chunk))
                            rows = conn.execute(f"SELECT qr_id FROM painting_items WHERE qr_id IN ({placeholders}) AND project != ?", chunk + [final_name]).fetchall()
                            conflicts_paint.extend([r["qr_id"] for r in rows])
                            
                    if conflicts_galv or conflicts_paint:
                        all_conflicts = conflicts_galv + conflicts_paint
                        raise HTTPException(400, f"Các cấu kiện sau đã tồn tại ở phân xưởng khác: {', '.join(all_conflicts[:10])}" + ("..." if len(all_conflicts) > 10 else ""))

        # ── Hợp lệ ──────────────────────────────────────────────────────
        dest = os.path.join(PROJECTS_DIR, f"{safe_name}.xlsx")
        is_reupload = os.path.exists(dest)
        merge_plan = None

        if force_replace and is_reupload:
            with get_conn() as conn:
                conn.execute("DELETE FROM production_items WHERE project = ?", (safe_name,))
                conn.execute("DELETE FROM painting_items WHERE project = ?", (safe_name,))
                conn.execute("DELETE FROM items WHERE project = ?", (safe_name,))
                conn.execute("DELETE FROM handover_items WHERE qr_id LIKE ? || '/%'", (safe_name,))
            is_reupload = False

        if not is_reupload:
            # DỰ ÁN MỚI: đưa file vào nguyên trạng (không có gì để trộn).
            with _EXCEL_WRITE_LOCK:
                shutil.move(tmp_path, dest)
                try:
                    _SERVER_WRITES[safe_name] = os.path.getmtime(dest)
                except Exception:
                    pass
            tmp_path = None
        else:
            # UPLOAD LẠI: TUYỆT ĐỐI KHÔNG thay thế file gốc — chỉ TRỘN vào file gốc:
            #   • thêm dòng mới (cấu kiện chưa có) + điền vào ô đang TRỐNG → ghi ngay,
            #   • ô đã có giá trị mà file mới KHÁC → xung đột, để DUYỆT ghi đè từng ô.
            import openpyxl as _xl
            with _EXCEL_WRITE_LOCK:
                merge_plan = excel_io.compute_merge(dest, tmp_path)
                if merge_plan["added"] or merge_plan["filled"]:
                    backup_project(safe_name)               # backup trước khi sửa file gốc
                    wb = _xl.load_workbook(dest)
                    ws = wb[merge_plan["sheet"]]
                    n_added, n_filled = excel_io.apply_fills_and_rows(
                        ws, merge_plan["hdr1"], merge_plan)
                    _atomic_save_workbook(wb, dest)         # ghi nguyên tử, có khoá
                else:
                    n_added = n_filled = 0
            merge_plan["n_added"]  = n_added
            merge_plan["n_filled"] = n_filled
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(400, f"Lỗi xử lý file: {e}")
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)

    # ── Sync DB từ file gốc (đã trộn). Đọc Excel + UPSERT = nặng → thread riêng ──
    try:
        invalidate_cache(safe_name)
        def _read_sync():
            d = read_project_cached(safe_name)
            return sync_project_to_db(safe_name, d, module_name=module_name)
        n = await asyncio.to_thread(_read_sync)
    except Exception as e:
        log_error("upload_sync", e)
        return {"status": "uploaded_with_warning", "project": safe_name, "warning": str(e)}

    # Báo cho MỌI dashboard đang mở tải lại (dữ liệu Excel mới nhất → DB → dashboard)
    _bump_db_version()

    # ── Dự án MỚI ──
    if not is_reupload:
        audit(user.get("username", ""), "upload_project", safe_name, f"{n} dòng (dự án mới)")
        return {"status": "ok", "project": safe_name, "rows": n,
                "file": dest, "sheets": [sheet], "added": n, "filled": 0}

    # ── Upload LẠI (đã trộn) ──
    n_added   = merge_plan["n_added"]
    n_filled  = merge_plan["n_filled"]
    conflicts = merge_plan["conflicts"]
    audit(user.get("username", ""), "merge_upload", safe_name,
          f"thêm {n_added} dòng, điền {n_filled} ô trống, {len(conflicts)} ô xung đột")

    result = {"status": "ok", "project": safe_name, "rows": n,
              "added": n_added, "filled": n_filled, "conflict_count": len(conflicts)}
    if not conflicts:
        return result
    if not can_overwrite:
        # Không có quyền 'overwrite' → giữ nguyên giá trị gốc, chỉ thông báo.
        result["status"] = "ok_with_note"
        result["note"] = (
            f"Đã thêm {n_added} dòng mới và điền {n_filled} ô trống. Có "
            f"{len(conflicts)} ô khác giá trị so với file gốc, nhưng bạn KHÔNG có "
            "quyền ghi đè nên đã GIỮ NGUYÊN giá trị gốc. Liên hệ admin nếu cần ghi đè.")
        return result
    # Có quyền duyệt → tạo token + xếp hàng các xung đột chờ duyệt từng ô.
    staging_prune()
    token = secrets.token_hex(8)
    staging_save(token, safe_name, conflicts)
    result["status"]    = "needs_approval"
    result["token"]     = token
    result["conflicts"] = conflicts[:500]   # giới hạn payload UI
    return result


@app.post("/api/upload/resolve")
async def resolve_upload_conflicts(request: Request):
    """Duyệt GHI ĐÈ các ô xung đột từ lần upload lại. Cần quyền 'overwrite'.

    Body: {"token": "...", "approvals": [{"qr_id": "...", "colkey": "..."}]}
      - approvals = các ô được chọn ghi đè (giá trị mới lấy từ hàng đợi server,
        KHÔNG tin giá trị do client gửi). Ô không chọn → giữ nguyên giá trị gốc.
      - approvals rỗng → bỏ qua tất cả (xoá hàng đợi, không ghi gì).
    """
    user = _require_perm(request, "overwrite")
    body = await request.json()
    token = (body.get("token") or "").strip()
    approvals = body.get("approvals") or []
    if not token:
        raise HTTPException(400, "Thiếu token.")

    staged = staging_get(token)
    if not staged:
        raise HTTPException(404, "Phiên duyệt đã hết hạn hoặc không tồn tại.")
    project = staged[0]["project"]

    # Tập (qr_id, colkey) được duyệt; tra giá trị mới TỪ HÀNG ĐỢI (không tin client)
    want = {(str(a.get("qr_id") or "").strip(), str(a.get("colkey") or "").strip())
            for a in approvals if a.get("qr_id") and a.get("colkey")}
    items = [{"qr_id": s["qr_id"], "colkey": s["colkey"], "value": s["new_value"]}
             for s in staged if (s["qr_id"], s["colkey"]) in want]

    written = 0
    if items:
        from config import PROJECTS_DIR
        import openpyxl as _xl
        dest = os.path.join(PROJECTS_DIR, f"{project}.xlsx")
        if not os.path.exists(dest):
            raise HTTPException(404, f"Không tìm thấy file dự án: {project}.xlsx")
        try:
            def _apply():
                with _EXCEL_WRITE_LOCK:
                    backup_project(project)
                    sheet, hdr0 = excel_io.detect_sheet_and_header(dest)
                    wb = _xl.load_workbook(dest)
                    ws = wb[sheet]
                    cnt = excel_io.apply_overwrites(ws, hdr0 + 1, items)
                    _atomic_save_workbook(wb, dest)
                    return cnt
            written = await asyncio.to_thread(_apply)
            invalidate_cache(project)
            await asyncio.to_thread(
                lambda: sync_project_to_db(project, read_project_cached(project)))
        except Exception as e:
            log_error("resolve_upload", e)
            raise HTTPException(500, f"Lỗi ghi đè: {e}")

    staging_delete(token)   # tiêu thụ xong → xoá hàng đợi (kể cả khi bỏ qua hết)
    skipped = len(staged) - written
    audit(user.get("username", ""), "merge_overwrite", project,
          f"ghi đè {written} ô, bỏ qua {skipped} ô")
    if written:
        _bump_db_version()  # dashboard cập nhật realtime
    return {"status": "ok", "project": project, "overwritten": written, "skipped": skipped}


@app.delete("/api/projects/{project_name}")
def delete_project(project_name: str, request: Request):
    """Xoá dự án — di chuyển file vào deleted_backup/. Cần quyền 'delete' + lưu vết."""
    user = _require_perm(request, "delete")
    from config import DEL_BAK_DIR
    excel = get_project_excel(project_name)
    if not os.path.exists(excel):
        raise HTTPException(404, f"Không tìm thấy: {project_name}.xlsx")

    ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(DEL_BAK_DIR, f"{project_name}_{ts}.xlsx")
    shutil.move(excel, dst)
    invalidate_cache(project_name)

    # Xoá khỏi DB trên tất cả các phân xưởng
    removed = 0
    try:
        with get_conn() as conn:
            cur1 = conn.execute("DELETE FROM production_items WHERE project = ?", (project_name,))
            cur2 = conn.execute("DELETE FROM painting_items WHERE project = ?", (project_name,))
            cur3 = conn.execute("DELETE FROM items WHERE project = ?", (project_name,))
            cur4 = conn.execute("DELETE FROM handover_items WHERE qr_id LIKE ? || '/%'", (project_name,))
            removed = cur1.rowcount + cur2.rowcount + cur3.rowcount + cur4.rowcount
    except Exception as e:
        log_error("delete_db", e)

    audit(user.get("username", ""), "delete_project", project_name,
          f"{removed} cấu kiện, backup: {os.path.basename(dst)}")
    _bump_db_version()
    return {"status": "ok", "moved_to": dst, "removed": removed}


@app.get("/api/projects/{project_name}/download")
def download_project(project_name: str, request: Request):
    """Tải về file Excel của dự án."""
    _require_auth(request)
    excel = get_project_excel(project_name)
    if not os.path.exists(excel):
        raise HTTPException(404, f"Không tìm thấy: {project_name}.xlsx")
    return FileResponse(excel, filename=f"{project_name}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ─────────────────────────────────────────────────────────────
# ROUTES — API: SYNC DB
# ─────────────────────────────────────────────────────────────

@app.post("/api/sync")
def api_sync(request: Request, project: str = "", force_dates: bool = False, module_name: str = "production"):
    """Đồng bộ Excel → SQLite thủ công.
    force_dates=True: GHI ĐÈ ngày Nhập/Xuất theo Excel (Excel thắng) — dùng khi
    cần sửa ngày sai bằng cách sửa file rồi nạp lại. Mặc định giữ 'scan thắng'."""
    user = _require_perm(request, "sync")
    try:
        if project:
            invalidate_cache(project)
            df = read_project_cached(project)
            n  = sync_project_to_db(project, df, force_dates=force_dates, module_name=module_name)
            result = {"status": "ok", "project": project, "rows": n, "force_dates": force_dates}
        else:
            invalidate_all_cache()
            n = sync_all_projects(force_dates=force_dates, module_name=module_name)
            result = {"status": "ok", "total_rows": n, "force_dates": force_dates}
        if force_dates:
            audit(user.get("username", ""), "force_sync_from_excel",
                  project or "ALL", "ghi đè ngày Nhập/Xuất từ Excel")
        _bump_db_version()   # mọi dashboard tải lại theo Excel mới nhất
        return result
    except Exception as e:
        raise HTTPException(500, str(e))


# ─────────────────────────────────────────────────────────────
# ROUTES — API: HEALTH & DEBUG
# ─────────────────────────────────────────────────────────────

@app.get("/api/status")
def api_status(request: Request):
    _require_auth(request)
    projs = list_projects()
    sync  = get_last_sync()
    return {
        "status":     "ok",
        "version":    APP_VERSION,
        "projects":   projs,
        "project_count": len(projs),
        "tunnel_url": get_tunnel_url(),
        "last_sync":  sync,
        "time":       datetime.now().isoformat(),
    }


@app.get("/api/projects")
def api_projects(request: Request):
    """Danh sách dự án + thống kê nhanh."""
    _require_auth(request)
    result = []
    for p in list_projects():
        try:
            rows = query_items(project=p)
            kpi  = get_kpi(rows) if rows else {}
            result.append({
                "name":      p,
                "total":     kpi.get("total", 0),
                "exported":  kpi.get("exported", 0),
                "imported":  kpi.get("imported", 0),
                "pending":   kpi.get("pending", 0),
                "progress":  kpi.get("progress_pct", 0),
                "weight":    kpi.get("total_weight", 0),
                "weight_unit": kpi.get("weight_unit", "T"),
            })
        except Exception as e:
            result.append({"name": p, "error": str(e)})
    return result


@app.get("/api/columns/{project}")
def api_columns(project: str, request: Request):
    """Debug: xem tên sheet, dòng tiêu đề và tên cột thực tế của 1 dự án."""
    _require_admin(request)
    import pandas as pd
    from ingest import detect_sheet_and_header
    excel = get_project_excel(project)
    if not os.path.exists(excel):
        raise HTTPException(404, f"Không tìm thấy: {project}.xlsx")
    try:
        sheet, header_row = detect_sheet_and_header(excel)
    except Exception as e:
        raise HTTPException(400, str(e))
    df = pd.read_excel(excel, sheet_name=sheet,
                       skiprows=header_row, dtype=str, nrows=2)
    df.columns = df.columns.str.strip()
    return {
        "project":      project,
        "sheet":        sheet,
        "header_row":   header_row + 1,   # 1-based cho người đọc
        "raw_columns":  list(df.columns),
        "sample":       df.fillna("").head(1).to_dict(orient="records"),
    }


# ─────────────────────────────────────────────────────────────
# TOÀN VẸN DỮ LIỆU — đối chiếu DB (nguồn gốc) ↔ Excel (bản sao)
# ─────────────────────────────────────────────────────────────

def _integrity_report() -> list[dict]:
    """Đối chiếu DB ↔ Excel theo từng dự án (CHẨN ĐOÁN, không sửa gì).
    Trả về [{project, excel, db, missing_in_db, missing_in_excel, in_sync}]."""
    db_by_src: dict[str, set] = {}
    try:
        with get_conn() as conn:
            for r in conn.execute("SELECT src_file, qr_id FROM items"):
                if r["src_file"] and r["qr_id"]:
                    db_by_src.setdefault(r["src_file"], set()).add(r["qr_id"])
    except Exception as e:
        log_error("integrity_db", e)

    report = []
    for p in list_projects():
        excel_qr: set = set()
        try:
            df = read_project_cached(p)
            if "__qr_id__" in df.columns:
                excel_qr = {str(x).strip() for x in df["__qr_id__"].tolist() if str(x).strip()}
        except Exception as e:
            log_error(f"integrity_excel_{p}", e)
        db_qr   = db_by_src.get(p, set())
        miss_db = sorted(excel_qr - db_qr)     # có ở Excel, thiếu ở DB
        miss_xl = sorted(db_qr - excel_qr)     # có ở DB, thiếu ở Excel
        report.append({
            "project":          p,
            "excel":            len(excel_qr),
            "db":               len(db_qr),
            "missing_in_db":    miss_db[:50],
            "missing_in_excel": miss_xl[:50],
            "in_sync":          (not miss_db and not miss_xl),
        })
    return report


@app.get("/api/integrity")
def api_integrity(request: Request):
    """Kiểm tra toàn vẹn DB ↔ Excel theo từng dự án (admin)."""
    _require_admin(request)
    rep    = _integrity_report()
    issues = [r for r in rep if not r["in_sync"]]
    return {"status": "ok", "projects": len(rep),
            "out_of_sync": len(issues), "report": rep}


@app.get("/api/consistency")
def api_consistency(request: Request):
    """Báo cáo CHẨN ĐOÁN: qr_id nằm ở nhiều bảng & metadata dùng chung đang LỆCH (admin)."""
    _require_admin(request)
    from db import consistency_report
    return {"status": "ok", **consistency_report()}


@app.post("/api/consistency/reconcile")
def api_consistency_reconcile(request: Request):
    """Đồng nhất metadata dùng chung giữa các bảng cho mọi qr_id tồn tại ở >1 bảng (admin)."""
    _require_admin(request)
    from db import reconcile_metadata
    with get_conn() as conn:
        fixed = reconcile_metadata(conn)
    _bump_db_version()
    return {"status": "ok", "fields_fixed": fixed}


# ─────────────────────────────────────────────────────────────
# AUTH — Đăng nhập / Xác thực tài khoản
# ─────────────────────────────────────────────────────────────

# QUAN TRỌNG: auth.json phải nằm ở BASE_DIR (cạnh .exe khi đóng gói) — KHÔNG dùng
# __file__, vì khi đóng gói PyInstaller __file__ trỏ vào _internal\ (bị ghi đè mỗi
# lần cập nhật → mất hết tài khoản & reset admin về mặc định). Đặt cùng projects\/db\.
AUTH_FILE = os.path.join(BASE_DIR, "auth.json")

# Vai trò hợp lệ. "admin" toàn quyền; "user" chỉ xem + quét QR cập nhật trạng thái.
VALID_ROLES = {"admin", "user"}
SESSION_TTL = 86400 * 7   # 7 ngày (rút từ 30 — an toàn hơn khi lộ ra Internet)

# ── Băm mật khẩu: PBKDF2-HMAC-SHA256 có salt (chuẩn, trong thư viện chuẩn) ──
_PBKDF2_ROUNDS = 200_000

def _hash_password(password: str, salt: bytes | None = None) -> str:
    if salt is None:
        salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, _PBKDF2_ROUNDS)
    return f"pbkdf2_sha256${_PBKDF2_ROUNDS}${salt.hex()}${dk.hex()}"

def _verify_password(password: str, stored: str) -> tuple[bool, bool]:
    """Trả về (khớp, cần_nâng_cấp_hash).

    Hỗ trợ cả hash cũ (sha256 trần 64 ký tự hex) để không khoá tài khoản hiện có;
    nếu khớp hash cũ → báo cần nâng cấp sang PBKDF2.
    """
    if not stored:
        return (False, False)
    if stored.startswith("pbkdf2_sha256$"):
        try:
            _, rounds, salt_hex, hash_hex = stored.split("$", 3)
            dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"),
                                     bytes.fromhex(salt_hex), int(rounds))
            return (secrets.compare_digest(dk.hex(), hash_hex), False)
        except Exception:
            return (False, False)
    # Hash cũ: sha256 trần
    legacy = hashlib.sha256(password.encode("utf-8")).hexdigest()
    if secrets.compare_digest(legacy, stored):
        return (True, True)   # khớp nhưng cần nâng cấp
    return (False, False)


def _normalize_role(role: str) -> str:
    r = (role or "").strip().lower()
    if r in ("viewer", "user", ""):
        return "user"
    if r == "admin":
        return "admin"
    return "user"


def _load_accounts() -> dict:
    # Đọc TRƯỚC: nếu đã có auth.json thì trả về ngay — KHÔNG tính hash mặc định.
    # (Trước đây luôn dựng `default` với _hash_password('admin123') ở đầu hàm → mỗi
    #  lần kiểm tra quyền lại chạy 200k vòng PBKDF2 vô ích; nay chỉ tính khi cần.)
    try:
        if os.path.exists(AUTH_FILE):
            return json.loads(open(AUTH_FILE, encoding="utf-8").read())
    except Exception:
        pass
    # Lần đầu (chưa có auth.json): KHÔNG dùng mật khẩu mặc định cố định (admin123) vì
    # app có thể lộ ra Internet ngay khi khởi động → ai cũng biết mật khẩu mặc định.
    # Sinh mật khẩu admin NGẪU NHIÊN, in 1 lần ra console để chủ máy lấy; vẫn buộc đổi.
    gen_pw = secrets.token_urlsafe(12)
    default = {
        "admin": {
            "password_hash": _hash_password(gen_pw),
            "role": "admin",
            "must_change_password": True,  # buộc đổi mật khẩu ở lần đăng nhập đầu
        }
    }
    _save_accounts(default)
    try:
        bar = "=" * 64
        print(f"\n{bar}\n  [Auth] KHỞI TẠO TÀI KHOẢN QUẢN TRỊ LẦN ĐẦU\n"
              f"        Tài khoản : admin\n"
              f"        Mật khẩu  : {gen_pw}\n"
              f"        → Hãy đăng nhập và ĐỔI MẬT KHẨU ngay. Chuỗi này chỉ hiện 1 lần.\n{bar}\n")
    except Exception:
        pass
    return default


_ACCOUNTS_LOCK = threading.Lock()

def _save_accounts(accounts: dict):
    """Ghi auth.json NGUYÊN TỬ + có khoá: tránh hỏng file nếu 2 thao tác quản trị
    ghi đồng thời (ghi ra file tạm rồi os.replace)."""
    with _ACCOUNTS_LOCK:
        tmp = f"{AUTH_FILE}.tmp{os.getpid()}"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(accounts, f, indent=2, ensure_ascii=False)
        os.replace(tmp, AUTH_FILE)


def _migrate_account_perms():
    """Khi BỔ SUNG quyền mới, giữ nguyên hành vi cũ cho tài khoản ĐANG CÓ:
    trước đây mọi user đăng nhập đều quét QR cập nhật trạng thái ('scan') và xác nhận
    bàn giao ('confirm') được → cấp sẵn 2 quyền này cho user cũ để không gián đoạn vận
    hành. 'qrprint'/'sync' trước chỉ admin nên KHÔNG tự cấp. Chạy 1 lần (cờ _perms_v2).
    v2.7: module Mạ (warehouse) trước đây luôn hiện (perm=None) → cấp sẵn 'view_warehouse'
    + 'edit_warehouse' cho user cũ để không mất quyền khi module này cần permission riêng."""
    try:
        accounts = _load_accounts()
        changed = False
        for _u, v in list(accounts.items()):
            is_admin = _normalize_role(v.get("role", "user")) == "admin"
            if is_admin:
                continue
            perms = {p for p in (v.get("permissions") or []) if p in ALL_PERMS}

            if not v.get("_perms_v2"):
                perms.update({"scan", "confirm"})
                v["_perms_v2"] = True
                changed = True

            if not v.get("_perms_v3"):
                perms.update({"view_warehouse", "edit_warehouse"})
                v["_perms_v3"] = True
                changed = True

            v["permissions"] = sorted(perms)
        if changed:
            _save_accounts(accounts)
            print("[Auth] Đã migrate quyền tài khoản (v2/v3) cho user hiện có.")
    except Exception as e:
        log_error("migrate_account_perms", e)


# ── Token: lưu bền trong SQLite (không mất khi restart) + ký bằng SECRET_KEY ──
from db import session_create, session_get, session_delete, session_cleanup, session_clear_all
from config import SECRET_KEY
import hmac as _hmac

def _sign(raw: str) -> str:
    """Chữ ký HMAC-SHA256 (rút gọn) cho token phiên — dùng SECRET_KEY (hết mã chết)."""
    return _hmac.new(SECRET_KEY.encode(), raw.encode(), hashlib.sha256).hexdigest()[:24]

def _make_token(username: str, role: str) -> str:
    raw = secrets.token_hex(32)
    token = f"{raw}.{_sign(raw)}"          # raw + chữ ký → phát hiện token giả mạo
    session_create(token, username, role, time.time() + SESSION_TTL)
    return token

def _verify_token(token: str) -> dict | None:
    if not token:
        return None
    # Token mới dạng <raw>.<sig>: kiểm tra chữ ký trước (loại nhanh token giả, không
    # cần truy vấn DB). Token cũ (không có '.') vẫn chấp nhận để không đăng xuất hàng
    # loạt — sẽ tự thay bằng token có ký khi người dùng đăng nhập lại.
    if "." in token:
        raw, _, sig = token.rpartition(".")
        if not secrets.compare_digest(sig, _sign(raw)):
            return None
    return session_get(token)


# ── Chống dò mật khẩu: giới hạn số lần đăng nhập sai theo (IP + username) ──
# Khoá theo cặp IP|username (không theo riêng username) để KẺ XẤU KHÔNG thể khoá
# tài khoản người khác chỉ bằng cách spam sai mật khẩu username đó; đồng thời cả
# văn phòng sau một IP NAT cũng không bị khoá lây vì khác username.
_LOGIN_FAILS: dict[str, list] = {}
_LOGIN_FAIL_LOCK = threading.Lock()
_LOGIN_MAX_FAILS = 8     # tối đa số lần sai
_LOGIN_WINDOW    = 600   # trong 10 phút → bị khoá tạm

def _client_ip(request: Request) -> str:
    """IP thực của client — ưu tiên X-Forwarded-For/CF-Connecting-IP khi sau tunnel."""
    xff = request.headers.get("x-forwarded-for", "")
    if xff:
        return xff.split(",")[0].strip()
    cf = request.headers.get("cf-connecting-ip", "")
    if cf:
        return cf.strip()
    return request.client.host if request.client else "?"

def _login_retry_after(key: str) -> int:
    """Số giây còn phải chờ nếu đang bị khoá (0 = không bị khoá)."""
    now = time.time()
    with _LOGIN_FAIL_LOCK:
        fails = [t for t in _LOGIN_FAILS.get(key, []) if now - t < _LOGIN_WINDOW]
        _LOGIN_FAILS[key] = fails
        if len(fails) >= _LOGIN_MAX_FAILS:
            return max(1, int(_LOGIN_WINDOW - (now - fails[0])))
    return 0

def _login_record_fail(key: str):
    with _LOGIN_FAIL_LOCK:
        _LOGIN_FAILS.setdefault(key, []).append(time.time())

def _login_clear(key: str):
    with _LOGIN_FAIL_LOCK:
        _LOGIN_FAILS.pop(key, None)


@app.post("/api/auth/login")
async def auth_login(request: Request):
    body = await request.json()
    username = (body.get("username") or "").strip()
    password = (body.get("password") or "").strip()

    # Chặn dò mật khẩu: khoá tạm sau quá nhiều lần sai (theo IP + username)
    rl_key = f"{_client_ip(request)}|{username}"
    retry = _login_retry_after(rl_key)
    if retry > 0:
        raise HTTPException(429,
            f"Đăng nhập sai quá nhiều lần. Vui lòng thử lại sau ~{retry} giây.")

    accounts = _load_accounts()
    user_data = accounts.get(username)
    if not user_data:
        _login_record_fail(rl_key)
        raise HTTPException(401, "Sai tên đăng nhập hoặc mật khẩu.")

    ok, needs_upgrade = _verify_password(password, user_data.get("password_hash", ""))
    if not ok:
        _login_record_fail(rl_key)
        raise HTTPException(401, "Sai tên đăng nhập hoặc mật khẩu.")

    _login_clear(rl_key)  # đăng nhập đúng → xoá bộ đếm sai

    # Nâng cấp hash cũ (sha256) sang PBKDF2 ngay khi đăng nhập thành công
    if needs_upgrade:
        try:
            user_data["password_hash"] = _hash_password(password)
            accounts[username] = user_data
            _save_accounts(accounts)
        except Exception as e:
            log_error("auth_upgrade_hash", e)

    role = _normalize_role(user_data.get("role", "user"))
    session_cleanup()  # dọn phiên hết hạn
    token = _make_token(username, role)
    resp = JSONResponse({
        "token": token, "username": username, "role": role,
        "permissions": sorted(_user_perms(username, role)),
        "must_change_password": bool(user_data.get("must_change_password", False)),
    })
    _set_session_cookie(resp, request, token)
    return resp


@app.get("/api/auth/verify")
async def auth_verify(request: Request):
    data = _verify_token(_get_token(request))
    if not data:
        raise HTTPException(401, "Token không hợp lệ hoặc đã hết hạn.")
    return {"username": data["username"], "role": data["role"],
            "permissions": sorted(_user_perms(data["username"], data["role"]))}


@app.post("/api/auth/logout")
async def auth_logout(request: Request):
    # Xoá phiên theo cả header lẫn cookie
    session_delete(_get_token(request))
    resp = JSONResponse({"status": "ok"})
    resp.delete_cookie("qr_token")
    return resp


@app.post("/api/auth/change-password")
async def change_password(request: Request):
    """Đổi mật khẩu của chính người dùng đang đăng nhập."""
    data = _require_auth(request)
    body = await request.json()
    old_pw = (body.get("old_password") or "").strip()
    new_pw = (body.get("new_password") or "").strip()
    if len(new_pw) < 6:
        raise HTTPException(400, "Mật khẩu mới phải có ít nhất 6 ký tự.")
    accounts = _load_accounts()
    me = accounts.get(data["username"])
    if not me:
        raise HTTPException(404, "Không tìm thấy tài khoản.")
    ok, _ = _verify_password(old_pw, me.get("password_hash", ""))
    if not ok:
        raise HTTPException(401, "Mật khẩu hiện tại không đúng.")
    me["password_hash"] = _hash_password(new_pw)
    me["must_change_password"] = False
    accounts[data["username"]] = me
    _save_accounts(accounts)
    return {"status": "ok"}


def _clean_perms(lst) -> list:
    return sorted({p for p in (lst or []) if p in ALL_PERMS})


@app.get("/api/auth/accounts")
async def list_accounts(request: Request):
    _require_admin(request)
    accounts = _load_accounts()
    out = []
    for u, v in accounts.items():
        role = _normalize_role(v.get("role", "user"))
        out.append({
            "username":    u,
            "role":        role,
            "permissions": sorted(ALL_PERMS) if role == "admin"
                           else _clean_perms(v.get("permissions")),
        })
    return out


@app.get("/api/auth/perms")
async def list_perm_keys(request: Request):
    """Danh sách các quyền có thể gán (cho UI render ô tick)."""
    _require_admin(request)
    labels = {
        "scan":             "Cập nhật Nhập/Xuất (quét QR)",
        "edit":             "Sửa chi tiết",
        "upload":           "Upload file Excel",
        "overwrite":        "Ghi đè dự án đã có",
        "delete":           "Xóa dữ liệu (dòng/dự án)",
        "handover":         "Lập biên bản bàn giao",
        "confirm":          "Xác nhận bàn giao",
        "sync":             "Đồng bộ DB ↔ Excel",
        "view_production":  "Xem module Sản xuất",
        "edit_production":  "Cập nhật tiến độ / QC Sản xuất",
        "view_warehouse":   "Xem module Mạ",
        "edit_warehouse":   "Cập nhật nhập/xuất Mạ",
        "view_painting":    "Xem module Painting",
        "edit_painting":    "Cập nhật sơn / QC Painting",
    }
    order = ["scan", "edit", "upload", "overwrite", "delete",
             "handover", "confirm", "sync",
             "view_production", "edit_production",
             "view_warehouse",  "edit_warehouse",
             "view_painting",   "edit_painting"]
    return [{"key": k, "label": labels[k]} for k in order]


@app.post("/api/auth/accounts")
async def create_account(request: Request):
    _require_admin(request)
    body = await request.json()
    username = (body.get("username") or "").strip()
    password = (body.get("password") or "").strip()
    role = _normalize_role(body.get("role", "user"))
    perms = _clean_perms(body.get("permissions"))
    if not username or not password:
        raise HTTPException(400, "Username và password không được để trống.")
    if len(password) < 6:
        raise HTTPException(400, "Mật khẩu phải có ít nhất 6 ký tự.")
    accounts = _load_accounts()
    if username in accounts:
        raise HTTPException(409, f"Tài khoản '{username}' đã tồn tại.")
    accounts[username] = {"password_hash": _hash_password(password),
                          "role": role, "permissions": perms}
    _save_accounts(accounts)
    return {"status": "ok", "username": username, "role": role, "permissions": perms}


@app.post("/api/auth/accounts/{username}/role")
async def set_account_role(username: str, request: Request):
    """Đổi vai trò của một tài khoản (admin only)."""
    data = _require_admin(request)
    body = await request.json()
    role = _normalize_role(body.get("role", "user"))
    accounts = _load_accounts()
    if username not in accounts:
        raise HTTPException(404, "Không tìm thấy tài khoản.")
    if username == data["username"] and role != "admin":
        raise HTTPException(400, "Không thể tự hạ quyền admin của chính mình.")
    accounts[username]["role"] = role
    _save_accounts(accounts)
    return {"status": "ok", "username": username, "role": role}


@app.post("/api/auth/accounts/{username}/perms")
async def set_account_perms(username: str, request: Request):
    """Cập nhật tập quyền của một tài khoản (admin only)."""
    _require_admin(request)
    body = await request.json()
    perms = _clean_perms(body.get("permissions"))
    accounts = _load_accounts()
    if username not in accounts:
        raise HTTPException(404, "Không tìm thấy tài khoản.")
    accounts[username]["permissions"] = perms
    _save_accounts(accounts)
    return {"status": "ok", "username": username, "permissions": perms}


@app.post("/api/auth/accounts/{username}/password")
async def set_account_password(username: str, request: Request):
    """Admin ĐẶT LẠI mật khẩu cho một tài khoản (không cần mật khẩu cũ)."""
    admin = _require_admin(request)
    body = await request.json()
    new_pw = (body.get("new_password") or body.get("password") or "").strip()
    if len(new_pw) < 6:
        raise HTTPException(400, "Mật khẩu mới phải có ít nhất 6 ký tự.")
    accounts = _load_accounts()
    if username not in accounts:
        raise HTTPException(404, "Không tìm thấy tài khoản.")
    accounts[username]["password_hash"] = _hash_password(new_pw)
    accounts[username]["must_change_password"] = False   # admin đặt → coi như đã đổi
    _save_accounts(accounts)
    # Huỷ các phiên CŨ của tài khoản đó (buộc đăng nhập lại bằng mật khẩu mới); GIỮ
    # phiên hiện tại của admin nếu admin đổi mật khẩu của chính mình (không tự đăng xuất).
    try:
        cur = _get_token(request)
        with get_conn() as conn:
            conn.execute("DELETE FROM sessions WHERE username=? AND token!=?", (username, cur))
    except Exception as e:
        log_error("reset_pw_sessions", e)
    audit(admin.get("username", ""), "reset_password", username, "đặt lại mật khẩu")
    return {"status": "ok", "username": username}


@app.delete("/api/auth/accounts/{username}")
async def delete_account(username: str, request: Request):
    data = _require_admin(request)
    accounts = _load_accounts()
    if username not in accounts:
        raise HTTPException(404, "Không tìm thấy tài khoản.")
    if username == data["username"]:
        raise HTTPException(400, "Không thể xoá chính mình.")
    del accounts[username]
    _save_accounts(accounts)
    return {"status": "ok"}


# ─────────────────────────────────────────────────────────────
# HELPER: Ghi trạng thái vào DB (không đụng Excel)
# ─────────────────────────────────────────────────────────────

def update_item_status_db(object_id: str, column: str, date_value: str):
    """
    Cập nhật IMPORT, EXPORT, BLASTING hoặc PACKING status/date vào SQLite.
    Gọi hàm này khi quét QR — không ghi Excel.
    """
    _COL_MAP = {"IMPORT": "import_date", "EXPORT": "export_date", "BLASTING": "blasting_date"}
    db_col = _COL_MAP.get(column.upper())
    if db_col is None and column.upper() != "PACKING":
        raise ValueError(f"Cột không hợp lệ: {column}")

    with get_conn() as conn:
        tbl = None
        row = None
        for t in ["items", "painting_items", "production_items"]:
            row = conn.execute(f"SELECT * FROM {t} WHERE qr_id=?", (object_id,)).fetchone()
            if not row:
                parts = object_id.split("/", 1)
                if len(parts) == 2:
                    row = conn.execute(f"SELECT * FROM {t} WHERE project=? AND item=?", (parts[0], parts[1])).fetchone()
            if row:
                tbl = t
                row = dict(row)
                break
                
        if not row:
            raise ValueError(f"Không tìm thấy cấu kiện: {object_id}")
            
        if row.get("status") == "WAITING":
            raise ValueError("Cấu kiện đang ở trạng thái WAITING. Cần hoàn thành công đoạn sản xuất trước.")

        # ── Kiểm tra thứ tự nghiệp vụ ──
        if column.upper() == "BLASTING":
            imp = row.get("import_date") or ""
            if not imp.strip() or imp.strip().lower() in ("none", "nan"):
                raise ValueError("Chưa xác nhận NHẬP KHO. Phải quét xác nhận Nhập kho trước khi blasting.")
                
        elif column.upper() == "EXPORT":
            imp = row.get("import_date") or ""
            if not imp.strip() or imp.strip().lower() in ("none", "nan"):
                raise ValueError("Chưa xác nhận NHẬP KHO. Phải quét xác nhận Nhập kho trước khi xuất kho.")
            if tbl == "items": # Galvanized
                bla_dt = row.get("blasting_date") or ""
                bla_spec = row.get("blasting") or ""
                if bla_spec != "N/A" and (not bla_dt.strip() or bla_dt.strip().lower() in ("none", "nan")):
                    raise ValueError("Chưa xác nhận BLASTING. Phải quét xác nhận Blasting trước khi xuất kho.")
                    
        elif column.upper() == "PACKING":
            exp = row.get("export_date") or ""
            if tbl == "production_items":
                exp_dt = row.get("date_shop_out") or ""
                if not exp_dt.strip() or exp_dt.strip().lower() in ("none", "nan"):
                    raise ValueError("Chưa hoàn thành xuất xưởng. Phải hoàn thành Shop Out trước khi đóng gói.")
            else:
                if not exp.strip() or exp.strip().lower() in ("none", "nan"):
                    raise ValueError("Chưa xác nhận XUẤT KHO. Phải quét xác nhận Xuất kho trước khi đóng gói.")

        # ── Thực hiện cập nhật ──
        if column.upper() in ("IMPORT", "EXPORT", "BLASTING"):
            conn.execute(
                f"UPDATE {tbl} SET {db_col}=?, updated_at=? WHERE qr_id=?",
                (date_value, datetime.now().isoformat(), row["qr_id"])
            )
            updated_row = conn.execute(f"SELECT * FROM {tbl} WHERE qr_id=?", (row["qr_id"],)).fetchone()
            ur = dict(updated_row)
            imp = (ur.get("import_date") or "").strip()
            bla = (ur.get("blasting_date") or "").strip()
            exp = (ur.get("export_date") or "").strip()
            
            if exp:
                new_status = "EXPORT"
                new_ref = exp[:10]
            elif bla:
                new_status = "BLASTING"
                new_ref = bla[:10]
            elif imp:
                new_status = "IMPORT"
                new_ref = imp[:10]
            else:
                new_status = "PENDING"
                new_ref = ""
            conn.execute(
                f"UPDATE {tbl} SET status=?, ref_date=? WHERE qr_id=?",
                (new_status, new_ref, row["qr_id"])
            )
        elif column.upper() == "PACKING":
            # Đóng kiện: ghi NGÀY packing (xác nhận qua quét QR tại hiện trường).
            # Vẫn giữ luật: phải XUẤT (export_date) trước khi đóng kiện (kiểm tra ở trên).
            conn.execute(
                f"UPDATE {tbl} SET status='PACKING', packing_date=?, updated_at=? WHERE qr_id=?",
                (date_value, datetime.now().isoformat(), row["qr_id"])
            )
    _record_change("item", row["qr_id"])   # realtime: chỉ vá đúng dòng này


# ─────────────────────────────────────────────────────────────
# API: Poll nhẹ — chỉ trả về số lượng thay đổi (không render lại toàn bộ)
# ─────────────────────────────────────────────────────────────

# Nhật ký thay đổi (giống cơ chế /api/changes của V20): mỗi thay đổi là 1 event
# có seq tăng dần; SSE đẩy CHÍNH event đó để client vá đúng dòng (không reload tất cả).
# Lưu trong SQLite (db.changes) → dùng chung nhiều worker + bền qua restart.
from db import (record_change as _db_record_change,
                changes_since as _db_changes_since,
                change_version as _db_change_version)

def _record_change(ctype: str, qr_id: str = "", ids=None):
    """Ghi 1 event thay đổi. type: 'item' (1 dòng) | 'delete' | 'reload' (tải lại tất cả)."""
    try:
        _db_record_change(ctype, qr_id, ids)
    except Exception as e:
        log_error("record_change", e)

def _bump_db_version():
    # Tương thích ngược: coi như 1 thay đổi chung → client tải lại
    _record_change("reload")

def _changes_since(seq: int) -> list:
    try:
        return _db_changes_since(seq)
    except Exception as e:
        log_error("changes_since", e)
        return []

@app.get("/api/poll")
def api_poll(request: Request, since_version: int = 0):
    _require_auth(request)
    """Fallback nhẹ khi không có SSE: trả version + danh sách thay đổi từ since_version."""
    ver = _db_change_version()
    return {
        "version":   ver,
        "changed":   ver > since_version,
        "changes":   _changes_since(since_version),
        "ts":        time.time(),
    }


@app.get("/api/item")
def api_item(request: Request, id: str):
    """Trả về 1 dòng cấu kiện theo qr_id (đúng định dạng bảng dashboard) — dùng cho
    cập nhật realtime: client nhận event → fetch đúng dòng này → vá vào bảng."""
    _require_auth(request)
    r = None
    with get_conn() as conn:
        for t in ["items", "painting_items", "production_items"]:
            row = conn.execute(f"SELECT * FROM {t} WHERE qr_id=?", (id.strip(),)).fetchone()
            if row:
                r = dict(row)
                break
    if not r:
        raise HTTPException(404, "Không tìm thấy cấu kiện.")
    tunnel = get_tunnel_url() or f"http://localhost:{PORT}"
    def _v(*keys):
        for k in keys:
            x = r.get(k, "")
            if x not in (None, "") and str(x).strip().lower() not in ("nan", "none", "nat"):
                return str(x).strip()
        return ""
    imp, exp = _v("import_date"), _v("export_date")
    bla = _v("blasting_date")
    if exp:
        status = "EXPORT"
    elif bla:
        status = "BLASTING"
    elif imp:
        status = "IMPORT"
    else:
        status = "PENDING"
    if r.get("status") == "PACKING":
        status = "PACKING"
        
    try: qty = float(_v("quantity") or 0)
    except: qty = 0.0
    try: wt = float(_v("weight") or 0)
    except: wt = 0.0
    qr_id = _v("qr_id")
    return {
        "PROJECT": _v("project"), "CUSTOMER": _v("customer"), "ITEM": _v("item"),
        "Q'TY": int(qty) if qty == int(qty) else qty,
        "WEIGHT": int(wt) if wt == int(wt) else wt,
        "UNIT": _v("unit"), "SIZE": _v("size"), "MATERIAL": _v("material"),
        "IMPORT": imp, "EXPORT": exp, "Delivery": _v("delivery"),
        "Packing No": _v("packing_no"), "Remark": _v("description"),
        "DWG": _v("dwg"), "SHIPMENT": _v("shipment"), "STATUS": status,
        "QR_URL": f"{tunnel}/track?id={qr_id}" if qr_id else "",
        "blasting": _v("blasting"), "blasting_date": bla,
    }


# ─────────────────────────────────────────────────────────────
# API: SSE — Server đẩy sự kiện TỨC THÌ khi DB đổi (quét QR)
# Nhẹ hơn poll: 1 kết nối giữ mở, chỉ đẩy khi có thay đổi.
# ─────────────────────────────────────────────────────────────

@app.get("/api/events")
async def api_events(request: Request):
    """
    Dashboard mở 1 kết nối EventSource tới đây. Khi quét QR làm DB đổi,
    server đẩy ngay version mới → dashboard tự cập nhật trong ~1 giây.
    Xác thực qua cookie qr_token (EventSource không gửi header tuỳ biến).
    """
    if not _verify_token(_get_token(request)):
        raise HTTPException(401, "Unauthorized")

    async def event_gen():
        import json as _json
        last = _db_change_version()
        # Nếu kết nối thực sự rớt, trình duyệt mới thử lại (sau 15s — tránh nối lại dồn dập)
        yield "retry: 15000\n\n"
        yield f"data: {_json.dumps({'type':'connected','seq':last})}\n\n"
        idle = 0
        # KHÔNG dùng request.is_disconnected() ở đây: trong uvicorn nó dễ báo "đã ngắt"
        # sai ngay sau khi mở → generator thoát → đóng kết nối → trình duyệt nối lại →
        # vòng lặp reconnect vô tận. Giữ vòng lặp chạy; khi client rời đi, lần `yield`
        # kế tiếp sẽ nhận GeneratorExit và tự dọn.
        while True:
            try:
                evs = _changes_since(last)
            except Exception:
                evs = []     # lỗi DB tạm thời (vd đang ghi) → bỏ qua nhịp này, KHÔNG rớt SSE
            if evs:
                for ev in evs:
                    yield f"data: {_json.dumps(ev, ensure_ascii=False)}\n\n"
                last = evs[-1]["seq"]
                idle = 0
            else:
                idle += 1
                if idle >= 12:                  # ~24s gửi 1 nhịp giữ kết nối
                    idle = 0
                    yield f"data: {_json.dumps({'type':'ping'})}\n\n"
            await asyncio.sleep(2)

    return StreamingResponse(
        event_gen(),
        media_type="text/event-stream",
        headers={
            "Cache-Control":     "no-cache",
            "Connection":        "keep-alive",
            "X-Accel-Buffering": "no",   # tắt buffering của proxy (cloudflare/nginx) để đẩy tức thì
        },
    )


# ─────────────────────────────────────────────────────────────
# DAILY SYNC — Server tự ghi DB → Excel lúc 17:00 mỗi ngày (DAILY_SYNC_HOUR)
# (Tên hàm midnight_sync_job giữ nguyên để tương thích; thực tế chạy lúc 17:00.)
# ─────────────────────────────────────────────────────────────

def midnight_sync_job():
    """Ghi dữ liệu từ DB ngược lại file Excel gốc (tìm theo src_file trong DB)."""
    from config import PROJECTS_DIR, BACKUP_DIR
    from ingest import detect_sheet_and_header
    import openpyxl as xl, glob, shutil
    print(f"[DailySync 17h] Bắt đầu lúc {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    backup_db()   # sao lưu DB (nguồn gốc) trước phiên ghi ngược ra Excel
    projects_updated = 0
    rows_written     = 0

    with get_conn() as conn:
        src_files_set = set()
        for t in ["items", "production_items", "painting_items"]:
            try:
                for r in conn.execute(f"SELECT DISTINCT src_file FROM {t} WHERE src_file IS NOT NULL").fetchall():
                    if r[0]:
                        src_files_set.add(r[0])
            except Exception:
                pass
        src_files = list(src_files_set)
    if not src_files:
        src_files = list_projects()

    for src_name in src_files:
        excel_file = os.path.join(PROJECTS_DIR, f"{src_name}.xlsx")
        if not os.path.exists(excel_file):
            backups = sorted(glob.glob(os.path.join(BACKUP_DIR, f"{src_name}_*.xlsx")), reverse=True)
            if backups:
                shutil.copy2(backups[0], excel_file)
                print(f"  Restored {src_name}.xlsx từ backup")
            else:
                log_error(f"midnight_sync_{src_name}", Exception("File không tồn tại và không có backup"))
                continue

        # Detect module dynamically
        project_module = "warehouse"
        with get_conn() as conn:
            if conn.execute("SELECT COUNT(*) FROM production_items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchone()[0] > 0:
                project_module = "production"
            elif conn.execute("SELECT COUNT(*) FROM painting_items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchone()[0] > 0:
                project_module = "painting"
        tbl = get_module_table(project_module)

        try:
            with get_conn() as conn:
                downstream_dates = {}
                if project_module == "production":
                    for row_p in conn.execute("SELECT qr_id, import_date, export_date, blasting_date FROM painting_items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchall():
                        q_id = row_p[0]
                        if q_id:
                            downstream_dates[q_id] = {
                                "import_date": row_p[1] or "",
                                "export_date": row_p[2] or "",
                                "blasting_date": row_p[3] or ""
                            }
                    for row_i in conn.execute("SELECT qr_id, import_date, export_date, blasting_date FROM items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchall():
                        q_id = row_i[0]
                        if q_id:
                            if q_id not in downstream_dates:
                                downstream_dates[q_id] = {"import_date": "", "export_date": "", "blasting_date": ""}
                            if row_i[1]: downstream_dates[q_id]["import_date"] = row_i[1]
                            if row_i[2]: downstream_dates[q_id]["export_date"] = row_i[2]
                            if row_i[3]: downstream_dates[q_id]["blasting_date"] = row_i[3]

                cur = conn.execute(
                    f"SELECT qr_id, project, item, customer, shipment, "
                    f"import_date, export_date, status, weight, quantity, "
                    f"unit, description, size, material, dwg, "
                    f"delivery, packing_no, handover_no, blasting, blasting_date, process, remark "
                    f"FROM {tbl} WHERE src_file=?", (src_name,))
                db_by_key = {}
                for r in cur.fetchall():
                    rec = {
                        "PROJECT": r[1] or "", "ITEM": r[2] or "",
                        "CUSTOMER": r[3] or "", "SHIPMENT": r[4] or "",
                        "IMPORT": r[5] or "", "EXPORT": r[6] or "",
                        "STATUS": r[7] or "", "WEIGHT": r[8], "QUANTITY": r[9],
                        "UNIT": r[10] or "", "DESCRIPTION": r[11] or "",
                        "SIZE": r[12] or "", "MATERIAL": r[13] or "", "DWG": r[14] or "",
                        "DELIVERY": r[15] or "", "PACKING_NO": r[16] or "",
                        "HANDOVER_NO": r[17] or "",
                        "BLASTING": r[18] or "", "BLASTING_DATE": r[19] or "",
                        "PROCESS": r[20] or "", "REMARK": r[21] or "",
                    }
                    if project_module == "production":
                        qr_id = f"{rec['PROJECT']}/{rec['ITEM']}"
                        if qr_id in downstream_dates:
                            d_dates = downstream_dates[qr_id]
                            if d_dates.get("import_date"):
                                rec["IMPORT"] = d_dates["import_date"]
                            if d_dates.get("export_date"):
                                rec["EXPORT"] = d_dates["export_date"]
                            if d_dates.get("blasting_date"):
                                rec["BLASTING_DATE"] = d_dates["blasting_date"]
                    if rec["PROJECT"] and rec["ITEM"]:
                        db_by_key[f"{rec['PROJECT']}/{rec['ITEM']}"] = rec
            if not db_by_key:
                continue

            backup_project(src_name)
            sheet, hdr = detect_sheet_and_header(excel_file)   # hdr 0-based
            with _EXCEL_WRITE_LOCK:                            # tránh ghi đè đồng thời → hỏng file
                wb = xl.load_workbook(excel_file)
                ws = wb[sheet]
                
                # Rename remark to công đoạn for production module
                if project_module == "production":
                    has_process_col = False
                    for c in range(1, ws.max_column + 1):
                        cell = ws.cell(row=hdr + 1, column=c)
                        if cell.value is not None:
                            cn = excel_io.canon_header(cell.value)
                            if cn == "PROCESS" or str(cell.value).strip().lower() in ("process", "công đoạn", "cong doan"):
                                has_process_col = True
                                break
                    if not has_process_col:
                        for c in range(1, ws.max_column + 1):
                            cell = ws.cell(row=hdr + 1, column=c)
                            if cell.value is not None:
                                cn = excel_io.canon_header(cell.value)
                                if cn == "REMARK" or str(cell.value).strip().lower() in ("remark", "ghi chú", "ghichu", "note", "remarks"):
                                    cell.value = "công đoạn"
                                    break

                # VÁ TẠI CHỖ (không xoá/sắp lại/mất dòng, không phá định dạng)
                patched, appended = excel_io.patch_from_db(ws, hdr + 1, db_by_key)
                _atomic_save_workbook(wb, excel_file)   # save → os.replace → close (nguyên tử)
            invalidate_cache(src_name)
            rows_written     += patched
            projects_updated += 1
            print(f"  [{src_name}] ({project_module}) vá {patched} ô, thêm {appended} dòng")
        except Exception as e:
            log_error(f"midnight_sync_{src_name}", e)

    print(f"[DailySync 17h] Xong: {projects_updated} dự án, {rows_written} cells")


DAILY_SYNC_HOUR = 17  # Ghi DB → Excel lúc 17:00 mỗi ngày

def _start_midnight_scheduler():
    if _HAS_SCHEDULER:
        sched = BackgroundScheduler()
        sched.add_job(midnight_sync_job, 'cron',
                      hour=DAILY_SYNC_HOUR, minute=0, id='daily_sync_17h')
        sched.start()
        print(f"[Scheduler] Daily sync đã lên lịch lúc {DAILY_SYNC_HOUR:02d}:00 hàng ngày")
    else:
        # Fallback: dùng thread sleep — chờ đến 17:00 tiếp theo
        def _loop():
            from datetime import timedelta
            while True:
                now = datetime.now()
                target = now.replace(hour=DAILY_SYNC_HOUR, minute=0, second=0, microsecond=0)
                if now >= target:
                    target += timedelta(days=1)
                wait = (target - now).total_seconds()
                print(f"[DailySync] Chờ {wait/3600:.1f}h đến {DAILY_SYNC_HOUR:02d}:00...")
                time.sleep(max(wait, 1))
                midnight_sync_job()
        t = threading.Thread(target=_loop, daemon=True)
        t.start()
        print(f"[Scheduler] Daily sync thread started — chạy lúc {DAILY_SYNC_HOUR:02d}:00 (no APScheduler)")


# ─────────────────────────────────────────────────────────────
# SYNC DB → EXCEL (ghi dữ liệu từ DB ngược lại file gốc)
# ─────────────────────────────────────────────────────────────

@app.post("/api/sync/db-to-excel")
def sync_db_to_excel_route(request: Request, project: str = "", module: str = ""):
    """
    Ghi dữ liệu từ DB ngược lại file Excel gốc.
    Tìm file theo src_file trong DB (không phụ thuộc tên file = tên dự án).
    Nếu file gốc bị xóa → tự restore từ backup mới nhất.
    """
    _require_perm(request, "sync")
    try:
        import openpyxl as xl
        import glob as _glob
        from config import PROJECTS_DIR, BACKUP_DIR
        from ingest import detect_sheet_and_header
    except ImportError as e:
        return JSONResponse({"status": "error", "detail": f"Thiếu thư viện: {e}"}, status_code=500)

    try:
        # ── 1. Lấy danh sách src_file duy nhất từ DB trên cả 3 bảng ──────────────
        with get_conn() as conn:
            src_files_set = set()
            for t in ["items", "production_items", "painting_items"]:
                try:
                    if project:
                        src_q = conn.execute(
                            f"SELECT DISTINCT src_file FROM {t} WHERE (project=? OR src_file=?) AND src_file IS NOT NULL",
                            (project, project)
                        ).fetchall()
                    else:
                        src_q = conn.execute(
                            f"SELECT DISTINCT src_file FROM {t} WHERE src_file IS NOT NULL"
                        ).fetchall()
                    for r in src_q:
                        if r[0]:
                            src_files_set.add(r[0])
                except Exception:
                    pass
            src_files = list(src_files_set)

        if not src_files and project:
            src_files = [project]
        elif not src_files:
            src_files = list_projects()

        total_written = 0
        updated_projects = 0

        for src_name in src_files:
            excel_file = os.path.join(PROJECTS_DIR, f"{src_name}.xlsx")

            # ── 2. Nếu file gốc không tồn tại → tìm backup mới nhất ──
            if not os.path.exists(excel_file):
                pattern = os.path.join(BACKUP_DIR, f"{src_name}_*.xlsx")
                backups = sorted(_glob.glob(pattern), reverse=True)
                if backups:
                    shutil.copy2(backups[0], excel_file)
                    print(f"[SyncDB] Restored {src_name}.xlsx từ backup: {os.path.basename(backups[0])}")
                else:
                    log_error(f"sync_db_to_excel_{src_name}", Exception(
                        f"Không tìm thấy file {src_name}.xlsx trong projects/ hoặc backup/"
                    ))
                    continue

            # Detect module dynamically or use override
            project_module = module
            if not project_module:
                project_module = "warehouse"
                with get_conn() as conn:
                    if conn.execute("SELECT COUNT(*) FROM production_items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchone()[0] > 0:
                        project_module = "production"
                    elif conn.execute("SELECT COUNT(*) FROM painting_items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchone()[0] > 0:
                        project_module = "painting"
            
            tbl = get_module_table(project_module)

            try:
                # ── 3. Lấy TOÀN BỘ rows của dự án từ DB ──
                with get_conn() as conn:
                    downstream_dates = {}
                    if project_module == "production":
                        for row_p in conn.execute("SELECT qr_id, import_date, export_date, blasting_date FROM painting_items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchall():
                            q_id = row_p[0]
                            if q_id:
                                downstream_dates[q_id] = {
                                    "import_date": row_p[1] or "",
                                    "export_date": row_p[2] or "",
                                    "blasting_date": row_p[3] or ""
                                }
                        for row_i in conn.execute("SELECT qr_id, import_date, export_date, blasting_date FROM items WHERE project = ? OR src_file = ?", (src_name, src_name)).fetchall():
                            q_id = row_i[0]
                            if q_id:
                                if q_id not in downstream_dates:
                                    downstream_dates[q_id] = {"import_date": "", "export_date": "", "blasting_date": ""}
                                if row_i[1]: downstream_dates[q_id]["import_date"] = row_i[1]
                                if row_i[2]: downstream_dates[q_id]["export_date"] = row_i[2]
                                if row_i[3]: downstream_dates[q_id]["blasting_date"] = row_i[3]

                    cur = conn.execute(
                        f"SELECT qr_id, project, item, customer, shipment, "
                        f"import_date, export_date, status, weight, quantity, "
                        f"unit, description, size, material, dwg, "
                        f"delivery, packing_no, handover_no, blasting, blasting_date, process, remark "
                        f"FROM {tbl} WHERE src_file=? ORDER BY project, item",
                        (src_name,)
                    )
                    db_rows, db_by_key = [], {}
                    for r in cur.fetchall():
                        rec = {
                            "PROJECT": r[1] or "", "ITEM": r[2] or "",
                            "CUSTOMER": r[3] or "", "SHIPMENT": r[4] or "",
                            "IMPORT": r[5] or "", "EXPORT": r[6] or "",
                            "STATUS": r[7] or "", "WEIGHT": r[8], "QUANTITY": r[9],
                            "UNIT": r[10] or "", "DESCRIPTION": r[11] or "",
                            "SIZE": r[12] or "", "MATERIAL": r[13] or "", "DWG": r[14] or "",
                            "DELIVERY": r[15] or "", "PACKING_NO": r[16] or "",
                            "HANDOVER_NO": r[17] or "",
                            "BLASTING": r[18] or "", "BLASTING_DATE": r[19] or "",
                            "PROCESS": r[20] or "", "REMARK": r[21] or "",
                        }
                        if not rec["PROJECT"] or not rec["ITEM"]:
                            continue
                        if project_module == "production":
                            qr_id = f"{rec['PROJECT']}/{rec['ITEM']}"
                            if qr_id in downstream_dates:
                                d_dates = downstream_dates[qr_id]
                                if d_dates.get("import_date"):
                                    rec["IMPORT"] = d_dates["import_date"]
                                if d_dates.get("export_date"):
                                    rec["EXPORT"] = d_dates["export_date"]
                                if d_dates.get("blasting_date"):
                                    rec["BLASTING_DATE"] = d_dates["blasting_date"]
                        db_rows.append(rec)
                        db_by_key[f"{rec['PROJECT']}/{rec['ITEM']}"] = rec

                # AN TOÀN: KHÔNG xoá rỗng file nếu DB không có dòng nào cho dự án này
                if not db_rows:
                    print(f"  [{src_name}] DB rỗng cho dự án này → BỎ QUA (không xoá file)")
                    continue

                # ── 4. Backup TRƯỚC KHI ghi đè ─────
                backup_project(src_name)

                # ── 5. VÁ TẠI CHỖ ──
                sheet, hdr = detect_sheet_and_header(excel_file)
                with _EXCEL_WRITE_LOCK:
                    wb = xl.load_workbook(excel_file)
                    ws = wb[sheet]
                    
                    # Rename remark to công đoạn for production module
                    if project_module == "production":
                        has_process_col = False
                        for c in range(1, ws.max_column + 1):
                            cell = ws.cell(row=hdr + 1, column=c)
                            if cell.value is not None:
                                cn = excel_io.canon_header(cell.value)
                                if cn == "PROCESS" or str(cell.value).strip().lower() in ("process", "công đoạn", "cong doan"):
                                    has_process_col = True
                                    break
                        if not has_process_col:
                            for c in range(1, ws.max_column + 1):
                                cell = ws.cell(row=hdr + 1, column=c)
                                if cell.value is not None:
                                    cn = excel_io.canon_header(cell.value)
                                    if cn == "REMARK" or str(cell.value).strip().lower() in ("remark", "ghi chú", "ghichu", "note", "remarks"):
                                        cell.value = "công đoạn"
                                        break

                    patched, appended = excel_io.patch_from_db(ws, hdr + 1, db_by_key)
                    _atomic_save_workbook(wb, excel_file)   # save → os.replace (nguyên tử)
                invalidate_cache(src_name)
                total_written += patched
                updated_projects += 1
                print(f"  [{src_name}] ({project_module}) vá {patched} ô, thêm {appended} dòng → {excel_file}")
            except Exception as e:
                log_error(f"sync_db_to_excel_{src_name}", e)

        return {"status": "ok", "projects_updated": updated_projects, "rows_written": total_written}

    except HTTPException:
        raise
    except Exception as e:
        log_error("sync_db_to_excel", e)
        return JSONResponse({"status": "error", "detail": str(e)}, status_code=500)


@app.post("/api/export-excel-direct")
async def api_export_excel_direct(request: Request):
    """Xuất file Excel trực tiếp từ dữ liệu frontend gửi lên."""
    _require_auth(request)
    try:
        import io
        import openpyxl
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter

        body = await request.json()
        headers = body.get("headers", [])
        data = body.get("data", [])

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "ExportData"

        if headers:
            ws.append(headers)
            header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
            header_font = Font(bold=True)
            for col_idx, _ in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                ws.column_dimensions[get_column_letter(col_idx)].width = 15

        for row_data in data:
            ws.append(row_data)

        if headers and data:
            ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(data) + 1}"

        out = io.BytesIO()
        wb.save(out)
        out.seek(0)

        return StreamingResponse(
            out,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": "attachment; filename=export.xlsx"}
        )
    except Exception as e:
        log_error("export_excel_direct", e)
        return JSONResponse({"status": "error", "detail": str(e)}, status_code=500)


# ─────────────────────────────────────────────────────────────
# ROUTES — BIÊN BẢN BÀN GIAO (Handover)
# ─────────────────────────────────────────────────────────────

def _uniform(rows, key):
    """Trả về giá trị nếu mọi dòng cùng 1 giá trị, ngược lại ''."""
    vals = {str(r.get(key) or "").strip() for r in rows if str(r.get(key) or "").strip()}
    return next(iter(vals)) if len(vals) == 1 else ""


# ─────────────────────────────────────────────────────────────
# ROUTES — MODULE SYSTEM  (v2.5)
# ─────────────────────────────────────────────────────────────

@app.get("/api/auth/modules")
def api_modules(request: Request):
    """Danh sách module user được phép truy cập (dùng cho sidebar JS)."""
    user = _require_auth(request)
    perms    = _user_perms(user["username"], user["role"])
    is_admin = user["role"] == "admin"
    result   = []
    for mod, perm in MODULE_PERMS.items():
        if perm is None or is_admin or perm in perms:
            result.append(mod)
    return result


@app.get("/api/module/distinct")
def api_module_distinct(request: Request,
                        module: str = "warehouse",
                        field:  str = "project"):
    """Giá trị duy nhất của 1 trường trong bảng của module — dùng cho filter dropdown."""
    _require_auth(request)
    return get_module_distinct(module, field)


@app.get("/api/module/filters")
def api_module_filters(request: Request, module: str = "warehouse"):
    """Trả về project/customer/shipment của bảng đúng theo module — dùng để refresh filter bar."""
    _require_auth(request)
    return {
        "projects":  get_module_distinct(module, "project"),
        "customers": get_module_distinct(module, "customer"),
        "shipments": get_module_distinct(module, "shipment"),
    }


# ─────────────────────────────────────────────────────────────
# ROUTES — MODULE PRODUCTION  (v2.5 — bảng production_items)
# ─────────────────────────────────────────────────────────────

@app.post("/api/production/update")
async def update_production(request: Request):
    """Cập nhật tiến độ sản xuất cho 1 cấu kiện. Cần quyền 'edit_production'."""
    user = _require_perm(request, "edit_production")
    body = await request.json()
    qr_id        = (body.get("qr_id") or "").strip()
    progress_pct = body.get("progress_pct")
    prod_stage   = (body.get("prod_stage")   or "").strip()[:200]
    prod_note    = (body.get("prod_note")    or "").strip()[:500]
    plan_date    = (body.get("plan_date")    or "").strip()
    actual_date  = (body.get("actual_date")  or "").strip()
    date_start    = (body.get("date_start")    or "").strip()
    date_fitup    = (body.get("date_fitup")    or "").strip()
    date_welding  = (body.get("date_welding")  or "").strip()
    date_shop_out = (body.get("date_shop_out") or "").strip()

    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")
    if progress_pct is not None:
        try:    progress_pct = max(0.0, min(100.0, float(progress_pct)))
        except: raise HTTPException(400, "progress_pct phải là số 0–100.")

    fields: dict = {}
    if progress_pct is not None: fields["progress_pct"]  = progress_pct
    if prod_stage:               fields["prod_stage"]    = prod_stage
    if prod_note:                fields["prod_note"]     = prod_note
    if plan_date:                fields["plan_date"]     = plan_date
    if actual_date:              fields["actual_date"]   = actual_date
    if date_start:               fields["date_start"]    = date_start
    if date_fitup:               fields["date_fitup"]    = date_fitup
    if date_welding:             fields["date_welding"]  = date_welding
    if date_shop_out:            fields["date_shop_out"] = date_shop_out

    if not fields:
        raise HTTPException(400, "Không có trường nào để cập nhật.")

    tbl = get_module_table("production")
    with get_conn() as conn:
        row = conn.execute(f"SELECT qr_id FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy cấu kiện: {qr_id}")
        sets = ", ".join(f"{k}=?" for k in fields)
        conn.execute(f"UPDATE {tbl} SET {sets} WHERE qr_id=?",
                     list(fields.values()) + [qr_id])

    audit(user["username"], "update_production", qr_id, f"fields={list(fields.keys())}")
    _record_change("item", qr_id)
    return {"status": "ok", "qr_id": qr_id, "updated": fields}


@app.post("/api/production/qc")
async def production_qc(request: Request):
    """Nhập kết quả QC trong module Production. Cần quyền 'edit_production'."""
    user = _require_perm(request, "edit_production")
    body = await request.json()
    qr_id     = (body.get("qr_id") or "").strip()
    qc_status = (body.get("qc_status") or "").strip().upper()
    qc_note   = (body.get("qc_note")   or "").strip()[:500]

    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")
    if qc_status not in {"PASS", "FAIL", "PENDING", ""}:
        raise HTTPException(400, "qc_status phải là PASS, FAIL hoặc PENDING.")

    today = datetime.now().strftime("%Y-%m-%d")
    tbl   = get_module_table("production")
    with get_conn() as conn:
        row = conn.execute(f"SELECT qr_id FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy: {qr_id}")
        conn.execute(
            f"UPDATE {tbl} SET qc_status=?, qc_date=?, qc_note=?, qc_by=? WHERE qr_id=?",
            (qc_status or None, today if qc_status else None,
             qc_note or None, user["username"] if qc_status else None, qr_id)
        )
    audit(user["username"], "production_qc", qr_id, f"QC={qc_status}")
    _record_change("item", qr_id)
    return {"status": "ok", "qr_id": qr_id, "qc_status": qc_status,
            "qc_date": today, "qc_by": user["username"]}


@app.post("/api/production/stages")
def get_production_stages(request: Request):
    """Danh sách công đoạn trong production_items."""
    _require_auth(request)
    return get_module_distinct("production", "prod_stage")

@app.get("/api/production/stages")
def get_production_stages_get(request: Request):
    """Danh sách công đoạn trong production_items."""
    _require_auth(request)
    return get_module_distinct("production", "prod_stage")


@app.post("/api/production/mark-stage")
async def mark_production_stage(request: Request):
    """
    Đánh dấu hoàn thành 1 công đoạn khi quét QR tại xưởng.
    field: date_start | date_fitup | date_welding | date_shop_out
    Tự động điền ngày hôm nay nếu không truyền date.
    """
    _require_perm(request, "scan")
    body   = await request.json()
    qr_id  = (body.get("qr_id") or "").strip()
    field  = (body.get("field") or "").strip()
    date   = (body.get("date") or datetime.now().strftime("%Y-%m-%d")).strip()

    ALLOWED_FIELDS = {"date_start","date_fitup","date_welding","date_shop_out"}
    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")
    if field not in ALLOWED_FIELDS:
        raise HTTPException(400, f"field phải là một trong: {', '.join(ALLOWED_FIELDS)}")

    tbl = get_module_table("production")
    with get_conn() as conn:
        row = conn.execute(f"SELECT * FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy: {qr_id}")
        row = dict(row)
        # Kiểm tra thứ tự công đoạn
        order = ["date_start","date_fitup","date_welding","date_shop_out"]
        idx   = order.index(field)
        if idx > 0 and not row.get(order[idx-1]):
            prev = order[idx-1].replace("date_","").replace("_"," ").title()
            raise HTTPException(400, f"Cần hoàn thành '{prev}' trước.")
        if row.get(field):
            raise HTTPException(409, f"Công đoạn này đã được đánh dấu: {row[field]}")

        if field == "date_shop_out" and row.get("qc_status") != "PASS":
            raise HTTPException(400, "Cần QC PASS trước khi Shop Out.")

        conn.execute(f"UPDATE {tbl} SET {field}=?, updated_at=? WHERE qr_id=?",
                     (date, datetime.now().isoformat(), qr_id))

        if field == "date_shop_out":
            remark_lower = str(row.get("remark", "")).lower()
            if "painting" in remark_lower or "sơn" in remark_lower:
                cur_act = conn.execute("UPDATE painting_items SET status = 'PENDING', updated_at = ? WHERE qr_id = ?", (datetime.now().isoformat(), qr_id))
                if cur_act.rowcount == 0:
                    conn.execute("""
                        INSERT INTO painting_items 
                        (qr_id, project, customer, item, shipment, quantity, weight, unit, size, material, remark, ref_date, src_file, updated_at, status)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING')
                    """, (qr_id, row.get("project",""), row.get("customer",""), row.get("item",""), row.get("shipment",""), 
                          row.get("quantity",1), row.get("weight",0), row.get("unit",""), row.get("size",""), 
                          row.get("material",""), row.get("remark",""), row.get("ref_date",""), row.get("src_file",""), datetime.now().isoformat()))
            elif "galvanized" in remark_lower or "mạ" in remark_lower:
                cur_act = conn.execute("UPDATE items SET status = 'PENDING', updated_at = ? WHERE qr_id = ?", (datetime.now().isoformat(), qr_id))
                if cur_act.rowcount == 0:
                    conn.execute("""
                        INSERT INTO items 
                        (qr_id, project, customer, item, shipment, quantity, weight, unit, size, material, description, remark, ref_date, src_file, updated_at, status)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING')
                    """, (qr_id, row.get("project",""), row.get("customer",""), row.get("item",""), row.get("shipment",""), 
                          row.get("quantity",1), row.get("weight",0), row.get("unit",""), row.get("size",""), 
                          row.get("material",""), row.get("remark",""), row.get("remark",""), row.get("ref_date",""), row.get("src_file",""), datetime.now().isoformat()))
            else:
                cur_act = conn.execute("""
                    UPDATE items 
                    SET status = 'EXPORT', import_date = ?, export_date = ?, ref_date = ?, updated_at = ? 
                    WHERE qr_id = ?
                """, (date, date, date, datetime.now().isoformat(), qr_id))
                if cur_act.rowcount == 0:
                    conn.execute("""
                        INSERT INTO items 
                        (qr_id, project, customer, item, shipment, quantity, weight, unit, size, material, dwg, description, remark, ref_date, src_file, updated_at, status, import_date, export_date)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'EXPORT', ?, ?)
                    """, (qr_id, row.get("project",""), row.get("customer",""), row.get("item",""), row.get("shipment",""), 
                          row.get("quantity",1), row.get("weight",0), row.get("unit",""), row.get("size",""), 
                          row.get("material",""), row.get("dwg",""), row.get("remark",""), row.get("remark",""), date, row.get("src_file",""), datetime.now().isoformat(), date, date))

    # Tự động tính % hoàn thành
    pct_map = {"date_start":25,"date_fitup":50,"date_welding":75,"date_shop_out":100}
    new_pct = pct_map[field]
    with get_conn() as conn:
        conn.execute(f"UPDATE {tbl} SET progress_pct=?, prod_stage=? WHERE qr_id=?",
                     (new_pct, field.replace("date_","").replace("_"," ").title(), qr_id))

    audit(_verify_token(_get_token(request))["username"],
          "mark_stage", qr_id, f"{field}={date}")
    _record_change("item", qr_id)
    return {"status":"ok","qr_id":qr_id,"field":field,"date":date,"progress_pct":new_pct}


@app.post("/api/painting/mark-import")
async def painting_mark_import(request: Request):
    """Đánh dấu nhận cấu kiện vào Painting (import_date) khi quét QR."""
    _require_perm(request, "scan")
    body  = await request.json()
    qr_id = (body.get("qr_id") or "").strip()
    date  = (body.get("date") or datetime.now().strftime("%Y-%m-%d")).strip()
    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")
    tbl = get_module_table("painting")
    with get_conn() as conn:
        row = conn.execute(f"SELECT qr_id,import_date,status FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy: {qr_id}")
        if row["status"] == "WAITING":
            raise HTTPException(400, "Cấu kiện đang ở trạng thái WAITING. Cần hoàn thành công đoạn sản xuất trước.")
        if row["import_date"]:
            raise HTTPException(409, f"Đã nhận vào sơn: {row['import_date']}")
        conn.execute(f"UPDATE {tbl} SET import_date=?, status='IMPORT', updated_at=? WHERE qr_id=?",
                     (date, datetime.now().isoformat(), qr_id))
    _record_change("item", qr_id)
    return {"status":"ok","qr_id":qr_id,"import_date":date}


@app.post("/api/painting/mark-blasting")
async def painting_mark_blasting(request: Request):
    """Đánh dấu phun cát cấu kiện vào Painting (blasting_date) khi quét QR."""
    _require_perm(request, "scan")
    body  = await request.json()
    qr_id = (body.get("qr_id") or "").strip()
    date  = (body.get("date") or datetime.now().strftime("%Y-%m-%d")).strip()
    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")
    tbl = get_module_table("painting")
    with get_conn() as conn:
        row = conn.execute(f"SELECT qr_id,import_date,blasting_date,status FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy: {qr_id}")
        if row["status"] == "WAITING":
            raise HTTPException(400, "Cấu kiện đang ở trạng thái WAITING. Cần hoàn thành công đoạn sản xuất trước.")
        if not row["import_date"]:
            raise HTTPException(400, "Cần nhận vào sơn trước khi blasting.")
        if row["blasting_date"]:
            raise HTTPException(409, f"Đã phun cát: {row['blasting_date']}")
        conn.execute(f"UPDATE {tbl} SET blasting_date=?, status='BLASTING', updated_at=? WHERE qr_id=?",
                     (date, datetime.now().isoformat(), qr_id))
    _record_change("item", qr_id)
    return {"status":"ok","qr_id":qr_id,"blasting_date":date}


@app.post("/api/painting/mark-export")
async def painting_mark_export(request: Request):
    """Đánh dấu xuất kho Painting (export_date) khi quét QR."""
    _require_perm(request, "scan")
    body  = await request.json()
    qr_id = (body.get("qr_id") or "").strip()
    date  = (body.get("date") or datetime.now().strftime("%Y-%m-%d")).strip()
    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")
    tbl = get_module_table("painting")
    with get_conn() as conn:
        row = conn.execute(f"SELECT qr_id,import_date,blasting_date,export_date,status FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy: {qr_id}")
        if row["status"] == "WAITING":
            raise HTTPException(400, "Cấu kiện đang ở trạng thái WAITING. Cần hoàn thành công đoạn sản xuất trước.")
        if not row["import_date"]:
            raise HTTPException(400, "Cần nhận vào sơn trước khi xuất.")
        if not row["blasting_date"]:
            raise HTTPException(400, "Cần phun cát (blasting) trước khi xuất.")
        if row["export_date"]:
            raise HTTPException(409, f"Đã xuất: {row['export_date']}")
        conn.execute(f"UPDATE {tbl} SET export_date=?, status='EXPORT', updated_at=? WHERE qr_id=?",
                     (date, datetime.now().isoformat(), qr_id))
    _record_change("item", qr_id)
    return {"status":"ok","qr_id":qr_id,"export_date":date}




# ─────────────────────────────────────────────────────────────
# ROUTES — MODULE PAINTING  (v2.5 — bảng painting_items)
# ─────────────────────────────────────────────────────────────

@app.post("/api/painting/update")
async def update_painting(request: Request):
    """Cập nhật thông tin sơn cho 1 cấu kiện. Cần quyền 'edit_painting'."""
    user = _require_perm(request, "edit_painting")
    body = await request.json()
    qr_id      = (body.get("qr_id")      or "").strip()
    color_code = (body.get("color_code") or "").strip()[:100]
    paint_system = (body.get("paint_system") or "").strip()[:200]
    paint_date   = (body.get("paint_date")   or "").strip()
    dft          = (body.get("dry_film_thickness") or "").strip()[:50]
    paint_note   = (body.get("paint_note")   or "").strip()[:500]

    if not qr_id:
        raise HTTPException(400, "Thiếu qr_id.")

    fields: dict = {}
    if color_code:    fields["color_code"]         = color_code
    if paint_system:  fields["paint_system"]        = paint_system
    if paint_date:    fields["paint_date"]           = paint_date
    if dft:           fields["dry_film_thickness"]   = dft
    if paint_note:    fields["paint_note"]           = paint_note
    if not fields:
        raise HTTPException(400, "Không có trường nào để cập nhật.")

    tbl = get_module_table("painting")
    with get_conn() as conn:
        row = conn.execute(f"SELECT qr_id FROM {tbl} WHERE qr_id=?", (qr_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"Không tìm thấy: {qr_id}")
        sets = ", ".join(f"{k}=?" for k in fields)
        conn.execute(f"UPDATE {tbl} SET {sets} WHERE qr_id=?",
                     list(fields.values()) + [qr_id])

    audit(user["username"], "update_painting", qr_id, f"fields={list(fields.keys())}")
    _record_change("item", qr_id)
    return {"status": "ok", "qr_id": qr_id, "updated": fields}





@app.get("/api/painting/color-codes")
def get_color_codes(request: Request):
    """Danh sách mã màu trong painting_items."""
    _require_auth(request)
    return get_module_distinct("painting", "color_code")


@app.post("/api/handover/create")
async def create_handover(request: Request):
    """Tạo biên bản bàn giao xuất hàng từ cấu kiện đã chọn (phân hệ Bàn giao).
    CHỈ gồm cấu kiện ĐÃ ĐÓNG KIỆN: có ngày Packing (packing_date) VÀ số kiện (packing_no)."""
    user = _require_perm(request, "handover")
    body = await request.json()
    qr_ids = body.get("qr_ids") or []
    qr_ids = [str(q).strip() for q in qr_ids if str(q).strip()]
    note   = (body.get("note") or "").strip()
    if not qr_ids:
        raise HTTPException(400, "Chưa chọn cấu kiện nào để lập biên bản.")

    # Lấy chi tiết cấu kiện từ DB theo qr_id
    with get_conn() as conn:
        ph = ",".join("?" * len(qr_ids))
        sql = f"""
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM production_items 
            WHERE qr_id NOT IN (SELECT qr_id FROM painting_items)
              AND qr_id NOT IN (SELECT qr_id FROM items)
              AND qr_id IN ({ph})
            UNION ALL
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   '' AS dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM painting_items
            WHERE qr_id IN ({ph})
            UNION ALL
            SELECT id, qr_id, project, customer, item, shipment, quantity, weight, unit, size, material,
                   import_date, export_date, status, delivery, handover_no, packing_no, packing_date, ref_date, src_file, updated_at,
                   dwg, remark, qc_status, qc_date, qc_note, qc_by, blasting, blasting_date
            FROM items
            WHERE qr_id IN ({ph}) AND qr_id NOT IN (SELECT qr_id FROM painting_items)
            ORDER BY project, item
        """
        all_rows = [dict(r) for r in conn.execute(sql, qr_ids + qr_ids + qr_ids).fetchall()]
    if not all_rows:
        raise HTTPException(404, "Không tìm thấy cấu kiện trong dữ liệu.")

    # Work flow Bàn giao: Nhận hàng → Packing (đóng kiện) → Packing No (số kiện) → Delivery.
    # CHỈ lập biên bản cho cấu kiện ĐÃ ĐÓNG KIỆN: phải có NGÀY PACKING (packing_date,
    # xác nhận qua quét QR tại hiện trường) VÀ có SỐ KIỆN (packing_no, nhập tay/Excel).
    # LOẠI cấu kiện đã bàn giao (đã có Delivery) để tránh lập biên bản trùng.
    def _has(r, k):
        return str(r.get(k) or "").strip() != ""
    rows = [r for r in all_rows
            if _has(r, "packing_date") and _has(r, "packing_no")
            and not _has(r, "delivery")]
    if not rows:
        raise HTTPException(400,
            "Không có cấu kiện hợp lệ để lập biên bản bàn giao. CHỈ nhận cấu kiện đã "
            "ĐÓNG KIỆN — có NGÀY PACKING và SỐ KIỆN (Packing No) — và CHƯA bàn giao "
            "(chưa có ngày Delivery).")
    skipped = len(all_rows) - len(rows)

    meta = {
        "kind":     "EXPORT",
        "project":  _uniform(rows, "project"),
        "customer": _uniform(rows, "customer"),
        "shipment": _uniform(rows, "shipment"),
        "note":     note,
    }
    try:
        ho_qr_ids = [r["qr_id"] for r in rows]
        handover_no = handover_create(
            ho_qr_ids, kind="EXPORT", project=meta["project"],
            customer=meta["customer"], shipment=meta["shipment"],
            note=note, created_by=user.get("username", ""))
        base_url = get_tunnel_url() or f"http://localhost:{PORT}"
        # Sinh file Excel + QR là việc NẶNG → chạy ở thread riêng để không chặn server
        await asyncio.to_thread(generate_handover_xlsx, handover_no, base_url, meta, rows)
    except Exception as e:
        log_error("handover_create", e)
        raise HTTPException(500, f"Lỗi tạo biên bản: {e}")

    audit(user.get("username", ""), "create_handover", handover_no,
          f"{len(rows)} cấu kiện đã đóng kiện (packing + packing no)")
    return {
        "status":      "ok",
        "handover_no": handover_no,
        "count":       len(rows),
        "skipped":     skipped,
        "download":    f"/api/handover/{handover_no}/download",
    }


@app.get("/api/handover/{handover_no}/download")
def download_handover(handover_no: str, request: Request):
    """Tải file .xlsx biên bản (tạo lại nếu thiếu)."""
    _require_auth(request)
    ho = handover_get(handover_no)
    if not ho:
        raise HTTPException(404, "Không tìm thấy biên bản.")
    from config import QR_OUT_DIR
    path = os.path.join(QR_OUT_DIR, f"{handover_no}.xlsx")
    if not os.path.exists(path):
        rows = handover_item_rows(handover_no)
        base_url = get_tunnel_url() or f"http://localhost:{PORT}"
        meta = {"kind": ho.get("kind", ""), "project": ho.get("project", ""),
                "customer": ho.get("customer", ""), "shipment": ho.get("shipment", ""),
                "note": ho.get("note", "")}
        path = generate_handover_xlsx(handover_no, base_url, meta, rows)
    return FileResponse(path, filename=f"{handover_no}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/delivery", response_class=HTMLResponse)
def delivery_page(request: Request, id: str):
    """Trang quét QR biên bản → xác nhận bàn giao."""
    ho = handover_get(id.strip())
    if not ho:
        return templates.TemplateResponse(request=request, name="error.html",
            context={"message": f"Không tìm thấy biên bản: {id}"})
    rows = handover_item_rows(id.strip())
    authed = bool(_verify_token(_get_token(request)))
    return templates.TemplateResponse(request=request, name="delivery.html",
        context={"ho": ho, "items": rows, "authed": authed, "handover_no": id.strip()})


@app.post("/api/handover/{handover_no}/confirm")
async def confirm_handover(handover_no: str, request: Request):
    """Xác nhận bàn giao: cập nhật delivery cho TẤT CẢ cấu kiện trong biên bản.
    Cần quyền 'confirm' (admin luôn có)."""
    user = _require_perm(request, "confirm")
    today = datetime.now().strftime("%Y-%m-%d")
    try:
        n = handover_confirm(handover_no, today, user.get("username", ""))
    except Exception as e:
        log_error("handover_confirm", e)
        raise HTTPException(500, f"Lỗi xác nhận: {e}")
    if n < 0:
        raise HTTPException(404, "Không tìm thấy biên bản.")
    audit(user.get("username", ""), "confirm_handover", handover_no,
          f"bàn giao {n} cấu kiện ngày {today}")
    _bump_db_version()  # dashboard cập nhật realtime
    return {"status": "ok", "handover_no": handover_no, "updated": n, "delivery": today}


# ─────────────────────────────────────────────────────────────
# ROUTES — SỬA / XÓA CHI TIẾT (có lưu vết)
# ─────────────────────────────────────────────────────────────

@app.patch("/api/items/{qr_id:path}")
async def edit_item(qr_id: str, request: Request):
    """Sửa chi tiết 1 cấu kiện (cần quyền 'edit'). Khóa Project & Item."""
    user = _require_perm(request, "edit")
    body = await request.json()
    module_name = body.get("module", "plating")  # Default to plating (items table) for backward compat
    fields = body.get("fields") if isinstance(body.get("fields"), dict) else body
    # Quy tắc: số lượng luôn = 1
    if "quantity" in fields:
        try:
            if float(str(fields["quantity"]).replace(",", "").strip()) != 1:
                raise HTTPException(400, "Số lượng phải = 1 (mỗi cấu kiện 1 đơn vị).")
        except HTTPException:
            raise
        except Exception:
            raise HTTPException(400, "Số lượng không hợp lệ (phải = 1).")
    # Không cho sửa định danh
    fields.pop("project", None); fields.pop("item", None)
    fields.pop("PROJECT", None); fields.pop("ITEM", None)
    try:
        res = update_item(qr_id.strip(), fields, module_name)
    except ValueError as e:
        # Lỗi nghiệp vụ (nhảy cóc công đoạn: Nhận hàng → Blasting → Xuất) → 400
        log_error("edit_item_order", e)
        raise HTTPException(400, str(e))
    except Exception as e:
        log_error("edit_item", e)
        raise HTTPException(500, f"Lỗi sửa: {e}")
    if res is None:
        raise HTTPException(404, "Không tìm thấy cấu kiện hoặc không có cột hợp lệ để sửa.")
    if res["changes"]:
        detail = "; ".join(f"{k}: {v[0]!r}→{v[1]!r}" for k, v in res["changes"].items())
        audit(user.get("username", ""), "edit_item", qr_id.strip(), detail)
        _record_change("item", qr_id.strip())   # realtime: vá đúng dòng vừa sửa
    return {"status": "ok", "qr_id": qr_id.strip(), "changes": res["changes"]}


@app.post("/api/items/delete")
async def delete_items_route(request: Request):
    """Xóa các cấu kiện đã chọn (cần quyền 'delete'). Có lưu vết."""
    user = _require_perm(request, "delete")
    body = await request.json()
    qr_ids = [str(q).strip() for q in (body.get("qr_ids") or []) if str(q).strip()]
    module_name = body.get("module", "plating")
    if not qr_ids:
        raise HTTPException(400, "Chưa chọn cấu kiện nào để xóa.")

    # Group the target qr_ids by project name
    by_project = {}
    for qr_id in qr_ids:
        parts = qr_id.split("/", 1)
        if len(parts) == 2:
            proj = parts[0]
            by_project.setdefault(proj, []).append(qr_id)

    def _sync_delete_excel():
        for proj, proj_qr_ids in by_project.items():
            with _EXCEL_WRITE_LOCK:
                dest = get_project_excel(proj)
                if os.path.exists(dest):
                    backup_project(proj)
                    info = excel_io._scan_workbook(dest)
                    sheet = info["sheet"]
                    qr_row = info["qr_row"]
                    wb = openpyxl.load_workbook(dest)
                    ws = wb[sheet]
                    deleted_count = excel_io.delete_items_from_excel(ws, qr_row, proj_qr_ids)
                    if deleted_count > 0:
                        _atomic_save_workbook(wb, dest)
                        invalidate_cache(proj)
                    else:
                        wb.close()

    try:
        await asyncio.to_thread(_sync_delete_excel)
    except Exception as e:
        log_error("delete_excel_sync", e)
        raise HTTPException(500, f"Lỗi đồng bộ file Excel: {e}")

    try:
        n = delete_items(qr_ids, module_name)
    except Exception as e:
        log_error("delete_items", e)
        raise HTTPException(500, f"Lỗi xóa: {e}")
    audit(user.get("username", ""), "delete_items", ",".join(qr_ids[:20]),
          f"xóa {n} cấu kiện")
    _record_change("delete", ids=qr_ids)     # realtime: xoá đúng các dòng này
    return {"status": "ok", "deleted": n}



@app.get("/api/audit")
def audit_list(request: Request, limit: int = 200):
    """Xem nhật ký lưu vết (admin only)."""
    _require_admin(request)
    return get_audit(limit)


# ─────────────────────────────────────────────────────────────
# STARTUP: sync lần đầu + in tóm tắt toàn vẹn DB↔Excel
# ─────────────────────────────────────────────────────────────

def _startup_sync_and_check():
    try:
        sync_all_projects()
    except Exception as e:
        log_error("startup_sync", e)
    try:
        rep = _integrity_report()
        bad = [r for r in rep if not r["in_sync"]]
        if bad:
            print(f"[Integrity] {len(bad)}/{len(rep)} dự án LỆCH DB↔Excel:")
            for r in bad[:20]:
                print(f"  - {r['project']}: Excel={r['excel']} DB={r['db']} "
                      f"(thiếu ở DB={len(r['missing_in_db'])}, thiếu ở Excel={len(r['missing_in_excel'])})")
            print("  → Mở 'Đồng bộ' và bấm 'Excel → DB' hoặc 'DB → Excel' để khớp lại.")
        else:
            print(f"[Integrity] OK — {len(rep)} dự án khớp DB↔Excel.")
    except Exception as e:
        log_error("startup_integrity", e)


# ─────────────────────────────────────────────────────────────
# ENTRYPOINT
# ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import uvicorn, multiprocessing
    multiprocessing.freeze_support()

    # Khởi tạo DB và sync lần đầu
    print(f"[DB] Initializing...")
    init_db()
    # Mỗi lần KHỞI ĐỘNG = phiên làm việc mới → XOÁ HẾT phiên cũ, bắt buộc đăng nhập lại.
    # (Cookie qr_token còn trong trình duyệt sẽ thành vô hiệu vì token không còn trong DB,
    #  nên không còn cảnh "mở lên là vào thẳng dashboard". Bảng sessions trong SQLite vẫn
    #  hữu ích cho nhiều worker trong CÙNG một lần chạy.)
    session_clear_all()
    print("[Auth] Đã xoá phiên cũ — yêu cầu đăng nhập lại.")
    # Dọn backup dư về đúng giới hạn (MAX_BACKUPS_PER_PROJECT) ngay khi khởi động
    prune_all_backups()
    # DB là nguồn gốc vận hành → sao lưu ngay lúc khởi động (Online Backup API)
    try:
        bk = backup_db()
        if bk:
            print(f"[DB] Backup: {os.path.basename(bk)}")
    except Exception as _e:
        log_error("startup_backup_db", _e)
    # Cấp sẵn quyền mới cho tài khoản user cũ (scan+confirm) để không gián đoạn vận hành
    _migrate_account_perms()
    # Khởi động daily sync scheduler (17:00)
    _start_midnight_scheduler()
    threading.Thread(target=_startup_sync_and_check, daemon=True).start()

    # Background tasks
    threading.Thread(target=start_tunnel,    daemon=True).start()
    threading.Thread(target=_watch_projects, daemon=True).start()
    # Khi chạy dưới nền tảng chung (run_all.bat), KHÔNG tự mở trình duyệt vào
    # app con — để Portal là cổng vào duy nhất.
    if not os.environ.get("PLATFORM_MODE"):
        threading.Thread(target=_open_browser, daemon=True).start()

    print(f"[Server] {APP_TITLE} v{APP_VERSION}")
    print(f"[Server] http://localhost:{PORT}/dashboard")

    uvicorn.run(app, host="0.0.0.0", port=PORT)
