# Đánh giá chuyên sâu — QR ERP v2.7

**Ngày đánh giá:** 21/06/2026  
**Phạm vi:** `main.py` (3049 dòng), `db.py` (1492), `excel_io.py`, `ingest.py`, `tunnel.py`, `sso.py`, `config.py`, `handover.py`, schema SQLite thực tế (`db/master`) và `error_log.txt`.  
**Mức độ:** 🔴 Nghiêm trọng · 🟠 Cần sửa · 🟡 Nên cải thiện

> Đây là bản đánh giá **trạng thái hiện tại của v2.7**, không lặp lại bản `RA_SOAT_CHUONG_TRINH.md` (v2.1). Phần lớn lỗi v2.1 (B1–B7, C1–C4, A1–A5) **đã được vá** ở v2.2/v2.3 và xác nhận là sửa đúng. Những phát hiện dưới đây chủ yếu là **nợ kỹ thuật mới phát sinh từ đợt tách 3 module (v2.5) và thêm Blasting/Packing (v2.7)**.

---

## 0. Tổng quan kiến trúc

Hệ thống là một **ERP theo dõi cấu kiện thép bằng QR** cho Amecc, kiến trúc:

- **Backend:** FastAPI + Uvicorn (1 worker), chạy bằng `python main.py` hoặc đóng gói PyInstaller (`QR_ERP.spec`, `console=True`).
- **Dữ liệu:** SQLite `db/master` (WAL) là **nguồn sự thật vận hành**; mỗi dự án 1 file Excel trong `projects/`; cache `parquet/`; ghi ngược DB→Excel lúc 17:00.
- **Công khai:** tự mở **Cloudflare/ngrok quick tunnel** để quét QR từ điện thoại; `host=0.0.0.0`.
- **Realtime:** SSE (`/api/events`) + bảng `changes` làm change-feed.
- **Bảo mật:** PBKDF2-SHA256 (200k vòng) có salt, phiên lưu trong bảng `sessions`, token ký HMAC, vai trò admin/user + danh sách `permissions`, rate-limit đăng nhập theo `IP|username`, SSO JWT chống replay (jti).
- **Nghiệp vụ:** Sản xuất (start→fitup→welding→shop_out + QC) → định tuyến theo `remark` (painting / galvanized "mạ" / thường) → Blasting → Nhập/Xuất kho → Bàn giao/Packing/Delivery.

**Mô hình 3 bảng song song** (đặc điểm trung tâm của v2.5+):

| Bảng | Vai trò | Số dòng (U305 hiện tại) |
|---|---|---|
| `production_items` | Sản xuất (module chính) | 10 |
| `painting_items` | Sơn | 5 |
| `items` | Mạ / kho / handover | 5 |

Ba bảng dùng chung không gian `qr_id` (`PROJECT/ITEM`) và **trùng ~90% số cột**.

---

## 1. Điểm mạnh (ghi nhận)

Cần khẳng định: chất lượng kỹ thuật cho một công cụ nội bộ là **tốt và có kỷ luật**. Cụ thể:

- **Ghi file nguyên tử + khoá:** `_atomic_save_workbook` (ghi tmp → `os.replace`) trong `_EXCEL_WRITE_LOCK`; `_save_accounts` cũng nguyên tử. Chống hỏng `.xlsx`/`auth.json` khi ghi đồng thời.
- **Vá-tại-chỗ Excel** (`excel_io.patch_from_db`): không xoá/sắp lại/mất dòng, không phá định dạng — đúng hướng và an toàn.
- **Sao lưu DB bằng Online Backup API** (`db.backup_db`), giữ 7 bản, chạy lúc khởi động + 17h.
- **Parse ngày `dayfirst=True`** trong `ingest.read_project_df` — xử lý đúng định dạng dd/mm/yyyy của VN (gốc rễ nhiều lỗi ngày trước đây).
- **Bảo mật đã trưởng thành:** mật khẩu admin lần đầu **ngẫu nhiên** (không còn `admin123`), `must_change_password`, chống open-redirect (`_safe_next`), cookie `httponly+samesite+Secure`, rate-limit theo `IP|username`, SSO nonce chống replay.
- **Upload có kiểm soát:** đọc theo khối chặn 50MB, validate trên file tạm trước, 1 dự án/file, chặn trùng ITEM và ký tự `/`, ràng buộc Q'TY=1; trộn có duyệt ghi đè (`upload_staging`).
- **Có nhật ký lưu vết** (`audit_log`) cho sửa/xoá/bàn giao.

---

## 2. 🔴 Phát hiện nghiêm trọng

### 🔴 2.1 — Trôi lệch schema (schema drift): code tham chiếu cột mà DB chưa có

**Bằng chứng cứng** (kiểm tra trực tiếp `db/master` hôm nay):

```
items           -> blasting? False | blasting_date? False
production_items -> blasting? False | blasting_date? False
painting_items   -> blasting? False | blasting_date? False
SELECT ... blasting FROM items  →  "no such column: blasting"
```

Và trong `error_log.txt` (19/06) lặp lại nhiều lần:

```
[api_dashboard_query] SELECTs to the left and right of UNION ALL do not have the same number of result columns
[db_sync_U305]  table production_items has no column named description
[upload_sync]   table production_items has no column named description
```

**Nguyên nhân:** schema được "thêm dần" bằng `ALTER TABLE ADD COLUMN` rời rạc trong `db._migrate()` (db.py:318–344) và **chỉ chạy khi khởi động** (`init_db()` trong khối `if __name__=="__main__"`). Trong khi đó `main.py`/`db.py` tham chiếu `blasting`, `blasting_date`, `description` ở **rất nhiều** truy vấn (dashboard handover main.py:578–602; `query_module_items` db.py:560–626; `handover_item_rows` db.py:933–963; `sync_*` db.py:1077–1106). Mỗi lần thêm cột mới vào code mà chưa khởi động lại (hoặc thứ tự migrate sai), các truy vấn này **ném lỗi** và bị `try/except` nuốt → dashboard handover trả về rỗng **âm thầm**.

**Tác động:** Bảng điều khiển module **Bàn giao đang lỗi trên DB hiện tại** (cho tới khi khởi động lại để `_migrate` bổ sung cột). Đây không phải sự cố một lần — error_log cho thấy nó **tái diễn theo mỗi lần đổi schema**.

**Khắc phục:**
1. Gộp toàn bộ định nghĩa cột vào `CREATE TABLE` chuẩn của cả 3 bảng (đồng bộ với `_ITEMS_EXTRA_COLS`), để DB mới tạo là đã đủ cột.
2. Thêm cơ chế **`schema_version`** (PRAGMA user_version) và chạy migrate **trước mọi truy vấn** một cách bắt buộc, có kiểm tra `PRAGMA table_info` rồi mới `SELECT`.
3. Sau mỗi lần thêm cột: **bắt buộc khởi động lại** + có 1 test khẳng định mọi cột truy vấn đều tồn tại trên cả 3 bảng.
4. Cho `_migrate` chạy idempotent đầy đủ cho **cả 3 bảng** (hiện `blasting`/`blasting_date` mới được thêm cho `production_items`/`painting_items` ở 330–344 nhưng cột tương ứng trên `items` phụ thuộc `_ITEMS_EXTRA_COLS` — dễ lệch).

---

### 🔴 2.2 — Ghi ngược DB→Excel và kiểm tra toàn vẹn CHỈ áp dụng cho bảng `items`

`midnight_sync_job` (main.py:2171–2195) và `/api/sync/db-to-excel` (main.py:2317–2323) đều:

```sql
SELECT ... FROM items WHERE src_file=?
```

`_integrity_report()` (main.py:1449) cũng chỉ:

```sql
SELECT src_file, qr_id FROM items
```

Nhưng **dữ liệu vận hành chính nằm ở `production_items` và `painting_items`** (xác nhận: U305 có 10 dòng production, 5 painting, chỉ 5 ở items).

**Tác động:**
- Tiến độ sản xuất (start/fitup/welding/shop_out, QC, %hoàn thành) và dữ liệu sơn **không bao giờ được ghi ngược ra Excel**. File Excel của các dự án sản xuất/sơn **dần lỗi thời** so với DB — phá vỡ hợp đồng "DB là gốc, Excel là bản sao được duy trì" mà `KIEN_TRUC_DU_LIEU.md` cam kết.
- `/api/integrity` so `items` ↔ Excel → với dự án sản xuất sẽ **báo lệch giả** (mọi cấu kiện "thiếu ở DB" vì chúng ở `production_items`), làm tính năng kiểm tra mất tin cậy.

**Khắc phục:** Cho writeback và integrity chạy **theo từng module** (lặp 3 bảng, hoặc gộp qua một view hợp nhất), ánh xạ các cột đặc thù (date_start…, color_code…) ra Excel; hoặc tách rõ "Excel chỉ là template nhập" và **bỏ** writeback/integrity cho production/painting để không gây hiểu nhầm.

---

### 🔴 2.3 — Toàn bộ app expose ra Internet qua quick tunnel

`uvicorn.run(app, host="0.0.0.0", port=PORT)` (main.py:3049) + tự khởi động Cloudflare/ngrok **quick tunnel** (main.py:3039 → `tunnel.start_tunnel`). Khi máy có `cloudflared`/`ngrok`, **toàn bộ ứng dụng** xuất hiện trên một URL công khai.

**Rủi ro & lưu ý:**
- Dù mọi endpoint đã yêu cầu đăng nhập (đã vá C1), **toàn bộ bề mặt tấn công** nằm trên Internet công khai (login brute-force chỉ chặn 8 lần/10 phút/IP — kẻ tấn công đổi IP/forge `X-Forwarded-For` để né, vì `_client_ip` tin header `X-Forwarded-For` đầu tiên một cách vô điều kiện — main.py:1659).
- Quick tunnel đổi URL mỗi lần khởi động → **mọi tem QR đã in trỏ URL cũ sẽ hỏng** (đã có cảnh báo `_warn_ephemeral`, nhưng đây là rủi ro vận hành thật).
- Thiếu các security header (HSTS/CSP/X-Frame-Options) và chưa giới hạn theo IP nội bộ.

**Khắc phục:** Dùng **Named Tunnel + tên miền cố định** (`PUBLIC_BASE_URL`) để QR bền; cân nhắc Cloudflare Access/Zero-Trust trước app; với endpoint quét (`/update-status`) cân nhắc **token thiết bị/chữ ký QR** thay vì chỉ phiên đăng nhập; thêm security headers; chỉ tin `X-Forwarded-For` từ proxy đã biết.

---

## 3. 🟠 Cần sửa

### 🟠 3.1 — Trùng lặp 3 bảng & 3 nơi tính `status` khác nhau

`status` được suy ra ở **ba chỗ với logic khác nhau**:

| Nơi | Logic |
|---|---|
| `sync_*` (db.py:1108) | export→EXPORT, blasting→BLASTING, import→IMPORT, else PENDING |
| `update_item_status_db` (main.py:1984) | giống trên (theo ngày) |
| `api_dashboard_data` (main.py:677–709) | **khác**: module production dùng `date_start`/`date_shop_out`; handover dùng `delivery`; warehouse dùng import/blasting/export |

Hệ quả: cùng một cấu kiện có thể mang `status` khác nhau giữa cột DB và bảng dashboard, gây **lệch KPI** giữa các màn hình. Ngoài ra trạng thái **`WAITING`** (định tuyến sơn/mạ, db.py:1144) **không được tính** vào `pending` lẫn `imported` (get_kpi db.py:1300–1303; main.py:740–745) → KPI **đếm thiếu**.

**Khắc phục:** Tập trung 1 hàm `derive_status(row, module)` duy nhất dùng chung cho cả ghi DB lẫn render dashboard; quyết định rõ `WAITING` được xếp vào nhóm nào.

### 🟠 3.2 — `ref_date` vẫn còn trống ở một số luồng mới → lọc theo ngày đếm thiếu

Kiểm tra DB hiện tại: `items` có 1 dòng (BM-1) `export_date='2026-06-20'` nhưng **`ref_date=''`**; `painting_items` cũng 1 dòng tương tự.

Lỗi B1 cũ chỉ được vá trong `update_item_status_db`. Các **luồng mới** chưa nhất quán: định tuyến galvanized/painting trong `sync_project_to_db` (db.py:1167–1214) chèn dòng `status='WAITING'` với `ref_date` lấy từ `_refdate(row)` (thường rỗng); `mark-stage` shop_out chèn vào `items`/`painting_items` cũng có nhánh không đặt `ref_date`.

**Tác động:** `query_items`/`api_dashboard_data` lọc `date_from/date_to` đều có điều kiện `ref_date != ''` → các cấu kiện này **biến mất** khi lọc theo khoảng ngày, và biểu đồ theo tháng (`get_by_month`) bỏ sót.

**Khắc phục:** Mọi nơi đặt `import_date/export_date/blasting_date` phải đồng thời tính lại `ref_date = export or blasting or import` (như `update_item_status_db` đã làm) — gom vào 1 helper dùng chung.

### 🟠 3.3 — Truy vấn handover 3-nhánh UNION: mong manh và rủi ro đếm trùng

Dashboard handover và `query_module_items("handover")` dựng `UNION ALL` 3 bảng với `qr_id NOT IN (SELECT qr_id FROM ...)` lặp lại mỗi request (main.py:578–602; db.py:560–626). Vấn đề:

- **Đếm trùng:** một `qr_id` xuất hiện ở **cả `painting_items` lẫn `items`** (khi việc xoá dòng `WAITING` định tuyến không khớp điều kiện) sẽ bị tính **2 lần** (nhánh painting và nhánh items đều không loại trừ lẫn nhau).
- **Cột bất nhất:** SELECT handover **không chọn** `date_start`/`date_shop_out`, nhưng Python lại đọc `_v(r,"date_shop_out")` (main.py:683) → luôn rỗng.
- **Hiệu năng:** `NOT IN (subquery)` + 3 lần quét bảng cho mỗi lần tải dashboard; với dữ liệu lớn sẽ chậm (đây cũng là nơi từng phát sinh lỗi "UNION column mismatch").

**Khắc phục:** Tạo **một VIEW hợp nhất** (hoặc bảng nguồn duy nhất + cột `module`) thay cho 3 bảng song song; dùng `LEFT JOIN ... IS NULL` hoặc `NOT EXISTS` thay `NOT IN`; chọn nhất quán đúng tập cột.

### 🟠 3.4 — Ghép nối module bằng "chuỗi ma thuật" & sửa chỉ một bảng

`edit_item`/`delete` mặc định `module="plating"` → `get_module_table("plating")` không có trong map nên rơi về `items` (db.py:359–361). `update_item` sửa **chỉ 1 bảng** (db.py:861–901). Một cấu kiện galvanized tồn tại đồng thời ở `production_items` và `items`; sửa ở bảng này **không lan** sang bảng kia → dữ liệu hai bảng phân kỳ.

**Khắc phục:** Chuẩn hoá danh sách module (loại bỏ "plating" mơ hồ), và khi sửa/xoá phải đồng bộ mọi bảng chứa `qr_id` đó (như `delete_items` đã làm — nó xoá ở cả 3 bảng).

### 🟠 3.5 — Một worker + khoá trong tiến trình → không mở rộng được

`_EXCEL_WRITE_LOCK`, `_LOGIN_FAILS`, `_SERVER_WRITES`, `_ACCOUNTS_LOCK` đều là biến **trong bộ nhớ 1 tiến trình**. Dù phiên/đổi/staging đã lưu DB (cho phép nhiều worker), các khoá này khiến **bắt buộc chạy đúng 1 worker** (`uvicorn.run(app)` mặc định 1 worker). Với vài chục người dùng nội bộ thì chấp nhận được, nhưng cần biết giới hạn này (một thao tác ghi Excel/PDF nặng vẫn nối hàng sau threadpool).

---

## 4. 🟡 Nên cải thiện

- **🟡 4.1 — Khởi tạo nằm trong `if __name__=="__main__"`:** `init_db()`, scheduler 17h, tunnel, backup, `session_clear_all`, `_migrate_account_perms` chỉ chạy khi gọi `python main.py`. Nếu sau này chạy `uvicorn main:app` hoặc gunicorn (cách triển khai chuẩn, và là điều kiện để có nhiều worker) thì **không cái nào chạy** → DB không migrate, không có lịch 17h, không tunnel. Nên chuyển sang **FastAPI lifespan** (`@asynccontextmanager`).
- **🟡 4.2 — `read_project_df` lặng lẽ bỏ dòng thiếu Q'TY** (ingest.py:171–177). Dòng Excel không có Q'TY bị loại khỏi ingest → mất dữ liệu/khiến integrity báo lệch. Nên cảnh báo số dòng bị loại.
- **🟡 4.3 — Bền vững SQLite:** `master-wal` đang ~830KB (chưa checkpoint). Với DB là nguồn gốc, nên `PRAGMA wal_checkpoint(TRUNCATE)` định kỳ; cân nhắc `synchronous=FULL` cho dữ liệu trọng yếu (đang `NORMAL`).
- **🟡 4.4 — Phụ thuộc không khoá phiên bản:** `run.bat` chạy `pip install fastapi uvicorn ... ` (không ghim phiên bản) **mỗi lần khởi động** → môi trường có thể trôi theo bản mới nhất, khó tái lập. Nên `pip install -r requirements.txt` và **ghim version** (`==`).
- **🟡 4.5 — Lỗi bị nuốt im lặng:** nhiều `except Exception → log_error` khiến truy vấn hỏng (như 2.1) không hiện ra cho người dùng — dashboard chỉ "trống". Nên surface lỗi nghiêm trọng lên UI/health-check.
- **🟡 4.6 — Không có bộ test trong cây mã hiện tại:** changelog nhắc `tests/` 25/25 PASS nhưng thư mục không còn; chỉ có các `verify_*.py` rời rạc. Nên đưa test (status/KPI/ref_date/migration) vào CI tối thiểu.
- **🟡 4.7 — `_client_ip` tin tuyệt đối `X-Forwarded-For`** (main.py:1659): kẻ tấn công đặt header tuỳ ý để né rate-limit hoặc nguỵ trang IP trong audit. Chỉ nên tin header này khi request đến từ proxy/tunnel đã biết.
- **🟡 4.8 — Dọn dẹp & nhất quán:** `APP_VERSION="2.1.0"` (config.py:21) trong khi sản phẩm là v2.7; thuật ngữ lẫn lộn "plating/Mạ/warehouse/galvanized"; comment "midnight" cho job 17h; `preview_giao_dien.html` (87KB) và `qr_preview_demo.html` có vẻ không dùng; `QR_ERP_v2.7.rar` (610KB) nằm trong thư mục mã nguồn nên loại bỏ; `dashboard.html` 160KB một file — nên tách JS/CSS để dễ bảo trì.
- **🟡 4.9 — `SESSION_TTL = 7 ngày` trên URL công khai:** cân nhắc rút ngắn; token ký HMAC hiện **dư thừa** (raw đã phải khớp 1 dòng trong `sessions`) — vô hại nhưng có thể bỏ để đơn giản.

---

## 5. Thứ tự ưu tiên xử lý (đề xuất)

1. **2.1 — Sửa schema drift** (gây lỗi đang diễn ra). Gộp `CREATE TABLE` đủ cột cho cả 3 bảng + `user_version` + migrate bắt buộc trước truy vấn. *(Nửa ngày)*
2. **2.2 — Writeback/integrity theo module.** Production/painting phải ghi ngược Excel hoặc tuyên bố rõ là một chiều. *(1 ngày)*
3. **3.2 + 3.1 — Gom `ref_date` và `derive_status` về 1 helper dùng chung** cho mọi luồng ghi + dashboard. *(Nửa ngày, sửa lỗi đếm KPI/ lọc ngày)*
4. **2.3 — Cố định tunnel + siết bảo mật:** Named Tunnel/`PUBLIC_BASE_URL`, security headers, `X-Forwarded-For` tin có điều kiện. *(Nửa ngày)*
5. **3.3 + 3.4 — Hợp nhất 3 bảng bằng VIEW/cột `module`**, bỏ `NOT IN`, đồng bộ sửa/xoá đa bảng. *(1–2 ngày, giảm nợ kỹ thuật gốc rễ)*
6. **4.1 + 4.4 + 4.6 — Lifespan, ghim phụ thuộc, test tối thiểu** để vận hành/triển khai bền. *(1 ngày)*

---

## 6. Kết luận

v2.7 là một hệ thống nội bộ **vững về kỹ thuật nền tảng** (ghi nguyên tử, backup, bảo mật, parse ngày, realtime) và đã xử lý sạch các lỗi của v2.1. **Rủi ro lớn nhất hiện nay không phải bảo mật mà là tính nhất quán dữ liệu** sinh ra từ kiến trúc **3 bảng song song** (v2.5): schema trôi lệch gây lỗi đang diễn ra (2.1), ghi ngược/đối chiếu Excel bỏ sót 2/3 dữ liệu (2.2), và logic `status`/`ref_date` bị nhân bản nhiều nơi (3.1, 3.2). Giải quyết gốc rễ là **hợp nhất mô hình dữ liệu** (một nguồn + cột `module`, hoặc một VIEW thống nhất) — sau đó writeback, integrity, KPI và handover đều quy về một chỗ, giảm mạnh nợ kỹ thuật cho các phiên bản sau.
