# Rà soát sâu QR ERP v2.1 — Điểm nghẽn & Lỗi

Ngày rà soát: 14/06/2026. Phạm vi: `main.py`, `db.py`, `ingest.py`, `config.py`, `qr_print.py`, `tunnel.py`.

Mức độ: 🔴 Nghiêm trọng · 🟠 Cần sửa · 🟡 Nên cải thiện

---

## A. ĐIỂM NGHẼN HIỆU NĂNG

### 🔴 A1. Route `async def` nhưng làm việc nặng đồng bộ → treo toàn server
Đây là điểm nghẽn lớn nhất. Hầu hết route khai báo `async def` nhưng bên trong gọi các hàm **chặn (blocking)**: `pandas.read_excel`, `openpyxl.load_workbook/save`, truy vấn SQLite, tạo ảnh PIL.

Ví dụ: `api_dashboard_data`, `upload_project`, `api_sync`, `sync_db_to_excel_route`, `regen_qr`, `download_qr_print`, `track`.

FastAPI chạy `async def` ngay trên event loop. Một lệnh `wb.save()` hay `read_all_projects()` mất vài giây sẽ **đóng băng toàn bộ server**: SSE (`/api/events`), poll, mọi người dùng khác đều đứng hình cho tới khi xong.

**Khắc phục:** đổi các route nặng thành `def` thường (FastAPI tự đẩy sang threadpool), hoặc bọc phần nặng bằng `await run_in_executor(...)`. Riêng `midnight_sync`/`db-to-excel` nên chạy trong thread riêng và trả về ngay (job nền).

### 🟠 A2. `api_dashboard_data` kéo TOÀN BỘ dòng rồi lọc bằng Python
`query_items(project="", customer="", ...)` lấy hết bảng, sau đó lọc project/customer/shipment/stage bằng vòng `for` trong Python mỗi request. Các cột đã có index (project, customer, shipment) nhưng không được dùng. Với dữ liệu lớn, mỗi lần load dashboard là một lần quét toàn bảng + dựng lại table trong RAM.

**Khắc phục:** đẩy bộ lọc xuống SQL (`WHERE project IN (...)`), chỉ tính KPI/aggregate bằng `SUM/COUNT GROUP BY` thay vì lặp Python.

### 🟠 A3. `/track` với mã lạ → đọc lại tất cả dự án
Trong `track`, nếu file dự án không tồn tại thì gọi `read_all_projects()` (đọc + merge mọi Excel). Một mã QR sai/cũ có thể làm mỗi lần quét đọc lại toàn bộ. Nên tra cứu trực tiếp trong SQLite theo `qr_id` thay vì đọc Excel.

### 🟠 A4. `generate_qr_cards` dựng mọi ảnh full-res trong RAM
`_cards_to_a4_pdf` giữ tất cả `Image` của một shipment trong list rồi ghép — dự án lớn = tốn bộ nhớ lớn, dễ phình RAM. Cân nhắc xử lý theo lô / giải phóng ảnh sau khi paste.

### 🟡 A5. `list_projects()` quét thư mục nhiều lần mỗi request
`api_dashboard_data` gọi `list_projects()` 2 lần (trong `meta` và fallback), `projects_page`/`api_projects` lặp `query_items` cho từng dự án (N truy vấn). Gộp lại 1 truy vấn `GROUP BY project`.

---

## B. LỖI LOGIC (BUG)

### 🔴 B1. Quét QR KHÔNG cập nhật `ref_date` → bộ lọc theo ngày bỏ sót dữ liệu
`update_item_status_db` chỉ ghi `import_date`/`export_date`/`status`, **không đụng `ref_date`**. Nhưng `query_items` lọc `date_from/date_to` theo `ref_date`, và `get_by_month` cũng dựa vào `ref_date`.

Hệ quả: item lúc đồng bộ còn PENDING có `ref_date` rỗng; sau khi quét QR (có ngày nhập/xuất) vẫn **không xuất hiện** khi lọc theo khoảng ngày, và biểu đồ theo tháng sai. Đây là lỗi dữ liệu thật sự.

**Khắc phục:** trong `update_item_status_db`, cập nhật luôn `ref_date = export_date or import_date`.

### 🟠 B2. Lọc `date_to` loại nhầm đúng ngày cuối
`ref_date` được lưu dạng chuỗi timestamp đầy đủ (`"2026-06-30 00:00:00"`), còn `date_to` là `"2026-06-30"`. So sánh chuỗi: `"2026-06-30 00:00:00" <= "2026-06-30"` → **False**, nên item đúng ngày cuối bị loại.

**Khắc phục:** chuẩn hoá `ref_date` chỉ lưu `YYYY-MM-DD`, hoặc so sánh `date(ref_date) <= date_to`.

### 🟠 B3. `total_qty` và `qty` theo dự án bị cắt phần thập phân
Trong `api_dashboard_data`: `total_qty += int(qty)` và `bp["qty"] += int(qty)` — `int()` cắt cụt số lẻ (ví dụ 2.5 → 2). KPI số lượng sẽ sai nếu Q'TY có phần thập phân. (Hàm `get_kpi` trong db.py thì cộng đúng bằng float — hai nơi tính lệch nhau.)

### 🟠 B4. ZIP QR gom luôn PNG của dự án khác / lần tạo cũ
Trong `generate_qr_cards`, kể cả khi truyền `project_filter`, bước đóng gói vẫn `out_root.glob("**/*.png")` — gom **mọi PNG còn sót** trong `qr_output/` (các dự án khác, lần chạy trước). Tạo lại QR cho 1 dự án vẫn ra ZIP chứa tất cả, và file cũ không bao giờ bị dọn.

**Khắc phục:** chỉ zip PNG/PDF vừa tạo trong lần này (dùng danh sách `png_path` đã thu thập), hoặc xoá thư mục output của dự án trước khi tạo.

### 🟡 B5. Re-upload Excel: sửa ngày trong Excel sẽ KHÔNG được áp dụng
UPSERT trong `sync_project_to_db` chỉ ghi `import/export` khi DB đang rỗng (ưu tiên dữ liệu quét). Đúng theo thiết kế "scan thắng", nhưng nếu người dùng **sửa tay ngày trong Excel** rồi upload lại thì thay đổi bị bỏ qua mà không có cảnh báo. Cần nêu rõ trong tài liệu/UX, hoặc thêm chế độ "ép ghi từ Excel".

### 🟡 B6. `auth_logout` chỉ xoá token từ header, bỏ qua cookie
Người dùng đăng nhập bằng cookie `qr_token`, khi logout hàm chỉ đọc `X-Auth-Token` header → token trong `_TOKENS` không bị xoá, phiên vẫn sống. Nên đọc cả cookie.

### 🟡 B7. `_watch_projects` tự kích hoạt vòng lặp với chính midnight-sync
`midnight_sync_job`/`db-to-excel` ghi lại file Excel → đổi mtime → `_watch_projects` lại sync. Hiện vô hại (UPSERT bảo toàn), nhưng gây ghi log/đọc thừa. Nên bỏ qua mtime do chính server vừa ghi.

---

## C. AN TOÀN / BẢO MẬT

### 🔴 C1. Endpoint cập nhật trạng thái KHÔNG xác thực + lộ ra Internet
`/update-status` và `/api/update-status` không gọi `_require_auth`. Kết hợp với `host="0.0.0.0"` và tunnel Cloudflare công khai, **bất kỳ ai** có URL đều ghi được IMPORT/EXPORT vào DB. Nếu là chủ ý (máy quét không đăng nhập) thì nên giới hạn bằng token thiết bị / chữ ký mã QR.

### 🔴 C2. Mật khẩu hash SHA-256 không salt + tài khoản mặc định admin/admin123
`auth.json` tự tạo `admin/admin123`. Hash SHA-256 trần (không salt, không KDF) dễ bị dò qua rainbow table. Toàn hệ thống lại expose ra Internet. Nên dùng `bcrypt`/`argon2`, buộc đổi mật khẩu mặc định.

### 🟠 C3. Token chỉ ở RAM (`_TOKENS`), không dọn rác, mất khi restart
Mỗi lần khởi động lại server, mọi người bị đăng xuất. Token hết hạn chỉ bị xoá khi tình cờ được truy cập lại → rò rỉ bộ nhớ chậm. `SECRET_KEY` đã sinh ra nhưng **không dùng** (token là chuỗi ngẫu nhiên, không ký). Cân nhắc JWT ký bằng SECRET_KEY hoặc lưu token vào SQLite.

### 🟡 C4. Giới hạn upload 50MB nhưng đọc cả file vào RAM trước khi kiểm tra
`content = await file.read()` nạp toàn bộ vào RAM rồi mới check kích thước — vẫn có thể bị nuốt RAM bằng nhiều request đồng thời. Nên kiểm tra `Content-Length` trước, hoặc đọc theo luồng.

---

## D. ĐỘ BỀN / VẬN HÀNH

### 🟠 D1. SQLite ghi đồng thời từ nhiều thread → nguy cơ "database is locked"
Có nhiều nguồn ghi cùng lúc: request quét QR, `_watch_projects`, scheduler 17h, sync thủ công. WAL giúp giảm nhưng ghi đồng thời vẫn có thể lock. Nên đặt `PRAGMA busy_timeout`, và serial hoá các tác vụ ghi nặng (db-to-excel) bằng một lock.

### 🟠 D2. `db-to-excel` xoá sạch rồi ghi lại — rủi ro mất/đảo thứ tự dòng
Bước 8 xoá toàn bộ ô dữ liệu rồi ghi lại theo thứ tự DB. Nếu một dòng có `src_file` NULL (dữ liệu cũ) sẽ bị loại khỏi DB-rows và **biến mất khỏi Excel**. Có chốt chặn `if not db_rows: skip` cho cả dự án, nhưng không chặn mất từng dòng lẻ. Ngoài ra thứ tự dòng người dùng có thể bị sắp xếp lại. Cần backup (đã có) + đối chiếu số dòng trước/sau khi ghi.

### 🟡 D3. `uvicorn.run(app)` một worker, không reload, mở trình duyệt cứng
`_open_browser` luôn bật trình duyệt — không phù hợp nếu chạy như dịch vụ/headless. Một worker + A1 = nghẽn nặng. Cân nhắc nhiều worker (nhưng `_TOKENS` in-RAM sẽ không chia sẻ → cần token lưu DB trước).

### 🟡 D4. Thiếu `requirements.txt`, không test
Không có file khoá phụ thuộc (fastapi, uvicorn, pandas, openpyxl, qrcode, pillow, apscheduler, requests, pyarrow). Khó tái lập môi trường. Không có unit test cho phần logic dễ sai (status, KPI, ngày).

### 🟡 D5. Mã chết / nhập thừa
`find_row_by_id`, `find_col_by_header`, `safe_num`, `HEADER_ROW`, `SHEET_NAME`, `QR_PRINT_OUT` được import/khai báo nhưng phần lớn không dùng trong luồng hiện tại. Dọn để giảm nhiễu.

---

## ƯU TIÊN XỬ LÝ (đề xuất)

1. **B1 + B2** — sửa `ref_date` khi quét & chuẩn hoá định dạng ngày (lỗi dữ liệu đang ảnh hưởng báo cáo).
2. **A1** — bỏ `async` cho route nặng / đẩy ra threadpool (giải phóng nghẽn toàn cục).
3. **C1 + C2** — xác thực cho update-status & thay hash mật khẩu, đổi mật khẩu mặc định.
4. **B3** — sửa `int(qty)` thành cộng float.
5. **B4** — chỉ zip file vừa tạo, dọn PNG cũ.
6. **A2/A3** — đẩy lọc xuống SQL, tra cứu `/track` qua SQLite.
