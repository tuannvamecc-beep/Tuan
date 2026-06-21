# Nhật ký tối ưu & tính năng — QR ERP v2.3

Đợt này: (1) thêm cơ chế **UPLOAD LẠI = TRỘN, không thay thế file gốc** (có duyệt
ghi đè từng nội dung), và (2) vá các lỗi nêu trong `TU_VAN_CHUYEN_SAU_v2.2`
(trùng mã cấu kiện, ký tự '/', khoá tài khoản, ghi auth.json, dọn mã chết).
Đã kiểm thử: **19/19 pytest PASS** + kiểm tra tích hợp HTTP đầu-cuối PASS.

---

## 🟢 Tính năng mới — Upload lại là TRỘN, không thay thế file gốc

Trước đây upload lại một dự án đã có sẽ **thay thế toàn bộ** file Excel gốc (sau khi
backup). Nay đổi sang **trộn có kiểm soát**, giữ nguyên file gốc:

- **Cấu kiện mới** (chưa có trong file gốc) → **thêm dòng** vào file gốc.
- **Ô đang trống** của cấu kiện đã có → **điền** giá trị từ file mới (tự động).
- **Ô đã có giá trị mà file mới KHÁC** → **XUNG ĐỘT**: không tự ghi đè. Người có
  quyền `overwrite` được hiện **bảng duyệt** để tick **từng ô** muốn ghi đè; ô
  không tick → giữ nguyên giá trị gốc.
- **KHÔNG đụng** cột do hệ thống quản lý của cấu kiện đã có: ngày **Nhập/Xuất/
  Trạng thái** (quét QR) và **Delivery/Packing/Handover** (bàn giao) → bảo toàn dữ
  liệu quét/bàn giao thực tế. Riêng **dòng mới** thì chép nguyên các cột này từ
  file (vì cấu kiện chưa tồn tại, không ghi đè dữ liệu của ai).

**Phân quyền:**
- `upload`: thêm dòng mới + điền ô trống (kể cả dự án đã có). KHÔNG duyệt ghi đè.
- `overwrite`: được duyệt ghi đè ô xung đột. Admin luôn có.
- Bỏ ràng buộc cũ "upload lại cần quyền overwrite" — vì giờ không còn thay thế file.

**Luồng kỹ thuật:**
- `excel_io.py` (mới): `compute_merge()` so file gốc ↔ file mới → kế hoạch
  {added, filled, conflicts}; `apply_fills_and_rows()` ghi dòng mới + ô trống vào
  file gốc; `apply_overwrites()` ghi các ô đã duyệt. So sánh có chuẩn hoá số/ngày
  (5 ≡ 5.0) để không báo xung đột giả.
- Ghi vào file gốc qua `_atomic_save_workbook` + `_EXCEL_WRITE_LOCK` (nguyên tử, có
  khoá) + `backup_project()` trước khi sửa.
- `POST /api/upload`: dự án mới → nạp nguyên file; dự án đã có → trộn, trả
  `status=ok` / `ok_with_note` (không có quyền duyệt) / `needs_approval` (kèm
  `token` + danh sách `conflicts`).
- `POST /api/upload/resolve` (mới, cần `overwrite`): nhận `{token, approvals:
  [{qr_id, colkey}]}`, ghi đè các ô đã duyệt vào file gốc rồi sync DB. Giá trị mới
  lấy từ **hàng đợi server** (bảng `upload_staging`), không tin client.
- DB: bảng `upload_staging` + `staging_save/get/delete/prune` (tự dọn sau 1 ngày).
- UI (`dashboard.html`): modal **"Duyệt ghi đè"** hiện bảng *Mã CK · Cột · Giá trị
  gốc → Giá trị mới · [tick ghi đè]*, có "Chọn tất cả" / "Bỏ qua tất cả". Thông báo
  upload hiển thị `+N dòng, điền M ô`.
- *File:* `excel_io.py`, `db.py`, `main.py`, `templates/dashboard.html`.

---

## 🔴 Vá lỗi mất dữ liệu / an toàn

### 1. Chặn TRÙNG mã cấu kiện trong 1 file (chống mất dữ liệu âm thầm)
Khoá định danh là `PROJECT/ITEM` (`UNIQUE(qr_id)`). Trước đây upload chỉ kiểm tra
`Q'TY=1`, không chặn ITEM trùng → 2 cấu kiện cùng mã bị UPSERT gộp thành 1 (mất 1
cấu kiện, KPI/khối lượng sai) mà không cảnh báo. Nay **từ chối file** nếu có ITEM
trùng, kèm danh sách mã. *(File: `main.py`.)*

### 2. Chặn ký tự '/' trong mã cấu kiện
`/` dùng để tách `DỰ ÁN/MÃ CK`; mã chứa '/' làm sai khi quét QR (tách
project/item lệch). Nay **từ chối file** nếu ITEM chứa '/'. *(File: `main.py`.)*

### 3. Khoá đăng nhập theo (IP + username) thay vì chỉ username
Trước đây spam sai mật khẩu của username người khác có thể **khoá tài khoản họ**
(DoS). Nay khoá theo cặp `IP|username` (`_client_ip` đọc `X-Forwarded-For/
CF-Connecting-IP` khi sau tunnel) → không khoá được người khác, cũng không khoá lây
cả văn phòng sau một IP NAT. *(File: `main.py`.)*

### 4. Ghi `auth.json` NGUYÊN TỬ + có khoá
`_save_accounts` ghi ra file tạm rồi `os.replace` trong `_ACCOUNTS_LOCK` → tránh
hỏng file tài khoản nếu hai thao tác quản trị ghi đồng thời. *(File: `main.py`.)*

---

## 🟡 Dọn dẹp

### 5. Gỡ mã chết
Xoá `find_row_by_id`, `find_col_by_header`, `safe_num` (không luồng nào dùng) và gỡ
import thừa `SHEET_NAME`, `HEADER_ROW` khỏi `ingest.py`. Bỏ tham số `force_dates`
khỏi `/api/upload` (không còn ý nghĩa với mô hình trộn; `/api/sync?force_dates`
vẫn giữ cho thao tác đồng bộ thủ công). Sửa comment giờ chạy daily-sync (17:00,
không phải 00:00). *(File: `ingest.py`, `main.py`.)*

### 6. Test mới
`tests/test_merge_upload.py` (4 test): phân loại added/filled/conflict, không đụng
ngày QR, không báo xung đột giả 5 vs 5.0, ghi đúng/giữ đúng ô xung đột, staging
round-trip. Tổng **19/19 PASS**. *(File: `tests/`.)*

---

## Ghi chú vận hành
- Bạn chạy trực tiếp (`run.bat` / `python main.py`) → chỉ cần **khởi động lại
  server** là có hiệu lực, không cần build lại `.exe`.
- Bảng `upload_staging` tự tạo khi khởi động (CREATE IF NOT EXISTS) — không cần
  thao tác thủ công.

---

---

# Đợt 2 (v2.3) — Backup gọn + DB→Excel vá-tại-chỗ

### 7. Chỉ giữ DUY NHẤT 1 file backup mỗi dự án
- `MAX_BACKUPS_PER_PROJECT`: **20 → 1**. Mỗi lần ghi file gốc vẫn backup bản
  ngay-trước-khi-ghi, nhưng chỉ giữ lại bản gần nhất.
- Thêm `prune_all_backups()` (ingest) gom file backup theo tên dự án (kể cả dự án
  đã xoá) và dọn về đúng giới hạn; **gọi lúc khởi động** để áp dụng ngay, không
  phải chờ lần ghi sau. *(File: `config.py`, `ingest.py`, `main.py`.)*

### 8. `db-to-excel` & daily-sync 17h: VÁ TẠI CHỖ (hết phá file gốc) — §2.3
- **Trước:** `sync_db_to_excel_route` xoá sạch vùng dữ liệu rồi ghi lại theo thứ tự
  DB → mất định dạng/công thức, có thể đảo thứ tự dòng, dòng thiếu `src_file` biến mất.
- **Sau:** thêm `excel_io.patch_from_db()` — cập nhật ô **theo qr_id ngay tại chỗ**:
  KHÔNG xoá, KHÔNG sắp lại, KHÔNG mất dòng, không đụng cột/định dạng khác. Ô DB
  trống → **giữ nguyên** ô Excel (không bao giờ xoá dữ liệu sẵn có); qr_id có trong
  DB mà thiếu ở Excel → thêm dòng ở cuối. Cả `midnight_sync_job` (17h) và route thủ
  công dùng chung hàm này nên hành vi nhất quán & an toàn. *(File: `excel_io.py`, `main.py`.)*
- Test mới: `test_patch_from_db_in_place` (giữ Remark/dòng Excel-only, thêm dòng
  DB-only, cập nhật đúng ô). Tổng **20/20 PASS**.

---

### 9. Excel mới nhất → DB → MỌI dashboard, tự động & realtime
- Trước đây sau upload/sync/sửa-file, chỉ dashboard của CHÍNH người thao tác tải lại
  (`location.reload`/`loadData`); các dashboard khác đang mở không biết.
- Thêm `_bump_db_version()` (đẩy sự kiện `reload` qua SSE) tại 3 đường ghi DB:
  **upload (trộn)**, **`/api/sync` (Excel → DB)**, và **bộ theo dõi file
  `_watch_projects`** (sửa/đặt .xlsx trực tiếp vào `projects/` → tự sync trong ~30s).
  → Bản Excel mới nhất lan tới TẤT CẢ dashboard đang mở mà không cần F5.
- Lưu ý quy tắc "scan thắng": upload/sync KHÔNG đổi ngày Nhập/Xuất của cấu kiện đã
  có (bảo vệ dữ liệu quét). Muốn sửa ngày đã có → nút "Sửa" hoặc đồng bộ ép ghi
  (`/api/sync?force_dates=true`). *(File: `main.py`.)*

---

# Đợt 3 (v2.3) — Hoàn thiện §2.2: DB làm gốc + tăng độ bền (giữ Excel↔DB)

Theo lựa chọn vận hành: **DB là nguồn sự thật vận hành**, Excel vẫn là bản sao được
duy trì + kênh nhập/xuất (không gỡ tính năng nào). Chốt hợp đồng luồng dữ liệu trong
`KIEN_TRUC_DU_LIEU.md`.

### 10. Sao lưu SQLite an toàn (DB là gốc → phải bền)
- `db.backup_db()` dùng **Online Backup API** (chạy được khi DB đang mở/WAL, không
  cần dừng server) → `db/backup/master_<ts>.db`, giữ **7 bản** gần nhất
  (`MAX_DB_BACKUPS`). Chạy **lúc khởi động** và **đầu phiên 17h**.
- *File:* `config.py` (DB_BACKUP_DIR, MAX_DB_BACKUPS), `db.py`, `main.py`.

### 11. Kiểm tra toàn vẹn DB ↔ Excel
- `_integrity_report()` đối chiếu `qr_id` giữa Excel (theo file) và DB (theo
  `src_file`) cho từng dự án: liệt kê cấu kiện *thiếu ở DB* / *thiếu ở Excel*.
- `GET /api/integrity` (admin) + nút **"🔎 Kiểm tra toàn vẹn DB ↔ Excel"** trong
  modal Đồng bộ; tóm tắt cũng in ra console lúc khởi động.
- *File:* `main.py`, `templates/dashboard.html`.

### 12. Tài liệu hợp đồng luồng dữ liệu
- `KIEN_TRUC_DU_LIEU.md`: vai trò 2 kho, 4 luồng, quy tắc "scan thắng", độ bền &
  cách khôi phục DB, lưu ý cho người phát triển sau.

> Kiểm thử: **21/21 pytest PASS** (thêm `test_db_backup.py`) + kiểm tra tích hợp
> HTTP (integrity báo đúng khớp/lệch, backup_db tạo bản sao hợp lệ).

---

---

# Đợt 4 (v2.3) — Nốt 2 mục tối ưu còn lại (§2.4, §2.7)

### 13. Kết nối SQLite tái dùng theo thread (§2.4)
- Trước: mỗi truy vấn `sqlite3.connect()` mới + chạy lại 3 `PRAGMA` rồi đóng.
- Sau: mỗi thread giữ **1 kết nối bền** (đặt PRAGMA một lần) qua `threading.local()`;
  mỗi khối `with get_conn()` vẫn commit/rollback riêng nên thao tác không lẫn nhau.
  Tự mở lại khi `DB_FILE` đổi (giữ cô lập cho test). Giảm độ trễ khi quét QR / tải
  dashboard dày. *(File: `db.py`.)*

### 14. SSO chống DÙNG LẠI token chuyển giao (§2.7)
- `sso.issue()` tự thêm `jti` (nonce duy nhất) vào mọi token.
- Bảng `sso_jti` + `db.sso_jti_consume()`: mỗi `jti` chỉ tiêu thụ **1 lần** (lần sau
  → từ chối), tự dọn jti hết hạn. `/sso` chặn token phát lại → redirect `/login`
  (token cũ không có jti vẫn chạy — tương thích ngược). *(File: `sso.py`, `db.py`, `main.py`.)*
- Test: `test_sso.py` (4 test) + kiểm tra tích hợp `/sso` (dùng 1 lần OK, lần 2 bị
  chặn, token mới OK).

> **Tổng kiểm thử cuối: 25/25 pytest PASS** + các kiểm tra tích hợp HTTP (trộn upload,
> duyệt ghi đè, db-to-excel vá-tại-chỗ, integrity, backup DB, SSO replay).

---

## Toàn bộ hạng mục tư vấn — ĐÃ HOÀN TẤT
§2.1 (trùng ITEM) · §2.2 (DB làm gốc + độ bền, giữ Excel↔DB) · §2.3 (vá-tại-chỗ) ·
§2.4 (pool kết nối) · §2.5 (ký tự '/') · §2.6 (rate-limit theo IP) · §2.7 (SSO nonce) ·
§2.8 (auth.json nguyên tử, dọn mã chết) + tính năng **upload trộn có duyệt ghi đè**
+ **chỉ giữ 1 backup/dự án** + **backup DB** + **kiểm tra toàn vẹn** + realtime đa dashboard.
