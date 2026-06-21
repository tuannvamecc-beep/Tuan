# Nhật ký tối ưu & vá lỗi sâu — QR ERP v2.2

Đợt này xử lý các vấn đề **bản rà soát cũ chưa nêu** (phát hiện khi đọc lại toàn bộ
mã + đối chiếu CHANGELOG với thực tế). Xem phân tích đầy đủ trong
`TU_VAN_CHUYEN_SAU_v2.1.md`. Tất cả thay đổi đã được kiểm thử logic độc lập (5/5 PASS).

---

## 🔴 P0 — Nghiêm trọng

### 1. `auth.json` về `BASE_DIR` — chống mất tài khoản khi cập nhật bản .exe
- **Trước:** `AUTH_FILE` định vị bằng `__file__` → khi đóng gói rơi vào `_internal\`
  (bị ghi đè mỗi lần cập nhật) → mất tài khoản, reset về `admin/admin123`.
- **Sau:** `AUTH_FILE = os.path.join(BASE_DIR, "auth.json")` — nằm cạnh `.exe`, cùng
  chỗ với `projects\`/`db\`, được giữ lại qua các lần cập nhật.
- Cập nhật `HUONG_DAN_DONG_GOI.md`: nêu rõ phải GIỮ LẠI `auth.json` (và `.secret_key`)
  khi copy đè bản mới.
- *File:* `main.py` (AUTH_FILE), `HUONG_DAN_DONG_GOI.md`.

### 2. Siết bảo mật đăng nhập (mật khẩu mặc định + chống dò)
- **Ép đổi mật khẩu phía server:** tài khoản còn cờ `must_change_password` bị chặn
  mọi thao tác ghi/quản trị (`_block_if_must_change` gọi trong `_require_admin` và
  `_require_perm`) cho tới khi đổi mật khẩu. Trước đây chỉ chặn ở giao diện → gọi
  thẳng API vẫn dùng được `admin123`.
- **Giới hạn đăng nhập sai:** khoá tạm theo username sau 8 lần sai trong 10 phút
  (`_login_retry_after`/`_login_record_fail`/`_login_clear`), trả HTTP 429. Chống dò
  mật khẩu khi app lộ ra Internet.
- *File:* `main.py`.

### 3. Khoá ghi Excel + ghi nguyên tử — chống HỎNG file .xlsx
- **Trước:** midnight (17h), `db-to-excel` thủ công, upload cùng `wb.save()` một file
  không khoá, không nguyên tử → hai tiến trình ghi đè nhau có thể làm hỏng .xlsx
  (mất dữ liệu thật, không chỉ "database is locked").
- **Sau:** thêm `_EXCEL_WRITE_LOCK` (RLock) + hàm `_atomic_save_workbook()` ghi ra
  file tạm rồi `os.replace()` (nguyên tử) bên trong khoá. Áp dụng cho cả 3 đường ghi
  (midnight, db-to-excel, upload-move). Người đọc luôn thấy file hoàn chỉnh cũ hoặc mới.
- *File:* `main.py`.

---

## 🟠 P1 — Cần sửa

### 4. Phiên đăng nhập giữ qua restart + TTL hợp lý
- Bỏ `session_clear_all()` lúc khởi động (mâu thuẫn với mục tiêu "không mất khi
  restart"); thay bằng `session_cleanup()` chỉ dọn phiên ĐÃ hết hạn.
- `SESSION_TTL` rút từ **30 ngày → 7 ngày** (an toàn hơn khi lộ ra Internet).
- *File:* `main.py`.

### 5. Cookie phiên bật `Secure` khi chạy qua HTTPS (tunnel)
- `_set_session_cookie()` tự thêm `secure=True` khi `X-Forwarded-Proto: https`
  (sau Cloudflare) — localhost http vẫn chạy được. Dùng thống nhất ở `login` và `sso`.
- *File:* `main.py`.

### 6. Cảnh báo khi re-upload Excel có ngày khác dữ liệu đã quét (B5)
- Upload xong, đếm số dòng có ngày Nhập/Xuất trong Excel KHÁC ngày đang lưu (DB giữ
  ngày quét QR theo thiết kế "scan thắng"). Nếu có, trả `status=ok_with_note` + thông
  điệp hướng dẫn dùng nút "Sửa" trên dashboard. Không còn âm thầm bỏ qua chỉnh sửa.
- *File:* `main.py`.

---

## 🟡 P2 — Độ bền & dọn dẹp

### 7. Dọn backup tự động
- `backup_project()` chỉ giữ **20 bản gần nhất** mỗi dự án (`_prune_backups`), không
  để `projects/backup/` phình vô hạn. Cấu hình `MAX_BACKUPS_PER_PROJECT` trong config.
- *File:* `ingest.py`, `config.py`.

### 8. Xoay vòng `error_log.txt`
- Khi log vượt **2 MB** (`MAX_LOG_BYTES`), tự đổi sang `error_log.txt.1` rồi ghi mới.
- *File:* `ingest.py`, `config.py`.

### 9. Chống `_watch_projects` tự kích hoạt (B7)
- Ghi nhớ mtime file do CHÍNH server vừa ghi (`_SERVER_WRITES`); watch bỏ qua, không
  sync ngược lại → hết vòng lặp watch ↔ midnight/db-to-excel.
- *File:* `main.py`.

---

---

# Đợt 2 — Hoàn tất các phần còn lại

### R1. Bộ test thật (pytest) — `tests/`
- `tests/test_data_layer.py` (10 test) + `tests/test_ingest.py` (5 test) + `conftest.py`.
- Phủ đúng các phần dễ sai: suy luận status từ ngày, chuẩn hoá `ref_date` về YYYY-MM-DD,
  lọc ngày BAO GỒM ngày biên (B2), KPI cộng số thực (B3), quy tắc "scan thắng" vs
  "ép ghi từ Excel", metadata luôn cập nhật, cấp số biên bản tuần tự, gom theo tháng,
  change-feed, chuẩn hoá cột Excel, dọn backup.
- Chạy: `pip install pytest` rồi `pytest -q`. **Đã chạy thử: 15/15 PASS.**
- *File:* `tests/`, `requirements.txt` (thêm pytest).

### R2. Chế độ "ép ghi từ Excel" (force_dates)
- `sync_project_to_db(..., force_dates=True)`: ghi đè import/export/ref_date theo Excel
  (mặc định vẫn "scan thắng"). Bật qua `POST /api/sync?force_dates=true` hoặc field
  `force_dates=1` khi upload. Có ghi audit khi dùng. Giải quyết triệt để B5.
- *File:* `db.py`, `main.py`.

### R3. `SECRET_KEY` hết là mã chết — ký token phiên
- Token phiên nay có dạng `<random>.<HMAC-SHA256(SECRET_KEY)>`; `_verify_token` kiểm
  tra chữ ký trước (loại nhanh token giả mạo, không cần truy vấn DB). Token cũ trong DB
  vẫn dùng được (tương thích ngược, không đăng xuất hàng loạt).
- *File:* `main.py`.

### R4. Change-feed lưu DB — sẵn sàng nhiều worker + bền qua restart
- Bảng `changes` trong SQLite + `record_change`/`changes_since`/`change_version`.
- `_record_change`/`_changes_since` và SSE/poll trong `main.py` chuyển sang đọc/ghi DB
  thay vì biến RAM của 1 tiến trình → nhiều worker dùng chung, không mất khi restart.
  Tự prune giữ 1000 event gần nhất.
- *File:* `db.py`, `main.py`.

> **Kiểm thử đợt 2:** lớp dữ liệu (`db.py`/`ingest.py`/`config.py` bản đã vá) được dựng
> lại trong môi trường sạch và chạy `pytest` thật → **15/15 PASS**. Các thay đổi
> `main.py` được rà từng đoạn + kiểm tra không còn tham chiếu cũ (`_DB_VERSION`…).

## Còn lại (tuỳ chọn, không bắt buộc)
- **Bật nhiều worker uvicorn:** hạ tầng đã sẵn sàng (phiên + change-feed đều ở DB),
  nhưng cần đổi `uvicorn.run("main:app", workers=N)` và cân nhắc tính khả thi khi đóng
  gói PyInstaller (đa tiến trình từ 1 .exe). Rate-limit đăng nhập & `_SERVER_WRITES`
  vẫn ở RAM (best-effort) — đủ dùng, có thể đẩy xuống DB sau nếu thực sự chạy nhiều worker.
- **Test API mức HTTP** (TestClient) cho luồng đăng nhập/phân quyền — cần thêm `httpx`.

---

# Đợt 3 — Sửa theo phản hồi vận hành

### F1. Khởi động KHÔNG còn vào thẳng dashboard — bắt buộc đăng nhập lại
- Nguyên nhân: ở Đợt 1 đã đổi "xoá phiên khi khởi động" → "giữ phiên qua restart".
  Phiên admin cũ trong SQLite + cookie `qr_token` cũ trong trình duyệt còn hiệu lực
  → mở lên là `/login` redirect 302 vào thẳng `/dashboard`.
- Sửa: khôi phục `session_clear_all()` lúc khởi động → mỗi lần chạy là một phiên làm
  việc mới, cookie cũ thành vô hiệu, **buộc đăng nhập lại**. (Bảng `sessions` vẫn dùng
  chung được giữa các worker trong cùng một lần chạy.)
- *File:* `main.py` (entrypoint).

### F2. Hết "poll khi rảnh" — SSE reconnect không còn tải lại toàn bộ
- Nguyên nhân: mỗi lần `EventSource` kết nối lại (qua tunnel hay bị rớt), `onopen` gọi
  `loadDataSilent()` → tải lại toàn bộ `/api/dashboard-data` dù KHÔNG có gì thay đổi.
- Sửa client (`dashboard.html`):
  - Reconnect chỉ gọi `_safetyCheck()` → `/api/poll` nhẹ, **chỉ** tải lại khi thực sự
    có thay đổi trong lúc rớt.
  - Bắt `seq` từ sự kiện `connected` để biết "đã tới đâu" → khi rảnh, reconnect trả
    `changed=false` → **không tải lại gì**.
- Sửa server (`main.py` `/api/events`): bọc `try/except` quanh đọc change-feed → lỗi
  DB tạm thời không làm rớt SSE.
- *File:* `main.py`, `templates/dashboard.html`.

### F3. (Khắc phục triệt để) Hết "bão reconnect" SSE — dashboard ĐỨNG YÊN khi rảnh
- Triệu chứng (log): `GET /api/events` lặp liên tục (mỗi lần một cổng) + kéo theo
  `/api/dashboard-data` và `/api/poll?since_version=0` dồn dập, dù localhost và không
  thao tác gì.
- Nguyên nhân: hàm `request.is_disconnected()` thêm ở F2 — trong uvicorn nó dễ báo "đã
  ngắt" sai NGAY sau khi mở → generator SSE thoát → đóng kết nối → trình duyệt nối lại
  → lặp vô tận; mỗi lần nối lại lại reload + poll.
- Sửa:
  - **Server:** BỎ `request.is_disconnected()`; giữ vòng lặp SSE chạy ổn định (khi
    client rời đi, lần `yield` kế tiếp nhận `GeneratorExit` tự dọn). `retry` 5s → 15s.
  - **Client (`dashboard.html`):** bỏ gọi `/api/poll` khi reconnect; dùng `seq` trong
    sự kiện `connected` để so với mốc đang có — CHỈ tải lại đúng 1 lần nếu server thực
    sự có thay đổi bị lỡ; rảnh (seq không đổi) → **không tải lại, không poll**.
- Kết quả: rảnh = **một kết nối SSE duy nhất, không phát sinh request nào** (chỉ có nhịp
  keepalive trên chính luồng đang mở). Dashboard chỉ cập nhật khi: quét QR (server đẩy
  sự kiện), upload, hoặc bạn thao tác (lọc/làm mới/sửa). Đúng yêu cầu "đứng yên, giảm spam".
- *File:* `main.py`, `templates/dashboard.html`.

---

# Đợt 4 — Bổ sung 4 quyền còn thiếu trong "Quản lý tài khoản"

Thêm 4 quyền mới (trước đây các hành động này không có ô tick riêng):

| Quyền (key) | Nhãn | Trước đây | Nay |
|-------------|------|-----------|-----|
| `scan`    | Cập nhật Nhập/Xuất (quét QR) | MỌI user đăng nhập đều đổi được tồn kho | Phải có quyền `scan` → **tạo được tài khoản CHỈ XEM** |
| `confirm` | Xác nhận bàn giao | MỌI user xác nhận được | Phải có quyền `confirm` |
| `qrprint` | Xuất / Tạo lại QR PDF | Chỉ admin | Admin hoặc user có quyền `qrprint` |
| `sync`    | Đồng bộ DB ↔ Excel | Chỉ admin | Admin hoặc user có quyền `sync` |

- Enforcement (server): `/update-status` & `/api/update-status` cần `scan`;
  `/api/handover/{no}/confirm` cần `confirm`; `/qr-print` & `/api/qr-print/regenerate`
  cần `qrprint`; `/api/sync` & `/api/sync/db-to-excel` cần `sync`. Admin luôn qua.
- UI: ô tick & "chip" quyền tự render từ `/api/auth/perms` (đã thêm nhãn) → **không phải
  sửa giao diện thủ công**. Nút "Đồng bộ DB" và "Xuất QR PDF" trên thanh công cụ đổi từ
  "chỉ admin" sang hiện theo quyền (`data-perm="sync"`/`"qrprint"`).
- **Tương thích ngược (quan trọng):** tài khoản user ĐANG CÓ được **tự cấp sẵn `scan` +
  `confirm`** một lần khi khởi động (`_migrate_account_perms`, cờ `_perms_v2`) — vì xưa
  nay họ vốn làm được 2 việc này, không để gián đoạn. `qrprint`/`sync` (trước chỉ admin)
  KHÔNG tự cấp; admin tự tick khi muốn trao.
- Đã kiểm thử logic độc lập: 5/5 PASS (ALL_PERMS, lọc quyền, migration idempotent,
  tạo tài khoản chỉ-xem).
- *File:* `main.py`, `templates/dashboard.html`.

---

# Đợt 5 — Gỡ chức năng "Xuất QR PDF" (regenerate & download)

Theo yêu cầu, loại bỏ hoàn toàn chức năng tạo lại tem QR + tải ZIP:
- **Server (`main.py`):** xoá 2 route `GET /qr-print` (download) và
  `POST /api/qr-print/regenerate` (regenerate); bỏ `import generate_qr_cards,
  generate_qr_print`.
- **Quyền:** bỏ luôn quyền `qrprint` (chỉ phục vụ chức năng vừa xoá) khỏi `ALL_PERMS`
  và danh sách `/api/auth/perms` → ô tick trong "Quản lý tài khoản" còn **8 quyền**.
- **UI:** gỡ nút "📄 Xuất QR PDF" + hàm `exportQRPdf()` trên dashboard; gỡ link
  "📥 Xuất QR Excel" (trỏ `/qr-print`) trong trang Dự án.
- **KHÔNG ảnh hưởng:** việc quét QR vận hành (URL `/track?id=...`) và module in tem QR
  client-side (`window.print()`) vẫn nguyên vẹn. File `qr_print.py` còn lại nhưng không
  được nạp (đã bỏ import).
- *File:* `main.py`, `templates/dashboard.html`, `templates/projects.html`.

> Ghi chú vận hành: bạn đang chạy trực tiếp (`run.bat` / `python main.py`), nên chỉ cần
> **khởi động lại server** là thay đổi có hiệu lực — không cần build lại `.exe`.

---

# Đợt 6 — Thêm chức năng đổi / đặt lại mật khẩu

Modal "Quản lý tài khoản" trước đây không có chỗ đổi mật khẩu — đã bổ sung 2 đường:
- **Admin đặt lại mật khẩu cho bất kỳ tài khoản nào** (kể cả của mình): mỗi hàng tài
  khoản có nút **🔑 Đổi MK** → nhập mật khẩu mới (≥6 ký tự), không cần mật khẩu cũ.
  - Endpoint mới: `POST /api/auth/accounts/{username}/password` (admin only) →
    băm PBKDF2, đặt `must_change_password=False`, ghi audit `reset_password`.
  - **Bảo mật:** đặt lại xong sẽ **huỷ mọi phiên cũ của tài khoản đó** (buộc đăng nhập
    lại bằng mật khẩu mới); riêng khi admin đổi mật khẩu CHÍNH MÌNH thì giữ phiên hiện
    tại (không tự đăng xuất).
- **Mọi người tự đổi mật khẩu của mình:** thêm nút **🔑 Đổi MK** trên thanh công cụ
  (hiện cho cả user thường) → nhập mật khẩu hiện tại + mật khẩu mới, gọi
  `POST /api/auth/change-password` (đã có sẵn).
- Đã kiểm thử logic độc lập: 3/3 PASS (hash mới verify đúng & mật khẩu cũ vô hiệu;
  huỷ đúng phiên của user bị reset; admin reset chính mình không bị đăng xuất).
- *File:* `main.py`, `templates/dashboard.html`.

## Lưu ý vận hành
- Tài khoản hiện tại trong `auth.json` (admin đã đổi mật khẩu) **không bị ảnh hưởng**.
- Phiên đang đăng nhập sẽ **không bị đăng xuất** khi restart nữa (trừ khi hết hạn 7 ngày).
- Khi chạy qua tunnel, cookie sẽ tự gắn `Secure` — đây là hành vi mong muốn.
