# Nhật ký sửa lỗi & nâng cấp — QR ERP v2.1

Đã sửa toàn bộ lỗi/điểm nghẽn trong báo cáo rà soát và bổ sung **phân quyền admin/user**.
Tất cả thay đổi đã qua kiểm thử tự động (15 test logic + 17 test HTTP, đều PASS).

## 1. Lỗi dữ liệu ngày (B1, B2)
- Khi quét QR, `update_item_status_db` nay cập nhật cả `ref_date` → item vừa quét xuất hiện đúng trong bộ lọc theo ngày và biểu đồ theo tháng.
- `ref_date` được chuẩn hoá về `YYYY-MM-DD`. Bộ lọc dùng `substr(ref_date,1,10)` nên `date_to` không còn loại nhầm ngày cuối.
- UPSERT khi đồng bộ Excel không còn xoá `ref_date` do quét QR sinh ra.

## 2. Hiệu năng (A1, A3)
- Các route nặng (`dashboard-data`, `track`, `sync`, `db-to-excel`, `qr regenerate`, `projects`, `download`…) đổi từ `async def` → `def` để FastAPI chạy trong threadpool, **không còn đóng băng SSE/realtime** khi xử lý Excel/PDF.
- `/track` tra cứu trực tiếp trong SQLite theo `qr_id` (không đọc toàn bộ Excel mỗi lần quét).
- SQLite thêm `busy_timeout=30000` → giảm lỗi "database is locked" khi ghi đồng thời.

## 3. KPI & QR (B3, B4)
- Số lượng (`Q'TY`) cộng theo số thực, **không cắt cụt phần thập phân** nữa.
- Tạo lại QR: dọn output cũ + ZIP chỉ chứa file vừa tạo (không lẫn PNG của dự án/lần khác).

## 4. Bảo mật (C1, C2, C3, C4, B6)
- **Mật khẩu**: chuyển sang PBKDF2-HMAC-SHA256 có salt (200.000 vòng). Tài khoản cũ (sha256) vẫn đăng nhập được và **tự nâng cấp** sang PBKDF2 ngay lần đăng nhập kế tiếp.
- Tài khoản `admin/admin123` mặc định bị gắn cờ `must_change_password` — **hãy đổi mật khẩu ngay** (API `POST /api/auth/change-password`).
- **Phiên đăng nhập** lưu trong SQLite (bảng `sessions`) → không mất khi restart, tự dọn phiên hết hạn.
- `/update-status` và `/api/update-status` (quét QR) **bắt buộc đăng nhập**.
- Logout xoá cả token theo header lẫn cookie.
- Upload đọc theo từng khối, chặn ngay khi vượt 50 MB (không nạp vô hạn vào RAM).
- Endpoint debug `/api/columns/{project}` nay yêu cầu quyền admin.
- Gỡ "cửa hậu" bỏ qua đăng nhập (guest token khi auth trả 404) ở `login.html` và `dashboard.html`.

## 5. Phân quyền admin / user (MỚI)
- **admin**: toàn quyền — upload, xoá, đồng bộ, tạo lại QR, quản lý tài khoản, cập nhật trạng thái.
- **user**: chỉ xem dashboard, xuất CSV/QR PDF, và quét QR cập nhật trạng thái. Bị chặn upload/đồng bộ/quản lý tài khoản và trang `/projects`.
- Dashboard ẩn nút admin theo vai trò; hiện badge tên + vai trò người đăng nhập.
- **Trang quản lý tài khoản** (nút 👥 Tài khoản, chỉ admin): tạo / xoá / đổi vai trò người dùng.
- API mới: `POST /api/auth/accounts/{username}/role` (đổi vai trò), `POST /api/auth/change-password` (đổi mật khẩu).

## 6. Độ bền & dọn dẹp (D4, D5)
- Thêm `requirements.txt` để khoá phụ thuộc và tái lập môi trường.
- Gỡ import thừa trong `main.py`.

## Lưu ý vận hành
- Lần chạy đầu sau cập nhật: bảng `sessions` được tạo tự động (mọi người cần đăng nhập lại 1 lần).
- Đổi mật khẩu admin mặc định trước khi mở tunnel ra Internet.
