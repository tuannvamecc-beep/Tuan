# Original User Request

## Initial Request — 2026-06-21T11:55:12+07:00

Dự án cần chuẩn hóa lại quy trình hiển thị thông tin trên mã QR và logic xuất file Excel từ các module khác nhau trong hệ thống ERP. Mục tiêu là để thông tin nhất quán với thực tế và dễ dàng đối soát.

Working directory: e:\QR_ERP_v2.7
Integrity mode: demo

## Requirements

### R1. Cập nhật trạng thái hiển thị trên QR code
Thông tin trên QR Code phải được đồng bộ và phản ánh chính xác công đoạn mới nhất của cấu kiện (ví dụ: nếu cấu kiện đã chuyển sang Handover, QR phải hiển thị Handover thay vì Galvanized). Cần rà soát logic lấy dữ liệu QR để loại bỏ các thông tin dư thừa, đã cũ.

### R2. Chuẩn hóa form xuất Excel theo từng module
Khi người dùng thực hiện chức năng xuất file Excel ở một module bất kỳ, dữ liệu trong file Excel phải khớp với dữ liệu và tình trạng đang hiển thị trên dashboard của module đó (lấy làm căn cứ chuẩn hóa thông tin đầu vào).

### R3. Thay đổi cấu trúc cột Excel ở module sản xuất
Thay thế cột "remark" bằng cột "công đoạn" (stage) - có giá trị hiển thị tương ứng như "painting/Galvanized" đối với form Excel của module sản xuất.

## Acceptance Criteria

### Verification (Agent-as-judge)
Do hệ thống không có sẵn test tự động, một tác tử độc lập (independent agent) sẽ thực hiện đóng vai trò kiểm duyệt dựa trên các tiêu chí sau:
- [ ] Tác tử kiểm duyệt xác nhận logic sinh mã QR đã lấy đúng trạng thái mới nhất của cấu kiện (dựa trên luồng cập nhật dữ liệu) chứ không bị kẹt ở các trạng thái cũ như Galvanized.
- [ ] Tác tử kiểm duyệt xác nhận file code xử lý xuất Excel của các module có sử dụng chung logic map với dữ liệu hiển thị trên Dashboard.
- [ ] Tác tử kiểm duyệt xác nhận cột "remark" trong module sản xuất đã được đổi tên và thay bằng logic lấy dữ liệu "công đoạn" (stage).
