# Quy chuẩn làm việc — Dự án Đào tạo Agribank 2026

## 1. Chủ động làm rõ nghiệp vụ (Bắt buộc)
- Khi nhận yêu cầu mới (đặc biệt về công thức KPI, quy tắc tính toán, cấu trúc dữ liệu, cột mới, biểu đồ hoặc giao diện), nếu có bất kỳ điểm nào chưa rõ hoặc có nhiều phương án hiểu/triển khai khác nhau, **tự động đặt câu hỏi làm rõ ngay** (ưu tiên dùng `ask_question` trắc nghiệm ngắn gọn, có gợi ý phương án tối ưu) **trước khi sửa code hay xuất file**.
- Không tự suy đoán ngầm các quy tắc nghiệp vụ quan trọng; không cần chờ người dùng nhắc "nếu cần làm rõ thì hỏi lại".

## 2. Nguyên tắc kỹ thuật cố định
- **Công thức tỷ lệ tham dự học viên (Phương án B):** `Thực tế / Kế hoạch` (trừ khi có yêu cầu bổ sung chỉ tiêu mới được xác nhận rõ ràng).
- **Quy chuẩn tính tham dự theo Chương trình đào tạo (theo từng Đơn vị):**
  - Điều kiện tính **Đã tham dự Chương trình:** Đơn vị có ít nhất `1` học viên thực tế (`Tổng TT > 0`) trong bất kỳ lớp nào thuộc chương trình đó.
  - **Tách riêng Ngoài kế hoạch (`Ngoài KH`):** Tỷ lệ tham dự theo Chương trình chỉ tính trên tập các chương trình có kế hoạch (`KH > 0`): `Tỷ lệ CT (%) = Số CT đã tham dự (KH > 0 & TT > 0) / Số CT có kế hoạch (KH > 0)`. Các chương trình có `KH = 0` nhưng `TT > 0` được tách riêng thành chỉ số `Ngoài KH`.
  - **Trạng thái Đơn vị × Chương trình:** `Đạt ≥ 100%` (`KH > 0 & TT >= KH`), `Tham dự thiếu` (`KH > 0 & 0 < TT < KH`), `Chưa tham dự` (`KH > 0 & TT = 0`), `Ngoài KH` (`KH = 0 & TT > 0`).
- **Bảo toàn dữ liệu nguồn:** Không ghi đè làm hỏng file gốc `Mẫu 19 2026.xlsx` và `Data so luong hv.xlsx`; kết quả xuất ra thư mục `output/` hoặc `KHDT/`.
- **Góc nhìn Đơn vị (Tab 2):** Chỉ hiển thị Chỉ tiêu Kế hoạch (`KH_Truc_Tiep`, `KH_Truc_Tuyen`, `Tong_KH`), không trộn số liệu Triệu tập hoặc Thực tế vào bảng tra cứu kế hoạch của đơn vị.

## 3. Quy tắc Git & GitHub (Bắt buộc)
- **Repository đích:** `https://github.com/hatrung99999/KeHoachLopHoc.git`
- **Không tự động push:** Chỉ khi có **lệnh đẩy lên GitHub trực tiếp từ người dùng** mới được quyền chạy `git push`; tuyệt đối không tự động đẩy lên GitHub sau khi sửa code hoặc build file.
