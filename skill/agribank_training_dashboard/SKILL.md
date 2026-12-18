---
name: agribank_training_dashboard
description: Đọc dữ liệu từ Data 2026.xlsx (4 sheet Star Schema) hoặc Google Sheets realtime để xuất bản Dashboard web tương tác (index.html + data.json) phục vụ 2 góc nhìn: (1) Quản lý TĐTCB thống kê số lượng & tỷ lệ tham gia theo Chương trình/Lớp/Đơn vị; (2) Cổng tra cứu Kế hoạch đào tạo theo Tháng dành cho từng Đơn vị.
---

# Quy trình Xây dựng Dashboard Đào tạo Agribank 2026

## 1. Kiến trúc triển khai 2 giai đoạn (Local JSON -> Google Sheets Realtime)
- **Giai đoạn 1 (Test & Vận hành định kỳ):** Script Python đọc `Data 2026.xlsx` và xuất ra 2 file tách biệt trong thư mục `dist/` (hoặc thư mục gốc web):
  - `data.json`: Chứa toàn bộ dữ liệu đã làm sạch và chuẩn hóa khóa ngoại.
  - `index.html`: Giao diện Dashboard độc lập (tự động fetch `data.json`, kèm nút nạp thủ công `data.json` / `Data 2026.xlsx` nếu mở bằng giao thức `file://` bị trình duyệt chặn CORS).
- **Giai đoạn 2 (Realtime Google Sheets):** `index.html` tích hợp sẵn cấu hình `GOOGLE_SHEETS_CONFIG` (nhập Google Sheet ID hoặc Apps Script Web App URL / GViz JSON endpoint cho 4 tab `01_DM_DON_VI`, `02_DIM_CHUONG_TRINH`, `03_KE_HOACH_LOP`, `04_NHAP_LIEU_THUC_TE`). Khi cấu hình URL, Dashboard tự động chuyển sang đọc dữ liệu realtime từ Google Sheets mà không cần sửa giao diện.

## 2. Quy tắc xử lý mô hình dữ liệu (`Data 2026.xlsx`)
1. **Header tại Dòng 2:** Toàn bộ 4 sheet đều đọc header từ dòng 2 (`header=1` trong pandas).
2. **Ép kiểu chuỗi (`str`) cho Mã Đơn Vị:** `Ma_Don_Vi` (`01_DM_DON_VI`) và `Ma_DV` (`04_NHAP_LIEU_THUC_TE`) chứa đồng thời mã chữ (`UBNS`, `HĐTV`) và mã số (`1010`, `1040`). Bắt buộc ép kiểu `str`, chuẩn hóa Unicode NFC và loại bỏ khoảng trắng thừa để không mất liên kết 166 chi nhánh mã số.
3. **Giải quyết quan hệ Nhiều-Nhiều ở `03_KE_HOACH_LOP`:**
   - Các lớp `Kết hợp` (55 lớp) xuất hiện 2 dòng trong `03_KE_HOACH_LOP` (1 dòng `Trực tiếp` ghi địa điểm, 1 dòng `Trực tuyến` ghi nền tảng Polycom/Zoom).
   - Phải gom nhóm (aggregate) `03_KE_HOACH_LOP` theo `Ma_Lop` duy nhất trước khi ghép với `04_NHAP_LIEU_THUC_TE` (gộp chuỗi `Dia_Diem_Nen_Tang` dạng `"Hà Nội - Số 2 Láng Hạ | Polycom"`), tuyệt đối không JOIN 1-nhiều trực tiếp gây nhân đôi số lượng học viên.
4. **Quy tắc tính Tỷ lệ tham gia (Phương án B):**
   - Công thức chuẩn toàn hệ thống: `Ty_Le_Tham_Gia (%) = (Tong_Thuc_Te / Tong_Ke_Hoach) * 100` (tách bạch thêm tỷ lệ Trực tiếp = `TT_Truc_Tiep / KH_Truc_Tiep` và Trực tuyến = `TT_Truc_Tuyen / KH_Truc_Tuyen`).
5. **Quy tắc Đối tượng học viên (`Doi_Tuong` Fallback):**
   - Ưu tiên lấy giá trị từ cột `Doi_Tuong` của `02_DIM_CHUONG_TRINH`.
   - Nếu `Doi_Tuong` trống (null/rỗng), tự động lấy giá trị từ cột `Mo_Ta_Lop_Hoc` để hiển thị tạm thời. Ngay khi người dùng điền dữ liệu vào `Doi_Tuong`, hệ thống tự động ưu tiên hiển thị `Doi_Tuong`.
6. **Quy tắc hiển thị Góc nhìn Đơn vị tra cứu kế hoạch:**
   - Khi đơn vị chọn **Đơn vị** và **Tháng (`1..12`)**, bảng kế hoạch học tập **chỉ hiển thị Chỉ tiêu Kế hoạch** (`KH_Truc_Tiep`, `KH_Truc_Tuyen`, `Tong_KH`) của đơn vị theo từng lớp, tuyệt đối không lẫn số liệu Triệu tập hay Thực tế vào bảng tra cứu kế hoạch này.

## 3. Lệnh thực thi
```bash
python skill/agribank_training_dashboard/scripts/build_dashboard.py --source "output/Data 2026.xlsx" --out-dir "KHDT"
```
