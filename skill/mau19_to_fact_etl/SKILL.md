---
name: mau19_to_fact_etl
description: Bóc tách từng lớp thành phần từ file Mẫu 19 (2026), đối chiếu Ma_Lop với 03_KE_HOACH_LOP, chuẩn hóa Ma_DV qua từ điển quy chuẩn tự học (01_DM_DON_VI + quychuan_don_vi.csv) và đổ dữ liệu vào 04_NHAP_LIEU_THUC_TE.
---

# Quy trình ETL Tổng hợp Dữ liệu Mẫu 19 -> 04_NHAP_LIEU_THUC_TE

## 1. Nguyên tắc vận hành & Kiểm soát chất lượng
- **Tuyệt đối không sửa file nguồn:** Chỉ đọc dữ liệu từ `Mẫu 19`.
- **Bảo toàn công thức đích:** Chỉ ghi dữ liệu vào vùng `A:I` của sheet `04_NHAP_LIEU_THUC_TE`. Không ghi đè giá trị cứng vào các cột `J:M` (cột Vắng & Cảnh báo đối soát).
- **Cơ chế Quy chuẩn tự học (Human-in-the-loop):**
  1. Hệ thống đồng bộ danh mục gốc từ sheet `01_DM_DON_VI` vào file `skills/mau19_to_fact_etl/references/quychuan_don_vi.csv`.
  2. Khi chạy ETL, nếu phát hiện `Ten_Don_Vi` hoặc `Ma_Lop` chưa khớp với quy chuẩn, script **tạm dừng ghi file chính thức** và xuất ra danh sách cần xác nhận (`unmapped_units.csv`).
  3. Agent hiển thị danh sách này để người dùng xác nhận `Ma_DV` / `Ma_Lop` tương ứng.
  4. Ngay sau khi người dùng xác nhận, chạy lệnh `--add-alias` để lưu quy ước mới vào `quychuan_don_vi.csv` và chạy lại ETL tự động.

## 2. Quy tắc Bóc tách & Ánh xạ Nghiệp vụ

### 2.1. Nhận diện Sheet & Lớp thành phần
- **Bỏ qua** các sheet: `MENU`, `Ctr.KDVTT`, `Tổng hợp*`, `Kiểm tra số liệu*`, `00_*`, `01_*`, `02_*`, `03_*`, `04_*`.
- **Bóc tách từng lớp thành phần (Dòng 3 & Dòng 4):**
  - Quét từng block 4 cột từ cột `C` trở đi. Bỏ qua block có tiêu đề bắt đầu bằng `"Tổng số"`.
  - Xác định loại hình qua từ khóa ở dòng 3:
    - Chứa `"trực tiếp"` -> nhóm `Truc_Tiep`.
    - Chứa `"trực tuyến"` -> nhóm `Truc_Tuyen`.
  - **Cột dữ liệu lấy vào:**
    - `KH_Truc_Tiep` / `KH_Truc_Tuyen`: Cột 1 của block (`Số lượng HV theo kế hoạch`).
    - `TT_Truc_Tiep` / `TT_Truc_Tuyen`: Cột 3 của block (`Số lượng HV thực tế`).
  - **Khớp `Ma_Lop` với `03_KE_HOACH_LOP`:**
    - Tách tên gốc của lớp (loại bỏ hậu tố `"trực tiếp"` / `"trực tuyến"`).
    - Đối chiếu với cột `Ma_Lop` tại sheet `03_KE_HOACH_LOP` (khớp chính xác hoặc khớp theo tiền tố/mã lớp).
    - Xác định `Hinh_Thuc_Lop`: `"Kết hợp"` (nếu có cả 2 block), `"Trực tiếp"` (chỉ có trực tiếp), hoặc `"Trực tuyến"` (chỉ có trực tuyến).

### 2.2. Điều kiện lọc dòng Đơn vị
- Loại bỏ dòng `Tổng số`, dòng tiêu đề nhóm La Mã (`I.`, `II.`, `III.`...), và dòng trống.
- **Điều kiện giữ lại dòng:** Đơn vị được đưa vào bảng đích khi và chỉ khi có **ít nhất 1 chỉ số `> 0`** trong 6 cột của lớp đó (`KH_Truc_Tiep`, `TrieuTap_Truc_Tiep`, `TT_Truc_Tiep`, `KH_Truc_Tuyen`, `TrieuTap_Truc_Tuyen`, `TT_Truc_Tuyen`).

## 3. Các lệnh thực thi cho Antigravity

### Bước 1: Chạy kiểm tra thử (Dry-run) & kiểm tra từ điển quy chuẩn
```bash
python skills/mau19_to_fact_etl/scripts/etl_mau19.py \
  --source "Mau_19_2026.xlsx" \
  --target "Template_Dashboard_2026.xlsx" \
  --dry-run
```

### Bước 2: Cập nhật quy chuẩn khi người dùng xác nhận tên viết tắt/gõ lệch
```bash
python skills/mau19_to_fact_etl/scripts/etl_mau19.py \
  --target "Template_Dashboard_2026.xlsx" \
  --add-alias "dụng=TSC-TD" "Có (ALCO)=TSC-ALCO"
```

### Bước 3: Đổ dữ liệu chính thức vào `04_NHAP_LIEU_THUC_TE`
```bash
python skills/mau19_to_fact_etl/scripts/etl_mau19.py \
  --source "Mau_19_2026.xlsx" \
  --target "Template_Dashboard_2026.xlsx" \
  --output "Dashboard_2026_Hoan_Thien.xlsx"
```
