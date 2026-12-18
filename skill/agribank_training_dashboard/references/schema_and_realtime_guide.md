# Sơ đồ cấu trúc data.json & Cấu hình Google Sheets Realtime

## 1. Cấu trúc `data.json`
- `meta`: `{ generated_at, source_file, kpi_formula: "TT / KH", total_units, total_programs, total_classes }`
- `units`: Danh sách 220 đơn vị từ `01_DM_DON_VI` (`ma_dv`, `ky_hieu`, `ten_dv`, `khu_vuc_khoi`, `trang_thai`)
- `programs`: Danh sách 105 chương trình từ `02_DIM_CHUONG_TRINH` (`ma_ct`, `ten_ct`, `doi_tuong_hien_thi`, `nguon_doi_tuong`, `tong_so_lop_kh`, `trang_thai`)
- `classes`: Danh sách lớp từ `03_KE_HOACH_LOP` đã gom nhóm theo `ma_lop` duy nhất (`ma_lop`, `ma_ct`, `hinh_thuc`, `ngay_bat_dau`, `ngay_ket_thuc`, `thang`, `quy`, `dia_diem_nen_tang`, `cbql`)
- `records`: Dữ liệu phân bổ & thực tế từ `04_NHAP_LIEU_THUC_TE` (`id`, `ma_lop`, `hinh_thuc_lop`, `ma_dv`, `kh_tt`, `kh_on`, `tt_tt`, `tt_on`, `vang_tt`, `vang_on`, `canh_bao`)

## 2. Chuyển sang Google Sheets Realtime
Mở file `index.html`, tìm hằng số `GOOGLE_SHEETS_CONFIG` ở đầu thẻ `<script>` và điền:
- `enabled: true`
- `sheetId: "<ID_CUA_GOOGLE_SHEET>"` (Google Sheet chia sẻ chế độ xem hoặc qua Apps Script Web App URL)
Hệ thống sẽ tự động đọc trực tiếp 4 tab (`01_DM_DON_VI`, `02_DIM_CHUONG_TRINH`, `03_KE_HOACH_LOP`, `04_NHAP_LIEU_THUC_TE`) theo đúng cùng một bộ quy tắc xử lý.
