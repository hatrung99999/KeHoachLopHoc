"""
Sinh file Excel mẫu `05_TAI_KHOAN` cho toàn bộ các đơn vị + tài khoản ADMIN
từ `01_DM_DON_VI` của `output/Data 2026.xlsx`.
File xuất ra nằm trong `output/` (được .gitignore loại trừ khỏi GitHub).
"""

import argparse
import os
import secrets
import unicodedata
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd

# Bảng ký tự dễ đọc (loại 0/O, 1/I/l để tránh gõ nhầm khi cấp phát cho đơn vị)
PASS_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789@#$"


def norm_str(val):
    if pd.isna(val):
        return ""
    return unicodedata.normalize("NFC", str(val)).strip()


def gen_password(length=10):
    return "".join(secrets.choice(PASS_ALPHABET) for _ in range(length))


def generate_accounts_excel(source_path: str, out_path: str):
    if not os.path.exists(source_path):
        raise FileNotFoundError(f"Không tìm thấy file nguồn: {source_path}")

    df_dv = pd.read_excel(source_path, sheet_name="01_DM_DON_VI", header=1, dtype={"Ma_Don_Vi": str})
    rows = [
        {
            "Username": "ADMIN",
            "Password": gen_password(12),
            "Role": "ADMIN",
            "Ma_DV": "ALL",
            "Ten_Hien_Thi": "Trường ĐTCB (Quản trị toàn hệ thống)",
            "Trang_Thai": "Hoạt động",
        }
    ]

    seen_users = {"ADMIN"}
    for _, r in df_dv.iterrows():
        ma_dv = norm_str(r.get("Ma_Don_Vi"))
        if not ma_dv:
            continue
        uname = ma_dv.upper()
        if uname in seen_users:
            continue
        seen_users.add(uname)
        ten_dv = norm_str(r.get("Ten_Don_Vi")) or ma_dv
        rows.append(
            {
                "Username": uname,
                "Password": gen_password(10),
                "Role": "UNIT",
                "Ma_DV": ma_dv,
                "Ten_Hien_Thi": ten_dv,
                "Trang_Thai": "Hoạt động",
            }
        )

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "05_TAI_KHOAN"

    # Dòng 1: Tiêu đề bảng (Header chính ở dòng 2 chuẩn Star Schema)
    ws.merge_cells("A1:F1")
    ws["A1"] = "DANH SÁCH TÀI KHOẢN ĐĂNG NHẬP DASHBOARD ĐÀO TẠO AGRIBANK 2026 (BẢO MẬT NỘI BỘ)"
    ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="AE1C3F")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26

    headers = ["Username", "Password", "Role", "Ma_DV", "Ten_Hien_Thi", "Trang_Thai"]
    header_fill = PatternFill(start_color="AE1C3F", end_color="AE1C3F", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[2].height = 24
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=2, column=col_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = cell_border

    admin_fill = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
    for row_offset, item in enumerate(rows, start=3):
        for col_idx, key in enumerate(headers, start=1):
            c = ws.cell(row=row_offset, column=col_idx, value=item[key])
            c.font = Font(name="Calibri", size=10, bold=(row_offset == 3))
            c.border = cell_border
            c.number_format = "@"
            if row_offset == 3:
                c.fill = admin_fill

    col_widths = {"A": 16, "B": 16, "C": 10, "D": 16, "E": 48, "F": 14}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A3"

    wb.save(out_path)
    print(f"[THÀNH CÔNG] Đã tạo file tài khoản mẫu: {out_path} ({len(rows)} tài khoản: 1 ADMIN + {len(rows) - 1} Đơn vị)")


def main():
    parser = argparse.ArgumentParser(description="Sinh bảng tài khoản 05_TAI_KHOAN cho Dashboard Agribank 2026")
    parser.add_argument("--source", default="output/Data 2026.xlsx", help="Đường dẫn file Data 2026.xlsx")
    parser.add_argument("--out", default="output/05_TAI_KHOAN_MAU.xlsx", help="Đường dẫn file Excel tài khoản mẫu")
    args = parser.parse_args()
    generate_accounts_excel(args.source, args.out)


if __name__ == "__main__":
    main()
