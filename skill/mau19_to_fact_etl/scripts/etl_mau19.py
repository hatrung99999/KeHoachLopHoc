import argparse
import os
import re
import sys
import unicodedata
from copy import copy
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

IGNORE_PREFIXES = (
    "MENU", "CTR.", "TỔNG HỢP", "KIỂM TRA", "MẪU ", "00_", "01_", "02_", "03_", "04_"
)

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
QUYCHUAN_PATH = os.path.join(BASE_DIR, "references", "quychuan_don_vi.csv")
QUYCHUAN_LOP_PATH = os.path.join(BASE_DIR, "references", "quychuan_lop.csv")
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")


def norm(text):
    if text is None:
        return ""
    s = unicodedata.normalize("NFC", str(text)).strip()
    s = re.sub(r"\s+", " ", s)
    return s


def norm_key(text):
    return norm(text).lower()


def to_int(val):
    if val is None or val == "":
        return 0
    try:
        return int(round(float(val)))
    except (ValueError, TypeError):
        return 0


def is_roman_numeral(val):
    s = norm(val).rstrip(".")
    return bool(re.match(r"^(I|II|III|IV|V|VI|VII|VIII|IX|X)$", s, re.IGNORECASE))


def sync_and_load_quychuan(target_wb):
    """
    Đồng bộ danh mục chuẩn từ sheet 01_DM_DON_VI vào file references/quychuan_don_vi.csv
    và nạp toàn bộ quy ước (gốc + biến thể đã học) vào bộ nhớ.
    """
    os.makedirs(os.path.dirname(QUYCHUAN_PATH), exist_ok=True)

    if "01_DM_DON_VI" not in target_wb.sheetnames:
        raise ValueError("Không tìm thấy sheet '01_DM_DON_VI' trong file đích.")

    ws = target_wb["01_DM_DON_VI"]
    master_units = {}  # ma_dv -> ten_chuan
    records = []

    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or not row[0]:
            continue
        ma_dv = norm(row[0])
        ky_hieu = norm(row[1]) if len(row) > 1 else ""
        ten_dv = norm(row[2]) if len(row) > 2 else ""
        if not ten_dv:
            ten_dv = ky_hieu
        if ma_dv and ten_dv:
            master_units[ma_dv] = ten_dv
            records.append({
                "Ten_Bien_The": ten_dv,
                "Ma_DV": ma_dv,
                "Ten_Chuan": ten_dv,
                "Nguon": "01_DM_DON_VI"
            })
            if ky_hieu and norm_key(ky_hieu) != norm_key(ten_dv):
                records.append({
                    "Ten_Bien_The": ky_hieu,
                    "Ma_DV": ma_dv,
                    "Ten_Chuan": ten_dv,
                    "Nguon": "01_DM_DON_VI"
                })

    # Đọc các biến thể đã lưu từ các lần xác nhận trước
    if os.path.exists(QUYCHUAN_PATH):
        old_df = pd.read_csv(QUYCHUAN_PATH, dtype=str).fillna("")
        for _, r in old_df.iterrows():
            nguon = norm(r["Nguon"])
            if nguon in ("USER_CONFIRMED", "USER_CONFIRMED_HIGHLIGHT"):
                ma_dv = norm(r["Ma_DV"])
                ten_chuan = master_units[ma_dv] if ma_dv in master_units else (norm(r["Ten_Chuan"]) or ma_dv)
                records.append({
                    "Ten_Bien_The": norm(r["Ten_Bien_The"]),
                    "Ma_DV": ma_dv,
                    "Ten_Chuan": ten_chuan,
                    "Nguon": nguon
                })

    df_qc = pd.DataFrame(records).drop_duplicates(subset=["Ten_Bien_The"], keep="last")
    df_qc.to_csv(QUYCHUAN_PATH, index=False, encoding="utf-8-sig")

    lookup = {}
    highlight_units = set()
    for _, r in df_qc.iterrows():
        lookup[norm_key(r["Ten_Bien_The"])] = (r["Ma_DV"], r["Ten_Chuan"])
        if r["Nguon"] == "USER_CONFIRMED_HIGHLIGHT":
            highlight_units.add(norm_key(r["Ma_DV"]))

    return lookup, master_units, highlight_units


def add_aliases(target_wb, alias_pairs):
    """Lưu quy ước mới do người dùng xác nhận vào quychuan_don_vi.csv."""
    _, master_units, _ = sync_and_load_quychuan(target_wb)
    ws = target_wb["01_DM_DON_VI"]
    alias_to_ma = {}
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or not row[0]:
            continue
        ma = norm(row[0])
        kh = norm(row[1]) if len(row) > 1 else ""
        ten = norm(row[2]) if len(row) > 2 else ""
        alias_to_ma[norm_key(ma)] = ma
        if kh:
            alias_to_ma.setdefault(norm_key(kh), ma)
        if ten:
            alias_to_ma.setdefault(norm_key(ten), ma)

    df_qc = pd.read_csv(QUYCHUAN_PATH, dtype=str).fillna("")

    new_rows = []
    for pair in alias_pairs:
        if "=" not in pair:
            print(f"[LỖI CÚ PHÁP] Bỏ qua '{pair}', cần định dạng 'Ten_Goc=Ma_DV'")
            continue
        raw_name, target_spec = [norm(x) for x in pair.split("=", 1)]
        nguon = "USER_CONFIRMED"
        if target_spec.endswith("|HIGHLIGHT"):
            nguon = "USER_CONFIRMED_HIGHLIGHT"
            target_spec = norm(target_spec[:-len("|HIGHLIGHT")])

        if "|" in target_spec:
            ma_dv, custom_ten = [norm(x) for x in target_spec.split("|", 1)]
        else:
            ma_dv = alias_to_ma.get(norm_key(target_spec), target_spec)
            custom_ten = ""

        ten_chuan = master_units[ma_dv] if ma_dv in master_units else (custom_ten or raw_name)
        if ma_dv not in master_units:
            print(f"[BỔ SUNG MỚI] '{raw_name}' -> Ma_DV='{ma_dv}', Ten_Chuan='{ten_chuan}' (chưa có trong 01_DM_DON_VI)")
        else:
            print(f"[ĐÃ LƯU QUY CHUẨN] '{raw_name}' -> {ma_dv} ({ten_chuan})")

        new_rows.append({
            "Ten_Bien_The": raw_name,
            "Ma_DV": ma_dv,
            "Ten_Chuan": ten_chuan,
            "Nguon": nguon
        })

    if new_rows:
        df_qc = pd.concat([df_qc, pd.DataFrame(new_rows)], ignore_index=True)
        df_qc = df_qc.drop_duplicates(subset=["Ten_Bien_The"], keep="last")
        df_qc.to_csv(QUYCHUAN_PATH, index=False, encoding="utf-8-sig")


def load_class_aliases():
    """Nạp bảng ánh xạ tên lớp viết lệch sang Ma_Lop chuẩn từ quychuan_lop.csv."""
    aliases = {}
    if os.path.exists(QUYCHUAN_LOP_PATH):
        df = pd.read_csv(QUYCHUAN_LOP_PATH, dtype=str).fillna("")
        for _, r in df.iterrows():
            raw = norm_key(r["Ten_Lop_Nguon"])
            ma = norm(r["Ma_Lop"])
            if raw and ma:
                aliases[raw] = ma
    return aliases


def add_class_aliases(planned_classes, alias_pairs):
    """Lưu quy ước mã lớp mới do người dùng xác nhận vào quychuan_lop.csv."""
    os.makedirs(os.path.dirname(QUYCHUAN_LOP_PATH), exist_ok=True)
    if os.path.exists(QUYCHUAN_LOP_PATH):
        df = pd.read_csv(QUYCHUAN_LOP_PATH, dtype=str).fillna("")
    else:
        df = pd.DataFrame(columns=["Ten_Lop_Nguon", "Ma_Lop", "Nguon"])

    new_rows = []
    for pair in alias_pairs:
        if "=" not in pair:
            print(f"[LỖI CÚ PHÁP] Bỏ qua '{pair}', cần định dạng 'Ten_Lop_Nguon=Ma_Lop'")
            continue
        raw_name, ma_lop = [norm(x) for x in pair.split("=", 1)]
        canonical = planned_classes.get(norm_key(ma_lop), ma_lop)
        if norm_key(ma_lop) not in planned_classes:
            print(f"[CẢNH BÁO] Ma_Lop '{ma_lop}' chưa thấy trong 03_KE_HOACH_LOP, vẫn lưu '{raw_name}' -> '{canonical}'.")
        else:
            print(f"[ĐÃ LƯU MÃ LỚP] '{raw_name}' -> {canonical}")
        new_rows.append({"Ten_Lop_Nguon": raw_name, "Ma_Lop": canonical, "Nguon": "USER_CONFIRMED"})

    if new_rows:
        df = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)
        df = df.drop_duplicates(subset=["Ten_Lop_Nguon"], keep="last")
        df.to_csv(QUYCHUAN_LOP_PATH, index=False, encoding="utf-8-sig")


def load_planned_classes(target_wb):
    """Nạp danh sách Ma_Lop và Hinh_Thuc_To_Chuc từ sheet 03_KE_HOACH_LOP."""
    if "03_KE_HOACH_LOP" not in target_wb.sheetnames:
        raise ValueError("Không tìm thấy sheet '03_KE_HOACH_LOP' trong file đích.")
    ws = target_wb["03_KE_HOACH_LOP"]
    planned_classes = {}  # norm_key -> Ma_Lop chuẩn
    class_modes = {}      # Ma_Lop chuẩn -> set(Hinh_Thuc_To_Chuc)
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or len(row) < 2 or not row[1]:
            continue
        ma_lop = norm(row[1])
        hinh_thuc = norm(row[2]) if len(row) > 2 else ""
        if ma_lop:
            planned_classes[norm_key(ma_lop)] = ma_lop
            if hinh_thuc:
                class_modes.setdefault(ma_lop, set()).add(hinh_thuc.lower())
    return planned_classes, class_modes


def _clean_match_key(text):
    s = norm_key(text)
    s = re.sub(r"[()]", "", s)
    s = re.sub(r"\.{2,}", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def match_ma_lop(raw_base_name, planned_classes, class_aliases=None):
    """Khớp tên lớp bóc tách từ Mẫu 19 với Ma_Lop trong 03_KE_HOACH_LOP (ưu tiên từ điển lớp & mã dài nhất)."""
    key = norm_key(raw_base_name)
    if class_aliases and key in class_aliases:
        mapped = class_aliases[key]
        return planned_classes.get(norm_key(mapped), mapped), True

    if key in planned_classes:
        return planned_classes[key], True

    clean_key = _clean_match_key(raw_base_name)
    # Ưu tiên so khớp mã lớp dài hơn trước (VD: QHTĐV/26-01-HP1 trước QHTĐV/26)
    sorted_items = sorted(planned_classes.items(), key=lambda kv: len(kv[0]), reverse=True)
    for p_key, p_val in sorted_items:
        clean_p = _clean_match_key(p_key)
        if p_key in key or clean_p in clean_key or (len(clean_key) >= 4 and clean_key in clean_p):
            return p_val, True

    return raw_base_name, False


def get_merged_value(ws, row_idx, col_idx):
    cell = ws.cell(row=row_idx, column=col_idx)
    if cell.value is not None:
        return cell.value
    for merged_range in ws.merged_cells.ranges:
        if (merged_range.min_row <= row_idx <= merged_range.max_row and
                merged_range.min_col <= col_idx <= merged_range.max_col):
            return ws.cell(row=merged_range.min_row, column=merged_range.min_col).value
    return None


def detect_header_rows(ws):
    """Tự động nhận diện dòng tên block lớp, dòng tiêu đề 'kế hoạch' và dòng bắt đầu dữ liệu."""
    for sub_row in (5, 4):
        for col in range(3, min(ws.max_column + 1, 20)):
            sub_val = norm_key(ws.cell(row=sub_row, column=col).value)
            if "kế hoạch" in sub_val:
                title_row = sub_row - 1
                data_start_row = sub_row + 1
                return title_row, sub_row, data_start_row
    return 4, 5, 6


def is_summary_block(block_title):
    tl = block_title.lower()
    if tl.startswith(("tổng số", "tống số")):
        return True
    if re.search(r"\b\d+\s*lớp\b", tl):
        return True
    return False


def block_has_data(ws, col, data_start_row):
    """Kiểm tra block có ít nhất 1 dòng đơn vị có số liệu > 0 (bỏ qua block mẫu/trống)."""
    for row_idx in range(data_start_row, ws.max_row + 1):
        tt_val = norm(ws.cell(row=row_idx, column=1).value)
        raw_unit = norm(ws.cell(row=row_idx, column=2).value)
        if not raw_unit or raw_unit.lower().startswith("tổng số") or is_roman_numeral(tt_val):
            continue
        if (to_int(ws.cell(row=row_idx, column=col).value)
                + to_int(ws.cell(row=row_idx, column=col + 1).value)
                + to_int(ws.cell(row=row_idx, column=col + 2).value)) > 0:
            return True
    return False


def parse_sheet_blocks(ws, planned_classes, class_modes, class_aliases=None):
    """Quét dòng tiêu đề lớp & dòng 'kế hoạch' để bóc tách từng lớp thành phần (bỏ qua cột Tổng số và block trống)."""
    max_col = ws.max_column
    classes = {}  # ma_lop -> {'offline': {...}, 'online': {...}, 'is_matched': bool}
    title_row, sub_row, data_start_row = detect_header_rows(ws)

    col = 3  # Cột C
    while col <= max_col:
        block_title = norm(get_merged_value(ws, title_row, col))
        sub_header = norm_key(ws.cell(row=sub_row, column=col).value)

        if not block_title or "kế hoạch" not in sub_header:
            col += 1
            continue

        if is_summary_block(block_title):
            col += 4
            continue

        if not block_has_data(ws, col, data_start_row):
            col += 4
            continue

        title_lower = block_title.lower()
        mode = None
        if "trực tiếp" in title_lower:
            mode = "offline"
            raw_base = re.sub(r"\s*trực tiếp\s*", " ", block_title, flags=re.IGNORECASE).strip()
        elif "trực tuyến" in title_lower:
            mode = "online"
            raw_base = re.sub(r"\s*trực tuyến\s*", " ", block_title, flags=re.IGNORECASE).strip()
        else:
            raw_base = block_title

        raw_base = re.sub(r"\.{2,}", " ", raw_base).strip(" .:-")
        raw_base = re.sub(r"\s+", " ", raw_base)
        ma_lop, is_matched = match_ma_lop(raw_base, planned_classes, class_aliases)

        if mode is None:
            modes_in_plan = class_modes.get(ma_lop, set()) if is_matched else set()
            if "trực tuyến" in modes_in_plan and "trực tiếp" not in modes_in_plan:
                mode = "online"
            else:
                mode = "offline"

        entry = classes.setdefault(ma_lop, {"is_matched": is_matched, "raw_name": raw_base})
        entry[mode] = {
            "kh_col": col,         # Cột 1: Số lượng HV theo kế hoạch
            "ttap_col": col + 1,   # Cột 2: Số lượng HV triệu tập
            "thucte_col": col + 2  # Cột 3: Số lượng HV thực tế
        }
        col += 4

    return classes, data_start_row


def extract_all(source_wb, unit_lookup, planned_classes, class_modes, class_aliases=None):
    records = []
    unmapped_units = {}    # raw_unit -> set(sheets)
    unmapped_classes = {}  # raw_class -> sheet
    recon_rows = []

    for sheet_name in source_wb.sheetnames:
        upper_name = norm(sheet_name).upper()
        if any(upper_name.startswith(p) for p in IGNORE_PREFIXES):
            continue

        ws = source_wb[sheet_name]
        classes, data_start_row = parse_sheet_blocks(ws, planned_classes, class_modes, class_aliases)
        if not classes:
            continue

        for ma_lop, info in classes.items():
            if not info["is_matched"]:
                unmapped_classes[info["raw_name"]] = sheet_name

        s_kh_off = s_ttap_off = s_tt_off = s_kh_on = s_ttap_on = s_tt_on = 0

        for row_idx in range(data_start_row, ws.max_row + 1):
            tt_val = norm(ws.cell(row=row_idx, column=1).value)
            raw_unit = norm(ws.cell(row=row_idx, column=2).value)

            if not raw_unit or raw_unit.lower().startswith("tổng số") or is_roman_numeral(tt_val):
                continue

            unit_info = unit_lookup.get(norm_key(raw_unit))
            if unit_info:
                ma_dv, ten_dv = unit_info
            else:
                ma_dv, ten_dv = "UNMAPPED", raw_unit

            for ma_lop, modes in classes.items():
                has_off = "offline" in modes
                has_on = "online" in modes

                if has_off and has_on:
                    hinh_thuc = "Kết hợp"
                elif has_off:
                    hinh_thuc = "Trực tiếp"
                else:
                    hinh_thuc = "Trực tuyến"

                kh_off = to_int(ws.cell(row=row_idx, column=modes["offline"]["kh_col"]).value) if has_off else 0
                ttap_off = to_int(ws.cell(row=row_idx, column=modes["offline"]["ttap_col"]).value) if has_off else 0
                tt_off = to_int(ws.cell(row=row_idx, column=modes["offline"]["thucte_col"]).value) if has_off else 0

                kh_on = to_int(ws.cell(row=row_idx, column=modes["online"]["kh_col"]).value) if has_on else 0
                ttap_on = to_int(ws.cell(row=row_idx, column=modes["online"]["ttap_col"]).value) if has_on else 0
                tt_on = to_int(ws.cell(row=row_idx, column=modes["online"]["thucte_col"]).value) if has_on else 0

                # Điều kiện 4: Chỉ lấy dòng đơn vị có ít nhất 1 chỉ số > 0 (kế hoạch, triệu tập hoặc thực tế)
                if (kh_off + ttap_off + tt_off + kh_on + ttap_on + tt_on) == 0:
                    continue

                if ma_dv == "UNMAPPED":
                    unmapped_units.setdefault(raw_unit, set()).add(sheet_name)

                s_kh_off += kh_off
                s_ttap_off += ttap_off
                s_tt_off += tt_off
                s_kh_on += kh_on
                s_ttap_on += ttap_on
                s_tt_on += tt_on

                records.append({
                    "Ma_Lop": ma_lop,
                    "Hinh_Thuc_Lop": hinh_thuc,
                    "Ma_DV": ma_dv,
                    "Ten_Don_Vi": ten_dv,
                    "KH_Truc_Tiep": kh_off,
                    "KH_Truc_Tuyen": kh_on,
                    "Trieu_Tap_Truc_Tiep": ttap_off,
                    "Trieu_Tap_Truc_Tuyen": ttap_on,
                    "TT_Truc_Tiep": tt_off,
                    "TT_Truc_Tuyen": tt_on,
                })

        recon_rows.append({
            "Sheet": sheet_name,
            "So_Lop": len(classes),
            "KH_Truc_Tiep": s_kh_off,
            "Trieu_Tap_Truc_Tiep": s_ttap_off,
            "TT_Truc_Tiep": s_tt_off,
            "KH_Truc_Tuyen": s_kh_on,
            "Trieu_Tap_Truc_Tuyen": s_ttap_on,
            "TT_Truc_Tuyen": s_tt_on,
        })

    return records, unmapped_units, unmapped_classes, pd.DataFrame(recon_rows)


def _copy_cell_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def write_to_target(target_wb, records, output_path, highlight_units=None):
    ws = target_wb["04_NHAP_LIEU_THUC_TE"]
    start_row = 3
    highlight_units = highlight_units or set()

    # Cập nhật header A2:O2 (chèn Trieu_Tap_Truc_Tiep, Trieu_Tap_Truc_Tuyen ngay sau KH_Truc_Tuyen)
    headers = [
        "ID", "Ma_Lop", "Hinh_Thuc_Lop", "Ma_DV", "Ten_Don_Vi",
        "KH_Truc_Tiep", "KH_Truc_Tuyen",
        "Trieu_Tap_Truc_Tiep", "Trieu_Tap_Truc_Tuyen",
        "TT_Truc_Tiep", "TT_Truc_Tuyen",
        "Vang_Truc_Tiep", "Vang_Truc_Tuyen", "Tong_Vang", "Canh_Bao_Doi_Soat"
    ]
    style_ref_h2 = ws.cell(row=2, column=7)
    old_widths = {c: ws.column_dimensions[get_column_letter(c)].width for c in range(1, 14)}
    for col_idx, h_text in enumerate(headers, start=1):
        c = ws.cell(row=2, column=col_idx, value=h_text)
        if col_idx >= 8:
            _copy_cell_style(style_ref_h2, c)
    ws.column_dimensions["H"].width = 20
    ws.column_dimensions["I"].width = 21
    for old_c, new_c in ((8, 10), (9, 11), (10, 12), (11, 13), (12, 14), (13, 15)):
        if old_widths.get(old_c):
            ws.column_dimensions[get_column_letter(new_c)].width = old_widths[old_c]

    # Bổ sung các Ma_DV mới (đã được người dùng xác nhận) vào 01_DM_DON_VI của file output
    ws_dv = target_wb["01_DM_DON_VI"]
    existing_dv = {norm(r[0]) for r in ws_dv.iter_rows(min_row=3, values_only=True) if r and r[0]}
    seen_new_dv = set()
    next_dv_row = ws_dv.max_row + 1
    for rec in records:
        ma_dv = rec["Ma_DV"]
        if ma_dv not in existing_dv and ma_dv not in seen_new_dv and ma_dv != "UNMAPPED":
            ws_dv.cell(row=next_dv_row, column=1, value=ma_dv)
            ws_dv.cell(row=next_dv_row, column=2, value=ma_dv)
            ws_dv.cell(row=next_dv_row, column=3, value=rec["Ten_Don_Vi"])
            seen_new_dv.add(ma_dv)
            next_dv_row += 1

    for idx, rec in enumerate(records, start=1):
        r = start_row + idx - 1
        ws.cell(row=r, column=1, value=idx)
        ws.cell(row=r, column=2, value=rec["Ma_Lop"])
        ws.cell(row=r, column=3, value=rec["Hinh_Thuc_Lop"])
        c_ma = ws.cell(row=r, column=4, value=rec["Ma_DV"])
        c_ten = ws.cell(row=r, column=5, value=rec["Ten_Don_Vi"])
        ws.cell(row=r, column=6, value=rec["KH_Truc_Tiep"])
        ws.cell(row=r, column=7, value=rec["KH_Truc_Tuyen"])
        ws.cell(row=r, column=8, value=rec["Trieu_Tap_Truc_Tiep"])
        ws.cell(row=r, column=9, value=rec["Trieu_Tap_Truc_Tuyen"])
        ws.cell(row=r, column=10, value=rec["TT_Truc_Tiep"])
        ws.cell(row=r, column=11, value=rec["TT_Truc_Tuyen"])

        if norm_key(rec["Ma_DV"]) in highlight_units or norm_key(rec["Ten_Don_Vi"]) in highlight_units:
            c_ma.fill = YELLOW_FILL
            c_ten.fill = YELLOW_FILL

        # Công thức Vắng (Kế hoạch - Thực tế) & Cảnh báo đối soát (kiểm tra cả KH, Triệu tập và Thực tế)
        ws.cell(row=r, column=12, value=f"=MAX(0,F{r}-J{r})")
        ws.cell(row=r, column=13, value=f"=MAX(0,G{r}-K{r})")
        ws.cell(row=r, column=14, value=f"=L{r}+M{r}")
        ws.cell(
            row=r,
            column=15,
            value=(
                f'=IF(AND(C{r}="Trực tiếp",G{r}+I{r}+K{r}>0),"LỖI: Lớp Trực tiếp không nhập Trực tuyến",'
                f'IF(AND(C{r}="Trực tuyến",F{r}+H{r}+J{r}>0),"LỖI: Lớp Trực tuyến không nhập Trực tiếp",'
                f'IF(N{r}>0,"Thiếu "&N{r}&" HV","Hợp lệ")))'
            ),
        )

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    target_wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="ETL Mẫu 19 2026 -> 04_NHAP_LIEU_THUC_TE")
    parser.add_argument("--source", help="Đường dẫn file Mẫu 19 (.xlsx)")
    parser.add_argument("--target", required=True, help="Đường dẫn file Template Dashboard (.xlsx)")
    parser.add_argument("--output", default="Dashboard_2026_Output.xlsx", help="File kết quả đầu ra")
    parser.add_argument("--add-alias", nargs="+", help="Thêm quy ước đơn vị dạng 'Ten_Goc=Ma_DV'")
    parser.add_argument("--add-class-alias", nargs="+", help="Thêm quy ước mã lớp dạng 'Ten_Lop_Nguon=Ma_Lop'")
    parser.add_argument("--dry-run", action="store_true", help="Chạy kiểm tra & đối soát, chưa ghi file")
    args = parser.parse_args()

    target_wb = openpyxl.load_workbook(args.target, data_only=False)
    planned_classes, class_modes = load_planned_classes(target_wb)

    if args.add_alias:
        add_aliases(target_wb, args.add_alias)
    if args.add_class_alias:
        add_class_aliases(planned_classes, args.add_class_alias)
    if (args.add_alias or args.add_class_alias) and not args.source:
        return

    if not args.source:
        parser.error("Cần truyền tham số --source khi chạy trích xuất dữ liệu.")

    unit_lookup, _, highlight_units = sync_and_load_quychuan(target_wb)
    class_aliases = load_class_aliases()
    source_wb = openpyxl.load_workbook(args.source, data_only=True)

    records, unmapped_units, unmapped_classes, recon_df = extract_all(
        source_wb, unit_lookup, planned_classes, class_modes, class_aliases
    )

    print("=== 1. BÁO CÁO ĐỐI SOÁT TỔNG HỢP THEO SHEET ===")
    print(recon_df.to_string(index=False))
    print(f"\n-> Tổng số bản ghi đơn vị-lớp đủ điều kiện (>0): {len(records)} dòng")

    has_blocker = False

    if unmapped_classes:
        has_blocker = True
        print("\n=== 2. CẢNH BÁO MÃ LỚP CHƯA KHỚP VỚI '03_KE_HOACH_LOP' ===")
        for raw_c, s_name in unmapped_classes.items():
            print(f"  - Lớp '{raw_c}' (tại sheet '{s_name}') chưa có trong 03_KE_HOACH_LOP")

    if unmapped_units:
        has_blocker = True
        print("\n=== 3. TÊN ĐƠN VỊ CHƯA CÓ TRONG QUY CHUẨN (CẦN XÁC NHẬN) ===")
        rows_export = []
        for u_name, sheets in sorted(unmapped_units.items()):
            s_list = ", ".join(sorted(sheets))
            print(f"  - '{u_name}' (xuất hiện tại: {s_list})")
            rows_export.append({"Ten_Don_Vi_Nguon": u_name, "Xuat_Hien_Tai_Sheet": s_list, "Ma_DV_Xac_Nhan": ""})
        pd.DataFrame(rows_export).to_csv("unmapped_units.csv", index=False, encoding="utf-8-sig")
        print("-> Đã xuất danh sách ra 'unmapped_units.csv'. Hãy xác nhận Ma_DV bằng lệnh --add-alias.")

    if has_blocker and not args.dry_run:
        print("\n[TẠM DỪNG GHI FILE] Vui lòng xác nhận các tên đơn vị/mã lớp chưa khớp trước khi xuất file chính thức.")
        sys.exit(1)

    if not args.dry_run:
        write_to_target(target_wb, records, args.output, highlight_units)
        print(f"\n[THÀNH CÔNG] Đã đổ {len(records)} dòng vào sheet '04_NHAP_LIEU_THUC_TE' -> '{args.output}'.")


if __name__ == "__main__":
    main()
